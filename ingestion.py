"""Validate all three 2026 workbooks and rebuild the embedded ChromaDB catalog."""

import argparse
import math
import multiprocessing
import re
from collections.abc import Iterator
from itertools import batched
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import BadZipFile

import pandas as pd

from database import (
    BASE_DIR, CATALOG_YEAR, INSTITUTION_FILES, CatalogError, insert_pozlar, open_collection, price_record_id,
)
from schema import BirimFiyat

HEADERS = ("POZ NO", "IS TANIMI", "BIRIMI", "BIRIM FIYAT")
TURKISH_NUMBER = re.compile(r"[+-]?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?\Z")


def temiz_fiyat_cevir(raw_fiyat) -> float | None:
    """Parse numeric Excel prices and Turkish-formatted currency text."""
    if isinstance(raw_fiyat, (int, float)) and not isinstance(raw_fiyat, bool):
        return float(raw_fiyat) if math.isfinite(raw_fiyat) else None
    if not isinstance(raw_fiyat, str):
        return None
    text = re.sub(r"^(?:TRY|TL|₺)\s*|\s*(?:TRY|TL|₺)$", "", raw_fiyat.strip(), flags=re.IGNORECASE)
    if not TURKISH_NUMBER.fullmatch(text):
        return None
    value = float(text.replace(".", "").replace(",", "."))
    return value if math.isfinite(value) else None


def read_price_list(excel_yolu: str | Path) -> Iterator[BirimFiyat]:
    """Require the exact four-column schema and a populated unit on each data row."""
    found_data = False
    with pd.ExcelFile(excel_yolu, engine="openpyxl") as workbook:
        for sheet_name in workbook.sheet_names:
            sheet = pd.read_excel(workbook, sheet_name=sheet_name, header=None, dtype=object, keep_default_na=False)
            rows = iter(enumerate(sheet.itertuples(index=False, name=None), start=1))
            for _, row in rows:
                header = tuple(str(value).strip() for value in row)
                if any(header):
                    break
            else:
                continue
            if len(header) != len(HEADERS) or set(header) != set(HEADERS):
                raise ValueError(f"{Path(excel_yolu).name} / {sheet_name} sekmesinde dört fiyat başlığı bulunamadı.")

            columns = [header.index(name) for name in HEADERS]
            for row_number, row in rows:
                if not any(str(value).strip() for value in row):
                    continue
                code, description, unit = (str(row[column]).strip() for column in columns[:3])
                price = temiz_fiyat_cevir(row[columns[3]])
                if price is None or any(value.casefold() in {"", "nan", "none", "-"} for value in (code, description, unit)):
                    raise ValueError(f"{Path(excel_yolu).name} / {sheet_name} satır {row_number} eksik veya geçersiz.")
                found_data = True
                yield BirimFiyat(poz_no=code, is_tanimi=description, birim=unit, fiyat=price)
    if not found_data:
        raise ValueError(f"{Path(excel_yolu).name} içinde fiyat kaydı bulunamadı.")


def validated_records(path: Path, institution: str, year: int) -> list[BirimFiyat]:
    records = {}
    for record in read_price_list(path):
        record_id = price_record_id(record, institution, year)
        previous = records.setdefault(record_id, record)
        if previous != record:
            raise ValueError(f"{path.name} içinde aynı kayıt kimliği için birim veya fiyat çelişkisi var.")
    return list(records.values())


def build_catalog(sources: dict[str, Path], target: Path, batch_size: int) -> None:
    """Validate every input before indexing, then verify staged counts."""
    catalogs = {
        institution: validated_records(path, institution, CATALOG_YEAR)
        for institution, path in sources.items()
    }
    collection = open_collection(target, create=True)
    for institution, records in catalogs.items():
        for batch in batched(records, batch_size):
            insert_pozlar(batch, institution, CATALOG_YEAR, collection=collection)
        print(f"{institution} {CATALOG_YEAR} · {len(records)} fiyat kaydı işlendi.", flush=True)
    if collection.count() != sum(len(records) for records in catalogs.values()):
        raise CatalogError("Hazırlanan kataloğun kayıt sayısı doğrulanamadı.")


def build_worker(sources: dict[str, Path], target: Path, batch_size: int) -> None:
    try:
        build_catalog(sources, target, batch_size)
    except (CatalogError, ValueError, OSError, BadZipFile) as exc:
        raise SystemExit(str(exc)) from None


def promote_catalog(staged: Path, active: Path, backup: Path) -> None:
    previous = active.rename(backup) if active.exists() else None
    try:
        staged.rename(active)
    except OSError:
        if previous is not None:
            previous.rename(active)
        raise


def rebuild_catalog(sources: dict[str, Path], active: Path, batch_size: int) -> Path | None:
    """Release Windows DB handles before replacing the live catalog and keep its backup."""
    output_dir = active.parent / "outputs"
    output_dir.mkdir(exist_ok=True)
    lock = output_dir / "chroma-rebuild.lock"
    try:
        lock.mkdir()
    except FileExistsError:
        raise CatalogError("Başka bir katalog yenilemesi çalışıyor veya kilit klasörü kaldı.") from None
    try:
        with TemporaryDirectory(dir=output_dir, prefix="chroma-build-") as scratch:
            staged = Path(scratch) / "chroma_db"
            worker = multiprocessing.get_context("spawn").Process(
                target=build_worker, args=(sources, staged, batch_size),
            )
            worker.start()
            try:
                worker.join()
            except KeyboardInterrupt:
                worker.terminate()
                worker.join()
                raise
            if worker.exitcode:
                raise CatalogError("Yeni katalog oluşturulamadı. Etkin katalog korunuyor.")
            worker.close()
            backup = output_dir / f"chroma-backup-{uuid4().hex}"
            promote_catalog(staged, active, backup)
            return backup if backup.exists() else None
    finally:
        lock.rmdir()


def main() -> None:
    parser = argparse.ArgumentParser(description="PTT, ÇŞB ve KTB 2026 ChromaDB kataloğunu yeniden oluşturur.")
    parser.add_argument("--data-dir", type=Path, default=BASE_DIR.parent / "data")
    parser.add_argument("--batch-size", type=int, default=150)
    parser.add_argument("--validate-only", action="store_true", help="Excel dosyalarını kontrol eder.")
    args = parser.parse_args()
    if not 1 <= args.batch_size <= 1000:
        parser.error("--batch-size 1 ile 1000 arasında olmalıdır.")
    sources = {institution: (args.data_dir / filename).resolve() for institution, filename in INSTITUTION_FILES.items()}
    missing = [path.name for path in sources.values() if not path.is_file()]
    if missing:
        parser.exit(1, "Eksik 2026 fiyat listeleri:\n" + "\n".join(missing) + "\n")
    try:
        if args.validate_only:
            for institution, path in sources.items():
                count = len(validated_records(path, institution, CATALOG_YEAR))
                print(f"{institution} {CATALOG_YEAR} · {count} doğrulanmış fiyat kaydı.")
            return
        backup = rebuild_catalog(sources, BASE_DIR, args.batch_size)
    except (CatalogError, ValueError, OSError, BadZipFile) as exc:
        parser.exit(1, f"{exc}\n")
    print("2026 fiyat kataloğu hazır.")
    if backup is not None:
        print(f"Önceki katalog yedeği: outputs/{backup.name}")


if __name__ == "__main__":
    main()

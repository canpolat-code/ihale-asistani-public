"""Price a local proposal workbook and save a separate copy."""

import argparse
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from database import CatalogError, find_prices
from schedule import ScheduleFormatError, populate_schedule


def teklif_cetveli_otomasyonu(girdi_excel: str | Path, *, output: Path | None = None) -> Path:
    source = Path(girdi_excel)
    output = output or Path("outputs") / f"FİYATLANDIRILMIŞ_{source.name}"
    if output.suffix.lower() != ".xlsx":
        raise ScheduleFormatError("Çıktı dosyasının uzantısı .xlsx olmalıdır.")
    if source.resolve() == output.resolve() or (output.exists() and source.samefile(output)):
        raise ScheduleFormatError("Çıktı dosyası için kaynak dosyadan farklı bir yol seçin.")

    workbook = load_workbook(source, rich_text=True)
    try:
        result = populate_schedule(workbook, find_prices)
        output.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as temporary:
            temporary_path = Path(temporary.name)
        try:
            workbook.save(temporary_path)
            temporary_path.replace(output)
        finally:
            temporary_path.unlink(missing_ok=True)
    finally:
        workbook.close()

    print(f"Fiyatlandırılan kalem: {result.matched}")
    print(f"Eşleşme bulunamayan veya çelişkili fiyat içeren kalem: {len(result.unmatched)}")
    review_rows = sorted({item.row for item in result.unmatched} | set(result.skipped_rows))
    if review_rows:
        print("İncelenecek satırlar: " + ", ".join(map(str, review_rows)))
    print("Fiyatlandırılmış Excel kopyası kaydedildi.")
    return output


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Excel teklif cetvelini fiyatlandırır.")
    parser.add_argument("excel", nargs="?", type=Path, help="Kaynak teklif cetveli (.xlsx)")
    parser.add_argument("--output", type=Path, help="Çıktı dosyası (.xlsx)")
    args = parser.parse_args()
    source = args.excel or Path("TEKLİF CETVELİ.xlsx")
    try:
        teklif_cetveli_otomasyonu(source, output=args.output)
    except (CatalogError, ScheduleFormatError) as exc:
        parser.exit(1, f"{exc}\n")
    except (OSError, ValueError, BadZipFile, InvalidFileException, SyntaxError):
        parser.exit(1, "Excel dosyası okunamadı veya kaydedilemedi. Dosya yollarını ve biçimini kontrol edin.\n")

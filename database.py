"""Store institutional prices and look them up by exact ChromaDB metadata."""

from collections import defaultdict
from collections.abc import Iterable, Sequence
from functools import cache
from hashlib import sha256
from itertools import batched
from math import isfinite
from pathlib import Path

import chromadb
from chromadb.config import Settings
from chromadb.errors import NotFoundError

from schema import BirimFiyat

BASE_DIR = Path(__file__).resolve().parent / "chroma_db"
COLLECTION_NAME = "birim_fiyatlar"
CATALOG_YEAR = 2026
INSTITUTION_FILES = {
    "PTT": "PTT 2026.xlsx",
    "ÇŞB": "ÇŞB 2026 BİRİM FİYATLAR.xlsx",
    "KTB": "kultur-ve-turizm-bakanligi-2026-birim-fiyatlari-fi.xlsx",
}


class CatalogError(RuntimeError):
    """The local catalog is missing or could not be indexed."""


def open_collection(path: Path, *, create: bool = False):
    if not create and not (path / "chroma.sqlite3").is_file():
        raise CatalogError("2026 fiyat kataloğu bulunamadı. Önce ingestion.py çalıştırın.")
    client = chromadb.PersistentClient(path=str(path), settings=Settings(anonymized_telemetry=False))
    if create:
        return client.get_or_create_collection(name=COLLECTION_NAME, embedding_function=None)
    try:
        return client.get_collection(name=COLLECTION_NAME, embedding_function=None)
    except NotFoundError:
        raise CatalogError("Birim fiyat koleksiyonu bulunamadı. Önce ingestion.py çalıştırın.") from None


@cache
def get_collection():
    return open_collection(BASE_DIR)


def find_prices(codes: Iterable[str]) -> dict[str, float]:
    """Return unambiguous prices for exact pose codes in the 2026 institutions."""
    collection = get_collection()
    matches = defaultdict(set)
    for batch in batched(dict.fromkeys(codes), 250):
        result = collection.get(
            where={"$and": [
                {"poz_no": {"$in": list(batch)}},
                {"yil": CATALOG_YEAR},
                {"kurum": {"$in": [*INSTITUTION_FILES, "CSB"]}},
            ]},
            include=["metadatas"],
        )
        for row in result["metadatas"] or []:
            price = row.get("fiyat")
            unit = row.get("birim")
            if (
                isinstance(price, (int, float)) and not isinstance(price, bool) and isfinite(price)
                and isinstance(unit, str) and unit.strip() not in {"", "-"}
            ):
                matches[row["poz_no"]].add((float(price), unit.strip().upper()))
    return {code: next(iter(entries))[0] for code, entries in matches.items() if len(entries) == 1}


def find_price(poz_no: str) -> float | None:
    return find_prices([poz_no]).get(poz_no)


def price_record_id(record: BirimFiyat, institution: str, year: int) -> str:
    digest = sha256(record.is_tanimi.encode("utf-8")).hexdigest()
    return f"{institution}_{year}_{record.poz_no}_{digest}"


def insert_pozlar(pozlar: Sequence[BirimFiyat], kurum_adi: str, yil: int, *, collection) -> int:
    """Upsert one batch using stable institutional IDs and local index vectors."""
    if not pozlar:
        return 0
    ids = [price_record_id(record, kurum_adi, yil) for record in pozlar]
    # Chroma requires a vector on insert. Pricing only reads exact metadata.
    vectors = [[byte / 255.0 for byte in sha256(record_id.encode("utf-8")).digest()[:8]] for record_id in ids]
    collection.upsert(
        ids=ids,
        embeddings=vectors,
        documents=[record.is_tanimi for record in pozlar],
        metadatas=[
            {
                "kurum": kurum_adi,
                "yil": yil,
                "poz_no": record.poz_no,
                "birim": record.birim,
                "fiyat": record.fiyat,
                "para_birimi": record.para_birimi,
            }
            for record in pozlar
        ],
    )
    return len(pozlar)

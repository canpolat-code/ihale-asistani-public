"""Schema for a standardized institutional price record."""

from pydantic import BaseModel


class BirimFiyat(BaseModel):
    poz_no: str
    is_tanimi: str
    birim: str
    fiyat: float
    para_birimi: str = "TRY"

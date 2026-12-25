"""Bölge Adliye ve ilk derece hukuk mahkemesi kararları (Bedesten).

emsal.uyap.gov.tr yenilendi; eski /aramalist ve /getDokuman uçları kaldırıldı (HTTP 405).
Bu kararlar Yargıtay kararlarıyla aynı Bedesten servisinden, farklı belge türleriyle
(ISTINAFHUKUK, YERELHUKUK) gelir. Belge kimlikleri Yargıtay kararlarıyla aynı uzaydadır;
tam metin aynı uçtan alınır.
"""
from __future__ import annotations

from . import yargitay

_TURLER = ("ISTINAFHUKUK", "YERELHUKUK")


def ara(ifade: str, adet: int = 10, sayfa: int = 1, **suzgec: str) -> dict:
    """Bölge Adliye ve ilk derece kararı arar. Süzgeçler yargitay.ara ile aynıdır."""
    return yargitay.ara(ifade, adet=adet, sayfa=sayfa, turler=_TURLER, **suzgec)


def karar(karar_id: str) -> dict:
    """Bir kararın tam metnini getirir (id, ictihat_ara sonucundan gelir)."""
    return yargitay.karar(karar_id)

"""Bedesten süzgeçleri (daire, tarih, sıralama), Bölge Adliye kaynağı ve pencere sınırı."""
from __future__ import annotations

import json
import time

import anyio
import httpx
import pytest

from turk_hukuku_ictihat import bolge, ortak, server, yargitay

BOS = json.dumps({"data": {"emsalKararList": [], "total": 0}}).encode()


class Kayit:
    def __init__(self, govde=BOS):
        self.cagrilar: list[tuple[float, str, dict]] = []
        self.govde = govde

    def __call__(self, yontem, url, headers=None, **kw):
        self.cagrilar.append((time.monotonic(), url, kw.get("json") or {}))
        return httpx.Response(200, headers={"content-type": "application/json"}, content=self.govde,
                              request=httpx.Request(yontem, url))


@pytest.fixture(autouse=True)
def temiz():
    ortak._kapilar.clear()
    yield
    ortak._kapilar.clear()


@pytest.fixture
def kayit(monkeypatch):
    k = Kayit()
    monkeypatch.setattr(ortak, "_gonder", k)
    return k


@pytest.mark.parametrize("girdi, beklenen", [
    ("HGK", "Hukuk Genel Kurulu"), ("cgk", "Ceza Genel Kurulu"), ("3. HD", "3. Hukuk Dairesi"),
    ("3 hd", "3. Hukuk Dairesi"), ("12.CD", "12. Ceza Dairesi"),
    ("Yargıtay 3. Hukuk Dairesi", "3. Hukuk Dairesi"),
    ("Bursa Bölge Adliye Mahkemesi 4. Hukuk Dairesi", "Bursa Bölge Adliye Mahkemesi 4. Hukuk Dairesi"),
])
def test_daire_adi(girdi, beklenen):
    assert yargitay._daire_adi(girdi) == beklenen


def test_suzgecler_govdeye_yazilir(kayit):
    yargitay.ara("tahliye taahhüdü", adet=50, daire="HGK", baslangic="2020",
                 bitis="31.12.2021", sirala="yeni")
    veri = kayit.cagrilar[0][2]["data"]
    assert veri["itemTypeList"] == ["YARGITAYKARARI"]
    assert veri["birimAdi"] == "Hukuk Genel Kurulu"
    assert veri["kararTarihiStart"] == "2020-01-01T00:00:00.000Z"
    assert veri["kararTarihiEnd"] == "2021-12-31T23:59:59.999Z"
    assert veri["sortFields"] == ["KARAR_TARIHI"] and veri["sortDirection"] == "desc"
    assert veri["pageSize"] == 50


def test_suzgec_yoksa_govde_eskisi_gibi(kayit):
    yargitay.ara("kira", adet=1)
    assert set(kayit.cagrilar[0][2]["data"]) == {"phrase", "itemTypeList", "pageSize", "pageNumber"}


def test_yil_bitisi_yil_sonudur(kayit):
    yargitay.ara("kira", bitis="2021")
    assert kayit.cagrilar[0][2]["data"]["kararTarihiEnd"] == "2021-12-31T23:59:59.999Z"


@pytest.mark.parametrize("kw", [{"baslangic": "dün"}, {"bitis": "2021-02-30"}, {"sirala": "rastgele"}])
def test_gecersiz_suzgec_hata_verir_ve_aga_gitmez(kayit, kw):
    with pytest.raises(ValueError):
        yargitay.ara("kira", **kw)
    assert kayit.cagrilar == []


def test_bolge_bedestene_gider_ve_yargitay_oneki_eklemez(monkeypatch):
    govde = json.dumps({"data": {"total": 1, "emsalKararList": [
        {"documentId": "7", "itemType": {"name": "ISTINAFHUKUK"},
         "birimAdi": "İzmir Bölge Adliye Mahkemesi 23. Hukuk Dairesi", "esasNo": "2024/1",
         "kararNo": "2025/2", "kararTarihiStr": "01.02.2025"}]}}).encode()
    k = Kayit(govde)
    monkeypatch.setattr(ortak, "_gonder", k)
    sonuc = bolge.ara("aile konutu", sirala="yeni")
    _, url, gonderilen = k.cagrilar[0]
    assert url == "https://bedesten.adalet.gov.tr/emsal-karar/searchDocuments"
    assert gonderilen["data"]["itemTypeList"] == ["ISTINAFHUKUK", "YERELHUKUK"]
    assert gonderilen["data"]["sortDirection"] == "desc"
    s = sonuc["sonuclar"][0]
    assert s["mahkeme"] == "İzmir Bölge Adliye Mahkemesi 23. Hukuk Dairesi"
    assert s["atif"].startswith("İzmir Bölge Adliye Mahkemesi 23. Hukuk Dairesi, E.2024/1")
    assert s["kaynak"] == "https://mevzuat.adalet.gov.tr/ictihat/7"


def test_sunucu_emsal_aramasini_bedestene_yollar(kayit):
    sonuc = anyio.run(lambda: server.ictihat_ara("kira", "emsal", 5, 1, "", "2024", "", "yeni"))
    assert sonuc["mahkeme_turu"] == "emsal"
    assert "bedesten.adalet.gov.tr" in kayit.cagrilar[0][1]
    assert kayit.cagrilar[0][2]["data"]["kararTarihiStart"] == "2024-01-01T00:00:00.000Z"


def test_suzgec_olmayan_kaynakta_yok_sayilir_ve_uyari_doner(monkeypatch):
    gelen = {}

    def sahte_ara(ifade, adet=10, sayfa=1, **kw):
        gelen.update(kw)
        return {"ifade": ifade, "sayfa": sayfa, "toplam": 0, "sonuclar": []}
    monkeypatch.setattr(server.danistay, "ara", sahte_ara)
    sonuc = anyio.run(lambda: server.ictihat_ara("imar", "idari", 5, 1, "HGK", "", "", "yeni"))
    assert gelen == {}
    assert "yok sayıldı" in sonuc["uyari"]


def test_pencere_siniri_asilinca_bekler(monkeypatch, kayit):
    monkeypatch.setattr(ortak, "ARALIK", 0.0)
    monkeypatch.setattr(ortak, "PENCERE", {"a.example": (2, 0.6)})
    for i in range(3):
        ortak.istek("GET", f"https://a.example/{i}", kaynak="A")
    t = [c[0] for c in kayit.cagrilar]
    assert t[1] - t[0] < 0.3                 # ilk iki istek beklemeden gider
    assert t[2] - t[0] >= 0.6                # üçüncü, pencere açılana kadar bekler


def test_bedesten_pencere_siniri_tanimli():
    assert ortak.PENCERE["bedesten.adalet.gov.tr"] == (6, 30.0)

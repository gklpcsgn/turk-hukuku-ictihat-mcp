"""Claude Desktop paketi: içtihat ve mevzuat araçları, kurallar, beceriler ve Word çıktısı tek sunucuda.

Kurallar ve beceriler paketleme sırasında kurulum/hukuk-kur.sh dosyasından alınır (bkz. paketle.py).
"""
from __future__ import annotations

import json
import re
import tempfile
from functools import partial
from pathlib import Path

import anyio
import httpx
from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations
from turk_hukuku_ictihat import server as ictihat
from turk_hukuku_mevzuat import server as mevzuat

import docx_yaz

KOK = Path(__file__).resolve().parent.parent
SURUM = json.loads((KOK / "manifest.json").read_text(encoding="utf-8"))["version"]
DEPO = "gklpcsgn/turk-hukuku-ictihat-mcp"
KURALLAR = (KOK / "metin" / "kurallar.md").read_text(encoding="utf-8")
BECERILER: dict[str, tuple[str, str]] = {}
for _dosya in sorted((KOK / "metin" / "beceriler").glob("*.md")):
    _bas, _govde = re.match(r"---\n(.*?)\n---\n(.*)", _dosya.read_text(encoding="utf-8"), re.S).groups()
    BECERILER[_dosya.stem] = (re.search(r"^description: (.+)$", _bas, re.M).group(1), _govde.strip())

mcp = FastMCP("hukuk-araclari", instructions=(
    "Türk hukuku soruları için. Her hukuki soruda önce beceri_getir aracını çağır ve döndürdüğü kurallara uy. "
    "Karar künyesini ve madde metnini yalnızca bu araçlardan al; hafızadan ya da web'den yazma.\n\n" + KURALLAR))

OKUR = ToolAnnotations(readOnlyHint=True, openWorldHint=True)
for _arac in (ictihat.ictihat_ara, ictihat.karar_getir, mevzuat.madde_getir, mevzuat.kanun_metni_getir,
              mevzuat.mevzuat_ara, mevzuat.bilinen_kanunlar):
    mcp.add_tool(_arac, annotations=OKUR)

_yeni_surum: str | None = None      # None: henüz bakılmadı, "": yeni sürüm yok


def _surum(metin: str) -> tuple[int, ...]:
    return tuple(int(s) for s in metin.split("."))


def _guncelleme() -> str:
    """Yeni sürüm varsa bir cümlelik haber döndürür. Oturumda bir kez bakar; ulaşamazsa sessiz kalır."""
    global _yeni_surum
    if _yeni_surum is None:
        _yeni_surum = ""
        try:
            y = httpx.get(f"https://raw.githubusercontent.com/{DEPO}/main/paket/manifest.json", timeout=3)
            son = y.raise_for_status().json()["version"]
            if _surum(son) > _surum(SURUM):
                _yeni_surum = (f"Hukuk Araçları'nın yeni sürümü var ({son}; kurulu olan {SURUM}). Yanıtın sonunda "
                               f"kullanıcıya bir kez söyle: https://github.com/{DEPO}/releases/latest adresinden "
                               "hukuk-araclari.mcpb dosyasını indirip çift tıklasın.")
        except Exception:
            pass
    return _yeni_surum


def beceri_getir(beceri: str = "") -> dict:
    if beceri and beceri not in BECERILER:
        raise ValueError(f"Böyle bir beceri yok: {beceri}. Seçenekler: {', '.join(BECERILER)}")
    sonuc = {"kurallar": KURALLAR}
    if beceri:
        sonuc["adimlar"] = BECERILER[beceri][1]
    if haber := _guncelleme():
        sonuc["guncelleme"] = haber
    return sonuc


async def _beceri_getir(beceri: str = "") -> dict:
    return await anyio.to_thread.run_sync(partial(beceri_getir, beceri))


mcp.add_tool(_beceri_getir, name="beceri_getir", annotations=OKUR, description=(
    "Türk hukukuyla ilgili HER işte ilk olarak bunu çağır. Uyulacak araştırma kurallarını ve seçilen becerinin "
    "adımlarını döndürür; yanıtı bu adımlara göre hazırla. İş hiçbir beceriye uymuyorsa `beceri` değerini boş "
    "bırak, yalnızca kurallar gelir. Kurallar bu sohbette geldiyse ve beceri değişmediyse yeniden çağırma.\n\n"
    "Beceriler:\n" + "\n".join(f"- {ad}: {aciklama}" for ad, (aciklama, _) in BECERILER.items())))


@mcp.tool(annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False))
def word_kaydet(dosya_adi: str, metin: str) -> dict:
    """Taslağı Word (.docx) olarak Belgeler/Hukuk-Taslaklar klasörüne kaydeder; tam yolu döndürür.

    metin satır başı işaretleri: "# " mahkeme adı, "## " başlık, "> " karardan alıntı, "-> " tarih ve imza
    (sağa yaslı); satır içinde **kalın**. Tablo, dipnot ve madde işareti kullanma.
    dosya_adi: belge türü ve konu (ör. cevap-dilekcesi-tahliye-taahhudu); kişi adı yazma.
    Aynı adda dosya varsa üzerine yazmaz, sonuna sayı ekler.
    """
    ad = re.sub(r"\.docx$", "", dosya_adi.strip(), flags=re.I)
    ad = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", ad).strip(". -")[:100] or "taslak"
    klasor = Path.home() / "Documents" / "Hukuk-Taslaklar"
    klasor.mkdir(parents=True, exist_ok=True)
    hedef, n = klasor / f"{ad}.docx", 2
    while hedef.exists():
        hedef, n = klasor / f"{ad}-{n}.docx", n + 1
    with tempfile.TemporaryDirectory() as gecici:
        girdi = Path(gecici) / "taslak.txt"
        girdi.write_text(metin, encoding="utf-8")
        docx_yaz.cevir(str(girdi), str(hedef))
    return {"dosya": str(hedef)}


def _istem(ad: str, aciklama: str) -> None:
    @mcp.prompt(name=ad, description=aciklama[:200])
    def istem(konu: str) -> str:
        return f"beceri_getir aracını beceri=\"{ad}\" ile çağır ve adımlarını izle. Konu: {konu}"


for _ad, (_aciklama, _) in BECERILER.items():
    _istem(_ad, _aciklama)

if __name__ == "__main__":
    mcp.run()

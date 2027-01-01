"""Claude Desktop paketini (hukuk-araclari.mcpb) üretir.

Kurallar, beceriler ve Word yazıcı tek kaynaktan, kurulum/hukuk-kur.sh dosyasından alınır;
terminal gerektiren satırlar paketteki araçlara göre değiştirilir.
Kullanım: python3 paket/paketle.py [cikti.mcpb]
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

PAKET = Path(__file__).resolve().parent
DEPO = PAKET.parent
cikti = Path(sys.argv[1] if len(sys.argv) > 1 else DEPO / "dist" / "hukuk-araclari.mcpb").resolve()

bloklar = re.findall(r"^cat > \"([^\"]+)\" <<'(\w+)'\n(.*?)^\2$",
                     (DEPO / "kurulum" / "hukuk-kur.sh").read_text(encoding="utf-8"), re.M | re.S)
bloklar = [(yol, metin) for yol, _, metin in bloklar]


def blok(yol):
    (metin,) = [m for y, m in bloklar if y == yol]
    return metin


def degistir(metin, *ciftler):
    for desen, yeni in ciftler:
        metin, n = re.subn(desen, lambda _: yeni, metin, flags=re.M)
        assert n == 1, (n, desen)
    return metin


kurallar = degistir(
    blok("$KURALMETNI"),
    (r"Aracın bildirdiği süre kadar, süre bildirmediyse iki dakika bekle \(.*?\), sonra kaldığın aramadan devam et\. "
     r"Beklerken kullanıcıya bir cümleyle haber ver\.",
     "Orada dur; kullanıcıya aracın bildirdiği süreyi (bildirmediyse iki dakika) beklemesini ve sonra \"devam et\" "
     "yazmasını söyle. Yazınca kaldığın aramadan devam et."))
beceriler = {}
for yol, metin in bloklar:
    if yol.startswith("$BECERI"):
        beceriler[re.search(r"^name: (\S+)$", metin, re.M).group(1)] = metin
assert len(beceriler) == 8, list(beceriler)
beceriler["dilekce-taslagi"] = degistir(
    beceriler["dilekce-taslagi"],
    (r"^1\. Taslak metnini bir metin dosyasına yaz \(taslak\.txt\)\.", "1. Taslak metnini işaretli düz metin olarak hazırla."),
    (r"^2\. Word dosyasını şu komutla üret.*$", "2. Word dosyasını `word_kaydet` aracıyla üret; başka bir yöntem deneme."),
    (r"^4\. Dosyayı önce .*$", "4. Araç dosyayı Belgeler altındaki Hukuk-Taslaklar klasörüne yazar."),
    (r"^5\. Kullanıcıya dosyanın bağlantısını ve tam yolunu ver\.$", "5. Kullanıcıya dosyanın tam yolunu ver."),
    (r"^6\. Komut hata verirse", "6. Araç hata verirse"))
beceriler["dosya-ozeti"] = degistir(
    beceriler["dosya-ozeti"],
    (r"^- Kullanıcıya belgelerin hangi klasörde.*$",
     "- Belgeler sohbete eklenmediyse kullanıcıdan eklemesini iste (sürükleyip bırakabilir); eklenen dosyaları listele."))

manifest = json.loads((PAKET / "manifest.json").read_text(encoding="utf-8"))
assert f'version = "{manifest["version"]}"' in (PAKET / "pyproject.toml").read_text(encoding="utf-8"), "sürümler farklı"

with tempfile.TemporaryDirectory() as g:
    g = Path(g)
    for ad in ("manifest.json", "pyproject.toml", "uv.lock"):
        shutil.copy(PAKET / ad, g / ad)
    shutil.copy(DEPO / "LICENSE", g / "LICENSE")
    shutil.copytree(PAKET / "src", g / "src", ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(DEPO / "turk_hukuku_ictihat", g / "src" / "turk_hukuku_ictihat",
                    ignore=shutil.ignore_patterns("__pycache__"))
    (g / "src" / "docx_yaz.py").write_text(blok("$EV/docx_yaz.py"), encoding="utf-8")
    (g / "metin" / "beceriler").mkdir(parents=True)
    (g / "metin" / "kurallar.md").write_text(kurallar, encoding="utf-8")
    for ad, metin in beceriler.items():
        (g / "metin" / "beceriler" / f"{ad}.md").write_text(metin, encoding="utf-8")
    hepsi = kurallar + "".join(beceriler.values())
    for yasak in ("$HOME", "sleep 120", "word-yaz", "taslak.txt"):
        assert yasak not in hepsi, yasak
    subprocess.run(["uv", "lock", "--check", "--directory", str(g)], check=True, capture_output=True)
    cikti.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(cikti, "w", zipfile.ZIP_DEFLATED) as z:
        for d in sorted(p for p in g.rglob("*") if p.is_file() and ".venv" not in p.parts):
            z.write(d, d.relative_to(g).as_posix())
print(f"{cikti} ({cikti.stat().st_size // 1024} KB)")

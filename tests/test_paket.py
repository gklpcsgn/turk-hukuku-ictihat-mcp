"""Claude Desktop paketi: paket üretilir, açılır ve Claude'un çalıştırdığı komutla stdio üzerinden denenir.

Resmî sitelere gitmez; ilk çalıştırmada bağımlılıkları indirmek için internet ister.
Çalıştırma: python -m pytest tests/test_paket.py
"""
import json
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import anyio
import pytest
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

DEPO = Path(__file__).resolve().parent.parent
pytestmark = pytest.mark.skipif(not shutil.which("uv"), reason="uv yok")


def test_paket_uctan_uca(tmp_path):
    mcpb, kok, ev = tmp_path / "p.mcpb", tmp_path / "paket", tmp_path / "ev"
    subprocess.run([sys.executable, str(DEPO / "paket" / "paketle.py"), str(mcpb)], check=True)
    with zipfile.ZipFile(mcpb) as z:
        z.extractall(kok)
    manifest = json.loads((kok / "manifest.json").read_text(encoding="utf-8"))
    ayar = manifest["server"]["mcp_config"]
    ev.mkdir()
    ortam = {**os.environ, **ayar["env"], "HOME": str(ev), "USERPROFILE": str(ev),
             "UV_CACHE_DIR": os.environ.get("UV_CACHE_DIR", str(Path.home() / ".cache" / "uv"))}
    sunucu = StdioServerParameters(command=ayar["command"], env=ortam,
                                   args=[a.replace("${__dirname}", str(kok)) for a in ayar["args"]])

    async def dene():
        async with stdio_client(sunucu) as (o, y), ClientSession(o, y) as s:
            b = await s.initialize()
            assert "Kararlara dayanma" in b.instructions
            araclar = {t.name: t for t in (await s.list_tools()).tools}
            assert set(araclar) == {t["name"] for t in manifest["tools"]}
            assert araclar["karar_getir"].annotations.readOnlyHint
            assert "mahkeme" in araclar["ictihat_ara"].inputSchema["properties"]
            assert len((await s.list_prompts()).prompts) == 8

            r = json.loads((await s.call_tool("beceri_getir", {"beceri": "dilekce-taslagi"})).content[0].text)
            assert "word_kaydet" in r["adimlar"] and "ictihat_ara" in r["kurallar"]
            assert (await s.call_tool("beceri_getir", {"beceri": "yok"})).isError

            for beklenen in ("dava-dilekcesi.docx", "dava-dilekcesi-2.docx"):   # üzerine yazmaz
                r = await s.call_tool("word_kaydet", {"dosya_adi": "dava-dilekcesi.docx",
                                                      "metin": "# ANKARA MAHKEMESİ\n\nİşbu **dava** ğüşıöç"})
                yol = Path(json.loads(r.content[0].text)["dosya"])
                assert yol.name == beklenen and yol.parent == ev / "Documents" / "Hukuk-Taslaklar"
                with zipfile.ZipFile(yol) as z:
                    assert "ğüşıöç" in z.read("word/document.xml").decode("utf-8")
            r = await s.call_tool("word_kaydet", {"dosya_adi": "../../kacak", "metin": "x"})
            assert Path(json.loads(r.content[0].text)["dosya"]).parent == ev / "Documents" / "Hukuk-Taslaklar"

    anyio.run(dene)

"""Equipos de industriasmiyagui.com que aún NO están en el catálogo (para negociar precio y decidir destino).

Usa assets/m/fichas_sitio.json (lo genera miyagui_fotos.py) y la API del catálogo. Escribe assets/m/miyagui_nuevos.json:
modelo, código del sitio, descripción, marca y enlace de cada equipo nuevo. Claude o el Fundador los pasan a
«Catálogo proveedores» (Estado «Por revisar», «Falta precio») y desde ahí se publican con el flujo normal.
"""
import json, re
from pathlib import Path
import requests

ROOT = Path(__file__).resolve().parent.parent
M = ROOT / "assets" / "m"
api = re.search(r"api:\s*'([^']+)'", (ROOT / "config.js").read_text()).group(1)
N = lambda s: re.sub(r"[^A-Z0-9]", "", str(s).upper())
TOK = re.compile(r"\b([A-Z]{1,6}(?:[-.]?[A-Z0-9]+)*\d[A-Z0-9]*(?:[-.][A-Z0-9]+)*)\b")


def main():
    prods = requests.get(api, params={"accion": "productos"}, timeout=120).json().get("productos", [])
    codes = {c for p in prods for c in (N(p.get("codigo")), N(p.get("id"))) if len(c) >= 4}
    out = []
    for x in json.loads((M / "fichas_sitio.json").read_text()):
        slug = x["url"].rstrip("/").rsplit("/", 1)[-1]
        if any(c in N(slug + " " + x["titulo"] + " " + " ".join(x["modelos"])) for c in codes):
            continue
        sku = (x["modelos"][0] if x["modelos"] else "").strip()
        desc = re.split(r"\s+\|\s+", x["titulo"])[0].strip()
        t = [m for m in TOK.findall(desc) if not re.fullmatch(r"\d+[A-Z]?", m)]
        out.append({"modelo": t[0] if t else (sku.split("-", 1)[-1] or slug.upper()), "codigo_sitio": sku,
                    "descripcion": desc, "marca": slug.rsplit("-", 1)[-1].capitalize(), "url": x["url"]})
    (M / "miyagui_nuevos.json").write_text(json.dumps(out, ensure_ascii=False, indent=1))
    print("equipos del sitio que faltan en el catálogo:", len(out))


if __name__ == "__main__":
    main()

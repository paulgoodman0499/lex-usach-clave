"""Arma el portal en _site/index.html con el índice incrustado (sin data.json público).

El archivo resultante se cifra después con StaticCrypt en el workflow, así que lo que
se publica en GitHub Pages es solo la página cifrada: sin la contraseña no se ve nada.
"""
import os
import sys

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLANTILLA = os.path.join(RAIZ, "portal", "plantilla.html")
DATOS = os.path.join(RAIZ, "docs", "data.json")  # lo genera indexar_lex.py en el runner
SALIDA = os.path.join(RAIZ, "_site")


def main():
    repo = os.environ.get("GITHUB_REPOSITORY", "paulgoodman0499/lex-usach-clave")
    if not os.path.exists(DATOS):
        sys.exit(f"No existe {DATOS}. Ejecuta antes: python indexar_lex.py --modo excel")
    html = open(PLANTILLA, encoding="utf-8").read()
    datos = open(DATOS, encoding="utf-8").read().replace("</", "<\\/")
    html = html.replace('const REPO="__REPO__"', f'const REPO="{repo}"')
    bloque = f'<script id="lexdata" type="application/json">{datos}</script>\n'
    marca = "<script>\n{"
    if marca not in html:
        sys.exit("No se encontró el punto de inserción en la plantilla.")
    html = html.replace(marca, bloque + marca, 1)
    os.makedirs(SALIDA, exist_ok=True)
    with open(os.path.join(SALIDA, "index.html"), "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Portal armado: _site/index.html ({len(html) // 1024} KB, repo {repo})")


if __name__ == "__main__":
    main()

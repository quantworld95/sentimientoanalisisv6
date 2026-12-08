"""Extrae los gráficos guardados en el notebook a docs/presentacion/img/.

Uso (desde la raíz):  python docs/presentacion/extraer_graficos.py
Los gráficos se nombran por la sección del notebook donde aparecen.
"""
import base64
import json
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]
NOTEBOOK = RAIZ / "notebooks" / "eda_y_experimentos.ipynb"
DESTINO = Path(__file__).resolve().parent / "img"


def main():
    DESTINO.mkdir(parents=True, exist_ok=True)
    nb = json.loads(NOTEBOOK.read_text(encoding="utf-8"))
    seccion = "inicio"
    contador = {}
    for i, celda in enumerate(nb["cells"]):
        if celda["cell_type"] == "markdown":
            for linea in "".join(celda["source"]).splitlines():
                if linea.startswith("### "):
                    seccion = linea[4:].split()[0]  # p. ej. "2.4"
            continue
        for salida in celda.get("outputs", []):
            png = salida.get("data", {}).get("image/png")
            if not png:
                continue
            contador[seccion] = contador.get(seccion, 0) + 1
            nombre = f"{seccion}_{contador[seccion]}_celda{i}.png"
            (DESTINO / nombre).write_bytes(base64.b64decode(png))
            print(nombre)


if __name__ == "__main__":
    main()

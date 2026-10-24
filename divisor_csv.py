import csv
import sys
from pathlib import Path

BASE = Path(__file__).parent
ENTRADA = BASE / "resultado_rucs.csv"
SALIDA_VALIDOS = BASE / "rucs_validos.csv"
SALIDA_VACIOS = BASE / "rucs_vacios.csv"


def dividir(entrada=ENTRADA, salida_validos=SALIDA_VALIDOS, salida_vacios=SALIDA_VACIOS):
    with open(entrada, newline="", encoding="utf-8-sig") as f:
        lector = csv.DictReader(f)
        campos = lector.fieldnames
        validos, vacios = [], []
        for fila in lector:
            if fila.get("estado_ruc", "").strip().upper() == "VALIDO":
                validos.append(fila)
            else:
                vacios.append(fila)

    for ruta, filas in ((salida_validos, validos), (salida_vacios, vacios)):
        # utf-8-sig para que Excel muestre bien las tildes y la Ñ
        with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
            escritor = csv.DictWriter(f, fieldnames=campos)
            escritor.writeheader()
            escritor.writerows(filas)

    print(f"Válidos: {len(validos)} -> {salida_validos.name}")
    print(f"Vacíos:  {len(vacios)} -> {salida_vacios.name}")


if __name__ == "__main__":
    entrada = Path(sys.argv[1]) if len(sys.argv) > 1 else ENTRADA
    dividir(entrada)

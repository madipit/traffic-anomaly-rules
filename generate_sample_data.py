"""
generate_sample_data.py - Genera datos de trafico sinteticos para probar Traffic-Rules.ps1.

Crea 35 dias de muestras cada 2 h (formato "Fecha;Trafico In;Trafico Out", bps) para
6 clientes ficticios, cada uno pensado para disparar una regla distinta, y un
resumen_clientes.csv con la capacidad contratada.

Uso:  python generate_sample_data.py sample-data
"""
import math
import os
import random
import sys
from datetime import datetime, timedelta

random.seed(42)
out = sys.argv[1] if len(sys.argv) > 1 else "sample-data"
os.makedirs(out, exist_ok=True)

FIN = datetime(2026, 12, 14, 8, 0)         # lunes 08:00: la semana anterior queda completa
INICIO = FIN - timedelta(days=35)

# id, nombre, base Mbps, capacidad Mbps, escenario
CLIENTES = [
    (101, "Estable Networks", 800, 2000, "estable"),
    (102, "Crece Semanal", 600, 2000, "subida_semanal"),
    (103, "Corte Total", 900, 2000, "caida_cero"),
    (104, "Pico Brusco", 500, 2000, "brusco"),
    (105, "Lleno Hosting", 1500, 2000, "ocupacion"),
    (106, "Sin Uso SA", 0.2, 1000, "sin_trafico"),
]


def valor(base, t, esc):
    hora = t.hour + t.minute / 60
    diario = 0.65 + 0.35 * math.sin((hora - 8) / 24 * 2 * math.pi)   # pico de tarde
    finde = 0.85 if t.weekday() >= 5 else 1.0
    v = base * diario * finde * random.uniform(0.95, 1.05)
    dias_al_fin = (FIN - t).total_seconds() / 86400
    if esc == "subida_semanal" and dias_al_fin < 8.4:
        v *= 1.6
    if esc == "caida_cero" and dias_al_fin < 1:
        v = 0.0
    if esc == "brusco" and dias_al_fin < 2.4:
        v *= 1.8
    if esc == "ocupacion":
        v *= 1.15
    return v


with open(os.path.join(out, "resumen_clientes.csv"), "w", encoding="utf-8") as r:
    r.write("idCliente;nombre;capacidad_mbps\n")
    for cid, nombre, base, cap, esc in CLIENTES:
        r.write(f"{cid};{nombre};{cap}\n")
        lineas = ["Fecha;Trafico In;Trafico Out"]
        t = INICIO
        while t <= FIN:
            vi = valor(base, t, esc) * 1e6
            vo = vi * 0.35
            lineas.append(f"{t:%d/%m/%y %H:%M};{vi:.0f};{vo:.0f}")
            t += timedelta(hours=2)
        archivo = f"TRAFFIC_{cid}_{nombre.replace(' ', '_')}_mes.csv"
        with open(os.path.join(out, archivo), "w", encoding="utf-8") as f:
            f.write("\n".join(lineas) + "\n")
print(f"Generados {len(CLIENTES)} clientes en {out}")

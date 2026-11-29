"""
Generador de datos sintéticos para el proyecto final (SIGCA + IA).

Crea un Excel con la misma estructura de columnas que usa SIGCA:
una fila por lote y una columna por variable de medición, agrupadas en
INFORMACIÓN GENERAL, COA, ORIGEN, CHECK LIST y SEGUIMIENTO 9 / 15 / 21 MESES.

Todos los valores son SIMULADOS. No corresponden a ningún lote real.
Los proveedores aparecen codificados (PROV-A, PROV-B...).

Ejecutar:
    python generar_datos_sinteticos.py
"""

from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 1. Parámetros generales
# ---------------------------------------------------------------------------
SEMILLA = 42                       # misma semilla = mismos datos cada vez
FECHA_CORTE = date(2026, 11, 28)   # "hoy": no se registran análisis posteriores
FAB_INICIO = date(2021, 1, 4)
FAB_FIN = date(2026, 10, 31)
ARCHIVO_SALIDA = Path(__file__).resolve().parent / "data" / "raw" / "SIGCA_datos_sinteticos.xlsx"

rng = np.random.default_rng(SEMILLA)

# Desfases de fechas (en días), tomados de las fórmulas de la fila de ejemplo.
DIAS_COA = 1          # análisis del COA: un día después de fabricar
DIAS_ORIGEN = 14      # origen = fecha COA + 14
DIAS_CHECKLIST = 95   # check list (llegada) = fecha COA + 95
DIAS_9M = 273         # fecha 9 meses = fabricación + 273
DIAS_15M = 456        # fecha 15 meses = fabricación + 456
DIAS_21M = 638        # fecha 21 meses = fabricación + 638
DIAS_ANALISIS = 3     # el análisis se hace 3 días después de la fecha programada

# ---------------------------------------------------------------------------
# 2. Productos, proveedores y especificaciones
# ---------------------------------------------------------------------------
# rangos: (mínimo, máximo). None = el parámetro no aplica a esa formulación.
PRODUCTOS = {
    "AGROALPHA": dict(
        formulacion="EC", ia="Alpha-cypermethrin 100 g/L EC", declarado=100.0,
        unidad_ia="g/L", presentacion=5, liquido=True,
        proveedores={"PROV-A": 40, "PROV-B": 40, "PROV-C": 40},
        rangos={"densidad": (0.90, 1.00), "ph": (4.37, 6.70),
                "espuma": (0, 3), "suspensibilidad": (90, 100)},
        fuente="Indicado por el usuario",
    ),
    "DELETE": dict(
        formulacion="SC", ia="Chlorfenapyr 240 g/L", declarado=240.0,
        unidad_ia="g/L", presentacion=5, liquido=True,
        proveedores={"PROV-A": 60},
        rangos={"densidad": (1.05, 1.13), "ph": (5.90, 7.90),
                "espuma": (0, 10), "suspensibilidad": (90, 100)},
        fuente="Indicado por el usuario",
    ),
    "CROCANT": dict(
        formulacion="SL", ia="Glufosinate-ammonium 200 g/L", declarado=200.0,
        unidad_ia="g/L", presentacion=20, liquido=True,
        proveedores={"PROV-A": 45, "PROV-D": 45},
        rangos={"densidad": (1.05, 1.20), "ph": (5.20, 6.60),
                "espuma": (0, 10), "suspensibilidad": (90, 100)},
        fuente="Indicado por el usuario",
    ),
    "GLIFORTE MAX": dict(
        formulacion="WG", ia="Glyphosate ammonium salt 888 g/kg", declarado=888.0,
        unidad_ia="g/kg", presentacion=20, liquido=False,
        proveedores={"PROV-A": 55, "PROV-E": 55},
        rangos={"densidad": None, "ph": (4.50, 5.20),
                "espuma": (0, 20), "suspensibilidad": (90, 100)},
        fuente="Indicado por el usuario",
    ),
    "MANCOPARTS": dict(
        formulacion="WP", ia="Mancozeb 800 g/kg", declarado=800.0,
        unidad_ia="g/kg", presentacion=25, liquido=False,
        proveedores={"PROV-A": 60},
        # El archivo original no traía rangos para este producto:
        # son SUPUESTOS que deben confirmarse antes de usar con datos reales.
        rangos={"densidad": None, "ph": (6.00, 9.00),
                "espuma": (0, 20), "suspensibilidad": (60, 100)},
        fuente="SUPUESTO - confirmar (el archivo original no traía rangos)",
    ),
}

# Comportamiento simulado de cada proveedor (es la "verdad" que el sistema
# debería descubrir por sí solo; se guarda en la hoja Etiquetas_sinteticas).
PERFILES = {
    "PROV-A": "estable",
    "PROV-B": "variable",
    "PROV-C": "deriva",
    "PROV-D": "degradacion_rapida",
    "PROV-E": "discrepancia_COA",
}
MULT_VARIACION = {"estable": 1.0, "variable": 2.2, "deriva": 1.2,
                  "degradacion_rapida": 1.2, "discrepancia_COA": 1.2}
INICIO_DERIVA = date(2023, 7, 1)

HALLAZGOS = {
    10: "Sin hallazgos",
    9: "Productos comprometidos 1 Unidad",
    8: "Productos comprometidos ≤5 U",
    7: "Productos comprometidos > 5 U",
    6: "Productos comprometidos > 10 U",
    5: "Hallazgo en Producto sin cambios fisicoquímicos relevantes (visuales)",
    4: "Hallazgo en Producto con cambios fisicoquímicos relevantes",
    3: "Dado de baja el producto por no cumplir con los requerimientos de calidad 1 Unidad",
    2: "Dado de baja el producto por no cumplir con los requerimientos de calidad ≤5 U",
    1: "Dado de baja el producto por no cumplir con los requerimientos de calidad > 5 U",
    0: "Dado de baja el producto por no cumplir con los requerimientos de calidad > 10 U",
}


def tolerancia_fao(declarado):
    """Tolerancia del contenido declarado según el Manual FAO/WHO (g/kg o g/L)."""
    if declarado <= 25:
        return declarado * 0.15
    if declarado <= 100:
        return declarado * 0.10
    if declarado <= 250:
        return declarado * 0.06
    if declarado <= 500:
        return declarado * 0.05
    return 25.0


# ---------------------------------------------------------------------------
# 3. Columnas (mismo orden y nombres que la plantilla SIGCA)
# ---------------------------------------------------------------------------
COLUMNAS = [
    # (grupo, nombre en Excel, nombre_codigo, tipo, unidad, descripción)
    ("INFORMACIÓN GENERAL", "Producto", "producto", "texto", "", "Nombre comercial"),
    ("INFORMACIÓN GENERAL", "Formulación", "formulacion", "texto", "", "Tipo de formulación (EC, SC, SL, WG, WP)"),
    ("INFORMACIÓN GENERAL", "Ingrediente Activo", "ingrediente_activo", "texto", "", "Ingrediente activo y concentración declarada"),
    ("INFORMACIÓN GENERAL", "Presentación (KG/L)", "presentacion", "número", "kg o L", "Contenido nominal del envase"),
    ("INFORMACIÓN GENERAL", "Número de Lote", "lote", "texto", "", "Formato AAAA0MMDD según fecha de fabricación"),
    ("INFORMACIÓN GENERAL", "Proveedor", "proveedor", "texto", "", "Proveedor codificado"),
    ("INFORMACIÓN GENERAL", "Fecha de fabricación", "fecha_fabricacion", "fecha", "", ""),
    ("INFORMACIÓN GENERAL", "Fecha de vencimiento", "fecha_vencimiento", "fecha", "", "Fabricación + 2 años"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Fecha de analisis", "coa_fecha", "fecha", "", "Fabricación + 1 día"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Contenido IA1", "coa_ia1", "número", "g/L o g/kg", "Declarado por el proveedor"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Contenido IA2", "coa_ia2", "número", "g/L o g/kg", "No aplica: productos con un solo IA"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Densidad COA", "coa_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Ph COA", "coa_ph", "número", "", ""),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Espuma", "coa_espuma", "número", "mL", "Persistencia de espuma"),
    ("CERTIFICADO DE ANÁLISIS (COA)", "Suspensibilidad", "coa_susp", "número", "%", ""),
    ("CERTIFICADO DE ANÁLISIS (COA)", "OBSERVACIONES", "coa_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
    ("Análisis terciarizado en ORIGEN", "Fecha de Análisis", "origen_fecha", "fecha", "", "Fecha COA + 14 días"),
    ("Análisis terciarizado en ORIGEN", "Contenido IA 1 (Origen)", "origen_ia1", "número", "g/L o g/kg", ""),
    ("Análisis terciarizado en ORIGEN", "Contenido IA 1 EA", "origen_ia1_ea", "número", "g/L o g/kg", "Tras envejecimiento acelerado"),
    ("Análisis terciarizado en ORIGEN", "Contenido IA 2", "origen_ia2", "número", "g/L o g/kg", "No aplica: productos con un solo IA"),
    ("Análisis terciarizado en ORIGEN", "Contenido IA 2 EA", "origen_ia2_ea", "número", "g/L o g/kg", "No aplica: productos con un solo IA"),
    ("Análisis terciarizado en ORIGEN", "pH", "origen_ph", "número", "", ""),
    ("Análisis terciarizado en ORIGEN", "pH (EA)", "origen_ph_ea", "número", "", "Tras envejecimiento acelerado"),
    ("Análisis terciarizado en ORIGEN", "Densidad", "origen_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("Análisis terciarizado en ORIGEN", "ESPUMA", "origen_espuma", "número", "mL", ""),
    ("Análisis terciarizado en ORIGEN", "ESPUMA (EA)", "origen_espuma_ea", "número", "mL", "Tras envejecimiento acelerado"),
    ("Análisis terciarizado en ORIGEN", "SUSPENSIBILIDAD IA 1", "origen_susp_ia1", "número", "%", ""),
    ("Análisis terciarizado en ORIGEN", "SUSPENSIBILIDAD IA 1 (EA)", "origen_susp_ia1_ea", "número", "%", "Tras envejecimiento acelerado"),
    ("Análisis terciarizado en ORIGEN", "SUSPENSIBILIDAD IA 2", "origen_susp_ia2", "número", "%", "No aplica: productos con un solo IA"),
    ("Análisis terciarizado en ORIGEN", "SUSPENSIBILIDAD IA2 (EA)", "origen_susp_ia2_ea", "número", "%", "No aplica: productos con un solo IA"),
    ("Análisis terciarizado en ORIGEN", "OBSERVACIONES", "origen_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
    ("CHECK LIST", "Fecha de analisis", "checklist_fecha", "fecha", "", "Fecha COA + 95 días (llegada)"),
    ("CHECK LIST", "Densidad", "checklist_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("CHECK LIST", "Ph", "checklist_ph", "número", "", ""),
    ("CHECK LIST", "ESPUMA", "checklist_espuma", "número", "mL", ""),
    ("CHECK LIST", "ESPUMA (EA)", "checklist_espuma_ea", "número", "mL", "Tras envejecimiento acelerado"),
    ("CHECK LIST", "SUSPENSIBILIDAD", "checklist_susp", "número", "%", ""),
    ("CHECK LIST", "SUSPENSIBILIDAD (EA)", "checklist_susp_ea", "número", "%", "Tras envejecimiento acelerado"),
    ("CHECK LIST", "OBSERVACIONES", "checklist_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
    ("SEGUIMIENTO 9 MESES", "Fecha 9 Meses", "m9_fecha_programada", "fecha", "", "Fabricación + 273 días"),
    ("SEGUIMIENTO 9 MESES", "Fecha de análisis", "m9_fecha_analisis", "fecha", "", "Fecha programada + 3 días"),
    ("SEGUIMIENTO 9 MESES", "Densidad", "m9_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("SEGUIMIENTO 9 MESES", "Ph", "m9_ph", "número", "", ""),
    ("SEGUIMIENTO 9 MESES", "OBSERVACIONES", "m9_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
    ("SEGUIMIENTO 15 MESES", "Fecha 15 - 18 Meses", "m15_fecha_programada", "fecha", "", "Fabricación + 456 días"),
    ("SEGUIMIENTO 15 MESES", "Fecha de análisis", "m15_fecha_analisis", "fecha", "", "Fecha programada + 3 días"),
    ("SEGUIMIENTO 15 MESES", "Densidad", "m15_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("SEGUIMIENTO 15 MESES", "Ph", "m15_ph", "número", "", ""),
    ("SEGUIMIENTO 15 MESES", "Peso", "m15_peso", "número", "kg", "Peso neto del envase (supuesto, ver LEEME)"),
    ("SEGUIMIENTO 15 MESES", "ESPUMA", "m15_espuma", "número", "mL", ""),
    ("SEGUIMIENTO 15 MESES", "ESPUMA (EA)", "m15_espuma_ea", "número", "mL", "Tras envejecimiento acelerado"),
    ("SEGUIMIENTO 15 MESES", "SUSPENSIBILIDAD", "m15_susp", "número", "%", ""),
    ("SEGUIMIENTO 15 MESES", "SUSPENSIBILIDAD (EA)", "m15_susp_ea", "número", "%", "Tras envejecimiento acelerado"),
    ("SEGUIMIENTO 15 MESES", "OBSERVACIONES", "m15_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
    ("SEGUIMIENTO 21 MESES", "21-23 Meses", "m21_fecha_programada", "fecha", "", "Fabricación + 638 días"),
    ("SEGUIMIENTO 21 MESES", "Fecha de análisis", "m21_fecha_analisis", "fecha", "", "Fecha programada + 3 días"),
    ("SEGUIMIENTO 21 MESES", "Densidad", "m21_densidad", "número", "g/mL", "Solo formulaciones líquidas"),
    ("SEGUIMIENTO 21 MESES", "Ph", "m21_ph", "número", "", ""),
    ("SEGUIMIENTO 21 MESES", "OBSERVACIONES", "m21_obs", "texto", "", "CALIFICADO o HALLAZGO TIPO n"),
]
CODIGOS = [c[2] for c in COLUMNAS]
assert len(COLUMNAS) == 59


# ---------------------------------------------------------------------------
# 4. Funciones auxiliares
# ---------------------------------------------------------------------------
def fuera(valor, rango):
    """True si el valor existe y está fuera del rango (mín, máx)."""
    if valor is None or rango is None:
        return False
    return valor < rango[0] or valor > rango[1]


def obs_texto(tipo):
    if tipo == 10:
        return "CALIFICADO"
    return f"HALLAZGO TIPO {tipo} - {HALLAZGOS[tipo]}"


def elegir_observacion(fuera_spec, severo, etapa, perfil):
    """Asigna CALIFICADO o un tipo de hallazgo coherente con los resultados."""
    if fuera_spec:
        if etapa in ("m9", "m15", "m21") and severo:
            return int(rng.choice([3, 2, 1, 0], p=[0.4, 0.3, 0.2, 0.1]))
        return 4
    prob = {"coa": 0.0, "origen": 0.01, "checklist": 0.10,
            "m9": 0.05, "m15": 0.06, "m21": 0.07}[etapa]
    if perfil == "variable":
        prob *= 1.8
    elif perfil == "discrepancia_COA":
        prob *= 1.4
    if rng.random() < prob:
        return int(rng.choice([9, 8, 7, 6, 5], p=[0.35, 0.28, 0.15, 0.08, 0.14]))
    return 10


def ruido_espuma(maximo, mult):
    return abs(rng.normal(maximo * 0.25, maximo * 0.12 * mult))


# ---------------------------------------------------------------------------
# 5. Generación de lotes
# ---------------------------------------------------------------------------
total_lotes = sum(sum(p["proveedores"].values()) for p in PRODUCTOS.values())
dias_posibles = (FAB_FIN - FAB_INICIO).days
fechas_fab = sorted(FAB_INICIO + timedelta(days=int(d))
                    for d in rng.choice(dias_posibles, size=total_lotes, replace=False))
asignacion = [(prod, prov) for prod, info in PRODUCTOS.items()
              for prov, n in info["proveedores"].items() for _ in range(n)]
rng.shuffle(asignacion)

filas, etiquetas = [], []

for fab, (producto, proveedor) in zip(fechas_fab, asignacion):
    info = PRODUCTOS[producto]
    perfil = PERFILES[proveedor]
    mult = MULT_VARIACION[perfil]
    R = info["rangos"]
    decl = info["declarado"]
    fila = dict.fromkeys(CODIGOS)
    tipos_anomalia, etapas_anomalia, params_anomalia = [], [], []

    # Deriva: crece con los años a partir de INICIO_DERIVA (solo PROV-C)
    anios_deriva = max(0.0, (fab - INICIO_DERIVA).days / 365.25) if perfil == "deriva" else 0.0
    if anios_deriva > 0.5:
        tipos_anomalia.append("deriva_proveedor")

    # --- Información general ---
    venc = fab.replace(year=fab.year + 2) if not (fab.month == 2 and fab.day == 29) else fab + timedelta(days=730)
    fila.update(producto=producto, formulacion=info["formulacion"], ingrediente_activo=info["ia"],
                presentacion=info["presentacion"], lote=f"{fab.year}0{fab.month:02d}{fab.day:02d}",
                proveedor=proveedor, fecha_fabricacion=fab, fecha_vencimiento=venc)

    # Valores "verdaderos" del lote (centro de cada parámetro)
    def centro(rango, pos=0.5):
        return rango[0] + (rango[1] - rango[0]) * pos

    ph_base = rng.normal(centro(R["ph"], 0.48), (R["ph"][1] - R["ph"][0]) / 11 * mult)
    ph_base += 0.38 * anios_deriva * (R["ph"][1] - R["ph"][0]) / 2.33   # deriva hacia arriba
    dens_base = (rng.normal(centro(R["densidad"]), (R["densidad"][1] - R["densidad"][0]) / 10 * mult)
                 if R["densidad"] else None)
    esp_base = ruido_espuma(R["espuma"][1], mult)
    susp_lo = R["suspensibilidad"][0]
    susp_base = min(100.0, rng.normal(susp_lo + (100 - susp_lo) * 0.55, (100 - susp_lo) / 8 * mult))

    # --- COA ---
    coa_fecha = fab + timedelta(days=DIAS_COA)
    tol = tolerancia_fao(decl)
    if perfil == "discrepancia_COA":
        coa_ia = decl + tol * rng.uniform(0.30, 0.55)   # declara bastante más de lo que entrega
    else:
        coa_ia = decl + tol * rng.uniform(0.0, 0.30)    # igual al declarado o un poco más
    fila.update(
        coa_fecha=coa_fecha,
        coa_ia1=round(coa_ia, 1),
        coa_densidad=round(dens_base + rng.normal(0, 0.003), 3) if dens_base else None,
        coa_ph=round(ph_base + rng.normal(0, 0.05), 2),
        coa_espuma=round(max(0, esp_base + rng.normal(0, R["espuma"][1] * 0.05)), 1),
        coa_susp=round(min(100, susp_base + abs(rng.normal(0.5, 0.4))), 1),
    )
    coa_fuera = any([fuera(fila["coa_ph"], R["ph"]), fuera(fila["coa_densidad"], R["densidad"]),
                     fuera(fila["coa_espuma"], R["espuma"]), fuera(fila["coa_susp"], R["suspensibilidad"])])
    fila["coa_obs"] = obs_texto(elegir_observacion(coa_fuera, False, "coa", perfil))

    # --- ORIGEN (con envejecimiento acelerado) ---
    origen_fecha = coa_fecha + timedelta(days=DIAS_ORIGEN)
    if origen_fecha <= FECHA_CORTE:
        if perfil == "discrepancia_COA":
            ia_origen = decl * (1 + rng.normal(0.002, 0.005))
        else:
            ia_origen = coa_ia * (1 - abs(rng.normal(0.003, 0.002)))
            if ia_origen < decl:                       # baja por decimales, no del declarado
                ia_origen = decl * (1 + rng.uniform(0.0, 0.004))

        if perfil == "degradacion_rapida":
            degr = rng.normal(0.042, 0.012)
        elif perfil == "deriva":
            degr = rng.normal(0.010 + 0.012 * anios_deriva, 0.004)
        else:
            degr = rng.normal(0.010, 0.004 * mult)
        degr = max(0.0, degr)

        ph_o = ph_base + rng.normal(0, 0.04)
        fila.update(
            origen_fecha=origen_fecha,
            origen_ia1=round(ia_origen, 1),
            origen_ia1_ea=round(ia_origen * (1 - degr), 1),
            origen_ph=round(ph_o, 2),
            origen_ph_ea=round(ph_o + rng.normal(-0.08, 0.06) - (0.15 if perfil == "degradacion_rapida" else 0), 2),
            origen_densidad=round(dens_base + rng.normal(0, 0.002), 3) if dens_base else None,
            origen_espuma=round(max(0, esp_base + rng.normal(0, R["espuma"][1] * 0.05)), 1),
            origen_espuma_ea=round(max(0, esp_base + abs(rng.normal(R["espuma"][1] * 0.08, R["espuma"][1] * 0.06))), 1),
            origen_susp_ia1=round(min(100, susp_base + rng.normal(0, 0.4)), 1),
            origen_susp_ia1_ea=round(min(100, susp_base - abs(rng.normal(1.0, 0.8)) * (2.5 if perfil == "degradacion_rapida" else 1)), 1),
        )

    # --- CHECK LIST (llegada al almacén) ---
    check_fecha = coa_fecha + timedelta(days=DIAS_CHECKLIST)
    if check_fecha <= FECHA_CORTE:
        esp_c = max(0, esp_base + rng.normal(0, R["espuma"][1] * 0.06))
        susp_c = min(100, susp_base + rng.normal(-0.2, 0.5))
        fila.update(
            checklist_fecha=check_fecha,
            checklist_densidad=round(dens_base + rng.normal(0, 0.002), 3) if dens_base else None,
            checklist_ph=round(ph_base + rng.normal(-0.02, 0.05), 2),
            checklist_espuma=round(esp_c, 1),
            checklist_espuma_ea=round(esp_c + abs(rng.normal(R["espuma"][1] * 0.08, R["espuma"][1] * 0.06)), 1),
            checklist_susp=round(susp_c, 1),
            checklist_susp_ea=round(susp_c - abs(rng.normal(1.0, 0.8)) * (2.5 if perfil == "degradacion_rapida" else 1), 1),
        )

    # --- Seguimientos 9, 15 y 21 meses ---
    # Parte de los lotes se despacha antes y ya no tiene seguimiento.
    vendido = rng.choice(["nunca", "antes_9", "antes_15", "antes_21"], p=[0.70, 0.05, 0.10, 0.15])
    paso_ph = -0.03 - (0.20 if perfil == "degradacion_rapida" else 0) + (0.05 * anios_deriva if perfil == "deriva" else 0)
    for etapa, dias, n_paso in (("m9", DIAS_9M, 1), ("m15", DIAS_15M, 2), ("m21", DIAS_21M, 3)):
        prog = fab + timedelta(days=dias)
        fila[f"{etapa}_fecha_programada"] = prog
        analisis = prog + timedelta(days=DIAS_ANALISIS)
        despachado = ((vendido == "antes_9") or (vendido == "antes_15" and etapa != "m9")
                      or (vendido == "antes_21" and etapa == "m21"))
        if analisis > FECHA_CORTE or despachado:
            continue
        fila[f"{etapa}_fecha_analisis"] = analisis
        fila[f"{etapa}_ph"] = round(ph_base + paso_ph * n_paso + rng.normal(0, 0.05 * mult), 2)
        if dens_base:
            fila[f"{etapa}_densidad"] = round(dens_base + rng.normal(0.001 * n_paso, 0.002), 3)
        if etapa == "m15":
            nominal = info["presentacion"] * (dens_base if dens_base else 1.0)
            esp_15 = max(0, esp_base + rng.normal(R["espuma"][1] * 0.03, R["espuma"][1] * 0.06))
            susp_15 = min(100, susp_base + rng.normal(-0.6, 0.6) * (2 if perfil == "degradacion_rapida" else 1))
            fila.update(
                m15_peso=round(nominal * (1 + rng.normal(0, 0.004)), 2),
                m15_espuma=round(esp_15, 1),
                m15_espuma_ea=round(esp_15 + abs(rng.normal(R["espuma"][1] * 0.08, R["espuma"][1] * 0.06)), 1),
                m15_susp=round(susp_15, 1),
                m15_susp_ea=round(susp_15 - abs(rng.normal(1.2, 0.9)) * (2.5 if perfil == "degradacion_rapida" else 1), 1),
            )

    # --- Anomalías inyectadas al azar (para evaluar la detección) ---
    PARES_EA = {"origen_ph": "origen_ph_ea", "origen_espuma": "origen_espuma_ea",
                "origen_susp_ia1": "origen_susp_ia1_ea", "checklist_espuma": "checklist_espuma_ea",
                "checklist_susp": "checklist_susp_ea", "m15_espuma": "m15_espuma_ea", "m15_susp": "m15_susp_ea"}
    antes = {k: fila[k] for k in PARES_EA}
    sorteo = rng.random()
    if sorteo < 0.05 and fila["origen_fecha"] is not None:
        # Valor fuera de especificación en una etapa y un parámetro al azar
        opciones = [(e, p) for e, p in [("origen", "ph"), ("origen", "espuma"), ("origen", "susp_ia1"),
                                        ("checklist", "ph"), ("checklist", "susp"),
                                        ("m9", "ph"), ("m15", "ph"), ("m15", "susp"), ("m21", "ph")]
                    if fila.get(f"{e}_{p}") is not None]
        if opciones:
            e, p = opciones[rng.integers(len(opciones))]
            clave = f"{e}_{p}"
            if p == "ph":
                lo, hi = R["ph"]
                fila[clave] = round(hi + rng.uniform(0.1, 0.6), 2) if rng.random() < 0.5 else round(lo - rng.uniform(0.1, 0.6), 2)
            elif p == "espuma":
                fila[clave] = round(R["espuma"][1] * rng.uniform(1.2, 2.0), 1)
            else:
                fila[clave] = round(R["suspensibilidad"][0] - rng.uniform(1.5, 6.0), 1)
            tipos_anomalia.append("fuera_especificacion")
            etapas_anomalia.append(e)
            params_anomalia.append(p)
    elif sorteo < 0.08 and fila["origen_fecha"] is not None:
        # Combinación atípica: todo dentro de especificación, pero cerca de los bordes a la vez
        lo, hi = R["ph"]
        fila["origen_ph"] = round(hi - (hi - lo) * rng.uniform(0.02, 0.05), 2)
        fila["origen_espuma"] = round(R["espuma"][1] * rng.uniform(0.90, 0.98), 1)
        fila["origen_susp_ia1"] = round(R["suspensibilidad"][0] + (100 - R["suspensibilidad"][0]) * rng.uniform(0.02, 0.06), 1)
        if R["densidad"]:
            dlo, dhi = R["densidad"]
            fila["origen_densidad"] = round(dlo + (dhi - dlo) * rng.uniform(0.02, 0.05), 3)
        tipos_anomalia.append("combinacion_atipica")
        etapas_anomalia.append("origen")
        params_anomalia.append("ph+espuma+suspensibilidad" + ("+densidad" if R["densidad"] else ""))
    elif sorteo < 0.10 and fila["origen_fecha"] is not None:
        # Discrepancia puntual entre COA y laboratorio
        fila["origen_ia1"] = round(decl * (1 - rng.uniform(0.02, 0.04)), 1)
        fila["origen_ia1_ea"] = round(fila["origen_ia1"] * (1 - rng.uniform(0.005, 0.015)), 1)
        tipos_anomalia.append("discrepancia_COA_puntual")
        etapas_anomalia.append("origen")
        params_anomalia.append("ia1")

    # Si una anomalía cambió un valor, el resultado tras el envejecimiento acelerado
    # se desplaza lo mismo (el lote ya era distinto antes del ensayo).
    for base, ea in PARES_EA.items():
        if antes[base] is not None and fila[ea] is not None and fila[base] != antes[base]:
            nuevo = fila[ea] + (fila[base] - antes[base])
            if "susp" in base:
                nuevo = min(100.0, nuevo)
            if "espuma" in base:
                nuevo = max(0.0, nuevo)
            fila[ea] = round(nuevo, 2 if base.endswith("_ph") else 1)

    if perfil == "degradacion_rapida" and fila["origen_ia1"] is not None:
        if fila["origen_ia1_ea"] / fila["origen_ia1"] < 0.95:
            tipos_anomalia.append("baja_estabilidad_EA")
    if perfil == "degradacion_rapida" and any(fuera(fila[f"{e}_ph"], R["ph"]) for e in ("m9", "m15", "m21")):
        tipos_anomalia.append("deterioro_en_almacen")
    if perfil == "discrepancia_COA" and fila["origen_ia1"] is not None:
        if fila["origen_ia1"] < decl:
            tipos_anomalia.append("discrepancia_COA")

    # --- Observaciones de cada etapa (coherentes con los valores finales) ---
    def evaluar(etapa):
        g = lambda k: fila.get(f"{etapa}_{k}")
        chequeos = [fuera(g("ph"), R["ph"]), fuera(g("densidad"), R["densidad"]),
                    fuera(g("espuma"), R["espuma"]), fuera(g("susp"), R["suspensibilidad"]),
                    fuera(g("susp_ia1"), R["suspensibilidad"])]
        severo = False
        if etapa == "origen":
            chequeos.append(g("ia1") is not None and g("ia1") < decl)
            ratio = g("ia1_ea") / g("ia1") if g("ia1") else 1
            chequeos.append(ratio < 0.95)
        if g("ph") is not None and R["ph"]:
            lo, hi = R["ph"]
            severo = g("ph") > hi + 0.3 or g("ph") < lo - 0.3
        return any(chequeos), severo

    for etapa in ("origen", "checklist", "m9", "m15", "m21"):
        fecha_col = f"{etapa}_fecha" if etapa in ("origen", "checklist") else f"{etapa}_fecha_analisis"
        if fila[fecha_col] is None:
            continue
        fuera_spec, severo = evaluar(etapa)
        fila[f"{etapa}_obs"] = obs_texto(elegir_observacion(fuera_spec, severo, etapa, perfil))

    filas.append(fila)
    etiquetas.append(dict(
        lote=fila["lote"], producto=producto, proveedor=proveedor, perfil_proveedor=perfil,
        anomalia_inyectada=int(bool(tipos_anomalia)),
        tipo_anomalia="; ".join(dict.fromkeys(tipos_anomalia)),
        etapa=", ".join(etapas_anomalia), parametro=", ".join(params_anomalia),
    ))

df = pd.DataFrame(filas, columns=CODIGOS)
df_etiquetas = pd.DataFrame(etiquetas)

# ---------------------------------------------------------------------------
# 6. Hojas de apoyo
# ---------------------------------------------------------------------------
spec_filas = []
for prod, info in PRODUCTOS.items():
    decl, tol = info["declarado"], tolerancia_fao(info["declarado"])
    spec_filas.append(dict(producto=prod, parametro="contenido_ia", minimo=decl, maximo=round(decl + tol, 1),
                           unidad=info["unidad_ia"], criterio="No debe ser menor al declarado (criterio interno)",
                           fao_minimo=round(decl - tol, 1), fao_maximo=round(decl + tol, 1),
                           fuente="Indicado por el usuario + tolerancia Manual FAO/WHO"))
    spec_filas.append(dict(producto=prod, parametro="contenido_ia_ea_relativo", minimo=95, maximo=None,
                           unidad="% del valor antes del almacenamiento",
                           criterio="Tras envejecimiento acelerado (CIPAC MT 46.3)",
                           fao_minimo=95, fao_maximo=None, fuente="Criterio FAO/WHO para estabilidad a temperatura elevada"))
    for par, unidad in (("densidad", "g/mL"), ("ph", ""), ("espuma", "mL"), ("suspensibilidad", "%")):
        rango = info["rangos"][par]
        if rango is None:
            continue
        spec_filas.append(dict(producto=prod, parametro=par, minimo=rango[0], maximo=rango[1], unidad=unidad,
                               criterio="Rango de aceptación", fao_minimo=None, fao_maximo=None,
                               fuente=info["fuente"]))
    spec_filas.append(dict(producto=prod, parametro="peso_relativo", minimo=98, maximo=102,
                           unidad="% del peso neto nominal", criterio="Control de contenido neto a 15 meses",
                           fao_minimo=None, fao_maximo=None, fuente="SUPUESTO - confirmar"))
df_spec = pd.DataFrame(spec_filas)

df_prod = pd.DataFrame([dict(producto=p, formulacion=i["formulacion"], ingrediente_activo=i["ia"],
                             contenido_declarado=i["declarado"], unidad=i["unidad_ia"],
                             presentacion=i["presentacion"], unidad_presentacion="L" if i["liquido"] else "kg",
                             proveedores=", ".join(i["proveedores"]))
                        for p, i in PRODUCTOS.items()])
df_hall = pd.DataFrame([dict(tipo=k, descripcion=v, puntaje=k) for k, v in HALLAZGOS.items()])
df_dicc = pd.DataFrame([dict(columna_excel=get_column_letter(i + 1), grupo=g, nombre_excel=n,
                             nombre_codigo=c, tipo=t, unidad=u, descripcion=d)
                        for i, (g, n, c, t, u, d) in enumerate(COLUMNAS)])

leeme = [
    "DATOS SINTÉTICOS - PROYECTO FINAL DIPLOMADO EN INTELIGENCIA ARTIFICIAL",
    "",
    "Todos los valores de este archivo son SIMULADOS. No corresponden a lotes, análisis ni proveedores reales.",
    "Los proveedores están codificados (PROV-A a PROV-E) para proteger la confidencialidad.",
    f"Generado con generar_datos_sinteticos.py, semilla {SEMILLA}, fecha de corte {FECHA_CORTE:%d/%m/%Y}.",
    f"Total de lotes: {len(df)}, fabricados entre {FAB_INICIO:%d/%m/%Y} y {FAB_FIN:%d/%m/%Y}.",
    "",
    "HOJAS",
    "SIGCA_Lotes: una fila por lote, una columna por variable (misma estructura que SIGCA). Los datos empiezan en la fila 3.",
    "Especificaciones: rangos de aceptación por producto y parámetro (formato largo, listo para Python).",
    "Productos: datos generales de cada producto.",
    "Hallazgos: tipos de hallazgo y su puntaje sobre 10.",
    "Diccionario: nombre de cada columna en Excel y su nombre en código (para leer el archivo desde Python).",
    "Etiquetas_sinteticas: la 'respuesta correcta' (perfil de cada proveedor y anomalías inyectadas). Solo existe porque los datos son simulados y sirve para evaluar los modelos. NO forma parte de SIGCA.",
    "",
    "REGLAS DE FECHAS",
    "Vencimiento = fabricación + 2 años. COA = fabricación + 1 día. Origen = COA + 14 días. Check list = COA + 95 días.",
    "9 meses = fabricación + 273 días; 15 meses = + 456; 21 meses = + 638. El análisis se registra 3 días después de la fecha programada.",
    "Las celdas vacías significan que el análisis aún no ocurrió (fecha posterior al corte), que el lote se despachó antes o que el parámetro no aplica.",
    "",
    "SUPUESTOS A CONFIRMAR",
    "1. MANCOPARTS (WP): el archivo original no traía rangos; se usaron pH 6,0-9,0, espuma 0-20 mL y suspensibilidad 60-100 %.",
    "2. Peso (15 meses): se interpretó como peso neto del envase en kg (líquidos: volumen x densidad; sólidos: presentación).",
    "3. En la fila de ejemplo, la fecha de análisis del COA quedó un día después del VENCIMIENTO; se interpretó como un día después de la FABRICACIÓN.",
    "4. En la fila de ejemplo, el seguimiento de 21 meses usaba fabricación + 538 días (unos 17,7 meses); se usó + 638 días (21 meses).",
    "5. Las columnas de IA 2 quedan vacías porque los cinco productos tienen un solo ingrediente activo.",
    "6. Densidad no aplica a GLIFORTE MAX (WG) ni a MANCOPARTS (WP).",
]

# ---------------------------------------------------------------------------
# 7. Escritura del Excel con formato
# ---------------------------------------------------------------------------
COLORES_GRUPO = {
    "INFORMACIÓN GENERAL": "FFD9D9D9",
    "CERTIFICADO DE ANÁLISIS (COA)": "FFFCE4D6",
    "Análisis terciarizado en ORIGEN": "FFC5DDF1",
    "CHECK LIST": "FFE2EFDA",
    "SEGUIMIENTO 9 MESES": "FFB9A1FD",
    "SEGUIMIENTO 15 MESES": "FFE7FFF5",
    "SEGUIMIENTO 21 MESES": "FFFFF2CC",
}
borde = Border(*(Side(style="thin", color="FFBFBFBF"),) * 4)

wb = Workbook()
ws = wb.active
ws.title = "SIGCA_Lotes"

# Fila 1: grupos (celdas combinadas). Fila 2: nombres de columnas.
col = 1
for grupo in dict.fromkeys(c[0] for c in COLUMNAS):
    n = sum(1 for c in COLUMNAS if c[0] == grupo)
    ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n - 1)
    celda = ws.cell(row=1, column=col, value=grupo)
    for j in range(col, col + n):
        ws.cell(row=1, column=j).fill = PatternFill("solid", fgColor=COLORES_GRUPO[grupo])
        ws.cell(row=2, column=j).fill = PatternFill("solid", fgColor=COLORES_GRUPO[grupo])
    celda.font = Font(bold=True)
    celda.alignment = Alignment(horizontal="center", vertical="center")
    col += n

for j, (grupo, nombre, *_rest) in enumerate(COLUMNAS, start=1):
    c = ws.cell(row=2, column=j, value=nombre)
    c.font = Font(bold=True)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = borde
    ws.column_dimensions[get_column_letter(j)].width = 15 if j > 3 else 22

ws.column_dimensions["C"].width = 34
ws.row_dimensions[2].height = 45

for i, fila in enumerate(df.itertuples(index=False), start=3):
    for j, (valor, (_, _, codigo, tipo, _, _)) in enumerate(zip(fila, COLUMNAS), start=1):
        if valor is None or (isinstance(valor, float) and np.isnan(valor)):
            continue
        c = ws.cell(row=i, column=j, value=valor)
        if tipo == "fecha":
            c.number_format = "dd/mm/yyyy"
        if codigo.endswith("_obs") and str(valor).startswith("HALLAZGO"):
            c.font = Font(color="FFC00000")

ws.freeze_panes = "F3"

for nombre_hoja, tabla in (("Especificaciones", df_spec), ("Productos", df_prod),
                           ("Hallazgos", df_hall), ("Diccionario", df_dicc),
                           ("Etiquetas_sinteticas", df_etiquetas)):
    h = wb.create_sheet(nombre_hoja)
    h.append(list(tabla.columns))
    for c in h[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFD9E1F2")
    for registro in tabla.itertuples(index=False):
        h.append([None if (isinstance(v, float) and np.isnan(v)) else v for v in registro])
    for j, nombre_col in enumerate(tabla.columns, start=1):
        largo = max([len(str(nombre_col))] + [len(str(v)) for v in tabla.iloc[:, j - 1].tolist()])
        h.column_dimensions[get_column_letter(j)].width = min(60, max(12, largo + 2))
    h.freeze_panes = "A2"

h = wb.create_sheet("LEEME", 0)
for linea in leeme:
    h.append([linea])
h["A1"].font = Font(bold=True, size=13)
for fila_titulo in ("HOJAS", "REGLAS DE FECHAS", "SUPUESTOS A CONFIRMAR"):
    for c in h["A"]:
        if c.value == fila_titulo:
            c.font = Font(bold=True)
h.column_dimensions["A"].width = 140

wb.active = 1
ARCHIVO_SALIDA.parent.mkdir(parents=True, exist_ok=True)
wb.save(ARCHIVO_SALIDA)
print(f"Excel creado: {ARCHIVO_SALIDA} ({len(df)} lotes)")

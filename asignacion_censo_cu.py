# -*- coding: utf-8 -*-
"""
AUTOMATIZACIÓN DE LA ASIGNACIÓN DEL CENSO DE COORDENADA URBANA
CAMACOL Bogotá y Cundinamarca - Departamento de Estudios Económicos e Información

Implementa el "Manual de procedimiento: Asignación del Censo de Coordenada Urbana"
(fases A a E) en tres etapas:

  1) priorizar   -> Fases A, B y C (pasos 1 a 10). Genera el archivo de priorización
                    de zonas con una sugerencia de zonas presenciales, listo para la
                    reunión con Rubi.
  2) asignar     -> Fases C (pasos 12 a 14), D y E. Lee las zonas definidas en la
                    reunión, asigna presencial, telefónica e informes, balancea,
                    valida y genera la base final para Cristian.
  3) consolidado -> Agrega al consolidado de zonas visitadas las zonas asignadas
                    presencialmente en el periodo (hacerlo cuando terminen las visitas).

USO: guardar este archivo en la misma carpeta de los insumos y ejecutarlo
(botón Run de VS Code o desde la terminal):
    python asignacion_censo_cu.py                      -> menú interactivo
    python asignacion_censo_cu.py priorizar  [--periodo 2026-11]
    python asignacion_censo_cu.py asignar    [--periodo 2026-11] [--auto]
    python asignacion_censo_cu.py consolidado [--periodo 2026-11]

Requisitos: Python 3.10+ con pandas y openpyxl (pip install pandas openpyxl).
Para cambiar personal, metas de carga o criterios: editar solo la sección CONFIGURACIÓN.

ESTRUCTURA DE CARPETAS (dentro de la carpeta del script):
    Asignacion_Formulario*.xlsx            base que envía Cristian (se toma la más reciente)
    Consolidado_zonas_visitadas*.xlsx      consolidado de zonas visitadas
    Historicos\\                            bases de asignación de meses anteriores (opcional)
    Maestro_empresas_telefonicas.xlsx      empresa -> Jennifer / Valentina (se crea solo)
    Salidas\\AAAA-MM\\                       resultados de cada periodo
"""
from __future__ import annotations

import argparse
import random
import re
import shutil
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

# CONFIGURACIÓN (ajustar aquí cuando cambie el personal o los criterios)
RUTA_BASE = Path(__file__).resolve().parent

# Palabras que debe contener el nombre de cada insumo (sin importar mayúsculas, tildes,
# espacios o guiones). Si hay varios que coinciden, se toma el modificado más recientemente.
PALABRAS_BASE = ["Asignacion", "Formulario"]
PALABRAS_CONSOLIDADO = ["Consolidado"]
CARPETA_HISTORICOS = "Historicos"
CARPETA_SALIDAS = "Salidas"
ARCHIVO_MAESTRO = "Maestro_empresas_telefonicas.xlsx"


##todas las etapas de los marcadores no solo una 

# Personal (rota cada 3 o 4 meses: actualizar estas listas)
ENCUESTADORES_PRESENCIALES = ["David", "Sebastian", "Rubis", "Mayuri", "Yeison", "Yolanda"]
ENCUESTADORAS_TELEFONICAS = ["Jennifer", "Valentina"]
RESPONSABLE_INFORMES = "Maritza"

# Carga presencial por encuestador
META_MIN = 120
META_MAX = 122
TOLERANCIA_BALANCEO = 3  # diferencia máxima aceptada entre el más y el menos cargado

# Textos que se escriben en la columna "Modalidad recolección"
MODALIDAD_INFORMES = "Digital"
MODALIDAD_PRESENCIAL = "Presencial"
MODALIDAD_TELEFONICA = "Telefónico"

# Columna "Duplicado Informe": a los proyectos de informes CON alerta que quedan con un
# encuestador presencial o telefónico se les marca también la responsable de informes.
# Si la base no trae la columna, se agrega al final. Poner None para no usarla.
COLUMNA_DUPLICADO = "Duplicado Informe"

# Nombres posibles de la columna de encuestador en las bases históricas
COLUMNAS_ENCUESTADOR_HISTORICO = ["Encuestadora", "Encuestador"]

# Proyectos que Cristian ya descartó en sus validaciones previas (etapas paralizadas,
# saldo en cero, etc.): llegan con este valor en la columna de encuestador. Se respetan:
# no se asignan, no cuentan en zonas ni cargas y quedan sin modalidad.
VALOR_SIN_ASIGNAR = "Sin asignar"
RESPETAR_SIN_ASIGNAR = False



# Empresa considerada "sin empresa" (se comparan sin tildes y en mayúscula)
VALORES_SIN_EMPRESA = {"", "NINGUNA", "NINGUNO", "PARTICULAR", "PROVISIONAL", "SIN DEFINIR",
                       "NO REGISTRA", "NAN", "N/A", "NA"} 
# Si la vendedora está vacía/Ninguna/Particular, usar la constructora antes de
# declarar el proyecto "sin empresa"
USAR_CONSTRUCTORA_SI_VENDEDORA_VACIA = True

# Puntaje de prioridad por zona (suman 1)
PESO_ALERTAS = 0.50    # número de proyectos con alguna alerta
PESO_DENSIDAD = 0.20   # % de proyectos de la zona con alerta
PESO_TIEMPO = 0.30     # meses sin visita
TOPE_MESES = 6         # a partir de aquí el tiempo sin visita ya no suma más
MESES_ALERTA_TIEMPO = 2  # referencia del manual: 2 o 3 meses o más sin visita
# Zonas más pequeñas que esto y sin alertas no se sugieren (no justifican el desplazamiento)
MIN_PROYECTOS_ZONA_SUGERIDA = 5

# Columnas de la base de Cristian
COL = {
    "codigo": "codigo",
    "departamento": "departamento",
    "zona": "zona",
    "vendedora": "compania_vendedora",
    "constructora": "compania_constructora",
    "alerta_equilibrio": "Preventa_Equi",
    "alerta_ini_ventas": "Uni_IniVentas",
    "alerta_ini_constr": "Uni_IniConstr",
    "info_digital": "Info_Digital",
    "encuestador": "Encuestadora",
    "modalidad": "Modalidad recolección",
}

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]

# UTILIDADES
COLOR_ENCABEZADO = PatternFill("solid", fgColor="1F4E78")
COLOR_SI = PatternFill("solid", fgColor="E2EFDA")
COLOR_EDITABLE = PatternFill("solid", fgColor="FFF2CC")


def norm(texto) -> str:
    """Mayúsculas, sin tildes y con espacios simples."""
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().upper()


def codigo_zona(zona) -> str:
    """'62 - MADRID ' -> '62'; '230-GACHANCIPA' -> '230'; '66 TABIO' -> '66'."""
    m = re.match(r"\s*(\d+)", str(zona))
    return str(int(m.group(1))) if m else norm(zona)


def mes_a_numero(mes) -> int | None:
    n = norm(mes)
    for i, m in enumerate(MESES, start=1):
        if norm(m) == n:
            return i
    return None


def periodo_texto(p: pd.Period) -> str:
    return f"{MESES[p.month - 1]} {p.year}"


def encontrar_archivo(carpeta: Path, palabras: list[str]) -> Path:
    """Busca en la carpeta el Excel más reciente cuyo nombre contenga todas las palabras clave.
    No distingue mayúsculas, tildes, espacios, guiones ni guiones bajos."""
    clave = lambda s: re.sub(r"[^A-Z0-9]", "", norm(s))
    excels = [p for p in carpeta.iterdir()
              if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$")]
    candidatos = [p for p in excels
                  if all(clave(w) in clave(p.stem) for w in palabras)
                  and "FINAL" not in clave(p.stem) and "RESPALDO" not in clave(p.stem)]
    if not candidatos:
        lista = "\n".join(f"    - {p.name}" for p in sorted(excels)) or "    (no hay archivos Excel)"
        sys.exit(f"\nERROR: no se encontró en la carpeta un Excel cuyo nombre contenga: {', '.join(palabras)}\n"
                 f"  Carpeta: {carpeta}\n  Excel encontrados:\n{lista}\n"
                 "  Renombre el archivo o ajuste PALABRAS_BASE / PALABRAS_CONSOLIDADO en la configuración.")
    return max(candidatos, key=lambda p: p.stat().st_mtime)


def formatear_hoja(ws, anchos_max=45):
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = COLOR_ENCABEZADO
        celda.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.freeze_panes = "A2"
    for col in ws.columns:
        largo = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(10, largo + 2), anchos_max)
    ws.row_dimensions[1].height = 32


def escribir_excel(ruta: Path, hojas: dict[str, pd.DataFrame]):
    with pd.ExcelWriter(ruta, engine="openpyxl") as xw:
        for nombre, df in hojas.items():
            df.to_excel(xw, sheet_name=nombre[:31], index=False)
            formatear_hoja(xw.sheets[nombre[:31]])

def guardar_seguro(wb, ruta: Path):
    try:
        wb.save(ruta)
    except PermissionError:
        sys.exit(f"\nERROR: no se pudo guardar '{ruta.name}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.")


# FASE A. CARGA Y PREPARACIÓN DE LA BASE PRINCIPAL
def empresa_telefonica(vendedora, constructora) -> tuple[str, str]:
    v = norm(vendedora)
    if v not in VALORES_SIN_EMPRESA:
        return v, "Vendedora"
    if USAR_CONSTRUCTORA_SI_VENDEDORA_VACIA:
        c = norm(constructora)
        if c not in VALORES_SIN_EMPRESA:
            return c, "Constructora"
    return "", "Sin empresa"


def cargar_base(ruta: Path) -> pd.DataFrame:
    df = pd.read_excel(ruta, sheet_name=0, dtype={COL["codigo"]: str})
    faltantes = [c for k, c in COL.items() if c not in df.columns and k != "modalidad"]
    if faltantes:
        raise ValueError(f"A la base le faltan columnas: {faltantes}")
    if COL["modalidad"] not in df.columns:
        df[COL["modalidad"]] = None

    df[COL["codigo"]] = df[COL["codigo"]].astype(str).str.strip()
    dup = df[COL["codigo"]].duplicated(keep=False)
    if dup.any():
        print(f"  ATENCIÓN: {dup.sum()} filas con código de proyecto repetido: "
              f"{sorted(df.loc[dup, COL['codigo']].unique())[:10]}")

    num = lambda c: pd.to_numeric(df[COL[c]], errors="coerce").fillna(0)
    df["_alerta_equilibrio"] = num("alerta_equilibrio") > 0
    df["_alerta_ini_ventas"] = num("alerta_ini_ventas") > 0
    df["_alerta_ini_constr"] = num("alerta_ini_constr") > 0
    df["_alguna_alerta"] = df[["_alerta_equilibrio", "_alerta_ini_ventas", "_alerta_ini_constr"]].any(axis=1)
    df["_informe"] = num("info_digital") == 1
    df["_zona_cod"] = df[COL["zona"]].map(codigo_zona)
    df["_ambito"] = df[COL["departamento"]].map(lambda d: "Bogotá" if "BOGOTA" in norm(d) else "Cundinamarca")
    emp = [empresa_telefonica(v, c) for v, c in zip(df[COL["vendedora"]], df[COL["constructora"]])]
    df["_empresa"] = [e for e, _ in emp]
    df["_empresa_origen"] = [o for _, o in emp]
    df["_sin_empresa"] = df["_empresa"] == ""
    # Fase B, pasos 5 a 7: base duplicada = todo menos informes sin alerta
    df["_excluido"] = (df[COL["encuestador"]].map(norm) == norm(VALOR_SIN_ASIGNAR)) & RESPETAR_SIN_ASIGNAR
    df["_base_trabajo"] = ~(df["_informe"] & ~df["_alguna_alerta"]) & ~df["_excluido"]
    return df


def tabla_vendedoras(df: pd.DataFrame, maestro: dict[str, str]) -> pd.DataFrame:
    """Paso 2 y 3: compañías vendedoras, número de proyectos y encuestadora histórica."""
    t = (df.assign(_vend=df[COL["vendedora"]].fillna("(vacío)"))
           .groupby("_vend")
           .agg(Proyectos=(COL["codigo"], "count"),
                De_informes=("_informe", "sum"),
                Con_alerta=("_alguna_alerta", "sum"))
           .reset_index().rename(columns={"_vend": "Compañía vendedora"})
           .sort_values("Proyectos", ascending=False))
    t["Encuestadora histórica"] = t["Compañía vendedora"].map(lambda e: maestro.get(norm(e), ""))
    return t


# CONSOLIDADO DE ZONAS VISITADAS
def _bloques_anio(ws) -> list[tuple[int, int, int]]:
    """Devuelve [(fila_anio, columna_inicio, anio)] de las hojas Bogotá / Cundinamarca."""
    bloques = []
    for fila in ws.iter_rows(min_row=1, max_row=6):
        for c in fila:
            if isinstance(c.value, (int, float)) and 2000 <= c.value <= 2100:
                bloques.append((c.row, c.column, int(c.value)))
    return bloques


def _hojas_detalle(wb):
    for ws in wb.worksheets:
        n = norm(ws.title)
        if "BOGOTA" in n:
            yield "Bogotá", ws
        elif "CUNDINAMARCA" in n:
            yield "Cundinamarca", ws


def leer_visitas(ruta: Path) -> pd.DataFrame:
    """Lee el detalle de visitas (hojas Bogotá y Cundinamarca) y la hoja General."""
    wb = load_workbook(ruta, data_only=True)
    registros = []
    anio_min = None
    for ambito, ws in _hojas_detalle(wb):
        for fila_anio, col, anio in _bloques_anio(ws):
            anio_min = anio if anio_min is None else min(anio_min, anio)
            mes_actual = None
            for r in range(fila_anio + 2, ws.max_row + 1):
                mes = ws.cell(r, col).value
                zona = ws.cell(r, col + 1).value
                enc = ws.cell(r, col + 2).value
                obs = ws.cell(r, col + 3).value
                if mes_a_numero(mes):
                    mes_actual = mes_a_numero(mes)
                if not zona or not mes_actual:
                    continue
                if isinstance(obs, (int, float)):  # es el año de otro bloque
                    obs = None
                registros.append({
                    "ambito": ambito, "zona": str(zona).strip(), "zona_cod": codigo_zona(zona),
                    "periodo": pd.Period(year=anio, month=mes_actual, freq="M"),
                    "encuestador": str(enc).strip() if enc else "",
                    "gestionado": "NO FUE GESTIONADO" not in norm(obs),
                    "fuente": ws.title, "observacion": obs or "",
                })
    # Hoja General (marcas X). Se usa como complemento.
    if "General" in wb.sheetnames and anio_min:
        ws = wb["General"]
        encabezados = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        anio, mes_prev, col_periodo = anio_min, 0, {}
        for c, h in enumerate(encabezados, start=1):
            m = mes_a_numero(h)
            if m:
                if m <= mes_prev:
                    anio += 1
                col_periodo[c] = pd.Period(year=anio, month=m, freq="M")
                mes_prev = m
        for r in range(2, ws.max_row + 1):
            zona = ws.cell(r, 1).value
            if not zona:
                continue
            for c, p in col_periodo.items():
                if norm(ws.cell(r, c).value) == "X":
                    registros.append({"ambito": "", "zona": str(zona).strip(), "zona_cod": codigo_zona(zona),
                                      "periodo": p, "encuestador": "", "gestionado": True,
                                      "fuente": "General", "observacion": ""})
    return pd.DataFrame(registros)


def ultima_visita(visitas: pd.DataFrame) -> pd.DataFrame:
    v = visitas[visitas["gestionado"]]
    if v.empty:
        return pd.DataFrame(columns=["zona_cod", "ultimo_periodo", "ultimo_encuestador"])
    ult = v.groupby("zona_cod")["periodo"].max().rename("ultimo_periodo").reset_index()
    det = v[v["fuente"] != "General"].merge(ult, on="zona_cod")
    det = det[det["periodo"] == det["ultimo_periodo"]]
    enc = (det.groupby("zona_cod")["encuestador"]
              .apply(lambda s: ", ".join(sorted({x for x in s if x}))).rename("ultimo_encuestador"))
    return ult.merge(enc, on="zona_cod", how="left").fillna({"ultimo_encuestador": ""})


def periodo_por_defecto(visitas: pd.DataFrame) -> pd.Period:
    det = visitas[visitas["fuente"] != "General"]
    if det.empty:
        return pd.Period(datetime.today(), freq="M")
    return det["periodo"].max() + 1


# FASE B y C. TABLAS POR ZONA Y PRIORIZACIÓN
def tabla_zonas(df: pd.DataFrame, visitas: pd.DataFrame, periodo: pd.Period) -> pd.DataFrame:
    trabajo = df[df["_base_trabajo"]]
    t = (trabajo.groupby(["_ambito", "_zona_cod"])
         .agg(Zona=(COL["zona"], lambda s: s.astype(str).str.strip().mode().iat[0]),
              Proyectos=(COL["codigo"], "count"),
              Con_alguna_alerta=("_alguna_alerta", "sum"),
              Alerta_punto_equilibrio=("_alerta_equilibrio", "sum"),
              Alerta_inicio_ventas=("_alerta_ini_ventas", "sum"),
              Alerta_inicio_construccion=("_alerta_ini_constr", "sum"),
              Informes_con_alerta=("_informe", "sum"))
         .reset_index())
    t["Pct_con_alerta"] = (t["Con_alguna_alerta"] / t["Proyectos"]).round(3)

    ult = ultima_visita(visitas)
    t = t.merge(ult, left_on="_zona_cod", right_on="zona_cod", how="left").drop(columns="zona_cod")
    t["Meses_sin_visita"] = [
        (periodo - p).n if pd.notna(p) else None for p in t["ultimo_periodo"]
    ]
    t["Ultimo_mes_visitado"] = [periodo_texto(p) if pd.notna(p) else "Sin registro" for p in t["ultimo_periodo"]]
    t["ultimo_encuestador"] = t["ultimo_encuestador"].fillna("")

    meses_cap = t["Meses_sin_visita"].fillna(TOPE_MESES).clip(upper=TOPE_MESES).astype(float)
    max_alertas = max(t["Con_alguna_alerta"].max(), 1)
    max_dens = max(t["Pct_con_alerta"].max(), 1e-9)
    t["Puntaje"] = (PESO_ALERTAS * t["Con_alguna_alerta"] / max_alertas
                    + PESO_DENSIDAD * t["Pct_con_alerta"] / max_dens
                    + PESO_TIEMPO * meses_cap / TOPE_MESES).round(4)

    def motivo(r):
        m = []
        if r["Con_alguna_alerta"] >= t["Con_alguna_alerta"].quantile(0.75) and r["Con_alguna_alerta"] > 0:
            m.append("Muchas alertas")
        if pd.isna(r["Meses_sin_visita"]):
            m.append("Sin visita registrada")
        elif r["Meses_sin_visita"] >= MESES_ALERTA_TIEMPO + 1:
            m.append(f"{int(r['Meses_sin_visita'])} meses sin visita")
        return "; ".join(m)

    t["Motivo"] = t.apply(motivo, axis=1)
    t = t.sort_values(["Puntaje", "Con_alguna_alerta", "Proyectos"], ascending=False).reset_index(drop=True)
    t["Ranking"] = range(1, len(t) + 1)

    # Sugerencia: llenar la capacidad presencial con las zonas de mayor puntaje
    capacidad = round((META_MIN + META_MAX) / 2 * len(ENCUESTADORES_PRESENCIALES))
    acumulado, sugerencia, acum_col = 0, [], []
    for n, alertas in zip(t["Proyectos"], t["Con_alguna_alerta"]):
        vale_la_visita = n >= MIN_PROYECTOS_ZONA_SUGERIDA or alertas > 0
        if vale_la_visita and acumulado + n <= capacidad:
            acumulado += n
            sugerencia.append("SI")
        else:
            sugerencia.append("NO")
        acum_col.append(acumulado)
    t["ASIGNAR"] = sugerencia
    t["ENCUESTADOR_FIJO"] = ""
    t["Acumulado_sugerido"] = acum_col
    return t


def hoja_definicion(t: pd.DataFrame) -> pd.DataFrame:
    return t.rename(columns={"_ambito": "Ámbito", "_zona_cod": "Cod_zona",
                             "Con_alguna_alerta": "Con alguna alerta",
                             "Alerta_punto_equilibrio": "Alerta punto equilibrio",
                             "Alerta_inicio_ventas": "Alerta inicio ventas",
                             "Alerta_inicio_construccion": "Alerta inicio construcción",
                             "Informes_con_alerta": "Informes con alerta",
                             "Pct_con_alerta": "% con alerta",
                             "Ultimo_mes_visitado": "Último mes visitado",
                             "Meses_sin_visita": "Meses sin visita",
                             "ultimo_encuestador": "Último encuestador",
                             "Acumulado_sugerido": "Acumulado sugerido"})[
        ["Ranking", "Ámbito", "Cod_zona", "Zona", "Proyectos", "Con alguna alerta",
         "Alerta punto equilibrio", "Alerta inicio ventas", "Alerta inicio construcción",
         "Informes con alerta", "% con alerta", "Último mes visitado", "Meses sin visita",
         "Último encuestador", "Puntaje", "Motivo", "ASIGNAR", "ENCUESTADOR_FIJO", "Acumulado sugerido"]]


def pivote_ambito(df: pd.DataFrame, ambito: str) -> pd.DataFrame:
    """Paso 8: proyectos y alertas por zona sobre la base duplicada."""
    d = df[df["_base_trabajo"] & (df["_ambito"] == ambito)]
    p = (d.groupby(COL["zona"])
         .agg(Proyectos=(COL["codigo"], "count"),
              **{"Con alguna alerta": ("_alguna_alerta", "sum"),
                 "Punto equilibrio": ("_alerta_equilibrio", "sum"),
                 "Inicio ventas": ("_alerta_ini_ventas", "sum"),
                 "Inicio construcción": ("_alerta_ini_constr", "sum")})
         .reset_index().rename(columns={COL["zona"]: "Zona"}))
    p["_o"] = p["Zona"].map(lambda z: int(codigo_zona(z)) if codigo_zona(z).isdigit() else 9999)
    p = p.sort_values("_o").drop(columns="_o")
    total = p.drop(columns="Zona").sum().to_frame().T
    total.insert(0, "Zona", "TOTAL")
    return pd.concat([p, total], ignore_index=True)


INSTRUCCIONES = [
    "PASOS PARA LA REUNIÓN CON RUBI <3",
    "1. Revise la hoja 'Definicion_zonas'. Está ordenada por puntaje de prioridad (alertas + tiempo sin visita).",
    "2. La columna ASIGNAR trae una sugerencia (SI/NO) que llena la capacidad presencial "
    f"({len(ENCUESTADORES_PRESENCIALES)} encuestadores x {META_MIN}-{META_MAX} proyectos).",
    "3. Cambie SI/NO según lo que se defina en la reunión. Vigile 'Acumulado sugerido' solo como referencia.",
    "4. Opcional: en ENCUESTADOR_FIJO escriba el nombre de un encuestador para forzar que esa zona quede con él/ella.",
    "5. Guarde este archivo SIN cambiarle el nombre y ejecute: python asignacion_censo_cu.py asignar",
    "",
    "CÓMO SE CALCULA EL PUNTAJE",
    f"Puntaje = {PESO_ALERTAS} x (alertas zona / máx alertas) + {PESO_DENSIDAD} x (% alerta / máx %) "
    f"+ {PESO_TIEMPO} x (meses sin visita, tope {TOPE_MESES}) / {TOPE_MESES}",
    "Zonas sin visita registrada cuentan con el tope de meses.",
    "La base de trabajo excluye los proyectos de informes sin alertas (van a "
    f"{RESPONSABLE_INFORMES}).",
]


def etapa_priorizar(ruta: Path, periodo: pd.Period | None) -> Path:
    print("\n=== ETAPA 1: PRIORIZACIÓN DE ZONAS ===")
    ruta_base = encontrar_archivo(ruta, PALABRAS_BASE)
    ruta_cons = encontrar_archivo(ruta, PALABRAS_CONSOLIDADO)
    print(f"  Base: {ruta_base.name}\n  Consolidado: {ruta_cons.name}")
    df = cargar_base(ruta_base)
    visitas = leer_visitas(ruta_cons)
    periodo = periodo or periodo_por_defecto(visitas)
    print(f"  Periodo de asignación: {periodo_texto(periodo)}")
    maestro = cargar_maestro(ruta, periodo)

    t = tabla_zonas(df, visitas, periodo)
    zonas_sin_registro = t.loc[t["Ultimo_mes_visitado"] == "Sin registro", "Zona"].tolist()
    if zonas_sin_registro:
        print(f"  Zonas sin registro en el consolidado: {zonas_sin_registro}")

    resumen = pd.DataFrame({
        "Indicador": ["Periodo", "Proyectos en la base",
                      f"Excluidos por Cristian ('{VALOR_SIN_ASIGNAR}')", "Proyectos a asignar",
                      "Proyectos de informes (Info_Digital=1)",
                      "Informes sin alerta (van a " + RESPONSABLE_INFORMES + ")", "Informes con alerta",
                      "Base de trabajo presencial (base duplicada)", "Proyectos con alguna alerta",
                      "Capacidad presencial objetivo", "Zonas sugeridas", "Proyectos en zonas sugeridas"],
        "Valor": [periodo_texto(periodo), len(df), int(df["_excluido"].sum()), int((~df["_excluido"]).sum()),
                  int((df["_informe"] & ~df["_excluido"]).sum()),
                  int((df["_informe"] & ~df["_alguna_alerta"] & ~df["_excluido"]).sum()),
                  int((df["_informe"] & df["_alguna_alerta"] & ~df["_excluido"]).sum()),
                  int(df["_base_trabajo"].sum()), int((df["_alguna_alerta"] & ~df["_excluido"]).sum()),
                  f"{META_MIN * len(ENCUESTADORES_PRESENCIALES)} a {META_MAX * len(ENCUESTADORES_PRESENCIALES)}",
                  int((t["ASIGNAR"] == "SI").sum()), int(t.loc[t["ASIGNAR"] == "SI", "Proyectos"].sum())],
    })

    carpeta = ruta / CARPETA_SALIDAS / str(periodo)
    carpeta.mkdir(parents=True, exist_ok=True)
    salida = carpeta / f"1_Priorizacion_zonas_{periodo}.xlsx"
    escribir_excel(salida, {
        "Definicion_zonas": hoja_definicion(t),
        "Resumen": resumen,
        "Pivote_Bogota": pivote_ambito(df, "Bogotá"),
        "Pivote_Cundinamarca": pivote_ambito(df, "Cundinamarca"),
        "Companias_vendedoras": tabla_vendedoras(df[~df["_excluido"]], maestro),
        "Instrucciones": pd.DataFrame({"Instrucciones": INSTRUCCIONES}),
    })

    # Validaciones de lista y resaltado de columnas editables
    wb = load_workbook(salida)
    ws = wb["Definicion_zonas"]
    encab = [c.value for c in ws[1]]
    col_asig = get_column_letter(encab.index("ASIGNAR") + 1)
    col_enc = get_column_letter(encab.index("ENCUESTADOR_FIJO") + 1)
    n = ws.max_row
    dv1 = DataValidation(type="list", formula1='"SI,NO"', allow_blank=False)
    dv2 = DataValidation(type="list", formula1='"' + ",".join(ENCUESTADORES_PRESENCIALES) + '"', allow_blank=True)
    ws.add_data_validation(dv1)
    ws.add_data_validation(dv2)
    dv1.add(f"{col_asig}2:{col_asig}{n}")
    dv2.add(f"{col_enc}2:{col_enc}{n}")
    for r in range(2, n + 1):
        ws[f"{col_asig}{r}"].fill = COLOR_EDITABLE
        ws[f"{col_enc}{r}"].fill = COLOR_EDITABLE
    ws.conditional_formatting.add(f"A2:{get_column_letter(len(encab) - 3)}{n}",
                                  FormulaRule(formula=[f'${col_asig}2="SI"'], fill=COLOR_SI))
    ws.auto_filter.ref = f"A1:{get_column_letter(len(encab))}{n}"
    wb["Instrucciones"].column_dimensions["A"].width = 130
    guardar_seguro(wb, salida)

    sel = t[t["ASIGNAR"] == "SI"]
    print(f"  Zonas sugeridas: {len(sel)} ({int(sel['Proyectos'].sum())} proyectos)")
    print(f"  Archivo generado: {salida}")
    print("  -> Ajuste la columna ASIGNAR con Rubi y luego ejecute la etapa 'asignar'.")
    return salida


# MAESTRO EMPRESA -> ENCUESTADORA TELEFÓNICA (paso 3)
def _encuestadora_telefonica(valor) -> str:
    n = norm(valor)
    for nombre in ENCUESTADORAS_TELEFONICAS:
        if norm(nombre) in n:
            return nombre
    return ""


def periodo_de_archivo(arch: Path, referencia: pd.Period | None) -> pd.Period:
    """Deduce el mes de una base histórica por su nombre: 'Asignacion_FINAL_2026-10.xlsx',
    'Asignación Septiembre v1.csv', 'Asignacion_Agosto_2026.xlsx'. Si no lo logra, usa la
    fecha de modificación del archivo."""
    nombre = norm(arch.stem)
    m = re.search(r"(20\d{2})[-_ ]?(\d{2})", nombre)
    if m and 1 <= int(m.group(2)) <= 12:
        return pd.Period(year=int(m.group(1)), month=int(m.group(2)), freq="M")
    palabras = re.split(r"[^A-Z0-9]+", nombre)
    mes = next((mes_a_numero(p) for p in palabras if mes_a_numero(p)), None)
    if mes:
        anio = next((int(p) for p in palabras if re.fullmatch(r"20\d{2}", p)), None)
        if anio is None:
            ref = referencia or pd.Period(datetime.today(), freq="M")
            anio = ref.year if mes <= ref.month else ref.year - 1
        return pd.Period(year=anio, month=mes, freq="M")
    return pd.Period(datetime.fromtimestamp(arch.stat().st_mtime), freq="M")


def leer_tabla(arch: Path) -> pd.DataFrame:
    """Lee Excel o CSV (detecta separador y codificación: UTF-8 o Latin-1)."""
    if arch.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "latin-1"):
            try:
                return pd.read_csv(arch, sep=None, engine="python", encoding=enc)
            except UnicodeDecodeError:
                continue
    return pd.read_excel(arch, sheet_name=0)


def construir_desde_historicos(carpeta: Path, periodo: pd.Period | None = None) -> dict[str, str]:
    """Lee las bases de asignación anteriores (Excel o CSV) y obtiene la encuestadora telefónica
    habitual por empresa. Los meses más recientes pesan más. Se ignora la base del mismo periodo."""
    if not carpeta.exists():
        return {}
    archivos = []
    for p in carpeta.iterdir():
        if p.name.startswith("~$") or p.suffix.lower() not in (".xlsx", ".xls", ".xlsm", ".csv"):
            continue
        per = periodo_de_archivo(p, periodo)
        if periodo is not None and per >= periodo:
            continue
        archivos.append((per, p))
    archivos.sort(key=lambda x: (x[0], x[1].stat().st_mtime))
    conteo: dict[str, dict[str, float]] = {}
    for peso, (per, arch) in enumerate(archivos, start=1):
        try:
            h = leer_tabla(arch)
        except Exception as e:  # noqa: BLE001
            print(f"  No se pudo leer el histórico {arch.name}: {e}")
            continue
        col_enc = next((c for c in COLUMNAS_ENCUESTADOR_HISTORICO if c in h.columns), None)
        if col_enc is None:
            print(f"  Histórico {arch.name} sin columna de encuestador, se omite.")
            continue
        print(f"    {arch.name} -> {periodo_texto(per)}")
        vend = h[COL["vendedora"]] if COL["vendedora"] in h.columns else pd.Series([None] * len(h))
        cons = h[COL["constructora"]] if COL["constructora"] in h.columns else pd.Series([None] * len(h))
        for v, c, e in zip(vend, cons, h[col_enc]):
            quien = _encuestadora_telefonica(e)
            emp, _ = empresa_telefonica(v, c)
            if quien and emp:
                conteo.setdefault(emp, {}).setdefault(quien, 0)
                conteo[emp][quien] += peso
    print(f"  Históricos leídos: {len(archivos)} archivo(s), {len(conteo)} empresas con encuestadora telefónica")
    return {emp: max(d, key=d.get) for emp, d in conteo.items()}


def cargar_maestro(ruta: Path, periodo: pd.Period | None = None) -> dict[str, str]:
    """Prioridad: filas del maestro editadas a mano > históricos > asignaciones automáticas previas."""
    automaticas, manuales = {}, {}
    arch = ruta / ARCHIVO_MAESTRO
    if arch.exists():
        m = pd.read_excel(arch)
        origen = m["Origen"] if "Origen" in m.columns else pd.Series([""] * len(m))
        for emp, enc, org in zip(m["Empresa"], m["Encuestadora"], origen):
            quien = _encuestadora_telefonica(enc)
            if quien and norm(emp):
                destino = automaticas if norm(org).startswith(("ASIGNACION AUTOMATICA", "HISTORICOS")) else manuales
                destino[norm(emp)] = quien
    maestro = dict(automaticas)
    maestro.update(construir_desde_historicos(ruta / CARPETA_HISTORICOS, periodo))
    maestro.update(manuales)
    return maestro


def guardar_maestro(ruta: Path, maestro_previo: dict[str, str], nuevas: dict[str, str], periodo: pd.Period):
    """Agrega al maestro las empresas nuevas. Las filas existentes se actualizan con lo que
    efectivamente se usó, salvo las editadas a mano (Origen distinto a automático/históricos)."""
    arch = ruta / ARCHIVO_MAESTRO
    filas = []
    if arch.exists():
        filas = pd.read_excel(arch).to_dict("records")
    for f in filas:
        e = norm(f["Empresa"])
        if norm(f.get("Origen")).startswith(("ASIGNACION AUTOMATICA", "HISTORICOS")) and e in maestro_previo:
            f["Encuestadora"] = maestro_previo[e]
    existentes = {norm(f["Empresa"]) for f in filas}
    for emp, quien in maestro_previo.items():
        if emp not in existentes:
            filas.append({"Empresa": emp, "Encuestadora": quien, "Origen": "Históricos",
                          "Periodo_alta": str(periodo)})
            existentes.add(emp)
    for emp, quien in nuevas.items():
        if emp not in existentes:
            filas.append({"Empresa": emp, "Encuestadora": quien, "Origen": "Asignación automática (empresa nueva)",
                          "Periodo_alta": str(periodo)})
            existentes.add(emp)
    if filas:
        escribir_excel(arch, {"Maestro": pd.DataFrame(filas).sort_values("Empresa")})


# FASE C. ASIGNACIÓN PRESENCIAL (pasos 12 a 14)
def leer_definicion(ruta_def: Path) -> pd.DataFrame:
    d = pd.read_excel(ruta_def, sheet_name="Definicion_zonas", dtype={"Cod_zona": str})
    d["ASIGNAR"] = d["ASIGNAR"].map(norm)
    d["ENCUESTADOR_FIJO"] = d["ENCUESTADOR_FIJO"].fillna("").astype(str).str.strip()
    invalidos = set(d.loc[d["ENCUESTADOR_FIJO"] != "", "ENCUESTADOR_FIJO"]) - set(ENCUESTADORES_PRESENCIALES)
    if invalidos:
        raise ValueError(f"ENCUESTADOR_FIJO con nombres que no están en la lista de presenciales: {invalidos}")
    return d[d["ASIGNAR"] == "SI"]


def asignar_presencial(df: pd.DataFrame, zonas_sel: pd.DataFrame) -> dict[str, str]:
    enc = ENCUESTADORES_PRESENCIALES
    cargas = {e: 0 for e in enc}
    asign: dict[str, str] = {}
    fijas = dict(zip(zonas_sel["Cod_zona"], zonas_sel["ENCUESTADOR_FIJO"]))
    pool = df[df["_base_trabajo"] & df["_zona_cod"].isin(fijas)]
    por_zona = {z: g[COL["codigo"]].tolist() for z, g in pool.groupby("_zona_cod")}

    # 1) zonas con encuestador fijo
    for z, cods in por_zona.items():
        if fijas.get(z):
            for c in cods:
                asign[c] = fijas[z]
            cargas[fijas[z]] += len(cods)
    # 2) resto: zona completa, de la más grande a la más pequeña. Se prefiere a quien
    #    ya tiene zonas del mismo ámbito (Bogotá / Cundinamarca) y aún tiene cupo.
    ambito_de = pool.groupby("_zona_cod")["_ambito"].first().to_dict()
    ambitos_enc = {e: set() for e in enc}
    for z, e in fijas.items():
        if e and z in ambito_de:
            ambitos_enc[e].add(ambito_de[z])
    for z, cods in sorted(por_zona.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        if fijas.get(z):
            continue
        n, amb = len(cods), ambito_de[z]
        con_cupo = [e for e in enc if cargas[e] + n <= META_MAX]
        afines = [e for e in con_cupo if amb in ambitos_enc[e]]
        libres = [e for e in con_cupo if not ambitos_enc[e]]
        candidatos = afines or libres or con_cupo or enc
        e = min(candidatos, key=lambda x: (cargas[x], enc.index(x)))
        for c in cods:
            asign[c] = e
        cargas[e] += n
        ambitos_enc[e].add(amb)

    # 3) balanceo fino: partir zonas (no fijas) entre el más y el menos cargado
    zona_de = dict(zip(pool[COL["codigo"]], pool["_zona_cod"]))
    for _ in range(500):
        e_max = max(enc, key=lambda x: cargas[x])
        e_min = min(enc, key=lambda x: cargas[x])
        dif = cargas[e_max] - cargas[e_min]
        if dif <= TOLERANCIA_BALANCEO:
            break
        k = dif // 2
        segmentos: dict[str, list[str]] = {}
        for c, e in asign.items():
            if e == e_max and not fijas.get(zona_de[c]):
                segmentos.setdefault(zona_de[c], []).append(c)
        if not segmentos:
            break
        zonas_min = {zona_de[c] for c, e in asign.items() if e == e_min}
        compartidas = [z for z in segmentos if z in zonas_min]
        z = compartidas[0] if compartidas else max(segmentos, key=lambda x: len(segmentos[x]))
        mover = sorted(segmentos[z])[-k:]
        for c in mover:
            asign[c] = e_min
        cargas[e_max] -= len(mover)
        cargas[e_min] += len(mover)
    return asign


# FASE D y E. ASIGNACIÓN TELEFÓNICA Y BALANCEO (pasos 15 a 19)
def asignar_telefonica(resto: pd.DataFrame, maestro: dict[str, str], rng: random.Random):
    tel = ENCUESTADORAS_TELEFONICAS
    cargas = {e: 0 for e in tel}
    asign, motivo, nuevas = {}, {}, {}

    def menos_cargada():
        m = min(cargas.values())
        return rng.choice([e for e in tel if cargas[e] == m])

    flexibles = resto[resto["_sin_empresa"] | resto["_informe"]]
    por_empresa = resto.drop(flexibles.index)

    # Paso 16: empresas con histórico
    con_hist = por_empresa[por_empresa["_empresa"].map(lambda e: maestro.get(e) in tel)]
    for c, emp in zip(con_hist[COL["codigo"]], con_hist["_empresa"]):
        asign[c] = maestro[emp]
        motivo[c] = "Histórico de la empresa"
        cargas[maestro[emp]] += 1

    # Paso 17: empresas sin histórico -> la empresa completa a la menos cargada (de mayor a menor)
    sin_hist = por_empresa.drop(con_hist.index)
    for emp, g in sorted(sin_hist.groupby("_empresa"), key=lambda kv: (-len(kv[1]), kv[0])):
        e = menos_cargada()
        nuevas[emp] = e
        for c in g[COL["codigo"]]:
            asign[c] = e
            motivo[c] = "Empresa sin histórico (balanceo)"
        cargas[e] += len(g)

    # Pasos 15, 18 y 19: informes con alerta fuera de zona y proyectos sin empresa,
    # en orden aleatorio y siempre a la menos cargada para equilibrar
    orden = flexibles.sample(frac=1, random_state=rng.randint(0, 10**6))
    for c, inf, sin in zip(orden[COL["codigo"]], orden["_informe"], orden["_sin_empresa"]):
        e = menos_cargada()
        asign[c] = e
        motivo[c] = ("Informe con alerta fuera de zona presencial (aleatorio)" if inf
                     else "Sin empresa (aleatorio con balanceo)")
        cargas[e] += 1
    return asign, motivo, nuevas


# SALIDAS
def escribir_base_final(ruta_in: Path, ruta_out: Path, final: pd.DataFrame):
    """Copia la base de Cristian conservando su formato y llena Encuestadora y Modalidad."""
    wb = load_workbook(ruta_in)
    ws = wb.worksheets[0]
    encab = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    if COL["modalidad"] not in encab:
        nueva = ws.max_column + 1
        ws.cell(1, nueva, COL["modalidad"])
        encab[COL["modalidad"]] = nueva
    c_dup = None
    if COLUMNA_DUPLICADO:
        if COLUMNA_DUPLICADO not in encab:
            nueva = ws.max_column + 1
            ws.cell(1, nueva, COLUMNA_DUPLICADO)
            encab[COLUMNA_DUPLICADO] = nueva
        c_dup = encab[COLUMNA_DUPLICADO]
    c_cod, c_enc, c_mod = encab[COL["codigo"]], encab[COL["encuestador"]], encab[COL["modalidad"]]
    mapa = final.set_index(COL["codigo"])[["Encuestador_asignado", "Modalidad_asignada", "_duplicado"]].to_dict("index")
    for r in range(2, ws.max_row + 1):
        cod = ws.cell(r, c_cod).value
        if cod is None:
            continue
        a = mapa.get(str(cod).strip())
        if a:
            ws.cell(r, c_enc, a["Encuestador_asignado"])
            ws.cell(r, c_mod, a["Modalidad_asignada"])
            if c_dup:
                ws.cell(r, c_dup, a["_duplicado"] or None)
    guardar_seguro(wb, ruta_out)


def validar(final: pd.DataFrame) -> pd.DataFrame:
    chequeos = []

    def ok(nombre, cumple, detalle):
        chequeos.append({"Validación": nombre, "Resultado": "OK" if cumple else "REVISAR", "Detalle": detalle})

    exc = final["_excluido"]
    activos = final[~exc]
    sin = activos["Encuestador_asignado"].isna() | (activos["Encuestador_asignado"].astype(str).str.strip() == "")
    ok("Todos los proyectos a asignar tienen encuestador", not sin.any(),
       f"{int(sin.sum())} sin encuestador; {int(exc.sum())} excluidos por Cristian quedan '{VALOR_SIN_ASIGNAR}'")
    sin_m = activos["Modalidad_asignada"].isna()
    ok("Todos los proyectos a asignar tienen modalidad", not sin_m.any(), f"{int(sin_m.sum())} sin modalidad")
    exc_alerta = final[exc & final["_alguna_alerta"]]
    ok(f"Excluidos ('{VALOR_SIN_ASIGNAR}') sin alertas", exc_alerta.empty,
       "ninguno" if exc_alerta.empty else
       f"{len(exc_alerta)} con alerta, confirmar con Cristian: {', '.join(exc_alerta[COL['codigo']].astype(str))}")
    dup = final[COL["codigo"]].duplicated().sum()
    ok("Códigos de proyecto únicos", dup == 0, f"{dup} códigos repetidos")
    inf_sin = activos[activos["_informe"] & ~activos["_alguna_alerta"]]
    ok(f"Informes sin alerta asignados a {RESPONSABLE_INFORMES}",
       (inf_sin["Encuestador_asignado"] == RESPONSABLE_INFORMES).all(), f"{len(inf_sin)} proyectos")
    pres = final[final["Modalidad_asignada"] == MODALIDAD_PRESENCIAL]["Encuestador_asignado"].value_counts()
    pres = pres.reindex(ENCUESTADORES_PRESENCIALES, fill_value=0)
    ok(f"Carga presencial entre {META_MIN} y {META_MAX}",
       pres.between(META_MIN, META_MAX).all(), ", ".join(f"{k}: {v}" for k, v in pres.items()))
    tel = final[final["Modalidad_asignada"] == MODALIDAD_TELEFONICA]["Encuestador_asignado"].value_counts()
    tel = tel.reindex(ENCUESTADORAS_TELEFONICAS, fill_value=0)
    dif = int(tel.max() - tel.min()) if len(tel) else 0
    ok("Carga telefónica equilibrada (diferencia <= 5)", dif <= 5,
       ", ".join(f"{k}: {v}" for k, v in tel.items()) + f" (diferencia {dif})")
    return pd.DataFrame(chequeos)


def etapa_asignar(ruta: Path, periodo: pd.Period | None, auto: bool = False) -> Path:
    print("\n=== ETAPA 2: ASIGNACIÓN ===")
    ruta_base = encontrar_archivo(ruta, PALABRAS_BASE)
    ruta_cons = encontrar_archivo(ruta, PALABRAS_CONSOLIDADO)
    df = cargar_base(ruta_base)
    visitas = leer_visitas(ruta_cons)
    periodo = periodo or periodo_por_defecto(visitas)
    carpeta = ruta / CARPETA_SALIDAS / str(periodo)
    ruta_def = carpeta / f"1_Priorizacion_zonas_{periodo}.xlsx"
    print(f"  Periodo: {periodo_texto(periodo)}\n  Base: {ruta_base.name}")

    if not ruta_def.exists():
        if not auto:
            sys.exit(f"  No existe {ruta_def.name}. Ejecute primero la etapa 'priorizar' "
                     "(o use --auto para tomar la sugerencia sin revisión).")
        print("  --auto: se genera la priorización y se usa la sugerencia tal cual.")
        etapa_priorizar(ruta, periodo)
    zonas_sel = leer_definicion(ruta_def)
    n_sel = int((df["_base_trabajo"] & df["_zona_cod"].isin(zonas_sel["Cod_zona"])).sum())
    cap_min, cap_max = META_MIN * len(ENCUESTADORES_PRESENCIALES), META_MAX * len(ENCUESTADORES_PRESENCIALES)
    print(f"  Zonas definidas para presencial: {len(zonas_sel)} ({n_sel} proyectos; capacidad {cap_min} a {cap_max})")
    if not cap_min <= n_sel <= cap_max:
        print("  ATENCIÓN: los proyectos de las zonas definidas no están dentro de la capacidad; "
              "la carga por encuestador quedará fuera del rango. Ajuste ASIGNAR si es necesario.")

    rng = random.Random(int(str(periodo).replace("-", "")))
    maestro = cargar_maestro(ruta, periodo)

    df["Encuestador_asignado"] = None
    df["Modalidad_asignada"] = None
    df["Motivo_asignacion"] = None
    cod = COL["codigo"]

    # Excluidos por Cristian en sus validaciones previas: se dejan tal cual
    exc = df["_excluido"]
    df.loc[exc, "Encuestador_asignado"] = VALOR_SIN_ASIGNAR
    df.loc[exc, "Motivo_asignacion"] = "Excluido en las validaciones previas de la base"
    print(f"  Excluidos por Cristian ('{VALOR_SIN_ASIGNAR}'): {int(exc.sum())}; a asignar: {int((~exc).sum())}")

    # Paso 4: informes sin alerta -> Maritza
    m_inf = df["_informe"] & ~df["_alguna_alerta"] & ~exc
    df.loc[m_inf, ["Encuestador_asignado", "Modalidad_asignada", "Motivo_asignacion"]] = \
        [RESPONSABLE_INFORMES, MODALIDAD_INFORMES, "Proyecto de informes sin alerta"]

    # Pasos 12 a 14: presencial
    pres = asignar_presencial(df, zonas_sel)
    m_pres = df[cod].isin(pres)
    df.loc[m_pres, "Encuestador_asignado"] = df.loc[m_pres, cod].map(pres)
    df.loc[m_pres, "Modalidad_asignada"] = MODALIDAD_PRESENCIAL
    df.loc[m_pres, "Motivo_asignacion"] = "Zona definida para visita presencial"

    # Pasos 15 a 19: telefónica
    resto = df[df["Encuestador_asignado"].isna()]
    tel, motivo, nuevas = asignar_telefonica(resto, maestro, rng)
    m_tel = df[cod].isin(tel)
    df.loc[m_tel, "Encuestador_asignado"] = df.loc[m_tel, cod].map(tel)
    df.loc[m_tel, "Modalidad_asignada"] = MODALIDAD_TELEFONICA
    df.loc[m_tel, "Motivo_asignacion"] = df.loc[m_tel, cod].map(motivo)

    # Duplicado: informes con alerta gestionados por otra persona también quedan para informes
    df["_duplicado"] = ""
    df.loc[df["_informe"] & df["_alguna_alerta"] & ~df["_excluido"]
           & (df["Encuestador_asignado"] != RESPONSABLE_INFORMES), "_duplicado"] = RESPONSABLE_INFORMES

    # Paso 20: verificación
    val = validar(df)
    print("\n  Validaciones:")
    for _, r in val.iterrows():
        print(f"   [{r['Resultado']:7}] {r['Validación']}: {r['Detalle']}")

    # Salidas
    carpeta.mkdir(parents=True, exist_ok=True)
    salida_base = carpeta / f"2_Asignacion_Formulario_FINAL_{periodo}.xlsx"
    escribir_base_final(ruta_base, salida_base, df)

    resumen = (df.assign(Modalidad_asignada=df["Modalidad_asignada"].fillna("(sin modalidad)"))
                 .groupby(["Modalidad_asignada", "Encuestador_asignado"]).size()
                 .rename("Proyectos").reset_index()
                 .rename(columns={"Modalidad_asignada": "Modalidad", "Encuestador_asignado": "Encuestador"}))
    tot = pd.DataFrame([{"Modalidad": "TOTAL", "Encuestador": "", "Proyectos": len(df)}])
    resumen = pd.concat([resumen, tot], ignore_index=True)

    p = df[df["Modalidad_asignada"] == MODALIDAD_PRESENCIAL]
    zonas_pres = (p.groupby(["_ambito", COL["zona"], "Encuestador_asignado"])
                   .agg(Proyectos=(cod, "count"), Con_alerta=("_alguna_alerta", "sum"))
                   .reset_index()
                   .rename(columns={"_ambito": "Ámbito", COL["zona"]: "Zona",
                                    "Encuestador_asignado": "Encuestador", "Con_alerta": "Con alguna alerta"})
                   .sort_values(["Encuestador", "Ámbito", "Zona"]))
    carga_pres = (zonas_pres.groupby("Encuestador")
                  .agg(Proyectos=("Proyectos", "sum"), Zonas=("Zona", lambda s: "; ".join(s)))
                  .reindex(ENCUESTADORES_PRESENCIALES).fillna({"Proyectos": 0, "Zonas": ""}).reset_index())

    t = df[df["Modalidad_asignada"] == MODALIDAD_TELEFONICA]
    tel_emp = (t.assign(Empresa=t["_empresa"].replace("", "(SIN EMPRESA)"))
                .groupby(["Encuestador_asignado", "Empresa", "Motivo_asignacion"]).size()
                .rename("Proyectos").reset_index()
                .rename(columns={"Encuestador_asignado": "Encuestadora", "Motivo_asignacion": "Motivo"})
                .sort_values(["Encuestadora", "Proyectos"], ascending=[True, False]))

    detalle = df[[cod, "Proyecto", COL["departamento"], COL["zona"], COL["vendedora"], COL["constructora"],
                  "_informe", "_alerta_equilibrio", "_alerta_ini_ventas", "_alerta_ini_constr",
                  "Encuestador_asignado", "Modalidad_asignada", "Motivo_asignacion"]].rename(columns={
        "_informe": "Info_Digital", "_alerta_equilibrio": "Alerta punto equilibrio",
        "_alerta_ini_ventas": "Alerta inicio ventas", "_alerta_ini_constr": "Alerta inicio construcción",
        "Encuestador_asignado": "Encuestador", "Modalidad_asignada": "Modalidad", "Motivo_asignacion": "Motivo"})
    for c in ["Info_Digital", "Alerta punto equilibrio", "Alerta inicio ventas", "Alerta inicio construcción"]:
        detalle[c] = detalle[c].astype(int)

    salida_rep = carpeta / f"3_Reporte_asignacion_{periodo}.xlsx"
    escribir_excel(salida_rep, {
        "Validacion": val,
        "Resumen": resumen,
        "Carga_presencial": carga_pres,
        "Zonas_presenciales": zonas_pres,
        "Telefonica_por_empresa": tel_emp,
        "Detalle_proyectos": detalle,
    })

    guardar_maestro(ruta, maestro, nuevas, periodo)
    hist = ruta / CARPETA_HISTORICOS
    hist.mkdir(exist_ok=True)
    shutil.copy2(salida_base, hist / f"Asignacion_FINAL_{periodo}.xlsx")
    print(f"\n  Base final para Cristian: {salida_base}")
    print(f"  Copia guardada en {CARPETA_HISTORICOS}\\ para el histórico de los próximos meses")
    print(f"  Reporte: {salida_rep}")
    if nuevas:
        print(f"  {len(nuevas)} empresas nuevas agregadas a {ARCHIVO_MAESTRO}")
    return salida_base


# ACTUALIZACIÓN DEL CONSOLIDADO DE ZONAS VISITADAS
def etapa_consolidado(ruta: Path, periodo: pd.Period | None):
    print("\n=== ETAPA 3: ACTUALIZAR CONSOLIDADO DE ZONAS VISITADAS ===")
    salidas = ruta / CARPETA_SALIDAS
    if periodo is None:
        hechos = sorted(p.name for p in salidas.glob("*") if (p / f"3_Reporte_asignacion_{p.name}.xlsx").exists())
        if not hechos:
            sys.exit("  No hay asignaciones generadas en la carpeta Salidas.")
        periodo = pd.Period(hechos[-1], freq="M")
    reporte = salidas / str(periodo) / f"3_Reporte_asignacion_{periodo}.xlsx"
    if not reporte.exists():
        sys.exit(f"  No existe {reporte}")
    zp = pd.read_excel(reporte, sheet_name="Zonas_presenciales")
    zonas = (zp.groupby(["Ámbito", "Zona"])["Encuestador"]
               .apply(lambda s: "-".join(dict.fromkeys(s))).reset_index())

    ruta_cons = encontrar_archivo(ruta, PALABRAS_CONSOLIDADO)
    respaldo = salidas / str(periodo) / f"respaldo_{ruta_cons.stem}_{datetime.now():%Y%m%d_%H%M}.xlsx"
    shutil.copy2(ruta_cons, respaldo)
    wb = load_workbook(ruta_cons)
    mes_txt = MESES[periodo.month - 1]

    # Hojas de detalle
    hojas = dict((a, ws) for a, ws in _hojas_detalle(wb))
    agregadas = 0
    for ambito, g in zonas.groupby("Ámbito"):
        ws = hojas.get(ambito)
        if ws is None:
            print(f"  No se encontró la hoja de {ambito} en el consolidado.")
            continue
        bloques = _bloques_anio(ws)
        bloque = [b for b in bloques if b[2] == periodo.year]
        if bloque:
            fila_anio, col, _ = bloque[0]
        else:  # nuevo año: bloque a la derecha
            fila_anio = bloques[0][0] if bloques else 2
            col = ws.max_column + 2
            ws.cell(fila_anio, col, periodo.year)
            ref = bloques[-1][1] if bloques else None
            for i in range(3):
                ws.cell(fila_anio + 1, col + i, ws.cell(fila_anio + 1, ref + i).value if ref else
                        ["MES", f"ZONAS {ambito.upper()}", "ENCUESTADOR"][i])
        ultima = fila_anio + 1
        existentes = set()
        mes_actual = None
        for r in range(fila_anio + 2, ws.max_row + 1):
            if ws.cell(r, col + 1).value:
                ultima = r
                mes_actual = mes_a_numero(ws.cell(r, col).value) or mes_actual
                existentes.add((mes_actual, codigo_zona(ws.cell(r, col + 1).value)))
        for _, z in g.sort_values("Encuestador").iterrows():
            if (periodo.month, codigo_zona(z["Zona"])) in existentes:
                continue
            ultima += 1
            ws.cell(ultima, col, mes_txt)
            ws.cell(ultima, col + 1, z["Zona"])
            ws.cell(ultima, col + 2, z["Encuestador"])
            agregadas += 1

    # Hoja General
    if "General" in wb.sheetnames:
        ws = wb["General"]
        anios = [b[2] for _, w in _hojas_detalle(wb) for b in _bloques_anio(w)]
        anio, mes_prev, col_obj = (min(anios) if anios else periodo.year), 0, None
        ultima_col_mes = 1
        for c in range(2, ws.max_column + 1):
            m = mes_a_numero(ws.cell(1, c).value)
            if m:
                if m <= mes_prev:
                    anio += 1
                mes_prev = m
                ultima_col_mes = c
                if anio == periodo.year and m == periodo.month:
                    col_obj = c
        if col_obj is None:
            print(f"  La hoja General no tiene columna para {periodo_texto(periodo)}; "
                  "agréguela a mano (solo se actualizaron las hojas de detalle).")
        else:
            filas = {codigo_zona(ws.cell(r, 1).value): r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}
            col_ult = ultima_col_mes + 1
            for z in zonas["Zona"]:
                r = filas.get(codigo_zona(z))
                if r is None:
                    r = ws.max_row + 1
                    ws.cell(r, 1, z)
                    if norm(ws.cell(1, col_ult).value).startswith("ULTIMO MES"):
                        L1, L2 = get_column_letter(2), get_column_letter(ultima_col_mes)
                        ref = f"{get_column_letter(col_ult)}{r}"
                        ws[ref] = ArrayFormula(ref, f'=IFERROR(LOOKUP(2,1/({L1}{r}:{L2}{r}="X"),{L1}$1:{L2}$1),"")')
                    filas[codigo_zona(z)] = r
                ws.cell(r, col_obj, "X")
    guardar_seguro(wb, ruta_cons)
    print(f"  {agregadas} zonas agregadas al detalle para {periodo_texto(periodo)}")
    print(f"  Respaldo del consolidado anterior: {respaldo}")
    print("  Si alguna zona no se alcanzó a visitar, anótelo en la columna de observaciones con "
          "'No fue gestionado' para que no cuente como visitada.")


# EJECUCIÓN
def main():
    ap = argparse.ArgumentParser(description="Asignación del Censo de Coordenada Urbana")
    ap.add_argument("etapa", nargs="?", choices=["priorizar", "asignar", "consolidado"])
    ap.add_argument("--periodo", help="Mes de la asignación, formato AAAA-MM (por defecto: mes siguiente "
                                      "al último registrado en el consolidado)")
    ap.add_argument("--ruta", help="Carpeta de trabajo (por defecto RUTA_BASE o la carpeta del script)")
    ap.add_argument("--auto", action="store_true", help="En 'asignar', usar la sugerencia de zonas sin revisión")
    a = ap.parse_args()

    ruta = Path(a.ruta) if a.ruta else RUTA_BASE
    if not ruta.exists():
        sys.exit(f"No existe la carpeta de trabajo: {ruta}")
    print(f"Carpeta de trabajo: {ruta}")

    etapa, periodo_txt = a.etapa, a.periodo
    if etapa is None:
        print("\n  1. Priorizar zonas (antes de la reunión con Rubi)"
              "\n  2. Asignar (después de definir las zonas)"
              "\n  3. Actualizar consolidado de zonas visitadas")
        op = input("Seleccione 1, 2 o 3: ").strip()
        etapa = {"1": "priorizar", "2": "asignar", "3": "consolidado"}.get(op)
        if not etapa:
            sys.exit("Opción no válida.")
        periodo_txt = input("Periodo AAAA-MM (Enter = automático): ").strip() or None

    periodo = pd.Period(periodo_txt, freq="M") if periodo_txt else None
    if etapa == "priorizar":
        etapa_priorizar(ruta, periodo)
    elif etapa == "asignar":
        etapa_asignar(ruta, periodo, a.auto)
    else:
        etapa_consolidado(ruta, periodo)


if __name__ == "__main__":
    main()
"""
PARADAIS DDB · Excel Parser
Parsea hojas mensuales + Paradais Media + PROYECCION.
Nunca escribe en disco — trabaja 100% en memoria.
"""
import io
import re
import json
import base64
from datetime import datetime
from typing import Optional

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

# ── Constantes ────────────────────────────────────────────────────────────────
MESES = [
    "ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO",
    "JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE",
]
MES_NUM = {m: i + 1 for i, m in enumerate(MESES)}
EXTRA_SHEETS = ["Paradais Media 2026"]

HEADER_KW = {
    "fecha","cliente","departamento","tipo","ciudad",
    "base iva","comision","costos","rentabilidad","periodo","costo real",
}

COL_ALIASES: dict[str, list[str]] = {
    "fecha":           ["FECHA","Fecha","fecha","DATE","date"],
    "cliente":         ["CLIENTE","Cliente","cliente","ANUNCIANTE","Anunciante"],
    "departamento":    ["DEPARTAMENTO","Departamento","departamento","DEPTO","Depto"],
    "base_iva":        ["BASE IVA","Base IVA","Base Iva","BASE_IVA","BASEIVA",
                        "Ventas","VENTAS","NETO","Neto","BASE IVA 12%"],
    "comision":        ["COMISION","Comisión","COMISIÓN","Comision","COMIS","comision"],
    "costos":          ["COSTOS","Costos","costos","COSTO","Costo","COST",
                        "Costo Real","COSTO REAL","CostoReal"],
    "margen":          ["MARGEN","Margen","margen","UTILIDAD","Utilidad",
                        "Rentabilidad","RENTABILIDAD","MARGEN BRUTO"],
    "tipo":            ["TIPO","Tipo","tipo","TYPE","MODALIDAD","Modalidad"],
    "ciudad":          ["CIUDAD","Ciudad","ciudad","CITY"],
    "periodo_ingreso": ["PERIODO INGRESO","Periodo Ingreso","PERIODO_INGRESO",
                        "PERIODO","Periodo","Periodo Ingreso"],
}

EXPORT_COLS = [
    "fecha","cliente","departamento_limpio","tipo","ciudad",
    "base_iva","comision","costos","total_venta_real",
    "margen","rentabilidad_pct","mes","empresa","periodo_ingreso",
]
EXPORT_HEADERS = [
    "Fecha","Cliente","Departamento","Tipo","Ciudad",
    "Base IVA","Comisión","Costos","Ventas Totales",
    "Margen","Rentabilidad %","Mes","Empresa","Periodo Ingreso",
]

DEPTO_MAP = {
    r"BTL|BELOW|ACTIVACI": "BTL",
    r"DIGITAL|SOCIAL|REDES|META|GOOGLE": "Digital",
    r"MEDIOS|MEDIA|PAUTA|TV|RADIO|PRENSA": "Medios",
    r"CREATIV|DISEÑO|ARTE|PRODUC": "Creatividad",
    r"RELACIONES|RRPP|PR": "RRPP",
    r"EVENT|EVENTO": "Eventos",
    r"ESTRATEG": "Estrategia",
}


def _normalizar_depto(raw: str) -> str:
    u = str(raw).upper().strip()
    for pat, nombre in DEPTO_MAP.items():
        if re.search(pat, u):
            return nombre
    return str(raw).strip().title() if raw else "Otro"


def _normalizar_mapa(df: pd.DataFrame) -> pd.DataFrame:
    rename = {}
    cols_up = {c: c for c in df.columns}
    for target, aliases in COL_ALIASES.items():
        for alias in aliases:
            for col in df.columns:
                if str(col).strip() == alias and col not in rename:
                    rename[col] = target
                    break
    return df.rename(columns=rename)


def _fila_header(xl: pd.ExcelFile, hoja: str, max_scan: int = 15) -> int:
    try:
        raw = xl.parse(hoja, header=None, nrows=max_scan)
    except Exception:
        return 0
    for i, row in raw.iterrows():
        vals = {str(v).strip().lower() for v in row if pd.notna(v)}
        if len(vals & HEADER_KW) >= 2:
            return int(i)
    return 0


def _leer_hoja(
    xl: pd.ExcelFile, hoja: str, empresa: str,
    mes: Optional[str] = None, ano: Optional[int] = None,
) -> pd.DataFrame:
    try:
        hr  = _fila_header(xl, hoja)
        raw = xl.parse(hoja, header=hr)
        raw = raw.dropna(how="all").reset_index(drop=True)
        raw = _normalizar_mapa(raw)

        # Columnas numéricas necesarias
        for col in ("base_iva", "comision", "costos"):
            if col not in raw.columns:
                raw[col] = 0.0
            raw[col] = pd.to_numeric(raw[col], errors="coerce").fillna(0.0)

        # cliente y departamento
        if "cliente" not in raw.columns:
            return pd.DataFrame()
        raw["cliente"] = raw["cliente"].astype(str).str.strip()
        raw = raw[raw["cliente"].str.len() > 0]
        raw = raw[~raw["cliente"].str.upper().isin(["NAN","NONE","CLIENTE","ANUNCIANTE"])]

        if "departamento" not in raw.columns:
            raw["departamento"] = ""
        raw["departamento_limpio"] = raw["departamento"].apply(_normalizar_depto)

        # Campos opcionales
        for col in ("tipo","ciudad","periodo_ingreso"):
            if col not in raw.columns:
                raw[col] = ""
            raw[col] = raw[col].astype(str).str.strip().replace("nan","")

        # Fecha
        if "fecha" not in raw.columns:
            if mes and ano:
                raw["fecha"] = pd.Timestamp(ano, MES_NUM[mes], 1)
            else:
                raw["fecha"] = pd.NaT
        else:
            raw["fecha"] = pd.to_datetime(raw["fecha"], errors="coerce")
            if mes and ano:
                raw["fecha"] = raw["fecha"].fillna(pd.Timestamp(ano, MES_NUM[mes], 1))

        # Totales
        raw["total_venta_real"] = raw["base_iva"] + raw["comision"]
        raw["margen"]           = raw["total_venta_real"] - raw["costos"]
        raw["rentabilidad_pct"] = raw.apply(
            lambda r: (r["margen"] / r["total_venta_real"] * 100)
            if r["total_venta_real"] != 0 else 0.0, axis=1
        )

        raw["mes"]     = mes or ""
        raw["empresa"] = empresa

        # Filtrar filas con ventas 0
        raw = raw[raw["total_venta_real"] != 0].reset_index(drop=True)
        return raw

    except Exception:
        return pd.DataFrame()


def parsear_excel(contenido: bytes) -> pd.DataFrame:
    """Parsea el Excel en memoria. Retorna DataFrame consolidado."""
    xl      = pd.ExcelFile(io.BytesIO(contenido))
    disp    = xl.sheet_names
    ano_hoy = datetime.now().year
    frames  = []

    for hoja in MESES:
        if hoja in disp:
            df = _leer_hoja(xl, hoja, "Paradais", mes=hoja, ano=ano_hoy)
            if not df.empty:
                frames.append(df)

    encontradas: set[str] = set()
    for hoja in EXTRA_SHEETS:
        if hoja in disp:
            df = _leer_hoja(xl, hoja, "Paradais Media", mes=None, ano=ano_hoy)
            if not df.empty:
                frames.append(df)
            encontradas.add(hoja)

    if not encontradas:
        for hoja in disp:
            u = hoja.upper().strip()
            if ("PARADAIS MEDIA" in u or u.startswith("MEDIA")) and hoja not in encontradas:
                df = _leer_hoja(xl, hoja, "Paradais Media", mes=None, ano=ano_hoy)
                if not df.empty:
                    frames.append(df)
                encontradas.add(hoja)

    if not frames:
        return pd.DataFrame()

    return pd.concat(frames, ignore_index=True, sort=False)


def parsear_proyeccion(contenido: bytes) -> dict:
    """Lee hoja PROYECCION y retorna {cliente_upper: meta_anual}."""
    try:
        xl   = pd.ExcelFile(io.BytesIO(contenido))
        hoja = next(
            (h for h in xl.sheet_names
             if h.strip().upper() in ("PROYECCION","PROYECCIÓN","PROJECTION",
                                      "PROYECCIONES","PRESUPUESTO","METAS")),
            None,
        )
        if not hoja:
            return {}

        hr  = _fila_header(xl, hoja, max_scan=20)
        raw = xl.parse(hoja, header=hr)
        raw.columns = [str(c).strip().upper() for c in raw.columns]

        col_cli = next(
            (c for c in raw.columns
             if any(k in c for k in ("CLIENTE","CLIENT","EMPRESA","ACCOUNT","CLIE"))),
            None,
        )
        col_meta = next(
            (c for c in raw.columns
             if any(k in c for k in ("META","PROYEC","TOTAL","PRESUP","BUDGET","ANUAL"))),
            None,
        )
        if not col_cli or not col_meta:
            col_cli  = raw.columns[0]
            num_cols = [c for c in raw.columns
                        if pd.to_numeric(raw[c], errors="coerce").notna().any()]
            col_meta = num_cols[-1] if num_cols else None

        if not col_meta:
            return {}

        raw = raw[[col_cli, col_meta]].copy()
        raw.columns = ["cliente", "meta"]
        raw["meta"]    = pd.to_numeric(raw["meta"], errors="coerce")
        raw["cliente"] = raw["cliente"].astype(str).str.strip().str.upper()
        raw = raw.dropna(subset=["meta"]).query("meta > 0 and cliente != ''")
        return dict(zip(raw["cliente"], raw["meta"]))
    except Exception:
        return {}


def generar_excel_descarga(df: pd.DataFrame, original_bytes: bytes) -> bytes:
    """Genera Excel con hoja DATA_LIMPIA_Y_ESTRUCTURADA + hojas originales."""
    out    = io.BytesIO()
    cols   = [c for c in EXPORT_COLS if c in df.columns]
    df_exp = df[cols].copy()
    df_exp.columns = [EXPORT_HEADERS[EXPORT_COLS.index(c)] for c in cols]

    # Estilos
    GOLD   = PatternFill("solid", fgColor="EAB308")
    WHITE  = PatternFill("solid", fgColor="FFFFFF")
    HEADER_FONT = Font(bold=True, color="1C1917", size=10)
    DATA_FONT   = Font(color="1C1917", size=9)
    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT   = Alignment(horizontal="left",   vertical="center")

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_exp.to_excel(writer, sheet_name="DATA_LIMPIA_Y_ESTRUCTURADA",
                        index=False, startrow=1)
        ws = writer.sheets["DATA_LIMPIA_Y_ESTRUCTURADA"]

        # Título
        ws.merge_cells("A1:N1")
        ws["A1"] = "PARADAIS DDB · Data Limpia y Estructurada"
        ws["A1"].font      = Font(bold=True, color="FFFFFF", size=13)
        ws["A1"].fill      = PatternFill("solid", fgColor="1C1917")
        ws["A1"].alignment = CENTER

        # Encabezados fila 2
        for i, h in enumerate(df_exp.columns, 1):
            cell       = ws.cell(row=2, column=i, value=h)
            cell.font  = HEADER_FONT
            cell.fill  = GOLD
            cell.alignment = CENTER

        # Datos
        for row in ws.iter_rows(min_row=3, max_row=ws.max_row,
                                 min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.font      = DATA_FONT
                cell.fill      = WHITE
                cell.alignment = LEFT

        # Anchos
        COL_W = [12,28,18,12,12,14,14,14,16,14,14,10,18,16]
        for i, w in enumerate(COL_W[:ws.max_column], 1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

        # Tabla nativa
        if len(df_exp) > 0:
            tbl = Table(
                displayName="DataLimpia",
                ref=f"A2:{ws.cell(row=ws.max_row, column=ws.max_column).coordinate}",
            )
            tbl.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2", showFirstColumn=False,
                showLastColumn=False, showRowStripes=True,
            )
            ws.add_table(tbl)

        # Copiar hojas originales
        orig_wb = openpyxl.load_workbook(io.BytesIO(original_bytes), data_only=True)
        for name in orig_wb.sheetnames:
            orig_ws  = orig_wb[name]
            new_ws   = writer.book.create_sheet(title=name[:31])
            for row in orig_ws.iter_rows():
                for cell in row:
                    new_ws[cell.coordinate] = cell.value

    return out.getvalue()

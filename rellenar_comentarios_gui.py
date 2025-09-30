#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import sys
import re
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook

# ====== PARÁMETROS FIJOS SEGÚN TU EXCEL ======
BASE_SHEET = "Revisión"
DETALLE_SHEET = "Datos"

COL_ID_BASE = "ID RH"
COL_ID_DET = "Id Empleado"
COL_CONCEPTO_DET = "Histórico que cambia"

# Columnas fijas en la hoja Revisión
COL_IDX_DIF = 24           # Y = 24  (DIF)
COL_IDX_COMENT = 25        # Y = 25  (Comentarios)
HEADER_COMENT = "Comentarios"  # opcional, para avisar si Z1 no coincide

DELIMITER = "+"
DEDUP = True
SORTC = False
APPEND_TO_EXISTING = False
CASE_INSENSITIVE_ID = False
EPS = 1e-9                 # tolerancia para comparar con 0.00
# ============================================

def normalize_text(s: str) -> str:
    s = str(s).replace("\u00A0", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip().upper()

def normalize_series(s: pd.Series) -> pd.Series:
    return s.astype(str).str.strip().replace({"nan": "", "None": ""})

def normalize_id(x) -> str:
    s = str(x).replace("\u00A0", " ").strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s.lower() if CASE_INSENSITIVE_ID else s

def parse_number(v) -> float:
    """Convierte valores '1.234,56' / '1,234.56' / '1234,00' / '1234.00' a float."""
    if v is None:
        return 0.0
    s = str(v).replace("\u00A0", " ").strip().replace(" ", "")
    if s == "":
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0

def pick_file(title):
    path = filedialog.askopenfilename(
        title=title,
        filetypes=[("Excel files", "*.xlsx *.xlsm")]
    )
    return path

def main():
    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo("Seleccionar archivos", "Primero elige el Excel BASE (hoja 'Revisión').")
    base_path = pick_file("Selecciona el Excel BASE")
    if not base_path:
        messagebox.showwarning("Cancelado", "No se seleccionó el Excel BASE.")
        return

    messagebox.showinfo("Seleccionar archivos", "Ahora elige el Excel DETALLE (hoja 'Datos').")
    detalle_path = pick_file("Selecciona el Excel DETALLE")
    if not detalle_path:
        messagebox.showwarning("Cancelado", "No se seleccionó el Excel DETALLE.")
        return

    # ---- Leer datos con pandas (para agrupar conceptos) ----
    try:
        base_df = pd.read_excel(base_path, sheet_name=BASE_SHEET, header=0, dtype=object)
    except Exception as e:
        messagebox.showerror("Error leyendo BASE", f"{e}")
        return

    try:
        det_df = pd.read_excel(detalle_path, sheet_name=DETALLE_SHEET, header=0, dtype=object)
    except Exception as e:
        messagebox.showerror("Error leyendo DETALLE", f"{e}")
        return

    # Normalizar cabeceras
    base_df.columns = [normalize_text(c) for c in base_df.columns]
    det_df.columns  = [normalize_text(c) for c in det_df.columns]

    # Columnas esperadas (normalizadas)
    id_base_col      = normalize_text(COL_ID_BASE)
    id_det_col       = normalize_text(COL_ID_DET)
    concepto_det_col = normalize_text(COL_CONCEPTO_DET)

    # Validación
    missing = []
    if id_base_col not in base_df.columns:     missing.append(f"BASE: '{COL_ID_BASE}'")
    if id_det_col not in det_df.columns:       missing.append(f"DETALLE: '{COL_ID_DET}'")
    if concepto_det_col not in det_df.columns: missing.append(f"DETALLE: '{COL_CONCEPTO_DET}'")
    if missing:
        messagebox.showerror(
            "Columnas no encontradas",
            "No se encuentran:\n- " + "\n- ".join(missing) +
            f"\n\nBASE columnas: {list(base_df.columns)}\nDETALLE columnas: {list(det_df.columns)}"
        )
        return

    # Normalizar datos clave
    base_df[id_base_col] = base_df[id_base_col].apply(normalize_id)
    det_df[id_det_col] = det_df[id_det_col].apply(normalize_id)
    det_df[concepto_det_col] = normalize_series(det_df[concepto_det_col])

    det_valid = det_df[(det_df[id_det_col] != "") & (det_df[concepto_det_col] != "")].copy()

    # Agrupar conceptos por ID -> dict {id_norm: "c1+c2+..."}
    if DEDUP or SORTC:
        grouped = det_valid.groupby(id_det_col)[concepto_det_col].apply(list)
        concat_map = {}
        for _id, conceptos in grouped.items():
            if DEDUP:
                seen = set()
                clean = []
                for c in conceptos:
                    c = str(c).strip()
                    if c and c not in seen:
                        seen.add(c); clean.append(c)
                conceptos = clean
            else:
                conceptos = [str(c).strip() for c in conceptos if str(c).strip()]
            if SORTC:
                conceptos = sorted(conceptos, key=lambda x: x.casefold())
            concat_map[_id] = DELIMITER.join(conceptos)
    else:
        concat_map = det_valid.groupby(id_det_col)[concepto_det_col].agg(
            lambda s: DELIMITER.join([str(x).strip() for x in s if str(x).strip()])
        ).to_dict()

    # ---- Abrir workbook dos veces: una para LEER valores (data_only) y otra para ESCRIBIR ----
    try:
        keep_vba = base_path.lower().endswith(".xlsm")
        wb_vals = load_workbook(base_path, keep_vba=keep_vba, data_only=True)  # lee valores calculados
        wb = load_workbook(base_path, keep_vba=keep_vba)                        # para escribir y conservar formato
    except Exception as e:
        messagebox.showerror("Error abriendo Base con openpyxl", f"{e}")
        return

    if BASE_SHEET not in wb.sheetnames or BASE_SHEET not in wb_vals.sheetnames:
        messagebox.showerror("Error", f"No existe la hoja '{BASE_SHEET}' en el Base.")
        return

    ws_vals = wb_vals[BASE_SHEET]  # para leer DIF (con valor ya calculado)
    ws = wb[BASE_SHEET]            # para escribir Comentarios

    # Localizar columna del ID por cabecera (fila 1) en 'ws'
    id_col_idx = None
    for cell in ws[1]:
        if normalize_text(cell.value) == id_base_col:
            id_col_idx = cell.column
            break
    if id_col_idx is None:
        messagebox.showerror("Error", f"No se encuentra la cabecera '{COL_ID_BASE}' en la fila 1.")
        return

    # (Opcional) validar encabezado de Z1 sea "Comentarios"
    header_z = ws.cell(row=1, column=COL_IDX_COMENT).value
    if header_z is None or normalize_text(header_z) != normalize_text(HEADER_COMENT):
        resp = messagebox.askyesno(
            "Aviso",
            f"En Z1 no se detecta '{HEADER_COMENT}'. Valor actual: {header_z}\n\n"
            f"¿Quieres continuar igualmente escribiendo en la columna Z?"
        )
        if not resp:
            return

    # Recorrer filas: si DIF (Y) == 0 -> "OK"; si DIF != 0 -> conceptos
    max_row = ws.max_row
    escritos = 0
    dif_no_cero = 0
    dif_cero = 0

    for r in range(2, max_row + 1):
        id_val = ws.cell(row=r, column=id_col_idx).value
        if id_val is None:
            continue
        id_key = normalize_id(id_val)

        # DIF leído desde 'ws_vals' (ya con el valor calculado de la fórmula)
        dif_val = parse_number(ws_vals.cell(row=r, column=COL_IDX_DIF).value)

        if abs(dif_val) <= EPS:
            comentario = "OK"
            dif_cero += 1
        else:
            comentario = concat_map.get(id_key, "")
            dif_no_cero += 1

        if APPEND_TO_EXISTING:
            actual = ws.cell(row=r, column=COL_IDX_COMENT).value
            actual = "" if actual is None else str(actual)
            nuevo_valor = (actual + DELIMITER + comentario) if (actual and comentario) else (actual or comentario)
            ws.cell(row=r, column=COL_IDX_COMENT, value=nuevo_valor)
            escritos += 1
        else:
            ws.cell(row=r, column=COL_IDX_COMENT, value=comentario)
            escritos += 1

    # Guardar como copia
    root_base, ext = os.path.splitext(base_path)
    out_path = root_base + "_comentado.xlsx"
    try:
        wb.save(out_path)
    except Exception as e:
        messagebox.showerror("Error guardando", f"{e}")
        return

    messagebox.showinfo(
        "Listo",
        f"Archivo generado (formato preservado):\n{out_path}\n\n"
        f"Filas escritas en Z (Comentarios): {escritos}\n"
        f" - Con DIF = 0 (OK): {dif_cero}\n"
        f" - Con DIF != 0 (conceptos): {dif_no_cero}"
    )

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        tk = tk.Tk(); tk.withdraw()
        messagebox.showerror("Error inesperado", str(e))
        tk.destroy()

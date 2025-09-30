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
COL_COMENT_BASE = "Comentarios"

COL_ID_DET = "Id Empleado"
COL_CONCEPTO_DET = "Histórico que cambia"

DELIMITER = "+"             # separador entre conceptos
DEDUP = True                # eliminar conceptos duplicados por ID
SORTC = False               # ordenar alfabéticamente los conceptos
APPEND_TO_EXISTING = False  # añadir al comentario existente (True) o sobrescribir (False)
CASE_INSENSITIVE_ID = False # tratar IDs sin mayús/minús
# ============================================

def normalize_text(s: str) -> str:
    """Normaliza cabeceras: NBSP->espacio, colapsa whitespace, strip, UPPER."""
    s = str(s).replace("\u00A0", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip().upper()

def normalize_series(s: pd.Series) -> pd.Series:
    """Limpia valores: a str, strip, quita 'nan'/'None'."""
    return s.astype(str).str.strip().replace({"nan": "", "None": ""})

def normalize_id(x) -> str:
    """
    Normaliza IDs para que casen entre pandas y openpyxl:
    - a str + strip
    - NBSP -> espacio normal
    - elimina decimales 'vacíos' (1234.0 -> 1234; 1234.000 -> 1234)
    - opcional: casefold si se quiere case-insensitive
    """
    s = str(x).replace("\u00A0", " ").strip()
    # Quitar decimales .0, .00, etc. si es puramente numérico
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    # También casos como 000123 (si tus IDs conservan ceros a la izquierda, NO quites nada)
    return s.lower() if CASE_INSENSITIVE_ID else s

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

    # ---- Leer datos con pandas (no tocamos formato aquí) ----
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

    # Nombres de columna esperados (normalizados)
    id_base_col      = normalize_text(COL_ID_BASE)
    coment_base_col  = normalize_text(COL_COMENT_BASE)
    id_det_col       = normalize_text(COL_ID_DET)
    concepto_det_col = normalize_text(COL_CONCEPTO_DET)

    # Validación columnas
    missing = []
    if id_base_col not in base_df.columns:     missing.append(f"BASE: '{COL_ID_BASE}'")
    if coment_base_col not in base_df.columns: missing.append(f"BASE: '{COL_COMENT_BASE}'")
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

    # Filtrar válido en detalle
    det_valid = det_df[(det_df[id_det_col] != "") & (det_df[concepto_det_col] != "")].copy()

    # Agrupar conceptos por ID -> dict {id_norm: "c1+c2+..."}
    if DEDUP or SORTC:
        grouped = det_valid.groupby(id_det_col)[concepto_det_col].apply(list)
        concat_map = {}
        for _id, conceptos in grouped.items():
            # quitar duplicados preservando orden
            if DEDUP:
                seen = set()
                clean = []
                for c in conceptos:
                    c = str(c).strip()
                    if c and c not in seen:
                        seen.add(c)
                        clean.append(c)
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

    # ---- Escribir SOLO la columna de comentarios con openpyxl (preserva formato) ----
    try:
        keep_vba = base_path.lower().endswith(".xlsm")
        wb = load_workbook(base_path, keep_vba=keep_vba)
    except Exception as e:
        messagebox.showerror("Error abriendo Base con openpyxl", f"{e}")
        return

    if BASE_SHEET not in wb.sheetnames:
        messagebox.showerror("Error", f"No existe la hoja '{BASE_SHEET}' en el Base.")
        return

    ws = wb[BASE_SHEET]

    # Mapear cabeceras (fila 1)
    col_map = {}
    for cell in ws[1]:
        header_norm = normalize_text(cell.value)
        col_map[header_norm] = cell.column  # 1=A

    need_id = normalize_text(COL_ID_BASE)
    need_com = normalize_text(COL_COMENT_BASE)
    if need_id not in col_map or need_com not in col_map:
        messagebox.showerror(
            "Cabeceras no encontradas en openpyxl",
            f"No se encuentran en fila 1: '{COL_ID_BASE}', '{COL_COMENT_BASE}'.\n"
            f"Detectado: {list(col_map.keys())}"
        )
        return

    col_id_idx = col_map[need_id]
    col_com_idx = col_map[need_com]

    # Recorrer filas y escribir comentarios
    max_row = ws.max_row
    actualizados = 0
    sin_match = []
    for r in range(2, max_row + 1):
        id_val = ws.cell(row=r, column=col_id_idx).value
        if id_val is None:
            continue
        id_key = normalize_id(id_val)
        comentario_nuevo = concat_map.get(id_key, "")
        if comentario_nuevo == "":
            # si quieres, registra los que no matchean
            sin_match.append(id_key)
        if APPEND_TO_EXISTING:
            actual = ws.cell(row=r, column=col_com_idx).value
            actual = "" if actual is None else str(actual)
            if actual and comentario_nuevo:
                ws.cell(row=r, column=col_com_idx, value=actual + DELIMITER + comentario_nuevo)
                actualizados += 1
            elif comentario_nuevo:
                ws.cell(row=r, column=col_com_idx, value=comentario_nuevo)
                actualizados += 1
            # si no hay nuevo, no contamos
        else:
            # sobrescribir siempre (aunque sea vacío)
            ws.cell(row=r, column=col_com_idx, value=comentario_nuevo)
            if comentario_nuevo != "":
                actualizados += 1

    # Guardar como copia
    root_base, ext = os.path.splitext(base_path)
    out_path = root_base + "_comentado.xlsx"
    try:
        wb.save(out_path)
    except Exception as e:
        messagebox.showerror("Error guardando", f"{e}")
        return

    # Resumen (muestra algunos sin match para inspección)
    sample = ", ".join(sin_match[:10])
    messagebox.showinfo(
        "Listo",
        f"Archivo generado (formato preservado):\n{out_path}\n\n"
        f"Filas con comentario escrito: {actualizados}\n"
        f"Filas sin match: {len(sin_match)}\n"
        f"{'Ejemplos sin match: ' + sample if sin_match else ''}"
    )

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        tk = tk.Tk(); tk.withdraw()
        messagebox.showerror("Error inesperado", str(e))
        tk.destroy()

# comparar_campos_mayor_existencia.py
import argparse
from pathlib import Path
import pandas as pd
import numpy as np
import io, zipfile
import math
import warnings

# ======== DEBUG (se activa con --debug) ========
DEBUG = False  # se sobreescribe desde CLI
# ==============================================

# ignorar warnings ruidosos de openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

password_antes = "Compras2025"
password_despues = "Compras2025"

try:
    import tkinter as tk
    from tkinter import filedialog
    TK_OK = True
except Exception:
    TK_OK = False

# ---------- Helpers ----------
_EMPTY_EQUIV = {"", "-", "na", "n/a", "s/d", "null", "none"}
_ABSENCE_LABELS = {"no hay", "sin dato", "no aplica"}

def _norm_headername(x) -> str:
    if x is None:
        return ""
    s = str(x).replace("\xa0", " ")
    s = " ".join(s.split()).strip().lower()
    return s

def _is_absence_label(x) -> bool:
    if x is None:
        return False
    try:
        if pd.isna(x):
            return False
    except Exception:
        pass
    s = str(x).replace("\xa0", " ").strip().lower()
    return s in _ABSENCE_LABELS

def _fmt_val_for_report(x):
    if _is_absence_label(x):
        return "NO HAY"
    return "" if _is_empty_like(x) else str(x).strip()

def _is_empty_like(x) -> bool:
    if x is None:
        return True
    try:
        if pd.isna(x):
            return True
    except Exception:
        pass
    s = str(x).replace("\xa0", " ").strip()
    return s.lower() in _EMPTY_EQUIV

def _to_float_or_none(x):
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    if isinstance(x, (int, float, np.integer, np.floating)):
        try:
            if math.isnan(float(x)):
                return None
        except Exception:
            pass
        return float(x)
    s = str(x).strip().replace("\xa0", " ")
    s = s.replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    else:
        if s.count(".") > 1:
            s = s.replace(".", "")
        elif s.count(".") == 1:
            left, right = s.split(".")
            if len(right) == 3 and right.isdigit() and left.isdigit():
                s = left + right
    try:
        return float(s)
    except Exception:
        return None

def _norm_txt(x, normalize_spaces=True, case_insensitive=True):
    if x is None:
        return ""
    s = str(x).replace("\xa0", " ")
    if normalize_spaces:
        s = " ".join(s.split())
    s = s.strip()
    if case_insensitive:
        s = s.lower()
    return s

def _equal(a, b, *, tol: float, rel_tol: float, normalize_spaces: bool,
           case_insensitive: bool = True, zero_empty_equiv: bool = True):
    # vacíos equivalentes
    if _is_empty_like(a) and _is_empty_like(b):
        return True
    # etiquetas de ausencia ≈ vacío
    if _is_absence_label(a) and (_is_absence_label(b) or _is_empty_like(b)):
        return True
    if _is_absence_label(b) and (_is_absence_label(a) or _is_empty_like(a)):
        return True

    fa = _to_float_or_none(a)
    fb = _to_float_or_none(b)

    # 0 ≈ vacío/etiqueta
    if zero_empty_equiv:
        if fa is not None and abs(fa) <= tol and (_is_empty_like(b) or _is_absence_label(b)):
            return True
        if fb is not None and abs(fb) <= tol and (_is_empty_like(a) or _is_absence_label(a)):
            return True

    if fa is not None and fb is not None:
        return math.isclose(fa, fb, abs_tol=max(tol, 0.0), rel_tol=max(rel_tol, 0.0))

    return _norm_txt(a, normalize_spaces, case_insensitive) == _norm_txt(b, normalize_spaces, case_insensitive)

def _clean_headers(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

# --- Desencriptado si aplica ---
def _maybe_decrypt_to_stream(path: str, password: str | None):
    if not password:
        return None
    try:
        with open(path, "rb") as _fh:
            head = _fh.read(4)
        if head.startswith(b"PK\x03\x04"):
            return None
    except Exception:
        pass
    try:
        import msoffcrypto
    except ImportError:
        raise RuntimeError("Instala: pip install msoffcrypto-tool")
    bio_out = io.BytesIO()
    with open(path, "rb") as fh:
        off = msoffcrypto.OfficeFile(fh)
        off.load_key(password=password)
        off.decrypt(bio_out)
    bio_out.seek(0)
    return bio_out

def _load_sheet(path: str, sheet=0, password: str | None = None, header_row: int = 0) -> pd.DataFrame:
    """
    Rápido:
      - Si hay 'password': desencripta y lee con openpyxl + data_only (valores calculados guardados).
      - Si no hay 'password': intenta 'calamine' (muy rápido) y si falla, openpyxl + data_only.
    Evita que Pandas convierta textos a NaN.
    """
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(path)
    if p.name.startswith("~$"):
        raise ValueError(f"Archivo temporal de Excel: {p.name}. Cierra Excel y usa el archivo real.")

    common_kwargs = dict(
        sheet_name=sheet,
        dtype=object,
        header=header_row,
        keep_default_na=False,
        na_filter=False,
    )

    stream = _maybe_decrypt_to_stream(path, password) if password else None
    if stream is not None:
        return pd.read_excel(stream, engine="openpyxl", engine_kwargs={"data_only": True}, **common_kwargs)

    try:
        return pd.read_excel(path, engine="calamine", **common_kwargs)
    except Exception:
        return pd.read_excel(path, engine="openpyxl", engine_kwargs={"data_only": True}, **common_kwargs)

# -------- Verificación selectiva vía Excel (solo celdas necesarias) --------
def _get_display_for_cells(path, sheet, password, header_row_0b,
                           key_to_row, cells, col_pos_map, dbg=None):
    """
    cells: lista de (key, colname). Devuelve dict {(key,col): text} leyendo .Text
    Usa la POSICIÓN de columna (col_pos_map) en lugar de buscar por encabezado.
    """
    out = {}
    try:
        import win32com.client as win32
    except ImportError:
        if dbg: dbg("[DBG] COM no disponible; omito verificación visual.")
        return out

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    prev_calc = getattr(xl, "Calculation", None)
    wb = None
    try:
        try:
            xl.Calculation = -4135  # xlCalculationManual
        except Exception:
            pass

        file_abs = str(Path(path).resolve())

        # 1) intentar sin password
        try:
            wb = xl.Workbooks.Open(file_abs, ReadOnly=True, Local=True)
        except Exception:
            # 2) reintentar con password si la hay
            if password:
                wb = xl.Workbooks.Open(file_abs, ReadOnly=True, Password=password, Local=True)
            else:
                if dbg: dbg("[DBG] No pude abrir el libro y no hay password; omito verificación visual.")
                return out

        ws = wb.Worksheets(sheet + 1) if isinstance(sheet, int) else wb.Worksheets(sheet)

        for key, col in cells:
            row = key_to_row.get(key)
            j = col_pos_map.get(col)  # POSICIÓN 1-BASED de la columna
            if row is None or j is None:
                if dbg: dbg(f"[DBG] Sin fila/col para ({key!r}, {col!r}). row={row}, col_idx={j}")
                continue
            out[(key, col)] = ws.Cells(row, j).Text

        return out

    except Exception as e:
        if dbg: dbg(f"[DBG] Error COM: {e}")
        return out
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if prev_calc is not None:
                xl.Calculation = prev_calc
        except Exception:
            pass
        xl.Quit()

# ---------- Comparador ----------
def comparar_por_campos(
    antes_path: str,
    despues_path: str,
    *,
    sheet_antes=0,
    sheet_despues=0,
    key_col: str = "REFERENCIA FERTRAC",
    numeric_tolerance: float = 0.0,
    relative_tolerance: float = 1e-9,
    normalize_spaces: bool = True,
    output_path=None,
    password_antes: str | None = None,
    password_despues: str | None = None,
    header_row_antes: int = 2,   # 0-based
    header_row_despues: int = 2, # 0-based
    verify_cells_cap: int = 600, # máximo de celdas a verificar vía COM
    debug=False,
    debug_max=60,
    watch_keys=None,
    watch_cols=None,
):
    # ----- Debug helper -----
    dbg_count = 0
    watch_keys = set(watch_keys or [])
    watch_cols = set(watch_cols or [])
    def dbg(msg):
        nonlocal dbg_count
        if not debug:
            return
        if dbg_count < debug_max:
            print(msg)
        dbg_count += 1
    # ------------------------

    dbg("=== DEBUG ACTIVADO ===")
    dbg(f"Archivo ANTES:   {antes_path}")
    dbg(f"Archivo DESPUES: {despues_path}")

    # 1) Lee rápido y limpia
    A = _load_sheet(antes_path, sheet_antes, password=password_antes, header_row=header_row_antes)
    B = _load_sheet(despues_path, sheet_despues, password=password_despues, header_row=header_row_despues)
    A = _clean_headers(A); B = _clean_headers(B)
    dbg(f"Shape A: {A.shape}  |  Shape B: {B.shape}")

    if A.empty and B.empty:
        raise ValueError("Ambos archivos están vacíos.")
    if key_col not in A.columns or key_col not in B.columns:
        raise ValueError(f"No se encontró la columna clave '{key_col}' en ambos archivos.")

    # 2) Conserva posición de fila del DF (0-based)
    A = A.copy(); B = B.copy()
    A["_pos"] = np.arange(len(A))
    B["_pos"] = np.arange(len(B))

    # Normaliza clave y dedup
    A[key_col] = A[key_col].apply(lambda x: _norm_txt(x, True))
    B[key_col] = B[key_col].apply(lambda x: _norm_txt(x, True))
    A = A.drop_duplicates(subset=[key_col], keep="last")
    B = B.drop_duplicates(subset=[key_col], keep="last")

    # Mapear a FILA 1-based de Excel
    rowmap_A = {k: (header_row_antes + 2 + int(pos)) for k, pos in zip(A[key_col], A["_pos"])}
    rowmap_B = {k: (header_row_despues + 2 + int(pos)) for k, pos in zip(B[key_col], B["_pos"])}
    dbg(f"Muestras rowmap_A: {list(rowmap_A.items())[:3]}")
    dbg(f"Muestras rowmap_B: {list(rowmap_B.items())[:3]}")

    # >>>>>> IMPORTANTE: guarda el ORDEN COMPLETO DE COLUMNAS antes de set_index
    cols_A_full = list(A.columns)  # incluye key_col y "_pos"
    cols_B_full = list(B.columns)

    # Índice por clave (dejamos _pos como columna, no como común)
    A = A.set_index(key_col)
    B = B.set_index(key_col)

    # Columnas comunes (excluye _pos)
    comunes = [c for c in A.columns if c in B.columns and c != "_pos"]
    if not comunes:
        raise ValueError("No hay columnas en común (mismo nombre) para comparar.")
    dbg(f"Columnas comunes: {comunes[:8]}{' ...' if len(comunes)>8 else ''}")

    # Mapas nombre->posición 1-based PARA EXCEL usando el orden completo original
    col_pos_map_A = {c: (cols_A_full.index(c) + 1) for c in comunes}
    col_pos_map_B = {c: (cols_B_full.index(c) + 1) for c in comunes}
    dbg(f"col_pos_map_A (muestras): {list(col_pos_map_A.items())[:5]}")
    dbg(f"col_pos_map_B (muestras): {list(col_pos_map_B.items())[:5]}")

    claves = A.index.intersection(B.index)
    dbg(f"Claves en común: {len(claves)}")

    # 3) Detectar celdas sospechosas (vacío vs no vacío)
    sospechosas_A, sospechosas_B = [], []
    for k in claves:
        filaA = A.loc[k, comunes]; filaB = B.loc[k, comunes]
        for c in comunes:
            va = filaA[c]; vb = filaB[c]
            if _is_empty_like(va) and not _is_empty_like(vb):
                if len(sospechosas_A) < verify_cells_cap:
                    sospechosas_A.append((k, c))
            elif _is_empty_like(vb) and not _is_empty_like(va):
                if len(sospechosas_B) < verify_cells_cap:
                    sospechosas_B.append((k, c))

    dbg(f"Sospechosas A (vacío vs no-vacío): {len(sospechosas_A)}")
    dbg(f"Sospechosas B (vacío vs no-vacío): {len(sospechosas_B)}")

    # 4) Traer SOLO esas celdas como se ven en Excel
    disp_A = _get_display_for_cells(
        antes_path, sheet_antes, password_antes, header_row_antes,
        rowmap_A, sospechosas_A, col_pos_map_A, dbg=dbg
    ) if sospechosas_A else {}

    disp_B = _get_display_for_cells(
        despues_path, sheet_despues, password_despues, header_row_despues,
        rowmap_B, sospechosas_B, col_pos_map_B, dbg=dbg
    ) if sospechosas_B else {}

    # 5) Comparar con fallback puntual
    registros = []
    for k in claves:
        filaA = A.loc[k, comunes]; filaB = B.loc[k, comunes]
        for c in comunes:
            va = filaA[c]; vb = filaB[c]
            if _is_empty_like(va) and (k, c) in disp_A and not _is_empty_like(disp_A[(k, c)]):
                dbg(f"[DBG] Fallback A ({k},{c}): {repr(filaA[c])} -> {repr(disp_A[(k,c)])}")
                va = disp_A[(k, c)]
            if _is_empty_like(vb) and (k, c) in disp_B and not _is_empty_like(disp_B[(k, c)]):
                dbg(f"[DBG] Fallback B ({k},{c}): {repr(filaB[c])} -> {repr(disp_B[(k,c)])}")
                vb = disp_B[(k, c)]

            if not _equal(va, vb,
                          tol=numeric_tolerance,
                          normalize_spaces=normalize_spaces,
                          rel_tol=relative_tolerance):

                # --- DEBUG selectivo de diferencias ---
                if debug:
                    if (not watch_keys or k in watch_keys) and (not watch_cols or c in watch_cols):
                        fa = _to_float_or_none(va); fb = _to_float_or_none(vb)
                        dbg(f"[DIF] ref={k} col='{c}': A={repr(va)} | B={repr(vb)}  -> num(A)={fa} num(B)={fb}")

                registros.append({"Referencia": k, "Campo": c, "Valor_antes": va, "Valor_despues": vb})

    cambios = pd.DataFrame(registros)

    # 6) Salida
    columnas_base = ["Referencia", "Campo", "Valor_antes", "Valor_despues", "Cambio"]
    if cambios.empty:
        df_out = pd.DataFrame(columns=columnas_base)
    else:
        cambios["Valor_antes"]   = cambios["Valor_antes"].apply(_fmt_val_for_report)
        cambios["Valor_despues"] = cambios["Valor_despues"].apply(_fmt_val_for_report)
        df_out = (cambios
                  .assign(Cambio=lambda df: df["Valor_antes"] + " → " + df["Valor_despues"])
                  [["Referencia","Campo","Valor_antes","Valor_despues","Cambio"]]
                  .sort_values(["Referencia","Campo"]).reset_index(drop=True))

    if not output_path:
        out_dir = Path(despues_path).parent
        output_path = str(out_dir / "reporte_campos_actualizados.xlsx")

    with pd.ExcelWriter(output_path, engine="openpyxl") as w:
        df_out.to_excel(w, index=False, sheet_name="Cambios")

    dbg("=== DEBUG FIN ===")
    return output_path

# ---------- CLI ----------
def pedir_archivo(titulo):
    if not TK_OK:
        return input(f"{titulo}: ").strip().strip('"')
    root = tk.Tk(); root.withdraw()
    p = filedialog.askopenfilename(title=titulo, filetypes=[("Excel","*.xlsx *.xlsm *.xls")])
    root.destroy()
    return p or ""

def main():
    global DEBUG
    ap = argparse.ArgumentParser(description="Comparar campos entre dos Excel (antes vs después).")
    ap.add_argument("--antes", help="Ruta archivo ANTES (.xlsx/.xlsm/.xls)")
    ap.add_argument("--despues", help="Ruta archivo DESPUES (.xlsx/.xlsm/.xls)")
    ap.add_argument("--sheet-antes", default=0)
    ap.add_argument("--sheet-despues", default=0)
    ap.add_argument("--key", dest="key_col", default=None)
    ap.add_argument("--tol", dest="tol", type=float, default=0.0, help="Tolerancia numérica ABS")
    ap.add_argument("--rtol", type=float, default=1e-9, help="Tolerancia numérica REL")
    ap.add_argument("--no-norm-spaces", action="store_true")
    ap.add_argument("--out", dest="out", default=None)
    ap.add_argument("--header-antes", type=int, default=3)
    ap.add_argument("--header-despues", type=int, default=3)
    ap.add_argument("--pwd-antes",   default=None)
    ap.add_argument("--pwd-despues", default=None)
    ap.add_argument("--verify-cells", type=int, default=400,
                    help="Máximo de celdas a verificar en Excel (Range.Text). Default: 400")
    # ---- Flags de debug ----
    ap.add_argument("--debug", action="store_true", help="Activa trazas de diagnóstico")
    ap.add_argument("--debug-max", type=int, default=60, help="Máximo de líneas de debug")
    ap.add_argument("--watch-key", action="append", default=[], help="Referencia a trazar (repetible)")
    ap.add_argument("--watch-col", action="append", default=[], help="Columna a trazar (repetible)")

    args = ap.parse_args()
    DEBUG = bool(args.debug)

    antes = args.antes or pedir_archivo("Selecciona archivo ANTES")
    despues = args.despues or pedir_archivo("Selecciona archivo DESPUES")
    if not antes or not despues:
        raise SystemExit("Debes seleccionar/proveer ambos archivos.")

    sheet_a = int(args.sheet_antes) if str(args.sheet_antes).isdigit() else args.sheet_antes
    sheet_b = int(args.sheet_despues) if str(args.sheet_despues).isdigit() else args.sheet_despues

    out = comparar_por_campos(
        antes_path=antes,
        despues_path=despues,
        sheet_antes=sheet_a,
        sheet_despues=sheet_b,
        key_col=(args.key_col or "REFERENCIA FERTRAC"),
        numeric_tolerance=args.tol,
        relative_tolerance=args.rtol,
        normalize_spaces=not args.no_norm_spaces,
        output_path=args.out,
        password_antes=(args.pwd_antes or password_antes),
        password_despues=(args.pwd_despues or password_despues),
        header_row_antes=(args.header_antes - 1),
        header_row_despues=(args.header_despues - 1),
        verify_cells_cap=args.verify_cells,
        debug=DEBUG,
        debug_max=args.debug_max,
        watch_keys=args.watch_key,
        watch_cols=args.watch_col,
    )
    print(f"✅ Reporte generado: {out}")

if __name__ == "__main__":
    main()

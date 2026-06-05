"""
generate_sdo_performance.py — v1
=================================
Generate Review Performance SDO: 1 file multi-sheet (1 sheet per SDO)

Setiap sheet berisi:
  - Info SDO (Nama, RSM, ASM, SPV, Area, Coverage Area)
  - VALUE (Total with VAT) per Cycle/Year — Grand Total, Average, % Growth, YTD, % Growth YTD
  - BUYING ACCOUNT (jumlah customer unik) per Cycle/Year
  - NOO (New Outlet Opening) per Cycle/Year
  - VISIT (jumlah visit) per Cycle/Year

CARA PAKAI:
  1 SDO:
    python generate_sdo_performance.py <raw_sellin.csv> <raw_noo.csv> <raw_visit.csv> <sdo_info.csv> <output.xlsx> "NAMA SDO"

  Banyak SDO (pisah koma):
    python generate_sdo_performance.py <raw_sellin.csv> <raw_noo.csv> <raw_visit.csv> <sdo_info.csv> <output.xlsx> "SDO A,SDO B,SDO C"

  Dari file daftar SDO (1 kolom: sdo_name):
    python generate_sdo_performance.py <raw_sellin.csv> <raw_noo.csv> <raw_visit.csv> <sdo_info.csv> <output.xlsx> daftar_sdo.csv

Kolom yang diperlukan:
  raw_sellin : SDO Name, Total (with VAT), Customer Name (utk BA), Year, Cycle
  raw_noo    : SDO NAME, TAHUN, CYCLE  (sudah di-filter Status=APPROVE di sumbernya, atau kolom Status)
  raw_visit  : SDO Name, Year/Cycle/Count — format pivot Sheet3 (kolom: SDO | C0125 | C0225 | ...)
               ATAU raw dengan kolom: SDO Name, Year, Cycle, visit_count
  sdo_info   : SDO NAME, SPV, ASM, RSM, COVERAGE AREA, AREA
"""

import sys, os, time
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── KONFIGURASI ────────────────────────────────────────────────────────────────
YEARS_VALUE  = [2023, 2024, 2025, 2026]
CYCLES       = [f"C{str(i).zfill(2)}" for i in range(1, 13)]
CYCLE_IDX    = {c: i for i, c in enumerate(CYCLES)}

FMT_CURRENCY = '#,##0;(#,##0);"-"'
FMT_PCT      = '0.00%;-0.00%;"-"'
FMT_INT      = '#,##0;(#,##0);"-"'

# ── WARNA ──────────────────────────────────────────────────────────────────────
C_HEADER     = "1F4E79"   # biru tua — header kolom tahun
C_SECTION    = "2E75B6"   # biru medium — label section (VALUE, BUYING ACCOUNT, dll)
C_LABEL      = "D6E4F0"   # biru muda — label cycle
C_GRAND      = "FFE699"   # kuning — grand total
C_AVG        = "F8CBAD"   # oranye muda — average
C_GROWTH     = "A9D08E"   # hijau — % growth
C_YTD        = "B4C6E7"   # biru muda — YTD
C_INFO_LBL   = "D9E1F2"   # abu biru — info header
C_WHITE      = "FFFFFF"
C_BLACK      = "000000"

# ── STYLE HELPERS ──────────────────────────────────────────────────────────────
def _side(): return Side(style="thin")
def _border(): return Border(left=_side(), right=_side(), top=_side(), bottom=_side())
def _fill(h): return PatternFill("solid", start_color=h, fgColor=h)
def _font(bold=False, size=10, color="000000", italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)

def sh(cell, bg=C_HEADER, fg=C_WHITE, size=10):
    """Style: header (dark bg, white text, bold, center)"""
    cell.font      = _font(bold=True, color=fg, size=size)
    cell.fill      = _fill(bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = _border()

def sl(cell, bold=False, bg=None, color=C_BLACK):
    """Style: label (left align)"""
    cell.font      = _font(bold=bold, color=color)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border    = _border()
    if bg: cell.fill = _fill(bg)

def sv(cell, fmt=None, bg=None, bold=False):
    """Style: value (right align)"""
    cell.font      = _font(bold=bold)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border    = _border()
    if fmt: cell.number_format = fmt
    if bg:  cell.fill = _fill(bg)

def sc(cell, bg, bold=False, fmt=None, fg=C_BLACK):
    """Style: colored value cell"""
    cell.font      = _font(bold=bold, color=fg)
    cell.fill      = _fill(bg)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border    = _border()
    if fmt: cell.number_format = fmt

# ── LOAD DATA ──────────────────────────────────────────────────────────────────
def _read_csv_auto(path, needed_cols, dtype=None):
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        first = f.readline()
    sep     = ";" if first.count(";") > first.count(",") else ","
    decimal = "," if sep == ";" else "."
    return pd.read_csv(path, usecols=needed_cols, dtype=dtype,
                       sep=sep, decimal=decimal, low_memory=False)

def load_sellin(path):
    needed = ["SDO Name", "Customer Name", "Total (with VAT)", "Year", "Cycle"]
    t0 = time.time()
    print("  [Sell In] Membaca...")
    if path.lower().endswith(".csv"):
        df = _read_csv_auto(path, needed, dtype={"Year": str})
    else:
        df = pd.read_excel(path, usecols=needed, dtype={"Year": str}, engine="openpyxl")
    df["Year"]  = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
    df["Total (with VAT)"] = pd.to_numeric(df["Total (with VAT)"], errors="coerce").fillna(0)
    df["SDO Name"] = df["SDO Name"].astype(str).str.strip().str.upper()
    df["Cycle"]    = df["Cycle"].astype(str).str.strip()

    max_yr      = df[df["Year"] > 0]["Year"].max()
    df_latest   = df[df["Year"] == max_yr]
    valid       = [c for c in CYCLES if c in df_latest["Cycle"].unique()]
    last_cycle_n = CYCLE_IDX[valid[-1]] + 1 if valid else 1
    print(f"  [Sell In] {len(df):,} baris | tahun terbaru: {max_yr} | cycle terakhir: C{str(last_cycle_n).zfill(2)} ({time.time()-t0:.1f}s)")
    return df, last_cycle_n

def load_noo(path):
    """Raw data NOO — kolom: SDO NAME, TAHUN, CYCLE (+ opsional Status)"""
    print("  [NOO] Membaca...")
    needed = None  # baca semua, nanti filter
    if path.lower().endswith(".csv"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            first = f.readline()
        sep = ";" if first.count(";") > first.count(",") else ","
        df = pd.read_csv(path, sep=sep, low_memory=False)
    else:
        df = pd.read_excel(path, engine="openpyxl")

    # Normalize kolom nama
    df.columns = df.columns.str.strip()

    # Filter status APPROVE jika ada kolom Status
    if "Status" in df.columns:
        df = df[df["Status"].astype(str).str.upper() == "APPROVE"]

    # Pastikan kolom yang dibutuhkan ada
    sdo_col   = next((c for c in df.columns if "SDO" in c.upper() and "NAME" in c.upper()), None)
    tahun_col = next((c for c in df.columns if "TAHUN" in c.upper() or c.upper() == "YEAR"), None)
    cycle_col = next((c for c in df.columns if c.upper() == "CYCLE"), None)

    if not all([sdo_col, tahun_col, cycle_col]):
        print(f"  [NOO] ⚠️  Kolom tidak ditemukan (SDO={sdo_col}, TAHUN={tahun_col}, CYCLE={cycle_col})")
        return pd.DataFrame(columns=["SDO Name", "Year", "Cycle", "noo"])

    df = df[[sdo_col, tahun_col, cycle_col]].copy()
    df.columns = ["SDO Name", "Year", "Cycle"]
    df["SDO Name"] = df["SDO Name"].astype(str).str.strip().str.upper()
    df["Year"]     = pd.to_numeric(df["Year"], errors="coerce").fillna(0).astype(int)
    df["Cycle"]    = df["Cycle"].astype(str).str.strip()
    df["noo"]      = 1

    result = df.groupby(["SDO Name", "Year", "Cycle"])["noo"].sum().reset_index()
    print(f"  [NOO] {len(result):,} baris agregat")
    return result

def load_visit(path):
    """
    Raw visit — bisa 2 format:
    1. Pivot: kolom SDO | C0125 | C0225 | ... (format Sheet3 di template)
       Pola: 5 karakter, C + 2 digit cycle + 2 digit tahun, cycle 01-12
    2. Raw: kolom SDO Name, Year, Cycle, count
    """
    import re
    print("  [Visit] Membaca...")
    if path.lower().endswith(".csv"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            first = f.readline()
        sep = ";" if first.count(";") > first.count(",") else ","
        df = pd.read_csv(path, sep=sep, low_memory=False)
    else:
        df = pd.read_excel(path, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]

    sdo_col = df.columns[0]

    # Deteksi pivot: kolom pola C0125, C0225, ..., C1225 (cycle 01-12, tahun 2 digit)
    pivot_pat = re.compile(r'^C(0[1-9]|1[0-2])(\d{2})$')
    pivot_cols = [c for c in df.columns if isinstance(c, str) and pivot_pat.match(c)]

    if pivot_cols:
        # Format pivot: melt jadi long
        df[sdo_col] = df[sdo_col].astype(str).str.strip().str.upper()
        df_melt = df[[sdo_col] + pivot_cols].melt(
            id_vars=sdo_col, var_name="ColCode", value_name="visit"
        )
        # ColCode: C0125 → Cycle=C01, Year=2025
        df_melt["Cycle"] = df_melt["ColCode"].str[:3]          # C01
        df_melt["Year"]  = ("20" + df_melt["ColCode"].str[3:5]).astype(int)  # 2025
        df_melt["SDO Name"] = df_melt[sdo_col]
        df_melt["visit"] = pd.to_numeric(df_melt["visit"], errors="coerce").fillna(0)
        result = df_melt.groupby(["SDO Name", "Year", "Cycle"])["visit"].sum().reset_index()
        print(f"  [Visit] Format pivot terdeteksi ({len(pivot_cols)} kolom cycle)")
    else:
        # Format raw: cari kolom SDO, Year, Cycle, Visit
        sdo_c = next((c for c in df.columns if "SDO" in c.upper()), sdo_col)
        yr_c  = next((c for c in df.columns if c.upper() in ("YEAR", "TAHUN")), None)
        cyc_c = next((c for c in df.columns if "CYCLE" in c.upper()), None)
        cnt_c = next((c for c in df.columns if "VISIT" in c.upper() or "COUNT" in c.upper()), None)

        missing = [name for name, col in [("Year/Tahun", yr_c), ("Cycle", cyc_c), ("Visit/Count", cnt_c)] if col is None]
        if missing:
            print(f"  [Visit] ⚠️  Kolom tidak ditemukan: {', '.join(missing)}")
            print(f"  [Visit] Kolom tersedia: {list(df.columns)}")
            return pd.DataFrame(columns=["SDO Name", "Year", "Cycle", "visit"])

        df["SDO Name"] = df[sdo_c].astype(str).str.strip().str.upper()
        df["Year"]     = pd.to_numeric(df[yr_c], errors="coerce").fillna(0).astype(int)
        df["Cycle"]    = df[cyc_c].astype(str).str.strip()
        df["visit"]    = pd.to_numeric(df[cnt_c], errors="coerce").fillna(0)
        result = df.groupby(["SDO Name", "Year", "Cycle"])["visit"].sum().reset_index()
        print(f"  [Visit] Format raw terdeteksi")

    print(f"  [Visit] {len(result):,} baris agregat")
    return result

def load_sdo_info(path):
    """Master data SDO: SDO NAME, SPV, ASM, RSM, COVERAGE AREA, AREA"""
    if path.lower().endswith(".csv"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            first = f.readline()
        sep = ";" if first.count(";") > first.count(",") else ","
        df = pd.read_csv(path, sep=sep)
    else:
        df = pd.read_excel(path, engine="openpyxl")
    df.columns = df.columns.str.strip()
    sdo_col = next((c for c in df.columns if "SDO" in c.upper()), df.columns[0])
    df[sdo_col] = df[sdo_col].astype(str).str.strip().str.upper()
    df = df.rename(columns={sdo_col: "SDO NAME"})
    return df.set_index("SDO NAME")

# ── PIVOT HELPER ───────────────────────────────────────────────────────────────
def make_pivot(df_long, value_col, years=YEARS_VALUE):
    """Buat pivot Cycle x Year dari dataframe long"""
    pv = (df_long.pivot_table(index="Cycle", columns="Year",
                              values=value_col, aggfunc="sum", fill_value=0)
                 .reindex(CYCLES, fill_value=0))
    for yr in years:
        if yr not in pv.columns:
            pv[yr] = 0
    return pv[years]

def calc_avg(pv, last_cycle_n, years=YEARS_VALUE):
    """Hitung average per tahun (logika sama dengan generate_performance.py)"""
    avg_val = {}
    max_yr  = max((yr for yr in years if yr != 2026 and pv[yr].sum() > 0), default=0)
    for yr in years:
        if yr == 2026:
            avg_val[yr] = None; continue
        col       = pv[yr]
        first_idx = next((i for i, c in enumerate(CYCLES) if col.get(c, 0) != 0), None)
        if first_idx is None:
            avg_val[yr] = 0.0; continue
        last_idx  = max(i for i, c in enumerate(CYCLES) if col.get(c, 0) != 0)
        end_idx   = 11 if yr < max_yr else last_idx
        denom     = end_idx - first_idx + 1
        total     = sum(col.get(CYCLES[i], 0) for i in range(first_idx, end_idx + 1))
        avg_val[yr] = total / denom if denom else 0.0
    return avg_val

# ── TULIS 1 SHEET ──────────────────────────────────────────────────────────────
def write_sheet(wb, sdo_name, df_sellin, df_noo, df_visit, sdo_info_df, last_cycle_n, sheet_idx):
    sdo_up = sdo_name.upper()

    # ── Info SDO ───────────────────────────────────────────────────────────────
    info = {"name": sdo_name, "rsm": "", "asm": "", "spv": "", "area": "", "coverage": ""}
    if sdo_up in sdo_info_df.index:
        row = sdo_info_df.loc[sdo_up]
        def g(key):
            v = next((str(row[c]) for c in row.index if key.upper() in c.upper()), "")
            return "" if v in ("nan", "None") else v
        info["rsm"]      = g("RSM")
        info["asm"]      = g("ASM")
        info["spv"]      = g("SPV")
        info["area"]     = g("AREA")
        info["coverage"] = g("COVERAGE")

    # ── Buat sheet ─────────────────────────────────────────────────────────────
    sheet_name = sdo_name[:31]
    existing   = [s.title for s in wb.worksheets]
    if sheet_name in existing:
        sheet_name = f"{sheet_name[:28]}_{sheet_idx}"
    ws = wb.create_sheet(title=sheet_name)

    # ── Layout kolom ───────────────────────────────────────────────────────────
    # Kiri  : VALUE & NOO   → B(2) SDO Name | C(3) Cycle | D-G tahun | H Grand Total
    # Kanan : BA & VISIT    → I(9) SDO Name | J(10) Cycle | K-N tahun | O Grand Total
    # kolom: B=2 C=3 D=4 E=5 F=6 G=7 H=8 | (gap) | I=9 J=10 K=11 L=12 M=13 N=14 O=15
    #        SDO  Cycle  Y1  Y2  Y3  Y4  GT              SDO  Cycle  Y1   Y2   Y3   Y4  GT

    L_SDO   = 2   # kolom SDO Name (kiri)
    L_CYC   = 3   # kolom Cycle (kiri)
    L_YR1   = 4   # kolom tahun pertama (kiri)
    L_GT    = L_YR1 + len(YEARS_VALUE)   # = 8, Grand Total kiri

    R_SDO   = 9   # kolom SDO Name (kanan)
    R_CYC   = 10
    R_YR1   = 11
    R_GT    = R_YR1 + len(YEARS_VALUE)   # = 15, Grand Total kanan

    C_SECT_GREY = "D9D9D9"   # warna label section sesuai permintaan
    C_HDR_DARK  = "595959"   # abu gelap untuk header tahun
    C_WHITE     = "FFFFFF"

    # ── Row 1-7: Info SDO ──────────────────────────────────────────────────────
    info_rows = [
        ("Nama SDO",      info["name"]),
        ("RSM",           info["rsm"]),
        ("ASM",           info["asm"]),
        ("SPV",           info["spv"]),
        ("AREA",          info["area"]),
        ("COVERAGE AREA", info["coverage"]),
    ]
    for r, (lbl, val) in enumerate(info_rows, start=1):
        cl = ws.cell(row=r, column=L_SDO, value=lbl)
        cl.font = _font(bold=True); cl.fill = _fill(C_INFO_LBL)
        cl.border = _border(); cl.alignment = Alignment(horizontal="left")
        cv = ws.cell(row=r, column=L_CYC, value=val)
        cv.font = _font(); cv.border = _border()
        ws.merge_cells(start_row=r, start_column=L_CYC, end_row=r, end_column=L_GT)

    # ── Helper: tulis 1 blok (kiri atau kanan) ────────────────────────────────
    def write_block(start_row, section_label, pv, avg_val, fmt,
                    col_sdo, col_cyc, col_yr1, col_gt):
        """
        Tulis blok mulai start_row di kolom yang ditentukan.
        Struktur:  section label (merge col_sdo:col_gt)
                   header: SDO Name | Cycle | Y1 | Y2 | Y3 | Y4 | Grand Total
                   data C01-C12
                   Grand Total row
                   YTD | Growth | Avg | Growth (summary rows, hanya col_cyc:col_gt)
        Return: row setelah blok selesai
        """
        R     = start_row
        years = YEARS_VALUE
        NY    = len(years)

        # --- Section label ---
        c = ws.cell(row=R, column=col_sdo, value=section_label)
        c.font      = _font(bold=True, size=11, color="000000")
        c.fill      = _fill(C_SECT_GREY)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _border()
        ws.merge_cells(start_row=R, start_column=col_sdo, end_row=R, end_column=col_gt)
        R += 1

        # --- Header row: SDO Name | Cycle | tahun... | Grand Total ---
        for col, val in [(col_sdo, "SDO Name"), (col_cyc, "Cycle")]:
            sh(ws.cell(row=R, column=col, value=val), bg=C_HDR_DARK)
        for ci, yr in enumerate(years, start=col_yr1):
            sh(ws.cell(row=R, column=ci, value=yr), bg=C_HDR_DARK)
        sh(ws.cell(row=R, column=col_gt, value="Grand Total"), bg=C_HDR_DARK)
        HDR_ROW = R; R += 1

        # --- Data C01-C12 ---
        DATA_START = R
        for cycle in CYCLES:
            ws.cell(row=R, column=col_sdo, value=sdo_name).border = _border()
            c = ws.cell(row=R, column=col_cyc, value=cycle)
            sl(c, bg=C_LABEL)
            for ci, yr in enumerate(years, start=col_yr1):
                val = float(pv[yr].get(cycle, 0)) if yr in pv.columns else 0.0
                sv(ws.cell(row=R, column=ci, value=val), fmt=fmt)
            # Grand Total kolom per baris = sum semua tahun di baris itu
            cols_yr = [get_column_letter(col_yr1 + i) for i in range(NY)]
            gt_formula = "=" + "+".join(f"{cl}{R}" for cl in cols_yr)
            sc(ws.cell(row=R, column=col_gt, value=gt_formula), C_GRAND, fmt=fmt)
            R += 1
        DATA_END = R - 1

        # --- Grand Total row ---
        c = ws.cell(row=R, column=col_sdo, value=f"{sdo_name} Total")
        c.font = _font(bold=True); c.fill = _fill(C_GRAND); c.border = _border()
        ws.cell(row=R, column=col_cyc).border = _border()
        ws.cell(row=R, column=col_cyc).fill   = _fill(C_GRAND)
        for ci in range(col_yr1, col_gt + 1):
            cl  = get_column_letter(ci)
            cel = ws.cell(row=R, column=ci, value=f"=SUM({cl}{DATA_START}:{cl}{DATA_END})")
            sc(cel, C_GRAND, bold=True, fmt=fmt)
        GT_ROW = R; R += 1

        # --- 1 baris kosong pemisah ---
        R += 1

        # --- Summary rows (col_cyc dan col_yr1:col_gt) ---
        ytd_lbl = f"YTD (s/d C{str(last_cycle_n).zfill(2)})"

        def summary_row(label, bg, values_fn, pct=False):
            nonlocal R
            ws.cell(row=R, column=col_sdo).border = _border()
            c = ws.cell(row=R, column=col_cyc, value=label)
            sl(c, bg=bg); c.fill = _fill(bg)
            for ci in range(col_yr1, col_gt + 1):
                cel = ws.cell(row=R, column=ci, value=values_fn(ci))
                sc(cel, bg, fmt=FMT_PCT if pct else fmt)
            # Grand Total kolom summary = kosong (tidak dijumlah)
            ws.cell(row=R, column=col_gt).value = None
            R += 1

        # YTD
        def ytd_val(ci):
            if ci == col_gt: return None
            cl = get_column_letter(ci)
            return f"=SUM({cl}{DATA_START}:{cl}{DATA_START+last_cycle_n-1})"
        summary_row(ytd_lbl, C_YTD, ytd_val)
        YTD_ROW = R - 1

        # Growth YTD
        def growytd_val(ci):
            if ci == col_gt or ci == col_yr1: return 0
            cl = get_column_letter(ci); prev = get_column_letter(ci-1)
            return f"=IFERROR(({cl}{YTD_ROW}-{prev}{YTD_ROW})/{prev}{YTD_ROW},0)"
        summary_row("GROWTH", C_GROWTH, growytd_val, pct=True)

        # Average
        def avg_val_fn(ci):
            if ci == col_gt: return None
            yr = years[ci - col_yr1] if col_yr1 <= ci < col_yr1 + NY else None
            if yr is None: return None
            if yr == 2026:
                cl = get_column_letter(ci)
                return f'=IFERROR(AVERAGEIF({cl}{DATA_START}:{cl}{DATA_END},">0"),0)'
            return avg_val.get(yr, 0.0) or 0.0
        summary_row("AVG", C_AVG, avg_val_fn)
        AVG_ROW = R - 1

        # Growth (dari Avg)
        def growavg_val(ci):
            if ci == col_gt or ci == col_yr1: return 0
            cl = get_column_letter(ci); prev = get_column_letter(ci-1)
            return f"=IFERROR(({cl}{AVG_ROW}-{prev}{AVG_ROW})/{prev}{AVG_ROW},0)"
        summary_row("GROWTH", C_GROWTH, growavg_val, pct=True)

        # Yearly growth (Grand Total YoY)
        def yearly_val(ci):
            if ci == col_gt or ci == col_yr1: return 0 if ci == col_yr1 else None
            cl = get_column_letter(ci); prev = get_column_letter(ci-1)
            return f"=IFERROR(({cl}{GT_ROW}-{prev}{GT_ROW})/{prev}{GT_ROW},0)"
        summary_row("YEARLY GROWTH", C_GROWTH, yearly_val, pct=True)

        return R  # baris berikutnya

    # ── Siapkan data ───────────────────────────────────────────────────────────
    df_s    = df_sellin[df_sellin["SDO Name"] == sdo_up].copy()
    pv_val  = make_pivot(df_s, "Total (with VAT)")
    avg_val = calc_avg(pv_val, last_cycle_n)

    df_ba   = df_s.groupby(["Cycle", "Year"])["Customer Name"].nunique().reset_index()
    df_ba   = df_ba.rename(columns={"Customer Name": "ba"})
    pv_ba   = make_pivot(df_ba, "ba")
    avg_ba  = calc_avg(pv_ba, last_cycle_n)

    df_n    = df_noo[df_noo["SDO Name"] == sdo_up].copy()
    pv_noo  = make_pivot(df_n, "noo")
    avg_noo = calc_avg(pv_noo, last_cycle_n)

    df_v    = df_visit[df_visit["SDO Name"] == sdo_up].copy()
    pv_vis  = make_pivot(df_v, "visit")
    avg_vis = calc_avg(pv_vis, last_cycle_n)

    # ── Tulis blok ─────────────────────────────────────────────────────────────
    START_ROW = 10  # baris pertama blok (setelah info SDO + 2 baris kosong)

    # Kiri: VALUE mulai row 10
    row_after_val = write_block(START_ROW, "VALUE", pv_val, avg_val, FMT_CURRENCY,
                                L_SDO, L_CYC, L_YR1, L_GT)

    # Kanan: BUYING ACCOUNT mulai row 10 (sejajar VALUE)
    row_after_ba  = write_block(START_ROW, "BUYING ACCOUNT", pv_ba, avg_ba, FMT_INT,
                                R_SDO, R_CYC, R_YR1, R_GT)

    # Baris mulai NOO & VISIT = max dari keduanya + 1 baris kosong
    noo_start = max(row_after_val, row_after_ba) + 1

    # Kiri: NOO
    write_block(noo_start, "NOO", pv_noo, avg_noo, FMT_INT,
                L_SDO, L_CYC, L_YR1, L_GT)

    # Kanan: VISIT
    write_block(noo_start, "VISIT", pv_vis, avg_vis, FMT_INT,
                R_SDO, R_CYC, R_YR1, R_GT)

    # ── Column widths & freeze ─────────────────────────────────────────────────
    col_widths = {
        1: 2,    # A spacer
        2: 20,   # B SDO Name kiri
        3: 7,    # C Cycle
        4: 14, 5: 14, 6: 14, 7: 14,  # D-G tahun
        8: 14,   # H Grand Total kiri
        9: 2,    # I spacer/gap
        10: 20,  # J SDO Name kanan -- NOTE: karena R_SDO=9 sekarang geser
    }
    # Sesuaikan dengan posisi aktual kolom
    widths = {
        1: 2,    # A
        2: 20,   # B (L_SDO)
        3: 7,    # C (L_CYC)
        4: 14, 5: 14, 6: 14, 7: 14,   # D-G (tahun)
        8: 14,   # H (L_GT)
        9: 20,   # I (R_SDO)
        10: 7,   # J (R_CYC)
        11: 14, 12: 14, 13: 14, 14: 14,  # K-N (tahun)
        15: 14,  # O (R_GT)
    }
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = f"D{START_ROW + 2}"

    return sdo_name

# ── BUILD REPORT ───────────────────────────────────────────────────────────────
def build_report(sellin_path, noo_path, visit_path, sdo_info_path, out_path, sdo_list):
    print(f"\n{'='*55}")
    print(f"  GENERATE SDO PERFORMANCE REPORT")
    print(f"  {len(sdo_list)} SDO → {out_path}")
    print(f"{'='*55}")

    print("\n[1/5] Load Sell In data...")
    df_sellin, last_cycle_n = load_sellin(sellin_path)

    print("\n[2/5] Load NOO data...")
    df_noo = load_noo(noo_path)

    print("\n[3/5] Load Visit data...")
    df_visit = load_visit(visit_path)

    print("\n[4/5] Load SDO info...")
    sdo_info_df = load_sdo_info(sdo_info_path)

    print("\n[5/5] Generate sheet per SDO...")
    wb = Workbook()
    wb.remove(wb.active)

    ok, skip = [], []
    for idx, sdo_name in enumerate(sdo_list, start=1):
        sdo_up = sdo_name.upper()
        has_data = (
            (df_sellin["SDO Name"] == sdo_up).any() or
            (df_noo["SDO Name"] == sdo_up).any()    or
            (df_visit["SDO Name"] == sdo_up).any()
        )
        if not has_data:
            print(f"  [{idx:>3}/{len(sdo_list)}] ⚠️  {sdo_name} — tidak ada data, dilewati")
            skip.append(sdo_name)
            continue

        write_sheet(wb, sdo_name, df_sellin, df_noo, df_visit, sdo_info_df, last_cycle_n, idx)
        print(f"  [{idx:>3}/{len(sdo_list)}] ✅  {sdo_name} (YTD s/d C{str(last_cycle_n).zfill(2)})")
        ok.append(sdo_name)

    wb.save(out_path)

    print(f"\n{'='*55}")
    print(f"  ✅ Selesai: {out_path}")
    print(f"  Berhasil : {len(ok)} SDO")
    if skip:
        print(f"  Dilewati : {len(skip)} SDO — {', '.join(skip)}")
    print(f"{'='*55}\n")


# ── ENTRY POINT ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    if len(sys.argv) < 7:
        print(__doc__)
        print("\nCONTOH:")
        print("  python generate_sdo_performance.py raw_sellin.csv raw_noo.csv raw_visit.csv data_sdo.xlsx output.xlsx \"NAUFAL AHMAD SHOLEH\"")
        print("  python generate_sdo_performance.py raw_sellin.csv raw_noo.csv raw_visit.csv data_sdo.xlsx output.xlsx \"SDO A,SDO B\"")
        sys.exit(1)

    sellin_path  = sys.argv[1]
    noo_path     = sys.argv[2]
    visit_path   = sys.argv[3]
    sdo_info_path = sys.argv[4]
    out_path     = sys.argv[5]
    arg6         = sys.argv[6]

    # Cek apakah arg6 adalah file daftar SDO
    if arg6.lower().endswith(".csv") and os.path.isfile(arg6):
        with open(arg6) as f:
            lines = [l.strip() for l in f if l.strip()]
        sdo_list = [l for l in lines if not l.lower().startswith("sdo")]
    else:
        sdo_list = [s.strip() for s in arg6.split(",")]

    build_report(sellin_path, noo_path, visit_path, sdo_info_path, out_path, sdo_list)

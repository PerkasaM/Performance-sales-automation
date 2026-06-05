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
    2. Raw: kolom SDO Name, Year, Cycle, count
    """
    print("  [Visit] Membaca...")
    if path.lower().endswith(".csv"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            first = f.readline()
        sep = ";" if first.count(";") > first.count(",") else ","
        df = pd.read_csv(path, sep=sep, low_memory=False)
    else:
        df = pd.read_excel(path, engine="openpyxl")
    df.columns = df.columns.str.strip()

    # Deteksi format pivot (kolom seperti C0125, C0225, ...)
    cycle_cols = [c for c in df.columns if len(str(c)) == 5 and str(c)[:2] == "C0" or
                  (len(str(c)) == 5 and str(c)[0] == "C" and str(c)[1:3].isdigit())]
    pivot_cols = [c for c in df.columns if isinstance(c, str) and len(c) == 5 and c[0]=="C" and c[1:3].isdigit() and c[3:5].isdigit()]

    sdo_col = df.columns[0]  # kolom pertama biasanya SDO

    if pivot_cols:
        # Format pivot: melt jadi long
        df[sdo_col] = df[sdo_col].astype(str).str.strip().str.upper()
        df_melt = df[[sdo_col] + pivot_cols].melt(id_vars=sdo_col, var_name="DummyCycle", value_name="visit")
        # DummyCycle: C0125 → Year=2025, Cycle=C01
        df_melt["Year"]  = ("20" + df_melt["DummyCycle"].str[3:5]).astype(int)
        df_melt["Cycle"] = df_melt["DummyCycle"].str[:3]  # C01
        df_melt["SDO Name"] = df_melt[sdo_col]
        result = df_melt.groupby(["SDO Name", "Year", "Cycle"])["visit"].sum().reset_index()
    else:
        # Format raw
        sdo_c   = next((c for c in df.columns if "SDO" in c.upper()), df.columns[0])
        yr_c    = next((c for c in df.columns if "YEAR" in c.upper() or "TAHUN" in c.upper()), None)
        cyc_c   = next((c for c in df.columns if "CYCLE" in c.upper()), None)
        cnt_c   = next((c for c in df.columns if "VISIT" in c.upper() or "COUNT" in c.upper()), None)
        df["SDO Name"] = df[sdo_c].astype(str).str.strip().str.upper()
        df["Year"]  = pd.to_numeric(df[yr_c], errors="coerce").fillna(0).astype(int)
        df["Cycle"] = df[cyc_c].astype(str).str.strip()
        df["visit"] = pd.to_numeric(df[cnt_c], errors="coerce").fillna(0)
        result = df.groupby(["SDO Name", "Year", "Cycle"])["visit"].sum().reset_index()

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

    NY = len(YEARS_VALUE)  # 4 tahun
    # Kolom layout:
    # A(1)=spacer, B(2)=label, C(3)=Y1, D(4)=Y2, E(5)=Y3, F(6)=Y4
    COL_LBL  = 2
    COL_START = 3  # kolom tahun pertama
    COL_END   = COL_START + NY - 1

    # ── Row 1-6: Info SDO ──────────────────────────────────────────────────────
    info_rows = [
        ("Nama SDO",      info["name"]),
        ("RSM",           info["rsm"]),
        ("ASM",           info["asm"]),
        ("SPV",           info["spv"]),
        ("Area",          info["area"]),
        ("Coverage Area", info["coverage"]),
    ]
    for r, (lbl, val) in enumerate(info_rows, start=1):
        c_lbl = ws.cell(row=r, column=COL_LBL, value=lbl)
        c_lbl.font = _font(bold=True); c_lbl.fill = _fill(C_INFO_LBL)
        c_lbl.border = _border()
        c_lbl.alignment = Alignment(horizontal="left")
        c_val = ws.cell(row=r, column=COL_START, value=val)
        c_val.font = _font(); c_val.border = _border()
        # Merge kolom nilai supaya lebar
        ws.merge_cells(start_row=r, start_column=COL_START,
                       end_row=r, end_column=COL_END)

    # ── Helper: tulis blok section (VALUE / BUYING ACCOUNT / NOO / VISIT) ─────
    def write_block(start_row, section_label, pv, avg_val, fmt, last_cycle_n, is_int=False):
        """
        Tulis 1 blok: header tahun + C01-C12 + Grand Total + Average + % Growth + YTD + % Growth YTD
        Return: row setelah blok ini
        """
        R = start_row

        # Section label (merge span B-F)
        c = ws.cell(row=R, column=COL_LBL, value=section_label)
        sh(c, bg=C_SECTION, size=11)
        ws.merge_cells(start_row=R, start_column=COL_LBL,
                       end_row=R, end_column=COL_END)
        R += 1

        # Header tahun
        c = ws.cell(row=R, column=COL_LBL, value="Cycle")
        sh(c)
        for ci, yr in enumerate(YEARS_VALUE, start=COL_START):
            sh(ws.cell(row=R, column=ci, value=yr))
        R += 1

        DATA_START = R
        # Data C01-C12
        for m_idx, cycle in enumerate(CYCLES):
            c = ws.cell(row=R, column=COL_LBL, value=cycle)
            sl(c, bg=C_LABEL)
            for ci, yr in enumerate(YEARS_VALUE, start=COL_START):
                val = float(pv[yr].get(cycle, 0)) if yr in pv.columns else 0.0
                cell = ws.cell(row=R, column=ci, value=val)
                sv(cell, fmt=fmt)
            R += 1

        DATA_END = R - 1  # = DATA_START + 11

        # Grand Total
        c = ws.cell(row=R, column=COL_LBL, value="Grand Total")
        sl(c, bold=True, bg=C_GRAND)
        c.fill = _fill(C_GRAND)
        for ci in range(COL_START, COL_END + 1):
            cl  = get_column_letter(ci)
            cel = ws.cell(row=R, column=ci,
                          value=f"=SUM({cl}{DATA_START}:{cl}{DATA_END})")
            sc(cel, C_GRAND, bold=True, fmt=fmt)
        GT_ROW = R; R += 1

        # Average
        c = ws.cell(row=R, column=COL_LBL, value="Average")
        sl(c, bg=C_AVG); c.fill = _fill(C_AVG)
        for ci, yr in enumerate(YEARS_VALUE, start=COL_START):
            cl  = get_column_letter(ci)
            if yr == 2026:
                val = f'=IFERROR(AVERAGEIF({cl}{DATA_START}:{cl}{DATA_END},">0"),0)'
            else:
                val = avg_val.get(yr, 0.0) or 0.0
            cel = ws.cell(row=R, column=ci, value=val)
            sc(cel, C_AVG, fmt=fmt)
        AVG_ROW = R; R += 1

        # % Growth (dari Average)
        c = ws.cell(row=R, column=COL_LBL, value="% Growth")
        sl(c, bg=C_GROWTH); c.fill = _fill(C_GROWTH)
        for ci in range(COL_START, COL_END + 1):
            cl   = get_column_letter(ci)
            prev = get_column_letter(ci - 1)
            val  = 0 if ci == COL_START else \
                   f"=IFERROR(({cl}{AVG_ROW}-{prev}{AVG_ROW})/{prev}{AVG_ROW},0)"
            cel  = ws.cell(row=R, column=ci, value=val)
            sc(cel, C_GROWTH, fmt=FMT_PCT)
        R += 1

        # YTD
        ytd_lbl = f"YTD (s/d C{str(last_cycle_n).zfill(2)})"
        c = ws.cell(row=R, column=COL_LBL, value=ytd_lbl)
        sl(c, bg=C_YTD); c.fill = _fill(C_YTD)
        for ci in range(COL_START, COL_END + 1):
            cl  = get_column_letter(ci)
            cel = ws.cell(row=R, column=ci,
                          value=f"=SUM({cl}{DATA_START}:{cl}{DATA_START+last_cycle_n-1})")
            sc(cel, C_YTD, fmt=fmt)
        YTD_ROW = R; R += 1

        # % Growth YTD
        c = ws.cell(row=R, column=COL_LBL, value="% Growth YTD")
        sl(c, bg=C_GROWTH); c.fill = _fill(C_GROWTH)
        for ci in range(COL_START, COL_END + 1):
            cl   = get_column_letter(ci)
            prev = get_column_letter(ci - 1)
            val  = 0 if ci == COL_START else \
                   f"=IFERROR(({cl}{YTD_ROW}-{prev}{YTD_ROW})/{prev}{YTD_ROW},0)"
            cel  = ws.cell(row=R, column=ci, value=val)
            sc(cel, C_GROWTH, fmt=FMT_PCT)
        R += 1

        return R  # row berikutnya (baris kosong separator)

    current_row = 8  # mulai setelah info rows + 1 baris kosong

    # ── BLOCK 1: VALUE ─────────────────────────────────────────────────────────
    df_s = df_sellin[df_sellin["SDO Name"] == sdo_up].copy()
    pv_val  = make_pivot(df_s, "Total (with VAT)")
    avg_val = calc_avg(pv_val, last_cycle_n)
    current_row = write_block(current_row, "VALUE (Total with VAT)", pv_val, avg_val,
                              FMT_CURRENCY, last_cycle_n)

    current_row += 1  # separator

    # ── BLOCK 2: BUYING ACCOUNT ────────────────────────────────────────────────
    df_ba   = df_s.groupby(["Cycle", "Year"])["Customer Name"].nunique().reset_index()
    df_ba   = df_ba.rename(columns={"Customer Name": "ba"})
    pv_ba   = make_pivot(df_ba, "ba")
    avg_ba  = calc_avg(pv_ba, last_cycle_n)
    current_row = write_block(current_row, "BUYING ACCOUNT (Jumlah Customer)", pv_ba, avg_ba,
                              FMT_INT, last_cycle_n, is_int=True)

    current_row += 1  # separator

    # ── BLOCK 3: NOO ───────────────────────────────────────────────────────────
    df_n    = df_noo[df_noo["SDO Name"] == sdo_up].copy()
    pv_noo  = make_pivot(df_n, "noo")
    avg_noo = calc_avg(pv_noo, last_cycle_n)
    current_row = write_block(current_row, "NOO (New Outlet Opening)", pv_noo, avg_noo,
                              FMT_INT, last_cycle_n, is_int=True)

    current_row += 1  # separator

    # ── BLOCK 4: VISIT ─────────────────────────────────────────────────────────
    df_v    = df_visit[df_visit["SDO Name"] == sdo_up].copy()
    pv_vis  = make_pivot(df_v, "visit")
    avg_vis = calc_avg(pv_vis, last_cycle_n)
    current_row = write_block(current_row, "VISIT (Jumlah Kunjungan)", pv_vis, avg_vis,
                              FMT_INT, last_cycle_n, is_int=True)

    # ── Column widths & freeze ─────────────────────────────────────────────────
    for col, w in {1: 3, 2: 22, 3: 16, 4: 16, 5: 16, 6: 16}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = f"{get_column_letter(COL_START)}{10}"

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

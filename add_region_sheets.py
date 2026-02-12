"""
Add per-region sheets to RawDataChicWithAnalysis.xlsx.
Each sheet contains only that region's restaurants with recalculated Important Metrics.
"""
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side, numbers
from openpyxl.worksheet.views import SheetView
from openpyxl.worksheet.formula import ArrayFormula
from copy import copy
from collections import defaultdict

# File paths
SOURCE_FILE = "/Users/nabiljosephzeitoun/Library/CloudStorage/GoogleDrive-nabil.zeitoun10@gmail.com/.shortcut-targets-by-id/1MSmKmtkPa7S5jBtUHCSxPmyl6mJYa40u/Tioopo_Milena/3. Live Deals/Project Chic/Individual Chic Restaurants/RawDataChicWithAnalysis.xlsx"
OUTPUT_FILE = "/Users/nabiljosephzeitoun/Library/CloudStorage/GoogleDrive-nabil.zeitoun10@gmail.com/.shortcut-targets-by-id/1MSmKmtkPa7S5jBtUHCSxPmyl6mJYa40u/Tioopo_Milena/3. Live Deals/Project Chic/Individual Chic Restaurants/RawDataChicWithAnalysis_with_regions.xlsx"

# Layout constants
HEADER_ROWS_END = 8       # rows 1-8 are header structure
DATA_START_ROW = 9
DATA_END_ROW = 102
NOTE_ROW = 105
TOTAL_COLS = 43
REGION_COL = 3            # column C
OWNERSHIP_COL = 6         # column F
FY25_COL = 15             # column O (combined FY25A)

# Ownership-split formula columns
FOUNDER_FORMULA_COLS = range(17, 22)   # Q-U (FY21A-FY25A for Founders)
FRANCHISED_FORMULA_COLS = range(23, 28) # W-AA (FY21A-FY25A for Franchised)

# Revenue source columns (combined) that formulas reference
REVENUE_START_COL = 11  # K (FY21A)

# Important metrics columns
FOUNDER_METRICS_COLS = range(29, 36)    # AC-AI
FRANCHISED_METRICS_COLS = range(37, 44) # AK-AQ

# Revenue columns (combined)
REVENUE_COLS = [11, 12, 13, 14, 15]  # K-O: FY21A-FY25A
YEAR_LABELS = ['FY21A', 'FY22A', 'FY23A', 'FY24A', 'FY25A']

# New analysis columns (after col 43 + separator)
YOY_SEP_COL = 44        # AR: separator
YOY_START_COL = 45       # AS: YoY FY22/21
# 45=FY22/21, 46=FY23/22, 47=FY24/23, 48=FY25/24
CAGR_SEP_COL = 49        # AW: separator
CAGR_COL = 50            # AX: CAGR
IDX_SEP_COL = 51         # AY: separator
IDX_START_COL = 52       # AZ: Indexed FY21
# 52=FY21, 53=FY22, 54=FY23, 55=FY24, 56=FY25
TOTAL_COLS_NEW = 56

# Separator column width
SEP_WIDTH = 2.0
# Analysis column width
ANALYSIS_COL_WIDTH = 11.0


# Shared styles for new analysis columns (match existing section header style)
SECTION_HEADER_FONT = Font(name='Arial', size=9, bold=True, color='FFFFFF')
SECTION_HEADER_FILL = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
COL_HEADER_FONT = Font(name='Arial', size=9, bold=True)
DATA_FONT = Font(name='Arial', size=9)
PCT_FORMAT = '0.0%'
IDX_FORMAT = '0.0'
REVENUE_FORMAT = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"?_);@_)'


def copy_cell(source_cell, target_cell, value_override=None):
    """Copy a cell's value and all formatting to a target cell."""
    if value_override is not None:
        target_cell.value = value_override
    else:
        target_cell.value = source_cell.value

    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.fill = copy(source_cell.fill)
        target_cell.border = copy(source_cell.border)
        target_cell.alignment = copy(source_cell.alignment)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)


# Revenue column letters (K-O)
REV_LETTERS = [get_column_letter(c) for c in REVENUE_COLS]  # ['K','L','M','N','O']


def _base_expr(row):
    """
    Return a nested-IF Excel expression that finds the first non-zero
    revenue value across FY21-FY25 for a given row.
    e.g. IF(K9>0,K9,IF(L9>0,L9,IF(M9>0,M9,IF(N9>0,N9,IF(O9>0,O9,0)))))
    """
    # Build from the innermost outward
    expr = "0"
    for letter in reversed(REV_LETTERS):
        expr = "IF({L}{r}>0,{L}{r},{inner})".format(L=letter, r=row, inner=expr)
    return expr


def _lfl_cagr_formula(ldr):
    """
    Build the nested IF+SUMPRODUCT formula for LFL CAGR placed in col O.
    Checks base years K, L, M, N in order; computes (end/base)^(1/years)-1.
    ldr = last_data_row
    """
    # years from base: K=4, L=3, M=2, N=1
    parts = []
    for i, letter in enumerate(REV_LETTERS[:-1]):  # K, L, M, N
        years = 4 - i
        parts.append(
            "IF(SUMPRODUCT(({L}9:{L}{d}>0)*1)>0,"
            "IF(SUMPRODUCT(({L}9:{L}{d}>0)*(O9:O{d}>0)*{L}9:{L}{d})=0,\"\","
            "(SUMPRODUCT(({L}9:{L}{d}>0)*(O9:O{d}>0)*O9:O{d})"
            "/SUMPRODUCT(({L}9:{L}{d}>0)*(O9:O{d}>0)*{L}9:{L}{d}))^(1/{y})-1)".format(
                L=letter, d=ldr, y=years
            )
        )
    # Build nested: wrap each part with the next as its else-branch
    formula = '""'
    for part in reversed(parts):
        formula = part + "," + formula + ")"
    return "=" + formula


def _lfl_indexed_formula(year_col_letter, ldr):
    """
    Build the nested IF+SUMPRODUCT formula for LFL Indexed for a given year column.
    Checks base years K, L, M, N in order.
    year_col_letter = the column letter for the year being indexed (K, L, M, N, or O)
    ldr = last_data_row
    """
    parts = []
    for base_letter in REV_LETTERS[:-1]:  # K, L, M, N
        yc = year_col_letter
        parts.append(
            "IF(SUMPRODUCT(({B}9:{B}{d}>0)*1)>0,"
            "IF(SUMPRODUCT(({B}9:{B}{d}>0)*(O9:O{d}>0)*{B}9:{B}{d})=0,\"\","
            "IF(SUMPRODUCT(({B}9:{B}{d}>0)*(O9:O{d}>0)*({Y}9:{Y}{d}>0)*{Y}9:{Y}{d})=0,\"\","
            "SUMPRODUCT(({B}9:{B}{d}>0)*(O9:O{d}>0)*({Y}9:{Y}{d}>0)*{Y}9:{Y}{d})"
            "/SUMPRODUCT(({B}9:{B}{d}>0)*(O9:O{d}>0)*{B}9:{B}{d})*100))".format(
                B=base_letter, Y=yc, d=ldr
            )
        )
    formula = '""'
    for part in reversed(parts):
        formula = part + "," + formula + ")"
    return "=" + formula


def _write_metrics_formulas(ws, last_data_row, data_col_letter,
                            metrics_start_col):
    """
    Write the 7 Important Metrics formulas for one ownership group.

    data_col_letter: the FY25 ownership column letter (U for Founders, AA for Franchised)
    metrics_start_col: first column number of the 7-metric group (29 for Founders, 37 for Franchised)
    """
    ldr = last_data_row
    dc = data_col_letter

    # Column letters for the 7 metrics cells
    m_letters = [get_column_letter(metrics_start_col + i) for i in range(7)]
    # m_letters[0]=Mean, [1]=Median, [2]=StdDev, [3]=Upper, [4]=Lower, [5]=MeanExcl, [6]=MedianExcl

    # Mean
    ws.cell(row=8, column=metrics_start_col).value = (
        '=IFERROR(AVERAGE({dc}9:{dc}{d}),"")'.format(dc=dc, d=ldr)
    )
    # Median
    ws.cell(row=8, column=metrics_start_col + 1).value = (
        '=IFERROR(MEDIAN({dc}9:{dc}{d}),"")'.format(dc=dc, d=ldr)
    )
    # Std Dev (0 if only 1 value)
    ws.cell(row=8, column=metrics_start_col + 2).value = (
        '=IFERROR(STDEV({dc}9:{dc}{d}),0)'.format(dc=dc, d=ldr)
    )
    # Upper Bound = Mean + 2*StdDev
    ws.cell(row=8, column=metrics_start_col + 3).value = (
        '={mean}8+2*{std}8'.format(mean=m_letters[0], std=m_letters[2])
    )
    # Lower Bound = Mean - 2*StdDev
    ws.cell(row=8, column=metrics_start_col + 4).value = (
        '={mean}8-2*{std}8'.format(mean=m_letters[0], std=m_letters[2])
    )
    # Mean excl. outliers (AVERAGEIFS with strict inequality)
    ws.cell(row=8, column=metrics_start_col + 5).value = (
        '=IFERROR(AVERAGEIFS({dc}9:{dc}{d},{dc}9:{dc}{d},">"&{lo}8,{dc}9:{dc}{d},"<"&{up}8),"")'.format(
            dc=dc, d=ldr, lo=m_letters[4], up=m_letters[3]
        )
    )
    # Median excl. outliers — needs array formula
    median_formula = (
        'IFERROR(MEDIAN(IF(({dc}9:{dc}{d}>{lo}8)*({dc}9:{dc}{d}<{up}8),{dc}9:{dc}{d})),"")'
    ).format(dc=dc, d=ldr, lo=m_letters[4], up=m_letters[3])
    cell_ref = "{col}8".format(col=m_letters[6])
    ws.cell(row=8, column=metrics_start_col + 6).value = ArrayFormula(
        ref=cell_ref,
        text="=" + median_formula,
    )


def main():
    print("Loading workbook (formulas + formatting)...")
    wb = openpyxl.load_workbook(SOURCE_FILE)
    ws_source = wb["Restaurants list"]

    # Group data rows by region (col C is plain text, no data_only needed)
    region_rows = defaultdict(list)
    for row_idx in range(DATA_START_ROW, DATA_END_ROW + 1):
        region = ws_source.cell(row=row_idx, column=REGION_COL).value
        if region:
            region_norm = region.strip()
            # Normalize "normandie" typo to "Normandie"
            if region_norm.lower() == "normandie":
                region_norm = "Normandie"
            region_rows[region_norm].append(row_idx)

    print(f"Found {len(region_rows)} unique regions:")
    for r, rows in sorted(region_rows.items(), key=lambda x: -len(x[1])):
        print(f"  {r}: {len(rows)} restaurants")

    # Create a sheet for each region, ordered by number of restaurants (descending)
    for region_name in sorted(region_rows.keys(), key=lambda r: -len(region_rows[r])):
        source_rows = region_rows[region_name]
        sheet_name = region_name[:31]  # Excel 31-char limit
        print(f"\nCreating sheet: '{sheet_name}' ({len(source_rows)} restaurants)")

        new_ws = wb.create_sheet(title=sheet_name)

        # --- Remove gridlines ---
        new_ws.views.sheetView[0].showGridLines = False

        # --- Copy header rows 1-8 ---
        for row_idx in range(1, HEADER_ROWS_END + 1):
            for col_idx in range(1, TOTAL_COLS + 1):
                source_cell = ws_source.cell(row=row_idx, column=col_idx)
                target_cell = new_ws.cell(row=row_idx, column=col_idx)
                copy_cell(source_cell, target_cell)

        # Update title
        new_ws.cell(row=1, column=2).value = (
            f"Project Chic - {region_name} restaurants as of End of December 2025"
        )

        # --- Copy all column widths from original sheet ---
        new_ws.sheet_format = copy(ws_source.sheet_format)
        for col_letter, dim in ws_source.column_dimensions.items():
            new_ws.column_dimensions[col_letter] = copy(dim)

        # --- Copy row heights for header rows ---
        for row_idx in range(1, HEADER_ROWS_END + 1):
            if row_idx in ws_source.row_dimensions:
                src_dim = ws_source.row_dimensions[row_idx]
                if src_dim.height:
                    new_ws.row_dimensions[row_idx].height = src_dim.height

        # --- Copy filtered data rows ---
        target_row = DATA_START_ROW
        for source_row in source_rows:
            for col_idx in range(1, TOTAL_COLS + 1):
                source_cell = ws_source.cell(row=source_row, column=col_idx)
                target_cell = new_ws.cell(row=target_row, column=col_idx)

                # Regenerate ownership-split formulas with correct row references
                if col_idx in FOUNDER_FORMULA_COLS:
                    # Maps col 17->11, 18->12, 19->13, 20->14, 21->15
                    rev_col_letter = get_column_letter(col_idx - 6)
                    target_cell.value = f'=IF($F{target_row}="Founders",{rev_col_letter}{target_row},"")'
                elif col_idx in FRANCHISED_FORMULA_COLS:
                    # Maps col 23->11, 24->12, 25->13, 26->14, 27->15
                    rev_col_letter = get_column_letter(col_idx - 12)
                    target_cell.value = f'=IF($F{target_row}="Franchised",{rev_col_letter}{target_row},"")'
                else:
                    # Copy value (literal data for general info + revenue cols, None for separators)
                    target_cell.value = source_cell.value

                # Copy formatting
                if source_cell.has_style:
                    target_cell.font = copy(source_cell.font)
                    target_cell.fill = copy(source_cell.fill)
                    target_cell.border = copy(source_cell.border)
                    target_cell.alignment = copy(source_cell.alignment)
                    target_cell.number_format = source_cell.number_format
                    target_cell.protection = copy(source_cell.protection)

            # Copy row height
            if source_row in ws_source.row_dimensions:
                src_dim = ws_source.row_dimensions[source_row]
                if src_dim.height:
                    new_ws.row_dimensions[target_row].height = src_dim.height

            target_row += 1

        last_data_row = target_row - 1

        # --- Write region-specific Important Metrics as dynamic formulas ---
        # Founders: FY25 ownership data in col U (21), metrics in cols AC-AI (29-35)
        _write_metrics_formulas(new_ws, last_data_row, 'U', 29)
        # Franchised: FY25 ownership data in col AA (27), metrics in cols AK-AQ (37-43)
        _write_metrics_formulas(new_ws, last_data_row, 'AA', 37)

        print(f"  Wrote dynamic metric formulas (Founders U9:U{last_data_row}, "
              f"Franchised AA9:AA{last_data_row})")

        # =====================================================
        # YEAR-ON-YEAR ANALYSIS COLUMNS (per restaurant)
        # =====================================================

        # --- Set widths for new columns ---
        for sep_col in [YOY_SEP_COL, CAGR_SEP_COL, IDX_SEP_COL]:
            new_ws.column_dimensions[get_column_letter(sep_col)].width = SEP_WIDTH
        for c in range(YOY_START_COL, YOY_START_COL + 4):
            new_ws.column_dimensions[get_column_letter(c)].width = ANALYSIS_COL_WIDTH
        new_ws.column_dimensions[get_column_letter(CAGR_COL)].width = ANALYSIS_COL_WIDTH
        for c in range(IDX_START_COL, IDX_START_COL + 5):
            new_ws.column_dimensions[get_column_letter(c)].width = ANALYSIS_COL_WIDTH

        # --- Section headers (row 4) — span fill across all columns in group ---
        src_section_cell = ws_source.cell(row=4, column=11)
        src_header_cell = ws_source.cell(row=8, column=11)  # for bottom border

        # YoY section header (cols 45-48)
        for c in range(YOY_START_COL, YOY_START_COL + 4):
            cell = new_ws.cell(row=4, column=c)
            cell.font = copy(src_section_cell.font)
            cell.fill = copy(src_section_cell.fill)
            cell.alignment = copy(src_section_cell.alignment)
        new_ws.cell(row=4, column=YOY_START_COL).value = 'YoY Revenue Growth %'

        # CAGR section header (col 50)
        cell = new_ws.cell(row=4, column=CAGR_COL)
        cell.value = 'CAGR'
        cell.font = copy(src_section_cell.font)
        cell.fill = copy(src_section_cell.fill)
        cell.alignment = copy(src_section_cell.alignment)

        # Indexed section header (cols 52-56)
        for c in range(IDX_START_COL, IDX_START_COL + 5):
            cell = new_ws.cell(row=4, column=c)
            cell.font = copy(src_section_cell.font)
            cell.fill = copy(src_section_cell.fill)
            cell.alignment = copy(src_section_cell.alignment)
        new_ws.cell(row=4, column=IDX_START_COL).value = 'Indexed Revenue (Base = 100)'

        # --- Column headers (row 8) — with bottom border matching original ---
        yoy_labels = ['FY22/21', 'FY23/22', 'FY24/23', 'FY25/24']
        for i, label in enumerate(yoy_labels):
            cell = new_ws.cell(row=8, column=YOY_START_COL + i)
            cell.value = label
            cell.font = COL_HEADER_FONT
            cell.alignment = Alignment(wrap_text=True)
            cell.border = copy(src_header_cell.border)

        cell = new_ws.cell(row=8, column=CAGR_COL)
        cell.value = 'CAGR'
        cell.font = COL_HEADER_FONT
        cell.alignment = Alignment(wrap_text=True)
        cell.border = copy(src_header_cell.border)

        for i, label in enumerate(YEAR_LABELS):
            cell = new_ws.cell(row=8, column=IDX_START_COL + i)
            cell.value = label
            cell.font = COL_HEADER_FONT
            cell.alignment = Alignment(wrap_text=True)
            cell.border = copy(src_header_cell.border)

        # --- Per-restaurant analysis data (dynamic formulas) ---
        for row_idx in range(DATA_START_ROW, last_data_row + 1):

            # YoY Growth formulas: =IF(AND(prior>0,curr>0),(curr-prior)/prior,"")
            for i in range(4):
                cell = new_ws.cell(row=row_idx, column=YOY_START_COL + i)
                cell.font = DATA_FONT
                cell.number_format = PCT_FORMAT
                cell.alignment = Alignment(shrink_to_fit=True)
                p = REV_LETTERS[i]      # prior year col letter
                c = REV_LETTERS[i + 1]  # current year col letter
                cell.value = (
                    '=IF(AND({p}{r}>0,{c}{r}>0),({c}{r}-{p}{r})/{p}{r},"")'
                    .format(p=p, c=c, r=row_idx)
                )

            # CAGR formula: nested IF finding first non-zero base year
            cagr_cell = new_ws.cell(row=row_idx, column=CAGR_COL)
            cagr_cell.font = DATA_FONT
            cagr_cell.number_format = PCT_FORMAT
            cagr_cell.alignment = Alignment(shrink_to_fit=True)
            r = row_idx
            cagr_cell.value = (
                '=IF(OR(COUNTIF(K{r}:O{r},">0")<2,O{r}<=0),"",'
                'IF(K{r}>0,(O{r}/K{r})^(1/4)-1,'
                'IF(L{r}>0,(O{r}/L{r})^(1/3)-1,'
                'IF(M{r}>0,(O{r}/M{r})^(1/2)-1,'
                'IF(N{r}>0,(O{r}/N{r})^(1/1)-1,"")))))'
            ).format(r=r)

            # Indexed formulas: year_value / base_value * 100
            base = _base_expr(row_idx)
            for i in range(5):
                cell = new_ws.cell(row=row_idx, column=IDX_START_COL + i)
                cell.font = DATA_FONT
                cell.number_format = IDX_FORMAT
                cell.alignment = Alignment(shrink_to_fit=True)
                yr = REV_LETTERS[i]
                cell.value = (
                    '=IF(OR({yr}{r}<=0,{base}=0),"",'
                    '{yr}{r}/{base}*100)'
                ).format(yr=yr, r=row_idx, base=base)

        # =====================================================
        # AGGREGATE REGIONAL SUMMARY (dynamic formulas)
        # =====================================================
        summary_start = last_data_row + 3
        ldr = last_data_row

        # Separator border above summary (thin line across revenue cols)
        sep_border = Border(top=Side(style='medium', color='4472C4'))
        for c in range(2, TOTAL_COLS_NEW + 1):
            new_ws.cell(row=summary_start, column=c).border = sep_border

        # --- "Regional Summary" label ---
        src_title_cell = ws_source.cell(row=1, column=2)
        label_cell = new_ws.cell(row=summary_start, column=2)
        label_cell.value = f'{region_name} - Aggregate Summary'
        label_cell.font = copy(src_title_cell.font)
        label_cell.border = sep_border

        # Consistent row label font (matches row 8 column headers)
        row_label_font = copy(ws_source.cell(row=8, column=2).font)

        # --- Row: Total Revenue (SUM formulas) ---
        rev_row = summary_start + 2
        new_ws.cell(row=rev_row, column=2).value = 'Total Revenue (€k)'
        new_ws.cell(row=rev_row, column=2).font = row_label_font

        for i, c in enumerate(REVENUE_COLS):
            cell = new_ws.cell(row=rev_row, column=c)
            cl = REV_LETTERS[i]
            cell.value = '=IF(SUM({cl}9:{cl}{d})>0,SUM({cl}9:{cl}{d}),"")'.format(
                cl=cl, d=ldr
            )
            cell.font = DATA_FONT
            cell.number_format = REVENUE_FORMAT
            cell.alignment = Alignment(shrink_to_fit=True)

        # --- Row: LFL YoY Growth (SUMPRODUCT formulas) ---
        yoy_row = rev_row + 1
        new_ws.cell(row=yoy_row, column=2).value = 'LFL YoY Growth %'
        new_ws.cell(row=yoy_row, column=2).font = row_label_font

        for i in range(4):
            cell = new_ws.cell(row=yoy_row, column=REVENUE_COLS[i + 1])
            cell.font = DATA_FONT
            cell.number_format = PCT_FORMAT
            cell.alignment = Alignment(shrink_to_fit=True)
            p = REV_LETTERS[i]      # prior year
            c = REV_LETTERS[i + 1]  # current year
            cell.value = (
                '=IF(SUMPRODUCT(({p}9:{p}{d}>0)*({c}9:{c}{d}>0)*{p}9:{p}{d})=0,"",'
                '(SUMPRODUCT(({p}9:{p}{d}>0)*({c}9:{c}{d}>0)*{c}9:{c}{d})'
                '-SUMPRODUCT(({p}9:{p}{d}>0)*({c}9:{c}{d}>0)*{p}9:{p}{d}))'
                '/SUMPRODUCT(({p}9:{p}{d}>0)*({c}9:{c}{d}>0)*{p}9:{p}{d}))'
            ).format(p=p, c=c, d=ldr)

        # --- Row: LFL CAGR (nested IF+SUMPRODUCT formula) ---
        cagr_row = yoy_row + 1
        new_ws.cell(row=cagr_row, column=2).value = 'LFL CAGR'
        new_ws.cell(row=cagr_row, column=2).font = row_label_font

        cagr_cell = new_ws.cell(row=cagr_row, column=15)  # col O (FY25)
        cagr_cell.value = _lfl_cagr_formula(ldr)
        cagr_cell.font = DATA_FONT
        cagr_cell.number_format = PCT_FORMAT
        cagr_cell.alignment = Alignment(shrink_to_fit=True)

        # --- Row: LFL Indexed (nested IF+SUMPRODUCT formulas) ---
        idx_row = cagr_row + 1
        new_ws.cell(row=idx_row, column=2).value = 'LFL Indexed (Base = 100)'
        new_ws.cell(row=idx_row, column=2).font = row_label_font

        for i, c in enumerate(REVENUE_COLS):
            cell = new_ws.cell(row=idx_row, column=c)
            cell.font = DATA_FONT
            cell.number_format = IDX_FORMAT
            cell.alignment = Alignment(shrink_to_fit=True)
            cell.value = _lfl_indexed_formula(REV_LETTERS[i], ldr)

        # --- Add note row ---
        note_row = idx_row + 3
        note_cell = new_ws.cell(row=note_row, column=2)
        note_cell.value = (
            f"Note: The list only includes {region_name} restaurants "
            f"that are open as of End of December 2025"
        )
        source_note = ws_source.cell(row=NOTE_ROW, column=2)
        if source_note.has_style:
            note_cell.font = copy(source_note.font)

        # --- Apply shrink-to-fit on DATA rows only (not headers) so numbers fit ---
        for row in new_ws.iter_rows(min_row=DATA_START_ROW, max_row=last_data_row, min_col=1, max_col=TOTAL_COLS):
            for cell in row:
                if cell.alignment:
                    cell.alignment = Alignment(
                        horizontal=cell.alignment.horizontal,
                        vertical=cell.alignment.vertical,
                        text_rotation=cell.alignment.text_rotation,
                        wrap_text=cell.alignment.wrap_text,
                        shrink_to_fit=True,
                        indent=cell.alignment.indent,
                    )

    # Ensure gridlines are off on ALL sheets (including original)
    for ws_name in wb.sheetnames:
        wb[ws_name].views.sheetView[0].showGridLines = False

    # Save
    print(f"\nSaving to {OUTPUT_FILE}...")
    wb.save(OUTPUT_FILE)
    print("Done!")

    wb.close()


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Build a multi-standard chemical in/out tracking workbook (.xlsx) for
ZDHC (CIL / MRSL / Gateway InCheck), Higg FEM (Chemical Management) and
GRS 4.0 (with OEKO-TEX overlap).

The sandbox has no openpyxl/xlsxwriter and no network to install them, so this
script writes the OOXML (SpreadsheetML) package directly with the standard
library (zipfile + hand-built XML). The output opens in Excel 2016+ and
LibreOffice Calc.

Design is the synthesis of the ZDHC / Higg FEM / GRS field research:
  00 Facility & Programme Info
  01 Master Chemical List (canonical CIL)
  02 Inbound / Receiving Log
  03 Outbound / Consumption Log
  04 Waste / Disposal Log
  05 Stock Balance (computed + mass balance)
  06 Supplier & Document Register (cert/SDS expiry tracking)
  07 RSL / MRSL Screening
  08 Storage, Handling & EHS
  09 Wastewater & Emissions
  10 Dashboard / KPIs
  11 Field <-> Standard Map (per-column M/O mapping)
  REF Dropdown / validation lists
"""

import datetime
import zipfile

# --------------------------------------------------------------------------
# Low level helpers
# --------------------------------------------------------------------------

def esc(text):
    if text is None:
        return ""
    return (
        str(text)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def col_letter(idx):
    """1-based column index -> letter(s). 1->A, 27->AA."""
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


# A "cell" is a dict: {style, text, formula, number}
def C(style=0, text=None, formula=None, number=None):
    return {"s": style, "t": text, "f": formula, "n": number}


def cell_xml(ref, c):
    s = c["s"]
    if c["f"] is not None:
        return f'<c r="{ref}" s="{s}"><f>{esc(c["f"])}</f></c>'
    if c["n"] is not None:
        return f'<c r="{ref}" s="{s}"><v>{c["n"]}</v></c>'
    if c["t"] is not None and c["t"] != "":
        return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{esc(c["t"])}</t></is></c>'
    return f'<c r="{ref}" s="{s}"/>'


# --------------------------------------------------------------------------
# Style indices (must match styles.xml below)
# --------------------------------------------------------------------------
S_DEFAULT = 0
S_TITLE = 1
S_HDR_M = 2      # mandatory header (red)
S_HDR_O = 3      # optional header (blue)
S_HDR_KEY = 4    # key / computed header (green)
S_DATA = 5       # data cell w/ border
S_INPUT = 6      # input cell (yellow)
S_DATE_IN = 7    # date input (yellow, date fmt)
S_DATE = 8       # date formula/data (date fmt)
S_PCT = 9        # percent (border)
S_NOTE = 10      # italic note
S_SUBTITLE = 11  # subtitle band
S_LABEL = 12     # bold label (gray fill)
S_HDR_N = 13     # neutral header (dark)
S_KPI_LBL = 14   # kpi label
S_KPI_VAL = 15   # kpi numeric value
S_KPI_PCT = 16   # kpi percent value


def styles_xml():
    num_fmts = (
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="0.0%"/>'
        '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd"/>'
        "</numFmts>"
    )
    fonts = (
        '<fonts count="6">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '<font><b/><sz val="14"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>'
        '<font><i/><sz val="10"/><color rgb="FF808080"/><name val="Calibri"/></font>'
        '<font><b/><sz val="12"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>'
        "</fonts>"
    )
    fills = (
        '<fills count="9">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF2E75B6"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFC00000"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF548235"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/></patternFill></fill>'
        "</fills>"
    )
    thin = '<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>'
    borders = (
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        f"{thin}"
        "</borders>"
    )
    cell_style_xfs = '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'

    ctr = '<alignment horizontal="center" vertical="center" wrapText="1"/>'
    top = '<alignment vertical="top" wrapText="1"/>'
    left = '<alignment horizontal="left" vertical="center" wrapText="1"/>'

    xfs = [
        # 0 default
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
        # 1 title
        f'<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
        # 2 mandatory header
        f'<xf numFmtId="0" fontId="2" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',
        # 3 optional header
        f'<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',
        # 4 key/computed header
        f'<xf numFmtId="0" fontId="2" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',
        # 5 data
        f'<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">{top}</xf>',
        # 6 input (yellow)
        f'<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">{top}</xf>',
        # 7 date input
        f'<xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1">{top}</xf>',
        # 8 date data/formula
        f'<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">{top}</xf>',
        # 9 percent
        f'<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
        # 10 note italic
        f'<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>',
        # 11 subtitle band
        f'<xf numFmtId="0" fontId="5" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
        # 12 bold label (gray)
        f'<xf numFmtId="0" fontId="1" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{left}</xf>',
        # 13 neutral header (dark)
        f'<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',
        # 14 kpi label
        f'<xf numFmtId="0" fontId="1" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{left}</xf>',
        # 15 kpi numeric value
        f'<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
        # 16 kpi percent value
        f'<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
    ]
    cell_xfs = f'<cellXfs count="{len(xfs)}">' + "".join(xfs) + "</cellXfs>"
    cell_styles = '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + num_fmts + fonts + fills + borders + cell_style_xfs + cell_xfs + cell_styles +
        "</styleSheet>"
    )


# --------------------------------------------------------------------------
# Worksheet model
# --------------------------------------------------------------------------
class Sheet:
    def __init__(self, name, tab_title):
        self.name = name          # internal sheet name (no spaces)
        self.tab_title = tab_title
        self.rows = {}            # row_idx(1-based) -> {col_idx: cell}
        self.cols = []           # list of (min,max,width)
        self.merges = []         # list of "A1:E1"
        self.validations = []    # list of (sqref, formula1)
        self.freeze = None       # (xSplit, ySplit)
        self.autofilter = None   # "A2:Z100"

    def set(self, r, c, cell):
        self.rows.setdefault(r, {})[c] = cell

    def to_xml(self):
        # sheetViews
        if self.freeze:
            xs, ys = self.freeze
            top_left = f"{col_letter(xs + 1)}{ys + 1}"
            pane = f'<pane xSplit="{xs}" ySplit="{ys}" topLeftCell="{top_left}" activePane="bottomRight" state="frozen"/>'
            views = f'<sheetViews><sheetView workbookViewId="0">{pane}<selection pane="bottomRight" activeCell="{top_left}" sqref="{top_left}"/></sheetView></sheetViews>'
        else:
            views = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'

        cols_xml = ""
        if self.cols:
            cols_xml = "<cols>" + "".join(
                f'<col min="{a}" max="{b}" width="{w}" customWidth="1"/>' for a, b, w in self.cols
            ) + "</cols>"

        body = []
        for r in sorted(self.rows):
            cells = self.rows[r]
            cells_xml = "".join(
                cell_xml(f"{col_letter(c)}{r}", cells[c]) for c in sorted(cells)
            )
            body.append(f'<row r="{r}">{cells_xml}</row>')
        sheet_data = "<sheetData>" + "".join(body) + "</sheetData>"

        af = f'<autoFilter ref="{self.autofilter}"/>' if self.autofilter else ""
        merges = ""
        if self.merges:
            merges = f'<mergeCells count="{len(self.merges)}">' + "".join(
                f'<mergeCell ref="{m}"/>' for m in self.merges
            ) + "</mergeCells>"
        dvs = ""
        if self.validations:
            dvs = f'<dataValidations count="{len(self.validations)}">' + "".join(
                f'<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="{sq}"><formula1>{esc(f1)}</formula1></dataValidation>'
                for sq, f1 in self.validations
            ) + "</dataValidations>"

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + views + cols_xml + sheet_data + af + merges + dvs +
            '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
            "</worksheet>"
        )


# --------------------------------------------------------------------------
# Builders for common patterns
# --------------------------------------------------------------------------

def add_title(sheet, title, subtitle, ncols):
    last = col_letter(ncols)
    sheet.set(1, 1, C(S_TITLE, title))
    sheet.merges.append(f"A1:{last}1")
    sheet.set(2, 1, C(S_SUBTITLE, subtitle))
    sheet.merges.append(f"A2:{last}2")


def add_headers(sheet, headers, row=3):
    """headers: list of (text, style)."""
    for i, (text, style) in enumerate(headers, start=1):
        sheet.set(row, i, C(style, text))


# REF ranges (filled later). Maps logical name -> "REF!$X$2:$X$NN"
REF = {}


# --------------------------------------------------------------------------
# Build the workbook
# --------------------------------------------------------------------------

def build():
    sheets = []

    # ----- REF sheet ------------------------------------------------------
    ref = Sheet("REF", "REF")
    ref_lists = [
        ("Unit of Measure", ["kg", "L", "metric ton", "g", "mL", "pcs", "drum", "IBC"]),
        ("Conformance Level", ["Level 0", "Level 1", "Level 2", "Level 3", "Non-registered"]),
        ("Yes / No", ["Yes", "No", "N/A"]),
        ("ZDHC Chemical Category", [
            "Dyes - Reactive", "Dyes - Disperse", "Dyes - Acid", "Dyes - Vat",
            "Dyes - Direct", "Dyes - Sulphur", "Pigments", "Auxiliaries",
            "Finishing Agents", "Softeners", "Cleaning Agents", "Solvents",
            "Pretreatment", "Coating/Adhesive", "Spin Finish", "Other"]),
        ("Certifier / Body", [
            "bluesign", "ECO PASSPORT (OEKO-TEX)", "GOTS", "GreenScreen Certified",
            "SGS", "Intertek", "Bureau Veritas", "TUV Rheinland", "TUV SUD",
            "Control Union", "Other", "None"]),
        ("MRSL Version", ["ZDHC MRSL v3.1", "ZDHC MRSL v2.0", "ZDHC MRSL v1.1"]),
        ("Screening Result", ["Pass", "Fail", "Pending", "Not Applicable"]),
        ("Outbound Txn Type", ["Production use", "Return to store", "Sample", "Trial", "Transfer"]),
        ("Disposal Reason", ["Expired", "Off-spec", "Spillage", "Phase-out", "Damaged", "Surplus"]),
        ("Disposal Method", [
            "Licensed incinerator", "Licensed landfill", "Recycling",
            "Treatment plant", "Return to supplier", "Other"]),
        ("Process Step", [
            "Scouring", "Bleaching", "Mercerizing", "Dyeing", "Printing",
            "Finishing", "Washing", "Coating", "Lamination", "Spin finish",
            "Pretreatment", "Maintenance/Cleaning", "Lab", "Other"]),
        ("Wastewater Status", ["Foundational", "Progressive", "Aspirational", "Fail"]),
        ("Conformance Status", ["Registered-conformant", "Level 0", "Non-registered"]),
        ("Document Type", [
            "SDS", "MRSL Certificate", "ECO PASSPORT", "STANDARD 100", "STeP",
            "bluesign", "Supplier DoC", "Test Report (ISO 17025)", "COA",
            "Wastewater Report", "Waste Manifest"]),
    ]
    ref.set(1, 1, C(S_TITLE, "Reference / Dropdown Lists (do not delete)"))
    ref.merges.append(f"A1:{col_letter(len(ref_lists))}1")
    for ci, (header, values) in enumerate(ref_lists, start=1):
        ref.set(2, ci, C(S_HDR_N, header))
        for ri, v in enumerate(values, start=3):
            ref.set(ri, ci, C(S_DATA, v))
        col = col_letter(ci)
        # range covers from row3 to row3+max-1 (use generous bound)
        last = 2 + len(values)
        REF[header] = f"REF!${col}$3:${col}${last}"
        ref.cols.append((ci, ci, 24))
    sheets.append(ref)

    # ----- 00 Facility & Programme Info ----------------------------------
    fac = Sheet("00_Facility_Info", "00 Facility Info")
    add_title(fac, "Chemical Management - Facility & Programme Information",
              "Complete once per reporting period. Feeds ZDHC CIL/InCheck, Higg FEM & GRS audit headers.", 3)
    fac.cols = [(1, 1, 42), (2, 2, 50), (3, 3, 40)]
    fac_fields = [
        ("Facility Name", S_INPUT),
        ("Facility Address / Location", S_INPUT),
        ("ZDHC Supplier ID / Facility ID (Gateway)", S_INPUT),
        ("Higg FEM Facility ID (Worldly)", S_INPUT),
        ("GRS Scope Certificate / License No.", S_INPUT),
        ("Standards in Scope", S_INPUT),
        ("Reporting Period Start", S_DATE_IN),
        ("Reporting Period End", S_DATE_IN),
        ("Chemical Management Policy Ref (signed, dated)", S_INPUT),
        ("Prepared By", S_INPUT),
        ("Date Prepared", S_DATE_IN),
        ("Approved By (Senior Management)", S_INPUT),
        ("Approval Date", S_DATE_IN),
    ]
    r = 4
    for label, vstyle in fac_fields:
        fac.set(r, 1, C(S_LABEL, label))
        fac.set(r, 2, C(vstyle, None))
        r += 1
    # legend
    r += 1
    fac.set(r, 1, C(S_SUBTITLE, "Legend - column header colours"))
    fac.merges.append(f"A{r}:C{r}")
    r += 1
    for txt, st in [
        ("Mandatory in >=1 standard (ZDHC / Higg / GRS)", S_HDR_M),
        ("Optional / recommended", S_HDR_O),
        ("Key or auto-calculated (do not overwrite formulas)", S_HDR_KEY),
    ]:
        fac.set(r, 1, C(st, "sample"))
        fac.set(r, 2, C(S_NOTE, txt))
        r += 1
    sheets.append(fac)

    # ----- 01 Master Chemical List ---------------------------------------
    # (header text, style, validation-list-name or None, input-style for data, formula-fn or None)
    M = S_HDR_M
    O = S_HDR_O
    K = S_HDR_KEY
    master_cols = [
        ("Material Code (KEY)", K, None, S_INPUT, None),
        ("Chemical Product / Trade Name", M, None, S_INPUT, None),
        ("Manufacturer / Formulator", M, None, S_INPUT, None),
        ("Supplier / Distributor", M, None, S_INPUT, None),
        ("Product Number / Article ID", O, None, S_INPUT, None),
        ("Country of Manufacture", O, None, S_INPUT, None),
        ("CAS Number(s)", M, None, S_INPUT, None),
        ("Chemical Category / Class", M, "ZDHC Chemical Category", S_INPUT, None),
        ("Function / Application / Process Step", M, "Process Step", S_INPUT, None),
        ("GHS Hazard Classification (H-codes)", M, None, S_INPUT, None),
        ("SDS Available", M, "Yes / No", S_INPUT, None),
        ("SDS Reference / Doc ID", M, None, S_INPUT, None),
        ("SDS Revision Date", M, None, S_DATE_IN, None),
        ("SDS Language(s) on file", M, None, S_INPUT, None),
        ("ZDHC MRSL Conformance Level", M, "Conformance Level", S_INPUT, None),
        ("MRSL Version Conformed To", M, "MRSL Version", S_INPUT, None),
        ("ZDHC Gateway Product ID", M, None, S_INPUT, None),
        ("Gateway Cert / Registration No.", O, None, S_INPUT, None),
        ("Conformance Status Flag", M, "Conformance Status", S_INPUT, None),
        ("Certification Body / Certifier", M, "Certifier / Body", S_INPUT, None),
        ("Certificate Issue Date", M, None, S_DATE_IN, None),
        ("Certificate Expiry Date", M, None, S_DATE_IN, None),
        ("GRS RSL Screening Result", M, "Screening Result", S_INPUT, None),
        ("Supplier DoC Ref & Date", M, None, S_INPUT, None),
        ("3rd-Party Test Report Ref", O, None, S_INPUT, None),
        ("OEKO-TEX ECO PASSPORT Ref", O, None, S_INPUT, None),
        ("STANDARD 100 / STeP Ref", O, None, S_INPUT, None),
        ("bluesign Ref", O, None, S_INPUT, None),
        ("Unified RSL Screening Result", M, "Screening Result", S_INPUT, None),
        ("Current On-hand Balance (auto)", K, None, S_DATA,
         lambda r: f"IFERROR(VLOOKUP($A{r},'05_Stock_Balance'!$A:$H,8,FALSE),\"\")"),
        ("Unit of Measure", M, "Unit of Measure", S_INPUT, None),
    ]
    MASTER_ROWS = 150
    M_R1, M_R2 = 4, 3 + MASTER_ROWS
    mas = Sheet("01_Master_Chemical_List", "01 Master Chemical List")
    add_title(mas, "Master Chemical List (Canonical CIL)",
              "One row per chemical product. Exported for ZDHC InCheck, Higg FEM CIL and GRS master inventory. Material Code is the primary key.",
              len(master_cols))
    add_headers(mas, [(t, s) for (t, s, _, _, _) in master_cols], row=3)
    for ci, (_, _, vlist, instyle, fn) in enumerate(master_cols, start=1):
        width = 22
        mas.cols.append((ci, ci, width))
        for r in range(M_R1, M_R2 + 1):
            if fn:
                mas.set(r, ci, C(S_DATA, formula=fn(r)))
            else:
                mas.set(r, ci, C(instyle, None))
        if vlist:
            col = col_letter(ci)
            mas.validations.append((f"{col}{M_R1}:{col}{M_R2}", REF[vlist]))
    mas.freeze = (1, 3)
    mas.autofilter = f"A3:{col_letter(len(master_cols))}{M_R2}"
    sheets.append(mas)

    # ----- generic log builder -------------------------------------------
    def build_log(name, tab, title, subtitle, cols, nrows):
        """cols: list of (header, header_style, vlist, data_style, formula_fn)."""
        sh = Sheet(name, tab)
        add_title(sh, title, subtitle, len(cols))
        add_headers(sh, [(t, s) for (t, s, _, _, _) in cols], row=3)
        r1, r2 = 4, 3 + nrows
        for ci, (_, _, vlist, instyle, fn) in enumerate(cols, start=1):
            sh.cols.append((ci, ci, 22))
            for r in range(r1, r2 + 1):
                if fn:
                    sh.set(r, ci, C(S_DATA, formula=fn(r)))
                else:
                    sh.set(r, ci, C(instyle, None))
            if vlist:
                col = col_letter(ci)
                sh.validations.append((f"{col}{r1}:{col}{r2}", REF[vlist]))
        sh.freeze = (0, 3)
        sh.autofilter = f"A3:{col_letter(len(cols))}{r2}"
        return sh, r1, r2

    def vlookup_name(codecol):
        return lambda r: f"IFERROR(VLOOKUP(${codecol}{r},'01_Master_Chemical_List'!$A:$B,2,FALSE),\"\")"

    # ----- 02 Inbound / Receiving ----------------------------------------
    IN_ROWS = 300
    inbound_cols = [
        ("Receipt Date", M, None, S_DATE_IN, None),
        ("PO Number", O, None, S_INPUT, None),
        ("Supplier Invoice No.", O, None, S_INPUT, None),
        ("Material Code (KEY)", K, None, S_INPUT, None),
        ("Chemical Product Name (auto)", K, None, S_DATA, vlookup_name("D")),
        ("Supplier Name", M, None, S_INPUT, None),
        ("Batch / Lot Number", M, None, S_INPUT, None),
        ("Quantity Received", M, None, S_INPUT, None),
        ("Unit", M, "Unit of Measure", S_INPUT, None),
        ("Manufacture Date", O, None, S_DATE_IN, None),
        ("Expiry / Shelf-life Date", M, None, S_DATE_IN, None),
        ("MRSL Cert Valid at Receipt", M, "Yes / No", S_INPUT, None),
        ("Cert Reference", O, None, S_INPUT, None),
        ("SDS Received & Current", M, "Yes / No", S_INPUT, None),
        ("Supplier DoC Received", M, "Yes / No", S_INPUT, None),
        ("COA / Test Report Received", O, "Yes / No", S_INPUT, None),
        ("Storage Location Assigned", M, None, S_INPUT, None),
        ("Received / Inspected By", M, None, S_INPUT, None),
        ("GRN Notes / Non-conformity", O, None, S_INPUT, None),
    ]
    inb, in_r1, in_r2 = build_log(
        "02_Inbound_Receiving", "02 Inbound", "Inbound / Receiving Log",
        "One row per delivery. Validates CIL completeness & MRSL/cert status at point of entry. Code col=D, Qty col=H.",
        inbound_cols, IN_ROWS)
    sheets.append(inb)

    # ----- 03 Outbound / Consumption -------------------------------------
    OUT_ROWS = 300
    outbound_cols = [
        ("Issue / Consumption Date", M, None, S_DATE_IN, None),
        ("Material Code (KEY)", K, None, S_INPUT, None),
        ("Chemical Product Name (auto)", K, None, S_DATA, vlookup_name("B")),
        ("Batch / Lot Number Issued", M, None, S_INPUT, None),
        ("Quantity Issued / Consumed", M, None, S_INPUT, None),
        ("Unit", M, "Unit of Measure", S_INPUT, None),
        ("Process / Machine / Line", M, "Process Step", S_INPUT, None),
        ("Work Order / Production Order No.", M, None, S_INPUT, None),
        ("GRS Production Lot + TC Link", M, None, S_INPUT, None),
        ("Issued To (Dept / Operator)", O, None, S_INPUT, None),
        ("Issued By", M, None, S_INPUT, None),
        ("Transaction Type", M, "Outbound Txn Type", S_INPUT, None),
    ]
    out, out_r1, out_r2 = build_log(
        "03_Outbound_Consumption", "03 Outbound", "Outbound / Consumption Log",
        "One row per issue to production. Includes GRS lot/Transaction-Certificate linkage. Code col=B, Qty col=E.",
        outbound_cols, OUT_ROWS)
    sheets.append(out)

    # ----- 04 Waste / Disposal -------------------------------------------
    WASTE_ROWS = 100
    waste_cols = [
        ("Disposal Date", M, None, S_DATE_IN, None),
        ("Material Code (KEY)", K, None, S_INPUT, None),
        ("Chemical Product Name (auto)", K, None, S_DATA, vlookup_name("B")),
        ("Batch / Lot Number", O, None, S_INPUT, None),
        ("Quantity Disposed", M, None, S_INPUT, None),
        ("Unit", M, "Unit of Measure", S_INPUT, None),
        ("Reason", M, "Disposal Reason", S_INPUT, None),
        ("Disposal Method & Destination", M, "Disposal Method", S_INPUT, None),
        ("Licensed Hauler Name", M, None, S_INPUT, None),
        ("Hazardous Waste Manifest No.", M, None, S_INPUT, None),
    ]
    wst, _, _ = build_log(
        "04_Waste_Disposal", "04 Waste", "Waste / Disposal Log",
        "One row per disposal event. Closes the input-output loop for mass balance. Code col=B, Qty col=E.",
        waste_cols, WASTE_ROWS)
    sheets.append(wst)

    # ----- 05 Stock Balance ----------------------------------------------
    STOCK_ROWS = 150
    st_r1, st_r2 = 4, 3 + STOCK_ROWS
    stock = Sheet("05_Stock_Balance", "05 Stock Balance")
    stock_headers = [
        ("Material Code (KEY)", K),
        ("Chemical Product Name (auto)", K),
        ("Unit (auto)", K),
        ("Opening Balance", O),
        ("Total Received (auto)", K),
        ("Total Consumed (auto)", K),
        ("Total Wasted (auto)", K),
        ("Computed On-hand (auto)", K),
        ("Physical Count", O),
        ("Variance % (auto)", K),
        ("Reorder Level", O),
        ("Below Reorder (auto)", K),
        ("Earliest Expiry On-hand (auto)", K),
        ("FEFO Alert (auto)", K),
    ]
    add_title(stock, "Stock Balance & Mass Balance",
              "Enter Material Code, Opening Balance, Physical Count & Reorder Level. Other columns auto-calculate from the logs.",
              len(stock_headers))
    add_headers(stock, stock_headers, row=3)
    inq = f"'02_Inbound_Receiving'!$H${in_r1}:$H${in_r2}"
    inc = f"'02_Inbound_Receiving'!$D${in_r1}:$D${in_r2}"
    inexp = f"'02_Inbound_Receiving'!$K${in_r1}:$K${in_r2}"
    ouq = f"'03_Outbound_Consumption'!$E${out_r1}:$E${out_r2}"
    ouc = f"'03_Outbound_Consumption'!$B${out_r1}:$B${out_r2}"
    wsq = f"'04_Waste_Disposal'!$E$4:$E${3 + WASTE_ROWS}"
    wsc = f"'04_Waste_Disposal'!$B$4:$B${3 + WASTE_ROWS}"
    for r in range(st_r1, st_r2 + 1):
        stock.set(r, 1, C(S_INPUT, None))  # code
        stock.set(r, 2, C(S_DATA, formula=f"IFERROR(VLOOKUP($A{r},'01_Master_Chemical_List'!$A:$B,2,FALSE),\"\")"))
        stock.set(r, 3, C(S_DATA, formula=f"IFERROR(VLOOKUP($A{r},'01_Master_Chemical_List'!$A:$AE,31,FALSE),\"\")"))
        stock.set(r, 4, C(S_INPUT, None))  # opening
        stock.set(r, 5, C(S_DATA, formula=f"SUMIFS({inq},{inc},$A{r})"))
        stock.set(r, 6, C(S_DATA, formula=f"SUMIFS({ouq},{ouc},$A{r})"))
        stock.set(r, 7, C(S_DATA, formula=f"SUMIFS({wsq},{wsc},$A{r})"))
        stock.set(r, 8, C(S_DATA, formula=f"D{r}+E{r}-F{r}-G{r}"))
        stock.set(r, 9, C(S_INPUT, None))  # physical
        stock.set(r, 10, C(S_PCT, formula=f"IF(H{r}=0,\"\",(H{r}-I{r})/H{r})"))
        stock.set(r, 11, C(S_INPUT, None))  # reorder
        stock.set(r, 12, C(S_DATA, formula=f"IF(AND($K{r}<>\"\",$H{r}<$K{r}),\"YES\",\"\")"))
        stock.set(r, 13, C(S_DATE, formula=f"IF(COUNTIF({inc},$A{r})=0,\"\",MINIFS({inexp},{inc},$A{r}))"))
        stock.set(r, 14, C(S_DATA, formula=f"IF($M{r}=\"\",\"\",IF($M{r}<=TODAY()+30,\"CHECK\",\"\"))"))
    for ci in range(1, len(stock_headers) + 1):
        stock.cols.append((ci, ci, 20))
    stock.freeze = (1, 3)
    stock.autofilter = f"A3:{col_letter(len(stock_headers))}{st_r2}"
    sheets.append(stock)

    # ----- 06 Supplier & Document Register -------------------------------
    DOC_ROWS = 150
    doc_r1, doc_r2 = 4, 3 + DOC_ROWS
    docreg = Sheet("06_Supplier_Doc_Register", "06 Doc Register")
    doc_cols = [
        ("Supplier Name", M, None, S_INPUT),
        ("Material Code (link)", O, None, S_INPUT),
        ("Document Type", M, "Document Type", S_INPUT),
        ("Document / Cert Number", M, None, S_INPUT),
        ("Issuing Body", M, "Certifier / Body", S_INPUT),
        ("Issue Date", M, None, S_DATE_IN),
        ("Expiry Date", M, None, S_DATE_IN),
        ("File Link / Location", O, None, S_INPUT),
        ("Status (auto)", K, None, S_DATA),
    ]
    add_title(docreg, "Supplier & Document Register",
              "Track every SDS, MRSL cert, ECO PASSPORT, DoC, test report. Status auto-flags EXPIRED / EXPIRING (<=90d) / VALID.",
              len(doc_cols))
    add_headers(docreg, [(t, s) for (t, s, _, _) in doc_cols], row=3)
    for ci, (_, _, vlist, instyle) in enumerate(doc_cols, start=1):
        docreg.cols.append((ci, ci, 22))
        for r in range(doc_r1, doc_r2 + 1):
            if ci == 9:
                docreg.set(r, ci, C(S_DATA, formula=f"IF($G{r}=\"\",\"\",IF($G{r}<TODAY(),\"EXPIRED\",IF($G{r}<=TODAY()+90,\"EXPIRING\",\"VALID\")))"))
            else:
                docreg.set(r, ci, C(instyle, None))
        if vlist:
            col = col_letter(ci)
            docreg.validations.append((f"{col}{doc_r1}:{col}{doc_r2}", REF[vlist]))
    docreg.freeze = (0, 3)
    docreg.autofilter = f"A3:{col_letter(len(doc_cols))}{doc_r2}"
    sheets.append(docreg)

    # ----- 07 RSL / MRSL Screening ---------------------------------------
    SCR_ROWS = 150
    scr_cols = [
        ("Material Code (KEY)", K, None, S_INPUT, None),
        ("Chemical Product Name (auto)", K, None, S_DATA, vlookup_name("A")),
        ("CAS Number(s)", M, None, S_INPUT, None),
        ("Screened vs ZDHC MRSL", M, "Screening Result", S_INPUT, None),
        ("ZDHC MRSL Level", M, "Conformance Level", S_INPUT, None),
        ("Screened vs GRS RSL", M, "Screening Result", S_INPUT, None),
        ("GRS RSL Limit Applied", O, None, S_INPUT, None),
        ("Screened vs OEKO-TEX Limits", O, "Screening Result", S_INPUT, None),
        ("Unified Screening Result (most stringent)", M, "Screening Result", S_INPUT, None),
        ("Evidence Reference", M, None, S_INPUT, None),
        ("Screening Date", M, None, S_DATE_IN, None),
        ("Screened By", M, None, S_INPUT, None),
        ("Prohibited-Family Flags (APEO/PFC/phthalate/...)", O, None, S_INPUT, None),
    ]
    scr, _, _ = build_log(
        "07_RSL_MRSL_Screening", "07 Screening", "RSL / MRSL Screening",
        "Per-product screening vs ZDHC MRSL, GRS Appendix A families and OEKO-TEX limits. Store the most-stringent unified result.",
        scr_cols, SCR_ROWS)
    sheets.append(scr)

    # ----- 08 Storage, Handling & EHS ------------------------------------
    STO_ROWS = 80
    sto_cols = [
        ("Storage Location / Zone", M, None, S_INPUT, None),
        ("Material Code / Category Stored", M, None, S_INPUT, None),
        ("Containment Type / Bund %", M, None, S_INPUT, None),
        ("Compatibility / Segregation Class", M, None, S_INPUT, None),
        ("Ventilation / Temperature Requirements", O, None, S_INPUT, None),
        ("Max Storage Quantity", O, None, S_INPUT, None),
        ("Required PPE", M, None, S_INPUT, None),
        ("Spill-Response Procedure Ref", M, None, S_INPUT, None),
        ("Inspection Schedule", O, None, S_INPUT, None),
        ("Last Inspection Date", O, None, S_DATE_IN, None),
        ("Worker Training Record Ref", M, None, S_INPUT, None),
        ("Notes", O, None, S_INPUT, None),
    ]
    sto, _, _ = build_log(
        "08_Storage_Handling_EHS", "08 Storage & EHS", "Storage, Handling & EHS",
        "Storage segregation, containment, PPE, spill response, inspections and worker training (Higg & GRS chemical management).",
        sto_cols, STO_ROWS)
    sheets.append(sto)

    # ----- 09 Wastewater & Emissions -------------------------------------
    WW_ROWS = 60
    ww_cols = [
        ("Sample Date", M, None, S_DATE_IN, None),
        ("Sample Point / Location", M, None, S_INPUT, None),
        ("Lab Name", M, "Certifier / Body", S_INPUT, None),
        ("Test Standard", M, None, S_INPUT, None),
        ("Parameter Group", M, None, S_INPUT, None),
        ("Result Summary", M, None, S_INPUT, None),
        ("ZDHC WW Status", M, "Wastewater Status", S_INPUT, None),
        ("Report Reference", M, None, S_INPUT, None),
        ("Next Test Due", O, None, S_DATE_IN, None),
    ]
    ww, _, _ = build_log(
        "09_Wastewater_Emissions", "09 Wastewater", "Wastewater & Emissions",
        "ZDHC Wastewater Guidelines results for wet processes (Higg mandatory; GRS for wet-process scopes).",
        ww_cols, WW_ROWS)
    sheets.append(ww)

    # ----- 10 Dashboard ---------------------------------------------------
    dash = Sheet("10_Dashboard", "10 Dashboard")
    add_title(dash, "Dashboard / Audit KPIs",
              "Auto-calculated from the Master List, Stock Balance and logs. Mass-weighted figures mirror ZDHC InCheck logic.", 3)
    dash.cols = [(1, 1, 58), (2, 2, 18), (3, 3, 60)]

    # master column letters
    def mcol(name):
        for i, (t, *_rest) in enumerate(master_cols, start=1):
            if t == name:
                return col_letter(i)
        raise KeyError(name)

    Bm = mcol("Chemical Product / Trade Name")
    Gm = mcol("CAS Number(s)")
    Km = mcol("SDS Available")
    Mm = mcol("SDS Revision Date")
    Om = mcol("ZDHC MRSL Conformance Level")
    Pm = mcol("MRSL Version Conformed To")
    Sm = mcol("Conformance Status Flag")
    Vm = mcol("Certificate Expiry Date")
    Wm = mcol("GRS RSL Screening Result")
    Xm = mcol("Supplier DoC Ref & Date")
    ADm = mcol("Current On-hand Balance (auto)")
    rng = lambda col: f"'01_Master_Chemical_List'!${col}${M_R1}:${col}${M_R2}"
    total = f"COUNTIF({rng(Bm)},\"?*\")"
    onhand = rng(ADm)

    def krow(r, label, formula, pct=False, note=""):
        dash.set(r, 1, C(S_KPI_LBL, label))
        dash.set(r, 2, C(S_KPI_PCT if pct else S_KPI_VAL, formula=formula))
        if note:
            dash.set(r, 3, C(S_NOTE, note))

    def section(r, title):
        dash.set(r, 1, C(S_HDR_N, title))
        dash.set(r, 2, C(S_HDR_N, "Value"))
        dash.set(r, 3, C(S_HDR_N, "Notes"))

    r = 4
    section(r, "Conformance (ZDHC InCheck / Higg MRSL)"); r += 1
    krow(r, "Total active chemical products", total, note="Count of named products in Master List"); r += 1
    krow(r, "% products MRSL-conformant (registered)",
         f"IFERROR(COUNTIF({rng(Sm)},\"Registered-conformant\")/{total},0)", pct=True); r += 1
    krow(r, "% conformant by mass (on-hand weighted)",
         f"IFERROR(SUMIFS({onhand},{rng(Sm)},\"Registered-conformant\")/SUM({onhand}),0)", pct=True,
         note="Mass-weighted - mirrors InCheck logic"); r += 1
    for lvl in ["Level 3", "Level 2", "Level 1", "Level 0"]:
        krow(r, f"Count - {lvl}", f"COUNTIF({rng(Om)},\"{lvl}\")"); r += 1
    for lvl in ["Level 3", "Level 2", "Level 1"]:
        krow(r, f"% by mass - {lvl}",
             f"IFERROR(SUMIFS({onhand},{rng(Om)},\"{lvl}\")/SUM({onhand}),0)", pct=True); r += 1
    krow(r, "# non-registered products",
         f"COUNTIF({rng(Sm)},\"Non-registered\")", note="Flagged for action / phase-out"); r += 1
    krow(r, "% conformed to current MRSL (v3.1)",
         f"IFERROR(COUNTIF({rng(Pm)},\"ZDHC MRSL v3.1\")/{total},0)", pct=True); r += 1

    r += 1
    section(r, "Document & Certificate Health"); r += 1
    krow(r, "# products missing SDS", f"COUNTIF({rng(Km)},\"No\")"); r += 1
    krow(r, "# SDS older than 3 years",
         f"COUNTIFS({rng(Mm)},\"<\"&(TODAY()-1095),{rng(Mm)},\">0\")"); r += 1
    krow(r, "# products missing CAS number",
         f"COUNTIFS({rng(Bm)},\"?*\",{rng(Gm)},\"\")"); r += 1
    krow(r, "# certificates expired",
         f"COUNTIFS({rng(Vm)},\"<\"&TODAY(),{rng(Vm)},\">0\")"); r += 1
    krow(r, "# certificates expiring within 90 days",
         f"COUNTIFS({rng(Vm)},\">=\"&TODAY(),{rng(Vm)},\"<=\"&(TODAY()+90))"); r += 1
    krow(r, "# products missing GRS Supplier DoC",
         f"COUNTIFS({rng(Bm)},\"?*\",{rng(Xm)},\"\")"); r += 1
    krow(r, "# doc-register entries EXPIRED",
         f"COUNTIF('06_Supplier_Doc_Register'!$I$4:$I${doc_r2},\"EXPIRED\")"); r += 1
    krow(r, "# doc-register entries EXPIRING",
         f"COUNTIF('06_Supplier_Doc_Register'!$I$4:$I${doc_r2},\"EXPIRING\")"); r += 1

    r += 1
    section(r, "GRS / RSL Screening"); r += 1
    krow(r, "# GRS RSL screening FAILS (Master)", f"COUNTIF({rng(Wm)},\"Fail\")"); r += 1
    krow(r, "# Unified screening FAILS (Screening sheet)",
         f"COUNTIF('07_RSL_MRSL_Screening'!$I$4:$I${3 + SCR_ROWS},\"Fail\")"); r += 1
    krow(r, "# products screened (Screening sheet)",
         f"COUNTIF('07_RSL_MRSL_Screening'!$A$4:$A${3 + SCR_ROWS},\"?*\")"); r += 1

    r += 1
    section(r, "Inventory & Mass Balance"); r += 1
    krow(r, "# products below reorder level",
         f"COUNTIF('05_Stock_Balance'!$L${st_r1}:$L${st_r2},\"YES\")"); r += 1
    krow(r, "# FEFO alerts (expiring stock <=30d)",
         f"COUNTIF('05_Stock_Balance'!$N${st_r1}:$N${st_r2},\"CHECK\")"); r += 1
    krow(r, "# mass-balance variances > 5%",
         f"COUNTIF('05_Stock_Balance'!$J${st_r1}:$J${st_r2},\">0.05\")+COUNTIF('05_Stock_Balance'!$J${st_r1}:$J${st_r2},\"<-0.05\")"); r += 1
    krow(r, "Total quantity received (all products)", f"SUM({inq})"); r += 1
    krow(r, "Total quantity consumed (all products)", f"SUM({ouq})"); r += 1
    krow(r, "Total quantity wasted (all products)", f"SUM({wsq})"); r += 1

    r += 1
    section(r, "EHS & Wastewater"); r += 1
    krow(r, "# storage/EHS records logged",
         f"COUNTIF('08_Storage_Handling_EHS'!$A$4:$A${3 + STO_ROWS},\"?*\")"); r += 1
    krow(r, "# wastewater tests logged",
         f"COUNTIF('09_Wastewater_Emissions'!$A$4:$A${3 + WW_ROWS},\"?*\")"); r += 1
    krow(r, "# wastewater results = Fail",
         f"COUNTIF('09_Wastewater_Emissions'!$G$4:$G${3 + WW_ROWS},\"Fail\")"); r += 1
    sheets.append(dash)

    # ----- 11 Field <-> Standard Map -------------------------------------
    fmap = Sheet("11_Field_Standard_Map", "11 Field Map")
    fmap_headers = [
        ("Group", S_HDR_N), ("Field / Column", S_HDR_N),
        ("ZDHC (CIL+MRSL)", S_HDR_N), ("Higg FEM", S_HDR_N),
        ("GRS 4.0", S_HDR_N), ("Notes", S_HDR_N),
    ]
    add_title(fmap, "Field <-> Standard Mapping",
              "M = mandatory, O = optional/recommended, - = not explicitly required. Source: ZDHC/Higg/GRS synthesis.", 6)
    add_headers(fmap, fmap_headers, row=3)
    fmap.cols = [(1, 1, 16), (2, 2, 42), (3, 3, 16), (4, 4, 12), (5, 5, 12), (6, 6, 60)]
    fmap_rows = [
        ("Identity", "Chemical Product / Trade Name", "M", "M", "M", "Must match the exact name registered on ZDHC Gateway."),
        ("Identity", "Manufacturer / Formulator", "M", "M", "M", "MRSL conformance is registered against the formulator, not the trader."),
        ("Identity", "Supplier / Distributor", "M", "M", "M", "May differ from formulator; traces SDS authority & DoC."),
        ("Identity", "Product Number / Article ID", "O", "-", "-", "Manufacturer SKU/article."),
        ("Identity", "Country of Manufacture", "O", "-", "-", "InCheck data-quality field."),
        ("Identity", "Internal Material Code", "O", "O", "O", "Primary key joining all sheets (not standard-mandated but essential)."),
        ("Hazard", "CAS Number(s)", "O", "M", "M", "Optional for ZDHC (product-level match); mandatory for Higg & GRS substance screening."),
        ("Hazard", "Chemical Category / Class", "M", "-", "-", "ZDHC taxonomy."),
        ("Hazard", "Function / Process Step", "M", "M", "M", "Drives applicable RSL scope."),
        ("Hazard", "GHS Hazard Classification", "-", "M", "O", "Identifies CMR/PBT vs non-hazardous."),
        ("Hazard", "SDS Available / Reference / Date", "M", "M", "M", "Higg <=5 yrs; GRS typically <3 yrs; local language at point of use."),
        ("Conformance", "ZDHC MRSL Conformance Level (0-3)", "M", "M", "O", "Single most load-bearing field for InCheck."),
        ("Conformance", "MRSL Version Conformed To", "M", "O", "O", "v3.1 adds organic/halogenated solvent bans."),
        ("Conformance", "ZDHC Gateway Product ID", "M", "O", "O", "Links physical inventory to ChemCheck record."),
        ("Conformance", "Conformance Status Flag", "M", "M", "O", "Non-registered & L0 drag down InCheck; need phase-out plans."),
        ("Conformance", "Certification Body / Certifier", "M", "O", "O", "bluesign, ECO PASSPORT, GOTS, GreenScreen, SGS, etc."),
        ("Conformance", "Certificate Issue / Expiry Date", "M", "O", "O", "Expired certs silently lower conformance - must be monitored."),
        ("Conformance", "GRS RSL Screening Result", "-", "-", "M", "Screen vs GRS Appendix A prohibited families."),
        ("Conformance", "Supplier Declaration of Compliance", "-", "O", "M", "Often the primary GRS audit evidence."),
        ("Conformance", "ECO PASSPORT / STANDARD 100 / bluesign", "-", "O", "O", "Overlap evidence; ECO PASSPORT covers OEKO-TEX RSL + ZDHC MRSL."),
        ("Conformance", "Unified RSL Screening (most stringent)", "O", "O", "M", "Single field across GRS RSL u ZDHC MRSL u OEKO-TEX."),
        ("Quantity", "Quantity Purchased (period)", "M", "M", "M", "InCheck weights conformance by mass purchased."),
        ("Quantity", "Quantity Consumed (period)", "M", "M", "M", ""),
        ("Quantity", "Quantity in Stock / On-hand", "O", "M", "O", ""),
        ("Quantity", "Unit of Measure", "M", "M", "M", "Keep consistent per product."),
        ("Quantity", "Reporting Period Start / End", "M", "-", "O", ""),
        ("Transaction", "Batch / Lot Number", "O", "M", "M", "FEFO traceability & GRS chain of custody."),
        ("Transaction", "GRS Production Lot + TC Link", "-", "-", "M", "Reconciles chemical use to GRS output volume claims."),
        ("Transaction", "Waste Qty / Disposal Method", "-", "M", "M", "Hazardous waste manifest mandatory."),
        ("Transaction", "Hazardous Waste Manifest No.", "-", "M", "M", ""),
        ("Mass balance", "Mass-Balance Variance %", "-", "O", "O", "Higg L3 aspirational + GRS reconciliation."),
        ("Storage/EHS", "Storage Location / Containment / Segregation", "-", "M", "M", ""),
        ("Storage/EHS", "Required PPE / Spill Response", "-", "M", "M", ""),
        ("Storage/EHS", "Worker Training Record", "-", "M", "M", ""),
        ("Wastewater", "ZDHC Wastewater Test Results", "O", "M", "O", "GRS for wet-process scopes."),
        ("Facility", "Facility Name / Address", "M", "M", "M", ""),
        ("Facility", "ZDHC Supplier ID / Facility ID", "M", "O", "-", "Gateway facility identifier."),
        ("Facility", "Chemical Management Policy (signed)", "-", "M", "M", "Senior-management signed commitment."),
        ("Facility", "Substitution / Phase-out Plans", "-", "O", "O", "Mandatory in practice for non-conformant chemicals."),
    ]
    rr = 4
    for grp, field, z, h, g, note in fmap_rows:
        fmap.set(rr, 1, C(S_DATA, grp))
        fmap.set(rr, 2, C(S_DATA, field))
        fmap.set(rr, 3, C(S_DATA, z))
        fmap.set(rr, 4, C(S_DATA, h))
        fmap.set(rr, 5, C(S_DATA, g))
        fmap.set(rr, 6, C(S_DATA, note))
        rr += 1
    fmap.freeze = (0, 3)
    fmap.autofilter = f"A3:F{rr - 1}"
    sheets.append(fmap)

    return sheets


# --------------------------------------------------------------------------
# Package assembly
# --------------------------------------------------------------------------

def write_xlsx(path, sheets):
    # Put display sheets first, REF last for usability
    order = [s for s in sheets if s.name != "REF"] + [s for s in sheets if s.name == "REF"]

    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(1, len(order) + 1):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    content_types.append("</Types>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    )

    # workbook.xml
    sheet_tags = "".join(
        f'<sheet name="{esc(s.tab_title)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, s in enumerate(order, start=1)
    )
    wb = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{sheet_tags}</sheets>'
        '<calcPr calcId="0" fullCalcOnLoad="1"/>'
        "</workbook>"
    )
    # workbook rels: sheets rId1..n, styles rId(n+1)
    style_rid = len(order) + 1
    rel_items = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(order) + 1)
    )
    rel_items += f'<Relationship Id="rId{style_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + rel_items + "</Relationships>"
    )

    now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>Chemical In/Out Tracking - ZDHC / Higg FEM / GRS</dc:title>'
        '<dc:creator>Kiro</dc:creator>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        "</cp:coreProperties>"
    )
    app = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>Kiro OOXML Writer</Application>'
        "</Properties>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(content_types))
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/styles.xml", styles_xml())
        z.writestr("docProps/core.xml", core)
        z.writestr("docProps/app.xml", app)
        for i, s in enumerate(order, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", s.to_xml())


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else "Chemical_InOut_Tracking_Template.xlsx"
    sheets = build()
    write_xlsx(out, sheets)
    print(f"Wrote {out} with {len(sheets)} sheets")

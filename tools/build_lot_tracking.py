#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tao file Excel theo doi XUAT - NHAP - TON kho hoa chat/vat tu theo tung
Lot.No va Han su dung (HSD), phuc vu san xuat. Xuat kho theo FEFO
(het han truoc - xuat truoc) theo Lot.No.

Sandbox khong cai duoc openpyxl/xlsxwriter va khong co mang, nen file .xlsx
duoc ghi truc tiep o dinh dang OOXML (SpreadsheetML) chi bang thu vien chuan
(zipfile + XML). File mo duoc tren Excel 2016+ va LibreOffice Calc.

Cau truc cac sheet:
  00_HuongDan         - Huong dan + ky bao cao (Tu ngay / Den ngay) + chu giai
  01_DanhMucVatTu     - Danh muc vat tu (ma, ten, DVT, dinh muc, ton hien tai)
  02_NhapKho          - Phieu nhap kho theo Lot + HSD + NSX
  03_XuatKho          - Phieu xuat kho / san xuat theo Lot (theo mau PXK)
  04_TonKho_Lot       - Ton kho chi tiet theo Lot.No + HSD + trang thai HSD
  05_BaoCao_XNT_Lot   - Bao cao Nhap-Xuat-Ton theo Lot trong ky
  06_BaoCao_XNT_VT    - Bao cao Nhap-Xuat-Ton theo vat tu trong ky
  07_XuatFEFO         - Goi y xuat kho theo HSD + Lot.No (FEFO) + phan bo SL
  08_Dashboard        - Canh bao: sap/het han, ton am, duoi dinh muc
  09_DanhMuc          - Danh sach chon (DVT, nhom, kho, ly do)
"""

import datetime
import zipfile

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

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
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def to_serial(y, m, d):
    """Excel date serial (1900 date system)."""
    return (datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days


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


# ---------------------------------------------------------------------------
# Style indices
# ---------------------------------------------------------------------------
S_DEFAULT = 0
S_TITLE = 1
S_HDR = 2        # header (dark blue)
S_HDR_KEY = 3    # header for computed/key cols (green)
S_DATA = 4       # data with border
S_INPUT = 5      # input (yellow)
S_DATE_IN = 6    # date input (yellow)
S_DATE = 7       # date computed
S_NOTE = 8       # italic note
S_SUBTITLE = 9   # subtitle band
S_LABEL = 10     # bold label gray
S_NUM_IN = 11    # number input (yellow, #,##0.00)
S_NUM = 12       # number computed (#,##0.00)
S_INT = 13       # integer centered
S_WARN = 14      # red bold text
S_KPI_LBL = 15   # kpi label
S_KPI_VAL = 16   # kpi numeric value


def styles_xml():
    num_fmts = (
        '<numFmts count="4">'
        '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd"/>'
        '<numFmt numFmtId="166" formatCode="#,##0.00"/>'
        '<numFmt numFmtId="167" formatCode="#,##0"/>'
        '<numFmt numFmtId="168" formatCode="0.0%"/>'
        "</numFmts>"
    )
    fonts = (
        '<fonts count="7">'
        '<font><sz val="11"/><name val="Calibri"/></font>'                                            # 0
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'                                        # 1
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'                 # 2 white bold
        '<font><b/><sz val="15"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>'                 # 3 title
        '<font><i/><sz val="10"/><color rgb="FF808080"/><name val="Calibri"/></font>'                 # 4 note
        '<font><b/><sz val="12"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>'                 # 5 subtitle
        '<font><b/><sz val="11"/><color rgb="FFC00000"/><name val="Calibri"/></font>'                 # 6 red bold
        "</fonts>"
    )
    fills = (
        '<fills count="8">'
        '<fill><patternFill patternType="none"/></fill>'                                              # 0
        '<fill><patternFill patternType="gray125"/></fill>'                                           # 1
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>'       # 2 dark blue
        '<fill><patternFill patternType="solid"><fgColor rgb="FF548235"/></patternFill></fill>'       # 3 green
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill>'       # 4 yellow
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/></patternFill></fill>'       # 5 light blue
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/></patternFill></fill>'       # 6 gray
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/></patternFill></fill>'       # 7 light orange
        "</fills>"
    )
    thin = ('<border><left style="thin"><color rgb="FFBFBFBF"/></left>'
            '<right style="thin"><color rgb="FFBFBFBF"/></right>'
            '<top style="thin"><color rgb="FFBFBFBF"/></top>'
            '<bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>')
    borders = ('<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
               f'{thin}</borders>')
    cell_style_xfs = '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'

    ctr = '<alignment horizontal="center" vertical="center" wrapText="1"/>'
    top = '<alignment vertical="top" wrapText="1"/>'
    left = '<alignment horizontal="left" vertical="center" wrapText="1"/>'
    cnum = '<alignment horizontal="right" vertical="center"/>'
    cint = '<alignment horizontal="center" vertical="center"/>'

    xfs = [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',                                                       # 0
        f'<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',  # 1 title
        f'<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',               # 2 header
        f'<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{ctr}</xf>',               # 3 header key
        f'<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">{top}</xf>',                                           # 4 data
        f'<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">{top}</xf>',                             # 5 input
        f'<xf numFmtId="165" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1">{cint}</xf>',    # 6 date input
        f'<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">{cint}</xf>',                  # 7 date
        f'<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1">{left}</xf>',                                            # 8 note
        f'<xf numFmtId="0" fontId="5" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',  # 9 subtitle
        f'<xf numFmtId="0" fontId="1" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{left}</xf>',              # 10 label
        f'<xf numFmtId="166" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1">{cnum}</xf>',    # 11 num input
        f'<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">{cnum}</xf>',                  # 12 num
        f'<xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">{cint}</xf>',                  # 13 int
        f'<xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">{cint}</xf>',                            # 14 warn
        f'<xf numFmtId="0" fontId="1" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{left}</xf>',              # 15 kpi label
        f'<xf numFmtId="167" fontId="1" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{cint}</xf>',  # 16 kpi value
    ]
    cell_xfs = f'<cellXfs count="{len(xfs)}">' + "".join(xfs) + "</cellXfs>"
    cell_styles = '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + num_fmts + fonts + fills + borders + cell_style_xfs + cell_xfs + cell_styles +
        "</styleSheet>"
    )


# ---------------------------------------------------------------------------
# Worksheet model
# ---------------------------------------------------------------------------
class Sheet:
    def __init__(self, name):
        self.name = name          # sheet name == reference name in formulas
        self.rows = {}
        self.cols = []
        self.merges = []
        self.validations = []
        self.freeze = None
        self.autofilter = None

    def set(self, r, c, cell):
        self.rows.setdefault(r, {})[c] = cell

    def to_xml(self):
        if self.freeze:
            xs, ys = self.freeze
            tl = f"{col_letter(xs + 1)}{ys + 1}"
            pane = f'<pane xSplit="{xs}" ySplit="{ys}" topLeftCell="{tl}" activePane="bottomRight" state="frozen"/>'
            views = (f'<sheetViews><sheetView workbookViewId="0">{pane}'
                     f'<selection pane="bottomRight" activeCell="{tl}" sqref="{tl}"/></sheetView></sheetViews>')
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
            cx = "".join(cell_xml(f"{col_letter(c)}{r}", cells[c]) for c in sorted(cells))
            body.append(f'<row r="{r}">{cx}</row>')
        sheet_data = "<sheetData>" + "".join(body) + "</sheetData>"

        af = f'<autoFilter ref="{self.autofilter}"/>' if self.autofilter else ""
        merges = ""
        if self.merges:
            merges = (f'<mergeCells count="{len(self.merges)}">'
                      + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>")
        dvs = ""
        if self.validations:
            dvs = (f'<dataValidations count="{len(self.validations)}">'
                   + "".join(
                       f'<dataValidation type="list" allowBlank="1" showInputMessage="1" '
                       f'showErrorMessage="1" sqref="{sq}"><formula1>{esc(f1)}</formula1></dataValidation>'
                       for sq, f1 in self.validations) + "</dataValidations>")
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + views + cols_xml + sheet_data + af + merges + dvs +
            '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
            "</worksheet>"
        )


def title(sheet, text, subtitle, ncols):
    last = col_letter(ncols)
    sheet.set(1, 1, C(S_TITLE, text))
    sheet.merges.append(f"A1:{last}1")
    sheet.set(2, 1, C(S_SUBTITLE, subtitle))
    sheet.merges.append(f"A2:{last}2")


def headers(sheet, hs, row=3):
    for i, (txt, st) in enumerate(hs, start=1):
        sheet.set(row, i, C(st, txt))


# ---------------------------------------------------------------------------
# Row counts
# ---------------------------------------------------------------------------
DM_N = 200      # danh muc vat tu rows
NK_N = 200      # nhap kho rows
XK_N = 300      # xuat kho rows

DM1, DM2 = 4, 3 + DM_N
NK1, NK2 = 4, 3 + NK_N
XK1, XK2 = 4, 3 + XK_N

# sheet/period references used in formulas
PFROM = "'00_HuongDan'!$B$5"
PTO = "'00_HuongDan'!$B$6"
MATLIST = f"'01_DanhMucVatTu'!$A${DM1}:$A${DM2}"


# ---------------------------------------------------------------------------
# Demo data (tu mau PXK YXK25120325)
# ---------------------------------------------------------------------------
# (ma, ten, dvt, quy_cach, nhom, ncc, ton_min)
DEMO_MAT = [
    ("CAS000000001", "Cao su [SSBR 1205]", "KG", "Bao 25kg", "Cao su", "NCC A", 100),
    ("CAD000000003", "Chat don [Silica CA185G]", "KG", "Bao 20kg", "Chat don", "NCC B", 200),
    ("CAX000000002", "Chat tro xuc tien va lam mem [UF440]", "KG", "Thung 50kg", "Chat tro", "NCC B", 50),
    ("CTX000000009", "Chat xuc tien B75 NS", "KG", "Bao 25kg", "Chat xuc tien", "NCC C", 30),
    ("CAD000000001", "Chat don [Bot nhe CaCO3]", "KG", "Bao 25kg", "Chat don", "NCC B", 300),
    ("CBM000000001", "Mau [Den 713]", "KG", "Thung 20kg", "Mau", "NCC D", 20),
    ("DAU000000010", "Dau TCM LIQUID 1500", "KG", "Phi 180kg", "Dau", "NCC E", 50),
    ("LMC000000014", "Chat don bot talc VL-1500B", "KG", "Bao 25kg", "Chat don", "NCC B", 100),
]
# nhap: (ma, lot, ngay_nhap(y,m,d), nsx(y,m,d), hsd(y,m,d), so_luong, ncc, so_lo_ncc, vi_tri)
DEMO_NHAP = [
    ("CAS000000001", "2606195100-015-E", (2025, 11, 5), (2025, 6, 1), (2027, 6, 1), 500, "NCC A", "PO-A-001", "A1-01"),
    ("CAD000000003", "20251027", (2025, 11, 10), (2025, 10, 27), (2026, 1, 15), 600, "NCC B", "PO-B-010", "B2-03"),
    ("CAX000000002", "L32949", (2025, 11, 12), (2025, 9, 1), (2026, 9, 1), 200, "NCC B", "PO-B-011", "B1-02"),
    ("CTX000000009", "20251017/01-07", (2025, 11, 15), (2025, 10, 17), (2026, 4, 17), 120, "NCC C", "PO-C-005", "C3-01"),
    ("CAD000000001", "2150501018-0010", (2025, 11, 18), (2025, 5, 1), (2027, 5, 1), 800, "NCC B", "PO-B-012", "B2-05"),
    ("CBM000000001", "2512020", (2025, 12, 1), (2025, 12, 2), (2026, 6, 1), 60, "NCC D", "PO-D-020", "D1-01"),
    ("DAU000000010", "25225", (2025, 12, 2), (2025, 11, 1), (2026, 11, 1), 360, "NCC E", "PO-E-008", "E1-02"),
    ("LMC000000014", "3320500606-1432", (2025, 12, 3), (2025, 8, 1), (2026, 2, 1), 300, "NCC B", "PO-B-013", "B3-04"),
    # lot thu 2 cua cung 1 vat tu (HSD khac) de minh hoa FEFO
    ("CAD000000003", "20251215", (2025, 12, 16), (2025, 12, 15), (2026, 3, 15), 400, "NCC B", "PO-B-014", "B2-04"),
]
# xuat: (ngay(y,m,d), so_phieu, bp_nhan, ly_do, kho, ma, lot, so_luong, don_hang, mau, lenh_sx, nguoi)
DEMO_XUAT = [
    ((2025, 12, 19), "YXK25120325", "Phong hoa chat", "Trien khai san xuat", "Kho phu lieu",
     "CAS000000001", "2606195100-015-E", 28.05, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyen Van A"),
    ((2025, 12, 19), "YXK25120325", "Phong hoa chat", "Trien khai san xuat", "Kho phu lieu",
     "CAD000000003", "20251027", 197.14, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyen Van A"),
    ((2025, 12, 19), "YXK25120325", "Phong hoa chat", "Trien khai san xuat", "Kho phu lieu",
     "CAX000000002", "L32949", 5.05, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyen Van A"),
    ((2025, 12, 19), "YXK25120325", "Phong hoa chat", "Trien khai san xuat", "Kho phu lieu",
     "CTX000000009", "20251017/01-07", 1.25, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyen Van A"),
    ((2025, 12, 19), "YXK25120325", "Phong hoa chat", "Trien khai san xuat", "Kho phu lieu",
     "CAD000000001", "2150501018-0010", 44.20, "TUVI'S_RB04", "Rainis", "LSX-1219", "Nguyen Van A"),
    ((2025, 12, 20), "YXK25122001", "Phong hoa chat", "Cap cho san xuat", "Kho phu lieu",
     "CBM000000001", "2512020", 8.56, "TUVI'S_RB04", "Rainis", "LSX-1220", "Nguyen Van A"),
    ((2025, 12, 20), "YXK25122001", "Phong hoa chat", "Cap cho san xuat", "Kho phu lieu",
     "LMC000000014", "3320500606-1432", 114.94, "TUVI'S_RB04", "Rainis", "LSX-1220", "Nguyen Van A"),
]


# ---------------------------------------------------------------------------
# Build sheets
# ---------------------------------------------------------------------------

def build():
    sheets = []

    # === 09_DanhMuc (lists) ===
    dl = Sheet("09_DanhMuc")
    lists = [
        ("DonViTinh", ["KG", "L", "M", "M2", "PCS", "Cai", "Bao", "Thung", "Phi", "Can"]),
        ("NhomVatTu", ["Cao su", "Chat don", "Chat tro", "Chat xuc tien", "Chat phong lao",
                        "Mau", "Dau", "Hoa chat", "Phu gia", "Khac"]),
        ("Kho", ["Kho phu lieu", "Kho hoa chat", "Kho nguyen lieu", "Kho thanh pham"]),
        ("LyDoXuat", ["Trien khai san xuat", "Cap cho san xuat", "Xuat tra NCC",
                       "Xuat huy/het han", "Xuat mau/thu nghiem", "Dieu chuyen kho"]),
    ]
    dl.set(1, 1, C(S_TITLE, "Danh sach chon (khong xoa)"))
    dl.merges.append(f"A1:{col_letter(len(lists))}1")
    refs = {}
    for ci, (name, vals) in enumerate(lists, start=1):
        dl.set(2, ci, C(S_HDR, name))
        for ri, v in enumerate(vals, start=3):
            dl.set(ri, ci, C(S_DATA, v))
        col = col_letter(ci)
        refs[name] = f"'09_DanhMuc'!${col}$3:${col}${2 + len(vals)}"
        dl.cols.append((ci, ci, 22))

    # === 00_HuongDan ===
    hd = Sheet("00_HuongDan")
    hd.cols = [(1, 1, 26), (2, 2, 30), (3, 3, 70)]
    title(hd, "SO THEO DOI XUAT - NHAP - TON KHO THEO LOT.NO & HAN SU DUNG",
          "Theo doi xuyen suot: Nhap kho -> Xuat kho/San xuat -> Ton kho. Bao cao N-X-T chi tiet theo Lot va HSD. Xuat theo FEFO.", 3)
    hd.set(4, 1, C(S_SUBTITLE, "KY BAO CAO"))
    hd.merges.append("A4:C4")
    hd.set(5, 1, C(S_LABEL, "Tu ngay"))
    hd.set(5, 2, C(S_DATE_IN, number=to_serial(2025, 12, 1)))
    hd.set(6, 1, C(S_LABEL, "Den ngay"))
    hd.set(6, 2, C(S_DATE_IN, number=to_serial(2025, 12, 31)))
    hd.set(5, 3, C(S_NOTE, "Dung cho cac bao cao 05 & 06 (Ton dau ky / Nhap ky / Xuat ky / Ton cuoi ky)."))

    guide = [
        ("HUONG DAN NHANH", S_SUBTITLE),
        ("1. Khai bao vat tu o sheet 01_DanhMucVatTu (Ma vat tu la duy nhat - dung lam khoa).", S_NOTE),
        ("2. Moi lan nhap hang ghi 1 dong o 02_NhapKho: chon Ma vat tu, nhap Lot.No, HSD, NSX, so luong.", S_NOTE),
        ("   -> Ten vat tu, DVT, Khoa Lo tu dong dien. 'Dong dau cua Lo' danh dau lan dau xuat hien cua Lot.", S_NOTE),
        ("3. Moi lan xuat kho/cap san xuat ghi 1 dong o 03_XuatKho theo dung Lot.No da nhap.", S_NOTE),
        ("4. 04_TonKho_Lot tu tinh Ton theo tung Lot + HSD + trang thai (Con han / Canh bao / Sap het han / Da het han).", S_NOTE),
        ("5. 05 & 06 la bao cao Nhap-Xuat-Ton theo ky (dat Tu ngay/Den ngay o tren).", S_NOTE),
        ("6. 07_XuatFEFO: chon Ma vat tu + so luong can xuat -> he thong goi y lay tu Lot nao truoc (HSD som nhat).", S_NOTE),
        ("7. 08_Dashboard: tong hop canh bao het han, ton am, ton duoi dinh muc.", S_NOTE),
        ("", S_NOTE),
        ("CHU GIAI MAU:", S_SUBTITLE),
    ]
    r = 8
    for txt, st in guide:
        hd.set(r, 1, C(st, txt))
        if st == S_SUBTITLE:
            hd.merges.append(f"A{r}:C{r}")
        else:
            hd.merges.append(f"A{r}:C{r}")
        r += 1
    for st, txt in [(S_INPUT, "O nhap lieu (mau vang) - nguoi dung dien"),
                    (S_DATA, "O ket qua tu dong (cong thuc) - khong sua"),
                    (S_HDR, "Tieu de cot bat buoc"),
                    (S_HDR_KEY, "Tieu de cot khoa / tu dong")]:
        hd.set(r, 1, C(st, "Mau"))
        hd.set(r, 2, C(S_NOTE, txt))
        hd.merges.append(f"B{r}:C{r}")
        r += 1

    # === 01_DanhMucVatTu ===
    dm = Sheet("01_DanhMucVatTu")
    dm_cols = [
        ("Ma vat tu", S_HDR_KEY, None, S_INPUT),
        ("Ten vat tu", S_HDR, None, S_INPUT),
        ("DVT", S_HDR, "DonViTinh", S_INPUT),
        ("Quy cach", S_HDR, None, S_INPUT),
        ("Nhom vat tu", S_HDR, "NhomVatTu", S_INPUT),
        ("Nha cung cap", S_HDR, None, S_INPUT),
        ("Ton toi thieu (dinh muc)", S_HDR, None, S_NUM_IN),
        ("Ton hien tai (tu dong)", S_HDR_KEY, None, None),
        ("Trang thai ton (tu dong)", S_HDR_KEY, None, None),
        ("Ghi chu", S_HDR, None, S_INPUT),
    ]
    title(dm, "01. DANH MUC VAT TU / HOA CHAT", "Khai bao 1 lan. Ma vat tu duy nhat. Ton hien tai = tong ton cac Lot.", len(dm_cols))
    headers(dm, [(t, s) for (t, s, _, _) in dm_cols])
    for ci, (_, _, vlist, instyle) in enumerate(dm_cols, start=1):
        dm.cols.append((ci, ci, 16 if ci not in (2,) else 36))
        for r in range(DM1, DM2 + 1):
            if ci == 8:  # ton hien tai
                dm.set(r, ci, C(S_NUM, formula=f"IF($A{r}=\"\",\"\",SUMIF('04_TonKho_Lot'!$A:$A,$A{r},'04_TonKho_Lot'!$J:$J))"))
            elif ci == 9:  # trang thai ton
                dm.set(r, ci, C(S_DATA, formula=f"IF($A{r}=\"\",\"\",IF(AND($G{r}<>\"\",$H{r}<$G{r}),\"Duoi dinh muc\",\"OK\"))"))
            else:
                dm.set(r, ci, C(instyle, None))
        if vlist:
            col = col_letter(ci)
            dm.validations.append((f"{col}{DM1}:{col}{DM2}", refs[vlist]))
    # demo
    for i, (ma, ten, dvt, qc, nhom, ncc, tmin) in enumerate(DEMO_MAT):
        r = DM1 + i
        dm.set(r, 1, C(S_INPUT, ma)); dm.set(r, 2, C(S_INPUT, ten)); dm.set(r, 3, C(S_INPUT, dvt))
        dm.set(r, 4, C(S_INPUT, qc)); dm.set(r, 5, C(S_INPUT, nhom)); dm.set(r, 6, C(S_INPUT, ncc))
        dm.set(r, 7, C(S_NUM_IN, number=tmin))
    dm.freeze = (1, 3)
    dm.autofilter = f"A3:{col_letter(len(dm_cols))}{DM2}"

    # === 02_NhapKho ===
    nk = Sheet("02_NhapKho")
    nk_cols = [
        ("Ngay nhap", S_HDR, None, S_DATE_IN),
        ("So phieu nhap", S_HDR, None, S_INPUT),
        ("Ma vat tu", S_HDR, "MAT", S_INPUT),
        ("Ten vat tu (tu dong)", S_HDR_KEY, None, None),
        ("DVT (tu dong)", S_HDR_KEY, None, None),
        ("Lot.No", S_HDR, None, S_INPUT),
        ("NSX", S_HDR, None, S_DATE_IN),
        ("HSD", S_HDR, None, S_DATE_IN),
        ("So luong nhap", S_HDR, None, S_NUM_IN),
        ("Nha cung cap", S_HDR, None, S_INPUT),
        ("So lo NCC / Chung tu", S_HDR, None, S_INPUT),
        ("Vi tri kho", S_HDR, None, S_INPUT),
        ("Khoa Lo (tu dong)", S_HDR_KEY, None, None),
        ("Dong dau cua Lo (tu dong)", S_HDR_KEY, None, None),
    ]
    title(nk, "02. PHIEU NHAP KHO (theo Lot.No + HSD)", "Moi dong = 1 lan nhap 1 Lot. Khoa Lo = Ma vat tu + Lot.No.", len(nk_cols))
    headers(nk, [(t, s) for (t, s, _, _) in nk_cols])
    for ci, (_, _, vlist, instyle) in enumerate(nk_cols, start=1):
        nk.cols.append((ci, ci, 18 if ci != 4 else 34))
        for r in range(NK1, NK2 + 1):
            if ci == 4:
                nk.set(r, ci, C(S_DATA, formula=f"IFERROR(VLOOKUP($C{r},'01_DanhMucVatTu'!$A:$B,2,FALSE),\"\")"))
            elif ci == 5:
                nk.set(r, ci, C(S_DATA, formula=f"IFERROR(VLOOKUP($C{r},'01_DanhMucVatTu'!$A:$C,3,FALSE),\"\")"))
            elif ci == 13:
                nk.set(r, ci, C(S_DATA, formula=f"IF($C{r}=\"\",\"\",$C{r}&\"|\"&$F{r})"))
            elif ci == 14:
                nk.set(r, ci, C(S_DATA, formula=f"IF($M{r}=\"\",\"\",IF(COUNTIF($M${NK1}:$M{r},$M{r})=1,\"x\",\"\"))"))
            else:
                nk.set(r, ci, C(instyle, None))
        if vlist == "MAT":
            col = col_letter(ci)
            nk.validations.append((f"{col}{NK1}:{col}{NK2}", MATLIST))
    for i, (ma, lot, dn, ns, hs, sl, ncc, slncc, vt) in enumerate(DEMO_NHAP):
        r = NK1 + i
        nk.set(r, 1, C(S_DATE_IN, number=to_serial(*dn)))
        nk.set(r, 2, C(S_INPUT, f"PN{dn[0]%100:02d}{dn[1]:02d}{dn[2]:02d}-{i+1:02d}"))
        nk.set(r, 3, C(S_INPUT, ma)); nk.set(r, 6, C(S_INPUT, lot))
        nk.set(r, 7, C(S_DATE_IN, number=to_serial(*ns)))
        nk.set(r, 8, C(S_DATE_IN, number=to_serial(*hs)))
        nk.set(r, 9, C(S_NUM_IN, number=sl)); nk.set(r, 10, C(S_INPUT, ncc))
        nk.set(r, 11, C(S_INPUT, slncc)); nk.set(r, 12, C(S_INPUT, vt))
    nk.freeze = (3, 3)
    nk.autofilter = f"A3:{col_letter(len(nk_cols))}{NK2}"

    # === 03_XuatKho ===
    xk = Sheet("03_XuatKho")
    xk_cols = [
        ("Ngay xuat", S_HDR, None, S_DATE_IN),
        ("So phieu (YXK)", S_HDR, None, S_INPUT),
        ("Bo phan nhan", S_HDR, None, S_INPUT),
        ("Ly do / Dien giai", S_HDR, "LyDoXuat", S_INPUT),
        ("Kho xuat", S_HDR, "Kho", S_INPUT),
        ("Ma vat tu", S_HDR, "MAT", S_INPUT),
        ("Ten vat tu (tu dong)", S_HDR_KEY, None, None),
        ("DVT (tu dong)", S_HDR_KEY, None, None),
        ("Lot.No", S_HDR, None, S_INPUT),
        ("So luong xuat", S_HDR, None, S_NUM_IN),
        ("Don hang / Ma hang", S_HDR, None, S_INPUT),
        ("Ma mau", S_HDR, None, S_INPUT),
        ("Lenh SX / WO", S_HDR, None, S_INPUT),
        ("Nguoi xuat", S_HDR, None, S_INPUT),
        ("Khoa Lo (tu dong)", S_HDR_KEY, None, None),
    ]
    title(xk, "03. PHIEU XUAT KHO / CAP SAN XUAT (theo Lot.No)", "Moi dong = 1 dong vat tu tren phieu xuat. Xuat dung Lot.No da nhap.", len(xk_cols))
    headers(xk, [(t, s) for (t, s, _, _) in xk_cols])
    for ci, (_, _, vlist, instyle) in enumerate(xk_cols, start=1):
        xk.cols.append((ci, ci, 18 if ci != 7 else 34))
        for r in range(XK1, XK2 + 1):
            if ci == 7:
                xk.set(r, ci, C(S_DATA, formula=f"IFERROR(VLOOKUP($F{r},'01_DanhMucVatTu'!$A:$B,2,FALSE),\"\")"))
            elif ci == 8:
                xk.set(r, ci, C(S_DATA, formula=f"IFERROR(VLOOKUP($F{r},'01_DanhMucVatTu'!$A:$C,3,FALSE),\"\")"))
            elif ci == 15:
                xk.set(r, ci, C(S_DATA, formula=f"IF($F{r}=\"\",\"\",$F{r}&\"|\"&$I{r})"))
            else:
                xk.set(r, ci, C(instyle, None))
        if vlist == "MAT":
            col = col_letter(ci)
            xk.validations.append((f"{col}{XK1}:{col}{XK2}", MATLIST))
        elif vlist:
            col = col_letter(ci)
            xk.validations.append((f"{col}{XK1}:{col}{XK2}", refs[vlist]))
    for i, (dx, sp, bp, ld, kho, ma, lot, sl, dh, mau, lsx, ng) in enumerate(DEMO_XUAT):
        r = XK1 + i
        xk.set(r, 1, C(S_DATE_IN, number=to_serial(*dx)))
        xk.set(r, 2, C(S_INPUT, sp)); xk.set(r, 3, C(S_INPUT, bp)); xk.set(r, 4, C(S_INPUT, ld))
        xk.set(r, 5, C(S_INPUT, kho)); xk.set(r, 6, C(S_INPUT, ma)); xk.set(r, 9, C(S_INPUT, lot))
        xk.set(r, 10, C(S_NUM_IN, number=sl)); xk.set(r, 11, C(S_INPUT, dh))
        xk.set(r, 12, C(S_INPUT, mau)); xk.set(r, 13, C(S_INPUT, lsx)); xk.set(r, 14, C(S_INPUT, ng))
    xk.freeze = (2, 3)
    xk.autofilter = f"A3:{col_letter(len(xk_cols))}{XK2}"

    # === 04_TonKho_Lot (1:1 voi 02_NhapKho) ===
    tk = Sheet("04_TonKho_Lot")
    tk_hdr = [
        ("Ma vat tu", S_HDR_KEY), ("Ten vat tu", S_HDR_KEY), ("DVT", S_HDR_KEY),
        ("Lot.No", S_HDR_KEY), ("HSD", S_HDR_KEY), ("Khoa Lo", S_HDR_KEY),
        ("Dong dau Lo", S_HDR_KEY), ("Tong nhap (Lo)", S_HDR_KEY),
        ("Tong xuat (Lo)", S_HDR_KEY), ("Ton theo Lo", S_HDR_KEY),
        ("So ngay toi HSD", S_HDR_KEY), ("Trang thai HSD", S_HDR_KEY),
        ("Canh bao", S_HDR_KEY),
    ]
    title(tk, "04. TON KHO CHI TIET THEO LOT.NO + HAN SU DUNG", "Tu dong tu 02_NhapKho & 03_XuatKho. 'Ton theo Lo' chi tinh o dong dau cua moi Lot (tranh trung).", len(tk_hdr))
    headers(tk, tk_hdr)
    status_f = ('IF($E{r}=\"\",\"\",IF($E{r}<TODAY(),\"Da het han\",'
                'IF($E{r}<=TODAY()+30,\"Sap het han (<=30N)\",'
                'IF($E{r}<=TODAY()+90,\"Canh bao (<=90N)\",\"Con han\"))))')
    for r in range(NK1, NK2 + 1):
        tk.set(r, 1, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$C{r})"))
        tk.set(r, 2, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$D{r})"))
        tk.set(r, 3, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$E{r})"))
        tk.set(r, 4, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$F{r})"))
        tk.set(r, 5, C(S_DATE, formula=f"IF('02_NhapKho'!$H{r}=\"\",\"\",'02_NhapKho'!$H{r})"))
        tk.set(r, 6, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$M{r})"))
        tk.set(r, 7, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$N{r})"))
        tk.set(r, 8, C(S_NUM, formula=f"IF($F{r}=\"\",\"\",SUMIF('02_NhapKho'!$M:$M,$F{r},'02_NhapKho'!$I:$I))"))
        tk.set(r, 9, C(S_NUM, formula=f"IF($F{r}=\"\",\"\",SUMIF('03_XuatKho'!$O:$O,$F{r},'03_XuatKho'!$J:$J))"))
        tk.set(r, 10, C(S_NUM, formula=f"IF($F{r}=\"\",\"\",IF($G{r}=\"x\",$H{r}-$I{r},0))"))
        tk.set(r, 11, C(S_INT, formula=f"IF($E{r}=\"\",\"\",$E{r}-TODAY())"))
        tk.set(r, 12, C(S_DATA, formula=status_f.format(r=r)))
        tk.set(r, 13, C(S_WARN, formula=(
            f"IF($G{r}<>\"x\",\"\",IF($J{r}<0,\"TON AM - kiem tra\","
            f"IF(AND($J{r}>0,$E{r}<TODAY()),\"Con ton nhung da het han\",\"\")))")))
    widths = [16, 34, 8, 20, 12, 26, 10, 14, 14, 14, 12, 18, 22]
    for ci, w in enumerate(widths, start=1):
        tk.cols.append((ci, ci, w))
    tk.freeze = (0, 3)
    tk.autofilter = f"A3:{col_letter(len(tk_hdr))}{NK2}"

    # === 05_BaoCao_XNT_Lot (1:1 voi 02_NhapKho) ===
    b5 = Sheet("05_BaoCao_XNT_Lot")
    b5_hdr = [
        ("Ma vat tu", S_HDR_KEY), ("Ten vat tu", S_HDR_KEY), ("DVT", S_HDR_KEY),
        ("Lot.No", S_HDR_KEY), ("HSD", S_HDR_KEY), ("Khoa Lo", S_HDR_KEY),
        ("Dong dau Lo", S_HDR_KEY), ("Ton dau ky", S_HDR_KEY), ("Nhap trong ky", S_HDR_KEY),
        ("Xuat trong ky", S_HDR_KEY), ("Ton cuoi ky", S_HDR_KEY), ("Trang thai HSD", S_HDR_KEY),
    ]
    title(b5, "05. BAO CAO NHAP - XUAT - TON THEO LOT (trong ky)",
          "Ky lay tu 00_HuongDan (Tu ngay/Den ngay). Chi dong dau moi Lot co so lieu.", len(b5_hdr))
    headers(b5, b5_hdr)
    for r in range(NK1, NK2 + 1):
        first = f"'02_NhapKho'!$N{r}=\"x\""
        b5.set(r, 1, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$C{r})"))
        b5.set(r, 2, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$D{r})"))
        b5.set(r, 3, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$E{r})"))
        b5.set(r, 4, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$F{r})"))
        b5.set(r, 5, C(S_DATE, formula=f"IF('02_NhapKho'!$H{r}=\"\",\"\",'02_NhapKho'!$H{r})"))
        b5.set(r, 6, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$M{r})"))
        b5.set(r, 7, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$N{r})"))
        # ton dau ky = nhap truoc from - xuat truoc from
        b5.set(r, 8, C(S_NUM, formula=(
            f"IF($G{r}<>\"x\",\"\","
            f"SUMIFS('02_NhapKho'!$I:$I,'02_NhapKho'!$M:$M,$F{r},'02_NhapKho'!$A:$A,\"<\"&{PFROM})"
            f"-SUMIFS('03_XuatKho'!$J:$J,'03_XuatKho'!$O:$O,$F{r},'03_XuatKho'!$A:$A,\"<\"&{PFROM}))")))
        b5.set(r, 9, C(S_NUM, formula=(
            f"IF($G{r}<>\"x\",\"\","
            f"SUMIFS('02_NhapKho'!$I:$I,'02_NhapKho'!$M:$M,$F{r},'02_NhapKho'!$A:$A,\">=\"&{PFROM},'02_NhapKho'!$A:$A,\"<=\"&{PTO}))")))
        b5.set(r, 10, C(S_NUM, formula=(
            f"IF($G{r}<>\"x\",\"\","
            f"SUMIFS('03_XuatKho'!$J:$J,'03_XuatKho'!$O:$O,$F{r},'03_XuatKho'!$A:$A,\">=\"&{PFROM},'03_XuatKho'!$A:$A,\"<=\"&{PTO}))")))
        b5.set(r, 11, C(S_NUM, formula=f"IF($G{r}<>\"x\",\"\",$H{r}+$I{r}-$J{r})"))
        b5.set(r, 12, C(S_DATA, formula=status_f.format(r=r)))
    for ci, w in enumerate([16, 34, 8, 20, 12, 26, 10, 14, 14, 14, 14, 18], start=1):
        b5.cols.append((ci, ci, w))
    b5.freeze = (0, 3)
    b5.autofilter = f"A3:{col_letter(len(b5_hdr))}{NK2}"

    # === 06_BaoCao_XNT_VT (1:1 voi 01_DanhMucVatTu) ===
    b6 = Sheet("06_BaoCao_XNT_VT")
    b6_hdr = [
        ("Ma vat tu", S_HDR_KEY), ("Ten vat tu", S_HDR_KEY), ("DVT", S_HDR_KEY),
        ("Ton dau ky", S_HDR_KEY), ("Nhap trong ky", S_HDR_KEY),
        ("Xuat trong ky", S_HDR_KEY), ("Ton cuoi ky", S_HDR_KEY),
    ]
    title(b6, "06. BAO CAO NHAP - XUAT - TON THEO VAT TU (trong ky)",
          "Tong hop theo Ma vat tu. Ky lay tu 00_HuongDan.", len(b6_hdr))
    headers(b6, b6_hdr)
    for r in range(DM1, DM2 + 1):
        b6.set(r, 1, C(S_DATA, formula=f"IF('01_DanhMucVatTu'!$A{r}=\"\",\"\",'01_DanhMucVatTu'!$A{r})"))
        b6.set(r, 2, C(S_DATA, formula=f"IF('01_DanhMucVatTu'!$A{r}=\"\",\"\",'01_DanhMucVatTu'!$B{r})"))
        b6.set(r, 3, C(S_DATA, formula=f"IF('01_DanhMucVatTu'!$A{r}=\"\",\"\",'01_DanhMucVatTu'!$C{r})"))
        b6.set(r, 4, C(S_NUM, formula=(
            f"IF($A{r}=\"\",\"\","
            f"SUMIFS('02_NhapKho'!$I:$I,'02_NhapKho'!$C:$C,$A{r},'02_NhapKho'!$A:$A,\"<\"&{PFROM})"
            f"-SUMIFS('03_XuatKho'!$J:$J,'03_XuatKho'!$F:$F,$A{r},'03_XuatKho'!$A:$A,\"<\"&{PFROM}))")))
        b6.set(r, 5, C(S_NUM, formula=(
            f"IF($A{r}=\"\",\"\","
            f"SUMIFS('02_NhapKho'!$I:$I,'02_NhapKho'!$C:$C,$A{r},'02_NhapKho'!$A:$A,\">=\"&{PFROM},'02_NhapKho'!$A:$A,\"<=\"&{PTO}))")))
        b6.set(r, 6, C(S_NUM, formula=(
            f"IF($A{r}=\"\",\"\","
            f"SUMIFS('03_XuatKho'!$J:$J,'03_XuatKho'!$F:$F,$A{r},'03_XuatKho'!$A:$A,\">=\"&{PFROM},'03_XuatKho'!$A:$A,\"<=\"&{PTO}))")))
        b6.set(r, 7, C(S_NUM, formula=f"IF($A{r}=\"\",\"\",$D{r}+$E{r}-$F{r})"))
    for ci, w in enumerate([16, 38, 8, 16, 16, 16, 16], start=1):
        b6.cols.append((ci, ci, w))
    b6.freeze = (0, 3)
    b6.autofilter = f"A3:{col_letter(len(b6_hdr))}{DM2}"

    # === 07_XuatFEFO (1:1 voi 02_NhapKho) ===
    fe = Sheet("07_XuatFEFO")
    fe.set(1, 1, C(S_TITLE, "07. GOI Y XUAT KHO THEO FEFO (Het han truoc - Xuat truoc) theo Lot.No"))
    fe.merges.append("A1:K1")
    fe.set(2, 1, C(S_LABEL, "Chon Ma vat tu:"))
    fe.set(2, 2, C(S_INPUT, DEMO_MAT[1][0]))  # default CAD000000003 (co 2 lot)
    fe.set(2, 3, C(S_LABEL, "So luong can xuat:"))
    fe.set(2, 4, C(S_NUM_IN, number=500))
    fe.set(2, 5, C(S_NOTE, "He thong goi y lay tu Lot co HSD som nhat truoc. Cot 'SL de xuat xuat' = phan bo theo FEFO."))
    fe.merges.append("E2:K2")
    fe.validations.append((f"B2:B2", MATLIST))
    fe_hdr = [
        ("Ma vat tu", S_HDR_KEY), ("Ten vat tu", S_HDR_KEY), ("Lot.No", S_HDR_KEY),
        ("HSD", S_HDR_KEY), ("Ton Lo hien tai", S_HDR_KEY), ("So ngay toi HSD", S_HDR_KEY),
        ("Trang thai HSD", S_HDR_KEY), ("Khoa sap xep", S_HDR_KEY),
        ("Luy ke ton truoc (FEFO)", S_HDR_KEY), ("SL de xuat xuat (FEFO)", S_HDR_KEY),
        ("Ghi chu", S_HDR_KEY),
    ]
    headers(fe, fe_hdr, row=3)
    CHM = "$B$2"   # chosen material
    QTY = "$D$2"   # qty needed
    for r in range(NK1, NK2 + 1):
        fe.set(r, 1, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$A{r})"))
        fe.set(r, 2, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$B{r})"))
        fe.set(r, 3, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$D{r})"))
        fe.set(r, 4, C(S_DATE, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$E{r})"))
        fe.set(r, 5, C(S_NUM, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$J{r})"))
        fe.set(r, 6, C(S_INT, formula=f"IF($D{r}=\"\",\"\",$D{r}-TODAY())"))
        fe.set(r, 7, C(S_DATA, formula=(
            'IF($D{r}=\"\",\"\",IF($D{r}<TODAY(),\"Da het han\",'
            'IF($D{r}<=TODAY()+30,\"Sap het han (<=30N)\",'
            'IF($D{r}<=TODAY()+90,\"Canh bao (<=90N)\",\"Con han\"))))').format(r=r)))
        # sort key only for chosen material with ton>0
        fe.set(r, 8, C(S_NUM, formula=(
            f"IF(AND($A{r}={CHM},$E{r}>0,$D{r}<>\"\"),$D{r}+ROW()/100000,\"\")")))
        fe.set(r, 9, C(S_NUM, formula=(
            f"IF($H{r}=\"\",\"\",SUMIFS($E${NK1}:$E${NK2},$A${NK1}:$A${NK2},{CHM},$H${NK1}:$H${NK2},\"<\"&$H{r}))")))
        fe.set(r, 10, C(S_NUM, formula=(
            f"IF($H{r}=\"\",\"\",MAX(0,MIN($E{r},{QTY}-$I{r})))")))
        fe.set(r, 11, C(S_WARN, formula=(
            f"IF($H{r}=\"\",\"\",IF(AND($J{r}>0,$D{r}<TODAY()),\"Lo da het han - can xu ly\",\"\"))")))
    for ci, w in enumerate([16, 32, 20, 12, 14, 12, 18, 16, 18, 18, 22], start=1):
        fe.cols.append((ci, ci, w))
    fe.freeze = (0, 3)
    fe.autofilter = f"A3:{col_letter(len(fe_hdr))}{NK2}"

    # === 08_Dashboard ===
    db = Sheet("08_Dashboard")
    db.cols = [(1, 1, 52), (2, 2, 16), (3, 3, 58)]
    title(db, "08. DASHBOARD - CANH BAO KHO", "Tong hop tu 04_TonKho_Lot va 01_DanhMucVatTu. Cap nhat theo ngay he thong (TODAY).", 3)
    tkA = f"'04_TonKho_Lot'!$A${NK1}:$A${NK2}"
    tkG = f"'04_TonKho_Lot'!$G${NK1}:$G${NK2}"
    tkJ = f"'04_TonKho_Lot'!$J${NK1}:$J${NK2}"
    tkL = f"'04_TonKho_Lot'!$L${NK1}:$L${NK2}"
    tkM = f"'04_TonKho_Lot'!$M${NK1}:$M${NK2}"

    def krow(r, label, formula, note=""):
        db.set(r, 1, C(S_KPI_LBL, label))
        db.set(r, 2, C(S_KPI_VAL, formula=formula))
        if note:
            db.set(r, 3, C(S_NOTE, note))

    def sec(r, t):
        db.set(r, 1, C(S_HDR, t)); db.set(r, 2, C(S_HDR, "Gia tri")); db.set(r, 3, C(S_HDR, "Ghi chu"))

    r = 4
    sec(r, "TONG QUAN"); r += 1
    krow(r, "Tong so vat tu khai bao", f"COUNTIF('01_DanhMucVatTu'!$A${DM1}:$A${DM2},\"?*\")"); r += 1
    krow(r, "Tong so Lot dang theo doi", f"COUNTIF({tkG},\"x\")", "Dem dong dau moi Lot"); r += 1
    krow(r, "So Lot con ton > 0", f"COUNTIFS({tkG},\"x\",{tkJ},\">0\")"); r += 1
    krow(r, "Tong ton (tat ca Lot)", f"ROUND(SUM({tkJ}),2)"); r += 1
    r += 1
    sec(r, "CANH BAO HAN SU DUNG (con ton > 0)"); r += 1
    krow(r, "So Lot DA HET HAN", f"COUNTIFS({tkL},\"Da het han\",{tkJ},\">0\")", "Can xu ly/huy"); r += 1
    krow(r, "So Lot SAP HET HAN (<=30 ngay)", f"COUNTIFS({tkL},\"Sap het han (<=30N)\",{tkJ},\">0\")", "Uu tien xuat truoc"); r += 1
    krow(r, "So Lot CANH BAO (<=90 ngay)", f"COUNTIFS({tkL},\"Canh bao (<=90N)\",{tkJ},\">0\")"); r += 1
    r += 1
    sec(r, "CANH BAO TON KHO"); r += 1
    krow(r, "So vat tu DUOI dinh muc", f"COUNTIF('01_DanhMucVatTu'!$I${DM1}:$I${DM2},\"Duoi dinh muc\")", "So sanh ton hien tai vs ton toi thieu"); r += 1
    krow(r, "So Lot bi TON AM (sai nhap/xuat)", f"COUNTIF({tkM},\"TON AM - kiem tra\")", "Kiem tra lai phieu nhap/xuat"); r += 1
    krow(r, "So Lot con ton nhung DA HET HAN", f"COUNTIF({tkM},\"Con ton nhung da het han\")"); r += 1

    sheets = [hd, dm, nk, xk, tk, b5, b6, fe, db, dl]
    return sheets


# ---------------------------------------------------------------------------
# Package
# ---------------------------------------------------------------------------

def write_xlsx(path, sheets):
    n = len(sheets)
    cts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(1, n + 1):
        cts.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    cts.append("</Types>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    )

    sheet_tags = "".join(
        f'<sheet name="{esc(s.name)}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, start=1)
    )
    wb = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{sheet_tags}</sheets><calcPr calcId="0" fullCalcOnLoad="1"/></workbook>'
    )
    style_rid = n + 1
    rels = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, n + 1)
    )
    rels += f'<Relationship Id="rId{style_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + rels + "</Relationships>"
    )

    now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>Theo doi Xuat-Nhap-Ton kho theo Lot.No va HSD</dc:title>'
        '<dc:creator>Kiro</dc:creator>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        "</cp:coreProperties>"
    )
    app = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>Kiro OOXML Writer</Application></Properties>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(cts))
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/styles.xml", styles_xml())
        z.writestr("docProps/core.xml", core)
        z.writestr("docProps/app.xml", app)
        for i, s in enumerate(sheets, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", s.to_xml())


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else "Theo_Doi_Xuat_Nhap_Ton_Lot.xlsx"
    write_xlsx(out, build())
    print(f"Da tao {out}")

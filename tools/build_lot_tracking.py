#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tạo file Excel theo dõi XUẤT - NHẬP - TỒN kho hóa chất/vật tư theo từng
Lot.No và Hạn sử dụng (HSD), phục vụ sản xuất. Xuất kho theo FEFO
(hết hạn trước - xuất trước) theo Lot.No.

Sandbox không cài được openpyxl/xlsxwriter và không có mạng, nên file .xlsx
được ghi trực tiếp ở định dạng OOXML (SpreadsheetML) chỉ bằng thư viện chuẩn
(zipfile + XML). File mở được trên Excel 2016+ và LibreOffice Calc.

Toàn bộ nội dung hiển thị bằng tiếng Việt có dấu (UTF-8).

Cấu trúc các sheet:
  00_HuongDan         - Hướng dẫn + kỳ báo cáo (Từ ngày / Đến ngày) + chú giải
  01_DanhMucVatTu     - Danh mục vật tư (mã, tên, ĐVT, định mức, tồn hiện tại)
  02_NhapKho          - Phiếu nhập kho theo Lot + HSD + NSX
  03_XuatKho          - Phiếu xuất kho / sản xuất theo Lot (theo mẫu PXK)
  04_TonKho_Lot       - Tồn kho chi tiết theo Lot.No + HSD + trạng thái HSD
  05_BaoCao_XNT_Lot   - Báo cáo Nhập-Xuất-Tồn theo Lot trong kỳ
  06_BaoCao_XNT_VT    - Báo cáo Nhập-Xuất-Tồn theo vật tư trong kỳ
  07_XuatFEFO         - Gợi ý xuất kho theo HSD + Lot.No (FEFO) + phân bổ SL
  08_Dashboard        - Cảnh báo: sắp/hết hạn, tồn âm, dưới định mức
  09_DanhMuc          - Danh sách chọn (ĐVT, nhóm, kho, lý do)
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
S_HDR = 2        # header (xanh đậm)
S_HDR_KEY = 3    # header cột tính/khóa (xanh lá)
S_DATA = 4       # data có viền
S_INPUT = 5      # ô nhập (vàng)
S_DATE_IN = 6    # ô nhập ngày (vàng)
S_DATE = 7       # ngày tính toán
S_NOTE = 8       # ghi chú nghiêng
S_SUBTITLE = 9   # dải tiêu đề phụ
S_LABEL = 10     # nhãn đậm xám
S_NUM_IN = 11    # số nhập (vàng, #,##0.00)
S_NUM = 12       # số tính toán (#,##0.00)
S_INT = 13       # số nguyên căn giữa
S_WARN = 14      # chữ đỏ đậm
S_KPI_LBL = 15   # nhãn KPI
S_KPI_VAL = 16   # giá trị KPI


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
        self.name = name          # tên sheet == tên tham chiếu trong công thức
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
# Nhãn trạng thái (dùng chung trong công thức và tiêu chí Dashboard - phải khớp)
# ---------------------------------------------------------------------------
ST_HET_HAN = "Đã hết hạn"
ST_SAP_HET = "Sắp hết hạn (<=30N)"
ST_CANH_BAO = "Cảnh báo (<=90N)"
ST_CON_HAN = "Còn hạn"
ST_TON_AM = "TỒN ÂM - kiểm tra lại"
ST_CON_TON_HET_HAN = "Còn tồn nhưng đã hết hạn"
ST_DUOI_DM = "Dưới định mức"


# ---------------------------------------------------------------------------
# Row counts
# ---------------------------------------------------------------------------
DM_N = 200      # danh mục vật tư
NK_N = 200      # nhập kho
XK_N = 300      # xuất kho

DM1, DM2 = 4, 3 + DM_N
NK1, NK2 = 4, 3 + NK_N
XK1, XK2 = 4, 3 + XK_N

# tham chiếu kỳ báo cáo
PFROM = "'00_HuongDan'!$B$5"
PTO = "'00_HuongDan'!$B$6"
MATLIST = f"'01_DanhMucVatTu'!$A${DM1}:$A${DM2}"


# ---------------------------------------------------------------------------
# Dữ liệu mẫu (từ mẫu PXK YXK25120325)
# ---------------------------------------------------------------------------
# (mã, tên, ĐVT, quy cách, nhóm, NCC, tồn tối thiểu)
DEMO_MAT = [
    ("CAS000000001", "Cao su [SSBR 1205]", "KG", "Bao 25kg", "Cao su", "Nhà cung cấp A", 100),
    ("CAD000000003", "Chất độn [Silica CA185G]", "KG", "Bao 20kg", "Chất độn", "Nhà cung cấp B", 200),
    ("CAX000000002", "Chất trợ xúc tiến và làm mềm [UF440]", "KG", "Thùng 50kg", "Chất trợ", "Nhà cung cấp B", 50),
    ("CTX000000009", "Chất xúc tiến B75 NS", "KG", "Bao 25kg", "Chất xúc tiến", "Nhà cung cấp C", 30),
    ("CAD000000001", "Chất độn [Bột nhẹ CaCO3]", "KG", "Bao 25kg", "Chất độn", "Nhà cung cấp B", 300),
    ("CBM000000001", "Màu [Đen 713]", "KG", "Thùng 20kg", "Màu", "Nhà cung cấp D", 20),
    ("DAU000000010", "Dầu TCM LIQUID 1500", "KG", "Phi 180kg", "Dầu", "Nhà cung cấp E", 50),
    ("LMC000000014", "Chất độn bột talc VL-1500B", "KG", "Bao 25kg", "Chất độn", "Nhà cung cấp B", 100),
]
# nhập: (mã, lot, ngày_nhập(y,m,d), nsx, hsd, số_lượng, ncc, số_lô_ncc, vị_trí)
DEMO_NHAP = [
    ("CAS000000001", "2606195100-015-E", (2025, 11, 5), (2025, 6, 1), (2027, 6, 1), 500, "Nhà cung cấp A", "PO-A-001", "A1-01"),
    ("CAD000000003", "20251027", (2025, 11, 10), (2025, 10, 27), (2026, 1, 15), 600, "Nhà cung cấp B", "PO-B-010", "B2-03"),
    ("CAX000000002", "L32949", (2025, 11, 12), (2025, 9, 1), (2026, 9, 1), 200, "Nhà cung cấp B", "PO-B-011", "B1-02"),
    ("CTX000000009", "20251017/01-07", (2025, 11, 15), (2025, 10, 17), (2026, 4, 17), 120, "Nhà cung cấp C", "PO-C-005", "C3-01"),
    ("CAD000000001", "2150501018-0010", (2025, 11, 18), (2025, 5, 1), (2027, 5, 1), 800, "Nhà cung cấp B", "PO-B-012", "B2-05"),
    ("CBM000000001", "2512020", (2025, 12, 1), (2025, 12, 2), (2026, 6, 1), 60, "Nhà cung cấp D", "PO-D-020", "D1-01"),
    ("DAU000000010", "25225", (2025, 12, 2), (2025, 11, 1), (2026, 11, 1), 360, "Nhà cung cấp E", "PO-E-008", "E1-02"),
    ("LMC000000014", "3320500606-1432", (2025, 12, 3), (2025, 8, 1), (2026, 2, 1), 300, "Nhà cung cấp B", "PO-B-013", "B3-04"),
    # lô thứ 2 của cùng vật tư (HSD khác) để minh họa FEFO
    ("CAD000000003", "20251215", (2025, 12, 16), (2025, 12, 15), (2026, 3, 15), 400, "Nhà cung cấp B", "PO-B-014", "B2-04"),
]
# xuất: (ngày, số_phiếu, bp_nhận, lý_do, kho, mã, lot, số_lượng, đơn_hàng, mã_màu, lệnh_sx, người)
DEMO_XUAT = [
    ((2025, 12, 19), "YXK25120325", "Phòng hóa chất", "Triển khai sản xuất", "Kho phụ liệu",
     "CAS000000001", "2606195100-015-E", 28.05, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyễn Văn A"),
    ((2025, 12, 19), "YXK25120325", "Phòng hóa chất", "Triển khai sản xuất", "Kho phụ liệu",
     "CAD000000003", "20251027", 197.14, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyễn Văn A"),
    ((2025, 12, 19), "YXK25120325", "Phòng hóa chất", "Triển khai sản xuất", "Kho phụ liệu",
     "CAX000000002", "L32949", 5.05, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyễn Văn A"),
    ((2025, 12, 19), "YXK25120325", "Phòng hóa chất", "Triển khai sản xuất", "Kho phụ liệu",
     "CTX000000009", "20251017/01-07", 1.25, "TUVI'S_RB09", "FLEXOSLIP", "LSX-1219", "Nguyễn Văn A"),
    ((2025, 12, 19), "YXK25120325", "Phòng hóa chất", "Triển khai sản xuất", "Kho phụ liệu",
     "CAD000000001", "2150501018-0010", 44.20, "TUVI'S_RB04", "Rainis", "LSX-1219", "Nguyễn Văn A"),
    ((2025, 12, 20), "YXK25122001", "Phòng hóa chất", "Cấp cho sản xuất", "Kho phụ liệu",
     "CBM000000001", "2512020", 8.56, "TUVI'S_RB04", "Rainis", "LSX-1220", "Nguyễn Văn A"),
    ((2025, 12, 20), "YXK25122001", "Phòng hóa chất", "Cấp cho sản xuất", "Kho phụ liệu",
     "LMC000000014", "3320500606-1432", 114.94, "TUVI'S_RB04", "Rainis", "LSX-1220", "Nguyễn Văn A"),
]


# ---------------------------------------------------------------------------
# Build sheets
# ---------------------------------------------------------------------------

def build():
    # === 09_DanhMuc (danh sách chọn) ===
    dl = Sheet("09_DanhMuc")
    lists = [
        ("Đơn vị tính", ["KG", "Lít", "Mét", "M2", "Cái", "Bao", "Thùng", "Phi", "Can", "Cuộn"]),
        ("Nhóm vật tư", ["Cao su", "Chất độn", "Chất trợ", "Chất xúc tiến", "Chất phòng lão",
                          "Màu", "Dầu", "Hóa chất", "Phụ gia", "Khác"]),
        ("Kho", ["Kho phụ liệu", "Kho hóa chất", "Kho nguyên liệu", "Kho thành phẩm"]),
        ("Lý do xuất", ["Triển khai sản xuất", "Cấp cho sản xuất", "Xuất trả nhà cung cấp",
                         "Xuất hủy / hết hạn", "Xuất mẫu / thử nghiệm", "Điều chuyển kho"]),
    ]
    dl.set(1, 1, C(S_TITLE, "Danh sách chọn (không xóa)"))
    dl.merges.append(f"A1:{col_letter(len(lists))}1")
    refs = {}
    for ci, (name, vals) in enumerate(lists, start=1):
        dl.set(2, ci, C(S_HDR, name))
        for ri, v in enumerate(vals, start=3):
            dl.set(ri, ci, C(S_DATA, v))
        col = col_letter(ci)
        refs[name] = f"'09_DanhMuc'!${col}$3:${col}${2 + len(vals)}"
        dl.cols.append((ci, ci, 24))

    # === 00_HuongDan ===
    hd = Sheet("00_HuongDan")
    hd.cols = [(1, 1, 26), (2, 2, 30), (3, 3, 78)]
    title(hd, "SỔ THEO DÕI XUẤT - NHẬP - TỒN KHO THEO LOT.NO & HẠN SỬ DỤNG",
          "Theo dõi xuyên suốt: Nhập kho → Xuất kho/Sản xuất → Tồn kho. Báo cáo Nhập-Xuất-Tồn chi tiết theo Lot và HSD. Xuất theo FEFO.", 3)
    hd.set(4, 1, C(S_SUBTITLE, "KỲ BÁO CÁO"))
    hd.merges.append("A4:C4")
    hd.set(5, 1, C(S_LABEL, "Từ ngày"))
    hd.set(5, 2, C(S_DATE_IN, number=to_serial(2025, 12, 1)))
    hd.set(6, 1, C(S_LABEL, "Đến ngày"))
    hd.set(6, 2, C(S_DATE_IN, number=to_serial(2025, 12, 31)))
    hd.set(5, 3, C(S_NOTE, "Dùng cho các báo cáo 05 & 06 (Tồn đầu kỳ / Nhập trong kỳ / Xuất trong kỳ / Tồn cuối kỳ)."))

    guide = [
        ("HƯỚNG DẪN NHANH", S_SUBTITLE),
        ("1. Khai báo vật tư ở sheet 01_DanhMucVatTu (Mã vật tư là duy nhất - dùng làm khóa).", S_NOTE),
        ("2. Mỗi lần nhập hàng ghi 1 dòng ở 02_NhapKho: chọn Mã vật tư, nhập Lot.No, HSD, NSX, số lượng.", S_NOTE),
        ("    → Tên vật tư, ĐVT, Khóa Lô tự động điền. 'Dòng đầu của Lô' đánh dấu lần đầu xuất hiện của Lot.", S_NOTE),
        ("3. Mỗi lần xuất kho / cấp sản xuất ghi 1 dòng ở 03_XuatKho theo đúng Lot.No đã nhập.", S_NOTE),
        ("4. 04_TonKho_Lot tự tính Tồn theo từng Lô + HSD + trạng thái (Còn hạn / Cảnh báo / Sắp hết hạn / Đã hết hạn).", S_NOTE),
        ("5. 05 & 06 là báo cáo Nhập-Xuất-Tồn theo kỳ (đặt Từ ngày / Đến ngày ở trên).", S_NOTE),
        ("6. 07_XuatFEFO: chọn Mã vật tư + số lượng cần xuất → hệ thống gợi ý lấy từ Lô nào trước (HSD sớm nhất).", S_NOTE),
        ("7. 08_Dashboard: tổng hợp cảnh báo hết hạn, tồn âm, tồn dưới định mức.", S_NOTE),
        ("", S_NOTE),
        ("CHÚ GIẢI MÀU:", S_SUBTITLE),
    ]
    r = 8
    for txt, st in guide:
        hd.set(r, 1, C(st, txt))
        hd.merges.append(f"A{r}:C{r}")
        r += 1
    for st, txt in [(S_INPUT, "Ô nhập liệu (màu vàng) - người dùng điền"),
                    (S_DATA, "Ô kết quả tự động (công thức) - không sửa"),
                    (S_HDR, "Tiêu đề cột bắt buộc"),
                    (S_HDR_KEY, "Tiêu đề cột khóa / tự động")]:
        hd.set(r, 1, C(st, "Mẫu"))
        hd.set(r, 2, C(S_NOTE, txt))
        hd.merges.append(f"B{r}:C{r}")
        r += 1

    # === 01_DanhMucVatTu ===
    dm = Sheet("01_DanhMucVatTu")
    dm_cols = [
        ("Mã vật tư", S_HDR_KEY, None, S_INPUT),
        ("Tên vật tư", S_HDR, None, S_INPUT),
        ("ĐVT", S_HDR, "Đơn vị tính", S_INPUT),
        ("Quy cách", S_HDR, None, S_INPUT),
        ("Nhóm vật tư", S_HDR, "Nhóm vật tư", S_INPUT),
        ("Nhà cung cấp", S_HDR, None, S_INPUT),
        ("Tồn tối thiểu (định mức)", S_HDR, None, S_NUM_IN),
        ("Tồn hiện tại (tự động)", S_HDR_KEY, None, None),
        ("Trạng thái tồn (tự động)", S_HDR_KEY, None, None),
        ("Ghi chú", S_HDR, None, S_INPUT),
    ]
    title(dm, "01. DANH MỤC VẬT TƯ / HÓA CHẤT", "Khai báo 1 lần. Mã vật tư duy nhất. Tồn hiện tại = tổng tồn các Lô.", len(dm_cols))
    headers(dm, [(t, s) for (t, s, _, _) in dm_cols])
    for ci, (_, _, vlist, instyle) in enumerate(dm_cols, start=1):
        dm.cols.append((ci, ci, 16 if ci != 2 else 40))
        for r in range(DM1, DM2 + 1):
            if ci == 8:  # tồn hiện tại
                dm.set(r, ci, C(S_NUM, formula=f"IF($A{r}=\"\",\"\",SUMIF('04_TonKho_Lot'!$A:$A,$A{r},'04_TonKho_Lot'!$J:$J))"))
            elif ci == 9:  # trạng thái tồn
                dm.set(r, ci, C(S_DATA, formula=f"IF($A{r}=\"\",\"\",IF(AND($G{r}<>\"\",$H{r}<$G{r}),\"{ST_DUOI_DM}\",\"OK\"))"))
            else:
                dm.set(r, ci, C(instyle, None))
        if vlist:
            col = col_letter(ci)
            dm.validations.append((f"{col}{DM1}:{col}{DM2}", refs[vlist]))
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
        ("Ngày nhập", S_HDR, None, S_DATE_IN),
        ("Số phiếu nhập", S_HDR, None, S_INPUT),
        ("Mã vật tư", S_HDR, "MAT", S_INPUT),
        ("Tên vật tư (tự động)", S_HDR_KEY, None, None),
        ("ĐVT (tự động)", S_HDR_KEY, None, None),
        ("Lot.No", S_HDR, None, S_INPUT),
        ("NSX", S_HDR, None, S_DATE_IN),
        ("HSD", S_HDR, None, S_DATE_IN),
        ("Số lượng nhập", S_HDR, None, S_NUM_IN),
        ("Nhà cung cấp", S_HDR, None, S_INPUT),
        ("Số lô NCC / Chứng từ", S_HDR, None, S_INPUT),
        ("Vị trí kho", S_HDR, None, S_INPUT),
        ("Khóa Lô (tự động)", S_HDR_KEY, None, None),
        ("Dòng đầu của Lô (tự động)", S_HDR_KEY, None, None),
    ]
    title(nk, "02. PHIẾU NHẬP KHO (theo Lot.No + HSD)", "Mỗi dòng = 1 lần nhập 1 Lô. Khóa Lô = Mã vật tư + Lot.No.", len(nk_cols))
    headers(nk, [(t, s) for (t, s, _, _) in nk_cols])
    for ci, (_, _, vlist, instyle) in enumerate(nk_cols, start=1):
        nk.cols.append((ci, ci, 18 if ci != 4 else 36))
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
        ("Ngày xuất", S_HDR, None, S_DATE_IN),
        ("Số phiếu (YXK)", S_HDR, None, S_INPUT),
        ("Bộ phận nhận", S_HDR, None, S_INPUT),
        ("Lý do / Diễn giải", S_HDR, "Lý do xuất", S_INPUT),
        ("Kho xuất", S_HDR, "Kho", S_INPUT),
        ("Mã vật tư", S_HDR, "MAT", S_INPUT),
        ("Tên vật tư (tự động)", S_HDR_KEY, None, None),
        ("ĐVT (tự động)", S_HDR_KEY, None, None),
        ("Lot.No", S_HDR, None, S_INPUT),
        ("Số lượng xuất", S_HDR, None, S_NUM_IN),
        ("Đơn hàng / Mã hàng", S_HDR, None, S_INPUT),
        ("Mã màu", S_HDR, None, S_INPUT),
        ("Lệnh SX / WO", S_HDR, None, S_INPUT),
        ("Người xuất", S_HDR, None, S_INPUT),
        ("Khóa Lô (tự động)", S_HDR_KEY, None, None),
    ]
    title(xk, "03. PHIẾU XUẤT KHO / CẤP SẢN XUẤT (theo Lot.No)", "Mỗi dòng = 1 dòng vật tư trên phiếu xuất. Xuất đúng Lot.No đã nhập.", len(xk_cols))
    headers(xk, [(t, s) for (t, s, _, _) in xk_cols])
    for ci, (_, _, vlist, instyle) in enumerate(xk_cols, start=1):
        xk.cols.append((ci, ci, 18 if ci != 7 else 36))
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

    # === 04_TonKho_Lot (1:1 với 02_NhapKho) ===
    tk = Sheet("04_TonKho_Lot")
    tk_hdr = [
        ("Mã vật tư", S_HDR_KEY), ("Tên vật tư", S_HDR_KEY), ("ĐVT", S_HDR_KEY),
        ("Lot.No", S_HDR_KEY), ("HSD", S_HDR_KEY), ("Khóa Lô", S_HDR_KEY),
        ("Dòng đầu Lô", S_HDR_KEY), ("Tổng nhập (Lô)", S_HDR_KEY),
        ("Tổng xuất (Lô)", S_HDR_KEY), ("Tồn theo Lô", S_HDR_KEY),
        ("Số ngày tới HSD", S_HDR_KEY), ("Trạng thái HSD", S_HDR_KEY),
        ("Cảnh báo", S_HDR_KEY),
    ]
    title(tk, "04. TỒN KHO CHI TIẾT THEO LOT.NO + HẠN SỬ DỤNG", "Tự động từ 02_NhapKho & 03_XuatKho. 'Tồn theo Lô' chỉ tính ở dòng đầu của mỗi Lô (tránh trùng).", len(tk_hdr))
    headers(tk, tk_hdr)
    status_f = ('IF($E{r}="","",IF($E{r}<TODAY(),"' + ST_HET_HAN + '",'
                'IF($E{r}<=TODAY()+30,"' + ST_SAP_HET + '",'
                'IF($E{r}<=TODAY()+90,"' + ST_CANH_BAO + '","' + ST_CON_HAN + '"))))')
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
            f"IF($G{r}<>\"x\",\"\",IF($J{r}<0,\"{ST_TON_AM}\","
            f"IF(AND($J{r}>0,$E{r}<TODAY()),\"{ST_CON_TON_HET_HAN}\",\"\")))")))
    widths = [16, 36, 8, 20, 12, 26, 10, 14, 14, 14, 12, 20, 24]
    for ci, w in enumerate(widths, start=1):
        tk.cols.append((ci, ci, w))
    tk.freeze = (0, 3)
    tk.autofilter = f"A3:{col_letter(len(tk_hdr))}{NK2}"

    # === 05_BaoCao_XNT_Lot (1:1 với 02_NhapKho) ===
    b5 = Sheet("05_BaoCao_XNT_Lot")
    b5_hdr = [
        ("Mã vật tư", S_HDR_KEY), ("Tên vật tư", S_HDR_KEY), ("ĐVT", S_HDR_KEY),
        ("Lot.No", S_HDR_KEY), ("HSD", S_HDR_KEY), ("Khóa Lô", S_HDR_KEY),
        ("Dòng đầu Lô", S_HDR_KEY), ("Tồn đầu kỳ", S_HDR_KEY), ("Nhập trong kỳ", S_HDR_KEY),
        ("Xuất trong kỳ", S_HDR_KEY), ("Tồn cuối kỳ", S_HDR_KEY), ("Trạng thái HSD", S_HDR_KEY),
    ]
    title(b5, "05. BÁO CÁO NHẬP - XUẤT - TỒN THEO LOT (trong kỳ)",
          "Kỳ lấy từ 00_HuongDan (Từ ngày / Đến ngày). Chỉ dòng đầu mỗi Lô có số liệu.", len(b5_hdr))
    headers(b5, b5_hdr)
    for r in range(NK1, NK2 + 1):
        b5.set(r, 1, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$C{r})"))
        b5.set(r, 2, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$D{r})"))
        b5.set(r, 3, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$E{r})"))
        b5.set(r, 4, C(S_DATA, formula=f"IF('02_NhapKho'!$C{r}=\"\",\"\",'02_NhapKho'!$F{r})"))
        b5.set(r, 5, C(S_DATE, formula=f"IF('02_NhapKho'!$H{r}=\"\",\"\",'02_NhapKho'!$H{r})"))
        b5.set(r, 6, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$M{r})"))
        b5.set(r, 7, C(S_DATA, formula=f"IF('02_NhapKho'!$M{r}=\"\",\"\",'02_NhapKho'!$N{r})"))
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
    for ci, w in enumerate([16, 36, 8, 20, 12, 26, 10, 14, 14, 14, 14, 20], start=1):
        b5.cols.append((ci, ci, w))
    b5.freeze = (0, 3)
    b5.autofilter = f"A3:{col_letter(len(b5_hdr))}{NK2}"

    # === 06_BaoCao_XNT_VT (1:1 với 01_DanhMucVatTu) ===
    b6 = Sheet("06_BaoCao_XNT_VT")
    b6_hdr = [
        ("Mã vật tư", S_HDR_KEY), ("Tên vật tư", S_HDR_KEY), ("ĐVT", S_HDR_KEY),
        ("Tồn đầu kỳ", S_HDR_KEY), ("Nhập trong kỳ", S_HDR_KEY),
        ("Xuất trong kỳ", S_HDR_KEY), ("Tồn cuối kỳ", S_HDR_KEY),
    ]
    title(b6, "06. BÁO CÁO NHẬP - XUẤT - TỒN THEO VẬT TƯ (trong kỳ)",
          "Tổng hợp theo Mã vật tư. Kỳ lấy từ 00_HuongDan.", len(b6_hdr))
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
    for ci, w in enumerate([16, 40, 8, 16, 16, 16, 16], start=1):
        b6.cols.append((ci, ci, w))
    b6.freeze = (0, 3)
    b6.autofilter = f"A3:{col_letter(len(b6_hdr))}{DM2}"

    # === 07_XuatFEFO (1:1 với 02_NhapKho) ===
    fe = Sheet("07_XuatFEFO")
    fe.set(1, 1, C(S_TITLE, "07. GỢI Ý XUẤT KHO THEO FEFO (Hết hạn trước - Xuất trước) theo Lot.No"))
    fe.merges.append("A1:K1")
    fe.set(2, 1, C(S_LABEL, "Chọn Mã vật tư:"))
    fe.set(2, 2, C(S_INPUT, DEMO_MAT[1][0]))  # mặc định CAD000000003 (có 2 lô)
    fe.set(2, 3, C(S_LABEL, "Số lượng cần xuất:"))
    fe.set(2, 4, C(S_NUM_IN, number=500))
    fe.set(2, 5, C(S_NOTE, "Hệ thống gợi ý lấy từ Lô có HSD sớm nhất trước. Cột 'SL đề xuất xuất' = phân bổ theo FEFO."))
    fe.merges.append("E2:K2")
    fe.validations.append(("B2:B2", MATLIST))
    fe_hdr = [
        ("Mã vật tư", S_HDR_KEY), ("Tên vật tư", S_HDR_KEY), ("Lot.No", S_HDR_KEY),
        ("HSD", S_HDR_KEY), ("Tồn Lô hiện tại", S_HDR_KEY), ("Số ngày tới HSD", S_HDR_KEY),
        ("Trạng thái HSD", S_HDR_KEY), ("Khóa sắp xếp", S_HDR_KEY),
        ("Lũy kế tồn trước (FEFO)", S_HDR_KEY), ("SL đề xuất xuất (FEFO)", S_HDR_KEY),
        ("Ghi chú", S_HDR_KEY),
    ]
    headers(fe, fe_hdr, row=3)
    CHM = "$B$2"   # mã vật tư đã chọn
    QTY = "$D$2"   # số lượng cần xuất
    fefo_status = ('IF($D{r}="","",IF($D{r}<TODAY(),"' + ST_HET_HAN + '",'
                   'IF($D{r}<=TODAY()+30,"' + ST_SAP_HET + '",'
                   'IF($D{r}<=TODAY()+90,"' + ST_CANH_BAO + '","' + ST_CON_HAN + '"))))')
    for r in range(NK1, NK2 + 1):
        fe.set(r, 1, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$A{r})"))
        fe.set(r, 2, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$B{r})"))
        fe.set(r, 3, C(S_DATA, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$D{r})"))
        fe.set(r, 4, C(S_DATE, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$E{r})"))
        fe.set(r, 5, C(S_NUM, formula=f"IF('04_TonKho_Lot'!$A{r}=\"\",\"\",'04_TonKho_Lot'!$J{r})"))
        fe.set(r, 6, C(S_INT, formula=f"IF($D{r}=\"\",\"\",$D{r}-TODAY())"))
        fe.set(r, 7, C(S_DATA, formula=fefo_status.format(r=r)))
        fe.set(r, 8, C(S_NUM, formula=(
            f"IF(AND($A{r}={CHM},$E{r}>0,$D{r}<>\"\"),$D{r}+ROW()/100000,\"\")")))
        fe.set(r, 9, C(S_NUM, formula=(
            f"IF($H{r}=\"\",\"\",SUMIFS($E${NK1}:$E${NK2},$A${NK1}:$A${NK2},{CHM},$H${NK1}:$H${NK2},\"<\"&$H{r}))")))
        fe.set(r, 10, C(S_NUM, formula=(
            f"IF($H{r}=\"\",\"\",MAX(0,MIN($E{r},{QTY}-$I{r})))")))
        fe.set(r, 11, C(S_WARN, formula=(
            f"IF($H{r}=\"\",\"\",IF(AND($J{r}>0,$D{r}<TODAY()),\"Lô đã hết hạn - cần xử lý\",\"\"))")))
    for ci, w in enumerate([16, 34, 20, 12, 14, 14, 20, 16, 20, 20, 24], start=1):
        fe.cols.append((ci, ci, w))
    fe.freeze = (0, 3)
    fe.autofilter = f"A3:{col_letter(len(fe_hdr))}{NK2}"

    # === 08_Dashboard ===
    db = Sheet("08_Dashboard")
    db.cols = [(1, 1, 54), (2, 2, 16), (3, 3, 60)]
    title(db, "08. DASHBOARD - CẢNH BÁO KHO", "Tổng hợp từ 04_TonKho_Lot và 01_DanhMucVatTu. Cập nhật theo ngày hệ thống (TODAY).", 3)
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
        db.set(r, 1, C(S_HDR, t)); db.set(r, 2, C(S_HDR, "Giá trị")); db.set(r, 3, C(S_HDR, "Ghi chú"))

    r = 4
    sec(r, "TỔNG QUAN"); r += 1
    krow(r, "Tổng số vật tư khai báo", f"COUNTIF('01_DanhMucVatTu'!$A${DM1}:$A${DM2},\"?*\")"); r += 1
    krow(r, "Tổng số Lô đang theo dõi", f"COUNTIF({tkG},\"x\")", "Đếm dòng đầu mỗi Lô"); r += 1
    krow(r, "Số Lô còn tồn > 0", f"COUNTIFS({tkG},\"x\",{tkJ},\">0\")"); r += 1
    krow(r, "Tổng tồn (tất cả Lô)", f"ROUND(SUM({tkJ}),2)"); r += 1
    r += 1
    sec(r, "CẢNH BÁO HẠN SỬ DỤNG (còn tồn > 0)"); r += 1
    krow(r, "Số Lô ĐÃ HẾT HẠN", f"COUNTIFS({tkL},\"{ST_HET_HAN}\",{tkJ},\">0\")", "Cần xử lý / hủy"); r += 1
    krow(r, "Số Lô SẮP HẾT HẠN (≤30 ngày)", f"COUNTIFS({tkL},\"{ST_SAP_HET}\",{tkJ},\">0\")", "Ưu tiên xuất trước"); r += 1
    krow(r, "Số Lô CẢNH BÁO (≤90 ngày)", f"COUNTIFS({tkL},\"{ST_CANH_BAO}\",{tkJ},\">0\")"); r += 1
    r += 1
    sec(r, "CẢNH BÁO TỒN KHO"); r += 1
    krow(r, "Số vật tư DƯỚI định mức", f"COUNTIF('01_DanhMucVatTu'!$I${DM1}:$I${DM2},\"{ST_DUOI_DM}\")", "So sánh tồn hiện tại với tồn tối thiểu"); r += 1
    krow(r, "Số Lô bị TỒN ÂM (sai nhập/xuất)", f"COUNTIF({tkM},\"{ST_TON_AM}\")", "Kiểm tra lại phiếu nhập / xuất"); r += 1
    krow(r, "Số Lô còn tồn nhưng ĐÃ HẾT HẠN", f"COUNTIF({tkM},\"{ST_CON_TON_HET_HAN}\")"); r += 1

    return [hd, dm, nk, xk, tk, b5, b6, fe, db, dl]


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
        '<dc:title>Theo dõi Xuất-Nhập-Tồn kho theo Lot.No và HSD</dc:title>'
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
    print(f"Đã tạo {out}")

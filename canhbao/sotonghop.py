"""Sổ tổng hợp: 1 file Excel, sheet đầu là Tổng hợp (bấm mã chuyên đề để nhảy sang sheet chi tiết),
mỗi chuyên đề 1 sheet viết cho bác sĩ, điều dưỡng, KTV đọc và giải trình.
"""
import collections
import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from . import giaithich
from .luat import ma, so, ten, tg

XANH_DAM = "1F4E78"
NEN = {"hs": "DDEBF7", "cp": "E2EFDA", "cb": "FCE4D6", "gt": "EDE4F5", "kh": "FFF2CC"}
DAM = {"hs": "1F4E78", "cp": "375623", "cb": "C00000", "gt": "7030A0", "kh": "BF8F00"}
MAU_NHOM = {"Tự động": "F8CBAD", "Cần xem": "FFE699", "Nhắc": "BDD7EE"}
SOC = PatternFill("solid", fgColor="F2F2F2")
VIEN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
TIEN = "#,##0"
NGAY = "dd/mm/yyyy hh:mm"

LOAI_KCB = {"01": "Khám bệnh", "02": "Ngoại trú", "03": "Nội trú", "04": "Nội trú ban ngày",
            "1": "Khám bệnh", "2": "Ngoại trú", "3": "Nội trú", "4": "Nội trú ban ngày"}
NHOM_CP = {"1": "Xét nghiệm", "2": "Chẩn đoán hình ảnh", "3": "Thăm dò chức năng", "4": "Thuốc trong danh mục",
           "5": "Thuốc ngoài danh mục", "6": "Thuốc thanh toán theo tỷ lệ", "7": "Máu / vận chuyển máu",
           "8": "Phẫu thuật", "9": "DVKT thanh toán theo tỷ lệ", "10": "Vật tư y tế", "11": "VTYT thanh toán theo tỷ lệ",
           "12": "Vận chuyển", "13": "Khám bệnh", "14": "Giường ban ngày", "15": "Giường nội trú", "16": "Giường lưu",
           "17": "Chế phẩm máu", "18": "Thủ thuật"}
GIOI = {"1": "Nam", "2": "Nữ"}

CACH_XU_LY = {
    "Tự động": "Lỗi thống kê, khai báo: BHXH kết luận ngay trên dữ liệu điện tử. Sửa trên HIS rồi xuất lại XML trước khi gửi cổng giám định.",
    "Cần xem": "Phụ thuộc chỉ định, bệnh án: khoa đối chiếu bệnh án. Có chỉ định hợp lý thì ghi nội dung giải trình và chuẩn bị "
               "bản sao bệnh án, phiếu PT/hội chẩn. Không có thì báo KHTH sửa dữ liệu.",
    "Nhắc": "Lỗi quy trình mà XML không thể hiện: kiểm tra giấy tờ. Không tính vào tổng tiền.",
}


def _t(s):
    return tg(s) if s else None


def _khoa(ten_khoa, ma_k):
    if not ma_k:
        return ""
    return "; ".join(ten_khoa.get(k.strip(), k.strip()) for k in str(ma_k).split(";") if k.strip())


def ten_sheet(ma_cd, da_dung):
    s = re.sub(r"[\[\]:*?/\\']", "_", str(ma_cd))[:31] or "CD"
    goc, i = s, 2
    while s.lower() in da_dung:
        s = f"{goc[:28]}_{i}"
        i += 1
    da_dung.add(s.lower())
    return s


def _link(cell, sheet, text=None):
    if text is not None:
        cell.value = text
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=str(cell.value))
    cell.font = Font(color="0563C1", underline="single", bold=cell.font.bold)


def _tieu_de(ws, row, cols, fill=XANH_DAM, cao=32):
    for i, v in enumerate(cols, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = VIEN
    ws.row_dimensions[row].height = cao


def _pttt_dot(dv, lk):
    out = []
    for x in dv.get(lk, []) if dv else []:
        if x.get("MA_NHOM") in ("8", "18"):
            d = tg(x.get("NGAY_YL"))
            s = f"{d:%d/%m} {x.get('TEN_DICH_VU') or ''}" if d else (x.get("TEN_DICH_VU") or "")
            if s not in out:
                out.append(s)
    s = "; ".join(out)
    return (s[:300] + "…") if len(s) > 300 else (s or None)


# ------------------------------------------------------------------ cột sheet chuyên đề
def _ten_nv(nv, ma_):
    if not ma_:
        return None
    return "; ".join((nv.get(x.strip()) or ("?",))[0] for x in str(ma_).split(";") if x.strip()) or None


def _tien_tru(c, nhom):
    r = c["dong"] or {}
    tt = so(r.get("THANH_TIEN_BH") or r.get("THANH_TIEN_BV")) if r else 0
    g = c["giam_tru"] or 0
    if not g:
        return "Chỉ nhắc, không tính tiền" if nhom == "Nhắc" else "Chưa tính được tiền (xem đầu sheet)"
    f = lambda x: f"{x:,.0f}".replace(",", ".")
    if tt and g > tt * 1.01:
        return f"Trừ {f(g)} đ, tính gộp dòng này với chi phí đi kèm (xem cột 'Vì sao')"
    if tt and g >= tt * 0.99:
        return f"Trừ toàn bộ dòng: {f(g)} đ"
    return f"Trừ một phần: {f(g)} đ / {f(tt)} đ" if tt else f"Trừ {f(g)} đ"


def _cot(ten_khoa, dv, nv=None, nhom=""):
    nv = nv or {}
    """(nhóm cột, tiêu đề, hàm(h, r, c), độ rộng, định dạng)."""
    def r_(k):
        return lambda h, r, c: r.get(k) or None

    def h_(k):
        return lambda h, r, c: h.get(k) or None

    def n_(f):
        def g(h, r, c):
            v = f(h, r, c)
            return so(v) if v not in (None, "") else None
        return g

    return [
        ("hs", "Khoa chỉ định", lambda h, r, c: _khoa(ten_khoa, r.get("MA_KHOA") or h.get("MA_KHOA")), 22, None),
        ("hs", "Họ tên người bệnh", h_("HO_TEN"), 22, None),
        ("hs", "Năm sinh", lambda h, r, c: (h.get("NGAY_SINH") or "")[:4] or None, 7, None),
        ("hs", "Giới", lambda h, r, c: GIOI.get(str(h.get("GIOI_TINH")), None), 6, None),
        ("hs", "Mã BN", h_("MA_BN"), 11, None),
        ("hs", "Mã thẻ BHYT", h_("MA_THE_BHYT"), 17, None),
        ("hs", "Loại KCB", lambda h, r, c: LOAI_KCB.get(str(h.get("MA_LOAI_KCB")), h.get("MA_LOAI_KCB")), 11, None),
        ("hs", "Ngày vào", lambda h, r, c: _t(h.get("NGAY_VAO")), 15, NGAY),
        ("hs", "Ngày ra", lambda h, r, c: _t(h.get("NGAY_RA")), 15, NGAY),
        ("hs", "Số ngày ĐT (HIS ghi)", n_(h_("SO_NGAY_DTRI")), 8, "0"),
        ("hs", "Mã bệnh chính", h_("MA_BENH_CHINH"), 9, None),
        ("hs", "Mã bệnh kèm", h_("MA_BENH_KT"), 14, None),
        ("hs", "Chẩn đoán ra viện", h_("CHAN_DOAN_RV"), 34, None),
        ("hs", "Khoa ra viện", lambda h, r, c: _khoa(ten_khoa, h.get("MA_KHOA")), 18, None),
        ("hs", "Mã LK (đợt điều trị)", h_("MA_LK"), 16, None),
        ("cp", "Ngày y lệnh", lambda h, r, c: _t(r.get("NGAY_YL")), 15, NGAY),
        ("cp", "Tên BS chỉ định", lambda h, r, c: _ten_nv(nv, r.get("MA_BAC_SI")), 20, None),
        ("cp", "Mã BS chỉ định", r_("MA_BAC_SI"), 16, None),
        ("cp", "Nhóm chi phí", lambda h, r, c: NHOM_CP.get(str(r.get("MA_NHOM")), r.get("MA_NHOM")) if r else None, 15, None),
        ("cp", "Mã chi phí", lambda h, r, c: ma(r) or None if r else None, 15, None),
        ("cp", "Tên dịch vụ / thuốc / vật tư", lambda h, r, c: ten(r) or None if r else None, 38, None),
        ("cp", "ĐVT", r_("DON_VI_TINH"), 7, None),
        ("cp", "Số lượng", n_(r_("SO_LUONG")), 7, "#,##0.##"),
        ("cp", "Đơn giá BH", n_(lambda h, r, c: r.get("DON_GIA_BH") or r.get("DON_GIA")), 11, TIEN),
        ("cp", "Thành tiền BH", n_(r_("THANH_TIEN_BH")), 12, TIEN),
        ("cp", "Quỹ BHYT trả (dòng này)", n_(r_("T_BHTT")), 12, TIEN),
        ("cp", "Mức hưởng (%)", n_(r_("MUC_HUONG")), 7, "0"),
        ("cp", "Ngày thực hiện / kết quả", lambda h, r, c: _t(r.get("NGAY_TH_YL") or r.get("NGAY_KQ")), 15, NGAY),
        ("cp", "Tên người thực hiện", lambda h, r, c: _ten_nv(nv, r.get("NGUOI_THUC_HIEN")), 20, None),
        ("cp", "Mã người thực hiện", r_("NGUOI_THUC_HIEN"), 16, None),
        ("cp", "Mã máy", r_("MA_MAY"), 12, None),
        ("cb", "Vì sao dòng này bị cảnh báo", lambda h, r, c: c["ghi_chu"] or None, 50, None),
        ("cb", "Bị trừ bao nhiêu", lambda h, r, c: _tien_tru(c, nhom), 22, None),
        ("cb", "Hướng giải trình", lambda h, r, c: c["them"].get("Danh_dau") or None, 22, None),
        ("cb", "Ước trừ (tổng chi)", lambda h, r, c: c["giam_tru"] or 0, 12, TIEN),
        ("cb", "Ước trừ BHTT", lambda h, r, c: c["giam_tru_bh"] or 0, 12, TIEN),
        ("cb", "PTTT trong đợt", lambda h, r, c: _pttt_dot(dv, h.get("MA_LK")), 40, None),
    ]


# ---- cột riêng theo chuyên đề: chỉ hiện ở chuyên đề cần, các chuyên đề khác bỏ đi cho gọn
CD_MA_MAY = {"CD.MAY", "XN.SC.0026", "CD.SQ.0002"}
CD_SO_NGAY = {"KT221", "TG.AG.0002", "TG.KH.0001", "TG.SC.0001", "DV.TK.0003"}
CD_PTTT_DOT = {"XN.KH.0002", "XN.TK.0007", "VT.SQ.0005", "VT.SQ.0002", "TH.CC.0002", "TG.AG.0002", "DV.SQ.0001",
               "KT01_19", "KT08", "PT.TK.0002", "NV.TK.0001", "DL.SQ.0008", "TH.CC.0005"}
CD_NGUOI_TH = ("DL.", "NV.", "PT.", "KT08")  # chuyên đề về người thực hiện / PTTT: giữ tên, mã người thực hiện
# cột phụ từ luật (tên theo cột file BHXH) -> tên dễ đọc; None = không hiện ở file tổng hợp
TEN_COT_THEM = {
    "Ten_CP_lien_quan": "Chi phí đi kèm (lý do trừ)", "Ngay_YL_lien_quan": "Ngày YL chi phí đi kèm",
    "Khoang_cach": "Khoảng cách với lần trước", "Ngay_YL_dot_truoc": "Ngày YL lần trước",
    "CP_TD": "Giá BHXH áp", "Don_gia_TD": "Đơn giá BHXH trả", "Don_gia_thamdinh": "Đơn giá BHXH trả",
    "So_luong_tham_dinh": "Tỷ lệ BHXH trả", "PTTT_chinh": "PTTT chính (trả 100%)",
    "Triglycerid_mmol_L": "Triglycerid (mmol/L)", "Loai": "Phân loại",
    "Don_gia_gay_te": "Giá gây tê phê duyệt", "Ghi_chu_gay_te": "Ghi chú giá gây tê",
    "Tien_rui_ro_neu_khong_sua": "Tiền bị đưa vào DS nếu không sửa", "Danh_dau_tru": "BHXH đánh dấu",
    "Chuc_danh_NVYT": "Chức danh người chỉ định", "Pham_vi_CM": "Phạm vi chuyên môn",
    "So_ngay_tho_may_O2": "Tổng ngày thở máy + oxy", "So_ngay_toi_da": "Số ngày tối đa (theo giường)",
    "So_luong_tru_DVT": "Số giờ bị trừ", "So_luong_tru_Ngay": "Số ngày bị trừ",
    "So_luong_tru": "Số lượng bị trừ", "So_luong_Giamtru": "Số lượng bị trừ",
    "TS_XN_trong_Ngay YL": "Số XN trong ngày", "TS_tui_mau_trong_Ngay YL": "Số túi máu trong ngày",
    "Tongso_XN_trong_Dot DT": "Số XN cả đợt", "Tongso_tui_mau_trong_Dot DT": "Số túi máu cả đợt",
    "Tong_SL_trong Ngay YL": "Tổng SL trong ngày", "Giảm trư": "Mức trừ phim", "Ghi chú": "Ghi chú mức trừ",
    "Ten_DVKT_kem": "DVKT đi kèm", "Ghi_chu_TT22": "Ghi chú TT 22",
    "SL_TD_Saingay_Truoc PT": "Số ngày giường trước PT", "SL_TD_Saingay_Sau PT_Tungay11d": "Số ngày giường từ ngày 11 sau PT",
    "Phan_loai_ngay_vao": "Phân loại giờ vào", "GIO_VAO": "Giờ vào",
    "Co_thuoc_chongdong": None, "Co_truyen_mau": None, "Ma_may": None,
}


def _loc_cot(ma_cd, cot, ds):
    """Bỏ cột không liên quan tới chuyên đề và cột trống hoàn toàn."""
    bo = set()
    if ma_cd not in CD_MA_MAY:
        bo.add("Mã máy")
    if ma_cd not in CD_SO_NGAY:
        bo.add("Số ngày ĐT (HIS ghi)")
    if ma_cd not in CD_PTTT_DOT:
        bo.add("PTTT trong đợt")
    if not str(ma_cd).startswith(CD_NGUOI_TH):
        bo.add("Mã người thực hiện")
    giu = {"Khoa chỉ định", "Họ tên người bệnh", "Tên dịch vụ / thuốc / vật tư", "Vì sao dòng này bị cảnh báo",
           "Bị trừ bao nhiêu", "Ước trừ (tổng chi)", "Ước trừ BHTT", "Thành tiền BH", "Quỹ BHYT trả (dòng này)"}
    out = []
    for x in cot:
        td, f = x[1], x[2]
        if td in bo:
            continue
        if td not in giu and ds:
            gia_tri = [f(c["hs"] or {}, c["dong"] or {}, c) for c in ds]
            if all(v in (None, "", 0) for v in gia_tri):
                continue
            if td == "Khoa ra viện":  # trùng khoa chỉ định ở mọi dòng thì bỏ
                kc = next(y[2] for y in cot if y[1] == "Khoa chỉ định")
                if all(kc(c["hs"] or {}, c["dong"] or {}, c) == v for c, v in zip(ds, gia_tri)):
                    continue
        out.append(x)
    return out


COT_KHOA_DIEN = [("Khoa xác nhận", 11), ("Cách xử lý", 16), ("Nội dung giải trình / ghi chú của khoa", 40),
                 ("Người giải trình", 16)]
TEN_NHOM_COT = {"hs": "NGƯỜI BỆNH VÀ ĐỢT ĐIỀU TRỊ", "cp": "CHI PHÍ BỊ CẢNH BÁO", "cb": "CẢNH BÁO CỦA PHẦN MỀM",
                "gt": "THÔNG TIN TỪ XML GIÚP GIẢI TRÌNH (khoa xem và tự quyết định)",
                "kh": "KHOA ĐIỀN"}


def _sheet_chuyen_de(wb, ten_s, t, ds, meta, ky_truoc, ten_khoa, dv, chu_thich, nv=None):
    ws = wb.create_sheet(ten_s)
    cot = _cot(ten_khoa, dv, nv, meta["nhom"])
    kiem, phan, viec = meta.get("giai_thich") or giaithich.lay(t["ma"])
    gn = giaithich.NHOM.get(meta["nhom"], {})
    them = []
    for c in ds:
        for k in c["them"]:
            if k != "Danh_dau" and k not in them and TEN_COT_THEM.get(k, k) is not None \
                    and any(x["them"].get(k) not in (None, "") for x in ds):
                them.append(k)
    cot += [("cb", TEN_COT_THEM.get(k, k), (lambda kk: lambda h, r, c: _gt(c["them"].get(kk)))(k), 16, None) for k in them]
    cot = _loc_cot(t["ma"], cot, ds)
    if any((c.get("gt") or {}).get("can_cu") or (c.get("gt") or {}).get("du_thao") for c in ds):  # chuyên đề đã có mẫu soạn giải trình (soangiaitrinh.py)
        cot += [("gt", "Thông tin tìm thấy trong XML", lambda h, r, c: (c.get("gt") or {}).get("can_cu") or None, 45, None),
                ("gt", "Câu gợi ý (khoa tự quyết định dùng hay không)",
                 lambda h, r, c: (c.get("gt") or {}).get("du_thao") or None, 50, None)]
    n_cot = 1 + len(cot) + len(COT_KHOA_DIEN)
    ket = get_column_letter(min(n_cot, 20))

    _link(ws.cell(row=1, column=1), "Tổng hợp", "← Về sheet Tổng hợp")
    dong_dau = [
        (f"{t['ma']} – {meta['ten']}", Font(bold=True, size=14, color=XANH_DAM), 22, None),
        ("BHXH KIỂM TRA GÌ:  " + (kiem or meta.get("ly_do") or meta["ten"]), Font(bold=True, size=11), 34, "DDEBF7"),
        ("BỊ TRỪ PHẦN NÀO:  " + (phan or "Xem cột 'Bị trừ bao nhiêu'"), Font(bold=True, size=11, color="C00000"), 22, "FCE4D6"),
        ("KHOA CẦN LÀM GÌ:  " + (viec or CACH_XU_LY.get(meta["nhom"], "")), Font(bold=True, size=11, color="375623"), 34, "E2EFDA"),
        (f"NHÓM {meta['nhom'].upper()}: {gn.get('y_nghia', '')} (Xem sheet 'Giải thích'.)", Font(color="000000"), 30,
         gn.get("mau")),
        ("Căn cứ: " + (meta.get("can_cu") or ""), Font(italic=True, color="404040"), 18, None),
        (f"Kết quả lần soát này: {_vnd(t['so_ho_so'])} hồ sơ, {_vnd(t['so_dong'])} dòng chi phí; ước trừ {_vnd(t['giam_tru'])} đ, "
         f"trong đó quỹ BHYT {_vnd(t['giam_tru_bh'])} đ." + _chuoi_ky_truoc(ky_truoc, t["ma"])
         + (f" Lưu ý: {chu_thich}" if chu_thich else ""), Font(bold=True, color="C00000"), 30, None),
        ("Cách đọc bảng: lọc cột 'Khoa chỉ định' hoặc 'Tên BS chỉ định' để lấy ca của mình. Mỗi dòng là 1 chi phí bị cảnh báo; "
         "đọc cột 'Vì sao dòng này bị cảnh báo', 'Bị trừ bao nhiêu', 'Hướng giải trình' (nếu có), đối chiếu bệnh án rồi điền 4 cột "
         "vàng ở cuối. Mỗi đợt điều trị một màu nền, đổi màu là sang đợt khác.", Font(italic=True, color="404040"), 30, None),
    ]
    for i, (v, f, cao, nen) in enumerate(dong_dau, 2):
        ws.merge_cells(f"A{i}:{ket}{i}")
        c = ws.cell(row=i, column=1, value=v)
        c.font = f
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if nen:
            c.fill = PatternFill("solid", fgColor=nen)
        ws.row_dimensions[i].height = cao
    _link(ws.cell(row=1, column=4), "Giải thích", "Giải thích các nhóm, các cột →")

    R_NHOM, R_TD = 11, 12
    nhom_cot = [("hs", None)] + [(g, None) for g, *_ in cot] + [("kh", None)] * len(COT_KHOA_DIEN)
    tieu_de = ["STT"] + [x[1] for x in cot] + [x[0] for x in COT_KHOA_DIEN]
    for i, v in enumerate(tieu_de, 1):
        g = nhom_cot[i - 1][0]
        c = ws.cell(row=R_TD, column=i, value=v)
        c.font = Font(bold=True, color="FFFFFF" if g != "kh" else "000000")
        c.fill = PatternFill("solid", fgColor=DAM[g] if g != "kh" else "FFD966")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = VIEN
    ws.row_dimensions[R_TD].height = 45
    # dòng nhóm cột (gộp ô)
    i = 1
    while i <= len(tieu_de):
        g = nhom_cot[i - 1][0]
        j = i
        while j < len(tieu_de) and nhom_cot[j][0] == g:
            j += 1
        if j > i:
            ws.merge_cells(start_row=R_NHOM, start_column=i, end_row=R_NHOM, end_column=j)
        c = ws.cell(row=R_NHOM, column=i, value=TEN_NHOM_COT[g])
        c.font = Font(bold=True, color=DAM[g])
        c.fill = PatternFill("solid", fgColor=NEN[g])
        c.alignment = Alignment(horizontal="center")
        i = j + 1

    def khoa_sx(c):
        h, r = c["hs"] or {}, c["dong"] or {}
        return (_khoa(ten_khoa, r.get("MA_KHOA") or h.get("MA_KHOA")), h.get("HO_TEN") or "", h.get("MA_LK") or "",
                r.get("NGAY_YL") or "")
    ds = sorted(ds, key=khoa_sx)
    fmt = [None] + [x[4] for x in cot] + [None] * len(COT_KHOA_DIEN)
    lk_truoc, soc = None, False
    for stt, c in enumerate(ds, 1):
        h, r = c["hs"] or {}, c["dong"] or {}
        if h.get("MA_LK") != lk_truoc:
            soc, lk_truoc = not soc, h.get("MA_LK")
        hang = [stt] + [f(h, r, c) for _, _, f, _, _ in cot] + [None] * len(COT_KHOA_DIEN)
        ws.append(hang)
        rr = ws.max_row
        for j, v in enumerate(hang, 1):
            cell = ws.cell(row=rr, column=j)
            if fmt[j - 1]:
                cell.number_format = fmt[j - 1]
            elif isinstance(v, datetime):
                cell.number_format = NGAY
            if soc:
                cell.fill = SOC
    cuoi = ws.max_row
    # độ rộng, căn chữ
    rong = [5] + [x[3] for x in cot] + [x[1] for x in COT_KHOA_DIEN]
    for j, w in enumerate(rong, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    cot_dai = {j for j, (_, td, _, w, _) in enumerate(cot, 2) if w >= 30}
    if cuoi > R_TD:
        for row in ws.iter_rows(min_row=R_TD + 1, max_row=cuoi):
            for cell in row:
                if cell.column in cot_dai:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                else:
                    cell.alignment = Alignment(vertical="top")
        # tô cột khoa điền
        k0 = len(tieu_de) - len(COT_KHOA_DIEN) + 1
        for row in ws.iter_rows(min_row=R_TD + 1, max_row=cuoi, min_col=k0, max_col=len(tieu_de)):
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=NEN["kh"])
                cell.border = VIEN
        dv1 = DataValidation(type="list", formula1='"Đúng (bị trừ là đúng),Sai (có căn cứ giải trình)"', allow_blank=True)
        dv2 = DataValidation(type="list", formula1='"Sửa trên HIS,Giải trình,Bổ sung hồ sơ,Đồng ý trừ"', allow_blank=True)
        ws.add_data_validation(dv1)
        ws.add_data_validation(dv2)
        dv1.add(f"{get_column_letter(k0)}{R_TD + 1}:{get_column_letter(k0)}{cuoi}")
        dv2.add(f"{get_column_letter(k0 + 1)}{R_TD + 1}:{get_column_letter(k0 + 1)}{cuoi}")
        # dòng tổng
        tong = ws.cell(row=cuoi + 1, column=2, value=f"TỔNG {len(ds):,} dòng")
        tong.font = Font(bold=True)
        for td in ("Thành tiền BH", "Quỹ BHYT trả (dòng này)", "Ước trừ (tổng chi)", "Ước trừ BHTT"):
            j = tieu_de.index(td) + 1
            L = get_column_letter(j)
            x = ws.cell(row=cuoi + 1, column=j, value=f"=SUBTOTAL(9,{L}{R_TD + 1}:{L}{cuoi})")
            x.number_format = TIEN
            x.font = Font(bold=True)
    else:
        ws.cell(row=R_TD + 1, column=2, value="Không phát hiện trường hợp nào trong lần soát này.").font = Font(italic=True)
    ws.auto_filter.ref = f"A{R_TD}:{get_column_letter(len(tieu_de))}{max(cuoi, R_TD + 1)}"
    ws.freeze_panes = ws.cell(row=R_TD + 1, column=4)  # giữ STT, khoa, họ tên khi cuộn ngang
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = MAU_NHOM.get(meta["nhom"], "D9D9D9")
    return ws


def _gt(v):
    if isinstance(v, str) and re.fullmatch(r"\d{12}", v):
        return tg(v)
    return v


def _vnd(x):
    return f"{x or 0:,.0f}".replace(",", ".")


def _chuoi_ky_truoc(ky_truoc, ma_cd):
    p = [f"{k}: {_vnd(v[ma_cd][2])} đ" for k, v in ky_truoc.items() if ma_cd in v]
    return (" BHXH đã từ chối BHTT – " + "; ".join(p) + ".") if p else ""


# ------------------------------------------------------------------ sheet tổng hợp
def xuat(kq, thong_tin, duong_dan, ten_khoa=None, dv=None, chua_chay=(), ky_truoc=None, ds_cd=(), nhan_vien=None):
    ten_khoa = ten_khoa or {}
    ky_truoc = ky_truoc or {}
    nhan_ky = list(ky_truoc)[-2:]
    from .baocao import tong_hop
    th = tong_hop(kq)
    cc = {d["MA_CD"]: d for d in chua_chay}
    # chuyên đề "Chưa chạy" mà không ra dòng nào chỉ nằm ở phần B
    th = [t for t in th if t["so_dong"] or (cc.get(t["ma"]) or {}).get("TRANG_THAI") != "Chưa chạy"]
    co = [t for t in th if t["so_dong"]] + [t for t in th if not t["so_dong"]]

    wb = Workbook()
    ws = wb.active
    ws.title = "Tổng hợp"
    ws.sheet_properties.tabColor = XANH_DAM
    da_dung = {"tổng hợp", "theo khoa", "giải thích"}
    sheet_cd = {t["ma"]: ten_sheet(t["ma"], da_dung) for t in co if t["so_dong"]}  # chỉ chuyên đề có phát hiện

    # chi tiết theo chuyên đề trước (để biết sheet nào có)
    theo_khoa = collections.defaultdict(lambda: [0, set(), 0.0, collections.Counter()])
    for t in co:
        if t["ma"] not in sheet_cd:
            continue
        meta, ds, _ = kq[t["ma"]]
        d = cc.get(t["ma"])
        chu = f"{d['TRANG_THAI']} – {d['THIEU_THONG_TIN']}" if d else ""
        _sheet_chuyen_de(wb, sheet_cd[t["ma"]], t, ds, meta, ky_truoc, ten_khoa, dv, chu, nhan_vien)
        for c in ds:
            h, r = c["hs"] or {}, c["dong"] or {}
            k = _khoa(ten_khoa, r.get("MA_KHOA") or h.get("MA_KHOA")) or "?"
            x = theo_khoa[k]
            x[0] += 1
            x[1].add(h.get("MA_LK"))
            if meta["nhom"] != "Nhắc":
                x[2] += c["giam_tru_bh"]
            x[3][t["ma"]] += 1

    # ---- phần đầu
    W = [5, 15, 48, 11, 9, 9, 15, 15, 24, 15, 15, 44, 40]
    for j, w in enumerate(W, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.merge_cells("A1:M1")
    ws["A1"] = "CẢNH BÁO NGUY CƠ XUẤT TOÁN BHYT – BỆNH VIỆN UNG BƯỚU HÀ NỘI (01916)"
    ws["A1"].font = Font(bold=True, size=16, color=XANH_DAM)
    ws.merge_cells("A2:M2")
    ws["A2"] = (f"Hồ sơ ra viện {thong_tin.get('Ngày ra viện', '')} · {thong_tin.get('Số hồ sơ soát', '')} hồ sơ · "
                f"chạy lúc {thong_tin.get('Thời điểm chạy', '')} · phần mềm phiên bản {thong_tin.get('Phiên bản phần mềm', '')}")
    ws["A2"].font = Font(italic=True, color="404040")
    khong_nhac = [t for t in th if t["nhom"] != "Nhắc"]
    so_hs = len({(c["hs"] or {}).get("MA_LK") for t in khong_nhac for c in kq[t["ma"]][1]})
    the = [("Quỹ BHYT có nguy cơ bị từ chối (ước tính)", sum(t["giam_tru_bh"] for t in th), TIEN),
           ("Dòng chi phí cần xử lý", sum(t["so_dong"] for t in khong_nhac), "#,##0"),
           ("Hồ sơ có cảnh báo", so_hs, "#,##0"),
           ("Chuyên đề có phát hiện / đã chạy", f"{sum(1 for t in th if t['so_dong'])} / {len(th)}", None)]
    for i, (nhan, v, f) in enumerate(the):
        col = 2 + i * 3
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
        a = ws.cell(row=4, column=col, value=v)
        a.font = Font(bold=True, size=16, color="C00000")
        if f:
            a.number_format = f
        a.alignment = Alignment(horizontal="center")
        b = ws.cell(row=5, column=col, value=nhan)
        b.font = Font(size=9, color="404040")
        b.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[5].height = 26

    r = 7
    huong_dan = [
        "CÁCH ĐỌC: đọc sheet 'Giải thích' trước (ý nghĩa các nhóm, các cột, cách điền). Bấm vào MÃ CHUYÊN ĐỀ (chữ xanh gạch chân) để mở sheet chi tiết. Mỗi sheet có nút '← Về sheet Tổng hợp' ở ô A1. "
        "Chuyên đề chữ xám là đã chạy nhưng không phát hiện trường hợp nào nên không có sheet riêng.",
        "Tự động (đỏ) = sai thống kê, khai báo, sửa dữ liệu trước khi gửi.   Cần xem (vàng) = khoa đối chiếu bệnh án, "
        "giải trình nếu có chỉ định.   Nhắc (xanh) = kiểm tra giấy tờ, không cộng vào tổng tiền.",
        "Số tiền là ước tính theo cách BHXH Hà Nội đã trừ các quý trước. Kết luận cuối cùng thuộc về giám định viên.",
    ]
    for s in huong_dan:
        ws.merge_cells(f"A{r}:M{r}")
        ws.cell(row=r, column=1, value=s).font = Font(size=10, color="404040", italic=s.startswith("Số tiền"))
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True)
        r += 1

    # ---- A. đã chạy
    r += 1
    ws.cell(row=r, column=1, value=f"A. CHUYÊN ĐỀ ĐÃ CHẠY ({len(th)})").font = Font(bold=True, size=13, color=XANH_DAM)
    r += 1
    td = ["STT", "Mã chuyên đề", "Nội dung", "Nhóm", "Số hồ sơ", "Số dòng", "Ước trừ (tổng chi)", "Ước trừ BHTT",
          "Khoa nhiều cảnh báo nhất"] + [f"BHXH đã từ chối BHTT {k}" for k in nhan_ky] + \
         [""] * (2 - len(nhan_ky)) + ["Căn cứ", "Ghi chú"]
    _tieu_de(ws, r, td, cao=42)
    r0 = r + 1
    for i, t in enumerate(co, 1):
        r += 1
        meta, ds, _ = kq[t["ma"]]
        kh = collections.Counter(_khoa(ten_khoa, (c["dong"] or {}).get("MA_KHOA") or (c["hs"] or {}).get("MA_KHOA")) for c in ds)
        kh_top = "; ".join(f"{k} ({n})" for k, n in kh.most_common(2) if k) if ds else ""
        ghi = []
        if t["loi"]:
            ghi.append("Lỗi: " + t["loi"])
        if t["ma"] in cc:
            ghi.append(f"{cc[t['ma']]['TRANG_THAI']}: {cc[t['ma']]['THIEU_THONG_TIN']}")
        if not t["so_dong"]:
            ghi.append("Không phát hiện trường hợp nào")
        ky = [ky_truoc[k][t["ma"]][2] if t["ma"] in ky_truoc[k] else None for k in nhan_ky] + [None] * (2 - len(nhan_ky))
        vals = [i, t["ma"], meta["ten"], t["nhom"], t["so_ho_so"], t["so_dong"], t["giam_tru"], t["giam_tru_bh"], kh_top,
                *ky, t["can_cu"], ". ".join(ghi)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = VIEN
            c.alignment = Alignment(wrap_text=j in (3, 9, 12, 13), vertical="top")
            if j in (7, 8, 10, 11):
                c.number_format = TIEN
        ws.cell(row=r, column=4).fill = PatternFill("solid", fgColor=MAU_NHOM.get(t["nhom"], "FFFFFF"))
        if t["ma"] in sheet_cd:
            _link(ws.cell(row=r, column=2), sheet_cd[t["ma"]])
        else:
            for j in range(1, len(vals) + 1):
                ws.cell(row=r, column=j).font = Font(color="808080")
    r += 1
    ws.cell(row=r, column=3, value="TỔNG (không gồm nhóm Nhắc)").font = Font(bold=True)
    for j, k in ((6, "so_dong"), (7, "giam_tru"), (8, "giam_tru_bh")):
        c = ws.cell(row=r, column=j, value=sum(t[k] for t in khong_nhac))
        c.font = Font(bold=True)
        c.number_format = TIEN
    for jj, k in enumerate(nhan_ky):
        c = ws.cell(row=r, column=10 + jj, value=sum(v[2] for v in ky_truoc[k].values()))
        c.font = Font(bold=True)
        c.number_format = TIEN
    if nhan_ky:
        ws.cell(row=r + 1, column=10, value="(cột BHXH: tổng cả các chuyên đề phần mềm chưa chạy)").font = \
            Font(italic=True, size=8, color="808080")
    ws.auto_filter.ref = f"A{r0 - 1}:M{r - 1}"

    # ---- B. chưa chạy được
    ds_b = []
    da_chay = set(kq)
    for d in chua_chay:
        ds_b.append([d["MA_CD"], d["TEN_CD"], d["TRANG_THAI"] or "Chưa chạy", d["THIEU_THONG_TIN"], d["DON_VI_CUNG_CAP"],
                     d["GHI_CHU"]])
    co_b = {x[0] for x in ds_b}
    for cd in ds_cd:
        if not cd["_BAT"] and cd["MA_CD"] not in da_chay and cd["MA_CD"] not in co_b:
            ds_b.append([cd["MA_CD"], cd.get("TEN_CD") or "", "Đang tắt", "Cột BAT = Không trong danhmuc/chuyen_de.xlsx",
                         "Phòng KHTH", ""])
            co_b.add(cd["MA_CD"])
    for t in th:
        if t["loi"] and t["ma"] not in co_b and not t["so_dong"]:
            ds_b.append([t["ma"], t["ten"], "Lỗi khi chạy", t["loi"], "Người viết phần mềm", ""])
            co_b.add(t["ma"])
    for k in reversed(nhan_ky):
        for m, v in ky_truoc[k].items():
            if m not in da_chay and m not in co_b:
                ds_b.append([m, v[0], "Chưa có luật", f"Chưa phân tích: cần xem file raw BHXH {k} của chuyên đề này để "
                             "viết điều kiện", "Phòng KHTH", ""])
                co_b.add(m)
    thu_tu = {"Chưa chạy": 0, "Chưa có luật": 1, "Chạy một phần": 2, "Lỗi khi chạy": 3, "Cần xác nhận": 4, "Đang tắt": 5}
    ds_b.sort(key=lambda x: thu_tu.get(x[2], 9))

    r += 3
    ws.cell(row=r, column=1, value=f"B. CHUYÊN ĐỀ CHƯA CHẠY ĐƯỢC, CHẠY MỘT PHẦN HOẶC CẦN XÁC NHẬN QUY TẮC ({len(ds_b)})").font = \
        Font(bold=True, size=13, color="C00000")
    r += 1
    ws.merge_cells(f"A{r}:M{r}")
    ws.cell(row=r, column=1, value="Danh sách này sửa được ở sheet ChuaChay trong danhmuc/chuyen_de.xlsx. Khi các đơn vị "
            "cung cấp đủ thông tin, phòng KHTH bổ sung để phần mềm chạy được chuyên đề tương ứng.").font = \
        Font(italic=True, size=10, color="404040")
    r += 1
    _tieu_de(ws, r, ["STT", "Mã chuyên đề", "Nội dung", "Tình trạng", "Cần bổ sung thông tin gì", "", "", "",
                     "Đơn vị có thể cung cấp"] + [f"BHXH đã từ chối BHTT {k}" for k in nhan_ky] + [""] * (2 - len(nhan_ky))
              + ["", "Ghi chú"], fill="C00000", cao=42)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
    for i, (m, ten_, tt, thieu, dvcc, ghi) in enumerate(ds_b, 1):
        r += 1
        ky = [ky_truoc[k][m][2] if m in ky_truoc[k] else None for k in nhan_ky] + [None] * (2 - len(nhan_ky))
        vals = [i, m, ten_, tt, thieu, None, None, None, dvcc, *ky, None, ghi]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = VIEN
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j in (10, 11):
                c.number_format = TIEN
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws.cell(row=r, column=4).fill = PatternFill("solid", fgColor={"Chưa chạy": "F8CBAD", "Chưa có luật": "F8CBAD",
                                                                      "Chạy một phần": "FFE699", "Cần xác nhận": "DDEBF7"}
                                                     .get(tt, "EDEDED"))
        ws.row_dimensions[r].height = max(30, 15 * (len(thieu) // 70 + 1))
        if m in sheet_cd:
            _link(ws.cell(row=r, column=2), sheet_cd[m])

    # ---- C. thông tin lượt chạy
    r += 3
    ws.cell(row=r, column=1, value="C. THÔNG TIN LẦN SOÁT").font = Font(bold=True, size=13, color=XANH_DAM)
    for k, v in thong_tin.items():
        r += 1
        ws.cell(row=r, column=2, value=k).font = Font(bold=True)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=13)
        ws.cell(row=r, column=3, value=str(v)).alignment = Alignment(wrap_text=True)
    r += 1
    _link(ws.cell(row=r, column=2), "Theo khoa", "→ Xem sheet Theo khoa")
    _link(ws.cell(row=r, column=3), "Giải thích", "→ Xem sheet Giải thích")
    _sheet_giai_thich(wb, th, kq, sheet_cd)
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False

    # ---- sheet Theo khoa (đặt ngay sau Tổng hợp)
    wk = wb.create_sheet("Theo khoa", 2)
    wk.sheet_properties.tabColor = XANH_DAM
    _link(wk.cell(row=1, column=1), "Tổng hợp", "← Về sheet Tổng hợp")
    wk.cell(row=2, column=1, value="Số cảnh báo theo khoa chỉ định (ước trừ BHTT không gồm nhóm Nhắc). "
            "Bấm mã chuyên đề ở sheet Tổng hợp để xem chi tiết, lọc cột 'Khoa chỉ định'.").font = Font(italic=True)
    _tieu_de(wk, 4, ["STT", "Khoa", "Số dòng", "Số hồ sơ", "Ước trừ BHTT", "Các chuyên đề (mã: số dòng)"])
    for i, (k, (n, lk, bh, dem)) in enumerate(sorted(theo_khoa.items(), key=lambda x: -x[1][2]), 1):
        wk.append([i, k, n, len(lk), bh, "; ".join(f"{m}: {x}" for m, x in dem.most_common())])
        wk.cell(row=wk.max_row, column=5).number_format = TIEN
        wk.cell(row=wk.max_row, column=6).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate((5, 34, 9, 9, 15, 90), 1):
        wk.column_dimensions[get_column_letter(j)].width = w
    wk.freeze_panes = "A5"
    wk.auto_filter.ref = f"A4:F{wk.max_row}"

    wb.active = 0
    wb.save(duong_dan)
    return duong_dan


# ------------------------------------------------------------------ sheet giải thích
MO_TA_COT = [
    ("NGƯỜI BỆNH VÀ ĐỢT ĐIỀU TRỊ", "hs", [
        ("Khoa chỉ định", "Khoa ra y lệnh chi phí bị cảnh báo. Lọc cột này để lấy ca của khoa mình."),
        ("Họ tên, năm sinh, giới, mã BN, mã thẻ", "Để tìm bệnh án."),
        ("Loại KCB", "Khám bệnh / Ngoại trú / Nội trú / Nội trú ban ngày."),
        ("Ngày vào, ngày ra, số ngày ĐT", "Thời gian của đợt điều trị (theo XML gửi BHXH)."),
        ("Mã bệnh chính, mã bệnh kèm, chẩn đoán ra viện", "BHXH dựa vào đây để xét chỉ định. Thiếu mã bệnh là lý do bị trừ hay gặp nhất."),
        ("Mã LK (đợt điều trị)", "Mã liên kết của hồ sơ trên HIS và cổng giám định."),
    ]),
    ("CHI PHÍ BỊ CẢNH BÁO", "cp", [
        ("Ngày y lệnh", "Thời điểm ra y lệnh."),
        ("Tên BS chỉ định, Mã BS chỉ định", "Bác sĩ ra y lệnh (mã là số chứng chỉ hành nghề, tên tra từ danh mục NVYT gửi BHXH)."),
        ("Nhóm chi phí, mã, tên dịch vụ/thuốc/vật tư", "Chi phí bị cảnh báo."),
        ("Số lượng, đơn giá BH, thành tiền BH", "Số tiền BV đề nghị thanh toán cho dòng này."),
        ("Quỹ BHYT trả, mức hưởng", "Phần quỹ BHYT trả cho dòng này theo mức hưởng của thẻ."),
        ("Ngày thực hiện, tên/mã người thực hiện, mã máy", "Ai làm, làm lúc nào, trên máy nào."),
    ]),
    ("CẢNH BÁO CỦA PHẦN MỀM", "cb", [
        ("Vì sao dòng này bị cảnh báo", "Lý do cụ thể của từng dòng (VD: mã bệnh không phù hợp, lần trước cách bao nhiêu ngày, trùng với dịch vụ nào)."),
        ("Bị trừ bao nhiêu", "Trừ toàn bộ dòng, hay trừ một phần (phần chênh lệch giá, phần số lượng vượt), hay chỉ nhắc."),
        ("Hướng giải trình", "Gợi ý của phần mềm (VD 'Giải trình: có phẫu thuật', 'Khó giải trình'). Chỉ có ở một số chuyên đề."),
        ("Ước trừ (tổng chi), Ước trừ BHTT", "Số tiền có nguy cơ bị trừ: tổng chi và phần quỹ BHYT."),
        ("PTTT trong đợt", "Các phẫu thuật, thủ thuật trong đợt (ngày + tên), giúp giải trình các chỉ định trước mổ."),
    ]),
    ("KHOA ĐIỀN (4 cột vàng)", "kh", [
        ("Khoa xác nhận", "Chọn: 'Đúng (bị trừ là đúng)' hoặc 'Sai (có căn cứ giải trình)'."),
        ("Cách xử lý", "Chọn: Sửa trên HIS / Giải trình / Bổ sung hồ sơ / Đồng ý trừ."),
        ("Nội dung giải trình / ghi chú của khoa", "Viết ngắn lý do chuyên môn, trang bệnh án/phiếu kèm theo."),
        ("Người giải trình", "Họ tên người điền."),
    ]),
]


def _sheet_giai_thich(wb, th, kq, sheet_cd):
    ws = wb.create_sheet("Giải thích", 1)
    ws.sheet_properties.tabColor = "70AD47"
    ws.sheet_view.showGridLines = False
    for j, w in enumerate((4, 22, 40, 40, 30, 50, 50), 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    _link(ws.cell(row=1, column=1), "Tổng hợp", "← Về sheet Tổng hợp")
    r = 2

    def tieu(text, mau=XANH_DAM):
        nonlocal r
        r += 1
        ws.cell(row=r, column=1, value=text).font = Font(bold=True, size=13, color=mau)
        r += 1

    def doan(text, dam=False, nghieng=False):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        c = ws.cell(row=r, column=2, value=text)
        c.font = Font(bold=dam, italic=nghieng)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 15 * max(1, len(text) // 150 + 1)
        r += 1

    ws.cell(row=r, column=1, value="GIẢI THÍCH CÁCH ĐỌC FILE CẢNH BÁO NGUY CƠ XUẤT TOÁN BHYT").font = \
        Font(bold=True, size=16, color=XANH_DAM)
    r += 1
    tieu("1. File này là gì")
    doan("Hằng quý BHXH Hà Nội lọc dữ liệu điện tử (XML) của BV theo các 'chuyên đề' và từ chối thanh toán những chi phí không đúng quy định "
         "('xuất toán'). Phần mềm này chạy lại các chuyên đề đó trên XML của BV TRƯỚC KHI gửi, để khoa sửa hoặc chuẩn bị giải trình sớm.")
    doan("Mỗi chuyên đề có phát hiện là một sheet. Mỗi dòng trong sheet là một chi phí (một lần xét nghiệm, một lọ thuốc, một ngày giường...) "
         "có nguy cơ bị BHXH trừ tiền.")

    tieu("2. Ba nhóm cảnh báo")
    for j, v in enumerate(("Nhóm", "Nghĩa là gì", "Ví dụ", "Ai xem", "Cần làm gì"), 2):
        c = ws.cell(row=r, column=j, value=v)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=XANH_DAM)
        c.border = VIEN
    for nhom, g in giaithich.NHOM.items():
        r += 1
        for j, v in enumerate((nhom, g["y_nghia"], g["vi_du"], g["ai_lam"], g["lam_gi"]), 2):
            c = ws.cell(row=r, column=j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = VIEN
        ws.cell(row=r, column=2).fill = PatternFill("solid", fgColor=g["mau"])
        ws.cell(row=r, column=2).font = Font(bold=True)
        ws.row_dimensions[r].height = 80
    r += 1

    tieu("3. Tiền bị trừ được tính thế nào")
    for s_ in ("• Ước trừ (tổng chi): số tiền BHXH có thể không thanh toán cho BV ở dòng chi phí đó.",
               "• Ước trừ BHTT: phần quỹ BHYT lẽ ra trả trong số đó (= tổng chi × mức hưởng của thẻ). Đây là số BHXH ghi trong biên bản.",
               "• Có 4 cách trừ, ghi ở cột 'Bị trừ bao nhiêu': (1) trừ toàn bộ dòng; (2) trừ phần chênh lệch giá – BHXH chỉ trả theo giá thấp hơn; "
               "(3) trừ phần số lượng vượt – VD làm 3 lần/ngày, chỉ trả 1 lần; (4) chỉ nhắc, không tính tiền.",
               "• Số tiền là ƯỚC TÍNH theo cách BHXH đã trừ ở các quý trước. Kết luận cuối cùng thuộc về giám định viên."):
        doan(s_)

    tieu("4. Các cột trong sheet chuyên đề")
    for ten_nhom, g, ds in MO_TA_COT:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        c = ws.cell(row=r, column=2, value=ten_nhom)
        c.font = Font(bold=True, color="FFFFFF" if g != "kh" else "000000")
        c.fill = PatternFill("solid", fgColor=DAM[g] if g != "kh" else "FFD966")
        r += 1
        for ten_c, y in ds:
            ws.cell(row=r, column=2, value=ten_c).font = Font(bold=True)
            ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
            ws.cell(row=r, column=3, value=y).alignment = Alignment(wrap_text=True, vertical="top")
            for j in (2, 3):
                ws.cell(row=r, column=j).fill = PatternFill("solid", fgColor=NEN[g])
            r += 1

    tieu("5. Khoa làm gì với file này")
    for s_ in ("1) Mở sheet Tổng hợp, bấm vào mã chuyên đề. Lọc cột 'Khoa chỉ định' (hoặc 'Tên BS chỉ định') lấy các dòng của khoa mình.",
               "2) Đọc 3 dòng màu ở đầu sheet: BHXH kiểm tra gì – bị trừ phần nào – khoa cần làm gì.",
               "3) Với từng dòng: đọc cột 'Vì sao dòng này bị cảnh báo', mở bệnh án đối chiếu.",
               "4) Điền 4 cột vàng. Sai dữ liệu (nhầm mã, nhầm số lượng, thiếu mã bệnh) thì báo bộ phận nhập liệu sửa trên HIS ngay, "
               "trước khi BV gửi hồ sơ lên cổng giám định.",
               "5) Gửi lại file cho phòng KHTH."):
        doan(s_)

    tieu("6. Từng chuyên đề nói dễ hiểu")
    doan("Bấm mã chuyên đề (chữ xanh) để mở sheet chi tiết. Mã chữ đen là chuyên đề không phát hiện trường hợp nào ở lần soát này.",
         nghieng=True)
    for j, v in enumerate(("Mã chuyên đề", "Tên", "BHXH kiểm tra gì", "Nhóm", "Bị trừ phần nào", "Khoa cần làm gì"), 2):
        c = ws.cell(row=r, column=j, value=v)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=XANH_DAM)
        c.border = VIEN
    for t in th:
        meta = kq[t["ma"]][0]
        kiem, phan, viec = meta.get("giai_thich") or giaithich.lay(t["ma"])
        r += 1
        vals = (t["ma"], meta["ten"], kiem, meta["nhom"], phan, viec)
        for j, v in enumerate(vals, 2):
            c = ws.cell(row=r, column=j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = VIEN
        ws.cell(row=r, column=5).fill = PatternFill("solid", fgColor=MAU_NHOM.get(meta["nhom"], "FFFFFF"))
        if t["ma"] in sheet_cd:
            _link(ws.cell(row=r, column=2), sheet_cd[t["ma"]])
        ws.row_dimensions[r].height = 15 * max(2, max(len(str(v or "")) for v in (kiem, phan, viec)) // 45 + 1)
    return ws

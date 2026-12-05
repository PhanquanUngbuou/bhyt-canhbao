"""Xuất mỗi chuyên đề ra 1 file Excel đúng thứ tự cột như file raw BHXH gửi bệnh viện.

Cột lấy từ danhmuc/mau_bhxh.json (học từ file BHXH). Chuyên đề chưa có mẫu thì dùng bộ cột chuẩn.
"""
import os
import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .luat import ma, so, ten, tg

COT_CHUAN = ["Ma_Chuyende", "Ma_cskcb", "Ky_QT", "Ho_Ten", "Ma_The", "Ngay_vao", "Ngay_ra", "Ngay_YL", "Ma_CP", "Ten_CP",
             "So_Luong_BV", "Don_Gia_BV", "Thanh_Tien", "Ty Le_TT", "T_BHTT_DTL", "MUC_HUONG_DTL", "Giam_tru",
             "Giam_tru_BHTT", "Ghi chú", "Ma_Khoa", "Ten_Khoa", "Ma_Khoa_XML1", "Ten_Khoa_XML1", "MA_BN", "Ma_LK",
             "Ma_Benh", "Ma_Benh Khac", "Ten_benh", "T_Tong Chi", "T_BHTT"]
COT_KHTH = ["Khoa_xac_nhan (Đúng/Sai)", "Xu_ly (Sửa/Giải trình/Bổ sung HS)"]


def _c(s):
    return re.sub(r"[\s_]+", "", str(s or "")).lower()


def _dt(s):
    return tg(s) if s else None


def _tuoi(h):
    a, b = tg(h.get("NGAY_SINH")), tg(h.get("NGAY_VAO"))
    if not a or not b:
        return None
    return b.year - a.year - ((b.month, b.day) < (a.month, a.day))


def _ten_khoa(khoa, ma_k):
    return ";".join(t for t in (khoa.get(k, "") for k in str(ma_k or "").split(";")) if t) if ma_k else ""


def _pttt(dv, nhom, cung_ngay):
    def f(h, r, c):
        ds = dv.get(h.get("MA_LK"), []) if dv else []
        ten_ = []
        for x in ds:
            if x.get("MA_NHOM") in nhom and (not cung_ngay or (x.get("NGAY_YL") or "")[:8] == (r.get("NGAY_YL") or "")[:8]):
                t = x.get("TEN_DICH_VU")
                if t and t not in ten_:
                    ten_.append(t)
        return ";".join(ten_) or None
    return f


def _bang_ham(khoa, dv=None):
    def g(*ks):
        def f(h, r, c):
            for k in ks:
                v = r.get(k) if k in r else h.get(k)
                if v not in (None, ""):
                    return v
            return None
        return f

    def gr(*ks):
        def f(h, r, c):
            return next((r[k] for k in ks if r.get(k) not in (None, "")), None)
        return f

    def gh(*ks):
        def f(h, r, c):
            return next((h[k] for k in ks if h.get(k) not in (None, "")), None)
        return f

    def num(f):
        return lambda h, r, c: (so(f(h, r, c)) if f(h, r, c) not in (None, "") else None)

    return {
        "macskcb": lambda h, r, c: h.get("MA_CSKCB") or "01916",
        "macha": lambda h, r, c: h.get("MA_CSKCB") or "01916",
        "kyqt": lambda h, r, c: f"{h.get('NAM_QT') or ''}{str(h.get('THANG_QT') or '').zfill(2)}",
        "xml1id": None, "id": None, "idcp": None, "cosokcbid": None,
        "malk": gh("MA_LK"), "mabn": gh("MA_BN"), "hoten": gh("HO_TEN"), "mathe": gh("MA_THE_BHYT"),
        "ngaysinh": lambda h, r, c: _dt(h.get("NGAY_SINH")), "gioitinh": gh("GIOI_TINH"), "tuoi": lambda h, r, c: _tuoi(h),
        "madkbd": gh("MA_DKBD"), "gtthetu": gh("GT_THE_TU"), "gttheden": gh("GT_THE_DEN"),
        "miencungct": gh("NGAY_MIEN_CCT"),
        "ngayvao": lambda h, r, c: _dt(h.get("NGAY_VAO")), "ngayra": lambda h, r, c: _dt(h.get("NGAY_RA")),
        "songaydtri": num(gh("SO_NGAY_DTRI")), "malydovvien": lambda h, r, c: str(h.get("MA_DOITUONG_KCB") or "").split(".")[0] or None,
        "mabenh": gh("MA_BENH_CHINH"), "mabenhkhac": gh("MA_BENH_KT"), "tenbenh": gh("CHAN_DOAN_RV"),
        "tenbenhkhac": None, "muchuongxml1": None,
        "ttongchi": num(gh("T_TONGCHI_BV", "T_TONGCHI_BH")), "tbhtt": num(gh("T_BHTT")), "tbntt": num(gh("T_BNTT")),
        "tbncct": num(gh("T_BNCCT")), "tthuoc": num(gh("T_THUOC")), "tvtyt": num(gh("T_VTYT")),
        "tnguonkhac": num(gh("T_NGUONKHAC")), "maloaikcb": gh("MA_LOAI_KCB"),
        "loaicp": lambda h, r, c: r.get("_BANG"),
        "macp": lambda h, r, c: ma(r) or None, "macp1": lambda h, r, c: ma(r) or None, "tencp": lambda h, r, c: ten(r) or None,
        "mavattu": gr("MA_VAT_TU"), "tenvattu": gr("TEN_VAT_TU"), "manhom": gr("MA_NHOM"), "dvt": gr("DON_VI_TINH"),
        "soluong": num(gr("SO_LUONG")), "soluongbv": num(gr("SO_LUONG")),
        "dongia": num(gr("DON_GIA_BH", "DON_GIA")), "dongiabv": num(gr("DON_GIA_BV", "DON_GIA")),
        "dongiadv": num(gr("DON_GIA_BV", "DON_GIA")),
        "thanhtien": num(gr("THANH_TIEN_BV")), "thanhtienbv": num(gr("THANH_TIEN_BV")),
        "thanhtienbh": num(gr("THANH_TIEN_BH")),
        "tylett": lambda h, r, c: so(r.get("TYLE_TT_DV") or 100) if r else None,
        "tylettbh": num(gr("TYLE_TT_BH")),
        "tbhttdtl": num(gr("T_BHTT")), "tbnttdtl": num(gr("T_BNTT")), "tbncctdtl": num(gr("T_BNCCT")),
        "tnguonkhacdtl": num(gr("T_NGUONKHAC")), "muchuongdtl": num(gr("MUC_HUONG")),
        "ngayyl": lambda h, r, c: _dt(r.get("NGAY_YL")), "ngaykq": lambda h, r, c: _dt(r.get("NGAY_KQ")),
        "ngaythyl": lambda h, r, c: _dt(r.get("NGAY_TH_YL")),
        "makhoa": lambda h, r, c: r.get("MA_KHOA") or h.get("MA_KHOA"),
        "tenkhoa": lambda h, r, c: _ten_khoa(khoa, r.get("MA_KHOA") or h.get("MA_KHOA")),
        "makhoaxml1": gh("MA_KHOA"), "tenkhoaxml1": lambda h, r, c: _ten_khoa(khoa, h.get("MA_KHOA")),
        "mabacsi": gr("MA_BAC_SI"), "mabsithuchien": gr("NGUOI_THUC_HIEN"),
        "tenbenhgop": gh("CHAN_DOAN_RV"),
        "tenpttttrongdotdt": _pttt(dv, ("8", "18"), False), "tenpttttrongngayyl": _pttt(dv, ("8", "18"), True),
        "tenpttttrongdotdt": _pttt(dv, ("8", "18"), False), "tenpttttrongdot": _pttt(dv, ("8", "18"), False),
        "tenpttttrongngay": _pttt(dv, ("8", "18"), True), "tenptttt": _pttt(dv, ("8", "18"), False), "tenpttcungngayyl": _pttt(dv, ("8", "18"), True),
        "tenpttcungngay": _pttt(dv, ("8", "18"), True), "tenphauthuattrongngayyl": _pttt(dv, ("8",), True),
        "ghichú": lambda h, r, c: c["ghi_chu"], "ghichu": lambda h, r, c: c["ghi_chu"],
        "lydo": lambda h, r, c: c["ghi_chu"], "lydogiamtru": lambda h, r, c: c["ghi_chu"],
    }


def _ham_cot(ten_cot, bang, them_c):
    k = _c(ten_cot)
    if not k:
        return lambda h, r, c: None
    if k in them_c:
        goc = them_c[k]
        return lambda h, r, c: _gia_tri_them(c["them"].get(goc))
    if k.startswith(("giảmtr", "giamtr")):
        return (lambda h, r, c: c["giam_tru_bh"]) if k.endswith("bhtt") else (lambda h, r, c: c["giam_tru"])
    if k in bang:
        return bang[k] or (lambda h, r, c: None)
    # trường trùng tên với trường XML
    return lambda h, r, c: next((d[f] for d in (r, h) for f in d if _c(f) == k and d[f] not in (None, "")), None)


def _gia_tri_them(v):
    if isinstance(v, str) and re.fullmatch(r"\d{12}", v):
        return tg(v)
    return v


def _ten_file_an_toan(s):
    return re.sub(r'[\\/:*?"<>|]+', "_", s).strip(" ._")


TD = PatternFill("solid", fgColor="1F4E78")
TD_KHTH = PatternFill("solid", fgColor="C65911")


def xuat_chuyen_de(ma_cd, meta, ds, mau, thu_muc, cskcb="01916", dv=None):
    """Ghi 1 file. Trả về đường dẫn."""
    ds_mau = mau.get("mau") or {}
    m = ds_mau.get(ma_cd) or ds_mau.get(ma_cd.rsplit("_", 1)[0])  # VT.SQ.0006_4 -> mẫu VT.SQ.0006
    khoa = mau.get("khoa") or {}
    cot = [c for c in (m["cot"] if m else COT_CHUAN)]
    while cot and not str(cot[-1] or "").strip():
        cot.pop()
    cot = [str(c or "") for c in cot]
    co_san = {_c(c) for c in cot}
    them_keys = []
    for c in ds:
        for k in c["them"]:
            if k not in them_keys:
                them_keys.append(k)
    them_c = {_c(k): k for k in them_keys}
    cot_them = [k for k in them_keys if _c(k) not in co_san]
    tat_ca = cot + cot_them
    bang = _bang_ham(khoa, dv)
    ham = [(c if c else None, _ham_cot(c, bang, them_c)) for c in tat_ca]
    if "machuyende" in co_san:
        ham = [(c, (lambda h, r, cc: ma_cd) if _c(c) == "machuyende" else f) for c, f in ham]

    wb = Workbook()
    ws = wb.active
    ws.title = ma_cd.replace("/", "_")[:31]
    ws.append(tat_ca + COT_KHTH)
    for c in ds:
        h, r = c["hs"] or {}, c["dong"] or {}
        ws.append([f(h, r, c) for _, f in ham] + ["", ""])
    for i, cell in enumerate(ws[1], 1):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = TD_KHTH if i > len(cot) else TD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
        dai = max((len(str(x.value)) if x.value is not None else 0) for x in col)
        ws.column_dimensions[get_column_letter(i)].width = min(max(dai + 2, 8), 45)
        for x in col[1:]:
            if isinstance(x.value, datetime):
                x.number_format = "dd/mm/yyyy hh:mm"
            elif isinstance(x.value, float):
                x.number_format = "#,##0"
    ten_file = (m or {}).get("ten_file") or f"{cskcb}_CD_{ma_cd}"
    if m and ma_cd not in ds_mau:  # mượn mẫu của mã gốc -> thêm mã riêng để không đè file của mã gốc
        ten_file = f"{ten_file}_{ma_cd}"
    if meta.get("ten_file"):
        ten_file = meta["ten_file"]
    p = os.path.join(thu_muc, _ten_file_an_toan(ten_file) + ".xlsx")
    wb.save(p)
    return p


def xuat_tat_ca(kq, mau, thu_muc, dv=None):
    os.makedirs(thu_muc, exist_ok=True)
    ra = {}
    for ma_cd, (meta, ds, loi) in kq.items():
        if ds:
            ra[ma_cd] = xuat_chuyen_de(ma_cd, meta, ds, mau, thu_muc, dv=dv)
    return ra

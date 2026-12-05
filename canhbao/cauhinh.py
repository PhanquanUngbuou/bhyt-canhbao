"""Đọc cấu hình và các danh mục bổ sung (file Excel do BV cung cấp, không bắt buộc)."""
import json
import os
from datetime import datetime, date

import openpyxl


def doc_cau_hinh(thu_muc_dm):
    with open(os.path.join(thu_muc_dm, "cau_hinh.json"), encoding="utf-8") as f:
        return json.load(f)


def _doc_bang(duong_dan):
    """Đọc sheet đầu tiên: dòng 1 là tiêu đề. Trả về list dict (tiêu đề viết hoa)."""
    wb = openpyxl.load_workbook(duong_dan, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    tieu_de = [str(c or "").strip().upper() for c in next(it, [])]
    ds = []
    for r in it:
        if any(c not in (None, "") for c in r):
            ds.append({tieu_de[i]: r[i] for i in range(min(len(tieu_de), len(r)))})
    return ds


def _ngay(x):
    if isinstance(x, datetime):
        return x.date()
    if isinstance(x, date):
        return x
    s = str(x or "").strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y%m%d"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def doc_danh_muc(thu_muc_dm):
    dm = {}
    # học từ file raw BHXH (chay.py --hoc-mau): giá gây tê BHXH đã áp, máy ngoài phụ lục HĐ
    p = os.path.join(thu_muc_dm, "hoc_tu_bhxh.json")
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            hoc = json.load(f)
        if hoc.get("gia_gay_te"):
            dm["gia_gay_te_bhxh"] = {k: (float(v[0]), v[1]) for k, v in hoc["gia_gay_te"].items()}
        if hoc.get("may_ngoai_hd"):
            dm["may_ngoai_hd"] = set(hoc["may_ngoai_hd"])
        if hoc.get("dv_can_may"):
            dm["dv_can_may"] = set(hoc["dv_can_may"])
    p = os.path.join(thu_muc_dm, "nghi_phep.xlsx")
    if os.path.exists(p):
        dm["nghi_phep"] = []
        for r in _doc_bang(p):
            tu, den = _ngay(r.get("TU_NGAY")), _ngay(r.get("DEN_NGAY"))
            if r.get("MA_BAC_SI") and tu and den:
                dm["nghi_phep"].append(dict(MA_BAC_SI=str(r["MA_BAC_SI"]).strip(), TU=tu, DEN=den,
                                            LY_DO=str(r.get("LY_DO") or "")))
    p = os.path.join(thu_muc_dm, "may_hop_dong.xlsx")
    if os.path.exists(p):
        dm["may_hop_dong"] = {str(r["MA_MAY"]).strip() for r in _doc_bang(p) if r.get("MA_MAY")}
    p = os.path.join(thu_muc_dm, "gia_gay_te.xlsx")
    if os.path.exists(p):
        dm["gia_gay_te"] = {}
        for r in _doc_bang(p):
            try:
                dm["gia_gay_te"][str(r["MA_DICH_VU"]).strip()] = float(r["DON_GIA_GAY_TE"])
            except (KeyError, TypeError, ValueError):
                pass
    p = os.path.join(thu_muc_dm, "gia_tt22.json")
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            dm["gia_tt22"] = json.load(f).get("pl3", {})
    nv = doc_nhan_vien(thu_muc_dm)
    if nv:
        dm["nhan_vien"] = nv
        dm["chuc_danh"] = doc_chuc_danh(thu_muc_dm)
    return dm


def tao_file_mau(thu_muc_dm):
    """Tạo file mẫu (rỗng) để BV điền, nếu chưa có."""
    mau = {
        "nghi_phep_MAU.xlsx": ["MA_BAC_SI", "HO_TEN", "TU_NGAY", "DEN_NGAY", "LY_DO"],
        "may_hop_dong_MAU.xlsx": ["MA_MAY", "TEN_MAY", "GHI_CHU"],
        "gia_gay_te_MAU.xlsx": ["MA_DICH_VU", "TEN_DICH_VU", "DON_GIA_GAY_TE"],
    }
    for ten, cot in mau.items():
        p = os.path.join(thu_muc_dm, ten)
        if not os.path.exists(p):
            wb = openpyxl.Workbook()
            wb.active.append(cot)
            wb.save(p)


def nap_tt22(duong_dan_xlsx, thu_muc_dm):
    """Đọc Phụ lục III TT 22/2023/TT-BYT (bản .xlsx) -> danhmuc/gia_tt22.json.
    Khoá = STT theo TT 37 (4 số cuối mã DVKT của BV, VD 18.0120.0028 -> 28)."""
    wb = openpyxl.load_workbook(duong_dan_xlsx, read_only=True, data_only=True)
    ws = wb["Phụ lục III"] if "Phụ lục III" in wb.sheetnames else wb.worksheets[2]
    pl = {}
    for r in ws.iter_rows(values_only=True):
        try:
            stt = int(r[1])
        except (TypeError, ValueError, IndexError):
            continue
        pl[str(stt)] = [str(r[3] or "").strip(), r[4] if isinstance(r[4], (int, float)) else None,
                        str(r[5] or "").strip()]
    with open(os.path.join(thu_muc_dm, "gia_tt22.json"), "w", encoding="utf-8") as f:
        json.dump({"_nguon": "Phụ lục III Thông tư 22/2023/TT-BYT", "pl3": pl}, f, ensure_ascii=False, indent=0)
    return len(pl)


def nap_bien_ban(duong_dan_docx, nhan, thu_muc_dm):
    """Đọc bảng chuyên đề trong biên bản giám định BHXH (.docx) -> danhmuc/bhxh_ky_truoc.json.
    {nhan: {MA_CD: [nội dung, tổng chi từ chối, BHTT từ chối]}}. File này chứa số liệu nội bộ – không đưa lên mạng."""
    import re
    import zipfile
    x = zipfile.ZipFile(duong_dan_docx).read("word/document.xml").decode("utf-8")
    kq = {}
    for tr in re.findall(r"<w:tr[ >].*?</w:tr>", x, re.S):
        o = [re.sub(r"<[^>]+>", "", c).strip() for c in re.findall(r"<w:tc>.*?</w:tc>", tr, re.S)]
        if len(o) < 6 or not re.fullmatch(r"[A-Z]{2,3}[\w.]*\d[\w.]*", o[1]):
            continue
        tien = [float(re.sub(r"\D", "", v) or 0) for v in o[4:6]]
        cu = kq.get(o[1])
        kq[o[1]] = [o[2], tien[0] + (cu[1] if cu else 0), tien[1] + (cu[2] if cu else 0)]
    p = os.path.join(thu_muc_dm, "bhxh_ky_truoc.json")
    tat_ca = json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}
    tat_ca[nhan] = kq
    with open(p, "w", encoding="utf-8") as f:
        json.dump(tat_ca, f, ensure_ascii=False, indent=1)
    return len(kq)


def doc_ky_truoc(thu_muc_dm):
    p = os.path.join(thu_muc_dm, "bhxh_ky_truoc.json")
    return json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}


COT_NV = ["MACCHN", "HO_TEN", "TEN_KHOA", "CHUCDANH_NN", "PHAMVI_CM", "PHAMVI_CMBS", "TU_NGAY", "DEN_NGAY"]


def nap_nhan_vien(duong_dan_xlsx, thu_muc_dm):
    """Nạp FileNhanVienYTe (danh mục NVYT gửi BHXH) -> danhmuc/nhan_vien.xlsx.
    Chỉ giữ cột cần dùng (mã CCHN, họ tên, khoa, chức danh, phạm vi chuyên môn), bỏ CCCD, ngày sinh, mã BHXH."""
    ds = _doc_bang(duong_dan_xlsx)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NhanVien"
    ws.append(COT_NV)
    n = 0
    for r in ds:
        ma_ = str(r.get("MACCHN") or r.get("MÃ BÁC SĨ") or "").strip()
        if not ma_:
            continue
        ws.append([ma_, r.get("HO_TEN") or r.get("HỌ TÊN BÁC SĨ")] + [r.get(c) for c in COT_NV[2:]])
        n += 1
    wb.save(os.path.join(thu_muc_dm, "nhan_vien.xlsx"))
    return n


def doc_nhan_vien(thu_muc_dm):
    """{mã CCHN: (họ tên, khoa)} từ danhmuc/nhan_vien.xlsx (chấp nhận cả mẫu 'Mã bác sĩ' / 'Họ tên bác sĩ')."""
    p = os.path.join(thu_muc_dm, "nhan_vien.xlsx")
    if not os.path.exists(p):
        return {}
    nv = {}
    for r in _doc_bang(p):
        ma_ = str(r.get("MACCHN") or r.get("MÃ BÁC SĨ") or r.get("MA_BAC_SI") or "").strip()
        ten_ = r.get("HO_TEN") or r.get("HỌ TÊN BÁC SĨ")
        if ma_ and ten_:
            nv.setdefault(ma_, (str(ten_).strip(), str(r.get("TEN_KHOA") or "").strip()))
    return nv


def doc_chuc_danh(thu_muc_dm):
    """{mã CCHN: (chức danh NN, phạm vi CM)} – chức danh theo danh mục NVYT gửi BHXH: 1 bác sĩ, 3 điều dưỡng,
    4 hộ sinh, 5 kỹ thuật viên, 2 y sĩ..."""
    p = os.path.join(thu_muc_dm, "nhan_vien.xlsx")
    if not os.path.exists(p):
        return {}
    out = {}
    for r in _doc_bang(p):
        ma_ = str(r.get("MACCHN") or "").strip()
        if ma_ and r.get("CHUCDANH_NN") not in (None, ""):
            out.setdefault(ma_, (str(r.get("CHUCDANH_NN")).strip().split(".")[0], str(r.get("PHAMVI_CM") or "").strip()))
    return out

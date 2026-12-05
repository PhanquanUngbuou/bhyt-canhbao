"""Các KIỂU LUẬT dùng chung: phòng KHTH khai chuyên đề trong danhmuc/chuyen_de.xlsx, không cần lập trình.

Cú pháp ô MA_A / MA_B (điều kiện chọn dòng chi phí):
  - Nhiều điều kiện cách nhau bằng ";"  -> khớp MỘT trong các điều kiện (HOẶC)
  - Trong một điều kiện, nối bằng "&"   -> phải khớp TẤT CẢ (VÀ)
  - Đặt "!" trước để PHỦ ĐỊNH, ví dụ  !ten:hóa mô miễn dịch
  - Dạng điều kiện:
      18.0119.0028      đúng mã dịch vụ/thuốc/VTYT;  25.*  = mã bắt đầu bằng 25.
      ten:chữ           tên chi phí CÓ CHỨA chữ (không phân biệt hoa thường; dùng | để ghi nhiều chữ: ten:huyết đồ|tủy đồ)
      nhom:10           mã nhóm chi phí (MA_NHOM): 1 XN, 2 CĐHA, 4 thuốc, 7 máu, 8 PT, 10 VTYT, 15 giường, 18 thủ thuật
      duong:2.*         đường dùng thuốc (2.* = đường tiêm/truyền)
      bang:xml2         chỉ thuốc (xml2) hoặc bang:xml3 (DVKT, VTYT, giường)
      truong:TEN=gt     trường bất kỳ trong XML bằng giá trị gt (nhiều giá trị cách bằng |), ví dụ truong:PP_VO_CAM=4|
"""
import collections
import re

from .luat import cb, so, tg

NOI_TRU = ("03", "3", "04", "4", "09", "9")
NGOAI_TRU = ("01", "1", "02", "2")


# ------------------------------------------------------------------ bộ khớp điều kiện
def _ten(r):
    return r.get("TEN_DICH_VU") or r.get("TEN_THUOC") or r.get("TEN_VAT_TU") or ""


def _ma_cua(r):
    return [x for x in (r.get("MA_DICH_VU"), r.get("MA_THUOC"), r.get("MA_VAT_TU")) if x]


def _dk_don(dk):
    am = dk.startswith("!")
    dk = dk[1:].strip() if am else dk
    if ":" in dk and dk.split(":", 1)[0].lower() in ("ten", "nhom", "duong", "bang", "truong", "ma", "gia"):
        loai, gt = dk.split(":", 1)
        loai = loai.lower()
    else:
        loai, gt = "ma", dk
    gt = gt.strip()
    if loai == "ten":
        rx = re.compile(gt, re.I)
        f = lambda r: rx.search(_ten(r)) is not None
    elif loai == "nhom":
        f = lambda r: (r.get("MA_NHOM") or "") == gt
    elif loai == "duong":
        f = (lambda r: (r.get("DUONG_DUNG") or "").startswith(gt[:-1])) if gt.endswith("*") \
            else (lambda r: (r.get("DUONG_DUNG") or "") == gt)
    elif loai == "bang":
        f = lambda r: r.get("_BANG") == gt.lower()
    elif loai == "gia":  # gia:>=400000 | gia:<100000 | gia:414700 (đơn giá BV)
        m_ = re.match(r"(>=|<=|>|<|=)?\s*([\d.,]+)", gt)
        op = (m_.group(1) or "=") if m_ else "="
        nguong = float(m_.group(2).replace(".", "").replace(",", ".")) if m_ else -1
        so_ = lambda r: float(str(r.get("DON_GIA_BV") or r.get("DON_GIA_BH") or r.get("DON_GIA") or 0))
        f = {">=": lambda r: so_(r) >= nguong, "<=": lambda r: so_(r) <= nguong, ">": lambda r: so_(r) > nguong,
             "<": lambda r: so_(r) < nguong, "=": lambda r: abs(so_(r) - nguong) < 1}[op]
    elif loai == "truong":
        ten, _, vals = gt.partition("=")
        ds = set(vals.split("|"))
        f = lambda r: (r.get(ten.strip()) or "") in ds
    else:
        f = (lambda r: any(m.startswith(gt[:-1]) for m in _ma_cua(r))) if gt.endswith("*") \
            else (lambda r: gt in _ma_cua(r))
    return (lambda r: not f(r)) if am else f


def bien_dich(bieu_thuc):
    """Trả về hàm r -> bool. Ô trống -> None."""
    s = str(bieu_thuc or "").strip()
    if not s:
        return None
    hoac = []
    for tok in s.split(";"):
        tok = tok.strip()
        if not tok:
            continue
        va = [_dk_don(x.strip()) for x in tok.split("&") if x.strip()]
        hoac.append(lambda r, va=va: all(f(r) for f in va))
    return lambda r: any(f(r) for f in hoac)


# ------------------------------------------------------------------ tiện ích tính tiền
def tien(r, sl=None):
    sl = so(r.get("SO_LUONG")) if sl is None else sl
    dg = so(r.get("DON_GIA_BH") or r.get("DON_GIA"))
    tl = so(r.get("TYLE_TT_DV") or r.get("TYLE_TT_BH") or 100) / 100
    return sl * dg * tl


def _ngay(r):
    return (r.get("NGAY_YL") or "")[:8]


def _dung_doi_tuong(h, doi_tuong):
    d = (doi_tuong or "").lower()
    lk = h.get("MA_LOAI_KCB") or ""
    if d.startswith("nội") or d.startswith("noi"):
        return lk in NOI_TRU
    if d.startswith("ngoại") or d.startswith("ngoai"):
        return lk in NGOAI_TRU
    return True


def _trong_pham_vi(a, b, pham_vi):
    p = (pham_vi or "Cùng ngày").lower()
    if "y lệnh" in p or "y lenh" in p:
        return a.get("NGAY_YL") == b.get("NGAY_YL")
    if "đợt" in p or "dot" in p:
        return True
    if "thực hiện" in p or "thuc hien" in p:  # cùng ngày thực hiện y lệnh (NGAY_TH_YL, thiếu thì lấy NGAY_YL)
        th = lambda r: (r.get("NGAY_TH_YL") or r.get("NGAY_YL") or "")[:8]
        return th(a) == th(b)
    m_ = re.search(r"(\d+)\s*phút", p)
    if m_:  # ±N phút giữa 2 thời điểm y lệnh
        ta, tb = tg(a.get("NGAY_YL")), tg(b.get("NGAY_YL"))
        return bool(ta and tb and abs((ta - tb).total_seconds()) <= int(m_.group(1)) * 60)
    if "±1" in p or "+-1" in p or "1 ngày" in p:
        ta, tb = tg(_ngay(a)), tg(_ngay(b))
        return bool(ta and tb and abs((ta - tb).days) <= 1)
    return _ngay(a) == _ngay(b)


def _hang(ctx, lk):
    return ctx.dv[lk] + ctx.th[lk]


def _tru(cd, r, mac_dinh):
    """Số tiền trừ (tổng chi) cho dòng r theo cột CACH_TRU."""
    c = (cd.get("CACH_TRU") or "").lower()
    if "không" in c or "khong" in c:
        return 0.0
    if "cố định" in c or "co dinh" in c:
        return so(cd.get("GIA_THAY_THE")) * so(r.get("SO_LUONG")) * so(r.get("TYLE_TT_DV") or 100) / 100
    if "chênh" in c or "chenh" in c:  # chỉ được thanh toán bằng giá GIA_THAY_THE -> trừ phần chênh
        gia = so(r.get("DON_GIA_BV") or r.get("DON_GIA"))
        return max(0.0, gia - so(cd.get("GIA_THAY_THE"))) * so(r.get("SO_LUONG")) * so(r.get("TYLE_TT_DV") or 100) / 100
    return mac_dinh


# ------------------------------------------------------------------ các kiểu luật
def kieu_cung_ngay(ctx, cd):
    """Dòng A bị trừ khi trong phạm vi có dòng B (DVKT nằm trong quy trình DVKT khác, tách mã...)."""
    # MA_B có thể kèm "@khong_kem: <điều kiện C>": trong phạm vi mà có dòng C thì KHÔNG cảnh báo
    # (vd NS đại trực tràng + gây mê khác là đúng khi cùng ngày có soi thực quản – dạ dày)
    phan = re.split(r"@kh[oô]ng_k[eè]m:", str(cd["MA_B"]), maxsplit=1, flags=re.I)
    b_, c_ = phan[0], (phan[1] if len(phan) > 1 else "")
    A, B, C = bien_dich(cd["MA_A"]), bien_dich(b_), bien_dich(c_)
    chenh = "chênh" in (cd.get("CACH_TRU") or "").lower()
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")):
            continue
        rs = _hang(ctx, lk)
        bs = [r for r in rs if B(r)]
        if not bs:
            continue
        cs = [r for r in rs if C(r)] if C else []
        for a in rs:
            if not A(a):
                continue
            kem = [b for b in bs if b is not a and _trong_pham_vi(a, b, cd.get("PHAM_VI"))]
            if not kem:
                continue
            if any(c is not a and _trong_pham_vi(a, c, cd.get("PHAM_VI")) for c in cs):
                continue
            if chenh:
                gia = so(cd.get("GIA_THAY_THE"))
                gt = max(tien(a) + tien(kem[0]) - gia, 0)
                v = lambda x: f"{x:,.0f}".replace(",", ".")
                ly_do = (f"Tính 2 dòng: {_ten(a)[:60]} {v(tien(a))} đ + {_ten(kem[0])[:40]} {v(tien(kem[0]))} đ "
                         f"= {v(tien(a) + tien(kem[0]))} đ. BHXH chỉ trả {v(gia)} đ cho cả hai → trừ {v(gt)} đ. "
                         f"({cd.get('LY_DO') or ''})")
            else:
                gt = _tru(cd, a, tien(a))
                ly_do = f"{cd.get('LY_DO') or ''} – kèm: {_ten(kem[0])[:60]}".strip(" –")
            out.append(cb(h, a, gt, ly_do,
                          them={"Ten_CP_lien_quan": _ten(kem[0]), "Ngay_YL_lien_quan": kem[0].get("NGAY_YL")}))
    return out


def kieu_phai_di_kem(ctx, cd):
    """Dòng A bị trừ khi trong phạm vi KHÔNG có dòng B (cản quang không có chụp, ABO không truyền máu...)."""
    A, B = bien_dich(cd["MA_A"]), bien_dich(cd["MA_B"])
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")):
            continue
        rs = _hang(ctx, lk)
        bs = [r for r in rs if B(r)]
        for a in rs:
            if A(a) and not any(b is not a and _trong_pham_vi(a, b, cd.get("PHAM_VI")) for b in bs):
                out.append(cb(h, a, _tru(cd, a, tien(a)), cd.get("LY_DO") or "Không có chi phí đi kèm bắt buộc",
                              gia_tri_lien_quan=tien(a)))
    return out


def kieu_vuot_so_luong(ctx, cd):
    """Tổng số lượng của từng mã A trong phạm vi (ngày / đợt) vượt NGUONG -> trừ phần vượt.
    Có MA_B: chỉ xét những ngày (hoặc đợt) có chi phí B (VD định nhóm máu chỉ xét ngày có truyền máu)."""
    A, B = bien_dich(cd["MA_A"]), bien_dich(cd.get("MA_B"))
    nguong = so(cd.get("NGUONG") or 1)
    theo_dot = "đợt" in (cd.get("PHAM_VI") or "").lower()
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")):
            continue
        ngay_b = {_ngay(r) for r in _hang(ctx, lk) if B(r)} if B else None
        if ngay_b is not None and not ngay_b:
            continue
        nhom = collections.defaultdict(list)
        for r in _hang(ctx, lk):
            if A(r) and (ngay_b is None or theo_dot or _ngay(r) in ngay_b):
                nhom[((_ma_cua(r) or [""])[0], "" if theo_dot else _ngay(r))].append(r)
        for (ma, d), rs in nhom.items():
            tong = sum(so(r.get("SO_LUONG")) for r in rs)
            if tong <= nguong:
                continue
            vuot = tong - nguong
            # trừ dần từ dòng sau cùng
            for r in sorted(rs, key=lambda r: r.get("NGAY_YL") or "", reverse=True):
                if vuot <= 0:
                    break
                k = min(vuot, so(r.get("SO_LUONG")))
                out.append(cb(h, r, _tru(cd, r, tien(r, k)),
                              f"{cd.get('LY_DO') or 'Vượt số lượng'}: {tong:g} lần {'trong đợt' if theo_dot else 'trong ngày'}, tối đa {nguong:g}",
                              gia_tri_lien_quan=tien(r), them={"So_luong_Giamtru": k, "Tong_SL_trong Ngay YL": tong}))
                vuot -= k
    return out


def _benh_cua(h):
    return [x.strip().upper() for x in re.split(r"[;,]", f"{h.get('MA_BENH_CHINH') or ''};{h.get('MA_BENH_KT') or ''}") if x.strip()]


def _ap_dung_benh(h, ma_benh):
    """Ô MA_BENH ở các kiểu (trừ THEO_BENH): trống = mọi bệnh; 'C34;C15' = chỉ hồ sơ có mã này;
    '!C34;C15' = chỉ hồ sơ KHÔNG có mã nào trong danh sách."""
    s = str(ma_benh or "").strip()
    if not s:
        return True
    am = s.startswith("!")
    ds = [x.strip().upper() for x in re.split(r"[;,\s]+", s.lstrip("!")) if x.strip()]
    khop = any(b.startswith(d) for b in _benh_cua(h) for d in ds)
    return not khop if am else khop


def kieu_khoang_cach(ctx, cd):
    """A lặp lại cách lần trước (cùng người bệnh, kể cả đợt cũ trong CSDL) dưới NGUONG ngày/giờ -> trừ.
    MA_BENH (tuỳ chọn) giới hạn nhóm bệnh áp dụng, xem _ap_dung_benh."""
    A = bien_dich(cd["MA_A"])
    nguong = so(cd.get("NGUONG"))
    gio = "giờ" in (cd.get("DON_VI_NGUONG") or "").lower() or "gio" in (cd.get("DON_VI_NGUONG") or "").lower()
    ls = collections.defaultdict(list)
    for r in ctx.lich_su_tat_ca():
        if A(r):
            t = tg(r.get("NGAY_YL"))
            if t:
                ls[r["_MA_BN"]].append((t, r.get("MA_LK")))
    for v in ls.values():
        v.sort()
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")) or not _ap_dung_benh(h, cd.get("MA_BENH")):
            continue
        for r in _hang(ctx, lk):
            t = tg(r.get("NGAY_YL"))
            if not (A(r) and t):
                continue
            truoc = [x for x in ls[h.get("MA_BN")] if x[0] < t]
            if not truoc:
                continue
            t0 = truoc[-1][0]
            kc = (t - t0).total_seconds() / 3600 if gio else (t.date() - t0.date()).days
            if kc < nguong:
                out.append(cb(h, r, _tru(cd, r, tien(r)),
                              f"{cd.get('LY_DO') or 'Khoảng cách ngắn'}: lần trước {t0:%d/%m/%Y %H:%M}, cách {kc:.0f} {'giờ' if gio else 'ngày'} (< {nguong:g})",
                              them={"Khoang_cach": round(kc), "Ngay_YL_dot_truoc": t0}))
    return out


def kieu_theo_benh(ctx, cd):
    """A chỉ được thanh toán khi hồ sơ có mã bệnh thuộc danh sách MA_BENH (bắt đầu bằng). Không có -> trừ."""
    A = bien_dich(cd["MA_A"])
    ds = [x.strip().upper() for x in re.split(r"[;,\s]+", str(cd.get("MA_BENH") or "")) if x.strip()]
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")):
            continue
        benh = [x.strip().upper() for x in re.split(r"[;,]", f"{h.get('MA_BENH_CHINH') or ''};{h.get('MA_BENH_KT') or ''}") if x.strip()]
        hop_le = any(b.startswith(d) for b in benh for d in ds)
        if hop_le:
            continue
        for r in _hang(ctx, lk):
            if A(r):
                gt = _tru(cd, r, tien(r))
                if not gt and "chênh" in (cd.get("CACH_TRU") or "").lower():
                    continue  # đã thanh toán đúng giá thay thế
                out.append(cb(h, r, gt,
                              f"{cd.get('LY_DO') or 'Mã bệnh không thuộc điều kiện thanh toán'} (mã bệnh: {';'.join(benh)})",
                              them=_them_benh(cd)))
    return out


def _them_benh(cd):
    t = {}
    if cd.get("DANH_DAU"):
        t["Danh_dau"] = cd["DANH_DAU"]
    if "chênh" in (cd.get("CACH_TRU") or "").lower():
        t["CP_TD"] = cd.get("DANH_DAU") or "Giá thay thế"
        t["Don_gia_TD"] = so(cd.get("GIA_THAY_THE"))
    return t or None


def kieu_tru_co_dinh(ctx, cd):
    """Mọi dòng A (đúng đối tượng) đều bị trừ: toàn bộ hoặc mức cố định GIA_THAY_THE / đơn vị."""
    A = bien_dich(cd["MA_A"])
    out = []
    for lk, h in ctx.hs.items():
        if not _dung_doi_tuong(h, cd.get("DOI_TUONG")):
            continue
        for r in _hang(ctx, lk):
            if A(r):
                out.append(cb(h, r, _tru(cd, r, tien(r)), cd.get("LY_DO") or "", gia_tri_lien_quan=tien(r)))
    return out


KIEU = {
    "CUNG_NGAY": kieu_cung_ngay,
    "PHAI_DI_KEM": kieu_phai_di_kem,
    "VUOT_SO_LUONG": kieu_vuot_so_luong,
    "KHOANG_CACH": kieu_khoang_cach,
    "THEO_BENH": kieu_theo_benh,
    "TRU_CO_DINH": kieu_tru_co_dinh,
}

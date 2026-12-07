"""Tìm thông tin trong chính dữ liệu XML (XML3/4/5) giúp NVYT giải trình từng dòng cảnh báo.

Nguyên tắc:
- App CHỈ cung cấp thông tin, KHÔNG kết luận đồng ý hay không đồng ý trừ: NVYT xem và tự quyết định.
- Chỉ viết câu gợi ý khi tìm thấy bằng chứng thật trong XML; không có thì để trống (không ghi "xxx", không bịa).
- Câu ngắn, cá thể hoá theo từng người bệnh, dùng "-->", không trích điều khoản trong ngoặc.
- Kết quả gắn vào c["gt"] = {"de_xuat" (chỉ dùng nội bộ để thống kê), "can_cu", "du_thao"};
  file tổng hợp chỉ hiện 2 cột: thông tin tìm thấy + câu gợi ý.
"""
import re

KHONG = "Không đồng ý trừ"
MOT_PHAN = "Không đồng ý trừ một phần"
DONG_Y = "Đồng ý trừ"
CAN_BS = "Cần BS xác nhận"
SUA = "Sửa dữ liệu trước khi gửi"


def _ng(s):
    s = str(s or "")
    return f"{s[6:8]}/{s[4:6]}" if len(s) >= 8 else ""


def _so(v):
    try:
        return float(str(v).replace(",", ".").strip())
    except (TypeError, ValueError):
        return None


def _gon(x):
    """1.0 -> '1', 1.35 -> '1,35'"""
    if x is None:
        return ""
    return (f"{x:g}").replace(".", ",")


def _gt(de_xuat, can_cu="", du_thao=""):
    return {"de_xuat": de_xuat, "can_cu": can_cu.strip(), "du_thao": du_thao.strip()}


class _Kho:
    """Đọc XML4/XML5 theo MA_LK một lần, dùng lại cho mọi chuyên đề."""

    def __init__(self, con):
        self.con = con
        self._x4, self._x5, self._x3 = {}, {}, {}

    def x4(self, lk):
        if lk not in self._x4:
            self._x4[lk] = [dict(r) for r in self.con.execute(
                "SELECT MA_DICH_VU, TEN_CHI_SO, GIA_TRI, DON_VI_DO, KET_LUAN, NGAY_KQ FROM XML4 WHERE MA_LK=?", (lk,))]
        return self._x4[lk]

    def x5(self, lk):
        if lk not in self._x5:
            self._x5[lk] = [dict(r) for r in self.con.execute(
                "SELECT DIEN_BIEN_LS, HOI_CHAN, PHAU_THUAT, THOI_DIEM_DBLS FROM XML5 WHERE MA_LK=? "
                "ORDER BY THOI_DIEM_DBLS", (lk,))]
        return self._x5[lk]

    def x3(self, lk):
        if lk not in self._x3:
            self._x3[lk] = [dict(r) for r in self.con.execute(
                "SELECT MA_DICH_VU, TEN_DICH_VU, MA_NHOM, NGAY_YL, NGAY_TH_YL FROM XML3 WHERE MA_LK=? "
                "AND TEN_DICH_VU<>''", (lk,))]
        return self._x3[lk]

    def chi_so(self, lk, ten_chi_so=None, ma_dv_like=None):
        """[(giá trị số, đơn vị, NGAY_KQ)] theo tên chỉ số hoặc mã DV (XN một giá trị)."""
        ra, thay = [], set()
        for r in self.x4(lk):
            if ten_chi_so and not re.search(ten_chi_so, r["TEN_CHI_SO"] or "", re.I):
                continue
            if ma_dv_like and not (re.search(ma_dv_like, r["MA_DICH_VU"] or "") and not (r["TEN_CHI_SO"] or "")):
                continue
            v = _so(r["GIA_TRI"])
            k = (v, r["NGAY_KQ"])
            if v is None or k in thay:
                continue
            thay.add(k)
            ra.append((v, r["DON_VI_DO"] or "", r["NGAY_KQ"] or ""))
        return sorted(ra, key=lambda x: x[2])


def _gan(ds, ngay, truoc=3, sau=0):
    """Lọc kết quả trong khoảng [ngày YL - truoc ngày, ngày YL + sau ngày] (so theo yyyymmdd thô)."""
    from datetime import datetime, timedelta
    try:
        d = datetime.strptime(str(ngay)[:8], "%Y%m%d")
    except ValueError:
        return []
    a, b = (d - timedelta(days=truoc)).strftime("%Y%m%d"), (d + timedelta(days=sau)).strftime("%Y%m%d")
    return [x for x in ds if a <= str(x[2])[:8] <= b]


# ------------------------------------------------------------------ XN.TK.0002 – giải phẫu bệnh
_VT_DONG = re.compile(r"^\s*(\d{1,2})\s*[,.)/\-]\s*([^:\n]{2,80}?)\s*:", re.M)
_VT_SO = re.compile(r"(\d+)\s*vị\s*trí", re.I)


def _ket_qua_gpb(kho, lk, ma_dv, ngay_yl):
    """Kết luận GPB đầu tiên có NGAY_KQ >= ngày y lệnh của đúng dịch vụ."""
    kl = sorted({(r["NGAY_KQ"] or "", r["KET_LUAN"] or "") for r in kho.x4(lk)
                 if r["MA_DICH_VU"] == ma_dv and (r["KET_LUAN"] or "").strip()})
    for nkq, k in kl:
        if nkq[:8] >= str(ngay_yl)[:8]:
            return nkq, k.strip()
    return None, None


def _gpb(c, kho):
    d = c["dong"] or {}
    lk = (c["hs"] or {}).get("MA_LK") or d.get("MA_LK")
    tong = _so(c["them"].get("Tong_SL_trong Ngay YL")) or _so(d.get("SO_LUONG")) or 0
    tru = _so(c["them"].get("So_luong_Giamtru")) or 0
    nkq, kl = _ket_qua_gpb(kho, lk, d.get("MA_DICH_VU"), d.get("NGAY_YL"))
    if not kl:
        return _gt(CAN_BS, "Chưa thấy kết luận GPB trong XML4 cho lần chỉ định này")
    vt = []
    for so, ten in _VT_DONG.findall(kl):
        if ten.strip() not in vt:
            vt.append(ten.strip())
    n = len(vt)
    if not n:
        m = _VT_SO.search(kl)
        n = int(m.group(1)) if m else 0
    trich = kl.replace("\n", " ")[:300]
    can_cu = f"Kết quả GPB ngày {_ng(nkq)}: {trich}"
    if n <= 1:
        return _gt(CAN_BS, can_cu + " (kết luận không tách vị trí)")
    ds_vt = "; ".join(vt) if vt else f"{n} vị trí"
    if n >= tong:
        return _gt(KHONG, can_cu,
                   f"Bệnh phẩm gồm {n} vị trí riêng biệt ({ds_vt}), mỗi vị trí làm 1 mẫu và có kết luận riêng "
                   f"--> SL {_gon(tong)} đúng theo số mẫu bệnh phẩm.")
    giu = n
    return _gt(MOT_PHAN, can_cu + f" | Kết luận có {n} vị trí, đang tính SL {_gon(tong)}",
               f"Bệnh phẩm gồm {n} vị trí riêng biệt ({ds_vt}), có kết luận riêng từng vị trí "
               f"--> đề nghị thanh toán {n} mẫu.")


# ------------------------------------------------------------------ PT.TK.0002 – phương pháp vô cảm
_ME = re.compile(r"gây mê|mê nội khí quản|mê NKQ|mê tĩnh mạch|mask thanh quản", re.I)
_TE = re.compile(r"gây tê|tê tủy sống|tê tuỷ sống|tê ngoài màng cứng|tê đám rối|tê tại chỗ", re.I)


def _vo_cam(c, kho):
    d = c["dong"] or {}
    lk = (c["hs"] or {}).get("MA_LK") or d.get("MA_LK")
    ngay = str(d.get("NGAY_TH_YL") or d.get("NGAY_YL") or "")[:8]
    ten = d.get("TEN_DICH_VU") or ""
    van = []
    for r in kho.x5(lk):
        if str(r["THOI_DIEM_DBLS"] or "")[:8] != ngay:
            continue
        for k in ("PHAU_THUAT", "DIEN_BIEN_LS"):
            t = r[k] or ""
            m = _ME.search(t) or _TE.search(t)
            if m:
                van.append((m.group(0).lower(), t[max(0, m.start() - 60): m.end() + 60].replace("\n", " ").strip()))
    loai = c["them"].get("Loai") or ""
    me = [v for v in van if _ME.search(v[0])]
    te = [v for v in van if _TE.search(v[0])]
    if loai.startswith("Chỉ mổ"):
        cc = ("DV không có giá gây tê trong danh mục giá phê duyệt (chỉ có giá gây mê); "
              "HIS đang ghi PP_VO_CAM = 4, mã gây mê là 1")
        if me:
            cc += f" | Bệnh án ngày {_ng(ngay)}: …{me[0][1]}…"
        return _gt(SUA, cc)
    if me and not te:
        return _gt(KHONG, f"Bệnh án ngày {_ng(ngay)}: …{me[0][1]}…",
                   f"{ten} ngày {_ng(ngay)} thực hiện dưới gây mê (ghi trong bệnh án) --> thanh toán theo giá gây mê.")
    if te and not me:
        return _gt(DONG_Y, f"Bệnh án ngày {_ng(ngay)}: …{te[0][1]}…")
    return _gt(CAN_BS, "DV có giá gây tê riêng; bệnh án trong XML5 không ghi rõ gây mê hay gây tê"
               if not van else f"Bệnh án ghi cả gây mê và gây tê: …{van[0][1]}…")


# ------------------------------------------------------------------ XN.TK.0009 – LDL-C
def _ldl(c, kho):
    tg = _so(c["them"].get("Triglycerid_mmol_L"))
    if tg is None:
        return _gt(CAN_BS, "Không thấy kết quả Triglycerid cùng ngày trong XML4")
    if tg > 4.5:
        return _gt(KHONG, f"Triglycerid {_gon(tg)} mmol/L",
                   f"Triglycerid {_gon(tg)} mmol/L > 4,5 --> không tính được LDL-C bằng công thức Friedewald, "
                   f"phải định lượng trực tiếp.")
    return _gt(DONG_Y, f"Triglycerid {_gon(tg)} mmol/L (≤ 4,5, tính được LDL-C bằng công thức)")


# ------------------------------------------------------------------ KT93 – Pro-calcitonin
_NK = re.compile(r"^(A4[01]|R65|R57|J1[2-8]|J80|J85|J86|K65|K81\.0|K83\.0|N10|N39\.0|T81\.4|L03|A49)")
_SOT = re.compile(r"(?:Nhiệt độ\s*:\s*|sốt\s*)(\d{2}(?:[.,]\d)?)\s*(?:°|độ)", re.I)


def _pct(c, kho):
    d, h = c["dong"] or {}, c["hs"] or {}
    lk, ngay = h.get("MA_LK") or d.get("MA_LK"), d.get("NGAY_YL")
    ds = []
    sot = []
    for r in kho.x5(lk):
        for m in _SOT.finditer(r["DIEN_BIEN_LS"] or ""):
            v = _so(m.group(1))
            if v and v >= 38:
                sot.append((v, "", r["THOI_DIEM_DBLS"] or ""))
    sot = _gan(sot, ngay, 3, 0)
    if sot:
        v = max(sot)
        ds.append(f"sốt {_gon(v[0])}°C ngày {_ng(v[2])}")
    bc = _gan(kho.chi_so(lk, r"^Số lượng bạch cầu$"), ngay, 3, 0)
    tt = [x for x in _gan(kho.chi_so(lk, r"Trung tính"), ngay, 3, 0) if x[1] == "%"]
    crp = _gan(kho.chi_so(lk, ma_dv_like=r"^23\.0055\.|CRP"), ngay, 3, 0)
    if not crp:
        crp = _gan([(v, u, n) for v, u, n in kho.chi_so(lk, r"CRP")], ngay, 3, 0)
    if bc and (bc[-1][0] > 10 or bc[-1][0] < 4):
        ds.append(f"BC {_gon(bc[-1][0])} G/L ngày {_ng(bc[-1][2])}")
    if tt and tt[-1][0] >= 80:
        ds.append(f"BC trung tính {_gon(tt[-1][0])}%")
    if crp and crp[-1][0] > 10:
        ds.append(f"CRP {_gon(crp[-1][0])} mg/L")
    benh = [m.strip() for m in str(d.get("MA_BENH") or h.get("MA_BENH_KT") or "").split(";") if _NK.match(m.strip())]
    cd = {}
    for p in str(h.get("CHAN_DOAN_RV") or "").split(";"):
        if "-" in p:
            cd[p.split("-", 1)[0].strip()] = p.split("-", 1)[1].strip()
    if benh:
        ds.append("chẩn đoán " + ", ".join(cd.get(b, b) for b in benh))
    if not ds:
        return _gt(CAN_BS, "Không thấy sốt, BC/CRP tăng hay chẩn đoán nhiễm khuẩn quanh ngày chỉ định trong XML")
    return _gt(KHONG, "; ".join(ds),
               f"BN {', '.join(ds)} --> nghi nhiễm khuẩn nặng, chỉ định PCT để đánh giá mức độ nhiễm khuẩn "
               f"và quyết định dùng/điều chỉnh kháng sinh.")


# ------------------------------------------------------------------ XN.KH.0002 – định nhóm máu
_XAM_LAN = re.compile(r"sinh thiết[^,;]*(dưới|gan|phổi|thận|xương|tụy|tuỵ|vú|tuyến|kim lõi)|nút mạch|can thiệp|TACE|"
                      r"đốt sóng|RFA|dẫn lưu|đặt (?:stent|catheter|buồng|port)|^(phẫu thuật|cắt) |nong ", re.I)
_IT_RUI_RO = re.compile(r"không sinh thiết|chọc hút|nội soi", re.I)


def _nhom_mau(c, kho):
    d, h = c["dong"] or {}, c["hs"] or {}
    lk, ngay = h.get("MA_LK") or d.get("MA_LK"), str(d.get("NGAY_YL") or "")[:8]
    tt = []
    for r in kho.x3(lk):
        t = r["TEN_DICH_VU"] or ""
        n = str(r["NGAY_TH_YL"] or r["NGAY_YL"] or "")[:8]
        if n >= ngay and _XAM_LAN.search(t) and not _IT_RUI_RO.search(t):
            tt.append((n, t))
    tt.sort()
    hb = kho.chi_so(lk, r"^Huyết sắc tố$")
    hb_min = min(hb) if hb else None
    ds_cc = []
    if tt:
        ds_cc.append(f"{tt[0][1]} ngày {_ng(tt[0][0])}")
    if hb_min and hb_min[0] < 90:
        ds_cc.append(f"Hb thấp nhất {_gon(hb_min[0])} g/L ngày {_ng(hb_min[2])}")
    if not ds_cc:
        cc = f"Hb thấp nhất {_gon(hb_min[0])} g/L" if hb_min else ""
        return _gt(CAN_BS, (cc + "; " if cc else "") + "không thấy thủ thuật xâm lấn sau ngày chỉ định trong XML3")
    if tt and hb_min and hb_min[0] < 90:
        dt = (f"BN thiếu máu (Hb {_gon(hb_min[0])} g/L), có chỉ định {tt[0][1].lower()} ngày {_ng(tt[0][0])} "
              f"--> định nhóm máu để sẵn sàng truyền máu khi cần.")
    elif tt:
        dt = (f"Chuẩn bị {tt[0][1].lower()} ngày {_ng(tt[0][0])}, thủ thuật có nguy cơ chảy máu "
              f"--> định nhóm máu để sẵn sàng truyền máu khi cần.")
    else:
        dt = f"BN thiếu máu, Hb {_gon(hb_min[0])} g/L ngày {_ng(hb_min[2])} --> định nhóm máu chuẩn bị truyền máu."
    return _gt(KHONG, "; ".join(ds_cc), dt)


# ------------------------------------------------------------------ XN.SC.0011 – chất chỉ điểm u
_K_DA = re.compile(r"(ung thư|\bK\b|carcinoma)[^;]{0,40}(đã (điều trị|ĐT|phẫu thuật|PT|mổ|hóa|xạ)|sau (điều trị|mổ|PT))", re.I)
_K_NGHI = re.compile(r"\b(TD|theo dõi|nghi|nghi ngờ)\s*(K|ung thư|u ác)", re.I)
_LANH = re.compile(r"viêm|lành tính|quá sản|u tuyến|u phế bào|u cơ mỡ|không có u|không thấy (tế bào )?(u|ác)|lao", re.I)


def _cd_rv(h):
    return [p.strip() for p in str(h.get("CHAN_DOAN_RV") or "").split(";") if p.strip()]


def _marker(c, kho):
    d, h = c["dong"] or {}, c["hs"] or {}
    lk = h.get("MA_LK") or d.get("MA_LK")
    ten = re.sub(r"^Định lượng\s*", "", (d.get("TEN_DICH_VU") or "")).split("(")[0].strip()
    cds = _cd_rv(h)
    kl = sorted({(r["NGAY_KQ"] or "", (r["KET_LUAN"] or "").strip()) for r in kho.x4(lk)
                 if str(r["MA_DICH_VU"] or "").startswith("25.") and (r["KET_LUAN"] or "").strip()})
    gpb = f"GPB ngày {_ng(kl[-1][0])}: {kl[-1][1][:150]}" if kl else ""
    da = next((x for x in cds if _K_DA.search(x)), None)
    if da:
        cd = da.split("-", 1)[-1].strip()
        return _gt(KHONG, f"Chẩn đoán: {cd}",
                   f"BN {cd}, đang theo dõi sau điều trị --> định lượng {ten} để phát hiện sớm tái phát, di căn.")
    nghi = next((x for x in cds if _K_NGHI.search(x)), None)
    if nghi:
        cd = nghi.split("-", 1)[-1].strip()
        if kl and _LANH.search(kl[-1][1]):
            return _gt(CAN_BS, f"Chẩn đoán: {cd} | {gpb} (GPB lành tính)")
        return _gt(KHONG, f"Chẩn đoán: {cd}" + (f" | {gpb}" if gpb else ""),
                   f"BN vào viện chẩn đoán {cd}, chưa có GPB tại thời điểm chỉ định "
                   f"--> định lượng {ten} phục vụ chẩn đoán xác định.")
    return _gt(CAN_BS, "Chẩn đoán: " + "; ".join(x.split("-", 1)[-1].strip() for x in cds[:3]) + (f" | {gpb}" if gpb else ""))


# ------------------------------------------------------------------ CD.KC.0003 – PET/CT
_HC_PET = re.compile(r"hội chẩn[^\n]{0,40}PET|PET[^\n]{0,40}hội chẩn", re.I)


def _pet(c, kho):
    d, h = c["dong"] or {}, c["hs"] or {}
    lk, ngay = h.get("MA_LK") or d.get("MA_LK"), str(d.get("NGAY_YL") or "")[:8]
    truoc = [r for r in kho.x5(lk) if str(r["THOI_DIEM_DBLS"] or "")[:8] <= ngay]
    hc = [r for r in truoc if _HC_PET.search((r["DIEN_BIEN_LS"] or "") + "\n" + (r["HOI_CHAN"] or ""))]
    if hc:
        return _gt(CAN_BS, f"Có hội chẩn chụp PET/CT ngày {_ng(hc[-1]['THOI_DIEM_DBLS'])}")
    hc = [r for r in truoc if (r["HOI_CHAN"] or "").strip()]
    if hc:
        return _gt(CAN_BS, f"Có hội chẩn ngày {_ng(hc[-1]['THOI_DIEM_DBLS'])}")
    return _gt(CAN_BS)

# ================================================================== tiện ích chung cho đợt 1, 2
def _lk_ngay(c):
    d, h = c["dong"] or {}, c["hs"] or {}
    return h.get("MA_LK") or d.get("MA_LK"), str(d.get("NGAY_YL") or "")[:8]


def _gio(s):
    s = str(s or "")
    return f"{s[8:10]}:{s[10:12]} {s[6:8]}/{s[4:6]}" if len(s) >= 12 else _ng(s)


def _chan_doan(h, n=3):
    return "; ".join(x.split("-", 1)[-1].strip() for x in _cd_rv(h)[:n])


_PHU_DINH = re.compile(r"(không|ko|chưa|hết|đỡ|giảm|bớt|ngừng|cai)\s*$", re.I)
_NHAN = re.compile(r"-?\s*(Sinh hiệu|Khám toàn thân|Khám bộ phận|Chẩn đoán|Quá trình bệnh lý|Hướng xử lý|"
                   r"Chế độ dinh dưỡng|Chế độ chăm sóc)\s*:", re.I)


def _cat(v, a, b):
    """Đoạn trích gọn, không cắt giữa chữ, bỏ nhãn trường của bệnh án."""
    while a > 0 and not v[a - 1].isspace():
        a -= 1
    while b < len(v) and not v[b].isspace():
        b += 1
    return re.sub(r"\s+", " ", _NHAN.sub(" ", v[a:b])).strip(" -,.")


def _tim_x5(kho, lk, rx, tu=None, den=None, cot=("DIEN_BIEN_LS", "HOI_CHAN", "PHAU_THUAT"), rong=70):
    """[(thời điểm, đoạn trích, [từ khoá])] diễn biến khớp rx (bỏ câu phủ định) trong khoảng ngày [tu, den]."""
    ra = []
    for r in kho.x5(lk):
        t = str(r["THOI_DIEM_DBLS"] or "")
        if (tu and t[:8] < tu) or (den and t[:8] > den):
            continue
        for k in cot:
            v = r[k] or ""
            ms = [m for m in rx.finditer(v) if not _PHU_DINH.search(v[max(0, m.start() - 12): m.start()])]
            if ms:
                tk = list(dict.fromkeys(m.group(0).strip().lower() for m in ms))
                ra.append((t, _cat(v, max(0, ms[0].start() - rong), ms[0].end() + rong), tk))
                break
    return ra


_VIET_HOA = {"hfnc": "thở oxy dòng cao HFNC", "nkq": "đặt NKQ", "crrt": "lọc máu liên tục"}


def _tk(x5, n=3, bo=()):
    """Gom từ khoá tìm thấy (không trùng, bỏ từ lặp lại tên dịch vụ) thành cụm ngắn."""
    out = []
    for _, _, tk in x5:
        for k in tk:
            k = _VIET_HOA.get(k, k)
            if k not in out and k not in bo:
                out.append(k)
    return ", ".join(out[:n])


def _tim_kl(kho, lk, rx, ma_dv=r"^2[0-9]\.|^25\.|^18\.|^19\.|^20\.|^21\."):
    """[(NGAY_KQ, đoạn trích)] kết luận XN/CĐHA/GPB có chứa rx."""
    ra, thay = [], set()
    for r in kho.x4(lk):
        v = r["KET_LUAN"] or ""
        m = rx.search(v)
        if m and v not in thay:
            thay.add(v)
            ra.append((r["NGAY_KQ"] or "", _cat(v, max(0, m.start() - 60), m.end() + 80)))
    return sorted(ra)


def _ngay_cong(ngay, so):
    from datetime import datetime, timedelta
    try:
        return (datetime.strptime(ngay[:8], "%Y%m%d") + timedelta(days=so)).strftime("%Y%m%d")
    except ValueError:
        return ngay


def _x2(kho, lk):
    if not hasattr(kho, "_x2"):
        kho._x2 = {}
    if lk not in kho._x2:
        kho._x2[lk] = [dict(r) for r in kho.con.execute(
            "SELECT TEN_THUOC, NGAY_YL, SO_LUONG, CACH_DUNG FROM XML2 WHERE MA_LK=?", (lk,))]
    return kho._x2[lk]


def _noi(*ds):
    return " | ".join(x for x in ds if x)


# ------------------------------------------------------------------ XN.SC.0004 – đông máu
_CHONG_DONG = re.compile(r"heparin|enoxaparin|lovenox|fraxiparin|rivaroxaban|xarelto|apixaban|dabigatran|"
                         r"warfarin|sintrom|acenocoumarol|clopidogrel|aspirin|ticagrelor", re.I)
_GAN = re.compile(r"xơ gan|ung thư gan|K gan|suy gan|viêm gan|di căn gan|M gan|vàng da|rối loạn đông máu", re.I)


def _dong_mau(c, kho):
    lk, ngay = _lk_ngay(c)
    h = c["hs"] or {}
    tt = []
    for r in kho.x3(lk):
        n = str(r["NGAY_TH_YL"] or r["NGAY_YL"] or "")[:8]
        t = r["TEN_DICH_VU"] or ""
        if n >= ngay and (str(r["MA_NHOM"]) == "8" or (_XAM_LAN.search(t) and not _IT_RUI_RO.search(t))):
            tt.append((n, t))
    tt.sort()
    tc = _gan(kho.chi_so(lk, r"^Số lượng tiểu cầu$"), ngay, 3, 0)
    cd = sorted({(r["NGAY_YL"][:8], r["TEN_THUOC"]) for r in _x2(kho, lk)
                 if _CHONG_DONG.search(r["TEN_THUOC"] or "") and str(r["NGAY_YL"] or "")[:8] <= ngay})
    gan = _GAN.search(str(h.get("CHAN_DOAN_RV") or ""))
    tt_cc = f"Có {tt[0][1]} ngày {_ng(tt[0][0])}" if tt else ""
    tc_cc = f"tiểu cầu {_gon(tc[-1][0])} G/L ngày {_ng(tc[-1][2])}" if tc and tc[-1][0] < 100 else ""
    cd_cc = f"đang dùng {cd[-1][1]} (từ {_ng(cd[0][0])})" if cd else ""
    gan_cc = f"chẩn đoán có {gan.group(0)}" if gan else ""
    cc = _noi(tt_cc, tc_cc, cd_cc, gan_cc)
    if not cc:
        return _gt(CAN_BS)
    if tt:
        dt = f"Đánh giá đông máu trước {tt[0][1].lower()} ngày {_ng(tt[0][0])}"
        them = [x for x in (tc_cc, cd_cc, gan_cc) if x]
        dt += (", BN " + ", ".join(them) if them else "") + " --> cần XN đông máu để đảm bảo an toàn thủ thuật."
    else:
        dt = "BN " + ", ".join(x for x in (tc_cc, cd_cc, gan_cc) if x) + " --> theo dõi nguy cơ chảy máu, cần XN đông máu."
    return _gt(KHONG, cc, dt)


# ------------------------------------------------------------------ DV.AG.0005_5 – hoá trị liên tục
_PHAC_DO = re.compile(r"(HXĐT|phác đồ|PĐ)\s*:?\s*([A-Za-z0-9+\-/ ]{3,25}?)\s*(chu kỳ|CK|chu ky)\s*(\d+)", re.I)


def _hoa_tri_lt(c, kho):
    lk, ngay = _lk_ngay(c)
    ht = sorted({(str(r[0] or ""), str(r[1] or "")) for r in kho.con.execute(
        "SELECT NGAY_TH_YL, NGAY_KQ FROM XML3 WHERE MA_LK=? AND TEN_DICH_VU LIKE 'Hóa trị liên tục%' "
        "AND substr(NGAY_YL,1,8) BETWEEN ? AND ?", (lk, _ngay_cong(ngay, -1), ngay))})
    ds = [f"{_gio(a)} → {_gio(b)}" for a, b in ht if a]
    pd = None
    for r in kho.x5(lk):
        if str(r["THOI_DIEM_DBLS"] or "")[:8] in (ngay, _ngay_cong(ngay, -1)):
            m = _PHAC_DO.search(r["DIEN_BIEN_LS"] or "")
            if m:
                pd = f"{m.group(2).strip()} chu kỳ {m.group(4)}"
    fu = sorted({r["TEN_THUOC"] for r in _x2(kho, lk) if re.search(r"fluorouracil|5-?FU|biluracil", r["TEN_THUOC"] or "", re.I)
                 and str(r["NGAY_YL"])[:8] in (ngay, _ngay_cong(ngay, -1))})
    cc = _noi(("Giờ chạy máy theo HIS: " + "; ".join(ds)) if ds else "",
              f"Phác đồ {pd}" if pd else "", ("Thuốc truyền liên tục: " + ", ".join(fu)) if fu else "")
    return _gt(CAN_BS, cc)


# ------------------------------------------------------------------ DV.TK.0001/0008, XN.TK.0001 – thừa SL trong ngày
def _thua_trong_ngay(c, kho):
    d = c["dong"] or {}
    lk, ngay = _lk_ngay(c)
    tong = _so(c["them"].get("Tong_SL_trong Ngay YL")) or _so(d.get("SO_LUONG")) or 0
    lan = sorted({(str(r["NGAY_YL"] or ""), str(r["NGAY_TH_YL"] or "")) for r in kho.x3(lk)
                  if r["MA_DICH_VU"] == d.get("MA_DICH_VU") and str(r["NGAY_YL"] or "")[:8] == ngay})
    gio = ("Giờ y lệnh: " + ", ".join(_gio(a)[:5] for a, _ in lan)) if len(lan) > 1 else ""
    # kết quả tế bào/GPB cùng ngày có tách vị trí không
    vt, kl_cc = [], ""
    for r in sorted({(x["NGAY_KQ"] or "", (x["KET_LUAN"] or "").strip()) for x in kho.x4(lk)
                     if str(x["MA_DICH_VU"] or "").startswith("25.") and (x["KET_LUAN"] or "").strip()}):
        if r[0][:8] >= ngay and r[0][:8] <= _ngay_cong(ngay, 7) and not re.match(r"^Số GPB", r[1], re.I):
            vt = list(dict.fromkeys(t.strip() for _, t in _VT_DONG.findall(r[1])))
            if not vt:
                m = _VT_SO.search(r[1]) or re.search(r"cả\s*(\d+)\s*vị\s*trí", r[1], re.I)
                vt = [None] * int(m.group(1)) if m else []
            kl_cc = f"Kết quả tế bào/GPB ngày {_ng(r[0])}: {r[1].replace(chr(10), ' ')[:250]}"
            break
    cc = _noi(gio, kl_cc)
    if len(vt) >= 2:
        ten_vt = f" ({'; '.join(vt)})" if all(vt) else ""
        dt = (f"Làm {len(vt)} vị trí riêng biệt{ten_vt}, kết quả ghi rõ {len(vt)} vị trí "
              f"--> SL {_gon(min(tong, len(vt)))} đúng theo số vị trí thực hiện.")
        return _gt(KHONG, cc, dt)
    return _gt(CAN_BS, cc)


# ------------------------------------------------------------------ PT.SC.0002 – nội soi TMH
_TMH = re.compile(r"nuốt nghẹn|nuốt vướng|nuốt đau|khàn tiếng|khó thở thanh quản|nghẹn|sặc|ho kéo dài|"
                  r"hạch cổ|chảy máu mũi|ngạt mũi|ù tai|đau họng|nấc", re.I)


def _noi_soi_tmh(c, kho):
    lk, ngay = _lk_ngay(c)
    h = c["hs"] or {}
    tc = _tim_x5(kho, lk, _TMH, _ngay_cong(ngay, -7), ngay, rong=50)
    cd = _chan_doan(h)
    kl = [(n, k) for n, k in ((r["NGAY_KQ"] or "", (r["KET_LUAN"] or "").strip()) for r in kho.x4(lk)
          if re.search(r"^0?2\.|^03\.|^20\.", str(r["MA_DICH_VU"] or "")) and (r["KET_LUAN"] or "").strip())
          if n[:8] == ngay and re.search(r"họng|thanh quản|vòm|xoang|mũi|amidan", k, re.I)]
    cc = _noi(f"Chẩn đoán: {cd}", f"Bệnh án ngày {_ng(tc[-1][0])}: …{tc[-1][1]}…" if tc else "",
              f"Kết luận nội soi: {kl[0][1][:200]}" if kl else "")
    k_dau_co = re.search(r"thực quản|hạ họng|thanh quản|vòm|khoang miệng|lưỡi|amidan|tuyến giáp|đầu cổ|hạch cổ", cd, re.I)
    if k_dau_co and tc:
        dt = (f"BN {cd.split(';')[0].strip()}, có {_tk(tc)} --> nội soi TMH đánh giá vùng họng, thanh quản, "
              f"loại trừ tổn thương phối hợp vùng đầu cổ.")
        return _gt(KHONG, cc, dt)
    return _gt(CAN_BS, cc)


# ------------------------------------------------------------------ CD.SC.0002 – CT 64-128 dãy
_K = re.compile(r"\bK\b|ung thư|carcinoma|sarcoma|lymphoma|u lympho|di căn|\bM\s?(gan|phổi|xương|não|hạch)|"
                r"ác tính|TD K|theo dõi K|nghi K", re.I)


def _ct64(c, kho):
    lk, ngay = _lk_ngay(c)
    h = c["hs"] or {}
    cd = [x.split("-", 1)[-1].strip() for x in _cd_rv(h) if _K.search(x.split("-", 1)[-1])]
    hc = _tim_x5(kho, lk, _K, None, ngay, cot=("HOI_CHAN",), rong=60)
    gpb = _tim_kl(kho, lk, re.compile(r"carcinoma|sarcoma|lymphoma|di căn|ác tính", re.I), r"^25\.")
    cc = _noi(("Chẩn đoán: " + "; ".join(cd[:2])) if cd else "",
              f"Hội chẩn ngày {_ng(hc[-1][0])}: …{hc[-1][1]}…" if hc else "",
              f"GPB ngày {_ng(gpb[-1][0])}: {gpb[-1][1][:150]}" if gpb else "")
    if cd or gpb or hc:
        ly = cd[0] if cd else ("ung thư theo kết quả GPB" if gpb else f"đã hội chẩn ngày {_ng(hc[-1][0])} nghi ung thư")
        return _gt(KHONG, cc, f"BN {ly} --> chụp CT 64 dãy đánh giá giai đoạn, tái phát, di căn để lập kế hoạch điều trị.")
    return _gt(CAN_BS, cc)


# ------------------------------------------------------------------ đợt 2: thuốc, XN, giường
_DC_XUONG = re.compile(r"di căn xương|M xương|M cột sống|tổn thương xương|hủy xương|huỷ xương|C79\.5|tăng canxi", re.I)


def _zoledronic(c, kho):
    lk, ngay = _lk_ngay(c)
    h = c["hs"] or {}
    cd = [x.split("-", 1)[-1].strip() for x in _cd_rv(h) if _DC_XUONG.search(x)]
    kl = _tim_kl(kho, lk, _DC_XUONG)
    ca = _gan(kho.chi_so(lk, r"^-? ?Calci"), ngay, 7, 0)
    x5 = _tim_x5(kho, lk, _DC_XUONG, None, ngay, rong=50)
    cc = _noi(("Chẩn đoán: " + "; ".join(cd)) if cd else "", f"Kết quả ngày {_ng(kl[-1][0])}: …{kl[-1][1]}…" if kl else "",
              f"Bệnh án ngày {_ng(x5[-1][0])}: …{x5[-1][1]}…" if x5 else "",
              f"Calci {_gon(ca[-1][0])} {ca[-1][1]}" if ca else "")
    if cd or kl or x5:
        return _gt(KHONG, cc, "BN ung thư di căn xương (có trong " + ("chẩn đoán" if cd else "kết quả CĐHA/bệnh án")
                   + ") --> dùng Zoledronic phòng biến chứng xương theo chỉ định.")
    return _gt(CAN_BS, cc)


_NAO_GAN = re.compile(r"não gan|hôn mê gan|West Haven|lơ mơ|lú lẫn|lẫn lộn|rối loạn ý thức|ngủ gà|run vẫy", re.I)


def _lola(c, kho):
    lk, ngay = _lk_ngay(c)
    nh3 = _gan(kho.chi_so(lk, r"NH3|Amoniac|Ammoniac"), ngay, 3, 0)
    if not nh3:
        ma = {r["MA_DICH_VU"] for r in kho.x3(lk) if re.search(r"NH3|amoniac|ammoniac", r["TEN_DICH_VU"] or "", re.I)}
        for m in ma:
            nh3 += _gan(kho.chi_so(lk, ma_dv_like="^" + re.escape(m) + "$"), ngay, 3, 0)
    x5 = _tim_x5(kho, lk, _NAO_GAN, _ngay_cong(ngay, -3), ngay, rong=50)
    gan = _GAN.search(str((c["hs"] or {}).get("CHAN_DOAN_RV") or ""))
    cc = _noi(f"NH3 {_gon(nh3[-1][0])} {nh3[-1][1]} ngày {_ng(nh3[-1][2])}" if nh3 else "",
              f"Bệnh án ngày {_ng(x5[-1][0])}: …{x5[-1][1]}…" if x5 else "",
              f"Chẩn đoán có {gan.group(0)}" if gan else "")
    if x5 and (gan or nh3):
        return _gt(KHONG, cc, f"BN có biểu hiện bệnh não gan ({_tk(x5)}) --> chỉ định L-Ornithin L-Aspartat.")
    return _gt(CAN_BS, cc)


def _egfr(c, kho):
    lk, _ = _lk_ngay(c)
    d, h = c["dong"] or {}, c["hs"] or {}
    phoi = [x.split("-", 1)[-1].strip() for x in _cd_rv(h) if x.startswith("C34")
            or (re.search(r"phổi", x, re.I) and not re.search(r"(di căn|M)\s*phổi|viêm phổi", x, re.I))]
    gpb = _tim_kl(kho, lk, re.compile(r"carcinoma[^.;]{0,40}phổi|phổi[^.;]{0,40}carcinoma|không tế bào nhỏ|adenocarcinoma", re.I), r"^25\.")
    benh = [m for m in str(d.get("MA_BENH") or "").split(";") if m.startswith("C34")]
    cc = _noi(("Chẩn đoán: " + "; ".join(phoi)) if phoi else "", ("Mã bệnh dòng XN có " + ", ".join(benh)) if benh else "",
              f"GPB ngày {_ng(gpb[-1][0])}: {gpb[-1][1][:150]}" if gpb else "")
    if phoi or benh:
        ly = phoi[0] if phoi else "có mã K phổi (" + ", ".join(benh) + ")" + (", GPB carcinoma không tế bào nhỏ" if gpb else "")
        return _gt(KHONG, cc, f"BN {ly} --> XN đột biến EGFR để lựa chọn điều trị đích.")
    return _gt(CAN_BS, cc)


def _scc(c, kho):
    lk, _ = _lk_ngay(c)
    gpb = _tim_kl(kho, lk, re.compile(r"(carcinoma|ung thư biểu mô)\s*(tế bào )?vảy|squamous", re.I), r"^25\.")
    cd = [x.split("-", 1)[-1].strip() for x in _cd_rv(c["hs"] or {}) if re.search(r"vảy|squamous", x, re.I)]
    cc = _noi(("Chẩn đoán: " + "; ".join(cd)) if cd else "", f"GPB ngày {_ng(gpb[-1][0])}: {gpb[-1][1][:150]}" if gpb else "")
    if cd or gpb:
        return _gt(KHONG, cc, "BN ung thư biểu mô tế bào vảy (theo GPB) --> định lượng SCC theo dõi điều trị, phát hiện tái phát.")
    co = re.search(r"cổ tử cung|CTC|vòm|thanh quản|hạ họng|khoang miệng|lưỡi|thực quản|âm hộ|dương vật|da\b|xoang",
                   _chan_doan(c["hs"] or {}, 5), re.I)
    return _gt(CAN_BS, _noi(f"Chẩn đoán: {_chan_doan(c['hs'] or {})}",
                            f"Chẩn đoán có K {co.group(0)} (nhóm được làm SCC nếu GPB là biểu mô vảy)" if co else "",
                            "không thấy kết quả GPB biểu mô vảy trong XML4 của đợt này"))


_TIM = re.compile(r"đau ngực|tức ngực|khó thở|hồi hộp|ngất|tụt huyết áp|sốc|loạn nhịp|rung nhĩ|suy tim|"
                  r"SpO2\s*:?\s*[5-8]\d\s*%|thở kém|nhồi máu", re.I)


def _troponin(c, kho):
    lk, ngay = _lk_ngay(c)
    x5 = _tim_x5(kho, lk, _TIM, _ngay_cong(ngay, -1), ngay, rong=50)
    tn = _gan(kho.chi_so(lk, ma_dv_like="^" + re.escape(str((c["dong"] or {}).get("MA_DICH_VU") or "-")) + "$"), ngay, 0, 1)
    cd = [x.split("-", 1)[-1].strip() for x in _cd_rv(c["hs"] or {}) if re.match(r"I\d|R07|R57|A41|N1[78]", x)]
    cc = _noi(f"Bệnh án ngày {_ng(x5[-1][0])}: …{x5[-1][1]}…" if x5 else "",
              ("Chẩn đoán: " + "; ".join(cd)) if cd else "", f"Troponin {_gon(tn[-1][0])} {tn[-1][1]}" if tn else "")
    if x5 or cd:
        ly = _tk(x5) if x5 else cd[0]
        return _gt(KHONG, cc, f"BN {ly} --> định lượng Troponin để loại trừ tổn thương cơ tim cấp.")
    return _gt(CAN_BS, cc)


def _hba1c(c, kho):
    lk, ngay = _lk_ngay(c)
    dtd = [x.split("-", 1)[-1].strip() for x in _cd_rv(c["hs"] or {}) if re.match(r"E1[0-4]", x) or re.search(r"đái tháo đường|ĐTĐ", x)]
    gl = [x for x in kho.chi_so(lk, r"Glucose") if x[0] >= 7]
    x5 = _tim_x5(kho, lk, re.compile(r"đái tháo đường|ĐTĐ|tiểu đường", re.I), None, ngay, rong=40)
    cc = _noi(("Chẩn đoán: " + "; ".join(dtd)) if dtd else "", f"Glucose {_gon(gl[0][0])} mmol/L ngày {_ng(gl[0][2])}" if gl else "",
              f"Bệnh án: …{x5[-1][1]}…" if x5 else "")
    if dtd or x5:
        return _gt(KHONG, cc, "BN đã chẩn đoán đái tháo đường (ghi trong bệnh án) --> HbA1c đánh giá kiểm soát đường huyết.")
    return _gt(CAN_BS, cc)


def _cd20(c, kho):
    lk, _ = _lk_ngay(c)
    kl = _tim_kl(kho, lk, re.compile(r"CD\s?20", re.I))
    x5 = _tim_x5(kho, lk, re.compile(r"CD\s?20\s*\(?\s*\+|CD\s?20\s*dương", re.I), rong=40)
    cc = _noi(f"Kết quả ngày {_ng(kl[-1][0])}: …{kl[-1][1]}…" if kl else "", f"Bệnh án: …{x5[-1][1]}…" if x5 else "")
    if (kl and re.search(r"CD\s?20\s*\(?\s*(\+|dương)", kl[-1][1], re.I)) or x5:
        return _gt(KHONG, cc, "HMMD CD20 dương tính --> chỉ định Rituximab đúng hướng dẫn.")
    return _gt(CAN_BS, cc or "Không thấy kết quả CD20 trong XML (có thể làm ở BV khác, cần kèm phiếu)")


_HS = re.compile(r"thở máy|NKQ|nội khí quản|HFNC|thở oxy dòng cao|vận mạch|noradrenalin|adrenalin|dobutamin|"
                 r"lọc máu|CRRT|sốc|ngừng tuần hoàn|SpO2\s*:?\s*[5-8]\d\s*%", re.I)


def _hstc(c, kho):
    lk, ngay = _lk_ngay(c)
    x5 = _tim_x5(kho, lk, _HS, ngay, ngay, rong=50)
    vm = sorted({r["TEN_THUOC"] for r in _x2(kho, lk) if str(r["NGAY_YL"])[:8] == ngay
                 and re.search(r"noradrenalin|adrenalin|dobutamin|dopamin|levonor", r["TEN_THUOC"] or "", re.I)})
    cc = _noi(f"Bệnh án ngày {_ng(ngay)}: …{x5[0][1]}…" if x5 else "", ("Thuốc vận mạch: " + ", ".join(vm)) if vm else "")
    if x5 or vm:
        ly = ", ".join(([f"dùng vận mạch ({', '.join(vm)})"] if vm else []) + ([_tk(x5)] if x5 else []))
        return _gt(KHONG, cc, f"Ngày {_ng(ngay)} BN {ly} --> cần theo dõi, điều trị hồi sức tích cực.")
    return _gt(CAN_BS, cc)


_AN_THAN = re.compile(r"kích thích|vật vã|lẫn lộn|mê sảng|co giật|cai rượu|an thần|không ngủ|mất ngủ|thở máy|"
                      r"nội soi|chọc|sinh thiết|kích động|đau nhiều", re.I)


def _thuoc_me(c, kho):
    lk, ngay = _lk_ngay(c)
    x5 = _tim_x5(kho, lk, _AN_THAN, ngay, ngay, rong=60)
    cc = f"Bệnh án ngày {_ng(x5[0][0])}: …{x5[0][1]}…" if x5 else ""
    if x5 and _tk(x5, bo=('an thần',)):
        return _gt(KHONG, cc, f"BN {_tk(x5, bo=('an thần',))} --> dùng thuốc an thần điều trị triệu chứng, không phải gây mê cho PTTT.")
    return _gt(CAN_BS, cc)


_VET = re.compile(r"vết mổ|vết thương|loét|sùi loét|hoại tử|dẫn lưu|chân catheter|mở thông|hậu môn nhân tạo|"
                  r"nhiễm trùng|rỉ dịch|chảy dịch|thay băng", re.I)


def _thay_bang(c, kho):
    lk, ngay = _lk_ngay(c)
    x5 = _tim_x5(kho, lk, _VET, _ngay_cong(ngay, -1), ngay, rong=50)
    pt = sorted((str(r["NGAY_TH_YL"] or r["NGAY_YL"] or "")[:8], r["TEN_DICH_VU"]) for r in kho.x3(lk)
                if str(r["MA_NHOM"]) == "8" and str(r["NGAY_TH_YL"] or r["NGAY_YL"] or "")[:8] <= ngay)
    cc = _noi(f"Bệnh án ngày {_ng(x5[-1][0])}: …{x5[-1][1]}…" if x5 else "", f"{pt[-1][1]} ngày {_ng(pt[-1][0])}" if pt else "")
    if x5 and _tk(x5, bo=('thay băng',)):
        return _gt(KHONG, cc, f"BN có {_tk(x5, bo=('thay băng',))} --> thay băng chăm sóc tại chỗ.")
    return _gt(CAN_BS, cc)



SOAN = {
    "XN.TK.0002": _gpb,
    "PT.TK.0002": _vo_cam,
    "XN.TK.0009": _ldl,
    "KT93": _pct,
    "XN.KH.0002": _nhom_mau,
    "XN.SC.0011": _marker,
    "CD.KC.0003": _pet,
    # đợt 1
    "XN.SC.0004": _dong_mau,
    "DV.AG.0005_5": _hoa_tri_lt,
    "DV.TK.0001": _thua_trong_ngay,
    "DV.TK.0008": _thua_trong_ngay,
    "XN.TK.0001": _thua_trong_ngay,
    "PT.SC.0002": _noi_soi_tmh,
    "CD.SC.0002": _ct64,
    # đợt 2
    "TH.KC.0003": _zoledronic,
    "TH.SC.0003": _lola,
    "TT39.GEN": _egfr,
    "TT39.SCC": _scc,
    "XN.SC.0019": _troponin,
    "KT02P1": _hba1c,
    "TH.SC.0051": _cd20,
    "TG.KH.0001": _hstc,
    "TH.CC.0002": _thuoc_me,
    "DV.SQ.0001": _thay_bang,
}


def soan(con, kq):
    """Gắn c['gt'] cho các dòng thuộc chuyên đề đã có mẫu soạn. Trả về {MA_CD: {"có thông tin": n, "có câu gợi ý": n}}."""
    kho = _Kho(con)
    tk = {}
    for ma, (meta, ds, loi) in kq.items():
        f = SOAN.get(ma)
        if not f or not ds:
            continue
        dem = tk.setdefault(ma, {})
        for c in ds:
            try:
                c["gt"] = f(c, kho)
            except Exception as e:  # một dòng lỗi không làm hỏng cả lượt chạy
                c["gt"] = _gt(CAN_BS, f"Lỗi khi đọc căn cứ: {e}")
            for k, co in (("dòng", True), ("có thông tin", c["gt"]["can_cu"]), ("có câu gợi ý", c["gt"]["du_thao"])):
                if co:
                    dem[k] = dem.get(k, 0) + 1
    return tk

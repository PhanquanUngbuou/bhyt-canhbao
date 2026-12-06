"""Bộ luật cảnh báo nguy cơ xuất toán, mô phỏng các chuyên đề BHXH TP Hà Nội đã áp cho BV.

Mỗi luật nhận NguCanh (dữ liệu đợt cần soát + lịch sử) và trả về danh sách Canh_bao.
Nhóm luật:
  - "Tự động": sai về thống kê/khai báo, BHXH kết luận ngay trên dữ liệu điện tử -> nên sửa trước khi gửi.
  - "Cần xem": phụ thuộc chỉ định/bệnh án -> khoa xác nhận, bổ sung hồ sơ hoặc sửa.
  - "Nhắc": lỗi quy trình không thấy hết trên XML -> kiểm tra giấy tờ.
Số tiền là ƯỚC TÍNH theo cách BHXH đã trừ ở các quý trước.
"""
import collections
import re
from datetime import datetime, timedelta

LUAT = []


def luat(ma, ten, nhom, can_cu):
    def boc(fn):
        LUAT.append(dict(ma=ma, ten=ten, nhom=nhom, can_cu=can_cu, fn=fn))
        return fn
    return boc


# ---------------------------------------------------------------- tiện ích
def so(x):
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return 0.0


def tg(s):
    s = (s or "").strip()
    for fmt, n in (("%Y%m%d%H%M", 12), ("%Y%m%d", 8)):
        try:
            return datetime.strptime(s[:n], fmt)
        except ValueError:
            pass
    return None


def ngay(r):
    return (r.get("NGAY_YL") or "")[:8]


def ten(r):
    return r.get("TEN_DICH_VU") or r.get("TEN_THUOC") or r.get("TEN_VAT_TU") or ""


def ma(r):
    return r.get("MA_DICH_VU") or r.get("MA_THUOC") or r.get("MA_VAT_TU") or ""


def theo_ngay(ds):
    d = collections.defaultdict(list)
    for r in ds:
        d[ngay(r)].append(r)
    return d


def co(pattern, s):
    return re.search(pattern, s or "", re.I) is not None


class NguCanh:
    """Dữ liệu cho một lần soát."""

    def __init__(self, con, ma_lks, cau_hinh, danh_muc):
        self.cau_hinh = cau_hinh
        self.dm = danh_muc
        q = ",".join("?" * len(ma_lks)) if ma_lks else "''"

        def lay(bang):
            if not con.execute("SELECT 1 FROM sqlite_master WHERE name=?", (bang,)).fetchone():
                return collections.defaultdict(list)
            d = collections.defaultdict(list)
            for k in range(0, len(ma_lks), 900):
                phan = ma_lks[k:k + 900]
                for r in con.execute(f'SELECT * FROM "{bang}" WHERE MA_LK IN ({",".join("?" * len(phan))})', phan):
                    d[r["MA_LK"]].append(dict(r))
            return d

        self.hs = {k: v[0] for k, v in lay("XML1").items()}
        self.dv = lay("XML3")
        self.th = lay("XML2")
        for d, bang in ((self.dv, "xml3"), (self.th, "xml2")):
            for ds in d.values():
                for r in ds:
                    r["_BANG"] = bang
        self.con = con
        self._ls = None
        self.mau = {}  # mẫu BHXH (tru_phim, khoa...) – soat.py gán

    def lich_su_tat_ca(self):
        """Mọi dòng XML2 + XML3 trong CSDL (các lần nhập trước), kèm _MA_BN. Dùng cho luật khoảng cách."""
        if self._ls is None:
            self._ls = []
            for bang, cot in (("XML3", "a.MA_DICH_VU, a.MA_VAT_TU, a.TEN_DICH_VU, a.TEN_VAT_TU"),
                              ("XML2", "a.MA_THUOC, a.TEN_THUOC, a.DUONG_DUNG")):
                if not self.con.execute("SELECT 1 FROM sqlite_master WHERE name=?", (bang,)).fetchone():
                    continue
                for r in self.con.execute(f"SELECT a.MA_LK, a.MA_NHOM, a.NGAY_YL, a.SO_LUONG, {cot}, b.MA_BN AS _MA_BN "
                                          f"FROM {bang} a JOIN XML1 b ON a.MA_LK=b.MA_LK"):
                    d = dict(r)
                    d["_BANG"] = bang.lower()
                    self._ls.append(d)
        return self._ls

    def lich_su_xml1(self):
        """Toàn bộ XML1 trong CSDL (để soát trùng thời gian giữa các đợt)."""
        return [dict(r) for r in self.con.execute(
            "SELECT MA_LK, MA_BN, MA_THE_BHYT, HO_TEN, NGAY_VAO, NGAY_RA, MA_LOAI_KCB FROM XML1")]

    def lich_su_thuoc(self, mau_ten):
        rows = self.con.execute(
            "SELECT a.MA_LK, a.TEN_THUOC, a.NGAY_YL, a.SO_LUONG, b.MA_BN FROM XML2 a JOIN XML1 b ON a.MA_LK=b.MA_LK "
            "WHERE lower(a.TEN_THUOC) LIKE ?", (f"%{mau_ten.lower()}%",))
        return [dict(r) for r in rows]


def cb(hs, dong=None, giam_tru=0.0, ghi_chu="", gia_tri_lien_quan=None, them=None):
    """Tạo 1 cảnh báo. Giảm trừ BHTT tính theo tỷ lệ T_BHTT/THANH_TIEN_BH của dòng chi phí."""
    gt_bh = 0.0
    if dong is not None and giam_tru:
        tt = so(dong.get("THANH_TIEN_BH"))
        bh = so(dong.get("T_BHTT"))
        ty_le = bh / tt if tt else so(dong.get("MUC_HUONG")) / 100
        gt_bh = giam_tru * ty_le
    elif giam_tru and hs:
        tc = so(hs.get("T_TONGCHI_BH"))
        gt_bh = giam_tru * (so(hs.get("T_BHTT")) / tc if tc else 0.8)
    return dict(hs=hs, dong=dong, giam_tru=round(giam_tru), giam_tru_bh=round(gt_bh), ghi_chu=ghi_chu, them=them or {},
                gia_tri=gia_tri_lien_quan if gia_tri_lien_quan is not None else (so(dong.get("THANH_TIEN_BH")) if dong else 0))


# ================================================================ LUẬT
@luat("KT221", "Giường thống kê thừa so với số ngày điều trị", "Tự động",
      "Điểm a, b khoản 1 Điều 4c TT 35/2016/TT-BYT (sửa bởi TT 39/2024/TT-BYT)")
def giuong_thua(ctx):
    ch = ctx.cau_hinh["giuong"]
    out = []
    for lk, h in ctx.hs.items():
        if h.get("MA_LOAI_KCB") not in ("03", "3"):
            continue
        beds = [r for r in ctx.dv[lk] if r.get("MA_NHOM") == "15"]
        if not beds:
            continue
        vao, ra = tg(h.get("NGAY_VAO_NOI_TRU") or h.get("NGAY_VAO")), tg(h.get("NGAY_RA"))
        if not vao or not ra:
            continue
        hieu = (ra.date() - vao.date()).days
        cong1 = h.get("MA_LOAI_RV") in ch["cong_1_khi_ma_loai_rv"] or h.get("KET_QUA_DTRI") in ch["cong_1_khi_ket_qua_dtri"]
        toi_da = max(hieu + (1 if cong1 else 0), 1)
        sl = sum(so(r.get("SO_LUONG")) for r in beds)
        if sl > toi_da + 0.01:
            thua = sl - toi_da
            # trừ vào ngày giường cuối cùng (BHXH thường trừ ngày ra)
            dong = sorted(beds, key=lambda r: r.get("NGAY_YL") or "")[-1]
            dg = so(dong.get("DON_GIA_BH")) * so(dong.get("TYLE_TT_DV") or 100) / 100
            if cong1:
                cach = (f"vào {vao:%d/%m}, ra {ra:%d/%m}: {ra:%d} − {vao:%d} + 1 = {toi_da} ngày "
                        "(được cộng 1 vì tử vong, nặng xin về hoặc chuyển viện)")
            elif hieu < 1:
                cach = f"vào và ra trong ngày {ra:%d/%m}: tối đa 1 ngày (nếu điều trị trên 4 giờ)"
            else:
                cach = (f"vào {vao:%d/%m}, ra {ra:%d/%m}: ngày ra − ngày vào = {toi_da} ngày "
                        "(ra viện bình thường không được cộng 1)")
            out.append(cb(h, dong, thua * dg,
                          f"Tính {sl:g} ngày giường, được tối đa {toi_da}: {cach}. Thừa {thua:g} ngày, trừ vào ngày giường cuối."
                          + (f" HIS đang ghi số ngày điều trị = {h.get('SO_NGAY_DTRI')} (đếm cả ngày vào lẫn ngày ra)."
                             if str(h.get("SO_NGAY_DTRI") or "") == str(hieu + 1) and not cong1 else "")))
    return out


@luat("DV.AG.0005_5", "Hoá trị liên tục bằng máy tính ở 2 ngày liền nhau", "Cần xem",
      "QĐ 3338/QĐ-BYT ngày 09/09/2013 (quy trình KT ung bướu) – BHXH trừ thừa số lượng Q3/2026")
def hoa_tri_lien_tuc(ctx, cd=None):
    ma_ht = [x.strip() for x in str((cd or {}).get("MA_A") or "").split(";") if x.strip()] \
        or ctx.cau_hinh["ma_dv"]["hoa_tri_lien_tuc"]
    out = []
    for lk, h in ctx.hs.items():
        rows = sorted([r for r in ctx.dv[lk] if r.get("MA_DICH_VU") in ma_ht], key=lambda r: r.get("NGAY_YL") or "")
        truoc = None
        for r in rows:
            t = tg(r.get("NGAY_YL"))
            if truoc and t and (t.date() - truoc.date()).days == 1:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"Đã tính ngày {truoc:%d/%m}; 1 đợt truyền liên tục 46-48h có thể chỉ được tính 1 lần"))
                truoc = None  # cặp đã ghép
            else:
                truoc = t
    return out


def _tg_xml4(ctx, lk):
    """Kết quả Triglycerid (mmol/L) trong XML4 của hồ sơ; None nếu không có."""
    try:
        rows = ctx.con.execute("SELECT GIA_TRI, DON_VI_DO, TEN_CHI_SO, MA_DICH_VU FROM XML4 WHERE MA_LK=?", (lk,)).fetchall()
    except Exception:
        return []
    out = []
    for g, dv, t, m in rows:
        if co("triglycerid", t) or str(m or "").startswith("23.0158"):
            v = so(g)
            if v and "mg" in (dv or "").lower():
                v = v / 88.5
            if v:
                out.append(v)
    return out


@luat("XN.TK.0009", "LDL-C nội suy (làm cùng Cholesterol TP + HDL + Triglycerid)", "Cần xem",
      "BHXH giảm trừ LDL có kết quả tính toán từ XN khác (điểm b khoản 4 Điều 4 TT 35/2016)")
def ldl(ctx):
    """QĐ 374/QĐ-BYT (05/02/2026, hiệu lực 01/7/2026) quy trình 63: LDL-C TÍNH TOÁN từ Cholesterol TP, Triglycerid,
    HDL-C khi Triglycerid <= 4,5 mmol/L -> làm đủ 3 XN này thì không thanh toán thêm định lượng LDL-C.
    Triglycerid > 4,5 mmol/L (lấy từ XML4) thì định lượng LDL trực tiếp là hợp lý -> không cảnh báo."""
    out = []
    for lk, h in ctx.hs.items():
        theo_ngay_ = collections.defaultdict(list)
        for r in ctx.dv[lk]:
            theo_ngay_[ngay(r)].append(r)
        for g, rs in theo_ngay_.items():
            t = " | ".join(ten(r) for r in rs)
            if co("Cholesterol toàn phần", t) and co("HDL", t) and co("Triglycerid", t):
                tg_ = _tg_xml4(ctx, lk)
                cao = bool(tg_ and max(tg_) > 4.5)
                for r in rs:
                    if co(r"LDL", ten(r)):
                        # BHXH Q3/2026 trừ toàn bộ LDL khi đủ 3 XN cùng ngày, không xét giá trị TG
                        out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                                      "Cùng ngày có Cholesterol TP, HDL-C, Triglycerid: LDL-C tính bằng công thức (QĐ 374/QĐ-BYT)"
                                      + (f". TG {max(tg_):.2f} mmol/L > 4,5 → định lượng LDL trực tiếp là hợp lý, cần giải trình"
                                         if cao else (f" (TG {max(tg_):.2f} mmol/L ≤ 4,5)" if tg_ else "")),
                                      them={"Triglycerid_mmol_L": max(tg_) if tg_ else ""}))
    return out


@luat("XN.TK.0008", "Phản ứng hoà hợp 22ºC nhiều hơn số túi máu truyền trong ngày", "Tự động",
      "Khoản 5 Điều 43 TT 26/2013/TT-BYT")
def hoa_hop(ctx):
    """Như BHXH (khớp 104/104 nhóm file raw Q3/2026): theo NGÀY Y LỆNH, số XN hoà hợp 22ºC nước muối vượt số túi máu
    (chế phẩm máu nhóm 17) trong ngày thì trừ phần vượt, trừ loại rẻ trước (ống nghiệm trước Gelcard).
    Không tính XN hoà hợp có kháng globulin. Ghi rõ nếu túi máu được truyền ở ngày khác để khoa giải trình."""
    out = []
    v = lambda d: f"{d[6:8]}/{d[4:6]}"
    for lk, h in ctx.hs.items():
        tui = collections.Counter()
        for r in ctx.th[lk] + ctx.dv[lk]:
            if r.get("MA_NHOM") == "17" and not co(r"^\s*dụng cụ", ten(r)):
                tui[ngay(r)] += so(r.get("SO_LUONG"))
        xn_ngay = {}
        for d, rs in theo_ngay(ctx.dv[lk]).items():
            hh = [r for r in rs if co("hòa hợp|hoà hợp", ten(r)) and co(r"22|nước muối", ten(r)) and not co("globulin", ten(r))]
            if hh:
                xn_ngay[d] = hh
        if not xn_ngay:
            continue
        xn_dot = sum(so(r.get("SO_LUONG")) for hh in xn_ngay.values() for r in hh)
        tui_dot = sum(tui.values())
        for d, hh in sorted(xn_ngay.items()):
            sl = sum(so(r.get("SO_LUONG")) for r in hh)
            thua = sl - tui[d]
            if thua <= 0:
                continue
            # túi máu ở các ngày sau (tối đa 3 ngày) còn "dư" so với XN hoà hợp của chính ngày đó
            d0 = tg(d + "0000")
            sau = []
            for d2, n in sorted(tui.items()):
                t2 = tg(d2 + "0000")
                if d0 and t2 and 0 < (t2 - d0).days <= 3:
                    du = n - sum(so(r.get("SO_LUONG")) for r in xn_ngay.get(d2, []))
                    if du > 0:
                        sau.append(f"{du:g} túi ngày {v(d2)}")
            hai_kt = any(co("ống nghiệm", ten(r)) for r in hh) and any(co("gelcard|scangel", ten(r)) for r in hh)
            if sau:
                huong = "Giải trình: truyền máu ngày sau"
                them_gc = (f" Có truyền {', '.join(sau)}: chỉ định hoà hợp trước ngày truyền. Giải trình kèm phiếu dự trù/lĩnh máu "
                           "và phiếu truyền máu.")
            elif tui_dot >= xn_dot:
                huong = "Giải trình: đủ túi trong đợt"
                them_gc = " Cả đợt đủ túi máu so với XN, kiểm tra ngày y lệnh túi máu có nhập đúng không."
            elif hai_kt and sl <= 2 * tui[d]:
                huong = "Làm 2 kỹ thuật cho 1 túi"
                them_gc = (" Mỗi túi làm cả ống nghiệm và Gelcard: BHXH chỉ trả 1 lần/túi, trừ lần ống nghiệm. Khó giải trình; "
                           "khoa Huyết học – Truyền máu cân nhắc chỉ tính 1 kỹ thuật/túi.")
            else:
                huong = "Khó giải trình"
                them_gc = " Cả đợt XN nhiều hơn số túi máu."
            for r in sorted(hh, key=lambda r: so(r.get("DON_GIA_BH"))):  # trừ dần từ loại rẻ nhất (BHXH giữ Gelcard)
                if thua <= 0:
                    break
                k = min(thua, so(r.get("SO_LUONG")))
                out.append(cb(h, r, k * so(r.get("DON_GIA_BH")),
                              f"Ngày {v(d)}: {sl:g} XN hoà hợp 22ºC / {tui[d]:g} túi máu (cả đợt: {xn_dot:g} XN / {tui_dot:g} túi)."
                              + them_gc,
                              them={"Danh_dau": huong, "So_luong_tru": k, "TS_XN_trong_Ngay YL": sl,
                                    "TS_tui_mau_trong_Ngay YL": tui[d], "Tongso_XN_trong_Dot DT": xn_dot,
                                    "Tongso_tui_mau_trong_Dot DT": tui_dot}))
                thua -= k
    return out


@luat("KT08", "PTTT thứ 2 trở đi trong cùng ngày vẫn thanh toán 100%", "Cần xem",
      "Khoản 2 Điều 4d TT 35/2016/TT-BYT (sửa bởi khoản 4 Điều 1 TT 39/2024/TT-BYT)")
def pttt_thu_hai(ctx):
    loai_tru = ctx.cau_hinh["pttt_khong_tinh_ty_le"]
    out = []
    for lk, h in ctx.hs.items():
        for d, rs in theo_ngay(ctx.dv[lk]).items():
            pt = [r for r in rs if r.get("MA_NHOM") in ("8", "18") and not co(loai_tru, ten(r))]
            if not any(r.get("MA_NHOM") == "8" for r in pt) or len(pt) < 2:
                continue
            pt.sort(key=lambda r: -so(r.get("DON_GIA_BH")))
            for r in pt[1:]:
                # BV có lúc giảm bằng SO_LUONG (0,8 / 0,5) thay vì TYLE_TT_DV -> tính tỷ lệ thực trả
                sl = so(r.get("SO_LUONG"))
                n, ty_le = (1, so(r.get("TYLE_TT_DV") or 100) * sl) if 0 < sl < 1 else (sl, so(r.get("TYLE_TT_DV") or 100))
                dung = 50 if r.get("MA_NHOM") == "8" else 80
                if ty_le > dung + 0.5:
                    out.append(cb(h, r, so(r.get("DON_GIA_BH")) * n * (ty_le - dung) / 100,
                                  f"{'Phẫu thuật' if dung == 50 else 'Thủ thuật'} thứ 2 trong ngày y lệnh: đang thanh toán {ty_le:g}%, "
                                  f"BHXH chỉ trả {dung}% (PTTT chính 100%: {ten(pt[0])[:50]})",
                                  them={"So_luong_tham_dinh": dung / 100, "PTTT_chinh": ten(pt[0])}))
    return out


@luat("PT.TK.0002", "Phẫu thuật khai PP_VO_CAM khác 'gây mê' (1) – BHXH sàng lọc áp giá gây tê", "Cần xem",
      "Phụ lục VI TT 21/2024/TT-BYT; QĐ 130/3176 (trường PP_VO_CAM); CV 1731/BHXH-GĐĐT")
def vo_cam(ctx):
    """PT có PP_VO_CAM khác 1 (gây mê). Theo QĐ 130/3556: 1 gây mê, 2 gây tê, 3 châm tê, 4 vô cảm khác.
    Thực tế BV: HIS ghi PP_VO_CAM = 4 cho mọi PTTT (kể cả cắt gan, cắt tuỵ, mổ nội soi phổi) -> lỗi ánh xạ dữ liệu.
    BHXH sàng lọc máy theo trường này (Q3/2026 đưa ~6 tỷ vào danh sách), sau giải trình bằng phiếu gây mê chỉ còn ~287 triệu.
    - Dịch vụ KHÔNG có giá gây tê phê duyệt (BHXH ghi 0) = chỉ thực hiện được khi gây mê -> lỗi khai báo, sửa PP_VO_CAM = 1.
      Ước trừ 0 đ, cột Tien_rui_ro_neu_khong_sua = toàn bộ dòng (mức BHXH sàng lọc nếu gửi nguyên).
    - Dịch vụ CÓ giá gây tê: có thể mổ gây tê thật -> ước trừ phần chênh (giá BV − giá gây tê), cần đối chiếu phiếu vô cảm."""
    gia_te = ctx.dm.get("gia_gay_te", {})
    gia_bhxh = ctx.dm.get("gia_gay_te_bhxh", {})
    tat_ca = [r for lk in ctx.hs for r in ctx.dv[lk] if r.get("MA_NHOM") in ("8", "18")]
    loi_hang_loat = len(tat_ca) >= 20 and sum((r.get("PP_VO_CAM") or "") == "4" for r in tat_ca) >= 0.9 * len(tat_ca)
    ghi_he_thong = (" HIS đang ghi PP_VO_CAM = 4 cho hầu hết PTTT trong lô → lỗi ánh xạ dữ liệu, báo CNTT sửa nguồn."
                    if loi_hang_loat else "")
    out = []
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") != "8" or (r.get("PP_VO_CAM") or "") in ("1",):
                continue
            ma = r.get("MA_DICH_VU")
            sl_tl = so(r.get("SO_LUONG")) * so(r.get("TYLE_TT_DV") or 100) / 100
            ghi = ""
            if ma in gia_te:
                dg_te = gia_te[ma]
            elif ma in gia_bhxh:
                dg_te, ghi = gia_bhxh[ma]
            else:
                dg_te = None
            pp = f"PP_VO_CAM = '{r.get('PP_VO_CAM')}' (mã 1 mới là gây mê)."
            toan_bo = so(r.get("THANH_TIEN_BH"))
            if dg_te:
                gt = max((so(r.get("DON_GIA_BV") or r.get("DON_GIA_BH")) - dg_te) * sl_tl, 0)
                ly = (pp + f" Dịch vụ có giá gây tê {dg_te:,.0f} đ: nếu thực tế gây tê thì BHXH chỉ trả giá gây tê "
                      "(cộng lại thuốc, oxy nếu có theo ghi chú QĐ" + (f": {ghi}" if ghi else "") + "). "
                      "Nếu thực tế gây mê: sửa PP_VO_CAM = 1, có phiếu gây mê.")
                loai = "Có giá gây tê – đối chiếu phiếu vô cảm"
            else:
                gt = 0.0
                ly = (pp + " Dịch vụ không có giá gây tê phê duyệt (chỉ thực hiện khi gây mê) → nhiều khả năng khai sai, "
                      "sửa PP_VO_CAM = 1. Nếu gửi nguyên, BHXH sàng lọc sẽ đưa vào danh sách trừ toàn bộ; "
                      "giải trình bằng phiếu gây mê hồi sức.")
                loai = "Chỉ mổ được khi gây mê – lỗi khai báo"
            out.append(cb(h, r, gt, ly + ghi_he_thong,
                          them={"Loai": loai, "Don_gia_gay_te": dg_te or 0, "Ghi_chu_gay_te": ghi,
                                "Tien_rui_ro_neu_khong_sua": toan_bo}))
    return out


@luat("NV.TK.0001", "Phẫu thuật viên chính trùng thời gian ở 2 người bệnh", "Cần xem",
      "BHXH: PTV chính và phụ tham gia nhiều ca trùng hoặc xen kẽ thời gian")
def ptv_trung(ctx):
    ev = collections.defaultdict(list)
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") == "8" and r.get("NGUOI_THUC_HIEN"):
                a, b = tg(r.get("NGAY_TH_YL")), tg(r.get("NGAY_KQ"))
                if a and b and b > a:
                    ev[r["NGUOI_THUC_HIEN"].split(";")[0].strip()].append((a, b, h, r))
    out = []
    for ptv, es in ev.items():
        es.sort(key=lambda e: e[0])
        for e1, e2 in zip(es, es[1:]):
            if e2[0] < e1[1] and e2[2]["MA_LK"] != e1[2]["MA_LK"]:
                out.append(cb(e2[2], e2[3], 0,
                              f"PTV {ptv}: {e2[0]:%d/%m %H:%M}-{e2[1]:%H:%M} trùng ca {e1[2].get('HO_TEN')} "
                              f"{e1[0]:%H:%M}-{e1[1]:%H:%M}. Kiểm tra giờ trên phiếu PT"))
    return out


@luat("DL.KC.0001", "Hai hồ sơ cùng người bệnh chồng lấn thời gian", "Tự động",
      "QĐ 130/QĐ-BYT, QĐ 4750/QĐ-BYT, QĐ 3176/QĐ-BYT")
def trung_ho_so(ctx):
    tat_ca = collections.defaultdict(list)
    for x in ctx.lich_su_xml1():
        tat_ca[x.get("MA_THE_BHYT") or x.get("MA_BN")].append(x)
    out = []
    for k, xs in tat_ca.items():
        xs.sort(key=lambda x: x.get("NGAY_VAO") or "")
        for a, b in zip(xs, xs[1:]):
            va, ra = tg(b.get("NGAY_VAO")), tg(a.get("NGAY_RA"))
            if va and ra and va < ra and b["MA_LK"] in ctx.hs:
                out.append(cb(ctx.hs[b["MA_LK"]], None, 0,
                              f"Hồ sơ {a['MA_LK']} ({a.get('NGAY_VAO','')[:8]}-{a.get('NGAY_RA','')[:8]}) "
                              f"chồng với {b['MA_LK']} ({b.get('NGAY_VAO','')[:8]}-{b.get('NGAY_RA','')[:8]})",
                              gia_tri_lien_quan=so(ctx.hs[b["MA_LK"]].get("T_TONGCHI_BH"))))
    return out


@luat("VT.SQ.0005", "VTYT ngoài giá gắn với DVKT không có trong hồ sơ", "Cần xem",
      "TT 23/2024/TT-BYT – VTYT 'chưa bao gồm' chỉ thanh toán kèm đúng PTTT")
def vtyt_ngoai_gia(ctx):
    out = []
    for lk, h in ctx.hs.items():
        dvkt = {r.get("MA_DICH_VU") for r in ctx.dv[lk] if r.get("MA_NHOM") != "10" and r.get("MA_DICH_VU")}
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") == "10" and r.get("MA_DICH_VU") and r["MA_DICH_VU"] not in dvkt:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"VTYT ghi kèm DVKT {r['MA_DICH_VU']} nhưng hồ sơ không có DVKT này"))
        # Như BHXH Q3/2026 (danhdautru 'kiểm tra'): VTYT ngoài giá dùng trong PTTT mà ngày y lệnh không có PTTT nào
        ngay_pttt = {ngay(x) for x in ctx.dv[lk] if x.get("MA_NHOM") in ("8", "18")
                     or (x.get("MA_NHOM") == "2" and co(r"nút mạch|can thiệp|xóa nền|xoá nền|đặt|dẫn lưu|sinh thiết", ten(x)))}
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") == "10" and co(VT_PTTT, ten(r)) and not co(r"khóa ba|khoá ba|ba ngã|3 ngã|3 chạc|ba chạc", ten(r)) \
                    and ngay(r) not in ngay_pttt \
                    and not (r.get("MA_DICH_VU") and r["MA_DICH_VU"] not in dvkt):
                out.append(cb(h, r, 0.0, "VTYT ngoài giá dùng trong PTTT nhưng ngày y lệnh không có PTTT nào"
                              + ("" if ngay_pttt else " (cả đợt không có PTTT)")
                              + " – BHXH đưa vào danh sách kiểm tra, chưa trừ",
                              them={"Danh_dau_tru": "kiểm tra"}))
    return out


VT_PTTT = (r"clip|kẹp|kìm|khóa|buồng tiêm|port|dẫn lưu|drain|mở đường vào|introducer|sheath|đầu đốt|dao harmonic|"
           r"dây dao|ghim|băng đạn|cắt khâu|khâu nối|stapler|guide ?wire|dây dẫn đường|vi ống thông|micro-?catheter|lưỡi dao")


@luat("DL.KH.0003", "Y lệnh nằm ngoài thời gian vào – ra của đợt điều trị", "Tự động",
      "QĐ 130/4750/3176 – chi phí phát sinh ngoài đợt KCB (gồm sau tử vong)")
def ngoai_thoi_gian(ctx):
    out = []
    for lk, h in ctx.hs.items():
        vao, ra = tg(h.get("NGAY_VAO")), tg(h.get("NGAY_RA"))
        if not vao or not ra:
            continue
        for r in ctx.dv[lk] + ctx.th[lk]:
            t = tg(r.get("NGAY_YL"))
            if t and (t < vao - timedelta(minutes=1) or t > ra + timedelta(minutes=1)) and r.get("MA_NHOM") != "15":
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"Y lệnh {t:%d/%m %H:%M} ngoài {vao:%d/%m %H:%M} – {ra:%d/%m %H:%M}"
                              + (" (BN tử vong)" if h.get("KET_QUA_DTRI") == "5" else "")))
    return out


@luat("DL.THE", "Thẻ BHYT hết hạn hoặc chưa có hiệu lực khi vào viện", "Cần xem",
      "Luật BHYT – thời hạn sử dụng thẻ")
def the_het_han(ctx):
    out = []
    for lk, h in ctx.hs.items():
        vao = tg(h.get("NGAY_VAO"))
        tu, den = (h.get("GT_THE_TU") or "").split(";")[-1], (h.get("GT_THE_DEN") or "").split(";")[-1]
        ra = tg(h.get("NGAY_RA"))
        # thẻ gia hạn giữa đợt điều trị là bình thường; chỉ cảnh báo khi thẻ không phủ ngày ra hoặc hết hạn trước ngày vào
        if vao and ra and tu and den and (den[:8] < vao.strftime("%Y%m%d") or tu[:8] > ra.strftime("%Y%m%d")):
            out.append(cb(h, None, 0, f"Thẻ {tu}–{den}; đợt KCB {vao:%Y%m%d}–{ra:%Y%m%d}", gia_tri_lien_quan=so(h.get("T_BHTT"))))
    return out


@luat("DL.KH.0007", "Nhân viên y tế có y lệnh trong ngày nghỉ (học, ốm, công tác)", "Tự động",
      "QĐ 130/4750/3176; khoản 3 Điều 13 TT 48/2017/TT-BYT (cần file danhmuc/nghi_phep.xlsx)")
def bac_si_nghi(ctx):
    nghi = ctx.dm.get("nghi_phep", [])
    if not nghi:
        return []
    theo_bs = collections.defaultdict(list)
    for n in nghi:
        theo_bs[n["MA_BAC_SI"]].append(n)
    out = []
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk] + ctx.th[lk]:
            t = tg(r.get("NGAY_YL"))
            if not t:
                continue
            for bs in (r.get("MA_BAC_SI") or "").split(";"):
                for n in theo_bs.get(bs.strip(), []):
                    if n["TU"] <= t.date() <= n["DEN"]:
                        out.append(cb(h, r, so(r.get("THANH_TIEN_BH")), f"{bs} nghỉ {n['TU']:%d/%m}–{n['DEN']:%d/%m} ({n['LY_DO']})"))
    return out


@luat("CD.MAY", "DVKT thực hiện trên máy không có trong phụ lục hợp đồng", "Tự động",
      "Hợp đồng KCB BHYT 2026 và phụ lục thiết bị (cần file danhmuc/may_hop_dong.xlsx)")
def may_ngoai_hd(ctx):
    """1) Mã máy không có trong phụ lục HĐ: danh sách máy HĐ (may_hop_dong.xlsx) nếu có, nếu không dùng danh sách máy
    BHXH đã liệt kê (học từ file 'máy ko có trong PLHĐ'). 2) DVKT BHXH yêu cầu có mã máy mà XML để trống."""
    may = ctx.dm.get("may_hop_dong")
    ngoai = ctx.dm.get("may_ngoai_hd") or set()
    can_may = ctx.dm.get("dv_can_may") or set()
    if not (may or ngoai or can_may):
        return []
    out = []
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk]:
            m = (r.get("MA_MAY") or "").strip()
            ds = [x.strip() for x in m.split(";") if x.strip()]
            sai = [x for x in ds if (may and x not in may) or x in ngoai]
            if sai:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")), f"Mã máy {';'.join(sai)} không có trong phụ lục hợp đồng",
                              them={"Ma_may": m}))
            elif not ds and r.get("MA_DICH_VU") in can_may:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              "DVKT không ghi mã máy (BHXH quý III đã xuất toán dịch vụ này khi thiếu mã máy trong PLHĐ)",
                              them={"Ma_may": ""}))
    return out



@luat("CD.TK.0005", "XQ, CT, MRI không in phim (nội trú)", "Tự động",
      "TT 39/2024/TT-BYT; CV 6155 của BHXH – trừ phần chi phí phim đã tính trong giá dịch vụ")
def khong_in_phim(ctx, cd=None):
    """Mức trừ/đơn vị lấy từ file 'ko in phim' BHXH đã gửi (danhmuc/mau_bhxh.json, mục tru_phim).
    Dịch vụ chưa có trong bảng: mức trừ = 0, vẫn liệt kê để bổ sung."""
    cd = cd or {}
    bang = ctx.mau.get("tru_phim", {})
    doi_tuong = (cd.get("DOI_TUONG") or "Nội trú").lower()
    loai = ("03", "3", "04", "4", "09", "9") if doi_tuong.startswith(("nội", "noi")) else \
        ("01", "1", "02", "2") if doi_tuong.startswith(("ngoại", "ngoai")) else None
    chon = None
    if cd.get("MA_A"):
        from .kieuluat import bien_dich
        chon = bien_dich(cd["MA_A"])
    out = []
    for lk, h in ctx.hs.items():
        if loai and h.get("MA_LOAI_KCB") not in loai:
            continue
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") != "2":
                continue
            k = f"{r.get('MA_DICH_VU')}|{so(r.get('DON_GIA_BV')):.0f}"
            muc = bang.get(k)
            if not muc:  # thử theo mã, bỏ qua giá
                muc = next((v for kk, v in bang.items() if kk.split("|")[0] == r.get("MA_DICH_VU")), None)
            if not muc and not (chon and chon(r)):
                continue
            don_vi = muc[0] if muc else 0
            gt = don_vi * so(r.get("SO_LUONG")) * so(r.get("TYLE_TT_DV") or 100) / 100
            out.append(cb(h, r, gt, muc[1] if muc else "Chưa có mức trừ phim cho dịch vụ này",
                          them={"Giảm trư": round(gt), "Ghi chú": muc[1] if muc else ""}))
    return out


# ---------------------------------------------------------------- bổ sung 12/2026
def _stt_tt37(ma_dv):
    """4 số cuối mã DVKT của BV = STT tương đương giá TT 37 / TT 22 (VD 18.0530.0058 -> '58')."""
    m = re.match(r"^\d+\.\w+\.(\d{4})", ma_dv or "")
    return str(int(m.group(1))) if m else None


@luat("VT.SQ.0006_1", "VTYT thanh toán riêng nhưng đã bao gồm trong giá DVKT", "Cần xem",
      "Phụ lục III TT 22/2023/TT-BYT (ghi chú 'chưa bao gồm'); TT 39/2018/TT-BYT")
def vtyt_da_gom(ctx, cd=None):
    """VTYT ghi kèm DVKT (trường MA_DICH_VU của dòng VTYT) mà giá DVKT đó trong Phụ lục III TT 22/2023 không có
    ghi chú 'chưa bao gồm' -> VTYT đã nằm trong cơ cấu giá, không thanh toán riêng."""
    pl = ctx.dm.get("gia_tt22")
    if not pl:
        return []
    out = []
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") != "10" or not r.get("MA_DICH_VU"):
                continue
            g = pl.get(_stt_tt37(r["MA_DICH_VU"]) or "")
            if g and "chưa bao gồm" not in (g[2] or "").lower():
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"DVKT {r['MA_DICH_VU']} ({g[0][:60]}) không có ghi chú 'chưa bao gồm' trong TT 22/2023",
                              them={"Ten_DVKT_kem": g[0], "Ghi_chu_TT22": g[2] or "(không)"}))
    return out


@luat("TG.AG.0002", "Giường ngoại khoa trước phẫu thuật hoặc quá 10 ngày sau phẫu thuật", "Cần xem",
      "Khoản 3, 14 Điều 4c TT 35/2016 (sửa bởi TT 39/2024/TT-BYT)")
def giuong_ngoai_sai_gia(ctx, cd=None):
    toi_da = int(ctx.cau_hinh.get("giuong_ngoai_toi_da_sau_pt", 10))
    out = []
    for lk, h in ctx.hs.items():
        beds = sorted([r for r in ctx.dv[lk] if r.get("MA_NHOM") == "15" and co("Ngoại khoa", ten(r))],
                      key=lambda r: r.get("NGAY_YL") or "")
        if not beds:
            continue
        pt = sorted({ngay(r) for r in ctx.dv[lk] if r.get("MA_NHOM") == "8" and ngay(r)})
        if not pt:
            for r in beds:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")), "Giường ngoại khoa nhưng đợt điều trị không có phẫu thuật",
                              them={"SL_TD_Saingay_Truoc PT": so(r.get("SO_LUONG"))}))
            continue
        dau, cuoi = pt[0], pt[-1]
        dem = 0.0
        for r in beds:
            d = ngay(r)
            sl = so(r.get("SO_LUONG"))
            if d < dau:
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"Giường ngoại khoa ngày {d[6:8]}/{d[4:6]} trước phẫu thuật ({dau[6:8]}/{dau[4:6]}): áp giá giường nội khoa",
                              them={"SL_TD_Saingay_Truoc PT": sl}))
            elif d > cuoi:
                dem += sl
                if dem > toi_da + 0.01:
                    vuot = min(sl, dem - toi_da)
                    out.append(cb(h, r, so(r.get("THANH_TIEN_BH")) * vuot / sl if sl else 0,
                                  f"Ngày giường ngoại khoa thứ {dem:g} sau phẫu thuật cuối ({cuoi[6:8]}/{cuoi[4:6]}), tối đa {toi_da}",
                                  them={"SL_TD_Saingay_Sau PT_Tungay11d": vuot}))
    return out


@luat("TG.KH.0001", "Giường Hồi sức tích cực ngày không thở máy xâm nhập", "Cần xem",
      "Khoản 5 Điều 4c TT 35/2016 (sửa bởi TT 39/2024); QĐ 01/2008/QĐ-BYT")
def giuong_icu(ctx, cd=None):
    gia_hscc = so(ctx.cau_hinh.get("gia_giuong_hscc", 558600))
    out = []
    for lk, h in ctx.hs.items():
        nd = theo_ngay(ctx.dv[lk] + ctx.th[lk])
        for r in ctx.dv[lk]:
            if r.get("MA_NHOM") != "15" or not co("Hồi sức tích cực", ten(r)):
                continue
            cung = nd.get(ngay(r), [])
            if any(co(r"Thông khí nhân tạo xâm nhập|thở máy xâm nhập", ten(x)) for x in cung):
                continue
            dg = so(r.get("DON_GIA_BH") or r.get("DON_GIA_BV"))
            tl = so(r.get("TYLE_TT_DV") or 100) / 100
            gt = max(0.0, dg - gia_hscc) * so(r.get("SO_LUONG")) * tl
            vm = [ten(x) for x in cung if x.get("_BANG") == "xml2" and co("adrenalin|noradrenalin|dobutamin|dopamin", ten(x))]
            out.append(cb(h, r, gt, "Không có thông khí nhân tạo xâm nhập trong ngày"
                          + (f" (có vận mạch: {', '.join(sorted(set(vm)))[:60]})" if vm else "")
                          + f": BHXH có thể áp giá giường Hồi sức cấp cứu {gia_hscc:,.0f}",
                          them={"Don_gia_thamdinh": gia_hscc}))
    return out


@luat("DV.TK.0003", "Thở máy, thở oxy vượt quá thời gian điều trị", "Tự động",
      "Quyết định phê duyệt giá (đơn vị tính theo giờ thực tế)")
def tho_may_vuot(ctx, cd=None):
    """Như BHXH Q3/2026: quy tổng giờ thở máy + thở oxy ra ngày (24 giờ = 1 ngày), so với số ngày giường
    đã thanh toán trong hồ sơ (không có giường thì so thời gian đợt). Phần vượt bị trừ, trừ thở oxy trước
    (rẻ hơn), rồi đến thông khí nhân tạo, từ y lệnh muộn nhất."""
    from .kieuluat import tien
    out = []
    for lk, h in ctx.hs.items():
        vao, ra = tg(h.get("NGAY_VAO")), tg(h.get("NGAY_RA"))
        rs = [r for r in ctx.dv[lk] + ctx.th[lk]
              if co(r"Thông khí nhân tạo.*giờ|Thở Oxy", ten(r)) and co("giờ", ten(r) + (r.get("DON_VI_TINH") or ""))]
        if not rs:
            continue
        ngay_giuong = sum(so(r.get("SO_LUONG")) for r in ctx.dv[lk] if r.get("MA_NHOM") == "15")
        if ngay_giuong:
            toi_da, can = ngay_giuong * 24, f"số ngày giường {ngay_giuong:g}"
        elif vao and ra and ra > vao:
            toi_da = (ra - vao).total_seconds() / 3600
            can = f"thời gian điều trị {toi_da / 24:.1f} ngày"
        else:
            continue
        tong = sum(so(r.get("SO_LUONG")) for r in rs)
        if tong <= toi_da + 0.01:
            continue
        vuot = tong - toi_da
        thu_tu = sorted(rs, key=lambda r: (0 if co("oxy", ten(r)) else 1, "".join(chr(255 - ord(c)) for c in (r.get("NGAY_YL") or ""))))
        for r in thu_tu:
            if vuot <= 0:
                break
            k = min(vuot, so(r.get("SO_LUONG")))
            out.append(cb(h, r, tien(r, k),
                          f"Tổng thở máy + oxy {tong:g} giờ = {tong / 24:.2f} ngày > {can}; trừ {k:g} giờ "
                          f"({'oxy trừ trước' if co('oxy', ten(r)) else 'thông khí nhân tạo'})",
                          them={"So_ngay_tho_may_O2": round(tong / 24, 2), "So_ngay_toi_da": round(toi_da / 24, 2),
                                "So_luong_tru_DVT": round(k, 2), "So_luong_tru_Ngay": round(k / 24, 2)}))
            vuot -= k
    return out


@luat("DL.SQ.0008", "Nhân viên y tế thực hiện KCB sai phạm vi hành nghề", "Cần xem",
      "Luật KCB 2023; Thông tư 32/2023/TT-BYT (phạm vi hành nghề); danh mục NVYT gửi BHXH")
def sai_pham_vi(ctx, cd=None):
    """Người đứng tên chỉ định (MA_BAC_SI) thuốc, VTYT, khám, DVKT không phải bác sĩ / y sĩ theo danh mục NVYT
    (CHUCDANH_NN 3 điều dưỡng, 4 hộ sinh, 5 KTV...). Biên bản Q3/2026 có trừ chuyên đề này, chưa có file raw Q3 để đối chiếu. Lỗi thường gặp:
    mở 2 tài khoản HIS, nhặt nhầm tab điều dưỡng, quên chuyển VTYT sang hao phí PTTT."""
    cd_ = ctx.dm.get("chuc_danh") or {}
    if not cd_:
        return []
    ten_cd = {"2": "y sĩ", "3": "điều dưỡng", "4": "hộ sinh", "5": "kỹ thuật viên", "6": "dược sĩ"}
    out = []
    for lk, h in ctx.hs.items():
        for r in ctx.dv[lk] + ctx.th[lk]:
            nhom = r.get("MA_NHOM") or ""
            # HIS ghi điều dưỡng cho giường và VTYT tiêu hao hằng ngày – BHXH không xét. Chỉ xét thuốc, máu,
            # khám, DVKT và VTYT đi kèm PTTT (loại BHXH đã trừ: túi nước tiểu, NKQ, bộ gây tê, dao siêu âm, dẫn lưu).
            if nhom in ("12", "14", "15", "16") or co(r"^thở oxy", ten(r)):
                continue
            if nhom == "10" and not co(r"túi nước tiểu|nội khí quản|gây tê|harmonic|dao siêu âm|dẫn lưu", ten(r)):
                continue
            for bs in (r.get("MA_BAC_SI") or "").split(";"):
                bs = bs.strip()
                if not bs or bs not in cd_:
                    continue
                cdn, pv = cd_[bs]
                if cdn in ("1", "2"):  # bác sĩ, y sĩ được chỉ định
                    continue
                ten_nv = (ctx.dm.get("nhan_vien") or {}).get(bs, ("", ""))[0]
                out.append(cb(h, r, so(r.get("THANH_TIEN_BH")),
                              f"Người chỉ định {ten_nv} ({bs}) là {ten_cd.get(cdn, 'chức danh ' + cdn)} theo danh mục NVYT, "
                              f"không được chỉ định {('thuốc' if r.get('_BANG') == 'xml2' else ten(r)[:40])}",
                              them={"Chuc_danh_NVYT": ten_cd.get(cdn, cdn), "Pham_vi_CM": pv}))
                break
    return out


@luat("HD.DQ.0001", "KCB ngoại trú ngoài giờ hành chính", "Nhắc",
      "Hợp đồng KCB BHYT 2026 (thời gian KCB đăng ký)")
def ngoai_gio(ctx, cd=None):
    bd, kt = ctx.cau_hinh.get("gio_hanh_chinh", ["0600", "1700"])
    out = []
    for lk, h in ctx.hs.items():
        if h.get("MA_LOAI_KCB") not in ("01", "1", "02", "2"):
            continue
        hm = (h.get("NGAY_VAO") or "")[8:12]
        if len(hm) == 4 and (hm < bd or hm >= kt):
            out.append(cb(h, None, 0, f"Giờ vào {hm[:2]}:{hm[2:]} ngoài khung {bd[:2]}:{bd[2:]}–{kt[:2]}:{kt[2:]} đã đăng ký",
                          gia_tri_lien_quan=so(h.get("T_TONGCHI_BH") or h.get("T_TONGCHI")),
                          them={"Phan_loai_ngay_vao": "Ngoai_gio_DK_ngay_lam_viec", "GIO_VAO": f"{hm[:2]}:{hm[2:]}"}))
    return out


CHONG_DONG = r"heparin|lovenox|clexane|enoxaparin|fraxiparin|nadroparin|rivaroxaban|xarelto|apixaban|eliquis|dabigatran|pradaxa|warfarin|sintrom|acenocoumarol|fondaparinux|arixtra"


@luat("XN.SC.0004", "Đông máu cơ bản ở BN không ung thư, không bệnh gan, không dùng chống đông", "Cần xem",
      "QĐ 2017/QĐ-BYT ngày 09/06/2014 (quy trình kỹ thuật Huyết học – Truyền máu)")
def dong_mau(ctx, cd=None):
    """Mô phỏng file BHXH T9/2026: trừ PT, APTT, Fibrinogen, TT ở hồ sơ mà mã bệnh (chính + kèm theo) không có
    ung thư (C, D0), bệnh gan (K70–K77), rối loạn đông máu (D65–D69); trong đợt không có thuốc chống đông,
    không truyền máu. Có phẫu thuật/thủ thuật vẫn cảnh báo (BHXH vẫn trừ) nhưng ghi rõ để khoa giải trình."""
    from .kieuluat import bien_dich
    chon = bien_dich((cd or {}).get("MA_A")) or (lambda r: co(
        r"Thời gian prothrombin|Thời gian thromboplastin|Fibrinogen|Thời gian thrombin", ten(r)))
    loai_tru = re.compile(r"^(C|D0|K7[0-7]|D6[5-9])")
    out = []
    for lk, h in ctx.hs.items():
        xn = [r for r in ctx.dv[lk] if r.get("MA_NHOM") == "1" and chon(r)]
        if not xn:
            continue
        benh = [x.strip().upper() for x in re.split(r"[;,]", f"{h.get('MA_BENH_CHINH') or ''};{h.get('MA_BENH_KT') or ''}") if x.strip()]
        if any(loai_tru.match(b) for b in benh):
            continue
        if any(co(CHONG_DONG, ten(r)) for r in ctx.th[lk]) or any(r.get("MA_NHOM") in ("7", "17") for r in ctx.dv[lk] + ctx.th[lk]):
            continue
        pt = [r for r in ctx.dv[lk] if r.get("MA_NHOM") == "8"]
        tt = [r for r in ctx.dv[lk] if r.get("MA_NHOM") == "18" and co(r"sinh thiết|chọc|dẫn lưu|catheter|cắt|nội soi.*(can thiệp|sinh thiết|cắt|nong|đặt)", ten(r))]
        for r in xn:
            if pt:
                p0 = min(pt, key=lambda x: abs((tg(x.get("NGAY_YL")) or datetime.max) - (tg(r.get("NGAY_YL")) or datetime.min)))
                ghi = (f"CÓ PHẪU THUẬT: {ten(p0)[:70]} ngày {ngay(p0)[6:8]}/{ngay(p0)[4:6]} – giải trình XN đông máu đánh giá "
                       "trước phẫu thuật, kèm phiếu PT/biên bản hội chẩn")
                huong = "Giải trình: có phẫu thuật"
            elif tt:
                ghi = (f"CÓ THỦ THUẬT XÂM LẤN: {ten(tt[0])[:70]} – có thể giải trình đánh giá nguy cơ chảy máu trước thủ thuật")
                huong = "Giải trình: có thủ thuật xâm lấn"
            else:
                ghi = f"Không có PT, thủ thuật, chống đông, truyền máu; mã bệnh {';'.join(benh)}"
                huong = "Khó giải trình"
            out.append(cb(h, r, so(r.get("THANH_TIEN_BH")), ghi,
                          them={"Danh_dau": huong, "Co_thuoc_chongdong": "", "Co_truyen_mau": ""}))
    return out

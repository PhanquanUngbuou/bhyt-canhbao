"""Học "mẫu cột" từ các file raw chuyên đề BHXH gửi BV và dùng lại để xuất file y hệt.

Mỗi quý khi nhận file mới, chạy:  python chay.py --hoc-mau "<thư mục file BHXH>"
Kết quả lưu ở danhmuc/mau_bhxh.json:
  { "mau": {ma_chuyen_de: {"ten_file": ..., "cot": [...], "nguon": ...}},
    "khoa": {ma_khoa: ten_khoa},
    "tru_phim": {"MA_CP|DON_GIA": [muc_tru_1_don_vi, ghi_chu]} }
Phần học được mang tính nội bộ (giá gây tê, máy ngoài phụ lục HĐ) lưu riêng ở danhmuc/hoc_tu_bhxh.json
(không đưa lên GitHub, chuyển máy bằng gói dữ liệu):
  { "gia_gay_te": {MA_CP: [don_gia_gay_te, ghi_chu]},   # 0 = không có giá phê duyệt -> BHXH trừ toàn bộ
    "may_ngoai_hd": [MA_MAY...], "dv_can_may": [MA_CP...] }
"""
import collections
import json
import os
import re
import unicodedata

import openpyxl

# File raw không có cột Ma_Chuyende -> nhận diện theo tên file
THEO_TEN_FILE = [
    (r"ko in phim|không in phim|khong in phim", "CD.TK.0005"),
    (r"NS Đại tràng|NS Dai trang|gây mê khác", "KT01_19"),
    (r"hóa trị liên tục|hoá trị liên tục|hoa tri lien tuc", "DV.AG.0005_5"),
    (r"thụt tháo|thut thao", "DV.TK.0016_3"),
    (r"đường máu mao mạch", "XN.SC.0026"),
    (r"Dimer", "XN.SC.0022"),
    (r"cản quang chụp PET", "TH.SC.0052"),
    (r"máy ko có trong PLHĐ|may ko co", "CD.MAY"),
    (r"bs nghỉ|bs nghi", "DL.KH.0007"),
]


def _chuan(s):
    return re.sub(r"[\s_]+", "", str(s or "")).lower()


def _so(x):
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return None


MAY_RX = re.compile(r"^[A-Z]{1,6}\.\d+\.\d{5}\.\d+$")


def hoc_mau(thu_muc, duong_dan_json):
    mau, khoa = {}, {}
    gay_te = {}
    may_ngoai, dv_can_may = set(), set()
    phim = collections.defaultdict(collections.Counter)
    for goc, _, files in os.walk(thu_muc):
        for t in sorted(files):
            if not t.lower().endswith(".xlsx") or t.startswith("~$"):
                continue
            p = os.path.join(goc, t)
            try:
                wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            except Exception:
                continue
            cua_file = []
            for ws in wb.worksheets:
                it = ws.iter_rows(values_only=True)
                tieu_de, dong1 = None, None
                for i, r in zip(range(15), it):
                    ten = [str(c).strip() if c is not None else "" for c in r]
                    low = [_chuan(c) for c in ten]
                    if "machuyende" in low or ("macp" in low and "tencp" in low):
                        tieu_de = ten
                        break
                if not tieu_de:
                    continue
                while tieu_de and not tieu_de[-1]:
                    tieu_de.pop()
                low = [_chuan(c) for c in tieu_de]
                ma = None
                rows = []
                for r in it:
                    if any(c not in (None, "") for c in r):
                        rows.append(r)
                    if len(rows) >= 5000:
                        break
                if "machuyende" in low:
                    i = low.index("machuyende")
                    ma = next((str(r[i]) for r in rows if i < len(r) and r[i]), None)
                if not ma:
                    t_nfc = unicodedata.normalize("NFC", t)  # tên file trên macOS ở dạng NFD
                    ma = next((m for pat, m in THEO_TEN_FILE if re.search(pat, t_nfc, re.I)), None)
                if not ma:
                    continue
                ten_file = unicodedata.normalize("NFC", os.path.splitext(t)[0]).strip(" _")
                cu = mau.get(ma)
                # ưu tiên mẫu nhiều cột nhất (file đầy đủ nhất)
                cua_file.append(ma)
                if not cu or len(tieu_de) > len(cu["cot"]):
                    mau[ma] = {"ten_file": ten_file, "cot": tieu_de, "nguon": os.path.relpath(p, thu_muc)}
                # từ điển khoa
                for a, b in (("makhoa", "tenkhoa"), ("makhoaxml1", "tenkhoaxml1")):
                    if a in low and b in low:
                        ia, ib = low.index(a), low.index(b)
                        for r in rows:
                            if ia < len(r) and ib < len(r) and r[ia] and r[ib] and ";" not in str(r[ia]) \
                                    and str(r[ib]) != str(r[ia]):
                                khoa[str(r[ia])] = str(r[ib])
                cot = lambda r, c: r[low.index(c)] if c in low and low.index(c) < len(r) else None
                # giá gây tê BHXH đã áp (file PT gây tê)
                if ma == "PT.TK.0002" and "dongiagayte" in low:
                    for r in rows:
                        mc, g = cot(r, "macp"), _so(cot(r, "dongiagayte"))
                        if mc and g is not None:
                            gay_te[str(mc).strip()] = [g, str(cot(r, "ghichugayte") or "").strip()]
                # máy không có trong phụ lục hợp đồng: tên sheet là mã máy; sheet khác = DVKT không ghi mã máy
                if ma == "CD.MAY":
                    if MAY_RX.match(ws.title.strip()):
                        may_ngoai.add(ws.title.strip())
                    else:
                        for r in rows:
                            if cot(r, "macp") and not cot(r, "mamay"):
                                dv_can_may.add(str(cot(r, "macp")).strip())
                # mức trừ phim / đơn vị (file không in phim)
                if ma == "CD.TK.0005":
                    ix = {c: low.index(c) for c in ("macp", "dongiabv", "soluong", "tylett") if c in low}
                    ig = next((i for i, c in enumerate(low) if c.startswith("giảmtr")), None)
                    ign = next((i for i, c in enumerate(low) if c == "ghichú"), None)
                    for r in rows if ig is not None else []:
                        g, sl = _so(r[ig]), _so(r[ix["soluong"]]) or 1
                        tl = (_so(r[ix["tylett"]]) or 100) / 100 if "tylett" in ix else 1
                        if g is None or not r[ix["macp"]]:
                            continue
                        k = f"{r[ix['macp']]}|{_so(r[ix['dongiabv']]):.0f}"
                        phim[k][(round(g / sl / tl), str(r[ign]) if ign is not None else "")] += 1
            # file gộp nhiều chuyên đề (mỗi sheet 1 chuyên đề) -> đặt tên file riêng theo mã
            if len(set(cua_file)) > 1:
                for m_ in set(cua_file):
                    if mau[m_]["nguon"] == os.path.relpath(p, thu_muc):
                        mau[m_]["ten_file"] = f"01916_CD_{m_}"
    tru_phim = {k: list(c.most_common(1)[0][0]) for k, c in phim.items()}
    for v in mau.values():  # không lưu đường dẫn nguồn (có tên thư mục cá nhân)
        v.pop("nguon", None)
    kq = {"mau": mau, "khoa": khoa, "tru_phim": tru_phim}
    with open(duong_dan_json, "w", encoding="utf-8") as f:
        json.dump(kq, f, ensure_ascii=False, indent=1)
    noi_bo = {"gia_gay_te": gay_te, "may_ngoai_hd": sorted(may_ngoai), "dv_can_may": sorted(dv_can_may)}
    if gay_te or may_ngoai or dv_can_may:
        with open(os.path.join(os.path.dirname(duong_dan_json), "hoc_tu_bhxh.json"), "w", encoding="utf-8") as f:
            json.dump(noi_bo, f, ensure_ascii=False, indent=1)
    kq["noi_bo"] = {k: len(v) for k, v in noi_bo.items()}
    return kq


def doc(duong_dan_json):
    if os.path.exists(duong_dan_json):
        with open(duong_dan_json, encoding="utf-8") as f:
            return json.load(f)
    return {"mau": {}, "khoa": {}, "tru_phim": {}}

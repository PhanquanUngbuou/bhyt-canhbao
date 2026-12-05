"""Xuất kết quả soát ra Excel (cùng kiểu cột với file chuyên đề BHXH) và tổng hợp số liệu."""
import collections
import html

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import __version__
from .luat import so, tg

LOAI_KCB = {"01": "Khám", "02": "Ngoại trú", "03": "Nội trú", "04": "Nội trú ban ngày"}


def _t(s):
    d = tg(s)
    return d.strftime("%d/%m/%Y %H:%M") if d else (s or "")


def dong_chi_tiet(ma_cd, c):
    h, r = c["hs"] or {}, c["dong"] or {}
    return {
        "Ma_Chuyende": ma_cd,
        "Ma_LK": h.get("MA_LK"),
        "Ma_BN": h.get("MA_BN"),
        "Ho_Ten": h.get("HO_TEN"),
        "Ma_The": h.get("MA_THE_BHYT"),
        "Loai_KCB": LOAI_KCB.get(h.get("MA_LOAI_KCB"), h.get("MA_LOAI_KCB")),
        "Ngay_Vao": _t(h.get("NGAY_VAO")),
        "Ngay_Ra": _t(h.get("NGAY_RA")),
        "Ngay_YL": _t(r.get("NGAY_YL")),
        "Ma_CP": r.get("MA_DICH_VU") or r.get("MA_THUOC") or r.get("MA_VAT_TU"),
        "Ten_CP": r.get("TEN_DICH_VU") or r.get("TEN_THUOC") or r.get("TEN_VAT_TU"),
        "So_Luong": so(r.get("SO_LUONG")) if r else None,
        "Don_Gia_BH": so(r.get("DON_GIA_BH") or r.get("DON_GIA")) if r else None,
        "Thanh_Tien_BH": so(r.get("THANH_TIEN_BH")) if r else None,
        "Giam_tru_uoc_tinh": c["giam_tru"],
        "Giam_tru_BHTT_uoc_tinh": c["giam_tru_bh"],
        "Ghi_chu": c["ghi_chu"],
        "Ma_Khoa": r.get("MA_KHOA") or h.get("MA_KHOA"),
        "Ma_Bac_Si": r.get("MA_BAC_SI"),
        "Nguoi_Thuc_Hien": r.get("NGUOI_THUC_HIEN"),
        "Ma_Benh": h.get("MA_BENH_CHINH"),
        "Ma_Benh_KT": h.get("MA_BENH_KT"),
        "Chan_Doan_RV": h.get("CHAN_DOAN_RV"),
        "Khoa_xac_nhan (Đúng/Sai)": "",
        "Xu_ly (Sửa/Giải trình/Bổ sung HS)": "",
    }


def tong_hop(ket_qua):
    """Trả về list dòng tổng hợp theo chuyên đề, sắp theo tiền BHTT giảm dần."""
    tong = []
    for ma, (L, ds, loi) in ket_qua.items():
        tong.append(dict(
            ma=ma, ten=L["ten"], nhom=L["nhom"], can_cu=L["can_cu"], loi=loi,
            so_dong=len(ds), so_ho_so=len({(c["hs"] or {}).get("MA_LK") for c in ds}),
            giam_tru=sum(c["giam_tru"] for c in ds), giam_tru_bh=sum(c["giam_tru_bh"] for c in ds),
            gia_tri=sum(c["gia_tri"] or 0 for c in ds)))
    thu_tu = {"Tự động": 0, "Cần xem": 1, "Nhắc": 2}
    tong.sort(key=lambda x: (thu_tu.get(x["nhom"], 9), -x["giam_tru_bh"], -x["so_dong"]))
    return tong


def theo_khoa(ket_qua):
    d = collections.defaultdict(lambda: [0, 0.0])
    for ma, (L, ds, _) in ket_qua.items():
        if L["nhom"] == "Nhắc":
            continue
        for c in ds:
            k = (c["dong"] or {}).get("MA_KHOA") or (c["hs"] or {}).get("MA_KHOA") or "?"
            d[k][0] += 1
            d[k][1] += c["giam_tru_bh"]
    return sorted(d.items(), key=lambda x: -x[1][1])


TIEU_DE = PatternFill("solid", fgColor="1F4E78")


def _dinh_dang(ws, cot_tien=()):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = TIEU_DE
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(ws.columns, 1):
        dai = max((len(str(c.value)) if c.value is not None else 0) for c in list(col)[:200])
        ws.column_dimensions[get_column_letter(i)].width = min(max(dai + 2, 9), 60)
    for i in cot_tien:
        for c in list(ws.columns)[i - 1][1:]:
            c.number_format = "#,##0"


def xuat_excel(ket_qua, duong_dan, thong_tin, chi_tiet=True, ten_khoa=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tong_hop"
    ws.append(["STT", "Mã chuyên đề", "Nội dung", "Nhóm", "Số hồ sơ", "Số dòng", "Giảm trừ ước tính (tổng chi)",
               "Giảm trừ BHTT ước tính", "Giá trị chi phí liên quan", "Căn cứ"])
    th = tong_hop(ket_qua)
    for i, t in enumerate(th, 1):
        ws.append([i, t["ma"], t["ten"] + (f"  [LỖI LUẬT: {t['loi']}]" if t["loi"] else ""), t["nhom"], t["so_ho_so"],
                   t["so_dong"], t["giam_tru"], t["giam_tru_bh"], t["gia_tri"], t["can_cu"]])
    ws.append([])
    ws.append(["", "", "TỔNG (không gồm nhóm Nhắc)", "", "", sum(t["so_dong"] for t in th if t["nhom"] != "Nhắc"),
               sum(t["giam_tru"] for t in th), sum(t["giam_tru_bh"] for t in th)])
    ws.append([])
    for k, v in thong_tin.items():
        ws.append(["", "", k, v])
    _dinh_dang(ws, (7, 8, 9))

    wk = wb.create_sheet("Theo_khoa")
    wk.append(["Mã khoa", "Tên khoa", "Số dòng cảnh báo", "Giảm trừ BHTT ước tính"])
    for k, (n, m) in theo_khoa(ket_qua):
        wk.append([k, (ten_khoa or {}).get(k, ""), n, m])
    _dinh_dang(wk, (4,))
    if not chi_tiet:
        wb.save(duong_dan)
        return

    for t in th:
        if not t["so_dong"]:
            continue
        L, ds, _ = ket_qua[t["ma"]]
        wsd = wb.create_sheet(t["ma"].replace("/", "_")[:31])
        rows = [dong_chi_tiet(t["ma"], c) for c in ds]
        cot = list(rows[0].keys())
        wsd.append(cot)
        for r in rows:
            wsd.append([r[c] for c in cot])
        _dinh_dang(wsd, [cot.index(c) + 1 for c in ("Don_Gia_BH", "Thanh_Tien_BH", "Giam_tru_uoc_tinh", "Giam_tru_BHTT_uoc_tinh")])
    wb.save(duong_dan)


def _tien(x):
    return f"{x:,.0f}".replace(",", ".")


def html_tong_hop(ket_qua, thong_tin, link_excel=None, lien_ket=None, ten_khoa=None):
    th = tong_hop(ket_qua)
    lien_ket = lien_ket or {}
    e = html.escape
    hang = []
    for t in th:
        lop = {"Tự động": "td", "Cần xem": "cx", "Nhắc": "nh"}.get(t["nhom"], "")
        hang.append(
            f"<tr><td><a href='#{e(t['ma'])}'>{e(t['ma'])}</a></td><td>{e(t['ten'])}"
            f"{'<br><b class=loi>Lỗi luật: ' + e(t['loi']) + '</b>' if t['loi'] else ''}</td>"
            f"<td><span class='tag {lop}'>{e(t['nhom'])}</span></td><td class=s>{t['so_ho_so']}</td><td class=s>{t['so_dong']}</td>"
            f"<td class=s>{_tien(t['giam_tru_bh'])}</td><td class=s>{_tien(t['gia_tri'])}</td><td class=cc>{e(t['can_cu'])}</td>"
            f"<td>{('<a href=' + chr(39) + e(lien_ket[t['ma']]) + chr(39) + '>Tải</a>') if t['ma'] in lien_ket else ''}</td></tr>")
    tong_bh = sum(t["giam_tru_bh"] for t in th)
    chi_tiet = []
    for t in th:
        if not t["so_dong"]:
            continue
        L, ds, _ = ket_qua[t["ma"]]
        ds2 = sorted(ds, key=lambda c: -c["giam_tru_bh"])[:50]
        dong = "".join(
            f"<tr><td>{e(str((c['hs'] or {}).get('HO_TEN', '')))}</td><td>{e(str((c['hs'] or {}).get('MA_LK', '')))}</td>"
            f"<td>{e(_t((c['dong'] or {}).get('NGAY_YL')))}</td>"
            f"<td>{e(str((c['dong'] or {}).get('TEN_DICH_VU') or (c['dong'] or {}).get('TEN_THUOC') or (c['dong'] or {}).get('TEN_VAT_TU') or ''))[:70]}</td>"
            f"<td class=s>{_tien(c['giam_tru_bh'])}</td><td>{e(c['ghi_chu'])}</td></tr>" for c in ds2)
        chi_tiet.append(f"<h3 id='{e(t['ma'])}'>{e(t['ma'])} – {e(t['ten'])} ({t['so_dong']} dòng"
                        f"{', hiển thị 50 dòng tiền lớn nhất' if t['so_dong'] > 50 else ''})</h3>"
                        f"<table><tr><th>Người bệnh</th><th>Mã LK</th><th>Ngày YL</th><th>Chi phí</th><th>BHTT ước trừ</th><th>Ghi chú</th></tr>{dong}</table>")
    khoa = "".join(f"<tr><td>{e(k)} {e((ten_khoa or {}).get(k, ''))}</td><td class=s>{n}</td><td class=s>{_tien(m)}</td></tr>" for k, (n, m) in theo_khoa(ket_qua)[:20])
    tt = "".join(f"<div><b>{e(k)}:</b> {e(str(v))}</div>" for k, v in thong_tin.items())
    nut = f"<a class=nut href='{e(link_excel)}'>Tải file Excel tổng hợp tất cả chuyên đề (mỗi chuyên đề 1 sheet)</a>" if link_excel else ""
    return f"""
<section class=tom>
  <div class=the><div class=so>{_tien(tong_bh)} đ</div><div>BHTT có nguy cơ bị từ chối (ước tính)</div></div>
  <div class=the><div class=so>{sum(t['so_dong'] for t in th if t['nhom'] != 'Nhắc'):,}</div><div>dòng chi phí cần xử lý</div></div>
  <div class=the><div class=so>{len({(c['hs'] or {}).get('MA_LK') for _, (L, ds, _) in ket_qua.items() if L['nhom'] != 'Nhắc' for c in ds}):,}</div><div>hồ sơ có cảnh báo</div></div>
</section>
<div class=tt>{tt}</div>{nut}
<h2>Theo chuyên đề</h2>
<p class=chu>Tự động = sai thống kê/khai báo, nên sửa dữ liệu trước khi gửi. Cần xem = khoa đối chiếu bệnh án. Nhắc = kiểm tra giấy tờ (không tính vào tổng tiền).</p>
<table><tr><th>Mã</th><th>Nội dung</th><th>Nhóm</th><th>Hồ sơ</th><th>Dòng</th><th>BHTT ước trừ</th><th>Giá trị liên quan</th><th>Căn cứ</th><th>File mẫu BHXH</th></tr>{''.join(hang)}</table>
<h2>Theo khoa (20 khoa nhiều tiền nhất)</h2>
<table><tr><th>Khoa</th><th>Dòng</th><th>BHTT ước trừ</th></tr>{khoa}</table>
<h2>Chi tiết</h2>{''.join(chi_tiet)}
"""


CSS = """
body{font-family:-apple-system,Segoe UI,Arial,sans-serif;margin:0;background:#f5f7fa;color:#1d2733}
header{background:#1F4E78;color:#fff;padding:14px 24px}header h1{margin:0;font-size:20px}
main{padding:16px 24px;max-width:1400px}
table{border-collapse:collapse;width:100%;background:#fff;margin:8px 0 18px;font-size:13px}
th,td{border:1px solid #dde3ea;padding:5px 8px;text-align:left;vertical-align:top}th{background:#eaf0f6}
td.s{text-align:right;white-space:nowrap}td.cc{font-size:11px;color:#555;max-width:320px}
.tom{display:flex;gap:14px;flex-wrap:wrap}.the{background:#fff;border:1px solid #dde3ea;border-radius:8px;padding:12px 18px;min-width:220px}
.so{font-size:24px;font-weight:700;color:#b42318}
.tag{padding:2px 8px;border-radius:10px;font-size:12px;white-space:nowrap}.td{background:#fde2e1}.cx{background:#fff1c2}.nh{background:#e3ecf7}
.nut{display:inline-block;background:#1F4E78;color:#fff;padding:8px 14px;border-radius:6px;text-decoration:none;margin:10px 0}
.tt{font-size:13px;color:#444;margin-top:10px}.chu{font-size:13px;color:#555}.loi{color:#b42318}
form{background:#fff;border:1px solid #dde3ea;border-radius:8px;padding:14px;margin-bottom:16px}
input[type=text]{width:70%;padding:7px;font-size:14px}button{padding:8px 16px;font-size:14px;background:#1F4E78;color:#fff;border:0;border-radius:6px;cursor:pointer}
"""


def trang_html(than, tieu_de="Cảnh báo nguy cơ xuất toán BHYT"):
    return f"<!DOCTYPE html><html lang=vi><head><meta charset=utf-8><title>{tieu_de}</title><style>{CSS}</style></head>" \
           f"<body><header><h1>{tieu_de} – BV Ung bướu Hà Nội (01916) <small style='font-weight:normal;font-size:13px'>phiên bản {__version__}</small></h1></header><main>{than}</main></body></html>"

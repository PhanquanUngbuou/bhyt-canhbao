"""Một lượt soát: nhập XML -> chạy các chuyên đề trong danhmuc/chuyen_de.xlsx -> xuất file theo mẫu BHXH."""
import os
import time
from datetime import datetime

from . import baocao, cauhinh, chuyende, docxml, luat, maubhxh, xuatbhxh

GOC = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
THU_MUC_DM = os.path.join(GOC, "danhmuc")
THU_MUC_KQ = os.path.join(GOC, "ketqua")
DB = os.path.join(GOC, "dulieu", "canhbao.db")
DAU_VAO_MAC_DINH = os.path.join(GOC, "XML_dau_vao")
FILE_CD = os.path.join(THU_MUC_DM, "chuyen_de.xlsx")
FILE_MAU = os.path.join(THU_MUC_DM, "mau_bhxh.json")


def kiem_tra_chuyen_de():
    ds, loi = chuyende.doc(FILE_CD)
    return ds, loi


def hoc_mau(thu_muc, bao=print):
    kq = maubhxh.hoc_mau(thu_muc, FILE_MAU)
    bao(f"Đã học {len(kq['mau'])} mẫu chuyên đề, {len(kq['khoa'])} tên khoa, {len(kq['tru_phim'])} mức trừ phim.")
    return kq


def soat(nguon, bao=print):
    t0 = time.time()
    if not os.path.exists(nguon):
        raise FileNotFoundError(f"Không thấy thư mục/file: {nguon}")
    os.makedirs(THU_MUC_KQ, exist_ok=True)
    cauhinh.tao_file_mau(THU_MUC_DM)
    ds_cd, loi_cd = chuyende.doc(FILE_CD)
    for l in loi_cd:
        bao("  ! " + l)
    mau = maubhxh.doc(FILE_MAU)
    con = docxml.ket_noi(DB)
    bao(f"Đang đọc XML từ {nguon} ...")
    lo, so_hs, loi = docxml.nhap(con, nguon, lambda i, n: bao(f"  đã đọc {i}/{n} file"))
    if not so_hs:
        raise ValueError("Không đọc được hồ sơ nào. Kiểm tra thư mục có file .xml theo chuẩn QĐ 3176 không.")
    ma_lks = [r[0] for r in con.execute("SELECT MA_LK FROM XML1 WHERE _LO=?", (lo,))]
    bat = [c for c in ds_cd if c["_BAT"]]
    bao(f"Đã nhập {so_hs} hồ sơ ({len(loi)} file lỗi). Đang chạy {len(bat)} chuyên đề ...")
    ctx = luat.NguCanh(con, ma_lks, cauhinh.doc_cau_hinh(THU_MUC_DM), cauhinh.doc_danh_muc(THU_MUC_DM))
    ctx.mau = mau
    kq = chuyende.chay(ctx, ds_cd)
    ra = [h.get("NGAY_RA", "")[:8] for h in ctx.hs.values() if h.get("NGAY_RA")]
    thieu = [n for n, k in (("nghi_phep.xlsx", "nghi_phep"), ("may_hop_dong.xlsx", "may_hop_dong"),
                            ("gia_gay_te.xlsx", "gia_gay_te")) if k not in ctx.dm]
    thong_tin = {
        "Nguồn dữ liệu": nguon,
        "Số hồ sơ soát": f"{so_hs:,}",
        "Ngày ra viện": f"{min(ra)} – {max(ra)}" if ra else "",
        "Thời điểm chạy": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "File XML lỗi": len(loi),
        "Chuyên đề đang bật / tổng": f"{len(bat)} / {len(ds_cd)}",
        "Lỗi khai báo chuyên đề": " | ".join(loi_cd) or "không",
        "Danh mục chưa có (luật liên quan bị bỏ qua/tính thiếu tiền)": ", ".join(thieu) or "đủ",
        "Mẫu cột BHXH": f"{len(mau.get('mau', {}))} chuyên đề" if mau.get("mau") else "chưa học – dùng cột chuẩn",
        "Lưu ý": "Số tiền là ước tính theo cách BHXH đã trừ các quý trước; kết luận cuối cùng thuộc về giám định viên.",
    }
    ten = "CanhBao_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    thu_muc_lan = os.path.join(THU_MUC_KQ, ten)
    os.makedirs(thu_muc_lan)
    files = xuatbhxh.xuat_tat_ca(kq, mau, thu_muc_lan, dv=ctx.dv)
    p_xlsx = os.path.join(thu_muc_lan, "00_TONG_HOP.xlsx")
    baocao.xuat_excel(kq, p_xlsx, thong_tin, chi_tiet=False, ten_khoa=mau.get("khoa"))
    def than_html(tien_to):
        return baocao.html_tong_hop(kq, thong_tin, link_excel=tien_to + "00_TONG_HOP.xlsx",
                                    lien_ket={m: tien_to + os.path.basename(p) for m, p in files.items()},
                                    ten_khoa=mau.get("khoa"))
    than = than_html("")
    p_html = os.path.join(thu_muc_lan, "00_TONG_HOP.html")
    with open(p_html, "w", encoding="utf-8") as f:
        f.write(baocao.trang_html(than))
    if loi:
        with open(os.path.join(thu_muc_lan, "file_XML_loi.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(loi))
    bao(f"Xong sau {time.time() - t0:.0f} giây. {len(files)} file chuyên đề trong {thu_muc_lan}")
    return dict(kq=kq, thong_tin=thong_tin, xlsx=p_xlsx, html=p_html, than=than_html(f"/ketqua/{ten}/"), ten=ten,
                thu_muc=thu_muc_lan)

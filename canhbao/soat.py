"""Một lượt soát: nhập XML -> chạy các chuyên đề trong danhmuc/chuyen_de.xlsx -> xuất file theo mẫu BHXH."""
import os
import time
from datetime import datetime

from . import __version__, baocao, cauhinh, chuyende, docxml, luat, maubhxh, soangiaitrinh, sotonghop, xuatbhxh

GOC = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
THU_MUC_DM = os.path.join(GOC, "danhmuc")
THU_MUC_KQ = os.path.join(GOC, "ketqua")
DB = os.path.join(GOC, "dulieu", "canhbao.db")
DAU_VAO_MAC_DINH = os.path.join(GOC, "XML_dau_vao")
FILE_CD = os.path.join(THU_MUC_DM, "chuyen_de.xlsx")
FILE_MAU = os.path.join(THU_MUC_DM, "mau_bhxh.json")
TEN_TM_BHXH = "File_tung_chuyen_de_mau_BHXH"


def kiem_tra_chuyen_de():
    ds, loi = chuyende.doc(FILE_CD)
    return ds, loi


def hoc_mau(thu_muc, bao=print):
    kq = maubhxh.hoc_mau(thu_muc, FILE_MAU)
    bao(f"Đã học {len(kq['mau'])} mẫu chuyên đề, {len(kq['khoa'])} tên khoa, {len(kq['tru_phim'])} mức trừ phim"
        + (f", {kq['noi_bo']['gia_gay_te']} giá gây tê, {kq['noi_bo']['may_ngoai_hd']} máy ngoài PLHĐ, "
           f"{kq['noi_bo']['dv_can_may']} DVKT bắt buộc mã máy (lưu danhmuc/hoc_tu_bhxh.json)" if kq.get("noi_bo") else "") + ".")
    return kq


def soat(nguon, bao=print):
    t0 = time.time()
    if not os.path.exists(nguon):
        raise FileNotFoundError(f"Không thấy thư mục/file: {nguon}")
    os.makedirs(THU_MUC_KQ, exist_ok=True)
    cauhinh.tao_file_mau(THU_MUC_DM)
    try:
        chuyende.tao_sheet_chua_chay(FILE_CD)
    except Exception:  # file đang mở trong Excel -> dùng danh sách mặc định
        pass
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
    try:
        tk_gt = soangiaitrinh.soan(con, kq)
    except Exception as e:  # soạn giải trình lỗi không được làm hỏng lượt soát
        tk_gt = {}
        bao(f"  ! Soạn sẵn giải trình bị lỗi: {e}")
    ra = [h.get("NGAY_RA", "")[:8] for h in ctx.hs.values() if h.get("NGAY_RA")]
    thieu = [n for n, k in (("nghi_phep.xlsx", "nghi_phep"), ("may_hop_dong.xlsx hoặc --hoc-mau", "may_ngoai_hd"),
                            ("gia_gay_te.xlsx hoặc --hoc-mau", "gia_gay_te_bhxh")) if k not in ctx.dm
             and not (k == "may_ngoai_hd" and "may_hop_dong" in ctx.dm)
             and not (k == "gia_gay_te_bhxh" and "gia_gay_te" in ctx.dm)]
    thong_tin = {
        "Nguồn dữ liệu": nguon,
        "Số hồ sơ soát": f"{so_hs:,}",
        "Ngày ra viện": f"{min(ra)[6:8]}/{min(ra)[4:6]}/{min(ra)[:4]} – {max(ra)[6:8]}/{max(ra)[4:6]}/{max(ra)[:4]}" if ra else "",
        "Phiên bản phần mềm": __version__,
        "Thời điểm chạy": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "File XML lỗi": len(loi),
        "Chuyên đề đang bật / tổng": f"{len(bat)} / {len(ds_cd)}",
        "Lỗi khai báo chuyên đề": " | ".join(loi_cd) or "không",
        "Danh mục chưa có (luật liên quan bị bỏ qua/tính thiếu tiền)": ", ".join(thieu) or "đủ",
        "Danh mục NVYT (tên bác sĩ)": f"{len(ctx.dm.get('nhan_vien', {}))} người" if ctx.dm.get("nhan_vien")
        else "chưa có danhmuc/nhan_vien.xlsx – chỉ hiện mã CCHN (nạp bằng: chay.py --nap-nhan-vien <FileNhanVienYTe.xlsx>)",
        "Mẫu cột BHXH": f"{len(mau.get('mau', {}))} chuyên đề" if mau.get("mau") else "chưa học – dùng cột chuẩn",
        "Soạn sẵn giải trình (thử nghiệm)": " | ".join(
            f"{m}: " + ", ".join(f"{k} {v}" for k, v in d.items()) for m, d in tk_gt.items()) or "không",
        "Lưu ý": "Số tiền là ước tính theo cách BHXH đã trừ các quý trước; kết luận cuối cùng thuộc về giám định viên.",
    }
    # Tên thư mục: thời điểm soát (để xếp đúng thứ tự) + khoảng ngày ra viện của dữ liệu
    khoang = f"RV_{min(ra)[6:8]}.{min(ra)[4:6]}-{max(ra)[6:8]}.{max(ra)[4:6]}.{max(ra)[:4]}" if ra else "RV_khong_ro"
    ten = datetime.now().strftime("%Y-%m-%d_%Hh%M") + "_" + khoang
    i = 2
    while os.path.exists(os.path.join(THU_MUC_KQ, ten)):  # soát 2 lần trong cùng 1 phút
        ten = datetime.now().strftime("%Y-%m-%d_%Hh%M") + f"_{khoang}_lan{i}"
        i += 1
    thu_muc_lan = os.path.join(THU_MUC_KQ, ten)
    os.makedirs(thu_muc_lan)
    thu_muc_bhxh = os.path.join(thu_muc_lan, TEN_TM_BHXH)
    files = xuatbhxh.xuat_tat_ca(kq, mau, thu_muc_bhxh, dv=ctx.dv)
    p_xlsx = os.path.join(thu_muc_lan, f"00_TONG_HOP_CHUYEN_DE_{khoang}.xlsx")
    bao("Đang ghi file tổng hợp các chuyên đề ...")
    nv = {}
    try:  # tên BS ký giấy ra viện (XML7) làm dự phòng; danh mục NVYT (danhmuc/nhan_vien.xlsx) ưu tiên
        for m_, t_ in con.execute("SELECT MA_BS, TEN_BS FROM XML7 WHERE MA_BS<>'' AND TEN_BS<>''"):
            for a_, b_ in zip(m_.split(";"), t_.split(";")):
                nv[a_.strip()] = (b_.strip(), "")
    except Exception:
        pass
    nv.update(ctx.dm.get("nhan_vien", {}))
    ten_khoa = {k: v for k, v in ctx.cau_hinh.get("ten_khoa_bo_sung", {}).items() if not k.startswith("_")}
    ten_khoa.update(mau.get("khoa") or {})
    sotonghop.xuat(kq, thong_tin, p_xlsx, ten_khoa=ten_khoa, dv=ctx.dv,
                   chua_chay=chuyende.doc_chua_chay(FILE_CD, THU_MUC_DM), ky_truoc=cauhinh.doc_ky_truoc(THU_MUC_DM),
                   ds_cd=ds_cd, nhan_vien=nv)
    def than_html(tien_to):
        return baocao.html_tong_hop(kq, thong_tin, link_excel=tien_to + os.path.basename(p_xlsx),
                                    lien_ket={m: tien_to + TEN_TM_BHXH + "/" + os.path.basename(p) for m, p in files.items()},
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

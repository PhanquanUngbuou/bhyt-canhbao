"""Điểm khởi động.
  python chay.py                          -> mở giao diện trên trình duyệt
  python chay.py <thư mục XML>            -> soát ngay, không cần giao diện
  python chay.py --hoc-mau <thư mục BHXH> -> học mẫu cột từ file chuyên đề BHXH gửi
  python chay.py --nap-nhan-vien <file .xlsx> -> nạp danh mục NVYT (FileNhanVienYTe) để hiện tên bác sĩ
  python chay.py --dong-goi <file .zip> [--kem-lich-su] -> gói dữ liệu nội bộ (không có trên GitHub) để mang sang máy khác
  python chay.py --mo-goi <file .zip>      -> nạp gói dữ liệu nội bộ trên máy mới
  python chay.py --kiem-tra               -> kiểm tra file danhmuc/chuyen_de.xlsx
  python chay.py --nap-tt22 <file .xlsx>  -> nạp Phụ lục III TT 22/2023 (giá + ghi chú "chưa bao gồm")
  python chay.py --nap-bien-ban <file .docx> <nhãn, VD Q3/2026> -> nạp số tiền BHXH đã từ chối để so sánh
"""
import sys

if __name__ == "__main__":
    a = sys.argv[1:]
    if a and a[0] == "--hoc-mau":
        from canhbao import soat
        soat.hoc_mau(a[1])
    elif a and a[0] == "--nap-tt22":
        from canhbao import cauhinh, soat
        print(f"Đã nạp {cauhinh.nap_tt22(a[1], soat.THU_MUC_DM)} dịch vụ vào danhmuc/gia_tt22.json")
    elif a and a[0] == "--nap-bien-ban":
        from canhbao import cauhinh, soat
        print(f"Đã nạp {cauhinh.nap_bien_ban(a[1], a[2], soat.THU_MUC_DM)} chuyên đề của {a[2]} vào danhmuc/bhxh_ky_truoc.json")
    elif a and a[0] == "--nap-nhan-vien":
        from canhbao import cauhinh, soat
        print(f"Đã nạp {cauhinh.nap_nhan_vien(a[1], soat.THU_MUC_DM)} nhân viên vào danhmuc/nhan_vien.xlsx")
    elif a and a[0] == "--dong-goi":
        from canhbao import goi, soat
        co = goi.dong_goi(soat.GOC, a[1], "--kem-lich-su" in a)
        print(f"Đã đóng gói {len(co)} file vào {a[1]}:\n  " + "\n  ".join(co))
        print("Gói có thông tin nội bộ: chỉ chép qua USB/ổ mạng của BV, không gửi qua Zalo, email ngoài.")
    elif a and a[0] == "--mo-goi":
        from canhbao import goi, soat
        print("Đã nạp: " + ", ".join(goi.mo_goi(soat.GOC, a[1])))
    elif a and a[0] == "--kiem-tra":
        from canhbao import soat
        ds, loi = soat.kiem_tra_chuyen_de()
        print(f"{len(ds)} chuyên đề, {sum(c['_BAT'] for c in ds)} đang bật")
        print("\n".join(loi) or "Không có lỗi.")
    elif a:
        from canhbao import soat
        kq = soat.soat(a[0])
        print("Mở báo cáo:", kq["html"])
    else:
        from canhbao import web
        web.chay()

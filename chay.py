"""Điểm khởi động.
  python chay.py                          -> mở giao diện trên trình duyệt
  python chay.py <thư mục XML>            -> soát ngay, không cần giao diện
  python chay.py --hoc-mau <thư mục BHXH> -> học mẫu cột từ file chuyên đề BHXH gửi
  python chay.py --kiem-tra               -> kiểm tra file danhmuc/chuyen_de.xlsx
"""
import sys

if __name__ == "__main__":
    a = sys.argv[1:]
    if a and a[0] == "--hoc-mau":
        from canhbao import soat
        soat.hoc_mau(a[1])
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

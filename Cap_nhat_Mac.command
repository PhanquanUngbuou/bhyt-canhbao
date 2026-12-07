#!/bin/bash
# Bấm đúp để cập nhật phần mềm lên bản mới nhất trên GitHub (cần mạng, máy đã cài Git).
# Dữ liệu nội bộ (dulieu, ketqua, nhan_vien.xlsx, bhxh_ky_truoc.json, hoc_tu_bhxh.json...) giữ nguyên.
cd "$(dirname "$0")"
echo "Phiên bản đang dùng: $(cat VERSION 2>/dev/null)"
dung() { echo; echo "$1"; read -p "Bấm Enter để đóng"; exit 1; }
command -v git >/dev/null || dung "Máy chưa cài Git. Mở Terminal gõ: xcode-select --install  (hoặc cập nhật bằng Cách 2 trong HUONG_DAN.md)"
[ -d .git ] || dung "Thư mục này không tải bằng Git: cập nhật bằng Cách 2 (tải ZIP, chép đè) trong HUONG_DAN.md"
echo "Đang tải bản mới..."
git pull --ff-only || dung "Cập nhật lỗi. Thường do máy này đã tự sửa file của phần mềm (vd danhmuc/chuyen_de.xlsx, cau_hinh.json). Báo phòng KHTH."
if [ -x ".venv/bin/pip" ]; then
  echo "Kiểm tra thư viện..."
  .venv/bin/pip install -q -r requirements.txt || dung "Cài thư viện lỗi (kiểm tra mạng)."
fi
echo
echo "Xong. Phiên bản hiện tại: $(cat VERSION)"
read -p "Bấm Enter để đóng"

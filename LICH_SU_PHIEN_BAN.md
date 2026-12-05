# Lịch sử phiên bản

## 3.1 – 06/12/2026

Đối chiếu từng chuyên đề với file raw BHXH quý III/2026 và sửa theo đúng cách BHXH tính:

- **XN.TK.0001**: GPB, tế bào học (áp nhuộm, HE, chọc hút kim nhỏ) làm ≥2 lần/ngày ở BN khám/ngoại trú chuyển về mã này như BHXH. **XN.TK.0002** chỉ còn nội trú.
- **DV.TK.0001**: thêm X-quang, siêu âm vú, khớp (BHXH Q3 có trừ). Vẫn bỏ CT, MRI, PET vì có chuyên đề riêng.
- **CD.KC.0003 PET/CT** (TT 39/2024 STT 05), tách 2 luật khoảng cách:
  - Lymphoma, phổi, thực quản, đại trực tràng, vòm: trừ khi chụp lại dưới 6 tháng.
  - Ung thư khác: trừ khi chụp lại dưới 1 năm.
  - Vẫn soát theo loại ung thư.
- **CD.SC.0002**: thêm dòng nhắc "soát vị trí chụp" cho CT toàn thân 64-128 dãy ở BN chưa có chẩn đoán ung thư.
- **TH.CC.0005 thuốc cản quang**: chỉ cảnh báo khi cả đợt không có DVKT dùng cản quang. Bản cũ so ±1 ngày nên báo nhầm ca y lệnh thuốc khác ngày chụp.
- **DV.TK.0003 thở máy + oxy**: so tổng ngày thở máy/oxy với số ngày giường. Phần vượt bị trừ, trừ oxy trước.
- **DL.SQ.0008 (mới)**: cảnh báo khi điều dưỡng hoặc KTV đứng tên chỉ định thuốc, DVKT, VTYT đi kèm PTTT (tra chức danh trong danh mục NVYT).
- Kiểu luật KHOANG_CACH có thêm cột MA_BENH để giới hạn nhóm bệnh (`!` = trừ các mã này).
- Hướng dẫn cách mở phần mềm trên Mac khi macOS chặn file tải từ GitHub.

## 3.0 – 06/12/2026

Mốc đánh số phiên bản. Gồm toàn bộ tính năng đến ngày này, cùng các sửa đổi:

- **XN.TK.0008 Phản ứng hoà hợp**, tính lại đúng như BHXH (khớp 104/104 nhóm trong file raw Q3/2026):
  - Chỉ tính XN hoà hợp 22ºC nước muối, bỏ loại có kháng globulin.
  - Đếm túi máu theo chế phẩm máu (nhóm 17), không đếm chi phí vận chuyển máu.
  - So từng ngày y lệnh. Ca có truyền máu ở ngày sau được ghi rõ "Giải trình: truyền máu ngày sau".
- **KT01_19 Nội soi đại trực tràng + Gây mê khác**: ghi rõ cách tính (NS + gây mê khác − 677.500 đ) và nêu rõ là lỗi cách tính tiền, không xét chẩn đoán. Cột "Bị trừ bao nhiêu" không còn ghi nhầm "toàn bộ dòng".
- **File tổng hợp:**
  - Thêm sheet Giải thích.
  - Mỗi sheet chuyên đề có 3 dòng giải thích bằng lời thường.
  - Thêm cột tên và mã bác sĩ chỉ định, người thực hiện (từ danh mục NVYT).
- Thư mục kết quả gọn hơn. Có lệnh đóng gói và mở gói dữ liệu nội bộ để chuyển máy.

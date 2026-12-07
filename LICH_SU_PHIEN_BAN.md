# Lịch sử phiên bản

## 3.5 – 07/12/2026

- **Thông tin từ XML giúp giải trình (mới)**: mỗi sheet chuyên đề có thêm nhóm cột tím "THÔNG TIN TỪ XML GIÚP GIẢI TRÌNH". App chỉ đưa thông tin, không kết luận đồng ý hay không đồng ý trừ; NVYT xem và tự quyết định.
  - "Thông tin tìm thấy trong XML": kết luận GPB, xét nghiệm (Hb, tiểu cầu, bạch cầu, CRP, triglycerid…), chẩn đoán, đoạn bệnh án, hội chẩn, thuốc dùng trong ngày.
  - "Câu gợi ý (khoa tự quyết định dùng hay không)": chỉ viết khi có bằng chứng thật; không có thì để trống, không ghi "xxx".
  - Áp dụng cho 23 chuyên đề: GPB, thừa DVKT/XN trong ngày (đếm số vị trí theo kết quả tế bào/GPB), gây tê/PP_VO_CAM, PET/CT (ghi có hội chẩn chụp PET), marker, nhóm máu, PCT, LDL, đông máu, hoá trị liên tục (giờ chạy máy, phác đồ), nội soi TMH, CT 64 dãy, Zoledronic, L-Ornithin, EGFR, SCC, Troponin, HbA1c, Rituximab/CD20, giường HSTC, thuốc an thần, thay băng.
  - Bỏ câu phủ định ("không khó thở") khi tìm triệu chứng.
- **Cập nhật phần mềm bằng bấm đúp**: thêm `Cap_nhat_Mac.command` và `Cap_nhat_Windows.bat` (tự tải bản mới từ GitHub, cài thêm thư viện nếu cần). Hướng dẫn ở mục 6b trong HUONG_DAN.md, kèm cách tải ZIP chép đè cho máy không có Git.

## 3.4 – 06/12/2026

- **KT221 ngày giường**: câu cảnh báo viết bằng lời thường, ví dụ "Tính 5 ngày giường, được tối đa 4: vào 26/11, ra 30/11: ngày ra − ngày vào = 4 ngày (ra viện bình thường không được cộng 1)". Cách tính theo nguyên văn Điều 4c khoản 1 TT 39/2024:
  - Ra viện bình thường: ra − vào.
  - Tử vong, nặng xin về, chuyển viện: ra − vào + 1.
  - Vào ra trong ngày trên 4 giờ: 1 ngày.
  - Cột "Số ngày ĐT (HIS ghi)" là số HIS đếm cả ngày vào lẫn ngày ra. Bỏ khỏi danh sách cần xác nhận.
- **Sheet chuyên đề gọn hơn**:
  - Mã máy chỉ hiện ở chuyên đề về máy; Số ngày ĐT chỉ ở chuyên đề giường, thở máy.
  - PTTT trong đợt và Mã người thực hiện chỉ ở chuyên đề liên quan.
  - Tự bỏ cột trống, bỏ Khoa ra viện khi trùng khoa chỉ định.
  - Cột phụ đổi tên tiếng Việt (VD "Tỷ lệ BHXH trả", "Triglycerid (mmol/L)").
  - File theo mẫu BHXH giữ nguyên cột.

## 3.3 – 06/12/2026

- **XN.SC.0026 Đường máu mao mạch (mới, nhóm Nhắc, không tính tiền)**: nhắc các dòng XN đường máu mao mạch tại giường để trống mã máy. BHXH Q3 trừ vì "máy không cung cấp đủ hồ sơ" (biên bản 704.000 đ). Luật tạm, chờ danh sách máy đo đường huyết đã đăng ký với BHXH để cảnh báo máy ngoài danh sách.

## 3.2 – 06/12/2026

- **PT.TK.0002 vô cảm**: HIS đang ghi PP_VO_CAM = 4 ("vô cảm khác") cho mọi PTTT, kể cả cắt gan, cắt tuỵ, mổ nội soi phổi. Đây là lỗi ánh xạ dữ liệu, không phải gây tê thật. Biên bản Q3 chốt 287 triệu trên ~6 tỷ BHXH sàng lọc.
  - Dịch vụ không có giá gây tê phê duyệt (chỉ mổ được khi gây mê): ước trừ 0 đ, ghi "lỗi khai báo – sửa PP_VO_CAM = 1". Cột Tien_rui_ro_neu_khong_sua là mức BHXH sẽ đưa vào danh sách nếu gửi nguyên.
  - Dịch vụ có giá gây tê: ước trừ phần chênh nếu thực tế gây tê.
  - Báo cáo nhắc lỗi hàng loạt khi ≥ 90% PTTT trong lô cùng ghi 4. Chuyển nhóm "Cần xem". Bản 3.1 tính trừ toàn bộ là sai (~828 triệu/tuần).
- **KT01_19 nội soi**:
  - Chỉ soi đại trực tràng mà tính Gây mê khác: vẫn cảnh báo. Cùng ngày có soi thực quản – dạ dày thì dùng Gây mê khác là đúng, không cảnh báo.
  - Thêm nhánh như BHXH Q3: Nội soi đại trực tràng cùng ngày thực hiện với Nội soi can thiệp cắt polyp → trừ toàn bộ dòng nội soi đại trực tràng.
- Kiểu CUNG_NGAY: cú pháp `@khong_kem:` trong MA_B; PHAM_VI "Cùng ngày thực hiện" (theo NGAY_TH_YL).
- Một dòng chi phí bị 2 luật cùng chuyên đề bắt chỉ tính 1 lần (lấy mức trừ cao hơn).
- Sheet ChuaChay: CD.MAY, PT.TK.0002 tự ẩn khi đã học từ file BHXH; bỏ KT08 (đã đối chiếu).

## 3.1 – 06/12/2026

Đối chiếu từng chuyên đề với file raw BHXH quý III/2026 (thư mục `App BHYT/quý III`) và sửa theo đúng cách BHXH tính:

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
- **PT.TK.0002 PT gây tê**: học giá gây tê BHXH đã áp (185 dịch vụ) từ file raw. Có giá gây tê: trừ phần chênh. Không có giá phê duyệt: trừ toàn bộ như BHXH (trước đây phần mềm tính 0 đ).
- **CD.MAY**: học danh sách máy ngoài phụ lục HĐ và DVKT bắt buộc mã máy từ file "máy ko có trong PLHĐ"; dùng được cả khi chưa có may_hop_dong.xlsx.
- **XN.CN.0001 Khí máu**: so theo thời gian ±60 phút (BHXH trừ Điện giải đồ làm cách khí máu ≤ 52 phút), trước đây đòi trùng y lệnh nên không bắt được.
- **KT93 Pro-calcitonin**: thêm dòng cảnh báo Pro-calcitonin giá 414.700 đ "không có chỉ định" (BHXH trừ 32/35 dòng); dòng giá 56.100 đ chỉ xét khoảng cách 24 giờ.
- **TH.SC.0003 L-Ornithin**: nhận cả tên biệt dược Hepa-Merz, Vin-Hepa.
- **KT08 PTTT thứ 2**: ngày có phẫu thuật thì thủ thuật khác 80%, phẫu thuật thứ 2 50%; tính cả trường hợp BV giảm bằng số lượng 0,8 / 0,5.
- **XN.TK.0009 LDL**: trừ mọi LDL khi cùng ngày đủ Cholesterol TP, HDL-C, Triglycerid như BHXH; ghi kèm giá trị Triglycerid (XML4) để giải trình.
- **VT.SQ.0005**: thêm danh sách "kiểm tra" VTYT dùng trong PTTT mà ngày y lệnh không có PTTT (chưa tính tiền, như BHXH).
- `--hoc-mau` sửa lỗi không nhận file có tên tiếng Việt trên Mac (Unicode NFD) → nhận thêm 5 chuyên đề. Phần học nội bộ lưu ở `danhmuc/hoc_tu_bhxh.json` (không đưa lên GitHub, có trong gói dữ liệu).
- Bộ chọn mới trong chuyen_de.xlsx: `gia:>=400000` (theo đơn giá); PHAM_VI "±N phút".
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

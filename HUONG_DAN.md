# Phần mềm cảnh báo nguy cơ xuất toán BHYT – bản 0.2

Phần mềm đọc file XML hồ sơ (chuẩn QĐ 130/4750/3176) **trước khi gửi lên cổng giám định**. Nó chạy các luật mô phỏng những chuyên đề BHXH Hà Nội đã dùng để trừ tiền BV các quý trước, rồi xuất danh sách ca có nguy cơ theo từng chuyên đề, từng khoa.

Mọi xử lý diễn ra **trên máy này**: dữ liệu người bệnh không gửi đi đâu, trang web chỉ mở được từ chính máy đang chạy.

## 1. Mở phần mềm

- **Máy Mac:** bấm đúp `Mo_phan_mem_Mac.command`.
- **Máy Windows:** bấm đúp `Mo_phan_mem_Windows.bat`. Máy cần có Python 3.9 trở lên, tải tại python.org, khi cài nhớ tích "Add to PATH".

Lần đầu mở, phần mềm tự cài thư viện nên máy cần có mạng. Những lần sau không cần mạng. Trình duyệt sẽ tự mở trang soát. Muốn tắt phần mềm thì đóng cửa sổ đen (Terminal hoặc cmd).

## 2. Soát một đợt dữ liệu

1. Xuất XML từ HIS: các file `data_..._3176.xml`, hoặc nén thành một file .zip.
2. Chép vào thư mục `XML_dau_vao`. Cách khác là dán đường dẫn thư mục chứa XML vào ô trên trang.
3. Bấm **Soát**. Khoảng 3.600 hồ sơ mất chừng 20 giây.
4. Xem kết quả trên trang. Mỗi chuyên đề có nút **Tải** để lấy file Excel riêng.

Có thể soát hằng ngày hoặc hằng tuần. Hồ sơ đã nhập rồi mà nhập lại sẽ được thay bằng bản mới. Lịch sử được giữ trong `dulieu/canhbao.db` để soát các luật cần đối chiếu nhiều đợt, như khoảng cách dùng Zoledronic hay hồ sơ trùng thời gian.

Có thể chạy không qua giao diện:

```bash
.venv/bin/python chay.py "/đường/dẫn/thư mục XML"
```

## 3. Đọc kết quả

Mỗi lần soát tạo một thư mục `ketqua/CanhBao_<ngày giờ>/`, gồm:

- **00_TONG_HOP.xlsx / .html:** mỗi chuyên đề một dòng: số hồ sơ, số dòng chi phí, **tiền BHTT ước tính có nguy cơ bị trừ**, căn cứ. Thêm sheet Theo_khoa.
- **Mỗi chuyên đề một file**, đặt tên và xếp cột **giống file raw BHXH gửi** (VD `01916_Q3.26 ko in phim.xlsx`, `01916_CD_PT_GAYTE_NGOC.xlsx`). Có cột Giam_tru, Giam_tru_BHTT, Ghi chú như BHXH. Hai cột cuối màu cam **Khoa_xac_nhan** và **Xu_ly** để giao khoa điền.

Ba nhóm cảnh báo:

| Nhóm | Ý nghĩa | Việc cần làm |
|---|---|---|
| **Tự động** | Sai thống kê, khai báo. BHXH kết luận ngay trên dữ liệu điện tử | Sửa dữ liệu trên HIS rồi xuất lại XML trước khi gửi |
| **Cần xem** | Phụ thuộc chỉ định, bệnh án | Khoa đối chiếu bệnh án: đúng thì bổ sung căn cứ, sai thì sửa |
| **Nhắc** | Lỗi quy trình mà XML không thể hiện, như ghi số phim và chữ ký BN nhận phim | Kiểm tra giấy tờ. Không cộng vào tổng tiền |

**Số tiền chỉ là ước tính**, tính theo cách BHXH đã trừ ở quý II và quý III/2026. Kết luận cuối cùng vẫn thuộc về giám định viên.

## 4. Danh mục cần BV cung cấp (thư mục `danhmuc`)

Có các file mẫu tên `..._MAU.xlsx`. Điền xong thì **đổi tên bỏ đuôi `_MAU`** để phần mềm dùng:

| File | Dùng cho luật | Cột |
|---|---|---|
| `nghi_phep.xlsx` | DL.KH.0007: y lệnh trong ngày bác sĩ nghỉ | MA_BAC_SI, HO_TEN, TU_NGAY, DEN_NGAY, LY_DO |
| `may_hop_dong.xlsx` | CD.MAY: máy không có trong phụ lục hợp đồng | MA_MAY, TEN_MAY |
| `gia_gay_te.xlsx` | PT.TK.0002: tính tiền chênh lệch gây mê/gây tê | MA_DICH_VU, TEN_DICH_VU, DON_GIA_GAY_TE |

Chưa có file nào thì luật tương ứng sẽ bỏ qua hoặc chưa tính được tiền. Trang kết quả có ghi rõ file nào còn thiếu.

`cau_hinh.json` chứa tham số luật: mã DVKT, giá mã thay thế, ngưỡng ngày… Mở bằng Notepad hoặc TextEdit để sửa. **Phòng KHTH cần xác nhận lại quy tắc cộng 1 ngày giường** (mục `giuong`), đối chiếu điểm a, b khoản 1 Điều 4c TT 35/2016 (sửa bởi TT 39/2024).

## 5. Thêm, sửa chuyên đề (phòng KHTH tự làm, không cần lập trình)

Toàn bộ chuyên đề nằm trong **`danhmuc/chuyen_de.xlsx`**, mỗi chuyên đề một dòng. Trên trang phần mềm, mục **Chuyên đề** có nút **Mở file chuyên đề** và báo dòng nào khai sai. Sheet `HuongDan` trong file giải thích chi tiết.

- **Tắt/bật:** cột BAT = Không / Có.
- **Sửa ngưỡng, đối tượng, cách trừ:** sửa ô tương ứng, lưu file, soát lại.
- **Thêm chuyên đề mới:** chép một dòng cùng kiểu làm mẫu, sửa mã (đúng mã BHXH), điều kiện, căn cứ.

Các kiểu luật có sẵn:

| Kiểu | Dùng khi | Ví dụ |
|---|---|---|
| CUNG_NGAY | A bị trừ khi có B trong cùng y lệnh/ngày/đợt | SA ổ bụng + SA tiết niệu; NS đại tràng + gây mê khác |
| PHAI_DI_KEM | A bị trừ khi KHÔNG có B | Thuốc cản quang không có chụp có tiêm |
| VUOT_SO_LUONG | Tổng SL của A trong ngày/đợt vượt ngưỡng | GPB ≥ 2 lần/ngày (ngưỡng 1) |
| KHOANG_CACH | A làm lại quá sớm so với lần trước | Pro-calcitonin < 24 giờ, Zoledronic < 21 ngày |
| THEO_BENH | A chỉ được thanh toán với một số mã ICD | Marker, PET/CT, thuốc theo TT 20 |
| TRU_CO_DINH | Mọi dòng A đều bị trừ (toàn bộ hoặc mức cố định) | |
| DAC_THU | Luật lập trình riêng, chỉ sửa được tên, nhóm, bật/tắt | Giường thừa, không in phim, phản ứng hòa hợp, PP_VO_CAM |

Ô MA_A / MA_B: `18.0119.0028` (đúng mã), `25.*` (mọi mã bắt đầu 25.), `ten:hồng cầu lưới` (tên chứa), `nhom:10` (nhóm chi phí), `duong:2.*` (đường dùng thuốc). Dấu `;` = HOẶC, `&` = VÀ, `!` = KHÔNG.

Chuyên đề cần logic hoàn toàn mới mà 6 kiểu trên không diễn đạt được thì mới phải nhờ người viết phần mềm thêm một luật DAC_THU.

### Học mẫu file BHXH mỗi quý

Khi nhận bộ file chuyên đề mới từ BHXH: trên trang, mục **Học mẫu file BHXH**, dán đường dẫn thư mục chứa các file đó rồi bấm **Học mẫu**. Hoặc chạy:

```bash
.venv/bin/python chay.py --hoc-mau "/đường/dẫn/thư mục BHXH"
```

Phần mềm học tên file, thứ tự cột, tên khoa và **mức trừ phim từng dịch vụ** (từ file "ko in phim"), lưu ở `danhmuc/mau_bhxh.json`.

### Nạp bảng giá TT 22/2023 (khi Bộ Y tế sửa giá)

Chuyên đề "VTYT đã bao gồm trong giá DVKT" (VT.SQ.0006_1) tra ghi chú "chưa bao gồm…" ở Phụ lục III TT 22/2023. Khi có bảng giá mới (file .xlsx, sheet "Phụ lục III"), chạy:

```bash
.venv/bin/python chay.py --nap-tt22 "/đường/dẫn/Phu luc TT 22 2023.xlsx"
```

Kết quả lưu ở `danhmuc/gia_tt22.json`. Khung giờ khám ngoại trú, giá giường HSCC và số ngày giường ngoại khoa tối đa sau mổ nằm trong `danhmuc/cau_hinh.json`.

## 6. Bảo mật

- Thư mục `dulieu` và `ketqua` chứa thông tin người bệnh. Không gửi qua mạng xã hội hoặc email ngoài.
- Muốn xoá dữ liệu cũ: tắt phần mềm, rồi xoá file `dulieu/canhbao.db`.

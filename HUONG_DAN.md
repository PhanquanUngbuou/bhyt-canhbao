# Phần mềm cảnh báo nguy cơ xuất toán BHYT – phiên bản 3.5

Số phiên bản nằm trong file `VERSION`, hiện trên trang phần mềm và trong file tổng hợp. Mỗi lần cập nhật lên GitHub tăng phiên bản (3.0, 3.1, 3.2…) và ghi thay đổi vào `LICH_SU_PHIEN_BAN.md`.

Phần mềm đọc file XML hồ sơ (chuẩn QĐ 130/4750/3176) **trước khi gửi lên cổng giám định**. Nó chạy các luật mô phỏng những chuyên đề BHXH Hà Nội đã dùng để trừ tiền BV các quý trước, rồi xuất danh sách ca có nguy cơ theo từng chuyên đề, từng khoa.

Mọi xử lý diễn ra **trên máy này**: dữ liệu người bệnh không gửi đi đâu, trang web chỉ mở được từ chính máy đang chạy.

## 1. Mở phần mềm

- **Máy Mac:** bấm đúp `Mo_phan_mem_Mac.command`.
  - Bản tải từ GitHub về, lần đầu macOS báo *"Not Opened – Apple could not verify..."*. Bấm **Done** (không bấm Move to Trash).
  - Sau đó vào **System Settings → Privacy & Security**, kéo xuống mục Security, bấm **Open Anyway** cạnh dòng `Mo_phan_mem_Mac.command`, rồi bấm đúp lại.
  - Hoặc mở Terminal, gõ `cd ` (có dấu cách), kéo thư mục phần mềm vào cửa sổ, Enter, rồi chạy: `xattr -dr com.apple.quarantine . && chmod +x Mo_phan_mem_Mac.command`.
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

Kết quả nằm trong thư mục `ketqua` của phần mềm. Trên máy KHTH, đường dẫn là `Desktop/KHTH/App BHYT/CanhBaoBHYT/ketqua/`. Trên trang phần mềm có nút **Mở thư mục kết quả**.

Mỗi lần soát tạo một thư mục, tên gồm ngày giờ soát và khoảng ngày ra viện của dữ liệu, VD `2026-12-06_00h03_RV_26.11-03.12.2026`. Thư mục xếp theo thời gian, cái cuối là lần mới nhất.

Thư mục mỗi lần soát gồm:

- **`00_TONG_HOP_CHUYEN_DE_<từ ngày>-<đến ngày>.xlsx`**: file chính để gửi lãnh đạo và các khoa.
  - **Sheet Tổng hợp:**
    - Phần A là các chuyên đề đã chạy: số hồ sơ, số dòng, tiền ước trừ, khoa nhiều cảnh báo nhất, số tiền BHXH đã từ chối các quý trước. **Bấm vào mã chuyên đề để nhảy sang sheet chi tiết.**
    - Phần B là các chuyên đề chưa chạy được, chạy một phần hoặc cần xác nhận quy tắc, kèm thông tin còn thiếu và đơn vị có thể cung cấp.
    - Phần C là thông tin lần soát.
  - **Sheet Giải thích:** ý nghĩa 3 nhóm (Tự động, Cần xem, Nhắc), cách tính tiền trừ, ý nghĩa từng cột, cách khoa điền, và từng chuyên đề nói bằng lời thường.
  - **Sheet Theo khoa:** số cảnh báo và tiền của từng khoa.
  - **Mỗi chuyên đề có phát hiện một sheet**, viết cho bác sĩ, điều dưỡng, KTV đọc:
    - Đầu sheet có 3 dòng màu: BHXH kiểm tra gì, bị trừ phần nào, khoa cần làm gì. Nội dung này sửa ở 3 cột GIAI_THICH, PHAN_BI_TRU, VIEC_CAN_LAM trong `danhmuc/chuyen_de.xlsx`.
    - Bảng chia 4 nhóm cột:
      - Người bệnh và đợt điều trị: khoa, họ tên, năm sinh, thẻ, ngày vào/ra, chẩn đoán, mã LK.
      - Chi phí bị cảnh báo: ngày y lệnh, tên và mã BS chỉ định, tên dịch vụ, số lượng, đơn giá, tiền, tên và mã người thực hiện, mã máy.
      - Cảnh báo: vì sao, bị trừ bao nhiêu (toàn bộ hay một phần), hướng giải trình, tiền ước trừ, các PTTT trong đợt.
      - **4 cột vàng để khoa điền:** xác nhận, cách xử lý (chọn từ danh sách), nội dung giải trình, người giải trình.
    - Mỗi đợt điều trị một màu nền xen kẽ. Dòng cuối tự cộng theo bộ lọc.
- **00_TONG_HOP.html:** xem nhanh trên trình duyệt.
- Thư mục con **File_tung_chuyen_de_mau_BHXH**: mỗi chuyên đề một file đặt tên và xếp cột **giống file raw BHXH gửi** (VD `01916_Q3.26 ko in phim.xlsx`), dùng khi cần đối chiếu đúng mẫu BHXH.

### Tên bác sĩ

XML chỉ có mã CCHN. Tên lấy từ danh mục NVYT đã gửi BHXH (FileNhanVienYTe). Khi danh mục thay đổi, nạp lại:

```bash
.venv/bin/python chay.py --nap-nhan-vien "/đường/dẫn/FileNhanVienYTe.xlsx"
```

Phần mềm chỉ giữ mã CCHN, họ tên, khoa, chức danh, phạm vi chuyên môn vào `danhmuc/nhan_vien.xlsx` (không giữ CCCD, ngày sinh). File này **không đưa lên GitHub**.

### Danh sách chuyên đề chưa chạy được

Nằm ở sheet **ChuaChay** trong `danhmuc/chuyen_de.xlsx`. Phòng KHTH tự thêm, sửa, xoá dòng. Cột AN_KHI_CO_FILE: dòng tự ẩn khi file danh mục đó (VD `nghi_phep.xlsx`) đã có. Chuyên đề BHXH đã trừ các quý trước mà phần mềm chưa có luật sẽ tự hiện ở phần B.

### Số tiền BHXH đã từ chối các quý trước

Lấy từ biên bản giám định (file .docx). Mỗi quý nạp một lần:

```bash
.venv/bin/python chay.py --nap-bien-ban "/đường/dẫn/Biên bản giám định Q4.docx" Q4/2026
```

Số liệu lưu ở `danhmuc/bhxh_ky_truoc.json`, **không đưa lên GitHub**. File tổng hợp hiện 2 quý gần nhất. Tên khoa chưa học được từ file BHXH thì thêm vào mục `ten_khoa_bo_sung` trong `danhmuc/cau_hinh.json`.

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

Lệnh này còn học giá gây tê BHXH đã áp và danh sách máy ngoài phụ lục hợp đồng, lưu ở `danhmuc/hoc_tu_bhxh.json` (nội bộ, không đưa lên GitHub; chuyển máy bằng gói dữ liệu).

Phần mềm học tên file, thứ tự cột, tên khoa và **mức trừ phim từng dịch vụ** (từ file "ko in phim"), lưu ở `danhmuc/mau_bhxh.json`.

### Nạp bảng giá TT 22/2023 (khi Bộ Y tế sửa giá)

Chuyên đề "VTYT đã bao gồm trong giá DVKT" (VT.SQ.0006_1) tra ghi chú "chưa bao gồm…" ở Phụ lục III TT 22/2023. Khi có bảng giá mới (file .xlsx, sheet "Phụ lục III"), chạy:

```bash
.venv/bin/python chay.py --nap-tt22 "/đường/dẫn/Phu luc TT 22 2023.xlsx"
```

Kết quả lưu ở `danhmuc/gia_tt22.json`. Khung giờ khám ngoại trú, giá giường HSCC và số ngày giường ngoại khoa tối đa sau mổ nằm trong `danhmuc/cau_hinh.json`.

## 6. Chuyển sang máy khác

GitHub chỉ chứa phần mềm. Dữ liệu nội bộ phải mang sang máy mới bằng USB hoặc ổ mạng của BV:
- danh mục NVYT;
- số liệu biên bản BHXH;
- nghỉ phép, máy hợp đồng, giá gây tê;
- lịch sử hồ sơ.

**Trên máy cũ**, đóng gói:

```bash
.venv/bin/python chay.py --dong-goi "/Volumes/USB/goi_canhbao.zip" --kem-lich-su
```

`--kem-lich-su` thêm file `dulieu/canhbao.db`, khoảng 10–15 MB. Các luật so với lần trước (Zoledronic, HbA1c, mỡ máu, PET/CT) cần lịch sử này. File có dữ liệu người bệnh. Không cần lịch sử thì bỏ chữ `--kem-lich-su`.

**Trên máy mới:**

1. Lấy phần mềm. Cách 1: tải từ GitHub (repo private, cần tài khoản được mời). Cách 2: chép cả thư mục `CanhBaoBHYT`, trừ thư mục `.venv`.
2. Bấm đúp `Mo_phan_mem_Mac.command` (Mac) hoặc `Mo_phan_mem_Windows.bat` (Windows) một lần để phần mềm tự cài thư viện.
3. Nạp gói:

```bash
.venv/bin/python chay.py --mo-goi "/Volumes/USB/goi_canhbao.zip"
```

Trên Windows thay `.venv/bin/python` bằng `.venv\Scripts\python`.

## 6b. Cập nhật phần mềm lên bản mới

Số phiên bản đang dùng hiện trên trang phần mềm. Bản mới nhất xem trong `LICH_SU_PHIEN_BAN.md` trên GitHub.

**Cách 1 – máy đã tải phần mềm bằng Git (khuyên dùng):** bấm đúp `Cap_nhat_Mac.command` (Mac) hoặc `Cap_nhat_Windows.bat` (Windows). File tự tải bản mới, cài thêm thư viện nếu bản mới cần, rồi báo số phiên bản. Lần đầu có thể phải đăng nhập GitHub. Máy chưa có Git: Mac gõ `xcode-select --install` trong Terminal; Windows tải tại git-scm.com.

**Cách 2 – máy không có Git:**
1. Vào trang repo trên GitHub, bấm **Code → Download ZIP** (cần tài khoản được mời).
2. Giải nén, **chép đè** toàn bộ vào thư mục `CanhBaoBHYT` cũ, chọn Thay thế. Không xoá thư mục cũ.
3. Dữ liệu nội bộ không có trong file ZIP nên được giữ nguyên: `dulieu/`, `ketqua/`, `.venv`, `nhan_vien.xlsx`, `bhxh_ky_truoc.json`, `hoc_tu_bhxh.json`, `gia_gay_te.xlsx`, `may_hop_dong.xlsx`, `nghi_phep.xlsx`.
4. `danhmuc/chuyen_de.xlsx` và `danhmuc/cau_hinh.json` được thay bằng bản mới (luật mới). Máy nào đã tự thêm tên khoa vào `cau_hinh.json` thì thêm lại.

Sau khi cập nhật, mở phần mềm như thường và kiểm tra số phiên bản trên trang.

## 7. Bảo mật

- Thư mục `dulieu` và `ketqua` chứa thông tin người bệnh. Không gửi qua mạng xã hội hoặc email ngoài.
- Muốn xoá dữ liệu cũ: tắt phần mềm, rồi xoá file `dulieu/canhbao.db`.

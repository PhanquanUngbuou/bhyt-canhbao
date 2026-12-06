"""Sổ chuyên đề: danhmuc/chuyen_de.xlsx. Phòng KHTH thêm/sửa/tắt chuyên đề ở đây, không cần sửa code."""
import inspect
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from . import giaithich, kieuluat, luat

COT = ["BAT", "MA_CD", "TEN_CD", "NHOM", "KIEU", "DOI_TUONG", "MA_A", "MA_B", "PHAM_VI", "NGUONG",
       "DON_VI_NGUONG", "MA_BENH", "CACH_TRU", "GIA_THAY_THE", "LY_DO", "CAN_CU", "TEN_FILE", "GHI_CHU", "DANH_DAU",
       "GIAI_THICH", "PHAN_BI_TRU", "VIEC_CAN_LAM"]

GIAI_THICH = {
    "BAT": "Có = chạy; Không = tạm tắt",
    "MA_CD": "Mã chuyên đề, ghi đúng như BHXH (VD XN.TK.0002)",
    "TEN_CD": "Tên chuyên đề",
    "NHOM": "Tự động / Cần xem / Nhắc",
    "KIEU": "Kiểu luật – xem sheet HuongDan",
    "DOI_TUONG": "Tất cả / Nội trú / Ngoại trú",
    "MA_A": "Chi phí bị kiểm tra (bị trừ) – cú pháp ở sheet HuongDan",
    "MA_B": "Chi phí liên quan (điều kiện). Kiểu CUNG_NGAY: thêm @khong_kem: <điều kiện> = có dòng này trong phạm vi thì không cảnh báo",
    "PHAM_VI": "Cùng y lệnh / Cùng ngày / ±1 ngày / Trong đợt; thêm chữ 'gộp mã' để cộng chung các mã",
    "NGUONG": "Số: SL tối đa, hoặc khoảng cách tối thiểu",
    "DON_VI_NGUONG": "ngày / giờ (cho KHOANG_CACH)",
    "MA_BENH": "THEO_BENH: mã ICD được thanh toán, cách nhau ; (C34 = mọi mã bắt đầu C34). Kiểu khác: chỉ áp cho các mã này; bắt đầu bằng ! = trừ các mã này",
    "CACH_TRU": "Toàn bộ / Chênh lệch giá / Mức cố định / Không tính tiền",
    "GIA_THAY_THE": "Giá mã đúng (Chênh lệch giá) hoặc mức trừ 1 đơn vị (Mức cố định)",
    "LY_DO": "Lý do in ra file",
    "CAN_CU": "Căn cứ pháp lý",
    "TEN_FILE": "Tên file kết quả (để trống = theo mẫu BHXH)",
    "GHI_CHU": "Ghi chú nội bộ",
    "DANH_DAU": "Nhãn in ra cột Danh_dau (khi 1 chuyên đề có nhiều dòng, VD marker: bieumo, vu...)",
    "GIAI_THICH": "Lời thường cho BS, ĐD: BHXH kiểm tra gì (in ở đầu sheet chuyên đề)",
    "PHAN_BI_TRU": "Lời thường: bị trừ phần nào (cả dòng / phần chênh / phần vượt...)",
    "VIEC_CAN_LAM": "Lời thường: khoa cần làm gì, giải trình thế nào",
}

CQ_THUOC = "ten:omnipaque|xenetix|ultravist|iopami|iohexol|iopromid|iobitridol|iodixanol|visipaque|telebrix"
VTYT_TT = "nhom:10&ten:bơm tiêm|kim tiêm|dây truyền|kim luồn"

# (BAT, MA_CD, TEN, NHOM, KIEU, DOI_TUONG, MA_A, MA_B, PHAM_VI, NGUONG, DV_NGUONG, MA_BENH, CACH_TRU, GIA, LY_DO, CAN_CU, GHI_CHU)
MAC_DINH = [
    ("Có", "CD.TK.0005", "XQ, CT, MRI không in phim (nội trú)", "Tự động", "DAC_THU", "Nội trú", "", "", "", "", "", "", "", "",
     "Chi phí chẩn đoán hình ảnh không in phim", "TT 39/2024/TT-BYT; CV 6155 BHXH",
     "Mức trừ/đơn vị học từ file 'ko in phim' của BHXH. Muốn cả ngoại trú: đổi DOI_TUONG = Tất cả"),
    ("Có", "KT221", "Giường thống kê thừa", "Tự động", "DAC_THU", "Nội trú", "", "", "", "", "", "", "", "",
     "Giường thống kê thanh toán nhiều hơn số ngày điều trị",
     "Điểm a, b khoản 1 Điều 4c TT 35/2016 (sửa bởi TT 39/2024)", "Quy tắc +1 ngày ở cau_hinh.json – CẦN XÁC NHẬN"),
    ("Có", "XN.TK.0002", "Xét nghiệm Giải phẫu bệnh thống kê thừa", "Tự động", "VUOT_SO_LUONG", "Tất cả",
     "25.*&!ten:hóa mô miễn dịch|hoá mô miễn dịch", "", "Cùng ngày", 1, "", "", "Toàn bộ", "",
     "Thống kê thanh toán giải phẫu bệnh không đúng điều kiện TT 39/2024", "STT 46 Danh mục 2 TT 39/2024/TT-BYT",
     "Mã 25.* = chuyên khoa GPB; không tính nhuộm HMMD (tính theo dấu ấn)"),
    ("Có", "KT01_19", "Nội soi đại trực tràng + Gây mê khác", "Tự động", "CUNG_NGAY", "Tất cả",
     "02.0259.*;02.0262.*", "09.9000.1894_BS", "Cùng ngày", "", "", "", "Chênh lệch giá", 677500,
     "DVKT nằm trong quy trình của DVKT khác", "Quy trình 45, 46, 50, 52-55 QĐ 3805/QĐ-BYT", "Giá thay thế = mã NS có gây mê"),
    ("Có", "DV.AG.0005_5", "Hoá trị liên tục tính 2 ngày liền nhau", "Cần xem", "DAC_THU", "Tất cả", "12.0366.1165", "", "", "", "", "", "", "",
     "Thống kê thanh toán thừa số lượng", "QĐ 3338/QĐ-BYT ngày 09/09/2013", "CẦN XÁC NHẬN cách BHXH tính"),
    ("Có", "CD.TK.0002", "Chụp XQ ngực 2 tư thế thống kê sai", "Tự động", "CUNG_NGAY", "Tất cả",
     "18.0120.0028", "18.0119.0028", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "Áp sai giá: dịch vụ chụp XQ ngực thẳng nghiêng có giá cho quy trình chụp 2 tư thế", "TT 23/2024/TT-BYT", ""),
    ("Có", "CD.TK.0004", "Chụp XQ khớp vai 2 tư thế thống kê sai", "Tự động", "CUNG_NGAY", "Tất cả",
     "18.0101.0028", "18.0100.0028", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "Áp sai giá: dịch vụ chụp XQ vai thẳng nghiêng có giá cho quy trình chụp 2 tư thế", "TT 23/2024/TT-BYT", ""),
    ("Có", "KT217", "Siêu âm ổ bụng cùng SA hệ tiết niệu / tử cung phần phụ", "Tự động", "CUNG_NGAY", "Tất cả",
     r"ten:^Siêu âm ổ bụng \(gan", "ten:^Siêu âm (hệ tiết niệu|tử cung phần phụ)", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "DVKT nằm trong quy trình của DVKT khác", "Điểm a khoản 4 Điều 4 TT 35/2016; STT 73 QĐ 3805/QĐ-BYT", ""),
    ("Có", "KT226", "Hồng cầu lưới cùng ngày huyết đồ, tuỷ đồ", "Tự động", "CUNG_NGAY", "Tất cả",
     "ten:hồng cầu lưới", "ten:huyết đồ|tủy đồ|tuỷ đồ|tế bào học tủy xương", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "DVKT nằm trong quy trình của DVKT khác", "Điểm a khoản 4 Điều 4 TT 35/2016; QĐ 4401, QĐ 3336/QĐ-BYT", ""),
    ("Có", "XN.CN.0001", "Khí máu làm đồng thời Điện giải đồ, Lactat, Calci ion", "Tự động", "CUNG_NGAY", "Tất cả",
     "ten:Điện giải đồ|Định lượng Lactat|Calci ion", "ten:Khí máu", "Cùng y lệnh", "", "", "", "Toàn bộ", "",
     "Xét nghiệm có kết quả từ việc thực hiện DVKT khác", "Điểm b khoản 4 Điều 4 TT 35/2016/TT-BYT", ""),
    ("Có", "XN.TK.0008", "Phản ứng hoà hợp nhiều hơn số túi máu", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Thống kê thanh toán thừa XN phản ứng hoà hợp", "Khoản 5 Điều 43 TT 26/2013/TT-BYT", ""),
    ("Có", "PT.TK.0002", "Phẫu thuật gây tê thanh toán giá gây mê", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "PP_VO_CAM khác 1 (gây mê) nhưng thanh toán giá gây mê", "Phụ lục VI TT 21/2024/TT-BYT; CV 1731/BHXH-GĐĐT",
     "Tính tiền cần danhmuc/gia_gay_te.xlsx"),
    ("Có", "VT.SQ.0006_4", "VTYT tiêm truyền cùng ngày Truyền hoá chất", "Tự động", "CUNG_NGAY", "Tất cả",
     VTYT_TT, "ten:Truyền hóa chất|Truyền hoá chất", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "VTYT đã kết cấu trong giá DVKT Truyền hoá chất tĩnh mạch", "Quyết định phê duyệt giá", ""),
    ("Có", "VT.SQ.0003", "VTYT nội trú ngày không có thuốc tiêm", "Tự động", "PHAI_DI_KEM", "Nội trú",
     VTYT_TT, "duong:2.*;!nhom:10&ten:Truyền|tiêm", "Cùng ngày", "", "", "", "Toàn bộ", "",
     "Thống kê thanh toán thừa VTYT tiêm truyền ở BN nội trú không sử dụng thuốc tiêm", "TT 23/2024/TT-BYT", ""),
    ("Có", "TH.CC.0005", "Thuốc cản quang không có DVKT dùng cản quang", "Tự động", "PHAI_DI_KEM", "Tất cả",
     CQ_THUOC, "ten:có tiêm|tiêm thuốc cản quang|có thuốc cản quang|chất tương phản|chụp.*mạch|nút mạch|số hóa xóa nền|xoá nền|niệu đồ|đường mật",
     "±1 ngày", "", "", "", "Toàn bộ", "",
     "Thanh toán thừa thuốc cản quang khi không thực hiện DVKT 'chưa bao gồm thuốc cản quang'", "TT 23/2024/TT-BYT", ""),
    ("Có", "KT183", "Chụp CT có thuốc cản quang nhưng không dùng thuốc", "Tự động", "PHAI_DI_KEM", "Tất cả",
     "nhom:2&ten:cắt lớp vi tính.*(có tiêm|có thuốc cản quang)&!ten:không tiêm|không có thuốc", CQ_THUOC,
     "Trong đợt", "", "", "", "Không tính tiền", "",
     "Áp sai tên và giá DVKT chụp CLVT không dùng thuốc thành có dùng thuốc", "Quyết định phê duyệt giá", ""),
    ("Có", "KT93", "Pro-calcitonin lặp lại dưới 24 giờ", "Tự động", "KHOANG_CACH", "Tất cả",
     "ten:calcitonin", "", "", 24, "giờ", "", "Toàn bộ", "",
     "Xét nghiệm Pro-Calcitonin không đúng quy định TT 39/2024", "STT 8 Danh mục 1 TT 39/2024/TT-BYT", ""),
    ("Có", "TH.KC.0003", "Thuốc Zoledronic sử dụng tần suất cao", "Cần xem", "KHOANG_CACH", "Tất cả",
     "ten:zoledron|zometa", "", "", 21, "ngày", "", "Toàn bộ", "",
     "Chỉ định sử dụng thuốc không theo hướng dẫn sử dụng thuốc", "HDSD thuốc; TT 20/2022/TT-BYT",
     "Cần dữ liệu các tháng trước mới so được"),
    ("Có", "XN.KH.0002", "Định nhóm máu ABO, Rh sai chỉ định", "Cần xem", "PHAI_DI_KEM", "Tất cả",
     "ten:Định nhóm máu", "nhom:7;nhom:8;ten:truyền máu|khối hồng cầu|tiểu cầu|huyết tương", "Trong đợt", "", "", "", "Toàn bộ", "",
     "Chỉ định định nhóm máu ABO, Rh(D) với BN không truyền máu, phẫu thuật trong đợt", "QĐ 4401/QĐ-BYT ngày 9/11/2012 (biên bản BHXH ghi nhầm 4410)", ""),
    ("Có", "CD.TK.0001", "Chụp CT 64-128 dãy nhiều lần trong ngày", "Cần xem", "VUOT_SO_LUONG", "Tất cả",
     "nhom:2&ten:cắt lớp vi tính.*64", "", "Cùng ngày (gộp mã)", 1, "", "", "Không tính tiền", "",
     "Chụp CT 64-128 dãy nhiều lần trong ngày y lệnh", "TT 39/2024/TT-BYT", ""),
    ("Có", "XN.TK.0001", "Thừa xét nghiệm, thủ thuật ở BN ngoại trú", "Cần xem", "VUOT_SO_LUONG", "Ngoại trú",
     "nhom:1&!25.*", "", "Cùng ngày", 1, "", "", "Toàn bộ", "",
     "Thống kê thanh toán thừa số lượng", "QĐ 130, 4750, 3176/QĐ-BYT", ""),
    ("Có", "DV.TK.0008", "DVKT nội trú làm nhiều lần trong cùng ngày", "Cần xem", "VUOT_SO_LUONG", "Nội trú",
     "ten:sinh thiết|chọc hút|tế bào học&!25.*&!ten:hóa mô miễn dịch|cắt lạnh", "", "Cùng ngày", 1, "", "", "Toàn bộ", "",
     "Thống kê thanh toán thừa số lượng DVKT trong ngày y lệnh", "QĐ 3176/QĐ-BYT", ""),
    ("Có", "KT08", "PTTT lần 2 trở đi trong cùng ngày", "Cần xem", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Thanh toán sai tỷ lệ PTTT thứ 2 trở đi", "Khoản 2 Điều 4d TT 35/2016 (sửa bởi TT 39/2024)", "Tỷ lệ 50%/80% – CẦN XÁC NHẬN"),
    ("Có", "XN.TK.0009", "Xét nghiệm LDL nội suy", "Cần xem", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Giảm trừ XN LDL do có kết quả tính từ XN khác", "Điểm b khoản 4 Điều 4 TT 35/2016", ""),
    ("Có", "NV.TK.0001", "Bác sĩ phẫu thuật trùng thời gian", "Cần xem", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "PTV chính tham gia nhiều ca trùng hoặc xen kẽ thời gian", "", ""),
    ("Có", "DL.KC.0001", "Trùng dữ liệu XML", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Thống kê thanh toán thừa các đợt KCB", "QĐ 130, 4750, 3176/QĐ-BYT", ""),
    ("Có", "VT.SQ.0005", "VTYT ngoài giá gắn DVKT không có trong hồ sơ", "Cần xem", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Thống kê thanh toán thừa VTYT ngoài giá PTTT", "TT 23/2024/TT-BYT", ""),
    ("Có", "DL.KH.0003", "Y lệnh ngoài thời gian đợt điều trị", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Phát sinh chi phí ngoài thời gian KCB (kể cả sau tử vong)", "QĐ 130, 4750, 3176/QĐ-BYT", ""),
    ("Có", "DL.THE", "Thẻ BHYT không còn hạn trong đợt KCB", "Cần xem", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "", "Luật BHYT", ""),
    ("Có", "DL.KH.0007", "NVYT KCB trong thời gian nghỉ", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Thanh toán chỉ định trong ngày NVYT chấm công nghỉ", "QĐ 130, 4750, 3176/QĐ-BYT", "Cần danhmuc/nghi_phep.xlsx"),
    ("Có", "CD.MAY", "DVKT trên máy không có trong PLHĐ", "Tự động", "DAC_THU", "Tất cả", "", "", "", "", "", "", "", "",
     "Máy không có trong phụ lục hợp đồng", "Hợp đồng KCB BHYT 2026", "Cần danhmuc/may_hop_dong.xlsx"),
    # Bổ sung 12/2026
    ('Có', 'VT.SQ.0006', "VTYT có ghi chú 'Không thanh toán riêng' trong TT 04", 'Tự động', 'TRU_CO_DINH', 'Tất cả', 'N01.*;N02.01.*;N02.02.*;N03.04.*;N03.06.*;N03.07.*;N05.01.*;N05.02.*;N09.*', '', '', '', '', '', 'Toàn bộ', '', "VTYT có ghi chú 'Không thanh toán riêng' tại Phụ lục 01 TT 04/2017", 'TT 04/2017/TT-BYT; TT 22/2023/TT-BYT; TT 39/2018/TT-BYT', 'Theo nhóm VTYT TT 04: N01 bông/dung dịch, N02.01 băng, N02.02 băng dính, N03.04 kim châm cứu, N03.06 găng, N03.07 túi/lọ, N05.01-02 kim/chỉ khâu, N09'),
    ('Có', 'VT.SQ.0006_1', 'VTYT đã bao gồm trong giá DVKT', 'Cần xem', 'DAC_THU', 'Tất cả', '', '', '', '', '', '', '', '', 'VTYT đã kết cấu trong giá DVKT, không thanh toán riêng', 'TT 39/2018/TT-BYT; Phụ lục III TT 22/2023/TT-BYT', 'Cần danhmuc/gia_tt22.json (chạy: python chay.py --nap-tt22 <Phu luc TT22.xlsx>)'),
    ('Có', 'VT.SQ.0002', 'Vật tư y tế của BN ngoại trú', 'Cần xem', 'PHAI_DI_KEM', 'Ngoại trú', 'nhom:10&ten:bơm tiêm|kim tiêm|dây truyền|kim luồn|dây thở|bơm cho ăn|túi nước tiểu', 'duong:2.*;bang:xml2&ten:oxy;!nhom:10&ten:Truyền|tiêm', 'Cùng ngày', '', '', '', 'Toàn bộ', '', 'VTYT tiêm truyền, oxy ở BN ngoại trú không dùng thuốc tiêm/truyền, oxy trong ngày', 'TT 39/2018/TT-BYT', 'VTYT dùng cho thủ thuật (đặt sonde, ống thông...) đã nằm trong giá thủ thuật'),
    ('Có', 'TH.CC.0002', 'Thuốc tê, mê không có PTTT trong ngày', 'Cần xem', 'PHAI_DI_KEM', 'Tất cả', 'bang:xml2&ten:fresofol|propofol|midazolam|zodamid|fentanyl|rocuronium|esmeron|ketamin|thiopental|sufentanil|atracurium|vecuronium|sevofluran|isofluran', 'nhom:8;nhom:18', 'Cùng ngày', '', '', '', 'Toàn bộ', '', 'Thuốc mê, an thần, giãn cơ không có PTTT/thở máy cùng ngày y lệnh', 'TT 37/2024/TT-BYT; khoản 11 Điều 4d TT 39/2024', 'Mô phỏng file BHXH Q3/2026: chỉ trừ dòng thuốc không có PTTT cùng ngày'),
    ('Có', 'TG.AG.0002', 'Giường ngoại khoa áp sai giá so với ngày phẫu thuật', 'Cần xem', 'DAC_THU', 'Nội trú', '', '', '', '', '', '', '', '', 'Giường ngoại khoa trước ngày PT hoặc từ ngày thứ 11 sau PT', 'Khoản 3 Điều 4c TT 39/2024/TT-BYT', 'Số ngày tối đa ở cau_hinh.json (giuong_ngoai_toi_da_sau_pt). BHXH Q3 trừ toàn bộ dòng giường'),
    ('Có', 'TG.KH.0001', 'Giường Hồi sức tích cực', 'Cần xem', 'DAC_THU', 'Nội trú', '', '', '', '', '', '', '', '', 'Giường HSTC không đủ điều kiện ICU: áp giá giường Hồi sức cấp cứu', 'QĐ 01/2008/QĐ-BYT; khoản 5 Điều 4c TT 39/2024/TT-BYT', 'Điều kiện dùng: không có thông khí nhân tạo xâm nhập trong ngày. Giá HSCC ở cau_hinh.json'),
    ('Có', 'TG.SC.0001', 'Giường Nội khoa loại 1 tại khoa Gây mê hồi sức', 'Cần xem', 'TRU_CO_DINH', 'Nội trú', 'nhom:15&ten:Nội khoa&truong:MA_KHOA=K26', '', '', '', '', '', 'Không tính tiền', '', 'Giường nội khoa loại 1 sai chỉ định', 'TT 39/2024/TT-BYT; TT 22/2023/TT-BYT', 'BHXH Q3 liệt kê 541 ngày giường NK1 ở K26, chưa ghi mức trừ'),
    ('Có', 'DV.TK.0003', 'Thở máy, Oxy vượt quá số ngày điều trị', 'Tự động', 'DAC_THU', 'Tất cả', '', '', '', '', '', '', '', '', 'Tổng giờ thở máy + oxy vượt thời gian điều trị', 'Quyết định phê duyệt giá', ''),
    ('Có', 'DV.SQ.0003', 'Hút đờm trong quy trình DVKT khác', 'Tự động', 'CUNG_NGAY', 'Tất cả', 'ten:^Hút đờm', 'ten:nội khí quản|mở khí quản|nội soi phế quản', 'Cùng ngày', '', '', '', 'Toàn bộ', '', 'DVKT nằm trong quy trình của DVKT khác', 'Điểm a khoản 4 Điều 4 TT 35/2016; QĐ 1904/QĐ-BYT', ''),
    ('Có', 'DV.SQ.0001', 'Thay băng sai quy định', 'Cần xem', 'PHAI_DI_KEM', 'Nội trú', 'ten:^Thay băng', 'nhom:8&!ten:nội soi', 'Trong đợt', '', '', '', 'Toàn bộ', '', 'Thay băng không thuộc trường hợp được thanh toán', 'Khoản 3, 4 Điều 4d TT 39/2024/TT-BYT', 'Chỉ bắt đợt không có phẫu thuật mở; trường hợp có PT mở vẫn cần xem bệnh án (nhiễm trùng, ≥2 đường mổ...)'),
    ('Có', 'DV.TK.0016_3', 'Thụt tháo bằng thuốc', 'Cần xem', 'CUNG_NGAY', 'Tất cả', 'ten:^Thụt tháo', 'duong:4.06;bang:xml2&ten:fleet|microlax|enema', 'Cùng ngày', '', '', '', 'Toàn bộ', '', 'Không đúng quy trình, thụt bằng thuốc', 'QĐ 3805/QĐ-BYT (quy trình thụt tháo)', ''),
    ('Có', 'XN.TK.0007', 'Định nhóm máu ABO tại khoa XN', 'Tự động', 'VUOT_SO_LUONG', 'Tất cả', '22.0279.*;ten:Định nhóm máu hệ ABO \\(kỹ thuật ống nghiệm', 'nhom:7;nhom:17', 'Cùng ngày', 1, '', '', 'Chênh lệch giá', 23100, 'Từ đơn vị máu thứ 2 chỉ thanh toán giá định nhóm ABO bằng giấy', 'Điểm a khoản 12 Điều 4d TT 39/2024/TT-BYT', 'Giá thay thế = Định nhóm máu hệ ABO bằng giấy'),
    ('Có', 'DV.TK.0001', 'Bệnh nhân thừa DVKT ngoại trú', 'Cần xem', 'VUOT_SO_LUONG', 'Ngoại trú', 'nhom:2&!25.*&!ten:X-quang|cắt lớp|cộng hưởng|tuyến vú;nhom:8&!25.*;nhom:18&!25.*', '', 'Cùng ngày', 1, '', '', 'Toàn bộ', '', 'Thống kê thanh toán thừa số lượng', 'QĐ 130, 4750, 3176/QĐ-BYT', 'Tách từ XN.TK.0001 (XN.TK.0001 nay chỉ còn xét nghiệm)'),
    ('Có', 'KT63', 'Thuốc đạm 3 ngăn sai chỉ định', 'Cần xem', 'THEO_BENH', 'Tất cả', 'bang:xml2&ten:olimel|kabiven|nutriflex|combilipid|omegaflex', '', '', '', '', 'C;D0;K;E40;E41;E42;E43;E44;E46;R63;R64;J96;R57;A41', 'Toàn bộ', '', 'Không đúng chỉ định', 'STT 990 Phụ lục I TT 20/2022/TT-BYT', 'Chỉ thanh toán khi không nuôi dưỡng được đường tiêu hóa: hồi sức, cấp cứu, ung thư, bệnh tiêu hóa, SDD nặng'),
    ('Có', 'HD.DQ.0001', 'KCB ngày nghỉ, lễ, ngoài giờ hành chính', 'Nhắc', 'DAC_THU', 'Ngoại trú', '', '', '', '', '', '', '', '', 'Vào viện ngoài khung giờ KCB đã đăng ký', 'Hợp đồng KCB BHYT 2026', 'Khung giờ ở cau_hinh.json (gio_hanh_chinh)'),
    # Chờ thông tư – điền MA_A, MA_BENH rồi đổi BAT = Có
    ("Không", "XN.SC.0011", "Marker ung thư sai chỉ định", "Cần xem", "THEO_BENH", "Tất cả", "", "", "", "", "", "", "Toàn bộ", "",
     "Xét nghiệm không đúng điều kiện TT 39/2024", "TT 39/2024/TT-BYT", "CHỜ THÔNG TƯ: điền mã từng marker + mã bệnh được phép"),
    ("Không", "CD.KC.0003", "PET/CT sai quy định", "Cần xem", "THEO_BENH", "Tất cả", "", "", "", "", "", "", "Toàn bộ", "",
     "Chụp PET/CT không đúng quy định TT 39/2024", "TT 39/2024/TT-BYT", "CHỜ THÔNG TƯ"),
]


def tao_file(duong_dan):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ChuyenDe"
    ws.append(COT)
    ws.append([GIAI_THICH[c] for c in COT])
    for r in MAC_DINH:
        bat, ma, ten, nhom, kieu, dt, a, b, pv, ng, dvng, benh, ct, gia, lydo, cc, gc = r
        ws.append([bat, ma, ten, nhom, kieu, dt, a, b, pv, ng, dvng, benh, ct, gia, lydo, cc, "", gc, ""]
                  + list(giaithich.lay(ma)))
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    for c in ws[2]:
        c.font = Font(italic=True, color="666666", size=9)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    rong = dict(BAT=6, MA_CD=13, TEN_CD=40, NHOM=10, KIEU=16, DOI_TUONG=11, MA_A=42, MA_B=42, PHAM_VI=16,
                NGUONG=8, DON_VI_NGUONG=8, MA_BENH=20, CACH_TRU=15, GIA_THAY_THE=12, LY_DO=40, CAN_CU=40,
                TEN_FILE=20, GHI_CHU=40, DANH_DAU=14)
    for i, c in enumerate(COT, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = rong[c]
    ws.freeze_panes = "C3"
    for cot, ds in (("A", "Có,Không"), ("D", "Tự động,Cần xem,Nhắc"),
                    ("E", ",".join(list(kieuluat.KIEU) + ["DAC_THU"])), ("F", "Tất cả,Nội trú,Ngoại trú"),
                    ("I", "Cùng y lệnh,Cùng ngày,±1 ngày,Trong đợt,Cùng ngày (gộp mã)"),
                    ("M", "Toàn bộ,Chênh lệch giá,Mức cố định,Không tính tiền")):
        dv = DataValidation(type="list", formula1=f'"{ds}"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{cot}3:{cot}500")
    hd = wb.create_sheet("HuongDan")
    for dong in HUONG_DAN.strip("\n").split("\n"):
        hd.append([dong])
    hd.column_dimensions["A"].width = 150
    for c in hd["A"]:
        c.alignment = Alignment(wrap_text=True)
        if c.value and c.value.isupper():
            c.font = Font(bold=True)
    wb.save(duong_dan)


HUONG_DAN = """
CÁCH THÊM / SỬA CHUYÊN ĐỀ
1. Mỗi chuyên đề là 1 dòng trong sheet ChuyenDe. Dòng 2 là chú thích, không xoá.
   Một chuyên đề cần nhiều điều kiện (VD marker: mỗi marker 1 nhóm bệnh) thì khai nhiều dòng cùng MA_CD; kết quả gộp vào 1 file.
2. Thêm chuyên đề: chép một dòng có cùng KIỂU làm mẫu, sửa MA_CD, TEN_CD, MA_A, MA_B, ngưỡng, căn cứ.
3. Tạm tắt: đổi BAT thành Không. Không xoá dòng để còn lịch sử.
4. Lưu file, mở phần mềm, vào mục 'Chuyên đề' bấm Kiểm tra: phần mềm báo dòng nào sai cú pháp.
5. Mã DAC_THU là luật có lập trình riêng (giường thừa, không in phim...). Chỉ sửa được tên, nhóm, căn cứ, đối tượng, bật/tắt.

CÁC KIỂU LUẬT
CUNG_NGAY – chi phí A bị trừ khi trong phạm vi có chi phí B. VD: Siêu âm ổ bụng (A) cùng ngày Siêu âm hệ tiết niệu (B). CACH_TRU = 'Chênh lệch giá' thì trừ (A + B − GIA_THAY_THE), dùng khi phải gộp về 1 mã đúng.
PHAI_DI_KEM – chi phí A bị trừ khi trong phạm vi KHÔNG có chi phí B. VD: thuốc cản quang (A) không có chụp có tiêm (B).
VUOT_SO_LUONG – tổng số lượng của A trong ngày (hoặc trong đợt) vượt NGUONG thì trừ phần vượt. VD: GPB ≥ 2 lần/ngày, NGUONG = 1. Có ghi MA_B thì chỉ xét ngày có chi phí B.
KHOANG_CACH – A làm lại cách lần trước (cùng người bệnh, kể cả đợt trước trong dữ liệu đã nhập) dưới NGUONG ngày/giờ.
THEO_BENH – A chỉ được thanh toán khi hồ sơ có mã bệnh (chính hoặc kèm theo) thuộc cột MA_BENH. Dùng cho marker, PET/CT, thuốc theo TT 20...
TRU_CO_DINH – mọi dòng A (đúng đối tượng) đều bị trừ: toàn bộ, hoặc GIA_THAY_THE × số lượng nếu CACH_TRU = 'Mức cố định'.
DAC_THU – luật lập trình riêng, phải nhờ người viết phần mềm.

CÚ PHÁP Ô MA_A, MA_B
18.0119.0028 – đúng 1 mã. 25.* – mọi mã bắt đầu bằng 25.
ten:hồng cầu lưới – tên chi phí có chứa cụm chữ; ten:huyết đồ|tủy đồ – chứa 1 trong các cụm.
nhom:10 – theo nhóm chi phí (1 XN, 2 CĐHA, 4 thuốc, 7 máu, 8 phẫu thuật, 10 VTYT, 15 giường, 18 thủ thuật).
duong:2.* – thuốc theo đường dùng (2.* = tiêm, truyền). bang:xml2 – chỉ thuốc.
truong:PP_VO_CAM=4| – trường bất kỳ trong XML có giá trị nằm trong danh sách.
Dấu ; = HOẶC. Dấu & = VÀ. Dấu ! đứng trước = KHÔNG. VD: 25.*&!ten:hóa mô miễn dịch = mã 25.* nhưng không phải nhuộm HMMD.

MỖI QUÝ KHI NHẬN FILE BHXH MỚI
Vào mục 'Học mẫu BHXH', chọn thư mục file BHXH gửi. Phần mềm học tên file, thứ tự cột, tên khoa, mức trừ phim để file xuất ra giống file BHXH.
Chuyên đề mới mà BHXH đặt ra: thêm 1 dòng ở sheet này với đúng MA_CD của BHXH.
"""


def doc(duong_dan):
    """Trả về (danh sách chuyên đề, danh sách lỗi)."""
    if not os.path.exists(duong_dan):
        tao_file(duong_dan)
    wb = openpyxl.load_workbook(duong_dan, data_only=True)
    ws = wb["ChuyenDe"] if "ChuyenDe" in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    tieu_de = [str(c or "").strip().upper() for c in rows[0]]
    ds, loi = [], []
    for so_dong, r in enumerate(rows[2:], 3):
        cd = {tieu_de[i]: (r[i] if i < len(r) else None) for i in range(len(tieu_de)) if tieu_de[i]}
        if not cd.get("MA_CD"):
            continue
        cd = {k: (v.strip() if isinstance(v, str) else v) for k, v in cd.items()}
        cd["_DONG"] = so_dong
        bat = str(cd.get("BAT") or "Có").lower().startswith(("c", "y", "1"))
        cd["_BAT"] = bat
        kieu = str(cd.get("KIEU") or "").upper()
        cd["KIEU"] = kieu
        van_de = []
        if kieu == "DAC_THU":
            if cd["MA_CD"] not in {L["ma"] for L in luat.LUAT}:
                van_de.append(f"không có luật lập trình sẵn cho mã {cd['MA_CD']}")
        elif kieu in kieuluat.KIEU:
            if not cd.get("MA_A"):
                van_de.append("thiếu MA_A")
            if kieu in ("CUNG_NGAY", "PHAI_DI_KEM") and not cd.get("MA_B"):
                van_de.append("thiếu MA_B")
            if kieu == "THEO_BENH" and not cd.get("MA_BENH"):
                van_de.append("thiếu MA_BENH")
            if kieu in ("VUOT_SO_LUONG", "KHOANG_CACH") and cd.get("NGUONG") in (None, ""):
                van_de.append("thiếu NGUONG")
            for k in ("MA_A", "MA_B"):
                try:
                    kieuluat.bien_dich(cd.get(k))
                except Exception as e:
                    van_de.append(f"{k} sai cú pháp: {e}")
        else:
            van_de.append(f"KIEU '{cd.get('KIEU')}' không hợp lệ")
        if van_de and bat:
            loi.append(f"Dòng {so_dong} ({cd['MA_CD']}): " + "; ".join(van_de))
        cd["_LOI"] = "; ".join(van_de)
        ds.append(cd)
    return ds, loi


def chay(ctx, ds_cd):
    """Chạy các chuyên đề đang bật. Trả về {MA_CD: (meta, danh sách cảnh báo, lỗi)}."""
    dac_thu = {L["ma"]: L for L in luat.LUAT}
    kq = {}
    for cd in ds_cd:
        if not cd["_BAT"]:
            continue
        L = dac_thu.get(cd["MA_CD"], {})
        meta = dict(ma=cd["MA_CD"], ten=cd.get("TEN_CD") or L.get("ten", ""), nhom=cd.get("NHOM") or L.get("nhom", "Cần xem"),
                    can_cu=cd.get("CAN_CU") or L.get("can_cu", ""), ly_do=cd.get("LY_DO") or "", ten_file=cd.get("TEN_FILE"),
                    giai_thich=giaithich.lay(cd["MA_CD"], cd))
        if cd["_LOI"]:
            _gop(kq, cd["MA_CD"], meta, [], cd["_LOI"])
            continue
        try:
            if cd["KIEU"] == "DAC_THU":
                fn = L["fn"]
                ds = fn(ctx, cd) if len(inspect.signature(fn).parameters) > 1 else fn(ctx)
            else:
                ds = kieuluat.KIEU[cd["KIEU"]](ctx, cd)
            _gop(kq, cd["MA_CD"], meta, ds, None)
        except Exception as e:
            _gop(kq, cd["MA_CD"], meta, [], f"dòng {cd['_DONG']}: {e!r}")
    return kq


def _gop(kq, ma_cd, meta, ds, loi):
    """Nhiều dòng cùng MA_CD -> gộp kết quả vào 1 chuyên đề (giữ tên của dòng đầu)."""
    if ma_cd in kq:
        m0, ds0, l0 = kq[ma_cd]
        m0 = dict(m0, ten=m0["ten"].split(" – ")[0])
        if m0["nhom"] != meta["nhom"]:  # các dòng khác nhóm -> xếp "Cần xem" cho an toàn
            m0["nhom"] = "Cần xem"  # "Marker ung thư sai chỉ định – CEA" -> tên chung
        # 1 dòng chi phí bị 2 luật cùng chuyên đề bắt -> giữ 1 lần, lấy mức trừ cao hơn (tránh cộng trùng tiền)
        gop = {}
        for x in ds0 + ds:
            k = id(x.get("dong")) if isinstance(x, dict) and x.get("dong") is not None else id(x)
            if k not in gop or (x.get("giam_tru") or 0) > (gop[k].get("giam_tru") or 0):
                gop[k] = x
        kq[ma_cd] = (m0, list(gop.values()), "; ".join(x for x in (l0, loi) if x) or None)
    else:
        kq[ma_cd] = (meta, list(ds), loi)


# ================================================================ CHUYÊN ĐỀ CHƯA CHẠY ĐƯỢC
# Sheet "ChuaChay" trong chuyen_de.xlsx: KHTH tự thêm/sửa/xoá. Cột AN_KHI_CO_FILE: dòng tự ẩn khi file danh mục đó đã có.
COT_CHUA_CHAY = ["MA_CD", "TEN_CD", "TRANG_THAI", "THIEU_THONG_TIN", "DON_VI_CUNG_CAP", "AN_KHI_CO_FILE", "GHI_CHU"]
CHUA_CHAY_MAC_DINH = [
    ("DL.TK.0006", "NVYT khám chữa bệnh trong thời gian nghỉ ốm", "Chưa chạy",
     "Danh sách NVYT nghỉ ốm: mã bác sĩ, từ ngày, đến ngày. Có thể ghi chung vào danhmuc/nghi_phep.xlsx với LY_DO = ốm",
     "Phòng Tổ chức cán bộ", "nghi_phep.xlsx", ""),
    ("DL.KH.0007", "NVYT khám chữa bệnh trong thời gian nghỉ bù, công tác, hội thảo", "Chưa chạy",
     "Lịch nghỉ, chấm công NVYT (file danhmuc/nghi_phep.xlsx: MA_BAC_SI, HO_TEN, TU_NGAY, DEN_NGAY, LY_DO)",
     "Phòng Tổ chức cán bộ", "nghi_phep.xlsx", "Luật đã lập trình sẵn, chỉ chờ file"),
    ("CD.MAY", "DVKT thực hiện trên máy không có trong phụ lục hợp đồng", "Chưa chạy",
     "Phụ lục hợp đồng KCB BHYT 2026 – danh sách máy (file danhmuc/may_hop_dong.xlsx: MA_MAY, TEN_MAY)",
     "Phòng Vật tư – TBYT", "may_hop_dong.xlsx|hoc_tu_bhxh.json", "Đã chạy theo danh sách máy BHXH liệt kê khi có hoc_tu_bhxh.json"),
    ("PT.TK.0002", "Phẫu thuật gây tê thanh toán giá gây mê", "Chạy một phần",
     "Bảng giá gây tê của từng phẫu thuật (file danhmuc/gia_gay_te.xlsx: MA_DICH_VU, TEN_DICH_VU, DON_GIA_GAY_TE). "
     "Hiện đã liệt kê đủ ca nhưng chưa tính được tiền chênh lệch", "Phòng Tài chính kế toán", "gia_gay_te.xlsx|hoc_tu_bhxh.json", ""),
    ("XN.SC.0026", "Đường máu mao mạch", "Chạy một phần",
     "Hồ sơ máy đo đường huyết mao mạch đã đăng ký với BHXH: tên máy, số máy, khoa sử dụng. "
     "BHXH trừ vì 'BV thực hiện trên máy không cung cấp đủ hồ sơ'", "Phòng Vật tư – TBYT", "",
     "Đang nhắc dòng trống mã máy; chờ danh sách máy đã đăng ký để cảnh báo máy ngoài danh sách"),
    ("CD.SQ.0002", "Vượt công suất máy MRI, XQ, siêu âm", "Chưa chạy",
     "Danh sách máy và nhân lực vận hành theo ca của MRI, XQ, siêu âm để tính công suất tối đa/ngày "
     "(khoản 6 Điều 4b TT 39/2024/TT-BYT)", "Phòng Vật tư – TBYT, khoa CĐHA", "", ""),
    ("PT.AG.0006", "DVKT không có giá (ung thư vú + tạo hình)", "Chưa chạy",
     "Quyết định giá DVKT của BV; file raw BHXH Q3/2026 của chuyên đề này (PL53) để biết dịch vụ nào bị coi là không có giá",
     "Phòng Tài chính kế toán, KHTH", "", ""),
    ("TH.TK.0002", "Bệnh nhân không lĩnh thuốc theo đơn", "Chưa chạy",
     "Danh sách bệnh nhân không lĩnh thuốc: mã BN/mã LK, ngày, thuốc", "Khoa Dược", "", ""),
    ("TH.CC.0006_1", "Natri clorid 0,9% đã có trong cơ cấu giá DVKT", "Chưa chạy",
     "File raw BHXH quý II/2026 của chuyên đề này (PL44) để biết NaCl đi kèm DVKT nào; quyết định giá DVKT",
     "KHTH (file BHXH), Phòng Tài chính kế toán", "", ""),
    ("TH.KC.0003", "Thuốc Zoledronic – tần suất sử dụng", "Cần xác nhận",
     "Tờ hướng dẫn sử dụng Zoledronic acid đang dùng tại BV để chốt khoảng cách tối thiểu (đang tạm dùng 21 ngày)",
     "Khoa Dược", "", "Vẫn chạy, kết quả dùng tham khảo"),
    ("TH62", "Thuốc Aminoleban – chỉ định", "Cần xác nhận",
     "Tờ hướng dẫn sử dụng Aminoleban để chốt mã bệnh được thanh toán", "Khoa Dược", "", "Vẫn chạy, kết quả dùng tham khảo"),
    ("KT221", "Giường thống kê thừa", "Cần xác nhận",
     "Xác nhận quy tắc cộng 1 ngày giường (điểm a, b khoản 1 Điều 4c TT 35/2016, sửa bởi TT 39/2024)", "Phòng KHTH", "",
     "Vẫn chạy, kết quả dùng tham khảo"),
    ("DV.AG.0005_5", "Hoá trị liên tục tính 2 ngày liền nhau", "Cần xác nhận",
     "Cách BHXH tính hoá trị liên tục (đang mô phỏng theo file raw Q3/2026)", "Phòng KHTH", "",
     "Vẫn chạy, kết quả dùng tham khảo"),
]


def tao_sheet_chua_chay(duong_dan):
    """Thêm sheet ChuaChay vào chuyen_de.xlsx nếu chưa có. Trả về True nếu đã ghi."""
    wb = openpyxl.load_workbook(duong_dan)
    if "ChuaChay" in wb.sheetnames:
        return False
    ws = wb.create_sheet("ChuaChay", 1)
    ws.append(COT_CHUA_CHAY)
    ws.append(["Mã chuyên đề", "Tên", "Chưa chạy / Chạy một phần / Cần xác nhận", "Cần bổ sung thông tin gì",
               "Đơn vị có thể cung cấp", "Tự ẩn dòng khi đã có file này trong danhmuc", "Ghi chú"])
    for r in CHUA_CHAY_MAC_DINH:
        ws.append(list(r))
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    for c in ws[2]:
        c.font = Font(italic=True, color="666666")
    for col, w in zip("ABCDEFG", (14, 40, 16, 70, 26, 20, 30)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="list", formula1='"Chưa chạy,Chạy một phần,Cần xác nhận"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C3:C500")
    ws.freeze_panes = "A3"
    wb.save(duong_dan)
    return True


def doc_chua_chay(duong_dan, thu_muc_dm):
    """Danh sách chuyên đề chưa chạy/chạy một phần/cần xác nhận; bỏ dòng có AN_KHI_CO_FILE đã tồn tại."""
    rows = None
    try:
        wb = openpyxl.load_workbook(duong_dan, data_only=True, read_only=True)
        if "ChuaChay" in wb.sheetnames:
            rows = [r for r in wb["ChuaChay"].iter_rows(min_row=3, values_only=True)]
    except Exception:
        pass
    if rows is None:
        rows = CHUA_CHAY_MAC_DINH
    ra = []
    for r in rows:
        d = {k: (str(v).strip() if v is not None else "") for k, v in zip(COT_CHUA_CHAY, r)}
        if not d["MA_CD"]:
            continue
        f = d["AN_KHI_CO_FILE"]
        if f and any(os.path.exists(os.path.join(thu_muc_dm, x.strip())) for x in str(f).split("|") if x.strip()):
            continue
        ra.append(d)
    return ra

"""Giải thích từng chuyên đề bằng lời thường cho bác sĩ, điều dưỡng, KTV.

Mỗi mã: (BHXH kiểm tra gì, bị trừ phần nào, khoa cần làm gì).
Đây là nội dung mặc định. Phòng KHTH sửa ở 3 cột GIAI_THICH, PHAN_BI_TRU, VIEC_CAN_LAM trong danhmuc/chuyen_de.xlsx:
ô nào có chữ thì dùng ô đó thay cho nội dung dưới đây.
"""

NHOM = {
    "Tự động": dict(
        mau="F8CBAD",
        y_nghia="Lỗi thống kê, khai báo. BHXH dùng máy lọc thẳng trên dữ liệu điện tử và trừ ngay, không cần xem bệnh án.",
        vi_du="Tính 2 lần một dịch vụ chỉ được tính 1 lần; kê vật tư đã nằm sẵn trong giá dịch vụ; số ngày giường nhiều hơn số ngày nằm viện.",
        ai_lam="Khoa chỉ định + bộ phận nhập liệu/viện phí của khoa, phòng KHTH.",
        lam_gi="Sửa trên HIS rồi xuất lại XML TRƯỚC KHI gửi cổng giám định. Gần như không giải trình được sau khi đã gửi.",
    ),
    "Cần xem": dict(
        mau="FFE699",
        y_nghia="Phụ thuộc chỉ định chuyên môn. BHXH lọc ra các ca 'có vẻ' không đúng chỉ định (thường dựa vào mã bệnh), "
                "giám định viên sẽ xem bệnh án. Có lý do chuyên môn ghi trong bệnh án thì giải trình được.",
        vi_du="Xét nghiệm marker không đúng loại ung thư; xét nghiệm đông máu ở BN không mổ; thuốc dùng ngoài chỉ định của TT 20.",
        ai_lam="Bác sĩ điều trị / bác sĩ chỉ định đọc lại bệnh án.",
        lam_gi="Đối chiếu bệnh án. Đúng chỉ định nhưng thiếu mã bệnh → bổ sung mã bệnh kèm trên HIS. Có lý do chuyên môn → "
               "ghi nội dung giải trình, chuẩn bị bản sao trang bệnh án/phiếu PT/biên bản hội chẩn. Không có lý do → đồng ý trừ.",
    ),
    "Nhắc": dict(
        mau="BDD7EE",
        y_nghia="Lỗi quy trình, giấy tờ mà XML không thể hiện được. Phần mềm chỉ nhắc để kiểm tra, KHÔNG cộng vào tổng tiền.",
        vi_du="Khám ngoài giờ hành chính cần có trong hợp đồng; Rituximab cần có kết quả CD20 dương tính trong bệnh án.",
        ai_lam="Khoa kiểm tra hồ sơ giấy.",
        lam_gi="Kiểm tra giấy tờ có đủ không (kết quả xét nghiệm, chữ ký, phiếu...). Thiếu thì bổ sung.",
    ),
}

_BENH = "Bổ sung mã bệnh kèm nếu BN thực sự có bệnh đó nhưng chưa nhập mã; nếu chỉ định vì lý do khác thì ghi rõ lý do trong bệnh án để giải trình."

CD = {
    "CD.TK.0005": ("BN nội trú chụp X-quang, CT, MRI nhưng không in phim (trả kết quả trên máy). Giá dịch vụ BYT ban hành đã gồm tiền phim, "
                   "nên BHXH trừ phần tiền phim.",
                   "Chỉ phần tiền phim trong giá mỗi lần chụp (mức BHXH đã trừ quý trước), KHÔNG trừ cả dịch vụ.",
                   "Khoa không cần giải trình từng ca. Ca nào có in phim thật: ghi số phim vào bệnh án và có chữ ký BN/người nhà nhận phim."),
    "KT221": ('Số ngày giường tính tiền nhiều hơn số ngày được tính theo TT 39/2024 (Điều 4c khoản 1): ra viện bình thường = ngày ra − ngày vào (VD vào 26/11, ra 30/11 = 4 ngày); tử vong, nặng xin về, chuyển viện = ngày ra − ngày vào + 1; vào ra trong ngày trên 4 giờ = 1 ngày.',
              'Số ngày giường thừa × đơn giá giường (trừ vào ngày giường cuối).',
              'Kiểm tra ngày vào, ngày ra, ngày chuyển khoa (chuyển 2 khoa trong ngày mỗi khoa 1/2 ngày). Ra viện bình thường không tính giường ngày ra; sửa số ngày giường trên HIS.'),
    "XN.TK.0002": ("BN nội trú, xét nghiệm giải phẫu bệnh / tế bào học (trừ hoá mô miễn dịch, kể cả sinh thiết tức thì) tính từ 2 lần trở lên trong cùng một ngày.",
                   "Phần số lượng vượt quá 1 lần/ngày.",
                   "Nếu thực sự có nhiều bệnh phẩm, nhiều vị trí khác nhau: ghi rõ số mẫu, vị trí trên phiếu GPB để giải trình. Nhập trùng thì sửa số lượng."),
    "KT01_19": ("(1) Ngày chỉ soi đại trực tràng mà tính 2 dòng: nội soi (352.100 đ) + 'Gây mê khác' (868.900 đ). BHXH chỉ trả bằng giá 'nội soi đại trực tràng có gây mê' 677.500 đ. Cùng ngày có soi thực quản – dạ dày thì dùng Gây mê khác là đúng, không cảnh báo. (2) Nội soi đại trực tràng cùng ngày thực hiện với Nội soi can thiệp cắt polyp: soi chẩn đoán nằm trong quy trình can thiệp. Lỗi cách tính tiền, không xét chẩn đoán.",
                '(1) Phần chênh của cả cặp: (nội soi + gây mê khác) − 677.500 đ, thường 543.500 đ. (2) Toàn bộ dòng nội soi đại trực tràng; dòng can thiệp giữ nguyên.',
                "(1) Chỉ soi đại trực tràng có gây mê: dùng mã 'Nội soi đại trực tràng có dùng thuốc gây mê'. (2) Đã làm nội soi can thiệp thì không tính thêm dòng nội soi đại trực tràng; polyp ở dạ dày thì giải trình bằng phiếu nội soi."),
    "DV.AG.0005_5": ("Truyền hoá chất liên tục (một lần truyền kéo dài qua đêm) nhưng tính thành 2 lần ở 2 ngày liền nhau.",
                     "Lần tính thứ 2.",
                     "Xem phiếu theo dõi truyền: giờ bắt đầu, giờ kết thúc. Là 2 lần truyền riêng biệt thì giải trình kèm phiếu; là 1 lần kéo dài thì sửa còn 1."),
    "CD.TK.0002": ("Chụp X-quang ngực thẳng và nghiêng tính thành 2 dịch vụ riêng trong cùng ngày, trong khi đã có mã 'chụp 2 tư thế' với giá riêng.",
                   "Toàn bộ dòng chụp thứ hai.", "Dùng mã chụp 2 tư thế. Sửa trên HIS."),
    "CD.TK.0004": ("Chụp X-quang khớp vai thẳng và nghiêng tính thành 2 dịch vụ riêng trong cùng ngày, trong khi đã có mã 'chụp 2 tư thế'.",
                   "Toàn bộ dòng chụp thứ hai.", "Dùng mã chụp 2 tư thế. Sửa trên HIS."),
    "KT217": ("Siêu âm ổ bụng làm cùng ngày với siêu âm hệ tiết niệu hoặc tử cung phần phụ. Siêu âm ổ bụng đã bao gồm các cơ quan này.",
              "Toàn bộ dòng siêu âm ổ bụng.",
              "Chỉ định 1 loại. Nếu có lý do làm cả hai (khác thời điểm, khác mục đích) thì ghi rõ trong bệnh án."),
    "KT226": ("Xét nghiệm hồng cầu lưới làm cùng ngày với huyết đồ/tủy đồ, trong khi quy trình huyết đồ/tủy đồ đã có đếm hồng cầu lưới.",
              "Toàn bộ dòng hồng cầu lưới.", "Không chỉ định hồng cầu lưới riêng khi đã làm huyết đồ/tủy đồ cùng ngày."),
    "XN.CN.0001": ('Khí máu đã cho kết quả điện giải. BHXH quý III trừ Điện giải đồ làm cách Khí máu không quá khoảng 1 giờ (thực tế ≤ 52 phút).',
                   'Toàn bộ dòng điện giải đồ / lactat / calci ion trong vòng 60 phút quanh khí máu. Khí máu giữ nguyên.',
                   'Không chỉ định đồng thời. Nếu cần kiểm tra lại bằng máy khác vì lý do chuyên môn thì ghi rõ.'),
    "XN.TK.0008": ("BHXH đếm THEO TỪNG NGÀY Y LỆNH: số XN phản ứng hoà hợp 22ºC trong ngày nhiều hơn số túi máu (chế phẩm máu) "
                   "trong cùng ngày thì trừ phần vượt. Không tính XN hoà hợp có kháng globulin. Chỉ định hoà hợp hôm nay nhưng "
                   "mai mới truyền máu thì BHXH VẪN TRỪ ngày hôm nay.",
                   "Phần số lượng vượt, trừ loại rẻ trước (ống nghiệm trước Gelcard).",
                   "Xem cột 'Hướng giải trình'. 'Truyền máu ngày sau': giải trình là chỉ định trước ngày truyền, kèm phiếu dự trù/lĩnh "
                   "máu và phiếu truyền máu. 'Đủ túi trong đợt': kiểm tra ngày y lệnh của túi máu có nhập đúng không. 'Khó giải "
                   "trình': XN nhiều hơn số túi cả đợt, đối chiếu số túi thực truyền."),
    "PT.TK.0002": ('Phẫu thuật có PP_VO_CAM khác 1 (QĐ 130: 1 gây mê, 2 gây tê, 3 châm tê, 4 vô cảm khác). HIS của BV đang ghi 4 cho gần như mọi PTTT, kể cả cắt gan, cắt tuỵ, mổ nội soi phổi. BHXH sàng lọc máy theo trường này: quý III đưa ~6 tỷ vào danh sách, sau giải trình bằng phiếu gây mê chốt trừ ~287 triệu.',
                   'Dịch vụ không có giá gây tê (chỉ mổ được khi gây mê): ước trừ 0 đ nếu có phiếu gây mê; cột Tien_rui_ro_neu_khong_sua là mức bị đưa vào danh sách nếu gửi nguyên. Dịch vụ có giá gây tê: phần chênh giá BV − giá gây tê nếu thực tế gây tê.',
                   'Báo CNTT sửa ánh xạ PP_VO_CAM lấy từ phiếu PT/phiếu gây mê hồi sức (gây mê = 1). Hồ sơ đã gửi: chuẩn bị phiếu gây mê để giải trình. Ca gây tê thật: kiểm tra QĐ giá gây tê.'),
    "VT.SQ.0006_4": ("Bơm tiêm, kim tiêm, dây truyền, kim luồn được kê riêng trong ngày có dịch vụ 'Truyền hoá chất tĩnh mạch'. "
                     "Giá dịch vụ truyền hoá chất đã gồm các vật tư này.",
                     "Toàn bộ các dòng vật tư đó.", "Không kê riêng các vật tư này trong ngày đã tính dịch vụ truyền hoá chất."),
    "VT.SQ.0003": ("BN nội trú, ngày đó không có thuốc tiêm/truyền nào nhưng vẫn tính bơm tiêm, kim tiêm, dây truyền, kim luồn.",
                   "Toàn bộ các dòng vật tư đó.",
                   "Xem y lệnh ngày đó: có tiêm truyền mà thuốc chưa lên XML thì bổ sung; không có thì xoá vật tư."),
    "TH.CC.0005": ("Thuốc cản quang được tính tiền nhưng CẢ ĐỢT điều trị không có dịch vụ nào 'có tiêm thuốc cản quang' (chụp CT/MRI có tiêm, chụp mạch...).",
                   "Toàn bộ dòng thuốc cản quang.",
                   "Xem phiếu chụp: có tiêm thì sửa mã dịch vụ thành loại có cản quang; không tiêm thì bỏ thuốc."),
    "KT183": ("Chụp CT tính mã 'có tiêm thuốc cản quang' nhưng trong đợt không có thuốc cản quang nào.",
              "Phần chênh lệch giữa giá có tiêm và không tiêm (phần mềm chưa tính tiền).",
              "Đã tiêm thì bổ sung thuốc cản quang lên XML; không tiêm thì đổi sang mã không tiêm."),
    "KT93": ("Pro-calcitonin: BHXH quý III trừ toàn bộ các dòng giá 414.700 đ với lý do 'không có chỉ định' (kể cả ca ở hồi sức), dòng giá 56.100 đ không trừ. Dòng giá thấp làm lại dưới 24 giờ vẫn cảnh báo.",
             'Toàn bộ dòng xét nghiệm.',
             'Chỉ định khi nghi nhiễm khuẩn huyết, ghi rõ tiêu chuẩn (SOFA ≥ 2, sốt, bạch cầu...) trong bệnh án để giải trình.'),
    "TH.KC.0003": ("Thuốc Zoledronic: dùng lại khi chưa đủ khoảng cách theo hướng dẫn sử dụng (đang tạm tính 21 ngày), "
                   "hoặc dùng cho BN không có chẩn đoán di căn xương.",
                   "Toàn bộ dòng thuốc.",
                   "Kiểm tra lịch dùng. BN có di căn xương nhưng chưa nhập mã (C79.5) thì bổ sung mã bệnh kèm."),
    "XN.KH.0002": ("Định nhóm máu ABO, Rh cho BN mà trong đợt không truyền máu, không phẫu thuật.",
                   "Toàn bộ dòng xét nghiệm.",
                   "Nếu có dự kiến truyền máu hoặc dự kiến mổ (đã hội chẩn, chuẩn bị) thì ghi rõ lý do trong bệnh án để giải trình."),
    "CD.TK.0001": ("Chụp CT 64-128 dãy nhiều lần trong cùng một ngày.",
                   "Phần mềm chưa tính tiền. BHXH thường trừ lần thứ 2 hoặc áp giá chụp nhiều vùng.",
                   "Chụp nhiều vùng trong một lần thì dùng mã chụp nhiều vùng. Chụp 2 lần thật thì ghi rõ lý do."),
    "XN.TK.0001": ("BN khám / ngoại trú, cùng một xét nghiệm (hay gặp nhất: tế bào học áp nhuộm, nhuộm HE, chọc hút kim nhỏ) "
                   "tính từ 2 lần trở lên trong một ngày.", "Phần số lượng vượt quá 1 lần/ngày (BHXH trừ số lần − 1).",
                   "Hai vị trí tổn thương khác nhau (u giáp 2 thuỳ, vú + hạch nách, 2 polyp...) thì ghi rõ từng vị trí trên phiếu chỉ định "
                   "và phiếu kết quả để giải trình. Nhập trùng thì sửa số lượng."),
    "DV.TK.0008": ("BN nội trú, sinh thiết / chọc hút / tế bào học cùng loại tính từ 2 lần trở lên trong một ngày.",
                   "Phần số lượng vượt quá 1 lần/ngày.",
                   "Nhiều vị trí khác nhau thì ghi rõ từng vị trí trong phiếu thủ thuật để giải trình; nhập trùng thì sửa."),
    "KT08": ('Ngày y lệnh có phẫu thuật: PTTT giá cao nhất được 100%, thủ thuật khác cùng ngày chỉ 80%, phẫu thuật thứ 2 chỉ 50% (cách BHXH quý III tính). Đang thanh toán cao hơn.',
             'Phần tiền vượt tỷ lệ được thanh toán (20% thủ thuật, 50% phẫu thuật).',
             'Kiểm tra tỷ lệ thanh toán PTTT thứ 2 trên HIS. Nếu 2 PTTT khác kíp, khác thời điểm thì ghi rõ giờ, kíp trong phiếu để giải trình.'),
    "XN.TK.0009": ('LDL-C làm cùng ngày với Cholesterol toàn phần, HDL-C, Triglycerid: BHXH quý III trừ toàn bộ LDL, không xét giá trị Triglycerid. Phần mềm ghi kèm Triglycerid (từ XML4) để giải trình.',
                   'Toàn bộ dòng LDL.',
                   'Không chỉ định LDL khi đã có đủ 3 xét nghiệm kia. Triglycerid > 4,5 mmol/L thì dùng giá trị ghi trong file để giải trình.'),
    "NV.TK.0001": ("Một phẫu thuật viên chính có 2 ca phẫu thuật trùng hoặc chồng thời gian.",
                   "Phần mềm chưa tính tiền. BHXH có thể trừ ca sau.",
                   "Kiểm tra giờ bắt đầu, kết thúc trong phiếu phẫu thuật. Sai giờ hoặc sai người thì sửa."),
    "DL.KC.0001": ("Hai hồ sơ của cùng một BN trùng hoặc chồng thời gian điều trị.", "Chi phí bị trùng.",
                   "Gộp hoặc xoá hồ sơ trùng trên HIS."),
    "VT.SQ.0005": ("Vật tư ngoài giá phẫu thuật: (1) ghi kèm mã DVKT mà hồ sơ không có DVKT đó; (2) vật tư dùng trong PTTT (clip, buồng tiêm truyền, dẫn lưu, guide wire...) mà ngày y lệnh không có PTTT – BHXH quý III đưa vào danh sách 'kiểm tra'.",
                   '(1) Toàn bộ dòng vật tư. (2) Chưa trừ, BHXH kiểm tra.',
                   'Có làm thủ thuật thật thì kiểm tra ngày y lệnh của vật tư và của PTTT cho khớp; không làm thì bỏ vật tư.'),
    "DL.KH.0003": ("Y lệnh có ngày nằm ngoài thời gian vào viện – ra viện (kể cả sau thời điểm tử vong).", "Toàn bộ dòng chi phí.",
                   "Sửa ngày y lệnh hoặc ngày vào/ra viện trên HIS."),
    "DL.THE": ("Thẻ BHYT hết hạn trong đợt điều trị.", "Chi phí phát sinh ngoài thời hạn thẻ.",
               "Kiểm tra thẻ mới, giấy gia hạn; cập nhật thông tin thẻ trên HIS."),
    "DL.KH.0007": ("Bác sĩ có y lệnh trong ngày được chấm công nghỉ (nghỉ bù, công tác, học, hội thảo).", "Toàn bộ dòng chi phí do BS đó chỉ định.",
                   "Kiểm tra lịch nghỉ: chấm công sai thì sửa chấm công; người khác chỉ định thì sửa mã bác sĩ."),
    "XN.SC.0026": ("Xét nghiệm đường máu mao mạch tại giường không ghi mã máy (MA_MAY trống). BHXH quý III rà 909 dòng và trừ phần làm trên máy chưa cung cấp đủ hồ sơ (biên bản: 704.000 đ).",
                   "Chưa tính tiền (nhóm Nhắc). Nếu máy không có hồ sơ với BHXH: toàn bộ dòng xét nghiệm.",
                   "Khoa nhập mã máy đo đường huyết đã dùng. Phòng Vật tư – TBYT kiểm tra máy đó đã nộp hồ sơ/đăng ký với BHXH chưa."),
    "CD.MAY": ('Dịch vụ làm trên máy không có trong phụ lục hợp đồng KCB BHYT (BHXH quý III liệt kê máy siêu âm SA.1.01916.212386), hoặc dịch vụ bắt buộc ghi mã máy nhưng XML để trống (nội soi bàng quang).',
               'Toàn bộ dòng dịch vụ.',
               'Kiểm tra mã máy nhập trên HIS; máy mới thì báo KHTH bổ sung phụ lục hợp đồng; dịch vụ thiếu mã máy thì bổ sung mã máy.'),
    "XN.SC.0011": ("Mỗi marker ung thư chỉ được thanh toán cho một số loại ung thư (TT 39/2024). Ví dụ CA 15-3 chỉ cho ung thư vú, "
                   "CA 125 cho ung thư buồng trứng... Mã bệnh của BN không thuộc loại đó.",
                   "Toàn bộ dòng xét nghiệm.", _BENH),
    "CD.SC.0002": ("Chụp CT 64-128 dãy chỉ được trả giá 64-128 dãy khi BN có chẩn đoán ung thư hoặc các trường hợp TT 39/2024 quy định; "
                   "còn lại chỉ trả giá CT thường.",
                   "Phần chênh lệch giữa giá CT 64-128 dãy và giá CT thường.", _BENH),
    "CD.KC.0003": ("PET/CT chỉ thanh toán cho một số loại ung thư và số lần nhất định trong 12 tháng (STT 05 Danh mục 1 TT 39/2024): "
                   "lymphoma, phổi không tế bào nhỏ, thực quản, đại trực tràng, vòm được 2 lần trong 12 tháng đầu (chụp lại dưới 6 tháng bị trừ); "
                   "ung thư khác chỉ 1 lần/12 tháng (chụp lại dưới 1 năm bị trừ). BHXH soát cả loại ung thư.",
                   "Toàn bộ dòng PET/CT.",
                   "Kiểm tra loại ung thư, mục đích chụp (chẩn đoán giai đoạn, đánh giá đáp ứng, nghi tái phát) và lần chụp trước. Ghi rõ trong bệnh án."),
    "KT02P1": ("HbA1c chỉ thanh toán cho BN đã chẩn đoán đái tháo đường.", "Toàn bộ dòng xét nghiệm.",
               "BN có đái tháo đường nhưng chưa nhập mã (E10–E14) thì bổ sung mã bệnh kèm."),
    "XN.KC.0001": ("HbA1c làm lại khi chưa đủ 3 tháng (90 ± 3 ngày) so với lần trước.", "Toàn bộ lần làm sau.",
                   "Chỉ định cách nhau đủ 3 tháng."),
    "TT39.SCC": ("SCC chỉ thanh toán cho ung thư biểu mô tế bào vảy (phổi, cổ tử cung, vòm, thanh quản–hạ họng...).",
                 "Toàn bộ dòng xét nghiệm.", _BENH),
    "TT39.GEN": ("Xét nghiệm đột biến gen (EGFR, KRAS, BRAF, HER2) chỉ thanh toán cho loại ung thư TT 39/2024 quy định.",
                 "Toàn bộ dòng xét nghiệm.", _BENH),
    "XN.SC.0018": ("Pro-BNP chỉ thanh toán để chẩn đoán, theo dõi suy tim.", "Toàn bộ dòng xét nghiệm.", _BENH),
    "XN.SC.0017": ("PIVKA chỉ thanh toán khi chẩn đoán hình ảnh thấy khối u gan và AFP < 400 ng/ml, hoặc đánh giá điều trị ung thư gan.",
                   "Toàn bộ dòng xét nghiệm.", _BENH),
    "TH.SC.0003": ("L-Ornithin L-Aspartat chỉ thanh toán điều trị bệnh não do gan từ giai đoạn 2 trở lên.", "Toàn bộ dòng thuốc.", _BENH),
    "TH62": ("Aminoleban chỉ định cho bệnh lý não do gan (theo tờ hướng dẫn sử dụng).", "Toàn bộ dòng thuốc.", _BENH),
    "TH.SC.0029": ("Glutathion chỉ thanh toán cho BN sau xạ trị hoặc đang điều trị cisplatin/carboplatin, nhưng trong đợt không có các điều trị này.",
                   "Toàn bộ dòng thuốc.", "Kiểm tra BN có xạ trị/hoá chất platin (có thể ở đợt trước) và ghi rõ trong bệnh án."),
    "TH.SC.0053": ("Mecobalamin chỉ thanh toán điều trị thiếu máu hồng cầu khổng lồ, bệnh thần kinh ngoại biên do thiếu B12.",
                   "Toàn bộ dòng thuốc.", _BENH),
    "TH.SC.0058": ("Pemetrexed chỉ thanh toán cho ung thư phổi không tế bào nhỏ, ung thư trung biểu mô màng phổi.", "Toàn bộ dòng thuốc.", _BENH),
    "TH.SC.0052": ("Thuốc cản quang dùng đường uống khi chụp PET/CT, trong khi TT 20 chỉ cho thanh toán đường tiêm.",
                   "Toàn bộ dòng thuốc.", "Kiểm tra đường dùng thực tế và sửa trên HIS."),
    "VT.SQ.0006": ("Vật tư có ghi chú 'Không thanh toán riêng' trong TT 04/2017 (đã nằm trong giá dịch vụ) nhưng vẫn được kê riêng.",
                   "Toàn bộ dòng vật tư.", "Không kê riêng các vật tư này. Sửa trên HIS."),
    "VT.SQ.0006_1": ("Vật tư đã được tính trong giá dịch vụ kỹ thuật đi kèm (Phụ lục III TT 22/2023 không ghi 'chưa bao gồm' vật tư này) nhưng vẫn kê riêng.",
                     "Toàn bộ dòng vật tư.", "Không kê riêng. Nếu vật tư thuộc loại 'chưa bao gồm' trong giá thì báo KHTH kiểm tra lại."),
    "VT.SQ.0002": ("BN ngoại trú được tính bơm tiêm, dây truyền, dây thở... nhưng trong ngày không có thuốc tiêm/truyền hay oxy.",
                   "Toàn bộ dòng vật tư.", "Có tiêm truyền mà thuốc chưa lên XML thì bổ sung; không có thì xoá vật tư."),
    "TH.CC.0002": ("Thuốc mê, an thần, giãn cơ, thuốc tê được tính riêng trong ngày không có phẫu thuật/thủ thuật. Các thuốc này thường đã "
                   "nằm trong giá PTTT.",
                   "Toàn bộ dòng thuốc.", "Kiểm tra mục đích dùng thuốc (an thần thở máy, giảm đau...) và ghi rõ trong bệnh án để giải trình."),
    "TG.AG.0002": ("Giường ngoại khoa chỉ được tính từ ngày phẫu thuật đến tối đa 10 ngày sau mổ. Trước ngày mổ, quá 10 ngày sau mổ, "
                   "hoặc không mổ thì phải tính giường nội khoa.",
                   "Phần chênh lệch giữa giá giường ngoại khoa và giá giường nội khoa của những ngày đó.",
                   "Sửa loại giường của các ngày đó trên HIS."),
    "TG.KH.0001": ("Giường hồi sức tích cực (ICU) chỉ tính khi BN có thở máy xâm nhập hoặc tình trạng nặng tương đương. Ngày không thở máy "
                   "xâm nhập thì BHXH áp giá giường hồi sức cấp cứu.",
                   "Phần chênh lệch giữa giá ICU và giá hồi sức cấp cứu.",
                   "Kiểm tra tình trạng BN ngày đó (vận mạch, suy đa tạng...). Đủ điều kiện ICU thì ghi rõ trong bệnh án để giải trình."),
    "TG.SC.0001": ("Giường Nội khoa loại 1 tính tại khoa Gây mê hồi sức.", "Phần mềm chưa tính tiền (chờ xác nhận cách BHXH trừ).",
                   "Kiểm tra loại giường đúng với tình trạng BN."),
    "DV.TK.0003": ("Tổng số giờ thở máy + thở oxy quy ra ngày (24 giờ = 1 ngày) nhiều hơn số ngày giường của hồ sơ.",
                   "Số giờ vượt × đơn giá; BHXH trừ thở oxy trước, rồi đến thông khí nhân tạo.",
                   "Kiểm tra giờ bắt đầu, kết thúc thở máy/oxy trong phiếu theo dõi; sửa số lượng."),
    "DV.SQ.0003": ("Hút đờm tính riêng trong ngày có đặt nội khí quản, mở khí quản hoặc nội soi phế quản (quy trình các dịch vụ này đã có hút đờm).",
                   "Toàn bộ dòng hút đờm.", "Không tính hút đờm riêng trong các trường hợp này."),
    "DV.SQ.0001": ("Thay băng chỉ thanh toán cho vết mổ, vết thương... Trong đợt không có phẫu thuật nào.", "Toàn bộ dòng thay băng.",
                   "Kiểm tra lý do thay băng (vết thương, loét, chân ống dẫn lưu...) và ghi rõ trong phiếu chăm sóc để giải trình."),
    "DV.TK.0016_3": ("Thụt tháo được tính trong ngày dùng thuốc thụt (Fleet enema, Microlax...). Thụt bằng thuốc không phải là dịch vụ thụt tháo.",
                     "Toàn bộ dòng thụt tháo.", "Thụt bằng thuốc thì chỉ tính thuốc, không tính dịch vụ thụt tháo."),
    "XN.TK.0007": ("Định nhóm máu ABO bằng kỹ thuật ống nghiệm tính nhiều lần khi truyền máu. Từ đơn vị máu thứ 2 chỉ trả giá định nhóm bằng giấy/phiến đá.",
                   "Phần chênh lệch giữa giá ống nghiệm và giá thay thế.", "Từ đơn vị máu thứ 2 dùng mã định nhóm bằng giấy/phiến đá."),
    "DL.SQ.0008": ("Người đứng tên chỉ định (mã bác sĩ trên dòng thuốc, vật tư, dịch vụ) là điều dưỡng hoặc kỹ thuật viên theo danh mục NVYT "
                   "đã gửi BHXH. Điều dưỡng, KTV không được chỉ định thuốc, VTYT, DVKT.", "Toàn bộ dòng chi phí.",
                   "Thường do mở 2 tài khoản HIS, nhặt nhầm tab điều dưỡng, hoặc quên chuyển VTYT sang hao phí PTTT. Sửa lại mã bác sĩ chỉ định "
                   "đúng người trước khi gửi hồ sơ."),
    "DV.TK.0001": ("BN ngoại trú, cùng một dịch vụ (chọc hút / sinh thiết dưới siêu âm, siêu âm phần mềm, khớp, vú, X-quang, thủ thuật) tính từ 2 lần trở lên trong một ngày.",
                   "Phần số lượng vượt quá 1 lần/ngày.", "Kiểm tra chỉ định trùng; sửa số lượng. Làm nhiều vị trí khác nhau thì ghi rõ."),
    "KT63": ("Dịch truyền đạm 3 ngăn (Kabiven, Olimel, Nutriflex...) chỉ thanh toán khi BN có chỉ định nuôi dưỡng tĩnh mạch "
             "(ung thư, suy kiệt, không ăn được...).", "Toàn bộ dòng thuốc.", _BENH),
    "HD.DQ.0001": ("BN ngoại trú vào viện ngoài giờ hành chính hoặc ngày nghỉ, lễ. Chỉ thanh toán nếu hợp đồng có đăng ký khám ngoài giờ.",
                   "Không tính tiền (chỉ nhắc).", "Kiểm tra giờ tiếp đón có đúng không; nếu là cấp cứu thì ghi rõ."),
    "XN.SC.0019": ("Troponin chỉ định cho BN không có bệnh tim mạch hay suy thận.", "Toàn bộ dòng xét nghiệm.", _BENH),
    "XN.SC.0002": ("CK-MB chỉ định cho BN không có bệnh tim mạch.", "Toàn bộ dòng xét nghiệm.", _BENH),
    "XN.SC.0004": ("Xét nghiệm đông máu (PT, APTT, Fibrinogen...) ở BN không có ung thư, bệnh gan, rối loạn đông máu, không dùng thuốc chống "
                   "đông, không truyền máu.",
                   "Toàn bộ dòng xét nghiệm.",
                   "Xem cột 'Hướng giải trình': có phẫu thuật/thủ thuật xâm lấn thì giải trình là xét nghiệm đánh giá trước can thiệp, kèm "
                   "phiếu PT/biên bản hội chẩn. Dòng 'Khó giải trình' thì xem kỹ bệnh án."),
    "XN.SC.0022": ("D-Dimer chỉ định cho BN không có huyết khối, rối loạn đông máu, sốc, suy hô hấp.", "Toàn bộ dòng xét nghiệm.", _BENH),
    "XN.KC.0002": ("Mỡ máu (Cholesterol, Triglycerid, LDL, HDL) làm lại khi chưa đủ 60 ngày so với lần trước.", "Toàn bộ lần làm sau.",
                   "Chỉ định cách nhau đủ 60 ngày. Đang chỉnh liều thuốc hạ mỡ máu thì ghi rõ trong bệnh án."),
    "PT.SC.0002": ("Nội soi tai mũi họng cho BN không có bệnh tai mũi họng hay ung thư vùng đầu cổ.", "Toàn bộ dòng nội soi.", _BENH),
    "TH.SC.0051": ("Rituximab chỉ thanh toán cho u lympho tế bào B có CD20 dương tính.", "Không tính tiền (chỉ nhắc).",
                   "Kiểm tra bệnh án có kết quả hoá mô miễn dịch CD20 dương tính."),
}


def lay(ma_cd, cd=None):
    """(kiểm tra gì, bị trừ phần nào, cần làm gì) – ưu tiên nội dung trong chuyen_de.xlsx."""
    mac_dinh = CD.get(ma_cd) or CD.get(str(ma_cd).rsplit("_", 1)[0]) or ("", "", "")
    cd = cd or {}
    return tuple((str(cd.get(k) or "").strip() or md) for k, md in zip(("GIAI_THICH", "PHAN_BI_TRU", "VIEC_CAN_LAM"), mac_dinh))

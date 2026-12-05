"""Đóng gói / mở gói dữ liệu nội bộ để chuyển sang máy khác (qua USB, ổ mạng nội bộ) – thay cho GitHub.

Gói gồm các file KHÔNG đưa lên GitHub: danh mục NVYT, số liệu biên bản BHXH, danh mục nội bộ (nghỉ phép, máy, giá gây tê),
và (tuỳ chọn) lịch sử hồ sơ đã soát dulieu/canhbao.db – cần cho các luật so với lần trước (Zoledronic, HbA1c, mỡ máu, PET/CT).
"""
import os
import zipfile

FILE_NOI_BO = ["danhmuc/nhan_vien.xlsx", "danhmuc/bhxh_ky_truoc.json", "danhmuc/nghi_phep.xlsx",
               "danhmuc/may_hop_dong.xlsx", "danhmuc/gia_gay_te.xlsx", "danhmuc/hoc_tu_bhxh.json"]
LICH_SU = "dulieu/canhbao.db"


def dong_goi(goc, dich_zip, kem_lich_su=False):
    ds = FILE_NOI_BO + ([LICH_SU] if kem_lich_su else [])
    co = [f for f in ds if os.path.exists(os.path.join(goc, f))]
    with zipfile.ZipFile(dich_zip, "w", zipfile.ZIP_DEFLATED) as z:
        for f in co:
            z.write(os.path.join(goc, f), f)
    return co


def mo_goi(goc, nguon_zip):
    """Chỉ giải nén đúng các file trong danh sách cho phép, ghi đè bản cũ."""
    cho_phep = set(FILE_NOI_BO + [LICH_SU])
    da_mo = []
    with zipfile.ZipFile(nguon_zip) as z:
        for ten in z.namelist():
            if ten in cho_phep:
                dich = os.path.join(goc, ten)
                os.makedirs(os.path.dirname(dich), exist_ok=True)
                with z.open(ten) as a, open(dich, "wb") as b:
                    b.write(a.read())
                da_mo.append(ten)
    return da_mo

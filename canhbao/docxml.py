"""Đọc hồ sơ XML theo chuẩn QĐ 130/QĐ-BYT (sửa đổi bởi QĐ 4750, QĐ 3176) vào CSDL SQLite.

Mỗi file XML gửi cổng giám định có dạng <GIAMDINHHS> ... <FILEHOSO><LOAIHOSO>XMLn</LOAIHOSO>
<NOIDUNGFILE>base64</NOIDUNGFILE></FILEHOSO>. Nội dung base64 là từng bảng XML1, XML2, XML3...
Hàm này chấp nhận cả file .xml lẻ, thư mục, và file .zip.
"""
import base64
import os
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

BANG = ("XML1", "XML2", "XML3", "XML4", "XML5", "XML7", "XML8", "XML11", "XML13", "XML14")


def ket_noi(duong_dan_db):
    os.makedirs(os.path.dirname(duong_dan_db) or ".", exist_ok=True)
    con = sqlite3.connect(duong_dan_db)
    con.row_factory = sqlite3.Row
    con.execute("CREATE TABLE IF NOT EXISTS LO_NHAP (ID INTEGER PRIMARY KEY, THOI_GIAN TEXT, NGUON TEXT, SO_HO_SO INTEGER)")
    return con


def _cot_hien_co(con, bang):
    return [r[1] for r in con.execute(f'PRAGMA table_info("{bang}")')]


def _dam_bao_bang(con, bang, cot):
    co = _cot_hien_co(con, bang)
    if not co:
        con.execute(f'CREATE TABLE "{bang}" ("_LO" INTEGER, ' + ", ".join(f'"{c}" TEXT' for c in cot) + ")")
        con.execute(f'CREATE INDEX IF NOT EXISTS "ix_{bang}_lk" ON "{bang}"(MA_LK)')
        return
    for c in cot:
        if c not in co:
            con.execute(f'ALTER TABLE "{bang}" ADD COLUMN "{c}" TEXT')


def _ban_ghi(root_noi_dung, loai):
    """Trả về danh sách dict bản ghi của 1 bảng XMLn."""
    if loai == "XML1":
        return [{c.tag: (c.text or "").strip() for c in root_noi_dung if len(c) == 0}]
    ds = []
    for el in root_noi_dung.iter():
        con_el = list(el)
        if con_el and all(len(c) == 0 for c in con_el) and el is not root_noi_dung:
            ds.append({c.tag: (c.text or "").strip() for c in con_el})
    if not ds and len(root_noi_dung) and all(len(c) == 0 for c in root_noi_dung):
        # bảng 1 bản ghi (XML7 giấy ra viện, XML8 tóm tắt bệnh án...) – các trường nằm ngay dưới gốc
        ds = [{c.tag: (c.text or "").strip() for c in root_noi_dung}]
    return ds


def _doc_mot_file(noi_dung_bytes):
    """Trả về dict loai -> list bản ghi cho 1 hồ sơ."""
    root = ET.fromstring(noi_dung_bytes)
    kq = {}
    for fh in root.iter("FILEHOSO"):
        loai = (fh.findtext("LOAIHOSO") or "").strip().upper()
        b64 = fh.findtext("NOIDUNGFILE") or ""
        try:
            inner = ET.fromstring(base64.b64decode(b64))
        except Exception:
            continue
        kq.setdefault(loai, []).extend(_ban_ghi(inner, loai))
    if not kq and root.tag == "TONG_HOP":  # file XML1 lẻ không bọc base64
        kq["XML1"] = _ban_ghi(root, "XML1")
    return kq


def _liet_ke_nguon(nguon):
    """Sinh (tên, bytes) cho mọi file XML trong thư mục / zip / file lẻ."""
    if os.path.isdir(nguon):
        for goc, _, ten_files in os.walk(nguon):
            for t in sorted(ten_files):
                p = os.path.join(goc, t)
                if t.lower().endswith(".xml"):
                    with open(p, "rb") as f:
                        yield t, f.read()
                elif t.lower().endswith(".zip"):
                    yield from _liet_ke_nguon(p)
    elif nguon.lower().endswith(".zip"):
        with zipfile.ZipFile(nguon) as z:
            for t in z.namelist():
                if t.lower().endswith(".xml"):
                    yield os.path.basename(t), z.read(t)
    elif nguon.lower().endswith(".xml"):
        with open(nguon, "rb") as f:
            yield os.path.basename(nguon), f.read()


def nhap(con, nguon, bao_tien_do=None):
    """Nhập dữ liệu. Hồ sơ (MA_LK) đã có sẽ được thay bằng bản mới. Trả về (lo_id, so_ho_so, loi)."""
    cur = con.execute("INSERT INTO LO_NHAP (THOI_GIAN, NGUON, SO_HO_SO) VALUES (?,?,0)",
                      (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), nguon))
    lo = cur.lastrowid
    so, loi = 0, []
    gom = {}
    files = list(_liet_ke_nguon(nguon))
    for i, (ten, b) in enumerate(files):
        try:
            hs = _doc_mot_file(b)
        except Exception as e:  # file hỏng
            loi.append(f"{ten}: {e}")
            continue
        x1 = hs.get("XML1") or []
        if not x1 or not x1[0].get("MA_LK"):
            loi.append(f"{ten}: không có XML1/MA_LK")
            continue
        lk = x1[0]["MA_LK"]
        x1[0]["_FILE"] = ten
        for bang, ds in hs.items():
            for r in ds:
                r.setdefault("MA_LK", lk)
            gom.setdefault(bang, []).extend(ds)
        gom.setdefault("_LK", []).append(lk)
        so += 1
        if bao_tien_do and i % 200 == 0:
            bao_tien_do(i, len(files))
    lks = gom.pop("_LK", [])
    # xoá bản cũ của các hồ sơ nhập lại
    for bang in [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'XML%'")]:
        for k in range(0, len(lks), 500):
            phan = lks[k:k + 500]
            con.execute(f'DELETE FROM "{bang}" WHERE MA_LK IN ({",".join("?" * len(phan))})', phan)
    for bang, ds in gom.items():
        if not ds:
            continue
        cot = []
        for r in ds:
            for c in r:
                if c not in cot:
                    cot.append(c)
        _dam_bao_bang(con, bang, cot)
        con.executemany(
            f'INSERT INTO "{bang}" ("_LO",{",".join(chr(34) + c + chr(34) for c in cot)}) VALUES (?,{",".join("?" * len(cot))})',
            [[lo] + [r.get(c) for c in cot] for r in ds])
    con.execute("UPDATE LO_NHAP SET SO_HO_SO=? WHERE ID=?", (so, lo))
    con.commit()
    return lo, so, loi

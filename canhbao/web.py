"""Giao diện web chạy trên chính máy này (chỉ mở cho 127.0.0.1, không ra mạng)."""
import html
import os
import subprocess
import sys
import threading
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import baocao, soat

CONG = 8765
_trang_thai = {"dang_chay": False, "nhat_ky": [], "ket_qua": None, "loi": None}


def _trang_chu():
    e = html.escape
    tt = _trang_thai
    if tt["dang_chay"]:
        nk = "<br>".join(e(x) for x in tt["nhat_ky"][-15:])
        return baocao.trang_html(f"<meta http-equiv=refresh content=3><h2>Đang soát…</h2><div class=tt>{nk}</div>")
    loi = f"<p class=loi><b>Lỗi:</b> {e(tt['loi'])}</p>" if tt["loi"] else ""
    cu = sorted((f for f in os.listdir(soat.THU_MUC_KQ)
                 if os.path.isfile(os.path.join(soat.THU_MUC_KQ, f, "00_TONG_HOP.html"))),
                key=lambda f: os.path.getmtime(os.path.join(soat.THU_MUC_KQ, f)), reverse=True)[:10] \
        if os.path.isdir(soat.THU_MUC_KQ) else []
    ds_cu = "".join(
        f"<li><a href='/ketqua/{urllib.parse.quote(f)}/00_TONG_HOP.html'>{e(f)}</a> "
        f"<form method=post action=/mo_ket_qua style='display:inline;padding:0;border:0;margin:0;background:none'>"
        f"<input type=hidden name=ten value='{e(f)}'><button style='padding:2px 8px;font-size:12px'>Mở thư mục</button></form></li>"
        for f in cu)
    form = f"""
<form method=post action=/chay>
  <div><b>Thư mục (hoặc file .zip) chứa XML cần soát</b></div>
  <p class=chu>Mặc định: chép file XML vào thư mục <code>XML_dau_vao</code> của phần mềm rồi bấm Soát. Có thể dán đường dẫn thư mục khác.</p>
  <input type=text name=nguon value="{e(soat.DAU_VAO_MAC_DINH)}"> <button>Soát</button>
</form>{loi}"""
    kq = tt["ket_qua"]
    than = form + (f"<h2>Kết quả lần soát vừa rồi</h2>" + kq["than"] if kq else "")
    than += (f"<h2>Các lần soát trước</h2><p class=chu>Kết quả nằm trong <code>{e(soat.THU_MUC_KQ)}</code>. "
             f"Mỗi lần soát 1 thư mục, tên = ngày giờ soát + khoảng ngày ra viện. File chính: <b>00_TONG_HOP_CHUYEN_DE_….xlsx</b>.</p>"
             f"<form method=post action=/mo_ket_qua style='display:inline'><button>Mở thư mục kết quả</button></form>"
             f"<ul>{ds_cu or '<li>Chưa có</li>'}</ul>")
    than += _muc_chuyen_de()
    return baocao.trang_html(than)


def _muc_chuyen_de():
    e = html.escape
    try:
        ds, loi = soat.kiem_tra_chuyen_de()
    except Exception as ex:
        return f"<h2>Chuyên đề</h2><p class=loi>Không đọc được {e(soat.FILE_CD)}: {e(str(ex))}</p>"
    hang = "".join(
        f"<tr><td>{'✔' if c['_BAT'] else '–'}</td><td>{e(str(c['MA_CD']))}</td><td>{e(str(c.get('TEN_CD') or ''))}</td>"
        f"<td>{e(c['KIEU'])}</td><td>{e(str(c.get('NHOM') or ''))}</td><td class=loi>{e(c['_LOI'])}</td></tr>" for c in ds)
    bao_loi = "".join(f"<li class=loi>{e(l)}</li>" for l in loi) or "<li>Không có lỗi khai báo.</li>"
    tb = "".join(f"<div>{e(x)}</div>" for x in _trang_thai.get("hoc_mau", []))
    return f"""
<h2>Chuyên đề ({sum(c['_BAT'] for c in ds)} đang bật / {len(ds)})</h2>
<p class=chu>Thêm, sửa, tắt chuyên đề trong file <code>{e(soat.FILE_CD)}</code> (hướng dẫn ở sheet HuongDan).
Sửa xong lưu file, tải lại trang này để kiểm tra.</p>
<form method=post action=/mo_chuyen_de style="display:inline"><button>Mở file chuyên đề</button></form>
<ul>{bao_loi}</ul>
<details><summary>Danh sách chuyên đề</summary>
<table><tr><th>Bật</th><th>Mã</th><th>Tên</th><th>Kiểu</th><th>Nhóm</th><th>Lỗi</th></tr>{hang}</table></details>
<h2>Học mẫu file BHXH</h2>
<form method=post action=/hoc_mau>
  <p class=chu>Mỗi quý khi nhận file chuyên đề BHXH gửi: dán đường dẫn thư mục chứa các file đó. Phần mềm học tên file,
  thứ tự cột, tên khoa, mức trừ phim để file xuất ra giống file BHXH.</p>
  <input type=text name=thu_muc placeholder="Đường dẫn thư mục file BHXH"> <button>Học mẫu</button>{tb}
</form>"""


def _mo_file(p):
    if sys.platform == "darwin":
        subprocess.Popen(["open", p])
    elif os.name == "nt":
        os.startfile(p)  # noqa
    else:
        subprocess.Popen(["xdg-open", p])


def _chay_nen(nguon):
    tt = _trang_thai
    tt.update(dang_chay=True, nhat_ky=[], loi=None)
    try:
        tt["ket_qua"] = soat.soat(nguon, bao=tt["nhat_ky"].append)
    except Exception as ex:
        tt["loi"] = str(ex)
    finally:
        tt["dang_chay"] = False


class XuLy(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _gui(self, ma, noi_dung, kieu="text/html; charset=utf-8", them=None):
        b = noi_dung if isinstance(noi_dung, bytes) else noi_dung.encode("utf-8")
        self.send_response(ma)
        self.send_header("Content-Type", kieu)
        self.send_header("Content-Length", str(len(b)))
        for k, v in (them or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        duong = urllib.parse.unquote(urllib.parse.urlparse(self.path).path)
        if duong == "/":
            return self._gui(200, _trang_chu())
        if duong.startswith("/ketqua/"):
            goc = os.path.realpath(soat.THU_MUC_KQ)
            p = os.path.realpath(os.path.join(goc, duong[len("/ketqua/"):]))
            ten = os.path.basename(p)
            if p.startswith(goc + os.sep) and os.path.isfile(p):
                with open(p, "rb") as f:
                    b = f.read()
                if ten.endswith(".xlsx"):
                    return self._gui(200, b, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                     {"Content-Disposition": f"attachment; filename*=UTF-8''{urllib.parse.quote(ten)}"})
                return self._gui(200, b)
        self._gui(404, "Không tìm thấy")

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        du_lieu = urllib.parse.parse_qs(self.rfile.read(n).decode("utf-8"))
        if self.path == "/mo_ket_qua":
            os.makedirs(soat.THU_MUC_KQ, exist_ok=True)
            ten = (du_lieu.get("ten") or [""])[0]
            p = os.path.realpath(os.path.join(soat.THU_MUC_KQ, ten)) if ten else soat.THU_MUC_KQ
            if p.startswith(os.path.realpath(soat.THU_MUC_KQ)) and os.path.isdir(p):
                _mo_file(p)
        if self.path == "/mo_chuyen_de":
            soat.kiem_tra_chuyen_de()  # tạo file nếu chưa có
            _mo_file(soat.FILE_CD)
        if self.path == "/hoc_mau":
            tm = (du_lieu.get("thu_muc") or [""])[0].strip().strip('"').strip("'")
            nk = _trang_thai["hoc_mau"] = []
            try:
                if not os.path.isdir(tm):
                    raise FileNotFoundError(f"Không thấy thư mục: {tm}")
                soat.hoc_mau(tm, bao=nk.append)
            except Exception as ex:
                nk.append(f"Lỗi: {ex}")
        if self.path == "/chay" and not _trang_thai["dang_chay"]:
            nguon = (du_lieu.get("nguon") or [soat.DAU_VAO_MAC_DINH])[0].strip().strip('"').strip("'")
            threading.Thread(target=_chay_nen, args=(nguon,), daemon=True).start()
        self.send_response(303)
        self.send_header("Location", "/")
        self.end_headers()


def chay(mo_trinh_duyet=True):
    os.makedirs(soat.DAU_VAO_MAC_DINH, exist_ok=True)
    os.makedirs(soat.THU_MUC_KQ, exist_ok=True)
    may = None
    for cong in range(CONG, CONG + 30):  # cổng đầu tiên còn trống
        try:
            may = ThreadingHTTPServer(("127.0.0.1", cong), XuLy)
            break
        except OSError:
            continue
    if may is None:
        raise SystemExit("Không tìm được cổng trống từ 8765 đến 8794")
    url = f"http://127.0.0.1:{may.server_address[1]}/"
    print(f"Phần mềm đang chạy tại {url}  (đóng cửa sổ này để tắt)")
    if mo_trinh_duyet:
        threading.Timer(1, lambda: webbrowser.open(url)).start()
    may.serve_forever()

"""Dựng báo cáo .docx theo đúng khung mẫu (mau/mau_bao_cao.docx, lấy từ mẫu BaoCao_BTL_Java.docx):
- giữ nguyên trang bìa (logo, cỡ chữ, bảng thành viên), chỉ thay chữ (kể cả số nhóm);
- khung trang chỉ ở trang bìa (bìa là một section riêng);
- dùng đúng các style của mẫu: Heading1/2/3, NoiDung, CongThuc, MaNguon, HinhAnh,
  ChuThichHinh, ChuThichBang, OBang; chú thích hình/bảng dùng trường SEQ như mẫu;
- mục lục, danh mục hình, danh mục bảng là trường TOC (Word cập nhật số trang).

Chạy sau experiments.py, plot_extra.py, plot_extra2.py và test_edge_hpf.py.
"""
import copy
import json
import os
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
TEMPLATE = os.path.join(ROOT, "mau", "mau_bao_cao.docx")
OUT = os.path.join(ROOT, "BaoCao_XLA_BienHPF_Nhom.docx")
FIG = os.path.join(ROOT, "figures")
RES = json.load(open(os.path.join(ROOT, "results", "ket_qua.json"), encoding="utf8"))
KT = json.load(open(os.path.join(ROOT, "results", "kiem_thu.json"), encoding="utf8"))
NHOM = "Nhóm 16"
REPO_URL = "https://github.com/20234156-cell/XLA_BienHPF"

doc = Document(TEMPLATE)
body = doc.element.body

# ------------------------------------------------------------------ giữ bìa gốc
children = list(body)
cut = next((i for i, el in enumerate(children)
            if el.tag == qn("w:p") and "MỤC LỤC" in "".join(el.itertext())), len(children))
for el in children[cut:]:
    if el.tag != qn("w:sectPr"):
        body.remove(el)

COVER = {
    "HỌC PHẦN: CÔNG NGHỆ JAVA": "HỌC PHẦN: XỬ LÝ ẢNH VÀ THỊ GIÁC MÁY TÍNH",
    "ĐỀ TÀI 105:": "ĐỀ TÀI 22: PHÁT HIỆN BIÊN BẰNG BỘ LỌC THÔNG CAO",
    "EAUT BẰNG JSP": "GAUSSIAN VÀ BUTTERWORTH",
    "LỚP TÍN CHỈ:": "LỚP TÍN CHỈ: XỬ LÝ ẢNH VÀ THỊ GIÁC MÁY TÍNH-1-1-26(N01)",
    "Giảng viên hướng dẫn:": "Giảng viên hướng dẫn: Nguyễn Đức Thiện",
    "Danh sách sinh viên thực hiện:": f"Danh sách sinh viên thực hiện: {NHOM}",
}


def set_text(p, text):
    runs = [r for r in p.runs if r._r.find(qn("w:drawing")) is None]
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


cover_paras = [Paragraph(el, doc._body) for el in body if el.tag == qn("w:p")]
for p in cover_paras:
    for key, val in COVER.items():
        if p.text.startswith(key):
            set_text(p, val)

tbl = doc.tables[0]
new_row = copy.deepcopy(tbl.rows[-1]._tr)
tbl._tbl.append(new_row)
for cell, val in zip(tbl.rows[-1].cells, ["3", "20231210", "Hà Quang Thịnh", "DCCNTT.14.3"]):
    set_text(cell.paragraphs[0], val)

# bìa = section riêng có khung; phần còn lại không khung, đánh số trang tiếp tục
final_sect = body.find(qn("w:sectPr"))
cover_sect = copy.deepcopy(final_sect)
last_cover_p = [el for el in body if el.tag == qn("w:p")][-1]
ppr = last_cover_p.find(qn("w:pPr"))
if ppr is None:
    ppr = OxmlElement("w:pPr")
    last_cover_p.insert(0, ppr)
ppr.append(cover_sect)
for tag in ("w:pgBorders", "w:titlePg", "w:pgNumType"):
    el = final_sect.find(qn(tag))
    if el is not None:
        final_sect.remove(el)
b = cover_sect.find(qn("w:pgBorders"))
if b is not None and b.get(qn("w:display")):
    del b.attrib[qn("w:display")]

# ------------------------------------------------------------------ tiện ích
CH = [""]
SEQ = {"Hình": 0, "Bảng": 0}


def para(text="", style="NoiDung", align=None, bold=False, italic=False, size=None):
    p = doc.add_paragraph()
    p.style = doc.styles[style]
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if text:
        r = p.add_run(text)
        if bold:
            r.bold = True
        if italic:
            r.italic = True
        if size:
            r.font.size = Pt(size)
    return p


def h1(t):
    if t.startswith("CHƯƠNG "):
        CH[0] = t.split()[1].rstrip(":") + "."
    else:
        CH[0] = ""
    SEQ["Hình"] = SEQ["Bảng"] = 0
    p = para(t, "Heading 1")
    p.paragraph_format.page_break_before = True
    return p


def h2(t):
    return para(t, "Heading 2")


def h3(t):
    return para(t, "Heading 3")


def txt(t):
    return para(t, "NoiDung")


def formula(t):
    return para(t, "CongThuc")


def code(lines):
    for ln in lines:
        para(ln if ln else " ", "MaNguon")


def bullet(items):
    for it in items:
        txt("– " + it)


def _field(p, instr, cached):
    def add(tag, **attrs):
        r = OxmlElement("w:r")
        el = OxmlElement(tag)
        for k, v in attrs.items():
            el.set(qn(k), v)
        r.append(el)
        p._p.append(r)
        return el
    add("w:fldChar", **{"w:fldCharType": "begin"})
    it = add("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    add("w:fldChar", **{"w:fldCharType": "separate"})
    p.add_run(cached)
    add("w:fldChar", **{"w:fldCharType": "end"})


def caption(kind, text, style):
    SEQ[kind] += 1
    p = para(f"{kind} {CH[0]}", style)
    _field(p, f" SEQ {kind} \\* ARABIC \\s 1 ", str(SEQ[kind]))
    p.add_run(f". {text}")


def fig(name, cap, width=15.0):
    p = para("", "HinhAnh")
    p.add_run().add_picture(os.path.join(FIG, name), width=Cm(width))
    caption("Hình", cap, "ChuThichHinh")


def table(header, rows, cap=None, widths=None):
    if cap:
        caption("Bảng", cap, "ChuThichBang")
    t = doc.add_table(rows=1, cols=len(header))
    t.style = doc.styles["Table Grid"]
    for i, h in enumerate(header):
        pr = t.rows[0].cells[i].paragraphs[0]
        pr.style = doc.styles["OBang"]
        pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pr.add_run(h).bold = True
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            pr = cells[i].paragraphs[0]
            pr.style = doc.styles["OBang"]
            pr.add_run(str(v))
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    para("", "NoiDung").paragraph_format.space_after = Pt(0)


def toc(instr, note):
    p = para("", "NoiDung")
    _field(p, instr, note)


def so(x, d=3):
    """Số thực viết theo kiểu Việt Nam: dấu phẩy thập phân."""
    return f"{x:.{d}f}".replace(".", ",")


def row(key, method, D0, n="-"):
    return next(r for r in RES[key] if r["method"] == method and r["D0"] == D0 and r["n"] == n)


def best_p(key, method, D0, n="-"):
    return row(key, method, D0, n)["edge_percent"]


def f1v(key, method, D0, n="-"):
    return row(key, method, D0, n)["f1"]


def f1(key, method, D0, n="-"):
    return so(f1v(key, method, D0, n))


def best(key, method):
    return max((r for r in RES[key] if r["method"] == method), key=lambda r: r["f1"])


CLEAN, NOISY = "synthetic_clean", "synthetic_noisy_sigma15"
SOBEL = "Sobel (tham chiếu)"
D0S = sorted({r["D0"] for r in RES[NOISY] if r["D0"] != "-"})
N24_MAX = max(abs(f1v(NOISY, "Butterworth", d, 2) - f1v(NOISY, "Butterworth", d, 4)) for d in D0S)
BW_N, G_N = best(NOISY, "Butterworth"), best(NOISY, "Gaussian")
HPF_TIE = [m for m, n in [("Gaussian", "-"), ("Butterworth", 2)]
           if f1v(CLEAN, m, 60, n) >= f1v(CLEAN, SOBEL, "-")]

# ------------------------------------------------------------------ MỤC LỤC, DANH MỤC
p = para("MỤC LỤC", "NoiDung", bold=True, size=16)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Cm(0)
toc(' TOC \\o "1-3" \\h \\z \\u ', "Nhấn chuột phải → Update Field để cập nhật mục lục.")

h1("DANH MỤC HÌNH ẢNH")
toc(' TOC \\h \\z \\c "Hình" ', "Nhấn chuột phải → Update Field để cập nhật danh mục hình.")
h1("DANH MỤC BẢNG")
toc(' TOC \\h \\z \\c "Bảng" ', "Nhấn chuột phải → Update Field để cập nhật danh mục bảng.")

h1("DANH MỤC TỪ VIẾT TẮT")
table(["Từ viết tắt", "Tiếng Anh", "Ý nghĩa"],
      [["DFT", "Discrete Fourier Transform", "Biến đổi Fourier rời rạc"],
       ["IDFT", "Inverse DFT", "Biến đổi Fourier rời rạc ngược"],
       ["FFT", "Fast Fourier Transform", "Thuật toán biến đổi Fourier nhanh"],
       ["DC", "Direct Current", "Thành phần một chiều (giá trị trung bình của ảnh)"],
       ["HPF", "High-Pass Filter", "Bộ lọc thông cao"],
       ["LPF", "Low-Pass Filter", "Bộ lọc thông thấp"],
       ["GHPF", "Gaussian High-Pass Filter", "Bộ lọc thông cao Gaussian"],
       ["BHPF", "Butterworth High-Pass Filter", "Bộ lọc thông cao Butterworth"],
       ["GT", "Ground Truth", "Biên chuẩn dùng để đối chiếu"],
       ["P / R / F1", "Precision / Recall / F1-score", "Độ chính xác / độ phủ / điểm F1"]],
      widths=[2.6, 5.4, 7.6])

# ------------------------------------------------------------------ LỜI CẢM ƠN
h1("LỜI CẢM ƠN")
txt("Trong quá trình thực hiện bài tập lớn học phần Xử lý ảnh và thị giác máy tính, nhóm đã nhận được sự hướng dẫn "
    "tận tình của thầy Nguyễn Đức Thiện. Những bài giảng về biến đổi Fourier, lọc ảnh trong miền tần số và phát hiện "
    "biên là nền tảng trực tiếp để nhóm hoàn thành đề tài này.")
txt("Nhóm xin chân thành cảm ơn thầy và Khoa Công nghệ Thông tin, Trường Đại học Công nghệ Đông Á đã tạo điều kiện "
    "để nhóm học tập và thực hành. Do thời gian và kiến thức còn hạn chế, báo cáo không tránh khỏi thiếu sót; nhóm "
    "rất mong nhận được góp ý của thầy để hoàn thiện hơn.")
txt("Nhóm xin chân thành cảm ơn!")

# ------------------------------------------------------------------ LỜI MỞ ĐẦU
h1("LỜI MỞ ĐẦU")
h2("Giới thiệu tổng quan môn học")
txt("Xử lý ảnh và thị giác máy tính là học phần nghiên cứu cách máy tính biểu diễn, biến đổi và hiểu nội dung của "
    "ảnh số. Học phần đi từ các khái niệm nền tảng (điểm ảnh, mức xám, histogram) đến các kỹ thuật xử lý trong miền "
    "không gian và miền tần số, phát hiện biên, phân đoạn ảnh, trích chọn đặc trưng và nhận dạng đối tượng.")
txt("Mục tiêu của học phần là giúp sinh viên hiểu nguyên lý toán học đằng sau từng kỹ thuật, tự cài đặt được các "
    "thuật toán cốt lõi và biết cách đánh giá kết quả bằng thực nghiệm. Đây là nền tảng cho nhiều ứng dụng thực tế "
    "như xử lý ảnh y tế, kiểm tra chất lượng sản phẩm trong công nghiệp, nhận dạng biển số xe hay xe tự lái.")
h2("Giới thiệu tổng quan đề tài")
txt("Biên (edge) là nơi độ sáng của ảnh thay đổi đột ngột, thường trùng với đường viền của vật thể. Phát hiện biên là "
    "bước tiền xử lý quan trọng của nhiều bài toán thị giác máy tính: phân đoạn, nhận dạng hình dạng, đo đạc kích "
    "thước. Thay vì tính đạo hàm trực tiếp trên điểm ảnh như các toán tử Sobel hay Prewitt, đề tài 22 tiếp cận bài "
    "toán trong miền tần số: biên ứng với các thành phần tần số cao, nên một bộ lọc thông cao sẽ giữ lại biên và loại "
    "bỏ các vùng đồng nhất.")
txt("Đề tài tập trung vào hai bộ lọc thông cao phổ biến là Gaussian và Butterworth. Bám theo yêu cầu của đề tài, "
    "nhóm đặt ra bốn mục tiêu:")
bullet(["Cài đặt hai bộ lọc thông cao Gaussian và Butterworth bậc n trong miền Fourier: tự xây dựng hàm truyền "
        "H(u, v) và quy trình lọc bằng FFT, không dùng hàm lọc có sẵn của thư viện.",
        "Khảo sát ảnh hưởng của tần số cắt D0 (từ 5 đến 60) và bậc lọc n (1, 2, 4) đến chất lượng biên.",
        "Kết hợp ngưỡng hóa để chuyển đáp ứng lọc thành bản đồ biên nhị phân; đánh giá định lượng bằng độ chính xác "
        "P, độ phủ R và điểm F1 trên ảnh có biên chuẩn, kể cả khi ảnh có nhiễu.",
        "So sánh kết quả với toán tử Sobel, một phương pháp phát hiện biên trong miền không gian."])
txt("Báo cáo gồm ba chương. Chương 1 trình bày cơ sở lý thuyết về biến đổi Fourier, lọc trong miền tần số và hai "
    "bộ lọc thông cao. Chương 2 mô tả chương trình: bài toán, quy trình xử lý, giải pháp kỹ thuật và kiến trúc mã "
    "nguồn. Chương 3 trình bày bộ dữ liệu, các kịch bản thực nghiệm, kết quả và đánh giá.")
h2("Giới thiệu thành viên nhóm và phân công công việc")
txt("Nhóm gồm ba thành viên thuộc lớp DCCNTT.14.3:")
table(["STT", "Mã sinh viên", "Họ và tên", "Lớp hành chính"],
      [["1", "20234156", "Phạm Ngọc Nam", "DCCNTT.14.3"],
       ["2", "20231012", "Trần Đăng Quang", "DCCNTT.14.3"],
       ["3", "20231210", "Hà Quang Thịnh", "DCCNTT.14.3"]],
      "Danh sách thành viên nhóm", widths=[1.5, 3.5, 6.0, 4.5])
txt("Công việc được chia theo từng phần của chương trình và báo cáo như sau:")
table(["Thành viên", "Công việc được giao", "Hoàn thành"],
      [["Phạm Ngọc Nam",
        "Tìm hiểu lý thuyết biến đổi Fourier và lọc miền tần số; cài đặt hàm đệm ảnh, FFT, bộ lọc Gaussian; "
        "viết Chương 1", "100%"],
       ["Trần Đăng Quang",
        "Cài đặt bộ lọc Butterworth và nhị phân hóa biên; cài đặt đánh giá P, R, F1; kiểm thử hàm lõi; "
        "viết Chương 2", "100%"],
       ["Hà Quang Thịnh",
        "Xây dựng bộ dữ liệu tổng hợp và ảnh thực; chạy thực nghiệm, vẽ hình; viết Chương 3, Kết luận, "
        "tổng hợp báo cáo", "100%"]],
      "Bảng phân công công việc", widths=[3.6, 9.6, 2.4])

# ------------------------------------------------------------------ CHƯƠNG 1
h1("CHƯƠNG 1: CƠ SỞ LÝ THUYẾT")
txt("Chương này trình bày các kiến thức nền cần thiết để hiểu cách bộ lọc thông cao phát hiện biên: biên là gì, "
    "ảnh được biểu diễn trong miền tần số ra sao, quy trình lọc trong miền tần số, công thức của bộ lọc Gaussian và "
    "Butterworth, cách đánh giá chất lượng biên, và các thư viện được sử dụng.")
h2("1.1. Bài toán phát hiện biên")
h3("1.1.1. Khái niệm biên")
txt("Ảnh xám số là một hàm hai chiều f(x, y), trong đó (x, y) là tọa độ điểm ảnh và f(x, y) là mức xám, thường "
    "nằm trong khoảng 0 (đen) đến 255 (trắng). Biên là tập các điểm ảnh mà tại đó mức xám thay đổi nhanh, ví dụ ranh "
    "giới giữa vật thể sáng và nền tối. Mô hình đơn giản nhất của biên là một bước nhảy (step edge): bên trái biên "
    "có mức xám a, bên phải có mức xám b ≠ a.")
h3("1.1.2. Hai cách tiếp cận")
txt("Cách thứ nhất là tiếp cận trong miền không gian: xấp xỉ đạo hàm của ảnh bằng các mặt nạ nhỏ (Sobel, Prewitt, "
    "Laplacian) rồi lấy những điểm có độ lớn đạo hàm cao. Cách thứ hai, cũng là cách của đề tài, là tiếp cận trong "
    "miền tần số: chuyển ảnh sang phổ tần số, loại bỏ thành phần tần số thấp, rồi chuyển ngược về ảnh. Hai cách có "
    "liên hệ chặt chẽ, vì phép lấy đạo hàm trong miền không gian tương đương với việc nhân phổ với một hàm tăng theo "
    "tần số.")
h2("1.2. Ảnh trong miền tần số")
h3("1.2.1. Biến đổi Fourier rời rạc hai chiều")
txt("Với ảnh kích thước M × N, biến đổi Fourier rời rạc hai chiều (DFT) biểu diễn ảnh thành tổng của các sóng "
    "sin/cos với tần số (u, v) khác nhau:")
formula("F(u, v) = Σ(x=0..M−1) Σ(y=0..N−1) f(x, y) · e^(−j2π(ux/M + vy/N))")
txt("và biến đổi ngược (IDFT) khôi phục lại ảnh:")
formula("f(x, y) = (1/MN) · Σ(u=0..M−1) Σ(v=0..N−1) F(u, v) · e^(j2π(ux/M + vy/N))")
txt("Mỗi hệ số F(u, v) cho biết ảnh chứa bao nhiêu thành phần dao động với tần số (u, v). Hệ số F(0, 0) bằng tổng "
    "mức xám, tỷ lệ với độ sáng trung bình của ảnh, gọi là thành phần một chiều (DC). Các hệ số gần gốc là tần số "
    "thấp, mô tả các vùng biến thiên chậm như nền và vùng đồng nhất. Các hệ số xa gốc là tần số cao, mô tả các "
    "thay đổi nhanh như biên, chi tiết nhỏ và nhiễu.")
h3("1.2.2. Thuật toán FFT và phép dịch tâm phổ")
txt("Tính DFT trực tiếp theo công thức cần O(M²N²) phép tính. Thuật toán FFT (Cooley–Tukey) chia nhỏ bài toán theo "
    "kiểu chia để trị, giảm độ phức tạp xuống O(MN·log(MN)). Với ảnh 512 × 512, số phép tính giảm từ khoảng 6,9·10¹⁰ "
    "xuống khoảng 4,7·10⁶.")
txt("Kết quả FFT đặt thành phần DC ở góc trên bên trái. Để dễ quan sát và dễ thiết kế bộ lọc, phổ thường được dịch "
    "(fftshift) sao cho DC nằm ở tâm; khi đó tần số tăng dần theo khoảng cách tới tâm. Hình 1.1 minh họa một ảnh và "
    "phổ biên độ của nó sau khi dịch tâm: các vạch sáng đi qua tâm chính là năng lượng của các biên thẳng trong ảnh.")
fig("hinh_pho.png", "Ảnh tổng hợp và phổ biên độ sau khi dịch tâm", width=13.0)
h2("1.3. Lọc ảnh trong miền tần số")
h3("1.3.1. Định lý tích chập và quy trình lọc")
txt("Định lý tích chập cho biết tích chập trong miền không gian tương đương với phép nhân từng phần tử trong miền "
    "tần số. Vì vậy, thay vì trượt một mặt nạ trên ảnh, ta có thể nhân phổ của ảnh với một hàm truyền H(u, v):")
formula("G(u, v) = H(u, v) · F(u, v),          g(x, y) = IDFT[ G(u, v) ]")
txt("Quy trình lọc chuẩn gồm năm bước: (1) đệm ảnh; (2) tính FFT và dịch tâm phổ; (3) nhân phổ với H(u, v); "
    "(4) dịch ngược và tính IFFT; (5) lấy phần thực và cắt ảnh về kích thước ban đầu.")
h3("1.3.2. Đệm ảnh và hiện tượng lặp biên")
txt("DFT ngầm giả định ảnh lặp lại tuần hoàn theo cả hai chiều. Nếu không xử lý, mép trái của ảnh sẽ \"chạm\" vào "
    "mép phải, mép trên chạm mép dưới, tạo ra những biên giả ở viền ảnh (hiện tượng wrap-around). Cách khắc phục là "
    "đệm ảnh lên kích thước P × Q = 2M × 2N trước khi lọc. Nhóm chọn cách đệm lặp giá trị biên (replicate) thay vì "
    "đệm số 0, vì đệm số 0 tạo ra một bước nhảy mạnh giữa ảnh và vùng đệm, và chính bộ lọc thông cao sẽ phát hiện "
    "bước nhảy đó thành biên giả.")
h3("1.3.3. So sánh với lọc trong miền không gian")
table(["Tiêu chí", "Lọc trong miền tần số", "Lọc trong miền không gian (Sobel)"],
      [["Nguyên lý", "Nhân phổ với hàm truyền H(u, v)", "Tích chập ảnh với mặt nạ 3 × 3"],
       ["Điều chỉnh", "Trực tiếp qua tần số cắt D0 và bậc n", "Qua kích thước mặt nạ và ngưỡng"],
       ["Độ phức tạp", "O(MN·log(MN)), không phụ thuộc kích thước bộ lọc", "O(k²·MN), k là kích thước mặt nạ"],
       ["Biên đầu ra", "Thường dày, cần ngưỡng hóa", "Mảnh hơn, nhạy với nhiễu"],
       ["Xử lý viền ảnh", "Cần đệm để tránh lặp biên", "Cần đệm ở mép ảnh"]],
      "So sánh lọc trong miền tần số và miền không gian", widths=[3.0, 6.3, 6.3])
h2("1.4. Bộ lọc thông cao")
txt("Gọi D(u, v) là khoảng cách từ điểm (u, v) tới tâm phổ (P/2, Q/2) và D0 > 0 là tần số cắt:")
formula("D(u, v) = √[ (u − P/2)² + (v − Q/2)² ]")
txt("Bộ lọc thông cao giữ các thành phần có D lớn (tần số cao) và làm suy giảm các thành phần có D nhỏ. Mọi bộ lọc "
    "thông cao đều có H(0, 0) = 0, tức là loại bỏ hoàn toàn độ sáng trung bình; vì vậy ảnh đầu ra có giá trị quanh "
    "0 ở các vùng đồng nhất và có giá trị lớn (âm hoặc dương) ở biên.")
h3("1.4.1. Bộ lọc thông cao lý tưởng")
formula("H(u, v) = 0 nếu D(u, v) ≤ D0;     H(u, v) = 1 nếu D(u, v) > D0")
txt("Bộ lọc lý tưởng cắt đột ngột tại D0. Sự gián đoạn này khiến đáp ứng xung của bộ lọc trong miền không gian có "
    "dạng hàm sinc với nhiều gợn, gây hiện tượng rung (ringing): xuất hiện các đường viền giả song song quanh biên "
    "thật. Vì lý do đó, bộ lọc lý tưởng chỉ được nêu để so sánh và không được dùng trong thực nghiệm.")
h3("1.4.2. Bộ lọc thông cao Gaussian")
formula("H(u, v) = 1 − e^( −D²(u, v) / (2·D0²) )")
txt("Bộ lọc Gaussian là phần bù của bộ lọc thông thấp Gaussian. Hàm truyền thay đổi trơn theo D nên không gây "
    "ringing. Tại D = D0, H = 1 − e^(−0,5) ≈ 0,393. Đổi lại, dải chuyển tiếp từ chặn sang cho qua khá rộng, nên một "
    "phần tần số thấp vẫn lọt qua và một phần tần số cao bị suy giảm.")
h3("1.4.3. Bộ lọc thông cao Butterworth bậc n")
formula("H(u, v) = 1 / [ 1 + ( D0 / D(u, v) )^(2n) ],          H(0, 0) = 0")
txt("Bộ lọc Butterworth có thêm tham số bậc n điều khiển độ dốc của dải chuyển tiếp. Tại D = D0, H = 0,5 với mọi n. "
    "Khi n nhỏ (n = 1), hàm truyền mềm, gần giống Gaussian. Khi n lớn, hàm truyền dốc dần và tiến tới bộ lọc lý "
    "tưởng, đồng thời ringing bắt đầu xuất hiện. Bậc n = 2 thường được xem là điểm cân bằng giữa độ sắc của dải cắt "
    "và mức ringing.")
h3("1.4.4. So sánh ba bộ lọc")
txt("Hình 1.2 so sánh mặt cắt hàm truyền theo D, Hình 1.3 thể hiện hàm truyền dưới dạng ảnh hai chiều (đen = chặn, "
    "trắng = cho qua). Có thể thấy bộ lọc lý tưởng có ranh giới sắc, Gaussian có vùng chuyển tiếp mờ rộng, còn "
    "Butterworth nằm giữa hai bộ lọc trên.")
fig("hinh_ham_truyen.png", "Mặt cắt hàm truyền Gaussian và Butterworth (n = 1, 2, 4) với D0 = 20", width=12.0)
fig("hinh_H_2d.png", "Hàm truyền hai chiều của bộ lọc lý tưởng, Gaussian và Butterworth (D0 = 30)", width=15.0)
h2("1.5. Toán tử Sobel – phương pháp tham chiếu")
txt("Để có mốc so sánh, nhóm dùng toán tử Sobel, một phương pháp phát hiện biên kinh điển trong miền không gian. Sobel "
    "xấp xỉ đạo hàm theo hai phương bằng hai mặt nạ 3 × 3:")
code(["      | -1  0  +1 |            | -1  -2  -1 |",
      "Gx =  | -2  0  +2 | * f   Gy = |  0   0   0 | * f",
      "      | -1  0  +1 |            | +1  +2  +1 |"])
formula("|∇f| = √( Gx² + Gy² )")
txt("Sobel được gọi qua hàm cv2.Sobel của OpenCV và chỉ dùng làm tham chiếu; phần lọc thông cao của đề tài do nhóm "
    "tự cài đặt.")
h2("1.6. Nhị phân hóa và đánh giá chất lượng biên")
h3("1.6.1. Nhị phân hóa theo tỷ lệ phần trăm")
txt("Đầu ra g(x, y) của bộ lọc thông cao có cả giá trị âm và dương. Nhóm lấy độ lớn |g(x, y)| và giữ lại p% điểm "
    "ảnh có độ lớn cao nhất làm biên:")
formula("mask(x, y) = 1  nếu  |g(x, y)| ≥ T  và  |g(x, y)| > 0,     với T = phân vị (100 − p)% của |g|")
txt("Chọn ngưỡng theo tỷ lệ phần trăm giúp so sánh công bằng giữa các bộ lọc, vì độ lớn tuyệt đối của đáp ứng phụ "
    "thuộc vào D0, n và độ tương phản của từng ảnh.")
txt("Điều kiện |g| > 0 cần thiết khi phần lớn ảnh có đáp ứng bằng 0, ví dụ Sobel trên ảnh tổng hợp sạch, nơi chỉ "
    "khoảng 4% điểm ảnh có đáp ứng khác 0. Khi đó T = 0; nếu chỉ dùng điều kiện |g| ≥ T thì toàn bộ ảnh sẽ bị coi "
    "là biên.")
h3("1.6.2. Độ chính xác, độ phủ và điểm F1")
txt("Khi có biên chuẩn GT, một điểm biên dự đoán được coi là đúng nếu cách GT không quá TOL = 2 điểm ảnh. Dung sai "
    "này cần thiết vì biên do bộ lọc sinh ra thường dày vài điểm ảnh và có thể lệch một điểm so với GT.")
formula("P = (số điểm dự đoán cách GT ≤ TOL) / (tổng số điểm dự đoán)")
formula("R = (số điểm GT cách biên dự đoán ≤ TOL) / (tổng số điểm GT)")
formula("F1 = 2 · P · R / (P + R)")
txt("P cao nghĩa là ít biên giả; R cao nghĩa là ít bỏ sót biên thật; F1 cân bằng cả hai. Khoảng cách tới GT được "
    "tính nhanh bằng phép biến đổi khoảng cách Euclid (distance transform).")
h2("1.7. Ngôn ngữ, thư viện và công cụ")
table(["Công cụ", "Phiên bản", "Vai trò trong đề tài"],
      [["Python", "3.12", "Ngôn ngữ lập trình chính"],
       ["NumPy", "2.5", "Mảng số học, hàm FFT (numpy.fft.fft2, ifft2, fftshift)"],
       ["OpenCV (cv2)", "5.0", "Đọc ảnh, thu nhỏ ảnh, toán tử Sobel tham chiếu"],
       ["SciPy", "1.18", "Biến đổi khoảng cách (ndimage.distance_transform_edt) khi tính P, R"],
       ["Matplotlib", "3.11", "Vẽ hình kết quả, biểu đồ"],
       ["python-docx", "1.2", "Sinh báo cáo Word tự động từ số liệu thực nghiệm"],
       ["Visual Studio Code", "—", "Soạn thảo và chạy mã nguồn"]],
      "Các công cụ và thư viện sử dụng", widths=[3.6, 2.4, 9.6])
h2("1.8. Kết chương")
txt("Chương 1 đã chỉ ra cơ sở của đề tài: biên tương ứng với tần số cao, nên có thể phát hiện biên bằng cách nhân phổ "
    "ảnh với hàm truyền thông cao. Bộ lọc Gaussian chuyển tiếp mềm, không gây ringing; bộ lọc Butterworth có thêm bậc "
    "n để điều chỉnh độ dốc. Chương tiếp theo trình bày cách nhóm hiện thực các nội dung này thành chương trình.")

# ------------------------------------------------------------------ CHƯƠNG 2
h1("CHƯƠNG 2: XÂY DỰNG CHƯƠNG TRÌNH")
txt("Dựa trên cơ sở lý thuyết ở Chương 1, chương này mô tả bài toán cần giải quyết, các chức năng của chương trình, "
    "quy trình xử lý chi tiết, các giải pháp kỹ thuật được áp dụng, và kiến trúc mã nguồn cùng dữ liệu.")
h2("2.1. Phân tích bài toán")
h3("2.1.1. Các vấn đề cần giải quyết")
txt("Đầu vào của bài toán là một ảnh xám; đầu ra là bản đồ biên nhị phân cùng các chỉ số đánh giá. Để đạt được điều "
    "đó, chương trình phải giải quyết năm vấn đề:")
bullet(["Biến đổi ảnh sang miền tần số và ngược lại một cách chính xác, không sinh biên giả ở viền ảnh.",
        "Xây dựng đúng hàm truyền H(u, v) cho bộ lọc Gaussian và Butterworth với tham số D0, n bất kỳ, xử lý điểm "
        "D = 0 để tránh chia cho 0.",
        "Chuyển đáp ứng lọc (số thực, có âm, có dương) thành bản đồ biên nhị phân.",
        "Đo chất lượng biên một cách khách quan, có thể lặp lại.",
        "Thử nghiệm có hệ thống trên nhiều tham số và nhiều loại ảnh để so sánh các phương pháp."])
h3("2.1.2. Các chức năng của chương trình")
table(["STT", "Chức năng", "Mô tả"],
      [["1", "Đọc và chuẩn hóa ảnh", "Đọc ảnh dưới dạng ảnh xám, thu nhỏ về chiều rộng 512 điểm ảnh, giữ tỷ lệ"],
       ["2", "Lọc thông cao Gaussian", "Nhận ảnh và D0, trả về đáp ứng lọc g(x, y)"],
       ["3", "Lọc thông cao Butterworth", "Nhận ảnh, D0 và bậc n, trả về đáp ứng lọc g(x, y)"],
       ["4", "Nhị phân hóa biên", "Nhận đáp ứng lọc và tỷ lệ p%, trả về ảnh độ lớn và mặt nạ biên"],
       ["5", "Sinh ảnh tổng hợp", "Tạo ảnh có các hình học với biên chuẩn biết trước, tùy chọn thêm nhiễu"],
       ["6", "Đánh giá P, R, F1", "So khớp biên dự đoán với GT theo dung sai TOL"],
       ["7", "Quét tham số", "Với mỗi cặp (D0, n), thử mọi tỷ lệ p và giữ p cho F1 cao nhất"],
       ["8", "Xuất kết quả", "Lưu hình PNG và số liệu ket_qua.json"]],
      "Các chức năng của chương trình", widths=[1.2, 4.4, 10.0])
h2("2.2. Quy trình xử lý của chương trình")
txt("Hình 2.1 là lưu đồ xử lý cho một ảnh với một cấu hình bộ lọc. Các bước được thực hiện tuần tự như sau.")
fig("hinh_luu_do.png", "Lưu đồ xử lý phát hiện biên bằng bộ lọc thông cao", width=8.0)
txt("Bước 1 – Đọc ảnh: ảnh được đọc ở chế độ xám bằng cv2.imread và chuyển sang kiểu số thực 64 bit để tránh tràn "
    "số khi tính toán.")
txt("Bước 2 – Đệm ảnh: ảnh M × N được đệm thành P × Q = 2M × 2N bằng np.pad với mode=\"edge\". Phần đệm phía trên "
    "là ⌊M/2⌋ hàng, phía trái là ⌊N/2⌋ cột, nên ảnh gốc nằm chính giữa vùng đệm.")
txt("Bước 3 – Biến đổi Fourier: tính F = fftshift(fft2(ảnh đệm)), đưa thành phần DC về tâm (P/2, Q/2).")
txt("Bước 4 – Tạo hàm truyền: tính ma trận khoảng cách D(u, v) kích thước P × Q, sau đó tính H(u, v) theo công thức "
    "Gaussian hoặc Butterworth ở mục 1.4.")
txt("Bước 5 – Lọc: nhân từng phần tử G = F · H.")
txt("Bước 6 – Biến đổi ngược: g = Re(ifft2(ifftshift(G))). Phần ảo chỉ là sai số làm tròn nên bị bỏ đi.")
txt("Bước 7 – Cắt ảnh: lấy lại vùng M × N ở giữa, tương ứng với vị trí ảnh gốc trong ảnh đệm.")
txt("Bước 8 – Nhị phân hóa: tính |g|, lấy ngưỡng T là phân vị (100 − p)% và giữ các điểm có |g| ≥ T, |g| > 0 "
    "làm mặt nạ biên.")
txt("Bước 9 – Đánh giá: nếu có GT thì tính P, R, F1; nếu không có GT (ảnh thực) thì lưu ảnh biên để đánh giá "
    "bằng quan sát.")
txt("Hình 2.2 minh họa các bước trên với một ảnh thực: ảnh gốc, phổ biên độ sau khi đệm và dịch tâm, hàm truyền "
    "Butterworth và bản đồ biên thu được.")
fig("hinh_quy_trinh_loc.png", "Các bước xử lý trên ảnh thực: ảnh gốc, phổ, hàm truyền và bản đồ biên")
h2("2.3. Các giải pháp kỹ thuật")
h3("2.3.1. Đệm lặp biên để tránh biên giả")
txt("Như đã nêu ở mục 1.3.2, nhóm đệm ảnh bằng cách lặp giá trị ở mép (replicate). Vùng đệm có mức xám liên tục với "
    "mép ảnh nên không tạo bước nhảy; bộ lọc thông cao vì vậy không phản ứng ở viền ảnh.")
h3("2.3.2. Xây dựng hàm truyền bằng phép tính vector hóa")
txt("Ma trận khoảng cách D được tạo một lần bằng np.meshgrid, sau đó H được tính trên toàn bộ ma trận bằng các phép "
    "toán NumPy, không dùng vòng lặp Python. Cách này nhanh hơn nhiều lần so với duyệt từng điểm (u, v).")
h3("2.3.3. Xử lý điểm D = 0 của bộ lọc Butterworth")
txt("Công thức Butterworth chứa D0/D nên sẽ chia cho 0 tại tâm phổ. Chương trình chỉ tính H tại các điểm có D > 0 và "
    "gán H = 0 tại tâm. Giá trị này đúng với giới hạn của công thức khi D tiến tới 0 và cũng là yêu cầu của bộ lọc "
    "thông cao (loại bỏ DC).")
h3("2.3.4. Lấy phần thực sau biến đổi ngược")
txt("Với ảnh thực, phổ F có tính đối xứng liên hợp; hàm truyền H là hàm thực và đối xứng quanh tâm nên G vẫn đối "
    "xứng liên hợp. Kết quả IFFT về lý thuyết là số thực, phần ảo chỉ là sai số dấu phẩy động, nên lấy phần thực là "
    "chính xác.")
h3("2.3.5. Ngưỡng theo tỷ lệ phần trăm và quét tham số")
txt("Mỗi bộ lọc được thử với nhiều giá trị D0, n, p. Với mỗi cấu hình (bộ lọc, D0, n), chương trình chọn p cho F1 "
    "cao nhất. Bảng 2.2 liệt kê các tham số và miền giá trị đã thử.")
table(["Tham số", "Ý nghĩa", "Giá trị thử nghiệm"],
      [["D0", "Tần số cắt (đơn vị: điểm tần số)", "5, 10, 20, 30, 40, 60"],
       ["n", "Bậc bộ lọc Butterworth", "1, 2, 4"],
       ["p", "Tỷ lệ điểm ảnh giữ lại làm biên (%)", "2, 4, 6, 8, 10, 12, 15, 20"],
       ["TOL", "Dung sai khi so khớp biên (điểm ảnh)", "2"],
       ["σ", "Độ lệch chuẩn nhiễu Gaussian thêm vào ảnh", "0 và 15"]],
      "Các tham số của chương trình", widths=[2.4, 7.4, 5.8])
h2("2.4. Kiến trúc mã nguồn và dữ liệu")
h3("2.4.1. Tổ chức thư mục")
code(["XLA_BienHPF/",
      "├── src/",
      "│   ├── edge_hpf.py        # lõi thuật toán: hàm truyền, lọc miền tần số, nhị phân hóa",
      "│   ├── experiments.py     # dữ liệu tổng hợp, đánh giá P/R/F1, quét tham số, vẽ hình",
      "│   ├── test_edge_hpf.py   # kiểm thử hàm lõi (TC-F1 đến TC-F8)",
      "│   ├── plot_extra.py      # hình F1 theo D0, các bước xử lý",
      "│   ├── plot_extra2.py     # lưu đồ, phổ, hàm truyền 2D, bộ dữ liệu",
      "│   └── build_docx.py      # sinh báo cáo Word từ số liệu",
      "├── mau/                   # mẫu trang bìa và định dạng báo cáo",
      "├── figures/               # hình kết quả (PNG)",
      "└── results/",
      "    ├── ket_qua.json       # toàn bộ số liệu thực nghiệm",
      "    ├── kiem_thu.json      # kết quả kiểm thử hàm lõi",
      "    └── console.txt        # nhật ký chạy chương trình"])
h3("2.4.2. Các hàm chính")
table(["Hàm", "Tệp", "Đầu vào", "Đầu ra"],
      [["frequency_distance(P, Q)", "edge_hpf.py", "Kích thước phổ", "Ma trận D(u, v)"],
       ["gaussian_hpf(D, D0)", "edge_hpf.py", "D, D0", "H Gaussian"],
       ["butterworth_hpf(D, D0, n)", "edge_hpf.py", "D, D0, n", "H Butterworth"],
       ["highpass_filter(img, kind, D0, n)", "edge_hpf.py", "Ảnh, loại lọc, D0, n", "Đáp ứng g(x, y)"],
       ["edge_map(response, p)", "edge_hpf.py", "Đáp ứng, p", "Ảnh độ lớn, mặt nạ biên"],
       ["synthetic(size, sigma, seed)", "experiments.py", "Kích thước, σ, seed", "Ảnh, GT"],
       ["match_scores(pred, gt, tol)", "experiments.py", "Mặt nạ, GT, TOL", "P, R, F1"],
       ["best_over_thresholds(resp, gt)", "experiments.py", "Đáp ứng, GT", "Cấu hình p tốt nhất"]],
      "Các hàm chính trong mã nguồn", widths=[5.2, 2.8, 3.8, 3.8])
txt("Module edge_hpf.py chỉ phụ thuộc NumPy và không biết gì về việc đánh giá; module experiments.py gọi edge_hpf.py "
    "và lo phần dữ liệu, đánh giá, vẽ hình. Cách tách này giúp lõi thuật toán có thể dùng lại cho ảnh bất kỳ. Mã "
    "nguồn lõi được đính kèm ở Phụ lục C.")
h3("2.4.3. Dữ liệu của chương trình")
txt("Ảnh được biểu diễn bằng mảng NumPy hai chiều kiểu float64. Biên chuẩn và bản đồ biên là mảng kiểu bool cùng kích "
    "thước. Kết quả thực nghiệm được lưu trong ket_qua.json với bốn nhóm khóa: synthetic_clean, "
    "synthetic_noisy_sigma15 (danh sách cấu hình kèm p, P, R, F1), real_images (thông tin ảnh thực) và timing_ms "
    "(thời gian xử lý); kết quả kiểm thử hàm lõi được lưu trong kiem_thu.json. Báo cáo đọc trực tiếp từ hai tệp "
    "này nên số liệu trong bảng luôn khớp với lần chạy gần nhất.")
h2("2.5. Kết chương")
txt("Chương 2 đã mô tả chương trình phát hiện biên gồm chín bước xử lý, năm giải pháp kỹ thuật chính và kiến trúc mã "
    "nguồn hai lớp: lõi thuật toán và thực nghiệm. Chương tiếp theo dùng chương trình này để đo và so sánh chất lượng "
    "biên của hai bộ lọc.")

# ------------------------------------------------------------------ CHƯƠNG 3
h1("CHƯƠNG 3: THỰC NGHIỆM")
txt("Chương này trình bày bộ dữ liệu, các kịch bản thực nghiệm, kết quả đo được và đánh giá, so sánh bộ lọc Gaussian, "
    "Butterworth và toán tử Sobel.")
h2("3.1. Bộ dữ liệu thực nghiệm")
txt("Bộ dữ liệu gồm ba loại ảnh, minh họa ở Hình 3.1:")
bullet(["(a) Ảnh tổng hợp sạch 256 × 256: nền mức xám 60, một hình chữ nhật (160), một hình tròn (220), một hình "
        "elip (110) và một tam giác (25). Biên chuẩn là các điểm ảnh có nhãn vùng khác với điểm lân cận theo bốn "
        "hướng, nên biết chính xác tuyệt đối.",
        "(b) Ảnh tổng hợp có nhiễu: giống (a) nhưng cộng thêm nhiễu Gaussian độ lệch chuẩn σ = 15, sinh với "
        "seed = 1 để kết quả lặp lại được.",
        "(c) Hai ảnh thực: ảnh nền có sẵn của Windows (img0.jpg, img19.jpg), kích thước gốc 3840 × 2400, thu nhỏ về "
        "512 × 320 bằng nội suy INTER_AREA. Ảnh có nhiều nếp gấp mềm và nền chuyển màu, không có biên chuẩn."])
fig("hinh_du_lieu.png", "Bộ dữ liệu thực nghiệm: ảnh tổng hợp sạch, biên chuẩn, ảnh nhiễu và hai ảnh thực")
txt("Ảnh tổng hợp được chọn vì là cách duy nhất có biên chuẩn chính xác để tính P, R, F1. Ảnh thực dùng để kiểm "
    "tra hành vi của bộ lọc trên nội dung tự nhiên.")
h2("3.2. Kịch bản thực nghiệm")
table(["Mã", "Mục đích", "Dữ liệu", "Cấu hình", "Tiêu chí"],
      [["TC1", "So sánh trên ảnh sạch", "(a)", "Gaussian; Butterworth n = 1, 2, 4; D0 ∈ {5, …, 60}; p ∈ {2, …, 20}%",
        "P, R, F1"],
       ["TC2", "Độ bền với nhiễu", "(b)", "Như TC1", "P, R, F1"],
       ["TC3", "Mốc tham chiếu", "(a), (b)", "Sobel 3 × 3, cùng lưới p", "P, R, F1"],
       ["TC4", "Hành vi trên ảnh thực", "(c)", "Gaussian, Butterworth n = 2 và 4; D0 = 15; p = 10%",
        "Quan sát"],
       ["TC5", "Thời gian xử lý", "Ảnh ngẫu nhiên 256, 512, 1024", "Gaussian, Butterworth n = 2; D0 = 20",
        "Thời gian (ms)"],
       ["TC-F", "Kiểm thử hàm lõi", "Ảnh hằng số, ảnh bước nhảy, ảnh (a)", "Xem mục 3.3.5", "Đúng/sai"]],
      "Các kịch bản thực nghiệm", widths=[1.3, 3.2, 2.8, 5.6, 2.7])
txt("Toàn bộ thực nghiệm chạy bằng một lệnh python experiments.py. Hình 3.2 là nhật ký khi chạy chương trình, cho "
    "thấy các số liệu trong báo cáo được sinh trực tiếp từ mã nguồn.")
fig("hinh_ket_qua_chay.png", "Kết quả chạy chương trình experiments.py (trích)", width=14.0)
h2("3.3. Kết quả thực nghiệm")


def rows_for(key):
    return [[r["method"], r["D0"], r["n"], f"{r['edge_percent']}%",
             so(r["precision"]), so(r["recall"]), so(r["f1"])] for r in RES[key]]


HDR = ["Phương pháp", "D0", "n", "p tối ưu", "P", "R", "F1"]
W7 = [3.8, 1.4, 1.2, 2.2, 2.2, 2.2, 2.2]
h3("3.3.1. Kết quả trên ảnh tổng hợp sạch (TC1, TC3)")
txt("Bảng 3.2 liệt kê kết quả của mọi cấu hình; mỗi dòng ứng với giá trị p cho F1 cao nhất.")
table(HDR, rows_for(CLEAN), "Kết quả trên ảnh tổng hợp sạch", widths=W7)
txt(f"Sobel đạt F1 = {f1(CLEAN, SOBEL, '-')}. Với các bộ lọc thông cao, F1 tăng rõ khi D0 tăng: Gaussian từ "
    f"{f1(CLEAN, 'Gaussian', 5)} (D0 = 5) lên {f1(CLEAN, 'Gaussian', 20)} (D0 = 20) và "
    f"{f1(CLEAN, 'Gaussian', 60)} (D0 = 60); Butterworth n = 2 từ {f1(CLEAN, 'Butterworth', 5, 2)} lên "
    f"{f1(CLEAN, 'Butterworth', 20, 2)} và {f1(CLEAN, 'Butterworth', 60, 2)}.")
fig("hinh_tong_hop_sach.png",
    "Ảnh sạch: ảnh gốc, biên chuẩn, Sobel, Gaussian và Butterworth n = 2 (D0 = 20, p = 10%)")
txt("Hình 3.3 giải thích con số trên: với D0 = 20, biên của hai bộ lọc thông cao dày hơn biên chuẩn nên P thấp; "
    "khi tăng D0, chỉ các tần số rất cao được giữ lại và biên mảnh dần. Hình cũng cho thấy hạn chế của ngưỡng theo "
    "tỷ lệ: khi biên dày, 10% điểm ảnh gần như bị biên của các hình tương phản cao chiếm hết, nên cạnh tam giác "
    "(chỉ chênh 35 mức xám so với nền) bị mất một phần ở Butterworth. Với p tối ưu "
    f"({best_p(CLEAN, 'Butterworth', 20, 2)}%), Butterworth vẫn phủ đủ biên chuẩn (R = "
    f"{so(row(CLEAN, 'Butterworth', 20, 2)['recall'])}).")
h3("3.3.2. Kết quả trên ảnh có nhiễu (TC2, TC3)")
table(HDR, rows_for(NOISY), "Kết quả trên ảnh tổng hợp có nhiễu σ = 15", widths=W7)
fig("hinh_tong_hop_nhieu.png",
    "Ảnh nhiễu σ = 15: ảnh gốc, biên chuẩn, Sobel, Gaussian và Butterworth n = 2 (D0 = 20, p = 10%)")
txt(f"Khi có nhiễu, Sobel giảm còn F1 = {f1(NOISY, SOBEL, '-')}. Trong nhóm bộ lọc thông cao, cao nhất là "
    f"Butterworth n = {BW_N['n']} với D0 = {BW_N['D0']} (F1 = {so(BW_N['f1'])}); Gaussian đạt cao nhất ở "
    f"D0 = {G_N['D0']} (F1 = {so(G_N['f1'])}). Khác với ảnh sạch, F1 không tăng mãi theo D0 mà giảm ở D0 = 60 "
    f"(Gaussian {f1(NOISY, 'Gaussian', 60)}, Butterworth n = 2 {f1(NOISY, 'Butterworth', 60, 2)}). Hình 3.5 "
    "tổng hợp xu hướng này.")
fig("hinh_f1_theo_D0.png", "Điểm F1 theo D0 trên ảnh sạch và ảnh nhiễu, so với Sobel")
h3("3.3.3. Kết quả trên ảnh thực (TC4)")
txt("Hình 3.6 và Hình 3.7 cho thấy cả hai bộ lọc đều làm nổi rõ đường viền và các nếp gấp của vật thể, trong khi nền "
    "chuyển màu mềm bị loại bỏ gần như hoàn toàn, đúng với vai trò loại bỏ tần số thấp. Với cùng D0 = 15 và p = 10%, "
    "khác biệt giữa Gaussian và Butterworth trên ảnh thực khó nhận ra bằng mắt.")
fig("hinh_thuc_nghiem_1.png", "Ảnh thực 1: ảnh gốc và bản đồ biên của Gaussian, Butterworth n = 2 và n = 4")
fig("hinh_thuc_nghiem_2.png", "Ảnh thực 2: ảnh gốc và bản đồ biên của Gaussian, Butterworth n = 2 và n = 4")
h3("3.3.4. Thời gian xử lý (TC5)")
tm = RES["timing_ms"]


def t_ms(s, k):
    return next(x["time_ms"] for x in tm if x["size"] == s and x["filter"] == k)


table(["Kích thước ảnh", "Gaussian (ms)", "Butterworth n = 2 (ms)"],
      [[f"{s} × {s}", so(t_ms(s, 'gaussian'), 1), so(t_ms(s, 'butterworth'), 1)] for s in (256, 512, 1024)],
      "Thời gian xử lý trung vị của ba lần chạy", widths=[5.0, 5.0, 5.6])
RATIOS = [t_ms(b, k) / t_ms(a, k) for k in ("gaussian", "butterworth") for a, b in ((256, 512), (512, 1024))]
txt("Thời gian của hai bộ lọc xấp xỉ nhau vì phần tốn kém nhất là FFT trên ảnh đệm 2M × 2N, còn việc tính H chỉ "
    "chiếm phần nhỏ. Khi cạnh ảnh tăng gấp đôi (số điểm ảnh tăng 4 lần), thời gian tăng khoảng "
    f"{so(min(RATIOS), 1)}–{so(max(RATIOS), 1)} lần, gần với mức tăng lý thuyết khoảng 4,4 lần của độ phức tạp "
    "O(MN·log(MN)).")
h3("3.3.5. Kiểm thử chức năng hàm lõi")
txt("Các ca kiểm thử dưới đây kiểm tra hàm lõi theo các tính chất lý thuyết đã biết ở Chương 1. Các ca được cài đặt "
    "trong tệp test_edge_hpf.py và chạy bằng lệnh python test_edge_hpf.py; bảng được sinh từ kết quả của lần chạy đó.")
table(["Mã", "Nội dung kiểm thử", "Kỳ vọng", "Kết quả", "Đạt"],
      [[c["ma"], c["noi_dung"], c["ky_vong"], c["ket_qua"], "Đạt" if c["dat"] else "Không đạt"] for c in KT],
      "Kết quả kiểm thử chức năng hàm lõi", widths=[1.6, 5.0, 3.4, 4.0, 1.6])
txt("Ở TC-F7, biên trải ra vài cột quanh bước nhảy vì đáp ứng thông cao xuất hiện ở cả hai phía của bước nhảy; cực "
    "đại nằm sát vị trí bước nhảy (giữa cột 15 và 16) nên sai lệch nằm trong dung sai TOL = 2. TC-F8 kiểm tra trường "
    "hợp phần lớn ảnh có đáp ứng bằng 0 đã nêu ở mục 1.6.1: mặt nạ chỉ giữ các điểm có đáp ứng khác 0 chứ không "
    "chọn toàn bộ ảnh.")
h2("3.4. Đánh giá kết quả thực nghiệm")
h3("3.4.1. So sánh Gaussian và Butterworth")
txt("Trên ảnh sạch, Gaussian nhỉnh hơn Butterworth ở hầu hết các giá trị D0 (ví dụ D0 = 30: "
    f"{f1(CLEAN, 'Gaussian', 30)} so với {f1(CLEAN, 'Butterworth', 30, 2)} của Butterworth n = 2). Trên ảnh "
    f"nhiễu, Butterworth n = {BW_N['n']} cho F1 cao nhất trong nhóm bộ lọc tần số ({so(BW_N['f1'])} so với "
    f"{so(G_N['f1'])} của Gaussian). Tuy nhiên chênh lệch giữa hai bộ lọc chỉ khoảng 0,01–0,02, trong khi thực "
    "nghiệm chỉ dùng một ảnh và một mẫu nhiễu, nên chưa đủ cơ sở để khẳng định bộ lọc nào vượt trội.")
h3("3.4.2. Ảnh hưởng của tham số D0 và n")
txt("Tần số cắt D0 là tham số quyết định. D0 nhỏ giữ lại nhiều tần số thấp nên biên dày, P thấp. D0 lớn cho biên "
    "mảnh, nhưng trên ảnh nhiễu lại cho nhiều nhiễu đi qua hơn. Với ảnh nhiễu σ = 15, vùng D0 = 20–40 cho kết quả tốt "
    "nhất. Bậc n của Butterworth ảnh hưởng ít hơn: ở D0 = 20 trên ảnh sạch, F1 chỉ thay đổi từ "
    f"{f1(CLEAN, 'Butterworth', 20, 1)} (n = 1) đến {f1(CLEAN, 'Butterworth', 20, 4)} (n = 4); trên ảnh nhiễu, "
    f"chênh lệch F1 giữa n = 2 và n = 4 không quá {so(N24_MAX, 3)} ở mọi giá trị D0 đã thử.")
h3("3.4.3. So sánh với Sobel")
txt(f"Trên ảnh sạch, Sobel đạt F1 = {f1(CLEAN, SOBEL, '-')}"
    + (f", ngang với {' và '.join(m if m == 'Gaussian' else 'Butterworth n = 2' for m in HPF_TIE)} khi D0 = 60"
       if HPF_TIE else "") +
    f". Trên ảnh nhiễu, Sobel đạt F1 = {f1(NOISY, SOBEL, '-')}, cao hơn bộ lọc thông cao tốt nhất "
    f"({so(BW_N['f1'])}). Nguyên nhân là Sobel cho biên mảnh, đúng vị trí, còn đáp ứng thông cao lan ra vài điểm ảnh "
    "quanh biên và cần thêm bước làm mảnh biên. Ưu điểm của bộ lọc thông cao là có thể điều chỉnh trực tiếp dải tần "
    "số giữ lại qua D0 và n, và loại bỏ rất tốt nền biến thiên chậm như ở ảnh thực.")
h3("3.4.4. Hạn chế của thực nghiệm")
bullet(["Ngưỡng p được chọn theo F1 cao nhất khi đã biết GT, nên số liệu là giới hạn trên của mỗi phương pháp.",
        "Ảnh tổng hợp đơn giản (vùng phẳng, biên rõ) nên một số cấu hình đạt F1 = 1,000.",
        "Chỉ dùng một mẫu nhiễu và hai ảnh thực không có biên chuẩn."])
h2("3.5. Kết chương")
txt(f"Thực nghiệm cho thấy chương trình hoạt động đúng (đạt {sum(c['dat'] for c in KT)}/{len(KT)} ca kiểm thử hàm "
    "lõi) và cả hai bộ lọc đều phát hiện được biên. Chất lượng biên phụ thuộc chủ yếu vào D0; Gaussian và Butterworth "
    "cho kết quả gần nhau; trong điều kiện thử nghiệm của nhóm, Sobel ngang bằng bộ lọc thông cao tốt nhất trên ảnh "
    "sạch và tốt hơn trên ảnh nhiễu.")

# ------------------------------------------------------------------ KẾT LUẬN
h1("KẾT LUẬN")
h2("Nội dung đã đạt được")
bullet(["Trình bày đầy đủ cơ sở lý thuyết của lọc ảnh trong miền tần số và hai bộ lọc thông cao Gaussian, Butterworth.",
        "Tự cài đặt thành công thuật toán lọc thông cao trong miền tần số: đệm ảnh, FFT, dịch tâm phổ, xây dựng hàm "
        "truyền, biến đổi ngược và nhị phân hóa biên.",
        "Xây dựng bộ đánh giá định lượng P, R, F1 với biên chuẩn và quy trình quét tham số tự động, có thể chạy lại "
        "bằng một lệnh.",
        "Thực nghiệm trên ảnh tổng hợp (sạch và nhiễu) và ảnh thực, so sánh với Sobel, rút ra ảnh hưởng của D0 và n "
        "đến chất lượng biên."])
h2("Nội dung có thể cải tiến")
bullet(["Thêm bước làm mảnh biên (non-maximum suppression) và ngưỡng kép như thuật toán Canny để biên mảnh hơn.",
        "Chọn ngưỡng tự động (ví dụ Otsu) thay vì chọn theo biên chuẩn.",
        "Làm mịn ảnh trước khi lọc thông cao, hoặc dùng bộ lọc thông dải, để giảm ảnh hưởng của nhiễu.",
        "Mở rộng thực nghiệm với bộ dữ liệu có biên chuẩn do con người gán nhãn như BSDS500 và lặp nhiều mẫu nhiễu.",
        "Xây dựng giao diện cho phép chọn ảnh, điều chỉnh D0, n và xem kết quả trực tiếp."])

# ------------------------------------------------------------------ TÀI LIỆU, PHỤ LỤC
h1("DANH MỤC TÀI LIỆU THAM KHẢO")
for r in ["[1] R. C. Gonzalez, R. E. Woods, Digital Image Processing, 4th ed., Pearson, 2018 – Chương 4: Filtering "
          "in the Frequency Domain; Chương 10: Image Segmentation.",
          "[2] J. Canny, \"A Computational Approach to Edge Detection\", IEEE Transactions on Pattern Analysis and "
          "Machine Intelligence, vol. 8, no. 6, pp. 679–698, 1986.",
          "[3] NumPy Developers, Discrete Fourier Transform (numpy.fft), "
          "https://numpy.org/doc/stable/reference/routines.fft.html",
          "[4] SciPy Developers, scipy.ndimage.distance_transform_edt, https://docs.scipy.org/doc/scipy/",
          "[5] OpenCV Developers, OpenCV Documentation, https://docs.opencv.org/",
          "[6] Matplotlib Developers, Matplotlib Documentation, https://matplotlib.org/stable/"]:
    txt(r)

h1("PHỤ LỤC")
h2("Phụ lục A. Tài liệu và link tham khảo")
txt("Xem mục Danh mục tài liệu tham khảo.")
h2("Phụ lục B. Link mã nguồn")
txt(f"Link GitHub: {REPO_URL}")
txt("Kho mã gồm mã nguồn, số liệu, hình kết quả và báo cáo; hướng dẫn chạy lại toàn bộ thực nghiệm nằm trong tệp "
    "README.md.")
h2("Phụ lục C. Mã nguồn lõi src/edge_hpf.py")
code(open(os.path.join(ROOT, "src", "edge_hpf.py"), encoding="utf8").read().splitlines())

doc.save(OUT)
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
print("Đã ghi", OUT)

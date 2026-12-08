# Đề tài 22 – Phát hiện biên bằng bộ lọc thông cao Gaussian và Butterworth

Bài tập lớn học phần **Xử lý ảnh và thị giác máy tính** – Trường Đại học Công nghệ Đông Á, lớp tín chỉ
XỬ LÝ ẢNH VÀ THỊ GIÁC MÁY TÍNH-1-1-26(N01), **Nhóm 16**.

Yêu cầu đề tài: cài đặt hai bộ lọc thông cao trong miền Fourier; khảo sát tần số cắt hoặc bậc lọc; kết hợp
ngưỡng hóa và so sánh kết quả với một phương pháp phát hiện biên trong miền không gian.

| Yêu cầu | Cài đặt |
| --- | --- |
| Hai bộ lọc thông cao trong miền Fourier | `src/edge_hpf.py`: hàm truyền Gaussian, Butterworth bậc n; đệm ảnh, FFT, nhân H(u,v), IFFT |
| Khảo sát tần số cắt, bậc lọc | `src/experiments.py`: D0 ∈ {5, 10, 20, 30, 40, 60}, n ∈ {1, 2, 4} |
| Ngưỡng hóa | `edge_map`: giữ p% điểm ảnh có đáp ứng lớn nhất, p ∈ {2, …, 20}% |
| So sánh với phương pháp miền không gian | Sobel 3 × 3, đánh giá bằng P, R, F1 trên ảnh có biên chuẩn |

Báo cáo: [BaoCao_XLA_BienHPF_Nhom.pdf](BaoCao_XLA_BienHPF_Nhom.pdf) (bản Word: `BaoCao_XLA_BienHPF_Nhom.docx`).

## Cài đặt

Python 3.10 trở lên:

```bash
python -m pip install -r requirements.txt
```

## Chạy chương trình

Trên Windows, nhấp đúp `chay_chuong_trinh.bat`. Tệp này tự cài thư viện nếu máy chưa có, chạy kiểm thử hàm lõi,
chạy toàn bộ thực nghiệm (khoảng 30 giây), vẽ lại các hình rồi mở thư mục `figures`. Số liệu ghi vào `results`;
báo cáo Word và PDF không bị thay đổi. Thời gian xử lý trong `results/ket_qua.json` phụ thuộc máy nên sẽ khác
Bảng 3.4 của báo cáo; P, R, F1 và kết quả kiểm thử giữ nguyên.

## Chạy lại từng bước

Chạy trong thư mục `src`:

```bash
cd src
python experiments.py > ../results/console.txt   # thực nghiệm, ghi results/ket_qua.json và các hình
python plot_extra.py                             # hình F1 theo D0, các bước xử lý
python plot_extra2.py                            # lưu đồ, phổ, hàm truyền 2D, bộ dữ liệu, ảnh nhật ký chạy
python test_edge_hpf.py                          # kiểm thử hàm lõi, ghi results/kiem_thu.json
python build_docx.py                             # sinh lại báo cáo Word từ số liệu
```

Sau khi sinh báo cáo, mở tệp Word, chọn toàn bộ (Ctrl+A) rồi nhấn F9 để cập nhật mục lục, danh mục hình và
danh mục bảng.

**Ảnh thực.** Thực nghiệm dùng hai ảnh nền có sẵn của Windows 11
(`C:\Windows\Web\Wallpaper\Windows\img0.jpg`, `img19.jpg`). Hai ảnh này thuộc bản quyền Microsoft nên không
được đưa vào kho mã. Trên máy khác, chỉ định ảnh bằng biến môi trường, ví dụ:

```bash
# Windows (PowerShell)
$env:XLA_ANH_THUC = "D:\anh1.jpg;D:\anh2.jpg"
# macOS / Linux
export XLA_ANH_THUC="/duong/dan/anh1.jpg:/duong/dan/anh2.jpg"
```

Nếu không tìm thấy ảnh, chương trình bỏ qua phần ảnh thực và vẫn chạy đầy đủ phần ảnh tổng hợp, kiểm thử.

## Cấu trúc

```text
XLA_BienHPF/
├── src/
│   ├── edge_hpf.py        # lõi thuật toán: hàm truyền, lọc miền tần số, nhị phân hóa
│   ├── experiments.py     # dữ liệu tổng hợp, đánh giá P/R/F1, quét tham số, vẽ hình
│   ├── test_edge_hpf.py   # kiểm thử hàm lõi (TC-F1 đến TC-F8)
│   ├── plot_extra.py      # hình F1 theo D0, các bước xử lý
│   ├── plot_extra2.py     # lưu đồ, phổ, hàm truyền 2D, bộ dữ liệu
│   └── build_docx.py      # sinh báo cáo Word từ số liệu
├── mau/                   # mẫu trang bìa và định dạng báo cáo
├── figures/               # hình kết quả (PNG)
├── results/
│   ├── ket_qua.json       # toàn bộ số liệu thực nghiệm
│   ├── kiem_thu.json      # kết quả kiểm thử hàm lõi
│   └── console.txt        # nhật ký chạy chương trình
├── chay_chuong_trinh.bat  # chạy kiểm thử và toàn bộ thực nghiệm trên Windows
├── BaoCao_XLA_BienHPF_Nhom.docx
└── BaoCao_XLA_BienHPF_Nhom.pdf
```

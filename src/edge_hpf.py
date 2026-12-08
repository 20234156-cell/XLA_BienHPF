"""Phát hiện biên bằng bộ lọc thông cao Gaussian và Butterworth trong miền tần số.

Toàn bộ thuật toán lọc (xây dựng hàm truyền H(u,v), đệm ảnh, dịch chuyển tần số,
lọc và lấy phần thực) được cài đặt thủ công; module này chỉ dùng NumPy cho FFT.
Việc đọc ảnh (OpenCV) nằm ở experiments.py.
"""
import numpy as np


def frequency_distance(P, Q):
    """Ma trận khoảng cách D(u,v) tới tâm của miền tần số đã dịch (fftshift)."""
    u = np.arange(P) - P // 2
    v = np.arange(Q) - Q // 2
    U, V = np.meshgrid(u, v, indexing="ij")
    return np.sqrt(U.astype(np.float64) ** 2 + V.astype(np.float64) ** 2)


def gaussian_hpf(D, D0):
    """Hàm truyền thông cao Gaussian: H = 1 - exp(-D^2 / (2 D0^2))."""
    return 1.0 - np.exp(-(D ** 2) / (2.0 * D0 ** 2))


def butterworth_hpf(D, D0, n=2):
    """Hàm truyền thông cao Butterworth bậc n: H = 1 / (1 + (D0 / D)^(2n)).

    Tại D = 0 (thành phần một chiều) ta gán H = 0 để loại bỏ DC.
    """
    H = np.zeros_like(D)
    nz = D > 0
    H[nz] = 1.0 / (1.0 + (D0 / D[nz]) ** (2 * n))
    return H


def transfer_function(shape, kind, D0, n=2):
    P, Q = shape
    D = frequency_distance(P, Q)
    if kind == "gaussian":
        return gaussian_hpf(D, D0)
    if kind == "butterworth":
        return butterworth_hpf(D, D0, n)
    raise ValueError(f"Không hỗ trợ loại bộ lọc: {kind}")


def highpass_filter(img, kind, D0, n=2):
    """Lọc thông cao ảnh xám trong miền tần số.

    Các bước: đệm ảnh lên kích thước (2M, 2N) bằng cách lặp biên (replicate) để
    giảm hiện tượng lặp (wrap-around) và viền giả; đưa phổ về tâm bằng fftshift;
    nhân với H(u,v); biến đổi ngược; lấy phần thực và cắt về kích thước gốc.
    """
    f = img.astype(np.float64)
    M, N = f.shape
    P, Q = 2 * M, 2 * N
    top, left = M // 2, N // 2
    fp = np.pad(f, ((top, P - M - top), (left, Q - N - left)), mode="edge")

    F = np.fft.fftshift(np.fft.fft2(fp))
    H = transfer_function((P, Q), kind, D0, n)
    g = np.fft.ifft2(np.fft.ifftshift(F * H)).real
    return g[top:top + M, left:left + N]


def edge_map(response, edge_percent):
    """Nhị phân hóa đáp ứng lọc: giữ edge_percent % pixel có độ lớn lớn nhất.

    Điểm có độ lớn bằng 0 không bao giờ là biên: khi hơn (100 - edge_percent) %
    số điểm có đáp ứng bằng 0 (ví dụ Sobel trên ảnh phẳng), ngưỡng T bằng 0 và
    điều kiện mag >= T sẽ chọn nhầm toàn bộ ảnh.

    Trả về (độ lớn biên đã chuẩn hóa về 0..255, mặt nạ nhị phân).
    """
    mag = np.abs(response)
    t = np.percentile(mag, 100.0 - edge_percent)
    mx = mag.max()
    mag_u8 = (255.0 * mag / mx) if mx > 0 else mag
    return mag_u8, (mag >= t) & (mag > 0)

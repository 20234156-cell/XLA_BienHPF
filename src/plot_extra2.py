"""Hình minh họa bổ sung cho báo cáo: lưu đồ, phổ, hàm truyền 2D, bộ dữ liệu, kết quả chạy."""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import numpy as np
from edge_hpf import transfer_function
from experiments import FIG, ROOT, REAL_IMAGES, load_gray, real_images_ok, synthetic

plt.rcParams["font.family"] = "DejaVu Sans"

# 1. Lưu đồ xử lý
steps = ["Đọc ảnh xám f (M×N)", "Đệm replicate lên 2M×2N", "FFT2 + fftshift → F(u,v)",
         "Tạo H(u,v): Gaussian / Butterworth", "G = F·H", "ifftshift + IFFT2, lấy phần thực",
         "Cắt về M×N, lấy |g|", "Nhị phân hóa giữ p% lớn nhất", "Bản đồ biên → đánh giá P, R, F1"]
fig, ax = plt.subplots(figsize=(5.2, 9.2))
ax.axis("off")
y = 0.965
for i, s in enumerate(steps):
    ax.add_patch(FancyBboxPatch((0.12, y - 0.075), 0.76, 0.07, boxstyle="round,pad=0.01",
                                fc="#e8eef7" if i not in (0, len(steps) - 1) else "#d9ead3", ec="black"))
    ax.text(0.5, y - 0.04, s, ha="center", va="center", fontsize=10)
    if i < len(steps) - 1:
        ax.annotate("", xy=(0.5, y - 0.1), xytext=(0.5, y - 0.078), arrowprops=dict(arrowstyle="->"))
    y -= 0.107
fig.savefig(os.path.join(FIG, "hinh_luu_do.png"), dpi=200, bbox_inches="tight")
plt.close(fig)

# 2. Ảnh và phổ biên độ
img, _ = synthetic()
F = np.log1p(np.abs(np.fft.fftshift(np.fft.fft2(img))))
fig, axes = plt.subplots(1, 2, figsize=(8, 3.6))
axes[0].imshow(img, cmap="gray", vmin=0, vmax=255); axes[0].set_title("Ảnh tổng hợp f(x, y)", fontsize=10)
axes[1].imshow(F, cmap="magma"); axes[1].set_title("Phổ biên độ log(1 + |F(u, v)|) đã dịch tâm", fontsize=10)
for a in axes: a.axis("off")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "hinh_pho.png"), dpi=200); plt.close(fig)

# 3. Hàm truyền 2D
P = Q = 256
D = np.sqrt((np.arange(P)[:, None] - P // 2) ** 2 + (np.arange(Q)[None, :] - Q // 2) ** 2)
ideal = (D > 30).astype(float)
fig, axes = plt.subplots(1, 3, figsize=(10, 3.5))
for ax, (t, H) in zip(axes, [("Lý tưởng, D0 = 30", ideal),
                             ("Gaussian, D0 = 30", transfer_function((P, Q), "gaussian", 30)),
                             ("Butterworth n = 2, D0 = 30", transfer_function((P, Q), "butterworth", 30, 2))]):
    ax.imshow(H, cmap="gray", vmin=0, vmax=1); ax.set_title(t, fontsize=10); ax.axis("off")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "hinh_H_2d.png"), dpi=200); plt.close(fig)

# 4. Bộ dữ liệu
clean, gt = synthetic()
noisy, _ = synthetic(noise_sigma=15.0, seed=1)
if real_images_ok():
    r1, r2 = load_gray(REAL_IMAGES[0]), load_gray(REAL_IMAGES[1])
    fig, axes = plt.subplots(1, 5, figsize=(13, 2.9))
    for ax, (t, im) in zip(axes, [("(a) Tổng hợp sạch", clean), ("Biên chuẩn GT", gt),
                                  ("(b) Tổng hợp nhiễu σ=15", noisy), ("(c) Ảnh thực 1", r1), ("(c) Ảnh thực 2", r2)]):
        ax.imshow(im, cmap="gray", vmin=0, vmax=255 if im.dtype != bool else 1)
        ax.set_title(t, fontsize=10); ax.axis("off")
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "hinh_du_lieu.png"), dpi=200); plt.close(fig)

# 5. Ảnh chụp kết quả chạy chương trình
lines = open(os.path.join(ROOT, "results", "console.txt"), encoding="utf8").read().splitlines()
lines = [l for l in lines if not l.startswith("== real")][:30]
fig = plt.figure(figsize=(9, 0.24 * len(lines) + 0.6))
fig.patch.set_facecolor("#1e1e1e")
fig.text(0.01, 0.98, "> python experiments.py", color="#9cdcfe", family="monospace", fontsize=9, va="top")
for i, l in enumerate(lines):
    fig.text(0.01, 0.98 - (i + 1) / (len(lines) + 2), l[:110], color="#d4d4d4", family="monospace", fontsize=8.5, va="top")
fig.savefig(os.path.join(FIG, "hinh_ket_qua_chay.png"), dpi=200, facecolor=fig.get_facecolor())
plt.close(fig)
print("ok")

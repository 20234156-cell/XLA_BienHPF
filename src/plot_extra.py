"""Vẽ thêm hình: F1 theo D0 và các bước lọc trên ảnh thực."""
import json, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from edge_hpf import edge_map, highpass_filter, transfer_function
from experiments import FIG, RES, ROOT, load_gray, REAL_IMAGES, real_images_ok

r = json.load(open(os.path.join(ROOT, "results", "ket_qua.json"), encoding="utf8"))
fig, axes = plt.subplots(1, 2, figsize=(10, 3.6), sharey=True)
for ax, key, title in [(axes[0], "synthetic_clean", "Ảnh sạch"),
                       (axes[1], "synthetic_noisy_sigma15", "Ảnh nhiễu σ=15")]:
    rows = r[key]
    D0s = sorted({x["D0"] for x in rows if x["D0"] != "-"})
    g = [next(x["f1"] for x in rows if x["method"] == "Gaussian" and x["D0"] == d) for d in D0s]
    ax.plot(D0s, g, "ko-", label="Gaussian")
    for n, st in [(2, "s--")]:
        b = [next(x["f1"] for x in rows if x["method"] == "Butterworth" and x["D0"] == d and x["n"] == n) for d in D0s]
        ax.plot(D0s, b, st, label=f"Butterworth n={n}")
    s = next(x["f1"] for x in rows if x["method"].startswith("Sobel"))
    ax.axhline(s, color="gray", ls=":", label="Sobel (tham chiếu)")
    ax.set_title(title, fontsize=10); ax.set_xlabel("D0"); ax.grid(alpha=0.3)
axes[0].set_ylabel("F1 (ngưỡng tối ưu)")
axes[1].legend(fontsize=8)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "hinh_f1_theo_D0.png"), dpi=200); plt.close(fig)

if real_images_ok():
    img = load_gray(REAL_IMAGES[0])
    resp = highpass_filter(img, "butterworth", 15, 2)
    H = transfer_function((2 * img.shape[0], 2 * img.shape[1]), "butterworth", 15, 2)
    fig, axes = plt.subplots(1, 4, figsize=(12.5, 3.2))
    F = np.log1p(np.abs(np.fft.fftshift(np.fft.fft2(np.pad(img, ((img.shape[0]//2, img.shape[0]-img.shape[0]//2),(img.shape[1]//2, img.shape[1]-img.shape[1]//2)), mode="edge")))))
    axes[0].imshow(img, cmap="gray"); axes[0].set_title("1. Ảnh gốc", fontsize=9)
    axes[1].imshow(F, cmap="magma"); axes[1].set_title("2. log|F(u,v)| sau đệm, fftshift", fontsize=9)
    axes[2].imshow(H, cmap="gray"); axes[2].set_title("3. H(u,v) Butterworth n=2, D0=15", fontsize=9)
    axes[3].imshow(edge_map(resp, 10)[1], cmap="gray"); axes[3].set_title("4. Biên nhị phân (10%)", fontsize=9)
    for a in axes: a.axis("off")
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "hinh_quy_trinh_loc.png"), dpi=200); plt.close(fig)
print("ok")

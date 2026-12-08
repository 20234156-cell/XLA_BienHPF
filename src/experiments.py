"""Thực nghiệm: so sánh bộ lọc thông cao Gaussian và Butterworth để phát hiện biên.

Chạy: python experiments.py  (ghi số liệu vào ../results/ và hình vào ../figures/)
"""
import json
import os
import sys
import time

import cv2
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from scipy import ndimage as ndi

from edge_hpf import butterworth_hpf, edge_map, gaussian_hpf, highpass_filter

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")   # in được tiếng Việt cả khi chuyển hướng ra tệp

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
FIG = os.path.join(ROOT, "figures")
RES = os.path.join(ROOT, "results")
os.makedirs(FIG, exist_ok=True)
os.makedirs(RES, exist_ok=True)

# Ảnh thực: hai ảnh nền có sẵn của Windows 11 (không đưa vào kho mã vì thuộc bản quyền
# Microsoft). Trên máy khác, đặt biến môi trường XLA_ANH_THUC="anh1.jpg;anh2.jpg"
# (Windows dùng ";", macOS/Linux dùng ":"). Nếu thiếu ảnh, phần ảnh thực được bỏ qua.
DEFAULT_REAL_IMAGES = ["C:/Windows/Web/Wallpaper/Windows/img0.jpg",
                       "C:/Windows/Web/Wallpaper/Windows/img19.jpg"]
REAL_IMAGES = [p for p in os.environ.get("XLA_ANH_THUC", "").split(os.pathsep) if p] or DEFAULT_REAL_IMAGES
TOL = 2                       # dung sai khoảng cách (pixel) khi so khớp biên
EDGE_PCTS = [2, 4, 6, 8, 10, 12, 15, 20]
D0_LIST = [5, 10, 20, 30, 40, 60]
N_LIST = [1, 2, 4]


def synthetic(size=256, noise_sigma=0.0, seed=0):
    """Ảnh tổng hợp có biên đúng (ground truth) đã biết."""
    lab = np.zeros((size, size), np.int32)
    img = np.full((size, size), 60.0)
    yy, xx = np.mgrid[0:size, 0:size]

    rect = (yy >= 40) & (yy < 110) & (xx >= 30) & (xx < 120)
    img[rect] = 160; lab[rect] = 1

    circ = (xx - 170) ** 2 + (yy - 90) ** 2 <= 40 ** 2
    img[circ] = 220; lab[circ] = 2

    ell = ((xx - 80) / 45.0) ** 2 + ((yy - 190) / 25.0) ** 2 <= 1.0
    img[ell] = 110; lab[ell] = 3

    tri = (xx >= 150) & (yy >= 150) & ((xx - 150) + (yy - 150) < 100)
    img[tri] = 25; lab[tri] = 4

    gt = np.zeros((size, size), bool)
    gt[:-1, :] |= lab[:-1, :] != lab[1:, :]
    gt[1:, :] |= lab[:-1, :] != lab[1:, :]
    gt[:, :-1] |= lab[:, :-1] != lab[:, 1:]
    gt[:, 1:] |= lab[:, :-1] != lab[:, 1:]

    rng = np.random.default_rng(seed)
    if noise_sigma > 0:
        img = img + rng.normal(0.0, noise_sigma, img.shape)
    return img, gt


def match_scores(pred, gt, tol=TOL):
    """Precision / recall / F1 theo khoảng cách (dung sai tol pixel)."""
    if pred.sum() == 0:
        return 0.0, 0.0, 0.0
    d_gt = ndi.distance_transform_edt(~gt)
    d_pr = ndi.distance_transform_edt(~pred)
    precision = float(np.mean(d_gt[pred] <= tol))
    recall = float(np.mean(d_pr[gt] <= tol))
    f1 = 0.0 if precision + recall == 0 else 2 * precision * recall / (precision + recall)
    return precision, recall, f1


def sobel_response(img):
    f = img.astype(np.float64)
    gx = cv2.Sobel(f, cv2.CV_64F, 1, 0, ksize=3)
    gy = cv2.Sobel(f, cv2.CV_64F, 0, 1, ksize=3)
    return np.hypot(gx, gy)


def best_over_thresholds(response, gt):
    """Với mỗi tỷ lệ biên, tính F1; trả về cấu hình tốt nhất."""
    best = None
    for pct in EDGE_PCTS:
        _, mask = edge_map(response, pct)
        p, r, f1 = match_scores(mask, gt)
        if best is None or f1 > best["f1"]:
            best = {"edge_percent": pct, "precision": p, "recall": r, "f1": f1}
    return best


def run_grid(img, gt):
    rows = []
    rows.append({"method": "Sobel (tham chiếu)", "D0": "-", "n": "-",
                 **best_over_thresholds(sobel_response(img), gt)})
    for D0 in D0_LIST:
        rows.append({"method": "Gaussian", "D0": D0, "n": "-",
                     **best_over_thresholds(highpass_filter(img, "gaussian", D0), gt)})
        for n in N_LIST:
            rows.append({"method": "Butterworth", "D0": D0, "n": n,
                         **best_over_thresholds(highpass_filter(img, "butterworth", D0, n), gt)})
    return rows


def plot_transfer_functions():
    D = np.linspace(0, 60, 400)
    fig, ax = plt.subplots(figsize=(6.4, 4.0))
    ax.plot(D, gaussian_hpf(D, 20), "k-", lw=2, label="Gaussian (D0=20)")
    for n, st in zip([1, 2, 4], ["--", "-.", ":"]):
        ax.plot(D, butterworth_hpf(D, 20, n), st, lw=1.8, label=f"Butterworth n={n} (D0=20)")
    ax.set_xlabel("Khoảng cách tần số D(u,v)")
    ax.set_ylabel("H(u,v)")
    ax.set_title("Hàm truyền thông cao Gaussian và Butterworth")
    ax.grid(alpha=0.3)
    ax.legend(fontsize=8)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, "hinh_ham_truyen.png"), dpi=200)
    plt.close(fig)


def plot_synthetic(img, gt, name, title="Ảnh gốc"):
    outs = [(title, img),
            ("Biên chuẩn (ground truth)", gt),
            ("Sobel", sobel_response(img)),
            ("Gaussian D0=20", highpass_filter(img, "gaussian", 20)),
            ("Butterworth n=2 D0=20", highpass_filter(img, "butterworth", 20, 2))]
    fig, axes = plt.subplots(1, 5, figsize=(12.5, 2.8))
    for ax, (t, im) in zip(axes, outs):
        if t.startswith("Biên"):
            ax.imshow(gt, cmap="gray")
        elif t.startswith("Ảnh gốc"):
            ax.imshow(im, cmap="gray", vmin=0, vmax=255)
        elif t.startswith("Sobel"):
            _, m = edge_map(im, 10)
            ax.imshow(m, cmap="gray")
        else:
            _, m = edge_map(im, 10)
            ax.imshow(m, cmap="gray")
        ax.set_title(t, fontsize=9)
        ax.axis("off")
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, name), dpi=200)
    plt.close(fig)


def real_images_ok():
    missing = [p for p in REAL_IMAGES if not os.path.isfile(p)]
    if missing:
        print("Bỏ qua phần ảnh thực, không tìm thấy:", ", ".join(missing))
    return len(REAL_IMAGES) >= 2 and not missing


def load_gray(path, width=512):
    im = cv2.imread(path, cv2.IMREAD_GRAYSCALE)
    if im is None:
        raise FileNotFoundError(path)
    h, w = im.shape
    return cv2.resize(im, (width, int(h * width / w)), interpolation=cv2.INTER_AREA).astype(np.float64)


def plot_real(img, name, tag):
    cfgs = [("Gaussian D0=15", highpass_filter(img, "gaussian", 15)),
            ("Butterworth n=2 D0=15", highpass_filter(img, "butterworth", 15, 2)),
            ("Butterworth n=4 D0=15", highpass_filter(img, "butterworth", 15, 4))]
    fig, axes = plt.subplots(1, 4, figsize=(12.5, 3.0))
    axes[0].imshow(img, cmap="gray", vmin=0, vmax=255)
    axes[0].set_title("Ảnh gốc", fontsize=9)
    for ax, (t, r) in zip(axes[1:], cfgs):
        _, m = edge_map(r, 10)
        ax.imshow(m, cmap="gray")
        ax.set_title(t + " (10% biên)", fontsize=9)
    for ax in axes:
        ax.axis("off")
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, name), dpi=200)
    plt.close(fig)
    return tag


def timing(sizes=(256, 512, 1024), repeat=3):
    out = []
    rng = np.random.default_rng(1)
    for s in sizes:
        img = rng.random((s, s)) * 255
        for kind, n in [("gaussian", None), ("butterworth", 2)]:
            ts = []
            for _ in range(repeat):
                t0 = time.perf_counter()
                highpass_filter(img, kind, 20, n or 2)
                ts.append(time.perf_counter() - t0)
            out.append({"size": s, "filter": kind, "time_ms": 1000 * float(np.median(ts))})
    return out


def main():
    results = {}

    plot_transfer_functions()

    clean, gt = synthetic(noise_sigma=0.0)
    noisy, _ = synthetic(noise_sigma=15.0, seed=1)
    plot_synthetic(clean, gt, "hinh_tong_hop_sach.png", "Ảnh gốc (sạch)")
    plot_synthetic(noisy, gt, "hinh_tong_hop_nhieu.png", "Ảnh gốc (nhiễu σ=15)")

    results["synthetic_clean"] = run_grid(clean, gt)
    results["synthetic_noisy_sigma15"] = run_grid(noisy, gt)

    real = []
    for i, p in enumerate(REAL_IMAGES if real_images_ok() else [], 1):
        img = load_gray(p)
        plot_real(img, f"hinh_thuc_nghiem_{i}.png", p)
        for kind, n in [("gaussian", None), ("butterworth", 2)]:
            r = highpass_filter(img, kind, 15, n or 2)
            _, m = edge_map(r, 10)
            real.append({"image": f"anh_{i}", "shape": list(img.shape), "filter": kind,
                         "D0": 15, "n": n, "edge_fraction_10pct": float(m.mean())})
    results["real_images"] = real
    results["timing_ms"] = timing()

    with open(os.path.join(RES, "ket_qua.json"), "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    print("Đã ghi", os.path.relpath(os.path.join(RES, "ket_qua.json"), ROOT))
    for key in ["synthetic_clean", "synthetic_noisy_sigma15"]:
        print("==", key)
        for r in results[key]:
            print(f"{r['method']:<18} D0={str(r['D0']):<3} n={str(r['n']):<2} "
                  f"pct={r['edge_percent']:>2}% P={r['precision']:.3f} R={r['recall']:.3f} F1={r['f1']:.3f}")
    print("== real", real)
    print("== timing", results["timing_ms"])


if __name__ == "__main__":
    main()

"""Kiểm thử chức năng hàm lõi edge_hpf.py theo các tính chất lý thuyết ở Chương 1.

Chạy: python test_edge_hpf.py  (in kết quả và ghi ../results/kiem_thu.json;
mã thoát khác 0 nếu có ca không đạt)
"""
import json
import os
import sys

import numpy as np

from edge_hpf import (butterworth_hpf, edge_map, frequency_distance, gaussian_hpf,
                      highpass_filter)
from experiments import RES, sobel_response, synthetic


def so(x, d=3):
    """Định dạng số thực theo kiểu Việt Nam (dấu phẩy thập phân)."""
    return f"{x:.{d}f}".replace(".", ",")


def run():
    cases = []

    def add(code, content, expected, result, ok):
        cases.append({"ma": code, "noi_dung": content, "ky_vong": expected,
                      "ket_qua": result, "dat": bool(ok)})

    const = np.full((64, 64), 128.0)
    for code, kind, name in [("TC-F1", "gaussian", "Gaussian"), ("TC-F2", "butterworth", "Butterworth")]:
        g = highpass_filter(const, kind, 20, 2)
        mx = float(np.abs(g).max())
        add(code, f"Lọc {name} ảnh hằng số 128 (D0 = 20)", "Đáp ứng = 0",
            "max |g| = " + ("0,0" if mx < 1e-12 else f"{mx:.1e}".replace(".", ",")), mx < 1e-9)

    D = frequency_distance(64, 64)
    hb, hg = butterworth_hpf(D, 10, 3), gaussian_hpf(D, 10)
    add("TC-F3", "H Butterworth tại tâm phổ", "0", so(float(hb[32, 32]), 1), hb[32, 32] == 0)
    add("TC-F4", "H Gaussian tại tâm phổ", "0", so(float(hg[32, 32]), 1), hg[32, 32] == 0)
    # điểm (32, 42) cách tâm đúng 10 = D0
    add("TC-F5", "H Butterworth tại D = D0 (n = 3)", "0,5", so(float(hb[32, 42]), 3),
        abs(hb[32, 42] - 0.5) < 1e-12)
    add("TC-F6", "H Gaussian tại D = D0", "1 − e^(−0,5) ≈ 0,393", so(float(hg[32, 42]), 3),
        abs(hg[32, 42] - (1 - np.exp(-0.5))) < 1e-12)

    step = np.zeros((32, 32))
    step[:, 16:] = 255.0
    g = highpass_filter(step, "gaussian", 5)
    peak = int(np.argmax(np.abs(g[16])))
    _, m = edge_map(g, 10)
    cols = np.flatnonzero(m[16])
    add("TC-F7", "Ảnh bước nhảy tại cột 16, Gaussian D0 = 5, p = 10%", "Biên quanh cột 15–16",
        f"Biên ở cột {cols.min()}–{cols.max()}, cực đại ở cột {peak}",
        peak in (15, 16) and cols.min() >= 14 and cols.max() <= 17)

    clean, gt = synthetic()
    _, m = edge_map(sobel_response(clean), 10)
    frac = float(m.mean())
    add("TC-F8", "Nhị phân hóa Sobel trên ảnh sạch với p = 10% (đa số điểm có đáp ứng 0)",
        "Không chọn điểm có đáp ứng 0", f"Giữ {so(100 * frac, 1)}% điểm ảnh", 0 < frac <= 0.10)
    return cases


def main():
    cases = run()
    for c in cases:
        print(f"{c['ma']:<6} {'Đạt' if c['dat'] else 'KHÔNG ĐẠT':<9} {c['noi_dung']} -> {c['ket_qua']}")
    with open(os.path.join(RES, "kiem_thu.json"), "w", encoding="utf-8") as f:
        json.dump(cases, f, ensure_ascii=False, indent=2)
    failed = [c["ma"] for c in cases if not c["dat"]]
    print(f"{len(cases) - len(failed)}/{len(cases)} ca đạt")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""用表3-4（参数分析 22 组）与表3-1（轴压试验）反算轴压承载力公式的应力分配系数。

公式（与 3.5 节文稿对应）：
  N_u = a1*σo*Ao + a2*σi*Ai + (1+tb)*fc*Ac
  tb  = kl*[2*to*b1*σo/Do + 2*nf*tcf*σcf/Do - 2*ti*b2*σi/Di]/fc
待定：a1, a2, b1, b2（kl 取 4.1，tcf=0.167 mm，σcf=3739 MPa）
"""
import json

import numpy as np

TCF = 0.167
SCF = 3739.0
KL = 4.1

# 表3-4：Specimen, Do, Di, to, ti, L, fc, σo, σi, chi, xi, nf, Nu
T34 = [
    ("S1-H0.27", 150, 40, 6, 5, 450, 100, 550, 350, 0.27, 1.59, 3, 3643.52),
    ("S2-H0.40", 150, 60, 6, 5, 450, 100, 550, 350, 0.40, 1.59, 3, 3598.80),
    ("S3-H0.53", 150, 80, 6, 5, 450, 100, 550, 350, 0.53, 1.59, 3, 3361.49),
    ("S4-H0.67", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.59, 3, 3145.88),
    ("S5-H0.80", 150, 120, 6, 5, 450, 100, 550, 350, 0.80, 1.59, 3, 2837.89),
    ("S6-Y170", 150, 100, 6, 5, 450, 100, 170, 350, 0.67, 0.90, 3, 2168.94),
    ("S7-Y290", 150, 100, 6, 5, 450, 100, 290, 350, 0.67, 1.12, 3, 2343.26),
    ("S8-Y350", 150, 100, 6, 5, 450, 100, 350, 350, 0.67, 1.23, 3, 2629.41),
    ("S9-Y485", 150, 100, 6, 5, 450, 100, 485, 350, 0.67, 1.47, 3, 2996.19),
    ("S10-N1", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.20, 1, 2912.27),
    ("S11-N2", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.39, 2, 3003.25),
    ("S12-N4", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.79, 4, 3287.43),
    ("S13-N5", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.99, 5, 3422.33),
    ("S14-C60", 150, 100, 6, 5, 450, 60, 550, 350, 0.67, 2.65, 3, 2857.96),
    ("S15-C80", 150, 100, 6, 5, 450, 80, 550, 350, 0.67, 1.99, 3, 2977.76),
    ("S16-C120", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.32, 3, 3198.51),
    ("S17-C140", 150, 100, 6, 5, 450, 100, 550, 350, 0.67, 1.13, 3, 3317.65),
    ("S18-D100", 100, 65, 4, 3, 300, 100, 550, 350, 0.65, 1.89, 3, 1440.44),
    ("S19-D200", 200, 135, 8, 7, 600, 100, 550, 350, 0.68, 1.44, 3, 5532.12),
    ("S20-D250", 250, 165, 10, 8, 750, 100, 550, 350, 0.66, 1.35, 3, 7762.44),
    ("S21-D300", 300, 200, 12, 10, 900, 100, 550, 350, 0.67, 1.30, 3, 11508.30),
]


def areas(Do, Di, to, ti, nf):
    Ao = np.pi / 4 * (Do ** 2 - (Do - 2 * to) ** 2)
    Ai = np.pi / 4 * (Di ** 2 - (Di - 2 * ti) ** 2)
    Ac = np.pi / 4 * ((Do - 2 * to) ** 2 - Di ** 2)
    return Ao, Ai, Ac


def predict(p, Do, Di, to, ti, fc, so, si, nf):
    a1, a2, b1, b2 = p
    Ao, Ai, Ac = areas(Do, Di, to, ti, nf)
    fl_o = 2 * to * b1 * so / Do
    fl_c = 2 * nf * TCF * SCF / Do
    fl_i = 2 * ti * b2 * si / Di
    tb = KL * (fl_o + fl_c - fl_i) / fc
    return a1 * so * Ao + a2 * si * Ai + (1 + tb) * fc * Ac


rows = [r for r in T34 if r[0] != "S21-D300"]     # 尺寸系列单独看，先不参与拟合
X = []
y = []
for r in rows:
    _, Do, Di, to, ti, L, fc, so, si, chi, xi, nf, Nu = r
    Ao, Ai, Ac = areas(Do, Di, to, ti, nf)
    # dN/da1 = so*Ao ; dN/da2 = si*Ai ; tb 项对 b1,b2 线性
    flc = 2 * nf * TCF * SCF / Do
    # N = a1*so*Ao + a2*si*Ai + fc*Ac + KL*Ac*(2to*b1*so/Do + flc - 2ti*b2*si/Di)
    X.append([
        so * Ao,
        si * Ai,
        KL * Ac * 2 * to * so / Do,
        -KL * Ac * 2 * ti * si / Di,
    ])
    y.append(Nu - fc * Ac - KL * Ac * flc)
X = np.array(X)
y = np.array(y)
p, *_ = np.linalg.lstsq(X, y, rcond=None)
print("coef a1=%.4f a2=%.4f b1=%.4f b2=%.4f" % tuple(p))

pred = X @ p + y - (y - (X @ p))  # placeholder
full = []
for r in T34:
    _, Do, Di, to, ti, L, fc, so, si, chi, xi, nf, Nu = r
    n = predict(p, Do, Di, to, ti, fc, so, si, nf)
    full.append((r[0], Nu, n, n / Nu))
ratios = np.array([f[3] for f in full])
resid = np.array([f[2] - f[1] for f in full])
print("mean ratio %.4f  cov %.4f" % (ratios.mean(), ratios.std() / ratios.mean()))
ytrue = np.array([f[1] for f in full])
r2 = 1 - np.sum((np.array([f[2] for f in full]) - ytrue) ** 2) / np.sum((ytrue - ytrue.mean()) ** 2)
print("R2 = %.4f" % r2)
for f in full:
    print("  %-10s test %8.1f calc %8.1f ratio %.3f" % f)

json.dump({"a1": p[0], "a2": p[1], "b1": p[2], "b2": p[3]},
          open("build/cap_coef.json", "w"), indent=1)

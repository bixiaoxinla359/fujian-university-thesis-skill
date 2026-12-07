# -*- coding: utf-8 -*-
"""19 个表格的定稿定义：表题、表头（中文）、数据行、表注、字号。

数据来源于 build/tables.json（由 extract.py 从初稿抽取），此处只做
列裁剪、表头中文化、分组行替换等规范化处理。
"""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
_cand = [os.path.join(HERE, "tables.json"),
         os.path.join(HERE, "..", "过程材料", "build", "tables.json"),
         os.path.join(HERE, "..", "build", "tables.json")]
_p = next((x for x in _cand if os.path.exists(x)), _cand[0])
_raw = json.load(open(_p, encoding="utf-8")) if os.path.exists(_p) else []
RAW = {t["idx"]: t for t in _raw}


def rows(idx):
    return [list(r) for r in RAW[idx]["rows"]]


def is_group_row(r):
    return len(set(r)) == 1 and len(r[0]) > 1


# ---------------------------------------------------------------------------
TABLES = {}

# 表2-1 试件基本参数（初稿缺表头，按列义补）
r = rows(0)
TABLES["t00"] = {
    "caption": "表2-1 试件基本参数",
    "header": ["试件编号", "D (mm)", "t (mm)", "l~b~ (mm)", "σ~0.2~ (MPa)",
               "f~cu~ (MPa)", "v~f~ (%)", "s~u~ (mm)", "τ~u~ (MPa)", "τ~r~ (MPa)"],
    "rows": r,
    "note": "注：D为管径，t为壁厚，l~b~为黏结长度，σ~0.2~为铝管屈服强度，"
            "f~cu~为立方体抗压强度，v~f~为钢纤维体积掺量，s~u~为峰值滑移，"
            "τ~u~为黏结强度，τ~r~为残余黏结强度。",
    "size": 9,
}

# 表2-2 铝合金力学性能
TABLES["t01"] = {
    "caption": "表2-2 铝合金拉伸力学性能",
    "header": ["牌号", "t (mm)", "E (GPa)", "σ~0.1~ (MPa)", "σ~0.2~ (MPa)",
               "σ~1.0~ (MPa)", "σ~u~ (MPa)", "δ (%)"],
    "rows": rows(1)[1:],
    "note": "注：E为弹性模量，σ~0.1~、σ~0.2~、σ~1.0~分别为残余应变0.1%、0.2%、"
            "1.0%对应的强度，σ~u~为抗拉强度，δ为断后伸长率。",
}

# 表2-3 LUHPC 配合比与力学性能
TABLES["t02"] = {
    "caption": "表2-3 LUHPC配合比与力学性能",
    "header": ["编号", "FI (kg/m³)", "PC (kg/m³)", "FAM (kg/m³)", "SF (kg/m³)",
               "LWA 0.6~1.18 mm (kg/m³)", "LWA 1.18~2.36 mm (kg/m³)",
               "水 (kg/m³)", "SP (kg/m³)", "f~cu~ 28 d (MPa)",
               "f~cu~ 试验日 (MPa)", "E (GPa)"],
    "rows": rows(2)[1:],
    "note": "注：FI、PC、FAM、SF、LWA、SP分别为钢纤维、水泥、粉煤灰微珠、硅灰、"
            "页岩陶粒与减水剂的用量，f~cu~为立方体抗压强度，E为弹性模量。",
    "size": 9,
}

# 表2-4 裂缝类型占比
TABLES["t03"] = {
    "caption": "表2-4 有效试件的裂缝类型占比",
    "header": ["试件编号", "整体张拉型占比 (%)", "峰值前张拉型占比 (%)",
               "峰值后张拉型占比 (%)"],
    "rows": rows(3)[1:],
    "note": "注：按JCMS-III B5706以RA = 0.014AF为分界线判别张拉型（I型）与"
            "剪切型（II型）事件。",
}

# 表2-5 特性参数（仅保留实测标定值）
_r = rows(4)[1:]
TABLES["t04"] = {
    "caption": "表2-5 三阶段黏结－滑移模型的特性参数",
    "header": ["试件编号", "G (MPa/mm)", "τ~u~ (MPa)", "τ~r~ (MPa)"],
    "rows": [[x[0], x[1], x[3], x[5]] for x in _r],
    "note": "注：G为界面刚度，τ~u~为黏结强度，τ~r~为残余黏结强度；"
            "峰值滑移按s~u~ = τ~u~/G计算，终止滑移s~r~取实测下降段终点。",
}

# 表3-1 轴压试件参数与试验结果（英文表头中文化 + 分组）
GROUPS = {
    "Bare inner aluminum tube": "裸内铝管试件（B系列）",
    "F-LUCFDAT without CFRP and outer aluminum tube":
        "无外管与CFRP的部分组合试件（I系列）",
    "F-LUCFDAT without inner aluminum tube":
        "无内管的部分组合试件（FO系列）",
    "F-LUCFDAT without CFRP confinement":
        "无CFRP约束的部分组合试件（D系列）",
    "F-LUCFDATs": "完整构件（FD系列）",
}
_r = rows(5)
_body = []
for x in _r[1:]:
    if is_group_row(x):
        _body.append(GROUPS.get(x[0], x[0]))
    else:
        _body.append(x)
TABLES["t05"] = {
    "caption": "表3-1 轴压试件参数与试验结果",
    "header": ["试件编号", "D~o~ (mm)", "D~i~ (mm)", "t~o~ (mm)", "t~i~ (mm)",
               "L (mm)", "f~cu~ (MPa)", "σ~0.2,o~ (MPa)", "σ~0.2,i~ (MPa)",
               "N~u~ (kN)", "ξ", "EA (kN/mm)", "DI"],
    "rows": _body,
    "note": "注：D~o~、D~i~分别为外管与内管的直径，t~o~、t~i~分别为外管与内管的壁厚，"
            "L为试件高度，f~cu~为立方体抗压强度，σ~0.2,o~、σ~0.2,i~分别为外管与内管的"
            "屈服强度，N~u~为极限荷载，ξ为约束系数，EA = 0.4N~u~/Δ~0.4~为轴向刚度"
            "（Δ~0.4~为40%极限荷载时的位移），DI = Δ~85%~/Δ~y~为延性指数"
            "（Δ~y~ = Δ~75%~/0.75）。",
    "size": 7.5,
}

# 表3-2 LUHPC 配合比与抗压强度
_r = rows(6)
TABLES["t06"] = {
    "caption": "表3-2 LUHPC配合比与抗压强度",
    "header": ["编号", "FI (kg/m³)", "PC (kg/m³)", "FAM (kg/m³)", "SF (kg/m³)",
               "LWA 0.6~1.18 mm (kg/m³)", "LWA 1.18~2.36 mm (kg/m³)",
               "水 (kg/m³)", "SP (kg/m³)", "f~cu~ 28 d (MPa)",
               "f~cu~ 试验日 (MPa)", "E (MPa)", "ρ (kg/m³)"],
    "rows": [x for x in _r if not is_group_row(x)][3:],
    "note": "注：FI、PC、FAM、SF、LWA、SP分别为钢纤维、水泥、粉煤灰微珠、硅灰、"
            "页岩陶粒与减水剂的用量，f~cu~为立方体抗压强度，E为弹性模量，"
            "ρ为表观密度。",
    "size": 8,
}

# 表3-3 铝合金拉伸力学性能
TABLES["t07"] = {
    "caption": "表3-3 铝合金拉伸力学性能",
    "header": ["牌号", "t~a~ (mm)", "E (GPa)", "σ~0.1~ (MPa)", "σ~0.2~ (MPa)",
               "σ~1.0~ (MPa)", "σ~u~ (MPa)", "δ (%)"],
    "rows": rows(7)[1:],
    "note": "注：t~a~为铝管实测壁厚，E为弹性模量，σ~0.1~、σ~0.2~、σ~1.0~分别为"
            "残余应变0.1%、0.2%、1.0%对应的强度，σ~u~为抗拉强度，δ为断后伸长率。",
}

# 表3-4 参数分析结果汇总
TABLES["t08"] = {
    "caption": "表3-4 参数分析结果汇总",
    "header": ["试件编号", "D~o~ (mm)", "D~i~ (mm)", "t~o~ (mm)", "t~i~ (mm)",
               "L (mm)", "f~c~′ (MPa)", "σ~0.2,o~ (MPa)", "σ~0.2,i~ (MPa)",
               "χ", "ξ", "n~f~", "N~u~ (kN)"],
    "rows": rows(8)[1:],
    "note": "注：基准试件取D~o~ = 150 mm、D~i~ = 100 mm、t~o~ = 6 mm、t~i~ = 5 mm、"
            "f~c~′ = 100 MPa、σ~0.2,o~ = 550 MPa、σ~0.2,i~ = 350 MPa、n~f~ = 3；"
            "H、Y、N、C、D系列分别变化空心率、外管屈服强度、CFRP层数、混凝土强度"
            "与外管直径。",
    "size": 7.5,
}

# 表4-1 约束条件
TABLES["t09"] = {
    "caption": "表4-1 设计框架的约束条件",
    "header": ["约束条件", "表达式", "依据"],
    "rows": [
        ["空心率", "0.30 ≤ χ ≤ 0.80", "文献[12,20,21]"],
        ["外管径厚比", "D~o~/t~o~ ≤ min[80(235/σ~0.2,o~), 60]", "文献[22,23]"],
        ["短柱限值", "L/D~o~ ≤ 4", "文献[20,21]"],
        ["铝混面积比", "α = (A~o~ + A~i~)/A~c~ ≤ 1", "几何构造"],
    ],
    "note": "注：χ为空心率，D~o~、t~o~分别为外管直径与壁厚，σ~0.2,o~为外管屈服应力，"
            "A~o~、A~i~、A~c~分别为外管、内管与核心混凝土的截面积。",
}

# 表4-2 超参数
TABLES["t10"] = {
    "caption": "表4-2 机器学习模型超参数的搜索范围与最优值",
    "header": ["模型", "超参数", "搜索范围", "最优值"],
    "rows": rows(10)[1:],
    "note": "",
}

# 表4-3 规范与既有公式
_r = rows(11)[1:]
TABLES["t11"] = {
    "caption": "表4-3 设计规范与既有公式及其适用范围",
    "header": ["设计规范 / 既有公式", "适用范围", "承载力表达式"],
    "rows": [[x[0], x[1], x[2]] for x in _r],
    "note": "注：ξ = A~o~σ~0.2,o~/(A~c~f~c~′)为约束系数，α~c~为夹层混凝土的强度提高系数，"
            "B、C为计算系数，η~c~、f~rp~、γ~o~、γ~i~、τ~o~、τ~i~、τ′分别为各模型的"
            "约束与强度折减系数，E~a~为铝管弹性模量。",
    "size": 7.5,
}

# 表4-4 配合比模型精度
TABLES["t12"] = {
    "caption": "表4-4 LUHPC配合比模型的6种模型精度对比",
    "header": ["模型", "训练集 R²", "训练集 MAPE (%)", "训练集 RMSE (MPa)",
               "验证集 R²", "验证集 MAPE (%)", "验证集 RMSE (MPa)",
               "测试集 R²", "测试集 MAPE (%)", "测试集 RMSE (MPa)"],
    "rows": rows(12)[1:],
    "note": "",
    "size": 8,
}

# 表4-5 三组配合比
TABLES["t13"] = {
    "caption": "表4-5 三组LUHPC配合比与实测力学性能",
    "header": ["配合比", "FI (kg/m³)", "CE (kg/m³)", "FA (kg/m³)", "SF (kg/m³)",
               "SA (kg/m³)", "WA (kg/m³)", "SP (kg/m³)", "f~c,exp~ (MPa)",
               "f~c,pred~ (MPa)", "偏差 (%)"],
    "rows": rows(13)[1:],
    "note": "注：FI、CE、FA、SF、SA、WA、SP分别为钢纤维、水泥、粉煤灰、硅灰、"
            "页岩陶粒、水与减水剂的用量，f~c,exp~与f~c,pred~分别为实测与预测的"
            "圆柱体抗压强度。",
    "size": 8,
}

# 表4-6 单价
_sym6 = ["c~a~", "c~a~", "c~a~", "c~f~", "c~e~", "c~ce~", "c~sf~", "c~fa~",
         "c~lwa~", "c~sp~", "c~fi~"]
_r = rows(14)[1:]
TABLES["t14"] = {
    "caption": "表4-6 组成材料的单价及其来源",
    "header": ["组成材料", "符号", "数值", "单位", "来源"],
    "rows": [[x[0], s] + x[2:] for x, s in zip(_r, _sym6)],
    "note": "注：c为单价，下标a、f、e、ce、sf、fa、lwa、sp、fi分别表示铝管、"
            "CFRP布、环氧胶粘剂、水泥、硅灰、粉煤灰微珠、页岩陶粒、减水剂与钢纤维。",
}

# 表4-7 排放因子
_sym7 = ["e~a~", "e~f~", "e~e~", "e~ce~", "e~sf~", "e~fa~", "e~lwa~", "e~w~", "e~sp~"]
_r = rows(15)[1:]
TABLES["t15"] = {
    "caption": "表4-7 组成材料的排放因子及其来源",
    "header": ["组成材料", "符号", "数值", "单位", "来源"],
    "rows": [[x[0], s] + x[2:] for x, s in zip(_r, _sym7)],
    "note": "注：e为排放因子，下标含义同表4-6，w表示水。",
}

# 表4-8 熵权
TABLES["t16"] = {
    "caption": "表4-8 各目标承载力下的熵权与折中解贴近度",
    "header": ["N~u,dem~ (kN)", "n", "W (kg) 熵权", "C (USD) 熵权",
               "ECO₂ (kgCO₂e) 熵权", "v~max~"],
    "rows": rows(16)[1:],
    "note": "注：n为前沿的非支配截面数，v~max~为该前沿的最大贴近度，"
            "N~u,dem~为目标（需求）承载力。",
    "size": 9,
}

# 表4-9 反向设计截面（合并管径与壁厚，13 列）
_r = rows(17)[1:]
_body = []
for x in _r:
    _body.append([
        x[0],
        "%s / %s" % (x[1], x[2]),
        x[3],
        "%s×%s" % (x[4], x[5]),
        "%s×%s" % (x[6], x[7]),
        x[8], x[9], x[10], x[11], x[12], x[13], x[14], x[15],
    ])
TABLES["t17"] = {
    "caption": "表4-9 反向设计返回的截面及其有限元复核",
    "header": ["N~u,dem~ (kN)", "牌号", "f~c~ (MPa)", "D~o~×t~o~ (mm)",
               "D~i~×t~i~ (mm)", "n~f~", "N~u,sur~ (kN)", "N~u,FE~ (kN)",
               "N~u,sur~/N~u,FE~", "W (kg)", "SS (kN/kg)", "C (USD)",
               "ECO₂ (kgCO₂e)"],
    "rows": _body,
    "note": "注：N~u,sur~为代理模型给出的承载力，N~u,FE~为有限元计算承载力，"
            "N~u,sur~/N~u,FE~大于1表示代理模型高估；W、SS、C、ECO₂分别为质量、"
            "比强度、材料成本与隐含碳。",
    "size": 7.5,
}

# 表4-10 与 AISC 对比
TABLES["t18"] = {
    "caption": "表4-10 折中截面与AISC 360-16设计截面的对比",
    "header": ["N~u,dem~ (kN)", "方案", "截面与材料", "N~u,design~ (kN)",
               "W (kg)", "C (USD)", "ECO₂ (kgCO₂e)"],
    "rows": [[c.replace("f= ", "f~c~= ").replace("n =", "n~f~ =") for c in r]
             for r in rows(18)[1:]],
    "note": "注：两条路线取自同一标准管系列。该规范不含CFRP的环向约束项，"
            "故其CFRP仅计入质量、成本与碳排。构件长度均为450 mm。",
    "size": 8,
}


def get(tid):
    return TABLES[tid]

"""文本度量：只用于排版与 lint 的溢出预警，不追求精确字宽。

近似规则（中文排版足够用）：
- 汉字 / 全角标点 ≈ 1.0 em
- 西文、数字、半角 ≈ 0.55 em
- 1 em = 字号 pt * 0.03528 cm
"""

import math

EM_CM = 0.03528


def text_em(s, size_pt):
    """字符串折算成 em 数。"""
    units = sum(1.0 if ord(ch) > 127 else 0.55 for ch in s)
    return units


def width_cm(s, size_pt):
    return text_em(s, size_pt) * size_pt * EM_CM


def lines(s, box_w_cm, size_pt, relax=0.94):
    """估算在给定宽度下的行数（relax 允许少量标点悬挂）。"""
    if not s:
        return 0
    return max(1, math.ceil(width_cm(s, size_pt) / (box_w_cm * relax)))


def height_cm(s, box_w_cm, size_pt, line_spacing=1.5):
    return lines(s, box_w_cm, size_pt) * size_pt * EM_CM * line_spacing * 1.02


def overflow(s, box, size_pt, line_spacing=1.5):
    """返回超出框高的行数（0 表示不溢出）。"""
    w, h = box[2], box[3]
    need = height_cm(s, w, size_pt, line_spacing)
    if need <= h + 0.03:      # 容差：cm 取整误差
        return 0
    per = size_pt * EM_CM * line_spacing * 1.02
    return max(1, round((need - h) / per))

"""
针对 Test drawing_3 风格的校准解析器

标注结构（用户说明 + 实测）：
- FAI 气球：文本 "FAI"，正下方 8pt 处是该尺寸编号（数字）
- SPC 气球：文本 "SPC"，正下方是 SPC 代号（1-2 个字母）
- FAI 与对应 SPC 气球同行并排（dx≈25）
- 尺寸值/公差位于气球附近：± 符号在 PDF 文本层丢失，
  需按 "值 + 较小数" 推断对称公差；带符号 +0.10/-0.00 为堆叠公差
"""

import re
import math

NUM = r"\d+(?:\.\d+)?"

TYPE_KEYWORDS = {
    "FLATNESS": "平面度", "STRAIGHTNESS": "直线度", "PROFILE": "轮廓度",
    "TP": "位置度", "PERPENDICULARITY": "垂直度", "RUNOUT": "跳动",
    "TRUE": "位置度", "POSITION": "位置度", "RADIUS": "半径",
    "DIAMETER": "直径", "CIRCULARITY": "圆度", "CYLINDRICITY": "圆柱度",
    "ANGULARITY": "倾斜度", "PARALLELISM": "平行度", "CONCENTRICITY": "同心度",
    "SYMMETRY": "对称度", "LOCAL": "局部", "POINTS": "点",
}
# 描述性几何词：可扫描整个候选窗口（通常单独成行做说明）
WINDOW_KEYWORDS = {
    "FLATNESS": "平面度", "STRAIGHTNESS": "直线度", "PROFILE": "轮廓度",
    "PERPENDICULARITY": "垂直度", "RUNOUT": "跳动", "CIRCULARITY": "圆度",
    "CYLINDRICITY": "圆柱度", "PARALLELISM": "平行度", "CONCENTRICITY": "同心度",
    "SYMMETRY": "对称度", "ANGULARITY": "倾斜度",
}
# 易泄漏的缩写：仅当出现在数值本行才认（避免邻近注释误判）
ROW_KEYWORDS = {"TP": "位置度", "POSITION": "位置度", "TRUE": "位置度"}

# 形位公差类型判定：按描述性标签短语的优先级（符号为矢量图形不可读，靠标签词）
# 每项 (短语列表, 类型)，从高到低匹配
GDT_LABEL_PRIORITY = [
    (["STRAIGHTNESS", "Z-HEIGHT", "Z HEIGHT", "LINE THROUGH", "BEST FIT"], "直线度"),
    (["FLATNESS", "TRACKPAD", "PALM FLAT", "PAD FLAT"], "平面度"),
    (["PROFILE", "SCOOP", "SPLINE", "SURFACE", "CONTOUR", "FINGER",
      "CIRCULARITY", "CYLINDRICITY", "RUNOUT", "PERPENDICULARITY",
      "PARALLELISM", "CONCENTRICITY", "SYMMETRY", "ANGULARITY",
      "PERIMETER", "EDGE"], "面轮廓度"),
    (["POSITION", "TRUE POSITION"], "位置度"),
]


class Tok:
    __slots__ = ("x", "y", "text", "x0", "y0", "x1", "y1")

    def __init__(self, x, y, text, x0=0, y0=0, x1=0, y1=0):
        self.x, self.y, self.text = x, y, text
        self.x0, self.y0, self.x1, self.y1 = x0, y0, x1, y1


def _tokens(page):
    return [Tok((w[0] + w[2]) / 2, (w[1] + w[3]) / 2, w[4], w[0], w[1], w[2], w[3])
            for w in page.get_text("words")]


def find_degree_loops(page):
    """角度符号 ° 在本类图纸里是矢量绘制的小闭合环（不在文本层）。
    返回所有候选环的 bbox 列表 [(x0,y0,x1,y1)]，仅取紧邻数值右上、尺寸很小的环。"""
    from collections import defaultdict
    segs = []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                p, q = it[1], it[2]
                segs.append((p.x, p.y, q.x, q.y))
            elif it[0] == "c":
                a, b, c, d = it[1], it[2], it[3], it[4]
                segs.append((a.x, a.y, b.x, b.y))
                segs.append((c.x, c.y, d.x, d.y))
    if not segs:
        return []

    def key(x, y):
        return (round(x * 3), round(y * 3))

    parent = {}

    def find(a):
        parent.setdefault(a, a)
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    for (x1, y1, x2, y2) in segs:
        ra, rb = find(key(x1, y1)), find(key(x2, y2))
        if ra != rb:
            parent[ra] = rb
    comp = defaultdict(list)
    for s in segs:
        comp[find(key(s[0], s[1]))].append(s)
    loops = []
    for lst in comp.values():
        xs, ys = [], []
        for (x1, y1, x2, y2) in lst:
            xs += [x1, x2]
            ys += [y1, y2]
        w, h = max(xs) - min(xs), max(ys) - min(ys)
        if 1.5 <= w <= 4.5 and 1.5 <= h <= 4.5 and len(lst) >= 4 and abs(w - h) < 1.5:
            loops.append((min(xs), min(ys), max(xs), max(ys)))
    return loops


def _deg_attached(tok, loops):
    """判断矢量角度环是否紧贴该数值 token 右上方（上标位置）。"""
    if not tok or not loops:
        return False
    th = tok.y1 - tok.y0
    for (lx0, ly0, lx1, ly1) in loops:
        gap = lx0 - tok.x1
        cy = (ly0 + ly1) / 2
        if -2 <= gap <= 4 and (tok.y0 - 3) <= cy <= (tok.y0 + 0.6 * th + 2):
            return True
    return False


def find_balloons(toks):
    """返回 FAI 气球 [(x,y,编号)] 与 SPC 气球 [(x,y,代号)]"""
    fai, spc = [], []
    for t in toks:
        if t.text == "FAI":
            below = [v for v in toks if abs(v.x - t.x) < 8 and 3 < v.y - t.y < 15 and re.fullmatch(r"\d{1,4}", v.text)]
            if below:
                fai.append((t.x, t.y, below[0].text))
        elif t.text == "SPC":
            below = [v for v in toks if abs(v.x - t.x) < 10 and 3 < v.y - t.y < 15 and re.fullmatch(r"[A-Za-z]{1,2}", v.text)]
            if below:
                spc.append((t.x, t.y, below[0].text))
    return fai, spc


def _excluded_positions(toks, fai, spc):
    """气球本身的词、编号、代号 → 从候选尺寸 token 中剔除"""
    excl = set()
    for t in toks:
        if t.text in ("FAI", "SPC"):
            excl.add((round(t.x, 1), round(t.y, 1)))
    for x, y, _ in fai + spc:
        excl.add((round(x, 1), round(y, 1)))
        # 编号/代号在正下方
        for t in toks:
            if abs(t.x - x) < 10 and 3 < t.y - y < 15:
                excl.add((round(t.x, 1), round(t.y, 1)))
    return excl


def _parse_row(tokens, cx, cy, loops=None):
    """把一行 token 解析为 (值, 上偏差, 下偏差, 类型, 原文)。tokens 按 x 排序。"""
    raw = " ".join(t.text for t in tokens)

    # 角度：数值带 °（可能附着或独立成 token）
    deg = None
    for idx, t in enumerate(tokens):
        m = re.fullmatch(rf"({NUM})[°˚]", t.text)
        if m:
            deg = m.group(1)
            break
        if t.text in ("°", "˚") and idx > 0:
            if re.fullmatch(NUM, tokens[idx - 1].text):
                deg = tokens[idx - 1].text
                break
    if deg is not None:
        # 角度公差：±x° 或 +x/-y
        up = low = None
        for t in tokens:
            m = re.fullmatch(rf"[+](\s*{NUM})[°˚]?", t.text)
            if m:
                up = "+" + m.group(1).strip()
            m = re.fullmatch(rf"[-](\s*{NUM})[°˚]?", t.text)
            if m:
                low = "-" + m.group(1).strip()
        return {
            "尺寸值": deg + "°", "上偏差": up or "", "下偏差": low or "",
            "类型": "角度", "公差": (f"{up}/{low}" if (up and low) else (up or "—")),
            "原文": raw,
        }

    nums = []      # (x, y, text) 无符号数
    up = low = None
    count = ""
    typ = "线性尺寸"
    prefix = ""

    for t in tokens:
        txt = t.text
        if txt in ("R",):  # 半径前缀
            prefix = "R"
            typ = "半径"
            continue
        # 数值+单位粘连，如 0.50MM
        m = re.fullmatch(rf"({NUM})(MM|mm|IN|in)?", txt)
        if m and m.group(2):
            nums.append((t.x, t.y, m.group(1), t))
            continue
        if re.fullmatch(r"[A-Za-z]+", txt):
            kw = TYPE_KEYWORDS.get(txt.upper())
            if kw:
                typ = kw
            continue
        if re.fullmatch(rf"(\d{{1,2}})[Xx×]", txt):  # 2X / 2x / 3×
            count = txt.upper()
            continue
        m = re.fullmatch(rf"\+\s*{NUM}", txt)
        if m:
            v = txt[1:].replace(" ", "")
            if abs(float(v)) < 1.0:
                up = "+" + v
                continue
            # 大值：像坐标尺寸或带正号的 nominal → 归入数值候选（丢 + 号）
            nums.append((t.x, t.y, v, t))
            continue
        m = re.fullmatch(rf"[-−]\s*{NUM}", txt)
        if m:
            v = txt[1:].replace(" ", "")
            if abs(float(v)) < 1.0:
                low = "-" + v
                continue
            # 大值负号：多为坐标尺寸(Z向等) → 归入数值候选（保留负号）
            nums.append((t.x, t.y, "-" + v, t))
            continue
        m = re.fullmatch(NUM, txt)
        if m:
            nums.append((t.x, t.y, txt, t))

    if not nums:
        # 行内只有带符号数（如 -22.60 / -24.10 坐标尺寸）：取离气球最近者作值
        signed = [t for t in tokens if re.fullmatch(rf"[+\-]{NUM}", t.text)]
        if not signed:
            return None
        value = min(signed, key=lambda t: abs(t.x - cx) + abs(t.y - cy) * 0.3).text
        up = low = None
        return {
            "尺寸值": value, "上偏差": "", "下偏差": "", "类型": "线性尺寸",
            "公差": "—", "原文": raw,
        }

    value = nums[-1][2] if len(nums) == 1 else None
    value_tok = nums[-1][3] if len(nums) == 1 else None
    tol = None
    # 数量只认显式 nX 前缀（已在上面的 2X token 分支收集）；
    # 独立整数是注释引用编号（方框 1~100），不作数量也不作尺寸值
    if len(nums) >= 2:
        decs = [n for n in nums if "." in n[2]]
        ints = [n for n in nums if "." not in n[2]]
        if decs:
            nums = decs
        # 全为整数且只有一个：可能本身是尺寸（如齿轮齿数），保留
        elif len(ints) == 1:
            nums = ints

    # 角度：带 ° 的数
    for t in tokens:
        m = re.fullmatch(rf"({NUM})[°˚]", t.text)
        if m:
            return {
                "尺寸值": m.group(1) + "°", "上偏差": "", "下偏差": "",
                "类型": "角度", "公差": "—", "原文": raw,
            }

    if len(nums) >= 2:
        v, t2 = nums[-2], nums[-1]
        # 同行相邻两数且后者更小：值为前者，后者为对称公差（± 符号丢失）
        if abs(v[1] - t2[1]) < 8 and 0 < t2[0] - v[0] < 90 and abs(float(t2[2])) < abs(float(v[2])) and abs(float(t2[2])) < 1.0:
            value, tol, value_tok = v[2], t2[2].lstrip("+-"), v[3]
        elif not (up or low) and all("." in n[2] for n in nums) \
                and any(abs(float(n[2])) >= 1.0 for n in nums) and any(abs(float(n[2])) < 1.0 for n in nums):
            # 表格版式：同排"大数=尺寸值, 小数(<1.0)=公差(±丢失或上下堆叠同值)"，
            # 公差通常紧邻气球；取绝对值最大者为 Nominal，取绝对值最小(近气球)者为对称公差。
            bigs = [n for n in nums if abs(float(n[2])) >= 1.0]
            smalls = [n for n in nums if abs(float(n[2])) < 1.0]
            v = max(bigs, key=lambda n: abs(float(n[2])))
            s = min(smalls, key=lambda n: (abs(float(n[2])), abs(n[0] - cx)))
            value, value_tok, tol = v[2], v[3], s[2].lstrip("+-")
        else:
            # 同行多值：
            #  a) 竖排坐标（值在气球正下方/紧邻，最近值 |dx|<120）→ 取离气球 x 最近的
            #  b) 表格行（值远居气球左侧）→ 取最左小数（数据列在最左）
            decs = [n for n in nums if "." in n[2]]
            if not decs:
                pick = min(nums, key=lambda n: abs(n[0] - cx))
            else:
                nearest = min(decs, key=lambda n: abs(n[0] - cx))
                pick = nearest if abs(nearest[0] - cx) < 120 else decs[0]
            value, value_tok = pick[2], pick[3]
    elif len(nums) == 1:
        value, value_tok = nums[0][2], nums[0][3]

    if value is None:
        return None

    # 矢量角度符号：° 为紧邻数值右上的小闭合环（文本层无该字符）
    if typ != "角度" and _deg_attached(value_tok, loops):
        typ = "角度"

    if up is None and low is None and tol is not None:
        up, low = "+" + tol, "-" + tol

    if prefix:
        value = prefix + value
    if typ == "角度" and not value.endswith("°"):
        value = value + "°"
    disp = count + " " if count else ""
    rec = {
        "尺寸值": disp + value,
        "上偏差": up or "",
        "下偏差": low or "",
        "类型": typ,
        "公差": (f"{up}/{low}" if (up and low) else (up or low or "—")),
        "原文": raw,
    }
    return rec


def parse_apple_style(page, pno):
    """一个页面：FAI 气球驱动解析"""
    toks = _tokens(page)
    fai, spc = find_balloons(toks)
    excl = _excluded_positions(toks, fai, spc)
    loops = find_degree_loops(page)

    # SPC → 就近 FAI 配对（同 y，dx<60）
    spc_of_fai = {}
    used_spc = set()
    for sx, sy, code in spc:
        best = None
        for i, (fx, fy, _) in enumerate(fai):
            if abs(fy - sy) < 8 and abs(fx - sx) < 60:
                if best is None or abs(fx - sx) < abs(fai[best][0] - sx):
                    best = i
        if best is not None:
            spc_of_fai.setdefault(best, code)
            used_spc.add((sx, sy, code))

    # token 归属：右侧扩展窗口内不允许有其它 FAI 气球横在 token 与本气球之间
    def _blocked(t):
        # 同排（|dy|<12，真正遮挡）且横在 token 与本气球之间的气球 → token 属于它
        for j, (fx, fy, _) in enumerate(fai):
            if j == i:
                continue
            if abs(fy - t.y) < 12 and t.x < fx < bx:
                return True
        return False

    records = []
    for i, (bx, by, bid) in enumerate(fai):
        # 候选 token 窗口：右 200，左 330，上 70，下 110
        cand = [t for t in toks
                if (round(t.x, 1), round(t.y, 1)) not in excl
                and bx - 330 < t.x < bx + 200 and by - 70 < t.y < by + 110
                and t.text not in ("FAI", "SPC")
                and not _blocked(t)]
        if not cand:
            records.append({
                "FAI编号": bid, "SPC编号": spc_of_fai.get(i, ""), "尺寸值": "",
                "上偏差": "", "下偏差": "", "类型": "", "公差": "",
                "原文": "（附近未找到数值）", "页": pno, "X": round(bx), "Y": round(by),
            })
            continue
        # 按 y 聚成行（链式合并：dy<10 且横向接近才并，避免跨列大行/坐标表误并）
        cand.sort(key=lambda t: t.y)
        rows = []
        for t in cand:
            if rows and t.y - rows[-1][-1].y < 10 and t.x - rows[-1][-1].x < 130:
                rows[-1].append(t)
            else:
                rows.append([t])
        best_row, best_score = None, None
        for row in rows:
            row.sort(key=lambda t: t.x)
            if not any(re.fullmatch(rf"[+\-]?{NUM}(MM|mm|IN|in)?[°˚]?", t.text) for t in row):
                continue  # 无数字的行（区域标签等）不算
            dy = abs(sum(t.y for t in row) / len(row) - by)
            decs = sum(1 for t in row if re.fullmatch(rf"[+\-]?\d+\.\d+", t.text))
            datums = len({t.text for t in row if re.fullmatch(r"[A-Z]{1,2}", t.text)
                          and t.text not in ("MM", "IN", "X", "R")})
            # 邻近度主导；含小数(真实尺寸)与含基准字母(框格)仅作轻微加权，避免压过距离抢邻居行
            score = dy - decs * 25 - datums * 8
            if best_score is None or score < best_score:
                best_score, best_row = score, row
        rec = _parse_row(best_row, bx, by, loops) if best_row else None
        # 堆叠列救援：经典标注 "上公差 / 尺寸 / 下公差" 同列竖排。
        # 若选中行只有公差(无 |值|>=1.0 的小数)，向同列上下补足 nominal 后重解析。
        if best_row:
            def _has_big(row):
                return any(re.fullmatch(rf"[+\-]?\d+\.\d+", t.text)
                           and abs(float(t.text.lstrip("+-"))) >= 1.0 for t in row)
            if not _has_big(best_row):
                # 竖排(从下到上)版式：气球所在列自上而下为 "气球号 / 公差 / 尺寸值"。
                # 沿气球正下方同列取 |值|>=1.0 的最大小数=Nominal，紧邻气球的小数=对称±公差。
                col = [t for t in toks
                       if abs(t.x - bx) < 25 and (by - 20) < t.y < (by + 170)
                       and re.fullmatch(rf"[+\-]?\d+\.\d+", t.text)
                       and (round(t.x, 1), round(t.y, 1)) not in excl]
                bigs = [t for t in col if abs(float(t.text.lstrip("+-"))) >= 1.0]
                if bigs:
                    nom = max(bigs, key=lambda t: abs(float(t.text.lstrip("+-"))))
                    smalls = [t for t in col if abs(float(t.text.lstrip("+-"))) < 1.0]
                    tol_t = min(smalls, key=lambda t: abs(t.y - by)) if smalls else None
                    tv = tol_t.text.lstrip("+-") if tol_t else None
                    rec = {
                        "尺寸值": nom.text,
                        "上偏差": ("+" + tv) if tv else "",
                        "下偏差": ("-" + tv) if tv else "",
                        "类型": "",
                        "公差": (("+" + tv + "/-" + tv) if tv else ""),
                        "原文": nom.text + (" " + tol_t.text if tol_t else ""),
                    }
                    best_row = [nom] + ([tol_t] if tol_t else [])
        if rec is None:
            rec = {"尺寸值": "", "上偏差": "", "下偏差": "", "类型": "",
                   "公差": "", "原文": " ".join(t.text for t in best_row or [])}
        # Issue1：坐标/表格行里的尺寸值已识别，但 ± 公差竖排在气球同列(上或下)，补齐对称公差。
        if rec["尺寸值"] and not rec["上偏差"] and not rec["下偏差"]:
            _mmain = re.search(r"\d+\.?\d*", rec["尺寸值"].replace("⌀", "").replace("Ø", ""))
            if _mmain and abs(float(_mmain.group())) >= 1.0:  # 仅对 >=1.0 的尺寸值补齐
                coltol = [t for t in toks
                          if abs(t.x - bx) < 10
                          and re.fullmatch(rf"[+\-]?\d+\.\d+", t.text)
                          and 0 < abs(float(t.text.lstrip("+-"))) < 1.0
                          and (by - 140) < t.y < (by + 150)
                          and (round(t.x, 1), round(t.y, 1)) not in excl]
                if coltol:
                    tt = min(coltol, key=lambda t: abs(t.y - by)).text.lstrip("+-")
                    rec["上偏差"] = "+" + tt
                    rec["下偏差"] = "-" + tt
                    rec["公差"] = "+" + tt + "/-" + tt
        if rec["尺寸值"] and rec["类型"] in ("线性尺寸", ""):
            # 形位公差带值通常 ≤1.0；主值(剥离数量前缀后)>1.0 视为尺寸值，不做形位判定
            _main = re.sub(r"^\s*\d+\s*[X×]\s*", "", rec["尺寸值"])
            _mn = re.search(r"\d+\.?\d*", _main.replace("⌀", "").replace("Ø", ""))
            _is_tol_magnitude = _mn is not None and float(_mn.group()) <= 1.0
            # 形位公差类型：符号为矢量图形不可读，按候选窗口内的描述性标签短语优先级判定
            cand_text = " " + " ".join(t.text.upper() for t in cand) + " "
            # 按从左到右顺序取本行基准字母，作为参考基准 Datum
            # 只认单字母 A–Z（排除常见的几何标记 X/R），避免把 OR/BY/AT/PTS 等正文单词误当作基准
            _NON_DATUM_LETTER = {"X", "R", "M", "S"}  # M/S 常见于标注（MM/PTS 等词首），本图纸未见其作基准
            datums = [t.text for t in sorted((best_row or []), key=lambda t: t.x)
                      if re.fullmatch(r"[A-Z]", t.text) and t.text not in _NON_DATUM_LETTER]
            gdt = None
            if _is_tol_magnitude:
                for phrases, typ in GDT_LABEL_PRIORITY:
                    if any(p in cand_text for p in phrases):
                        gdt = typ
                        break
                # 无标签：本行含基准字母 → 形位公差
                #   两互异 <=1.0 小数 = 复合公差 → 位置度
                #   单值 → 轮廓度 (符合 FAI 71/72/96-101 视觉识别)
                if not gdt and datums and not rec["尺寸值"].startswith("-"):
                    vals = {t.text for t in (best_row or [])
                            if re.fullmatch(rf"[+\-]?\d+\.\d+", t.text)
                            and abs(float(t.text.lstrip("+-"))) <= 1.0}
                    gdt = "位置度" if len(vals) >= 2 else "轮廓度"
            if gdt:
                rec["类型"] = gdt
                rec["参考基准"] = "".join(datums)
                if gdt == "位置度":
                    base = re.sub(r"^\d+X\s+", "", rec["尺寸值"])
                    rec["尺寸值"] = "⌀" + base.replace("⌀", "")
                # 框格数值本身就是公差，先前误抓为 ± 的次要小数清除
                if _is_tol_magnitude:
                    rec["上偏差"] = ""
                    rec["下偏差"] = ""
                    rec["公差"] = rec["尺寸值"]
        if rec["尺寸值"] and not rec["类型"]:
            rec["类型"] = "线性尺寸"
        rec.setdefault("参考基准", "")
        rec.update({
            "FAI编号": bid, "SPC编号": spc_of_fai.get(i, ""),
            "页": pno, "X": round(bx), "Y": round(by),
        })
        records.append(rec)
    return records, len(fai), len(spc)

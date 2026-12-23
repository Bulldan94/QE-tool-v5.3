"""
尺寸提取核心引擎
- 矢量 PDF：用 PyMuPDF 提取带坐标的文本，按空间聚类成标注块，再用正则解析
- 扫描 PDF：文字层几乎为空时判定为扫描件，返回提示（OCR 路线见 README）
"""

import re
import math

try:
    import pymupdf
except ImportError:  # 兼容旧导入名
    import fitz as pymupdf

# ---------------- 正则模式 ----------------

NUM = r"[+-]?\d+(?:\.\d+)?"

# 对称公差: 20±0.05 （只认 ± 符号，避免抢走 +0.1/-0.05 型）
RE_SYM = re.compile(rf"(?P<val>{NUM})\s*[±]\s*(?P<tol>{NUM})")
# 上下偏差: 30 +0.1 / -0.05 (两个堆叠数字在矢量PDF中常表现为相邻文本)
RE_LIMIT_PAIR = re.compile(rf"(?P<val>{NUM})\s*[(\[]?\s*(?P<up>[+]\s*{NUM})\s*[/;|]?\s*(?P<low>[-]\s*{NUM})\s*[)\]]?")
# 配合公差: ⌀20 H7 / ⌀20H7/g6 / 20 H7/g6
RE_FIT = re.compile(rf"(?:[⌀ØøD]|R|R)?\s*(?P<val>{NUM})\s*(?P<fit>[HhXxYyZzPpMmKkJjGgNnSsTtUuVvAaBbCcDdEeFf]\d{{1,2}}(?:/[a-hA-HnN]\d{{1,2}})?)")
# 括号参考尺寸: (50)
RE_REF = re.compile(rf"^\(\s*(?P<val>{NUM})\s*\)$")
# 直径: ⌀50 / Ø50 / R25
RE_DIA = re.compile(rf"^[⌀Øø]\s*(?P<val>{NUM})$")
RE_RADIUS = re.compile(rf"^[Rr]\s*(?P<val>{NUM})$")
# 角度: 45°
RE_ANGLE = re.compile(rf"^(?P<val>{NUM})\s*[°˚]$")
# 公差代号+偏差组合: ⌀50 +0.039/+0.014
RE_DIA_LIMIT = re.compile(rf"^[⌀Øø]\s*(?P<val>{NUM})\s+(?P<up>[+]\s*{NUM})(?:\s*[/;/|]\s*(?P<low>[-+]\s*{NUM}))?$")
# GD&T 特征控制框: 位置度⌖、平面度、垂直度等，框格在矢量PDF里常见为 |⌖|⌀0.1|A|B|
RE_GDT = re.compile(
    r"[\|丨]?[⌖⏥⌭⏢⏓⏔⏥⊥∠◎⌒]+[^\w\s]*"
    rf"(?:(⌀)?\s*({NUM})\s*(?:({NUM})?)?[^|]{{0,20}})(?:\|([\w\d ]+))?"
)

GD_T_SYMBOLS = {
    "⌖": "位置度", "⊥": "垂直度", "∠": "倾斜度", "◎": "同心度", "⌭": "圆柱度",
    "⏥": "平面度", "⏢": "平行度", "⏓": "圆度", "⏔": "直线度", "⌒": "面轮廓度",
    "⏡": "全跳动", "⏠": "圆跳动", "○": "圆度",
}

# 尺寸编号: 工程图常见 balloon 标注，如 (3) 圆圈数字或单独的编号 10. 20. 30.
RE_BALLOON = re.compile(rf"^(?:\(?(?P<id>\d{{1,3}})\)?|(?P<id2>\d{{1,3}})\.)$")


# ---------------- 文本聚类 ----------------

class Word:
    __slots__ = ("x", "y", "text")

    def __init__(self, x, y, text):
        self.x, self.y, self.text = x, y, text

    def __repr__(self):
        return f"<{self.text}@({self.x:.0f},{self.y:.0f})>"


def extract_words(page):
    """提取单词及坐标（y 取中线，PDF坐标系自上而下）"""
    words = []
    for w in page.get_text("words"):  # x0,y0,x1,y1,text,...
        x0, y0, x1, y1, text = w[:5]
        if text.strip():
            words.append(Word((x0 + x1) / 2, (y0 + y1) / 2, text))
    return words


def cluster_words(words, x_tol=48, y_tol=4.5):
    """按空间邻近聚类：同行且横向距离近的归为一个标注块"""
    lines = {}
    for w in words:
        key = round(w.y / 6)  # 行分组
        lines.setdefault(key, []).append(w)
    clusters = []
    for key in sorted(lines):
        ws = sorted(lines[key], key=lambda w: w.x)
        cur = [ws[0]]
        for w in ws[1:]:
            if w.x - cur[-1].x <= x_tol and abs(w.y - cur[-1].y) <= y_tol:
                cur.append(w)
            else:
                clusters.append(cur)
                cur = [w]
        clusters.append(cur)
    return clusters


def cluster_text(c):
    return " ".join(w.text for w in c).strip()


# ---------------- 单个标注块解析 ----------------

def parse_block(text, x, y, page_no):
    """把一个文本块解析为尺寸记录；返回 dict 或 None"""
    raw = text.replace("\u2009", " ")
    # 符号归一化：部分字体把 ⌀ 提取成 ·（出现在任意位置）
    raw = re.sub(r"[·・•∘](?=\d)", "⌀", raw)
    # 剥离前导编号（气球序号），如 "2 ⌀30" → 编号2 + "⌀30"（后随符号/数字，不能是 +-，避免吞掉堆叠公差）
    balloon = ""
    m = re.match(r"^(\d{1,3})\s+(?=[⌀ØøRrMm(\d])", raw)
    if m:
        balloon = m.group(1)
        raw = raw[m.end():]
    rec = {
        "编号": balloon, "尺寸值": "", "上偏差": "", "下偏差": "",
        "类型": "线性尺寸", "公差": "—", "原文": raw, "页": page_no,
        "X": round(x), "Y": round(y), "置信度": "高",
    }

    # GD&T 特征控制框：形如 ⌖|⌀0.1|A|B|（符号可能被字体替换成其它字符）
    if "|" in raw or "丨" in raw:
        parts = [p.strip() for p in re.split(r"[|丨]", raw) if p.strip()]
        if len(parts) >= 2:
            sym = parts[0]
            # 第一个含数字的部分是公差带
            zone = next((p for p in parts[1:] if re.search(rf"\d", p)), "")
            datums = [p for p in parts[2:] if re.fullmatch(r"[A-Z]", p)]
            dia = "⌀" if "⌀" in zone or "Ø" in zone else ""
            m = re.search(rf"(?<![A-Za-z])({NUM})", zone)
            name = GD_T_SYMBOLS.get(sym, "形位公差")
            rec["类型"] = name
            if m:
                rec["尺寸值"] = dia + m.group(1)
                rec["公差"] = "形位公差带" + (" 基准:" + ",".join(datums) if datums else "")
                return rec
            # 修饰符如 ⌀0.1(M) 场景已含数字，走不到这里
            return None

    # 螺纹: M8 / M10×1.5
    m = re.match(r"^[Mm]\s*(\d+(?:\.\d+)?)(?:\s*[xX×]\s*(\d+(?:\.\d+)?))?$", raw)
    if m:
        rec["尺寸值"] = f"M{m.group(1)}" + (f"×{m.group(2)}" if m.group(2) else "")
        rec["类型"] = "螺纹"
        return rec

    # 堆叠上下偏差（先于±判断，避免误抢）
    m = RE_DIA_LIMIT.match(raw)
    if m:
        rec["尺寸值"] = "⌀" + m.group("val")
        rec["上偏差"] = m.group("up").replace(" ", "")
        rec["下偏差"] = (m.group("low") or "").replace(" ", "")
        rec["公差"] = f"{rec['上偏差']}/{rec['下偏差']}" if rec["下偏差"] else rec["上偏差"]
        rec["类型"] = "直径"
        return _finish(rec, raw)

    m = RE_LIMIT_PAIR.search(raw)
    if m:
        rec["尺寸值"] = m.group("val")
        rec["上偏差"] = m.group("up").replace(" ", "")
        rec["下偏差"] = m.group("low").replace(" ", "")
        rec["公差"] = f"{rec['上偏差']}/{rec['下偏差']}"
        return _finish(rec, raw)

    # 对称公差
    m = RE_SYM.search(raw)
    if m:
        rec["尺寸值"] = m.group("val")
        rec["上偏差"] = "+" + m.group("tol")
        rec["下偏差"] = "-" + m.group("tol")
        rec["公差"] = "±" + m.group("tol")
        return _finish(rec, raw)

    # 配合公差
    m = RE_FIT.match(raw)
    if m and re.search(r"[A-Za-z]\d", m.group("fit") or ""):
        rec["尺寸值"] = ("⌀" if raw[:1] in "⌀Øø" else "") + m.group("val")
        rec["公差"] = m.group("fit")
        rec["类型"] = "配合公差"
        return _finish(rec, raw)

    # 参考尺寸 (50)
    m = RE_REF.match(raw)
    if m:
        rec["尺寸值"] = m.group("val")
        rec["类型"] = "参考尺寸"
        rec["公差"] = "参考"
        return _finish(rec, raw)

    # 角度
    m = RE_ANGLE.match(raw)
    if m:
        rec["尺寸值"] = m.group("val") + "°"
        rec["类型"] = "角度"
        rec["公差"] = "—"
        return _finish(rec, raw)

    # 直径
    m = RE_DIA.match(raw)
    if m:
        rec["尺寸值"] = "⌀" + m.group("val")
        rec["类型"] = "直径"
        return _finish(rec, raw)

    # 半径
    m = RE_RADIUS.match(raw)
    if m:
        rec["尺寸值"] = "R" + m.group("val")
        rec["类型"] = "半径"
        return _finish(rec, raw)

    # 纯数字尺寸
    m = re.match(rf"^({NUM})$", raw)
    if m:
        rec["尺寸值"] = m.group(1)
        return _finish(rec, raw)

    return None  # 不是尺寸标注


def _finish(rec, raw):
    # 前缀直径/半径符号
    if raw[:1] in "⌀Øø" and not rec["尺寸值"].startswith("⌀"):
        rec["尺寸值"] = "⌀" + rec["尺寸值"]
        rec["类型"] = "直径"
    if raw[:1] in "Rr" and not rec["尺寸值"].startswith("R") and rec["类型"] == "线性尺寸":
        rec["尺寸值"] = "R" + rec["尺寸值"]
        rec["类型"] = "半径"
    # M 螺纹: M8
    m = re.match(r"^[Mm]\s*(\d+(?:\.\d+)?)(?:\s*[xX×]\s*(\d+))?", raw)
    if m:
        rec["尺寸值"] = f"M{m.group(1)}"
        if m.group(2):
            rec["尺寸值"] += f"×{m.group(2)}"
        rec["类型"] = "螺纹"
    # 编号（气球序号），如 "3:" 或行首 "4 " —— 由调用方在聚类后处理
    return rec


def assign_ids(records, page_words):
    """
    尺寸编号：优先用文本里自带的编号（气球序号 / "N⌀30" 前缀），
    其余按出现顺序补序号，且避免与已用编号冲突。
    """
    used = set(r["编号"] for r, _ in records if r.get("编号"))
    for rec, cluster in records:
        if rec.get("编号"):
            continue
        for w in cluster:
            m = RE_BALLOON.match(w.text)
            if m:
                bid = m.group("id") or m.group("id2")
                if bid and bid not in used and bid != rec.get("尺寸值", "").replace("⌀", "").replace("R", "").replace("°", ""):
                    rec["编号"] = bid
                    used.add(bid)
                    break
    n = 0
    for rec, _ in records:
        if not rec["编号"]:
            n += 1
            while str(n) in used:
                n += 1
            rec["编号"] = str(n)
            used.add(str(n))


# ---------------- PDF 主流程 ----------------

def detect_zones(page):
    """检测分区网格：横区数字1-8（顶部/底部）、竖区字母A-H（左侧/右侧）。
    同一标记在多个边缘出现时取中心平均，提高定位鲁棒性。
    返回 (hzones:{num:x中心}, vzones:{letter:y中心})；标记不足则按页面均分兜底。"""
    W, H = page.rect.width, page.rect.height
    hnum, vlet = {}, {}
    for w in page.get_text("words"):
        x0, y0, x1, y1, t = w[:5]
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        if (y0 < 45 or y1 > H - 45) and t.isdigit() and len(t) == 1 and "1" <= t <= "8":
            hnum.setdefault(int(t), []).append(cx)
        if (x0 < 45 or x1 > W - 45) and len(t) == 1 and t.isalpha() and t.upper() in "ABCDEFGH":
            vlet.setdefault(t.upper(), []).append(cy)
    hzones = {n: sum(v) / len(v) for n, v in hnum.items()}
    vzones = {L: sum(v) / len(v) for L, v in vlet.items()}
    if len(hzones) < 4:  # 兜底：均分 8 列，zone1 在右
        hzones = {n: W - (n - 0.5) * W / 8 for n in range(1, 9)}
    if len(vzones) < 4:  # 兜底：均分 8 行，A 在下
        vzones = {chr(ord("A") + i): H - (i + 0.5) * H / 8 for i in range(8)}
    return hzones, vzones


def zone_label(hzones, vzones, x, y):
    """按坐标返回 竖区字母+横区数字，如 A2"""
    if not hzones or not vzones:
        return ""
    hn = min(hzones, key=lambda n: abs(hzones[n] - x))
    vl = min(vzones, key=lambda L: abs(vzones[L] - y))
    return f"{vl}{hn}"


def is_scanned(page):
    words = page.get_text("words")
    images = page.get_images(full=True)
    # 有图但文字少于阈值 → 判定扫描件
    return len(images) >= 1 and len(words) < 15


def parse_pdf(path):
    """解析整个 PDF，返回 (records, 每页模式信息)。自动检测 FAI/SPC 气球图纸风格。"""
    doc = pymupdf.open(path)
    # 预扫描：任一页含 FAI/SPC 气球 → 全文档按气球图纸解析（注释页不产出记录）
    word_sets = [[w[4] for w in p.get_text("words")] for p in doc]
    apple_mode = any("FAI" in ws or "SPC" in ws for ws in word_sets)
    records = []
    page_info = []
    for pno, page in enumerate(doc, 1):
        hz, vz = detect_zones(page)
        if apple_mode:
            from apple_style import parse_apple_style
            recs, nf, ns = parse_apple_style(page, pno)
            for r in recs:
                r["编号"] = r.pop("FAI编号")
                r["位置"] = zone_label(hz, vz, r.get("X", 0), r.get("Y", 0))
                r.setdefault("尺寸描述", "")
            records.extend((r, None) for r in recs)
            page_info.append({"页": pno, "模式": f"FAI气球({nf})/SPC({ns})" if nf else "无气球(注释页)"})
            continue
        scanned = is_scanned(page)
        page_info.append({"页": pno, "模式": "扫描件(需OCR)" if scanned else "矢量文本"})
        if scanned:
            continue
        words = extract_words(page)
        if not words:
            page_info[-1]["模式"] = "无文本(可能为扫描件)"
            continue
        for cluster in cluster_words(words):
            text = cluster_text(cluster)
            x = sum(w.x for w in cluster) / len(cluster)
            y = sum(w.y for w in cluster) / len(cluster)
            rec = parse_block(text, x, y, pno)
            if rec:
                rec["位置"] = zone_label(hz, vz, x, y)
                rec.setdefault("尺寸描述", "")
                records.append((rec, cluster))
    assign_ids(records, None)
    return [r for r, _ in records], page_info


def ocr_needed(page_info):
    return any("扫描" in p["模式"] or "无文本" in p["模式"] for p in page_info)

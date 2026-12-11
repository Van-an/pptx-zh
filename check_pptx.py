# -*- coding: utf-8 -*-
"""中文汇报 PPT 交付前自检：十项打分。

用法：python check_pptx.py deck_A.pptx deck_B.pptx
"""
import json, os, sys
from pptx import Presentation

def theme_colors(path):
    """从 ppt/theme/theme1.xml 里把强调色真实色值读出来。"""
    import re, zipfile
    m = {}
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if n.startswith("ppt/theme/theme")]
            if not names:
                return m
            x = z.read(names[0]).decode("utf-8", "ignore")
        for key, val in re.findall(r'<a:(accent\d|dk\d|lt\d)>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', x):
            m[key] = val.upper()
        for key, val in re.findall(r'<a:(accent\d|dk\d|lt\d)>\s*<a:sysClr[^>]*lastClr="([0-9A-Fa-f]{6})"', x):
            m.setdefault(key, val.upper())
    except Exception:
        pass
    return m


def slide_colors(path):
    """统计整份文件里出现过的真实色值（解析主题色），排除纯白纯黑。"""
    import re, zipfile
    th = theme_colors(path)
    found = set()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not (n.startswith("ppt/slides/slide") and n.endswith(".xml")):
                continue
            x = z.read(n).decode("utf-8", "ignore")
            found.update(c.upper() for c in re.findall(r'srgbClr val="([0-9A-Fa-f]{6})"', x))
            for key in re.findall(r'schemeClr val="(\w+)"', x):
                if key in th:
                    found.add(th[key])
    return {c for c in found if c not in ("FFFFFF", "000000", "333333")}


DECIDE = ("决策", "拍板", "下一步", "建议", "要什么", "计划", "请批示")


def check(path):
    prs = Presentation(path)
    W, H = prs.slide_width, prs.slide_height
    chars, boxes, charts, sizes, colors, overflow = [], [], 0, set(), set(), 0
    cover_big = False
    last_text = ""
    for idx, s in enumerate(prs.slides, 1):
        n = b = 0
        for sh in s.shapes:
            if getattr(sh, "has_chart", False):
                charts += 1
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                n += len(t)
                b += 1
                if sh.left is not None and sh.width is not None:
                    if sh.left + sh.width > W + 10000 or sh.top + sh.height > H + 10000:
                        overflow += 1
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if r.font.size:
                            sizes.add(round(r.font.size.pt, 1))
                            if idx == 1 and r.font.size.pt >= 28 and len(t) >= 8:
                                cover_big = True
                        try:
                            if r.font.color and r.font.color.rgb:
                                colors.add(str(r.font.color.rgb))
                        except Exception:
                            pass
            # 形状填充色也算强调色：块状色块常用填充，不写在字体上
            try:
                if sh.fill and sh.fill.type is not None and sh.fill.fore_color.rgb:
                    colors.add(str(sh.fill.fore_color.rgb))
            except Exception:
                pass
        chars.append(n)
        boxes.append(b)
        if idx == len(prs.slides):
            last_text = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)

    med = sorted(chars)[len(chars) // 2] if chars else 0
    mx = max(chars) if chars else 0
    tiers = len(sizes)
    colors = slide_colors(path)
    items = {
        "每页字数中位 ≤70": med <= 70,
        "最长一页 ≤110": mx <= 110,
        "至少一张图表": charts >= 1,
        "封面写了结论": cover_big,
        "结尾有拍板页": any(k in last_text for k in DECIDE),
        "字号档位 ≤12": tiers <= 12,
        "有强调色": len(colors) >= 1,
        "每页文本框 ≤14": max(boxes) <= 14 if boxes else False,
        "没有超出画布": overflow == 0,
        "总页数 ≤12": len(prs.slides) <= 12,
    }
    return {
        "file": os.path.basename(path),
        "页数": len(prs.slides),
        "每页字数中位": med,
        "最长一页": mx,
        "图表": charts,
        "字号档位": tiers,
        "每页文本框最多": max(boxes) if boxes else 0,
        "得分": f"{sum(items.values())}/10",
        "没做到": [k for k, v in items.items() if not v],
    }


if __name__ == "__main__":
    out = []
    for p in sys.argv[1:]:
        r = check(p)
        out.append(r)
        print(f"{r['file']:<18}{r['得分']:>6}  页数 {r['页数']:>2}  每页字数中位 {r['每页字数中位']:>3}  "
              f"封面大字 {r['图表']} 图  字号 {r['字号档位']} 档  缺: {','.join(r['没做到']) or '无'}")
    open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "check_result.json"), "w", encoding="utf-8").write(
        json.dumps(out, ensure_ascii=False, indent=1))

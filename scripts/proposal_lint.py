#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国自然本子机械初筛（proposal_lint.py）

只做客观计数与风险词命中，不打分、不下结论。用法：

    python3 proposal_lint.py 申请书.docx
    python3 proposal_lint.py 摘要.txt --abstract-limit 400
    python3 proposal_lint.py 本子.md --json

支持 .txt / .md / .docx（docx 用标准库解包，不依赖 python-docx）。
"""

import argparse
import html
import json
import re
import sys
import zipfile
from pathlib import Path

# ----------------------------------------------------------------------------
# 读取
# ----------------------------------------------------------------------------

def read_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        with zipfile.ZipFile(path) as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        xml = re.sub(r"<w:tab[^>]*/>", "\t", xml)
        xml = re.sub(r"<w:br[^>]*/>", "\n", xml)
        xml = re.sub(r"</w:p>", "\n", xml)
        text = re.sub(r"<[^>]+>", "", xml)
        return html.unescape(text)
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="ignore")


# ----------------------------------------------------------------------------
# 章节识别（标题启发式：短行 + 关键词）
# ----------------------------------------------------------------------------

SECTIONS = [
    ("摘要", r"摘\s*要"),
    ("关键词", r"关\s*键\s*词"),
    ("Abstract", r"^\s*abstract\b"),
    ("立项依据", r"立项依据"),
    ("研究内容", r"研究内容"),
    ("研究目标", r"研究目标"),
    ("关键科学问题", r"关键科学问题"),
    ("创新点", r"(特色与创新|创新之处|创新点)"),
    ("研究方案", r"(研究方案|实验方案|技术方案)"),
    ("技术路线", r"技术路线"),
    ("可行性", r"可行性"),
    ("年度计划", r"年度.{0,3}计划"),
    ("预期成果", r"预期.{0,4}(成果|结果)"),
    ("研究基础", r"研究基础"),
    ("工作条件", r"工作条件"),
    ("参考文献", r"参考文献"),
]

HEADING_MAX_LEN = 40


def find_headings(lines):
    """返回 {key: [line_idx, ...]}，只认短行。"""
    found = {}
    for i, line in enumerate(lines):
        s = line.strip()
        if not s or len(s) > HEADING_MAX_LEN:
            continue
        for key, pat in SECTIONS:
            if key in found:
                continue
            flags = re.I if key == "Abstract" else 0
            if re.search(pat, s, flags):
                # 排除明显是正文句子的短行（以句号结尾）
                if s.endswith("。") and key not in ("摘要",):
                    continue
                found[key] = i
    return found


def section_text(lines, headings, key):
    if key not in headings:
        return None
    start = headings[key]
    ends = [v for v in headings.values() if v > start]
    end = min(ends) if ends else len(lines)
    body = lines[start:end]
    # 去掉标题行里标题本身（保留冒号后的内容）
    first = body[0].strip()
    m = re.split(r"[:：]", first, maxsplit=1)
    if len(m) == 2 and m[1].strip():
        body = [m[1]] + body[1:]
    else:
        body = body[1:]
    return "\n".join(body).strip()


# ----------------------------------------------------------------------------
# 计数与检查
# ----------------------------------------------------------------------------

def no_space_len(s):
    return len(re.sub(r"\s+", "", s))


def cjk_len(s):
    return len(re.findall(r"[\u4e00-\u9fff]", s))


HIGH_RISK = {
    r"国内首创": "改为增量描述：首次探索 / 尝试建立",
    r"国际首创": "改为增量描述：首次探索 / 尝试建立",
    r"世界首创": "改为增量描述：首次探索 / 尝试建立",
    r"国际领先": "删；用具体指标与对比说明水平",
    r"世界领先": "删；用具体指标与对比说明水平",
    r"国内领先": "删；用具体指标与对比说明水平",
    r"领先水平": "删；用具体指标与对比说明水平",
    r"填补(?:了)?(?:国内外?)?空白": "删；改为'迄今尚缺少直接证据（附文献）'",
    r"无人(?:研究|涉足|问津)": "删；改为文献证据支持的空白表述",
    r"国内空白": "删；改为'迄今尚缺少直接证据（附文献）'",
    r"国际空白": "删；改为'迄今尚缺少直接证据（附文献）'",
    r"尚属空白": "删；改为文献证据支持的空白表述",
    r"颠覆性": "删；说明相对已有工作的具体增量",
    r"颠覆传统": "删；说明相对已有工作的具体增量",
    r"革命性": "删；说明相对已有工作的具体增量",
    r"前所未有": "删；说明相对已有工作的具体增量",
    r"重大突破": "改为'有望在……方面提供新认识'",
    r"突破性(?:进展|成果)": "改为'有望在……方面提供新认识'",
    r"彻底解决": "改为'有望 / 预期'",
    r"完美解决": "改为'有望 / 预期'",
    r"必将": "改为'有望 / 预期 / 拟'",
    r"必然会?": "改为'有望 / 预期 / 拟'",
    r"国际一流": "删；用具体指标与对比说明水平",
    r"世界一流": "删；用具体指标与对比说明水平",
    r"国内首次": "改为'首次探索'或给出证据",
    r"国际首次": "改为'首次探索'或给出证据",
}

MEDIUM_RISK = {
    r"首次提出": "改为'首次探索 / 尝试建立'，或补证据",
    r"首次发现": "确认有文献或数据支撑；否则改'发现'",
    r"国内外首次": "改为'首次探索'或给出证据",
}

SOFT_HINTS = [
    "赋能", "抓手", "深度融合", "范式", "闭环", "全方位", "多维度",
    "原创性", "显著提升", "显著提高", "显著增强", "显著改善", "大幅度",
    "极大地", "广泛应用前景", "重大战略意义", "具有重要意义", "重要价值",
    "深入研究", "系统研究", "全面揭示", "有效解决",
]


def scan_risk(lines):
    hits = []
    for i, line in enumerate(lines, 1):
        for pat, note in list(HIGH_RISK.items()) + list(MEDIUM_RISK.items()):
            for m in re.finditer(pat, line):
                lo = max(0, m.start() - 18)
                hi = min(len(line), m.end() + 18)
                hits.append({
                    "line": i,
                    "word": m.group(0),
                    "level": "高" if (pat, note) in HIGH_RISK.items() else "中",
                    "context": line[lo:hi].strip(),
                    "suggestion": note,
                })
    return hits


def scan_soft(lines):
    counts = {}
    for w in SOFT_HINTS:
        n = sum(line.count(w) for line in lines)
        if n:
            counts[w] = n
    return counts


def long_sentences(lines, limit=90):
    out = []
    for i, line in enumerate(lines, 1):
        for seg in re.split(r"[。！？!?；;\n]", line):
            s = seg.strip()
            if len(s) >= limit:
                out.append({"line": i, "length": len(s), "text": s[:48] + "……"})
    out.sort(key=lambda x: -x["length"])
    return out


def analyze(text, abstract_limit=400):
    lines = text.splitlines()
    headings = find_headings(lines)

    abstract = section_text(lines, headings, "摘要")
    abstract_info = None
    if abstract is not None:
        n_chars = no_space_len(abstract)
        n_cjk = cjk_len(abstract)
        if n_chars == 0:
            status = "未提取到摘要正文"
        elif n_chars < abstract_limit * 0.95:
            status = f"偏少（低于参考值 {abstract_limit} 字；讲座强调写满）"
        elif n_chars > abstract_limit * 1.15:
            status = f"可能超限（参考值 {abstract_limit} 字，以系统提示为准）"
        else:
            status = "在参考范围内"
        abstract_info = {
            "chars_no_space": n_chars,
            "cjk": n_cjk,
            "reference": abstract_limit,
            "status": status,
        }

    kw = None
    kw_text = section_text(lines, headings, "关键词")
    if not kw_text:
        for line in lines:
            m = re.search(r"关\s*键\s*词\s*[:：]\s*(.+)$", line)
            if m and len(line.strip()) <= 80:
                kw_text = m.group(1).strip()
                break
    if kw_text:
        first_line = next((l.strip() for l in kw_text.splitlines() if l.strip()), "")
        items = [x for x in re.split(r"[；;，,、\s]+", first_line.lstrip(":：")) if x]
        kw = {"count": len(items), "items": items}

    kq = None
    if "关键科学问题" in headings:
        body = section_text(lines, headings, "关键科学问题") or ""
        q = body.count("？") + body.count("?")
        kq = {
            "has_question_mark": q > 0,
            "question_marks": q,
            "length": no_space_len(body),
        }

    chuangxin_total = text.count("创新")
    cx_section = section_text(lines, headings, "创新点")
    chuangxin_in_section = cx_section.count("创新") if cx_section else None

    abstract_en = None
    if "Abstract" in headings:
        en = section_text(lines, headings, "Abstract") or ""
        abstract_en = {"chars": len(en), "words": len(re.findall(r"[A-Za-z][A-Za-z'-]*", en))}

    structure = []
    for key, _ in SECTIONS:
        structure.append({"section": key, "found": key in headings})

    return {
        "file_stats": {
            "cjk_chars": cjk_len(text),
            "chars_no_space": no_space_len(text),
            "lines": len([l for l in lines if l.strip()]),
        },
        "abstract": abstract_info,
        "abstract_en": abstract_en,
        "keywords": kw,
        "key_scientific_question": kq,
        "structure": structure,
        "high_risk": scan_risk(lines),
        "soft_hints": scan_soft(lines),
        "chuangxin": {"total": chuangxin_total, "in_section": chuangxin_in_section},
        "long_sentences": long_sentences(lines),
    }


# ----------------------------------------------------------------------------
# 输出
# ----------------------------------------------------------------------------

def render_markdown(result, path):
    out = []
    out.append(f"# 本子初筛报告：{Path(path).name}\n")
    fs = result["file_stats"]
    out.append(f"- 汉字数：{fs['cjk_chars']}　去空白字符数：{fs['chars_no_space']}　非空行数：{fs['lines']}\n")

    ab = result["abstract"]
    if ab:
        out.append(
            f"- 摘要：去空白 {ab['chars_no_space']} 字（汉字 {ab['cjk']}）／参考 {ab['reference']} 字 → **{ab['status']}**\n"
        )
    else:
        out.append("- 摘要：未检出（若确实没有，请忽略；有但标题写法不同，请人工看）\n")

    ae = result["abstract_en"]
    out.append(f"- 英文摘要：检出，约 {ae['words']} 词" if ae else "- 英文摘要：未检出")
    out.append("\n")

    kw = result["keywords"]
    if kw:
        out.append(f"- 关键词：{kw['count']} 个 —— {'；'.join(kw['items'])}\n")
        if kw["count"] < 4:
            out.append("  - 提示：少于 4 个，讲座建议补足 5 个左右、尽量用系统可选词。\n")
        elif kw["count"] > 6:
            out.append("  - 提示：多于 6 个，考虑精简。\n")
    else:
        out.append("- 关键词：未检出关键词行\n")

    kq = result["key_scientific_question"]
    if kq is not None:
        q = "是" if kq["has_question_mark"] else "否（讲座提示：用问句呈现效果更佳）"
        out.append(f"- 关键科学问题段落：约 {kq['length']} 字；含问句：{q}\n")
    out.append("\n")

    out.append("## 结构检查\n\n| 块 | 是否检出标题 |\n|---|---|\n")
    for s in result["structure"]:
        out.append(f"| {s['section']} | {'✓' if s['found'] else '未检出'} |\n")
    out.append("\n> 只认 40 字以内的短行作标题；标题写法不同时未检出属正常，不代表缺节。\n\n")

    hr = result["high_risk"]
    out.append(f"## 高风险 / 慎用表述（{len(hr)} 处）\n\n")
    if hr:
        out.append("| 行 | 词 | 级别 | 上下文 | 建议 |\n|---|---|---|---|---|\n")
        for h in hr:
            ctx = h["context"].replace("|", "／").replace("\n", " ")
            out.append(f"| {h['line']} | {h['word']} | {h['level']} | {ctx} | {h['suggestion']} |\n")
    else:
        out.append("未命中。\n")
    out.append("\n")

    sh = result["soft_hints"]
    out.append("## 空泛表达提示（计数，不逐条列）\n\n")
    if sh:
        out.append("、".join(f"{k}×{v}" for k, v in sorted(sh.items(), key=lambda x: -x[1])) + "\n")
    else:
        out.append("未命中。\n")
    out.append("\n")

    cx = result["chuangxin"]
    extra = f"（其中创新点段落 {cx['in_section']} 次）" if cx["in_section"] is not None else ""
    out.append(f"## “创新”字样\n\n全文出现 {cx['total']} 次{extra}。讲座提示：创新点不超过 3 条，表述中尽量不出现“创新”二字，用实质内容说增量。\n\n")

    ls = result["long_sentences"]
    out.append(f"## 超长句（≥90 字，{len(ls)} 处）\n\n")
    if ls:
        out.append("| 行 | 长度 | 开头 |\n|---|---|---|\n")
        for x in ls[:8]:
            t = x["text"].replace("|", "／")
            out.append(f"| {x['line']} | {x['length']} | {t} |\n")
        if len(ls) > 8:
            out.append(f"\n（另有 {len(ls) - 8} 处未列）\n")
    else:
        out.append("未检出。\n")
    out.append("\n")

    out.append("---\n")
    out.append("机器初筛只提供线索：字数须以当年系统提示为准；风险词是否真有问题要结合上下文判断，不要机械替换。\n")
    return "".join(out)


def main():
    ap = argparse.ArgumentParser(description="国自然本子机械初筛（计数与风险词）")
    ap.add_argument("file", help=".txt / .md / .docx 路径")
    ap.add_argument("--abstract-limit", type=int, default=400, help="摘要参考字数（默认 400，以当年系统为准）")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args()

    path = Path(args.file)
    if not path.exists():
        print(f"错误：找不到文件 {path}", file=sys.stderr)
        sys.exit(2)

    text = read_text(path)
    result = analyze(text, args.abstract_limit)

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(result, path))


if __name__ == "__main__":
    main()
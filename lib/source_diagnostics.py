# -*- coding: utf-8 -*-
"""源 DOCX 文档只读检测分析模块。

只检查、不修改源文档，输出结构化问题报告，覆盖：
1. 可疑误植孤立字符/乱码/图形旁游离字/多余连续空行；
2. 章节编号跳号、重复或手写编号与 Word 自动编号混用风险；
3. 章节标题、表题、图题与文末落款缺少 keepNext（防拆页）；
4. 未闭合/孤立书签残片（如 WPS _Hlk* 书签）与 settings 冲突标志。
"""

from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
import re
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from docx import Document
from docx.oxml.ns import qn

_CN_DIGITS = {
    "零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
    "五": 5, "六": 6, "七": 7, "八": 8, "九": 9,
}
_CN_UNITS = {"十": 10, "百": 100}

_RE_ZH_DUNHAO = re.compile(r"^([一二三四五六七八九十百零〇]+)、\s*(.*)$")
_RE_ZH_PAREN = re.compile(r"^[（(]([一二三四五六七八九十百零〇]+)[）)]\s*(.*)$")
_RE_DIGIT_DOT = re.compile(r"^(?!19\d{2}\.|20\d{2}\.)(\d{1,2})(?:\.(?!(?:\d{1,2}(?:\D|$))|\d{3}\D)|[、．])\s*(.*)$")
_RE_DIGIT_PAREN = re.compile(r"^[（(](\d{1,2})[）)]\s*(.*)$")
_RE_CAPTION_TABLE = re.compile(r"^(?:附?表)\s*[0-9一二三四五六七八九十]+(?:[-—.][0-9]+)?(?:\s|$|[：:])")
_RE_CAPTION_FIGURE = re.compile(r"^图\s*[0-9一二三四五六七八九十]+(?:[-—.][0-9]+)?(?:\s|$|[：:])")
_RE_DATE_LINE = re.compile(r"^(?:20\d{2}|19\d{2})\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?$")
_RE_STRAY_SINGLE = re.compile(r"^[A-Za-z]$")


def _cn_to_int(text: str) -> Optional[int]:
    if not text:
        return None
    if text in _CN_DIGITS:
        return _CN_DIGITS[text]
    total = 0
    current = 0
    for ch in text:
        if ch in _CN_DIGITS:
            current = _CN_DIGITS[ch]
        elif ch in _CN_UNITS:
            unit = _CN_UNITS[ch]
            if current == 0:
                current = 1
            total += current * unit
            current = 0
        else:
            return None
    total += current
    return total if total > 0 else None


@dataclass(frozen=True)
class DiagnosticFinding:
    """单项源文档质量检测发现（只读）。"""

    file: str
    location: str
    category: str
    severity: str  # "warning" | "info"
    detail: str
    suggestion: str
    context: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _has_keep_next(p_el: Any) -> bool:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return False
    kn = ppr.find(qn("w:keepNext"))
    if kn is None:
        return False
    val = kn.get(qn("w:val"), "1")
    return str(val).lower() not in ("0", "false", "off")


def _has_num_pr(p_el: Any) -> Optional[str]:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return None
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is None:
        return None
    num_id = num_pr.find(qn("w:numId"))
    val = num_id.get(qn("w:val")) if num_id is not None else None
    if val in (None, "", "0"):
        return None
    return str(val)


def _paragraph_text(p_el: Any) -> str:
    return "".join(node.text or "" for node in p_el.iter(qn("w:t"))).strip()


def _style_id(p_el: Any) -> str:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        return ""
    ps = ppr.find(qn("w:pStyle"))
    return str(ps.get(qn("w:val")) or "") if ps is not None else ""


def _looks_like_heading(p_el: Any, text: str) -> bool:
    if not text or len(text) > 80:
        return False
    style = _style_id(p_el).lower()
    if any(tok in style for tok in ("heading", "title", "subtitle", "标题")):
        return True
    if _RE_ZH_DUNHAO.match(text) or _RE_ZH_PAREN.match(text):
        return True
    if text.endswith(("。", "！", "？", "；", "：", ":", ";")):
        return False
    runs = p_el.findall(qn("w:r"))
    if runs and len(text) <= 40:
        all_bold = all(
            (r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:b")) is not None)
            for r in runs
            if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()
        )
        if all_bold:
            return True
    return False


def _match_heading_numbering(text: str) -> Optional[Tuple[str, int, str]]:
    """返回 (序列种类, 序号整数, 原始标记) 或 None。"""
    m = _RE_ZH_DUNHAO.match(text)
    if m and m.group(2).strip():
        val = _cn_to_int(m.group(1))
        if val is not None:
            return ("zh_dunhao", val, f"{m.group(1)}、")

    m = _RE_ZH_PAREN.match(text)
    if m and m.group(2).strip():
        val = _cn_to_int(m.group(1))
        if val is not None:
            return ("zh_paren", val, f"（{m.group(1)}）")

    m = _RE_DIGIT_DOT.match(text)
    if m and m.group(2).strip():
        val = int(m.group(1))
        if 1 <= val <= 50:
            return ("digit_dot", val, f"{val}.")

    m = _RE_DIGIT_PAREN.match(text)
    if m and m.group(2).strip():
        val = int(m.group(1))
        if 1 <= val <= 50:
            return ("digit_paren", val, f"（{val}）")
    return None


def analyze_docx_file(docx_path: Path) -> List[DiagnosticFinding]:
    """对单个 DOCX 源文档执行只读检测，返回结构化问题清单。"""
    path = Path(docx_path)
    file_label = str(path)
    try:
        if path.stat().st_size == 0:
            return [DiagnosticFinding(
                file=file_label,
                location="package",
                category="empty_docx_file",
                severity="warning",
                detail=f"DOCX 文件为空（0 字节占位文件）: {path.name}",
                suggestion="请补齐有效文档内容，或在 manifest 的 ignore_nodes 中排除该占位文件。",
            )]
        doc = Document(str(path))
    except Exception as exc:
        return [DiagnosticFinding(
            file=file_label,
            location="package",
            category="corrupt_docx_file",
            severity="warning",
            detail=f"无法作为有效 DOCX 包读取 {path.name}: {exc}",
            suggestion="请用 Word 重新打开并另存该文件，或在 ignore_nodes 中排除后重试。",
        )]
    findings: List[DiagnosticFinding] = []
    body = doc.element.body
    children = [el for el in body if el.tag != qn("w:sectPr")]

    # 1. 检测 settings 中的 mirrorMargins（模板合入重启页码分节时容易产生隐式空白页）
    try:
        settings_el = doc.settings.element
        if settings_el.find(qn("w:mirrorMargins")) is not None:
            findings.append(DiagnosticFinding(
                file=file_label,
                location="word/settings.xml",
                category="mirror_margins_setting",
                severity="info",
                detail="文档启用了 <w:mirrorMargins/>（对称页边距），若作为封面模板并在其后紧接从第 1 页重启页码的非 oddPage 分节，可能诱发 Word 插入偶数空白页（本引擎默认在装配时自动剥离）。",
                suggestion="引擎装配阶段会自动剥离冲突配置；如手工单独使用该模板，建议在 Word 页面设置取消对称页边距。",
            ))
    except Exception:
        pass

    # 2. 检查正文孤立/未成对书签
    starts: Dict[str, str] = {}
    ends: set[str] = set()
    for el in body.iter():
        if el.tag == qn("w:bookmarkStart"):
            bid = str(el.get(qn("w:id")) or "")
            bname = str(el.get(qn("w:name")) or "")
            if bid:
                starts[bid] = bname
        elif el.tag == qn("w:bookmarkEnd"):
            bid = str(el.get(qn("w:id")) or "")
            if bid:
                ends.add(bid)
    unclosed_starts = sorted((bid, name) for bid, name in starts.items() if bid not in ends and not name.startswith("_Synth_"))
    orphan_ends = sorted(bid for bid in ends if bid not in starts)
    if unclosed_starts or orphan_ends:
        sample = [f"{name or bid}" for bid, name in unclosed_starts[:4]] + orphan_ends[:4]
        findings.append(DiagnosticFinding(
            file=file_label,
            location="w:body",
            category="orphan_bookmarks",
            severity="warning",
            detail=f"存在 {len(unclosed_starts) + len(orphan_ends)} 个未成对书签残片（示例: {', '.join(sample)}），多由 WPS/Word 选区复制遗留。",
            suggestion="在正式复用该 DOCX 作为模板或正文分部前清理未成对的书签标记。",
        ))

    # 3. 逐元素检查误植字符、连续空行、编号跳号与 keepNext
    consecutive_empty_start: Optional[int] = None
    consecutive_empty_count = 0

    seq_hierarchy = ("zh_dunhao", "zh_paren", "digit_dot", "digit_paren")
    last_seq: Dict[str, int] = {}
    numpr_pending: Dict[str, int] = {}  # numId -> count of auto-numbered items seen since last manual

    def _flush_empty_run(end_idx: int) -> None:
        nonlocal consecutive_empty_start, consecutive_empty_count
        if consecutive_empty_count >= 3 and consecutive_empty_start is not None:
            findings.append(DiagnosticFinding(
                file=file_label,
                location=f"body[{consecutive_empty_start}..{end_idx}]",
                category="excessive_empty_paragraphs",
                severity="info",
                detail=f"连续出现 {consecutive_empty_count} 个纯空段落（可能导致换页后出现大片空白或溢出空白页）。",
                suggestion="核查是否为手动回车顶页留下的空行；若是分页需要请改用段前分页或分节符。",
            ))
        consecutive_empty_start = None
        consecutive_empty_count = 0

    def _next_nonempty(idx: int) -> Optional[Tuple[int, Any, str]]:
        for j in range(idx + 1, len(children)):
            nxt = children[j]
            if nxt.tag == qn("w:tbl"):
                return (j, nxt, "")
            if nxt.tag == qn("w:p"):
                txt = _paragraph_text(nxt)
                has_media = bool(nxt.xpath(".//w:drawing | .//w:pict"))
                if txt or has_media:
                    return (j, nxt, txt)
        return None

    nonempty_paragraphs: List[Tuple[int, Any, str]] = []

    for idx, el in enumerate(children):
        if el.tag != qn("w:p"):
            _flush_empty_run(idx - 1)
            continue

        txt = _paragraph_text(el)
        has_media = bool(el.xpath(".//w:drawing | .//w:pict"))

        # 3.1 替换字符乱码与误植孤立字符
        if "\ufffd" in txt:
            findings.append(DiagnosticFinding(
                file=file_label,
                location=f"p[{idx}]",
                category="garbled_text",
                severity="warning",
                detail="段落中存在 Unicode 替换字符（），可能存在编码乱码。",
                suggestion="核查并重输乱码字符。",
                context=txt[:60],
            ))

        if has_media and txt and re.fullmatch(r"[A-Za-z]{1,2}", txt):
            findings.append(DiagnosticFinding(
                file=file_label,
                location=f"p[{idx}]",
                category="typo_or_stray_text",
                severity="warning",
                detail=f"图形/图片所在段落中混入孤立 ASCII 字符 {txt!r}（常见于封面校徽或页眉插图旁误敲按键）。",
                suggestion=f"确认并删除误植字符 {txt!r}。",
                context=txt,
            ))
        elif not has_media and _RE_STRAY_SINGLE.match(txt):
            findings.append(DiagnosticFinding(
                file=file_label,
                location=f"p[{idx}]",
                category="typo_or_stray_text",
                severity="warning",
                detail=f"发现独立成段的孤立单字母 {txt!r}，疑似误植残余字符。",
                suggestion=f"核实并删除多余单字母段落 {txt!r}。",
                context=txt,
            ))

        if not txt and not has_media:
            if consecutive_empty_count == 0:
                consecutive_empty_start = idx
            consecutive_empty_count += 1
            continue
        _flush_empty_run(idx - 1)
        nonempty_paragraphs.append((idx, el, txt))

        # 3.2 章节编号连续性与混合自动编号检测
        num_id = _has_num_pr(el)
        num_match = _match_heading_numbering(txt) if txt else None
        if num_id and num_match is None and _looks_like_heading(el, txt):
            numpr_pending[num_id] = numpr_pending.get(num_id, 0) + 1
            findings.append(DiagnosticFinding(
                file=file_label,
                location=f"p[{idx}]",
                category="mixed_auto_and_manual_numbering",
                severity="info",
                detail=f"段落使用 Word 自动编号 (numId={num_id})，纯文本不含前缀数字，若与手写编号（如“一、”“二、”）混用易在转存/拆拼时被误判漏号。",
                suggestion="核对是否在视觉上显示了正确的连续编号；必要时统一为手写或样式编号。",
                context=txt[:60],
            ))
        elif num_match is not None:
            kind, val, marker = num_match
            # 父级递增时重置所有子级序列
            kind_level = seq_hierarchy.index(kind)
            for sub_kind in seq_hierarchy[kind_level + 1 :]:
                last_seq.pop(sub_kind, None)

            prev = last_seq.get(kind)
            auto_gap = sum(numpr_pending.values()) if kind == "zh_dunhao" else 0
            if kind == "zh_dunhao":
                numpr_pending.clear()
            if prev is not None:
                expected = prev + 1 + auto_gap
                if val > expected and (val - expected) <= 5:
                    missing = [str(n) for n in range(expected, val)]
                    findings.append(DiagnosticFinding(
                        file=file_label,
                        location=f"p[{idx}]",
                        category="numbering_gap",
                        severity="warning",
                        detail=f"章节编号疑似跳号：前序为 {prev}（自动编号过渡 {auto_gap} 项）后直接出现 {marker!r}，缺少第 {', '.join(missing)} 项。",
                        suggestion=f"检查并补齐或顺延 {marker!r} 的编号。",
                        context=txt[:60],
                    ))
                elif val == prev:
                    findings.append(DiagnosticFinding(
                        file=file_label,
                        location=f"p[{idx}]",
                        category="numbering_duplicate",
                        severity="warning",
                        detail=f"相邻同级编号重复出现 {marker!r}。",
                        suggestion="检查并修正重复章节序号。",
                        context=txt[:60],
                    ))
            last_seq[kind] = val

        # 3.3 标题 / 表题 / 图题 keepNext 缺失检测
        if txt and not _has_keep_next(el):
            nxt = _next_nonempty(idx)
            if _RE_CAPTION_TABLE.match(txt) and nxt is not None and nxt[1].tag == qn("w:tbl"):
                findings.append(DiagnosticFinding(
                    file=file_label,
                    location=f"p[{idx}]",
                    category="keep_next_missing",
                    severity="warning",
                    detail=f"表题 {txt[:40]!r} 后紧接表格但未设置 keepNext，分页时容易与表格首行拆散。",
                    suggestion="在表题段落启用“与下段同页”(keepNext)。",
                    context=txt[:60],
                ))
            elif _RE_CAPTION_FIGURE.match(txt) and nxt is not None and bool(nxt[1].xpath(".//w:drawing | .//w:pict")):
                findings.append(DiagnosticFinding(
                    file=file_label,
                    location=f"p[{idx}]",
                    category="keep_next_missing",
                    severity="warning",
                    detail=f"图题 {txt[:40]!r} 后紧接图片但未设置 keepNext，分页时容易与图片分离。",
                    suggestion="在图题段落启用“与下段同页”(keepNext)。",
                    context=txt[:60],
                ))
            elif _looks_like_heading(el, txt) and nxt is not None:
                findings.append(DiagnosticFinding(
                    file=file_label,
                    location=f"p[{idx}]",
                    category="heading_keep_next_missing",
                    severity="info",
                    detail=f"小标题 {txt[:40]!r} 未设置 keepNext，处于页底时可能出现孤立标题。",
                    suggestion="建议为该标题启用 keepNext。",
                    context=txt[:60],
                ))

    _flush_empty_run(len(children) - 1)

    # 4. 末尾落款两行（单位 + 日期）防拆页检测
    if len(nonempty_paragraphs) >= 2:
        last_idx, _, last_txt = nonempty_paragraphs[-1]
        prev_idx, prev_el, prev_txt = nonempty_paragraphs[-2]
        if _RE_DATE_LINE.match(last_txt) and 2 <= len(prev_txt) <= 40 and not prev_txt.endswith(("。", "！", "？")):
            if not _has_keep_next(prev_el):
                findings.append(DiagnosticFinding(
                    file=file_label,
                    location=f"p[{prev_idx}]..p[{last_idx}]",
                    category="signature_keep_next_missing",
                    severity="warning",
                    detail=f"文末落款单位（{prev_txt!r}）与日期（{last_txt!r}）未设置 keepNext，容易被分页拆到两页。",
                    suggestion="在落款单位行启用 keepNext，保证落款与日期同页。",
                    context=f"{prev_txt} / {last_txt}",
                ))

    return findings


def _collect_project_docx_files(source_dir: Path, config: Any, nodes: Optional[Sequence[Dict[str, Any]]]) -> List[Path]:
    paths: List[Path] = []
    seen: set[Path] = set()

    def _add(p: Optional[Any]) -> None:
        if not p:
            return
        cand = Path(p).resolve()
        if cand.is_file() and cand.suffix.lower() == ".docx" and cand not in seen:
            seen.add(cand)
            paths.append(cand)

    if config is not None:
        cover_cfg = getattr(config, "cover", None)
        if isinstance(cover_cfg, dict) and cover_cfg.get("template"):
            _add(cover_cfg["template"])
        for part in (getattr(config, "parts", None) or {}).values():
            _add(getattr(part, "template", None))
            _add(getattr(part, "source_file", None))

    base = Path(source_dir).resolve()
    if base.is_file() and base.suffix.lower() == ".docx":
        _add(base)
    elif base.is_dir():
        if nodes:
            for node in nodes:
                if node.get("type") in ("docx", "docx_outline") and node.get("file"):
                    _add(base / str(node["file"]))
        else:
            for cand in sorted(base.rglob("*.docx")):
                if cand.name.startswith(("~$", ".")):
                    continue
                _add(cand)
    return paths


def analyze_project_sources(
    source_dir: Path,
    config: Any = None,
    nodes: Optional[Sequence[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """只读分析项目涉及的全部源 DOCX / 模板文件并汇总检测报告。"""
    files = _collect_project_docx_files(source_dir, config, nodes)
    all_findings: List[DiagnosticFinding] = []
    for fpath in files:
        all_findings.extend(analyze_docx_file(fpath))
    warning_count = sum(1 for item in all_findings if item.severity == "warning")
    info_count = sum(1 for item in all_findings if item.severity == "info")
    return {
        "files_checked": [str(p) for p in files],
        "file_count": len(files),
        "finding_count": len(all_findings),
        "warning_count": warning_count,
        "info_count": info_count,
        "findings": [item.to_dict() for item in all_findings],
    }


def format_diagnostics_report(report: Dict[str, Any]) -> str:
    """将诊断结果格式化为便于人工/Agent 阅读的纯文本报告。"""
    lines = [
        "=" * 65,
        f"源 DOCX 只读质量检测报告（共扫描 {report['file_count']} 份文档）",
        f"发现问题: {report['finding_count']} 项（警告 {report['warning_count']} / 提示 {report['info_count']}）",
        "=" * 65,
    ]
    if not report["findings"]:
        lines.append("[通过] 未检测到明显误植文字、编号跳号、孤立书签或拆页风险。")
        return "\n".join(lines)
    for idx, item in enumerate(report["findings"], 1):
        tag = "警告" if item["severity"] == "warning" else "提示"
        fname = Path(item["file"]).name
        lines.append(f"{idx}. [{tag}] [{item['category']}] {fname} @ {item['location']}")
        lines.append(f"   现象: {item['detail']}")
        lines.append(f"   建议: {item['suggestion']}")
    return "\n".join(lines)

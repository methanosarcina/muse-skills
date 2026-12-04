#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Academic Humanizer Zh - 科研中文去 AI 味与科研红线启发式检查脚本。

支持纯标准库运行（检查 .txt / .md / .json 与 --text 字符串）；
检查 .pptx 文件时按需加载 python-pptx，并在缺失时给出清晰安装提示。
支持 --include-notes（扫描 PPTX Speaker Notes）与 --output（将报告落盘到文件）。
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Iterable, Optional


@dataclass
class Finding:
    level: str  # "WARNING" | "ERROR"
    code: str
    message: str
    location: str
    matched_text: str
    context: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


# WARNING 级：常见中文科研 AI 腔模式（非阻断提示，需结合上下文语义判断是否剪枝）
AI_WARNING_PATTERNS: list[tuple[str, re.Pattern[str], str]] = [
    (
        "AI_PHRASE_NOT_ONLY_BUT_ALSO",
        re.compile(r"不仅[^。！？；\n]{0,45}(?:更是|而且)"),
        "疑似「不仅……更是/而且」空洞拔高结构；若非纠正真实误解，建议改为平实直陈。",
    ),
    (
        "AI_PHRASE_HIGHLIGHT",
        re.compile(r"彰显了|充分体现了"),
        "疑似句尾补充式拔高（「彰显了/充分体现了」），建议删去空泛赞美，保留具体机制或结果。",
    ),
    (
        "AI_PHRASE_ERA",
        re.compile(r"标志着[^，。！？；\n]{0,25}新时代"),
        "疑似「标志着……新时代」意义拔高套话，建议删除或改为具体研究阶段进展。",
    ),
    (
        "AI_PHRASE_DEEP_DIVE",
        re.compile(r"深入探讨"),
        "疑似「深入探讨」模板词，可替换为更具体的动作（如测试、解析、验证、比较）。",
    ),
    (
        "AI_PHRASE_EMPOWER",
        re.compile(r"赋能"),
        "疑似「赋能」AI 高频词；若非原文术语或引号引用，建议改为具体作用动词。",
    ),
    (
        "AI_PHRASE_SUMMARY_CLICHE",
        re.compile(r"综上所述|总而言之"),
        "疑似空泛总结词（「综上所述/总而言之」），建议直接给出实际结论或下一步计划。",
    ),
    (
        "AI_PHRASE_FILLER_INTRO",
        re.compile(r"值得注意的是|接下来让我们(?:深入)?看看"),
        "疑似起跑式/引导式铺垫，建议删除引导语并直接切入核心事实。",
    ),
    (
        "AI_PHRASE_BACKGROUND_CLICHE",
        re.compile(r"随着[^，。！？；\n]{1,30}的发展"),
        "疑似「随着……的发展」空泛背景开头；若无真实量效或时间变化趋势，建议直接压缩。",
    ),
    (
        "AI_PHRASE_JINXING_VERB",
        re.compile(r"进行了(?:深入|全面|系统|细致|充分)?(?:的)?(?:探索|剖析|研究|分析|探讨|评估|验证)"),
        "疑似「进行＋动词」冗余结构，建议精简为直接动宾（保留正在/完成/计划时态）。",
    ),
]

# ERROR 级：科研规范红线
FORBIDDEN_YUEDU_RE = re.compile(r"月度")
FORBIDDEN_REVIEWER_RE = re.compile(r"审稿人总评")
WINDOW_RE = re.compile(r"窗口")
# 锚定到片段结尾 $，防止"时间窗口和流式窗口"中后一个"窗口"被前一个"时间窗口"掩护漏检
SAFE_WINDOW_COMPOUND_RE = re.compile(
    r"(?:时间|滑动|观察|诱导|培养|治疗|检测|反应|手术|发射|激发|波段|光谱|温度|作用|编辑|采样)窗口$"
)
FLOW_CONTEXT_RE = re.compile(
    r"流式|FACS|分选|设门|门控|荧光|通道|阳性|阴性|分离度|gating|MFI",
    re.IGNORECASE,
)

# PDB 写法校验
PDB_WITH_ID_LABEL_RE = re.compile(
    r"(?<![A-Za-z0-9])PDB\s*(?:ID|号)\s*[:：]?\s*(?:[0-9][A-Za-z0-9]{3}|XXXX)\b",
    re.IGNORECASE,
)
PDB_MISSING_COLON_RE = re.compile(
    r"(?<![A-Za-z0-9])PDB\s+(?:[0-9][A-Za-z0-9]{3}|XXXX)\b"
)
PDB_COLON_CANDIDATE_RE = re.compile(
    r"(?<![A-Za-z0-9])PDB\s*[:：]\s*([A-Za-z0-9]+)\b"
)
VALID_PDB_EXACT_RE = re.compile(r"^PDB: (?:[0-9][A-Za-z0-9]{3}|XXXX)$")


def _extract_context(text: str, start: int, end: int, radius: int = 18) -> str:
    left = max(0, start - radius)
    right = min(len(text), end + radius)
    snippet = text[left:right].replace("\n", "\\n").replace("\r", "\\r")
    prefix = "..." if left > 0 else ""
    suffix = "..." if right < len(text) else ""
    return f"{prefix}{snippet}{suffix}"


def _check_newlines_only(text: str, location: str) -> list[Finding]:
    if "\n" in text or "\r" in text or "\x0b" in text:
        bad_chars = [c for c in ("\n", "\r", "\x0b") if c in text]
        return [
            Finding(
                level="ERROR",
                code="NEWLINE_IN_RUN",
                message=f"文本 Run 内严禁包含硬换行/软换行符 ({[repr(c) for c in bad_chars]})，请拆分为独立段落。",
                location=location,
                matched_text="".join(repr(c) for c in bad_chars),
                context=_extract_context(text, 0, min(len(text), 40), radius=0),
            )
        ]
    return []


def _check_pdb_format(text: str, location: str) -> list[Finding]:
    findings: list[Finding] = []
    seen_spans: set[tuple[int, int]] = set()

    for m in PDB_WITH_ID_LABEL_RE.finditer(text):
        span = m.span()
        seen_spans.add(span)
        findings.append(
            Finding(
                level="ERROR",
                code="PDB_FORMAT_ERROR",
                message="PDB 登录号格式不规范，请统一写作「PDB: XXXX」（半角冒号 + 单空格 + 4位编号）。",
                location=location,
                matched_text=m.group(0),
                context=_extract_context(text, *span),
            )
        )

    for m in PDB_MISSING_COLON_RE.finditer(text):
        span = m.span()
        if any(s[0] <= span[0] and span[1] <= s[1] for s in seen_spans):
            continue
        seen_spans.add(span)
        findings.append(
            Finding(
                level="ERROR",
                code="PDB_FORMAT_ERROR",
                message="PDB 登录号缺少半角冒号，请统一写作「PDB: XXXX」。",
                location=location,
                matched_text=m.group(0),
                context=_extract_context(text, *span),
            )
        )

    for m in PDB_COLON_CANDIDATE_RE.finditer(text):
        span = m.span()
        if any(s[0] <= span[0] and span[1] <= s[1] for s in seen_spans):
            continue
        full_str = m.group(0)
        token = m.group(1)
        looks_like_pdb_id = token == "XXXX" or any(ch.isdigit() for ch in token)
        if looks_like_pdb_id and not VALID_PDB_EXACT_RE.match(full_str):
            seen_spans.add(span)
            findings.append(
                Finding(
                    level="ERROR",
                    code="PDB_FORMAT_ERROR",
                    message="PDB 登录号格式不规范，必须严格为「PDB: XXXX」（半角冒号 + 单空格 + 4位编号）。",
                    location=location,
                    matched_text=full_str,
                    context=_extract_context(text, *span),
                )
            )
    return findings


def analyze_segment(
    text: str,
    location: str,
    *,
    check_newlines: bool = False,
) -> list[Finding]:
    """对单段文本执行 AI 腔 WARNING 与科研红线 ERROR 检查。"""
    findings: list[Finding] = []
    if not text:
        return findings

    if check_newlines:
        findings.extend(_check_newlines_only(text, location))

    # ERROR: 禁用词
    for m in FORBIDDEN_YUEDU_RE.finditer(text):
        findings.append(
            Finding(
                level="ERROR",
                code="FORBIDDEN_TERM_YUEDU",
                message="严禁出现「月度」二字，板块大标题仅限「文献汇报 / 实验进展 / 实验计划」。",
                location=location,
                matched_text=m.group(0),
                context=_extract_context(text, *m.span()),
            )
        )

    for m in FORBIDDEN_REVIEWER_RE.finditer(text):
        findings.append(
            Finding(
                level="ERROR",
                code="FORBIDDEN_TERM_REVIEWER_SUMMARY",
                message="严禁使用「审稿人总评」，文献汇报第 2 页请固定命名为「综合评价」。",
                location=location,
                matched_text=m.group(0),
                context=_extract_context(text, *m.span()),
            )
        )

    # 窗口：区隔安全时间/光谱复合词、流式评价红线(ERROR)与一般预警(WARNING)
    for m in WINDOW_RE.finditer(text):
        start, end = m.span()
        prefix_to_end = text[max(0, start - 8) : end]
        if SAFE_WINDOW_COMPOUND_RE.search(prefix_to_end):
            continue
        if FLOW_CONTEXT_RE.search(text):
            findings.append(
                Finding(
                    level="ERROR",
                    code="FORBIDDEN_TERM_FLOW_WINDOW",
                    message="流式/分选评价严禁使用「窗口」，请统一替换为「信号分离度」。",
                    location=location,
                    matched_text=m.group(0),
                    context=_extract_context(text, start, end),
                )
            )
        else:
            findings.append(
                Finding(
                    level="WARNING",
                    code="FLOW_WINDOW_ALERT",
                    message="检测到「窗口」：若用于流式细胞术/荧光分选评价，必须改为「信号分离度」。",
                    location=location,
                    matched_text=m.group(0),
                    context=_extract_context(text, start, end),
                )
            )

    # ERROR: PDB 写法
    findings.extend(_check_pdb_format(text, location))

    # WARNING: AI 腔模式
    for code, pattern, msg in AI_WARNING_PATTERNS:
        for m in pattern.finditer(text):
            findings.append(
                Finding(
                    level="WARNING",
                    code=code,
                    message=msg,
                    location=location,
                    matched_text=m.group(0),
                    context=_extract_context(text, *m.span()),
                )
            )

    return findings


def _iter_json_strings(obj: Any, path: str = "$") -> Iterable[tuple[str, str]]:
    if isinstance(obj, str):
        yield path, obj
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            yield from _iter_json_strings(item, f"{path}[{idx}]")
    elif isinstance(obj, dict):
        for k, v in obj.items():
            yield from _iter_json_strings(v, f"{path}.{k}")


def _iter_pptx_shapes(shapes: Any) -> Iterable[Any]:
    for sh in shapes:
        yield sh
        if hasattr(sh, "shapes"):
            yield from _iter_pptx_shapes(sh.shapes)


def check_text(text: str, source_name: str = "<text>") -> list[Finding]:
    findings: list[Finding] = []
    for idx, line in enumerate(text.splitlines(), start=1):
        findings.extend(analyze_segment(line, f"{source_name}:L{idx}", check_newlines=False))
    return findings


def check_file(file_path: Path, *, include_notes: bool = False) -> list[Finding]:
    if not file_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {file_path}")

    suffix = file_path.suffix.lower()
    if suffix in {".txt", ".md"}:
        content = file_path.read_text(encoding="utf-8-sig")
        return check_text(content, str(file_path.name))

    if suffix == ".json":
        raw = file_path.read_text(encoding="utf-8-sig")
        data = json.loads(raw)
        findings: list[Finding] = []
        for jpath, val in _iter_json_strings(data):
            findings.extend(analyze_segment(val, f"{file_path.name}:{jpath}", check_newlines=True))
        return findings

    if suffix == ".pptx":
        try:
            from pptx import Presentation  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "读取 .pptx 文件需要安装 python-pptx（请执行 `pip install python-pptx`），"
                "或改用 .json / .md / .txt 输入。"
            ) from exc

        prs = Presentation(io.BytesIO(file_path.read_bytes()))
        findings = []
        for s_idx, slide in enumerate(prs.slides, start=1):
            for sh in _iter_pptx_shapes(slide.shapes):
                if not getattr(sh, "has_text_frame", False):
                    continue
                sh_name = getattr(sh, "name", "Shape")
                for p_idx, para in enumerate(sh.text_frame.paragraphs, start=1):
                    # Run 级仅检查硬/软换行符，避免与段落级产生重复 AI 腔/禁用词告警
                    for r_idx, run in enumerate(para.runs, start=1):
                        findings.extend(
                            _check_newlines_only(
                                run.text,
                                f"Slide {s_idx}/{sh_name}/P{p_idx}/R{r_idx}",
                            )
                        )
                    # 在段落级检查跨 Run 拼接的短语、禁用词与 AI 腔
                    findings.extend(
                        analyze_segment(
                            para.text,
                            f"Slide {s_idx}/{sh_name}/P{p_idx}",
                            check_newlines=False,
                        )
                    )
            if include_notes and getattr(slide, "has_notes_slide", False):
                ntf = slide.notes_slide.notes_text_frame
                if ntf is not None:
                    for p_idx, para in enumerate(ntf.paragraphs, start=1):
                        findings.extend(
                            analyze_segment(
                                para.text,
                                f"Slide {s_idx}/Notes/P{p_idx}",
                                check_newlines=False,
                            )
                        )
        return findings

    raise ValueError(f"不支持的文件格式: {suffix}（仅支持 .txt / .md / .json / .pptx）")


def build_report(findings: list[Finding], target: str) -> dict[str, Any]:
    error_count = sum(1 for f in findings if f.level == "ERROR")
    warning_count = sum(1 for f in findings if f.level == "WARNING")
    return {
        "target": target,
        "summary": {
            "total": len(findings),
            "errors": error_count,
            "warnings": warning_count,
            "passed": error_count == 0,
        },
        "findings": [f.to_dict() for f in findings],
    }


def format_text_report(report: dict[str, Any]) -> str:
    s = report["summary"]
    lines = [
        f"[academic-humanizer-zh] Target: {report['target']}",
        f"Summary: total={s['total']}, errors={s['errors']}, warnings={s['warnings']}, passed={s['passed']}",
    ]
    for idx, item in enumerate(report["findings"], start=1):
        lines.append(
            f"  {idx}. [{item['level']}] {item['code']} @ {item['location']} | "
            f"match={item['matched_text']!r} | ctx={item['context']!r} -> {item['message']}"
        )
    return "\n".join(lines)


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="科研中文去 AI 味（WARNING）与科研规范红线（ERROR）检查工具"
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--text", type=str, help="待检查的纯文本字符串")
    group.add_argument("--file", type=str, help="待检查文件路径 (.txt/.md/.json/.pptx)")
    parser.add_argument(
        "--format",
        choices=("text", "json"),
        default=None,
        help="输出格式 (默认: text；若 --output 以 .json 结尾则自动默认为 json)",
    )
    parser.add_argument(
        "--include-notes",
        action="store_true",
        help="扫描 .pptx 时同步检查每页 Speaker Notes（备注栏）",
    )
    parser.add_argument(
        "--output",
        type=str,
        default=None,
        help="将报告写入指定文件路径，stdout 仅输出简短摘要",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="存在 ERROR 级红线违规时返回退出码 1",
    )
    args = parser.parse_args(argv)

    try:
        if args.text is not None:
            target = "<inline-text>"
            findings = check_text(args.text, target)
        else:
            path = Path(args.file)
            target = str(path)
            findings = check_file(path, include_notes=args.include_notes)
    except Exception as exc:  # noqa: BLE001
        sys.stderr.write(f"[ERROR] {exc}\n")
        return 2

    report = build_report(findings, target)
    fmt = args.format
    if fmt is None:
        if args.output and Path(args.output).suffix.lower() == ".json":
            fmt = "json"
        else:
            fmt = "text"

    rendered = (
        json.dumps(report, ensure_ascii=False, indent=2)
        if fmt == "json"
        else format_text_report(report)
    )

    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(rendered, encoding="utf-8")
        s = report["summary"]
        print(
            f"[academic-humanizer-zh] Report written to: {out_path} "
            f"(errors={s['errors']}, warnings={s['warnings']}, passed={s['passed']})"
        )
    else:
        print(rendered)

    if args.strict and report["summary"]["errors"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

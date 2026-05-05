#!/usr/bin/env python3
"""
本地校验 group_join_verify 的「同行 QQ + 核销码」规则（不启动 AstrBot）。

用法示例：
  python3 verify_rule.py --list
  python3 verify_rule.py --qq 10001 --code ABC123
  python3 verify_rule.py --excel /path/to/custom.xlsx --qq 10001 --code abc123

生成示例表（便于首次自测）：
  python3 verify_rule.py --write-sample ./codes.sample.xlsx

若修改了 main.py 中的读表逻辑，请同步更新本脚本中的 load_pairs 实现。

依赖 openpyxl（及读取 config 时的 PyYAML）。若系统 Python 未装依赖，可在插件目录执行：

  uv run --with openpyxl --with pyyaml python verify_rule.py --list

或用与 AstrBot 相同的虚拟环境里的 python 运行本脚本（保证与线上一致）。
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from typing import Any

_LABEL_CODE_RE = re.compile(
    r"(?:答案|答|Answer|核销码|校验码|邀请码)[:：]\s*(.+?)\s*$",
    re.IGNORECASE,
)

try:
    import yaml  # type: ignore
except ImportError:
    yaml = None  # type: ignore

_PLUGIN_DIR = os.path.dirname(os.path.abspath(__file__))

# 与 main.py 中缺省 config 一致；在未安装 PyYAML 时用于读表
_DEFAULT_FILE_CFG: dict[str, Any] = {
    "excel_path": "codes.xlsx",
    "allowed_group_ids": [],
    "reject_reason": "QQ 与核销码与登记信息不一致，请核对后重新申请。",
    "case_sensitive": False,
    "strip_answer": True,
    "cache_ttl_seconds": 30,
    "header_row": True,
    "qq_header": "qq",
    "code_header": "核销码",
    "qq_col_index": 0,
    "code_col_index": 1,
    "comment_parse": "auto",
    "log_reject_detail": False,
}


def _normalize_header_key(s: str) -> str:
    return str(s).strip().lower()


def _cell_to_qq_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
    if isinstance(val, int):
        return str(val)
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def _normalize_answer(text: str, file_cfg: dict[str, Any]) -> str:
    if file_cfg.get("strip_answer", True):
        text = text.strip()
    if not file_cfg.get("case_sensitive", False):
        text = text.lower()
    return text


def _comment_code_candidates(comment: str, file_cfg: dict[str, Any]) -> list[str]:
    mode = file_cfg.get("comment_parse", "auto")
    if mode == "full_only":
        return [comment] if comment else []
    seen: set[str] = set()
    out: list[str] = []

    def add(s: str) -> None:
        t = s.strip()
        if not t or t in seen:
            return
        seen.add(t)
        out.append(t)

    add(comment)
    for ln in comment.splitlines():
        add(ln)
    for tok in comment.split():
        add(tok)
    snapshot = list(out)
    for piece in snapshot:
        for ln in piece.splitlines():
            m = _LABEL_CODE_RE.search(ln.strip())
            if m:
                add(m.group(1))
        for m in _LABEL_CODE_RE.finditer(piece):
            add(m.group(1))
    return out


def match_pair(
    qq_applicant: str,
    pairs: frozenset[tuple[str, str]],
    comment: str,
    file_cfg: dict[str, Any],
) -> bool:
    if not qq_applicant:
        return False
    for cand in _comment_code_candidates(comment, file_cfg):
        an = _normalize_answer(cand, file_cfg)
        if an and (qq_applicant, an) in pairs:
            return True
    return False


def _resolve_excel_path(file_cfg: dict[str, Any], excel_override: str | None) -> str:
    if excel_override:
        return excel_override
    p = file_cfg.get("excel_path") or "codes.xlsx"
    if os.path.isabs(p):
        return p
    return os.path.join(_PLUGIN_DIR, p)


def _resolve_header_columns(
    file_cfg: dict[str, Any],
    header_row: tuple[Any, ...],
    idx_map: dict[str, int],
) -> tuple[int, int] | None:
    qq_want = _normalize_header_key(str(file_cfg.get("qq_header") or "qq"))
    code_want = _normalize_header_key(str(file_cfg.get("code_header") or "核销码"))

    def find_col(wanted: str) -> int | None:
        if wanted in idx_map:
            return idx_map[wanted]
        for key, col in idx_map.items():
            if not key:
                continue
            if wanted in key or key in wanted:
                return col
        return None

    qi = find_col(qq_want)
    ci = find_col(code_want)
    if qi is not None and ci is not None:
        return qi, ci
    labels = [str(x) if x is not None else "" for x in header_row]
    print(
        "错误: 无法在表头中解析列。",
        f"qq_header={qq_want!r} code_header={code_want!r} 实际表头={labels!r}",
        file=sys.stderr,
    )
    return None


def load_pairs(file_cfg: dict[str, Any], excel_override: str | None) -> frozenset[tuple[str, str]]:
    excel_path = _resolve_excel_path(file_cfg, excel_override)
    if not os.path.isfile(excel_path):
        print(f"错误: Excel 不存在: {excel_path}", file=sys.stderr)
        return frozenset()

    try:
        from openpyxl import load_workbook
    except ImportError:
        print("错误: 未安装 openpyxl，请执行: pip install openpyxl", file=sys.stderr)
        return frozenset()

    header_row_cfg = bool(file_cfg.get("header_row", True))
    pairs: set[tuple[str, str]] = set()
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if not rows:
        return frozenset()

    if header_row_cfg:
        hdr = rows[0]
        idx_map: dict[str, int] = {}
        if hdr:
            for i, cell in enumerate(hdr):
                if cell is None:
                    continue
                k = _normalize_header_key(str(cell))
                if k and k not in idx_map:
                    idx_map[k] = i
        resolved = _resolve_header_columns(file_cfg, hdr or (), idx_map)
        if resolved is None:
            return frozenset()
        qi, ci = resolved
        body = rows[1:]
    else:
        qi = int(file_cfg.get("qq_col_index", 0))
        ci = int(file_cfg.get("code_col_index", 1))
        if qi < 0 or ci < 0:
            print("错误: qq_col_index / code_col_index 不可为负数", file=sys.stderr)
            return frozenset()
        body = rows

    max_col = max(qi, ci)
    for row in body:
        if not row or len(row) <= max_col:
            continue
        qq_raw = _cell_to_qq_str(row[qi])
        code_raw = row[ci]
        if code_raw is None:
            continue
        norm_code = _normalize_answer(str(code_raw), file_cfg)
        if not qq_raw or not norm_code:
            continue
        pairs.add((qq_raw, norm_code))

    return frozenset(pairs)


def write_sample(path: str) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.append(["QQ", "核销码"])
    ws.append([10001, "ABC123"])
    ws.append([10002, "XYZ789"])
    ws.append([10003, "混合大小写Aa"])
    wb.save(path)
    print(f"已写入示例表: {path}")


def main() -> int:
    ap = argparse.ArgumentParser(description="校验加群 Excel QQ+核销码规则")
    ap.add_argument("--excel", help="覆盖 config 中的 excel_path")
    ap.add_argument("--list", action="store_true", help="列出已加载的 (QQ, 核销码) 对（最多 50 条）")
    ap.add_argument("--qq", help="模拟申请人的 QQ，与 --code 一起用于试匹配")
    ap.add_argument(
        "--code",
        help="模拟加群附言（可含多行或「QQ 空格 核销码」，与线上 comment 一致）",
    )
    ap.add_argument(
        "--write-sample",
        metavar="PATH",
        help="写入一份两列表头示例 xlsx 后退出",
    )
    args = ap.parse_args()

    if args.write_sample:
        write_sample(args.write_sample)
        return 0

    cfg_path = os.path.join(_PLUGIN_DIR, "config.yaml")
    file_cfg: dict[str, Any] = dict(_DEFAULT_FILE_CFG)
    if os.path.isfile(cfg_path):
        if yaml is None:
            print(
                "警告: 未安装 PyYAML，跳过 config.yaml；"
                "请 pip install PyYAML（或 AstrBot 运行环境内执行本脚本），"
                "或使用与插件一致的默认列配置 + --excel 指定表格。",
                file=sys.stderr,
            )
        else:
            with open(cfg_path, encoding="utf-8") as f:
                merged = yaml.safe_load(f) or {}
                file_cfg.update(merged)

    excel_path = _resolve_excel_path(file_cfg, args.excel)
    print(f"使用 Excel: {excel_path}")
    pairs = load_pairs(file_cfg, args.excel)
    print(f"有效 (QQ, 核销码) 行数（去重后）: {len(pairs)}")

    if args.list:
        for i, t in enumerate(sorted(pairs)):
            if i >= 50:
                print(f"... 其余 {len(pairs) - 50} 条省略")
                break
            print(f"  {t[0]!r}  +  {t[1]!r}")

    if args.qq is not None or args.code is not None:
        if args.qq is None or args.code is None:
            print("错误: 试匹配需同时提供 --qq 与 --code", file=sys.stderr)
            return 2
        qq = _cell_to_qq_str(args.qq)
        comment = str(args.code)
        if file_cfg.get("strip_answer", True):
            comment = comment.strip()
        hit = match_pair(qq, pairs, comment, file_cfg)
        cands = _comment_code_candidates(comment, file_cfg)
        print(f"试匹配: 申请人QQ={qq!r} comment_parse={file_cfg.get('comment_parse', 'auto')!r}")
        ex = _normalize_answer(cands[0], file_cfg) if cands else ""
        print(f"  附言候选数={len(cands)} 首候选规范化={ex!r}")
        print("结果:", "通过（插件会同意加群）" if hit else "不通过（插件会拒绝）")
        return 0 if hit else 1

    if not args.list and len(pairs) == 0:
        print("提示: 表为空或无法解析。可用 --write-sample ./codes.sample.xlsx 生成示例后，")
        print("      在 config.yaml 里把 excel_path 指过去，再执行本脚本。")
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

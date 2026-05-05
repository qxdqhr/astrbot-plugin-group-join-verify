"""QQ 加群申请校验：依赖 OneBot V11 的 request 事件（NapCat / Lagrange 等），官方机器人无此能力。"""

from __future__ import annotations

import os
import re
import time
from typing import Any

import yaml
from astrbot.api import logger
from astrbot.api.event import AstrMessageEvent, MessageEventResult
from astrbot.api.event.filter import (
    CustomFilter,
    EventMessageType,
    PlatformAdapterType,
    custom_filter,
    event_message_type,
    platform_adapter_type,
)
from astrbot.api.star import Context, Star
from astrbot.core.config import AstrBotConfig
from astrbot.core.platform.sources.aiocqhttp.aiocqhttp_message_event import (
    AiocqhttpMessageEvent,
)

_PLUGIN_DIR = os.path.dirname(os.path.abspath(__file__))

# 从「答案：」「核销码：」等标签后截取真实码（与入群问答附言格式一致）
_LABEL_CODE_RE = re.compile(
    r"(?:答案|答|Answer|核销码|校验码|邀请码)[:：]\s*(.+?)\s*$",
    re.IGNORECASE,
)


def _is_group_add_request(raw: dict[str, Any]) -> bool:
    return (
        raw.get("post_type") == "request"
        and raw.get("request_type") == "group"
        and raw.get("sub_type") == "add"
    )


def _normalize_header_key(s: str) -> str:
    return str(s).strip().lower()


def _cell_to_qq_str(val: Any) -> str:
    """将单元格中的 QQ 号转为可比较的字符串（处理数值型单元格）。"""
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


class _GroupJoinRequestFilter(CustomFilter):
    """仅匹配「用户主动申请加群」的 OneBot request 事件（非管理员邀请）。"""

    def filter(self, event: AstrMessageEvent, cfg: AstrBotConfig) -> bool:
        raw = getattr(event.message_obj, "raw_message", None)
        if not isinstance(raw, dict):
            return False
        return _is_group_add_request(raw)


class Main(Star):
    name = "group_join_verify"
    author = "local"
    desc = "加群申请 Excel QQ+核销码同行匹配自动审核（OneBot）"
    version = "1.2.2"

    def __init__(self, context: Context, config: dict | None = None) -> None:
        super().__init__(context, config)
        self._file_cfg: dict[str, Any] = {}
        self._pairs_mtime: float | None = None
        self._pairs_cache: frozenset[tuple[str, str]] | None = None
        self._pairs_cache_at: float = 0.0
        self._load_file_config()
        ep = self._resolve_excel_path()
        logger.info(
            f"[group_join_verify] 插件就绪 excel={ep} 存在={os.path.isfile(ep)} "
            f"log_reject_detail={self._file_cfg.get('log_reject_detail', True)}",
        )

    def _load_file_config(self) -> None:
        path = os.path.join(_PLUGIN_DIR, "config.yaml")
        if not os.path.isfile(path):
            logger.warning(f"[group_join_verify] 未找到 {path}，使用内置默认配置")
            self._file_cfg = {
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
                "log_reject_detail": True,
                "log_excel_reload": True,
            }
            return
        with open(path, encoding="utf-8") as f:
            self._file_cfg = yaml.safe_load(f) or {}

    def _resolve_excel_path(self) -> str:
        p = self._file_cfg.get("excel_path") or "codes.xlsx"
        if os.path.isabs(p):
            return p
        return os.path.join(_PLUGIN_DIR, p)

    def _allowed_groups(self) -> set[str]:
        ids = self._file_cfg.get("allowed_group_ids") or []
        return {str(x) for x in ids}

    def _resolve_header_columns(
        self,
        header_row: tuple[Any, ...],
        idx_map: dict[str, int],
    ) -> tuple[int, int] | None:
        qq_want = _normalize_header_key(str(self._file_cfg.get("qq_header") or "qq"))
        code_want = _normalize_header_key(
            str(self._file_cfg.get("code_header") or "核销码"),
        )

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
        logger.error(
            "[group_join_verify] 无法在表头中解析列，"
            f"qq_header={qq_want!r} code_header={code_want!r}，"
            f"实际表头={labels!r}",
        )
        return None

    def _load_pairs_from_excel(self) -> frozenset[tuple[str, str]]:
        excel_path = self._resolve_excel_path()
        if not os.path.isfile(excel_path):
            logger.error(f"[group_join_verify] Excel 不存在: {excel_path}")
            return frozenset()

        try:
            from openpyxl import load_workbook
        except ImportError:
            logger.error(
                "[group_join_verify] 缺少 openpyxl，请在插件目录执行: pip install -r requirements.txt",
            )
            return frozenset()

        header_row_cfg = bool(self._file_cfg.get("header_row", True))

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
            resolved = self._resolve_header_columns(hdr or (), idx_map)
            if resolved is None:
                return frozenset()
            qi, ci = resolved
            body = rows[1:]
        else:
            qi = int(self._file_cfg.get("qq_col_index", 0))
            ci = int(self._file_cfg.get("code_col_index", 1))
            if qi < 0 or ci < 0:
                logger.error("[group_join_verify] qq_col_index / code_col_index 不可为负数")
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
            norm_code = self._normalize_answer(str(code_raw))
            if not qq_raw or not norm_code:
                continue
            pairs.add((qq_raw, norm_code))

        return frozenset(pairs)

    def _get_valid_pairs(self) -> frozenset[tuple[str, str]]:
        excel_path = self._resolve_excel_path()
        ttl = float(self._file_cfg.get("cache_ttl_seconds") or 30)
        try:
            mtime = os.path.getmtime(excel_path)
        except OSError:
            mtime = None

        now = time.monotonic()
        if (
            self._pairs_cache is not None
            and mtime == self._pairs_mtime
            and (now - self._pairs_cache_at) < ttl
        ):
            return self._pairs_cache

        self._pairs_cache = self._load_pairs_from_excel()
        self._pairs_mtime = mtime
        self._pairs_cache_at = now
        if self._file_cfg.get("log_excel_reload", True):
            logger.info(
                f"[group_join_verify] Excel 缓存已刷新 path={self._resolve_excel_path()} "
                f"pairs={len(self._pairs_cache)} mtime={mtime}",
            )
        return self._pairs_cache

    def _normalize_answer(self, text: str) -> str:
        if self._file_cfg.get("strip_answer", True):
            text = text.strip()
        if not self._file_cfg.get("case_sensitive", False):
            text = text.lower()
        return text

    def _comment_code_candidates(self, comment: str) -> list[str]:
        """从加群附言中提取待匹配的核销码候选（整段 / 分行 / 分词）。"""
        mode = self._file_cfg.get("comment_parse", "auto")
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

        # 问答式附言：「问题：… / 答案：6AGF」——整行规范化后不是纯码，需从标签后抽取
        snapshot = list(out)
        for piece in snapshot:
            for ln in piece.splitlines():
                m = _LABEL_CODE_RE.search(ln.strip())
                if m:
                    add(m.group(1))
            for m in _LABEL_CODE_RE.finditer(piece):
                add(m.group(1))
        return out

    def _match_pair(
        self,
        qq_applicant: str,
        valid: frozenset[tuple[str, str]],
        comment: str,
    ) -> bool:
        if not qq_applicant:
            return False
        for cand in self._comment_code_candidates(comment):
            an = self._normalize_answer(cand)
            if an and (qq_applicant, an) in valid:
                return True
        return False

    def _extract_join_comment(self, raw: dict[str, Any]) -> tuple[str, str, str]:
        """返回 (用于匹配的附言, API 原始 comment, API 原始 message)。匹配前可对附言 strip。"""
        c_raw = raw.get("comment")
        m_raw = raw.get("message")
        c0 = c_raw if isinstance(c_raw, str) else ("" if c_raw is None else str(c_raw))
        m0 = m_raw if isinstance(m_raw, str) else ("" if m_raw is None else str(m_raw))
        if self._file_cfg.get("strip_answer", True):
            c1, m1 = c0.strip(), m0.strip()
        else:
            c1, m1 = c0, m0
        use = c1 if c1 else m1
        return use, c0, m0

    def _log_reject_diagnostics(
        self,
        *,
        raw: dict[str, Any],
        gid: str,
        qq_applicant: str,
        comment: str,
        comment_raw: str,
        message_raw: str,
        valid: frozenset[tuple[str, str]],
    ) -> None:
        excel_path = self._resolve_excel_path()
        codes_for_qq = sorted({code for q, code in valid if q == qq_applicant})
        has_qq = bool(codes_for_qq)
        cands = self._comment_code_candidates(comment)
        tried = []
        seen: set[str] = set()
        for cand in cands:
            an = self._normalize_answer(cand)
            if an and an not in seen:
                seen.add(an)
                tried.append(an)

        logger.info(
            f"[group_join_verify] 拒绝诊断 group={gid} user={qq_applicant} "
            f"excel={excel_path} pairs_total={len(valid)} qq_in_excel={has_qq} "
            f"table_code_norm={codes_for_qq!r} tried_code_norm={tried!r} "
            f"comment_len={len(comment)} candidates_raw={len(cands)} "
            f"parse={self._file_cfg.get('comment_parse', 'auto')!r}",
        )

        if self._file_cfg.get("log_reject_detail", True):
            prev = repr(comment[:240]) if comment else "(空)"
            logger.info(
                f"[group_join_verify] 拒绝详情(附言): merged={prev} "
                f"raw_comment={comment_raw!r} raw_message={message_raw!r}",
            )
            interesting = {
                k: raw.get(k)
                for k in (
                    "post_type",
                    "request_type",
                    "sub_type",
                    "group_id",
                    "user_id",
                    "invitor_id",
                    "flag",
                )
            }
            logger.info(f"[group_join_verify] 拒绝详情(raw摘要): {interesting!r}")

    @custom_filter(_GroupJoinRequestFilter, False)
    @platform_adapter_type(PlatformAdapterType.AIOCQHTTP)
    @event_message_type(EventMessageType.GROUP_MESSAGE, priority=50_000)
    async def verify_group_join_request(self, event: AstrMessageEvent) -> None:
        raw = getattr(event.message_obj, "raw_message", None)
        if not isinstance(raw, dict) or not _is_group_add_request(raw):
            return

        allowed = self._allowed_groups()
        gid = str(raw.get("group_id", ""))
        if allowed and gid not in allowed:
            return

        if not isinstance(event, AiocqhttpMessageEvent):
            logger.warning("[group_join_verify] 非 aiocqhttp 事件，跳过")
            return

        comment, comment_api, message_api = self._extract_join_comment(raw)

        valid = self._get_valid_pairs()
        qq_applicant = _cell_to_qq_str(raw.get("user_id"))
        ok = self._match_pair(qq_applicant, valid, comment)

        flag = raw.get("flag")
        sub_type = raw.get("sub_type") or "add"
        if not flag:
            logger.error("[group_join_verify] 事件中缺少 flag，无法处理申请")
            event.stop_event()
            return

        reject_reason = str(
            self._file_cfg.get("reject_reason")
            or "QQ 与核销码与登记信息不一致，请核对后重新申请。",
        )

        try:
            if ok:
                await event.bot.set_group_add_request(
                    flag=flag,
                    sub_type=sub_type,
                    approve=True,
                )
                logger.info(
                    f"[group_join_verify] 已同意加群申请 group={gid} user={raw.get('user_id')} qq+code_ok",
                )
            else:
                await event.bot.set_group_add_request(
                    flag=flag,
                    sub_type=sub_type,
                    approve=False,
                    reason=reject_reason[:120],
                )
                logger.info(
                    f"[group_join_verify] 已拒绝加群申请 group={gid} user={raw.get('user_id')}",
                )
                self._log_reject_diagnostics(
                    raw=raw,
                    gid=gid,
                    qq_applicant=qq_applicant,
                    comment=comment,
                    comment_raw=comment_api,
                    message_raw=message_api,
                    valid=valid,
                )
        except Exception as e:
            logger.exception(f"[group_join_verify] set_group_add_request 失败: {e}")
            event.set_result(
                MessageEventResult().message(f"[group_join_verify] 处理失败: {e}"),
            )

        event.stop_event()

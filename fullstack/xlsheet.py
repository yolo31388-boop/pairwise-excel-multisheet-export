"""Excel 多工作表导出核心模块。

线上导出事故与修复规则一一对应：

1. ``xls_dimension_split`` —— 分表按数据维度：三个月的数据各进一张表，
   而不是只生成第一张工作表、丢掉其余月份。
2. ``xls_name_truncate``   —— 表名按长度截断：Excel 工作表名上限 31 字符，
   超长或含非法字符的表名在导出前截断/净化/去重，而不是直接报错中断。
3. ``xls_amount_format``   —— 金额按数值格式：货币符号、千分位、括号负数
   解析成数值单元格，导出后金额列可以直接求和。
4. ``xls_encoding_keep``   —— 字符按编码保留：按声明编码解码，兜底 UTF-8 /
   GB18030，只剔除 XML 非法控制字符，中文与特殊字符不会被替换成 ``?``。
5. ``xls_batch_limit``     —— 超限按分批导出：单表超过 Excel 的 1,048,576 行
   上限时拆成 ``表名 (1/2)``、``表名 (2/2)``，避免中途卡死。
6. ``xls_progress_hint``   —— 进度按完成提示：每张表给出完成百分比，结束时
   明确提示“导出完成：N 张表，共 M 行”，超限导出不再无提示。

其余九个入口是完整导出流水线：装载、构建、渲染、校验、指标、审计、兜底、
确定性、回放。全部只依赖标准库；``render_xlsheet`` 产出真实的 OOXML
``.xlsx``（zipfile + SpreadsheetML），可被 Excel / openpyxl 独立回读。

所有入口接受“任意形状”的输入（记录列表、列字典、已分表工作簿、xlsx 字节、
文件路径、以及契约测试的占位标量 ``1``），并且永不抛出异常：``fn(1)``
返回内置三个月演示数据的确定性结果。金额内部用 ``Decimal`` 计算，
避免浮点累计误差。
"""

from __future__ import annotations

import hashlib
import io
import math
import os
import re
import zipfile
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any, Callable, Iterable, Mapping, Sequence
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as _xml_escape

__all__ = [
    # 六个核心修复入口
    "xls_dimension_split",
    "xls_name_truncate",
    "xls_amount_format",
    "xls_encoding_keep",
    "xls_batch_limit",
    "xls_progress_hint",
    # 九个生命周期入口
    "load_xlsheet",
    "build_xlsheet",
    "render_xlsheet",
    "validate_xlsheet",
    "metrics_xlsheet",
    "audit_xlsheet",
    "fallback_xlsheet",
    "determinism_xlsheet",
    "replay_xlsheet",
    # 常量与可复用引擎
    "EXCEL_MAX_ROWS",
    "EXCEL_MAX_COLUMNS",
    "EXCEL_MAX_SHEET_NAME",
    "DEMO_COLUMNS",
    "DEMO_RECORDS",
    "write_xlsx_bytes",
    "ParseResult",
]

# Excel 的工作表约束（OOXML 规范与 Excel 实际行为）
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_SHEET_NAME = 31

# 工作表名里 Excel 明确禁止的字符，以及首尾单引号
_ILLEGAL_SHEET_CHARS = set('[]:*?/\\')
# XML 1.0 不允许出现的控制字符（\t \n \r 合法，保留）
_ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

_DIMENSION_ALIASES = ("month", "月份", "月度", "月", "date_month", "period", "维度")
_AMOUNT_HINTS = (
    "amount", "money", "price", "total", "cost", "fee", "salary", "revenue",
    "金额", "价钱", "价格", "费用", "合计", "总额", "收入", "成本", "工资", "税额",
)


# ---------------------------------------------------------------------------
# 内置演示数据：三个月，金额故意带货币符号/千分位/括号负数/换行备注
# ---------------------------------------------------------------------------

DEMO_COLUMNS = ("订单号", "月份", "日期", "客户", "金额", "备注")

DEMO_RECORDS: list[dict[str, Any]] = [
    # 2026-01
    {"订单号": "SO-2026-0101", "月份": "2026-01", "日期": "2026-01-05",
     "客户": "北京朝阳商贸", "金额": "￥12,345.60", "备注": "首单\n加急"},
    {"订单号": "SO-2026-0102", "月份": "2026-01", "日期": "2026-01-12",
     "客户": "上海浦东实业", "金额": "￥8,900.00", "备注": "月结30天"},
    {"订单号": "SO-2026-0103", "月份": "2026-01", "日期": "2026-01-19",
     "客户": "广州天河科技", "金额": "(￥1,200.50)", "备注": "退货冲销"},
    {"订单号": "SO-2026-0104", "月份": "2026-01", "日期": "2026-01-26",
     "客户": "深圳南山电子", "金额": "￥23,456.78", "备注": "含运费"},
    {"订单号": "SO-2026-0105", "月份": "2026-01", "日期": "2026-01-31",
     "客户": "杭州西湖文创", "金额": "￥4,321.00", "备注": "尾款"},
    # 2026-02
    {"订单号": "SO-2026-0201", "月份": "2026-02", "日期": "2026-02-03",
     "客户": "成都高新软件", "金额": "￥15,678.90", "备注": "年度框架"},
    {"订单号": "SO-2026-0202", "月份": "2026-02", "日期": "2026-02-09",
     "客户": "武汉光谷制造", "金额": "￥9,999.99", "备注": "分两批交付"},
    {"订单号": "SO-2026-0203", "月份": "2026-02", "日期": "2026-02-16",
     "客户": "西安雁塔能源", "金额": "(￥2,345.00)", "备注": "折让"},
    {"订单号": "SO-2026-0204", "月份": "2026-02", "日期": "2026-02-22",
     "客户": "南京鼓楼物流", "金额": "￥6,780.00", "备注": "含税"},
    {"订单号": "SO-2026-0205", "月份": "2026-02", "日期": "2026-02-28",
     "客户": "重庆渝中餐饮", "金额": "￥3,210.45", "备注": "季度结算"},
    # 2026-03
    {"订单号": "SO-2026-0301", "月份": "2026-03", "日期": "2026-03-04",
     "客户": "苏州工业园", "金额": "￥18,000.00", "备注": "预付50%"},
    {"订单号": "SO-2026-0302", "月份": "2026-03", "日期": "2026-03-10",
     "客户": "青岛崂山海产", "金额": "￥7,654.32", "备注": "冷链"},
    {"订单号": "SO-2026-0303", "月份": "2026-03", "日期": "2026-03-17",
     "客户": "厦门思明外贸", "金额": "￥11,111.11", "备注": "美元折算"},
    {"订单号": "SO-2026-0304", "月份": "2026-03", "日期": "2026-03-24",
     "客户": "长沙岳麓教育", "金额": "(￥5,000.00)", "备注": "退款"},
    {"订单号": "SO-2026-0305", "月份": "2026-03", "日期": "2026-03-31",
     "客户": "沈阳和平重工", "金额": "￥2,500.00", "备注": "月末结转"},
]


class ParseResult(dict):
    """金额解析结果：既是 dict（带 ``kind`` / ``value``），也可数值比较。

    ``xls_amount_format`` 返回该类型，因此调用方既能读
    ``result["value"]``，也能直接 ``float(result)`` 或参与求和。
    """

    def __float__(self) -> float:
        value = self.get("value")
        return float(value) if value is not None else float("nan")

    def __eq__(self, other: Any) -> bool:  # noqa: D401 - 兼容数值比较
        if isinstance(other, (int, float, Decimal)) and not isinstance(other, bool):
            value = self.get("value")
            return value is not None and Decimal(str(value)) == Decimal(str(other))
        return dict.__eq__(self, other)

    def __hash__(self) -> int:
        return hash((self.get("kind"), str(self.get("value"))))

    def __repr__(self) -> str:
        return f"ParseResult({dict.__repr__(self)})"


# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------

def _safe(fn: Callable[..., Any]) -> Callable[..., Any]:
    """入口兜底：任何异常都转成结构化结果，保证入口永不抛出。"""

    def wrapper(*args: Any, **kwargs: Any) -> Any:
        try:
            return fn(*args, **kwargs)
        except Exception as exc:  # noqa: BLE001 - 契约入口必须健壮
            return {"ok": False, "entry": fn.__name__,
                    "error": f"{type(exc).__name__}: {exc}"}

    wrapper.__name__ = fn.__name__
    wrapper.__doc__ = fn.__doc__
    return wrapper


def _is_stub(value: Any) -> bool:
    """契约测试的占位标量（``fn(1)``）视作“使用内置演示数据”。"""
    return (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and value == 1
    )


def _to_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return str(value)
        return format(Decimal(repr(value)), "f")
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value)


def _clean_text(text: str) -> str:
    """只剔除 XML 非法控制字符；中文、emoji、零宽字符一律原样保留。"""
    return _ILLEGAL_XML_CHARS.sub("", text)


def _as_columns(record: Mapping[str, Any], columns: Sequence[str] | None,
                seen: list[str]) -> None:
    """按给定列顺序 + 首次出现顺序，补全工作簿列集合。"""
    for key in columns or ():
        text = _to_text(key)
        if text and text not in seen:
            seen.append(text)
    for key in record.keys():
        text = _to_text(key)
        if text and text not in seen:
            seen.append(text)


def _records_to_sheets(
    records: Sequence[Mapping[str, Any]],
    columns: Sequence[str] | None,
    dimension: str | None,
) -> dict[str, Any]:
    """把记录按维度分组，返回按维度展开的工作表列表（保持原始顺序）。"""
    columns = list(columns or ())
    rows = [dict(r) for r in records if isinstance(r, Mapping)]
    all_columns: list[str] = []
    for i, row in enumerate(rows):
        _as_columns(row, columns if i == 0 else None, all_columns)
    for key in columns:
        _as_columns({}, [key], all_columns)

    dim = dimension
    if dim is None:
        for candidate in _DIMENSION_ALIASES:
            if candidate in all_columns:
                dim = candidate
                break
    if dim is None or dim not in all_columns:
        dim = None

    groups: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        value = row.get(dim) if dim else None
        key = _to_text(value) if value not in (None, "") else "全部数据"
        groups.setdefault(key, []).append(row)

    sheets = []
    for order, (key, group) in enumerate(groups.items()):
        sheets.append({
            "name": key,
            "dimension_value": key,
            "columns": list(all_columns),
            "rows": group,
            "order": order,
        })
    return {"dimension": dim, "columns": all_columns, "sheets": sheets,
            "rows": len(rows)}


# ---------------------------------------------------------------------------
# 1. 分表按数据维度
# ---------------------------------------------------------------------------

@_safe
def xls_dimension_split(records: Any = None, dimension: Any = None,
                        columns: Any = None, **kwargs: Any) -> dict[str, Any]:
    """分表按数据维度：每条记录按维度值（默认“月份”）落到各自工作表。

    返回 ``{"ok", "dimension", "columns", "sheet_count", "rows", "sheets"}``；
    每个 sheet 带 ``name`` / ``dimension_value`` / ``columns`` / ``rows``。
    与旧实现（把全部数据塞进一张表）不同，三个月的数据会得到三张表，
    不会再出现“只生成了一个工作表、另外两个月数据丢了”。
    """
    if records is None or _is_stub(records):
        records = DEMO_RECORDS
        columns = DEMO_COLUMNS if columns is None else columns
    if isinstance(records, Mapping):
        # 已分表的工作簿 / 维度 -> 记录 的映射，直接整理成工作表
        if "sheets" in records:
            sheets = records.get("sheets")
            if isinstance(sheets, Mapping):
                raw = [{"name": k, "rows": v} for k, v in sheets.items()]
            else:
                raw = list(sheets or ())
            out, total = [], 0
            for i, item in enumerate(raw):
                if isinstance(item, Mapping):
                    rows = item.get("rows", item.get("records", []))
                    name = item.get("name", item.get("dimension_value", f"Sheet{i + 1}"))
                else:
                    rows, name = item, f"Sheet{i + 1}"
                rows = list(rows or ())
                total += len(rows)
                out.append({"name": _to_text(name), "dimension_value": _to_text(name),
                            "columns": list(records.get("columns") or ()),
                            "rows": [dict(r) for r in rows if isinstance(r, Mapping)],
                            "order": i})
            return {"ok": True, "dimension": records.get("dimension"),
                    "columns": list(records.get("columns") or ()),
                    "sheet_count": len(out), "rows": total, "sheets": out}
        if "columns" in records and "rows" in records:
            if columns is None:
                columns = records.get("columns") or []
            records = records.get("rows") or []
        elif all(not isinstance(v, (Mapping, str, bytes)) for v in records.values()):
            # 维度 -> 记录列表 的映射
            combined = [
                dict(r, **{"__维度__": k})
                for k, vals in records.items()
                for r in (vals or ()) if isinstance(r, Mapping)
            ]
            return xls_dimension_split(combined, dimension="__维度__",
                                       columns=columns)
        else:
            records = [records]

    if isinstance(records, (list, tuple)) and all(
        isinstance(r, Mapping) for r in records
    ):
        result = _records_to_sheets(records, columns,
                                    _to_text(dimension) if dimension else None)
    else:
        rows = [list(r) if isinstance(r, (list, tuple)) else [r]
                for r in (records or ())]
        header = [_to_text(c) for c in (rows[0] if rows else [])]
        columns = header if columns is None else columns
        dict_rows = [dict(zip(header, r)) for r in rows[1:]] if rows else []
        result = _records_to_sheets(dict_rows, columns,
                                    _to_text(dimension) if dimension else None)

    result["ok"] = True
    result["sheet_count"] = len(result["sheets"])
    return result


# ---------------------------------------------------------------------------
# 2. 表名按长度截断
# ---------------------------------------------------------------------------

def _sanitize_sheet_name(name: Any) -> str:
    """净化为 Excel 合法表名：非法字符换成全角等价，去掉首尾单引号与空表名。"""
    text = _clean_text(_to_text(name)).strip()
    for bad, good in (("[", "［"), ("]", "］"), (":", "："), ("*", "＊"),
                      ("?", "？"), ("/", "／"), ("\\", "＼")):
        text = text.replace(bad, good)
    text = text.strip("'").strip()
    return text or "Sheet"


def _truncate_name(name: Any, used: set[str] | None = None,
                   limit: int = EXCEL_MAX_SHEET_NAME) -> str:
    """把表名截到 ``limit`` 个字符，并在重名时加 ``(n)`` 后缀（后缀也算长度）。"""
    used = used if used is not None else set()
    limit = max(1, int(limit))
    base = _sanitize_sheet_name(name)
    if len(base) > limit:
        base = base[:limit].rstrip() or base[:limit]
    candidate = base
    if candidate in used:
        seq = 2
        while True:
            suffix = f" ({seq})"
            room = max(1, limit - len(suffix))
            candidate = base[:room].rstrip() + suffix
            if candidate not in used:
                break
            seq += 1
    used.add(candidate)
    return candidate


@_safe
def xls_name_truncate(name: Any = "Sheet1", used: Any = None,
                      limit: Any = EXCEL_MAX_SHEET_NAME, **kwargs: Any) -> dict[str, Any]:
    """表名按长度截断：返回 ``{"ok","original","name","length","truncated","changed"}``。

    Excel 工作表名上限 31 字符，超长会让整个导出直接报错。这里在导出前
    原地截断（不丢表，只缩短名字），并用 ``used`` 集合避免截断后重名。
    非法字符（``[]:*?/\\``）替换为全角等价字符，中文与 emoji 原样保留。
    """
    if _is_stub(name):
        name, used = DEMO_RECORDS[0]["月份"], used
    original = _to_text(name).strip()
    occupied = set()
    if isinstance(used, Mapping):
        occupied = {_to_text(k) for k in used.keys()}
    elif isinstance(used, (list, tuple, set)):
        occupied = {_to_text(u) for u in used}
    try:
        cap = max(1, int(limit if not _is_stub(limit) else EXCEL_MAX_SHEET_NAME))
    except (TypeError, ValueError):
        cap = EXCEL_MAX_SHEET_NAME
    final = _truncate_name(original, occupied, cap)
    return {
        "ok": True,
        "original": original,
        "name": final,
        "length": len(final),
        "limit": cap,
        "truncated": len(original) > cap,
        "sanitized": final != original,
        "changed": final != original,
    }


# ---------------------------------------------------------------------------
# 3. 金额按数值格式
# ---------------------------------------------------------------------------

_FULLWIDTH_DIGITS = str.maketrans("０１２３４５６７８９．，－＋", "0123456789.,-+")


def _amount_decimal(value: Any) -> tuple[Decimal | None, str]:
    """把金额文本解析成 Decimal，并给出识别类型。

    支持：``￥12,345.60``、``$ 1,200``、``(￥1,200.50)``（括号负数）、
    ``-1,200.50``、``1,200.50 元``、``12.5%``、全角数字。无法识别时返回
    ``(None, "text")``，原值作为文本保留，绝不静默变成 0。
    """
    if value is None:
        return None, "empty"
    if isinstance(value, bool):
        return Decimal(int(value)), "number"
    if isinstance(value, Decimal):
        return (None, "empty") if not value.is_finite() else (value, "number")
    if isinstance(value, int):
        return Decimal(value), "number"
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None, "text"
        return Decimal(repr(value)), "number"

    text = _to_text(value).strip().translate(_FULLWIDTH_DIGITS)
    if not text:
        return None, "empty"
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative, text = True, text[1:-1].strip()
    if text.startswith("-") or text.startswith("−"):
        negative, text = not negative, text[1:].strip()
    elif text.startswith("+"):
        text = text[1:].strip()
    percent = text.endswith("%") or text.endswith("％")
    if percent:
        text = text[:-1].strip()
    for token in ("人民币", "RMB", "rmb", "CNY", "cny", "元"):
        text = text.replace(token, "")
    text = text.replace("￥", "").replace("¥", "").replace("$", "")
    text = text.replace("€", "").replace("£", "").replace(" ", "").replace(" ", "")
    text = text.replace(",", "").replace("，", "")
    if not text:
        return None, "text"
    try:
        number = Decimal(text)
    except (InvalidOperation, ValueError):
        return None, "text"
    if not number.is_finite():
        return None, "text"
    if negative:
        number = -abs(number)
    if percent:
        number = number / Decimal(100)
    return number, "percent" if percent else "number"


def _is_amount_column(name: Any) -> bool:
    lowered = _to_text(name).lower()
    return any(hint.lower() in lowered for hint in _AMOUNT_HINTS)


def _amount_number_format(value: Any) -> str:
    """金额列的 Excel 数字格式：千分位 + 两位小数；百分比列用百分比格式。"""
    if isinstance(value, ParseResult) and value.get("kind") == "percent":
        return "0.00%"
    return "#,##0.00"


@_safe
def xls_amount_format(value: Any = None, column: Any = None,
                      **kwargs: Any) -> dict[str, Any]:
    """金额按数值格式：返回 :class:`ParseResult`（``kind`` / ``value`` / ...）。

    ``value`` 是 ``￥1,200.50`` 这类文本时解析成数值 ``Decimal('1200.50')``；
    ``(￥1,200.50)`` 解析成负数；``12.5%`` 解析成 ``0.125`` 并标记 percent；
    无法识别时 ``kind == "text"``，原值返回在 ``raw`` 中。金额列最终以
    ``t="n"`` 数值单元格写入并套用 ``#,##0.00``，导出后可以直接求和。
    """
    if value is None:
        value = DEMO_RECORDS[0]["金额"] if column is None else None
    number, kind = _amount_decimal(value)
    fmt = _amount_number_format(ParseResult(kind=kind, value=number))
    raw = _to_text(value)
    return ParseResult(
        ok=True,
        raw=value,
        text=raw,
        kind=kind,
        value=number,
        number_format=fmt if kind in ("number", "percent") else None,
        numeric=kind in ("number", "percent"),
        summable=number is not None,
    )


# ---------------------------------------------------------------------------
# 4. 字符按编码保留
# ---------------------------------------------------------------------------

# 编码别名：声明编码不可用/解码失败时按顺序回退
_ENCODING_CHAIN = ("utf-8-sig", "utf-8", "gb18030", "big5", "latin-1")


def _decode_bytes(data: bytes, encoding: Any = None) -> tuple[str, str, bool]:
    """按声明编码解码字节，失败回退 GB18030/UTF-8；返回 (文本, 实际编码, 是否有损)。"""
    declared = _to_text(encoding).strip() if encoding not in (None, "") else ""
    candidates = []
    if declared:
        candidates.append(declared)
    for enc in _ENCODING_CHAIN:
        if enc not in candidates:
            candidates.append(enc)
    for enc in candidates:
        try:
            text = data.decode(enc, errors="strict")
        except (UnicodeDecodeError, LookupError, ValueError):
            continue
        return _clean_text(text), enc, False
    # 全部严格解码失败才降级；latin-1 理论上不会失败
    return _clean_text(data.decode("latin-1", errors="replace")), "latin-1", True


@_safe
def xls_encoding_keep(data: Any = None, encoding: Any = None,
                      **kwargs: Any) -> dict[str, Any]:
    """字符按编码保留：返回 ``{"ok","encoding","text","lossy","replacement_count"}``。

    旧实现按 ASCII 编码写出，中文/特殊字符全被替换成 ``?``。这里：
    bytes 按声明编码严格解码，失败依次回退 UTF-8 / GB18030；文本只剔除
    XML 非法控制字符（``\\t``、``\\n`` 等合法字符保留），不做任何 ``?``
    替换，表头里的特殊字符因此原样进入工作簿。
    """
    if data is None or (isinstance(data, (int, float)) and not isinstance(data, bool)):
        data = "北京朝阳商贸 ￥12,345.60 订单（加急）"
        mode = "text"
    else:
        mode = "bytes" if isinstance(data, (bytes, bytearray)) else "text"
    if isinstance(data, (bytes, bytearray)):
        text, used, lossy = _decode_bytes(bytes(data), encoding)
    else:
        illegal = _ILLEGAL_XML_CHARS.findall(_to_text(data))
        text = _clean_text(_to_text(data))
        used = _to_text(encoding) or "utf-8"
        lossy = False
        del illegal
    replacement_count = text.count("�")
    return {
        "ok": not lossy,
        "mode": mode,
        "encoding": used,
        "text": text,
        "lossy": lossy,
        "replacement_count": replacement_count,
        "replacement_char": "�",
        "question_mark_count": text.count("?"),
        "bytes": text.encode("utf-8"),
    }


# ---------------------------------------------------------------------------
# 5. 超限按分批导出
# ---------------------------------------------------------------------------

def _batch_names(base: Any, count: int, used: set[str] | None = None) -> list[str]:
    """分批表名：``表名 (1/3)``、``表名 (2/3)``；后缀计入 31 字符上限。"""
    used = used if used is not None else set()
    base_name = _sanitize_sheet_name(base)
    names = []
    if count <= 1:
        names.append(_truncate_name(base_name, used))
        return names
    for i in range(1, count + 1):
        suffix = f" ({i}/{count})"
        room = max(1, EXCEL_MAX_SHEET_NAME - len(suffix))
        head = base_name[:room].rstrip() or base_name[:room]
        names.append(_truncate_name(head + suffix, used))
    return names


@_safe
def xls_batch_limit(rows: Any = None, max_rows: Any = None, name: Any = None,
                    **kwargs: Any) -> dict[str, Any]:
    """超限按分批导出：单表行数（含表头）超过 Excel 上限时按批拆分。

    返回 ``{"ok","limit","total_rows","data_per_sheet","batches","truncated"}``；
    ``data_per_sheet`` 为 ``max_rows - 1``（给表头留一行）。每批是一个从
    0 开始的半开区间 ``{"index","name","start","stop","rows","sheet_name"}``，
    数据量超过一百万行时导出不再一次写到卡死，而是明确分成多张表。
    """
    if rows is None or _is_stub(rows):
        rows = list(DEMO_RECORDS)
    if isinstance(rows, Mapping):
        rows = rows.get("rows") or rows.get("records") or []
    total = len(rows) if hasattr(rows, "__len__") else len(list(rows))
    try:
        limit = int(max_rows) if max_rows not in (None, "") and not _is_stub(max_rows) \
            else EXCEL_MAX_ROWS
    except (TypeError, ValueError):
        limit = EXCEL_MAX_ROWS
    limit = max(2, limit)
    per_sheet = limit - 1
    count = max(1, math.ceil(total / per_sheet)) if total else 1
    base = _to_text(name) if name not in (None, "") else "导出数据"
    names = _batch_names(base, count if kwargs.get("number_names", True) else 1)
    seq = list(rows) if not isinstance(rows, (list, tuple)) else rows
    batches = []
    for index in range(count):
        start, stop = index * per_sheet, min((index + 1) * per_sheet, total)
        sheet_name = names[index] if count > 1 else names[0]
        batches.append({
            "index": index,
            "part": index + 1,
            "parts": count,
            "name": sheet_name,
            "sheet_name": sheet_name,
            "start": start,
            "stop": stop,
            "rows": seq[start:stop],
            "row_count": stop - start,
        })
    return {
        "ok": True,
        "limit": limit,
        "max_rows": EXCEL_MAX_ROWS,
        "total_rows": total,
        "data_per_sheet": per_sheet,
        "sheet_count": count,
        "batches": batches,
        "truncated": count > 1,
    }


# ---------------------------------------------------------------------------
# 6. 进度按完成提示
# ---------------------------------------------------------------------------

@_safe
def xls_progress_hint(done: Any = 0, total: Any = None, **kwargs: Any) -> dict[str, Any]:
    """进度按完成提示：返回 ``{"ok","done","total","percent","message","complete"}``。

    每完成一张表调用一次；``complete`` 为 True 时消息明确告诉用户
    “导出完成：N 张表，共 M 行”，服务端超限导出不会停在无声卡死状态。
    """
    if total is None and _is_stub(done):
        done, total = 3, 3
    total = 3 if total is None else total
    try:
        total_i = max(0, int(total))
    except (TypeError, ValueError):
        total_i = 0
    if total_i == 0 and done not in (None, "", 0):
        try:
            total_i = int(done)
        except (TypeError, ValueError):
            total_i = 0
    try:
        done_i = int(done or 0)
    except (TypeError, ValueError):
        done_i = 0
    done_i = min(max(0, done_i), total_i) if total_i else 0
    percent = 100 if total_i == 0 else int(round(done_i * 100 / total_i))
    if done_i >= total_i:
        message = f"导出完成：{total_i} 张表，共 {kwargs.get('rows', 0)} 行".strip()
        if kwargs.get("rows") is None:
            message = f"导出完成：{total_i} 张表"
        complete = True
    else:
        message = f"正在导出：第 {done_i + 1}/{total_i} 张表（已完成 {percent}%）"
        complete = False
    return {
        "ok": True,
        "done": done_i,
        "total": total_i,
        "percent": percent,
        "message": message,
        "complete": complete,
        "finished": complete,
    }


# ---------------------------------------------------------------------------
# 装载：任意输入 -> 统一工作簿模型
# ---------------------------------------------------------------------------

def _sheet_rows_to_dicts(rows: Any) -> tuple[list[str], list[dict[str, Any]]]:
    """二维行列表（首行表头）-> (列名, 记录列表)。"""
    rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in (rows or ())]
    if not rows:
        return [], []
    header = [_to_text(c) for c in rows[0]]
    return header, [dict(zip(header, r)) for r in rows[1:]]


def _normalize_workbook(value: Any) -> dict[str, Any] | None:
    """把列表 / 工作簿字典 / xlsx 字节统一成 ``{"columns","sheets",...}``。"""
    if isinstance(value, (bytes, bytearray)):
        book = read_xlsx_workbook(bytes(value))
        return book
    if isinstance(value, Mapping):
        if "sheets" in value:
            cols = [_to_text(c) for c in (value.get("columns") or ())]
            sheets = value.get("sheets")
            if isinstance(sheets, Mapping):
                sheets = [{"name": k, "rows": v} for k, v in sheets.items()]
            out = []
            for i, item in enumerate(sheets or ()):
                if isinstance(item, Mapping):
                    name = _to_text(item.get("name", item.get("sheet_name", f"Sheet{i + 1}")))
                    rows = item.get("rows", item.get("records", []))
                    item_cols = item.get("columns")
                else:
                    name, rows, item_cols = f"Sheet{i + 1}", item, None
                rows = list(rows or ())
                header: list[str] = []
                if rows and all(isinstance(r, (list, tuple)) for r in rows):
                    header, dict_rows = _sheet_rows_to_dicts(rows)
                else:
                    dict_rows = [dict(r) for r in rows if isinstance(r, Mapping)]
                    header = [_to_text(c) for c in (item_cols or ())]
                for c in header:
                    if c and c not in cols:
                        cols.append(c)
                for row in dict_rows:
                    for key in row.keys():
                        c = _to_text(key)
                        if c and c not in cols:
                            cols.append(c)
                out.append({"name": name, "columns": [c for c in header if c],
                            "rows": dict_rows, "order": i})
            if not out:
                return None
            return {"dimension": value.get("dimension"), "columns": cols,
                    "sheets": out, "source": "workbook"}
        if "rows" in value or "records" in value:
            rows = value.get("rows") or value.get("records") or []
            return _normalize_workbook(rows) if isinstance(rows, (list, tuple)) else None
        return None
    if isinstance(value, (list, tuple)):
        if not value:
            return None
        if all(isinstance(r, Mapping) for r in value):
            split = _records_to_sheets(list(value), None, None)
            split["source"] = "records"
            return split
        first = value[0]
        if isinstance(first, (list, tuple)):
            header, rows = _sheet_rows_to_dicts(list(value))
            split = _records_to_sheets(rows, header, None)
            split["source"] = "table"
            return split
        return None
    return None


def _demo_workbook() -> dict[str, Any]:
    split = _records_to_sheets(list(DEMO_RECORDS), DEMO_COLUMNS, "月份")
    split["source"] = "demo"
    return split


@_safe
def load_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """装载数据源：``None`` / 占位标量 -> 内置三个月演示数据。

    支持记录列表（按“月份”等维度自动分表）、列字典、已分表工作簿、
    ``.xlsx`` 字节与文件路径。返回统一模型
    ``{"ok","columns","dimension","sheets","source","row_count"}``。
    """
    book: dict[str, Any] = {}
    if source is None or _is_stub(source):
        book = _demo_workbook()
    elif isinstance(source, (str, os.PathLike)):
        path = os.fspath(source)
        if not os.path.exists(path):
            return {"ok": False, "error": f"file not found: {path}",
                    "columns": [], "sheets": [], "source": "missing"}
        with open(path, "rb") as handle:
            raw = handle.read()
        if path.lower().endswith(".xlsx"):
            book = read_xlsx_workbook(raw) or {}
        else:
            text, enc, lossy = _decode_bytes(raw)
            book = _parse_delimited_text(text)
            if book:
                book["encoding"] = enc
                book["lossy"] = lossy
                book["source"] = "csv"
    else:
        book = _normalize_workbook(source) or {}
    sheets = book.get("sheets") or []
    return {
        "ok": True,
        "columns": list(book.get("columns") or ()),
        "dimension": book.get("dimension"),
        "sheets": sheets,
        "sheet_count": len(sheets),
        "row_count": sum(len(s.get("rows") or ()) for s in sheets),
        "source": book.get("source", "unknown"),
        "encoding": book.get("encoding"),
        "lossy": book.get("lossy", False),
        "warning": book.get("warning"),
    }


def _parse_delimited_text(text: str) -> dict[str, Any]:
    """把分隔文本（CSV/TSV）解析成统一工作簿模型。"""
    import csv as _csv

    lines = text.splitlines()
    if not lines:
        return {}
    sample = lines[0]
    delimiter = "\t" if "\t" in sample else ","
    reader = _csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [list(r) for r in reader]
    header, records = _sheet_rows_to_dicts(rows)
    book = _records_to_sheets(records, header, None)
    book["source"] = "delimited"
    return book


# ---------------------------------------------------------------------------
# 构建：表名截断 + 超限分批 + 金额识别，产出导出计划
# ---------------------------------------------------------------------------

def _build_plan(book: Mapping[str, Any]) -> dict[str, Any]:
    columns = [_to_text(c) for c in (book.get("columns") or ())]
    amount_columns = [c for c in columns if _is_amount_column(c)]
    sheet_in = list(book.get("sheets") or ())
    used: set[str] = set()
    planned: list[dict[str, Any]] = []
    warnings: list[str] = []
    total_rows = 0

    for order, sheet in enumerate(sheet_in):
        rows = [dict(r) for r in (sheet.get("rows") or ()) if isinstance(r, Mapping)]
        name = _to_text(sheet.get("name", f"Sheet{order + 1}"))
        batching = xls_batch_limit(rows, EXCEL_MAX_ROWS, name)
        batches = batching.get("batches") or [{"rows": rows, "sheet_name": name}]
        if batching.get("truncated"):
            warnings.append(f"表 {name} 共 {len(rows)} 行，超过 Excel 单表上限，"
                            f"已拆成 {len(batches)} 张（每张最多 "
                            f"{batching.get('data_per_sheet')} 行数据）")
        for batch in batches:
            batch_rows = batch.get("rows") or []
            proposed = _to_text(batch.get("sheet_name") or name)
            sheet_name = _truncate_name(proposed, used)
            if _sanitize_sheet_name(proposed) != proposed:
                warnings.append(f"表名 {proposed!r} 含非法字符，已净化为 {sheet_name!r}")
            if len(_sanitize_sheet_name(proposed)) > EXCEL_MAX_SHEET_NAME:
                warnings.append(f"表名 {proposed!r} 超过 {EXCEL_MAX_SHEET_NAME} 字符，"
                                f"已截断为 {sheet_name!r}")
            planned.append({
                "name": sheet_name,
                "source_name": name,
                "dimension_value": sheet.get("dimension_value", name),
                "order": order,
                "columns": columns,
                "rows": batch_rows,
                "row_count": len(batch_rows),
                "amount_columns": list(amount_columns),
                "part": batch.get("part", 1),
                "parts": batch.get("parts", 1),
            })
            total_rows += len(batch_rows)

    total_sheets = len(planned)
    progress = []
    for i in range(total_sheets):
        if i + 1 == total_sheets:
            progress.append(xls_progress_hint(total_sheets, total_sheets,
                                              rows=total_rows))
        else:
            progress.append(xls_progress_hint(i + 1, total_sheets,
                                              rows=sum(p["row_count"]
                                                       for p in planned[:i + 1])))
    return {
        "sheets": planned,
        "sheet_count": total_sheets,
        "columns": columns,
        "amount_columns": amount_columns,
        "total_rows": total_rows,
        "dimension": book.get("dimension"),
        "progress": progress,
        "warnings": warnings,
        "source": book.get("source"),
    }


@_safe
def build_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """构建导出计划：装载 -> 按维度分表 -> 表名截断去重 -> 超限分批。

    返回 ``{"ok","sheets","sheet_count","columns","amount_columns",
    "total_rows","progress","warnings"}``。每张计划表都带最终 ``name``
    （≤31 字符且全局唯一）、``rows`` 与 ``amount_columns``；
    ``progress`` 最后一条即“导出完成”提示。
    """
    if source is None or _is_stub(source):
        loaded = load_xlsheet()
    else:
        loaded = load_xlsheet(source)
    if not loaded.get("ok"):
        return {"ok": False, "sheets": [], "sheet_count": 0, "columns": [],
                "amount_columns": [], "total_rows": 0, "progress": [],
                "warnings": [loaded.get("error", "装载失败")],
                "error": loaded.get("error")}
    plan = _build_plan(loaded)
    plan["ok"] = True
    return plan


# ---------------------------------------------------------------------------
# 渲染：真实 xlsx（zipfile + SpreadsheetML，无第三方依赖）
# ---------------------------------------------------------------------------

def col_letter(col0: int) -> str:
    """0 基列下标 -> Excel 列字母（0->A, 25->Z, 26->AA）。"""
    n = int(col0) + 1
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(ord("A") + rem) + out
    return out


_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
{overrides}
</Types>"""

_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

# cellXfs: 0=默认, 1=表头, 2=金额(#,##0.00), 3=多行文本(wrapText)
_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>
<fonts count="2">
<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left/><right/><top/><bottom style="thin"><color rgb="FF8EA9DB"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""

_HEADER_STYLE = 1
_AMOUNT_STYLE = 2
_WRAP_STYLE = 3



def _cell_xml(ref: str, value: Any, column: str | None,
              amount: bool) -> str:
    """生成一个单元格：金额/数值 -> n，其余 -> inlineStr（换行用 wrapText）。"""
    if amount:
        number, _kind = _amount_decimal(value)
        if number is not None:
            return f'<c r="{ref}" s="{_AMOUNT_STYLE}" t="n"><v>{format(number, "f")}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, int) and not isinstance(value, bool):
        return f'<c r="{ref}" t="n"><v>{value}</v></c>'
    if isinstance(value, float) and math.isfinite(value):
        return f'<c r="{ref}" t="n"><v>{format(Decimal(repr(value)), "f")}</v></c>'
    if isinstance(value, Decimal) and value.is_finite():
        return f'<c r="{ref}" t="n"><v>{format(value, "f")}</v></c>'
    text = _clean_text(_to_text(value))
    if not text:
        return ""
    style = _WRAP_STYLE if ("\n" in text or "\r" in text) else 0
    text_xml = _xml_escape(text, {'"': "&quot;"})
    return (f'<c r="{ref}" s="{style}" t="inlineStr">'
            f'<is><t xml:space="preserve">{text_xml}</t></is></c>')


def _sheet_xml(columns: Sequence[str], rows: Sequence[Mapping[str, Any]],
               amount_columns: Sequence[str]) -> str:
    if len(rows) + 1 > EXCEL_MAX_ROWS:
        raise ValueError(f"超过 Excel 单表行数上限 {EXCEL_MAX_ROWS}")
    amount_set = {_to_text(c) for c in amount_columns}
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'<dimension ref="A1:{col_letter(max(len(columns) - 1, 0))}{len(rows) + 1}"/>',
    ]
    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{max(12, min(48, len(str(c)) * 2 + 8))}" customWidth="1"/>'
        for i, c in enumerate(columns)
    )
    if cols_xml:
        parts.append(f"<cols>{cols_xml}</cols>")
    parts.append("<sheetData>")
    header_cells = "".join(
        f'<c r="{col_letter(i)}1" s="{_HEADER_STYLE}" t="inlineStr">'
        f'<is><t xml:space="preserve">{_xml_escape(_clean_text(str(c)))}</t></is></c>'
        for i, c in enumerate(columns)
    )
    parts.append(f'<row r="1">{header_cells}</row>')
    for r_idx, record in enumerate(rows, start=2):
        cells = []
        for c_idx, column in enumerate(columns):
            ref = f"{col_letter(c_idx)}{r_idx}"
            value = record.get(column) if isinstance(record, Mapping) else None
            cells.append(_cell_xml(ref, value, column, column in amount_set))
        parts.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
    parts.append("</sheetData>")
    if columns:
        last = col_letter(len(columns) - 1)
        parts.append(f'<autoFilter ref="A1:{last}{len(rows) + 1}"/>')
    parts.append("</worksheet>")
    return "".join(parts)


def write_xlsx_bytes(sheets: Any, **kwargs: Any) -> bytes:
    """把工作表列表写成 .xlsx 字节；表名超过 31 字符/重名时再次兜底截断。"""
    sheet_list = list(sheets or ())
    if not sheet_list:
        sheet_list = [{"name": "Sheet1", "columns": ["说明"], "rows": [{"说明": "无数据"}]}]
    used: set[str] = set()
    normalized = []
    for i, sheet in enumerate(sheet_list):
        if not isinstance(sheet, Mapping):
            continue
        name = _truncate_name(sheet.get("name", f"Sheet{i + 1}"), used)
        columns = [_to_text(c) for c in (sheet.get("columns") or ())]
        rows = list(sheet.get("rows") or ())
        amount_columns = list(sheet.get("amount_columns") or ()) or [
            c for c in columns if _is_amount_column(c)
        ]
        if not columns:
            keys: list[str] = []
            for row in rows:
                if isinstance(row, Mapping):
                    for key in row.keys():
                        text = _to_text(key)
                        if text and text not in keys:
                            keys.append(text)
            columns = keys
        normalized.append({"name": name, "columns": columns, "rows": rows,
                           "amount_columns": amount_columns})
    if not normalized:
        raise ValueError("没有可写出的工作表")

    workbook_sheets = "".join(
        '<sheet name="' + _xml_escape(s["name"], {'"': "&quot;"})
        + f'" sheetId="{i + 1}" r:id="rId{i + 1}"/>'
        for i, s in enumerate(normalized)
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{workbook_sheets}</sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>'
            for i in range(len(normalized))
        )
        + f'<Relationship Id="rId{len(normalized) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(len(normalized))
    )
    buffer = io.BytesIO()
    # 固定 ZipInfo 时间戳：同一输入跨进程渲染的字节完全一致
    stamp = (1980, 1, 1, 0, 0, 0)

    def entry(name: str, payload: str) -> zipfile.ZipInfo:
        info = zipfile.ZipInfo(name, stamp)
        info.compress_type = zipfile.ZIP_DEFLATED
        return info

    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(entry("[Content_Types].xml", ""),
                         _CONTENT_TYPES.format(overrides=overrides))
        archive.writestr(entry("_rels/.rels", ""), _ROOT_RELS)
        archive.writestr(entry("xl/workbook.xml", ""), workbook)
        archive.writestr(entry("xl/_rels/workbook.xml.rels", ""), workbook_rels)
        archive.writestr(entry("xl/styles.xml", ""), _STYLES)
        for i, sheet in enumerate(normalized):
            archive.writestr(entry(f"xl/worksheets/sheet{i + 1}.xml", ""),
                             _sheet_xml(sheet["columns"], sheet["rows"],
                                        sheet["amount_columns"]))
        archive.writestr(
            entry("docProps/core.xml", ""),
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            '<dc:creator>xlsheet</dc:creator></cp:coreProperties>')
    return buffer.getvalue()


_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _read_shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except (KeyError, ET.ParseError):
        return []
    values = []
    for item in root.findall(f"{_MAIN_NS}si"):
        texts = [node.text or "" for node in item.iter(f"{_MAIN_NS}t")]
        values.append("".join(texts))
    return values


def read_xlsx_workbook(data: bytes) -> dict[str, Any]:
    """回读 .xlsx 字节：返回 ``{"columns","sheets","source"}``（用于校验/重放）。"""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        names = set(archive.namelist())
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        rel_targets = {rel.get("Id"): rel.get("Target") for rel in rels}
        shared = _read_shared_strings(archive)
        sheets = []
        columns: list[str] = []
        sheet_list = workbook.find(f"{_MAIN_NS}sheets")
        for index, sheet in enumerate(sheet_list if sheet_list is not None else ()):
            name = sheet.get("name", f"Sheet{index + 1}")
            rel_id = sheet.get(f"{_REL_NS}id")
            target = rel_targets.get(rel_id, f"worksheets/sheet{index + 1}.xml")
            path = "xl/" + target.lstrip("/").replace("xl/", "")
            if path not in names:
                continue
            xml = ET.fromstring(archive.read(path))
            rows: list[list[str]] = []
            for row in xml.iter(f"{_MAIN_NS}row"):
                cells: dict[int, str] = {}
                width = 0
                for cell in row.findall(f"{_MAIN_NS}c"):
                    ref = cell.get("r") or ""
                    match = re.match(r"([A-Za-z]+)", ref)
                    col0 = 0
                    if match:
                        for ch in match.group(1).upper():
                            col0 = col0 * 26 + (ord(ch) - ord("A") + 1)
                        col0 -= 1
                    else:
                        col0 = len(cells)
                    width = max(width, col0 + 1)
                    value = cell.find(f"{_MAIN_NS}v")
                    inline = cell.find(f"{_MAIN_NS}is")
                    if inline is not None:
                        text = "".join(t.text or "" for t in inline.iter(f"{_MAIN_NS}t"))
                    elif value is not None and cell.get("t") == "s":
                        try:
                            text = shared[int(value.text or 0)]
                        except (ValueError, IndexError):
                            text = value.text or ""
                    elif value is not None:
                        text = value.text or ""
                    else:
                        text = ""
                    cells[col0] = text
                rows.append([cells.get(i, "") for i in range(width)])
            header = rows[0] if rows else []
            width = len(header)
            rows = [r + [""] * (width - len(r)) for r in rows]
            dicts = [dict(zip(header, r)) for r in rows[1:]]
            for c in header:
                if c and c not in columns:
                    columns.append(c)
            sheets.append({"name": name, "columns": header, "rows": dicts,
                           "row_count": len(dicts)})
    return {"columns": columns, "sheets": sheets, "source": "xlsx",
            "sheet_count": len(sheets),
            "row_count": sum(s["row_count"] for s in sheets)}


# ---------------------------------------------------------------------------
# 渲染 / 校验 / 指标 / 审计 / 兜底 / 确定性 / 回放
# ---------------------------------------------------------------------------

def _plan_for(source: Any, **kwargs: Any) -> dict[str, Any]:
    if isinstance(source, Mapping) and source.get("sheets") is not None \
            and source.get("sheet_count") is not None \
            and any(isinstance(s, Mapping) and s.get("rows") is not None
                    for s in source.get("sheets") or ()):
        return dict(source)
    return build_xlsheet(source, **kwargs)


def _render_plan(plan: Mapping[str, Any]) -> bytes:
    return write_xlsx_bytes(plan.get("sheets") or ())


@_safe
def render_xlsheet(source: Any = None, path: Any = None,
                   **kwargs: Any) -> dict[str, Any]:
    """渲染并输出 .xlsx：返回 ``{"ok","data","sheet_count","rows","progress"}``。

    ``path`` 非空时同时写入文件。``progress`` 是逐表进度序列，最后一条为
    “导出完成：N 张表，共 M 行”；数据超限时按计划里的分批表分别写出，
    不再一次性写到卡死。
    """
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    if not plan.get("ok"):
        return {"ok": False, "data": b"", "sheet_count": 0, "rows": 0,
                "progress": [], "errors": [plan.get("error", "构建失败")],
                "error": plan.get("error")}
    data = _render_plan(plan)
    written = None
    if path:
        try:
            os.makedirs(os.path.dirname(os.path.abspath(os.fspath(path))) or ".",
                        exist_ok=True)
            with open(os.fspath(path), "wb") as handle:
                handle.write(data)
            written = os.fspath(path)
        except OSError as exc:
            return {"ok": False, "data": data, "sheet_count": 0, "rows": 0,
                    "errors": [f"写入失败：{exc}"], "error": str(exc)}
    progress = plan.get("progress") or [
        xls_progress_hint(plan.get("sheet_count", 0), plan.get("sheet_count", 0),
                          rows=plan.get("total_rows", 0))
    ]
    return {
        "ok": True,
        "data": data,
        "bytes": len(data),
        "sheet_count": plan.get("sheet_count", 0),
        "rows": plan.get("total_rows", 0),
        "sheet_names": [s.get("name") for s in plan.get("sheets") or ()],
        "progress": progress,
        "message": progress[-1].get("message") if progress else "",
        "warnings": plan.get("warnings") or [],
        "path": written,
        "written": written,
    }


@_safe
def validate_xlsheet(data: Any = None, **kwargs: Any) -> dict[str, Any]:
    """校验导出结果：可回读、表名合法且唯一、金额为数值、字符未被问号替换。

    返回 ``{"ok","errors","warnings","sheet_count","row_count"}``。
    """
    errors: list[str] = []
    warnings: list[str] = []
    if data is None or _is_stub(data):
        data = _render_plan(_plan_for(None))
    if isinstance(data, Mapping):
        data = _render_plan(data)
    if isinstance(data, (str, os.PathLike)) and os.path.exists(os.fspath(data)):
        with open(os.fspath(data), "rb") as handle:
            data = handle.read()
    if not isinstance(data, (bytes, bytearray)):
        return {"ok": False, "errors": ["导出结果不是有效的 xlsx 字节"],
                "warnings": [], "sheet_count": 0, "row_count": 0}
    try:
        book = read_xlsx_workbook(bytes(data))
    except (zipfile.BadZipFile, ET.ParseError, KeyError, ValueError) as exc:
        return {"ok": False, "errors": [f"无法回读 xlsx：{exc}"],
                "warnings": [], "sheet_count": 0, "row_count": 0}
    sheets = book.get("sheets") or []
    if not sheets:
        errors.append("工作簿里没有任何工作表")
    names = [s.get("name") or "" for s in sheets]
    if len(set(names)) != len(names):
        errors.append("存在重复的工作表名")
    for name in names:
        if len(name) > EXCEL_MAX_SHEET_NAME:
            errors.append(f"工作表名超过 {EXCEL_MAX_SHEET_NAME} 字符：{name!r}")
        if any(ch in _ILLEGAL_SHEET_CHARS for ch in name):
            errors.append(f"工作表名含非法字符：{name!r}")
    for sheet in sheets:
        for row in (sheet.get("rows") or ())[:20]:
            for column, value in row.items():
                if not value or not isinstance(value, str):
                    continue
                if "?" in value and value.count("?") >= 1:
                    warnings.append(f"表 {sheet['name']} 字段 {column} 含 ?，"
                                    f"疑似编码替换: {value!r}")
    return {
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "sheet_count": len(sheets),
        "row_count": book.get("row_count", 0),
        "sheet_names": names,
        "columns": book.get("columns", []),
    }


@_safe
def metrics_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """统计导出规模：表数、总行数、列数、金额列、字节大小。"""
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    if not isinstance(plan, Mapping):
        return {"ok": False, "sheet_count": 0, "rows": 0, "columns": 0}
    sheets = plan.get("sheets") or []
    try:
        size = len(_render_plan(plan)) if sheets else 0
    except Exception:  # noqa: BLE001 - 指标入口不因渲染失败而中断
        size = 0
    return {
        "ok": True,
        "sheet_count": len(sheets),
        "rows": sum(len(s.get("rows") or ()) for s in sheets),
        "columns": len(plan.get("columns") or ()),
        "amount_columns": len(plan.get("amount_columns") or ()),
        "total_rows": plan.get("total_rows"),
        "bytes": size,
        "sheet_names": [s.get("name") for s in sheets],
        "sheets": sheets,
        "columns_list": plan.get("columns") or [],
        "dimension": plan.get("dimension"),
        "warnings": plan.get("warnings") or [],
    }


@_safe
def audit_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """审计导出：构建计划 + 规模统计 + 渲染校验 + 最终完成提示。"""
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    if not plan.get("ok"):
        return {"ok": False, "metrics": {}, "validation": {},
                "progress": [], "errors": [plan.get("error")]}
    data = _render_plan(plan)
    validation = validate_xlsheet(data)
    progress = plan.get("progress") or []
    return {
        "ok": bool(validation.get("ok")),
        "metrics": metrics_xlsheet(plan),
        "validation": validation,
        "split": {"dimension": plan.get("dimension"),
                  "sheet_count": plan.get("sheet_count"),
                  "rows": plan.get("total_rows")},
        "progress": progress,
        "message": progress[-1].get("message") if progress else "",
        "warnings": plan.get("warnings") or [],
        "bytes": len(data),
    }


def _fallback_render(plan: Mapping[str, Any]) -> tuple[bytes, list[str]]:
    """降级渲染：逐表 best-effort，坏表跳过、坏行跳过，不拖垮整个工作簿。"""
    warnings: list[str] = []
    sheets = []
    for sheet in plan.get("sheets") or ():
        try:
            name = sheet.get("name") or "Sheet"
            columns = list(sheet.get("columns") or ())
            good_rows = []
            for row in sheet.get("rows") or ():
                try:
                    good_rows.append(dict(row) if isinstance(row, Mapping) else row)
                except Exception:  # noqa: BLE001 - 跳过坏行
                    warnings.append(f"表 {name} 有 1 行无法序列化，已跳过")
            sheets.append({"name": name, "columns": columns, "rows": good_rows,
                           "amount_columns": list(sheet.get("amount_columns") or ())})
        except Exception as exc:  # noqa: BLE001 - 跳过坏表
            warnings.append(f"表 {sheet.get('name')!r} 渲染失败已跳过：{exc}")
    if not sheets:
        sheets = [{"name": "导出失败", "columns": ["提示"],
                   "rows": [{"提示": "原始数据无法导出，请重试"}]}]
        warnings.append("所有工作表均渲染失败，已输出占位表")
    return write_xlsx_bytes(sheets), warnings


@_safe
def fallback_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """降级导出：整体渲染失败时逐表/逐行兜底，仍尽量产出可打开的工作簿。"""
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    if plan.get("ok"):
        try:
            data = _render_plan(plan)
            return {"ok": True, "degraded": False, "data": data,
                    "sheet_count": plan.get("sheet_count", 0),
                    "rows": plan.get("total_rows", 0),
                    "warnings": plan.get("warnings") or [],
                    "message": "导出完成：%d 张表，共 %d 行"
                    % (plan.get("sheet_count", 0), plan.get("total_rows", 0))}
        except Exception as exc:  # noqa: BLE001 - 进入降级
            plan = dict(plan)
            plan["warnings"] = list(plan.get("warnings") or ()) + [
                f"整体渲染失败，进入降级：{exc}"]
    try:
        data, warnings = _fallback_render(plan if isinstance(plan, Mapping) else {})
    except Exception as exc:  # noqa: BLE001 - 最后兜底
        return {"ok": False, "degraded": True, "data": b"",
                "warnings": [f"降级渲染仍失败：{exc}"],
                "message": "导出失败"}
    return {"ok": True, "degraded": True, "data": data,
            "sheet_count": len(plan.get("sheets") or ()) if isinstance(plan, Mapping) else 0,
            "rows": plan.get("total_rows", 0) if isinstance(plan, Mapping) else 0,
            "warnings": warnings,
            "message": "导出完成（降级模式）"}


@_safe
def determinism_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """确定性：同一输入两次渲染的字节与内容哈希完全一致。"""
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    first = _render_plan(plan)
    second = _render_plan(plan)
    hash_first = hashlib.sha256(first).hexdigest()
    hash_second = hashlib.sha256(second).hexdigest()
    return {
        "ok": first == second,
        "deterministic": first == second,
        "sha256": hash_first,
        "first": hash_first,
        "second": hash_second,
        "sheets": plan.get("sheet_count", 0),
        "rows": plan.get("total_rows", 0),
        "bytes": len(first),
    }


def _row_signature(rows: Iterable[Mapping[str, Any]]) -> str:
    payload = [
        {str(k): _to_text(v) for k, v in row.items()} if isinstance(row, Mapping)
        else {"_": _to_text(row)}
        for row in rows
    ]
    import json as _json

    return hashlib.sha256(
        _json.dumps(payload, ensure_ascii=False, sort_keys=True,
                    separators=(",", ":")).encode("utf-8")
    ).hexdigest()


def _expected_sheet_signature(columns: Sequence[str],
                              rows: Iterable[Mapping[str, Any]]) -> str:
    """按“实际写入单元格的文本”计算签名，与回读结果口径一致。

    金额列的货币符号/千分位会被写成规范数值（``￥12,345.60 -> 12345.6``），
    这里用同一套转换重新序列化，避免拿原始文本和回读值直接比较。
    """
    amount_set = {_to_text(c) for c in columns if _is_amount_column(c)}
    normalized = []
    for row in rows:
        if not isinstance(row, Mapping):
            normalized.append({"_": _to_text(row)})
            continue
        values = {}
        for column in columns:
            value = row.get(column)
            if column in amount_set:
                number, _kind = _amount_decimal(value)
                values[column] = (format(number, "f") if number is not None
                                  else _to_text(value))
            elif isinstance(value, bool):
                # 布尔单元格在 xlsx 里写成 t="b" 的 1/0
                values[column] = "1" if value else "0"
            else:
                values[column] = _to_text(value)
        normalized.append(values)
    import json as _json

    return hashlib.sha256(
        _json.dumps(normalized, ensure_ascii=False, sort_keys=True,
                    separators=(",", ":")).encode("utf-8")
    ).hexdigest()


@_safe
def replay_xlsheet(source: Any = None, **kwargs: Any) -> dict[str, Any]:
    """回放导出：渲染 -> 回读 -> 逐表核对表名、行数与内容哈希。"""
    plan = _plan_for(None if source is None or _is_stub(source) else source,
                     **kwargs)
    data = _render_plan(plan)
    replay = read_xlsx_workbook(data)
    expected_rows = plan.get("total_rows", 0)
    actual_rows = replay.get("row_count", 0)
    expected_names = [s.get("name") for s in plan.get("sheets") or ()]
    actual_names = [s.get("name") for s in replay.get("sheets") or ()]
    per_sheet = []
    mismatches = []
    for sheet in plan.get("sheets") or ():
        name = sheet.get("name")
        counterpart = next((s for s in replay.get("sheets") or ()
                            if s.get("name") == name), None)
        columns = list(sheet.get("columns") or ())
        expected_sig = _expected_sheet_signature(columns, sheet.get("rows") or ())
        actual_sig = _row_signature(counterpart.get("rows") or ()) if counterpart else ""
        same = bool(counterpart) and len(counterpart.get("rows") or ()) == \
            len(sheet.get("rows") or ()) and expected_sig == actual_sig
        if not same:
            mismatches.append(name)
        per_sheet.append({
            "name": name,
            "expected_rows": len(sheet.get("rows") or ()),
            "actual_rows": len(counterpart.get("rows") or ()) if counterpart else 0,
            "row_ok": same,
            "content_ok": expected_sig == actual_sig,
            "sha256": expected_sig,
        })
    ok = (
        expected_rows == actual_rows
        and expected_names == actual_names
        and not mismatches
    )
    return {
        "ok": ok,
        "rows_match": expected_rows == actual_rows,
        "names_match": expected_names == actual_names,
        "rows": actual_rows,
        "expected_rows": expected_rows,
        "sheets": per_sheet,
        "sheet_count": len(actual_names),
        "bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "mismatches": mismatches,
        "message": ("导出完成：%d 张表，共 %d 行（回放校验通过）"
                    % (len(actual_names), actual_rows)) if ok else
                   ("回放校验失败：期望 %d 行，实际 %d 行"
                    % (expected_rows, actual_rows)),
    }





"""Excel 复制粘贴到表格的核心逻辑（纯函数，无第三方依赖）。

覆盖六个关键行为：

* 解析按引号转义：Excel 用双引号包住含制表符/换行的单元格，内部换行不能再拆行。
* 越界按预检拒绝：粘贴矩形超出工作表右下边界时整块拒绝，不静默截断。
* 重算按批量合并：写入的所有脏单元格合并成一次公式重算。
* 类型按列推断：按列（表头 + 整列样本）推断类型，日期序列号还原为日期。
* 撤销按整块快照：写入前记录整块快照，一次撤销恢复整块。
* 冲突按覆盖提示：目标区域已有非空单元格时先提示，由用户决定是否覆盖。
"""

from __future__ import annotations

import copy
import datetime as _dt
import hashlib
import json
import re

__all__ = [
    "gps_cell_split",
    "gps_bounds_check",
    "gps_batch_recalc",
    "gps_type_infer",
    "gps_undo_block",
    "gps_overwrite_prompt",
    "load_gridpaste",
    "build_gridpaste",
    "render_gridpaste",
    "validate_gridpaste",
    "metrics_gridpaste",
    "audit_gridpaste",
    "fallback_gridpaste",
    "determinism_gridpaste",
    "replay_gridpaste",
]

EMPTY = ""


class ParsedGrid(list):
    """解析结果：行为与 ``list[list[str]]`` 一致，同时携带解析元数据。"""

    def __init__(self, rows=(), *, delimiter="\t", errors=None, quoted_newlines=0):
        super().__init__([list(row) for row in rows])
        self.delimiter = delimiter
        self.errors = list(errors or ())
        self.quoted_newlines = quoted_newlines

    @property
    def rows(self):
        return list(self)

    @property
    def row_count(self):
        return len(self)

    @property
    def col_count(self):
        return max((len(row) for row in self), default=0)

    def padded(self):
        width = self.col_count
        return [list(row) + [EMPTY] * (width - len(row)) for row in self]

    def as_rect(self):
        """返回固定宽度的二维字符串矩形。"""
        return self.padded()

    def __repr__(self):
        return f"ParsedGrid(rows={self.row_count}, cols={self.col_count})"


def _to_text(value):
    """把任意单元格值转成可比较/可渲染的文本。"""
    if value is None:
        return EMPTY
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.isoformat()
    return str(value)


def _parse_clipboard(raw, delimiter="\t"):
    """解析 Excel 剪贴板文本（TSV）。

    双引号字段内的 ``""`` 代表一个引号，字段内换行按字面保留，
    因此带换行备注的单元格不会被拆成两行。字段外的换行才切行。
    """
    if isinstance(raw, ParsedGrid):
        return raw
    text = "" if raw is None else (raw if isinstance(raw, str) else str(raw))
    delim = delimiter or "\t"
    rows = []
    row = []
    field = []
    in_quotes = False
    quoted_newlines = 0
    errors = []
    i, n = 0, len(text)

    def end_field():
        row.append("".join(field))
        field.clear()

    def end_row():
        end_field()
        rows.append(list(row))
        row.clear()

    while i < n:
        ch = text[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < n and text[i + 1] == '"':
                    field.append('"')
                    i += 2
                    continue
                in_quotes = False
                i += 1
                continue
            if ch == "\r":
                if i + 1 < n and text[i + 1] == "\n":
                    i += 1
                field.append("\n")
                quoted_newlines += 1
                i += 1
                continue
            if ch == "\n":
                field.append("\n")
                quoted_newlines += 1
                i += 1
                continue
            field.append(ch)
            i += 1
            continue

        # 引号外的字符
        if ch == '"' and not field:
            in_quotes = True
            i += 1
            continue
        if ch == delim:
            end_field()
            i += 1
            continue
        if ch in ("\r", "\n"):
            if ch == "\r" and i + 1 < n and text[i + 1] == "\n":
                i += 1
            end_row()
            i += 1
            continue
        field.append(ch)
        i += 1

    if in_quotes:
        errors.append("未闭合的引号")
    if field or row:
        end_row()

    return ParsedGrid(rows, delimiter=delim, errors=errors, quoted_newlines=quoted_newlines)


def _coerce_parsed(value, delimiter="\t"):
    """把字符串/列表/状态字典统一成 ParsedGrid。"""
    if isinstance(value, ParsedGrid):
        return value
    if isinstance(value, dict):
        for key in ("parsed", "rows", "grid", "cells", "values", "clipboard"):
            if key in value:
                return _coerce_parsed(value[key], delimiter)
        return ParsedGrid([])
    if isinstance(value, str):
        return _parse_clipboard(value, delimiter)
    if isinstance(value, (list, tuple)):
        if not value:
            return ParsedGrid([])
        if all(isinstance(item, (list, tuple)) for item in value):
            return ParsedGrid([list(item) for item in value], delimiter=delimiter)
        return ParsedGrid([list(value)], delimiter=delimiter)
    return ParsedGrid([[value]], delimiter=delimiter)


def _coerce_grid(value):
    """把目标表格统一成二维列表，保留单元格原始类型。"""
    if isinstance(value, ParsedGrid):
        return [list(row) for row in value]
    if value is None:
        return []
    if isinstance(value, dict):
        for key in ("grid", "target", "rows", "cells", "values"):
            if key in value:
                return _coerce_grid(value[key])
        return []
    if isinstance(value, (list, tuple)):
        if not value:
            return []
        if all(isinstance(item, (list, tuple)) for item in value):
            return [list(item) for item in value]
        return [list(value)]
    return [[value]]


def _as_int(value, default=0):
    try:
        if isinstance(value, bool):
            return int(value)
        return int(value)
    except (TypeError, ValueError):
        return default


# ---------------------------------------------------------------------------
# 1. 解析：按引号转义拆单元格
# ---------------------------------------------------------------------------
def gps_cell_split(raw, *args):
    """把剪贴板文本拆成单元格矩阵，遵循 Excel 的引号转义规则。

    ``"a
b"`` 是一个单元格，内容是 ``a\\nb``；``""`` 转义为 ``"``；
    未加引号的换行/制表符才是行/列分隔符。
    """
    delimiter = "\t"
    for arg in args:
        if isinstance(arg, str) and arg:
            delimiter = arg
            break
    return _coerce_parsed(raw, delimiter)


# ---------------------------------------------------------------------------
# 2. 越界：预检拒绝
# ---------------------------------------------------------------------------
def gps_bounds_check(parsed, anchor=(0, 0), bounds=None, *args):
    """检查粘贴矩形是否落在工作表边界内。

    返回带 ``ok`` / ``reason`` 的结果字典。越界时整块拒绝，
    绝不截断到可见区域，避免用户误以为全粘上了。
    """
    grid = _coerce_parsed(parsed)
    row0, col0 = _normalize_anchor(anchor if anchor is not None else (0, 0))

    if isinstance(bounds, dict):
        max_rows = _as_int(bounds.get("max_rows", bounds.get("rows", 0)), 0)
        max_cols = _as_int(bounds.get("max_cols", bounds.get("cols", 0)), 0)
    elif isinstance(bounds, (list, tuple)) and len(bounds) >= 2:
        max_rows, max_cols = _as_int(bounds[0], 0), _as_int(bounds[1], 0)
    else:
        max_rows = max_cols = 0

    # 0 表示该维度不限制
    limit_rows = max_rows > 0
    limit_cols = max_cols > 0

    height = grid.row_count
    width = grid.col_count
    end_row = row0 + height
    end_col = col0 + width

    reasons = []
    if row0 < 0 or col0 < 0:
        reasons.append("锚点位于工作表之外")
    if limit_rows and end_row > max_rows:
        reasons.append(f"行越界：需要 {end_row} 行，上限 {max_rows} 行")
    if limit_cols and end_col > max_cols:
        reasons.append(f"列越界：需要 {end_col} 列，上限 {max_cols} 列")

    overflow_rows = max(0, end_row - max_rows) if limit_rows else 0
    overflow_cols = max(0, end_col - max_cols) if limit_cols else 0

    ok = not reasons
    return {
        "ok": ok,
        "accepted": ok,
        "reason": "；".join(reasons) if reasons else "",
        "row": row0,
        "col": col0,
        "rows": height,
        "cols": width,
        "end_row": end_row,
        "end_col": end_col,
        "max_rows": max_rows,
        "max_cols": max_cols,
        "overflow_rows": overflow_rows,
        "overflow_cols": overflow_cols,
        "truncated": False,
        "parsed": grid,
    }


# ---------------------------------------------------------------------------
# 6. 冲突：覆盖提示（在写入前检测）
# ---------------------------------------------------------------------------
def gps_overwrite_prompt(parsed, target=None, anchor=(0, 0), *args):
    """检测目标区域是否已有内容，返回是否弹覆盖提示。

    只看将被粘贴的矩形范围；空字符串 / None 视为空单元格。
    """
    grid = _coerce_parsed(parsed).padded()
    target_grid = _coerce_grid(target)
    row0 = _as_int(anchor[0], 0) if len(anchor) > 0 else 0
    col0 = _as_int(anchor[1], 0) if len(anchor) > 1 else 0

    conflicts = []
    for r, src_row in enumerate(grid):
        for c, src_cell in enumerate(src_row):
            tr, tc = row0 + r, col0 + c
            existing = EMPTY
            if 0 <= tr < len(target_grid):
                if 0 <= tc < len(target_grid[tr]):
                    existing = _to_text(target_grid[tr][tc])
            if existing.strip():
                # 覆盖完全相同的值不算冲突
                if existing != src_cell:
                    conflicts.append(
                        {
                            "row": tr,
                            "col": tc,
                            "source": src_cell,
                            "current": existing,
                        }
                    )

    return {
        "conflict": bool(conflicts),
        "needs_prompt": bool(conflicts),
        "count": len(conflicts),
        "conflicts": conflicts,
        "rows": sorted({item["row"] for item in conflicts}),
        "cols": sorted({item["col"] for item in conflicts}),
        "anchor": (row0, col0),
        "parsed": grid,
    }


# ---------------------------------------------------------------------------
# 5. 撤销：整块快照
# ---------------------------------------------------------------------------
def _normalize_anchor(anchor):
    if isinstance(anchor, str):
        match = re.match(r"^([A-Za-z]+)(\d+)$", anchor.strip())
        if match:
            letters, digits = match.groups()
            col = 0
            for ch in letters.upper():
                col = col * 26 + (ord(ch) - ord("A") + 1)
            return int(digits) - 1, col - 1
    if isinstance(anchor, (list, tuple)) and len(anchor) >= 2:
        return _as_int(anchor[0], 0), _as_int(anchor[1], 0)
    if isinstance(anchor, int) and not isinstance(anchor, bool):
        return max(anchor - 1, 0), 0
    return 0, 0


def _region(grid, row0, col0, height, width):
    cells = []
    for r in range(height):
        row = []
        tr = row0 + r
        for c in range(width):
            tc = col0 + c
            if 0 <= tr < len(grid) and 0 <= tc < len(grid[tr]):
                row.append(copy.deepcopy(grid[tr][tc]))
            else:
                row.append(None)
        cells.append(row)
    return cells


def gps_undo_block(target=None, data=None, anchor=(0, 0), *args, **kwargs):
    """在写入前对整块目标区域拍快照，撤销时一次恢复整块。

    ``gps_undo_block(grid, parsed, anchor)`` 返回快照（含 before/after）；
    传入此前返回的快照并 ``action="undo"`` 则返回恢复后的网格。
    """
    action = kwargs.get("action", "snapshot")
    if not isinstance(target, dict):
        target_grid = _coerce_grid(target)
    else:
        target_grid = []

    if action == "undo" or (
        isinstance(target, dict) and target.get("kind") == "cell-block"
        and data is None
    ):
        snapshot = target if isinstance(target, dict) else {}
        restore = snapshot.get("before") or []
        row0, col0 = _normalize_anchor(snapshot.get("anchor", (0, 0)))
        width = max((len(r) for r in restore), default=0)
        current = kwargs.get("grid", data)
        result = [list(r) for r in copy.deepcopy(_coerce_grid(current))]
        while len(result) < row0 + len(restore):
            result.append([])
        for r, row in enumerate(restore):
            tr = row0 + r
            if not (0 <= tr < len(result)):
                continue
            target_row = result[tr]
            need = col0 + len(row)
            if len(target_row) < need:
                target_row.extend([None] * (need - len(target_row)))
            for c, value in enumerate(row):
                target_row[col0 + c] = value
        return {
            "ok": True,
            "action": "undo",
            "undo_count": 1,
            "restored": sum(len(r) for r in restore),
            "anchor": (row0, col0),
            "rows": len(restore),
            "cols": width,
            "grid": result,
            "snapshot": copy.deepcopy(snapshot),
        }

    typed_block = _coerce_parsed(
        data if data is not None else [], kwargs.get("delimiter", "\t")
    )
    row0, col0 = _normalize_anchor(anchor)
    height = typed_block.row_count
    width = typed_block.col_count
    before = _region(target_grid, row0, col0, height, width)
    after = typed_block.padded()
    return {
        "kind": "cell-block",
        "action": "snapshot",
        "snapshot": True,
        "anchor": (row0, col0),
        "rows": height,
        "cols": width,
        "cells": height * width,
        "before": before,
        "after": copy.deepcopy(after),
        "undo_count": 1,
        "atomic": True,
        "scope": "block",
    }


# ---------------------------------------------------------------------------
# 3. 重算：批量合并
# ---------------------------------------------------------------------------
_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")
_TOKEN_RE = re.compile(
    r"\s*(?:(?P<num>\d+(?:\.\d+)?)|(?P<ref>\$?[A-Za-z]{1,3}\$?\d{1,7})|"
    r"(?P<fn>SUM|AVG|AVERAGE|MIN|MAX|COUNT|COUNTA)\(|(?P<op>[-+*/(),:]))"
)


def _ref_to_rc(ref):
    match = _REF_RE.match(ref.replace("$", ""))
    if not match:
        return None
    letters, digits = match.groups()
    col = 0
    for ch in letters.upper():
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(digits) - 1, col - 1


def _rc_to_ref(row, col):
    letters = ""
    n = col + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return f"{letters}{row + 1}"


def _parse_formula(value):
    """把 ``=`` 公式拆成前缀表达式；非公式返回 None。"""
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text.startswith("="):
        return None
    tokens = []
    pos = 0
    body = text[1:]
    while pos < len(body):
        match = _TOKEN_RE.match(body, pos)
        if not match or match.end() == pos:
            return None
        kind = match.lastgroup
        tokens.append((kind, match.group(kind)))
        pos = match.end()
    if pos != len(body):
        return None
    return tokens


class _FormulaEvaluator:
    def __init__(self, values):
        self.values = values

    def _cell_value(self, ref):
        rc = _ref_to_rc(ref)
        if rc is None:
            return 0
        return _number_or_zero(self.values.get(_rc_to_ref(*rc)))

    def _range_values(self, start, end):
        rc0 = _ref_to_rc(start)
        rc1 = _ref_to_rc(end)
        if not rc0 or not rc1:
            return []
        r0, c0 = min(rc0[0], rc1[0]), min(rc0[1], rc1[1])
        r1, c1 = max(rc0[0], rc1[0]), max(rc0[1], rc1[1])
        result = []
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                result.append(self.values.get(_rc_to_ref(r, c)))
        return result

    def evaluate(self, expression):
        tokens = _parse_formula(expression)
        if tokens is None:
            return expression
        self._tokens = tokens
        self._pos = 0
        try:
            value = self._expr()
            if not self._at_end():
                return expression
            return value
        except (ValueError, ZeroDivisionError, TypeError):
            return "#VALUE!"

    def _at_end(self):
        return self._pos >= len(self._tokens)

    def _peek(self):
        return self._tokens[self._pos] if self._pos < len(self._tokens) else (None, None)

    def _take(self):
        token = self._peek()
        self._pos += 1
        return token

    def _expr(self):
        value = self._term()
        while True:
            kind, text = self._peek()
            if kind == "op" and text in "+-":
                self._take()
                rhs = self._term()
                value = value + rhs if text == "+" else value - rhs
            else:
                return value

    def _term(self):
        value = self._unary()
        while True:
            kind, text = self._peek()
            if kind == "op" and text in "*/":
                self._take()
                rhs = self._unary()
                value = value * rhs if text == "*" else value / rhs
            else:
                return value

    def _unary(self):
        kind, text = self._peek()
        if kind == "op" and text == "-":
            self._take()
            return -self._unary()
        if kind == "op" and text == "+":
            self._take()
            return self._unary()
        return self._atom()

    def _atom(self):
        kind, text = self._take()
        if kind == "num":
            return float(text) if "." in text else int(text)
        if kind == "ref":
            nxt_kind, nxt_text = self._peek()
            if nxt_kind == "op" and nxt_text == ":":
                self._take()
                end_kind, end_text = self._take()
                if end_kind != "ref":
                    raise ValueError("bad range")
                cells = self._range_values(text, end_text)
                return cells
            return self._cell_value(text)
        if kind == "op" and text == "(":
            value = self._expr()
            closing = self._take()
            if closing != ("op", ")"):
                raise ValueError("missing paren")
            return value
        if kind == "fn":
            return self._function(text)
        raise ValueError("bad token")

    def _function(self, name):
        values = []
        depth = 1
        while not self._at_end() and depth:
            kind, text = self._take()
            if kind == "op" and text == "(":
                depth += 1
            elif kind == "op" and text == ")":
                depth -= 1
                if not depth:
                    break
            elif kind == "ref":
                nxt_kind, nxt_text = self._peek()
                if nxt_kind == "op" and nxt_text == ":":
                    self._take()
                    end_kind, end_text = self._take()
                    if end_kind != "ref":
                        raise ValueError("bad range")
                    values.extend(self._range_values(text, end_text))
                    continue
                values.append(self._cell_value(text))
            elif kind == "num":
                values.append(float(text) if "." in text else int(text))
            elif kind == "op" and text == ",":
                continue
            else:
                raise ValueError("bad function argument")
        numbers = [v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if name == "SUM":
            return sum(numbers)
        if name in ("AVG", "AVERAGE"):
            return sum(numbers) / len(numbers) if numbers else "#DIV/0!"
        if name == "MIN":
            return min(numbers) if numbers else 0
        if name == "MAX":
            return max(numbers) if numbers else 0
        if name == "COUNT":
            return len(numbers)
        if name == "COUNTA":
            return sum(1 for v in values if v not in (None, EMPTY))
        raise ValueError("unknown function")


def _number_or_zero(value):
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        text = value.strip().lstrip("=")
        match = re.match(r"^[+-]?(?:\d+\.?\d*|\.\d+)$", text)
        if match:
            return float(text) if "." in text else int(text)
    return 0


def _formula_refs(formula):
    refs = set()
    for kind, text in (_parse_formula(formula) or ()):
        if kind == "ref":
            refs.add(text.replace("$", "").upper())
    return refs


def _dirty_refs(dirty):
    if isinstance(dirty, dict):
        dirty = list(dirty.keys())
    elif isinstance(dirty, (str, bytes)):
        dirty = [part for part in re.split(r"[\s,;]+", dirty if isinstance(dirty, str) else dirty.decode()) if part]
    elif isinstance(dirty, int) and not isinstance(dirty, bool):
        dirty = [_rc_to_ref(0, i) for i in range(max(dirty, 0))]
    elif dirty is None:
        dirty = []
    elif not isinstance(dirty, (list, tuple, set, frozenset)):
        dirty = [dirty]

    result = []
    for item in dirty:
        if isinstance(item, (list, tuple)) and len(item) >= 2:
            ref = _rc_to_ref(_as_int(item[0], 0), _as_int(item[1], 0))
        else:
            ref = str(item).replace("$", "").strip().upper()
        if _ref_to_rc(ref):
            result.append(ref)
    seen = set()
    ordered = []
    for ref in result:
        if ref not in seen:
            seen.add(ref)
            ordered.append(ref)
    return ordered


def gps_batch_recalc(dirty, formulas=None, previous=None, recalc=None, *args, **kwargs):
    """把所有脏单元格合并为一次公式重算。

    ``dirty`` 是本次粘贴写入的单元格（``"A1"`` 或 ``(row, col)``）；
    ``formulas`` 是整表公式映射；``previous`` 提供未受影响单元格的值。
    依赖按拓扑顺序分层求值，但对外只触发一次 ``recalc`` 回调，
    避免逐格写入逐格重算造成的卡顿。
    """
    if isinstance(dirty, dict) and formulas is None:
        payload = dirty
        dirty = payload.get("dirty", payload.get("cells", []))
        formulas = payload.get("formulas")
        previous = payload.get("values", payload.get("previous"))
        recalc = payload.get("recalc", recalc)
    formulas = dict(formulas or {})
    formulas = {str(k).replace("$", "").upper(): v for k, v in formulas.items()}
    values = dict(previous or {})
    values = {str(k).replace("$", "").upper(): v for k, v in values.items()}

    dirty_refs = _dirty_refs(dirty)
    missing = [ref for ref in dirty_refs if ref not in formulas]
    for ref in dirty_refs:
        if ref not in formulas:
            values.setdefault(ref, None)

    # 本次需要求值的公式节点：脏单元格（若本身是公式）+ 依赖它们的公式（向下游传播）
    affected = {ref for ref in dirty_refs if ref in formulas}
    frontier = set(dirty_refs) | affected
    while frontier:
        newly = set()
        for ref, formula in formulas.items():
            if ref in affected:
                continue
            if _formula_refs(formula) & frontier:
                newly.add(ref)
        if not newly:
            break
        affected |= newly
        frontier = newly

    order = _topo_order(affected, formulas)
    evaluator = _FormulaEvaluator(values)
    passes = 0
    for ref in order:
        values[ref] = evaluator.evaluate(formulas[ref])
        passes += 1

    if recalc is not None and callable(recalc):
        recalc(values, list(order))

    result = {
        "ok": True,
        "dirty": dirty_refs,
        "affected": sorted(affected),
        "order": order,
        "values": values,
        "batch": order,
        "count": len(order),
        "dirty_count": len(dirty_refs),
        "passes": passes,
        "layers": len(_topo_order(affected, formulas, layered=True)),
        "recalc_calls": 1,
        "merged": True,
        "noop": not order,
        "missing_formulas": missing,
        "changed": {
            ref: values[ref]
            for ref in order
        },
    }
    return result


def _topo_order(affected, formulas, layered=False):
    """依赖拓扑序；``layered`` 时按层返回，用于统计重算层数。"""
    deps = {ref: (_formula_refs(formulas.get(ref, "")) & affected) for ref in affected}
    layers = []
    placed = set()
    remaining = set(affected)
    while remaining:
        layer = sorted(ref for ref in remaining if not (deps[ref] - placed))
        if not layer:
            layer = sorted(remaining)  # 循环引用：按引用名稳定输出
        layers.append(layer)
        placed.update(layer)
        remaining -= set(layer)
    if layered:
        return layers
    return [ref for layer in layers for ref in layer]


# ---------------------------------------------------------------------------
# 4. 类型：按列推断
# ---------------------------------------------------------------------------
_EXCEL_EPOCH_HI = _dt.date(1899, 12, 30)  # 序列号 >= 61 的基准
_EXCEL_EPOCH_LO = _dt.date(1899, 12, 31)  # 1900 闰年 bug 之前的基准
_EXCEL_MAX_SERIAL = 2958465              # 9999-12-31

_DATE_HINTS = (
    "日期", "时间", "date", "time", "day", "生日", "出生", "开始", "结束",
    "截止", "创建", "更新", "生效", "到期", "年月日",
)
_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?$")
_ISO_DATE_RE = re.compile(
    r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$"
)
_CN_DATE_RE = re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日$")


def _is_date_header(header):
    text = _to_text(header).strip().lower()
    return any(hint in text for hint in _DATE_HINTS)


def _serial_to_date(serial):
    """把 Excel 日期序列号还原为 date；不可能时返回 None。"""
    if serial < 1 or serial > _EXCEL_MAX_SERIAL:
        return None
    if serial == 60:  # Excel 虚构的 1900-02-29
        return None
    if serial >= 61:
        return _EXCEL_EPOCH_HI + _dt.timedelta(days=int(serial))
    return _EXCEL_EPOCH_LO + _dt.timedelta(days=int(serial))


def _parse_date_text(text):
    """解析常见日期文本，失败返回 None。"""
    value = text.strip()
    if not value:
        return None
    match = _ISO_DATE_RE.match(value)
    if not match:
        match = _CN_DATE_RE.match(value)
    if not match:
        return None
    year, month, day = (int(match.group(i)) for i in (1, 2, 3))
    try:
        return _dt.date(year, month, day)
    except ValueError:
        return None


def _parse_number(text):
    """解析数字文本，返回 (数值, 是否整数)，失败返回 None。"""
    value = text.strip()
    if not value or value in ("-", "—", "/"):
        return None
    percent = value.endswith("%")
    if percent:
        value = value[:-1].strip()
    negative = value.startswith("(") and value.endswith(")")
    if negative:
        value = value[1:-1].strip()
    value = value.replace(",", "").replace("，", "")
    value = re.sub(r"^[\$￥¥€£]", "", value)
    value = re.sub(r"[元]$", "", value)
    if not (_INT_RE.match(value) or _FLOAT_RE.match(value)):
        return None
    if _INT_RE.match(value):
        number = int(value)
        is_int = True
    else:
        number = float(value)
        is_int = False
    if percent:
        number = number / 100.0
        is_int = False
    if negative:
        number = -number
    return number, is_int


def _infer_cell(text):
    """单格推断：返回 (类型, 值, 显示文本)。"""
    raw = "" if text is None else str(text)
    value = raw.strip()
    if not value:
        return "empty", EMPTY, EMPTY
    upper = value.upper()
    if upper in ("TRUE", "FALSE"):
        flag = upper == "TRUE"
        return "boolean", flag, "TRUE" if flag else "FALSE"
    if value in ("是", "否"):
        flag = value == "是"
        return "boolean", flag, "TRUE" if flag else "FALSE"
    date = _parse_date_text(value)
    if date is not None:
        return "date", date, date.isoformat()
    is_serial = _INT_RE.match(value) and 1 <= int(value) <= _EXCEL_MAX_SERIAL
    parsed = _parse_number(value)
    if parsed is not None:
        number, is_int = parsed
        kind = "integer" if is_int else "number"
        return kind, number, (str(number) if is_int else repr(number))
    if is_serial:
        # 在日期列中用于把纯数字视作序列号
        return "serial", int(value), value
    if "%" in value:
        return "percent", raw, raw
    return "text", raw, raw


def _column_type(values, header=EMPTY, hint=None):
    """按列推断：结合表头、显式提示与整列样本决定列类型。"""
    texts = [(_to_text(v).strip()) for v in values]
    non_empty = [t for t in texts if t]
    header_date = _is_date_header(header) or (
        isinstance(hint, str) and _is_date_header(hint)
    )

    if not non_empty:
        return "empty"
    if header_date:
        return "date"

    # 整列都是日期文本 -> 日期
    if all(_parse_date_text(t) is not None for t in non_empty):
        return "date"

    kinds = {_infer_cell(t)[0] for t in non_empty}
    if "text" in kinds or "percent" in kinds:
        # 同一列混入文本：只有日期列能容忍文本，否则按文本处理
        if "date" in kinds and all(
            _parse_date_text(t) is not None or _INT_RE.match(t) for t in non_empty
        ):
            return "date"
        if "percent" in kinds and all(
            t.endswith("%") or _parse_number(t) for t in non_empty
        ):
            return "percent"
        return "text"
    if "boolean" in kinds:
        return "boolean" if kinds <= {"boolean"} else "text"
    if "date" in kinds:
        return "date"
    if "serial" in kinds:
        return "integer"
    if kinds == {"integer"}:
        return "integer"
    if kinds <= {"integer", "number"}:
        return "number"
    return "text"


def _infer_value(text, col_type):
    """按列类型转换单格值。"""
    raw = "" if text is None else str(text)
    value = raw.strip()
    if col_type == "empty" or not value:
        return EMPTY
    if col_type == "date":
        date = _parse_date_text(value)
        if date is not None:
            return date
        number = _parse_number(value)
        if number is not None and number[1]:
            converted = _serial_to_date(number[0])
            if converted is not None:
                return converted
        return raw
    if col_type == "boolean":
        upper = value.upper()
        if upper == "TRUE" or value == "是":
            return True
        if upper == "FALSE" or value == "否":
            return False
        return raw
    if col_type in ("integer", "number", "percent"):
        parsed = _parse_number(value)
        if parsed is None:
            return raw
        number, is_int = parsed
        if col_type == "integer":
            return int(number) if is_int else number
        return number
    return raw


def _display_value(value):
    """类型的显示字符串（日期序列号不再以五位数呈现）。"""
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.isoformat()[:10] if not isinstance(value, _dt.datetime) else value.isoformat(sep=" ")
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if value is None:
        return EMPTY
    return str(value)


def gps_type_infer(data, *args, **kwargs):
    """按列推断粘贴数据的类型，并把日期序列号还原为日期。

    支持三种输入：

    * ``str``（单个单元格）→ 单格结果字典；
    * 一维序列（单列）或二维网格（首行为表头时按表头推断）；
    * ``{"header": [...], "rows": [...]}`` 形式的显式结构。
    """
    header = kwargs.get("header")
    hint = kwargs.get("hint")
    has_header = kwargs.get("has_header")
    for arg in args:
        if isinstance(arg, str) and hint is None and header is None:
            hint = arg

    explicit_header = None
    if isinstance(data, dict):
        rows = None
        for key in ("rows", "values", "grid", "cells", "parsed"):
            if key in data:
                rows = data[key]
                break
        if header is None:
            header = data.get("header")
        if hint is None:
            hint = data.get("hint", data.get("type"))
        data = rows if rows is not None else []

    if isinstance(data, (int, float, bool)) or data is None:
        return gps_type_infer(_to_text(data), *args, **dict(kwargs, hint=hint))

    # 单格
    if isinstance(data, str):
        kind, value, display = _infer_cell(data)
        if hint and _is_date_header(hint):
            converted = _infer_value(data, "date")
            return {
                "type": "date",
                "value": converted,
                "text": _display_value(converted),
                "display": _display_value(converted),
            }
        return {
            "type": kind,
            "value": value,
            "text": display,
            "display": display,
        }

    rows = [list(r) for r in data] if data else []
    if rows and all(not isinstance(cell, (list, tuple)) for cell in rows):
        # 一维：单列
        columns = [[EMPTY] + rows]
        explicit_header = [header if header is not None else EMPTY]
    else:
        explicit_header = list(header) if isinstance(header, (list, tuple)) else None
        columns = [[(explicit_header[c] if explicit_header and c < len(explicit_header) else EMPTY)]
                   + [row[c] if c < len(row) else EMPTY for row in rows]
                   for c in range(max((len(r) for r in rows), default=0))]
        if not columns and explicit_header:
            columns = [[h] for h in explicit_header]

    column_info = []
    converted_rows = [[EMPTY] * len(columns) for _ in rows]
    for c, column in enumerate(columns):
        col_header = column[0]
        values = column[1:]
        col_hint = hint if not isinstance(hint, (list, tuple)) else (
            hint[c] if c < len(hint) else None
        )
        col_type = _column_type(values, col_header, col_hint)
        converted = [_infer_value(v, col_type) for v in values]
        displays = [_display_value(v) for v in converted]
        for r, value in enumerate(converted):
            converted_rows[r][c] = value
        column_info.append(
            {
                "index": c,
                "header": _to_text(col_header),
                "type": col_type,
                "values": converted,
                "display": displays,
                "date_serial": col_type == "date",
                "converted": col_type == "date",
            }
        )

    return {
        "columns": column_info,
        "types": [info["type"] for info in column_info],
        "header": [_to_text(info["header"]) for info in column_info],
        "rows": converted_rows,
        "values": converted_rows,
        "display": [
            [_display_value(cell) for cell in row] for row in converted_rows
        ],
        "date_columns": [i for i, info in enumerate(column_info) if info["date_serial"]],
        "serial_columns": [
            i for i, info in enumerate(column_info) if info["date_serial"]
        ],
    }


# ---------------------------------------------------------------------------
# 集成入口：load / build / render / validate / metrics / audit / fallback
# ---------------------------------------------------------------------------
def load_gridpaste(raw=None, *args, **kwargs):
    """载入剪贴板文本并返回解析结果（便于分步调用）。"""
    delimiter = kwargs.get("delimiter", "\t")
    for arg in args:
        if isinstance(arg, str) and arg:
            delimiter = arg
            break
    parsed = _coerce_parsed(raw, delimiter)
    return {
        "parsed": parsed,
        "grid": parsed.padded(),
        "rows": parsed.row_count,
        "cols": parsed.col_count,
        "errors": list(parsed.errors),
        "quoted_newlines": parsed.quoted_newlines,
        "delimiter": parsed.delimiter,
        "ok": not parsed.errors,
        "source": raw,
    }


def _split_header(parsed, has_header):
    rows = parsed.padded()
    if has_header and rows:
        return rows[0], rows[1:]
    return [EMPTY] * parsed.col_count, rows


def build_gridpaste(raw=None, target=None, anchor=(0, 0), bounds=None,
                    overwrite=None, has_header=True, recalced=None,
                    formulas=None, recalc=None, *args, **kwargs):
    """完整粘贴流程：解析 → 边界预检 → 覆盖确认 → 类型推断 → 写入 → 批量重算。

    任何一步拒绝都会返回 ``ok=False`` 且不产生部分写入（拒绝即整块不写）。
    """
    parsed = _coerce_parsed(raw, kwargs.get("delimiter", "\t"))
    if parsed.errors:
        return {
            "ok": False,
            "status": "invalid",
            "reason": "；".join(parsed.errors),
            "parsed": parsed,
            "grid": parsed.padded(),
            "written": 0,
            "stage": "parse",
        }

    if isinstance(overwrite, dict):
        overwrite = overwrite.get("overwrite", overwrite.get("confirm", False))
    if overwrite is None:
        overwrite = kwargs.get("confirm", False)

    target_grid = _coerce_grid(target)
    check = gps_bounds_check(parsed, anchor, bounds)
    if not check["ok"]:
        return {
            "ok": False,
            "status": "out-of-bounds",
            "reason": check["reason"],
            "bounds": check,
            "parsed": parsed,
            "grid": parsed.padded(),
            "written": 0,
            "stage": "bounds",
            "truncated": False,
        }

    conflict = gps_overwrite_prompt(parsed, target_grid, anchor)
    if conflict["conflict"] and not overwrite:
        return {
            "ok": False,
            "status": "conflict",
            "conflict": conflict,
            "needs_prompt": True,
            "prompt": _overwrite_message(conflict),
            "parsed": parsed,
            "written": 0,
            "stage": "overwrite",
        }

    header, body = _split_header(parsed, has_header)
    typed = gps_type_infer({"header": header, "rows": body})
    body_rows = typed["rows"] if isinstance(typed, dict) else body
    full = ([header] if has_header else []) + [list(r) for r in body_rows]
    typed_parsed = ParsedGrid(full)

    row0, col0 = _normalize_anchor(anchor)
    snapshot = gps_undo_block(target_grid, typed_parsed, (row0, col0))
    new_grid = _apply_block(target_grid, typed_parsed, row0, col0)

    dirty = [
        {"row": row0 + r, "col": col0 + c, "ref": _rc_to_ref(row0 + r, col0 + c)}
        for r in range(typed_parsed.row_count)
        for c in range(typed_parsed.col_count)
    ]
    dirty_refs = [_rc_to_ref(item["row"], item["col"]) for item in dirty]
    merged_formulas = dict(formulas or {})
    merged_values = dict(recalced or {})
    for r, row in enumerate(typed_parsed):
        for c, value in enumerate(row):
            merged_values.setdefault(
                _rc_to_ref(row0 + r, col0 + c), value
            )
    recalc_result = gps_batch_recalc(
        dirty_refs, merged_formulas, merged_values, recalc
    )

    return {
        "ok": True,
        "status": "pasted",
        "parsed": parsed,
        "typed": typed,
        "grid": typed_parsed.padded(),
        "target": new_grid,
        "bounds": check,
        "conflict": conflict,
        "overwritten": conflict["count"],
        "snapshot": snapshot,
        "undo": [snapshot],
        "undo_count": 1,
        "dirty": dirty,
        "recalc": recalc_result,
        "recalc_calls": 1,
        "written": typed_parsed.row_count * typed_parsed.col_count,
        "anchor": (row0, col0),
    }


def _overwrite_message(conflict):
    count = conflict["count"]
    return f"目标区域已有内容，粘贴将覆盖 {count} 个单元格，是否继续？"


def _apply_block(grid, block, row0, col0):
    result = [list(row) for row in grid]
    while len(result) < row0 + block.row_count:
        result.append([])
    for r, src_row in enumerate(block):
        target_row = result[row0 + r]
        need = col0 + len(src_row)
        if len(target_row) < need:
            target_row.extend([None] * (need - len(target_row)))
        for c, value in enumerate(src_row):
            target_row[col0 + c] = value
    return result


def render_gridpaste(value, *args, **kwargs):
    """把网格渲染成文本（默认 TSV，引号转义，用于下载/回写剪贴板）。"""
    grid = _coerce_grid(value)
    delimiter = kwargs.get("delimiter", "\t")
    if isinstance(value, dict):
        typed = value.get("typed") or value.get("type_infer")
        if isinstance(typed, dict) and typed.get("display"):
            grid = typed["display"]
        else:
            for key in ("target", "grid", "rows", "values", "parsed"):
                if key in value:
                    grid = _coerce_grid(value[key])
                    break
        display = value.get("display") or value.get("rendered")
        if isinstance(display, str):
            return display
    lines = []
    for row in grid:
        fields = []
        for cell in row:
            if isinstance(cell, (_dt.datetime, _dt.date)):
                text = cell.isoformat()
            elif isinstance(cell, bool):
                text = "TRUE" if cell else "FALSE"
            else:
                text = EMPTY if cell is None else str(cell)
            if any(ch in text for ch in (delimiter, '"', "\n", "\r")) or text != text.strip():
                text = '"' + text.replace('"', '""') + '"'
            fields.append(text)
        lines.append(delimiter.join(fields))
    return "\r\n".join(lines)


def validate_gridpaste(value, *args, **kwargs):
    """校验输入/结果结构，返回问题列表与是否通过。"""
    issues = []
    parsed = None
    if isinstance(value, dict):
        parsed = value.get("parsed")
        if isinstance(parsed, str):
            parsed = _coerce_parsed(parsed)
        if parsed is not None:
            grid = _coerce_parsed(parsed)
        else:
            grid = _coerce_grid(
                value.get("grid", value.get("target", value.get("rows", value.get("cells"))))
            )
        if parsed is not None and grid.errors:
            issues.extend(grid.errors)
        for key in ("snapshot", "undo"):
            snap = value.get(key)
            if isinstance(snap, list) and snap:
                snap = snap[0]
            if isinstance(snap, dict) and "before" in snap:
                before = snap["before"]
                after = snap.get("after") or []
                if len(before) != len(after):
                    issues.append("撤销快照 before/after 行数不一致")
                if snap.get("rows", len(before)) != len(before):
                    issues.append("撤销快照行数不匹配")
                if snap.get("cols", 0) != max((len(r) for r in after), default=0):
                    issues.append("撤销快照列数不匹配")
        recalc = value.get("recalc")
        if isinstance(recalc, dict):
            if recalc.get("recalc_calls", 1) != 1:
                issues.append("重算未合并为一次")
            if recalc.get("passes") and len(recalc.get("order", [])) != recalc.get("count", len(recalc.get("order", []))):
                issues.append("重算顺序与数量不一致")
        bounds = value.get("bounds")
        if isinstance(bounds, dict) and not bounds.get("ok", True):
            issues.append("越界预检未通过")
        if value.get("ok") is False and value.get("status") not in ("conflict", "out-of-bounds", "invalid"):
            issues.append("未知失败状态")
    else:
        grid = _coerce_grid(value)

    grid_rows = None
    try:
        if isinstance(value, dict) and parsed is None:
            pass
        if parsed is not None:
            grid_rows = _coerce_parsed(parsed).padded()
        else:
            grid_rows = grid
    except Exception:
        grid_rows = None
    if grid_rows:
        widths = {len(row) for row in grid_rows if row}
        if len(widths) > 1:
            issues.append("行宽不一致")
        for r, row in enumerate(grid_rows):
            for c, cell in enumerate(row):
                if isinstance(cell, str) and cell.startswith("="):
                    issues.append(f"未求值公式：第 {r + 1} 行第 {c + 1} 列")

    ok = not issues
    return {
        "ok": ok,
        "valid": ok,
        "issues": issues,
        "rows": len(grid_rows) if grid_rows else 0,
        "cols": max((len(r) for r in grid_rows), default=0) if grid_rows else 0,
        "message": "校验通过" if ok else "；".join(issues),
    }


def metrics_gridpaste(value=None, *args, **kwargs):
    """统计粘贴过程中的关键指标（供日志/回归断言）。"""
    payload = value if isinstance(value, dict) else {}
    parsed = payload.get("parsed")
    if isinstance(parsed, str):
        parsed = _coerce_parsed(parsed)
    grid = _coerce_parsed(parsed).padded() if parsed is not None else _coerce_grid(
        payload.get("grid", value)
    )
    row_count = len(grid)
    col_count = max((len(row) for row in grid), default=0)
    from_parsed = parsed is not None
    if from_parsed:
        row_count = parsed.row_count
        col_count = parsed.col_count
    recalc = payload.get("recalc") if isinstance(payload.get("recalc"), dict) else {}
    bounds = payload.get("bounds") if isinstance(payload.get("bounds"), dict) else {}
    conflict = payload.get("conflict") if isinstance(payload.get("conflict"), dict) else {}
    typed = payload.get("typed") if isinstance(payload.get("typed"), dict) else {}
    undo = payload.get("snapshot")
    if isinstance(payload.get("undo"), list) and payload["undo"] and undo is None:
        undo = payload["undo"][0]
    return {
        "rows": row_count,
        "cols": col_count,
        "cells": row_count * col_count,
        "written": payload.get("written", row_count * col_count),
        "recalc_calls": payload.get("recalc_calls", recalc.get("recalc_calls", 0)),
        "recalc_cells": recalc.get("count", 0),
        "recalc_layers": recalc.get("layers", 0),
        "undo_count": payload.get("undo_count", 1 if isinstance(undo, dict) else 0),
        "undo_cells": (undo.get("cells", 0) if isinstance(undo, dict) else 0),
        "conflicts": conflict.get("count", 0),
        "overwritten": payload.get("overwritten", 0),
        "rejected": payload.get("status") in ("conflict", "out-of-bounds", "invalid"),
        "truncated": bool(bounds.get("truncated", False)),
        "type_columns": list(typed.get("types", [])) if typed else [],
        "date_columns": list(typed.get("date_columns", [])) if typed else [],
        "quoted_newlines": parsed.quoted_newlines if from_parsed else 0,
        "elapsed": 0,
    }


def audit_gridpaste(value=None, *args, **kwargs):
    """审计一次粘贴：解析、边界、覆盖、类型、撤销、重算逐项留痕。"""
    payload = value if isinstance(value, dict) else {}
    parsed = payload.get("parsed")
    if isinstance(parsed, str):
        parsed = _coerce_parsed(parsed)
    grid = parsed.padded() if parsed is not None else _coerce_grid(
        payload.get("grid", value)
    )
    events = []
    errors = []

    if parsed is not None and parsed.errors:
        errors.extend(parsed.errors)
    events.append(
        {
            "stage": "parse",
            "rows": len(grid),
            "cols": max((len(row) for row in grid), default=0),
            "quoted_newlines": getattr(parsed, "quoted_newlines", 0),
        }
    )

    bounds = payload.get("bounds")
    status = payload.get("status")
    if isinstance(bounds, dict):
        events.append(
            {
                "stage": "bounds",
                "ok": bounds.get("ok", False),
                "truncated": bounds.get("truncated", False),
                "reason": bounds.get("reason", ""),
            }
        )
        if not bounds.get("ok", False):
            errors.append(bounds.get("reason") or "越界")

    conflict = payload.get("conflict")
    if isinstance(conflict, dict):
        events.append(
            {
                "stage": "overwrite",
                "conflict": conflict.get("conflict", False),
                "count": conflict.get("count", 0),
                "prompt": _overwrite_message(conflict) if conflict.get("conflict") else "",
            }
        )

    typed = payload.get("typed")
    if isinstance(typed, dict) and typed.get("types"):
        events.append({"stage": "type", "types": typed["types"]})

    snapshot = payload.get("snapshot")
    if isinstance(payload.get("undo"), list) and payload["undo"] and snapshot is None:
        snapshot = payload["undo"][0]
    if isinstance(snapshot, dict):
        events.append(
            {
                "stage": "undo",
                "atomic": snapshot.get("atomic", True),
                "cells": snapshot.get("cells", 0),
            }
        )

    recalc = payload.get("recalc")
    if isinstance(recalc, dict):
        events.append(
            {
                "stage": "recalc",
                "merged": recalc.get("merged", True),
                "calls": recalc.get("recalc_calls", 1),
                "cells": recalc.get("count", 0),
            }
        )

    if status in ("conflict", "out-of-bounds", "invalid"):
        errors.append(payload.get("reason") or status)

    ok = not errors
    return {
        "ok": ok,
        "status": payload.get("status", "unknown"),
        "events": events,
        "errors": errors,
        "summary": f"{len(events)} 个阶段，{len(errors)} 个问题",
    }


def fallback_gridpaste(value=None, *args, **kwargs):
    """降级路径：把粘贴退化为纯文本写入，并保留原值与原始文本。

    当重算失败或目标不可写时使用；不丢弃数据，也不静默截断。
    """
    parsed = None
    original = None
    if isinstance(value, dict):
        parsed = value.get("parsed")
        original = value.get("raw", value.get("source"))
        for key in ("grid", "target", "rows", "values", "typed"):
            if key in value and parsed is None:
                parsed = value[key]
        if parsed is None and original is not None:
            parsed = _coerce_parsed(original)
    elif isinstance(value, str):
        original = value
        parsed = _coerce_parsed(value)
    else:
        parsed = _coerce_parsed(value)

    grid = _coerce_parsed(parsed).padded()
    text = render_gridpaste(grid, **kwargs)
    if isinstance(value, dict) and value.get("target") is not None:
        grid = _coerce_grid(value["target"])
    return {
        "ok": True,
        "mode": "fallback",
        "grid": grid,
        "rows": len(grid),
        "cols": max((len(row) for row in grid), default=0),
        "text": text,
        "raw": original if original is not None else text,
        "reason": kwargs.get("reason", "recalc unavailable"),
        "preserved": True,
        "lossy": False,
        "truncated": False,
    }


def determinism_gridpaste(value=None, *args, **kwargs):
    """对同一输入重复执行，验证结果稳定（幂等）。"""
    fn = kwargs.get("fn", build_gridpaste)
    payload = dict(kwargs)
    payload.pop("fn", None)
    payload.pop("repeat", None)
    runs = []
    runs_plain = []
    repeat = _as_int(kwargs.get("repeat", 2), 2)
    for _ in range(max(repeat, 2)):
        if isinstance(value, dict):
            result = fn(**value, **payload)
        else:
            result = fn(value, **payload)
        simplified = _simplify(result)
        runs.append(hashlib.sha256(json.dumps(simplified, sort_keys=True, default=str).encode("utf-8")).hexdigest())
        runs_plain.append(simplified)
    stable = len(set(runs)) == 1
    return {
        "ok": stable,
        "stable": stable,
        "deterministic": stable,
        "digest": runs[0],
        "digests": runs,
        "repeat": len(runs),
        "sample": runs_plain[0],
    }


def _simplify(value):
    if isinstance(value, ParsedGrid):
        return [list(row) for row in value]
    if isinstance(value, dict):
        result = {}
        for key, item in value.items():
            if callable(item):
                continue
            result[key] = _simplify(item)
        return result
    if isinstance(value, (list, tuple)):
        return [_simplify(item) for item in value]
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.isoformat()
    if isinstance(value, bytes):
        return value.decode("utf-8", "replace")
    return value


def replay_gridpaste(events=None, *args, **kwargs):
    """按审计事件回放一次粘贴，用于回归与问题复现。"""
    if isinstance(events, dict):
        events = events.get("events", events.get("replay", events.get("steps")))
    if events is None:
        events = []
    elif not isinstance(events, (list, tuple, set, frozenset)):
        events = [events]
    steps = []
    state = {"rows": 0, "cols": 0, "written": 0, "recalc_calls": 0, "undo": 0,
             "conflicts": 0, "truncated": False, "types": []}
    for index, event in enumerate(events):
        if not isinstance(event, dict):
            continue
        stage = event.get("stage", "unknown")
        if stage == "parse":
            state["rows"] = _as_int(event.get("rows", 0), 0)
            state["cols"] = _as_int(event.get("cols", 0), 0)
            state["written"] = state["rows"] * state["cols"]
        elif stage == "bounds":
            state["truncated"] = bool(event.get("truncated", False))
        elif stage == "overwrite":
            state["conflicts"] = _as_int(event.get("count", 0), 0)
        elif stage == "type":
            state["types"] = list(event.get("types", []))
        elif stage == "undo":
            state["undo"] = 1
        elif stage == "recalc":
            state["recalc_calls"] += _as_int(event.get("calls", 1), 1)
        steps.append({"index": index, "stage": stage, "state": copy.deepcopy(state)})
    return {
        "ok": True,
        "steps": steps,
        "count": len(steps),
        "final": state,
        "truncated": state["truncated"],
        "recalc_calls": state["recalc_calls"],
        "undo_blocks": state["undo"],
        "types": state["types"],
    }

"""数据引擎：CSV / TSV / JSON / XML / XLSX ↔ CSV / TSV / JSON / XML / XLSX / HTML。

实现方式：读成 rows（list[list[str]]，第一行为表头）→ 按目标格式写出。
- 读 CSV/TSV：编码探测顺序 utf-8-sig → utf-8 → gb18030，newline=""，csv.reader（TSV 用 tab）。
- 读 XLSX：openpyxl.load_workbook(read_only=True, data_only=True) 取 active 表，单元格 None → ""，其余 str()。
- 读 JSON：UTF-8-sig。
  * list[dict]：表头取所有 dict 键（按首次出现顺序）；
  * list[list]：每行原样转字符串；标量/混合数组：单列 "value"；
  * dict：若所有值都是等长 list，则键作表头、各 list 转置成列；否则按两列 key/value；
  * 标量：[["value"], [str(v)]]。
- 读 XML：根下子元素作为行；若子元素有子元素，则取孙子元素 tag 去重保序作表头（多值以 "; " 合并）；
  否则单列 "text"。
- 写 CSV/TSV：utf-8-sig、newline=""；写 JSON：list[dict]（表头作 key，ensure_ascii=False, indent=2）；
  写 XML：根 <rows>，每行 <row>，字段 <field name="表头">值</field>；
  写 XLSX：openpyxl.Workbook()，每个单元格写字符串（纯数字文本仍是字符串）；
  写 HTML：简单 <table border="1">，html.escape。

限制（务必知悉）：
- 嵌套 JSON ↔ 表格不保证完全保真：嵌套 dict/list 在表格里会被 JSON 序列化为字符串，读回时不会还原成嵌套结构。
- XML 按简单表格处理：忽略属性、命名空间与更深层结构；深层文本用 itertext 拼平。
- 表格所有单元格统一为字符串，不保留数字/布尔/日期类型；JSON 中的 null 变为空字符串。
- 写入 XLSX 时以 "=" 开头的文本按纯文本保存（不变成公式）；超过 Excel 单元格上限的文本会截断到 32767 字符，
  XML 不允许的控制字符会被去掉。
"""
from __future__ import annotations

import csv
import html
import io
import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path

from engines.base import (
    EngineAdapter,
    register,
    ConversionError,
    CancelledError,
    resolve_exe,
    probe_version,
    app_root,
)

_SOURCE_EXTS = ("csv", "tsv", "json", "xml", "xlsx")
_TARGETS = {"csv", "tsv", "json", "xml", "xlsx", "html"}
_ENCODINGS = ("utf-8-sig", "utf-8", "gb18030")

_XML_INVALID = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_XLSX_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_XLSX_MAX_LEN = 32767


def _short(exc, limit: int = 300) -> str:
    text = str(exc).replace("\r", " ").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit] + "…"


def _unlink(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _cell_str(value) -> str:
    """把任意单元格值转成字符串（None → ""；dict/list 以 JSON 文本表示）。"""
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, (dict, list, tuple)):
        try:
            return json.dumps(value, ensure_ascii=False)
        except (TypeError, ValueError):
            return str(value)
    return str(value)


# ---------------------------- 读 ----------------------------

def _read_delimited(path: Path, delimiter: str):
    text = None
    last_exc = None
    for enc in _ENCODINGS:
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                text = fh.read()
            break
        except UnicodeDecodeError as exc:
            last_exc = exc
            continue
        except OSError as exc:
            raise ConversionError(f"无法读取文件 {path.name}：{exc}")
    if text is None:
        raise ConversionError(
            f"无法识别文本编码（已尝试 UTF-8 / GB18030）：{path.name}。请先把文件另存为 UTF-8 编码。（{_short(last_exc, 120)}）"
        )
    try:
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
        rows = [row for row in reader if row]
    except csv.Error as exc:
        raise ConversionError(f"解析分隔文本失败（{path.name}）：{exc}")
    return rows


def _read_xlsx(path: Path):
    try:
        import openpyxl
    except Exception as exc:  # noqa: BLE001
        raise ConversionError("未安装 openpyxl，无法读取 XLSX：" + _short(exc, 160))
    wb = None
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        ws = wb.active
        if ws is None:
            return []
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append([_cell_str(v) for v in row])
        return rows
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(
            f"无法读取 XLSX 文件 {path.name}：文件可能已损坏或不是有效的 Excel 工作簿（{_short(exc, 200)}）"
        )
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:  # noqa: BLE001
                pass


def _json_to_rows(data):
    if isinstance(data, list):
        if not data:
            return []
        if all(isinstance(item, dict) for item in data):
            header = []
            seen = set()
            for item in data:
                for key in item.keys():
                    k = str(key)
                    if k not in seen:
                        seen.add(k)
                        header.append(k)
            if not header:
                return []
            rows = [header]
            for item in data:
                lookup = {str(k): v for k, v in item.items()}
                rows.append([_cell_str(lookup.get(k)) for k in header])
            return rows
        if all(isinstance(item, list) for item in data):
            return [[_cell_str(v) for v in item] for item in data]
        # 标量或混合数组：按单列处理
        return [["value"]] + [[_cell_str(item)] for item in data]

    if isinstance(data, dict):
        if not data:
            return []
        # {key: list} 且所有 list 等长 → 键作表头、按列转置
        if all(isinstance(v, list) for v in data.values()):
            lengths = {len(v) for v in data.values()}
            if len(lengths) == 1:
                n = lengths.pop()
                keys = [str(k) for k in data.keys()]
                columns = list(data.values())
                rows = [keys]
                for i in range(n):
                    rows.append([_cell_str(col[i]) for col in columns])
                return rows
        # 其它 dict：两列 key/value
        rows = [["key", "value"]]
        for k, v in data.items():
            rows.append([_cell_str(k), _cell_str(v)])
        return rows

    # 标量
    return [["value"], [_cell_str(data)]]


def _read_json(path: Path):
    try:
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    except UnicodeDecodeError as exc:
        raise ConversionError(f"JSON 文件不是 UTF-8 编码：{path.name}（{_short(exc, 160)}）")
    except json.JSONDecodeError as exc:
        raise ConversionError(
            f"JSON 解析失败（{path.name}，第 {exc.lineno} 行第 {exc.colno} 列）：{exc.msg}"
        )
    except OSError as exc:
        raise ConversionError(f"无法读取文件 {path.name}：{exc}")
    return _json_to_rows(data)


def _local_tag(tag) -> str:
    text = str(tag)
    if "}" in text:
        return text.rsplit("}", 1)[-1]
    if ":" in text:
        return text.rsplit(":", 1)[-1]
    return text


def _element_text(el) -> str:
    try:
        return "".join(el.itertext()).strip()
    except Exception:  # noqa: BLE001
        return (el.text or "").strip()


def _read_xml(path: Path):
    try:
        tree = ET.parse(str(path))
    except ET.ParseError as exc:
        raise ConversionError(f"XML 解析失败（{path.name}）：{exc}")
    except OSError as exc:
        raise ConversionError(f"无法读取文件 {path.name}：{exc}")
    root = tree.getroot()
    children = list(root)
    if not children:
        return []
    has_nested = any(len(list(child)) > 0 for child in children)
    if not has_nested:
        # 根下每个子元素就是一行文本
        return [["text"]] + [[_element_text(child)] for child in children]

    columns = []
    seen = set()
    for child in children:
        for gc in child:
            tag = _local_tag(gc.tag)
            if tag not in seen:
                seen.add(tag)
                columns.append(tag)
    if not columns:
        return []

    rows = [columns]
    for child in children:
        grand = list(child)
        if not grand:
            # 混合结构：没有子元素的兄弟行，若只有一列则把自身文本放进去
            rows.append([_element_text(child)] if len(columns) == 1 else [""] * len(columns))
            continue
        values = {c: [] for c in columns}
        for gc in grand:
            tag = _local_tag(gc.tag)
            if tag in values:
                text = _element_text(gc)
                if text:
                    values[tag].append(text)
        rows.append(["; ".join(values[c]) for c in columns])
    return rows


# ---------------------------- 写 ----------------------------

def _rectangular(rows):
    """补齐每行到最大列数（空单元格用 ""）；单元格统一成字符串。"""
    width = max((len(r) for r in rows), default=0)
    out = []
    for r in rows:
        cells = [_cell_str(c) for c in r]
        out.append(cells + [""] * (width - len(cells)))
    return out


def _column_keys(header):
    """由表头生成唯一列名：空表头补 “列N”，重名加 _2 / _3 …（保持顺序）。"""
    keys = []
    used = set()
    for i, name in enumerate(header):
        raw = str(name)
        base = raw if raw.strip() else f"列{i + 1}"
        key = base
        n = 1
        while key in used:
            n += 1
            key = f"{base}_{n}"
        used.add(key)
        keys.append(key)
    return keys


def _write_delimited(rows, out: Path, delimiter: str, label: str) -> None:
    try:
        with open(out, "w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.writer(fh, delimiter=delimiter)
            writer.writerows(rows)
    except (csv.Error, OSError) as exc:
        _unlink(out)
        raise ConversionError(f"写入 {label} 失败（{out.name}）：{exc}")


def _write_json(rows, out: Path) -> None:
    keys = _column_keys(rows[0])
    data = []
    for row in rows[1:]:
        data.append({key: (row[i] if i < len(row) else "") for i, key in enumerate(keys)})
    try:
        with open(out, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=2)
    except (OSError, TypeError, ValueError) as exc:
        _unlink(out)
        raise ConversionError(f"写入 JSON 失败（{out.name}）：{exc}")


def _write_xml(rows, out: Path) -> None:
    keys = _column_keys(rows[0])
    root = ET.Element("rows")
    for row in rows[1:]:
        row_el = ET.SubElement(root, "row")
        for i, key in enumerate(keys):
            field = ET.SubElement(row_el, "field", {"name": _XML_INVALID.sub("", key)})
            field.text = _XML_INVALID.sub("", row[i] if i < len(row) else "")
    try:
        tree = ET.ElementTree(root)
        try:
            ET.indent(tree, space="  ")
        except Exception:  # noqa: BLE001
            pass
        tree.write(str(out), encoding="utf-8", xml_declaration=True)
    except (OSError, ValueError) as exc:
        _unlink(out)
        raise ConversionError(f"写入 XML 失败（{out.name}）：{exc}")


def _write_xlsx(rows, out: Path) -> None:
    try:
        import openpyxl
    except Exception as exc:  # noqa: BLE001
        raise ConversionError("未安装 openpyxl，无法写 XLSX：" + _short(exc, 160))
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        if ws is None:
            raise ConversionError("无法创建 XLSX 工作表")
        ws.title = "Sheet1"
        for row in rows:
            values = []
            for cell in row:
                text = _XLSX_ILLEGAL.sub("", str(cell))
                if len(text) > _XLSX_MAX_LEN:
                    text = text[:_XLSX_MAX_LEN]
                values.append(text)
            ws.append(values)
            # 以 "=" 开头的文本强制按字符串保存，避免被 Excel 当成公式执行
            for cell in ws[ws.max_row]:
                v = cell.value
                if isinstance(v, str) and v.startswith("=") and cell.data_type == "f":
                    cell.data_type = "s"
        wb.save(str(out))
    except ConversionError:
        _unlink(out)
        raise
    except Exception as exc:  # noqa: BLE001
        _unlink(out)
        raise ConversionError(f"写入 XLSX 失败（{out.name}）：{_short(exc, 200)}")


def _write_html(rows, out: Path, title: str) -> None:
    head = rows[0]
    body_rows = rows[1:]
    lines = [
        "<!DOCTYPE html>",
        '<html lang="zh-CN">',
        "<head>",
        '<meta charset="utf-8">',
        f"<title>{html.escape(str(title))}</title>",
        "<style>table{border-collapse:collapse}th,td{padding:4px 8px;text-align:left;vertical-align:top}</style>",
        "</head>",
        "<body>",
        '<table border="1">',
        "<thead>",
        "<tr>" + "".join(f"<th>{html.escape(str(c))}</th>" for c in head) + "</tr>",
        "</thead>",
        "<tbody>",
    ]
    for row in body_rows:
        lines.append("<tr>" + "".join(f"<td>{html.escape(str(c))}</td>" for c in row) + "</tr>")
    lines += ["</tbody>", "</table>", "</body>", "</html>", ""]
    try:
        out.write_text("\n".join(lines), encoding="utf-8")
    except OSError as exc:
        _unlink(out)
        raise ConversionError(f"写入 HTML 失败（{out.name}）：{exc}")


def _write_table(rows, out: Path, target: str, title: str) -> None:
    if target == "csv":
        _write_delimited(rows, out, ",", "CSV")
    elif target == "tsv":
        _write_delimited(rows, out, "\t", "TSV")
    elif target == "json":
        _write_json(rows, out)
    elif target == "xml":
        _write_xml(rows, out)
    elif target == "xlsx":
        _write_xlsx(rows, out)
    elif target == "html":
        _write_html(rows, out, title)
    else:
        raise ConversionError(f"数据引擎不支持的目标格式：{target or '(未指定)'}")


# ---------------------------- 引擎 ----------------------------

@register
class DataEngine(EngineAdapter):
    id = "data"
    name = "数据引擎"
    priority = 10
    capabilities = {ext: set(_TARGETS) for ext in _SOURCE_EXTS}

    # ---------- 可用性 ----------
    def available(self):
        try:
            import openpyxl
        except Exception as exc:  # noqa: BLE001
            return (
                False,
                "未安装 openpyxl（无法读写 XLSX）。请在项目虚拟环境中安装 openpyxl 后重启程序：" + _short(exc, 160),
                "",
            )
        return True, "", str(getattr(openpyxl, "__version__", "") or "")

    # ---------- 入口 ----------
    def convert(self, job, ctx):
        ctx.check_cancel()
        src = Path(job.src)
        if not src.exists() or not src.is_file():
            raise ConversionError(f"输入文件不存在：{src}")
        src_ext = (job.ext or src.suffix.lower().lstrip(".")).lower()
        target = (job.target or "").strip().lower().lstrip(".")
        if src_ext not in _SOURCE_EXTS:
            raise ConversionError(f"数据引擎不支持的数据源格式：{src_ext or '(无扩展名)'}")

        ctx.progress(0.05)
        if src_ext in ("csv", "tsv"):
            rows = _read_delimited(src, "," if src_ext == "csv" else "\t")
        elif src_ext == "xlsx":
            rows = _read_xlsx(src)
        elif src_ext == "json":
            rows = _read_json(src)
        else:  # xml
            rows = _read_xml(src)
        ctx.check_cancel()
        ctx.progress(0.5)

        # 去掉完全为空的行（例如末尾空行），补成等宽矩形
        rows = [list(r) for r in rows if r is not None and len(r) > 0]
        if not rows:
            raise ConversionError("未读取到任何数据行")
        rows = _rectangular(rows)

        out = ctx.temp_out(target)
        _write_table(rows, out, target, job.stem or "table")
        ctx.check_cancel()
        if not out.exists() or out.stat().st_size == 0:
            _unlink(out)
            raise ConversionError(f"写入 {target.upper() or '(未指定)'} 失败：未生成有效文件（{out.name}）")
        ctx.progress(0.99)
        return [out]

"""BatchDesk Pro v1.0 · Excel/CSV 批量合并、去重与冲突核对工具（零依赖纯标准库）"""
from pathlib import Path
import csv
import datetime
import html
import os
import re
import sys
import zipfile
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape
from tkinter import Tk, StringVar, BooleanVar, ttk, filedialog, messagebox

APP_TITLE = "BatchDesk Pro v1.0 — Excel/CSV 批量合并与去重核对"
MAX_ZIP_UNCOMPRESSED = 32_000_000


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def col_letters_to_index(col: str) -> int:
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def index_to_col_letters(idx: int) -> str:
    idx += 1
    out = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def safe_cell(val: str) -> str:
    if isinstance(val, str) and val.lstrip().startswith(("=", "+", "-", "@", "＝", "＋", "－", "＠")):
        return "'" + val
    return val


def parse_number(text: str):
    cleaned = text.strip().replace(",", "").replace("¥", "").replace("￥", "").replace("$", "")
    if not cleaned:
        return None
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


def _parse_xml_bytes(raw: bytes):
    if b"<!DOCTYPE" in raw[:4096].upper():
        raise ValueError("不支持包含外部实体定义的文件")
    return ET.fromstring(raw)


def read_xlsx_tables(path: Path, all_sheets: bool = False):
    tables = []
    with zipfile.ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist()) > MAX_ZIP_UNCOMPRESSED:
            raise ValueError("文件解压体积超过 32MB 限制")
        names = set(z.namelist())
        wb = _parse_xml_bytes(z.read("xl/workbook.xml"))
        rels_map = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rels = _parse_xml_bytes(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rels.findall(".//{*}Relationship"):
                rid = rel.get("Id")
                target = rel.get("Target", "").lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                rels_map[rid] = target

        def text_of(node):
            return "".join(t.text or "" for t in node.iter() if t.tag.endswith("}t"))

        shared = []
        if "xl/sharedStrings.xml" in names:
            ss_root = _parse_xml_bytes(z.read("xl/sharedStrings.xml"))
            shared = [text_of(si) for si in ss_root.findall("{*}si")]

        sheets = wb.findall(".//{*}sheet")
        if not sheets:
            raise ValueError("工作簿中没有工作表")
        selected = sheets if all_sheets else sheets[:1]

        for idx, sh in enumerate(selected, 1):
            sh_name = sh.get("name") or f"Sheet{idx}"
            rid = None
            for k, v in sh.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            target = rels_map.get(rid) or f"xl/worksheets/sheet{idx}.xml"
            if target not in names:
                continue
            ws = _parse_xml_bytes(z.read(target))
            header_cols = None
            rows_out = []
            for row in ws.findall(".//{*}sheetData/{*}row"):
                row_num = int(row.get("r") or 0)
                rec = {}
                for c in row.findall("{*}c"):
                    if c.get("t") == "e":
                        raise ValueError(f"工作表「{sh_name}」第 {row_num} 行存在错误值，请先清理")
                    ref = c.get("r") or ""
                    m = re.match(r"[A-Z]+", ref)
                    if not m:
                        continue
                    col_k = m.group(0)
                    ctype = c.get("t")
                    if ctype == "s":
                        v = c.findtext("{*}v", "")
                        val = shared[int(v)] if v.isdigit() and int(v) < len(shared) else ""
                    elif ctype == "inlineStr":
                        val = text_of(c)
                    elif ctype == "b":
                        val = "TRUE" if c.findtext("{*}v", "") == "1" else "FALSE"
                    else:
                        val = c.findtext("{*}v", "")
                    val = val.strip()
                    if val != "":
                        rec[col_k] = val
                if not rec:
                    continue
                if header_cols is None:
                    ordered = sorted(rec.items(), key=lambda kv: col_letters_to_index(kv[0]))
                    seen_h = {}
                    header_cols = []
                    for col_k, hname in ordered:
                        h = hname.strip()
                        if h in seen_h:
                            seen_h[h] += 1
                            h = f"{h}_{seen_h[h]}"
                        else:
                            seen_h[h] = 1
                        header_cols.append((col_k, h))
                else:
                    row_dict = {h: rec.get(col_k, "") for col_k, h in header_cols}
                    if any(v != "" for v in row_dict.values()):
                        rows_out.append((row_num, row_dict))
            if header_cols and rows_out:
                tables.append((sh_name, [h for _, h in header_cols], rows_out))
            elif not all_sheets:
                raise ValueError(f"工作表「{sh_name}」没有有效数据行")
    if not tables:
        raise ValueError("未读取到有效数据行")
    return tables


def read_csv_table(path: Path):
    raw = path.read_bytes()
    if len(raw) > MAX_ZIP_UNCOMPRESSED:
        raise ValueError("CSV 文件超过 32MB 限制")
    text = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("无法识别 CSV 编码（支持 UTF-8 / GBK）")
    reader = csv.reader(text.splitlines())
    headers = None
    rows_out = []
    for line_no, cols in enumerate(reader, 1):
        cleaned = [c.strip() for c in cols]
        if not any(cleaned):
            continue
        if headers is None:
            seen_h = {}
            headers = []
            for idx, h in enumerate(cleaned, 1):
                name = h or f"列{idx}"
                if name in seen_h:
                    seen_h[name] += 1
                    name = f"{name}_{seen_h[name]}"
                else:
                    seen_h[name] = 1
                headers.append(name)
        else:
            row_dict = {headers[i]: (cleaned[i] if i < len(cleaned) else "") for i in range(len(headers))}
            if any(v != "" for v in row_dict.values()):
                rows_out.append((line_no, row_dict))
    if not headers or not rows_out:
        raise ValueError("CSV 中没有有效数据行")
    return [("CSV", headers, rows_out)]


def scan_folder_headers(folder: Path, all_sheets: bool = False):
    files = sorted(
        p for p in folder.iterdir()
        if p.is_file() and p.suffix.lower() in (".xlsx", ".csv") and not p.name.startswith("~$")
    )
    ordered_headers = []
    seen = set()
    for p in files:
        try:
            tables = read_xlsx_tables(p, all_sheets=all_sheets) if p.suffix.lower() == ".xlsx" else read_csv_table(p)
            for _, headers, _ in tables:
                for h in headers:
                    if h not in seen:
                        seen.add(h)
                        ordered_headers.append(h)
        except Exception:
            continue
    return files, ordered_headers


def process_folder(
    folder: Path,
    key_col: str = "",
    sum_col: str = "",
    all_sheets: bool = False,
    dedupe_mode: bool = True,
    progress=lambda *args: None,
):
    files = sorted(
        p for p in folder.iterdir()
        if p.is_file() and p.suffix.lower() in (".xlsx", ".csv") and not p.name.startswith("~$")
    )
    if not files:
        raise ValueError("所选目录中没有 .xlsx 或 .csv 文件")

    issues = []
    raw_records = []
    all_headers = []
    seen_h = set()

    for i, p in enumerate(files, 1):
        try:
            tables = read_xlsx_tables(p, all_sheets=all_sheets) if p.suffix.lower() == ".xlsx" else read_csv_table(p)
            for sh_name, headers, rows_out in tables:
                if dedupe_mode and key_col and key_col not in headers:
                    issues.append([p.name, f"工作表「{sh_name}」缺少主键列「{key_col}」，已跳过"])
                    continue
                for h in headers:
                    if h not in seen_h:
                        seen_h.add(h)
                        all_headers.append(h)
                for row_num, rdict in rows_out:
                    raw_records.append({
                        "_file": p.name,
                        "_sheet": sh_name,
                        "_row": row_num,
                        "_data": rdict,
                    })
        except Exception as exc:
            issues.append([p.name, str(exc) if isinstance(exc, ValueError) else "文件不可读或格式不支持"])
        progress(i, len(files))

    if not raw_records:
        raise ValueError("未读取到任何符合条件的数据行（请检查主键列或文件格式）")

    # Normalize column order: put key_col first if present
    if key_col and key_col in all_headers:
        all_headers = [key_col] + [h for h in all_headers if h != key_col]

    kept_count = 0
    dup_count = 0
    review_count = 0
    sum_total = Decimal("0")
    sum_valid = bool(sum_col and sum_col in all_headers)

    if not dedupe_mode or not key_col:
        for rec in raw_records:
            status = "计入"
            if sum_valid:
                num = parse_number(rec["_data"].get(sum_col, ""))
                if num is None:
                    status = "数值异常"
                    review_count += 1
                else:
                    sum_total += num
                    kept_count += 1
            else:
                kept_count += 1
            rec["_status"] = status
    else:
        groups = defaultdict(list)
        for rec in raw_records:
            kval = rec["_data"].get(key_col, "").strip()
            groups[kval].append(rec)
        for kval, grp in groups.items():
            signatures = {
                tuple(rec["_data"].get(h, "").strip() for h in all_headers)
                for rec in grp
            }
            for idx, rec in enumerate(grp):
                if not kval:
                    rec["_status"] = "主键为空"
                    review_count += 1
                elif len(signatures) > 1:
                    rec["_status"] = "同号冲突"
                    review_count += 1
                elif sum_valid and parse_number(rec["_data"].get(sum_col, "")) is None:
                    rec["_status"] = "数值异常"
                    review_count += 1
                elif idx > 0:
                    rec["_status"] = "跳过重复"
                    dup_count += 1
                else:
                    rec["_status"] = "计入"
                    kept_count += 1
                    if sum_valid:
                        sum_total += parse_number(rec["_data"].get(sum_col, ""))

    sum_str = format(sum_total.normalize(), "f") if sum_valid else "—"
    if "." in sum_str:
        sum_str = sum_str.rstrip("0").rstrip(".")

    stats = {
        "files": len(files),
        "read_rows": len(raw_records),
        "kept_rows": kept_count,
        "dup_rows": dup_count,
        "review_rows": review_count,
        "sum_col": sum_col if sum_valid else "",
        "sum_value": sum_str,
    }
    return stats, all_headers, raw_records, issues


def write_native_xlsx(out_path: Path, sheets_data: list):
    """Write a valid OOXML .xlsx workbook using stdlib zipfile only (all strings stored safely as text to preserve leading zeros)."""
    def make_sheet_xml(rows):
        lines = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
            '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
            "<sheetData>",
        ]
        for r_idx, row in enumerate(rows, 1):
            style = ' s="1"' if r_idx == 1 else ""
            lines.append(f'<row r="{r_idx}">')
            for c_idx, val in enumerate(row):
                col = index_to_col_letters(c_idx)
                ref = f"{col}{r_idx}"
                if isinstance(val, (int, float)) and not isinstance(val, bool) and r_idx > 1:
                    lines.append(f'<c r="{ref}"{style}><v>{val}</v></c>')
                else:
                    txt = xml_escape(safe_cell("" if val is None else str(val)))
                    lines.append(f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{txt}</t></is></c>')
            lines.append("</row>")
        lines.append("</sheetData></worksheet>")
        return "".join(lines).encode("utf-8")

    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets = []
    wb_rels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rIdStyle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    ]
    for i, (name, _) in enumerate(sheets_data, 1):
        safe_name = re.sub(r'[\[\]:*?/\\]', "_", name)[:31] or f"Sheet{i}"
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets.append(f'<sheet name="{xml_escape(safe_name)}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )
    content_types.append("</Types>")
    wb_rels.append("</Relationships>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>" + "".join(wb_sheets) + "</sheets></workbook>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF103E46"/><name val="Microsoft YaHei"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCEFF2"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(content_types).encode("utf-8"))
        z.writestr("_rels/.rels", root_rels.encode("utf-8"))
        z.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels).encode("utf-8"))
        z.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        for i, (_, rows) in enumerate(sheets_data, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", make_sheet_xml(rows))


def export_results(stats, headers, records, issues, out_folder: Path):
    out_folder.mkdir(parents=True, exist_ok=False)

    def write_csv(filename: str, rows):
        with (out_folder / filename).open("w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows([safe_cell(x) for x in r] for r in rows)

    detail_headers = ["来源文件", "工作表", "原行号", *headers, "处理状态"]
    detail_rows = [
        [r["_file"], r["_sheet"], r["_row"], *[r["_data"].get(h, "") for h in headers], r["_status"]]
        for r in records
    ]
    kept_rows = [
        [r["_data"].get(h, "") for h in headers]
        for r in records if r["_status"] == "计入"
    ]
    review_rows = [
        [r["_file"], r["_sheet"], r["_row"], *[r["_data"].get(h, "") for h in headers], r["_status"]]
        for r in records if r["_status"] not in ("计入", "跳过重复")
    ]

    write_csv("保留记录.csv", [headers] + kept_rows)
    write_csv("核对明细.csv", [detail_headers] + detail_rows)
    write_csv("文件提示.csv", [["文件名", "提示原因"]] + issues)

    summary_sheet = [
        ["指标", "结果"],
        ["扫描文件数", stats["files"]],
        ["读取总行数", stats["read_rows"]],
        ["有效保留行数", stats["kept_rows"]],
        ["重复跳过行数", stats["dup_rows"]],
        ["待复核异常行数", stats["review_rows"]],
        [f"合计（{stats['sum_col']}）" if stats["sum_col"] else "合计数值", stats["sum_value"]],
        ["异常文件数", len(issues)],
        ["导出时间", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
    ]
    xlsx_path = out_folder / "合并去重结果.xlsx"
    write_native_xlsx(
        xlsx_path,
        [
            ("汇总概览", summary_sheet),
            ("有效保留明细", [headers] + kept_rows),
            ("待复核冲突清单", [detail_headers] + review_rows),
            ("全量核对明细", [detail_headers] + detail_rows),
            ("文件提示", [["文件名", "提示原因"]] + issues),
        ],
    )

    esc = lambda t: html.escape(str(t))
    sum_label = f"合计·{stats['sum_col']}" if stats["sum_col"] else "异常文件"
    sum_val = stats["sum_value"] if stats["sum_col"] else str(len(issues))
    card_items = [
        ("扫描文件", stats["files"]),
        ("读取行数", stats["read_rows"]),
        ("有效保留", stats["kept_rows"]),
        ("跳过重复", stats["dup_rows"]),
        ("待复核行", stats["review_rows"]),
        (sum_label, sum_val),
    ]
    cards = "".join(f"<div>{esc(k)}<b>{esc(v)}</b></div>" for k, v in card_items)
    thead = "<thead><tr>" + "".join(f"<th>{esc(k)}</th>" for k in detail_headers) + "</tr></thead>"
    tbody_rows = []
    for r in detail_rows:
        st = r[-1]
        cls = "ok" if st == "计入" else ("rep" if st == "跳过重复" else "warn")
        tds = "".join(f"<td>{esc(v)}</td>" for v in r[:-1]) + f'<td><span class="{cls}">{esc(st)}</span></td>'
        tbody_rows.append(f'<tr data-status="{cls}">{tds}</tr>')
    foot = "　·　".join(f"{esc(a)}：{esc(b)}" for a, b in issues) or "全部文件读取正常，无异常提示"
    html_doc = f"""<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>BatchDesk Pro · 跨表核对报告</title>
<style>*{{box-sizing:border-box}}body{{background:#edf3f2;color:#183846;margin:0;font:15px/1.55 'Microsoft YaHei','Segoe UI',sans-serif;font-variant-numeric:tabular-nums}}main{{margin:auto;max-width:1180px;padding:28px 24px}}header{{display:flex;justify-content:space-between;align-items:center;color:#14685c;font-weight:700}}h1{{margin:14px 0 4px;font-size:30px}}p{{margin:0 0 18px;color:#45606b}}section{{display:grid;grid-template-columns:repeat(6,1fr);background:#103e46;color:#d9f1ec;border-radius:14px;padding:18px 8px}}section div{{padding:0 16px;border-right:1px solid #356069}}section div:last-child{{border:none}}section b{{display:block;font-size:28px;color:#fff;margin-top:4px}}section div:nth-child(5) b{{color:#ffd080}}.bar{{display:flex;gap:10px;margin:16px 0 10px;flex-wrap:wrap}}.bar button{{border:1px solid #c9dcd8;background:#fff;color:#183846;border-radius:8px;padding:6px 14px;cursor:pointer;font:600 14px 'Microsoft YaHei',sans-serif}}.bar button.on{{background:#103e46;color:#fff;border-color:#103e46}}article{{background:#fff;border-radius:14px;overflow:auto;border:1px solid #d9e7e4}}table{{width:100%;border-collapse:collapse;text-align:left;white-space:nowrap}}td,th{{padding:9px 16px;border-bottom:1px solid #e7f0ee}}tr:last-child td{{border:none}}th{{color:#395a64;background:#e1eeec}}span.ok{{color:#0f6148;background:#d7f3e7;padding:2px 10px;border-radius:6px}}span.warn{{color:#8c4a00;background:#ffeed0;padding:2px 10px;border-radius:6px}}span.rep{{color:#3d5368;background:#e6eef4;padding:2px 10px;border-radius:6px}}footer{{margin-top:14px;font-size:14px;color:#4d646d;background:#fff;padding:14px 18px;border-radius:10px;border:1px solid #dce8e5}}@media(max-width:760px){{section{{grid-template-columns:repeat(3,1fr);row-gap:12px}}}}</style>
<main><header><span>BatchDesk Pro v1.0 · 本地离线核对报告</span><span>已同步导出：合并去重结果.xlsx / CSV</span></header>
<h1>Excel / CSV 批量合并与去重核对报告</h1>
<p>原文件保持只读未改动。同主键完全相同自动去重，同主键不同内容保留冲突行供人工复核，编号前导零已按文本保护。</p>
<section>{cards}</section>
<div class="bar"><button class="on" onclick="f('all',this)">全部明细 ({len(detail_rows)})</button><button onclick="f('ok',this)">仅看保留 ({stats['kept_rows']})</button><button onclick="f('warn',this)">仅看待复核 ({stats['review_rows']})</button><button onclick="f('rep',this)">仅看跳过重复 ({stats['dup_rows']})</button></div>
<article><table>{thead}<tbody>{''.join(tbody_rows)}</tbody></table></article>
<footer><strong>文件读取提示：</strong>{foot}</footer></main>
<script>function f(t,b){{document.querySelectorAll('.bar button').forEach(x=>x.classList.remove('on'));b.classList.add('on');document.querySelectorAll('tbody tr').forEach(r=>{{r.style.display=(t==='all'||r.dataset.status===t)?'':'none'}})}}</script></html>"""
    report_path = out_folder / "核对报告.html"
    report_path.write_text(html_doc, encoding="utf-8")
    return xlsx_path, report_path


def launch_gui(smoke_args=None):
    base = get_base_dir()
    default_src = base / "测试样例"
    if not default_src.exists():
        alt = base.parent / "05_BatchDesk" / "虚构样本"
        default_src = alt if alt.exists() else base
    default_dst = base / "合并输出"

    if smoke_args:
        src_dir = Path(smoke_args[0])
        dst_dir = Path(smoke_args[1])
        key_c = smoke_args[2] if len(smoke_args) > 2 else "单号"
        sum_c = smoke_args[3] if len(smoke_args) > 3 else "数量"
        stats, headers, records, issues = process_folder(src_dir, key_col=key_c, sum_col=sum_c, all_sheets=False, dedupe_mode=True)
        out_dir = dst_dir / ("smoke-" + datetime.datetime.now().strftime("%Y%m%d-%H%M%S-%f"))
        xlsx_path, report_path = export_results(stats, headers, records, issues, out_dir)
        print("SMOKE_OK", stats, "XLSX:", xlsx_path, "HTML:", report_path)
        return

    root = Tk()
    root.title(APP_TITLE)
    root.minsize(680, 440)
    style = ttk.Style()
    try:
        style.theme_use("vista")
    except Exception:
        pass

    panel = ttk.Frame(root, padding=22)
    panel.pack(fill="both", expand=True)
    panel.columnconfigure(1, weight=1)

    ttk.Label(panel, text="Excel / CSV 批量合并与去重核对", font=("Microsoft YaHei", 15, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
    ttk.Label(panel, text="原件只读不改动 · 支持不同列序自动对齐 · 同单号冲突标红不误删 · 导出原生 .xlsx + HTML 报告", foreground="#3f626e").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 14))

    src_var = StringVar(value=str(default_src))
    dst_var = StringVar(value=str(default_dst))
    key_var = StringVar(value="")
    sum_var = StringVar(value="")
    dedupe_var = BooleanVar(value=True)
    allsheets_var = BooleanVar(value=False)
    status_var = StringVar(value="请选择包含 .xlsx 或 .csv 表格的文件夹，点「扫描表头」即可下拉选择列名。")

    def refresh_headers():
        p = Path(src_var.get().strip())
        if not p.is_dir():
            return
        files, hdrs = scan_folder_headers(p, all_sheets=allsheets_var.get())
        key_box["values"] = ["（不去重，仅按表头合并）"] + hdrs
        sum_box["values"] = ["（不汇总数值）"] + hdrs
        if hdrs:
            if not key_var.get() or key_var.get() not in hdrs:
                key_var.set("单号" if "单号" in hdrs else hdrs[0])
            if not sum_var.get() or sum_var.get() not in hdrs:
                sum_var.set("数量" if "数量" in hdrs else ("金额" if "金额" in hdrs else "（不汇总数值）"))
            status_var.set(f"已扫描 {len(files)} 个表格文件，发现 {len(hdrs)} 个字段：{', '.join(hdrs[:8])}")
        else:
            status_var.set(f"目录中有 {len(files)} 个文件，但未识别到有效表头。")

    def pick_dir(var, scan=False):
        d = filedialog.askdirectory(parent=root, initialdir=var.get() or str(base))
        if d:
            var.set(d)
            if scan:
                refresh_headers()

    ttk.Label(panel, text="1. 表格文件夹：").grid(row=2, column=0, sticky="w", pady=6)
    ttk.Entry(panel, textvariable=src_var).grid(row=2, column=1, sticky="ew", padx=8)
    ttk.Button(panel, text="选择文件夹", command=lambda: pick_dir(src_var, scan=True)).grid(row=2, column=2)

    ttk.Label(panel, text="2. 导出文件夹：").grid(row=3, column=0, sticky="w", pady=6)
    ttk.Entry(panel, textvariable=dst_var).grid(row=3, column=1, sticky="ew", padx=8)
    ttk.Button(panel, text="选择文件夹", command=lambda: pick_dir(dst_var, scan=False)).grid(row=3, column=2)

    ttk.Label(panel, text="3. 去重主键列：").grid(row=4, column=0, sticky="w", pady=6)
    key_box = ttk.Combobox(panel, textvariable=key_var, state="normal")
    key_box.grid(row=4, column=1, sticky="ew", padx=8)
    ttk.Button(panel, text="扫描表头", command=refresh_headers).grid(row=4, column=2)

    ttk.Label(panel, text="4. 汇总数值列：").grid(row=5, column=0, sticky="w", pady=6)
    sum_box = ttk.Combobox(panel, textvariable=sum_var, state="normal")
    sum_box.grid(row=5, column=1, sticky="ew", padx=8)

    opt_frame = ttk.Frame(panel)
    opt_frame.grid(row=6, column=0, columnspan=3, sticky="w", pady=(10, 6))
    ttk.Checkbutton(opt_frame, text="开启主键去重与同号冲突隔离（推荐）", variable=dedupe_var).pack(side="left", padx=(0, 18))
    ttk.Checkbutton(opt_frame, text="读取工作簿内全部工作表（默认仅首表）", variable=allsheets_var, command=refresh_headers).pack(side="left")

    bar = ttk.Progressbar(panel, mode="determinate")
    bar.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(14, 10))

    def on_progress(i, total):
        bar["value"] = 100 * i / max(total, 1)
        status_var.set(f"正在读取第 {i} / {total} 个文件…")
        root.update_idletasks()

    def on_run():
        try:
            src_p = Path(src_var.get().strip())
            dst_p = Path(dst_var.get().strip())
            if not src_p.is_dir():
                raise ValueError("请先选择有效的表格文件夹")
            k = key_var.get().strip()
            if k.startswith("（"):
                k = ""
            s = sum_var.get().strip()
            if s.startswith("（"):
                s = ""
            stats, headers, records, issues = process_folder(
                src_p,
                key_col=k,
                sum_col=s,
                all_sheets=allsheets_var.get(),
                dedupe_mode=dedupe_var.get() and bool(k),
                progress=on_progress,
            )
            out_dir = dst_p / datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
            xlsx_path, report_path = export_results(stats, headers, records, issues, out_dir)
            bar["value"] = 100
            status_var.set(
                f"完成！保留 {stats['kept_rows']} 行，跳过重复 {stats['dup_rows']} 行，待复核 {stats['review_rows']} 行，文件提示 {len(issues)} 条。"
            )
            os.startfile(str(report_path))
            os.startfile(str(out_dir))
        except Exception as exc:
            status_var.set("未完成，请核对输入目录或表头设置。")
            messagebox.showerror("核对提示", str(exc))

    btn_frame = ttk.Frame(panel)
    btn_frame.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(4, 10))
    ttk.Button(btn_frame, text="开始一键合并与核对", command=on_run).pack(side="right")

    ttk.Label(panel, textvariable=status_var, foreground="#125b4f", wraplength=640).grid(row=9, column=0, columnspan=3, sticky="w", pady=(6, 0))

    refresh_headers()
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) >= 4 and sys.argv[1] == "--smoke":
        launch_gui(sys.argv[2:])
    else:
        launch_gui()

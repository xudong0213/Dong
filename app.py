# -*- coding: utf-8 -*-
"""文书生成工具 Flask 入口（安置款签收单 + 件袋封面）。"""
import io
import os
import re
import zipfile
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from urllib.parse import quote

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from docxtpl import DocxTemplate
from flask import Flask, Response, jsonify, render_template, request, send_file
from openpyxl import load_workbook
from werkzeug.utils import secure_filename

app = Flask(__name__)
BAG_TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "bag_cover_template.docx")


# ---------- 安置款：人民币大写 ----------
def _four_digit_to_rmb_upper(num4: int) -> str:
    if num4 == 0:
        return ""
    cn_nums = ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]
    units = ["仟", "佰", "拾", ""]
    digits = [(num4 // 1000) % 10, (num4 // 100) % 10, (num4 // 10) % 10, num4 % 10]
    res: list[str] = []
    found = False
    for i, d in enumerate(digits):
        if d != 0:
            res.append(cn_nums[d] + units[i])
            found = True
        else:
            if found and any(x != 0 for x in digits[i + 1 :]):
                if not res or res[-1] != "零":
                    res.append("零")
    if res and res[-1] == "零":
        res.pop()
    return "".join(res)


def integer_part_to_rmb_upper(integer_part: int) -> str:
    if integer_part == 0:
        return "零"
    higher_units = ["", "万", "亿", "兆", "京"]
    segments: list[int] = []
    n = integer_part
    while n > 0:
        segments.append(n % 10000)
        n //= 10000
    res: list[str] = []
    zero_between = False
    for seg_idx in range(len(segments) - 1, -1, -1):
        seg = segments[seg_idx]
        if seg == 0:
            zero_between = True
            continue
        if zero_between and res:
            res.append("零")
        zero_between = False
        res.append(_four_digit_to_rmb_upper(seg))
        if seg_idx < len(higher_units) and higher_units[seg_idx]:
            res.append(higher_units[seg_idx])
    if res and res[-1] == "零":
        res.pop()
    return "".join(res)


def _rmb_upper_from_small(amount_small: str) -> str:
    s = (amount_small or "").strip().replace(",", "")
    if not s:
        return "________"
    try:
        amt = Decimal(s)
        amt = amt.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except Exception:
        return "________"
    if amt < 0:
        return "________"
    cn_nums = ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]
    integer_part = int(amt)
    fraction = amt - Decimal(integer_part)
    cents = int((fraction * 100).to_integral_value(rounding=ROUND_HALF_UP))
    jiao = cents // 10
    fen = cents % 10
    int_cn = integer_part_to_rmb_upper(integer_part)
    if not int_cn:
        int_cn = "零"
    if jiao == 0 and fen == 0:
        return f"{int_cn}元整"
    if jiao == 0:
        return f"{int_cn}元零{cn_nums[fen]}分"
    if fen == 0:
        return f"{int_cn}元{cn_nums[jiao]}角整"
    return f"{int_cn}元{cn_nums[jiao]}角{cn_nums[fen]}分"


def _normalize_signing_entry(entry: dict) -> dict:
    amount_small = (entry.get("amount_small") or "").strip()
    return {
        "base_name": (entry.get("base_name") or "").strip(),
        "address": (entry.get("address") or "").strip(),
        "person": (entry.get("person") or "").strip(),
        "protocol_number": (entry.get("protocol_number") or "").strip(),
        "amount_small": amount_small,
        "amount_big": _rmb_upper_from_small(amount_small),
    }


def _entry_docx_filename(entry: dict, idx: int) -> str:
    base_name = entry.get("base_name") or "安置款签收单"
    safe = secure_filename(base_name) or "安置款签收单"
    return f"{safe}_签收单_{idx:02d}.docx"


def _create_signing_docx(entry: dict) -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(2.0)

    DEFAULT_FONT_NAME = "仿宋"
    BODY_PT = 15
    TITLE_PT = 22
    UNDERLINE_FILL = "\u3000"

    def set_run_font(run, bold: bool = False, underline: bool = False):
        run.font.size = Pt(BODY_PT)
        run.bold = bold
        run.font.name = DEFAULT_FONT_NAME
        run.underline = underline

    def add_underlined(paragraph, text: str, bold: bool = False):
        run = paragraph.add_run(text)
        set_run_font(run, bold=bold, underline=True)
        return run

    def add_text(paragraph, text: str, bold: bool = False):
        run = paragraph.add_run(text)
        set_run_font(run, bold=bold, underline=False)
        return run

    def add_field(paragraph, value: str, default_text: str):
        is_input = bool(value)
        display = value if is_input else default_text
        run = paragraph.add_run(display)
        set_run_font(run, underline=is_input)
        return run

    def add_fixed_underlined(paragraph, value: str, target_chars: int):
        value = (value or "").strip()
        if not value:
            display = UNDERLINE_FILL * target_chars
        else:
            pad = max(target_chars - len(value), 0)
            left, right = pad // 2, pad - (pad // 2)
            display = (UNDERLINE_FILL * left) + value + (UNDERLINE_FILL * right)
        return add_underlined(paragraph, display)

    def pf(p):
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("安置款签收单")
    r.font.size = Pt(TITLE_PT)
    r.font.name = DEFAULT_FONT_NAME
    r.bold = False
    r.underline = False
    pf(p)

    base_name = entry.get("base_name") or ""
    address = entry.get("address") or ""
    person = entry.get("person") or ""
    protocol_number = entry.get("protocol_number") or ""
    amount_small = entry.get("amount_small") or ""
    amount_big = entry.get("amount_big") or "________"

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0.53)
    pf(p)
    add_text(p, "今收到")
    add_fixed_underlined(p, base_name, 8)
    add_text(p, "征收基地，")
    add_fixed_underlined(p, address, 14)
    add_text(p, "。")

    p = doc.add_paragraph()
    pf(p)
    add_text(p, "（产权人或承租人）")
    add_field(p, person, "________")
    add_text(p, "（户）房屋征收补偿款人民币（小写）：")
    add_field(p, amount_small, "________")
    add_text(p, "（大写）：")
    add_underlined(p, amount_big)
    add_text(p, "，并收取房屋征收补偿安置协议原件壹份。")

    p = doc.add_paragraph()
    pf(p)
    add_text(p, "协议编号：")
    add_field(p, protocol_number, "________")
    add_text(p, "。")

    p = doc.add_paragraph()
    pf(p)
    add_text(p, "并收到了房屋征收补偿安置协议原件壹份，对上述签收事宜无异议。")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf(p)
    add_text(p, "签收确认人：")
    add_text(p, "________________")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf(p)
    add_text(p, "年")
    add_text(p, "____")
    add_text(p, "月")
    add_text(p, "____")
    add_text(p, "日")
    add_text(p, "____")

    return doc


def _normalize_header_text(s: str) -> str:
    return re.sub(r"\s+", "", str(s or "")).lower()


def _guess_signing_excel_columns(headers: list) -> dict:
    col_aliases = {
        "base_name": ["基地名", "基地名称", "base_name"],
        "address": ["地址", "address", "addr"],
        "person": ["产权人或承租人", "产权人", "承租人", "被征收人", "person"],
        "protocol_number": ["协议编号", "协议号", "protocol_number"],
        "amount_small": ["补偿金额小写", "金额小写", "小写金额", "补偿金额", "amount_small", "金额"],
    }
    normalized_headers = [_normalize_header_text(h) for h in headers]
    mapping: dict = {}
    for idx, nh in enumerate(normalized_headers):
        if not nh:
            continue
        for key, aliases in col_aliases.items():
            if key in mapping:
                continue
            for a in aliases:
                na = _normalize_header_text(a)
                if na and (na == nh or na in nh or nh in na):
                    mapping[key] = idx
                    break
    return mapping


def _parse_signing_entries_from_excel(file_bytes: bytes) -> list[dict]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    max_col = min(ws.max_column, 20)
    max_row = min(ws.max_row, 5000)
    if max_row < 2:
        return []

    best_header_row, best_hits, best_mapping = 1, -1, {}
    fallback = {"base_name": 0, "address": 1, "person": 2, "protocol_number": 3, "amount_small": 4}
    for r in range(1, min(6, max_row + 1)):
        headers = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        mapping = _guess_signing_excel_columns(headers)
        hits = len(mapping)
        if hits > best_hits:
            best_hits, best_header_row, best_mapping = hits, r, mapping

    HAS_HEADER = best_hits >= 3
    header_row_index = best_header_row if HAS_HEADER else 0
    mapping = dict(best_mapping or {})
    for k, fidx in fallback.items():
        mapping.setdefault(k, fidx)

    entries: list[dict] = []
    for r in range(header_row_index + 1, max_row + 1):

        def gv(key: str):
            c = mapping[key] + 1
            v = ws.cell(r, c).value
            if v is None:
                return ""
            return str(v).strip()

        e = {
            "base_name": gv("base_name"),
            "address": gv("address"),
            "person": gv("person"),
            "protocol_number": gv("protocol_number"),
            "amount_small": gv("amount_small"),
        }
        if e["base_name"] or e["address"] or e["person"] or e["protocol_number"] or e["amount_small"]:
            entries.append(e)
    return entries


def _df_pick_col(df: pd.DataFrame, candidates: tuple) -> str | None:
    for c in candidates:
        if c in df.columns:
            return c
    return None


def _today_songshun_str() -> str:
    t = date.today()
    return f"{t.year}年{t.month}月{t.day}日"


def _excel_value_to_songshun_str(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, datetime):
        d = v.date()
        return f"{d.year}年{d.month}月{d.day}日"
    if isinstance(v, date) and not isinstance(v, datetime):
        return f"{v.year}年{v.month}月{v.day}日"
    if isinstance(v, pd.Timestamp):
        d = v.date()
        return f"{d.year}年{d.month}月{d.day}日"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 20000 < float(v) < 80000:
            try:
                base = datetime(1899, 12, 30)
                d = (base + timedelta(days=float(v))).date()
                return f"{d.year}年{d.month}月{d.day}日"
            except Exception:
                pass
    return str(v).strip()


def _render_bag_cover_docx_bytes(context: dict) -> bytes:
    if not os.path.isfile(BAG_TEMPLATE_PATH):
        raise FileNotFoundError("件袋封面模板缺失：assets/bag_cover_template.docx")
    doc = DocxTemplate(BAG_TEMPLATE_PATH)
    safe_ctx = {k: ("" if v is None else str(v)) for k, v in context.items()}
    doc.render(safe_ctx)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _bag_docx_context(entry: dict) -> dict:
    return {
        "xiangmumingchen": entry.get("xiangmumingchen") or "",
        "dijidazu": entry.get("dijidazu") or entry.get("jidi_biaoduan") or "",
        "jiandai_hao": entry.get("jiandai_hao") or "",
        "name": entry.get("name") or "",
        "address": entry.get("address") or "",
        "jingbanren": entry.get("jingbanren") or "",
        "dazu": entry.get("dazu") or "",
        "neiqin": entry.get("neiqin") or "",
        "qianyueriqi": entry.get("qianyueriqi") or "",
        "songshenriqi": entry.get("songshenriqi") or entry.get("songshun_date") or "",
    }


def _bag_output_filename(entry: dict, idx: int) -> str:
    name = secure_filename(str(entry.get("name") or "unknown")) or "unknown"
    jh = secure_filename(str(entry.get("jiandai_hao") or str(idx))) or str(idx)
    return f"{name}_{jh}_cover_{idx:03d}.docx"


def _parse_bag_rows_from_excel(file_bytes: bytes) -> list[dict]:
    df = pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl")
    df.columns = [str(c).strip().replace("／", "/") for c in df.columns]

    name_col = _df_pick_col(
        df,
        ("产权人/租赁人", "产权人", "租赁人", "被征收人", "姓名"),
    )
    required = ["件袋号", "地址", "经办人", "大组"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Excel 缺少必要列 {missing}。")
    if not name_col:
        raise ValueError("Excel 缺少产权人列（产权人/租赁人、产权人、租赁人等）。")

    songshun_col = _df_pick_col(df, ("送审日期", "送审时间", "songshenriqi"))
    has_songshun_col = songshun_col is not None
    jidi_col = _df_pick_col(
        df,
        ("基地标段", "标段", "基地/标段", "基地大组", "dijidazu"),
    )
    has_jidi_col = jidi_col is not None
    xiangmu_col = _df_pick_col(df, ("项目名称", "项目", "项目名", "xiangmumingchen"))
    neiqin_col = _df_pick_col(df, ("内勤", "neiqin"))
    qianyue_col = _df_pick_col(df, ("签约日期", "签约日", "qianyueriqi"))

    df = df.copy()
    df["大组"] = df["大组"].ffill()
    today_str = _today_songshun_str()
    rows: list[dict] = []

    for _, row in df.iterrows():

        def cell(col: str) -> str:
            v = row[col]
            if pd.isna(v):
                return ""
            return str(v).strip()

        def cell_opt(col_name: str | None) -> str:
            return cell(col_name) if col_name else ""

        jingbanren = cell("经办人").replace("\n", " ").replace("\r", " ")
        if has_songshun_col:
            sd = _excel_value_to_songshun_str(row[songshun_col])
            sd = sd or today_str
        else:
            sd = today_str
        jidi = cell(jidi_col) if has_jidi_col else ""
        qy = ""
        if qianyue_col:
            qy = _excel_value_to_songshun_str(row[qianyue_col])
            if not qy and not pd.isna(row[qianyue_col]) and str(row[qianyue_col]).strip():
                qy = str(row[qianyue_col]).strip()

        r = {
            "jiandai_hao": cell("件袋号"),
            "name": cell(name_col),
            "address": cell("地址"),
            "jingbanren": jingbanren,
            "dazu": cell("大组"),
            "jidi_biaoduan": jidi,
            "songshun_date": sd,
            "xiangmumingchen": cell_opt(xiangmu_col),
            "neiqin": cell_opt(neiqin_col),
            "qianyueriqi": qy,
        }
        if (
            r["jiandai_hao"]
            or r["name"]
            or r["address"]
            or r["jingbanren"]
            or r["dazu"]
            or r["jidi_biaoduan"]
            or r["xiangmumingchen"]
            or r["neiqin"]
            or r["qianyueriqi"]
        ):
            rows.append(r)
    return rows


# ---------- 路由 ----------
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/signing")
def signing():
    return render_template("signing.html", title="安置款签收单生成")


@app.post("/signing/preview")
def signing_preview():
    data = request.get_json(silent=True) or {}
    raw = data.get("entries") or []
    entries = [_normalize_signing_entry(e) for e in raw][:10]
    if not entries:
        return jsonify({"ok": False, "error": "请至少填写 1 条内容"}), 400
    html = render_template("signing_preview.html", entries=entries)
    return Response(html, mimetype="text/html; charset=utf-8")


@app.post("/signing/generate")
def signing_generate():
    data = request.get_json(silent=True) or {}
    raw = data.get("entries") or []
    entries = [_normalize_signing_entry(e) for e in raw][:10]
    if not entries:
        return jsonify({"ok": False, "error": "请至少填写 1 条内容"}), 400
    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, entry in enumerate(entries, start=1):
            doc = _create_signing_docx(entry)
            b = io.BytesIO()
            doc.save(b)
            zf.writestr(_entry_docx_filename(entry, idx), b.getvalue())
    mem_zip.seek(0)
    zip_cn = "安置款签收单_A4.zip"
    zip_ascii = "signing_A4.zip"
    return Response(
        mem_zip.getvalue(),
        mimetype="application/zip",
        headers={
            "Content-Disposition": (
                f'attachment; filename="{zip_ascii}"; '
                f"filename*=UTF-8''{quote(zip_cn)}"
            )
        },
    )


@app.post("/signing/generate_from_excel")
def signing_generate_from_excel():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "请上传文件字段：file"}), 400
    f = request.files["file"]
    if not f or not f.filename:
        return jsonify({"ok": False, "error": "未选择 Excel"}), 400
    file_bytes = f.read()
    if not file_bytes:
        return jsonify({"ok": False, "error": "文件为空"}), 400
    try:
        raw_entries = _parse_signing_entries_from_excel(file_bytes)
    except Exception as ex:
        return jsonify({"ok": False, "error": str(ex)}), 400
    if not raw_entries:
        return jsonify({"ok": False, "error": "未解析到数据行"}), 400
    if len(raw_entries) > 200:
        return jsonify({"ok": False, "error": f"最多 200 行，当前 {len(raw_entries)} 行"}), 400
    entries = [_normalize_signing_entry(e) for e in raw_entries]
    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, entry in enumerate(entries, start=1):
            doc = _create_signing_docx(entry)
            b = io.BytesIO()
            doc.save(b)
            zf.writestr(_entry_docx_filename(entry, idx), b.getvalue())
    mem_zip.seek(0)
    zip_cn = "安置款签收单_from_excel_A4.zip"
    zip_ascii = "signing_from_excel.zip"
    return Response(
        mem_zip.getvalue(),
        mimetype="application/zip",
        headers={
            "Content-Disposition": (
                f'attachment; filename="{zip_ascii}"; '
                f"filename*=UTF-8''{quote(zip_cn)}"
            )
        },
    )


@app.route("/bag")
def bag():
    return render_template(
        "bag.html",
        title="件袋封面生成",
        template_ok=os.path.isfile(BAG_TEMPLATE_PATH),
    )


@app.get("/bag/download_template")
def bag_download_template():
    if not os.path.isfile(BAG_TEMPLATE_PATH):
        return jsonify({"ok": False, "error": "模板不存在"}), 404
    return send_file(
        BAG_TEMPLATE_PATH,
        as_attachment=True,
        download_name="送审封面模板.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.post("/bag/generate_from_excel")
def bag_generate_from_excel():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "请上传文件字段：file"}), 400
    f = request.files["file"]
    if not f or not f.filename:
        return jsonify({"ok": False, "error": "未选择 Excel"}), 400
    file_bytes = f.read()
    if not file_bytes:
        return jsonify({"ok": False, "error": "文件为空"}), 400
    try:
        rows = _parse_bag_rows_from_excel(file_bytes)
    except Exception as ex:
        return jsonify({"ok": False, "error": str(ex)}), 400
    if not rows:
        return jsonify({"ok": False, "error": "未解析到数据行"}), 400
    if len(rows) > 500:
        return jsonify({"ok": False, "error": f"最多 500 行，当前 {len(rows)} 行"}), 400
    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, entry in enumerate(rows, start=1):
            b = _render_bag_cover_docx_bytes(_bag_docx_context(entry))
            zf.writestr(_bag_output_filename(entry, idx), b)
    mem_zip.seek(0)
    zip_cn = "送审封面_from_excel.zip"
    zip_ascii = "songshan_from_excel.zip"
    return Response(
        mem_zip.getvalue(),
        mimetype="application/zip",
        headers={
            "Content-Disposition": (
                f'attachment; filename="{zip_ascii}"; '
                f"filename*=UTF-8''{quote(zip_cn)}"
            )
        },
    )


@app.route("/fee")
def fee():
    return render_template(
        "placeholder.html",
        title="费用发放单生成",
        subtitle="功能开发中",
        description="后续在此实现费用发放单生成。",
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
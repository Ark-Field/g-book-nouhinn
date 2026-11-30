import io
import math
import os
import re
import urllib.request
from datetime import date

import openpyxl
from openpyxl.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
import requests
import streamlit as st

# ==========================================
# 1. ページ基本設定・定数
# ==========================================
st.set_page_config(page_title="納品書・受領書 発行システム", layout="wide")

APP_ID = 48
TARGET_KUBUN_FIELD = "field-76_8"
TARGET_KUBUN_VALUE = "納品"

COMPANY_INFO = {
    "name": "株式会社 ジーブック",
    "zip": "〒000-0000",
    "address": "埼玉県入間郡三芳町北永井144-1",
    "tel": "TEL 049-259-9701",
}

if "pocket" in st.secrets:
    POCKET_API_KEY = st.secrets["pocket"].get("api_key", "")
    POCKET_BASE_URL = st.secrets["pocket"].get("base_url", "https://app070.at-pocket.com/arkf05_bb")
else:
    POCKET_API_KEY = st.secrets.get("ATPOCKET_API_TOKEN", "")
    POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"


# ==========================================
# 2. 日本語フォント登録（同梱フォント優先＋自動取得フォールバック）
# ==========================================
def setup_japanese_font():
    reg_path = "NotoSansJP-Regular.ttf"
    bold_path = "NotoSansJP-Bold.ttf"

    if not os.path.exists(reg_path):
        try:
            urllib.request.urlretrieve(
                "https://github.com/google/fonts/raw/main/ofl/notosansjp/NotoSansJP%5Bwght%5D.ttf",
                reg_path,
            )
        except Exception:
            pass

    if os.path.exists(reg_path):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", reg_path))
            b_target = bold_path if os.path.exists(bold_path) else reg_path
            pdfmetrics.registerFont(TTFont("JPFont-Bold", b_target))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    win_font = os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "Fonts", "msgothic.ttc")
    if os.path.exists(win_font):
        try:
            pdfmetrics.registerFont(TTFont("JPFont", win_font, subfontIndex=0))
            pdfmetrics.registerFont(TTFont("JPFont-Bold", win_font, subfontIndex=0))
            registerFontFamily("JPFont", normal="JPFont", bold="JPFont-Bold")
            return "JPFont", "JPFont-Bold"
        except Exception:
            pass

    return "Helvetica", "Helvetica-Bold"


FONT_NAME, BOLD_FONT_NAME = setup_japanese_font()


# ==========================================
# 3. パスワード認証（PW: gbook）
# ==========================================
def check_password():
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 納品書・受領書 発行システム")
    pw = st.text_input("パスワードを入力してください", type="password")
    if st.button("ログイン"):
        correct_pw = st.secrets.get("APP_PASSWORD", "gbook")
        if pw == correct_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("パスワードが正しくありません。")
    return False


# ==========================================
# 4. ＠ポケット API 連携（前後5件抽出・1000件の壁回避）
# ==========================================
def clean_val(val) -> str:
    if val is None:
        return ""
    if isinstance(val, dict):
        return clean_val(val.get("value") or val.get("name") or "")
    if isinstance(val, list):
        return ", ".join(clean_val(v) for v in val if clean_val(v))
    s = str(val).strip()
    if s.lower() in ["none", "nan", "nat", "null"]:
        return ""
    return s


def parse_number(val_str):
    s = clean_val(val_str).replace(",", "").replace("¥", "").replace("￥", "").strip()
    if not s:
        return None
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def extract_record_id(item: dict, rec_body: dict) -> str:
    """APIレスポンスの各種IDキー候補からレコードIDを取り出す"""
    for src in (rec_body, item):
        if not isinstance(src, dict):
            continue
        for key in ("Id", "id", "recordId", "record_id", "$id"):
            val = clean_val(src.get(key))
            if val:
                return val
    return ""


def extract_order_numeric(order_str: str) -> int:
    """受注番号文字列から比較用の数値を抽出"""
    digits = "".join(ch for ch in clean_val(order_str) if ch.isdigit())
    return int(digits) if digits else 0


def sort_key_order_no(rec: dict):
    """受注番号 field-2 の数値が大きい順（降順）で並べるためのキー"""
    raw = clean_val(rec.get("field-2", ""))
    num = extract_order_numeric(raw)
    rec_id_str = clean_val(rec.get("_recordId", ""))
    rec_id = int(rec_id_str) if rec_id_str.isdigit() else 0
    return (num, raw, rec_id)


def _fetch_by_query(url: str, headers: dict, where_clause: str, max_fetch: int = 400) -> list[dict]:
    """指定クエリでページング取得する内部ヘルパー"""
    results = []
    limit = 100
    offset = 0

    while offset < max_fetch:
        q_parts = []
        if where_clause:
            q_parts.append(where_clause)
        q_parts.append(f"order by field-2 desc limit {limit} offset {offset}")
        resp = requests.get(url, headers=headers, params={"query": " ".join(q_parts)}, timeout=20)

        # order by field-2 が非対応の場合は order by なしでフォールバック
        if resp.status_code != 200:
            fb_parts = []
            if where_clause:
                fb_parts.append(where_clause)
            fb_parts.append(f"limit {limit} offset {offset}")
            resp = requests.get(url, headers=headers, params={"query": " ".join(fb_parts)}, timeout=20)

        if resp.status_code != 200:
            raise RuntimeError(f"APIエラー ({resp.status_code}): {resp.text}")

        data = resp.json()
        raw_items = data.get("records", data.get("Data", data.get("Records", [])))
        if not raw_items:
            break

        for item in raw_items:
            if not isinstance(item, dict):
                continue
            rec_body = item.get("record", {})
            if not isinstance(rec_body, dict):
                rec_body = {}
            rec_id = extract_record_id(item, rec_body)
            merged = {**item, **rec_body}
            merged["_recordId"] = rec_id
            merged["_detail_url"] = (
                f"{POCKET_BASE_URL}/apps/{APP_ID}/records/{rec_id}/detail" if rec_id else ""
            )
            results.append(merged)

        if len(raw_items) < limit:
            break
        offset += limit

    return results


@st.cache_data(ttl=60, show_spinner=False)
def search_surrounding_records(target_order: str, window: int = 5):
    """
    指定した受注番号を中心に、前後 window 件（合計最大 window*2 + 1 件）を取得して
    受注番号降順で返す。1000件の壁回避のためプレフィックスや部分一致で候補を絞り込む。
    """
    q_clean = target_order.strip()
    if not q_clean:
        return [], 0

    if not POCKET_API_KEY:
        raise RuntimeError("Secrets に [pocket] api_key が設定されていません。")

    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {
        "X-At-Pocket-API-Key": POCKET_API_KEY,
        "Accept": "application/json",
    }

    candidates = []
    # 1) 数字連番の場合、上位桁プレフィックス（末尾2桁を除いた共通部）で広めに取得して前後を確実に拾う
    m = re.match(r"^(.*?)(\d+)$", q_clean)
    if m and len(m.group(2)) >= 3:
        prefix_part = m.group(1) + m.group(2)[:-2]
        safe_pref = prefix_part.replace('"', '\\"')
        candidates.extend(_fetch_by_query(url, headers, f'field-2 like "{safe_pref}"', max_fetch=500))

    # 2) 上記で十分集まらなかった場合、さらに1桁短いプレフィックスまたは入力文字列そのもので補完
    if len(candidates) < (window * 2 + 1):
        if m and len(m.group(2)) >= 4:
            shorter_pref = (m.group(1) + m.group(2)[:-3]).replace('"', '\\"')
            candidates.extend(_fetch_by_query(url, headers, f'field-2 like "{shorter_pref}"', max_fetch=500))
        else:
            safe_q = q_clean.replace('"', '\\"')
            candidates.extend(_fetch_by_query(url, headers, f'field-2 like "{safe_q}"', max_fetch=300))

    # 重複除外
    seen = set()
    unique_recs = []
    for r in candidates:
        key = r.get("_recordId") or clean_val(r.get("field-2", ""))
        if not key or key in seen:
            continue
        seen.add(key)
        unique_recs.append(r)

    # 受注番号が高い順（降順）にソート
    unique_recs.sort(key=sort_key_order_no, reverse=True)

    if not unique_recs:
        return [], 0

    # 指定された受注番号に最も近い位置（中心インデックス）を特定
    target_num = extract_order_numeric(q_clean)
    center_idx = None

    # 完全一致を最優先
    for idx, r in enumerate(unique_recs):
        if clean_val(r.get("field-2", "")) == q_clean:
            center_idx = idx
            break

    # 数値一致を次に優先
    if center_idx is None and target_num > 0:
        for idx, r in enumerate(unique_recs):
            if extract_order_numeric(r.get("field-2", "")) == target_num:
                center_idx = idx
                break

    # 部分一致または数値が最も近いレコードを中心にする
    if center_idx is None:
        for idx, r in enumerate(unique_recs):
            if q_clean in clean_val(r.get("field-2", "")):
                center_idx = idx
                break
    if center_idx is None and target_num > 0:
        center_idx = min(
            range(len(unique_recs)),
            key=lambda i: abs(extract_order_numeric(unique_recs[i].get("field-2", "")) - target_num),
        )
    if center_idx is None:
        center_idx = 0

    start_idx = max(0, center_idx - window)
    end_idx = min(len(unique_recs), center_idx + window + 1)
    sliced = unique_recs[start_idx:end_idx]
    default_selected = center_idx - start_idx
    return sliced, default_selected


def extract_delivery_subtable_rows(record: dict):
    """
    サブテーブル field-76 から、区分（field-76_8）が「納品」の明細のみを抽出する。
    """
    raw_sub = record.get("field-76", [])
    if isinstance(raw_sub, dict):
        raw_sub = raw_sub.get("value", raw_sub.get("records", []))
    if not isinstance(raw_sub, list):
        return []

    items = []
    for row_item in raw_sub:
        if not isinstance(row_item, dict):
            continue
        r_body = row_item.get("record", row_item)
        if not isinstance(r_body, dict):
            continue

        kubun = clean_val(r_body.get(TARGET_KUBUN_FIELD, ""))
        if kubun != TARGET_KUBUN_VALUE:
            continue

        amt_raw = clean_val(r_body.get("field-76_6", ""))
        amt_num = parse_number(amt_raw)

        items.append(
            {
                "kubun": kubun,
                "date": clean_val(r_body.get("field-76_1", "")),
                "item_name": clean_val(r_body.get("field-76_2", "")),
                "bundles": clean_val(r_body.get("field-76_13", "")),
                "pieces": clean_val(r_body.get("field-76_14", "")),
                "copies": clean_val(r_body.get("field-76_4", "")),
                "unit_price": clean_val(r_body.get("field-76_5", "")),
                "amount_raw": amt_raw,
                "amount_num": amt_num if amt_num is not None else 0,
                "dest_name": clean_val(r_body.get("field-76_10", "")),
                "addr1": clean_val(r_body.get("field-76_15", "")),
                "addr2": clean_val(r_body.get("field-76_16", "")),
                "note": clean_val(r_body.get("field-76_3", "")),
            }
        )
    return items


# ==========================================
# 5. PDF 生成（ReportLab：A4縦 上半分=納品書 / 下半分=受領書）
# ==========================================
def fmt_num_display(val_str):
    num = parse_number(val_str)
    if num is None:
        return clean_val(val_str)
    if isinstance(num, int):
        return f"{num:,}"
    return f"{num:,.2f}".rstrip("0").rstrip(".")


def draw_slip_half(c, y_top, is_receipt, header_info, page_items, is_last_page, total_amount, page_idx, total_pages):
    page_w, _ = A4
    margin_x = 28
    usable_w = page_w - margin_x * 2

    doc_title = "受 領 書" if is_receipt else "納 品 書"

    c.setFont(BOLD_FONT_NAME, 14)
    c.drawCentredString(page_w / 2, y_top - 22, doc_title)

    c.setFont(FONT_NAME, 8)
    c.drawRightString(page_w - margin_x, y_top - 16, f"Page {page_idx} / {total_pages}")
    c.setFont(FONT_NAME, 9)
    c.drawRightString(page_w - margin_x, y_top - 30, f"発行日：{header_info['issue_date']}")

    c.setFont(BOLD_FONT_NAME, 11)
    customer_text = f"{header_info['customer']} 御中" if header_info["customer"] else " 御中"
    c.drawString(margin_x, y_top - 42, customer_text)
    c.setLineWidth(0.7)
    c.line(margin_x, y_top - 45, margin_x + 250, y_top - 45)

    c.setFont(FONT_NAME, 8.5)
    c.drawString(margin_x, y_top - 59, f"受注番号：{header_info['order_no']}")
    c.drawString(margin_x, y_top - 72, f"書名① ：{header_info['book1']}")
    c.drawString(margin_x, y_top - 85, f"書名② ：{header_info['book2']}")

    right_x = page_w - margin_x - 215
    c.setFont(BOLD_FONT_NAME, 9.5)
    c.drawString(right_x, y_top - 48, COMPANY_INFO["name"])
    c.setFont(FONT_NAME, 7.5)
    c.drawString(right_x, y_top - 60, f"{COMPANY_INFO['zip']} {COMPANY_INFO['address']}")
    c.drawString(right_x, y_top - 71, COMPANY_INFO["tel"])

    if is_receipt:
        stamp_w, stamp_h = 48, 34
        stamp_x = page_w - margin_x - stamp_w
        stamp_y = y_top - 92
        c.setLineWidth(0.5)
        c.rect(stamp_x, stamp_y, stamp_w, stamp_h)
        c.setFont(FONT_NAME, 6.5)
        c.drawCentredString(stamp_x + stamp_w / 2, stamp_y + stamp_h - 9, "受領印")

    table_top = y_top - 96
    hdr_h = 14
    row1_h = 18
    row2_h = 16
    slot_h = row1_h + row2_h

    col_w = [48, 231, 42, 42, 50, 56, usable_w - (48 + 231 + 42 + 42 + 50 + 56)]
    col_x = [margin_x]
    for w in col_w:
        col_x.append(col_x[-1] + w)

    c.setFillColor(colors.HexColor("#EAECEF"))
    c.rect(margin_x, table_top - hdr_h * 2, usable_w, hdr_h * 2, fill=1, stroke=0)
    c.setFillColor(colors.black)

    c.setLineWidth(0.7)
    c.rect(margin_x, table_top - hdr_h * 2, usable_w, hdr_h * 2)
    c.setLineWidth(0.3)
    c.line(margin_x, table_top - hdr_h, margin_x + usable_w, table_top - hdr_h)

    headers_r1 = ["日付", "品名", "結束数", "本数", "部数", "単価(税抜)", "金額(税抜)"]
    c.setFont(BOLD_FONT_NAME, 7.5)
    for i, h_text in enumerate(headers_r1):
        if i > 0:
            c.line(col_x[i], table_top, col_x[i], table_top - hdr_h)
        c.drawCentredString(col_x[i] + col_w[i] / 2, table_top - hdr_h + 4, h_text)

    r2_x = [margin_x, margin_x + 140, margin_x + 395, margin_x + usable_w]
    headers_r2 = ["納品先名", "住所1・住所2", "摘要"]
    for i, h_text in enumerate(headers_r2):
        if i > 0:
            c.line(r2_x[i], table_top - hdr_h, r2_x[i], table_top - hdr_h * 2)
        c.drawCentredString((r2_x[i] + r2_x[i + 1]) / 2, table_top - hdr_h * 2 + 4, h_text)

    curr_y = table_top - hdr_h * 2
    for slot_idx in range(5):
        y_r1_top = curr_y
        y_r1_bot = curr_y - row1_h
        y_r2_bot = curr_y - slot_h

        c.setLineWidth(0.6)
        c.rect(margin_x, y_r2_bot, usable_w, slot_h)

        c.setLineWidth(0.25)
        c.setDash(2, 2)
        c.line(margin_x, y_r1_bot, margin_x + usable_w, y_r1_bot)
        c.setDash()

        for i in range(1, len(col_w)):
            c.line(col_x[i], y_r1_top, col_x[i], y_r1_bot)

        for i in range(1, 3):
            c.line(r2_x[i], y_r1_bot, r2_x[i], y_r2_bot)

        if slot_idx < len(page_items):
            item = page_items[slot_idx]
            c.setFont(FONT_NAME, 7.5)
            c.drawCentredString(col_x[0] + col_w[0] / 2, y_r1_bot + 5, item["date"][:10])
            c.drawString(col_x[1] + 3, y_r1_bot + 5, item["item_name"][:34])
            c.drawRightString(col_x[2] + col_w[2] - 3, y_r1_bot + 5, fmt_num_display(item["bundles"]))
            c.drawRightString(col_x[3] + col_w[3] - 3, y_r1_bot + 5, fmt_num_display(item["pieces"]))
            c.drawRightString(col_x[4] + col_w[4] - 3, y_r1_bot + 5, fmt_num_display(item["copies"]))
            c.drawRightString(col_x[5] + col_w[5] - 3, y_r1_bot + 5, fmt_num_display(item["unit_price"]))
            c.drawRightString(col_x[6] + col_w[6] - 3, y_r1_bot + 5, fmt_num_display(item["amount_raw"]))

            c.setFont(FONT_NAME, 7.0)
            c.drawString(r2_x[0] + 3, y_r2_bot + 4.5, item["dest_name"][:22])
            full_addr = f"{item['addr1']} {item['addr2']}".strip()
            c.drawString(r2_x[1] + 3, y_r2_bot + 4.5, full_addr[:42])
            c.drawString(r2_x[2] + 3, y_r2_bot + 4.5, item["note"][:24])

        curr_y = y_r2_bot

    footer_h = 34
    footer_bot = curr_y - footer_h
    remarks_w = usable_w - 165

    c.setLineWidth(0.6)
    c.rect(margin_x, footer_bot, remarks_w, footer_h)
    c.rect(margin_x + remarks_w, footer_bot, 165, footer_h)

    c.setFont(BOLD_FONT_NAME, 7.5)
    c.drawString(margin_x + 4, curr_y - 10, "【備考】")
    c.setFont(FONT_NAME, 7.5)
    rem_lines = header_info["remarks"].splitlines() or [""]
    for idx, line in enumerate(rem_lines[:2]):
        c.drawString(margin_x + 8, curr_y - 20 - idx * 10, line[:52])

    c.setFont(BOLD_FONT_NAME, 8)
    c.drawString(margin_x + remarks_w + 6, curr_y - 11, "合計金額（税抜）")
    c.setFont(BOLD_FONT_NAME, 10.5)
    total_str = f"¥ {total_amount:,}" if is_last_page else "（次ページへ続く）"
    c.drawRightString(margin_x + usable_w - 6, footer_bot + 8, total_str)


def generate_pdf_bytes(header_info, items):
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    page_w, page_h = A4

    chunks = [items[i : i + 5] for i in range(0, len(items), 5)] or [[]]
    total_pages = len(chunks)
    total_amount = int(sum(it["amount_num"] for it in items))

    for idx, chunk in enumerate(chunks, start=1):
        is_last = idx == total_pages
        draw_slip_half(c, page_h - 10, False, header_info, chunk, is_last, total_amount, idx, total_pages)

        mid_y = page_h / 2
        c.setLineWidth(0.5)
        c.setDash(4, 3)
        c.line(18, mid_y, page_w - 18, mid_y)
        c.setDash()
        c.setFont(FONT_NAME, 7)
        c.drawCentredString(page_w / 2, mid_y - 3, "✂ キ リ ト リ 線")

        draw_slip_half(c, mid_y - 8, True, header_info, chunk, is_last, total_amount, idx, total_pages)
        c.showPage()

    c.save()
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 6. Excel 生成（OpenPyXL：A4縦 1ページ収まり・MergedCell安全処理）
# ==========================================
def build_excel_slip_block(ws, start_row, is_receipt, header_info, page_items, is_last_page, total_amount, page_idx, total_pages):
    font_title = Font(name="Meiryo UI", size=13, bold=True)
    font_bold = Font(name="Meiryo UI", size=9, bold=True)
    font_reg = Font(name="Meiryo UI", size=8.5)
    font_small = Font(name="Meiryo UI", size=7.5)
    font_total = Font(name="Meiryo UI", size=10, bold=True)

    fill_hdr = PatternFill(start_color="EAECEF", end_color="EAECEF", fill_type="solid")

    thin = Side(border_style="thin", color="333333")
    med = Side(border_style="medium", color="000000")
    dotted = Side(border_style="dotted", color="666666")

    def set_cell_safe(row_idx, col_idx, val=None, font=None, fill=None, border=None, alignment=None, num_format=None):
        cell = ws.cell(row=row_idx, column=col_idx)
        if val is not None and not isinstance(cell, MergedCell):
            cell.value = val
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if alignment is not None:
            cell.alignment = alignment
        if num_format is not None and not isinstance(cell, MergedCell):
            cell.number_format = num_format
        return cell

    r = start_row
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    set_cell_safe(
        r, 1,
        val="受 領 書" if is_receipt else "納 品 書",
        font=font_title,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    set_cell_safe(
        r, 8,
        val=f"Page {page_idx}/{total_pages}",
        font=font_small,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    ws.row_dimensions[r].height = 20

    r += 1
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    set_cell_safe(
        r, 6,
        val=f"発行日：{header_info['issue_date']}",
        font=font_reg,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    ws.row_dimensions[r].height = 15

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    customer_text = f"{header_info['customer']} 御中" if header_info["customer"] else " 御中"
    set_cell_safe(
        r, 1,
        val=customer_text,
        font=Font(name="Meiryo UI", size=10.5, bold=True),
    )
    for col in range(1, 5):
        set_cell_safe(r, col, border=Border(bottom=thin))

    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    set_cell_safe(r, 6, val=COMPANY_INFO["name"], font=font_bold)
    ws.row_dimensions[r].height = 18

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    set_cell_safe(r, 1, val=f"受注番号：{header_info['order_no']}", font=font_reg)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    set_cell_safe(r, 6, val=f"{COMPANY_INFO['zip']} {COMPANY_INFO['address']}", font=font_small)
    ws.row_dimensions[r].height = 14

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    set_cell_safe(r, 1, val=f"書名① ：{header_info['book1']}", font=font_reg)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    set_cell_safe(r, 6, val=COMPANY_INFO["tel"], font=font_small)
    ws.row_dimensions[r].height = 14

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    set_cell_safe(r, 1, val=f"書名② ：{header_info['book2']}", font=font_reg)
    if is_receipt:
        set_cell_safe(
            r, 8,
            val="受領印",
            font=font_small,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=Border(top=thin, bottom=thin, left=thin, right=thin),
        )
    ws.row_dimensions[r].height = 18

    r += 1
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    hdr1_map = {1: "日付", 2: "品名", 4: "結束数", 5: "本数", 6: "部数", 7: "単価(税抜)", 8: "金額(税抜)"}
    for col in range(1, 9):
        val_h1 = hdr1_map.get(col) if col in hdr1_map else None
        set_cell_safe(
            r, col,
            val=val_h1,
            font=font_small,
            fill=fill_hdr,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=Border(
                top=med,
                bottom=thin,
                left=med if col == 1 else thin,
                right=med if col == 8 else thin,
            ),
        )
    ws.row_dimensions[r].height = 15

    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
    hdr2_map = {1: "納品先名", 3: "住所1・住所2", 7: "摘要"}
    for col in range(1, 9):
        val_h2 = hdr2_map.get(col) if col in hdr2_map else None
        set_cell_safe(
            r, col,
            val=val_h2,
            font=font_small,
            fill=fill_hdr,
            alignment=Alignment(horizontal="center", vertical="center"),
            border=Border(
                top=thin,
                bottom=med,
                left=med if col == 1 else thin,
                right=med if col == 8 else thin,
            ),
        )
    ws.row_dimensions[r].height = 15

    for slot_idx in range(5):
        r1 = r + 1 + slot_idx * 2
        r2 = r1 + 1
        ws.row_dimensions[r1].height = 17
        ws.row_dimensions[r2].height = 15

        ws.merge_cells(start_row=r1, start_column=2, end_row=r1, end_column=3)
        ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=2)
        ws.merge_cells(start_row=r2, start_column=3, end_row=r2, end_column=6)
        ws.merge_cells(start_row=r2, start_column=7, end_row=r2, end_column=8)

        for col in range(1, 9):
            set_cell_safe(
                r1, col,
                font=font_reg,
                border=Border(
                    top=thin,
                    bottom=dotted,
                    left=med if col == 1 else thin,
                    right=med if col == 8 else thin,
                ),
            )
            set_cell_safe(
                r2, col,
                font=font_small,
                border=Border(
                    top=dotted,
                    bottom=thin,
                    left=med if col == 1 else thin,
                    right=med if col == 8 else thin,
                ),
            )

        if slot_idx < len(page_items):
            item = page_items[slot_idx]
            set_cell_safe(r1, 1, val=item["date"], alignment=Alignment(horizontal="center", vertical="center"))
            set_cell_safe(r1, 2, val=item["item_name"], alignment=Alignment(horizontal="left", vertical="center"))

            for col_i, key in [(4, "bundles"), (5, "pieces"), (6, "copies"), (7, "unit_price"), (8, "amount_raw")]:
                num_v = parse_number(item[key])
                set_cell_safe(
                    r1, col_i,
                    val=num_v if num_v is not None else item[key],
                    num_format="#,##0" if isinstance(num_v, (int, float)) else None,
                    alignment=Alignment(horizontal="right", vertical="center"),
                )

            set_cell_safe(r2, 1, val=item["dest_name"], alignment=Alignment(horizontal="left", vertical="center"))
            set_cell_safe(r2, 3, val=f"{item['addr1']} {item['addr2']}".strip(), alignment=Alignment(horizontal="left", vertical="center"))
            set_cell_safe(r2, 7, val=item["note"], alignment=Alignment(horizontal="left", vertical="center"))

    rf = r + 11
    ws.row_dimensions[rf].height = 28
    ws.merge_cells(start_row=rf, start_column=1, end_row=rf, end_column=5)
    ws.merge_cells(start_row=rf, start_column=6, end_row=rf, end_column=7)

    set_cell_safe(
        rf, 1,
        val=f"【備考】{header_info['remarks']}",
        font=font_small,
        alignment=Alignment(horizontal="left", vertical="top", wrap_text=True),
    )
    set_cell_safe(
        rf, 6,
        val="合計金額（税抜）",
        font=font_bold,
        alignment=Alignment(horizontal="center", vertical="center"),
    )

    if is_last_page:
        set_cell_safe(
            rf, 8,
            val=total_amount,
            font=font_total,
            num_format="¥#,##0",
            alignment=Alignment(horizontal="right", vertical="center"),
        )
    else:
        set_cell_safe(
            rf, 8,
            val="次頁へ続く",
            font=font_total,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

    for col in range(1, 9):
        set_cell_safe(
            rf, col,
            border=Border(
                top=med,
                bottom=med,
                left=med if col in (1, 6) else thin,
                right=med if col in (5, 8) else thin,
            ),
        )

    return rf


def generate_excel_bytes(header_info, items):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "納品書_受領書"
    ws.views.sheetView[0].showGridLines = True

    col_widths = {
        "A": 12,
        "B": 22,
        "C": 18,
        "D": 9,
        "E": 9,
        "F": 10,
        "G": 11,
        "H": 14,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    chunks = [items[i : i + 5] for i in range(0, len(items), 5)] or [[]]
    total_pages = len(chunks)
    total_amount = int(sum(it["amount_num"] for it in items))

    curr_row = 1
    for idx, chunk in enumerate(chunks, start=1):
        is_last = idx == total_pages
        end_top = build_excel_slip_block(
            ws, curr_row, False, header_info, chunk, is_last, total_amount, idx, total_pages
        )

        cut_row = end_top + 1
        ws.row_dimensions[cut_row].height = 14
        ws.merge_cells(start_row=cut_row, start_column=1, end_row=cut_row, end_column=8)
        c_cut = ws.cell(cut_row, 1)
        c_cut.value = "- - - - - - - - - - - - - - - - ✂ キ リ ト リ 線 - - - - - - - - - - - - - - - -"
        c_cut.font = Font(name="Meiryo UI", size=7, color="666666")
        c_cut.alignment = Alignment(horizontal="center", vertical="center")

        end_bot = build_excel_slip_block(
            ws, cut_row + 1, True, header_info, chunk, is_last, total_amount, idx, total_pages
        )

        if not is_last:
            ws.row_breaks.append(Break(id=end_bot))
            curr_row = end_bot + 1
        else:
            curr_row = end_bot

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = total_pages
    ws.print_area = f"A1:H{curr_row}"
    ws.page_margins = PageMargins(left=0.35, right=0.35, top=0.35, bottom=0.35, header=0.1, footer=0.1)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ==========================================
# 7. メイン UI
# ==========================================
def main():
    if not check_password():
        return

    st.title("📄 納品書・受領書 発行システム（APPID: 48）")

    # URLクエリ ?ord=xxxx があれば初期値として反映
    url_ord = st.query_params.get("ord", "")

    with st.sidebar:
        st.header("🔍 受注検索（＠ポケット）")
        order_query = st.text_input(
            "受注番号を入力（前後5件を表示）",
            value=url_ord,
            placeholder="例: 2026001",
        )
        if st.button("🔄 再検索（キャッシュ更新）", type="primary", use_container_width=True):
            st.cache_data.clear()

        st.divider()
        st.header("🗓️ 帳票設定")
        issue_date_val = st.date_input("発行日付", value=date.today())
        issue_date_str = issue_date_val.strftime("%Y年%m月%d日")
        remarks_input = st.text_area("備考（フッター印字）", height=90, placeholder="自由入力（最大2行目安）")

    # 受注番号が未入力の間はブランク表示
    if not order_query.strip():
        st.info("👈 左側の「受注番号を入力」欄に受注番号を入力すると、指定番号とその前後5件が表示されます。")
        return

    try:
        with st.spinner("＠ポケットから前後レコードを取得中..."):
            records, default_idx = search_surrounding_records(order_query, window=5)
    except Exception as e:
        st.error(f"データ取得に失敗しました：{e}")
        return

    if not records:
        st.warning(f"受注番号「{order_query}」およびその周辺のデータが見つかりませんでした。")
        return

    options = []
    for rec in records:
        o_no = clean_val(rec.get("field-2", ""))
        cust = clean_val(rec.get("field-11", ""))
        b1 = clean_val(rec.get("field-16", ""))
        marker = "★ " if o_no == order_query.strip() else ""
        options.append(f"{marker}受注番号: {o_no} ｜ {cust} ｜ {b1}")

    selected_idx = st.selectbox(
        f"出力する受注データを選択（前後5件・計 {len(records)} 件表示）",
        range(len(options)),
        index=default_idx,
        format_func=lambda i: options[i],
    )
    selected_rec = records[selected_idx]

    header_info = {
        "issue_date": issue_date_str,
        "order_no": clean_val(selected_rec.get("field-2", "")),
        "customer": clean_val(selected_rec.get("field-11", "")),
        "book1": clean_val(selected_rec.get("field-16", "")),
        "book2": clean_val(selected_rec.get("field-17", "")),
        "remarks": remarks_input,
    }
    detail_url = selected_rec.get("_detail_url", "")
    items = extract_delivery_subtable_rows(selected_rec)

    # プレビュー上部タイトル＆＠ポケット詳細リンクボタン
    head_col1, head_col2 = st.columns([4, 1.5])
    with head_col1:
        st.subheader("📋 出力内容プレビュー（区分「納品」のみ）")
    with head_col2:
        if detail_url:
            st.link_button("🔗 ＠ポケットで詳細を開く", detail_url, use_container_width=True)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("受注番号", header_info["order_no"] or "-")
    c2.metric("得意先", header_info["customer"] or "-")
    c3.metric("納品明細件数", f"{len(items)} 件（{max(1, math.ceil(len(items)/5))} ページ）")
    total_ex_tax = int(sum(it["amount_num"] for it in items))
    c4.metric("合計金額（税抜）", f"¥ {total_ex_tax:,}")

    st.caption(f"**書名①**：{header_info['book1']} ／ **書名②**：{header_info['book2']}")

    if items:
        st.dataframe(
            [
                {
                    "区分": it["kubun"],
                    "日付": it["date"],
                    "品名": it["item_name"],
                    "結束数": it["bundles"],
                    "本数": it["pieces"],
                    "部数": it["copies"],
                    "単価": it["unit_price"],
                    "金額": it["amount_raw"],
                    "納品先名": it["dest_name"],
                    "住所": f"{it['addr1']} {it['addr2']}".strip(),
                    "摘要": it["note"],
                }
                for it in items
            ],
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("区分「納品」に該当する明細がありません（空欄枠で出力されます）。")

    st.divider()
    col_pdf, col_xlsx = st.columns(2)
    safe_filename = f"納品書_受領書_{header_info['order_no'] or 'output'}"

    with col_pdf:
        pdf_data = generate_pdf_bytes(header_info, items)
        st.download_button(
            label="📕 PDF をダウンロード（A4縦・上下2面）",
            data=pdf_data,
            file_name=f"{safe_filename}.pdf",
            mime="application/pdf",
            use_container_width=True,
            type="primary",
        )

    with col_xlsx:
        xlsx_data = generate_excel_bytes(header_info, items)
        st.download_button(
            label="📗 Excel をダウンロード（A4縦・印刷整形済）",
            data=xlsx_data,
            file_name=f"{safe_filename}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
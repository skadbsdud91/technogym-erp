from __future__ import annotations

import calendar
import io
import json
import sqlite3
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

DB_PATH = Path(__file__).parent / "technogym_parts.db"
TX_TYPES = ["입고", "출고", "기초재고", "실사조정"]

PART_COLS = [
    "item_key",
    "part_code",
    "part_name_ko",
    "part_name_en",
    "model_name",
    "location",
    "zone",
    "unit",
    "unit_price",
    "safety_stock",
    "note",
    "created_at",
]
TX_COLS = [
    "id",
    "tx_date",
    "tx_type",
    "item_key",
    "part_code",
    "qty",
    "worker",
    "memo",
    "created_at",
]


def make_item_key(part_code: str, location: str, zone: str) -> str:
    return f"{part_code.strip()}||{location.strip()}||{zone.strip()}"


def get_api_config() -> tuple[str, str]:
    try:
        url = str(st.secrets.get("gsheet_api_url", "")).strip()
        token = str(st.secrets.get("gsheet_token", "")).strip()
        return url, token
    except Exception:
        return "", ""


def use_gsheet_api() -> bool:
    url, _ = get_api_config()
    return bool(url)


@st.cache_data(ttl=15, show_spinner=False)
def _fetch_remote_all() -> dict:
    url, token = get_api_config()
    params = {"token": token} if token else {}
    resp = requests.get(url, params=params, timeout=20)
    resp.raise_for_status()
    data = resp.json()
    if not data.get("ok"):
        raise RuntimeError(data.get("error", "Google Sheets API 오류"))
    return data


def _post_remote(action: str, payload: dict) -> dict:
    url, token = get_api_config()
    resp = requests.post(
        url,
        json={"token": token, "action": action, "data": payload},
        timeout=20,
    )
    resp.raise_for_status()
    data = resp.json()
    st.cache_data.clear()
    return data


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=30.0, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    return conn


def init_db() -> None:
    if use_gsheet_api():
        return

    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS parts (
                item_key TEXT PRIMARY KEY,
                part_code TEXT NOT NULL,
                part_name_ko TEXT DEFAULT '',
                part_name_en TEXT DEFAULT '',
                model_name TEXT DEFAULT '',
                location TEXT DEFAULT '',
                zone TEXT DEFAULT '',
                unit TEXT DEFAULT 'EA',
                unit_price INTEGER DEFAULT 0,
                safety_stock INTEGER DEFAULT 0,
                note TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tx_date TEXT NOT NULL,
                tx_type TEXT NOT NULL CHECK(tx_type IN ('기초재고', '입고', '출고', '실사조정')),
                item_key TEXT NOT NULL,
                part_code TEXT NOT NULL,
                qty INTEGER NOT NULL,
                worker TEXT DEFAULT '',
                memo TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (item_key) REFERENCES parts(item_key)
                    ON UPDATE CASCADE
                    ON DELETE RESTRICT
            );

            CREATE INDEX IF NOT EXISTS idx_tx_date ON transactions(tx_date);
            CREATE INDEX IF NOT EXISTS idx_tx_item ON transactions(item_key);
            """
        )


def fetch_parts() -> pd.DataFrame:
    if use_gsheet_api():
        records = _fetch_remote_all().get("parts", [])
        if not records:
            return pd.DataFrame(columns=PART_COLS)
        df = pd.DataFrame(records)
        for col in PART_COLS:
            if col not in df.columns:
                df[col] = ""
        df = df[PART_COLS].copy()
        df["item_key"] = df["item_key"].astype(str).str.strip()
        df["part_code"] = df["part_code"].astype(str).str.strip()
        df["part_name_ko"] = df["part_name_ko"].astype(str).str.strip()
        df["part_name_en"] = df["part_name_en"].astype(str).str.strip()
        df["model_name"] = df["model_name"].astype(str)
        df["location"] = df["location"].astype(str)
        df["zone"] = df["zone"].astype(str)
        df["unit"] = df["unit"].astype(str).replace("", "EA")
        df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce").fillna(0).astype(int)
        df["safety_stock"] = pd.to_numeric(df["safety_stock"], errors="coerce").fillna(0).astype(int)
        df["note"] = df["note"].astype(str)
        return df[df["part_code"] != ""].sort_values(["part_code", "location", "zone"]).reset_index(drop=True)

    with get_conn() as conn:
        return pd.read_sql_query(
            """
            SELECT item_key, part_code, part_name_ko, part_name_en, model_name, location, zone, unit, unit_price, safety_stock, note, created_at
            FROM parts
            ORDER BY part_code ASC, location ASC, zone ASC
            """,
            conn,
        )


def upsert_part(
    part_code: str,
    part_name_ko: str,
    part_name_en: str,
    model_name: str,
    location: str,
    zone: str,
    unit: str,
    unit_price: int,
    safety_stock: int,
    note: str,
) -> str:
    code = part_code.strip()
    loc = location.strip()
    zn = zone.strip()
    item_key = make_item_key(code, loc, zn)

    if use_gsheet_api():
        res = _post_remote(
            "upsert_part",
            {
                "item_key": item_key,
                "part_code": code,
                "part_name_ko": part_name_ko.strip(),
                "part_name_en": part_name_en.strip(),
                "model_name": model_name.strip(),
                "location": loc,
                "zone": zn,
                "unit": unit.strip() or "EA",
                "unit_price": int(unit_price),
                "safety_stock": int(safety_stock),
                "note": note.strip(),
            },
        )
        if not res.get("ok"):
            raise RuntimeError(res.get("error", "부품 저장 실패"))
        return item_key

    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO parts (item_key, part_code, part_name_ko, part_name_en, model_name, location, zone, unit, unit_price, safety_stock, note)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(item_key) DO UPDATE SET
                part_name_ko = excluded.part_name_ko,
                part_name_en = excluded.part_name_en,
                model_name = excluded.model_name,
                unit = excluded.unit,
                unit_price = excluded.unit_price,
                safety_stock = excluded.safety_stock,
                note = excluded.note
            """,
            (
                item_key,
                code,
                part_name_ko.strip(),
                part_name_en.strip(),
                model_name.strip(),
                loc,
                zn,
                unit.strip() or "EA",
                int(unit_price),
                int(safety_stock),
                note.strip(),
            ),
        )
    return item_key


def delete_part(item_key: str) -> tuple[bool, str]:
    if use_gsheet_api():
        res = _post_remote("delete_part", {"item_key": item_key})
        if res.get("ok"):
            return True, "부품이 삭제되었습니다."
        return False, res.get("error", "삭제 실패")

    with get_conn() as conn:
        cnt = conn.execute(
            "SELECT COUNT(*) FROM transactions WHERE item_key = ?", (item_key,)
        ).fetchone()[0]
        if cnt > 0:
            return False, f"입출고 이력이 {cnt}건 있어 삭제할 수 없습니다."
        conn.execute("DELETE FROM parts WHERE item_key = ?", (item_key,))
        return True, "부품이 삭제되었습니다."


def add_transaction(
    tx_date: str,
    tx_type: str,
    item_key: str,
    part_code: str,
    qty: int,
    worker: str,
    memo: str,
) -> None:
    if use_gsheet_api():
        res = _post_remote(
            "add_tx",
            {
                "tx_date": tx_date,
                "tx_type": tx_type,
                "item_key": item_key,
                "part_code": part_code.strip(),
                "qty": int(qty),
                "worker": worker.strip(),
                "memo": memo.strip(),
            },
        )
        if not res.get("ok"):
            raise RuntimeError(res.get("error", "입출고 저장 실패"))
        return

    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO transactions (tx_date, tx_type, item_key, part_code, qty, worker, memo)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (tx_date, tx_type, item_key, part_code.strip(), int(qty), worker.strip(), memo.strip()),
        )


def delete_transaction(tx_id: int) -> None:
    if use_gsheet_api():
        res = _post_remote("delete_tx", {"id": int(tx_id)})
        if not res.get("ok"):
            raise RuntimeError(res.get("error", "삭제 실패"))
        return

    with get_conn() as conn:
        conn.execute("DELETE FROM transactions WHERE id = ?", (int(tx_id),))


def fetch_transactions(
    year_month: Optional[str] = None,
    item_key: Optional[str] = None,
    tx_type: Optional[str] = None,
) -> pd.DataFrame:
    if use_gsheet_api():
        records = _fetch_remote_all().get("transactions", [])
        if not records:
            return pd.DataFrame(
                columns=[
                    "id",
                    "tx_date",
                    "tx_type",
                    "item_key",
                    "part_code",
                    "part_name_ko",
                    "part_name_en",
                    "location",
                    "zone",
                    "qty",
                    "worker",
                    "memo",
                    "created_at",
                ]
            )
        tx_df = pd.DataFrame(records)
        for col in TX_COLS:
            if col not in tx_df.columns:
                tx_df[col] = ""
        tx_df["id"] = pd.to_numeric(tx_df["id"], errors="coerce").fillna(0).astype(int)
        tx_df["qty"] = pd.to_numeric(tx_df["qty"], errors="coerce").fillna(0).astype(int)
        tx_df["tx_date"] = tx_df["tx_date"].astype(str)
        tx_df["tx_type"] = tx_df["tx_type"].astype(str)
        tx_df["item_key"] = tx_df["item_key"].astype(str).str.strip()
        tx_df["part_code"] = tx_df["part_code"].astype(str).str.strip()
        tx_df["worker"] = tx_df["worker"].astype(str)
        tx_df["memo"] = tx_df["memo"].astype(str)

        parts_df = fetch_parts()
        p_map = (
            parts_df[["item_key", "part_name_ko", "part_name_en", "location", "zone"]]
            if not parts_df.empty
            else pd.DataFrame(columns=["item_key", "part_name_ko", "part_name_en", "location", "zone"])
        )
        merged = tx_df.merge(p_map, on="item_key", how="left")
        for c in ["part_name_ko", "part_name_en", "location", "zone"]:
            merged[c] = merged[c].fillna("")
        if year_month:
            start_date, end_date = month_bounds(year_month)
            merged = merged[(merged["tx_date"] >= start_date) & (merged["tx_date"] <= end_date)]
        if item_key:
            merged = merged[merged["item_key"] == item_key]
        if tx_type:
            merged = merged[merged["tx_type"] == tx_type]
        merged = merged.sort_values(["tx_date", "id"], ascending=[False, False]).reset_index(drop=True)
        return merged[
            [
                "id",
                "tx_date",
                "tx_type",
                "item_key",
                "part_code",
                "part_name_ko",
                "part_name_en",
                "location",
                "zone",
                "qty",
                "worker",
                "memo",
                "created_at",
            ]
        ]

    query = """
        SELECT
            t.id,
            t.tx_date,
            t.tx_type,
            t.item_key,
            t.part_code,
            p.part_name_ko,
            p.part_name_en,
            p.location,
            p.zone,
            t.qty,
            t.worker,
            t.memo,
            t.created_at
        FROM transactions t
        JOIN parts p ON t.item_key = p.item_key
        WHERE 1=1
    """
    params: list[str] = []
    if year_month:
        start_date, end_date = month_bounds(year_month)
        query += " AND t.tx_date >= ? AND t.tx_date <= ?"
        params.extend([start_date, end_date])
    if item_key:
        query += " AND t.item_key = ?"
        params.append(item_key)
    if tx_type:
        query += " AND t.tx_type = ?"
        params.append(tx_type)
    query += " ORDER BY t.tx_date DESC, t.id DESC"

    with get_conn() as conn:
        return pd.read_sql_query(query, conn, params=params)


def month_bounds(year_month: str) -> tuple[str, str]:
    year, month = map(int, year_month.split("-"))
    last_day = calendar.monthrange(year, month)[1]
    return f"{year:04d}-{month:02d}-01", f"{year:04d}-{month:02d}-{last_day:02d}"


def get_monthly_ledger(year_month: str) -> pd.DataFrame:
    start_date, end_date = month_bounds(year_month)
    parts_df = fetch_parts()
    if parts_df.empty:
        return pd.DataFrame(
            columns=[
                "item_key",
                "부품코드",
                "품목명(한글)",
                "품목명(영문)",
                "적용모델",
                "위치",
                "구역",
                "단위",
                "단가",
                "안전재고",
                "기초재고",
                "입고",
                "출고",
                "실사조정",
                "기말재고",
                "재고금액",
                "재고상태",
            ]
        )

    tx_df = fetch_transactions()
    rows = []
    for _, p in parts_df.iterrows():
        ikey = p["item_key"]
        code = p["part_code"]
        ptx = tx_df[tx_df["item_key"] == ikey] if not tx_df.empty else pd.DataFrame()
        if ptx.empty:
            begin_q = in_q = out_q = adj_q = 0
        else:
            prior = ptx[ptx["tx_date"] < start_date]
            prior_delta = 0
            if not prior.empty:
                for _, t in prior.iterrows():
                    q = int(t["qty"])
                    if t["tx_type"] in ("기초재고", "입고", "실사조정"):
                        prior_delta += q
                    elif t["tx_type"] == "출고":
                        prior_delta -= q

            curr = ptx[(ptx["tx_date"] >= start_date) & (ptx["tx_date"] <= end_date)]
            month_init = int(curr[curr["tx_type"] == "기초재고"]["qty"].sum()) if not curr.empty else 0
            begin_q = prior_delta + month_init
            in_q = int(curr[curr["tx_type"] == "입고"]["qty"].sum()) if not curr.empty else 0
            out_q = int(curr[curr["tx_type"] == "출고"]["qty"].sum()) if not curr.empty else 0
            adj_q = int(curr[curr["tx_type"] == "실사조정"]["qty"].sum()) if not curr.empty else 0

        end_q = begin_q + in_q - out_q + adj_q
        price = int(p["unit_price"])
        safety = int(p["safety_stock"])
        rows.append(
            {
                "item_key": ikey,
                "부품코드": code,
                "품목명(한글)": p["part_name_ko"],
                "품목명(영문)": p["part_name_en"],
                "적용모델": p["model_name"],
                "위치": p["location"],
                "구역": p["zone"],
                "단위": p["unit"],
                "단가": price,
                "안전재고": safety,
                "기초재고": begin_q,
                "입고": in_q,
                "출고": out_q,
                "실사조정": adj_q,
                "기말재고": end_q,
                "재고금액": end_q * price,
                "재고상태": "부족" if end_q < safety else "정상",
            }
        )
    return pd.DataFrame(rows)


def aggregate_ledger_by_part_code(df_ledger: pd.DataFrame) -> pd.DataFrame:
    if df_ledger.empty:
        return df_ledger
    grouped = (
        df_ledger.groupby("부품코드", as_index=False)
        .agg(
            {
                "품목명(한글)": "first",
                "품목명(영문)": "first",
                "적용모델": lambda s: ", ".join(sorted({str(x) for x in s if str(x).strip()})),
                "위치": lambda s: ", ".join(sorted({str(x) for x in s if str(x).strip()})),
                "구역": lambda s: ", ".join(sorted({str(x) for x in s if str(x).strip()})),
                "단위": "first",
                "단가": "max",
                "안전재고": "sum",
                "기초재고": "sum",
                "입고": "sum",
                "출고": "sum",
                "실사조정": "sum",
                "기말재고": "sum",
                "재고금액": "sum",
            }
        )
    )
    grouped["재고상태"] = grouped.apply(
        lambda r: "부족" if r["기말재고"] < r["안전재고"] else "정상", axis=1
    )
    return grouped


def export_monthly_excel(
    year_month: str, df_ledger: pd.DataFrame, df_tx: pd.DataFrame, df_parts: pd.DataFrame
) -> bytes:
    df_export = df_ledger.drop(columns=["item_key"], errors="ignore")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year_month}_재고수불부"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    title_font = Font(bold=True, size=14, color="1F4E78")
    alert_fill = PatternFill("solid", fgColor="FCE4D6")
    alert_font = Font(bold=True, color="C00000")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    ws["A1"] = f"테크노짐 부품 월별 재고 수불부 ({year_month})"
    ws["A1"].font = title_font
    ws["A2"] = f"출력일시: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A2"].font = Font(size=9, color="595959")

    headers = list(df_export.columns)
    col_letter_map = {name: get_column_letter(idx + 1) for idx, name in enumerate(headers)}
    header_row = 4
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    numeric_cols = {"단가", "안전재고", "기초재고", "입고", "출고", "실사조정", "기말재고", "재고금액"}
    c_begin = col_letter_map["기초재고"]
    c_in = col_letter_map["입고"]
    c_out = col_letter_map["출고"]
    c_adj = col_letter_map["실사조정"]
    c_end = col_letter_map["기말재고"]
    c_price = col_letter_map["단가"]

    for row_offset, (_, row) in enumerate(df_export.iterrows(), start=1):
        r_idx = header_row + row_offset
        for c_idx, col_name in enumerate(headers, start=1):
            if col_name == "기말재고":
                val = f"={c_begin}{r_idx}+{c_in}{r_idx}-{c_out}{r_idx}+{c_adj}{r_idx}"
            elif col_name == "재고금액":
                val = f"={c_end}{r_idx}*{c_price}{r_idx}"
            else:
                val = row[col_name]
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin_border
            if col_name in numeric_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in {"단위", "재고상태"}:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if col_name == "재고상태" and row[col_name] == "부족":
                cell.fill = alert_fill
                cell.font = alert_font

    if not df_export.empty:
        total_row = header_row + len(df_export) + 1
        ws.cell(row=total_row, column=1, value="합계").font = Font(bold=True)
        for c_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=total_row, column=c_idx)
            cell.border = thin_border
            cell.fill = PatternFill("solid", fgColor="F2F2F2")
            if col_name in {"기초재고", "입고", "출고", "실사조정", "기말재고", "재고금액"}:
                col_letter = get_column_letter(c_idx)
                cell.value = f"=SUM({col_letter}{header_row + 1}:{col_letter}{total_row - 1})"
                cell.font = Font(bold=True)
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.freeze_panes = "A5"
    for col_idx, col_name in enumerate(headers, start=1):
        max_len = max(
            [len(str(col_name))]
            + [len(str(v)) for v in df_export[col_name].tolist()]
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 5, 11), 32)

    ws_tx = wb.create_sheet("당월_입출고내역")
    tx_headers = ["ID", "일자", "구분", "부품코드", "품목명(한글)", "품목명(영문)", "위치", "구역", "수량", "담당자", "비고", "등록시각"]
    for c_idx, h in enumerate(tx_headers, start=1):
        cell = ws_tx.cell(row=1, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    if not df_tx.empty:
        for r_idx, (_, row) in enumerate(df_tx.iterrows(), start=2):
            vals = [
                row["id"],
                row["tx_date"],
                row["tx_type"],
                row["part_code"],
                row["part_name_ko"],
                row["part_name_en"],
                row["location"],
                row["zone"],
                row["qty"],
                row["worker"],
                row["memo"],
                row["created_at"],
            ]
            for c_idx, v in enumerate(vals, start=1):
                c = ws_tx.cell(row=r_idx, column=c_idx, value=v)
                if c_idx == 9:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")

    for c_idx, _ in enumerate(tx_headers, start=1):
        ws_tx.column_dimensions[get_column_letter(c_idx)].width = 22 if c_idx in {5, 6} else 14

    ws_parts = wb.create_sheet("부품_마스터")
    part_headers = ["부품코드", "품목명(한글)", "품목명(영문)", "적용모델", "위치", "구역", "단위", "단가", "안전재고", "비고"]
    for c_idx, h in enumerate(part_headers, start=1):
        cell = ws_parts.cell(row=1, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    if not df_parts.empty:
        for r_idx, (_, row) in enumerate(df_parts.iterrows(), start=2):
            vals = [
                row["part_code"],
                row["part_name_ko"],
                row["part_name_en"],
                row["model_name"],
                row["location"],
                row["zone"],
                row["unit"],
                row["unit_price"],
                row["safety_stock"],
                row["note"],
            ]
            for c_idx, v in enumerate(vals, start=1):
                c = ws_parts.cell(row=r_idx, column=c_idx, value=v)
                if c_idx in {8, 9}:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")

    for c_idx in range(1, len(part_headers) + 1):
        ws_parts.column_dimensions[get_column_letter(c_idx)].width = 18

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def create_part_template_excel() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "부품등록_양식"
    headers = [
        "부품코드",
        "품목명(한글)",
        "품목명(영문)",
        "적용모델",
        "위치",
        "구역",
        "단위",
        "단가",
        "안전재고",
        "기초재고",
        "비고",
    ]
    ws.append(headers)
    ws.append(["TG-BELT-001", "러닝벨트", "Running Belt", "Run Artis", "본사창고", "A-01", "EA", 350000, 3, 5, "예시 데이터(삭제 후 사용)"])
    ws.append(["TG-BELT-001", "러닝벨트", "Running Belt", "Run Artis", "강남센터", "B-02", "EA", 350000, 1, 2, "같은 품번·다른 위치 예시"])
    for c_idx in range(1, len(headers) + 1):
        ws.cell(row=1, column=c_idx).font = Font(bold=True)
        ws.column_dimensions[get_column_letter(c_idx)].width = 18
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def create_tx_template_excel(tx_type: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{tx_type}_일괄등록_양식"
    if tx_type == "입고":
        headers = ["입고일자", "부품코드", "위치", "구역", "입고수량", "담당자", "비고"]
        ws.append(headers)
        ws.append([date.today().strftime("%Y-%m-%d"), "TG-BELT-001", "B-20", "B", 2, "홍길동", "본사 정기 입고"])
    else:
        headers = ["출고일자", "고객명", "납품처", "부품코드", "위치", "구역", "출고수량", "담당자", "비고"]
        ws.append(headers)
        ws.append([date.today().strftime("%Y-%m-%d"), "(주)신세계", "강남점", "TG-BELT-001", "B-20", "B", 2, "김건희", "예시(삭제 후 사용)"])
    for c_idx in range(1, len(headers) + 1):
        ws.cell(row=1, column=c_idx).font = Font(bold=True)
        ws.column_dimensions[get_column_letter(c_idx)].width = 16
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def format_tx_memo(customer: str, destination: str, note: str) -> str:
    parts = []
    if customer.strip():
        parts.append(f"고객:{customer.strip()}")
    if destination.strip():
        parts.append(f"납품처:{destination.strip()}")
    prefix = f"[{' | '.join(parts)}] " if parts else ""
    return f"{prefix}{note.strip()}".strip()


def process_bulk_tx_excel(
    up_df: pd.DataFrame,
    tx_type: str,
    parts_df: pd.DataFrame,
    stock_map: Optional[dict[str, int]] = None,
) -> tuple[int, list[str]]:
    date_col = "입고일자" if "입고일자" in up_df.columns else ("출고일자" if "출고일자" in up_df.columns else "일자")
    qty_col = "입고수량" if "입고수량" in up_df.columns else ("출고수량" if "출고수량" in up_df.columns else "수량")

    key_set = set(parts_df["item_key"].tolist()) if not parts_df.empty else set()
    live_stock = dict(stock_map) if stock_map is not None else {}
    saved = 0
    errors: list[str] = []

    for idx, r in up_df.iterrows():
        row_no = idx + 2
        code = str(r.get("부품코드", "")).strip()
        loc = str(r.get("위치", "")).strip()
        zn = str(r.get("구역", "")).strip()
        if not code:
            continue

        ikey = make_item_key(code, loc, zn)
        if ikey not in key_set:
            matches = parts_df[parts_df["part_code"] == code] if not parts_df.empty else pd.DataFrame()
            if not loc and not zn and len(matches) == 1:
                ikey = str(matches.iloc[0]["item_key"])
            else:
                errors.append(f"{row_no}행: '{code} ({loc}/{zn})' 품목이 부품 리스트에 없습니다.")
                continue

        raw_date = str(r.get(date_col, "")).strip() or date.today().strftime("%Y-%m-%d")
        tx_date_str = raw_date[:10]
        try:
            qty_val = abs(int(float(r.get(qty_col, 0) or 0)))
        except Exception:
            qty_val = 0
        if qty_val <= 0:
            errors.append(f"{row_no}행: 수량이 1 이상이어야 합니다.")
            continue

        if tx_type == "출고" and stock_map is not None:
            cur_stk = int(live_stock.get(ikey, 0))
            if qty_val > cur_stk:
                errors.append(
                    f"{row_no}행: '{code} ({loc or '-'}/{zn or '-'})' 현재고({cur_stk:,}) 부족으로 출고 불가 (요청: {qty_val:,})"
                )
                continue
            live_stock[ikey] = cur_stk - qty_val

        customer = str(r.get("고객명", "")).strip() if tx_type != "입고" else ""
        dest = str(r.get("납품처", "")).strip() if tx_type != "입고" else ""
        worker = str(r.get("담당자", "")).strip()
        note = str(r.get("비고", "")).strip()

        add_transaction(
            tx_date=tx_date_str,
            tx_type=tx_type,
            item_key=ikey,
            part_code=code,
            qty=qty_val,
            worker=worker,
            memo=format_tx_memo(customer, dest, note),
        )
        saved += 1

    return saved, errors


def process_bulk_excel_rows(up_df: pd.DataFrame, existing_keys: set[str], init_date_str: str) -> tuple[int, int]:
    """수기 엑셀에 동일 품번+위치+구역이 여러 행 있어도 기초재고를 합산해 손실 없이 반영합니다."""
    grouped_rows: dict[str, dict] = {}
    merged_dup_count = 0

    for _, r in up_df.iterrows():
        code = str(r["부품코드"]).strip()
        name_ko = str(r.get("품목명(한글)", r.get("부품명", ""))).strip()
        name_en = str(r.get("품목명(영문)", "")).strip()
        if not code or (not name_ko and not name_en):
            continue
        loc = str(r.get("위치", "")).strip()
        zn = str(r.get("구역", "")).strip()
        ikey = make_item_key(code, loc, zn)
        init_q = int(float(r.get("기초재고", 0) or 0))
        note_val = str(r.get("비고", "")).strip()

        if ikey in grouped_rows:
            merged_dup_count += 1
            grouped_rows[ikey]["init_qty"] += init_q
            if note_val and note_val not in grouped_rows[ikey]["note"]:
                grouped_rows[ikey]["note"] = (
                    f"{grouped_rows[ikey]['note']} / {note_val}".strip(" /")
                )
        else:
            grouped_rows[ikey] = {
                "part_code": code,
                "part_name_ko": name_ko,
                "part_name_en": name_en,
                "model_name": str(r.get("적용모델", "")).strip(),
                "location": loc,
                "zone": zn,
                "unit": str(r.get("단위", "EA")).strip() or "EA",
                "unit_price": int(float(r.get("단가", 0) or 0)),
                "safety_stock": int(float(r.get("안전재고", 0) or 0)),
                "note": note_val,
                "init_qty": init_q,
            }

    saved_count = 0
    for ikey, item in grouped_rows.items():
        is_new = ikey not in existing_keys
        upsert_part(
            part_code=item["part_code"],
            part_name_ko=item["part_name_ko"],
            part_name_en=item["part_name_en"],
            model_name=item["model_name"],
            location=item["location"],
            zone=item["zone"],
            unit=item["unit"],
            unit_price=item["unit_price"],
            safety_stock=item["safety_stock"],
            note=item["note"],
        )
        if is_new and item["init_qty"] > 0:
            add_transaction(
                tx_date=init_date_str,
                tx_type="기초재고",
                item_key=ikey,
                part_code=item["part_code"],
                qty=item["init_qty"],
                worker="엑셀업로드",
                memo="일괄 등록 초기재고",
            )
        existing_keys.add(ikey)
        saved_count += 1

    return saved_count, merged_dup_count


def render_live_stock_viewer(df_ledger: pd.DataFrame, view_mode: str) -> None:
    """Enter 없이 한 글자만 입력해도 실시간으로 카드·표가 필터링되며, 지우면 즉시 전체가 복원됩니다."""
    records = []
    for _, r in df_ledger.iterrows():
        records.append(
            {
                "code": str(r["부품코드"]),
                "ko": str(r["품목명(한글)"]),
                "en": str(r["품목명(영문)"]),
                "model": str(r["적용모델"]),
                "loc": str(r["위치"]),
                "zone": str(r["구역"]),
                "unit": str(r["단위"]),
                "price": int(r["단가"]),
                "begin": int(r["기초재고"]),
                "inbound": int(r["입고"]),
                "outbound": int(r["출고"]),
                "adj": int(r["실사조정"]),
                "stock": int(r["기말재고"]),
                "value": int(r["재고금액"]),
            }
        )

    payload_json = json.dumps(records, ensure_ascii=False).replace("</", "<\\/")
    is_mobile_mode = "true" if view_mode == "📱 모바일 간편 보기" else "false"

    html = f"""
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8" />
<style>
  * {{ box-sizing: border-box; font-family: -apple-system, BlinkMacSystemFont, "Pretendard", "Noto Sans KR", sans-serif; }}
  body {{ margin: 0; padding: 2px; background: transparent; color: #0f172a; }}
  .search-header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 6px;
  }}
  .search-hint {{
    font-size: 12px;
    color: #64748b;
  }}
  .btn-reset {{
    border: 1px solid #cbd5e1;
    background: #ffffff;
    color: #334155;
    font-size: 12px;
    font-weight: 600;
    padding: 5px 10px;
    border-radius: 7px;
    cursor: pointer;
  }}
  .btn-reset:hover {{ background: #f1f5f9; }}
  .search-grid {{
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    margin-bottom: 12px;
  }}
  @media (max-width: 680px) {{
    .search-grid {{ grid-template-columns: repeat(2, 1fr); }}
  }}
  .field {{
    display: flex;
    flex-direction: column;
    gap: 4px;
  }}
  .field label {{
    font-size: 11px;
    font-weight: 600;
    color: #64748b;
    padding-left: 2px;
  }}
  .field input {{
    width: 100%;
    padding: 8px 10px;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    font-size: 13px;
    background: #ffffff;
    outline: none;
    transition: border-color .15s, box-shadow .15s;
  }}
  .field input:focus {{
    border-color: #2563eb;
    box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
  }}
  .summary-bar {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 12px;
  }}
  .stat-pill {{
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    padding: 7px 13px;
    font-size: 12px;
    color: #475569;
  }}
  .stat-pill strong {{
    font-size: 14px;
    color: #0f172a;
    margin-left: 4px;
  }}
  .cards {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(310px, 1fr));
    gap: 10px;
  }}
  .card {{
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 12px 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
  }}
  .card-left {{ min-width: 0; flex: 1; }}
  .title-row {{
    font-size: 14px;
    font-weight: 600;
    color: #0f172a;
    line-height: 1.35;
    word-break: break-word;
  }}
  .title-en {{
    font-size: 12px;
    font-weight: 400;
    color: #64748b;
    margin-left: 4px;
  }}
  .meta-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin-top: 7px;
    align-items: center;
  }}
  .badge-code {{
    background: #f1f5f9;
    color: #334155;
    font-size: 11px;
    font-weight: 600;
    padding: 3px 8px;
    border-radius: 6px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  }}
  .badge-loc {{
    background: #eff6ff;
    color: #1d4ed8;
    font-size: 11px;
    font-weight: 600;
    padding: 3px 8px;
    border-radius: 6px;
  }}
  .badge-model {{
    color: #64748b;
    font-size: 11px;
  }}
  .card-right {{
    text-align: right;
    flex-shrink: 0;
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    padding: 7px 12px;
    min-width: 74px;
  }}
  .stock-label {{
    font-size: 10px;
    color: #64748b;
    font-weight: 600;
  }}
  .stock-num {{
    font-size: 17px;
    font-weight: 700;
    color: #0f172a;
    line-height: 1.25;
  }}
  .stock-unit {{
    font-size: 11px;
    font-weight: 500;
    color: #64748b;
    margin-left: 2px;
  }}
  .table-wrap {{
    overflow-x: auto;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    background: #ffffff;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5px;
    white-space: nowrap;
  }}
  th {{
    background: #f8fafc;
    color: #334155;
    font-weight: 600;
    text-align: left;
    padding: 9px 10px;
    border-bottom: 1px solid #e2e8f0;
  }}
  td {{
    padding: 8px 10px;
    border-bottom: 1px solid #f1f5f9;
    color: #0f172a;
  }}
  tr:hover td {{ background: #f8fafc; }}
  .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  .empty {{
    text-align: center;
    padding: 32px 12px;
    color: #64748b;
    font-size: 13px;
    background: #f8fafc;
    border-radius: 10px;
    border: 1px dashed #cbd5e1;
  }}
</style>
</head>
<body>
  <div class="search-header">
    <span class="search-hint">글자를 입력하면 Enter 없이 즉시 조회되고, 지우면 전체 목록이 돌아옵니다.</span>
    <button class="btn-reset" type="button" onclick="resetAll()">전체 보기 (검색 초기화)</button>
  </div>
  <div class="search-grid">
    <div class="field"><label>부품코드</label><input id="f_code" type="text" placeholder="코드 일부 입력" /></div>
    <div class="field"><label>품목명(한글)</label><input id="f_ko" type="text" placeholder="한글명 일부 입력" /></div>
    <div class="field"><label>품목명(영문)</label><input id="f_en" type="text" placeholder="영문명 일부 입력" /></div>
    <div class="field"><label>적용모델</label><input id="f_model" type="text" placeholder="예: Run Artis" /></div>
    <div class="field"><label>위치</label><input id="f_loc" type="text" placeholder="예: B-20" /></div>
    <div class="field"><label>구역</label><input id="f_zone" type="text" placeholder="예: B" /></div>
  </div>

  <div class="summary-bar">
    <div class="stat-pill">조회 품목 <strong id="cnt_items">0</strong>건</div>
    <div class="stat-pill">총 현재고 <strong id="cnt_qty">0</strong>개</div>
    <div class="stat-pill">재고금액 <strong id="cnt_val">0</strong>원</div>
  </div>

  <div id="result_area"></div>

<script>
const DATA = {payload_json};
const IS_MOBILE = {is_mobile_mode};

function esc(s) {{
  return String(s || "").replace(/[&<>"']/g, m => ({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[m]));
}}

function resetAll() {{
  ["f_code","f_ko","f_en","f_model","f_loc","f_zone"].forEach(id => {{
    document.getElementById(id).value = "";
  }});
  render();
}}

function render() {{
  const qCode = document.getElementById("f_code").value.trim().toLowerCase();
  const qKo = document.getElementById("f_ko").value.trim().toLowerCase();
  const qEn = document.getElementById("f_en").value.trim().toLowerCase();
  const qModel = document.getElementById("f_model").value.trim().toLowerCase();
  const qLoc = document.getElementById("f_loc").value.trim().toLowerCase();
  const qZone = document.getElementById("f_zone").value.trim().toLowerCase();

  const filtered = DATA.filter(r => {{
    if (qCode && !r.code.toLowerCase().includes(qCode)) return false;
    if (qKo && !r.ko.toLowerCase().includes(qKo)) return false;
    if (qEn && !r.en.toLowerCase().includes(qEn)) return false;
    if (qModel && !r.model.toLowerCase().includes(qModel)) return false;
    if (qLoc && !r.loc.toLowerCase().includes(qLoc)) return false;
    if (qZone && !r.zone.toLowerCase().includes(qZone)) return false;
    return true;
  }});

  let totalQty = 0, totalVal = 0;
  for (const r of filtered) {{
    totalQty += r.stock;
    totalVal += r.value;
  }}
  document.getElementById("cnt_items").textContent = filtered.length.toLocaleString();
  document.getElementById("cnt_qty").textContent = totalQty.toLocaleString();
  document.getElementById("cnt_val").textContent = totalVal.toLocaleString();

  const area = document.getElementById("result_area");
  if (filtered.length === 0) {{
    area.innerHTML = '<div class="empty">조건에 맞는 부품이 없습니다.</div>';
    return;
  }}

  if (IS_MOBILE) {{
    area.innerHTML = '<div class="cards">' + filtered.map(r => {{
      const mainTitle = r.ko || r.en || r.code;
      const subEn = (r.ko && r.en) ? `<span class="title-en">(${{esc(r.en)}})</span>` : "";
      const locTxt = (r.loc || "-") + " / " + (r.zone || "-");
      const modelTxt = r.model ? `<span class="badge-model">모델: ${{esc(r.model)}}</span>` : "";
      return `
        <div class="card">
          <div class="card-left">
            <div class="title-row">${{esc(mainTitle)}}${{subEn}}</div>
            <div class="meta-row">
              <span class="badge-code">${{esc(r.code)}}</span>
              <span class="badge-loc">📍 ${{esc(locTxt)}}</span>
              ${{modelTxt}}
            </div>
          </div>
          <div class="card-right">
            <div class="stock-label">현재고</div>
            <div class="stock-num">${{r.stock.toLocaleString()}}<span class="stock-unit">${{esc(r.unit)}}</span></div>
          </div>
        </div>`;
    }}).join("") + '</div>';
  }} else {{
    const rowsHtml = filtered.map(r => `
      <tr>
        <td>${{esc(r.code)}}</td>
        <td>${{esc(r.ko)}}</td>
        <td>${{esc(r.en)}}</td>
        <td>${{esc(r.model)}}</td>
        <td>${{esc(r.loc)}}</td>
        <td>${{esc(r.zone)}}</td>
        <td>${{esc(r.unit)}}</td>
        <td class="num">${{r.price.toLocaleString()}}</td>
        <td class="num">${{r.begin.toLocaleString()}}</td>
        <td class="num">${{r.inbound.toLocaleString()}}</td>
        <td class="num">${{r.outbound.toLocaleString()}}</td>
        <td class="num"><strong>${{r.stock.toLocaleString()}}</strong></td>
        <td class="num">${{r.value.toLocaleString()}}</td>
      </tr>`).join("");
    area.innerHTML = `
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>부품코드</th><th>품목명(한글)</th><th>품목명(영문)</th><th>적용모델</th>
              <th>위치</th><th>구역</th><th>단위</th><th class="num">단가</th>
              <th class="num">기초</th><th class="num">입고</th><th class="num">출고</th>
              <th class="num">현재고</th><th class="num">재고금액</th>
            </tr>
          </thead>
          <tbody>${{rowsHtml}}</tbody>
        </table>
      </div>`;
  }}
}}

["f_code","f_ko","f_en","f_model","f_loc","f_zone"].forEach(id => {{
  document.getElementById(id).addEventListener("input", render);
}});
render();
</script>
</body>
</html>
"""
    components.html(html, height=640, scrolling=True)


def render_tx_tab(tx_type: str, df_parts: pd.DataFrame, df_ledger_now: pd.DataFrame) -> None:
    is_in = tx_type == "입고"
    date_label = "입고일자" if is_in else "출고일자"
    qty_label = "입고수량" if is_in else "출고수량"
    cart_key = f"tx_cart_{tx_type}"
    active_code_key = f"{tx_type}_active_code"
    code_sel_key = f"{tx_type}_code_sel"
    name_sel_key = f"{tx_type}_name_sel"

    if cart_key not in st.session_state:
        st.session_state[cart_key] = []
    if active_code_key not in st.session_state:
        st.session_state[active_code_key] = None

    if df_parts.empty:
        st.warning("먼저 [📦 부품 리스트 관리] 탭에서 부품을 등록해 주세요.")
        return

    # 1) 상단 전표 정보
    st.subheader(f"1. {tx_type} 기본 정보")
    if is_in:
        h1, h2, h3 = st.columns([1.2, 1.2, 2.0])
        tx_date = h1.date_input(date_label, value=date.today(), format="YYYY-MM-DD", key=f"{tx_type}_date")
        worker = h2.text_input("담당자", placeholder="예: 홍길동", key=f"{tx_type}_worker")
        memo = h3.text_input("비고", placeholder="예: 본사 정기 입고 / 긴급 발주", key=f"{tx_type}_memo")
        customer = ""
        destination = ""
    else:
        h1, h2, h3, h4, h5 = st.columns([1.1, 1.3, 1.3, 1.0, 1.5])
        tx_date = h1.date_input(date_label, value=date.today(), format="YYYY-MM-DD", key=f"{tx_type}_date")
        customer = h2.text_input("고객명", placeholder="예: (주)신세계", key=f"{tx_type}_cust")
        destination = h3.text_input("납품처", placeholder="예: 강남점 / 김건희", key=f"{tx_type}_dest")
        worker = h4.text_input("담당자", placeholder="예: 홍길동", key=f"{tx_type}_worker")
        memo = h5.text_input("비고", placeholder="예: 회수 / 긴급건", key=f"{tx_type}_memo")

    st.divider()

    # 2) 하단 품목 선택 (품목코드 / 품목명 분리 검색 + 처음에는 빈칸)
    st.subheader(f"2. {tx_type} 품목 입력")

    stock_map = (
        dict(zip(df_ledger_now["item_key"], df_ledger_now["기말재고"]))
        if not df_ledger_now.empty
        else {}
    )

    unique_codes = df_parts["part_code"].unique().tolist()
    name_to_code: dict[str, str] = {}
    name_options: list[str] = []
    for code in unique_codes:
        sub = df_parts[df_parts["part_code"] == code].iloc[0]
        ko = sub["part_name_ko"] or ""
        en = sub["part_name_en"] or ""
        name_txt = f"{ko} / {en}".strip(" /")
        lbl = f"{name_txt} ({code})"
        name_options.append(lbl)
        name_to_code[lbl] = code

    def _on_code_change() -> None:
        val = st.session_state.get(code_sel_key)
        if val is not None:
            st.session_state[active_code_key] = val
            st.session_state[name_sel_key] = None
        elif st.session_state.get(name_sel_key) is None:
            st.session_state[active_code_key] = None

    def _on_name_change() -> None:
        val = st.session_state.get(name_sel_key)
        if val is not None:
            st.session_state[active_code_key] = name_to_code[val]
            st.session_state[code_sel_key] = None
        elif st.session_state.get(code_sel_key) is None:
            st.session_state[active_code_key] = None

    p1, p2, p3, p4, p5 = st.columns([1.4, 1.6, 1.5, 0.9, 0.8])
    p1.selectbox(
        "품목코드 검색",
        unique_codes,
        index=None,
        placeholder="품목코드 일부 입력",
        key=code_sel_key,
        on_change=_on_code_change,
    )
    p2.selectbox(
        "품목명 검색 (한글/영문)",
        name_options,
        index=None,
        placeholder="품목명 일부 입력",
        key=name_sel_key,
        on_change=_on_name_change,
    )

    sel_code = st.session_state.get(active_code_key)
    sel_row = None
    if sel_code and sel_code in set(unique_codes):
        matched_rows = df_parts[df_parts["part_code"] == sel_code]
        loc_options = {}
        for _, r in matched_rows.iterrows():
            cur_stk = int(stock_map.get(r["item_key"], 0))
            loc_lbl = f"{r['location'] or '-'} / {r['zone'] or '-'} (현재고: {cur_stk:,} {r['unit']})"
            loc_options[loc_lbl] = r
        selected_loc_label = p3.selectbox(
            "위치 / 구역 선택",
            list(loc_options.keys()),
            key=f"{tx_type}_loc_sel",
        )
        sel_row = loc_options[selected_loc_label]
    else:
        p3.selectbox(
            "위치 / 구역 선택",
            ["품목을 먼저 선택하세요"],
            disabled=True,
            key=f"{tx_type}_loc_disabled",
        )

    qty_val = p4.number_input(qty_label, min_value=1, value=1, step=1, key=f"{tx_type}_qty")

    if sel_row is not None:
        ko_disp = sel_row["part_name_ko"] or "-"
        en_disp = sel_row["part_name_en"] or "-"
        cur_stk_disp = int(stock_map.get(sel_row["item_key"], 0))
        st.caption(
            f"선택된 품목: **`{sel_row['part_code']}`** | **한글:** {ko_disp} | **영문:** {en_disp} | **모델:** {sel_row['model_name'] or '-'} | **현재고:** {cur_stk_disp:,} {sel_row['unit']}"
        )

    cart = st.session_state[cart_key]

    with p5:
        st.write("")
        st.write("")
        if st.button("➕ 추가", disabled=(sel_row is None), key=f"{tx_type}_add_line"):
            cur_stk = int(stock_map.get(sel_row["item_key"], 0))
            in_cart_qty = sum(
                int(item[qty_label]) for item in cart if item["item_key"] == sel_row["item_key"]
            )
            if not is_in and (in_cart_qty + int(qty_val) > cur_stk):
                st.error(
                    f"출고 불가: 현재고({cur_stk:,} {sel_row['unit']})보다 출고수량(목록 포함 {in_cart_qty + int(qty_val):,})이 많아 마이너스 재고가 됩니다."
                )
            else:
                cart.append(
                    {
                        "item_key": sel_row["item_key"],
                        "품번": sel_row["part_code"],
                        "품목명(한글)": sel_row["part_name_ko"],
                        "품목명(영문)": sel_row["part_name_en"],
                        "위치": sel_row["location"],
                        "구역": sel_row["zone"],
                        qty_label: int(qty_val),
                    }
                )

    # 3) 담긴 품목 리스트 미리보기 & 저장
    if cart:
        st.markdown(f"**📋 {tx_type} 예정 내역 ({len(cart)}건)**")
        cart_df = pd.DataFrame(cart).drop(columns=["item_key"], errors="ignore")
        st.dataframe(cart_df, use_container_width=True, hide_index=True)

        b1, b2, _ = st.columns([1.2, 1.0, 3])
        if b1.button(f"💾 {tx_type} 내역 일괄 저장", type="primary", key=f"{tx_type}_save_cart"):
            # 출고 전 최종 재고 재확인 (마이너스 재고 원천 차단)
            shortage_msgs = []
            if not is_in:
                needed_by_key: dict[str, int] = {}
                for item in cart:
                    needed_by_key[item["item_key"]] = needed_by_key.get(item["item_key"], 0) + int(item[qty_label])
                for ikey, need_q in needed_by_key.items():
                    cur_stk = int(stock_map.get(ikey, 0))
                    if need_q > cur_stk:
                        shortage_msgs.append(f"'{ikey}' 현재고({cur_stk:,}) < 요청({need_q:,})")

            if shortage_msgs:
                st.error("출고 불가 (마이너스 재고 발생): " + ", ".join(shortage_msgs))
            else:
                full_memo = format_tx_memo(customer, destination, memo)
                for item in cart:
                    add_transaction(
                        tx_date=tx_date.strftime("%Y-%m-%d"),
                        tx_type=tx_type,
                        item_key=item["item_key"],
                        part_code=item["품번"],
                        qty=int(item[qty_label]),
                        worker=worker,
                        memo=full_memo,
                    )
                st.session_state[cart_key] = []
                st.success(f"{tx_type} {len(cart)}건이 저장되었습니다!")
                st.rerun()
        if b2.button("🗑️ 목록 비우기", key=f"{tx_type}_clear_cart"):
            st.session_state[cart_key] = []
            st.rerun()
    elif sel_row is not None:
        if st.button(f"💾 위 1건 바로 {tx_type} 저장", type="primary", key=f"{tx_type}_save_single"):
            cur_stk = int(stock_map.get(sel_row["item_key"], 0))
            if not is_in and int(qty_val) > cur_stk:
                st.error(
                    f"출고 불가: 현재고({cur_stk:,} {sel_row['unit']})보다 출고수량({int(qty_val):,})이 많아 마이너스 재고가 됩니다."
                )
            else:
                full_memo = format_tx_memo(customer, destination, memo)
                add_transaction(
                    tx_date=tx_date.strftime("%Y-%m-%d"),
                    tx_type=tx_type,
                    item_key=sel_row["item_key"],
                    part_code=sel_row["part_code"],
                    qty=int(qty_val),
                    worker=worker,
                    memo=full_memo,
                )
                st.success(f"{tx_type} 내역이 저장되었습니다!")
                st.rerun()

    st.divider()

    # 4) 엑셀 일괄 업로드
    with st.expander(f"📥 {tx_type} 엑셀 일괄 업로드"):
        st.download_button(
            label=f"📄 {tx_type} 일괄 업로드 양식 받기",
            data=create_tx_template_excel(tx_type),
            file_name=f"technogym_{tx_type}_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"{tx_type}_tpl_btn",
        )
        up_file = st.file_uploader(f"{tx_type} 엑셀(.xlsx) 업로드", type=["xlsx"], key=f"{tx_type}_upload")
        if up_file is not None:
            try:
                up_df = pd.read_excel(up_file).fillna("")
                if "부품코드" not in set(up_df.columns):
                    st.error("엑셀에 '부품코드' 열이 반드시 포함되어야 합니다.")
                else:
                    if st.button(f"{tx_type} 엑셀 일괄 반영", key=f"{tx_type}_upload_btn"):
                        saved_cnt, errs = process_bulk_tx_excel(up_df, tx_type, df_parts, stock_map)
                        if saved_cnt > 0:
                            st.success(f"{tx_type} {saved_cnt}건이 반영되었습니다.")
                        for e in errs:
                            st.warning(e)
                        if saved_cnt > 0 and not errs:
                            st.rerun()
            except Exception as exc:
                st.error(f"엑셀 처리 중 오류: {exc}")

    # 5) 최근 이력 및 삭제
    st.subheader(f"최근 {tx_type} 이력")
    df_hist = fetch_transactions(tx_type=tx_type)
    if df_hist.empty:
        st.info(f"등록된 {tx_type} 내역이 없습니다.")
    else:
        hist_rename = {
            "id": "ID",
            "tx_date": date_label,
            "tx_type": "구분",
            "part_code": "부품코드",
            "part_name_ko": "품목명(한글)",
            "part_name_en": "품목명(영문)",
            "location": "위치",
            "zone": "구역",
            "qty": qty_label,
            "worker": "담당자",
            "memo": "비고" if is_in else "고객·납품처·비고",
            "created_at": "등록시각",
        }
        st.dataframe(
            df_hist.drop(columns=["item_key"], errors="ignore").rename(columns=hist_rename),
            use_container_width=True,
            hide_index=True,
        )
        with st.expander("오입력 내역 삭제"):
            del_id = st.number_input("삭제할 내역 ID", min_value=1, step=1, key=f"{tx_type}_del_id")
            if st.button("선택한 ID 삭제", key=f"{tx_type}_del_btn"):
                delete_transaction(int(del_id))
                st.success(f"ID {int(del_id)} 내역을 삭제했습니다.")
                st.rerun()


def check_password() -> bool:
    try:
        required_pw = st.secrets.get("app_password", "")
    except Exception:
        required_pw = ""
    if not required_pw:
        return True
    if st.session_state.get("authenticated"):
        return True
    st.title("🔒 테크노짐 부품 관리 ERP")
    pw_input = st.text_input("팀 접속 비밀번호를 입력하세요", type="password")
    if st.button("접속하기", type="primary"):
        if pw_input == required_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("비밀번호가 올바르지 않습니다.")
    return False


def render_app() -> None:
    st.set_page_config(
        page_title="테크노짐 부품 관리 ERP",
        page_icon="🛠️",
        layout="wide",
    )
    if not check_password():
        st.stop()

    init_db()

    storage_badge = "☁️ Google Sheets 실시간 연동 (24시간 접속)" if use_gsheet_api() else "💻 로컬 DB 모드"
    st.title("🛠️ 테크노짐 부품 관리 ERP")
    st.caption(f"{storage_badge} · 실시간 현재고 및 입·출고 관리")

    df_parts = fetch_parts()
    today_ym = date.today().strftime("%Y-%m")
    df_ledger_now = get_monthly_ledger(today_ym)

    tab1, tab2, tab3, tab4, tab5 = st.tabs(
        ["📱 현 재고", "📥 입고 입력", "📤 출고 입력", "📦 부품 리스트 관리", "⚙️ 설정 · 백업"]
    )

    # ------------------------------------------------------------------
    # TAB 1: 실시간 현 재고 (Enter 없이 즉시 검색 + 지우면 전체 자동 복원)
    # ------------------------------------------------------------------
    with tab1:
        top_c1, top_c2 = st.columns([1.4, 2.0])
        with top_c1:
            view_mode = st.radio(
                "화면 보기",
                ["📱 모바일 간편 보기", "📊 전체 현황표"],
                horizontal=True,
            )
        with top_c2:
            st.write("")
            group_by_code = st.checkbox("같은 품번 전체 위치 합산 보기", value=False)

        df_ledger = aggregate_ledger_by_part_code(df_ledger_now) if group_by_code else df_ledger_now
        df_month_tx = fetch_transactions(year_month=today_ym)

        if df_ledger.empty:
            st.info("표시할 부품 데이터가 없습니다. [📦 부품 리스트 관리] 탭에서 부품을 등록해 주세요.")
        else:
            render_live_stock_viewer(df_ledger, view_mode)

            excel_bytes = export_monthly_excel(today_ym, df_ledger_now, df_month_tx, df_parts)
            st.download_button(
                label=f"📥 {today_ym} 월별 재고 수불부 엑셀(.xlsx) 다운로드",
                data=excel_bytes,
                file_name=f"technogym_inventory_{today_ym}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    # ------------------------------------------------------------------
    # TAB 2: 입고 입력
    # ------------------------------------------------------------------
    with tab2:
        render_tx_tab("입고", df_parts, df_ledger_now)

    # ------------------------------------------------------------------
    # TAB 3: 출고 입력
    # ------------------------------------------------------------------
    with tab3:
        render_tx_tab("출고", df_parts, df_ledger_now)

    # ------------------------------------------------------------------
    # TAB 4: 부품 리스트 관리
    # ------------------------------------------------------------------
    with tab4:
        col_left, col_right = st.columns([1.2, 1])

        with col_left:
            st.subheader("부품 신규 등록 / 정보 수정")
            with st.form("part_form", clear_on_submit=False):
                p_code = st.text_input("부품코드 *", placeholder="예: TG-BELT-001")
                c_name1, c_name2 = st.columns(2)
                p_name_ko = c_name1.text_input("품목명(한글) *", placeholder="예: 러닝벨트")
                p_name_en = c_name2.text_input("품목명(영문)", placeholder="예: Running Belt")
                c_a, c_b = st.columns(2)
                p_model = c_a.text_input("적용 장비/모델", placeholder="예: Run Artis")
                p_unit = c_b.text_input("단위", value="EA")
                c_loc, c_zone = st.columns(2)
                p_location = c_loc.text_input("위치", placeholder="예: 본사창고")
                p_zone = c_zone.text_input("구역", placeholder="예: A-01")
                c_c, c_d = st.columns(2)
                p_price = c_c.number_input("단가 (원)", min_value=0, step=1000, value=0)
                p_safety = c_d.number_input("안전재고", min_value=0, step=1, value=0)
                p_init = st.number_input(
                    "초기 기초재고 (신규 등록 시 바로 반영, 선택)",
                    min_value=0,
                    step=1,
                    value=0,
                )
                p_init_date = st.date_input("초기재고 기준일", value=date.today().replace(day=1))
                p_note = st.text_input("비고", placeholder="메모")

                if st.form_submit_button("💾 부품 저장", type="primary"):
                    if not p_code.strip() or (not p_name_ko.strip() and not p_name_en.strip()):
                        st.error("부품코드와 품목명(한글 또는 영문)은 필수입니다.")
                    else:
                        new_key = make_item_key(p_code, p_location, p_zone)
                        is_new = new_key not in set(df_parts["item_key"].tolist())
                        upsert_part(
                            p_code,
                            p_name_ko,
                            p_name_en,
                            p_model,
                            p_location,
                            p_zone,
                            p_unit,
                            int(p_price),
                            int(p_safety),
                            p_note,
                        )
                        if is_new and p_init > 0:
                            add_transaction(
                                tx_date=p_init_date.strftime("%Y-%m-%d"),
                                tx_type="기초재고",
                                item_key=new_key,
                                part_code=p_code.strip(),
                                qty=int(p_init),
                                worker="시스템",
                                memo="부품 등록 시 초기재고",
                            )
                        st.success(f"부품 '{p_code.strip()} ({p_location or '-'} / {p_zone or '-'})' 저장 완료!")
                        st.rerun()

        with col_right:
            st.subheader("엑셀 일괄 등록")
            st.download_button(
                label="📄 일괄 등록용 엑셀 양식 받기",
                data=create_part_template_excel(),
                file_name="technogym_parts_template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            uploaded = st.file_uploader("작성한 부품 엑셀(.xlsx) 업로드", type=["xlsx"])
            if uploaded is not None:
                try:
                    up_df = pd.read_excel(uploaded).fillna("")
                    cols_set = set(up_df.columns)
                    if "부품코드" not in cols_set or not (
                        "품목명(한글)" in cols_set or "품목명(영문)" in cols_set or "부품명" in cols_set
                    ):
                        st.error("엑셀에 '부품코드'와 '품목명(한글)' 또는 '품목명(영문)' 열이 포함되어야 합니다.")
                    else:
                        if st.button("업로드 데이터 일괄 반영"):
                            existing_keys = set(df_parts["item_key"].tolist())
                            today_first = date.today().replace(day=1).strftime("%Y-%m-%d")
                            saved_cnt, merged_cnt = process_bulk_excel_rows(
                                up_df, existing_keys, today_first
                            )
                            msg = f"{saved_cnt}건의 부품(위치·구역 기준)을 반영했습니다."
                            if merged_cnt > 0:
                                msg += f" (품번·위치·구역이 완전히 같은 중복 {merged_cnt}행은 기초재고를 합산했습니다.)"
                            st.success(msg)
                            st.rerun()
                except Exception as exc:
                    st.error(f"엑셀 처리 중 오류: {exc}")

        st.divider()
        st.subheader("등록된 부품 리스트")
        if df_parts.empty:
            st.info("등록된 부품이 없습니다.")
        else:
            display_parts = df_parts.drop(columns=["item_key"], errors="ignore").rename(
                columns={
                    "part_code": "부품코드",
                    "part_name_ko": "품목명(한글)",
                    "part_name_en": "품목명(영문)",
                    "model_name": "적용모델",
                    "location": "위치",
                    "zone": "구역",
                    "unit": "단위",
                    "unit_price": "단가",
                    "safety_stock": "안전재고",
                    "note": "비고",
                    "created_at": "등록일시",
                }
            )
            st.dataframe(display_parts, use_container_width=True, hide_index=True)
            with st.expander("부품 삭제"):
                del_options = {
                    f"{r['part_code']} | {r['part_name_ko'] or r['part_name_en']} ({r['location'] or '-'} / {r['zone'] or '-'})": r["item_key"]
                    for _, r in df_parts.iterrows()
                }
                del_label = st.selectbox("삭제할 부품 선택", list(del_options.keys()))
                if st.button("부품 삭제 실행"):
                    ok, msg = delete_part(del_options[del_label])
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

    # ------------------------------------------------------------------
    # TAB 5: 설정 · 백업
    # ------------------------------------------------------------------
    with tab5:
        st.subheader("24시간 접속 · 데이터 새로고침")
        st.markdown(
            """
            - **Google Sheets 실시간 연동**: 입력한 모든 데이터는 구글 시트(`parts`, `transactions`)에 즉시 저장됩니다.
            - **모바일 사용 팁**: 스마트폰 브라우저에서 이 페이지를 연 뒤 **홈 화면에 추가**를 누르면 앱처럼 바로 열어 재고를 확인할 수 있습니다.
            """
        )
        if st.button("🔄 데이터 즉시 새로고침"):
            st.cache_data.clear()
            st.rerun()

        if not use_gsheet_api() and DB_PATH.exists():
            st.subheader("로컬 DB 백업")
            st.download_button(
                label="💾 데이터베이스 백업 다운로드 (technogym_parts.db)",
                data=DB_PATH.read_bytes(),
                file_name=f"technogym_parts_backup_{date.today().strftime('%Y%m%d')}.db",
                mime="application/octet-stream",
            )


if __name__ == "__main__":
    render_app()
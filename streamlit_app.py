from datetime import date, datetime, timedelta, timezone
import hmac
import io
import json
import os
import urllib.error
import urllib.request
import uuid

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st

DEFAULT_GROUP_NAME = "Chung"
REPEAT_OPTIONS = ["Không lặp", "Hằng ngày", "Hằng tuần", "Hằng tháng"]

PALETTE_BY_10_PCT = [
    "#16A34A",
    "#28B44B",
    "#44C144",
    "#64C83B",
    "#86CE32",
    "#A8D22B",
    "#C4D425",
    "#DACF21",
    "#ECC41D",
    "#F6B91B",
    "#FACC15",
]


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def clamp(val, low, high):
    return max(low, min(high, val))


def pct_to_hex(pct: float) -> str:
    idx = clamp(int(round(clamp(pct, 0.0, 100.0) / 10.0)), 0, len(PALETTE_BY_10_PCT) - 1)
    return PALETTE_BY_10_PCT[idx]


def parse_iso_date(date_str: str):
    if not date_str:
        return None
    try:
        return datetime.strptime(str(date_str).strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def format_vn_date(iso_str: str) -> str:
    d = parse_iso_date(iso_str)
    return d.strftime("%d/%m/%Y") if d else (iso_str or "")


def add_months_safe(d: date, months: int = 1) -> date:
    total = (d.year * 12 + (d.month - 1)) + months
    year = total // 12
    month = (total % 12) + 1
    next_first = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
    last_day = (next_first - timedelta(days=1)).day
    return date(year, month, min(d.day, last_day))


def compute_next_due_date(current_due: date, repeat_type: str) -> date:
    if repeat_type == "Hằng ngày":
        return current_due + timedelta(days=1)
    if repeat_type == "Hằng tuần":
        return current_due + timedelta(days=7)
    if repeat_type == "Hằng tháng":
        return add_months_safe(current_due, 1)
    return current_due


def get_task_alert_info(due_date_str: str, remind_days: int, is_done: bool, today: date):
    if is_done:
        return (False, False, 99, None, "Đã hoàn thành")
    due_d = parse_iso_date(due_date_str)
    if due_d is None:
        return (False, False, 99, None, "Chưa hoàn thành")
    days_left = (due_d - today).days
    r_days = int(remind_days or 0)
    if days_left < 0:
        return (True, True, 0, days_left, f"Quá hạn {abs(days_left)} ngày")
    if days_left == 0:
        return (True, False, 1, 0, "Hết hạn hôm nay")
    if days_left <= r_days:
        return (True, False, 2, days_left, f"Còn {days_left} ngày (nhắc trước {r_days} ngày)")
    return (False, False, 10, days_left, "Chưa hoàn thành")


class SupabaseClient:
    def __init__(self, url: str, anon_key: str, app_key: str):
        self.url = (url or "").strip().rstrip("/")
        self.anon_key = (anon_key or "").strip()
        self.app_key = app_key or ""

    def _headers(self, upsert: bool = False):
        h = {
            "apikey": self.anon_key,
            "x-app-key": self.app_key,
            "Content-Type": "application/json",
        }
        if self.anon_key.startswith("eyJ"):
            h["Authorization"] = f"Bearer {self.anon_key}"
        if upsert:
            h["Prefer"] = "resolution=merge-duplicates,return=minimal"
        return h

    def _handle_http_error(self, exc: urllib.error.HTTPError) -> RuntimeError:
        try:
            body = exc.read().decode("utf-8", errors="replace").strip()
        except Exception:
            body = ""
        return RuntimeError(f"Lỗi Supabase HTTP {exc.code}: {body or exc.reason}")

    def fetch_all(self, table: str) -> list:
        endpoint = f"{self.url}/rest/v1/{table}?select=*"
        req = urllib.request.Request(endpoint, headers=self._headers(False))
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            raise self._handle_http_error(exc) from exc

    def upsert_rows(self, table: str, rows: list):
        if not rows:
            return
        endpoint = f"{self.url}/rest/v1/{table}?on_conflict=sync_id"
        payload = json.dumps(rows, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            endpoint, data=payload, method="POST", headers=self._headers(True)
        )
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                resp.read()
        except urllib.error.HTTPError as exc:
            raise self._handle_http_error(exc) from exc


def get_secret(name: str) -> str:
    try:
        if name in st.secrets:
            return str(st.secrets[name]).strip()
    except Exception:
        pass
    return (os.getenv(name) or "").strip()


def load_cloud_data(client: SupabaseClient, force: bool = False):
    if force or "cats_raw" not in st.session_state or "tasks_raw" not in st.session_state:
        st.session_state["cats_raw"] = client.fetch_all("item_codes")
        st.session_state["tasks_raw"] = client.fetch_all("tasks")
    return st.session_state["cats_raw"], st.session_state["tasks_raw"]


def is_deleted(row: dict) -> bool:
    return bool((row.get("deleted_at") or "").strip())


def build_category_summaries(cats_raw: list, tasks_raw: list, today: date):
    tasks_by_cat = {}
    id_to_sid = {c.get("id"): c.get("sync_id") for c in cats_raw if c.get("id") is not None and c.get("sync_id")}
    for t in tasks_raw:
        if is_deleted(t):
            continue
        cat_sid = (t.get("category_sync_id") or "").strip() or id_to_sid.get(t.get("item_id"), "")
        if not cat_sid:
            continue
        tasks_by_cat.setdefault(cat_sid, []).append(t)

    summaries = []
    for c in cats_raw:
        if is_deleted(c) or not c.get("sync_id"):
            continue
        sid = c["sync_id"]
        t_list = tasks_by_cat.get(sid, [])
        total = len(t_list)
        done = sum(1 for x in t_list if int(x.get("is_done") or 0) == 1)
        pct = (done / total * 100.0) if total > 0 else 0.0
        alert_cnt = 0
        overdue_cnt = 0
        earliest_due = None
        for x in t_list:
            if int(x.get("is_done") or 0) == 1:
                continue
            due_d = parse_iso_date(x.get("due_date"))
            if due_d is not None:
                if earliest_due is None or due_d < earliest_due:
                    earliest_due = due_d
                days_left = (due_d - today).days
                if days_left < 0:
                    overdue_cnt += 1
                    alert_cnt += 1
                elif days_left <= int(x.get("remind_days") or 0):
                    alert_cnt += 1
        summaries.append(
            {
                "sync_id": sid,
                "name": (c.get("code") or "").strip() or "Hạng mục",
                "group_name": (c.get("group_name") or "").strip() or DEFAULT_GROUP_NAME,
                "note": (c.get("note") or "").strip(),
                "is_important": bool(int(c.get("is_important") or 0)),
                "created_at": c.get("created_at") or "",
                "updated_at": c.get("updated_at") or "",
                "total_items": total,
                "done_items": done,
                "pct": pct,
                "alert_count": alert_cnt,
                "overdue_count": overdue_cnt,
                "earliest_pending_due": earliest_due,
                "tasks": sorted(
                    t_list,
                    key=lambda r: (
                        int(r.get("is_done") or 0),
                        r.get("due_date") or "9999-12-31",
                        r.get("created_at") or "",
                    ),
                ),
            }
        )

    summaries.sort(
        key=lambda item: (
            0 if item["is_important"] else 1,
            0 if item["earliest_pending_due"] is not None else 1,
            item["earliest_pending_due"].toordinal() if item["earliest_pending_due"] else 0,
            item["name"].lower(),
        )
    )
    return summaries


def configure_a4(ws, landscape: bool = False):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4


def style_excel_row(ws, row_idx: int, col_widths: list, font=None, fill=None, alignments=None, min_h: float = 22.0):
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    max_lines = 1
    for col_i, w in enumerate(col_widths, start=1):
        cell = ws.cell(row=row_idx, column=col_i)
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        cell.border = border
        cell.alignment = (
            alignments[col_i - 1]
            if alignments and col_i - 1 < len(alignments)
            else Alignment(vertical="center", wrap_text=True)
        )
        val_str = "" if cell.value is None else str(cell.value)
        if val_str:
            eff_w = max(w - 3, 8)
            lines = sum(max(1, (len(p) + int(eff_w) - 1) // int(eff_w)) for p in (val_str.splitlines() or [""]))
            max_lines = max(max_lines, lines)
    ws.row_dimensions[row_idx].height = max(min_h, max_lines * 16.5 + 6)


def make_categories_excel(summaries: list) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sach hang muc"
    configure_a4(ws, landscape=True)
    col_widths = [6, 16, 26, 12, 12, 18, 28]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells("A1:G1")
    ws["A1"] = f"DANH SÁCH HẠNG MỤC CÔNG VIỆC — Ngày in: {date.today().strftime('%d/%m/%Y')}"
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="0F172A")
    ws.row_dimensions[1].height = 28

    headers = ["STT", "Nhóm", "Hạng mục", "Quan trọng", "Tiến độ", "Hạn gần nhất", "Nhắc nhở / Ghi chú"]
    ws.append(headers)
    style_excel_row(
        ws, 2, col_widths,
        font=Font(name="Arial", size=10, bold=True, color="FFFFFF"),
        fill=PatternFill("solid", fgColor="1E293B"),
        alignments=[Alignment(horizontal="center", vertical="center", wrap_text=True)] * 7,
        min_h=24,
    )
    for i, c in enumerate(summaries, start=1):
        parts = []
        if c["alert_count"] > 0:
            parts.append(f"Quá hạn {c['overdue_count']} / Nhắc {c['alert_count']}" if c["overdue_count"] else f"Nhắc {c['alert_count']} nội dung")
        if c["note"]:
            parts.append(f"Ghi chú: {c['note']}")
        ws.append([
            i,
            c["group_name"],
            c["name"],
            "★ Có" if c["is_important"] else "",
            f"{c['pct']:.0f}%",
            c["earliest_pending_due"].strftime("%d/%m/%Y") if c["earliest_pending_due"] else "-",
            " | ".join(parts),
        ])
        r = i + 2
        style_excel_row(
            ws, r, col_widths,
            font=Font(name="Arial", size=10, bold=c["is_important"], color="B91C1C" if c["is_important"] else "0F172A"),
            fill=PatternFill("solid", fgColor="FEF2F2" if c["alert_count"] else "FFFFFF"),
            alignments=[
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
            ],
        )
        ws.cell(row=r, column=5).fill = PatternFill("solid", fgColor=pct_to_hex(c["pct"]).lstrip("#"))
        ws.cell(row=r, column=5).font = Font(name="Arial", size=10, bold=True, color="0F172A")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def make_merged_excel(chosen_cats: list) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tong hop noi dung"
    configure_a4(ws, landscape=False)
    col_widths = [6, 36, 26, 13, 12, 21]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells("A1:F1")
    ws["A1"] = f"TỔNG HỢP NỘI DUNG — Ngày in: {date.today().strftime('%d/%m/%Y')}"
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="0F172A")
    ws.row_dimensions[1].height = 28

    curr = 3
    today = date.today()
    for c_idx, cat in enumerate(chosen_cats, start=1):
        star = "★ " if cat["is_important"] else ""
        note_part = f" | Ghi chú: {cat['note']}" if cat["note"] else ""
        ws.merge_cells(start_row=curr, start_column=1, end_row=curr, end_column=6)
        ws.cell(row=curr, column=1, value=f"{c_idx}. [{cat['group_name']}] {star}{cat['name']} — {cat['pct']:.0f}% ({cat['done_items']}/{cat['total_items']}){note_part}")
        style_excel_row(
            ws, curr, col_widths,
            font=Font(name="Arial", size=10, bold=True, color="1E3A8A"),
            fill=PatternFill("solid", fgColor="DBEAFE"),
            alignments=[Alignment(horizontal="left", vertical="center", wrap_text=True)] * 6,
            min_h=24,
        )
        curr += 1
        for ci, h_txt in enumerate(["STT", "Nội dung", "Tiến độ nội dung", "Kỳ hạn", "Nhắc trước", "Trạng thái"], start=1):
            ws.cell(row=curr, column=ci, value=h_txt)
        style_excel_row(
            ws, curr, col_widths,
            font=Font(name="Arial", size=9, bold=True, color="0F172A"),
            fill=PatternFill("solid", fgColor="E2E8F0"),
            alignments=[
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
                Alignment(horizontal="center", vertical="center", wrap_text=True),
            ],
            min_h=20,
        )
        curr += 1
        if not cat["tasks"]:
            ws.merge_cells(start_row=curr, start_column=1, end_row=curr, end_column=6)
            ws.cell(row=curr, column=1, value="(Chưa có nội dung nào)")
            style_excel_row(ws, curr, col_widths, font=Font(name="Arial", size=9, italic=True, color="64748B"), min_h=20)
            curr += 2
            continue
        for ti, t in enumerate(cat["tasks"], start=1):
            is_done = int(t.get("is_done") or 0) == 1
            has_alert, _over, _p, _dl, st_txt = get_task_alert_info(t.get("due_date"), int(t.get("remind_days") or 0), is_done, today)
            vals = [ti, t.get("title") or "", t.get("progress") or "", format_vn_date(t.get("due_date")), f"{int(t.get('remind_days') or 0)}d", "✓ Hoàn thành" if is_done else st_txt]
            for ci, v in enumerate(vals, start=1):
                ws.cell(row=curr, column=ci, value=v)
            style_excel_row(
                ws, curr, col_widths,
                font=Font(name="Arial", size=10, strike=is_done, bold=has_alert, color="DC2626" if has_alert else ("64748B" if is_done else "0F172A")),
                fill=PatternFill("solid", fgColor="FEF2F2" if has_alert else ("F8FAFC" if is_done else "FFFFFF")),
                alignments=[
                    Alignment(horizontal="center", vertical="center", wrap_text=True),
                    Alignment(horizontal="left", vertical="center", wrap_text=True),
                    Alignment(horizontal="left", vertical="center", wrap_text=True),
                    Alignment(horizontal="center", vertical="center", wrap_text=True),
                    Alignment(horizontal="center", vertical="center", wrap_text=True),
                    Alignment(horizontal="center", vertical="center", wrap_text=True),
                ],
            )
            curr += 1
        curr += 1
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def main():
    st.set_page_config(page_title="Quản lý Công việc Hằng ngày", page_icon="✅", layout="wide")

    supabase_url = get_secret("SUPABASE_URL")
    supabase_key = get_secret("SUPABASE_ANON_KEY")
    app_pin = get_secret("APP_PIN_KEY")

    if not (supabase_url and supabase_key and app_pin):
        st.title("Quản lý Công việc Hằng ngày")
        st.error("Chưa cấu hình Secrets (`SUPABASE_URL`, `SUPABASE_ANON_KEY`, `APP_PIN_KEY`) trên Streamlit Community Cloud.")
        st.stop()

    # Cổng mật khẩu nhẹ bảo vệ ứng dụng
    if not st.session_state.get("authenticated"):
        st.markdown("## 🔒 Đăng nhập Quản lý Công việc")
        with st.form("login_form"):
            entered = st.text_input("Nhập mã khóa ứng dụng (APP_PIN_KEY)", type="password")
            submitted = st.form_submit_button("Vào ứng dụng", type="primary")
            if submitted:
                if hmac.compare_digest(entered, app_pin):
                    st.session_state["authenticated"] = True
                    st.rerun()
                else:
                    st.error("Mã khóa không đúng.")
        st.stop()

    client = SupabaseClient(supabase_url, supabase_key, app_pin)

    try:
        cats_raw, tasks_raw = load_cloud_data(client, force=False)
    except Exception as exc:
        st.error(f"Không kết nối được Supabase: {exc}")
        if st.button("Thử tải lại"):
            st.rerun()
        st.stop()

    today = date.today()
    all_summaries = build_category_summaries(cats_raw, tasks_raw, today)
    all_groups = [DEFAULT_GROUP_NAME] + sorted(
        {c["group_name"] for c in all_summaries if c["group_name"].lower() != DEFAULT_GROUP_NAME.lower()},
        key=str.lower,
    )

    # Sidebar bộ lọc & đồng bộ
    with st.sidebar:
        st.markdown("### ☁️ Đồng bộ Cloud")
        if st.button("🔄 Làm mới dữ liệu Supabase", use_container_width=True, type="primary"):
            load_cloud_data(client, force=True)
            st.rerun()
        if st.button("Đăng xuất", use_container_width=True):
            st.session_state.clear()
            st.rerun()

        st.divider()
        st.markdown("### 🔎 Lọc hạng mục")
        group_filter = st.selectbox("Nhóm", ["Tất cả nhóm"] + all_groups)
        search_mode = st.selectbox("Tìm theo", ["Theo hạng mục", "Theo ghi chú", "Theo nội dung & tiến độ"])
        search_text = st.text_input("Từ khóa tìm kiếm", placeholder="Nhập để lọc...")
        only_important = st.checkbox("Chỉ ★ Quan trọng")
        only_alerts = st.checkbox("Chỉ hạng mục có nhắc nhở")
        hide_done = st.checkbox("Ẩn nội dung đã xong")

        st.divider()
        st.markdown("### 📅 Lọc kỳ hạn")
        use_date_filter = st.checkbox("Bật lọc theo khoảng ngày")
        d_from = st.date_input("Từ ngày", value=today, disabled=not use_date_filter)
        d_to = st.date_input("Đến ngày", value=today + timedelta(days=7), disabled=not use_date_filter)
        inc_done_date = st.checkbox("Kể cả đã xong", disabled=not use_date_filter)

    # Áp dụng bộ lọc
    sc = search_text.strip().lower()
    visible_cats = []
    for c in all_summaries:
        if group_filter != "Tất cả nhóm" and c["group_name"].lower() != group_filter.lower():
            continue
        if only_important and not c["is_important"]:
            continue
        if only_alerts and c["alert_count"] == 0:
            continue
        if sc:
            if search_mode == "Theo ghi chú" and sc not in c["note"].lower():
                continue
            elif search_mode == "Theo nội dung & tiến độ":
                hit = any(
                    sc in (t.get("title") or "").lower() or sc in (t.get("progress") or "").lower()
                    for t in c["tasks"]
                )
                if not hit:
                    continue
            elif search_mode == "Theo hạng mục" and sc not in c["name"].lower():
                continue
        if use_date_filter:
            matched = False
            for t in c["tasks"]:
                td = parse_iso_date(t.get("due_date"))
                done_ok = inc_done_date or int(t.get("is_done") or 0) == 0
                if td and d_from <= td <= d_to and done_ok:
                    matched = True
                    break
            if not matched:
                continue
        visible_cats.append(c)

    # Header & KPI
    total_alerts = sum(c["alert_count"] for c in all_summaries)
    total_overdue = sum(c["overdue_count"] for c in all_summaries)
    total_tasks = sum(c["total_items"] for c in all_summaries)
    total_done = sum(c["done_items"] for c in all_summaries)
    overall_pct = (total_done / total_tasks * 100.0) if total_tasks else 0.0

    st.markdown("## QUẢN LÝ CÔNG VIỆC HẰNG NGÀY")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Hạng mục hiển thị", f"{len(visible_cats)} / {len(all_summaries)}")
    k2.metric("Tiến độ chung", f"{overall_pct:.1f}%", f"{total_done}/{total_tasks} nội dung")
    k3.metric("Đang nhắc nhở", total_alerts)
    k4.metric("Quá hạn", total_overdue)

    tab_work, tab_alerts, tab_export = st.tabs(["📋 Công việc", f"⏰ Nhắc nhở ({total_alerts})", "📊 Xuất Excel & Thùng rác"])

    # ==================== TAB 1: CÔNG VIỆC ====================
    with tab_work:
        col_left, col_right = st.columns([1.05, 1.45], gap="large")

        with col_left:
            with st.expander("➕ Thêm hạng mục mới", expanded=False):
                with st.form("add_cat_form", clear_on_submit=True):
                    nc_name = st.text_input("Tên hạng mục *")
                    nc_group = st.text_input("Nhóm", value=DEFAULT_GROUP_NAME)
                    nc_note = st.text_input("Ghi chú")
                    nc_imp = st.checkbox("★ Quan trọng")
                    if st.form_submit_button("Thêm hạng mục", type="primary"):
                        if not nc_name.strip():
                            st.warning("Tên hạng mục không được để trống.")
                        else:
                            now_iso = utc_now_iso()
                            new_sid = str(uuid.uuid4())
                            client.upsert_rows("item_codes", [{
                                "sync_id": new_sid,
                                "code": nc_name.strip(),
                                "group_name": nc_group.strip() or DEFAULT_GROUP_NAME,
                                "note": nc_note.strip(),
                                "is_important": 1 if nc_imp else 0,
                                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "updated_at": now_iso,
                                "deleted_at": None,
                            }])
                            st.session_state["selected_cat_sid"] = new_sid
                            load_cloud_data(client, force=True)
                            st.rerun()

            st.markdown(f"#### Danh sách hạng mục ({len(visible_cats)})")
            if not visible_cats:
                st.info("Không có hạng mục nào khớp bộ lọc.")
            else:
                sid_list = [c["sync_id"] for c in visible_cats]
                cur_sid = st.session_state.get("selected_cat_sid")
                if cur_sid not in sid_list:
                    cur_sid = sid_list[0]
                    st.session_state["selected_cat_sid"] = cur_sid

                for c in visible_cats:
                    star = "★ " if c["is_important"] else ""
                    alert_tag = f" • 🔴 {c['alert_count']}" if c["alert_count"] else ""
                    label = f"{star}[{c['group_name']}] {c['name']} ({c['pct']:.0f}%){alert_tag}"
                    btn_type = "primary" if c["sync_id"] == cur_sid else "secondary"
                    if st.button(label, key=f"sel_{c['sync_id']}", use_container_width=True, type=btn_type):
                        st.session_state["selected_cat_sid"] = c["sync_id"]
                        st.rerun()
                    bar_color = pct_to_hex(c["pct"])
                    st.markdown(
                        f"<div style='height:5px;background:#E2E8F0;border-radius:3px;margin:-8px 0 8px 0;'>"
                        f"<div style='width:{c['pct']:.1f}%;height:5px;background:{bar_color};border-radius:3px;'></div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )

        with col_right:
            selected_cat = next((c for c in visible_cats if c["sync_id"] == st.session_state.get("selected_cat_sid")), None)
            if not selected_cat:
                st.info("Hãy chọn hoặc thêm một hạng mục ở bên trái.")
            else:
                star = "★ " if selected_cat["is_important"] else ""
                st.markdown(f"### {star}{selected_cat['name']}  `{selected_cat['group_name']}`")
                bar_color = pct_to_hex(selected_cat["pct"])
                st.markdown(
                    f"<div style='background:#E2E8F0;border-radius:6px;height:20px;margin-bottom:8px;position:relative;'>"
                    f"<div style='width:{selected_cat['pct']:.1f}%;background:{bar_color};height:20px;border-radius:6px;'></div>"
                    f"<div style='position:absolute;inset:0;text-align:center;font-size:12px;font-weight:700;line-height:20px;color:#0F172A;'>"
                    f"{selected_cat['pct']:.1f}% ({selected_cat['done_items']}/{selected_cat['total_items']} nội dung)</div></div>",
                    unsafe_allow_html=True,
                )

                with st.expander("✏️ Sửa thông tin hạng mục / Xóa", expanded=False):
                    with st.form(f"edit_cat_{selected_cat['sync_id']}"):
                        ec1, ec2 = st.columns([2, 1])
                        e_name = ec1.text_input("Tên hạng mục", value=selected_cat["name"])
                        e_group = ec2.text_input("Nhóm", value=selected_cat["group_name"])
                        e_note = st.text_input("Ghi chú", value=selected_cat["note"])
                        e_imp = st.checkbox("★ Quan trọng", value=selected_cat["is_important"])
                        if st.form_submit_button("Lưu cập nhật", type="primary"):
                            if not e_name.strip():
                                st.warning("Tên hạng mục không được để trống.")
                            else:
                                client.upsert_rows("item_codes", [{
                                    "sync_id": selected_cat["sync_id"],
                                    "code": e_name.strip(),
                                    "group_name": e_group.strip() or DEFAULT_GROUP_NAME,
                                    "note": e_note.strip(),
                                    "is_important": 1 if e_imp else 0,
                                    "created_at": selected_cat["created_at"],
                                    "updated_at": utc_now_iso(),
                                    "deleted_at": None,
                                }])
                                load_cloud_data(client, force=True)
                                st.success("Đã cập nhật hạng mục.")
                                st.rerun()

                    confirm_del = st.checkbox("Xác nhận đưa hạng mục này vào Thùng rác", key=f"cfm_del_{selected_cat['sync_id']}")
                    if st.button("🗑️ Xóa hạng mục", disabled=not confirm_del, key=f"del_cat_{selected_cat['sync_id']}"):
                        now_iso = utc_now_iso()
                        client.upsert_rows("item_codes", [{
                            "sync_id": selected_cat["sync_id"],
                            "code": selected_cat["name"],
                            "group_name": selected_cat["group_name"],
                            "note": selected_cat["note"],
                            "is_important": 1 if selected_cat["is_important"] else 0,
                            "created_at": selected_cat["created_at"],
                            "updated_at": now_iso,
                            "deleted_at": now_iso,
                        }])
                        del_tasks = [
                            {**t, "updated_at": now_iso, "deleted_at": now_iso}
                            for t in selected_cat["tasks"]
                        ]
                        if del_tasks:
                            client.upsert_rows("tasks", [
                                {
                                    "sync_id": t["sync_id"],
                                    "category_sync_id": selected_cat["sync_id"],
                                    "title": t.get("title") or "",
                                    "progress": t.get("progress") or "",
                                    "due_date": t.get("due_date") or today.isoformat(),
                                    "remind_days": int(t.get("remind_days") or 1),
                                    "repeat_type": t.get("repeat_type") or "Không lặp",
                                    "is_done": int(t.get("is_done") or 0),
                                    "created_at": t.get("created_at") or "",
                                    "updated_at": now_iso,
                                    "deleted_at": now_iso,
                                }
                                for t in del_tasks
                            ])
                        st.session_state.pop("selected_cat_sid", None)
                        load_cloud_data(client, force=True)
                        st.rerun()

                # Form thêm nội dung mới (Nội dung & Tiến độ hiện tại nằm cạnh nhau)
                with st.form(f"add_task_{selected_cat['sync_id']}", clear_on_submit=True):
                    st.markdown("**➕ Thêm nội dung mới**")
                    tcol1, tcol2 = st.columns([3, 2])
                    t_title = tcol1.text_area("Nội dung cần thêm *", height=80)
                    t_prog = tcol2.text_area("Tiến độ hiện tại", height=80, placeholder="VD: đang chờ mua vật tư...")
                    m1, m2, m3, m4 = st.columns([1.3, 1, 1.2, 1.2])
                    t_due = m1.date_input("Kỳ hạn", value=today)
                    t_rem = m2.number_input("Nhắc trước (ngày)", min_value=0, value=1, step=1)
                    t_rep = m3.selectbox("Lặp lại", REPEAT_OPTIONS)
                    add_sub = m4.form_submit_button("+ Thêm nội dung", type="primary", use_container_width=True)
                    if add_sub:
                        if not t_title.strip():
                            st.warning("Nội dung không được để trống.")
                        else:
                            client.upsert_rows("tasks", [{
                                "sync_id": str(uuid.uuid4()),
                                "category_sync_id": selected_cat["sync_id"],
                                "title": t_title.strip(),
                                "progress": t_prog.strip(),
                                "due_date": t_due.isoformat(),
                                "remind_days": int(t_rem),
                                "repeat_type": t_rep,
                                "is_done": 0,
                                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "updated_at": utc_now_iso(),
                                "deleted_at": None,
                            }])
                            load_cloud_data(client, force=True)
                            st.rerun()

                # Danh sách nội dung
                show_tasks = []
                for t in selected_cat["tasks"]:
                    is_done_t = int(t.get("is_done") or 0) == 1
                    if hide_done and is_done_t:
                        continue
                    if use_date_filter:
                        td = parse_iso_date(t.get("due_date"))
                        if not td or not (d_from <= td <= d_to) or (not inc_done_date and is_done_t):
                            continue
                    show_tasks.append(t)

                if not show_tasks:
                    st.info("Chưa có nội dung nào phù hợp bộ lọc.")
                else:
                    for idx, t in enumerate(show_tasks, start=1):
                        t_sid = t["sync_id"]
                        is_done_t = int(t.get("is_done") or 0) == 1
                        prog_txt = (t.get("progress") or "").strip()
                        rep_txt = t.get("repeat_type") or "Không lặp"
                        has_alert, _over, _p, days_left, _st = get_task_alert_info(
                            t.get("due_date"), int(t.get("remind_days") or 0), is_done_t, today
                        )

                        with st.container(border=True):
                            hc1, hc2 = st.columns([0.07, 0.93])
                            checked = hc1.checkbox(
                                "Xong",
                                value=is_done_t,
                                key=f"chk_{t_sid}",
                                label_visibility="collapsed",
                            )
                            if checked != is_done_t:
                                now_iso = utc_now_iso()
                                payload = [{
                                    "sync_id": t_sid,
                                    "category_sync_id": selected_cat["sync_id"],
                                    "title": t.get("title") or "",
                                    "progress": prog_txt,
                                    "due_date": t.get("due_date") or today.isoformat(),
                                    "remind_days": int(t.get("remind_days") or 1),
                                    "repeat_type": rep_txt,
                                    "is_done": 1 if checked else 0,
                                    "created_at": t.get("created_at") or "",
                                    "updated_at": now_iso,
                                    "deleted_at": None,
                                }]
                                if checked and not is_done_t and rep_txt in ("Hằng ngày", "Hằng tuần", "Hằng tháng"):
                                    cur_due = parse_iso_date(t.get("due_date")) or today
                                    next_due = compute_next_due_date(cur_due, rep_txt)
                                    payload.append({
                                        "sync_id": str(uuid.uuid4()),
                                        "category_sync_id": selected_cat["sync_id"],
                                        "title": t.get("title") or "",
                                        "progress": "",
                                        "due_date": next_due.isoformat(),
                                        "remind_days": int(t.get("remind_days") or 1),
                                        "repeat_type": rep_txt,
                                        "is_done": 0,
                                        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "updated_at": now_iso,
                                        "deleted_at": None,
                                    })
                                client.upsert_rows("tasks", payload)
                                load_cloud_data(client, force=True)
                                st.rerun()

                            title_html = f"<s style='color:#94A3B8'>{idx}. {t.get('title')}</s>" if is_done_t else f"<b>{idx}. {t.get('title')}</b>"
                            badge = ""
                            if has_alert and days_left is not None:
                                btxt = f"Quá hạn {abs(days_left)} ngày" if days_left < 0 else ("Hạn hôm nay" if days_left == 0 else f"Nhắc: còn {days_left} ngày")
                                badge = f" <span style='color:#DC2626;font-size:12px;font-weight:700;'>[{btxt}]</span>"
                            rep_badge = f" | 🔁 {rep_txt}" if rep_txt != "Không lặp" else ""
                            meta_html = f"<div style='font-size:12px;color:#475569;margin-top:2px;'>Hạn: {format_vn_date(t.get('due_date'))} | Nhắc: {int(t.get('remind_days') or 0)}d{rep_badge}</div>"
                            prog_html = (
                                f"<div style='font-size:13px;color:#0369A1;font-style:italic;margin-top:3px;'>▸ Tiến độ: {prog_txt}</div>"
                                if prog_txt else ""
                            )
                            hc2.markdown(f"{title_html}{badge}{prog_html}{meta_html}", unsafe_allow_html=True)

                            ac1, ac2, ac3 = hc2.columns([1.2, 1.2, 1])
                            with ac1.popover("Tiến độ"):
                                with st.form(f"qp_{t_sid}"):
                                    qp_val = st.text_area("Cập nhật nhanh tiến độ", value=prog_txt, height=80)
                                    if st.form_submit_button("Lưu tiến độ", type="primary"):
                                        client.upsert_rows("tasks", [{
                                            "sync_id": t_sid,
                                            "category_sync_id": selected_cat["sync_id"],
                                            "title": t.get("title") or "",
                                            "progress": qp_val.strip(),
                                            "due_date": t.get("due_date") or today.isoformat(),
                                            "remind_days": int(t.get("remind_days") or 1),
                                            "repeat_type": rep_txt,
                                            "is_done": 1 if is_done_t else 0,
                                            "created_at": t.get("created_at") or "",
                                            "updated_at": utc_now_iso(),
                                            "deleted_at": None,
                                        }])
                                        load_cloud_data(client, force=True)
                                        st.rerun()
                            with ac2.popover("Sửa"):
                                with st.form(f"et_{t_sid}"):
                                    et_title = st.text_area("Nội dung", value=t.get("title") or "")
                                    et_prog = st.text_area("Tiến độ hiện tại", value=prog_txt)
                                    et_due = st.date_input("Kỳ hạn", value=parse_iso_date(t.get("due_date")) or today)
                                    et_rem = st.number_input("Nhắc trước", min_value=0, value=int(t.get("remind_days") or 1))
                                    et_rep = st.selectbox("Lặp lại", REPEAT_OPTIONS, index=REPEAT_OPTIONS.index(rep_txt) if rep_txt in REPEAT_OPTIONS else 0)
                                    if st.form_submit_button("Lưu sửa đổi", type="primary"):
                                        client.upsert_rows("tasks", [{
                                            "sync_id": t_sid,
                                            "category_sync_id": selected_cat["sync_id"],
                                            "title": et_title.strip(),
                                            "progress": et_prog.strip(),
                                            "due_date": et_due.isoformat(),
                                            "remind_days": int(et_rem),
                                            "repeat_type": et_rep,
                                            "is_done": 1 if is_done_t else 0,
                                            "created_at": t.get("created_at") or "",
                                            "updated_at": utc_now_iso(),
                                            "deleted_at": None,
                                        }])
                                        load_cloud_data(client, force=True)
                                        st.rerun()
                            if ac3.button("Xóa", key=f"dt_{t_sid}"):
                                now_iso = utc_now_iso()
                                client.upsert_rows("tasks", [{
                                    "sync_id": t_sid,
                                    "category_sync_id": selected_cat["sync_id"],
                                    "title": t.get("title") or "",
                                    "progress": prog_txt,
                                    "due_date": t.get("due_date") or today.isoformat(),
                                    "remind_days": int(t.get("remind_days") or 1),
                                    "repeat_type": rep_txt,
                                    "is_done": 1 if is_done_t else 0,
                                    "created_at": t.get("created_at") or "",
                                    "updated_at": now_iso,
                                    "deleted_at": now_iso,
                                }])
                                load_cloud_data(client, force=True)
                                st.rerun()

    # ==================== TAB 2: NHẮC NHỞ ====================
    with tab_alerts:
        alerts = []
        for c in all_summaries:
            for t in c["tasks"]:
                has_a, _over, prio, dl, st_txt = get_task_alert_info(
                    t.get("due_date"), int(t.get("remind_days") or 0), int(t.get("is_done") or 0) == 1, today
                )
                if has_a:
                    alerts.append({
                        "priority": prio,
                        "days_left": dl,
                        "cat_sid": c["sync_id"],
                        "Nhóm": c["group_name"],
                        "Hạng mục": ("★ " if c["is_important"] else "") + c["name"],
                        "Nội dung": t.get("title") or "",
                        "Tiến độ": t.get("progress") or "",
                        "Kỳ hạn": format_vn_date(t.get("due_date")),
                        "Trạng thái": st_txt,
                    })
        alerts.sort(key=lambda x: (x["priority"], x["days_left"], x["Hạng mục"]))
        if not alerts:
            st.success("Không có nội dung nào đang tới hạn nhắc hoặc quá hạn.")
        else:
            st.dataframe(
                [{k: v for k, v in a.items() if k not in ("priority", "days_left", "cat_sid")} for a in alerts],
                use_container_width=True,
                hide_index=True,
            )

    # ==================== TAB 3: XUẤT EXCEL & THÙNG RÁC ====================
    with tab_export:
        st.markdown("### 📥 Xuất Excel chuẩn khổ A4")
        ec1, ec2 = st.columns(2)
        with ec1:
            st.download_button(
                "1. Tải danh sách hạng mục (A4 ngang)",
                data=make_categories_excel(visible_cats),
                file_name=f"Danh_sach_hang_muc_A4_{today.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=not visible_cats,
            )
        with ec2:
            chosen_names = st.multiselect(
                "Chọn hạng mục để xuất tổng hợp (kèm Tiến độ nội dung)",
                options=[c["sync_id"] for c in all_summaries],
                default=[c["sync_id"] for c in visible_cats],
                format_func=lambda sid: next((f"[{c['group_name']}] {c['name']}" for c in all_summaries if c["sync_id"] == sid), sid),
            )
            chosen_list = [c for c in all_summaries if c["sync_id"] in set(chosen_names)]
            st.download_button(
                "2. Tải tổng hợp nội dung các hạng mục đã chọn (A4 dọc)",
                data=make_merged_excel(chosen_list) if chosen_list else b"",
                file_name=f"Tong_hop_hang_muc_A4_{today.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=not chosen_list,
            )

        st.divider()
        st.markdown("### ♻️ Thùng rác (Khôi phục dữ liệu đã xóa)")
        del_cats = [c for c in cats_raw if is_deleted(c) and c.get("sync_id")]
        del_tasks = [t for t in tasks_raw if is_deleted(t) and t.get("sync_id")]

        if not del_cats and not del_tasks:
            st.info("Thùng rác đang trống.")
        else:
            if del_cats:
                st.markdown("**Hạng mục đã xóa:**")
                for c in del_cats:
                    rc1, rc2 = st.columns([4, 1])
                    rc1.write(f"• **[{c.get('group_name') or DEFAULT_GROUP_NAME}] {c.get('code')}** (xóa lúc: {c.get('deleted_at')})")
                    if rc2.button("Khôi phục", key=f"rc_{c['sync_id']}"):
                        client.upsert_rows("item_codes", [{
                            "sync_id": c["sync_id"],
                            "code": c.get("code") or "Hạng mục",
                            "group_name": c.get("group_name") or DEFAULT_GROUP_NAME,
                            "note": c.get("note") or "",
                            "is_important": int(c.get("is_important") or 0),
                            "created_at": c.get("created_at") or "",
                            "updated_at": utc_now_iso(),
                            "deleted_at": None,
                        }])
                        load_cloud_data(client, force=True)
                        st.rerun()
            if del_tasks:
                st.markdown("**Nội dung đã xóa:**")
                for t in del_tasks:
                    rt1, rt2 = st.columns([4, 1])
                    rt1.write(f"• {t.get('title')} (hạn: {format_vn_date(t.get('due_date'))})")
                    if rt2.button("Khôi phục", key=f"rt_{t['sync_id']}"):
                        client.upsert_rows("tasks", [{
                            "sync_id": t["sync_id"],
                            "category_sync_id": t.get("category_sync_id"),
                            "title": t.get("title") or "",
                            "progress": t.get("progress") or "",
                            "due_date": t.get("due_date") or today.isoformat(),
                            "remind_days": int(t.get("remind_days") or 1),
                            "repeat_type": t.get("repeat_type") or "Không lặp",
                            "is_done": int(t.get("is_done") or 0),
                            "created_at": t.get("created_at") or "",
                            "updated_at": utc_now_iso(),
                            "deleted_at": None,
                        }])
                        load_cloud_data(client, force=True)
                        st.rerun()


if __name__ == "__main__":
    main()

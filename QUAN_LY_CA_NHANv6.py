from datetime import date, datetime, timedelta, timezone
import json
import os
import shutil
import sqlite3
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import urllib.error
import urllib.parse
import urllib.request

try:
  import openpyxl
  from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
  from openpyxl.utils import get_column_letter

  HAS_OPENPYXL = True
except ImportError:
  HAS_OPENPYXL = False

try:
  from PIL import Image, ImageTk

  HAS_PIL = True
except ImportError:
  HAS_PIL = False


DB_FILENAME = "quan_ly_ca_nhan.db"
CONFIG_FILENAME = "quan_ly_ca_nhan_config.json"
BACKUP_DIRNAME = "backups"
MAX_AUTO_BACKUPS = 5
DEFAULT_GROUP_NAME = "Chung"

IMAGE_EXTS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".bmp",
    ".gif",
}

REPEAT_OPTIONS = [
    "Không lặp",
    "Hằng ngày",
    "Hằng tuần",
    "Hằng tháng",
]

import uuid

WEEKDAY_VN_SHORT = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "CN"]


def utc_now_iso() -> str:
  return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def format_vn_datetime_with_weekday(now: datetime) -> str:
  wd = WEEKDAY_VN_SHORT[now.weekday()]
  return f"{wd}, {now.strftime('%d/%m/%Y')}  |  {now.strftime('%H:%M:%S')}"


class SupabaseSyncClient:
  """Client gọi Supabase REST API dùng anon key + x-app-key nhẹ cho đồng bộ Web."""

  def __init__(self, url: str, anon_key: str, app_key: str):
    self.url = (url or "").strip().rstrip("/")
    self.anon_key = (anon_key or "").strip()
    self.app_key = app_key or ""

  def enabled(self) -> bool:
    return bool(self.url and self.anon_key and self.app_key)

  def _headers(self, upsert: bool = False):
    h = {
        "apikey": self.anon_key,
        "x-app-key": self.app_key,
        "Content-Type": "application/json",
    }
    if str(self.anon_key).startswith("eyJ"):
        h["Authorization"] = f"Bearer {self.anon_key}"
    if upsert:
        h["Prefer"] = "resolution=merge-duplicates,return=minimal"
    return h


  def _read_http_error(self, exc: urllib.error.HTTPError) -> str:
    try:
      body = exc.read().decode("utf-8", errors="replace").strip()
    except Exception:
      body = ""
    return f"HTTP {exc.code}: {body or exc.reason}"

  def fetch_rows(self, table: str):
    endpoint = f"{self.url}/rest/v1/{table}?select=*"
    req = urllib.request.Request(endpoint, headers=self._headers(False))
    try:
      with urllib.request.urlopen(req, timeout=15) as resp:
        return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
      raise RuntimeError(self._read_http_error(exc)) from exc

  def upsert_rows(self, table: str, rows: list, batch_size: int = 200):
    if not rows:
      return
    endpoint = f"{self.url}/rest/v1/{table}?on_conflict=sync_id"
    for i in range(0, len(rows), batch_size):
      batch = rows[i : i + batch_size]
      payload = json.dumps(batch, ensure_ascii=False).encode("utf-8")
      req = urllib.request.Request(
          endpoint, data=payload, method="POST", headers=self._headers(True)
      )
      try:
        with urllib.request.urlopen(req, timeout=20) as resp:
          resp.read()
      except urllib.error.HTTPError as exc:
        raise RuntimeError(self._read_http_error(exc)) from exc


def get_base_dir():
  """Lấy thư mục chạy ứng dụng (hỗ trợ cả khi chạy .py lẫn đóng gói .exe)."""
  if getattr(sys, "frozen", False):
    return os.path.dirname(os.path.abspath(sys.executable))
  return os.path.dirname(os.path.abspath(__file__))


def resource_path(relative_path):
  """Lấy đường dẫn tài nguyên bên trong gói .exe (như file .ico) hoặc khi chạy .py."""
  base_path = getattr(
      sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))
  )
  return os.path.join(base_path, relative_path)


def clamp(val, low, high):
  return max(low, min(high, val))


def is_image_file(file_path: str) -> bool:
  ext = os.path.splitext(file_path or "")[1].lower()
  return ext in IMAGE_EXTS


def weather_code_to_vn(code: int) -> str:
  if code == 0:
    return "Trời quang"
  if code in (1, 2):
    return "Ít mây"
  if code == 3:
    return "Nhiều mây"
  if code in (45, 48):
    return "Sương mù"
  if code in (51, 53, 55, 56, 57):
    return "Mưa phùn"
  if code in (61, 63, 65, 80, 81, 82):
    return "Có mưa"
  if code in (66, 67, 71, 73, 75, 77, 85, 86):
    return "Mưa tuyết"
  if code in (95, 96, 99):
    return "Dông"
  return "Thời tiết"


def fetch_current_weather_open_meteo(
    place_query: str = "Ho Chi Minh City",
    lat: float = 10.8231,
    lon: float = 106.6297,
):
  """Lấy nhiệt độ & trạng thái thời tiết hiện tại qua Open-Meteo (trả về dict hoặc None)."""
  use_lat, use_lon = lat, lon
  place_label = place_query.strip() or "TP.HCM"

  if place_query.strip():
    try:
      geo_url = (
          "https://geocoding-api.open-meteo.com/v1/search?name="
          + urllib.parse.quote(place_query.strip())
          + "&count=1&language=vi&format=json"
      )
      req = urllib.request.Request(geo_url, headers={"User-Agent": "Mozilla/5.0"})
      with urllib.request.urlopen(req, timeout=4) as resp:
        geo_data = json.loads(resp.read().decode("utf-8"))
        results = geo_data.get("results") or []
        if results:
          use_lat = float(results[0]["latitude"])
          use_lon = float(results[0]["longitude"])
          place_label = results[0].get("name") or place_label
    except Exception:
      pass

  try:
    w_url = (
        f"https://api.open-meteo.com/v1/forecast?latitude={use_lat}&longitude={use_lon}"
        "&current=temperature_2m,weather_code&timezone=auto"
    )
    req = urllib.request.Request(w_url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=4) as resp:
      w_data = json.loads(resp.read().decode("utf-8"))
      cur = w_data.get("current") or {}
      temp = cur.get("temperature_2m")
      w_code = cur.get("weather_code", 0)
      if temp is not None:
        temp_val = float(temp)
        desc = weather_code_to_vn(int(w_code))
        return {
            "temp_c": round(temp_val, 1),
            "desc": desc,
            "place": place_label,
            "summary": f"{round(temp_val, 1)}°C • {desc}",
            "updated_at": datetime.now().strftime("%H:%M"),
        }
  except Exception:
    pass
  return None


def add_months_safe(d: date, months: int = 1) -> date:
  """Cộng thêm số tháng an toàn (tự kẹp ngày cuối tháng như 31/01 -> 28 hoặc 29/02)."""
  total_months = (d.year * 12 + (d.month - 1)) + months
  year = total_months // 12
  month = (total_months % 12) + 1
  if month == 12:
    next_first = date(year + 1, 1, 1)
  else:
    next_first = date(year, month + 1, 1)
  last_day = (next_first - timedelta(days=1)).day
  day = min(d.day, last_day)
  return date(year, month, day)


def compute_next_due_date(current_due: date, repeat_type: str) -> date:
  if repeat_type == "Hằng ngày":
    return current_due + timedelta(days=1)
  if repeat_type == "Hằng tuần":
    return current_due + timedelta(days=7)
  if repeat_type == "Hằng tháng":
    return add_months_safe(current_due, 1)
  return current_due


# Bảng 11 mốc màu theo từng 10% từ Xanh lá cây (0%) -> Vàng (100%)
PALETTE_BY_10_PCT = [
    "#16A34A",  # 0%   - Xanh lá cây đậm rõ nét
    "#28B44B",  # 10%  - Xanh lá cây tươi
    "#44C144",  # 20%  - Xanh lá mạ
    "#64C83B",  # 30%  - Xanh nõn chuối
    "#86CE32",  # 40%  - Xanh vàng nhạt
    "#A8D22B",  # 50%  - Vàng chanh xanh
    "#C4D425",  # 60%  - Vàng chanh
    "#DACF21",  # 70%  - Vàng sáng
    "#ECC41D",  # 80%  - Vàng nghệ nhạt
    "#F6B91B",  # 90%  - Vàng cam nhẹ
    "#FACC15",  # 100% - Vàng tươi
]


def pct_to_green_yellow_hex(pct: float) -> str:
  """Trả về màu theo từng bậc 10% dọc dải Xanh lá cây (0%) -> Vàng (100%)."""
  clamped = clamp(pct, 0.0, 100.0)
  bucket_idx = int(round(clamped / 10.0))
  bucket_idx = clamp(bucket_idx, 0, len(PALETTE_BY_10_PCT) - 1)
  return PALETTE_BY_10_PCT[bucket_idx]


def parse_iso_date(date_str: str):
  """Chuyển chuỗi YYYY-MM-DD thành datetime.date, trả về None nếu không hợp lệ."""
  if not date_str:
    return None
  try:
    return datetime.strptime(date_str.strip(), "%Y-%m-%d").date()
  except ValueError:
    return None


def parse_vn_date(date_str: str):
  """Chuyển chuỗi DD/MM/YYYY (hoặc D/M/YYYY) thành datetime.date."""
  if not date_str:
    return None
  s = date_str.strip().replace("-", "/")
  parts = s.split("/")
  if len(parts) != 3:
    return None
  try:
    day = int(parts[0])
    month = int(parts[1])
    year = int(parts[2])
    if year < 100:
      year += 2000
    return date(year, month, day)
  except ValueError:
    return None


def format_vn_date(iso_str: str) -> str:
  """Định dạng chuỗi YYYY-MM-DD sang DD/MM/YYYY để hiển thị theo chuẩn Việt Nam."""
  d = parse_iso_date(iso_str)
  if d is None:
    return iso_str or ""
  return d.strftime("%d/%m/%Y")


def get_task_alert_info(
    due_date_str: str, remind_days: int, is_done: bool, today: date
):
  """Trả về (has_alert, is_overdue, priority, days_left, status_text) cho 1 công việc."""
  if is_done:
    return (False, False, 99, None, "Đã hoàn thành")
  due_d = parse_iso_date(due_date_str)
  if due_d is None:
    return (False, False, 99, None, "Chưa hoàn thành")
  days_left = (due_d - today).days
  r_days = int(remind_days)
  if days_left < 0:
    return (
        True,
        True,
        0,
        days_left,
        f"Quá hạn {abs(days_left)} ngày",
    )
  if days_left == 0:
    return (True, False, 1, 0, "Hết hạn hôm nay")
  if days_left <= r_days:
    return (
        True,
        False,
        2,
        days_left,
        f"Còn {days_left} ngày (nhắc trước {r_days} ngày)",
    )
  return (False, False, 10, days_left, "Chưa hoàn thành")


class TooltipPopup:
  """Popup chú thích nổi khi rê chuột qua dòng hạng mục hoặc phần bị cắt gọn."""

  def __init__(self, root: tk.Tk):
    self.root = root
    self.tw = None

  def show(self, text: str, x_root: int, y_root: int):
    if not text:
      self.hide()
      return
    if self.tw is None or not self.tw.winfo_exists():
      self.tw = tk.Toplevel(self.root)
      self.tw.wm_overrideredirect(True)
      self.tw.attributes("-topmost", True)
      lbl = tk.Label(
          self.tw,
          text=text,
          font=("Segoe UI", 9),
          bg="#0F172A",
          fg="#F8FAFC",
          justify="left",
          wraplength=420,
          padx=8,
          pady=5,
          relief="solid",
          borderwidth=1,
      )
      lbl.pack()
    else:
      for child in self.tw.winfo_children():
        if isinstance(child, tk.Label):
          child.config(text=text)
    self.tw.wm_geometry(f"+{x_root + 14}+{y_root + 14}")

  def hide(self):
    if self.tw is not None and self.tw.winfo_exists():
      self.tw.destroy()
    self.tw = None


class DatePickerDialog(tk.Toplevel):
  """Cửa sổ lịch chọn ngày nhanh (d/m/y) kèm nút tắt."""

  MONTH_NAMES = [
      "",
      "Tháng 1",
      "Tháng 2",
      "Tháng 3",
      "Tháng 4",
      "Tháng 5",
      "Tháng 6",
      "Tháng 7",
      "Tháng 8",
      "Tháng 9",
      "Tháng 10",
      "Tháng 11",
      "Tháng 12",
  ]
  WEEKDAYS = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]

  def __init__(
      self,
      parent,
      target_var: tk.StringVar,
      anchor_widget: tk.Widget,
      on_picked=None,
  ):
    super().__init__(parent)
    self.target_var = target_var
    self.on_picked = on_picked
    self.title("Chọn ngày")
    self.transient(parent)
    self.grab_set()
    self.resizable(False, False)

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        self.iconbitmap(icon_path)
      except tk.TclError:
        pass

    init_d = (
        parse_vn_date(target_var.get())
        or parse_iso_date(target_var.get())
        or date.today()
    )
    self.cur_year = init_d.year
    self.cur_month = init_d.month
    self.selected_date = init_d

    quick_bar = tk.Frame(self, bg="#F1F5F9", padx=8, pady=6)
    quick_bar.pack(fill="x")
    today = date.today()
    for label, d_val in [
        ("Hôm nay", today),
        ("Ngày mai", today + timedelta(days=1)),
        ("+3 ngày", today + timedelta(days=3)),
        ("+7 ngày", today + timedelta(days=7)),
    ]:
      tk.Button(
          quick_bar,
          text=label,
          font=("Segoe UI", 8, "bold"),
          bg="#E2E8F0",
          fg="#0F172A",
          padx=6,
          pady=2,
          command=lambda dt=d_val: self._choose_date(dt),
      ).pack(side="left", padx=2)

    nav_bar = tk.Frame(self, bg="#FFFFFF", padx=8, pady=6)
    nav_bar.pack(fill="x")

    tk.Button(
        nav_bar,
        text="◀",
        font=("Segoe UI", 9, "bold"),
        width=3,
        command=self._prev_month,
    ).pack(side="left")

    self.lbl_month_year = tk.Label(
        nav_bar,
        text="",
        font=("Segoe UI", 10, "bold"),
        bg="#FFFFFF",
        fg="#0F172A",
    )
    self.lbl_month_year.pack(side="left", expand=True)

    tk.Button(
        nav_bar,
        text="▶",
        font=("Segoe UI", 9, "bold"),
        width=3,
        command=self._next_month,
    ).pack(side="right")

    self.grid_frame = tk.Frame(self, bg="#FFFFFF", padx=8, pady=4)
    self.grid_frame.pack(fill="both", expand=True)

    for col_i, wd in enumerate(self.WEEKDAYS):
      fg = "#DC2626" if col_i == 6 else "#475569"
      tk.Label(
          self.grid_frame,
          text=wd,
          font=("Segoe UI", 9, "bold"),
          bg="#FFFFFF",
          fg=fg,
          width=4,
      ).grid(row=0, column=col_i, pady=(0, 4))

    self._render_calendar()

    try:
      ax = anchor_widget.winfo_rootx()
      ay = anchor_widget.winfo_rooty() + anchor_widget.winfo_height() + 4
      self.geometry(f"+{ax}+{ay}")
    except tk.TclError:
      pass

    self.bind("<Escape>", lambda _e: self.destroy())
    self.wait_window(self)

  def _prev_month(self):
    if self.cur_month == 1:
      self.cur_month = 12
      self.cur_year -= 1
    else:
      self.cur_month -= 1
    self._render_calendar()

  def _next_month(self):
    if self.cur_month == 12:
      self.cur_month = 1
      self.cur_year += 1
    else:
      self.cur_month += 1
    self._render_calendar()

  def _render_calendar(self):
    for w in self.grid_frame.winfo_children():
      info = w.grid_info()
      if int(info.get("row", 0)) >= 1:
        w.destroy()

    self.lbl_month_year.config(
        text=f"{self.MONTH_NAMES[self.cur_month]} / {self.cur_year}"
    )

    first_day = date(self.cur_year, self.cur_month, 1)
    start_weekday = first_day.weekday()

    if self.cur_month == 12:
      next_first = date(self.cur_year + 1, 1, 1)
    else:
      next_first = date(self.cur_year, self.cur_month + 1, 1)
    days_in_month = (next_first - timedelta(days=1)).day

    today = date.today()
    row_idx = 1
    col_idx = start_weekday

    for day_num in range(1, days_in_month + 1):
      dt = date(self.cur_year, self.cur_month, day_num)
      bg = "#F8FAFC"
      fg = "#DC2626" if col_idx == 6 else "#0F172A"
      font_w = "normal"

      if dt == today:
        bg = "#DBEAFE"
        fg = "#1D4ED8"
        font_w = "bold"
      if dt == self.selected_date:
        bg = "#2563EB"
        fg = "#FFFFFF"
        font_w = "bold"

      btn = tk.Button(
          self.grid_frame,
          text=str(day_num),
          font=("Segoe UI", 9, font_w),
          bg=bg,
          fg=fg,
          width=4,
          relief="flat",
          command=lambda d_pick=dt: self._choose_date(d_pick),
      )
      btn.grid(row=row_idx, column=col_idx, padx=2, pady=2)

      col_idx += 1
      if col_idx > 6:
        col_idx = 0
        row_idx += 1

  def _choose_date(self, dt: date):
    self.target_var.set(dt.strftime("%d/%m/%Y"))
    self.destroy()
    if callable(self.on_picked):
      self.on_picked(dt)


class ImagePreviewDialog(tk.Toplevel):
  """Cửa sổ xem hình ảnh trực tiếp trong ứng dụng với phóng to / thu nhỏ / kéo rê."""

  def __init__(self, parent, file_path: str):
    super().__init__(parent)
    self.file_path = file_path
    self.title(f"Xem ảnh: {os.path.basename(file_path)}")
    self.geometry("880x640")
    self.transient(parent)

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        self.iconbitmap(icon_path)
      except tk.TclError:
        pass

    self._orig_pil_img = None
    self._tk_img = None
    self._zoom_mode = "fit"  # "fit" hoặc "manual"
    self._zoom_scale = 1.0
    self._pan_x = 0
    self._pan_y = 0
    self._drag_start = None

    top_bar = tk.Frame(self, bg="#1E293B", padx=10, pady=6)
    top_bar.pack(fill="x")

    tk.Label(
        top_bar,
        text=os.path.basename(file_path),
        font=("Segoe UI", 9, "bold"),
        bg="#1E293B",
        fg="#E2E8F0",
    ).pack(side="left", anchor="w")

    tk.Button(
        top_bar,
        text="Mở bằng app mặc định",
        font=("Segoe UI", 8, "bold"),
        bg="#2563EB",
        fg="white",
        padx=8,
        pady=2,
        command=self._open_external,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="Vừa khung",
        font=("Segoe UI", 8, "bold"),
        bg="#475569",
        fg="white",
        padx=8,
        pady=2,
        command=self._fit_window,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="100%",
        font=("Segoe UI", 8, "bold"),
        bg="#475569",
        fg="white",
        padx=8,
        pady=2,
        command=self._actual_size,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="+",
        font=("Segoe UI", 9, "bold"),
        bg="#334155",
        fg="white",
        width=3,
        pady=1,
        command=self._zoom_in,
    ).pack(side="right", padx=(6, 0))

    self.lbl_zoom_pct = tk.Label(
        top_bar,
        text="Fit",
        font=("Segoe UI", 9, "bold"),
        bg="#0F172A",
        fg="#F8FAFC",
        width=7,
        pady=2,
    )
    self.lbl_zoom_pct.pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="−",
        font=("Segoe UI", 9, "bold"),
        bg="#334155",
        fg="white",
        width=3,
        pady=1,
        command=self._zoom_out,
    ).pack(side="right", padx=(6, 0))

    self.canvas = tk.Canvas(
        self, bg="#0F172A", highlightthickness=0, cursor="fleur"
    )
    self.canvas.pack(fill="both", expand=True)

    self.canvas.bind("<Configure>", self._on_canvas_configure)
    self.canvas.bind("<MouseWheel>", self._on_mousewheel_zoom)
    self.canvas.bind("<ButtonPress-1>", self._on_drag_start)
    self.canvas.bind("<B1-Motion>", self._on_drag_move)
    self.canvas.bind("<Double-Button-1>", lambda _e: self._toggle_zoom_100_fit())

    if HAS_PIL:
      try:
        self._orig_pil_img = Image.open(file_path)
      except Exception as exc:
        messagebox.showerror(
            "Không thể đọc ảnh",
            f"Lỗi khi mở ảnh:\n{exc}",
            parent=self,
        )
    else:
      self.canvas.create_text(
          440,
          300,
          text=(
              "Chưa cài thư viện Pillow để xem ảnh trực tiếp trong app.\n"
              "Bấm 'Mở bằng app mặc định' ở góc trên bên phải để xem ảnh."
          ),
          font=("Segoe UI", 10, "bold"),
          fill="#F8FAFC",
          justify="center",
      )

  def _open_external(self):
    try:
      if sys.platform.startswith("win"):
        os.startfile(self.file_path)
    except OSError as exc:
      messagebox.showerror("Lỗi mở file", str(exc), parent=self)

  def _compute_fit_scale(self) -> float:
    if self._orig_pil_img is None:
      return 1.0
    cw = max(self.canvas.winfo_width(), 100)
    ch = max(self.canvas.winfo_height(), 100)
    iw, ih = self._orig_pil_img.size
    if iw <= 0 or ih <= 0:
      return 1.0
    scale = min((cw - 24) / iw, (ch - 24) / ih, 1.0)
    return clamp(scale, 0.1, 5.0)

  def _on_canvas_configure(self, _event):
    if self._zoom_mode == "fit":
      self._zoom_scale = self._compute_fit_scale()
    self._render_image()

  def _fit_window(self):
    self._zoom_mode = "fit"
    self._zoom_scale = self._compute_fit_scale()
    self._pan_x = 0
    self._pan_y = 0
    self._render_image()

  def _actual_size(self):
    self._zoom_mode = "manual"
    self._zoom_scale = 1.0
    self._pan_x = 0
    self._pan_y = 0
    self._render_image()

  def _toggle_zoom_100_fit(self):
    if self._zoom_mode == "fit":
      self._actual_size()
    else:
      self._fit_window()

  def _set_manual_zoom(self, new_scale: float):
    if self._orig_pil_img is None:
      return
    self._zoom_mode = "manual"
    self._zoom_scale = clamp(new_scale, 0.1, 5.0)
    self._render_image()

  def _zoom_in(self):
    cur = (
        self._compute_fit_scale()
        if self._zoom_mode == "fit"
        else self._zoom_scale
    )
    self._set_manual_zoom(cur * 1.2)

  def _zoom_out(self):
    cur = (
        self._compute_fit_scale()
        if self._zoom_mode == "fit"
        else self._zoom_scale
    )
    self._set_manual_zoom(cur / 1.2)

  def _on_mousewheel_zoom(self, event):
    if self._orig_pil_img is None:
      return
    cur = (
        self._compute_fit_scale()
        if self._zoom_mode == "fit"
        else self._zoom_scale
    )
    factor = 1.15 if event.delta > 0 else (1.0 / 1.15)
    self._set_manual_zoom(cur * factor)
    return "break"

  def _on_drag_start(self, event):
    self._drag_start = (event.x, event.y)

  def _on_drag_move(self, event):
    if self._drag_start is None:
      return
    dx = event.x - self._drag_start[0]
    dy = event.y - self._drag_start[1]
    self._pan_x += dx
    self._pan_y += dy
    self._drag_start = (event.x, event.y)
    self._render_image()

  def _render_image(self):
    if self._orig_pil_img is None:
      return
    cw = max(self.canvas.winfo_width(), 100)
    ch = max(self.canvas.winfo_height(), 100)
    iw, ih = self._orig_pil_img.size

    scale = (
        self._compute_fit_scale()
        if self._zoom_mode == "fit"
        else self._zoom_scale
    )
    nw = max(int(iw * scale), 1)
    nh = max(int(ih * scale), 1)

    resample = (
        Image.Resampling.LANCZOS
        if scale <= 1.2
        else Image.Resampling.BILINEAR
    )
    resized = self._orig_pil_img.resize((nw, nh), resample)
    self._tk_img = ImageTk.PhotoImage(resized)

    pct_label = f"{int(round(scale * 100))}%"
    if self._zoom_mode == "fit":
      pct_label = f"Fit ({pct_label})"
    self.lbl_zoom_pct.config(text=pct_label)

    cx = cw // 2 + self._pan_x
    cy = ch // 2 + self._pan_y

    self.canvas.delete("all")
    self.canvas.create_image(cx, cy, image=self._tk_img, anchor="center")


class CategoryDB:
  """Quản lý cơ sở dữ liệu SQLite cho Nhóm, Hạng mục, Nội dung và File đính kèm."""

  def __init__(self, db_path: str):
    self.conn = sqlite3.connect(db_path)
    self.conn.row_factory = sqlite3.Row
    self.conn.execute("PRAGMA foreign_keys = ON;")
    self._init_tables()

  def _init_tables(self):
    with self.conn:
      self.conn.execute("""
                CREATE TABLE IF NOT EXISTS item_codes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    code TEXT NOT NULL UNIQUE COLLATE NOCASE,
                    group_name TEXT NOT NULL DEFAULT 'Chung',
                    note TEXT DEFAULT '',
                    is_important INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                );
            """)
      self.conn.execute("""
                CREATE TABLE IF NOT EXISTS tasks (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    item_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    due_date TEXT NOT NULL,
                    remind_days INTEGER NOT NULL DEFAULT 1,
                    repeat_type TEXT NOT NULL DEFAULT 'Không lặp',
                    is_done INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL,
                    FOREIGN KEY (item_id) REFERENCES item_codes(id) ON DELETE CASCADE
                );
            """)
      self.conn.execute("""
                CREATE TABLE IF NOT EXISTS attachments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    owner_type TEXT NOT NULL CHECK (owner_type IN ('category', 'task')),
                    owner_id INTEGER NOT NULL,
                    file_path TEXT NOT NULL,
                    file_name TEXT NOT NULL,
                    added_at TEXT NOT NULL
                );
            """)
      self.conn.execute(
          "CREATE INDEX IF NOT EXISTS idx_item_code ON tasks(item_id);"
      )
      self.conn.execute(
          "CREATE INDEX IF NOT EXISTS idx_task_done_due ON tasks(is_done,"
          " due_date);"
      )
      self.conn.execute(
          "CREATE INDEX IF NOT EXISTS idx_attach_owner ON attachments(owner_type,"
          " owner_id);"
      )

      cat_cols = [
          r["name"]
          for r in self.conn.execute("PRAGMA table_info(item_codes);").fetchall()
      ]
      if "group_name" not in cat_cols:
        self.conn.execute(
            "ALTER TABLE item_codes ADD COLUMN group_name TEXT NOT NULL DEFAULT"
            f" '{DEFAULT_GROUP_NAME}';"
        )
      if "is_important" not in cat_cols:
        self.conn.execute(
            "ALTER TABLE item_codes ADD COLUMN is_important INTEGER NOT NULL"
            " DEFAULT 0;"
        )

      task_cols = [
          r["name"]
          for r in self.conn.execute("PRAGMA table_info(tasks);").fetchall()
      ]
      if "repeat_type" not in task_cols:
        self.conn.execute(
            "ALTER TABLE tasks ADD COLUMN repeat_type TEXT NOT NULL DEFAULT"
            " 'Không lặp';"
        )
      if "progress" not in task_cols:
        self.conn.execute(
            "ALTER TABLE tasks ADD COLUMN progress TEXT NOT NULL DEFAULT '';"
        )
      if "category_sync_id" not in task_cols:
        self.conn.execute(
            "ALTER TABLE tasks ADD COLUMN category_sync_id TEXT;"
        )

      for tbl in ("item_codes", "tasks"):
        cols = [
            r["name"]
            for r in self.conn.execute(f"PRAGMA table_info({tbl});").fetchall()
        ]
        if "sync_id" not in cols:
          self.conn.execute(f"ALTER TABLE {tbl} ADD COLUMN sync_id TEXT;")
        if "updated_at" not in cols:
          self.conn.execute(f"ALTER TABLE {tbl} ADD COLUMN updated_at TEXT;")
        if "deleted_at" not in cols:
          self.conn.execute(f"ALTER TABLE {tbl} ADD COLUMN deleted_at TEXT;")
        missing = self.conn.execute(
            f"SELECT id FROM {tbl} WHERE sync_id IS NULL OR sync_id = '';"
        ).fetchall()
        now_iso = utc_now_iso()
        for r in missing:
          self.conn.execute(
              f"UPDATE {tbl} SET sync_id = ?, updated_at = COALESCE(updated_at, ?) WHERE id = ?;",
              (str(uuid.uuid4()), now_iso, r["id"]),
          )
      self.conn.execute(
          "CREATE UNIQUE INDEX IF NOT EXISTS uq_item_codes_sync_id ON item_codes(sync_id);"
      )
      self.conn.execute(
          "CREATE UNIQUE INDEX IF NOT EXISTS uq_tasks_sync_id ON tasks(sync_id);"
      )
      self.conn.execute(
          """
          UPDATE tasks
          SET category_sync_id = (
              SELECT ic.sync_id FROM item_codes ic WHERE ic.id = tasks.item_id
          )
          WHERE (category_sync_id IS NULL OR category_sync_id = '');
          """
      )
      self.conn.execute(
          "CREATE INDEX IF NOT EXISTS idx_tasks_category_sync_id ON tasks(category_sync_id);"
      )

  # ==================== NHÓM HẠNG MỤC ====================

  def get_all_groups(self):
    """Lấy danh sách các nhóm hiện có (luôn có 'Chung' đứng đầu)."""
    rows = self.conn.execute("""
        SELECT DISTINCT TRIM(group_name) AS gname
        FROM item_codes
        WHERE TRIM(COALESCE(group_name, '')) != '' AND COALESCE(deleted_at, '') = '';
        """).fetchall()
    groups_set = {r["gname"] for r in rows if r["gname"]}
    groups_set.add(DEFAULT_GROUP_NAME)
    others = sorted(
        [g for g in groups_set if g.lower() != DEFAULT_GROUP_NAME.lower()],
        key=lambda s: s.lower(),
    )
    return [DEFAULT_GROUP_NAME] + others

  def set_category_group(self, category_id: int, group_name: str):
    g_clean = (group_name or "").strip() or DEFAULT_GROUP_NAME
    with self.conn:
      self.conn.execute(
          "UPDATE item_codes SET group_name = ?, updated_at = ? WHERE id = ?;",
          (g_clean, utc_now_iso(), int(category_id)),
      )

  # ==================== FILE ĐÍNH KÈM (LƯU ĐƯỜNG DẪN GỐC) ====================

  def add_attachment(self, owner_type: str, owner_id: int, file_path: str):
    clean_path = os.path.abspath(file_path.strip())
    if not clean_path or not os.path.exists(clean_path):
      raise ValueError("File được chọn không tồn tại.")
    file_name = os.path.basename(clean_path)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with self.conn:
      cur = self.conn.execute(
          """
          INSERT INTO attachments (owner_type, owner_id, file_path, file_name, added_at)
          VALUES (?, ?, ?, ?, ?);
          """,
          (owner_type, int(owner_id), clean_path, file_name, now_str),
      )
      return cur.lastrowid

  def update_attachment_path(self, attachment_id: int, new_file_path: str):
    clean_path = os.path.abspath(new_file_path.strip())
    if not clean_path or not os.path.exists(clean_path):
      raise ValueError("File mới không tồn tại.")
    file_name = os.path.basename(clean_path)
    with self.conn:
      self.conn.execute(
          "UPDATE attachments SET file_path = ?, file_name = ? WHERE id = ?;",
          (clean_path, file_name, int(attachment_id)),
      )

  def delete_attachment(self, attachment_id: int):
    with self.conn:
      self.conn.execute(
          "DELETE FROM attachments WHERE id = ?;", (int(attachment_id),)
      )

  def get_attachments(self, owner_type: str, owner_id: int):
    return self.conn.execute(
        """
        SELECT id, owner_type, owner_id, file_path, file_name, added_at
        FROM attachments
        WHERE owner_type = ? AND owner_id = ?
        ORDER BY id ASC;
        """,
        (owner_type, int(owner_id)),
    ).fetchall()

  def _get_attachment_counts_map(self):
    rows = self.conn.execute("""
        SELECT owner_type, owner_id, COUNT(*) AS cnt
        FROM attachments
        GROUP BY owner_type, owner_id;
        """).fetchall()
    cat_counts = {}
    task_counts = {}
    for r in rows:
      if r["owner_type"] == "category":
        cat_counts[r["owner_id"]] = int(r["cnt"])
      elif r["owner_type"] == "task":
        task_counts[r["owner_id"]] = int(r["cnt"])
    return cat_counts, task_counts

  # ==================== HẠNG MỤC ====================

  def add_category(
      self,
      name: str,
      group_name: str = DEFAULT_GROUP_NAME,
      note: str = "",
      is_important: bool = False,
  ):
    name_clean = name.strip()
    if not name_clean:
      raise ValueError("Tên hạng mục không được để trống.")
    group_clean = (group_name or "").strip() or DEFAULT_GROUP_NAME
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
      with self.conn:
        cur = self.conn.execute(
            """
            INSERT INTO item_codes (code, group_name, note, is_important, created_at, sync_id, updated_at, deleted_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, NULL);
            """,
            (
                name_clean,
                group_clean,
                note.strip(),
                1 if is_important else 0,
                now_str,
                str(uuid.uuid4()),
                utc_now_iso(),
            ),
        )
        return cur.lastrowid
    except sqlite3.IntegrityError:
      raise ValueError(f"Hạng mục '{name_clean}' đã tồn tại.")

  def update_category_info(
      self,
      category_id: int,
      name: str,
      group_name: str,
      note: str,
      is_important: bool,
  ):
    name_clean = name.strip()
    if not name_clean:
      raise ValueError("Tên hạng mục không được để trống.")
    group_clean = (group_name or "").strip() or DEFAULT_GROUP_NAME
    try:
      with self.conn:
        self.conn.execute(
            """
            UPDATE item_codes
            SET code = ?, group_name = ?, note = ?, is_important = ?, updated_at = ?
            WHERE id = ? AND COALESCE(deleted_at, '') = '';
            """,
            (
                name_clean,
                group_clean,
                note.strip(),
                1 if is_important else 0,
                utc_now_iso(),
                category_id,
            ),
        )
    except sqlite3.IntegrityError:
      raise ValueError(f"Hạng mục '{name_clean}' đã tồn tại.")

  def generate_unique_copy_name(self, base_name: str) -> str:
    clean_base = base_name.strip() or "Hạng mục"
    idx = 1
    while True:
      candidate = f"{clean_base} (Copy {idx})"
      exists = self.conn.execute(
          "SELECT 1 FROM item_codes WHERE code = ? COLLATE NOCASE AND COALESCE(deleted_at, '') = '' LIMIT 1;",
          (candidate,),
      ).fetchone()
      if not exists:
        return candidate
      idx += 1

  def _get_category_sync_id(self, category_id: int) -> str:
    row = self.conn.execute(
        "SELECT sync_id FROM item_codes WHERE id = ?;", (int(category_id),)
    ).fetchone()
    if row and row["sync_id"]:
      return row["sync_id"]
    new_sid = str(uuid.uuid4())
    self.conn.execute(
        "UPDATE item_codes SET sync_id = ?, updated_at = COALESCE(updated_at, ?) WHERE id = ?;",
        (new_sid, utc_now_iso(), int(category_id)),
    )
    return new_sid

  def clone_category_from_snapshot(self, cat_snapshot: dict) -> int:
    new_name = self.generate_unique_copy_name(cat_snapshot["name"])
    group_name = (
        cat_snapshot.get("group_name") or DEFAULT_GROUP_NAME
    ).strip() or DEFAULT_GROUP_NAME
    note = cat_snapshot.get("note", "")
    is_imp = bool(cat_snapshot.get("is_important", False))
    tasks = cat_snapshot.get("tasks", [])
    cat_attachments = cat_snapshot.get("attachments", [])
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    now_iso = utc_now_iso()
    new_cat_sync_id = str(uuid.uuid4())

    with self.conn:
      cur = self.conn.execute(
          """
          INSERT INTO item_codes (code, group_name, note, is_important, created_at, sync_id, updated_at, deleted_at)
          VALUES (?, ?, ?, ?, ?, ?, ?, NULL);
          """,
          (
              new_name,
              group_name,
              note,
              1 if is_imp else 0,
              now_str,
              new_cat_sync_id,
              now_iso,
          ),
      )
      new_cat_id = cur.lastrowid

      for att_path in cat_attachments:
        if att_path:
          self.conn.execute(
              """
              INSERT INTO attachments (owner_type, owner_id, file_path, file_name, added_at)
              VALUES ('category', ?, ?, ?, ?);
              """,
              (new_cat_id, att_path, os.path.basename(att_path), now_str),
          )

      for t in tasks:
        t_cur = self.conn.execute(
            """
            INSERT INTO tasks (item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done, created_at, sync_id, updated_at, deleted_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL);
            """,
            (
                new_cat_id,
                new_cat_sync_id,
                t["title"],
                (t.get("progress") or "").strip(),
                t["due_date"],
                int(t["remind_days"]),
                t.get("repeat_type", "Không lặp"),
                1 if t.get("is_done") else 0,
                now_str,
                str(uuid.uuid4()),
                now_iso,
            ),
        )
        new_task_id = t_cur.lastrowid
        for t_att_path in t.get("attachments", []):
          if t_att_path:
            self.conn.execute(
                """
                INSERT INTO attachments (owner_type, owner_id, file_path, file_name, added_at)
                VALUES ('task', ?, ?, ?, ?);
                """,
                (
                    new_task_id,
                    t_att_path,
                    os.path.basename(t_att_path),
                    now_str,
                ),
            )
    return new_cat_id

  def delete_category(self, category_id: int):
    with self.conn:
      self.conn.execute(
          "DELETE FROM attachments WHERE owner_type = 'category' AND owner_id"
          " = ?;",
          (category_id,),
      )
      self.conn.execute(
          """
          DELETE FROM attachments
          WHERE owner_type = 'task'
            AND owner_id IN (SELECT id FROM tasks WHERE item_id = ?);
          """,
          (category_id,),
      )
      now_iso = utc_now_iso()
      self.conn.execute(
          "UPDATE tasks SET deleted_at = ?, updated_at = ? WHERE item_id = ? AND COALESCE(deleted_at, '') = '';",
          (now_iso, now_iso, category_id),
      )
      self.conn.execute(
          "UPDATE item_codes SET deleted_at = ?, updated_at = ? WHERE id = ?;",
          (now_iso, now_iso, category_id),
      )

  # ==================== NỘI DUNG ====================

  def add_content(
      self,
      category_id: int,
      title: str,
      due_date_str: str,
      remind_days: int,
      repeat_type: str = "Không lặp",
      progress: str = "",
  ):
    title_clean = title.strip()
    if not title_clean:
      raise ValueError("Nội dung không được để trống.")
    d = parse_vn_date(due_date_str) or parse_iso_date(due_date_str)
    if d is None:
      raise ValueError(
          "Kỳ hạn không hợp lệ. Vui lòng nhập theo định dạng ngày/tháng/năm"
          " (ví dụ: 15/12/2026)."
      )
    if remind_days < 0:
      raise ValueError("Số ngày nhắc trước phải là số nguyên >= 0.")
    rep = repeat_type if repeat_type in REPEAT_OPTIONS else "Không lặp"
    progress_clean = (progress or "").strip()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    now_iso = utc_now_iso()
    with self.conn:
      cat_sync_id = self._get_category_sync_id(category_id)
      cur = self.conn.execute(
          """
          INSERT INTO tasks (item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done, created_at, sync_id, updated_at, deleted_at)
          VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?, NULL);
          """,
          (
              category_id,
              cat_sync_id,
              title_clean,
              progress_clean,
              d.strftime("%Y-%m-%d"),
              int(remind_days),
              rep,
              now_str,
              str(uuid.uuid4()),
              now_iso,
          ),
      )
      return cur.lastrowid

  def add_content_from_snapshot(self, category_id: int, task_snapshot: dict):
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    now_iso = utc_now_iso()
    rep = task_snapshot.get("repeat_type", "Không lặp")
    if rep not in REPEAT_OPTIONS:
      rep = "Không lặp"
    with self.conn:
      cat_sync_id = self._get_category_sync_id(category_id)
      cur = self.conn.execute(
          """
          INSERT INTO tasks (item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done, created_at, sync_id, updated_at, deleted_at)
          VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL);
          """,
          (
              category_id,
              cat_sync_id,
              task_snapshot["title"],
              (task_snapshot.get("progress") or "").strip(),
              task_snapshot["due_date"],
              int(task_snapshot["remind_days"]),
              rep,
              1 if task_snapshot.get("is_done") else 0,
              now_str,
              str(uuid.uuid4()),
              now_iso,
          ),
      )
      new_task_id = cur.lastrowid
      for att_path in task_snapshot.get("attachments", []):
        if att_path:
          self.conn.execute(
              """
              INSERT INTO attachments (owner_type, owner_id, file_path, file_name, added_at)
              VALUES ('task', ?, ?, ?, ?);
              """,
              (new_task_id, att_path, os.path.basename(att_path), now_str),
          )
      return new_task_id

  def update_content(
      self,
      content_id: int,
      title: str,
      due_date_str: str,
      remind_days: int,
      repeat_type: str = "Không lặp",
      progress: str = None,
  ):
    title_clean = title.strip()
    if not title_clean:
      raise ValueError("Nội dung không được để trống.")
    d = parse_vn_date(due_date_str) or parse_iso_date(due_date_str)
    if d is None:
      raise ValueError(
          "Kỳ hạn không hợp lệ. Vui lòng nhập theo định dạng ngày/tháng/năm"
          " (ví dụ: 15/12/2026)."
      )
    if remind_days < 0:
      raise ValueError("Số ngày nhắc trước phải là số nguyên >= 0.")
    rep = repeat_type if repeat_type in REPEAT_OPTIONS else "Không lặp"
    now_iso = utc_now_iso()
    with self.conn:
      if progress is None:
        self.conn.execute(
            """
            UPDATE tasks
            SET title = ?, due_date = ?, remind_days = ?, repeat_type = ?, updated_at = ?
            WHERE id = ? AND COALESCE(deleted_at, '') = '';
            """,
            (
                title_clean,
                d.strftime("%Y-%m-%d"),
                int(remind_days),
                rep,
                now_iso,
                content_id,
            ),
        )
      else:
        self.conn.execute(
            """
            UPDATE tasks
            SET title = ?, progress = ?, due_date = ?, remind_days = ?, repeat_type = ?, updated_at = ?
            WHERE id = ? AND COALESCE(deleted_at, '') = '';
            """,
            (
                title_clean,
                progress.strip(),
                d.strftime("%Y-%m-%d"),
                int(remind_days),
                rep,
                now_iso,
                content_id,
            ),
        )

  def update_task_progress(self, content_id: int, progress: str):
    with self.conn:
      self.conn.execute(
          """
          UPDATE tasks
          SET progress = ?, updated_at = ?
          WHERE id = ? AND COALESCE(deleted_at, '') = '';
          """,
          ((progress or "").strip(), utc_now_iso(), int(content_id)),
      )

  def set_content_done(self, content_id: int, is_done: bool):
    row = self.conn.execute(
        """
        SELECT id, item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done
        FROM tasks
        WHERE id = ? AND COALESCE(deleted_at, '') = '';
        """,
        (content_id,),
    ).fetchone()
    if not row:
      return None

    was_done = bool(row["is_done"])
    repeat_type = row["repeat_type"] or "Không lặp"
    created_next_id = None
    now_iso = utc_now_iso()

    with self.conn:
      self.conn.execute(
          "UPDATE tasks SET is_done = ?, updated_at = ? WHERE id = ?;",
          (1 if is_done else 0, now_iso, content_id),
      )
      if is_done and (not was_done) and repeat_type in (
          "Hằng ngày",
          "Hằng tuần",
          "Hằng tháng",
      ):
        cur_due = parse_iso_date(row["due_date"]) or date.today()
        next_due = compute_next_due_date(cur_due, repeat_type)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cat_sync_id = row["category_sync_id"] or self._get_category_sync_id(row["item_id"])
        cur = self.conn.execute(
            """
            INSERT INTO tasks (item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done, created_at, sync_id, updated_at, deleted_at)
            VALUES (?, ?, ?, '', ?, ?, ?, 0, ?, ?, ?, NULL);
            """,
            (
                row["item_id"],
                cat_sync_id,
                row["title"],
                next_due.strftime("%Y-%m-%d"),
                int(row["remind_days"]),
                repeat_type,
                now_str,
                str(uuid.uuid4()),
                now_iso,
            ),
        )
        created_next_id = cur.lastrowid
        old_atts = self.conn.execute(
            "SELECT file_path FROM attachments WHERE owner_type = 'task' AND"
            " owner_id = ?;",
            (content_id,),
        ).fetchall()
        for a in old_atts:
          self.conn.execute(
              """
              INSERT INTO attachments (owner_type, owner_id, file_path, file_name, added_at)
              VALUES ('task', ?, ?, ?, ?);
              """,
              (
                  created_next_id,
                  a["file_path"],
                  os.path.basename(a["file_path"]),
                  now_str,
              ),
          )
    return created_next_id

  def delete_content(self, content_id: int):
    with self.conn:
      self.conn.execute(
          "DELETE FROM attachments WHERE owner_type = 'task' AND owner_id = ?;",
          (content_id,),
      )
      now_iso = utc_now_iso()
      self.conn.execute(
          "UPDATE tasks SET deleted_at = ?, updated_at = ? WHERE id = ?;",
          (now_iso, now_iso, content_id),
      )

  def get_contents_for_category(self, category_id: int):
    cur = self.conn.execute(
        """
            SELECT id, item_id, category_sync_id, sync_id, title, COALESCE(progress, '') AS progress, due_date, remind_days, repeat_type, is_done, created_at, updated_at
            FROM tasks
            WHERE item_id = ? AND COALESCE(deleted_at, '') = ''
            ORDER BY is_done ASC, due_date ASC, id ASC;
            """,
        (category_id,),
    )
    return cur.fetchall()

  def _build_category_summary_dict(
      self,
      cat_row,
      t_list,
      today: date,
      cat_att_count: int = 0,
      date_from: date = None,
      date_to: date = None,
      include_done_in_date_filter: bool = False,
  ):
    total_t = len(t_list)
    done_t = sum(1 for x in t_list if x["is_done"])
    pct = (done_t / total_t * 100.0) if total_t > 0 else 0.0

    alert_cnt = 0
    overdue_cnt = 0
    earliest_pending_due = None
    matched_in_range_cnt = 0

    for x in t_list:
      due_d = parse_iso_date(x["due_date"])
      if due_d is not None and (date_from is not None or date_to is not None):
        in_from = (date_from is None) or (due_d >= date_from)
        in_to = (date_to is None) or (due_d <= date_to)
        done_ok = include_done_in_date_filter or (not x["is_done"])
        if in_from and in_to and done_ok:
          matched_in_range_cnt += 1

      if x["is_done"]:
        continue
      if due_d is not None:
        if earliest_pending_due is None or due_d < earliest_pending_due:
          earliest_pending_due = due_d

        days_left = (due_d - today).days
        if days_left < 0:
          overdue_cnt += 1
          alert_cnt += 1
        elif days_left <= int(x["remind_days"]):
          alert_cnt += 1

    group_val = (
        cat_row["group_name"] if "group_name" in cat_row.keys() else ""
    ) or DEFAULT_GROUP_NAME
    group_val = group_val.strip() or DEFAULT_GROUP_NAME

    return {
        "id": cat_row["id"],
        "name": cat_row["code"],
        "group_name": group_val,
        "note": cat_row["note"] or "",
        "is_important": bool(cat_row["is_important"]),
        "total_items": total_t,
        "done_items": done_t,
        "pct": pct,
        "alert_count": alert_cnt,
        "overdue_count": overdue_cnt,
        "earliest_pending_due": earliest_pending_due,
        "matched_in_range_cnt": matched_in_range_cnt,
        "attachment_count": cat_att_count,
    }

  def get_single_category_summary(self, category_id: int):
    cat_row = self.conn.execute(
        """
        SELECT id, code, group_name, note, is_important
        FROM item_codes
        WHERE id = ? AND COALESCE(deleted_at, '') = '';
        """,
        (category_id,),
    ).fetchone()
    if not cat_row:
      return None
    t_list = self.conn.execute(
        "SELECT id, item_id, due_date, remind_days, is_done FROM tasks WHERE"
        " item_id = ? AND COALESCE(deleted_at, '') = '';",
        (category_id,),
    ).fetchall()
    att_row = self.conn.execute(
        "SELECT COUNT(*) AS cnt FROM attachments WHERE owner_type = 'category'"
        " AND owner_id = ?;",
        (category_id,),
    ).fetchone()
    att_cnt = int(att_row["cnt"]) if att_row else 0
    return self._build_category_summary_dict(
        cat_row, t_list, date.today(), cat_att_count=att_cnt
    )

  def get_categories_summary(
      self,
      search_text: str = "",
      search_mode: str = "category",
      group_filter: str = "Tất cả nhóm",
      only_alerts: bool = False,
      only_important: bool = False,
      date_from: date = None,
      date_to: date = None,
      include_done_in_date_filter: bool = False,
  ):
    today = date.today()
    search_clean = search_text.strip().lower()
    group_clean = (group_filter or "Tất cả nhóm").strip()

    cats_cur = self.conn.execute(
        """
        SELECT id, code, group_name, note, is_important
        FROM item_codes
        WHERE COALESCE(deleted_at, '') = ''
        ORDER BY id ASC;
        """
    ).fetchall()

    tasks_cur = self.conn.execute(
        "SELECT id, item_id, title, COALESCE(progress, '') AS progress, due_date, remind_days, is_done FROM tasks WHERE COALESCE(deleted_at, '') = '';"
    ).fetchall()

    cat_att_map, _ = self._get_attachment_counts_map()

    tasks_by_cat = {}
    for t in tasks_cur:
      tasks_by_cat.setdefault(t["item_id"], []).append(t)

    results = []
    for cat in cats_cur:
      name = cat["code"]
      g_name = (
          cat["group_name"] if "group_name" in cat.keys() else ""
      ).strip() or DEFAULT_GROUP_NAME
      note = cat["note"] or ""
      is_imp = bool(cat["is_important"])
      t_list = tasks_by_cat.get(cat["id"], [])

      if group_clean != "Tất cả nhóm" and g_name.lower() != group_clean.lower():
        continue

      if only_important and not is_imp:
        continue

      if search_clean:
        if search_mode == "note":
          if search_clean not in note.lower():
            continue
        elif search_mode == "content":
          matched_task = any(
              (search_clean in (t["title"] or "").lower())
              or (search_clean in (t["progress"] or "").lower())
              for t in t_list
          )
          if not matched_task:
            continue
        else:
          if search_clean not in name.lower():
            continue

      summary = self._build_category_summary_dict(
          cat,
          t_list,
          today,
          cat_att_count=cat_att_map.get(cat["id"], 0),
          date_from=date_from,
          date_to=date_to,
          include_done_in_date_filter=include_done_in_date_filter,
      )

      if date_from is not None or date_to is not None:
        if summary["matched_in_range_cnt"] == 0:
          continue

      if only_alerts and summary["alert_count"] == 0:
        continue

      results.append(summary)

    results.sort(
        key=lambda item: (
            0 if item["is_important"] else 1,
            0 if item["earliest_pending_due"] is not None else 1,
            (
                item["earliest_pending_due"].toordinal()
                if item["earliest_pending_due"] is not None
                else 0
            ),
            item["id"],
        )
    )
    return results

  def get_due_alerts(self):
    today = date.today()
    rows = self.conn.execute("""
            SELECT t.id, t.item_id, ic.code AS category_name, ic.group_name, ic.is_important, t.title, t.due_date, t.remind_days
            FROM tasks t
            JOIN item_codes ic ON ic.id = t.item_id
            WHERE t.is_done = 0 AND COALESCE(t.deleted_at, '') = '' AND COALESCE(ic.deleted_at, '') = ''
            ORDER BY t.due_date ASC, ic.code ASC, t.id ASC;
            """).fetchall()

    alerts = []
    for r in rows:
      has_alert, _is_over, prio, days_left, status_text = get_task_alert_info(
          r["due_date"], r["remind_days"], False, today
      )
      if has_alert:
        alerts.append({
            "priority": prio,
            "days_left": days_left,
            "category_id": r["item_id"],
            "category_name": r["category_name"],
            "group_name": (r["group_name"] or DEFAULT_GROUP_NAME),
            "is_important": bool(r["is_important"]),
            "title": r["title"],
            "due_date": r["due_date"],
            "remind_days": int(r["remind_days"]),
            "status_text": status_text,
        })

    alerts.sort(
        key=lambda x: (x["priority"], x["days_left"], x["category_name"])
    )
    return alerts

  def export_sync_payload(self):
    # Không gửi cột id nội bộ để tránh xung đột khóa chính giữa nhiều máy & Streamlit Cloud
    cats = [
        dict(r)
        for r in self.conn.execute(
            """
            SELECT sync_id, code, group_name, note, is_important, created_at, updated_at, deleted_at
            FROM item_codes
            WHERE COALESCE(sync_id, '') != '';
            """
        ).fetchall()
    ]
    tasks = [
        dict(r)
        for r in self.conn.execute(
            """
            SELECT t.sync_id,
                   COALESCE(NULLIF(t.category_sync_id, ''), ic.sync_id) AS category_sync_id,
                   t.title,
                   COALESCE(t.progress, '') AS progress,
                   t.due_date,
                   t.remind_days,
                   t.repeat_type,
                   t.is_done,
                   t.created_at,
                   t.updated_at,
                   t.deleted_at
            FROM tasks t
            LEFT JOIN item_codes ic ON ic.id = t.item_id
            WHERE COALESCE(t.sync_id, '') != '';
            """
        ).fetchall()
    ]
    return cats, tasks

  def compute_rows_to_push(self, remote_cats: list, remote_tasks: list):
    local_cats, local_tasks = self.export_sync_payload()
    remote_cat_ts = {
        r.get("sync_id"): (r.get("updated_at") or "")
        for r in (remote_cats or [])
        if r.get("sync_id")
    }
    remote_task_ts = {
        r.get("sync_id"): (r.get("updated_at") or "")
        for r in (remote_tasks or [])
        if r.get("sync_id")
    }
    push_cats = [
        c
        for c in local_cats
        if (c["sync_id"] not in remote_cat_ts)
        or ((c.get("updated_at") or "") > remote_cat_ts[c["sync_id"]])
    ]
    push_tasks = [
        t
        for t in local_tasks
        if t.get("category_sync_id")
        and (
            (t["sync_id"] not in remote_task_ts)
            or ((t.get("updated_at") or "") > remote_task_ts[t["sync_id"]])
        )
    ]
    return push_cats, push_tasks

  def apply_remote_rows(self, remote_cats: list, remote_tasks: list) -> int:
    def _ts(val):
      return val or ""

    changed = 0
    with self.conn:
      # Lập bản đồ sync_id -> id cục bộ cho item_codes
      for rc in remote_cats or []:
        sid = rc.get("sync_id")
        if not sid:
          continue
        local = self.conn.execute(
            "SELECT id, updated_at FROM item_codes WHERE sync_id = ?;", (sid,)
        ).fetchone()
        if not local:
          code_val = (rc.get("code") or "Hạng mục").strip() or "Hạng mục"
          dup = self.conn.execute(
              "SELECT id FROM item_codes WHERE code = ? COLLATE NOCASE LIMIT 1;",
              (code_val,),
          ).fetchone()
          if dup:
            code_val = f"{code_val} (Cloud {sid[:6]})"
          self.conn.execute(
              """
              INSERT OR IGNORE INTO item_codes
              (sync_id, code, group_name, note, is_important, created_at, updated_at, deleted_at)
              VALUES (?, ?, ?, ?, ?, ?, ?, ?);
              """,
              (
                  sid,
                  code_val,
                  rc.get("group_name") or DEFAULT_GROUP_NAME,
                  rc.get("note") or "",
                  int(rc.get("is_important") or 0),
                  rc.get("created_at") or "",
                  _ts(rc.get("updated_at")),
                  rc.get("deleted_at"),
              ),
          )
          changed += 1
        elif _ts(rc.get("updated_at")) > _ts(local["updated_at"]):
          code_val = (rc.get("code") or "Hạng mục").strip() or "Hạng mục"
          dup = self.conn.execute(
              "SELECT id FROM item_codes WHERE code = ? COLLATE NOCASE AND sync_id != ? LIMIT 1;",
              (code_val, sid),
          ).fetchone()
          if dup:
            code_val = f"{code_val} (Cloud {sid[:6]})"
          self.conn.execute(
              """
              UPDATE item_codes
              SET code = ?, group_name = ?, note = ?, is_important = ?, updated_at = ?, deleted_at = ?
              WHERE sync_id = ?;
              """,
              (
                  code_val,
                  rc.get("group_name") or DEFAULT_GROUP_NAME,
                  rc.get("note") or "",
                  int(rc.get("is_important") or 0),
                  _ts(rc.get("updated_at")),
                  rc.get("deleted_at"),
                  sid,
              ),
          )
          changed += 1

      cat_sid_to_local_id = {
          r["sync_id"]: r["id"]
          for r in self.conn.execute(
              "SELECT id, sync_id FROM item_codes WHERE COALESCE(sync_id, '') != '';"
          ).fetchall()
      }

      for rt in remote_tasks or []:
        sid = rt.get("sync_id")
        if not sid:
          continue
        cat_sid = (rt.get("category_sync_id") or "").strip()
        local_item_id = cat_sid_to_local_id.get(cat_sid) if cat_sid else None
        if local_item_id is None and rt.get("item_id") is not None:
          parent = self.conn.execute(
              "SELECT id, sync_id FROM item_codes WHERE id = ?;", (rt["item_id"],)
          ).fetchone()
          if parent:
            local_item_id = parent["id"]
            cat_sid = parent["sync_id"] or cat_sid
        if local_item_id is None:
          continue

        local = self.conn.execute(
            "SELECT id, updated_at FROM tasks WHERE sync_id = ?;", (sid,)
        ).fetchone()
        prog_val = (rt.get("progress") or "").strip()
        if not local:
          self.conn.execute(
              """
              INSERT OR IGNORE INTO tasks
              (sync_id, item_id, category_sync_id, title, progress, due_date, remind_days, repeat_type, is_done, created_at, updated_at, deleted_at)
              VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
              """,
              (
                  sid,
                  local_item_id,
                  cat_sid,
                  rt.get("title") or "",
                  prog_val,
                  rt.get("due_date") or date.today().strftime("%Y-%m-%d"),
                  int(rt.get("remind_days") if rt.get("remind_days") is not None else 1),
                  rt.get("repeat_type") or "Không lặp",
                  int(rt.get("is_done") or 0),
                  rt.get("created_at") or "",
                  _ts(rt.get("updated_at")),
                  rt.get("deleted_at"),
              ),
          )
          changed += 1
        elif _ts(rt.get("updated_at")) > _ts(local["updated_at"]):
          self.conn.execute(
              """
              UPDATE tasks
              SET item_id = ?, category_sync_id = ?, title = ?, progress = ?, due_date = ?, remind_days = ?, repeat_type = ?, is_done = ?, updated_at = ?, deleted_at = ?
              WHERE sync_id = ?;
              """,
              (
                  local_item_id,
                  cat_sid,
                  rt.get("title") or "",
                  prog_val,
                  rt.get("due_date") or date.today().strftime("%Y-%m-%d"),
                  int(rt.get("remind_days") if rt.get("remind_days") is not None else 1),
                  rt.get("repeat_type") or "Không lặp",
                  int(rt.get("is_done") or 0),
                  _ts(rt.get("updated_at")),
                  rt.get("deleted_at"),
                  sid,
              ),
          )
          changed += 1
    return changed

  def close(self):
    self.conn.close()


class AlertsDialog(tk.Toplevel):
  """Cửa sổ hiển thị danh sách nhắc nhở tới hạn / quá hạn."""

  def __init__(self, parent, alerts, on_jump_to_category):
    super().__init__(parent)
    self.title("Danh sách nhắc nhở")
    self.geometry("840x420")
    self.transient(parent)
    self.on_jump_to_category = on_jump_to_category

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        self.iconbitmap(icon_path)
      except tk.TclError:
        pass

    header = tk.Frame(self, bg="#FEE2E2", padx=12, pady=8)
    header.pack(fill="x")
    tk.Label(
        header,
        text=(
            f"Có {len(alerts)} nội dung chưa hoàn thành đang nằm trong ngưỡng"
            " nhắc hoặc đã quá hạn (Hôm nay:"
            f" {date.today().strftime('%d/%m/%Y')})"
        ),
        font=("Segoe UI", 10, "bold"),
        bg="#FEE2E2",
        fg="#991B1B",
    ).pack(anchor="w")

    cols = ("group_name", "category_name", "title", "due_date", "status")
    tree = ttk.Treeview(self, columns=cols, show="headings", height=14)
    tree.heading("group_name", text="Nhóm")
    tree.heading("category_name", text="Hạng mục")
    tree.heading("title", text="Nội dung")
    tree.heading("due_date", text="Kỳ hạn")
    tree.heading("status", text="Trạng thái nhắc")

    tree.column("group_name", width=115, anchor="w")
    tree.column("category_name", width=165, anchor="w")
    tree.column("title", width=270, anchor="w")
    tree.column("due_date", width=105, anchor="center")
    tree.column("status", width=175, anchor="w")

    tree.tag_configure("alert_red", background="#FEE2E2", foreground="#B91C1C")

    for a in alerts:
      cat_label = (
          f"★ {a['category_name']}"
          if a.get("is_important")
          else a["category_name"]
      )
      clean_title = " / ".join(
          line.strip() for line in a["title"].splitlines() if line.strip()
      )
      tree.insert(
          "",
          "end",
          values=(
              a.get("group_name", DEFAULT_GROUP_NAME),
              cat_label,
              clean_title,
              format_vn_date(a["due_date"]),
              a["status_text"],
          ),
          tags=("alert_red",),
      )

    tree.pack(fill="both", expand=True, padx=10, pady=8)

    def jump_selected():
      sel = tree.selection()
      if not sel:
        return
      vals = tree.item(sel[0], "values")
      raw_cat = vals[1]
      if raw_cat.startswith("★ "):
        raw_cat = raw_cat[2:].strip()
      self.destroy()
      self.on_jump_to_category(raw_cat)

    btn_bar = tk.Frame(self)
    btn_bar.pack(fill="x", padx=10, pady=(0, 10))
    tk.Button(
        btn_bar,
        text="Mở hạng mục đang chọn",
        font=("Segoe UI", 9, "bold"),
        bg="#2563EB",
        fg="white",
        padx=12,
        pady=4,
        command=jump_selected,
    ).pack(side="left")
    tk.Button(
        btn_bar,
        text="Đóng",
        font=("Segoe UI", 9),
        padx=12,
        pady=4,
        command=self.destroy,
    ).pack(side="right")


class SelectCategoriesExportDialog(tk.Toplevel):
  """Hộp thoại chọn hạng mục để xuất Excel tổng gom (Cách 3)."""

  def __init__(self, parent, categories):
    super().__init__(parent)
    self.title("Chọn hạng mục để xuất Excel (Khổ A4)")
    self.geometry("480x440")
    self.transient(parent)
    self.grab_set()
    self.selected_ids = None

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        self.iconbitmap(icon_path)
      except tk.TclError:
        pass

    tk.Label(
        self,
        text=(
            "Tick chọn các hạng mục cần in tổng gom (mỗi hạng mục kèm toàn bộ"
            " nội dung):"
        ),
        font=("Segoe UI", 10, "bold"),
        wraplength=450,
        justify="left",
    ).pack(anchor="w", padx=12, pady=(10, 6))

    top_btns = tk.Frame(self)
    top_btns.pack(fill="x", padx=12, pady=(0, 6))
    self._vars = []

    def set_all(val: bool):
      for _cid, var in self._vars:
        var.set(val)

    tk.Button(
        top_btns,
        text="Chọn tất cả",
        font=("Segoe UI", 9),
        padx=8,
        pady=2,
        command=lambda: set_all(True),
    ).pack(side="left", padx=(0, 6))
    tk.Button(
        top_btns,
        text="Bỏ chọn tất cả",
        font=("Segoe UI", 9),
        padx=8,
        pady=2,
        command=lambda: set_all(False),
    ).pack(side="left")

    list_frame = tk.Frame(
        self, highlightthickness=1, highlightbackground="#CBD5E1"
    )
    list_frame.pack(fill="both", expand=True, padx=12, pady=4)

    canvas = tk.Canvas(list_frame, bg="#FFFFFF")
    sb = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
    inner = tk.Frame(canvas, bg="#FFFFFF")

    inner.bind(
        "<Configure>",
        lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
    )
    win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.bind(
        "<Configure>", lambda e: canvas.itemconfig(win_id, width=e.width)
    )
    canvas.configure(yscrollcommand=sb.set)

    canvas.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    for cat in categories:
      v = tk.BooleanVar(value=True)
      self._vars.append((cat["id"], v))
      star = "★ " if cat.get("is_important") else ""
      g_lbl = f"[{cat.get('group_name', DEFAULT_GROUP_NAME)}] "
      due_str = (
          f" | Hạn gần nhất: {cat['earliest_pending_due'].strftime('%d/%m/%Y')}"
          if cat.get("earliest_pending_due")
          else ""
      )
      lbl = (
          f"{g_lbl}{star}{cat['name']} ({cat['pct']:.0f}%"
          f" - {cat['total_items']} nội dung{due_str})"
      )
      tk.Checkbutton(
          inner,
          text=lbl,
          variable=v,
          font=("Segoe UI", 9),
          bg="#FFFFFF",
          anchor="w",
          justify="left",
          wraplength=410,
      ).pack(fill="x", padx=8, pady=2)

    bottom_btns = tk.Frame(self)
    bottom_btns.pack(fill="x", padx=12, pady=10)

    def confirm():
      chosen = [cid for cid, var in self._vars if var.get()]
      if not chosen:
        messagebox.showwarning(
            "Chưa chọn hạng mục",
            "Vui lòng chọn ít nhất một hạng mục để xuất file Excel.",
            parent=self,
        )
        return
      self.selected_ids = chosen
      self.destroy()

    tk.Button(
        bottom_btns,
        text="Xuất file Excel A4",
        font=("Segoe UI", 9, "bold"),
        bg="#16A34A",
        fg="white",
        padx=14,
        pady=5,
        command=confirm,
    ).pack(side="right", padx=(6, 0))
    tk.Button(
        bottom_btns,
        text="Hủy",
        font=("Segoe UI", 9),
        padx=12,
        pady=5,
        command=self.destroy,
    ).pack(side="right")

    self.wait_window(self)


class DailyWorkApp:
  ROW_H = 34
  GROUP_HDR_H = 26

  def __init__(self, root: tk.Tk):
    self.root = root
    self.root.title("DAILY TASK MANAGER - DEVELOPED BY MR. TRINH  😊😊😊😊😊😊😊😊😊😊😊😊😊😊😊😊  CHÚC BẠN MỘT NGÀY MỚI TỐT LÀNH")

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        self.root.iconbitmap(icon_path)
      except tk.TclError:
        pass

    self.config = self._load_config()
    geom = self.config.get("geometry", "1360x780")
    self.root.geometry(geom)
    self.root.minsize(1140, 620)

    db_path = os.path.join(get_base_dir(), DB_FILENAME)
    self.db = CategoryDB(db_path)

    # Tự động sao lưu khi mở app (giữ tối đa 5 bản)
    self._perform_auto_backup(reason="open")

    self.tooltip = TooltipPopup(self.root)
    self._last_hovered_cat_idx = None

    self.selected_category_id = None
    self.selected_content_id = None
    self.visible_categories = []
    self.left_display_rows = []  # Danh sách dòng vẽ trên canvas trái (group hoặc category)
    self.category_id_to_idx = {}
    self.category_col_bounds = []
    self.content_checkbox_vars = []

    self.date_filter_active = False
    self.editing_content_id = None
    self.copied_category_snapshot = None
    self.copied_content_snapshot = None

    self._clock_after_id = None
    self._weather_after_id = None
    self._closing = False

    cached_weather = self.config.get("last_weather")
    self.weather_text_var = tk.StringVar(
        value=(
            cached_weather.get("summary", "--°C")
            if isinstance(cached_weather, dict)
            else "--°C"
        )
    )
    self.weather_detail_tip = (
        f"Khu vực: {cached_weather.get('place', 'TP.HCM')} | Cập nhật lúc:"
        f" {cached_weather.get('updated_at', '--:--')}"
        "\n(Click để làm mới | Click đúp để đổi địa điểm)"
        if isinstance(cached_weather, dict)
        else "Đang tải thời tiết... (Click làm mới | Click đúp đổi địa điểm)"
    )
    self.datetime_var = tk.StringVar(value="")

    self._setup_styles()
    self._build_ui()
    self._restore_sash_position()
    self.refresh_categories_list(select_category_id=None)

    self._tick_real_time_clock()
    self._schedule_weather_fetch(initial=True)

    self.root.after(250, self._startup_alert_check)
    self.root.protocol("WM_DELETE_WINDOW", self._on_close)

  # ==================== ĐỒNG HỒ THỜI GIAN THỰC & THỜI TIẾT ====================

  def _tick_real_time_clock(self):
    if self._closing:
      return
    now = datetime.now()
    self.datetime_var.set(format_vn_datetime_with_weekday(now))
    self._clock_after_id = self.root.after(1000, self._tick_real_time_clock)

  def _schedule_weather_fetch(self, initial: bool = False):
    if self._closing:
      return
    if not initial:
      self._start_weather_thread()
    else:
      self.root.after(150, self._start_weather_thread)
    # Tự làm mới thời tiết mỗi 30 phút
    self._weather_after_id = self.root.after(
        30 * 60 * 1000, lambda: self._schedule_weather_fetch(initial=False)
    )

  def _start_weather_thread(self):
    if self._closing:
      return
    place = self.config.get("weather_place", "Ho Chi Minh City")
    lat = float(self.config.get("weather_lat", 10.8231))
    lon = float(self.config.get("weather_lon", 106.6297))

    def worker():
      info = fetch_current_weather_open_meteo(place, lat, lon)
      if self._closing:
        return
      self.root.after(0, lambda res=info: self._apply_weather_result(res))

    threading.Thread(target=worker, daemon=True).start()

  def _apply_weather_result(self, info):
    if self._closing or not hasattr(self, "lbl_weather"):
      return
    if info:
      self.weather_text_var.set(info["summary"])
      self.weather_detail_tip = (
          f"Khu vực: {info['place']} | Cập nhật: {info['updated_at']}"
          "\n(Click để làm mới | Click đúp để đổi địa điểm)"
      )
      self.config["last_weather"] = info
      self._save_config()
    else:
      if not self.weather_text_var.get():
        self.weather_text_var.set("--°C")
      self.weather_detail_tip = (
          "Không lấy được dữ liệu mạng mới (đang dùng cache nếu có)"
          "\n(Click để làm mới | Click đúp để đổi địa điểm)"
      )

  def _change_weather_place_dialog(self):
    cur_place = self.config.get("weather_place", "Ho Chi Minh City")
    new_place = simpledialog.askstring(
        "Đổi địa điểm thời tiết",
        "Nhập tên tỉnh/thành phố hoặc khu vực (ví dụ: Ho Chi Minh City, Bien"
        " Hoa, Hanoi):",
        initialvalue=cur_place,
        parent=self.root,
    )
    if new_place and new_place.strip():
      self.config["weather_place"] = new_place.strip()
      self._save_config()
      self.weather_text_var.set("Đang cập nhật...")
      self._start_weather_thread()

  # ==================== CẤU HÌNH & SAO LƯU / KHÔI PHỤC DB ====================

  def _config_path(self):
    return os.path.join(get_base_dir(), CONFIG_FILENAME)

  def _load_config(self) -> dict:
    cfg_path = self._config_path()
    if os.path.exists(cfg_path):
      try:
        with open(cfg_path, "r", encoding="utf-8") as f:
          data = json.load(f)
          if isinstance(data, dict):
            return data
      except Exception:
        pass
    return {}

  def _save_config(self):
    try:
      if self.root.state() == "normal":
        self.config["geometry"] = self.root.geometry()
      if hasattr(self, "paned") and self.paned.winfo_exists():
        self.config["sash_x"] = int(self.paned.sash_coord(0)[0])
      with open(self._config_path(), "w", encoding="utf-8") as f:
        json.dump(self.config, f, ensure_ascii=False, indent=2)
    except Exception:
      pass

  def _restore_sash_position(self):
    sash_x = self.config.get("sash_x")
    if isinstance(sash_x, int) and sash_x >= 580:
      self.root.update_idletasks()
      try:
        self.paned.sash_place(0, sash_x, 0)
      except tk.TclError:
        pass

  def _get_backups_dir(self):
    b_dir = os.path.join(get_base_dir(), BACKUP_DIRNAME)
    os.makedirs(b_dir, exist_ok=True)
    return b_dir

  def _prune_old_backups(self, b_dir: str, keep_count: int = MAX_AUTO_BACKUPS):
    files = []
    for fname in os.listdir(b_dir):
      if fname.startswith("auto_backup_") and fname.endswith(".db"):
        fpath = os.path.join(b_dir, fname)
        try:
          files.append((os.path.getmtime(fpath), fpath))
        except OSError:
          pass
    files.sort(key=lambda x: x[0], reverse=True)
    for _mtime, old_path in files[keep_count:]:
      try:
        os.remove(old_path)
      except OSError:
        pass

  def _perform_auto_backup(self, reason: str = "auto"):
    db_path = os.path.join(get_base_dir(), DB_FILENAME)
    if not os.path.exists(db_path):
      return
    try:
      b_dir = self._get_backups_dir()
      stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
      dest = os.path.join(b_dir, f"auto_backup_{reason}_{stamp}.db")
      if hasattr(self, "db") and self.db.conn:
        self.db.conn.commit()
        dst_conn = sqlite3.connect(dest)
        try:
          self.db.conn.backup(dst_conn)
        finally:
          dst_conn.close()
      else:
        shutil.copyfile(db_path, dest)
      self._prune_old_backups(b_dir, keep_count=MAX_AUTO_BACKUPS)
    except Exception:
      pass

  def _backup_database(self):
    db_path = os.path.join(get_base_dir(), DB_FILENAME)
    if not os.path.exists(db_path):
      messagebox.showwarning(
          "Không tìm thấy dữ liệu", "Chưa có file cơ sở dữ liệu để sao lưu."
      )
      return
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    dest_path = filedialog.asksaveasfilename(
        parent=self.root,
        title="Sao lưu cơ sở dữ liệu (.db)",
        initialdir=get_base_dir(),
        initialfile=f"backup_quan_ly_ca_nhan_{stamp}.db",
        defaultextension=".db",
        filetypes=[("SQLite Database (*.db)", "*.db")],
    )
    if not dest_path:
      return
    self.db.conn.commit()
    dst_conn = sqlite3.connect(dest_path)
    try:
      self.db.conn.backup(dst_conn)
    finally:
      dst_conn.close()
    messagebox.showinfo(
        "Sao lưu thành công", f"Đã sao lưu cơ sở dữ liệu tại:\n{dest_path}"
    )

  def _restore_database(self):
    b_dir = self._get_backups_dir()
    src_path = filedialog.askopenfilename(
        parent=self.root,
        title="Chọn file cơ sở dữ liệu (.db) để khôi phục",
        initialdir=b_dir if os.listdir(b_dir) else get_base_dir(),
        filetypes=[("SQLite Database (*.db)", "*.db")],
    )
    if not src_path or not os.path.exists(src_path):
      return

    ok = messagebox.askyesno(
        "Xác nhận khôi phục DB",
        (
            "Dữ liệu hiện tại sẽ được sao lưu dự phòng trước khi ghi đè từ:\n"
            f"{src_path}\n\nBạn có chắc chắn muốn khôi phục không?"
        ),
    )
    if not ok:
      return

    db_path = os.path.join(get_base_dir(), DB_FILENAME)
    try:
      self._perform_auto_backup(reason="before_restore")
      self.db.close()
      shutil.copyfile(src_path, db_path)
      self.db = CategoryDB(db_path)
      self.selected_category_id = None
      self.selected_content_id = None
      self._exit_content_edit_mode(reload_detail=False)
      self.refresh_categories_list(select_category_id=None)
      messagebox.showinfo(
          "Khôi phục thành công", "Đã khôi phục dữ liệu từ file sao lưu."
      )
    except Exception as exc:
      self.db = CategoryDB(db_path)
      messagebox.showerror(
          "Lỗi khôi phục DB", f"Không thể khôi phục dữ liệu:\n{exc}"
      )

  # ==================== GIAO DIỆN CHÍNH ====================

  def _setup_styles(self):
    style = ttk.Style(self.root)
    try:
      style.theme_use("clam")
    except tk.TclError:
      pass

  def _build_ui(self):
    top_bar = tk.Frame(self.root, bg="#1E293B", padx=12, pady=10)
    top_bar.pack(fill="x")

    tk.Label(
        top_bar,
        text="QUẢN LÝ CÔNG VIỆC HẰNG NGÀY",
        font=("Segoe UI", 13, "bold"),
        bg="#1E293B",
        fg="#F8FAFC",
    ).pack(side="left")

    tk.Button(
        top_bar,
        text="Kiểm tra nhắc nhở",
        font=("Segoe UI", 9, "bold"),
        bg="#DC2626",
        fg="white",
        padx=10,
        pady=3,
        command=lambda: self._open_alerts_dialog(show_empty_msg=True),
    ).pack(side="right", padx=(6, 0))

    export_btn = tk.Menubutton(
        top_bar,
        text="Xuất Excel (A4) ▾",
        font=("Segoe UI", 9, "bold"),
        bg="#059669",
        fg="white",
        padx=10,
        pady=3,
        relief="raised",
        cursor="hand2",
    )
    export_menu = tk.Menu(export_btn, tearoff=0, font=("Segoe UI", 9))
    export_menu.add_command(
        label="1. In bảng bên trái (Danh sách hạng mục)",
        command=self._export_left_table_a4,
    )
    export_menu.add_command(
        label="2. In bảng bên phải (Hạng mục đang chọn & nội dung)",
        command=self._export_right_detail_a4,
    )
    export_menu.add_command(
        label="3. In tổng gom (Chọn hạng mục & toàn bộ nội dung)",
        command=self._export_merged_selected_a4,
    )
    export_btn["menu"] = export_menu
    export_btn.pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="Khôi phục DB",
        font=("Segoe UI", 9, "bold"),
        bg="#475569",
        fg="white",
        padx=10,
        pady=3,
        command=self._restore_database,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="Sao lưu DB",
        font=("Segoe UI", 9, "bold"),
        bg="#334155",
        fg="white",
        padx=10,
        pady=3,
        command=self._backup_database,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="Đồng bộ Cloud",
        font=("Segoe UI", 9, "bold"),
        bg="#2563EB",
        fg="white",
        padx=10,
        pady=3,
        command=self._sync_cloud_async,
    ).pack(side="right", padx=(6, 0))

    tk.Button(
        top_bar,
        text="Cấu hình Cloud",
        font=("Segoe UI", 9, "bold"),
        bg="#0F766E",
        fg="white",
        padx=10,
        pady=3,
        command=self._open_cloud_config_dialog,
    ).pack(side="right", padx=(6, 0))

    # Cụm hiển thị Ngày/Tháng/Năm + Giờ thực tế + Nhiệt độ/Thời tiết cùng dòng
    status_meta_box = tk.Frame(top_bar, bg="#0F172A", padx=10, pady=3)
    status_meta_box.pack(side="right", padx=12)

    tk.Label(
        status_meta_box,
        textvariable=self.datetime_var,
        font=("Segoe UI", 9, "bold"),
        bg="#0F172A",
        fg="#F8FAFC",
    ).pack(side="left")

    tk.Label(
        status_meta_box,
        text="  |  ",
        font=("Segoe UI", 9),
        bg="#0F172A",
        fg="#64748B",
    ).pack(side="left")

    self.lbl_weather = tk.Label(
        status_meta_box,
        textvariable=self.weather_text_var,
        font=("Segoe UI", 9, "bold"),
        bg="#0F172A",
        fg="#38BDF8",
        cursor="hand2",
    )
    self.lbl_weather.pack(side="left")
    self.lbl_weather.bind("<Button-1>", lambda _e: self._start_weather_thread())
    self.lbl_weather.bind(
        "<Double-Button-1>", lambda _e: self._change_weather_place_dialog()
    )
    self.lbl_weather.bind(
        "<Enter>",
        lambda e: self.tooltip.show(
            self.weather_detail_tip, e.x_root, e.y_root
        ),
    )
    self.lbl_weather.bind("<Leave>", lambda _e: self.tooltip.hide())

    self.paned = tk.PanedWindow(
        self.root, orient="horizontal", sashwidth=6, bg="#CBD5E1"
    )
    self.paned.pack(fill="both", expand=True, padx=8, pady=8)

    left_panel = tk.Frame(self.paned, bg="#F8FAFC", width=640)
    right_panel = tk.Frame(self.paned, bg="#FFFFFF")
    self.paned.add(left_panel, minsize=580)
    self.paned.add(right_panel, minsize=540)

    self._build_left_panel(left_panel)
    self._build_right_panel(right_panel)

  def _build_left_panel(self, parent):
    # Thêm hạng mục mới + Nhóm + Ghi chú + Quan trọng
    add_box = tk.LabelFrame(
        parent,
        text="Thêm hạng mục",
        font=("Segoe UI", 10, "bold"),
        bg="#F8FAFC",
        padx=8,
        pady=6,
    )
    add_box.pack(fill="x", padx=6, pady=(4, 6))

    tk.Label(
        add_box, text="Hạng mục:", font=("Segoe UI", 9), bg="#F8FAFC"
    ).grid(row=0, column=0, sticky="w")
    self.new_category_var = tk.StringVar()
    cat_entry = tk.Entry(
        add_box,
        textvariable=self.new_category_var,
        font=("Segoe UI", 10),
        width=18,
    )
    cat_entry.grid(row=0, column=1, padx=4, sticky="w")
    cat_entry.bind("<Return>", lambda _e: self._on_add_category())

    tk.Label(add_box, text="Nhóm:", font=("Segoe UI", 9), bg="#F8FAFC").grid(
        row=0, column=2, sticky="w", padx=(4, 0)
    )
    self.new_group_var = tk.StringVar(value=DEFAULT_GROUP_NAME)
    self.new_group_cb = ttk.Combobox(
        add_box,
        textvariable=self.new_group_var,
        values=[DEFAULT_GROUP_NAME],
        font=("Segoe UI", 9),
        width=13,
    )
    self.new_group_cb.grid(row=0, column=3, padx=4, sticky="w")
    self.new_group_cb.bind("<Return>", lambda _e: self._on_add_category())

    tk.Label(add_box, text="Ghi chú:", font=("Segoe UI", 9), bg="#F8FAFC").grid(
        row=0, column=4, sticky="w", padx=(4, 0)
    )
    self.new_note_var = tk.StringVar()
    note_entry = tk.Entry(
        add_box, textvariable=self.new_note_var, font=("Segoe UI", 10), width=15
    )
    note_entry.grid(row=0, column=5, padx=4, sticky="ew")
    note_entry.bind("<Return>", lambda _e: self._on_add_category())

    self.new_important_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        add_box,
        text="★ Quan trọng",
        variable=self.new_important_var,
        font=("Segoe UI", 9, "bold"),
        fg="#B45309",
        bg="#F8FAFC",
    ).grid(row=0, column=6, padx=2)

    tk.Button(
        add_box,
        text="+ Thêm",
        font=("Segoe UI", 9, "bold"),
        bg="#16A34A",
        fg="white",
        padx=10,
        pady=2,
        command=self._on_add_category,
    ).grid(row=0, column=7, padx=(4, 0))
    add_box.columnconfigure(5, weight=1)

    # Tìm kiếm & lọc theo Nhóm / Quan trọng / Có nhắc
    filter_box = tk.Frame(parent, bg="#F8FAFC", padx=6, pady=2)
    filter_box.pack(fill="x")

    tk.Label(
        filter_box, text="Nhóm:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC"
    ).pack(side="left")
    self.group_filter_var = tk.StringVar(value="Tất cả nhóm")
    self.group_filter_cb = ttk.Combobox(
        filter_box,
        textvariable=self.group_filter_var,
        values=["Tất cả nhóm", DEFAULT_GROUP_NAME],
        state="readonly",
        font=("Segoe UI", 9),
        width=13,
    )
    self.group_filter_cb.pack(side="left", padx=(2, 6))
    self.group_filter_cb.bind(
        "<<ComboboxSelected>>",
        lambda _e: self.refresh_categories_list(
            select_category_id=self.selected_category_id
        ),
    )

    self.group_by_sections_var = tk.BooleanVar(value=True)
    tk.Checkbutton(
        filter_box,
        text="Chia theo nhóm",
        variable=self.group_by_sections_var,
        font=("Segoe UI", 8, "bold"),
        fg="#1E3A8A",
        bg="#F8FAFC",
        command=self._redraw_categories_canvas,
    ).pack(side="left", padx=(0, 6))

    tk.Label(
        filter_box, text="Tìm:", font=("Segoe UI", 9, "bold"), bg="#F8FAFC"
    ).pack(side="left")

    self.search_mode_label_var = tk.StringVar(value="Theo hạng mục")
    search_mode_cb = ttk.Combobox(
        filter_box,
        textvariable=self.search_mode_label_var,
        values=["Theo hạng mục", "Theo ghi chú", "Theo nội dung"],
        state="readonly",
        font=("Segoe UI", 9),
        width=12,
    )
    search_mode_cb.pack(side="left", padx=(2, 3))
    search_mode_cb.bind(
        "<<ComboboxSelected>>",
        lambda _e: self.refresh_categories_list(
            select_category_id=self.selected_category_id
        ),
    )

    self.search_var = tk.StringVar()
    self.search_var.trace_add(
        "write",
        lambda *_: self.refresh_categories_list(
            select_category_id=self.selected_category_id
        ),
    )
    tk.Entry(
        filter_box, textvariable=self.search_var, font=("Segoe UI", 9), width=11
    ).pack(side="left", padx=(0, 3))

    self.only_important_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        filter_box,
        text="★",
        variable=self.only_important_var,
        font=("Segoe UI", 9, "bold"),
        bg="#F8FAFC",
        command=lambda: self.refresh_categories_list(
            select_category_id=self.selected_category_id
        ),
    ).pack(side="left", padx=1)

    self.only_alerts_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        filter_box,
        text="Nhắc",
        variable=self.only_alerts_var,
        font=("Segoe UI", 9),
        bg="#F8FAFC",
        command=lambda: self.refresh_categories_list(
            select_category_id=self.selected_category_id
        ),
    ).pack(side="left", padx=1)

    tk.Button(
        filter_box,
        text="Xóa",
        font=("Segoe UI", 8, "bold"),
        bg="#FEE2E2",
        fg="#991B1B",
        padx=6,
        pady=1,
        command=self._on_delete_category,
    ).pack(side="right")

    # Thanh lọc tìm kiếm theo kỳ hạn + nút nhanh
    today = date.today()
    default_from = today.strftime("%d/%m/%Y")
    default_to = (today + timedelta(days=7)).strftime("%d/%m/%Y")

    date_filter_box = tk.Frame(parent, bg="#EFF6FF", padx=6, pady=4)
    date_filter_box.pack(fill="x", padx=6, pady=(4, 0))

    tk.Label(
        date_filter_box,
        text="Kỳ hạn từ:",
        font=("Segoe UI", 9, "bold"),
        bg="#EFF6FF",
        fg="#1E3A8A",
    ).pack(side="left")

    self.date_from_var = tk.StringVar(value=default_from)
    date_from_entry = tk.Entry(
        date_filter_box,
        textvariable=self.date_from_var,
        font=("Segoe UI", 9),
        width=10,
    )
    date_from_entry.pack(side="left", padx=(2, 1))
    date_from_entry.bind("<Return>", lambda _e: self._apply_date_filter())

    tk.Button(
        date_filter_box,
        text="📅",
        font=("Segoe UI", 8),
        padx=3,
        pady=0,
        command=lambda: DatePickerDialog(
            self.root,
            self.date_from_var,
            date_from_entry,
            on_picked=lambda _d: self._apply_date_filter(),
        ),
    ).pack(side="left", padx=(0, 4))

    tk.Label(
        date_filter_box,
        text="đến:",
        font=("Segoe UI", 9, "bold"),
        bg="#EFF6FF",
        fg="#1E3A8A",
    ).pack(side="left")

    self.date_to_var = tk.StringVar(value=default_to)
    date_to_entry = tk.Entry(
        date_filter_box,
        textvariable=self.date_to_var,
        font=("Segoe UI", 9),
        width=10,
    )
    date_to_entry.pack(side="left", padx=(2, 1))
    date_to_entry.bind("<Return>", lambda _e: self._apply_date_filter())

    tk.Button(
        date_filter_box,
        text="📅",
        font=("Segoe UI", 8),
        padx=3,
        pady=0,
        command=lambda: DatePickerDialog(
            self.root,
            self.date_to_var,
            date_to_entry,
            on_picked=lambda _d: self._apply_date_filter(),
        ),
    ).pack(side="left", padx=(0, 4))

    self.include_done_in_date_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        date_filter_box,
        text="Kể cả đã xong",
        variable=self.include_done_in_date_var,
        font=("Segoe UI", 8),
        bg="#EFF6FF",
        fg="#1E293B",
        command=self._on_include_done_date_toggled,
    ).pack(side="left", padx=(0, 4))

    self.btn_toggle_date_filter = tk.Button(
        date_filter_box,
        text="Lọc",
        font=("Segoe UI", 8, "bold"),
        bg="#2563EB",
        fg="white",
        padx=10,
        pady=1,
        command=self._on_toggle_date_filter_button,
    )
    self.btn_toggle_date_filter.pack(side="right")

    quick_range_bar = tk.Frame(parent, bg="#F8FAFC", padx=6, pady=2)
    quick_range_bar.pack(fill="x", padx=6)

    tk.Label(
        quick_range_bar,
        text="Lọc nhanh:",
        font=("Segoe UI", 8, "bold"),
        bg="#F8FAFC",
        fg="#475569",
    ).pack(side="left", padx=(0, 4))

    for label, cb in [
        ("Hôm nay", self._quick_filter_today),
        ("7 ngày tới", self._quick_filter_7_days),
        ("Tháng này", self._quick_filter_this_month),
    ]:
      tk.Button(
          quick_range_bar,
          text=label,
          font=("Segoe UI", 8),
          bg="#E2E8F0",
          fg="#0F172A",
          padx=6,
          pady=1,
          command=cb,
      ).pack(side="left", padx=2)

    tk.Button(
        quick_range_bar,
        text="Quá hạn",
        font=("Segoe UI", 8, "bold"),
        bg="#FEE2E2",
        fg="#991B1B",
        padx=6,
        pady=1,
        command=self._quick_filter_overdue,
    ).pack(side="left", padx=2)

    # Tiêu đề 4 cột tách bạch: Hạng mục | Ghi chú | Tiến độ | Nhắc nhở
    self.col_header = tk.Frame(parent, bg="#E2E8F0", height=28)
    self.col_header.pack(fill="x", padx=6, pady=(4, 0))
    self.col_header.pack_propagate(False)

    self.hdr_cat_lbl = tk.Label(
        self.col_header,
        text="Hạng mục",
        font=("Segoe UI", 9, "bold"),
        bg="#E2E8F0",
        fg="#1E293B",
        anchor="w",
        padx=8,
    )
    self.hdr_note_lbl = tk.Label(
        self.col_header,
        text="Ghi chú",
        font=("Segoe UI", 9, "bold"),
        bg="#E2E8F0",
        fg="#1E293B",
        anchor="w",
        padx=6,
    )
    self.hdr_prog_lbl = tk.Label(
        self.col_header,
        text="Tiến độ",
        font=("Segoe UI", 9, "bold"),
        bg="#E2E8F0",
        fg="#1E293B",
        anchor="center",
    )
    self.hdr_alert_lbl = tk.Label(
        self.col_header,
        text="Nhắc nhở",
        font=("Segoe UI", 9, "bold"),
        bg="#E2E8F0",
        fg="#1E293B",
        anchor="center",
    )

    table_container = tk.Frame(parent, bg="#FFFFFF")
    table_container.pack(fill="both", expand=True, padx=6, pady=(0, 4))

    self.categories_canvas = tk.Canvas(
        table_container,
        bg="#FFFFFF",
        highlightthickness=1,
        highlightbackground="#CBD5E1",
    )
    self.categories_scrollbar = ttk.Scrollbar(
        table_container,
        orient="vertical",
        command=self.categories_canvas.yview,
    )
    self.categories_canvas.configure(
        yscrollcommand=self.categories_scrollbar.set
    )

    self.categories_canvas.pack(side="left", fill="both", expand=True)
    self.categories_scrollbar.pack(side="right", fill="y")

    self.categories_canvas.bind(
        "<Configure>", lambda _e: self._redraw_categories_canvas()
    )
    self.categories_canvas.bind("<Button-1>", self._on_categories_canvas_click)
    self.categories_canvas.bind(
        "<Button-3>", self._on_categories_canvas_right_click
    )
    self.categories_canvas.bind("<Motion>", self._on_categories_canvas_motion)
    self.categories_canvas.bind(
        "<Leave>", lambda _e: self._hide_category_tooltip()
    )

    bottom_left_bar = tk.Frame(parent, bg="#F8FAFC")
    bottom_left_bar.pack(fill="x", padx=8, pady=(0, 4))

    self.left_count_lbl = tk.Label(
        bottom_left_bar,
        text="0 hạng mục",
        font=("Segoe UI", 9),
        bg="#F8FAFC",
        fg="#475569",
    )
    self.left_count_lbl.pack(side="left")

    tk.Label(
        bottom_left_bar,
        text="(Rê chuột xem đầy đủ | Chuột phải Copy / Paste / Đổi nhóm)",
        font=("Segoe UI", 8, "italic"),
        bg="#F8FAFC",
        fg="#64748B",
    ).pack(side="right")

  def _build_right_panel(self, parent):
    top_detail = tk.Frame(parent, bg="#F1F5F9", padx=12, pady=8)
    top_detail.pack(fill="x")

    info_left = tk.Frame(top_detail, bg="#F1F5F9")
    info_left.pack(side="left", fill="both", expand=True)

    title_edit_row = tk.Frame(info_left, bg="#F1F5F9")
    title_edit_row.pack(fill="x")

    self.lbl_cat_prefix = tk.Label(
        title_edit_row,
        text="Hạng mục:",
        font=("Segoe UI", 12, "bold"),
        bg="#F1F5F9",
        fg="#0F172A",
    )
    self.lbl_cat_prefix.pack(side="left")

    self.category_name_var = tk.StringVar()
    self.category_name_entry = tk.Entry(
        title_edit_row,
        textvariable=self.category_name_var,
        font=("Segoe UI", 12, "bold"),
        fg="#0F172A",
        bg="#FFFFFF",
        relief="solid",
        borderwidth=1,
        width=22,
    )
    self.category_name_entry.pack(side="left", padx=(6, 8), fill="x", expand=True)
    self.category_name_entry.bind(
        "<Return>", lambda _e: self._on_save_category_info()
    )

    tk.Label(
        title_edit_row,
        text="Nhóm:",
        font=("Segoe UI", 9, "bold"),
        bg="#F1F5F9",
        fg="#1E3A8A",
    ).pack(side="left")
    self.category_group_var = tk.StringVar(value=DEFAULT_GROUP_NAME)
    self.category_group_cb = ttk.Combobox(
        title_edit_row,
        textvariable=self.category_group_var,
        values=[DEFAULT_GROUP_NAME],
        font=("Segoe UI", 9, "bold"),
        width=14,
    )
    self.category_group_cb.pack(side="left", padx=(4, 0))
    self.category_group_cb.bind(
        "<Return>", lambda _e: self._on_save_category_info()
    )

    note_row = tk.Frame(info_left, bg="#F1F5F9")
    note_row.pack(fill="x", pady=(6, 0))
    tk.Label(
        note_row,
        text="Ghi chú:",
        font=("Segoe UI", 9),
        bg="#F1F5F9",
        fg="#475569",
    ).pack(side="left")
    self.category_note_var = tk.StringVar()
    self.category_note_entry = tk.Entry(
        note_row,
        textvariable=self.category_note_var,
        font=("Segoe UI", 9),
        width=22,
    )
    self.category_note_entry.pack(side="left", padx=4)
    self.category_note_entry.bind(
        "<Return>", lambda _e: self._on_save_category_info()
    )

    self.current_important_var = tk.BooleanVar(value=False)
    self.current_important_chk = tk.Checkbutton(
        note_row,
        text="★ Quan trọng",
        variable=self.current_important_var,
        font=("Segoe UI", 9, "bold"),
        fg="#B45309",
        bg="#F1F5F9",
    )
    self.current_important_chk.pack(side="left", padx=4)

    self.btn_save_cat_info = tk.Button(
        note_row,
        text="Lưu cập nhật",
        font=("Segoe UI", 8, "bold"),
        bg="#DBEAFE",
        fg="#1E3A8A",
        padx=8,
        pady=2,
        command=self._on_save_category_info,
    )
    self.btn_save_cat_info.pack(side="left", padx=(2, 6))

    self.btn_attach_category = tk.Button(
        note_row,
        text="+ File hạng mục",
        font=("Segoe UI", 8, "bold"),
        bg="#FEF3C7",
        fg="#92400E",
        padx=8,
        pady=2,
        command=lambda: self._on_add_attachment_dialog(
            "category", self.selected_category_id
        ),
    )
    self.btn_attach_category.pack(side="left")

    self.cat_attachments_bar = tk.Frame(info_left, bg="#F1F5F9")
    self.cat_attachments_bar.pack(fill="x", pady=(4, 0))

    chart_box = tk.Frame(top_detail, bg="#F1F5F9")
    chart_box.pack(side="right", padx=(10, 0))

    self.lbl_progress_summary = tk.Label(
        chart_box,
        text="0.0% (0/0 nội dung)",
        font=("Segoe UI", 11, "bold"),
        bg="#F1F5F9",
        fg="#0F172A",
    )
    self.lbl_progress_summary.pack(anchor="e")

    self.progress_canvas = tk.Canvas(
        chart_box,
        width=240,
        height=28,
        bg="#E2E8F0",
        highlightthickness=1,
        highlightbackground="#94A3B8",
    )
    self.progress_canvas.pack(pady=(4, 0))
    self._draw_progress_chart(0.0)

    self.add_content_box = tk.LabelFrame(
        parent,
        text="Thêm nội dung",
        font=("Segoe UI", 10, "bold"),
        bg="#FFFFFF",
        fg="#0F172A",
        padx=10,
        pady=8,
    )
    self.add_content_box.pack(fill="x", padx=10, pady=(6, 4))

    self.input_split_row = tk.Frame(self.add_content_box, bg="#FFFFFF")
    self.input_split_row.grid(row=0, column=0, columnspan=6, sticky="ew")
    self.input_split_row.columnconfigure(0, weight=3)
    self.input_split_row.columnconfigure(1, weight=2)

    self.title_col_frame = tk.Frame(self.input_split_row, bg="#FFFFFF")
    self.title_col_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

    self.lbl_content_input = tk.Label(
        self.title_col_frame,
        text="Nội dung cần thêm:",
        font=("Segoe UI", 9, "bold"),
        bg="#FFFFFF",
        fg="#1E293B",
        anchor="w",
    )
    self.lbl_content_input.pack(fill="x", pady=(0, 2))

    text_wrap = tk.Frame(self.title_col_frame, bg="#FFFFFF")
    text_wrap.pack(fill="both", expand=True)

    self.content_title_text = tk.Text(
        text_wrap,
        font=("Segoe UI", 10),
        height=3,
        wrap="word",
        relief="solid",
        borderwidth=1,
    )
    content_scroll = ttk.Scrollbar(
        text_wrap, orient="vertical", command=self.content_title_text.yview
    )
    self.content_title_text.configure(yscrollcommand=content_scroll.set)
    self.content_title_text.pack(side="left", fill="both", expand=True)
    content_scroll.pack(side="right", fill="y")

    self.progress_col_frame = tk.Frame(self.input_split_row, bg="#FFFFFF")
    self.progress_col_frame.grid(row=0, column=1, sticky="nsew")

    self.lbl_progress_input = tk.Label(
        self.progress_col_frame,
        text="Tiến độ hiện tại:",
        font=("Segoe UI", 9, "bold"),
        bg="#FFFFFF",
        fg="#0369A1",
        anchor="w",
    )
    self.lbl_progress_input.pack(fill="x", pady=(0, 2))

    prog_wrap = tk.Frame(self.progress_col_frame, bg="#FFFFFF")
    prog_wrap.pack(fill="both", expand=True)

    self.content_progress_text = tk.Text(
        prog_wrap,
        font=("Segoe UI", 10),
        height=3,
        wrap="word",
        relief="solid",
        borderwidth=1,
    )
    prog_scroll = ttk.Scrollbar(
        prog_wrap, orient="vertical", command=self.content_progress_text.yview
    )
    self.content_progress_text.configure(yscrollcommand=prog_scroll.set)
    self.content_progress_text.pack(side="left", fill="both", expand=True)
    prog_scroll.pack(side="right", fill="y")

    self.content_title_text.bind(
        "<Control-Return>", lambda _e: self._on_submit_content_form()
    )
    self.content_title_text.bind(
        "<Escape>", lambda _e: self._exit_content_edit_mode()
    )
    self.content_progress_text.bind(
        "<Control-Return>", lambda _e: self._on_submit_content_form()
    )
    self.content_progress_text.bind(
        "<Escape>", lambda _e: self._exit_content_edit_mode()
    )

    self.meta_row = tk.Frame(self.add_content_box, bg="#FFFFFF")
    self.meta_row.grid(row=1, column=0, columnspan=6, sticky="ew", pady=(8, 0))

    self.lbl_due = tk.Label(
        self.meta_row, text="Kỳ hạn:", font=("Segoe UI", 9), bg="#FFFFFF"
    )
    self.lbl_due.pack(side="left")
    self.content_due_var = tk.StringVar(value=date.today().strftime("%d/%m/%Y"))
    self.content_due_entry = tk.Entry(
        self.meta_row,
        textvariable=self.content_due_var,
        font=("Segoe UI", 10),
        width=11,
    )
    self.content_due_entry.pack(side="left", padx=(4, 2))

    self.btn_pick_due_date = tk.Button(
        self.meta_row,
        text="📅",
        font=("Segoe UI", 8),
        padx=4,
        pady=1,
        command=lambda: DatePickerDialog(
            self.root, self.content_due_var, self.content_due_entry
        ),
    )
    self.btn_pick_due_date.pack(side="left", padx=(0, 10))

    self.lbl_remind = tk.Label(
        self.meta_row,
        text="Nhắc trước:",
        font=("Segoe UI", 9),
        bg="#FFFFFF",
    )
    self.lbl_remind.pack(side="left")
    self.content_remind_var = tk.StringVar(value="1")
    ttk.Combobox(
        self.meta_row,
        textvariable=self.content_remind_var,
        values=["0", "1", "2", "3", "5", "7", "10", "14"],
        font=("Segoe UI", 9),
        width=4,
    ).pack(side="left", padx=(4, 10))

    self.lbl_repeat = tk.Label(
        self.meta_row,
        text="Lặp lại:",
        font=("Segoe UI", 9),
        bg="#FFFFFF",
    )
    self.lbl_repeat.pack(side="left")
    self.content_repeat_var = tk.StringVar(value="Không lặp")
    ttk.Combobox(
        self.meta_row,
        textvariable=self.content_repeat_var,
        values=REPEAT_OPTIONS,
        state="readonly",
        font=("Segoe UI", 9),
        width=11,
    ).pack(side="left", padx=(4, 10))

    self.lbl_shortcut_hint = tk.Label(
        self.meta_row,
        text="(Ctrl+Enter thêm nhanh)",
        font=("Segoe UI", 8, "italic"),
        fg="#64748B",
        bg="#FFFFFF",
    )
    self.lbl_shortcut_hint.pack(side="left")

    self.btn_submit_content = tk.Button(
        self.meta_row,
        text="+ Thêm nội dung",
        font=("Segoe UI", 9, "bold"),
        bg="#2563EB",
        fg="white",
        padx=12,
        pady=3,
        command=self._on_submit_content_form,
    )
    self.btn_submit_content.pack(side="right")

    self.btn_cancel_edit_content = tk.Button(
        self.meta_row,
        text="Hủy sửa",
        font=("Segoe UI", 9, "bold"),
        bg="#E2E8F0",
        fg="#334155",
        padx=10,
        pady=3,
        command=self._exit_content_edit_mode,
    )

    self.add_content_box.columnconfigure(1, weight=1)

    list_header = tk.Frame(parent, bg="#FFFFFF", padx=10)
    list_header.pack(fill="x", pady=(2, 0))
    tk.Label(
        list_header,
        text=(
            "Danh sách nội dung (tích xong | đính kèm ảnh/video/file | chuột"
            " phải Copy/Paste):"
        ),
        font=("Segoe UI", 9, "bold"),
        bg="#FFFFFF",
        fg="#1E293B",
    ).pack(side="left")

    self.hide_done_contents_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        list_header,
        text="Ẩn mục đã xong",
        variable=self.hide_done_contents_var,
        font=("Segoe UI", 9),
        bg="#FFFFFF",
        fg="#475569",
        command=lambda: (
            self._load_category_detail(self.selected_category_id)
            if self.selected_category_id is not None
            else None
        ),
    ).pack(side="right")

    self.lbl_date_range_badge = tk.Label(
        list_header,
        text="",
        font=("Segoe UI", 8, "bold"),
        bg="#DBEAFE",
        fg="#1E3A8A",
        padx=6,
        pady=1,
    )
    self.lbl_date_range_badge.pack(side="right", padx=(0, 8))

    canvas_container = tk.Frame(parent, bg="#FFFFFF")
    canvas_container.pack(fill="both", expand=True, padx=10, pady=6)

    self.contents_canvas = tk.Canvas(
        canvas_container,
        bg="#FFFFFF",
        highlightthickness=1,
        highlightbackground="#E2E8F0",
    )
    self.contents_scrollbar = ttk.Scrollbar(
        canvas_container, orient="vertical", command=self.contents_canvas.yview
    )
    self.contents_inner_frame = tk.Frame(self.contents_canvas, bg="#FFFFFF")

    self.contents_inner_frame.bind(
        "<Configure>",
        lambda _e: self.contents_canvas.configure(
            scrollregion=self.contents_canvas.bbox("all")
        ),
    )
    self.contents_canvas_window = self.contents_canvas.create_window(
        (0, 0), window=self.contents_inner_frame, anchor="nw"
    )
    self.contents_canvas.bind(
        "<Configure>",
        lambda e: self.contents_canvas.itemconfig(
            self.contents_canvas_window, width=e.width
        ),
    )
    self.contents_canvas.configure(yscrollcommand=self.contents_scrollbar.set)

    self.contents_canvas.pack(side="left", fill="both", expand=True)
    self.contents_scrollbar.pack(side="right", fill="y")

    self.contents_canvas.bind(
        "<Button-3>", lambda e: self._on_content_right_click(e, None)
    )
    self.contents_inner_frame.bind(
        "<Button-3>", lambda e: self._on_content_right_click(e, None)
    )

    self.root.bind_all("<MouseWheel>", self._on_mousewheel, add="+")

  def _on_mousewheel(self, event):
    widget = self.root.winfo_containing(event.x_root, event.y_root)
    if widget is None:
      return
    curr = widget
    while curr is not None:
      if curr in (self.content_title_text, getattr(self, "content_progress_text", None)):
        return
      if curr == self.contents_canvas or curr == self.contents_inner_frame:
        self.contents_canvas.yview_scroll(
            int(-1 * (event.delta / 120)), "units"
        )
        break
      if curr == self.categories_canvas:
        self.categories_canvas.yview_scroll(
            int(-1 * (event.delta / 120)), "units"
        )
        break
      curr = getattr(curr, "master", None)

  # ==================== ĐỔI NHÓM HẠNG MỤC CÓ SẴN ====================

  def _prompt_change_category_group(self, category_id: int):
    cat_info = self.db.get_single_category_summary(category_id)
    if not cat_info:
      return
    groups = self.db.get_all_groups()
    dlg = tk.Toplevel(self.root)
    dlg.title("Gán / Đổi nhóm hạng mục")
    dlg.geometry("360x155")
    dlg.transient(self.root)
    dlg.grab_set()
    dlg.resizable(False, False)

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        dlg.iconbitmap(icon_path)
      except tk.TclError:
        pass

    tk.Label(
        dlg,
        text=f"Hạng mục: {cat_info['name']}",
        font=("Segoe UI", 10, "bold"),
        padx=12,
        pady=8,
        anchor="w",
    ).pack(fill="x")

    tk.Label(
        dlg,
        text="Chọn nhóm có sẵn hoặc nhập tên nhóm mới (VD: Công ty A, Cá nhân):",
        font=("Segoe UI", 9),
        padx=12,
        anchor="w",
    ).pack(fill="x")

    g_var = tk.StringVar(
        value=cat_info.get("group_name") or DEFAULT_GROUP_NAME
    )
    cb = ttk.Combobox(
        dlg, textvariable=g_var, values=groups, font=("Segoe UI", 10), width=32
    )
    cb.pack(padx=12, pady=8, fill="x")
    cb.focus_set()

    def apply_group():
      self.db.set_category_group(category_id, g_var.get())
      dlg.destroy()
      self.refresh_categories_list(select_category_id=category_id)

    cb.bind("<Return>", lambda _e: apply_group())

    btns = tk.Frame(dlg, padx=12)
    btns.pack(fill="x")
    tk.Button(
        btns,
        text="Lưu nhóm",
        font=("Segoe UI", 9, "bold"),
        bg="#2563EB",
        fg="white",
        padx=12,
        pady=3,
        command=apply_group,
    ).pack(side="right", padx=(6, 0))
    tk.Button(
        btns,
        text="Hủy",
        font=("Segoe UI", 9),
        padx=10,
        pady=3,
        command=dlg.destroy,
    ).pack(side="right")

    dlg.wait_window(dlg)

  # ==================== FILE ĐÍNH KÈM (MỞ / XEM ẢNH / GỠ) ====================

  def _on_add_attachment_dialog(self, owner_type: str, owner_id):
    if owner_id is None:
      messagebox.showwarning(
          "Chưa chọn mục", "Vui lòng chọn hạng mục hoặc nội dung trước."
      )
      return
    file_paths = filedialog.askopenfilenames(
        parent=self.root,
        title="Chọn file đính kèm (hình ảnh, video, tài liệu...)",
        filetypes=[
            ("Tất cả file", "*.*"),
            (
                "Hình ảnh",
                "*.png;*.jpg;*.jpeg;*.webp;*.bmp;*.gif",
            ),
            ("Video", "*.mp4;*.mkv;*.avi;*.mov;*.wmv;*.flv"),
            ("Tài liệu", "*.pdf;*.doc;*.docx;*.xls;*.xlsx;*.txt"),
        ],
    )
    if not file_paths:
      return
    added = 0
    for fp in file_paths:
      try:
        self.db.add_attachment(owner_type, owner_id, fp)
        added += 1
      except ValueError as exc:
        messagebox.showwarning("Bỏ qua file", str(exc))
    if added > 0 and self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)
      self._redraw_categories_canvas()

  def _open_attachment(self, att_row):
    att_id = att_row["id"]
    file_path = att_row["file_path"]

    if not file_path or not os.path.exists(file_path):
      relink = messagebox.askyesno(
          "Không tìm thấy file gốc",
          (
              f"File không còn ở đường dẫn:\n{file_path}\n\n"
              "Bạn có muốn chọn lại đường dẫn mới cho file này không?"
          ),
      )
      if relink:
        new_fp = filedialog.askopenfilename(
            parent=self.root,
            title="Chọn lại file gốc",
            initialfile=att_row["file_name"],
        )
        if new_fp and os.path.exists(new_fp):
          self.db.update_attachment_path(att_id, new_fp)
          file_path = new_fp
          if self.selected_category_id is not None:
            self._load_category_detail(self.selected_category_id)
        else:
          return
      else:
        return

    if is_image_file(file_path):
      ImagePreviewDialog(self.root, file_path)
    else:
      try:
        if sys.platform.startswith("win"):
          os.startfile(file_path)
      except OSError as exc:
        messagebox.showerror("Không thể mở file", str(exc))

  def _remove_attachment(self, attachment_id: int):
    ok = messagebox.askyesno(
        "Gỡ file đính kèm",
        "Chỉ gỡ liên kết file khỏi ứng dụng (không xóa file gốc trên máy). Tiếp tục?",
    )
    if not ok:
      return
    self.db.delete_attachment(attachment_id)
    if self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)
      self._redraw_categories_canvas()

  def _render_attachment_chips(self, parent_frame, owner_type: str, owner_id):
    for w in parent_frame.winfo_children():
      w.destroy()
    atts = self.db.get_attachments(owner_type, owner_id)
    if not atts:
      return

    for att in atts:
      fp = att["file_path"]
      fname = att["file_name"]
      exists = bool(fp and os.path.exists(fp))
      if is_image_file(fname):
        icon_prefix = "🖼"
      elif os.path.splitext(fname)[1].lower() in {
          ".mp4",
          ".mkv",
          ".avi",
          ".mov",
          ".wmv",
      }:
        icon_prefix = "🎬"
      else:
        icon_prefix = "📎"

      short_name = fname if len(fname) <= 22 else fname[:19] + "..."
      chip_bg = "#E0F2FE" if exists else "#FEE2E2"
      chip_fg = "#0369A1" if exists else "#B91C1C"

      chip = tk.Frame(parent_frame, bg=chip_bg, padx=4, pady=1)
      chip.pack(side="left", padx=(0, 4), pady=2)

      btn_open = tk.Button(
          chip,
          text=f"{icon_prefix} {short_name}",
          font=("Segoe UI", 8, "bold"),
          bg=chip_bg,
          fg=chip_fg,
          relief="flat",
          padx=2,
          pady=0,
          cursor="hand2",
          command=lambda r=att: self._open_attachment(r),
      )
      btn_open.pack(side="left")
      btn_open.bind(
          "<Enter>",
          lambda e, tip=f"{fname}\nĐường dẫn: {fp}": self.tooltip.show(
              tip, e.x_root, e.y_root
          ),
      )
      btn_open.bind("<Leave>", lambda _e: self.tooltip.hide())

      btn_del = tk.Button(
          chip,
          text="×",
          font=("Segoe UI", 8, "bold"),
          bg=chip_bg,
          fg="#64748B",
          relief="flat",
          padx=2,
          pady=0,
          command=lambda aid=att["id"]: self._remove_attachment(aid),
      )
      btn_del.pack(side="left")

  # ==================== LỌC KỲ HẠN & SAO LƯU DB ====================

  def _sync_date_filter_button(self):
    if self.date_filter_active:
      self.btn_toggle_date_filter.config(
          text="Hủy lọc",
          bg="#DC2626",
          activebackground="#B91C1C",
          fg="white",
          activeforeground="white",
      )
    else:
      self.btn_toggle_date_filter.config(
          text="Lọc",
          bg="#2563EB",
          activebackground="#1D4ED8",
          fg="white",
          activeforeground="white",
      )

  def _get_active_date_range(self, show_error: bool = False):
    if not self.date_filter_active:
      return (None, None)

    raw_from = self.date_from_var.get().strip()
    raw_to = self.date_to_var.get().strip()

    d_from = None
    d_to = None

    if raw_from:
      d_from = parse_vn_date(raw_from) or parse_iso_date(raw_from)
      if d_from is None:
        if show_error:
          messagebox.showwarning(
              "Ngày không hợp lệ",
              "Ngày bắt đầu ('Kỳ hạn từ') chưa đúng định dạng d/m/y.",
          )
        return (None, None)

    if raw_to:
      d_to = parse_vn_date(raw_to) or parse_iso_date(raw_to)
      if d_to is None:
        if show_error:
          messagebox.showwarning(
              "Ngày không hợp lệ",
              "Ngày kết thúc ('đến') chưa đúng định dạng d/m/y.",
          )
        return (None, None)

    if d_from is not None and d_to is not None and d_from > d_to:
      if show_error:
        messagebox.showwarning(
            "Khoảng ngày chưa hợp lệ",
            "'Kỳ hạn từ' không được lớn hơn ngày 'đến'.",
        )
      return (None, None)

    return (d_from, d_to)

  def _quick_filter_today(self):
    t = date.today().strftime("%d/%m/%Y")
    self.date_from_var.set(t)
    self.date_to_var.set(t)
    self._apply_date_filter()

  def _quick_filter_7_days(self):
    t = date.today()
    self.date_from_var.set(t.strftime("%d/%m/%Y"))
    self.date_to_var.set((t + timedelta(days=7)).strftime("%d/%m/%Y"))
    self._apply_date_filter()

  def _quick_filter_this_month(self):
    t = date.today()
    first_d = date(t.year, t.month, 1)
    if t.month == 12:
      next_first = date(t.year + 1, 1, 1)
    else:
      next_first = date(t.year, t.month + 1, 1)
    last_d = next_first - timedelta(days=1)
    self.date_from_var.set(first_d.strftime("%d/%m/%Y"))
    self.date_to_var.set(last_d.strftime("%d/%m/%Y"))
    self._apply_date_filter()

  def _quick_filter_overdue(self):
    yesterday = date.today() - timedelta(days=1)
    self.date_from_var.set("")
    self.date_to_var.set(yesterday.strftime("%d/%m/%Y"))
    self._apply_date_filter()

  def _on_toggle_date_filter_button(self):
    if self.date_filter_active:
      self.date_filter_active = False
      self._sync_date_filter_button()
      self.refresh_categories_list(select_category_id=self.selected_category_id)
    else:
      self._apply_date_filter()

  def _apply_date_filter(self):
    raw_from = self.date_from_var.get().strip()
    raw_to = self.date_to_var.get().strip()

    if not raw_from and not raw_to:
      self.date_filter_active = False
      self._sync_date_filter_button()
      self.refresh_categories_list(select_category_id=self.selected_category_id)
      return

    d_from = None
    d_to = None
    if raw_from:
      d_from = parse_vn_date(raw_from) or parse_iso_date(raw_from)
      if d_from is None:
        messagebox.showwarning(
            "Ngày không hợp lệ",
            "Ngày bắt đầu ('Kỳ hạn từ') chưa đúng định dạng d/m/y.",
        )
        return
    if raw_to:
      d_to = parse_vn_date(raw_to) or parse_iso_date(raw_to)
      if d_to is None:
        messagebox.showwarning(
            "Ngày không hợp lệ",
            "Ngày kết thúc ('đến') chưa đúng định dạng d/m/y.",
        )
        return
    if d_from is not None and d_to is not None and d_from > d_to:
      messagebox.showwarning(
          "Khoảng ngày chưa hợp lệ",
          "'Kỳ hạn từ' không được lớn hơn ngày 'đến'.",
      )
      return

    self.date_filter_active = True
    self._sync_date_filter_button()
    self.refresh_categories_list(select_category_id=self.selected_category_id)

  def _on_include_done_date_toggled(self):
    if self.date_filter_active:
      self._apply_date_filter()

  # ==================== CHẾ ĐỘ SỬA TRỰC TIẾP (INLINE) NỘI DUNG ====================

  def _enter_content_edit_mode(self, content_row, idx_label: int):
    self.selected_content_id = content_row["id"]
    self.editing_content_id = content_row["id"]

    edit_bg = "#FFFBEB"
    self.add_content_box.config(
        text=f"Đang sửa nội dung #{idx_label}",
        bg=edit_bg,
        fg="#B45309",
    )
    self.input_split_row.config(bg=edit_bg)
    self.title_col_frame.config(bg=edit_bg)
    self.progress_col_frame.config(bg=edit_bg)
    self.lbl_content_input.config(
        text="Sửa nội dung:", bg=edit_bg, fg="#92400E"
    )
    self.lbl_progress_input.config(
        text="Sửa tiến độ:", bg=edit_bg, fg="#92400E"
    )
    self.meta_row.config(bg=edit_bg)
    self.lbl_due.config(bg=edit_bg)
    self.lbl_remind.config(bg=edit_bg)
    self.lbl_repeat.config(bg=edit_bg)
    self.lbl_shortcut_hint.config(
        text="(Ctrl+Enter lưu | Esc hủy)",
        bg=edit_bg,
        fg="#B45309",
    )

    self.content_title_text.delete("1.0", "end")
    self.content_title_text.insert("1.0", content_row["title"])
    self.content_progress_text.delete("1.0", "end")
    cur_prog = content_row["progress"] if "progress" in content_row.keys() and content_row["progress"] else ""
    self.content_progress_text.insert("1.0", cur_prog)
    self.content_due_var.set(format_vn_date(content_row["due_date"]))
    self.content_remind_var.set(str(content_row["remind_days"]))
    rep = (
        content_row["repeat_type"]
        if "repeat_type" in content_row.keys()
        else "Không lặp"
    )
    self.content_repeat_var.set(rep if rep in REPEAT_OPTIONS else "Không lặp")

    self.btn_submit_content.config(
        text="Lưu sửa đổi",
        bg="#16A34A",
        fg="white",
    )
    if not self.btn_cancel_edit_content.winfo_ismapped():
      self.btn_cancel_edit_content.pack(side="right", padx=(0, 6))

    self.content_title_text.focus_set()
    self.content_title_text.mark_set("insert", "end")

    if self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)

  def _exit_content_edit_mode(self, reload_detail: bool = True):
    was_editing = self.editing_content_id is not None
    self.editing_content_id = None

    normal_bg = "#FFFFFF"
    self.add_content_box.config(
        text="Thêm nội dung",
        bg=normal_bg,
        fg="#0F172A",
    )
    self.input_split_row.config(bg=normal_bg)
    self.title_col_frame.config(bg=normal_bg)
    self.progress_col_frame.config(bg=normal_bg)
    self.lbl_content_input.config(
        text="Nội dung cần thêm:", bg=normal_bg, fg="#1E293B"
    )
    self.lbl_progress_input.config(
        text="Tiến độ hiện tại:", bg=normal_bg, fg="#0369A1"
    )
    self.meta_row.config(bg=normal_bg)
    self.lbl_due.config(bg=normal_bg)
    self.lbl_remind.config(bg=normal_bg)
    self.lbl_repeat.config(bg=normal_bg)
    self.lbl_shortcut_hint.config(
        text="(Ctrl+Enter thêm nhanh)",
        bg=normal_bg,
        fg="#64748B",
    )

    self.content_title_text.delete("1.0", "end")
    self.content_progress_text.delete("1.0", "end")
    self.content_due_var.set(date.today().strftime("%d/%m/%Y"))
    self.content_remind_var.set("1")
    self.content_repeat_var.set("Không lặp")

    self.btn_submit_content.config(
        text="+ Thêm nội dung",
        bg="#2563EB",
        fg="white",
    )
    if self.btn_cancel_edit_content.winfo_ismapped():
      self.btn_cancel_edit_content.pack_forget()

    if was_editing and reload_detail and self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)

  # ==================== COPY / PASTE HẠNG MỤC & NỘI DUNG ====================

  def _copy_category(self, category_id: int):
    cat_info = self.db.get_single_category_summary(category_id)
    if not cat_info:
      return
    tasks = self.db.get_contents_for_category(category_id)
    cat_atts = [
        a["file_path"] for a in self.db.get_attachments("category", category_id)
    ]
    task_snapshots = []
    for t in tasks:
      t_atts = [
          a["file_path"] for a in self.db.get_attachments("task", t["id"])
      ]
      task_snapshots.append({
          "title": t["title"],
          "progress": t["progress"] if "progress" in t.keys() and t["progress"] else "",
          "due_date": t["due_date"],
          "remind_days": int(t["remind_days"]),
          "repeat_type": (
              t["repeat_type"] if "repeat_type" in t.keys() else "Không lặp"
          ),
          "is_done": bool(t["is_done"]),
          "attachments": t_atts,
      })

    self.copied_category_snapshot = {
        "name": cat_info["name"],
        "group_name": cat_info.get("group_name") or DEFAULT_GROUP_NAME,
        "note": cat_info["note"],
        "is_important": bool(cat_info["is_important"]),
        "attachments": cat_atts,
        "tasks": task_snapshots,
    }

  def _paste_category(self):
    if not self.copied_category_snapshot:
      return
    new_cat_id = self.db.clone_category_from_snapshot(
        self.copied_category_snapshot
    )
    self._exit_content_edit_mode(reload_detail=False)
    self.refresh_categories_list(select_category_id=new_cat_id)

  def _get_display_row_at_y(self, cy: float):
    acc_y = 0.0
    for item in self.left_display_rows:
      h = self.GROUP_HDR_H if item["kind"] == "group" else self.ROW_H
      if acc_y <= cy < acc_y + h:
        return item
      acc_y += h
    return None

  def _on_categories_canvas_right_click(self, event):
    self._hide_category_tooltip()
    cy = self.categories_canvas.canvasy(event.y)
    disp = self._get_display_row_at_y(cy)
    clicked_cat = (
        disp["data"] if (disp and disp["kind"] == "category") else None
    )

    if clicked_cat is not None:
      if self.selected_category_id != clicked_cat["id"]:
        self._exit_content_edit_mode(reload_detail=False)
        self.selected_content_id = None
        self.selected_category_id = clicked_cat["id"]
        self._redraw_categories_canvas()
        self._load_category_detail(self.selected_category_id)

    menu = tk.Menu(self.root, tearoff=0, font=("Segoe UI", 9))

    if clicked_cat is not None:
      menu.add_command(
          label="Copy",
          command=lambda cid=clicked_cat["id"]: self._copy_category(cid),
      )
      menu.add_command(
          label="Đổi nhóm...",
          command=lambda cid=clicked_cat["id"]: (
              self._prompt_change_category_group(cid)
          ),
      )
    else:
      menu.add_command(label="Copy", state="disabled")
      menu.add_command(label="Đổi nhóm...", state="disabled")

    menu.add_separator()

    if self.copied_category_snapshot is not None:
      menu.add_command(label="Paste", command=self._paste_category)
    else:
      menu.add_command(label="Paste", state="disabled")

    try:
      menu.tk_popup(event.x_root, event.y_root)
    finally:
      menu.grab_release()

  def _copy_content(self, content_row):
    t_atts = [
        a["file_path"]
        for a in self.db.get_attachments("task", content_row["id"])
    ]
    self.copied_content_snapshot = {
        "title": content_row["title"],
        "progress": content_row["progress"] if "progress" in content_row.keys() and content_row["progress"] else "",
        "due_date": content_row["due_date"],
        "remind_days": int(content_row["remind_days"]),
        "repeat_type": (
            content_row["repeat_type"]
            if "repeat_type" in content_row.keys()
            else "Không lặp"
        ),
        "is_done": bool(content_row["is_done"]),
        "attachments": t_atts,
    }

  def _paste_content(self):
    if (
        self.copied_content_snapshot is None
        or self.selected_category_id is None
    ):
      return
    self.db.add_content_from_snapshot(
        self.selected_category_id, self.copied_content_snapshot
    )
    self.refresh_categories_list(select_category_id=self.selected_category_id)

  def _on_content_right_click(self, event, content_row=None):
    menu = tk.Menu(self.root, tearoff=0, font=("Segoe UI", 9))

    if content_row is not None:
      self._select_content_row(content_row["id"])
      menu.add_command(
          label="Copy",
          command=lambda r=content_row: self._copy_content(r),
      )
    else:
      menu.add_command(label="Copy", state="disabled")

    menu.add_separator()

    if (
        self.copied_content_snapshot is not None
        and self.selected_category_id is not None
    ):
      menu.add_command(label="Paste", command=self._paste_content)
    else:
      menu.add_command(label="Paste", state="disabled")

    try:
      menu.tk_popup(event.x_root, event.y_root)
    finally:
      menu.grab_release()
    return "break"

  def _select_content_row(self, content_id: int):
    if self.selected_content_id == content_id:
      return
    self.selected_content_id = content_id
    if self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)

  def _bind_row_interactions_recursive(self, widget, content_row):
    if not isinstance(widget, (tk.Button, tk.Checkbutton)):
      widget.bind(
          "<Button-1>",
          lambda _e, cid=content_row["id"]: self._select_content_row(cid),
          add="+",
      )
    if not isinstance(widget, tk.Button):
      widget.bind(
          "<Button-3>",
          lambda e, r=content_row: self._on_content_right_click(e, r),
      )
    for child in widget.winfo_children():
      self._bind_row_interactions_recursive(child, content_row)

  # ==================== VẼ BIỂU ĐỒ & BẢNG BÊN TRÁI (4 CỘT + PHÂN NHÓM) ====================

  def _draw_progress_chart(self, pct: float):
    c = self.progress_canvas
    c.delete("all")
    w = int(c["width"])
    h = int(c["height"])
    fill_color = pct_to_green_yellow_hex(pct)
    fill_w = int(round((clamp(pct, 0.0, 100.0) / 100.0) * w))

    if fill_w > 0:
      c.create_rectangle(0, 0, fill_w, h, fill=fill_color, outline="")

    for step in range(1, 10):
      x_mark = int(round(w * (step / 10.0)))
      c.create_line(x_mark, 0, x_mark, h, fill="#94A3B8", dash=(2, 2))

    c.create_text(
        w // 2,
        h // 2,
        text=f"{pct:.1f}%",
        font=("Segoe UI", 10, "bold"),
        fill="#0F172A",
    )

  def _compute_left_col_widths(self, total_width: int):
    alert_w = 122
    prog_w = 104
    usable = max(total_width - alert_w - prog_w, 260)
    cat_w = max(int(usable * 0.48), 130)
    note_w = max(usable - cat_w, 130)
    return cat_w, note_w, prog_w, alert_w

  def _sync_left_header_widths(
      self, cat_w: int, note_w: int, prog_w: int, alert_w: int
  ):
    self.hdr_cat_lbl.place(x=0, y=0, width=cat_w, height=28)
    self.hdr_note_lbl.place(x=cat_w, y=0, width=note_w, height=28)
    self.hdr_prog_lbl.place(x=cat_w + note_w, y=0, width=prog_w, height=28)
    self.hdr_alert_lbl.place(
        x=cat_w + note_w + prog_w, y=0, width=alert_w, height=28
    )

  def _build_left_display_rows(self):
    """Tạo danh sách dòng hiển thị (có thể kèm dòng tiêu đề phân tách theo nhóm)."""
    rows = []
    use_sections = (
        hasattr(self, "group_by_sections_var")
        and bool(self.group_by_sections_var.get())
        and (self.group_filter_var.get() == "Tất cả nhóm")
    )

    if not use_sections:
      for cat in self.visible_categories:
        rows.append({"kind": "category", "data": cat})
      return rows

    grouped = {}
    order = []
    for cat in self.visible_categories:
      g_name = (cat.get("group_name") or DEFAULT_GROUP_NAME).strip() or DEFAULT_GROUP_NAME
      if g_name not in grouped:
        grouped[g_name] = []
        order.append(g_name)
      grouped[g_name].append(cat)

    # Đưa nhóm mặc định 'Chung' lên đầu nếu có, các nhóm khác theo thứ tự xuất hiện/tên
    ordered_groups = []
    if DEFAULT_GROUP_NAME in grouped:
      ordered_groups.append(DEFAULT_GROUP_NAME)
    for g in order:
      if g != DEFAULT_GROUP_NAME:
        ordered_groups.append(g)

    for g_name in ordered_groups:
      items = grouped[g_name]
      rows.append({
          "kind": "group",
          "group_name": g_name,
          "count": len(items),
      })
      for cat in items:
        rows.append({"kind": "category", "data": cat})

    return rows

  def _redraw_categories_canvas(self):
    c = self.categories_canvas
    c.delete("all")

    self.left_display_rows = self._build_left_display_rows()

    width = max(c.winfo_width(), 520)
    total_h = 0
    for item in self.left_display_rows:
      total_h += (
          self.GROUP_HDR_H if item["kind"] == "group" else self.ROW_H
      )
    total_h = max(total_h, 10)
    c.configure(scrollregion=(0, 0, width, total_h))

    cat_w, note_w, prog_w, alert_w = self._compute_left_col_widths(width)
    self._sync_left_header_widths(cat_w, note_w, prog_w, alert_w)

    x_cat_end = cat_w
    x_note_end = cat_w + note_w
    x_prog_end = cat_w + note_w + prog_w
    x_alert_end = cat_w + note_w + prog_w + alert_w
    self.category_col_bounds = (0, x_cat_end, x_note_end, x_prog_end, x_alert_end)

    max_cat_chars = max(int(cat_w // 8), 10)
    max_note_chars = max(int(note_w // 8), 10)

    y_cursor = 0
    cat_row_idx = 0

    for item in self.left_display_rows:
      if item["kind"] == "group":
        h = self.GROUP_HDR_H
        y0 = y_cursor
        y1 = y0 + h
        c.create_rectangle(0, y0, width, y1, fill="#E2E8F0", outline="#CBD5E1")
        c.create_text(
            10,
            (y0 + y1) // 2,
            text=f"▾ NHÓM: {item['group_name']} ({item['count']})",
            font=("Segoe UI", 8, "bold"),
            fill="#1E3A8A",
            anchor="w",
        )
        y_cursor = y1
        continue

      cat = item["data"]
      h = self.ROW_H
      y0 = y_cursor
      y1 = y0 + h
      y_cursor = y1

      is_selected = cat["id"] == self.selected_category_id
      is_imp = bool(cat.get("is_important"))
      att_cnt = int(cat.get("attachment_count", 0))

      if is_selected:
        row_bg = "#DBEAFE"
      elif is_imp:
        row_bg = "#FFFBEB"
      else:
        row_bg = "#FFFFFF" if cat_row_idx % 2 == 0 else "#F8FAFC"
      cat_row_idx += 1

      # Cột 1: Hạng mục
      c.create_rectangle(0, y0, x_cat_end, y1, fill=row_bg, outline="#E2E8F0")
      raw_name = cat["name"]
      att_suffix = f" [📎{att_cnt}]" if att_cnt > 0 else ""
      display_name = (
          f"★ {raw_name}{att_suffix}" if is_imp else f"{raw_name}{att_suffix}"
      )
      if len(display_name) > max_cat_chars:
        display_name = display_name[: max_cat_chars - 3] + "..."

      text_color = "#B91C1C" if is_imp else "#0F172A"
      font_weight = "bold" if (is_selected or is_imp) else "normal"
      c.create_text(
          8,
          (y0 + y1) // 2,
          text=display_name,
          font=("Segoe UI", 9, font_weight),
          fill=text_color,
          anchor="w",
      )

      # Cột 2: Ghi chú
      c.create_rectangle(
          x_cat_end, y0, x_note_end, y1, fill=row_bg, outline="#E2E8F0"
      )
      raw_note = (cat.get("note") or "").strip()
      display_note = raw_note
      if len(display_note) > max_note_chars:
        display_note = display_note[: max_note_chars - 3] + "..."
      c.create_text(
          x_cat_end + 6,
          (y0 + y1) // 2,
          text=display_note,
          font=("Segoe UI", 9),
          fill="#334155" if raw_note else "#94A3B8",
          anchor="w",
      )

      # Cột 3: Tiến độ
      c.create_rectangle(
          x_note_end, y0, x_prog_end, y1, fill="#F1F5F9", outline="#E2E8F0"
      )

      bar_pad_x = 6
      bar_pad_y = 6
      bx0 = x_note_end + bar_pad_x
      bx1 = x_prog_end - bar_pad_x
      by0 = y0 + bar_pad_y
      by1 = y1 - bar_pad_y
      bar_w = max(bx1 - bx0, 10)

      pct = cat["pct"]
      fill_color = pct_to_green_yellow_hex(pct)
      fill_w = int(round((clamp(pct, 0.0, 100.0) / 100.0) * bar_w))

      c.create_rectangle(bx0, by0, bx1, by1, fill="#E2E8F0", outline="#CBD5E1")
      if fill_w > 0:
        c.create_rectangle(
            bx0, by0, bx0 + fill_w, by1, fill=fill_color, outline=""
        )

      c.create_text(
          (bx0 + bx1) // 2,
          (by0 + by1) // 2,
          text=f"{pct:.0f}%",
          font=("Segoe UI", 9, "bold"),
          fill="#0F172A",
      )

      # Cột 4: Nhắc nhở
      has_alert = cat["alert_count"] > 0
      alert_bg = "#FEE2E2" if has_alert else "#FFFFFF"
      c.create_rectangle(
          x_prog_end, y0, x_alert_end, y1, fill=alert_bg, outline="#E2E8F0"
      )

      if has_alert:
        if cat["overdue_count"] > 0:
          alert_txt = (
              f"Quá hạn {cat['overdue_count']} / Nhắc {cat['alert_count']}"
          )
        else:
          alert_txt = f"Nhắc {cat['alert_count']} nội dung"
        c.create_text(
            (x_prog_end + x_alert_end) // 2,
            (y0 + y1) // 2,
            text=alert_txt,
            font=("Segoe UI", 8, "bold"),
            fill="#DC2626",
        )

  def _hide_category_tooltip(self):
    self._last_hovered_cat_idx = None
    if hasattr(self, "tooltip"):
      self.tooltip.hide()

  def _on_categories_canvas_motion(self, event):
    cy = self.categories_canvas.canvasy(event.y)
    disp = self._get_display_row_at_y(cy)
    if not disp or disp["kind"] != "category":
      self._hide_category_tooltip()
      return

    cat = disp["data"]
    due_txt = (
        cat["earliest_pending_due"].strftime("%d/%m/%Y")
        if cat.get("earliest_pending_due")
        else "Không có"
    )
    att_txt = (
        f"\nFile đính kèm: {cat['attachment_count']} file"
        if cat.get("attachment_count", 0) > 0
        else ""
    )
    tip_text = (
        f"Hạng mục: {cat['name']}\n"
        f"Nhóm: {cat.get('group_name', DEFAULT_GROUP_NAME)}\n"
        f"Ghi chú: {cat.get('note') or '(Trống)'}\n"
        f"Tiến độ: {cat['pct']:.1f}% ({cat['done_items']}/{cat['total_items']})\n"
        f"Hạn gần nhất: {due_txt}{att_txt}"
    )
    self._last_hovered_cat_idx = cat["id"]
    self.tooltip.show(tip_text, event.x_root, event.y_root)

  def _on_categories_canvas_click(self, event):
    cy = self.categories_canvas.canvasy(event.y)
    disp = self._get_display_row_at_y(cy)
    if not disp:
      return
    if disp["kind"] == "category":
      cat = disp["data"]
      if self.selected_category_id != cat["id"]:
        self._exit_content_edit_mode(reload_detail=False)
        self.selected_content_id = None
      self.selected_category_id = cat["id"]
      self._redraw_categories_canvas()
      self._load_category_detail(self.selected_category_id)

  def _sync_group_comboboxes(self):
    all_groups = self.db.get_all_groups()
    if hasattr(self, "new_group_cb"):
      self.new_group_cb["values"] = all_groups
    if hasattr(self, "category_group_cb"):
      self.category_group_cb["values"] = all_groups
    if hasattr(self, "group_filter_cb"):
      cur_filter = self.group_filter_var.get()
      filter_vals = ["Tất cả nhóm"] + all_groups
      self.group_filter_cb["values"] = filter_vals
      if cur_filter not in filter_vals:
        self.group_filter_var.set("Tất cả nhóm")

  def refresh_categories_list(self, select_category_id=None):
    self._hide_category_tooltip()
    self._sync_group_comboboxes()

    search_txt = self.search_var.get()
    mode_label = self.search_mode_label_var.get()
    if mode_label == "Theo ghi chú":
      search_mode = "note"
    elif mode_label == "Theo nội dung":
      search_mode = "content"
    else:
      search_mode = "category"

    group_filter = self.group_filter_var.get()
    only_alerts = self.only_alerts_var.get()
    only_important = self.only_important_var.get()

    d_from, d_to = self._get_active_date_range(show_error=False)
    inc_done = self.include_done_in_date_var.get()

    rows = self.db.get_categories_summary(
        search_text=search_txt,
        search_mode=search_mode,
        group_filter=group_filter,
        only_alerts=only_alerts,
        only_important=only_important,
        date_from=d_from,
        date_to=d_to,
        include_done_in_date_filter=inc_done,
    )

    prev_selected = self.selected_category_id

    self.visible_categories = rows
    self.category_id_to_idx = {r["id"]: i for i, r in enumerate(rows)}
    self.left_count_lbl.config(text=f"Hiển thị {len(rows)} hạng mục")

    if (
        select_category_id is not None
        and select_category_id in self.category_id_to_idx
    ):
      self.selected_category_id = select_category_id
    elif rows:
      self.selected_category_id = rows[0]["id"]
    else:
      self.selected_category_id = None
    self.selected_content_id = None

    if self.selected_category_id != prev_selected:
      self.selected_content_id = None
      self._exit_content_edit_mode(reload_detail=False)

    self._redraw_categories_canvas()

    if self.selected_category_id is not None:
      self._load_category_detail(self.selected_category_id)
    else:
      self._clear_right_panel()

  def _clear_right_panel(self):
    self.selected_content_id = None
    self._exit_content_edit_mode(reload_detail=False)
    self.lbl_cat_prefix.config(text="Hạng mục:", fg="#0F172A")
    self.category_name_var.set("")
    self.category_name_entry.config(state="disabled")
    self.category_group_var.set(DEFAULT_GROUP_NAME)
    self.category_group_cb.config(state="disabled")
    self.category_note_var.set("")
    self.category_note_entry.config(state="disabled")
    self.current_important_var.set(False)
    self.current_important_chk.config(state="disabled")
    self.btn_save_cat_info.config(state="disabled")
    self.btn_attach_category.config(state="disabled")
    for w in self.cat_attachments_bar.winfo_children():
      w.destroy()
    self.lbl_progress_summary.config(text="0.0% (0/0 nội dung)")
    self._draw_progress_chart(0.0)
    for w in self.contents_inner_frame.winfo_children():
      w.destroy()

  def _load_category_detail(self, category_id: int):
    cat_info = self.db.get_single_category_summary(category_id)
    if not cat_info:
      self._clear_right_panel()
      return

    self.category_name_entry.config(state="normal")
    self.category_group_cb.config(state="normal")
    self.category_note_entry.config(state="normal")
    self.current_important_chk.config(state="normal")
    self.btn_save_cat_info.config(state="normal")
    self.btn_attach_category.config(state="normal")

    is_imp = bool(cat_info.get("is_important"))
    self.lbl_cat_prefix.config(
        text="★ Hạng mục:" if is_imp else "Hạng mục:",
        fg="#B91C1C" if is_imp else "#0F172A",
    )
    self.category_name_var.set(cat_info["name"])
    self.category_name_entry.config(fg="#B91C1C" if is_imp else "#0F172A")
    self.category_group_var.set(
        cat_info.get("group_name") or DEFAULT_GROUP_NAME
    )
    self.category_note_var.set(cat_info["note"])
    self.current_important_var.set(is_imp)

    self._render_attachment_chips(
        self.cat_attachments_bar, "category", category_id
    )

    pct = cat_info["pct"]
    done_t = cat_info["done_items"]
    total_t = cat_info["total_items"]
    self.lbl_progress_summary.config(
        text=f"{pct:.1f}% ({done_t}/{total_t} nội dung)"
    )
    self._draw_progress_chart(pct)

    for w in self.contents_inner_frame.winfo_children():
      w.destroy()
    self.content_checkbox_vars.clear()

    d_from, d_to = self._get_active_date_range(show_error=False)
    inc_done = self.include_done_in_date_var.get()
    hide_done = self.hide_done_contents_var.get()
    search_txt = self.search_var.get().strip().lower()
    highlight_content_search = (
        self.search_mode_label_var.get() == "Theo nội dung" and bool(search_txt)
    )

    if d_from is not None or d_to is not None:
      f_str = d_from.strftime("%d/%m/%Y") if d_from else "..."
      t_str = d_to.strftime("%d/%m/%Y") if d_to else "..."
      self.lbl_date_range_badge.config(text=f"Lọc kỳ hạn: {f_str} → {t_str}")
    else:
      self.lbl_date_range_badge.config(text="")

    all_contents = self.db.get_contents_for_category(category_id)
    contents = []
    for item in all_contents:
      if hide_done and item["is_done"]:
        continue
      if d_from is not None or d_to is not None:
        due_d = parse_iso_date(item["due_date"])
        in_from = (d_from is None) or (due_d is not None and due_d >= d_from)
        in_to = (d_to is None) or (due_d is not None and due_d <= d_to)
        done_ok = inc_done or (not item["is_done"])
        if not (in_from and in_to and done_ok):
          continue
      contents.append(item)

    if not contents:
      empty_msg = (
          "Không có nội dung nào phù hợp với bộ lọc kỳ hạn/trạng thái hiện tại."
          if (d_from is not None or d_to is not None or hide_done)
          else (
              "Chưa có nội dung nào cho hạng mục này. Hãy nhập ở khung 'Thêm"
              " nội dung' phía trên (hoặc chuột phải để Paste)."
          )
      )
      empty_lbl = tk.Label(
          self.contents_inner_frame,
          text=empty_msg,
          font=("Segoe UI", 10, "italic"),
          fg="#64748B",
          bg="#FFFFFF",
          pady=20,
      )
      empty_lbl.pack(anchor="w", padx=12)
      empty_lbl.bind(
          "<Button-3>", lambda e: self._on_content_right_click(e, None)
      )
      return

    today = date.today()
    for idx, t in enumerate(contents, start=1):
      is_done = bool(t["is_done"])
      is_editing_this = self.editing_content_id == t["id"]
      is_selected_this = self.selected_content_id == t["id"]
      remind_days = int(t["remind_days"])
      repeat_type = (
          t["repeat_type"] if "repeat_type" in t.keys() else "Không lặp"
      )
      task_progress = (
          (t["progress"] or "").strip() if "progress" in t.keys() else ""
      )
      is_search_hit = highlight_content_search and (
          (search_txt in (t["title"] or "").lower())
          or (search_txt in task_progress.lower())
      )

      has_alert, _is_over, _prio, days_left, _st = get_task_alert_info(
          t["due_date"], remind_days, is_done, today
      )

      badge_text = ""
      badge_fg = "#475569"
      row_bg = "#F8FAFC" if not is_done else "#F1F5F9"
      border_color = "#E2E8F0"
      border_thick = 1

      if is_search_hit and not is_done:
        row_bg = "#ECFDF5"
        border_color = "#10B981"
        border_thick = 2

      if has_alert and days_left is not None:
        if days_left < 0:
          badge_text = f"[Quá hạn {abs(days_left)} ngày]"
        elif days_left == 0:
          badge_text = "[Hạn hôm nay]"
        else:
          badge_text = f"[Nhắc: còn {days_left} ngày]"
        badge_fg = "#DC2626"
        row_bg = "#FEF2F2"

      if is_selected_this and not is_editing_this:
        row_bg = "#DBEAFE"
        border_color = "#3B82F6"
        border_thick = 2

      if is_editing_this:
        row_bg = "#FFFBEB"
        border_color = "#F59E0B"
        border_thick = 2

      row_frame = tk.Frame(
          self.contents_inner_frame,
          bg=row_bg,
          highlightthickness=border_thick,
          highlightbackground=border_color,
          padx=8,
          pady=6,
      )
      row_frame.pack(fill="x", padx=4, pady=3)

      top_line = tk.Frame(row_frame, bg=row_bg)
      top_line.pack(fill="x")

      var = tk.BooleanVar(value=is_done)
      self.content_checkbox_vars.append(var)

      chk = tk.Checkbutton(
          top_line,
          variable=var,
          bg=row_bg,
          activebackground=row_bg,
          command=lambda cid=t["id"], v=var: self._on_toggle_content(
              cid, v.get()
          ),
      )
      chk.pack(side="left", anchor="n", pady=2)

      title_font = (
          ("Segoe UI", 10, "overstrike")
          if is_done
          else ("Segoe UI", 10, "bold")
      )
      title_fg = "#94A3B8" if is_done else "#0F172A"
      tk.Label(
          top_line,
          text=f"{idx}. {t['title']}",
          font=title_font,
          fg=title_fg,
          bg=row_bg,
          anchor="w",
          justify="left",
          wraplength=420,
      ).pack(side="left", padx=(4, 8), fill="x", expand=True)

      if is_editing_this:
        tk.Label(
            top_line,
            text="[Đang sửa]",
            font=("Segoe UI", 8, "bold"),
            fg="#B45309",
            bg=row_bg,
        ).pack(side="left", padx=3)

      if badge_text:
        tk.Label(
            top_line,
            text=badge_text,
            font=("Segoe UI", 8, "bold"),
            fg=badge_fg,
            bg=row_bg,
        ).pack(side="left", padx=4)

      repeat_badge = (
          f" | 🔁 {repeat_type}" if repeat_type != "Không lặp" else ""
      )
      tk.Label(
          top_line,
          text=(
              f"Hạn: {format_vn_date(t['due_date'])} | Nhắc:"
              f" {remind_days}d{repeat_badge}"
          ),
          font=("Segoe UI", 8),
          fg="#475569",
          bg=row_bg,
      ).pack(side="left", padx=6)

      tk.Button(
          top_line,
          text="+ File",
          font=("Segoe UI", 8, "bold"),
          bg="#FEF3C7",
          fg="#92400E",
          padx=6,
          pady=1,
          command=lambda cid=t["id"]: self._on_add_attachment_dialog(
              "task", cid
          ),
      ).pack(side="left", padx=2)

      tk.Button(
          top_line,
          text="Tiến độ",
          font=("Segoe UI", 8, "bold"),
          bg="#E0F2FE",
          fg="#0369A1",
          padx=6,
          pady=1,
          command=lambda row=t, i=idx: self._open_quick_progress_dialog(row, i),
      ).pack(side="left", padx=2)

      tk.Button(
          top_line,
          text="Sửa",
          font=("Segoe UI", 8, "bold"),
          bg="#FDE68A" if is_editing_this else "#E0E7FF",
          fg="#92400E" if is_editing_this else "#1E3A8A",
          padx=7,
          pady=1,
          command=lambda row=t, i=idx: self._enter_content_edit_mode(row, i),
      ).pack(side="left", padx=2)

      tk.Button(
          top_line,
          text="Xóa",
          font=("Segoe UI", 8, "bold"),
          bg="#FEE2E2",
          fg="#991B1B",
          padx=7,
          pady=1,
          command=lambda cid=t["id"]: self._on_delete_content(cid),
      ).pack(side="left", padx=2)

      if task_progress:
        prog_line = tk.Frame(row_frame, bg=row_bg)
        prog_line.pack(fill="x", padx=(28, 6), pady=(2, 0))
        tk.Label(
            prog_line,
            text=f"▸ Tiến độ: {task_progress}",
            font=("Segoe UI", 9, "italic"),
            fg="#0369A1",
            bg=row_bg,
            anchor="w",
            justify="left",
            wraplength=560,
        ).pack(fill="x", anchor="w")

      task_atts = self.db.get_attachments("task", t["id"])
      if task_atts:
        att_line = tk.Frame(row_frame, bg=row_bg)
        att_line.pack(fill="x", padx=(24, 0), pady=(3, 0))
        self._render_attachment_chips(att_line, "task", t["id"])

      self._bind_row_interactions_recursive(row_frame, t)

  # ==================== THAO TÁC CRUD HẠNG MỤC & NỘI DUNG ====================

  def _on_add_category(self):
    try:
      new_id = self.db.add_category(
          self.new_category_var.get(),
          group_name=self.new_group_var.get(),
          note=self.new_note_var.get(),
          is_important=self.new_important_var.get(),
      )
    except ValueError as e:
      messagebox.showwarning("Thông báo", str(e))
      return
    self.new_category_var.set("")
    self.new_note_var.set("")
    self.new_important_var.set(False)
    self._exit_content_edit_mode(reload_detail=False)
    self.refresh_categories_list(select_category_id=new_id)

  def _open_quick_progress_dialog(self, content_row, idx_label: int):
    dlg = tk.Toplevel(self.root)
    dlg.title(f"Cập nhật tiến độ nội dung #{idx_label}")
    dlg.geometry("460x200")
    dlg.transient(self.root)
    dlg.grab_set()
    dlg.resizable(True, False)

    icon_path = resource_path("quanlycanhan.ico")
    if os.path.exists(icon_path):
      try:
        dlg.iconbitmap(icon_path)
      except tk.TclError:
        pass

    title_preview = (content_row["title"] or "").strip().replace("\n", " ")
    if len(title_preview) > 90:
      title_preview = title_preview[:87] + "..."
    tk.Label(
        dlg,
        text=f"{idx_label}. {title_preview}",
        font=("Segoe UI", 9, "bold"),
        fg="#0F172A",
        anchor="w",
        justify="left",
        wraplength=430,
    ).pack(fill="x", padx=12, pady=(10, 4))

    tk.Label(
        dlg,
        text="Tiến độ hiện tại (Ctrl+Enter để lưu, để trống để xóa):",
        font=("Segoe UI", 8),
        fg="#0369A1",
        anchor="w",
    ).pack(fill="x", padx=12)

    txt = tk.Text(dlg, font=("Segoe UI", 10), height=4, wrap="word")
    txt.pack(fill="both", expand=True, padx=12, pady=(4, 8))
    cur_prog = (
        content_row["progress"]
        if "progress" in content_row.keys() and content_row["progress"]
        else ""
    )
    txt.insert("1.0", cur_prog)
    txt.focus_set()
    txt.mark_set("insert", "end")

    def save_prog():
      try:
        self.db.update_task_progress(content_row["id"], txt.get("1.0", "end"))
      except Exception as exc:
        messagebox.showerror("Lỗi lưu tiến độ", str(exc), parent=dlg)
        return
      dlg.destroy()
      self.refresh_categories_list(select_category_id=self.selected_category_id)

    txt.bind("<Control-Return>", lambda _e: (save_prog(), "break")[1])
    dlg.bind("<Escape>", lambda _e: dlg.destroy())

    btn_bar = tk.Frame(dlg)
    btn_bar.pack(fill="x", padx=12, pady=(0, 10))
    tk.Button(
        btn_bar,
        text="Lưu tiến độ",
        font=("Segoe UI", 9, "bold"),
        bg="#0284C7",
        fg="white",
        padx=12,
        pady=3,
        command=save_prog,
    ).pack(side="right", padx=(6, 0))
    tk.Button(
        btn_bar,
        text="Hủy",
        font=("Segoe UI", 9),
        padx=10,
        pady=3,
        command=dlg.destroy,
    ).pack(side="right")

    dlg.wait_window(dlg)

  def _on_save_category_info(self):
    if self.selected_category_id is None:
      return
    try:
      self.db.update_category_info(
          self.selected_category_id,
          self.category_name_var.get(),
          group_name=self.category_group_var.get(),
          note=self.category_note_var.get(),
          is_important=self.current_important_var.get(),
      )
    except ValueError as e:
      messagebox.showwarning("Cảnh báo", str(e))
      return
    except Exception as e:
      messagebox.showerror("Lỗi lưu hạng mục", f"Không thể lưu cập nhật:\n{e}")
      return
    self.refresh_categories_list(select_category_id=self.selected_category_id)
    messagebox.showinfo("Đã lưu", "Đã cập nhật thông tin hạng mục.")

  def _on_delete_category(self):
    if self.selected_category_id is None:
      return
    cur_cat = self.db.get_single_category_summary(self.selected_category_id)
    if not cur_cat:
      return
    ok = messagebox.askyesno(
        "Xác nhận xóa",
        (
            f"Bạn có chắc muốn xóa hạng mục '{cur_cat['name']}' cùng toàn bộ"
            f" {cur_cat['total_items']} nội dung bên trong không?"
        ),
    )
    if not ok:
      return
    self.db.delete_category(self.selected_category_id)
    self.selected_category_id = None
    self.selected_content_id = None
    self._exit_content_edit_mode(reload_detail=False)
    self.refresh_categories_list(select_category_id=None)

  def _on_submit_content_form(self):
    if self.selected_category_id is None:
      messagebox.showwarning(
          "Chưa chọn hạng mục",
          "Vui lòng chọn hoặc thêm một hạng mục trước khi thêm nội dung.",
      )
      return

    title_val = self.content_title_text.get("1.0", "end").strip()
    progress_val = self.content_progress_text.get("1.0", "end").strip()
    due_val = self.content_due_var.get()
    repeat_val = self.content_repeat_var.get()
    try:
      remind_days = int(self.content_remind_var.get().strip())
    except ValueError:
      messagebox.showwarning(
          "Cảnh báo", "Số ngày nhắc trước phải là số nguyên."
      )
      return

    try:
      if self.editing_content_id is not None:
        self.db.update_content(
            content_id=self.editing_content_id,
            title=title_val,
            due_date_str=due_val,
            remind_days=remind_days,
            repeat_type=repeat_val,
            progress=progress_val,
        )
        self._exit_content_edit_mode(reload_detail=False)
      else:
        self.db.add_content(
            category_id=self.selected_category_id,
            title=title_val,
            due_date_str=due_val,
            remind_days=remind_days,
            repeat_type=repeat_val,
            progress=progress_val,
        )
        self.content_title_text.delete("1.0", "end")
        self.content_progress_text.delete("1.0", "end")
    except ValueError as e:
      messagebox.showwarning("Cảnh báo", str(e))
      return
    except Exception as e:
      messagebox.showerror("Lỗi lưu nội dung", f"Không thể lưu nội dung:\n{e}")
      return

    self.refresh_categories_list(select_category_id=self.selected_category_id)

  def _on_toggle_content(self, content_id: int, is_done: bool):
    self.db.set_content_done(content_id, is_done)
    self.refresh_categories_list(select_category_id=self.selected_category_id)

  def _on_delete_content(self, content_id: int):
    ok = messagebox.askyesno(
        "Xác nhận xóa", "Bạn có chắc muốn xóa nội dung này không?"
    )
    if not ok:
      return
    if self.editing_content_id == content_id:
      self._exit_content_edit_mode(reload_detail=False)
    self.db.delete_content(content_id)
    self.refresh_categories_list(select_category_id=self.selected_category_id)

  # ==================== XUẤT EXCEL CHUẨN KHỔ A4 ====================

  def _ensure_openpyxl_and_ask_path(self, default_name: str):
    if not HAS_OPENPYXL:
      messagebox.showerror(
          "Thiếu thư viện openpyxl",
          "Cần cài thư viện 'openpyxl' để xuất file Excel.\nChạy lệnh: pip"
          " install openpyxl",
      )
      return None
    initial_dir = get_base_dir()
    return filedialog.asksaveasfilename(
        parent=self.root,
        title="Lưu file Excel để in giấy A4",
        initialdir=initial_dir,
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx")],
    )

  def _configure_a4_sheet(
      self, ws, landscape: bool = False, fit_height: int = 0
  ):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = (
        ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    )
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.views.sheetView[0].showGridLines = True

  def _apply_row_styles_and_height(
      self,
      ws,
      row_idx: int,
      col_widths: list,
      font=None,
      fill=None,
      alignments=None,
      min_h: float = 22.0,
      line_h: float = 16.5,
  ):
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
      align = (
          alignments[col_i - 1]
          if alignments and col_i - 1 < len(alignments)
          else Alignment(vertical="center", wrap_text=True)
      )
      cell.alignment = align

      val_str = "" if cell.value is None else str(cell.value)
      if val_str:
        eff_w = max(w - 3, 8)
        lines = 0
        for para in val_str.splitlines() or [""]:
          lines += max(1, (len(para) + int(eff_w) - 1) // int(eff_w))
        if lines > max_lines:
          max_lines = lines

    ws.row_dimensions[row_idx].height = max(min_h, max_lines * line_h + 6)

  def _export_left_table_a4(self):
    if not self.visible_categories:
      messagebox.showinfo("Không có dữ liệu", "Không có hạng mục nào để xuất.")
      return

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = self._ensure_openpyxl_and_ask_path(
        f"Danh_sach_hang_muc_A4_{stamp}.xlsx"
    )
    if not out_path:
      return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sach hang muc"
    self._configure_a4_sheet(ws, landscape=True, fit_height=0)

    col_widths = [6, 16, 26, 12, 14, 20, 26]
    for idx, w in enumerate(col_widths, start=1):
      ws.column_dimensions[get_column_letter(idx)].width = w

    today_str = date.today().strftime("%d/%m/%Y")
    ws.merge_cells("A1:G1")
    ws["A1"] = f"DANH SÁCH HẠNG MỤC CÔNG VIỆC — Ngày in: {today_str}"
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = [
        "STT",
        "Nhóm",
        "Hạng mục",
        "Quan trọng",
        "Tiến độ",
        "Hạn gần nhất (chưa xong)",
        "Nhắc nhở / Ghi chú",
    ]
    header_fill = PatternFill("solid", fgColor="1E293B")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    ws.append(headers)
    self._apply_row_styles_and_height(
        ws,
        2,
        col_widths,
        font=header_font,
        fill=header_fill,
        alignments=[
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="left", vertical="center", wrap_text=True),
            Alignment(horizontal="left", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="left", vertical="center", wrap_text=True),
        ],
        min_h=24,
    )

    for i, cat in enumerate(self.visible_categories, start=1):
      due_pending = (
          cat["earliest_pending_due"].strftime("%d/%m/%Y")
          if cat.get("earliest_pending_due")
          else "-"
      )
      alert_parts = []
      if cat["alert_count"] > 0:
        if cat["overdue_count"] > 0:
          alert_parts.append(
              f"Quá hạn {cat['overdue_count']} / Nhắc {cat['alert_count']}"
          )
        else:
          alert_parts.append(f"Nhắc {cat['alert_count']} nội dung")
      if cat.get("note"):
        alert_parts.append(f"Ghi chú: {cat['note']}")
      info_col = " | ".join(alert_parts)

      row_vals = [
          i,
          cat.get("group_name", DEFAULT_GROUP_NAME),
          cat["name"],
          "★ Có" if cat.get("is_important") else "",
          f"{cat['pct']:.0f}%",
          due_pending,
          info_col,
      ]
      ws.append(row_vals)

      fill_hex = pct_to_green_yellow_hex(cat["pct"]).lstrip("#")
      prog_fill = PatternFill("solid", fgColor=fill_hex)
      base_fill = (
          PatternFill("solid", fgColor="FEF2F2")
          if cat["alert_count"] > 0
          else PatternFill("solid", fgColor="FFFFFF")
      )

      r_idx = i + 2
      self._apply_row_styles_and_height(
          ws,
          r_idx,
          col_widths,
          font=Font(
              name="Arial",
              size=10,
              bold=bool(cat.get("is_important")),
              color="B91C1C" if cat.get("is_important") else "0F172A",
          ),
          fill=base_fill,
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
      ws.cell(row=r_idx, column=5).fill = prog_fill
      ws.cell(row=r_idx, column=5).font = Font(
          name="Arial", size=10, bold=True, color="0F172A"
      )
      if cat["alert_count"] > 0:
        ws.cell(row=r_idx, column=7).font = Font(
            name="Arial", size=10, bold=True, color="DC2626"
        )

    wb.save(out_path)
    messagebox.showinfo(
        "Xuất Excel thành công", f"Đã lưu file chuẩn A4 tại:\n{out_path}"
    )

  def _export_right_detail_a4(self):
    if self.selected_category_id is None:
      messagebox.showwarning(
          "Chưa chọn hạng mục", "Vui lòng chọn một hạng mục ở bảng bên trái."
      )
      return

    cat_info = self.db.get_single_category_summary(self.selected_category_id)
    if not cat_info:
      return

    contents = self.db.get_contents_for_category(self.selected_category_id)
    safe_name = "".join(
        ch if ch.isalnum() or ch in ("_", "-") else "_"
        for ch in cat_info["name"]
    ).strip("_")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = self._ensure_openpyxl_and_ask_path(
        f"Chi_tiet_{safe_name or 'hang_muc'}_A4_{stamp}.xlsx"
    )
    if not out_path:
      return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Chi tiet hang muc"
    self._configure_a4_sheet(ws, landscape=False, fit_height=0)

    col_widths = [6, 36, 26, 13, 13, 20]
    for idx, w in enumerate(col_widths, start=1):
      ws.column_dimensions[get_column_letter(idx)].width = w

    star = "★ " if cat_info.get("is_important") else ""
    g_name = cat_info.get("group_name") or DEFAULT_GROUP_NAME
    ws.merge_cells("A1:F1")
    ws["A1"] = f"HẠNG MỤC: {star}{cat_info['name']}  [{g_name}]"
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:F2")
    ws["A2"] = (
        f"Tiến độ: {cat_info['pct']:.1f}%"
        f" ({cat_info['done_items']}/{cat_info['total_items']} nội dung) | Ghi"
        f" chú: {cat_info['note'] or '-'} | Ngày in:"
        f" {date.today().strftime('%d/%m/%Y')}"
    )
    ws["A2"].font = Font(name="Arial", size=10, color="334155")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 22

    headers = ["STT", "Nội dung", "Tiến độ nội dung", "Kỳ hạn", "Nhắc trước", "Trạng thái"]
    ws.append(headers)
    self._apply_row_styles_and_height(
        ws,
        3,
        col_widths,
        font=Font(name="Arial", size=10, bold=True, color="FFFFFF"),
        fill=PatternFill("solid", fgColor="1E293B"),
        alignments=[
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="left", vertical="center", wrap_text=True),
            Alignment(horizontal="left", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
            Alignment(horizontal="center", vertical="center", wrap_text=True),
        ],
        min_h=24,
    )

    today = date.today()
    for i, t in enumerate(contents, start=1):
      is_done = bool(t["is_done"])
      has_alert, _is_over, _prio, _dl, st_text = get_task_alert_info(
          t["due_date"], t["remind_days"], is_done, today
      )
      status_label = "✓ Hoàn thành" if is_done else st_text
      prog_txt = t["progress"] if "progress" in t.keys() and t["progress"] else ""
      row_fill = (
          PatternFill("solid", fgColor="FEF2F2")
          if has_alert
          else PatternFill("solid", fgColor="F8FAFC" if is_done else "FFFFFF")
      )
      ws.append([
          i,
          t["title"],
          prog_txt,
          format_vn_date(t["due_date"]),
          f"{t['remind_days']} ngày",
          status_label,
      ])
      self._apply_row_styles_and_height(
          ws,
          i + 3,
          col_widths,
          font=Font(
              name="Arial",
              size=10,
              strike=is_done,
              bold=has_alert,
              color=(
                  "DC2626"
                  if has_alert
                  else ("64748B" if is_done else "0F172A")
              ),
          ),
          fill=row_fill,
          alignments=[
              Alignment(horizontal="center", vertical="center", wrap_text=True),
              Alignment(horizontal="left", vertical="center", wrap_text=True),
              Alignment(horizontal="left", vertical="center", wrap_text=True),
              Alignment(horizontal="center", vertical="center", wrap_text=True),
              Alignment(horizontal="center", vertical="center", wrap_text=True),
              Alignment(horizontal="center", vertical="center", wrap_text=True),
          ],
      )

    wb.save(out_path)
    messagebox.showinfo(
        "Xuất Excel thành công", f"Đã lưu file chuẩn A4 tại:\n{out_path}"
    )

  def _export_merged_selected_a4(self):
    all_cats = self.db.get_categories_summary()
    if not all_cats:
      messagebox.showinfo("Không có dữ liệu", "Chưa có hạng mục nào để xuất.")
      return

    dlg = SelectCategoriesExportDialog(self.root, all_cats)
    if not dlg.selected_ids:
      return

    chosen_set = set(dlg.selected_ids)
    chosen_cats = [c for c in all_cats if c["id"] in chosen_set]

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = self._ensure_openpyxl_and_ask_path(
        f"Tong_hop_hang_muc_A4_{stamp}.xlsx"
    )
    if not out_path:
      return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tong hop noi dung"
    self._configure_a4_sheet(ws, landscape=False, fit_height=0)

    col_widths = [6, 36, 26, 13, 12, 21]
    for idx, w in enumerate(col_widths, start=1):
      ws.column_dimensions[get_column_letter(idx)].width = w

    ws.merge_cells("A1:F1")
    ws["A1"] = (
        "TỔNG HỢP NỘI DUNG CÁC HẠNG MỤC ĐÃ CHỌN — Ngày in:"
        f" {date.today().strftime('%d/%m/%Y')}"
    )
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    curr_row = 3
    today = date.today()
    cat_banner_fill = PatternFill("solid", fgColor="DBEAFE")
    sub_hdr_fill = PatternFill("solid", fgColor="E2E8F0")

    for c_idx, cat in enumerate(chosen_cats, start=1):
      star = "★ " if cat.get("is_important") else ""
      g_lbl = f"[{cat.get('group_name', DEFAULT_GROUP_NAME)}] "
      note_part = f" | Ghi chú: {cat['note']}" if cat.get("note") else ""
      banner_text = (
          f"{c_idx}. {g_lbl}{star}{cat['name']} — Tiến độ: {cat['pct']:.0f}%"
          f" ({cat['done_items']}/{cat['total_items']}){note_part}"
      )
      ws.merge_cells(
          start_row=curr_row, start_column=1, end_row=curr_row, end_column=6
      )
      ws.cell(row=curr_row, column=1, value=banner_text)
      self._apply_row_styles_and_height(
          ws,
          curr_row,
          col_widths,
          font=Font(name="Arial", size=10, bold=True, color="1E3A8A"),
          fill=cat_banner_fill,
          alignments=[
              Alignment(horizontal="left", vertical="center", wrap_text=True)
          ]
          * 6,
          min_h=24,
      )
      curr_row += 1

      sub_headers = ["STT", "Nội dung", "Tiến độ nội dung", "Kỳ hạn", "Nhắc trước", "Trạng thái"]
      for col_i, h_txt in enumerate(sub_headers, start=1):
        ws.cell(row=curr_row, column=col_i, value=h_txt)
      self._apply_row_styles_and_height(
          ws,
          curr_row,
          col_widths,
          font=Font(name="Arial", size=9, bold=True, color="0F172A"),
          fill=sub_hdr_fill,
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
      curr_row += 1

      tasks = self.db.get_contents_for_category(cat["id"])
      if not tasks:
        ws.merge_cells(
            start_row=curr_row, start_column=1, end_row=curr_row, end_column=6
        )
        ws.cell(row=curr_row, column=1, value="(Chưa có nội dung nào)")
        self._apply_row_styles_and_height(
            ws,
            curr_row,
            col_widths,
            font=Font(name="Arial", size=9, italic=True, color="64748B"),
            fill=PatternFill("solid", fgColor="FFFFFF"),
            alignments=[
                Alignment(horizontal="left", vertical="center", wrap_text=True)
            ]
            * 6,
            min_h=20,
        )
        curr_row += 2
        continue

      for t_idx, t in enumerate(tasks, start=1):
        is_done = bool(t["is_done"])
        has_alert, _is_over, _prio, _dl, st_text = get_task_alert_info(
            t["due_date"], t["remind_days"], is_done, today
        )
        status_label = "✓ Hoàn thành" if is_done else st_text
        prog_txt = t["progress"] if "progress" in t.keys() and t["progress"] else ""
        row_fill = (
            PatternFill("solid", fgColor="FEF2F2")
            if has_alert
            else PatternFill("solid", fgColor="FFFFFF")
        )

        vals = [
            t_idx,
            t["title"],
            prog_txt,
            format_vn_date(t["due_date"]),
            f"{t['remind_days']}d",
            status_label,
        ]
        for col_i, val in enumerate(vals, start=1):
          ws.cell(row=curr_row, column=col_i, value=val)

        self._apply_row_styles_and_height(
            ws,
            curr_row,
            col_widths,
            font=Font(
                name="Arial",
                size=10,
                strike=is_done,
                bold=has_alert,
                color=(
                    "DC2626"
                    if has_alert
                    else ("64748B" if is_done else "0F172A")
                ),
            ),
            fill=row_fill,
            alignments=[
                Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                ),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(horizontal="left", vertical="center", wrap_text=True),
                Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                ),
                Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                ),
                Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                ),
            ],
        )
        curr_row += 1

      curr_row += 1

    wb.save(out_path)
    messagebox.showinfo(
        "Xuất Excel thành công", f"Đã lưu file tổng hợp A4 tại:\n{out_path}"
    )

  # ==================== NHẮC NHỞ & ĐÓNG ỨNG DỤNG ====================

  def _startup_alert_check(self):
    alerts = self.db.get_due_alerts()
    if alerts:
      self._open_alerts_dialog(show_empty_msg=False, preloaded_alerts=alerts)

  def _open_alerts_dialog(
      self, show_empty_msg: bool = True, preloaded_alerts=None
  ):
    alerts = (
        preloaded_alerts
        if preloaded_alerts is not None
        else self.db.get_due_alerts()
    )
    if not alerts:
      if show_empty_msg:
        messagebox.showinfo(
            "Nhắc nhở",
            "Hiện không có nội dung nào đang tới hạn nhắc hoặc quá hạn.",
        )
      return
    AlertsDialog(
        self.root, alerts, on_jump_to_category=self._jump_to_category_by_name
    )

  def _jump_to_category_by_name(self, category_name: str):
    self._exit_content_edit_mode(reload_detail=False)
    self.search_var.set("")
    self.group_filter_var.set("Tất cả nhóm")
    self.only_alerts_var.set(False)
    self.only_important_var.set(False)
    self.refresh_categories_list(select_category_id=None)
    for cat in self.visible_categories:
      if cat["name"].lower() == category_name.lower():
        self.selected_category_id = cat["id"]
        self._redraw_categories_canvas()
        self._load_category_detail(self.selected_category_id)
        break

  def _build_sync_client(self):
    return SupabaseSyncClient(
        self.config.get("supabase_url", ""),
        self.config.get("supabase_anon_key", ""),
        self.config.get("app_pin_key", ""),
    )

  def _open_cloud_config_dialog(self):
    url = simpledialog.askstring(
        "Supabase URL",
        "Nhập Supabase URL (vd: https://xxxx.supabase.co):",
        initialvalue=self.config.get("supabase_url", ""),
        parent=self.root,
    )
    if url is None:
      return
    key = simpledialog.askstring(
        "Supabase anon key",
        "Nhập Supabase anon key:",
        initialvalue=self.config.get("supabase_anon_key", ""),
        parent=self.root,
    )
    if key is None:
      return
    pin = simpledialog.askstring(
        "Mật khẩu/Key nhẹ",
        "Nhập x-app-key (mật khẩu nhẹ bảo vệ dữ liệu):",
        initialvalue=self.config.get("app_pin_key", ""),
        show="*",
        parent=self.root,
    )
    if pin is None:
      return
    self.config["supabase_url"] = url.strip()
    self.config["supabase_anon_key"] = key.strip()
    self.config["app_pin_key"] = pin
    self._save_config()
    messagebox.showinfo(
        "Đã lưu cấu hình",
        "Đã lưu cấu hình Supabase. Bạn có thể bấm 'Đồng bộ Cloud'.",
    )

  def _sync_cloud_async(self):
    client = self._build_sync_client()
    if not client.enabled():
      messagebox.showwarning(
          "Thiếu cấu hình",
          "Vui lòng bấm 'Cấu hình Cloud' để nhập Supabase URL, anon key và mật"
          " khẩu/key nhẹ trước.",
      )
      return

    # Bước 1: luồng nền CHỈ tải dữ liệu từ Supabase (không đụng tới SQLite)
    def fetch_worker():
      try:
        remote_cats = client.fetch_rows("item_codes")
        remote_tasks = client.fetch_rows("tasks")
        self.root.after(
            0,
            lambda rc=remote_cats, rt=remote_tasks: self._merge_and_push_cloud(
                client, rc, rt
            ),
        )
      except Exception as exc:
        err_msg = str(exc)
        self.root.after(0, lambda e=err_msg: self._finish_cloud_sync(0, 0, e))

    threading.Thread(target=fetch_worker, daemon=True).start()

  def _merge_and_push_cloud(self, client, remote_cats, remote_tasks):
    if self._closing:
      return
    # Bước 2: gộp dữ liệu trên luồng chính trước, rồi lọc chỉ đẩy những bản ghi mới hơn
    try:
      pulled_count = self.db.apply_remote_rows(remote_cats, remote_tasks)
      push_cats, push_tasks = self.db.compute_rows_to_push(
          remote_cats, remote_tasks
      )
      self.refresh_categories_list(select_category_id=self.selected_category_id)
    except Exception as exc:
      self._finish_cloud_sync(0, 0, str(exc))
      return

    pushed_count = len(push_cats) + len(push_tasks)
    if pushed_count == 0:
      self._finish_cloud_sync(pulled_count, 0, None)
      return

    # Bước 3: luồng nền CHỈ đẩy payload đã chuẩn bị sẵn ở luồng chính
    def push_worker():
      try:
        if push_cats:
          client.upsert_rows("item_codes", push_cats)
        if push_tasks:
          client.upsert_rows("tasks", push_tasks)
        self.root.after(
            0,
            lambda pl=pulled_count, ps=pushed_count: self._finish_cloud_sync(
                pl, ps, None
            ),
        )
      except Exception as exc:
        err_msg = str(exc)
        self.root.after(0, lambda e=err_msg: self._finish_cloud_sync(0, 0, e))

    threading.Thread(target=push_worker, daemon=True).start()

  def _finish_cloud_sync(self, pulled_count: int, pushed_count: int, err):
    if self._closing:
      return
    if err:
      messagebox.showerror("Lỗi đồng bộ Cloud", str(err))
      return
    messagebox.showinfo(
        "Đồng bộ thành công",
        f"Đã đồng bộ 2 chiều an toàn theo sync_id và updated_at:\n"
        f"- Nhận bản mới từ Cloud: {pulled_count} thay đổi\n"
        f"- Đẩy bản mới lên Cloud: {pushed_count} bản ghi",
    )

  def _on_close(self):
    self._closing = True
    if self._clock_after_id is not None:
      try:
        self.root.after_cancel(self._clock_after_id)
      except tk.TclError:
        pass
    if self._weather_after_id is not None:
      try:
        self.root.after_cancel(self._weather_after_id)
      except tk.TclError:
        pass
    self._hide_category_tooltip()
    self._save_config()
    self._perform_auto_backup(reason="close")
    self.db.close()
    self.root.destroy()


def main():
  root = tk.Tk()
  DailyWorkApp(root)
  root.mainloop()


if __name__ == "__main__":
  main()

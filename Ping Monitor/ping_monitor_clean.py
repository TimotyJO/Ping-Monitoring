import platform, subprocess, threading, time, re, collections, concurrent.futures, os, socket
from datetime import datetime, timedelta, date
import tkinter as tk
from tkinter import ttk, messagebox

# ====== EXTRA (Excel & Tray) ======
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
import pystray
from PIL import Image, ImageDraw

# ================== TARGET ==================
INTRANET = [
    ("Server PC",     "192.168.8.8"),
    ("Desktop User",  "192.168.9.1"),
    ("Wireless User", "192.168.11.1"),
]
INTERNET = [
    ("Webmail",        "webmail.jogjahost.com"),
    ("mitraskon.com",  "mitraskon.com"),
    ("mitralindo.com", "mitralindo.com"),
    ("trekons.com",    "trekons.com"),
]

# ================== PING HELPER ==================
PING_COUNT_ARG = "-n" if platform.system().lower() == "windows" else "-c"
TIMEOUT_ARG    = "-w" if platform.system().lower() == "windows" else "-W"  # win: ms, unix: s

def ping_once(host: str, timeout_ms: int = 800):
    """Ping 1 paket, return (ok: bool, rtt_ms: int|None)."""
    try:
        if platform.system().lower() == "windows":
            cmd = ["ping", PING_COUNT_ARG, "1", TIMEOUT_ARG, str(timeout_ms), host]
        else:
            sec = max(1, int(timeout_ms/1000))
            cmd = ["ping", PING_COUNT_ARG, "1", TIMEOUT_ARG, str(sec), host]
        out = subprocess.run(cmd, capture_output=True, text=True)
        text = out.stdout.lower()
        ok = (out.returncode == 0)

        rtt = None
        m_win = re.search(r"time[=<]\s*(\d+)\s*ms", text)
        if m_win:
            rtt = int(m_win.group(1))
        else:
            m_unix = re.search(r"time[=<]\s*([\d\.]+)\s*ms", text)
            if m_unix:
                rtt = int(float(m_unix.group(1)))
        return ok, rtt
    except Exception:
        return False, None

# ================== FILE / EXCEL ==================
PCNAME = os.environ.get("COMPUTERNAME") or socket.gethostname()
BASE_DIR = os.path.join("C:\\PING", PCNAME)

def _month_path(d: date):
    ym = f"{d.year}-{d.month:02d}"
    return os.path.join(BASE_DIR, ym, f"PING_{ym}.xlsx")

def ensure_workbook(d: date):
    os.makedirs(os.path.dirname(_month_path(d)), exist_ok=True)
    path = _month_path(d)
    if not os.path.exists(path):
        wb = Workbook()
        # Sheet 1: Log (append setiap ada DOWN)
        ws = wb.active
        ws.title = "Log"
        ws.append(["Tanggal", "Waktu", "Host", "Label", "Status", "RTT (ms)"])
        # Sheet 2: Summary (rekap harian)
        ws2 = wb.create_sheet("Summary")
        ws2.append(["Tanggal"] + [lbl for (lbl, _) in INTRANET + INTERNET] + ["TOTAL"])
        wb.save(path)
    return path

def append_down_log(ts: datetime, label: str, host: str, rtt_ms: int|None):
    path = ensure_workbook(ts.date())
    wb = load_workbook(path)
    ws = wb["Log"]
    ws.append([ts.date().isoformat(), ts.strftime("%H:%M:%S"), host, label, "DOWN", rtt_ms if rtt_ms is not None else ""])
    wb.save(path)

def write_daily_summary_for(day: date):
    """Hitung jumlah kejadian DOWN per label untuk 'day' dari sheet Log, tulis ke Summary (satu baris per tanggal)."""
    path = ensure_workbook(day)
    wb = load_workbook(path)
    ws_log = wb["Log"]
    ws_sum = wb["Summary"]

    # Ambil semua label urut kolom
    labels = [lbl for (lbl, _) in INTRANET + INTERNET]
    counts = {lbl: 0 for lbl in labels}

    for row in ws_log.iter_rows(min_row=2, values_only=True):
        tgl, _jam, host, label, status, _rtt = row
        if status == "DOWN" and str(tgl) == day.isoformat() and label in counts:
            counts[label] += 1

    total = sum(counts.values())

    # Cek apakah tanggal sudah ada -> update; kalau belum -> append baris baru
    row_idx = None
    for i, row in enumerate(ws_sum.iter_rows(min_row=2, values_only=True), start=2):
        if str(row[0]) == day.isoformat():
            row_idx = i
            break

    values = [day.isoformat()] + [counts[lbl] for lbl in labels] + [total]
    if row_idx:
        for c, v in enumerate(values, start=1):
            ws_sum.cell(row=row_idx, column=c, value=v)
    else:
        ws_sum.append(values)

    # opsi: autosize kolom
    for col in range(1, len(values)+1):
        letter = get_column_letter(col)
        ws_sum.column_dimensions[letter].width = max(12, ws_sum.column_dimensions[letter].width or 0)

    wb.save(path)
    return path

# ================== TK APP ==================
class PingMonitorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Ping Monitoring (Tkinter, No Beep)")
        self.geometry("860x620")
        self.minsize(780, 560)

        # ---------- Dark theme ----------
        self.configure(bg="#0e1116")
        style = ttk.Style(self)
        style.theme_use("default")
        style.configure(".", background="#0e1116", foreground="#e6e6e6", fieldbackground="#11151d")
        style.configure("TFrame", background="#0e1116")
        style.configure("TLabel", background="#0e1116", foreground="#e6e6e6")
        style.configure("TCheckbutton", background="#0e1116", foreground="#e6e6e6")
        style.configure("TButton", background="#1a1f29", foreground="#e6e6e6")
        style.map("TButton", background=[("active", "#263044")])
        style.configure("Horizontal.TScale", background="#0e1116")
        style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"))
        style.configure("Section.TLabel", font=("Segoe UI", 11, "bold"), foreground="#b8c0cc")
        style.configure("Small.TLabel", font=("Segoe UI", 9), foreground="#98a2b3")

        # ---------- State ----------
        self.running = True
        self.interval = 1.0
        self.office_mode = tk.BooleanVar(value=False)  # Non-intranet if False
        self.items = []  # dicts
        self.executor = concurrent.futures.ThreadPoolExecutor(max_workers=8)
        self._banner_after = None

        # scheduler flags
        self._last_export_date = None  # type: date

        # ---------- Top header ----------
        header = ttk.Frame(self)
        header.pack(fill="x", padx=16, pady=(14, 10))

        title = ttk.Label(header, text="Ping Monitoring (Simple Lamp)", style="Title.TLabel")
        title.pack(side="left")

        controls = ttk.Frame(header)
        controls.pack(side="right")

        ttk.Label(controls, text="Interval:", style="TLabel").grid(row=0, column=0, padx=(0,6))
        self.scale_var = tk.DoubleVar(value=1.0)
        interval_scale = ttk.Scale(controls, orient="horizontal", from_=0.5, to=10.0,
                                   command=self._on_interval_change, variable=self.scale_var, length=220)
        interval_scale.grid(row=0, column=1, padx=(0,8))
        self.interval_label = ttk.Label(controls, text="1.0s", style="Small.TLabel")
        self.interval_label.grid(row=0, column=2, padx=(0,10))

        self.office_chk = ttk.Checkbutton(controls, text="Mode Kantor (VPN/LAN)",
                                          variable=self.office_mode, command=self._toggle_office)
        self.office_chk.grid(row=0, column=3, padx=(0,8))

        self.refresh_btn = ttk.Button(controls, text="Refresh sekali", command=self.refresh_once)
        self.refresh_btn.grid(row=0, column=4)

        # ---------- Legend ----------
        legend = ttk.Frame(self)
        legend.pack(fill="x", padx=16)
        self._legend_dot(legend, "green", "Normal")
        self._legend_dot(legend, "yellow", "Kurang stabil")
        self._legend_dot(legend, "red", "Down/Loss")
        self._legend_dot(legend, "grey", "Nonaktif")

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=16, pady=10)

        # ---------- Content ----------
        content = ttk.Frame(self)
        content.pack(fill="both", expand=True, padx=16)

        left = ttk.Frame(content); left.pack(side="left", fill="both", expand=True)
        ttk.Label(left, text="Intranet (kantor)", style="Section.TLabel").pack(anchor="w", pady=(0,6))

        right = ttk.Frame(content); right.pack(side="left", fill="both", expand=True, padx=(18,0))
        ttk.Label(right, text="Internet", style="Section.TLabel").pack(anchor="w", pady=(0,6))

        for label, host in INTRANET:
            it = self._mk_row(left, label, host, active=self.office_mode.get())
            self.items.append(it)
        for label, host in INTERNET:
            it = self._mk_row(right, label, host, active=True)
            self.items.append(it)

        ttk.Separator(self, orient="horizontal").pack(fill="x", padx=16, pady=8)
        bottom = ttk.Frame(self); bottom.pack(fill="x", padx=16, pady=(0,12))
        self.last_update_lbl = ttk.Label(bottom, text="Last update: -", style="Small.TLabel")
        self.last_update_lbl.pack(side="left")

        # Banner (snackbar-style)
        self.banner = tk.Label(self, text="", fg="#0e1116", bg="#f97066")

        # ----- System tray -----
        self.withdraw_to_tray = False
        self.icon = None
        self._init_tray_icon()

        # Start monitoring loops
        for it in self.items:
            self.after(50, lambda x=it: self._monitor_tick(x))

        # Start scheduler (minute-level)
        self.after(1000, self._scheduler_tick)

        # On first startup: buat workbook & tulis jejak startup
        ensure_workbook(datetime.now().date())
        # (opsional) tulis “startup” ke log kalau mau
        # append_down_log(datetime.now(), "APP", "startup", None)

        # Intercept close → hide to tray
        self.protocol("WM_DELETE_WINDOW", self._on_close_button)

    # ---------- UI helpers ----------
    def _legend_dot(self, parent, color, text):
        row = ttk.Frame(parent); row.pack(side="left", padx=(0,16))
        c = tk.Canvas(row, width=16, height=16, bg="#0e1116", highlightthickness=0); c.pack(side="left")
        c.create_oval(2,2,14,14, fill=color, outline="")
        ttk.Label(row, text=text, style="Small.TLabel").pack(side="left", padx=6)

    def _mk_row(self, parent, label, host, active=True):
        row = ttk.Frame(parent); row.pack(fill="x", pady=4)
        dot = tk.Canvas(row, width=26, height=26, bg="#0e1116", highlightthickness=0); dot.pack(side="left")
        dot_id = dot.create_oval(3,3,23,23, fill=("grey" if not active else "#1a1f29"), outline="")
        text = ttk.Label(row, text=f"{label}  ({host})  —  {'Nonaktif' if not active else '…'}")
        text.pack(side="left", padx=10)
        return {
            "label": label, "host": host, "row": row,
            "dot": dot, "dot_id": dot_id, "text": text,
            "window": collections.deque(maxlen=10),
            "active": active, "rtt": None, "last_state": ("INACTIVE" if not active else "UNKNOWN"),
            "last_alert": datetime.min, "pending": False
        }

    def _set_dot(self, it, color): it["dot"].itemconfig(it["dot_id"], fill=color)
    def _set_text(self, it, value): it["text"].configure(text=value)

    def _on_interval_change(self, _value):
        v = round(self.scale_var.get(), 1)
        self.interval = max(0.5, min(10.0, v))
        self.interval_label.configure(text=f"{self.interval:.1f}s")

    def _toggle_office(self):
        val = self.office_mode.get()
        for it in self.items:
            if it["host"].startswith("192.168."):
                it["active"] = val
                if not it["active"]:
                    self._set_dot(it, "grey")
                    self._set_text(it, f"{it['label']}  ({it['host']})  —  Nonaktif (di luar kantor)")
                    it["last_state"] = "INACTIVE"
                else:
                    self._set_dot(it, "#1a1f29")
                    self._set_text(it, f"{it['label']}  ({it['host']})  —  …")
                    it["last_state"] = "UNKNOWN"

    def _show_banner(self, msg, seconds=3):
        self.banner.configure(text=msg)
        self.banner.pack(fill="x", padx=16, pady=(0,8))
        if self._banner_after:
            self.after_cancel(self._banner_after)
        self._banner_after = self.after(int(seconds*1000), self._hide_banner)

    def _hide_banner(self):
        self.banner.pack_forget()
        self._banner_after = None

    # ---------- Monitor logic ----------
    def _monitor_tick(self, it):
        if not self.running:
            return
        if it["active"] and not it["pending"]:
            it["pending"] = True
            future = self.executor.submit(lambda: ping_once(it["host"]))

            def done_callback(_fut, x=it):
                try:
                    ok, rtt = _fut.result()
                except Exception:
                    ok, rtt = False, None

                prev_state = x["last_state"]
                x["window"].append(bool(ok))
                x["rtt"] = rtt

                ok_count = sum(1 for v in x["window"] if v)
                loss = 1.0 - (ok_count / len(x["window"])) if x["window"] else 1.0

                if loss >= 1.0:
                    color, state, note = "red", "DOWN", "DOWN"
                elif loss < 0.10:
                    color, state, note = "green", "UP", f"UP" + (f"  ({x['rtt']} ms)" if x['rtt'] is not None else "")
                else:
                    color, state, note = "yellow", "LOSS", f"LOSS {int(loss*100)}%" + (f", {x['rtt']} ms" if x['rtt'] is not None else "")

                def ui_update():
                    # Catat ke Excel saat transisi ke DOWN
                    if state == "DOWN" and prev_state != "DOWN":
                        if datetime.now() - x["last_alert"] >= timedelta(seconds=30):
                            x["last_alert"] = datetime.now()
                            append_down_log(datetime.now(), x["label"], x["host"], x["rtt"])
                            self._show_banner(f"DOWN: {x['label']} ({x['host']})")

                    x["last_state"] = state
                    self._set_dot(x, color)
                    self._set_text(x, f"{x['label']}  ({x['host']})  —  {note}")
                    self.last_update_lbl.configure(text="Last update: " + time.strftime("%H:%M:%S"))
                    x["pending"] = False

                self.after(0, ui_update)

            future.add_done_callback(done_callback)
        elif not it["active"]:
            self._set_dot(it, "grey")
            self._set_text(it, f"{it['label']}  ({it['host']})  —  Nonaktif (di luar kantor)")
            it["last_state"] = "INACTIVE"

        self.after(int(self.interval*1000), lambda x=it: self._monitor_tick(x))

    def refresh_once(self):
        for it in self.items:
            if not it["active"] or it["pending"]:
                continue
            it["pending"] = True
            fut = self.executor.submit(lambda h=it["host"]: ping_once(h))
            def done(_fut, x=it):
                try: ok, rtt = _fut.result()
                except Exception: ok, rtt = False, None
                def ui():
                    x["window"].append(bool(ok)); x["rtt"] = rtt
                    self.last_update_lbl.configure(text="Last update: " + time.strftime("%H:%M:%S"))
                    x["pending"] = False
                self.after(0, ui)
            fut.add_done_callback(done)

    # ---------- Scheduler ----------
    def _scheduler_tick(self):
        """Cek jam setiap menit: rekap otomatis.
        - Senin–Jumat 15:30
        - Sabtu 13:30
        - Minggu tidak."""
        now = datetime.now()
        wd = now.weekday()  # 0=Mon ... 6=Sun

        target = None
        if wd <= 4:   # Mon-Fri
            target = (15, 30)
        elif wd == 5: # Saturday
            target = (13, 30)

        if target:
            th, tm = target
            if (now.hour, now.minute) >= (th, tm):
                if self._last_export_date != now.date():
                    path = write_daily_summary_for(now.date())
                    self._show_banner(f"Rekap harian tersimpan: {path}", seconds=4)
                    self._last_export_date = now.date()

        # schedule lagi 60 detik
        self.after(60_000, self._scheduler_tick)

    # ---------- Tray ----------
    def _create_tray_image(self):
        # simple green dot in dark circle
        img = Image.new("RGBA", (64, 64), (14, 17, 22, 0))
        d = ImageDraw.Draw(img)
        d.ellipse((8,8,56,56), fill=(30, 37, 51, 255))
        d.ellipse((20,20,44,44), fill=(40, 180, 60, 255))
        return img

    def _init_tray_icon(self):
        image = self._create_tray_image()
        menu = pystray.Menu(
            pystray.MenuItem("Tampilkan", self._tray_show),
            pystray.MenuItem("Sembunyikan", self._tray_hide),
            pystray.MenuItem("Keluar", self._tray_exit)
        )
        self.icon = pystray.Icon(f"PingMon-{PCNAME}", image, "Ping Monitoring", menu)
        # jalankan tray di thread sendiri
        threading.Thread(target=self.icon.run, daemon=True).start()

    def _tray_show(self, icon=None, item=None):
        self.after(0, self.deiconify)

    def _tray_hide(self, icon=None, item=None):
        self.after(0, self.withdraw)

    def _tray_exit(self, icon=None, item=None):
        # keluar beneran
        self.after(0, self._force_exit)

    # ----- Close button behavior -----
    def _on_close_button(self):
        # Alihkan tombol X jadi "hide to tray"
        self.withdraw()
        # Info kecil (sekali saja)
        if not self.withdraw_to_tray:
            self.withdraw_to_tray = True
            self._show_banner("Aplikasi jalan di System Tray. Klik kanan ikon untuk keluar.", seconds=5)

    def _force_exit(self):
        self.running = False
        try: self.executor.shutdown(wait=False, cancel_futures=True)
        except Exception: pass
        if self.icon:
            try: self.icon.stop()
            except Exception: pass
        self.destroy()

if __name__ == "__main__":
    # Pastikan folder dasar ada
    os.makedirs(BASE_DIR, exist_ok=True)
    app = PingMonitorApp()
    app.mainloop()

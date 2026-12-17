"""Small always-on-top system meter: CPU, memory, GPU and network.

CPU usage and speed come from Windows performance counters (same source as
Task Manager). CPU temperature comes from LibreHardwareMonitor (web server or
WMI) when it is running, otherwise from the ACPI thermal zone if the board
exposes one. Memory and network come from psutil. NVIDIA GPUs are read from
nvml.dll (installed with the driver); other GPUs, onboard graphics included,
from LibreHardwareMonitor. Right-click > GPU picks which one is shown.

Drag to move. Right-click for options (what to show, minimize to the taskbar
or system tray). Position and choices are remembered.
"""
import ctypes
import json
import os
import queue
import threading
import time
import tkinter as tk
import urllib.request

import psutil
import pythoncom
import win32api
import win32com.client
import win32con
import win32gui
import win32pdh

HERE = os.path.dirname(os.path.abspath(__file__))
STATE_FILE = os.path.join(HERE, "cpu_meter_state.json")
INTERVAL_MS = 1000

BG = "#16181d"
FG = "#e6e8ee"
DIM = "#8a90a0"
TRACK = "#2a2e37"
OK = "#4cc38a"
WARN = "#e8b339"
HOT = "#e5484d"
ACCENT = "#5b9cf5"
GPU_ACCENT = "#9b7bf0"
NET_ACCENT = "#3cb4c8"
ICON_FILE = os.path.join(HERE, "meter.ico")


# ---------- sensors ----------

class Counters:
    """CPU usage % and effective clock speed via PDH."""

    def __init__(self):
        self.query = win32pdh.OpenQuery()
        add = win32pdh.AddEnglishCounter
        # "% Processor Utility" is what Task Manager shows (accounts for boost).
        self.util = add(self.query, r"\Processor Information(_Total)\% Processor Utility")
        self.perf = add(self.query, r"\Processor Information(_Total)\% Processor Performance")
        self.base_mhz = self._base_mhz()
        win32pdh.CollectQueryData(self.query)

    @staticmethod
    def _base_mhz():
        wmi = win32com.client.GetObject(r"winmgmts:\\.\root\cimv2")
        for cpu in wmi.ExecQuery("SELECT MaxClockSpeed FROM Win32_Processor"):
            return float(cpu.MaxClockSpeed)
        return 0.0

    def read(self):
        win32pdh.CollectQueryData(self.query)
        fmt = win32pdh.PDH_FMT_DOUBLE | win32pdh.PDH_FMT_NOCAP100
        util = win32pdh.GetFormattedCounterValue(self.util, fmt)[1]
        perf = win32pdh.GetFormattedCounterValue(self.perf, fmt)[1]
        return min(util, 100.0), self.base_mhz * perf / 100.0


class Temperature:
    """CPU temperature from LibreHardwareMonitor / OpenHardwareMonitor / ACPI."""

    PREFERRED = ("tctl/tdie", "tdie", "cpu package", "package", "core average", "tctl")

    def __init__(self):
        self.source = None

    WEB_URL = "http://127.0.0.1:8085/data.json"

    def read(self):
        t = self._from_web()
        if t is not None:
            self.source = "LibreHWMon"
            return t
        for ns in ("LibreHardwareMonitor", "OpenHardwareMonitor"):
            t = self._from_hwmon(ns)
            if t is not None:
                self.source = ns.replace("HardwareMonitor", "HWMon")
                return t
        t = self._from_acpi()
        if t is not None:
            self.source = "ACPI"
            return t
        self.source = None
        return None

    def _from_web(self):
        """LibreHardwareMonitor's built-in web server (Options > Remote Web Server)."""
        try:
            with urllib.request.urlopen(self.WEB_URL, timeout=0.5) as r:
                root = json.load(r)
        except Exception:
            return None
        cpu = []
        stack = [root]
        while stack:
            node = stack.pop()
            stack.extend(node.get("Children", []))
            sid = str(node.get("SensorId", "")).lower()
            if "cpu" in sid and "/temperature/" in sid:
                try:
                    val = float(str(node.get("Value", "")).split()[0].replace(",", "."))
                except ValueError:
                    continue
                cpu.append((str(node.get("Text", "")).lower(), val))
        return self._pick(cpu)

    def _pick(self, cpu):
        if not cpu:
            return None
        for want in self.PREFERRED:
            for name, val in cpu:
                if want in name:
                    return val
        return max(v for _, v in cpu)

    def _from_hwmon(self, ns):
        try:
            svc = win32com.client.GetObject(rf"winmgmts:\\.\root\{ns}")
            rows = svc.ExecQuery("SELECT Name, Value, Parent FROM Sensor WHERE SensorType='Temperature'")
            cpu = [(r.Name.lower(), float(r.Value)) for r in rows if "cpu" in str(r.Parent).lower()]
        except Exception:
            return None
        return self._pick(cpu)

    @staticmethod
    def _from_acpi():
        try:
            svc = win32com.client.GetObject(r"winmgmts:\\.\root\wmi")
            for r in svc.ExecQuery("SELECT CurrentTemperature FROM MSAcpi_ThermalZoneTemperature"):
                return r.CurrentTemperature / 10.0 - 273.15
        except Exception:
            return None
        return None


class _NvmlMemory(ctypes.Structure):
    _fields_ = [("total", ctypes.c_ulonglong),
                ("free", ctypes.c_ulonglong),
                ("used", ctypes.c_ulonglong)]


class _NvmlUtilization(ctypes.Structure):
    _fields_ = [("gpu", ctypes.c_uint),
                ("memory", ctypes.c_uint)]


def _num(text):
    """'55.0 °C' -> 55.0"""
    try:
        return float(str(text).split()[0].replace(",", "."))
    except (ValueError, IndexError):
        return None


def lhm_data():
    """LibreHardwareMonitor's sensor tree, or None if its web server isn't running."""
    try:
        with urllib.request.urlopen(Temperature.WEB_URL, timeout=0.5) as r:
            return json.load(r)
    except Exception:
        return None


def _walk(node):
    stack = [node]
    while stack:
        n = stack.pop()
        yield n
        stack.extend(n.get("Children", []))


def _short_gpu_name(name):
    for prefix in ("NVIDIA GeForce ", "NVIDIA ", "AMD Radeon ", "AMD ", "Intel(R) ", "Intel "):
        if name.startswith(prefix):
            return name[len(prefix):]
    return name


class NvidiaGpu:
    """One NVIDIA GPU via nvml.dll (installed with the driver)."""

    NVML_TEMPERATURE_GPU = 0
    NVML_CLOCK_GRAPHICS = 0

    def __init__(self, nvml, index):
        self.nvml = nvml
        self.handle = ctypes.c_void_p()
        if nvml.nvmlDeviceGetHandleByIndex_v2(index, ctypes.byref(self.handle)) != 0:
            raise OSError("no such GPU")
        buf = ctypes.create_string_buffer(96)
        nvml.nvmlDeviceGetName(self.handle, buf, 96)
        self.name = buf.value.decode(errors="replace") or f"NVIDIA GPU {index}"
        self.key = f"nvidia:{index}:{self.name}"
        m = ctypes.c_uint()
        nvml.nvmlDeviceGetMaxClockInfo(self.handle, self.NVML_CLOCK_GRAPHICS, ctypes.byref(m))
        self.max_mhz = m.value

    def read(self):
        """(usage %, temp °C, core MHz, VRAM used bytes, VRAM total bytes); any may be None."""
        n, h = self.nvml, self.handle
        util, t, clk, mem = _NvmlUtilization(), ctypes.c_uint(), ctypes.c_uint(), _NvmlMemory()
        use = util.gpu if n.nvmlDeviceGetUtilizationRates(h, ctypes.byref(util)) == 0 else None
        temp = t.value if n.nvmlDeviceGetTemperature(h, self.NVML_TEMPERATURE_GPU, ctypes.byref(t)) == 0 else None
        mhz = clk.value if n.nvmlDeviceGetClockInfo(h, self.NVML_CLOCK_GRAPHICS, ctypes.byref(clk)) == 0 else None
        ok = n.nvmlDeviceGetMemoryInfo(h, ctypes.byref(mem)) == 0
        return use, temp, mhz, (mem.used if ok else None), (mem.total if ok else None)


def nvidia_gpus():
    nvml = None
    for path in ("nvml.dll", os.path.expandvars(r"%ProgramFiles%\NVIDIA Corporation\NVSMI\nvml.dll")):
        try:
            nvml = ctypes.WinDLL(path)
            break
        except OSError:
            pass
    if nvml is None or nvml.nvmlInit_v2() != 0:
        return []
    count = ctypes.c_uint()
    if nvml.nvmlDeviceGetCount_v2(ctypes.byref(count)) != 0:
        return []
    gpus = []
    for i in range(count.value):
        try:
            gpus.append(NvidiaGpu(nvml, i))
        except OSError:
            pass
    return gpus


class LhmGpu:
    """Any GPU LibreHardwareMonitor sees (AMD, Intel, onboard graphics), via its web server."""

    def __init__(self, hw_id, name):
        self.hw_id, self.name = hw_id, name
        self.key = f"lhm:{hw_id}:{name}"
        self.max_mhz = 0

    def read(self):
        data = lhm_data()
        if data is None:
            return None
        hw = next((n for n in _walk(data) if n.get("HardwareId") == self.hw_id), None)
        if hw is None:
            return None
        s = {}
        for n in _walk(hw):
            if "SensorId" in n:
                s.setdefault((n.get("Type"), n.get("Text")), n)

        def val(*keys):
            for k in keys:
                if k in s and _num(s[k].get("Value")) is not None:
                    return _num(s[k].get("Value"))
            return None

        use = val(("Load", "GPU Core"), ("Load", "D3D 3D"))
        temp = val(("Temperature", "GPU Core"), ("Temperature", "GPU VR SoC"))
        if temp is None:
            temps = [_num(n.get("Value")) for (typ, _), n in s.items() if typ == "Temperature"]
            temp = max((t for t in temps if t is not None), default=None)
        mhz = val(("Clock", "GPU Core"))
        if ("Clock", "GPU Core") in s:
            self.max_mhz = max(self.max_mhz, _num(s[("Clock", "GPU Core")].get("Max")) or 0)
        used = val(("SmallData", "GPU Memory Used"), ("SmallData", "D3D Dedicated Memory Used"),
                   ("SmallData", "D3D Shared Memory Used"))
        total = val(("SmallData", "GPU Memory Total"))
        mb = 1024 ** 2
        return (None if use is None else round(use), None if temp is None else round(temp),
                None if mhz is None else round(mhz),
                None if used is None else used * mb, None if total is None else total * mb)


def find_gpus():
    """NVIDIA cards first (read directly), then other GPUs from LibreHardwareMonitor.
    Onboard graphics go last so a discrete card is the default."""
    gpus = nvidia_gpus()
    have_nvml = bool(gpus)
    data = lhm_data()
    if data:
        for n in _walk(data):
            hw = str(n.get("HardwareId", ""))
            if not hw.startswith("/gpu"):
                continue
            if have_nvml and hw.startswith("/gpu-nvidia"):
                continue  # already read directly via nvml.dll
            gpus.append(LhmGpu(hw, n.get("Text") or hw))
    return sorted(gpus, key=gpu_rank)


def gpu_rank(g):
    """Discrete before onboard; NVIDIA (read directly) before others."""
    name = g.name.lower()
    hw = getattr(g, "hw_id", "")
    discrete = "arc" in name or "radeon rx" in name or "radeon pro" in name
    onboard = not discrete and ("integrated" in hw or "intel" in name
                                or name.endswith(" graphics") or "vega" in name)
    return (1 if onboard else 0, 0 if isinstance(g, NvidiaGpu) else 1)


# ---------- tray icon ----------

ICON_VERSION = "tach-1"  # bump to redraw meter.ico after changing draw_icon()


def draw_icon(size=256):
    """A car tachometer: dark dial, white sweep with ticks, red line, orange needle."""
    import math
    from PIL import Image, ImageDraw
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    u = size / 64  # design on a 64-unit grid
    c = size / 2

    d.ellipse((2 * u, 2 * u, 62 * u, 62 * u), fill="#0e1014", outline="#c9ced8", width=round(3 * u))

    # Dial sweep: 135 deg (lower left) clockwise to 405 deg (lower right); last stretch is the red line.
    box = (11 * u, 11 * u, 53 * u, 53 * u)
    d.arc(box, 135, 352, fill="#e6e8ee", width=round(5 * u))
    d.arc(box, 355, 405, fill=HOT, width=round(5 * u))

    def polar(deg, r):
        a = math.radians(deg)
        return c + r * u * math.cos(a), c + r * u * math.sin(a)

    for i in range(7):  # major ticks: 0..6 (x1000 rpm)
        deg = 135 + i * 45
        d.line((polar(deg, 16.5), polar(deg, 12)), fill=HOT if i == 6 else "#e6e8ee", width=round(2.5 * u))

    # Needle at about 70% of the sweep, with a hub.
    tip, tail = polar(320, 22), polar(140, 5)
    d.line((tail, tip), fill="#ff8a1f", width=round(4 * u))
    d.ellipse((c - 5 * u, c - 5 * u, c + 5 * u, c + 5 * u), fill="#ff8a1f")
    d.ellipse((c - 2.2 * u, c - 2.2 * u, c + 2.2 * u, c + 2.2 * u), fill="#0e1014")
    return img


def make_icon(path=ICON_FILE):
    """Write meter.ico next to the script (redrawn when ICON_VERSION changes)."""
    stamp = path + ".version"
    try:
        if os.path.exists(path) and open(stamp).read() == ICON_VERSION:
            return path
    except OSError:
        pass
    draw_icon().save(path, sizes=[(16, 16), (20, 20), (24, 24), (32, 32), (48, 48), (64, 64), (256, 256)])
    with open(stamp, "w") as f:
        f.write(ICON_VERSION)
    return path


class TrayIcon:
    """Notification-area icon on its own thread. Sends 'restore' / 'exit' to notify()."""

    WM_TRAY = win32con.WM_USER + 20
    ID_RESTORE, ID_EXIT = 1023, 1024
    CLASS = "SystemMeterTray"

    def __init__(self, icon_path, tip, notify):
        self.icon_path, self.tip, self.notify = icon_path, tip, notify
        self.hwnd = None
        self.hicon = None
        self.thread = None

    def show(self):
        if self.thread and self.thread.is_alive():
            return
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    def hide(self):
        if self.hwnd:
            win32gui.PostMessage(self.hwnd, win32con.WM_CLOSE, 0, 0)

    def set_tip(self, text):
        if self.hwnd and self.hicon:
            try:
                win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY, (
                    self.hwnd, 0, win32gui.NIF_TIP, self.WM_TRAY, self.hicon, text[:127]))
            except Exception:
                pass

    def _run(self):
        hinst = win32api.GetModuleHandle(None)
        wc = win32gui.WNDCLASS()
        wc.hInstance = hinst
        wc.lpszClassName = self.CLASS
        wc.lpfnWndProc = {self.WM_TRAY: self._on_tray, win32con.WM_COMMAND: self._on_command,
                          win32con.WM_CLOSE: self._on_close, win32con.WM_DESTROY: self._on_destroy}
        try:
            win32gui.RegisterClass(wc)
        except win32gui.error:
            pass  # already registered by an earlier show()
        hwnd = win32gui.CreateWindow(self.CLASS, "System Meter tray", 0, 0, 0, 0, 0, 0, 0, hinst, None)
        size = win32api.GetSystemMetrics(win32con.SM_CXSMICON)
        self.hicon = win32gui.LoadImage(hinst, self.icon_path, win32con.IMAGE_ICON, size, size,
                                        win32con.LR_LOADFROMFILE)
        win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, (
            hwnd, 0, win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP,
            self.WM_TRAY, self.hicon, self.tip))
        self.hwnd = hwnd
        win32gui.PumpMessages()
        self.hwnd = None

    def _on_tray(self, hwnd, msg, wparam, lparam):
        if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
            self.notify("restore")
        elif lparam == win32con.WM_RBUTTONUP:
            menu = win32gui.CreatePopupMenu()
            win32gui.AppendMenu(menu, win32con.MF_STRING, self.ID_RESTORE, "Show meter")
            win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
            win32gui.AppendMenu(menu, win32con.MF_STRING, self.ID_EXIT, "Exit")
            win32gui.SetForegroundWindow(hwnd)
            x, y = win32gui.GetCursorPos()
            win32gui.TrackPopupMenu(menu, win32con.TPM_LEFTALIGN, x, y, 0, hwnd, None)
            win32gui.PostMessage(hwnd, win32con.WM_NULL, 0, 0)
            win32gui.DestroyMenu(menu)
        return 0

    def _on_command(self, hwnd, msg, wparam, lparam):
        cmd = win32api.LOWORD(wparam)
        if cmd == self.ID_RESTORE:
            self.notify("restore")
        elif cmd == self.ID_EXIT:
            self.notify("exit")
        return 0

    def _on_close(self, hwnd, msg, wparam, lparam):
        try:
            win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (hwnd, 0))
        except Exception:
            pass
        win32gui.DestroyWindow(hwnd)
        return 0

    def _on_destroy(self, hwnd, msg, wparam, lparam):
        win32gui.PostQuitMessage(0)
        return 0


# ---------- UI ----------

GB = 1024 ** 3

# (section title, [(row key, row label, menu label), ...]); "graph" is the CPU usage graph.
LAYOUT = [
    ("CPU", [("use", "Usage", "CPU usage"), ("mhz", "Speed", "CPU speed"),
             ("tmp", "Temp", "CPU temperature"), ("graph", "", "CPU usage graph")]),
    ("MEMORY", [("ram", "RAM", "Memory (RAM)")]),
    ("GPU", [("guse", "Usage", "GPU usage"), ("gtmp", "Temp", "GPU temperature"),
             ("gmhz", "Speed", "GPU speed"), ("vram", "VRAM", "GPU memory (VRAM)")]),
    ("NETWORK", [("down", "Download", "Network download"), ("up", "Upload", "Network upload")]),
]
GPU_KEYS = ("guse", "gtmp", "gmhz", "vram")


def fmt_rate(bytes_per_s):
    """Bits per second, like Task Manager."""
    bits = bytes_per_s * 8
    if bits >= 1e9:
        return f"{bits / 1e9:.2f} Gbps"
    if bits >= 1e6:
        return f"{bits / 1e6:.1f} Mbps"
    return f"{bits / 1e3:.0f} Kbps"


class Meter:
    W = 240
    TITLE_H = 22
    ROW_H = 38
    HEAD_H = 24
    SPARK_H = 30
    HIST = 60

    def __init__(self, root):
        pythoncom.CoInitialize()
        self.root = root
        self.counters = Counters()
        self.temp = Temperature()
        self.gpus = find_gpus()
        self.gpu = None
        self.history = [0.0] * self.HIST
        self.max_mhz_seen = self.counters.base_mhz * 1.45 or 5000
        self.tick = 0
        self.last_temp = None
        self.net_last = (time.monotonic(), psutil.net_io_counters())
        self.net_max = 1e6 / 8  # bar scale: at least 1 Mbps, grows with the fastest rate seen
        self.in_tray = False
        self.events = queue.Queue()

        state = self._load_state()
        hidden = set(state.get("hidden", []))
        self.show = {key: tk.BooleanVar(value=key not in hidden)
                     for _, rows in LAYOUT for key, _, _ in rows}
        self.topmost = tk.BooleanVar(value=state.get("topmost", True))
        self.min_target = tk.StringVar(value=state.get("min_target", "tray"))
        self.pos = (state.get("x", 40), state.get("y", 40))
        self.wanted_gpu = state.get("gpu")
        self.gpu_choice = tk.StringVar()
        self._select_gpu(self.wanted_gpu)

        self.icon_path = make_icon()
        root.iconbitmap(default=self.icon_path)
        self.tray = TrayIcon(self.icon_path, "System Meter", self.events.put)

        root.overrideredirect(True)
        root.attributes("-topmost", self.topmost.get())
        root.attributes("-alpha", 0.94)
        root.configure(bg=BG)

        self.c = tk.Canvas(root, width=self.W, bg=BG, highlightthickness=0)
        self.c.pack()
        self.c.bind("<ButtonPress-1>", self._press)
        self.c.bind("<B1-Motion>", self._drag)
        self.c.bind("<ButtonRelease-1>", lambda e: self._save_state())
        self.c.bind("<Button-3>", lambda e: self.menu.tk_popup(e.x_root, e.y_root))
        root.bind("<Map>", self._on_map)

        self._build_menu()
        self.build()
        root.geometry(f"+{self.pos[0]}+{self.pos[1]}")

        self.update()
        self._poll_events()

    # --- layout ---
    def build(self):
        c = self.c
        c.delete("all")
        self.rows, self.badges, self.spark = {}, {}, None

        c.create_text(12, 11, text="System Meter", fill=DIM, anchor="w", font=("Segoe UI", 8))
        c.create_text(self.W - 10, 10, text="—", fill=DIM, anchor="e",
                      font=("Segoe UI Semibold", 10), tags=("minbtn",))
        c.tag_bind("minbtn", "<Enter>", lambda e: c.itemconfigure("minbtn", fill=FG))
        c.tag_bind("minbtn", "<Leave>", lambda e: c.itemconfigure("minbtn", fill=DIM))

        y = self.TITLE_H
        for title, rows in LAYOUT:
            visible = [(k, lbl) for k, lbl, _ in rows if self.show[k].get()]
            if not visible:
                continue
            c.create_text(12, y + 10, text=title, fill=DIM, anchor="w", font=("Segoe UI Semibold", 9))
            self.badges[title] = c.create_text(self.W - 12, y + 10, text="", fill=DIM, anchor="e",
                                               font=("Segoe UI", 8))
            y += self.HEAD_H
            for key, label in visible:
                if key == "graph":
                    self.spark_top = y
                    c.create_rectangle(12, y, self.W - 12, y + 24, outline=TRACK)
                    self.spark = c.create_line(0, 0, 0, 0, fill=ACCENT, width=1.5)
                    self._draw_spark()
                    y += self.SPARK_H
                else:
                    self._make_row(key, label, y)
                    y += self.ROW_H
            y += 4
        if not self.rows and self.spark is None:
            c.create_text(self.W / 2, y + 14, text="Right-click → Show to pick readings",
                          fill=DIM, font=("Segoe UI", 8))
            y += 28
        h = y + 4
        c.configure(height=h)
        self.root.geometry(f"{self.W}x{h}")

        if "MEMORY" in self.badges:
            c.itemconfigure(self.badges["MEMORY"], text=f"{psutil.virtual_memory().total / GB:.0f} GB")
        if "GPU" in self.badges and self.gpu:
            c.itemconfigure(self.badges["GPU"], text=_short_gpu_name(self.gpu.name))
        self._show_temp_badge()

    def _make_row(self, key, label, y0):
        self.c.create_text(12, y0 + 10, text=label, fill=DIM, anchor="w", font=("Segoe UI", 9))
        val = self.c.create_text(self.W - 12, y0 + 10, text="—", fill=FG, anchor="e",
                                 font=("Segoe UI Semibold", 12))
        self.c.create_rectangle(12, y0 + 24, self.W - 12, y0 + 28, fill=TRACK, width=0)
        bar = self.c.create_rectangle(12, y0 + 24, 12, y0 + 28, fill=ACCENT, width=0)
        self.rows[key] = (val, bar)

    def _build_menu(self):
        self.menu = tk.Menu(self.root, tearoff=0)
        show = tk.Menu(self.menu, tearoff=0)
        for i, (_, rows) in enumerate(LAYOUT):
            if i:
                show.add_separator()
            for key, _, menu_label in rows:
                show.add_checkbutton(label=menu_label, variable=self.show[key], command=self._on_show_change)
        show.add_separator()
        show.add_command(label="Show everything", command=lambda: self._set_all(True))
        self.menu.add_cascade(label="Show", menu=show)

        self.gpu_menu = tk.Menu(self.menu, tearoff=0)
        self._fill_gpu_menu()
        self.menu.add_cascade(label="GPU", menu=self.gpu_menu)

        target = tk.Menu(self.menu, tearoff=0)
        target.add_radiobutton(label="System tray", value="tray", variable=self.min_target,
                               command=self._save_state)
        target.add_radiobutton(label="Taskbar", value="taskbar", variable=self.min_target,
                               command=self._save_state)
        self.menu.add_cascade(label="— button minimizes to", menu=target)
        self.menu.add_separator()
        self.menu.add_command(label="Minimize to system tray", command=self.to_tray)
        self.menu.add_command(label="Minimize to taskbar", command=self.to_taskbar)
        self.menu.add_separator()
        self.menu.add_checkbutton(label="Always on top", variable=self.topmost, command=self._toggle_top)
        self.menu.add_separator()
        self.menu.add_command(label="Exit", command=self.quit)

    def _on_show_change(self):
        self.build()
        self.update_now()
        self._save_state()

    def _set_all(self, value):
        for var in self.show.values():
            var.set(value)
        self._on_show_change()

    # --- GPU choice ---
    def _select_gpu(self, key):
        """Use the GPU with this key, else the default (first in find_gpus order)."""
        match = [g for g in self.gpus if g.key == key]
        if not match and key:  # same card, different slot or source: match on name
            name = key.split(":", 2)[-1]
            match = [g for g in self.gpus if g.name == name]
        self.gpu = (match or self.gpus or [None])[0]
        self.gpu_choice.set(self.gpu.key if self.gpu else "")

    def _fill_gpu_menu(self):
        m = self.gpu_menu
        m.delete(0, "end")
        if not self.gpus:
            m.add_command(label="No GPU found", state="disabled")
        for g in self.gpus:
            source = "" if isinstance(g, NvidiaGpu) else "  (via LibreHardwareMonitor)"
            m.add_radiobutton(label=g.name + source, value=g.key, variable=self.gpu_choice,
                              command=self._on_gpu_pick)
        m.add_separator()
        m.add_command(label="Refresh list", command=self._refresh_gpus)

    def _on_gpu_pick(self):
        self.wanted_gpu = self.gpu_choice.get()
        self._select_gpu(self.wanted_gpu)
        self.build()
        self.update_now()
        self._save_state()

    def _refresh_gpus(self):
        self.gpus = find_gpus()
        self._select_gpu(self.wanted_gpu or (self.gpu.key if self.gpu else None))
        self._fill_gpu_menu()
        self.build()

    def _show_temp_badge(self):
        if "CPU" not in self.badges:
            return
        if not self.show["tmp"].get():
            text = ""
        elif self.temp.source:
            text = self.temp.source
        else:
            text = "temp: run LibreHardwareMonitor"
        self.c.itemconfigure(self.badges["CPU"], text=text)

    # --- readings ---
    def update(self):
        self.update_now()
        self.tick += 1
        self.root.after(INTERVAL_MS, self.update)

    def update_now(self):
        try:
            use, mhz = self.counters.read()
        except Exception:
            use, mhz = 0.0, 0.0
        self.max_mhz_seen = max(self.max_mhz_seen, mhz)
        self._set("use", f"{use:.0f}%", use / 100, self._grade(use, 60, 85))
        self._set("mhz", f"{mhz / 1000:.2f} GHz" if mhz else "—", mhz / self.max_mhz_seen, ACCENT)

        if (self.show["tmp"].get() or self.in_tray) and self.tick % 2 == 0:  # WMI/web is slower
            self.last_temp = self.temp.read()
            self._show_temp_badge()
        t = self.last_temp
        if t is None:
            self._set("tmp", "n/a", 0, DIM)
        else:
            self._set("tmp", f"{t:.0f} °C", t / 100, self._grade(t, 70, 85))

        if "ram" in self.rows:
            vm = psutil.virtual_memory()
            self._set("ram", f"{vm.used / GB:.1f} / {vm.total / GB:.0f} GB", vm.percent / 100,
                      self._grade(vm.percent, 75, 90))

        # The chosen GPU may only show up once LibreHardwareMonitor is running: look again now and then.
        if self.wanted_gpu and (not self.gpu or self.gpu.key != self.wanted_gpu) and self.tick % 15 == 7:
            self._refresh_gpus()
        want_gpu = self.in_tray or any(k in self.rows for k in GPU_KEYS)
        g = self.gpu.read() if (self.gpu and want_gpu) else None
        guse, gt, gmhz, used, total = g or (None,) * 5
        na = lambda key: self._set(key, "n/a", 0, DIM)
        if guse is None:
            na("guse")
        else:
            self._set("guse", f"{guse}%", guse / 100, self._grade(guse, 60, 85))
        if gt is None:
            na("gtmp")
        else:
            self._set("gtmp", f"{gt} °C", gt / 100, self._grade(gt, 75, 85))
        if gmhz is None:
            na("gmhz")
        else:
            self._set("gmhz", f"{gmhz} MHz", gmhz / max(self.gpu.max_mhz, gmhz, 1), GPU_ACCENT)
        if used is None:
            na("vram")
        elif not total:
            self._set("vram", f"{used / GB:.1f} GB", 0, GPU_ACCENT)
        else:
            pct = 100 * used / total
            self._set("vram", f"{used / GB:.1f} / {total / GB:.0f} GB", pct / 100, self._grade(pct, 80, 95))

        down, up = self._net_rates()
        self._set("down", fmt_rate(down), down / self.net_max, NET_ACCENT)
        self._set("up", fmt_rate(up), up / self.net_max, NET_ACCENT)

        self.history = self.history[1:] + [use]
        self._draw_spark()

        if self.in_tray:
            parts = [f"CPU {use:.0f}%" + (f" {t:.0f}°C" if t is not None else "")]
            if guse is not None or gt is not None:
                parts.append("GPU" + (f" {guse}%" if guse is not None else "")
                             + (f" {gt}°C" if gt is not None else ""))
            parts.append(f"↓{fmt_rate(down)} ↑{fmt_rate(up)}")
            self.tray.set_tip("\n".join(parts))

    def _net_rates(self):
        now, io = time.monotonic(), psutil.net_io_counters()
        then, last = self.net_last
        self.net_last = (now, io)
        dt = now - then
        if dt <= 0.05:  # called twice in a row (e.g. after changing what's shown)
            return getattr(self, "_last_rates", (0.0, 0.0))
        down = max(0, io.bytes_recv - last.bytes_recv) / dt
        up = max(0, io.bytes_sent - last.bytes_sent) / dt
        self.net_max = max(self.net_max, down, up)
        self._last_rates = (down, up)
        return down, up

    def _set(self, key, text, frac, color):
        if key not in self.rows:
            return
        val, bar = self.rows[key]
        self.c.itemconfigure(val, text=text)
        y0, y1 = self.c.coords(bar)[1], self.c.coords(bar)[3]
        x1 = 12 + (self.W - 24) * max(0.0, min(1.0, frac))
        self.c.coords(bar, 12, y0, x1, y1)
        self.c.itemconfigure(bar, fill=color)

    @staticmethod
    def _grade(v, warn, hot):
        return HOT if v >= hot else WARN if v >= warn else OK

    def _draw_spark(self):
        if self.spark is None:
            return
        left, right = 13, self.W - 13
        top, bot = self.spark_top + 2, self.spark_top + 22
        step = (right - left) / (self.HIST - 1)
        pts = []
        for i, v in enumerate(self.history):
            pts += [left + i * step, bot - (bot - top) * v / 100]
        self.c.coords(self.spark, *pts)

    # --- minimizing ---
    def minimize(self):
        self.to_taskbar() if self.min_target.get() == "taskbar" else self.to_tray()

    def to_tray(self):
        self._remember_pos()
        self.in_tray = True
        self.root.withdraw()
        self.tray.show()

    def to_taskbar(self):
        # A borderless window has no taskbar button, so give it a normal frame while minimized.
        self._remember_pos()
        self.root.overrideredirect(False)
        self.root.iconify()

    def restore(self):
        self.in_tray = False
        self.tray.hide()
        self.root.deiconify()
        self._reborder()

    def _on_map(self, e):
        # Restored from the taskbar: drop the frame again and put it back where it was.
        if e.widget is self.root and not self.root.overrideredirect():
            self.root.after(10, self._reborder)

    def _reborder(self):
        if self.root.state() != "normal":  # Map also fires while it is being minimized
            return
        self.root.overrideredirect(True)
        self.root.geometry(f"+{self.pos[0]}+{self.pos[1]}")
        self.root.attributes("-topmost", self.topmost.get())
        self.root.lift()

    def _poll_events(self):
        try:
            while True:
                ev = self.events.get_nowait()
                if ev == "restore":
                    self.restore()
                elif ev == "exit":
                    self.quit()
                    return
        except queue.Empty:
            pass
        self.root.after(150, self._poll_events)

    # --- window behaviour ---
    def _press(self, e):
        if "minbtn" in self.c.gettags("current"):
            self._dx = None
            self.minimize()
            return
        self._dx, self._dy = e.x, e.y

    def _drag(self, e):
        if self._dx is None:
            return
        self.root.geometry(f"+{e.x_root - self._dx}+{e.y_root - self._dy}")

    def _toggle_top(self):
        self.root.attributes("-topmost", self.topmost.get())
        self._save_state()

    def _remember_pos(self):
        if self.root.overrideredirect() and self.root.state() == "normal":
            self.pos = (self.root.winfo_x(), self.root.winfo_y())
        self._save_state()

    def _load_state(self):
        try:
            with open(STATE_FILE) as f:
                return json.load(f)
        except Exception:
            return {}

    def _save_state(self):
        if self.root.overrideredirect() and self.root.state() == "normal":
            self.pos = (self.root.winfo_x(), self.root.winfo_y())
        try:
            with open(STATE_FILE, "w") as f:
                json.dump({"x": self.pos[0], "y": self.pos[1],
                           "topmost": self.topmost.get(),
                           "min_target": self.min_target.get(),
                           "gpu": self.wanted_gpu,
                           "hidden": [k for k, v in self.show.items() if not v.get()]}, f)
        except Exception:
            pass

    def quit(self):
        self._save_state()
        self.tray.hide()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    root.title("System Meter")
    Meter(root)
    root.mainloop()

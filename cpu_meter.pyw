"""Small always-on-top system meter: CPU, memory and GPU.

CPU usage and speed come from Windows performance counters (same source as
Task Manager). CPU temperature comes from LibreHardwareMonitor's WMI feed when
it is running, otherwise from the ACPI thermal zone if the board exposes one.
Memory comes from psutil. GPU readings come from NVIDIA's nvml.dll, which is
installed with the driver.

Drag to move. Right-click for options. Position is remembered.
"""
import ctypes
import json
import os
import tkinter as tk
import urllib.request

import psutil
import pythoncom
import win32com.client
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


class Gpu:
    """First NVIDIA GPU via nvml.dll: usage, temperature, core clock, VRAM."""

    NVML_TEMPERATURE_GPU = 0
    NVML_CLOCK_GRAPHICS = 0

    def __init__(self):
        self.ok = False
        self.max_mhz = 0
        try:
            self.nvml = ctypes.WinDLL("nvml.dll")
        except OSError:
            path = os.path.expandvars(r"%ProgramFiles%\NVIDIA Corporation\NVSMI\nvml.dll")
            try:
                self.nvml = ctypes.WinDLL(path)
            except OSError:
                return
        if self.nvml.nvmlInit_v2() != 0:
            return
        self.handle = ctypes.c_void_p()
        if self.nvml.nvmlDeviceGetHandleByIndex_v2(0, ctypes.byref(self.handle)) != 0:
            return
        m = ctypes.c_uint()
        if self.nvml.nvmlDeviceGetMaxClockInfo(self.handle, self.NVML_CLOCK_GRAPHICS, ctypes.byref(m)) == 0:
            self.max_mhz = m.value
        self.ok = True

    def read(self):
        """Return (usage_pct, temp_c, core_mhz, vram_used_bytes, vram_total_bytes) or None."""
        if not self.ok:
            return None
        t, clk, mem, util = ctypes.c_uint(), ctypes.c_uint(), _NvmlMemory(), _NvmlUtilization()
        n = self.nvml
        if (n.nvmlDeviceGetUtilizationRates(self.handle, ctypes.byref(util))
                or n.nvmlDeviceGetTemperature(self.handle, self.NVML_TEMPERATURE_GPU, ctypes.byref(t))
                or n.nvmlDeviceGetClockInfo(self.handle, self.NVML_CLOCK_GRAPHICS, ctypes.byref(clk))
                or n.nvmlDeviceGetMemoryInfo(self.handle, ctypes.byref(mem))):
            return None
        return util.gpu, t.value, clk.value, mem.used, mem.total


# ---------- UI ----------

GB = 1024 ** 3

# (section title, [(row key, row label), ...])
LAYOUT = [
    ("CPU", [("use", "Usage"), ("mhz", "Speed"), ("tmp", "Temp")]),
    ("MEMORY", [("ram", "RAM")]),
    ("GPU", [("guse", "Usage"), ("gtmp", "Temp"), ("gmhz", "Speed"), ("vram", "VRAM")]),
]


class Meter:
    W = 240
    ROW_H = 38
    HEAD_H = 24
    SPARK_H = 30
    HIST = 60

    def __init__(self, root):
        pythoncom.CoInitialize()
        self.root = root
        self.counters = Counters()
        self.temp = Temperature()
        self.gpu = Gpu()
        self.history = [0.0] * self.HIST
        self.max_mhz_seen = self.counters.base_mhz * 1.45 or 5000
        self.tick = 0

        state = self._load_state()
        root.overrideredirect(True)
        root.attributes("-topmost", state.get("topmost", True))
        root.attributes("-alpha", 0.94)
        root.configure(bg=BG)

        self.c = tk.Canvas(root, width=self.W, bg=BG, highlightthickness=0)
        self.c.pack()
        self.rows = {}
        self.badges = {}
        y = 4
        for title, rows in LAYOUT:
            self.c.create_text(12, y + 10, text=title, fill=DIM, anchor="w", font=("Segoe UI Semibold", 9))
            self.badges[title] = self.c.create_text(self.W - 12, y + 10, text="", fill=DIM, anchor="e",
                                                    font=("Segoe UI", 8))
            y += self.HEAD_H
            for key, label in rows:
                self._make_row(key, label, y)
                y += self.ROW_H
            if title == "CPU":
                self.spark_top = y
                self.c.create_rectangle(12, y, self.W - 12, y + 24, outline=TRACK)
                self.spark = self.c.create_line(0, 0, 0, 0, fill=ACCENT, width=1.5)
                y += self.SPARK_H
            y += 4
        h = y + 4
        self.c.configure(height=h)
        root.geometry(f"{self.W}x{h}+{state.get('x', 40)}+{state.get('y', 40)}")

        if self.gpu.ok:
            self.c.itemconfigure(self.badges["GPU"], text=self._gpu_name())
        self.c.itemconfigure(self.badges["MEMORY"], text=f"{psutil.virtual_memory().total / GB:.0f} GB")

        self.menu = tk.Menu(root, tearoff=0)
        self.topmost = tk.BooleanVar(value=state.get("topmost", True))
        self.menu.add_checkbutton(label="Always on top", variable=self.topmost, command=self._toggle_top)
        self.menu.add_separator()
        self.menu.add_command(label="Exit", command=self.quit)

        self.c.bind("<ButtonPress-1>", self._start_drag)
        self.c.bind("<B1-Motion>", self._drag)
        self.c.bind("<ButtonRelease-1>", lambda e: self._save_state())
        self.c.bind("<Button-3>", lambda e: self.menu.tk_popup(e.x_root, e.y_root))

        self.update()

    def _make_row(self, key, label, y0):
        self.c.create_text(12, y0 + 10, text=label, fill=DIM, anchor="w", font=("Segoe UI", 9))
        val = self.c.create_text(self.W - 12, y0 + 10, text="—", fill=FG, anchor="e",
                                 font=("Segoe UI Semibold", 12))
        self.c.create_rectangle(12, y0 + 24, self.W - 12, y0 + 28, fill=TRACK, width=0)
        bar = self.c.create_rectangle(12, y0 + 24, 12, y0 + 28, fill=ACCENT, width=0)
        self.rows[key] = (val, bar)

    def _gpu_name(self):
        buf = ctypes.create_string_buffer(96)
        if self.gpu.nvml.nvmlDeviceGetName(self.gpu.handle, buf, 96) == 0:
            return buf.value.decode(errors="replace").replace("NVIDIA GeForce ", "")
        return ""

    # --- loop ---
    def update(self):
        try:
            use, mhz = self.counters.read()
        except Exception:
            use, mhz = 0.0, 0.0
        self.max_mhz_seen = max(self.max_mhz_seen, mhz)

        self._set("use", f"{use:.0f}%", use / 100, self._grade(use, 60, 85))
        self._set("mhz", f"{mhz / 1000:.2f} GHz" if mhz else "—", mhz / self.max_mhz_seen, ACCENT)

        if self.tick % 2 == 0:  # CPU temperature every 2 s; WMI is slower
            t = self.temp.read()
            if t is None:
                self._set("tmp", "n/a", 0, DIM)
                self.c.itemconfigure(self.badges["CPU"], text="temp: run LibreHardwareMonitor")
            else:
                self._set("tmp", f"{t:.0f} °C", t / 100, self._grade(t, 70, 85))
                self.c.itemconfigure(self.badges["CPU"], text=self.temp.source)

        vm = psutil.virtual_memory()
        self._set("ram", f"{vm.used / GB:.1f} / {vm.total / GB:.0f} GB", vm.percent / 100,
                  self._grade(vm.percent, 75, 90))

        g = self.gpu.read()
        if g is None:
            for key in ("guse", "gtmp", "gmhz", "vram"):
                self._set(key, "n/a", 0, DIM)
        else:
            guse, gt, gmhz, used, total = g
            self._set("guse", f"{guse}%", guse / 100, self._grade(guse, 60, 85))
            self._set("gtmp", f"{gt} °C", gt / 100, self._grade(gt, 75, 85))
            self._set("gmhz", f"{gmhz} MHz", gmhz / (self.gpu.max_mhz or 2100), GPU_ACCENT)
            pct = 100 * used / total if total else 0
            self._set("vram", f"{used / GB:.1f} / {total / GB:.0f} GB", pct / 100, self._grade(pct, 80, 95))

        self.history = self.history[1:] + [use]
        self._draw_spark()
        self.tick += 1
        self.root.after(INTERVAL_MS, self.update)

    def _set(self, key, text, frac, color):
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
        left, right = 13, self.W - 13
        top, bot = self.spark_top + 2, self.spark_top + 22
        step = (right - left) / (self.HIST - 1)
        pts = []
        for i, v in enumerate(self.history):
            pts += [left + i * step, bot - (bot - top) * v / 100]
        self.c.coords(self.spark, *pts)

    # --- window behaviour ---
    def _start_drag(self, e):
        self._dx, self._dy = e.x, e.y

    def _drag(self, e):
        self.root.geometry(f"+{e.x_root - self._dx}+{e.y_root - self._dy}")

    def _toggle_top(self):
        self.root.attributes("-topmost", self.topmost.get())
        self._save_state()

    def _load_state(self):
        try:
            with open(STATE_FILE) as f:
                return json.load(f)
        except Exception:
            return {}

    def _save_state(self):
        try:
            with open(STATE_FILE, "w") as f:
                json.dump({"x": self.root.winfo_x(), "y": self.root.winfo_y(),
                           "topmost": self.topmost.get()}, f)
        except Exception:
            pass

    def quit(self):
        self._save_state()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    root.title("System Meter")
    Meter(root)
    root.mainloop()

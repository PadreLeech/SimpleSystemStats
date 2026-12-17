# System Meter

A small always-on-top Windows desktop meter showing:

- **CPU**: usage %, effective clock speed (incl. boost), temperature, 60 s usage graph
- **Memory**: RAM used / total
- **GPU** (NVIDIA): temperature, core clock, VRAM used / total

Drag to move, right-click for *Always on top* / *Exit*. Position is remembered.

## Run

Needs Python 3 on Windows. Install the dependencies once:

```powershell
pip install -r requirements.txt
```

Then start it:

```powershell
pythonw cpu_meter.pyw
```

## Sources

- CPU usage/speed: Windows performance counters (same as Task Manager)
- CPU temperature: [LibreHardwareMonitor](https://github.com/LibreHardwareMonitor/LibreHardwareMonitor), which must be running as administrator. The meter reads its web server at `http://127.0.0.1:8085/data.json` (turn on *Options → Remote Web Server → Run*), or its WMI feed in older versions, and falls back to the ACPI thermal zone if the board exposes one.
- GPU: `nvml.dll`, installed with the NVIDIA driver

# System Meter

A small always-on-top Windows desktop meter showing:

- **CPU**: usage %, effective clock speed (incl. boost), temperature, 60 s usage graph
- **Memory**: RAM used / total
- **GPU** (NVIDIA): temperature, core clock, VRAM used / total

Drag to move, right-click for *Always on top* / *Exit*. Position is remembered.

## Run

```powershell
pythonw cpu_meter.pyw
```

Needs Python 3 with `psutil` and `pywin32`.

## Sources

- CPU usage/speed: Windows performance counters (same as Task Manager)
- CPU temperature: [LibreHardwareMonitor](https://github.com/LibreHardwareMonitor/LibreHardwareMonitor) WMI feed while it runs as administrator (falls back to ACPI thermal zone if the board exposes one)
- GPU: `nvml.dll`, installed with the NVIDIA driver

# System Meter

A small always-on-top Windows desktop meter showing:

- **CPU**: usage %, effective clock speed (incl. boost), temperature, 60 s usage graph
- **Memory**: RAM used / total
- **GPU**: usage %, temperature, core clock, VRAM used / total
- **Network**: download and upload speed (Mbps, like Task Manager)

Drag to move. Right-click for:

- **Show**: tick which readings you want; sections with nothing ticked disappear
- **GPU**: pick which graphics card to show. Discrete cards are the default over onboard graphics; *Refresh list* looks again (e.g. after starting LibreHardwareMonitor)
- **Minimize to system tray** / **Minimize to taskbar**, and which one the **—** button in the corner uses
- **Always on top** and **Exit**

In the tray, hover the icon for a quick CPU / GPU / network summary; click it to bring the meter back, or right-click it to exit. Position and choices are remembered.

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
- GPU: NVIDIA cards via `nvml.dll`, installed with the driver. AMD and Intel GPUs, onboard graphics included, via LibreHardwareMonitor's web server
- Memory and network: `psutil`

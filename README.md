# WLANMon

A live Wi-Fi monitor for Windows. It shows what your adapter is doing right now (signal, channel, rates, roaming), pings the targets you choose and graphs latency next to signal strength, and maps every nearby access point by band, channel, width and utilization.

## Origin

This is an improved version of [mackenziewifi/netsh-wlanmon](https://github.com/mackenziewifi/netsh-wlanmon), which this repo was forked from. That project in turn was inspired by [Nigel Bowden's PowerShell script](http://wifinigel.blogspot.com/2016/09/getting-data-out-of-windows-netsh-wlan.html). The rewrite keeps the original idea (a live GUI over `netsh wlan show interfaces` with a roaming log and optional CSV logging) and adds the ping graph, the Spectrum page, a resizable UI and saved settings.

## Requirements

- Windows 10 or 11 with a Wi-Fi adapter (the ping graph works without one, but the Wi-Fi pages will be empty).
- Windows PowerShell 5.1 (built in). PowerShell 7 on Windows is intended to work but has had less testing.
- No admin rights and no extra modules.

## Quick start

1. Open PowerShell in the folder that contains `WLANMon.ps1`.
2. Run:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\WLANMon.ps1
   ```

   `-ExecutionPolicy Bypass` applies to that one process only, so you don't need to change the machine's policy.
3. The window opens and **monitoring starts automatically**. Within a few seconds you should see the status cards fill in and the ping graph start drawing.

Logging to CSV is **on by default**, so files are written to `Documents\WLANMon` as soon as monitoring starts. The logs contain SSIDs, BSSIDs and MAC addresses, so treat them as internal data. To turn logging off, untick **Log to CSV** in the header or the logging checkbox in **Settings** (see [Settings](#settings)).

To quit, close the window, or press **Ctrl+C in the PowerShell console**. Both save your settings and close any open log files cleanly.

## Using it

The window has a header, a row of status cards, and seven pages you switch between with the buttons under the cards.

### Header
- **Wi-Fi adapter:** pick the adapter to watch if you have more than one.
- **Stop / Start:** pauses or resumes WLAN polling, pinging and logging. When you press Stop, the Live graph and Airtime graph freeze as they are (the time axis stops moving too), so you can hover over and inspect them. Data already on the graph stays until you press **Clear data**. Pressing Start again resumes the graphs, with a gap for the time you were stopped.
- **Log to CSV:** a quick switch for CSV logging, always visible. It is the same setting as the checkbox on the Settings page; the folder and file name prefix are still set there.
- **Connection indicator:** ● Connected, ● Disconnected or ● No Wi-Fi adapter.
- **Status text (top right):** progress and any problems, such as a failed ping or a log file that couldn't be opened. Errors show in red.

### Status cards
The top row shows Network (SSID and BSSID), Signal (live dBm from the driver, and %), Channel (with band and radio type), TX rate, RX rate and Security. Signal and rates turn red, with a text note, when they fall below the thresholds in Settings.

A slim second row shows the **Wi-Fi adapter** (driver description, interface name and MAC address) and **IP · GW · DNS** (the adapter's IPv4 address with prefix length, default gateway and DNS servers). These stay filled in when disconnected if the adapter still has an address.

**Hover over any card** to see its full, untruncated details in a pop-up. This is useful when a narrow window cuts the text off with "…". The adapter and IP cards also show the GUID and subnet mask there.

### Live graph
- One coloured line per ping target (latency, left axis). Red triangles and red vertical lines mark lost pings. A dashed amber line marks your latency limit.
- Purple dashed vertical lines mark roams. The grey line is your signal strength on the right axis; untick **Show signal (RSSI)** to hide it.
- **Time window** switches between 1, 5, 15 and 30 minutes. Hover the graph to read exact values at that moment.
- The table underneath shows Last, Min, Avg, Max, Jitter, Loss and Samples for each target over the selected window.
- **Highlight one target:** click its row in the table. The graph dims everything and redraws that target's line thick and on top, with its lost-ping markers. Tick **Show only the selected target** to hide the other targets completely instead (the latency scale still covers all targets). Press **Clear highlight** to go back to showing everything. The highlight is cleared if the table is rebuilt, for example when a DNS target is added or removed after a roam.

### Airtime
Graphs the **channel utilization** (left axis, %) and **connected client count** (right axis) of the access point you are connected to, over the same 1/5/15/30 minute window as the live graph. It samples every 5 seconds while monitoring is running, whichever page is showing.
- The header shows the AP's SSID, BSSID and channel with the latest values. A purple dashed line marks where your BSSID changed (a roam). Hover the graph for the exact values at that moment.
- These numbers come from the AP's own beacons (the BSS Load element), so they only appear if the AP advertises them. If it doesn't, the page says so.
- Windows only updates this data when it rescans, which can be a minute or more when you are connected, so the lines may be flat for a while. Tick **Ask Windows for a fresh scan every 30 s** to request scans more often. Windows may throttle them, and some drivers briefly pause traffic during a scan, so it is off by default.
- **Clear data** (here or on the Live graph page) empties the history.
- With logging on, every sample is also written to the airtime CSV (see [Settings](#settings)).

### Spectrum
Shows every access point your adapter can see, one chart each for 2.4, 5 and 6 GHz.
- Each AP is a trapezoid on its channel. Its width is the AP's real channel width (20/40/80/160 MHz) and its height is its signal strength. APs with the same SSID share a colour. Your connected AP is drawn thicker and marked ● in the table.
- A colour strip under each chart shows channel utilization for that part of the band: green under 30%, amber 30–60%, red over 60%, grey when unknown.
- **Show bands:** tick or untick **2.4 GHz**, **5 GHz** and **6 GHz** above the charts. The bands left ticked share the chart area equally, so leaving just one ticked makes it fill the whole area. The AP table underneath is filtered the same way and only lists APs on the ticked bands (the count in the info line still covers all bands). The choice resets to all three when the app restarts.
- **Filter:** type in the **Filter** box on the toolbar to narrow both the charts and the AP table as you type; **Clear** empties it. It works together with the band checkboxes. Separate terms with spaces; every term must match.
  - A plain term is a case-insensitive substring match against SSID, BSSID, band, channel, width, radio and security (e.g. `corp`, `5 GHz`, `ax`).
  - Prefix a term with a field to search only that field: `ssid:`, `bssid:`, `band:`, `radio:`, `auth:` (substring), `ch:` / `channel:` and `width:` (exact, so `ch:36` does not match 136), and `dbm:` with an optional comparison (`dbm:>-70`, `dbm:<=-80`, `dbm:-65`).
  - Example: `ssid:corp band:5 dbm:>-70`. The filter resets when the app restarts.
- Hover a shape for SSID, BSSID, channel, width, signal, utilization and client count.
- Click a row in the table to highlight that AP on the charts: only that BSSID gets a white outline and its SSID label, and it is drawn on top. Every other AP dims. You can also click a shape on a chart to select its row. Click empty space to clear.
- Drag the thin bar between the charts and the table to give either one more room.
- The table lists every AP; click a column header to sort. Columns: SSID, BSSID, Band, Channel, Width, Signal, Signal %, Util %, Clients, Radio, Security.
- The page refreshes every 5 seconds while it is open. **Scan now** asks the driver for a fresh scan (the list is re-read three times at 4-second intervals, so new results appear within about 12 seconds). The list combines two sources: the `netsh` scan list and the driver's own BSS list. An AP that only the driver reports is still shown, with its security column blank, and the info line says how many were added ("+N from driver list"). **Auto-scan every 10 s while this page is open** (unticked by default) asks the adapter for a fresh scan every 10 seconds while you are on the Spectrum page, which keeps weak and DFS APs in Windows' list much better than waiting for its own scans. Scanning takes the radio off your AP's channel for a moment, so it can cause small latency spikes on the ping graph about every 10 seconds; the page itself carries a yellow warning line about this under the toolbar. Tick it only when you want the fuller Spectrum picture, and untick it while measuring latency. The setting is not saved, so it is off again after a restart. An AP that was heard before but is missing from the latest scan is kept for 2 minutes instead of vanishing: it is drawn faint, greyed in the table with "(last heard Ns ago)" next to its name, and counted in the info line as "held". After 2 minutes without being heard it is dropped. Some APs can be missing from a normal scan, especially weak ones and DFS or 6 GHz channels. Pressing **Scan now** a couple of times usually finds them.

### Survey
Walk a floor plan, click where you are standing, and build a heat map of what the adapter measured there. Everything stays in this one script; nothing extra to install.

1. **Load floor plan…** and pick a PNG, JPG, BMP, GIF or TIFF image (export a PDF page to an image first; very large images are shrunk to 4000 px on the long side).
2. **Set scale** (optional): click both ends of a distance you know (a wall, door to door), then enter its length in feet or metres. This adds a scale bar and lets **Reach** be set in real units.
3. Stand somewhere on the plan and **left-click that spot on the map**. WLANMon measures for the **Measure for** time (default 5 s): signal (averaged over that time), connected AP, channel, TX/RX rate, ping latency and loss, channel utilization, and every AP the driver can hear. A ring fills while it measures, so stay put. Monitoring must be running and the adapter connected.
4. Repeat around the building. **Click an existing pin** (or right-click it, or pick its row in the table) to select it instead of measuring again; **Delete point** or the Delete key removes it. Hover a pin for its details. Click empty map, more than a pin's width from any pin, to take a new point.

**Maximize map** (or **F11**) hides the header, status cards, page tabs and the two tables so the floor plan fills the window while you walk the survey; the survey toolbars and info line stay. **Restore** (or **Esc**, or **F11** again) brings everything back. Start monitoring before maximizing, because the Start button is in the hidden header. Switching to another page also restores the layout.

**Nearby APs:** the table at the bottom right lists every AP heard at the selected point (SSID, BSSID, band, channel, width, signal, utilization), strongest first, with the AP you were connected to in blue. The AP filter applies. Tick **APs (estimated)** to draw them on the plan as diamonds (amber 2.4 GHz, blue 5 GHz, purple 6 GHz). Windows can't report where an AP is, so each one is placed at the average of the points that heard it, weighted towards where it was loudest: treat it as a rough guide that improves with more points around the AP. BSSIDs that differ only in their last octet (several SSIDs on one radio) share one marker, labelled "SSID +N". With a pin selected, only the APs heard at that pin are drawn, joined to it by dashed lines and labelled with their signal there; with nothing selected, all APs heard at -80 dBm or better are drawn.

**Show** picks what the map colours: signal of the connected AP, strongest AP matching the filter, number of APs heard at or above your minimum-signal threshold, channel utilization, ping latency, ping loss, or receive/transmit rate. Changing it recolours the existing points, nothing is re-measured. **AP filter** uses the Spectrum filter syntax (`ssid:corp band:5`) and applies to the two per-AP metrics, so you can map just one SSID or one band. **Colours** switches between a colour-blind-safe ramp (default, dark purple = poor to yellow = good) and red to green. The legend under the map shows the scale; for latency, loss and utilization lower is better.

**Reach** is how far a measurement's colour spreads before fading out (default 30 ft / 10 m once the scale is set). The map blends nearby points and leaves unmeasured areas clear, so it never claims coverage far from where you actually measured. Untick **Heat map** or **Pins** to see just one.

**Fresh scan at each point** (on by default) asks the adapter to rescan when you click so neighbouring APs are current. Scanning takes the radio off your channel for a moment, so it can cause a brief latency spike or lost ping at that point; untick it when ping results matter more than the AP list.

**Save survey…** writes a `.json` file plus a copy of the floor plan beside it (default folder: `Surveys` inside your log folder). After the first save every new point is saved automatically, and you are asked before closing or replacing a survey with unsaved points. **Open survey…** reloads it, and you can keep adding points. **Export PNG…** saves the plan with heat map, pins and legend as a picture for reports.

Limits: a laptop radio is not a calibrated survey instrument, so use this to find weak spots and compare before/after, not for engineering-grade design. Neighbour-AP data comes from Windows' scan cache and can lag a few seconds. The map interpolates between points and does not model walls. Survey files hold SSIDs, BSSIDs and your floor plan, so handle them as Internal data like the logs.

### Roaming log
Every time your BSSID changes it records the time, the old and new BSSID, the channel, your signal before and after, and how long you were disconnected. Select rows and use **Copy selected**, or **Export CSV…** to save the list.

### Ping targets
- Two fixed targets are set up on a fresh install: your Wi-Fi adapter's default gateway (`gateway`) and `8.8.8.8`. On top of that, **one target is added automatically for each DNS server the adapter actually has**, named `DNS <address>`. A network with one DNS server gets one target, with no failing second row.
- The `gateway` keyword and the automatic DNS targets follow the adapter. The gateway is looked up again on every ping, and the DNS targets are re-checked about once a second. After a DHCP change or a roam to a network with different servers, targets for servers that went away are removed and new ones appear, so the graph history of a removed DNS target is dropped.
- Automatic DNS targets are not saved with your list (they are rebuilt from the adapter each time). You can untick one to pause it. **Removing** one turns the automatic DNS targets off; type `dns` in the host box and press **Add** to turn them back on. If the same address is already in your list (for example you typed `1.1.1.1` and it is also your DNS server), it is not added twice.
- Your own targets are saved and restored. Older saved lists that contain the fixed `dns1` or `dns2` entries from an earlier build have those entries dropped, because the automatic DNS targets replace them.
- Your target list is saved. If you ran an earlier version, `DNS server 1` and `DNS server 2` are added to your list once, right after the gateway. If you remove them, they stay removed.
- To add one, fill in **Name (optional)** and **Host / IP**, then press **Add** (or Enter). The name is a friendly label for the graph and logs; if you leave it blank the host is used. The host can be an IPv4/IPv6 address, a host name, `gateway` for the adapter's default gateway, or `dns` to turn the automatic DNS targets back on. Hover either box for a description; an examples line sits under the boxes. You can add up to 16.
- Untick a target to pause it, or select it and press **Remove selected**.
- **Interval**, **Timeout**, **Packet size** and **Latency limit** apply to all targets and take effect immediately.

### Settings
- **Minimum signal (dBm)** and **Minimum data rate (Mbps):** the thresholds that turn the cards red. They apply immediately. The minimum signal is also drawn on the live graph as a dashed red line on the right (dBm) axis.
- **Logging:** on by default. Untick the box to stop writing CSV files; while it is ticked, files are written while monitoring is running, choose the folder and a file name prefix, and use **Open log folder** to find them. By default logs go to `Documents\WLANMon`. A line under the buttons shows whether logging is active, how many rows have been written and the two file paths.
  - `<prefix>-<timestamp>.csv` holds one WLAN row per second.
  - `<prefix>-ping-<timestamp>.csv` holds one row per ping result.
  - `<prefix>-airtime-<timestamp>.csv` holds one row every 5 seconds for the connected AP: time, SSID, BSSID, band, channel, channel utilization %, client count and RSSI. Blank means the AP does not advertise it.
  - **All times are UTC**: the `TimeUtc` column in every log, the timestamp in the file names (ending in `Z`), and the clock labels on the graphs, roaming list and status text (marked `Z` or `UTC`).
  - All three are UTF-8 with BOM, so they open correctly in Excel.

Everything you change is saved to `%APPDATA%\WLANMon\settings.json` and restored next time, including the window size.

## Running in the background (no window)

Add `-Headless` to run without any UI. It does the same monitoring (pings your saved targets, polls the Wi-Fi adapter, samples airtime of the connected AP) and always writes the three CSV logs, which makes it suitable for long unattended captures or a scheduled task.

```powershell
# Until you press Ctrl+C
powershell -NoProfile -ExecutionPolicy Bypass -File .\WLANMon.ps1 -Headless

# For 2 hours, logging to a specific folder, hidden window
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File .\WLANMon.ps1 -Headless -Minutes 120 -LogFolder D:\WifiLogs
```

| Option | Meaning |
|---|---|
| `-Headless` | Run with no window. |
| `-Minutes <n>` | Stop after `n` minutes. Default `0` = run until stopped. |
| `-LogFolder <path>` | Write logs here instead of the saved log folder. |
| `-Interface <name>` | Wi-Fi interface to watch (as shown in the adapter picker, for example `Wi-Fi`). Default: the first one. |

- It uses your saved settings (ping targets, interval, timeout, packet size, log folder and file name prefix) but never changes them. Set the targets up once in the normal window first.
- Output goes to the console: the three log paths at start, a one-line summary every minute (per-target average and loss, airtime, rows written) and a line whenever you roam.
- Stop it with **Ctrl+C**. If it is running hidden, end the `powershell.exe` process (Task Manager or `Stop-Process`). Rows are written to disk as they happen, so nothing is lost either way.
- Run it as the signed-in user. The Wi-Fi data comes from your session, and Windows' Location setting still affects what the scan list shows.

## Troubleshooting

| Symptom | What to check |
|---|---|
| Spectrum page is empty | Turn on **Location services** (Settings > Privacy & security > Location). Recent Windows builds hide the scan list without it. Then press **Scan now**. |
| Spectrum list looks stale | Windows only rescans about once a minute on its own. Press **Scan now**. Windows may throttle repeated scans. |
| Width and utilization columns show "–" | Utilization and client count only appear when the AP advertises them, so some APs never show them. If the info line says "width/utilization unavailable", the driver call failed and curves fall back to 20 MHz. |
| No 6 GHz networks | Your adapter needs Wi-Fi 6E or 7 support. |
| Every ping says "Timed out" | The network may block ICMP to that target. Try another target, such as an internal host. |
| A ping shows "Failed: …" or "No gateway" | The status text names the reason (for example, the host name can't be resolved, or there is no default gateway on that adapter). |
| Cards are blank and the pill says "No Wi-Fi adapter" | The WLAN AutoConfig service isn't running, or the machine has no Wi-Fi adapter. |
| Red text at the top right | It shows the error and, for code errors, a line number in `WLANMon.ps1`. Include it if you report a bug. |
| Some fields are blank | `netsh` labels are matched in English; on other languages some fields may be blank. |

## Notes and limitations

- The Signal card, graph, roam list and WLAN log use the live RSSI the driver reports for the current connection (labelled "live" on the card; logged as `SignalDbmSource` = `measured`). If the driver does not provide it, the dBm falls back to the usual estimate from Windows' percentage (`percent / 2 - 100`, labelled "est.", logged as `estimated`). The Spectrum page uses the real RSSI from each AP's beacon data.
- There is no noise-floor data. The utilization strip is airtime utilization as each AP reports it, not an interference measurement.
- Logs contain SSIDs, BSSIDs and MAC addresses. Treat them as **Internal** data and keep them out of source control (`.gitignore` already excludes them). Text that starts with `=`, `+`, `-` or `@` is prefixed in CSV output to prevent spreadsheet formula injection.
- Ping uses .NET's `Ping` class directly. It does not run `ping.exe`, and typed host names are validated before use.
- This is a beta. It has been run on Windows PowerShell 5.1; please report anything odd.


## Version history

- **1.0.0-beta:** rewrite. Timer-based (no more frozen window), structured parsing, multi-adapter, multi-target ping graph, Spectrum page with channel width and utilization, Airtime page and log for the connected AP, redesigned UI, saved settings, safer CSV logging.
- **0.02:** log output changed to ASCII so the CSV opens correctly in Excel (original fork).
- **0.01:** original fork.

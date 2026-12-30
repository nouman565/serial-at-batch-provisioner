# Serial AT Batch Provisioner

A plug-and-play Python CLI tool that automates batch provisioning of USB/serial IoT, POS, and cellular modem modules—replacing repetitive manual flashing in serial terminals (like SSCOM or PuTTY).

Plug in a device via USB, and the tool automatically runs your AT command sequence, verifies every response, extracts the device's **IMEI / Serial Number**, gives instant audio **PASS / FAIL** feedback, and logs each unit to a formatted **Excel (`.xlsx`)** report with CSV backup.

![Demo Preview](docs/demo.png)

---

## Why I Built This
Manually typing AT commands into a serial terminal for dozens or hundreds of POS/IoT units is slow, repetitive, and error-prone—especially when verifying firmware versions and tracking which devices have already been configured.

This tool turns that workflow into a fast, zero-click **plug → verify → log → unplug** loop.

## Features
- **Zero-click USB batch detection** — Automatically detects newly connected COM ports (ignores Bluetooth/virtual ports) and waits for unplug before cycling to the next unit.
- **Config-driven command sequences** — All serial settings (`baud_rate`, `DTR`, `RTS`, line endings), AT commands, and validation rules live in `config.json` (kept out of version control).
- **Secret masking in console output** — Optional `"display"` field prevents passwords or tokens from showing in terminal logs.
- **Flexible response verification** — Supports `contains`, `ok_word` (matches `OK`/`OKAY`), and `regex` checks. Stops immediately on the first failed step or `ERROR`.
- **Automatic IMEI & Serial Number extraction** — Reads identifiers from `ATI` output, standard `AT+GSN` / `AT+CGSN` queries, and USB serial descriptor fallback.
- **Duplicate detection** — Warns if an IMEI marked `PASS` in a previous session is connected again.
- **Audit-ready Excel + CSV logging** — Stores IMEIs as text (prevents Excel scientific notation like `8.61E+14`), color-codes `PASS` (green) and `FAIL` (red), freezes header rows, and keeps a CSV backup if the Excel file is open.
- **Audio feedback (Windows)** — Distinct `PASS` (double high tone) and `FAIL` (low tone) beeps so operators can work hands-free.

## Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Create your local config
Copy the example template and edit it with your device's baud rate, AT commands, and expected responses:
```bash
cp config.example.json config.json
```
*(In Windows PowerShell: `Copy-Item config.example.json config.json`)*

### 3. Run the provisioner
Close any open serial terminal (SSCOM, PuTTY, Tera Term, etc.), then run:
```bash
python provisioner.py
```
Or double-click `run.bat` on Windows.

## Configuration Overview (`config.json`)
| Section | Purpose |
|---|---|
| `serial` | Baud rate, line ending (`\r\n`), `dtr`, `rts`, and flow control flags |
| `timing` | Command timeout, post-connect settle delay, inter-command delay, USB poll interval |
| `port_filter` | Ignore keywords (e.g. `bluetooth`) or restrict to a specific USB device description |
| `identity` | AT commands tried for IMEI and serial number detection |
| `logging` | Output filenames for Excel (`.xlsx`) and CSV backup |
| `commands` | Ordered list of `{ command, check, expected, display }` steps |

## Example Console Output
```text
================================================================
Device #1 detected on COM11 (USB Serial Device)
Waiting 1.0s for port to settle...
[1/5] Sending: ATI
      Detected IMEI: 860000000000001 | Serial: SN-DEMO-001
      Response: YOUR_EXPECTED_FIRMWARE_VERSION OK
      Status  : PASS
[2/5] Sending: AT+MQTTCFG=DOMAIN,mqtt.example.com
      Response: OK
      Status  : PASS
...
[5/5] Sending: AT+MQTTCFG=PASS,********
      Response: OK
      Status  : PASS

>>> DEVICE #1 (IMEI: 860000000000001): ALL 5 COMMANDS PASSED! <<<
Session totals -> Passed: 1 | Failed: 0 | Total: 1
Unplug COM11 and connect the next device... (Ctrl+C to stop)
```

## Security Note
Never commit `config.json`, real credentials, firmware identifiers, or `.xlsx` / `.csv` device logs containing IMEIs. They are already excluded via `.gitignore`.

## License
MIT License — free to use, adapt, and extend.

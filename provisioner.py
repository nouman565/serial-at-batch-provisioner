"""
Serial AT Batch Provisioner
---------------------------
Automated plug-and-play provisioning tool for serial/USB IoT & POS modules.

Detects newly connected COM ports, runs a configurable sequence of AT commands
from `config.json`, verifies responses, extracts device IMEI / Serial Number,
gives audio PASS/FAIL feedback, and logs every unit to formatted Excel (.xlsx)
and CSV backup files.

Usage:
    python provisioner.py
    python provisioner.py --config config.json
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import serial
    from serial.tools import list_ports
except ImportError:
    print("Missing dependency: pyserial")
    print("Install dependencies with:  pip install -r requirements.txt")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import winsound
except ImportError:
    winsound = None  # Non-Windows fallback


# ============================================================
# CONSTANTS & REGEX
# ============================================================
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = BASE_DIR / "config.json"

LOG_HEADERS = [
    "Timestamp",
    "Device #",
    "IMEI",
    "Serial Number",
    "Port",
    "Status",
    "Failed Step",
    "Details",
]

OK_WORD_RE = re.compile(r"\b(ok|okay)\b", re.IGNORECASE)
ERROR_RE = re.compile(r"\b(error|fail|failed)\b", re.IGNORECASE)
IMEI_RE = re.compile(r"\b(\d{14,17})\b")
SN_LABEL_RE = re.compile(
    r"\b(?:SN|SERIAL|S/N)\s*[:=]\s*([A-Za-z0-9\-_]{4,})", re.IGNORECASE
)


# ============================================================
# CONFIGURATION LOADER
# ============================================================
def load_config(config_path: Path) -> dict[str, Any]:
    if not config_path.exists():
        print(f"[ERROR] Config file not found: {config_path}")
        print("Copy 'config.example.json' to 'config.json' and fill in your settings.")
        sys.exit(1)

    with config_path.open("r", encoding="utf-8") as f:
        cfg = json.load(f)

    if "commands" not in cfg or not isinstance(cfg["commands"], list) or not cfg["commands"]:
        print("[ERROR] 'commands' must be a non-empty list in config.json")
        sys.exit(1)

    return cfg


# ============================================================
# HARDWARE & AUDIO HELPERS
# ============================================================
def beep_success(enabled: bool = True) -> None:
    if enabled and winsound:
        winsound.Beep(1200, 120)
        winsound.Beep(1600, 160)


def beep_failure(enabled: bool = True) -> None:
    if enabled and winsound:
        winsound.Beep(400, 400)


def get_candidate_ports(
    ignored_keywords: tuple[str, ...], description_filter: str
) -> dict[str, tuple[str, str]]:
    """Return {device_name: (description, usb_serial_number)} for eligible serial ports."""
    ports: dict[str, tuple[str, str]] = {}
    for p in list_ports.comports():
        desc = (p.description or "").strip()
        hwid = (p.hwid or "").strip()
        usb_sn = (getattr(p, "serial_number", None) or "").strip()
        combined = f"{desc} {hwid}".lower()
        if any(kw.lower() in combined for kw in ignored_keywords):
            continue
        if description_filter and description_filter.lower() not in combined:
            continue
        ports[p.device] = (desc, usb_sn)
    return ports


# ============================================================
# SERIAL COMMUNICATION & VERIFICATION
# ============================================================
def is_response_ok(response: str, check_type: str, expected_value: str) -> bool:
    if not response.strip():
        return False
    if check_type == "contains":
        return expected_value in response
    if check_type == "ok_word":
        lines = [ln.strip() for ln in response.splitlines() if ln.strip()]
        if not lines:
            return False
        return bool(OK_WORD_RE.search(lines[-1]))
    if check_type == "regex":
        return bool(re.search(expected_value, response))
    return False


def send_command(
    ser: serial.Serial,
    command: str,
    line_ending: str,
    timeout: float,
    stop_check=None,
) -> str:
    """Send one AT command and collect response until expected match, ERROR, or timeout."""
    ser.reset_input_buffer()
    payload = (command + line_ending).encode("utf-8")
    ser.write(payload)
    ser.flush()

    raw = bytearray()
    deadline = time.monotonic() + timeout
    quiet_until = None

    while time.monotonic() < deadline:
        waiting = ser.in_waiting
        if waiting:
            raw.extend(ser.read(waiting))
            text = raw.decode("utf-8", errors="replace")

            if stop_check and stop_check(text):
                if quiet_until is None:
                    quiet_until = time.monotonic() + 0.12
            elif ERROR_RE.search(text):
                time.sleep(0.1)
                if ser.in_waiting:
                    raw.extend(ser.read(ser.in_waiting))
                break
            else:
                lines = text.splitlines()
                if lines and OK_WORD_RE.search(lines[-1]):
                    if quiet_until is None:
                        quiet_until = time.monotonic() + 0.12
        else:
            if quiet_until is not None and time.monotonic() >= quiet_until:
                break
            time.sleep(0.03)

    return raw.decode("utf-8", errors="replace").strip()


def send_and_verify(
    ser: serial.Serial,
    command: str,
    check_type: str,
    expected_value: str,
    line_ending: str,
    timeout: float,
) -> tuple[bool, str]:
    text = send_command(
        ser,
        command,
        line_ending=line_ending,
        timeout=timeout,
        stop_check=lambda t: is_response_ok(t, check_type, expected_value),
    )
    return is_response_ok(text, check_type, expected_value), text


def extract_imei_from_text(text: str) -> str:
    match = IMEI_RE.search(text)
    return match.group(1) if match else ""


def extract_sn_from_text(text: str) -> str:
    match = SN_LABEL_RE.search(text)
    return match.group(1) if match else ""


def detect_device_identity(
    ser: serial.Serial,
    usb_serial: str,
    line_ending: str,
    info_timeout: float,
    imei_commands: list[str],
    sn_commands: list[str],
    initial_response: str = "",
) -> tuple[str, str]:
    """Best-effort detection of IMEI and Serial Number without failing provisioning."""
    imei = extract_imei_from_text(initial_response)
    serial_num = extract_sn_from_text(initial_response)

    if not imei:
        for cmd in imei_commands:
            resp = send_command(ser, cmd, line_ending=line_ending, timeout=info_timeout)
            found = extract_imei_from_text(resp)
            if found:
                imei = found
                break

    if not serial_num:
        for cmd in sn_commands:
            resp = send_command(ser, cmd, line_ending=line_ending, timeout=info_timeout)
            if not resp or ERROR_RE.search(resp):
                continue
            lines = [
                ln.strip()
                for ln in resp.splitlines()
                if ln.strip()
                and cmd.lower() not in ln.lower()
                and not OK_WORD_RE.fullmatch(ln.strip())
            ]
            if lines:
                candidate = lines[0]
                if candidate != imei and len(candidate) >= 4:
                    serial_num = candidate
                    break

    if not serial_num and usb_serial:
        serial_num = usb_serial

    return (imei or "UNKNOWN"), (serial_num or "UNKNOWN")


# ============================================================
# EXCEL & CSV LOGGING
# ============================================================
def init_logs(excel_file: Path, csv_file: Path) -> set[str]:
    """Initialize log files and return previously passed IMEIs for duplicate warnings."""
    known_passed_imeis: set[str] = set()

    if not csv_file.exists():
        with csv_file.open("w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(LOG_HEADERS)
    else:
        try:
            with csv_file.open("r", newline="", encoding="utf-8") as f:
                for row in csv.DictReader(f):
                    imei = (row.get("IMEI") or "").strip()
                    status = (row.get("Status") or "").strip().upper()
                    if status == "PASS" and imei and imei != "UNKNOWN":
                        known_passed_imeis.add(imei)
        except OSError:
            pass

    if HAS_OPENPYXL and not excel_file.exists():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Provisioning Log"
        ws.append(LOG_HEADERS)
        header_fill = PatternFill(
            start_color="1F4E78", end_color="1F4E78", fill_type="solid"
        )
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(LOG_HEADERS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
        ws.freeze_panes = "A2"
        for idx, width in enumerate([20, 10, 20, 22, 10, 10, 28, 42], start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width
        wb.save(excel_file)
    elif HAS_OPENPYXL and excel_file.exists():
        try:
            wb = openpyxl.load_workbook(excel_file, read_only=True)
            ws = wb.active
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and len(row) >= 6:
                    imei = str(row[2] or "").strip()
                    status = str(row[5] or "").strip().upper()
                    if status == "PASS" and imei and imei != "UNKNOWN":
                        known_passed_imeis.add(imei)
            wb.close()
        except Exception:
            pass

    return known_passed_imeis


def append_log(
    excel_file: Path,
    csv_file: Path,
    device_num: int,
    imei: str,
    serial_num: str,
    port: str,
    status: str,
    failed_step: str,
    details: str,
) -> None:
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    clean_details = details.replace("\r", " ").replace("\n", " | ")
    row_values = [
        timestamp,
        device_num,
        imei,
        serial_num,
        port,
        status,
        failed_step,
        clean_details,
    ]

    try:
        with csv_file.open("a", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(row_values)
    except PermissionError:
        print(f"[WARNING] Could not write {csv_file.name} (file may be open).")

    if not HAS_OPENPYXL:
        return

    try:
        wb = openpyxl.load_workbook(excel_file)
        ws = wb.active
        next_row = ws.max_row + 1
        ws.append(row_values)

        # Store IMEI & Serial Number as text to prevent Excel scientific notation
        for col_idx in (3, 4):
            ws.cell(row=next_row, column=col_idx).number_format = "@"

        status_cell = ws.cell(row=next_row, column=6)
        if status == "PASS":
            status_cell.fill = PatternFill(
                start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
            )
            status_cell.font = Font(color="006100", bold=True)
        else:
            status_cell.fill = PatternFill(
                start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
            )
            status_cell.font = Font(color="9C0006", bold=True)

        wb.save(excel_file)
    except PermissionError:
        print(
            f"[WARNING] Close {excel_file.name} in Excel! "
            f"Record saved to {csv_file.name} backup instead."
        )
    except Exception as exc:
        print(f"[WARNING] Could not write Excel log: {exc}")


# ============================================================
# DEVICE PROVISIONING FLOW
# ============================================================
def process_device(
    cfg: dict[str, Any],
    port: str,
    desc: str,
    usb_serial: str,
    device_num: int,
    known_passed_imeis: set[str],
    excel_file: Path,
    csv_file: Path,
) -> bool:
    ser_cfg = cfg.get("serial", {})
    timing = cfg.get("timing", {})
    identity_cfg = cfg.get("identity", {})
    commands = cfg["commands"]
    audio_enabled = cfg.get("audio_feedback", True)

    baud_rate = int(ser_cfg.get("baud_rate", 115200))
    line_ending = ser_cfg.get("line_ending", "\r\n")
    dtr_on_open = bool(ser_cfg.get("dtr", True))
    rts_on_open = bool(ser_cfg.get("rts", True))
    rtscts = bool(ser_cfg.get("rtscts", False))
    dsrdtr = bool(ser_cfg.get("dsrdtr", False))

    command_timeout = float(timing.get("command_timeout", 5.0))
    info_timeout = float(timing.get("info_query_timeout", 2.0))
    post_connect_delay = float(timing.get("post_connect_delay", 1.0))
    inter_command_delay = float(timing.get("inter_command_delay", 0.25))

    imei_commands = identity_cfg.get("imei_commands", ["AT+GSN", "AT+CGSN"])
    sn_commands = identity_cfg.get("sn_commands", ["AT+CGSN=0"])

    print(f"\n{'=' * 64}")
    print(f"Device #{device_num} detected on {port} ({desc})")
    print(f"Waiting {post_connect_delay:.1f}s for port to settle...")
    time.sleep(post_connect_delay)

    try:
        ser = serial.Serial(
            port=port,
            baudrate=baud_rate,
            bytesize=serial.EIGHTBITS,
            parity=serial.PARITY_NONE,
            stopbits=serial.STOPBITS_ONE,
            timeout=0.1,
            rtscts=rtscts,
            dsrdtr=dsrdtr,
        )
        ser.dtr = dtr_on_open
        ser.rts = rts_on_open
    except serial.SerialException as exc:
        print(f"[ERROR] Could not open {port}: {exc}")
        print("Make sure any serial terminal (e.g., SSCOM, PuTTY) is closed.")
        append_log(
            excel_file,
            csv_file,
            device_num,
            "UNKNOWN",
            usb_serial or "UNKNOWN",
            port,
            "FAIL",
            "OPEN_PORT",
            str(exc),
        )
        beep_failure(audio_enabled)
        return False

    imei = "UNKNOWN"
    serial_num = usb_serial or "UNKNOWN"

    try:
        with ser:
            for idx, step in enumerate(commands, start=1):
                cmd = step["command"]
                check_type = step.get("check", "ok_word")
                expected = step.get("expected", "")

                # Mask sensitive values in console output if flagged
                display_cmd = step.get("display", cmd)
                print(f"[{idx}/{len(commands)}] Sending: {display_cmd}")

                ok, resp = send_and_verify(
                    ser, cmd, check_type, expected, line_ending, command_timeout
                )

                if idx == 1:
                    imei, serial_num = detect_device_identity(
                        ser,
                        usb_serial,
                        line_ending,
                        info_timeout,
                        imei_commands,
                        sn_commands,
                        initial_response=resp,
                    )
                    print(f"      Detected IMEI: {imei} | Serial: {serial_num}")
                    if imei != "UNKNOWN" and imei in known_passed_imeis:
                        print(
                            f"      [NOTE] IMEI {imei} was already marked PASS in a previous run."
                        )

                printable = resp if resp else "<NO RESPONSE>"
                print(f"      Response: {printable}")

                if ok:
                    print("      Status  : PASS")
                else:
                    reason = (
                        f"Expected '{expected}'"
                        if check_type in ("contains", "regex")
                        else "Expected response ending with OK/OKAY"
                    )
                    print(f"      Status  : FAIL ({reason})")
                    print(
                        f"\n>>> DEVICE #{device_num} (IMEI: {imei}): FAILED AT STEP {idx} <<<"
                    )
                    append_log(
                        excel_file,
                        csv_file,
                        device_num,
                        imei,
                        serial_num,
                        port,
                        "FAIL",
                        f"{idx}:{display_cmd}",
                        printable,
                    )
                    beep_failure(audio_enabled)
                    return False

                if idx < len(commands):
                    time.sleep(inter_command_delay)

        print(
            f"\n>>> DEVICE #{device_num} (IMEI: {imei}): ALL {len(commands)} COMMANDS PASSED! <<<"
        )
        append_log(
            excel_file,
            csv_file,
            device_num,
            imei,
            serial_num,
            port,
            "PASS",
            "",
            f"All {len(commands)} commands OK",
        )
        if imei != "UNKNOWN":
            known_passed_imeis.add(imei)
        beep_success(audio_enabled)
        return True

    except serial.SerialException as exc:
        print(f"\n[ERROR] Serial error during provisioning: {exc}")
        append_log(
            excel_file,
            csv_file,
            device_num,
            imei,
            serial_num,
            port,
            "FAIL",
            "SERIAL_ERROR",
            str(exc),
        )
        beep_failure(audio_enabled)
        return False


def wait_for_unplug(
    port: str,
    ignored_keywords: tuple[str, ...],
    description_filter: str,
    poll_interval: float,
) -> None:
    print(f"Unplug {port} and connect the next device... (Ctrl+C to stop)")
    while port in get_candidate_ports(ignored_keywords, description_filter):
        time.sleep(poll_interval)
    print(f"{port} disconnected.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Automated plug-and-play serial AT command batch provisioner."
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=DEFAULT_CONFIG_PATH,
        help="Path to JSON configuration file (default: config.json)",
    )
    args = parser.parse_args()

    cfg = load_config(args.config)
    ser_cfg = cfg.get("serial", {})
    timing = cfg.get("timing", {})
    port_cfg = cfg.get("port_filter", {})
    log_cfg = cfg.get("logging", {})

    ignored_keywords = tuple(port_cfg.get("ignore_keywords", ["bluetooth", "bthenum"]))
    description_filter = str(port_cfg.get("description_contains", ""))
    poll_interval = float(timing.get("poll_interval", 0.4))

    excel_file = BASE_DIR / log_cfg.get("excel_file", "provisioning_log.xlsx")
    csv_file = BASE_DIR / log_cfg.get("csv_file", "provisioning_log.csv")

    known_passed_imeis = init_logs(excel_file, csv_file)

    print("=" * 64)
    print("  Serial AT Batch Provisioner")
    print(
        f"  Baud : {ser_cfg.get('baud_rate', 115200)} | 8N1 | "
        f"DTR: {'ON' if ser_cfg.get('dtr', True) else 'OFF'} | "
        f"RTS: {'ON' if ser_cfg.get('rts', True) else 'OFF'}"
    )
    print(
        f"  Excel: {excel_file.name if HAS_OPENPYXL else 'openpyxl not installed (CSV only)'}"
    )
    print(f"  CSV  : {csv_file.name}")
    print("  Note : Close any open serial terminals before connecting a device.")
    print("=" * 64)
    if known_passed_imeis:
        print(f"Loaded {len(known_passed_imeis)} previously PASSED IMEI(s) from log.")

    baseline_ports = get_candidate_ports(ignored_keywords, description_filter)
    if baseline_ports:
        print("\nExisting COM ports detected before starting:")
        for p, (desc, _sn) in baseline_ports.items():
            print(f"  - {p}: {desc}")
        print("\nUnplug your device first if already connected, or plug in a new one.")
    else:
        print("\nNo COM ports currently connected.")

    device_num = 0
    passed_count = 0
    failed_count = 0

    try:
        while True:
            print("\nWaiting for USB serial device... (Ctrl+C to quit)")
            detected_port = None
            detected_desc = ""
            detected_usb_sn = ""

            while detected_port is None:
                current = get_candidate_ports(ignored_keywords, description_filter)
                for old_port in list(baseline_ports.keys()):
                    if old_port not in current:
                        del baseline_ports[old_port]

                new_ports = [p for p in current if p not in baseline_ports]
                if new_ports:
                    detected_port = new_ports[0]
                    detected_desc, detected_usb_sn = current[detected_port]
                    break

                time.sleep(poll_interval)

            device_num += 1
            if process_device(
                cfg,
                detected_port,
                detected_desc,
                detected_usb_sn,
                device_num,
                known_passed_imeis,
                excel_file,
                csv_file,
            ):
                passed_count += 1
            else:
                failed_count += 1

            print(
                f"Session totals -> Passed: {passed_count} | "
                f"Failed: {failed_count} | Total: {device_num}"
            )
            wait_for_unplug(
                detected_port, ignored_keywords, description_filter, poll_interval
            )

    except KeyboardInterrupt:
        print("\n\nStopped by user.")
        print(
            f"Final session totals -> Passed: {passed_count} | "
            f"Failed: {failed_count} | Total: {device_num}"
        )


if __name__ == "__main__":
    main()

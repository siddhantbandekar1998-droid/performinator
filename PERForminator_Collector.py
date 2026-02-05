#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PERForminator Collector
- ADB-based live collector for Android game performance
- Emits 1 line/second to CSV + writes an end-of-session JSON summary

CSV columns (order may vary; GUI is header-aware):
 timestamp, elapsed_sec, cpu_percent, mem_mb, fps, fps_backend, current_ma, power_mw,
 [optional] net_rx_kbps, net_tx_kbps,
 pkg, pid

Network columns appear only if UID + byte counters are readable at start; otherwise omitted.
"""
import argparse
import csv
import json
import os
import re
import subprocess
import sys
import time
from statistics import mean

# --------------------------- Shell Helpers ---------------------------
def sh(cmd: str) -> str:
    return subprocess.getoutput(cmd)

def adb_shell(cmd: str) -> str:
    return sh(f'adb shell "{cmd}"')

def ensure_device_connected() -> None:
    out = sh("adb devices")
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    if len(lines) <= 1:
        print("ERROR: No ADB devices found. Run: adb devices", flush=True)
        sys.exit(1)
    ok = any(l.endswith("\tdevice") for l in lines[1:])
    if not ok:
        print("ERROR: Device found but not ready (unauthorized/offline).", flush=True)
        print(out, flush=True)
        sys.exit(1)

# --------------------------- Safe Parsers ---------------------------
def safe_float(x):
    try:
        return float(x)
    except Exception:
        return None

def safe_int(x):
    try:
        return int(x)
    except Exception:
        return None

def now_ts() -> str:
    return time.strftime("%Y-%m-%d %H:%M:%S")

def fmt_clock(seconds: int) -> str:
    return f"{seconds//60:02}:{seconds%60:02}"

# --------------------------- Device/App Info ---------------------------
def get_device_info() -> dict:
    brand = adb_shell("getprop ro.product.brand").strip()
    model = adb_shell("getprop ro.product.model").strip()
    android = adb_shell("getprop ro.build.version.release").strip()
    build = adb_shell("getprop ro.build.display.id").strip()
    return {"brand": brand, "model": model, "android": android, "build": build}

def get_pid(pkg: str) -> str:
    pid = adb_shell(f"pidof {pkg}").strip()
    if pid:
        return pid.split()[0]
    out = adb_shell(f"ps -A \n grep {pkg}")
    for line in out.splitlines():
        parts = line.split()
        if parts and parts[-1] == pkg:
            return parts[1]
    return ""

def is_pkg_foreground(pkg: str) -> bool:
    out = adb_shell("dumpsys window \n grep -E 'mCurrentFocus\n mFocusedApp'")
    return pkg in out

# --------------------------- UID + Network (bytes) ---------------------------
def get_uid(pkg: str):
    out = adb_shell(f"dumpsys package {pkg} \n grep userId").strip()
    m = re.search(r"userId=(\d+)", out)
    if m:
        return int(m.group(1))
    out2 = adb_shell(f"dumpsys package {pkg} \n grep appId").strip()
    m2 = re.search(r"appId=(\d+)", out2)
    if m2:
        return int(m2.group(1))
    return None

def _read_uid_stat_bytes(uid: int):
    rx = adb_shell(f"cat /proc/uid_stat/{uid}/tcp_rcv 2>/dev/null").strip()
    tx = adb_shell(f"cat /proc/uid_stat/{uid}/tcp_snd 2>/dev/null").strip()
    if rx.isdigit() and tx.isdigit():
        return int(rx), int(tx)
    return None, None

def _read_uid_netstats_bytes(uid: int):
    out = adb_shell("dumpsys netstats")
    if not out:
        return None, None
    rx_total = 0
    tx_total = 0
    found = False
    lines = out.splitlines()
    i = 0
    uid_pat = f"uid={uid}"
    rb_tb_re = re.compile(r"rb=(\d+).*?tb=(\d+)")
    while i < len(lines):
        line = lines[i]
        if uid_pat in line and "ident=[" in line:
            found = True
            i += 1
            while i < len(lines):
                l2 = lines[i]
                if "ident=[" in l2:
                    break
                m = rb_tb_re.search(l2)
                if m:
                    rx_total += int(m.group(1))
                    tx_total += int(m.group(2))
                i += 1
            continue
        i += 1
    if not found:
        return None, None
    return rx_total, tx_total

def read_uid_network_bytes(uid: int):
    rx, tx = _read_uid_stat_bytes(uid)
    if rx is not None and tx is not None:
        return rx, tx
    return _read_uid_netstats_bytes(uid)

def bytes_to_mb(b):
    return round(b / (1024 * 1024), 3) if isinstance(b, int) else None

# --------------------------- Power/Thermals ---------------------------
def read_sysfs_int(path: str):
    out = adb_shell(f"cat {path} 2>/dev/null").strip()
    if out and out.lstrip("-").isdigit():
        return int(out)
    return None

def get_power_info():
    v = read_sysfs_int("/sys/class/power_supply/battery/voltage_now")
    c = read_sysfs_int("/sys/class/power_supply/battery/current_now")
    if v is None or c is None:
        return {"voltage_v": None, "current_a": None, "power_w": None}
    voltage_v = v / 1_000_000.0 if v > 10_000 else v / 1000.0
    current_a = c / 1_000_000.0 if abs(c) > 10_000 else c / 1000.0
    power_w = voltage_v * current_a
    return {
        "voltage_v": round(voltage_v, 3),
        "current_a": round(current_a, 3),
        "power_w": round(power_w, 3),
    }

def get_battery_temp_c():
    out = adb_shell("dumpsys battery")
    m = re.search(r"temperature:\s*(\d+)", out)
    if not m:
        return None
    return int(m.group(1)) / 10.0

# --------------------------- FPS (SurfaceFlinger + gfxinfo + refresh_rate) ---------------------------

def list_surfaces(filter_text: str = ""):
    out = adb_shell("dumpsys SurfaceFlinger --list")
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    if filter_text:
        ft = filter_text.lower()
        lines = [l for l in lines if ft in l.lower()]
    return lines

# Disallowed/bogus layers for latency
_BANNED_TOKENS = [
    'animation-leash',
    'Starting Window', 'StartingWindow', 'starting_window', 'SnapshotStartingWindow',
    'Window{', 'InputMethod', 'Ime', 'IME',
    'NavigationBar', 'StatusBar', 'ScreenDecor', 'ColorFade',
    'Magnifier', 'PointerCapture', 'screenshot',
    'com.android.systemui', 'RequestedLayerState'
]

def _is_banned_layer(name: str) -> bool:
    for tok in _BANNED_TOKENS:
        if tok in name:
            return True
    return False

def _surface_score(name: str, pkg: str) -> int:
    if _is_banned_layer(name):
        return -10_000
    score = 0
    nlow = name.lower()
    if 'surfaceview -' in nlow: score += 100
    if pkg.lower() in nlow: score += 60
    if 'splash' in nlow: score -= 20
    if 'starting' in nlow: score -= 40
    if '/' in name: score += 10
    return score

def get_surface_candidates(pkg: str):
    all_surfaces = list_surfaces()
    cand = [s for s in all_surfaces if pkg.lower() in s.lower()]
    if not cand:
        cand = [s for s in all_surfaces if 'SurfaceView -' in s]
    cand = [s for s in cand if not _is_banned_layer(s)]
    cand.sort(key=lambda s: _surface_score(s, pkg), reverse=True)
    return cand

def get_fps_from_surface(surface_name: str):
    if not surface_name:
        return None
    adb_shell(f"dumpsys SurfaceFlinger --latency-clear '{surface_name}'")
    time.sleep(0.15)
    out = adb_shell(f"dumpsys SurfaceFlinger --latency '{surface_name}'")
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    if len(lines) < 3:
        return None
    present = []
    for l in lines[1:]:
        parts = l.split()
        if len(parts) < 3:
            continue
        try:
            p = int(parts[2])
            if p > 0:
                present.append(p)
        except Exception:
            pass
    if len(present) < 2:
        return None
    dt_ns = present[-1] - present[0]
    if dt_ns <= 0:
        return None
    return round((len(present) - 1) / (dt_ns / 1_000_000_000.0), 2)

def get_fps_from_gfxinfo(pkg: str):
    adb_shell(f"dumpsys gfxinfo {pkg} reset")
    time.sleep(0.2)
    out = adb_shell(f"dumpsys gfxinfo {pkg} framestats")
    if "---PROFILEDATA---" not in out:
        return None
    lines = out.splitlines()
    try:
        start_idx = lines.index("---PROFILEDATA---") + 1
    except ValueError:
        return None
    while start_idx < len(lines) and "Flags" not in lines[start_idx]:
        start_idx += 1
    start_idx += 1
    completed = []
    for l in lines[start_idx:]:
        if l.startswith("---"):
            break
        parts = l.split(",")
        try:
            val = int(parts[-1])
            if val > 0:
                completed.append(val)
        except Exception:
            pass
    if len(completed) < 2:
        return None
    dt_ns = completed[-1] - completed[0]
    if dt_ns <= 0:
        return None
    return round((len(completed) - 1) / (dt_ns / 1_000_000_000.0), 2)

def get_display_refresh_rate():
    out = adb_shell("dumpsys display \n grep -i mRefreshRate")
    m = re.search(r"([0-9]+\.?[0-9]*)", out)
    return round(float(m.group(1)), 2) if m else None

# --------------------------- CPU & Memory ---------------------------

def get_cpu_from_pkg(pkg: str) -> str:
    out = adb_shell(f"dumpsys cpuinfo \n grep {pkg}").strip()
    total = 0.0
    for line in out.splitlines():
        m = re.match(r"\s*([\d\.]+)%", line)
        if m:
            total += float(m.group(1))
    if total > 0:
        return f"{total:.1f}"
    out2 = adb_shell(f"top -n 1 -b \n grep {pkg}")
    for line in out2.splitlines():
        for token in line.split():
            if token.endswith("%"):
                num = token[:-1]
                if num.replace(".", "", 1).isdigit():
                    return num
    return ""

def get_cpu_from_pid(pid: str) -> str:
    out = adb_shell(f"top -n 1 -b -p {pid}")
    for line in out.splitlines():
        s = line.strip()
        if s.startswith(pid + " "):
            for token in s.split():
                if token.endswith("%"):
                    num = token[:-1]
                    if num.replace(".", "", 1).isdigit():
                        return num
    return ""

def get_mem_total_mb(pkg: str) -> str:
    out = sh(f"adb shell dumpsys meminfo {pkg}")
    m = re.search(r"TOTAL\s+(\d+)", out)
    if m:
        total_kb = int(m.group(1))
        return f"{total_kb/1024:.1f}"
    return ""

# --------------------------- Main ---------------------------

def main():
    parser = argparse.ArgumentParser(description="PERForminator Collector — CPU/MEM/FPS/POWER/NET live logger")
    parser.add_argument("--pkg", required=True, help="Package name (e.g. com.game.app)")
    parser.add_argument("--interval", type=float, default=1.0, help="Polling interval in seconds")
    parser.add_argument("--surface", default="", help="Force SurfaceFlinger surface name for FPS")
    parser.add_argument("--fps", default="auto", choices=["auto", "surfaceflinger", "gfxinfo", "none"], help="FPS backend selection")
    parser.add_argument("--out", default="run", help="Output base name (without extension)")
    parser.add_argument("--no-pause", action="store_true", help="Do not pause when app is not in foreground")
    args = parser.parse_args()

    ensure_device_connected()
    pkg = args.pkg.strip()
    interval = float(args.interval)
    outbase = args.out.strip()

    device = get_device_info()
    print("\nPERForminator Collector - Live", flush=True)
    print(f"Device : {device['brand']} {device['model']}\n Android {device['android']}\n Build {device['build']}", flush=True)
    print(f"Package: {pkg}", flush=True)
    pid = get_pid(pkg)
    if not pid:
        print("ERROR: Could not find PID. Please launch the app first, then re-run.", flush=True)
        sys.exit(1)
    print(f"PID : {pid}\n", flush=True)

    uid = get_uid(pkg)
    print(f"UID : {uid}" if uid is not None else "UID : -- (not available)", flush=True)

    # FPS surface candidates (two-stage probe)
    surface_candidates = [] if args.surface else get_surface_candidates(pkg)
    surface_idx = 0
    allowed_gfxinfo = False if surface_candidates else True
    surface_name = args.surface.strip() if args.surface else (surface_candidates[0] if surface_candidates else '')
    if surface_name:
        print(f"Surface: {surface_name}", flush=True)
    else:
        print("Surface: -- (FPS may be unavailable). Tip: pass --surface '<name>'", flush=True)
    sf_fail_streak = 0  # consecutive failures on current surface

    # Session-level network totals
    net_start_rx = net_start_tx = net_end_rx = net_end_tx = None
    if uid is not None:
        net_start_rx, net_start_tx = read_uid_network_bytes(uid)

    # Decide if we can include per-second network columns
    net_prev_rx = net_prev_tx = None
    net_last_ts = None
    include_net_columns = False
    if uid is not None:
        _rx0, _tx0 = read_uid_network_bytes(uid)
        if _rx0 is not None and _tx0 is not None:
            include_net_columns = True
            net_prev_rx, net_prev_tx = _rx0, _tx0
            net_last_ts = time.time()

    # Outputs
    csv_path = f"{outbase}.csv"
    json_path = f"{outbase}_summary.json"
    print(f"\nLogging timeline to: {csv_path}", flush=True)
    print("Press CTRL+C to stop session.\n", flush=True)

    rows_count = 0
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        header = [
            "timestamp", "elapsed_sec",
            "cpu_percent", "mem_mb",
            "fps", "fps_backend",
            "current_ma", "power_mw",
        ]
        if include_net_columns:
            header += ["net_rx_kbps", "net_tx_kbps"]
        header += ["pkg", "pid"]
        writer.writerow(header)

        start_time = time.time()
        last_cpu = 0.0
        last_mem = 0.0
        last_fps = 0.0
        last_power_mw = 0.0
        try:
            next_tick = time.time()
            while True:
                try:
                    elapsed = int(time.time() - start_time)
                    # Optional pause if app not in foreground
                    if not args.no_pause:
                        if not is_pkg_foreground(pkg):
                            time.sleep(interval)
                            continue
                    ts = now_ts()

                    # CPU / MEM
                    cpu = get_cpu_from_pkg(pkg) or get_cpu_from_pid(pid)
                    mem = get_mem_total_mb(pkg)

                    # --- FPS ---
                    fps = None
                    fps_backend = ""

                    # Stage 1: SurfaceFlinger with two-stage probe across ranked candidates
                    if args.fps in ["auto", "surfaceflinger"]:
                        if surface_name:
                            fps = get_fps_from_surface(surface_name)
                            if fps is not None:
                                fps_backend = "surfaceflinger"
                                sf_fail_streak = 0
                            else:
                                sf_fail_streak += 1
                                if sf_fail_streak >= 2:
                                    # rotate to next candidate
                                    if not surface_candidates:
                                        surface_candidates = get_surface_candidates(pkg)
                                    if surface_candidates:
                                        surface_idx = (surface_idx + 1) % len(surface_candidates)
                                        new_surface = surface_candidates[surface_idx]
                                        if new_surface != surface_name:
                                            surface_name = new_surface
                                            print(f"[INFO] Switched Surface candidate -> {surface_name}", flush=True)
                                        else:
                                            # wrapped -> allow gfxinfo fallback afterwards
                                            allowed_gfxinfo = True
                                    sf_fail_streak = 0
                        else:
                            # discover candidates on the fly
                            surface_candidates = get_surface_candidates(pkg)
                            if surface_candidates:
                                surface_idx = 0
                                surface_name = surface_candidates[0]
                                print(f"[INFO] Picked Surface candidate -> {surface_name}", flush=True)

                    # Stage 2: gfxinfo fallback (only after surface probing had a fair chance)
                    if fps is None and args.fps in ["auto", "gfxinfo"] and allowed_gfxinfo:
                        fps = get_fps_from_gfxinfo(pkg)
                        if fps is not None:
                            fps_backend = "gfxinfo"

                    # Stage 3: refresh-rate fallback
                    if fps is None and args.fps == "auto":
                        rr = get_display_refresh_rate()
                        if rr is not None:
                            fps = rr
                            fps_backend = "refresh_rate"

                    # Power
                    pwr = get_power_info()
                    current_a = pwr.get("current_a")
                    power_w = pwr.get("power_w")
                    current_ma = round(abs(current_a) * 1000.0, 2) if isinstance(current_a, (int, float)) else None
                    power_mw = round(abs(power_w) * 1000.0, 2) if isinstance(power_w, (int, float)) else None

                    # Network (kbps)
                    rx_kbps = tx_kbps = None
                    if include_net_columns and net_prev_rx is not None and net_prev_tx is not None:
                        now_t = time.time()
                        rx1, tx1 = read_uid_network_bytes(uid)
                        if rx1 is not None and tx1 is not None and net_last_ts is not None:
                            dt = max(0.001, now_t - net_last_ts)
                            d_rx = rx1 - net_prev_rx
                            d_tx = tx1 - net_prev_tx
                            if d_rx >= 0 and d_tx >= 0:
                                rx_kbps = (d_rx * 8.0 / 1000.0) / dt
                                tx_kbps = (d_tx * 8.0 / 1000.0) / dt
                            net_prev_rx, net_prev_tx = rx1, tx1
                            net_last_ts = now_t

                    # Fill blanks with last-known (except network)
                    cpu = cpu if cpu else f"{last_cpu:.1f}"
                    mem = mem if mem else f"{last_mem:.1f}"
                    if fps is None:
                        fps = last_fps
                    if power_mw is None:
                        power_mw = last_power_mw

                    # Track last-known
                    last_cpu = float(cpu) if cpu and cpu.replace(".", "", 1).isdigit() else last_cpu
                    last_mem = float(mem) if mem and mem.replace(".", "", 1).isdigit() else last_mem
                    last_fps = float(fps) if isinstance(fps, (int, float)) else last_fps
                    last_power_mw = float(power_mw) if isinstance(power_mw, (int, float)) else last_power_mw

                    # CSV row
                    row = [
                        ts, elapsed,
                        cpu or "", mem or "",
                        f"{fps:.2f}" if isinstance(fps, (int, float)) else "",
                        fps_backend or "",
                        f"{current_ma:.1f}" if isinstance(current_ma, (int, float)) else "",
                        f"{power_mw:.1f}" if isinstance(power_mw, (int, float)) else "",
                    ]
                    if include_net_columns:
                        row += [
                            f"{rx_kbps:.1f}" if isinstance(rx_kbps, (int, float)) else "",
                            f"{tx_kbps:.1f}" if isinstance(tx_kbps, (int, float)) else "",
                        ]
                    row += [pkg, pid]
                    writer.writerow(row)
                    f.flush()
                    rows_count += 1

                    # Pace
                    next_tick += interval
                    time.sleep(max(0, next_tick - time.time()))
                except Exception as e:
                    print(f"[WARN] Sampling error: {e}", flush=True)
                    time.sleep(interval)
                    continue
        except KeyboardInterrupt:
            print("\nSession stopped by user (CTRL+C).", flush=True)

    # End-of-session summary
    if uid is not None:
        net_end_rx, net_end_tx = read_uid_network_bytes(uid)
    else:
        net_end_rx = net_end_tx = None

    # Read CSV to compute timeline stats
    cpu_vals, mem_vals, fps_vals, pwr_vals = [], [], [], []
    try:
        with open(csv_path, "r", encoding="utf-8") as rf:
            cr = csv.DictReader(rf)
            for row in cr:
                v = safe_float(row.get("cpu_percent")); cpu_vals.append(v) if v is not None else None
                v = safe_float(row.get("mem_mb")); mem_vals.append(v) if v is not None else None
                v = safe_float(row.get("fps")); fps_vals.append(v) if v is not None else None
                v = safe_float(row.get("power_mw")); pwr_vals.append(v) if v is not None else None
    except Exception:
        pass

    duration_sec_est = rows_count * interval
    summary = {
        "tool": "PERForminator Collector",
        "device": device,
        "pkg": pkg,
        "pid": pid,
        "interval_sec": interval,
        "rows": rows_count,
        "duration_sec_est": duration_sec_est,
        "network_usage": {
            "uid": uid,
            "rx_start_mb": bytes_to_mb(net_start_rx),
            "tx_start_mb": bytes_to_mb(net_start_tx),
            "rx_end_mb": bytes_to_mb(net_end_rx),
            "tx_end_mb": bytes_to_mb(net_end_tx),
            "rx_delta_mb": bytes_to_mb(net_end_rx - net_start_rx) if (net_start_rx is not None and net_end_rx is not None) else None,
            "tx_delta_mb": bytes_to_mb(net_end_tx - net_start_tx) if (net_start_tx is not None and net_end_tx is not None) else None,
        },
        "timeline_stats": {
            "cpu_avg": round(mean(cpu_vals), 2) if cpu_vals else None,
            "cpu_peak": round(max(cpu_vals), 2) if cpu_vals else None,
            "mem_avg_mb": round(mean(mem_vals), 2) if mem_vals else None,
            "mem_peak_mb": round(max(mem_vals), 2) if mem_vals else None,
            "fps_avg": round(mean(fps_vals), 2) if fps_vals else None,
            "fps_min": round(min(fps_vals), 2) if fps_vals else None,
            "fps_max": round(max(fps_vals), 2) if fps_vals else None,
            "power_avg_mw": round(mean(pwr_vals), 2) if pwr_vals else None,
            "power_peak_mw": round(max(pwr_vals), 2) if pwr_vals else None,
        },
        "battery_temp_c_end": get_battery_temp_c(),
        "csv_path": os.path.abspath(csv_path)
    }
    with open(json_path, "w", encoding="utf-8") as jf:
        json.dump(summary, jf, indent=2)

    # Human summary
    print("\n====== Session Summary ======", flush=True)
    print(f"Duration: {fmt_clock(int(duration_sec_est))} Samples: {rows_count}", flush=True)
    if cpu_vals:
        print(f"CPU Avg: {mean(cpu_vals):.1f}% Peak: {max(cpu_vals):.1f}%", flush=True)
    else:
        print("CPU Avg: -- Peak: --", flush=True)
    if mem_vals:
        print(f"MEM Avg: {mean(mem_vals):.1f} MB Peak: {max(mem_vals):.1f} MB", flush=True)
    else:
        print("MEM Avg: -- Peak: --", flush=True)
    if pwr_vals:
        print(f"Power Drain Avg: {mean(pwr_vals):.1f} mW Peak: {max(pwr_vals):.1f} mW", flush=True)
    else:
        print("Power Drain Avg: -- Peak: --", flush=True)
    if fps_vals:
        print(f"FPS Avg: {mean(fps_vals):.2f} Min: {min(fps_vals):.2f} Max: {max(fps_vals):.2f}", flush=True)
    else:
        print("FPS Avg: -- Min: -- Max: --", flush=True)
    print(f"\nSaved:\n- {csv_path}\n- {json_path}\n", flush=True)

if __name__ == "__main__":
    main()

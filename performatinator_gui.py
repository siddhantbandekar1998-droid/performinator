#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PERForminator GUI — focused build
- Session-relative time axis (00:00 → hh:mm:ss), axis label = "Time"
- Visual smoothing ALWAYS ON (small EMA); raw data unchanged
- Logs ☑ (single control) + optional package filter (default ON) — ADB logcat only
- Marker overlay ONLY on the FPS plot(s): live green region + start/end lines
- Distinct color palette: FPS#1A73E8, CPU#FB8C00, RAM#9C27B0, POWER#E53935
- One Excel at STOP: <out>.xlsx with Timeline, Markers, Segments, MasterRow, Summary
- Raw CSV/JSON/logcat kept (for now)
"""

import os
import sys
import time
import csv
import json
import subprocess
from datetime import datetime
from typing import Optional, List, Dict, Tuple

from PySide6.QtCore import QTimer, Qt, QProcess, QProcessEnvironment
from PySide6.QtGui import QFont, QTextCursor
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QPushButton, QComboBox, QLineEdit, QTextEdit, QMessageBox,
    QFrame, QCheckBox, QStackedWidget
)
import pyqtgraph as pg

# Excel writer (single file with multiple sheets)
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

APP_TITLE = "PERForminator GUI"
COLLECTOR_FILE = "PERForminator_Collector.py"

# Colors (standard palette)
COLOR_FPS   = "#1A73E8"  # blue
COLOR_CPU   = "#FB8C00"  # orange
COLOR_RAM   = "#9C27B0"  # purple
COLOR_POWER = "#E53935"  # red
ACCENT = COLOR_FPS


# ---------------- ADB helpers ----------------
def run_cmd(cmd: List[str]) -> str:
    try:
        out = subprocess.check_output(cmd, stderr=subprocess.STDOUT, text=True)
        return out.strip()
    except Exception:
        return ""


def adb_devices() -> List[str]:
    out = run_cmd(["adb", "devices"])
    if not out:
        return []
    serials = []
    for line in out.splitlines()[1:]:
        if "\tdevice" in line:
            serials.append(line.split("\t")[0].strip())
    return serials


def adb_getprop(serial: str, prop: str) -> str:
    return run_cmd(["adb", "-s", serial, "shell", "getprop", prop])


def adb_device_name(serial: str) -> str:
    brand = adb_getprop(serial, "ro.product.brand").strip().title()
    model = adb_getprop(serial, "ro.product.model").strip()
    android = adb_getprop(serial, "ro.build.version.release").strip()
    market = adb_getprop(serial, "ro.product.marketname").strip() or \
             adb_getprop(serial, "ro.product.odm.marketname").strip()
    nice = market or model
    if brand and nice and not nice.lower().startswith(brand.lower()):
        nice = f"{brand} {nice}"
    return f"{nice} • Android {android}"


def list_launcher_activities(serial: str) -> List[str]:
    out = run_cmd([
        "adb", "-s", serial, "shell", "cmd", "package", "query-activities",
        "--brief", "-a", "android.intent.action.MAIN", "-c", "android.intent.category.LAUNCHER"
    ])
    acts = []
    if out:
        for line in out.splitlines():
            s = line.strip()
            if ("/" in s) and not s.startswith("priority=") and not s.startswith("Activity #") and "activities found" not in s:
                acts.append(s)
    return sorted(set(acts))


def adb_launch_activity(serial: str, component: str) -> None:
    run_cmd(["adb", "-s", serial, "shell", "am", "start", "-n", component])


def adb_battery_temp_c(serial: str) -> Optional[float]:
    out = run_cmd(["adb", "-s", serial, "shell", "dumpsys", "battery"])
    if not out:
        return None
    for line in out.splitlines():
        if "temperature:" in line:
            try:
                return float(line.split(":")[1].strip()) / 10.0
            except Exception:
                return None
    return None


def adb_pidof(serial: str, pkg: str) -> Optional[str]:
    out = run_cmd(["adb", "-s", serial, "shell", "pidof", pkg])
    return out.split()[0] if out else None


# ---------------- Custom time axis ----------------
class TimeAxis(pg.AxisItem):
    """Bottom axis showing mm:ss (or hh:mm:ss after 59:59) for session-relative seconds."""
    def tickStrings(self, values, scale, spacing):
        def fmt(sec):
            try:
                sec = int(round(sec))
                h = sec // 3600
                m = (sec % 3600) // 60
                s = sec % 60
                if h > 0:
                    return f"{h:02d}:{m:02d}:{s:02d}"
                else:
                    return f"{m:02d}:{s:02d}"
            except Exception:
                return ""
        return [fmt(v) for v in values]


# ---------------- Small tile widget ----------------
class StatTile(QFrame):
    def __init__(self, title: str, unit: str = ""):
        super().__init__()
        self.setObjectName("StatTile")
        lay = QVBoxLayout(self); lay.setContentsMargins(12, 10, 12, 10); lay.setSpacing(4)
        self.title = QLabel(title); self.title.setObjectName("StatTileTitle")
        row = QHBoxLayout(); row.setContentsMargins(0, 0, 0, 0); row.setSpacing(6)
        self.value = QLabel("--"); self.value.setObjectName("StatTileValue")
        self.unit = QLabel(unit); self.unit.setObjectName("StatTileUnit")
        row.addWidget(self.value); row.addWidget(self.unit); row.addStretch(1)
        lay.addWidget(self.title); lay.addLayout(row)

    def set_value(self, v: str):
        self.value.setText(v)


# ---------------- Main Window ----------------
class MainWindow(QMainWindow):
    COLS = ["timestamp", "elapsed_sec", "cpu_percent", "mem_mb", "fps", "fps_backend",
            "current_ma", "power_mw", "pkg", "pid"]

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE); self.resize(1540, 900)

        # processes & timers
        self.proc: Optional[QProcess] = None
        self.logcat_proc: Optional[QProcess] = None
        self.ui_timer = QTimer(self); self.ui_timer.timeout.connect(self.update_clock); self.ui_timer.start(200)
        self.tail_timer = QTimer(self); self.tail_timer.timeout.connect(self.tail_csv)
        self.tail_interval_ms = 500

        # state
        self.serial: Optional[str] = None
        self.output_prefix: Optional[str] = None
        self.csv_path: Optional[str] = None
        self.json_summary_path: Optional[str] = None
        self.logcat_path: Optional[str] = None
        self.session_start_ts: Optional[float] = None
        self.session_running = False
        self.csv_ready = False
        self.file_pos = 0
        self.initial_batt_c: Optional[float] = None
        self.final_batt_c: Optional[float] = None

        # data arrays
        self.t: List[float] = []
        self.series: Dict[str, List[float]] = {"FPS": [], "CPU": [], "RAM": [], "POWER": []}
        self.smooth_on = True  # ALWAYS ON

        # markers (apply only on FPS plot(s))
        self.segment_active = {"MARKER_1": False, "MARKER_2": False, "MARKER_3": False}
        self.segment_bounds: Dict[str, List[Tuple[float, float]]] = {k: [] for k in self.segment_active}
        self.segment_open_t: Dict[str, Optional[float]] = {k: None for k in self.segment_active}
        self.segment_regions_live: Dict[str, List[pg.LinearRegionItem]] = {k: [] for k in self.segment_active}
        self.segment_lines: List[Tuple[pg.PlotWidget, pg.InfiniteLine]] = []
        self.marker_events: List[Tuple[str, float, str, str]] = []

        # UI
        self.build_ui()
        self.apply_theme()
        self.refresh_devices()

    # ---------- UI ----------
    def build_ui(self):
        root = QWidget(); self.setCentralWidget(root)
        outer = QVBoxLayout(root); outer.setContentsMargins(14,14,14,14); outer.setSpacing(10)

        # Top bar
        top = QFrame(); top.setObjectName("TopBar")
        tl = QHBoxLayout(top); tl.setContentsMargins(14,10,14,10); tl.setSpacing(10)
        self.cbo_device = QComboBox(); self.cbo_device.setMinimumWidth(260)
        self.btn_refresh = QPushButton("Refresh")
        self.lbl_device = QLabel("No device"); self.lbl_device.setObjectName("InfoLabel"); self.lbl_device.setMinimumWidth(420)
        self.cbo_app = QComboBox(); self.cbo_app.setMinimumWidth(380)
        self.lbl_timer = QLabel("00:00.0"); self.lbl_timer.setObjectName("TimerLabel")
        self.lbl_launch = QLabel("Launch: --"); self.lbl_launch.setObjectName("LaunchLabel")
        self.btn_run = QPushButton("START"); self.btn_run.setObjectName("RunBtn")
        self.btn_launch = QPushButton("Launch"); self.btn_launch.setEnabled(False)
        tl.addWidget(self.cbo_device); tl.addWidget(self.btn_refresh); tl.addWidget(self.lbl_device, 1)
        tl.addWidget(self.cbo_app, 1); tl.addStretch(1)
        tl.addWidget(self.lbl_timer); tl.addWidget(self.lbl_launch)
        tl.addWidget(self.btn_run); tl.addWidget(self.btn_launch)
        outer.addWidget(top)

        # Body
        body = QHBoxLayout(); body.setSpacing(10); outer.addLayout(body, 1)
        left = QVBoxLayout(); left.setSpacing(10); body.addLayout(left, 3)
        right = QVBoxLayout(); right.setSpacing(10); body.addLayout(right, 1)

        # Markers row
        seg = QFrame(); seg.setObjectName("Panel")
        sl = QHBoxLayout(seg); sl.setContentsMargins(14,10,14,10); sl.setSpacing(8)
        self.btn_m1 = QPushButton("Marker 1"); self.btn_m2 = QPushButton("Marker 2"); self.btn_m3 = QPushButton("Marker 3")
        for b in (self.btn_m1, self.btn_m2, self.btn_m3): b.setEnabled(False)
        sl.addWidget(self.btn_m1); sl.addWidget(self.btn_m2); sl.addWidget(self.btn_m3); sl.addStretch(1)
        left.addWidget(seg)

        # Metric chips
        chips = QFrame(); chips.setObjectName("Panel")
        cl = QHBoxLayout(chips); cl.setContentsMargins(14,10,14,10); cl.setSpacing(8)
        self.metric_btns: Dict[str, QPushButton] = {}
        for m in ["FPS","CPU","RAM","POWER"]:
            btn = QPushButton(m); btn.setCheckable(True); btn.setChecked(m=="FPS")
            btn.clicked.connect(lambda checked, mm=m: self.on_toggle_metric(mm))
            self.metric_btns[m] = btn; cl.addWidget(btn)
        cl.addStretch(1); left.addWidget(chips)

        # Graphs
        graphs = QFrame(); graphs.setObjectName("Panel")
        gl = QVBoxLayout(graphs); gl.setContentsMargins(14,14,14,14); gl.setSpacing(10)
        pg.setConfigOptions(antialias=True)

        self.graph_stack = QStackedWidget(); gl.addWidget(self.graph_stack)

        axis_single = TimeAxis(orientation='bottom')
        self.plot_single = pg.PlotWidget(axisItems={'bottom': axis_single})
        self.setup_plot(self.plot_single)
        self.curve_single = self.plot_single.plot([], [], pen=self.pen_for("FPS"))
        self.graph_stack.addWidget(self.plot_single)

        axis_top = TimeAxis(orientation='bottom'); axis_bot = TimeAxis(orientation='bottom')
        dual = QWidget(); dl = QVBoxLayout(dual); dl.setContentsMargins(0,0,0,0); dl.setSpacing(10)
        self.plot_top = pg.PlotWidget(axisItems={'bottom': axis_top})
        self.plot_bot = pg.PlotWidget(axisItems={'bottom': axis_bot})
        self.setup_plot(self.plot_top); self.setup_plot(self.plot_bot); self.fix_left_axes([self.plot_top, self.plot_bot])
        self.curve_top = self.plot_top.plot([], [], pen=self.pen_for("FPS"))
        self.curve_bot = self.plot_bot.plot([], [], pen=self.pen_for("CPU"))
        dl.addWidget(self.plot_top, 1); dl.addWidget(self.plot_bot, 1)
        self.graph_stack.addWidget(dual)

        # Multi
        self.multi_page = QWidget(); ml = QVBoxLayout(self.multi_page); ml.setContentsMargins(0,0,0,0); ml.setSpacing(10)
        self.multi_layout = ml; self.multi_plots: Dict[str, pg.PlotWidget] = {}; self.multi_curves: Dict[str, pg.PlotDataItem] = {}
        self.graph_stack.addWidget(self.multi_page)
        self.graph_stack.setCurrentIndex(0)
        left.addWidget(graphs, 6)

        # Logs header (single control) + visible package filter
        logs_header = QFrame(); logs_header.setObjectName("Panel")
        lh = QHBoxLayout(logs_header); lh.setContentsMargins(14,10,14,10); lh.setSpacing(8)
        self.chk_logs = QCheckBox("Logs"); self.chk_logs.setChecked(False)
        self.chk_logcat_filter_pkg = QCheckBox("Filter ADB logcat to selected package"); self.chk_logcat_filter_pkg.setChecked(True)
        lh.addWidget(self.chk_logs); lh.addStretch(1); lh.addWidget(self.chk_logcat_filter_pkg)
        left.addWidget(logs_header)

        # Logs panel
        self.logs_panel = QFrame(); self.logs_panel.setObjectName("Panel"); self.logs_panel.setVisible(False)
        lp = QVBoxLayout(self.logs_panel); lp.setContentsMargins(14,14,14,14); lp.setSpacing(10)
        self.console = QTextEdit(); self.console.setReadOnly(True); self.console.setObjectName("Console")
        lp.addWidget(self.console)
        left.addWidget(self.logs_panel, 3)

        # Tiles (right)
        tiles = QFrame(); tiles.setObjectName("Panel")
        tp = QGridLayout(tiles); tp.setContentsMargins(14,14,14,14); tp.setHorizontalSpacing(12); tp.setVerticalSpacing(12)
        self.t_fps_avg = StatTile("Avg FPS"); self.t_fps_med = StatTile("Median FPS")
        self.t_fps_min = StatTile("Min FPS"); self.t_fps_max = StatTile("Max FPS")
        self.t_cpu_avg = StatTile("Avg CPU", "%"); self.t_ram_avg = StatTile("Avg RAM", "MB")
        self.t_ram_peak = StatTile("Peak RAM", "MB"); self.t_pwr_avg = StatTile("Avg Power", "mW")
        self.t_pwr_peak = StatTile("Peak Power", "mW")
        tiles_list = [self.t_fps_avg, self.t_fps_med, self.t_fps_min, self.t_fps_max,
                      self.t_cpu_avg, self.t_ram_avg, self.t_ram_peak, self.t_pwr_avg, self.t_pwr_peak]
        r=c=0
        for t in tiles_list:
            tp.addWidget(t, r, c); c+=1
            if c==2: c=0; r+=1
        right.addWidget(tiles, 3)

        # Output panel — labels above inputs
        outp = QFrame(); outp.setObjectName("Panel")
        op = QVBoxLayout(outp); op.setContentsMargins(14,14,14,14); op.setSpacing(8)

        def add_labeled_input(title:str, widget:QLineEdit):
            lbl = QLabel(title); lbl.setObjectName("FormLabel")
            box = QVBoxLayout(); box.setContentsMargins(0,0,0,0); box.setSpacing(4)
            box.addWidget(lbl); box.addWidget(widget)
            op.addLayout(box)

        self.txt_outname = QLineEdit("run1")
        self.txt_outdir = QLineEdit(os.getcwd())
        self.txt_tester = QLineEdit("")
        self.txt_comments = QLineEdit("")
        add_labeled_input("Output Name", self.txt_outname)
        add_labeled_input("Output Folder", self.txt_outdir)
        add_labeled_input("Tester (optional)", self.txt_tester)
        add_labeled_input("Comments (optional)", self.txt_comments)
        right.addWidget(outp, 2)

        # connects
        self.btn_refresh.clicked.connect(self.refresh_devices)
        self.cbo_device.currentIndexChanged.connect(self.on_device_changed)
        self.btn_run.clicked.connect(self.toggle_session)
        self.btn_launch.clicked.connect(self.mark_launch)
        self.btn_m1.clicked.connect(lambda: self.toggle_segment("MARKER_1"))
        self.btn_m2.clicked.connect(lambda: self.toggle_segment("MARKER_2"))
        self.btn_m3.clicked.connect(lambda: self.toggle_segment("MARKER_3"))
        self.chk_logs.toggled.connect(self.on_logs_toggled)

    # ---------- Theme ----------
    def apply_theme(self):
        app = QApplication.instance()
        app.setFont(QFont("Segoe UI", 10))
        css = f"""
        QWidget {{ background:#111317; color:#E6E9EF; }}
        QFrame#TopBar, QFrame#Panel {{
            background:#1B1F24; border:1px solid #2B323B; border-radius:12px;
        }}
        QLabel#InfoLabel, QLabel#TimerLabel, QLabel#LaunchLabel {{
            background:#0F1216; border:1px solid #2B323B; border-radius:10px; padding:6px 12px; font-weight:800;
        }}
        QLabel#TimerLabel {{ font-size:18px; font-weight:900; }}
        QPushButton {{
            background:#232A32; border:1px solid #2E3742; padding:8px 12px; border-radius:10px; font-weight:700; color:#E6E9EF;
        }}
        QPushButton:hover {{ border:1px solid {ACCENT}; }}
        QPushButton#RunBtn {{ background:#19232B; border:1px solid {ACCENT}; }}
        QLineEdit {{
            background:#0F1216; border:1px solid #2B323B; border-radius:10px; padding:8px 12px; font-weight:650; color:#E6E9EF;
        }}
        QLabel#FormLabel {{ background:transparent; color:#C9D2DD; font-weight:750; }}
        QTextEdit#Console {{
            background:#0B0E12; border:1px solid #2B323B; border-radius:12px; font-family:Consolas; font-size:12px; padding:8px 12px;
        }}
        QFrame#StatTile {{ background:#171B20; border:1px solid #2B323B; border-radius:12px; }}
        QLabel#StatTileTitle {{ background:transparent; color:#D7DEE7; font-size:12px; font-weight:800; }}
        QLabel#StatTileValue {{ background:transparent; color:#FFFFFF; font-size:22px; font-weight:900; }}
        QLabel#StatTileUnit  {{ background:transparent; color:#C3CBD6; font-size:12px; font-weight:800; }}
        """
        app.setStyleSheet(css)

    # ---------- Plots ----------
    def setup_plot(self, p: pg.PlotWidget):
        p.setBackground(None)
        p.showGrid(x=True, y=True, alpha=0.20)
        p.setLabel("bottom", "Time")
        vb = p.getViewBox()
        vb.setMouseEnabled(x=False, y=False)
        vb.setMenuEnabled(False)
        vb.setLimits(minYRange=0.1)
        p.enableAutoRange(axis=pg.ViewBox.XAxis, enable=False)
        p.enableAutoRange(axis=pg.ViewBox.YAxis, enable=False)
        try:
            p.getPlotItem().getAxis('left').setWidth(60)
        except Exception:
            pass

    def fix_left_axes(self, plots: List[pg.PlotWidget], width: int = 60):
        for p in plots:
            try: p.getPlotItem().getAxis('left').setWidth(width)
            except Exception: pass

    def pen_for(self, metric: str):
        color = {
            "FPS": COLOR_FPS,
            "CPU": COLOR_CPU,
            "RAM": COLOR_RAM,
            "POWER": COLOR_POWER,
        }[metric]
        pen = pg.mkPen(color, width=2, cosmetic=True)
        # round caps/joins for smoother look
        try:
            from PySide6.QtCore import Qt as QT
            pen.setCapStyle(QT.RoundCap)
            pen.setJoinStyle(QT.RoundJoin)
        except Exception:
            pass
        return pen

    # ---------- Devices & apps ----------
    def refresh_devices(self):
        self.cbo_device.blockSignals(True); self.cbo_device.clear()
        serials = adb_devices()
        if not serials:
            self.cbo_device.addItem("No devices"); self.serial = None; self.lbl_device.setText("No device")
        else:
            for s in serials: self.cbo_device.addItem(s)
            self.serial = serials[0]; self.lbl_device.setText(adb_device_name(self.serial)); self.populate_apps()
        self.cbo_device.blockSignals(False)

    def on_device_changed(self):
        s = self.cbo_device.currentText().strip()
        if not s or s=="No devices": self.serial=None; self.lbl_device.setText("No device"); return
        self.serial=s; self.lbl_device.setText(adb_device_name(s)); self.populate_apps()

    def populate_apps(self):
        self.cbo_app.clear()
        if not self.serial:
            self.cbo_app.addItem("No device"); return
        acts = list_launcher_activities(self.serial)
        if not acts:
            self.cbo_app.addItem("No launcher apps"); return
        for a in acts: self.cbo_app.addItem(a, a)

    # ---------- Session ----------
    def toggle_session(self):
        if not self.session_running: self.start_session()
        else: self.stop_session()

    def start_session(self):
        if not self.serial:
            QMessageBox.critical(self,"Error","No device selected."); return
        comp = self.cbo_app.currentData()
        if not comp or "/" not in comp:
            QMessageBox.critical(self,"Error","Select a launchable app (package/activity)."); return

        out_name = (self.txt_outname.text().strip() or "run1")
        out_dir = (self.txt_outdir.text().strip() or os.getcwd())
        os.makedirs(out_dir, exist_ok=True)
        self.output_prefix = os.path.join(out_dir, out_name)
        self.csv_path = self.output_prefix + ".csv"
        self.json_summary_path = self.output_prefix + "_summary.json"

        # lock fields during run
        self.txt_outname.setEnabled(False)
        self.txt_outdir.setEnabled(False)
        self.cbo_app.setEnabled(False)
        self.cbo_device.setEnabled(False)

        # reset
        self.t.clear()
        for k in self.series: self.series[k].clear()
        self.file_pos = 0
        self.csv_ready = False
        self.segment_bounds = {k: [] for k in self.segment_bounds}
        self.segment_open_t = {k: None for k in self.segment_open_t}
        for k in self.segment_regions_live:
            for r in self.segment_regions_live[k]:
                # remove from all plots if existed
                for plot in [self.plot_single, self.plot_top, self.plot_bot] + list(self.multi_plots.values()):
                    try: plot.removeItem(r)
                    except Exception: pass
            self.segment_regions_live[k].clear()
        for plot, line in self.segment_lines:
            try: plot.removeItem(line)
            except Exception: pass
        self.segment_lines.clear()
        self.marker_events.clear()

        self.session_start_ts = time.time()
        self.session_running = True
        self.lbl_launch.setText("Launch: --")
        for b in (self.btn_m1, self.btn_m2, self.btn_m3): b.setEnabled(True)
        self.btn_launch.setEnabled(True)

        self.initial_batt_c = adb_battery_temp_c(self.serial)

        pkg = comp.split("/")[0]
        adb_launch_activity(self.serial, comp)

        collector = os.path.join(os.getcwd(), COLLECTOR_FILE)
        if not os.path.exists(collector):
            QMessageBox.critical(self,"Error", f"Missing collector: {collector}")
            self.session_running = False; return

        cmd = [sys.executable, "-u", collector, "--pkg", pkg, "--interval", "1",
               "--fps", "auto", "--out", self.output_prefix, "--no-pause"]
        self.proc = QProcess(self)
        env = QProcessEnvironment.systemEnvironment(); env.insert("ANDROID_SERIAL", self.serial)
        self.proc.setProcessEnvironment(env)
        self.proc.start(cmd[0], cmd[1:])
        if not self.proc.waitForStarted(2500):
            QMessageBox.critical(self,"Error","Collector failed to start.")
            self.session_running = False; return

        self.tail_timer.start(self.tail_interval_ms)

        # UI
        self.btn_run.setText("STOP")
        self.btn_run.setStyleSheet("QPushButton#RunBtn{background:#2D1F1F; border:1px solid #E53935;}")

        # If Logs are ON, start logcat
        if self.chk_logs.isChecked():
            self.start_logcat(pkg)

    def stop_session(self):
        if self.tail_timer.isActive(): self.tail_timer.stop()
        if self.proc and self.proc.state() != QProcess.NotRunning:
            try: self.proc.write(b"\x03")
            except Exception: pass
            self.proc.waitForFinished(6000)
        self.proc = None
        self.stop_logcat()
        self.on_session_finished()

    def on_session_finished(self):
        if not self.session_running: return
        self.session_running = False
        self.final_batt_c = adb_battery_temp_c(self.serial)

        # Close any open segments
        for seg, st in self.segment_open_t.items():
            if st is not None:
                en = self.elapsed()
                self.segment_bounds[seg].append((st, en))
                self.segment_open_t[seg] = None
                self.append_marker(seg, "END")
                self.add_segment_line(en, self.color_for_seg(seg), fps_only=True)

        # Excel output
        try:
            self.write_single_excel()
        except Exception:
            pass  # keep console ADB-only

        # UI reset
        for b in (self.btn_m1, self.btn_m2, self.btn_m3): b.setEnabled(False)
        self.btn_launch.setEnabled(False)
        self.btn_run.setText("START")
        self.btn_run.setStyleSheet(f"QPushButton#RunBtn{{background:#19232B; border:1px solid {ACCENT};}}")
        self.session_start_ts = None
        self.lbl_timer.setText("00:00.0")

        # unlock
        self.txt_outname.setEnabled(True)
        self.txt_outdir.setEnabled(True)
        self.cbo_app.setEnabled(True)
        self.cbo_device.setEnabled(True)

    # ---------- Logs (ADB only) ----------
    def on_logs_toggled(self, checked: bool):
        self.logs_panel.setVisible(checked)
        if checked:
            appdata = self.cbo_app.currentData()
            pkg = appdata.split("/")[0] if appdata and "/" in appdata else None
            self.start_logcat(pkg if self.chk_logcat_filter_pkg.isChecked() else None)
        else:
            self.stop_logcat()

    def start_logcat(self, pkg: Optional[str]):
        self.stop_logcat()
        if not self.serial: return
        pid = None
        if pkg and self.session_running:
            pid = adb_pidof(self.serial, pkg)

        self.logcat_proc = QProcess(self)
        env = QProcessEnvironment.systemEnvironment(); env.insert("ANDROID_SERIAL", self.serial)
        self.logcat_proc.setProcessEnvironment(env)

        if pid:
            args = ["-s", self.serial, "logcat", "-v", "time", f"--pid={pid}"]
        else:
            args = ["-s", self.serial, "logcat", "-v", "time"]

        self.logcat_proc.readyReadStandardOutput.connect(self.on_logcat_out)
        self.logcat_proc.readyReadStandardError.connect(self.on_logcat_err)
        self.logcat_proc.start("adb", args)
        self.logcat_path = self.output_prefix + "_logcat.txt" if self.output_prefix else "session_logcat.txt"

    def stop_logcat(self):
        if self.logcat_proc:
            try:
                self.logcat_proc.terminate()
                self.logcat_proc.waitForFinished(3000)
            except Exception:
                pass
        self.logcat_proc = None

    def on_logcat_out(self):
        data = self.logcat_proc.readAllStandardOutput().data().decode(errors="ignore")
        if not data: return
        appdata = self.cbo_app.currentData()
        pkg = appdata.split("/")[0] if appdata and "/" in appdata else None
        if self.chk_logcat_filter_pkg.isChecked() and pkg:
            lines = [ln for ln in data.splitlines() if pkg in ln]
        else:
            lines = data.splitlines()

        if self.logs_panel.isVisible():
            self.console.moveCursor(QTextCursor.End)
            self.console.insertPlainText("\n".join(lines) + "\n")
            self.console.moveCursor(QTextCursor.End)

        if self.logcat_path:
            try:
                with open(self.logcat_path, "a", encoding="utf-8") as lf:
                    lf.write("\n".join(lines) + "\n")
            except Exception:
                pass

    def on_logcat_err(self):
        data = self.logcat_proc.readAllStandardError().data().decode(errors="ignore")
        if data and self.logs_panel.isVisible():
            self.console.moveCursor(QTextCursor.End)
            self.console.insertPlainText(data + "\n")
            self.console.moveCursor(QTextCursor.End)

    # ---------- Markers (overlay only on FPS plots) ----------
    def append_marker(self, marker_name: str, state: str):
        if not self.session_running:
            return
        self.marker_events.append((datetime.now().isoformat(timespec='seconds'), self.elapsed(), marker_name, state))

    def mark_launch(self):
        if not self.session_running: return
        t = self.elapsed()
        self.lbl_launch.setText(f"Launch: {t:.2f}s")
        self.btn_launch.setEnabled(False)
        self.append_marker("Launch", "CLICK")

    def color_for_seg(self, key: str) -> str:
        return {"MARKER_1": "#1A73E8", "MARKER_2": "#F9AB00", "MARKER_3": "#EA4335"}[key]

    def get_fps_plots(self) -> List[pg.PlotWidget]:
        """Return all current plot widgets that display FPS."""
        fps_plots = []
        # single
        fps_plots.append(self.plot_single)
        # dual: whichever title is FPS
        try:
            if "Frames Per Second" in (self.plot_top.titleLabel.text or self.plot_top.titleLabel.labelText()):
                fps_plots.append(self.plot_top)
        except Exception:
            pass
        try:
            if "Frames Per Second" in (self.plot_bot.titleLabel.text or self.plot_bot.titleLabel.labelText()):
                fps_plots.append(self.plot_bot)
        except Exception:
            pass
        # multi
        w = self.multi_plots.get("FPS")
        if w is not None:
            fps_plots.append(w)
        # de-dup
        out = []
        for p in fps_plots:
            if p not in out:
                out.append(p)
        return out

    def add_segment_line(self, x: float, color: str, fps_only: bool = True):
        targets = self.get_fps_plots() if fps_only else [self.plot_single, self.plot_top, self.plot_bot] + list(self.multi_plots.values())
        for plot in targets:
            line = pg.InfiniteLine(pos=x, angle=90, movable=False)
            line.setPen(pg.mkPen(color=color, width=2))
            plot.addItem(line)
            self.segment_lines.append((plot, line))

    def toggle_segment(self, key: str):
        if not self.session_running: return
        if not self.segment_active[key]:
            # START
            self.segment_active[key] = True
            st = self.elapsed()
            self.segment_open_t[key] = st
            self.append_marker(key, "START")
            # live region only on FPS plots
            region = pg.LinearRegionItem([st, st], movable=False)
            region.setBrush(pg.mkBrush(0, 255, 0, 45))  # ~30%
            try:
                region.lines[0].setPen(pg.mkPen(None))
                region.lines[1].setPen(pg.mkPen(None))
            except Exception:
                pass
            region.setZValue(-10)
            for plot in self.get_fps_plots():
                plot.addItem(region)
            self.segment_regions_live[key].append(region)
            # start line on FPS plots
            self.add_segment_line(st, self.color_for_seg(key), fps_only=True)
            self.set_segment_btn_style(key, True)
        else:
            # END
            self.segment_active[key] = False
            st = self.segment_open_t[key]
            if st is not None:
                en = self.elapsed()
                self.segment_bounds[key].append((st, en))
                self.segment_open_t[key] = None
                self.append_marker(key, "END")
                self.add_segment_line(en, self.color_for_seg(key), fps_only=True)
            self.set_segment_btn_style(key, False)

    def set_segment_btn_style(self, key: str, active: bool):
        color = self.color_for_seg(key)
        btn = {"MARKER_1": self.btn_m1, "MARKER_2": self.btn_m2, "MARKER_3": self.btn_m3}[key]
        if active:
            btn.setStyleSheet(f"QPushButton{{border:1px solid {color}; background: rgba(0,255,0,0.25); font-weight:800;}}")
        else:
            btn.setStyleSheet(f"QPushButton{{border:1px solid {color};}}")

    # ---------- CSV tailing (robust) ----------
    def tail_csv(self):
        # Wait until the CSV exists and has header
        if not self.csv_path or not os.path.exists(self.csv_path):
            return
        if not self.csv_ready:
            try:
                with open(self.csv_path, "r", encoding="utf-8") as f:
                    header = f.readline()
                    if header.startswith("timestamp,"):
                        self.csv_ready = True
                        self.file_pos = f.tell()
                    else:
                        return
            except Exception:
                return

        # Read new chunk
        try:
            with open(self.csv_path, "r", encoding="utf-8") as f:
                f.seek(self.file_pos)
                new = f.read()
                if not new:
                    self.update_live_regions()
                    return
                self.file_pos = f.tell()
        except Exception:
            return

        lines = [ln.strip() for ln in new.splitlines() if ln.strip()]
        for ln in lines:
            cols = [x.strip() for x in ln.split(",")]
            if len(cols) < len(self.COLS):
                continue
            try:
                elapsed = float(cols[1])
                cpu = float(cols[2]) if cols[2] else None
                mem = float(cols[3]) if cols[3] else None
                fps = float(cols[4]) if cols[4] else None
                power = float(cols[7]) if cols[7] else None
            except Exception:
                continue

            self.t.append(elapsed)
            def last_or(arr, fb): return (arr[-1] if arr else fb)
            self.series["CPU"].append(cpu if cpu is not None else last_or(self.series["CPU"], 0))
            self.series["RAM"].append(mem if mem is not None else last_or(self.series["RAM"], 0))
            self.series["FPS"].append(fps if fps is not None else last_or(self.series["FPS"], 0))
            self.series["POWER"].append(power if power is not None else last_or(self.series["POWER"], 0))

        self.update_live_regions()
        self.refresh_graphs_and_tiles()

    def update_live_regions(self):
        if not self.t: return
        nowx = self.t[-1]
        for key, active in self.segment_active.items():
            if not active: continue
            st = self.segment_open_t.get(key)
            regions = self.segment_regions_live.get(key, [])
            if st is None or not regions: continue
            # only update last region — FPS plots only were given the item
            regions[-1].setRegion([st, nowx])

    # ---------- Smoothing (visual-only, always ON) ----------
    def smooth_series(self, arr: List[float], window:int=4) -> List[float]:
        if not arr or window < 2: return arr
        alpha = 2.0 / (window + 1.0)
        out = []
        for v in arr:
            if v is None:
                out.append(out[-1] if out else None)
            else:
                if not out or out[-1] is None:
                    out.append(v)
                else:
                    out.append(out[-1]*(1-alpha) + v*alpha)
        return out

    def ys(self, metric:str) -> List[float]:
        y = self.series[metric]
        return self.smooth_series(y)

    # ---------- Graphs & tiles ----------
    def on_toggle_metric(self, metric: str):
        checked = [m for m,b in self.metric_btns.items() if b.isChecked()]
        if not checked:
            self.metric_btns["FPS"].setChecked(True)
        self.refresh_graphs_and_tiles()

    def ensure_multi_plots(self, metrics: List[str]):
        # remove obsolete
        for k in list(self.multi_plots.keys()):
            if k not in metrics:
                w = self.multi_plots.pop(k); c = self.multi_curves.pop(k, None)
                try:
                    if c is not None: w.removeItem(c)
                except Exception: pass
                self.multi_layout.removeWidget(w); w.setParent(None); w.deleteLater()
        # create missing
        for m in metrics:
            if m not in self.multi_plots:
                w = pg.PlotWidget(axisItems={'bottom': TimeAxis(orientation='bottom')})
                self.setup_plot(w)
                curve = w.plot([], [], pen=self.pen_for(m))
                self.multi_plots[m] = w; self.multi_curves[m] = curve
                self.multi_layout.addWidget(w, 1)
                w.setTitle(self.title_for(m)); w.setLabel("left", self.ylabel_for(m))
        # link X
        first = None
        for i,m in enumerate(metrics):
            if i==0: first = self.multi_plots[m]
            else: self.multi_plots[m].setXLink(first)
        self.fix_left_axes([self.multi_plots[m] for m in metrics])

    def title_for(self, m: str) -> str:
        return {"FPS":"Frames Per Second (FPS)", "CPU":"CPU Usage", "RAM":"RAM Usage", "POWER":"Power Drain"}[m]

    def ylabel_for(self, m: str) -> str:
        return {"FPS":"FPS", "CPU":"%", "RAM":"MB", "POWER":"mW"}[m]

    def refresh_graphs_and_tiles(self):
        selected = [m for m,b in self.metric_btns.items() if b.isChecked()]
        if len(selected) == 1:
            self.graph_stack.setCurrentIndex(0)
            m = selected[0]
            self.plot_single.setTitle(self.title_for(m)); self.plot_single.setLabel("left", self.ylabel_for(m))
            self.curve_single.setPen(self.pen_for(m)); self.curve_single.setData(self.t, self.ys(m))
            self.apply_ranges(self.plot_single, m)
        elif len(selected) == 2:
            self.graph_stack.setCurrentIndex(1)
            m1, m2 = selected[:2]
            self.plot_top.setTitle(self.title_for(m1)); self.plot_top.setLabel("left", self.ylabel_for(m1))
            self.plot_bot.setTitle(self.title_for(m2)); self.plot_bot.setLabel("left", self.ylabel_for(m2))
            self.curve_top.setPen(self.pen_for(m1)); self.curve_top.setData(self.t, self.ys(m1))
            self.curve_bot.setPen(self.pen_for(m2)); self.curve_bot.setData(self.t, self.ys(m2))
            self.apply_ranges(self.plot_top, m1); self.apply_ranges(self.plot_bot, m2)
        else:
            self.graph_stack.setCurrentIndex(2)
            self.ensure_multi_plots(selected)
            for m in selected:
                self.multi_curves[m].setPen(self.pen_for(m))
                self.multi_curves[m].setData(self.t, self.ys(m))
                self.apply_ranges(self.multi_plots[m], m)

        # tiles
        def avg(v):
            v = [x for x in v if x is not None]
            return (sum(v)/len(v)) if v else None
        fps_vals = [x for x in self.series["FPS"] if x is not None]
        if fps_vals:
            self.t_fps_avg.set_value(f"{avg(fps_vals):.1f}")
            self.t_fps_min.set_value(f"{min(fps_vals):.1f}")
            self.t_fps_max.set_value(f"{max(fps_vals):.1f}")
            self.t_fps_med.set_value(f"{sorted(fps_vals)[len(fps_vals)//2]:.1f}")
        cpu_vals = [x for x in self.series["CPU"] if x is not None]
        if cpu_vals: self.t_cpu_avg.set_value(f"{avg(cpu_vals):.1f}")
        ram_vals = [x for x in self.series["RAM"] if x is not None]
        if ram_vals:
            self.t_ram_avg.set_value(f"{avg(ram_vals):.1f}")
            self.t_ram_peak.set_value(f"{max(ram_vals):.1f}")
        pwr_vals = [x for x in self.series["POWER"] if x is not None]
        if pwr_vals:
            self.t_pwr_avg.set_value(f"{avg(pwr_vals):.1f}")
            self.t_pwr_peak.set_value(f"{max(pwr_vals):.1f}")

    def apply_ranges(self, plot: pg.PlotWidget, metric: str):
        if not self.t: return
        xmax = max(self.t) + 1
        data = [x for x in self.series[metric] if x is not None]
        if not data:
            lo,hi = (0,1)
        else:
            if metric=="FPS": lo,hi = 0, max(65, max(data)*1.1)
            elif metric=="CPU": lo,hi = 0, 100
            elif metric=="RAM": lo,hi = 0, max(data)*1.15
            else: lo,hi = 0, max(data)*1.2
        vb = plot.getViewBox()
        vb.setLimits(xMin=0.0, xMax=max(10.0, xmax), yMin=lo, yMax=hi)
        plot.setXRange(0.0, xmax, padding=0)
        plot.setYRange(lo, hi, padding=0)

    # ---------- Excel writer (single workbook) ----------
    def write_single_excel(self):
        if not self.output_prefix:
            return
        xlsx_path = self.output_prefix + ".xlsx"
        wb = Workbook()
        # 1) Timeline (from collector CSV)
        ws_tl = wb.active
        ws_tl.title = "Timeline"
        if self.csv_path and os.path.exists(self.csv_path):
            with open(self.csv_path, "r", encoding="utf-8") as f:
                reader = csv.reader(f)
                for r in reader:
                    ws_tl.append(r)
        self._auto_width(ws_tl)

        # 2) Markers (from in-memory events)
        ws_mk = wb.create_sheet("Markers")
        ws_mk.append(["timestamp","elapsed_sec","marker","state"])
        for (iso_ts, elapsed, marker, state) in self.marker_events:
            ws_mk.append([iso_ts, round(elapsed,3), marker, state])
        self._auto_width(ws_mk)

        # 3) Segments (computed from arrays)
        ws_seg = wb.create_sheet("Segments")
        ws_seg.append(["segment","start_sec","end_sec","duration_sec","fps_min","fps_max","fps_avg",
                       "cpu_avg","cpu_peak","ram_avg_mb","ram_peak_mb","power_avg_mw","power_peak_mw"])
        def window_stats(t0: float, t1: float):
            if t1 <= t0: return None
            idx = [i for i, tt in enumerate(self.t) if t0 <= tt <= t1]
            if not idx: return None
            def pick(arr): return [arr[i] for i in idx if arr[i] is not None]
            fps = pick(self.series["FPS"]); cpu = pick(self.series["CPU"])
            ram = pick(self.series["RAM"]); pwr = pick(self.series["POWER"])
            def avg(v): return (sum(v)/len(v)) if v else None
            def peak(v): return max(v) if v else None
            return {
                "duration": self.t[idx[-1]] - self.t[idx[0]],
                "fps_min": min(fps) if fps else None,
                "fps_max": max(fps) if fps else None,
                "fps_avg": avg(fps),
                "cpu_avg": avg(cpu), "cpu_peak": peak(cpu),
                "ram_avg": avg(ram), "ram_peak": peak(ram),
                "pwr_avg": avg(pwr), "pwr_peak": peak(pwr),
            }
        for seg in ("MARKER_1","MARKER_2","MARKER_3"):
            for (s,e) in self.segment_bounds[seg]:
                st = window_stats(s,e) or {}
                ws_seg.append([
                    seg, round(s,2), round(e,2),
                    round(st.get("duration",0) or 0,2),
                    _fmt(st.get("fps_min")), _fmt(st.get("fps_max")), _fmt(st.get("fps_avg")),
                    _fmt(st.get("cpu_avg")), _fmt(st.get("cpu_peak")),
                    _fmt(st.get("ram_avg")), _fmt(st.get("ram_peak")),
                    _fmt(st.get("pwr_avg")), _fmt(st.get("pwr_peak")),
                ])
        self._auto_width(ws_seg)

        # 4) MasterRow
        ws_mr = wb.create_sheet("MasterRow")
        ws_mr.append([
            "brand","device_model","android","build","session_seconds","samples",
            "first_launch_time_sec",
            "fps_min","fps_max","fps_avg","fps_median",
            "cpu_avg_pct","cpu_peak_pct","ram_avg_mb","ram_peak_mb",
            "power_avg_mw","power_peak_mw",
            "battery_temp_c_start","battery_temp_c_end","battery_temp_c_delta",
            "net_rx_mb","net_tx_mb","tester","comments"
        ])
        device = {}
        if self.serial:
            device = {
                "brand": adb_getprop(self.serial,"ro.product.brand").strip(),
                "model": adb_getprop(self.serial,"ro.product.model").strip(),
                "android": adb_getprop(self.serial,"ro.build.version.release").strip(),
                "build": adb_getprop(self.serial,"ro.build.display.id").strip(),
            }
        # from summary json
        net_rx_mb = net_tx_mb = None
        if self.json_summary_path and os.path.exists(self.json_summary_path):
            try:
                with open(self.json_summary_path,"r",encoding="utf-8") as jf:
                    summary = json.load(jf)
                    nu = summary.get("network_usage") or {}
                    net_rx_mb = nu.get("rx_delta_mb"); net_tx_mb = nu.get("tx_delta_mb")
            except Exception:
                pass
        def avg(v):
            v = [x for x in v if x is not None]
            return (sum(v)/len(v)) if v else None
        fps_vals = [x for x in self.series["FPS"] if x is not None]
        cpu_vals = [x for x in self.series["CPU"] if x is not None]
        ram_vals = [x for x in self.series["RAM"] if x is not None]
        pwr_vals = [x for x in self.series["POWER"] if x is not None]
        launch_text = self.lbl_launch.text().strip()
        launch_sec = None
        if "Launch:" in launch_text:
            try: launch_sec = float(launch_text.split(":")[1].strip().replace("s",""))
            except Exception: pass
        tester = self.txt_tester.text().strip(); comments = self.txt_comments.text().strip()
        ws_mr.append([
            device.get("brand",""), device.get("model",""), device.get("android",""), device.get("build",""),
            (self.t[-1] if self.t else 0), len(self.t),
            launch_sec if launch_sec is not None else "",
            _fmt(min(fps_vals)), _fmt(max(fps_vals)), _fmt(avg(fps_vals)),
            _fmt(sorted(fps_vals)[len(fps_vals)//2] if fps_vals else None),
            _fmt(avg(cpu_vals)), _fmt(max(cpu_vals)), _fmt(avg(ram_vals)), _fmt(max(ram_vals)),
            _fmt(avg(pwr_vals)), _fmt(max(pwr_vals)),
            _fmt(self.initial_batt_c), _fmt(self.final_batt_c),
            _fmt((self.final_batt_c - self.initial_batt_c) if (self.initial_batt_c is not None and self.final_batt_c is not None) else None),
            _fmt(net_rx_mb), _fmt(net_tx_mb), tester, comments
        ])
        self._auto_width(ws_mr)

        # 5) Summary (key-value)
        ws_sum = wb.create_sheet("Summary")
        ws_sum.append(["key","value"])
        if self.json_summary_path and os.path.exists(self.json_summary_path):
            try:
                with open(self.json_summary_path,"r",encoding="utf-8") as jf:
                    summary = json.load(jf)
                def dump(prefix, obj):
                    if isinstance(obj, dict):
                        for k,v in obj.items():
                            dump(f"{prefix}.{k}" if prefix else k, v)
                    else:
                        ws_sum.append([prefix, obj])
                dump("", summary)
            except Exception:
                pass
        self._auto_width(ws_sum)

        wb.save(xlsx_path)

    def _auto_width(self, ws):
        for col in ws.columns:
            max_len = 0
            letter = get_column_letter(col[0].column)
            for cell in col:
                v = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, len(v))
            ws.column_dimensions[letter].width = min(max_len + 2, 60)

    # ---------- Utils ----------
    def elapsed(self) -> float:
        if not self.session_start_ts: return 0.0
        return time.time() - self.session_start_ts

    def update_clock(self):
        if not self.session_start_ts:
            self.lbl_timer.setText("00:00.0"); return
        t = self.elapsed(); mm = int(t//60); ss = t%60
        self.lbl_timer.setText(f"{mm:02d}:{ss:04.1f}")


def _fmt(v):
    if v is None: return ""
    try:
        return float(f"{float(v):.2f}")
    except Exception:
        return v


# ---------------- Main ----------------
if __name__ == "__main__":
    app = QApplication(sys.argv)
    win = MainWindow(); win.show()
    sys.exit(app.exec())
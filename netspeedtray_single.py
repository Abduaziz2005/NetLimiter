"""
NetSpeedTray — bitta fayl versiyasi
Barcha modullar shu yerga birlashtirilgan.
Ishga tushirish: python netspeedtray_single.py
"""

# ── Standard library imports ─────────────────────────────────────────────
from __future__ import annotations
import ast
import collections
import contextlib
import copy
import csv
import ctypes
import dataclasses
import enum
import functools
import gc
import glob
import hashlib
import io
import json
import logging
import logging.handlers
import math
import os
import os.path
import pathlib
import platform
import queue
import re
import shutil
import signal
import socket
import sqlite3
import struct
import subprocess
import sys
import tempfile
import textwrap
import threading
import time
import traceback
import typing
import uuid
import warnings
import weakref
import zipfile
from collections import deque
from datetime import datetime, timedelta
from functools import lru_cache
from pathlib import Path
from typing import (
    Any, Callable, ClassVar, Dict, Final, Generator, Iterator,
    List, NamedTuple, Optional, Set, Sequence, Tuple, Type, Union, TYPE_CHECKING
)

# ── Third-party imports ───────────────────────────────────────────────────
import psutil
try:
    import win32api
    import win32con
    import win32event
    import win32gui
    import win32pdh
    import winerror
    import win32com.client
    import pythoncom
    import pywintypes
except ImportError as _e:
    pass
try:
    import wmi
except ImportError:
    wmi = None
from PyQt6.QtCore import (
    QCoreApplication, QEvent, QObject, QPoint, QRect, QSize,
    QThread, QTimer, Qt, pyqtSignal, QRunnable, QThreadPool,
    QModelIndex, QAbstractTableModel, QSortFilterProxyModel,
    QAbstractItemModel
)
from PyQt6.QtGui import (
    QAction, QCloseEvent, QColor, QContextMenuEvent, QFont,
    QFontMetrics, QHideEvent, QIcon, QMouseEvent, QPaintEvent,
    QPainter, QShowEvent, QPixmap, QBrush, QPen, QGradient,
    QLinearGradient, QPainterPath, QPolygonF
)
from PyQt6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QDialogButtonBox,
    QDoubleSpinBox, QFormLayout, QFrame, QGridLayout, QGroupBox,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMenu, QMessageBox, QPushButton, QScrollArea,
    QSizePolicy, QSlider, QSpinBox, QStackedWidget, QStyle,
    QStyledItemDelegate, QTabWidget, QTableView, QToolButton,
    QVBoxLayout, QWidget, QTreeWidget, QTreeWidgetItem, QAbstractItemView
)
try:
    import matplotlib
    matplotlib.use("QtAgg")
    import matplotlib.pyplot as plt
    import matplotlib.dates as mdates
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
    import numpy as np
except ImportError:
    matplotlib = None
    plt = None
    np = None

warnings.filterwarnings("ignore", "Tight layout not applied")
warnings.filterwarnings("ignore", "constrained_layout not applied")


# ═══════════════════════════════════════════════════════════════════════════
# MERGED MODULES
# ═══════════════════════════════════════════════════════════════════════════


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/__init__.py
# ═════════════════════════════════════════════════════════════════════════

"""
NetSpeedTray package initialization.

A system tray application for monitoring network speed on Windows.
"""

__version__ = "1.3.2"


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/logs.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to logging configuration and file management.
"""
import logging
from typing import Final

class LogConstants:
    """Defines constants for logging configuration."""
    LOG_FILENAME: Final[str] = "NetSpeedTray_Log.log"
    LOG_FORMAT: Final[str] = "%(asctime)s - %(name)s - %(levelname)s - %(module)s.%(funcName)s:%(lineno)d - %(message)s"
    LOG_DATE_FORMAT: Final[str] = "%Y-%m-%d %H:%M:%S"
    FILE_LOG_LEVEL: Final[int] = logging.INFO
    CONSOLE_LOG_LEVEL: Final[int] = logging.INFO
    PRODUCTION_LOG_LEVEL: Final[int] = logging.WARNING
    
    # ADDED/RENAMED constants
    MAX_LOG_SIZE: Final[int] = 10 * 1024 * 1024
    BYTES_TO_MEGABYTES: Final[int] = 1024 * 1024
    LOG_BACKUP_COUNT: Final[int] = 3

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if not self.LOG_FILENAME:
            raise ValueError("LOG_FILENAME must not be empty")
        if self.MAX_LOG_SIZE <= 0:
            raise ValueError("MAX_LOG_SIZE must be positive")
        valid_levels = [logging.DEBUG, logging.INFO, logging.WARNING, logging.ERROR, logging.CRITICAL]
        if self.FILE_LOG_LEVEL not in valid_levels:
            raise ValueError(f"Invalid FILE_LOG_LEVEL: {self.FILE_LOG_LEVEL}")

# Singleton instance for easy access
logs = LogConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/app.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants for application metadata and lifecycle management.
"""

from typing import Final
# [merged] import netspeedtray

class AppConstants:
    """Defines application metadata and the single-instance mutex name."""
    APP_NAME: Final[str] = "NetSpeedTray"
    VERSION: Final[str] = netspeedtray.__version__
    MUTEX_NAME: Final[str] = "Global\\NetSpeedTray_SingleInstanceMutex"
    ICON_FILENAME: Final[str] = "NetSpeedTray.ico"
    GITHUB_OWNER: Final[str] = "erez-c137"
    GITHUB_REPO: Final[str] = "NetSpeedTray"

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        """Validate the constants to ensure they meet constraints."""
        if not self.APP_NAME:
            raise ValueError("APP_NAME must not be empty")
        if not self.VERSION:
            raise ValueError("VERSION must not be empty")
        if not self.MUTEX_NAME:
            raise ValueError("MUTEX_NAME must not be empty")
        if not self.ICON_FILENAME:
            raise ValueError("ICON_FILENAME must not be empty")

# Singleton instance for easy access
app = AppConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/color.py
# ═════════════════════════════════════════════════════════════════════════

"""
Defines a common named color palette used throughout the application.
"""
from typing import Final

class ColorConstants:
    """Defines a static palette of named colors."""
    WHITE: Final[str] = "#FFFFFF"
    BLACK: Final[str] = "#000000"
    GREEN: Final[str] = "#00FF00"
    ORANGE: Final[str] = "#FFA500"
    BLUE: Final[str] = "#0000FF"
    RED: Final[str] = "#FF0000"
    
    # Graph Line Colors
    UPLOAD_LINE_COLOR: Final[str] = "#4287F5"   # Replaces SOFT_BLUE
    DOWNLOAD_LINE_COLOR: Final[str] = "#42B883" # Replaces SOFT_GREEN

    # App Usage / Progress Bar Colors
    APP_USAGE_PROGRESS_CHUNK: Final[str] = DOWNLOAD_LINE_COLOR
    APP_USAGE_PROGRESS_BG_DARK: Final[str] = "#333333"
    APP_USAGE_PROGRESS_BG_LIGHT: Final[str] = "#E0E0E0"
    
    # UI Text Colors
    SUBTLE_TEXT_COLOR_LIGHT: Final[str] = "#595959"
    SUBTLE_TEXT_COLOR_DARK: Final[str] = "#808080"

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        for attr_name in dir(self):
            if not attr_name.startswith('_') and attr_name.isupper():
                value = getattr(self, attr_name)
                if not (isinstance(value, str) and value.startswith("#") and len(value) == 7):
                    raise ValueError(f"Color '{attr_name}' must be a 7-character hex string.")

# Singleton instance for easy access
color = ColorConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/fonts.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to font selection, size, and weight used in the application.
"""
from typing import Final, Dict, List

class FontConstants:
    """Defines font weights, sizes, and fallback options."""
    FONT_SIZE_MIN: Final[int] = 7
    FONT_SIZE_MAX: Final[int] = 11
    
    WEIGHT_THIN: Final[int] = 100
    WEIGHT_EXTRALIGHT: Final[int] = 200
    WEIGHT_LIGHT: Final[int] = 300
    WEIGHT_NORMAL: Final[int] = 400
    WEIGHT_MEDIUM: Final[int] = 500
    WEIGHT_DEMIBOLD: Final[int] = 600
    WEIGHT_BOLD: Final[int] = 700
    WEIGHT_EXTRABOLD: Final[int] = 800
    WEIGHT_BLACK: Final[int] = 900
    
    FALLBACK_WEIGHTS: Final[List[int]] = [
        WEIGHT_LIGHT, WEIGHT_NORMAL, WEIGHT_DEMIBOLD, WEIGHT_BOLD
    ]

    DEFAULT_FONT: Final[str] = 'Segoe UI'
    NOTE_FONT_SIZE: Final[int] = 8

    # This map points numeric font weights to their corresponding i18n translation keys.
    WEIGHT_MAP: Final[Dict[int, str]] = {
        WEIGHT_THIN: "FONT_WEIGHT_THIN", WEIGHT_EXTRALIGHT: "FONT_WEIGHT_EXTRALIGHT",
        WEIGHT_LIGHT: "FONT_WEIGHT_LIGHT", WEIGHT_NORMAL: "FONT_WEIGHT_NORMAL",
        WEIGHT_MEDIUM: "FONT_WEIGHT_MEDIUM", WEIGHT_DEMIBOLD: "FONT_WEIGHT_DEMIBOLD",
        WEIGHT_BOLD: "FONT_WEIGHT_BOLD", WEIGHT_EXTRABOLD: "FONT_WEIGHT_EXTRABOLD",
        WEIGHT_BLACK: "FONT_WEIGHT_BLACK"
    }
    
    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.FONT_SIZE_MAX < self.FONT_SIZE_MIN:
            raise ValueError("FONT_SIZE_MAX must be >= FONT_SIZE_MIN")

# Singleton instance for easy access
fonts = FontConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/data.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to historical data management and representation.
"""

from datetime import datetime, timedelta
from typing import Final, Dict, List, Optional

class LegendPositionConstants:
    """Constants defining available positions for the graph legend."""
    # Use i18n keys, not display strings
    OFF: Final[str] = "LEGEND_POSITION_OFF"
    LEFT: Final[str] = "LEGEND_POSITION_LEFT"
    CENTER: Final[str] = "LEGEND_POSITION_CENTER"
    RIGHT: Final[str] = "LEGEND_POSITION_RIGHT"

    LEGEND_LOC_MAP: Final[Dict[str, Optional[str]]] = {
        OFF: None,
        LEFT: "upper left",
        CENTER: "upper center",
        RIGHT: "upper right",
    }
    # This list now contains the keys for your UI code to use
    UI_OPTIONS: Final[List[str]] = [OFF, LEFT, CENTER, RIGHT]
    DEFAULT_LEGEND_POSITION: Final[str] = OFF

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if not self.LEGEND_LOC_MAP:
            raise ValueError("LEGEND_LOC_MAP must not be empty")
        if set(self.UI_OPTIONS) != set(self.LEGEND_LOC_MAP.keys()):
            raise ValueError("UI_OPTIONS must exactly match LEGEND_LOC_MAP keys")
        if self.DEFAULT_LEGEND_POSITION not in self.UI_OPTIONS:
            raise ValueError(f"DEFAULT_LEGEND_POSITION '{self.DEFAULT_LEGEND_POSITION}' must be one of {self.UI_OPTIONS}")

class DataRetentionConstants:
    """Constants for managing the retention period of stored historical data."""
    MAX_RETENTION_DAYS: Final[int] = 365  # 1 year
    DAYS_MAP: Final[Dict[int, int]] = {
        0: 1, 1: 7, 2: 14, 3: 30, 4: 90, 5: 180, 6: 365,
    }

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if not isinstance(self.DAYS_MAP, dict) or not self.DAYS_MAP:
            raise ValueError("DAYS_MAP must be a non-empty dictionary")
        if sorted(self.DAYS_MAP.keys()) != list(range(len(self.DAYS_MAP))):
            raise ValueError("DAYS_MAP keys must be sequential integers starting from 0")
        for days_value in self.DAYS_MAP.values():
            if not isinstance(days_value, int) or days_value <= 0 or days_value > self.MAX_RETENTION_DAYS:
                raise ValueError(f"Invalid DAYS_MAP value: {days_value}")

class HistoryPeriodConstants:
    """Constants for history periods in graphs."""
    # Use i18n keys, not display strings
    # Optimized 6-pill design: SESS, BOOT, 24H, WEEK, MONTH, ALL
    PERIOD_MAP: Final[Dict[int, str]] = {
        0: "TIMELINE_SESSION", 
        1: "TIMELINE_SYSTEM_UPTIME", 
        2: "TIMELINE_24_HOURS",
        3: "TIMELINE_WEEK", 
        4: "TIMELINE_MONTH", 
        5: "TIMELINE_ALL",
    }
    DEFAULT_PERIOD: Final[str] = PERIOD_MAP[2]  # "TIMELINE_24_HOURS" - most universally useful

    # Aggregation thresholds (seconds) for choosing DB source and plotting resolution
    # OPTIMIZED for Performance:
    # 24H view (86400s) -> Must use Minute (1440 pts), NOT Raw (86400 pts).
    # Week view (604800s) -> Must use Hour (168 pts), NOT Minute (10080 pts).
    
    RES_RAW_THRESHOLD: Final[int] = 6 * 3600       # Use Raw for < 6 hours (~21k pts max)
    RES_MINUTE_THRESHOLD: Final[int] = 3 * 86400   # Use Minute for < 3 days (~4.3k pts max)
    RES_HOUR_THRESHOLD: Final[int] = 90 * 86400    # Use Hour for < 90 days (Month=720 pts, Week=168 pts)
    
    # Plotting resolution thresholds (seconds) - unused by current logic but kept for reference
    PLOT_MINUTE_THRESHOLD: Final[int] = 30 * 86400 # Use minute bins for < 30 days
    PLOT_HOURLY_THRESHOLD: Final[int] = 90 * 86400 # Use hourly bins for < 90 days
    
    # Mapping of period keys to their duration in days for standard ranges
    CUTOFF_DAYS: Final[Dict[str, float]] = {
        "TIMELINE_24_HOURS": 1, 
        "TIMELINE_WEEK": 7, 
        "TIMELINE_MONTH": 30, 
        "TIMELINE_ALL": 365 * 10,
    }

    @staticmethod
    def get_start_time(period_key: str, now: datetime, session_start: Optional[datetime] = None, 
                       boot_time: Optional[datetime] = None, earliest_db: Optional[datetime] = None) -> Optional[datetime]:
        """Centralized calculation of start_time for any given period."""
        if period_key == "TIMELINE_SESSION":
            return session_start
        elif period_key == "TIMELINE_SYSTEM_UPTIME":
            if earliest_db and boot_time:
                return max(boot_time, earliest_db)
            return boot_time
        elif period_key in HistoryPeriodConstants.CUTOFF_DAYS:
            if period_key == "TIMELINE_ALL":
                # Ensure we have a start time for 'ALL' to calculate duration correctly
                if earliest_db:
                     return earliest_db
                return now - timedelta(days=365*10) 
            return now - timedelta(days=HistoryPeriodConstants.CUTOFF_DAYS[period_key])
        return None

    @staticmethod
    def get_target_resolution(start_time: Optional[datetime], end_time: datetime) -> str:
        """Determines the data resolution (raw, minute, hour, day) for a given time range."""
        if not start_time or not end_time:
            # If no start time, assume infinite duration -> cheapest resolution
            return 'day' 
        
        duration = (end_time - start_time).total_seconds()
        
        # Guard: If duration is huge (e.g. ALL view with 1 year data), use appropriate
        if duration <= HistoryPeriodConstants.RES_RAW_THRESHOLD:
            return 'raw'
        elif duration <= HistoryPeriodConstants.RES_MINUTE_THRESHOLD:
            return 'minute'
        elif duration <= HistoryPeriodConstants.RES_HOUR_THRESHOLD:
            return 'hour'
        else:
            return 'day'

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if not self.PERIOD_MAP:
            raise ValueError("PERIOD_MAP must not be empty")
        if self.DEFAULT_PERIOD not in self.PERIOD_MAP.values():
            raise ValueError("DEFAULT_PERIOD must be a value in PERIOD_MAP")
        expected_cutoff_keys = set(self.PERIOD_MAP.values()) - {"TIMELINE_SYSTEM_UPTIME", "TIMELINE_SESSION"}
        if set(self.CUTOFF_DAYS.keys()) != expected_cutoff_keys:
            raise ValueError("CUTOFF_DAYS keys do not match filterable periods in PERIOD_MAP")

class DataConstants:
    """Container for data-related constant groups."""
    # The filename for the SQLite database that stores speed history.
    DB_FILENAME: Final[str] = "speed_history.db"
    
    # Modern Schema (v2+)
    SPEED_TABLE_RAW: Final[str] = "speed_history_raw"
    SPEED_TABLE_MINUTE: Final[str] = "speed_history_minute"
    SPEED_TABLE_HOUR: Final[str] = "speed_history_hour"
    
    # Hardware Stats Schema (v5+)
    HARDWARE_STATS_TABLE_RAW: Final[str] = "hardware_stats_raw"
    HARDWARE_STATS_TABLE_MINUTE: Final[str] = "hardware_stats_minute"
    HARDWARE_STATS_TABLE_HOUR: Final[str] = "hardware_stats_hour"
    
    # Legacy Schema (v1) - To be removed after full transition
    SPEED_TABLE: Final[str] = "speed_history"
    AGGREGATED_TABLE: Final[str] = "speed_history_aggregated"
    
    BANDWIDTH_TABLE: Final[str] = "bandwidth_history"
    APP_BANDWIDTH_TABLE: Final[str] = "app_bandwidth"
    
    AGGREGATION_CUTOFF_DAYS: Final[int] = 2  # Days before data is aggregated
    
    def __init__(self) -> None:
        self.legend_position = LegendPositionConstants()
        self.retention = DataRetentionConstants()
        self.history_period = HistoryPeriodConstants()
        self.validate()

    def validate(self) -> None:
        if not self.DB_FILENAME or not self.DB_FILENAME.endswith(".db"):
            raise ValueError("DB_FILENAME must be a valid .db filename")

# Singleton instance for easy access
data = DataConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/update_mode.py
# ═════════════════════════════════════════════════════════════════════════

"""
Update mode presets for update interval selection.

Provided as discrete, human-friendly choices used by the settings UI.
"""
from typing import Final


class UpdateMode:
    # ❌ DON'T OFFER 100ms - too jarring for human perception
    # Human perception: 200-300ms is threshold for noticeable flicker
    AGGRESSIVE: Final[float] = 1.0   # 1 sec (current default, smooth & responsive)
    BALANCED: Final[float] = 2.0     # 2 sec
    EFFICIENT: Final[float] = 5.0    # 5 sec
    POWER_SAVER: Final[float] = 10.0 # 10 sec (still feels responsive, saves resources)
    SMART: Final[float] = -1.0       # Signal for adaptive mode


update_mode = UpdateMode()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/network.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to network speeds, units, and interfaces.
"""
from typing import Final, Set, List

class UnitConstants:
    """Constants for unit conversions and i18n keys for labels."""
    BITS_PER_BYTE: Final[int] = 8
    
    # Decimal (SI) divisors - powers of 1000
    KILO_DIVISOR: Final[int] = 1_000
    MEGA_DIVISOR: Final[int] = 1_000_000
    GIGA_DIVISOR: Final[int] = 1_000_000_000
    
    # Binary (IEC) divisors - powers of 1024
    KIBI_DIVISOR: Final[int] = 1_024
    MEBI_DIVISOR: Final[int] = 1_048_576
    GIBI_DIVISOR: Final[int] = 1_073_741_824
    
    KILO_THRESHOLD: Final[int] = KILO_DIVISOR
    MEGA_THRESHOLD: Final[int] = MEGA_DIVISOR
    GIGA_THRESHOLD: Final[int] = GIGA_DIVISOR
    MINIMUM_DISPLAY_SPEED: Final[float] = 0.0
    
    # Decimal (SI) unit labels - i18n keys
    BPS_LABEL: Final[str] = "BPS_LABEL"
    KBPS_LABEL: Final[str] = "KBPS_LABEL"
    MBPS_LABEL: Final[str] = "MBPS_LABEL"
    GBPS_LABEL: Final[str] = "GBPS_LABEL"
    BITS_LABEL: Final[str] = "BITS_LABEL"
    KBITS_LABEL: Final[str] = "KBITS_LABEL"
    MBITS_LABEL: Final[str] = "MBITS_LABEL"
    GBITS_LABEL: Final[str] = "GBITS_LABEL"
    
    # Binary (IEC) unit labels - i18n keys
    BIBPS_LABEL: Final[str] = "BIBPS_LABEL"      # B/s (same as BPS)
    KIBPS_LABEL: Final[str] = "KIBPS_LABEL"      # KiB/s
    MIBPS_LABEL: Final[str] = "MIBPS_LABEL"      # MiB/s
    GIBPS_LABEL: Final[str] = "GIBPS_LABEL"      # GiB/s
    KIBITS_LABEL: Final[str] = "KIBITS_LABEL"    # Kibps
    MIBITS_LABEL: Final[str] = "MIBITS_LABEL"    # Mibps
    GIBITS_LABEL: Final[str] = "GIBITS_LABEL"    # Gibps

    # Short unit labels (e.g. "Mb" instead of "Mbps")
    BPS_SHORT_LABEL: Final[str] = "BPS_SHORT_LABEL"
    KBPS_SHORT_LABEL: Final[str] = "KBPS_SHORT_LABEL"
    MBPS_SHORT_LABEL: Final[str] = "MBPS_SHORT_LABEL"
    GBPS_SHORT_LABEL: Final[str] = "GBPS_SHORT_LABEL"
    BITS_SHORT_LABEL: Final[str] = "BITS_SHORT_LABEL"
    KBITS_SHORT_LABEL: Final[str] = "KBITS_SHORT_LABEL"
    MBITS_SHORT_LABEL: Final[str] = "MBITS_SHORT_LABEL"
    GBITS_SHORT_LABEL: Final[str] = "GBITS_SHORT_LABEL"
    
    # Binary Short
    BIBPS_SHORT_LABEL: Final[str] = "BIBPS_SHORT_LABEL"
    KIBPS_SHORT_LABEL: Final[str] = "KIBPS_SHORT_LABEL"
    MIBPS_SHORT_LABEL: Final[str] = "MIBPS_SHORT_LABEL"
    GIBPS_SHORT_LABEL: Final[str] = "GIBPS_SHORT_LABEL"
    KIBITS_SHORT_LABEL: Final[str] = "KIBITS_SHORT_LABEL"
    MIBITS_SHORT_LABEL: Final[str] = "MIBITS_SHORT_LABEL"
    GIBITS_SHORT_LABEL: Final[str] = "GIBITS_SHORT_LABEL"

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.BITS_PER_BYTE != 8:
            raise ValueError("BITS_PER_BYTE must be 8")
        if not (self.KILO_THRESHOLD < self.MEGA_THRESHOLD < self.GIGA_THRESHOLD):
            raise ValueError("Thresholds must be in increasing order")

class NetworkSpeedConstants:
    """Constants for network speed calculations."""
    DEFAULT_SPEED: Final[float] = 0.0
    # Clamp time deltas to prevent scheduling jitter from producing phantom spikes.
    # 10ms (0.01s) is conservative but significantly reduces false positives from OS scheduling artifacts.
    MIN_TIME_DIFF: Final[float] = 0.01
    MIN_RECORDABLE_SPEED_BPS: Final[float] = 1.0
    
    # These are now i18n keys
    DEFAULT_UNIT_BITS: Final[str] = "BITS_LABEL"
    DEFAULT_UNIT_BYTES: Final[str] = "BPS_LABEL"

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.DEFAULT_SPEED < 0:
            raise ValueError("DEFAULT_SPEED must be non-negative")
        if self.MIN_TIME_DIFF <= 0:
            raise ValueError("MIN_TIME_DIFF must be positive")

class InterfaceConstants:
    """Constants related to network interface management."""
    DEFAULT_MODE: Final[str] = "auto"
    VALID_INTERFACE_MODES: Final[Set[str]] = {"auto", "all_physical", "all_virtual", "selected"}
    
    # The default config must be JSON serializable, so this must be a list.
    DEFAULT_EXCLUSIONS: Final[List[str]] = [
        "loopback", "teredo", "isatap", "bluetooth", "vpn", "virtual", "vmware", "vbox"
    ]
    
    # Absolute fallback ceiling (100 Gbps) for when physical link speeds cannot be determined (e.g. virtual adapters) 
    MAX_REASONABLE_SPEED_BPS: Final[int] = 12_500_000_000

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.DEFAULT_MODE not in self.VALID_INTERFACE_MODES:
            raise ValueError(f"DEFAULT_MODE '{self.DEFAULT_MODE}' must be in VALID_INTERFACE_MODES")

class NetworkConstants:
    """Container for network-related constant groups."""
    def __init__(self) -> None:
        self.units = UnitConstants()
        self.speed = NetworkSpeedConstants()
        self.interface = InterfaceConstants()

# Singleton instance for easy access
network = NetworkConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/ui.py
# ═════════════════════════════════════════════════════════════════════════

"""
General and component-specific UI constants.
"""
from typing import Final, Tuple

class UIConstants:
    """General UI constants for elements like menus."""
    MENU_PADDING_ABOVE: Final[int] = 5
    MENU_PADDING_BELOW: Final[int] = 5
    ESTIMATED_MENU_WIDTH: Final[int] = 150

class ComponentVisualConstants:
    """Constants defining visual dimensions for custom UI components."""
    TOGGLE_TRACK_WIDTH: Final[int] = 40
    TOGGLE_TRACK_HEIGHT: Final[int] = 20
    TOGGLE_THUMB_DIAMETER: Final[int] = 14

class DialogConstants:
    """Constants for dialog sizing and behavior."""
    THROTTLE_INTERVAL_MS: Final[int] = 250
    COLOR_BUTTON_WIDTH: Final[int] = 40
    COLOR_BUTTON_HEIGHT: Final[int] = 18
    GRAPH_COMBO_MIN_WIDTH: Final[int] = 90 # ADDED for graph settings panel

class SliderConstants:
    """Constants for configuring QSlider widgets."""
    # Values are multiplied by 10 for finer control (e.g., 5.0 -> 50)
    SPEED_THRESHOLD_MIN_HIGH: Final[int] = 1 * 10
    SPEED_THRESHOLD_MAX_HIGH: Final[int] = 10000 * 10
    SPEED_THRESHOLD_MIN_LOW: Final[int] = 0 * 10
    SPEED_THRESHOLD_MAX_LOW: Final[int] = 9999 * 10
    OPACITY_MIN: Final[int] = 10
    OPACITY_MAX: Final[int] = 100

class HistoryConstants:
    """Constants for managing historical data ranges."""
    HISTORY_MINUTES_RANGE: Final[Tuple[int, int]] = (1, 120)

class InterfaceGroupConstants:
    """Constants for the Network Interfaces group in settings."""
    # MAX_VISIBLE_INTERFACES is now correctly in constants/layout.py
    SCROLL_MIN_HEIGHT: Final[int] = 80
    SCROLL_MAX_HEIGHT_EMPTY: Final[int] = 60

class UIGroup:
    """Container for various UI-related constant groups."""
    def __init__(self) -> None:
        self.general = UIConstants()
        self.visuals = ComponentVisualConstants()
        self.dialogs = DialogConstants()
        self.sliders = SliderConstants()
        self.history = HistoryConstants()
        self.interfaces = InterfaceGroupConstants()
        # Widget sizing & layout constraints
        class WidgetConstraints:
            """Constraints for widget sizing to ensure visibility and usability."""
            # Absolute maximum widget size (prevents off-screen positioning bugs)
            MAX_WIDGET_WIDTH_PX: int = 500
            MAX_WIDGET_HEIGHT_PX: int = 100

            # Minimum widget size (ensures readability)
            MIN_WIDGET_WIDTH_PX: int = 40
            MIN_WIDGET_HEIGHT_PX: int = 16

            # Safety margins for positioning
            SCREEN_EDGE_MARGIN_PX: int = 10

        self.widget = WidgetConstraints()

# Singleton instance for easy access
ui = UIGroup()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/timers.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants for timer intervals used within the application.
"""

from typing import Final

class TimerConstants:
    """Defines all timer intervals used for updates and checks."""
    SMART_MODE_INTERVAL_MS: Final[int] = 2000
    MINIMUM_INTERVAL_MS: Final[int] = 100
    CSV_FLUSH_INTERVAL_MS: Final[int] = 5000
    POSITION_CHECK_INTERVAL_MS: Final[int] = 500
    VISIBILITY_CHECK_INTERVAL_MS: Final[int] = 500
    MAXIMUM_UPDATE_RATE_SECONDS: Final[float] = 10.0

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        """Validate the timer constants to ensure they are positive."""
        for attr_name in dir(self):
            if attr_name.endswith("_MS") or attr_name.endswith("_SECONDS"):
                value = getattr(self, attr_name)
                if not isinstance(value, (int, float)) or value <= 0:
                    raise ValueError(f"{attr_name} must be a positive number.")
        if self.MAXIMUM_UPDATE_RATE_SECONDS * 1000 < self.MINIMUM_INTERVAL_MS:
            raise ValueError("MAXIMUM_UPDATE_RATE_SECONDS must allow intervals >= MINIMUM_INTERVAL_MS")

# Singleton instance for easy access
timers = TimerConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/timeouts.py
# ═════════════════════════════════════════════════════════════════════════

"""
Timeouts and Intervals Constants Module.

This module defines constant values for various timeouts, intervals, and sleep durations
used throughout the application to avoid magic numbers.
"""

from typing import Final


class TimeoutConstants:
    """Defines all timeout values used across the application."""
    # Database related timeouts (seconds)
    DB_FLUSH_BATCH_SYNC_SLEEP: Final[float] = 0.1
    DB_BUSY_TIMEOUT_MS: Final[int] = 250

    # System Event related intervals (milliseconds)
    TASKBAR_VALIDITY_CHECK_INTERVAL_MS: Final[int] = 3000
    STATE_WATCHER_INTERVAL_MS: Final[int] = 1000
    TASKBAR_RESTART_RECOVERY_DELAY_MS: Final[int] = 1000
    TASKBAR_RESTART_RETRIES: Final[int] = 5

    # Widget / UI Delays (milliseconds)
    WIDGET_INIT_DELAY_MS: Final[int] = 500
    GRAPH_CLOSE_REFRESH_DELAY_MS: Final[int] = 300
    
    # Thread / App Lifecycle (milliseconds/seconds)
    APP_CLOSE_WAIT_MS: Final[int] = 2000
    MONITOR_THREAD_STOP_WAIT_MS: Final[int] = 1000
    DB_INITIALIZATION_RETRY_DELAY_SEC: Final[float] = 2.0

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        """Validate that all timeouts are positive."""
        for attr_name in dir(self):
            if attr_name.endswith("_MS") or attr_name.endswith("_SLEEP"):
                value = getattr(self, attr_name)
                if not isinstance(value, (int, float)) or value < 0:
                    raise ValueError(f"{attr_name} must be a non-negative number.")


# Singleton instance for easy access
timeouts = TimeoutConstants()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/taskbar.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants for taskbar interaction and widget positioning.
"""
from enum import Enum
from typing import Final

class TaskbarEdge(Enum):
    """Enum for taskbar edge positions relative to the screen."""
    TOP = "top"
    BOTTOM = "bottom"
    LEFT = "left"
    RIGHT = "right"
    UNKNOWN = "unknown"

class TaskbarConstants:
    """Constants for taskbar-related calculations."""
    DEFAULT_HEIGHT: Final[int] = 40
    MIN_VISIBLE_SIZE: Final[int] = 10
    AUTOHIDE_TOLERANCE: Final[int] = 5  # Pixels to consider an auto-hidden taskbar as "hidden"
    PADDING: Final[int] = 4
    DPI_DEFAULT: Final[float] = 1.0
    VISIBILITY_SAFETY_TIMER_MS: Final[int] = 1500

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.DEFAULT_HEIGHT <= 0: raise ValueError("DEFAULT_HEIGHT must be positive")
        if self.MIN_VISIBLE_SIZE <= 0: raise ValueError("MIN_VISIBLE_SIZE must be positive")
        if self.PADDING < 0: raise ValueError("PADDING must be non-negative")
        if self.DPI_DEFAULT <= 0: raise ValueError("DPI_DEFAULT must be positive")
        if self.VISIBILITY_SAFETY_TIMER_MS <= 0: raise ValueError("VISIBILITY_SAFETY_TIMER_MS must be positive")

class PositionConstants:
    """Constants for widget positioning calculations."""
    FALLBACK_PADDING: Final[int] = 32
    # Reference the taskbar constant to avoid duplication.
    FALLBACK_TASKBAR_HEIGHT: Final[int] = TaskbarConstants.DEFAULT_HEIGHT
    SCREEN_EDGE_MARGIN: Final[int] = 5
    # How often to log the widget's position while it's being dragged.
    DRAG_LOG_INTERVAL_SECONDS: Final[float] = 1.0

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.FALLBACK_PADDING < 0: raise ValueError("FALLBACK_PADDING must be non-negative")
        if self.FALLBACK_TASKBAR_HEIGHT <= 0: raise ValueError("FALLBACK_TASKBAR_HEIGHT must be positive")
        if self.SCREEN_EDGE_MARGIN < 0: raise ValueError("SCREEN_EDGE_MARGIN must be non-negative")
        if self.DRAG_LOG_INTERVAL_SECONDS <= 0: raise ValueError("DRAG_LOG_INTERVAL_SECONDS must be positive")

class TaskbarAndPositionConstants:
    """Container for taskbar and positioning constant groups."""
    def __init__(self) -> None:
        self.taskbar = TaskbarConstants()
        self.position = PositionConstants()
        self.edge = TaskbarEdge

# Singleton instance for easy access
taskbar = TaskbarAndPositionConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/state.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to application state, controller logic, and data storage.
"""
from typing import Final

class WidgetStateConstants:
    """Constants related to the internal state of the main widget."""
    # Tolerance in pixels for considering the widget position unchanged.
    POSITION_TOLERANCE: Final[int] = 5
    
    # How often to commit collected speed data to the database, in seconds.
    DB_COMMIT_INTERVAL: Final[int] = 60

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.POSITION_TOLERANCE < 0:
            raise ValueError("POSITION_TOLERANCE must be non-negative")
        if self.DB_COMMIT_INTERVAL <= 0:
            raise ValueError("DB_COMMIT_INTERVAL must be positive")

class ControllerConstants:
    """Constants specific to the application's main controller."""
    # Log the current speed every N updates for debugging purposes.
    SPEED_LOGGING_FREQUENCY: Final[int] = 60

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.SPEED_LOGGING_FREQUENCY <= 0:
            raise ValueError("SPEED_LOGGING_FREQUENCY must be positive")

class StateAndLogicConstants:
    """Container for state and controller logic constants."""
    def __init__(self) -> None:
        self.widget = WidgetStateConstants()
        self.controller = ControllerConstants()

# Singleton instance for easy access
state = StateAndLogicConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/renderer.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants influencing the rendering of the network speed widget.
"""
from typing import Final
# [merged] from netspeedtray.constants.color import color # Import the master color palette

class RendererConstants:
    """Defines constants for rendering the widget display."""
    MIN_GRAPH_POINTS: Final[int] = 2
    MIN_SPEED_FOR_COLOR: Final[float] = 0.01
    LINE_WIDTH: Final[int] = 1
    
    # --- Padding and Margins ---
    TEXT_MARGIN: Final[int] = 2
    GRAPH_MARGIN: Final[int] = 3
    GRAPH_LEFT_PADDING: Final[int] = 2
    GRAPH_RIGHT_PADDING: Final[int] = 2
    GRAPH_BOTTOM_PADDING: Final[int] = 1
    VALUE_UNIT_GAP: Final[int] = 5
    ARROW_NUMBER_GAP: Final[int] = 5
    
    # --- Sizing and Scaling ---
    GRAPH_HEIGHT_PERCENTAGE: Final[float] = 0.8
    DEFAULT_ARROW_WIDTH: Final[int] = 5
    # Min speed for y-axis scale, in bytes/sec (100 Kbps)
    MIN_Y_SCALE: Final[int] = 12500
    GRAPH_Y_AXIS_PADDING_FACTOR: Final[float] = 1.15 # Add 15% headroom
    
    # --- Display Cycling ---
    CYCLE_INTERVAL_MS: Final[int] = 5000 # 5 seconds per metric
    
    # --- Theming ---
    GRAPH_LINE_COLOR: Final[str] = color.WHITE # Reference master palette
    CPU_LINE_COLOR: Final[str] = "#3498db" # Blue
    GPU_LINE_COLOR: Final[str] = "#e74c3c" # Red

    # ========== MATPLOTLIB GRAPH WINDOW CONSTANTS ==========
    
    # Gap Detection & Interpolation
    GAP_DETECTION_MULTIPLIER: Final[float] = 2.5  # median_interval * multiplier = gap threshold
    MIN_GAP_THRESHOLD_SEC: Final[float] = 10.0    # Minimum gap size (prevents noise)
    SPLINE_INTERPOLATION_POINT_THRESHOLD: Final[int] = 600  # Skip interpolation if > this many points
    SPLINE_INTERPOLATION_DENSITY: Final[int] = 4  # Interpolate 3 new points between each pair
    
    # Axis & Display
    Y_AXIS_PADDING_FACTOR: Final[float] = 1.05   # Extra space for peak labels
    MIN_Y_AXIS_RANGE_MBPS: Final[float] = 1.0    # Fallback range when data is flat
    
    # Settings Panel Resizing
    PANEL_RESIZE_THRESHOLD_PX: Final[int] = 5    # Threshold to detect actual panel changes
    MIN_SETTINGS_PANEL_WIDTH_PX: Final[int] = 320  # Fallback panel width
    
    # Peak Markers - Glowing Effects
    PEAK_MARKER_SIZE_OUTER: Final[int] = 14      # Outer circle size (pts)
    PEAK_MARKER_SIZE_MIDDLE: Final[int] = 9      # Middle circle size (pts)
    PEAK_MARKER_SIZE_INNER: Final[int] = 5       # Inner circle size (pts)
    PEAK_MARKER_ALPHA_OUTER: Final[float] = 0.15 # Outer transparency
    PEAK_MARKER_ALPHA_MIDDLE: Final[float] = 0.35  # Middle transparency
    PEAK_MARKER_ALPHA_INNER: Final[float] = 1.0  # Inner (solid)
    MIN_SPEED_FOR_PEAK_MARKER_MBPS: Final[float] = 0.1  # Don't show markers for negligible peaks
    
    # Gradient Fills
    GRADIENT_ALPHA_TOP: Final[float] = 0.35      # Gradient opacity at top
    GRADIENT_ALPHA_BOTTOM: Final[float] = 0.0    # Gradient opacity at bottom
    GRADIENT_IMAGE_HEIGHT: Final[int] = 256      # Gradient resolution
    
    # Event Markers - System Boot Time
    BOOT_MARKER_LINEWIDTH: Final[int] = 1        # Boot marker line width
    BOOT_MARKER_ALPHA: Final[float] = 0.6        # Boot marker transparency
    BOOT_MARKER_LINESTYLE: Final[str] = '--'     # Dashed line
    BOOT_LABEL_Y_POSITION: Final[float] = 0.92   # Label Y position (% of axis)
    
    # Interpolation Guards
    EXTENT_EPSILON: Final[float] = 1e-9          # Prevent singular extent errors
    FLAT_DATA_FALLBACK_RANGE: Final[float] = 1.0  # Range when all data is 0

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if self.MIN_GRAPH_POINTS < 2:
            raise ValueError("MIN_GRAPH_POINTS must be at least 2")
        if not (0.0 < self.GRAPH_HEIGHT_PERCENTAGE <= 1.0):
            raise ValueError("GRAPH_HEIGHT_PERCENTAGE must be between 0 and 1")
        if self.GRAPH_Y_AXIS_PADDING_FACTOR < 1.0:
            raise ValueError("GRAPH_Y_AXIS_PADDING_FACTOR must be >= 1.0")

# Singleton instance for easy access
renderer = RendererConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/graph.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants specific to the network speed history graph window.
"""
from typing import Final, Tuple
# [merged] from netspeedtray.constants.app import app
# [merged] from netspeedtray.constants.color import color

class GraphConstants:
    """Defines constants for the history graph window."""
    # --- Sizing and Layout ---
    FIGURE_SIZE: Final[Tuple[float, float]] = (8, 6)
    GRAPH_WIDGET_WIDTH: Final[int] = 802
    GRAPH_WIDGET_HEIGHT: Final[int] = 602
    HAMBURGER_ICON_SIZE: Final[int] = 24
    HAMBURGER_ICON_OFFSET_X: Final[int] = 20
    
    # --- Timers and Performance ---
    REALTIME_UPDATE_INTERVAL_MS: Final[int] = 1000
    GRAPH_UPDATE_THROTTLE_MS: Final[int] = 200
    MAX_DATA_POINTS: Final[int] = 500
    STATS_UPDATE_INTERVAL: Final[float] = 1.0

    # --- Plotting and Theming ---
    MINIMUM_Y_AXIS_MBPS: Final[float] = 0.1 # Represents 100 Kbps
    # Use the master color palette as the single source of truth
    UPLOAD_LINE_COLOR: Final[str] = color.UPLOAD_LINE_COLOR
    DOWNLOAD_LINE_COLOR: Final[str] = color.DOWNLOAD_LINE_COLOR
    CPU_LINE_COLOR: Final[str] = "#00BCD4" # Cyan
    GPU_LINE_COLOR: Final[str] = "#FF9800" # Orange
    LINE_WIDTH: Final[float] = 1.5
    GRID_ALPHA: Final[float] = 0.5
    GRID_LINESTYLE: Final[str] = ":"
    ERROR_MESSAGE_FONTSIZE: Final[int] = 12

    # --- Text and Labels ---
    WINDOW_TITLE: Final[str] = f"{app.APP_NAME} - Network Speed Graph"
    INITIAL_STATS_TEXT: Final[str] = "..." # Placeholder text for stats bar

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if not self.WINDOW_TITLE:
            raise ValueError("WINDOW_TITLE must not be empty")

# Singleton instance for easy access
graph = GraphConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/layout.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants defining default margins and spacing for UI layouts.
"""
from typing import Final

class LayoutConstants:
    """Defines default margins and spacing for Qt layouts."""
    # --- General Purpose Spacing ---
    HORIZONTAL_SPACING_SMALL: Final[int] = 5
    HORIZONTAL_SPACING_MEDIUM: Final[int] = 8
    VERTICAL_SPACING: Final[int] = 5
    SPACING: Final[int] = 8
    DEFAULT_PADDING: Final[int] = 4

    # --- General Dialog Layout ---
    MAIN_MARGIN: Final[int] = 16
    MAIN_SPACING: Final[int] = 12
    GROUP_BOX_SPACING: Final[int] = 12
    SIDEBAR_WIDTH: Final[int] = 200

    # --- Interface Page Specific ---
    INTERFACE_SCROLL_MAX_ITEMS: Final[int] = 7
    INTERFACE_SCROLL_MIN_HEIGHT: Final[int] = 80
    
    # --- Collapsible Section ---
    COLLAPSIBLE_HEADER_HEIGHT: Final[int] = 36
    COLLAPSIBLE_SECTION_SPACING: Final[int] = 8

    # --- Main Widget Specific ---
    WIDGET_DEFAULT_RIGHT_PADDING_PX: Final[int] = 10
    SMALL_TASKBAR_HEIGHT_THRESHOLD: Final[int] = 34
    HORIZONTAL_LAYOUT_SEPARATOR: Final[str] = " | "
    MINI_GRAPH_HORIZONTAL_WIDTH: Final[int] = 40
    # Segment gaps for Side-by-Side mode (Network | CPU/GPU)
    WIDGET_SEGMENT_GAP_AFTER_NETWORK_PX: Final[int] = 18
    WIDGET_SEGMENT_GAP_BETWEEN_HARDWARE_PX: Final[int] = 5

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        """Validate that all layout constants are valid non-negative numbers or strings."""
        for attr_name in dir(self):
            if not attr_name.startswith('_') and attr_name.isupper():
                value = getattr(self, attr_name)
                if isinstance(value, int) and value < 0:
                    raise ValueError(f"{attr_name} must be a non-negative integer.")
                elif not isinstance(value, (int, str)):
                    raise ValueError(f"{attr_name} must be an integer or a string.")

# Singleton instance for easy access
layout = LayoutConstants()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/shell.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants for Windows Shell and API interactions.
"""
from typing import Final, Set


class ShellConstants:
    """Constants for identifying special Windows Shell UI elements."""
    # Class names of shell flyouts that can be potential obstructions.
    UI_CLASS_NAMES_TO_CHECK: Final[Set[str]] = {
        "Windows.UI.Core.CoreWindow",
        "ApplicationFrameWindow",
    }
    # Executable names of specific shell processes that ARE obstructions.
    UI_PROCESS_NAMES_TO_HIDE: Final[Set[str]] = {
        "startmenuexperiencehost.exe",
        "searchexperiencehost.exe",
        "shellexperiencehost.exe",
    }
    COMMON_BROWSER_PROCESSES: Final[Set[str]] = {
        "chrome.exe", "firefox.exe", "msedge.exe", "brave.exe", "opera.exe"
    }


    def __init__(self) -> None:
        self.validate()
        
    def validate(self) -> None:
        if not self.UI_CLASS_NAMES_TO_CHECK:
            raise ValueError("UI_CLASS_NAMES_TO_CHECK must not be empty.")
        if not self.UI_PROCESS_NAMES_TO_HIDE:
            raise ValueError("UI_PROCESS_NAMES_TO_HIDE must not be empty.")


class WindowsAPIConstants:
    """Constants for Windows API calls."""
    ABM_GETTASKBARPOS: Final[int] = 0x00000005
    ABM_GETSTATE: Final[int] = 0x00000004
    ABS_AUTOHIDE: Final[int] = 0x00000001
    ABS_ALWAYSONTOP: Final[int] = 0x00000002
    ABE_LEFT: Final[int] = 0
    ABE_TOP: Final[int] = 1
    ABE_RIGHT: Final[int] = 2
    ABE_BOTTOM: Final[int] = 3
    
    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        # Simple check for non-negative integers
        for attr_name in dir(self):
            if attr_name.isupper() and not attr_name.startswith('_'):
                value = getattr(self, attr_name)
                if not isinstance(value, int) or value < 0:
                    raise ValueError(f"{attr_name} must be a non-negative integer.")


class ShellInteractionConstants:
    """Container for Shell and API constants."""
    def __init__(self) -> None:
        self.shell = ShellConstants()
        self.api = WindowsAPIConstants()

# Singleton instance for easy access
shell = ShellInteractionConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/styles.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants defining specific UI element styles, like colors and stylesheets.

This file serves as the "design token" repository for the application. It should
only contain raw, static values (e.g., hex color codes). The construction of
actual QSS stylesheets from these tokens is handled by functions in `utils/styles.py`.
"""
from typing import Final
# [merged] from netspeedtray.constants.color import color

class UIStyleConstants:
    """Defines theme colors and other style constants for the UI."""

    # --- Theme Agnostic ---
    # Used when a value is the same in both light and dark mode.
    UI_ACCENT_FALLBACK: Final[str] = "#0078D4"
    BORDER_COLOR: Final[str] = "#505050"

    # --- Light Mode ---
    LIGHT_MODE_TEXT_COLOR: Final[str] = color.BLACK
    DIALOG_SIDEBAR_BG_LIGHT: Final[str] = "#f3f3f3"
    DIALOG_CONTENT_BG_LIGHT: Final[str] = "#ffffff"
    DIALOG_SECTION_BG_LIGHT: Final[str] = "#F0F0F0"
    GRAPH_BG_LIGHT: Final[str] = color.WHITE
    GRID_COLOR_LIGHT: Final[str] = '#B0B0B0'  # Darkened for better visibility on white
    COMBOBOX_BG_LIGHT: Final[str] = "#f9f9f9"
    COMBOBOX_BORDER_LIGHT: Final[str] = "#cccccc"

    # --- Dark Mode ---
    DARK_MODE_TEXT_COLOR: Final[str] = color.WHITE
    DIALOG_SIDEBAR_BG_DARK: Final[str] = '#202020'
    DIALOG_CONTENT_BG_DARK: Final[str] = '#2d2d2d'
    DIALOG_SECTION_BG_DARK: Final[str] = '#202020'
    GRAPH_BG_DARK: Final[str] = "#1E1E1E"
    GRID_COLOR_DARK: Final[str] = '#444444'
    COMBOBOX_BG_DARK: Final[str] = "#3c3c3c"
    COMBOBOX_BORDER_DARK: Final[str] = "#555555"

    # --- Component Specific ---
    # Used for elements that have unique colors not tied to the main theme.
    SETTINGS_PANEL_TEXT_DARK: Final[str] = color.WHITE
    SETTINGS_PANEL_TEXT_LIGHT: Final[str] = "#1F1F1F"
    SUBTLE_TEXT_COLOR_LIGHT: Final[str] = "#595959"
    SUBTLE_TEXT_COLOR_DARK: Final[str] = "#808080"

    def __init__(self) -> None:
        """
        This class is intended for holding constants and should not be instantiated
        with instance-specific logic. The __init__ is kept minimal.
        """
        pass

# Singleton instance for easy access throughout the application
styles = UIStyleConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/export.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants related to exporting data (CSV) and graphs (Images).
"""
import os
from typing import Final

class ExportConstants:
    """Defines constants for data and image export."""
    # The default directory for all exports, typically the user's Documents folder.
    DEFAULT_EXPORT_PATH: Final[str] = os.path.join(os.path.expanduser("~"), "Documents")
    
    # Filename templates, using a clear timestamp format.
    CSV_SUGGESTED_NAME_TEMPLATE: Final[str] = "nst_history_{timestamp}.csv"
    IMAGE_SUGGESTED_NAME_TEMPLATE: Final[str] = "nst_graph_{timestamp}.png"
    
    # The format used to generate the {timestamp} placeholder.
    TIMESTAMP_FORMAT: Final[str] = "%Y%m%d_%H%M%S"
    
    # Resolution for exported graph images.
    IMAGE_DPI: Final[int] = 150

    def __init__(self) -> None:
        self.validate()

    def validate(self) -> None:
        if "{timestamp}" not in self.CSV_SUGGESTED_NAME_TEMPLATE:
             raise ValueError("CSV_SUGGESTED_NAME_TEMPLATE must contain {timestamp}")
        if "{timestamp}" not in self.IMAGE_SUGGESTED_NAME_TEMPLATE:
             raise ValueError("IMAGE_SUGGESTED_NAME_TEMPLATE must contain {timestamp}")
        if self.IMAGE_DPI <= 0:
            raise ValueError("IMAGE_DPI must be positive")

# Singleton instance for easy access
export = ExportConstants()

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/i18n.py
# ═════════════════════════════════════════════════════════════════════════

"""
Internationalization strings for the NetSpeedTray application.

This module loads user-facing strings from language-specific JSON files. It
initializes a singleton `strings` instance which provides translated strings
with a fallback to English (en_US).
"""

import logging
import locale
import json
from pathlib import Path
from typing import Dict, Optional

logger = logging.getLogger("NetSpeedTray.I18n")
strings: Optional["I18nStrings"] = None


def get_locales_path() -> Path:
    """Returns the absolute path to the 'locales' directory."""
    return Path(__file__).parent / "locales"


def get_i18n(language_code: Optional[str] = None) -> "I18nStrings":
    """
    Initializes (if needed) and returns the global i18n singleton.
    """
    global strings
    if strings is None:
        logger.debug("First call; initializing i18n singleton.")
        strings = I18nStrings(language_code)
    return strings


class I18nStrings:
    """
    User-facing strings for internationalization, loaded from individual files.
    """

    # BEST PRACTICE: Use native language names (endonyms). These are not translated.
    LANGUAGE_MAP: Dict[str, str] = {
        "en_US": "English (US)",
        "de_DE": "Deutsch (Deutschland)",
        "es_ES": "Español (España)",
        "fr_FR": "Français (France)",
        "nl_NL": "Nederlands (Nederland)",
        "pl_PL": "Polski (Polska)",
        "ru_RU": "Русский (Россия)",
        "ko_KR": "한국어 (대한민국)",
        "sl_SI": "Slovenščina (Slovenija)",
    }

    def __init__(self, language_code: Optional[str] = None) -> None:
        """
        Initialize the I18nStrings instance by loading language files.
        """
        self._locales_path = get_locales_path()
        self._fallback_strings: Dict[str, str] = self._load_language("en_US")

        if not self._fallback_strings:
            raise RuntimeError("Failed to load base English (en_US) language file. Application cannot continue.")

        self._strings: Dict[str, str] = {}
        self.language = ""
        self._determine_and_set_language(language_code)

        try:
            self.validate()
        except ValueError as e:
            logger.error(f"I18n validation failed on initialization: {e}")

    def _load_language(self, lang_code: str) -> Dict[str, str]:
        """Loads a language dictionary from its JSON file."""
        lang_file = self._locales_path / f"{lang_code}.json"
        if not lang_file.exists():
            logger.error(f"Language file not found: {lang_file}")
            return {}
        try:
            with lang_file.open('r', encoding='utf-8') as f:
                return json.load(f)
        except (json.JSONDecodeError, IOError) as e:
            logger.error(f"Failed to load or parse language file {lang_file}: {e}")
            return {}

    def _determine_and_set_language(self, language_code: Optional[str]) -> None:
        """Determines the most appropriate language to use and loads it."""
        if language_code:
            detected_language = language_code.replace('-', '_')
        else:
            try:
                detected_locale = locale.getlocale(locale.LC_CTYPE)
                detected_language = detected_locale[0].replace('-', '_') if detected_locale and detected_locale[0] else "en_US"
            except Exception as e:
                logger.warning(f"Failed to get default locale: {e}, falling back to en_US.")
                detected_language = "en_US"
        
        # Use the keys from LANGUAGE_MAP as the source of truth for available languages
        available_languages = list(self.LANGUAGE_MAP.keys())

        effective_language = "en_US"
        if detected_language in available_languages:
            effective_language = detected_language
        else:
            base_language = detected_language.split('_')[0]
            for supported_lang in available_languages:
                if supported_lang.startswith(base_language + '_'):
                    effective_language = supported_lang
                    break
        
        self.set_language(effective_language)

    def __getattr__(self, name: str) -> str:
        """
        Override attribute access to look up translation strings with a fallback to English.
        """
        value = self._strings.get(name)

        if value is None:
            if self.language != "en_US":
                logger.warning(f"String constant '{name}' not found in language '{self.language}'. Attempting en_US fallback.")
            value = self._fallback_strings.get(name)

        if value is None:
            logger.critical(f"String constant '{name}' not found in fallback language 'en_US'.")
            raise AttributeError(f"String constant '{name}' is missing from all language definitions.")

        if not isinstance(value, str):
            logger.error(f"Value for '{name}' is not a string (type: {type(value)}).")
            return f"[ERR: TYPE {name}]"
        
        return value

    def set_language(self, language_code: str) -> None:
        """Sets the current language and loads the corresponding strings from file."""
        normalized_language = language_code.replace('-', '_')
        
        if self.language == normalized_language:
            return

        if normalized_language not in self.LANGUAGE_MAP:
            logger.warning(f"Language '{language_code}' is not supported. Falling back to en_US.")
            normalized_language = "en_US"
        
        self.language = normalized_language
        if self.language == "en_US":
            self._strings = self._fallback_strings
        else:
            self._strings = self._load_language(self.language)
        
        if not self._strings:
             logger.error(f"Failed to load strings for '{self.language}'. Using English fallbacks.")
             self._strings = self._fallback_strings
        
        logger.debug(f"I18nStrings initialized. Effective language: {self.language}")

    def validate(self) -> None:
        """
        Validates that all language files contain the same keys as the en_US master.
        """
        logger.debug("Validating all I18n strings...")
        master_keys = set(self._fallback_strings.keys())

        validation_errors = []
        # Validate all languages defined in our map
        for lang_code in self.LANGUAGE_MAP.keys():
            if lang_code == "en_US":
                continue

            translations_dict = self._load_language(lang_code)
            if not translations_dict:
                validation_errors.append(f"Could not load or parse '{lang_code}'.")
                continue

            current_lang_keys = set(translations_dict.keys())
            
            missing_keys = master_keys - current_lang_keys
            if missing_keys:
                validation_errors.append(f"Language '{lang_code}' is missing keys: {sorted(list(missing_keys))}")

            extra_keys = current_lang_keys - master_keys
            if extra_keys:
                logger.warning(f"Language '{lang_code}' has extra keys not in en_US: {sorted(list(extra_keys))}")

        if validation_errors:
            error_summary = "I18n string validation failed:\n- " + "\n- ".join(validation_errors)
            raise ValueError(error_summary)
        else:
            logger.debug("All I18n strings validated successfully against en_US keys.")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/config.py
# ═════════════════════════════════════════════════════════════════════════

"""
Constants for application configuration defaults and constraints.
"""
from typing import Final, Dict, Any, List

# --- IMPORT OTHER CONSTANTS TO CREATE A SINGLE SOURCE OF TRUTH ---
# [merged] from netspeedtray.constants.timers import timers
# [merged] from netspeedtray.constants.data import data
# [merged] from netspeedtray.constants.network import network
# [merged] from netspeedtray.constants.app import app
# [merged] from netspeedtray.constants.color import color
# [merged] from netspeedtray.constants.fonts import fonts
# [merged] from netspeedtray.constants.i18n import I18nStrings
# [merged] from netspeedtray.constants.ui import ui as ui_constants
# [merged] from netspeedtray.constants.update_mode import UpdateMode


class ConfigMessages:
    # ... (no changes needed in this class)
    """Log message templates for configuration validation."""
    INVALID_NUMERIC: Final[str] = "Invalid {key} '{value}', resetting to default '{default}'"
    INVALID_BOOLEAN: Final[str] = "Invalid {key} '{value}', resetting to boolean default '{default}'"
    INVALID_COLOR: Final[str] = "Invalid color '{value}' for {key}, resetting to default '{default}'"
    INVALID_CHOICE: Final[str] = "Invalid {key} '{value}', resetting to default '{default}'. Valid choices: {choices}"
    INVALID_INTERFACES: Final[str] = "Invalid selected_interfaces value '{value}', resetting to default []"
    INVALID_POSITION: Final[str] = "Invalid {key} '{value}', resetting to None"


    def __init__(self) -> None:
        pass # Validation is not strictly necessary for simple string holders


class ConfigConstants:
    """Defines default values and constraints for all application settings."""
    # --- Schema Versioning ---
    # When the config structure changes, increment this version.
    # The migration system will use this to determine which upgrades to apply.
    # Current version history:
    #   v1.0: Initial schema with all current fields (as of 2026-02-18)
    CONFIG_SCHEMA_VERSION: Final[str] = "1.1"
    
    # --- Default Values for Individual Settings (referencing other constants) ---
    DEFAULT_UPDATE_RATE: Final[float] = 1.0
    MINIMUM_UPDATE_RATE: Final[float] = timers.MINIMUM_INTERVAL_MS / 1000.0
    DEFAULT_FONT_FAMILY: Final[str] = fonts.DEFAULT_FONT
    DEFAULT_FONT_SIZE: Final[int] = 9
    DEFAULT_FONT_WEIGHT: Final[int] = fonts.WEIGHT_NORMAL
    DEFAULT_USE_SEPARATE_ARROW_FONT: Final[bool] = True
    DEFAULT_ARROW_FONT_FAMILY: Final[str] = fonts.DEFAULT_FONT
    DEFAULT_ARROW_FONT_SIZE: Final[int] = 10
    DEFAULT_ARROW_FONT_WEIGHT: Final[int] = fonts.WEIGHT_DEMIBOLD
    DEFAULT_COLOR: Final[str] = color.WHITE # Referencing color palette
    DEFAULT_COLOR_CODING: Final[bool] = False
    DEFAULT_HIGH_SPEED_THRESHOLD: Final[float] = 10.0
    DEFAULT_LOW_SPEED_THRESHOLD: Final[float] = 1.0
    DEFAULT_HIGH_SPEED_COLOR: Final[str] = color.GREEN # Referencing color palette
    DEFAULT_LOW_SPEED_COLOR: Final[str] = color.ORANGE # Referencing color palette
    DEFAULT_BACKGROUND_COLOR: Final[str] = "#000000" # Black
    DEFAULT_BACKGROUND_OPACITY: Final[int] = 0 # Percentage (0-100), default transparent
    DEFAULT_GRAPH_ENABLED: Final[bool] = False
    DEFAULT_HISTORY_MINUTES: Final[int] = 3
    DEFAULT_GRAPH_OPACITY: Final[int] = 66
    DEFAULT_INTERFACE_MODE: Final[str] = network.interface.DEFAULT_MODE
    DEFAULT_KEEP_DATA_DAYS: Final[int] = data.retention.DAYS_MAP[6] # 365 days (1 Year) default
    DEFAULT_DARK_MODE: Final[bool] = True
    DEFAULT_DYNAMIC_UPDATE_ENABLED: Final[bool] = True
    DEFAULT_SPEED_DISPLAY_MODE: Final[str] = "always_mbps"  # Prevents constant B/KB/MB jumping
    DEFAULT_UNIT_TYPE: Final[str] = "bits_decimal"  # Default to Bits (Kbps, Mbps)
    DEFAULT_SWAP_UPLOAD_DOWNLOAD: Final[bool] = False
    DEFAULT_HIDE_ARROWS: Final[bool] = False
    DEFAULT_HIDE_UNIT_SUFFIX: Final[bool] = False
    DEFAULT_SHORT_UNIT_LABELS: Final[bool] = False
    DEFAULT_DECIMAL_PLACES: Final[int] = 1
    DEFAULT_TEXT_ALIGNMENT: Final[str] = "center"
    DEFAULT_FREE_MOVE: Final[bool] = False
    DEFAULT_KEEP_VISIBLE_FULLSCREEN: Final[bool] = False
    DEFAULT_FORCE_DECIMALS: Final[bool] = True
    DEFAULT_START_WITH_WINDOWS: Final[bool] = False
    DEFAULT_TRAY_OFFSET_X: Final[int] = 0
    DEFAULT_TRAY_OFFSET_Y: Final[int] = 3
    DEFAULT_LEGEND_POSITION: Final[str] = data.legend_position.DEFAULT_LEGEND_POSITION
    DEFAULT_SHOW_LEGEND: Final[bool] = False
    
    # --- CPU/GPU Monitoring ---
    DEFAULT_MONITOR_CPU_ENABLED: Final[bool] = False
    DEFAULT_MONITOR_GPU_ENABLED: Final[bool] = False
    DEFAULT_MONITOR_RAM_ENABLED: Final[bool] = False
    DEFAULT_MONITOR_VRAM_ENABLED: Final[bool] = False
    DEFAULT_SHOW_HARDWARE_TEMPS: Final[bool] = True
    DEFAULT_SHOW_HARDWARE_POWER: Final[bool] = False
    DEFAULT_STACK_HARDWARE_STATS: Final[bool] = True
    DEFAULT_HARDWARE_LABEL_STYLE: Final[str] = "icons_monochrome"
    DEFAULT_WIDGET_DISPLAY_MODE: Final[str] = "side_by_side" # Choices: network_only, cycle, side_by_side
    DEFAULT_WIDGET_DISPLAY_ORDER: Final[List[str]] = ["network", "cpu", "gpu"]
    DEFAULT_WIDGET_CYCLE_INTERVAL: Final[int] = 3 # Seconds
    DEFAULT_CPU_LOAD_HIGH_THRESHOLD: Final[float] = 80.0
    DEFAULT_CPU_LOAD_LOW_THRESHOLD: Final[float] = 50.0
    DEFAULT_GPU_LOAD_HIGH_THRESHOLD: Final[float] = 80.0
    DEFAULT_GPU_LOAD_LOW_THRESHOLD: Final[float] = 50.0

    CONFIG_FILENAME: Final[str] = "NetSpeedTray_Config.json"
    
    DEFAULT_CONFIG: Final[Dict[str, Any]] = {
        "config_version": CONFIG_SCHEMA_VERSION,
        "start_with_windows": DEFAULT_START_WITH_WINDOWS,
        "language": None,  # None means auto-detect
        "update_rate": DEFAULT_UPDATE_RATE,
        "font_family": DEFAULT_FONT_FAMILY,
        "font_size": DEFAULT_FONT_SIZE,
        "font_weight": DEFAULT_FONT_WEIGHT,
        "color_coding": DEFAULT_COLOR_CODING,
        "default_color": DEFAULT_COLOR,
        "color_is_automatic": True,
        "high_speed_threshold": DEFAULT_HIGH_SPEED_THRESHOLD,
        "low_speed_threshold": DEFAULT_LOW_SPEED_THRESHOLD,
        "high_speed_color": DEFAULT_HIGH_SPEED_COLOR,
        "low_speed_color": DEFAULT_LOW_SPEED_COLOR,
        "graph_enabled": DEFAULT_GRAPH_ENABLED,
        "history_minutes": DEFAULT_HISTORY_MINUTES,
        "graph_opacity": DEFAULT_GRAPH_OPACITY,
        "interface_mode": DEFAULT_INTERFACE_MODE,
        "selected_interfaces": [],
        "excluded_interfaces": network.interface.DEFAULT_EXCLUSIONS,
        "keep_data": DEFAULT_KEEP_DATA_DAYS,
        "dark_mode": DEFAULT_DARK_MODE,
        "history_period": data.history_period.DEFAULT_PERIOD,
        "legend_position": DEFAULT_LEGEND_POSITION,
        "position_x": None,
        "position_y": None,
        "paused": False,
        "dynamic_update_enabled": DEFAULT_DYNAMIC_UPDATE_ENABLED,
        "speed_display_mode": DEFAULT_SPEED_DISPLAY_MODE,
        "decimal_places": DEFAULT_DECIMAL_PLACES,
        "text_alignment": DEFAULT_TEXT_ALIGNMENT,
        "free_move": DEFAULT_FREE_MOVE,
        "hardware_label_style": DEFAULT_HARDWARE_LABEL_STYLE,
        "keep_visible_fullscreen": DEFAULT_KEEP_VISIBLE_FULLSCREEN,
        "force_decimals": DEFAULT_FORCE_DECIMALS,
        "unit_type": DEFAULT_UNIT_TYPE,
        "swap_upload_download": DEFAULT_SWAP_UPLOAD_DOWNLOAD,
        "hide_arrows": DEFAULT_HIDE_ARROWS,
        "hide_unit_suffix": DEFAULT_HIDE_UNIT_SUFFIX,
        "background_color": DEFAULT_BACKGROUND_COLOR,
        "background_opacity": DEFAULT_BACKGROUND_OPACITY,
        "short_unit_labels": DEFAULT_SHORT_UNIT_LABELS,
        "tray_offset_x": DEFAULT_TRAY_OFFSET_X,
        "tray_offset_y": DEFAULT_TRAY_OFFSET_Y,
        "graph_window_pos": None,
        "settings_window_pos": None,
        "history_period_slider_value": 0,  # UI-specific state
        "show_legend": DEFAULT_SHOW_LEGEND,
        "use_separate_arrow_font": DEFAULT_USE_SEPARATE_ARROW_FONT,
        "arrow_font_family": DEFAULT_ARROW_FONT_FAMILY,
        "arrow_font_size": DEFAULT_ARROW_FONT_SIZE,
        "arrow_font_weight": DEFAULT_ARROW_FONT_WEIGHT,
        "monitor_cpu_enabled": DEFAULT_MONITOR_CPU_ENABLED,
        "monitor_gpu_enabled": DEFAULT_MONITOR_GPU_ENABLED,
        "monitor_ram_enabled": DEFAULT_MONITOR_RAM_ENABLED,
        "monitor_vram_enabled": DEFAULT_MONITOR_VRAM_ENABLED,
        "show_hardware_temps": DEFAULT_SHOW_HARDWARE_TEMPS,
        "show_hardware_power": DEFAULT_SHOW_HARDWARE_POWER,
        "stack_hardware_stats": DEFAULT_STACK_HARDWARE_STATS,
        "widget_display_mode": DEFAULT_WIDGET_DISPLAY_MODE,
        "widget_display_order": DEFAULT_WIDGET_DISPLAY_ORDER,
        "widget_cycle_interval": DEFAULT_WIDGET_CYCLE_INTERVAL,
        "cpu_load_high_threshold": DEFAULT_CPU_LOAD_HIGH_THRESHOLD,
        "cpu_load_low_threshold": DEFAULT_CPU_LOAD_LOW_THRESHOLD,
        "gpu_load_high_threshold": DEFAULT_GPU_LOAD_HIGH_THRESHOLD,
        "gpu_load_low_threshold": DEFAULT_GPU_LOAD_LOW_THRESHOLD,
        "check_for_updates": True,
        "skipped_version": None,
        "last_update_check": None,
        "preferred_monitor": None,
    }
    
    # --- Schema Definition for Modern Config Validation ---
    VALIDATION_SCHEMA: Final[Dict[str, Dict[str, Any]]] = {
        "config_version": {"type": str, "default": CONFIG_SCHEMA_VERSION},
        "start_with_windows": {"type": bool, "default": DEFAULT_START_WITH_WINDOWS},
        "language": {"type": (str, type(None)), "default": None, "choices": list(I18nStrings.LANGUAGE_MAP.keys()) + [None]},
        # Allow -1.0 sentinel for SMART/adaptive mode in addition to positive intervals
        "update_rate": {"type": (int, float), "default": DEFAULT_UPDATE_RATE, "min": -1.0, "max": timers.MAXIMUM_UPDATE_RATE_SECONDS},
        "font_family": {"type": str, "default": DEFAULT_FONT_FAMILY},
        "font_size": {"type": int, "default": DEFAULT_FONT_SIZE, "min": fonts.FONT_SIZE_MIN, "max": fonts.FONT_SIZE_MAX},
        "font_weight": {"type": int, "default": DEFAULT_FONT_WEIGHT, "min": 1, "max": 1000},
        "color_coding": {"type": bool, "default": DEFAULT_COLOR_CODING},
        "default_color": {"type": str, "default": DEFAULT_COLOR, "regex": r"#[0-9a-fA-F]{6}"},
        "color_is_automatic": {"type": bool, "default": True},
        "high_speed_threshold": {"type": (int, float), "default": DEFAULT_HIGH_SPEED_THRESHOLD, "min": 0, "max": ui_constants.sliders.SPEED_THRESHOLD_MAX_HIGH},
        "low_speed_threshold": {"type": (int, float), "default": DEFAULT_LOW_SPEED_THRESHOLD, "min": 0, "max": ui_constants.sliders.SPEED_THRESHOLD_MAX_LOW},
        "high_speed_color": {"type": str, "default": DEFAULT_HIGH_SPEED_COLOR, "regex": r"#[0-9a-fA-F]{6}"},
        "low_speed_color": {"type": str, "default": DEFAULT_LOW_SPEED_COLOR, "regex": r"#[0-9a-fA-F]{6}"},
        "graph_enabled": {"type": bool, "default": DEFAULT_GRAPH_ENABLED},
        "history_minutes": {"type": int, "default": DEFAULT_HISTORY_MINUTES, "min": 1, "max": 1440}, # Range from manual check
        "graph_opacity": {"type": (int, float), "default": DEFAULT_GRAPH_OPACITY, "min": ui_constants.sliders.OPACITY_MIN, "max": ui_constants.sliders.OPACITY_MAX},
        "interface_mode": {"type": str, "default": DEFAULT_INTERFACE_MODE, "choices": list(network.interface.VALID_INTERFACE_MODES)},
        "selected_interfaces": {"type": list, "default": [], "item_type": str},
        "excluded_interfaces": {"type": list, "default": network.interface.DEFAULT_EXCLUSIONS, "item_type": str},
        "keep_data": {"type": int, "default": DEFAULT_KEEP_DATA_DAYS, "choices": list(data.retention.DAYS_MAP.values()), "min": min(data.retention.DAYS_MAP.values()), "max": max(data.retention.DAYS_MAP.values())},
        "dark_mode": {"type": bool, "default": DEFAULT_DARK_MODE},
        "history_period": {"type": str, "default": data.history_period.DEFAULT_PERIOD, "choices": list(data.history_period.PERIOD_MAP.values())},
        "legend_position": {"type": str, "default": DEFAULT_LEGEND_POSITION, "choices": data.legend_position.UI_OPTIONS},
        "position_x": {"type": (int, type(None)), "default": None},
        "position_y": {"type": (int, type(None)), "default": None},
        "paused": {"type": bool, "default": False},
        "dynamic_update_enabled": {"type": bool, "default": DEFAULT_DYNAMIC_UPDATE_ENABLED},
        "speed_display_mode": {"type": str, "default": DEFAULT_SPEED_DISPLAY_MODE, "choices": ["auto", "always_mbps"]},
        "decimal_places": {"type": int, "default": DEFAULT_DECIMAL_PLACES, "min": 0, "max": 2},
        "text_alignment": {"type": str, "default": DEFAULT_TEXT_ALIGNMENT, "choices": ["left", "center", "right"]},
        "use_separate_arrow_font": {"type": bool, "default": DEFAULT_USE_SEPARATE_ARROW_FONT},
        "arrow_font_family": {"type": str, "default": DEFAULT_ARROW_FONT_FAMILY},
        "arrow_font_size": {"type": int, "default": DEFAULT_ARROW_FONT_SIZE, "min": fonts.FONT_SIZE_MIN, "max": fonts.FONT_SIZE_MAX},
        "arrow_font_weight": {"type": int, "default": DEFAULT_ARROW_FONT_WEIGHT, "min": 1, "max": 1000},
        "free_move": {"type": bool, "default": DEFAULT_FREE_MOVE},
        "hardware_label_style": {"type": str, "default": DEFAULT_HARDWARE_LABEL_STYLE, "choices": ["icons_colored", "icons_monochrome", "text"]},
        "keep_visible_fullscreen": {"type": bool, "default": DEFAULT_KEEP_VISIBLE_FULLSCREEN},
        "force_decimals": {"type": bool, "default": DEFAULT_FORCE_DECIMALS},
        "unit_type": {"type": str, "default": DEFAULT_UNIT_TYPE, "choices": ["bits_decimal", "bits_binary", "bytes_decimal", "bytes_binary"]},
        "swap_upload_download": {"type": bool, "default": DEFAULT_SWAP_UPLOAD_DOWNLOAD},
        "hide_arrows": {"type": bool, "default": DEFAULT_HIDE_ARROWS},
        "hide_unit_suffix": {"type": bool, "default": DEFAULT_HIDE_UNIT_SUFFIX},
        "background_color": {"type": str, "default": DEFAULT_BACKGROUND_COLOR, "regex": r"#[0-9a-fA-F]{6}"},
        "background_opacity": {"type": int, "default": DEFAULT_BACKGROUND_OPACITY, "min": 0, "max": 100},
        "short_unit_labels": {"type": bool, "default": DEFAULT_SHORT_UNIT_LABELS},
        "tray_offset_x": {"type": int, "default": DEFAULT_TRAY_OFFSET_X, "min": 0, "max": 500},
        "tray_offset_y": {"type": int, "default": DEFAULT_TRAY_OFFSET_Y, "min": 0, "max": 500},
        "graph_window_pos": {"type": (dict, type(None)), "default": None},
        "settings_window_pos": {"type": (dict, type(None)), "default": None},
        "history_period_slider_value": {"type": int, "default": 0, "min": 0, "max": len(data.history_period.PERIOD_MAP) - 1},
        "show_legend": {"type": bool, "default": DEFAULT_SHOW_LEGEND},
        "monitor_cpu_enabled": {"type": bool, "default": DEFAULT_MONITOR_CPU_ENABLED},
        "monitor_gpu_enabled": {"type": bool, "default": DEFAULT_MONITOR_GPU_ENABLED},
        "monitor_ram_enabled": {"type": bool, "default": DEFAULT_MONITOR_RAM_ENABLED},
        "monitor_vram_enabled": {"type": bool, "default": DEFAULT_MONITOR_VRAM_ENABLED},
        "show_hardware_temps": {"type": bool, "default": DEFAULT_SHOW_HARDWARE_TEMPS},
        "show_hardware_power": {"type": bool, "default": DEFAULT_SHOW_HARDWARE_POWER},
        "stack_hardware_stats": {"type": bool, "default": DEFAULT_STACK_HARDWARE_STATS},
        "widget_display_mode": {"type": str, "default": DEFAULT_WIDGET_DISPLAY_MODE, "choices": ["network_only", "cycle", "side_by_side"]},
        "widget_display_order": {"type": list, "default": DEFAULT_WIDGET_DISPLAY_ORDER, "item_type": str},
        "widget_cycle_interval": {"type": int, "default": DEFAULT_WIDGET_CYCLE_INTERVAL, "min": 1, "max": 60},
        "cpu_load_high_threshold": {"type": (int, float), "default": DEFAULT_CPU_LOAD_HIGH_THRESHOLD, "min": 0, "max": 100},
        "cpu_load_low_threshold": {"type": (int, float), "default": DEFAULT_CPU_LOAD_LOW_THRESHOLD, "min": 0, "max": 100},
        "gpu_load_high_threshold": {"type": (int, float), "default": DEFAULT_GPU_LOAD_HIGH_THRESHOLD, "min": 0, "max": 100},
        "gpu_load_low_threshold": {"type": (int, float), "default": DEFAULT_GPU_LOAD_LOW_THRESHOLD, "min": 0, "max": 100},
        "check_for_updates": {"type": bool, "default": True},
        "skipped_version": {"type": (str, type(None)), "default": None},
        "last_update_check": {"type": (str, type(None)), "default": None},
        # QScreen.name() identifier (e.g. "\\.\DISPLAY1"). None = use primary.
        # If the saved screen isn't found at runtime, fall back to primary.
        "preferred_monitor": {"type": (str, type(None)), "default": None},
    }


    def __init__(self) -> None:
        self.validate()


    def validate(self) -> None:
        if self.DEFAULT_FONT_SIZE < 1:
            raise ValueError("DEFAULT_FONT_SIZE must be positive")
        if not (0 <= self.DEFAULT_GRAPH_OPACITY <= 100):
            raise ValueError("DEFAULT_GRAPH_OPACITY must be between 0 and 100")
        if not self.CONFIG_FILENAME:
             raise ValueError("CONFIG_FILENAME must not be empty")

        actual_keys = set(self.DEFAULT_CONFIG.keys())
        expected_keys = set(self.VALIDATION_SCHEMA.keys())

        if actual_keys != expected_keys:
            missing = expected_keys - actual_keys
            extra = actual_keys - expected_keys
            raise ValueError(f"DEFAULT_CONFIG key mismatch. Missing: {missing or 'None'}. Extra: {extra or 'None'}.")


class ConfigurationConstants:
    """Container for configuration-related constant groups."""
    def __init__(self) -> None:
        self.defaults = ConfigConstants()
        self.messages = ConfigMessages()

# Singleton instance for easy access
config = ConfigurationConstants()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/constants/__init__.py
# ═════════════════════════════════════════════════════════════════════════

"""
Provides centralized, immutable constants for the NetSpeedTray application.

This package exposes singleton instances of constant groups, ensuring they
are validated on import and easily accessible from a single namespace.

Usage:
# [merged]     from netspeedtray import constants

    # Access application metadata
    print(constants.app.VERSION)

    # Access a translated string
    print(constants.i18n.get_i18n().SETTINGS_WINDOW_TITLE)

    # Access a default configuration value
    if is_dark_mode == constants.config.defaults.DEFAULT_DARK_MODE:
        # ...

    # Access a timer interval in milliseconds
    timer.start(constants.timers.VISIBILITY_CHECK_INTERVAL_MS)
"""

# [merged] from netspeedtray.constants.app import app
# [merged] from netspeedtray.constants.color import color
# [merged] from netspeedtray.constants.config import config
# [merged] from netspeedtray.constants.data import data
# [merged] from netspeedtray.constants.export import export
# [merged] from netspeedtray.constants.fonts import fonts
# [merged] from netspeedtray.constants.graph import graph
# [merged] from netspeedtray.constants.i18n import strings, I18nStrings
# [merged] from netspeedtray.constants.layout import layout
# [merged] from netspeedtray.constants.logs import logs
# [merged] from netspeedtray.constants.network import network
# [merged] from netspeedtray.constants.renderer import renderer
# [merged] from netspeedtray.constants.shell import shell
# [merged] from netspeedtray.constants.state import state
# [merged] from netspeedtray.constants.styles import styles
# [merged] from netspeedtray.constants.taskbar import taskbar, TaskbarEdge
# [merged] from netspeedtray.constants.timeouts import timeouts
# [merged] from netspeedtray.constants.timers import timers
# [merged] from netspeedtray.constants.ui import ui

# No validation script is needed here; validation happens on instantiation
# of each singleton within its own module.

__all__ = [
    "app",
    "color",
    "config",
    "data",
    "export",
    "fonts",
    "graph",
    "strings",
    "I18nStrings",
    "layout",
    "logs",
    "network",
    "renderer",
    "shell",
    "state",
    "styles",
    "taskbar",
    "TaskbarEdge",
    "timers",
    "ui",
]

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/rdp_utils.py
# ═════════════════════════════════════════════════════════════════════════

"""
RDP (Remote Desktop Protocol) session detection for NetSpeedTray.

Used to skip hardware monitoring and app activity features that are
unreliable or unavailable inside virtual/remote desktop environments.
"""

from __future__ import annotations
import ctypes
import logging

logger = logging.getLogger(__name__)


def is_rdp_session() -> bool:
    """Returns True if running inside an RDP (Remote Desktop) session."""
    try:
        SM_REMOTESESSION = 0x1000
        return bool(ctypes.windll.user32.GetSystemMetrics(SM_REMOTESESSION))
    except Exception:
        logger.debug("Could not determine RDP session state via GetSystemMetrics")
        return False


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/styles.py
# ═════════════════════════════════════════════════════════════════════════

"""
UI styling engine for NetSpeedTray using PyQt6 QSS.

This module reads raw style constants from `constants.styles` and uses them
to build dynamic stylesheets for different application components.
"""

from PyQt6.QtGui import QColor
import winreg

# Import the design tokens (raw values) and other UI constants
# [merged] from netspeedtray.constants import styles as style_constants
# [merged] from netspeedtray.constants import ui, color as color_constants


def is_dark_mode() -> bool:
    """Check if Windows is in dark mode."""
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        winreg.CloseKey(key)
        return value == 0
    except Exception:
        return False


def get_accent_color() -> QColor:
    """Retrieve the user's Windows accent color as a QColor."""
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\DWM")
        value, _ = winreg.QueryValueEx(key, "ColorizationColor")
        winreg.CloseKey(key)
        argb = int(value)
        red = (argb >> 16) & 0xFF
        green = (argb >> 8) & 0xFF
        blue = argb & 0xFF
        return QColor(red, green, blue)
    except Exception:
        return QColor(style_constants.styles.UI_ACCENT_FALLBACK)


def dialog_style() -> str:
    """Style for the main SettingsDialog."""
    dark_mode_active = is_dark_mode()
    
    sidebar_bg = style_constants.DIALOG_SIDEBAR_BG_DARK if dark_mode_active else style_constants.DIALOG_SIDEBAR_BG_LIGHT
    content_bg = style_constants.DIALOG_CONTENT_BG_DARK if dark_mode_active else style_constants.DIALOG_CONTENT_BG_LIGHT
    section_bg = style_constants.DIALOG_SECTION_BG_DARK if dark_mode_active else style_constants.DIALOG_SECTION_BG_LIGHT
    text_color = style_constants.DARK_MODE_TEXT_COLOR if dark_mode_active else style_constants.LIGHT_MODE_TEXT_COLOR
    border_color = "#404040" if dark_mode_active else "#D0D0D0"

    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"
    
    # Radio Button Dot Color (White in dark mode, Black/White in light mode? Usually White on Accent is safe)
    dot_color = "white"

    label_style_str = f"color: {text_color}; font-size: 13px; font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;"
    
    # Unchecked border
    radio_border_dull = "#999999" if dark_mode_active else "#666666"

    return f"""
        QDialog {{
            background-color: {sidebar_bg};
            border-radius: 8px;
            font-family: "Segoe UI Variable", "Segoe UI", sans-serif;
        }}
        QWidget#contentWidget {{
            background-color: {content_bg}; 
        }}
        QLabel {{
            {label_style_str}
            background-color: transparent;
        }}
        QRadioButton, QCheckBox {{
            color: {text_color};
            font-family: "Segoe UI Variable", "Segoe UI", sans-serif;
            font-size: 13px;
            background-color: transparent;
            outline: none;
            spacing: 8px;
        }}
        /* Robust Custom Radio Button Styling */
        QRadioButton::indicator {{
            width: 14px;
            height: 14px;
            border-radius: 8px;
            border: 1px solid {radio_border_dull};
            background-color: transparent;
        }}
        QRadioButton::indicator:checked {{
            background-color: {dot_color};
            border: 5px solid {accent_rgb};
            width: 6px;
            height: 6px;
            border-radius: 8px;
        }}
        QRadioButton::indicator:hover {{
            border-color: {accent_rgb};
        }}
        
        QGroupBox {{
            font-size: 14px;
            font-weight: 600;
            /* margin-top must exceed the title's ascent + padding, otherwise
             * the top of the bold title gets clipped (#149). 14px font ~
             * 18-19px box height with bold weight; use 22px to be safe. */
            margin-top: 22px;
            color: {text_color};
            background-color: {section_bg};
            border: none;
            border-radius: 8px; /* Native Win11 radius */
            padding: 12px;
            padding-top: 24px; /* Space for title */
        }}
        QGroupBox::title {{
            subcontrol-origin: margin;
            subcontrol-position: top left;
            padding: 0px 5px 2px 5px;
            left: 10px;
            color: {text_color};
        }}
        QWidget:focus, QStackedWidget:focus, QStackedWidget::widget:focus {{ 
            outline: none; 
        }}
    """


def collapsible_section_style() -> str:
    """Style for CollapsibleSection header widget."""
    dark_mode_active = is_dark_mode()
    text_color = style_constants.DARK_MODE_TEXT_COLOR if dark_mode_active else style_constants.LIGHT_MODE_TEXT_COLOR
    hover_bg = "rgba(255, 255, 255, 0.05)" if dark_mode_active else "rgba(0, 0, 0, 0.03)"

    return f"""
        QWidget#collapsibleHeader {{
            background-color: transparent;
            border: none;
            padding: 4px 0px;
        }}
        QWidget#collapsibleHeader:hover {{
            background-color: {hover_bg};
            border-radius: 6px;
        }}
        QWidget#collapsibleHeader QLabel {{
            color: {text_color};
            font-family: "Segoe UI Variable", "Segoe UI", sans-serif;
            background-color: transparent;
        }}
        QWidget#collapsibleHeader QLabel#sectionTitle {{
            font-size: 14px;
            font-weight: 600;
        }}
        QWidget#collapsibleHeader QLabel#sectionChevron {{
            font-size: 12px;
        }}
    """


def sidebar_style() -> str:
    """Style for the sidebar (QListWidget) in the main SettingsDialog."""
    dark_mode_active = is_dark_mode()
    
    sidebar_bg = style_constants.DIALOG_SIDEBAR_BG_DARK if dark_mode_active else style_constants.DIALOG_SIDEBAR_BG_LIGHT
    text_color = style_constants.DARK_MODE_TEXT_COLOR if dark_mode_active else style_constants.LIGHT_MODE_TEXT_COLOR
    hover_bg = "#4A4A4A" if dark_mode_active else "#E0E0E0"

    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"

    return f"""
        QListWidget {{
            background-color: {sidebar_bg};
            border: none;
            font-family: "Segoe UI Variable", "Segoe UI", sans-serif;
            font-size: 13px;
            padding: 8px 0;
            margin: 0px;
            outline: none;
        }}
        QListWidget::item {{
            padding: 8px 12px;
            color: {text_color};
            border: none;
            border-radius: 4px;
            margin: 2px 6px;
            outline: none;
        }}
        QListWidget::item:selected {{
            background-color: {accent_rgb};
            color: {color_constants.WHITE};
            border-radius: 4px; 
            outline: none;
        }}
        QListWidget::item:hover:!selected {{
            background-color: {hover_bg};
            border-radius: 4px;
        }}
        QListWidget:focus, QListWidget::item:focus {{ 
            outline: none; 
            border: none; 
        }}
    """


def graph_settings_panel_style() -> str:
    """
    Returns a single, scoped stylesheet for the graph's settings panel.
    This panel always has a dark, semi-transparent theme.
    """
    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"
    
    # Correctly access constants directly from the 'style_constants' instance
    return f"""
        QWidget#settingsPanel {{
            background-color: rgba(32, 32, 32, 0.95); /* Dark, semi-transparent base */
            border-radius: 8px;
            border: 1px solid rgba(80, 80, 80, 0.9);
        }}
        QWidget#controlsContainer {{
            background-color: rgba(45, 45, 45, 0.95); /* Slightly lighter card for controls */
            border: 1px solid #4a4a4a;
            border-radius: 8px;
        }}
        #settingsPanel QLabel {{
            color: {style_constants.SETTINGS_PANEL_TEXT_DARK};
            background-color: transparent;
            font-size: 13px;
        }}
        #settingsPanel QLabel#settingsTitleLabel {{
            font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            font-size: 14px;
            font-weight: 600;
            color: {style_constants.DARK_MODE_TEXT_COLOR};
            padding: 2px 0 8px 0;
        }}

        #settingsPanel QComboBox {{
            background-color: {style_constants.COMBOBOX_BG_DARK};
            border: 1px solid {style_constants.COMBOBOX_BORDER_DARK};
            border-radius: 4px;
            padding: 4px 8px;
            color: {style_constants.DARK_MODE_TEXT_COLOR};
        }}
        #settingsPanel QComboBox::drop-down {{
            border: none;
        }}
        #settingsPanel QComboBox QAbstractItemView {{
            color: {style_constants.DARK_MODE_TEXT_COLOR};
            background-color: {style_constants.COMBOBOX_BG_DARK};
            border: 1px solid {style_constants.COMBOBOX_BORDER_DARK};
            selection-background-color: {accent_rgb};
            outline: 0px;
        }}
    """


def graph_tooltip_style() -> str:
    """Returns the stylesheet for the graph's live data tooltip."""
    return """
        QLabel#graphTooltip {
            background-color: rgba(40, 40, 40, 230);
            color: white;
            border: 1px solid rgba(100, 100, 100, 200);
            border-radius: 4px;
            padding: 5px;
            font-size: 9pt;
        }
    """


def zoom_hint_style() -> str:
    """Returns the stylesheet for the 'Double-click to Reset' hint."""
    return """
        QLabel {
            background-color: rgba(0, 0, 0, 0.6);
            color: rgba(255, 255, 255, 0.9);
            border-radius: 12px;
            padding: 4px 12px;
            font-size: 11px;
            font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            font-weight: 500;
        }
    """


def graph_overlay_style() -> str:
    """
    Returns a stylesheet for the overlay elements on the graph (hamburger button).
    """
    return """
        QPushButton {
            background-color: rgba(40, 40, 40, 0.85);
            color: white;
            padding: 2px;
            font-size: 13px;
            font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            border-radius: 4px;
            border: none;
        }
        QPushButton:hover {
            background-color: rgba(55, 55, 55, 0.9);
        }
        QPushButton:pressed {
            background-color: rgba(25, 25, 25, 0.95);
        }
    """


def graph_stats_bar_style() -> str:
    """
    Returns a stylesheet for the graph stats bar container.
    """
    return """
        QWidget#statsBar {
            background-color: rgba(40, 40, 40, 0.85);
            border-radius: 4px;
            border: none;
        }
    """


def graph_stats_card_style() -> str:
    """Style for an individual stat card container."""
    return """
        QWidget {
            background-color: transparent;
            padding: 2px;
        }
    """


def graph_stats_title_style() -> str:
    """Style for the uppercase title of a stat card."""
    return """
        QLabel {
            color: #888;
            font-size: 10px;
            font-weight: 600;
            text-transform: uppercase;
            font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            background-color: transparent;
        }
    """


def graph_stats_value_style() -> str:
    """Style for the large monospace value in a stat card."""
    return """
        QLabel {
            color: white;
            font-size: 14px;
            font-weight: 600;
            font-family: 'Cascadia Mono', 'Consolas', 'SF Mono', monospace;
            background-color: transparent;
        }
    """


def timeline_pills_style() -> str:
    """
    Returns stylesheet for the segmented timeline control (Time Pills).
    Uses the Windows accent color for the active pill.
    """
    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"
    accent_hover = accent_qcolor.lighter(110).name()
    
    return f"""
        QWidget#timelinePills {{
            background: transparent;
        }}
        QWidget#timelinePills QPushButton {{
            background: rgba(255, 255, 255, 0.05);
            color: #ccc;
            border: 1px solid rgba(255, 255, 255, 0.1);
            border-right: none; /* Join pills */
            margin: 0px;
            padding: 4px 2px;
            font-size: 10px;
            font-weight: 600;
            font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
        }}
        QPushButton#pillFirst {{
            border-top-left-radius: 6px;
            border-bottom-left-radius: 6px;
        }}
        QPushButton#pillLast {{
            border-top-right-radius: 6px;
            border-bottom-right-radius: 6px;
            border-right: 1px solid rgba(255, 255, 255, 0.1);
        }}
        QPushButton:hover:!checked {{
            background: rgba(255, 255, 255, 0.15);
            color: white;
        }}
        QWidget#timelinePills QPushButton:checked {{
            background-color: {accent_rgb} !important;
            color: white !important;
            border: 1px solid {accent_rgb} !important;
            font-weight: bold;
        }}
        QWidget#timelinePills QPushButton#pillLast:checked {{
            border-right: 1px solid {accent_rgb} !important;
        }}
    """



def toggle_style(total_track_width: int, total_track_height: int) -> str:
    """
    Style for the QCheckBox acting as the track in Win11Toggle.
    """
    dark_mode_active = is_dark_mode()
    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"
    
    # Using direct constants instead of getattr for clarity and performance
    # ...
    track_off_bg = style_constants.COMBOBOX_BORDER_DARK if dark_mode_active else style_constants.COMBOBOX_BORDER_LIGHT
    track_on_bg = accent_rgb
    track_off_hover_bg = QColor(track_off_bg).lighter(120).name() if dark_mode_active else QColor(track_off_bg).darker(110).name()
    track_on_hover_bg = accent_qcolor.darker(115).name()
    checkbox_text_color = style_constants.DARK_MODE_TEXT_COLOR if dark_mode_active else style_constants.LIGHT_MODE_TEXT_COLOR

    track_border_width = 1
    indicator_content_width = max(0, total_track_width - (2 * track_border_width))
    indicator_content_height = max(0, total_track_height - (2 * track_border_width))
    track_border_color_off = "#505050" if dark_mode_active else "#B0B0B0"
    track_border_color_on = accent_qcolor.darker(120).name()
    track_border_color_on_hover = accent_qcolor.darker(130).name()

    return f"""
        QCheckBox {{
            color: {checkbox_text_color};
            background-color: transparent;
            border: none;
            padding: 0px; margin: 0px; spacing: 0px;
        }}
        QCheckBox::indicator {{
            width: {indicator_content_width}px;
            height: {indicator_content_height}px;
            background-color: {track_off_bg};
            border-radius: {total_track_height // 2}px;
            border: {track_border_width}px solid {track_border_color_off};
        }}
        QCheckBox::indicator:checked {{
            background-color: {track_on_bg};
            border: {track_border_width}px solid {track_border_color_on};
        }}
        QCheckBox::indicator:unchecked:hover {{
            background-color: {track_off_hover_bg};
        }}
        QCheckBox::indicator:checked:hover {{
            background-color: {track_on_hover_bg};
            border: {track_border_width}px solid {track_border_color_on_hover};
        }}
    """


def slider_style() -> str:
    """Style for the internal QSlider in Win11Slider."""
    dark_mode_active = is_dark_mode()
    accent_qcolor = get_accent_color()
    accent_rgb = f"rgb({accent_qcolor.red()}, {accent_qcolor.green()}, {accent_qcolor.blue()})"
    
    groove_bg_inactive = style_constants.COMBOBOX_BORDER_DARK if dark_mode_active else "#E0E0E0"
    handle_bg = accent_rgb
    
    # Refined Interaction Colors
    handle_hover_bg = accent_qcolor.lighter(110).name()
    handle_pressed_bg = accent_qcolor.darker(110).name()
    
    # Border Logic: Win11 usually has a subtle contrast border, not a thick one.
    if dark_mode_active:
        # Dark mode: Lighter border for visibility against dark bg, or semi-transparent
        handle_border_color_str = "#454545" 
        handle_hover_border_color_str = "#606060"
        handle_pressed_border_color_str = "#303030"
    else:
        # Light mode: Darker grey border
        handle_border_color_str = "#cccccc"
        handle_hover_border_color_str = "#bbbbbb"
        handle_pressed_border_color_str = "#999999"

    # Dimensions (Native Win11 feel)
    groove_h = 4
    handle_size = 18 # 20px is standard, 18px feels tighter for tray apps
    # Margins are critical to prevent "cut off" and center the handle
    # Formula: (GrooveHeight + 2*GrooveMargin) must >= HandleHeight
    # We want Handle centered on Groove.
    # Groove Margin = (TotalHeight - GrooveHeight) / 2
    # Handle Margin = negative offset to pull it up? 
    # QSS Logic: Handle is placed relative to content rect of groove.
    # To center handle (18px) on groove (4px):
    # Handle needs to overhang groove by (18-4)/2 = 7px.
    # So handle margin should be -7px.
    margin_offset = (handle_size - groove_h) // 2 # 7px
    
    # Total widget height must accommodate the handle
    total_height = handle_size + 2 # +2 for buffer/border
    
    return f"""
        QSlider {{
            min-height: {total_height}px;
            max-height: {total_height}px;
            background: transparent;
        }}
        QSlider::groove:horizontal {{
            background: {groove_bg_inactive};
            height: {groove_h}px; 
            border-radius: {groove_h // 2}px; 
            margin: {margin_offset}px 0; /* Pushes groove down to center it */
        }}
        QSlider::sub-page:horizontal {{
            background: {accent_rgb};
            height: {groove_h}px; 
            border-radius: {groove_h // 2}px; 
            margin: {margin_offset}px 0;
        }}
        QSlider::add-page:horizontal {{
            background: {groove_bg_inactive};
            height: {groove_h}px; 
            border-radius: {groove_h // 2}px; 
            margin: {margin_offset}px 0;
        }}
        QSlider::handle:horizontal {{
            background: {handle_bg};
            border: 1px solid {handle_border_color_str}; /* 1px is cleaner */
            width: {handle_size}px; height: {handle_size}px;
            margin: -{margin_offset}px 0; /* Pulls handle up to center align */
            border-radius: {handle_size // 2}px;
        }}
        QSlider::handle:horizontal:hover {{
            background: {handle_hover_bg};
            border: 1px solid {handle_hover_border_color_str};
            /* Scale effect simulated by color change, actual scaling hard in pure QSS without image */
        }}
        QSlider::handle:horizontal:pressed {{
            background: {handle_pressed_bg};
            border: 1px solid {handle_pressed_border_color_str};
            /* Win11 "shrink" effect: simulated by making border thicker/matching bg? 
               Or just darker color is enough for feedback. */
        }}
    """


def button_style(accent: bool = False) -> str:
    """Generic button style, can be for standard or accent buttons."""
    dark_mode_active = is_dark_mode()
    bg_color, text_color, hover_bg_color, pressed_bg_color, border_color = "", "", "", "", ""

    if accent:
        accent_qcolor = get_accent_color()
        bg_color = accent_qcolor.name()
        # CORRECTED ACCESS:
        text_color = color_constants.WHITE
        hover_bg_color = accent_qcolor.lighter(110).name()
        pressed_bg_color = accent_qcolor.darker(110).name()
        border_color = accent_qcolor.darker(120).name()
    else: 
        bg_color = "#4D4D4D" if dark_mode_active else "#E1E1E1"
        # CORRECTED ACCESS:
        text_color = color_constants.WHITE if dark_mode_active else color_constants.BLACK
        hover_bg_color = "#5A5A5A" if dark_mode_active else "#D0D0D0"
        pressed_bg_color = "#404040" if dark_mode_active else "#B8B8B8"
        border_color = "#606060" if dark_mode_active else "#ADADAD"

    return f"""
        QPushButton {{
            background-color: {bg_color};
            color: {text_color};
            border: 1px solid {border_color};
            padding: 5px 15px; border-radius: 4px;
            font-family: "Segoe UI Variable", "Segoe UI", sans-serif; font-size: 13px;
            min-height: 22px; 
        }}
        QPushButton:hover {{
            background-color: {hover_bg_color};
            border-color: {QColor(border_color).lighter(120).name() if dark_mode_active else QColor(border_color).darker(120).name()};
        }}
        QPushButton:pressed {{
            background-color: {pressed_bg_color};
        }}
        QPushButton:disabled {{
            background-color: {"#3C3C3C" if dark_mode_active else "#F0F0F0"};
            color: {"#707070" if dark_mode_active else "#A0A0A0"};
            border-color: {"#505050" if dark_mode_active else "#D0D0D0"};
        }}
    """


def color_button_style(color_hex: str) -> str:
    """Style for color picker preview buttons."""
    if not (isinstance(color_hex, str) and color_hex.startswith("#") and len(color_hex) == 7):
        # Fallback to a default if the input is invalid
        color_hex = color_constants.BLACK 

    border_c = style_constants.BORDER_COLOR
    button_width = ui.dialogs.COLOR_BUTTON_WIDTH
    button_height = ui.dialogs.COLOR_BUTTON_HEIGHT

    return (
        f"QPushButton {{ background-color: {color_hex}; border: 1px solid {border_c}; "
        f"min-width: {button_width}px; max-width: {button_width}px; "
        f"min-height: {button_height}px; max-height: {button_height}px; "
        f"border-radius: 4px; }}"
    )





# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/helpers.py
# ═════════════════════════════════════════════════════════════════════════

"""
Helper utilities for NetSpeedTray.

This module provides foundational functions for directory management, logging setup,
and data formatting used across the application.
"""

import os
import sys
import logging
from typing import Optional, Tuple, List
from pathlib import Path
from datetime import datetime

# numpy is imported lazily inside calculate_monotone_cubic_interpolation —
# loading it here adds ~20 MB RSS to every NST process, even when the
# widget's mini-graph (the only consumer of curve interpolation) is off.

# [merged] from netspeedtray import constants


def get_app_asset_path(asset_name: str) -> Path:
    """
    Get the path to an application asset in the assets directory.
    This function is robust for both development and PyInstaller-packaged modes.
    """
    # Check if the application is running in a PyInstaller bundle
    if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
        # In a bundle, assets are located in the _MEIPASS temporary directory
        base_path = Path(sys._MEIPASS)
    else:
        current_path = Path(__file__).resolve()
        project_root = current_path
        while project_root.name != 'src':
            project_root = project_root.parent
            if project_root == project_root.parent: # Reached the filesystem root
                raise FileNotFoundError("Could not find the 'src' directory to determine project root.")
        base_path = project_root.parent # The project root is one level above 'src'

    return base_path / "assets" / asset_name

def get_app_data_path() -> Path:
    """
    Retrieve the application data directory path on Windows.
    """
    logger: logging.Logger = logging.getLogger(__name__) # Use __name__ for module-specific logger
    appdata: Optional[str] = os.getenv("APPDATA")
    if not appdata:
        appdata = os.path.expanduser("~")
        logger.warning("APPDATA environment variable not set, using home directory: %s", appdata)
    path: Path = Path(appdata) / constants.app.APP_NAME
    try:
        path.mkdir(parents=True, exist_ok=True)
        # Test writability more robustly
        test_file_name = f".nst_write_test_{os.getpid()}" # Unique name to avoid race conditions
        test_file = path / test_file_name
        with open(test_file, 'w') as f:
            f.write("test")
        test_file.unlink()
        logger.debug("App data path ensured and writable: %s", path)
        return path
    except PermissionError as e:
        logger.error("Permission denied creating/writing to app data directory %s: %s", path, e)
        raise PermissionError(f"Cannot access app data directory: {path}. Please check permissions.") from e
    except OSError as e:
        logger.error("Failed to create or verify app data directory %s: %s", path, e)
        raise OSError(f"Error with app data directory: {path}. Check disk space or path validity.") from e


def get_unit_labels_for_type(i18n, unit_type: str, short_labels: bool = False) -> List[str]:
    """
    Returns a list of translated unit labels [base, kilo, mega, giga] for the given unit type.
    """
    units = constants.network.units
    is_binary = unit_type.endswith("_binary")
    is_bytes = unit_type.startswith("bytes")
    
    if is_bytes:
        if is_binary:
            keys = (units.BIBPS_SHORT_LABEL, units.KIBPS_SHORT_LABEL, units.MIBPS_SHORT_LABEL, units.GIBPS_SHORT_LABEL) if short_labels else \
                   (units.BIBPS_LABEL, units.KIBPS_LABEL, units.MIBPS_LABEL, units.GIBPS_LABEL)
        else:
            keys = (units.BPS_SHORT_LABEL, units.KBPS_SHORT_LABEL, units.MBPS_SHORT_LABEL, units.GBPS_SHORT_LABEL) if short_labels else \
                   (units.BPS_LABEL, units.KBPS_LABEL, units.MBPS_LABEL, units.GBPS_LABEL)
    else:  # bits
        if is_binary:
            keys = (units.BITS_SHORT_LABEL, units.KIBITS_SHORT_LABEL, units.MIBITS_SHORT_LABEL, units.GIBITS_SHORT_LABEL) if short_labels else \
                   (units.BITS_LABEL, units.KIBITS_LABEL, units.MIBITS_LABEL, units.GIBITS_LABEL)
        else:
            keys = (units.BITS_SHORT_LABEL, units.KBITS_SHORT_LABEL, units.MBITS_SHORT_LABEL, units.GBITS_SHORT_LABEL) if short_labels else \
                   (units.BITS_LABEL, units.KBITS_LABEL, units.MBITS_LABEL, units.GBITS_LABEL)
    
    return [getattr(i18n, key) for key in keys]


from typing import Optional, Tuple, List

def get_all_possible_unit_labels(i18n, short_labels: Optional[bool] = None) -> List[str]:
    """
    Returns all unique translated unit labels across all unit types and formats.
    Used for calculating reference widths in the UI.
    """
    all_labels = set()
    for ut in ["bits_decimal", "bits_binary", "bytes_decimal", "bytes_binary"]:
        if short_labels is None:
            all_labels.update(get_unit_labels_for_type(i18n, ut, False))
            all_labels.update(get_unit_labels_for_type(i18n, ut, True))
        else:
            all_labels.update(get_unit_labels_for_type(i18n, ut, short_labels))
    return sorted(list(all_labels))


def get_reference_value_string(force_mega_unit: bool, decimal_places: int, unit_type: str = "bits_decimal", min_digits: int = 3) -> str:
    """
    Returns a reference number string (e.g., '888.8' or '8888.88') used to 
    calculate the maximum width needed for speed values in the UI.
    """
    # Logic driven by 'unit used' as per user request.
    is_bytes = unit_type.startswith("bytes")
    
    # Base integer part depends on min_digits requested
    integer_part = "8" * min_digits
    
    # Overrides for specific display modes if min_digits wasn't forced higher
    if min_digits < 4 and force_mega_unit and not is_bytes:
        integer_part = "8888"

    if decimal_places > 0:
        return f"{integer_part}.{'8' * decimal_places}"
    return integer_part


def format_speed(
    speed: float, 
    i18n, 
    use_megabytes: bool = False,  # Deprecated
    *, 
    force_mega_unit: bool = False, 
    decimal_places: int = 1,
    unit_type: str = "bits_decimal",
    fixed_width: bool = False,
    short_labels: bool = False,
    split_unit: bool = False
) -> str | Tuple[str, str]:
    """
    Format a speed value (in bytes/sec) into human-readable components.
    
    Returns:
        If split_unit is True: Tuple[str, str] (formatted_value, unit)
        If split_unit is False: str "formatted_value unit"
    """
    if not isinstance(speed, (int, float)):
        raise TypeError(f"Speed must be a number (int or float), got {type(speed)}")

    current_speed = max(0.0, float(speed))
    val: float
    unit: str
    network_consts = constants.network.units

    # Select divisors based on binary vs decimal
    is_binary = unit_type.endswith("_binary")
    is_bytes = unit_type.startswith("bytes")
    
    if is_binary:
        kilo_div = network_consts.KIBI_DIVISOR
        mega_div = network_consts.MEBI_DIVISOR
        giga_div = network_consts.GIBI_DIVISOR
    else:
        kilo_div = network_consts.KILO_DIVISOR
        mega_div = network_consts.MEGA_DIVISOR
        giga_div = network_consts.GIGA_DIVISOR
    
    # Get translated labels [base, kilo, mega, giga]
    labels = get_unit_labels_for_type(i18n, unit_type, short_labels)
    
    # Select numeric value based on bytes vs bits
    speed_value = current_speed if is_bytes else current_speed * network_consts.BITS_PER_BYTE

    # Determine scale and unit
    if current_speed < network_consts.MINIMUM_DISPLAY_SPEED:
        val = 0.0
        unit = labels[2] if force_mega_unit else labels[1]
    elif force_mega_unit:
        val = speed_value / mega_div
        unit = labels[2]
    else:
        if speed_value >= giga_div:
            val = speed_value / giga_div
            unit = labels[3]
        elif speed_value >= mega_div:
            val = speed_value / mega_div
            unit = labels[2]
        elif speed_value >= kilo_div:
            val = speed_value / kilo_div
            unit = labels[1]
        else:
            val = speed_value
            unit = labels[0]

    # Format numeric part
    if unit == labels[0]:
        formatted_val = f"{val:.0f}"
    else:
        formatted_val = f"{val:.{decimal_places}f}"

    if fixed_width:
        # Use reference string to match logic in layout/renderer
        ref_val = get_reference_value_string(force_mega_unit, decimal_places, unit_type=unit_type)
        formatted_val = formatted_val.rjust(len(ref_val))

    # Apply locale-specific decimal separator (e.g. ',' for de_DE, fr_FR, ru_RU, etc.)
    decimal_sep = getattr(i18n, 'DECIMAL_SEPARATOR', '.')
    if decimal_sep != '.':
        formatted_val = formatted_val.replace('.', decimal_sep)

    if split_unit:
        return formatted_val, unit

    return f"{formatted_val} {unit}"


def format_data_size(data_bytes: int | float, i18n, precision: int = 2) -> Tuple[float, str]:
    """
    Formats a byte count into a human-readable string with units (B, KB, MB, GB, etc.).

    Uses base 1024 for units (KiB, MiB, etc. conceptually, though labels are KB, MB).
    """
    logger_instance: logging.Logger = logging.getLogger(__name__)

    if not isinstance(data_bytes, (int, float)):
        raise TypeError(f"Data_bytes must be a number (int or float), got {type(data_bytes)}")

    if data_bytes < 0:
        data_bytes = 0.0

    # Get translated units from the i18n object
    UNITS_DATA_SIZE = [
        i18n.BYTES_UNIT, i18n.KB_UNIT, i18n.MB_UNIT, i18n.GB_UNIT,
        i18n.TB_UNIT, i18n.PB_UNIT
    ]

    if data_bytes == 0:
        return 0.0, UNITS_DATA_SIZE[0] # Return "B" or its translation

    BASE_DATA_SIZE = 1024.0

    unit_index = 0
    value = float(data_bytes)

    while value >= BASE_DATA_SIZE and unit_index < len(UNITS_DATA_SIZE) - 1:
        value /= BASE_DATA_SIZE
        unit_index += 1
    
    try:
        formatted_value = round(value, precision)
    except TypeError:
        logger_instance.error("TypeError during rounding in format_data_size. Value: %s, Precision: %s", value, precision, exc_info=True)
        return round(value, 0), UNITS_DATA_SIZE[unit_index] 
        
    return formatted_value, UNITS_DATA_SIZE[unit_index]

# --- Data Processing Utilities ---

def calculate_monotone_cubic_interpolation(x_coords: List[float], y_coords: List[float], density: int = 10) -> Tuple[List[float], List[float]]:
    """
    Computes a Monotone Cubic Spline for smooth, non-overshooting interpolation.

    Args:
        x_coords: List of X values (must be strictly increasing).
        y_coords: List of Y values.
        density: Number of interpolated points to generate *between* each pair of original points.

    Returns:
        tuple(interp_x, interp_y): Dense arrays of smoothed points.
    """
    # Lazy import: avoids loading numpy at startup (~20 MB RSS) for users
    # who never enable the mini-graph in the widget.
    import numpy as np

    x = np.array(x_coords, dtype=float)
    y = np.array(y_coords, dtype=float)
    n = len(x)
    
    if n < 2:
        return list(x), list(y)
        
    # 1. Calculate linear slopes (secants)
    dx = np.diff(x)
    dy = np.diff(y)
    
    # Avoid division by zero
    dx[dx == 0] = 1e-9
    secants = dy / dx
    
    # 2. Initialize tangents
    tangents = np.zeros(n)
    
    # 3. Calculate inner tangents (Fritsch-Carlson)
    # The tangent at k is determined by the secants on either side.
    # If secants have different signs, tangent is 0 (local extrema).
    for i in range(1, n-1):
        m_prev = secants[i-1]
        m_next = secants[i]
        
        if m_prev * m_next <= 0:
            tangents[i] = 0.0
        else:
            # Harmonic mean ensures the tangent doesn't cause overshoot
            tangents[i] = (3 * m_prev * m_next) / (max(m_next, m_prev) + 2 * min(m_next, m_prev))
            
    # 4. Boundary conditions (One-sided diffs)
    tangents[0] = secants[0]
    tangents[-1] = secants[-1]
    
    # 5. Generate high-density points (Vectorized)
    # We want 'density' points between each pair of knots.
    # Total new points: (n-1) * density
    
    # Create T vector [0, 1/d, 2/d, ... (d-1)/d] for each segment
    # Shape: (density, )
    t = np.linspace(0, 1, density + 1)[:-1] 
    
    # Precompute Hermite basis functions for all t
    # Shape: (density, )
    t2 = t*t
    t3 = t*t*t
    
    h00 = 2*t3 - 3*t2 + 1
    h10 = t3 - 2*t2 + t
    h01 = -2*t3 + 3*t2
    h11 = t3 - t2
    
    # Prepare segment arrays
    # Shape: (n-1, 1) for broadcasting against (density,)
    x_start = x[:-1, np.newaxis]
    x_end   = x[1:, np.newaxis]
    y_start = y[:-1, np.newaxis]
    y_end   = y[1:, np.newaxis]
    m_start = tangents[:-1, np.newaxis]
    m_end   = tangents[1:, np.newaxis]
    
    seg_dx = x_end - x_start
    
    # Interpolate Y
    # Result shape: (n-1, density)
    # h00 * y0 + h10 * dx * m0 + h01 * y1 + h11 * dx * m1
    # Broadcasting: (n-1, 1) * (density,) -> (n-1, density)
    
    seg_y = (y_start * h00) + (seg_dx * m_start * h10) + (y_end * h01) + (seg_dx * m_end * h11)
    
    # Interpolate X
    # x0 + t * dx
    seg_x = x_start + t * seg_dx
    
    # Flatten and append final point
    interp_x = seg_x.flatten().tolist()
    interp_y = seg_y.flatten().tolist()
    
    interp_x.append(x[-1])
    interp_y.append(y[-1])
    
    return interp_x, interp_y


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/timer_utils.py
# ═════════════════════════════════════════════════════════════════════════

"""
Timer utilities for NetSpeedTray.

Provides reusable functions for timer management, including interval calculations,
timer creation, and cleanup. These utilities are used across the application to ensure
consistent timer handling with proper error management and logging.

Key features:
- Calculates timer intervals from update rates with smart mode support.
- Creates and configures QTimer instances with callbacks.
- Safely cleans up timers to prevent resource leaks.

This module is intended for low-level timer operations and can be used by any component
in the application that needs to create or manage timers. For managing the speed update
timer specifically, use the `SpeedTimerManager` class in `timer_manager.py`.
"""

from typing import Optional, Callable
import logging
from PyQt6.QtCore import QTimer, QObject

# [merged] from netspeedtray import constants

logger = logging.getLogger("NetSpeedTray.TimerUtils")


def calculate_timer_interval(update_rate: float) -> int:
    """
    Calculate a timer interval in milliseconds based on the desired update rate.

    The update rate is converted to milliseconds, ensuring it meets the minimum interval
    defined in `constants.timers.MINIMUM_INTERVAL_MS`. If the update rate is 0, the function
    returns the smart mode interval defined in `constants.timers.SMART_MODE_INTERVAL_MS`.

    Args:
        update_rate: The desired update frequency in seconds. Use 0 to enable smart mode.

    Returns:
        int: The calculated interval in milliseconds, capped at the minimum value.

    Raises:
        ValueError: If `update_rate` is negative.

    Examples:
        >>> calculate_timer_interval(1.0)
        1000
        >>> calculate_timer_interval(0)
        500  # Assuming SMART_MODE_INTERVAL_MS is 500
    """
    # Treat non-positive values as the "smart" signal. This accepts both the
    # historical sentinel of 0 and the explicit UpdateMode.SMART (-1.0).
    if update_rate <= 0:
        interval = constants.timers.SMART_MODE_INTERVAL_MS
        logger.debug("Using smart mode interval: %dms (update_rate=%s)", interval, update_rate)
        return interval

    # Positive values are interpreted as seconds and converted to milliseconds,
    # but must respect the global MINIMUM_INTERVAL_MS bound.
    interval = max(constants.timers.MINIMUM_INTERVAL_MS, int(update_rate * 1000))
    logger.debug("Calculated timer interval: %dms from update_rate %.2fs", interval, update_rate)
    return interval


def create_timer(parent: QObject, callback: Callable[[], None], interval: int, single_shot: bool = False) -> QTimer:
    """
    Create and configure a QTimer instance with the specified callback and interval.

    The timer is configured to emit its `timeout` signal to the provided callback. The
    interval is set in milliseconds, and the timer can be configured as single-shot or
    repeating.

    Args:
        parent: The parent QObject for the timer, ensuring proper memory management.
        callback: The function to call when the timer triggers.
        interval: The timer interval in milliseconds (must be non-negative).
        single_shot: If True, the timer runs once; if False, it repeats indefinitely.

    Returns:
        QTimer: The configured timer instance, ready to be started.

    Raises:
        ValueError: If `interval` is negative or `callback` is not callable.
        RuntimeError: If timer creation or configuration fails due to Qt or system issues.

    Examples:
        >>> parent = QObject()
        >>> def callback(): print("Tick")
        >>> timer = create_timer(parent, callback, 1000)
        >>> timer.interval()
        1000
    """
    if not callable(callback):
        logger.error("Callback must be callable, got %s", type(callback))
        raise ValueError(f"Callback must be callable, got {type(callback)}")
    if interval < 0:
        logger.error("Interval cannot be negative: %d", interval)
        raise ValueError(f"Interval cannot be negative: {interval}")

    try:
        timer = QTimer(parent)
        timer.timeout.connect(callback)
        timer.setInterval(interval)
        timer.setSingleShot(single_shot)
        logger.debug("Timer created with interval %dms, single_shot=%s", interval, single_shot)
        return timer
    except Exception as e:
        logger.error("Failed to create timer: %s", e)
        raise RuntimeError(f"Failed to create timer: {e}")


def cleanup_timer(timer: Optional[QTimer]) -> None:
    """
    Safely clean up a QTimer by stopping it, disconnecting its signals, and scheduling it for deletion.

    This function ensures that the timer is stopped, all slots are disconnected from its `timeout`
    signal, and the timer is scheduled for deletion using `deleteLater()` to prevent memory leaks
    and dangling connections.

    Args:
        timer: The QTimer to stop and delete. If None, the function does nothing.

    Raises:
        RuntimeError: If timer cleanup fails unexpectedly (e.g., due to Qt or system issues).
    """
    if timer is None:
        logger.debug("No timer provided for cleanup")
        return

    try:
        if timer.isActive():
            timer.stop()
            logger.debug("Stopped timer")
        try:
            timer.timeout.disconnect()
            logger.debug("Disconnected all slots from timer")
        except TypeError:
            logger.debug("No slots were connected to timer")
        timer.deleteLater()
        logger.debug("Timer scheduled for deletion")
    except Exception as e:
        logger.error("Failed to clean up timer: %s", e, exc_info=True)
        raise RuntimeError(f"Failed to clean up timer: {e}")

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/network_utils.py
# ═════════════════════════════════════════════════════════════════════════

"""
Network-related utility functions for NetSpeedTray.

This module provides functions for discovering network interfaces, mapping
GUIDs to friendly names, and determining the primary internet-facing interface.
"""

import logging
import socket
import sys
from typing import Optional

import psutil

logger = logging.getLogger("NetSpeedTray.NetworkUtils")


def guid_to_friendly_name(guid: str) -> Optional[str]:
    """
    On Windows, maps a network interface GUID (e.g., '{7BB8DA25-E8B9-44C0-8BC8-09F08D0BC446}')
    to its friendly name (e.g., 'Ethernet') using WMI.
    Returns the friendly name if found, else None.
    """
    if sys.platform != "win32":
        return None
    try:
        import wmi
        c = wmi.WMI()
        for iface in c.Win32_NetworkAdapter():
            # NetConnectionID is the friendly name, GUID is in the GUID property
            if hasattr(iface, 'GUID') and iface.GUID and iface.GUID.lower() == guid.strip('{}').lower():
                return getattr(iface, 'NetConnectionID', None)
    except ImportError:
        logger.warning("The 'wmi' module is not installed; cannot map GUID to friendly name.")
    except Exception as e:
        logger.error(f"Error mapping GUID to friendly name: {e}", exc_info=True)
    return None


def get_primary_interface_name() -> Optional[str]:
    """
    Determines the name of the network interface associated with the default gateway.

    This is the interface most likely responsible for the main internet connection.
    It works by creating a temporary UDP socket to a public DNS server (without
    sending any data) and checking which local IP address the OS chooses.

    Returns:
        The name of the primary interface (e.g., "Wi-Fi"), or None if it
        cannot be determined.
    """
    local_ip = "0.0.0.0" # Initialize for logging in case of early exit
    try:
        # Create a UDP socket to a public IP (Google's DNS) to find the default route
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.settimeout(0.1)
            s.connect(("8.8.8.8", 80))
            local_ip = s.getsockname()[0]
        
        if local_ip == "0.0.0.0":
            logger.warning("Could not determine a specific local IP; got 0.0.0.0.")
            return None

        # Find the interface that has this local IP address
        all_addrs = psutil.net_if_addrs()
        for iface_name, addrs in all_addrs.items():
            for addr in addrs:
                if addr.family == socket.AF_INET and addr.address == local_ip:
                    logger.debug(f"Determined primary interface: '{iface_name}' with IP {local_ip}")
                    return iface_name
                    
    except (OSError, socket.gaierror) as e:
        logger.warning(f"Could not determine primary interface due to network error: {e}")
        return None
    except Exception as e:
        logger.error(f"Unexpected error determining primary interface: {e}", exc_info=True)
        return None
        
    logger.warning(f"Could not find an interface matching the local IP {local_ip}.")
    return None

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/taskbar_utils.py
# ═════════════════════════════════════════════════════════════════════════

"""
Taskbar Utilities for Windows System Integration.

Provides functions and data structures for detecting taskbar properties such as
position, visibility, state, associated screen, DPI, and system tray location.
Relies on Windows API calls via pywin32 and ctypes.
"""

import os
import logging
import ctypes
from ctypes import wintypes, windll, byref, Structure
from dataclasses import dataclass
from typing import Tuple, Optional, List, Any
import psutil

# Win32 Imports
import win32gui
import win32api
import win32con
import win32process
from win32con import (
    MONITOR_DEFAULTTONEAREST, MONITORINFOF_PRIMARY
)

# Qt Imports
from PyQt6.QtCore import QRect, QPoint
from PyQt6.QtGui import QScreen
from PyQt6.QtWidgets import QApplication

# [merged] from netspeedtray import constants

logger = logging.getLogger("NetSpeedTray.TaskbarUtils")
# Caches to improve performance and prevent log spam for invalid handles
_dpi_cache: dict = {}
_logged_warnings: set = set()


def get_process_name_from_hwnd(hwnd: int) -> Optional[str]:
    """Gets the executable name of the process that owns the given window handle."""
    try:
        if not hwnd or not win32gui.IsWindow(hwnd):
            return None
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        if pid == 0:
            return None
        process = psutil.Process(pid)
        return process.name().lower()
    except (psutil.NoSuchProcess, psutil.AccessDenied, win32gui.error):
        return None # Gracefully handle cases where process info isn't available
    except Exception as e:
        logger.error(f"Error getting process name for HWND {hwnd}: {e}")
        return None


# Windows API Structures
class RECT(ctypes.Structure):
    """Ctypes structure representing a Windows RECT."""
    _fields_ = [
        ("left", wintypes.LONG),
        ("top", wintypes.LONG),
        ("right", wintypes.LONG),
        ("bottom", wintypes.LONG),
    ]


class APPBARDATA(ctypes.Structure):
    """Ctypes structure for SHAppBarMessage function (used for auto-hide state)."""
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("hWnd", wintypes.HWND),
        ("uCallbackMessage", wintypes.UINT),
        ("uEdge", wintypes.UINT),
        ("rc", RECT),
        ("lParam", wintypes.LPARAM),
    ]


def find_tasklist_rect(taskbar_hwnd: int) -> Optional[Tuple[int, int, int, int]]:
    """
    Finds the bounding rectangle of the task list (running app icons) area on the taskbar.

    This is the most reliable way to determine the left-hand boundary for our widget.
    """
    try:
        # The hierarchy is Shell_TrayWnd -> ReBarWindow32 -> MSTaskSwWClass -> ToolbarWindow32
        rebar_hwnd = win32gui.FindWindowEx(taskbar_hwnd, 0, "ReBarWindow32", None)
        if not rebar_hwnd:
            return None
        
        tasklist_hwnd = win32gui.FindWindowEx(rebar_hwnd, 0, "MSTaskSwWClass", None)
        if not tasklist_hwnd:
            return None
        
        # The final container for the icons is a ToolbarWindow32
        toolbar_hwnd = win32gui.FindWindowEx(tasklist_hwnd, 0, "ToolbarWindow32", None)
        if not toolbar_hwnd:
            return None
            
        return win32gui.GetWindowRect(toolbar_hwnd)
    except Exception as e:
        logger.error(f"Error finding tasklist rect for taskbar HWND {taskbar_hwnd}: {e}")
        return None


# Dataclasses
@dataclass(slots=True)
class TaskbarInfo:
    """
    Holds comprehensive information about a detected taskbar.
    """
    hwnd: int
    tray_hwnd: Optional[int]
    tasklist_rect: Optional[Tuple[int, int, int, int]]
    rect: Tuple[int, int, int, int]
    screen_name: str
    screen_geometry: Tuple[int, int, int, int]  # (left, top, width, height) in logical coords
    work_area: Tuple[int, int, int, int]
    dpi_scale: float
    is_primary: bool
    height: int

    def __post_init__(self) -> None:
        """Basic validation of critical attributes after initialization."""
        if not (isinstance(self.rect, tuple) and len(self.rect) == 4):
            raise ValueError(f"TaskbarInfo.rect invalid: {self.rect}")
        if not (isinstance(self.work_area, tuple) and len(self.work_area) == 4):
            raise ValueError(f"TaskbarInfo.work_area invalid: {self.work_area}")
        if not (isinstance(self.screen_geometry, tuple) and len(self.screen_geometry) == 4):
            raise ValueError(f"TaskbarInfo.screen_geometry invalid: {self.screen_geometry}")
        if self.dpi_scale <= 0:
            raise ValueError(f"TaskbarInfo.dpi_scale must be positive: {self.dpi_scale}")
        if self.height <= 0 and self.hwnd != 0:
            raise ValueError(f"TaskbarInfo.height must be positive for non-fallback taskbar: {self.height}")
        logger.debug("TaskbarInfo initialized for HWND: %s (Primary: %s)", self.hwnd, self.is_primary)


    def get_screen(self) -> Optional[QScreen]:
        """
        Fetches the QScreen object associated with this taskbar using a robust,
        multi-layered geometric and name-based comparison.
        """
        try:
            all_screens = QApplication.screens()
            
            # Layer 1: Direct logical geometry match (fastest and most common)
            stored_geo_rect = QRect(
                self.screen_geometry[0], self.screen_geometry[1],
                self.screen_geometry[2], self.screen_geometry[3]
            )
            for screen in all_screens:
                if screen.geometry() == stored_geo_rect:
                    return screen

            # Layer 2: Geometric intersection (good for most edge cases)
            tb_qrect_phys = QRect(self.rect[0], self.rect[1], self.rect[2] - self.rect[0], self.rect[3] - self.rect[1])
            best_match_screen: Optional[QScreen] = None
            max_overlap: int = 0
            for screen in all_screens:
                geo_log = screen.geometry()
                dpi = screen.devicePixelRatio()
                geo_phys = QRect(int(geo_log.left() * dpi), int(geo_log.top() * dpi), int(geo_log.width() * dpi), int(geo_log.height() * dpi))
                overlap_rect = geo_phys.intersected(tb_qrect_phys)
                if overlap_rect.width() * overlap_rect.height() > max_overlap:
                    max_overlap = overlap_rect.width() * overlap_rect.height()
                    best_match_screen = screen
            
            if best_match_screen:
                logger.warning("Used intersection-based fallback to get screen for HWND %s", self.hwnd)
                return best_match_screen

            # Layer 3: Direct WinAPI to Qt name matching (most robust fallback)
            try:
                # Get the HMONITOR directly from the taskbar's HWND
                tb_monitor_handle = win32api.MonitorFromWindow(self.hwnd, MONITOR_DEFAULTTONEAREST)
                if tb_monitor_handle:
                    # Get the monitor's device name (e.g., "\\.\DISPLAY1") from the WinAPI
                    monitor_info = win32api.GetMonitorInfo(tb_monitor_handle)
                    winapi_screen_name = monitor_info.get('Device', '')
                    if winapi_screen_name:
                        # Find the QScreen that has the exact same device name
                        for screen in all_screens:
                            if screen.name() == winapi_screen_name:
                                logger.warning("Used robust name-based fallback to get screen for HWND %s", self.hwnd)
                                return screen
            except Exception as e:
                logger.error("Error during name-based screen matching fallback: %s", e)
                
            logger.warning("Could not find any matching QScreen for taskbar HWND %s. Falling back to primary screen.", self.hwnd)
            return QApplication.primaryScreen()
        except Exception as e:
            logger.error("Unexpected error fetching QScreen for taskbar HWND %s: %s. Using primary fallback.", self.hwnd, e, exc_info=True)
            return QApplication.primaryScreen()


    @staticmethod
    def create_primary_fallback_taskbar_info() -> 'TaskbarInfo':
        """
        Creates a fallback TaskbarInfo using the primary screen's details.
        Used when automatic taskbar detection fails entirely.
        """
        logger.warning("Creating fallback TaskbarInfo using primary screen details.")
        primary_screen = QApplication.primaryScreen()
        if not primary_screen:
            logger.warning("No primary screen detected during fallback creation. Using absolute defaults.")
            # Absolute recovery fallback (1080p assumption, 1.0 DPI)
            return TaskbarInfo(
                hwnd=0,
                tray_hwnd=None,
                tasklist_rect=None,
                rect=(0, 0, 0, 0),
                screen_name="SUPER_FALLBACK",
                screen_geometry=(0, 0, 1920, 1080),
                work_area=(0, 0, 1920, 1040),
                dpi_scale=1.0,
                is_primary=True,
                height=constants.taskbar.taskbar.DEFAULT_HEIGHT
            )

        dpi_scale = get_dpi_for_monitor(win32api.MonitorFromPoint((0, 0), MONITOR_DEFAULTTONEAREST))
        if dpi_scale is None:
            dpi_scale = primary_screen.devicePixelRatio()
            logger.debug("Using QScreen.devicePixelRatio for DPI in fallback: %s", dpi_scale)
        dpi_scale = dpi_scale if dpi_scale > 0 else 1.0

        work_area_qrect: QRect = primary_screen.availableGeometry()
        work_area_physical = (
            int(round(work_area_qrect.left() * dpi_scale)),
            int(round(work_area_qrect.top() * dpi_scale)),
            int(round(work_area_qrect.right() * dpi_scale)) + 1,
            int(round(work_area_qrect.bottom() * dpi_scale)) + 1,
        )
        logical_height = constants.taskbar.taskbar.DEFAULT_HEIGHT
        screen_geo = primary_screen.geometry()

        return TaskbarInfo(
            hwnd=0,
            tray_hwnd=None,
            tasklist_rect=None,
            rect=(0, 0, 0, 0),
            screen_name=primary_screen.name(),
            screen_geometry=(screen_geo.left(), screen_geo.top(), screen_geo.width(), screen_geo.height()),
            work_area=work_area_physical,
            dpi_scale=dpi_scale,
            is_primary=True,
            height=logical_height
        )


    def get_tray_rect(self) -> Optional[Tuple[int, int, int, int]]:
        """
        Retrieves the bounding rectangle of the system tray area (physical coords).

        Returns:
            Optional[Tuple[int, int, int, int]]: Tray rectangle (left, top, right, bottom)
                                                 in physical coordinates, or None if unavailable/invalid.
        """
        if not self.tray_hwnd:
            return None
        try:
            # --- Validate the handle before using it ---
            if not win32gui.IsWindow(self.tray_hwnd):
                logger.warning("Failed to get tray rectangle for taskbar %s: Tray HWND %s is invalid.", self.hwnd, self.tray_hwnd)
                # Invalidate the cached handle so we don't try again
                self.tray_hwnd = None
                return None
            rect = win32gui.GetWindowRect(self.tray_hwnd)
            return rect
        except win32gui.error as e:
            logger.error("Failed to get tray rectangle for taskbar %s (Tray HWND %s): %s", self.hwnd, self.tray_hwnd, e)
            return None
        except Exception as e:
            logger.error("Unexpected error getting tray rectangle for taskbar %s (Tray HWND %s): %s", self.hwnd, self.tray_hwnd, e)
            return None


    def get_edge_position(self) -> constants.TaskbarEdge:
        """
        Determines which edge of the screen the taskbar is docked to (logical coords).

        Returns:
            constants.taskbar.edge: Enum member representing the edge (TOP, BOTTOM, LEFT, RIGHT).
                         Defaults to BOTTOM if calculation fails or is ambiguous.
        """
        try:
            screen = self.get_screen()
            if not screen:
                logger.error("Cannot determine taskbar edge: No valid QScreen for HWND %s.", self.hwnd)
                return constants.taskbar.edge.BOTTOM

            screen_rect_log: QRect = screen.geometry()
            dpi_scale = self.dpi_scale

            tb_left_log = self.rect[0] / dpi_scale
            tb_top_log = self.rect[1] / dpi_scale
            tb_right_log = self.rect[2] / dpi_scale
            tb_bottom_log = self.rect[3] / dpi_scale

            tb_width_log = tb_right_log - tb_left_log
            tb_height_log = tb_bottom_log - tb_top_log

            is_horizontal = tb_width_log > tb_height_log

            tolerance = 5

            if is_horizontal:
                if abs(tb_top_log - screen_rect_log.top()) < tolerance:
                    return constants.taskbar.edge.TOP
                elif abs(tb_bottom_log - (screen_rect_log.bottom() + 1)) < tolerance:
                    return constants.taskbar.edge.BOTTOM
            else:
                if abs(tb_left_log - screen_rect_log.left()) < tolerance:
                    return constants.taskbar.edge.LEFT
                elif abs(tb_right_log - (screen_rect_log.right() + 1)) < tolerance:
                    return constants.taskbar.edge.RIGHT

            logger.debug("Taskbar edge position ambiguous for HWND %s. Comparing centers.", self.hwnd)
            taskbar_center_x = (tb_left_log + tb_right_log) / 2
            taskbar_center_y = (tb_top_log + tb_bottom_log) / 2
            screen_center_x = (screen_rect_log.left() + screen_rect_log.right()) / 2
            screen_center_y = (screen_rect_log.top() + screen_rect_log.bottom()) / 2

            if is_horizontal:
                return constants.taskbar.edge.TOP if taskbar_center_y < screen_center_y else constants.taskbar.edge.BOTTOM
            else:
                return constants.taskbar.edge.LEFT if taskbar_center_x < screen_center_x else constants.taskbar.edge.RIGHT

        except Exception as e:
            logger.error("Error calculating taskbar edge position for hwnd %s: %s. Defaulting to BOTTOM.", self.hwnd, e, exc_info=True)
            return constants.taskbar.edge.BOTTOM


# Core Utility Functions
def get_dpi_for_monitor(monitor: Any, hwnd: Optional[int] = None) -> Optional[float]:
    """
    Retrieves the DPI scaling factor for a given monitor using Windows API.
    Caches results and warnings to improve performance and reduce log spam.
    """
    try:
        monitor_id = int(monitor)
    except (TypeError, ValueError):
        monitor_id = 0

    if monitor_id in _dpi_cache:
        return _dpi_cache[monitor_id]

    if monitor_id in _logged_warnings:
        return 1.0  # Return a safe default for already-warned invalid handles


    def get_fallback_dpi() -> float:
        """Helper to get DPI from Qt and log a warning once per invalid handle."""
        logger.warning("Falling back to QScreen for DPI detection for monitor handle '%s'.", monitor_id)
        _logged_warnings.add(monitor_id)
        screen = QApplication.primaryScreen()
        dpi_scale = screen.devicePixelRatio() if screen else 1.0
        _dpi_cache[monitor_id] = dpi_scale
        return dpi_scale

    try:
        MDT_EFFECTIVE_DPI = 0
        dpi_x = ctypes.c_uint()
        dpi_y = ctypes.c_uint()
        
        monitor_handle = wintypes.HMONITOR(monitor_id)

        result = ctypes.windll.shcore.GetDpiForMonitor(
            monitor_handle,
            MDT_EFFECTIVE_DPI,
            byref(dpi_x),
            byref(dpi_y)
        )
        
        if result != 0:  # S_OK is 0, anything else is an error
            return get_fallback_dpi()

        dpi = dpi_x.value / 96.0
        if dpi <= 0:
            return get_fallback_dpi()

        _dpi_cache[monitor_id] = dpi
        return dpi

    except (AttributeError, NameError):
        # GetDpiForMonitor is not available (e.g., older Windows)
        return get_fallback_dpi()
    except Exception as e:
        logger.error("Unexpected error getting DPI for monitor %s: %s", monitor_id, e, exc_info=True)
        return get_fallback_dpi()


def get_all_taskbar_info() -> List[TaskbarInfo]:
    """
    Finds all taskbars (primary and secondary) and gathers their details.

    This function is robust for complex multi-monitor and virtualized (RDP)
    environments by using a multi-layered geometric heuristic to find the
    correct screen for each taskbar instead of relying on fragile name matching.

    Returns:
        List[TaskbarInfo]: List of found taskbars. Returns a list containing only
                           a fallback TaskbarInfo if none are detected.
    """
    taskbars: List[TaskbarInfo] = []
    primary_screen = QApplication.primaryScreen()
    all_screens = QApplication.screens()

    def find_screen_for_taskbar(tb_rect_phys: Tuple[int, int, int, int]) -> Optional[QScreen]:
        """
        Finds the QScreen that a taskbar belongs to using a robust, multi-layered
        geometric heuristic.
        """
        # --- Layer 1: Find the screen with the largest geometric intersection (most reliable) ---
        best_match_screen: Optional[QScreen] = None
        max_overlap: int = -1

        try:
            tb_qrect_phys = QRect(tb_rect_phys[0], tb_rect_phys[1],
                                  tb_rect_phys[2] - tb_rect_phys[0], tb_rect_phys[3] - tb_rect_phys[1])

            for screen in all_screens:
                geo_log = screen.geometry()
                dpi = screen.devicePixelRatio()
                geo_phys = QRect(int(round(geo_log.left() * dpi)), int(round(geo_log.top() * dpi)),
                                 int(round(geo_log.width() * dpi)), int(round(geo_log.height() * dpi)))

                overlap_rect = geo_phys.intersected(tb_qrect_phys)
                overlap_area = overlap_rect.width() * overlap_rect.height()

                if overlap_area > max_overlap:
                    max_overlap = overlap_area
                    best_match_screen = screen
            
            if best_match_screen:
                logger.debug(f"Found best screen match for taskbar via intersection: {best_match_screen.name()}")
                return best_match_screen
        except Exception as e:
            logger.error(f"Error during screen intersection check: {e}. Proceeding to fallbacks.")

        # --- Layer 2: Fallback to a point-based check ---
        try:
            point = QPoint(tb_rect_phys[0], tb_rect_phys[1])
            screen_at_point = QApplication.screenAt(point)
            if screen_at_point:
                logger.warning(f"Used point-based fallback to find screen: {screen_at_point.name()}")
                return screen_at_point
        except Exception as e:
            logger.error(f"Error during point-based screen check: {e}. Proceeding to final fallback.")

        # --- Layer 3: Final safety net - return the primary screen ---
        logger.warning("All screen detection methods failed. Returning primary screen as a final fallback.")
        return primary_screen


    def process_taskbar(hwnd: int) -> Optional[TaskbarInfo]:
        """
        Processes a single taskbar window and constructs a TaskbarInfo object.
        """
        try:
            if not win32gui.IsWindow(hwnd) or not win32gui.IsWindowVisible(hwnd):
                return None

            class_name = win32gui.GetClassName(hwnd)
            if class_name not in ("Shell_TrayWnd", "Shell_SecondaryTrayWnd"):
                return None

            tray_hwnd = win32gui.FindWindowEx(hwnd, 0, "TrayNotifyWnd", None)
            # A taskbar is not "ready" until its TrayNotifyWnd child is a valid, queryable window.
            if not tray_hwnd or not win32gui.IsWindow(tray_hwnd):
                logger.debug(f"Found taskbar HWND {hwnd}, but its tray child is not yet valid. Ignoring.")
                return None
            try:
                # This is the ultimate test: can we get its rectangle? If not, it's not ready.
                win32gui.GetWindowRect(tray_hwnd)
            except win32gui.error:
                logger.debug(f"Found tray HWND {tray_hwnd}, but it is not yet queryable. Ignoring.")
                return None

            rect_phys = win32gui.GetWindowRect(hwnd)
            tray_hwnd = win32gui.FindWindowEx(hwnd, 0, "TrayNotifyWnd", None) or None
            tasklist_rect_phys = find_tasklist_rect(hwnd)
            
            # Find associated QScreen using our robust geometric method FIRST.
            screen = find_screen_for_taskbar(rect_phys)
            if not screen:
                logger.error(f"Robust screen detection failed for HWND {hwnd}. This should not happen.")
                return None

            # Get the monitor info for the monitor that contains the taskbar's top-left corner.
            monitor = win32api.MonitorFromPoint((rect_phys[0], rect_phys[1]), MONITOR_DEFAULTTONEAREST)
            
            monitor_info = win32api.GetMonitorInfo(monitor)
            work_area_phys = monitor_info.get("Work", (0, 0, 0, 0))
            dpi_scale = get_dpi_for_monitor(monitor, hwnd) or screen.devicePixelRatio()
            physical_height = rect_phys[3] - rect_phys[1]
            logical_height = int(round(physical_height / dpi_scale)) if dpi_scale > 0 else 0
            is_primary_qt = (screen == primary_screen)
            
            screen_geo = screen.geometry()
            return TaskbarInfo(
                hwnd=hwnd,
                tray_hwnd=tray_hwnd,
                tasklist_rect=tasklist_rect_phys,
                rect=rect_phys,
                screen_name=screen.name(),
                screen_geometry=(screen_geo.left(), screen_geo.top(), screen_geo.width(), screen_geo.height()),
                work_area=work_area_phys,
                dpi_scale=dpi_scale,
                is_primary=is_primary_qt,
                height=logical_height
            )
        except win32gui.error as e:
            if e.winerror != 0:
                logger.warning(f"win32gui error during taskbar processing for HWND {hwnd}: {e}")
            return None
        except Exception as e:
            logger.error(f"Unexpected error during taskbar processing for HWND {hwnd}: {e}")
            return None

    # --- Main execution block of get_all_taskbar_info ---
    try:
        primary_hwnd = win32gui.FindWindow("Shell_TrayWnd", None)
        if primary_hwnd:
            taskbar_info = process_taskbar(primary_hwnd)
            if taskbar_info:
                taskbars.append(taskbar_info)

        def enum_callback(hwnd: int, _: Any) -> bool:
            if hwnd != primary_hwnd:
                taskbar_info = process_taskbar(hwnd)
                if taskbar_info:
                    taskbars.append(taskbar_info)
            return True

        win32gui.EnumWindows(enum_callback, None)
    except Exception as e:
        logger.error(f"Failed during taskbar enumeration: {e}", exc_info=True)

    if not taskbars:
        logger.warning("No taskbars found. Returning fallback.")
        return [TaskbarInfo.create_primary_fallback_taskbar_info()]

    return taskbars


def get_taskbar_info(preferred_screen_name: Optional[str] = None) -> TaskbarInfo:
    """
    Retrieves the taskbar to attach the widget to.

    By default returns the primary taskbar. If `preferred_screen_name` is
    given and a secondary taskbar exists on that screen, returns *that*
    taskbar instead — this is the implementation hook for the user-facing
    "Preferred Monitor" setting (#72).

    If the preferred screen is no longer present (monitor disconnected,
    settings imported from a different machine, etc.), gracefully falls
    back to the primary taskbar and logs the fallback at INFO so users
    can see why their preference wasn't honored.

    Args:
        preferred_screen_name: Optional QScreen.name() (e.g. "\\\\.\\DISPLAY2").

    Returns:
        TaskbarInfo for the preferred screen if found, else primary, else fallback.
    """
    try:
        all_taskbars = get_all_taskbar_info()

        if preferred_screen_name:
            for tb in all_taskbars:
                screen = tb.get_screen()
                if screen is not None and screen.name() == preferred_screen_name:
                    logger.debug(
                        "Preferred taskbar selected for screen '%s': HWND=%s",
                        preferred_screen_name, tb.hwnd,
                    )
                    return tb
            logger.info(
                "Preferred monitor '%s' not found among %d taskbars; falling back to primary.",
                preferred_screen_name, len(all_taskbars),
            )

        primary_taskbar = next((tb for tb in all_taskbars if tb.is_primary), all_taskbars[0])
        logger.debug("Primary taskbar selected: HWND=%s (Is fallback: %s)", primary_taskbar.hwnd, primary_taskbar.hwnd == 0)
        return primary_taskbar
    except Exception as e:
        logger.error("Error selecting taskbar info: %s. Returning fallback.", e, exc_info=True)
        try:
            return TaskbarInfo.create_primary_fallback_taskbar_info()
        except RuntimeError:
            raise


def get_taskbar_height() -> int:
    """
    Gets the logical height of the primary taskbar.

    Returns:
        int: Height in logical pixels. Returns default if detection fails.
    """
    try:
        taskbar_info = get_taskbar_info()
        if taskbar_info.hwnd == 0 and taskbar_info.height <= 0:
            logger.warning("Using default taskbar height as detection failed.")
            return constants.taskbar.taskbar.DEFAULT_HEIGHT
        return taskbar_info.height
    except Exception as e:
        logger.error("Error getting taskbar height: %s. Returning default.", e)
        return constants.taskbar.taskbar.DEFAULT_HEIGHT
 
          

def is_taskbar_visible(taskbar_info: Optional[TaskbarInfo]) -> bool:
    """
    Checks if the taskbar is in a visible state based on its own properties.
    """
    if not taskbar_info:
        return False
    
    # If the handle is 0, it means we are using a fallback TaskbarInfo (e.g. detection failed).
    # In this case, we default to TRUE (visible) to prevent the widget from disappearing
    # just because the API is flaky.
    if taskbar_info.hwnd == 0:
        return True

    if not win32gui.IsWindow(taskbar_info.hwnd):
        return False

    try:
        # CHECK 1: Is the window itself programmatically visible?
        if not win32gui.IsWindowVisible(taskbar_info.hwnd):
            return False

        # CHECK 2: Is it an auto-hiding taskbar that is currently hidden?
        abd = APPBARDATA()
        abd.cbSize = ctypes.sizeof(abd)
        abd.hWnd = taskbar_info.hwnd
        state_flags = windll.shell32.SHAppBarMessage(constants.shell.api.ABM_GETSTATE, byref(abd))
        auto_hide_enabled = bool(state_flags & constants.shell.api.ABS_AUTOHIDE)

        if auto_hide_enabled:
            screen = taskbar_info.get_screen()
            if not screen: return False

            screen_geo = screen.geometry()
            dpi = taskbar_info.dpi_scale
            screen_rect_phys = (
                int(screen_geo.left() * dpi), int(screen_geo.top() * dpi),
                int(screen_geo.right() * dpi) + 1, int(screen_geo.bottom() * dpi) + 1
            )
            tb_rect_phys = taskbar_info.rect
            edge = taskbar_info.get_edge_position()
            
            tolerance = constants.taskbar.taskbar.AUTOHIDE_TOLERANCE
            if edge == constants.taskbar.edge.BOTTOM and tb_rect_phys[1] >= screen_rect_phys[3] - tolerance: return False
            if edge == constants.taskbar.edge.TOP and tb_rect_phys[3] <= screen_rect_phys[1] + tolerance: return False
            if edge == constants.taskbar.edge.LEFT and tb_rect_phys[2] <= screen_rect_phys[0] + tolerance: return False
            if edge == constants.taskbar.edge.RIGHT and tb_rect_phys[0] >= screen_rect_phys[2] - tolerance: return False

        return True

    except Exception as e:
        logger.error(f"Error checking taskbar visibility for HWND={taskbar_info.hwnd}: {e}", exc_info=True)
        return False


def is_taskbar_obstructed(taskbar_info: Optional[TaskbarInfo], hwnd_to_check: int) -> bool:
    """
    Checks if the taskbar is obstructed by a specific window.
    
    The goal is simple: widget should be visible whenever the taskbar is visible.
    Only TRUE fullscreen windows (covering the entire monitor) should hide the widget.
    """
    try:
        if not hwnd_to_check or not win32gui.IsWindow(hwnd_to_check) or not taskbar_info or not taskbar_info.hwnd:
            return False

        # Ignore our own windows (e.g., context menu popups)
        own_pid = os.getpid()
        _, check_pid = win32process.GetWindowThreadProcessId(hwnd_to_check)
        if own_pid == check_pid:
            return False

        # Ignore desktop and shell windows
        class_name = win32gui.GetClassName(hwnd_to_check)
        if class_name in ("Progman", "WorkerW", "Shell_TrayWnd", "Shell_SecondaryTrayWnd"):
            return False

        # Ignore explorer.exe (File Explorer, desktop, etc.)
        process_name = get_process_name_from_hwnd(hwnd_to_check)
        if process_name == "explorer.exe":
            return False

        # Check if window is on the same monitor as the taskbar
        try:
            fg_monitor = win32api.MonitorFromWindow(hwnd_to_check, MONITOR_DEFAULTTONEAREST)
            tb_monitor = win32api.MonitorFromWindow(taskbar_info.hwnd, MONITOR_DEFAULTTONEAREST)
            if fg_monitor != tb_monitor:
                return False

            window_rect = win32gui.GetWindowRect(hwnd_to_check)
            monitor_info = win32api.GetMonitorInfo(fg_monitor)
            monitor_rect = monitor_info.get('Monitor')
            if not monitor_rect:
                return False
        except win32gui.error:
            return False

        # ONLY obstruction: True fullscreen (window covers ENTIRE monitor)
        # This catches fullscreen games, F11 browser mode, fullscreen videos, etc.
        if window_rect == monitor_rect:
            return True

        # All other cases: NOT an obstruction (maximized apps, snapped windows, etc.)
        return False

    except Exception as e:
        logger.error(f"Unexpected error in is_taskbar_obstructed: {e}", exc_info=True)
        return False


def is_small_taskbar(taskbar_info: Optional[TaskbarInfo]) -> bool:
    """
    Checks if the taskbar is using the 'small buttons' mode by checking its logical height.
    """
    if not taskbar_info:
        return False
    return 0 < taskbar_info.height <= constants.layout.SMALL_TASKBAR_HEIGHT_THRESHOLD

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/widget_renderer.py
# ═════════════════════════════════════════════════════════════════════════

"""
Widget rendering utilities for NetSpeedTray.

Handles drawing of network speeds and an optional mini graph for NetworkSpeedWidget, using
a configurable RenderConfig derived from the main application configuration. This renderer
supports multiple layouts (e.g., vertical, horizontal) to adapt to different UI constraints.
"""

import logging
import math
from typing import Any, Dict, List, Optional, Tuple, TYPE_CHECKING
from dataclasses import dataclass, field

# [merged] from netspeedtray.core.widget_state import SpeedDataSnapshot, AggregatedSpeedData
# [merged] from netspeedtray.utils.helpers import format_speed, calculate_monotone_cubic_interpolation
from PyQt6.QtGui import QPainter, QColor, QFont, QFontMetrics, QPen, QPainterPath
from PyQt6.QtCore import Qt, QPointF, QRect
# [merged] from netspeedtray import constants

logger = logging.getLogger("NetSpeedTray.WidgetRenderer")


@dataclass
class RenderConfig:
    """A data class holding a snapshot of all configuration relevant to rendering."""
    # ... (existing fields) ...
    color_coding: bool
    graph_enabled: bool
    high_speed_threshold: float
    low_speed_threshold: float
    arrow_width: int
    font_family: str
    font_size: int
    font_weight: int
    default_color: str
    high_speed_color: str
    low_speed_color: str
    background_color: str = field(default_factory=lambda: constants.config.defaults.DEFAULT_BACKGROUND_COLOR)
    background_opacity: float = field(default_factory=lambda: constants.config.defaults.DEFAULT_BACKGROUND_OPACITY / 100.0)
    graph_opacity: float = field(default_factory=lambda: constants.config.defaults.DEFAULT_GRAPH_OPACITY / 100.0)
    speed_display_mode: str = constants.config.defaults.DEFAULT_SPEED_DISPLAY_MODE
    decimal_places: int = constants.config.defaults.DEFAULT_DECIMAL_PLACES
    text_alignment: str = constants.config.defaults.DEFAULT_TEXT_ALIGNMENT
    force_decimals: bool = False
    unit_type: str = constants.config.defaults.DEFAULT_UNIT_TYPE
    swap_upload_download: bool = constants.config.defaults.DEFAULT_SWAP_UPLOAD_DOWNLOAD
    hide_arrows: bool = constants.config.defaults.DEFAULT_HIDE_ARROWS
    hide_unit_suffix: bool = constants.config.defaults.DEFAULT_HIDE_UNIT_SUFFIX
    short_unit_labels: bool = constants.config.defaults.DEFAULT_SHORT_UNIT_LABELS
    max_samples: int = 1800 # Default 30 mins * 60s
    use_separate_arrow_font: bool = False
    arrow_font_family: str = constants.config.defaults.DEFAULT_FONT_FAMILY
    arrow_font_size: int = 9
    arrow_font_weight: int = constants.fonts.WEIGHT_DEMIBOLD
    
    # New: Hardware Monitoring Toggles
    monitor_cpu_enabled: bool = False
    monitor_gpu_enabled: bool = False
    monitor_ram_enabled: bool = False
    monitor_vram_enabled: bool = False
    stack_hardware_stats: bool = False
    hardware_label_style: str = "icons_colored"
    widget_display_mode: str = "network_only"
    widget_display_order: List[str] = field(default_factory=lambda: ["network", "cpu", "gpu"])
    show_hardware_temps: bool = False
    show_hardware_power: bool = False


    @classmethod
    def from_dict(cls, config: Dict[str, Any]) -> 'RenderConfig':
        """Creates a RenderConfig instance from a standard application config dictionary."""
        try:
            opacity_raw = config.get('graph_opacity', constants.config.defaults.DEFAULT_GRAPH_OPACITY)
            opacity = float(opacity_raw) / 100.0 if opacity_raw is not None else (constants.config.defaults.DEFAULT_GRAPH_OPACITY / 100.0)
            
            hist_mins = int(config.get('history_minutes', constants.config.defaults.DEFAULT_HISTORY_MINUTES))
            rate = float(config.get('update_rate', constants.config.defaults.DEFAULT_UPDATE_RATE))
            if rate <= 0: rate = 1.0
            max_samples = int((hist_mins * 60) / rate)

            weight_raw = config.get('font_weight', constants.fonts.WEIGHT_DEMIBOLD)
            if isinstance(weight_raw, str):
                weight_val = {
                    "normal": constants.fonts.WEIGHT_NORMAL, 
                    "bold": constants.fonts.WEIGHT_BOLD
                }.get(weight_raw.lower(), constants.fonts.WEIGHT_NORMAL)
            else:
                try: weight_val = int(weight_raw)
                except: weight_val = constants.fonts.WEIGHT_DEMIBOLD

            return cls(
                color_coding=bool(config.get('color_coding', constants.config.defaults.DEFAULT_COLOR_CODING)),
                graph_enabled=bool(config.get('graph_enabled', constants.config.defaults.DEFAULT_GRAPH_ENABLED)),
                high_speed_threshold=float(config.get('high_speed_threshold', constants.config.defaults.DEFAULT_HIGH_SPEED_THRESHOLD)),
                low_speed_threshold=float(config.get('low_speed_threshold', constants.config.defaults.DEFAULT_LOW_SPEED_THRESHOLD)),
                arrow_width=constants.renderer.DEFAULT_ARROW_WIDTH,
                font_family=str(config.get('font_family', constants.config.defaults.DEFAULT_FONT_FAMILY)),
                font_size=int(config.get('font_size', constants.config.defaults.DEFAULT_FONT_SIZE)),
                font_weight=weight_val,
                default_color=str(config.get('default_color', constants.config.defaults.DEFAULT_COLOR)),
                high_speed_color=str(config.get('high_speed_color', constants.config.defaults.DEFAULT_HIGH_SPEED_COLOR)),
                low_speed_color=str(config.get('low_speed_color', constants.config.defaults.DEFAULT_LOW_SPEED_COLOR)),
                background_color=str(config.get('background_color', constants.config.defaults.DEFAULT_BACKGROUND_COLOR)),
                background_opacity=max(0.0, min(1.0, float(config.get('background_opacity', constants.config.defaults.DEFAULT_BACKGROUND_OPACITY)) / 100.0)),
                graph_opacity=max(0.0, min(1.0, opacity)),
                speed_display_mode=str(config.get('speed_display_mode', constants.config.defaults.DEFAULT_SPEED_DISPLAY_MODE)),
                decimal_places=int(config.get('decimal_places', constants.config.defaults.DEFAULT_DECIMAL_PLACES)),
                text_alignment=str(config.get('text_alignment', constants.config.defaults.DEFAULT_TEXT_ALIGNMENT)),
                force_decimals=bool(config.get('force_decimals', constants.config.defaults.DEFAULT_FORCE_DECIMALS)),
                unit_type=str(config.get('unit_type', constants.config.defaults.DEFAULT_UNIT_TYPE)),
                swap_upload_download=bool(config.get('swap_upload_download', constants.config.defaults.DEFAULT_SWAP_UPLOAD_DOWNLOAD)),
                hide_arrows=bool(config.get('hide_arrows', constants.config.defaults.DEFAULT_HIDE_ARROWS)),
                hide_unit_suffix=bool(config.get('hide_unit_suffix', constants.config.defaults.DEFAULT_HIDE_UNIT_SUFFIX)),
                hardware_label_style=str(config.get('hardware_label_style', 'icons_colored')),
                short_unit_labels=bool(config.get('short_unit_labels', constants.config.defaults.DEFAULT_SHORT_UNIT_LABELS)),
                max_samples=max_samples,
                use_separate_arrow_font=bool(config.get('use_separate_arrow_font', False)),
                arrow_font_family=str(config.get('arrow_font_family', constants.config.defaults.DEFAULT_FONT_FAMILY)),
                arrow_font_size=int(config.get('arrow_font_size', constants.config.defaults.DEFAULT_FONT_SIZE)),
                arrow_font_weight=int(config.get('arrow_font_weight', constants.fonts.WEIGHT_DEMIBOLD)),
                
                # New
                monitor_cpu_enabled=bool(config.get('monitor_cpu_enabled', False)),
                monitor_gpu_enabled=bool(config.get('monitor_gpu_enabled', False)),
                monitor_ram_enabled=bool(config.get('monitor_ram_enabled', False)),
                monitor_vram_enabled=bool(config.get('monitor_vram_enabled', False)),
                stack_hardware_stats=bool(config.get('stack_hardware_stats', False)),
                widget_display_mode=str(config.get('widget_display_mode', 'network_only')),
                widget_display_order=list(config.get('widget_display_order', ["network", "cpu", "gpu"])),
                show_hardware_temps=bool(config.get('show_hardware_temps', False)),
                show_hardware_power=bool(config.get('show_hardware_power', False))
            )
        except Exception as e:
            logger.error("Failed to create RenderConfig: %s", e)
            raise ValueError(f"Invalid rendering config: {e}")


class WidgetRenderer:
    """
    Renders network speeds and optional mini graph for NetworkSpeedWidget.
    """
    def __init__(self, config: Dict[str, Any], i18n) -> None:
            """
            Initializes renderer with config, handling setup errors.
            """
            self.logger = logger
            self.i18n = i18n
            
            # Ensure config is a RenderConfig object if a dict is passed
            if isinstance(config, dict):
                self.config = RenderConfig.from_dict(config)
            else:
                self.config = config
                
            try:
                self.paused = False
                
                # Bounding rect for coordinates
                self._last_text_rect = QRect()
                
                # Mini graph state cache tracking
                self._last_widget_size = (0, 0)
                self._last_history_hash = 0
                self._cached_upload_points = []
                self._cached_download_points = []
                
                # Caching for high-frequency paint events
                self._cached_pens = {}
                self._cached_bg_color = None
                self._cached_bg_opacity = -1.0
                self._refresh_resource_cache()
                
                self.logger.debug("WidgetRenderer initialized.")
            except Exception as e:
                self.logger.error("Failed to initialize WidgetRenderer: %s", e)
                # Fail gracefully
                self.config = None
                self.font = QFont()
                self.metrics = QFontMetrics(self.font)
                raise RuntimeError("Renderer initialization failed") from e

    def _refresh_resource_cache(self) -> None:
        """Pre-calculates colors, fonts, and pens to avoid allocation in paint loop."""
        if not self.config:
            return
            
        self.default_color = QColor(self.config.default_color)
        self.high_color = QColor(self.config.high_speed_color)
        self.low_color = QColor(self.config.low_speed_color)
        
        weight = int(self.config.font_weight)
        self.font = QFont(self.config.font_family, self.config.font_size, weight)
        self.metrics = QFontMetrics(self.font)
        
        if self.config.use_separate_arrow_font:
            self.arrow_font = QFont(self.config.arrow_font_family, self.config.arrow_font_size, int(self.config.arrow_font_weight))
        else:
            self.arrow_font = self.font
        self.arrow_metrics = QFontMetrics(self.arrow_font)
        
        # Pre-cache pens
        self._cached_pens = {
            'default': QPen(self.default_color),
            'high': QPen(self.high_color),
            'low': QPen(self.low_color),
            'cpu': QPen(QColor(constants.renderer.CPU_LINE_COLOR)),
            'gpu': QPen(QColor(constants.renderer.GPU_LINE_COLOR))
        }


    def _draw_error(self, painter: QPainter, rect: QRect, message: str) -> None:
        """Draws an error message on the widget."""
        painter.save()
        painter.fillRect(rect, QColor(150, 0, 0, 200))
        painter.setPen(Qt.GlobalColor.white)
        # Use simple fallback if config failed
        base_size = self.config.font_size if self.config else 9
        error_font = QFont(self.font)
        error_font.setPointSize(max(6, base_size - 2))
        painter.setFont(error_font)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, message)
        painter.restore()


    def draw_background(self, painter: QPainter, rect: QRect, config: RenderConfig) -> None:
        """Draws the widget background. Ensures at least minimal opacity for hit testing."""
        # Check if we need to refresh cache (if config values moved)
        if (self._cached_bg_color is None or 
            self._cached_bg_opacity != config.background_opacity or
            self.config.background_color != config.background_color):
            
            self._cached_bg_color = QColor(config.background_color)
            self._cached_bg_opacity = config.background_opacity
            # Ensure minimum opacity for hit-testing
            min_alpha = 1.0 / 255.0
            self._cached_bg_color.setAlphaF(max(config.background_opacity, min_alpha))
            
        painter.fillRect(rect, self._cached_bg_color)

    def draw_network_speeds(self, painter: QPainter, upload: float, download: float, width: int, height: int, config: RenderConfig, layout_mode: str = 'vertical', x_offset: int = 0, fixed_width: Optional[int] = None) -> None:
        """Draws current upload and download speeds."""
        try:
            # Format speeds
            up_val, up_unit = format_speed(
                upload, self.i18n, force_mega_unit=(config.speed_display_mode == "always_mbps"),
                decimal_places=config.decimal_places, unit_type=config.unit_type,
                short_labels=config.short_unit_labels, split_unit=True
            )
            dw_val, dw_unit = format_speed(
                download, self.i18n, force_mega_unit=(config.speed_display_mode == "always_mbps"),
                decimal_places=config.decimal_places, unit_type=config.unit_type,
                short_labels=config.short_unit_labels, split_unit=True
            )

            painter.setFont(self.font)
            line_height = self.metrics.height()
            ascent = self.metrics.ascent()
            
            # --- FIXED/DYNAMIC WIDTH CALCULATIONS ---
            # We want units to stay put for 3 digits, but move for 4.
# [merged]             from netspeedtray.utils.helpers import get_reference_value_string
            
            # 1. Base 3-digit width for alignment stability
            # We use a 3-digit ref string to pin the "normal" unit position
            ref_str_3 = get_reference_value_string(False, config.decimal_places, config.unit_type, min_digits=3)
            base_number_width = self.metrics.horizontalAdvance(ref_str_3)
            
            # 2. Actual max width of currently displayed values
            actual_up_width = self.metrics.horizontalAdvance(up_val)
            actual_dw_width = self.metrics.horizontalAdvance(dw_val)
            actual_max_width = max(actual_up_width, actual_dw_width)
            
            # The area width follows the baseline, but expands if actual values are wider (4 digits)
            number_area_width = max(base_number_width, actual_max_width)

            # 3. Arrow Width (use max of UP/DW arrows)
            arrow_up = self.i18n.UPLOAD_ARROW
            arrow_dw = self.i18n.DOWNLOAD_ARROW
            max_arrow_width = max(
                self.arrow_metrics.horizontalAdvance(arrow_up),
                self.arrow_metrics.horizontalAdvance(arrow_dw)
            ) if not config.hide_arrows else 0
            
            # Constants for gaps
            arrow_gap = constants.renderer.ARROW_NUMBER_GAP if not config.hide_arrows else 0
            unit_gap = constants.renderer.VALUE_UNIT_GAP if not config.hide_unit_suffix else 0
            vertical_gap = 1
            margin = constants.renderer.TEXT_MARGIN
            
            # Fixed Offsets (Arrow and Number start are fixed)
            arrow_x = x_offset + margin
            number_x = arrow_x + max_arrow_width + arrow_gap
            
            # Unit offset is relative to the (potentially expanded) number area
            unit_x = number_x + number_area_width + unit_gap
            
            # Default Vertical Layout (Stack UP over DW)
            total_height = (line_height * 2) + vertical_gap
            top_y = int((height - total_height) / 2 + ascent)
            
            # Draw top line (upload by default, download when swapped)
            top_val, top_unit, top_is_upload = (dw_val, dw_unit, False) if config.swap_upload_download else (up_val, up_unit, True)
            self._draw_speed_line(painter, top_is_upload, top_val, top_unit, arrow_x, number_x, unit_x, top_y, config, number_area_width)

            # Draw bottom line (download by default, upload when swapped)
            dw_y = top_y + line_height + vertical_gap
            bot_val, bot_unit, bot_is_upload = (up_val, up_unit, True) if config.swap_upload_download else (dw_val, dw_unit, False)
            self._draw_speed_line(painter, bot_is_upload, bot_val, bot_unit, arrow_x, number_x, unit_x, dw_y, config, number_area_width)

            # Update bounding rect for context menu positioning
            max_unit_width = max(self.metrics.horizontalAdvance(up_unit), self.metrics.horizontalAdvance(dw_unit)) if not config.hide_unit_suffix else 0
            total_width = (unit_x - arrow_x) + max_unit_width
            self._last_text_rect = QRect(arrow_x, top_y, total_width, total_height)

        except Exception as e:
            self.logger.error("Failed to draw network speeds: %s", e)

    def _draw_speed_line(self, painter: QPainter, is_upload: bool, val: str, unit: str, arrow_x: int, number_x: int, unit_x: int, y: int, config: RenderConfig, number_area_width: int) -> None:
        """Unified helper to draw a single speed line (Arrow + Value + Unit) with stable alignment."""
        # Color coding
        if config.color_coding:
            try:
                # Parse back to float, respecting the locale decimal separator.
                # e.g. German "99,9" must become "99.9", not "999".
                decimal_sep = getattr(self.i18n, 'DECIMAL_SEPARATOR', '.')
                if decimal_sep == ',':
                    clean_val = val.replace(' ', '').replace(',', '.').strip()
                else:
                    clean_val = val.replace(',', '').replace(' ', '').strip()
                f_val = float(clean_val)
                if f_val >= config.high_speed_threshold: 
                    painter.setPen(self._cached_pens['high'])
                elif f_val <= config.low_speed_threshold: 
                    painter.setPen(self._cached_pens['low'])
                else: 
                    painter.setPen(self._cached_pens['default'])
            except:
                painter.setPen(self._cached_pens['default'])
        else:
            painter.setPen(self._cached_pens['default'])

        # 1. Draw Arrow
        if not config.hide_arrows:
            painter.setFont(self.arrow_font)
            arrow = self.i18n.UPLOAD_ARROW if is_upload else self.i18n.DOWNLOAD_ARROW
            painter.drawText(arrow_x, y, arrow)

        # 2. Draw Value (Right-aligned within fixed/expanded number area)
        painter.setFont(self.font)
        val_width = self.metrics.horizontalAdvance(val)
        aligned_number_x = number_x + (number_area_width - val_width)
        painter.drawText(int(aligned_number_x), y, val)
        
        # 3. Draw Unit
        if not config.hide_unit_suffix:
            painter.drawText(unit_x, y, unit)




    def draw_hardware_stats(self, painter: QPainter, cpu_usage: Optional[float], gpu_usage: Optional[float],
                           width: int, height: int, config: RenderConfig,
                           cpu_temp: Optional[float] = None, gpu_temp: Optional[float] = None,
                           ram_info: Optional[Tuple[float, float]] = None,
                           vram_info: Optional[Tuple[float, float]] = None,
                           layout_mode: str = 'vertical', x_offset: int = 0, fixed_width: Optional[int] = None,
                           cpu_power: Optional[float] = None, gpu_power: Optional[float] = None) -> None:
        """Draws CPU and/or GPU utilization statistics with optional temperature, power, and memory."""
        try:
            order = getattr(config, 'widget_display_order', ["network", "cpu", "gpu"])
            cpu_idx = order.index("cpu") if "cpu" in order else 999
            gpu_idx = order.index("gpu") if "gpu" in order else 999

            style = getattr(config, 'hardware_label_style', 'icons_colored')
            cpu_color = "#FFFFFF" if style == "icons_monochrome" else constants.renderer.CPU_LINE_COLOR
            gpu_color = "#FFFFFF" if style == "icons_monochrome" else constants.renderer.GPU_LINE_COLOR

            items = []
            if cpu_usage is not None:
                items.append((cpu_idx, ('CPU', cpu_usage, cpu_temp, ram_info, cpu_color, cpu_power)))
            if gpu_usage is not None:
                items.append((gpu_idx, ('GPU', gpu_usage, gpu_temp, vram_info, gpu_color, gpu_power)))

            items.sort(key=lambda x: x[0])
            enabled_stats = [x[1] for x in items]

            if not enabled_stats: return

            painter.setFont(self.font)

            line_height = self.metrics.height()
            ascent = self.metrics.ascent()
            total_height = line_height * len(enabled_stats)
            top_y = int((height - total_height) / 2 + ascent)

            margin = constants.renderer.TEXT_MARGIN
            current_x = x_offset + margin

            is_compact = getattr(config, 'widget_display_mode', 'network_only') == "compact_stack" or len(enabled_stats) > 1

            show_temps = getattr(config, "show_hardware_temps", False)
            show_power = getattr(config, "show_hardware_power", False)

            render_rows = []
            for (label, val, temp, mem_info, color_hex, power) in enabled_stats:
                main_text = f"{int(val)}%"

                # Unified parenthetical suffix: "(43°C, 7.8W)", "(43°C)", "(7.8W)", or "(N/A)"
                suffix = self._build_hw_suffix(temp, power, show_temps, show_power)
                if suffix:
                    main_text += f" {suffix}"

                mem_text = ""
                if mem_info and mem_info[0] is not None:
                    used, total = mem_info
                    mem_text = f"{used:.1f}/{total:.1f}G" if total and total > 0 else f"{used:.1f}G"

                if mem_text:
                    if is_compact:
                        main_text += f" | {mem_text}"
                        render_rows.append({'label': label, 'text': main_text, 'color': color_hex, 'draw_icon': True})
                    else:
                        render_rows.append({'label': label, 'text': main_text, 'color': color_hex, 'draw_icon': True})
                        render_rows.append({'label': label, 'text': mem_text, 'color': color_hex, 'draw_icon': False})
                else:
                    render_rows.append({'label': label, 'text': main_text, 'color': color_hex, 'draw_icon': True})
                    
            total_height = line_height * len(render_rows)
            top_y = int((height - total_height) / 2 + ascent)
            current_x = x_offset + margin
            
            style = getattr(config, 'hardware_label_style', 'icons_colored')
            for i, row in enumerate(render_rows):
                y_pos = top_y + (i * line_height)
                if row['draw_icon']:
                    if style == "text":
                        painter.setPen(QPen(QColor(row['color'])))
                        painter.drawText(current_x, y_pos, row['label'])
                        val_x = current_x + self.metrics.horizontalAdvance(row['label']) + 4
                    else:
                        self._draw_icon(painter, row['label'], current_x, y_pos, QColor(row['color']))
                        val_x = current_x + 14
                else:
                    val_x = current_x # Align with icon, no indent!
                
                painter.setPen(self.default_color)
                painter.drawText(val_x, y_pos, row['text'])
                
            # Update bounding rect for accurate spacing in side-by-side or grouped layout views
            max_text_width = max((14 if row['draw_icon'] else 0) + self.metrics.horizontalAdvance(row['text']) for row in render_rows)
            self._last_text_rect = QRect(x_offset, top_y, max_text_width + margin, total_height)

        except Exception as e:
            self.logger.error("Failed to draw hardware stats: %s", e)


    def _draw_icon(self, painter: QPainter, icon_type: str, x: int, y_ascent: int, color: Optional[QColor] = None) -> None:
        """Draws a tiny symbolic icon for CPU or GPU."""
        painter.save()

        # Icon box size
        size = 11
        rect = QRect(x, y_ascent - size + 1, size, size)
        
        draw_color = color if color else self.default_color
        pen = QPen(draw_color, 1)
        painter.setPen(pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        
        if icon_type == 'CPU':
            # Microchip with visible legs extending from PCB edge
            for dx in [3, 5, 7]:
                painter.drawLine(rect.left() + dx, rect.top(), rect.left() + dx, rect.top() + 1)
                painter.drawLine(rect.left() + dx, rect.bottom() - 1, rect.left() + dx, rect.bottom())
            for dy in [3, 5, 7]:
                painter.drawLine(rect.left(), rect.top() + dy, rect.left() + 1, rect.top() + dy)
                painter.drawLine(rect.right() - 1, rect.top() + dy, rect.right(), rect.top() + dy)

            # Draw PCB package (Outer outline)
            painter.drawRect(rect)
                
            # Draw Integrated Heatspreader (Inner filled package)
            ihs_rect = rect.adjusted(2, 2, -2, -2)
            painter.setBrush(painter.pen().color())
            painter.drawRect(ihs_rect) # Solid-filled IHS
            painter.setBrush(Qt.BrushStyle.NoBrush)
            
            # Silicon Die Core (Inner dark center)
            core_rect = rect.adjusted(4, 4, -4, -4) 
            painter.fillRect(core_rect, QColor("#121212")) 

        elif icon_type == 'GPU':
            # Graphics card with 'G' and Fan
            card_rect = rect.adjusted(0, 3, 0, -1)
            painter.drawRect(card_rect)
            # Bracket on left
            painter.drawLine(rect.left(), rect.top(), rect.left(), rect.bottom())
            # Fan circle
            fan_size = 5
            fan_rect = QRect(rect.center().x() - 1, rect.center().y() + 1, fan_size, fan_size)
            painter.drawEllipse(fan_rect.adjusted(-2, -1, -2, -1))
            
            # Tiny 'G'
            small_font = QFont(self.font.family(), 6)
            painter.setFont(small_font)
            painter.drawText(card_rect, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, "G")
            
        painter.restore()


    def _build_hw_suffix(self, temp: Optional[float], power: Optional[float],
                        show_temps: bool, show_power: bool) -> str:
        """Builds a parenthetical suffix string from available hardware extras.

        Examples: "(43°C, 7.8W)", "(43°C)", "(7.8W)", "(N/A)", or "" if nothing enabled.
        """
        if not show_temps and not show_power:
            return ""

        parts = []
        has_any_data = False

        if show_temps:
            try:
                temp_ok = temp is not None and math.isfinite(float(temp))
            except Exception:
                temp_ok = False
            if temp_ok:
                parts.append(f"{int(float(temp))}°C")
                has_any_data = True
            else:
                parts.append(None)  # placeholder — will be replaced with N/A if nothing else has data

        if show_power:
            try:
                power_ok = power is not None and math.isfinite(float(power))
            except Exception:
                power_ok = False
            if power_ok:
                parts.append(f"{float(power):.1f}W")
                has_any_data = True
            else:
                parts.append(None)

        if not has_any_data:
            return f"({self.i18n.DEFAULT_TEXT})"

        # Filter out None placeholders (partial data is fine — just show what we have)
        valid_parts = [p for p in parts if p is not None]
        return f"({', '.join(valid_parts)})"

    def draw_mini_graph(self, painter: QPainter, width: int, height: int, config: RenderConfig,
                        history: List[Any], layout_mode: str = 'vertical', 
                        is_hardware: bool = False, hardware_color: str = "#FFFFFF") -> None:
        """Draws a mini graph of history (speed or hardware utilization)."""
        if not config.graph_enabled or len(history) < constants.renderer.MIN_GRAPH_POINTS:
            return

        try:
            side_margin = constants.renderer.GRAPH_LEFT_PADDING
            top_margin = constants.renderer.GRAPH_MARGIN
            bottom_margin = constants.renderer.GRAPH_BOTTOM_PADDING
            
            graph_rect = QRect(side_margin, top_margin, width - (side_margin * 2), height - (top_margin + bottom_margin))
            if graph_rect.width() <= 0 or graph_rect.height() <= 0: return

            # Hash check for caching
            current_hash = hash((tuple(history), is_hardware))

            if self._last_widget_size != (width, height) or self._last_history_hash != current_hash:
                num_points = len(history)
                
                if is_hardware:
# [merged]                     from netspeedtray.core.widget_state import HardwareStatSnapshot
                    # Hardware is 0-100%
                    max_y = 100.0
                else:
                    # Speed history
                    max_speed_val = max(
                        max(d.upload for d in history),
                        max(d.download for d in history)
                    ) if history else 0
                    
                    if len(history) > 10:
                        all_speeds = [d.upload for d in history] + [d.download for d in history]
                        all_speeds_sorted = sorted(all_speeds)
                        percentile_95 = all_speeds_sorted[int(len(all_speeds_sorted) * 0.95)]
                        if percentile_95 > 0 and max_speed_val > percentile_95 * 3.0:
                            max_speed_val = percentile_95

                    padded_max_speed = max_speed_val * constants.renderer.GRAPH_Y_AXIS_PADDING_FACTOR
                    max_y = max(padded_max_speed, constants.renderer.MIN_Y_SCALE)
                
                num_points = len(history)
                step_x = graph_rect.width() / (num_points - 1) if num_points > 1 else graph_rect.width()
                right_edge = float(graph_rect.right())
                base_y = float(graph_rect.bottom())
                h = float(graph_rect.height())

                raw_x = [right_edge - (num_points - 1 - i) * step_x for i in range(num_points)]
                
                def make_smooth_polyline(accessor):
                    raw_y = [accessor(d) for d in history]
                    cx, cy = calculate_monotone_cubic_interpolation(raw_x, raw_y, density=5)
                    points = [QPointF(x, base_y - (max(0, y) / max_y) * h) for x, y in zip(cx, cy)]
                    return points

                if is_hardware:
                    self._cached_upload_points = make_smooth_polyline(lambda d: d.value)
                    self._cached_download_points = []
                else:
                    self._cached_upload_points = make_smooth_polyline(lambda d: d.upload)
                    self._cached_download_points = make_smooth_polyline(lambda d: d.download)

                self._last_widget_size = (width, height)
                self._last_history_hash = current_hash

            painter.save()
            painter.setOpacity(config.graph_opacity)
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_Plus)

            from PyQt6.QtGui import QLinearGradient, QBrush, QPolygonF

            def draw_area(points, color_hex):
                if not points: return
                poly_points = [QPointF(points[0].x(), float(graph_rect.bottom()))]
                poly_points.extend(points)
                poly_points.append(QPointF(points[-1].x(), float(graph_rect.bottom())))
                
                grad = QLinearGradient(0, graph_rect.top(), 0, graph_rect.bottom())
                c = QColor(color_hex)
                c.setAlpha(120)
                grad.setColorAt(0.0, c)
                c.setAlpha(0)
                grad.setColorAt(1.0, c)
                
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QBrush(grad))
                painter.drawPolygon(QPolygonF(poly_points))

            if is_hardware:
                draw_area(self._cached_upload_points, hardware_color)
            else:
                draw_area(self._cached_upload_points, constants.graph.UPLOAD_LINE_COLOR)
                draw_area(self._cached_download_points, constants.graph.DOWNLOAD_LINE_COLOR)
            
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceOver)
            stroke_width = 1.5 

            if is_hardware:
                hw_pen = QPen(QColor(hardware_color), stroke_width)
                hw_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
                painter.setPen(hw_pen)
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawPolyline(self._cached_upload_points)
            else:
                upload_pen = QPen(QColor(constants.graph.UPLOAD_LINE_COLOR), stroke_width)
                upload_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
                painter.setPen(upload_pen)
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawPolyline(self._cached_upload_points)

                download_pen = QPen(QColor(constants.graph.DOWNLOAD_LINE_COLOR), stroke_width)
                download_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
                painter.setPen(download_pen)
                painter.drawPolyline(self._cached_download_points)

            painter.restore()
        except Exception as e:
            self.logger.error("Failed to draw mini graph: %s", e)


    def update_config(self, config_dict: Dict[str, Any]) -> None:
        """Updates rendering configuration."""
        try:
            self.config = RenderConfig.from_dict(config_dict)
            self.default_color = QColor(self.config.default_color)
            self.high_color = QColor(self.config.high_speed_color)
            self.low_color = QColor(self.config.low_speed_color)
            self.font = QFont(self.config.font_family, self.config.font_size, self.config.font_weight)
            self.metrics = QFontMetrics(self.font)
            
            # Update Arrow Font
            if self.config.use_separate_arrow_font:
                self.arrow_font = QFont(self.config.arrow_font_family, self.config.arrow_font_size, int(self.config.arrow_font_weight))
            else:
                self.arrow_font = self.font
            self.arrow_metrics = QFontMetrics(self.arrow_font)

            self._cached_upload_points = []
            self._cached_download_points = []
            self._last_history_hash = 0
            self.logger.debug("Renderer config updated.")
        except Exception as e:
            self.logger.error("Failed to update config: %s", e)


    def get_last_text_rect(self) -> QRect:
        """Returns last text bounding rect."""
        return self._last_text_rect


    def pause(self) -> None:
        """Pauses graph updates."""
        self.paused = True
        self.logger.debug("Renderer paused.")


    def resume(self) -> None:
        """Resumes graph updates."""
        self.paused = False
        self.logger.debug("Renderer resumed.")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/visibility_manager.py
# ═════════════════════════════════════════════════════════════════════════

# In src/netspeedtray/utils/visibility_manager.py

import logging
from typing import TYPE_CHECKING, Set

import win32gui
from PyQt6.QtCore import QObject, pyqtSignal, QTimer

# [merged] from netspeedtray.utils.taskbar_utils import (
    get_process_name_from_hwnd, get_taskbar_info, is_taskbar_obstructed,
    is_taskbar_visible
)
# [merged] from netspeedtray.utils.win_event_hook import (
    EVENT_SYSTEM_FOREGROUND,
    EVENT_SYSTEM_MOVESIZEEND,
    WinEventHook,
)

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged] 
logger = logging.getLogger("NetSpeedTray.VisibilityManager")

WATCHED_PROCESSES: Set[str] = {
    "vlc.exe", "mpc-hc64.exe", "chrome.exe", "firefox.exe",
    "msedge.exe", "brave.exe", "opera.exe"
}
SLOW_INTERVAL = 1000
FAST_INTERVAL = 200


class VisibilityManager(QObject):
    """
    Manages widget visibility using a single, stateful refresh mechanism
    driven by both system events and a dynamic-interval timer.
    """
    visibility_should_change = pyqtSignal(bool)


    def __init__(self, widget: "NetworkSpeedWidget", parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._widget = widget
        self._foreground_hook = WinEventHook(EVENT_SYSTEM_FOREGROUND)
        self._movesize_hook = WinEventHook(EVENT_SYSTEM_MOVESIZEEND)
        self._watcher_timer = QTimer(self)
        self._last_known_visibility: bool = True

        self._connect_signals()
        self.start()
        logger.debug("VisibilityManager initialized with dynamic timer logic.")


    def _connect_signals(self) -> None:
        self._foreground_hook.event_triggered.connect(self._handle_system_event)
        self._movesize_hook.event_triggered.connect(self._handle_system_event)
        self._watcher_timer.timeout.connect(self.refresh_visibility)


    def _handle_system_event(self, hwnd: int) -> None:
        process_name = get_process_name_from_hwnd(hwnd)
        target_interval = FAST_INTERVAL if process_name and process_name in WATCHED_PROCESSES else SLOW_INTERVAL

        if self._watcher_timer.interval() != target_interval:
            self._watcher_timer.setInterval(target_interval)
            logger.debug(f"Focus changed. Switched to {'FAST' if target_interval == FAST_INTERVAL else 'SLOW'} polling.")
        
        self.refresh_visibility()


    def refresh_visibility(self) -> None:
        """
        The single, authoritative function that determines if the widget
        should be visible. It is "flicker-proof" as it only emits a signal
        if the required state has actually changed.
        """
        try:
            taskbar_info = get_taskbar_info()
            
            # Get the current foreground window handle to check against.
            hwnd = win32gui.GetForegroundWindow()
            
            # Call is_taskbar_obstructed with BOTH required arguments.
            should_be_visible = is_taskbar_visible(taskbar_info) and not is_taskbar_obstructed(taskbar_info, hwnd)

            # Only emit a signal if the state is different from what we last set.
            if should_be_visible != self._last_known_visibility:
                self._last_known_visibility = should_be_visible
                self.visibility_should_change.emit(should_be_visible)
        except Exception as e:
            logger.error(f"Error in refresh_visibility: {e}", exc_info=True)


    def start(self) -> None:
        self._watcher_timer.setInterval(SLOW_INTERVAL)
        self._watcher_timer.start()
        self._foreground_hook.start()
        self._movesize_hook.start()


    def stop(self) -> None:
        self._watcher_timer.stop()
        self._foreground_hook.stop()
        self._movesize_hook.stop()
        logger.debug("VisibilityManager stopped.")

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/config.py
# ═════════════════════════════════════════════════════════════════════════

"""
Configuration management for NetSpeedTray.

This module provides a robust ConfigManager for loading, validating, and saving application
settings to a JSON file. It ensures data integrity through atomic writes, default value
merging, and strict validation, preventing corrupted or invalid configurations from
affecting the application.
"""

import os
import json
import logging
import logging.handlers
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

# [merged] from netspeedtray.utils.helpers import get_app_data_path
# [merged] from netspeedtray.utils.styles import is_dark_mode
# [merged] from netspeedtray import constants


class ObfuscatingFormatter(logging.Formatter):
    """
    Logging formatter that redacts sensitive information from log records.

    Redacted patterns:
    - User paths (Windows backslash and forward-slash forms, case-insensitive)
    - IPv4 addresses
    - IPv6 addresses (full, compressed, link-local with zone IDs, IPv4-mapped)
    - Hostname / computer name
    - MAC addresses (colon and dash separated)
    - Windows network interface GUIDs

    All regexes are pre-compiled at construction time.
    """
    IPV4_REGEX = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")

    # IPv6 covering full, compressed (::), and link-local with zone IDs (%5).
    # Boundaries use negative lookarounds for hex chars and colons to avoid
    # partial matches in larger hex strings.
    IPV6_REGEX = re.compile(
        r"(?<![0-9A-Fa-f:])"
        r"(?:"
        r"(?:[0-9A-Fa-f]{1,4}:){7}[0-9A-Fa-f]{1,4}"                 # full form
        r"|"
        r"(?:[0-9A-Fa-f]{1,4}:){1,7}:"                              # trailing ::
        r"|"
        r":(?::[0-9A-Fa-f]{1,4}){1,7}"                              # leading ::
        r"|"
        r"(?:[0-9A-Fa-f]{1,4}:){1,6}(?::[0-9A-Fa-f]{1,4}){1,6}"     # middle ::
        r"|"
        r"::"                                                       # bare ::
        r")"
        r"(?:%[0-9A-Za-z_-]+)?"                                     # optional zone id
        r"(?![0-9A-Fa-f:])"
    )

    # MAC addresses: 6 groups of 2 hex chars separated by : or -.
    # Anchored by either end so we don't snip the middle of longer hex runs.
    MAC_REGEX = re.compile(r"\b[0-9A-Fa-f]{2}([:-])(?:[0-9A-Fa-f]{2}\1){4}[0-9A-Fa-f]{2}\b")

    # Windows network interface GUIDs: {12345678-1234-1234-1234-123456789012}
    GUID_REGEX = re.compile(
        r"\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}"
    )

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._path_regexes: List[re.Pattern] = []
        self._hostname_regex: Optional[re.Pattern] = None
        self._setup_paths()
        self._setup_hostname()

    def _setup_paths(self):
        import sys
        paths_to_obfuscate = set()
        potential_paths = []
        try: potential_paths.append(str(Path.home().resolve()))
        except Exception: pass
        try: potential_paths.append(str(Path(get_app_data_path()).resolve()))
        except Exception: pass
        try: potential_paths.append(str(Path(tempfile.gettempdir()).resolve()))
        except Exception: pass
        if not getattr(sys, 'frozen', False):
            try:
                project_root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
                potential_paths.append(project_root)
                python_exe_dir = os.path.dirname(os.path.abspath(sys.executable))
                potential_paths.append(python_exe_dir)
            except Exception: pass
        for path_str in potential_paths:
            if not path_str or len(path_str) <= 3: continue
            normalized_path = os.path.normcase(os.path.normpath(path_str))
            paths_to_obfuscate.add(normalized_path)
            # Also register the forward-slash form: pathlib.Path.__repr__
            # and many third-party error messages use C:/Users/... on Windows.
            paths_to_obfuscate.add(normalized_path.replace("\\", "/"))
        # Sort longest-first so AppData paths get matched before the user home prefix.
        sorted_paths = sorted(list(paths_to_obfuscate), key=len, reverse=True)
        self._path_regexes = [re.compile(re.escape(p), re.IGNORECASE) for p in sorted_paths]
        print(f"ObfuscatingFormatter initialized with {len(self._path_regexes)} path redaction patterns.", file=sys.stderr)

    def _setup_hostname(self):
        try:
            import socket
            hostname = socket.gethostname()
            if hostname and len(hostname) > 3:
                # Bound by non-word chars so we don't snip a substring of an
                # unrelated identifier.
                self._hostname_regex = re.compile(
                    r"\b" + re.escape(hostname) + r"\b", re.IGNORECASE
                )
        except Exception:
            self._hostname_regex = None

    def format(self, record: logging.LogRecord) -> str:
        formatted_message = super().format(record)
        sanitized_message = formatted_message
        # Order matters: paths first (most specific), then narrower patterns.
        for pattern in self._path_regexes:
            sanitized_message = pattern.sub("<REDACTED_PATH>", sanitized_message)
        # MAC and GUID before IPv6 — they contain hex/colons that could be
        # partially matched by the IPv6 regex if processed in the wrong order.
        sanitized_message = self.MAC_REGEX.sub("<REDACTED_MAC>", sanitized_message)
        sanitized_message = self.GUID_REGEX.sub("<REDACTED_GUID>", sanitized_message)
        sanitized_message = self.IPV4_REGEX.sub("<REDACTED_IP>", sanitized_message)
        sanitized_message = self.IPV6_REGEX.sub("<REDACTED_IP>", sanitized_message)
        if self._hostname_regex is not None:
            sanitized_message = self._hostname_regex.sub("<REDACTED_HOST>", sanitized_message)
        return sanitized_message


class ConfigError(Exception):
    """
    Custom exception for configuration-related errors.
    
    Raised when:
    - Configuration version strings are invalid or malformed
    - Configuration file I/O operations fail
    - Configuration migration encounters critical issues
    - Configuration data is corrupted or unrecoverable
    
    By raising ConfigError instead of silently failing, we ensure that
    configuration issues are caught early and logged explicitly, preventing
    silent data corruption or incompatibilities.
    """


class ConfigManager:
    """
    Manages loading, saving, and validation of NetSpeedTray's configuration.
    """
    BASE_DIR = Path(get_app_data_path())
    LOG_DIR = BASE_DIR


    def __init__(self, config_path: Optional[Union[str, Path]] = None) -> None:
        """
        Initializes the ConfigManager.
        """
        self.config_path = Path(config_path or self.BASE_DIR / constants.config.defaults.CONFIG_FILENAME)
        self.logger = logging.getLogger("NetSpeedTray.Config")
        self._last_config: Optional[Dict[str, Any]] = None


    def _migrate_config(self, config: Dict[str, Any]) -> Dict[str, Any]:
        """
        Migrates old configuration fields to the current schema.
        Handles both field renaming and version-based schema upgrades.
        
        Migration strategy:
        1. Extract the config version (defaults to "1.0" if missing)
        2. Validate version format (will raise ConfigError if invalid)
        3. Apply field migrations (support for renamed/removed fields)
        4. Apply version-based migrations if needed
        5. Update config_version to current schema version
        
        Args:
            config: Configuration dictionary to migrate
        
        Returns:
            Migrated configuration dictionary with current schema version
        
        Raises:
            ConfigError: If configuration version is invalid/corrupted (logs error and returns defaults)
        
        This ensures a smooth transition and preserves user settings when fields are renamed.
        """
        current_version = constants.config.defaults.CONFIG_SCHEMA_VERSION
        loaded_version = config.get("config_version", "1.0")  # Default to 1.0 for configs predating versioning
        
        if loaded_version != current_version:
            self.logger.info(f"Migrating config from version {loaded_version} to {current_version}")
        else:
            self.logger.debug(f"Config version {loaded_version} is up to date")
        
        # NEW: Validate version format before proceeding (prevent silent failures)
        try:
            self._version_less_than(loaded_version, current_version)
        except ConfigError as e:
            self.logger.error(f"Config corruption detected: {e}")
            self.logger.warning("Resetting config to defaults due to version corruption")
            return constants.config.defaults.DEFAULT_CONFIG.copy()
        
        # Field renaming / removal (legacy migrations)
        migration_map = {
            "monitoring_mode": "interface_mode",
            "tray_icon_offset": "tray_offset_x",
            "tray_offset": "tray_offset_x",
            "dynamic_update_rate": "dynamic_update_enabled",
            "color_coding_enabled": "color_coding",
            "history_duration": "history_minutes",
            "fixed_width_values": None # Explicitly drop removed field
        }

        migrated = config.copy()
        changes_made = False

        for old_key, new_key in migration_map.items():
            if old_key in migrated:
                val = migrated.pop(old_key)
                if new_key:
                    # Only move if the new key doesn't already exist or has a default-like value
                    if new_key not in migrated:
                        migrated[new_key] = val
                        self.logger.info(f"Migrated config field: '{old_key}' -> '{new_key}'")
                        changes_made = True
                else:
                    self.logger.debug(f"Dropped obsolete config field: '{old_key}'")
                    changes_made = True
        
        # Unit type migration (old short names to new explicit names)
        unit_migration = {
            "bytes": "bytes_binary",
            "bits": "bits_decimal"
        }
        current_unit = migrated.get("unit_type")
        if current_unit in unit_migration:
            migrated["unit_type"] = unit_migration[current_unit]
            self.logger.info(f"Migrated unit_type: '{current_unit}' -> '{migrated['unit_type']}'")
            changes_made = True
        
        # Version-based migrations (applied if loaded_version < target version)
        # Example structure for future versions:
        # if self._version_less_than(loaded_version, "2.0"):
        #     migrated = self._migrate_to_v2_0(migrated)
        #     changes_made = True
        
        # Update config_version to current
        if migrated.get("config_version") != current_version:
            migrated["config_version"] = current_version
            if not changes_made:
                self.logger.info(f"Updated config_version from {loaded_version} to {current_version}")
            else:
                self.logger.info(f"Updated config_version from {loaded_version} to {current_version} (with other migrations)")
            changes_made = True
        
        if changes_made and loaded_version != current_version:
            self.logger.info(f"Config migration completed. User should be notified of any breaking changes.")

        return migrated
    
    def _version_less_than(self, version_a: str, version_b: str) -> bool:
        """
        Compare two semantic versions. Returns True if version_a < version_b.
        
        Args:
            version_a: Version string (e.g., "1.0", "2.1")
            version_b: Version string to compare against
        
        Returns:
            True if version_a < version_b, False otherwise
        
        Raises:
            ConfigError: If either version string is invalid or malformed.
                Prevents silent failures that could skip critical migrations.
        
        Examples:
            _version_less_than("1.0", "2.0") → True
            _version_less_than("2.0", "1.0") → False
            _version_less_than("invalid", "1.0") → raises ConfigError
        """
        try:
            parts_a = tuple(map(int, version_a.split(".")))
            parts_b = tuple(map(int, version_b.split(".")))
            return parts_a < parts_b
        except (ValueError, AttributeError) as e:
            error_msg = f"Invalid version format: version_a={version_a}, version_b={version_b}"
            self.logger.error(error_msg)
            raise ConfigError(error_msg) from e


    @classmethod
    def get_log_file_path(cls) -> Path:
        """Returns the absolute path to the log file."""
        return cls.BASE_DIR / constants.logs.LOG_FILENAME


    @classmethod
    def setup_logging(cls, log_level: str = 'INFO') -> None:
        """
        Initializes logging with handlers for both a file and the console.
        """
        try:
            cls.ensure_directories()
            # Use the root logger to catch all logs in the process (including netspeedtray and NetSpeedTray)
            logger = logging.getLogger()
            # Set the root logger level to the most verbose level we will use.
            logger.setLevel(logging.DEBUG)
            logger.handlers.clear()

            # Create and configure the rotating file handler
            file_handler = logging.handlers.RotatingFileHandler(
                cls.get_log_file_path(),
                maxBytes=constants.logs.MAX_LOG_SIZE,
                backupCount=constants.logs.LOG_BACKUP_COUNT,
                encoding='utf-8'
            )
            file_handler.setLevel(constants.logs.FILE_LOG_LEVEL)

            file_formatter = ObfuscatingFormatter(
                constants.logs.LOG_FORMAT,
                datefmt=constants.logs.LOG_DATE_FORMAT
            )
            file_handler.setFormatter(file_formatter)
            logger.addHandler(file_handler)

            # Create and configure the console handler. Uses ObfuscatingFormatter
            # too so dev-mode console output never leaks paths/IPs accidentally
            # pasted into bug reports or screenshots.
            console_handler = logging.StreamHandler()
            console_handler.setLevel(constants.logs.CONSOLE_LOG_LEVEL)
            console_formatter = ObfuscatingFormatter('%(name)s - %(levelname)s - %(message)s')
            console_handler.setFormatter(console_formatter)
            logger.addHandler(console_handler)

            logger.debug("Logging initialized successfully.")
        except Exception as e:
            logging.basicConfig(level=logging.ERROR)
            logging.error("Failed to initialize file logging, falling back to basic console: %s", e)


    @classmethod
    def ensure_directories(cls) -> None:
        """Creates necessary application directories if they don't exist."""
        try:
            cls.BASE_DIR.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            raise ConfigError(f"Failed to create application directory at {cls.BASE_DIR}: {e}") from e


    def _validate_value(self, key: str, value: Any, rules: Dict[str, Any]) -> Any:
        """
        Validates a single value against its schema rules.
        Returns the valid value (sanitized/coerced) or the default if invalid.
        """
        default = rules["default"]
        
        # 1. Type Check
        expected_type = rules.get("type")
        if expected_type:
            # Handle Optional types (e.g. (int, type(None)))
            if not isinstance(value, expected_type):
                # Special case: float to int conversion if safe?
                # For now, strict type check as per schema.
                self.logger.warning(f"Invalid type for {key}: expected {expected_type}, got {type(value)}. Resetting to default.")
                return default

        # If value is None and allowed (via type), return it early unless default is not None?
        # If type allows None, and value is None, it is valid. 
        # Check specific constraints only if value is not None.
        if value is None:
            return value

        # 2. Choice Check
        choices = rules.get("choices")
        if choices:
            # Case-insensitive string match if applicable
            if isinstance(value, str) and isinstance(choices[0], str):
                 norm_value = value.lower()
                 # Find matching choice
                 for choice in choices:
                     if choice and choice.lower() == norm_value:
                         return choice
                 # If None is a valid choice
                 if None in choices and value is None: 
                     return None
                 
                 self.logger.warning(constants.config.messages.INVALID_CHOICE.format(key=key, value=value, default=default, choices=choices))
                 return default
            elif value not in choices:
                 self.logger.warning(constants.config.messages.INVALID_CHOICE.format(key=key, value=value, default=default, choices=choices))
                 return default

        # 3. Range Check (Min/Max)
        if isinstance(value, (int, float)):
            min_v = rules.get("min")
            max_v = rules.get("max")
            if min_v is not None and value < min_v:
                self.logger.warning(f"{key} {value} is below minimum {min_v}. Resetting to default.")
                return default # Or clamp? Previous logic reset to default or clamped? 
                               # _validate_numeric previously reset to default if out of range.
            if max_v is not None and value > max_v:
                self.logger.warning(f"{key} {value} is above maximum {max_v}. Resetting to default.")
                return default

        # 4. Regex Check
        regex = rules.get("regex")
        if regex and isinstance(value, str):
            if not re.fullmatch(regex, value):
                self.logger.warning(f"Invalid format for {key} ('{value}'). Resetting to default.")
                return default
        
        # 5. List Item Type Check
        item_type = rules.get("item_type")
        if item_type and isinstance(value, list):
            if not all(isinstance(i, item_type) for i in value):
                self.logger.warning(f"Invalid list items for {key}. Resetting to default.")
                return default

        return value

    def _validate_config(self, loaded_config: Dict[str, Any]) -> Dict[str, Any]:
        """
        Validates the configuration using the central VALIDATION_SCHEMA.
        """
        validated = {}
        schema = constants.config.defaults.VALIDATION_SCHEMA
        
        # Iterate over schema to ensure all expected keys are present and valid
        for key, rules in schema.items():
            loaded_value = loaded_config.get(key)
            
            # Use default if key missing
            if key not in loaded_config:
                validated[key] = rules["default"]
                continue
                
            validated[key] = self._validate_value(key, loaded_value, rules)

        # Handle specific cross-field logic (Business Rules)
        # Rule: high_speed_threshold must be strictly greater than low_speed_threshold.
        # Per-field schema validation already enforces each field's range, so we only
        # need to check the invariant between them. If invalid (swapped, equal, or
        # non-numeric), reset both to defaults so color coding works on every load.
        try:
            low = validated.get("low_speed_threshold")
            high = validated.get("high_speed_threshold")
            low_f = float(low) if low is not None else None
            high_f = float(high) if high is not None else None
            if low_f is None or high_f is None or not (low_f < high_f):
                self.logger.warning(
                    "Invalid speed thresholds (high=%s, low=%s): resetting both to defaults.",
                    high, low,
                )
                validated["high_speed_threshold"] = constants.config.defaults.DEFAULT_HIGH_SPEED_THRESHOLD
                validated["low_speed_threshold"] = constants.config.defaults.DEFAULT_LOW_SPEED_THRESHOLD
        except (TypeError, ValueError) as exc:
            self.logger.warning("Failed to evaluate threshold pair: %s. Resetting to defaults.", exc)
            validated["high_speed_threshold"] = constants.config.defaults.DEFAULT_HIGH_SPEED_THRESHOLD
            validated["low_speed_threshold"] = constants.config.defaults.DEFAULT_LOW_SPEED_THRESHOLD

        # Warn about unknown keys
        extra_keys = set(loaded_config.keys()) - set(schema.keys())
        if extra_keys:
            self.logger.warning("Ignoring unknown config fields: %s", ", ".join(extra_keys))

        return validated


    def load(self) -> Dict[str, Any]:
        """Loads and validates the configuration from the file."""
        if not self.config_path.exists():
            self.logger.info("Configuration file not found. Creating with default settings.")
            return self.reset_to_defaults()
        try:
            with self.config_path.open("r", encoding="utf-8") as f:
                config = json.load(f)
        except json.JSONDecodeError:
            self.logger.error("Configuration file is corrupt. Backing it up and using defaults.")
            try:
                corrupt_path = self.config_path.with_name(f"{self.config_path.name}.corrupt")
                shutil.move(self.config_path, corrupt_path)
            except Exception:
                self.logger.exception("Failed to back up corrupt config file.")
            return self.reset_to_defaults()
        except OSError as e:
            msg = f"OS error reading config file {self.config_path}: {e}"
            self.logger.critical(msg)
            raise ConfigError(msg) from e

        migrated_config = self._migrate_config(config)
        validated_config = self._validate_config(migrated_config)
        self._last_config = validated_config.copy()
        return validated_config


    def save(self, config: Dict[str, Any]) -> None:
        """Atomically saves the provided configuration to the file."""
        validated_config = self._validate_config(config)
        
        config_to_save = { key: value for key, value in validated_config.items() if value is not None }
        last_config_to_compare = { k: v for k, v in self._last_config.items() if v is not None } if self._last_config else None

        if last_config_to_compare == config_to_save:
            self.logger.debug("Skipping save, configuration is unchanged.")
            return

        try:
            self.config_path.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(
                "w", delete=False, dir=self.config_path.parent, encoding="utf-8"
            ) as temp_f:
                json.dump(config_to_save, temp_f, indent=4)
                temp_path = temp_f.name
            shutil.move(temp_path, self.config_path)
            self._last_config = validated_config.copy()
            self.logger.debug("Configuration saved successfully to %s", self.config_path)
        except OSError as e:
            msg = f"Failed to save configuration to {self.config_path}: {e}"
            self.logger.error(msg)
            raise ConfigError(msg) from e


    def reset_to_defaults(self) -> Dict[str, Any]:
        """Resets the configuration to factory defaults and saves it."""
        self.logger.info("Resetting configuration to default values.")
        defaults = constants.config.defaults.DEFAULT_CONFIG.copy()
        self.save(defaults)
        return defaults

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/db_utils.py
# ═════════════════════════════════════════════════════════════════════════

"""
Database utility functions for NetSpeedTray.

This module provides functions to:
- Initialize and manage SQLite database (`speed_history.db`) for storing network speed and bandwidth data.
- Persist speed and bandwidth data in batches for efficiency.
- Retrieve historical data for visualization (e.g., max speeds, bandwidth usage).
- Aggregate historical speed data to reduce database size.
- Vacuum the database to reclaim disk space after pruning.

The database schema includes:
- `speed_history`: Per-second speed data (timestamp, upload, download, interface, deleted_at).
- `speed_history_aggregated`: Aggregated per-minute speed data (period_start, period_end, avg_upload, avg_download, interface, deleted_at).
- `bandwidth_history`: Bandwidth data (timestamp, bytes_sent, bytes_recv, interface, deleted_at).
- `app_bandwidth`: Per-app bandwidth data (timestamp, app_name, bytes_sent, bytes_recv, interface, deleted_at).

All database operations are thread-safe using a provided lock.
"""

import logging
import os
import sqlite3
import threading
from contextlib import nullcontext
from collections import namedtuple
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union, Any

# --- Local Imports ---
# [merged] from netspeedtray.utils.config import ConfigManager
# [merged] from netspeedtray import constants

# --- Named Tuples for Data ---
SpeedData = namedtuple("SpeedData", ["timestamp", "upload", "download", "interface"])
AppBandwidthData = namedtuple("AppBandwidthData", ["app_name", "timestamp", "bytes_sent", "bytes_recv", "interface"])


def init_database(db_path: Union[str, Path]) -> None:
    """
    Initialize the SQLite database with required tables and indices.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Initializing database at %s", db_path)
    try:
        with sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            cursor.execute(f"""
                CREATE TABLE IF NOT EXISTS {constants.data.SPEED_TABLE} (
                    timestamp INTEGER PRIMARY KEY, upload REAL NOT NULL, download REAL NOT NULL,
                    interface TEXT NOT NULL, deleted_at INTEGER
                )
            """)
            cursor.execute(f"CREATE INDEX IF NOT EXISTS idx_{constants.data.SPEED_TABLE}_timestamp ON {constants.data.SPEED_TABLE}(timestamp)")

            cursor.execute(f"""
                CREATE TABLE IF NOT EXISTS {constants.data.AGGREGATED_TABLE} (
                    period_start INTEGER NOT NULL, period_end INTEGER NOT NULL, avg_upload REAL NOT NULL,
                    avg_download REAL NOT NULL, interface TEXT NOT NULL, deleted_at INTEGER,
                    PRIMARY KEY (period_start, interface)
                )
            """)
            cursor.execute(f"CREATE INDEX IF NOT EXISTS idx_{constants.data.AGGREGATED_TABLE}_period_end ON {constants.data.AGGREGATED_TABLE}(period_end)")

            cursor.execute(f"""
                CREATE TABLE IF NOT EXISTS {constants.data.BANDWIDTH_TABLE} (
                    timestamp INTEGER PRIMARY KEY, bytes_sent INTEGER NOT NULL, bytes_recv INTEGER NOT NULL,
                    interface TEXT NOT NULL, deleted_at INTEGER
                )
            """)
            cursor.execute(f"CREATE INDEX IF NOT EXISTS idx_{constants.data.BANDWIDTH_TABLE}_timestamp ON {constants.data.BANDWIDTH_TABLE}(timestamp)")

            cursor.execute(f"""
                CREATE TABLE IF NOT EXISTS {constants.data.APP_BANDWIDTH_TABLE} (
                    timestamp INTEGER NOT NULL, app_name TEXT NOT NULL, bytes_sent INTEGER NOT NULL,
                    bytes_recv INTEGER NOT NULL, interface TEXT NOT NULL, deleted_at INTEGER
                )
            """)
            cursor.execute(f"CREATE INDEX IF NOT EXISTS idx_{constants.data.APP_BANDWIDTH_TABLE}_timestamp_app ON {constants.data.APP_BANDWIDTH_TABLE}(timestamp, app_name)")

            conn.commit()
            logger.debug("Database initialized successfully")
    except sqlite3.Error as e:
        logger.error("Failed to initialize database: %s", e)
        raise


def persist_speed_batch(db_path: Union[str, Path], batch: List[Tuple[int, float, float, str]], db_lock: threading.Lock) -> None:
    """
    Persist a batch of speed data to the speed_history table.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Persisting speed batch of size %d", len(batch))
    if not batch:
        return
    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            # CORRECTED: Added comma between SQL string and batch parameter
            cursor.executemany(
                f"INSERT OR REPLACE INTO {constants.data.SPEED_TABLE} (timestamp, upload, download, interface, deleted_at) VALUES (?, ?, ?, ?, NULL)",
                batch
            )
            conn.commit()
            logger.debug("Persisted %d speed records", len(batch))
    except sqlite3.Error as e:
        logger.error("Failed to persist speed batch: %s", e)
        raise

def persist_bandwidth_batch(db_path: Union[str, Path], batch: List[Tuple[int, int, int, str]], db_lock: threading.Lock) -> None:
    """
    Persist a batch of bandwidth data to the bandwidth_history table.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Persisting bandwidth batch of size %d", len(batch))
    if not batch:
        return
    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            # CORRECTED: Added comma between SQL string and batch parameter
            cursor.executemany(
                f"INSERT OR REPLACE INTO {constants.data.BANDWIDTH_TABLE} (timestamp, bytes_sent, bytes_recv, interface, deleted_at) VALUES (?, ?, ?, ?, NULL)",
                batch
            )
            conn.commit()
            logger.debug("Persisted %d bandwidth records", len(batch))
    except sqlite3.Error as e:
        logger.error("Failed to persist bandwidth batch: %s", e)
        raise

def persist_app_bandwidth_batch(db_path: Union[str, Path], batch: List[Tuple[int, str, int, int, str]], db_lock: threading.Lock) -> None:
    """
    Persist a batch of per-app bandwidth data to the app_bandwidth table.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Persisting app bandwidth batch of size %d", len(batch))
    if not batch:
        return
    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            # CORRECTED: Added comma between SQL string and batch parameter
            cursor.executemany(
                f"INSERT INTO {constants.data.APP_BANDWIDTH_TABLE} (timestamp, app_name, bytes_sent, bytes_recv, interface, deleted_at) VALUES (?, ?, ?, ?, ?, NULL)",
                batch
            )
            conn.commit()
            logger.debug("Persisted %d app bandwidth records", len(batch))
    except sqlite3.Error as e:
        logger.error("Failed to persist app bandwidth batch: %s", e)
        raise


def get_speed_history(db_path: Union[str, Path], start_time: Optional[datetime] = None,
                      end_time: Optional[datetime] = None, interface_name: Optional[str] = None,
                      db_lock: threading.Lock = None) -> List[Tuple[datetime, float, float]]:
    """
    Retrieves speed history with an optimized query strategy based on the time range.

    - For short time ranges (< 2 days), it queries the high-resolution 'speed_history' table.
    - For long time ranges (>= 2 days), it combines data from the 'speed_history_aggregated'
      table for the older period with 'speed_history' for the recent period.

    Args:
        db_path: Path to the SQLite database file.
        start_time: The start of the time window. If None, fetches all history.
        end_time: The end of the time window. Defaults to now.
        interface_name: The specific interface to query for. If None, aggregates all.
        db_lock: Threading lock for database access.

    Returns:
        A list of tuples, each containing (timestamp, upload_bytes_sec, download_bytes_sec).
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    if end_time is None:
        end_time = datetime.now()

    # USE CONSTANT: Define the threshold where we switch from raw to aggregated data.
    aggregation_cutoff_time = end_time - timedelta(days=constants.data.AGGREGATION_CUTOFF_DAYS)

    # Build queries for modern schema: raw, minute, hour
    queries: List[str] = []
    params: List[Union[float, str]] = []

    # Raw: recent high-resolution data
    try:
        if not start_time or end_time > aggregation_cutoff_time:
            raw_start_ts = int(max(start_time, aggregation_cutoff_time).timestamp()) if start_time else int(aggregation_cutoff_time.timestamp())
            raw_end_ts = int(end_time.timestamp())
            raw_q = f"SELECT timestamp, upload_bytes_sec, download_bytes_sec FROM {constants.data.SPEED_TABLE_RAW} WHERE timestamp BETWEEN ? AND ?"
            raw_params = [raw_start_ts, raw_end_ts]
            if interface_name:
                raw_q += " AND interface_name = ?"
                raw_params.append(interface_name)
            queries.append(raw_q)
            params.extend(raw_params)

        # Aggregated minute/hour: older ranges
        if not start_time or start_time < aggregation_cutoff_time:
            agg_start_ts = int(start_time.timestamp()) if start_time else 0
            agg_end_ts = int(min(end_time, aggregation_cutoff_time).timestamp())
            # Use minute table for aggregated portion
            agg_q = f"SELECT timestamp, upload_avg as upload, download_avg as download FROM {constants.data.SPEED_TABLE_MINUTE} WHERE timestamp BETWEEN ? AND ?"
            agg_params = [agg_start_ts, agg_end_ts]
            if interface_name:
                agg_q += " AND interface_name = ?"
                agg_params.append(interface_name)
            queries.append(agg_q)
            params.extend(agg_params)

        if not queries:
            return []

        final_query = " UNION ALL ".join(queries) + " ORDER BY timestamp ASC"
        results: List[Tuple[datetime, float, float]] = []

        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            logger.debug("Executing modern optimized speed history query with %d params", len(params))
            cursor.execute(final_query, tuple(params))
            rows = cursor.fetchall()
            for row in rows:
                results.append((datetime.fromtimestamp(int(row[0])), float(row[1]), float(row[2])))
            logger.debug("Retrieved %d records with modern optimized query.", len(results))
        return results
    except sqlite3.Error as e:
        logger.error("Failed to retrieve optimized speed history: %s", e, exc_info=True)
        return []


def get_total_bandwidth_for_period(db_path: Union[str, Path], start_time: Optional[datetime],
                                   end_time: datetime, interface_name: Optional[str] = None) -> Tuple[float, float]:
    """
    Calculates total bandwidth by running SUM queries across all relevant tables.
    Uses a separate, read-only connection for thread safety.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    total_up, total_down = 0.0, 0.0
    
    _start_ts = int(start_time.timestamp()) if start_time else 0
    _end_ts = int(end_time.timestamp()) if end_time else int(datetime.now().timestamp())

    try:
        # Use a read-only connection to prevent locking issues.
        conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True, timeout=5)
        cursor = conn.cursor()

        table_map = {
            "speed_history_raw": ("SUM(upload_bytes_sec)", "SUM(download_bytes_sec)"),
            "speed_history_minute": ("SUM(upload_avg * 60)", "SUM(download_avg * 60)"),
            "speed_history_hour": ("SUM(upload_avg * 3600)", "SUM(download_avg * 3600)")
        }

        for table, (up_sum_expr, down_sum_expr) in table_map.items():
            query = f"SELECT {up_sum_expr}, {down_sum_expr} FROM {table} WHERE timestamp BETWEEN ? AND ?"
            params: List[Any] = [_start_ts, _end_ts]

            if interface_name and interface_name != "All":
                query += " AND interface_name = ?"
                params.append(interface_name)

            cursor.execute(query, tuple(params))
            result = cursor.fetchone()
            
            if result and result[0] is not None: total_up += result[0]
            if result and result[1] is not None: total_down += result[1]
        
        conn.close()
        return total_up, total_down

    except sqlite3.Error as e:
        logger.error(f"Database error in get_total_bandwidth_for_period: {e}")
        return 0.0, 0.0


def get_max_speeds(db_path: Union[str, Path], start_time: Optional[int] = None, interfaces: Optional[List[str]] = None,
                   db_lock: threading.Lock = None) -> Tuple[float, float]:
    """
    Retrieve maximum upload and download speeds from speed_history and speed_history_aggregated.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Fetching max speeds with start_time=%s, interfaces=%s", start_time, interfaces)

    query_parts = [
        "SELECT MAX(max_upload), MAX(max_download) FROM (",
        f"SELECT MAX(upload) as max_upload, MAX(download) as max_download FROM {constants.data.SPEED_TABLE} WHERE deleted_at IS NULL",
        f"UNION ALL SELECT MAX(avg_upload), MAX(avg_download) FROM {constants.data.AGGREGATED_TABLE} WHERE deleted_at IS NULL",
        ")"
    ]
    params = []
    
    # --- Build WHERE clause with proper parameterization ---
    where_clauses = []
    if start_time:
        where_clauses.append("timestamp >= ?")
        params.append(start_time)
    if interfaces:
        placeholders = ", ".join("?" for _ in interfaces)
        where_clauses.append(f"interface IN ({placeholders})")
        params.extend(interfaces)

    if where_clauses:
        # This is a bit complex, but it correctly applies the WHERE to both subqueries
        where_str = " AND ".join(where_clauses)
        query_parts[1] += f" AND {where_str.replace('timestamp', 'timestamp')}"
        query_parts[2] += f" AND {where_str.replace('timestamp', 'period_end')}"
        # The params list is duplicated because the conditions apply to both sides of the UNION
        params.extend(params)

    query = " ".join(query_parts)

    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            row = cursor.fetchone()
            if row and row[0] is not None:
                return float(row[0]), float(row[1])
    except sqlite3.Error as e:
        logger.error("Failed to retrieve max speeds: %s", e)
        raise

    return 0.0, 0.0



def get_bandwidth_usage(db_path: Union[str, Path], start_time: Optional[int] = None, interfaces: Optional[List[str]] = None,
                        db_lock: threading.Lock = None) -> Tuple[int, int]:
    """
    Retrieve total bandwidth usage (bytes sent/received) using an efficient, aggregated query.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Fetching bandwidth usage with start_time=%s, interfaces=%s", start_time, interfaces)
    
    query_parts = [f"SELECT SUM(bytes_sent), SUM(bytes_recv) FROM {constants.data.BANDWIDTH_TABLE} WHERE deleted_at IS NULL"]
    params = []

    if start_time:
        query_parts.append("AND timestamp >= ?")
        params.append(start_time)
    if interfaces:
        placeholders = ", ".join("?" for _ in interfaces)
        query_parts.append(f"AND interface IN ({placeholders})")
        params.extend(interfaces)
    
    query = " ".join(query_parts)

    try:
        with db_lock, sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            row = cursor.fetchone()
            if row and row[0] is not None:
                return int(row[0]), int(row[1])
    except sqlite3.Error as e:
        logger.error("Failed to retrieve bandwidth usage: %s", e)
        raise
        
    return 0, 0


def get_app_bandwidth_usage(db_path: Union[str, Path], start_time: Optional[datetime] = None,
                            interfaces: Optional[List[str]] = None, app_names: Optional[List[str]] = None,
                            db_lock: threading.Lock = None) -> List[AppBandwidthData]:
    """
    Retrieve per-app bandwidth usage from the app_bandwidth table.

    Args:
        db_path: Path to the SQLite database file.
        start_time: Optional start time to filter records (inclusive).
        interfaces: Optional list of interfaces to filter by.
        app_names: Optional list of app names to filter by.
        db_lock: Threading lock for database access.

    Returns:
        List of AppBandwidthData namedtuples (app_name, timestamp, bytes_sent, bytes_recv, interface).
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Fetching app bandwidth usage with start_time=%s, interfaces=%s, app_names=%s",
                 start_time, interfaces, app_names)

    results: List[AppBandwidthData] = []
    start_timestamp = int(start_time.timestamp()) if start_time else None
    interface_filter = " AND interface IN ({})".format(
        ",".join([f"'{i}'" for i in interfaces]) if interfaces else "'*'"
    ) if interfaces else ""
    app_filter = " AND app_name IN ({})".format(
        ",".join([f"'{a}'" for a in app_names]) if app_names else "'*'"
    ) if app_names else ""

    query = f"""
        SELECT app_name, timestamp, bytes_sent, bytes_recv, interface
        FROM {constants.data.APP_BANDWIDTH_TABLE}
        WHERE deleted_at IS NULL
        {interface_filter}
        {app_filter}
        {"AND timestamp >= ?" if start_timestamp else ""}
        ORDER BY timestamp DESC
    """
    params = [start_timestamp] if start_timestamp else []

    try:
        with db_lock, sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            rows = cursor.fetchall()
            for row in rows:
                try:
                    bytes_sent = int(row[2]) if row[2] is not None else 0
                    bytes_recv = int(row[3]) if row[3] is not None else 0
                    results.append(AppBandwidthData(
                        app_name=row[0],
                        timestamp=datetime.fromtimestamp(row[1]),
                        bytes_sent=bytes_sent,
                        bytes_recv=bytes_recv,
                        interface=row[4]
                    ))
                except (ValueError, TypeError) as e:
                    logger.error("Invalid data in app bandwidth query: bytes_sent=%s, bytes_recv=%s, error=%s", row[2], row[3], e)
                    continue
            logger.debug("Retrieved %d app bandwidth records", len(results))
    except sqlite3.Error as e:
        logger.error("Failed to retrieve app bandwidth usage: %s", e)
        raise

    return results


def get_earliest_timestamp(db_path: Union[str, Path], db_lock: threading.Lock) -> Optional[int]:
    """
    Finds the earliest timestamp available in the speed history tables.

    Checks both the raw and aggregated tables and returns the absolute earliest
    timestamp found.

    Args:
        db_path: Path to the SQLite database file.
        db_lock: Threading lock for database access.

    Returns:
        The earliest Unix timestamp as an integer, or None if the DB is empty.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    earliest_ts = None

    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=5) as conn:
            cursor = conn.cursor()
            
            # Query for the minimum timestamp in both tables
            query = f"""
                SELECT MIN(ts) FROM (
                    SELECT MIN(timestamp) as ts FROM {constants.data.SPEED_TABLE} WHERE deleted_at IS NULL
                    UNION ALL
                    SELECT MIN(period_start) as ts FROM {constants.data.AGGREGATED_TABLE} WHERE deleted_at IS NULL
                ) WHERE ts IS NOT NULL
            """
            cursor.execute(query)
            result = cursor.fetchone()

            if result and result[0] is not None:
                earliest_ts = int(result[0])
                logger.debug("Earliest timestamp found in DB: %s", datetime.fromtimestamp(earliest_ts))

    except sqlite3.Error as e:
        logger.error("Failed to retrieve the earliest timestamp from database: %s", e)
        # We can continue, will just return None

    return earliest_ts


def aggregate_speed_history(db_path: Union[str, Path], cutoff_timestamp: int, db_lock: threading.Lock) -> int:
    """
    Aggregate speed_history records older than cutoff_timestamp into speed_history_aggregated.

    Aggregates per-second data into per-minute averages, then deletes the original records.
    Skips deletion if no records were aggregated to avoid unnecessary operations.

    Args:
        db_path: Path to the SQLite database file.
        cutoff_timestamp: Timestamp before which to aggregate records.
        db_lock: Threading lock for database access.

    Returns:
        Number of raw records that were successfully aggregated and deleted.
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Aggregating speed history before timestamp %d", cutoff_timestamp)

    aggregated_count = 0

    try:
        with (db_lock or nullcontext()), sqlite3.connect(db_path, timeout=10) as conn:
            cursor = conn.cursor()

            # Step 1: Aggregate per-second data into per-minute periods and insert into the aggregated table.
            cursor.execute(f"""
                INSERT OR IGNORE INTO {constants.data.AGGREGATED_TABLE} (period_start, period_end, avg_upload, avg_download, interface, deleted_at)
                SELECT
                    (timestamp / 60) * 60 AS period_start,
                    ((timestamp / 60) + 1) * 60 AS period_end,
                    AVG(upload) AS avg_upload,
                    AVG(download) AS avg_download,
                    interface,
                    NULL
                FROM {constants.data.SPEED_TABLE}
                WHERE timestamp < ? AND deleted_at IS NULL
                GROUP BY (timestamp / 60), interface
            """, (cutoff_timestamp,))
            conn.commit()

            # Step 2: Delete the raw records that were just aggregated.
            # We check rowcount here to see how many records will be deleted.
            cursor.execute(f"""
                DELETE FROM {constants.data.SPEED_TABLE}
                WHERE timestamp < ? AND deleted_at IS NULL
            """, (cutoff_timestamp,))
            aggregated_count = cursor.rowcount
            conn.commit()
            
            if aggregated_count > 0:
                logger.debug("Aggregated and deleted %d raw records", aggregated_count)
            else:
                logger.debug("No raw records to aggregate")

    except sqlite3.Error as e:
        logger.error("Failed to aggregate speed history: %s", e)
        raise

    return aggregated_count


def vacuum_database(db_path: Union[str, Path], db_lock: threading.Lock) -> float:
    """
    Execute a VACUUM operation on the database to reclaim disk space.

    Measures the database size before and after the operation to log the space reclaimed.

    Args:
        db_path: Path to the SQLite database file.
        db_lock: Threading lock for database access.

    Returns:
        Space reclaimed in megabytes (MB).
    """
    logger = logging.getLogger("NetSpeedTray.db_utils")
    logger.debug("Starting VACUUM operation on database at %s", db_path)

    try:
        # Measure size before VACUUM using the constant for conversion
        size_before = os.path.getsize(db_path) / constants.logs.BYTES_TO_MEGABYTES

        with db_lock, sqlite3.connect(db_path, timeout=10) as conn:
            # Setting isolation_level to None commits the VACUUM immediately.
            conn.isolation_level = None
            cursor = conn.cursor()
            cursor.execute("VACUUM")
            
        # Measure size after VACUUM
        size_after = os.path.getsize(db_path) / constants.logs.BYTES_TO_MEGABYTES
        space_reclaimed = size_before - size_after
        logger.info("VACUUM completed: reclaimed %.2f MB (before: %.2f MB, after: %.2f MB)",
                    space_reclaimed, size_before, size_after)
        return space_reclaimed

    except sqlite3.Error as e:
        logger.error("Failed to execute VACUUM: %s", e)
        raise
    except OSError as e:
        logger.error("Failed to measure database size: %s", e)
        raise

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/exporters.py
# ═════════════════════════════════════════════════════════════════════════

"""
Specialized exporter utilities for NetSpeedTray data and visualizations.
"""
import os
import csv
import logging
from datetime import datetime
from typing import List, Tuple, Optional, Any

from PyQt6.QtWidgets import QFileDialog, QMessageBox, QWidget

# [merged] from netspeedtray import constants

logger = logging.getLogger(__name__)

class DataExporter:
    """
    Handles persisting application data to external files (CSV, PNG, etc).
    """

    @staticmethod
    def export_to_csv(parent: QWidget, i18n: Any, history_data: List[Tuple[datetime, float, float]]) -> Optional[str]:
        """
        Prompts user for a location and exports history tuples to a CSV file.
        Returns the file path if successful, else None.
        """
        if not history_data:
            QMessageBox.warning(parent, i18n.WARNING_TITLE, i18n.NO_HISTORY_DATA_MESSAGE)
            return None

        try:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            suggested_name = constants.export.CSV_SUGGESTED_NAME_TEMPLATE.format(timestamp=timestamp)
            default_path = os.path.join(constants.export.DEFAULT_EXPORT_PATH, suggested_name)
            
            file_path, _ = QFileDialog.getSaveFileName(
                parent, i18n.EXPORT_CSV_TITLE, default_path, i18n.CSV_FILE_FILTER
            )
            
            if not file_path:
                return None

            os.makedirs(os.path.dirname(file_path), exist_ok=True)
            
            with open(file_path, "w", newline="", encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow([
                    i18n.CSV_HEADER_TIMESTAMP, 
                    i18n.CSV_HEADER_UPLOAD_MBPS, 
                    i18n.CSV_HEADER_DOWNLOAD_MBPS
                ])
                
                mega = 1_000_000
                for ts, up_bytes, down_bytes in history_data:
                    writer.writerow([
                        ts.isoformat(),
                        f"{(up_bytes * 8 / mega):.4f}",
                        f"{(down_bytes * 8 / mega):.4f}"
                    ])

            QMessageBox.information(
                parent, i18n.SUCCESS_TITLE, 
                i18n.EXPORT_SUCCESS_MESSAGE.format(file_path=file_path)
            )
            return file_path

        except PermissionError:
            logger.error(f"Permission denied exporting to {file_path}", exc_info=True)
            QMessageBox.critical(parent, i18n.ERROR_TITLE, i18n.PERMISSION_DENIED_MESSAGE)
        except Exception as e:
            logger.error(f"Error in export_to_csv: {e}", exc_info=True)
            QMessageBox.critical(parent, i18n.ERROR_TITLE, i18n.EXPORT_ERROR_MESSAGE.format(error=str(e)))
        
        return None

    @staticmethod
    def save_graph_image(parent: QWidget, i18n: Any, figure: Any) -> Optional[str]:
        """
        Prompts user for a location and saves a Matplotlib figure as a PNG.
        """
        try:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            suggested_name = constants.export.IMAGE_SUGGESTED_NAME_TEMPLATE.format(timestamp=timestamp)
            default_path = os.path.join(constants.export.DEFAULT_EXPORT_PATH, suggested_name)
            
            file_path, _ = QFileDialog.getSaveFileName(
                parent, i18n.EXPORT_GRAPH_IMAGE_TITLE, default_path, i18n.PNG_FILE_FILTER
            )
            
            if not file_path:
                return None

            os.makedirs(os.path.dirname(file_path), exist_ok=True)
            
            # Use figure's current facecolor for saved image background
            figure.savefig(
                file_path, 
                bbox_inches='tight', 
                dpi=constants.export.IMAGE_DPI, 
                facecolor=figure.get_facecolor()
            )
            
            QMessageBox.information(
                parent, i18n.SUCCESS_TITLE, 
                i18n.EXPORT_SUCCESS_MESSAGE.format(file_path=file_path)
            )
            return file_path

        except PermissionError:
            logger.error(f"Permission denied saving image to {file_path}", exc_info=True)
            QMessageBox.critical(parent, i18n.ERROR_TITLE, i18n.PERMISSION_DENIED_MESSAGE)
        except Exception as e:
            logger.error(f"Error in save_graph_image: {e}", exc_info=True)
            QMessageBox.critical(parent, i18n.ERROR_TITLE, i18n.EXPORT_ERROR_MESSAGE.format(error=str(e)))
            
        return None


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/support_bundle.py
# ═════════════════════════════════════════════════════════════════════════

"""
Support Bundle generator.

Bundles the user's log files + config + system info into a single zip that
they can attach to a GitHub issue. Designed to make bug reports self-
contained so triage doesn't stall waiting for log/config follow-ups.

Privacy:
- Log files are passed through ObfuscatingFormatter one final time before
  zipping (belt-and-suspenders -- the file handler already obfuscates as it
  writes, but a second pass catches any future logging-setup mistakes).
- Config is bundled as-is. It contains only user preferences -- no PII.
  Window-position coordinates (`position_x`, `position_y`, etc.) ARE
  included; they're exactly the diagnostic data we need for multi-monitor
  bug reports (#133, #138).
- App Activity data is NEVER included -- it's the highest-PII data the
  app touches (per-process names + remote IPs/ports).
- System info contains versions and monitor sizes only -- no display names,
  no hostname, no GPU model.
"""

from __future__ import annotations

import json
import logging
import platform
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from PyQt6.QtGui import QGuiApplication

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.config import ObfuscatingFormatter
# [merged] from netspeedtray.utils.helpers import get_app_data_path

logger = logging.getLogger("NetSpeedTray.SupportBundle")


# Config keys to strip from the bundled config.
#
# Currently empty. We deliberately do NOT strip window-position coordinates
# (`position_x`, `position_y`, `graph_window_pos`, `settings_window_pos`):
# they are exactly the diagnostic signal we need for multi-monitor / placement
# bugs (e.g. #133, #138 — `position_x = -1920` literally means "user wants
# widget on the monitor to the left of primary"). Window coordinates are not
# PII; they don't identify a user.
#
# Actual PII (paths, IPs, hostnames, MACs) lives in logs, not config — and
# that's handled by ObfuscatingFormatter in the logs/ section of the bundle.
#
# Add keys here only if a future config field genuinely contains identifying
# data (e.g. an authentication token, a username, a remote URL).
_CONFIG_KEYS_TO_STRIP: tuple = ()


def _sanitize_config(config: Dict[str, Any]) -> Dict[str, Any]:
    """Returns a copy of the config with any sensitive keys removed.

    Today this is a no-op since the config contains only preferences, not PII.
    The function exists as a hook for future keys that genuinely need stripping.
    """
    sanitized = dict(config)
    for key in _CONFIG_KEYS_TO_STRIP:
        sanitized.pop(key, None)
    return sanitized


def _collect_system_info(config: Dict[str, Any]) -> str:
    """Builds a human-readable system info report.

    Intentionally excludes: hostname, full display names, GPU model string,
    network interface names, MAC addresses. Includes only what's useful for
    diagnosing layout / behavior bugs.
    """
    lines: List[str] = []
    lines.append(f"NetSpeedTray version: {constants.app.VERSION}")
    lines.append(f"Bundle generated:     {datetime.now().isoformat(timespec='seconds')}")
    lines.append("")
    lines.append(f"OS:                   {platform.platform()}")
    lines.append(f"Architecture:         {platform.machine()}")
    lines.append(f"Python:               {sys.version.split()[0]}")
    lines.append(f"Frozen build:         {getattr(sys, 'frozen', False)}")
    lines.append("")
    lines.append(f"Configured language:  {config.get('language', '<unset>')}")
    lines.append(f"Configured update_rate: {config.get('update_rate', '<unset>')}s")
    lines.append(f"Interface mode:       {config.get('interface_mode', '<unset>')}")
    lines.append(f"Free move enabled:    {config.get('free_move', False)}")
    lines.append("")

    # Monitor layout — count + resolution + DPI only, no display names.
    app = QGuiApplication.instance()
    if app is not None:
        screens = app.screens()
        lines.append(f"Monitors detected:    {len(screens)}")
        for i, screen in enumerate(screens, start=1):
            geom = screen.geometry()
            avail = screen.availableGeometry()
            primary_tag = " (primary)" if screen == app.primaryScreen() else ""
            lines.append(
                f"  Monitor {i}{primary_tag}: "
                f"{geom.width()}x{geom.height()} @ DPI scale {screen.devicePixelRatio():.2f}, "
                f"available {avail.width()}x{avail.height()}"
            )
    else:
        lines.append("Monitors detected:    <Qt application not running>")

    return "\n".join(lines) + "\n"


def _scrub_log_text(text: str) -> str:
    """Run log text through ObfuscatingFormatter as a second pass.

    The file handler already runs this on every record at write time, but
    a final scrub before zipping protects against:
    - Future contributors wiring up a non-obfuscating handler by mistake
    - Old log lines written by an earlier version with weaker obfuscation
      (relevant after the v1.3.2 PII audit that closed 6 gaps)
    """
    formatter = ObfuscatingFormatter("%(message)s")
    scrubbed_lines: List[str] = []
    for line in text.splitlines(keepends=True):
        # Wrap each line in a synthetic LogRecord so the formatter runs on it
        # without us having to replicate its internal substitution loop.
        record = logging.LogRecord(
            name="bundle.scrub",
            level=logging.INFO,
            pathname="",
            lineno=0,
            msg=line.rstrip("\r\n"),
            args=None,
            exc_info=None,
        )
        scrubbed_lines.append(formatter.format(record))
        if line.endswith("\r\n"):
            scrubbed_lines.append("\r\n")
        elif line.endswith("\n"):
            scrubbed_lines.append("\n")
    return "".join(scrubbed_lines)


def _list_log_files() -> List[Path]:
    """Returns all NetSpeedTray log files (current + rotated backups)."""
    base = get_app_data_path()
    main = base / constants.logs.LOG_FILENAME
    files: List[Path] = []
    if main.exists():
        files.append(main)
    # RotatingFileHandler creates exactly .1 .. .LOG_BACKUP_COUNT backups.
    for i in range(1, constants.logs.LOG_BACKUP_COUNT + 1):
        rotated = base / f"{constants.logs.LOG_FILENAME}.{i}"
        if rotated.exists():
            files.append(rotated)
    return files


def build_support_bundle(
    destination_zip: Path,
    config: Dict[str, Any],
    config_source_path: Optional[Path] = None,
) -> Path:
    """Build a support bundle zip at `destination_zip`.

    Args:
        destination_zip: Where to write the .zip file.
        config: The current in-memory config dict (will be sanitized).
        config_source_path: Optional path to the on-disk config file for the
            bundled-config filename only. Not read directly — we use the
            in-memory dict so we get the user's *current* settings, not what
            they last saved.

    Returns the destination path (echo-back for the caller).
    """
    destination_zip = Path(destination_zip)
    sanitized_config = _sanitize_config(config)
    system_info = _collect_system_info(config)

    log_files = _list_log_files()

    with zipfile.ZipFile(destination_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        # 1. System info
        zf.writestr("system_info.txt", system_info)

        # 2. Sanitized config (pretty-printed for human readability)
        zf.writestr(
            "config.json",
            json.dumps(sanitized_config, indent=2, ensure_ascii=False, sort_keys=True),
        )

        # 3. Log files (each scrubbed through ObfuscatingFormatter again)
        for log_path in log_files:
            try:
                raw = log_path.read_text(encoding="utf-8", errors="replace")
            except OSError as e:
                logger.warning("Could not read log %s: %s", log_path.name, e)
                continue
            scrubbed = _scrub_log_text(raw)
            zf.writestr(f"logs/{log_path.name}", scrubbed)

        # 4. Manifest
        manifest = (
            "NetSpeedTray Support Bundle\n"
            f"Generated: {datetime.now().isoformat(timespec='seconds')}\n"
            "\n"
            "Contents:\n"
            "  system_info.txt   - App version, OS, monitor layout (no display names)\n"
            "  config.json       - Your settings (preferences only, no PII)\n"
            "  logs/             - Log files, scrubbed for paths/IPs/MACs/GUIDs/hostnames\n"
            "\n"
            "NOT included:\n"
            "  - App Activity per-process / per-connection data\n"
            "  - Hostname, MAC addresses, network interface friendly names\n"
            "  - Full GPU model strings, raw device IDs\n"
            "\n"
            "It is safe to attach this file to a GitHub issue.\n"
        )
        zf.writestr("MANIFEST.txt", manifest)

    logger.info(
        "Support bundle built: %s (%d log files included)",
        destination_zip.name, len(log_files),
    )
    return destination_zip


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/utils/components.py
# ═════════════════════════════════════════════════════════════════════════

"""
Custom Qt Widget Components for NetSpeedTray.

This module provides custom UI widgets like Win11Toggle and Win11Slider,
designed to offer a look and feel consistent with Windows 11 modern UI elements.
These components are used throughout the application's settings interfaces
to provide a cohesive user experience.
"""

import logging
import re
from typing import Optional, Final
from PyQt6.QtWidgets import (
    QWidget, QHBoxLayout, QVBoxLayout, QCheckBox, QLabel, QSlider,
    QSizePolicy, QStyleOption, QLineEdit
)
from PyQt6.QtCore import Qt, QSize, pyqtSignal, QPropertyAnimation, QEasingCurve, QPoint
from PyQt6.QtGui import QFont, QPaintEvent, QPainter 
# [merged] from netspeedtray.utils.styles import toggle_style, slider_style
# [merged] from netspeedtray import constants


logger = logging.getLogger("NetSpeedTray.Components")


class Win11Toggle(QWidget):
    """
    A custom toggle switch widget. Intended to be compact.
    If label_text is provided, it's shown to the left of the switch.
    For aligned switches in a list, parent layout should handle descriptive labels
    and use this widget with an empty label_text.
    """
    toggled = pyqtSignal(bool)

    _OUTER_TRACK_WIDTH: Final[int] = constants.ui.visuals.TOGGLE_TRACK_WIDTH
    _OUTER_TRACK_HEIGHT: Final[int] = constants.ui.visuals.TOGGLE_TRACK_HEIGHT
    _THUMB_DIAMETER: Final[int] = constants.ui.visuals.TOGGLE_THUMB_DIAMETER
    
    _THUMB_TRAVEL_PADDING: Final[int] = (_OUTER_TRACK_HEIGHT - _THUMB_DIAMETER) // 2
    
    _START_X_POS: Final[int] = _THUMB_TRAVEL_PADDING
    _END_X_POS: Final[int] = _OUTER_TRACK_WIDTH - _THUMB_DIAMETER - _THUMB_TRAVEL_PADDING


    def __init__(self, label_text: str = "", initial_state: bool = False, 
                 parent: Optional[QWidget] = None, label_text_color: Optional[str] = None) -> None:
        super().__init__(parent)
        self._is_checked: bool = initial_state
        self.label_text: str = label_text 
        self._label_widget: Optional[QLabel] = None
        self._label_text_color: Optional[str] = label_text_color

        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        # Explicitly set border and outline to none for the QWidget container
        self.setStyleSheet("background-color: transparent; border: none; outline: none;") 
        self.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Preferred)
        self._setup_ui() 
        
        self.checkbox.blockSignals(True)
        self.checkbox.setChecked(self._is_checked)
        self.checkbox.blockSignals(False)
        self._update_thumb_position(animate=False)


    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)


    def _create_label_widget(self, text: str) -> QLabel:
        label = QLabel(text, self)
        # Segoe UI Variable is Windows 11 only; fall back to Segoe UI on Win10
        # to avoid Qt picking an unintended serif fallback (#149).
        font = QFont()
        font.setFamilies(["Segoe UI Variable", "Segoe UI"])
        font.setPointSize(10)
        label.setFont(font)
        label.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        # Ensure internal labels also have no border/outline
        label_qss = "background:transparent; border:none; outline: none;"
        if self._label_text_color:
            label_qss += f" color: {self._label_text_color};"
        label.setStyleSheet(label_qss)
        label.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        return label


    def _setup_ui(self) -> None:
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0) 
        layout.setSpacing(12)

        if self.label_text.strip():
            self._label_widget = self._create_label_widget(self.label_text)
            layout.addWidget(self._label_widget)

        self.toggle_visual_container = QWidget(self) 
        self.toggle_visual_container.setFixedSize(self._OUTER_TRACK_WIDTH, self._OUTER_TRACK_HEIGHT)
        self.toggle_visual_container.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.toggle_visual_container.setStyleSheet("background:transparent; border: none; outline: none;") 

        # A layout is created for the container. This is the crucial fix.
        # It ensures all child widgets are properly managed by Qt's layout system.
        container_layout = QHBoxLayout(self.toggle_visual_container)
        container_layout.setContentsMargins(0, 0, 0, 0)

        self.checkbox = QCheckBox() # No parent needed here, the layout will set it.
        self.checkbox.setFixedSize(self._OUTER_TRACK_WIDTH, self._OUTER_TRACK_HEIGHT)
        self.checkbox.setCursor(Qt.CursorShape.PointingHandCursor)
        checkbox_qss = toggle_style(self._OUTER_TRACK_WIDTH, self._OUTER_TRACK_HEIGHT) 
        checkbox_qss += " QCheckBox { background-color: transparent; border: none; outline: none; padding: 0px; margin: 0px; }"
        self.checkbox.setStyleSheet(checkbox_qss)

        # The checkbox is now added to the container's layout.
        container_layout.addWidget(self.checkbox)

        self.thumb = QWidget(self.toggle_visual_container)
        self.thumb.setFixedSize(self._THUMB_DIAMETER, self._THUMB_DIAMETER)
        self.thumb.setStyleSheet(f"""
            QWidget {{
                background-color: white; 
                border-radius: {self._THUMB_DIAMETER // 2}px; 
                border: 1px solid #B0B0B0; 
                outline: none;
            }}
        """)
        self.thumb.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

        self.thumb_animation = QPropertyAnimation(self.thumb, b"pos", self)
        self.thumb_animation.setDuration(120) 
        self.thumb_animation.setEasingCurve(QEasingCurve.Type.InOutSine)

        self.checkbox.toggled.connect(self._on_checkbox_toggled)
        
        layout.addWidget(self.toggle_visual_container)
        
        self.setLayout(layout)
        self.thumb.raise_() # Ensure thumb is always drawn on top of the checkbox track
        self._update_minimum_height_and_adjust_size()


    def _update_minimum_height_and_adjust_size(self) -> None:
        content_min_h = self._OUTER_TRACK_HEIGHT
        if self._label_widget and self._label_widget.isVisible():
            content_min_h = max(content_min_h, self._label_widget.sizeHint().height())
        
        margins = self.layout().contentsMargins()
        self.setMinimumHeight(content_min_h + margins.top() + margins.bottom())
        self.adjustSize()


    def _update_thumb_position(self, animate: bool = True) -> None:
        target_x = self._END_X_POS if self._is_checked else self._START_X_POS
        target_y_pos = self._THUMB_TRAVEL_PADDING 
        end_pos = QPoint(target_x, target_y_pos)
        current_pos = self.thumb.pos()

        if current_pos == end_pos and not self.thumb_animation.state() == QPropertyAnimation.State.Running:
            return
        self.thumb_animation.stop() 
        if animate:
            self.thumb_animation.setStartValue(current_pos)
            self.thumb_animation.setEndValue(end_pos)
            self.thumb_animation.start()
        else:
            self.thumb.move(end_pos)


    def _on_checkbox_toggled(self, checked: bool) -> None:
        if self._is_checked == checked: return
        self._is_checked = checked
        self._update_thumb_position(animate=True) 
        self.toggled.emit(self._is_checked)


    def isChecked(self) -> bool: return self._is_checked


    def setChecked(self, checked: bool) -> None:
        if self._is_checked == checked:
            self._update_thumb_position(animate=False); return
        self._is_checked = checked
        self.checkbox.blockSignals(True); self.checkbox.setChecked(self._is_checked); self.checkbox.blockSignals(False)
        self._update_thumb_position(animate=False) 
        self.toggled.emit(self._is_checked)


    def setText(self, text: str) -> None:
        self.label_text = text
        current_layout = self.layout()
        if not isinstance(current_layout, QHBoxLayout): 
            logger.error("Win11Toggle: Layout is not QHBoxLayout or not set."); return

        has_internal_label = bool(text.strip())

        if self._label_widget:
            if has_internal_label:
                self._label_widget.setText(text)
                self._label_widget.setVisible(True)
            else: 
                self._label_widget.setVisible(False)
        elif has_internal_label: 
            self._label_widget = self._create_label_widget(text)
            current_layout.insertWidget(0, self._label_widget) 
        
        self._update_minimum_height_and_adjust_size()


    def setLabelTextColor(self, color_hex: str) -> None:
        self._label_text_color = color_hex 
        if self._label_widget:
            label_qss = "background:transparent; border:none; outline: none;" # Ensure outline:none
            if self._label_text_color:
                label_qss += f" color: {self._label_text_color};"
            self._label_widget.setStyleSheet(label_qss)


    def sizeHint(self) -> QSize:
        current_layout = self.layout()
        if not current_layout: return QSize(self._OUTER_TRACK_WIDTH, self._OUTER_TRACK_HEIGHT)

        margins = current_layout.contentsMargins()
        spacing = current_layout.spacing()

        content_width = self._OUTER_TRACK_WIDTH
        content_height = self._OUTER_TRACK_HEIGHT

        if self._label_widget and self._label_widget.isVisible():
            label_sh = self._label_widget.sizeHint()
            content_width += label_sh.width() + spacing
            content_height = max(content_height, label_sh.height())
        
        total_width = content_width + margins.left() + margins.right()
        total_height = content_height + margins.top() + margins.bottom()
        
        return QSize(total_width, total_height)


class Win11Slider(QWidget):
    """
    A custom slider widget styled to resemble Windows 11's sliders.
    It consists of a QSlider for the sliding mechanism and a label/input
    to display and edit the current value.
    """
    valueChanged = pyqtSignal(int)
    sliderReleased = pyqtSignal()


    def __init__(self, min_value: int = 0, max_value: int = 100, value: int = 0, 
                 page_step: int = 1, has_ticks: bool = False, 
                 parent: Optional[QWidget] = None, value_label_text_color: Optional[str] = None,
                 editable: bool = True, suffix: str = "", auto_update_label: bool = True) -> None:
        super().__init__(parent)
        self._value_input: Optional[QLineEdit] = None
        self._value_label: Optional[QLabel] = None
        self._value_label_text_color: Optional[str] = value_label_text_color
        self._editable: bool = editable
        self._suffix: str = suffix
        self._auto_update_label: bool = auto_update_label
        
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        # Explicitly set border and outline to none for the QWidget container
        self.setStyleSheet("background:transparent; border: none; outline: none;")
        self._setup_ui(min_value, max_value, value, page_step, has_ticks)


    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)


    def _setup_ui(self, min_val: int, max_val: int, initial_val: int, page_step: int, has_ticks: bool) -> None:
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0) 
        layout.setSpacing(8)

        self.slider = QSlider(Qt.Orientation.Horizontal)
        self.slider.setMinimumWidth(100) 
        self.slider.setMaximumWidth(160) 
        
        # Apply base styling to QSlider itself to remove default border/outline, then add specific styles
        qslider_base_style = "QSlider { border: none; outline: none; background: transparent; }"
        self.slider.setStyleSheet(qslider_base_style + slider_style())
        
        self.slider.setRange(min_val, max_val)
        self.slider.setValue(initial_val)
        self.slider.setPageStep(page_step) 
        self.slider.setSingleStep(1)

        if has_ticks:
            self.slider.setTickPosition(QSlider.TickPosition.TicksBelow)
            # Safe tick interval calculation
            rng = max_val - min_val
            if rng > 0:
                tick_interval = max(1, rng // 10)
                if rng / tick_interval > 15:
                    tick_interval = max(1, rng // 15)
            else:
                tick_interval = 1
            self.slider.setTickInterval(tick_interval)

        layout.addWidget(self.slider)

        # Win11 family with Win10 fallback (#149).
        label_font = QFont()
        label_font.setFamilies(["Segoe UI Variable", "Segoe UI"])
        label_font.setPointSize(10)
        
        if self._editable:
            self._value_input = QLineEdit(self) 
            self._value_input.setFont(label_font)
            self._value_input.setMinimumWidth(70) 
            self._value_input.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            self._value_input.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
            self._value_input.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
            
            self._update_input_style()
            self._value_input.setText(f"{initial_val}{self._suffix}")
            
            layout.addWidget(self._value_input)
            self._value_input.editingFinished.connect(self._on_input_editing_finished)
        else:
            self._value_label = QLabel(f"{initial_val}{self._suffix}", self)
            self._value_label.setFont(label_font)
            # Allow label to grow if needed, but keeping a minimum prevents jumping
            self._value_label.setMinimumWidth(50) 
            self._value_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            self._value_label.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
            
            # Style for the label
            label_style = "QLabel { background: transparent; border: none; padding-left: 2px; }"
            if self._value_label_text_color:
                label_style += f" color: {self._value_label_text_color};"
            self._value_label.setStyleSheet(label_style)
            
            layout.addWidget(self._value_label)

        self.setLayout(layout)

        self.slider.valueChanged.connect(self._on_internal_slider_value_changed)
        self.slider.sliderReleased.connect(self._on_internal_slider_released)


    def _update_input_style(self) -> None:
        """Updates the QLineEdit style to look transparent but usable."""
        if not self._value_input: return
        
        base_style = """
            QLineEdit {
                background: transparent;
                border: 1px solid transparent;
                border-radius: 4px;
                outline: none;
                padding-left: 2px;
            }
            QLineEdit:hover {
                border: 1px solid rgba(120, 120, 120, 0.5);
                background: rgba(120, 120, 120, 0.1);
            }
            QLineEdit:focus {
                border: 1px solid #0078D4;
                background: rgba(32, 32, 32, 0.2);
            }
        """
        if self._value_label_text_color: 
            base_style += f" QLineEdit {{ color: {self._value_label_text_color}; }}"
        
        self._value_input.setStyleSheet(base_style)


    def _on_internal_slider_value_changed(self, value: int) -> None:
        if self._auto_update_label:
            self.setValueText(f"{value}{self._suffix}")
        self.valueChanged.emit(value)


    def _on_internal_slider_released(self) -> None: self.sliderReleased.emit()


    def _on_input_editing_finished(self) -> None:
        """Parses input text and updates the slider."""
        if not self._value_input: return
        text = self._value_input.text()
        # Find the first integer in the text
        match = re.search(r"[-+]?\d+", text)
        if match:
            try:
                new_val = int(match.group())
                # Clamp to range
                new_val = max(self.slider.minimum(), min(self.slider.maximum(), new_val))
                
                # Update slider (this will trigger valueChanged -> parent update -> setValueText)
                if new_val != self.slider.value():
                    self.slider.setValue(new_val)
                else:
                     # Even if value is same, format it back (e.g. user typed "50" -> "50%")
                     self.setValueText(f"{new_val}{self._suffix}")
            except ValueError:
                pass 


    def setRange(self, min_val: int, max_val: int) -> None:
        self.slider.setRange(min_val, max_val)
        if self.slider.tickPosition() != QSlider.TickPosition.NoTicks:
            rng = max_val - min_val
            tick_interval = max(1, rng // 10) if rng > 0 else 1
            if rng > 0 and rng / tick_interval > 15:
                tick_interval = max(1, rng // 15)
            self.slider.setTickInterval(tick_interval)


    def setValue(self, value: int) -> None: self.slider.setValue(value)


    def setSingleStep(self, step: int) -> None: self.slider.setSingleStep(step)


    def setPageStep(self, step: int) -> None: self.slider.setPageStep(step)


    def setTickInterval(self, ti: int) -> None: self.slider.setTickInterval(ti)


    def setTickPosition(self, position: QSlider.TickPosition) -> None: self.slider.setTickPosition(position)


    def value(self) -> int: return self.slider.value()


    def setValueText(self, text: str) -> None:
        if self._value_input:
            if not self._value_input.hasFocus():
                self._value_input.setText(text)
                self._value_input.setCursorPosition(0)
        elif self._value_label:
            self._value_label.setText(text)


    def setValueLabelTextColor(self, color_hex: str) -> None:
        self._value_label_text_color = color_hex 
        if self._value_input:
            self._update_input_style()
        elif self._value_label:
            label_style = "QLabel { background: transparent; border: none; padding-left: 2px; }"
            if self._value_label_text_color:
                label_style += f" color: {self._value_label_text_color};"
            self._value_label.setStyleSheet(label_style)


    def sizeHint(self) -> QSize:
        slider_sh = self.slider.sizeHint()
        if self._value_input:
             label_sh = self._value_input.sizeHint()
        elif self._value_label:
             label_sh = self._value_label.sizeHint()
        else:
             label_sh = QSize(50, 20)
        
        current_layout = self.layout()
        if not isinstance(current_layout, QHBoxLayout): 
            return QSize(slider_sh.width() + 70 + 8, max(slider_sh.height(), 20, 28))

        margins = current_layout.contentsMargins()
        spacing = current_layout.spacing()
        
        width = slider_sh.width() + spacing + label_sh.width() + margins.left() + margins.right()
        height = max(slider_sh.height(), label_sh.height()) + margins.top() + margins.bottom()
        
        return QSize(width, max(height, 28))


class CollapsibleSection(QWidget):
    """
    A collapsible card section with a clickable header and expandable content area.
    Used to reduce visual density on busy settings pages.
    """
    toggled = pyqtSignal(bool)

    def __init__(self, title: str, expanded: bool = True, parent: Optional[QWidget] = None):
        super().__init__(parent)
# [merged]         from netspeedtray.utils.styles import collapsible_section_style

        outer_layout = QVBoxLayout(self)
        outer_layout.setContentsMargins(0, 0, 0, 0)
        outer_layout.setSpacing(constants.layout.COLLAPSIBLE_SECTION_SPACING)

        # --- Header ---
        self._header = QWidget()
        self._header.setObjectName("collapsibleHeader")
        self._header.setCursor(Qt.CursorShape.PointingHandCursor)
        self._header.setFixedHeight(constants.layout.COLLAPSIBLE_HEADER_HEIGHT)
        self._header.setStyleSheet(collapsible_section_style())
        self._header.mousePressEvent = self._on_header_clicked

        header_layout = QHBoxLayout(self._header)
        header_layout.setContentsMargins(8, 0, 8, 0)
        header_layout.setSpacing(6)

        self._chevron = QLabel()
        self._chevron.setObjectName("sectionChevron")
        self._chevron.setFixedWidth(16)
        header_layout.addWidget(self._chevron)

        self._title_label = QLabel(title)
        self._title_label.setObjectName("sectionTitle")
        header_layout.addWidget(self._title_label, stretch=1)

        outer_layout.addWidget(self._header)

        # --- Content ---
        self._content = QWidget()
        self._content_layout = QVBoxLayout(self._content)
        self._content_layout.setContentsMargins(0, 0, 0, 0)
        self._content_layout.setSpacing(10)
        outer_layout.addWidget(self._content)

        # --- Initial state ---
        self._expanded = expanded
        self._update_state()

    def _on_header_clicked(self, event) -> None:
        self._expanded = not self._expanded
        self._update_state()
        self.toggled.emit(self._expanded)

    def _update_state(self) -> None:
        self._content.setVisible(self._expanded)
        self._chevron.setText("\u25BE" if self._expanded else "\u25B8")

    def setExpanded(self, expanded: bool) -> None:
        if self._expanded != expanded:
            self._expanded = expanded
            self._update_state()
            self.toggled.emit(self._expanded)

    def isExpanded(self) -> bool:
        return self._expanded

    def contentLayout(self) -> QVBoxLayout:
        """Returns the layout to add child widgets to."""
        return self._content_layout


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/widget_state.py
# ═════════════════════════════════════════════════════════════════════════

"""
Manages the application's data layer, including in-memory state and SQLite persistence.

This module defines `WidgetState`, which acts as the main interface for the application's
data, and `DatabaseWorker`, a dedicated QThread for all database write and maintenance
operations to ensure the UI remains responsive.

Key Features:
- Manages an in-memory deque of recent speeds for the real-time mini-graph.
- Stores granular, per-interface network speed data in a multi-tiered SQLite database.
- Implements a multi-tier aggregation strategy:
  - Per-second data is kept for 24 hours.
  - Per-minute aggregates are kept for 30 days.
  - Per-hour aggregates are kept for up to 1 year.
- Handles user-configurable data retention with a 48-hour grace period for reductions.
- Performs all database writes and maintenance (pruning, aggregation, VACUUM) in a
  dedicated background thread to prevent UI blocking.
- Guarantees data integrity through the use of atomic transactions.
"""

import logging
import sqlite3
import threading
import time
import shutil
from collections import deque
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Deque, Dict, List, Optional, Tuple, Literal, Union

from PyQt6.QtCore import QObject, QThread, pyqtSignal, QTimer

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.constants import network, timeouts
# [merged] from netspeedtray.utils.helpers import get_app_data_path

logger = logging.getLogger("NetSpeedTray.WidgetState")


# --- Data Transfer Objects (DTOs) ---
@dataclass(slots=True, frozen=True)
class AggregatedSpeedData:
    """Represents aggregated network speed data at a specific timestamp for the mini-graph."""
    upload: float
    download: float
    timestamp: datetime


@dataclass(slots=True, frozen=True)
class SpeedDataSnapshot:
    """Represents a snapshot of per-interface network speeds at a specific timestamp."""
    speeds: Dict[str, Tuple[float, float]]
    timestamp: datetime


@dataclass(slots=True, frozen=True)
class HardwareStatSnapshot:
    """Represents a single hardware utilization data point."""
    value: float
    timestamp: datetime


# --- Database Worker Thread ---
# [merged] from netspeedtray.core.database import DatabaseWorker


class WidgetState(QObject):
    """Manages all system statistics and bandwidth history for the Tray Widget."""

    def __init__(self, config: Dict[str, Any]) -> None:
        super().__init__()
        self.logger = logger
        self.config = config.copy()

        # In-Memory Cache for real-time mini-graph
        self.max_history_points: int = self._get_max_history_points()
        self.in_memory_history: Deque[SpeedDataSnapshot] = deque(maxlen=self.max_history_points)
        self.aggregated_history: Deque[AggregatedSpeedData] = deque(maxlen=self.max_history_points)
        
        # New: Hardware history for mini-graph tabs
        self.cpu_history: Deque[HardwareStatSnapshot] = deque(maxlen=self.max_history_points)
        self.gpu_history: Deque[HardwareStatSnapshot] = deque(maxlen=self.max_history_points)
        
        # Batching lists for database writes
        self._db_batch: List[Tuple[int, str, float, float]] = []
        self._hw_batch: List[Tuple[int, str, float]] = []

        # Database Worker Thread
        self._db_path = Path(get_app_data_path()) / "speed_history.db"
        self.db_worker = DatabaseWorker(self._db_path)
        self.db_worker.error.connect(lambda msg: self.logger.error("DB Worker Error: %s", msg))
        self.db_worker.start()

        # Timers for periodic operations
        self.batch_persist_timer = QTimer(self)
        self.batch_persist_timer.timeout.connect(self.flush_batch)
        self.batch_persist_timer.start(10 * 1000) # Persist every 10 seconds

        self.maintenance_timer = QTimer(self)
        self.maintenance_timer.timeout.connect(self.trigger_maintenance)
        self.maintenance_timer.start(60 * 60 * 1000) # Run maintenance every hour
        
        self.trigger_maintenance()

        self._read_conns: Dict[int, sqlite3.Connection] = {}
        self._read_conns_lock = threading.Lock()

        self.logger.debug("WidgetState initialized with threaded database worker.")


    def _get_read_conn(self) -> sqlite3.Connection:
        """Returns a thread-local read-only database connection."""
        thread_id = threading.get_ident()
        with self._read_conns_lock:
            if thread_id not in self._read_conns:
                conn = sqlite3.connect(self._db_path, check_same_thread=False)
                conn.row_factory = sqlite3.Row
                self._read_conns[thread_id] = conn
            return self._read_conns[thread_id]

    def add_speed_data(self, speed_data: Dict[str, Tuple[float, float]], now: Optional[datetime] = None, aggregated_up: Optional[float] = None, aggregated_down: Optional[float] = None) -> None:
        """Adds new per-interface speed data."""
        _now = now or datetime.now()
        self.in_memory_history.append(SpeedDataSnapshot(speeds=speed_data.copy(), timestamp=_now))

        if aggregated_up is not None and aggregated_down is not None:
            total_up, total_down = aggregated_up, aggregated_down
        else:
            total_up = sum(speeds[0] for speeds in speed_data.values())
            total_down = sum(speeds[1] for speeds in speed_data.values())
            
        self.aggregated_history.append(AggregatedSpeedData(upload=total_up, download=total_down, timestamp=_now))

        timestamp = int(_now.timestamp())
        max_speed = network.interface.MAX_REASONABLE_SPEED_BPS
        
        for interface, (up_speed, down_speed) in speed_data.items():
            if up_speed >= network.speed.MIN_RECORDABLE_SPEED_BPS or down_speed >= network.speed.MIN_RECORDABLE_SPEED_BPS:
                self._db_batch.append((timestamp, interface, min(up_speed, max_speed), min(down_speed, max_speed)))


    def add_hardware_stat(self, stat_type: str, value: float, now: Optional[datetime] = None) -> None:
        """Adds new CPU or GPU utilization data point."""
        _now = now or datetime.now()
        snapshot = HardwareStatSnapshot(value=value, timestamp=_now)
        
        if stat_type == 'cpu':
            self.cpu_history.append(snapshot)
        elif stat_type == 'gpu':
            self.gpu_history.append(snapshot)
            
        # Add to database batch (clamped 0-100)
        self._hw_batch.append((int(_now.timestamp()), stat_type, max(0.0, min(100.0, value))))


    def flush_batch(self) -> None:
        """Sends all batches to the database worker."""
        if self._db_batch:
            self.db_worker.enqueue_task("persist_speed", self._db_batch.copy())
            self._db_batch.clear()
            
        if self._hw_batch:
            self.db_worker.enqueue_task("persist_hardware", self._hw_batch.copy())
            self._hw_batch.clear()


    def get_cpu_history(self) -> List[HardwareStatSnapshot]:
        """Returns in-memory CPU utilization history."""
        return list(self.cpu_history)


    def get_gpu_history(self) -> List[HardwareStatSnapshot]:
        """Returns in-memory GPU utilization history."""
        return list(self.gpu_history)


    def get_hardware_history(self, stat_type: str, start_time: Optional[datetime] = None, end_time: Optional[datetime] = None) -> List[Tuple[datetime, float]]:
        """
        Retrieves historical hardware utilization data from the database.
        Returns: A list of (timestamp, value) tuples.
        """
        if not hasattr(self, 'db_worker') or not self.db_worker:
            return []

        try:
            conn = self._get_read_conn()
            cursor = conn.cursor()
            
            _end = end_time or datetime.now()
            _start = start_time or (_end - timedelta(hours=24))
            
            start_ts = int(_start.timestamp())
            end_ts = int(_end.timestamp())
            
            # Pick the right tier: raw (<6h), minute (<30d), hour (>30d)
            duration = end_ts - start_ts
            if duration <= 6 * 3600:
                table = constants.data.HARDWARE_STATS_TABLE_RAW
                val_col = "value"
            elif duration <= 30 * 86400:
                table = constants.data.HARDWARE_STATS_TABLE_MINUTE
                val_col = "avg_value"
            else:
                table = constants.data.HARDWARE_STATS_TABLE_HOUR
                val_col = "avg_value"

            query = f"SELECT timestamp, {val_col} FROM {table} WHERE stat_type = ? AND timestamp BETWEEN ? AND ? ORDER BY timestamp ASC"
            cursor.execute(query, (stat_type, start_ts, end_ts))
            
            return [(datetime.fromtimestamp(row[0]), row[1]) for row in cursor.fetchall()]
        except Exception as e:
            self.logger.error("Error fetching hardware history: %s", e, exc_info=True)
            return []


    def get_total_bandwidth_for_period(self, start_time: Optional[datetime], end_time: Optional[datetime], interface_name: Optional[str] = None) -> Tuple[float, float]:
        """
        Calculates the total upload and download bandwidth for a given period
        by running SUM queries across all data tiers.
        """
        if not hasattr(self, 'db_worker') or not self.db_worker:
            return 0.0, 0.0

        try:
            conn = self._get_read_conn()
            cursor = conn.cursor()
            
            start_ts = int(start_time.timestamp()) if start_time else 0
            end_ts = int(end_time.timestamp())

            total_up, total_down = 0.0, 0.0
            
            # Optimization: Only query tiers that could potentially have data for this range.
            # Raw: last 2 days. Minute: last 32 days. Hour: all.
            now_ts = int(datetime.now().timestamp())
            
            tiers = []
            if start_ts <= now_ts: # Always check raw as it might have unaggregated data
                tiers.append(("speed_history_raw", "upload_bytes_sec", "download_bytes_sec"))
            
            if start_ts < (now_ts - 24*3600): # Might have minute data
                tiers.append(("speed_history_minute", "upload_avg * sample_count", "download_avg * sample_count"))
                
            if start_ts < (now_ts - 30*86400): # Might have hour data
                tiers.append(("speed_history_hour", "upload_avg * sample_count", "download_avg * sample_count"))

            for table, up_expr, down_expr in tiers:
                query = f"SELECT SUM({up_expr}), SUM({down_expr}) FROM {table} WHERE timestamp BETWEEN ? AND ?"
                params = [start_ts, end_ts]
                
                if interface_name and str(interface_name).lower() != "all":
                    query += " AND interface_name = ?"
                    params.append(interface_name)
                
                cursor.execute(query, params)
                row = cursor.fetchone()
                if row:
                    total_up += (row[0] or 0.0)
                    total_down += (row[1] or 0.0)

            return total_up, total_down

        except Exception as e:
            self.logger.error("Error calculating total bandwidth: %s", e, exc_info=True)
            return 0.0, 0.0


    def get_in_memory_speed_history(self) -> List[SpeedDataSnapshot]:
        """
        Retrieves the current in-memory speed history.
        
        Returns:
            A list of SpeedDataSnapshot objects, each containing a dictionary of
            per-interface speeds for a specific timestamp.
        """
        return list(self.in_memory_history)


    def get_aggregated_speed_history(self) -> List[AggregatedSpeedData]:
        """
        Retrieves the pre-calculated aggregated speed history.
        This is optimized for the mini-graph renderer.
        """
        return list(self.aggregated_history)





    def trigger_maintenance(self, now: Optional[datetime] = None) -> None:
        """
        Public method to enqueue a maintenance task for the database worker,
        passing it the current application configuration.
        """
        self.logger.debug("Triggering periodic database maintenance.")
        config = self.config.copy()
        if now:
            # Pass (config, now) tuple as expected by DatabaseWorker._execute_task
            self.db_worker.enqueue_task("maintenance", (config, now))
        else:
            self.db_worker.enqueue_task("maintenance", config)


    def update_retention_period(self) -> None:
        """
        To be called after the user changes the retention setting. This triggers
        a maintenance run where the new config will be evaluated.
        """
        self.logger.info("User changed retention period. Triggering maintenance check.")
        # We don't need to pass config here; the trigger method will grab the latest.
        self.trigger_maintenance()


    def get_speed_history(self, start_time: Optional[datetime] = None, end_time: Optional[datetime] = None, interface_name: Optional[str] = None, return_raw: bool = False, resolution: Literal['auto', 'raw', 'minute', 'hour', 'day'] = 'auto', _visited_resolutions: set = None) -> List[Tuple[Union[datetime, float], float, float]]:
        """
        Retrieves speed history by querying ALL relevant database tiers (raw, minute, hour)
        and unifying them into a single timeline.
        """
        self.flush_batch()

        # 1. Timeline Setup
        _now_ts = int(datetime.now().timestamp())
        _start_ts = int(start_time.timestamp()) if start_time else 0
        _end_ts = int(end_time.timestamp()) if end_time else _now_ts
        
        # 2. Determine Resolution
        target_res = resolution
        if target_res == 'auto':
            target_res = constants.data.history_period.get_target_resolution(start_time, end_time)

        # Resolution -> Interval (seconds) mapping
        # 'day' maps to 86400, others to their standard seconds
        res_map = {'raw': 1, 'minute': 60, 'hour': 3600, 'day': 86400}
        target_interval = res_map.get(target_res, 60)
        
        # 3. Build TARGETED Query (Single Table based on Resolution)
        # For multi-tier queries (minute/hour), we query both the aggregated table AND raw table
        # to ensure we capture recent data that hasn't been moved to aggregates yet.
        is_all_ifaces = not interface_name or str(interface_name).lower() == "all"
        
        # Map resolution to primary table and columns
        table_map = {
            'raw': ("speed_history_raw", "upload_bytes_sec", "download_bytes_sec"),
            'minute': ("speed_history_minute", "upload_avg", "download_avg"),
            'hour': ("speed_history_hour", "upload_avg", "download_avg"),
            'day': ("speed_history_hour", "upload_avg", "download_avg"),
        }
        
        table, up_col, down_col = table_map.get(target_res, table_map['minute'])
        
        try:
            conn = self._get_read_conn()
            cursor = conn.cursor()
            
            # Time binning calculation
            time_calc = f"CAST(timestamp / {target_interval} AS INTEGER) * {target_interval}"
            
            # Build inner query. For aggregated resolutions, construct a UNION
            # and keep peak speed semantics (MAX) across tiers so timeline
            # changes do not dilute/reshape the same event differently.
            if target_res in ('minute', 'hour', 'day'):
                # Multi-tier merge with explicit peak-preserving logic.
                tier_queries = []
                params = []

                def add_tier_query(table_name: str, up_expr: str, down_expr: str) -> None:
                    q = f"""
                        SELECT
                            {time_calc} as bin_ts,
                            interface_name,
                            {up_expr} as up,
                            {down_expr} as down
                        FROM {table_name}
                        WHERE timestamp BETWEEN ? AND ?
                    """
                    tier_params = [_start_ts, _end_ts]
                    if not is_all_ifaces:
                        q += " AND interface_name = ?"
                        tier_params.append(interface_name)
                    tier_queries.append(q)
                    params.extend(tier_params)

                # Raw keeps exact per-second peaks.
                add_tier_query(constants.data.SPEED_TABLE_RAW, "upload_bytes_sec", "download_bytes_sec")
                # Aggregated tiers use preserved per-bucket maxima.
                add_tier_query(constants.data.SPEED_TABLE_MINUTE, "upload_max", "download_max")

                if target_res in ('hour', 'day'):
                    add_tier_query(constants.data.SPEED_TABLE_HOUR, "upload_max", "download_max")

                union_query = " UNION ALL ".join(tier_queries)
                inner_query = f"""
                    SELECT
                        bin_ts,
                        interface_name,
                        MAX(up) as up,
                        MAX(down) as down
                    FROM ({union_query})
                    GROUP BY bin_ts, interface_name
                """
            else:
                # Raw resolution: single table query
                inner_query = f"""
                    SELECT 
                        {time_calc} as bin_ts, 
                        interface_name, 
                        AVG({up_col}) as up, 
                        AVG({down_col}) as down
                    FROM {table}
                    WHERE timestamp BETWEEN ? AND ?
                """
                params = [_start_ts, _end_ts]
                if not is_all_ifaces:
                    inner_query += " AND interface_name = ?"
                    params.append(interface_name)
                inner_query += " GROUP BY bin_ts, interface_name"
                
            # Outer query: aggregate bins
            if is_all_ifaces:
                outer_query = f"""
                    SELECT bin_ts, COALESCE(SUM(up), 0), COALESCE(SUM(down), 0)
                    FROM ({inner_query})
                    GROUP BY bin_ts
                    ORDER BY bin_ts
                """
            else:
                outer_query = f"""
                    SELECT bin_ts, COALESCE(AVG(up), 0), COALESCE(AVG(down), 0)
                    FROM ({inner_query})
                    GROUP BY bin_ts
                    ORDER BY bin_ts
                """
            
            cursor.execute(outer_query, tuple(params))
            rows = cursor.fetchall()
            self.logger.debug("History query: target_res=%s fetched_rows=%d", target_res, len(rows))
            
            # Convert rows to standard format (Timestamp, Up, Down)
            valid_rows = [row for row in rows if row and row[0] is not None]
            if len(valid_rows) != len(rows):
                self.logger.warning(
                    "Dropping %d invalid graph rows with NULL timestamp (resolution=%s).",
                    len(rows) - len(valid_rows),
                    target_res
                )

            data_points = []
            if return_raw:
                 data_points = [(int(row[0]), float(row[1] or 0.0), float(row[2] or 0.0)) for row in valid_rows]
            else:
                 data_points = [(datetime.fromtimestamp(int(row[0])), float(row[1] or 0.0), float(row[2] or 0.0)) for row in valid_rows]

            # If targeted-table query returned no rows and we targeted an aggregated
            # table (minute/hour/day), fall back to the more comprehensive
            # optimized query in utils.db_utils which unions tiers. This allows
            # freshly-started apps (with only raw data present) to still show
            # historical ranges by reading directly from raw where appropriate.
            if not data_points and target_res != 'raw':
                try:
# [merged]                     from netspeedtray.utils.db_utils import get_speed_history as util_get_speed_history
                    self.logger.debug("Targeted query returned no rows; falling back to unified DB query.")
                    fallback = util_get_speed_history(self.db_worker.db_path, start_time=start_time, end_time=end_time, interface_name=interface_name)
                    self.logger.debug("Fallback unified DB query returned %d rows", len(fallback) if fallback else 0)
                    if fallback:
                        if return_raw:
                            data_points = [(int(dt.timestamp()), up, down) for dt, up, down in fallback]
                        else:
                            data_points = [(dt, up, down) for dt, up, down in fallback]
                except Exception:
                    self.logger.exception("Fallback unified DB query failed.")

            # --- SMART Edge Padding (Zero-Fill) ---
            # If no real data, create evenly-spaced zeros across the timeline.
            # This prevents gap detection from splitting into single-point segments.
            if start_time and end_time:
                duration = (_end_ts - _start_ts)  # seconds
                
                if not data_points:
                    # No real data: Generate synthetic flat baseline
                    # 1 point per hour, min 10, max 100 for performance
                    num_points = min(100, max(10, int(duration / 3600)))
                    interval = duration / max(1, num_points - 1)
                    
                    for i in range(num_points):
                        pt_ts = _start_ts + (i * interval)
                        if return_raw:
                            data_points.append((pt_ts, 0.0, 0.0))
                        else:
                            data_points.append((datetime.fromtimestamp(pt_ts), 0.0, 0.0))
                else:
                    # Has real data: Just ensure edges are covered
                    s_pt = _start_ts if return_raw else start_time
                    e_pt = _end_ts if return_raw else end_time
                    
                    if data_points[0][0] > s_pt:
                        data_points.insert(0, (s_pt, 0.0, 0.0))
                    if data_points[-1][0] < e_pt:
                        data_points.append((e_pt, 0.0, 0.0))
            
            return data_points

        except sqlite3.Error as e:
            self.logger.error("Unified graph query failed: %s", e, exc_info=True)
            return []


    def get_distinct_interfaces(self) -> List[str]:
        """Returns a sorted list of all unique interface names from the database."""
        try:
            conn = self._get_read_conn()
            cursor = conn.cursor()

            # Query all three tables to be comprehensive
            cursor.execute("""
                SELECT DISTINCT interface_name FROM speed_history_raw
                UNION
                SELECT DISTINCT interface_name FROM speed_history_minute
                UNION
                SELECT DISTINCT interface_name FROM speed_history_hour
                ORDER BY interface_name
            """)
            interfaces = [row[0] for row in cursor.fetchall()]
            return interfaces
        except sqlite3.Error as e:
            self.logger.error("Error fetching distinct interfaces: %s", e, exc_info=True)
            return []


    def get_earliest_data_timestamp(self) -> Optional[datetime]:
        """
        Retrieves the earliest data timestamp from the database by querying all tiers.
        """
        self.flush_batch()
        # time.sleep(0.1)  # REMOVED: This was causing a 100ms freeze on the UI thread.
        
        try:
            conn = self._get_read_conn()
            cursor = conn.cursor()

            query = """
                SELECT MIN(earliest_ts) FROM (
                    SELECT MIN(timestamp) as earliest_ts FROM speed_history_raw
                    UNION ALL
                    SELECT MIN(timestamp) as earliest_ts FROM speed_history_minute
                    UNION ALL
                    SELECT MIN(timestamp) as earliest_ts FROM speed_history_hour
                ) WHERE earliest_ts IS NOT NULL;
            """
            cursor.execute(query)
            result = cursor.fetchone()
            
            if result and result[0] is not None:
                earliest_ts = int(result[0])
                return datetime.fromtimestamp(earliest_ts)

        except sqlite3.Error as e:
            self.logger.error("Failed to retrieve the earliest timestamp from database: %s", e, exc_info=True)

        return None


    def cleanup(self) -> None:
        """Flushes final data and cleanly stops the database worker thread."""
        self.logger.info("Cleaning up WidgetState...")
        self.batch_persist_timer.stop()
        self.maintenance_timer.stop()
        self.flush_batch()

        # Close persistent read connections
        with self._read_conns_lock:
            for tid, conn in self._read_conns.items():
                try:
                    conn.close()
                except:
                    pass
            self._read_conns.clear()

        self.db_worker.stop()
        # Only wait for the thread if it was actually running
        if self.db_worker.isRunning():
            self.db_worker.wait(2000) # Wait up to 2 seconds for the thread to finish


    def _get_max_history_points(self) -> int:
        """Calculates max points for the in-memory deque based on config."""
        try:
            history_minutes = self.config.get("history_minutes", 30)
            update_rate_sec = self.config.get("update_rate", 1.0)
            if update_rate_sec <= 0: update_rate_sec = 1.0
            
            points = int(round((history_minutes * 60) / update_rate_sec))
            return max(10, min(points, 5000))

        except Exception as e:
            self.logger.error("Error calculating max history points: %s. Using default.", e)
            return 1800

          
    def apply_config(self, config: Dict[str, Any]) -> None:
        """Apply updated configuration and adjust state."""
        self.logger.debug("Applying new configuration to WidgetState...")
        self.config = config.copy()
        new_max_points = self._get_max_history_points()

        if new_max_points != self.max_history_points:
            self.max_history_points = new_max_points
            self.in_memory_history = deque(self.in_memory_history, maxlen=self.max_history_points)
            self.aggregated_history = deque(self.aggregated_history, maxlen=self.max_history_points)
            self.logger.debug("In-memory speed history capacity updated to %d points.", self.max_history_points)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/timer_manager.py
# ═════════════════════════════════════════════════════════════════════════

"""
Timer management module for NetSpeedTray.

This module defines the `SpeedTimerManager` class, which manages the timer for periodic
network speed updates in the NetSpeedTray application. Key responsibilities include:
- Creating and configuring a repeating QTimer for speed updates.
- Starting, stopping, and updating the timer's interval based on configuration.
- Emitting the `stats_updated` signal to trigger speed updates in the application.
- Supporting connection and disconnection of slots to the timer's timeout signal.

The class uses constants from `constants.timers` for interval constraints and
`constants.config.defaults` for the default update rate. It relies on `timer_utils.py` for
low-level timer creation, interval calculation, and cleanup operations.

For generic timer utilities (e.g., creating timers for other purposes), use the functions
in `timer_utils.py`.
"""

import logging
from typing import Dict, Any, Optional, Callable

from PyQt6.QtCore import QTimer, QObject, pyqtSignal

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.timer_utils import calculate_timer_interval, create_timer, cleanup_timer  # Import utilities


class SpeedTimerManager(QObject):
    """
    Manages the timer for periodic network speed updates in NetSpeedTray.

    Responsibilities include:
    - Initializing a repeating QTimer for speed updates with a configurable interval.
    - Providing methods to start, stop, and update the timer's interval.
    - Emitting the `stats_updated` signal to trigger speed updates in the application.
    - Supporting connection and disconnection of slots to the timer's timeout signal.

    The timer interval is constrained by `MINIMUM_INTERVAL_MS` (500ms) and
    `constants.timers.MAXIMUM_UPDATE_RATE_SECONDS`, and the default update rate is sourced
    from `constants.config.defaults.DEFAULT_UPDATE_RATE`.

    Signals:
        stats_updated: Emitted periodically based on the speed timer interval to trigger
            speed updates.
    """
    stats_updated = pyqtSignal()
    MINIMUM_INTERVAL_MS = 500  # Enforce 500ms minimum interval


    def __init__(self, config: Dict[str, Any], parent: Optional[QObject] = None) -> None:
        """
        Initialize the SpeedTimerManager with the given configuration.

        Sets up the speed timer with an interval derived from the `update_rate` in the config.
        The timer is not started automatically; use `start_timer()` to begin updates.

        Args:
            config: The application configuration dictionary containing the `update_rate` (in seconds).
            parent: The parent QObject, typically the main application widget (e.g., NetworkSpeedWidget).

        Raises:
            ValueError: If the configuration provides an invalid update rate.
            RuntimeError: If timer creation fails due to Qt or system issues.
        """
        super().__init__(parent)
        self.logger = logging.getLogger(f"NetSpeedTray.{self.__class__.__name__}")
        self.config = config
        self.timers: Dict[str, QTimer] = {}

        # --- Initialize the Speed Timer ---
        self.logger.debug("Initializing speed timer...")
        try:
            self._init_timers()
            self.logger.debug("SpeedTimerManager initialized successfully")
        except Exception as e:
            self.logger.critical("Failed to initialize SpeedTimerManager: %s", e, exc_info=True)
            raise


    def connect_timer(self, slot: Callable) -> bool:
        """
        Connects a slot function to the speed timer's timeout signal.

        Args:
            slot: The callable function or method to connect.

        Returns:
            bool: True if connection was successful or slot was already connected, False otherwise.
        """
        try:
            self.timers["speed"].timeout.connect(slot)
            self.logger.debug("Connected slot %s to speed timer", getattr(slot, '__name__', repr(slot)))
            return True
        except Exception as e:
            self.logger.error("Error connecting slot %s to speed timer: %s", getattr(slot, '__name__', repr(slot)), e)
            return False


    def disconnect_timer(self, slot: Callable) -> bool:
        """
        Disconnects a slot function from the speed timer's timeout signal.

        Args:
            slot: The callable function or method to disconnect.

        Returns:
            bool: True if disconnection seemed successful, False otherwise.
        """
        try:
            self.timers["speed"].timeout.disconnect(slot)
            self.logger.debug("Disconnected slot %s from speed timer", getattr(slot, '__name__', repr(slot)))
            return True
        except TypeError:
            self.logger.warning("Slot %s was likely not connected to speed timer, cannot disconnect.", getattr(slot, '__name__', repr(slot)))
            return True
        except Exception as e:
            self.logger.error("Error disconnecting slot %s from speed timer: %s", getattr(slot, '__name__', repr(slot)), e)
            return False


    def start_timer(self) -> None:
        """
        Starts the speed timer if it exists and is not already active.
        """
        if "speed" in self.timers and not self.timers["speed"].isActive():
            self.timers["speed"].start()
            self.logger.debug("Started speed timer")


    def stop_timer(self) -> None:
        """
        Stops the speed timer if it exists and is active.
        """
        if "speed" in self.timers and self.timers["speed"].isActive():
            self.timers["speed"].stop()
            self.logger.debug("Stopped speed timer")


    def update_interval(self, interval_ms: int) -> None:
        """
        Updates the interval of the speed timer, ensuring it meets the minimum.

        Args:
            interval_ms: The desired interval in milliseconds.
        """
        if "speed" not in self.timers:
            self.logger.warning("Cannot update interval: 'speed' timer has been cleaned up.")
            return

        actual_interval = max(interval_ms, self.MINIMUM_INTERVAL_MS)
        if actual_interval != interval_ms:
            self.logger.warning(
                "Requested interval %dms for speed timer is below minimum (%dms). Using minimum.",
                interval_ms, self.MINIMUM_INTERVAL_MS
            )
        if self.timers["speed"].interval() != actual_interval:
            was_active = self.timers["speed"].isActive()
            if was_active:
                self.timers["speed"].stop()
            self.timers["speed"].setInterval(actual_interval)
            if was_active:
                self.timers["speed"].start()
            self.logger.debug("Updated speed timer interval to %dms", actual_interval)


    def update_speed_rate(self, update_rate: float) -> None:
        """
        Updates the speed timer's interval based on the desired rate in seconds.

        Args:
            update_rate: The desired update rate in seconds (0 for smart mode).

        Raises:
            ValueError: If the update rate is negative or exceeds the maximum allowed value.
        """
        self.logger.debug("Updating speed timer rate to %.2f seconds", update_rate)
        # Validate update_rate
        if update_rate < 0:
            self.logger.error("Update rate cannot be negative: %.2f", update_rate)
            raise ValueError(f"Update rate cannot be negative: {update_rate}")
        max_update_rate = constants.timers.MAXIMUM_UPDATE_RATE_SECONDS
        if update_rate > max_update_rate and update_rate != 0:  # Allow 0 for smart mode
            self.logger.warning(
                "Update rate %.2fs exceeds maximum allowed (%.2fs). Clamping to maximum.",
                update_rate, max_update_rate
            )
            update_rate = max_update_rate

        try:
            interval_ms = calculate_timer_interval(update_rate)  # Use timer_utils
            self.update_interval(interval_ms)
            self.logger.debug("Speed timer interval updated via rate %.2fs to %dms", update_rate, interval_ms)
        except ValueError as e:
            self.logger.error("Invalid update rate provided for speed timer: %s", e)
            raise
        except Exception as e:
            self.logger.error("Unexpected error updating speed timer rate: %s", e, exc_info=True)
            raise


    def _init_timers(self) -> None:
        """
        Initializes the speed timer with the configured interval.

        Ensures the interval is at least MINIMUM_INTERVAL_MS (500ms) for performance.

        Raises:
            ValueError: If the configuration provides an invalid update rate.
            RuntimeError: If timer creation fails due to Qt or system issues.
        """
        try:
            initial_speed_rate = self.config.get("update_rate", constants.config.defaults.DEFAULT_UPDATE_RATE)
            speed_interval = calculate_timer_interval(initial_speed_rate)
            # Enforce minimum interval
            speed_interval = max(speed_interval, self.MINIMUM_INTERVAL_MS)
            self.timers["speed"] = create_timer(self, self.stats_updated.emit, speed_interval)
            self.logger.debug("Successfully initialized speed timer with interval %dms", speed_interval)
        except ValueError as e:
            self.logger.error("Invalid update rate in configuration: %s", e)
            raise ValueError(f"Failed to initialize speed timer due to invalid update rate: {e}") from e
        except Exception as e:
            self.logger.error("Failed to initialize speed timer: %s", e, exc_info=True)
            raise RuntimeError(f"Failed to initialize speed timer: {e}") from e


    def cleanup(self) -> None:
        """
        Stops and cleans up the speed timer gracefully.
        """
        self.logger.debug("Cleaning up speed timer...")
        if "speed" in self.timers:
            cleanup_timer(self.timers["speed"])
            del self.timers["speed"]
        self.logger.debug("Speed timer cleanup completed")

# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/position_manager.py
# ═════════════════════════════════════════════════════════════════════════

"""
Core Position Manager for NetworkSpeedTray.

This module consolidates all widget positioning logic, including:
1. Calculation of optimal positions relative to the taskbar.
2. Active monitoring of position drift.
3. specific monitoring of tray geometry changes (Smart Polling).
4. Handling of drag constraints.
"""

import logging
from dataclasses import dataclass
from typing import Optional, Tuple, List, Protocol, runtime_checkable, Dict, Any, TYPE_CHECKING
import math
import ctypes
from ctypes import wintypes
import win32con
import win32gui

from PyQt6.QtCore import QObject, QTimer, QPoint, QRect, QSize, pyqtSlot
from PyQt6.QtGui import QFontMetrics, QScreen
from PyQt6.QtWidgets import QApplication, QWidget

# [merged] from netspeedtray import constants
# We import taskbar_utils for low-level detection
# [merged] from netspeedtray.utils import taskbar_utils
# [merged] from netspeedtray.utils.taskbar_utils import TaskbarInfo, get_taskbar_info, is_small_taskbar

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged] 
# Logger Setup
logger = logging.getLogger("NetSpeedTray.Core.PositionManager")


# Protocols
@runtime_checkable
class PositionAwareProtocol(Protocol):
    """
    Defines the interface required by PositionManager for interacting with the widget.
    """
    def move(self, x: int, y: int) -> None: ...
    def width(self) -> int: ...
    def height(self) -> int: ...
    def pos(self) -> QPoint: ...
    def size(self) -> QSize: ...
    def isVisible(self) -> bool: ...


# Data Classes
@dataclass(frozen=True, slots=True)
class ScreenPosition:
    """Represents an immutable screen position using logical pixel coordinates."""
    x: int
    y: int


@dataclass(slots=True)
class WindowState:
    """Encapsulates configuration and references needed for position calculations."""
    config: Dict[str, Any]
    widget: PositionAwareProtocol
    taskbar_info: Optional[TaskbarInfo] = None
    font_metrics: Optional[QFontMetrics] = None


class ScreenUtils:
    """Provides static utility methods for screen-related operations using Qt."""
    @staticmethod
    def find_screen_for_point(point: QPoint) -> Optional[QScreen]:
        """
        Finds the QScreen that contains the given point (logical coordinates).
        """
        return QApplication.screenAt(point)

    @staticmethod
    def find_screen_for_rect(rect: QRect) -> Optional[QScreen]:
        """
        Finds the QScreen that contains the center of the given QRect (logical coordinates).
        """
        return QApplication.screenAt(rect.center())


    @staticmethod
    def validate_position(x: int, y: int, widget_size: Tuple[int, int], screen: QScreen) -> ScreenPosition:
        """
        Adjusts a desired position to ensure the widget remains fully within the given screen's full geometry.
        """
        try:
            screen_rect: QRect = screen.geometry()
            widget_width, widget_height = widget_size

            valid_x = max(screen_rect.left(), min(x, screen_rect.right() - widget_width + 1))
            valid_y = max(screen_rect.top(), min(y, screen_rect.bottom() - widget_height + 1))

            if valid_x != x or valid_y != y:
                logger.debug("Position (%s,%s) validated to (%s,%s) using full geometry for screen '%s'",
                             x, y, valid_x, valid_y, screen.name())

            return ScreenPosition(valid_x, valid_y)

        except Exception as e:
            logger.error("Error validating position (%s,%s) on screen '%s': %s", x, y, screen.name(), e, exc_info=True)
            return ScreenPosition(x, y)

    @staticmethod
    def is_position_valid(x: int, y: int, widget_size: Tuple[int, int], screen: QScreen) -> bool:
        """Checks if a given position is at least partially visible on the specified screen."""
        try:
            screen_rect: QRect = screen.geometry()
            widget_width, widget_height = widget_size
            widget_rect = QRect(x, y, widget_width, widget_height)
            return screen_rect.intersects(widget_rect)
        except Exception as e:
            logger.error("Error checking position validity: %s", e, exc_info=True)
            return False


class PositionCalculator:
    """Calculates the optimal widget position relative to a specified taskbar."""
    
    def __init__(self) -> None:
        self._last_drag_log_time: float = 0.0

    def calculate_position(self, taskbar_info: TaskbarInfo, widget_size: Tuple[int, int], config: Dict[str, Any]) -> ScreenPosition:
        """
        Calculates the widget's optimal position based on taskbar edge and tray location.
        
        Args:
            taskbar_info: TaskbarInfo object with position/edge information
            widget_size: Tuple of (width, height) in pixels
            config: Configuration dictionary with positioning options
            
        Returns:
            ScreenPosition with calculated x, y coordinates
            
        Raises:
            ValueError: If inputs are invalid/malformed
        """
        try:
            # Input validation
            if taskbar_info is None:
                raise ValueError("taskbar_info cannot be None")
            if not isinstance(widget_size, (tuple, list)) or len(widget_size) != 2:
                raise ValueError(f"widget_size must be a tuple of (width, height), got {widget_size}")
            if not all(isinstance(d, int) and d > 0 for d in widget_size):
                raise ValueError(f"widget_size dimensions must be positive integers, got {widget_size}")
            if config is None or not isinstance(config, dict):
                raise ValueError(f"config must be a dictionary, got {config}")
            
            # Fallback for invalid taskbar
            if taskbar_info.hwnd == 0:
                logger.warning("Calculation requested for fallback taskbar. Using safe fallback.")
                return self._get_safe_fallback_position(widget_size)

            edge = taskbar_info.get_edge_position()
            screen = taskbar_info.get_screen()
            if not screen:
                raise RuntimeError("No associated QScreen found for taskbar.")

            dpi_scale = taskbar_info.dpi_scale if taskbar_info.dpi_scale > 0 else 1.0
            widget_width, widget_height = widget_size

            # Clamp widget size to reasonable bounds (scaled for DPI) to prevent off-screen/huge widgets
            ui_widget = getattr(constants.ui, 'widget', None)
            if ui_widget:
                max_width = int(ui_widget.MAX_WIDGET_WIDTH_PX * dpi_scale)
                max_height = int(ui_widget.MAX_WIDGET_HEIGHT_PX * dpi_scale)
                # Clamp width
                if widget_width > max_width:
                    logger.warning(
                        "Widget width %s exceeds max %spx (DPI-scaled). Clamping to prevent off-screen positioning.",
                        widget_width, max_width
                    )
                    widget_width = max_width
                # Clamp height
                if widget_height > max_height:
                    logger.warning(
                        "Widget height %s exceeds max %spx (DPI-scaled). Clamping to prevent off-screen positioning.",
                        widget_height, max_height
                    )
                    widget_height = ui_widget.MAX_WIDGET_HEIGHT_PX

            # Use possibly-clamped size for subsequent calculations
            widget_size = (widget_width, widget_height)

            x, y = 0, 0
            
            if edge in (constants.taskbar.edge.BOTTOM, constants.taskbar.edge.TOP):
                # Horizontal taskbar: calculate Y position (centered in taskbar gap)
                x, y = self._calculate_horizontal_position(taskbar_info, widget_size, config, dpi_scale)
            elif edge in (constants.taskbar.edge.LEFT, constants.taskbar.edge.RIGHT):
                # Vertical taskbar: calculate X position (centered in taskbar gap)
                x, y = self._calculate_vertical_position(taskbar_info, widget_size, config, dpi_scale)
            else:
                return self._get_safe_fallback_position(widget_size)

            return ScreenUtils.validate_position(x, y, widget_size, screen)

        except ValueError as e:
            logger.error("Invalid parameter in position calculation: %s", e, exc_info=True)
            return self._get_safe_fallback_position(widget_size)
        except Exception as e:
            logger.error("Error calculating position: %s", e, exc_info=True)
            return self._get_safe_fallback_position(widget_size)

    def _calculate_horizontal_position(self, taskbar_info: TaskbarInfo, widget_size: Tuple[int, int], 
                                       config: Dict[str, Any], dpi_scale: float) -> Tuple[int, int]:
        """
        Calculate position for horizontal (top/bottom) taskbar.
        
        Returns:
            (x, y) tuple with calculated position
            
        For horizontal taskbars:
        - Y position: centered vertically in the taskbar gap
        - X position: aligned to right edge (near system tray)
        """
        widget_width, widget_height = widget_size
        
        # Use screen available geometry to find the TRUE visible taskbar region (Fixes #104/PR #110)
        screen = taskbar_info.get_screen()
        full_geom = screen.geometry()
        avail_geom = screen.availableGeometry()
        if not isinstance(avail_geom, QRect):
            avail_geom = full_geom
        
        edge = taskbar_info.get_edge_position()
        
        if edge == constants.taskbar.edge.BOTTOM:
            # Visible taskbar is the space below available geometry
            visible_tb_height = full_geom.bottom() - avail_geom.bottom()
            y_origin = avail_geom.bottom() + 1
            if visible_tb_height <= 0:
                visible_tb_height = (taskbar_info.rect[3] - taskbar_info.rect[1]) / dpi_scale
                y_origin = taskbar_info.rect[1] / dpi_scale
        elif edge == constants.taskbar.edge.TOP:
            # Visible taskbar is the space above available geometry
            visible_tb_height = avail_geom.top() - full_geom.top()
            y_origin = full_geom.top()
            if visible_tb_height <= 0:
                visible_tb_height = (taskbar_info.rect[3] - taskbar_info.rect[1]) / dpi_scale
                y_origin = taskbar_info.rect[1] / dpi_scale
        else:
            # Fallback to rect-based if we're not sure
            visible_tb_height = (taskbar_info.rect[3] - taskbar_info.rect[1]) / dpi_scale
            y_origin = taskbar_info.rect[1] / dpi_scale

        # Calculate Y: center widget vertically in the *visible* taskbar gap
        y_center = y_origin + (visible_tb_height - widget_height) / 2.0
        y = round(y_center)
        
        # Calculate X: align to right (system tray side) with offset.
        # right_boundary is the left edge of the tray/notification area when available.
        tray_rect = taskbar_info.get_tray_rect()
        right_boundary = round(tray_rect[0] / dpi_scale) if tray_rect else (full_geom.right() + 1)

        # left_boundary is the right edge of the task list/app-icons region when available.
        tasklist_rect = taskbar_info.tasklist_rect
        left_boundary = round(tasklist_rect[2] / dpi_scale) if tasklist_rect else full_geom.left()

        offset = config.get('tray_offset_x', constants.config.defaults.DEFAULT_TRAY_OFFSET_X)
        x = round(right_boundary - widget_width - offset)
        
        # Safety check: don't overlap with app icons on left
        if x < left_boundary:
            logger.warning("Calculated position overlaps app icons; snapping to safe zone.")
            x = round(left_boundary + constants.layout.DEFAULT_PADDING)
        
        return x, y

    def _calculate_vertical_position(self, taskbar_info: TaskbarInfo, widget_size: Tuple[int, int],
                                     config: Dict[str, Any], dpi_scale: float) -> Tuple[int, int]:
        """
        Calculate position for vertical (left/right) taskbar.
        
        Returns:
            (x, y) tuple with calculated position
            
        For vertical taskbars:
        - X position: centered horizontally in the taskbar gap
        - Y position: aligned to bottom edge (near system tray)
        """
        widget_width, widget_height = widget_size
        
        # Use screen available geometry to find the TRUE visible taskbar region (Fixes #104/PR #110)
        screen = taskbar_info.get_screen()
        full_geom = screen.geometry()
        avail_geom = screen.availableGeometry()
        if not isinstance(avail_geom, QRect):
            avail_geom = full_geom
        
        edge = taskbar_info.get_edge_position()
        
        if edge == constants.taskbar.edge.RIGHT:
            # Visible taskbar is the space to the right of available geometry
            visible_tb_width = full_geom.right() - avail_geom.right()
            x_origin = avail_geom.right() + 1
            if visible_tb_width <= 0:
                visible_tb_width = (taskbar_info.rect[2] - taskbar_info.rect[0]) / dpi_scale
                x_origin = taskbar_info.rect[0] / dpi_scale
        else: # LEFT
            # Visible taskbar is the space to the left of available geometry
            visible_tb_width = avail_geom.left() - full_geom.left()
            x_origin = full_geom.left()
            if visible_tb_width <= 0:
                visible_tb_width = (taskbar_info.rect[2] - taskbar_info.rect[0]) / dpi_scale
                x_origin = taskbar_info.rect[0] / dpi_scale
            
        # Calculate X: center widget horizontally in taskbar gap
        x_center = x_origin + (visible_tb_width - widget_width) / 2.0
        x = round(x_center)
        
        # Calculate Y: align to bottom (system tray side) with offset.
        tray_rect = taskbar_info.get_tray_rect()
        bottom_boundary = round(tray_rect[1] / dpi_scale) if tray_rect else (full_geom.bottom() + 1)

        offset_y = config.get('tray_offset_y', constants.config.defaults.DEFAULT_TRAY_OFFSET_Y)
        y = round(bottom_boundary - widget_height - offset_y)

        # Safety check: avoid overlapping top-side icons on vertical taskbars.
        tasklist_rect = taskbar_info.tasklist_rect
        top_boundary = round(tasklist_rect[3] / dpi_scale) if tasklist_rect else full_geom.top()
        if y < top_boundary:
            logger.warning("Calculated position overlaps taskbar icons; snapping to safe zone.")
            y = round(top_boundary + constants.layout.DEFAULT_PADDING)
        
        return x, y

    def _get_safe_fallback_position(self, widget_size: Tuple[int, int]) -> ScreenPosition:
        """Provides a default fallback position (bottom-right of primary screen)."""
        try:
            primary_screen: Optional[QScreen] = QApplication.primaryScreen()
            if not primary_screen:
                return ScreenPosition(0, 0)

            screen_rect: QRect = primary_screen.availableGeometry()
            widget_width, widget_height = widget_size
            ui_widget = getattr(constants.ui, 'widget', None)
            margin_px = ui_widget.SCREEN_EDGE_MARGIN_PX if ui_widget else 10

            fallback_x = screen_rect.right() - widget_width - margin_px
            fallback_y = screen_rect.bottom() - widget_height - margin_px

            return ScreenPosition(
                max(screen_rect.left(), fallback_x),
                max(screen_rect.top(), fallback_y)
            )
        except Exception:
            return ScreenPosition(0, 0)

    def constrain_drag_position(self, desired_pos: QPoint, taskbar_info: TaskbarInfo, widget_size_q: QSize) -> Optional[QPoint]:
        """Constrains a desired widget position during dragging to the 'safe zone'."""
        try:
            screen = taskbar_info.get_screen()
            if not screen:
                return None

            widget_width, widget_height = widget_size_q.width(), widget_size_q.height()
            edge = taskbar_info.get_edge_position()
            dpi_scale = taskbar_info.dpi_scale if taskbar_info.dpi_scale > 0 else 1.0

            if edge in (constants.taskbar.edge.BOTTOM, constants.taskbar.edge.TOP):
                # Horizontal Constraint — center on visible taskbar area
                screen_obj = taskbar_info.get_screen()
                if screen_obj and edge == constants.taskbar.edge.BOTTOM:
                    vis_top = screen_obj.availableGeometry().bottom() + 1
                    vis_bot = screen_obj.geometry().bottom() + 1
                elif screen_obj and edge == constants.taskbar.edge.TOP:
                    vis_top = screen_obj.geometry().top()
                    vis_bot = screen_obj.availableGeometry().top()
                else:
                    vis_top = round(taskbar_info.rect[1] / dpi_scale)
                    vis_bot = round(taskbar_info.rect[3] / dpi_scale)
                fixed_y = round((vis_top + vis_bot) / 2.0 - widget_height / 2.0)
                
                right_boundary = (round(taskbar_info.get_tray_rect()[0] / dpi_scale) - widget_width) if taskbar_info.get_tray_rect() else (screen.geometry().right() - widget_width)
                left_boundary = (round(taskbar_info.tasklist_rect[2] / dpi_scale) + constants.layout.DEFAULT_PADDING) if taskbar_info.tasklist_rect else screen.geometry().left()
                
                constrained_x = max(left_boundary, min(desired_pos.x(), right_boundary))
                return QPoint(constrained_x, fixed_y)

            elif edge in (constants.taskbar.edge.LEFT, constants.taskbar.edge.RIGHT):
                # Vertical Constraint
                tb_left_log = round(taskbar_info.rect[0] / dpi_scale)
                tb_width_log = round((taskbar_info.rect[2] - taskbar_info.rect[0]) / dpi_scale)
                fixed_x = tb_left_log + (tb_width_log - widget_width) // 2
                
                # Keep within the safe zone, but allow bottom-alignment as calculated choice
                bottom_boundary = (round(taskbar_info.get_tray_rect()[1] / dpi_scale) - widget_height - constants.layout.DEFAULT_PADDING) if taskbar_info.get_tray_rect() else (screen.geometry().bottom() - widget_height)
                top_boundary = (round(taskbar_info.tasklist_rect[3] / dpi_scale) + constants.layout.DEFAULT_PADDING) if taskbar_info.tasklist_rect else screen.geometry().top()
                
                constrained_y = max(top_boundary, min(desired_pos.y(), bottom_boundary))
                return QPoint(fixed_x, constrained_y)
            
            return desired_pos

        except Exception as e:
            logger.error("Error dragging constraint: %s", e, exc_info=True)
            return None


class PositionManager(QObject):
    """
    Orchestrates all positioning logic, including calculation, application,
    and active monitoring of system changes.
    """
    
    def __init__(self, window_state: WindowState, parent: Optional[QObject] = None) -> None:
        super().__init__(parent)
        self._state = window_state
        self._calculator = PositionCalculator()
        
        # Internal State
        self._last_tray_rect: Optional[Tuple[int, int, int, int]] = None
        self._last_applied_geometry: Optional[QRect] = None
        self._taskbar_lost_count: int = 0
        
        # Timers
        self._tray_watcher_timer = QTimer(self)
        self._tray_watcher_timer.timeout.connect(self._check_for_tray_changes)
        
        logger.debug("Core PositionManager initialized.")

    def start_monitoring(self) -> None:
        """Starts the periodic tray watcher."""
        if not self._tray_watcher_timer.isActive():
            self._tray_watcher_timer.start(10000) # Check every 10s
            logger.debug("PositionManager monitoring started.")

    def stop_monitoring(self) -> None:
        """Stops the periodic tray watcher."""
        self._tray_watcher_timer.stop()
        logger.debug("PositionManager monitoring stopped.")

    @pyqtSlot()
    def update_position(self, fresh_taskbar_info: Optional[TaskbarInfo] = None) -> None:
        """
        Main entry point to update the widget's position.
        Uses fresh taskbar info if provided, otherwise fetches it — honoring
        the `preferred_monitor` setting (#72) when present.
        """
        try:
            if fresh_taskbar_info:
                self._state.taskbar_info = fresh_taskbar_info
            else:
                preferred = self._state.config.get('preferred_monitor')
                self._state.taskbar_info = get_taskbar_info(preferred_screen_name=preferred)

            if self._apply_saved_position():
                return

            if self._apply_calculated_position():
                pass # success
            else:
                logger.warning("Failed to calculate position.")
        except Exception as e:
            logger.error("Error updating position: %s", e, exc_info=True)

    def _apply_saved_position(self) -> bool:
        """Applies saved position if 'free_move' is enabled.

        Multi-monitor aware: the saved coordinates are looked up against the
        screen they actually belong to via QApplication.screenAt(), not the
        primary screen's taskbar. If the saved monitor has been disconnected,
        falls through to the calculated position so the widget appears near
        the tray instead of off-screen. Fixes #133.
        """
        if not self._state.config.get('free_move', False):
            return False

        saved_x = self._state.config.get('position_x')
        saved_y = self._state.config.get('position_y')

        if not isinstance(saved_x, int) or not isinstance(saved_y, int):
            return False

        widget_width = self._state.widget.width()
        widget_height = self._state.widget.height()
        widget_size = (widget_width, widget_height)

        # Defensive: if the widget hasn't been laid out yet, its width/height
        # report 0. A zero-size widget centered at (saved_x, saved_y) would land
        # in screenAt() lookup at the top-left corner, which could be on a
        # *different* screen than the actual widget will eventually occupy.
        # Fall through to the calculated position; a follow-up update_position()
        # after layout completes will retry with valid dimensions.
        if widget_width <= 0 or widget_height <= 0:
            logger.debug(
                "Widget size not yet known (w=%s, h=%s); deferring saved-position restore.",
                widget_width, widget_height,
            )
            return False

        # Use the widget's center to identify which monitor the saved position
        # belongs to. This handles the case where the user drags the widget to
        # a secondary screen — the primary-screen taskbar in self._state would
        # otherwise reject coordinates that are perfectly valid on monitor 2.
        center = QPoint(saved_x + widget_width // 2, saved_y + widget_height // 2)
        screen = QApplication.screenAt(center)

        if screen is None:
            logger.info(
                "Saved free-move position (%s,%s) is on a disconnected monitor; "
                "falling back to calculated position.",
                saved_x, saved_y,
            )
            return False

        clamped = ScreenUtils.validate_position(saved_x, saved_y, widget_size, screen)
        if (clamped.x, clamped.y) != (saved_x, saved_y):
            logger.info(
                "Clamped saved free-move position (%s,%s) onto screen '%s' -> (%s,%s).",
                saved_x, saved_y, screen.name(), clamped.x, clamped.y,
            )
        else:
            logger.info(
                "Restored saved free-move position (%s,%s) on screen '%s'.",
                saved_x, saved_y, screen.name(),
            )
        self._apply_geometry(clamped.x, clamped.y)
        return True

    def _apply_calculated_position(self) -> bool:
        """Calculates and applies position based on taskbar rules."""
        target_pos = self.get_calculated_position()
        if target_pos:
            self._apply_geometry(target_pos.x, target_pos.y)
            return True
        return False

    def _apply_geometry(self, x: int, y: int) -> None:
        """Moves the widget with geometry debouncing to prevent redundant OS calls."""
        # Note: We use QRect to track both position and size, as a size change 
        # (calculated in layout.py) should also invalidate the debounce.
        new_rect = QRect(x, y, self._state.widget.width(), self._state.widget.height())
        
        if self._last_applied_geometry == new_rect:
            return

        # Double check against current actual position to avoid even one redundant call
        # if the widget was moved by external means but matches our target.
        if self._state.widget.pos() == QPoint(x, y):
            self._last_applied_geometry = new_rect
            return

        self._state.widget.move(x, y)
        self._last_applied_geometry = new_rect
        logger.debug("Widget geometry updated to: %s", new_rect)

    def get_calculated_position(self) -> Optional[ScreenPosition]:
        """Returns the intended position without moving the widget."""
        if not self._state.taskbar_info or not self._state.widget:
            return None
            
        widget_size = (self._state.widget.width(), self._state.widget.height())
        if widget_size[0] <= 0:
            return None

        return self._calculator.calculate_position(
            self._state.taskbar_info,
            widget_size,
            self._state.config
        )

    @pyqtSlot()
    def _check_for_tray_changes(self) -> None:
        """Checks if the system tray geometry has changed (Stub for smart polling)."""
        if self._state.config.get("free_move", False) or not self._state.widget.isVisible():
            return

        try:
            # We re-fetch info here to be accurate, honoring preferred monitor.
            preferred = self._state.config.get('preferred_monitor')
            tb_info = get_taskbar_info(preferred_screen_name=preferred)
            if not tb_info:
                return

            current_tray_rect = tb_info.get_tray_rect()
            
            if self._last_tray_rect is None:
                self._last_tray_rect = current_tray_rect
                return

            if self._last_tray_rect != current_tray_rect:
                logger.debug("Tray geometry changed. Triggering reposition.")
                self.update_position(fresh_taskbar_info=tb_info)
                self._last_tray_rect = current_tray_rect

        except Exception as e:
            logger.error("Error checking tray changes: %s", e)

    def constrain_drag(self, pos: QPoint) -> QPoint:
        """
        Helper for InputHandler to constrain dragging.
        """
        if not self._state.taskbar_info:
             preferred = self._state.config.get('preferred_monitor')
             self._state.taskbar_info = get_taskbar_info(preferred_screen_name=preferred)

        # FIX for #87: specific check for Free Move
        if self._state.config.get("free_move", False):
            # If Free Move is enabled, only constrain to screen bounds (prevent total loss)
            # FIX for #102: Use the screen at the drag destination, not the taskbar's screen
            # This allows the widget to be dragged freely across all connected monitors
            screen = QApplication.screenAt(pos)
            if not screen:
                # Fallback to taskbar screen if no screen found at pos (shouldn't happen)
                screen = self._state.taskbar_info.get_screen() if self._state.taskbar_info else None
            
            if screen:
                widget_size = (self._state.widget.width(), self._state.widget.height())
                validated = ScreenUtils.validate_position(pos.x(), pos.y(), widget_size, screen)
                return QPoint(validated.x, validated.y)
            return pos

        # Otherwise, snap/constrain to taskbar
        res = self._calculator.constrain_drag_position(
            pos, 
            self._state.taskbar_info, 
            self._state.widget.size()
        )
        return res if res else pos

    def reset_to_default(self) -> None:
        """
        Resets the widget to its default position by clearing explicit position Config
        and triggering a recalculation.
        """
        self._state.config['position_x'] = None
        self._state.config['position_y'] = None
        # We rely on the caller (Widget) to persist this config change to disk if needed.
        self.update_position()
        self.ensure_topmost()

    def ensure_topmost(self) -> None:
        """
        Uses the Windows API to forcefully re-assert the widget's topmost status.
        Uses the 're-promotion' technique (NOTOPMOST -> TOPMOST) to fix 'stuck' Z-order.
        """
        try:
            hwnd = int(self._state.widget.winId())
            if not win32gui.IsWindow(hwnd):
                return

            # 1. Temporarily drop topmost (but keep position)
            win32gui.SetWindowPos(
                hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0,
                win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE
            )

            # 2. Re-assert topmost
            win32gui.SetWindowPos(
                hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0,
                win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE
            )
        except Exception as e:
            logger.error("Failed to ensure topmost status: %s", e)

    @pyqtSlot()
    def enforce_topmost_status(self) -> None:
        """
        Periodically ensures the widget's topmost status.
        """
        if self._state.widget.isVisible():
            self.ensure_topmost()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/input_handler.py
# ═════════════════════════════════════════════════════════════════════════

"""
Input Handler for NetworkSpeedTray.

This module encapsulates all mouse and keyboard interaction logic, separating it
from the main widget processing. It handles:
1. Dragging operations (start, move, end).
2. Context menu triggers.
3. interactions (e.g., Double-Click to open Graph).
"""

import logging
from typing import Optional, TYPE_CHECKING
from PyQt6.QtCore import QObject, QPoint, Qt
from PyQt6.QtGui import QMouseEvent
from PyQt6.QtWidgets import QApplication

# [merged] from netspeedtray import constants

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged]     from netspeedtray.core.position_manager import PositionManager
# [merged]     from netspeedtray.core.tray_manager import TrayIconManager
# [merged] 
class InputHandler(QObject):
    """
    Handles mouse and keyboard input for the NetworkSpeedWidget.
    """
    def __init__(self, 
                 widget: 'NetworkSpeedWidget', 
                 position_manager: 'PositionManager',
                 tray_manager: 'TrayIconManager') -> None:
        super().__init__(widget)
        self.widget = widget
        self.position_manager = position_manager
        self.tray_manager = tray_manager
        self.logger = logging.getLogger("NetSpeedTray.Core.InputHandler")
        
        # State
        self._drag_start_pos: Optional[QPoint] = None
        self._is_dragging: bool = False

    def handle_mouse_press(self, event: QMouseEvent) -> None:
        """Handles mouse press start."""
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_start_pos = event.globalPosition().toPoint() - self.widget.pos()
            self._is_dragging = False # Waiting for move to confirm drag
            event.accept()

    def handle_mouse_move(self, event: QMouseEvent) -> None:
        """Handles dragging logic."""
        if not (event.buttons() & Qt.MouseButton.LeftButton) or not self._drag_start_pos:
            return

        # Check for minimum drag distance to prevent accidental moves (Fix for sticky Free Move)
        if (event.globalPosition().toPoint() - self._drag_start_pos).manhattanLength() < QApplication.startDragDistance():
            return

        # Start dragging if we haven't already
        self._is_dragging = True
        self.widget._dragging = True # Notify widget to stop position checks
        
        # Calculate desired position
        desired_global_pos = event.globalPosition().toPoint() - self._drag_start_pos
        
        # Constrain the position using PositionManager
        final_pos = self.position_manager.constrain_drag(desired_global_pos)
        
        # Apply move
        self.widget.move(final_pos)
        event.accept()

    def handle_mouse_release(self, event: QMouseEvent) -> None:
        """Handles drag end and config saving."""
        if event.button() == Qt.MouseButton.LeftButton:
            if self._is_dragging:
                # Drag completed
                self._is_dragging = False
                self.widget._dragging = False
                self._save_dragged_position()
                self.logger.debug("Drag ended. Position saved: %s", self.widget.pos())
            
            self._drag_start_pos = None
            event.accept()

    def handle_double_click(self, event: QMouseEvent) -> None:
        """Handles double-click (Open Graph)."""
        if event.button() == Qt.MouseButton.LeftButton:
            self.logger.debug("Double-click detected. Opening Graph Window.")
            if hasattr(self.widget, 'open_graph_window'):
                self.widget.open_graph_window()
            event.accept()

    def _save_dragged_position(self) -> None:
        """
        Saves the final position based on the current mode:
        - Free Move ON: Saves absolute X/Y coordinates.
        - Free Move OFF: Calculates and saves the offset relative to the tray/edge.
        """
        try:
            config = self.widget.config
            is_free_move = config.get("free_move", False)
            updates = {}

            if is_free_move:
                # Save absolute coordinates
                updates["position_x"] = self.widget.x()
                updates["position_y"] = self.widget.y()
            else:
                # Calculate constrained offset
                # We need to know WHICH offset to update (x or y) based on taskbar orientation
# [merged]                 from netspeedtray.utils.taskbar_utils import get_taskbar_info
# [merged]                 from netspeedtray import constants
                
                tb_info = get_taskbar_info()
                edge = tb_info.get_edge_position()
                dpi_scale = tb_info.dpi_scale if tb_info.dpi_scale > 0 else 1.0
                
                if edge in (constants.taskbar.edge.BOTTOM, constants.taskbar.edge.TOP):
                    # Horizontal Taskbar: Variable is X offset from RIGHT side
                    # Offset = RightBoundary - WidgetRight
                    # Logic matches PositionCalculator: x = right_boundary - widget_width - offset
                    # So: offset = right_boundary - x - widget_width
                    
                    # Calculate Right Boundary (tray left or screen right edge)
                    tray_rect = tb_info.get_tray_rect()
                    if tray_rect:
                        right_boundary = tray_rect[0] / dpi_scale
                    else:
                        screen = tb_info.get_screen()
                        right_boundary = float(screen.geometry().right() + 1) if screen else (tb_info.rect[2] / dpi_scale)
                    
                    # Current Widget X
                    current_x_log = self.widget.pos().x() # Use logical pos from pos()
                    widget_width = self.widget.width()
                    
                    new_offset = int(right_boundary - current_x_log - widget_width)
                    updates["tray_offset_x"] = new_offset
                    self.logger.debug(f"Saved Horizontal Offset: {new_offset} (RightBound={right_boundary}, X={current_x_log}, W={widget_width})")
                    
                elif edge in (constants.taskbar.edge.LEFT, constants.taskbar.edge.RIGHT):
                    # Vertical Taskbar: Variable is Y offset from BOTTOM
                    # Logic: y = bottom_boundary - widget_height - offset_y
                    # So: offset_y = bottom_boundary - y - widget_height
                    
                    tray_rect = tb_info.get_tray_rect()
                    if tray_rect:
                        bottom_boundary = tray_rect[1] / dpi_scale
                    else:
                        screen = tb_info.get_screen()
                        bottom_boundary = float(screen.geometry().bottom() + 1) if screen else (tb_info.rect[3] / dpi_scale)
                    
                    current_y_log = self.widget.pos().y()
                    widget_height = self.widget.height()
                    
                    new_offset = int(bottom_boundary - current_y_log - widget_height)
                    updates["tray_offset_y"] = new_offset
                    self.logger.debug(f"Saved Vertical Offset: {new_offset} (BottomBound={bottom_boundary}, Y={current_y_log}, H={widget_height})")

            if hasattr(self.widget, 'update_config') and updates:
                self.widget.update_config(updates)
                self.logger.debug(f"Drag ended. Updated config: {updates}")
                
        except Exception as e:
            self.logger.error("Failed to save dragged position: %s", e, exc_info=True)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/system_events.py
# ═════════════════════════════════════════════════════════════════════════

"""
System Event Handler Module.

This module centralizes low-level Windows system event handling, including
WinEventHooks for foreground window changes and object location changes (taskbar).
It abstracts the raw win32 API calls and exposes clean Qt signals to the application.
"""

import logging
import time
import win32api
import win32gui
from typing import Optional

from PyQt6.QtCore import QObject, QTimer, pyqtSignal
from PyQt6.QtGui import QGuiApplication

# [merged] from netspeedtray.constants import timeouts
# [merged] from netspeedtray.utils.taskbar_utils import (
    get_taskbar_info, is_taskbar_obstructed, TaskbarInfo
)
# [merged] from netspeedtray.utils.win_event_hook import (
    EVENT_SYSTEM_FOREGROUND,
    EVENT_SYSTEM_MOVESIZEEND,
    WinEventHook
)

class SystemEventHandler(QObject):
    """
    Manages system-wide events and taskbar validity monitoring.
    
    Signals:
        foreground_app_changed (int): Emitted when the foreground window changes (debounced).
        immediate_hide_requested (void): Emitted when a fullscreen app is detected (immediate).
        taskbar_changed (void): Emitted when the taskbar moves or resizes.
        taskbar_restarted (void): Emitted when explorer.exe restart is detected.
        events_paused (bool): Emitted when event monitoring is paused/resumed.
    """
    
    foreground_app_changed = pyqtSignal(int)
    immediate_hide_requested = pyqtSignal()
    taskbar_changed = pyqtSignal()
    taskbar_restarted = pyqtSignal()
    events_paused = pyqtSignal(bool)
    theme_changed = pyqtSignal() # New signal

    def __init__(self, parent: Optional[QObject] = None):
        super().__init__(parent)
        self.logger = logging.getLogger("NetSpeedTray.SystemEventHandler")
        
        # Hooks
        self.foreground_hook: Optional[WinEventHook] = None
        self.movesize_hook: Optional[WinEventHook] = None
        
        # Timers
        self._taskbar_validity_timer = QTimer(self)
        
        # State
        self._last_immediate_hide_time: float = 0.0
        self._is_paused = False
        self._theme_signal_connected = False

    def start(self) -> None:
        """Starts all hooks and monitoring timers."""
        self.logger.debug("Starting SystemEventHandler...")
        self._setup_hooks()
        self._setup_timers()
        self._connect_color_scheme_signal()
        self.logger.debug("SystemEventHandler started.")

    def stop(self) -> None:
        """Stops all hooks and timers."""
        self.logger.debug("Stopping SystemEventHandler...")
        if self.foreground_hook:
            self.foreground_hook.stop()
        if self.movesize_hook:
            self.movesize_hook.stop()
        self._taskbar_validity_timer.stop()
        self._disconnect_color_scheme_signal()

    def _setup_hooks(self) -> None:
        """Initializes and starts WinEventHooks."""
        try:
            # 1. Foreground hook
            self.foreground_hook = WinEventHook(EVENT_SYSTEM_FOREGROUND, debounce_ms=250)
            self.foreground_hook.event_triggered.connect(self._on_foreground_change_immediate)
            self.foreground_hook.event_triggered_debounced.connect(self.foreground_app_changed)
            self.foreground_hook.start()
            
            # 2. Taskbar move/size hook
            taskbar_info = get_taskbar_info()
            self.movesize_hook = WinEventHook(EVENT_SYSTEM_MOVESIZEEND, hwnd_to_watch=taskbar_info.hwnd)
            self.movesize_hook.event_triggered.connect(self._on_taskbar_moved_or_sized)
            self.movesize_hook.start()
            
        except Exception as e:
            self.logger.error("Error setting up hooks: %s", e, exc_info=True)

    def _setup_timers(self) -> None:
        """Sets up the taskbar validity timer."""
        self._taskbar_validity_timer.timeout.connect(self._check_taskbar_validity)
        self._taskbar_validity_timer.start(timeouts.TASKBAR_VALIDITY_CHECK_INTERVAL_MS)

    def _on_foreground_change_immediate(self, hwnd: int) -> None:
        """
        Handles the raw event for an "emergency hide" on unambiguous fullscreen windows.
        """
        if self._is_paused:
            return

        try:
            if not hwnd or not win32gui.IsWindow(hwnd):
                return

            taskbar_info = get_taskbar_info()
            if is_taskbar_obstructed(taskbar_info, hwnd):
                window_rect = win32gui.GetWindowRect(hwnd)
                monitor_info = win32api.GetMonitorInfo(win32api.MonitorFromWindow(hwnd))
                monitor_rect = monitor_info.get('Monitor')
                
                if window_rect == monitor_rect:
                    self.logger.debug("Immediate check: Fullscreen detected (HWND: %s). Requesting hide.", hwnd)
                    self.immediate_hide_requested.emit()
                    self._last_immediate_hide_time = time.monotonic()

        except (win32gui.error, AttributeError):
            pass 
        except Exception as e:
            self.logger.error(f"Error in immediate foreground handler: {e}", exc_info=True)

    def _check_taskbar_validity(self) -> None:
        """
        Checks if the taskbar handle is still valid. If not, emits taskbar_restarted.
        """
        if self._is_paused:
            return

        try:
            taskbar_info = get_taskbar_info()
            taskbar_hwnd = taskbar_info.hwnd
            
            # Note: We rely on taskbar_info.hwnd for the check. If get_taskbar_info returns
            # a new HWND, then we might not detect invalidity of the OLD one unless we track it.
            # However, the original logic checked the stored `position_manager.taskbar_info.hwnd`.
            # Here, we will trust get_taskbar_info() but we should probably re-init hooks if 
            # the HWND changes.
            
            # A better check for 'explorer restarted' is if our hook's target HWND is no longer valid.
            if self.movesize_hook and self.movesize_hook.hwnd_to_watch != 0:
                if not win32gui.IsWindow(self.movesize_hook.hwnd_to_watch):
                     self.logger.warning("Watched taskbar handle invalid. Explorer likely restarted.")
                     self.taskbar_restarted.emit()
                     # Restart hooks to attach to the new taskbar
                     self.stop() 
                     self.start()

        except Exception as e:
            self.logger.error("Error checking taskbar validity: %s", e, exc_info=True)

    def _on_taskbar_moved_or_sized(self, hwnd: int) -> None:
        """Fires when the taskbar is moved or resized."""
        if not self._is_paused:
            self.taskbar_changed.emit()

    def pause(self) -> None:
        """Pauses event processing."""
        self._is_paused = True
        self.events_paused.emit(True)

    def resume(self) -> None:
        """Resumes event processing."""
        self._is_paused = False
        self.events_paused.emit(False)

    def _connect_color_scheme_signal(self) -> None:
        """Connect to Qt's native colorSchemeChanged signal.

        Qt 6.5+ exposes a debounced, OS-agnostic signal for color-scheme
        changes. Using it here replaces the previous WM_SETTINGCHANGE
        native event filter, which fired on every system setting change
        (mouse, language, accessibility, etc.) — not just theme.
        """
        if self._theme_signal_connected:
            return
        app = QGuiApplication.instance()
        if app is None:
            self.logger.warning("No QGuiApplication instance — cannot connect theme signal.")
            return
        try:
            app.styleHints().colorSchemeChanged.connect(self._on_color_scheme_changed)
            self._theme_signal_connected = True
            self.logger.debug("Connected to QStyleHints.colorSchemeChanged.")
        except Exception as e:
            self.logger.warning("Failed to connect colorSchemeChanged: %s", e)

    def _disconnect_color_scheme_signal(self) -> None:
        if not self._theme_signal_connected:
            return
        app = QGuiApplication.instance()
        if app is None:
            return
        try:
            app.styleHints().colorSchemeChanged.disconnect(self._on_color_scheme_changed)
        except (TypeError, RuntimeError):
            pass
        self._theme_signal_connected = False

    def _on_color_scheme_changed(self, _scheme) -> None:
        """Re-emit Qt's signal as our existing theme_changed signal."""
        if self._is_paused:
            return
        self.logger.info("Color scheme changed; emitting theme_changed.")
        self.theme_changed.emit()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/startup_manager.py
# ═════════════════════════════════════════════════════════════════════════

"""
Startup Manager Module.

Handles all logic related to Windows startup registry keys.
"""
import logging
import os
import sys
import winreg
from typing import Optional

# [merged] from netspeedtray import constants

class StartupManager:
    """
    Manages the 'Run at Startup' functionality using the Windows Registry.
    """
    
    def __init__(self):
        self.logger = logging.getLogger(f"{constants.app.APP_NAME}.StartupManager")

    def is_startup_enabled(self, force_check: bool = False) -> bool:
        """
        Checks if the application is configured to start with Windows.
        By default, this uses the improved 'correctness' check.
        `force_check=True` can be used to do a simple existence check.
        """
        return self._check_startup_registry(check_for_correctness=not force_check)

    def toggle_startup(self, enable: bool) -> bool:
        """
        Toggles the startup registry key on or off.
        Returns the new state (True for enabled, False for disabled).
        """
        self.logger.debug(f"Toggling startup: {enable}")
        self._set_startup_registry(enable)
        actual_state = self.is_startup_enabled()
        
        if actual_state != enable:
            self.logger.warning(f"Startup toggle mismatch! Requested: {enable}, Got: {actual_state}")
        
        return actual_state
        
    def synchronize_startup_task(self, should_be_enabled: bool) -> None:
        """
        Ensures the Windows startup task state matches the setting in the config file.
        This runs once on application startup to correct any mismatches.
        """
        # DEV MODE PROTECTION:
        # If running in development (not frozen), we must NOT overwrite a production registry key.
        # This prevents "python src/monitor.py" from hijacking "NetSpeedTray.exe".
        if not getattr(sys, 'frozen', False):
            try:
                # Direct check of registry value without validity comparison
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_READ)
                value, _ = winreg.QueryValueEx(key, constants.app.APP_NAME)
                winreg.CloseKey(key)

                val_lower = value.lower()
                # Heuristic: If it points to an .exe and NOT a python executable, assume it's a prod build.
                if ".exe" in val_lower and "python" not in val_lower:
                    self.logger.warning(f"DEV MODE: Detected production startup key ({value}). Skipping synchronization to prevent overwrite.")
                    return
            except Exception:
                pass # Key doesn't exist or other error, safe to proceed with normal logic

        is_actually_enabled = self.is_startup_enabled()
        self.logger.debug(f"Syncing startup task. Config says: {should_be_enabled}, Registry says: {is_actually_enabled}")

        if should_be_enabled and not is_actually_enabled:
            self.logger.debug("Re-enabling startup task to match configuration.")
            self._set_startup_registry(True)
        elif not should_be_enabled and is_actually_enabled:
            self.logger.debug("Disabling startup task to match configuration.")
            self._set_startup_registry(False)

    def _get_executable_path(self) -> str:
        """Gets the correct, quoted executable path or command for the registry."""
        if getattr(sys, 'frozen', False):
            # PyInstaller creates a one-file executable or folder
            exe_path = sys.executable
        else:
            # Development mode: run python.exe with the script
            # Use pythonw.exe if available to avoid console window
            python_exe = sys.executable.replace("python.exe", "pythonw.exe")
            if not os.path.exists(python_exe):
                python_exe = sys.executable
            
            # We need to point to the entry point. Assuming it's src/monitor.py or similar.
            # But the most robust way in dev is to point to the module if possible, or the script.
            # Here we try to reconstruct the command used to launch.
            # Using absolute path to src/monitor.py
            script_path = os.path.abspath(sys.argv[0])
            exe_path = f'"{python_exe}" "{script_path}"'
            return exe_path # Already quoted the parts

        return f'"{exe_path}"'

    def _check_startup_registry(self, check_for_correctness: bool = True) -> bool:
        """
        Checks if the startup registry key exists.
        If `check_for_correctness` is True, it also verifies that the key points 
        to the *current* executable location.
        """
        try:
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Run",
                0,
                winreg.KEY_READ
            )
            try:
                value, _ = winreg.QueryValueEx(key, constants.app.APP_NAME)
                winreg.CloseKey(key)
                
                if not check_for_correctness:
                    return True
                
                # Check if the path matches current executable
                expected_path = self._get_executable_path()
                
                # Normalize for comparison (lowercase, handle quotes consistency)
                # The registry might or might not have quotes depending on how it was set previously.
                val_norm = value.lower().strip().replace('"', '')
                exp_norm = expected_path.lower().strip().replace('"', '')
                
                if val_norm == exp_norm:
                    return True
                else:
                    if getattr(sys, 'frozen', False):
                        self.logger.warning(f"Startup key exists but path mismatch. Reg: {value}, Exp: {expected_path}")
                    return False # Treat as "not enabled" so we re-set it correctly
                    
            except FileNotFoundError:
                winreg.CloseKey(key)
                return False
        except Exception as e:
            self.logger.error(f"Failed to check startup registry: {e}")
            return False

    def _set_startup_registry(self, enable: bool) -> None:
        """Sets or deletes the startup registry key."""
        try:
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Run",
                0,
                winreg.KEY_SET_VALUE
            )
            if enable:
                exe_path = self._get_executable_path()
                self.logger.debug(f"Setting startup registry key for: {exe_path}")
                winreg.SetValueEx(key, constants.app.APP_NAME, 0, winreg.REG_SZ, exe_path)
            else:
                try:
                    self.logger.debug("Deleting startup registry key.")
                    winreg.DeleteValue(key, constants.app.APP_NAME)
                except FileNotFoundError:
                    pass # Key doesn't exist, which is fine
            winreg.CloseKey(key)
        except Exception as e:
            self.logger.error(f"Failed to update startup registry: {e}")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/config_controller.py
# ═════════════════════════════════════════════════════════════════════════

"""
Configuration Controller for NetSpeedTray.

This module extracts configuration management logic from the main widget,
handling loading, saving, application, and rollback of settings.
"""

import logging
from typing import Any, Dict, Optional, TYPE_CHECKING

from PyQt6.QtGui import QColor

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.config import ConfigManager

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget.main import NetworkSpeedWidget
# [merged] 
# [merged] 
class ConfigController:
    """
    Manages configuration operations for the NetworkSpeedWidget.
    Functions as the bridge between the View (Widget) and the Data/Persistence (ConfigManager).
    """

    def __init__(self, widget: 'NetworkSpeedWidget', config_manager: ConfigManager):
        self.widget = widget
        self.config_manager = config_manager
        self.logger = logging.getLogger(f"{constants.app.APP_NAME}.ConfigController")

    def load_initial_config(self, taskbar_height: int) -> Dict[str, Any]:
        """Loads configuration and injects taskbar height."""
        self.logger.debug("Loading initial configuration...")
        config = self.config_manager.load()
        config["taskbar_height"] = taskbar_height
        return config

    def update_config(self, updates: Dict[str, Any], save_to_disk: bool = True) -> None:
        """Updates the internal configuration and optionally saves it to disk."""
        self.logger.debug(f"Updating configuration with {len(updates)} items... (Save: {save_to_disk})")
        
        if not self.widget.config:
             # Should practically never happen if initialized correctly
             raise RuntimeError("Configuration not initialized in widget.")

        try:
            self.widget.config.update(updates)
            
            # Forward updates to renderer immediately if it exists
            if hasattr(self.widget, 'renderer') and self.widget.renderer:
                self.widget.renderer.update_config(self.widget.config)
            
            if save_to_disk:
                self.config_manager.save(self.widget.config)
                self.logger.debug("Configuration updated and saved successfully.")
            
            # Trigger a repaint to reflect changes (e.g. if 'paused' changed, or immediate values)
            self.widget.update()
            
        except Exception as e:
            self.logger.error(f"Error updating/saving configuration: {e}", exc_info=True)
            raise RuntimeError(f"Failed to save configuration: {e}") from e

    def handle_settings_changed(self, updated_config: Dict[str, Any], save_to_disk: bool = True) -> None:
        """
        Handles configuration changes. Applies them to the widget and optionally saves them.
        """
        self.logger.debug(f"Handling settings change request... (Save to disk: {save_to_disk})")
        
        old_config = self.widget.config.copy()

        try:
            free_move_was_enabled = old_config.get('free_move', False)
            free_move_is_now_enabled = updated_config.get('free_move', False)

            if free_move_was_enabled and not free_move_is_now_enabled:
                self.logger.debug("Free Move was disabled. Clearing saved coordinates.")
                updated_config['position_x'] = None
                updated_config['position_y'] = None
            
            # --- Hardware Monitor Integration Logic ---
            cpu_enabled = updated_config.get('monitor_cpu_enabled', old_config.get('monitor_cpu_enabled', False))
            gpu_enabled = updated_config.get('monitor_gpu_enabled', old_config.get('monitor_gpu_enabled', False))
            ram_enabled = updated_config.get('monitor_ram_enabled', old_config.get('monitor_ram_enabled', False))
            vram_enabled = updated_config.get('monitor_vram_enabled', old_config.get('monitor_vram_enabled', False))
            
            current_mode = updated_config.get('widget_display_mode', old_config.get('widget_display_mode', 'network_only'))

            # Rule 2: Fallback to network-only if cycle mode has no hardware monitors to rotate through.
            # cpu_only/gpu_only are ephemeral internal cycle states, never persisted to config.
            # side_by_side gracefully degrades to network-only at render time and is never downgraded here.
            if current_mode == "cycle" and not cpu_enabled and not gpu_enabled:
                self.logger.info(f"Display mode '{current_mode}' is no longer valid. Falling back to network-only.")
                updated_config['widget_display_mode'] = "network_only"

            if save_to_disk:
                self.update_config(updated_config)
            else:
                # Direct memory update if not saving (e.g. preview)
                self.widget.config.update(updated_config)
            
            # Apply the changes to the system
            self.apply_all_settings()

            self.logger.debug("Settings successfully handled and applied.")

        except Exception as e:
            self.logger.error(f"Failed to handle settings change: {e}", exc_info=True)
            self.rollback_config(old_config)
            raise

    def rollback_config(self, old_config: Dict[str, Any]) -> None:
        """Restores a previous configuration state."""
        self.logger.warning("Rolling back configuration changes due to apply failure.")
        self.widget.config = old_config
        try:
            self.config_manager.save(self.widget.config)
            # Re-apply old settings to ensure consistency? 
            # Ideally yes, but if apply failed, re-applying old might also fail or be redundant.
            # For now, just saving state.
            self.logger.info("Configuration rolled back and saved successfully.")
        except Exception as e:
            self.logger.error(f"CRITICAL: Error saving rolled-back configuration: {e}", exc_info=True)

    def apply_all_settings(self) -> None:
        """
        Applies all settings from the current config in a specific, synchronous order
        to prevent race conditions.
        """
        self.logger.debug("Applying all settings from current configuration...")
        w = self.widget
        
        if not w.config:
            raise RuntimeError("Configuration not loaded.")

        try:
            # 1. Update all non-visual components.
            if w.renderer:
                self.logger.debug("Updating renderer config...")
                w.renderer.update_config(w.config)
            
            if w.controller:
                self.logger.debug("Applying controller config...")
                w.controller.apply_config(w.config)
            
            if w.monitor_thread:
                w.monitor_thread.update_config(w.config)
                update_rate = w.config.get("update_rate", constants.config.defaults.DEFAULT_UPDATE_RATE)
                w.monitor_thread.set_interval(update_rate)
            
            if w.widget_state:
                self.logger.debug("Applying widget state config...")
                w.widget_state.apply_config(w.config)

            self.logger.debug("Synchronizing internal QColor objects.")
            w.default_color = QColor(w.config.get("default_color", constants.config.defaults.DEFAULT_COLOR))
            w.high_color = QColor(w.config.get("high_speed_color", constants.config.defaults.DEFAULT_HIGH_SPEED_COLOR))
            w.low_color = QColor(w.config.get("low_speed_color", constants.config.defaults.DEFAULT_LOW_SPEED_COLOR))

            # If the user disables temperature/power display, clear any stale values
            # so layout calculation and rendering immediately reflect the change.
            if not w.config.get("show_hardware_temps", False):
                if hasattr(w, "cpu_temp"):
                    w.cpu_temp = None
                if hasattr(w, "gpu_temp"):
                    w.gpu_temp = None
            if not w.config.get("show_hardware_power", False):
                if hasattr(w, "cpu_power"):
                    w.cpu_power = None
                if hasattr(w, "gpu_power"):
                    w.gpu_power = None

            # 2. Directly set the font, which also triggers the resize.
            self.logger.debug("Applying font and resizing via layout manager...")
            w.layout_manager.set_font(resize=True)
            
            # 3. AFTER resizing, update the position.
            self.logger.debug("Updating widget position...")
            w.update_position()
            
            # 4. Manage Cycling Timer
            if w.config.get("widget_display_mode") == "cycle":
                if not w._cycle_timer.isActive():
                    w._cycle_timer.start(constants.renderer.CYCLE_INTERVAL_MS)
                    self.logger.debug("Cycle timer started via ConfigController.")
            else:
                if w._cycle_timer.isActive():
                    w._cycle_timer.stop()
                    self.logger.debug("Cycle timer stopped via ConfigController.")

            # 5. Schedule a repaint to reflect all changes.
            w.update()
            
            self.logger.info("All settings applied successfully.")
        except Exception as e:
            self.logger.error(f"Error applying settings to components: {e}", exc_info=True)
            raise RuntimeError(f"Failed to apply settings: {e}") from e


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/update_checker.py
# ═════════════════════════════════════════════════════════════════════════

"""
Update Checker — checks for new releases via the GitHub Releases API.

Runs in a background thread to avoid blocking the UI. Emits Qt signals
when a result is available.
"""
import json
import logging
import urllib.request
import urllib.error
from datetime import datetime, timezone
from typing import Optional, Tuple

from PyQt6.QtCore import QObject, QThread, pyqtSignal

# [merged] from netspeedtray import constants

logger = logging.getLogger(f"{constants.app.APP_NAME}.UpdateChecker")

RELEASES_URL = f"https://api.github.com/repos/{constants.app.GITHUB_OWNER}/{constants.app.GITHUB_REPO}/releases/latest"
CHECK_INTERVAL_HOURS = 24


def _parse_version(version_str: str) -> Tuple[int, ...]:
    """Parse 'v1.3.1' or '1.3.1' into a comparable tuple of ints."""
    cleaned = version_str.lstrip("vV").strip()
    parts = []
    for part in cleaned.split("."):
        try:
            parts.append(int(part))
        except ValueError:
            break
    return tuple(parts)


def is_newer(latest: str, current: str) -> bool:
    """Return True if latest version is strictly newer than current."""
    return _parse_version(latest) > _parse_version(current)


class _CheckWorker(QThread):
    """Background thread that hits the GitHub API."""
    finished = pyqtSignal(str, str)  # (latest_version, release_url)
    failed = pyqtSignal(str)         # error message

    def run(self) -> None:
        try:
            req = urllib.request.Request(
                RELEASES_URL,
                headers={"Accept": "application/vnd.github.v3+json",
                         "User-Agent": f"NetSpeedTray/{constants.app.VERSION}"}
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode())

            tag = data.get("tag_name", "")
            html_url = data.get("html_url", "")
            if tag:
                self.finished.emit(tag, html_url)
            else:
                self.failed.emit("No tag_name in response")
        except Exception as e:
            self.failed.emit(str(e))


class UpdateChecker(QObject):
    """
    Manages update checks. Owns the worker thread and emits signals
    that the UI layer can connect to.

    Signals:
        update_available(latest_version: str, release_url: str)
        up_to_date()
        check_failed(error: str)
    """
    update_available = pyqtSignal(str, str)  # (latest_version, release_url)
    up_to_date = pyqtSignal()
    check_failed = pyqtSignal(str)

    def __init__(self, config: dict, parent: Optional[QObject] = None) -> None:
        super().__init__(parent)
        self.config = config
        self._worker: Optional[_CheckWorker] = None

    def should_check(self) -> bool:
        """Return True if enough time has passed since the last check."""
        if not self.config.get("check_for_updates", True):
            return False

        last_check = self.config.get("last_update_check")
        if not last_check:
            return True

        try:
            last_dt = datetime.fromisoformat(last_check)
            elapsed = datetime.now(timezone.utc) - last_dt
            return elapsed.total_seconds() > CHECK_INTERVAL_HOURS * 3600
        except (ValueError, TypeError):
            return True

    def check_now(self) -> None:
        """Start an async update check. Results arrive via signals."""
        if self._worker is not None and self._worker.isRunning():
            logger.debug("Update check already in progress, skipping.")
            return

        logger.info("Checking for updates...")
        self._worker = _CheckWorker(self)
        self._worker.finished.connect(self._on_result)
        self._worker.failed.connect(self._on_failed)
        self._worker.start()

    def _on_result(self, latest_version: str, release_url: str) -> None:
        """Handle a successful API response."""
        self.config["last_update_check"] = datetime.now(timezone.utc).isoformat()
        current = constants.app.VERSION
        skipped = self.config.get("skipped_version")

        if is_newer(latest_version, current):
            # Don't notify if the user chose to skip this version
            if skipped and latest_version.lstrip("vV") == skipped.lstrip("vV"):
                logger.info("Update %s available but skipped by user.", latest_version)
                self.up_to_date.emit()
            else:
                logger.info("Update available: %s (current: %s)", latest_version, current)
                self.update_available.emit(latest_version, release_url)
        else:
            logger.info("Up to date (current: %s, latest: %s).", current, latest_version)
            self.up_to_date.emit()

    def _on_failed(self, error: str) -> None:
        """Handle a failed check."""
        logger.warning("Update check failed: %s", error)
        self.check_failed.emit(error)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/tray_manager.py
# ═════════════════════════════════════════════════════════════════════════

"""
Tray Icon Manager Module for NetSpeedTray.

This module encapsulates the logic for the application's icon and context menu,
which simulate a system tray experience. It handles icon loading, menu creation,
and smart menu positioning.
"""

import os
import sys
import logging
from typing import Optional, TYPE_CHECKING

from PyQt6.QtCore import QObject, QPoint, Qt, QRect
from PyQt6.QtGui import QIcon, QAction
from PyQt6.QtWidgets import QMenu, QApplication, QWidget

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import styles as style_utils

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged]     from netspeedtray.constants.i18n import I18nStrings
# [merged] 
# [merged] 
class TrayIconManager(QObject):
    """
    Manages the application icon and context menu logic.
    """
    def __init__(self, parent_widget: 'NetworkSpeedWidget', i18n: 'I18nStrings'):
        super().__init__(parent_widget)
        self.widget = parent_widget
        self.i18n = i18n
        self.logger = logging.getLogger("NetSpeedTray.TrayIconManager")
        
        self.context_menu: Optional[QMenu] = None
        self.app_icon: Optional[QIcon] = None
        
        # State tracking
        self.is_context_menu_visible: bool = False

        # Retrieve actions for external use if needed (e.g., toggling text)
        self.pause_action: Optional[QAction] = None

    def initialize(self) -> None:
        """Loads the icon and initializes the context menu."""
        self._load_and_set_icon()
        self._init_context_menu()

    def _load_and_set_icon(self) -> None:
        """
        Loads the application icon from resources and sets it on the parent widget.
        """
        try:
            # Determine base path for assets
            if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
                base_path = sys._MEIPASS
            else:
                # Assuming this file is in src/netspeedtray/core/
                script_dir = os.path.dirname(os.path.abspath(__file__))
                project_root = os.path.abspath(os.path.join(script_dir, "..", "..", ".."))
                base_path = project_root

            icon_filename = constants.app.ICON_FILENAME
            icon_path = os.path.join(base_path, "assets", icon_filename)
            icon_path = os.path.normpath(icon_path)

            if os.path.exists(icon_path):
                self.app_icon = QIcon(icon_path)
                self.widget.setWindowIcon(self.app_icon)
                self.logger.debug("Application icon loaded and set successfully.")
            else:
                self.logger.warning("Application icon not found at '%s'. Using default system icon.", icon_path)
        except Exception as e:
            self.logger.error("Error loading application icon: %s", e, exc_info=True)

    def _init_context_menu(self) -> None:
        """Backbone for context menu creation."""
        self.logger.debug("Initializing context menu in manager...")
        try:
            self.context_menu = QMenu(self.widget)

            # --- Primary Actions (windows the user opens frequently) ---
            settings_action = self.context_menu.addAction(self.i18n.SETTINGS_MENU_ITEM)
            if hasattr(self.widget, 'show_settings'):
                settings_action.triggered.connect(self.widget.show_settings)

            graph_action = self.context_menu.addAction(self.i18n.SHOW_GRAPH_MENU_ITEM)
            if hasattr(self.widget, 'open_graph_window'):
                graph_action.triggered.connect(self.widget.open_graph_window)

            app_usage_action = self.context_menu.addAction(self.i18n.SHOW_APP_ACTIVITY_MENU_ITEM)
            if hasattr(self.widget, 'open_app_activity_window'):
                app_usage_action.triggered.connect(self.widget.open_app_activity_window)

            self.context_menu.addSeparator()

            # --- Secondary Actions (less frequent) ---
            update_action = self.context_menu.addAction(self.i18n.CHECK_FOR_UPDATES_MENU_ITEM)
            if hasattr(self.widget, 'check_for_updates'):
                update_action.triggered.connect(self.widget.check_for_updates)

            support_action = self.context_menu.addAction(self.i18n.SUPPORT_MENU_ITEM)
            if hasattr(self.widget, 'show_support_dialog'):
                support_action.triggered.connect(self.widget.show_support_dialog)

            self.context_menu.addSeparator()

            # --- Exit ---
            exit_action = self.context_menu.addAction(self.i18n.EXIT_MENU_ITEM)
            app_instance = QApplication.instance()
            if app_instance:
                # We connect to widget.close() usually, which handles cleanup
                exit_action.triggered.connect(self.widget.fully_exit_application)
            else:
                exit_action.setEnabled(False)
            
            self.logger.debug("Context menu initialized successfully.")
        except Exception as e:
            self.logger.error("Error initializing context menu: %s", e, exc_info=True)

    def show_context_menu(self) -> None:
        """
        Calculates position and shows the context menu.
        """
        if not self.context_menu:
            return

        try:
            menu_pos = self._calculate_menu_position()
            
            self.is_context_menu_visible = True
            if hasattr(self.widget, '_is_context_menu_visible'):
                self.widget._is_context_menu_visible = True

            self.context_menu.exec(menu_pos)
            
            self.is_context_menu_visible = False
            if hasattr(self.widget, '_is_context_menu_visible'):
                self.widget._is_context_menu_visible = False
            
            # Trigger visibility refresh on close, as per original logic
            if hasattr(self.widget, '_execute_refresh'):
                self.widget._execute_refresh() # Using internal method as it was in the original class
                
        except Exception as e:
            self.logger.error("Error showing context menu: %s", e, exc_info=True)

    def _calculate_menu_position(self) -> QPoint:
        """
        Calculates the optimal global position for the context menu.
        """
        try:
            # Access renderer from widget if available
            renderer = getattr(self.widget, 'renderer', None)
            text_rect_local = renderer.get_last_text_rect() if renderer else QRect()

            if not text_rect_local.isValid() or text_rect_local.isEmpty():
                ref_global_pos = self.widget.mapToGlobal(self.widget.rect().center())
                ref_top_global_y = self.widget.mapToGlobal(self.widget.rect().topLeft()).y()
            else:
                ref_global_pos = self.widget.mapToGlobal(text_rect_local.center())
                ref_top_global_y = self.widget.mapToGlobal(text_rect_local.topLeft()).y()

            menu_size = self.context_menu.sizeHint()
            menu_width = menu_size.width() if menu_size.width() > 0 else constants.ui.general.ESTIMATED_MENU_WIDTH
            menu_height = menu_size.height()

            target_x = ref_global_pos.x() - menu_width // 2
            target_y = ref_top_global_y - menu_height - constants.ui.general.MENU_PADDING_ABOVE
            target_pos = QPoint(int(round(target_x)), int(round(target_y)))

            screen = self.widget.screen() or QApplication.primaryScreen()
            if screen:
                screen_rect = screen.availableGeometry()
                validated_x = max(screen_rect.left(), min(target_pos.x(), screen_rect.right() - menu_width + 1))
                validated_y = max(screen_rect.top(), min(target_pos.y(), screen_rect.bottom() - menu_height + 1))
                target_pos.setX(validated_x)
                target_pos.setY(validated_y)
            
            return target_pos
        except Exception as e:
            self.logger.error("Error calculating menu position: %s", e, exc_info=True)
            return self.widget.mapToGlobal(self.widget.rect().center())


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/monitor_thread.py
# ═════════════════════════════════════════════════════════════════════════

"""
Background Hardware Monitor Thread for NetSpeedTray.

This module provides a dedicated QThread for polling system statistics:
- Network I/O (via psutil)
- CPU Utilization (via psutil)
- GPU Utilization (via Windows PDH)

Offloading this I/O from the main UI thread ensures consistent 60+ FPS widget movement
and prevents micro-stutters during system stack latency.
"""

import logging
import time
from typing import Dict, Any, Optional, List, NamedTuple, Tuple

import psutil
from PyQt6.QtCore import QThread, pyqtSignal

# Windows-specific imports for GPU monitoring via PDH
try:
    import win32pdh
except ImportError:
    win32pdh = None

try:
    import win32com.client
except ImportError:
    win32com.client = None

import subprocess
import shutil
from functools import lru_cache

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.rdp_utils import is_rdp_session

logger = logging.getLogger("NetSpeedTray.StatsMonitorThread")


class GpuPollResult(NamedTuple):
    """Structured result from GPU polling, replacing opaque 4-tuple."""
    util: float = 0.0
    vram_used: Optional[float] = None
    vram_total: Optional[float] = None
    temp: Optional[float] = None
    power: Optional[float] = None


class StatsMonitorThread(QThread):
    """
    Background thread that polls hardware statistics at a regular interval.
    Emits a unified dictionary of metrics for processing in the controller.
    """
    stats_ready = pyqtSignal(dict)  # Contains 'network', 'cpu', 'gpu' keys if enabled
    error_occurred = pyqtSignal(str)
    lhm_not_detected = pyqtSignal()  # Emitted once when temps/power enabled but no source found

    def __init__(self, interval: float = 1.0, config: Optional[Dict[str, Any]] = None) -> None:
        super().__init__()
        self.config = config or {}
        
        # Ensure interval is always a positive, sane value to avoid busy loops
        min_interval = constants.timers.MINIMUM_INTERVAL_MS / 1000.0
        try:
            self.interval = max(min_interval, float(interval))
        except Exception:
            self.interval = min_interval
            
        self._is_running = True
        self.consecutive_errors = 0
        self.logger = logger
        
        # WMI for CPU temperatures (ACPI fallback)
        self._wmi: Any = None
        # LibreHardwareMonitor / OpenHardwareMonitor WMI object.
        # None = not yet tried, False = tried and unavailable, object = connected.
        self._wmi_ohm: Any = None
        self._ohm_empty_ns_logged: set = set()  # Namespaces already warned about (log once)
        self._lhm_notice_emitted: bool = False  # One-time notification flag
        self._lhm_check_polls: int = 0  # Count polls before emitting notice
        self._nvidia_smi_path: Optional[str] = self._get_cached_path("nvidia-smi")

        # PDH Queries for GPU
        self._gpu_query: Optional[int] = None
        self._gpu_util_counters: List[int] = []
        self._gpu_vram_counters: List[int] = []

        # PDH Query for CPU thermal zones
        self._thermal_query: Optional[int] = None
        self._thermal_counters: List[int] = []
        self._thermal_hp_counters: List[int] = []

        # PDH Query for power (Intel RAPL via Energy Meter)
        self._power_query: Optional[int] = None
        self._power_pkg_counter: Optional[int] = None   # CPU package power (PKG)
        self._power_pp1_counter: Optional[int] = None    # Intel iGPU power (PP1)

        self.logger.info("StatsMonitorThread initialized with interval %.2fs", self.interval)

    def set_interval(self, interval: float) -> None:
        """Dynamically updates the polling interval."""
        previous = self.interval
        self.interval = max(0.1, interval)
        if previous != self.interval:
            self.logger.info("Monitoring interval changed: %.2fs -> %.2fs", previous, self.interval)

    def update_config(self, config: Dict[str, Any]) -> None:
        """Updates internal config copy and resets hardware queries if needed."""
        self.config = config
        # Reset queries so they re-initialize with the new config on next poll
        self._cleanup_gpu_query()
        self._cleanup_thermal_query()
        self._cleanup_power_query()
        self._wmi_ohm = None  # Re-probe OHM/LHM on next temp poll

    def _init_gpu_query(self) -> bool:
        """Initializes Windows PDH query for universal GPU utilization and VRAM."""
        if not win32pdh:
            return False
            
        try:
            if self._gpu_query:
                return True
                
            self._gpu_query = win32pdh.OpenQuery()
            self._gpu_util_counters = []
            self._gpu_vram_counters = []
            
            # 1. Utilization Counters (\GPU Engine(*)\Utilization Percentage)
            try:
                _, instances = win32pdh.EnumObjectItems(None, None, "GPU Engine", win32pdh.PERF_DETAIL_WIZARD)
                for instance in instances:
                    # Filter for 3D engine if possible, otherwise take all and we'll MAX them
                    counter_path = f"\\GPU Engine({instance})\\Utilization Percentage"
                    try:
                        handle = win32pdh.AddCounter(self._gpu_query, counter_path)
                        self._gpu_util_counters.append(handle)
                    except: continue
            except Exception as e:
                self.logger.debug("Failed to enum GPU Engine counters: %s", e)

            # 2. VRAM Counters (\GPU Adapter Memory(*)\Dedicated Usage)
            try:
                _, instances = win32pdh.EnumObjectItems(None, None, "GPU Adapter Memory", win32pdh.PERF_DETAIL_WIZARD)
                for instance in instances:
                    counter_path = f"\\GPU Adapter Memory({instance})\\Dedicated Usage"
                    try:
                        handle = win32pdh.AddCounter(self._gpu_query, counter_path)
                        self._gpu_vram_counters.append(handle)
                    except: continue
            except Exception as e:
                self.logger.debug("Failed to enum GPU VRAM counters: %s", e)

            # Initial collection to prime
            win32pdh.CollectQueryData(self._gpu_query)
            return True
        except Exception as e:
            self.logger.error("Failed to initialize GPU PDH query: %s", e)
            self._cleanup_gpu_query()
            return False

    def _cleanup_gpu_query(self) -> None:
        """Closes the PDH query handle."""
        if self._gpu_query:
            try:
                win32pdh.CloseQuery(self._gpu_query)
            except Exception:
                pass
            self._gpu_query = None
            self._gpu_util_counters = []
            self._gpu_vram_counters = []

    def _poll_gpu_hybrid(self, include_temp: bool = True, include_power: bool = False) -> GpuPollResult:
        """
        Collects GPU stats using a hybrid approach:
        - Utilization & VRAM via Universal PDH (all vendors)
        - Temperature via LHM/OHM WMI if available (all vendors), else nvidia-smi (NVIDIA only)
        - Power via LHM/OHM WMI (all vendors) → nvidia-smi (NVIDIA) → PDH RAPL PP1 (Intel iGPU)
        Returns: GpuPollResult named tuple
        """
        if not self._gpu_query and not self._init_gpu_query():
            return GpuPollResult()

        util_pct = 0.0
        vram_used = 0.0
        vram_total = None
        temp_c = None
        power_w = None

        try:
            win32pdh.CollectQueryData(self._gpu_query)

            # 1. Broad Utilization (Max among engines, usually represents 3D load)
            for handle in self._gpu_util_counters:
                try:
                    _, val = win32pdh.GetFormattedCounterValue(handle, win32pdh.PDH_FMT_DOUBLE)
                    if val is not None:
                        util_pct = max(util_pct, val)
                except: continue

            # 2. Universal VRAM (Dedicated Usage in bytes, convert to MiB)
            for handle in self._gpu_vram_counters:
                try:
                    _, val = win32pdh.GetFormattedCounterValue(handle, win32pdh.PDH_FMT_DOUBLE)
                    if val is not None:
                        vram_used += (val / (1024.0 * 1024.0))
                except: continue

        except Exception as e:
            self.logger.debug("GPU PDH polling error: %s", e)

        # 3. Temperature & Power — prefer LHM/OHM (all vendors) over nvidia-smi (NVIDIA only)
        need_smi_temp = include_temp
        need_smi_power = include_power

        if include_temp or include_power:
            self._init_ohm_wmi()
            if self._wmi_ohm:
                # 3a. LHM/OHM GPU temperature
                if include_temp:
                    try:
                        sensors = self._wmi_ohm.ExecQuery(
                            "SELECT Value, Identifier, Name FROM Sensor WHERE SensorType='Temperature'"
                        )
                        for s in sensors:
                            identifier = str(getattr(s, 'Identifier', '')).lower()
                            if 'gpu' not in identifier:
                                continue
                            val = float(s.Value)
                            if 0.0 < val < 150.0:
                                temp_c = val
                                self.logger.debug("LHM/OHM GPU temp from sensor '%s': %.1f°C", getattr(s, 'Name', '?'), val)
                                break
                        if temp_c is None:
                            self.logger.debug("LHM/OHM: no valid GPU temperature sensor found")
                        else:
                            need_smi_temp = False
                    except Exception as e:
                        self.logger.debug("LHM/OHM GPU temp error: %s", e)
                        self._wmi_ohm = None

                # 3b. LHM/OHM GPU power (all vendors)
                if include_power and self._wmi_ohm:
                    try:
                        sensors = self._wmi_ohm.ExecQuery(
                            "SELECT Value, Identifier, Name FROM Sensor WHERE SensorType='Power'"
                        )
                        for s in sensors:
                            identifier = str(getattr(s, 'Identifier', '')).lower()
                            if 'gpu' not in identifier:
                                continue
                            val = float(s.Value)
                            if 0.0 < val < 1000.0:
                                power_w = val
                                self.logger.debug("LHM/OHM GPU power from sensor '%s': %.1fW", getattr(s, 'Name', '?'), val)
                                break
                        if power_w is not None:
                            need_smi_power = False
                    except Exception as e:
                        self.logger.debug("LHM/OHM GPU power error: %s", e)

        # 4. nvidia-smi fallback for temp/power (vram_total comes as bonus)
        if self._nvidia_smi_path and (need_smi_temp or need_smi_power):
            try:
                query_fields = "temperature.gpu,memory.total,power.draw"
                output = subprocess.check_output(
                    [self._nvidia_smi_path, f"--query-gpu={query_fields}", "--format=csv,noheader,nounits"],
                    encoding='utf-8', timeout=0.5,
                    creationflags=subprocess.CREATE_NO_WINDOW
                )
                parts = output.strip().split('\n')[0].split(',')
                if need_smi_temp and len(parts) > 0:
                    try: temp_c = float(parts[0].strip())
                    except: pass
                if len(parts) > 1:
                    try: vram_total = float(parts[1].strip())  # MiB
                    except: pass
                if need_smi_power and len(parts) > 2:
                    try:
                        pw = float(parts[2].strip())
                        if 0.0 < pw < 1000.0:
                            power_w = pw
                    except: pass
            except: pass

        # 5. RAPL PP1 fallback for Intel iGPU power (if no LHM/nvidia-smi power)
        if include_power and power_w is None and self._power_pp1_counter is not None:
            try:
                self._init_power_query()
                if self._power_query:
                    win32pdh.CollectQueryData(self._power_query)
                    _, val = win32pdh.GetFormattedCounterValue(self._power_pp1_counter, win32pdh.PDH_FMT_DOUBLE)
                    if val is not None and val > 0:
                        power_w = val / 1000.0  # mW to W
            except: pass

        return GpuPollResult(util_pct, vram_used, vram_total, temp_c, power_w)

    @lru_cache(maxsize=4)
    def _get_cached_path(self, binary: str) -> Optional[str]:
        """Caches the location of system binaries."""
        path = shutil.which(binary)
        if path:
            return path

        # Common Windows install path for NVIDIA's NVSMI tooling when it's not on PATH.
        if binary.lower() in ("nvidia-smi", "nvidia-smi.exe"):
            try:
                import os
                for env in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
                    root = os.environ.get(env)
                    if not root:
                        continue
                    candidate = os.path.join(root, "NVIDIA Corporation", "NVSMI", "nvidia-smi.exe")
                    if os.path.isfile(candidate):
                        return candidate
            except Exception:
                pass

        return None

    def _init_thermal_query(self) -> bool:
        """Initializes Windows PDH query for thermal zone temperatures.

        Adds both 'High Precision Temperature' (tenths of Kelvin, or direct
        Celsius on some OEM systems) and the standard 'Temperature' counter
        as a fallback.
        """
        if not win32pdh:
            return False
        try:
            if self._thermal_query:
                return True

            self._thermal_query = win32pdh.OpenQuery()
            self._thermal_counters = []
            self._thermal_hp_counters = []

            try:
                _, instances = win32pdh.EnumObjectItems(None, None, "Thermal Zone Information", win32pdh.PERF_DETAIL_WIZARD)
                for instance in instances:
                    # High Precision Temperature (preferred — higher resolution)
                    try:
                        hp_path = f"\\Thermal Zone Information({instance})\\High Precision Temperature"
                        handle = win32pdh.AddCounter(self._thermal_query, hp_path)
                        self._thermal_hp_counters.append(handle)
                    except: pass
                    # Standard Temperature (fallback)
                    try:
                        counter_path = f"\\Thermal Zone Information({instance})\\Temperature"
                        handle = win32pdh.AddCounter(self._thermal_query, counter_path)
                        self._thermal_counters.append(handle)
                    except: continue
            except Exception as e:
                self.logger.debug("Failed to enum Thermal Zone counters: %s", e)

            # Initial collection to prime counters
            win32pdh.CollectQueryData(self._thermal_query)
            return bool(self._thermal_counters) or bool(self._thermal_hp_counters)
        except Exception as e:
            self.logger.debug("Failed to init thermal PDH query: %s", e)
            self._cleanup_thermal_query()
            return False

    def _cleanup_thermal_query(self) -> None:
        """Closes the thermal PDH query handle."""
        if self._thermal_query:
            try:
                win32pdh.CloseQuery(self._thermal_query)
            except Exception:
                pass
            self._thermal_query = None
            self._thermal_counters = []
            self._thermal_hp_counters = []

    def _init_power_query(self) -> bool:
        """Initializes Windows PDH query for Intel RAPL power counters (Energy Meter).

        Provides CPU package power (PKG) and Intel iGPU power (PP1) in milliwatts.
        Available on Intel systems without admin rights.
        """
        if not win32pdh:
            return False
        try:
            if self._power_query:
                return True

            self._power_query = win32pdh.OpenQuery()
            self._power_pkg_counter = None
            self._power_pp1_counter = None

            try:
                _, instances = win32pdh.EnumObjectItems(None, None, "Energy Meter", win32pdh.PERF_DETAIL_WIZARD)
                for instance in instances:
                    instance_lower = instance.lower()
                    try:
                        path = f"\\Energy Meter({instance})\\Power"
                        handle = win32pdh.AddCounter(self._power_query, path)
                        if 'pkg' in instance_lower and self._power_pkg_counter is None:
                            self._power_pkg_counter = handle
                        elif 'pp1' in instance_lower and self._power_pp1_counter is None:
                            self._power_pp1_counter = handle
                    except: continue
            except Exception as e:
                self.logger.debug("Failed to enum Energy Meter counters: %s", e)

            if self._power_pkg_counter is None and self._power_pp1_counter is None:
                self._cleanup_power_query()
                return False

            # Initial collection to prime
            win32pdh.CollectQueryData(self._power_query)
            return True
        except Exception as e:
            self.logger.debug("Failed to init power PDH query: %s", e)
            self._cleanup_power_query()
            return False

    def _cleanup_power_query(self) -> None:
        """Closes the power PDH query handle."""
        if self._power_query:
            try:
                win32pdh.CloseQuery(self._power_query)
            except Exception:
                pass
            self._power_query = None
            self._power_pkg_counter = None
            self._power_pp1_counter = None

    def _poll_cpu_power(self) -> Optional[float]:
        """
        Polls CPU power draw in watts, trying sources in order:
          1. PDH RAPL PKG (Intel — milliwatts, non-admin)
          2. LHM/OHM WMI (all vendors, requires admin)
        """
        # 1. PDH RAPL PKG
        if win32pdh:
            if not self._power_query:
                self._init_power_query()
            if self._power_query and self._power_pkg_counter is not None:
                try:
                    win32pdh.CollectQueryData(self._power_query)
                    _, val = win32pdh.GetFormattedCounterValue(self._power_pkg_counter, win32pdh.PDH_FMT_DOUBLE)
                    if val is not None and val > 0:
                        return val / 1000.0  # mW to W
                except Exception as e:
                    self.logger.debug("RAPL PKG power polling error: %s", e)

        # 2. LHM/OHM WMI fallback
        self._init_ohm_wmi()
        if self._wmi_ohm:
            try:
                sensors = self._wmi_ohm.ExecQuery(
                    "SELECT Value, Identifier, Name FROM Sensor WHERE SensorType='Power'"
                )
                for s in sensors:
                    identifier = str(getattr(s, 'Identifier', '')).lower()
                    if 'cpu' not in identifier:
                        continue
                    # Prefer 'package' or 'pkg' sensor over individual cores
                    name = str(getattr(s, 'Name', '')).lower()
                    if 'package' in name or 'pkg' in name or 'total' in name:
                        val = float(s.Value)
                        if 0.0 < val < 1000.0:
                            return val
                # If no package sensor, take first cpu power sensor
                for s in sensors:
                    identifier = str(getattr(s, 'Identifier', '')).lower()
                    if 'cpu' not in identifier:
                        continue
                    val = float(s.Value)
                    if 0.0 < val < 1000.0:
                        return val
            except Exception as e:
                self.logger.debug("LHM/OHM CPU power error: %s", e)

        return None

    def _init_ohm_wmi(self) -> None:
        """
        Probes for a running LibreHardwareMonitor or OpenHardwareMonitor instance
        and caches the WMI connection in self._wmi_ohm.
        _wmi_ohm == None  → not yet probed (or previous probe failed — will retry)
        _wmi_ohm == <obj> → connected and ready
        Failures are NOT permanently cached so the probe retries each poll cycle,
        allowing the app to pick up LHM/OHM if it starts after NetSpeedTray.
        """
        if self._wmi_ohm is not None or not win32com.client:
            return
        for ns in ("root\\LibreHardwareMonitor", "root\\OpenHardwareMonitor"):
            try:
                import pythoncom
                pythoncom.CoInitialize()
                obj = win32com.client.GetObject(f"winmgmts:{ns}")
                results = obj.ExecQuery("SELECT Name FROM Sensor WHERE SensorType='Temperature'")
                # Verify the namespace actually has sensor data.
                # LHM running without admin rights registers the namespace but exposes 0 sensors.
                count = sum(1 for _ in results)
                if count == 0:
                    if ns not in self._ohm_empty_ns_logged:
                        self._ohm_empty_ns_logged.add(ns)
                        self.logger.info(
                            "Hardware monitor: %s namespace exists but has 0 sensors. "
                            "Ensure LibreHardwareMonitor is running as Administrator.", ns
                        )
                    continue
                self._wmi_ohm = obj
                self.logger.info("Hardware monitor: connected to %s (%d temp sensors).", ns, count)
                return
            except Exception as e:
                self.logger.debug("Hardware monitor: %s probe failed: %s", ns, e)
        # Leave _wmi_ohm as None so we retry next poll (LHM may not be running yet)

    def _poll_cpu_temperature(self) -> Optional[float]:
        """
        Polls CPU temperature, trying sources in order:
          1. PDH Thermal Zone Information  (standard ACPI)
          2. LibreHardwareMonitor / OpenHardwareMonitor WMI  (if running)
          3. WMI MSAcpi_ThermalZoneTemperature  (legacy ACPI fallback)

        Note: Modern Intel/AMD CPUs often require a kernel-driver tool
        (LibreHardwareMonitor, HWiNFO64, etc.) — see the settings note.
        """
        # 1. PDH Thermal Zone Information
        if win32pdh:
            if not self._thermal_query:
                self._init_thermal_query()
            if self._thermal_query and (self._thermal_hp_counters or self._thermal_counters):
                try:
                    win32pdh.CollectQueryData(self._thermal_query)
                    readings = []

                    # 1a. High Precision Temperature (preferred)
                    for handle in self._thermal_hp_counters:
                        try:
                            _, val = win32pdh.GetFormattedCounterValue(handle, win32pdh.PDH_FMT_DOUBLE)
                            if val is not None:
                                # Standard: tenths of Kelvin → Celsius
                                celsius = (val / 10.0) - 273.15
                                if 0.0 < celsius < 150.0:
                                    readings.append(celsius)
                                # Some OEMs (HP, Dell) report direct Celsius
                                elif 15.0 < val < 110.0:
                                    readings.append(val)
                        except: continue

                    # 1b. Standard Temperature counter (fallback)
                    if not readings:
                        for handle in self._thermal_counters:
                            try:
                                _, val = win32pdh.GetFormattedCounterValue(handle, win32pdh.PDH_FMT_DOUBLE)
                                if val is not None:
                                    celsius = (val / 10.0) - 273.15
                                    if 0.0 < celsius < 150.0:
                                        readings.append(celsius)
                            except: continue

                    if readings:
                        return max(readings)
                except Exception as e:
                    self.logger.debug("Thermal PDH polling error: %s", e)

        # 2. LibreHardwareMonitor / OpenHardwareMonitor
        self._init_ohm_wmi()
        if self._wmi_ohm:
            try:
                sensors = self._wmi_ohm.ExecQuery(
                    "SELECT Value FROM Sensor WHERE SensorType='Temperature' AND Name='CPU Package'"
                )
                for s in sensors:
                    val = float(s.Value)
                    if 0.0 < val < 150.0:
                        return val
                # Some boards label it differently — return hottest CPU-named sensor
                sensors = self._wmi_ohm.ExecQuery(
                    "SELECT Value FROM Sensor WHERE SensorType='Temperature'"
                )
                readings = []
                for s in sensors:
                    name = str(s.Name).upper()
                    if "CPU" in name or "CORE" in name or "PACKAGE" in name:
                        val = float(s.Value)
                        if 0.0 < val < 150.0:
                            readings.append(val)
                if readings:
                    return max(readings)
            except Exception as e:
                self.logger.debug("OHM/LHM CPU temp error: %s", e)
                self._wmi_ohm = None

        # 3. WMI MSAcpi_ThermalZoneTemperature (legacy ACPI fallback)
        if not win32com.client:
            return None
        try:
            if not self._wmi:
                import pythoncom
                pythoncom.CoInitialize()
                try:
                    self._wmi = win32com.client.GetObject("winmgmts:\\\\.\\root\\wmi")
                except Exception:
                    self._wmi = win32com.client.GetObject("winmgmts:root\\wmi")
            temps = self._wmi.ExecQuery("SELECT CurrentTemperature FROM MSAcpi_ThermalZoneTemperature")
            for t in temps:
                raw = t.CurrentTemperature
                # Standard ACPI: tenths of Kelvin (valid range ~2932–3932 for 20–120°C)
                celsius = (raw / 10.0) - 273.15
                if 0.0 < celsius < 150.0:
                    return celsius
                # Some OEMs (HP, Dell, Lenovo) return direct Celsius instead
                if 15.0 < raw < 110.0:
                    self.logger.debug("ACPI temp raw=%s interpreted as direct Celsius", raw)
                    return float(raw)
        except Exception as e:
            self.logger.debug("CPU Temp WMI fallback error: %s", e)
            if "RPC server is unavailable" in str(e) or "0x800706ba" in str(e):
                self._wmi = None
        return None

    def run(self) -> None:
        """Main monitoring loop."""
        self.logger.info("StatsMonitorThread starting loop.")

        # Check once at thread startup, not per-iteration — is_rdp_session() is a
        # syscall and the session type does not change while the thread is running.
        # If the user connects via RDP after the app has started they must restart
        # the app for GPU monitoring to be suppressed.
        _in_rdp = is_rdp_session()
        if _in_rdp:
            self.logger.info("RDP session detected — GPU monitoring will be skipped.")

        while self._is_running:
            try:
                stats = {}
                
                # 1. Network (Always enabled for core functionality)
                network_counters = psutil.net_io_counters(pernic=True)
                if network_counters:
                    stats['network'] = network_counters
                
                # 2. CPU / RAM (Optional)
                if self.config.get('monitor_cpu_enabled', False):
                    # non-blocking (percpu=False)
                    stats['cpu'] = psutil.cpu_percent(interval=None)
                    if self.config.get('show_hardware_temps', False):
                        stats['cpu_temp'] = self._poll_cpu_temperature()
                    if self.config.get('show_hardware_power', False):
                        stats['cpu_power'] = self._poll_cpu_power()

                    # RAM is often grouped with CPU in simple monitors
                    mem = psutil.virtual_memory()
                    stats['ram_used'] = mem.used / (1024**3) # GB
                    stats['ram_total'] = mem.total / (1024**3) # GB

                # 3. GPU / VRAM (Optional — skipped entirely in RDP sessions)
                if self.config.get('monitor_gpu_enabled', False) and not _in_rdp:
                    try:
                        include_temp = bool(self.config.get('show_hardware_temps', False))
                        include_power = bool(self.config.get('show_hardware_power', False))
                        gpu = self._poll_gpu_hybrid(include_temp=include_temp, include_power=include_power)

                        stats['gpu'] = gpu.util
                        if include_temp:
                            stats['gpu_temp'] = gpu.temp
                        if include_power:
                            stats['gpu_power'] = gpu.power

                        if gpu.vram_used is not None:
                            stats['vram_used'] = gpu.vram_used / 1024.0  # MiB to GiB
                        if gpu.vram_total is not None:
                            stats['vram_total'] = gpu.vram_total / 1024.0  # MiB to GiB
                    except Exception as gpu_err:
                        self.logger.warning("GPU polling error (skipped, not counted against circuit breaker): %s", gpu_err)
                
                if stats:
                    self.stats_ready.emit(stats)

                # One-time LHM notice: if temps/power enabled but no readings after a few polls
                if not self._lhm_notice_emitted:
                    wants_temps = self.config.get('show_hardware_temps', False)
                    wants_power = self.config.get('show_hardware_power', False)
                    if wants_temps or wants_power:
                        self._lhm_check_polls += 1
                        # Wait 5 polls (~5s) to give LHM time to be detected
                        if self._lhm_check_polls >= 5:
                            has_any_reading = any(
                                stats.get(k) is not None
                                for k in ('cpu_temp', 'gpu_temp', 'cpu_power', 'gpu_power')
                            )
                            if not has_any_reading:
                                self._lhm_notice_emitted = True
                                self.lhm_not_detected.emit()

                # Success - reset circuit breaker
                if self.consecutive_errors > 0:
                    self.consecutive_errors = 0
                    
            except Exception as e:
                self.consecutive_errors += 1
                self.logger.error("Error fetching stats (Attempt %d/10): %s", self.consecutive_errors, e)
                
                if self.consecutive_errors > 10:
                    self.logger.critical("Circuit breaker tripped. Stopping monitor thread.")
                    self.error_occurred.emit(f"Critical Hardware Monitor Failure: {e}")
                    self._is_running = False
                    break
            
            # Responsive sleep
            sleep_remaining = self.interval
            while sleep_remaining > 0 and self._is_running:
                sleep_slice = min(0.1, sleep_remaining)
                time.sleep(sleep_slice)
                sleep_remaining -= sleep_slice

        self._cleanup_gpu_query()
        self._cleanup_thermal_query()
        self._cleanup_power_query()
        self._cleanup_ohm_wmi()
        self._cleanup_com()

    def _cleanup_ohm_wmi(self) -> None:
        """Releases the cached WMI connection to LHM/OHM."""
        if self._wmi_ohm is not None and self._wmi_ohm is not False:
            try:
                del self._wmi_ohm
            except Exception:
                pass
        self._wmi_ohm = None

    def _cleanup_com(self) -> None:
        """Releases COM apartment initialised for WMI access."""
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass

    def stop(self) -> None:
        """Gracefully stops the monitoring loop."""
        self._is_running = False
        self.wait(constants.timeouts.MONITOR_THREAD_STOP_WAIT_MS)
        self.logger.info("StatsMonitorThread stopped.")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/controller.py
# ═════════════════════════════════════════════════════════════════════════

"""
Controller module for NetSpeedTray.

This module defines the StatsController, which manages system data acquisition,
including network speeds, CPU utilization, and GPU utilization.
"""

import logging
import time
from typing import Dict, Any, List, Optional, TYPE_CHECKING, Tuple

from PyQt6.QtCore import pyqtSignal, QObject
import psutil

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.network_utils import get_primary_interface_name

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged]     from netspeedtray.core.widget_state import WidgetState
# [merged] 
logger = logging.getLogger("NetSpeedTray.StatsController")


class StatsController(QObject):
    """
    Manages hardware data processing and UI dispatching.
    """
    # Signal for network speeds (aggregated upload/download in Mbps)
    display_speed_updated = pyqtSignal(float, float)
    
    # New signals for hardware utilization (%)
    cpu_usage_updated = pyqtSignal(float)
    gpu_usage_updated = pyqtSignal(float)
    cpu_temp_updated = pyqtSignal(float)
    gpu_temp_updated = pyqtSignal(float)
    cpu_power_updated = pyqtSignal(float)
    gpu_power_updated = pyqtSignal(float)
    ram_info_updated = pyqtSignal(float, float) # (used, total) in GB
    vram_info_updated = pyqtSignal(float, float) # (used, total) in GB


    def __init__(self, config: Dict[str, Any], widget_state: 'WidgetState') -> None:
        super().__init__()
        self.logger = logger
        self.config = config
        self.widget_state = widget_state
        self.view: Optional['NetworkSpeedWidget'] = None
        
        # Network specific state
        self.last_check_time: float = 0.0
        self.last_interface_counters: Dict[str, Any] = {}
        self.current_speed_data: Dict[str, Tuple[float, float]] = {}
        self.primary_interface: Optional[str] = None
        self.last_primary_check_time: float = 0.0
        self.repriming_needed: int = 0
        
        from collections import deque
        self.recent_speeds: Dict[str, deque] = {}

        mode = self.config.get("interface_mode", "auto")
        self.logger.info("StatsController initialized (interface_mode=%s).", mode)


    def set_view(self, view: 'NetworkSpeedWidget') -> None:
        """Connects the controller to the main widget view."""
        self.view = view
        self.display_speed_updated.connect(self.view.update_display_speeds)
        
        # Connect new signals to view if methods exist
        # (We will add these methods to the widget later)
        if hasattr(self.view, 'update_cpu_usage'):
            self.cpu_usage_updated.connect(self.view.update_cpu_usage)
        if hasattr(self.view, 'update_gpu_usage'):
            self.gpu_usage_updated.connect(self.view.update_gpu_usage)
        if hasattr(self.view, 'update_cpu_temp'):
            self.cpu_temp_updated.connect(self.view.update_cpu_temp)
        if hasattr(self.view, 'update_gpu_temp'):
            self.gpu_temp_updated.connect(self.view.update_gpu_temp)
        if hasattr(self.view, 'update_cpu_power'):
            self.cpu_power_updated.connect(self.view.update_cpu_power)
        if hasattr(self.view, 'update_gpu_power'):
            self.gpu_power_updated.connect(self.view.update_gpu_power)
        if hasattr(self.view, 'update_ram_info'):
            self.ram_info_updated.connect(self.view.update_ram_info)
        if hasattr(self.view, 'update_vram_info'):
            self.vram_info_updated.connect(self.view.update_vram_info)
            
        self.logger.debug("View set and signals connected.")


    def handle_stats(self, stats: Dict[str, Any]) -> None:
        """
        Unified handler for all hardware statistics.
        """
        # 1. Handle Network
        if 'network' in stats:
            self._handle_network_counters(stats['network'])
            
        if 'cpu' in stats or 'gpu' in stats:
            cpu = stats.get('cpu')
            gpu = stats.get('gpu')
            cpu_temp = stats.get('cpu_temp')
            gpu_temp = stats.get('gpu_temp')
            cpu_power = stats.get('cpu_power')
            gpu_power = stats.get('gpu_power')
            ram_used = stats.get('ram_used')
            ram_total = stats.get('ram_total')
            vram_used = stats.get('vram_used')
            vram_total = stats.get('vram_total')

            # Emit signals for UI components
            if cpu is not None:
                self.cpu_usage_updated.emit(cpu)
                if self.widget_state:
                    self.widget_state.add_hardware_stat('cpu', cpu)
            if gpu is not None:
                self.gpu_usage_updated.emit(gpu)
                if self.widget_state:
                    self.widget_state.add_hardware_stat('gpu', gpu)
            if cpu_temp is not None:
                self.cpu_temp_updated.emit(cpu_temp)
            if gpu_temp is not None:
                self.gpu_temp_updated.emit(gpu_temp)
            if cpu_power is not None:
                self.cpu_power_updated.emit(cpu_power)
            if gpu_power is not None:
                self.gpu_power_updated.emit(gpu_power)
                
            # 4. Handle RAM / VRAM Info
            if stats.get('ram_used') is not None and stats.get('ram_total') is not None:
                self.ram_info_updated.emit(stats['ram_used'], stats['ram_total'])
                
            if stats.get('vram_used') is not None:
                v_total = stats.get('vram_total')
                v_total_val = float(v_total) if v_total is not None else -1.0
                self.vram_info_updated.emit(stats['vram_used'], v_total_val)


    def _handle_network_counters(self, current_counters: Dict[str, Any]) -> None:
        """Processes raw network counters (logic moved from handle_network_counters)."""
        current_time = time.monotonic()
        
        if not current_counters:
            self.display_speed_updated.emit(0.0, 0.0)
            return

        if not self.last_interface_counters:
            self.last_check_time = current_time
            self.last_interface_counters = current_counters
            return

        time_diff = current_time - self.last_check_time
        update_interval = self.config.get("update_rate", 1.0)

        if time_diff < (update_interval * 0.5):
            return
            
        validity_threshold = max(10.0, update_interval * 5.0)

        if time_diff > validity_threshold:
            self.repriming_needed = 2
            self.last_check_time = current_time
            self.last_interface_counters = current_counters
            self.display_speed_updated.emit(0.0, 0.0)
            return

        if self.repriming_needed > 0:
            self.last_check_time = current_time
            self.last_interface_counters = current_counters
            self.display_speed_updated.emit(0.0, 0.0)
            self.repriming_needed -= 1
            return

        self.current_speed_data.clear()

        for name, current in current_counters.items():
            last = self.last_interface_counters.get(name)
            if last:
                if current.bytes_sent < last.bytes_sent or current.bytes_recv < last.bytes_recv:
                    continue

                up_diff = current.bytes_sent - last.bytes_sent
                down_diff = current.bytes_recv - last.bytes_recv
                safe_time_diff = max(time_diff, constants.network.speed.MIN_TIME_DIFF)

                up_speed_bps = int(up_diff / safe_time_diff)
                down_speed_bps = int(down_diff / safe_time_diff)
                
                max_speed_bps = constants.network.interface.MAX_REASONABLE_SPEED_BPS
                
                try:
                    if_stats = psutil.net_if_stats()
                    if name in if_stats:
                        link_speed_mbps = if_stats[name].speed
                        if link_speed_mbps > 0:
                            max_speed_bps = int((link_speed_mbps * 1_000_000 / 8) * 1.05)
                except Exception:
                    pass

                if up_speed_bps > max_speed_bps or down_speed_bps > max_speed_bps:
                    continue

                final_up_speed_bps = up_speed_bps
                final_down_speed_bps = down_speed_bps
                
                if name not in self.recent_speeds:
                    from collections import deque
                    self.recent_speeds[name] = deque(maxlen=20)
                
                recent_history = self.recent_speeds[name]
                if recent_history and len(recent_history) >= 5:
                    recent_ups = [s[0] for s in recent_history]
                    recent_downs = [s[1] for s in recent_history]
                    
                    recent_up_avg = sum(sorted(recent_ups)[1:-1]) / max(1, len(recent_ups) - 2) if len(recent_ups) > 2 else sum(recent_ups) / len(recent_ups)
                    recent_down_avg = sum(sorted(recent_downs)[1:-1]) / max(1, len(recent_downs) - 2) if len(recent_downs) > 2 else sum(recent_downs) / len(recent_downs)
                    
                    if recent_up_avg > 1000 and final_up_speed_bps > recent_up_avg * 5.0:
                        final_up_speed_bps = int(recent_up_avg * 2.0)
                    
                    if recent_down_avg > 1000 and final_down_speed_bps > recent_down_avg * 5.0:
                        final_down_speed_bps = int(recent_down_avg * 2.0)

                self.current_speed_data[name] = (final_up_speed_bps, final_down_speed_bps)
                self.recent_speeds[name].append((up_speed_bps, down_speed_bps))

        agg_upload, agg_download = self._aggregate_for_display(self.current_speed_data)

        if self.current_speed_data:
            if self.widget_state:
                self.widget_state.add_speed_data(self.current_speed_data, aggregated_up=agg_upload, aggregated_down=agg_download)

        upload_mbps = (agg_upload * 8) / 1_000_000
        download_mbps = (agg_download * 8) / 1_000_000
        
        self.display_speed_updated.emit(upload_mbps, download_mbps)

        self.last_check_time = current_time
        self.last_interface_counters = current_counters


    def get_active_interfaces(self) -> List[str]:
        """Returns active interface names."""
        if not self.current_speed_data:
            return []
        return [name for name, (up_speed, down_speed) in self.current_speed_data.items() if up_speed > 1.0 or down_speed > 1.0]


    def _aggregate_for_display(self, per_interface_speeds: Dict[str, Tuple[float, float]]) -> Tuple[float, float]:
        """Aggregates speeds based on mode."""
        mode = self.config.get("interface_mode", "auto")

        if mode == "selected":
            selected = self.config.get("selected_interfaces", [])
            total_up = sum(up for name, (up, down) in per_interface_speeds.items() if name in selected)
            total_down = sum(down for name, (up, down) in per_interface_speeds.items() if name in selected)
            return total_up, total_down

        elif mode == "auto":
            self._update_primary_interface_name()
            return per_interface_speeds.get(self.primary_interface, (0.0, 0.0)) if self.primary_interface else (0.0, 0.0)

        elif mode == "all_physical":
            exclusions = self.config.get("excluded_interfaces", constants.network.interface.DEFAULT_EXCLUSIONS)
            total_up = sum(up for name, (up, down) in per_interface_speeds.items() if not any(kw in name.lower() for kw in exclusions))
            total_down = sum(down for name, (up, down) in per_interface_speeds.items() if not any(kw in name.lower() for kw in exclusions))
            return total_up, total_down

        else: # virtual or unknown
            return self._sum_all(per_interface_speeds)


    def _sum_all(self, per_interface_speeds: Dict[str, Tuple[float, float]]) -> Tuple[float, float]:
        """Sums all speeds."""
        total_up = sum(up for up, down in per_interface_speeds.values())
        total_down = sum(down for up, down in per_interface_speeds.values())
        return total_up, total_down


    def _update_primary_interface_name(self) -> None:
        """Updates primary interface, logging changes for field diagnosis."""
        previous = self.primary_interface
        try:
            self.primary_interface = get_primary_interface_name()
        except Exception:
            self.primary_interface = None
        if previous != self.primary_interface:
            self.logger.info(
                "Primary network interface changed: %r -> %r", previous, self.primary_interface
            )


    def get_available_interfaces(self) -> List[str]:
        """Returns available interfaces for UI."""
        try:
            all_if = psutil.net_io_counters(pernic=True).keys()
            exclusions = self.config.get("excluded_interfaces", constants.network.interface.DEFAULT_EXCLUSIONS)
            return sorted([n for n in all_if if not any(kw in n.lower() for kw in exclusions)])
        except Exception:
            return []


    def apply_config(self, config: Dict[str, Any]) -> None:
        """Applies configuration."""
        self.config = config.copy()


    def cleanup(self) -> None:
        """Cleanup resources."""
        if self.view:
            try:
                self.display_speed_updated.disconnect(self.view.update_display_speeds)
                if hasattr(self.view, 'update_cpu_usage'):
                    self.cpu_usage_updated.disconnect(self.view.update_cpu_usage)
                if hasattr(self.view, 'update_gpu_usage'):
                    self.gpu_usage_updated.disconnect(self.view.update_gpu_usage)
            except (TypeError, RuntimeError):
                pass
            self.view = None
        self.last_interface_counters.clear()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/core/database.py
# ═════════════════════════════════════════════════════════════════════════

"""
Database Management Module.

This module houses the `DatabaseWorker` class, which is responsible for all
asynchronous SQLite operations, ensuring the main UI thread remains responsive.
"""

import logging
import sqlite3
import threading
import shutil
import time
from collections import deque
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Deque, Dict, List, Optional, Tuple

from PyQt6.QtCore import QObject, QThread, pyqtSignal

# [merged] from netspeedtray import constants

# Logger Setup
logger = logging.getLogger("NetSpeedTray.Core.Database")


class DatabaseWorker(QThread):
    """
    A dedicated QThread to handle all blocking SQLite database operations,
    ensuring the main UI thread remains responsive at all times.
    """
    error = pyqtSignal(str)
    database_updated = pyqtSignal()

    _DB_VERSION = 6  # Covering indexes, metadata tracking, eager aggregation, sample_count, hardware stats, hardware hourly

    def __init__(self, db_path: Path, parent: Optional[QObject] = None) -> None:
        super().__init__(parent)
        self.db_path = db_path
        self.conn: Optional[sqlite3.Connection] = None
        self._queue: Deque[Tuple[str, Any]] = deque()
        self._stop_event = threading.Event()
        self.logger = logging.getLogger(f"NetSpeedTray.{self.__class__.__name__}")


    def run(self) -> None:
        """The main event loop for the database thread with retry logic."""
        max_retries = 5
        base_delay = constants.timers.MINIMUM_INTERVAL_MS / 1000.0 # Use sane base
        max_delay = 30.0

        initialized = False
        for attempt in range(max_retries):
            try:
                self._initialize_connection()
                self._check_and_create_schema()
                initialized = True
                break
            except sqlite3.Error as e:
                delay = min(max_delay, base_delay * (2 ** attempt))
                self.logger.error("Database initialization attempt %d failed: %s. Retrying in %.2fs...", attempt + 1, e, delay)
                if attempt < max_retries - 1:
                    self.msleep(int(delay * 1000))
        
        if not initialized:
            self.logger.critical("Database initialization failed after %d attempts.", max_retries)
            self.error.emit(f"Critical: Database initialization failed.")
            return

        self.logger.debug("Database worker thread started successfully.")
        while not self._stop_event.is_set():
            if self._queue:
                task, data = self._queue.popleft()
                try:
                    self._execute_task(task, data)
                except sqlite3.Error as e:
                    self.logger.error("Database error during task execution: %s", e)
                    if "closed" in str(e).lower() or "database is locked" in str(e).lower():
                        self._reconnect()
            else:
                self.msleep(100)

        self._close_connection()


    def stop(self) -> None:
        """Signals the worker thread to stop and waits for it to finish."""
        self.logger.debug("Stopping database worker thread...")
        self._stop_event.set()


    def enqueue_task(self, task: str, data: Any = None) -> None:
        """Adds a task to the worker's queue for asynchronous execution."""
        self._queue.append((task, data))


    def _execute_task(self, task: str, data: Any) -> None:
        """Dispatches a task to the appropriate handler method."""
        handlers = {
            "persist_speed": self._persist_speed_batch,
            "persist_hardware": self._persist_hardware_batch,
            "maintenance": self._run_maintenance,
        }
        handler = handlers.get(task)
        if handler:
            try:
                if task == "maintenance" and isinstance(data, tuple) and len(data) == 2:
                    config, now_override = data
                    handler(config, now=now_override)
                else:
                    handler(data)
            except sqlite3.Error as e:
                self.logger.error("Database error executing task '%s': %s", task, e)
                self.error.emit(f"Database error: {e}")
        else:
            self.logger.warning("Unknown database task requested: %s", task)


    def _initialize_connection(self) -> None:
        """Establishes the SQLite connection and sets PRAGMAs for performance."""
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(self.db_path, timeout=10, detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES)
        self.conn.execute("PRAGMA journal_mode = WAL;")
        self.conn.execute("PRAGMA foreign_keys = ON;")
        self.conn.execute("PRAGMA busy_timeout = 5000;")


    def _close_connection(self) -> None:
        """Commits any final changes and closes the database connection."""
        if self.conn:
            self.conn.commit()
            self.conn.close()
            self.conn = None


    def _get_current_db_version(self) -> int:
        """Retrieves the current database version, returning 0 if not found/invalid."""
        try:
            cursor = self.conn.cursor()
            cursor.execute("SELECT value FROM metadata WHERE key = 'db_version'")
            row = cursor.fetchone()
            return int(row[0]) if row else 0
        except: return 0


    def _backup_database(self) -> bool:
        """Backs up the current database file before critical operations."""
        try:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = self.db_path.with_suffix(f".db.bak.v{self._get_current_db_version()}_{timestamp}")
            self.logger.info("Backing up database to: %s", backup_path)
            shutil.copy2(self.db_path, backup_path)
            return True
        except: return False


    def _migrate_schema(self, current_version: int) -> None:
        """Handles migration from current_version to _DB_VERSION."""
        self.logger.info("Migrating database from version %d to %d...", current_version, self._DB_VERSION)
        
        self._backup_database()

        try:
            for ver in range(current_version, self._DB_VERSION):
                next_ver = ver + 1
                migration_method_name = f"_migrate_v{ver}_to_v{next_ver}"
                migration_method = getattr(self, migration_method_name, None)
                
                if migration_method:
                     self.logger.info("Running migration: %s", migration_method_name)
                     migration_method(self.conn.cursor())
                else:
                     self.logger.warning("No migration method found for v%d -> v%d. Updating version number only.", ver, next_ver)

                self.conn.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('db_version', ?)", (str(next_ver),))
                self.conn.commit()
                self.logger.info("Successfully migrated to version %d.", next_ver)

        except Exception:
            self.conn.rollback()
            raise 

    def _migrate_v5_to_v6(self, cursor: sqlite3.Cursor) -> None:
        """Migration v5 to v6: Add hardware_stats_hour table for long-term hardware history."""
        self.logger.info("Executing v5->v6 migration: Adding hardware_stats_hour table.")
        cursor.executescript(f"""
            CREATE TABLE IF NOT EXISTS {constants.data.HARDWARE_STATS_TABLE_HOUR} (
                timestamp INTEGER NOT NULL,
                stat_type TEXT NOT NULL,
                avg_value REAL NOT NULL,
                max_value REAL NOT NULL,
                sample_count INTEGER NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX IF NOT EXISTS idx_hw_hour_timestamp ON {constants.data.HARDWARE_STATS_TABLE_HOUR} (timestamp DESC);
        """)

    def _migrate_v4_to_v5(self, cursor: sqlite3.Cursor) -> None:
        """Migration v4 to v5: Add hardware stats tables."""
        self.logger.info("Executing v4->v5 migration: Adding hardware stats tables.")
        cursor.executescript(f"""
            CREATE TABLE IF NOT EXISTS {constants.data.HARDWARE_STATS_TABLE_RAW} (
                timestamp INTEGER NOT NULL,
                stat_type TEXT NOT NULL,
                value REAL NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX IF NOT EXISTS idx_hw_raw_timestamp ON {constants.data.HARDWARE_STATS_TABLE_RAW} (timestamp DESC);

            CREATE TABLE IF NOT EXISTS {constants.data.HARDWARE_STATS_TABLE_MINUTE} (
                timestamp INTEGER NOT NULL,
                stat_type TEXT NOT NULL,
                avg_value REAL NOT NULL,
                max_value REAL NOT NULL,
                sample_count INTEGER NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX IF NOT EXISTS idx_hw_minute_timestamp ON {constants.data.HARDWARE_STATS_TABLE_MINUTE} (timestamp DESC);
        """)

    def _migrate_v3_to_v4(self, cursor: sqlite3.Cursor) -> None:
        """
        Migration from v3 to v4:
        - Add sample_count column to aggregated tables to allow accurate averaging and bandwidth calculation.
        """
        self.logger.info("Executing v3->v4 migration: Adding sample_count column.")
        
        # Add sample_count column to minute and hour tables
        # Using DEFAULT 1 ensures existing data is treated as representing 1 second/minute respectively
        # (though this is an approximation for legacy data, it's safer than NULL).
        try:
            cursor.execute(f"ALTER TABLE {constants.data.SPEED_TABLE_MINUTE} ADD COLUMN sample_count INTEGER NOT NULL DEFAULT 1")
            cursor.execute(f"ALTER TABLE {constants.data.SPEED_TABLE_HOUR} ADD COLUMN sample_count INTEGER NOT NULL DEFAULT 1")
        except sqlite3.OperationalError as e:
            if "duplicate column name" in str(e).lower():
                self.logger.warning("sample_count column already exists.")
            else:
                raise

    def _migrate_v2_to_v3(self, cursor: sqlite3.Cursor) -> None:
        """
        Migration from v2 to v3:
        - Drop old simple indexes, add covering indexes for graph queries
        - Add created_at metadata
        - Create total_bandwidth table if missing
        """
        self.logger.info("Executing v2->v3 migration: Adding covering indexes and metadata.")
        
        # Drop old indexes (they may not exist, hence IF EXISTS)
        cursor.execute("DROP INDEX IF EXISTS idx_minute_interface_timestamp")
        cursor.execute("DROP INDEX IF EXISTS idx_minute_timestamp")
        cursor.execute("DROP INDEX IF EXISTS idx_hour_interface_timestamp")
        cursor.execute("DROP INDEX IF EXISTS idx_hour_timestamp")
        
        # Create covering indexes
        cursor.execute(f"""
            CREATE INDEX IF NOT EXISTS idx_minute_covering ON {constants.data.SPEED_TABLE_MINUTE} 
            (timestamp DESC, interface_name, upload_avg, download_avg)
        """)
        cursor.execute(f"""
            CREATE INDEX IF NOT EXISTS idx_hour_covering ON {constants.data.SPEED_TABLE_HOUR} 
            (timestamp DESC, interface_name, upload_avg, download_avg)
        """)
        
        # Add created_at metadata if missing
        now_ts = int(datetime.now().timestamp())
        cursor.execute("INSERT OR IGNORE INTO metadata (key, value) VALUES ('created_at', ?)", (str(now_ts),))
        
        # Create total_bandwidth table if missing
        cursor.execute(f"""
            CREATE TABLE IF NOT EXISTS {constants.data.BANDWIDTH_TABLE} (
                interface_name TEXT PRIMARY KEY,
                total_upload_bytes REAL NOT NULL DEFAULT 0,
                total_download_bytes REAL NOT NULL DEFAULT 0
            )
        """)


    def _check_and_create_schema(self) -> None:
        """Checks/creates schema."""
        current_version = self._get_current_db_version()

        if current_version == self._DB_VERSION:
            self.logger.debug("Database schema is up to date (Version %d).", self._DB_VERSION)
            return

        if current_version > 0:
             self.logger.info("Database version mismatch (Current: %d, Target: %d). Attempting migration...", current_version, self._DB_VERSION)
             try:
                 self._migrate_schema(current_version)
                 return
             except Exception as e:
                 self.logger.error("Migration failed: %s", e)
        
        # Build fresh
        cursor = self.conn.cursor()
        self.logger.info("Building fresh database schema (Version %d)...", self._DB_VERSION)
        
        self.logger.info("Dropping old tables...")
        cursor.execute("PRAGMA foreign_keys = OFF;")
        for table in [constants.data.SPEED_TABLE_RAW, constants.data.SPEED_TABLE_MINUTE,
                      constants.data.SPEED_TABLE_HOUR, constants.data.BANDWIDTH_TABLE,
                      constants.data.HARDWARE_STATS_TABLE_RAW, constants.data.HARDWARE_STATS_TABLE_MINUTE,
                      constants.data.HARDWARE_STATS_TABLE_HOUR]:
            cursor.execute(f"DROP TABLE IF EXISTS {table}")
        cursor.execute("DROP TABLE IF EXISTS metadata")
        cursor.execute("PRAGMA foreign_keys = ON;")

        now_ts = int(datetime.now().timestamp())
        self.logger.info("Creating new database schema (Version %d)...", self._DB_VERSION)
        cursor.executescript(f"""
            CREATE TABLE metadata (key TEXT PRIMARY KEY, value TEXT NOT NULL);
            INSERT INTO metadata (key, value) VALUES ('db_version', '{self._DB_VERSION}');
            INSERT INTO metadata (key, value) VALUES ('created_at', '{now_ts}');

            CREATE TABLE {constants.data.SPEED_TABLE_RAW} (
                timestamp INTEGER NOT NULL, interface_name TEXT NOT NULL,
                upload_bytes_sec REAL NOT NULL, download_bytes_sec REAL NOT NULL,
                PRIMARY KEY (timestamp, interface_name)
            );
            CREATE INDEX idx_raw_timestamp ON {constants.data.SPEED_TABLE_RAW} (timestamp DESC);

            CREATE TABLE {constants.data.SPEED_TABLE_MINUTE} (
                timestamp INTEGER NOT NULL, interface_name TEXT NOT NULL,
                upload_avg REAL NOT NULL, download_avg REAL NOT NULL,
                upload_max REAL NOT NULL, download_max REAL NOT NULL,
                sample_count INTEGER NOT NULL DEFAULT 1,
                PRIMARY KEY (timestamp, interface_name)
            );
            CREATE INDEX idx_minute_covering ON {constants.data.SPEED_TABLE_MINUTE} (timestamp DESC, interface_name, upload_avg, download_avg);

            CREATE TABLE {constants.data.SPEED_TABLE_HOUR} (
                timestamp INTEGER NOT NULL, interface_name TEXT NOT NULL,
                upload_avg REAL NOT NULL, download_avg REAL NOT NULL,
                upload_max REAL NOT NULL, download_max REAL NOT NULL,
                sample_count INTEGER NOT NULL DEFAULT 1,
                PRIMARY KEY (timestamp, interface_name)
            );
            CREATE INDEX idx_hour_covering ON {constants.data.SPEED_TABLE_HOUR} (timestamp DESC, interface_name, upload_avg, download_avg);

            CREATE TABLE {constants.data.BANDWIDTH_TABLE} (
                interface_name TEXT PRIMARY KEY,
                total_upload_bytes REAL NOT NULL DEFAULT 0,
                total_download_bytes REAL NOT NULL DEFAULT 0
            );

            CREATE TABLE {constants.data.HARDWARE_STATS_TABLE_RAW} (
                timestamp INTEGER NOT NULL, stat_type TEXT NOT NULL, value REAL NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX idx_hw_raw_timestamp ON {constants.data.HARDWARE_STATS_TABLE_RAW} (timestamp DESC);

            CREATE TABLE {constants.data.HARDWARE_STATS_TABLE_MINUTE} (
                timestamp INTEGER NOT NULL, stat_type TEXT NOT NULL,
                avg_value REAL NOT NULL, max_value REAL NOT NULL,
                sample_count INTEGER NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX idx_hw_minute_timestamp ON {constants.data.HARDWARE_STATS_TABLE_MINUTE} (timestamp DESC);

            CREATE TABLE {constants.data.HARDWARE_STATS_TABLE_HOUR} (
                timestamp INTEGER NOT NULL, stat_type TEXT NOT NULL,
                avg_value REAL NOT NULL, max_value REAL NOT NULL,
                sample_count INTEGER NOT NULL,
                PRIMARY KEY (timestamp, stat_type)
            );
            CREATE INDEX idx_hw_hour_timestamp ON {constants.data.HARDWARE_STATS_TABLE_HOUR} (timestamp DESC);
        """)
        self.conn.commit()
        self.logger.info("New database schema created successfully.")


    def _persist_speed_batch(self, batch: List[Tuple[int, str, float, float]]) -> None:
        """Persists network speed data."""
        if not batch or self.conn is None: return
        
        self.logger.debug("Persisting batch of %d speed records...", len(batch))
        cursor = self.conn.cursor()
        try:
            cursor.executemany(
                f"INSERT OR IGNORE INTO {constants.data.SPEED_TABLE_RAW} (timestamp, interface_name, upload_bytes_sec, download_bytes_sec) VALUES (?, ?, ?, ?)",
                batch
            )
            self.conn.commit()
            self.database_updated.emit()
        except sqlite3.Error as e:
            self.logger.error("Failed to persist speed batch: %s", e)
            self.conn.rollback()


    def _persist_hardware_batch(self, batch: List[Tuple[int, str, float]]) -> None:
        """Persists hardware utilization data."""
        if not batch or self.conn is None: return
        self.logger.debug("Persisting batch of %d hardware records...", len(batch))
        cursor = self.conn.cursor()
        try:
            cursor.executemany(
                f"INSERT OR IGNORE INTO {constants.data.HARDWARE_STATS_TABLE_RAW} (timestamp, stat_type, value) VALUES (?, ?, ?)",
                batch
            )
            self.conn.commit()
            self.database_updated.emit()
        except sqlite3.Error as e:
            self.logger.error("Failed to persist hardware batch: %s", e)
            self.conn.rollback()


    def _run_maintenance(self, data: Dict[str, Any], now: Optional[datetime] = None) -> None:
        """Runs maintenance."""
        if self.conn is None: return
        
        config = data
        _now = now or datetime.now()
        
        self.logger.info("Starting periodic database maintenance...")
        cursor = self.conn.cursor()
        try:
            self._aggregate_raw_to_minute(cursor, _now)
            self._aggregate_minute_to_hour(cursor, _now)
            self._aggregate_hardware_raw_to_minute(cursor, _now)
            self._aggregate_hardware_minute_to_hour(cursor, _now)
            pruned = self._prune_data_with_grace_period(cursor, config, _now)
            self._prune_hardware_data(cursor, config, _now)
            
            self.conn.commit()
            
            cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('last_maintenance_at', ?)", (str(int(_now.timestamp())),))
            self.conn.commit()
            
            self.logger.info("Database maintenance tasks committed successfully.")
            
            if pruned:
                self.logger.info("Significant data pruned, running VACUUM...")
                self.conn.execute("VACUUM;")
                self.logger.info("VACUUM complete.")

            self.database_updated.emit()
        except sqlite3.Error as e:
            self.logger.error("Maintenance failed: %s", e)
            self.conn.rollback()


    def _aggregate_hardware_raw_to_minute(self, cursor: sqlite3.Cursor, now: datetime) -> None:
        """Aggregates hardware stats older than 24 hours."""
        cutoff = int((now - timedelta(hours=24)).timestamp())
        self.logger.debug("Aggregating raw hardware data older than %s...", datetime.fromtimestamp(cutoff))
        cursor.execute(f"""
            INSERT OR IGNORE INTO {constants.data.HARDWARE_STATS_TABLE_MINUTE} (timestamp, stat_type, avg_value, max_value, sample_count)
            SELECT (timestamp / 60) * 60, stat_type, AVG(value), MAX(value), COUNT(*)
            FROM {constants.data.HARDWARE_STATS_TABLE_RAW}
            WHERE timestamp < ?
            GROUP BY (timestamp / 60) * 60, stat_type
        """, (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Aggregated %d per-minute hardware records.", cursor.rowcount)
        cursor.execute(f"DELETE FROM {constants.data.HARDWARE_STATS_TABLE_RAW} WHERE timestamp < ?", (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Pruned %d raw hardware records after aggregation.", cursor.rowcount)


    def _aggregate_hardware_minute_to_hour(self, cursor: sqlite3.Cursor, now: datetime) -> None:
        """Aggregates per-minute hardware stats older than 30 days into per-hour records."""
        cutoff = int((now - timedelta(days=30)).timestamp())
        self.logger.debug("Aggregating minute hardware data older than %s...", datetime.fromtimestamp(cutoff))
        cursor.execute(f"""
            INSERT OR REPLACE INTO {constants.data.HARDWARE_STATS_TABLE_HOUR} (timestamp, stat_type, avg_value, max_value, sample_count)
            SELECT
                (timestamp / 3600) * 3600 AS hour_timestamp,
                stat_type,
                SUM(avg_value * sample_count) / NULLIF(SUM(sample_count), 0),
                MAX(max_value),
                SUM(sample_count)
            FROM {constants.data.HARDWARE_STATS_TABLE_MINUTE}
            WHERE timestamp < ?
            GROUP BY hour_timestamp, stat_type
        """, (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Aggregated %d per-hour hardware records.", cursor.rowcount)
        cursor.execute(f"DELETE FROM {constants.data.HARDWARE_STATS_TABLE_MINUTE} WHERE timestamp < ?", (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Pruned %d minute hardware records after aggregation.", cursor.rowcount)

    def _prune_hardware_data(self, cursor: sqlite3.Cursor, config: Dict[str, Any], now: datetime) -> None:
        """Prunes hourly hardware stats using the same retention period as speed data."""
        retention_days = config.get("keep_data", 365)
        cutoff = int((now - timedelta(days=retention_days)).timestamp())
        cursor.execute(f"DELETE FROM {constants.data.HARDWARE_STATS_TABLE_HOUR} WHERE timestamp < ?", (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Pruned %d hourly hardware records older than %d days.", cursor.rowcount, retention_days)


    def _aggregate_raw_to_minute(self, cursor: sqlite3.Cursor, now: datetime) -> None:
        """Aggregates per-second data older than 24 hours into per-minute averages/maxes."""
        cutoff = int((now - timedelta(hours=24)).timestamp())
        self.logger.debug("Aggregating raw data older than %s...", datetime.fromtimestamp(cutoff))
        
        cursor.execute(f"""
            INSERT OR IGNORE INTO {constants.data.SPEED_TABLE_MINUTE} (timestamp, interface_name, upload_avg, download_avg, upload_max, download_max, sample_count)
            SELECT
                (timestamp / 60) * 60 AS minute_timestamp,
                interface_name,
                AVG(upload_bytes_sec),
                AVG(download_bytes_sec),
                MAX(upload_bytes_sec),
                MAX(download_bytes_sec),
                COUNT(*)
            FROM {constants.data.SPEED_TABLE_RAW}
            WHERE timestamp < ?
            GROUP BY minute_timestamp, interface_name
        """, (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Aggregated %d per-minute records.", cursor.rowcount)
        
        cursor.execute(f"DELETE FROM {constants.data.SPEED_TABLE_RAW} WHERE timestamp < ?", (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Pruned %d raw records after aggregation.", cursor.rowcount)


    def _aggregate_minute_to_hour(self, cursor: sqlite3.Cursor, now: datetime) -> None:
        """Aggregates per-minute data older than 30 days into per-hour averages/maxes."""
        cutoff = int((now - timedelta(days=30)).timestamp())
        self.logger.debug("Aggregating minute data older than %s...", datetime.fromtimestamp(cutoff))

        cursor.execute(f"""
            INSERT OR IGNORE INTO {constants.data.SPEED_TABLE_HOUR} (timestamp, interface_name, upload_avg, download_avg, upload_max, download_max, sample_count)
            SELECT
                (timestamp / 3600) * 3600 AS hour_timestamp,
                interface_name,
                SUM(upload_avg * sample_count) / NULLIF(SUM(sample_count), 0),
                SUM(download_avg * sample_count) / NULLIF(SUM(sample_count), 0),
                MAX(upload_max),
                MAX(download_max),
                SUM(sample_count)
            FROM {constants.data.SPEED_TABLE_MINUTE}
            WHERE timestamp < ?
            GROUP BY hour_timestamp, interface_name
        """, (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Aggregated %d per-hour records.", cursor.rowcount)

        cursor.execute(f"DELETE FROM {constants.data.SPEED_TABLE_MINUTE} WHERE timestamp < ?", (cutoff,))
        if cursor.rowcount > 0: self.logger.info("Pruned %d minute records after aggregation.", cursor.rowcount)


    def _prune_data_with_grace_period(self, cursor: sqlite3.Cursor, config: Dict[str, Any], now: datetime) -> bool:
        """Prunes speed data."""
        cursor.execute("SELECT value FROM metadata WHERE key = 'current_retention_days'")
        row = cursor.fetchone()
        current_retention_db = int(row[0]) if row else 365
        
        cursor.execute("SELECT value FROM metadata WHERE key = 'prune_scheduled_at'")
        row = cursor.fetchone()
        prune_scheduled_at_ts = int(row[0]) if row else None

        new_retention_config = config.get("keep_data", 365)
                
        if prune_scheduled_at_ts and prune_scheduled_at_ts <= int(now.timestamp()):
            cursor.execute("SELECT value FROM metadata WHERE key = 'pending_retention_days'")
            row = cursor.fetchone()
            if row:
                final_retention_days = int(row[0])
                self.logger.info("Grace period expired. Pruning data older than %d days.", final_retention_days)
                
                cutoff = int((now - timedelta(days=final_retention_days)).timestamp())
                cursor.execute(f"DELETE FROM {constants.data.SPEED_TABLE_HOUR} WHERE timestamp < ?", (cutoff,))
                pruned_count = cursor.rowcount
                
                cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('current_retention_days', ?)", (str(final_retention_days),))
                cursor.execute("DELETE FROM metadata WHERE key IN ('prune_scheduled_at', 'pending_retention_days')")
                
                return pruned_count > 0
            else:
                self.logger.warning("Scheduled prune was due, but no pending retention period was found. Cancelling.")
                cursor.execute("DELETE FROM metadata WHERE key = 'prune_scheduled_at'")
                return False
        elif new_retention_config < current_retention_db:
            if prune_scheduled_at_ts is None:
                grace_period_end = int((now + timedelta(hours=48)).timestamp())
                cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('prune_scheduled_at', ?)", (str(grace_period_end),))
                cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('pending_retention_days', ?)", (str(new_retention_config),))
                self.logger.info("Retention period reduced. Scheduling data prune in 48 hours.")
            return False
        elif new_retention_config > current_retention_db:
            if prune_scheduled_at_ts is not None:
                cursor.execute("DELETE FROM metadata WHERE key IN ('prune_scheduled_at', 'pending_retention_days')")
                self.logger.info("Retention period increased. Pending data prune has been cancelled.")
            cursor.execute("INSERT OR REPLACE INTO metadata (key, value) VALUES ('current_retention_days', ?)", (str(new_retention_config),))
        
        cutoff = int((now - timedelta(days=current_retention_db)).timestamp())
        cursor.execute(f"DELETE FROM {constants.data.SPEED_TABLE_HOUR} WHERE timestamp < ?", (cutoff,))
        return cursor.rowcount > 0


    def _reconnect(self) -> None:
        """Closes and re-opens the database connection."""
        self._close_connection()
        self.msleep(1000)
        self._initialize_connection()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/widget/layout.py
# ═════════════════════════════════════════════════════════════════════════


import logging
import math
from typing import TYPE_CHECKING, Dict, Any, Optional

from PyQt6.QtCore import Qt, QSize
from PyQt6.QtGui import QFont, QFontMetrics
from PyQt6.QtWidgets import QWidget

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.taskbar_utils import is_small_taskbar, get_taskbar_info

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget.main import NetworkSpeedWidget
# [merged] 
class WidgetLayoutManager:
    """
    Manages layout, font, and window properties for the NetworkSpeedWidget.
    Extracts sizing and property logic from the main widget class.
    """

    def __init__(self, widget: "NetworkSpeedWidget"):
        self.widget = widget
        self.logger = logging.getLogger(f"{constants.app.APP_NAME}.LayoutManager")
        self.metrics: Optional[QFontMetrics] = None
        self.arrow_metrics: Optional[QFontMetrics] = None

    def setup_window_properties(self) -> None:
        """Set Qt window flags and attributes for proper Windows integration."""
        self.logger.debug("Setting window properties...")
        self.widget.setWindowFlags(
            Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.WindowStaysOnTopHint |
            Qt.WindowType.Tool |
            Qt.WindowType.NoDropShadowWindowHint
        )
        self.widget.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.widget.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground, True)
        self.widget.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        self.widget.setMouseTracking(True)
        self.logger.debug("Window properties set")

    def init_font(self) -> None:
        """Initialize the font and set initial widget size."""
        self.logger.debug("Initializing font...")
        self.set_font(resize=False)

    def set_font(self, resize: bool = True) -> None:
        """Apply font settings from config."""
        self.logger.debug("Setting font...")
        config = self.widget.config
        
        font_family = config.get("font_family", constants.config.defaults.DEFAULT_FONT_FAMILY)
        font_size = config.get("font_size", constants.config.defaults.DEFAULT_FONT_SIZE)
        font_weight_val = config.get("font_weight", constants.config.defaults.DEFAULT_FONT_WEIGHT)
        
        if isinstance(font_weight_val, int):
             # FIX for #89: Directly use integer weight (e.g., 400, 700)
             font_weight = font_weight_val
        elif isinstance(font_weight_val, str):
            font_weight = {
                "normal": QFont.Weight.Normal, 
                "bold": QFont.Weight.Bold
            }.get(font_weight_val.lower(), QFont.Weight.Normal)
        else:
            font_weight = QFont.Weight.Normal

        font = QFont(font_family, font_size, font_weight)
        self.widget.setFont(font)
        self.widget.current_font = font # Update public attribute
        
        self.metrics = QFontMetrics(font)
        self.widget.current_metrics = self.metrics # Update public attribute
        
        # Arrow font handling
        if config.get("use_separate_arrow_font", False):
            arrow_family = config.get("arrow_font_family", font_family)
            arrow_size = config.get("arrow_font_size", font_size)
            arrow_weight_raw = config.get("arrow_font_weight", font_weight_val)
            
            # Simplified weight logic for layout manager (mirrors main font logic above if needed)
            if isinstance(arrow_weight_raw, int):
                arrow_weight = arrow_weight_raw
            else:
                arrow_weight = {
                    "normal": QFont.Weight.Normal, 
                    "bold": QFont.Weight.Bold
                }.get(str(arrow_weight_raw).lower(), QFont.Weight.Normal)
                
            arrow_font = QFont(arrow_family, arrow_size, arrow_weight)
        else:
            arrow_font = font
            
        self.arrow_metrics = QFontMetrics(arrow_font)
        
        self.logger.debug(f"Font set: {font_family}, {font_size}px, Weight: {font_weight}")
        
        if resize:
            self.resize_widget_for_font()

    def resize_widget_for_font(self) -> None:
        """Calculates and sets the widget's fixed dimensions."""
        self.logger.debug("Resizing widget based on layout...")
        if not self.metrics:
            raise RuntimeError("FontMetrics not initialized.")
        if not hasattr(self.widget, 'renderer'):
            raise RuntimeError("Renderer not initialized before resizing.")

        try:
            taskbar_info = get_taskbar_info()
            edge = taskbar_info.get_edge_position()
            is_horizontal = edge in (constants.TaskbarEdge.TOP, constants.TaskbarEdge.BOTTOM)
            dpi_scale = taskbar_info.dpi_scale if taskbar_info.dpi_scale > 0 else 1.0
            
            is_small = is_small_taskbar(taskbar_info)
            self.logger.debug(f"Taskbar edge: {edge}, Small: {is_small}")

            precision = self.widget.config.get("decimal_places", constants.config.defaults.DEFAULT_DECIMAL_PLACES)
            margin = constants.renderer.TEXT_MARGIN
            hide_arrows = self.widget.config.get("hide_arrows", False)
            hide_units = self.widget.config.get("hide_unit_suffix", False)
            # FIX for Issue #106: Read short_unit_labels config to ensure consistency
            # Bug: Layout width calculation wasn't using same label format as render-time formatter
            #      This caused text truncation when layout predicted smaller width than actual render
            # Solution: Pass short_labels consistently to both layout calculation and actual rendering
            short_labels = self.widget.config.get("short_unit_labels", constants.config.defaults.DEFAULT_SHORT_UNIT_LABELS)
            
            if is_horizontal:
                # --- HORIZONTAL TASKBAR (TOP/BOTTOM) ---
                if is_small:
                    # Small Horizontal Layout Width Calculation
                    # Uses stable reference values rather than a non-existent renderer method.
                    unit_type = self.widget.config.get("unit_type", constants.config.defaults.DEFAULT_UNIT_TYPE)
                    always_mbps = self.widget.config.get("speed_display_mode", constants.config.defaults.DEFAULT_SPEED_DISPLAY_MODE) == "always_mbps"

# [merged]                     from netspeedtray.utils.helpers import get_reference_value_string, get_unit_labels_for_type
                    ref_val_str = get_reference_value_string(always_mbps, precision, unit_type)
                    unit_labels = get_unit_labels_for_type(self.widget.i18n, unit_type, short_labels)
                    ref_unit = unit_labels[2]  # Mega unit as reference (most common display unit)

                    def get_part_width(arrow_char, val, unit):
                        w = 0
                        if not hide_arrows:
                            w += self.arrow_metrics.horizontalAdvance(arrow_char) + self.arrow_metrics.horizontalAdvance(" ")
                        w += self.metrics.horizontalAdvance(val)
                        if not hide_units:
                            w += self.metrics.horizontalAdvance(" ") + self.metrics.horizontalAdvance(unit)
                        return w

                    up_width = get_part_width(self.widget.i18n.UPLOAD_ARROW, ref_val_str, ref_unit)
                    down_width = get_part_width(self.widget.i18n.DOWNLOAD_ARROW, ref_val_str, ref_unit)
                    sep_width = self.metrics.horizontalAdvance(constants.layout.HORIZONTAL_LAYOUT_SEPARATOR)

                    calculated_width = up_width + sep_width + down_width + (margin * 2)
                else:
                    # Large Horizontal Layout Width Calculation (Vertical Mode)
                    always_mbps = self.widget.config.get("speed_display_mode", constants.config.defaults.DEFAULT_SPEED_DISPLAY_MODE) == "always_mbps"
                    
# [merged]                     from netspeedtray.utils.helpers import get_all_possible_unit_labels, get_reference_value_string

                    unit_type = self.widget.config.get("unit_type", constants.config.defaults.DEFAULT_UNIT_TYPE)
                    # Use stable reference string instead of live values (which start at 0.0 and change every tick)
                    ref_str = get_reference_value_string(always_mbps, precision, unit_type)
                    max_number_width = self.metrics.horizontalAdvance(ref_str)

                    possible_units = get_all_possible_unit_labels(self.widget.i18n, short_labels=short_labels)
                    max_unit_width = max(self.metrics.horizontalAdvance(unit) for unit in possible_units) if not hide_units else 0
                    
                    arrow_width = self.metrics.horizontalAdvance(self.widget.i18n.UPLOAD_ARROW) if not hide_arrows else 0
                    arrow_gap = constants.renderer.ARROW_NUMBER_GAP if not hide_arrows else 0
                    unit_gap = constants.renderer.VALUE_UNIT_GAP if not hide_units else 0

                    calculated_width = (margin + arrow_width + arrow_gap +
                                        max_number_width + unit_gap +
                                        max_unit_width + margin)

                # Save calculated network width for other layout consumers (e.g. mini-graph)
                self._network_width = calculated_width

                # --- SIDE-BY-SIDE MODE ADJUSTMENT ---
                display_mode = self.widget.config.get("widget_display_mode", "network_only")
                monitor_ram = self.widget.config.get("monitor_ram_enabled", False)
                monitor_vram = self.widget.config.get("monitor_vram_enabled", False)
                if display_mode == "side_by_side":
                    active_segments = 0
                    monitor_cpu = self.widget.config.get("monitor_cpu_enabled", False)
                    monitor_gpu = self.widget.config.get("monitor_gpu_enabled", False)
                    stack_hw = self.widget.config.get("stack_hardware_stats", False)
                    
                    display_order = self.widget.config.get("widget_display_order", ["network", "cpu", "gpu"])
                    if "network" in display_order: active_segments += 1
                    
                    if stack_hw and monitor_cpu and monitor_gpu:
                        active_segments += 1  # CPU and GPU stack in 1 column
                    else:
                        if "cpu" in display_order and monitor_cpu: active_segments += 1
                        if "gpu" in display_order and monitor_gpu: active_segments += 1
                    
                    # Ensure at least 1 segment
                    active_segments = max(1, active_segments)
                    
                    calculated_width_accum = 0
                    if "network" in display_order:
                        calculated_width_accum += calculated_width
                        
                    # Calculate Sub-Widths
                    style = self.widget.config.get('hardware_label_style', 'icons_colored')
                    label_offset = self.metrics.horizontalAdvance("CPU ") if style == "text" else 14
                    show_temps = bool(self.widget.config.get("show_hardware_temps", False))
                    show_power = bool(self.widget.config.get("show_hardware_power", False))
                    # Compute suffix width based on which extras are enabled
                    # Use 2-digit temp (99°C) and 3+1 power (250.0W) as realistic worst-case
                    if show_temps and show_power:
                        hw_suffix_width = self.metrics.horizontalAdvance(" (99°C, 250.0W)")
                    elif show_power:
                        hw_suffix_width = self.metrics.horizontalAdvance(" (250.0W)")
                    elif show_temps:
                        hw_suffix_width = self.metrics.horizontalAdvance(" (99°C)")
                    else:
                        hw_suffix_width = 0

                    cpu_width = 0
                    if "cpu" in display_order and monitor_cpu:
                        cpu_val = int(getattr(self.widget, 'cpu_usage', 0))
                        cpu_width = label_offset + self.metrics.horizontalAdvance(" 100%")
                        if hw_suffix_width:
                            cpu_width += hw_suffix_width
                        if monitor_ram and getattr(self.widget, 'ram_used', None) is not None:
                            used = getattr(self.widget, 'ram_used', 0)
                            total = getattr(self.widget, 'ram_total', -1.0)
                            mem_text = f"{used:.1f}/{total:.1f}G" if total and total > 0 else f"{used:.1f}G"
                            if stack_hw: # inline
                                cpu_width += self.metrics.horizontalAdvance(f" | {mem_text}")
                            else: # row
                                cpu_width = max(cpu_width, self.metrics.horizontalAdvance(mem_text))
                        cpu_width += margin # Reclaim Left Margin offset budget from draw_hardware_stats
                                
                    gpu_width = 0
                    if "gpu" in display_order and monitor_gpu:
                        gpu_val = int(getattr(self.widget, 'gpu_usage', 0))
                        gpu_width = label_offset + self.metrics.horizontalAdvance(" 100%")
                        if hw_suffix_width:
                            gpu_width += hw_suffix_width
                        if monitor_vram and getattr(self.widget, 'vram_used', None) is not None:
                            used = getattr(self.widget, 'vram_used', 0)
                            total = getattr(self.widget, 'vram_total', -1.0)
                            mem_text = f"{used:.1f}/{total:.1f}G" if total and total > 0 else f"{used:.1f}G"
                            if stack_hw: # inline
                                gpu_width += self.metrics.horizontalAdvance(f" | {mem_text}")
                            else: # row
                                gpu_width = max(gpu_width, self.metrics.horizontalAdvance(mem_text))
                        gpu_width += margin # Reclaim Left Margin offset budget
                            
                    if stack_hw and monitor_cpu and monitor_gpu:
                        calculated_width_accum += max(cpu_width, gpu_width)
                    else:
                        calculated_width_accum += cpu_width + gpu_width
                        
                    calculated_width_accum += margin # Add padding for the rightmost edge of the window frame
                        
                    gaps = 0
                    if "network" in display_order and (monitor_cpu or monitor_gpu):
                        gaps += constants.layout.WIDGET_SEGMENT_GAP_AFTER_NETWORK_PX # Gap after Network
                    if monitor_cpu and monitor_gpu and not stack_hw:
                        gaps += constants.layout.WIDGET_SEGMENT_GAP_BETWEEN_HARDWARE_PX  # Gap between CPU and GPU
                    calculated_width = calculated_width_accum + gaps
                elif display_mode in ["cpu_only", "gpu_only", "combined"]:
                    calculated_width = 0
                    show_temps = bool(self.widget.config.get("show_hardware_temps", False))
                    show_power = bool(self.widget.config.get("show_hardware_power", False))
                    if show_temps and show_power:
                        hw_suffix_w = self.metrics.horizontalAdvance(" (99°C, 250.0W)")
                    elif show_power:
                        hw_suffix_w = self.metrics.horizontalAdvance(" (250.0W)")
                    elif show_temps:
                        hw_suffix_w = self.metrics.horizontalAdvance(" (99°C)")
                    else:
                        hw_suffix_w = 0

                    if display_mode in ["cpu_only", "combined"]:
                        cpu_width = label_offset + self.metrics.horizontalAdvance(" 100%")
                        if hw_suffix_w:
                            cpu_width += hw_suffix_w
                        if monitor_ram and getattr(self.widget, 'ram_used', None) is not None:
                            cpu_width += self.metrics.horizontalAdvance(" | 16.0/16.0G")
                        calculated_width = max(calculated_width, cpu_width)

                    if display_mode in ["gpu_only", "combined"]:
                        gpu_width = label_offset + self.metrics.horizontalAdvance(" 100%")
                        if hw_suffix_w:
                            gpu_width += hw_suffix_w
                        if monitor_vram and getattr(self.widget, 'vram_used', None) is not None:
                            gpu_width += self.metrics.horizontalAdvance(" | 16.0/16.0G")
                        calculated_width = max(calculated_width, gpu_width)
                
                
                # Height is the TRUE visible taskbar height for horizontal docking (Fixes #104/PR #110)
                screen = taskbar_info.get_screen()
                full_geom = screen.geometry()
                avail_geom = screen.availableGeometry()
                
                if edge == constants.TaskbarEdge.BOTTOM:
                    visible_tb_height = full_geom.bottom() - avail_geom.bottom()
                elif edge == constants.TaskbarEdge.TOP:
                    visible_tb_height = avail_geom.top() - full_geom.top()
                else:
                    visible_tb_height = (taskbar_info.rect[3] - taskbar_info.rect[1]) / dpi_scale

                calculated_height = visible_tb_height

            else:
                # Width is the TRUE visible taskbar width for vertical docking (Fixes #104/PR #110)
                screen = taskbar_info.get_screen()
                full_geom = screen.geometry()
                avail_geom = screen.availableGeometry()
                
                if edge == constants.TaskbarEdge.RIGHT:
                    visible_tb_width = full_geom.right() - avail_geom.right()
                else: # LEFT
                    visible_tb_width = avail_geom.left() - full_geom.left()

                calculated_width = visible_tb_width
                # Height is calculated to fit exactly two lines of text + small padding
                # This prevents the widget from stretching the full length of the screen.
                calculated_height = self.metrics.height() * 2 + (margin * 4)

            # FIX for #88: Ensure minimum size to prevents widget from disappearing
            final_width = max(calculated_width, 50) 
            final_height = max(calculated_height, 20)

            self.widget.setFixedSize(math.ceil(final_width), math.ceil(final_height))
            self.logger.debug(f"Widget resized to: {self.widget.width()}x{self.widget.height()}px")
            
            if hasattr(self.widget, 'update_position'):
                self.widget.update_position()

        except Exception as e:
            self.logger.error(f"Failed to resize widget: {e}", exc_info=True)
            self.widget.setFixedSize(150, 40)
            self.logger.warning("Applied fallback widget size: 150x40px")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/widget/theme.py
# ═════════════════════════════════════════════════════════════════════════


import logging
import winreg
from typing import TYPE_CHECKING, Optional

from PyQt6.QtGui import QColor

# [merged] from netspeedtray import constants

# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget.main import NetworkSpeedWidget
# [merged] 
class WidgetThemeManager:
    """
    Manages theme synchronization (Light/Dark mode) for the NetworkSpeedWidget.
    Handles registry checks and auto-color updates.
    """

    def __init__(self, widget: "NetworkSpeedWidget"):
        self.widget = widget
        self.logger = logging.getLogger(f"{constants.app.APP_NAME}.ThemeManager")

    def apply_theme_aware_defaults(self) -> None:
        """
        Synchronizes the widget's text color with the Windows theme on startup,
        but ONLY if the user has not manually set a color.
        """
        try:
            config = self.widget.config
            is_automatic = config.get("color_is_automatic", True)

            if not is_automatic:
                self.logger.info("User has set a manual color. Skipping auto-theme sync.")
                return

            # Check Windows Theme
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            system_uses_light_theme, _ = winreg.QueryValueEx(key, "SystemUsesLightTheme")
            winreg.CloseKey(key)

            correct_color = constants.color.BLACK if system_uses_light_theme == 1 else constants.color.WHITE
            
            current_color = config.get("default_color", "")

            if current_color.upper() != correct_color.upper():
                theme_name = "Light" if system_uses_light_theme == 1 else "Dark"
                self.logger.debug(
                    f"Windows theme is {theme_name}, auto-color was {current_color}. Correcting to {correct_color}."
                )
                updates = {
                    "default_color": correct_color,
                    "color_is_automatic": True
                }
                config.update(updates)
                self.widget.update_config(updates)

        except Exception as e:
            self.logger.warning(f"Could not perform theme-aware color sync: {e}")

    def on_theme_changed(self) -> None:
        """Handles a runtime Windows theme change (Light <-> Dark).

        Uses the in-memory update path (`update_color_for_live_theme`) so
        flipping themes doesn't churn the config file on disk. The disk-
        persisting `apply_theme_aware_defaults` is reserved for startup,
        where syncing the saved color to the actual OS theme is desirable.
        """
        self.logger.info("Theme change detected; updating live colors.")
        self.update_color_for_live_theme()
        self.widget.update()

    def update_color_for_live_theme(self) -> None:
        """
        Checks the current Windows shell (taskbar) theme and updates the widget's
        text color in real-time (in-memory only).
        """
        self.logger.debug("Executing live theme color update check...")
        try:
            if not self.widget.config.get("color_is_automatic", True):
                return

            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            system_uses_light_theme, _ = winreg.QueryValueEx(key, "SystemUsesLightTheme")
            winreg.CloseKey(key)

            if system_uses_light_theme == 1:
                target_color_hex = constants.color.BLACK
                theme_name = "Light"
            else:
                target_color_hex = constants.config.defaults.DEFAULT_COLOR
                theme_name = "Dark"
            
            current_color = self.widget.config.get("default_color", constants.config.defaults.DEFAULT_COLOR)
            
            if current_color.upper() != target_color_hex.upper():
                self.logger.info(f"Windows shell theme changed to {theme_name}. Updating text color to {target_color_hex}.")
                
                # Update in-memory config only
                self.widget.config["default_color"] = target_color_hex
                
                # Propagate to renderer
                if hasattr(self.widget, 'renderer'):
                    self.widget.renderer.update_config(self.widget.config)
                
                self.widget.update()
            
        except FileNotFoundError:
             self.logger.warning("Could not find theme registry key for live update.")
        except Exception as e:
            self.logger.error(f"Failed to perform live theme color update: {e}", exc_info=True)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/widget/main.py
# ═════════════════════════════════════════════════════════════════════════

from __future__ import annotations

# --- Standard Library Imports ---
import logging
import math
import os
import sys
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple, TYPE_CHECKING

# --- Third-Party Imports ---
import win32api
import win32con
import win32gui
from win32con import MONITOR_DEFAULTTONEAREST
from PyQt6.QtCore import QEvent, QObject, QPoint, QRect, QSize, QTimer, Qt
from PyQt6.QtGui import (
    QCloseEvent, QColor, QContextMenuEvent, QFont, QFontMetrics, QHideEvent,
    QIcon, QMouseEvent, QPaintEvent, QPainter, QShowEvent
)
from PyQt6.QtWidgets import QApplication, QMenu, QMessageBox, QWidget

# --- First-Party (Local) Imports ---
# [merged] from netspeedtray import constants
# [merged] from netspeedtray.core.controller import StatsController as CoreController
# [merged] from netspeedtray.core.timer_manager import SpeedTimerManager
# [merged] from netspeedtray.core.monitor_thread import StatsMonitorThread
# [merged] from netspeedtray.core.tray_manager import TrayIconManager
# [merged] from netspeedtray.core.widget_state import WidgetState as CoreWidgetState
# [merged] from netspeedtray.utils.config import ConfigManager as CoreConfigManager
# [merged] from netspeedtray.core.position_manager import PositionManager, WindowState
# [merged] from netspeedtray.core.input_handler import InputHandler
# [merged] from netspeedtray.utils.taskbar_utils import (
    get_taskbar_info, is_taskbar_obstructed, is_taskbar_visible,
    get_process_name_from_hwnd
)

# [merged] from netspeedtray.utils.widget_renderer import WidgetRenderer as CoreWidgetRenderer, RenderConfig
# [merged] from netspeedtray.core.system_events import SystemEventHandler
# [merged] from netspeedtray.views.widget.layout import WidgetLayoutManager
# [merged] from netspeedtray.views.widget.theme import WidgetThemeManager
# [merged] from netspeedtray.core.startup_manager import StartupManager
# [merged] from netspeedtray.core.config_controller import ConfigController
# [merged] from netspeedtray.core.update_checker import UpdateChecker

# --- Type Checking ---
# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.constants.i18n import I18nStrings
# [merged]     from netspeedtray.views.graph import GraphWindow
# [merged]     from netspeedtray.views.settings import SettingsDialog
# [merged]     from netspeedtray.views.app_activity import AppActivityWindow
# [merged] 
# [merged] 
class NetworkSpeedWidget(QWidget):
    """Main widget for displaying network speeds near the Windows system tray."""

    MIN_UPDATE_INTERVAL = constants.config.defaults.MINIMUM_UPDATE_RATE


    def __init__(self, taskbar_height: int = constants.taskbar.taskbar.DEFAULT_HEIGHT, config: Optional[Dict[str, Any]] = None, i18n: Optional[constants.i18n.I18nStrings] = None, parent: QObject | None = None) -> None:
        """Initialize the NetworkSpeedTray with core components and UI setup."""
        super().__init__(parent)
        self.logger = logging.getLogger(f"{constants.app.APP_NAME}.{self.__class__.__name__}")
        self.logger.debug("Initializing NetworkSpeedWidget...")
        self.settings_dialog: Optional[SettingsDialog] = None

        # --- Core Application State ---
        self.session_start_time = datetime.now()
        self.config_manager = CoreConfigManager()
        
        # Initialize ConfigController
        # NOTE: We pass 'self' (the widget) to the controller. This requires careful handling
        # in the controller to avoid circular discrepancies, but allows it to orchestrate updates.
        self.config_controller = ConfigController(self, self.config_manager)
        
        self.config: Dict[str, Any] = config or self.config_controller.load_initial_config(taskbar_height)
        
        if i18n is None:
            raise ValueError("An i18n instance must be provided to NetworkSpeedWidget.")
        self.i18n = i18n
        
        # These MUST be initialized before _init_managers() because it checks self.current_metrics
        self.current_font: QFont = None
        self.current_metrics: QFontMetrics = None

        self._init_managers() # Initialize managers first
        self.theme_manager.apply_theme_aware_defaults()

        # --- Declare all instance attributes for clarity ---
        self.widget_state: CoreWidgetState
        self.timer_manager: SpeedTimerManager
        self.controller: CoreController
        self.renderer: CoreWidgetRenderer
        self.position_manager: PositionManager
        self.input_handler: InputHandler
        self.layout_manager: WidgetLayoutManager
        self.theme_manager: WidgetThemeManager
        self.tray_manager: TrayIconManager
        self.monitor_thread: StatsMonitorThread
        self._cached_layout_mode: str = 'vertical'  # Updated on taskbar changes
        self.graph_window: Optional[GraphWindow] = None
        self.app_activity_window: Optional[AppActivityWindow] = None
        self.update_checker: Optional[UpdateChecker] = None
        self.app_icon: QIcon
        # Note: self.current_font and self.current_metrics are initialized earlier before _init_managers()
        
        self.upload_speed: float = 0.0
        self.download_speed: float = 0.0
        self.cpu_usage: float = 0.0
        self.gpu_usage: float = 0.0
        self.cpu_temp: Optional[float] = None
        self.gpu_temp: Optional[float] = None
        self.cpu_power: Optional[float] = None
        self.gpu_power: Optional[float] = None
        self.ram_used: Optional[float] = None
        self.ram_total: Optional[float] = None
        self.vram_used: Optional[float] = None
        self.vram_total: Optional[float] = None
        
        # Cycling State
        self._cycle_index: int = 0
        self._current_cycle_mode: str = "network_only"
        self._cycle_timer = QTimer(self)
        self._cycle_timer.timeout.connect(self._rotate_cycle)

        self.taskbar_height: int = taskbar_height
        self._dragging: bool = False
        self._drag_offset: QPoint = QPoint()
        self.startup_manager: StartupManager
        self.is_paused: bool = False
        self._last_immediate_hide_time: float = 0.0 # For the race condition fix
        self._is_context_menu_visible: bool = False
        self.last_tray_rect: Optional[Tuple[int, int, int, int]] = None
        self._taskbar_lost_count: int = 0
        self._will_quit_app: bool = False # Flag to distinguish hide vs exit
        
        # Hooks for system events
        self.system_event_handler: SystemEventHandler

        
        # Timers for periodic checks
        # self._tray_watcher_timer moved to PositionManager
        self._state_watcher_timer = QTimer(self) # The "Safety Net" timer
        
        self.setVisible(False)
        self.logger.debug("Widget initially hidden to stabilize position and size.")

        # --- Initialization Steps ---
        try:
            self.layout_manager.setup_window_properties()
            self._init_ui_components()
            self._init_core_components()
            
            # Now that all components are initialized, perform the initial resize.
            self.layout_manager.resize_widget_for_font()
            
            self._setup_connections()
            self._setup_timers()
            self.position_manager.update_position()
            self._synchronize_startup_task()
            
            QTimer.singleShot(0, self._delayed_initial_show)

            self.logger.debug("NetworkSpeedWidget initialized successfully.")

        except Exception as e:
            self.logger.critical("Initialization failed: %s", e, exc_info=True)
            raise RuntimeError(f"Failed to initialize NetworkSpeedWidget: {e}") from e


    def _setup_timers(self) -> None:
        """Configures all application timers."""
        # PositionManager handles tray monitoring
        if hasattr(self, 'position_manager'):
            self.position_manager.start_monitoring()
        self.logger.debug("PositionManager monitoring started.")

        # This is the "Safety Net" timer. It runs to catch states missed by events.
        self._state_watcher_timer.setInterval(constants.timeouts.STATE_WATCHER_INTERVAL_MS)
        self._state_watcher_timer.timeout.connect(self._execute_refresh)
        self._state_watcher_timer.start()
        self.logger.debug(f"Safety net state watcher timer started ({constants.timeouts.STATE_WATCHER_INTERVAL_MS}ms).")

        # Update Checker — delayed startup check
        self.update_checker = UpdateChecker(self.config, self)
        self.update_checker.update_available.connect(self._on_update_available)
        if self.update_checker.should_check():
            QTimer.singleShot(5000, self.update_checker.check_now)

        # Cycle Timer
        if self.config.get("widget_display_mode") == "cycle":
            self._cycle_timer.start(constants.renderer.renderer.CYCLE_INTERVAL_MS)
            self.logger.debug("Cycle timer started.")


    def _init_core_components(self) -> None:
        """
        Initialize non-UI core logic components.

        Sets up WidgetState, SpeedTimerManager, StatsController, and WidgetRenderer.
        """
        self.logger.debug("Initializing core components...")
        if not self.config:
            raise RuntimeError("Cannot initialize core: Config missing")
        try:
            self.widget_state = CoreWidgetState(self.config)
            self.timer_manager = SpeedTimerManager(self.config, parent=self)
            
            # Background Monitoring Thread
            # Determine effective monitor interval. Support SMART sentinel (-1.0)
            cfg_rate = self.config.get("update_rate", constants.config.defaults.DEFAULT_UPDATE_RATE)

            # If the user is using "auto" scaling (unit auto-selection), running in
            # SMART adaptive mode produces very frequent UI changes that can be
            # visually jarring (e.g. rapid unit switching). Enforce a safe fallback:
            # when speed_display_mode == "auto" and update_rate signals SMART (<=0),
            # fall back to a sensible default fixed rate to avoid live-mode jitter.
            speed_mode = str(self.config.get("speed_display_mode", constants.config.defaults.DEFAULT_SPEED_DISPLAY_MODE))
            if isinstance(cfg_rate, (int, float)) and cfg_rate < 0:
                if speed_mode == "auto":
                    # Log and fallback to default fixed update rate (do not persist silently)
                    self.logger.warning(
                        "Incompatible settings: speed_display_mode='auto' with SMART update_rate. Falling back to default update rate %.1fs to avoid live-mode jitter.",
                        constants.config.defaults.DEFAULT_UPDATE_RATE
                    )
                    cfg_rate = constants.config.defaults.DEFAULT_UPDATE_RATE
                    effective_interval = max(constants.config.defaults.MINIMUM_UPDATE_RATE, min(float(cfg_rate), constants.timers.MAXIMUM_UPDATE_RATE_SECONDS))
                else:
                    # SMART mode (-1.0): Use adaptive interval
                    effective_interval = constants.timers.SMART_MODE_INTERVAL_MS / 1000.0
            else:
                # Fixed interval: Clamp to allowed min/max
                effective_interval = max(constants.config.defaults.MINIMUM_UPDATE_RATE, min(float(cfg_rate), constants.timers.MAXIMUM_UPDATE_RATE_SECONDS))

            self.monitor_thread = StatsMonitorThread(interval=effective_interval, config=self.config)
            
            self.controller = CoreController(config=self.config, widget_state=self.widget_state)
            self.controller.set_view(self)
            self.renderer = CoreWidgetRenderer(self.config, self.i18n)
            
            # Note: We no longer start timer_manager for speeds; monitor_thread drives them.
            # self.timer_manager.start_timer() 
            self.logger.debug("Core components initialized; monitor thread ready.")
        except Exception as e:
            self.logger.error("Failed to initialize core components: %s", e, exc_info=True)
            raise RuntimeError("Failed to initialize core application components") from e


    def _init_managers(self) -> None:
        """Initialize all helper managers."""
        self.logger.debug("Initializing Managers...")
        
        # 1. Layout & Theme Managers
        self.layout_manager = WidgetLayoutManager(self)
        self.theme_manager = WidgetThemeManager(self)
        self.startup_manager = StartupManager()
        
        if not self.current_metrics:
            self.layout_manager.init_font()

        try:
            # Position Manager
            taskbar_info = get_taskbar_info()
            window_state = WindowState(
                config=self.config,
                widget=self,
                taskbar_info=taskbar_info,
                font_metrics=self.current_metrics
            )
            self.position_manager = PositionManager(window_state, parent=self)
            # Note: InputHandler is initialized in _init_ui_components() after tray_manager is created
            
            self.logger.debug("Managers initialized successfully.")

        except Exception as e:
            self.logger.critical(f"Failed to initialize managers: {e}", exc_info=True)
            raise RuntimeError("Manager initialization failed") from e











    def _execute_refresh(self, hwnd: int = 0) -> None:
        """
        The AUTHORITATIVE refresh trigger. This version includes a grace period
        to handle temporary taskbar detection failures (e.g., during shell restarts).
        """
        if self._is_context_menu_visible or self._dragging:
            return
        
        try:
            taskbar_info = get_taskbar_info()

            # Implement the "coasting" logic for taskbar detection failures.
            # Implement the "coasting" logic for taskbar detection failures.
            if taskbar_info.hwnd == 0: # hwnd=0 signifies a fallback object from get_taskbar_info
                self._taskbar_lost_count += 1
                if self._taskbar_lost_count % 10 == 0: # Log warning every 10 seconds
                    self.logger.warning(
                        f"Taskbar detection failing. Coasting on fallback/safe mode. "
                        f"Failure count: {self._taskbar_lost_count}"
                    )
                # Removed logic that hides widget after 5 failures. 
                # We now rely on 'safe fallback position' (bottom-right of screen) instead.
            else:
                # If we successfully found a real taskbar, reset the counter.
                self._taskbar_lost_count = 0

            if hwnd == 0:
                hwnd = win32gui.GetForegroundWindow()

            # Allow user override to keep widget visible even when a fullscreen window is present
            keep_visible = self.config.get("keep_visible_fullscreen", False)
            should_be_visible = is_taskbar_visible(taskbar_info) and (keep_visible or not is_taskbar_obstructed(taskbar_info, hwnd))

            if self.isVisible() != should_be_visible:
                self.setVisible(should_be_visible)
            
            # Only update position if we are supposed to be visible.
            if self.isVisible():
                if not self.config.get("free_move", False):
                    self.position_manager.update_position(fresh_taskbar_info=taskbar_info)
                
                # Always re-assert topmost status when visible to prevent falling behind taskbar (#77)
                self._ensure_win32_topmost()

        except Exception as e:
            self.logger.error(f"Critical error in _execute_refresh (failure count: {self._taskbar_lost_count}): {e}")
            # If we've had many consecutive failures, only then hide as a last resort.
            # Otherwise, keep it visible and hope for recovery on next tick.
            if self._taskbar_lost_count > 30 and self.isVisible():
                 self.logger.warning("Hiding widget as a last resort after sustained detection failure.")
                 self.setVisible(False)


    def _delayed_initial_show(self) -> None:
        """Triggers the initial authoritative visibility check."""
        self.logger.debug("Executing delayed initial show...")
        try:
            # Replace the call to the old manager with the proven, authoritative function.
            self._execute_refresh()
            
            if self.isVisible():
                self.logger.debug("Widget shown after stabilization")
        except Exception as e:
            self.logger.error(f"Error in delayed initial show: {e}", exc_info=True)
            # Ensure widget is hidden if an error occurs during the initial check.
            self.setVisible(False)


    def pause(self) -> None:
        """Pause widget updates (for future use, not active by default)."""
        if self.is_paused:
            self.logger.debug("Widget already paused")
            return
        self.logger.info("Pausing widget updates")
        self.is_paused = True
        if self.controller:
            self.controller.pause()
        if self.timer_manager:
            self.timer_manager.stop_timer()
        if self.renderer:
            self.renderer.pause()
        self.update_config({'paused': True})
        self.update()


    def resume(self) -> None:
        """Resume widget updates (for future use, not active by default)."""
        if not self.is_paused:
            self.logger.debug("Widget already running")
            return
        self.logger.info("Resuming widget updates")
        self.is_paused = False
        if self.controller:
            self.controller.resume()
        if self.timer_manager:
            self.timer_manager.start_timer()
        if self.renderer:
            self.renderer.resume()
        self.update_config({'paused': False})
        self.update()


    def update_display_speeds(self, upload_mbps: float, download_mbps: float) -> None:
        """
        Slot for the controller's `display_speed_updated` signal.
        Receives aggregated speeds in Mbps and schedules a repaint of the widget.
        """
        self.upload_speed = upload_mbps
        self.download_speed = download_mbps
        self.update() # Trigger a repaint


    def update_cpu_usage(self, usage: float) -> None:
        """Update CPU usage and trigger repaint."""
        self.cpu_usage = usage
        if self.config.get("widget_display_mode") in ["cpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_gpu_usage(self, usage: float) -> None:
        """Update GPU usage and trigger repaint."""
        self.gpu_usage = usage
        if self.config.get("widget_display_mode") in ["gpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_cpu_temp(self, temp: float) -> None:
        """Update CPU temperature and trigger repaint."""
        self.cpu_temp = temp
        if self.config.get("widget_display_mode") in ["cpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_gpu_temp(self, temp: float) -> None:
        """Update GPU temperature and trigger repaint."""
        self.gpu_temp = temp
        if self.config.get("widget_display_mode") in ["gpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_cpu_power(self, power: float) -> None:
        """Update CPU power draw and trigger repaint."""
        self.cpu_power = power
        if self.config.get("widget_display_mode") in ["cpu_only", "combined", "side_by_side", "cycle"]:
            self.update()

    def update_gpu_power(self, power: float) -> None:
        """Update GPU power draw and trigger repaint."""
        self.gpu_power = power
        if self.config.get("widget_display_mode") in ["gpu_only", "combined", "side_by_side", "cycle"]:
            self.update()

    def update_ram_info(self, used: float, total: float) -> None:
        """Update RAM info and trigger repaint."""
        self.ram_used = used
        self.ram_total = total
        if self.config.get("widget_display_mode") in ["cpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_vram_info(self, used: float, total: float) -> None:
        """Update VRAM info and trigger repaint."""
        self.vram_used = used
        self.vram_total = total if total >= 0 else None
        if self.config.get("widget_display_mode") in ["gpu_only", "combined", "side_by_side", "cycle"]:
            self.layout_manager.resize_widget_for_font()
            self.update()

    def update_display_hardware(self, cpu: Optional[float] = None, gpu: Optional[float] = None) -> None:
        # Legacy method kept for safety but we prefer the individual ones above
        if cpu is not None: self.cpu_usage = cpu
        if gpu is not None: self.gpu_usage = gpu
        self.update()


    def _rotate_cycle(self) -> None:
        """Rotates the displayed metric when in 'cycle' mode."""
        modes = ["network_only"]
        if self.config.get("monitor_cpu_enabled", False): modes.append("cpu_only")
        if self.config.get("monitor_gpu_enabled", False): modes.append("gpu_only")
        
        if not modes: return
        
        self._cycle_index = (self._cycle_index + 1) % len(modes)
        self._current_cycle_mode = modes[self._cycle_index]
        self.update() # Trigger repaint with new mode





    # _load_initial_config removed as it is now handled by ConfigController class


    def _on_theme_changed(self) -> None:
        """Delegates theme change handling."""
        self.theme_manager.on_theme_changed()





    def _init_ui_components(self) -> None:
        """Initialize UI-related elements: icon, tray, event handler."""
        self.logger.debug("Initializing UI components...")

        self.tray_manager = TrayIconManager(self, self.i18n)
        self.tray_manager.initialize()
        
        # Input Handler must be initialized here, after tray_manager and position_manager exist
        self.input_handler = InputHandler(
            widget=self,
            position_manager=self.position_manager,
            tray_manager=self.tray_manager
        )
        
        self.system_event_handler = SystemEventHandler(self)






    def _setup_connections(self) -> None:
        """
        Connects signals from core components and initializes the WinEventHooks for
        stable, debounced visibility management.
        """
        self.logger.debug("Setting up signal connections and WinEventHooks...")
        if not all([self.widget_state, self.timer_manager, self.controller]):
            raise RuntimeError("Core components missing during signal connection setup.")
        try:
            # Connect core component signals
            self.monitor_thread.stats_ready.connect(self.controller.handle_stats)
            self.controller.display_speed_updated.connect(self.update_display_speeds)
            
            # New Hardware signals
            self.controller.cpu_usage_updated.connect(lambda val: self.update_display_hardware(cpu=val))
            self.controller.gpu_usage_updated.connect(lambda val: self.update_display_hardware(gpu=val))
            
            # One-time LHM notice
            self.monitor_thread.lhm_not_detected.connect(self._on_lhm_not_detected)

            # Start the monitoring thread
            self.monitor_thread.start()

            # 1. System Event Handler (replaces manual WinEventHooks)
            self.system_event_handler.foreground_app_changed.connect(self._execute_refresh)
            self.system_event_handler.taskbar_changed.connect(self.update_position)
            self._refresh_cached_layout_mode()
            self.system_event_handler.theme_changed.connect(self._on_theme_changed)
            
            # For immediate hide, we just connect to a lambda that hides self
            self.system_event_handler.immediate_hide_requested.connect(lambda: self.setVisible(False))
            
            # Handle taskbar restarts
            self.system_event_handler.taskbar_restarted.connect(lambda: [QTimer.singleShot(i * constants.timeouts.TASKBAR_RESTART_RECOVERY_DELAY_MS, self._execute_refresh) for i in range(constants.timeouts.TASKBAR_RESTART_RETRIES)])
            
            self.system_event_handler.start()

            
            self.logger.debug("Signal connections and WinEventHooks established successfully.")
        except Exception as e:
            self.logger.error("Error setting up signal connections: %s", e, exc_info=True)
            raise RuntimeError("Failed to establish critical signal connections") from e

        
    def _validate_lazy_imports(self) -> None:
        """Validates lazy imports to catch potential issues early."""
        self.logger.debug("Validating lazy imports...")
        try:
# [merged]             from netspeedtray.views.settings import SettingsDialog
# [merged]             from netspeedtray.views.graph import GraphWindow
            self.logger.debug("Lazy imports validated successfully.")
        except ImportError as e:
            self.logger.error("Lazy import validation failed: %s", e, exc_info=True)



    def paintEvent(self, event: QPaintEvent) -> None:
        """Handles all painting for the widget by delegating to the renderer."""
        if not self.isVisible():
            return
        
        painter = QPainter(self)
        try:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            
            # 1. Base Hit-Test Layer (nearly transparent)
            painter.fillRect(self.rect(), QColor(0, 0, 0, 1))

            render_config = self.renderer.config
            display_mode = render_config.widget_display_mode
            if display_mode == "cycle":
                display_mode = self._current_cycle_mode

            # 2. Visual Background
            self.renderer.draw_background(painter, self.rect(), render_config)

            if not self.renderer or not self.current_metrics:
                self._draw_paint_error(painter, "Render Error")
                return
            
            layout_mode = self._cached_layout_mode
            
            # 3. Mini-Graph Layer
            if render_config.graph_enabled:
                self._draw_widget_graph(painter, render_config, display_mode, layout_mode)

            # 4. Foreground Content (Text/Stats)
            painter.setFont(self.current_font)
            self._draw_widget_foreground(painter, render_config, display_mode, layout_mode)
            
        except Exception as e:
            self.logger.error(f"Error in paintEvent: {e}", exc_info=True)
        finally:
            if painter.isActive():
                painter.end()

    def _draw_widget_graph(self, painter: QPainter, config: RenderConfig, mode: str, layout: str) -> None:
        """Draws the mini-graph background layer based on current mode."""
        if mode == "side_by_side":
            return  # Handled inside the segment renderer loop for accurate width scoping
        elif mode == "cpu_only":
            history = list(self.widget_state.cpu_history)
            self.renderer.draw_mini_graph(painter, self.width(), self.height(), config, history, layout, is_hardware=True, hardware_color=constants.graph.CPU_LINE_COLOR)
        elif mode == "gpu_only":
            history = list(self.widget_state.gpu_history)
            self.renderer.draw_mini_graph(painter, self.width(), self.height(), config, history, layout, is_hardware=True, hardware_color=constants.graph.GPU_LINE_COLOR)
        else:
            history = self.widget_state.get_aggregated_speed_history()
            self.renderer.draw_mini_graph(painter, self.width(), self.height(), config, history, layout)

    def _draw_widget_foreground(self, painter: QPainter, config: RenderConfig, mode: str, layout: str) -> None:
        """Draws the text and stats foreground layer based on current mode."""
        if mode == "side_by_side":
            self._draw_side_by_side_layout(painter, config, layout)
        elif mode == "network_only":
            up_bytes = (self.upload_speed * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
            dw_bytes = (self.download_speed * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
            self.renderer.draw_network_speeds(painter, up_bytes, dw_bytes, self.width(), self.height(), config, layout)
        elif mode == "cpu_only":
            ram = (self.ram_used, self.ram_total) if config.monitor_ram_enabled else None
            self.renderer.draw_hardware_stats(painter, self.cpu_usage, None, self.width(), self.height(), config, self.cpu_temp, None, ram, None, layout, cpu_power=self.cpu_power)
        elif mode == "gpu_only":
            vram = (self.vram_used, self.vram_total) if config.monitor_vram_enabled else None
            self.renderer.draw_hardware_stats(painter, None, self.gpu_usage, self.width(), self.height(), config, None, self.gpu_temp, None, vram, layout, gpu_power=self.gpu_power)
        elif mode == "combined":
            ram = (self.ram_used, self.ram_total) if config.monitor_ram_enabled else None
            vram = (self.vram_used, self.vram_total) if config.monitor_vram_enabled else None
            self.renderer.draw_hardware_stats(painter, self.cpu_usage, self.gpu_usage, self.width(), self.height(), config, self.cpu_temp, self.gpu_temp, ram, vram, layout, cpu_power=self.cpu_power, gpu_power=self.gpu_power)

    def _draw_side_by_side_layout(self, painter: QPainter, config: RenderConfig, layout: str) -> None:
        """Helper for multi-segment side-by-side painting."""
        active_keys = []
        stack_hw = getattr(config, 'stack_hardware_stats', False)
        
        for k in config.widget_display_order:
            if k == "network":
                active_keys.append(k)
            elif k == "cpu" and config.monitor_cpu_enabled:
                if stack_hw and config.monitor_gpu_enabled:
                    if "hardware" not in active_keys:
                        active_keys.append("hardware")
                else:
                    active_keys.append("cpu")
            elif k == "gpu" and config.monitor_gpu_enabled:
                if stack_hw and config.monitor_cpu_enabled:
                    if "hardware" not in active_keys:
                        active_keys.append("hardware")
                else:
                    active_keys.append("gpu")
        if not active_keys: active_keys = ["network"]
        
        current_x = 0
        
        for key in active_keys:
            if key == "network":
                if config.graph_enabled:
                    painter.save()
                    # Offset the canvas to draw graph only behind the network segment
                    painter.translate(current_x, 0)
                    history = self.widget_state.get_aggregated_speed_history()
                    net_width = getattr(self.layout_manager, '_network_width', self.width())
                    self.renderer.draw_mini_graph(painter, net_width, self.height(), config, history, layout)
                    painter.restore()
                    
                up_bytes = (self.upload_speed * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
                dw_bytes = (self.download_speed * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
                self.renderer.draw_network_speeds(painter, up_bytes, dw_bytes, self.width(), self.height(), config, layout, x_offset=current_x)
            elif key == "cpu" and config.monitor_cpu_enabled:
                ram = (self.ram_used, self.ram_total) if config.monitor_ram_enabled else None
                self.renderer.draw_hardware_stats(painter, self.cpu_usage, None, self.width(), self.height(), config, self.cpu_temp, None, ram, None, layout, x_offset=current_x, cpu_power=self.cpu_power)
            elif key == "gpu" and config.monitor_gpu_enabled:
                vram = (self.vram_used, self.vram_total) if config.monitor_vram_enabled else None
                self.renderer.draw_hardware_stats(painter, None, self.gpu_usage, self.width(), self.height(), config, None, self.gpu_temp, None, vram, layout, x_offset=current_x, gpu_power=self.gpu_power)
            elif key == "hardware":
                ram = (self.ram_used, self.ram_total) if config.monitor_ram_enabled else None
                vram = (self.vram_used, self.vram_total) if config.monitor_vram_enabled else None
                self.renderer.draw_hardware_stats(painter, self.cpu_usage, self.gpu_usage, self.width(), self.height(), config, self.cpu_temp, self.gpu_temp, ram, vram, layout, x_offset=current_x, cpu_power=self.cpu_power, gpu_power=self.gpu_power)
            
            if key == "network":
                current_x += getattr(self.layout_manager, '_network_width', self.renderer.get_last_text_rect().width()) + constants.layout.WIDGET_SEGMENT_GAP_AFTER_NETWORK_PX
            else:
                current_x += self.renderer.get_last_text_rect().width() + constants.layout.WIDGET_SEGMENT_GAP_BETWEEN_HARDWARE_PX

    def _draw_paint_error(self, painter: Optional[QPainter], text: str) -> None:
        """Draws a visual error indicator on the widget background."""
        try:
            if painter is None or not painter.isActive():
                p = QPainter(self)
                created_painter = True
            else:
                p = painter
                created_painter = False

            error_color = QColor(constants.color.RED)
            error_color.setAlpha(200) # Keep alpha for translucency
            p.fillRect(self.rect(), error_color)
            p.setPen(Qt.GlobalColor.white)
            if self.current_font:
                p.setFont(self.current_font)
            p.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, text)

            if created_painter:
                p.end()

        except Exception as paint_err:
            self.logger.critical(f"CRITICAL: Failed to draw paint error indicator: {paint_err}", exc_info=True)






    def mousePressEvent(self, event: QMouseEvent) -> None:
        """Delegates mouse press events to the InputHandler."""
        if self.input_handler:
            self.input_handler.handle_mouse_press(event)


    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        """Delegates mouse move events to the InputHandler."""
        if self.input_handler:
            self.input_handler.handle_mouse_move(event)


    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        """Delegates mouse release events to the InputHandler."""
        if self.input_handler:
            self.input_handler.handle_mouse_release(event)


    def changeEvent(self, event: QEvent) -> None:
        """
        This event is handled for proper superclass behavior, but all custom
        logic is now managed by the debounced WinEventHooks to prevent blinking.
        """
        super().changeEvent(event)


    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        """Delegates double-click events to the InputHandler."""
        if self.input_handler:
            self.input_handler.handle_double_click(event)


    def contextMenuEvent(self, event: QContextMenuEvent) -> None:
        """
        Shows the context menu. This handler is the primary mechanism for
        keyboard-invoked context menus and a fallback for mouse events.
        """
        try:
            if self.tray_manager:
                self.tray_manager.show_context_menu()
            event.accept()
        except Exception as e:
            self.logger.error(f"Error showing context menu: {e}", exc_info=True)
            event.ignore()


    def showEvent(self, event: QShowEvent) -> None:
        self.logger.debug(f"Widget showEvent triggered. New visibility: {self.isVisible()}")
        super().showEvent(event)


    def hideEvent(self, event: QHideEvent) -> None:
        self.logger.debug("Widget hideEvent triggered.")
        super().hideEvent(event)


    def closeEvent(self, event: QCloseEvent) -> None:
        """
        Handles widget closure.
        By default, closing the widget just hides it (standard Tray behavior).
        The application only exits if _will_quit_app is set to True.
        """
        if self._will_quit_app:
            self.logger.info("Application exit requested. Cleaning up...")
            try:
                self.cleanup()
                event.accept()
                
                # Explicitly ensure the app quits loop
                app = QApplication.instance()
                if app:
                    app.quit()
                    
            except Exception as e:
                self.logger.error(f"Error during shutdown cleanup: {e}", exc_info=True)
                event.accept()
        else:
            self.logger.debug("Close event received but not quitting app. Hiding widget.")
            self.setVisible(False)
            event.ignore() # Prevent destruction of the widget

    def fully_exit_application(self) -> None:
        """Helper to cleanly exit the entire application."""
        self.logger.info("Fully exiting application...")
        self._will_quit_app = True
        self.close()






 

    @property
    def position_manager_property(self):
        # Expose position manager for binding if needed, though self.position_manager exists
        return self.position_manager

    def _ensure_win32_topmost(self) -> None:
        """Delegates to PositionManager."""
        self.position_manager.ensure_topmost()

    def _enforce_topmost_status(self) -> None:
        """Delegates to PositionManager."""
        self.position_manager.enforce_topmost_status()

    def reset_to_default_position(self) -> None:
        """
        Resets the widget to its default position using PositionManager.
        """
        self.logger.info("Resetting widget position to default.")
        self.position_manager.reset_to_default()
        
        # Save the cleared config state
        self.update_config({'position_x': None, 'position_y': None})


    def apply_all_settings(self) -> None:
        """Delegates to ConfigController."""
        self.config_controller.apply_all_settings()


    def handle_settings_changed(self, updated_config: Dict[str, Any], save_to_disk: bool = True) -> None:
        """Delegates to ConfigController."""
        self.config_controller.handle_settings_changed(updated_config, save_to_disk)


    def show_settings(self) -> None:
        """Creates and displays the settings dialog as a normal, non-modal window."""
        self.logger.debug("Showing settings dialog...")
        try:
# [merged]             from netspeedtray.views.settings import SettingsDialog

            if self.settings_dialog is None:
                self.logger.debug("Creating new SettingsDialog instance.")
                # Create the dialog as a top-level window (parent=None)
                self.settings_dialog = SettingsDialog(
                    main_widget=self,
                    config=self.config.copy(),
                    version=constants.app.VERSION,
                    i18n=self.i18n,
                    available_interfaces=self.get_unified_interface_list(),
                    is_startup_enabled=self.is_startup_enabled()
                )
                # Connect signal for live preview updates (don't save to disk during preview)
                self.settings_dialog.settings_changed.connect(
                    lambda cfg: self.handle_settings_changed(cfg, save_to_disk=False)
                )

            if not self.settings_dialog.isVisible():
                # Also update the interface list when showing an existing dialog
                self.settings_dialog.update_interface_list(self.get_unified_interface_list())
                self.settings_dialog.reset_with_config(
                    config=self.config.copy(),
                    is_startup_enabled=self.is_startup_enabled()
                )
                self.settings_dialog.show()
            else:
                self.logger.debug("Settings dialog already visible. Activating.")
                # Also update the interface list when re-activating the dialog
                self.settings_dialog.update_interface_list(self.get_unified_interface_list())
                self.settings_dialog.raise_()
                self.settings_dialog.activateWindow()

        except Exception as e:
            self.logger.error(f"Error showing settings: {e}", exc_info=True)
            QMessageBox.critical(self, self.i18n.ERROR_TITLE, f"Could not open settings:\n\n{str(e)}")



    def _rollback_config(self, old_config: Dict[str, Any]) -> None:
        """Delegates to ConfigController."""
        self.config_controller.rollback_config(old_config)


    def update_config(self, updates: Dict[str, Any], save_to_disk: bool = True) -> None:
        """Delegates to ConfigController."""
        self.config_controller.update_config(updates, save_to_disk)


    def handle_graph_settings_update(self, updates: Dict[str, Any]) -> None:
        """
        Public method called by the GraphWindow to update and save configuration.
        This centralizes the saving logic and prevents race conditions.
        """
        self.logger.debug(f"Received settings update from graph window: {updates}")
        # The update_config method already updates the in-memory config and saves to disk.
        # We can just call it directly.
        self.update_config(updates)





    def open_graph_window(self) -> None:
        """Creates and displays the speed history graph window."""
        self.logger.debug("Request to show graph window.")
        if not self.i18n or not self.config or not self.widget_state:
            self.logger.error("Cannot show graph: Required components missing.")
            QMessageBox.critical(self, "Error", "Internal error: Required components not available.")
            return

        try:
            # --- Optimization: Lazy import ---
            # By placing the import here, matplotlib is only loaded when the user
            # requests the graph, speeding up initial application startup.
# [merged]             from netspeedtray.views.graph import GraphWindow

            if self.graph_window is None or not self.graph_window.isVisible():
                self.logger.debug("Creating new GraphWindow instance.")
                
                self.graph_window = GraphWindow(
                    main_widget=self, # Pass self as the main_widget reference
                    parent=None,      # Set the Qt parent to None to decouple
                    i18n=self.i18n,
                    session_start_time=self.session_start_time
                )
                
                # Connect the signal AFTER the instance exists.
                self.widget_state.db_worker.database_updated.connect(
                    self.graph_window._populate_interface_filter
                )
                
                # CLEAN FIX: Listen for destruction to restore Z-order/Visibility
                # This decouples the child from the parent's implementation details.
                self.graph_window.window_closed.connect(self._on_graph_window_closed)

                # Show the window.
                self.graph_window.show()

            else:
                self.logger.debug("Graph window already exists. Activating.")
                self.graph_window.show()
                self.graph_window.raise_()
                self.graph_window.activateWindow()
        except Exception as e:
            self.logger.error(f"Error showing graph window: {e}", exc_info=True)
            QMessageBox.critical(self, "Error", f"Could not open the graph window:\n\n{str(e)}")

    def open_app_activity_window(self) -> None:
        """Creates and displays the per-application network activity window."""
        self.logger.debug("Request to show app activity window.")
        if not self.i18n:
            self.logger.error("Cannot show app activity view: i18n not initialized.")
            QMessageBox.critical(self, "Error", "Internal error: Required components not available.")
            return

        try:
# [merged]             from netspeedtray.views.app_activity import AppActivityWindow

            if self.app_activity_window is None or not self.app_activity_window.isVisible():
                self.logger.debug("Creating new AppActivityWindow instance.")
                self.app_activity_window = AppActivityWindow(
                    main_widget=self,
                    parent=None,
                    i18n=self.i18n,
                )
                self.app_activity_window.window_closed.connect(self._on_app_activity_window_closed)
                self.app_activity_window.show()
            else:
                self.logger.debug("App activity window already exists. Activating.")
                self.app_activity_window.show()
                self.app_activity_window.raise_()
                self.app_activity_window.activateWindow()
        except Exception as e:
            self.logger.error(f"Error showing app activity window: {e}", exc_info=True)
            QMessageBox.critical(self, self.i18n.ERROR_TITLE, f"Could not open app activity window:\n\n{str(e)}")


    def check_for_updates(self) -> None:
        """Manually trigger an update check (from menu)."""
        if self.update_checker:
            self.update_checker.update_available.connect(self._on_update_available_manual, Qt.ConnectionType.SingleShotConnection)
            self.update_checker.up_to_date.connect(self._on_up_to_date_manual, Qt.ConnectionType.SingleShotConnection)
            self.update_checker.check_failed.connect(self._on_check_failed_manual, Qt.ConnectionType.SingleShotConnection)
            self.update_checker.check_now()

    def _on_update_available(self, latest_version: str, release_url: str) -> None:
        """Handle update available from automatic startup check."""
        self._show_update_dialog(latest_version, release_url)

    def _on_update_available_manual(self, latest_version: str, release_url: str) -> None:
        """Handle update available from manual menu check."""
        self._show_update_dialog(latest_version, release_url)

    def _on_up_to_date_manual(self) -> None:
        """Show up-to-date message for manual check."""
        QMessageBox.information(
            None, self.i18n.UPDATE_UP_TO_DATE_TITLE,
            self.i18n.UPDATE_UP_TO_DATE_TEXT.format(current=constants.app.VERSION)
        )

    def _on_check_failed_manual(self, error: str) -> None:
        """Show error message for manual check."""
        QMessageBox.warning(self, "Update Check", self.i18n.UPDATE_CHECK_FAILED_TEXT)

    def _show_update_dialog(self, latest_version: str, release_url: str) -> None:
        """Show update available dialog with Download / Skip / Not Now."""
        msg = QMessageBox(self)
        msg.setWindowTitle(self.i18n.UPDATE_AVAILABLE_TITLE)
        msg.setText(self.i18n.UPDATE_AVAILABLE_TEXT.format(
            current=constants.app.VERSION, latest=latest_version.lstrip("vV")
        ))
        msg.setIcon(QMessageBox.Icon.Information)

        download_btn = msg.addButton(self.i18n.UPDATE_DOWNLOAD_BUTTON, QMessageBox.ButtonRole.AcceptRole)
        skip_btn = msg.addButton(self.i18n.UPDATE_SKIP_BUTTON, QMessageBox.ButtonRole.DestructiveRole)
        msg.addButton(self.i18n.UPDATE_DISMISS_BUTTON, QMessageBox.ButtonRole.RejectRole)

        msg.exec()

        if msg.clickedButton() == download_btn:
            import webbrowser
            webbrowser.open(release_url)
        elif msg.clickedButton() == skip_btn:
            self.config["skipped_version"] = latest_version.lstrip("vV")
            self.update_config({"skipped_version": self.config["skipped_version"]})

    def show_support_dialog(self) -> None:
        """Show the support/donate dialog."""
        import webbrowser
        msg = QMessageBox(self)
        msg.setWindowTitle(self.i18n.SUPPORT_DIALOG_TITLE)
        msg.setText(self.i18n.SUPPORT_DIALOG_TEXT)
        msg.setIcon(QMessageBox.Icon.Information)

        github_btn = msg.addButton(self.i18n.SUPPORT_GITHUB_SPONSORS, QMessageBox.ButtonRole.ActionRole)
        kofi_btn = msg.addButton(self.i18n.SUPPORT_KOFI, QMessageBox.ButtonRole.ActionRole)
        bmc_btn = msg.addButton(self.i18n.SUPPORT_BMC, QMessageBox.ButtonRole.ActionRole)
        star_btn = msg.addButton(self.i18n.SUPPORT_STAR_GITHUB, QMessageBox.ButtonRole.ActionRole)
        msg.addButton(QMessageBox.StandardButton.Close)

        msg.exec()

        if msg.clickedButton() == github_btn:
            webbrowser.open("https://github.com/sponsors/erez-c137")
        elif msg.clickedButton() == kofi_btn:
            webbrowser.open("https://ko-fi.com/erezc137")
        elif msg.clickedButton() == bmc_btn:
            webbrowser.open("https://buymeacoffee.com/erez.c137")
        elif msg.clickedButton() == star_btn:
            webbrowser.open("https://github.com/erez-c137/NetSpeedTray")

    def _on_lhm_not_detected(self) -> None:
        """Show a one-time notice when temperature/power readings require LibreHardwareMonitor."""
        QMessageBox.information(
            self,
            self.i18n.LHM_NOT_DETECTED_TITLE,
            self.i18n.LHM_NOT_DETECTED_TEXT
        )

    def _on_graph_window_closed(self) -> None:
        """
        Handles the destruction of the graph window.
        Triggers a delayed refresh to restore the main widget's Z-order and visibility
        after the focus transition completes.
        """
        self.logger.debug("Graph window destroyed. Restoring main widget state.")
        self.graph_window = None
        
        # Explicitly force visibility first to prevent "disappeared" state
        # The subsequent refresh will handle obstruction logic, but we assume
        # the user wants to see the widget after closing the graph.
        self.show()
        self.raise_()
        self.activateWindow()

        # Use singleShot with a slightly longer delay to allow Windows focus settling
        QTimer.singleShot(constants.timeouts.GRAPH_CLOSE_REFRESH_DELAY_MS, self._execute_refresh)

    def _on_app_activity_window_closed(self) -> None:
        """Handles app activity window destruction."""
        self.logger.debug("App activity window destroyed.")
        self.app_activity_window = None


    # update_config (redundant definition) removed


    def get_config(self) -> Dict[str, Any]:
        return self.config.copy() if self.config else {}


    def get_widget_size(self) -> QSize:
        return self.size()


    def set_app_version(self, version: str) -> None:
        self.app_version = version
        self.logger.debug(f"Application version set to: {version}")


    def update_position(self) -> None:
        """
        The single, authoritative method to reposition the widget based on its current state.
        """
        self.logger.debug("Authoritative request to update widget position.")
        self._refresh_cached_layout_mode()
        if self.position_manager:
            try:
                self.position_manager.update_position()
            except Exception as e:
                self.logger.error(f"Error during position update: {e}", exc_info=True)


    def _refresh_cached_layout_mode(self) -> None:
        """Update cached layout mode from current taskbar edge position."""
        try:
            taskbar_info = get_taskbar_info()
            edge = taskbar_info.get_edge_position()
            self._cached_layout_mode = 'horizontal' if edge in (
                constants.TaskbarEdge.LEFT, constants.TaskbarEdge.RIGHT
            ) else 'vertical'
        except Exception:
            pass  # Keep previous cached value

    def is_startup_enabled(self, force_check: bool = False) -> bool:
        """Checks if startup is enabled via StartupManager."""
        return self.startup_manager.is_startup_enabled(force_check)


    def toggle_startup(self, enable: bool) -> None:
        """Toggles startup via StartupManager."""
        try:
            self.startup_manager.toggle_startup(enable)
            self.config['start_with_windows'] = enable
            self.update_config({'start_with_windows': enable})
            self.logger.info(f"Application startup successfully {'enabled' if enable else 'disabled'}.")
        except Exception as e:
            self.logger.error(f"Failed to {'enable' if enable else 'disable'} startup: {e}", exc_info=True)
            QMessageBox.warning(
                self,
                "Startup Error",
                f"Could not {'enable' if enable else 'disable'} automatic startup.\n\n{e}"
            )


    def _synchronize_startup_task(self) -> None:
        """Synchronizes startup state using StartupManager."""
        should_be_enabled = self.config.get("start_with_windows", constants.config.defaults.DEFAULT_START_WITH_WINDOWS)
        self.startup_manager.synchronize_startup_task(should_be_enabled)


    def update_retention_period(self, days: int) -> None:
        """
        Public method called by child windows (like GraphWindow) to update
        the data retention period and trigger the necessary backend logic.
        
        Args:
            days: The new retention period in days.
        """
        self.logger.info("Request received to update data retention period to %d days.", days)
        if not self.widget_state:
            self.logger.error("Cannot update retention period: WidgetState is not available.")
            return
        
        # 1. Update the in-memory config dictionary.
        self.config["keep_data"] = days
        
        # 2. Persist the change immediately to the config file.
        self.update_config(self.config)
        
        # 3. Notify the WidgetState, which will trigger the grace period logic.
        self.widget_state.update_retention_period()

    def get_unified_interface_list(self) -> List[str]:
        """
        Returns a comprehensive, sorted list of network interfaces by combining
        currently active interfaces with all interfaces found in the history database.
        This serves as the single source of truth for all UI elements.
        """
        if not self.controller or not self.widget_state:
            self.logger.warning("Cannot get unified interface list: core components not initialized.")
            return []
        
        try:
            # Call the controller directly, as it is the true source of the live list.
            live_interfaces = set(self.controller.get_available_interfaces())
            
            # Get interfaces from the database history
            historical_interfaces = set(self.widget_state.get_distinct_interfaces())
            
            # Combine them, which automatically handles duplicates, then sort for a consistent UI.
            unified_list = sorted(list(live_interfaces.union(historical_interfaces)))
            
            self.logger.debug(f"Unified interface list created with {len(unified_list)} items.")
            return unified_list
        except Exception as e:
            self.logger.error(f"Error creating unified interface list: {e}", exc_info=True)
            return [] # Return an empty list on error
        

    def get_active_interfaces(self) -> List[str]:
        """
        Provides a passthrough to the controller's method for getting a list
        of currently active network interfaces.
        """
        if self.controller:
            return self.controller.get_active_interfaces()
        return []


    def cleanup(self) -> None:
        """Performs necessary cleanup and a single, final save of the configuration."""
        self.logger.debug("Performing widget cleanup...")
        try:
            # --- Stop all external event listeners and timers ---
            # self.foreground_hook and movesize_hook are likely legacy, but keeping check is harmless
            if hasattr(self, 'system_event_handler') and self.system_event_handler:
                self.system_event_handler.stop()
            elif hasattr(self, 'foreground_hook') and self.foreground_hook: 
                self.foreground_hook.stop()
            
            # Stop PositionManager monitoring
            if self.position_manager:
                self.position_manager.stop_monitoring()
            
            if self._state_watcher_timer.isActive(): self._state_watcher_timer.stop()
            
            # --- Stop the background monitor thread ---
            if hasattr(self, 'monitor_thread') and self.monitor_thread:
                self.logger.debug("Stopping StatsMonitorThread...")
                self.monitor_thread.stop()

            # --- Clean up core components ---
            if self.timer_manager: self.timer_manager.cleanup()
            if self.controller: self.controller.cleanup()
            if self.widget_state: self.widget_state.cleanup()

            # (The rest of the cleanup method for saving config remains the same)
            if self.graph_window:
                final_graph_settings = {
                    "graph_window_pos": {"x": self.graph_window.pos().x(), "y": self.graph_window.pos().y()},
                    "dark_mode": self.graph_window._is_dark_mode,
                    "history_period_slider_value": self.graph_window._history_period_value,
                }
                self.update_config(final_graph_settings, save_to_disk=False)
                self.graph_window._is_closing = True
                self.graph_window.close()
                self.graph_window = None

            if self.app_activity_window:
                self.app_activity_window.close()
                self.app_activity_window = None

            if self.config.get("free_move", False):
                pos = self.pos()
                self.update_config({"position_x": pos.x(), "position_y": pos.y()}, save_to_disk=False)
            else:
                self.update_config({"position_x": None, "position_y": None}, save_to_disk=False)
            
            self.logger.debug("Performing final configuration save...")
            self.config_manager.save(self.config)

            self.logger.debug("Widget cleanup finished successfully.")
        except Exception as e:
            self.logger.error(f"Unexpected error during cleanup: %s", e, exc_info=True)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/logic.py
# ═════════════════════════════════════════════════════════════════════════

"""
Domain logic and stateless calculations for the Graph module.
"""
import os
import psutil
import time as pytime
from datetime import datetime
from typing import Optional, Tuple, Any, List, Dict

# [merged] from netspeedtray import constants

class GraphLogic:
    """
    Houses pure logic and calculation methods for the graph window.
    These methods are decoupled from the PyQt6 UI where possible.
    """

    @staticmethod
    def get_time_range(period_value: int, session_start: datetime, 
                       boot_time: Optional[datetime] = None, 
                       earliest_db: Optional[datetime] = None) -> Tuple[Optional[datetime], datetime]:
        """
        Determines the start and end time for a query based on a slider index.
        """
        now = datetime.now()
        period_key = constants.data.history_period.PERIOD_MAP.get(
            period_value, constants.data.history_period.DEFAULT_PERIOD
        )
        
        start_time = constants.data.history_period.get_start_time(
            period_key, 
            now, 
            session_start=session_start,
            boot_time=boot_time,
            earliest_db=earliest_db
        )

        return start_time, now

    @staticmethod
    def get_db_size_mb(db_path: Optional[str]) -> float:
        """Calculates the size of the database file in megabytes."""
        if db_path and os.path.exists(db_path):
            try:
                return os.path.getsize(db_path) / (1024 * 1024)
            except (OSError, PermissionError):
                pass
        return 0.0

    @staticmethod
    def days_to_retention_slider_value(days: int) -> int:
        """Maps a day count to the 0-6 slider index based on constants."""
        for slider_value, mapped_days in constants.data.retention.DAYS_MAP.items():
            if mapped_days == days:
                return slider_value
        return 3 # Default to 30 days

    @staticmethod
    def slider_value_to_retention_days(slider_value: int) -> int:
        """Maps a slider index (0-6) back to a day count."""
        return constants.data.retention.DAYS_MAP.get(slider_value, 30)

    @staticmethod
    def get_boot_time() -> datetime:
        """Safely retrieves the system boot time."""
        return datetime.fromtimestamp(psutil.boot_time())

    @staticmethod
    def get_period_key(slider_value: int) -> str:
        """Returns the period key string for a given slider index."""
        return constants.data.history_period.PERIOD_MAP.get(
            slider_value, constants.data.history_period.DEFAULT_PERIOD
        )

    @staticmethod
    def calculate_stats(history_data: List[Tuple[float, float, float]]) -> Dict[str, float]:
        """
        Calculates Max and Average speeds (Mbps) from raw history data.
        Uses direct values so stats match the rendered timeline data exactly.
        """
        stats = {
            'max_up': 0.0, 'max_down': 0.0,
            'avg_up': 0.0, 'avg_down': 0.0
        }
        
        if not history_data:
            return stats

        upload_bytes_sec = [up for _, up, _ in history_data if up is not None]
        download_bytes_sec = [down for _, _, down in history_data if down is not None]
        
        # Mbps conversion factors
        mbps_factor = constants.network.units.BITS_PER_BYTE / constants.network.units.MEGA_DIVISOR

        if upload_bytes_sec:
            stats['max_up'] = max(upload_bytes_sec) * mbps_factor
            stats['avg_up'] = (sum(upload_bytes_sec) / len(upload_bytes_sec)) * mbps_factor
            
        if download_bytes_sec:
            stats['max_down'] = max(download_bytes_sec) * mbps_factor
            stats['avg_down'] = (sum(download_bytes_sec) / len(download_bytes_sec)) * mbps_factor
            
        return stats


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/renderer.py
# ═════════════════════════════════════════════════════════════════════════

import logging
import math
from typing import List, Tuple, Optional
from datetime import datetime
import threading

import numpy as np
from PyQt6.QtCore import QObject, Qt, pyqtSignal
from PyQt6.QtWidgets import QWidget, QVBoxLayout, QSizePolicy
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import matplotlib.font_manager as font_manager
import matplotlib.dates as mdates
from matplotlib.dates import date2num
from matplotlib.ticker import NullLocator

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.constants import styles as style_constants
# [merged] from netspeedtray.constants.renderer import RendererConstants
# [merged] from netspeedtray.utils.helpers import calculate_monotone_cubic_interpolation
import matplotlib.colors as mcolors
from matplotlib.patches import PathPatch
from matplotlib.path import Path

class GraphRenderer(QObject):
    """
    Handles all Matplotlib rendering logic for the GraphWindow.
    Owns the Figure, Canvas, and Axes.
    """
    
    # Class-level gradient cache (shared across instances, never regenerated)
    _GRADIENT_CACHE = {}
    _GRADIENT_CACHE_LOCK = threading.Lock()  # Thread-safety for cache access
    
    def __init__(self, parent_widget: QWidget, i18n, logger=None):
        super().__init__()
        self.logger = logger or logging.getLogger(__name__)
        self.i18n = i18n
        self.parent_widget = parent_widget
        
        # UI Elements
        self.figure = None
        self.canvas = None
        self.ax_download = None
        self.ax_upload = None
        self.ax_cpu = None
        self.ax_gpu = None
        self.axes = []
        
        # State
        self._current_date_formatter_type = None
        
        # Reusable Artists ("Reuse, Don't Recreate" pattern)
        self.line_download = None
        self.line_upload = None
        self.fill_download = None
        self.fill_upload = None
        
        self._gradient_im_download = None
        self._gradient_patch_download = None
        self._gradient_im_upload = None
        self._gradient_patch_upload = None
        
        self._peak_artists_download = {}  # {'outer': artist, 'middle': artist, 'inner': artist, 'label': artist}
        self._peak_artists_upload = {}
        
        # Event Markers (Boot time, etc.)
        self._event_artists = []

        self._current_ylim_up = constants.graph.MINIMUM_Y_AXIS_MBPS
        self._current_ylim_down = constants.graph.MINIMUM_Y_AXIS_MBPS
        
        self._last_render_mode = None  # 'high_res' or aggregate modes
        self._last_period_key = None
        
        self._init_matplotlib()

    def reset_ylim(self):
        """Reset sticky Y-axis limits when timeline changes to prevent stale cached limits."""
        self._current_ylim_up = constants.graph.MINIMUM_Y_AXIS_MBPS
        self._current_ylim_down = constants.graph.MINIMUM_Y_AXIS_MBPS

    def clear_plot(self):
        """Clear all plot artists to prevent stale visuals while new data loads."""
        # Clear lines
        if self.line_download is not None:
            self.line_download.remove()
            self.line_download = None
        if self.line_upload is not None:
            self.line_upload.remove()
            self.line_upload = None
        
        # Clear fills
        if self.fill_download is not None:
            self.fill_download.remove()
            self.fill_download = None
        if self.fill_upload is not None:
            self.fill_upload.remove()
            self.fill_upload = None
        
        # Clear peak markers
        for artist in self._peak_artists_download.values():
            if hasattr(artist, 'remove'):
                artist.remove()
        for artist in self._peak_artists_upload.values():
            if hasattr(artist, 'remove'):
                artist.remove()
        self._peak_artists_download = {}
        self._peak_artists_upload = {}
        
        # Redraw
        self.canvas.draw_idle()

    def _init_matplotlib(self):
        """Initialize matplotlib canvas."""
        self.logger.debug("Initializing Matplotlib canvas...")
        
        # Create Figure
        self.figure = Figure(figsize=(8, 4), dpi=100)
        
        # Create Canvas (Widget)
        self.canvas = FigureCanvas(self.figure)
        self.canvas.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.canvas.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.canvas.setMouseTracking(True)
        
        existing_layout = self.parent_widget.layout()
        if existing_layout is not None:
            existing_layout.addWidget(self.canvas)
        else:
            layout = QVBoxLayout(self.parent_widget)
            layout.setContentsMargins(0, 0, 0, 0)
            layout.addWidget(self.canvas)

        # We'll create axes dynamically in render() to avoid fixed subplot limits
        self._setup_standard_axes()

    def _format_axes(self):
        """Initial configuration of axes properties."""
        # Ensure default color if not set
        if not hasattr(self, '_current_text_color'):
             # Default to light mode if unknown (or check system theme?)
             # Usually apply_theme is called immediately after init.
             self._current_text_color = style_constants.LIGHT_MODE_TEXT_COLOR
        
        if not hasattr(self, '_current_grid_color'):
             self._current_grid_color = style_constants.GRID_COLOR_LIGHT

        # Download Axis (Top)
        self.ax_download.set_ylabel(self.i18n.DOWNLOAD_LABEL, color=self._current_text_color)
        self.ax_download.tick_params(labelbottom=False, colors=self._current_text_color, which='both') 
        self.ax_download.grid(True, linestyle=constants.graph.GRID_LINESTYLE, alpha=constants.graph.GRID_ALPHA, color=self._current_grid_color)
        self.ax_download.yaxis.label.set_color(self._current_text_color) # Redundant but safe

        # Upload Axis (Bottom)
        self.ax_upload.set_ylabel(self.i18n.UPLOAD_LABEL, color=self._current_text_color)
        self.ax_upload.tick_params(colors=self._current_text_color, which='both')
        self.ax_upload.grid(True, linestyle=constants.graph.GRID_LINESTYLE, alpha=constants.graph.GRID_ALPHA, color=self._current_grid_color)
        self.ax_upload.yaxis.label.set_color(self._current_text_color)

        # Common
        for ax in self.axes:
            ax.spines['right'].set_visible(False)
            ax.spines['top'].set_visible(False)
            ax.set_xmargin(0) # Strict zero margin for X-axis
            
            # Update spines color
            for spine in ax.spines.values():
                spine.set_color(self._current_grid_color)

        # Fixed Subplots Adjust to keep graph area size constant
        self.figure.subplots_adjust(
            left=0.12,   # Expanded to 12% to prevent 5-digit speeds from pushing the Y-axis label off-screen
            right=0.98,  # Minimum right margin
            top=0.95,    # Space for peak labels
            bottom=0.12, # Space for time labels
            hspace=0.25  # Space between up/down plots
        )

        # Re-enable top spine for upload to separate plots clearly? 
        self.ax_upload.spines['top'].set_visible(True)
        self.ax_upload.spines['top'].set_color(self._current_grid_color) # Ensure separator is visible

    def apply_theme(self, is_dark_mode: bool):
        """Applies colors based on theme."""
        self._is_dark_mode = is_dark_mode # Save state
        graph_bg = style_constants.GRAPH_BG_DARK if is_dark_mode else style_constants.GRAPH_BG_LIGHT
        
        # PERSIST COLORS
        self._current_text_color = style_constants.DARK_MODE_TEXT_COLOR if is_dark_mode else style_constants.LIGHT_MODE_TEXT_COLOR
        self._current_grid_color = style_constants.GRID_COLOR_DARK if is_dark_mode else style_constants.GRID_COLOR_LIGHT
        
        self.figure.patch.set_facecolor(graph_bg)
        
        for ax in self.axes:
            ax.set_facecolor(graph_bg)
            
            # Explicitly set label colors
            ax.xaxis.label.set_color(self._current_text_color)
            ax.yaxis.label.set_color(self._current_text_color)
            
            # Update tick labels
            ax.tick_params(axis='x', colors=self._current_text_color)
            ax.tick_params(axis='y', colors=self._current_text_color)
            
            # Update spines
            ax.grid(True, linestyle=constants.graph.GRID_LINESTYLE, alpha=constants.graph.GRID_ALPHA, color=self._current_grid_color)
            for spine in ax.spines.values():
                spine.set_color(self._current_grid_color)
            
            # Force update of existing labels if they persist
            ylabel = ax.get_ylabel()
            if ylabel:
                ax.set_ylabel(ylabel, color=self._current_text_color)
            
            # Legend
            leg = ax.get_legend()
            if leg:
                for text_obj in leg.get_texts():
                    text_obj.set_color(self._current_text_color)
                leg.get_frame().set_facecolor(graph_bg)
                leg.get_frame().set_edgecolor(self._current_grid_color)
        
        self.canvas.draw_idle()
        
        # Invalidate gradient artists when theme changes (they need recapture)
        self._gradient_im_download = None
        self._gradient_im_upload = None

    @classmethod
    def _get_cached_gradient(cls, color_hex: str) -> np.ndarray:
        """
        Returns a cached gradient array for the given color.
        The gradient is 256x1 RGBA, fading from color at top to transparent at bottom.
        This is called once per color, then reused forever.
        
        Thread-safe: Uses lock to protect concurrent access to shared cache.
        """
        with cls._GRADIENT_CACHE_LOCK:
            if color_hex not in cls._GRADIENT_CACHE:
                rgb = mcolors.to_rgb(color_hex)
                gradient = np.zeros((RendererConstants.GRADIENT_IMAGE_HEIGHT, 1, 4))
                gradient[:, 0, :3] = rgb
                gradient[:, 0, 3] = np.linspace(RendererConstants.GRADIENT_ALPHA_TOP, RendererConstants.GRADIENT_ALPHA_BOTTOM, RendererConstants.GRADIENT_IMAGE_HEIGHT)
                cls._GRADIENT_CACHE[color_hex] = gradient
            return cls._GRADIENT_CACHE[color_hex]

    def _apply_gradient_fill(self, ax, x_data, y_data, color_hex: str, artist_prefix: str):
        """
        Creates or updates a gradient-filled area under a line plot.
        Uses the 'Reuse, Don't Recreate' pattern for live update performance.
        
        Args:
            ax: The matplotlib axes
            x_data: X coordinates (datetime objects or matplotlib float days)
            y_data: Y coordinates (speed values in Mbps)
            color_hex: Hex color string (e.g., '#00ff00')
            artist_prefix: 'download' or 'upload' - used to store artist references
        """
        if len(x_data) == 0 or len(y_data) == 0:
            return
        
        # Get cached gradient array (never regenerated after first call)
        gradient_array = self._get_cached_gradient(color_hex)
        
        # Calculate extent for the gradient image
        x_min = mdates.date2num(x_data[0]) if isinstance(x_data[0], datetime) else x_data.min()
        x_max = mdates.date2num(x_data[-1]) if isinstance(x_data[-1], datetime) else x_data.max()
        
        # Guard: Prevent singular extent (warning fix)
        if abs(x_max - x_min) < RendererConstants.EXTENT_EPSILON:
             x_max += RendererConstants.EXTENT_EPSILON # Add tiny epsilon
             
        y_max = float(np.max(y_data)) * RendererConstants.Y_AXIS_PADDING_FACTOR  # Slight padding
        
        # Guard: Prevent singular Y extent if y_max is 0 (flat line)
        if y_max < 0.001: 
             y_max = RendererConstants.FLAT_DATA_FALLBACK_RANGE  # Default to 1 Mbps range if flat 0
             
        extent = [x_min, x_max, 0, y_max]
        
        # Create polygon path for clipping
        x_numeric = mdates.date2num(x_data) if isinstance(x_data[0], datetime) else x_data
        verts = list(zip(x_numeric, y_data))
        verts.append((x_numeric[-1], 0))  # Close to baseline (right)
        verts.append((x_numeric[0], 0))   # Close to baseline (left)
        codes = [Path.MOVETO] + [Path.LINETO] * (len(verts) - 1)
        path = Path(verts, codes)
        
        # Get existing artists or create new ones
        im_attr = f'_gradient_im_{artist_prefix}'
        patch_attr = f'_gradient_patch_{artist_prefix}'
        
        existing_im = getattr(self, im_attr, None)
        existing_patch = getattr(self, patch_attr, None)
        
        # FAST PATH: Update existing artists
        if existing_im is not None and existing_im.axes is not None:
            try:
                # Update extent (changes position/scale)
                existing_im.set_extent(extent)
                # Update clip path (new data shape)
                new_patch = PathPatch(path, facecolor='none', edgecolor='none')
                ax.add_patch(new_patch)
                existing_im.set_clip_path(new_patch)
                # Remove old patch
                if existing_patch is not None:
                    try:
                        existing_patch.remove()
                    except Exception:
                        pass
                setattr(self, patch_attr, new_patch)
                return
            except Exception as e:
                self.logger.debug(f"Gradient update failed, recreating: {e}")
        
        # SLOW PATH: Create new artists (first render or after theme change)
        patch = PathPatch(path, facecolor='none', edgecolor='none')
        ax.add_patch(patch)
        
        im = ax.imshow(
            gradient_array, 
            aspect='auto', 
            extent=extent, 
            origin='lower', 
            zorder=1,  # Behind the line (which is zorder=10)
            interpolation='bilinear'
        )
        im.set_clip_path(patch)
        
        # Store references for future updates
        setattr(self, im_attr, im)
        setattr(self, patch_attr, patch)

    # ========== PHASE 3: ANALYTICAL INTELLIGENCE ==========
    def _get_peak_label_placement(self, ax, peak_x: float, peak_y: float) -> Tuple[Tuple[int, int], str, str]:
        """
        Decide peak label offset/alignment so labels stay inside the plot area.
        Returns (xytext_offset_points, horizontal_alignment, vertical_alignment).
        """
        x_offset = 8
        y_offset = 8
        ha = 'left'
        va = 'bottom'

        try:
            x_min, x_max = ax.get_xlim()
            y_min, y_max = ax.get_ylim()

            if x_max > x_min:
                x_norm = (peak_x - x_min) / (x_max - x_min)
                # If peak is in the right 20% of the graph, flip label to the left
                # Threshold reduced from 0.88 to 0.8 to be more aggressive against cutoffs.
                if x_norm >= 0.8:
                    x_offset = -8
                    ha = 'right'

            if y_max > y_min:
                y_norm = (peak_y - y_min) / (y_max - y_min)
                # If peak is in the top 10% of the graph, move label below peak
                if y_norm >= 0.9:
                    y_offset = -8
                    va = 'top'
        except Exception as e:
            self.logger.debug(f"Error calculating peak label placement: {e}")
            # Keep defaults if calculation fails

        return (x_offset, y_offset), ha, va
    
    def _add_peak_markers(self, ax, x_data, y_data, color_hex: str, label_prefix: str, artist_prefix: str):
        """
        Adds or updates a marker at the maximum value with a persistent label.
        Creates a "glowing dot" effect with outer glow + inner dot.
        Uses the 'Reuse, Don't Recreate' pattern.
        """
        if y_data is None or len(y_data) == 0:
            # Hide existing artists if no data
            artist_dict = getattr(self, f'_peak_artists_{artist_prefix}', {})
            for artist in artist_dict.values():
                if artist: artist.set_visible(False)
            return
        
        try:
            peak_idx = np.argmax(y_data)
            peak_x = x_data[peak_idx]
            peak_y = y_data[peak_idx]
            
            # Skip if peak is negligible (< 0.1 Mbps)
            if peak_y < 0.1:
                artist_dict = getattr(self, f'_peak_artists_{artist_prefix}', {})
                for artist in artist_dict.values():
                    if artist: artist.set_visible(False)
                return
            
            # Convert to matplotlib date number if needed
            if isinstance(peak_x, datetime):
                peak_x = mdates.date2num(peak_x)
            
            artist_dict = getattr(self, f'_peak_artists_{artist_prefix}', {})
            
            # FAST PATH: Update existing artists
            if artist_dict and 'inner' in artist_dict and artist_dict['inner'].axes is not None:
                artist_dict['outer'].set_data([peak_x], [peak_y])
                artist_dict['middle'].set_data([peak_x], [peak_y])
                artist_dict['inner'].set_data([peak_x], [peak_y])
                
                label = artist_dict['label']
                label_offset, label_ha, label_va = self._get_peak_label_placement(ax, peak_x, peak_y)
                label.xy = (peak_x, peak_y)
                label.set_position(label_offset)
                label.set_ha(label_ha)
                label.set_va(label_va)
                label.set_text(f"{label_prefix}: {peak_y:.1f} Mbps")
                label.get_bbox_patch().set_edgecolor(color_hex)
                
                for artist in artist_dict.values():
                    artist.set_visible(True)
                return

            # SLOW PATH: Create new artists
            artist_dict = {}
            
            # Outer glow (soft, large, transparent)
            artist_dict['outer'] = ax.plot(peak_x, peak_y, 'o', 
                    markersize=RendererConstants.PEAK_MARKER_SIZE_OUTER, 
                    color=color_hex, 
                    alpha=RendererConstants.PEAK_MARKER_ALPHA_OUTER,
                    zorder=10)[0]
            
            # Middle glow
            artist_dict['middle'] = ax.plot(peak_x, peak_y, 'o', 
                    markersize=RendererConstants.PEAK_MARKER_SIZE_MIDDLE, 
                    color=color_hex, 
                    alpha=RendererConstants.PEAK_MARKER_ALPHA_MIDDLE,
                    zorder=11)[0]
            
            # Inner dot (solid, small)
            artist_dict['inner'] = ax.plot(peak_x, peak_y, 'o', 
                    markersize=RendererConstants.PEAK_MARKER_SIZE_INNER, 
                    color=color_hex, 
                    alpha=RendererConstants.PEAK_MARKER_ALPHA_INNER,
                    zorder=12)[0]

            label_offset, label_ha, label_va = self._get_peak_label_placement(ax, peak_x, peak_y)
            
            # Label with background
            artist_dict['label'] = ax.annotate(
                f"{label_prefix}: {peak_y:.1f} Mbps",
                xy=(peak_x, peak_y),
                xytext=label_offset,
                textcoords='offset points',
                fontsize=8,
                color='white',
                weight='medium',
                ha=label_ha,
                va=label_va,
                bbox=dict(
                    boxstyle='round,pad=0.3', 
                    facecolor='#2d2d2d', 
                    edgecolor=color_hex,
                    linewidth=0.5,
                    alpha=0.9
                ),
                zorder=13
            )
            
            setattr(self, f'_peak_artists_{artist_prefix}', artist_dict)
            
        except Exception as e:
            self.logger.debug(f"Could not add/update peak marker: {e}")

    def _add_event_markers(self, ax, start_time: datetime, end_time: datetime, boot_time: Optional[datetime] = None):
        """
        Draws or updates vertical lines for significant system events (e.g., boot time).
        Uses 'Reuse, Don't Recreate' strategy.
        """
        if boot_time is None:
            for artist in self._event_artists:
                if artist: artist.set_visible(False)
            return
        
        try:
            # HARDENING: Ensure all values are datetimes before comparison
            if start_time is None or boot_time is None or end_time is None:
                 is_visible = False
            else:
                 is_visible = (start_time <= boot_time <= end_time)
            
            if self._event_artists and self._event_artists[0].axes is not None:
                # Update existing
                line, text = self._event_artists
                if is_visible:
                    boot_x = mdates.date2num(boot_time)
                    line.set_xdata([boot_x, boot_x])
                    y_top = ax.get_ylim()[1]
                    text.set_position((boot_x, y_top * 0.92))
                    
                line.set_visible(is_visible)
                text.set_visible(is_visible)
                return

            if not is_visible:
                return

            # Create new
            boot_x = mdates.date2num(boot_time)
            line = ax.axvline(
                x=boot_x, 
                color='#666', 
                linestyle='--', 
                linewidth=1, 
                alpha=0.6,
                zorder=5
            )
            
            y_top = ax.get_ylim()[1]
            text = ax.text(
                boot_x, y_top * 0.92, 
                ' ↑ Boot', 
                fontsize=7, 
                color='#888', 
                va='top',
                ha='left',
                style='italic',
                zorder=6
            )
            self._event_artists = [line, text]

        except Exception as e:
            self.logger.debug(f"Could not add/update event marker: {e}")


    def render(self, history_data, start_time: datetime, end_time: datetime, period_key: str, boot_time: Optional[datetime] = None, force_rebuild: bool = False, stat_type: str = "network"):
        """
        Renders the graph. 
        """
        # Initialize for return statement
        plotted_ts, plotted_up, plotted_down, plotted_vals = None, None, None, None

        # Check if we need to clear everything
        rebuild_required = (
            force_rebuild or 
            period_key != self._last_period_key or
            stat_type != getattr(self, '_last_stat_type', 'network') or
            (stat_type != "overview" and self.line_download is None) # Overview handles its own lines
        )
        
        self._last_period_key = period_key
        self._last_stat_type = stat_type

        if rebuild_required:
            self.figure.clear()
            if stat_type == "overview":
                self._setup_overview_axes()
                # Overlays (peak markers, etc) are more complex in Overview, skip for now
            elif stat_type == "network":
                self._setup_standard_axes()
                self._format_axes()
            else:
                self._setup_standard_axes()
                self.ax_upload.set_visible(False)
                self.figure.subplots_adjust(hspace=0, bottom=0.15)
                self._format_hardware_axes(stat_type)
            
            self.line_download = None
            self.line_upload = None
            
            # Re-apply theme after clearing figure (fixes dark mode load bug)
            if hasattr(self, '_is_dark_mode'):
                self.apply_theme(self._is_dark_mode)

        if not history_data:
            for ax in self.axes: 
                ax.clear()
                # Restore labels if cleared for single-axis stats (prevent empty axes look)
                if stat_type != "overview" and stat_type != "network":
                    self._format_hardware_axes(stat_type)
            self.canvas.draw_idle()
            return None

        if stat_type == "overview":
            self._render_overview(history_data, start_time=start_time, end_time=end_time, period_key=period_key, boot_time=boot_time)
        elif stat_type == "network":
            safe_data = [
                (ts.timestamp() if isinstance(ts, datetime) else float(ts), float(up), float(dn))
                for ts, up, dn in history_data
            ]
            raw_data = np.array(safe_data, dtype=float)
            timestamps = raw_data[:, 0]
            plot_datetimes = [datetime.fromtimestamp(t) for t in timestamps]
            plot_datetimes_array = np.array(plot_datetimes)
            
            upload_mbps = (raw_data[:, 1] * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR
            download_mbps = (raw_data[:, 2] * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR
            
            plotted_ts, plotted_up, plotted_down = self._plot_high_res(plot_datetimes_array, upload_mbps, download_mbps, target_end_time=end_time)
            self._configure_axes(start_time, end_time, period_key, timestamps, plotted_up, plotted_down)
        else:
            raw_data = np.array(history_data, dtype=float)
            timestamps = raw_data[:, 0]
            plot_datetimes = [datetime.fromtimestamp(t) for t in timestamps]
            plot_datetimes_array = np.array(plot_datetimes)
            values = raw_data[:, 1]
            color = constants.renderer.CPU_LINE_COLOR if stat_type == "cpu" else constants.renderer.GPU_LINE_COLOR
            plotted_ts, _, plotted_vals = self._plot_high_res(plot_datetimes_array, np.zeros_like(values), values, target_end_time=end_time, color=color)
            self._configure_hardware_axes(start_time, end_time, period_key, timestamps, plotted_vals)

        self.canvas.draw()

        # Return data for tooltip/interaction cache
        from matplotlib.dates import date2num
        plotted_x_coords = None
        
        if plotted_ts is not None and len(plotted_ts) > 0 and isinstance(plotted_ts[0], datetime):
            plotted_x_coords = date2num(plotted_ts)
            plotted_ts = np.array([dt.timestamp() for dt in plotted_ts])

        if stat_type == "network" and plotted_ts is not None:
            if plotted_up is not None:
                plotted_up = (plotted_up * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
            if plotted_down is not None:
                plotted_down = (plotted_down * constants.network.units.MEGA_DIVISOR) / constants.network.units.BITS_PER_BYTE
            return plotted_ts, plotted_x_coords, plotted_up, plotted_down
        elif plotted_ts is not None:
            return plotted_ts, plotted_x_coords, np.zeros_like(plotted_vals), plotted_vals
            
        return None

    def _setup_standard_axes(self):
        """Creates standard 2-row layout."""
        self.ax_download = self.figure.add_subplot(2, 1, 1)
        self.ax_upload = self.figure.add_subplot(2, 1, 2, sharex=self.ax_download)
        self.axes = [self.ax_download, self.ax_upload]

    def _setup_overview_axes(self):
        """Creates 4-row layout for Overview."""
        self.ax_download = self.figure.add_subplot(4, 1, 1)
        self.ax_upload = self.figure.add_subplot(4, 1, 2, sharex=self.ax_download)
        self.ax_cpu = self.figure.add_subplot(4, 1, 3, sharex=self.ax_download)
        self.ax_gpu = self.figure.add_subplot(4, 1, 4, sharex=self.ax_download)
        self.axes = [self.ax_download, self.ax_upload, self.ax_cpu, self.ax_gpu]

        self._format_overview_axes()

    def _format_overview_axes(self):
        """Applies consistent styling for the 4-row Overview layout (used on rebuild and live refresh)."""
        is_dark = getattr(self, "_is_dark_mode", True)
        graph_bg = style_constants.GRAPH_BG_DARK if is_dark else style_constants.GRAPH_BG_LIGHT
        text_color = getattr(self, "_current_text_color", "white")
        grid_color = getattr(self, "_current_grid_color", "#444")

        self.figure.subplots_adjust(left=0.12, right=0.98, top=0.95, bottom=0.1, hspace=0.3)

        for ax in self.axes:
            ax.set_facecolor(graph_bg)
            ax.spines['right'].set_visible(False)
            ax.spines['top'].set_visible(False)
            ax.tick_params(colors=text_color, labelsize=8)
            ax.grid(True, linestyle=constants.graph.GRID_LINESTYLE, alpha=0.3, color=grid_color)
            for spine in ax.spines.values():
                spine.set_color(grid_color)

            if ax != getattr(self, "ax_gpu", None):
                ax.tick_params(labelbottom=False)

        self.ax_download.set_ylabel(self.i18n.DOWNLOAD_LABEL, fontsize=8, color=text_color)
        self.ax_upload.set_ylabel(self.i18n.UPLOAD_LABEL, fontsize=8, color=text_color)
        self.ax_cpu.set_ylabel(self.i18n.ORDER_TYPE_CPU, fontsize=8, color=text_color)
        self.ax_gpu.set_ylabel(self.i18n.ORDER_TYPE_GPU, fontsize=8, color=text_color)

    def _render_overview(self, data_dict, start_time, end_time, period_key: str, boot_time):
        """Internal helper for overview plotting."""
        # Clear existing artists so live refresh doesn't keep stacking lines.
        for ax in self.axes:
            ax.clear()
        self._format_overview_axes()

        # Plot Network
        net = np.array(data_dict.get("network", []), dtype=float)
        if len(net) > 0:
            ts = [datetime.fromtimestamp(t) for t in net[:, 0]]
            up = (net[:, 1] * 8) / 1e6
            dw = (net[:, 2] * 8) / 1e6
            self.ax_download.plot(ts, dw, color=constants.graph.DOWNLOAD_LINE_COLOR, linewidth=1)
            self.ax_upload.plot(ts, up, color=constants.graph.UPLOAD_LINE_COLOR, linewidth=1)
            self.ax_download.set_ylim(bottom=0, top=max(dw)*1.2 if max(dw)>0 else 1)
            self.ax_upload.set_ylim(bottom=0, top=max(up)*1.2 if max(up)>0 else 1)

        # Plot CPU
        cpu = np.array(data_dict.get("cpu", []), dtype=float)
        if len(cpu) > 0:
            ts = [datetime.fromtimestamp(t) for t in cpu[:, 0]]
            self.ax_cpu.plot(ts, cpu[:, 1], color=constants.graph.CPU_LINE_COLOR, linewidth=1)
            self.ax_cpu.set_ylim(0, 100)

        # Plot GPU
        gpu = np.array(data_dict.get("gpu", []), dtype=float)
        if len(gpu) > 0:
            ts = [datetime.fromtimestamp(t) for t in gpu[:, 0]]
            self.ax_gpu.plot(ts, gpu[:, 1], color=constants.graph.GPU_LINE_COLOR, linewidth=1)
            self.ax_gpu.set_ylim(0, 100)

        # Add Event Markers (system boot)
        self._add_event_markers(self.ax_download, start_time, end_time, boot_time=boot_time)
        
        # Force X-Axis limits to match the requested interval viewport
        self.ax_download.set_xlim(start_time, end_time)

        # Apply period-aware formatting to the bottom axis (GPU row).
        # Overview uses 4 stacked axes; we keep x labels only on the last one.
        try:
            axis = self.ax_gpu
            major_locator = mdates.AutoDateLocator(maxticks=8)
            major_formatter = mdates.DateFormatter('%H:%M')

            xlim = axis.get_xlim()
            if xlim[0] < xlim[1]:
                duration_days = xlim[1] - xlim[0]
                duration_sec = duration_days * 86400
                if duration_sec < 120:
                    major_formatter = mdates.DateFormatter('%H:%M:%S')

            if period_key == "TIMELINE_WEEK":
                major_formatter = mdates.DateFormatter('%a %d')
            elif period_key == "TIMELINE_MONTH":
                major_formatter = mdates.DateFormatter('%b %d')
            elif period_key == "TIMELINE_ALL":
                major_formatter = mdates.DateFormatter('%Y-%m-%d')
            elif period_key == "TIMELINE_SYSTEM_UPTIME":
                major_formatter = mdates.ConciseDateFormatter(major_locator)

            axis.xaxis.set_major_locator(major_locator)
            axis.xaxis.set_major_formatter(major_formatter)

            if "HOURS" in (period_key or ""):
                axis.xaxis.set_minor_locator(NullLocator())
        except Exception:
            pass
        
        self.canvas.draw()



    def _format_hardware_axes(self, stat_type: str):
        """Formats the single axis for hardware utilization."""
        label = self.i18n.GRAPH_CPU_UTIL_AXIS_LABEL if stat_type == "cpu" else self.i18n.GRAPH_GPU_UTIL_AXIS_LABEL
        self.ax_download.set_ylabel(label, color=self._current_text_color)
        self.ax_download.tick_params(labelbottom=True, colors=self._current_text_color, which='both')
        self.ax_download.grid(True, linestyle=constants.graph.GRID_LINESTYLE, alpha=constants.graph.GRID_ALPHA, color=self._current_grid_color)
        
        # Make the top plot take up more space
        self.ax_download.set_position([0.12, 0.15, 0.86, 0.80])

    def _configure_hardware_axes(self, start_time, end_time, period_key, timestamps, values):
        """Sets limits and formatters for hardware stats."""
        # Y-Axis is always 0-100 for utilization
        self.ax_download.set_ylim(0, 100)
        self.ax_download.yaxis.set_major_formatter(lambda x, pos: f"{int(x)}%")
        
        # X-Axis limits
        if len(timestamps) > 0:
            xlim_start = start_time or datetime.fromtimestamp(timestamps.min())
            xlim_end = end_time or datetime.fromtimestamp(timestamps.max())
            self.ax_download.set_xlim(xlim_start, xlim_end)
        
        self._configure_xaxis_format(period_key)

        


    def _plot_aggregated(self, plot_datetimes, upload_mbps, download_mbps, mode="daily", target_end_time=None):
        """
        Plots aggregated data using Bar Charts for "thicker" visibility.
        Uses ax.bar for distinct time blocks.
        """
        if len(plot_datetimes) == 0: return [], [], []

        # Binning logic... (rest of the code remains same until end of method)

        # 1. Binning Logic (Safety: ensures alignment even if SQL returns slight offsets)
        if mode == "daily":
            # Bin by ord day
            bins = np.array([dt.date().toordinal() for dt in plot_datetimes])
            bar_width = 0.8 # Days
        elif mode == "hourly":
            # Bin by hour: ordinal * 24 + hour
            bins = np.array([dt.date().toordinal() * 24 + dt.hour for dt in plot_datetimes])
            bar_width = 0.8 / 24.0 # Hours converted to days
        else:
             # Fallback to lines for minute/raw
             return self._plot_high_res(plot_datetimes, upload_mbps, download_mbps)
            
        unique_bins, indices = np.unique(bins, return_inverse=True)
        counts = np.bincount(indices)
        
        # Use per-bin peak speeds so timeline changes preserve event amplitude.
        down_peak = np.full(len(unique_bins), -np.inf, dtype=float)
        up_peak = np.full(len(unique_bins), -np.inf, dtype=float)
        np.maximum.at(down_peak, indices, download_mbps)
        np.maximum.at(up_peak, indices, upload_mbps)
        down_peak = np.where(np.isfinite(down_peak), down_peak, 0.0)
        up_peak = np.where(np.isfinite(up_peak), up_peak, 0.0)
        
        # Calculate Bin Centers (Timestamps)
        timestamps_float = np.array([dt.timestamp() for dt in plot_datetimes])
        bin_timestamps = np.bincount(indices, weights=timestamps_float) / counts
        agg_dates = [datetime.fromtimestamp(ts) for ts in bin_timestamps]
        
        # 2. Render Bars
        # Since bars are hard to animate efficiently (number of bars changes),
        # we treat this as a "Rebuild" scenario for simplicity. 
        # Aggregated views don't update frequently enough to cause lag.
        
        # Clear previous lines if switching modes
        if self.line_download: 
            self.line_download.remove(); self.line_download = None
        if self.line_upload:
            self.line_upload.remove(); self.line_upload = None
        if self.fill_download:
            self.fill_download.remove(); self.fill_download = None
        if self.fill_upload:
            self.fill_upload.remove(); self.fill_upload = None
            
        # Check for existing bars to update (optimization)
        # We store the container in self.bars_download / self.bars_upload
        existing_bars_down = getattr(self, 'bars_download', None)
        existing_bars_up = getattr(self, 'bars_upload', None)
        
        # If count matches, we can update heights? No, positions might change.
        # Safest is to remove and redraw for bars.
        if existing_bars_down:
            for b in existing_bars_down: b.remove()
        if existing_bars_up:
            for b in existing_bars_up: b.remove()
            
        self.bars_download = self.ax_download.bar(
            agg_dates, down_peak, width=bar_width,
            color=constants.graph.DOWNLOAD_LINE_COLOR, alpha=0.9, zorder=10
        )
        
        self.bars_upload = self.ax_upload.bar(
            agg_dates, up_peak, width=bar_width,
            color=constants.graph.UPLOAD_LINE_COLOR, alpha=0.9, zorder=10
        )
        
        # Store for cleanup
        setattr(self, 'bars_download', self.bars_download)
        setattr(self, 'bars_upload', self.bars_upload)

        # === TRAILING BRIDGE for Aggregated Views ===
        # If bars don't reach now, draw a subtle flat line
        if target_end_time is not None and len(agg_dates) > 0:
            last_date = agg_dates[-1]
            gap_to_now = (target_end_time - last_date).total_seconds()
            
            # Use appropriate threshold based on mode
            threshold = 3600 * 24 if mode == "daily" else 3600
            
            if gap_to_now > threshold:
                bridge_ts = [last_date, target_end_time]
                bridge_zero = [0.0, 0.0]
                self.ax_download.plot(bridge_ts, bridge_zero, color=constants.graph.DOWNLOAD_LINE_COLOR, linewidth=1.5, zorder=9, alpha=0.4, linestyle='--')
                self.ax_upload.plot(bridge_ts, bridge_zero, color=constants.graph.UPLOAD_LINE_COLOR, linewidth=1.5, zorder=9, alpha=0.4, linestyle='--')

        return agg_dates, up_peak, down_peak

    def _plot_high_res(self, plot_datetimes, upload_mbps, download_mbps, target_end_time=None, color=None):
        """Segmented Plotting with Gap Detection, Gradient Fills, and Fluid Interpolation"""
        if len(plot_datetimes) == 0:
            return plot_datetimes, upload_mbps, download_mbps

        # Colors
        color_down = color or constants.graph.DOWNLOAD_LINE_COLOR
        color_up = constants.graph.UPLOAD_LINE_COLOR

        # Adaptive Gap Detection: Calculate threshold from data's natural interval
        # A "gap" is when time between points is significantly larger than normal
        timestamps_float = np.array([dt.timestamp() for dt in plot_datetimes])
        intervals = np.diff(timestamps_float)
        
        if len(intervals) > 0:
            median_interval = np.median(intervals)
            # Gap = any interval > 2x the median (accounts for jitter + actual gaps)
            gap_threshold = max(median_interval * RendererConstants.GAP_DETECTION_MULTIPLIER, RendererConstants.MIN_GAP_THRESHOLD_SEC)
        else:
            gap_threshold = RendererConstants.MIN_GAP_THRESHOLD_SEC
            
        gaps = intervals > gap_threshold
        
        # Prepare lists for collecting interpolated segments
        final_ts, final_up, final_down = [], [], []
        
        # Adaptive Quality: If we have > 600 points, interpolation is visually redundant.
        # Skip it to save CPU.
        ENABLE_SPLINE = len(plot_datetimes) <= RendererConstants.SPLINE_INTERPOLATION_POINT_THRESHOLD
        
        if np.any(gaps):
            # Segmented mode - multiple disconnected line segments
            self.ax_download.clear()
            self.ax_upload.clear()
            
            # Reapply correct formatting based on whether this is a hardware plot
            if color:
                self._format_hardware_axes(getattr(self, '_last_stat_type', 'cpu'))
            else:
                self._format_axes()
                
            self.line_download = None # Sentinel
            
            gap_indices = np.where(gaps)[0] + 1
            segments_ts = np.split(plot_datetimes, gap_indices)
            segments_up = np.split(upload_mbps, gap_indices)
            segments_down = np.split(download_mbps, gap_indices)
            
            prev_seg_end = None  # Track end of previous segment for bridging
            
            for seg_idx, (ts, up, down) in enumerate(zip(segments_ts, segments_up, segments_down)):
                if len(ts) == 0: continue
                
                # === GAP BRIDGING: Draw flat line at 0 between segments ===
                if prev_seg_end is not None:
                    # Draw a bridge from previous segment end to this segment start
                    # Goes down to 0, across, then back up (like ECG flatline)
                    bridge_start = prev_seg_end
                    bridge_end = ts[0]
                    
                    # Flat line at 0 across the gap
                    bridge_ts = [bridge_start, bridge_end]
                    bridge_zero = [0.0, 0.0]
                    
                    self.ax_download.plot(bridge_ts, bridge_zero, color=color_down, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')
                    self.ax_upload.plot(bridge_ts, bridge_zero, color=color_up, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')
                
                # Process and interpolate this segment
                seg_ts, seg_up, seg_down = self._process_plot_segment(ts, up, down, enable_spline=ENABLE_SPLINE)
                
                # Plot
                self.ax_download.plot(seg_ts, seg_down, color=color_down, linewidth=1.5, zorder=10)
                self.ax_upload.plot(seg_ts, seg_up, color=color_up, linewidth=1.5, zorder=10)
                
                # Add Gradient (per segment)
                self._apply_gradient_fill(self.ax_download, np.array(seg_ts), seg_down, color_down, 'download')
                self._apply_gradient_fill(self.ax_upload, np.array(seg_ts), seg_up, color_up, 'upload')
                
                # Accrue for return (just raw or interpolated? detailed return allows tooltips to snap to curve)
                final_ts.extend(seg_ts)
                final_up.extend(seg_up)
                final_down.extend(seg_down)
                
                # Track for next iteration
                prev_seg_end = ts[-1]

            # === TRAILING BRIDGE: Bridge from last point to now ===
            if target_end_time is not None:
                last_ts = plot_datetimes[-1]
                gap_to_now = (target_end_time - last_ts).total_seconds()
                
                if gap_to_now > gap_threshold:
                    bridge_ts = [last_ts, target_end_time]
                    bridge_zero = [0.0, 0.0]
                    self.ax_download.plot(bridge_ts, bridge_zero, color=constants.graph.DOWNLOAD_LINE_COLOR, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')
                    self.ax_upload.plot(bridge_ts, bridge_zero, color=constants.graph.UPLOAD_LINE_COLOR, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')
                
        else:
            # FAST PATH: Single continuous line
            # Process and interpolate the whole chunk
            dense_ts, dense_up, dense_down = self._process_plot_segment(plot_datetimes, upload_mbps, download_mbps, enable_spline=ENABLE_SPLINE)
            
            final_ts, final_up, final_down = dense_ts, dense_up, dense_down
            
            if self.line_download is not None and self.line_download.axes is not None:
                try:
                    self.line_download.set_data(dense_ts, dense_down)
                    self.line_upload.set_data(dense_ts, dense_up)
                except Exception as e:
                    self.logger.debug(f"High-res update failed, rebuilding: {e}")
                    self.line_download, = self.ax_download.plot(dense_ts, dense_down, color=color_down, linewidth=1.5, zorder=10)
                    self.line_upload, = self.ax_upload.plot(dense_ts, dense_up, color=color_up, linewidth=1.5, zorder=10)
            else:
                self.line_download, = self.ax_download.plot(
                    dense_ts, dense_down, 
                    color=color_down, linewidth=1.5, zorder=10
                )
                self.line_upload, = self.ax_upload.plot(
                    dense_ts, dense_up, 
                    color=color_up, linewidth=1.5, zorder=10
                )
            
            # Apply premium gradient fills
            self._apply_gradient_fill(
                self.ax_download, np.array(dense_ts), dense_down,
                color_down, 'download'
            )
            self._apply_gradient_fill(
                self.ax_upload, np.array(dense_ts), dense_up,
                color_up, 'upload'
            )

            # === TRAILING BRIDGE (Fast Path): Bridge from last point to now ===
            if target_end_time is not None:
                last_ts = plot_datetimes[-1]
                gap_to_now = (target_end_time - last_ts).total_seconds()
                
                if gap_to_now > gap_threshold:
                    bridge_ts = [last_ts, target_end_time]
                    bridge_zero = [0.0, 0.0]
                    self.ax_download.plot(bridge_ts, bridge_zero, color=color_down, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')
                    self.ax_upload.plot(bridge_ts, bridge_zero, color=color_up, linewidth=1.5, zorder=9, alpha=0.5, linestyle='--')

        # Return the INTERPOLATED data so interactions snap to the smooth line
        return np.array(final_ts), np.array(final_up), np.array(final_down)

    def _process_plot_segment(self, ts_dates, upload_data, download_data, enable_spline: bool = True):
        """
        Process and interpolate a single plot segment.
        
        Extracted from nested function in _plot_high_res for unit testability.
        Applies monotone cubic interpolation if enabled and data allows.
        
        Args:
            ts_dates: Array of datetime objects
            upload_data: Array of upload speeds in Mbps
            download_data: Array of download speeds in Mbps
            enable_spline: Whether to enable interpolation
            
        Returns:
            Tuple of (interpolated_datetimes, interpolated_upload, interpolated_download) 
        """
        if not enable_spline or len(ts_dates) < 2:
            # Bypass interpolation, return raw data
            return ts_dates, upload_data, download_data
        
        try:
            # FLUID MOTION: Apply Monotone Cubic Spline (Vectorized)
            # We interpolate based on timestamp float values
            ts_floats = np.array([t.timestamp() for t in ts_dates])
            
            # Density 4 provides ample smoothness
            dense_ts_floats, dense_down = calculate_monotone_cubic_interpolation(ts_floats, download_data, density=RendererConstants.SPLINE_INTERPOLATION_DENSITY)
            _, dense_up = calculate_monotone_cubic_interpolation(ts_floats, upload_data, density=RendererConstants.SPLINE_INTERPOLATION_DENSITY)
            
            # Clip negative values
            dense_down = np.maximum(dense_down, 0)
            dense_up = np.maximum(dense_up, 0)
            
            # Convert back to datetimes for Matplotlib
            dense_ts_dt = [datetime.fromtimestamp(t) for t in dense_ts_floats]
            
            return dense_ts_dt, dense_up, dense_down
            
        except Exception as e:
            # If interpolation fails, return raw data as fallback
            self.logger.debug(f"Segment interpolation failed, using raw data: {e}")
            return ts_dates, upload_data, download_data



    def _configure_axes(self, start_time, end_time, period_key, timestamps, upload_mbps, download_mbps):
        """Sets limits and Formatters with sticky behavior to prevent jitter."""
        # Y-Axis Scaling (Sticky Logic with smart rounding)
        max_up = np.max(upload_mbps) if len(upload_mbps) > 0 else 0
        max_down = np.max(download_mbps) if len(download_mbps) > 0 else 0
        
        y_top_up = self._get_sticky_y_top(max_up, self._current_ylim_up)
        y_top_down = self._get_sticky_y_top(max_down, self._current_ylim_down)
        
        self._current_ylim_up = y_top_up
        self._current_ylim_down = y_top_down
        
        # X-Axis Limits
        # Ensure tight fit and consistent range extension
        if len(timestamps) > 0:
            if period_key == "TIMELINE_SESSION":
                # Fit tightly to actual data range for SESSION
                min_dt = datetime.fromtimestamp(timestamps.min())
                max_dt = datetime.fromtimestamp(timestamps.max())
                self.ax_upload.set_xlim(min_dt, max_dt)
                self.ax_download.set_xlim(min_dt, max_dt)
            elif start_time and end_time:
                # Use requested range (standardizes width for BOOT, 24H, etc.)
                self.ax_upload.set_xlim(start_time, end_time)
                self.ax_download.set_xlim(start_time, end_time)
            else:
                # Fallback: tight fit if no range requested
                min_dt = datetime.fromtimestamp(timestamps.min())
                max_dt = datetime.fromtimestamp(timestamps.max())
                self.ax_upload.set_xlim(min_dt, max_dt)
                self.ax_download.set_xlim(min_dt, max_dt)
        elif start_time and end_time:
             # Even if no data, show the requested range empty
             self.ax_upload.set_xlim(start_time, end_time)
             self.ax_download.set_xlim(start_time, end_time)

        # === Y-AXIS: Linear scale with smart tick placement ===
        # Only show significant tick marks (multiples that make sense for the range)
        self.ax_upload.set_yscale('linear')
        self.ax_download.set_yscale('linear')
        
        # Set smart integer ticks based on the Y-axis range
        self._set_smart_y_ticks(self.ax_upload, y_top_up)
        self._set_smart_y_ticks(self.ax_download, y_top_down)
        
        # Formatters for clean labels (no decimals for large ranges)
        self.ax_upload.yaxis.set_major_formatter(lambda x, pos: f"{int(x)}" if x >= 1 else f"{x:.1f}")
        self.ax_download.yaxis.set_major_formatter(lambda x, pos: f"{int(x)}" if x >= 1 else f"{x:.1f}")

        self.ax_upload.set_ylim(bottom=0, top=y_top_up)
        self.ax_download.set_ylim(bottom=0, top=y_top_down)

        # X-Axis Formatting
        self._configure_xaxis_format(period_key)

    def _set_smart_y_ticks(self, ax, y_max: float):
        """
        Sets intelligent Y-axis tick locations using Matplotlib's MaxNLocator.
        This provides clean, non-overlapping labels regardless of the data scale.
        """
        from matplotlib.ticker import MaxNLocator
        
        if y_max <= 0:
            ax.set_yticks([0])
            return
        
        # Use MaxNLocator for robust, nicely-spaced ticks without overlap
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5, steps=[1, 2, 2.5, 5, 10], min_n_ticks=3))


    def _get_nice_y_axis_top(self, max_speed: float) -> float:
        """
        Calculates a "nice" top limit with flat ~12% padding and logical step rounding.
        Prevents massive empty space jumps (e.g. snapping 1000 to 2000).
        """
        if max_speed <= constants.graph.MINIMUM_Y_AXIS_MBPS:
            return constants.graph.MINIMUM_Y_AXIS_MBPS
        
        # Add ~12% padding for visual breathing room
        padded = max_speed * 1.12
        
        # Logical rounding steps based on the value size
        if padded <= 10:
            step = 1
        elif padded <= 50:
            step = 5
        elif padded <= 100:
            step = 10
        elif padded <= 500:
            step = 50
        elif padded <= 1000:
            step = 100
        else:
            step = 250
            
        # Round up to the nearest multiple of the step
        return float(math.ceil(padded / step) * step)
    
    def _get_sticky_y_top(self, max_speed: float, current_top: float) -> float:
        """
        Calculates a top limit with sticky behavior.
        Only updates if we exceed current or drop significantly below it.
        Uses smart rounding to nice numbers.
        """
        min_limit = constants.graph.MINIMUM_Y_AXIS_MBPS
        
        # 1. If we exceed current, scale up immediately to nice number
        if max_speed > current_top:
            return self._get_nice_y_axis_top(max_speed)
            
        # 2. If we drop below 70% of current, scale down to nice number
        if max_speed < current_top * 0.7:
            suggested = self._get_nice_y_axis_top(max_speed)
            return max(suggested, min_limit)
            
        # 3. Otherwise, stay sticky
        return current_top

    def _configure_xaxis_format(self, period_key: str) -> None:
        """
        Intelligently configures the x-axis locator and formatter.
        """
        axis = self.ax_upload
        
        # Default for most views
        major_locator = mdates.AutoDateLocator(maxticks=8)
        major_formatter = mdates.DateFormatter('%H:%M') 

        # For extremely short views (e.g. freshly started Session), show seconds
        # This prevents repeating labels like "19:27, 19:27, 19:27"
        xlim = axis.get_xlim()
        if xlim[0] < xlim[1]:
            duration_days = xlim[1] - xlim[0]
            duration_sec = duration_days * 86400
            if duration_sec < 120: # Less than 2 minutes
                major_formatter = mdates.DateFormatter('%H:%M:%S')
        if period_key == "TIMELINE_WEEK":
            major_formatter = mdates.DateFormatter('%a %d')
        elif period_key == "TIMELINE_MONTH":
            major_formatter = mdates.DateFormatter('%b %d')
        elif period_key == "TIMELINE_ALL":
            major_formatter = mdates.DateFormatter('%Y-%m-%d')
        elif period_key == "TIMELINE_SYSTEM_UPTIME":
             # Uptime can be minutes or days; Concise is best here
             major_formatter = mdates.ConciseDateFormatter(major_locator)
        
        axis.xaxis.set_major_locator(major_locator)
        axis.xaxis.set_major_formatter(major_formatter)
        
        if "HOURS" in (period_key or ""):
            axis.xaxis.set_minor_locator(NullLocator())

    def update_data(self, plot_datetimes, upload_mbps, download_mbps, start_time, end_time):
        """
        Efficiently updates the graph data without clearing axes, if possible.
        Uses gradient fills for premium visual effect.
        """
        if not hasattr(self, 'line_download') or not self.line_download or self.line_download.axes is None:
            return False
                
        # Update X/Y data for lines
        self.line_download.set_data(plot_datetimes, download_mbps)
        self.line_upload.set_data(plot_datetimes, upload_mbps)
        
        # Update gradient fills
        self._apply_gradient_fill(
            self.ax_download, np.array(plot_datetimes), download_mbps,
            constants.graph.DOWNLOAD_LINE_COLOR, 'download'
        )
        self._apply_gradient_fill(
            self.ax_upload, np.array(plot_datetimes), upload_mbps,
            constants.graph.UPLOAD_LINE_COLOR, 'upload'
        )
        
        # Update Limits and Formatters (Using sticky logic)
        timestamps = np.array([dt.timestamp() for dt in plot_datetimes])
        self._configure_axes(start_time, end_time, "TIMELINE_SESSION", timestamps, upload_mbps, download_mbps)
        
        self.canvas.draw_idle()
        return True


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/request.py
# ═════════════════════════════════════════════════════════════════════════

"""
Data request objects for graph worker thread communication.

This module provides type-safe request objects that encapsulate parameters
for graph data processing. Using dataclasses instead of loose tuples provides:
- Type safety and IDE autocomplete
- Self-documenting code
- Easy extension for future parameters
- Better error messages on invalid requests
"""

from dataclasses import dataclass
from datetime import datetime
from typing import Optional


@dataclass
class DataRequest:
    """
    Encapsulates all parameters needed to request graph data processing.
    
    This replaces the loose tuple of (start, end, interface, is_session, sequence_id)
    with a typed, self-documenting object.
    
    Attributes:
        start_time: Start of the time range to fetch (None for current session)
        end_time: End of the time range to fetch
        interface_name: Specific interface to filter, or None for all interfaces
        is_session_view: True if viewing current session data (affects aggregation)
        sequence_id: Request ID for deduplicating stale responses
    
    Example:
        >>> request = DataRequest(
        ...     start_time=datetime(2026, 2, 15),
        ...     end_time=datetime(2026, 2, 18),
        ...     interface_name="Ethernet",
        ...     is_session_view=False,
        ...     sequence_id=5
        ... )
        >>> # Pass to worker
        >>> worker.process_data(request)
    """
    start_time: Optional[datetime]
    end_time: datetime
    interface_name: Optional[str]
    is_session_view: bool
    sequence_id: int
    stat_type: str = "network" # Added for hardware stats (e.g., 'cpu', 'gpu')
    
    def __post_init__(self):
        """Validate request parameters."""
        if not isinstance(self.end_time, datetime):
            raise TypeError(f"end_time must be datetime, got {type(self.end_time)}")
        
        if self.start_time is not None and not isinstance(self.start_time, datetime):
            raise TypeError(f"start_time must be datetime or None, got {type(self.start_time)}")
        
        if self.start_time is not None and self.start_time > self.end_time:
            raise ValueError(f"start_time ({self.start_time}) must be before end_time ({self.end_time})")
        
        if not isinstance(self.is_session_view, bool):
            raise TypeError(f"is_session_view must be bool, got {type(self.is_session_view)}")
        
        if not isinstance(self.sequence_id, int) or self.sequence_id < 0:
            raise ValueError(f"sequence_id must be non-negative int, got {self.sequence_id}")
        
        if self.interface_name is not None and not isinstance(self.interface_name, str):
            raise TypeError(f"interface_name must be str or None, got {type(self.interface_name)}")

        if not isinstance(self.stat_type, str):
            raise TypeError(f"stat_type must be str, got {type(self.stat_type)}")
    
    def __hash__(self):
        """Allow DataRequest to be used in sets/dicts if needed."""
        return hash((self.start_time, self.end_time, self.interface_name, self.is_session_view, self.sequence_id, self.stat_type))
    
    def __eq__(self, other):
        """Compare requests by their content."""
        if not isinstance(other, DataRequest):
            return False
        return (
            self.start_time == other.start_time
            and self.end_time == other.end_time
            and self.interface_name == other.interface_name
            and self.is_session_view == other.is_session_view
            and self.sequence_id == other.sequence_id
            and self.stat_type == other.stat_type
        )
    
    def __repr__(self):
        """Provide a clear representation for debugging."""
        return (
            f"DataRequest(sequence_id={self.sequence_id}, "
            f"start={self.start_time}, end={self.end_time}, "
            f"interface={self.interface_name}, session={self.is_session_view}, "
            f"stat_type={self.stat_type})"
        )


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/worker.py
# ═════════════════════════════════════════════════════════════════════════


from PyQt6.QtCore import QObject, pyqtSignal
import logging
import time
from typing import List, Tuple, Dict, Any
from typing import List, Tuple, Optional
from datetime import datetime
# [merged] from netspeedtray.views.graph.request import DataRequest

class GraphDataWorker(QObject):
    """
    Processes graph data in a background thread to keep the UI responsive.
    
    TODO: FUTURE OPTIMIZATION - Implement Matplotlib blitting for real-time updates.
    Blitting only redraws changed parts of the canvas, which can significantly
    reduce render time for live data updates. See: https://matplotlib.org/stable/users/explain/animations/blitting.html
    """
    # NOTE: Overview emits a dict payload (multi-dataset), while other tabs emit a list of tuples.
    # Using `object` avoids PyQt type coercion issues that can silently break live updates on Overview.
    data_ready = pyqtSignal(object, float, float, int) # history_data, total_up, total_down, sequence_id
    error = pyqtSignal(str)

    # Maximum data points to return (prevents excessive rendering time)
    MAX_DATA_POINTS = 2000

    @staticmethod
    def _preserve_global_peaks(data: List[Tuple[float, float, float]], sampled: List[Tuple[float, float, float]]) -> List[Tuple[float, float, float]]:
        """
        Ensures stride downsampling does not drop global upload/download peaks.
        """
        if not data or not sampled:
            return sampled

        peak_up = max(data, key=lambda point: float(point[1] or 0.0))
        peak_down = max(data, key=lambda point: float(point[2] or 0.0))

        sampled_set = set(sampled)
        if peak_up not in sampled_set:
            sampled.append(peak_up)
            sampled_set.add(peak_up)
        if peak_down not in sampled_set:
            sampled.append(peak_down)

        return sorted(sampled, key=lambda point: point[0])

    def __init__(self, widget_state):
        """
        Initializes the worker.
        
        Args:
            widget_state: A direct reference to the application's WidgetState object.
        """
        super().__init__()
        self.widget_state = widget_state
        self.logger = logging.getLogger(__name__)
        self._last_received_id = -1
        
        # Timeline data cache: {period_key: (data, total_up, total_down, timestamp)}
        # Cache expires after 30 seconds to ensure data freshness
        self._cache: Dict[str, tuple] = {}
        self._cache_ttl = 30.0  # seconds


    def process_data(self, request: DataRequest):
        """
        Processes speed history data in a background thread.
        
        Args:
            request: DataRequest object containing all parameters for data fetching
        """
        try:
            # Validate request
            if not isinstance(request, DataRequest):
                self.error.emit(f"Invalid request type: {type(request).__name__}. Expected DataRequest.")
                return
            
            # Check if this request is already obsolete
            if request.sequence_id < self._last_received_id:
                return
            self._last_received_id = request.sequence_id

            if not self.widget_state:
                self.error.emit("Data source (WidgetState) not available.")
                return

            if request.stat_type == "overview":
                # Multi-dataset fetch for Overview tab
                total_up = 0.0
                total_down = 0.0
                if request.is_session_view:
                    net_data = self.widget_state.get_aggregated_speed_history()
                    cpu_data = self.widget_state.cpu_history
                    gpu_data = self.widget_state.gpu_history
                    
                    start_ts = request.start_time.timestamp() if request.start_time else 0
                    end_ts = request.end_time.timestamp()
                    
                    filtered_net = [d for d in net_data if start_ts <= d.timestamp.timestamp() <= end_ts]
                    total_up = sum(float(d.upload or 0.0) for d in filtered_net)
                    total_down = sum(float(d.download or 0.0) for d in filtered_net)

                    history_data = {
                        "network": [(d.timestamp.timestamp(), d.upload, d.download) for d in filtered_net],
                        "cpu": [(d.timestamp.timestamp(), d.value, 0.0) for d in cpu_data if start_ts <= d.timestamp.timestamp() <= end_ts],
                        "gpu": [(d.timestamp.timestamp(), d.value, 0.0) for d in gpu_data if start_ts <= d.timestamp.timestamp() <= end_ts]
                    }
                else:
                    net_data = self.widget_state.get_speed_history(request.start_time, request.end_time, request.interface_name, return_raw=True)
                    cpu_data = self.widget_state.get_hardware_history("cpu", request.start_time, request.end_time)
                    gpu_data = self.widget_state.get_hardware_history("gpu", request.start_time, request.end_time)

                    # Totals for the selected interval (DB-backed views)
                    total_up, total_down = self.widget_state.get_total_bandwidth_for_period(
                        start_time=request.start_time,
                        end_time=request.end_time,
                        interface_name=request.interface_name
                    )
                    
                    history_data = {
                        "network": [(dt, up, dw) for dt, up, dw in net_data],
                        "cpu": [(dt, val, 0.0) for dt, val in cpu_data],
                        "gpu": [(dt, val, 0.0) for dt, val in gpu_data]
                    }
                # For Overview, we don't downsample here for simplicity, or handle per-key
                # We'll return early with this dict
                self.data_ready.emit(history_data, total_up, total_down, request.sequence_id)
                return

            total_up = 0.0
            total_down = 0.0

            if request.stat_type in ("cpu", "gpu"):
                if request.is_session_view:
                    # In-memory session data
                    aggregated_data = self.widget_state.cpu_history if request.stat_type == "cpu" else self.widget_state.gpu_history
                    start_ts = request.start_time.timestamp() if request.start_time else 0
                    end_ts = request.end_time.timestamp()
                    
                    history_data = []
                    for d in aggregated_data:
                        ts = d.timestamp.timestamp()
                        if ts < start_ts or ts > end_ts: continue
                        history_data.append((ts, d.value, 0.0)) # Hardware is single value, reuse second slot for convenience or pass 0
                else:
                    # Database data
                    raw_history = self.widget_state.get_hardware_history(request.stat_type, request.start_time, request.end_time)
                    history_data = [(dt, val, 0.0) for dt, val in raw_history]

            elif request.is_session_view:
                # OPTIMIZATION: Use the pre-calculated aggregated history from WidgetState.
                aggregated_data = self.widget_state.get_aggregated_speed_history()
                
                start_ts = request.start_time.timestamp() if request.start_time else 0
                end_ts = request.end_time.timestamp()

                total_up = 0.0
                total_down = 0.0
                processed_history = []
                for d in aggregated_data:
                    ts = float(d.timestamp.timestamp())
                    # Filter for zoom if applicable
                    if ts < start_ts or ts > end_ts:
                        continue

                    up = float(d.upload)
                    down = float(d.download)
                    processed_history.append((ts, up, down))
                    total_up += up
                    total_down += down
                
                history_data = processed_history
            else:
                # For all other timelines, get data from the database.
                history_data = self.widget_state.get_speed_history(
                    start_time=request.start_time,
                    end_time=request.end_time,
                    interface_name=request.interface_name,
                    return_raw=True
                )

                # Fetch totals from DB as well (DURING the worker thread to avoid UI freeze)
                total_up, total_down = self.widget_state.get_total_bandwidth_for_period(
                    start_time=request.start_time,
                    end_time=request.end_time,
                    interface_name=request.interface_name
                )

            # Smart Downsampling: Cap at MAX_DATA_POINTS for rendering performance
            if len(history_data) > self.MAX_DATA_POINTS:
                stride = len(history_data) // self.MAX_DATA_POINTS
                downsampled = history_data[::stride]
                if request.stat_type == "network":
                    history_data = self._preserve_global_peaks(history_data, downsampled)
                else:
                    history_data = downsampled

            if not history_data or len(history_data) < 2:
                self.data_ready.emit([], 0.0, 0.0, request.sequence_id)
                return

            # Pass the processed data and pre-calculated totals back to the UI.
            self.logger.debug(f"DataWorker emitting data. StatType: {request.stat_type}, IsSession: {request.is_session_view}, Items: {len(history_data) if not isinstance(history_data, dict) else {k: len(v) for k,v in history_data.items()}}")
            self.data_ready.emit(history_data, total_up, total_down, request.sequence_id)
        except Exception as e:
            logging.getLogger(__name__).error(f"Error in data worker: {e}", exc_info=True)
            self.error.emit(str(e))


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/config_handler.py
# ═════════════════════════════════════════════════════════════════════════


from PyQt6.QtCore import QObject, QTimer
import logging
import os
# [merged] from netspeedtray.views.graph.logic import GraphLogic

class GraphConfigHandler(QObject):
    """
    Handles configuration management, debounced saving, and database monitoring 
    for the Graph module.
    """
    
    def __init__(self, window):
        super().__init__(window)
        self.window = window
        self.logger = logging.getLogger(__name__)
        
        # Debounce timer for configuration saving
        self.config_debounce_timer = QTimer(self)
        self.config_debounce_timer.setSingleShot(True)
        self.config_debounce_timer.setInterval(500)
        self.config_debounce_timer.timeout.connect(self._process_pending_config_save)
        self.pending_config = {}
        
        # Database size monitoring
        self.db_size_update_timer = QTimer(self)
        self.db_size_update_timer.timeout.connect(self.update_db_size_display)

    def queue_config_update(self, settings_dict: dict):
        """Accumulates settings changes and triggers a debounced save."""
        self.pending_config.update(settings_dict)
        self.config_debounce_timer.start()

    def save_slider_value(self, config_key: str, value: int):
        """Directly saves a slider value to config without debouncing (if requested)."""
        if self.window._main_widget:
            self.window._main_widget.config[config_key] = value
            try:
                self.window._main_widget.config_manager.save(self.window._main_widget.config)
            except Exception as e:
                self.logger.error(f"Failed to save {config_key}: {e}")

    def _process_pending_config_save(self):
        """Processes the actual save call to the main widget."""
        if not self.pending_config: return
        try:
            if self.window._main_widget and hasattr(self.window._main_widget, 'handle_graph_settings_update'):
                self.window._main_widget.handle_graph_settings_update(self.pending_config)
                self.pending_config = {}
        except Exception as e:
            self.logger.error(f"Error in debounced config save: {e}", exc_info=True)

    def init_db_size_monitoring(self):
        """Starts the periodic database size check."""
        self.update_db_size_display()
        self.db_size_update_timer.start(300000) # 5 minutes

    def update_db_size_display(self):
        """ authoritative function to update the database size display in the UI. """
        try:
            db_path = None
            if hasattr(self.window._main_widget, "widget_state") and hasattr(self.window._main_widget.widget_state, "db_worker"):
                # Ensure db_path is actually a string path, not a widget object
                potential_path = self.window._main_widget.widget_state.db_worker.db_path
                if isinstance(potential_path, (str, os.PathLike)):
                    db_path = str(potential_path)
                else:
                    self.logger.warning(f"Invalid DB Path type found: {type(potential_path)}")
            
            db_size_mb = GraphLogic.get_db_size_mb(db_path)
            if hasattr(self.window, 'settings_widget') and self.window.settings_widget:
                # We update the 'Year' label or similar to show DB size if possible, 
                # or just pass it to the widget for formatting.
                if hasattr(self.window.settings_widget, 'update_db_size_text'):
                    self.window.settings_widget.update_db_size_text(db_size_mb)
                elif hasattr(self.window, '_update_keep_data_text'):
                    # Fallback to the method that handles retention text formatting
                    val = 3 # default index for 30 days
                    if hasattr(self.window.settings_widget, 'keep_data_slider'):
                        val = self.window.settings_widget.keep_data_slider.value()
                    self.window._update_keep_data_text(val)
        except Exception as e:
            self.logger.error(f"Error updating DB size display: {e}")


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/controls.py
# ═════════════════════════════════════════════════════════════════════════


from PyQt6.QtWidgets import (
    QWidget, QGridLayout, QLabel, QComboBox, 
    QPushButton, QHBoxLayout
)
from PyQt6.QtCore import Qt, pyqtSignal, QTimer

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import styles
# [merged] from netspeedtray.utils.components import Win11Slider, Win11Toggle


class TimelinePills(QWidget):
    """
    Segmented control for timeline selection.
    Replaces the slider with instant-access buttons (Fitts's Law optimization).
    """
    
    timeline_changed = pyqtSignal(str)  # Emits period key directly
    
    # 6-pill design: SESS, BOOT, 24H, WEEK, MONTH, ALL
    PERIODS = [
        ("SESS", "TIMELINE_SESSION"),
        ("BOOT", "TIMELINE_SYSTEM_UPTIME"),
        ("24H", "TIMELINE_24_HOURS"),
        ("WEEK", "TIMELINE_WEEK"),
        ("MONTH", "TIMELINE_MONTH"),
        ("ALL", "TIMELINE_ALL"),
    ]
    
    def __init__(self, initial_period_key: str = "TIMELINE_24_HOURS", parent=None):
        super().__init__(parent)
        self.setObjectName("timelinePills")
        
        layout = QHBoxLayout(self)
        layout.setSpacing(0)
        layout.setContentsMargins(0, 0, 0, 0)
        
        self._buttons = {}
        for i, (label, key) in enumerate(self.PERIODS):
            btn = QPushButton(label)
            btn.setCheckable(True)
            btn.setProperty("period_key", key)
            
            # Explicit object names for CSS targeting (Qt selectors like :first-child are unreliable)
            if i == 0:
                btn.setObjectName("pillFirst")
            elif i == len(self.PERIODS) - 1:
                btn.setObjectName("pillLast")
            else:
                btn.setObjectName("pillMid")
                
            btn.clicked.connect(self._on_pill_clicked)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setFixedHeight(28)
            
            # Add with stretch=1 to ensure all pills are equal width
            layout.addWidget(btn, 1)
            self._buttons[key] = btn

        
        # Apply styling
        self.setStyleSheet(styles.timeline_pills_style())
        
        # Set initial selection
        if initial_period_key in self._buttons:
            self._buttons[initial_period_key].setChecked(True)
        else:
            self._buttons["TIMELINE_24_HOURS"].setChecked(True)
    
    def _on_pill_clicked(self):
        sender = self.sender()
        key = sender.property("period_key")
        
        # Exclusive selection
        for btn in self._buttons.values():
            btn.setChecked(btn == sender)
        
        self.timeline_changed.emit(key)
    
    def set_period(self, period_key: str):
        """Programmatically set the active pill without emitting signal."""
        if period_key in self._buttons:
            for btn in self._buttons.values():
                is_target = (btn == self._buttons[period_key])
                btn.blockSignals(True)
                btn.setChecked(is_target)
                btn.blockSignals(False)
    
    def current_period_key(self) -> str:
        """Returns the currently selected period key."""
        for key, btn in self._buttons.items():
            if btn.isChecked():
                return key
        return "TIMELINE_24_HOURS"


class GraphSettingsPanel(QWidget):
    """
    The settings panel overlay for the Graph Window.
    Provides controls for History Period, Data Retention, Dark Mode, etc.
    """
    
    # Signals for changes
    interface_filter_changed = pyqtSignal(str)
    timeline_changed = pyqtSignal(str)        # NEW: Emits period key directly
    retention_changed = pyqtSignal(int)        # Released (Update Config)
    retention_changing = pyqtSignal(int)       # Dragging (Update Text)
    dark_mode_toggled = pyqtSignal(bool)
    live_update_toggled = pyqtSignal(bool)
    show_loading_toggled = pyqtSignal(bool)
    
    def __init__(self, parent=None, i18n=None, initial_state=None):
        super().__init__(parent)
        self.i18n = i18n
        self.initial_state = initial_state or {}
        
        # State placeholders
        self.interface_filter = None
        self.timeline_pills = None
        self.keep_data_slider = None
        self.dark_mode_toggle = None
        self.realtime_toggle = None
        self.show_loading_toggle = None
        
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setObjectName("settingsPanel")
        
        # Setup UI
        self._init_ui()
        self._connect_signals()

    def _init_ui(self):
        layout = QGridLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setVerticalSpacing(15)
        layout.setHorizontalSpacing(10)
        
        # Title
        title_text = getattr(self.i18n, 'GRAPH_SETTINGS_LABEL', 'Graph Settings')
        title_label = QLabel(title_text)
        title_label.setObjectName("settingsTitleLabel")
        layout.addWidget(title_label, 0, 0, 1, 2)
        
        # Controls Container
        controls_container = QWidget()
        controls_container.setObjectName("controlsContainer")
        group_layout = QGridLayout(controls_container)
        group_layout.setContentsMargins(12, 12, 12, 12)
        group_layout.setVerticalSpacing(10) # Reduced from 15 for better density
        group_layout.setHorizontalSpacing(10)

        
        current_row = 0

        # 1. Interface Filter
        interface_label = QLabel(getattr(self.i18n, 'INTERFACE_LABEL', 'Interface'))
        self.interface_filter = QComboBox()
        self.interface_filter.addItem(getattr(self.i18n, 'ALL_INTERFACES_AGGREGATED_LABEL', 'All Interfaces'), "all")
        group_layout.addWidget(interface_label, current_row, 0, 1, 2)
        current_row += 1
        group_layout.addWidget(self.interface_filter, current_row, 0, 1, 2)
        current_row += 1

        # 2. Timeline Pills (replaces History Period Slider)
        timeline_label = QLabel(getattr(self.i18n, 'HISTORY_PERIOD_LABEL_NO_VALUE', 'Timeline'))
        initial_period_key = self._get_initial_period_key()
        self.timeline_pills = TimelinePills(initial_period_key=initial_period_key)
        
        group_layout.addWidget(timeline_label, current_row, 0, 1, 2)
        current_row += 1
        group_layout.addWidget(self.timeline_pills, current_row, 0, 1, 2)
        current_row += 1

        # 3. Data Retention Slider
        self.retention_label = QLabel(getattr(self.i18n, 'DATA_RETENTION_LABEL_NO_VALUE', 'Data Retention'))
        
        retention_days = self.initial_state.get('retention_days', 30)
        retention_val = self._days_to_slider_value(retention_days)
        self.keep_data_slider = Win11Slider(value=retention_val, editable=False, auto_update_label=False)
        self.keep_data_slider.setMinimumWidth(280)
        
        if hasattr(self.keep_data_slider, 'slider'):
             self.keep_data_slider.slider.setMinimum(0)
             self.keep_data_slider.slider.setMaximum(len(constants.data.retention.DAYS_MAP) - 1)
             
        group_layout.addWidget(self.retention_label, current_row, 0, 1, 2)
        current_row += 1
        group_layout.addWidget(self.keep_data_slider, current_row, 0, 1, 2)
        current_row += 1

        # 4. Toggles
        # Dark Mode
        dm_label = QLabel(getattr(self.i18n, 'DARK_MODE_LABEL', 'Dark Mode'))
        is_dark = self.initial_state.get('is_dark_mode', True)
        self.dark_mode_toggle = Win11Toggle(initial_state=is_dark)
        group_layout.addWidget(dm_label, current_row, 0)
        group_layout.addWidget(self.dark_mode_toggle, current_row, 1, Qt.AlignmentFlag.AlignLeft)
        current_row += 1
        
        # Live Update
        lu_label = QLabel(getattr(self.i18n, 'LIVE_UPDATE_LABEL', 'Live Update'))
        is_live = self.initial_state.get('is_live_update_enabled', True)
        self.realtime_toggle = Win11Toggle(initial_state=is_live)
        group_layout.addWidget(lu_label, current_row, 0)
        group_layout.addWidget(self.realtime_toggle, current_row, 1, Qt.AlignmentFlag.AlignLeft)
        current_row += 1
        
        # Show Loading Status (Hidden for now)
        # ls_label = QLabel(getattr(self.i18n, 'SHOW_LOADING_LABEL', 'Show Status'))
        show_loading = self.initial_state.get('show_loading', True)
        self.show_loading_toggle = Win11Toggle(initial_state=show_loading)
        # group_layout.addWidget(ls_label, current_row, 0)
        # group_layout.addWidget(self.show_loading_toggle, current_row, 1, Qt.AlignmentFlag.AlignLeft)

        layout.addWidget(controls_container, 1, 0, 1, 2)
        layout.setRowStretch(2, 1)
        
        self.setStyleSheet(styles.graph_settings_panel_style())
        
        # NEW: Initialize text with size if available
        retention_size = self.initial_state.get('db_size_mb')
        self.update_retention_text(retention_days, retention_size)

    def update_retention_text(self, days, db_size_mb=None):
        """Updates the retention value in the slider's integrated label."""
        text = self.i18n.DAYS_TEMPLATE.format(days=days)
        # Only show DB size when 365 days (ALL) is selected as requested
        if days >= 365 and db_size_mb is not None:
             # Rounded to nearest MB
             rounded_mb = int(round(db_size_mb))
             text += f" ({rounded_mb} {self.i18n.MB_UNIT})"
        
        if hasattr(self, 'keep_data_slider'):
            self.keep_data_slider.setValueText(text)

    def update_db_size_text(self, size_mb):
        """Convenience to update just size, keeping current days."""
        days = 30
        if hasattr(self, 'keep_data_slider'):
            val = self.keep_data_slider.value()
            days = constants.data.retention.DAYS_MAP.get(val, 30)
        self.update_retention_text(days, size_mb)

    def _get_initial_period_key(self) -> str:
        """Get the initial period key from initial_state."""
        # Try to get from stored period key first
        stored_key = self.initial_state.get('history_period_key')
        if stored_key:
            return stored_key
        
        # Fall back to slider value -> key conversion
        slider_val = self.initial_state.get('history_period_value', 2)  # Default to 24H (index 2)
        return constants.data.history_period.PERIOD_MAP.get(slider_val, "TIMELINE_24_HOURS")

    def _connect_signals(self):
        # Interface Filter
        self.interface_filter.currentTextChanged.connect(self._on_interface_changed)
        
        # Timeline Pills
        self.timeline_pills.timeline_changed.connect(self._on_timeline_changed)
        
        # Data Retention Slider
        if hasattr(self.keep_data_slider, 'slider'):
             self.keep_data_slider.slider.valueChanged.connect(self._on_retention_slider_changed)
             self.keep_data_slider.slider.sliderReleased.connect(self._on_retention_released)

        # Toggles
        self.dark_mode_toggle.toggled.connect(self.dark_mode_toggled.emit)
        self.realtime_toggle.toggled.connect(self.live_update_toggled.emit)
        self.show_loading_toggle.toggled.connect(self.show_loading_toggled.emit)
    
    def _on_timeline_changed(self, period_key: str):
        """Handle timeline pill selection."""
        self.timeline_changed.emit(period_key)
        


    def _on_interface_changed(self, text):
        data = self.interface_filter.currentData()
        self.interface_filter_changed.emit(str(data))

    def _on_retention_slider_changed(self, val):
        days = constants.data.retention.DAYS_MAP.get(val, 30)
        self.retention_changing.emit(days)

    def _on_retention_released(self):
        val = self.keep_data_slider.value()
        days = constants.data.retention.DAYS_MAP.get(val, 30)
        self.retention_changed.emit(days)

    def populate_interfaces(self, distinct_interfaces):
        """Populates the interface filter with a list of strings."""
        self.interface_filter.blockSignals(True)
        current_data = self.interface_filter.currentData()
        self.interface_filter.clear()
        
        self.interface_filter.addItem(getattr(self.i18n, 'ALL_INTERFACES_AGGREGATED_LABEL', 'All Interfaces'), "all")
        
        if distinct_interfaces:
            for iface in sorted(distinct_interfaces):
                self.interface_filter.addItem(iface, iface)
        
        # Restore selection
        idx = self.interface_filter.findData(current_data)
        if idx != -1:
            self.interface_filter.setCurrentIndex(idx)
        
        self.interface_filter.blockSignals(False)

    def _days_to_slider_value(self, days):
        """Helper to find the slider index for a given number of days."""
        # constants.data.retention.DAYS_MAP is {index: days}
        # Invert it
        for idx, d in constants.data.retention.DAYS_MAP.items():
            if d == days:
                return idx
        return 3 # Default to 30 days (index 3 usually) if not found



# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/interaction.py
# ═════════════════════════════════════════════════════════════════════════

from datetime import datetime
import logging
import numpy as np
from PyQt6.QtCore import QObject, Qt, pyqtSignal
from PyQt6.QtWidgets import QLabel
from PyQt6.QtGui import QCursor
import matplotlib.dates as mdates
from matplotlib.widgets import SpanSelector

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import styles as style_utils
# [merged] from netspeedtray.constants import styles as style_constants


class GraphInteractionHandler(QObject):
    """
    Handles internal graph interactions: Mouse movement (crosshair/tooltip)
    and clicking (legend toggling).
    
    Phase 4 Upgrades:
    - Binary search for O(log n) point lookup
    - Focus dots (glowing cursor) that snap to data points
    - Blitting for 60 FPS mouse interactions
    
    Phase 5 Upgrades:
    - SpanSelector for brush zoom (drag to select time range)
    - Double-click to reset zoom
    """
    
    # Signal emitted when user zooms into a custom range
    zoom_range_selected = pyqtSignal(datetime, datetime)
    zoom_reset_requested = pyqtSignal()
    interaction_detected = pyqtSignal()
    
    def __init__(self, window):
        super().__init__(window)
        self.window = window
        self.logger = logging.getLogger(__name__)

        # Data Cache for efficient lookup
        self._graph_x_cache = None
        self._graph_data_ts_raw = None
        self._graph_data_ups = None
        self._graph_data_downs = None

        # UI Elements
        self.tooltip = None
        self.crosshair_v_download = None
        self.crosshair_v_upload = None
        self.crosshair_h_download = None
        self.crosshair_h_upload = None
        
        # Focus Dots (Phase 4: Glowing cursor)
        self.focus_dot_download_outer = None
        self.focus_dot_download_inner = None
        self.focus_dot_upload_outer = None
        self.focus_dot_upload_inner = None
        
        # Blitting (Phase 4: 60 FPS)
        self._blit_background = None
        self._dynamic_artists = []
        
        # Span Selector (Phase 5: Brush Zoom)
        self.span_selector = None
        self._is_dragging = False
        
        # Initialize
        self._init_ui_overlays()
        self._init_span_selector()
        self._connect_mpl_events()
        
        # Phase 6: Robust Mouse Exit Detection (Qt Layer)
        if hasattr(self.window, 'renderer') and self.window.renderer.canvas:
             self.window.renderer.canvas.installEventFilter(self)



    def _init_ui_overlays(self):
        """Create tooltip, crosshair lines, and focus dots."""
        if not hasattr(self.window, 'renderer') or not self.window.renderer.axes: return

        # CLEANUP: Destroy existing tooltip widget to prevent memory leak (zombie widgets)
        if self.tooltip:
            try:
                self.tooltip.deleteLater()
            except RuntimeError:
                pass # Already deleted
            self.tooltip = None

        # Reset references (Previous artists are removed by ax.clear() in renderer)
        self.crosshair_v_download = None
        self.crosshair_v_upload = None
        self.crosshair_h_download = None
        self.crosshair_h_upload = None
        self.focus_dot_download_outer = None
        self.focus_dot_download_inner = None
        self.focus_dot_upload_outer = None
        self.focus_dot_upload_inner = None
        self._dynamic_artists = []
        self._blit_background = None

        try:
            ax_down = self.window.renderer.ax_download
            ax_up = self.window.renderer.ax_upload
            
            # Crosshairs
            self.crosshair_v_download = ax_down.axvline(x=0, color=style_constants.GRID_COLOR_DARK, linewidth=0.8, linestyle='--', zorder=100, visible=False)
            self.crosshair_v_upload = ax_up.axvline(x=0, color=style_constants.GRID_COLOR_DARK, linewidth=0.8, linestyle='--', zorder=100, visible=False)
            self.crosshair_h_download = ax_down.axhline(y=0, color=style_constants.GRID_COLOR_DARK, linewidth=0.8, linestyle='--', zorder=100, visible=False)
            self.crosshair_h_upload = ax_up.axhline(y=0, color=style_constants.GRID_COLOR_DARK, linewidth=0.8, linestyle='--', zorder=100, visible=False)
            
            # Focus Dots - Download (outer glow + inner dot)
            self.focus_dot_download_outer = ax_down.plot(
                [], [], 'o',
                markersize=12,
                color=constants.graph.DOWNLOAD_LINE_COLOR,
                alpha=0.25,
                zorder=101,
                animated=True  # Required for blitting
            )[0]
            self.focus_dot_download_inner = ax_down.plot(
                [], [], 'o',
                markersize=6,
                color=constants.graph.DOWNLOAD_LINE_COLOR,
                alpha=1.0,
                zorder=102,
                animated=True
            )[0]
            
            # Focus Dots - Upload (outer glow + inner dot)
            self.focus_dot_upload_outer = ax_up.plot(
                [], [], 'o',
                markersize=12,
                color=constants.graph.UPLOAD_LINE_COLOR,
                alpha=0.25,
                zorder=101,
                animated=True
            )[0]
            self.focus_dot_upload_inner = ax_up.plot(
                [], [], 'o',
                markersize=6,
                color=constants.graph.UPLOAD_LINE_COLOR,
                alpha=1.0,
                zorder=102,
                animated=True
            )[0]
            
            # Collect dynamic artists for blitting
            self._dynamic_artists = [
                self.crosshair_v_download, self.crosshair_v_upload,
                self.crosshair_h_download, self.crosshair_h_upload,
                self.focus_dot_download_outer, self.focus_dot_download_inner,
                self.focus_dot_upload_outer, self.focus_dot_upload_inner
            ]
            
        except Exception as e:
            self.logger.error(f"Error creating interaction overlays: {e}")

        # Tooltip
        self.tooltip = QLabel(self.window)
        self.tooltip.setObjectName("graphTooltip")
        self.tooltip.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.tooltip.setVisible(False)
        self.tooltip.setStyleSheet(style_utils.graph_tooltip_style())

    def _init_span_selector(self):
        """Initialize the SpanSelector for brush zoom functionality."""
        if not hasattr(self.window, 'renderer') or not self.window.renderer.ax_download:
            return
        
        try:
            # Create SpanSelector on the download axis (spans both visually)
            self.span_selector = SpanSelector(
                self.window.renderer.ax_download,
                self._on_span_selected,
                'horizontal',
                useblit=True,
                props=dict(alpha=0.3, facecolor='#0078d4', edgecolor='#0078d4'),
                interactive=True,
                drag_from_anywhere=True,
                button=[1]  # Standard Left-click for zoom
            )
            self.logger.debug("SpanSelector initialized (Left-Click)")

        except Exception as e:
            self.logger.error(f"Could not initialize SpanSelector: {e}")
            self.span_selector = None

    def _on_span_selected(self, xmin: float, xmax: float):
        """
        Called when user completes a span selection (brush zoom).
        Converts matplotlib float dates to datetime and emits signal.
        """
        try:
            # ALWAYS CLEAR SELECTION: zero out extents immediately to remove blue box/lines
            self.clear_selection()
            
            # Minimum span threshold (prevent accidental micro-zooms)
            if abs(xmax - xmin) < 0.0001:  # ~10 seconds
                return
            
            # PHASE 5 UPGRADE: Use the internal data cache to get timestamps.
            # This is 100% robust against timezone/epoch issues because it uses
            # the same timestamps used to render the graph.
            start_ts = self._find_timestamp_for_mpl_x(xmin)
            end_ts = self._find_timestamp_for_mpl_x(xmax)
            
            # Convert to naive local datetimes for the UI logic
            start_dt = datetime.fromtimestamp(start_ts)
            end_dt = datetime.fromtimestamp(end_ts)
            
            # Emit signal for window to handle zoom
            self.zoom_range_selected.emit(start_dt, end_dt)
            
            # Invalidate blit background (graph will change)
            self._blit_background = None
            
        except Exception as e:
            self.logger.error(f"Error processing span selection: {e}")

    def clear_selection(self):
        """Clears the current span selection rectangle from the graph."""
        if self.span_selector:
            try:
                # Force-clear the internal extents so the rectangle has zero area
                self.span_selector.extents = (0, 0)
                
                # Toggle visibility to force artist removal
                self.span_selector.set_visible(False)
                self.span_selector.set_visible(True)
                
                if hasattr(self.window.renderer, 'canvas'):
                    self.window.renderer.canvas.draw_idle()
            except Exception as e:
                self.logger.error(f"Error clearing span selection: {e}")

    def _find_timestamp_for_mpl_x(self, x: float) -> float:
        """
        Calculates the Unix timestamp for a Matplotlib float date using linear interpolation
        against the cached plotted points.
        """
        if self._graph_x_cache is not None and len(self._graph_x_cache) >= 2:
            try:
                # Binary search for neighbors
                idx = np.searchsorted(self._graph_x_cache, x)
                
                # Boundary cases (extrapolate slightly)
                if idx == 0:
                    delta_t = self._graph_data_ts_raw[1] - self._graph_data_ts_raw[0]
                    delta_x = self._graph_x_cache[1] - self._graph_x_cache[0]
                    return float(self._graph_data_ts_raw[0] + (x - self._graph_x_cache[0]) * (delta_t / delta_x))
                
                if idx >= len(self._graph_x_cache):
                    n = len(self._graph_x_cache)
                    delta_t = self._graph_data_ts_raw[n-1] - self._graph_data_ts_raw[n-2]
                    delta_x = self._graph_x_cache[n-1] - self._graph_x_cache[n-2]
                    return float(self._graph_data_ts_raw[n-1] + (x - self._graph_x_cache[n-1]) * (delta_t / delta_x))
                
                # Linear Interpolation between points
                x0, x1 = self._graph_x_cache[idx-1], self._graph_x_cache[idx]
                t0, t1 = self._graph_data_ts_raw[idx-1], self._graph_data_ts_raw[idx]
                
                factor = (x - x0) / (x1 - x0)
                return float(t0 + factor * (t1 - t0))
            except Exception as e:
                self.logger.warning(f"Cache-based timestamp lookup failed: {e}")
        
        # Final Fallback to standard Matplotlib conversion
        # This handles the case where there is no data at all yet.
        dt_aware = mdates.num2date(x)
        # Stripping tzinfo and using .timestamp() reverses the local conversion in renderer.py
        return dt_aware.replace(tzinfo=None).timestamp()

    def _on_double_click(self, event):
        """Handle double-click to reset zoom."""
        if event.dblclick and event.inaxes:
            self.logger.debug("Double-click detected, resetting zoom")
            self.zoom_reset_requested.emit()
            self._blit_background = None
        
    def _on_press(self, event):
        """Handle mouse button press."""
        if event.button == 1:
            self._is_dragging = True
            self._drag_start_pos = (event.x, event.y)
            # Hide tooltip immediately when starting a drag/selection
            if self.tooltip:
                self.tooltip.setVisible(False)

    def _on_release(self, event):
        """Handle mouse button release."""
        if event.button == 1:
            self._is_dragging = False
            
            # Detect single click (distance < 5 pixels) for reset
            if hasattr(self, '_drag_start_pos') and event.inaxes:
                start_x, start_y = self._drag_start_pos
                dist = np.hypot(event.x - start_x, event.y - start_y)
                
                # If it's a click (not a drag) AND strictly reset behavior is desired
                if dist < 5:
                    self.logger.debug("Single click detected on graph, requesting zoom reset.")
                    self.zoom_reset_requested.emit()

    def _on_resize(self, event):
        """Handle canvas resize to invalidate blit background."""
        self._blit_background = None
        
    def _connect_mpl_events(self):
        """Connect matplotlib event handlers."""
        if not hasattr(self.window, 'renderer') or not self.window.renderer.canvas: return
        
        canvas = self.window.renderer.canvas
        canvas.mpl_connect('motion_notify_event', self._on_mouse_move)
        canvas.mpl_connect('axes_leave_event', self._on_mouse_leave)
        canvas.mpl_connect('pick_event', self._on_legend_pick)
        canvas.mpl_connect('button_press_event', self._on_double_click)
        canvas.mpl_connect('button_press_event', self._on_press)
        canvas.mpl_connect('button_release_event', self._on_release)
        canvas.mpl_connect('resize_event', self._on_resize)



    def update_data_cache(self, timestamps, upload_speeds, download_speeds, x_coords=None):
        """
        Updates the internal cache used for mouse interaction.
        Arguments are expected to be numpy arrays.
        x_coords: Optional pre-calculated MPL x-coordinates (float days).
                  If None, they will be calculated (legacy fallback).
        """
        if len(timestamps) > 0:
            if x_coords is not None and len(x_coords) == len(timestamps):
                # Use the exact coordinates from the renderer (Float days in Matplotlib epoch)
                self._graph_x_cache = x_coords
            else:
                # Optimized Fallback: Map epoch to MPL float days. 
                # This is now rarely used as Renderer always returns x_coords.
                # Modern Matplotlib epoch is 1970-01-01 (0.0).
                self._graph_x_cache = (timestamps / 86400.0)
        else:
            self._graph_x_cache = None

        # Keep raw cache values in BYTES/sec.
        # format_speed() expects bytes/sec and handles unit conversion itself.
        # Converting here would cause 8x inflation in tooltip values.
        self._graph_data_ups = np.asarray(upload_speeds, dtype=float)
        self._graph_data_downs = np.asarray(download_speeds, dtype=float)
        self._graph_data_ts_raw = timestamps
        
        # Invalidate blit background when data changes
        self._blit_background = None
        
        self.logger.debug(f"Interaction handler cache updated with {len(timestamps)} points.")

    def _find_nearest_point(self, mouse_x: float) -> int | None:
        """
        O(log n) lookup for nearest data point using binary search.
        Returns the index of the closest point, or None if no data.
        """
        if self._graph_x_cache is None or len(self._graph_x_cache) == 0:
            return None
        
        # Binary search for insertion point
        idx = np.searchsorted(self._graph_x_cache, mouse_x)
        
        # Handle edge cases
        if idx == 0:
            return 0
        if idx >= len(self._graph_x_cache):
            return len(self._graph_x_cache) - 1
        
        # Check neighbors for closest
        left_dist = abs(self._graph_x_cache[idx - 1] - mouse_x)
        right_dist = abs(self._graph_x_cache[idx] - mouse_x)
        
        return idx - 1 if left_dist < right_dist else idx

    def _capture_blit_background(self):
        """Capture the static background for blitting."""
        try:
            canvas = self.window.renderer.canvas
            # Hide dynamic artists before capturing
            for artist in self._dynamic_artists:
                if artist:
                    artist.set_visible(False)
            canvas.draw()
            self._blit_background = canvas.copy_from_bbox(canvas.figure.bbox)
        except Exception as e:
            self.logger.debug(f"Could not capture blit background: {e}")
            self._blit_background = None

    def _blit_update(self):
        """Efficient redraw using blitting - only redraws dynamic artists."""
        try:
            canvas = self.window.renderer.canvas
            
            if self._blit_background is None:
                # Fall back to regular draw if no background cached
                canvas.draw_idle()
                return
            
            # Restore static background
            canvas.restore_region(self._blit_background)
            
            # Redraw only dynamic artists
            for artist in self._dynamic_artists:
                if artist and artist.get_visible() and artist.axes:
                    artist.axes.draw_artist(artist)
            
            # Blit the result
            canvas.blit(canvas.figure.bbox)
            
        except Exception as e:
            # Fallback to regular draw
            self.logger.debug(f"Blit failed, falling back to draw_idle: {e}")
            self.window.renderer.canvas.draw_idle()

    def _on_mouse_move(self, event):
        """Handles mouse movement over the canvas to display a synchronized crosshair and tooltip."""
        # Fix: Hide overlays if mouse is outside the axes
        if not event.inaxes:
            self._on_mouse_leave(event)
            return

        # Signal that user is actively interacting (for window throttling)
        self.interaction_detected.emit()
        try:
            # If we are actively dragging (SpanSelector or panning), 
            # suppress the crosshair/tooltip to reduce visual noise.
            if self._is_dragging:
                self._on_mouse_leave(event) # Reuse hiding logic
                return

            if not event.inaxes:
                self._on_mouse_leave(event)
                return

            
            if not hasattr(self.window, 'renderer'): return
            self.window.renderer.canvas.setCursor(Qt.CursorShape.CrossCursor)

            if not hasattr(self, '_graph_data_ts_raw') or self._graph_data_ts_raw is None or len(self._graph_data_ts_raw) == 0:
                return

            mouse_timestamp = event.xdata
            if mouse_timestamp is None:
                return

            if self._graph_x_cache is None or len(self._graph_x_cache) == 0:
                return

            # Capture blit background on first move (lazy initialization)
            if self._blit_background is None:
                self._capture_blit_background()

            # Find closest point using binary search (O(log n))
            index = self._find_nearest_point(mouse_timestamp)
            if index is None:
                return
            
            raw_ts = self._graph_data_ts_raw[index]
            upload_bytes_sec = self._graph_data_ups[index]
            download_bytes_sec = self._graph_data_downs[index]
            
            timestamp_dt = datetime.fromtimestamp(raw_ts)
            timestamp_mpl = self._graph_x_cache[index]
            
            # Calculate Mbps for focus dots
            download_mbps = (download_bytes_sec * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR
            upload_mbps = (upload_bytes_sec * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR

            # Update Crosshairs (snap to data point X)
            for line in [self.crosshair_v_download, self.crosshair_v_upload]:
                if line:
                     line.set_xdata([timestamp_mpl, timestamp_mpl])
                     line.set_visible(True)

            if event.inaxes == self.window.renderer.ax_download:
                if self.crosshair_h_download:
                    self.crosshair_h_download.set_ydata([download_mbps, download_mbps])
                    self.crosshair_h_download.set_visible(True)
                if self.crosshair_h_upload: self.crosshair_h_upload.set_visible(False)
            elif event.inaxes == self.window.renderer.ax_upload:
                if self.crosshair_h_upload:
                    self.crosshair_h_upload.set_ydata([upload_mbps, upload_mbps])
                    self.crosshair_h_upload.set_visible(True)
                if self.crosshair_h_download: self.crosshair_h_download.set_visible(False)

            # Update Focus Dots (magnetic snapping to actual data points)
            if self.focus_dot_download_outer:
                self.focus_dot_download_outer.set_data([timestamp_mpl], [download_mbps])
                self.focus_dot_download_outer.set_visible(True)
            if self.focus_dot_download_inner:
                self.focus_dot_download_inner.set_data([timestamp_mpl], [download_mbps])
                self.focus_dot_download_inner.set_visible(True)
            if self.focus_dot_upload_outer:
                self.focus_dot_upload_outer.set_data([timestamp_mpl], [upload_mbps])
                self.focus_dot_upload_outer.set_visible(True)
            if self.focus_dot_upload_inner:
                self.focus_dot_upload_inner.set_data([timestamp_mpl], [upload_mbps])
                self.focus_dot_upload_inner.set_visible(True)

            # Tooltip Formatting
# [merged]             from netspeedtray.utils.helpers import format_speed, format_data_size
            unit_type = self.window.config.get("unit_type", "bits_decimal")
            decimal_places = self.window.config.get("decimal_places", 1)
            use_short_labels = bool(self.window.config.get("short_unit_labels", False))
            force_mega_unit = self.window.config.get("speed_display_mode", "auto") == "always_mbps"
            bw_precision = max(0, int(decimal_places))

            # Bandwidth display (left value): always byte-based units (MB/GB family).
            # Speed display (right value): follows user-selected unit settings.
            down_bw_value, down_bw_unit = format_data_size(download_bytes_sec, self.window.i18n, precision=bw_precision)
            up_bw_value, up_bw_unit = format_data_size(upload_bytes_sec, self.window.i18n, precision=bw_precision)
            down_bw_str = f"{down_bw_value:.{bw_precision}f} {down_bw_unit}" if bw_precision > 0 else f"{int(down_bw_value)} {down_bw_unit}"
            up_bw_str = f"{up_bw_value:.{bw_precision}f} {up_bw_unit}" if bw_precision > 0 else f"{int(up_bw_value)} {up_bw_unit}"

            up_speed_str = format_speed(
                upload_bytes_sec,
                self.window.i18n,
                force_mega_unit=force_mega_unit,
                unit_type=unit_type,
                decimal_places=decimal_places,
                short_labels=use_short_labels,
            )
            down_speed_str = format_speed(
                download_bytes_sec,
                self.window.i18n,
                force_mega_unit=force_mega_unit,
                unit_type=unit_type,
                decimal_places=decimal_places,
                short_labels=use_short_labels,
            )
            
            # Tooltip with 2 lines:
            # - left  value: bandwidth in MB/GB family
            # - right value: speed in selected user unit
            tooltip_text = (
                f'<div style="font-family: Segoe UI, sans-serif; font-size: 10px; font-weight: 400; line-height: 1.6;">'
                f'<div style="color: {constants.graph.DOWNLOAD_LINE_COLOR};">▼ {down_bw_str}  {down_speed_str}</div>'
                f'<div style="color: {constants.graph.UPLOAD_LINE_COLOR};">▲ {up_bw_str}  {up_speed_str}</div>'
                f'</div>'
            )
            self.tooltip.setText(tooltip_text)
            self.tooltip.adjustSize()
            
            mouse_pos = self.window.mapFromGlobal(QCursor.pos())
            tooltip_x = mouse_pos.x() + 15
            tooltip_y = mouse_pos.y() - self.tooltip.height() - 15

            if tooltip_x + self.tooltip.width() > self.window.width():
                tooltip_x = mouse_pos.x() - self.tooltip.width() - 15
            if tooltip_y < 0:
                tooltip_y = mouse_pos.y() + 15

            self.tooltip.move(tooltip_x, tooltip_y)
            self.tooltip.setVisible(True)
            self.tooltip.raise_()
            
            # Use blitting for 60 FPS performance
            self._blit_update()
            
        except Exception as e:
            self.logger.error(f"Error in _on_mouse_move: {e}", exc_info=True)

    def _on_mouse_leave(self, event):
        """Hides the crosshair, focus dots, and tooltip."""
        if hasattr(self.window, 'renderer') and self.window.renderer.canvas:
            self.window.renderer.canvas.setCursor(Qt.CursorShape.ArrowCursor)
        
        # Hide all dynamic artists
        for artist in self._dynamic_artists:
            if artist:
                artist.set_visible(False)
             
        if self.tooltip:
             self.tooltip.setVisible(False)
             
        if hasattr(self.window, 'renderer') and self.window.renderer.canvas:
            self._blit_update()

    def refresh_overlays(self):
        """
        Ensures crosshairs, tooltips, and span selector exist on the current axes.
        Called after axes are cleared/recreated.
        """
        # Re-initialize overlays (Matplotlib clears artists on ax.clear())
        # It's safer to recreate them than to try to re-attach detached artists.
        self._init_ui_overlays()
        
        # Re-initialize span selector (Phase 5)
        self._init_span_selector()
        
        # Invalidate blit background
        self._blit_background = None
        
        # Ensure tooltip is raised
        if self.tooltip:
            self.tooltip.raise_()


    def eventFilter(self, watched, event):
        """
        Qt Event Filter to robustly detect when mouse leaves the canvas widget.
        Matplotlib's 'axes_leave_event' can be flaky if mouse moves fast.
        """
        if self.window and hasattr(self.window, 'renderer') and watched == self.window.renderer.canvas:
             if event.type() == 11: # QEvent.Type.Leave (11)
                 self.logger.debug("Qt Leave Event detected on canvas - Hiding overlays")
                 self._on_mouse_leave(None) # Force hide
                 
        return super().eventFilter(watched, event)

    def _on_legend_pick(self, event):
        """Handles legend clicking."""
        legend = event.artist
        is_visible = legend.get_visible()
        legend.set_visible(not is_visible)
        
        # Toggle lines
        if hasattr(self.window, 'renderer'):
            for ax in self.window.renderer.axes:
                for line in ax.lines + ax.collections:
                    if line.get_label() == legend.get_label():
                        line.set_visible(not is_visible)
            
            # Invalidate background and redraw
            self._blit_background = None
            self.window.renderer.canvas.draw_idle()



# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/ui.py
# ═════════════════════════════════════════════════════════════════════════

"""
UI layout and component initialization for the Graph Window.
Separates visual construction from the main window controller.
"""

from PyQt6.QtCore import Qt, QPoint, QSize, QTimer
from PyQt6.QtWidgets import (
    QVBoxLayout, QWidget, QTabWidget, QHBoxLayout, 
    QLabel, QPushButton, QSizePolicy, QFrame, QGridLayout
)
from PyQt6.QtGui import QIcon, QPainter, QColor, QBrush, QPen
from typing import Tuple, Optional

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.constants import styles as style_constants
# [merged] from netspeedtray.utils import helpers, styles as style_utils


class StatusIndicatorWidget(QWidget):
    """
    A subtle, professional status indicator with a pulsing dot and small text.
    Uses paintEvent for the dot to avoid layout thrashing.
    """
    # State Definitions
    STATES = {
        "LIVE": {"color": "#4caf50", "i18n_key": "GRAPH_STATUS_LIVE", "fallback": "LIVE", "pulse": True},  # Green
        "COLLECTING": {"color": "#ff9800", "i18n_key": "GRAPH_STATUS_LOAD", "fallback": "LOAD", "pulse": True},  # Orange
        "NO_DATA": {"color": "#d32f2f", "i18n_key": "GRAPH_STATUS_NO_DATA", "fallback": "NO DATA", "pulse": False},  # Red
    }

    def __init__(self, parent=None, i18n=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self._i18n = i18n
        self._current_state = "COLLECTING"
        self._dot_color = QColor(self.STATES["COLLECTING"]["color"])
        self._anim_timer = QTimer(self)
        self._anim_timer.timeout.connect(self._update_animation)
        self._opacity = 1.0
        self._fading_out = True
        
        # Optimize size
        self.setFixedHeight(16)
        
        # Layout
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)
        
        # Spacer for the dot
        self._dot_spacer = QWidget()
        self._dot_spacer.setFixedSize(10, 16) 
        layout.addWidget(self._dot_spacer)
        
        # Text
        self._text_lbl = QLabel(self._get_state_text("COLLECTING"))
        self._text_lbl.setStyleSheet("""
            QLabel {
                color: #aaa;
                font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
                font-size: 9px;
                font-weight: 700;
                letter-spacing: 0.5px;
                background: transparent;
            }
        """)
        layout.addWidget(self._text_lbl)
        
        self.setStyleSheet("background: transparent;")

    def _get_state_text(self, state_name: str) -> str:
        cfg = self.STATES.get(state_name, {})
        key = cfg.get("i18n_key")
        fallback = cfg.get("fallback", state_name)
        if not key or self._i18n is None:
            return fallback
        try:
            return getattr(self._i18n, key)
        except Exception:
            return fallback

    def setStatus(self, state_name):
        """Sets the indicator state (LIVE, COLLECTING, NO_DATA)."""
        if state_name not in self.STATES:
            return
        
        self._current_state = state_name
        cfg = self.STATES[state_name]
        
        self._dot_color = QColor(cfg["color"])
        self._text_lbl.setText(self._get_state_text(state_name))
        
        if cfg["pulse"]:
            if not self._anim_timer.isActive():
                self._anim_timer.start(80)
        else:
            self._anim_timer.stop()
            self._opacity = 1.0
            self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        
        dot_x = 1
        dot_y = 4 
        
        c = QColor(self._dot_color)
        if self.STATES[self._current_state]["pulse"]:
            c.setAlphaF(self._opacity)
        
        painter.setBrush(QBrush(c))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawEllipse(dot_x, dot_y, 8, 8)

    def _update_animation(self):
        if self._fading_out:
            self._opacity -= 0.08
            if self._opacity <= 0.2:
                self._opacity = 0.2
                self._fading_out = False
        else:
            self._opacity += 0.08
            if self._opacity >= 1.0:
                self._opacity = 1.0
                self._fading_out = True
        self.update()

    def show(self):
        super().show()
        if self.STATES[self._current_state]["pulse"] and not self._anim_timer.isActive():
            self._anim_timer.start(80)
    
    def hide(self):
        super().hide()
        self._anim_timer.stop()

class OverviewMetricCard(QFrame):
    """
    A compact dashboard card used by the Overview tab.

    Includes a subtle left accent bar, a title, a primary value, and a secondary line.
    """
    def __init__(self, title: str, accent_color: str = "#4caf50", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("overviewMetricCard")
        self.setFrameShape(QFrame.Shape.StyledPanel)

        # Dark-mode friendly by default (GraphWindow is primarily dark themed today).
        self.setStyleSheet(f"""
            QFrame#overviewMetricCard {{
                background: rgba(32, 32, 32, 0.92);
                border: 1px solid rgba(255, 255, 255, 0.08);
                border-radius: 8px;
            }}
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(6)

        # Accent bar (separate widget to keep Qt styles simple / reliable).
        self._accent = QWidget(self)
        self._accent.setFixedWidth(4)
        self._accent.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)
        self._accent.setStyleSheet(f"background: {accent_color}; border-radius: 2px;")

        header_row = QHBoxLayout()
        header_row.setContentsMargins(0, 0, 0, 0)
        header_row.setSpacing(10)
        header_row.addWidget(self._accent, 0, Qt.AlignmentFlag.AlignTop)

        text_col = QVBoxLayout()
        text_col.setContentsMargins(0, 0, 0, 0)
        text_col.setSpacing(2)

        self.title_lbl = QLabel(title)
        self.title_lbl.setStyleSheet("""
            QLabel {
                color: rgba(220, 220, 220, 0.70);
                font-size: 10px;
                font-weight: 700;
                letter-spacing: 0.6px;
                font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            }
        """)

        self.value_lbl = QLabel("--")
        self.value_lbl.setStyleSheet("""
            QLabel {
                color: rgba(255, 255, 255, 0.95);
                font-size: 22px;
                font-weight: 700;
                font-family: 'Cascadia Mono', 'Consolas', 'SF Mono', monospace;
            }
        """)

        self.sub_lbl = QLabel("")
        self.sub_lbl.setStyleSheet("""
            QLabel {
                color: rgba(220, 220, 220, 0.60);
                font-size: 11px;
                font-weight: 500;
                font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
            }
        """)

        text_col.addWidget(self.title_lbl)
        text_col.addWidget(self.value_lbl)
        text_col.addWidget(self.sub_lbl)
        header_row.addLayout(text_col, 1)

        layout.addLayout(header_row)


class GraphWindowUI:
    """ Handles all UI layout and component initialization for GraphWindow. """
    
    def __init__(self, window: QWidget):
        self.window = window
        self.window.setMinimumSize(constants.graph.GRAPH_WIDGET_WIDTH, constants.graph.GRAPH_WIDGET_HEIGHT)
        self.logger = window.logger
        self.i18n = window.i18n
        
        # UI Elements
        self.main_layout = None
        self.tab_widget = None
        self.graph_widget = None
        self.graph_layout = None
        self.stats_bar = None
        self.hamburger_icon = None
        self.reset_zoom_btn = None
        self.zoom_hint_label = None
        self._graph_message_label = None
        
        # Stat Labels
        self.max_stat_val = None
        self.avg_stat_val = None
        self.total_stat_val = None
        self.overview_meta_label = None

    def setupUi(self):
        """Constructs the main layout and widgets."""
        # Root layout is now Horizontal to allow side-by-side panels
        self.main_layout = QHBoxLayout(self.window)
        self.main_layout.setContentsMargins(0, 0, 0, 0)
        self.main_layout.setSpacing(0)

        # Content Container (Holds the Graph/Tabs)
        self.content_container = QWidget()
        self.content_layout = QVBoxLayout(self.content_container)
        self.content_layout.setContentsMargins(0, 0, 0, 0)
        self.main_layout.addWidget(self.content_container, 1)

        # Tab widget (App Usage feature temporarily disabled)
        self.tab_widget = QTabWidget(self.content_container)
        self.content_layout.addWidget(self.tab_widget)

        # Sub-widgets for tabs
        self.overview_widget = QWidget()
        self.overview_layout = QVBoxLayout(self.overview_widget)
        self.overview_layout.setContentsMargins(15, 15, 15, 15)
        self.overview_layout.setSpacing(12)

        # Context line (range/interface/updated) - filled in by GraphWindow on updates.
        self.overview_meta_label = QLabel("")
        self.overview_meta_label.setObjectName("overviewMetaLabel")
        self.overview_meta_label.setStyleSheet("""
            QLabel#overviewMetaLabel {
                color: rgba(220, 220, 220, 0.55);
                font-size: 11px;
                font-weight: 500;
                font-family: 'Segoe UI Variable', 'Segoe UI', sans-serif;
                padding: 2px 2px 0px 2px;
            }
        """)
        self.overview_layout.addWidget(self.overview_meta_label)
        
        self.dashboard_grid = QGridLayout()
        self.dashboard_grid.setSpacing(12)
        self.dashboard_grid.setColumnStretch(0, 1)
        self.dashboard_grid.setColumnStretch(1, 1)
        self.overview_layout.addLayout(self.dashboard_grid)

        self.card_net_down = OverviewMetricCard(self.i18n.DOWNLOAD_LABEL, accent_color=constants.graph.DOWNLOAD_LINE_COLOR)
        self.card_net_up = OverviewMetricCard(self.i18n.UPLOAD_LABEL, accent_color=constants.graph.UPLOAD_LINE_COLOR)
        self.card_cpu_frame = OverviewMetricCard(self.i18n.ORDER_TYPE_CPU, accent_color=constants.graph.CPU_LINE_COLOR)
        self.card_gpu_frame = OverviewMetricCard(self.i18n.ORDER_TYPE_GPU, accent_color=constants.graph.GPU_LINE_COLOR)

        # For backward compatibility with existing update code in GraphWindow
        self.card_net_down_val = self.card_net_down.value_lbl
        self.card_net_up_val = self.card_net_up.value_lbl
        self.card_cpu_val = self.card_cpu_frame.value_lbl
        self.card_gpu_val = self.card_gpu_frame.value_lbl
        self.card_net_down_sub = self.card_net_down.sub_lbl
        self.card_net_up_sub = self.card_net_up.sub_lbl
        self.card_cpu_sub = self.card_cpu_frame.sub_lbl
        self.card_gpu_sub = self.card_gpu_frame.sub_lbl

        self.dashboard_grid.addWidget(self.card_net_down, 0, 0)
        self.dashboard_grid.addWidget(self.card_net_up, 0, 1)
        self.dashboard_grid.addWidget(self.card_cpu_frame, 1, 0)
        self.dashboard_grid.addWidget(self.card_gpu_frame, 1, 1)
        
        # Plot area: the shared Matplotlib canvas is reparented here when Overview is active.
        self.overview_plot_container = QWidget()
        self.overview_plot_container.setObjectName("overviewPlotContainer")
        self.overview_plot_container.setStyleSheet("""
            QWidget#overviewPlotContainer {
                background: rgba(20, 20, 20, 0.35);
                border: 1px solid rgba(255, 255, 255, 0.06);
                border-radius: 10px;
            }
        """)
        self.overview_plot_layout = QVBoxLayout(self.overview_plot_container)
        self.overview_plot_layout.setContentsMargins(10, 8, 10, 8)
        self.overview_plot_layout.setSpacing(0)
        self.overview_layout.addWidget(self.overview_plot_container, 1)

        self.tab_widget.addTab(self.overview_widget, getattr(self.i18n, "OVERVIEW_TAB_LABEL", "Overview"))

        self.graph_widget = QWidget()
        self.graph_layout = QVBoxLayout(self.graph_widget)
        self.graph_layout.setContentsMargins(15, 15, 15, 15)
        self.graph_layout.setSpacing(12)

        self.graph_plot_container = QWidget()
        self.graph_plot_container.setObjectName("graphPlotContainer")
        self.graph_plot_container.setStyleSheet(self.overview_plot_container.styleSheet())
        self.graph_plot_layout = QVBoxLayout(self.graph_plot_container)
        self.graph_plot_layout.setContentsMargins(10, 8, 10, 8)
        self.graph_plot_layout.setSpacing(0)
        self.graph_layout.addWidget(self.graph_plot_container, 1)

        self.tab_widget.addTab(self.graph_widget, self.i18n.SPEED_GRAPH_TAB_LABEL)
        
        # CPU tab
        self.cpu_widget = QWidget()
        self.cpu_layout = QVBoxLayout(self.cpu_widget)
        self.cpu_layout.setContentsMargins(15, 15, 15, 15)
        self.cpu_layout.setSpacing(12)

        self.cpu_plot_container = QWidget()
        self.cpu_plot_container.setObjectName("cpuPlotContainer")
        self.cpu_plot_container.setStyleSheet(self.overview_plot_container.styleSheet())
        self.cpu_plot_layout = QVBoxLayout(self.cpu_plot_container)
        self.cpu_plot_layout.setContentsMargins(10, 8, 10, 8)
        self.cpu_plot_layout.setSpacing(0)
        self.cpu_layout.addWidget(self.cpu_plot_container, 1)

        self.tab_widget.addTab(self.cpu_widget, self.i18n.ORDER_TYPE_CPU)
        
        # GPU tab
        self.gpu_widget = QWidget()
        self.gpu_layout = QVBoxLayout(self.gpu_widget)
        self.gpu_layout.setContentsMargins(15, 15, 15, 15)
        self.gpu_layout.setSpacing(12)

        self.gpu_plot_container = QWidget()
        self.gpu_plot_container.setObjectName("gpuPlotContainer")
        self.gpu_plot_container.setStyleSheet(self.overview_plot_container.styleSheet())
        self.gpu_plot_layout = QVBoxLayout(self.gpu_plot_container)
        self.gpu_plot_layout.setContentsMargins(10, 8, 10, 8)
        self.gpu_plot_layout.setSpacing(0)
        self.gpu_layout.addWidget(self.gpu_plot_container, 1)

        self.tab_widget.addTab(self.gpu_widget, self.i18n.ORDER_TYPE_GPU)
        
        # Ensure tab bar is visible
        self.tab_widget.tabBar().setVisible(True)

    def add_settings_panel(self, settings_widget: QWidget):
        """Adds the settings widget to the side of the main content."""
        self.main_layout.addWidget(settings_widget, 0)

    def init_overlay_elements(self):
        """ Initialize info header (Stats + Controls) using a proper Layout. """
        try:
            # Container for the top bar
            self.header_widget = QWidget()
            self.header_widget.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            self.header_widget.setStyleSheet("background: transparent;")
            
            # Use HBox layout to manage positioning automatically
            header_layout = QHBoxLayout(self.header_widget)
            header_layout.setContentsMargins(0, 0, 10, 0)
            header_layout.setSpacing(12)
            
            # 1. Stats Bar
            self.stats_bar = QWidget()
            self.stats_bar.setObjectName("statsBar")
            self.stats_bar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            self.stats_bar.setStyleSheet(style_utils.graph_stats_bar_style())
            
            stats_layout = QHBoxLayout(self.stats_bar)
            stats_layout.setContentsMargins(12, 6, 12, 6)
            stats_layout.setSpacing(24)

            self.max_stat_title, self.max_stat_val = self._create_stat_card(stats_layout, self.i18n.STAT_MAX_SPEED)
            self.avg_stat_title, self.avg_stat_val = self._create_stat_card(stats_layout, self.i18n.STAT_AVG_SPEED)
            self.total_stat_title, self.total_stat_val = self._create_stat_card(stats_layout, self.i18n.STAT_TOTAL_DATA)
            
            # 2. Loading Indicator (Pulse Widget) - NOW INSIDE STATS BAR
            stats_layout.addStretch() 
            self.loading_indicator = StatusIndicatorWidget(self.stats_bar, i18n=self.i18n)
            stats_layout.addWidget(self.loading_indicator) 
            
            header_layout.addWidget(self.stats_bar, 1)

            # 3. Reset View Button
            self.reset_zoom_btn = QPushButton(f"⟲ {self.i18n.BUTTON_RESET_VIEW}", self.header_widget)
            self.reset_zoom_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            self.reset_zoom_btn.setStyleSheet("""
                QPushButton {
                    background: rgba(0, 120, 212, 0.9);
                    color: white;
                    border-radius: 4px;
                    padding: 6px 12px;
                    font-size: 11px;
                    font-weight: 500;
                    border: none;
                }
                QPushButton:hover { background: rgba(0, 120, 212, 1.0); }
                QPushButton:pressed { background: rgba(0, 100, 180, 1.0); }
            """)
            self.reset_zoom_btn.hide()
            header_layout.addWidget(self.reset_zoom_btn, 0, Qt.AlignmentFlag.AlignVCenter)

            # 4. Hamburger Menu
            hamburger_size = getattr(constants.graph, 'HAMBURGER_ICON_SIZE', 24)
            self.hamburger_icon = QPushButton(self.header_widget)
            self.hamburger_icon.setFixedSize(hamburger_size, hamburger_size)
            self.hamburger_icon.setCursor(Qt.CursorShape.PointingHandCursor)
            self.hamburger_icon.setText("☰")
            font = self.hamburger_icon.font()
            font.setPointSize(14)
            self.hamburger_icon.setFont(font)
            self.hamburger_icon.setStyleSheet(style_utils.graph_overlay_style())
            
            header_layout.addWidget(self.hamburger_icon, 0, Qt.AlignmentFlag.AlignVCenter)

            # Add header to the main VBox layout
            self.graph_layout.addWidget(self.header_widget)
            
            # 5. Message Overlay (Legacy Large Overlay)
            self._graph_message_label = QLabel(self.graph_widget)
            self._graph_message_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self._graph_message_label.setStyleSheet("""
                QLabel {
                    color: #aaa;
                    background: rgba(45, 45, 45, 180);
                    border-radius: 8px;
                    padding: 20px 40px;
                    font-size: 15px;
                    font-weight: 500;
                }
            """)
            self._graph_message_label.hide()
            
            # 6. Zoom Hint Label
            self.zoom_hint_label = QLabel(self.i18n.ZOOM_HINT, self.graph_widget)
            self.zoom_hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            try:
                self.zoom_hint_label.setStyleSheet(style_utils.zoom_hint_style())
            except AttributeError:
                self.zoom_hint_label.setStyleSheet("QLabel { background: rgba(0,0,0,0.6); color: white; border-radius: 12px; padding: 4px 12px; }")
            self.zoom_hint_label.hide()

        except Exception as e:
            self.logger.error(f"Error initializing overlay elements: {e}", exc_info=True)

    def _create_stat_card(self, parent_layout: QHBoxLayout, title_text: str) -> Tuple[QLabel, QLabel]:
        """ Internal helper to create a stat card. """
        card = QWidget()
        card.setStyleSheet(style_utils.graph_stats_card_style())
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(0, 0, 0, 0)
        card_layout.setSpacing(1)

        title_lbl = QLabel(title_text)
        title_lbl.setStyleSheet(style_utils.graph_stats_title_style())
        
        value_lbl = QLabel("--")
        value_lbl.setStyleSheet(style_utils.graph_stats_value_style())
        
        card_layout.addWidget(title_lbl)
        card_layout.addWidget(value_lbl)
        parent_layout.addWidget(card)
        return title_lbl, value_lbl

    def reposition_overlay_elements(self):
        """Reposition overlays based on window/widget size."""
        if not all([self.tab_widget, self.hamburger_icon, self.stats_bar]):
            return

        try:
            if self.tab_widget.currentWidget() == self.graph_widget:
                # Header items are layout managed now. 
                # Manage absolute overlays only.

                # Message Overlay (Center of graph)
                if self._graph_message_label.isVisible():
                    # Center in the remaining space (approx graph widget size)
                    msg_x = (self.graph_widget.width() - self._graph_message_label.width()) // 2
                    msg_y = (self.graph_widget.height() - self._graph_message_label.height()) // 2
                    self._graph_message_label.move(msg_x, msg_y)
                    self._graph_message_label.raise_()
                
                # Zoom Hint (Bottom Center typically, or top center)
                if self.zoom_hint_label.isVisible():
                     hint_x = (self.graph_widget.width() - self.zoom_hint_label.width()) // 2
                     hint_y = 60 # Below header
                     self.zoom_hint_label.move(hint_x, hint_y)
                     self.zoom_hint_label.raise_()
                    
        except Exception as e:
            self.logger.error(f"Error repositioning overlay elements: {e}", exc_info=True)

    def show_graph_message(self, message: str, is_error: bool = True):
        """Displays a message overlay (errors) or updates the compact status indicator (non-errors)."""
        if not is_error:
            self.set_status(message)
            if self._graph_message_label.isVisible():
                self._graph_message_label.hide()
            return

        # Legacy/Error behavior (Large Overlay)
        self._graph_message_label.setText(message)
        self.loading_indicator.hide() 
        
        # Style adjustment for error vs info
        color = "#ff4d4d" if is_error else "#aaa"
        bg = "rgba(60, 30, 30, 200)" if is_error else "rgba(45, 45, 45, 180)"
        
        self._graph_message_label.setStyleSheet(f"""
            QLabel {{
                color: {color};
                background: {bg};
                border-radius: 8px;
                padding: 20px 40px;
                font-size: 15px;
                font-weight: 500;
            }}
        """)
        
        self._graph_message_label.adjustSize()
        self.reposition_overlay_elements()
        self._graph_message_label.show()
        self._graph_message_label.raise_()

    def set_status(self, state_or_message: str) -> None:
        """
        Sets the compact status indicator state.

        Callers should prefer passing explicit state names: LIVE, COLLECTING, NO_DATA.
        For backwards-compatibility, we also map known localized messages.
        """
        if not hasattr(self, "loading_indicator") or self.loading_indicator is None:
            return

        normalized = (state_or_message or "").strip()
        state = None

        if normalized in StatusIndicatorWidget.STATES:
            state = normalized
        else:
            # Map localized messages (do not rely on English substring parsing).
            try:
                if normalized == self.i18n.NO_DATA_MESSAGE:
                    state = "NO_DATA"
                elif normalized == self.i18n.COLLECTING_DATA_MESSAGE:
                    state = "COLLECTING"
            except Exception:
                state = None

        if state is None:
            state = "LIVE"

        self.loading_indicator.setStatus(state)
        self.loading_indicator.show()

    def hide_graph_message(self):
        """Hides the large message overlay (status indicator remains available)."""
        self._graph_message_label.hide()

    def show_graph_error(self, message: str):
        """A convenience wrapper to display an error message on the graph."""
        self.show_graph_message(message, is_error=True)

    def show_zoom_hint(self):
        """Shows a temporary hint label when zooming."""
        self.zoom_hint_label.show()
        self.zoom_hint_label.raise_()
        # Auto-hide after 3 seconds
        QTimer.singleShot(3000, self.zoom_hint_label.hide)

    def get_settings_panel_geometry(self, panel_width: int = 320) -> Tuple[QPoint, QSize, int]:
        """
        Calculates position for settings panel.
        Now purely anchors to the right side of the window, regardless of content.
        Does NOT try to push the window wider.
        """
        # Always anchor to the right edge of the graph layout
        # Overlap the content (the user wanted it to behave like a drawer/overlay)
        
        # Calculate available height below header
        header_height = self.header_widget.height() if hasattr(self, 'header_widget') else 60
        panel_y = header_height
        panel_height = self.graph_widget.height() - panel_y
        
        # Align to right edge
        win_width = self.window.width()
        panel_x = win_width - panel_width - 10 # 10px padding from right edge
        
        # Ensure it doesn't go off-screen to the left if window is tiny
        if panel_x < 0:
            panel_x = 0
            panel_width = win_width # Full width if window is smaller than panel

        # Returning (pos, size, req_width)
        # req_width is just current width now, we never want to expand.
        return QPoint(panel_x, panel_y), QSize(panel_width, panel_height), self.window.width()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/coordinator.py
# ═════════════════════════════════════════════════════════════════════════


from PyQt6.QtCore import QObject, QTimer, Qt
from datetime import datetime
import logging
# [merged] from netspeedtray import constants
# [merged] from netspeedtray.views.graph.logic import GraphLogic

class GraphCoordinator(QObject):
    """
    Coordinates high-level events (Timeline changes, Zooming, Updates) 
    between the UI, Worker, and Renderer.
    """
    
    def __init__(self, window):
        super().__init__(window)
        self.window = window
        self.logger = logging.getLogger(__name__)
        
        # Debounce timer for graph data updates
        self.update_debounce_timer = QTimer(self)
        self.update_debounce_timer.setSingleShot(True)
        self.update_debounce_timer.setInterval(150)
        self.update_debounce_timer.timeout.connect(self._execute_debounced_update)
        self._pending_show_loading = True
        
        # Real-time periodic update timer
        self.realtime_timer = QTimer(self)
        self.realtime_timer.setInterval(constants.graph.REALTIME_UPDATE_INTERVAL_MS)
        self.realtime_timer.timeout.connect(self.trigger_refresh)
        
        # Internal State
        self.is_custom_zoom_active = False
        self.custom_zoom_start = None
        self.custom_zoom_end = None

    def handle_timeline_change(self, period_key: str):
        """Processes a change in the timeline pills."""
        self.logger.debug(f"Coordinator: Handling timeline change to {period_key}")
        
        # 1. Update window state (mapping key to legacy index for config compatibility)
        period_index = 2 
        for idx, key in constants.data.history_period.PERIOD_MAP.items():
            if key == period_key:
                period_index = idx
                break
        self.window._history_period_value = period_index
        
        # 2. Clear zoom
        self.reset_zoom_state(trigger_update=False)
        
        # 3. Reset Y-axis limits and clear graph (prevents "compressed" appearance)
        if hasattr(self.window, 'renderer') and self.window.renderer:
            self.window.renderer.reset_ylim()
            # Clear old data to prevent stale visuals while new data loads
            self.window.renderer.clear_plot()
        
        # 4. Show loading indicator for non-session views
        if period_key != "TIMELINE_SESSION" and hasattr(self.window, 'ui'):
            self.window.ui.set_status("COLLECTING")
        
        # 5. Queue update
        self._pending_show_loading = (period_key != "TIMELINE_SESSION")
        self.update_debounce_timer.start()
        
        # 4. Notify config handler
        if hasattr(self.window, 'config_handler'):
            self.window.config_handler.queue_config_update({'history_period_slider_value': period_index})

    def handle_zoom_selection(self, start_dt: datetime, end_dt: datetime):
        """Processes a custom zoom range selection."""
        self.is_custom_zoom_active = True
        self.custom_zoom_start = start_dt
        self.custom_zoom_end = end_dt
        
        # Update UI overlays
        self.window.ui.reset_zoom_btn.show()
        self.window.ui.show_zoom_hint()
        self.window.ui.reposition_overlay_elements()
        
        # Trigger immediate update
        self.trigger_refresh(use_custom_range=True)

    def reset_zoom_state(self, trigger_update: bool = True):
        """Clears custom zoom and returns to timeline view."""
        self.is_custom_zoom_active = False
        self.custom_zoom_start = None
        self.custom_zoom_end = None
        
        if hasattr(self.window, 'interaction'):
            self.window.interaction.clear_selection()
            
        self.window.ui.reset_zoom_btn.hide()
        
        if trigger_update:
            self.trigger_refresh(show_loading=False)

    def trigger_refresh(self, show_loading: bool = True, use_custom_range: bool = False):
        """authoritative entry point for triggering a graph data refresh."""
        if use_custom_range and self.is_custom_zoom_active:
             self.window.update_graph_range(self.custom_zoom_start, self.custom_zoom_end)
        else:
             self.window.update_graph(show_loading=show_loading)

    def start_realtime(self):
        """Starts periodic updates if enabled."""
        if self.window._is_live_update_enabled:
            self.realtime_timer.start()

    def stop_realtime(self):
        """Stops periodic updates."""
        self.realtime_timer.stop()

    def pause_realtime(self):
        """Temporarily pauses updates (e.g. during UI interaction)."""
        self.stop_realtime()

    def resume_realtime(self):
        """Resumes periodic updates if still enabled."""
        self.start_realtime()

    def _execute_debounced_update(self):
        """Callback for the debounce timer."""
        self.trigger_refresh(show_loading=self._pending_show_loading)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/graph/window.py
# ═════════════════════════════════════════════════════════════════════════

import logging
import warnings
from datetime import datetime
from typing import Tuple, Optional, Any, List, Dict

# Suppress Matplotlib AutoDateLocator interval warnings globally
warnings.filterwarnings("ignore", "AutoDateLocator was unable to pick an appropriate interval")
warnings.filterwarnings("ignore", "Tight layout not applied")

# Configure matplotlib's backend BEFORE any matplotlib submodule import below.
# Used to live in monitor.py but was moved here so matplotlib only loads the
# first time the user opens the graph window — saves ~30-50 MB RSS at idle
# for users who never open the graph. Order matters: matplotlib.use() must
# precede the `from matplotlib.backends...` line that follows.
import matplotlib
matplotlib.use('QtAgg')
matplotlib.interactive(False)

# --- Third-Party Imports ---
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
import matplotlib.dates as mdates
import numpy as np

# --- PyQt6 Imports ---
from PyQt6.QtCore import Qt, pyqtSignal, QTimer, QEvent, QThread
from PyQt6.QtGui import QIcon, QResizeEvent, QShowEvent, QCloseEvent
from PyQt6.QtWidgets import (
    QApplication, QMessageBox, QWidget, QDialog
)

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import helpers, styles as style_utils
# [merged] from netspeedtray.core.position_manager import ScreenUtils

# Modular Graph Components
# [merged] from netspeedtray.views.graph.interaction import GraphInteractionHandler
# [merged] from netspeedtray.views.graph.renderer import GraphRenderer
# [merged] from netspeedtray.views.graph.worker import GraphDataWorker
# [merged] from netspeedtray.views.graph.ui import GraphWindowUI
# [merged] from netspeedtray.views.graph.logic import GraphLogic
# [merged] from netspeedtray.views.graph.controls import GraphSettingsPanel
# [merged] from netspeedtray.views.graph.config_handler import GraphConfigHandler
# [merged] from netspeedtray.views.graph.coordinator import GraphCoordinator
# [merged] from netspeedtray.views.graph.request import DataRequest

class GraphWindow(QWidget):
    """
    A lean controller for the Graph Window.
    Delegates logic to specialized handlers.
    """
    request_data_processing = pyqtSignal(DataRequest)
    window_closed = pyqtSignal()

    def __init__(self, main_widget, parent=None, logger=None, i18n=None, session_start_time: Optional[datetime] = None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        
        self.logger = logger or logging.getLogger(__name__)
        self._main_widget = main_widget
        self.i18n = i18n
        self.session_start_time = session_start_time or datetime.now()
        
        # State
        self._is_closing = False
        self._initial_load_done = False
        self._is_dark_mode = self.config.get("dark_mode", True)
        self._is_live_update_enabled = self.config.get("live_update", True)
        self._history_period_value = self.config.get('history_period_slider_value', 2)
        self._current_request_id = 0
        self._last_processed_id = -1
        self.interface_filter = None
        self._show_loading_status = self.config.get("show_loading", False)
        self._settings_panel_base_width = 0  # Will be set at initialization
        
        # Handlers
        self.ui = GraphWindowUI(self)
        self.ui.setupUi()
        self.ui.init_overlay_elements()
        self.renderer = GraphRenderer(self.ui.graph_widget, self.i18n, self.logger)
        self.interaction = GraphInteractionHandler(self)
        self.config_handler = GraphConfigHandler(self)
        self.coordinator = GraphCoordinator(self)
        
        # Connections
        self.interaction.zoom_range_selected.connect(self.coordinator.handle_zoom_selection)
        self.interaction.zoom_reset_requested.connect(self.coordinator.reset_zoom_state)
        self._init_worker_thread(self._main_widget.widget_state)
        self._connect_signals()
        
        # Styling & Position
        self.renderer.apply_theme(self._is_dark_mode)
        self.config_handler.init_db_size_monitoring()
        self.setWindowTitle(constants.graph.WINDOW_TITLE)
        self._apply_icon()
        self._position_window()
        self._on_tab_changed(0) # Force layout initialization for the default tab (Overview)

    @property
    def config(self):
        return self._main_widget.config if self._main_widget else {}

    def _apply_icon(self):
        try:
            icon_path = helpers.get_app_asset_path(constants.app.ICON_FILENAME)
            if icon_path.exists(): self.setWindowIcon(QIcon(str(icon_path)))
        except Exception as e: self.logger.error(f"Icon error: {e}")

    def _toggle_settings_panel_visibility(self):
        if self._is_closing: return
        try:
            if not hasattr(self, 'settings_widget') or self.settings_widget is None:
                self._init_settings_panel()
            
            if self.settings_widget.isVisible():
                self.settings_widget.hide()
                # Calculate current panel width and shrink window
                # FIX for #103: Use stored base width, not hardcoded 320px
                # This prevents shrinking more than intended on each toggle
                current_width = self.settings_widget.width() if self.settings_widget.width() > 0 else self._settings_panel_base_width
                self.resize(self.width() - current_width, self.height())
            else:
                # Show the panel and expand window to accommodate it
                # Use the base width measured at init (self._settings_panel_base_width)
                # instead of hardcoded value. This ensures consistent delta on all toggles.
                panel_width = self._settings_panel_base_width if self._settings_panel_base_width > 0 else 320
                self.settings_widget.setFixedWidth(panel_width)
                self.resize(self.width() + panel_width, self.height())
                self.settings_widget.show()
                
            self.ui.reposition_overlay_elements()
        except Exception as e: self.logger.error(f"Error toggling settings: {e}")

    def _init_settings_panel(self):
        db_path = None
        if hasattr(self._main_widget, "widget_state") and hasattr(self._main_widget.widget_state, "db_worker"):
            db_path = self._main_widget.widget_state.db_worker.db_path
        db_size_mb = GraphLogic.get_db_size_mb(db_path)

        initial_state = {
            'is_dark_mode': self._is_dark_mode,
            'is_live_update_enabled': self._is_live_update_enabled,
            'history_period_value': self._history_period_value,
            'retention_days': self.config.get("keep_data", 30),
            'show_loading': self._show_loading_status,
            'db_size_mb': db_size_mb
        }
        self.settings_widget = GraphSettingsPanel(self, i18n=self.i18n, initial_state=initial_state)
        self.interface_filter = self.settings_widget.interface_filter
        
        # Add to the side layout (Hidden by default)
        self.ui.add_settings_panel(self.settings_widget)
        self.settings_widget.hide()
        
        self.settings_widget.populate_interfaces(self._main_widget.get_unified_interface_list())
        self._connect_settings_signals()
        self.interface_filter.view().parent().installEventFilter(self)
        
        # FIX for Issue #103: Measure and cache the base panel width at initialization
        # ============================================================================
        # Bug: Window shrinks with each settings toggle click
        # Root cause: Previous code used hardcoded 320px, but actual panel was 340-350px
        #            Each hide-show cycle shrank window by (actual - 320) = 20-30px cumulative
        #
        # Solution: Measure the actual panel at init using sizeHint()
        #           Cache result in self._settings_panel_base_width
        #           All future toggles use this consistent delta
        #
        # Why measurement at init?
        #   - Panel size is determined by its largest tab's content (usually "Display" tab)
        #   - This doesn't change during runtime (tabs are populated once)
        #   - Measuring once at init is efficient (avoids sizeHint() calls on every toggle)
        #   - Fallback to 320px if measurement fails (minimum reasonable width)
        #
        # Calculate and store base panel width (size of largest tab, typically Display)
        self.settings_widget.setVisible(True)  # Temporarily show to measure
        self._settings_panel_base_width = self.settings_widget.sizeHint().width()
        if self._settings_panel_base_width < 300:
            self._settings_panel_base_width = 320  # Fallback to minimum reasonable width
        self.settings_widget.setHidden(True)  # Hide again

    def _populate_interface_filter(self):
        """ database refresh hook. """
        if hasattr(self, 'settings_widget') and self.settings_widget:
            self.settings_widget.populate_interfaces(self._main_widget.get_unified_interface_list())

    def _init_worker_thread(self, widget_state):
        self.worker_thread = QThread()
        self.data_worker = GraphDataWorker(widget_state)
        self.data_worker.moveToThread(self.worker_thread)
        self.data_worker.data_ready.connect(self._on_data_ready)
        self.data_worker.error.connect(self.ui.show_graph_error)
        self.request_data_processing.connect(self.data_worker.process_data)
        self.worker_thread.start()

    def _get_time_range_from_ui(self):
        period_key = GraphLogic.get_period_key(self._history_period_value)
        boot_time = getattr(self, '_cached_boot_time', None)
        earliest_db = getattr(self, '_cached_earliest_db', None)
        
        if period_key == "TIMELINE_SYSTEM_UPTIME" and not boot_time:
            boot_time = GraphLogic.get_boot_time()
            earliest_db = self._main_widget.widget_state.get_earliest_data_timestamp()
            self._cached_boot_time, self._cached_earliest_db = boot_time, earliest_db

        return GraphLogic.get_time_range(self._history_period_value, self.session_start_time, boot_time, earliest_db)

    def _position_window(self):
        try:
            screen = QApplication.primaryScreen()
            if not screen: return self.move(100, 100)
            
            saved_pos = self.config.get("graph_window_pos", {})
            if saved_pos and "x" in saved_pos and "y" in saved_pos:
                validated = ScreenUtils.validate_position(saved_pos["x"], saved_pos["y"], (self.width(), self.height()), screen)
                self.move(validated.x, validated.y)
            else:
                geom = screen.geometry()
                self.move((geom.width()-self.width())//2 + geom.x(), (geom.height()-self.height())//2 + geom.y())
        except Exception as e: self.logger.error(f"Position error: {e}")

    def _on_tab_changed(self, index: int):
        """Handle tab switching by moving the renderer's canvas and updating the graph."""
        if self._is_closing: return
        
        # Determine target layouts directly from UI references to avoid .layout() returning None.
        # The Overview tab has a dedicated plot sub-layout so the dashboard cards can stay above it.
        header_layout = None
        canvas_layout = None
        if index == 0:
            header_layout = getattr(self.ui, 'overview_layout', None)
            canvas_layout = getattr(self.ui, 'overview_plot_layout', None)
        elif index == 1:
            header_layout = getattr(self.ui, 'graph_layout', None)
            canvas_layout = getattr(self.ui, 'graph_plot_layout', None)
        elif index == 2:
            header_layout = getattr(self.ui, 'cpu_layout', None)
            canvas_layout = getattr(self.ui, 'cpu_plot_layout', None)
        elif index == 3:
            header_layout = getattr(self.ui, 'gpu_layout', None)
            canvas_layout = getattr(self.ui, 'gpu_plot_layout', None)

        if header_layout is not None:
            # Reposition shared overlays in active layouts (all tabs keep the Header row).
            self.ui.header_widget.setParent(None)
            header_layout.insertWidget(0, self.ui.header_widget)
            self.ui.header_widget.show()

        if canvas_layout is not None:
            # Always reparent the shared canvas into the active tab's plot area.
            self.renderer.canvas.setParent(None)
            canvas_layout.addWidget(self.renderer.canvas)
            self.renderer.canvas.show()

        # Update absolute string headers
        if hasattr(self.ui, 'title_label'):
            titles = [self.i18n.OVERVIEW_TAB_LABEL, self.i18n.SPEED_GRAPH_TITLE, self.i18n.ORDER_TYPE_CPU, self.i18n.ORDER_TYPE_GPU]
            if 0 <= index < len(titles):
                self.ui.title_label.setText(titles[index])
                
        # Dynamically adapt overlays sub-descriptors 
        if hasattr(self.ui, 'max_stat_title'):
            if index in (2, 3): # CPU or GPU
                self.ui.max_stat_title.setText(self.i18n.STAT_MAX_UTIL)
                self.ui.avg_stat_title.setText(self.i18n.STAT_AVG_UTIL)
                self.ui.total_stat_title.setText(self.i18n.STAT_PROFILE)
            else:
                self.ui.max_stat_title.setText(self.i18n.STAT_MAX_SPEED)
                self.ui.avg_stat_title.setText(self.i18n.STAT_AVG_SPEED)
                self.ui.total_stat_title.setText(self.i18n.STAT_TOTAL_DATA)
            
        self.update_graph()
        self.ui.reposition_overlay_elements()

    def _connect_signals(self):
        self.ui.tab_widget.currentChanged.connect(self._on_tab_changed)
        self.ui.hamburger_icon.clicked.connect(self._toggle_settings_panel_visibility)
        self.interaction.interaction_detected.connect(self._on_interaction_detected)
        self.ui.reset_zoom_btn.clicked.connect(self.coordinator.reset_zoom_state)

    def _connect_settings_signals(self):
        if not hasattr(self, 'settings_widget'): return
        sw = self.settings_widget
        sw.dark_mode_toggled.connect(self.toggle_dark_mode)
        sw.live_update_toggled.connect(self.toggle_live_update)
        sw.interface_filter_changed.connect(self._on_interface_filter_changed)
        sw.timeline_changed.connect(self.coordinator.handle_timeline_change)
        sw.retention_changed.connect(self._on_retention_changed)
        sw.retention_changing.connect(self._update_keep_data_text)
        sw.show_loading_toggled.connect(self._on_loading_toggled)

    def _on_interaction_detected(self):
        import time as pytime
        self._last_interaction_ts = pytime.time()

    def eventFilter(self, watched, event):
        if hasattr(self, 'interface_filter') and watched == self.interface_filter.view().parent():
            if event.type() == QEvent.Type.Show: self.coordinator.pause_realtime()
            elif event.type() == QEvent.Type.Hide: self.coordinator.resume_realtime()
        return super().eventFilter(watched, event)

    def update_graph(self, show_loading=True):
        if self._is_closing: return
        if show_loading and self._show_loading_status:
            self.ui.set_status("COLLECTING")
        start, end = self._get_time_range_from_ui()
        interface = self.interface_filter.currentData() if self.interface_filter else None
        period_key = GraphLogic.get_period_key(self._history_period_value)
        
        # Determine stat type from active tab
        tab_index = self.ui.tab_widget.currentIndex()
        stat_type = "overview"
        if tab_index == 1: stat_type = "network"
        elif tab_index == 2: stat_type = "cpu"
        elif tab_index == 3: stat_type = "gpu"
        
        self._current_request_id += 1
        request = DataRequest(
            start_time=start,
            end_time=end,
            interface_name=None if interface == "all" else interface,
            is_session_view=period_key == "TIMELINE_SESSION",
            sequence_id=self._current_request_id,
            stat_type=stat_type
        )
        self.request_data_processing.emit(request)

    def update_graph_range(self, start, end):
        if self._is_closing: return
        interface = self.interface_filter.currentData() if self.interface_filter else None
        period_key = GraphLogic.get_period_key(self._history_period_value)
        
        # Keep zoomed-range requests aligned to the active tab.
        tab_index = self.ui.tab_widget.currentIndex()
        stat_type = "overview"
        if tab_index == 1: stat_type = "network"
        elif tab_index == 2: stat_type = "cpu"
        elif tab_index == 3: stat_type = "gpu"

        self._current_request_id += 1
        request = DataRequest(
            start_time=start,
            end_time=end,
            interface_name=None if interface == "all" else interface,
            is_session_view=period_key == "TIMELINE_SESSION",
            sequence_id=self._current_request_id,
            stat_type=stat_type
        )
        self.request_data_processing.emit(request)

    def toggle_dark_mode(self, checked):
        self._is_dark_mode = checked
        self.config_handler.queue_config_update({"dark_mode": checked})
        self.renderer.apply_theme(checked)
        self.ui.stats_bar.setStyleSheet(style_utils.graph_stats_bar_style())
        self.ui.reposition_overlay_elements()

    def toggle_live_update(self, checked):
        self._is_live_update_enabled = checked
        self.config_handler.queue_config_update({"live_update": checked})
        if checked: self.coordinator.start_realtime()
        else: self.coordinator.stop_realtime()

    def _on_interface_filter_changed(self, name):
        self.coordinator.reset_zoom_state(trigger_update=True)

    def _on_settings_layout_changed(self):
        """
        Handle dynamic resizing when settings panel internal layout changes.
        
        Context (Issue #103):
        - Settings panel has expandable sections with arrow toggles
        - When section expands/collapses, panel width might change
        - Window must adjust to prevent panel from being cut off
        
        Strategy:
        1. Get new panel size from sizeHint()
        2. Calculate delta from base width measured at init
        3. Adjust window width by delta if change is significant
        4. Only resize if delta > ~10px (avoid micro-adjustments)
        
        Why this approach:
        - Efficient: Only called when layout actually changes (rare)
        - Precise: Uses actual sizeHint() for accurate measurement
        - Safe: Works with any panel modifications (arrows, expansions, etc.)
        """
        if not self.settings_widget or not self.settings_widget.isVisible():
            return
        
        try:
            # Get the new required size for the settings panel
            new_width = self.settings_widget.sizeHint().width()
            if new_width <= 0:
                new_width = self._settings_panel_base_width
            
            # Calculate the difference from base width
            width_delta = new_width - self._settings_panel_base_width
            
            # Adjust window width if needed (only for significant changes > 5px)
            if abs(width_delta) > 5:
                new_window_width = self.width() + width_delta
                self.resize(new_window_width, self.height())
                self.settings_widget.setFixedWidth(new_width)
                self.ui.reposition_overlay_elements()
        except Exception as e:
            self.logger.error(f"Error resizing settings panel: {e}")

    def _on_loading_toggled(self, checked):
        self._show_loading_status = checked
        self.config_handler.queue_config_update({"show_loading": checked})
        if not checked: self.ui.hide_graph_message()

    def _on_retention_changed(self, value):
        if not self._main_widget: return
        self._main_widget.config["keep_data"] = value 
        self._main_widget.config_manager.save(self._main_widget.config)
        self._update_keep_data_text(value)

    def _update_keep_data_text(self, value):
        if hasattr(self, 'settings_widget'):
            db_path = None
            if hasattr(self._main_widget, "widget_state") and hasattr(self._main_widget.widget_state, "db_worker"):
                db_path = self._main_widget.widget_state.db_worker.db_path
            
            db_size_mb = GraphLogic.get_db_size_mb(db_path)
            self.settings_widget.update_retention_text(value, db_size_mb)

    def showEvent(self, event):
        super().showEvent(event)
        self.coordinator.start_realtime()
        if not self._initial_load_done:
            self._initial_load_done = True
            
            # Explicitly trigger initial tab reparenting once the window is fully visible
            self._on_tab_changed(self.ui.tab_widget.currentIndex())
            
            QTimer.singleShot(50, lambda: self.update_graph(show_loading=True))

    def closeEvent(self, event):
        self._is_closing = True
        self.coordinator.stop_realtime()
        if hasattr(self, 'worker_thread'):
            self.worker_thread.quit()
            self.worker_thread.wait(500)
        self.window_closed.emit()
        event.accept()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.ui.reposition_overlay_elements()

    def _on_data_ready(self, data, total_up, total_down, sequence_id):
        if sequence_id < self._last_processed_id or self._is_closing: return
        self._last_processed_id = sequence_id
        if not data: self.ui.set_status("NO_DATA")
        try: self._render_graph(data, total_up, total_down)
        except Exception as e: self.logger.error(f"Render callback error: {e}")

    def _render_graph(self, history_data, total_up=0.0, total_down=0.0):
        try:
            start, end = (self.coordinator.custom_zoom_start, self.coordinator.custom_zoom_end) if self.coordinator.is_custom_zoom_active else self._get_time_range_from_ui()
            period_key = GraphLogic.get_period_key(self._history_period_value)
            
            tab_index = self.ui.tab_widget.currentIndex()
            stat_type = "overview"
            if tab_index == 1: stat_type = "network"
            elif tab_index == 2: stat_type = "cpu"
            elif tab_index == 3: stat_type = "gpu"

            # Validation to discard race condition data (tab switching during fetch)
            if stat_type == "overview" and not isinstance(history_data, dict):
                self.logger.debug("Discarding non-dict data for Overview tab (race condition)")
                return
            if stat_type != "overview" and isinstance(history_data, dict):
                self.logger.debug("Discarding dict data for single-stat tab (race condition)")
                return

            result = self.renderer.render(history_data, start, end, period_key, boot_time=getattr(self, '_cached_boot_time', None), stat_type=stat_type)
            
            # If we rendered actual data, show 'LIVE' status
            if history_data:
                self.ui.set_status("LIVE")
            else:
                # Check if monitoring is disabled to explain empty state
                is_enabled = True
                if stat_type == "cpu": is_enabled = self.config.get("monitor_cpu_enabled", False)
                elif stat_type == "gpu": is_enabled = self.config.get("monitor_gpu_enabled", False)
                
                if not is_enabled:
                    stat_lbl = self.i18n.ORDER_TYPE_CPU if stat_type == "cpu" else (self.i18n.ORDER_TYPE_GPU if stat_type == "gpu" else stat_type.upper())
                    msg = self.i18n.GRAPH_MONITORING_DISABLED_TEMPLATE.format(stat=stat_lbl)
                    self.ui.show_graph_message(msg, is_error=True)
            if result:
                self.interaction.update_data_cache(result[0], result[2], result[3], x_coords=result[1])
            else:
                self.interaction.update_data_cache(np.array([]), np.array([]), np.array([]))
            self._update_stats_bar(history_data, total_up, total_down, start_time=start, end_time=end, period_key=period_key)
        except Exception as e: self.logger.error(f"Render error: {e}")

    def _update_stats_bar(self, history_data, total_up=0.0, total_down=0.0, start_time=None, end_time=None, period_key: Optional[str] = None):
        try:
            if not history_data or not self.ui.max_stat_val: return
            
            tab_index = self.ui.tab_widget.currentIndex()
            if tab_index == 0: # Overview
                if isinstance(history_data, dict):
                    net_hist = history_data.get("network", [])
                    cpu_vals = [float(d[1]) for d in history_data.get("cpu", []) if d and len(d) > 1 and d[1] is not None]
                    gpu_vals = [float(d[1]) for d in history_data.get("gpu", []) if d and len(d) > 1 and d[1] is not None]
                    
                    # Current/avg/peak for CPU/GPU cards
                    current_cpu = cpu_vals[-1] if cpu_vals else 0.0
                    current_gpu = gpu_vals[-1] if gpu_vals else 0.0
                    max_cpu = max(cpu_vals) if cpu_vals else 0.0
                    max_gpu = max(gpu_vals) if gpu_vals else 0.0
                    avg_cpu = (sum(cpu_vals) / len(cpu_vals)) if cpu_vals else 0.0
                    avg_gpu = (sum(gpu_vals) / len(gpu_vals)) if gpu_vals else 0.0
                    
                    if hasattr(self.ui, 'card_cpu_val'):
                        self.ui.card_cpu_val.setText(f"{current_cpu:.1f}%")
                    if hasattr(self.ui, 'card_cpu_sub'):
                        self.ui.card_cpu_sub.setText(f"{self.i18n.GRAPH_AVG_SHORT} {avg_cpu:.1f}% | {self.i18n.GRAPH_PEAK_SHORT} {max_cpu:.1f}%")
                    if hasattr(self.ui, 'card_gpu_val'):
                        self.ui.card_gpu_val.setText(f"{current_gpu:.1f}%")
                    if hasattr(self.ui, 'card_gpu_sub'):
                        self.ui.card_gpu_sub.setText(f"{self.i18n.GRAPH_AVG_SHORT} {avg_gpu:.1f}% | {self.i18n.GRAPH_PEAK_SHORT} {max_gpu:.1f}%")
                        
                    # Network updates
                    if net_hist:
                        last_net = net_hist[-1]
                        up_mbps = (float(last_net[1] or 0.0) * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR
                        dw_mbps = (float(last_net[2] or 0.0) * constants.network.units.BITS_PER_BYTE) / constants.network.units.MEGA_DIVISOR

                        stats = GraphLogic.calculate_stats(net_hist)
                        if hasattr(self.ui, 'card_net_down_val'):
                            self.ui.card_net_down_val.setText(f"\u2193 {dw_mbps:.1f} Mbps")
                        if hasattr(self.ui, 'card_net_down_sub'):
                            self.ui.card_net_down_sub.setText(f"{self.i18n.GRAPH_AVG_SHORT} {stats['avg_down']:.1f} | {self.i18n.GRAPH_PEAK_SHORT} {stats['max_down']:.1f}")
                        if hasattr(self.ui, 'card_net_up_val'):
                            self.ui.card_net_up_val.setText(f"\u2191 {up_mbps:.1f} Mbps")
                        if hasattr(self.ui, 'card_net_up_sub'):
                            self.ui.card_net_up_sub.setText(f"{self.i18n.GRAPH_AVG_SHORT} {stats['avg_up']:.1f} | {self.i18n.GRAPH_PEAK_SHORT} {stats['max_up']:.1f}")

                        # Header stats (keep Overview consistent with Network tab)
                        self.ui.max_stat_val.setText(f"\u2193 {stats['max_down']:.1f}  \u2191 {stats['max_up']:.1f} Mbps")
                        self.ui.avg_stat_val.setText(f"\u2193 {stats['avg_down']:.1f}  \u2191 {stats['avg_up']:.1f} Mbps")

                        t_up_v, t_up_u = helpers.format_data_size(total_up, self.i18n)
                        t_dw_v, t_dw_u = helpers.format_data_size(total_down, self.i18n)
                        self.ui.total_stat_val.setText(f"\u2193 {t_dw_v}{t_dw_u}  \u2191 {t_up_v}{t_up_u}")
                    else:
                        # No network samples yet
                        self.ui.max_stat_val.setText("--")
                        self.ui.avg_stat_val.setText("--")
                        self.ui.total_stat_val.setText("--")

                    # Context line (range/interface/updated)
                    if hasattr(self.ui, "overview_meta_label") and self.ui.overview_meta_label is not None:
                        try:
                            iface_txt = "All"
                            if self.interface_filter is not None:
                                iface_txt = self.interface_filter.currentText() or "All"
                            period_lbl = getattr(self.i18n, period_key, period_key) if period_key else ""
                            zoom_txt = f" {self.i18n.OVERVIEW_META_ZOOMED}" if getattr(self.coordinator, "is_custom_zoom_active", False) else ""

                            if start_time and end_time:
                                dur_sec = max(0, (end_time - start_time).total_seconds())
                                if dur_sec < 120:
                                    dur_str = f"{int(dur_sec)}s"
                                elif dur_sec < 7200:
                                    dur_str = f"{int(dur_sec // 60)}m"
                                elif dur_sec < 172800:
                                    dur_str = f"{dur_sec / 3600.0:.1f}h"
                                else:
                                    dur_str = f"{dur_sec / 86400.0:.1f}d"
                                range_str = f"{start_time.strftime('%Y-%m-%d %H:%M')} \u2192 {end_time.strftime('%H:%M')} ({dur_str})"
                            else:
                                range_str = self.i18n.OVERVIEW_META_RANGE_UNKNOWN

                            # Keep this compact; it sits above the cards.
                            parts = []
                            if period_lbl:
                                parts.append(f"{period_lbl}{zoom_txt}")
                            parts.append(f"{self.i18n.OVERVIEW_META_INTERFACE_LABEL}: {iface_txt}")
                            parts.append(range_str)
                            self.ui.overview_meta_label.setText(" | ".join(parts))
                        except Exception:
                            pass
                else:
                    # Keep this transient string localized and consistent.
                    self.ui.total_stat_val.setText(self.i18n.COLLECTING_DATA_MESSAGE)
            elif tab_index == 1: # Network
                stats = GraphLogic.calculate_stats(history_data)
                self.ui.max_stat_val.setText(f"↓ {stats['max_down']:.1f}  ↑ {stats['max_up']:.1f} Mbps")
                self.ui.avg_stat_val.setText(f"↓ {stats['avg_down']:.1f}  ↑ {stats['avg_up']:.1f} Mbps")
                t_up_v, t_up_u = helpers.format_data_size(total_up, self.i18n)
                t_dw_v, t_dw_u = helpers.format_data_size(total_down, self.i18n)
                self.ui.total_stat_val.setText(f"↓ {t_dw_v}{t_dw_u}  ↑ {t_up_v}{t_up_u}")
            elif tab_index == 2 or tab_index == 3: # Hardware (CPU/GPU separate)
                vals = [d[1] for d in history_data]
                v_max = max(vals) if vals else 0
                v_avg = sum(vals)/len(vals) if vals else 0
                self.ui.max_stat_val.setText(f"{self.i18n.GRAPH_PEAK_SHORT}: {v_max:.1f}%")
                self.ui.avg_stat_val.setText(f"{self.i18n.GRAPH_AVG_SHORT}: {v_avg:.1f}%")
                self.ui.total_stat_val.setText(self.i18n.STAT_PROFILE)
            self.ui.hide_graph_message()
        except Exception as e: self.logger.error(f"Stats error: {e}")

    def export_history(self) -> None:
        """Export network speed history to CSV using DataExporter."""
        if self._is_closing: return
        try:
            if not self._main_widget or not self._main_widget.widget_state:
                QMessageBox.warning(self, self.i18n.WARNING_TITLE, self.i18n.EXPORT_DATA_ACCESS_ERROR_MESSAGE)
                return

            start_time, _ = self._get_time_range_from_ui()
            selected_interface = self.interface_filter.currentData()
            
            history_tuples = self._main_widget.widget_state.get_speed_history(
                start_time=start_time,
                interface_name=None if selected_interface == "all" else selected_interface
            )

# [merged]             from netspeedtray.utils.exporters import DataExporter
            DataExporter.export_to_csv(self, self.i18n, history_tuples)
        except Exception as e:
            self.logger.error(f"Error exporting history: {e}", exc_info=True)

    def save_figure(self) -> None:
        """Save the current graph as a PNG image using DataExporter."""
        if self._is_closing: return
# [merged]         from netspeedtray.utils.exporters import DataExporter
        DataExporter.save_graph_image(self, self.i18n, self.renderer.figure)


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/general.py
# ═════════════════════════════════════════════════════════════════════════

"""
General Settings Page.
"""
from typing import Dict, Any, Callable, Optional

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QGuiApplication
from PyQt6.QtWidgets import QWidget, QVBoxLayout, QGroupBox, QComboBox, QLabel, QGridLayout

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.constants.update_mode import UpdateMode
# [merged] from netspeedtray.utils.components import Win11Slider, Win11Toggle

class GeneralPage(QWidget):
    def __init__(self, i18n, on_change: Callable[[], None]):
        super().__init__()
        self.i18n = i18n
        self.on_change = on_change
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        # --- Language Group ---
        language_group = QGroupBox(self.i18n.LANGUAGE_LABEL)
        language_layout = QVBoxLayout(language_group)
        self.language_combo = QComboBox()
        
        for code, name in self.i18n.LANGUAGE_MAP.items():
            self.language_combo.addItem(name, userData=code)
        
        # Connect change signal
        self.language_combo.currentIndexChanged.connect(self.on_change)
        
        language_layout.addWidget(self.language_combo)
        layout.addWidget(language_group)

        # --- Update Rate Group ---
        update_group = QGroupBox(self.i18n.UPDATE_RATE_GROUP_TITLE)
        update_group_layout = QVBoxLayout(update_group)
        update_group_layout.setSpacing(8)
        self.update_rate = Win11Slider(editable=False)
        
        # Slider range: 0-4 = 5 discrete presets mapped to update modes
        # 0=SMART, 1=FAST, 2=BALANCED, 3=EFFICIENT, 4=POWER_SAVER
        self.update_rate.setRange(0, 4)
        self.update_rate.setSingleStep(1)
        
        # Connect change signal: update textual label while dragging and propagate change
        self.update_rate.valueChanged.connect(self._on_update_rate_changed)

        update_group_layout.addWidget(QLabel(self.i18n.UPDATE_INTERVAL_LABEL))
        update_group_layout.addWidget(self.update_rate)
        layout.addWidget(update_group)

        # --- Behavior Group (Toggles + Tray Offset) ---
        behavior_group = QGroupBox(self.i18n.BEHAVIOR_GROUP_TITLE)
        behavior_layout = QGridLayout(behavior_group)
        behavior_layout.setVerticalSpacing(10)
        behavior_layout.setHorizontalSpacing(8)

        sww_label = QLabel(self.i18n.START_WITH_WINDOWS_LABEL)
        self.start_with_windows = Win11Toggle(label_text="")
        self.start_with_windows.toggled.connect(self.on_change)

        behavior_layout.addWidget(sww_label, 0, 0, Qt.AlignmentFlag.AlignVCenter)
        behavior_layout.addWidget(self.start_with_windows, 0, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        fm_label = QLabel(self.i18n.FREE_MOVE_LABEL)
        self.free_move = Win11Toggle(label_text="")
        self.free_move.toggled.connect(self.on_change)

        behavior_layout.addWidget(fm_label, 1, 0, Qt.AlignmentFlag.AlignVCenter)
        behavior_layout.addWidget(self.free_move, 1, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        kvf_label = QLabel(self.i18n.KEEP_VISIBLE_FULLSCREEN_LABEL)
        self.keep_visible_fullscreen = Win11Toggle(label_text="")
        self.keep_visible_fullscreen.toggled.connect(self.on_change)

        behavior_layout.addWidget(kvf_label, 2, 0, Qt.AlignmentFlag.AlignVCenter)
        behavior_layout.addWidget(self.keep_visible_fullscreen, 2, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        # Tray Offset (absorbed from Display page)
        behavior_layout.addWidget(QLabel(self.i18n.TRAY_OFFSET_LABEL), 3, 0, Qt.AlignmentFlag.AlignVCenter)
        self.tray_offset = Win11Slider()
        self.tray_offset.setRange(0, 50)
        self.tray_offset.valueChanged.connect(self.on_change)
        behavior_layout.addWidget(self.tray_offset, 3, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        cfu_label = QLabel(self.i18n.CHECK_FOR_UPDATES_LABEL)
        self.check_for_updates = Win11Toggle(label_text="")
        self.check_for_updates.toggled.connect(self.on_change)

        behavior_layout.addWidget(cfu_label, 4, 0, Qt.AlignmentFlag.AlignVCenter)
        behavior_layout.addWidget(self.check_for_updates, 4, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        # Preferred Monitor (#72) — lets users pin the widget to a specific
        # display in multi-monitor setups. Default (no selection) uses primary.
        behavior_layout.addWidget(QLabel(self.i18n.PREFERRED_MONITOR_LABEL), 5, 0, Qt.AlignmentFlag.AlignVCenter)
        self.preferred_monitor_combo = QComboBox()
        self._populate_monitor_combo()
        self.preferred_monitor_combo.currentIndexChanged.connect(self.on_change)
        behavior_layout.addWidget(self.preferred_monitor_combo, 5, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        behavior_layout.setColumnStretch(0, 0)
        behavior_layout.setColumnStretch(1, 1)
        layout.addWidget(behavior_group)

        layout.addStretch()

    def _populate_monitor_combo(self) -> None:
        """Fill the preferred-monitor dropdown with detected screens.

        First entry is always "Primary (auto)" mapped to None. Subsequent
        entries are real QScreens labeled with their resolution. We store
        the screen's name() as userData so reselection survives reboots,
        while showing a friendlier label.

        Called on construction AND on every showEvent so users who plug in
        a monitor after the app started still see it in the dropdown.
        """
        # Remember the current selection so we can preserve it across refresh.
        previous_selection = self.preferred_monitor_combo.currentData() if self.preferred_monitor_combo.count() else None

        # Temporarily disconnect to avoid firing on_change during the rebuild.
        try:
            self.preferred_monitor_combo.currentIndexChanged.disconnect(self.on_change)
        except (TypeError, RuntimeError):
            pass

        self.preferred_monitor_combo.clear()
        self.preferred_monitor_combo.addItem(self.i18n.PREFERRED_MONITOR_PRIMARY, userData=None)

        app = QGuiApplication.instance()
        if app is not None:
            primary = app.primaryScreen()
            for i, screen in enumerate(app.screens(), start=1):
                geom = screen.geometry()
                tag = " (primary)" if screen is primary else ""
                label = f"Monitor {i}: {geom.width()}x{geom.height()}{tag}"
                self.preferred_monitor_combo.addItem(label, userData=screen.name())

        # Restore previous selection if it still exists; otherwise fall back to "Primary (auto)".
        if previous_selection is not None:
            idx = self.preferred_monitor_combo.findData(previous_selection)
            if idx >= 0:
                self.preferred_monitor_combo.setCurrentIndex(idx)

        # Reconnect the change signal.
        self.preferred_monitor_combo.currentIndexChanged.connect(self.on_change)

    def showEvent(self, event):  # type: ignore[override]
        """Refresh the monitor dropdown whenever the page becomes visible.

        Catches the case where a user plugs/unplugs a monitor while the app
        is running, then opens Settings — the dropdown should reflect the
        current monitor topology, not the topology at app launch.
        """
        super().showEvent(event)
        if hasattr(self, "preferred_monitor_combo"):
            self._populate_monitor_combo()

    def load_settings(self, config: Dict[str, Any], is_startup_enabled: bool):
        # Language
        current_lang = config.get("language", "en")
        index = self.language_combo.findData(current_lang)
        if index >= 0:
            self.language_combo.setCurrentIndex(index)

        # Update Rate - Map config value to slider position (0-4)
        raw_rate = float(config.get("update_rate", constants.config.defaults.DEFAULT_UPDATE_RATE))
        
        # Convert to slider position
        slider_position = self._rate_to_slider_position(raw_rate)
        self.update_rate.setValue(slider_position)
        self.update_rate.setValueText(self._format_update_rate_label(slider_position))
        
        # Other toggles
        self.start_with_windows.setChecked(is_startup_enabled)
        self.free_move.setChecked(config.get("free_move", False))
        self.keep_visible_fullscreen.setChecked(config.get("keep_visible_fullscreen", constants.config.defaults.DEFAULT_KEEP_VISIBLE_FULLSCREEN))
        self.check_for_updates.setChecked(config.get("check_for_updates", True))

        # Tray Offset
        self.tray_offset.setValue(config.get("tray_offset_x", 0))

        # Preferred monitor (#72) — match by stored screen name.
        # If the saved monitor name doesn't match any detected screen (e.g.,
        # monitor was disconnected since last save), the combo just stays at
        # "Primary (auto)" and the runtime fallback in position_manager kicks in.
        preferred_name = config.get("preferred_monitor")
        idx = self.preferred_monitor_combo.findData(preferred_name)
        self.preferred_monitor_combo.setCurrentIndex(idx if idx >= 0 else 0)

    def get_settings(self) -> Dict[str, Any]:
        # Get slider position and convert to update_rate value
        slider_position = self.update_rate.value()
        update_rate_value = self._slider_position_to_rate(slider_position)

        return {
            "language": self.language_combo.currentData(),
            "update_rate": update_rate_value,
            "free_move": self.free_move.isChecked(),
            "keep_visible_fullscreen": self.keep_visible_fullscreen.isChecked(),
            "start_with_windows": self.start_with_windows.isChecked(),
            "tray_offset_x": self.tray_offset.value(),
            "check_for_updates": self.check_for_updates.isChecked(),
            "preferred_monitor": self.preferred_monitor_combo.currentData(),
        }

    def _on_update_rate_changed(self, value: int) -> None:
        """Update the slider textual label in real time and propagate change."""
        try:
            label = self._format_update_rate_label(value)
            self.update_rate.setValueText(label)
        except Exception:
            pass
        # Propagate change notification
        self.on_change()
    
    def _format_update_rate_label(self, slider_position: int) -> str:
        """Format slider position as a human-readable label."""
        # Map slider position (0-4) to update mode label
        position_to_mode = {
            0: self.i18n.SMART_MODE_LABEL,
            1: f"{int(UpdateMode.AGGRESSIVE)}s" if not hasattr(self.i18n, 'UPDATE_MODE_AGGRESSIVE_LABEL') else self.i18n.UPDATE_MODE_AGGRESSIVE_LABEL,
            2: f"{int(UpdateMode.BALANCED)}s" if not hasattr(self.i18n, 'UPDATE_MODE_BALANCED_LABEL') else self.i18n.UPDATE_MODE_BALANCED_LABEL,
            3: f"{int(UpdateMode.EFFICIENT)}s" if not hasattr(self.i18n, 'UPDATE_MODE_EFFICIENT_LABEL') else self.i18n.UPDATE_MODE_EFFICIENT_LABEL,
            4: f"{int(UpdateMode.POWER_SAVER)}s" if not hasattr(self.i18n, 'UPDATE_MODE_POWER_SAVER_LABEL') else self.i18n.UPDATE_MODE_POWER_SAVER_LABEL,
        }
        return position_to_mode.get(slider_position, "Unknown")

    def _rate_to_slider_position(self, update_rate: float) -> int:
        """Convert update_rate value to slider position (0-4)."""
        # Map update rates to slider positions
        if update_rate < 0:  # SMART sentinel
            return 0
        elif abs(update_rate - UpdateMode.AGGRESSIVE) < 0.1:
            return 1
        elif abs(update_rate - UpdateMode.BALANCED) < 0.1:
            return 2
        elif abs(update_rate - UpdateMode.EFFICIENT) < 0.1:
            return 3
        elif abs(update_rate - UpdateMode.POWER_SAVER) < 0.1:
            return 4
        else:
            # Default to BALANCED if unrecognized
            return 2

    def _slider_position_to_rate(self, slider_position: int) -> float:
        """Convert slider position (0-4) to update_rate value."""
        position_to_rate = {
            0: UpdateMode.SMART,        # -1.0
            1: UpdateMode.AGGRESSIVE,   # 1.0
            2: UpdateMode.BALANCED,     # 2.0
            3: UpdateMode.EFFICIENT,    # 5.0
            4: UpdateMode.POWER_SAVER,  # 10.0
        }
        return position_to_rate.get(slider_position, UpdateMode.BALANCED)



# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/appearance.py
# ═════════════════════════════════════════════════════════════════════════

"""
Appearance Settings Page.
Handles fonts and background settings.
"""
from typing import Dict, Any, Callable, List
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QFont, QFontDatabase
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGroupBox, QLabel, 
    QPushButton, QLineEdit
)

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.constants import styles as style_constants
# [merged] from netspeedtray.utils import styles as style_utils
# [merged] from netspeedtray.utils.components import Win11Slider, Win11Toggle

class AppearancePage(QWidget):
    layout_changed = pyqtSignal()

    def __init__(self, i18n, on_change: Callable[[], None], font_dialog_callback: Callable[[QFont, str], None], color_dialog_callback: Callable[[str], None]):
        super().__init__()
        self.i18n = i18n
        self.on_change = on_change
        self.open_font_dialog = font_dialog_callback
        self.open_color_dialog = color_dialog_callback
        
        # State - Main Font
        self.current_font = QFont()
        self.allowed_font_weights: List[int] = []
        self.font_weight_name_map: Dict[int, str] = {}
        
        # State - Arrow Font (Active family only, weight is fixed/ignored for symbols)
        self.current_arrow_font = QFont()
        
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        # --- Main Font Settings Group ---
        font_group = QGroupBox(self.i18n.FONT_SETTINGS_GROUP_TITLE)
        font_layout = QVBoxLayout(font_group)
        font_layout.setSpacing(8)

        # ... (Main font setup omitted, it is unchanged) ...
        # I need to preserve the main font setup lines I am replacing or ensure context match.
        # This replace block is getting large. Let's do it in chunks or careful replacement.
        # The user instruction `replace_file_content` requires the replacement to be a drop-in.
        # I will replace the whole file content from start of class to end to be safe? 
        # No, that's unstable.
        
        # Let's replace `__init__` through `_setup_ui`.
        
        font_family_color_layout = QHBoxLayout()
        font_family_widget = QWidget()
        font_family_v_layout = QVBoxLayout(font_family_widget)
        font_family_v_layout.setContentsMargins(0,0,0,0)
        font_family_v_layout.setSpacing(4)
        font_family_v_layout.addWidget(QLabel(self.i18n.FONT_FAMILY_LABEL))
        
        self.font_family_button = QPushButton(self.i18n.SELECT_FONT_BUTTON)
        self.font_family_button.clicked.connect(lambda: self.open_font_dialog(self.current_font, "main"))
        
        self.font_family_label = QLabel()
        self.font_family_label.setWordWrap(True)
        
        font_family_button_label_layout = QHBoxLayout()
        font_family_button_label_layout.addWidget(self.font_family_button)
        font_family_button_label_layout.addWidget(self.font_family_label, stretch=1)
        font_family_v_layout.addLayout(font_family_button_label_layout)
        font_family_color_layout.addWidget(font_family_widget, stretch=1)
        font_family_color_layout.addSpacing(20)

        # Font Color (Default)
        font_color_widget = QWidget()
        font_color_v_layout = QVBoxLayout(font_color_widget)
        font_color_v_layout.setContentsMargins(0,0,0,0)
        font_color_v_layout.setSpacing(4)
        font_color_v_layout.addWidget(QLabel(self.i18n.DEFAULT_COLOR_LABEL))
        
        default_color_h_layout = QHBoxLayout()
        self.default_color_button = QPushButton()
        self.default_color_button.setObjectName("default_color")
        self.default_color_button.setToolTip(self.i18n.DEFAULT_COLOR_TOOLTIP)
        self.default_color_button.clicked.connect(lambda: self.open_color_dialog("default_color"))
        default_color_h_layout.addWidget(self.default_color_button)
        
        self.default_color_input = QLineEdit()
        self.default_color_input.setPlaceholderText("#FFFFFF")
        self.default_color_input.setMaxLength(7)
        self.default_color_input.setFixedWidth(80)
        self.default_color_input.textChanged.connect(lambda: self.on_change())
        default_color_h_layout.addWidget(self.default_color_input)
        
        font_color_v_layout.addLayout(default_color_h_layout)
        font_family_color_layout.addWidget(font_color_widget)
        font_layout.addLayout(font_family_color_layout)

        # Font Size
        font_layout.addWidget(QLabel(self.i18n.FONT_SIZE_LABEL))
        self.font_size = Win11Slider(editable=False)
        self.font_size.setRange(constants.fonts.FONT_SIZE_MIN, constants.fonts.FONT_SIZE_MAX)
        self.font_size.valueChanged.connect(self.on_change)
        font_layout.addWidget(self.font_size)

        # Font Weight
        font_layout.addWidget(QLabel(self.i18n.FONT_WEIGHT_LABEL))
        self.font_weight = Win11Slider(editable=False, has_ticks=True)
        self.font_weight.valueChanged.connect(self._on_font_weight_changed)
        font_layout.addWidget(self.font_weight)
        
        layout.addWidget(font_group)
        
        # --- Arrow Styling Group (Merged from ArrowsPage) ---
        arrow_group = QGroupBox(self.i18n.ARROW_STYLING_GROUP)
        arrow_layout = QVBoxLayout(arrow_group)
        arrow_layout.setSpacing(12)
        
        self.use_separate_arrow_font = Win11Toggle(label_text=self.i18n.USE_CUSTOM_ARROW_FONT)
        self.use_separate_arrow_font.toggled.connect(self._on_arrow_font_toggle)
        arrow_layout.addWidget(self.use_separate_arrow_font)

        self.arrow_font_container = QWidget()
        arrow_v_layout = QVBoxLayout(self.arrow_font_container)
        arrow_v_layout.setContentsMargins(0,0,0,0)
        arrow_v_layout.setSpacing(8)

        # Arrow Family
        arrow_v_layout.addWidget(QLabel(self.i18n.FONT_FAMILY_LABEL))
        arrow_family_h_layout = QHBoxLayout()
        self.arrow_font_family_button = QPushButton(self.i18n.SELECT_FONT_BUTTON)
        self.arrow_font_family_button.clicked.connect(lambda: self.open_font_dialog(self.current_arrow_font, "arrow"))
        self.arrow_font_family_label = QLabel()
        arrow_family_h_layout.addWidget(self.arrow_font_family_button)
        arrow_family_h_layout.addWidget(self.arrow_font_family_label, stretch=1)
        arrow_v_layout.addLayout(arrow_family_h_layout)

        # Arrow Size
        arrow_v_layout.addWidget(QLabel(self.i18n.FONT_SIZE_LABEL))
        self.arrow_font_size = Win11Slider(editable=False)
        self.arrow_font_size.setRange(constants.fonts.FONT_SIZE_MIN, constants.fonts.FONT_SIZE_MAX)
        self.arrow_font_size.valueChanged.connect(self.on_change)
        arrow_v_layout.addWidget(self.arrow_font_size)

        # Arrow Weight - REMOVED per user request (font support issues)
        # self.arrow_font_weight = ...

        arrow_layout.addWidget(self.arrow_font_container)
        layout.addWidget(arrow_group)

        # --- Background Settings ---
        bg_group = QGroupBox(self.i18n.BACKGROUND_SETTINGS_GROUP_TITLE)
        bg_main_layout = QVBoxLayout(bg_group)
        
        bg_color_h = QHBoxLayout()
        bg_color_h.addWidget(QLabel(self.i18n.BACKGROUND_COLOR_LABEL))
        self.background_color_button = QPushButton()
        self.background_color_button.setObjectName("background_color")
        self.background_color_button.clicked.connect(lambda: self.open_color_dialog("background_color"))
        self.background_color_input = QLineEdit()
        self.background_color_input.setMaxLength(7)
        self.background_color_input.setFixedWidth(80)
        self.background_color_input.textChanged.connect(lambda: self.on_change())
        bg_color_h.addWidget(self.background_color_button)
        bg_color_h.addWidget(self.background_color_input)
        bg_color_h.addStretch()
        bg_main_layout.addLayout(bg_color_h)

        bg_main_layout.addWidget(QLabel(self.i18n.BACKGROUND_OPACITY_LABEL))
        self.bg_opacity = Win11Slider(editable=True, suffix="%")
        self.bg_opacity.setRange(0, 100)
        self.bg_opacity.valueChanged.connect(self.on_change)
        bg_main_layout.addWidget(self.bg_opacity)

        layout.addWidget(bg_group)

        # --- Mini Graph Settings (absorbed from Graph page) ---
        graph_group = QGroupBox(self.i18n.MINI_GRAPH_SECTION_TITLE)
        graph_layout = QVBoxLayout(graph_group)
        graph_layout.setSpacing(8)

        enable_row = QHBoxLayout()
        enable_row.addWidget(QLabel(self.i18n.ENABLE_GRAPH_LABEL))
        self.enable_graph = Win11Toggle(label_text="")
        self.enable_graph.toggled.connect(self.on_change)
        enable_row.addWidget(self.enable_graph)
        enable_row.addStretch()
        graph_layout.addLayout(enable_row)

        note = QLabel(self.i18n.GRAPH_NOTE_TEXT)
        note.setWordWrap(True)
        is_dark = style_utils.is_dark_mode()
        subtle_color = style_constants.SUBTLE_TEXT_COLOR_DARK if is_dark else style_constants.SUBTLE_TEXT_COLOR_LIGHT
        note.setStyleSheet(f"font-size: {constants.fonts.NOTE_FONT_SIZE}pt; color: {subtle_color};")
        graph_layout.addWidget(note)

        graph_layout.addWidget(QLabel(self.i18n.HISTORY_DURATION_LABEL))
        self.history_duration = Win11Slider(editable=False)
        hist_min, hist_max = constants.ui.history.HISTORY_MINUTES_RANGE
        self.history_duration.setRange(hist_min, hist_max)
        self.history_duration.valueChanged.connect(self.on_change)
        graph_layout.addWidget(self.history_duration)

        graph_layout.addWidget(QLabel(self.i18n.GRAPH_OPACITY_LABEL))
        self.graph_opacity = Win11Slider(editable=False)
        self.graph_opacity.setRange(constants.ui.sliders.OPACITY_MIN, constants.ui.sliders.OPACITY_MAX)
        self.graph_opacity.valueChanged.connect(self.on_change)
        graph_layout.addWidget(self.graph_opacity)

        layout.addWidget(graph_group)
        layout.addStretch()

    def load_settings(self, config: Dict[str, Any]):
        # Main Font
        fam = config.get("font_family", constants.config.defaults.DEFAULT_FONT_FAMILY)
        self.font_family_label.setText(fam)
        self.current_font.setFamily(fam)
        self.font_size.setValue(int(config.get("font_size", constants.config.defaults.DEFAULT_FONT_SIZE)))
        self._update_weight_options(fam)
        self._set_slider_weight(config.get("font_weight", constants.fonts.WEIGHT_DEMIBOLD))

        # Colors
        for key in ["default", "background"]:
            c = config.get(f"{key}_color", "#FFFFFF" if key == "default" else "#000000")
            getattr(self, f"{key}_color_button").setStyleSheet(f"background-color: {c}; border: none;")
            getattr(self, f"{key}_color_input").setText(c)
        
        self.bg_opacity.setValue(int(config.get("background_opacity", 0)))
        
        # Arrow Fonts
        self.use_separate_arrow_font.setChecked(bool(config.get("use_separate_arrow_font", False)))
        a_fam = config.get("arrow_font_family", fam) # Fallback to main
        self.arrow_font_family_label.setText(a_fam)
        self.current_arrow_font.setFamily(a_fam)
        
        main_size = int(config.get("font_size", constants.config.defaults.DEFAULT_FONT_SIZE))
        self.arrow_font_size.setValue(int(config.get("arrow_font_size", main_size)))
        
        # Arrow Weight ignored in UI
        
        self.arrow_font_container.setVisible(self.use_separate_arrow_font.isChecked())

        # Mini Graph
        self.enable_graph.setChecked(config.get("graph_enabled", True))
        self.history_duration.setValue(config.get("history_minutes", constants.config.defaults.DEFAULT_HISTORY_MINUTES))
        self.graph_opacity.setValue(config.get("graph_opacity", constants.config.defaults.DEFAULT_GRAPH_OPACITY))

    def get_settings(self) -> Dict[str, Any]:
        settings = {
            "font_family": self.font_family_label.text(),
            "font_size": int(self.font_size.value()),
            "font_weight": self.allowed_font_weights[self.font_weight.value()] if 0 <= self.font_weight.value() < len(self.allowed_font_weights) else 400,
            "default_color": self.default_color_input.text(),
            "background_color": self.background_color_input.text(),
            "background_opacity": self.bg_opacity.value(),
            # Arrow Config
            "use_separate_arrow_font": self.use_separate_arrow_font.isChecked(),
            "arrow_font_family": self.arrow_font_family_label.text(),
            "arrow_font_size": int(self.arrow_font_size.value()),
            "arrow_font_weight": constants.fonts.WEIGHT_DEMIBOLD, # Fixed default due to glyph fallback issues
            # Mini Graph
            "graph_enabled": self.enable_graph.isChecked(),
            "history_minutes": self.history_duration.value(),
            "graph_opacity": self.graph_opacity.value()
        }
        return settings

    def set_font_family(self, font: QFont):
        fam = font.family()
        self.font_family_label.setText(fam)
        self.current_font.setFamily(fam)
        self._update_weight_options(fam)
        self._set_slider_weight(self.current_font.weight())
        self.on_change()

    def set_arrow_font_family(self, font: QFont):
        fam = font.family()
        self.arrow_font_family_label.setText(fam)
        self.current_arrow_font.setFamily(fam)
        self.on_change()

    def set_color_input(self, key: str, hex_code: str):
        if hasattr(self, f"{key}_color_input"):
            getattr(self, f"{key}_color_input").setText(hex_code)
            getattr(self, f"{key}_color_button").setStyleSheet(f"background-color: {hex_code}; border: none;")
            self.on_change()

    def _on_font_weight_changed(self, idx: int):
        if 0 <= idx < len(self.allowed_font_weights):
            w = self.allowed_font_weights[idx]
            self.font_weight.setValueText(self.font_weight_name_map.get(w, str(w)))
        self.on_change()

    def _on_arrow_font_toggle(self, checked: bool):
        self.arrow_font_container.setVisible(checked)
        self.layout_changed.emit()
        self.on_change()

    def _update_weight_options(self, family: str):
        styles = QFontDatabase.styles(family)
        weights = []
        name_map = {}
        for s in styles:
            w = QFontDatabase.weight(family, s)
            if w <= 0: continue
            
            if w not in weights:
                weights.append(w)
            
            key_name = constants.fonts.WEIGHT_MAP.get(w)
            if key_name:
                display_name = getattr(self.i18n, key_name, key_name)
            else:
                display_name = s
                
            current_name = name_map.get(w, "")
            is_new_better = not current_name or ("italic" in current_name.lower() and "italic" not in display_name.lower())
            
            if is_new_better:
                name_map[w] = display_name
                
        weights.sort()
        
        self.allowed_font_weights = weights
        self.font_weight_name_map = name_map
        self.font_weight.setRange(0, max(0, len(weights) - 1))

    def _set_slider_weight(self, weight: Any):
        try:
            target = int(weight)
        except:
            target = 400
        
        target_list = self.allowed_font_weights
        target_slider = self.font_weight
        target_map = self.font_weight_name_map

        if not target_list: return
        best = min(target_list, key=lambda w: abs(w - target))
        idx = target_list.index(best)
        target_slider.setValue(idx)
        target_slider.setValueText(target_map.get(best, str(best)))


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/colors.py
# ═════════════════════════════════════════════════════════════════════════

"""
Speed Color Coding Settings Page.
Handles network speed thresholds and color configuration.
"""
from typing import Dict, Any, Callable
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGroupBox, QLabel, 
    QPushButton, QLineEdit, QGridLayout, QDoubleSpinBox
)

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.components import Win11Toggle

class ColorsPage(QWidget):
    def __init__(self, i18n, on_change: Callable[[], None], color_dialog_callback: Callable[[str], None]):
        super().__init__()
        self.i18n = i18n
        self.on_change = on_change
        self.open_color_dialog = color_dialog_callback
        
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        # --- Color Coding Group ---
        color_coding_group = QGroupBox(self.i18n.COLOR_CODING_GROUP)
        color_coding_main_layout = QGridLayout(color_coding_group)
        
        self.enable_colors = Win11Toggle(label_text=self.i18n.ENABLE_COLOR_CODING_LABEL)
        self.enable_colors.toggled.connect(self._on_color_coding_toggled)
        color_coding_main_layout.addWidget(self.enable_colors, 0, 0, 1, 2)

        self.color_container = QWidget()
        cc_v_layout = QVBoxLayout(self.color_container)
        cc_v_layout.setContentsMargins(0, 5, 0, 0)

        # Thresholds and Colors
        for key, label in [("high_speed", self.i18n.HIGH_SPEED_THRESHOLD_LABEL), ("low_speed", self.i18n.LOW_SPEED_THRESHOLD_LABEL)]:
            cc_v_layout.addWidget(QLabel(label))
            spin = QDoubleSpinBox()
            spin.setRange(0, 10000)
            spin.setSuffix(" Mbps")
            spin.setToolTip(getattr(self.i18n, f"{key.upper()}_THRESHOLD_TOOLTIP", ""))
            spin.valueChanged.connect(self.on_change)
            setattr(self, f"{key}_threshold", spin)
            cc_v_layout.addWidget(spin)

            color_h = QHBoxLayout()
            btn = QPushButton()
            btn.setObjectName(f"{key}_color")
            btn.setToolTip(getattr(self.i18n, f"{key.upper()}_COLOR_TOOLTIP", ""))
            btn.clicked.connect(lambda checked, k=f"{key}_color": self.open_color_dialog(k))
            inp = QLineEdit()
            inp.setMaxLength(7)
            inp.setFixedWidth(80)
            inp.textChanged.connect(lambda: self.on_change())
            setattr(self, f"{key}_color_button", btn)
            setattr(self, f"{key}_color_input", inp)
            color_h.addWidget(btn)
            color_h.addWidget(inp)
            color_h.addStretch()
            cc_v_layout.addLayout(color_h)

        color_coding_main_layout.addWidget(self.color_container, 1, 0, 1, 2)
        layout.addWidget(color_coding_group)
        layout.addStretch()

    def load_settings(self, config: Dict[str, Any]):
        self.enable_colors.setChecked(bool(config.get("color_coding", False)))
        self.color_container.setVisible(self.enable_colors.isChecked())
        
        for key in ["high_speed", "low_speed"]:
            c = config.get(f"{key}_color", "#FFFFFF")
            getattr(self, f"{key}_color_button").setStyleSheet(f"background-color: {c}; border: none;")
            getattr(self, f"{key}_color_input").setText(c)
            
            threshold = float(config.get(f"{key}_threshold", 5.0 if "high" in key else 1.0))
            getattr(self, f"{key}_threshold").setValue(threshold)

    def get_settings(self) -> Dict[str, Any]:
        return {
            "color_coding": self.enable_colors.isChecked(),
            "high_speed_threshold": self.high_speed_threshold.value(),
            "low_speed_threshold": self.low_speed_threshold.value(),
            "high_speed_color": self.high_speed_color_input.text(),
            "low_speed_color": self.low_speed_color_input.text()
        }

    def _on_color_coding_toggled(self, checked: bool):
        self.color_container.setVisible(checked)
        self.on_change()

    def set_color_input(self, key: str, hex_code: str):
        if hasattr(self, f"{key}_color_input"):
            getattr(self, f"{key}_color_input").setText(hex_code)
            getattr(self, f"{key}_color_button").setStyleSheet(f"background-color: {hex_code}; border: none;")
            self.on_change()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/units.py
# ═════════════════════════════════════════════════════════════════════════

"""
Units and Interface Layout Page.
"""
from typing import Dict, Any, Callable

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QWidget, QVBoxLayout, QGroupBox, QLabel, QGridLayout, QComboBox

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.components import Win11Slider, Win11Toggle

class UnitsPage(QWidget):
    def __init__(self, i18n, on_change: Callable[[], None]):
        super().__init__()
        self.i18n = i18n
        self.on_change = on_change
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        # --- Group 1: Data Format ---
        format_group = QGroupBox(getattr(self.i18n, 'DISPLAY_FORMAT_GROUP', "Data Format"))
        format_layout = QGridLayout(format_group)
        format_layout.setVerticalSpacing(10)
        format_layout.setHorizontalSpacing(15)
        format_row = 0

        # Unit Type
        format_layout.addWidget(QLabel(self.i18n.UNIT_TYPE_LABEL), format_row, 0, Qt.AlignmentFlag.AlignVCenter)
        self.unit_type = QComboBox()
        self.unit_type.addItem(self.i18n.UNIT_TYPE_BITS_DECIMAL, "bits_decimal")
        self.unit_type.addItem(self.i18n.UNIT_TYPE_BITS_BINARY, "bits_binary")
        self.unit_type.addItem(self.i18n.UNIT_TYPE_BYTES_DECIMAL, "bytes_decimal")
        self.unit_type.addItem(self.i18n.UNIT_TYPE_BYTES_BINARY, "bytes_binary")
        self.unit_type.setMinimumWidth(120)
        self.unit_type.currentIndexChanged.connect(self.on_change)
        
        format_layout.addWidget(self.unit_type, format_row, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        format_row += 1

        # Force MB Display (toggle)
        format_layout.addWidget(QLabel(getattr(self.i18n, 'FORCE_MB_LABEL', "Force MB Display")), format_row, 0, Qt.AlignmentFlag.AlignVCenter)
        self.speed_display_mode = Win11Toggle(label_text="")
        # When toggled ON we force the unit type to MB (bytes_decimal) and disable manual selection.
        self.speed_display_mode.toggled.connect(self._on_force_mb_toggled)
        format_layout.addWidget(self.speed_display_mode, format_row, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        format_row += 1

        # Decimals
        format_layout.addWidget(QLabel(self.i18n.DECIMAL_PLACES_LABEL), format_row, 0, Qt.AlignmentFlag.AlignVCenter)
        self.decimal_places = Win11Slider(editable=False)
        self.decimal_places.setRange(0, 2)
        self.decimal_places.valueChanged.connect(self.on_change)
        format_layout.addWidget(self.decimal_places, format_row, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        
        format_layout.setColumnStretch(0, 1)
        format_layout.setColumnStretch(1, 0)
        layout.addWidget(format_group)

        # --- Group 2: Interface Layout ---
        layout_group = QGroupBox(getattr(self.i18n, 'INTERFACE_LAYOUT_GROUP', "Interface Layout"))
        layout_gl = QGridLayout(layout_group)
        layout_gl.setVerticalSpacing(10)
        layout_gl.setHorizontalSpacing(15)
        l_row = 0

        # Text Alignment
        layout_gl.addWidget(QLabel(self.i18n.TEXT_ALIGNMENT_LABEL), l_row, 0, Qt.AlignmentFlag.AlignVCenter)
        self.text_alignment = Win11Slider(editable=False)
        self.text_alignment.setRange(0, 2)
        self.text_alignment.valueChanged.connect(self.on_change)
        layout_gl.addWidget(self.text_alignment, l_row, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        l_row += 1

        # Toggles Helper
        def add_toggle_row(label_text, toggle_widget, row_idx):
            layout_gl.addWidget(QLabel(label_text), row_idx, 0, Qt.AlignmentFlag.AlignVCenter)
            layout_gl.addWidget(toggle_widget, row_idx, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            toggle_widget.toggled.connect(self.on_change)

        # Swap Order
        self.swap_upload_download = Win11Toggle(label_text="")
        add_toggle_row(self.i18n.SWAP_UPLOAD_DOWNLOAD_LABEL, self.swap_upload_download, l_row)
        l_row += 1

        # Hide Arrows
        self.hide_arrows = Win11Toggle(label_text="")
        add_toggle_row(self.i18n.HIDE_ARROWS_LABEL, self.hide_arrows, l_row)
        l_row += 1

        # Hide Units
        self.hide_unit_suffix = Win11Toggle(label_text="")
        add_toggle_row(self.i18n.HIDE_UNIT_SUFFIX_LABEL, self.hide_unit_suffix, l_row)
        l_row += 1

        # Short Unit Labels
        self.short_unit_labels = Win11Toggle(label_text="")
        add_toggle_row(self.i18n.SHORT_UNIT_LABELS_LABEL, self.short_unit_labels, l_row)

        layout_gl.setColumnStretch(0, 1)
        layout_gl.setColumnStretch(1, 0)
        layout.addWidget(layout_group)

        layout.addStretch()

    def load_settings(self, config: Dict[str, Any]):
        # Unit Type
        ut = config.get("unit_type", "bytes_binary")
        idx = self.unit_type.findData(ut)
        if idx >= 0: self.unit_type.setCurrentIndex(idx)
        
        # Force MB toggle
        mode = config.get("speed_display_mode", "auto")
        is_forced_mb = True if mode == "always_mbps" else False
        self.speed_display_mode.setChecked(is_forced_mb)
        self.unit_type.setEnabled(True)
        
        # Others
        self.decimal_places.setValue(config.get("decimal_places", constants.config.defaults.DEFAULT_DECIMAL_PLACES))
        
        # Alignment
        align = config.get("text_alignment", "left")
        align_map = {"left": 0, "center": 1, "right": 2}
        self.text_alignment.setValue(align_map.get(align, 0))
        
        # Toggles
        self.swap_upload_download.setChecked(config.get("swap_upload_download", constants.config.defaults.DEFAULT_SWAP_UPLOAD_DOWNLOAD))
        self.hide_arrows.setChecked(config.get("hide_arrows", False))
        self.hide_unit_suffix.setChecked(config.get("hide_unit_suffix", False))
        self.short_unit_labels.setChecked(config.get("short_unit_labels", constants.config.defaults.DEFAULT_SHORT_UNIT_LABELS))
        

    def get_settings(self) -> Dict[str, Any]:
        # Inverse mapping
        speed_mode = "always_mbps" if self.speed_display_mode.isChecked() else "auto"
        align_map_inv = {0: "left", 1: "center", 2: "right"}
        align = align_map_inv.get(self.text_alignment.value(), "left")
        unit_type = self.unit_type.currentData()

        return {
            "unit_type": unit_type,
            "speed_display_mode": speed_mode,
            "decimal_places": self.decimal_places.value(),
            "text_alignment": align,
            "swap_upload_download": self.swap_upload_download.isChecked(),
            "hide_arrows": self.hide_arrows.isChecked(),
            "hide_unit_suffix": self.hide_unit_suffix.isChecked(),
            "short_unit_labels": self.short_unit_labels.isChecked()
        }

    def _on_force_mb_toggled(self, checked: bool) -> None:
        """Handler when the Force MB toggle changes."""
        # The toggle state is saved, and the rendering logic will handle the display.
        self.on_change()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/interfaces.py
# ═════════════════════════════════════════════════════════════════════════

"""
Interfaces Settings Page.
"""
from typing import Dict, Any, Callable, List

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QGroupBox, QLabel, QRadioButton, QScrollArea
)

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.components import Win11Toggle
# [merged] from netspeedtray.constants import styles as style_constants
# [merged] from netspeedtray.utils import styles as style_utils

class InterfacesPage(QWidget):
    layout_changed = pyqtSignal()

    def __init__(self, i18n, available_interfaces: List[str], on_change: Callable[[], None]):
        super().__init__()
        self.i18n = i18n
        self.available_interfaces = available_interfaces
        self.on_change = on_change
        self.interface_checkboxes: Dict[str, Win11Toggle] = {}
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        interfaces_group = QGroupBox(self.i18n.NETWORK_INTERFACES_GROUP)
        interfaces_layout = QVBoxLayout(interfaces_group)
        interfaces_layout.setSpacing(constants.layout.HORIZONTAL_SPACING_MEDIUM)

        interfaces_layout.addWidget(QLabel(self.i18n.MONITORING_MODE_LABEL))
        self.auto_interface_radio = QRadioButton(self.i18n.MONITORING_MODE_AUTO)
        self.all_physical_interfaces_radio = QRadioButton(self.i18n.MONITORING_MODE_PHYSICAL)
        self.all_virtual_interfaces_radio = QRadioButton(self.i18n.MONITORING_MODE_VIRTUAL)
        self.selected_interfaces_radio = QRadioButton(self.i18n.MONITORING_MODE_SELECTED)

        # Subtitle descriptions (visible below each radio, replaces tooltips)
        is_dark = style_utils.is_dark_mode()
        subtitle_color = style_constants.SUBTLE_TEXT_COLOR_DARK if is_dark else style_constants.SUBTLE_TEXT_COLOR_LIGHT
        subtitle_style = f"color: {subtitle_color}; font-size: 10px; margin-left: 22px; margin-bottom: 4px;"

        radio_subtitle_pairs = [
            (self.auto_interface_radio, self.i18n.MONITORING_MODE_AUTO_SUBTITLE),
            (self.all_physical_interfaces_radio, self.i18n.MONITORING_MODE_PHYSICAL_SUBTITLE),
            (self.all_virtual_interfaces_radio, self.i18n.MONITORING_MODE_VIRTUAL_SUBTITLE),
            (self.selected_interfaces_radio, self.i18n.MONITORING_MODE_SELECTED_SUBTITLE),
        ]

        for radio, subtitle_text in radio_subtitle_pairs:
            radio.toggled.connect(self._on_mode_toggled)
            interfaces_layout.addWidget(radio)
            subtitle = QLabel(subtitle_text)
            subtitle.setWordWrap(True)
            subtitle.setStyleSheet(subtitle_style)
            interfaces_layout.addWidget(subtitle)

        self.interface_scroll = QScrollArea()
        self.interface_scroll.setWidgetResizable(True)
        # Ensure scroll area and its viewport are transparent
        self.interface_scroll.setStyleSheet("""
            QScrollArea { border: none; background: transparent; }
            QScrollArea > QWidget > QWidget { background: transparent; }
        """)
        self.interface_scroll.viewport().setAutoFillBackground(False)
        self.interface_scroll.setVisible(False) # Default to hidden, shown only if mode is 'selected'

        interfaces_container = QWidget()
        interfaces_container.setStyleSheet("background: transparent;")
        self.interfaces_container_layout = QVBoxLayout(interfaces_container)
        self.interfaces_container_layout.setSpacing(constants.layout.VERTICAL_SPACING)

        self._populate_interface_list()

        interfaces_container.setLayout(self.interfaces_container_layout)
        self.interface_scroll.setWidget(interfaces_container)

        interfaces_layout.addWidget(self.interface_scroll)
        layout.addWidget(interfaces_group)
        layout.addStretch()

    def _on_mode_toggled(self, checked: bool):
        self._update_visibility()
        if checked:
            self.on_change()

    def _update_visibility(self):
        should_be_visible = self.selected_interfaces_radio.isChecked()
        if self.interface_scroll.isVisible() != should_be_visible:
            self.interface_scroll.setVisible(should_be_visible)
            self.layout_changed.emit()

    def _populate_interface_list(self):
        # Clear existing
        while self.interfaces_container_layout.count():
            child = self.interfaces_container_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        
        self.interface_checkboxes.clear()

        if self.available_interfaces:
            for iface in sorted(self.available_interfaces):
                checkbox = Win11Toggle(iface)
                self.interface_checkboxes[iface] = checkbox
                checkbox.toggled.connect(self.on_change)
                self.interfaces_container_layout.addWidget(checkbox)
        else:
            no_iface_label = QLabel(self.i18n.NO_INTERFACES_FOUND)
            is_dark = style_utils.is_dark_mode()
            subtle_color = style_constants.SUBTLE_TEXT_COLOR_DARK if is_dark else style_constants.SUBTLE_TEXT_COLOR_LIGHT
            no_iface_label.setStyleSheet(f"color: {subtle_color}; font-style: italic;")
            self.interfaces_container_layout.addWidget(no_iface_label)
        
        self.interfaces_container_layout.addStretch()

    def update_interface_list(self, new_interfaces: List[str]):
        self.available_interfaces = new_interfaces or []
        self._populate_interface_list()
        # Note: calling code needs to re-apply selection state (load_settings) after update if needed

    def load_settings(self, config: Dict[str, Any]):
        mode = config.get("interface_mode", "auto")
        if mode == "auto":
            self.auto_interface_radio.setChecked(True)
        elif mode == "all_physical":
            self.all_physical_interfaces_radio.setChecked(True)
        elif mode == "all_virtual":
            self.all_virtual_interfaces_radio.setChecked(True)
        elif mode == "selected":
            self.selected_interfaces_radio.setChecked(True)
        
        self._update_visibility()
        
        selected_list = config.get("selected_interfaces", [])
        for iface, checkbox in self.interface_checkboxes.items():
            if iface in selected_list:
                checkbox.setChecked(True)
            else:
                checkbox.setChecked(False)

    def get_settings(self) -> Dict[str, Any]:
        mode = "auto"
        if self.all_physical_interfaces_radio.isChecked(): mode = "all_physical"
        elif self.all_virtual_interfaces_radio.isChecked(): mode = "all_virtual"
        elif self.selected_interfaces_radio.isChecked(): mode = "selected"
        
        selected = [iface for iface, cb in self.interface_checkboxes.items() if cb.isChecked()]
        
        return {
            "interface_mode": mode,
            "selected_interfaces": selected
        }


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/pages/hardware.py
# ═════════════════════════════════════════════════════════════════════════

"""
Hardware Monitoring Settings Page.
"""
from typing import Dict, Any, Callable

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import QWidget, QVBoxLayout, QComboBox, QLabel, QGridLayout

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.components import Win11Toggle, CollapsibleSection

class HardwarePage(QWidget):
    layout_changed = pyqtSignal()

    def __init__(self, i18n, on_change: Callable[[], None]):
        super().__init__()
        self.i18n = i18n
        self.on_change = on_change
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(constants.layout.GROUP_BOX_SPACING)

        # --- Hardware Monitoring Section (expanded by default) ---
        hw_section = CollapsibleSection(self.i18n.HARDWARE_MONITORING_GROUP, expanded=True)
        hw_section.toggled.connect(lambda: self.layout_changed.emit())
        hw_layout = QGridLayout()
        hw_layout.setVerticalSpacing(10)
        hw_layout.setHorizontalSpacing(8)

        cpu_label = QLabel(self.i18n.MONITOR_CPU_LABEL)
        self.monitor_cpu = Win11Toggle(label_text="")
        self.monitor_cpu.toggled.connect(self._on_monitor_toggled)

        gpu_label = QLabel(self.i18n.MONITOR_GPU_LABEL)
        self.monitor_gpu = Win11Toggle(label_text="")
        self.monitor_gpu.toggled.connect(self._on_monitor_toggled)

        ram_label = QLabel(self.i18n.MONITOR_RAM_LABEL)
        self.monitor_ram = Win11Toggle(label_text="")
        self.monitor_ram.toggled.connect(self.on_change)

        vram_label = QLabel(self.i18n.MONITOR_VRAM_LABEL)
        self.monitor_vram = Win11Toggle(label_text="")
        self.monitor_vram.toggled.connect(self.on_change)

        temps_label = QLabel(self.i18n.SHOW_HARDWARE_TEMPS_LABEL)
        self.show_temps = Win11Toggle(label_text="")
        self.show_temps.toggled.connect(self.on_change)

        power_label = QLabel(self.i18n.SHOW_HARDWARE_POWER_LABEL)
        self.show_power = Win11Toggle(label_text="")
        self.show_power.toggled.connect(self.on_change)

        temps_note = QLabel(self.i18n.HARDWARE_TEMPS_LIMITATION_NOTE)
        temps_note.setWordWrap(True)
        temps_note.setStyleSheet("color: gray; font-size: 10px;")

        hw_layout.addWidget(cpu_label, 0, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.monitor_cpu, 0, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(ram_label, 1, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.monitor_ram, 1, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(gpu_label, 2, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.monitor_gpu, 2, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(vram_label, 3, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.monitor_vram, 3, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(temps_label, 4, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.show_temps, 4, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(power_label, 5, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.show_power, 5, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(temps_note, 6, 0, 1, 2)

        style_label = QLabel(self.i18n.HARDWARE_INDICATOR_STYLE_LABEL)
        self.label_style = QComboBox()
        self.label_style.addItem(self.i18n.HARDWARE_LABEL_STYLE_COLORED_ICONS, userData="icons_colored")
        self.label_style.addItem(self.i18n.HARDWARE_LABEL_STYLE_MONOCHROME_ICONS, userData="icons_monochrome")
        self.label_style.addItem(self.i18n.HARDWARE_LABEL_STYLE_TEXT_LABELS, userData="text")
        self.label_style.currentIndexChanged.connect(self.on_change)

        hw_layout.addWidget(style_label, 7, 0, Qt.AlignmentFlag.AlignVCenter)
        hw_layout.addWidget(self.label_style, 7, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        hw_section.contentLayout().addLayout(hw_layout)
        layout.addWidget(hw_section)

        # --- Widget Display Mode Section (collapsed by default) ---
        display_section = CollapsibleSection(self.i18n.WIDGET_DISPLAY_MODE_LABEL, expanded=False)
        display_section.toggled.connect(lambda: self.layout_changed.emit())

        self.display_mode_combo = QComboBox()
        self.display_mode_combo.addItem(self.i18n.DISPLAY_MODE_NETWORK, userData="network_only")
        self.display_mode_combo.addItem(self.i18n.DISPLAY_MODE_COMBINED, userData="side_by_side")
        self.display_mode_combo.addItem(self.i18n.DISPLAY_MODE_STACKED_COLUMN, userData="side_by_stack")
        self.display_mode_combo.addItem(self.i18n.DISPLAY_MODE_CYCLE, userData="cycle")
        self.display_mode_combo.currentIndexChanged.connect(self.on_change)
        display_section.contentLayout().addWidget(self.display_mode_combo)

        note_label = QLabel(self.i18n.HARDWARE_GRAPH_NOTE)
        note_label.setWordWrap(True)
        note_label.setStyleSheet("color: gray; font-size: 10px;")
        display_section.contentLayout().addWidget(note_label)

        layout.addWidget(display_section)

        # --- Display Order Section (collapsed by default) ---
        order_section = CollapsibleSection(self.i18n.WIDGET_DISPLAY_ORDER_LABEL, expanded=False)
        order_section.toggled.connect(lambda: self.layout_changed.emit())
        order_layout = QGridLayout()

        self.pos_combos = []
        for i in range(3):
            label = QLabel(getattr(self.i18n, f"ORDER_POSITION_{i+1}"))
            combo = QComboBox()
            combo.addItem(self.i18n.ORDER_TYPE_NETWORK, userData="network")
            combo.addItem(self.i18n.ORDER_TYPE_CPU, userData="cpu")
            combo.addItem(self.i18n.ORDER_TYPE_GPU, userData="gpu")
            combo.addItem(self.i18n.ORDER_TYPE_NONE, userData="none")

            combo.currentIndexChanged.connect(lambda _, idx=i: self._on_pos_changed(idx))
            order_layout.addWidget(label, i, 0)
            order_layout.addWidget(combo, i, 1)
            self.pos_combos.append(combo)

        order_section.contentLayout().addLayout(order_layout)
        layout.addWidget(order_section)

        layout.addStretch()

    def load_settings(self, config: Dict[str, Any]):
        # Block signals to prevent setChecked from triggering _on_monitor_toggled
        # which would auto-switch the display mode dropdown unexpectedly during load.
        self.monitor_cpu.blockSignals(True)
        self.monitor_gpu.blockSignals(True)
        self.monitor_ram.blockSignals(True)
        self.monitor_vram.blockSignals(True)
        self.show_temps.blockSignals(True)
        self.show_power.blockSignals(True)

        self.monitor_cpu.setChecked(config.get("monitor_cpu_enabled", False))
        self.monitor_gpu.setChecked(config.get("monitor_gpu_enabled", False))
        self.monitor_ram.setChecked(config.get("monitor_ram_enabled", False))
        self.monitor_vram.setChecked(config.get("monitor_vram_enabled", False))
        self.show_temps.setChecked(config.get("show_hardware_temps", False))
        self.show_power.setChecked(config.get("show_hardware_power", False))

        style_val = config.get("hardware_label_style", "icons_colored")
        style_idx = self.label_style.findData(style_val)
        if style_idx >= 0:
            self.label_style.setCurrentIndex(style_idx)

        self.monitor_cpu.blockSignals(False)
        self.monitor_gpu.blockSignals(False)
        self.monitor_ram.blockSignals(False)
        self.monitor_vram.blockSignals(False)
        self.show_temps.blockSignals(False)
        self.show_power.blockSignals(False)
        
        mode = config.get("widget_display_mode", "network_only")
        if mode == "side_by_side" and config.get("stack_hardware_stats", False):
            mode = "side_by_stack"
            
        index = self.display_mode_combo.findData(mode)
        if index >= 0:
            self.display_mode_combo.setCurrentIndex(index)
            
        order = config.get("widget_display_order", ["network", "cpu", "gpu"])
        for i, combo in enumerate(self.pos_combos):
            val = order[i] if i < len(order) else "none"
            idx = combo.findData(val)
            if idx >= 0:
                combo.setCurrentIndex(idx)

    def _on_monitor_toggled(self, checked: bool):
        """Handle monitor toggling with auto-mode switching."""
        if checked:
            current_mode = self.display_mode_combo.currentData()
            if current_mode == "network_only":
                idx = self.display_mode_combo.findData("side_by_side")
                if idx >= 0:
                    self.display_mode_combo.setCurrentIndex(idx)
        
        self.on_change()

    def _on_pos_changed(self, combo_index: int):
        """Prevents duplicate positional items by auto-swapping with the absent item."""
        values = [c.currentData() for c in self.pos_combos]
        new_val = values[combo_index]
        if new_val == "none":
            self.on_change()
            return
            
        for i in range(3):
            if i != combo_index and values[i] == new_val:
                used = set(values)
                missing = {"network", "cpu", "gpu"} - used
                if missing:
                    next_item = list(missing)[0]
                    idx = self.pos_combos[i].findData(next_item)
                    if idx >= 0:
                        self.pos_combos[i].blockSignals(True)
                        self.pos_combos[i].setCurrentIndex(idx)
                        self.pos_combos[i].blockSignals(False)
                break
        self.on_change()

    def get_settings(self) -> Dict[str, Any]:
        order = [c.currentData() for c in self.pos_combos]
        mode = self.display_mode_combo.currentData()
        
        return {
            "monitor_cpu_enabled": self.monitor_cpu.isChecked(),
            "monitor_gpu_enabled": self.monitor_gpu.isChecked(),
            "monitor_ram_enabled": self.monitor_ram.isChecked(),
            "monitor_vram_enabled": self.monitor_vram.isChecked(),
            "show_hardware_temps": self.show_temps.isChecked(),
            "show_hardware_power": self.show_power.isChecked(),
            "hardware_label_style": self.label_style.currentData(),
            "stack_hardware_stats": mode == "side_by_stack",
            "widget_display_mode": "side_by_side" if mode == "side_by_stack" else mode,
            "widget_display_order": order
        }


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/settings/dialog.py
# ═════════════════════════════════════════════════════════════════════════

"""
Settings Dialog Module for NetSpeedTray.

Provides the `SettingsDialog` class for configuring application settings with a modern,
Windows 11-inspired UI featuring a sidebar navigation and native-looking toggles/sliders.
Handles live updates to the parent widget via signals and throttling.
"""

from __future__ import annotations

# [merged] from netspeedtray.core.controller import StatsController

import logging
import shutil
from typing import Any, Dict, List, Optional, TYPE_CHECKING

# Use TYPE_CHECKING to avoid circular import issues at runtime
# [merged] if TYPE_CHECKING:
# [merged]     from netspeedtray.views.widget import NetworkSpeedWidget
# [merged] 
from PyQt6.QtCore import Qt, pyqtSignal, QTimer
from PyQt6.QtGui import QColor, QFont, QIcon, QCloseEvent
from PyQt6.QtWidgets import (
    QApplication, QColorDialog, QDialog, QFileDialog, QFontDialog,
    QHBoxLayout, QListWidget, QMessageBox, QPushButton, QScrollArea,
    QStackedWidget, QVBoxLayout, QWidget
)

# --- Custom Application Imports ---
# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import styles as style_utils
# [merged] from netspeedtray.utils.helpers import get_app_data_path, get_app_asset_path
# [merged] from netspeedtray.utils.styles import is_dark_mode
# [merged] from netspeedtray.utils.support_bundle import build_support_bundle

# --- Settings Pages ---
# [merged] from netspeedtray.views.settings.pages.units import UnitsPage
# [merged] from netspeedtray.utils.config import ConfigManager
# [merged] from netspeedtray.views.settings.pages.interfaces import InterfacesPage
# [merged] from netspeedtray.views.settings.pages.general import GeneralPage
# [merged] from netspeedtray.views.settings.pages.appearance import AppearancePage
# [merged] from netspeedtray.views.settings.pages.colors import ColorsPage
# [merged] from netspeedtray.views.settings.pages.hardware import HardwarePage
# [merged] from netspeedtray.constants.update_mode import UpdateMode


class SettingsDialog(QDialog):
    """
    Dialog window for configuring NetSpeedTray settings.

    Features sidebar navigation, live preview updates (throttled),
    and custom Win11-styled controls.
    """
    settings_changed = pyqtSignal(dict) #: Signal emitted when settings are changed (throttled).

    def __init__(
        self,
        main_widget: "NetworkSpeedWidget",
        config: Dict[str, Any],
        version: str,
        i18n: constants.I18nStrings,
        available_interfaces: Optional[List[str]] = None,
        is_startup_enabled: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        """
        Initializes the settings dialog.
        """
        super().__init__(parent)
        self.parent_widget = main_widget
        self.logger = logging.getLogger(f"NetSpeedTray.{self.__class__.__name__}")
        self.logger.debug("Initializing SettingsDialog...")

        self.config = config.copy() # Work on a copy to allow cancellation
        self.original_config = config.copy() # Keep original for rollback on reject
        self.version = version
        self.i18n = i18n
        self.initial_language = self.i18n.language
        self.available_interfaces = available_interfaces or []
        self.startup_enabled_initial_state = is_startup_enabled
        self._user_chose_default_color = False

        self._ui_setup_done = False
        
        # Timer for throttling live setting updates
        self._update_timer = QTimer(self)
        self._update_timer.setSingleShot(True)
        self._update_timer.setInterval(constants.ui.dialogs.THROTTLE_INTERVAL_MS)
        self._update_timer.timeout.connect(self._emit_settings_changed_throttled)

        self.setWindowTitle(f"{constants.app.APP_NAME} {self.i18n.SETTINGS_WINDOW_TITLE} v{self.version}")
        
        try:
            icon_filename = getattr(constants.app, 'ICON_FILENAME', 'NetSpeedTray.ico')
            icon_path = get_app_asset_path(icon_filename)
            if icon_path.exists():
                self.setWindowIcon(QIcon(str(icon_path)))
            else:
                self.logger.warning(f"Icon file not found at {icon_path}")
        except Exception as e:
            self.logger.error(f"Error setting window icon: {e}", exc_info=True)
            
        # Apply the main dialog style from our style engine
        self.setStyleSheet(style_utils.dialog_style())

        # --- Initialization Steps ---
        self.setup_ui()
        self._init_ui_state()
        self._connect_signals()

        # Fixed dialog size — pages scroll if taller than available space
        self.setMinimumSize(550, 400)
        screen = self.screen() or QApplication.primaryScreen()
        if screen:
            avail = screen.availableGeometry()
            initial_h = min(600, avail.height() - 80)
            self.resize(650, max(450, initial_h))
            # Center on available geometry (excludes taskbar)
            self.move(
                avail.center().x() - self.width() // 2,
                avail.center().y() - self.height() // 2
            )
        else:
            self.resize(650, 560)

        self.logger.debug("SettingsDialog initialization completed.")


    def setup_ui(self) -> None:
        """Creates and arranges all UI elements within the dialog."""
        try:
            main_layout = QHBoxLayout(self)
            main_layout.setContentsMargins(0, 0, 0, 0)
            main_layout.setSpacing(0)

            # --- Sidebar ---
            sidebar_container = QWidget()
            sidebar_container.setObjectName("sidebarContainer")
            sidebar_layout = QVBoxLayout(sidebar_container)
            sidebar_layout.setContentsMargins(0,0,0,0)
            self.sidebar = QListWidget()
            self.sidebar.setFixedWidth(constants.layout.SIDEBAR_WIDTH)
            self.sidebar.setMinimumWidth(180)
            self.sidebar.setStyleSheet(style_utils.sidebar_style())
            self.sidebar.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            self.sidebar.addItems([
                self.i18n.GENERAL_SETTINGS_GROUP,
                self.i18n.APPEARANCE_SETTINGS_GROUP,
                self.i18n.COLOR_CODING_GROUP,
                self.i18n.HARDWARE_MONITORING_GROUP,
                self.i18n.UNITS_GROUP,
                self.i18n.NETWORK_INTERFACES_GROUP,
            ])
            self.sidebar.setCurrentRow(0)
            sidebar_layout.addWidget(self.sidebar)
            main_layout.addWidget(sidebar_container)

            # --- Content Area ---
            content_widget = QWidget()
            content_widget.setObjectName("contentWidget")
            content_layout = QVBoxLayout(content_widget)
            content_layout.setContentsMargins(
                constants.layout.MAIN_MARGIN, constants.layout.MAIN_MARGIN,
                constants.layout.MAIN_MARGIN, constants.layout.MAIN_MARGIN
            )
            content_layout.setSpacing(constants.layout.MAIN_SPACING)

            self.stack = QStackedWidget()
            content_layout.addWidget(self.stack)

            # Instantiate Pages
            self.general_page = GeneralPage(self.i18n, self._schedule_settings_update)
            self.appearance_page = AppearancePage(
                self.i18n,
                self._schedule_settings_update,
                self._open_font_dialog,
                self._open_color_dialog
            )

            self.colors_page = ColorsPage(
                self.i18n,
                self._schedule_settings_update,
                self._open_color_dialog
            )

            self.hardware_page = HardwarePage(self.i18n, self._schedule_settings_update)
            self.units_page = UnitsPage(self.i18n, self._schedule_settings_update)
            self.interfaces_page = InterfacesPage(
                self.i18n,
                self.available_interfaces,
                self._schedule_settings_update
            )

            # Add pages wrapped in scroll areas (order matches sidebar)
            for page in [
                self.general_page,       # 0 - General
                self.appearance_page,    # 1 - Appearance
                self.colors_page,        # 2 - Color Coding
                self.hardware_page,      # 3 - Hardware
                self.units_page,         # 4 - Display
                self.interfaces_page,    # 5 - Interfaces
            ]:
                self.stack.addWidget(self._wrap_in_scroll(page))

            # --- Bottom Buttons (Support Bundle / Cancel / Save) ---
            button_layout = QHBoxLayout()
            self.export_log_button = QPushButton(self.i18n.EXPORT_SUPPORT_BUNDLE_BUTTON)
            self.export_log_button.setStyleSheet(style_utils.button_style())
            self.export_log_button.setToolTip(self.i18n.EXPORT_SUPPORT_BUNDLE_TOOLTIP)
            self.export_log_button.clicked.connect(self.export_support_bundle)
            button_layout.addWidget(self.export_log_button)
            button_layout.addStretch()
            self.cancel_button = QPushButton(self.i18n.CANCEL_BUTTON)
            self.cancel_button.setStyleSheet(style_utils.button_style())
            self.save_button = QPushButton(self.i18n.SAVE_BUTTON)
            self.save_button.setStyleSheet(style_utils.button_style(accent=True))
            self.save_button.setDefault(True)
            button_layout.addWidget(self.cancel_button)
            button_layout.addWidget(self.save_button)
            content_layout.addLayout(button_layout)

            content_widget.setMinimumWidth(300) 
            main_layout.addWidget(content_widget, stretch=1)

            self.sidebar.currentRowChanged.connect(self._on_sidebar_selection_changed)
            self.cancel_button.clicked.connect(self._cancel_and_close)
            self.save_button.clicked.connect(self._save_and_close)

            self._ui_setup_done = True

            self.logger.debug(f"UI setup completed. Stack has {self.stack.count()} pages.")
        except Exception as e:
            self.logger.error(f"Error setting up UI: {e}", exc_info=True)
            QMessageBox.critical(
                self, self.i18n.ERROR_TITLE,
                self.i18n.ERROR_UI_SETUP_FAILED.format(error=str(e))
            )
            QTimer.singleShot(0, self.reject)

    @staticmethod
    def _wrap_in_scroll(page: QWidget) -> QScrollArea:
        """Wraps a settings page in a frameless, transparent scroll area."""
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setStyleSheet("QScrollArea { background: transparent; border: none; }")
        scroll.setWidget(page)
        return scroll

    def _init_ui_state(self) -> None:
        """Loads current configuration into all UI elements and restores window position."""
        self.logger.debug("Initializing UI state from config...")
        try:
            self.general_page.load_settings(self.config, self.startup_enabled_initial_state)
            self.appearance_page.load_settings(self.config)
            self.colors_page.load_settings(self.config)
            self.hardware_page.load_settings(self.config)
            self.units_page.load_settings(self.config)
            self.interfaces_page.load_settings(self.config)
            
            # Restore window position if saved (validate against available geometry)
            saved_pos = self.config.get("settings_window_pos")
            if saved_pos and isinstance(saved_pos, dict):
                 x, y = saved_pos.get("x"), saved_pos.get("y")
                 if x is not None and y is not None:
                     screen = self.screen() or QApplication.primaryScreen()
                     if screen:
                         avail = screen.availableGeometry()
                         x = max(avail.left(), min(x, avail.right() - self.width()))
                         y = max(avail.top(), min(y, avail.bottom() - self.height()))
                     self.move(x, y)
                     self.logger.debug(f"Restored Settings Dialog position to ({x}, {y})")

        except Exception as e:
             self.logger.error(f"Error initializing UI state: {e}", exc_info=True)

    def _connect_signals(self) -> None:
        """Connects additional global signals."""
        self.appearance_page.layout_changed.connect(self._adjust_size_and_reposition)
        self.interfaces_page.layout_changed.connect(self._adjust_size_and_reposition)
        self.hardware_page.layout_changed.connect(self._adjust_size_and_reposition)
        # When Force MB toggle is changed, ensure SMART update_rate is not selected
        try:
            self.units_page.speed_display_mode.toggled.connect(self._on_force_mb_toggled)
        except Exception:
            # Defensive: if widget API differs, ignore
            pass

    def _on_force_mb_toggled(self, checked: bool) -> None:
        """When Force MB is toggled, ensure update_rate SMART is not selected when Force MB is OFF.

        If the toggle is turned OFF (auto mode) and the update rate slider is on SMART (position 0),
        move it to AGGRESSIVE (1s) to prevent jitter. This enforces the UI-level rule immediately
        so users can't save an incompatible combination.
        """
        try:
            # If turned off, ensure GeneralPage slider isn't set to SMART
            if not checked and hasattr(self, 'general_page'):
                try:
                    if self.general_page.update_rate.value() == 0:
                        self.general_page.update_rate.setValue(1)
                        self.general_page.update_rate.setValueText(self.general_page._format_update_rate_label(1))
                        # Propagate change immediately
                        self._schedule_settings_update()
                except Exception:
                    pass
        except Exception:
            pass

    def _on_sidebar_selection_changed(self, row: int) -> None:
        """Handles sidebar row changes to switch the stacked page."""
        self.stack.setCurrentIndex(row)

    def _adjust_size_and_reposition(self) -> None:
        """Ensures dialog stays within screen bounds after layout changes."""
        screen = self.screen()
        if not screen:
            return
        avail = screen.availableGeometry()
        geo = self.geometry()
        x = max(avail.left(), min(geo.x(), avail.right() - geo.width()))
        y = max(avail.top(), min(geo.y(), avail.bottom() - geo.height()))
        if x != geo.x() or y != geo.y():
            self.move(x, y)

    def _schedule_settings_update(self) -> None:
        """Starts the throttle timer to emit settings_changed."""
        if not self._ui_setup_done: return
        self._update_timer.start()

    def _emit_settings_changed_throttled(self) -> None:
        """Emits the settings_changed signal with the current configuration."""
        current_settings = self.get_settings()
        self.settings_changed.emit(current_settings)

    def get_settings(self) -> Dict[str, Any]:
        """Collects settings from all pages."""
        try:
            settings = self.config.copy()
            settings.update(self.general_page.get_settings())
            settings.update(self.appearance_page.get_settings())
            settings.update(self.colors_page.get_settings())
            settings.update(self.hardware_page.get_settings())
            settings.update(self.units_page.get_settings())
            settings.update(self.interfaces_page.get_settings())
            
            # Save current window position
            settings["settings_window_pos"] = {"x": self.pos().x(), "y": self.pos().y()}
            
            # Re-implement color logic check:
            if self._user_chose_default_color:
                settings["color_is_automatic"] = False
            else:
                 settings["color_is_automatic"] = self.original_config.get("color_is_automatic", True)
                 
            # UI-level rule: if Force MB is OFF (speed_display_mode == 'auto') then SMART
            # adaptive update mode is not allowed because it causes rapid unit flips.
            # Enforce at UI collection time by forcing to 1s (AGGRESSIVE) when needed.
            if settings.get("speed_display_mode") == "auto" and float(settings.get("update_rate", 1.0)) <= 0:
                self.logger.info("Force MB is off and SMART was selected; forcing update_rate to %ss", UpdateMode.AGGRESSIVE)
                settings["update_rate"] = float(UpdateMode.AGGRESSIVE)

            return settings
        except Exception as e:
            self.logger.error(f"Error collecting settings: {e}", exc_info=True)
            return {}

    # --- Callbacks ---

    def _open_font_dialog(self, initial_font: QFont, target: str = "main") -> None:
        font, ok = QFontDialog.getFont(initial_font, self)
        if ok:
            if target == "main":
                self.appearance_page.set_font_family(font)
            else:
                self.appearance_page.set_arrow_font_family(font)

    def _open_color_dialog(self, key_name: str) -> None:
        # Get current color from the correct page to set initial state
        if key_name in ["high_speed_color", "low_speed_color"]:
            current_settings = self.colors_page.get_settings()
        else:
            current_settings = self.appearance_page.get_settings()
            
        initial_hex = current_settings.get(key_name, "#FFFFFF")
        
        color = QColorDialog.getColor(QColor(initial_hex), self, "Select Color")
        if color.isValid():
            new_hex = color.name().upper()
            if key_name in ["high_speed_color", "low_speed_color"]:
                self.colors_page.set_color_input(key_name.replace("_color", ""), new_hex)
            else:
                self.appearance_page.set_color_input(key_name.replace("_color", ""), new_hex)
            
            if key_name == "default_color":
                self._user_chose_default_color = True
            self._schedule_settings_update()

    def export_support_bundle(self) -> None:
        """Exports a sanitized bundle (logs + config + system info) for bug reports."""
        self.logger.info("Support bundle export requested.")
        try:
            default_name = (
                f"NetSpeedTray_Support_"
                f"{__import__('datetime').datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
            )
            from pathlib import Path
            default_dir = Path.home() / "Desktop"
            default_path = str(default_dir / default_name) if default_dir.exists() else default_name

            dest_path, _ = QFileDialog.getSaveFileName(
                self,
                self.i18n.EXPORT_SUPPORT_BUNDLE_TITLE,
                default_path,
                "Zip files (*.zip);;All Files (*)",
            )

            if not dest_path:
                return

            written = build_support_bundle(
                destination_zip=Path(dest_path),
                config=self.config,
            )
            self.logger.info("Support bundle written to %s", written)
            QMessageBox.information(
                self,
                self.i18n.SUCCESS_TITLE,
                self.i18n.SUPPORT_BUNDLE_SUCCESS_MESSAGE.format(file_path=str(written)),
            )
        except Exception as e:
            self.logger.error("Failed to export support bundle: %s", e, exc_info=True)
            QMessageBox.critical(
                self,
                self.i18n.ERROR_TITLE,
                self.i18n.SUPPORT_BUNDLE_ERROR_MESSAGE.format(error=str(e)),
            )

    def update_interface_list(self, new_interfaces: List[str]) -> None:
        """Updates the list of available network interfaces."""
        self.available_interfaces = new_interfaces
        if hasattr(self, 'interfaces_page'):
            self.interfaces_page.update_interface_list(new_interfaces)
            # Re-apply current selection
            self.interfaces_page.load_settings(self.get_settings())

    def reset_with_config(self, config: Dict[str, Any], is_startup_enabled: bool) -> None:
        """Resets the UI state with a new configuration dictionary."""
        self.config = config.copy()
        self.original_config = config.copy()
        self.startup_enabled_initial_state = is_startup_enabled
        self._user_chose_default_color = False
        self._init_ui_state()

    def _save_and_close(self) -> None:
        """Saves settings and closes."""
        self.logger.debug("Save and close requested.")
        try:
            final_settings = self.get_settings()
            if not final_settings:
                self.logger.warning("Could not retrieve settings from pages.")
                return

            selected_language = final_settings.get("language")
            language_changed = selected_language and (selected_language != self.initial_language)

            # Apply settings to the main widget/application
            if hasattr(self.parent_widget, 'handle_settings_changed'):
                self.parent_widget.handle_settings_changed(final_settings, save_to_disk=True)
            
            # Determine startup change
            requested_startup = final_settings.get("start_with_windows", False)
            if requested_startup != self.startup_enabled_initial_state:
                 if hasattr(self.parent_widget, 'toggle_startup'):
                     self.parent_widget.toggle_startup(requested_startup)

            if language_changed:
                QMessageBox.information(
                    self, self.i18n.LANGUAGE_RESTART_TITLE, 
                    self.i18n.LANGUAGE_RESTART_MESSAGE
                )
                
            self.hide()
            self.logger.info("Settings saved and dialog hidden.")
        except Exception as e:
            self.logger.error(f"Failed to save settings: {e}", exc_info=True)
            QMessageBox.critical(
                self, self.i18n.ERROR_TITLE,
                f"{self.i18n.SETTINGS_ERROR_MESSAGE}\n\n{str(e)}"
            )

    def _cancel_and_close(self) -> None:
        """Reverts and closes."""
        if hasattr(self.parent_widget, 'handle_settings_changed'):
            self.parent_widget.handle_settings_changed(self.original_config, save_to_disk=False)
        self.hide()

    def closeEvent(self, event: QCloseEvent) -> None:
        self._cancel_and_close()
        event.ignore()


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/app_activity/worker.py
# ═════════════════════════════════════════════════════════════════════════

"""
Background worker for per-application network activity sampling.

The worker runs in a dedicated QThread and only samples while the App Activity
window is open, keeping the main taskbar widget fast and unaffected.
"""

from __future__ import annotations

import logging
import socket
import threading
import time
from collections import defaultdict
from datetime import datetime
from typing import Any, Dict, List, Tuple

import psutil
from PyQt6.QtCore import QObject, pyqtSignal, pyqtSlot


class AppActivityWorker(QObject):
    """
    Collects active network connections grouped by process and estimates
    per-process upload/download rates using process I/O deltas.
    """

    data_ready = pyqtSignal(object)
    error = pyqtSignal(str)

    def __init__(self) -> None:
        super().__init__()
        self.logger = logging.getLogger("NetSpeedTray.AppActivityWorker")
        self._last_sample_time: float | None = None
        self._last_io_counters: Dict[int, Tuple[float, float]] = {}
        self._process_name_cache: Dict[int, str] = {}

    @pyqtSlot()
    def sample(self) -> None:
        """Capture one snapshot and emit normalized payload for the UI."""
        try:
            pid_connections, access_limited = self._collect_connections_by_pid()

            now = time.monotonic()
            elapsed = 0.0 if self._last_sample_time is None else max(0.001, now - self._last_sample_time)

            rows: List[Dict[str, Any]] = []
            next_io_counters: Dict[int, Tuple[float, float]] = {}

            for pid, endpoints in pid_connections.items():
                process_name, download_bps, upload_bps, io_snapshot = self._collect_process_snapshot(
                    pid=pid,
                    elapsed=elapsed,
                )
                if io_snapshot is not None:
                    next_io_counters[pid] = io_snapshot

                unique_endpoints = list(dict.fromkeys(endpoints))

                rows.append(
                    {
                        "process_name": process_name,
                        "pid": pid,
                        "download_bps": download_bps,
                        "upload_bps": upload_bps,
                        "connection_count": len(unique_endpoints),
                        "endpoints": unique_endpoints,
                    }
                )

            rows.sort(
                key=lambda row: (
                    float(row.get("download_bps", 0.0)) + float(row.get("upload_bps", 0.0)),
                    int(row.get("connection_count", 0)),
                ),
                reverse=True,
            )

            self._last_sample_time = now
            self._last_io_counters = next_io_counters

            total_down_bps = sum(float(row["download_bps"]) for row in rows)
            total_up_bps = sum(float(row["upload_bps"]) for row in rows)

            self.data_ready.emit(
                {
                    "updated_at": datetime.now().strftime("%H:%M:%S"),
                    "rows": rows,
                    "total_down_bps": total_down_bps,
                    "total_up_bps": total_up_bps,
                    "access_limited": access_limited,
                }
            )
        except Exception as exc:
            self.logger.error("Failed to sample app activity: %s", exc, exc_info=True)
            self.error.emit(str(exc))

    def _collect_connections_by_pid(self) -> Tuple[Dict[int, List[str]], bool]:
        result: List = []

        def _fetch() -> None:
            try:
                result.append(("ok", psutil.net_connections(kind="inet")))
            except Exception as exc:
                result.append(("err", exc))

        t = threading.Thread(target=_fetch, daemon=True)
        t.start()
        t.join(timeout=2.0)

        if t.is_alive():
            self.logger.warning(
                "psutil.net_connections() timed out after 2s - skipping this collection cycle"
            )
            return defaultdict(list), False

        if not result:
            self.logger.error("net_connections thread exited without a result - skipping cycle")
            return defaultdict(list), False

        status, value = result[0]
        if status == "ok":
            grouped: Dict[int, List[str]] = defaultdict(list)
            for conn in value:
                pid = getattr(conn, "pid", None)
                if pid is None:
                    continue
                endpoint = self._format_connection(conn)
                if endpoint:
                    grouped[int(pid)].append(endpoint)
            return grouped, False
        else:
            self.logger.info(
                "Global net_connections access denied/unavailable. Falling back to best-effort per-process sampling: %s",
                value,
            )
            return self._collect_connections_by_pid_best_effort(), True

    def _collect_connections_by_pid_best_effort(self) -> Dict[int, List[str]]:
        """
        Best-effort fallback for non-admin sessions:
        sample only processes and connections currently accessible.
        """
        grouped: Dict[int, List[str]] = defaultdict(list)
        for proc in psutil.process_iter(["pid"]):
            try:
                pid = int(proc.pid)
                for conn in proc.net_connections(kind="inet"):
                    endpoint = self._format_connection(conn)
                    if endpoint:
                        grouped[pid].append(endpoint)
            except (psutil.NoSuchProcess, psutil.ZombieProcess):
                continue
            except (psutil.AccessDenied, OSError):
                continue
        return grouped

    def _collect_process_snapshot(
        self,
        pid: int,
        elapsed: float,
    ) -> Tuple[str, float, float, Tuple[float, float] | None]:
        """
        Returns process name, download/upload estimates, and latest io snapshot.
        """
        process_name = self._process_name_cache.get(pid, f"PID {pid}")
        download_bps = 0.0
        upload_bps = 0.0

        process: psutil.Process | None = None
        try:
            process = psutil.Process(pid)
            process_name = process.name() or process_name
            self._process_name_cache[pid] = process_name
        except (psutil.NoSuchProcess, psutil.ZombieProcess):
            self._process_name_cache.pop(pid, None)
            return process_name, download_bps, upload_bps, None
        except (psutil.AccessDenied, OSError):
            pass

        if process is None:
            return process_name, download_bps, upload_bps, None

        try:
            io = process.io_counters()
            read_bytes = float(getattr(io, "read_bytes", 0.0) or 0.0)
            write_bytes = float(getattr(io, "write_bytes", 0.0) or 0.0)
            io_snapshot = (read_bytes, write_bytes)

            previous = self._last_io_counters.get(pid)
            if previous is not None and elapsed > 0:
                download_bps = max(0.0, (read_bytes - previous[0]) / elapsed)
                upload_bps = max(0.0, (write_bytes - previous[1]) / elapsed)
            return process_name, download_bps, upload_bps, io_snapshot
        except (psutil.NoSuchProcess, psutil.ZombieProcess):
            self._process_name_cache.pop(pid, None)
            return process_name, download_bps, upload_bps, None
        except (psutil.AccessDenied, OSError):
            # Keep row visible but with zeroed speed if process counters are inaccessible.
            return process_name, download_bps, upload_bps, None

    def _format_connection(self, conn: Any) -> str:
        protocol = self._get_protocol_name(getattr(conn, "type", 0))
        local_addr = self._format_address(getattr(conn, "laddr", None))
        remote_addr = self._format_address(getattr(conn, "raddr", None))
        status = str(getattr(conn, "status", "") or "").strip()
        suffix = f" {status}" if status and status.upper() != "NONE" else ""
        return f"{protocol} {local_addr} -> {remote_addr}{suffix}"

    @staticmethod
    def _get_protocol_name(sock_type: int) -> str:
        if sock_type == socket.SOCK_STREAM:
            return "TCP"
        if sock_type == socket.SOCK_DGRAM:
            return "UDP"
        return "IP"

    @staticmethod
    def _format_address(address: Any) -> str:
        if not address:
            return "-"

        host = getattr(address, "ip", None)
        port = getattr(address, "port", None)
        if host is None and isinstance(address, (tuple, list)):
            host = address[0] if len(address) > 0 else None
            port = address[1] if len(address) > 1 else None

        if host is None:
            return "-"
        if port is None:
            return str(host)
        return f"{host}:{port}"


# ═════════════════════════════════════════════════════════════════════════
# MODULE: netspeedtray/views/app_activity/window.py
# ═════════════════════════════════════════════════════════════════════════

"""
Per-application network activity window.

This window is opened on demand from the tray menu and shows active processes
with network connections, connection endpoints, and live usage estimates.
"""

from __future__ import annotations

import logging
from typing import Any, Dict, List

from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QCloseEvent, QIcon, QShowEvent
from PyQt6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils import helpers
# [merged] from netspeedtray.utils.rdp_utils import is_rdp_session
# [merged] from netspeedtray.views.app_activity.worker import AppActivityWorker


class AppActivityWindow(QWidget):
    """Window that presents live per-process network activity details."""

    request_sample = pyqtSignal()
    window_closed = pyqtSignal()

    POLL_INTERVAL_MS = 1000
    ENDPOINT_PREVIEW_LIMIT = 3

    def __init__(self, main_widget: QWidget | None, parent: QWidget | None = None, i18n=None) -> None:
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        self.setWindowFlag(Qt.WindowType.Window, True)

        self._main_widget = main_widget
        self.i18n = i18n
        self.logger = logging.getLogger("NetSpeedTray.AppActivityWindow")

        self._is_closing = False
        self._rows: List[Dict[str, Any]] = []

        self._refresh_timer = QTimer(self)
        self._refresh_timer.setInterval(self.POLL_INTERVAL_MS)
        self._refresh_timer.timeout.connect(self.request_sample.emit)

        self._build_ui()
        self._apply_icon()
        self._position_window()
        self._init_worker_thread()

    def _build_ui(self) -> None:
        self.setWindowTitle(f"{constants.app.APP_NAME} - {self._tr('APP_ACTIVITY_WINDOW_TITLE', 'App Network Activity')}")
        self.resize(980, 620)

        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        self.summary_label = QLabel(self._tr("APP_ACTIVITY_LOADING_MESSAGE", "Loading application activity..."), self)
        self.summary_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        root.addWidget(self.summary_label)

        self.hint_label = QLabel(
            self._tr(
                "APP_ACTIVITY_HINT_TEXT",
                "Per-app speed is estimated from process I/O deltas while connections are active.",
            ),
            self,
        )
        self.hint_label.setWordWrap(True)
        self.hint_label.setStyleSheet("color: #808080;")
        root.addWidget(self.hint_label)

        self.table = QTableWidget(self)
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels(
            [
                self._tr("APP_ACTIVITY_PROCESS_HEADER", "Process"),
                self._tr("APP_ACTIVITY_PID_HEADER", "PID"),
                getattr(self.i18n, "DOWNLOAD_LABEL", "Download"),
                getattr(self.i18n, "UPLOAD_LABEL", "Upload"),
                self._tr("APP_ACTIVITY_CONNECTIONS_HEADER", "Connections"),
                self._tr("APP_ACTIVITY_ENDPOINTS_HEADER", "Endpoints"),
            ]
        )
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.itemSelectionChanged.connect(self._update_details_for_selection)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        root.addWidget(self.table, 1)

        details_title = QLabel(self._tr("APP_ACTIVITY_DETAILS_TITLE", "Connection Details"), self)
        root.addWidget(details_title)

        self.details_box = QPlainTextEdit(self)
        self.details_box.setReadOnly(True)
        self.details_box.setMinimumHeight(140)
        root.addWidget(self.details_box)

        button_row = QHBoxLayout()
        button_row.addStretch(1)
        self.refresh_button = QPushButton(self._tr("APP_ACTIVITY_REFRESH_BUTTON", "Refresh"), self)
        self.close_button = QPushButton(self._tr("APP_ACTIVITY_CLOSE_BUTTON", "Close"), self)
        button_row.addWidget(self.refresh_button)
        button_row.addWidget(self.close_button)
        root.addLayout(button_row)

        self.refresh_button.clicked.connect(self.request_sample.emit)
        self.close_button.clicked.connect(self.close)

    def _apply_icon(self) -> None:
        try:
            icon_path = helpers.get_app_asset_path(constants.app.ICON_FILENAME)
            if icon_path.exists():
                self.setWindowIcon(QIcon(str(icon_path)))
        except Exception as exc:
            self.logger.debug("Could not apply app icon: %s", exc)

    def _position_window(self) -> None:
        screen = None
        if self._main_widget is not None and hasattr(self._main_widget, "screen"):
            screen = self._main_widget.screen()
        if screen is None:
            screen = QApplication.primaryScreen()
        if screen is None:
            return

        geom = screen.availableGeometry()
        x = geom.x() + (geom.width() - self.width()) // 2
        y = geom.y() + (geom.height() - self.height()) // 2
        self.move(x, y)

    def _init_worker_thread(self) -> None:
        if is_rdp_session():
            self.logger.info("RDP session detected — App Activity worker will not be started.")
            self.summary_label.setText(
                self._tr(
                    "APP_ACTIVITY_RDP_UNAVAILABLE_MESSAGE",
                    "App Activity is unavailable in Remote Desktop sessions. "
                    "psutil performance data is unreliable in virtualized environments.",
                )
            )
            self.worker_thread = None
            self.worker = None
            return

        self.worker_thread = QThread(self)
        self.worker = AppActivityWorker()
        self.worker.moveToThread(self.worker_thread)
        self.worker.data_ready.connect(self._on_data_ready)
        self.worker.error.connect(self._on_worker_error)
        self.request_sample.connect(self.worker.sample)
        self.worker_thread.start()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        if not self._refresh_timer.isActive():
            self._refresh_timer.start()
        QTimer.singleShot(0, self.request_sample.emit)

    def closeEvent(self, event: QCloseEvent) -> None:
        self._is_closing = True
        if self._refresh_timer.isActive():
            self._refresh_timer.stop()
        if hasattr(self, "worker_thread") and self.worker_thread is not None:
            self.worker_thread.quit()
            self.worker_thread.wait(800)
        self.window_closed.emit()
        event.accept()

    def _on_data_ready(self, payload: Dict[str, Any]) -> None:
        if self._is_closing:
            return

        rows = payload.get("rows", [])
        access_limited = bool(payload.get("access_limited", False))
        self._rows = rows
        self._render_rows(rows)

        if rows:
            download_text = self._format_speed(float(payload.get("total_down_bps", 0.0)))
            upload_text = self._format_speed(float(payload.get("total_up_bps", 0.0)))
            updated_at = payload.get("updated_at", "--:--:--")
            summary = self._tr(
                "APP_ACTIVITY_SUMMARY_TEMPLATE",
                "Live now: {app_count} apps | Download {download} | Upload {upload} | Updated {updated_at}",
            ).format(
                app_count=len(rows),
                download=download_text,
                upload=upload_text,
                updated_at=updated_at,
            )
            if access_limited:
                summary = f"{summary} {self._tr('APP_ACTIVITY_SUMMARY_LIMITED_SUFFIX', '(limited access without admin rights)')}"
            self.summary_label.setText(summary)
            if self.table.rowCount() > 0 and not self.table.selectionModel().selectedRows():
                self.table.selectRow(0)
        else:
            if access_limited:
                empty_text = self._tr(
                    "APP_ACTIVITY_ACCESS_LIMITED_MESSAGE",
                    "Limited permissions detected. Showing only processes you can access.",
                )
            else:
                empty_text = getattr(self.i18n, "NO_APP_DATA_MESSAGE", "No application usage data available.")
            self.summary_label.setText(empty_text)
            self.details_box.setPlainText(empty_text)

    def _on_worker_error(self, error_text: str) -> None:
        self.logger.error("App activity worker error: %s", error_text)
        message = getattr(self.i18n, "APP_USAGE_ERROR_MESSAGE", "Failed to load app usage data.")
        template = self._tr("APP_ACTIVITY_ERROR_TEMPLATE", "{message} ({error})")
        self.summary_label.setText(template.format(message=message, error=error_text))

    def _render_rows(self, rows: List[Dict[str, Any]]) -> None:
        self.table.setRowCount(len(rows))
        for row_index, row in enumerate(rows):
            process_name = str(row.get("process_name", self._tr("APP_ACTIVITY_UNKNOWN_PROCESS", "Unknown")))
            pid = int(row.get("pid", 0))
            download_text = self._format_speed(float(row.get("download_bps", 0.0)))
            upload_text = self._format_speed(float(row.get("upload_bps", 0.0)))
            connections = str(int(row.get("connection_count", 0)))
            preview = self._build_endpoint_preview(row.get("endpoints", []))

            row_values = [process_name, str(pid), download_text, upload_text, connections, preview]
            for col, value in enumerate(row_values):
                item = QTableWidgetItem(value)
                if col in (1, 2, 3, 4):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self.table.setItem(row_index, col, item)

    def _update_details_for_selection(self) -> None:
        selected_rows = self.table.selectionModel().selectedRows()
        if not selected_rows:
            return

        row_index = selected_rows[0].row()
        if row_index < 0 or row_index >= len(self._rows):
            return

        row = self._rows[row_index]
        process_name = str(row.get("process_name", "Unknown"))
        pid = int(row.get("pid", 0))
        endpoints = row.get("endpoints", [])
        if endpoints:
            detail_lines = [f"{idx + 1}. {endpoint}" for idx, endpoint in enumerate(endpoints)]
            details = "\n".join(detail_lines)
        else:
            details = self._tr("APP_ACTIVITY_NO_CONNECTION_DETAILS", "No connection details available.")

        selected_template = self._tr("APP_ACTIVITY_SELECTED_APP_TEMPLATE", "{process_name} (PID {pid})")
        app_header = selected_template.format(process_name=process_name, pid=pid)
        self.details_box.setPlainText(f"{app_header}\n\n{details}")

    def _build_endpoint_preview(self, endpoints: List[Any]) -> str:
        normalized = [str(endpoint) for endpoint in endpoints if endpoint]
        if not normalized:
            return "-"

        preview_items = normalized[: self.ENDPOINT_PREVIEW_LIMIT]
        preview = "; ".join(preview_items)
        remaining = len(normalized) - len(preview_items)
        if remaining > 0:
            suffix = self._tr("APP_ACTIVITY_ENDPOINT_MORE_TEMPLATE", "(+{count} more)").format(count=remaining)
            preview = f"{preview}; {suffix}"
        return preview

    def _format_speed(self, speed_bps: float) -> str:
        if self.i18n is None:
            return f"{speed_bps:.0f} B/s"

        config = getattr(self._main_widget, "config", {}) if self._main_widget is not None else {}
        force_mega = str(config.get("speed_display_mode", "auto")) == "always_mbps"
        unit_type = str(config.get("unit_type", constants.config.defaults.DEFAULT_UNIT_TYPE))
        short_labels = bool(config.get("short_unit_labels", constants.config.defaults.DEFAULT_SHORT_UNIT_LABELS))
        decimal_places = int(config.get("decimal_places", constants.config.defaults.DEFAULT_DECIMAL_PLACES))
        decimal_places = max(0, min(2, decimal_places))

        return helpers.format_speed(
            speed_bps,
            self.i18n,
            force_mega_unit=force_mega,
            decimal_places=decimal_places,
            unit_type=unit_type,
            short_labels=short_labels,
        )

    def _tr(self, key: str, default: str) -> str:
        if self.i18n is None:
            return default
        return str(getattr(self.i18n, key, default))


# ═════════════════════════════════════════════════════════════════════════
# MODULE: monitor.py
# ═════════════════════════════════════════════════════════════════════════

"""
Application entry point and lifecycle management for NetSpeedTray.
"""

# matplotlib's Qt backend setup lives at the top of `views/graph/window.py`
# (the only module that imports matplotlib). Loading it here would cost
# ~30-50 MB of RAM at startup even for users who never open the graph
# window — and most launches never do.

import warnings
# These filters are pattern-only and don't load matplotlib themselves —
# safe to register early so they're in place whenever matplotlib first runs.
warnings.filterwarnings("ignore", "Tight layout not applied")
warnings.filterwarnings("ignore", "constrained_layout not applied")

import logging
import signal
import sys
import os
from typing import Optional

import win32gui
import win32con
import win32api
import win32event
import winerror
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QApplication, QMessageBox

# [merged] from netspeedtray import constants
# [merged] from netspeedtray.utils.config import ConfigManager, ConfigError
# [merged] from netspeedtray.utils.taskbar_utils import get_taskbar_height
# [merged] from netspeedtray.views.widget import NetworkSpeedWidget

class SingleInstanceChecker:
    """
    Ensures that only one instance of the application can run at a time using a system-wide mutex.

    This class is designed to be used as a context manager.
    
    Raises:
        RuntimeError: If another instance of the application is already running or if the
                      mutex cannot be created.
    """
    def __init__(self):
        self.mutex = None
        self.logger = logging.getLogger("NetSpeedTray.SingleInstanceChecker")
        try:
            self.mutex = win32event.CreateMutex(None, False, constants.app.MUTEX_NAME)
            if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
                self.logger.error("Another instance of NetSpeedTray is already running.")
                raise RuntimeError("Application is already running.")
        except win32api.error as e:
            self.logger.error("Failed to create mutex: %s", e)
            raise RuntimeError(f"Failed to create mutex: {e}") from e

    def __enter__(self):
        """Enter the context manager, acquiring the mutex."""
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Exit the context manager, releasing the mutex handle."""
        if self.mutex:
            try:
                win32api.CloseHandle(self.mutex)
            except win32api.error as e:
                self.logger.error("Failed to release mutex: %s", e)

def set_app_working_directory():
    """
    Sets the Current Working Directory (CWD) to the application's root directory.
    This ensures that relative paths (like 'assets/') work correctly regardless
    of how the application was launched (e.g., via Registry Run key).
    """
    try:
        if getattr(sys, 'frozen', False):
            # PyInstaller: sys.executable is the exe path
            app_dir = os.path.dirname(sys.executable)
        else:
            # Dev mode: sys.argv[0] is the script path (D:\...\src\monitor.py)
            # We want the project root, not 'src'.
            # monitor.py is in 'src', so we go up one level.
            script_path = os.path.abspath(sys.argv[0])
            src_dir = os.path.dirname(script_path)
            # Check if we are in 'src' and need to go up, or if we should stay in 'src' based on asset logic
            # helpers.get_app_asset_path traverses up looking for 'src', so if we set CWD to project root...
            # The previous logic seemed to rely on running FROM project root in dev.
            # Let's align with that. If we are in 'src/monitor.py', project root is parent.
            app_dir = os.path.dirname(src_dir) 
        
        # Determine strict asset location via helpers first to be sure? 
        # No, setting CWD to the EXE/Script dir is standard practice.
        # However, helpers.py traverses UP to find 'src'.
        # If we set CWD to project root, helpers will work.
        
        os.chdir(app_dir)
        # logging isn't setup yet in main(), but we can print carefully or rely on main's logging later.
    except Exception:
        pass # If this fails, we proceed with original CWD and hope for the best.

def main() -> int:
    """
    Main entry point for the NetSpeedTray application.

    Orchestrates the application's startup sequence:
    1. Sets up logging.
    2. Ensures single-instance execution (or handles --shutdown command).
    3. Loads configuration.
    4. Initializes internationalization with the user's chosen language.
    5. Creates the main widget and runs the application event loop.

    Returns:
        An integer exit code.
    """
    # 1. Set up logging immediately so that any subsequent errors can be recorded.
    # Set CWD first to ensure log files (if relative) go to the right place
    set_app_working_directory()
    ConfigManager.setup_logging()
    logger = logging.getLogger("NetSpeedTray.Main")
    
    def excepthook(exc_type, exc_value, exc_tb):
        logger.critical("Unhandled exception:", exc_info=(exc_type, exc_value, exc_tb))
    
    sys.excepthook = excepthook
    
    # The QApplication must be created before any UI elements.
    app = QApplication(sys.argv)

    if "--shutdown" in sys.argv:
        # This is a special mode triggered by the installer.
        # We broadcast a custom Windows message that only our running application will understand.
        logger.info("Shutdown command received. Broadcasting WM_USER_SHUTDOWN.")
        try:
            # Register a custom Windows message. The name must be unique.
            WM_USER_SHUTDOWN = win32gui.RegisterWindowMessageW("NetSpeedTray_WM_SHUTDOWN")
            
            # Broadcast this message to all top-level windows. Our app will be listening.
            win32gui.PostMessage(win32con.HWND_BROADCAST, WM_USER_SHUTDOWN, 0, 0)
            
            logger.info("Broadcast message sent. Exiting shutdown command.")
            return 0  # Exit successfully
        except Exception as e:
            logger.error(f"Error during shutdown command: {e}", exc_info=True)
            return 1  # Return an error code

    i18n_strings: Optional[constants.i18n.I18nStrings] = None 

    try:
        # 2. Use the context manager to ensure only one instance is running.
        with SingleInstanceChecker():
            # 3. Load the application configuration from the file.
            config_manager = ConfigManager()
            config = config_manager.load()

            # 4. Initialize the internationalization module with the user's saved language.
            i18n_strings = constants.i18n.get_i18n(config.get("language"))

            # 5. Create and configure the main widget.
            taskbar_height = get_taskbar_height()
            widget = NetworkSpeedWidget(
                taskbar_height=taskbar_height,
                config=config,
                i18n=i18n_strings
            )
            widget.set_app_version(constants.app.VERSION)
            
            # 6. Configure the application to behave like a tray utility.
            # Set global app icon so all windows (including QMessageBox) show the logo
# [merged]             from netspeedtray.utils.helpers import get_app_asset_path
            from PyQt6.QtGui import QIcon
            icon_path = get_app_asset_path(constants.app.ICON_FILENAME)
            if icon_path.exists():
                app.setWindowIcon(QIcon(str(icon_path)))

            app.setQuitOnLastWindowClosed(False)
            app.aboutToQuit.connect(widget.cleanup)

            # 7. Set up signal handlers to gracefully call the widget's own cleanup routine.
            signal.signal(signal.SIGINT, lambda s, f: QApplication.instance().quit())
            signal.signal(signal.SIGTERM, lambda s, f: QApplication.instance().quit())

            # 8. Show the widget after a short delay to ensure the event loop is running.
            QTimer.singleShot(500, widget.show)

            # 9. Start the application event loop.
            return app.exec()

    except Exception as e:
        # This is a global catch-all for any critical error during startup.
        logger.critical("A critical error occurred during startup: %s", e, exc_info=True)
        title = i18n_strings.ERROR_WINDOW_TITLE if i18n_strings else "Application Error"
        QMessageBox.critical(None, title, f"A critical error occurred and NetSpeedTray must close:\n\n{e}")
        return 1

if __name__ == "__main__":
    sys.exit(main())

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass, field
from datetime import datetime

import pythoncom
import win32com.client
from win32com.client import gencache
from PySide6.QtCore import Qt, QRect, QSize, QPointF, QEvent
from PySide6.QtGui import (
    QColor,
    QBrush,
    QFont,
    QIcon,
    QPainter,
    QPen,
    QPixmap,
    QPainterPath,
    QKeySequence,
    QShortcut,
)
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QDialog,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QFrame,
    QPushButton,
    QProgressBar,
    QTableWidget,
    QTableWidgetItem,
    QHeaderView,
    QLabel,
    QLineEdit,
    QCheckBox,
    QComboBox,
    QMenu,
    QMessageBox,
    QFileDialog,
    QStyledItemDelegate,
    QStyle,
    QAbstractItemView,
)

APP_NAME = "KompasRenamer"
APP_VERSION = "1.4.2"
APP_AUTHOR = "Комзолов Максим"
APP_CITY = "Уфа"
APP_YEAR = "2026"

API7_GUID = "{69AC2981-37C0-4379-84FD-5DD2F3C0A520}"
SNAPSHOT_FORMAT_VERSION = 1

TEMPLATE_NAME_RE = re.compile(
    r"^(деталь|сборка|тело|листовое\s+тело|элемент|профиль|part|assembly|body|solid)"
    r"(\s*[:№#_\-\.]*\s*\d+)?$",
    re.IGNORECASE,
)

LENGTH_TAIL_RE = re.compile(r"((?:@/\s*|\s+)[Ll]\s*=\s*[\d.,]+.*)$")
LENGTH_CORE_RE = re.compile(r"([Ll]\s*=\s*[\d.,]+.*)$")
NATURAL_SORT_RE = re.compile(r"(\d+(?:[.,]\d+)?)")

THEMES = {
    "light": {
        "bg": "#F4F6F9",
        "surface": "#FFFFFF",
        "surface_alt": "#F8FAFC",
        "header_bg": "#F1F5F9",
        "header_hover": "#E6EEF6",
        "border": "#D8E0E8",
        "grid": "#E2E8F0",
        "text": "#1E293B",
        "text_muted": "#64748B",
        "accent": "#4E79A7",
        "accent_hover": "#3E658F",
        "accent_soft": "#EEF3F8",
        "accent_border": "#B8CBE0",
        "accent_text": "#375B82",
        "amber_bg": "#FEF3C7",
        "amber_border": "#E5A93B",
        "amber_text": "#854D0E",
        "danger_bg": "#FEE2E2",
        "danger_border": "#EF4444",
        "danger_text": "#991B1B",
        "readonly_bg": "#FAF9F5",
        "subasm_bg": "#EEF2F6",
        "qty_bg": "#F8FAFC",
        "modified_bg": "#DCFCE7",
        "modified_text": "#14532D",
        "selection_bg": "#E4EDF6",
        "selection_text": "#0F172A",
        "tree_box_bg": "#FFFFFF",
        "tree_box_border": "#94A3B8",
        "tree_line": "#94A3B8",
        "tree_sign": "#334155",
        "status_ok": "#16A34A",
        "status_off": "#94A3B8",
    },
    "dark": {
        "bg": "#0F172A",
        "surface": "#1E293B",
        "surface_alt": "#172033",
        "header_bg": "#162032",
        "header_hover": "#22324A",
        "border": "#334155",
        "grid": "#293548",
        "text": "#E2E8F0",
        "text_muted": "#94A3B8",
        "accent": "#5B84B1",
        "accent_hover": "#4A719C",
        "accent_soft": "#1F3044",
        "accent_border": "#4E739B",
        "accent_text": "#A9C4E2",
        "amber_bg": "#451A03",
        "amber_border": "#B45309",
        "amber_text": "#FDE68A",
        "danger_bg": "#450A0A",
        "danger_border": "#DC2626",
        "danger_text": "#FCA5A5",
        "readonly_bg": "#1A2436",
        "subasm_bg": "#243247",
        "qty_bg": "#182334",
        "modified_bg": "#14532D",
        "modified_text": "#DCFCE7",
        "selection_bg": "#22354A",
        "selection_text": "#F8FAFC",
        "tree_box_bg": "#0F172A",
        "tree_box_border": "#64748B",
        "tree_line": "#64748B",
        "tree_sign": "#E2E8F0",
        "status_ok": "#22C55E",
        "status_off": "#64748B",
    },
}


# --- Независимая модель данных компонента ---

@dataclass
class ComponentModel:
    orig_num: int
    kind: str  # "part" | "body"
    level: int
    parent_idx: int | None
    orig_name: str
    orig_marking: str
    orig_format: str
    cur_name: str
    cur_marking: str
    cur_format: str
    is_subassembly: bool
    is_local: bool
    is_standard: bool
    owner_file: str
    objs: list = field(default_factory=list)
    has_children: bool = False
    expanded: bool = False
    checked: bool = True

    @property
    def is_name_modified(self) -> bool:
        return self.cur_name.strip() != self.orig_name

    @property
    def is_marking_modified(self) -> bool:
        return self.cur_marking.strip() != self.orig_marking

    @property
    def is_format_modified(self) -> bool:
        return self.cur_format.strip() != self.orig_format

    @property
    def is_modified(self) -> bool:
        return self.is_name_modified or self.is_marking_modified or self.is_format_modified


# --- Утилиты, логирование и работа со слепком JSON ---

def get_log_path() -> str:
    base_dir = (
        os.path.dirname(sys.executable)
        if getattr(sys, "frozen", False)
        else os.path.dirname(os.path.abspath(__file__))
    )
    candidate = os.path.join(base_dir, "kompas_renamer.log")
    try:
        with open(candidate, "a", encoding="utf-8"):
            pass
        return candidate
    except Exception:
        return os.path.join(tempfile.gettempdir(), "kompas_renamer.log")


def norm_path(path: str) -> str:
    if not path:
        return ""
    return os.path.normcase(os.path.abspath(path.strip()))


def is_template_name(name: str) -> bool:
    text = (name or "").strip()
    if not text:
        return True
    if "@/" in text or "$@" in text:
        return True
    return bool(TEMPLATE_NAME_RE.match(text))


def split_profile_length(text: str) -> tuple[str, str]:
    """Отделяет основу наименования от хвоста длины ('@/L = 2000 мм' или ' L = 2000 мм')."""
    raw = text or ""
    m = LENGTH_TAIL_RE.search(raw)
    if m:
        return raw[:m.start()], m.group(1)
    return raw, ""


def split_length_core(text: str) -> tuple[str, str]:
    """Отделяет всё до 'L = ...' (включая разделитель '@/' или пробел) от самого 'L = ...'."""
    raw = text or ""
    m = LENGTH_CORE_RE.search(raw)
    if m:
        return raw[:m.start()], m.group(1)
    return raw, ""


def natural_sort_key(text: str) -> list:
    """Ключ естественной сортировки: числа сравниваются как числа (251 < 600 < 2000 < 12600)."""
    parts = NATURAL_SORT_RE.split((text or "").strip().lower())
    key = []
    for part in parts:
        if not part:
            continue
        if NATURAL_SORT_RE.fullmatch(part):
            try:
                key.append((0, float(part.replace(",", "."))))
            except ValueError:
                key.append((1, part))
        else:
            key.append((1, part))
    return key


def find_marking_conflicts(
    components: list[ComponentModel], ignore_standard: bool = True
) -> dict[str, list[str]]:
    """Находит шифры, назначенные деталям с разными наименованиями."""
    names_by_marking: dict[str, set[str]] = {}
    for comp in components:
        if ignore_standard and comp.is_standard:
            continue
        m = comp.cur_marking.strip()
        if not m:
            continue
        n = comp.cur_name.strip() or "(пустое наименование)"
        names_by_marking.setdefault(m, set()).add(n)

    return {
        m: sorted(names, key=natural_sort_key)
        for m, names in names_by_marking.items()
        if len(names) > 1
    }


def default_snapshot_path(assembly_path: str) -> str:
    if not assembly_path:
        return ""
    base, _ = os.path.splitext(assembly_path)
    return base + ".renamer.json"


def make_snapshot_entry(full_name: str) -> dict:
    clean = (full_name or "").strip()
    base_name, tail = split_profile_length(clean)
    return {
        "full_name": clean,
        "base_name": base_name,
        "has_length": bool(tail),
    }


def normalize_snapshot_entry(raw_val) -> dict | None:
    """Поддерживает как расширенный словарь, так и простую строку в items JSON."""
    if isinstance(raw_val, str):
        return make_snapshot_entry(raw_val)
    if isinstance(raw_val, dict):
        full_name = str(raw_val.get("full_name") or "").strip()
        if not full_name:
            return None
        base_name = raw_val.get("base_name")
        has_length = raw_val.get("has_length")
        if base_name is None or has_length is None:
            return make_snapshot_entry(full_name)
        return {
            "full_name": full_name,
            "base_name": str(base_name),
            "has_length": bool(has_length),
        }
    return None


def resolve_snapshot_name(entry: dict, current_name: str, preserve_length: bool) -> tuple[str, bool]:
    """Вычисляет итоговое наименование с сохранением актуального 'L = ...' и родного разделителя."""
    full_name = entry["full_name"]
    if preserve_length and entry.get("has_length"):
        snap_prefix_with_sep, snap_len_core = split_length_core(full_name)
        _, cur_len_core = split_length_core(current_name)
        if snap_len_core and cur_len_core:
            return snap_prefix_with_sep + cur_len_core, True
    return full_name, False


def load_snapshot_file(path: str) -> tuple[dict, str]:
    """Загружает JSON-слепок. Возвращает (data_dict, error_message)."""
    empty = {"version": SNAPSHOT_FORMAT_VERSION, "assembly": "", "updated_at": "", "items": {}}
    if not path or not os.path.exists(path):
        return empty, ""
    try:
        with open(path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if not isinstance(raw, dict):
            return empty, "Некорректная структура JSON-файла слепка."
        raw_items = raw.get("items", {})
        if not isinstance(raw_items, dict):
            return empty, "Раздел 'items' в файле слепка повреждён."

        norm_items = {}
        for k, v in raw_items.items():
            key = str(k).strip()
            if not key:
                continue
            entry = normalize_snapshot_entry(v)
            if entry is not None:
                norm_items[key] = entry

        return {
            "version": int(raw.get("version", SNAPSHOT_FORMAT_VERSION)),
            "assembly": str(raw.get("assembly", "")),
            "updated_at": str(raw.get("updated_at", "")),
            "items": norm_items,
        }, ""
    except Exception as e:
        return empty, f"Ошибка чтения файла слепка: {e}"


def backup_corrupted_file(path: str) -> tuple[str, str]:
    """Создаёт резервную копию повреждённого файла перед перезаписью."""
    if not path or not os.path.exists(path):
        return "", ""
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    bak_path = f"{path}.bak_{stamp}"
    try:
        shutil.copy2(path, bak_path)
        return bak_path, ""
    except Exception as e:
        return "", f"Не удалось создать резервную копию: {e}"


def save_snapshot_file(path: str, assembly_name: str, items_map: dict) -> str:
    """Атомарно сохраняет JSON-слепок (через временный файл). Возвращает текст ошибки или ''."""
    if not path:
        return "Не указан путь для сохранения файла слепка."
    payload = {
        "version": SNAPSHOT_FORMAT_VERSION,
        "assembly": assembly_name,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "items": items_map,
    }
    tmp_path = ""
    try:
        folder = os.path.dirname(os.path.abspath(path))
        if folder and not os.path.exists(folder):
            os.makedirs(folder, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".renamer_", suffix=".tmp", dir=folder or None)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, path)
        return ""
    except Exception as e:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        return f"Не удалось сохранить файл слепка: {e}"


def resource_path(filename: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, filename)


def ensure_checkmark_png() -> str:
    """Создаёт чёткую векторную галочку PNG во временной папке для QSS-чекбоксов."""
    path = os.path.join(tempfile.gettempdir(), "kompas_renamer_tick_v2.png")
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor("#FFFFFF"), 2.2, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    path_draw = QPainterPath()
    path_draw.moveTo(3.2, 8.2)
    path_draw.lineTo(6.6, 11.6)
    path_draw.lineTo(12.8, 4.4)
    p.drawPath(path_draw)
    p.end()
    pm.save(path, "PNG")
    return path.replace("\\", "/")


def make_icon_sun(color: str) -> QIcon:
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 1.5, Qt.SolidLine, Qt.RoundCap)
    p.setPen(pen)
    p.drawEllipse(QPointF(8, 8), 3.1, 3.1)
    for dx, dy in (
        (0, -6.2), (0, 6.2), (-6.2, 0), (6.2, 0),
        (-4.4, -4.4), (4.4, -4.4), (-4.4, 4.4), (4.4, 4.4),
    ):
        p.drawLine(QPointF(8 + dx * 0.72, 8 + dy * 0.72), QPointF(8 + dx, 8 + dy))
    p.end()
    return QIcon(pm)


def make_icon_moon(color: str) -> QIcon:
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(color))
    outer = QPainterPath()
    outer.addEllipse(QPointF(8.2, 8.2), 5.6, 5.6)
    cut = QPainterPath()
    cut.addEllipse(QPointF(10.8, 6.4), 4.6, 4.6)
    p.drawPath(outer.subtracted(cut))
    p.end()
    return QIcon(pm)


def make_icon_pin(color: str) -> QIcon:
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 1.5, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    p.drawLine(QPointF(5.0, 3.0), QPointF(11.0, 3.0))
    p.drawLine(QPointF(6.2, 3.0), QPointF(5.5, 8.2))
    p.drawLine(QPointF(9.8, 3.0), QPointF(10.5, 8.2))
    p.drawLine(QPointF(3.5, 8.2), QPointF(12.5, 8.2))
    p.drawLine(QPointF(8.0, 8.2), QPointF(8.0, 13.5))
    p.end()
    return QIcon(pm)


def make_icon_refresh(color: str) -> QIcon:
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 1.6, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    p.drawArc(QRect(3, 3, 10, 10), 40 * 16, 285 * 16)
    p.drawLine(QPointF(11.6, 2.8), QPointF(12.2, 6.0))
    p.drawLine(QPointF(9.0, 5.5), QPointF(12.2, 6.0))
    p.end()
    return QIcon(pm)


def make_icon_check(color: str) -> QIcon:
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 2.0, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    p.drawLine(QPointF(3.0, 8.5), QPointF(6.5, 12.0))
    p.drawLine(QPointF(6.5, 12.0), QPointF(13.2, 4.5))
    p.end()
    return QIcon(pm)


def make_default_app_icon() -> QIcon:
    """Загружает пользовательскую иконку app.ico или рисует резервную векторную."""
    for name in ("app.ico", "kompas_renamer.ico", "icon.ico", "app.png"):
        candidate = resource_path(name)
        if os.path.exists(candidate):
            return QIcon(candidate)

    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#4E79A7"))
    p.drawRoundedRect(4, 4, 56, 56, 12, 12)
    p.setPen(QPen(QColor("#FFFFFF"), 3.5, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    p.drawLine(18, 18, 18, 46)
    p.drawLine(18, 28, 34, 28)
    p.drawLine(18, 42, 34, 42)
    p.setBrush(QColor("#B8CBE0"))
    p.setPen(Qt.NoPen)
    p.drawRoundedRect(36, 22, 14, 10, 3, 3)
    p.drawRoundedRect(36, 37, 14, 10, 3, 3)
    p.end()
    return QIcon(pm)


def build_stylesheet(theme_name: str, check_png_url: str) -> str:
    t = THEMES[theme_name]
    return f"""
QMainWindow, QDialog {{
    background-color: {t['bg']};
    color: {t['text']};
}}
QWidget {{
    font-family: "Segoe UI", Arial, sans-serif;
    color: {t['text']};
}}
QFrame#Card {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 6px;
}}
QFrame#AmberBadge {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 5px;
}}
QFrame#AmberBadge[active="true"] {{
    background-color: {t['amber_bg']};
    border: 1px solid {t['amber_border']};
}}
QFrame#AmberBadge[active="true"] QCheckBox {{
    color: {t['amber_text']};
    font-weight: 500;
}}
QFrame#ThemeSwitch {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 5px;
}}
QPushButton {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 5px;
    padding: 5px 11px;
    font-size: 12px;
    color: {t['text']};
}}
QPushButton:hover {{
    background-color: {t['surface_alt']};
    border-color: {t['accent']};
}}
QPushButton:disabled {{
    opacity: 0.5;
    color: {t['text_muted']};
}}
QPushButton#PrimaryBtn {{
    background-color: {t['accent']};
    border: 1px solid {t['accent']};
    color: #FFFFFF;
    font-weight: 500;
}}
QPushButton#PrimaryBtn:hover {{
    background-color: {t['accent_hover']};
    border-color: {t['accent_hover']};
}}
QPushButton#PrimaryBtn:disabled {{
    background-color: {t['border']};
    border-color: {t['border']};
    color: {t['text_muted']};
}}
QPushButton#SmallBtn {{
    padding: 4px 9px;
    font-size: 11.5px;
}}
QPushButton#SmallBtn:checked {{
    background-color: {t['accent_soft']};
    border: 1px solid {t['accent_border']};
    color: {t['accent_text']};
    font-weight: 500;
}}
QPushButton#SnapshotReadyBtn {{
    padding: 4px 9px;
    font-size: 11.5px;
    background-color: {t['accent_soft']};
    border: 1px solid {t['accent_border']};
    color: {t['accent_text']};
    font-weight: 500;
}}
QPushButton#SnapshotReadyBtn:hover {{
    border-color: {t['accent']};
}}
QPushButton#ConflictBadgeBtn {{
    padding: 2px 9px;
    font-size: 11.5px;
    font-weight: 500;
    background-color: {t['danger_bg']};
    border: 1px solid {t['danger_border']};
    border-radius: 4px;
    color: {t['danger_text']};
}}
QPushButton#ConflictBadgeBtn:checked {{
    background-color: {t['danger_border']};
    color: #FFFFFF;
}}
QPushButton#PinBtn {{
    padding: 4px 9px;
    font-size: 11.5px;
}}
QPushButton#PinBtn:checked {{
    background-color: {t['accent_soft']};
    border: 1px solid {t['accent_border']};
    color: {t['accent_text']};
    font-weight: 500;
}}
QPushButton#ThemeBtn {{
    border: none;
    border-radius: 4px;
    padding: 4px 7px;
    background-color: transparent;
}}
QPushButton#ThemeBtn:checked {{
    background-color: {t['accent_soft']};
}}
QPushButton#AboutBtn {{
    background-color: transparent;
    border: none;
    padding: 0px 4px;
    font-size: 11.5px;
    color: {t['text_muted']};
}}
QPushButton#AboutBtn:hover {{
    color: {t['accent_text']};
    text-decoration: underline;
}}
QProgressBar {{
    background-color: {t['surface_alt']};
    border: 1px solid {t['border']};
    border-radius: 5px;
    height: 18px;
    text-align: center;
    font-size: 11px;
    color: {t['text']};
}}
QProgressBar::chunk {{
    background-color: {t['accent']};
    border-radius: 4px;
}}
QLineEdit {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 5px;
    padding: 4px 8px;
    font-size: 12px;
    color: {t['text']};
}}
QLineEdit:focus {{
    border: 1px solid {t['accent']};
}}
QLineEdit:disabled {{
    background-color: {t['surface_alt']};
    color: {t['text_muted']};
}}
QComboBox {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 5px;
    padding: 4px 8px;
    font-size: 11.5px;
    color: {t['text']};
}}
QComboBox:hover {{
    border-color: {t['accent']};
}}
QComboBox QAbstractItemView {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    color: {t['text']};
    selection-background-color: {t['selection_bg']};
    selection-color: {t['selection_text']};
    outline: none;
}}
QMenu {{
    background-color: {t['surface']};
    border: 1px solid {t['border']};
    border-radius: 6px;
    padding: 4px;
    color: {t['text']};
    font-size: 12px;
}}
QMenu::item {{
    padding: 5px 14px;
    border-radius: 4px;
}}
QMenu::item:selected {{
    background-color: {t['selection_bg']};
    color: {t['selection_text']};
}}
QMenu::item:disabled {{
    color: {t['text_muted']};
}}
QMenu::separator {{
    height: 1px;
    background-color: {t['grid']};
    margin: 4px 8px;
}}
QCheckBox {{
    font-size: 11.5px;
    color: {t['text']};
    spacing: 6px;
    background: transparent;
}}
QCheckBox::indicator, QTableWidget::indicator {{
    width: 14px;
    height: 14px;
    border-radius: 3px;
    border: 1px solid {t['border']};
    background-color: {t['surface']};
}}
QCheckBox::indicator:hover, QTableWidget::indicator:hover {{
    border: 1px solid {t['accent']};
}}
QCheckBox::indicator:checked, QTableWidget::indicator:checked {{
    background-color: {t['accent']};
    border: 1px solid {t['accent']};
    image: url("{check_png_url}");
}}
QTableWidget {{
    background-color: {t['surface']};
    gridline-color: {t['grid']};
    border: 1px solid {t['border']};
    border-radius: 6px;
    font-size: 11px;
    selection-background-color: {t['selection_bg']};
    selection-color: {t['selection_text']};
    outline: none;
}}
QTableWidget::item {{
    padding: 1px 4px;
}}
QHeaderView::section {{
    background-color: {t['header_bg']};
    color: {t['text']};
    padding: 4px 6px;
    border: none;
    border-right: 1px solid {t['grid']};
    border-bottom: 1px solid {t['border']};
    font-weight: 500;
    font-size: 11px;
}}
QHeaderView::section:hover {{
    background-color: {t['header_hover']};
}}
QLabel#FieldLabel {{
    color: {t['text_muted']};
    font-size: 11.5px;
    font-weight: 500;
}}
QLabel#DocBadge {{
    background-color: {t['accent_soft']};
    color: {t['accent_text']};
    border: 1px solid {t['accent_border']};
    border-radius: 4px;
    padding: 3px 8px;
    font-size: 11.5px;
    font-weight: 500;
}}
QLabel#ModifiedBadge {{
    background-color: {t['modified_bg']};
    color: {t['modified_text']};
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 11.5px;
    font-weight: 500;
}}
QLabel#WarnLabel {{
    background-color: {t['amber_bg']};
    color: {t['amber_text']};
    border: 1px solid {t['amber_border']};
    border-radius: 5px;
    padding: 5px 9px;
    font-size: 11.5px;
}}
QLabel#DangerLabel {{
    background-color: {t['danger_bg']};
    color: {t['danger_text']};
    border: 1px solid {t['danger_border']};
    border-radius: 5px;
    padding: 5px 9px;
    font-size: 11.5px;
}}
QLabel#StatusLabel {{
    color: {t['text_muted']};
    font-size: 11.5px;
}}
"""


# --- Диалог прогресса с отменой ---

class ApplyProgressDialog(QDialog):
    """Окно прогресса при записи в КОМПАС-3D с кнопкой безопасной отмены."""

    def __init__(self, parent, maximum: int, stylesheet: str):
        super().__init__(parent)
        self.setWindowTitle("Применение изменений в КОМПАС-3D")
        self.setModal(True)
        self.setFixedWidth(500)
        self.setStyleSheet(stylesheet)
        self.setWindowFlag(Qt.WindowContextHelpButtonHint, False)

        self._canceled = False
        self._finished = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(8)

        self.lbl_stage = QLabel("Подготовка к записи...")
        font = QFont()
        font.setWeight(QFont.Weight.DemiBold)
        self.lbl_stage.setFont(font)

        self.lbl_detail = QLabel("")
        self.lbl_detail.setObjectName("StatusLabel")
        self.lbl_detail.setWordWrap(False)

        self.bar = QProgressBar()
        self.bar.setRange(0, max(1, maximum))
        self.bar.setValue(0)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_cancel = QPushButton("Отмена")
        self.btn_cancel.clicked.connect(self._request_cancel)
        btn_row.addWidget(self.btn_cancel)

        layout.addWidget(self.lbl_stage)
        layout.addWidget(self.lbl_detail)
        layout.addWidget(self.bar)
        layout.addLayout(btn_row)

    def _request_cancel(self):
        if not self._canceled:
            self._canceled = True
            self.btn_cancel.setEnabled(False)
            self.btn_cancel.setText("Отмена...")
            self.lbl_detail.setText("Завершение текущего шага и остановка...")
            QApplication.processEvents()

    def was_canceled(self) -> bool:
        QApplication.processEvents()
        return self._canceled

    def reset_range(self, maximum: int, allow_cancel: bool = True):
        self.bar.setRange(0, max(1, maximum))
        self.bar.setValue(0)
        self.btn_cancel.setEnabled(allow_cancel and not self._canceled)
        QApplication.processEvents()

    def update_step(self, value: int, stage: str, detail: str = ""):
        self.lbl_stage.setText(stage)
        elided = self.lbl_detail.fontMetrics().elidedText(detail, Qt.ElideMiddle, 460)
        self.lbl_detail.setText(elided)
        self.bar.setValue(min(value, self.bar.maximum()))
        QApplication.processEvents()

    def finish_and_close(self):
        self._finished = True
        self.close()

    def closeEvent(self, event):
        if self._finished:
            event.accept()
        else:
            self._request_cancel()
            event.ignore()


# --- Диалог предпросмотра: Сохранить слепок ---

class SaveSnapshotDialog(QDialog):
    """Окно предпросмотра и выбора позиций перед сохранением JSON-слепка."""

    def __init__(
        self,
        parent,
        components: list[ComponentModel],
        assembly_name: str,
        initial_path: str,
        session_edited_names: dict[str, str],
        session_reverted_markings: set[str],
        manual_add_markings: set[str],
        theme_name: str,
        stylesheet: str,
    ):
        super().__init__(parent)
        self.setWindowTitle("Сохранить слепок пользовательских наименований")
        self.resize(1020, 580)
        self.setStyleSheet(stylesheet)

        self.components = components
        self.assembly_name = assembly_name
        self.theme_name = theme_name
        self.session_edited_names = dict(session_edited_names)
        self.session_reverted_markings = set(session_reverted_markings)
        self.manual_add_markings = set(manual_add_markings)

        self.conflicts = find_marking_conflicts(components, ignore_standard=True)
        self.existing_items: dict[str, dict] = {}
        self.existing_load_error: str = ""
        self.rows_meta: list[dict] = []
        self.saved_path = ""
        self.backup_path = ""
        self.saved_items: dict[str, dict] = {}
        self.saved_count = 0
        self.removed_count = 0

        self._init_ui(initial_path)
        self._reload_target_file()
        self._rebuild_rows()

    def _init_ui(self, initial_path: str):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        path_row = QHBoxLayout()
        lbl_path = QLabel("Файл слепка:")
        lbl_path.setObjectName("FieldLabel")
        self.edit_path = QLineEdit(initial_path)
        self.edit_path.setPlaceholderText("Выберите путь для сохранения файла .renamer.json...")
        self.edit_path.editingFinished.connect(self._on_path_edited)
        btn_browse = QPushButton("Обзор...")
        btn_browse.setObjectName("SmallBtn")
        btn_browse.clicked.connect(self._browse_path)

        path_row.addWidget(lbl_path)
        path_row.addWidget(self.edit_path, stretch=1)
        path_row.addWidget(btn_browse)
        layout.addLayout(path_row)

        opts_row = QHBoxLayout()
        self.chk_show_all = QCheckBox("Показать все позиции сборки с заполненным обозначением")
        self.chk_show_all.setToolTip(
            "По умолчанию показаны только изменённые вами наименования. "
            "Включите эту опцию, чтобы вручную добавить в слепок детали, переименованные ранее."
        )
        self.chk_show_all.toggled.connect(self._rebuild_rows)

        btn_sel_all = QPushButton("Выбрать все (без конфликтов)")
        btn_sel_all.setObjectName("SmallBtn")
        btn_sel_all.clicked.connect(lambda: self._set_all_checked(True))

        btn_sel_none = QPushButton("Снять все")
        btn_sel_none.setObjectName("SmallBtn")
        btn_sel_none.clicked.connect(lambda: self._set_all_checked(False))

        opts_row.addWidget(self.chk_show_all)
        opts_row.addStretch()
        opts_row.addWidget(btn_sel_all)
        opts_row.addWidget(btn_sel_none)
        layout.addLayout(opts_row)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels([
            "✓",
            "Обозначение",
            "Наименование (будет в слепке)",
            "Действие",
        ])
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(23)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setStretchLastSection(False)
        header.setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 30)
        self.table.setColumnWidth(1, 200)
        self.table.setColumnWidth(3, 180)
        self.table.itemChanged.connect(self._update_summary)
        layout.addWidget(self.table)

        self.lbl_conflict_warn = QLabel("")
        self.lbl_conflict_warn.setObjectName("DangerLabel")
        self.lbl_conflict_warn.setWordWrap(True)
        self.lbl_conflict_warn.setVisible(False)
        layout.addWidget(self.lbl_conflict_warn)

        self.lbl_warn = QLabel("")
        self.lbl_warn.setObjectName("WarnLabel")
        self.lbl_warn.setWordWrap(True)
        self.lbl_warn.setVisible(False)
        layout.addWidget(self.lbl_warn)

        bottom = QHBoxLayout()
        self.lbl_summary = QLabel("")
        self.lbl_summary.setObjectName("StatusLabel")

        self.btn_save = QPushButton("Сохранить слепок")
        self.btn_save.setObjectName("PrimaryBtn")
        self.btn_save.clicked.connect(self._on_save)

        btn_cancel = QPushButton("Отмена")
        btn_cancel.clicked.connect(self.reject)

        bottom.addWidget(self.lbl_summary)
        bottom.addStretch()
        bottom.addWidget(self.btn_save)
        bottom.addWidget(btn_cancel)
        layout.addLayout(bottom)

    def _on_path_edited(self):
        self._reload_target_file()
        self._rebuild_rows()

    def _browse_path(self):
        start_dir = self.edit_path.text().strip() or os.getcwd()
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Выберите файл слепка",
            start_dir,
            "Слепок KompasRenamer (*.renamer.json);;JSON (*.json)",
        )
        if path:
            if not path.lower().endswith(".json"):
                path += ".renamer.json"
            self.edit_path.setText(path)
            self._reload_target_file()
            self._rebuild_rows()

    def _reload_target_file(self):
        path = self.edit_path.text().strip()
        data, err = load_snapshot_file(path)
        self.existing_load_error = err
        self.existing_items = data["items"] if not err else {}

    def _rebuild_rows(self):
        t = THEMES[self.theme_name]
        show_all = self.chk_show_all.isChecked()

        by_marking: dict[str, ComponentModel] = {}
        changed_by_marking: dict[str, str] = {}
        skipped_no_marking = 0

        for comp in self.components:
            if comp.is_standard:
                continue
            m = comp.cur_marking.strip()
            n = comp.cur_name.strip()
            if comp.is_name_modified:
                if not m:
                    skipped_no_marking += 1
                elif n and m not in changed_by_marking:
                    changed_by_marking[m] = n
            if m and m not in by_marking:
                by_marking[m] = comp

        for m, name_val in self.session_edited_names.items():
            if m in self.session_reverted_markings:
                continue
            if m not in changed_by_marking:
                comp = by_marking.get(m)
                changed_by_marking[m] = comp.cur_name.strip() if comp else name_val

        for m in self.manual_add_markings:
            if m in by_marking and m not in changed_by_marking:
                changed_by_marking[m] = by_marking[m].cur_name.strip()

        rows_data: list[dict] = []
        seen_markings: set[str] = set()
        conflict_in_rows = 0

        def _make_row_info(m: str, name_val: str, default_label: str, default_checked: bool) -> dict:
            nonlocal conflict_in_rows
            if m in self.conflicts:
                conflict_in_rows += 1
                conflict_list = "\n • ".join(self.conflicts[m][:6])
                return {
                    "marking": m,
                    "name": name_val,
                    "action": "upsert",
                    "label": "⚠ Конфликт шифра",
                    "checked": False,
                    "is_conflict": True,
                    "tooltip": (
                        f"Один шифр «{m}» назначен разным деталям:\n • {conflict_list}\n"
                        "Исправьте дублирующийся шифр перед сохранением в слепок."
                    ),
                }
            return {
                "marking": m,
                "name": name_val,
                "action": "upsert",
                "label": default_label,
                "checked": default_checked,
                "is_conflict": False,
                "tooltip": name_val,
            }

        for m in sorted(changed_by_marking.keys(), key=natural_sort_key):
            name_val = changed_by_marking[m]
            if not name_val:
                continue
            seen_markings.add(m)
            existing = self.existing_items.get(m)
            if existing is None:
                label, checked = "Новый в слепке", True
            elif existing["full_name"] != name_val:
                label, checked = "Обновится", True
            else:
                label, checked = "Уже актуален", False
            rows_data.append(_make_row_info(m, name_val, label, checked))

        for m in sorted(self.session_reverted_markings, key=natural_sort_key):
            if m in seen_markings or m not in self.existing_items:
                continue
            seen_markings.add(m)
            rows_data.append({
                "marking": m,
                "name": self.existing_items[m]["full_name"],
                "action": "delete",
                "label": "Удалить из слепка",
                "checked": True,
                "is_conflict": False,
                "tooltip": "Запись будет удалена из JSON-слепка",
            })

        if show_all:
            for m in sorted(by_marking.keys(), key=natural_sort_key):
                if m in seen_markings:
                    continue
                comp = by_marking[m]
                name_val = comp.cur_name.strip()
                if not name_val:
                    continue
                seen_markings.add(m)
                existing = self.existing_items.get(m)
                if existing is None:
                    label = "Не изменялось (добавить)"
                elif existing["full_name"] == name_val:
                    label = "Уже в слепке"
                else:
                    label = "Отличается от слепка"
                rows_data.append(_make_row_info(m, name_val, label, False))

        self.rows_meta = rows_data
        self.table.blockSignals(True)
        self.table.setRowCount(len(rows_data))

        mod_bg = QBrush(QColor(t["modified_bg"]))
        mod_fg = QBrush(QColor(t["modified_text"]))
        del_bg = QBrush(QColor(t["danger_bg"]))
        del_fg = QBrush(QColor(t["danger_text"]))
        muted_fg = QBrush(QColor(t["text_muted"]))

        for row, info in enumerate(rows_data):
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            chk.setCheckState(Qt.Checked if info["checked"] else Qt.Unchecked)
            self.table.setItem(row, 0, chk)

            m_item = QTableWidgetItem(info["marking"])
            m_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            m_item.setToolTip(info["tooltip"])
            if info["is_conflict"]:
                m_item.setBackground(del_bg)
                m_item.setForeground(del_fg)
            self.table.setItem(row, 1, m_item)

            n_item = QTableWidgetItem(info["name"])
            n_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            n_item.setToolTip(info["tooltip"])
            self.table.setItem(row, 2, n_item)

            st_item = QTableWidgetItem(info["label"])
            st_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            st_item.setToolTip(info["tooltip"])
            if info["is_conflict"] or info["action"] == "delete":
                st_item.setBackground(del_bg)
                st_item.setForeground(del_fg)
            elif info["label"] in ("Новый в слепке", "Обновится"):
                st_item.setBackground(mod_bg)
                st_item.setForeground(mod_fg)
            else:
                st_item.setForeground(muted_fg)
            self.table.setItem(row, 3, st_item)

        self.table.blockSignals(False)

        danger_msgs = []
        if self.existing_load_error:
            danger_msgs.append(
                f"Существующий файл слепка повреждён ({self.existing_load_error}). "
                "При сохранении будет запрошено подтверждение и создана резервная копия .bak."
            )
        if conflict_in_rows > 0:
            danger_msgs.append(
                f"Обнаружены конфликты шифров ({conflict_in_rows}): разным деталям назначен один и тот же шифр. "
                "Они сняты с галочки, чтобы не перезаписать неверное наименование в слепок."
            )
        if danger_msgs:
            self.lbl_conflict_warn.setText("\n".join(danger_msgs))
            self.lbl_conflict_warn.setVisible(True)
        else:
            self.lbl_conflict_warn.setVisible(False)

        if skipped_no_marking > 0:
            self.lbl_warn.setText(
                f"Пропущено изменённых позиций без обозначения (шифра): {skipped_no_marking}. "
                "Чтобы защитить их слепком, сначала заполните столбец «Обозначение»."
            )
            self.lbl_warn.setVisible(True)
        else:
            self.lbl_warn.setVisible(False)

        self._update_summary()

    def _set_all_checked(self, state: bool):
        self.table.blockSignals(True)
        for row, info in enumerate(self.rows_meta):
            if state and info["is_conflict"]:
                continue
            self.table.item(row, 0).setCheckState(Qt.Checked if state else Qt.Unchecked)
        self.table.blockSignals(False)
        self._update_summary()

    def _update_summary(self):
        to_save = 0
        to_delete = 0
        for row, info in enumerate(self.rows_meta):
            if self.table.item(row, 0).checkState() == Qt.Checked:
                if info["action"] == "delete":
                    to_delete += 1
                else:
                    to_save += 1

        total_existing = len(self.existing_items)
        if not self.rows_meta:
            self.lbl_summary.setText(
                "Нет изменённых позиций для слепка. Включите галочку выше, чтобы выбрать вручную."
            )
        else:
            self.lbl_summary.setText(
                f"Выбрано к записи: {to_save}  •  К удалению: {to_delete}  •  Уже в файле: {total_existing}"
            )
        self.btn_save.setEnabled((to_save + to_delete) > 0)

    def _on_save(self):
        path = self.edit_path.text().strip()
        if not path:
            self._browse_path()
            path = self.edit_path.text().strip()
            if not path:
                return

        fresh_data, load_err = load_snapshot_file(path)
        bak_path = ""
        if load_err and os.path.exists(path):
            reply = QMessageBox.question(
                self,
                "Повреждённый файл слепка",
                f"{load_err}\n\n"
                "Создать резервную копию повреждённого файла (.bak) и перезаписать слепок выбранными позициями?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if reply != QMessageBox.Yes:
                return
            bak_path, bak_err = backup_corrupted_file(path)
            if bak_err:
                QMessageBox.warning(self, "Ошибка резервного копирования", bak_err)
                return
            merged = {}
        else:
            merged = dict(fresh_data["items"])

        saved_cnt = 0
        removed_cnt = 0

        for row, info in enumerate(self.rows_meta):
            if self.table.item(row, 0).checkState() != Qt.Checked:
                continue
            m = info["marking"]
            if info["action"] == "delete":
                if m in merged:
                    del merged[m]
                    removed_cnt += 1
            else:
                merged[m] = make_snapshot_entry(info["name"])
                saved_cnt += 1

        err = save_snapshot_file(path, self.assembly_name, merged)
        if err:
            QMessageBox.warning(self, "Ошибка сохранения слепка", err)
            return

        self.saved_path = path
        self.backup_path = bak_path
        self.saved_items = merged
        self.saved_count = saved_cnt
        self.removed_count = removed_cnt
        self.accept()


# --- Диалог предпросмотра: Восстановить из слепка ---

class RestoreSnapshotDialog(QDialog):
    """Окно предпросмотра и выборочного восстановления наименований из JSON-слепка."""

    def __init__(
        self,
        parent,
        components: list[ComponentModel],
        snapshot_path: str,
        current_assembly_name: str,
        theme_name: str,
        stylesheet: str,
    ):
        super().__init__(parent)
        self.setWindowTitle("Восстановить наименования из слепка")
        self.resize(1180, 610)
        self.setStyleSheet(stylesheet)

        self.components = components
        self.snapshot_path = snapshot_path
        self.current_assembly_name = (current_assembly_name or "").strip()
        self.theme_name = theme_name
        self.snapshot_data: dict = {}
        self.rows_meta: list[dict] = []
        self.selected_updates: dict[str, tuple[dict, bool]] = {}
        self.missing_markings: list[str] = []

        self._init_ui()
        self._load_and_build()

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        path_row = QHBoxLayout()
        lbl_path = QLabel("Файл слепка:")
        lbl_path.setObjectName("FieldLabel")
        self.edit_path = QLineEdit(self.snapshot_path)
        self.edit_path.setReadOnly(True)

        btn_choose = QPushButton("Выбрать другой файл...")
        btn_choose.setObjectName("SmallBtn")
        btn_choose.clicked.connect(self._choose_file)

        path_row.addWidget(lbl_path)
        path_row.addWidget(self.edit_path, stretch=1)
        path_row.addWidget(btn_choose)
        layout.addLayout(path_row)

        self.lbl_asm_warn = QLabel("")
        self.lbl_asm_warn.setObjectName("WarnLabel")
        self.lbl_asm_warn.setWordWrap(True)
        self.lbl_asm_warn.setVisible(False)
        layout.addWidget(self.lbl_asm_warn)

        opts_row = QHBoxLayout()
        self.chk_preserve_length = QCheckBox(
            "Сохранять актуальную длину профиля (L = ...) из текущей модели"
        )
        self.chk_preserve_length.setChecked(True)
        self.chk_preserve_length.setToolTip(
            "Если длина профиля изменилась после редактирования геометрии, "
            "восстановится только основа (сечение, марка стали, ГОСТ), а новая длина L = ... сохранится."
        )
        self.chk_preserve_length.toggled.connect(self._rebuild_table)

        btn_sel_diff = QPushButton("Выбрать все отличающиеся")
        btn_sel_diff.setObjectName("SmallBtn")
        btn_sel_diff.clicked.connect(lambda: self._set_diff_checked(True))

        btn_sel_none = QPushButton("Снять все")
        btn_sel_none.setObjectName("SmallBtn")
        btn_sel_none.clicked.connect(lambda: self._set_diff_checked(False))

        opts_row.addWidget(self.chk_preserve_length)
        opts_row.addStretch()
        opts_row.addWidget(btn_sel_diff)
        opts_row.addWidget(btn_sel_none)
        layout.addLayout(opts_row)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels([
            "✓",
            "Обозначение",
            "Кол-во",
            "Сейчас в КОМПАС-3D",
            "Станет (из слепка)",
            "Статус",
        ])
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(23)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        self.table.setColumnWidth(0, 30)
        self.table.setColumnWidth(1, 175)
        self.table.setColumnWidth(2, 52)
        self.table.setColumnWidth(3, 340)
        self.table.setColumnWidth(4, 350)
        header.setStretchLastSection(True)
        self.table.itemChanged.connect(self._update_summary)
        layout.addWidget(self.table)

        self.lbl_conflict_warn = QLabel("")
        self.lbl_conflict_warn.setObjectName("DangerLabel")
        self.lbl_conflict_warn.setWordWrap(True)
        self.lbl_conflict_warn.setVisible(False)
        layout.addWidget(self.lbl_conflict_warn)

        bottom = QHBoxLayout()
        self.lbl_summary = QLabel("")
        self.lbl_summary.setObjectName("StatusLabel")

        self.btn_apply = QPushButton("Перенести в таблицу")
        self.btn_apply.setObjectName("PrimaryBtn")
        self.btn_apply.setToolTip(
            "Переносит выбранные наименования в главную таблицу KompasRenamer с зелёной подсветкой. "
            "Запись в КОМПАС-3D выполняется кнопкой «Применить в КОМПАС-3D»."
        )
        self.btn_apply.clicked.connect(self._on_confirm)

        btn_cancel = QPushButton("Отмена")
        btn_cancel.clicked.connect(self.reject)

        bottom.addWidget(self.lbl_summary)
        bottom.addStretch()
        bottom.addWidget(self.btn_apply)
        bottom.addWidget(btn_cancel)
        layout.addLayout(bottom)

    def _choose_file(self):
        start_dir = os.path.dirname(self.snapshot_path) if self.snapshot_path else os.getcwd()
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл слепка",
            start_dir,
            "Слепок KompasRenamer (*.renamer.json);;JSON (*.json)",
        )
        if path:
            self.snapshot_path = path
            self.edit_path.setText(path)
            self._load_and_build()

    def _load_and_build(self):
        data, err = load_snapshot_file(self.snapshot_path)
        if err:
            QMessageBox.warning(self, "Ошибка чтения слепка", err)
            self.snapshot_data = {"items": {}, "assembly": ""}
        else:
            self.snapshot_data = data

        snap_asm = (self.snapshot_data.get("assembly") or "").strip()
        if (
            snap_asm
            and self.current_assembly_name
            and snap_asm.lower() != self.current_assembly_name.lower()
        ):
            self.lbl_asm_warn.setText(
                f"Внимание: этот слепок был создан для сборки «{snap_asm}», "
                f"а сейчас открыта «{self.current_assembly_name}». Проверьте позиции перед переносом."
            )
            self.lbl_asm_warn.setVisible(True)
        else:
            self.lbl_asm_warn.setVisible(False)

        self._rebuild_table()

    def _rebuild_table(self):
        t = THEMES[self.theme_name]
        preserve_len = self.chk_preserve_length.isChecked()
        snap_items: dict[str, dict] = self.snapshot_data.get("items", {})

        by_marking: dict[str, list[ComponentModel]] = {}
        for comp in self.components:
            if comp.is_standard:
                continue
            m = comp.cur_marking.strip()
            if m:
                by_marking.setdefault(m, []).append(comp)

        rows_data: list[dict] = []
        missing: list[str] = []
        conflict_count = 0

        for m in sorted(snap_items.keys(), key=natural_sort_key):
            entry = snap_items[m]
            matched_comps = by_marking.get(m, [])
            if not matched_comps:
                missing.append(m)
                rows_data.append({
                    "marking": m,
                    "entry": entry,
                    "qty": 0,
                    "current_preview": "— (нет в текущей сборке)",
                    "target_preview": entry["full_name"],
                    "status": "missing",
                    "status_text": "Не найден в модели",
                    "can_check": False,
                    "checked": False,
                    "tooltip": "Обозначение из слепка отсутствует в текущей сборке",
                })
                continue

            total_qty = sum(len(c.objs) for c in matched_comps)
            distinct_cur_names = sorted(
                {c.cur_name.strip() or "(пусто)" for c in matched_comps},
                key=natural_sort_key,
            )
            has_conflict = len(distinct_cur_names) > 1

            diff_comp = None
            any_len_kept = False
            for c in matched_comps:
                tgt, kept = resolve_snapshot_name(entry, c.cur_name, preserve_len)
                if kept:
                    any_len_kept = True
                if tgt.strip() != c.cur_name.strip() and diff_comp is None:
                    diff_comp = c

            preview_comp = diff_comp if diff_comp is not None else matched_comps[0]
            target_preview, _ = resolve_snapshot_name(entry, preview_comp.cur_name, preserve_len)

            if has_conflict:
                conflict_count += 1
                conflict_tip = (
                    f"В сборке {len(distinct_cur_names)} разных наименования с шифром «{m}»:\n • "
                    + "\n • ".join(distinct_cur_names[:6])
                    + "\nСначала исправьте дублирующийся шифр, иначе восстановится одно имя на всех."
                )
                rows_data.append({
                    "marking": m,
                    "entry": entry,
                    "qty": total_qty,
                    "current_preview": f"[Конфликт: {len(distinct_cur_names)} разных] {preview_comp.cur_name}",
                    "target_preview": target_preview,
                    "status": "conflict",
                    "status_text": "⚠ Конфликт шифра",
                    "can_check": diff_comp is not None,
                    "checked": False,
                    "tooltip": conflict_tip,
                })
            elif diff_comp is not None:
                st_text = "Обновить (длина сохранена)" if any_len_kept else "Обновить"
                rows_data.append({
                    "marking": m,
                    "entry": entry,
                    "qty": total_qty,
                    "current_preview": preview_comp.cur_name,
                    "target_preview": target_preview,
                    "status": "diff",
                    "status_text": st_text,
                    "can_check": True,
                    "checked": True,
                    "tooltip": target_preview,
                })
            else:
                rows_data.append({
                    "marking": m,
                    "entry": entry,
                    "qty": total_qty,
                    "current_preview": preview_comp.cur_name,
                    "target_preview": target_preview,
                    "status": "same",
                    "status_text": "Уже совпадает",
                    "can_check": False,
                    "checked": False,
                    "tooltip": target_preview,
                })

        order_prio = {"conflict": 0, "diff": 1, "same": 2, "missing": 3}
        rows_data.sort(key=lambda r: (order_prio[r["status"]], natural_sort_key(r["marking"])))

        self.rows_meta = rows_data
        self.missing_markings = missing

        self.table.blockSignals(True)
        self.table.setRowCount(len(rows_data))

        mod_bg = QBrush(QColor(t["modified_bg"]))
        mod_fg = QBrush(QColor(t["modified_text"]))
        del_bg = QBrush(QColor(t["danger_bg"]))
        del_fg = QBrush(QColor(t["danger_text"]))
        muted_fg = QBrush(QColor(t["text_muted"]))
        warn_bg = QBrush(QColor(t["amber_bg"]))
        warn_fg = QBrush(QColor(t["amber_text"]))

        for row, info in enumerate(rows_data):
            chk = QTableWidgetItem()
            if info["can_check"]:
                chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                chk.setCheckState(Qt.Checked if info["checked"] else Qt.Unchecked)
            else:
                chk.setFlags(Qt.ItemIsSelectable)
                chk.setText("—")
                chk.setTextAlignment(Qt.AlignCenter)
                chk.setForeground(muted_fg)
            self.table.setItem(row, 0, chk)

            m_item = QTableWidgetItem(info["marking"])
            m_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            m_item.setToolTip(info["tooltip"])
            if info["status"] == "conflict":
                m_item.setBackground(del_bg)
                m_item.setForeground(del_fg)
            elif not info["can_check"]:
                m_item.setForeground(muted_fg)
            self.table.setItem(row, 1, m_item)

            q_item = QTableWidgetItem(str(info["qty"]) if info["qty"] > 0 else "—")
            q_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            q_item.setTextAlignment(Qt.AlignCenter)
            if not info["can_check"]:
                q_item.setForeground(muted_fg)
            self.table.setItem(row, 2, q_item)

            cur_item = QTableWidgetItem(info["current_preview"])
            cur_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            cur_item.setToolTip(info["tooltip"])
            if not info["can_check"]:
                cur_item.setForeground(muted_fg)
            self.table.setItem(row, 3, cur_item)

            tgt_item = QTableWidgetItem(info["target_preview"])
            tgt_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            tgt_item.setToolTip(info["tooltip"])
            if info["status"] == "diff":
                tgt_item.setBackground(mod_bg)
                tgt_item.setForeground(mod_fg)
            elif info["status"] == "conflict":
                tgt_item.setBackground(del_bg)
                tgt_item.setForeground(del_fg)
            else:
                tgt_item.setForeground(muted_fg)
            self.table.setItem(row, 4, tgt_item)

            st_item = QTableWidgetItem(info["status_text"])
            st_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            st_item.setToolTip(info["tooltip"])
            if info["status"] == "diff":
                st_item.setBackground(mod_bg)
                st_item.setForeground(mod_fg)
            elif info["status"] == "conflict":
                st_item.setBackground(del_bg)
                st_item.setForeground(del_fg)
            elif info["status"] == "missing":
                st_item.setBackground(warn_bg)
                st_item.setForeground(warn_fg)
            else:
                st_item.setForeground(muted_fg)
            self.table.setItem(row, 5, st_item)

        self.table.blockSignals(False)

        if conflict_count > 0:
            self.lbl_conflict_warn.setText(
                f"Внимание: найдены конфликты шифров ({conflict_count}) — разным деталям назначен один шифр. "
                "Они сняты с галочки, чтобы не затереть разные детали одним наименованием."
            )
            self.lbl_conflict_warn.setVisible(True)
        else:
            self.lbl_conflict_warn.setVisible(False)

        self._update_summary()

    def _set_diff_checked(self, state: bool):
        self.table.blockSignals(True)
        for row, info in enumerate(self.rows_meta):
            if info["can_check"]:
                if state and info["status"] == "conflict":
                    continue
                self.table.item(row, 0).setCheckState(Qt.Checked if state else Qt.Unchecked)
        self.table.blockSignals(False)
        self._update_summary()

    def _update_summary(self):
        selected = 0
        diff_total = 0
        same_total = 0
        missing_total = 0
        conflict_total = 0

        for row, info in enumerate(self.rows_meta):
            st = info["status"]
            if st == "diff":
                diff_total += 1
                if self.table.item(row, 0).checkState() == Qt.Checked:
                    selected += 1
            elif st == "conflict":
                conflict_total += 1
                if info["can_check"] and self.table.item(row, 0).checkState() == Qt.Checked:
                    selected += 1
            elif st == "same":
                same_total += 1
            else:
                missing_total += 1

        conf_str = f"  •  Конфликтов: {conflict_total}" if conflict_total else ""
        self.lbl_summary.setText(
            f"Выбрано к переносу: {selected} из {diff_total + conflict_total}  •  "
            f"Уже совпадают: {same_total}  •  Не найдены: {missing_total}{conf_str}"
        )
        self.btn_apply.setEnabled(selected > 0)

    def _on_confirm(self):
        preserve_len = self.chk_preserve_length.isChecked()
        selected_map: dict[str, tuple[dict, bool]] = {}
        for row, info in enumerate(self.rows_meta):
            if info["can_check"] and self.table.item(row, 0).checkState() == Qt.Checked:
                selected_map[info["marking"]] = (info["entry"], preserve_len)
        self.selected_updates = selected_map
        self.accept()


# --- Делегат дерева сборки ---

class TreeColumnDelegate(QStyledItemDelegate):
    """Рисует ровные плоские флажки [+] / [-] и линии вложенности в колонке дерева."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.theme_name = "light"

    def paint(self, painter: QPainter, option, index):
        t = THEMES[self.theme_name]
        meta = index.data(Qt.UserRole)
        if not isinstance(meta, dict):
            super().paint(painter, option, index)
            return

        painter.save()
        rect = option.rect
        is_selected = bool(option.state & QStyle.State_Selected)

        if is_selected:
            painter.fillRect(rect, QColor(t["selection_bg"]))
            text_color = QColor(t["selection_text"])
        else:
            bg_brush = index.data(Qt.BackgroundRole)
            if isinstance(bg_brush, QBrush):
                painter.fillRect(rect, bg_brush)
            else:
                painter.fillRect(rect, QColor(t["surface"]))
            text_color = QColor(t["text"])

        level = meta.get("level", 0)
        is_subasm = meta.get("is_subassembly", False)
        has_children = meta.get("has_children", False)
        expanded = meta.get("expanded", False)
        name = meta.get("orig_name", "")

        x = rect.left() + 6 + level * 15
        mid_y = rect.center().y()

        painter.setRenderHint(QPainter.Antialiasing)

        if is_subasm and has_children:
            box_size = 11
            box_y = mid_y - box_size // 2
            box_rect = QRect(x, box_y, box_size, box_size)
            painter.setPen(QPen(QColor(t["tree_box_border"]), 1.0))
            painter.setBrush(QColor(t["tree_box_bg"]))
            painter.drawRoundedRect(box_rect, 2.0, 2.0)

            painter.setPen(QPen(QColor(t["tree_sign"]), 1.3, Qt.SolidLine, Qt.RoundCap))
            cx = box_rect.center().x()
            cy = box_rect.center().y()
            painter.drawLine(cx - 2, cy, cx + 2, cy)
            if not expanded:
                painter.drawLine(cx, cy - 2, cx, cy + 2)
            text_x = x + box_size + 6
        elif level > 0:
            painter.setPen(QPen(QColor(t["tree_line"]), 1.0))
            line_x = x + 3
            painter.drawLine(line_x, rect.top() + 2, line_x, mid_y)
            painter.drawLine(line_x, mid_y, line_x + 6, mid_y)
            text_x = x + 13
        else:
            text_x = x + 2

        font = QFont(option.font)
        font.setWeight(QFont.Weight.DemiBold if is_subasm else QFont.Weight.Normal)
        painter.setFont(font)
        painter.setPen(text_color)

        text_rect = QRect(text_x, rect.top(), max(10, rect.right() - text_x - 4), rect.height())
        elided = painter.fontMetrics().elidedText(name, Qt.ElideRight, text_rect.width())
        painter.drawText(text_rect, Qt.AlignVCenter | Qt.AlignLeft, elided)
        painter.restore()


# --- Главное окно приложения ---

class KompasRenamerApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} v{APP_VERSION} — Редактор дерева сборки")
        self.setWindowIcon(make_default_app_icon())
        self.resize(1380, 760)

        self.theme_name = "light"
        self.check_png_url = ensure_checkmark_png()
        self.log_path = get_log_path()

        self.components: list[ComponentModel] = []
        self.display_order: list[int] = []
        self.marking_conflicts: dict[str, list[str]] = {}
        self.sort_col: int | None = None
        self.sort_order = Qt.AscendingOrder

        self.snapshot_path: str = ""
        self.snapshot_items: dict[str, dict] = {}
        self.session_edited_names: dict[str, str] = {}
        self.session_reverted_markings: set[str] = set()
        self.manual_snapshot_add: set[str] = set()

        self.api7 = None
        self.active_doc3d = None
        self.root_file_path = ""
        self.active_doc_name = ""
        self.orig_asm_marking = ""
        self.orig_asm_name = ""
        self._is_loading = False

        self._init_ui()
        self._apply_theme("light")

    def _log(self, message: str):
        try:
            ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(self.log_path, "a", encoding="utf-8") as f:
                f.write(f"[{ts}] {message}\n")
        except Exception:
            pass

    def _comp_at_row(self, row: int) -> ComponentModel | None:
        if 0 <= row < len(self.display_order):
            return self.components[self.display_order[row]]
        return None

    def _init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(10, 8, 10, 6)
        layout.setSpacing(7)

        # 1. Верхняя панель действий
        toolbar = QHBoxLayout()
        toolbar.setSpacing(7)

        self.btn_load = QPushButton("Загрузить из открытой сборки")
        self.btn_load.clicked.connect(self.load_from_kompas)

        self.btn_apply = QPushButton("Применить в КОМПАС-3D")
        self.btn_apply.setObjectName("PrimaryBtn")
        self.btn_apply.clicked.connect(self.apply_to_kompas)
        self.btn_apply.setEnabled(False)

        self.amber_frame = QFrame()
        self.amber_frame.setObjectName("AmberBadge")
        amber_layout = QHBoxLayout(self.amber_frame)
        amber_layout.setContentsMargins(8, 3, 9, 3)
        self.chk_write_to_files = QCheckBox("Записывать в исходные файлы (.a3d / .m3d)")
        self.chk_write_to_files.setChecked(True)
        self.chk_write_to_files.setToolTip(
            "Если включено — прописывает Формат, Обозначение и Наименование прямо внутрь файлов "
            "подсборок (.a3d) и деталей (.m3d) и сохраняет их на диск.\n"
            "При блокировке файлов КОМПАСом предложит временно закрыть и переоткрыть головную сборку."
        )
        self.chk_write_to_files.toggled.connect(self._update_amber_badge)
        amber_layout.addWidget(self.chk_write_to_files)

        self.chk_hide_standard = QCheckBox("Скрывать стандартные")
        self.chk_hide_standard.setChecked(True)
        self.chk_hide_standard.setToolTip(
            "Скрывает стандартные изделия без повторного чтения из КОМПАС-3D (не сбрасывает ваши правки)."
        )
        self.chk_hide_standard.stateChanged.connect(self._on_hide_standard_changed)

        self.btn_on_top = QPushButton("Поверх всех окон")
        self.btn_on_top.setObjectName("PinBtn")
        self.btn_on_top.setCheckable(True)
        self.btn_on_top.setToolTip("Закрепить окно программы поверх КОМПАС-3D")
        self.btn_on_top.toggled.connect(self._toggle_stay_on_top)

        theme_box = QFrame()
        theme_box.setObjectName("ThemeSwitch")
        theme_layout = QHBoxLayout(theme_box)
        theme_layout.setContentsMargins(2, 2, 2, 2)
        theme_layout.setSpacing(2)

        self.btn_theme_light = QPushButton()
        self.btn_theme_light.setObjectName("ThemeBtn")
        self.btn_theme_light.setCheckable(True)
        self.btn_theme_light.setChecked(True)
        self.btn_theme_light.setToolTip("Светлая тема")
        self.btn_theme_light.clicked.connect(lambda: self._apply_theme("light"))

        self.btn_theme_dark = QPushButton()
        self.btn_theme_dark.setObjectName("ThemeBtn")
        self.btn_theme_dark.setCheckable(True)
        self.btn_theme_dark.setToolTip("Тёмная тема")
        self.btn_theme_dark.clicked.connect(lambda: self._apply_theme("dark"))

        theme_layout.addWidget(self.btn_theme_light)
        theme_layout.addWidget(self.btn_theme_dark)

        toolbar.addWidget(self.btn_load)
        toolbar.addWidget(self.btn_apply)
        toolbar.addSpacing(4)
        toolbar.addWidget(self.amber_frame)
        toolbar.addSpacing(4)
        toolbar.addWidget(self.chk_hide_standard)
        toolbar.addStretch()
        toolbar.addWidget(self.btn_on_top)
        toolbar.addWidget(theme_box)
        layout.addLayout(toolbar)

        # 2. Карточка документа (реквизиты головной сборки)
        doc_card = QFrame()
        doc_card.setObjectName("Card")
        doc_layout = QHBoxLayout(doc_card)
        doc_layout.setContentsMargins(9, 6, 9, 6)
        doc_layout.setSpacing(8)

        self.lbl_doc_name = QLabel("Сборка не загружена")
        self.lbl_doc_name.setObjectName("DocBadge")

        lbl_marking = QLabel("Обозначение:")
        lbl_marking.setObjectName("FieldLabel")
        self.edit_asm_marking = QLineEdit()
        self.edit_asm_marking.setPlaceholderText("Обозначение (шифр) сборки...")
        self.edit_asm_marking.setEnabled(False)
        self.edit_asm_marking.textChanged.connect(self._on_asm_field_changed)

        self.btn_copy_marking = QPushButton("Копировать")
        self.btn_copy_marking.setObjectName("SmallBtn")
        self.btn_copy_marking.setEnabled(False)
        self.btn_copy_marking.clicked.connect(self._copy_asm_marking)

        lbl_name = QLabel("Наименование:")
        lbl_name.setObjectName("FieldLabel")
        self.edit_asm_name = QLineEdit()
        self.edit_asm_name.setPlaceholderText("Наименование головной сборки...")
        self.edit_asm_name.setEnabled(False)
        self.edit_asm_name.textChanged.connect(self._on_asm_field_changed)

        doc_layout.addWidget(self.lbl_doc_name)
        doc_layout.addSpacing(4)
        doc_layout.addWidget(lbl_marking)
        doc_layout.addWidget(self.edit_asm_marking, stretch=2)
        doc_layout.addWidget(self.btn_copy_marking)
        doc_layout.addSpacing(6)
        doc_layout.addWidget(lbl_name)
        doc_layout.addWidget(self.edit_asm_name, stretch=3)
        layout.addWidget(doc_card)

        # 3. Панель поиска, фильтров, слепка и управления деревом
        nav_panel = QHBoxLayout()
        nav_panel.setSpacing(6)

        self.edit_search = QLineEdit()
        self.edit_search.setPlaceholderText("Поиск по наименованию, обозначению, формату или имени файла...")
        self.edit_search.setClearButtonEnabled(True)
        self.edit_search.textChanged.connect(self._update_rows_visibility)

        self.chk_only_unfinished = QCheckBox("Без обозначения / шаблонные")
        self.chk_only_unfinished.setToolTip(
            "Показывает позиции с пустым обозначением или стандартными именами "
            "(Деталь, Сборка, Тело 1, теги профилей @/), включая вложенные."
        )
        self.chk_only_unfinished.stateChanged.connect(self._update_rows_visibility)

        self.chk_highlight_3d = QCheckBox("Подсвечивать в 3D")
        self.chk_highlight_3d.setChecked(True)
        self.chk_highlight_3d.setToolTip(
            "При выборе строки выделяет деталь или подсборку в окне КОМПАС-3D."
        )

        self.btn_toggle_replace = QPushButton("Замена")
        self.btn_toggle_replace.setObjectName("SmallBtn")
        self.btn_toggle_replace.setCheckable(True)
        self.btn_toggle_replace.setToolTip("Открыть панель «Найти и заменить» (Ctrl+H)")
        self.btn_toggle_replace.toggled.connect(self._toggle_replace_bar)

        self.btn_save_snapshot = QPushButton("Сохранить слепок")
        self.btn_save_snapshot.setObjectName("SmallBtn")
        self.btn_save_snapshot.setEnabled(False)
        self.btn_save_snapshot.setToolTip(
            "Сохранить слепок изменённых пользователем наименований в JSON по обозначениям (шифрам)."
        )
        self.btn_save_snapshot.clicked.connect(self._open_save_snapshot_dialog)

        self.btn_restore_snapshot = QPushButton("Восстановить слепок")
        self.btn_restore_snapshot.setObjectName("SmallBtn")
        self.btn_restore_snapshot.setEnabled(False)
        self.btn_restore_snapshot.setToolTip(
            "Открыть окно сверки и выборочно восстановить наименования из JSON-слепка по обозначениям."
        )
        self.btn_restore_snapshot.clicked.connect(self._open_restore_snapshot_dialog)

        self.btn_expand_all = QPushButton("[+]")
        self.btn_expand_all.setObjectName("SmallBtn")
        self.btn_expand_all.setEnabled(False)
        self.btn_expand_all.setToolTip("Развернуть все подсборки")
        self.btn_expand_all.clicked.connect(lambda: self._set_all_expanded(True))

        self.btn_collapse_all = QPushButton("[-]")
        self.btn_collapse_all.setObjectName("SmallBtn")
        self.btn_collapse_all.setEnabled(False)
        self.btn_collapse_all.setToolTip("Свернуть все подсборки")
        self.btn_collapse_all.clicked.connect(lambda: self._set_all_expanded(False))

        self.btn_reset_edits = QPushButton("Сбросить")
        self.btn_reset_edits.setObjectName("SmallBtn")
        self.btn_reset_edits.setEnabled(False)
        self.btn_reset_edits.setToolTip("Отменяет все несохранённые правки в таблице и шапке сборки.")
        self.btn_reset_edits.clicked.connect(self._reset_edits)

        nav_panel.addWidget(self.edit_search, stretch=2)
        nav_panel.addWidget(self.chk_only_unfinished)
        nav_panel.addWidget(self.chk_highlight_3d)
        nav_panel.addSpacing(2)
        nav_panel.addWidget(self.btn_toggle_replace)
        nav_panel.addWidget(self.btn_save_snapshot)
        nav_panel.addWidget(self.btn_restore_snapshot)
        nav_panel.addWidget(self.btn_expand_all)
        nav_panel.addWidget(self.btn_collapse_all)
        nav_panel.addWidget(self.btn_reset_edits)
        layout.addLayout(nav_panel)

        # 3.1. Сворачиваемая панель «Найти и заменить» (Ctrl+H)
        self.replace_card = QFrame()
        self.replace_card.setObjectName("Card")
        self.replace_card.setVisible(False)
        rep_layout = QHBoxLayout(self.replace_card)
        rep_layout.setContentsMargins(9, 6, 9, 6)
        rep_layout.setSpacing(8)

        lbl_find = QLabel("Найти:")
        lbl_find.setObjectName("FieldLabel")
        self.edit_find = QLineEdit()
        self.edit_find.setPlaceholderText("Например: С235")
        self.edit_find.setClearButtonEnabled(True)

        lbl_rep = QLabel("Заменить на:")
        lbl_rep.setObjectName("FieldLabel")
        self.edit_replace = QLineEdit()
        self.edit_replace.setPlaceholderText("Например: С345-6 ГОСТ 27772-2021")
        self.edit_replace.setClearButtonEnabled(True)

        self.cmb_replace_col = QComboBox()
        self.cmb_replace_col.addItems(["Наименование", "Обозначение", "Формат", "Все редактируемые"])
        self.cmb_replace_col.setToolTip("В каких столбцах выполнять замену")

        self.chk_case_sensitive = QCheckBox("Регистр")
        self.chk_case_sensitive.setToolTip("Учитывать регистр букв при поиске")

        self.btn_replace_visible = QPushButton("Заменить в видимых")
        self.btn_replace_visible.setObjectName("SmallBtn")
        self.btn_replace_visible.setToolTip(
            "Заменяет текст во всех видимых и отмеченных галочкой строках."
        )
        self.btn_replace_visible.clicked.connect(lambda: self._run_find_replace(only_selected=False))

        self.btn_replace_selected = QPushButton("В выделенных")
        self.btn_replace_selected.setObjectName("SmallBtn")
        self.btn_replace_selected.setToolTip("Заменяет текст только в выделенных строках таблицы.")
        self.btn_replace_selected.clicked.connect(lambda: self._run_find_replace(only_selected=True))

        rep_layout.addWidget(lbl_find)
        rep_layout.addWidget(self.edit_find, stretch=2)
        rep_layout.addWidget(lbl_rep)
        rep_layout.addWidget(self.edit_replace, stretch=2)
        rep_layout.addWidget(self.cmb_replace_col)
        rep_layout.addWidget(self.chk_case_sensitive)
        rep_layout.addWidget(self.btn_replace_visible)
        rep_layout.addWidget(self.btn_replace_selected)
        layout.addWidget(self.replace_card)

        self.shortcut_replace = QShortcut(QKeySequence("Ctrl+H"), self)
        self.shortcut_replace.activated.connect(self._open_replace_bar_shortcut)

        # 4. Основная таблица (7 колонок, компактные строки 23px)
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            "✓",
            "№",
            "Из дерева (исходное)",
            "Кол-во",
            "Формат",
            "Обозначение",
            "Наименование (редактирование)",
        ])
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(23)
        self.table.setAlternatingRowColors(False)
        self.table.setShowGrid(True)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_table_context_menu)
        self.table.installEventFilter(self)

        self.tree_delegate = TreeColumnDelegate(self.table)
        self.table.setItemDelegateForColumn(2, self.tree_delegate)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setStretchLastSection(True)
        header.setSectionsClickable(True)
        header.setSortIndicatorShown(False)
        header.sectionClicked.connect(self._on_header_clicked)

        self.table.setColumnWidth(0, 30)
        self.table.setColumnWidth(1, 40)
        self.table.setColumnWidth(2, 320)
        self.table.setColumnWidth(3, 52)
        self.table.setColumnWidth(4, 68)
        self.table.setColumnWidth(5, 200)

        self.table.itemChanged.connect(self._on_item_changed)
        self.table.cellClicked.connect(self._on_cell_clicked)
        self.table.currentCellChanged.connect(self._on_current_cell_changed)
        layout.addWidget(self.table)

        # 5. Нижняя строка состояния
        status_bar = QHBoxLayout()
        status_bar.setContentsMargins(2, 0, 2, 0)
        status_bar.setSpacing(10)

        self.lbl_status = QLabel("Откройте сборку в КОМПАС-3D и нажмите «Загрузить».")
        self.lbl_status.setObjectName("StatusLabel")

        self.lbl_filter_count = QLabel("")
        self.lbl_filter_count.setObjectName("StatusLabel")

        self.btn_conflicts = QPushButton("")
        self.btn_conflicts.setObjectName("ConflictBadgeBtn")
        self.btn_conflicts.setCheckable(True)
        self.btn_conflicts.setCursor(Qt.PointingHandCursor)
        self.btn_conflicts.setVisible(False)
        self.btn_conflicts.setToolTip(
            "Найдены позиции с разными наименованиями, но одинаковым обозначением (шифром).\n"
            "Нажмите, чтобы отфильтровать и показать только конфликтующие строки."
        )
        self.btn_conflicts.toggled.connect(self._update_rows_visibility)

        self.lbl_modified = QLabel("")
        self.lbl_modified.setObjectName("ModifiedBadge")
        self.lbl_modified.setVisible(False)

        self.btn_about = QPushButton(
            f"v{APP_VERSION}  •  © {APP_YEAR} {APP_AUTHOR}, {APP_CITY}"
        )
        self.btn_about.setObjectName("AboutBtn")
        self.btn_about.setCursor(Qt.PointingHandCursor)
        self.btn_about.setToolTip("О программе")
        self.btn_about.clicked.connect(self._show_about_dialog)

        self.lbl_sep = QLabel("|")
        self.lbl_sep.setObjectName("StatusLabel")

        self.lbl_conn_status = QLabel("● КОМПАС-3D не подключён")
        self.lbl_conn_status.setObjectName("StatusLabel")

        status_bar.addWidget(self.lbl_status)
        status_bar.addWidget(self.lbl_filter_count)
        status_bar.addStretch()
        status_bar.addWidget(self.btn_conflicts)
        status_bar.addWidget(self.lbl_modified)
        status_bar.addWidget(self.btn_about)
        status_bar.addWidget(self.lbl_sep)
        status_bar.addWidget(self.lbl_conn_status)
        layout.addLayout(status_bar)

        self._update_amber_badge(self.chk_write_to_files.isChecked())

    # --- Сверка конфликтов шифров ---

    def _refresh_marking_conflicts(self):
        self.marking_conflicts = find_marking_conflicts(
            self.components, ignore_standard=self.chk_hide_standard.isChecked()
        )
        cnt = len(self.marking_conflicts)
        if cnt > 0:
            self.btn_conflicts.setText(f"⚠ Конфликты шифров: {cnt}")
            self.btn_conflicts.setVisible(True)
        else:
            if self.btn_conflicts.isChecked():
                self.btn_conflicts.blockSignals(True)
                self.btn_conflicts.setChecked(False)
                self.btn_conflicts.blockSignals(False)
            self.btn_conflicts.setVisible(False)

    def _on_hide_standard_changed(self):
        self._refresh_marking_conflicts()
        self._recolor_table_items()
        self._update_rows_visibility()

    def _build_cell_tooltip(self, comp: ComponentModel, include_conflict: bool = False) -> str:
        hint = (
            "Локальный элемент"
            if comp.is_local
            else f"Внешний файл: {os.path.basename(comp.owner_file)}"
        )
        if comp.is_subassembly and comp.has_children:
            hint += " • Кликните, чтобы раскрыть/свернуть состав"
        m = comp.cur_marking.strip()
        if m and m in self.snapshot_items:
            hint += "\n• Защищено слепком наименований"
        if include_conflict and m in self.marking_conflicts:
            conflict_names = "\n • ".join(self.marking_conflicts[m][:6])
            hint = (
                f"⚠ КОНФЛИКТ ШИФРА «{m}»: назначен разным деталям:\n"
                f" • {conflict_names}\n\n" + hint
            )
        return hint

    # --- Слепок пользовательских наименований ---

    def _refresh_snapshot_state(self):
        if not self.snapshot_path and self.root_file_path:
            self.snapshot_path = default_snapshot_path(self.root_file_path)

        if self.snapshot_path and os.path.exists(self.snapshot_path):
            data, err = load_snapshot_file(self.snapshot_path)
            if err:
                self._log(f"SNAPSHOT LOAD ERROR ({self.snapshot_path}): {err}")
            self.snapshot_items = data["items"] if not err else {}
        else:
            self.snapshot_items = {}

        cnt = len(self.snapshot_items)
        if cnt > 0:
            self.btn_restore_snapshot.setText(f"Восстановить ({cnt})")
            self.btn_restore_snapshot.setObjectName("SnapshotReadyBtn")
            self.btn_restore_snapshot.setToolTip(
                f"Найден слепок: {os.path.basename(self.snapshot_path)} (записей: {cnt}).\n"
                "Нажмите, чтобы открыть окно сверки и выборочно восстановить наименования."
            )
        else:
            self.btn_restore_snapshot.setText("Восстановить слепок")
            self.btn_restore_snapshot.setObjectName("SmallBtn")
            self.btn_restore_snapshot.setToolTip(
                "Открыть JSON-файл слепка для выборочного восстановления наименований."
            )
        self.btn_restore_snapshot.style().unpolish(self.btn_restore_snapshot)
        self.btn_restore_snapshot.style().polish(self.btn_restore_snapshot)

    def _open_save_snapshot_dialog(self):
        if not self.components:
            return
        initial_path = self.snapshot_path or default_snapshot_path(self.root_file_path)
        dlg = SaveSnapshotDialog(
            parent=self,
            components=self.components,
            assembly_name=self.active_doc_name,
            initial_path=initial_path,
            session_edited_names=self.session_edited_names,
            session_reverted_markings=self.session_reverted_markings,
            manual_add_markings=self.manual_snapshot_add,
            theme_name=self.theme_name,
            stylesheet=self.styleSheet(),
        )
        if dlg.exec() == QDialog.Accepted:
            self.snapshot_path = dlg.saved_path
            self.snapshot_items = dlg.saved_items
            for m in list(self.session_edited_names.keys()):
                if m in self.snapshot_items:
                    del self.session_edited_names[m]
            self.session_reverted_markings.difference_update(
                {m for m in self.session_reverted_markings if m not in self.snapshot_items}
            )
            self.manual_snapshot_add.clear()
            self._refresh_snapshot_state()
            bak_note = f", backup={os.path.basename(dlg.backup_path)}" if dlg.backup_path else ""
            self._log(
                f"SNAPSHOT SAVED ({self.snapshot_path}): "
                f"saved={dlg.saved_count}, removed={dlg.removed_count}, "
                f"total={len(self.snapshot_items)}{bak_note}"
            )
            self.lbl_status.setText(
                f"Слепок сохранён ({os.path.basename(self.snapshot_path)}): "
                f"записано {dlg.saved_count}, удалено {dlg.removed_count}, всего {len(self.snapshot_items)}."
            )

    def _open_restore_snapshot_dialog(self):
        if not self.components:
            return
        path = self.snapshot_path or default_snapshot_path(self.root_file_path)
        if not path or not os.path.exists(path):
            start_dir = os.path.dirname(self.root_file_path) if self.root_file_path else os.getcwd()
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                "Выберите файл слепка для восстановления",
                start_dir,
                "Слепок KompasRenamer (*.renamer.json);;JSON (*.json)",
            )
            if not chosen:
                return
            path = chosen

        dlg = RestoreSnapshotDialog(
            parent=self,
            components=self.components,
            snapshot_path=path,
            current_assembly_name=self.active_doc_name,
            theme_name=self.theme_name,
            stylesheet=self.styleSheet(),
        )
        if dlg.exec() != QDialog.Accepted:
            return

        self.snapshot_path = dlg.snapshot_path
        self._refresh_snapshot_state()

        selected_updates = dlg.selected_updates
        if not selected_updates:
            return

        updated_rows = 0
        self._is_loading = True
        for row in range(self.table.rowCount()):
            comp = self._comp_at_row(row)
            if comp is None or comp.is_standard:
                continue
            m = comp.cur_marking.strip()
            if m not in selected_updates:
                continue
            entry, preserve_len = selected_updates[m]
            new_name, _ = resolve_snapshot_name(entry, comp.cur_name, preserve_len)
            cell = self.table.item(row, 6)
            if cell is not None and cell.text().strip() != new_name.strip():
                comp.cur_name = new_name
                comp.checked = True
                cell.setText(new_name)
                chk_cell = self.table.item(row, 0)
                if chk_cell is not None:
                    chk_cell.setCheckState(Qt.Checked)
                self.session_reverted_markings.discard(m)
                updated_rows += 1
        self._is_loading = False

        self._refresh_marking_conflicts()
        self._recolor_table_items()
        self._update_rows_visibility()
        self._update_modified_counter()

        missing_cnt = len(dlg.missing_markings)
        self._log(
            f"SNAPSHOT RESTORED TO TABLE ({self.snapshot_path}): "
            f"rows={updated_rows}, missing={missing_cnt}"
        )
        msg_extra = f", не найдено в модели: {missing_cnt}" if missing_cnt else ""
        self.lbl_status.setText(
            f"Перенесено из слепка в таблицу: {updated_rows} поз.{msg_extra}. "
            "Нажмите «Применить в КОМПАС-3D» для записи."
        )

    def _mark_selected_for_snapshot(self, add_to_snapshot: bool):
        rows = self._get_selected_visible_rows()
        if not rows:
            return
        affected = 0
        no_marking = 0
        for row in rows:
            comp = self._comp_at_row(row)
            if comp is None:
                continue
            m = comp.cur_marking.strip()
            if not m:
                no_marking += 1
                continue
            if add_to_snapshot:
                self.manual_snapshot_add.add(m)
                self.session_reverted_markings.discard(m)
                affected += 1
            else:
                self.manual_snapshot_add.discard(m)
                self.session_edited_names.pop(m, None)
                self.session_reverted_markings.add(m)
                affected += 1

        if add_to_snapshot:
            self.lbl_status.setText(
                f"Помечено для добавления в слепок: {affected}"
                + (f" (пропущено без шифра: {no_marking})" if no_marking else "")
                + ". Нажмите «Сохранить слепок»."
            )
        else:
            self.lbl_status.setText(
                f"Помечено к удалению из слепка: {affected}. Нажмите «Сохранить слепок»."
            )

    # --- Сортировка столбцов и массовое переключение галочек ---

    def _on_header_clicked(self, col: int):
        if not self.components:
            return

        if col == 0:
            visible_rows = [
                r for r in range(self.table.rowCount())
                if not self.table.isRowHidden(r)
            ]
            if not visible_rows:
                return
            all_checked = all(
                self.table.item(r, 0).checkState() == Qt.Checked for r in visible_rows
            )
            new_state = Qt.Unchecked if all_checked else Qt.Checked
            self._is_loading = True
            for r in visible_rows:
                self.table.item(r, 0).setCheckState(new_state)
                comp = self._comp_at_row(r)
                if comp is not None:
                    comp.checked = (new_state == Qt.Checked)
            self._is_loading = False
            self._update_modified_counter()
            self.lbl_status.setText(
                "Сняты галочки у видимых строк."
                if new_state == Qt.Unchecked
                else "Отмечены все видимые строки."
            )
            return

        if self.sort_col != col:
            self.sort_col = col
            self.sort_order = Qt.AscendingOrder
        elif self.sort_order == Qt.AscendingOrder:
            self.sort_order = Qt.DescendingOrder
        else:
            self.sort_col = None
            self.sort_order = Qt.AscendingOrder

        self._apply_sort()

    def _apply_sort(self):
        if not self.components:
            return

        header = self.table.horizontalHeader()
        col_names = {
            1: "№",
            2: "Из дерева (исходное)",
            3: "Кол-во",
            4: "Формат",
            5: "Обозначение",
            6: "Наименование",
        }

        if self.sort_col is None:
            self.display_order = list(range(len(self.components)))
            header.setSortIndicatorShown(False)
            self.lbl_status.setText("Восстановлен исходный порядок дерева сборки.")
        else:
            col = self.sort_col
            reverse = (self.sort_order == Qt.DescendingOrder)
            all_indices = list(range(len(self.components)))

            if col == 1:
                self.display_order = sorted(
                    all_indices,
                    key=lambda idx: self.components[idx].orig_num,
                    reverse=reverse,
                )
            elif col == 3:
                self.display_order = sorted(
                    all_indices,
                    key=lambda idx: (
                        len(self.components[idx].objs),
                        self.components[idx].orig_num,
                    ),
                    reverse=reverse,
                )
            else:
                attr_map = {
                    2: "orig_name",
                    4: "cur_format",
                    5: "cur_marking",
                    6: "cur_name",
                }
                attr = attr_map[col]
                non_empty = [
                    idx for idx in all_indices
                    if (getattr(self.components[idx], attr) or "").strip()
                ]
                empty = [
                    idx for idx in all_indices
                    if not (getattr(self.components[idx], attr) or "").strip()
                ]
                non_empty.sort(
                    key=lambda idx: (
                        natural_sort_key(getattr(self.components[idx], attr)),
                        self.components[idx].orig_num,
                    ),
                    reverse=reverse,
                )
                self.display_order = non_empty + empty

            header.setSortIndicatorShown(True)
            header.setSortIndicator(col, self.sort_order)
            dir_text = "по убыванию" if reverse else "по возрастанию"
            self.lbl_status.setText(
                f"Сортировка: «{col_names.get(col, '')}» ({dir_text}). "
                "Третий клик по заголовку вернёт порядок дерева."
            )

        self._populate_table()
        self._update_rows_visibility()
        self._update_modified_counter()

    # --- Панель «Найти и заменить», контекстное меню и мульти-вставка ---

    def _toggle_replace_bar(self, checked: bool):
        self.replace_card.setVisible(checked)
        if checked:
            self.edit_find.setFocus()
            self.edit_find.selectAll()

    def _open_replace_bar_shortcut(self):
        if not self.btn_toggle_replace.isChecked():
            self.btn_toggle_replace.setChecked(True)
        else:
            self.edit_find.setFocus()
            self.edit_find.selectAll()

    def _get_selected_visible_rows(self) -> list[int]:
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()})
        return [r for r in rows if not self.table.isRowHidden(r)]

    def _run_find_replace(self, only_selected: bool):
        if not self.components:
            return
        find_text = self.edit_find.text()
        if not find_text:
            self.lbl_status.setText("Введите текст в поле «Найти».")
            self.edit_find.setFocus()
            return

        replace_text = self.edit_replace.text()
        col_mode = self.cmb_replace_col.currentIndex()
        if col_mode == 0:
            target_cols = (6,)
        elif col_mode == 1:
            target_cols = (5,)
        elif col_mode == 2:
            target_cols = (4,)
        else:
            target_cols = (4, 5, 6)

        flags = 0 if self.chk_case_sensitive.isChecked() else re.IGNORECASE
        pattern = re.compile(re.escape(find_text), flags)

        if only_selected:
            rows = self._get_selected_visible_rows()
            if not rows:
                self.lbl_status.setText("Сначала выделите нужные строки в таблице.")
                return
        else:
            rows = [
                r for r in range(self.table.rowCount())
                if not self.table.isRowHidden(r)
                and self.table.item(r, 0).checkState() == Qt.Checked
            ]

        replaced_cells = 0
        for row in rows:
            for col in target_cols:
                cell = self.table.item(row, col)
                if cell is None:
                    continue
                old_val = cell.text()
                new_val, cnt = pattern.subn(lambda _: replace_text, old_val)
                if cnt > 0 and new_val != old_val:
                    cell.setText(new_val)
                    replaced_cells += 1

        if replaced_cells > 0:
            self.lbl_status.setText(f"Выполнена замена в ячейках: {replaced_cells}")
        else:
            self.lbl_status.setText(f"Совпадений для «{find_text}» не найдено.")

    def _apply_sample_base_to_selected(self, sample_row: int):
        rows = self._get_selected_visible_rows()
        if not rows or sample_row < 0 or sample_row >= self.table.rowCount():
            return
        sample_cell = self.table.item(sample_row, 6)
        if sample_cell is None:
            return
        sample_base, _ = split_profile_length(sample_cell.text())
        if not sample_base.strip():
            return

        updated = 0
        for row in rows:
            if row == sample_row:
                continue
            cell = self.table.item(row, 6)
            if cell is None:
                continue
            _, target_tail = split_profile_length(cell.text())
            new_val = sample_base + target_tail
            if new_val != cell.text():
                cell.setText(new_val)
                updated += 1

        self.lbl_status.setText(
            f"Основа образца применена к строкам: {updated} (длины L = сохранены)."
        )

    def _apply_sample_marking_to_selected(self, sample_row: int):
        rows = self._get_selected_visible_rows()
        if not rows or sample_row < 0 or sample_row >= self.table.rowCount():
            return
        sample_cell = self.table.item(sample_row, 5)
        if sample_cell is None:
            return
        sample_val = sample_cell.text()

        updated = 0
        for row in rows:
            if row == sample_row:
                continue
            cell = self.table.item(row, 5)
            if cell is not None and cell.text() != sample_val:
                cell.setText(sample_val)
                updated += 1

        self.lbl_status.setText(f"Обозначение скопировано в строки: {updated}.")

    def _apply_sample_format_to_selected(self, sample_row: int):
        rows = self._get_selected_visible_rows()
        if not rows or sample_row < 0 or sample_row >= self.table.rowCount():
            return
        sample_cell = self.table.item(sample_row, 4)
        if sample_cell is None:
            return
        sample_val = sample_cell.text()

        updated = 0
        for row in rows:
            if row == sample_row:
                continue
            cell = self.table.item(row, 4)
            if cell is not None and cell.text() != sample_val:
                cell.setText(sample_val)
                updated += 1

        self.lbl_status.setText(f"Формат «{sample_val or '(пусто)'}» применён к строкам: {updated}.")

    def _copy_selected_cells(self):
        indexes = [
            idx for idx in self.table.selectedIndexes()
            if not self.table.isRowHidden(idx.row())
        ]
        if not indexes:
            return
        indexes.sort(key=lambda idx: (idx.row(), idx.column()))
        rows_dict = {}
        for idx in indexes:
            cell = self.table.item(idx.row(), idx.column())
            rows_dict.setdefault(idx.row(), []).append(cell.text() if cell else "")
        lines = ["\t".join(cols) for _, cols in sorted(rows_dict.items())]
        QApplication.clipboard().setText("\n".join(lines))

    def _paste_to_selected(self, preserve_length: bool = False):
        clip = QApplication.clipboard().text()
        if not clip:
            return

        lines = [line for line in clip.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
        if lines and lines[-1] == "":
            lines.pop()
        if not lines:
            return

        if preserve_length:
            rows = self._get_selected_visible_rows()
            if not rows:
                return
            sample_base, _ = split_profile_length(lines[0].split("\t")[-1])
            if not sample_base.strip():
                return
            updated = 0
            for row in rows:
                cell = self.table.item(row, 6)
                if cell is None:
                    continue
                _, target_tail = split_profile_length(cell.text())
                new_val = sample_base + target_tail
                if new_val != cell.text():
                    cell.setText(new_val)
                    updated += 1
            self.lbl_status.setText(
                f"Вставлена основа в строки: {updated} (длины L = сохранены)."
            )
            return

        indexes = [
            idx for idx in self.table.selectedIndexes()
            if idx.column() in (4, 5, 6) and not self.table.isRowHidden(idx.row())
        ]
        if not indexes:
            return
        indexes.sort(key=lambda idx: (idx.row(), idx.column()))

        updated = 0
        if len(lines) == 1 and "\t" not in lines[0]:
            val = lines[0]
            for idx in indexes:
                cell = self.table.item(idx.row(), idx.column())
                if cell is not None and cell.text() != val:
                    cell.setText(val)
                    updated += 1
        else:
            start_row = indexes[0].row()
            start_col = indexes[0].column()
            visible_rows = [
                r for r in range(start_row, self.table.rowCount())
                if not self.table.isRowHidden(r)
            ]
            for r_offset, line in enumerate(lines):
                if r_offset >= len(visible_rows):
                    break
                target_row = visible_rows[r_offset]
                parts = line.split("\t")
                for c_offset, val in enumerate(parts):
                    target_col = start_col + c_offset
                    if target_col not in (4, 5, 6):
                        continue
                    cell = self.table.item(target_row, target_col)
                    if cell is not None and cell.text() != val:
                        cell.setText(val)
                        updated += 1

        if updated > 0:
            self.lbl_status.setText(f"Вставлено значений в ячейки: {updated}")

    def _reset_selected_rows(self):
        rows = self._get_selected_visible_rows()
        if not rows:
            return
        for row in rows:
            comp = self._comp_at_row(row)
            if comp is None:
                continue
            m = comp.cur_marking.strip()
            if m and m in self.snapshot_items:
                self.session_reverted_markings.add(m)
            self.manual_snapshot_add.discard(m)
            self.table.item(row, 4).setText(comp.orig_format)
            self.table.item(row, 5).setText(comp.orig_marking)
            self.table.item(row, 6).setText(comp.orig_name)
        self.lbl_status.setText(f"Сброшены правки для строк: {len(rows)}")

    def _show_table_context_menu(self, pos):
        index = self.table.indexAt(pos)
        if not index.isValid():
            return
        clicked_row = index.row()
        selected_rows = self._get_selected_visible_rows()
        if clicked_row not in selected_rows:
            self.table.setCurrentCell(clicked_row, index.column())
            selected_rows = [clicked_row]

        has_multi = len(selected_rows) > 1
        menu = QMenu(self)

        act_apply_base = menu.addAction(
            f"Применить основу этой строки к выделенным ({len(selected_rows)}) — сохранить L ="
        )
        act_apply_base.setEnabled(has_multi)
        act_apply_base.triggered.connect(lambda: self._apply_sample_base_to_selected(clicked_row))

        act_apply_marking = menu.addAction(
            f"Применить обозначение этой строки к выделенным ({len(selected_rows)})"
        )
        act_apply_marking.setEnabled(has_multi)
        act_apply_marking.triggered.connect(
            lambda: self._apply_sample_marking_to_selected(clicked_row)
        )

        act_apply_format = menu.addAction(
            f"Применить формат этой строки к выделенным ({len(selected_rows)})"
        )
        act_apply_format.setEnabled(has_multi)
        act_apply_format.triggered.connect(
            lambda: self._apply_sample_format_to_selected(clicked_row)
        )

        menu.addSeparator()

        act_copy = menu.addAction("Копировать\tCtrl+C")
        act_copy.triggered.connect(self._copy_selected_cells)

        act_paste = menu.addAction("Вставить в выделенные\tCtrl+V")
        act_paste.triggered.connect(lambda: self._paste_to_selected(preserve_length=False))

        act_paste_keep_l = menu.addAction("Вставить основу (сохранить L =)\tCtrl+Shift+V")
        act_paste_keep_l.triggered.connect(lambda: self._paste_to_selected(preserve_length=True))

        menu.addSeparator()

        act_snap_add = menu.addAction(f"Добавить в слепок (при сохранении) ({len(selected_rows)})")
        act_snap_add.triggered.connect(lambda: self._mark_selected_for_snapshot(True))

        act_snap_del = menu.addAction(f"Удалить из слепка (при сохранении) ({len(selected_rows)})")
        act_snap_del.triggered.connect(lambda: self._mark_selected_for_snapshot(False))

        menu.addSeparator()

        act_reset_sel = menu.addAction(f"Сбросить правки для выделенных ({len(selected_rows)})")
        act_reset_sel.triggered.connect(self._reset_selected_rows)

        menu.exec(self.table.viewport().mapToGlobal(pos))

    def eventFilter(self, source, event):
        if source is self.table and event.type() == QEvent.KeyPress:
            mods = event.modifiers()
            key = event.key()
            if mods == Qt.ControlModifier and key == Qt.Key_C:
                self._copy_selected_cells()
                return True
            if mods == Qt.ControlModifier and key == Qt.Key_V:
                self._paste_to_selected(preserve_length=False)
                return True
            if mods == (Qt.ControlModifier | Qt.ShiftModifier) and key == Qt.Key_V:
                self._paste_to_selected(preserve_length=True)
                return True
        return super().eventFilter(source, event)

    # --- О программе и оформление ---

    def _show_about_dialog(self):
        QMessageBox.about(
            self,
            f"О программе {APP_NAME}",
            f"<b>{APP_NAME}</b> — Редактор дерева сборки<br>"
            f"Версия: <b>{APP_VERSION}</b><br><br>"
            f"Автор: {APP_AUTHOR}<br>"
            f"Город: {APP_CITY}, {APP_YEAR}<br><br>"
            f"Совместимость: КОМПАС-3D v25 (API 7)<br>"
            f"Файл лога: <code>{self.log_path}</code>",
        )

    def _apply_theme(self, theme_name: str):
        self.theme_name = theme_name
        t = THEMES[theme_name]
        self.btn_theme_light.setChecked(theme_name == "light")
        self.btn_theme_dark.setChecked(theme_name == "dark")

        self.setStyleSheet(build_stylesheet(theme_name, self.check_png_url))
        self.tree_delegate.theme_name = theme_name

        self.btn_load.setIcon(make_icon_refresh(t["text"]))
        self.btn_load.setIconSize(QSize(14, 14))
        self.btn_apply.setIcon(make_icon_check("#FFFFFF"))
        self.btn_apply.setIconSize(QSize(14, 14))
        self.btn_on_top.setIcon(
            make_icon_pin(t["accent_text"] if self.btn_on_top.isChecked() else t["text"])
        )
        self.btn_on_top.setIconSize(QSize(14, 14))
        self.btn_theme_light.setIcon(
            make_icon_sun(t["accent"] if theme_name == "light" else t["text_muted"])
        )
        self.btn_theme_dark.setIcon(
            make_icon_moon(t["accent"] if theme_name == "dark" else t["text_muted"])
        )

        self._update_amber_badge(self.chk_write_to_files.isChecked())
        self._update_conn_indicator(self.active_doc3d is not None)
        self._recolor_table_items()
        self._on_asm_field_changed()
        self.table.viewport().update()

    def _update_amber_badge(self, checked: bool):
        self.amber_frame.setProperty("active", "true" if checked else "false")
        self.amber_frame.style().unpolish(self.amber_frame)
        self.amber_frame.style().polish(self.amber_frame)

    def _update_conn_indicator(self, connected: bool):
        t = THEMES[self.theme_name]
        if connected:
            self.lbl_conn_status.setText("● КОМПАС-3D подключён")
            self.lbl_conn_status.setStyleSheet(
                f"color: {t['status_ok']}; font-weight: 500; font-size: 11.5px;"
            )
        else:
            self.lbl_conn_status.setText("● КОМПАС-3D не подключён")
            self.lbl_conn_status.setStyleSheet(f"color: {t['status_off']}; font-size: 11.5px;")

    def _toggle_stay_on_top(self, checked: bool):
        t = THEMES[self.theme_name]
        self.btn_on_top.setIcon(make_icon_pin(t["accent_text"] if checked else t["text"]))
        self.setWindowFlag(Qt.WindowStaysOnTopHint, checked)
        self.show()

    def _copy_asm_marking(self):
        text = self.edit_asm_marking.text().strip()
        if text:
            QApplication.clipboard().setText(text)
            self.lbl_status.setText(f"Скопировано в буфер: {text}")

    def _on_asm_field_changed(self):
        if self._is_loading:
            return
        t = THEMES[self.theme_name]
        marking_changed = self.edit_asm_marking.text().strip() != self.orig_asm_marking
        name_changed = self.edit_asm_name.text().strip() != self.orig_asm_name

        self.edit_asm_marking.setStyleSheet(
            f"background-color: {t['modified_bg']}; color: {t['modified_text']};"
            if marking_changed
            else ""
        )
        self.edit_asm_name.setStyleSheet(
            f"background-color: {t['modified_bg']}; color: {t['modified_text']};"
            if name_changed
            else ""
        )
        self._update_modified_counter()

    def _recolor_table_items(self):
        if not self.display_order:
            return
        t = THEMES[self.theme_name]
        readonly_bg = QBrush(QColor(t["readonly_bg"]))
        qty_bg = QBrush(QColor(t["qty_bg"]))
        subasm_bg = QBrush(QColor(t["subasm_bg"]))
        default_bg = QBrush(QColor(t["surface"]))
        default_fg = QBrush(QColor(t["text"]))
        mod_bg = QBrush(QColor(t["modified_bg"]))
        mod_fg = QBrush(QColor(t["modified_text"]))
        conflict_bg = QBrush(QColor(t["danger_bg"]))
        conflict_fg = QBrush(QColor(t["danger_text"]))

        self._is_loading = True
        for row in range(self.table.rowCount()):
            comp = self._comp_at_row(row)
            if comp is None:
                continue
            is_subasm = comp.is_subassembly
            self.table.item(row, 0).setBackground(subasm_bg if is_subasm else readonly_bg)
            self.table.item(row, 1).setBackground(subasm_bg if is_subasm else readonly_bg)
            self.table.item(row, 2).setBackground(subasm_bg if is_subasm else readonly_bg)
            self.table.item(row, 3).setBackground(subasm_bg if is_subasm else qty_bg)

            f_item = self.table.item(row, 4)
            m_item = self.table.item(row, 5)
            n_item = self.table.item(row, 6)

            f_changed = comp.is_format_modified
            m_changed = comp.is_marking_modified
            n_changed = comp.is_name_modified
            is_conflict = comp.cur_marking.strip() in self.marking_conflicts

            f_item.setBackground(mod_bg if f_changed else default_bg)
            f_item.setForeground(mod_fg if f_changed else default_fg)

            if is_conflict:
                m_item.setBackground(conflict_bg)
                m_item.setForeground(conflict_fg)
            else:
                m_item.setBackground(mod_bg if m_changed else default_bg)
                m_item.setForeground(mod_fg if m_changed else default_fg)
            m_item.setToolTip(self._build_cell_tooltip(comp, include_conflict=True))

            n_item.setBackground(mod_bg if n_changed else default_bg)
            n_item.setForeground(mod_fg if n_changed else default_fg)
        self._is_loading = False

    def _update_modified_counter(self):
        count = 0
        if self.active_doc3d is not None:
            if (
                self.edit_asm_marking.text().strip() != self.orig_asm_marking
                or self.edit_asm_name.text().strip() != self.orig_asm_name
            ):
                count += 1

        for comp in self.components:
            if comp.checked and comp.is_modified:
                count += 1

        if count > 0:
            self.lbl_modified.setText(f"Изменений к записи: {count}")
            self.lbl_modified.setVisible(True)
            self.btn_reset_edits.setEnabled(True)
        else:
            self.lbl_modified.setVisible(False)
            self.btn_reset_edits.setEnabled(False)

    def _reset_edits(self):
        if not self.components and self.active_doc3d is None:
            return
        self._is_loading = True
        self.edit_asm_marking.setText(self.orig_asm_marking)
        self.edit_asm_name.setText(self.orig_asm_name)
        self.edit_asm_marking.setStyleSheet("")
        self.edit_asm_name.setStyleSheet("")
        for row in range(self.table.rowCount()):
            comp = self._comp_at_row(row)
            if comp is None:
                continue
            comp.cur_format = comp.orig_format
            comp.cur_marking = comp.orig_marking
            comp.cur_name = comp.orig_name
            self.table.item(row, 4).setText(comp.orig_format)
            self.table.item(row, 5).setText(comp.orig_marking)
            self.table.item(row, 6).setText(comp.orig_name)
        self.manual_snapshot_add.clear()
        self.session_reverted_markings.clear()
        self._is_loading = False
        self._refresh_marking_conflicts()
        self._recolor_table_items()
        self._update_rows_visibility()
        self._update_modified_counter()
        self.lbl_status.setText("Несохранённые правки сброшены.")

    # --- Работа с КОМПАС-3D API 7 ---

    def _cast_api7(self, api7, obj, iface_name: str):
        if obj is None:
            return None
        raw = obj
        if hasattr(raw, "_dispobj_"):
            raw = raw._dispobj_
        if hasattr(raw, "_oleobj_"):
            raw = raw._oleobj_
        if hasattr(raw, "QueryInterface") and not hasattr(raw, "InvokeTypes"):
            raw = raw.QueryInterface(pythoncom.IID_IDispatch)
        cls = getattr(api7, iface_name)
        return cls(raw)

    def _is_kompas_running(self) -> bool:
        try:
            out = subprocess.check_output(
                ["tasklist", "/FI", "IMAGENAME eq KOMPAS.exe"],
                creationflags=0x08000000,
                text=True,
                errors="ignore",
            )
            return "kompas.exe" in out.lower()
        except Exception:
            return True

    def _get_api7_and_app(self):
        if not self._is_kompas_running():
            raise RuntimeError("Процесс KOMPAS.exe не найден. Сначала откройте КОМПАС-3D и сборку.")

        api7 = gencache.EnsureModule(API7_GUID, 0, 1, 0)
        errors = []

        for prog_id in ("Kompas.Application.7", "Kompas.Application.5"):
            try:
                raw = win32com.client.GetActiveObject(prog_id)
                if prog_id.endswith("5"):
                    raw = raw.ksGetApplication7()
                app = self._cast_api7(api7, raw, "IApplication")
                return api7, app
            except Exception as e:
                errors.append(f"GetActiveObject({prog_id}): {e}")

        try:
            raw_app = win32com.client.Dispatch("Kompas.Application.7")
            app = self._cast_api7(api7, raw_app, "IApplication")
            if app.Documents.Count == 0 and app.ActiveDocument is None:
                try:
                    app.Quit()
                except Exception:
                    pass
                raise RuntimeError(
                    "КОМПАС-3D и Python запущены с разными правами (Администратор / обычный пользователь), "
                    "поэтому Windows изолировала их друг от друга.\n\n"
                    "Запустите КОМПАС-3D и приложение с одинаковыми правами."
                )
            return api7, app
        except RuntimeError:
            raise
        except Exception as e:
            errors.append(f"Dispatch: {e}")

        raise RuntimeError("Не удалось подключиться к КОМПАС-3D:\n" + "\n".join(errors))

    def _highlight_row_in_3d(self, row: int):
        if self._is_loading or not self.chk_highlight_3d.isChecked():
            return
        if self.active_doc3d is None or self.api7 is None:
            return
        comp = self._comp_at_row(row)
        if comp is None:
            return

        try:
            sel_mng = self._cast_api7(
                self.api7, self.active_doc3d.SelectionManager, "ISelectionManager"
            )
            if sel_mng is None:
                return

            sel_mng.UnselectAll()
            selected_cnt = 0
            for obj in comp.objs:
                raw = getattr(obj, "_dispobj_", obj)
                try:
                    if sel_mng.Select(raw):
                        selected_cnt += 1
                        continue
                except Exception:
                    pass
                try:
                    if sel_mng.Select(obj):
                        selected_cnt += 1
                except Exception:
                    pass

            if selected_cnt > 0:
                self.lbl_status.setText(
                    f"Выделено в 3D: {comp.orig_name} (элементов: {selected_cnt})"
                )
        except Exception:
            pass

    def _get_system_property(self, api7, app, doc, prop_name: str):
        try:
            prop_mng = self._cast_api7(api7, app, "IPropertyMng")
            doc_disp = getattr(doc, "_dispobj_", doc)
            for d_arg in (doc_disp, None, pythoncom.Empty):
                try:
                    raw_p = prop_mng.GetProperty(d_arg, prop_name)
                    p = self._cast_api7(api7, raw_p, "IProperty")
                    if p is not None:
                        return p
                except Exception:
                    pass
        except Exception:
            pass
        return None

    def _get_format_property(self, api7, app, doc, log_result: bool = False):
        """Ищет свойство формата для графы спецификации (штатно: 'Форматы листов документа')."""
        for prop_name in ("Форматы листов документа", "Формат", "Формат чертежа"):
            prop = self._get_system_property(api7, app, doc, prop_name)
            if prop is not None:
                if log_result:
                    self._log(f"FORMAT PROP RESOLVED: '{prop_name}'")
                return prop

        # Резервный поиск по всем свойствам документа, если имя локализовано иначе
        try:
            prop_mng = self._cast_api7(api7, app, "IPropertyMng")
            doc_disp = getattr(doc, "_dispobj_", doc)
            for d_arg in (doc_disp, None, pythoncom.Empty):
                try:
                    raw_props = prop_mng.GetProperties(d_arg)
                except Exception:
                    continue
                if not raw_props:
                    continue
                props_iter = raw_props if isinstance(raw_props, (tuple, list)) else (raw_props,)
                for raw_p in props_iter:
                    try:
                        p = self._cast_api7(api7, raw_p, "IProperty")
                        p_name = (getattr(p, "Name", "") or "").strip()
                        if "формат" in p_name.lower():
                            if log_result:
                                self._log(f"FORMAT PROP RESOLVED (scan): '{p_name}'")
                            return p
                    except Exception:
                        continue
        except Exception:
            pass

        if log_result:
            self._log(f"WARN: format property not found in {getattr(doc, 'Name', '')}")
        return None

    def _read_property_str(self, api7, obj, prop) -> str:
        """Безопасно считывает строковое значение свойства через IPropertyKeeper."""
        if prop is None or obj is None:
            return ""
        try:
            pk = self._cast_api7(api7, obj, "IPropertyKeeper")
            raw_prop = getattr(prop, "_dispobj_", prop)
            for p_arg in (prop, raw_prop):
                for call_args in (
                    (p_arg, "", True, True),
                    (p_arg, "", True, False),
                    (p_arg, True, True),
                ):
                    try:
                        res = pk.GetPropertyValue(*call_args)
                    except Exception:
                        continue
                    if isinstance(res, tuple):
                        if len(res) == 3:
                            ok, val, _ = res
                            if ok is False:
                                return ""
                            return "" if (val is None or isinstance(val, bool)) else str(val).strip()
                        if len(res) >= 1:
                            val = res[0]
                            return "" if (val is None or isinstance(val, bool)) else str(val).strip()
                    elif res is not None and not isinstance(res, bool):
                        return str(res).strip()
        except Exception:
            pass
        return ""

    def _write_property_str(self, api7, obj, prop, value: str, from_source: bool = False) -> bool:
        """Записывает строковое значение свойства через IPropertyKeeper."""
        if prop is None or obj is None:
            return False
        try:
            pk = self._cast_api7(api7, obj, "IPropertyKeeper")
            raw_prop = getattr(prop, "_dispobj_", prop)
            for p_arg in (prop, raw_prop):
                try:
                    res = pk.SetPropertyValue(p_arg, value, from_source)
                    if res is not False:
                        return True
                except Exception:
                    continue
        except Exception:
            pass
        return False

    def _restore_from_source(self, api7, obj, prop, value: str):
        if prop is None:
            return
        try:
            pk = self._cast_api7(api7, obj, "IPropertyKeeper")
            raw_prop = getattr(prop, "_dispobj_", prop)
            for p_arg in (prop, raw_prop):
                try:
                    pk.SetPropertyValue(p_arg, value, True)
                    return
                except Exception:
                    continue
        except Exception:
            pass

    def _find_open_doc(self, app, target_path: str):
        target_norm = norm_path(target_path)
        if not target_norm:
            return None
        try:
            docs = app.Documents
            for i in range(docs.Count):
                try:
                    d = docs.Item(i)
                except Exception:
                    d = docs[i]
                if norm_path(getattr(d, "PathName", "") or "") == target_norm:
                    return d
        except Exception:
            pass
        return None

    def _verify_obj_props(
        self,
        api7,
        obj,
        expected_name: str,
        expected_marking: str,
        expected_format: str,
        name_changed: bool,
        marking_changed: bool,
        format_changed: bool,
        prop_format=None,
    ) -> tuple[bool, str]:
        """Повторно читает Name, Marking и Формат после Update/Save и сверяет с ожидаемыми."""
        try:
            actual_name = (getattr(obj, "Name", "") or "").strip()
            actual_marking = (getattr(obj, "Marking", "") or "").strip()
            mismatches = []
            if name_changed and actual_name != expected_name:
                mismatches.append(f"Наименование: получено «{actual_name}» вместо «{expected_name}»")
            if marking_changed and actual_marking != expected_marking:
                mismatches.append(
                    f"Обозначение: получено «{actual_marking}» вместо «{expected_marking}»"
                )
            if format_changed:
                if prop_format is None:
                    mismatches.append("Формат: свойство формата не найдено в документе")
                else:
                    actual_fmt = self._read_property_str(api7, obj, prop_format)
                    if actual_fmt != expected_format:
                        mismatches.append(
                            f"Формат: получено «{actual_fmt}» вместо «{expected_format}»"
                        )
            if mismatches:
                return False, "; ".join(mismatches)
            return True, ""
        except Exception as e:
            return False, f"не удалось перечитать реквизиты: {e}"

    def _write_to_external_file(
        self,
        api7,
        app,
        fpath: str,
        new_name: str,
        new_marking: str,
        new_format: str,
        name_changed: bool,
        marking_changed: bool,
        format_changed: bool,
        fallback_prop_format=None,
    ) -> tuple[str, str]:
        if not fpath or not os.path.exists(fpath):
            return "error", f"файл не найден на диске: {fpath}"

        if not os.access(fpath, os.W_OK):
            return "error", f"файл «{os.path.basename(fpath)}» защищён от записи (Только для чтения)"

        t_total = time.perf_counter()
        t_open = t_upd = t_save = t_ver = t_close = 0.0
        sub_doc = self._find_open_doc(app, fpath)
        opened_by_us = False
        base_name = os.path.basename(fpath)
        result: tuple[str, str] = ("error", "неизвестная ошибка")

        try:
            if sub_doc is None:
                t0 = time.perf_counter()
                sub_doc = app.Documents.Open(fpath, False, False)
                t_open = time.perf_counter() - t0
                if sub_doc is None:
                    result = ("locked", f"КОМПАС-3D не открыл файл «{base_name}»")
                    return result
                opened_by_us = True

            if getattr(sub_doc, "ReadOnly", False):
                result = ("locked", f"файл «{base_name}» открыт только для чтения")
                return result

            sub_doc3d = self._cast_api7(api7, sub_doc, "IKompasDocument3D")
            sub_top = sub_doc3d.TopPart

            sub_prop_format = None
            if format_changed:
                sub_prop_format = (
                    self._get_format_property(api7, app, sub_doc)
                    or fallback_prop_format
                )
                if sub_prop_format is None:
                    result = ("error", f"в файле «{base_name}» не найдено свойство формата")
                    return result

            t0 = time.perf_counter()
            if name_changed:
                sub_top.Name = new_name
            if marking_changed:
                sub_top.Marking = new_marking
            if format_changed:
                self._write_property_str(api7, sub_top, sub_prop_format, new_format, from_source=False)
            sub_top.Update()
            t_upd = time.perf_counter() - t0

            mtime_before = os.path.getmtime(fpath)
            t0 = time.perf_counter()
            save_res = sub_doc.Save()
            t_save = time.perf_counter() - t0
            mtime_after = os.path.getmtime(fpath)
            is_changed = getattr(sub_doc, "Changed", None)

            saved_ok = (save_res is True) or (mtime_after > mtime_before) or (is_changed is False)
            if not saved_ok:
                result = ("locked", f"не удалось сохранить файл «{base_name}»")
                return result

            t0 = time.perf_counter()
            ver_ok, ver_msg = self._verify_obj_props(
                api7,
                sub_top,
                new_name,
                new_marking,
                new_format,
                name_changed,
                marking_changed,
                format_changed,
                prop_format=sub_prop_format,
            )
            t_ver = time.perf_counter() - t0
            if not ver_ok:
                result = ("error", f"сбой проверки после сохранения «{base_name}»: {ver_msg}")
                return result

            result = ("ok", "")
            return result
        except pythoncom.com_error as ce:
            result = ("error", f"COM-ошибка записи в «{base_name}»: {ce}")
            return result
        except Exception as e:
            result = ("error", f"ошибка записи в «{base_name}»: {e}")
            return result
        finally:
            if opened_by_us and sub_doc is not None:
                t0 = time.perf_counter()
                try:
                    sub_doc.Close(0)
                except Exception:
                    pass
                t_close = time.perf_counter() - t0
            dt = time.perf_counter() - t_total
            st_tag = result[0].upper()
            extra = f" | {result[1]}" if result[1] else ""
            self._log(
                f"EXT {st_tag} ({dt:.2f}s) {base_name} "
                f"[open={t_open:.2f}s, upd={t_upd:.2f}s, save={t_save:.2f}s, "
                f"verify={t_ver:.2f}s, close={t_close:.2f}s]{extra}"
            )

    def _batch_update_locked_files(
        self,
        api7,
        app,
        top_doc,
        prop_name,
        prop_marking,
        prop_format,
        pending_jobs: dict,
        progress: ApplyProgressDialog,
    ) -> tuple[int, list[str], dict[str, str], bool, bool]:
        root_path = self.root_file_path
        if not root_path or not os.path.exists(root_path):
            return (
                0,
                ["Головная сборка ещё не сохранена на диск — сохраните её вручную (Ctrl+S) и повторите."],
                {},
                False,
                False,
            )

        total_jobs = len(pending_jobs)
        progress.reset_range(total_jobs + 2, allow_cancel=True)
        progress.update_step(0, "Подготовка и закрытие головной сборки...", os.path.basename(root_path))

        t0 = time.perf_counter()
        for job in pending_jobs.values():
            for obj in job.get("objs", []):
                try:
                    if job["name_changed"]:
                        self._restore_from_source(api7, obj, prop_name, job["new_name"])
                    if job["marking_changed"]:
                        self._restore_from_source(api7, obj, prop_marking, job["new_marking"])
                    if job["format_changed"]:
                        self._restore_from_source(api7, obj, prop_format, job["new_format"])
                    obj.Update()
                except Exception:
                    pass
        t_restore = time.perf_counter() - t0

        t0 = time.perf_counter()
        try:
            top_doc.Save()
            t_root_save = time.perf_counter() - t0
            t1 = time.perf_counter()
            top_doc.Close(0)
            t_root_close = time.perf_counter() - t1
            self._log(
                f"BATCH ROOT CLOSED [restore_links={t_restore:.2f}s, "
                f"save={t_root_save:.2f}s, close={t_root_close:.2f}s]"
            )
        except Exception as e:
            self._log(f"ERROR closing root assembly: {e}")
            return 0, [f"Не удалось временно закрыть головную сборку: {e}"], {}, False, False

        saved_files = 0
        errors = []
        applied_names: dict[str, str] = {}
        canceled = False
        reopened_ok = False

        try:
            for idx, job in enumerate(pending_jobs.values(), start=1):
                if progress.was_canceled():
                    canceled = True
                    self._log(f"CANCELED during batch external write at {idx}/{total_jobs}")
                    break

                fpath = job["path"]
                progress.update_step(
                    idx,
                    f"Запись внешних файлов: {idx} из {total_jobs}",
                    os.path.basename(fpath),
                )
                status, msg = self._write_to_external_file(
                    api7,
                    app,
                    fpath,
                    job["new_name"],
                    job["new_marking"],
                    job["new_format"],
                    job["name_changed"],
                    job["marking_changed"],
                    job["format_changed"],
                    fallback_prop_format=prop_format,
                )
                if status == "ok":
                    saved_files += 1
                    if job["name_changed"] and job["new_marking"]:
                        applied_names[job["new_marking"]] = job["new_name"]
                else:
                    errors.append(f"{os.path.basename(fpath)}: {msg}")
        finally:
            progress.update_step(
                total_jobs + 1,
                "Повторное открытие головной сборки...",
                os.path.basename(root_path),
            )
            t0 = time.perf_counter()
            try:
                reopened = app.Documents.Open(root_path, True, False)
                t_reopen = time.perf_counter() - t0
                if reopened is not None and norm_path(getattr(reopened, "PathName", "") or "") == norm_path(root_path):
                    reopened_ok = True
                    reopened_3d = self._cast_api7(api7, reopened, "IKompasDocument3D")
                    t1 = time.perf_counter()
                    try:
                        reopened_3d.TopPart.Update()
                        reopened_3d.RebuildDocument()
                    except Exception as re_err:
                        self._log(f"WARN rebuild after reopen: {re_err}")
                    t_rebuild = time.perf_counter() - t1
                    self._log(
                        f"BATCH ROOT REOPENED [open={t_reopen:.2f}s, rebuild={t_rebuild:.2f}s]"
                    )
                else:
                    self._log(f"ERROR reopening root assembly: unexpected doc returned ({t_reopen:.2f}s)")
                    errors.append(
                        f"КОМПАС-3D не смог повторно открыть головную сборку «{os.path.basename(root_path)}»."
                    )
            except Exception as e:
                self._log(f"ERROR reopening root assembly: {e}")
                errors.append(f"Не удалось заново открыть головную сборку: {e}")

        progress.update_step(total_jobs + 2, "Завершение...", "")
        return saved_files, errors, applied_names, canceled, reopened_ok

    def _extract_solid_bodies(self, api7, part):
        solids = []
        try:
            feature = self._cast_api7(api7, part, "IFeature7")
            raw_bodies = feature.ResultBodies
            if raw_bodies is None:
                return solids

            bodies = raw_bodies if isinstance(raw_bodies, (tuple, list)) else (raw_bodies,)
            for raw_body in bodies:
                body = self._cast_api7(api7, raw_body, "IBody7")
                is_solid = getattr(body, "IsSolid", None)
                if is_solid is False:
                    continue
                name = (body.Name or "").strip()
                if is_solid is None and name.lower().startswith("поверхность"):
                    continue
                solids.append(body)
        except Exception:
            pass
        return solids

    def _collect_bodies(
        self, api7, part, level, owner_file, parent_idx, prop_format
    ) -> list[ComponentModel]:
        grouped: dict[tuple[str, str, str], ComponentModel] = {}
        for body in self._extract_solid_bodies(api7, part):
            orig_name = (body.Name or "").strip()
            orig_marking = (getattr(body, "Marking", "") or "").strip()
            orig_format = self._read_property_str(api7, body, prop_format)
            key = (orig_name, orig_marking, orig_format)

            if key not in grouped:
                grouped[key] = ComponentModel(
                    orig_num=0,
                    kind="body",
                    level=level,
                    parent_idx=parent_idx,
                    orig_name=orig_name,
                    orig_marking=orig_marking,
                    orig_format=orig_format,
                    cur_name=orig_name,
                    cur_marking=orig_marking,
                    cur_format=orig_format,
                    is_subassembly=False,
                    is_local=True,
                    is_standard=False,
                    owner_file=owner_file,
                    objs=[],
                )
            grouped[key].objs.append(body)
        return list(grouped.values())

    def _collect_items(
        self,
        api7,
        parent_part,
        out_list: list[ComponentModel],
        level: int = 0,
        current_file: str = "",
        parent_idx: int | None = None,
        prop_format=None,
    ):
        out_list.extend(
            self._collect_bodies(api7, parent_part, level, current_file, parent_idx, prop_format)
        )

        parts = parent_part.Parts
        if not parts:
            return

        subasm_map: dict[tuple, ComponentModel] = {}
        details_map: dict[tuple, ComponentModel] = {}

        for i in range(parts.Count):
            part = parts.Part(i)
            is_standard = bool(getattr(part, "Standard", False))
            is_subasm = not bool(part.Detail)
            is_local = bool(getattr(part, "IsLocal", False))
            part_file = (getattr(part, "FileName", "") or "").strip()

            if is_local or not part_file:
                target_file = current_file
                effective_local = True
            else:
                target_file = part_file
                effective_local = False

            orig_name = (part.Name or "").strip()
            orig_marking = (getattr(part, "Marking", "") or "").strip()
            orig_format = "" if is_standard else self._read_property_str(api7, part, prop_format)

            if is_subasm:
                if not effective_local:
                    key = (orig_name, orig_marking, orig_format, norm_path(target_file), is_standard)
                    if key in subasm_map:
                        subasm_map[key].objs.append(part)
                        continue

                subasm_idx = len(out_list)
                entry = ComponentModel(
                    orig_num=0,
                    kind="part",
                    level=level,
                    parent_idx=parent_idx,
                    orig_name=orig_name,
                    orig_marking=orig_marking,
                    orig_format=orig_format,
                    cur_name=orig_name,
                    cur_marking=orig_marking,
                    cur_format=orig_format,
                    is_subassembly=True,
                    is_local=effective_local,
                    is_standard=is_standard,
                    owner_file=target_file,
                    objs=[part],
                )
                if not effective_local:
                    subasm_map[key] = entry

                out_list.append(entry)
                if not is_standard:
                    before_children = len(out_list)
                    self._collect_items(
                        api7,
                        part,
                        out_list,
                        level + 1,
                        target_file,
                        parent_idx=subasm_idx,
                        prop_format=prop_format,
                    )
                    if len(out_list) > before_children:
                        entry.has_children = True
            else:
                key = (orig_name, orig_marking, orig_format, norm_path(target_file), is_standard)
                if key not in details_map:
                    entry = ComponentModel(
                        orig_num=0,
                        kind="part",
                        level=level,
                        parent_idx=parent_idx,
                        orig_name=orig_name,
                        orig_marking=orig_marking,
                        orig_format=orig_format,
                        cur_name=orig_name,
                        cur_marking=orig_marking,
                        cur_format=orig_format,
                        is_subassembly=False,
                        is_local=effective_local,
                        is_standard=is_standard,
                        owner_file=target_file,
                        objs=[],
                    )
                    details_map[key] = entry
                    out_list.append(entry)
                details_map[key].objs.append(part)

    def _sync_tree_item_meta(self, row: int):
        comp = self._comp_at_row(row)
        tree_cell = self.table.item(row, 2)
        if comp is not None and tree_cell is not None:
            tree_cell.setData(
                Qt.UserRole,
                {
                    "level": comp.level,
                    "is_subassembly": comp.is_subassembly,
                    "has_children": comp.has_children,
                    "expanded": comp.expanded,
                    "orig_name": comp.orig_name,
                },
            )

    def _update_rows_visibility(self):
        search_text = self.edit_search.text().strip().lower()
        only_unfinished = self.chk_only_unfinished.isChecked()
        only_conflicts = self.btn_conflicts.isChecked()
        hide_std = self.chk_hide_standard.isChecked()
        filter_active = bool(search_text) or only_unfinished or only_conflicts

        visible_count = 0
        non_std_total = 0

        for row in range(self.table.rowCount()):
            comp = self._comp_at_row(row)
            if comp is None:
                continue

            if not (hide_std and comp.is_standard):
                non_std_total += 1

            if hide_std and comp.is_standard:
                hidden = True
            elif filter_active:
                cur_marking = comp.cur_marking.strip()
                cur_name = comp.cur_name.strip()
                cur_format = comp.cur_format.strip()
                file_base = os.path.basename(comp.owner_file) if comp.owner_file else ""

                matches_search = True
                if search_text:
                    haystack = " ".join((
                        comp.orig_name,
                        cur_name,
                        comp.orig_marking,
                        cur_marking,
                        comp.orig_format,
                        cur_format,
                        file_base,
                    )).lower()
                    matches_search = search_text in haystack

                matches_unfinished = True
                if only_unfinished:
                    matches_unfinished = (not cur_marking) or is_template_name(cur_name)

                matches_conflicts = True
                if only_conflicts:
                    matches_conflicts = cur_marking in self.marking_conflicts

                hidden = not (matches_search and matches_unfinished and matches_conflicts)
            else:
                hidden = False
                p_idx = comp.parent_idx
                while p_idx is not None:
                    parent = self.components[p_idx]
                    if (hide_std and parent.is_standard) or not parent.expanded:
                        hidden = True
                        break
                    p_idx = parent.parent_idx

            self.table.setRowHidden(row, hidden)
            if not hidden:
                visible_count += 1

        if filter_active and self.components:
            self.lbl_filter_count.setText(f"• Показано: {visible_count} из {non_std_total}")
        else:
            self.lbl_filter_count.setText("")

    def _set_all_expanded(self, expanded: bool):
        if not self.components:
            return
        self._is_loading = True
        for row in range(self.table.rowCount()):
            comp = self._comp_at_row(row)
            if comp is not None and comp.is_subassembly and comp.has_children:
                comp.expanded = expanded
                self._sync_tree_item_meta(row)
        self._is_loading = False
        self._update_rows_visibility()
        self.table.viewport().update()

    def _on_cell_clicked(self, row, col):
        self._highlight_row_in_3d(row)

        if col not in (1, 2, 3):
            return
        if (
            self.edit_search.text().strip()
            or self.chk_only_unfinished.isChecked()
            or self.btn_conflicts.isChecked()
        ):
            return
        comp = self._comp_at_row(row)
        if comp is not None and comp.is_subassembly and comp.has_children:
            comp.expanded = not comp.expanded
            self._is_loading = True
            self._sync_tree_item_meta(row)
            self._is_loading = False
            self._update_rows_visibility()
            self.table.viewport().update()

    def _on_current_cell_changed(self, current_row, current_col, prev_row, prev_col):
        if current_row != prev_row and current_row >= 0:
            self._highlight_row_in_3d(current_row)

    def load_from_kompas(self):
        t_all = time.perf_counter()
        try:
            api7, app = self._get_api7_and_app()
        except Exception as e:
            self._update_conn_indicator(False)
            QMessageBox.warning(
                self,
                "Не удалось подключиться к открытому КОМПАС-3D",
                str(e),
            )
            return
        t_conn = time.perf_counter() - t_all

        doc = app.ActiveDocument
        if doc is None:
            QMessageBox.warning(
                self,
                "Нет открытого документа",
                "В КОМПАС-3D не открыто ни одного документа.",
            )
            return

        if doc.DocumentType not in (4, 5):
            QMessageBox.warning(
                self,
                "Активный документ — не 3D-модель",
                f"Сейчас открыт документ: {doc.Name} (тип {doc.DocumentType}).\n"
                "Переключитесь на вкладку с 3D-сборкой (.a3d) или деталью (.m3d).",
            )
            return

        new_root_path = (doc.PathName or "").strip()
        switched_doc = (
            norm_path(new_root_path) != norm_path(self.root_file_path)
            or (not new_root_path and doc.Name != self.active_doc_name)
        )

        if switched_doc:
            self.session_edited_names.clear()
            self.session_reverted_markings.clear()
            self.manual_snapshot_add.clear()
            self.snapshot_path = default_snapshot_path(new_root_path)

        previously_expanded = set()
        if not switched_doc:
            for comp in self.components:
                if comp.is_subassembly and comp.expanded:
                    previously_expanded.add((
                        comp.level,
                        comp.orig_name,
                        comp.orig_marking,
                        norm_path(comp.owner_file),
                    ))

        self.api7 = api7
        doc3d = self._cast_api7(api7, doc, "IKompasDocument3D")
        self.active_doc3d = doc3d
        self.root_file_path = new_root_path
        self.active_doc_name = doc.Name
        top_part = doc3d.TopPart

        self.orig_asm_marking = (top_part.Marking or "").strip()
        self.orig_asm_name = (top_part.Name or "").strip()

        self._is_loading = True
        self.edit_asm_marking.setText(self.orig_asm_marking)
        self.edit_asm_name.setText(self.orig_asm_name)
        self.edit_asm_marking.setStyleSheet("")
        self.edit_asm_name.setStyleSheet("")
        self.edit_asm_marking.setEnabled(True)
        self.edit_asm_name.setEnabled(True)
        self.btn_copy_marking.setEnabled(True)
        self._is_loading = False

        prop_format = self._get_format_property(api7, app, doc, log_result=True)

        t0 = time.perf_counter()
        new_components: list[ComponentModel] = []
        self._collect_items(
            api7,
            top_part,
            new_components,
            level=0,
            current_file=self.root_file_path,
            prop_format=prop_format,
        )
        t_collect = time.perf_counter() - t0

        for idx, comp in enumerate(new_components):
            comp.orig_num = idx + 1
            if comp.is_subassembly and comp.has_children:
                key = (
                    comp.level,
                    comp.orig_name,
                    comp.orig_marking,
                    norm_path(comp.owner_file),
                )
                if key in previously_expanded:
                    comp.expanded = True

        self.components = new_components
        self.display_order = list(range(len(self.components)))
        self.sort_col = None
        self.sort_order = Qt.AscendingOrder
        self.table.horizontalHeader().setSortIndicatorShown(False)

        t0 = time.perf_counter()
        self._refresh_snapshot_state()
        self._refresh_marking_conflicts()
        self._populate_table()
        self._update_rows_visibility()
        self._update_modified_counter()
        self._update_conn_indicator(True)
        t_ui = time.perf_counter() - t0

        has_subasms = any(c.is_subassembly and c.has_children for c in self.components)
        self.btn_expand_all.setEnabled(has_subasms)
        self.btn_collapse_all.setEnabled(has_subasms)
        self.btn_apply.setEnabled(True)
        self.btn_save_snapshot.setEnabled(True)
        self.btn_restore_snapshot.setEnabled(True)

        non_std_cnt = sum(1 for c in self.components if not c.is_standard)
        total_objs = sum(len(c.objs) for c in self.components if not c.is_standard)
        self.lbl_doc_name.setText(doc.Name)
        snap_note = f" • Слепок: {len(self.snapshot_items)} поз." if self.snapshot_items else ""
        self.lbl_status.setText(
            f"Загружено позиций: {non_std_cnt} (элементов: {total_objs}){snap_note}"
        )
        self._log(
            f"LOAD ({doc.Name}): items={len(self.components)} (non_std={non_std_cnt}, objs={total_objs}) "
            f"[conn={t_conn:.2f}s, collect={t_collect:.2f}s, ui={t_ui:.2f}s, total={time.perf_counter() - t_all:.2f}s]"
        )

    def _populate_table(self):
        t = THEMES[self.theme_name]
        scroll_val = self.table.verticalScrollBar().value()
        self._is_loading = True
        self.table.clearContents()
        self.table.setRowCount(len(self.display_order))

        readonly_bg = QBrush(QColor(t["readonly_bg"]))
        qty_bg = QBrush(QColor(t["qty_bg"]))
        subasm_bg = QBrush(QColor(t["subasm_bg"]))
        default_bg = QBrush(QColor(t["surface"]))
        default_fg = QBrush(QColor(t["text"]))

        medium_font = QFont()
        medium_font.setWeight(QFont.Weight.DemiBold)

        for row, data_idx in enumerate(self.display_order):
            comp = self.components[data_idx]
            count = len(comp.objs)
            is_subasm = comp.is_subassembly
            file_hint = self._build_cell_tooltip(comp, include_conflict=False)

            chk_item = QTableWidgetItem()
            chk_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            chk_item.setCheckState(Qt.Checked if comp.checked else Qt.Unchecked)
            chk_item.setBackground(subasm_bg if is_subasm else readonly_bg)
            chk_item.setToolTip("Учитывать строку при применении изменений")
            self.table.setItem(row, 0, chk_item)

            num_item = QTableWidgetItem(str(comp.orig_num))
            num_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            num_item.setTextAlignment(Qt.AlignCenter)
            num_item.setBackground(subasm_bg if is_subasm else readonly_bg)
            self.table.setItem(row, 1, num_item)

            tree_item = QTableWidgetItem(comp.orig_name)
            tree_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            tree_item.setBackground(subasm_bg if is_subasm else readonly_bg)
            tree_item.setToolTip(file_hint)
            self.table.setItem(row, 2, tree_item)
            self._sync_tree_item_meta(row)

            qty_item = QTableWidgetItem(str(count))
            qty_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            qty_item.setTextAlignment(Qt.AlignCenter)
            qty_item.setFont(medium_font)
            qty_item.setBackground(subasm_bg if is_subasm else qty_bg)
            self.table.setItem(row, 3, qty_item)

            fmt_item = QTableWidgetItem(comp.cur_format)
            fmt_item.setTextAlignment(Qt.AlignCenter)
            fmt_item.setBackground(default_bg)
            fmt_item.setForeground(default_fg)
            fmt_item.setToolTip(
                "Свойство «Форматы листов документа» для колонки спецификации (например: БЧ, А4, А3, А2)\n"
                + file_hint
            )
            self.table.setItem(row, 4, fmt_item)

            marking_item = QTableWidgetItem(comp.cur_marking)
            marking_item.setBackground(default_bg)
            marking_item.setForeground(default_fg)
            marking_item.setToolTip(self._build_cell_tooltip(comp, include_conflict=True))
            self.table.setItem(row, 5, marking_item)

            edit_name_item = QTableWidgetItem(comp.cur_name)
            edit_name_item.setBackground(default_bg)
            edit_name_item.setForeground(default_fg)
            edit_name_item.setToolTip(file_hint)
            self.table.setItem(row, 6, edit_name_item)

        self._is_loading = False
        self._recolor_table_items()
        self.table.verticalScrollBar().setValue(scroll_val)

    def _on_item_changed(self, item):
        if self._is_loading:
            return

        row = item.row()
        col = item.column()
        comp = self._comp_at_row(row)
        if comp is None:
            return

        if col == 0:
            comp.checked = (item.checkState() == Qt.Checked)
            self._update_modified_counter()
            return

        if col == 4:
            comp.cur_format = item.text()
        elif col == 5:
            comp.cur_marking = item.text()
        elif col == 6:
            comp.cur_name = item.text()
            m = comp.cur_marking.strip()
            if m:
                if comp.is_name_modified:
                    self.session_reverted_markings.discard(m)
                elif m in self.snapshot_items and comp.cur_name.strip() != self.snapshot_items[m]["full_name"]:
                    self.session_reverted_markings.add(m)

        self._refresh_marking_conflicts()
        self._recolor_table_items()
        self._update_modified_counter()

    def apply_to_kompas(self):
        if not self.active_doc3d:
            return

        new_asm_marking = self.edit_asm_marking.text().strip()
        new_asm_name = self.edit_asm_name.text().strip()
        asm_marking_changed = new_asm_marking != self.orig_asm_marking
        asm_name_changed = new_asm_name != self.orig_asm_name and bool(new_asm_name)
        asm_changed = asm_marking_changed or asm_name_changed

        pending_comps: list[tuple[ComponentModel, str, str, str, bool, bool, bool]] = []
        for comp in self.components:
            if not comp.checked:
                continue
            new_format = comp.cur_format.strip()
            new_marking = comp.cur_marking.strip()
            new_name = comp.cur_name.strip()
            format_changed = new_format != comp.orig_format
            name_changed = new_name != comp.orig_name and bool(new_name)
            marking_changed = new_marking != comp.orig_marking
            if name_changed or marking_changed or format_changed:
                pending_comps.append(
                    (comp, new_name, new_marking, new_format, name_changed, marking_changed, format_changed)
                )

        total_steps = (1 if asm_changed else 0) + len(pending_comps)
        if total_steps == 0:
            QMessageBox.information(self, "Нет изменений", "Вы не внесли никаких правок.")
            return

        try:
            api7, app = self._get_api7_and_app()
        except Exception as e:
            self._update_conn_indicator(False)
            QMessageBox.warning(
                self, "Ошибка связи", f"Не удалось подключиться к КОМПАС-3D:\n{e}"
            )
            return

        t_start = time.perf_counter()
        write_to_files = self.chk_write_to_files.isChecked()
        self._log(
            f"--- APPLY START ({self.active_doc_name}), steps={total_steps}, write_to_files={write_to_files} ---"
        )

        # Предварительная проверка конфликтов записи в один внешний файл (.a3d / .m3d)
        ext_targets: dict[str, tuple[str, str, str, str, list[int]]] = {}
        conflicted_ext_files: set[str] = set()
        if write_to_files:
            for (
                comp,
                new_name,
                new_marking,
                new_format,
                name_changed,
                marking_changed,
                format_changed,
            ) in pending_comps:
                is_external = (
                    not comp.is_local
                    and bool(comp.owner_file)
                    and norm_path(comp.owner_file) != norm_path(self.root_file_path)
                )
                if not is_external:
                    continue
                npath = norm_path(comp.owner_file)
                eff_name = new_name if name_changed else comp.orig_name
                eff_marking = new_marking if marking_changed else comp.orig_marking
                eff_format = new_format if format_changed else comp.orig_format
                if npath not in ext_targets:
                    ext_targets[npath] = (eff_name, eff_marking, eff_format, comp.owner_file, [comp.orig_num])
                else:
                    prev_name, prev_marking, prev_format, _, pos_list = ext_targets[npath]
                    pos_list.append(comp.orig_num)
                    if eff_name != prev_name or eff_marking != prev_marking or eff_format != prev_format:
                        conflicted_ext_files.add(npath)

        errors: list[str] = []
        for npath in sorted(conflicted_ext_files):
            _, _, _, fpath, pos_list = ext_targets[npath]
            pos_str = ", ".join(str(p) for p in pos_list[:6])
            msg = (
                f"Конфликт записи в внешний файл «{os.path.basename(fpath)}» (поз. {pos_str}): "
                "заданы разные реквизиты для одного файла — пропущено."
            )
            self._log(f"CONFLICT_EXT_FILE: {msg}")
            errors.append(msg)

        top_doc = app.ActiveDocument
        top_part = self.active_doc3d.TopPart

        prop_name = self._get_system_property(api7, app, top_doc, "Наименование")
        prop_marking = self._get_system_property(api7, app, top_doc, "Обозначение")
        prop_format = self._get_format_property(api7, app, top_doc)

        updated_groups = 0
        updated_objs = 0
        saved_files = 0
        pending_locked: dict[str, dict] = {}
        applied_names: dict[str, str] = {}
        canceled = False
        reopened_attempted = False
        reopened_ok = False
        has_partial_failure = False
        done_steps = 0

        progress = ApplyProgressDialog(self, total_steps, self.styleSheet())
        progress.show()
        QApplication.processEvents()

        try:
            # 1. Главная сборка
            if asm_changed:
                progress.update_step(0, "Обновление головной сборки...", self.active_doc_name)
                t0 = time.perf_counter()
                try:
                    if asm_marking_changed:
                        top_part.Marking = new_asm_marking
                    if asm_name_changed:
                        top_part.Name = new_asm_name
                    top_part.Update()
                    ver_ok, ver_msg = self._verify_obj_props(
                        api7,
                        top_part,
                        new_asm_name,
                        new_asm_marking,
                        "",
                        asm_name_changed,
                        asm_marking_changed,
                        False,
                    )
                    if ver_ok:
                        if asm_marking_changed:
                            self.orig_asm_marking = new_asm_marking
                        if asm_name_changed:
                            self.orig_asm_name = new_asm_name
                        updated_objs += 1
                        self._log(f"MAIN ASM OK ({time.perf_counter() - t0:.2f}s)")
                    else:
                        self._log(f"MAIN ASM VERIFY FAIL: {ver_msg}")
                        errors.append(f"Главная сборка (проверка записи): {ver_msg}")
                except Exception as e:
                    self._log(f"ERROR main assembly: {e}")
                    errors.append(f"Главная сборка: {e}")
                done_steps += 1
                progress.update_step(
                    done_steps, f"Обработано {done_steps} из {total_steps}", self.active_doc_name
                )

            # 2. Позиции из модели
            for (
                comp,
                new_name,
                new_marking,
                new_format,
                name_changed,
                marking_changed,
                format_changed,
            ) in pending_comps:
                if progress.was_canceled():
                    canceled = True
                    self._log(f"CANCELED by user at step {done_steps}/{total_steps}")
                    break

                label_obj = new_marking or comp.orig_name
                file_label = (
                    os.path.basename(comp.owner_file)
                    if (not comp.is_local and comp.owner_file)
                    else "локальный элемент"
                )
                progress.update_step(
                    done_steps,
                    f"Применение: {done_steps + 1} из {total_steps}",
                    f"{label_obj} ({file_label})",
                )

                is_external_file = (
                    not comp.is_local
                    and bool(comp.owner_file)
                    and norm_path(comp.owner_file) != norm_path(self.root_file_path)
                )

                if write_to_files and is_external_file:
                    npath = norm_path(comp.owner_file)
                    if npath in conflicted_ext_files:
                        done_steps += 1
                        progress.update_step(
                            done_steps,
                            f"Пропущено (конфликт файла): {done_steps} из {total_steps}",
                            file_label,
                        )
                        continue

                    status, err = self._write_to_external_file(
                        api7,
                        app,
                        comp.owner_file,
                        new_name,
                        new_marking,
                        new_format,
                        name_changed,
                        marking_changed,
                        format_changed,
                        fallback_prop_format=prop_format,
                    )

                    if status == "ok":
                        saved_files += 1
                        for obj in comp.objs:
                            try:
                                if name_changed:
                                    self._restore_from_source(api7, obj, prop_name, new_name)
                                if marking_changed:
                                    self._restore_from_source(api7, obj, prop_marking, new_marking)
                                if format_changed:
                                    self._restore_from_source(api7, obj, prop_format, new_format)
                                obj.Update()
                            except Exception:
                                pass
                        if name_changed:
                            comp.orig_name = new_name
                            comp.cur_name = new_name
                        if marking_changed:
                            comp.orig_marking = new_marking
                            comp.cur_marking = new_marking
                        if format_changed:
                            comp.orig_format = new_format
                            comp.cur_format = new_format
                        updated_groups += 1
                        updated_objs += len(comp.objs)
                        if name_changed and new_marking:
                            applied_names[new_marking] = new_name
                    elif status == "locked":
                        if npath not in pending_locked:
                            pending_locked[npath] = {
                                "path": comp.owner_file,
                                "new_name": new_name,
                                "new_marking": new_marking,
                                "new_format": new_format,
                                "name_changed": name_changed,
                                "marking_changed": marking_changed,
                                "format_changed": format_changed,
                                "objs": list(comp.objs),
                            }
                        else:
                            pending_locked[npath]["objs"].extend(comp.objs)
                    else:
                        errors.append(f"Поз. {comp.orig_num} ({comp.orig_name}): {err}")
                else:
                    # Локальная группа: проверяем и учитываем результат по каждому экземпляру
                    t_loc = time.perf_counter()
                    ok_cnt = 0
                    err_cnt = 0
                    ver_fail_cnt = 0
                    first_err = ""

                    for obj in comp.objs:
                        try:
                            if name_changed:
                                obj.Name = new_name
                            if marking_changed:
                                obj.Marking = new_marking
                            if format_changed:
                                if prop_format is None:
                                    raise RuntimeError("свойство формата не найдено в документе")
                                self._write_property_str(
                                    api7, obj, prop_format, new_format, from_source=False
                                )
                            obj.Update()
                            ver_ok, ver_msg = self._verify_obj_props(
                                api7,
                                obj,
                                new_name,
                                new_marking,
                                new_format,
                                name_changed,
                                marking_changed,
                                format_changed,
                                prop_format=prop_format,
                            )
                            if ver_ok:
                                ok_cnt += 1
                            else:
                                ver_fail_cnt += 1
                                if not first_err:
                                    first_err = f"проверка не пройдена ({ver_msg})"
                        except Exception as e:
                            err_cnt += 1
                            if not first_err:
                                first_err = str(e)

                    dt_loc = time.perf_counter() - t_loc
                    total_in_group = len(comp.objs)

                    if ok_cnt == total_in_group:
                        if name_changed:
                            comp.orig_name = new_name
                            comp.cur_name = new_name
                        if marking_changed:
                            comp.orig_marking = new_marking
                            comp.cur_marking = new_marking
                        if format_changed:
                            comp.orig_format = new_format
                            comp.cur_format = new_format
                        updated_groups += 1
                        updated_objs += ok_cnt
                        if name_changed and new_marking:
                            applied_names[new_marking] = new_name
                        self._log(
                            f"LOCAL OK ({dt_loc:.2f}s) pos={comp.orig_num} objs={ok_cnt} [{label_obj}]"
                        )
                    elif ok_cnt > 0:
                        has_partial_failure = True
                        updated_objs += ok_cnt
                        msg = (
                            f"Поз. {comp.orig_num} ({comp.orig_name}): частичное обновление — "
                            f"записано {ok_cnt} из {total_in_group}, ошибок: {err_cnt}, "
                            f"сбоев проверки: {ver_fail_cnt} ({first_err})"
                        )
                        self._log(f"LOCAL PARTIAL ({dt_loc:.2f}s): {msg}")
                        errors.append(msg)
                    else:
                        msg = (
                            f"Поз. {comp.orig_num} ({comp.orig_name}): "
                            f"ошибок: {err_cnt}, сбоев проверки: {ver_fail_cnt} ({first_err})"
                        )
                        self._log(f"LOCAL FAIL ({dt_loc:.2f}s): {msg}")
                        errors.append(msg)

                done_steps += 1
                progress.update_step(
                    done_steps,
                    f"Применение: {done_steps} из {total_steps}",
                    f"{label_obj} ({file_label})",
                )

            if updated_objs > 0:
                progress.update_step(
                    done_steps,
                    "Обновление головной сборки в КОМПАС-3D...",
                    self.active_doc_name,
                )
                t0 = time.perf_counter()
                try:
                    if top_doc is not None:
                        top_doc.Active = True
                    top_part.Update()
                    t_top_upd = time.perf_counter() - t0
                    t_top_reb = 0.0
                    if not pending_locked or canceled:
                        t1 = time.perf_counter()
                        self.active_doc3d.RebuildDocument()
                        t_top_reb = time.perf_counter() - t1
                    self._log(
                        f"TOP ASSEMBLY REFRESH [update={t_top_upd:.2f}s, rebuild={t_top_reb:.2f}s]"
                    )
                except Exception as e:
                    self._log(f"WARN top_part update/rebuild: {e}")

            # 3. Пакетное сохранение заблокированных внешних файлов
            if pending_locked and not canceled:
                progress.hide()
                files_preview = "\n".join(
                    f" • {os.path.basename(j['path'])}"
                    for j in list(pending_locked.values())[:8]
                )
                if len(pending_locked) > 8:
                    files_preview += f"\n • ... и ещё {len(pending_locked) - 8}"

                reply = QMessageBox.question(
                    self,
                    "Требуется временное закрытие головной сборки",
                    "КОМПАС-3D блокирует сохранение внешних файлов, пока открыта головная сборка:\n\n"
                    f"{files_preview}\n\n"
                    "Сохранить и временно закрыть головную сборку, записать изменения "
                    "в эти файлы и открыть её обратно?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.Yes,
                )

                if reply == QMessageBox.Yes:
                    progress.show()
                    QApplication.processEvents()
                    reopened_attempted = True
                    batch_saved, batch_errors, batch_names, batch_canceled, reopened_ok = (
                        self._batch_update_locked_files(
                            api7,
                            app,
                            top_doc,
                            prop_name,
                            prop_marking,
                            prop_format,
                            pending_locked,
                            progress,
                        )
                    )
                    saved_files += batch_saved
                    updated_groups += batch_saved
                    errors.extend(batch_errors)
                    applied_names.update(batch_names)
                    if batch_canceled:
                        canceled = True
                else:
                    for j in pending_locked.values():
                        errors.append(
                            f"{os.path.basename(j['path'])}: пропущено (головная сборка не закрывалась)"
                        )

            for m, n_val in applied_names.items():
                self.session_edited_names[m] = n_val
                self.session_reverted_markings.discard(m)

            # 4. Синхронизация интерфейса с проверкой успешности повторного открытия сборки
            if reopened_attempted:
                if reopened_ok:
                    progress.update_step(
                        progress.bar.maximum(),
                        "Обновление дерева сборки из КОМПАС-3D...",
                        self.active_doc_name,
                    )
                    self.load_from_kompas()
                else:
                    self.active_doc3d = None
                    self._update_conn_indicator(False)
                    self.lbl_status.setText(
                        "Головная сборка не открылась автоматически — откройте её в КОМПАС-3D и нажмите «Загрузить»."
                    )
            else:
                self._refresh_marking_conflicts()
                self._populate_table()
                self._update_rows_visibility()
                self._on_asm_field_changed()
                self._update_modified_counter()
        finally:
            progress.finish_and_close()

        elapsed = time.perf_counter() - t_start
        self._log(
            f"--- APPLY END ({elapsed:.2f}s): groups={updated_groups}, objs={updated_objs}, "
            f"files={saved_files}, errors={len(errors)}, canceled={canceled}, "
            f"reopened_ok={reopened_ok} ---"
        )

        partial_note = (
            "\n\nИз-за частичного сбоя в группе рекомендуется нажать «Загрузить из открытой сборки», "
            "чтобы сверить фактическое состояние в КОМПАС-3D."
            if has_partial_failure
            else ""
        )
        reopen_note = (
            "\n\nГоловная сборка не открылась автоматически — откройте её вручную в КОМПАС-3D "
            "и нажмите «Загрузить»."
            if (reopened_attempted and not reopened_ok)
            else ""
        )

        if canceled:
            QMessageBox.information(
                self,
                "Операция прервана",
                f"Запись остановлена пользователем (за {elapsed:.1f} с).\n\n"
                f"Успело обновиться позиций: {updated_groups} (элементов: {updated_objs})\n"
                f"Сохранено внешних файлов: {saved_files}\n\n"
                "Неприменённые строки остались подсвечены зелёным в таблице."
                f"{reopen_note}",
            )
        elif errors:
            QMessageBox.warning(
                self,
                "Обновлено с ошибками",
                f"Обновлено позиций: {updated_groups} (элементов: {updated_objs})\n"
                f"Сохранено внешних файлов: {saved_files} (за {elapsed:.1f} с)\n\n"
                "Ошибки:\n" + "\n".join(errors[:10])
                + f"{partial_note}{reopen_note}\n\nПодробный лог: {self.log_path}",
            )
        elif updated_objs == 0 and saved_files == 0:
            QMessageBox.information(self, "Нет изменений", "Ни одна позиция не была обновлена.")
        else:
            files_info = (
                f"\nСохранено исходных файлов на диск: {saved_files}."
                if saved_files > 0
                else ""
            )
            snap_hint = (
                "\n\nЧтобы защитить изменённые наименования от сброса библиотекой, "
                "нажмите «Сохранить слепок»."
                if applied_names
                else ""
            )
            QMessageBox.information(
                self,
                "Готово",
                f"Обновлено позиций: {updated_groups} (за {elapsed:.1f} с)."
                f"{files_info}\nЧтобы сохранить головную сборку, нажмите Ctrl+S в КОМПАС-3D."
                f"{snap_hint}",
            )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = KompasRenamerApp()
    window.show()
    sys.exit(app.exec())
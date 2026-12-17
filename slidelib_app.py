"""SlideLib 화면: 라이브러리(SCR-01·02), 덱 빌더(SCR-06), 현황.

실행: pythonw slidelib_app.py          (프로젝트 폴더의 'SlideLib 실행.bat')
      python slidelib_app.py --screenshot <폴더>   화면을 PNG 로 저장하고 종료 (점검용)
"""
import collections
import contextlib
import datetime
import gc
import io
import json
import os
import re
import shutil
import socket
import string
import stat
import sys
import time
import traceback
import zipfile
from pathlib import Path
from urllib.parse import unquote

from PySide6.QtCore import QEvent, QPoint, QPointF, QRect, QRectF, QSize, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QKeySequence, QPainter, QPalette, QPen, QPixmap, QPolygonF, QShortcut
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog, QFormLayout, QFrame,
                               QScrollArea,
                               QHBoxLayout, QHeaderView, QInputDialog, QProgressBar,
                               QLabel, QLayout, QLineEdit, QListWidget, QListWidgetItem, QMainWindow, QMenu, QMessageBox, QPlainTextEdit,
                               QPushButton, QSizePolicy, QSlider, QSpinBox, QSplitter, QStyle, QStyledItemDelegate, QStyleFactory, QTabBar, QTableWidget, QTableWidgetItem, QTabWidget,
                               QToolBar, QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget, QWizard, QWizardPage)

sys.path.insert(0, str(Path(__file__).resolve().parent))
import slidelib  # noqa: E402
import slidelib_build as sb  # noqa: E402
import slidelib_db as sdb  # noqa: E402
import slidelib_ppt as sp  # noqa: E402
import slidelib_similar as sim  # noqa: E402
import slidelib_sync as sy  # noqa: E402
from lxml import etree  # noqa: E402
from slidelib_scan import NS, scan_deck  # noqa: E402
import slidelib_i18n as i18n  # noqa: E402
from slidelib_i18n import tr  # noqa: E402

# 화면의 색은 모두 여기서 정한다: 이름 → (밝은 화면, 어두운 화면). 쓰는 쪽은 C["이름"] 으로 지금 색을 읽는다.
# 새 색이 필요하면 여기에 두 벌을 함께 넣는다 (한쪽만 정하면 다른 화면에서 글씨가 안 보이는 일이 생긴다).
THEMES = {
    # 창과 일반 위젯
    "win": ("#f4f5f7", "#2b2b2b"), "top": ("#ffffff", "#232323"), "base": ("#ffffff", "#333333"), "field": ("#ffffff", "#1f1f1f"),
    "line": ("#d5d9e0", "#1a1a1a"), "line2": ("#b9c0cc", "#5e5e5e"), "rule": ("#e3e6ec", "#434343"), "head": ("#eceef2", "#3c3c3c"),
    "text": ("#1b2330", "#dcdcdc"), "strong": ("#0d1320", "#ffffff"), "muted": ("#5d6778", "#a6a6a6"), "faint": ("#8a94a6", "#868686"),
    "btn": ("#ffffff", "#3f3f3f"), "btn_hover": ("#eef3fb", "#4d4d4d"),
    "accent": ("#1f5fbf", "#2f6fd0"), "accent_off": ("#9db5dc", "#46597a"), "accent_off_text": ("#ffffff", "#b9c3d6"),
    "link": ("#1f5fbf", "#8fbcff"), "link_hover": ("#0b3d91", "#b8d4ff"), "link_off": ("#9db5dc", "#5b6f8c"), "link_off_line": ("#c5d3ea", "#46597a"),
    "sel": ("#d6e5fb", "#3f5878"), "sel_text": ("#0d1320", "#ffffff"),
    "on": ("#d6e5fb", "#c9a227"), "on_line": ("#1f5fbf", "#c9a227"), "on_text": ("#0b3d91", "#1c1c1c"),   # 켜 둔 단추 (어두운 화면에서는 금색)
    "sim": ("#eef3fb", "#38465a"), "sim_line": ("#c5d3ea", "#5b6f8c"), "chip": ("#e6e9ef", "#484848"), "chip_text": ("#3b4658", "#d4d4d4"),
    "danger": ("#c0182b", "#ff8080"), "todo": ("#fff8e1", "#3f3718"), "todo_line": ("#f0d58c", "#6e5d1f"),
    "well": ("#ffffff", "#1f1f1f"), "ph": ("#f3f4f6", "#3a3a3a"), "page_bg": ("#f3f4f6", "#3a3a3a"),
    "rev_here": ("#fff3bf", "#5a4c16"), "target": ("#fde9d9", "#553a22"),
    # 라이브러리 탭의 왼쪽 트리
    "tree": ("#eceef2", "#2f2f2f"), "tree_edge": ("#cfd4dc", "#111111"),
    "tree_head": ("#dfe2e8", "#3a3a3a"), "tree_head_top": ("#f4f5f8", "#4a4a4a"), "tree_head_bottom": ("#c5cad3", "#1c1c1c"),
    "tree_pick": ("#c6dbf8", "#5a5a5a"), "tree_arrow": ("#677184", "#b8b8b8"),
    "tree_text": ("#2a3342", "#c4c4c4"), "tree_head_text": ("#0d1320", "#e0e0e0"), "tree_pick_text": ("#0b2a5e", "#ffffff"),
    "tree_count": ("#7a8496", "#8f8f8f"), "tree_pick_count": ("#34507f", "#e4e4e4"), "tree_dim": ("#98a1b0", "#8f8f8f"),
    # 라이브러리 탭의 가운데 (썸네일 칸)
    "center": ("#d5d9e0", "#4a4a4a"), "center_text": ("#3a4354", "#d0d0d0"), "center_muted": ("#5d6778", "#b4b4b4"),
    "bar": ("#e6e9ee", "#333333"), "bar_line": ("#c5cad3", "#1c1c1c"),
    "cell": ("#eef0f3", "#868686"), "cell_pick": ("#bdd5f7", "#a9a9a9"), "cell_edge": ("#bfc5cf", "#2a2a2a"), "cell_ink": ("#1b2330", "#141414"),
    "cell_num": ("#a9b1be", "#b2b2b2"), "cell_pick_num": ("#6f8fc0", "#c6c6c6"), "thumb_edge": ("#8f98a8", "#1c1c1c"), "cell_empty": ("#d0d5dd", "#5c5c5c"),
    "scroll": ("#dfe2e8", "#2a2a2a"), "scroll_handle": ("#a9b1be", "#6a6a6a"),
}
STATE_THEMES = {   # 상태 글자색과 그 옅은 바탕: (밝은 화면, 어두운 화면)
    "최신": (("#1a7f37", None), ("#6fd08a", None)), "구버전": (("#c2570c", "#fde9d9"), ("#f5a05c", "#553a22")),
    "로컬수정": (("#0b62c4", "#dfeafb"), ("#7db8ff", "#243a55")), "충돌": (("#c0182b", "#fbdcdc"), ("#ff8080", "#552a2a")),
}
C = {k: v[0] for k, v in THEMES.items()}   # 지금 쓰는 색 (set_theme 이 바꾼다)
DARK = False                                # 지금 어두운 화면인가
THEME_FIXED = None                          # 시험이 use_light 로 고정해 두었으면 그 이름 (저장된 설정을 따르지 않는다)
STATE_COLOR = {k: v[0][0] for k, v in STATE_THEMES.items()}
STATE_BG = {k: v[0][1] for k, v in STATE_THEMES.items() if v[0][1]}   # 상태 칸·목록 칸의 옅은 바탕 (글씨색만으로는 눈에 덜 띈다)
STATE_SOLID = {"최신": "#1a7f37", "구버전": "#c2570c", "로컬수정": "#0b62c4", "충돌": "#c0182b"}   # 그림 위의 띠 (흰 글씨를 얹으므로 화면 색과 상관없이 같다)
STATE_TIP = {"로컬수정": tr("덱에서 고친 슬라이드. 다음 [다시 스캔] 때 자동으로 새 Rev 가 되므로 따로 할 일이 없습니다"),
             "충돌": tr("자동으로 정할 수 없는 것: 구버전을 덱에서 고쳤거나, 두 덱이 같은 Rev 를 서로 다르게 고친 것. 현황 탭에서 정합니다")}
SID = Qt.UserRole
BADGE = SID + 6  # 목록 칸의 머리(번호 옆)에 적는 것: (상태 글, 색, 개수 글, 그림에 테두리를 두르는가)
PAGE = SID + 3   # 덱 보기에서 라이브러리에 없는 장(표지·간지·제외·미등록)의 칸: 그 장의 정보 (dict)
PAGE_COLOR = {"rule": "#6b7280", "removed": "#7c3aed", "new": "#0e7490"}   # 등록 규칙으로 뺀 장 / 직접 제외한 내용 / 아직 등록 안 됨


def placeholder(text):
    """아직 그림이 없을 때 대신 보이는 회색 바탕 (썸네일과 같은 640×360)."""
    pm = QPixmap(640, 360)
    pm.fill(QColor(C["ph"]))
    p = QPainter(pm)
    font = p.font()
    font.setPixelSize(30)
    p.setFont(font)
    p.setPen(QColor(C["faint"]))
    p.drawText(pm.rect().adjusted(20, 60, -20, -20), Qt.AlignCenter | Qt.TextWordWrap, text)
    p.end()
    return pm


LIST_THUMB = (384, 216)   # 목록 칸에 그리는 가장 큰 크기 (Main.THUMB 의 '크게'). 목록용 그림은 이보다 크게 들고 있지 않는다


def list_pixmap(pm):
    """목록 칸에 쓸 그림: 가장 크게 보는 크기로 줄인다 (화면 배율만큼은 더 크게).

    썸네일 파일은 640×360 인데 풀어서 들고 있으면 한 장에 0.9MB 다. 수천 장을 그대로 올리면 수 GB 가 된다.
    크게 보기·비교 화면은 그때그때 파일에서 읽으므로 이것과 상관없다.
    """
    if pm.isNull():
        return pm
    ratio = max((s.devicePixelRatio() for s in QApplication.screens()), default=1.0)
    width, height = round(LIST_THUMB[0] * ratio), round(LIST_THUMB[1] * ratio)
    if pm.width() <= width and pm.height() <= height:
        return pm
    return pm.scaled(width, height, Qt.KeepAspectRatio, Qt.SmoothTransformation)




def paint_badge(pm, text, color):
    """그림(QPixmap) 왼쪽 위에 상태 띠를 그리고 같은 색 테두리를 두른다."""
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    edge = max(4, pm.width() // 70)
    p.setPen(QPen(QColor(color), edge))
    p.setBrush(Qt.NoBrush)
    p.drawRect(QRectF(edge / 2, edge / 2, pm.width() - edge, pm.height() - edge))
    font = p.font()
    font.setPixelSize(max(14, pm.height() // 8))
    font.setBold(True)
    p.setFont(font)
    pad = font.pixelSize() // 3
    box = QRectF(edge, edge, p.fontMetrics().horizontalAdvance(text) + pad * 3, font.pixelSize() + pad * 2)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(color))
    p.drawRoundedRect(box, pad, pad)
    p.setPen(QColor("white"))
    p.drawText(box, Qt.AlignCenter, text)
    p.end()
    return pm

STYLE_TEMPLATE = """
QWidget { font-family: 'Malgun Gothic'; font-size: 10pt; }
QMainWindow, QTabWidget::pane { background: $win; }
QListWidget, QTreeWidget, QTableWidget, QPlainTextEdit { background: $base; color: $text; border: 1px solid $line; }
QListWidget::item:selected, QTreeWidget::item:selected { background: $sel; color: $sel_text; }
QTableWidget { gridline-color: $rule; }
QTableWidget::item:selected { background: $accent; color: white; }   /* 바탕을 칠한 줄(교체 대상 등)도 고른 것이 분명히 보이게 */
QPushButton { padding: 5px 12px; border: 1px solid $line2; border-radius: 4px; background: $btn; color: $text; }
QPushButton:hover { background: $btn_hover; }
QPushButton:disabled { color: $faint; }
QPushButton#primary { background: $accent; color: white; border-color: $accent; font-weight: bold; }
QPushButton#primary:disabled { background: $accent_off; border-color: $accent_off; color: $accent_off_text; }
QLineEdit { padding: 5px; border: 1px solid $line2; border-radius: 4px; background: $field; color: $text; }
QLabel#h1 { font-size: 13pt; font-weight: bold; }
QLabel#h2 { font-weight: bold; }
QFrame#top { background: $top; border-bottom: 1px solid $line; }
QFrame#rule { background: $rule; }
QTabBar#maintabs::tab { padding: 8px 18px; border: none; border-bottom: 3px solid transparent; color: $muted; background: transparent; }
QTabBar#maintabs::tab:selected { color: $strong; font-weight: bold; border-bottom: 3px solid $accent; }
QTabBar#maintabs::tab:hover { color: $strong; }
QPushButton#accent { color: $link; border-color: $link; font-weight: bold; }
QPushButton#accent:disabled { color: $link_off; border-color: $link_off_line; }
QPushButton#icon { padding: 5px 9px; }
QPushButton:checked { background: $on; border-color: $on_line; color: $on_text; }
QFrame#simbar { background: $sim; border: 1px solid $sim_line; border-radius: 4px; }
QPushButton#icon::menu-indicator { image: none; width: 0; }
QPushButton#chip { border: none; border-radius: 10px; background: $chip; color: $chip_text; padding: 2px 10px; }
QPushButton#chip:hover { background: $sel; color: $sel_text; }
QPushButton#quiet, QPushButton#danger { border: none; background: transparent; color: $muted; padding: 4px 8px; }
QPushButton#danger { color: $danger; }
QPushButton#quiet:hover, QPushButton#danger:hover { text-decoration: underline; background: transparent; }
QLabel#muted { color: $muted; }
QFrame#todo { background: $todo; border-bottom: 1px solid $todo_line; }
QPushButton#link { border: none; background: transparent; color: $link; padding: 2px 6px; }
QPushButton#link:hover { color: $link_hover; text-decoration: underline; }
QHeaderView::section { background: $head; color: $text; padding: 4px; border: none; border-right: 1px solid $line; }
QLabel#well { background: $well; border: 1px solid $line; color: $muted; }   /* 그림이 놓이는 칸 */
/* 라이브러리 탭의 왼쪽 트리(#lrtree)와 가운데 칸(#lrcenter): 사진 라이브러리처럼 창보다 한 단계 가라앉은 바탕. 줄과 칸은 PanelTree·CellDelegate 가 직접 그린다 */
QTreeWidget#lrtree { background: $tree; border: none; border-right: 1px solid $tree_edge; show-decoration-selected: 0; }
QTreeWidget#lrtree::item:selected { background: transparent; }
QWidget#lrcenter { background: $center; }
QFrame#lrbar { background: $bar; border-top: 1px solid $bar_line; border-bottom: 1px solid $bar_line; }
#lrcenter QLabel { color: $center_text; }
#lrcenter QLabel#muted { color: $center_muted; }
#lrcenter QListWidget { background: $center; border: none; }
#lrcenter QComboBox { background: $btn; color: $text; border: 1px solid $line2; border-radius: 4px; padding: 3px 8px; }
#lrcenter QComboBox QAbstractItemView { background: $base; color: $text; selection-background-color: $sel; selection-color: $sel_text; }
/* 스크롤 막대: 어느 화면에서나 같은 모양 (기본 모양은 일부 목록에서 화면 색을 따르지 않는다) */
QScrollBar:vertical { background: $scroll; width: 12px; margin: 0; }
QScrollBar::handle:vertical { background: $scroll_handle; min-height: 28px; border-radius: 5px; margin: 1px; }
QScrollBar:horizontal { background: $scroll; height: 12px; margin: 0; }
QScrollBar::handle:horizontal { background: $scroll_handle; min-width: 28px; border-radius: 5px; margin: 1px; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: none; }
QStatusBar { background: $top; color: $muted; border-top: 1px solid $line; }
QStatusBar QLabel { color: $muted; }
"""


def style_sheet():
    """지금 색(C)으로 채운 스타일시트."""
    return string.Template(STYLE_TEMPLATE).substitute(C)


def theme_palette():
    """스타일시트가 닿지 않는 곳(대화 창, 메뉴, 입력 칸의 안내 글, 풍선 도움말)이 쓰는 기본 색."""
    pal = QPalette()
    for role, key in ((QPalette.Window, "win"), (QPalette.WindowText, "text"), (QPalette.Base, "base"), (QPalette.AlternateBase, "head"),
                      (QPalette.Text, "text"), (QPalette.Button, "btn"), (QPalette.ButtonText, "text"), (QPalette.ToolTipBase, "top"),
                      (QPalette.ToolTipText, "text"), (QPalette.Highlight, "accent"), (QPalette.PlaceholderText, "faint"), (QPalette.Link, "link")):
        pal.setColor(role, QColor(C[key]))
    pal.setColor(QPalette.HighlightedText, QColor("white"))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(C["faint"]))
    return pal


def set_theme(app, mode="auto"):
    """화면 색을 정한다. mode: "light" / "dark" / "auto"(Windows 의 앱 모드를 따른다). 반환: 어두운 화면인가.

    색 표(C, STATE_COLOR, STATE_BG)를 바꾸고 기본 색과 스타일시트를 다시 건다. 이미 만든 줄·칸에 넣어 둔 색은
    바뀌지 않으므로, 창이 떠 있을 때는 부른 쪽이 목록을 다시 채운다 (Main.retheme).
    """
    global DARK
    try:   # Qt 6.8 부터: 제목 표시줄과 기본 위젯도 같은 모드로 그린다
        scheme = {"light": Qt.ColorScheme.Light, "dark": Qt.ColorScheme.Dark}.get(mode, Qt.ColorScheme.Unknown)
        app.styleHints().setColorScheme(scheme)
        DARK = app.styleHints().colorScheme() == Qt.ColorScheme.Dark
    except AttributeError:
        app.setStyle("Fusion")
        DARK = mode == "dark"
    C.update({k: v[DARK] for k, v in THEMES.items()})
    STATE_COLOR.update({k: v[DARK][0] for k, v in STATE_THEMES.items()})
    STATE_BG.update({k: v[DARK][1] for k, v in STATE_THEMES.items() if v[DARK][1]})
    app.setPalette(theme_palette())
    app.setStyleSheet(style_sheet())
    return DARK


STYLE = style_sheet()   # 밝은 화면의 스타일시트 (시험이 쓴다. 프로그램은 set_theme 으로 건다)


class Task(QThread):
    """시간이 걸리는 작업(스캔, PowerPoint 구동)을 화면이 멈추지 않게 따로 돌린다."""
    done = Signal(object, str)      # (결과, 오류 메시지)
    progress = Signal(str)
    light = False                   # 화면 안내용으로 잠깐 묻기만 하는 작업인가 (다른 작업을 막지 않는다)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn(self), "")
        except SystemExit as e:
            self.done.emit(None, str(e))
        except Exception as e:
            traceback.print_exc()
            self.done.emit(None, f"{type(e).__name__}: {e}")


class PanelTree(QTreeWidget):
    """라이브러리 탭의 왼쪽 트리. 하위 줄을 가진 맨 윗줄(역할·분류·폴더 …)은 접히는 패널의 머리글처럼 띠로 그린다."""

    def is_head(self, index):
        return not index.parent().isValid() and self.model().hasChildren(index)

    def drawRow(self, painter, option, index):
        row = QRect(0, option.rect.top(), self.viewport().width(), option.rect.height())   # 화살표 자리까지 줄 전체
        if self.is_head(index):
            painter.fillRect(row, QColor(C["tree_head"]))
            painter.fillRect(QRect(row.left(), row.top(), row.width(), 1), QColor(C["tree_head_top"]))
            painter.fillRect(QRect(row.left(), row.bottom(), row.width(), 1), QColor(C["tree_head_bottom"]))
        elif self.selectionModel().isSelected(index):
            painter.fillRect(row, QColor(C["tree_pick"]))
        super().drawRow(painter, option, index)

    def drawBranches(self, painter, rect, index):
        if not self.model().hasChildren(index):
            return
        x, y = rect.right() - 9.0, rect.center().y() + 0.5   # 펼침 세모: 접혔으면 ▶, 펼쳤으면 ▼
        tri = ([QPointF(x - 4, y - 2.5), QPointF(x + 4, y - 2.5), QPointF(x, y + 3.5)] if self.isExpanded(index)
               else [QPointF(x - 2.5, y - 4), QPointF(x + 3.5, y), QPointF(x - 2.5, y + 4)])
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(C["tree_arrow"]))
        painter.drawPolygon(QPolygonF(tri))
        painter.restore()


class PanelRow(QStyledItemDelegate):
    """왼쪽 트리의 한 줄: 이름은 왼쪽, 개수("이름  12 (제안 3)"의 뒷부분)는 오른쪽 끝에 옅게."""

    def __init__(self, tree):
        super().__init__(tree)
        self.tree = tree

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        size.setHeight(max(size.height(), option.fontMetrics.height() + (9 if self.tree.is_head(index) else 6)))
        return size

    def paint(self, painter, option, index):
        head, picked = self.tree.is_head(index), bool(option.state & QStyle.State_Selected)
        name, sep, tail = (index.data() or "").rpartition("  ")
        if not sep or not (tail[:1].isdigit() or tail[:1] in "(✎☁"):
            name, tail = index.data() or "", ""
        elif "  " in name and name.rpartition("  ")[2][:1].isdigit():   # "폴더  12  ✎" 처럼 표지가 더 붙은 줄
            name, _, more = name.rpartition("  ")
            tail = f"{more}  {tail}"
        painter.save()
        font = QFont(option.font)
        font.setBold(head)
        painter.setFont(font)
        dim = index.data(Qt.ForegroundRole) is not None   # 프로그램이 흐리게 칠한 줄 (아직 못 읽은 파일 등)
        r = option.rect.adjusted(2, 0, -8, 0)
        if tail:
            painter.setPen(QColor(C["tree_pick_count" if picked else "tree_count"]))
            painter.drawText(r, Qt.AlignRight | Qt.AlignVCenter, tail)
            r.setRight(r.right() - painter.fontMetrics().horizontalAdvance(tail) - 8)
        painter.setPen(QColor(C["tree_pick_text" if picked else "tree_head_text" if head else "tree_dim" if dim else "tree_text"]))
        painter.drawText(r, Qt.AlignLeft | Qt.AlignVCenter, painter.fontMetrics().elidedText(name, Qt.ElideRight, r.width()))
        painter.restore()


class CellDelegate(QStyledItemDelegate):
    """라이브러리 탭 목록의 한 칸: 칸, 왼쪽 위에 옅은 순번, 가운데 그림, 아래에 글. 고른 칸은 눈에 띄는 색.
    상태가 있는 칸(구버전·덱에서 고침·충돌, 라이브러리에 없는 장)은 그림의 띠에 더해 칸 아래에 그 색의 줄을 긋는다."""

    def __init__(self, view):
        super().__init__(view)
        self.view = view

    def sizeHint(self, option, index):
        if self.view.viewMode() == QListWidget.IconMode:
            return self.view.gridSize()
        return QSize(240, self.view.iconSize().height() + 10)

    def paint(self, painter, option, index):
        picked = bool(option.state & QStyle.State_Selected)
        r = option.rect.adjusted(0, 0, -1, -1)
        painter.save()
        painter.fillRect(option.rect, QColor(C["cell_pick" if picked else "cell"]))
        painter.setPen(QColor(C["cell_edge"]))
        painter.drawRect(r)
        mark = index.data(Qt.ForegroundRole)   # 상태 색 (프로그램이 글자색으로 넣어 둔 것)
        if mark is not None:
            painter.fillRect(QRect(r.left() + 1, r.bottom() - 3, r.width() - 1, 3), mark.color())
        icon, size = index.data(Qt.DecorationRole), self.view.iconSize()
        grid = self.view.viewMode() == QListWidget.IconMode
        number = QFont(option.font)
        number.setPixelSize(20 if grid else 15)
        number.setBold(True)
        painter.setFont(number)
        painter.setPen(QColor(C["cell_pick_num" if picked else "cell_num"]))
        if grid:
            painter.drawText(r.adjusted(6, 0, 0, 0), Qt.AlignLeft | Qt.AlignTop, str(index.row() + 1))
            box = QRect(r.left() + (r.width() - size.width()) // 2, r.top() + 24, size.width(), size.height())
            text = QRect(r.left() + 5, box.bottom() + 5, r.width() - 9, r.bottom() - box.bottom() - 9)
            flags = Qt.AlignHCenter | Qt.AlignTop | Qt.TextWordWrap
        else:
            painter.drawText(QRect(r.left(), r.top(), 40, r.height()), Qt.AlignCenter, str(index.row() + 1))
            box = QRect(r.left() + 42, r.top() + (r.height() - size.height()) // 2, size.width(), size.height())
            text = QRect(box.right() + 10, r.top() + 2, r.right() - box.right() - 14, r.height() - 4)
            flags = Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap
        pm = icon.pixmap(size) if isinstance(icon, QIcon) and not icon.isNull() else None
        if pm is not None and not pm.isNull():
            w, h = round(pm.width() / pm.devicePixelRatio()), round(pm.height() / pm.devicePixelRatio())
            at = QRect(box.left() + (box.width() - w) // 2, box.top() + (box.height() - h) // 2, w, h)
            painter.drawPixmap(at.topLeft(), pm)
            painter.setPen(QColor(C["thumb_edge"]))
            painter.drawRect(at.adjusted(-1, -1, 0, 0))
        else:
            at = None
            painter.fillRect(box, QColor(C["cell_empty"]))
        if index.data(BADGE):   # 번호 옆 빈 자리에 상태와 개수를 적는다 (목록 보기에서는 줄의 오른쪽 위)
            if grid:
                start = r.left() + 6 + painter.fontMetrics().horizontalAdvance(str(index.row() + 1)) + 8
                strip = QRect(start, r.top() + 3, box.right() - start, 18)
            else:
                strip = QRect(text.left(), r.top() + 3, text.width() - 2, 18)
            self.paint_badges(painter, strip, at, not grid, picked, *index.data(BADGE))
        painter.setFont(option.font)
        painter.setPen(QColor(C["cell_ink"]))
        painter.setClipRect(text)
        painter.drawText(text, flags, index.data() or "")
        painter.restore()

    @staticmethod
    def paint_badges(painter, strip, at, to_right, picked, left, color, right, frame):
        """칸 머리의 빈 자리(strip)에 적는다: 상태(그 색의 작은 띠)와 개수(글씨만). 최신이 아니면 그림(at)에 그 색 테두리도 두른다.
        to_right: 상태 띠도 오른쪽 끝에 붙인다 (목록 보기)."""
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        if frame and color and at is not None:
            edge = max(2, at.width() // 70)
            painter.setPen(QPen(QColor(color), edge))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(QRectF(at).adjusted(edge / 2, edge / 2, -edge / 2, -edge / 2))
        font = QFont(painter.font())
        font.setPixelSize(12)
        font.setBold(True)
        painter.setFont(font)
        fm = painter.fontMetrics()
        count_w = fm.horizontalAdvance(right) if right else 0
        if right:
            painter.setPen(QColor(C["cell_ink"]))
            painter.drawText(strip, Qt.AlignRight | Qt.AlignVCenter, right)
        if left and color:
            room = strip.width() - count_w - (8 if right else 0)
            if fm.horizontalAdvance(left) > room - 10 and left.startswith(tr("구버전 ") + "R"):
                left = left[len(tr("구버전 ")):]   # 자리가 좁으면 'R01 3개' 만 적는다 (구버전임은 색으로 안다)
            label = fm.elidedText(left, Qt.ElideRight, max(0, room - 10))
            width = fm.horizontalAdvance(label) + 10
            if label and room >= 24:
                x = strip.right() + 1 - count_w - (8 if right else 0) - width if to_right else strip.left()
                chip = QRectF(x, strip.top(), width, strip.height())
                painter.setPen(Qt.NoPen)
                painter.setBrush(QColor(color))
                painter.drawRoundedRect(chip, 4, 4)
                painter.setPen(QColor("white"))
                painter.drawText(chip, Qt.AlignCenter, label)
        painter.restore()


def human_size(n):
    """바이트 → 읽기 쉬운 크기. 상태 줄과 같이 1MB = 10^6 바이트로 센다."""
    return f"{n / 1e9:.1f}GB" if n >= 1e9 else f"{n / 1e6:.1f}MB" if n >= 1e6 else f"{n / 1e3:.0f}KB"


def captured(fn, *args):
    """slidelib 의 명령은 결과를 print 한다. 그 출력을 문자열로 받아 온다."""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        fn(*args)
    return buf.getvalue()


class WrapRow(QLayout):
    """단추를 한 줄로 놓다가, 자리가 모자라면 다음 줄로 넘기는 배치. QHBoxLayout 은 모자라면 칸을 억지로 넓히거나 잘리게 둔다
    (영어는 같은 단추도 글이 길다). 한 줄에 다 들어갈 때의 모습은 QHBoxLayout 과 같다: gap() 자리를 벌리고, stretch 를 준 것은 늘린다."""

    def __init__(self, spacing=6):
        super().__init__()
        self.items, self.grow, self.split = [], None, None   # 들어 있는 것, 남는 자리를 채울 위젯, 벌릴 자리(이 차례의 앞)
        self.setContentsMargins(0, 0, 0, 0)
        self.setSpacing(spacing)

    def addItem(self, item):
        self.items.append(item)
        self.invalidate()

    def add(self, *widgets):
        for w in widgets:
            self.addWidget(w)

    def insertWidget(self, index, widget, stretch=0):
        self.addWidget(widget)
        self.items.insert(index, self.items.pop())
        if stretch:
            self.grow = widget
        self.invalidate()

    def gap(self):
        self.split = len(self.items)

    def count(self):
        return len(self.items)

    def itemAt(self, i):
        return self.items[i] if 0 <= i < len(self.items) else None

    def takeAt(self, i):
        return self.items.pop(i) if 0 <= i < len(self.items) else None

    def expandingDirections(self):
        return Qt.Orientation(0)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self.arrange(QRect(0, 0, width, 0), False)

    def minimumSize(self):
        sizes = [i.minimumSize() for i in self.items if not i.isEmpty()]
        m = self.contentsMargins()
        return QSize(max((s.width() for s in sizes), default=0) + m.left() + m.right(), max((s.height() for s in sizes), default=0) + m.top() + m.bottom())

    def sizeHint(self):
        sizes = [i.sizeHint() for i in self.items if not i.isEmpty()]
        m = self.contentsMargins()
        return QSize(sum(s.width() for s in sizes) + self.spacing() * max(0, len(sizes) - 1) + m.left() + m.right(),
                     max((s.height() for s in sizes), default=0) + m.top() + m.bottom())

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self.arrange(rect, True)

    def arrange(self, rect, place):
        """rect 안에 놓는다 (place=False 면 높이만 잰다). 반환: 쓰는 높이"""
        m, gap = self.contentsMargins(), self.spacing()
        area = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        shown = [(k, i, i.sizeHint()) for k, i in enumerate(self.items) if not i.isEmpty()]
        rows, used = [[]], 0
        for k, item, size in shown:
            if rows[-1] and used + gap + size.width() > area.width():
                rows.append([])
                used = 0
            used += size.width() + (gap if rows[-1] else 0)
            rows[-1].append((k, item, size))
        y = area.y()
        for row in rows:
            height = max((s.height() for *_, s in row), default=0)
            extra = max(0, area.width() - sum(s.width() for *_, s in row) - gap * max(0, len(row) - 1))
            x = area.x()
            for k, item, size in row:
                width = min(size.width(), area.width())
                if self.grow is not None and item.widget() is self.grow:
                    width, extra = width + extra, 0
                elif self.split is not None and k >= self.split and len(rows) == 1 and extra:
                    x, extra = x + extra, 0
                if place:
                    item.setGeometry(QRect(x, y + (height - size.height()) // 2, width, size.height()))
                x += width + gap
            y += height + gap
        return y - gap - area.y() + m.top() + m.bottom() if shown else 0


class ClickLabel(QLabel):
    """누를 수 있는 그림 칸."""
    clicked = Signal()

    def mousePressEvent(self, event):
        self.clicked.emit()


class Thumb(ClickLabel):
    """칸의 너비에 맞춰 16:9 로 커지는 그림 칸. max_height 를 넘지는 않는다."""

    def __init__(self, max_height=420):
        super().__init__()
        self.max_height, self.path, self.note = max_height, None, ""
        self.setAlignment(Qt.AlignCenter)
        self.setObjectName("well")   # 색은 스타일시트의 QLabel#well
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)   # 그림의 크기가 칸을 넓히지 않게
        self.setMinimumWidth(120)
        self.setFixedHeight(120)

    def show_image(self, path, note=""):
        """그림 파일을 보인다. 파일이 없으면 note 를 글로 보인다."""
        self.path, self.note = (path if path and Path(path).exists() else None), note
        self.redraw()

    def redraw(self):
        if self.path:
            self.setPixmap(QPixmap(str(self.path)).scaled(self.width() - 2, self.height() - 2, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        else:
            self.setText(self.note)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        h = max(68, min(self.max_height, round(self.width() * 9 / 16)))
        if h != self.height():
            self.setFixedHeight(h)
        self.redraw()


def fit_rows(t, most):
    """표의 높이를 줄 수에 맞춘다 (빈 자리를 남기지 않게). most 줄보다 많으면 표 안에서 스크롤한다."""
    rows = max(1, min(t.rowCount(), most))
    t.setFixedHeight(t.horizontalHeader().height() + rows * t.verticalHeader().defaultSectionSize() + 4)


def table(headers, widths):
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.verticalHeader().setVisible(False)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setAlternatingRowColors(True)
    for i, w in enumerate(widths):
        if w:
            t.setColumnWidth(i, w)
        else:
            t.horizontalHeader().setSectionResizeMode(i, QHeaderView.Stretch)
    return t


def folder_word(updatable):
    """덱이 든 폴더를 나타내는 말: 교체 대상 폴더인가."""
    return tr("대상") if updatable else "제외" if i18n.LANG == "ko" else tr("읽기 전용")   # '제외' 의 영어는 '빼기'라 여기에 쓸 수 없다


shown_title = sdb.shown_title


def fill(t, rows, state_col=None):
    t.setRowCount(0)
    for row in rows:
        r = t.rowCount()
        t.insertRow(r)
        for c, v in enumerate(row):
            text = sdb.state_label(v) if c == state_col else v   # 상태 칸은 보이는 이름으로 (대장의 값은 그대로)
            item = QTableWidgetItem("" if text is None else str(text))
            if c == state_col and v in STATE_COLOR:
                item.setForeground(QColor(STATE_COLOR[v]))
                item.setToolTip(STATE_TIP.get(v, ""))
                if v in STATE_BG:
                    item.setBackground(QColor(STATE_BG[v]))
            t.setItem(r, c, item)


class Main(QMainWindow):
    AUTO_CHECK = True   # 켤 때 덱이 바뀌었는지 확인한다 (PowerPoint 없이 읽기만). 시험에서는 끈다

    def __init__(self):
        super().__init__()
        self.cfg = sdb.load_config()
        sy.use_rules(self.cfg)   # 업무 규칙(분류, 표지·목차, 덱의 날짜)은 설정 파일에서 읽는다
        self.lib = Path(self.cfg["library_root"])
        self.db = sdb.connect(self.cfg)
        slidelib.recover_moves(self.db, self.lib)   # 지난번에 파일을 옮기다 꺼졌으면 마무리한다
        self.settings_path = self.lib / "_index" / "app_settings.json"
        self.settings = sdb.read_json(self.settings_path)
        self.theme = self.settings.get("theme") if self.settings.get("theme") in ("light", "dark") else "auto"   # 화면 색: ⋯ 메뉴에서 고른다
        if THEME_FIXED is None:
            set_theme(QApplication.instance(), self.theme)
        self.keep_outline = False   # 덱 빌더의 구성안을 적어 두는가 (켜면서 되돌려 놓은 뒤부터)
        self.outline_timer = QTimer(self)
        self.outline_timer.setSingleShot(True)
        self.outline_timer.setInterval(300)
        self.outline_timer.timeout.connect(self.write_outline)
        self.tasks = []
        self.slides, self.texts, self.icons = {}, {}, {}
        self.deck_names, self.deck_stats, self.icon_stamp = {}, [], {}
        self.badges = {}   # (ID, 띠 글, 색, 썸네일 시각) → 상태 띠를 그려 넣은 아이콘
        self.deck_slides, self.deck_info, self.folder_decks, self.folder_sids, self.tree_open = {}, {}, {}, {}, None
        self.deck_day = {}   # 덱 → 덱의 날짜 (폴더 이름의 YY_MMDD, 없으면 파일 수정일)
        self.same_title = set()
        self.disk = collections.Counter()   # 슬라이드 → 라이브러리에서 차지하는 바이트 (원본·이전 Rev·썸네일)
        self.groups, self.fav, self.keywords, self.last_used = {}, set(), collections.Counter(), {}   # 모음, 즐겨찾기, 키워드, 마지막으로 쓰인 날
        self.rendering, self.render_wait = False, []                                # 비교·큰 미리보기용 그림을 만드는 중인가, 기다리는 요청
        self.pages, self.ignored = {}, {}            # 덱 보기의 라이브러리에 없는 장 {덱: [장]}, 직접 제외한 내용 {텍스트 해시: ID}
        self.render_asked, self.render_failed = set(), set()   # 덱 보기용으로 만들어 달라고 한 그림, 만들지 못한 그림 {그림 경로}
        self.grid_deck = None                        # 목록이 지금 보여 주는 덱 (덱 보기일 때)
        sy.prune_previews()
        self.compact, self.wide_geometry = False, None                              # 좁은 창(PowerPoint 옆에 세워 두는 모양)인가
        self.pp_target, self.pp_result, self.pp_checked, self.pp_busy = None, "", 0, False   # PowerPoint 의 넣을 자리, 마지막 결과
        self.untagged_noticed = set()   # 이번에 켠 뒤 '태그 없는 덱'이라고 이미 알린 덱
        self.moving = False             # 라이브러리 폴더를 옮기는 중 (대장을 닫아 두므로 가벼운 작업도 새로 시작하지 않는다)
        self.scanning = False           # 스캔(계획 → 확인 → 등록)이 진행 중. 그동안 스캔을 또 시작하지 않는다
        self.cloud = {}                 # OneDrive 에만 있어 못 읽은 PPT: {전체 경로: 크기} (마지막 확인에서)
        self.cloud_wait, self.cloud_read, self.cloud_since = set(), False, 0.0   # 받게 한 뒤 기다리는 파일, 받은 것을 읽어야 하는가
        # 비슷한 슬라이드 찾기 (slidelib_similar): 색인과 임베딩은 배경에서 준비한다. 대장은 읽기만 하고 벡터는 similar.db 에 따로 둔다
        self.sim_index, self.sim_embedder, self.sim_tasks, self.sim_embedding = None, None, [], False
        self.guess, self.shapes = {}, {}   # 역할 제안 {ID: (역할, 근거)}, 형태 {ID: 표·차트·그림·화면·글·도형} (배경에서 준비된다)
        self.similar = None   # 목록이 지금 보여 주는 것: {"kind": "slide", "sid"} 그 슬라이드와 비슷한 것 / {"kind": "query", "q"} 뜻으로 찾기. 결과는 "ids", "why"
        self.sim_timer = QTimer(self)      # 대장이 바뀐 뒤 잠시 있다가 색인을 다시 만든다
        self.sim_timer.setSingleShot(True)
        self.sim_timer.setInterval(2500)
        self.sim_timer.timeout.connect(self.prepare_similar)
        self.query_timer = QTimer(self)    # 검색어를 다 친 뒤에 뜻으로 찾는다
        self.query_timer.setSingleShot(True)
        self.query_timer.setInterval(350)
        self.query_timer.timeout.connect(self.run_meaning_search)
        self.sim_state = QLabel()          # 상태 줄 오른쪽: 색인·벡터를 준비하는 중임을 알린다
        self.sim_state.setObjectName("muted")
        self.statusBar().addPermanentWidget(self.sim_state)
        self.cloud_timer = QTimer(self)
        self.cloud_timer.setInterval(3000)
        self.cloud_timer.timeout.connect(self.poll_cloud)

        self.setWindowTitle(tr("SlideLib — 슬라이드 라이브러리"))
        area = QApplication.primaryScreen().availableGeometry()
        self.resize(min(1560, area.width() - 40), min(1020, area.height() - 70))   # 오른쪽 상세의 표 두 개가 다 보이는 높이
        # 맨 윗줄: 왼쪽에 탭(화면 바꾸기), 오른쪽에 프로그램 전체의 일. 늘 쓰는 [다시 스캔]만 강조하고, 가끔 쓰는 것은 [⋯] 메뉴에 모은다
        self.tab_bar = QTabBar()
        self.tab_bar.setObjectName("maintabs")
        self.tab_bar.setExpanding(False)
        self.tab_bar.setDrawBase(False)
        self.tab_bar.setUsesScrollButtons(False)   # 탭 셋이 늘 다 보이게
        self.b_scan = QPushButton(tr("⟳ 다시 스캔"))
        self.b_scan.setObjectName("primary")
        self.b_scan.setToolTip(tr("스캔 폴더의 덱을 다시 읽어 새 슬라이드·고친 슬라이드를 등록하고 태그를 적습니다 (F5). 무엇을 할지 먼저 보여 주고 확인을 받습니다."))
        self.b_scan.clicked.connect(lambda: self.rescan())
        self.b_more = QPushButton("⋯")
        self.b_more.setObjectName("icon")
        self.b_more.setToolTip(tr("제외한 슬라이드, 사용처 엑셀, 라이브러리 폴더, 덱이 바뀌었는지 다시 확인"))
        more = QMenu(self.b_more)
        more.addAction(tr("제외한 슬라이드…"), self.open_removed)
        more.addAction(tr("사용처 엑셀 열기"), self.open_where_used)
        more.addAction(tr("라이브러리 폴더 열기"), lambda: os.startfile(self.lib / "slides"))
        more.addSeparator()
        self.act_check = more.addAction(tr("덱이 바뀌었는지 다시 확인"), self.auto_check)
        self.act_check.setToolTip(tr("PowerPoint 없이 읽기만 합니다 (몇 초)"))
        more.aboutToShow.connect(lambda: (self.act_check.setText(
            tr("덱이 바뀌었는지 다시 확인") + (tr(" — 확인하는 중…") if self.checking else tr("  (마지막 확인 {0})").format(self.checked_at) if self.checked_at else "")),
            self.act_check.setEnabled(not self.checking)))
        more.addSeparator()
        lang = more.addMenu("Language · 언어")   # 어느 언어에서든 읽을 수 있게 두 말로 적는다
        self.lang_acts = {}
        for key, label in (("auto", "Windows 설정을 따름 · Follow Windows"), ("ko", "한국어"), ("en", "English")):
            act = lang.addAction(label, lambda key=key: self.apply_language(key))
            act.setCheckable(True)
            act.setChecked(key == i18n.saved_choice())
            self.lang_acts[key] = act
        look = more.addMenu(tr("화면 색"))
        self.theme_acts = {}
        for key, label in (("auto", tr("Windows 설정을 따름")), ("light", tr("밝게")), ("dark", tr("어둡게"))):
            act = look.addAction(label, lambda key=key: self.apply_theme(key))
            act.setCheckable(True)
            act.setChecked(key == self.theme)
            self.theme_acts[key] = act
        QApplication.instance().styleHints().colorSchemeChanged.connect(self.scheme_changed)
        self.b_more.setMenu(more)
        self.b_settings = QPushButton("⚙")
        self.b_settings.setObjectName("icon")
        self.b_settings.setToolTip(tr("설정: 스캔 폴더, 분류·등록 규칙, 용량·보관"))
        self.b_settings.clicked.connect(lambda: self.open_settings())
        self.b_compact = QPushButton("↔")
        self.b_compact.setObjectName("icon")
        self.b_compact.setToolTip(tr("PowerPoint 옆에 세워 두는 좁은 창으로 바꿉니다. 항상 위에 떠 있고, 더블클릭하면 열린 덱에 바로 넣습니다."))
        self.b_compact.clicked.connect(self.toggle_compact)
        self.wide_widgets = [self.tab_bar, self.b_scan, self.b_more, self.b_settings]   # 좁은 창에서는 숨긴다
        top = QFrame()
        top.setObjectName("top")
        top_lay = QHBoxLayout(top)
        top_lay.setContentsMargins(8, 4, 8, 0)
        top_lay.setSpacing(6)
        top_lay.addWidget(self.tab_bar, 0, Qt.AlignBottom)
        top_lay.addStretch()
        for b in (self.b_scan, self.b_more, self.b_settings, self.b_compact):
            top_lay.addWidget(b, 0, Qt.AlignVCenter)

        self.tabs = QTabWidget()
        self.tabs.tabBar().hide()   # 탭은 맨 윗줄의 tab_bar 가 대신한다 (그 아래에 알림 띠를 끼우려고)
        self.tabs.setDocumentMode(True)
        self.todo = QFrame()   # 알림 띠: 손볼 것이 있을 때만 나타나고, 누르면 그곳으로 간다. 닫으면 내용이 바뀔 때까지 숨는다
        self.todo.setObjectName("todo")
        self.todo_lay = QHBoxLayout(self.todo)
        self.todo_lay.setContentsMargins(8, 2, 8, 2)
        self.todo_closed = None   # 사용자가 닫은 알림의 내용 (같은 내용이면 다시 띄우지 않는다)
        self.pp_open = []         # PowerPoint 에 열려 있는 파일들 (사용처 표에서 그 덱의 줄을 강조한다)
        self.plan, self.checked_at, self.checking = None, "", False   # 켤 때(그리고 작업 뒤에) 확인한 스캔 계획
        self.check_timer = QTimer(self)
        self.check_timer.setSingleShot(True)
        self.check_timer.setInterval(1500)
        self.check_timer.timeout.connect(self.auto_check)
        central = QWidget()
        central_lay = QVBoxLayout(central)
        central_lay.setContentsMargins(0, 0, 0, 0)
        central_lay.setSpacing(0)
        central_lay.addWidget(top)
        central_lay.addWidget(self.todo)
        central_lay.addWidget(self.tabs)
        self.setCentralWidget(central)
        for page, name in ((self.build_library_tab(), tr("라이브러리")), (self.build_builder_tab(), tr("덱 빌더")), (self.build_status_tab(), tr("현황"))):
            self.tabs.addTab(page, name)
            self.tab_bar.addTab(name)
        self.tab_bar.currentChanged.connect(self.tabs.setCurrentIndex)
        self.tabs.currentChanged.connect(self.tab_bar.setCurrentIndex)
        for key, fn in (("Ctrl+F", self.focus_search), ("F5", lambda: self.rescan()), ("Ctrl+D", self.toggle_favorite), ("F2", self.edit_notes)):
            QShortcut(QKeySequence(key), self).activated.connect(fn)   # 목록 안에서의 키(Space, Enter, Del, Ctrl+C)는 eventFilter 가 받는다
        self.reload()
        self.restore_outline()   # 지난번에 짜던 구성안
        if self.AUTO_CHECK:
            self.check_timer.start()   # 창이 뜬 뒤 잠시 있다가 확인한다

    # ---------- 데이터 ----------


    def reload(self):
        self.slides = {}
        need_text = []
        for r in self.db.execute("""
                SELECT s.slide_id, s.prefix, s.seq, s.title, s.current_rev, s.status,
                       COUNT(DISTINCT u.deck_path), COALESCE(SUM(u.state = '구버전'), 0),
                       (SELECT first_seen FROM revisions r WHERE r.slide_id = s.slide_id AND r.rev = s.current_rev),
                       COALESCE(s.category, s.prefix), s.text, s.keywords, s.memo, s.size, s.role
                FROM slides s LEFT JOIN usages u ON u.slide_id = s.slide_id
                GROUP BY s.slide_id ORDER BY COALESCE(s.category, s.prefix), s.prefix, s.seq"""):
            d = dict(zip(("id", "prefix", "seq", "title", "rev", "status", "decks", "stale", "date", "category", "text",
                          "keywords", "memo", "size", "role"), r))
            d["title"] = shown_title(d["title"])
            self.slides[r[0]] = d
            if d["text"] is None:
                need_text.append(r[0])
            else:
                self.texts[r[0]] = d["text"]
        for sid in need_text:      # 본문이 대장에 없는 것(예전 등록분, 방금 개정한 것)은 파일에서 읽어 적어 둔다
            self.texts[sid] = self.slide_text(sid)
            self.db.execute("UPDATE slides SET text = ? WHERE slide_id = ?", (self.texts[sid], sid))
        if need_text:
            self.db.commit()
        need_size = [sid for sid, d in self.slides.items() if not d["size"]]
        for sid in need_size:      # 슬라이드 크기(가로x세로, pt)도 처음 한 번 파일에서 읽어 적어 둔다
            try:
                width, height = sp.slide_size(self.lib / "slides" / f"{sid}.pptx")
            except Exception:
                continue
            self.slides[sid]["size"] = f"{round(width)}x{round(height)}"
            self.db.execute("UPDATE slides SET size = ? WHERE slide_id = ?", (self.slides[sid]["size"], sid))
        if need_size:
            self.db.commit()
        for sid in self.slides:    # 썸네일은 바뀐 것만 다시 읽는다
            thumb = self.lib / "thumbs" / f"{sid}.png"
            stamp = thumb.stat().st_mtime if thumb.exists() else None
            if sid not in self.icons or self.icon_stamp.get(sid) != stamp:
                self.icons[sid] = QIcon(list_pixmap(QPixmap(str(thumb)))) if stamp else QIcon()
                self.icon_stamp[sid] = stamp
        # 칸의 오른쪽 위 띠에 쓰는 수: (ID, Rev) 를 쓰는 곳의 수, ID 마다 Rev 의 수
        self.rev_uses = {(sid, rev): n for sid, rev, n in self.db.execute("SELECT slide_id, rev, COUNT(*) FROM usages GROUP BY slide_id, rev")}
        self.rev_count = dict(self.db.execute("SELECT slide_id, COUNT(*) FROM revisions GROUP BY slide_id"))
        self.stale_revs = collections.defaultdict(list)   # ID → [(쓰이고 있는 옛 Rev, 그 Rev 를 쓰는 곳의 수)]
        for sid, rev, n in self.db.execute("SELECT slide_id, rev, COUNT(*) FROM usages WHERE state = '구버전' GROUP BY slide_id, rev ORDER BY slide_id, rev"):
            self.stale_revs[sid].append((rev, n))
        # 파일 이름 검색용: 슬라이드가 들어 있는 덱의 경로, 그리고 덱마다 몇 장이 라이브러리에 있는지
        self.deck_names = {}
        for sid, path in self.db.execute("SELECT DISTINCT slide_id, short(deck_path) FROM usages"):
            self.deck_names[sid] = self.deck_names.get(sid, "") + "|" + path.lower()
        self.deck_stats = self.db.execute("""SELECT short(d.path), d.slide_count, COUNT(DISTINCT u.slide_index), COALESCE(d.skipped, 0)
                                             FROM decks d LEFT JOIN usages u ON u.deck_path = d.path
                                             GROUP BY d.path ORDER BY d.path""").fetchall()
        # 덱 보기의 라이브러리에 없는 장: 볼 때 다시 계산한다. 직접 제외한 내용은 다시 등록하지 않으므로 까닭으로 보인다
        self.pages = {}
        self.ignored = {h: (sid, reason) for h, sid, reason in self.db.execute(
            "SELECT i.h_text, i.slide_id, COALESCE(r.reason, 'manual') FROM ignored i JOIN removed r ON r.slide_id = i.slide_id "
            "WHERE COALESCE(r.reason, 'manual') IN ('manual', 'aged')")}
        # 폴더·파일별 보기용: 덱마다 들어 있는 슬라이드(덱의 순서대로)와, 그 덱에서의 번호·상태
        self.deck_slides, self.deck_info = {}, {}
        for path, n, skipped in self.db.execute("SELECT path, slide_count, COALESCE(skipped, 0) FROM decks"):
            self.deck_slides[path] = []
            self.deck_info[path] = {"count": n, "skipped": skipped, "used": 0, "pos": {}, "state": {}, "rev": {}, "occ": [], "hash": {}}
        for path, index, sid, state, rev, h_full in self.db.execute(
                "SELECT deck_path, slide_index, slide_id, state, rev, h_full FROM usages ORDER BY deck_path, slide_index"):
            info = self.deck_info.get(path)
            if info is None or sid not in self.slides:
                continue
            info["used"] += 1
            info["occ"].append((index, sid, state, rev))   # 덱 보기는 이것으로 장마다 한 칸씩 보인다 (같은 ID 가 두 장이어도)
            info["hash"][index] = h_full                   # 덱에서 고친 장의 그림 파일 이름 (내용이 같으면 같은 그림)
            if sid not in info["pos"]:
                self.deck_slides[path].append(sid)
                info["pos"][sid], info["state"][sid], info["rev"][sid] = index, state, rev
            elif state != "최신":
                info["state"][sid], info["rev"][sid] = state, rev
        # 복제한 뒤 고친 것으로 보이는 장: 같은 덱에 같은 ID 가 또 있고 그쪽은 원래 내용(최신·구버전) 그대로인데 이 장은 충돌.
        # PowerPoint 에서 슬라이드를 복제하면 태그(ID·Rev)도 함께 복제되므로, 복제해서 다른 내용으로 고친 장이 그 ID 의 옛 판을 고친 것처럼 보인다
        self.copied = set()
        for path, info in self.deck_info.items():
            by = collections.defaultdict(list)
            for index, sid, state, _ in info["occ"]:
                by[sid].append((index, state))
            for occ in by.values():
                if len(occ) > 1 and any(st in ("최신", "구버전") for _, st in occ):
                    self.copied |= {(path, i) for i, st in occ if st == "충돌"}
        # 제목이 같은데 따로 등록된 것: 같은 장표의 옛 버전·새 버전일 수 있다 (합치기 후보)
        titles = collections.Counter(self.title_key(s) for s in self.slides.values())
        self.same_title = {t for t, n in titles.items() if t and n > 1}
        # 마지막으로 쓰인 날 (정렬용): 그 슬라이드가 든 덱의 날짜 중 가장 늦은 것
        day, self.last_used = {}, {}
        for path, mtime in self.db.execute("SELECT path, mtime FROM decks"):
            folder = next((f for f in self.cfg["scan_folders"] if Path(path).is_relative_to(f)), None)
            day[path] = (sy.deck_date(str(Path(path).relative_to(folder)), mtime) if folder else datetime.date.fromtimestamp(mtime)).isoformat()
        for sid, path in self.db.execute("SELECT DISTINCT slide_id, deck_path FROM usages"):
            if day.get(path, "") > self.last_used.get(sid, ""):
                self.last_used[sid] = day[path]
        self.deck_day = day
        self.load_disk_sizes()
        self.load_marks()
        self.fill_tree()
        self.fill_grid()
        self.fill_source()
        self.fill_status()
        count = lambda where: self.db.execute(
            "SELECT COUNT(*) FROM usages u JOIN decks d ON d.path = u.deck_path WHERE " + where).fetchone()[0]
        n_stale, n_other = count("u.state = '구버전' AND d.updatable = 1"), count("u.state = '구버전' AND d.updatable = 0")
        n_conflict = count("u.state = '충돌'")   # 로컬수정은 다음 스캔 때 저절로 새 Rev 가 되므로 '확인 필요'에 넣지 않는다
        n_decks, scanned = self.db.execute("SELECT COUNT(*), MAX(scanned_at) FROM decks").fetchone()
        self.statusBar().showMessage(tr("라이브러리: {0} ({1})   |   슬라이드 {2} · 덱 {n_decks} · 스캔 {3}   |   구버전 사용: 교체 대상 덱 {n_stale}장, 교체 제외 덱 {n_other}장").format(self.lib, self.size_text(), len(self.slides), scanned or tr('아직 안 함'), n_decks=n_decks, n_stale=n_stale, n_other=n_other)
                                     + (tr("   |   확인이 필요한 것 {n_conflict}건").format(n_conflict=n_conflict) if n_conflict else ""))
        self.tab_bar.setTabText(2, tr("현황 ({0})").format(n_stale + n_conflict) if n_stale + n_conflict else tr("현황"))
        self.fill_todo()
        if sim.np is not None:
            self.sim_timer.start()   # 비슷한 슬라이드 색인을 새 대장에 맞춘다 (배경에서)

    def load_disk_sizes(self):
        """슬라이드마다 라이브러리에서 차지하는 용량(바이트): 현재본, 이전 Rev, 썸네일(이전 Rev 의 그림 포함).
        '용량 큰 순' 정렬과 상세 칸에 쓴다. 폴더를 한 번씩만 읽는다 (슬라이드마다 파일을 찾지 않는다)."""
        sizes = collections.Counter()
        for folder in (self.lib / "slides", self.lib / "slides" / "_history", self.lib / "thumbs", self.lib / "thumbs" / "_history"):
            if not folder.is_dir():
                continue
            for e in os.scandir(folder):
                if e.is_file():
                    stem = e.name.rsplit(".", 1)[0]
                    m = re.match(r"(.+)_r\d+$", stem) if folder.name == "_history" else None   # {ID}_r{N}.pptx / .png
                    sizes[m.group(1) if m else stem] += e.stat().st_size
        self.disk = sizes

    def slide_text(self, sid):
        """검색용 본문. 라이브러리 파일에서 글자만 뽑는다."""
        path = self.lib / "slides" / f"{sid}.pptx"
        try:
            with zipfile.ZipFile(path) as z:
                root = etree.fromstring(z.read(scan_deck(path)["slides"][0]["part"]))
                return " ".join(t.text for t in root.iterfind(".//a:t", NS) if t.text).lower()
        except Exception:
            return ""

    def load_marks(self):
        """사용자가 붙인 것: 즐겨찾기·모음, 키워드."""
        self.groups = collections.defaultdict(list)
        for name, sid in self.db.execute("SELECT name, slide_id FROM collections ORDER BY name, added_at, slide_id"):
            if sid in self.slides:
                self.groups[name].append(sid)
        self.fav = set(self.groups.get(sdb.FAVORITE, ()))
        self.keywords = collections.Counter(k for d in self.slides.values() for k in self.words(d))

    @staticmethod
    def words(s):
        """그 슬라이드에 붙인 키워드들."""
        return [k.strip() for k in (s["keywords"] or "").split(",") if k.strip()]

    def role_of(self, sid):
        """그 슬라이드의 역할 (역할, 사용자가 정했는가). 정한 것이 없으면 제안을 돌려주고, 제안도 없으면 ("", False)."""
        role = self.slides[sid]["role"]
        return (role, True) if role else (self.guess.get(sid, ("", ""))[0], False)

    @staticmethod
    def ratio(s):
        """슬라이드 크기를 화면비 이름으로: 16:9, 4:3, A4 … 크기를 모르면 빈 문자열."""
        try:
            width, height = (int(x) for x in s["size"].split("x"))
        except (AttributeError, ValueError):
            return ""
        for name, value in (("16:9", 16 / 9), ("4:3", 4 / 3), ("A4", 780 / 540), ("16:10", 1.6)):
            if abs(width / height - value) < 0.015:
                return name
        return f"{width}×{height}"

    @staticmethod
    def title_key(s):
        """제목이 같은지 견줄 때 쓰는 값. 제목이 없는 슬라이드는 견주지 않는다."""
        t = " ".join((s["title"] or "").split()).lower()
        return "" if t.startswith(("(제목없음)", tr("(제목없음)"))) else t

    @staticmethod
    def is_recent(s):
        """최근 1달(30일) 안에 Rev 가 올라갔는가. 날짜는 현재 Rev 의 내용이 처음 나온 날이다."""
        cutoff = (datetime.date.today() - datetime.timedelta(days=30)).isoformat()
        return s["rev"] > 1 and (s["date"] or "") >= cutoff

    def matches(self, sid, query, view=None):
        s = self.slides[sid]
        kind = view[0] if view else None
        if kind == "category" and s["category"] != view[1]:
            return False
        if kind == "deck" and sid not in self.deck_info.get(view[1], {}).get("pos", ()):
            return False
        if kind == "folder" and sid not in self.folder_sids.get(view[1], ()):
            return False
        if kind == "multi" and s["decks"] < 2:
            return False
        if kind == "single" and s["decks"] != 1:
            return False
        if kind == "unused" and s["decks"]:
            return False
        if kind == "stale" and not s["stale"]:
            return False
        if kind == "recent" and not self.is_recent(s):
            return False
        if kind == "same_title" and self.title_key(s) not in self.same_title:
            return False
        if kind == "fav" and sid not in self.fav:
            return False
        if kind == "group" and sid not in self.groups.get(view[1], ()):
            return False
        if kind == "keyword" and view[1] not in self.words(s):
            return False
        if kind == "ratio" and self.ratio(s) in ("16:9", ""):
            return False
        if kind == "role" and self.role_of(sid)[0] != view[1]:
            return False
        if kind == "shape" and self.shapes.get(sid) != view[1]:
            return False
        q = query.strip().lower()
        return (not q or q in sid.lower() or q in (s["title"] or "").lower() or q in self.texts.get(sid, "") or q in self.deck_names.get(sid, "")
                or q in (s["keywords"] or "").lower() or q in (s["memo"] or "").lower())

    def card(self, sid, compact=False, deck=None, occ=None, held=None):
        """목록의 한 칸. deck 을 주면 그 덱에서의 슬라이드 번호와 상태를 함께 보여 준다 (파일별 보기).
        occ: 덱 보기에서 이 칸이 가리키는 장 (번호, 상태, Rev). 같은 ID 가 덱에 여러 장이면 장마다 칸을 따로 만든다.
        held: 폴더 보기에서 그 폴더의 덱들에 든 모습 (상태, Rev).

        칸 머리(번호 옆)에 적는 것 — 폴더·파일 보기: 번호 옆에 그곳에 든 것의 상태(최신·구버전·충돌 …), 오른쪽 끝에 그 Rev 를 쓰는 곳의 수 'N개'.
        그 밖의 보기(전체·분류·역할 …): 오른쪽 끝에 이 슬라이드의 Rev 수 'N개버전'(둘 이상일 때만), 옛 Rev 가 쓰이는 중이면 번호 옆에 그 Rev 와 쓰는 곳의 수 '구버전 R01 3개' (여럿이면 가장 많이 쓰이는 것 하나와 '외 N')."""
        s = self.slides[sid]
        state = None
        if deck and occ is None:
            info = self.deck_info[deck]
            occ = (info["pos"][sid], info["state"][sid], info["rev"][sid])
        copied = bool(deck and (deck, occ[0]) in self.copied)
        star = "★ " if sid in self.fav else ""
        shape = "" if self.ratio(s) in ("16:9", "") else f"   {self.ratio(s)}"   # 16:9 가 아닌 것만 표시한다
        if self.sort.currentIndex() == 5:   # 용량 큰 순일 때는 칸마다 용량을 보인다
            shape += f"   {human_size(self.disk.get(sid, 0))}"
        if compact:
            label = f"{star}{sid}  ·  Rev {s['rev']}{shape}\n{s['title']}"
        elif deck:
            index, state, rev = occ
            revs = f"Rev {s['rev']}" if state == "최신" else tr("이 덱 r{rev} → 최신 r{0}   [{1}]").format(s['rev'], tr('복제 후 수정?') if copied else sdb.state_label(state), rev=rev)
            label = f"#{index}   {star}{sid}   {revs}{shape}\n{s['title']}"
        elif self.size_box.currentIndex() == 0:   # 작은 칸에는 짧게
            label = f"{star}{sid}  r{s['rev']}{shape}\n{s['title']}"
        else:
            label = tr("{star}{sid}   Rev {0}   사용 덱 {1}{shape}\n{2}").format(s['rev'], s['decks'], s['title'], star=star, sid=sid, shape=shape)
        # 칸 머리에 적는 상태와 개수. 최신이 아니면 그림에 테두리도 두르고 칸 아래에 그 색의 줄을 긋는다 (글씨만으로는 눈에 덜 띈다)
        mark, count, off = None, "", False   # (상태, 왼쪽 띠 글), 오른쪽 띠 글, 최신이 아닌가
        if compact:
            pass
        elif deck or held:
            here, at_rev = (state, rev) if deck else held
            mark = (here, tr("복제 후 수정?") if copied else tr("구버전 R{at_rev:02d}").format(at_rev=at_rev) if here == "구버전" else sdb.state_label(here))
            uses = self.rev_uses.get((sid, at_rev), 0)
            count, off = tr("{uses}개").format(uses=uses), here != "최신"
        else:
            if s["stale"]:   # 이 슬라이드의 옛 Rev 가 어느 덱에선가 쓰이는 중: 어느 Rev 가 몇 곳에서 쓰이는지 적는다
                old = self.stale_revs.get(sid) or [(None, s["stale"])]
                r, n = max(old, key=lambda x: x[1])   # 칸 머리가 좁아 가장 많이 쓰이는 옛 Rev 하나만 적는다. 나머지는 '외 N' (풍선 도움말과 오른쪽 사용처 표에 모두 나온다)
                mark, off = ("구버전", tr("구버전 ") + (tr("{n}곳").format(n=n) if r is None else tr("R{r:02d} {n}개").format(r=r, n=n)) + (tr(" 외 {0}").format(len(old) - 1) if len(old) > 1 else "")), True
            if self.rev_count.get(sid, 1) > 1:   # Rev 가 하나뿐이면 적지 않는다 (거의 모든 칸에 '1개버전' 이 붙어 번잡했다)
                count = tr("{0}개버전").format(self.rev_count[sid])
        color = STATE_SOLID.get(mark[0], STATE_SOLID["구버전"]) if mark else None
        if deck and state != "최신":   # 덱 보기: 라이브러리 최신이 아니라 이 덱에 든 모습을 보인다 (구버전은 그 Rev, 고친 것은 덱의 실제 모습)
            icon = self.icon_for(self.occ_thumb(sid, deck, occ)[0], "", None)
        else:
            icon = self.icons[sid]
        item = QListWidgetItem(icon, label)
        item.setData(SID, sid)
        if mark or count:
            item.setData(BADGE, (mark[1] if mark else "", color, count, off))
        if deck:
            item.setData(SID + 2, occ)   # 이 칸이 가리키는 장 (번호, 상태, Rev): 오른쪽 클릭 처리에 쓴다
            item.setData(SID + 4, state != "최신")   # 이 덱에 든 모습의 그림을 쓰는 칸인가 (그림이 나중에 만들어지면 다시 넣는다)
        twin = ", ".join(f"#{i}" for i, other, st, _ in self.deck_info[deck]["occ"] if other == sid and i != occ[0]) if deck else ""
        item.setToolTip(tr("{sid} · {0}\n라이브러리 용량 {1}").format(s['title'], human_size(self.disk.get(sid, 0)), sid=sid)
                        + (tr("\n키워드: {0}").format(s['keywords']) if s["keywords"] else "") + (tr("\n메모: {0}").format(s['memo']) if s["memo"] else "")
                        + (tr("\n역할: {0}").format(sim.ROLE_LABEL[self.role_of(sid)[0]]) + ("" if self.role_of(sid)[1] else tr(" (제안)")) if self.role_of(sid)[0] else "")
                        + (tr("\n형태: {0}").format(tr(self.shapes[sid])) if sid in self.shapes else "")
                        + (tr("\n이 덱의 {twin} 도 같은 ID 입니다").format(twin=twin) if twin else "")
                        + (tr("\n이 Rev(r{at_rev})를 쓰는 곳: 모든 덱에서 {uses}개").format(at_rev=at_rev, uses=uses) if deck or held else
                           "" if compact else tr("\nRev {0}개").format(self.rev_count.get(sid, 1)) + (
                               tr(" · 쓰이고 있는 옛 Rev: ") + ", ".join(tr("R{r:02d} {n}개").format(r=r, n=n) for r, n in self.stale_revs[sid]) if self.stale_revs.get(sid) else ""))
                        + ("" if not off else f"\n{mark[1]}: " + (
                            tr("같은 덱 {twin} 에 이 ID 의 원래 내용이 그대로 있는데, 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 함께 복제되므로, 복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]").format(twin=twin) if copied else
                            tr("옛 판을 이 덱에서 고친 것이라 자동으로 정하지 않았습니다. 오른쪽 클릭 → 새 Rev 로 올리기 / 새 ID 로 만들기") if state == "충돌" else
                            tr("이 덱에서 고친 것. 다음 스캔 때 새 Rev 가 됩니다") if state == "로컬수정" else
                            tr("이 덱에 든 것이 라이브러리 최신이 아닙니다 (오른쪽 사용처 표에서 교체)") if deck else
                            tr("덱에서 고친 것 중 자동으로 정하지 못한 것이 이 폴더에 있습니다. 그 덱을 골라 오른쪽 클릭으로 정합니다") if held and held[0] == "충돌" else
                            tr("이 폴더의 덱에서 고친 것. 다음 스캔 때 새 Rev 가 됩니다") if held and held[0] == "로컬수정" else
                            tr("이 폴더의 덱에 든 것이 라이브러리 최신이 아닙니다 (오른쪽 사용처 표에서 교체)") if held else
                            tr("이 슬라이드의 옛 Rev 가 든 덱이 있습니다 (오른쪽 사용처 표에서 교체)"))))
        if off:
            item.setForeground(QColor(STATE_COLOR.get(mark[0], STATE_COLOR["구버전"])))
            item.setBackground(QColor(STATE_BG.get(mark[0], STATE_BG["구버전"])))
        return item

    def thumb_state(self, path):
        """아직 없는 그림의 사정: '대기'(만드는 중) / '실패' / '없음'"""
        return "실패" if str(path) in self.render_failed else "대기" if str(path) in self.render_asked else "없음"

    def icon_for(self, path, text, color):
        """그림 파일에 띠(text)를 그린 아이콘. 그림이 아직 없으면 회색 바탕에 사정을 적는다. 같은 것은 다시 그리지 않는다."""
        stamp = path.stat().st_mtime if path.exists() else None
        key = (str(path), text, color, stamp, None if stamp else self.thumb_state(path))
        if key not in self.badges:
            if len(self.badges) > 3000:   # 썸네일이 바뀌며 쌓인 옛 것을 비운다
                self.badges.clear()
            pm = QPixmap(str(path)) if stamp else QPixmap()
            if pm.isNull():
                pm = placeholder({"실패": tr("그림을 만들지 못했습니다"), "대기": tr("그림을 만드는 중…")}.get(key[4], tr("그림 없음")))
            pm = list_pixmap(pm)   # 띠는 줄인 그림에 그린다 (띠의 크기는 그림에 비례하므로 보이는 모양은 같다)
            self.badges[key] = QIcon(paint_badge(pm, text, color) if text else pm)
        return self.badges[key]

    # ---------- 덱 보기: 덱에 든 모습의 그림 ----------

    def occ_thumb(self, sid, deck, occ):
        """덱 보기 칸이 보여 줄 그림: 이 덱에 든 모습. 반환: (그림 파일, 없을 때 만들 일 (원본, 번호, 그림, 덱인가) 또는 None)

        최신이면 라이브러리 썸네일, 구버전이면 그 Rev 의 그림(thumbs/_history), 덱에서 고친 것이면 덱의 실제 모습(thumbs/_pages, 내용 해시 이름).
        """
        index, state, rev = occ
        if state == "최신":
            return self.lib / "thumbs" / f"{sid}.png", None
        if state == "구버전":
            out = sy.rev_thumb(self.lib, sid, rev)
            src = self.rev_source(sid, rev)
            return out, ((src[0], src[1], out, src[2]) if src else None)
        out = sy.page_thumbs(self.lib) / f"{self.deck_info[deck]['hash'].get(index)}.png"
        return out, (Path(deck), index, out, True)

    def occ_side(self, sid, deck, occ):
        """크게 보기에 쓰는 한 장: 덱 보기 칸의 모습 그대로."""
        index, state, rev = occ
        s = self.slides[sid]
        if state == "구버전":
            side = self.lib_side(sid, rev, tr("#{index} · {sid} · 이 덱에 든 것").format(index=index, sid=sid))
        else:
            side = self.deck_side(deck, index, tr("#{index} · {sid} · r{rev} 을 이 덱에서 고친 모습 ({0})").format(sdb.state_label(state), index=index, sid=sid, rev=rev))
        side["small"] = self.occ_thumb(sid, deck, occ)[0]
        side["label"] += tr(" · 라이브러리 최신 r{0}").format(s['rev'])
        return side

    def deck_unchanged(self, src):
        """덱이 마지막으로 읽은 뒤 바뀌지 않았는가 (바뀌었으면 번호가 어긋날 수 있어 그림을 만들지 않는다)."""
        row = self.db.execute("SELECT mtime, size FROM deck_cache WHERE path = ?", (str(src),)).fetchone()
        try:
            st = Path(src).stat()
        except OSError:
            return False
        return bool(row) and (row[0], row[1]) == (st.st_mtime, st.st_size)

    def render_missing(self, deck, jobs):
        """덱 보기에 필요한데 아직 없는 그림을 배경에서 만든다. jobs: [(원본, 번호, 그림, 덱인가)]. 덱은 임시 복사본을 연다."""
        todo = {}
        for src, index, out, is_deck in jobs:
            if out.exists() or str(out) in self.render_asked or (is_deck and not self.deck_unchanged(src)):
                continue
            todo[str(out)] = (src, index, out, is_deck)
        if not todo:
            return
        for out in todo.values():
            out[2].parent.mkdir(parents=True, exist_ok=True)
        self.render_asked |= set(todo)
        outs = list(todo)
        self.render_wait.append((list(todo.values()), lambda: self.drawn(deck, outs), 640))
        self.render_next()

    def drawn(self, deck, outs):
        """그림이 하나 만들어질 때마다, 그리고 다 끝났을 때: 지금 그 덱을 보고 있으면 칸과 오른쪽 그림을 바꾼다."""
        if not self.rendering:   # 다 끝났다: 만들지 못한 것은 '실패'로 보이고 다시 시도하지 않는다 (오른쪽 클릭으로 다시)
            self.render_failed |= {o for o in outs if not Path(o).exists()}
        if self.grid_deck != deck:
            return
        for i in range(self.grid.count()):
            item = self.grid.item(i)
            p, occ, mark = item.data(PAGE), item.data(SID + 2), item.data(SID + 4)
            if p:
                item.setIcon(self.page_icon(p))
            elif occ and mark:
                item.setIcon(self.icon_for(self.occ_thumb(item.data(SID), deck, occ)[0], "", None))
        self.show_current()

    def show_current(self):
        """오른쪽 칸을 지금 고른 칸에 맞게 다시 그린다."""
        cur = self.grid.currentItem()
        if cur is None:
            return self.show_detail(None)
        if cur.data(PAGE):
            return self.show_page(cur.data(PAGE))
        self.show_detail(cur.data(SID), cur.data(SID + 2), self.grid_deck)

    def redraw(self, deck, jobs):
        """그림을 만들지 못한 장: 다시 시도한다."""
        for job in jobs:
            self.render_failed.discard(str(job[2]))
            self.render_asked.discard(str(job[2]))
        self.render_missing(deck, jobs)
        self.drawn(deck, [])

    # ---------- 덱 보기: 라이브러리에 없는 장 (표지·목차·간지·빈 슬라이드, 직접 제외한 내용, 아직 등록 안 됨) ----------

    def deck_pages(self, deck):
        """덱에서 라이브러리에 없는 장들과 그 까닭. 덱을 마지막으로 읽은 결과(deck_cache)를 쓰므로 덱을 다시 열지 않는다."""
        if deck not in self.pages:
            row = self.db.execute("SELECT data FROM deck_cache WHERE path = ?", (deck,)).fetchone()
            occ = self.deck_info.get(deck, {}).get("occ", [])
            have = {i for i, *_ in occ}
            here = {sid: i for i, sid, *_ in reversed(occ)}   # 이 덱에 든 등록된 슬라이드 → (첫) 번호
            out = []
            for s in json.loads(row[0]) if row else []:
                if s["index"] in have:
                    continue
                gone = self.ignored.get(s["h_text"])   # (ID, 까닭) — 직접 제외했거나 오래 안 써 제외한 내용
                origin = (s.get("tags") or {}).get("SLIDE_ID")   # 태그가 이 덱의 다른 장과 같은 ID = 그 장을 복제해 고친 것
                if s.get("skip"):
                    kind, reason = "rule", s["skip"]
                elif gone:
                    kind, reason = "removed", "제외함" if gone[1] == "manual" else "오래 안 써 제외"
                elif origin in here and self.cfg.get("copies_as_new", True):
                    kind, reason = "new", "복제본"
                else:
                    kind, reason = "new", "미등록"
                out.append({"deck": deck, "index": s["index"], "title": shown_title(s.get("title") or ""), "text": (s.get("text") or "").lower(),
                            "h_full": s["h_full"], "kind": kind, "reason": reason, "hidden": bool(s.get("hidden")), "label": tr(reason),   # label = 화면에 보이는 까닭 (reason 은 한국어 그대로 둔다)
                            "removed": gone[0] if gone else "", "mb": s.get("mb"),
                            "origin": f"#{here[origin]} {origin}" if reason == "복제본" else ""})
            self.pages[deck] = out
        return self.pages[deck]

    def page_thumb(self, p):
        return sy.page_thumbs(self.lib) / f"{p['h_full']}.png"   # 내용(배치까지)이 같으면 덱이 달라도 같은 그림

    def page_why(self, p):
        """라이브러리에 없는 까닭을 풀어 쓴 글."""
        if p["kind"] == "removed":
            if p["reason"] == "오래 안 써 제외":
                return (tr("오랫동안 어느 덱에서도 쓰이지 않아 라이브러리에서 뺀 슬라이드({0})와 내용이 같습니다. 이 덱은 그보다 오래된 것이라 다시 등록하지 않습니다. 새 덱에 넣어 쓰면 다시 등록됩니다. 되살리려면 [제외한 슬라이드…].").format(p['removed']))
            return (tr("라이브러리에서 직접 제외한 슬라이드({0})와 내용이 같아 다시 등록하지 않습니다. 되살리려면 [제외한 슬라이드…]에서 고르세요.").format(p['removed']))
        if p["kind"] == "new" and p["reason"] == "복제본":
            return (tr("이 덱의 {0} 을 복제해 고친 장으로 보입니다 (PowerPoint 의 복제는 숨은 태그도 복제합니다). [다시 스캔]하면 원본의 새 Rev 나 충돌이 아니라 별개의 새 슬라이드로 등록됩니다. 같은 장표를 고친 것이었다면 등록된 뒤 [합치기…]로 원본에 이으면 됩니다.").format(p['origin']))
        if p["kind"] == "new":
            return (tr("아직 등록되지 않은 새 내용입니다. [다시 스캔]하면 등록됩니다. "
                    "다시 스캔해도 그대로면 등록하다 실패한 것이니 현황 탭의 기록을 보세요."))
        mb = tr(" (이 장 {0}MB)").format(p['mb']) if p.get("mb") else ""
        why = {"표지": tr("첫 장이 제목 슬라이드이거나 글자가 {0}자 미만이라 표지로 보았습니다.").format(sy.RULES.cover_chars),
               "목차": tr("제목이 목차 규칙에 맞습니다."),
               "간지": tr("구역 머리글 레이아웃이거나, 분류 규칙의 간지 제목이면서 글이 적어 간지로 보았습니다."),
               "빈 슬라이드": tr("글자가 10자 미만이고 그림이 없습니다."),
               "동영상": tr("동영상 파일이 들어 있습니다{mb}. 크고 고쳐 쓰는 일이 거의 없어 등록하지 않습니다. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].").format(mb=mb),
               "오디오": tr("오디오 파일이 들어 있습니다{mb}. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].").format(mb=mb),
               "큰 파일": tr("이 장이 설정한 크기보다 큽니다{mb}. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].").format(mb=mb)}.get(p["reason"], "")
        return tr("{why} {0}는 등록하지 않습니다. 기준은 [설정] → [분류·등록 규칙]에서 바꿉니다.").format(p['label'], why=why)

    def page_icon(self, p):
        """라이브러리에 없는 장의 그림. 그림이 아직 없으면 회색 바탕에 안내 글. (까닭은 칸 머리에 적는다: page_card)"""
        return self.icon_for(self.page_thumb(p), "", None)

    def page_job(self, p):
        return (Path(p["deck"]), p["index"], self.page_thumb(p), True)

    def page_card(self, p):
        """덱 보기에서 라이브러리에 없는 장의 칸. 회색으로 보이고 까닭이 띠와 글로 붙는다."""
        hidden = tr("  (숨긴 장)") if p["hidden"] else ""
        label = (f"#{p['index']}   {p['label']}{hidden}\n{p['title'] or tr('(제목없음)')}" if self.size_box.currentIndex() == 0
                 else tr("#{0}   라이브러리에 없음 · {1}{hidden}\n{2}").format(p['index'], p['label'], p['title'] or tr('(제목없음)'), hidden=hidden))
        item = QListWidgetItem(self.page_icon(p), label)
        item.setData(SID, None)
        item.setData(SID + 2, (p["index"], tr("빠짐"), None))
        item.setData(PAGE, p)
        item.setData(BADGE, (p["label"], PAGE_COLOR[p["kind"]], "", False))
        item.setForeground(QColor(C["muted"]))
        item.setBackground(QColor(C["page_bg"]))
        item.setToolTip(tr("#{0} · {1}\n라이브러리에 없음 · {2}{hidden}\n{3}\n\n더블클릭·스페이스 = 크게 보기 · 오른쪽 클릭 = 할 수 있는 일").format(p['index'], p['title'] or tr('(제목없음)'), p['label'], self.page_why(p), hidden=hidden))
        return item

    def show_page(self, p):
        """오른쪽 칸: 라이브러리에 없는 장의 그림과 까닭."""
        self.show_detail(None)
        self.set_thumb(self.page_thumb(p))
        self.d_shown.setText(tr("그림: 이 덱 #{0} 에 든 모습").format(p['index']))
        self.d_title.setText(f"#{p['index']} · {p['title'] or tr('(제목없음)')}")
        self.d_meta.setText(tr("라이브러리에 없는 장 · {0}").format(p['label']) + (tr("  (숨긴 장)") if p["hidden"] else "")
                            + tr("\n{0}\n덱  {1}").format(self.page_why(p), sdb.short(self.cfg, p['deck'])))
        self.d_usage_label.setText(tr("사용처 — 라이브러리에 등록되지 않은 장입니다"))

    def page_menu(self, p):
        """라이브러리에 없는 장의 오른쪽 클릭 메뉴."""
        m = QMenu(self)
        m.addAction(tr("크게 보기\tSpace"), self.preview_grid)
        m.addAction(tr("덱 열기"), lambda: self.open_deck(p["deck"]))
        m.addAction(tr("이 덱에서 빼기\tDel"), self.remove_from_deck)
        m.addSeparator()
        if p["kind"] == "new":
            m.addAction(tr("다시 스캔 (새 내용 등록)"), self.rescan)
        elif p["kind"] == "removed":
            m.addAction(tr("제외한 슬라이드… ({0} 되살리기)").format(p['removed']), self.open_removed)
        else:
            m.addAction(tr("등록 규칙 보기 (설정 → 분류·등록 규칙)…"), self.open_settings)
        if str(self.page_thumb(p)) in self.render_failed:
            m.addAction(tr("그림 다시 만들기"), lambda: self.redraw(p["deck"], [self.page_job(p)]))
        return m

    # ---------- 라이브러리 탭 ----------

    def build_library_tab(self):
        self.tree = PanelTree()
        self.tree.setObjectName("lrtree")
        self.tree.setItemDelegate(PanelRow(self.tree))
        self.tree.setIndentation(16)
        self.tree.setHeaderHidden(True)
        self.tree.currentItemChanged.connect(self.tree_changed)
        self.tree.itemDoubleClicked.connect(self.open_tree_file)   # 파일 줄을 더블클릭하면 그 덱을 연다
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr("⌕  ID · 제목 · 본문 · 파일 이름 · 키워드 · 메모 검색  (Ctrl+F)"))
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.search_changed)
        self.b_meaning = QPushButton(tr("≈ 뜻으로"))
        self.b_meaning.setCheckable(True)
        self.b_meaning.setChecked(bool(self.settings.get("meaning")) and sim.np is not None)
        self.b_meaning.setEnabled(sim.np is not None)
        self.b_meaning.setToolTip(tr("켜 두면 검색어와 글자가 같지 않아도 뜻이 가까운 슬라이드를 함께 찾습니다 (전체 라이브러리에서, 가까운 순).\n"
                                  "표기가 다른 말(엑셀 ↔ Excel)이나 오타가 있어도 찾습니다. 글자가 그대로 맞는 것이 먼저 나옵니다."))
        self.b_meaning.toggled.connect(self.meaning_toggled)
        self.search.installEventFilter(self)   # ↓ = 목록으로, Esc = 지우기
        self.sort = QComboBox()
        self.sort.addItems([tr("기본 순서"), tr("최근 개정순"), tr("많이 쓰인 순"), tr("최근에 쓴 순"), tr("제목순"), tr("용량 큰 순")])
        self.sort.setToolTip(tr("목록을 놓는 순서.\n기본 순서 = 분류·ID 순 (파일 보기에서는 덱의 순서)\n최근 개정순 = 최신 Rev 의 내용이 처음 나온 날이 늦은 것부터\n"
                             "많이 쓰인 순 = 들어 있는 덱이 많은 것부터\n최근에 쓴 순 = 그 슬라이드가 든 덱의 날짜가 늦은 것부터\n"
                             "용량 큰 순 = 라이브러리에서 차지하는 용량(원본·이전 Rev·썸네일)이 큰 것부터. 칸마다 용량이 나온다"))
        self.sort.setCurrentIndex(min(int(self.settings.get("sort", 0)), 5))
        self.sort.currentIndexChanged.connect(self.view_changed)
        self.size_box = QComboBox()
        self.size_box.addItems([tr("작게"), tr("보통"), tr("크게"), tr("목록")])
        self.size_box.setToolTip(tr("썸네일의 크기. '목록'은 작은 그림 옆에 글을 놓아 한 화면에 더 많이 보여 줍니다."))
        self.size_box.setCurrentIndex(min(int(self.settings.get("thumb", 1)), 3))
        self.size_box.currentIndexChanged.connect(self.view_changed)
        self.grid = QListWidget()
        self.grid.setItemDelegate(CellDelegate(self.grid))
        self.grid.setUniformItemSizes(False)
        self.apply_thumb_size()
        # 썸네일 크기: 목록 아래의 미는 막대(작게·보통·크게)와 [목록]. 값은 지금까지처럼 size_box 가 쥔다 (0~2 = 크기, 3 = 목록)
        self.size_slider = QSlider(Qt.Horizontal)
        self.size_slider.setRange(0, 2)
        self.size_slider.setPageStep(1)
        self.size_slider.setFixedWidth(120)
        self.size_slider.setToolTip(tr("썸네일의 크기: 작게 · 보통 · 크게"))
        self.b_rows = QPushButton(tr("목록"))
        self.b_rows.setCheckable(True)
        self.b_rows.setToolTip(tr("작은 그림 옆에 글을 놓아 한 화면에 더 많이 보여 줍니다."))

        def show_size(i):   # size_box 의 값을 막대와 [목록]에 비춘다
            for wdg in (self.size_slider, self.b_rows):
                wdg.blockSignals(True)
            self.b_rows.setChecked(i == 3)
            if i < 3:
                self.size_slider.setValue(i)
            self.size_slider.setEnabled(i < 3)
            for wdg in (self.size_slider, self.b_rows):
                wdg.blockSignals(False)

        show_size(self.size_box.currentIndex())
        if self.size_box.currentIndex() == 3:
            self.size_slider.setValue(1)
        self.size_box.currentIndexChanged.connect(show_size)
        self.size_slider.valueChanged.connect(self.size_box.setCurrentIndex)
        self.b_rows.toggled.connect(lambda on: self.size_box.setCurrentIndex(3 if on else self.size_slider.value()))
        self.grid.setContextMenuPolicy(Qt.CustomContextMenu)
        self.grid.customContextMenuRequested.connect(lambda pos: self.grid.itemAt(pos) and self.grid_menu(self.grid.itemAt(pos)).exec(self.grid.viewport().mapToGlobal(pos)))
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(lambda pos: self.tree.itemAt(pos) and self.tree_menu(self.tree.itemAt(pos)).exec(self.tree.viewport().mapToGlobal(pos)))
        self.grid.currentItemChanged.connect(lambda *_: self.show_current())   # 덱 보기에서는 덱에 든 모습(그 Rev)을 보인다
        self.grid.itemDoubleClicked.connect(self.grid_double_clicked)
        self.count_label = QLabel()
        self.count_label.setObjectName("muted")
        self.count_label.setWordWrap(True)
        # PowerPoint 와 주고받기. 넓은 창에서는 [열린 덱에 넣기]가 오른쪽 칸의 '쓰기' 줄에, [PPT 에서 찾기]가 검색창 옆에 있고,
        # 좁은 창(오른쪽 칸이 없다)에서는 둘 다 목록 바로 아래로 온다 (place_pp)
        self.b_insert = QPushButton(tr("▶ 열린 덱에 넣기"))
        self.b_insert.setObjectName("primary")
        self.b_insert.setToolTip(tr("고른 슬라이드를 지금 PowerPoint 에서 보고 있는 슬라이드 바로 뒤에 넣습니다.\n"
                                 "여러 장을 고르면 목록의 순서대로 들어갑니다. 그 덱의 서식(마스터)을 따르고, PowerPoint 에서 Ctrl+Z 로 취소할 수 있습니다."))
        self.b_insert.clicked.connect(lambda: self.insert_selected())
        self.b_find = QPushButton(tr("◀ PPT 에서 찾기"))
        self.b_find.setToolTip(tr("PowerPoint 에서 고른 슬라이드가 라이브러리의 어느 슬라이드인지 찾아 목록에서 골라 줍니다."))
        self.b_find.clicked.connect(self.find_in_powerpoint)
        self.pp_label = QLabel()
        self.pp_label.setObjectName("muted")
        self.pp_label.setWordWrap(True)
        self.pp_row = QHBoxLayout()      # 좁은 창일 때 넣기·찾기 버튼이 오는 곳
        self.pp_row.addStretch()
        self.pp_note = QVBoxLayout()     # 좁은 창일 때 '넣을 곳' 안내가 오는 곳
        center = QWidget()
        center.setObjectName("lrcenter")
        center.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(center)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(4)
        top_bar = QFrame()   # 위 줄: 찾기
        top_bar.setObjectName("lrbar")
        self.search_row = QHBoxLayout(top_bar)
        self.search_row.setContentsMargins(6, 4, 6, 4)
        self.search_row.addWidget(self.search, 1)
        self.search_row.addWidget(self.b_meaning)
        lay.addWidget(top_bar)
        self.size_box.hide()   # 값만 쥐고 화면에는 막대와 [목록]이 대신 나온다
        self.size_box.setParent(center)
        bottom_bar = QFrame()   # 아래 줄: 정렬, 썸네일 크기
        bottom_bar.setObjectName("lrbar")
        bottom = QHBoxLayout(bottom_bar)
        bottom.setContentsMargins(6, 3, 6, 3)
        size_label = QLabel(tr("썸네일"))
        size_label.setObjectName("muted")
        bottom.addWidget(self.sort)
        bottom.addStretch()
        bottom.addWidget(size_label)
        bottom.addWidget(self.size_slider)
        bottom.addWidget(self.b_rows)
        # 비슷한 슬라이드 보기·뜻으로 찾기일 때 목록 위에 뜨는 띠: 무엇을 보는 중인지, 모델이 없으면 받기, 닫기
        self.sim_bar = QFrame()
        self.sim_bar.setObjectName("simbar")
        bar = QHBoxLayout(self.sim_bar)
        bar.setContentsMargins(8, 3, 4, 3)
        self.sim_label = QLabel()
        self.sim_label.setWordWrap(True)
        self.b_model = QPushButton(tr("모델 받기…"))
        self.b_model.setObjectName("link")
        self.b_model.setToolTip(tr("임베딩 모델(약 {0:.0f}MB)을 이 PC 에 내려받습니다. 받고 나면 뜻이 가까운 것도 찾습니다.").format(sim.model_size() / 1e6))
        self.b_model.clicked.connect(self.download_model)
        b_sim_close = QPushButton(tr("✕ 닫기"))
        b_sim_close.setObjectName("quiet")
        b_sim_close.clicked.connect(self.close_similar)
        bar.addWidget(self.sim_label, 1)
        bar.addWidget(self.b_model)
        bar.addWidget(b_sim_close)
        self.sim_bar.hide()
        lay.addWidget(self.sim_bar)
        self.count_label.setContentsMargins(6, 0, 6, 0)
        lay.addWidget(self.count_label)
        lay.addWidget(self.grid, 1)
        lay.addWidget(bottom_bar)
        self.pp_row.setContentsMargins(6, 0, 6, 0)
        self.pp_note.setContentsMargins(6, 0, 6, 4)
        lay.addLayout(self.pp_row)
        lay.addLayout(self.pp_note)

        self.grid.installEventFilter(self)   # 스페이스 = 크게 보기
        self.grid.itemSelectionChanged.connect(self.show_picked_count)
        self.grid.setSelectionMode(QAbstractItemView.ExtendedSelection)   # Ctrl·Shift 로 여러 장을 골라 한꺼번에 넣기·제외
        # ---- 오른쪽 칸: 위에서 아래로 일의 차례대로 묶는다 — 보기·정리 → 쓰기 → 개정 관리 → 덱에 반영 → 라이브러리 관리
        self.d_thumb = Thumb()
        self.d_thumb.setToolTip(tr("누르면 크게 봅니다 (목록에서는 스페이스 키)"))
        self.d_thumb.clicked.connect(self.preview_grid)
        self.d_shown = QLabel()   # 위 그림이 무엇인지: 최신 / 이 덱에 든 모습 / 누른 Rev
        self.d_shown.setObjectName("muted")
        self.d_shown.setWordWrap(True)
        self.d_shown.setToolTip(tr("아래 개정 이력의 줄을 누르면 그 Rev 의 그림을 봅니다"))
        self.d_title = QLabel(tr("슬라이드를 선택하세요"))
        self.d_title.setObjectName("h1")
        self.d_title.setWordWrap(True)
        self.d_meta = QLabel()
        self.d_meta.setObjectName("muted")
        self.d_meta.setWordWrap(True)
        # 정리: 값이 바로 보이는 작은 표지. 누르면 고친다
        self.b_fav = QPushButton("☆")
        self.b_fav.setObjectName("chip")
        self.b_fav.setToolTip(tr("고른 슬라이드를 즐겨찾기에 넣거나 뺍니다 (Ctrl+D). 왼쪽의 '★ 즐겨찾기'에서 모아 봅니다.\n"
                              "주제별로 묶으려면 목록에서 오른쪽 클릭 → [모음에 넣기]를 쓰세요."))
        self.b_fav.clicked.connect(self.toggle_favorite)
        self.b_category = QPushButton(tr("분류 ✎"))
        self.b_category.setObjectName("chip")
        self.b_category.setToolTip(tr("고른 슬라이드의 분류를 바꿉니다."))
        self.b_category.clicked.connect(self.change_category)
        self.b_notes = QPushButton(tr("키워드·메모 ✎"))
        self.b_notes.setObjectName("chip")
        self.b_notes.clicked.connect(self.edit_notes)
        self.b_role = QPushButton(tr("역할 ✎"))
        self.b_role.setObjectName("chip")
        self.b_role.clicked.connect(lambda: self.picked_ids() and self.role_menu(self.picked_ids()).exec(
            self.b_role.mapToGlobal(QPoint(0, self.b_role.height()))))
        self.b_role.setEnabled(sim.np is not None)
        b_similar = QPushButton(tr("≈ 비슷한 것 보기"))
        b_similar.setObjectName("chip")
        b_similar.setToolTip(tr("이 슬라이드와 내용이 비슷하거나, 덱에서 함께 쓰인 슬라이드를 전체 라이브러리에서 찾아 가까운 순으로 보여 줍니다.\n"
                             "목록에서 오른쪽 클릭 → [비슷한 슬라이드 보기]로도 됩니다."))
        b_similar.setEnabled(sim.np is not None)
        b_similar.clicked.connect(lambda: self.show_similar())
        chips = WrapRow()
        chips.addWidget(self.b_fav)
        chips.addWidget(self.b_category)
        chips.addWidget(self.b_notes)
        chips2 = WrapRow()   # 둘째 줄: 이야기에서의 역할, 비슷한 슬라이드
        chips2.addWidget(self.b_role)
        chips2.gap()
        chips2.addWidget(b_similar)
        # 쓰기: 고른 슬라이드를 덱에 넣는다. 가장 자주 쓰는 [열린 덱에 넣기]만 진하게
        self.b_add = QPushButton(tr("덱 빌더에 추가"))
        self.b_add.setObjectName("accent")
        self.b_add.setToolTip(tr("고른 슬라이드를 덱 빌더의 목록에 넣습니다 (목록에서 더블클릭해도 됩니다)."))
        self.b_add.clicked.connect(self.add_picked_to_recipe)
        b_open = QPushButton(tr("원본 열기"))
        b_open.setToolTip(tr("라이브러리의 원본 파일(1장짜리 PPT)을 PowerPoint 로 엽니다."))
        b_open.clicked.connect(self.open_original)
        self.use_row = WrapRow()
        self.use_row.addWidget(self.b_add)
        self.use_row.addWidget(b_open)
        self.use_note = QVBoxLayout()    # 넓은 창일 때 '넣을 곳' 안내가 오는 곳
        # 개정 관리
        b_cmp_rev = QPushButton(tr("최신과 비교…"))
        b_cmp_rev.setToolTip(tr("개정 이력에서 고른 Rev 와 최신 Rev 를 나란히 놓고 봅니다. 최신 Rev 를 골랐으면 바로 앞 Rev 와 견줍니다."))
        b_cmp_rev.clicked.connect(self.compare_rev)
        b_lineage = QPushButton(tr("계보…"))
        b_lineage.setToolTip(tr("Rev 를 차례로 늘어놓고, 각 Rev 가 지금 어느 덱에 들어 있는지 봅니다."))
        b_lineage.clicked.connect(lambda: self.current_sid() and LineageDialog(self, self.current_sid()).exec())
        b_rev_more = QPushButton("⋯")
        b_rev_more.setObjectName("icon")
        b_rev_more.setToolTip(tr("Rev 를 새 ID 로 분리, 서식 수정을 새 Rev 로, Rev 순서 바꾸기"))
        rev_more = QMenu(b_rev_more)
        rev_more.setToolTipsVisible(True)
        rev_more.addAction(tr("선택한 Rev 를 새 ID 로 분리"), self.split_selected_rev)
        a = rev_more.addAction(tr("서식 수정을 새 Rev 로…"), self.promote_manual)
        a.setToolTip(tr("글꼴·색처럼 서식만 고치면 프로그램이 알아채지 못합니다. 그럴 때 직접 새 Rev 로 올립니다.\n"
                     "라이브러리 원본을 고쳤으면 그대로, 덱에서 고쳤으면 사용처 표에서 그 덱을 고른 뒤 누르세요."))
        a = rev_more.addAction(tr("Rev 순서 바꾸기…"), lambda: self.reorder_revs())
        a.setToolTip(tr("Rev 의 차례를 바꿉니다 (예: 중간에 잘못 끼워 넣은 것을 최신으로). 번호는 새 차례대로 다시 매기고, 덱의 태그는 고쳐 적습니다.\n"
                     "개정 이력의 줄을 오른쪽 클릭 → [이 Rev 를 최신으로 올리기]가 더 빠릅니다."))
        b_rev_more.setMenu(rev_more)
        rev_title = QLabel(tr("개정 이력"))
        rev_title.setObjectName("h2")
        rev_title.setToolTip(tr("줄을 누르면 그 Rev 의 그림, 더블클릭하면 그 Rev 의 파일을 엽니다. 오른쪽 클릭 = 그 Rev 로 할 수 있는 일"))
        rev_head = WrapRow()
        rev_head.addWidget(rev_title)
        rev_head.gap()
        rev_head.addWidget(b_cmp_rev)
        rev_head.addWidget(b_lineage)
        rev_head.addWidget(b_rev_more)
        self.d_revs = table(["Rev", tr("날짜"), tr("출처"), tr("메모")], [44, 86, 0, 110])
        self.rev_files = []
        self.d_revs.itemDoubleClicked.connect(self.open_revision)
        self.d_revs.itemClicked.connect(lambda item: self.show_rev(item.row()))   # 줄을 누르면 그 Rev 의 그림
        self.d_revs.setContextMenuPolicy(Qt.CustomContextMenu)
        self.d_revs.customContextMenuRequested.connect(
            lambda pos: self.d_revs.rowAt(pos.y()) >= 0 and self.rev_menu(self.d_revs.rowAt(pos.y())).exec(self.d_revs.viewport().mapToGlobal(pos)))
        # 덱에 반영: 사용처에서 고르고 → 견주어 보고 → 교체
        self.d_usage_label = QLabel(tr("사용처"))
        self.d_usage_label.setWordWrap(True)   # 긴 안내 글이 오른쪽 칸을 넓히지 않게
        self.d_usage = table([tr("덱"), "#", "Rev", tr("상태"), tr("폴더")], [0, 36, 40, 100, 44])
        self.d_usage.itemDoubleClicked.connect(lambda item: self.open_deck(self.usage_rows[item.row()]["deck"]))
        self.d_usage.setContextMenuPolicy(Qt.CustomContextMenu)
        self.d_usage.customContextMenuRequested.connect(
            lambda pos: self.d_usage.rowAt(pos.y()) >= 0 and self.usage_menu(self.d_usage.rowAt(pos.y())).exec(self.d_usage.viewport().mapToGlobal(pos)))
        self.d_usage.itemSelectionChanged.connect(self.show_swap)
        words = [folder_word(True), folder_word(False), tr("폴더")]
        self.d_usage.setColumnWidth(4, max(44, max(self.d_usage.fontMetrics().horizontalAdvance(x) for x in words) + 18))
        for t in (self.d_revs, self.d_usage):   # 이 두 표는 바탕색이 뜻을 가지므로(이 덱에 든 Rev, 교체 대상) 줄무늬를 넣지 않는다
            t.setAlternatingRowColors(False)
        self.usage_rows = []
        b_stale = QPushButton(tr("교체 대상 모두 선택"))
        b_stale.setToolTip(tr("주황으로 칠한 줄(교체 대상 폴더의 덱에 든 구버전)을 모두 고릅니다."))
        b_stale.clicked.connect(self.select_stale)
        b_cmp_use = QPushButton(tr("바꾸기 전 비교…"))
        b_cmp_use.setToolTip(tr("사용처 표에서 고른 덱에 든 것과 라이브러리 최신을 나란히 놓고 크게 봅니다."))
        b_cmp_use.clicked.connect(self.compare_usage)
        self.b_replace = QPushButton(tr("최신으로 교체"))
        self.b_replace.setObjectName("accent")
        self.b_replace.setToolTip(tr("사용처 표에서 고른 덱의 이 슬라이드를 라이브러리 최신으로 바꿉니다. 바꾸기 전과 후를 먼저 보여 주고 확인을 받습니다.\n"
                                  "PowerPoint 에 열려 있는 덱은 닫지 않고 열린 문서에서 바꿉니다."))
        self.b_replace.clicked.connect(lambda: self.replace_selected())
        usage_buttons = WrapRow()
        usage_buttons.add(b_stale, b_cmp_use, self.b_replace)
        usage_buttons.grow = self.b_replace
        # 교체할지 판단: 사용처에서 고른 덱의 지금 모습 ↔ 교체 후. 고른 것이 없으면 이 슬라이드의 글을 보인다
        self.swap_now, self.swap_new = Thumb(210), Thumb(210)
        for t in (self.swap_now, self.swap_new):
            t.setToolTip(tr("누르면 나란히 놓고 크게 봅니다"))
            t.clicked.connect(self.compare_usage)
        self.swap_now_label, self.swap_new_label = QLabel(), QLabel()
        self.swap_box = QWidget()
        swap = QHBoxLayout(self.swap_box)
        swap.setContentsMargins(0, 0, 0, 0)
        for t, label in ((self.swap_now, self.swap_now_label), (self.swap_new, self.swap_new_label)):
            label.setObjectName("muted")
            label.setWordWrap(True)
            col = QVBoxLayout()
            col.addWidget(t)
            col.addWidget(label)
            swap.addLayout(col, 1)
            if t is self.swap_now:
                arrow = QLabel("→")
                arrow.setObjectName("muted")
                swap.addWidget(arrow)
        self.d_text = QLabel()   # 사용처에서 고른 것이 없을 때: 이 슬라이드의 글
        self.d_text.setObjectName("muted")
        self.d_text.setWordWrap(True)
        self.d_text.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.d_text.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        # 라이브러리 관리: 드물고 되돌리기 번거로운 일은 맨 아래에 눈에 덜 띄게
        b_merge = QPushButton(tr("합치기…"))
        b_merge.setObjectName("quiet")
        b_merge.setToolTip(tr("같은 장표인데 따로 등록된 슬라이드들을 한 슬라이드의 Rev 들로 합칩니다.\n목록에서 Ctrl·Shift 로 둘 이상 고른 뒤 누르세요."))
        b_merge.clicked.connect(self.merge_selected)
        b_remove = QPushButton(tr("라이브러리에서 제외"))
        b_remove.setObjectName("danger")
        b_remove.setToolTip(tr("고른 슬라이드를 라이브러리에서 뺍니다 (파일은 제외 보관으로 옮기고, 덱은 건드리지 않습니다)."))
        b_remove.clicked.connect(self.remove_selected)
        manage = WrapRow()
        manage_label = QLabel(tr("라이브러리 관리"))
        manage_label.setObjectName("muted")
        manage.addWidget(manage_label)
        manage.gap()
        manage.addWidget(b_merge)
        manage.addWidget(b_remove)

        def line():
            f = QFrame()
            f.setObjectName("rule")
            f.setFixedHeight(1)
            return f

        right = QWidget()
        lay = QVBoxLayout(right)
        lay.setSpacing(6)
        lay.addWidget(self.d_thumb)
        lay.addWidget(self.d_shown)
        lay.addWidget(self.d_title)
        lay.addWidget(self.d_meta)
        lay.addLayout(chips)
        lay.addLayout(chips2)
        lay.addLayout(self.use_row)
        lay.addLayout(self.use_note)
        lay.addWidget(line())
        lay.addLayout(rev_head)
        lay.addWidget(self.d_revs)
        lay.addWidget(line())
        lay.addWidget(self.d_usage_label)
        lay.addWidget(self.d_usage)
        lay.addLayout(usage_buttons)
        lay.addWidget(self.swap_box)
        lay.addWidget(self.d_text)
        lay.addStretch(1)
        lay.addWidget(line())
        lay.addLayout(manage)
        scroll = QScrollArea()   # 창이 낮으면 오른쪽 칸만 스크롤한다
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        # 세로 막대는 늘 둔다. 필요할 때만 뜨게 하면, 내용의 높이가 창에 아슬아슬하게 맞을 때 막대가 뜸 → 칸이 좁아짐 → 위 그림(너비에 맞춰 높이가 정해진다)이
        # 낮아짐 → 막대가 사라짐 → 다시 넓어짐이 끝없이 되풀이되어 프로그램이 켜지자마자 꺼진다 (2026-11-23 실제로 그랬다: 표지 줄을 하나 더했더니 딱 그 높이가 됐다)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        scroll.setWidget(right)
        scroll.setMinimumWidth(380)
        self.detail = scroll
        self.place_pp(False)
        self.render_pp()
        self.show_swap()

        split = QSplitter()
        split.addWidget(self.tree)
        split.addWidget(center)
        split.addWidget(scroll)
        split.setSizes([270, 800, 450])
        return split

    def place_pp(self, compact):
        """넣기·찾기 버튼과 '넣을 곳' 안내의 자리. 넓은 창: [열린 덱에 넣기]는 오른쪽 칸의 쓰기 줄 맨 앞, [PPT 에서 찾기]는 검색창 옆.
        좁은 창(오른쪽 칸이 없다): 둘 다 목록 바로 아래."""
        for lay in (self.pp_row, self.use_row, self.search_row):
            lay.removeWidget(self.b_insert)
            lay.removeWidget(self.b_find)
        for lay in (self.pp_note, self.use_note):
            lay.removeWidget(self.pp_label)
        if compact:
            self.pp_row.insertWidget(0, self.b_insert)
            self.pp_row.insertWidget(1, self.b_find)
            self.pp_note.addWidget(self.pp_label)
        else:
            self.use_row.insertWidget(0, self.b_insert, 1)
            self.search_row.insertWidget(1, self.b_find)
            self.use_note.addWidget(self.pp_label)

    def show_picked_count(self):
        """여러 장을 골랐으면 넣기 버튼에 장 수를 적는다 (오른쪽 칸은 한 장만 보여 주므로)."""
        n = len(self.picked_ids())
        more = tr(" ({n}장)").format(n=n) if n > 1 else ""
        self.b_insert.setText(tr("▶ 열린 덱에 넣기") + more)
        self.b_add.setText(tr("덱 빌더에 추가") + more)

    def add_picked_to_recipe(self):
        """고른 슬라이드를 모두 덱 빌더에 넣는다 (목록의 순서대로)."""
        ids = self.picked_ids() or ([self.current_sid()] if self.current_sid() else [])
        for sid in ids:
            self.add_to_recipe(sid, switch=False)
        if ids:
            self.statusBar().showMessage(tr("덱 빌더에 {0}장 추가").format(len(ids)), 4000)

    def is_pp_open(self, deck):
        """그 덱이 지금 PowerPoint 에 열려 있는가 (마지막으로 물어본 결과)."""
        return any(slidelib.same_file(deck, o) for o in self.pp_open)

    def show_swap(self):
        """사용처 표에서 최신이 아닌 덱을 골랐으면 그 덱의 지금 모습과 교체 후(라이브러리 최신)를 나란히 보인다. 아니면 이 슬라이드의 글."""
        sid = self.current_sid()
        picked = [self.usage_rows[i] for i in sorted({x.row() for x in self.d_usage.selectedIndexes()}) if i < len(self.usage_rows)]
        pair = next((p for p in (self.usage_pair(u["deck"], u["index"]) for u in picked) if p), None) if sid else None
        self.swap_box.setVisible(bool(pair))
        self.d_text.setVisible(not pair)
        if not pair:
            text = " ".join((self.slide_text(sid) or "").split()) if sid and sid in self.slides else ""
            self.d_text.setText((tr("본문  ") + text[:600] + ("…" if len(text) > 600 else "")) if text else "")
            return
        u = next(u for u in picked if self.usage_pair(u["deck"], u["index"]))
        self.swap_now_label.setText(tr("지금 · {0} #{1}\n{2}").format(Path(u['deck']).name, u['index'], pair['left']['label']))
        self.swap_new_label.setText(tr("교체 후\n{0}").format(pair['right']['label']))
        key = (sid, u["deck"], u["index"])
        self.swap_key = key

        def draw():
            if getattr(self, "swap_key", None) != key:
                return
            for t, side in ((self.swap_now, pair["left"]), (self.swap_new, pair["right"])):
                p, _ = self.side_image(side)
                t.show_image(p, tr("그림을 만드는 중…") if side["source"] else tr("그림 없음"))

        draw()
        need = [s for s in (pair["left"], pair["right"]) if not self.side_image(s)[0]]
        if need:
            self.render(need, draw)


    def tree_items(self):
        out, stack = [], [self.tree.topLevelItem(i) for i in range(self.tree.topLevelItemCount())]
        while stack:
            item = stack.pop()
            out.append(item)
            stack += [item.child(i) for i in range(item.childCount())]
        return out

    @staticmethod
    def node_key(item):
        """트리의 한 줄을 가리키는 열쇠. 다시 그린 뒤에도 고른 줄과 펼친 상태를 되찾는 데 쓴다."""
        d = item.data(0, SID)
        return tuple(d) if d else ("root", item.text(0).split("  ")[0])

    def fill_tree(self):
        keep = self.node_key(self.tree.currentItem()) if self.tree.currentItem() else None
        if self.tree.topLevelItemCount():   # 펼쳐 둔 폴더는 다시 그린 뒤에도 펼쳐 둔다
            self.tree_open = {self.node_key(i) for i in self.tree_items() if i.isExpanded()}
        self.tree.blockSignals(True)
        self.tree.clear()
        v = list(self.slides.values())
        nodes = [(tr("전체 슬라이드  {0}").format(len(v)), None),
                 (tr("여러 덱에서 쓰이는 것  {0}").format(sum(s['decks'] >= 2 for s in v)), ("multi",)),
                 (tr("한 덱에서만 쓰이는 것  {0}").format(sum(s['decks'] == 1 for s in v)), ("single",)),
                 (tr("구버전이 쓰이고 있는 것  {0}").format(sum(bool(s['stale']) for s in v)), ("stale",)),
                 (tr("최근 1달 안에 개정한 것  {0}").format(sum(self.is_recent(s) for s in v)), ("recent",))]
        if self.same_title:
            nodes.append((tr("제목이 같은데 따로 등록된 것  {0}").format(sum(self.title_key(s) in self.same_title for s in v)), ("same_title",)))
        if any(not s["decks"] for s in v):
            nodes.insert(3, (tr("어느 덱에도 없는 것  {0}").format(sum(not s['decks'] for s in v)), ("unused",)))
        odd = sum(self.ratio(s) not in ("16:9", "") for s in v)
        if odd:
            nodes.append((tr("화면비가 16:9 가 아닌 것  {odd}").format(odd=odd), ("ratio",)))
        nodes.insert(1, (tr("★ 즐겨찾기  {0}").format(len(self.fav)), ("fav",)))
        for text, view in nodes:
            item = QTreeWidgetItem([text])
            item.setData(0, SID, view)
            self.tree.addTopLevelItem(item)
        for title, kind, entries in ((tr("모음"), "group", [(n, len(ids)) for n, ids in sorted(self.groups.items()) if n != sdb.FAVORITE]),
                                     (tr("키워드"), "keyword", sorted(self.keywords.items()))):
            if entries:   # 만든 것이 있을 때만 보인다
                root = QTreeWidgetItem([title])
                self.tree.addTopLevelItem(root)
                for name, n in entries:
                    item = QTreeWidgetItem([f"{name}  {n}"])
                    item.setData(0, SID, (kind, name))
                    root.addChild(item)
        if sim.np is not None:   # 역할: 덱의 이야기에서 맡는 자리. 사용자가 정한 것 + 제안 (제안은 괄호 안에 따로 센다)
            root = QTreeWidgetItem([tr("역할")])
            root.setToolTip(0, tr("덱의 이야기에서 그 장이 맡는 자리입니다. 오른쪽 칸의 [역할 ✎]이나 오른쪽 클릭으로 정합니다.\n"
                               "(제안 N) = 아직 정하지 않았지만 제목의 낱말이나 가까운 슬라이드를 보고 프로그램이 짐작한 것"))
            self.tree.addTopLevelItem(root)
            roles = collections.Counter(self.role_of(sid) for sid in self.slides)
            for name, label, _ in sim.ROLES + [("", tr("정하지 않음"), "")]:
                sure, maybe = roles[(name, True)], roles[(name, False)]
                item = QTreeWidgetItem([f"{label}  {sure + maybe}" + (tr(" (제안 {maybe})").format(maybe=maybe) if maybe and name else "")])
                item.setData(0, SID, ("role", name))
                root.addChild(item)
            if self.shapes:
                root = QTreeWidgetItem([tr("형태")])
                root.setToolTip(0, tr("슬라이드가 무엇으로 이루어졌는지 파일에서 읽어 자동으로 나눈 것입니다 (표가 있으면 표, 차트가 있으면 차트, 글이 적고 그림이 있으면 그림·화면)"))
                self.tree.addTopLevelItem(root)
                kinds = collections.Counter(self.shapes.get(sid) for sid in self.slides)
                for name in sim.SHAPES:
                    if kinds[name]:
                        item = QTreeWidgetItem([f"{tr(name)}  {kinds[name]}"])
                        item.setData(0, SID, ("shape", name))
                        root.addChild(item)
        root = QTreeWidgetItem([tr("분류")])
        self.tree.addTopLevelItem(root)
        counts = {}
        for s in v:
            counts[s["category"]] = counts.get(s["category"], 0) + 1
        for name, n in sorted(counts.items()):
            item = QTreeWidgetItem([f"{name}  {n}"])
            item.setData(0, SID, ("category", name))
            root.addChild(item)

        # 폴더 · 파일: 스캔 폴더 아래의 폴더 구조 그대로 보여 준다.
        # 폴더를 고르면 그 안(하위 폴더 포함)의 모든 덱에 쓰인 슬라이드, 파일을 고르면 그 덱의 슬라이드가 덱의 순서대로 나온다
        files_root = QTreeWidgetItem([tr("폴더 · 파일")])
        files_root.setToolTip(0, tr("✎ = 교체 대상 폴더(덱을 고쳐도 되는 곳). 폴더를 오른쪽 클릭해 넣고 뺍니다\n"
                                 "☁ = OneDrive 에만 있어 아직 못 읽은 PPT. 오른쪽 클릭으로 이 PC 에 받으면 읽습니다"))
        self.tree.addTopLevelItem(files_root)
        self.folder_decks, self.folder_sids, self.folder_cloud = {}, {}, {}
        scan_roots = sorted((Path(f) for f in self.cfg["scan_folders"]), key=lambda f: len(str(f)), reverse=True)
        folders = {}

        def folder_item(folder, top):
            key = str(folder)
            if key not in folders:
                item = QTreeWidgetItem([folder.name])
                item.setData(0, SID, ("folder", key))
                (files_root if folder == top else folder_item(folder.parent, top)).addChild(item)
                folders[key] = item
                self.folder_decks[key], self.folder_cloud[key] = [], []
            return folders[key]

        # 읽은 덱과, OneDrive 에만 있어 못 읽은 PPT(☁)를 한 줄로 세워 경로 순서대로 넣는다 (☁ 만 든 새 폴더도 트리에 나온다)
        for path, kind in sorted([(p, "deck") for p in self.deck_slides] + [(p, "cloud") for p in self.cloud if p not in self.deck_slides]):
            f = Path(path)
            top = next((r for r in scan_roots if f.is_relative_to(r)), None)
            if top is None:
                continue
            if kind == "deck":
                item = QTreeWidgetItem([f"{f.stem}  {self.deck_info[path]['used']}"])   # 목록의 칸 수와 같게 (같은 ID 가 두 장이면 둘로 센다)
            else:
                item = QTreeWidgetItem([f"☁ {f.stem}" + (tr("  (받는 중)") if path in self.cloud_wait else "")])
                item.setForeground(0, QColor(C["faint"]))
                item.setToolTip(0, tr("{path}\nOneDrive 에만 있어 아직 못 읽은 PPT ({0})\n더블클릭·오른쪽 클릭 = 이 PC 로 받아서 읽기").format(human_size(self.cloud[path]), path=path))
            item.setData(0, SID, (kind, path))
            folder_item(f.parent, top).addChild(item)
            folder = f.parent
            while True:   # 위쪽 폴더들에도 넣는다
                (self.folder_decks if kind == "deck" else self.folder_cloud)[str(folder)].append(path)
                if folder == top:
                    break
                folder = folder.parent
        for key in folders:
            self.folder_sids[key] = {sid for d in self.folder_decks[key] for sid in self.deck_slides[d]}
        self.mark_update_folders()

        first = self.tree_open is None   # 처음에는 분류와 스캔 폴더 바로 아래까지만 펼친다
        for item in self.tree_items():
            key = self.node_key(item)
            if first:
                item.setExpanded(key[0] == "root" or (key[0] == "folder" and item.parent() is files_root))
            else:
                item.setExpanded(key in self.tree_open)
        self.tree.blockSignals(False)
        # 보던 곳으로 바로 돌아간다 ('전체 슬라이드'를 거치면 목록을 한 번 더 그리고, 덱 보기에서 고른 장의 번호를 잃는다)
        back = next((item for item in self.tree_items() if keep and self.node_key(item) == keep), None)
        self.tree.setCurrentItem(back or self.tree.topLevelItem(0))

    def mark_update_folders(self):
        """'폴더 · 파일'의 줄에 교체 대상 표시를 붙인다. 직접 정한 폴더에는 ✎, 그 아래의 폴더·덱은 풍선 도움말로 알린다."""
        roots = sdb.update_roots(self.cfg)
        for item in self.tree_items():
            d = tuple(item.data(0, SID) or ())
            if not d or d[0] not in ("folder", "deck"):
                continue
            path = Path(d[1])
            owner = next((r for r in roots if path.is_relative_to(r)), None)
            where = "" if owner is None else (tr("\n✎ 교체 대상: 태그를 적고 구버전 슬라이드를 바꿀 수 있는 곳")
                                               + ("" if owner == path else tr(" (상위 폴더 '{0}' 에서 정함)").format(owner.name)))
            if d[0] == "deck":
                item.setToolTip(0, tr("{0}\n더블클릭 = 파일 열기{where}").format(d[1], where=where))
            else:
                cloud = self.folder_cloud.get(d[1], [])
                item.setText(0, f"{path.name}  {len(self.folder_sids.get(d[1], ()))}" + ("  ✎" if owner == path else "")
                             + (f"  ☁{len(cloud)}" if cloud else ""))
                item.setToolTip(0, d[1] + (where or tr("\n읽기만 하는 폴더")) + tr("\n오른쪽 클릭 = 교체 대상에 넣기·빼기")
                                + (tr("\n☁ OneDrive 에만 있어 아직 못 읽은 PPT {0}개 — 오른쪽 클릭으로 이 PC 에 받으면 읽습니다").format(len(cloud)) if cloud else ""))

    def fill_grid(self):
        if not hasattr(self, "grid"):
            return
        view = self.tree.currentItem().data(0, SID) if self.tree.currentItem() else None
        view = tuple(view) if view else None
        sim_view = self.similar if self.similar and "ids" in self.similar else None   # 비슷한 슬라이드·뜻으로 찾기의 결과 (전체 라이브러리에서)
        if sim_view:
            view = None
        kind = "similar" if sim_view else view[0] if view else None
        deck = view[1] if kind == "deck" else None
        query = "" if sim_view and sim_view["kind"] == "query" else self.search.text()   # 뜻으로 찾기의 검색어는 거르는 데 쓰지 않는다
        if kind == "similar":     # 가까운 순. 뜻으로 찾기는 글자가 그대로 맞는 것을 앞에 둔다
            order = [sid for sid in sim_view["ids"] if sid in self.slides]
            if sim_view["kind"] == "query":
                exact = [sid for sid in self.slides if self.matches(sid, sim_view["q"])]
                order = [sid for sid in order if sid in set(exact)] + [sid for sid in exact if sid not in set(order)] \
                    + [sid for sid in order if sid not in set(exact)]
        elif kind == "deck":      # 그 덱의 순서대로
            order = self.deck_slides.get(deck, [])
        elif kind == "folder":    # 폴더 안의 덱 순서대로, 같은 슬라이드는 한 번만
            order = list(dict.fromkeys(sid for d in self.folder_decks.get(view[1], []) for sid in self.deck_slides[d]))
        elif kind == "same_title":   # 제목이 같은 것끼리 나란히
            order = sorted(self.slides, key=lambda sid: (self.title_key(self.slides[sid]), self.slides[sid]["date"] or "", sid))
        elif kind in ("fav", "group"):   # 담은 순서대로
            order = self.groups.get(sdb.FAVORITE if kind == "fav" else view[1], [])
        elif kind == "cloud":     # OneDrive 에만 있어 아직 못 읽은 PPT: 보여 줄 슬라이드가 없다
            order = []
        else:
            order = self.slides
        keep = self.current_sid()
        # 같은 덱을 다시 그릴 때는 고른 장의 번호를 지킨다 (새 ID 로 만들면 ID 가 바뀌어도 같은 장이 골라져 있도록)
        cur = self.grid.currentItem()
        keep_at = cur.data(SID + 2)[0] if cur is not None and cur.data(SID + 2) and deck and getattr(self, "grid_deck", None) == deck else None
        self.grid_deck = deck
        hit = {sid: self.matches(sid, query, view) for sid in dict.fromkeys(order)}
        if kind == "deck":   # 덱 보기는 장마다 한 칸: 같은 ID 가 두 장이면 (복제해서 고친 장 등) 두 칸으로 따로 보인다
            entries = [(sid, (i, st, rev)) for i, sid, st, rev in self.deck_info.get(deck, {}).get("occ", []) if hit.get(sid)]
        else:
            entries = [(sid, None) for sid in order if hit[sid]]
        mode = self.sort.currentIndex()   # 기본 순서가 아니면 그 위에 다시 놓는다 (같은 값끼리는 원래 순서를 지킨다)
        if mode == 1:
            entries.sort(key=lambda e: self.slides[e[0]]["date"] or "", reverse=True)
        elif mode == 2:
            entries.sort(key=lambda e: self.slides[e[0]]["decks"], reverse=True)
        elif mode == 3:
            entries.sort(key=lambda e: self.last_used.get(e[0], ""), reverse=True)
        elif mode == 4:
            entries.sort(key=lambda e: self.title_key(self.slides[e[0]]) or chr(0x10FFFF))   # 제목이 없는 것은 맨 뒤로
        elif mode == 5:
            entries.sort(key=lambda e: self.disk.get(e[0], 0), reverse=True)
        ids = list(dict.fromkeys(sid for sid, _ in entries))
        pages = []
        if kind == "deck":   # 라이브러리에 없는 장(표지·간지·제외·미등록)도 회색 칸으로 보이고 까닭을 띠로 붙인다
            q = self.search.text().strip().lower()
            pages = [p for p in self.deck_pages(deck)
                     if not q or q in p["title"].lower() or q in p["text"] or q in p["reason"] or q in p["label"].lower() or q in f"#{p['index']}"]
            extra = [(None, p) for p in pages]
            # 덱의 순서일 때는 제자리에 끼우고, 다른 순서일 때는 맨 뒤에 덱의 순서대로 둔다
            entries = sorted(entries + extra, key=lambda e: (e[1]["index"] if e[0] is None else e[1][0])) if mode == 0 else entries + extra
        held = {}
        if kind == "folder":   # 이 폴더의 덱들에 든 모습: 여러 덱에 다르게 들었으면 손봐야 할 쪽을 보인다 (충돌 > 덱에서 고침 > 구버전 > 최신)
            rank = {"충돌": 3, "로컬수정": 2, "구버전": 1}
            for d in self.folder_decks.get(view[1], []):
                for _, sid, st, rev in self.deck_info.get(d, {}).get("occ", []):
                    if sid not in held or rank.get(st, 0) > rank.get(held[sid][0], 0):
                        held[sid] = (st, rev)
        self.grid.blockSignals(True)
        self.grid.clear()
        for sid, occ in entries:
            self.grid.addItem(self.page_card(occ) if sid is None else self.card(sid, deck=deck, occ=occ, held=held.get(sid)))
        if kind == "role" and view[1]:   # 역할 보기: 아직 제안일 뿐인 칸에는 표시를 붙인다
            for i in range(self.grid.count()):
                item = self.grid.item(i)
                if not self.role_of(item.data(SID))[1]:
                    first, _, rest = item.text().partition("\n")
                    item.setText(tr("{first}   제안?\n{rest}").format(first=first, rest=rest))
        if sim_view:   # 칸의 첫 줄에 가까운 까닭을 적는다 (내용 %, 같은 덱, 바로 뒤)
            for i in range(self.grid.count()):
                item = self.grid.item(i)
                sid = item.data(SID)
                why = sim_view["why"].get(sid, tr("글자 일치"))
                item.setText(("★ " if sid in self.fav else "") + f"{sid}  ·  {why}\n" + item.text().partition("\n")[2])
                same = sim_view.get("same", {}).get(sid)
                item.setToolTip(item.toolTip() + f"\n≈ {why}" + (
                    tr("\n같은 장표인데 따로 등록된 것 (글이 거의 같아 숨김): ") + ", ".join(same[:12]) + (" …" if len(same) > 12 else "")
                    + tr("\n왼쪽의 '제목이 같은데 따로 등록된 것'에서 모아 보고 합칠 수 있습니다") if same else ""))
        self.grid.blockSignals(False)
        if kind == "deck":   # 아직 없는 그림(라이브러리에 없는 장, 구버전 Rev, 덱에서 고친 모습)을 배경에서 만든다
            jobs = [self.page_job(p) for p in pages]
            for sid, occ in entries:
                if sid and occ[1] != "최신":
                    thumb, job = self.occ_thumb(sid, deck, occ)
                    if job and not thumb.exists():
                        jobs.append(job)
            self.render_missing(deck, jobs)
        note = tr("{0}개 · 더블클릭하면 덱 빌더에 추가됩니다 · 스페이스 = 크게 보기 · 주황색 = 구버전이 어딘가에서 쓰이는 중 · 칸 오른쪽 위 = Rev 의 수").format(self.grid.count())
        if kind == "deck" and deck in self.deck_info:
            info = self.deck_info[deck]
            old = sum(1 for _, _, st, _ in info["occ"] if st != "최신")
            copied = sum(1 for p, _ in self.copied if p == deck)
            why = collections.Counter(p["label"] for p in self.deck_pages(deck))
            note = (tr("{0}장 · ").format(self.grid.count()) + (tr("덱의 순서대로") if mode == 0 else tr("라이브러리에 없는 장은 맨 뒤")) + tr(" · 이 파일 {0}장 중 {1}장이 라이브러리에 있음").format(info['count'], info['used'])
                    + (tr(" · 없는 {0}장은 회색 칸 (").format(sum(why.values())) + ", ".join(f"{k} {v}" for k, v in why.most_common()) + ")" if why else "")
                    + (tr(" · 최신이 아닌 것 {old}장(주황색)").format(old=old) if old else tr(" · 모두 최신"))
                    + (tr("\n복제 후 수정? {copied}장: 복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기]").format(copied=copied) if copied else ""))
        elif kind == "role":
            maybe = sum(1 for sid in ids if not self.role_of(sid)[1])
            note = (tr("{0}개 · 역할 '{1}'").format(self.grid.count(), sim.ROLE_LABEL.get(view[1], tr('정하지 않음')))
                    + (tr(" · 그중 {maybe}개는 제안 (칸에 '제안?') — 맞는 것을 골라(Ctrl+A = 모두) 오른쪽 클릭 → 역할 → [제안대로 확정], 틀린 것은 다른 역할로 바꾸거나 [역할 없음]").format(maybe=maybe) if maybe and view[1] else "")
                    + (tr(" · 골라서 오른쪽 클릭 → 역할 로 정합니다") if not view[1] else ""))
        elif kind == "shape":
            note = tr("{0}개 · 형태 '{1}' (파일에서 자동으로 읽은 것) · 더블클릭하면 덱 빌더에 추가됩니다").format(self.grid.count(), tr(view[1]))
        elif kind == "similar" and sim_view["kind"] == "slide":
            hidden = sum(len(x) for x in sim_view.get("same", {}).values())
            note = (tr("{0}개 · 가까운 순 (첫 칸이 기준 슬라이드) · 내용 % = 글이 비슷한 정도 · 같은 덱 = 함께 든 덱 수 · 바로 뒤 = 기준 슬라이드의 다음 장으로 쓰인 횟수").format(self.grid.count())
                    + (tr(" · 같은 장표 +N = 따로 등록됐지만 글이 거의 같아 가장 최근 것만 보인 것 (모두 {hidden}개 숨김, 칸에 마우스를 올리면 ID)").format(hidden=hidden) if hidden else ""))
        elif kind == "similar":
            note = tr("{0}개 · 글자가 그대로 맞는 것 먼저, 그다음 뜻이 가까운 순 (뜻 % = 검색어와 가까운 정도) · 전체 라이브러리에서").format(self.grid.count())
        elif kind in ("fav", "group"):
            note = (tr("{0}개 · ").format(self.grid.count()) + (tr("즐겨찾기") if kind == "fav" else tr("모음 '{0}'").format(view[1])) + tr(" · 담은 순서대로 · "
                    "오른쪽 클릭으로 넣고 뺍니다 · 더블클릭하면 덱 빌더에 추가됩니다 · 스페이스 = 크게 보기"))
        elif kind == "ratio":
            note = (tr("{0}개 · 크기가 16:9 가 아닌 슬라이드입니다 (제목 줄 끝에 4:3, A4 등으로 표시) · 16:9 덱에 넣으면 PowerPoint 가 크기를 맞추면서 배치가 조금 달라질 수 있습니다").format(self.grid.count()))
        elif kind == "same_title":
            note = (tr("{0}개 · 제목이 같은 것끼리 나란히 놓았습니다 (날짜순) · 같은 장표의 옛 버전·새 버전이면 Ctrl 로 함께 골라 오른쪽의 [합치기…]를 누르세요").format(self.grid.count()))
        elif kind == "folder":
            note = tr("{0}개 · 이 폴더(하위 폴더 포함)의 덱 {1}개에 쓰인 슬라이드 · 번호 옆 = 이 폴더에 든 것의 상태 · 오른쪽 = 그 Rev 를 쓰는 곳의 수").format(self.grid.count(), len(self.folder_decks.get(view[1], [])))
            cloud = self.folder_cloud.get(view[1], [])
            if cloud:
                note += (tr("\n☁ OneDrive 에만 있어 아직 못 읽은 PPT {0}개 ({1}) · 폴더를 오른쪽 클릭 → [이 PC 로 받기]. 다 받으면 자동으로 읽어 여기에 나옵니다").format(len(cloud), human_size(sum(self.cloud.get(p, 0) for p in cloud))))
        elif kind == "cloud":
            note = (tr("☁ {0} ({1}) · OneDrive 에만 있어 이 PC 에 내용이 없으므로 아직 읽지 않았습니다").format(Path(view[1]).name, human_size(self.cloud.get(view[1], 0)))
                    + (tr(" · 지금 받는 중입니다. 다 받으면 자동으로 읽습니다") if view[1] in self.cloud_wait
                       else tr("\n더블클릭하거나 오른쪽 클릭 → [이 PC 로 받아서 읽기]. 다 받으면 자동으로 읽어 덱으로 나옵니다")))
        if mode == 5:   # 용량을 줄이려고 고를 때 보탬이 되도록, 지금 보이는 것의 합계를 함께 적는다
            note += (tr("\n용량 큰 순 · 보이는 {0}개 합계 {1} · 골라서 Del = 라이브러리에서 제외 (용량은 [제외한 슬라이드…]에서 완전히 삭제해야 줄어듭니다)").format(len(ids), human_size(sum(self.disk.get(sid, 0) for sid in ids))))
        q = self.search.text().strip().lower()
        hits = [d for d in self.deck_stats if q and q in d[0].lower()]
        if hits:   # 검색어가 파일 이름이면, 그 파일의 슬라이드 중 몇 장이 라이브러리에 있는지 알려 준다
            note += tr("\n검색어가 들어간 파일:  ") + "  /  ".join(
                tr("{0} — {1}장 중 {2}장이 라이브러리에 있음").format(Path(d[0]).name, d[1], d[2]) + (tr(" (표지·간지 등 {0}장은 등록하지 않음)").format(d[3]) if d[3] else "")
                for d in hits[:3])
            note += tr("  외 {0}개").format(len(hits) - 3) if len(hits) > 3 else ""
        if self.compact and not sim_view:   # 좁은 창에서는 왼쪽 트리가 보이지 않으므로 지금의 보기 이름을 함께 적는다
            name = self.tree.currentItem().text(0).rsplit("  ", 1)[0] if self.tree.currentItem() else ""
            note = tr("{name} · {0}개 · 더블클릭 = 열린 덱에 넣기 · 스페이스 = 크게 보기").format(self.grid.count(), name=name)
        self.count_label.setText(note)
        rows = [i for i in range(self.grid.count()) if keep_at is not None and self.grid.item(i).data(SID + 2)[0] == keep_at] \
            or [i for i in range(self.grid.count()) if keep is not None and self.grid.item(i).data(SID) == keep]
        if rows:
            self.grid.setCurrentRow(rows[0])
            self.grid.scrollToItem(self.grid.item(rows[0]))
            return
        if self.grid.count():
            self.grid.setCurrentRow(0)
        else:
            self.show_detail(None)

    # ---------- 비슷한 슬라이드 · 뜻으로 찾기 ----------

    def sim_start(self, fn, finished, progress=None):
        """비슷한 슬라이드 준비·찾기를 배경에서 돌린다. 스캔·교체·PowerPoint 확인의 차례(self.tasks)와는 따로 센다."""
        task = Task(fn)
        task.light = True
        task.done.connect(finished)
        if progress:
            task.progress.connect(progress)
        task.finished.connect(lambda: self.sim_tasks.remove(task))
        self.sim_tasks.append(task)
        task.start()
        return task

    def prepare_similar(self):
        """색인을 지금의 대장에 맞춰 다시 만들고, 없는 벡터를 만든다 (모델이 있을 때). 스캔·폴더 옮기기 중에는 미룬다."""
        if sim.np is None or getattr(self, "closing", False):
            return
        if self.sim_tasks or self.moving or self.scanning:
            return self.sim_timer.start()
        cfg, embedder = self.cfg, self.sim_embedder
        stop = lambda: getattr(self, "closing", False) or self.moving or self.scanning
        self.sim_embedding = True

        def work(task):
            index, emb = sim.Index(cfg), embedder
            if emb is None and sim.runtime_ready() and sim.model_ready(cfg):
                try:
                    emb = sim.Embedder(cfg)
                except Exception:
                    traceback.print_exc()   # 모델 파일이 깨졌으면 글자 유사도만 쓴다
            if emb is not None and index.pending():
                index.embed_pending(emb, lambda done, total: task.progress.emit(tr("비슷한 슬라이드 찾기 준비 중 {done}/{total}").format(done=done, total=total)), stop)
            return index, emb, index.guess_roles(), dict(index.load_shapes(stop))

        def done(result, error):
            self.sim_embedding = False
            self.sim_state.setText("")
            if error or cfg is not self.cfg:   # 실패했거나 그사이 라이브러리가 바뀌었다: 다음에 다시
                return
            first = self.sim_index is None
            self.sim_index, self.sim_embedder, guess, shapes = result
            if first or guess != self.guess:
                QTimer.singleShot(0, self.refresh_next)   # 덱 빌더의 추천 (아래에서 역할 제안을 바꾼 뒤에)
            if (guess, shapes) != (self.guess, self.shapes):   # 역할 제안·형태가 달라졌으면 트리의 수와 오른쪽 칸을 맞춘다
                self.guess, self.shapes = guess, shapes
                ids = self.picked_ids()
                self.fill_tree()
                view = self.tree.currentItem().data(0, SID) if self.tree.currentItem() else None
                if view and view[0] in ("role", "shape") and not self.similar:
                    self.fill_grid()
                    self.reselect(ids)
                self.show_current()
            if self.similar:
                self.refresh_similar()

        self.sim_start(work, done, self.sim_state.setText)

    def show_similar(self, sid=None):
        """그 슬라이드와 내용이 비슷하거나 덱에서 함께 쓰인 슬라이드를 목록에 가까운 순으로 보인다."""
        sid = sid or self.current_sid()
        if not sid or sim.np is None:
            return
        self.tabs.setCurrentIndex(0)
        self.search.blockSignals(True)   # 검색어가 남아 있으면 결과를 또 거르게 되므로 비운다
        self.search.clear()
        self.search.blockSignals(False)
        self.similar = {"kind": "slide", "sid": sid}
        self.refresh_similar()

    def refresh_similar(self):
        """지금의 색인으로 결과를 다시 구해 목록에 보인다. 색인이 아직 없으면 준비되는 대로 다시 불린다."""
        v = self.similar
        if not v:
            return
        index = self.sim_index
        if index is None:
            if not self.sim_tasks and not self.sim_timer.isActive():
                self.sim_timer.start(0)
        elif v["kind"] == "slide":
            found, base_same = index.related(v["sid"])   # 따로 등록됐지만 같은 장표인 것은 가장 최근 것 하나만 온다
            v["ids"] = [v["sid"]] + [sid for sid, _, _ in found]
            v["why"] = dict({sid: sim.why_text(why) for sid, _, why in found},
                            **{v["sid"]: tr("기준") + (tr(" · 같은 장표 +{0}").format(len(base_same)) if base_same else "")})
            v["same"] = dict({sid: why["same"] for sid, _, why in found}, **{v["sid"]: base_same})
        else:
            return self.run_meaning_search()
        self.show_sim_bar()
        self.fill_grid()
        if v["kind"] == "slide":
            self.reselect([v["sid"]])

    def run_meaning_search(self):
        """뜻으로 찾기: 검색어의 벡터를 만들어 견준다 (배경에서 수십 ms). 그사이 검색어가 바뀌었으면 버린다."""
        v, index, embedder = self.similar, self.sim_index, self.sim_embedder
        if not v or v["kind"] != "query" or index is None:
            return self.show_sim_bar()
        q = v["q"]

        def done(found, error):
            if error or self.similar is not v:
                return
            v["ids"] = [sid for sid, _ in found]
            v["why"] = {sid: tr("뜻 {0}%").format(round(score * 100)) for sid, score in found}
            self.show_sim_bar()
            keep = self.picked_ids()
            self.fill_grid()
            self.reselect(keep)

        self.sim_start(lambda task: index.search(q, embedder), done)

    def search_changed(self, *_):
        q = self.search.text().strip()
        if self.b_meaning.isChecked() and q and sim.np is not None:
            self.similar = {"kind": "query", "q": q}   # 결과가 오기 전까지는 글자로 찾은 것을 보인다
            self.query_timer.start()
        elif self.similar and self.similar["kind"] == "query":
            self.similar = None
        self.show_sim_bar()
        self.fill_grid()

    def meaning_toggled(self, on):
        self.settings["meaning"] = bool(on)
        self.save_settings()
        self.search_changed()

    def tree_changed(self, *_):
        """왼쪽 트리에서 다른 보기를 골랐다: 비슷한 슬라이드 보기는 닫는다."""
        if self.similar and self.similar["kind"] == "slide":
            self.similar = None
            self.show_sim_bar()
        self.fill_grid()

    def close_similar(self):
        v, self.similar = self.similar, None
        if v and v["kind"] == "query":   # 뜻으로 찾기는 검색어를 지우는 것이 닫는 것이다
            self.search.clear()
        self.show_sim_bar()
        self.fill_grid()
        if v and v["kind"] == "slide":
            self.reselect([v["sid"]])

    def show_sim_bar(self):
        """목록 위의 띠: 무엇과 비슷한 것을 보는 중인지, 그리고 임베딩 모델의 사정."""
        v = self.similar
        if not v:
            return self.sim_bar.hide()
        text = (tr("≈ {0} 와 비슷하거나 함께 쓰인 슬라이드").format(v['sid']) if v["kind"] == "slide" else tr("≈ 뜻으로 찾기: {0}").format(v['q']))
        index, need_model = self.sim_index, False
        if index is None:
            text += tr("  ·  준비하는 중…")
        elif not sim.runtime_ready():
            text += tr("  ·  onnxruntime·tokenizers 가 설치되지 않아 글자가 비슷한 것과 함께 쓰인 기록만으로 찾습니다")
        elif not sim.model_ready(self.cfg):
            text += tr("  ·  임베딩 모델이 없어 글자가 비슷한 것과 함께 쓰인 기록만으로 찾습니다")
            need_model = True
        elif self.sim_embedder is None or index.pending():
            text += tr("  ·  벡터를 만드는 중 (남은 {0}장은 글자가 비슷한 정도만 봅니다)").format(index.pending())
        self.sim_label.setText(text)
        self.b_model.setVisible(need_model)
        self.sim_bar.show()

    def download_model(self):
        """임베딩 모델을 이 PC 에 내려받는다 (사용자가 눌렀을 때만). 슬라이드의 내용은 어디로도 보내지 않는다."""
        if any(getattr(t, "downloading", False) for t in self.sim_tasks):
            return
        folder = sim.model_dir(self.cfg)
        if QMessageBox.question(self, tr("임베딩 모델 받기"),
                                tr("뜻이 가까운 슬라이드를 찾는 데 쓰는 모델을 내려받습니다.\n\n모델  multilingual-e5-small (MIT 라이선스), 약 {0:.0f}MB\n받는 곳  huggingface.co/intfloat/multilingual-e5-small\n저장할 곳  {folder}\n\n모델은 이 PC 안에서만 돌며, 슬라이드의 내용은 밖으로 보내지 않습니다.\n받을까요?").format(sim.model_size() / 1e6, folder=folder)) != QMessageBox.Yes:
            return
        cfg = self.cfg
        self.b_model.setEnabled(False)

        def done(_, error):
            self.b_model.setEnabled(True)
            self.sim_state.setText("")
            if error:
                return QMessageBox.warning(self, tr("임베딩 모델 받기"), tr("받지 못했습니다.\n{error}").format(error=error))
            self.show_sim_bar()
            self.sim_timer.start(0)   # 벡터를 만들기 시작한다

        task = self.sim_start(lambda task: sim.download(cfg, lambda got, total: task.progress.emit(tr("모델 받는 중 {0:.0f}/{1:.0f}MB").format(got / 1e6, total / 1e6)),
                                                        lambda: getattr(self, "closing", False)), done, self.sim_state.setText)
        task.downloading = True

    def open_tree_file(self, item):
        d = item.data(0, SID)
        if d and d[0] == "deck":
            self.open_deck(d[1])
        elif d and d[0] == "cloud" and d[1] not in self.cloud_wait:
            self.ask_download([d[1]])

    def open_deck(self, path, parent=None):
        """덱을 PowerPoint 로 연다. 라이브러리 슬라이드를 태그 없이(내용이 같아서) 알아본 덱이면, 고치면 연결이 끊길 수 있다고 먼저 알린다.

        태그·내용 일치의 구분은 평소에는 보여 주지 않고, 덱을 고치려 할 수 있는 이때만 알린다. 같은 덱은 켤 때마다 한 번만 알린다.
        """
        path = str(path)
        if not Path(path).exists():
            return QMessageBox.information(parent or self, tr("덱 열기"), tr("파일을 찾을 수 없습니다.\n{path}").format(path=path))
        n = self.untagged_count(path)
        if n and path not in self.untagged_noticed and not self.settings.get("hide_untagged_notice"):
            self.untagged_noticed.add(path)
            if sdb.is_updatable(self.cfg, path):
                text = (tr("이 덱의 라이브러리 슬라이드 {n}장에는 아직 태그가 없습니다.\n\n교체 대상 폴더의 덱이라 다음 [다시 스캔] 때 태그를 적습니다. 그 전에 이 덱에서 그 슬라이드를 고치면 라이브러리와의 연결이 끊겨 새 슬라이드로 등록될 수 있습니다.").format(n=n))
            else:
                text = (tr("이 덱의 라이브러리 슬라이드 {n}장에는 태그가 없습니다 (교체 대상 폴더 밖의 덱).\n\n보기만 할 때는 상관없습니다. 이 덱에서 그 슬라이드를 고치면 라이브러리와의 연결이 끊겨 새 슬라이드로 등록될 수 있습니다.\n\n고칠 덱이면 왼쪽 트리에서 이 덱의 폴더를 오른쪽 클릭해 교체 대상으로 정하고 [다시 스캔]하세요. 태그를 적습니다.").format(n=n))
            box = QMessageBox(QMessageBox.Information, tr("태그 없는 덱"), text, QMessageBox.Ok, parent or self)
            again = QCheckBox(tr("다시 알리지 않기"))
            box.setCheckBox(again)
            box.exec()
            if again.isChecked():
                self.settings["hide_untagged_notice"] = True
                self.save_settings()
        os.startfile(path)

    def current_sid(self):
        return self.grid.currentItem().data(SID) if self.grid.currentItem() else None

    def set_thumb(self, path):
        """오른쪽 위 그림. 파일이 아직 없으면 사정을 글로 보인다."""
        self.detail_thumb = path
        self.d_thumb.show_image(path, {"대기": tr("그림을 만드는 중…"), "실패": tr("그림을 만들지 못했습니다")}.get(self.thumb_state(path), tr("그림 없음")) if path else "")

    def show_detail(self, sid, occ=None, deck=None):
        """오른쪽 칸. 덱 보기에서 고른 칸(occ: 번호, 상태, Rev)이면 라이브러리 최신이 아니라 이 덱에 든 모습과 그 Rev 를 기본으로 보인다."""
        if sid is None or sid not in self.slides:
            self.d_title.setText(tr("슬라이드를 선택하세요"))
            self.d_meta.setText("")
            self.d_shown.setText("")
            self.set_thumb(None)
            fill(self.d_revs, [])
            fill(self.d_usage, [])
            fit_rows(self.d_revs, 5)
            fit_rows(self.d_usage, 8)
            self.usage_rows = []
            self.d_usage_label.setText(tr("사용처"))
            for b, text in ((self.b_fav, "☆"), (self.b_category, tr("분류 ✎")), (self.b_notes, tr("키워드·메모 ✎")), (self.b_role, tr("역할 ✎"))):
                b.setText(text)
            self.show_swap()
            return
        s = self.slides[sid]
        here = None   # 이 덱에 든 Rev (개정 이력에서 강조)
        if occ and deck:
            index, state, rev = occ
            here = rev
            self.set_thumb(self.occ_thumb(sid, deck, occ)[0])
            self.d_shown.setText(tr("그림: 이 덱 #{index} 에 든 모습 — ").format(index=index)
                                 + (tr("최신 r{rev}").format(rev=rev) if state == "최신" else tr("구버전 r{rev} (라이브러리 최신은 r{0})").format(s['rev'], rev=rev) if state == "구버전"
                                    else tr("r{rev} 을 이 덱에서 고친 것 [{0}]").format(sdb.state_label(state), rev=rev))
                                 )
        else:
            self.set_thumb(self.lib / "thumbs" / f"{sid}.png")
            self.d_shown.setText(tr("그림: 라이브러리 최신 Rev {0}").format(s['rev']))
        self.d_title.setText(("★ " if sid in self.fav else "") + f"{sid} · {s['title']}")
        shape = tr("  ·  크기 {0} ({1})").format(s['size'].replace('x', '×'), self.ratio(s)) if s["size"] else ""
        self.d_meta.setText(tr("{0}  ·  Rev {1}  ·  최종 개정 {2}{shape}  ·  라이브러리 용량 {3}").format(tr(s['status']), s['rev'], s['date'], human_size(self.disk.get(sid, 0)), shape=shape)
                            + (tr("\n⚠ 확대/축소(Zoom) 포함: 다른 슬라이드를 가리키므로, 그 슬라이드가 없는 덱에 넣으면 끊깁니다. {0}").format(slidelib.ZOOM_FIX)
                               if slidelib.zoom_in(self.lib / "slides" / f"{sid}.pptx") else ""))
        self.d_meta.setToolTip(tr("원본 파일  slides\\{sid}.pptx").format(sid=sid))
        role, sure = self.role_of(sid)
        self.b_role.setText(tr("역할 {0}{1} ✎").format(sim.ROLE_LABEL[role], '' if sure else ' ?') if role else tr("역할 ✎"))
        self.b_role.setToolTip(("" if sure or not role else tr("제안입니다 ({0}을 보고 짐작). 맞으면 눌러서 [제안대로 확정]하세요.\n").format(tr('제목의 낱말') if self.guess[sid][1] == '제목' else tr('가까운 슬라이드에 정해 둔 역할'))) +
                               tr("덱의 이야기에서 이 장이 맡는 자리: 현황 → 문제점 → 대안 → 계획 → 효과 → 결론, 그리고 참고.\n"
                               "정해 두면 왼쪽 트리의 '역할'에서 모아 볼 수 있고, 내용이 가까운 다른 슬라이드에도 같은 역할을 제안합니다.")
                               + (tr("\n형태: {0} (파일에서 자동으로 읽음)").format(tr(self.shapes[sid])) if sid in self.shapes else ""))
        # 정리 표지: 값이 바로 보이고, 누르면 고친다
        self.b_fav.setText(tr("★ 즐겨찾기") if sid in self.fav else "☆")
        self.b_category.setText(tr("분류 {0} ✎").format(s['category']))
        words, memo = ", ".join(self.words(s)), (s["memo"] or "").strip()
        note = "  ·  ".join(x for x in (words, memo) if x)
        self.b_notes.setText((note[:28] + "…" if len(note) > 29 else note) + " ✎" if note else tr("키워드·메모 ✎"))
        self.b_notes.setToolTip((tr("키워드  {words}\n").format(words=words) if words else "") + (tr("메모  {memo}\n").format(memo=memo) if memo else "")
                                + tr("누르면 키워드와 메모를 붙이거나 고칩니다 (F2). 검색에 걸리고, 키워드는 왼쪽 트리에도 나옵니다."))
        revs = self.db.execute(
            "SELECT 'r' || rev, first_seen, short(source_deck), note, file, source_deck FROM revisions WHERE slide_id = ? ORDER BY rev DESC", (sid,)).fetchall()
        fill(self.d_revs, [r[:4] for r in revs])
        fit_rows(self.d_revs, 5)
        self.rev_files = [r[4] for r in revs]   # 표의 줄을 더블클릭하면 그 Rev 의 파일을 연다
        for i, r in enumerate(revs):   # 출처는 등록할 때의 덱 이름이다. 그 뒤 이름이 바뀌거나 옮겨져 지금은 없는 파일이면 회색으로
            src = r[5]
            if src and src != "라이브러리":
                gone = not Path(src).exists()
                cell = self.d_revs.item(i, 2)
                cell.setToolTip(src + (tr("\n이 Rev 를 등록할 때의 덱 이름입니다. 지금은 이 파일이 없습니다 (이름이 바뀌었거나 옮겨짐·지워짐). "
                                       "프로그램은 파일 이름을 바꾸지 않습니다") if gone else tr("\n이 Rev 를 등록할 때의 덱")))
                if gone:
                    cell.setForeground(QColor(C["faint"]))
                    cell.setText(cell.text() + tr("  (지금은 없는 파일)"))
        for i, r in enumerate(revs):   # 이 덱에 든 Rev 의 줄은 바탕색으로 강조한다 (교체할지 한눈에 견주도록)
            if here is not None and r[0] == f"r{here}":
                tip = tr("이 덱에 든 Rev") if occ[1] in ("최신", "구버전") else tr("이 덱에서는 이 Rev 를 고쳐 쓰고 있음 ({0})").format(sdb.state_label(occ[1]))
                for c in range(self.d_revs.columnCount()):
                    self.d_revs.item(i, c).setBackground(QColor(C["rev_here"]))
                    self.d_revs.item(i, c).setToolTip(tip)
                self.d_revs.item(i, 0).setText(f"r{here} ◀")
        rows = self.db.execute("""SELECT short(u.deck_path), u.slide_index, 'r' || u.rev, u.state,
                                         CASE d.updatable WHEN 1 THEN '대상' ELSE '제외' END, u.deck_path
                                  FROM usages u JOIN decks d ON d.path = u.deck_path
                                  WHERE u.slide_id = ? ORDER BY u.state = '최신', u.deck_path, u.slide_index""", (sid,)).fetchall()
        target = lambda r: r[3] == "구버전" and r[4] == "대상"   # 교체 대상: 구버전이고 교체 대상 폴더의 덱 (덱에서 고친 것·충돌은 교체하면 고친 내용이 사라지므로 넣지 않는다)
        rows.sort(key=lambda r: (not self.is_pp_open(r[5]), not target(r)))   # 열린 덱 → 교체 대상 → 나머지 (그 안의 순서는 그대로)
        self.d_usage.blockSignals(True)   # 채우는 동안 고른 줄이 바뀌어도 아래 비교 그림을 매번 다시 그리지 않는다
        fill(self.d_usage, [tuple(r[:4]) + (folder_word(r[4] == "대상"),) for r in rows], state_col=3)
        self.d_usage.blockSignals(False)
        fit_rows(self.d_usage, 8)
        self.usage_rows = [{"deck": r[5], "index": r[1], "state": r[3], "target": target(r)} for r in rows]
        for i, r in enumerate(rows):
            self.d_usage.item(i, 0).setToolTip(r[5])
            if target(r):   # 교체 대상: 줄 전체를 구버전의 옅은 주황으로
                for c in range(self.d_usage.columnCount()):
                    self.d_usage.item(i, c).setBackground(QColor(C["target"]))
                self.d_usage.item(i, 0).setToolTip(r[5] + tr("\n교체 대상: 교체 대상 폴더의 덱에 구버전이 들어 있습니다"))
            if self.is_pp_open(r[5]):   # 열린 덱의 줄: 바탕색 없이 굵은 글씨와 '열림' 표지
                for c in range(self.d_usage.columnCount()):
                    font = self.d_usage.item(i, c).font()
                    font.setBold(True)
                    self.d_usage.item(i, c).setFont(font)
                cell = self.d_usage.item(i, 0)
                cell.setText(tr("▶ 열림 · ") + cell.text())   # 긴 이름이 잘려도 보이게 앞에 적는다
                cell.setToolTip(cell.toolTip() + tr("\n지금 PowerPoint 에 열려 있는 덱입니다. 닫지 않고 교체할 수 있습니다 (열린 문서에서 바꾸고, 되돌리기는 PowerPoint 의 Ctrl+Z)"))
            if (r[5], r[1]) in self.copied:   # 같은 덱에 이 ID 의 원래 내용이 그대로 있는 충돌 = 복제해서 고친 장일 수 있다
                cell = self.d_usage.item(i, 3)
                cell.setText(tr("복제 후 수정?"))
                cell.setToolTip(tr("같은 덱에 이 ID 의 원래 내용이 그대로 있는데 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 "
                                "함께 복제됩니다.\n복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]"))
        counts = {}
        for r in rows:
            counts[r[3]] = counts.get(r[3], 0) + 1
        self.d_usage_label.setText(tr("사용처 ") + str(len(rows)) + tr("건   교체 대상 {0}   ·   ").format(sum(target(r) for r in rows))
                                   + "  ".join(f"{sdb.state_label(k)} {v}" for k, v in counts.items())
                                   # 최신 Rev 를 올린 덱이 그 뒤 바뀌면 최신이 든 덱이 하나도 없을 수 있다. 표에 그 Rev 가 안 보이는 까닭을 알린다
                                   + (tr("   ·  최신 r{0} 이 그대로 든 덱은 지금 없음").format(s['rev']) if rows and "최신" not in counts else ""))
        self.d_usage_label.setToolTip(tr("덱을 골라(Ctrl·Shift 로 여러 개) 아래 버튼으로 교체합니다. 더블클릭 = 덱 열기, 오른쪽 클릭 = 그 덱으로 할 수 있는 일.\n"
                                      "주황 줄 = 교체 대상 (교체 대상 폴더의 덱에 든 구버전). 폴더가 '제외'인 덱의 구버전은 칠하지 않지만 직접 골라 교체할 수 있습니다.\n"
                                      "굵은 글씨 ▶ 열림 = 지금 PowerPoint 에 열려 있는 덱"))
        self.show_swap()

    def show_rev(self, row):
        """개정 이력의 줄을 눌렀다: 오른쪽 위 그림을 그 Rev 로 바꾼다. 그림이 없으면 PowerPoint 로 만들어 바꿔 넣는다."""
        sid = self.current_sid()
        if not sid or row < 0 or row >= self.d_revs.rowCount():
            return
        rev = int(self.d_revs.item(row, 0).text().split()[0].lstrip("r"))
        side = self.lib_side(sid, rev)
        path, big = self.side_image(side)
        self.detail_thumb = None
        self.d_thumb.show_image(path, tr("그림을 만드는 중…") if side["source"] else tr("이 Rev 의 그림이 없습니다"))
        note = tr("그림: Rev {rev}").format(rev=rev) + (tr("  (라이브러리 최신)") if rev == self.slides[sid]["rev"] else "")
        self.d_shown.setText(note + tr("  ·  목록의 칸을 다시 누르면 원래대로"))
        if not big and side["source"]:
            def back():
                if self.current_sid() == sid and self.d_shown.text().startswith(note):
                    p, _ = self.side_image(side)
                    if p:
                        self.d_thumb.show_image(p)
            self.render([side], back)

    def rev_menu(self, row):
        """개정 이력 표의 오른쪽 클릭 메뉴."""
        sid = self.current_sid()
        m = QMenu(self)
        if not sid:
            return m
        self.d_revs.selectRow(row)
        rev = int(self.d_revs.item(row, 0).text().split()[0].lstrip("r"))
        cur = self.slides[sid]["rev"]
        m.addAction(tr("r{rev} 의 그림 보기").format(rev=rev), lambda: self.show_rev(row))
        m.addAction(tr("r{rev} 의 파일 열기").format(rev=rev), lambda: self.open_revision(self.d_revs.item(row, 0)))
        m.addSeparator()
        act = m.addAction(tr("이 Rev(r{rev}) 를 최신으로 올리기").format(rev=rev), lambda: self.reorder_revs(top=rev))
        act.setEnabled(rev != cur)
        act.setToolTip(tr("중간 Rev 로 잘못 끼워 넣었을 때. 이 Rev 가 맨 뒤(최신)로 가고 번호를 다시 매깁니다. 지금 최신이 든 덱은 '구버전'이 됩니다."))
        m.addAction(tr("Rev 순서 바꾸기…"), lambda: self.reorder_revs())
        m.addAction(tr("r{rev} 를 새 ID 로 분리").format(rev=rev), self.split_selected_rev).setEnabled(self.d_revs.rowCount() > 1)
        m.addAction(tr("r{rev} 만 라이브러리에서 제외").format(rev=rev), lambda: self.remove_rev(sid, rev, ask=True)).setEnabled(self.d_revs.rowCount() > 1)
        return m

    def deck_rev_here(self):
        """덱 보기에서 지금 고른 칸의 장에 든 Rev (최신·구버전일 때). 아니면 None"""
        cur = self.grid.currentItem()
        occ = cur.data(SID + 2) if cur is not None and self.grid_deck else None
        return occ[2] if occ and occ[1] in ("최신", "구버전") else None

    def reorder_revs(self, top=None):
        """Rev 의 차례를 바꾼다. top 을 주면 그 Rev 만 맨 뒤(최신)로 보내고, 아니면 순서를 고르는 창을 띄운다."""
        sid = self.current_sid()
        if not sid:
            return
        title = tr("Rev 순서 바꾸기")
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        revs = self.db.execute("SELECT rev, first_seen, short(source_deck), note FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,)).fetchall()
        if len(revs) < 2:
            return QMessageBox.information(self, title, tr("Rev 가 하나뿐입니다."))
        before = [r[0] for r in revs]
        if top is not None:
            order = [r for r in before if r != top] + [top]
        else:
            dlg = RevOrderDialog(self, sid, revs, self.deck_rev_here())
            if dlg.exec() != QDialog.Accepted:
                return
            order = dlg.order()
        if order == before:
            return self.statusBar().showMessage(tr("순서가 그대로입니다."), 5000)
        cur = before[-1]
        new_no = {rev: n for n, rev in enumerate(order, start=1)}
        moved = ", ".join(f"r{rev}→r{new_no[rev]}" for rev in before if new_no[rev] != rev)
        users = self.db.execute("SELECT COUNT(*) FROM usages WHERE slide_id = ? AND rev = ? AND state = '최신'", (sid, cur)).fetchone()[0]
        if QMessageBox.question(
                self, title,
                tr("{sid} 의 Rev 차례를 바꿉니다.\n새 순서(오래된 것부터): ").format(sid=sid) + " → ".join(f"r{r}" for r in order) + tr("\n번호 다시 매김: {moved}\n최신: r{cur} → r{0} (새 번호 r{1})\n\n").format(order[-1], len(order), moved=moved, cur=cur)
                + (tr("지금 최신(r{cur})이 든 덱 {users}곳은 그 뒤 '구버전'으로 보입니다.\n").format(cur=cur, users=users) if order[-1] != cur and users else "")
                + tr("덱에 적힌 옛 번호 태그는 내용으로 알아보고 교체 대상 덱은 바로 고쳐 적습니다 (덱은 먼저 백업).\n"
                "바꾸기 직전의 대장은 _index\\slidelib.before_reorder.db 에 남습니다. 계속할까요?")) != QMessageBox.Yes:
            return
        cfg = self.cfg
        self.statusBar().showMessage(tr("Rev 순서 바꾸는 중… PowerPoint 를 구동합니다"))

        def done(problems, err):
            self.db = sdb.connect(self.cfg)
            self.reload()
            if err:
                return QMessageBox.warning(self, title, err)
            QMessageBox.information(self, title, tr("{sid}: 새 순서 ").format(sid=sid) + " → ".join(f"r{n}" for n in range(1, len(order) + 1))
                                    + tr(" (예전 {0})").format(' → '.join(f'r{r}' for r in order)) + "".join(f"\n{d}: {w}" for d, w in problems))

        self.start(lambda task: sy.apply_rev_order(cfg, sdb.connect(cfg), sid, order), done)

    def open_revision(self, item):
        f = self.rev_files[item.row()]
        path = self.lib / f if f else None
        if path and path.exists():
            os.startfile(path)
        else:
            QMessageBox.information(self, tr("개정 이력"), tr("이 Rev 의 파일이 보관되어 있지 않습니다."))

    def select_stale(self):
        """사용처 표에서 교체 대상인 줄(주황 줄: 교체 대상 폴더의 덱에 든 구버전)을 모두 고른다."""
        mode = self.d_usage.selectionMode()
        self.d_usage.clearSelection()
        self.d_usage.setSelectionMode(QAbstractItemView.MultiSelection)
        for i, u in enumerate(self.usage_rows):
            if u.get("target"):
                self.d_usage.selectRow(i)
        self.d_usage.setSelectionMode(mode)
        if not any(u.get("target") for u in self.usage_rows):
            other = sum(u["state"] == "구버전" for u in self.usage_rows)
            self.statusBar().showMessage(tr("교체 대상이 없습니다") + (tr(" — 구버전 {other}줄은 교체 대상 폴더 밖의 덱입니다 (직접 골라 교체할 수는 있습니다)").format(other=other) if other else ""), 6000)

    def replace_selected(self, rev=None):
        """사용처 표에서 고른 덱의 슬라이드를 라이브러리 최신본으로 바꾼다. 교체 대상 폴더 밖의 덱도 직접 골랐으면 바꾼다.
        rev 를 주면 최신 대신 그 Rev 로 바꾼다 (사용처 표 오른쪽 클릭 → [다른 Rev 로 교체]). 이때는 최신인 장도 바꾼다."""
        picked = [self.usage_rows[i] for i in sorted({x.row() for x in self.d_usage.selectedIndexes()})]
        self.replace_targets([(u["deck"], u["index"]) for u in picked if rev or u["state"] != "최신"], rev)

    def replace_targets(self, targets, rev=None):
        """[(덱, 슬라이드 번호)] 를 라이브러리 최신(또는 rev)으로 바꾼다. 사용처 표와 덱 보기의 오른쪽 클릭이 같이 쓴다."""
        title = tr("Rev {rev} 로 교체").format(rev=rev) if rev else tr("최신 슬라이드로 교체")
        if not targets:
            return QMessageBox.information(self, title, tr("사용처 표에서 구버전(또는 덱에서 고침)인 덱을 먼저 골라 주세요."))
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        cfg, lib = self.cfg, self.lib
        self.b_replace.setEnabled(False)

        def after_preview(text, err):
            self.b_replace.setEnabled(True)
            if err or "--apply" not in text:
                return QMessageBox.warning(self, title, err or text.strip())
            # 바꾸기 전과 후를 나란히 보여 주고 확인을 받는다
            pairs = [p for p in (self.usage_pair(deck, index, rev) for deck, index in targets) if p]
            note = text.split("--apply")[0].strip()[:1500] + tr("\n\n교체할까요? 덱은 먼저 백업하고, 숨김·발표자 노트는 그대로 둡니다. (현황 탭의 [교체 되돌리기…]로 되돌릴 수 있습니다. 열려 있는 덱은 PowerPoint 의 Ctrl+Z)")
            if rev:
                note += tr("\n※ 최신이 아닌 r{rev} 을 넣으므로, 바꾼 뒤 이 장은 '구버전 r{rev}→최신'으로 보입니다. 뜻하고 넣은 것이니 그대로 두면 됩니다.").format(rev=rev)
            if not (self.compare(pairs, tr("교체"), note) if pairs else QMessageBox.question(self, title, note) == QMessageBox.Yes):
                return
            self.b_replace.setEnabled(False)
            self.statusBar().showMessage(tr("교체 중… PowerPoint 를 구동합니다"))
            self.start(lambda task: captured(slidelib.update_selected, cfg, sdb.connect(cfg), lib, targets, True, rev), after_apply)

        def after_apply(text, err):
            self.b_replace.setEnabled(True)
            self.db = sdb.connect(self.cfg)
            self.reload()
            result = (text or "").split(tr("\n라이브러리 "))[0].strip()   # 뒤에 붙는 전체 현황은 뺀다
            body = "\n".join(line for line in result.splitlines() if any(tr(mark).lower() in line.lower() for mark in ("교체 완료", "건너뜀", "되돌림", "바꾸지 못했습니다")) or line.startswith(tr("교체 ")))
            QMessageBox.information(self, title, err or body or result)

        self.start(lambda task: captured(slidelib.update_selected, cfg, sdb.connect(cfg), lib, targets, False, rev), after_preview)

    def remove_from_deck(self):
        """덱 보기에서 고른 장을 그 덱 파일에서 지운다 (Del). 라이브러리와 다른 덱은 그대로다. 덱은 먼저 백업한다."""
        deck = self.grid_deck
        picked = [self.grid.item(i) for i in range(self.grid.count()) if self.grid.item(i).isSelected()]
        indexes = sorted({it.data(SID + 2)[0] for it in picked if it.data(SID + 2)})
        if not deck or not indexes:
            return
        title = tr("이 덱에서 빼기")
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        cfg, lib = self.cfg, self.lib
        try:
            preview = captured(slidelib.delete_from_deck, cfg, self.db, lib, deck, indexes, False)
        except SystemExit as e:
            return QMessageBox.warning(self, title, str(e))
        if QMessageBox.question(self, title, preview.split("--apply")[0].strip()[:1500]
                                + tr("\n\n덱 파일에서 이 {0}장을 지웁니다. 라이브러리의 슬라이드와 다른 덱은 그대로입니다.\n덱은 먼저 백업합니다 (현황 탭의 [교체 되돌리기…]로 되돌릴 수 있습니다. 열려 있는 덱은 PowerPoint 의 Ctrl+Z). 지울까요?").format(len(indexes))) != QMessageBox.Yes:
            return
        self.statusBar().showMessage(tr("덱에서 빼는 중… PowerPoint 를 구동합니다"))

        def done(text, err):
            self.db = sdb.connect(self.cfg)
            self.reload()
            body = next((line for line in reversed((text or "").splitlines()) if tr("지웠습니다") in line), (text or "").strip())   # 앞에는 안내 줄이 있다
            (QMessageBox.warning if err else QMessageBox.information)(self, title, err or body)

        self.start(lambda task: captured(slidelib.delete_from_deck, cfg, sdb.connect(cfg), lib, deck, indexes, True), done)

    def ask_remove_scope(self, sid):
        """한 장을 뺄 때 Rev 가 여럿이면 무엇을 뺄지 묻는다. 반환: 뺄 Rev 번호 / 0 = ID 전체(모든 Rev) / None = 취소

        Rev 만 뺄 때의 Rev 는 오른쪽 개정 이력 표에서 고른 줄이고, 고르지 않았으면 최신 Rev 다.
        """
        revs = [r for (r,) in self.db.execute("SELECT rev FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,))]
        if len(revs) < 2:
            return 0
        row = self.d_revs.currentRow() if self.current_sid() == sid else -1
        rev = int(self.d_revs.item(row, 0).text().split()[0].lstrip("r")) if row >= 0 else revs[-1]
        same = self.db.execute("SELECT COUNT(DISTINCT deck_path) FROM usages WHERE slide_id = ? AND rev = ? AND state IN ('최신', '구버전')",
                               (sid, rev)).fetchone()[0]
        used = self.db.execute("SELECT COUNT(DISTINCT deck_path) FROM usages WHERE slide_id = ?", (sid,)).fetchone()[0]
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle(tr("라이브러리에서 제외"))
        box.setText(tr("{sid} 에는 Rev 가 {0}개 있습니다. 무엇을 뺄까요?").format(len(revs), sid=sid))
        box.setInformativeText(
            tr("■ r{rev} 만 제외{0}\n이 Rev 만 빼고 나머지 Rev 와 이력은 남깁니다.").format(tr(' (최신 Rev)') if rev == revs[-1] else tr(' (개정 이력에서 고른 Rev)'), rev=rev)
            + (tr(" r{0} 이 다시 최신이 됩니다.").format(revs[-2]) if rev == revs[-1] else "")
            + (tr(" 이 Rev 가 그대로 든 덱 {same}곳의 그 장은 '제외함'으로 보입니다.").format(same=same) if same else tr(" 이 Rev 가 그대로 든 덱은 지금 없습니다."))
            + tr("\n\n■ ID 전체 제외\nRev {0}개와 이력을 모두 뺍니다. 이 ID 를 쓰는 덱 {used}곳의 그 장은 더 이상 추적하지 않습니다.\n\n어느 쪽이든 덱 파일은 건드리지 않고, 뺀 것은 [제외한 슬라이드…]에서 되살릴 수 있습니다.\n다른 Rev 를 빼려면 [취소]하고 오른쪽 개정 이력 표에서 그 Rev 의 줄을 누른 뒤 다시 하세요 (그 줄의 오른쪽 클릭 메뉴에도 있습니다).").format(len(revs), used=used))
        b_rev = box.addButton(tr("r{rev} 만 제외").format(rev=rev), QMessageBox.AcceptRole)
        b_all = box.addButton(tr("ID 전체 제외 (Rev {0}개)").format(len(revs)), QMessageBox.DestructiveRole)
        box.setDefaultButton(box.addButton(tr("취소"), QMessageBox.RejectRole))
        box.exec()
        return rev if box.clickedButton() is b_rev else 0 if box.clickedButton() is b_all else None

    def remove_rev(self, sid, rev, ask=False):
        """슬라이드의 Rev 하나만 라이브러리에서 뺀다 (나머지 Rev 는 남는다). ask: 개정 이력 표의 메뉴에서 바로 눌렀을 때는 한 번 묻는다."""
        title = tr("Rev 만 제외")
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        if ask and QMessageBox.question(
                self, title, tr("{sid} 의 r{rev} 만 라이브러리에서 뺍니다. 나머지 Rev 와 이력은 남습니다.\n").format(sid=sid, rev=rev)
                + (tr("이 Rev 가 최신이므로 그 앞 Rev 가 다시 최신이 됩니다.\n") if rev == self.slides[sid]["rev"] else "")
                + tr("덱 파일은 건드리지 않고, 뺀 것은 [제외한 슬라이드…]에서 되살릴 수 있습니다.\n\n계속할까요?")) != QMessageBox.Yes:
            return
        cfg = self.cfg
        self.statusBar().showMessage(tr("Rev 를 빼는 중… PowerPoint 를 구동합니다"))

        def done(new, err):
            self.db = sdb.connect(self.cfg)
            self.texts.pop(sid, None)
            self.reload()
            if err:
                return QMessageBox.warning(self, title, err)
            self.statusBar().showMessage(tr("{sid} 의 r{rev} 만 뺐습니다. [제외한 슬라이드…]에 {new} 로 보관했습니다").format(sid=sid, rev=rev, new=new), 10000)

        self.start(lambda task: sy.remove_revision(cfg, sdb.connect(cfg), sid, rev), done)

    def remove_selected(self):
        ids = self.picked_ids()
        if not ids:
            return
        if len(ids) == 1:   # Rev 가 여럿인 슬라이드: 그 Rev 만 뺄지, ID 전체(모든 Rev)를 뺄지 먼저 고른다
            rev = self.ask_remove_scope(ids[0])
            if rev is None:
                return
            if rev:
                return self.remove_rev(ids[0], rev)
        preview = captured(slidelib.remove, self.cfg, self.db, self.lib, ids, False).split("--apply")[0].strip()
        size = human_size(sum(self.disk.get(sid, 0) for sid in ids))
        if QMessageBox.question(self, tr("라이브러리에서 제외"),
                                tr("{0}장({size})을 ID 전체(그 슬라이드의 모든 Rev)로 라이브러리에서 뺍니다.\n\n{1}\n\n파일은 지우지 않고 _removed 폴더에 보관합니다. 덱에 들어 있는 슬라이드는 그대로 남고, 더 이상 추적하지 않습니다.\n용량을 비우려면 뺀 뒤 [제외한 슬라이드…]에서 완전히 삭제하세요. 계속할까요?").format(len(ids), preview[:1200], size=size)) != QMessageBox.Yes:
            return
        result = captured(slidelib.remove, self.cfg, self.db, self.lib, ids, True)
        for sid in ids:
            self.texts.pop(sid, None)
        for i in range(self.recipe.count() - 1, -1, -1):   # 구성안에 담아 둔 것도 함께 뺀다
            if self.recipe.item(i).data(SID) in ids:
                self.recipe.takeItem(i)
        self.reload()
        self.renumber()
        if any(sid in self.slides for sid in ids):   # 파일이 열려 있는 등으로 빼지 못한 것이 있다
            return QMessageBox.warning(self, tr("라이브러리에서 제외"), result.strip())
        self.statusBar().showMessage(result.strip().splitlines()[-1], 8000)

    def open_removed(self):
        dlg = RemovedDialog(self)
        dlg.exec()
        if dlg.restored:
            self.db = sdb.connect(self.cfg)
            self.reload()
            self.statusBar().showMessage(tr("되살림: {0}").format(', '.join(dlg.restored)), 8000)

    def open_original(self):
        sid = self.current_sid()
        if sid:
            os.startfile(self.lib / "slides" / f"{sid}.pptx")

    # ---------- PowerPoint 와 주고받기 ----------

    def grid_double_clicked(self, item):
        """넓은 창에서는 덱 빌더에 담고, 좁은 창에서는 열린 덱에 바로 넣는다. 라이브러리에 없는 장은 크게 본다."""
        if not item.data(SID):
            self.preview_grid()
        elif self.compact:
            self.insert_selected([item.data(SID)])
        else:
            self.add_to_recipe(item.data(SID))

    def picked_ids(self):
        """목록에서 고른 슬라이드를 화면에 보이는 순서대로. 덱 보기에서 같은 ID 의 두 칸을 함께 골라도 한 번만.
        라이브러리에 없는 장(덱 보기의 회색 칸)은 넣지 않는다."""
        return list(dict.fromkeys(self.grid.item(i).data(SID) for i in range(self.grid.count())
                                  if self.grid.item(i).isSelected() and self.grid.item(i).data(SID)))

    def render_pp(self):
        t = self.pp_target
        if not t:
            where = tr("PowerPoint 에서 덱을 열고, 넣을 자리 바로 앞의 슬라이드를 골라 두세요")
        elif "problem" in t:
            where = t["problem"]
        else:
            where = f"{t['deck']} · " + (tr("{0}번 슬라이드 뒤").format(t['after']) if t["after"] else tr("맨 앞"))
        lines = [tr("넣을 곳:  ") + where]
        if t and t.get("untagged"):   # 탐색기·PowerPoint 에서 직접 연 덱도 여기서 알린다 (open_deck 은 SlideLib 에서 연 덱만 알린다)
            n, updatable = t["untagged"]
            lines.append(tr("⚠ 태그 없는 덱 (라이브러리 슬라이드 {n}장): 여기서 고치면 라이브러리와의 연결이 끊길 수 있습니다").format(n=n)
                         + (tr(" · 다음 스캔 때 태그를 적습니다") if updatable else tr(" · 고칠 덱이면 왼쪽 트리에서 폴더를 교체 대상으로 정하세요")))
        if self.pp_result:
            lines.append(self.pp_result)
        self.pp_label.setText("\n".join(lines))

    def say(self, text):
        """PowerPoint 작업의 결과를 목록 아래에 보여 준다."""
        self.pp_result = text
        self.render_pp()

    def refresh_target(self):
        """이 창으로 넘어올 때마다, 지금 넣으면 어디에 들어가는지 PowerPoint 에 물어 표시한다."""
        if self.tasks or self.moving or time.time() - self.pp_checked < 1.5:
            return
        self.pp_checked = time.time()

        def done(result, err):
            info, opened = (None, []) if err else result
            self.pp_target = info
            if self.pp_target and self.pp_target.get("path"):
                self.pp_target["untagged"] = self.untagged_info(self.pp_target)
            self.render_pp()
            if sorted(opened) != sorted(self.pp_open):   # 덱을 열거나 닫았다: 사용처 표의 '열림' 표시를 다시 그린다
                self.pp_open = opened
                if not self.compact:
                    self.show_current()

        self.start(lambda task: (sp.where(), sp.open_files()), done, light=True)

    def untagged_count(self, deck):
        """덱에서 태그 없이(내용이 같아서) 알아본 라이브러리 슬라이드 수."""
        return self.db.execute("SELECT COUNT(*) FROM usages WHERE deck_path = ? AND basis = '내용 일치'", (deck,)).fetchone()[0]

    def untagged_info(self, info):
        """PowerPoint 에 열린 덱이 태그 없는 라이브러리 슬라이드를 품고 있으면 (장 수, 교체 대상 폴더의 덱인가). 아니면 None.
        스캔 뒤에 장 수가 바뀌었어도 같은 덱으로 본다 (번호를 쓰지 않으므로)."""
        deck = self.match_deck(info, same_count=False)
        n = self.untagged_count(deck) if deck else 0
        return (n, sdb.is_updatable(self.cfg, deck)) if n else None

    def insert_selected(self, ids=None):
        """고른 슬라이드를 지금 PowerPoint 에서 보고 있는 슬라이드 바로 뒤에 넣는다. 덱은 저장하지 않는다.

        덱 보기에서는 '이 덱에 든 모습 그대로'(라이브러리에 없는 장도, 숨김·노트·태그 포함)와 '라이브러리 최신으로' 중 고른다.
        """
        title = tr("열린 덱에 넣기")
        if ids is None and self.grid_deck:
            picked = [self.grid.item(i) for i in range(self.grid.count()) if self.grid.item(i).isSelected()]
            occs = [(it.data(SID + 2), it.data(SID), it.data(PAGE)) for it in picked if it.data(SID + 2)]
            if not occs:
                return QMessageBox.information(self, title, tr("넣을 장을 목록에서 먼저 골라 주세요."))
            if any(occ[1] != "최신" or p for occ, sid, p in occs):   # 모두 최신인 라이브러리 장이면 결과가 같으므로 묻지 않는다
                pages = sum(1 for _, _, p in occs if p)
                edited = sum(1 for occ, _, _ in occs if occ[1] in ("충돌", "로컬수정"))
                old = sum(1 for occ, _, _ in occs if occ[1] == "구버전")
                box = QMessageBox(self)
                box.setIcon(QMessageBox.Question)
                box.setWindowTitle(title)
                box.setText(tr("{0}장을 PowerPoint 에서 보고 있는 장 뒤에 넣습니다. 어느 모습으로 넣을까요?\n\n  · 이 덱에 든 모습 그대로: 원본 덱의 장을 그대로 복사합니다 (숨김·발표자 노트·태그 포함).").format(len(occs))
                            + (tr(" 라이브러리에 없는 {pages}장도 같이 넣습니다.").format(pages=pages) if pages else "") + tr("\n"
                            "  · 라이브러리 최신으로: 라이브러리의 최신 Rev 파일을 넣습니다.")
                            + (tr(" 라이브러리에 없는 {pages}장은 뺍니다.").format(pages=pages) if pages else "")
                            + (tr("\n\n※ 구버전 {old}장: 그대로 넣으면 받는 덱에서도 '구버전'으로 보입니다.").format(old=old) if old else "")
                            + (tr("\n※ 충돌·덱에서 고친 {edited}장: 그대로 넣으면 받는 덱에서도 '충돌'로 보입니다. 먼저 처리하거나 라이브러리 최신으로 넣는 것을 권합니다.").format(edited=edited) if edited else "")
                            + tr("\n\n원본 덱은 저장된 파일에서 복사합니다 (PowerPoint 에서 고치는 중인 내용은 들어가지 않습니다)."))
                b_as_is = box.addButton(tr("이 덱에 든 모습 그대로"), QMessageBox.AcceptRole)
                b_lib = box.addButton(tr("라이브러리 최신으로"), QMessageBox.AcceptRole)
                box.addButton(tr("취소"), QMessageBox.RejectRole)
                box.exec()
                if box.clickedButton() is b_as_is:
                    return self.insert_from_deck(self.grid_deck, [occ[0] for occ, _, _ in occs])
                if box.clickedButton() is not b_lib:
                    return
            ids = list(dict.fromkeys(sid for _, sid, _ in occs if sid))
        ids = ids or self.picked_ids()
        if not ids:
            return QMessageBox.information(self, title, tr("넣을 슬라이드를 목록에서 먼저 골라 주세요."))
        if self.pp_busy or any(not t.light for t in self.tasks):
            return self.say(tr("다른 작업이 끝난 뒤에 다시 해 주세요."))
        if len(ids) > 10 and QMessageBox.question(self, tr("열린 덱에 넣기"), tr("{0}장을 한꺼번에 넣습니다. 계속할까요?").format(len(ids))) != QMessageBox.Yes:
            return
        if not self.zoom_ok(ids, tr("열린 덱에 넣기")):
            return
        cfg = self.cfg
        names = ", ".join(ids[:4]) + (" …" if len(ids) > 4 else "")
        self.pp_busy = True
        self.b_insert.setEnabled(False)
        self.say(tr("넣는 중…  {names}").format(names=names))

        def done(r, err):
            self.pp_busy = False
            self.b_insert.setEnabled(True)
            if err:
                self.say("")
                return QMessageBox.warning(self, tr("열린 덱에 넣기"), err.removeprefix("RuntimeError: "))
            old = self.pp_target or {}
            self.pp_target = {"deck": r["deck"], "after": r["after"] + r["count"], "count": r["total"],
                              "untagged": old.get("untagged") if old.get("deck") == r["deck"] else None}
            self.say(tr("✔ {0}번 뒤에 {1}장 넣음 ({names})").format(r['after'], r['count'], names=names)
                     + (tr(" · 크기가 다른 {0}장은 덱에 맞춰짐").format(len(r['fitted'])) if r["fitted"] else "")
                     + tr(" · 취소는 PowerPoint 에서 Ctrl+Z"))

        self.start(lambda task: sp.insert(cfg, ids), done)

    def insert_from_deck(self, deck, indexes):
        """덱의 장을 그 모습 그대로 PowerPoint 에서 보고 있는 장 뒤에 복사해 넣는다 (라이브러리에 없는 장 포함). 받는 덱은 저장하지 않는다."""
        title = tr("열린 덱에 넣기")
        indexes = sorted(set(indexes))
        if self.pp_busy or any(not t.light for t in self.tasks):
            return self.say(tr("다른 작업이 끝난 뒤에 다시 해 주세요."))
        if len(indexes) > 10 and QMessageBox.question(self, title, tr("{0}장을 한꺼번에 넣습니다. 계속할까요?").format(len(indexes))) != QMessageBox.Yes:
            return
        if not self.deck_unchanged(deck) and QMessageBox.question(
                self, title, tr("이 덱은 마지막 스캔 뒤에 바뀌어 장 번호가 어긋날 수 있습니다. 그래도 지금 파일의 그 번호 장을 넣을까요?\n"
                "([다시 스캔] 뒤에 하면 정확합니다)")) != QMessageBox.Yes:
            return
        cfg = self.cfg
        names = ", ".join(f"#{i}" for i in indexes[:6]) + (" …" if len(indexes) > 6 else "")
        self.pp_busy = True
        self.b_insert.setEnabled(False)
        self.say(tr("넣는 중…  {0} 의 {names}").format(Path(deck).name, names=names))

        def done(r, err):
            self.pp_busy = False
            self.b_insert.setEnabled(True)
            if err:
                self.say("")
                return QMessageBox.warning(self, title, err.removeprefix("RuntimeError: "))
            old = self.pp_target or {}
            self.pp_target = {"deck": r["deck"], "after": r["after"] + r["count"], "count": r["total"],
                              "untagged": old.get("untagged") if old.get("deck") == r["deck"] else None}
            self.say(tr("✔ {0}번 뒤에 {1}장 넣음 ({2} 의 {names}, 덱에 든 모습 그대로)").format(r['after'], r['count'], Path(deck).name, names=names)
                     + (tr(" · 크기가 달라 덱에 맞춰짐").format() if r["fitted"] else "")
                     + tr(" · 취소는 PowerPoint 에서 Ctrl+Z"))

        self.start(lambda task: sp.insert_from_deck(cfg, deck, indexes), done)

    def zoom_ok(self, ids, title):
        """넣으려는 슬라이드에 확대/축소(Zoom)가 있으면, 다른 덱에서는 끊긴다고 알리고 계속할지 묻는다. 없거나 계속하면 True.

        [열린 덱에 넣기]와 덱 빌더는 교체처럼 넣은 결과를 확인하지 않으므로, 넣기 전에 알린다.
        """
        zoomed = [sid for sid in dict.fromkeys(ids) if slidelib.zoom_in(self.lib / "slides" / f"{sid}.pptx")]
        if not zoomed:
            return True
        text = (tr("다음 슬라이드에는 같은 덱의 다른 슬라이드로 가는 확대/축소(Zoom)가 있습니다:\n   {0}").format(', '.join(zoomed[:8]))
                + (tr(" 외 {0}장").format(len(zoomed) - 8) if len(zoomed) > 8 else "")
                + tr("\n\nZoom 이 가리키는 슬라이드가 없는 덱에 넣으면, PowerPoint 가 Zoom 링크와 그 미리보기 그림을 끊어 그 자리가 깨진 채로 남습니다.\n")
                + tr("{0}.\n\n그래도 넣을까요?").format(slidelib.ZOOM_FIX))
        return QMessageBox.question(self, title, text) == QMessageBox.Yes

    def match_deck(self, info, same_count=True):
        """PowerPoint 에 열린 덱이 대장의 어느 덱인지. 못 찾거나, 마지막 스캔 뒤에 장 수가 바뀌었으면(same_count 일 때) None.

        OneDrive 의 파일은 PowerPoint 가 경로 대신 웹 주소로 알려 주므로, 경로의 뒷부분이 가장 길게 맞는 덱을 고른다.
        """
        def parts(path):
            out = [x.lower() for x in re.split(r"[\\/]+", unquote(path)) if x]
            if out:
                out[-1] = re.sub(r"\.pp[ts][xm]?$", "", out[-1])
            return out

        want = parts(info["path"])
        best, score, tie = None, 1, False   # 파일 이름만 같은 것은 치지 않는다: 폴더까지 맞아야 한다 (저장하지 않은 새 덱은 경로가 없다)
        for deck in self.deck_info:
            have, n = parts(deck), 0
            while n < min(len(want), len(have)) and want[-1 - n] == have[-1 - n]:
                n += 1
            if n > score:
                best, score, tie = deck, n, False
            elif n and n == score:
                tie = True
        if best is None or tie or (same_count and self.deck_info[best]["count"] != info["count"]):
            return None
        return best

    def find_in_powerpoint(self):
        """PowerPoint 에서 고른 슬라이드가 라이브러리의 무엇인지 찾아 목록에서 골라 준다."""
        if self.pp_busy:
            return
        self.pp_busy = True
        self.b_find.setEnabled(False)

        def done(info, err):
            self.pp_busy = False
            self.b_find.setEnabled(True)
            if err:
                return QMessageBox.warning(self, tr("PowerPoint 에서 찾기"), err.removeprefix("RuntimeError: "))
            deck = self.match_deck(info)
            removed = {r[0] for r in self.db.execute("SELECT slide_id FROM removed")}
            hits, lines, misses = [], [], []
            for s in info["slides"]:
                sid, rev, how = s["sid"], s["rev"], ""
                if sid not in self.slides and deck:   # 태그가 없는 덱이면 지난 스캔 기록에서 같은 번호의 슬라이드를 찾는다
                    row = self.db.execute("SELECT slide_id, rev FROM usages WHERE deck_path = ? AND slide_index = ?", (deck, s["index"])).fetchone()
                    if row and row[0] in self.slides:
                        sid, rev, how = row[0], row[1], tr(" (태그가 없어 지난 스캔 기록으로 찾음)")
                if sid in self.slides:
                    cur = self.slides[sid]["rev"]
                    old = str(rev).isdigit() and int(rev) != cur
                    hits.append(sid)
                    lines.append(f"#{s['index']} → {sid} " + (tr("(이 덱은 r{rev}, 최신은 r{cur})").format(rev=rev, cur=cur) if old else tr("(Rev {cur}, 최신)").format(cur=cur)) + how)
                elif s["sid"] in removed:
                    misses.append(tr("#{0}: {1} — 라이브러리에서 제외한 슬라이드입니다").format(s['index'], s['sid']))
                else:
                    misses.append(tr("#{0}: 라이브러리에 없습니다").format(s['index']) + (f" ({s['title'][:30]})" if s["title"] else ""))
            if hits:
                self.show_slides(hits)
            self.say(tr("찾기:  ") + "  /  ".join(lines + misses))
            if not hits:
                QMessageBox.information(self, tr("PowerPoint 에서 찾기"), f"{info['deck']}\n" + "\n".join(misses)
                                        + tr("\n\n표지·목차·간지는 등록하지 않습니다.\n새로 만들었거나 고친 슬라이드라면 덱을 저장한 뒤 [다시 스캔]하면 등록됩니다."))

        self.start(lambda task: sp.selection(), done)

    def show_slides(self, ids):
        """목록에서 이 슬라이드들을 골라 보여 준다. 지금의 보기에 없으면 전체 슬라이드 보기로 바꾼다."""
        def shown():
            return {self.grid.item(i).data(SID): self.grid.item(i) for i in range(self.grid.count())}

        self.tabs.setCurrentIndex(0)
        if not set(ids) <= set(shown()):
            self.search.blockSignals(True)
            self.search.clear()
            self.search.blockSignals(False)
            self.tree.blockSignals(True)
            self.tree.setCurrentItem(self.tree.topLevelItem(0))
            self.tree.blockSignals(False)
            self.fill_grid()
        items = [shown()[sid] for sid in dict.fromkeys(ids) if sid in shown()]
        if items:
            self.grid.setCurrentItem(items[0])
            for item in items[1:]:
                item.setSelected(True)
            self.grid.scrollToItem(items[0], QAbstractItemView.PositionAtCenter)

    # ---------- 그림: 나란히 비교, 크게 보기 ----------

    def rev_source(self, sid, rev):
        """그 Rev 의 내용이 든 파일: (파일, 슬라이드 번호, 덱인가). 라이브러리에 파일이 없으면 그 Rev 가 그대로 든 덱. 없으면 None"""
        f = self.lib / "slides" / f"{sid}.pptx" if rev == self.slides[sid]["rev"] else sy.history_file(self.lib, sid, rev)
        if f.exists():
            return f, 1, False
        for deck, index in self.db.execute(
                "SELECT deck_path, slide_index FROM usages WHERE slide_id = ? AND rev = ? AND state IN ('최신', '구버전')", (sid, rev)):
            if Path(deck).exists():
                return Path(deck), index, True
        return None

    def lib_side(self, sid, rev, label=tr("라이브러리")):
        """비교·미리보기에 쓰는 한 장: 라이브러리의 어느 Rev. small 은 바로 보여 줄 수 있는 작은 그림이다."""
        cur = self.slides[sid]["rev"]
        date = self.db.execute("SELECT first_seen FROM revisions WHERE slide_id = ? AND rev = ?", (sid, rev)).fetchone()
        return {"label": f"{label} · Rev {rev}" + (tr(" (최신)") if rev == cur else "") + (f" · {date[0]}" if date and date[0] else ""),
                "source": self.rev_source(sid, rev),
                "small": self.lib / "thumbs" / f"{sid}.png" if rev == cur else sy.rev_thumb(self.lib, sid, rev)}

    def page_side(self, p):
        """크게 보기에 쓰는 한 장: 덱 보기에서 라이브러리에 없는 장 (덱에 든 그대로)."""
        return {"label": tr("#{0} · {1} · 라이브러리에 없음 ({2})").format(p['index'], p['title'] or tr('(제목없음)'), p['label']),
                "source": (Path(p["deck"]), p["index"], True) if Path(p["deck"]).exists() else None, "small": self.page_thumb(p)}

    def deck_side(self, deck, index, label):
        """비교에 쓰는 한 장: 덱에 들어 있는 슬라이드 그대로."""
        return {"label": label, "source": (Path(deck), index, True) if Path(deck).exists() else None, "small": None}

    def side_image(self, side):
        """(그림 파일 또는 None, 큰 그림인가). 큰 그림이 아직 없으면 작은 그림을 준다."""
        src = side["source"]
        try:
            big = sy.preview_file(src[0], src[1]) if src else None
        except OSError:
            big = None
        if big and big.exists():
            return big, True
        return (side["small"] if side["small"] and side["small"].exists() else None), False

    def side_text(self, side):
        """그 장의 글 (달라진 글을 보여 주는 데 쓴다). 읽을 수 없으면 None"""
        src = side["source"]
        try:
            if src and src[2]:
                row = self.db.execute("SELECT data FROM deck_cache WHERE path = ?", (str(src[0]),)).fetchone()
                return json.loads(row[0])[src[1] - 1]["text"] if row else None
            return sy.scan_slides(src[0])[0]["text"] if src else None
        except Exception:
            return None

    def render(self, sides, done):
        """큰 그림이 아직 없는 장의 그림을 PowerPoint 로 만든다. 한 장 만들 때마다, 그리고 다 끝났을 때 done() 을 부른다."""
        jobs = {}
        for side in sides:
            src = side["source"]
            if src and Path(src[0]).exists():
                out = sy.preview_file(src[0], src[1])
                if not out.exists():
                    jobs[str(out)] = (src[0], src[1], out, src[2])
        if jobs:
            self.render_wait.append((list(jobs.values()), done))
            self.render_next()
        return bool(jobs)

    def render_next(self):
        if self.rendering or not self.render_wait or getattr(self, "closing", False):
            return
        if any(not t.light for t in self.tasks):   # 스캔·교체가 PowerPoint 를 쓰는 중이면 끝난 뒤에 한다
            return QTimer.singleShot(1500, self.render_next)
        jobs, done, *width = self.render_wait.pop(0)   # 그림의 가로 (기본은 큰 그림 1600, 덱 보기의 빠진 장은 썸네일 640)
        width = width[0] if width else 1600
        jobs = [j for j in jobs if not j[2].exists()]
        self.rendering = True

        def finished(_, err):
            self.rendering = False
            done()
            self.render_next()

        self.start(lambda task: sy.render_slides(jobs, width, each=lambda out: task.progress.emit(str(out))) if jobs else [],
                   finished, lambda _: done(), light=True)

    def usage_pair(self, deck, index, to=None):
        """덱에 든 슬라이드 ↔ 라이브러리 최신(또는 to 로 고른 Rev). 이미 최신이거나 라이브러리에 없는 슬라이드면 None"""
        row = self.db.execute("SELECT slide_id, rev, state FROM usages WHERE deck_path = ? AND slide_index = ?", (deck, index)).fetchone()
        if not row or row[0] not in self.slides or (row[2] == "최신" and not to):
            return None
        sid, rev, state = row
        if state in ("구버전", "최신"):
            left = self.lib_side(sid, rev, tr("이 덱에 든 것"))
        else:   # 덱에서 고친 것은 라이브러리에 없는 모습이므로 덱에서 직접 그린다
            left = self.deck_side(deck, index, tr("이 덱에 든 것 · Rev {rev} 을 덱에서 고친 모습").format(rev=rev))
        return {"title": f"{sid} · {self.slides[sid]['title']}\n{sdb.short(self.cfg, deck)}  #{index}   [{sdb.state_label(state)}]",
                "left": left, "right": self.lib_side(sid, to or self.slides[sid]["rev"], tr("라이브러리") if not to else tr("넣을 것"))}

    def compare(self, pairs, accept=None, note=""):
        """나란히 비교하는 창을 띄운다. accept 를 주면 그 이름의 확인 단추가 생기고, 눌렀는지를 돌려준다."""
        return CompareDialog(self, pairs, accept, note).exec() == QDialog.Accepted

    def compare_rev(self):
        """개정 이력에서 고른 Rev ↔ 최신 Rev. 최신을 골랐으면 바로 앞 Rev 와 견준다."""
        sid, row = self.current_sid(), self.d_revs.currentRow()
        if not sid:
            return
        revs = [int(self.d_revs.item(r, 0).text().split()[0].lstrip("r")) for r in range(self.d_revs.rowCount())]   # 최신부터 ('r3 ◀' 표시 제외)
        if len(revs) < 2:
            return QMessageBox.information(self, tr("비교"), tr("Rev 가 하나뿐이라 견줄 것이 없습니다."))
        cur = self.slides[sid]["rev"]
        old = revs[row] if row >= 0 and revs[row] != cur else max(r for r in revs if r != cur)
        self.compare([{"title": f"{sid} · {self.slides[sid]['title']}\nRev {old}  →  Rev {cur}",
                       "left": self.lib_side(sid, old), "right": self.lib_side(sid, cur)}])

    def compare_usage(self):
        """사용처 표에서 고른 덱에 든 것 ↔ 라이브러리 최신."""
        picked = [self.usage_rows[i] for i in sorted({x.row() for x in self.d_usage.selectedIndexes()})]
        pairs = [p for p in (self.usage_pair(u["deck"], u["index"]) for u in picked) if p]
        if not pairs:
            return QMessageBox.information(self, tr("비교"), tr("사용처 표에서 최신이 아닌 덱(구버전·덱에서 고침·충돌)을 골라 주세요."))
        self.compare(pairs)

    def compare_status(self):
        """현황 표에서 고른 줄: 덱에 든 것 ↔ 라이브러리 최신."""
        picked = [self.status_rows[i] for i in sorted({x.row() for x in self.s_table.selectedIndexes()})]
        pairs = [p for p in (self.usage_pair(deck, index) for deck, index, _ in picked) if p]
        if not pairs:
            return QMessageBox.information(self, tr("비교"), tr("표에서 견줄 줄을 먼저 골라 주세요."))
        self.compare(pairs)

    def preview_grid(self):
        """목록에서 고른 슬라이드를 크게 본다. ← → 로 목록의 앞뒤 슬라이드로 넘어간다."""
        if not self.grid.currentItem():
            return
        ids = []
        for i in range(self.grid.count()):   # 덱 보기에서는 덱에 든 모습 그대로 (구버전·고친 것·라이브러리에 없는 장)
            it = self.grid.item(i)
            sid, occ, p = it.data(SID), it.data(SID + 2), it.data(PAGE)
            ids.append(self.page_side(p) if p else self.occ_side(sid, self.grid_deck, occ) if self.grid_deck and occ and occ[1] != "최신" else sid)
        dlg = PreviewDialog(self, ids, self.grid.currentRow())
        dlg.exec()
        if dlg.at != self.grid.currentRow():   # 넘겨 본 곳을 목록에서도 고른다
            self.grid.setCurrentRow(dlg.at)

    def eventFilter(self, obj, event):
        if event.type() == QEvent.KeyPress and obj is self.grid and self.grid.currentItem():
            key, ctrl = event.key(), bool(event.modifiers() & Qt.ControlModifier)
            if key == Qt.Key_Space:
                self.preview_grid()
            elif key in (Qt.Key_Return, Qt.Key_Enter) and ctrl:
                self.insert_selected()
            elif key in (Qt.Key_Return, Qt.Key_Enter):
                self.grid_double_clicked(self.grid.currentItem())
            elif key == Qt.Key_Delete:   # 덱 보기에서는 그 덱에서 빼고, 다른 보기에서는 라이브러리에서 제외한다
                self.remove_from_deck() if self.grid_deck else self.remove_selected()
            elif key == Qt.Key_C and ctrl:
                self.copy_ids()
            elif key == Qt.Key_Escape and self.similar and self.similar["kind"] == "slide":
                self.close_similar()
            else:
                return super().eventFilter(obj, event)
            return True
        if event.type() == QEvent.KeyPress and obj is self.search:
            if event.key() == Qt.Key_Down and self.grid.count():
                self.grid.setFocus()
                return True
            if event.key() == Qt.Key_Escape and self.search.text():
                self.search.clear()
                return True
        return super().eventFilter(obj, event)

    def open_backups(self):
        dlg = BackupDialog(self)
        dlg.exec()
        if dlg.changed:
            self.db = sdb.connect(self.cfg)
            self.reload()

    # ---------- 보기: 정렬·썸네일 크기, 즐겨찾기·모음, 키워드·메모, 오른쪽 클릭 메뉴 ----------

    THUMB = ((160, 90, 178, 176), (256, 144, 284, 236), (384, 216, 412, 310))   # 작게·보통·크게: 그림 가로·세로, 칸 가로·세로

    def apply_thumb_size(self):
        i = self.size_box.currentIndex()
        if i == 3:   # 목록: 작은 그림 옆에 글
            self.grid.setViewMode(QListWidget.ListMode)
            self.grid.setIconSize(QSize(128, 72))
            self.grid.setGridSize(QSize())
            self.grid.setSpacing(1)
        else:
            width, height, cell_w, cell_h = self.THUMB[i]
            self.grid.setViewMode(QListWidget.IconMode)
            self.grid.setIconSize(QSize(width, height))
            self.grid.setGridSize(QSize(cell_w, cell_h))
            self.grid.setSpacing(0)   # 칸끼리 붙여 놓는다 (칸의 테두리는 CellDelegate 가 그린다)
        self.grid.setResizeMode(QListWidget.Adjust)   # 보기 방식을 바꾸면 아래 셋이 기본값으로 돌아가므로 다시 정한다
        self.grid.setMovement(QListWidget.Static)
        self.grid.setWordWrap(True)

    def view_changed(self, *_):
        """정렬이나 썸네일 크기를 바꿨다. 다음에 켤 때도 그대로 쓴다."""
        self.settings.update(sort=self.sort.currentIndex(), thumb=self.size_box.currentIndex())
        self.save_settings()
        ids = self.picked_ids()
        self.apply_thumb_size()
        self.fill_grid()
        self.reselect(ids)

    def reselect(self, ids):
        """다시 그린 목록에서 이 슬라이드들을 다시 고른다 (보기는 바꾸지 않는다)."""
        want = set(ids)
        items = [self.grid.item(i) for i in range(self.grid.count()) if self.grid.item(i).data(SID) in want]
        if items:
            self.grid.setCurrentItem(items[0])
            for item in items[1:]:
                item.setSelected(True)
            self.grid.scrollToItem(items[0])

    def marks_changed(self, ids):
        """즐겨찾기·모음·키워드를 고친 뒤: 왼쪽 트리와 목록을 다시 그리고 고른 것을 되찾는다."""
        self.load_marks()
        self.fill_tree()
        self.fill_grid()
        self.reselect(ids)
        self.show_current()

    def focus_search(self):
        self.tabs.setCurrentIndex(0)
        self.search.setFocus()
        self.search.selectAll()

    def copy_ids(self):
        ids = self.picked_ids()
        if ids:
            QApplication.clipboard().setText(", ".join(ids))
            self.statusBar().showMessage(tr("ID 를 복사했습니다: {0}").format(', '.join(ids[:5])) + (" …" if len(ids) > 5 else ""), 5000)

    def toggle_favorite(self):
        """고른 슬라이드를 즐겨찾기에 넣는다. 모두 이미 들어 있으면 뺀다."""
        ids = self.picked_ids()
        if not ids or self.tabs.currentIndex() != 0:
            return
        if all(sid in self.fav for sid in ids):
            self.db.executemany("DELETE FROM collections WHERE name = ? AND slide_id = ?", [(sdb.FAVORITE, sid) for sid in ids])
        else:
            self.db.executemany("INSERT OR IGNORE INTO collections VALUES (?,?,?)", [(sdb.FAVORITE, sid, sdb.now()) for sid in ids])
        self.db.commit()
        self.marks_changed(ids)

    def ask_name(self, title, label, current=""):
        name, ok = QInputDialog.getText(self, title, label, QLineEdit.Normal, current)
        return name.strip() if ok else ""

    def add_to_group(self, name=None):
        """고른 슬라이드를 모음에 넣는다. name 이 없으면 새 모음의 이름을 묻는다."""
        ids = self.picked_ids()
        if not ids:
            return
        name = name or self.ask_name(tr("새 모음"), tr("고른 {0}장을 넣을 모음의 이름:").format(len(ids)))
        if not name or name == sdb.FAVORITE:
            return
        self.db.executemany("INSERT OR IGNORE INTO collections VALUES (?,?,?)", [(name, sid, sdb.now()) for sid in ids])
        self.db.commit()
        self.marks_changed(ids)
        self.statusBar().showMessage(tr("모음 '{name}' 에 {0}장을 넣었습니다 ({1}장).").format(len(ids), len(self.groups[name]), name=name), 6000)

    def remove_from_group(self, name):
        ids = self.picked_ids()
        self.db.executemany("DELETE FROM collections WHERE name = ? AND slide_id = ?", [(name, sid) for sid in ids])
        self.db.commit()
        self.marks_changed(ids)

    def rename_group(self, old):
        new = self.ask_name(tr("모음 이름 바꾸기"), tr("새 이름:"), old)
        if new and new not in (old, sdb.FAVORITE):   # 같은 이름의 모음이 이미 있으면 그 모음에 합쳐진다
            self.db.execute("INSERT OR IGNORE INTO collections SELECT ?, slide_id, added_at FROM collections WHERE name = ?", (new, old))
            self.db.execute("DELETE FROM collections WHERE name = ?", (old,))
            self.db.commit()
            self.marks_changed(self.picked_ids())

    def delete_group(self, name):
        if QMessageBox.question(self, tr("모음 지우기"), tr("모음 '{name}' 을(를) 지웁니다. 슬라이드는 그대로 남습니다. 계속할까요?").format(name=name)) == QMessageBox.Yes:
            self.db.execute("DELETE FROM collections WHERE name = ?", (name,))
            self.db.commit()
            self.marks_changed(self.picked_ids())

    def rename_category(self, old):
        new = self.ask_name(tr("분류 이름 바꾸기"), tr("'{old}' 의 새 이름 (이미 있는 분류 이름을 적으면 그 분류로 합쳐집니다):").format(old=old), old)
        if new and new != old:
            self.db.execute("UPDATE slides SET category = ? WHERE COALESCE(category, prefix) = ?", (new, old))
            self.db.commit()
            self.reload()

    def rename_keyword(self, old, new=None):
        """키워드의 이름을 바꾼다. new 가 빈 문자열이면 그 키워드를 모든 슬라이드에서 뗀다."""
        if new is None:
            new = self.ask_name(tr("키워드 이름 바꾸기"), tr("'{old}' 의 새 이름:").format(old=old), old)
            if not new or new == old:
                return
        for sid, s in self.slides.items():
            if old in self.words(s):
                s["keywords"] = ", ".join(dict.fromkeys(k for k in (new if k == old else k for k in self.words(s)) if k)) or None
                self.db.execute("UPDATE slides SET keywords = ? WHERE slide_id = ?", (s["keywords"], sid))
        self.db.commit()
        self.marks_changed(self.picked_ids())

    def edit_notes(self):
        """고른 슬라이드에 키워드와 메모를 붙인다. 여러 장이면 키워드를 더하기만 한다."""
        ids = self.picked_ids()
        if not ids or self.tabs.currentIndex() != 0:
            return
        dlg = NotesDialog(self, ids)
        if dlg.exec() != QDialog.Accepted:
            return
        words, memo = dlg.values()
        for sid in ids:
            s = self.slides[sid]
            if len(ids) > 1:
                words_, memo_ = list(dict.fromkeys(self.words(s) + words)), s["memo"]
            else:
                words_, memo_ = words, memo
            s["keywords"], s["memo"] = ", ".join(words_) or None, (memo_ or "").strip() or None
            self.db.execute("UPDATE slides SET keywords = ?, memo = ? WHERE slide_id = ?", (s["keywords"], s["memo"], sid))
        self.db.commit()
        self.marks_changed(ids)

    def role_menu(self, ids):
        """역할을 정하는 메뉴 (오른쪽 칸의 [역할 ✎], 목록의 오른쪽 클릭)."""
        m = QMenu(self)
        m.setToolTipsVisible(True)
        now = {self.slides[sid]["role"] or "" for sid in ids}
        guessed = [sid for sid in ids if not self.slides[sid]["role"] and sid in self.guess]
        if guessed:
            what = sim.ROLE_LABEL[self.guess[guessed[0]][0]] if len(guessed) == 1 else tr("{0}장").format(len(guessed))
            m.addAction(tr("제안대로 확정 ({what})").format(what=what), lambda: self.set_role(guessed, None))
            m.addSeparator()
        for name, label, _ in sim.ROLES:
            a = m.addAction(label, lambda name=name: self.set_role(ids, name))
            a.setCheckable(True)
            a.setChecked(now == {name})
        m.addSeparator()
        a = m.addAction(tr("역할 없음"), lambda: self.set_role(ids, ""))
        a.setToolTip(tr("정해 둔 역할을 지웁니다. 제목에 역할을 나타내는 낱말이 있으면 제안은 다시 붙습니다"))
        a.setEnabled(any(now))
        return m

    def set_role(self, ids, role):
        """고른 슬라이드의 역할을 정한다. role=None 이면 각자의 제안대로, "" 이면 지운다."""
        for sid in ids:
            value = self.guess[sid][0] if role is None else role
            self.slides[sid]["role"] = value or None
            self.db.execute("UPDATE slides SET role = ? WHERE slide_id = ?", (value or None, sid))
        self.db.commit()
        self.marks_changed(ids)
        if sim.np is not None:
            self.sim_timer.start()   # 정해 둔 역할이 바뀌었으니 이웃에 대한 제안을 다시 구한다

    def show_deck(self, deck, index=None):
        """왼쪽 트리에서 그 덱을 골라(접힌 상위 폴더는 펼쳐서), 그 덱의 슬라이드를 덱의 순서대로 보여 준다. index 를 주면 그 장의 칸을 고른다."""
        item = next((i for i in self.tree_items() if tuple(i.data(0, SID) or ()) == ("deck", deck)), None)
        if not item:
            return self.statusBar().showMessage(tr("왼쪽 트리에 이 덱이 없습니다: {0}").format(sdb.short(self.cfg, deck)), 8000)
        self.tabs.setCurrentIndex(0)
        self.search.clear()
        parent = item.parent()
        while parent is not None:   # 접혀 있으면 어느 폴더의 어느 파일인지 보이지 않는다
            parent.setExpanded(True)
            parent = parent.parent()
        self.tree.setCurrentItem(item)
        self.tree.scrollToItem(item, QAbstractItemView.PositionAtCenter)
        if index is not None:
            for i in range(self.grid.count()):
                occ = self.grid.item(i).data(SID + 2)
                if occ and occ[0] == index:
                    self.grid.setCurrentItem(self.grid.item(i))
                    self.grid.scrollToItem(self.grid.item(i), QAbstractItemView.PositionAtCenter)
                    break

    def grid_menu(self, item):
        """목록의 오른쪽 클릭 메뉴. 누른 칸이 고른 것에 들어 있지 않으면 그 칸만 고른다."""
        if not item.isSelected():
            self.grid.setCurrentItem(item)
        if item.data(PAGE):   # 라이브러리에 없는 장
            return self.page_menu(item.data(PAGE))
        ids = self.picked_ids()
        one, n = len(ids) == 1, "" if len(ids) == 1 else tr(" ({0}장)").format(len(ids))
        view = self.tree.currentItem().data(0, SID) if self.tree.currentItem() else None
        if self.similar and "ids" in self.similar:   # 비슷한 슬라이드 보기는 왼쪽 트리의 보기(덱·모음)와 상관없다
            view = None
        m = QMenu(self)
        m.addAction(tr("크게 보기\tSpace"), self.preview_grid)
        m.addAction(tr("≈ 비슷한 슬라이드 보기"), lambda: self.show_similar(ids[0])).setEnabled(one and sim.np is not None)
        m.addAction(tr("열린 덱에 넣기{n}\tCtrl+Enter").format(n=n), lambda: self.insert_selected())
        m.addAction(tr("덱 빌더에 추가{n}").format(n=n), lambda: [self.add_to_recipe(sid) for sid in ids])
        m.addSeparator()
        m.addAction(tr("원본 열기"), self.open_original).setEnabled(one)
        m.addAction(tr("최신과 비교…"), self.compare_rev).setEnabled(one and self.slides[ids[0]]["rev"] > 1)
        m.addAction(tr("계보 보기…"), lambda: LineageDialog(self, ids[0]).exec()).setEnabled(one)
        if one and self.slides[ids[0]]["rev"] > 1:   # Rev 차례 바꾸기 (덱 보기에서 그 장이 구버전이면 그 Rev 를 바로 최신으로)
            here = self.deck_rev_here() if item.data(SID) == ids[0] else None
            if here is not None and here != self.slides[ids[0]]["rev"]:
                m.addAction(tr("이 덱에 든 r{here} 를 최신으로 올리기").format(here=here), lambda: self.reorder_revs(top=here))
            m.addAction(tr("Rev 순서 바꾸기…"), lambda: self.reorder_revs())
        m.addSeparator()
        m.addAction((tr("★ 즐겨찾기에서 빼기") if all(sid in self.fav for sid in ids) else tr("★ 즐겨찾기에 추가")) + f"{n}\tCtrl+D", self.toggle_favorite)
        sub = m.addMenu(tr("모음에 넣기{n}").format(n=n))
        for name in sorted(g for g in self.groups if g != sdb.FAVORITE):
            sub.addAction(name, lambda name=name: self.add_to_group(name))
        if not sub.isEmpty():
            sub.addSeparator()
        sub.addAction(tr("새 모음…"), lambda: self.add_to_group())
        if view and view[0] == "group":
            m.addAction(tr("이 모음에서 빼기{n}").format(n=n), lambda: self.remove_from_group(view[1]))
        m.addAction(tr("키워드·메모…{n}\tF2").format(n=n), self.edit_notes)
        if sim.np is not None:
            sub = self.role_menu(ids)
            sub.setTitle(tr("역할{n}").format(n=n))
            m.addMenu(sub)
        m.addAction(tr("분류 바꾸기…{n}").format(n=n), self.change_category)
        m.addSeparator()
        m.addAction(tr("합치기…"), self.merge_selected).setEnabled(len(ids) > 1)
        if view and view[0] == "deck":   # 덱 보기의 Del 은 덱에서 빼기. 라이브러리 제외는 메뉴로만
            k = sum(1 for i in range(self.grid.count()) if self.grid.item(i).isSelected())
            m.addAction(tr("이 덱에서 빼기{0}\tDel").format('' if k == 1 else tr(" ({k}장)").format(k=k)), self.remove_from_deck)
            m.addAction(tr("라이브러리에서 제외{n}").format(n=n), self.remove_selected)
        else:
            m.addAction(tr("라이브러리에서 제외{n}\tDel").format(n=n), self.remove_selected)
        edited = self.edited_in_deck(view)
        if edited:   # 덱 보기: 그 덱에서 고친 것(충돌·덱에서 고침)을 현황 탭에 가지 않고 바로 처리한다
            m.addSeparator()
            self.add_resolve_actions(m, edited, tr("이 덱의 "))
        if view and view[0] == "deck" and one:   # 덱 보기: 이 덱의 고른 장을 최신 또는 고른 Rev 로 교체
            occs = [self.grid.item(i).data(SID + 2) for i in range(self.grid.count())
                    if self.grid.item(i).isSelected() and self.grid.item(i).data(SID) == ids[0]]
            targets = [(view[1], occ[0]) for occ in occs]
            at = ", ".join(f"#{i}" for _, i in targets[:6]) + (" …" if len(targets) > 6 else "")
            if not edited:
                m.addSeparator()
            m.addAction(tr("이 덱의 {at} 을 최신 슬라이드로 교체").format(at=at),
                        lambda: self.replace_targets([t for t, occ in zip(targets, occs) if occ[1] != "최신"])
                        ).setEnabled(any(occ[1] != "최신" for occ in occs))
            self.add_rev_menu(m, ids[0], targets, tr("이 덱의 {at} 을 ").format(at=at))
            failed = [self.occ_thumb(ids[0], view[1], occ) for occ in occs if occ[1] != "최신"]
            failed = [job for thumb, job in failed if job and str(thumb) in self.render_failed]
            if failed:
                m.addAction(tr("그림 다시 만들기"), lambda: self.redraw(view[1], failed))
        m.addSeparator()
        m.addAction(tr("ID 복사\tCtrl+C"), self.copy_ids)
        return m

    def add_rev_menu(self, m, sid, targets, where=""):
        """[다른 Rev 로 교체] 하위 메뉴: 최신이 아니라 고른 Rev 의 내용으로 바꾼다 (예: 이 덱은 r3 이어야 한다). 라이브러리에 그 Rev 의 파일이 있을 때만."""
        if self.slides[sid]["rev"] < 2:
            return
        sub = m.addMenu(tr("{where}다른 Rev 로 교체").format(where=where))
        cur = self.slides[sid]["rev"]
        for rev, date in self.db.execute("SELECT rev, first_seen FROM revisions WHERE slide_id = ? ORDER BY rev DESC", (sid,)):
            src = self.rev_source(sid, rev)
            act = sub.addAction(f"r{rev}" + (tr("  (최신)") if rev == cur else "") + (f"  ·  {date}" if date else "")
                                + ("" if src and not src[2] else tr("   — 파일이 보관되어 있지 않음")),
                                lambda rev=rev: self.replace_targets(list(targets), rev))
            act.setEnabled(bool(src) and not src[2])   # 덱에만 남은 Rev 는 넣을 파일이 없다
        sub.setToolTip(tr("고른 덱의 장을 최신이 아니라 이 Rev 의 내용으로 바꿉니다. 바꾼 뒤 그 장은 '구버전'으로 보입니다."))

    def edited_in_deck(self, view):
        """덱 보기에서 고른 칸 중 그 덱에서 고친 장(충돌·덱에서 고침): [(덱, 번호)]. 칸마다 한 장을 가리킨다."""
        if not view or view[0] != "deck":
            return []
        out = []
        for i in range(self.grid.count()):
            item = self.grid.item(i)
            occ = item.data(SID + 2) if item.isSelected() else None
            if occ and occ[1] in ("충돌", "로컬수정"):
                out.append((view[1], occ[0]))
        return list(dict.fromkeys(out))

    def add_resolve_actions(self, m, targets, where=""):
        """충돌·덱에서 고친 장을 새 Rev 로 올리거나 새 ID 로 만드는 메뉴 두 줄. 복제해서 고친 것으로 보이는 장만이면 새 ID 를 먼저 둔다."""
        decks = {d for d, _ in targets}
        at = (", ".join(f"#{i}" for _, i in targets[:6]) + (" …" if len(targets) > 6 else "") if len(decks) == 1
              else tr("덱 {0}곳의 {1}장").format(len(decks), len(targets)))
        rev = (tr("충돌: {where}{at} → 새 Rev 로 올리기").format(where=where, at=at), lambda: self.resolve_targets(targets, tr("충돌: 새 Rev 로 올리기"), "new_rev"))
        new = (tr("충돌: {where}{at} → 새 ID 로 만들기").format(where=where, at=at), lambda: self.resolve_targets(targets, tr("충돌: 새 ID 로 만들기"), "new_id"))
        if all(t in self.copied for t in targets):   # 같은 덱에 원래 내용이 그대로 있다 → 복제해서 다른 내용으로 고친 장일 가능성이 크다
            new = (new[0] + tr("  (복제해서 고친 장이면 이것)"), new[1])
            rev, new = new, rev
        m.addAction(*rev)
        m.addAction(*new)
        if len(targets) == 1:   # 최신보다 오래된 것을 고친 장: 고른 Rev 다음에 끼워 넣는다 (한 장씩)
            act = m.addAction(tr("충돌: {where}{at} → 중간 Rev 로 끼워 넣기…").format(where=where, at=at), lambda: self.resolve_targets(targets, tr("충돌: 중간 Rev 로 끼워 넣기"), "insert"))
            act.setToolTip(tr("이 장이 최신보다 오래된 판을 고친 것이면: 최신 위에 올리지 않고 고른 Rev 다음에 넣습니다. 뒤 번호는 밀리고 최신은 그대로입니다."))

    def usage_menu(self, row):
        """사용처 표의 오른쪽 클릭 메뉴."""
        if row not in {x.row() for x in self.d_usage.selectedIndexes()}:
            self.d_usage.selectRow(row)
        u = self.usage_rows[row]
        m = QMenu(self)
        m.addAction(tr("덱 열기"), lambda: self.open_deck(u["deck"]))
        m.addAction(tr("덱이 있는 폴더 열기"), lambda: os.startfile(Path(u["deck"]).parent))
        m.addAction(tr("이 덱의 슬라이드 보기 (#{0} 로)").format(u['index']), lambda: self.show_deck(u["deck"], u["index"]))
        m.addSeparator()
        m.addAction(tr("바꾸기 전 비교…"), self.compare_usage).setEnabled(u["state"] != "최신")
        m.addAction(tr("최신 슬라이드로 교체"), lambda: self.replace_selected()).setEnabled(u["state"] != "최신")
        sid = self.current_sid()
        picked = [self.usage_rows[i] for i in sorted({x.row() for x in self.d_usage.selectedIndexes()})]
        if sid:   # 최신이 아닌 특정 Rev 로 넣고 싶을 때 (예: 이 덱은 r3 이어야 한다)
            self.add_rev_menu(m, sid, [(p["deck"], p["index"]) for p in picked])
        m.addAction(tr("서식 수정을 새 Rev 로…"), self.promote_manual).setEnabled(u["state"] == "최신")
        picked = [self.usage_rows[i] for i in sorted({x.row() for x in self.d_usage.selectedIndexes()})]
        edited = [(p["deck"], p["index"]) for p in picked if p["state"] in ("충돌", "로컬수정")]
        if edited:   # 그 덱에서 고친 장: 현황 탭에 가지 않고 여기서 바로 처리한다
            m.addSeparator()
            self.add_resolve_actions(m, edited, Path(edited[0][0]).name + " " if len({d for d, _ in edited}) == 1 else "")
        return m

    def tree_menu(self, item):
        """왼쪽 트리의 오른쪽 클릭 메뉴: 덱·폴더 열기, 모음·분류·키워드의 이름 바꾸기와 지우기."""
        d = tuple(item.data(0, SID) or ())
        kind = d[0] if d else None
        m = QMenu(self)
        if kind == "deck":
            m.addAction(tr("파일 열기"), lambda: self.open_deck(d[1]))
            m.addAction(tr("폴더 열기"), lambda: os.startfile(Path(d[1]).parent))
        elif kind == "cloud":
            act = m.addAction(tr("☁ 이 PC 로 받아서 읽기 ({0})").format(human_size(self.cloud.get(d[1], 0))), lambda: self.ask_download([d[1]]))
            if d[1] in self.cloud_wait:
                act.setText(tr("☁ 받는 중…"))
                act.setEnabled(False)
            m.addAction(tr("폴더 열기"), lambda: os.startfile(Path(d[1]).parent))
        elif kind == "folder":
            m.addAction(tr("폴더 열기"), lambda: os.startfile(d[1]))
            cloud = [p for p in self.folder_cloud.get(d[1], []) if p not in self.cloud_wait]
            if cloud:
                m.addAction(tr("☁ 이 폴더의 못 읽은 PPT {0}개 이 PC 로 받기 ({1})").format(len(cloud), human_size(sum(self.cloud.get(p, 0) for p in cloud))),
                            lambda: self.ask_download(cloud))
            m.addSeparator()
            owner = sdb.update_owner(self.cfg, d[1])
            act = m.addAction(tr("이 폴더의 덱은 고쳐도 됨 (교체 대상 ✎)"), lambda: self.set_update_folder(d[1], owner is None))
            act.setCheckable(True)
            act.setChecked(owner is not None)
            if owner is not None and owner != Path(d[1]):   # 상위 폴더에서 정한 것은 거기서 푼다 (하위 폴더 하나만 빼는 기능은 두지 않는다)
                act.setText(tr("이 폴더의 덱은 고쳐도 됨 — 상위 폴더 '{0}' 에서 정함").format(owner.name))
                act.setEnabled(False)
        elif kind == "group":
            m.addAction(tr("모음 이름 바꾸기…"), lambda: self.rename_group(d[1]))
            m.addAction(tr("모음 지우기"), lambda: self.delete_group(d[1]))
        elif kind == "category":
            m.addAction(tr("분류 이름 바꾸기…"), lambda: self.rename_category(d[1]))
        elif kind == "keyword":
            m.addAction(tr("키워드 이름 바꾸기…"), lambda: self.rename_keyword(d[1]))
            m.addAction(tr("이 키워드 떼기 (모든 슬라이드에서)"), lambda: self.rename_keyword(d[1], ""))
        return m

    def set_update_folder(self, folder, on):
        """왼쪽 트리에서 폴더를 교체 대상(덱을 고쳐도 되는 곳)에 넣거나 뺀다. 설정 창에서 체크하는 것과 같다.

        설정만 저장하고 스캔은 하지 않는다. 할 일을 다시 계산하므로, 태그를 적을 덱이 생기면 할 일 줄에 나온다.
        """
        if any(not t.light for t in self.tasks):
            return QMessageBox.information(self, tr("교체 대상 폴더"), tr("스캔·교체가 끝난 뒤에 해 주세요."))
        name, roots = Path(folder).name, sdb.update_roots(self.cfg)
        if on:
            inner = [r for r in roots if r.is_relative_to(folder)]
            text = (tr("'{name}' 폴더(하위 폴더 포함)의 덱 {0}개를 교체 대상으로 합니다.\n\n다음 스캔 때 이 덱들에 태그를 적고(먼저 백업), [구버전 최신화]가 구버전 슬라이드를 바꿀 수 있게 됩니다.\n앞으로 이 폴더 안에 생기는 폴더도 함께 대상이 됩니다.").format(len(self.folder_decks.get(folder, [])), name=name)
                    + (tr("\n\n이 안에 따로 정해 둔 교체 대상 폴더 {0}개는 이 폴더로 합쳐집니다.").format(len(inner)) if inner else "")
                    + tr("\n\n계속할까요?"))
            if QMessageBox.question(self, tr("교체 대상 폴더"), text) != QMessageBox.Yes:
                return
            folders = sdb.minimal_folders([str(r) for r in roots] + [folder])
            msg = tr("'{name}' 폴더를 교체 대상에 넣었습니다. 태그를 적을 덱이 있으면 할 일 줄에 나옵니다.").format(name=name)
        else:
            folders = [str(r) for r in roots if r != Path(folder)]
            msg = tr("'{name}' 폴더를 교체 대상에서 뺐습니다. 덱에 적힌 태그는 그대로 두고, 일괄 교체에서만 빠집니다.").format(name=name)
        self.cfg["update_folders"] = folders   # 같은 dict 를 고친다 (open_settings 참고)
        sdb.save_config(self.cfg)
        self.mark_update_folders()
        self.statusBar().showMessage(msg, 10000)
        self.recheck()

    def recheck(self):
        """설정을 바꾼 뒤 할 일을 다시 계산한다. 확인이 도는 중이면 그것이 끝난 뒤에 한 번 더 한다 (바뀐 설정으로 계산하도록)."""
        if self.checking:
            return QTimer.singleShot(500, self.recheck)
        self.auto_check()

    def status_menu(self, row):
        """현황 표의 오른쪽 클릭 메뉴."""
        if row not in {x.row() for x in self.s_table.selectedIndexes()}:
            self.s_table.selectRow(row)
        deck, index, state = self.status_rows[row]
        sid = self.s_table.item(row, 3).text()
        m = QMenu(self)
        m.addAction(tr("덱 열기"), lambda: self.open_deck(deck))
        m.addAction(tr("나란히 비교…"), self.compare_status)
        m.addAction(tr("라이브러리 탭에서 이 덱의 #{index} 보기").format(index=index), lambda: self.show_deck(deck, index))   # 왼쪽 트리의 그 덱을 펼쳐 고르고 그 장의 칸을 고른다
        m.addAction(tr("라이브러리 탭에서 {sid} 보기 (전체 목록)").format(sid=sid), lambda: self.show_slides([sid]))
        return m

    # ---------- 할 일: 켤 때 확인, 할 일 줄 ----------

    def auto_check(self):
        """바뀐 덱만 다시 읽어 사용처를 맞추고, 스캔하면 할 일(등록·개정·태그·삭제)을 계산해 '할 일' 줄에 알린다.

        PowerPoint 를 쓰지 않고 등록도 하지 않는다. 켤 때, 그리고 대장을 바꾸는 작업이 끝날 때마다 한다.
        """
        if self.checking:
            return
        if self.tasks or self.moving or self.scanning:   # 다른 작업이 끝난 뒤에 한다 (라이브러리를 옮기는 중이면 옮긴 뒤에, 스캔 중이면 스캔 뒤에)
            return self.check_timer.start()
        cfg = self.cfg
        self.checking = True
        self.fill_todo()

        def done(result, err):
            self.checking = False
            if err:
                self.plan = None
                self.checked_at = tr("확인하지 못함 ({0})").format(err[:60])
                return self.fill_todo()
            self.plan, changed = result
            self.checked_at = time.strftime("%H:%M")
            cloud_changed = self.update_cloud()
            if changed:   # 덱이 바뀌어 사용처가 달라졌다
                self.db = sdb.connect(self.cfg)
                self.reload()
            else:
                if cloud_changed:   # 못 읽은 PPT(☁)가 생기거나 없어졌으면 트리만 다시 그린다
                    self.fill_tree()
                self.fill_todo()
            self.housekeep()

        self.start(lambda task: sy.quick_check(cfg, sdb.connect(cfg)), done, light=True)

    def housekeep(self, days=None, after=None):
        """기한이 지난 보관분(덱 백업·제외 보관·이전 Rev 파일)을 지우고 용량을 다시 잰다. 켤 때와 대장이 바뀐 뒤에 한다.
        days: 설정 대신 쓸 보관 기한 (설정 창의 [지금 정리]). after(요약, 용량): 끝난 뒤 부를 것"""
        if getattr(self, "keeping", False) or self.scanning or self.moving or any(not t.light for t in self.tasks):
            return
        cfg, lib = self.cfg, self.lib
        self.keeping = True

        def done(result, err):
            self.keeping = False
            if err:
                self.statusBar().showMessage(tr("보관 정리를 하지 못했습니다: ") + err[:120], 10000)
                return after and after(None, None)
            summary, self.usage = result
            self.pruned = summary
            freed = summary["before"] - summary["after"]
            if freed > 0:
                self.statusBar().showMessage(tr("보관분 정리 — {0} — {1} 비움").format(slidelib.prune_text(summary), human_size(freed))
                                             + (tr(" (지금 {0:.2f}GB / 한도 {1:g}GB)").format(summary['after'] / 1e9, summary['limit'] / 1e9) if summary["limit"] else ""), 20000)
                self.db = sdb.connect(self.cfg)   # 제외 보관을 완전히 지운 것, 이전 Rev 파일 없음이 대장에 적혔다
            self.fill_todo()
            if after:
                after(summary, self.usage)

        def work(task):
            db = sdb.connect(cfg)
            result = slidelib.prune_storage(cfg, db, lib, True, days, True if days else None)
            if cfg.get("skip_media"):   # 규칙이 '동영상·오디오는 등록하지 않음'인데 전에 등록된 것이 남아 있으면 알린다
                self.media_left = slidelib.media_slides(db, lib)
            return result, slidelib.storage_usage(lib)

        self.start(work, done, light=True)

    def drop_unused(self, need):
        """한도를 맞추려고 오래 안 쓴 슬라이드를 뺀다 ('할 일' 줄에서). 목록을 보여 주고 확인한 뒤 ID 단위로 바로 지운다."""
        title = tr("오래 안 쓴 슬라이드 빼기")
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        lines = "\n".join(tr("   {sid}  마지막 사용 {day}  {0}  {1}").format(human_size(size), (self.slides.get(sid) or {}).get('title', '')[:30], sid=sid, day=day) for sid, day, size in need[:15])
        if QMessageBox.question(self, title, tr("한도를 맞추려면 오래 안 쓴 슬라이드 {0}장({1})을 빼야 합니다.\n마지막으로 쓰인 날이 오래된 순입니다:\n{lines}").format(len(need), human_size(sum(s for _, _, s in need)), lines=lines) + (tr("\n   … 외 {0}장").format(len(need) - 15) if len(need) > 15 else "")
                                + tr("\n\nID 단위로(현재본·이전 Rev·썸네일 함께) 지금 완전히 지웁니다. [제외한 슬라이드…]에서 되살릴 수 없습니다. 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 지울까요?"),
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        cfg, lib = self.cfg, self.lib
        ids = [sid for sid, _, _ in need]
        notes = {sid: tr("마지막 사용 {day} · 한도 맞춤").format(day=day) for sid, day, _ in need}

        def done(_, err):
            self.db = sdb.connect(self.cfg)
            self.reload()
            if err:
                return QMessageBox.warning(self, title, err)
            self.statusBar().showMessage(tr("{0}장을 뺐습니다.").format(len(ids)), 8000)
            self.housekeep()

        self.start(lambda task: slidelib.drop_aged(cfg, sdb.connect(cfg), lib, ids, True, notes), done)

    def drop_media(self):
        """전에 등록된 동영상·오디오 슬라이드를 한 번에 라이브러리에서 뺀다 (제외 보관으로)."""
        title = tr("동영상·오디오 슬라이드 빼기")
        media = getattr(self, "media_left", None) or []
        if not media:
            return
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        lines = "\n".join(f"   {sid}  {tr(kind)}  {human_size(size)}  {(self.slides.get(sid) or {}).get('title', '')[:30]}" for sid, kind, size in media[:15])
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle(title)
        box.setText(tr("동영상·오디오가 든 슬라이드 {0}장({1})을 라이브러리에서 뺍니다.\n{lines}").format(len(media), human_size(sum(s for _, _, s in media)), lines=lines)
                    + (tr("\n   … 외 {0}장").format(len(media) - 15) if len(media) > 15 else "")
                    + tr("\n\n다시 등록하지 않습니다. 덱에 든 장은 그대로이며 덱 보기에 회색 칸 '동영상'으로 보이고, "
                    "다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로]로 덱 파일에서 복사합니다.\n\n"
                    "  · 보관 후 삭제: 파일을 제외 보관으로 옮기고 보관 기한이 지나면 지웁니다 (그때까지 [제외한 슬라이드…]에서 되살릴 수 있음)\n"
                    "  · 바로 삭제: 지금 완전히 지워 용량을 바로 비웁니다 (덱에 그대로 있으니 규칙을 끄고 다시 스캔하면 다시 등록됨)"))
        b_keep = box.addButton(tr("보관 후 삭제"), QMessageBox.AcceptRole)
        b_now = box.addButton(tr("바로 삭제"), QMessageBox.AcceptRole)
        box.addButton(tr("취소"), QMessageBox.RejectRole)
        box.exec()
        if box.clickedButton() not in (b_keep, b_now):
            return
        purge_now = box.clickedButton() is b_now
        cfg, lib = self.cfg, self.lib
        ids = [sid for sid, _, _ in media]

        def work(task):
            db = sdb.connect(cfg)
            captured(slidelib.remove, cfg, db, lib, ids, True, "manual", tr("동영상 제외"))
            if purge_now:
                slidelib.purge(db, lib, ids)

        def done(text, err):
            self.db = sdb.connect(self.cfg)
            self.media_left = []
            self.reload()
            if err:
                return QMessageBox.warning(self, title, err)
            self.statusBar().showMessage(tr("동영상·오디오 슬라이드 {0}장을 뺐습니다.").format(len(ids)) + (tr(" (바로 삭제)") if purge_now else tr(" (제외 보관)")), 8000)
            self.housekeep()

        self.start(work, done)

    def fill_todo(self):
        """'할 일' 줄을 채운다: 확인이 필요한 것, 작업 덱의 구버전, 스캔하면 할 일, 건너뛴 파일. 누르면 그곳으로 간다."""
        if not hasattr(self, "todo_lay"):
            return
        while self.todo_lay.count():
            w = self.todo_lay.takeAt(0).widget()
            if w:
                w.deleteLater()
        count = lambda where: self.db.execute(
            "SELECT COUNT(*) FROM usages u JOIN decks d ON d.path = u.deck_path WHERE " + where).fetchone()[0]
        items = []
        n_conflict, n_stale = count("u.state = '충돌'"), count("u.state = '구버전' AND d.updatable = 1")
        if n_conflict:   # 덱에서 고친 것(로컬수정)은 스캔 때 저절로 새 Rev 가 되므로 아래 '스캔하면'의 등록·개정에 든다
            items.append((tr("⚠ 확인이 필요한 것 {n_conflict}건").format(n_conflict=n_conflict), tr("자동으로 정할 수 없는 충돌: 구버전 슬라이드를 덱에서 고쳤거나, 두 덱이 같은 Rev 를 서로 다르게 고친 것. "
                          "현황 탭에서 새 Rev 로 올릴지, 새 슬라이드로 만들지 정합니다"),
                          lambda: self.goto_status(("충돌",))))
        if n_stale:
            items.append((tr("작업 덱에 구버전 {n_stale}장").format(n_stale=n_stale), tr("교체 대상 폴더의 덱에 라이브러리 최신이 아닌 슬라이드가 들어 있습니다. 현황 탭에서 비교하고 교체합니다"),
                          lambda: self.goto_status(("구버전",))))
        p = self.plan
        if p:
            parts = [tr("등록·개정 {0}건").format(p['files']) if p["files"] else "", tr("태그 적을 덱 {0}개").format(len(p['retag'])) if p["retag"] else "",
                     tr("없어진 파일의 슬라이드 {0}건").format(len(p['purge'])) if p["purge"] else "", tr("되살릴 것 {0}건").format(len(p['restore'])) if p["restore"] else "",
                     tr("쓰는 덱이 없는 Rev 정리 {0}개").format(len(p['tidy'])) if p.get("tidy") else ""]
            if any(parts):
                items.append((tr("⟳ 스캔하면: ") + ", ".join(x for x in parts if x) + (tr(" (약 {0}분)").format(p['minutes']) if p["minutes"] else ""),
                              tr("누르면 [다시 스캔]과 같습니다. 덱에서 고친 슬라이드도 이때 새 Rev 가 됩니다. 무엇을 할지 먼저 보여 주고 확인을 받습니다"), self.rescan))
            if p.get("tidy_held"):
                items.append((tr("쓰는 덱이 없는 Rev {0}개 — 자동 정리 안 함").format(p['tidy_held']),
                              tr("덱이 쓰는 슬라이드가 라이브러리의 절반도 안 됩니다. 덱을 제대로 읽지 못했을 수 있어 자동으로 정리하지 않았습니다. "
                              "스캔 폴더와 건너뛴 파일을 확인하세요. 정말 빼려면 개정 이력 표의 오른쪽 클릭 → [rN 만 라이브러리에서 제외]"),
                              self.show_skipped))
            others = [s for s in p["skipped_files"] if s[1] != sy.ONLINE]
            if self.cloud_wait:
                items.append((tr("☁ OneDrive 에서 받는 중… {0}개 남음").format(len(self.cloud_wait)), tr("다 받으면 자동으로 읽습니다. 그동안 계속 쓰셔도 됩니다"),
                              self.show_skipped))
            elif self.cloud:
                items.append((tr("☁ 아직 못 읽은 PPT {0}개 (OneDrive 에만 있음)").format(len(self.cloud)),
                              tr("OneDrive 에만 있어 이 PC 에 내용이 없는 PPT 입니다. 누르면 골라서 이 PC 로 받고, 다 받으면 자동으로 읽습니다"),
                              self.show_skipped))
            if others:
                items.append((tr("건너뛴 파일 {0}개").format(len(others)), tr("읽지 못한 파일. 누르면 목록과 까닭을 봅니다"), self.show_skipped))
            if p["skipped_open"]:
                items.append((tr("열려 있어 건너뛴 덱 {0}개").format(len(p['skipped_open'])), tr("다른 PC 에서 열려 있거나 PowerPoint 가 응답하지 않아, 이번 확인에서 고친 것을 올리지 않은 덱. "
                              "이 PC 의 PowerPoint 에 열린 덱은 닫지 않아도 읽습니다"),
                              self.show_skipped))
        usage, limit = getattr(self, "usage", None), float(self.cfg.get("max_gb") or 0)
        pruned = getattr(self, "pruned", None) or {}
        if usage and limit and usage["전체"][0] > limit * 1e9:   # 보관분을 다 지워도 넘는다 (정리는 housekeep 이 이미 했다)
            need = pruned.get("unused_needed") or []
            if need:
                items.append((tr("💾 라이브러리 {0:.1f}GB — 한도 {limit:g}GB 초과. 오래 안 쓴 슬라이드 {1}장({2})을 빼면 맞음").format(usage['전체'][0] / 1e9, len(need), human_size(sum(s for _, _, s in need)), limit=limit),
                              tr("덱 백업·제외 보관은 이미 지웠습니다. 누르면 마지막으로 쓰인 날이 오래된 순으로 뺄 슬라이드 목록을 보여 주고 확인한 뒤 뺍니다 "
                              "(ID 단위, 바로 삭제. 뺀 뒤의 새 덱에 나타나면 다시 등록됩니다)"),
                              lambda: self.drop_unused(need)))
            else:
                items.append((tr("💾 라이브러리 {0:.1f}GB — 한도 {limit:g}GB 초과").format(usage['전체'][0] / 1e9, limit=limit),
                              tr("뺄 수 있는 것을 다 빼도 한도를 넘습니다. 설정의 [용량·보관]에서 한도를 올리거나, 목록을 '용량 큰 순'으로 놓고 안 쓰는 슬라이드를 제외하세요"),
                              lambda: self.open_settings(tab=2)))
        media = getattr(self, "media_left", None)
        if media and self.cfg.get("skip_media"):
            items.append((tr("🎬 동영상·오디오가 든 슬라이드 {0}장({1})이 라이브러리에 있음").format(len(media), human_size(sum(s for _, _, s in media))),
                          tr("등록 규칙이 '동영상·오디오는 등록하지 않음'인데 전에 등록된 것입니다. 누르면 목록을 보고 한 번에 뺍니다 "
                          "(다른 덱에 넣을 때는 덱 보기에서 [열린 덱에 넣기 → 이 덱에 든 모습 그대로])"),
                          self.drop_media))
        # 알림 띠는 할 일이 있을 때만 보인다. 닫으면 같은 내용으로는 다시 뜨지 않고, 내용이 바뀌면 다시 뜬다
        shown = tuple(text for text, _, _ in items)
        self.todo.setVisible(bool(items) and shown != self.todo_closed and not self.compact)
        if not items:
            self.todo_closed = None
            return
        title = QLabel(tr("ⓘ 할 일"))
        title.setStyleSheet("font-weight: bold;")
        self.todo_lay.addWidget(title)
        for text, tip, fn in items:
            b = QPushButton(text)
            b.setObjectName("link")
            b.setToolTip(tip)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _=False, fn=fn: fn())
            self.todo_lay.addWidget(b)
        self.todo_lay.addStretch()
        state = QLabel(tr("덱이 바뀌었는지 확인하는 중…") if self.checking else (tr("마지막 확인 {0}").format(self.checked_at) if self.checked_at else ""))
        state.setObjectName("muted")
        self.todo_lay.addWidget(state)
        again = QPushButton(tr("다시 확인"))
        again.setObjectName("link")
        again.setToolTip(tr("덱이 바뀌었는지 지금 다시 확인합니다 (PowerPoint 없이 읽기만, 몇 초)"))
        again.setEnabled(not self.checking)
        again.clicked.connect(self.auto_check)
        self.todo_lay.addWidget(again)
        close = QPushButton("✕")
        close.setObjectName("link")
        close.setToolTip(tr("이 알림을 닫습니다. 할 일의 내용이 바뀌면 다시 나타납니다 (현황 탭에서는 언제나 볼 수 있습니다)"))

        def hide():
            self.todo_closed = shown
            self.todo.hide()

        close.clicked.connect(hide)
        self.todo_lay.addWidget(close)

    def goto_status(self, states):
        """현황 탭으로 가서 그 상태만 보이게 거르고 첫 줄을 고른다."""
        self.tabs.setCurrentIndex(2)
        if hasattr(self, "s_filter"):   # '할 일' 줄에서 왔으면 그 상태만 본다 (구버전은 교체 대상 덱만)
            self.s_filter.setCurrentIndex(next((k for k, v in self.FILTER_STATES.items() if set(v) == set(states)), 0))
            if states == ("구버전",):
                self.s_only_updatable.setChecked(True)
        row = next((i for i, (_, _, st) in enumerate(self.status_rows) if st in states and not self.s_table.isRowHidden(i)), None)
        if row is not None:
            self.s_table.selectRow(row)
            self.s_table.scrollToItem(self.s_table.item(row, 0))

    def show_skipped(self):
        SkippedDialog(self).exec()

    # ---------- OneDrive 에만 있는 PPT(☁) 받기 ----------

    def update_cloud(self):
        """마지막 확인에서 OneDrive 에만 있어 못 읽은 PPT 를 self.cloud 에 둔다. 바뀌었으면 True."""
        cloud = {}
        for entry in (self.plan or {}).get("skipped_files", []):
            if len(entry) == 3 and entry[1] == sy.ONLINE:
                try:
                    cloud[entry[2]] = os.stat(entry[2]).st_size
                except OSError:
                    pass
        changed, self.cloud = cloud != self.cloud, cloud
        return changed

    def ask_download(self, paths):
        """골라 둔 ☁ PPT 를 이 PC 로 받을지 크기를 보여 주고 묻는다. 예 → download_cloud."""
        paths = [p for p in paths if p not in self.cloud_wait]
        if not paths:
            return
        size = sum(self.cloud.get(p) or os.stat(p).st_size for p in paths)
        text = (tr("OneDrive 에만 있는 PPT {0}개(총 {1})를 이 PC 로 받습니다.\n\n").format(len(paths), human_size(size))
                + "".join(f"   {sdb.short(self.cfg, p)}  ({human_size(self.cloud.get(p, 0))})\n" for p in paths[:8])
                + (tr("   … 외 {0}개\n").format(len(paths) - 8) if len(paths) > 8 else "")
                + tr("\n'이 장치에 항상 유지'로 바뀌어 앞으로도 이 PC 에 남습니다. 폴더 안의 다른 파일은 받지 않습니다.\n"
                  "받는 것은 OneDrive 가 뒤에서 하므로 그동안 계속 쓰셔도 됩니다. 다 받으면 자동으로 읽습니다.\n\n받을까요?"))
        if QMessageBox.question(self, tr("이 PC 로 받기"), text) == QMessageBox.Yes:
            self.download_cloud(paths)

    def download_cloud(self, paths):
        """☁ PPT 를 '이 장치에 항상 유지'로 바꿔 OneDrive 가 받게 하고, 다 받을 때까지 지켜보며 받은 것부터 읽는다."""
        failed = slidelib.keep_on_device(paths)
        if failed:
            QMessageBox.warning(self, tr("이 PC 로 받기"), tr("다음 파일은 받게 하지 못했습니다:\n")
                                + "\n".join(f"{sdb.short(self.cfg, p)}: {why}" for p, why in failed[:10]))
        self.cloud_wait |= set(paths) - {p for p, _ in failed}
        self.cloud_since = time.time()
        self.fill_tree()
        self.poll_cloud()
        if self.cloud_wait:
            self.cloud_timer.start()

    def poll_cloud(self):
        """받는 중인 파일을 3초마다 본다. 다 받은 것이 있으면 다시 확인해 읽는다. 모두 받았거나 30분이 지나면 그만 본다."""
        done = {p for p in self.cloud_wait if not slidelib.is_online_only(p)}
        self.cloud_wait -= done
        self.cloud_read = self.cloud_read or bool(done)
        if self.cloud_read and not (self.checking or self.tasks or self.moving):   # 받은 것을 읽는다 (확인이 도는 중이면 다음 번에)
            self.cloud_read = False
            self.auto_check()
        left = len(self.cloud_wait)
        if not left and not self.cloud_read:
            self.cloud_timer.stop()
            if done:
                self.statusBar().showMessage(tr("☁ OneDrive 에서 다 받았습니다. 읽어서 사용처에 넣는 중…"), 8000)
        elif left and time.time() - self.cloud_since > 1800:
            self.cloud_timer.stop()
            self.cloud_wait.clear()
            QMessageBox.information(self, tr("이 PC 로 받기"), tr("30분이 지나도 OneDrive 가 다 받지 못했습니다 ({left}개).\nOneDrive 가 켜져 있고 로그인되어 있는지 확인하세요. 다 받은 뒤 [다시 확인]을 누르면 읽습니다.").format(left=left))
        elif left:
            self.statusBar().showMessage(tr("☁ OneDrive 에서 받는 중… {left}개 남음 (그동안 계속 쓰셔도 됩니다)").format(left=left))
        self.fill_todo()

    # ---------- 덱 빌더: 끌어다 담기, 지난 덱에서 시작하기 ----------

    def insert_recipe(self, ids, row):
        """구성안의 row 자리에 슬라이드들을 넣는다 (왼쪽 목록에서 끌어다 놓았을 때)."""
        ids = [sid for sid in ids if sid in self.slides]
        for k, sid in enumerate(ids):
            item = QListWidgetItem(self.icons[sid], "")
            item.setData(SID, sid)
            self.recipe.insertItem(row + k, item)
        self.renumber()
        self.recipe.clearSelection()
        for k in range(len(ids)):
            self.recipe.item(row + k).setSelected(True)
        if ids:
            self.recipe.scrollToItem(self.recipe.item(row))
            self.statusBar().showMessage(tr("구성안 {0}번 자리에 {1}장을 넣었습니다 ({2}장)").format(row + 1, len(ids), self.recipe.count()), 4000)

    def deck_slides_in_order(self, path):
        """덱에 든 슬라이드를 덱의 순서대로: [{"index", "sid", "rev", "state", "hidden"}], 그리고 라이브러리에 없는 장의 번호들.

        대장에 있는 덱이면 지난 스캔(켤 때의 확인 포함) 결과를 쓰고, 아니면 파일을 읽어 내용으로 찾는다.
        """
        cached = self.db.execute("SELECT mtime, size, data FROM deck_cache WHERE path = ?", (path,)).fetchone()
        st = Path(path).stat()
        rows = json.loads(cached[2]) if cached and (cached[0], cached[1]) == (st.st_mtime, st.st_size) else sy.scan_slides(path)
        rows = [dict(r, deck=path) for r in rows]
        K = sy.Known(self.db)
        K.mark_copies(rows)   # 덱 안에서 복제해 고친 장은 원본의 슬라이드로 치지 않는다
        found, missing = [], []
        for r in rows:
            u = sy.classify(r, K)
            if u and u["sid"] in self.slides:
                found.append({"index": r["index"], "sid": u["sid"], "rev": u["rev"], "state": u["state"], "hidden": r.get("hidden")})
            else:
                missing.append(r["index"])
        return found, missing

    def start_from_deck(self):
        """지난 덱을 골라, 그 덱에 든 라이브러리 슬라이드를 덱의 순서대로 구성안에 담는다. [PPT 만들기]를 누르면 모두 최신 Rev 로 들어간다."""
        dlg = DeckPickDialog(self)
        if dlg.exec() != QDialog.Accepted or not dlg.path:
            return
        path = dlg.path
        if self.recipe.count() and QMessageBox.question(self, tr("지난 덱에서 시작"), tr("지금 구성안의 {0}장을 비우고 불러올까요?").format(self.recipe.count())) != QMessageBox.Yes:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            found, missing = self.deck_slides_in_order(path)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            return QMessageBox.warning(self, tr("지난 덱에서 시작"), tr("덱을 읽지 못했습니다.\n{path}\n({e})").format(path=path, e=e))
        QApplication.restoreOverrideCursor()
        self.recipe.clear()
        for f in found:
            item = QListWidgetItem(self.icons[f["sid"]], "")
            item.setData(SID, f["sid"])
            self.recipe.addItem(item)
        self.renumber()
        self.template.setText(path)   # 그 덱의 마스터를 그대로 쓴다
        self.output.setText(str(Path.home() / "Desktop" / tr("{0}_최신_{1}.pptx").format(Path(path).stem, time.strftime('%y%m%d'))))
        old = [f for f in found if f["state"] == "구버전"]
        edited = [f for f in found if f["state"] in ("로컬수정", "충돌")]
        hidden = [f for f in found if f["hidden"]]
        lines = [tr("{0}\n덱 {1}장 중 라이브러리에 있는 {2}장을 덱의 순서대로 담았습니다. [PPT 만들기]를 누르면 모두 라이브러리 최신 Rev 로 들어갑니다.").format(Path(path).name, len(found) + len(missing), len(found))]
        if old:
            lines.append(tr("· 이 덱에 구버전으로 들어 있던 {0}장은 최신 Rev 로 바뀌어 들어갑니다: ").format(len(old)) + ", ".join(f"#{f['index']} {f['sid']}" for f in old[:6]) + (" …" if len(old) > 6 else ""))
        if edited:
            lines.append(tr("· 이 덱에서 고친 {0}장은 고친 내용 대신 라이브러리 최신이 들어갑니다. 고친 것을 살리려면 덱을 닫고 [다시 스캔]으로 먼저 새 Rev 로 올리세요: ").format(len(edited))
                         + ", ".join(f"#{f['index']} {f['sid']}" for f in edited[:6]))
        if missing:
            lines.append(tr("· 라이브러리에 없는 {0}장(표지·목차·간지, 아직 등록하지 않은 새 슬라이드)은 빠집니다: #").format(len(missing)) + ", #".join(map(str, missing[:12])) + (" …" if len(missing) > 12 else ""))
        if hidden:
            lines.append(tr("· 숨긴 슬라이드 {0}장도 담았습니다. 새 덱에서는 보이는 상태로 들어갑니다.").format(len(hidden)))
        lines.append(tr("\n서식(마스터)은 이 덱의 것을 쓰고, 만들 파일은 바탕 화면의 '{0}' 으로 정해 두었습니다. 필요하면 바꾸세요.").format(Path(self.output.text()).name))
        self.b_progress.setText(tr("{0} 에서 {1}장을 담음 · 구버전 {2}장은 최신으로").format(Path(path).stem, len(found), len(old)))
        QMessageBox.information(self, tr("지난 덱에서 시작"), "\n".join(lines))

    # ---------- 좁은 창 ----------

    def toggle_compact(self):
        """PowerPoint 옆에 세워 두는 좁은 창과 보통의 넓은 창을 오간다.

        좁은 창은 검색·목록·넣기 버튼만 남기고 항상 위에 떠 있다. 목록의 보기(전체·분류·폴더·파일)는 넓은 창에서 고른 것을 그대로 쓴다.
        """
        on = not self.compact
        if on:
            self.wide_geometry = self.saveGeometry()
        else:
            self.settings["compact_geometry"] = list(self.geometry().getRect())
            self.save_settings()
        self.compact = on
        self.tabs.setCurrentIndex(0)
        for i in (1, 2):   # 보이지 않는 다른 탭(덱 빌더·현황)의 최소 너비가 창을 넓히지 않게 한다
            policy = QSizePolicy.Ignored if on else QSizePolicy.Preferred
            self.tabs.widget(i).setSizePolicy(policy, policy)
        self.tree.setVisible(not on)
        self.detail.setVisible(not on)
        self.statusBar().setVisible(not on)
        for w in self.wide_widgets:
            w.setVisible(not on)
        self.b_compact.setText(tr("↔ 넓은 창") if on else "↔")
        self.b_meaning.setText("≈" if on else tr("≈ 뜻으로"))   # 좁은 창에서는 검색 칸이 좁아지지 않게 줄인다
        self.place_pp(on)   # 넣기·찾기 버튼: 좁은 창에서는 목록 아래, 넓은 창에서는 오른쪽 칸과 검색창 옆
        self.fill_todo()    # 알림 띠는 좁은 창에서 숨는다
        self.setWindowTitle("SlideLib" if on else tr("SlideLib — 슬라이드 라이브러리"))
        self.setWindowFlag(Qt.WindowStaysOnTopHint, on)   # 창이 새로 만들어지므로 아래에서 다시 보여 준다
        # 창의 최소 너비를 지금 모양에 맞게 다시 계산한 뒤에 크기를 정한다 (탭 → 가운데 칸 → 창 차례로. 저절로는 나중에야 다시 계산된다)
        self.tabs.updateGeometry()
        self.centralWidget().layout().activate()
        self.centralWidget().updateGeometry()
        self.layout().invalidate()
        self.layout().activate()
        if on:
            self.showNormal()
            g = self.settings.get("compact_geometry")
            if g and QApplication.screenAt(QPoint(g[0] + 40, g[1] + 40)):   # 지난번에 두었던 자리 (그 화면이 지금도 있을 때)
                self.setGeometry(*g)
            else:                                                            # 처음에는 화면 오른쪽 끝에 세운다
                area = self.screen().availableGeometry()
                self.setGeometry(area.right() - 416, area.top() + 36, 410, area.height() - 48)   # "작게"로 두면 두 줄이 들어가는 너비
        else:
            self.restoreGeometry(self.wide_geometry)
            self.show()
        self.fill_grid()

    def apply_theme(self, mode):
        """화면 색을 바꾼다 (auto = Windows 의 앱 모드를 따른다). 바로 적용하고 다음에 켤 때도 쓴다."""
        self.theme = mode
        for key, act in self.theme_acts.items():
            act.setChecked(key == mode)
        self.settings["theme"] = mode
        self.save_settings()
        self.retheme()

    def open_where_used(self):
        """사용처 엑셀을 지금 상태로 다시 써서 연다. 파일 이름이 언어를 따르므로 언어를 바꾼 뒤에는 아직 없을 수 있다."""
        out = self.lib / tr("사용처.xlsx")
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            sdb.export_where_used(self.db, out)   # 엑셀에서 이미 열어 두었으면 쓰지 못한다. 그대로 앞에 띄운다
        finally:
            QApplication.restoreOverrideCursor()
        if not out.exists():
            return QMessageBox.warning(self, tr("사용처 엑셀 열기"), tr("사용처 엑셀을 만들지 못했습니다.\n{path}").format(path=out))
        os.startfile(out)

    def apply_language(self, choice):
        """화면 언어를 바꾼다 (auto = Windows 의 표시 언어). 문구는 켤 때 한 번 정하므로 다시 시작해야 바뀐다."""
        try:
            i18n.save_choice(choice)
        except OSError as e:
            return QMessageBox.warning(self, "Language · 언어", f"{i18n.ui_file()}\n{e}")
        for key, act in self.lang_acts.items():
            act.setChecked(key == choice)
        if (choice if choice in ("ko", "en") else i18n.system_language()) == i18n.LANG:
            return   # 지금 화면과 같은 언어다
        if QMessageBox.question(self, "Language · 언어", "SlideLib 을 다시 시작해야 언어가 바뀝니다. 지금 다시 시작할까요?\n\n"
                                "SlideLib has to restart to change the language. Restart now?") != QMessageBox.Yes:
            return
        self.restart = True
        self.close()
        if self.isVisible():   # 하던 일이 있어 닫지 않았다
            self.restart = False

    def retheme(self):
        set_theme(QApplication.instance(), self.theme)
        self.badges.clear()   # 그림 없는 칸의 바탕이 화면 색을 따른다
        self.reload()         # 줄·칸에 넣어 둔 상태 색을 새 색으로 다시 채운다

    def scheme_changed(self, scheme):
        """Windows 의 앱 모드가 바뀌었다. 'Windows 설정을 따름' 일 때만 따라간다."""
        if self.theme == "auto" and THEME_FIXED is None and (scheme == Qt.ColorScheme.Dark) != DARK:
            self.retheme()

    def save_settings(self):
        """설정을 적는다. 다른 프로그램이 파일을 잡고 있어 못 적어도 하던 일은 계속한다 (다음에 바꿀 때 다시 적는다)."""
        try:
            sdb.write_json(self.settings_path, self.settings, tries=3)
        except OSError as e:
            self.statusBar().showMessage(tr("설정을 저장하지 못했습니다 ({0})").format(slidelib.why(e)), 8000)

    def outline_file(self):
        return self.lib / "_index" / "outline.json"   # 설정과 따로 둔다: 다른 창이 설정을 적을 때 구성안까지 옛것으로 덮지 않게

    def remember_outline(self):
        """짜던 구성안(과 서식·만들 파일)을 잠시 뒤 적어 둔다. 창을 닫거나 언어를 바꿔도 남는다. 여러 장을 담아도 한 번만 적는다."""
        if self.keep_outline:
            self.outline_timer.start()

    def write_outline(self):
        self.outline_timer.stop()
        ids = self.recipe_ids()
        try:
            sdb.write_json(self.outline_file(), {"slides": ids, "template": self.template.text(), "output": self.output.text()} if ids else {}, tries=3)
        except OSError as e:
            self.statusBar().showMessage(tr("구성안을 적어 두지 못했습니다 ({0})").format(slidelib.why(e)), 8000)

    def restore_outline(self):
        data = sdb.read_json(self.outline_file())
        if data.get("slides"):
            self.put_outline(data["slides"])
            for edit, key in ((self.template, "template"), (self.output, "output")):
                if data.get(key):
                    edit.setText(data[key])
        self.keep_outline = True
        for edit in (self.template, self.output):
            edit.textChanged.connect(lambda *_: self.remember_outline())
        self.renumber(save=False)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.ActivationChange and self.isActiveWindow() and hasattr(self, "pp_label"):
            self.refresh_target()

    def closeEvent(self, event):
        if any(not t.light for t in self.tasks) and QMessageBox.question(
                self, tr("닫기"), tr("스캔·교체가 진행 중입니다. 지금 닫으면 하던 일이 끊기고 PowerPoint 가 남을 수 있습니다.\n그래도 닫을까요?")) != QMessageBox.Yes:
            return event.ignore()
        if self.outline_timer.isActive():
            self.write_outline()
        self.closing = True   # 더 이상 그림 만들기를 시작하지 않는다
        self.render_wait.clear()
        for t in list(self.sim_tasks):   # 비슷한 슬라이드 준비(벡터 만들기·모델 받기)는 하던 묶음만 마치고 멈춘다
            t.wait(20000)
        for t in list(self.tasks):   # 그림 만들기 같은 짧은 작업은 끝나기를 기다린다 (중간에 끊으면 PowerPoint 가 남는다)
            if t.light and t.isRunning():
                self.statusBar().showMessage(tr("그림 만들기를 마치는 중…"))
                t.wait(120000)
        if self.compact:
            self.settings["compact_geometry"] = list(self.geometry().getRect())
            self.save_settings()
        super().closeEvent(event)

    # ---------- 덱 빌더 탭 ----------

    def build_builder_tab(self):
        self.b_search = QLineEdit()
        self.b_search.setPlaceholderText(tr("⌕  ID · 제목 · 본문 · 파일 이름 검색"))
        self.b_search.textChanged.connect(lambda *_: self.fill_source())
        self.source = QListWidget()
        self.source.setIconSize(QSize(128, 72))
        self.source.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.source.setDragEnabled(True)   # 오른쪽 구성안으로 끌어다 놓을 수 있다
        self.source.setDragDropMode(QAbstractItemView.DragOnly)
        self.source.setDefaultDropAction(Qt.CopyAction)
        self.source.itemDoubleClicked.connect(lambda item: self.add_to_recipe(item.data(SID), switch=False))
        left = QWidget()
        lay = QVBoxLayout(left)
        hint = QLabel(tr("라이브러리  (더블클릭 = 구성안 끝에 추가, 오른쪽으로 끌어다 놓기 = 그 자리에 추가)"))
        hint.setWordWrap(True)
        lay.addWidget(hint)
        lay.addWidget(self.b_search)
        lay.addWidget(self.source)

        self.recipe = RecipeList()
        self.recipe.setIconSize(QSize(128, 72))
        self.recipe.model().rowsMoved.connect(lambda *_: self.renumber())
        self.recipe.dropped.connect(self.insert_recipe)
        self.recipe_label = QLabel()
        self.recipe_label.setWordWrap(True)
        row = WrapRow()
        for text, fn in ((tr("▲ 위로"), lambda: self.move_item(-1)), (tr("▼ 아래로"), lambda: self.move_item(1)),
                         (tr("✕ 빼기"), self.remove_item), (tr("모두 비우기"), self.clear_recipe),
                         (tr("지난 덱에서 시작…"), self.start_from_deck),
                         (tr("구성안 열기…"), self.open_recipe), (tr("구성안 저장…"), self.save_recipe)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)

        self.template = QLineEdit(self.settings.get("template") or self.default_template())
        self.output = QLineEdit(self.settings.get("output") or str(Path.home() / "Desktop" / tr("새 덱_{0}.pptx").format(time.strftime('%y%m%d'))))
        b_t = QPushButton(tr("찾기…"))
        b_t.clicked.connect(self.pick_template)
        b_o = QPushButton(tr("찾기…"))
        b_o.clicked.connect(self.pick_output)
        form = QFormLayout()
        for label, edit, button in ((tr("서식(마스터)을 가져올 파일"), self.template, b_t), (tr("만들 파일"), self.output, b_o)):
            h = QHBoxLayout()
            h.addWidget(edit)
            h.addWidget(button)
            form.addRow(label, h)
        self.b_build = QPushButton(tr("PPT 만들기"))
        self.b_build.setObjectName("primary")
        self.b_build.clicked.connect(self.build)
        self.b_progress = QLabel(tr("서식 파일의 슬라이드는 쓰지 않고 마스터만 가져옵니다. 원본 서식 파일은 수정하지 않습니다."))
        self.b_progress.setObjectName("muted")
        self.b_progress.setWordWrap(True)
        foot = QHBoxLayout()
        foot.addWidget(self.b_progress, 1)
        foot.addWidget(self.b_build)
        right = QWidget()
        lay = QVBoxLayout(right)
        lay.addWidget(self.recipe_label)
        lay.addWidget(self.recipe)
        lay.addLayout(row)
        lay.addLayout(form)
        lay.addLayout(foot)

        # 셋째 칸: 다음에 넣을 만한 것. 구성안에서 고른 장(없으면 마지막 장)의 다음 장으로 쓰였거나, 담은 것들과 함께 쓰였거나, 주제가 가까운 것
        self.next_list = QListWidget()
        self.next_list.setIconSize(QSize(128, 72))
        self.next_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.next_list.setDragEnabled(True)
        self.next_list.setDragDropMode(QAbstractItemView.DragOnly)
        self.next_list.setDefaultDropAction(Qt.CopyAction)
        self.next_list.setWordWrap(True)
        self.next_list.itemDoubleClicked.connect(lambda item: self.add_suggested([item.data(SID)]))
        self.next_head = QLabel(tr("다음에 넣을 만한 것"))
        self.next_head.setObjectName("h2")
        self.next_note = QLabel()
        self.next_note.setObjectName("muted")
        self.next_note.setWordWrap(True)
        self.next_role = QComboBox()
        self.next_role.setToolTip(tr("추천을 한 역할로 좁힙니다. '없음'이 붙은 것은 지금 구성안에 그 역할의 장이 없다는 뜻입니다\n"
                                  "(역할을 정했거나 제안이 붙은 슬라이드만 셉니다)."))
        self.next_role.currentIndexChanged.connect(lambda *_: self.refresh_next())
        self.recipe.itemSelectionChanged.connect(self.refresh_next)
        b_next = QPushButton(tr("고른 것 넣기"))
        b_next.setToolTip(tr("추천에서 고른 슬라이드를 구성안에서 고른 장 바로 다음에(고른 장이 없으면 맨 끝에) 넣습니다. 더블클릭·끌어다 놓기도 됩니다."))
        b_next.clicked.connect(lambda: self.add_suggested([i.data(SID) for i in self.next_list.selectedItems()]))
        head = QHBoxLayout()
        head.addWidget(self.next_head, 1)
        head.addWidget(self.next_role)
        self.next_box = QWidget()
        lay = QVBoxLayout(self.next_box)
        lay.addLayout(head)
        lay.addWidget(self.next_note)
        lay.addWidget(self.next_list)
        lay.addWidget(b_next)
        self.next_box.setVisible(sim.np is not None)
        self.next_box.setMinimumWidth(300)

        split = QSplitter()
        split.addWidget(left)
        split.addWidget(right)
        split.addWidget(self.next_box)
        split.setSizes([470, 600, 450])
        self.renumber()
        return split

    def default_template(self):
        row = self.db.execute("SELECT path FROM decks WHERE updatable = 1 ORDER BY mtime DESC LIMIT 1").fetchone()
        return str(sdb.deck_abs(self.cfg, row[0])) if row else ""

    def fill_source(self):
        if not hasattr(self, "source"):
            return
        self.source.clear()
        for sid in self.slides:
            if self.matches(sid, self.b_search.text()):
                self.source.addItem(self.card(sid, compact=True))

    def recipe_ids(self):
        return [self.recipe.item(i).data(SID) for i in range(self.recipe.count())]

    outline_was = []

    def renumber(self, save=True):
        for i in range(self.recipe.count()):
            item = self.recipe.item(i)
            s = self.slides.get(item.data(SID))
            item.setText(f"{i + 1}.  {item.data(SID)}  ·  Rev {s['rev']}\n{s['title']}" if s else tr("{0}.  {1}  (라이브러리에 없음)").format(i + 1, item.data(SID)))
        if save and self.recipe_ids() != self.outline_was:
            self.remember_outline()
        self.outline_was = self.recipe_ids()
        self.recipe_label.setText(tr("구성안  {0}장  (끌어서 순서 변경 · 왼쪽에서 끌어다 놓으면 그 자리에 들어감)").format(self.recipe.count()))
        self.refresh_next()

    def refresh_next(self):
        """덱 빌더의 '다음에 넣을 만한 것'을 지금의 구성안에 맞춘다. 구성안이 바뀌거나, 고른 장이 바뀌거나, 색인이 새로 준비될 때 불린다."""
        if not hasattr(self, "next_list") or sim.np is None:
            return
        ids = [sid for sid in self.recipe_ids() if sid in self.slides]
        roles = {sid: self.role_of(sid)[0] for sid in self.slides}
        have = collections.Counter(roles[sid] for sid in ids)
        want = self.next_role.currentData() or ""
        self.next_role.blockSignals(True)   # 역할 고르는 칸: 구성안에 그 역할이 몇 장인지 함께 적는다
        self.next_role.clear()
        self.next_role.addItem(tr("모든 역할"), "")
        for name, label, _ in sim.ROLES:
            self.next_role.addItem(tr("{label}  {0}장").format(have[name], label=label) if have[name] else tr("{label}  없음").format(label=label), name)
        self.next_role.setCurrentIndex(max(0, self.next_role.findData(want)))
        self.next_role.blockSignals(False)
        self.next_list.clear()
        row = self.recipe.currentRow() if self.recipe.selectedItems() else -1
        anchor = self.recipe.item(row).data(SID) if row >= 0 else (ids[-1] if ids else None)
        if not ids:
            return self.next_note.setText(tr("구성안에 슬라이드를 담으면, 그 다음에 넣을 만한 것을 여기에 보여 줍니다."))
        if self.sim_index is None:
            return self.next_note.setText(tr("준비하는 중…"))
        found = self.sim_index.next_for(ids, anchor, roles, want or None)
        missing = [label for name, label, _ in sim.ROLES[:6] if not have[name]]   # '참고'는 없어도 빠진 것으로 치지 않는다
        known = sum(n for name, n in have.items() if name)
        self.next_note.setText(
            tr("기준: {anchor} 의 다음 장").format(anchor=anchor) + (tr(" (구성안에서 고른 장)") if row >= 0 else tr(" (구성안의 마지막 장. 다른 장을 고르면 그 장 기준)"))
            + (tr("\n구성안에 없는 역할: {0}  (역할을 아는 {known}장 기준)").format(' · '.join(missing), known=known) if known and missing else "")
            + ("" if found else tr("\n추천할 것이 없습니다") + (tr(" (이 역할의 슬라이드 중에서는)") if want else "")))
        for sid, _, why in found:
            s = self.slides.get(sid)
            if not s:
                continue
            role = f"  [{sim.ROLE_LABEL[why['role']]}]" if why["role"] else ""
            item = QListWidgetItem(self.icons[sid], f"{sid}  ·  {sim.next_why(why)}{role}\n{s['title']}")
            item.setData(SID, sid)
            item.setToolTip(tr("{sid} · {0}\n바로 뒤 = 기준 장의 다음 장으로 쓰인 횟수 · 같은 덱 = 구성안의 장과 함께 든 덱 수 · 주제 = 구성안 전체의 내용과 가까운 정도").format(s['title'], sid=sid)
                            + (tr("\n같은 장표인데 따로 등록된 것 (숨김): {0}").format(', '.join(why['same'][:12])) if why["same"] else ""))
            self.next_list.addItem(item)

    def add_suggested(self, ids):
        """추천에서 고른 것을 구성안에서 고른 장 바로 다음에 넣는다 (고른 장이 없으면 맨 끝)."""
        if ids:
            row = self.recipe.currentRow() if self.recipe.selectedItems() else -1
            self.insert_recipe(ids, row + 1 if row >= 0 else self.recipe.count())

    def add_to_recipe(self, sid, switch=True):
        if not sid or sid not in self.slides:
            return
        item = QListWidgetItem(self.icons[sid], "")
        item.setData(SID, sid)
        self.recipe.addItem(item)
        self.renumber()
        self.statusBar().showMessage(tr("구성안에 추가: {sid} ({0}장)").format(self.recipe.count(), sid=sid), 4000)

    def move_item(self, step):
        r = self.recipe.currentRow()
        if r < 0 or not 0 <= r + step < self.recipe.count():
            return
        self.recipe.insertItem(r + step, self.recipe.takeItem(r))
        self.recipe.setCurrentRow(r + step)
        self.renumber()

    def remove_item(self):
        if self.recipe.currentRow() >= 0:
            self.recipe.takeItem(self.recipe.currentRow())
            self.renumber()

    def clear_recipe(self):
        self.recipe.clear()
        self.renumber()

    def pick_template(self):
        path, _ = QFileDialog.getOpenFileName(self, tr("서식을 가져올 파일"), self.template.text(), "PowerPoint (*.pptx *.potx)")
        if path:
            self.template.setText(str(Path(path)))

    def pick_output(self):
        path, _ = QFileDialog.getSaveFileName(self, tr("만들 파일"), self.output.text(), "PowerPoint (*.pptx)")
        if path:
            self.output.setText(str(Path(path)))

    def save_recipe(self):
        path, _ = QFileDialog.getSaveFileName(self, tr("구성안 저장"), str(self.lib / "recipes" / tr("새 구성안.slidelist")), tr("구성안 (*.slidelist)"))
        if path:
            sb.save_recipe(path, Path(path).stem, self.template.text(), self.recipe_ids())

    def put_outline(self, ids):
        for sid in ids:
            item = QListWidgetItem(self.icons.get(sid, QIcon()), "")
            item.setData(SID, sid)
            self.recipe.addItem(item)

    def open_recipe(self):
        path, _ = QFileDialog.getOpenFileName(self, tr("구성안 열기"), str(self.lib / "recipes"), tr("구성안 (*.slidelist)"))
        if not path:
            return
        data = sb.load_recipe(path)
        self.recipe.clear()
        self.put_outline(data["slides"])
        if data.get("template"):
            self.template.setText(data["template"])
        self.renumber()

    def build(self):
        ids, template, out = self.recipe_ids(), Path(self.template.text()), Path(self.output.text())
        if not ids:
            return QMessageBox.information(self, tr("덱 빌더"), tr("구성안에 슬라이드를 먼저 추가해 주세요."))
        if not template.is_file():
            return QMessageBox.warning(self, tr("덱 빌더"), tr("서식을 가져올 파일을 찾을 수 없습니다."))
        if out.suffix.lower() != ".pptx":
            out = out.with_suffix(".pptx")
        if out.resolve() == template.resolve():
            return QMessageBox.warning(self, tr("덱 빌더"), tr("만들 파일이 서식 파일과 같습니다. 다른 이름을 지정해 주세요."))
        if not self.zoom_ok(ids, tr("덱 빌더")):
            return
        if out.exists() and QMessageBox.question(self, tr("덱 빌더"), tr("이미 있는 파일입니다. 덮어쓸까요?\n{out}").format(out=out)) != QMessageBox.Yes:
            return
        self.settings.update(template=str(template), output=str(out))
        self.save_settings()
        self.b_build.setEnabled(False)
        cfg = self.cfg

        def work(task):
            return sb.build_deck(cfg, ids, template, out, progress=lambda n, total, sid: task.progress.emit(tr("{n}/{total}  {sid} 넣는 중…").format(n=n, total=total, sid=sid)))

        def finished(result, err):
            self.b_build.setEnabled(True)
            if err:
                self.b_progress.setText(tr("실패"))
                return QMessageBox.critical(self, tr("덱 빌더"), err)
            self.b_progress.setText(tr("완료: {result}").format(result=result))
            if QMessageBox.question(self, tr("덱 빌더"), tr("{0}장으로 만들었습니다.\n{result}\n\n지금 열까요?").format(len(ids), result=result)) == QMessageBox.Yes:
                os.startfile(result)

        self.start(work, finished, self.b_progress.setText)

    # ---------- 현황 탭 ----------


    def build_status_tab(self):
        self.s_pending = QLabel()
        self.s_pending.setWordWrap(True)
        self.s_table = table([tr("상태"), tr("덱"), "#", "ID", tr("덱의 Rev"), tr("최신 Rev"), tr("제목"), tr("교체 대상 덱")], [104, 0, 40, 110, 70, 70, 300, 100])
        self.status_rows = []
        self.s_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.s_table.customContextMenuRequested.connect(
            lambda pos: self.s_table.rowAt(pos.y()) >= 0 and self.status_menu(self.s_table.rowAt(pos.y())).exec(self.s_table.viewport().mapToGlobal(pos)))
        self.s_log = QPlainTextEdit()
        self.s_log.setReadOnly(True)
        self.s_log.setMaximumHeight(190)
        self.s_log.setPlaceholderText(tr("작업 결과가 여기에 표시됩니다."))
        row = WrapRow()
        self.s_buttons = []
        for text, preview, apply in (
                (tr("라이브러리에서 고친 것 체크인"), lambda c, d, lib: slidelib.checkin(c, d, lib, [], "", False),
                 lambda c, d, lib: slidelib.checkin(c, d, lib, [], tr("화면에서 체크인"), True)),
                (tr("구버전 최신화 (교체 대상 덱)"), lambda c, d, lib: slidelib.update(c, d, lib, "", [], False, False),
                 lambda c, d, lib: slidelib.update(c, d, lib, "", [], False, True))):
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, t=text, p=preview, a=apply: self.run_command(t, p, a))
            row.addWidget(b)
            self.s_buttons.append(b)
        # [구버전 최신화]: 표에서 구버전인 줄을 골랐으면 그것만, 고르지 않았으면 교체 대상 덱 전체. 버튼의 글이 어느 쪽인지 알려 준다
        self.b_update_old = self.s_buttons[-1]
        self.b_update_old.clicked.disconnect()
        self.b_update_old.clicked.connect(self.update_old)
        self.s_table.itemSelectionChanged.connect(self.show_update_old)
        self.show_update_old()
        for text, tip, fn in ((tr("선택한 것 비교…"), tr("표에서 고른 줄의 덱에 든 것과 라이브러리 최신을 나란히 놓고 봅니다."), self.compare_status),
                              (tr("교체 되돌리기…"), tr("덱을 고치기 직전의 백업(덱마다 가장 최근 1개)으로 되돌립니다."), self.open_backups),
                              (tr("작업 기록…"), tr("등록·개정·교체·제외 등 지금까지 한 일을 봅니다."), lambda: LogDialog(self).exec())):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.gap()
        for text, mode in ((tr("충돌: 선택한 것을 새 Rev 로 올리기"), "new_rev"), (tr("충돌: 선택한 것을 새 ID 로 만들기"), "new_id"),
                           (tr("충돌: 중간 Rev 로 끼워 넣기…"), "insert")):
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, t=text, m=mode: self.resolve_selected(t, m))
            if mode == "insert":
                b.setToolTip(tr("고친 장이 최신보다 오래된 것일 때: 최신 위에 올리지 않고 고른 Rev 다음에 끼워 넣습니다. 뒤 Rev 의 번호는 하나씩 밀리고 최신은 그대로입니다."))
            row.addWidget(b)
            self.s_buttons.append(b)
        # 표의 거름: 충돌만 보는 일이 많고 구버전은 가끔 본다. 고른 것은 다음에 켤 때도 그대로
        self.s_filter = QComboBox()
        self.s_filter.addItems([tr("모두"), tr("충돌만"), tr("구버전만"), tr("덱에서 고침만")])
        self.s_filter.setCurrentIndex(int(self.settings.get("status_filter", 0)))
        self.s_filter.currentIndexChanged.connect(self.apply_status_filter)
        self.s_only_updatable = QCheckBox(tr("교체 대상 덱만"))
        self.s_only_updatable.setToolTip(tr("✎ 교체 대상 폴더의 덱만 봅니다 (고칠 수 있는 곳). 그 밖의 덱은 보기만 하는 곳입니다."))
        self.s_only_updatable.setChecked(bool(self.settings.get("status_updatable_only", False)))
        self.s_only_updatable.toggled.connect(self.apply_status_filter)
        self.s_count = QLabel()
        self.s_count.setObjectName("muted")
        head = QHBoxLayout()
        head.addWidget(QLabel(tr("최신이 아닌 사용처")))
        head.addWidget(self.s_filter)
        head.addWidget(self.s_only_updatable)
        head.addWidget(self.s_count, 1)
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.addWidget(self.s_pending)
        lay.addLayout(row)
        lay.addLayout(head)
        lay.addWidget(self.s_table)
        lay.addWidget(self.s_log)
        return w

    FILTER_STATES = {1: ("충돌",), 2: ("구버전",), 3: ("로컬수정",)}

    def apply_status_filter(self, *_):
        """현황 표에서 고른 상태(와 교체 대상 덱)만 보이게 한다. 줄을 숨기기만 하므로 status_rows 의 번호는 그대로다."""
        if not hasattr(self, "s_filter"):
            return
        want = self.FILTER_STATES.get(self.s_filter.currentIndex())
        only = self.s_only_updatable.isChecked()
        shown = collections.Counter()
        total = collections.Counter(st for _, _, st in self.status_rows)
        for i, (deck, index, state) in enumerate(self.status_rows):
            hide = (want is not None and state not in want) or (only and self.s_table.item(i, 7).text() != "O")
            self.s_table.setRowHidden(i, hide)
            if not hide:
                shown[state] += 1
        self.settings.update(status_filter=self.s_filter.currentIndex(), status_updatable_only=only)
        self.save_settings()
        parts = [f"{sdb.state_label(st)} {total[st]}" for st in ("충돌", "구버전", "로컬수정") if total[st]]
        self.s_count.setText(tr("보이는 줄 {0} / 전체 {1}").format(sum(shown.values()), len(self.status_rows)) + (f"  ({' · '.join(parts)})" if parts else ""))
        if self.s_table.currentRow() >= 0 and self.s_table.isRowHidden(self.s_table.currentRow()):
            self.s_table.clearSelection()
        if hasattr(self, "b_update_old"):
            self.show_update_old()   # 가려진 줄은 고른 것으로 치지 않는다


    def fill_status(self):
        if not hasattr(self, "s_table"):
            return
        rows = self.db.execute("""
            SELECT u.state, short(u.deck_path), u.slide_index, u.slide_id, 'r' || u.rev, 'r' || s.current_rev, s.title,
                   CASE d.updatable WHEN 1 THEN 'O' ELSE '제외' END, u.deck_path
            FROM usages u JOIN slides s ON s.slide_id = u.slide_id JOIN decks d ON d.path = u.deck_path
            WHERE u.state != '최신'
            ORDER BY u.state = '충돌' DESC, u.state = '로컬수정', d.updatable DESC, u.deck_path, u.slide_index""").fetchall()   # 충돌이 맨 위, 저절로 처리될 로컬수정은 맨 아래
        fill(self.s_table, [(*r[:6], shown_title(r[6]), "O" if r[7] == "O" else folder_word(False)) for r in rows], state_col=0)
        self.status_rows = [(r[8], r[2], r[0]) for r in rows]
        self.show_update_old()
        for i, r in enumerate(rows):
            if (r[8], r[2]) in getattr(self, "copied", ()):   # 같은 덱에 이 ID 의 원래 내용이 그대로 있다 → 복제해서 고친 장일 수 있다
                self.s_table.item(i, 0).setText(tr("복제 후 수정?"))
                self.s_table.item(i, 0).setToolTip(tr("같은 덱에 이 ID 의 원래 내용이 그대로 있는데 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 "
                                                   "함께 복제됩니다.\n복제해서 다른 내용으로 고친 장이면 [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]"))
        self.apply_status_filter()
        changed = slidelib.changed_library(self.db, self.lib)
        self.s_pending.setText(
            tr("라이브러리 원본을 직접 고친 것(다음 [다시 스캔] 때 새 Rev 가 됩니다): ")
            + (", ".join(c[0] for c in [c for c in changed if c[4] is None][:20]) or tr("없음"))
            + ("".join(tr("\n원본 파일에 문제가 있는 것: {0} ({1})").format(c[0], c[4]) for c in [c for c in changed if c[4]][:5]))
            + tr("\n덱에서 고친 슬라이드('덱에서 고침', 표의 맨 아래)는 [다시 스캔] 때 자동으로 새 Rev 가 되므로 따로 할 일이 없습니다. "
              "'충돌'(표의 맨 위)은 구버전을 고친 경우처럼 자동으로 정할 수 없는 것입니다. "
              "줄을 골라 위의 '충돌:' 버튼으로 정하거나, 고친 내용을 버리려면 라이브러리 탭의 사용처 표에서 최신 슬라이드로 교체하세요."))

    def picked_old(self):
        """현황 표에서 고른 줄 가운데 구버전인 것 [(덱, 슬라이드 번호)]. 거름으로 가려진 줄은 뺀다."""
        rows = sorted({x.row() for x in self.s_table.selectedIndexes()})
        return [(self.status_rows[i][0], self.status_rows[i][1]) for i in rows
                if i < len(self.status_rows) and self.status_rows[i][2] == "구버전" and not self.s_table.isRowHidden(i)]

    def show_update_old(self):
        n = len(self.picked_old())
        self.b_update_old.setText(tr("구버전 최신화: 고른 {n}장").format(n=n) if n else tr("구버전 최신화: 교체 대상 덱 전체"))
        self.b_update_old.setToolTip(tr("표에서 고른 구버전 줄만 라이브러리 최신으로 바꿉니다. 교체 대상 폴더 밖의 덱이어도 직접 골랐으므로 바꿉니다.") if n else
                                     tr("교체 대상 폴더의 덱에 든 구버전을 모두 최신으로 바꿉니다. 일부만 바꾸려면 표에서 구버전인 줄을 먼저 고르세요 (Ctrl·Shift 로 여러 줄)."))

    def update_old(self):
        """[구버전 최신화]: 표에서 구버전인 줄을 골랐으면 그 장만, 고른 것이 없으면 교체 대상 덱의 구버전 전체."""
        targets = self.picked_old()
        if targets:
            return self.replace_targets(targets)
        self.run_command(tr("구버전 최신화 (교체 대상 덱 전체)"), lambda c, d, lib: slidelib.update(c, d, lib, "", [], False, False),
                         lambda c, d, lib: slidelib.update(c, d, lib, "", [], False, True))

    def resolve_selected(self, title, mode):
        """충돌인 슬라이드를 사용자가 정한 대로 처리한다: 새 Rev 로 올리거나, 별개의 새 슬라이드로 만든다."""
        picked = [self.status_rows[i] for i in sorted({x.row() for x in self.s_table.selectedIndexes()})]
        targets = [(deck, index) for deck, index, state in picked if state in ("충돌", "로컬수정")]
        if not targets:
            return QMessageBox.information(self, title, tr("표에서 상태가 '충돌'인 줄을 먼저 골라 주세요."))
        self.resolve_targets(targets, title, mode)

    def ask_insert(self, targets, title):
        """중간 Rev 로 끼워 넣을 자리를 묻는다. 반환: after (이 Rev 다음) 또는 None. 한 장씩만 한다 (슬라이드마다 자리가 다르므로)."""
        if len(targets) != 1:
            QMessageBox.information(self, title, tr("끼워 넣기는 한 장씩 합니다. 한 장만 골라 주세요."))
            return None
        deck, index = targets[0]
        row = self.db.execute("SELECT slide_id, rev FROM usages WHERE deck_path = ? AND slide_index = ?", (deck, index)).fetchone()
        if not row or row[0] not in self.slides:
            QMessageBox.information(self, title, tr("이 장의 슬라이드를 찾지 못했습니다. [다시 스캔] 후 다시 해 주세요."))
            return None
        sid, tagged = row
        revs = self.db.execute("SELECT rev, first_seen, short(source_deck) FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,)).fetchall()
        cur = self.slides[sid]["rev"]
        day = self.deck_day.get(deck, "")
        # 덱의 날짜보다 늦지 않은 Rev 중 마지막 다음을 기본으로 (없으면 덱의 태그 Rev 다음)
        guess = max([r for r, d, _ in revs if d and day and d <= day] or [tagged or 0])
        guess = min(max(guess, 0), cur - 1)
        items = []
        for after in range(0, cur):
            shift = ", ".join(f"r{r}→r{r + 1}" for r in range(after + 1, cur + 1))
            head = tr("맨 앞") if after == 0 else tr("r{after} ({0} · {1}) 다음").format(revs[after - 1][1] or '?', revs[after - 1][2] or '', after=after)
            items.append(tr("{head}   →   이 장이 새 r{0},  {shift}").format(after + 1, head=head, shift=shift))
        pick, ok = QInputDialog.getItem(
            self, title,
            tr("{sid} · Rev {cur}까지 있음.  {0} #{index} (태그 r{tagged}, 덱 날짜 {1})\n이 장을 어느 Rev 다음에 끼워 넣을까요? 최신은 그대로이고 뒤 번호만 밀립니다.\n(덱의 날짜로 짐작한 자리를 골라 두었습니다)").format(sdb.short(self.cfg, deck), day or '?', sid=sid, cur=cur, index=index, tagged=tagged), items, guess, False)
        return items.index(pick) if ok else None

    def resolve_targets(self, targets, title, mode):
        """[(덱, 슬라이드 번호)] 의 충돌을 처리한다. 현황 탭과 라이브러리 탭(덱 보기의 오른쪽 클릭)이 같이 쓴다.
        mode: new_rev(최신 위에 새 Rev) · new_id(별개 슬라이드) · insert(고른 Rev 다음에 끼워 넣고 뒤 번호를 밈)"""
        if any(not t.light for t in self.tasks) or self.scanning:
            return QMessageBox.information(self, title, tr("스캔·교체가 끝난 뒤에 해 주세요."))
        after = None
        if mode == "insert":
            after = self.ask_insert(targets, title)
            if after is None:
                return
        what = (tr("지금의 최신 Rev 위에 새 Rev 로 올립니다. 다른 덱의 지금 최신본은 구버전이 됩니다.") if mode == "new_rev"
                else tr("별개의 새 슬라이드(새 ID)로 등록합니다. 원래 슬라이드는 그대로입니다.") if mode == "new_id"
                else tr("이 장을 r{after} 다음(새 r{0})에 끼워 넣고 뒤 Rev 번호를 하나씩 밉니다. 최신은 그대로입니다.\n옛 번호의 태그가 남은 덱은 내용으로 알아보고 다음 스캔 때 태그를 고쳐 적습니다.").format(after + 1, after=after))
        names = "".join(f"   {sdb.short(self.cfg, d)} #{i}\n" for d, i in targets[:8]) + (tr("   … 외 {0}장\n").format(len(targets) - 8) if len(targets) > 8 else "")
        if QMessageBox.question(self, title, tr("{0}장을 처리합니다.\n{names}\n{what}\n\n이 PC 의 PowerPoint 에 열려 있는 덱은 닫지 않아도 됩니다 (태그를 열린 문서에 적고, 저장은 PowerPoint 가 합니다).\n닫혀 있는 덱은 먼저 백업한 뒤 파일에 적습니다. 계속할까요?").format(len(targets), names=names, what=what)) != QMessageBox.Yes:
            return
        cfg = self.cfg
        self.set_busy(True)
        self.statusBar().showMessage(tr("처리 중… PowerPoint 를 구동합니다"))

        def work(task):
            out = []
            for deck, index in targets:
                try:   # 한 장이 안 되어도(덱이 열려 있음 등) 나머지는 계속한다
                    if mode == "insert":
                        rep, new = sy.insert_revision(cfg, sdb.connect(cfg), deck, index, after)
                        report = tr("r{new} 로 끼워 넣음. ").format(new=new) + sy.summarize(rep)
                    else:
                        report = sy.summarize(sy.resolve(cfg, sdb.connect(cfg), deck, index, mode))
                except SystemExit as e:
                    report = tr("건너뜀: {e}").format(e=e)
                except Exception as e:   # 뜻밖의 오류도 그 장만 실패로 적고 나머지는 계속한다
                    report = tr("오류: {0}: {e}").format(type(e).__name__, e=e)
                out.append(f"{sdb.short(cfg, deck)} #{index}: " + report)
            return "\n".join(out)

        def done(text, err):
            self.set_busy(False)
            self.s_log.setPlainText(err or text)
            self.db = sdb.connect(self.cfg)
            self.reload()
            self.statusBar().showMessage(tr("{title}: 끝났습니다").format(title=title), 8000)
            if self.tabs.currentIndex() != 2:   # 현황 탭이 아니면 결과 기록이 보이지 않으므로 창으로 알린다
                QMessageBox.information(self, title, (err or text)[:1500])

        self.start(work, done)

    def run_command(self, title, preview, apply):
        """먼저 무엇을 할지 보여 주고, 확인을 받은 뒤 실행한다."""
        cfg, lib = self.cfg, self.lib
        self.set_busy(True)

        def after_preview(text, err):
            self.set_busy(False)
            if err:
                return QMessageBox.critical(self, title, err)
            self.s_log.setPlainText(text)
            if "--apply" not in text:      # 할 일이 없으면 미리보기에 실행 안내가 나오지 않는다
                return
            if QMessageBox.question(self, title, text.split("--apply")[0].strip()[:1500] + tr("\n\n실행할까요? 덱은 먼저 백업합니다.")) != QMessageBox.Yes:
                return
            self.set_busy(True)
            self.start(lambda task: captured(apply, cfg, sdb.connect(cfg), lib), after_apply)

        def after_apply(text, err):
            self.set_busy(False)
            self.s_log.setPlainText(err or text)
            self.db = sdb.connect(self.cfg)
            self.texts.clear()
            self.reload()

        self.start(lambda task: captured(preview, cfg, sdb.connect(cfg), lib), after_preview)

    def set_busy(self, busy):
        for b in self.s_buttons:
            b.setEnabled(not busy)

    # ---------- 공통 ----------

    def start(self, fn, finished, progress=None, light=False):
        if not light and self.rendering:   # 그림을 만드느라 PowerPoint 를 잠깐 띄워 둔 중이면, 끝난 뒤에 시작한다 (서로의 PowerPoint 를 끄지 않도록)
            return QTimer.singleShot(400, lambda: self.start(fn, finished, progress, light))
        task = Task(fn)
        task.light = light
        task.done.connect(finished)
        if progress:
            task.progress.connect(progress)
        task.finished.connect(lambda: self.tasks.remove(task))
        if not light:   # 대장을 바꿀 수 있는 작업이 끝나면 '할 일'을 다시 확인한다
            task.finished.connect(self.check_timer.start)
        self.tasks.append(task)
        task.start()

    def size_text(self):
        mb = slidelib.library_size(self.lib)
        return f"{mb['라이브러리']:.0f}MB" + (tr(", 제외 보관 {0:.0f}MB").format(mb['제외']) if mb["제외"] >= 1 else "")

    def open_settings(self, tab=None):
        if any(not t.light for t in self.tasks):
            return QMessageBox.information(self, tr("설정"), tr("스캔·교체가 끝난 뒤에 해 주세요."))
        dlg = SettingsDialog(self, self.cfg)
        if tab is not None:
            dlg.tabs.setCurrentIndex(tab)
        code = dlg.exec()
        if code == SettingsDialog.MOVE:
            return self.move_library()
        if code != QDialog.Accepted:
            return
        scan, update, rules, storage = dlg.values()
        storage_changed = any(self.cfg.get(k) != v for k, v in storage.items())
        if storage_changed:   # 용량·보관은 스캔과 상관없으므로 바로 저장하고 정리만 한다
            self.cfg.update(storage)
            sdb.save_config(self.cfg)
        if (({Path(f) for f in scan}, {Path(f) for f in update}) == ({Path(f) for f in self.cfg["scan_folders"]}, set(sdb.update_roots(self.cfg)))
                and all(self.cfg.get(k) == v for k, v in rules.items())):
            if storage_changed:
                self.housekeep()
                self.recheck()   # 'Rev 정리'를 켜고 끄면 스캔하면 할 일이 달라진다
                return self.statusBar().showMessage(tr("용량·보관 설정을 저장했습니다."), 6000)
            return self.statusBar().showMessage(tr("설정이 바뀌지 않았습니다."), 6000)
        # 스캔 폴더에서 빠지는 곳에서만 쓰이던 슬라이드는 라이브러리에서 제외한다 (충분히 오래된 자료라서 빼는 것으로 본다)
        used = collections.defaultdict(list)
        for sid, path in self.db.execute("SELECT slide_id, deck_path FROM usages"):
            used[sid].append(path)
        orphans = sorted(sid for sid, paths in used.items() if not any(Path(p).is_relative_to(f) for p in paths for f in scan))
        if orphans:
            gone = [f for f in self.cfg["scan_folders"] if f not in scan]
            size = sum(f.stat().st_size for sid in orphans for f in slidelib.slide_files(self.lib, sid))
            sample = "\n".join(f"   {sid}  {self.slides[sid]['title'][:40]}" for sid in orphans[:8] if sid in self.slides)
            text = (tr("스캔 폴더에서 빠지는 곳:\n") + "\n".join(f"   {f}" for f in gone)
                    + tr("\n\n이곳에서만 쓰이던 슬라이드 {0}건(약 {1:.0f}MB)을 라이브러리에서 제외합니다.\n{sample}").format(len(orphans), size / 1e6, sample=sample)
                    + ("\n   …" if len(orphans) > 8 else "")
                    + tr("\n\n이 폴더를 나중에 스캔 폴더에 다시 넣으면, 이 슬라이드들을 복구할지 그때 묻습니다."
                      "\n용량을 비우려면 [제외한 슬라이드…]에서 완전히 삭제하세요."
                      "\n계속할까요?  [아니요]를 누르면 설정을 바꾸지 않습니다."))
            if QMessageBox.warning(self, tr("스캔 폴더 변경"), text, QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
                return self.statusBar().showMessage(tr("설정을 바꾸지 않았습니다."), 6000)
            captured(slidelib.remove, self.cfg, self.db, self.lib, orphans, True, "folder")
        # 같은 dict 를 고쳐야 이미 만들어 둔 DB 연결의 경로 표시 함수도 새 설정을 본다
        added = [f for f in scan if not any(Path(f).is_relative_to(o) for o in self.cfg["scan_folders"])]   # 새로 스캔 범위에 들어온 폴더
        self.cfg["scan_folders"], self.cfg["update_folders"] = scan, update
        self.cfg.update(rules)   # 업무 규칙. 표지·간지 판단이 바뀌었으면 다음 스캔이 덱을 다시 읽는다
        sy.use_rules(self.cfg)
        sdb.save_config(self.cfg)
        self.rescan(added)

    def move_library(self):
        """라이브러리 폴더를 통째로 다른 곳으로 옮기고 설정의 library_root 를 바꾼다 (대장 안의 경로는 상대 경로라 그대로 둔다).

        같은 드라이브면 폴더 이름만 바꾸므로 바로 끝난다. 다른 드라이브면 진행 창을 띄워 복사하고,
        파일 수와 크기를 확인한 뒤 설정을 바꾸고 원래 폴더를 지운다. 옮기는 동안은 대장을 닫아 둔다.
        """
        if any(not t.light for t in self.tasks):   # 스캔·교체 같은 실제 작업만 막는다 (PowerPoint 확인·켤 때 확인 같은 가벼운 것은 아래에서 기다린다)
            return QMessageBox.information(self, tr("라이브러리 옮기기"), tr("스캔·교체가 끝난 뒤에 해 주세요."))
        old = self.lib
        picked = QFileDialog.getExistingDirectory(self, tr("새 라이브러리 폴더 (비어 있는 폴더. 이 창의 [새 폴더]로 만들어 골라도 됩니다)"), str(old.parent))
        if not picked:
            return
        new = Path(picked)   # 고른 폴더 자체가 라이브러리 폴더가 된다 (그 안에 하위 폴더를 만들지 않는다)
        problem = slidelib.library_move_problem(self.cfg, old, new)
        if problem:
            return QMessageBox.warning(self, tr("라이브러리 옮기기"), problem)
        files = [p for p in old.rglob("*") if p.is_file()]
        size = sum(p.stat().st_size for p in files)
        same = self.same_drive(old, new)
        if not same and shutil.disk_usage(new).free < size + 200e6:
            return QMessageBox.warning(self, tr("라이브러리 옮기기"), tr("옮길 곳의 빈 공간이 모자랍니다 (필요 {0}).").format(human_size(size)))
        out_of_onedrive = "onedrive" in str(old).lower() and "onedrive" not in str(new).lower()
        text = (tr("라이브러리 폴더를 옮깁니다.\n\n지금:  {old}\n옮길 곳:  {new}\n크기:  {0} (파일 {1}개)\n\n").format(human_size(size), len(files), old=old, new=new)
                + (tr("같은 드라이브라 폴더를 바로 옮깁니다.") if same else
                   tr("다른 드라이브라 파일을 복사하고, 파일 수와 크기를 확인한 뒤 원래 폴더를 지웁니다. 몇 분 걸릴 수 있습니다."))
                + (tr("\nOneDrive 폴더 밖으로 옮기면 OneDrive(클라우드)에서는 지워집니다 (OneDrive 휴지통에 한동안 남습니다).") if out_of_onedrive else "")
                + tr("\n\n발표자료 덱과 대장의 기록은 그대로입니다. 계속할까요?"))
        if QMessageBox.question(self, tr("라이브러리 옮기기"), text) != QMessageBox.Yes:
            return
        self.moving = True   # 이제부터 PowerPoint 확인·켤 때 확인을 새로 시작하지 않는다 (둘 다 대장을 쓴다)
        self.statusBar().showMessage(tr("라이브러리를 옮길 준비를 하고 있습니다…"))
        self.when_idle(lambda: self.run_move(old, new, files, size, same))

    def when_idle(self, fn, waited=0.0):
        """가벼운 작업(PowerPoint 확인, 켤 때 확인, 미리보기 그림)이 다 끝나면 fn 을 부른다."""
        if self.tasks or self.checking or self.rendering or self.sim_embedding:   # 벡터를 적는 중이면 멈출 때까지 (similar.db 가 열려 있다)
            if waited > 60:   # 1분이 지나도 안 끝나면 그만둔다
                self.moving = False
                return QMessageBox.warning(self, tr("라이브러리 옮기기"), tr("다른 작업이 끝나지 않아 옮기지 못했습니다. 잠시 뒤 다시 해 주세요."))
            return QTimer.singleShot(200, lambda: self.when_idle(fn, waited + 0.2))
        fn()

    def run_move(self, old, new, files, size, same):
        """move_library 의 실제 옮기기. 가벼운 작업이 다 끝난 뒤에 불린다."""
        self.db.close()   # 대장 파일을 쥔 채로는 폴더를 옮길 수 없다
        gc.collect()
        if same:
            existed = new.exists()
            try:
                if existed:   # 비어 있는 것만 여기까지 온다 (library_move_problem). 이름을 바꿔 옮기려면 비워 둔 자리를 치운다
                    os.chmod(new, stat.S_IWRITE)   # OneDrive 폴더의 읽기 전용 표시
                    new.rmdir()
                os.rename(old, new)
            except OSError as e:
                if existed:
                    new.mkdir(parents=True, exist_ok=True)   # 골라 둔 빈 폴더를 되돌려 둔다
                self.db = sdb.connect(self.cfg)
                self.moving = False
                return QMessageBox.warning(self, tr("라이브러리 옮기기"),
                                           tr("옮기지 못했습니다. 라이브러리는 그대로입니다.\n\n{e}\n\nOneDrive 가 파일을 동기화하는 중이면 잠시 뒤 다시 해 보세요.").format(e=e))
            return self.switch_library(new, "")
        dlg = ProgressDialog(self, tr("라이브러리 옮기기"), len(files))
        dlg.label.setText(tr("준비 중…  (파일 {0}개, {1})").format(len(files), human_size(size)))
        dlg.detail.setText(tr("파일을 복사하고 있습니다. 확인한 뒤 원래 폴더를 지웁니다."))

        def stop_copy():   # 진행 창의 [중단]·닫기: 슬라이드 등록용 안내 대신 복사에 맞는 안내를 보인다
            dlg.stop = True
            dlg.button.setEnabled(False)
            dlg.detail.setText(tr("멈추는 중… 복사한 것은 지우고, 원래 라이브러리는 그대로 둡니다."))

        dlg.request_stop = stop_copy   # 창 닫기(X, Esc)가 부르는 것
        dlg.button.clicked.disconnect()
        dlg.button.clicked.connect(stop_copy)
        t0 = time.time()

        def on_progress(msg):
            done, tot, label = msg.split("|", 2)
            dlg.update(int(done), int(tot), label, time.time() - t0)

        def on_done(err, crash):
            dlg.finish()
            if err or crash:
                self.db = sdb.connect(self.cfg)
                self.moving = False
                return QMessageBox.warning(self, tr("라이브러리 옮기기"), tr("옮기지 못했습니다. 라이브러리는 그대로입니다.\n\n{0}").format(err or crash))
            try:
                slidelib.remove_tree(old)
                note = ""
            except OSError as e:
                note = tr("\n\n원래 폴더를 다 지우지 못했습니다. 직접 지워 주세요:\n{old}\n({e})").format(old=old, e=e)
            self.switch_library(new, note)

        self.start(lambda task: slidelib.copy_library(old, new, lambda d, t, label: task.progress.emit(f"{d}|{t}|{label}"), lambda: dlg.stop),
                   on_done, on_progress)
        dlg.show()

    @staticmethod
    def same_drive(a, b):
        """같은 드라이브(볼륨)인가. 같으면 폴더 이름만 바꿔 옮길 수 있다."""
        return os.stat(a).st_dev == os.stat(b).st_dev

    def switch_library(self, new, note):
        """옮긴 라이브러리를 쓰도록 설정을 바꾸고 다시 읽는다."""
        self.cfg["library_root"] = str(new)   # 같은 dict 를 고친다 (open_settings 참고)
        sdb.save_config(self.cfg)
        self.lib = new
        self.settings_path = new / "_index" / "app_settings.json"
        self.db = sdb.connect(self.cfg)
        self.moving = False
        self.reload()
        self.check_timer.start()
        QMessageBox.information(self, tr("라이브러리 옮기기"), tr("옮겼습니다.\n{new}{note}").format(new=new, note=note))

    def rescan(self, added=None, again=False):
        """스캔 = 등록까지. 먼저 읽기만 해서 할 일을 계산하고, 변환이 필요하면 예상 시간을 알린 뒤 진행 막대를 보여 준다.

        added: 방금 설정에서 새로 넣은 스캔 폴더들. 그 안에 예전에 제외했거나 완전히 삭제한 슬라이드가 있으면 복구할지 먼저 묻는다.
        again: 이 스캔 안에서 다시 부를 때 (복구 질문 뒤, 켤 때 확인이 끝나기를 기다린 뒤).
        스캔이 도는 중이면 새로 시작하지 않는다. 계획을 두 번 세워 둘 다 실행하면, 뒤의 것은 앞의 등록을 모른 채 같은 슬라이드를
        새 ID 로 또 등록한다 (2026-11-02 에 F5·할 일 줄을 거의 동시에 눌러 65쌍이 그렇게 생겼다).
        """
        if not again:
            if self.scanning:
                return self.statusBar().showMessage(tr("이미 스캔 중입니다. 끝난 뒤에 다시 해 주세요."), 6000)
            if any(not t.light for t in self.tasks) or self.moving:
                return self.statusBar().showMessage(tr("다른 작업(교체·라이브러리 옮기기 등)이 끝난 뒤에 스캔해 주세요."), 6000)
            self.scanning = True
        if self.checking:   # 켤 때의 확인이 아직 도는 중이면 끝난 뒤에 한다
            return QTimer.singleShot(500, lambda: self.rescan(added, again=True))
        cfg = self.cfg
        self.statusBar().showMessage(tr("스캔 중… 덱을 읽고 있습니다"))
        if isinstance(added, list) and added:
            def sample(items):
                return "".join(f"   {i['sid']}  {i['title'][:40]}\n" for i in items[:6]) + ("   …\n" if len(items) > 6 else "")

            def found(items, err):
                if err or not items:
                    return self.rescan(again=True)
                kept, gone = [i for i in items if i["archived"]], [i for i in items if not i["archived"]]
                text = (tr("새로 넣은 폴더에 예전에 제외한 슬라이드가 {0}건 있습니다.\n").format(len(items))
                        + (tr("\n보관 중인 것 {0}건 → 원래 ID 와 이력 그대로 되살립니다.\n{1}").format(len(kept), sample(kept)) if kept else "")
                        + (tr("\n완전히 삭제한 것 {0}건 → 덱에서 다시 읽어 새 슬라이드(새 ID)로 등록합니다.\n{1}").format(len(gone), sample(gone)) if gone else "")
                        + tr("\n모두 복구할까요?\n[아니요]를 누르면 계속 제외한 상태로 둡니다."))
                yes = QMessageBox.question(self, tr("제외한 슬라이드 복구"), text) == QMessageBox.Yes

                def decided(_, e):
                    self.db = sdb.connect(self.cfg)
                    if e:
                        QMessageBox.warning(self, tr("제외한 슬라이드 복구"), e)
                    self.rescan(again=True)

                self.start(lambda task: sy.apply_returning(cfg, sdb.connect(cfg), items, yes), decided)

            return self.start(lambda task: sy.find_returning(cfg, sdb.connect(cfg), added), found)

        def planned(plan, err):
            try:
                go(plan, err)
            except Exception:   # 중간에 오류가 나도 '스캔 중'에 갇히지 않게 한다
                self.scanning = False
                raise

        def go(plan, err):
            if err:
                self.scanning = False
                return QMessageBox.critical(self, tr("스캔"), err)
            if plan["purge"]:   # 없어진 PPT 파일에서만 쓰이던 슬라이드: 되살릴 수 없는 삭제이므로 마지막으로 확인한다
                ids = plan["purge"]
                size = sum(f.stat().st_size for sid in ids for f in slidelib.slide_files(self.lib, sid))
                msg = (tr("스캔 폴더에서 없어진 PPT 파일:\n")
                       + "".join(f"   {sdb.short(cfg, d)}\n" for d in plan["gone_decks"][:8]) + ("   …\n" if len(plan["gone_decks"]) > 8 else "")
                       + tr("\n이 파일에서만 쓰이던 슬라이드 {0}건(약 {1:.0f}MB)을 라이브러리에서 완전히 삭제합니다. 되살릴 수 없습니다.\n").format(len(ids), size / 1e6)
                       + "".join(f"   {sid}  {self.slides[sid]['title'][:40]}\n" for sid in ids[:8] if sid in self.slides) + ("   …\n" if len(ids) > 8 else "")
                       + tr("\n파일을 스캔 폴더 밖으로 옮긴 경우도 없어진 것으로 봅니다."
                         "\n계속할까요?  [아니요]를 누르면 슬라이드를 남겨 둡니다 ('어느 덱에도 없는 것' 보기에 나옵니다)."))
                if QMessageBox.warning(self, tr("없어진 파일의 슬라이드 삭제"), msg, QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
                    plan["purge"] = []
            text = sy.describe(cfg, plan)

            def without_powerpoint(note):   # 삭제·되살리기만 한다. PowerPoint 가 필요 없으므로 진행 창 없이 바로 한다
                light = dict(plan, promote=[], new_slides=[], new_revs=[], checkin=[], retag={}, files=0, tidy=[])
                return self.start(lambda task: sy.summarize(sy.run(cfg, sdb.connect(cfg), light)),
                                  lambda result, e: self.finish_scan(e or note + result, plan, refreshed=True))

            if not plan["files"] and not plan["retag"] and not plan["tidy"]:
                if plan["restore"] or plan["purge"]:
                    return without_powerpoint(text + "\n\n")
                return self.finish_scan(text if plan["conflicts"] or plan["skipped_open"] else "", plan)
            if QMessageBox.question(self, tr("스캔"), text + tr("\n\n진행하는 동안 PowerPoint 를 사용하지 말아 주세요. "
                                    "중간에 멈춰도 다음 스캔에서 이어서 합니다.\n\n지금 진행할까요?")) != QMessageBox.Yes:
                if plan["restore"] or plan["purge"]:
                    return without_powerpoint(tr("새 슬라이드 등록은 하지 않았습니다.\n\n"))
                return self.finish_scan(tr("등록은 하지 않고 사용처만 갱신했습니다."), plan)
            self.run_with_progress(
                tr("슬라이드 등록 중") if plan["files"] or plan["retag"] else tr("쓰는 덱이 없는 Rev 정리 중"), plan["files"] + len(plan["retag"]) + len(plan["tidy"]),
                lambda progress, cancelled: sy.summarize(sy.run(cfg, sdb.connect(cfg), plan, progress, cancelled)),
                lambda text: self.finish_scan(text, plan, refreshed=True))

        self.start(lambda task: sy.make_plan(cfg, sdb.connect(cfg)), planned)

    def finish_scan(self, message, plan, refreshed=False):
        cfg, lib = self.cfg, self.lib

        def done(_=None, err=""):
            self.scanning = False
            self.db = sdb.connect(self.cfg)
            self.plan = None   # 스캔했으므로 앞서 계산한 할 일은 낡았다. 곧 다시 확인한다
            self.reload()
            self.check_timer.start()
            notes = [n for n in (message, err) if n]
            stale = self.db.execute("SELECT COUNT(*) FROM usages u JOIN decks d ON d.path = u.deck_path "
                                    "WHERE u.state = '구버전' AND d.updatable = 1").fetchone()[0]
            if stale and notes:   # 이번 스캔으로 개정이 생겼다면, 작업 중인 덱을 어떻게 맞추는지 알려 준다
                notes.append(tr("작업 중인 덱(교체 대상 폴더)에 구버전 슬라이드가 {stale}장 있습니다.\n현황 탭의 [구버전 최신화]로 한꺼번에 바꾸거나, 라이브러리 탭의 사용처 표에서 골라 바꿀 수 있습니다.").format(stale=stale))
            if plan["skipped_files"]:
                notes.append(tr("건너뛴 파일:\n") + "\n".join(f"{a}: {tr(b)}" for a, b, *_ in plan["skipped_files"])
                             + (tr("\n\n☁ OneDrive 에만 있는 PPT 는 할 일 줄의 '☁ 아직 못 읽은 PPT' 나 트리의 오른쪽 클릭으로 이 PC 에 받으면 읽습니다.")
                                if any(s[1] == sy.ONLINE for s in plan["skipped_files"]) else ""))
            if notes:
                QMessageBox.information(self, tr("스캔"), "\n\n".join(notes))

        def refresh(task):
            db = sdb.connect(cfg)
            sy.refresh_usages(cfg, db)
            sdb.export_where_used(db, lib / tr("사용처.xlsx"))

        if refreshed:
            done()
        else:
            self.start(refresh, done)

    def run_with_progress(self, title, total, work, finished):
        """오래 걸리는 작업을 진행 막대와 함께 돌린다. work(progress, cancelled) → 결과 글, finished(결과 글)."""
        dlg = ProgressDialog(self, title, total)
        t0 = time.time()

        def on_progress(msg):
            done, tot, label = msg.split("|", 2)
            dlg.update(int(done), int(tot), label, time.time() - t0)

        def on_done(result, err):
            dlg.finish()
            finished(err or result)

        self.start(lambda task: work(lambda d, t, label: task.progress.emit(f"{d}|{t}|{label}"), lambda: dlg.stop), on_done, on_progress)
        dlg.show()

    def change_category(self):
        """고른 슬라이드의 분류를 바꾼다. ID 는 그대로다."""
        ids = self.picked_ids()
        if not ids:
            return
        names = sorted({s["category"] for s in self.slides.values()})
        current = self.slides[ids[0]]["category"]
        name, ok = QInputDialog.getItem(self, tr("분류 바꾸기"), tr("{0}장의 분류 (목록에서 고르거나 새 이름을 입력):").format(len(ids)),
                                        names, names.index(current) if current in names else 0, True)
        if ok and name.strip():
            self.db.executemany("UPDATE slides SET category = ? WHERE slide_id = ?", [(name.strip(), sid) for sid in ids])
            self.db.commit()
            self.reload()

    def split_selected_rev(self):
        """개정 이력에서 고른 Rev 를 떼어 별개의 새 슬라이드로 만든다."""
        sid, row = self.current_sid(), self.d_revs.currentRow()
        if not sid or row < 0:
            return QMessageBox.information(self, tr("새 ID 로 분리"), tr("개정 이력 표에서 떼어 낼 Rev 를 먼저 골라 주세요."))
        if self.d_revs.rowCount() < 2:
            return QMessageBox.information(self, tr("새 ID 로 분리"), tr("Rev 가 하나뿐인 슬라이드는 분리할 수 없습니다."))
        rev = int(self.d_revs.item(row, 0).text().split()[0].lstrip("r"))
        latest = rev == self.slides[sid]["rev"]
        if QMessageBox.question(
                self, tr("새 ID 로 분리"),
                tr("{sid} 의 Rev {rev} 를 떼어 별개의 새 슬라이드(새 ID)로 만듭니다.\n").format(sid=sid, rev=rev)
                + (tr("이 Rev 가 최신이므로 {sid} 는 그 앞 Rev 가 다시 최신이 됩니다.\n").format(sid=sid) if latest else "")
                + tr("이 Rev 를 쓰던 작업 덱의 슬라이드는 태그가 새 ID 로 바뀝니다 (덱은 먼저 백업).\n\n계속할까요?")) != QMessageBox.Yes:
            return
        cfg = self.cfg
        self.statusBar().showMessage(tr("분리 중… PowerPoint 를 구동합니다"))

        def done(result, err):
            self.db = sdb.connect(self.cfg)
            self.reload()
            if err:
                return QMessageBox.warning(self, tr("새 ID 로 분리"), err)
            new, problems = result
            QMessageBox.information(self, tr("새 ID 로 분리"), tr("{sid} 의 Rev {rev} → {new} (Rev 1)").format(sid=sid, rev=rev, new=new)
                                    + "".join(f"\n{deck}: {why}" for deck, why in problems))

        self.start(lambda task: sy.split_revision(cfg, sdb.connect(cfg), sid, rev), done)

    def merge_selected(self):
        """목록에서 고른 슬라이드들(같은 장표의 옛 버전·새 버전)을 한 슬라이드의 Rev 들로 합친다."""
        ids = self.picked_ids()
        if len(ids) < 2:
            return QMessageBox.information(self, tr("합치기"), tr("같은 장표인데 따로 등록된 슬라이드를 목록에서 둘 이상 골라 주세요.\n(Ctrl·Shift 를 누른 채 클릭하면 여러 장을 고를 수 있습니다)"))
        if len(ids) > 8:
            return QMessageBox.information(self, tr("합치기"), tr("한 번에 8개까지 합칠 수 있습니다."))
        dlg = MergeDialog(self, ids)
        if dlg.exec() != QDialog.Accepted:
            return
        target, order = dlg.choice()
        cfg = self.cfg
        self.statusBar().showMessage(tr("합치는 중…"))

        def done(r, err):
            self.db = sdb.connect(self.cfg)
            for sid in ids:
                self.texts.pop(sid, None)
            if not err:   # 구성안에 담아 둔 것은 남는 ID 로 바꾼다
                for i in range(self.recipe.count()):
                    if self.recipe.item(i).data(SID) in ids:
                        self.recipe.item(i).setData(SID, target)
            self.reload()
            for i in range(self.recipe.count()):
                self.recipe.item(i).setIcon(self.icons.get(self.recipe.item(i).data(SID), QIcon()))
            self.renumber()
            if err:
                return QMessageBox.warning(self, tr("합치기"), err)
            self.show_slides([target])
            QMessageBox.information(self, tr("합치기"), tr("{0} 을(를) {target} 에 합쳤습니다 (Rev 1 ~ {1}).\n\n덱은 건드리지 않았습니다. 작업 덱의 태그는 다음 [다시 스캔] 때 고쳐 적습니다.\n잘못 합쳤으면 개정 이력에서 Rev 를 골라 [새 ID 로 분리]하면 됩니다.").format(', '.join(r['gone']), r['revs'], target=target))

        self.start(lambda task: sy.merge_slides(cfg, sdb.connect(cfg), target, order), done)

    def promote_manual(self):
        """내용 해시가 같아도(글꼴·색만 고친 경우) 새 Rev 로 올린다: 라이브러리 원본의 지금 모습, 또는 사용처 표에서 고른 덱의 슬라이드."""
        sid = self.current_sid()
        if not sid:
            return
        s = self.slides[sid]
        rows = sorted({x.row() for x in self.d_usage.selectedIndexes()})
        use = self.usage_rows[rows[0]] if len(rows) == 1 and self.usage_rows[rows[0]]["state"] == "최신" else None
        path = self.lib / "slides" / f"{sid}.pptx"
        last = self.db.execute("SELECT MAX(at) FROM log WHERE slide_id = ? AND action IN ('등록', '개정', '합치기', '분리')", (sid,)).fetchone()[0]
        saved = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(path.stat().st_mtime)) if path.exists() else ""
        untouched = bool(last and saved and saved <= last)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle(tr("서식만 고친 것을 새 Rev 로"))
        box.setText(
            tr("{sid} 을(를) Rev {0} → {1} 로 올립니다.\n\n글꼴·색처럼 서식만 고치면 프로그램이 '고침'으로 알아채지 못합니다. 그럴 때 직접 새 Rev 로 올리는 기능입니다.\n글·그림·배치를 고친 것은 [다시 스캔]이 알아서 올리므로 여기서 할 필요가 없습니다.\n\n어느 것을 새 Rev 로 올릴까요?\n  · 라이브러리 원본: [원본 열기]로 고쳐 저장한 지금의 원본 파일 (저장 {saved})").format(s['rev'], s['rev'] + 1, sid=sid, saved=saved)
            + (tr("\n     ※ 마지막으로 등록한 뒤에 원본 파일이 바뀌지 않았습니다.") if untouched else "") + "\n"
            + (tr("  · 고른 덱: {0} 의 {1}번 슬라이드").format(Path(use['deck']).name, use['index']) if use else
               tr("  · 덱에서 고쳤다면: 취소하고, 사용처 표에서 그 덱(상태 '최신') 한 줄을 고른 뒤 다시 누르세요"))
            + tr("\n\n올리고 나면 태그가 있는 다른 덱은 '구버전'으로 나옵니다.\n태그가 없는 덱(교체 대상 폴더 밖)은 구별하지 못해 '최신'으로 보입니다."))
        b_lib = box.addButton(tr("라이브러리 원본을 새 Rev 로"), QMessageBox.AcceptRole)
        b_deck = box.addButton(tr("고른 덱의 슬라이드를 새 Rev 로"), QMessageBox.AcceptRole) if use else None
        box.addButton(tr("취소"), QMessageBox.RejectRole)
        box.exec()
        if box.clickedButton() is b_lib:
            self.promote_library(sid)
        elif b_deck is not None and box.clickedButton() is b_deck:
            self.promote_deck(sid, use["deck"], use["index"])

    def promote_library(self, sid):
        """라이브러리 원본 파일의 지금 모습을, 내용 해시가 같더라도 새 Rev 로 올린다."""
        cfg, lib, title = self.cfg, self.lib, tr("서식만 고친 것을 새 Rev 로")
        self.statusBar().showMessage(tr("새 Rev 로 올리는 중… PowerPoint 를 구동합니다"))

        def done(text, err):
            self.db = sdb.connect(self.cfg)
            self.texts.pop(sid, None)
            self.reload()
            text = (text or "").split(tr("\n라이브러리 "))[0].strip()   # 뒤에 붙는 전체 현황은 뺀다
            if err or tr("\n체크인 {done}건 완료").format(done=1).strip() not in text:
                return QMessageBox.warning(self, title, err or text)
            QMessageBox.information(self, title, tr("{sid} 을(를) Rev {0} 로 올렸습니다.\n이 슬라이드를 쓴 덱은 사용처 표에서 골라 최신 슬라이드로 교체할 수 있습니다.").format(self.slides[sid]['rev'], sid=sid))

        self.start(lambda task: captured(slidelib.checkin, cfg, sdb.connect(cfg), lib, [sid], tr("수동 개정 (서식만 고침)"), True, True, [sid]), done)

    def promote_deck(self, sid, deck, index):
        """덱에 들어 있는 슬라이드를, 내용 해시가 같더라도 새 Rev 로 올린다. 그 덱의 슬라이드에는 새 Rev 번호를 태그로 적는다."""
        cfg, title = self.cfg, tr("서식만 고친 것을 새 Rev 로")
        self.statusBar().showMessage(tr("새 Rev 로 올리는 중… PowerPoint 를 구동합니다"))

        def done(text, err):
            self.db = sdb.connect(self.cfg)
            self.texts.pop(sid, None)
            self.reload()
            if err or tr("개정 1건") not in (text or ""):
                return QMessageBox.warning(self, title, err or text)
            QMessageBox.information(self, title, tr("{sid} 을(를) Rev {0} 로 올렸습니다 ({1} #{index} 의 모습).\n{text}").format(self.slides[sid]['rev'], Path(deck).name, sid=sid, index=index, text=text))

        self.start(lambda task: sy.summarize(sy.promote_same(cfg, sdb.connect(cfg), deck, index)), done)

class CompareDialog(QDialog):
    """슬라이드의 두 모습을 나란히 보여 준다: 덱에 든 것 ↔ 라이브러리 최신, 또는 이전 Rev ↔ 최신 Rev.

    pairs: [{"title", "left": 한 장, "right": 한 장}]  한 장 = Main.lib_side / deck_side 가 만든 것
    accept: 주면 그 이름의 확인 단추가 생긴다 (교체 전 확인). 없으면 보기만 한다.
    작은 그림이 있으면 바로 보여 주고, 없는 것(이전 Rev, 덱에서 고친 모습)은 PowerPoint 로 만들어 채운다.
    """

    def __init__(self, main, pairs, accept=None, note=""):
        super().__init__(main)
        self.main, self.pairs, self.at, self.asked = main, pairs, 0, set()
        self.setWindowTitle(tr("나란히 비교"))
        self.title = QLabel()
        self.title.setObjectName("h1")
        self.title.setWordWrap(True)
        cols = QHBoxLayout()
        self.caption, self.image = [], []
        for k in range(2):
            caption = QLabel()
            image = ClickLabel()
            image.setFixedSize(640, 360)
            image.setAlignment(Qt.AlignCenter)
            image.setWordWrap(True)
            image.setObjectName("well")
            image.setToolTip(tr("누르면 크게 봅니다. 크게 본 상태에서 ← → 를 누르면 두 모습이 번갈아 나와 달라진 곳이 잘 보입니다."))
            image.clicked.connect(lambda k=k: self.enlarge(k))
            col = QVBoxLayout()
            col.addWidget(caption)
            col.addWidget(image)
            cols.addLayout(col)
            self.caption.append(caption)
            self.image.append(image)
        self.diff = QPlainTextEdit()
        self.diff.setReadOnly(True)
        self.diff.setMaximumHeight(120)
        self.b_prev, self.b_next, self.count = QPushButton(tr("◀ 이전")), QPushButton(tr("다음 ▶")), QLabel()
        self.b_prev.clicked.connect(lambda: self.go(-1))
        self.b_next.clicked.connect(lambda: self.go(1))
        nav = QHBoxLayout()
        for x in (self.b_prev, self.count, self.b_next):
            nav.addWidget(x)
            x.setVisible(len(pairs) > 1)
        nav.addStretch()
        if accept:
            ok = QPushButton(accept)
            ok.setObjectName("primary")
            ok.clicked.connect(self.accept)
            nav.addWidget(ok)
        close = QPushButton(tr("취소") if accept else tr("닫기"))
        close.clicked.connect(self.reject)
        nav.addWidget(close)
        lay = QVBoxLayout(self)
        lay.addWidget(self.title)
        lay.addLayout(cols)
        lay.addWidget(QLabel(tr("달라진 글   (−  왼쪽에만 있는 줄      +  오른쪽에만 있는 줄)")))
        lay.addWidget(self.diff)
        if note:
            text = QPlainTextEdit(note)
            text.setReadOnly(True)
            text.setMaximumHeight(130)
            lay.addWidget(text)
        lay.addLayout(nav)
        self.refresh()

    def go(self, step):
        self.at = max(0, min(len(self.pairs) - 1, self.at + step))
        self.refresh()

    def refresh(self):
        p = self.pairs[self.at]
        sides = (p["left"], p["right"])
        self.title.setText(p["title"])
        missing = []
        for k, side in enumerate(sides):
            self.caption[k].setText(side["label"])
            path, _ = self.main.side_image(side)
            if path:
                self.image[k].setPixmap(QPixmap(str(path)).scaled(self.image[k].size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
            else:
                self.image[k].setText(tr("그림을 만드는 중…\n(PowerPoint 를 잠깐 띄웁니다)") if side["source"] else
                                      tr("이 Rev 의 파일이 남아 있지 않아 그림을 보여 줄 수 없습니다."))
                missing.append(side)
        if missing and self.at not in self.asked:   # 작은 그림도 없는 것만 만든다
            self.asked.add(self.at)
            self.main.render(missing, self.refresh)
        if "diff" not in p:
            a, b = (self.main.side_text(s) for s in sides)
            if a is None or b is None:
                p["diff"] = tr("(글을 읽을 수 없어 견주지 못했습니다)")
            else:
                a, b = ([" ".join(x.split()) for x in t.splitlines() if x.strip()] for t in (a, b))
                gone, new = [x for x in a if x not in b], [x for x in b if x not in a]
                p["diff"] = "\n".join([f"−  {x}" for x in gone] + [f"+  {x}" for x in new]) or tr("글은 같습니다. 그림·배치·서식만 다릅니다.")
        self.diff.setPlainText(p["diff"])
        self.count.setText(f"{self.at + 1} / {len(self.pairs)}")
        self.b_prev.setEnabled(self.at > 0)
        self.b_next.setEnabled(self.at < len(self.pairs) - 1)

    def enlarge(self, k):
        p = self.pairs[self.at]
        PreviewDialog(self.main, [p["left"], p["right"]], k, parent=self).exec()
        self.refresh()


class RevOrderDialog(QDialog):
    """Rev 의 차례를 ▲▼ 로 바꾼다. 맨 아래가 최신이다."""

    def __init__(self, main, sid, revs, here=None):
        """here: 지금 보고 있는 덱의 장에 든 Rev. 그 줄을 노란 바탕으로 강조하고 처음부터 골라 둔다."""
        super().__init__(main)
        self.setWindowTitle(tr("Rev 순서 바꾸기 — {sid}").format(sid=sid))
        self.list = QListWidget()
        cur = revs[-1][0]
        for rev, date, src, note in revs:   # 오래된 것부터 (표와 반대). 맨 아래가 최신
            item = QListWidgetItem(f"r{rev}" + (tr("  (최신)") if rev == cur else "") + (tr("  ◀ 지금 보는 덱의 장") if rev == here else "")
                                   + f"   {date or '?'}   {src or ''}" + (f"   · {note}" if note else ""))
            item.setData(SID, rev)
            if rev == here:
                item.setBackground(QColor(C["rev_here"]))
                item.setToolTip(tr("지금 보고 있는 덱의 장에 든 Rev"))
            self.list.addItem(item)
        self.list.setCurrentRow(next((i for i in range(self.list.count()) if self.list.item(i).data(SID) == here), self.list.count() - 1))
        up, down = QPushButton(tr("▲ 앞으로")), QPushButton(tr("▼ 뒤로 (최신 쪽)"))
        up.clicked.connect(lambda: self.move(-1))
        down.clicked.connect(lambda: self.move(1))
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("위가 오래된 것, 맨 아래가 최신입니다. 줄을 골라 ▲▼ 로 옮기세요. 번호는 새 차례대로 r1, r2, … 다시 매겨집니다.")))
        lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        row.addWidget(up)
        row.addWidget(down)
        row.addStretch()
        lay.addLayout(row)
        lay.addWidget(buttons)
        self.resize(760, 360)

    def move(self, step):
        i = self.list.currentRow()
        j = i + step
        if i < 0 or not 0 <= j < self.list.count():
            return
        item = self.list.takeItem(i)
        self.list.insertItem(j, item)
        self.list.setCurrentRow(j)

    def order(self):
        return [self.list.item(i).data(SID) for i in range(self.list.count())]


class PreviewDialog(QDialog):
    """슬라이드를 크게 본다. ← → 로 앞뒤 장, Space·Esc·Enter 로 닫는다.

    items: 슬라이드 ID 또는 한 장(Main.lib_side 등이 만든 것)의 목록. 작은 그림을 먼저 보여 주고, 선명한 그림은 PowerPoint 로 만들어 바꿔 넣는다.
    """

    def __init__(self, main, items, at=0, parent=None):
        super().__init__(parent or main)
        self.main, self.items, self.at, self.asked, self.pixmap = main, list(items), at, set(), None
        self.setWindowTitle(tr("크게 보기"))
        self.image = QLabel()
        self.image.setAlignment(Qt.AlignCenter)
        self.image.setStyleSheet("background: #202124; color: #c9ccd1;")
        self.image.setMinimumSize(480, 270)
        self.caption = QLabel()
        self.caption.setObjectName("muted")
        lay = QVBoxLayout(self)
        lay.addWidget(self.image, 1)
        lay.addWidget(self.caption)
        area = main.screen().availableGeometry()
        width = min(1600, int(area.width() * 0.8))
        self.resize(width, min(int(width * 9 / 16) + 60, int(area.height() * 0.88)))
        self.refresh()

    def item(self, i):
        if isinstance(self.items[i], str):   # 목록의 슬라이드는 볼 때에야 채운다 (수백 장을 미리 준비하지 않도록)
            sid = self.items[i]
            s = self.main.slides[sid]
            self.items[i] = self.main.lib_side(sid, s["rev"], f"{sid} · {s['title']}")
        return self.items[i]

    def refresh(self):
        it = self.item(self.at)
        path, big = self.main.side_image(it)
        self.pixmap = QPixmap(str(path)) if path else None
        self.fit()
        wait = "" if big or not it["source"] else tr("     ·     선명한 그림을 만드는 중…")
        self.caption.setText(tr("{0}     ·     {1} / {2}{wait}     ·     ← → 앞뒤,  Space·Esc 닫기").format(it['label'], self.at + 1, len(self.items), wait=wait))
        if not big and it["source"] and self.at not in self.asked:
            self.asked.add(self.at)
            ahead = [self.item(i) for i in range(self.at + 1, min(self.at + 3, len(self.items)))]   # 다음 두 장도 미리 만들어 둔다
            self.main.render([it] + ahead, self.refresh)

    def fit(self):
        if self.pixmap and not self.pixmap.isNull():
            self.image.setPixmap(self.pixmap.scaled(self.image.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
        else:
            self.image.setText(tr("그림을 만드는 중…") if self.item(self.at)["source"] else tr("그림이 없습니다"))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.fit()

    def keyPressEvent(self, event):
        key = event.key()
        if key in (Qt.Key_Right, Qt.Key_Down, Qt.Key_PageDown):
            self.go(1)
        elif key in (Qt.Key_Left, Qt.Key_Up, Qt.Key_PageUp):
            self.go(-1)
        elif key in (Qt.Key_Space, Qt.Key_Escape, Qt.Key_Return, Qt.Key_Enter):
            self.accept()
        else:
            super().keyPressEvent(event)

    def go(self, step):
        at = max(0, min(len(self.items) - 1, self.at + step))
        if at != self.at:
            self.at = at
            self.refresh()


class BackupDialog(QDialog):
    """덱을 고치기 직전에 남겨 둔 백업(덱마다 가장 최근 1개)으로 되돌린다."""

    def __init__(self, main):
        super().__init__(main)
        self.main, self.changed, self.rows = main, False, []
        self.setWindowTitle(tr("교체 되돌리기"))
        self.resize(1040, 520)
        info = QLabel(tr("프로그램이 덱을 고칠 때(슬라이드 교체, 태그 기록)마다 고치기 직전의 덱을 덱마다 1개씩 남겨 둡니다. 덱을 골라 그때로 되돌릴 수 있습니다.\n"
                      "되돌리면 지금의 덱이 새 백업이 되므로, 되돌린 것을 다시 되돌릴 수도 있습니다. 그보다 앞선 상태는 OneDrive 의 버전 기록에서 찾습니다."))
        info.setObjectName("muted")
        info.setWordWrap(True)
        self.table = table([tr("덱"), tr("백업한 때"), tr("그때 한 일"), tr("그 뒤의 덱")], [0, 150, 360, 150])
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        b_restore = QPushButton(tr("고른 덱을 백업으로 되돌리기"))
        b_restore.setObjectName("primary")
        b_restore.clicked.connect(self.restore)
        b_open = QPushButton(tr("백업 파일 열어 보기"))
        b_open.clicked.connect(lambda: self.picked() and os.startfile(self.picked()["file"]))
        b_close = QPushButton(tr("닫기"))
        b_close.clicked.connect(self.accept)
        row = QHBoxLayout()
        row.addWidget(b_open)
        row.addStretch()
        row.addWidget(b_restore)
        row.addWidget(b_close)
        lay = QVBoxLayout(self)
        lay.addWidget(info)
        lay.addWidget(self.table)
        lay.addLayout(row)
        self.fill()

    def fill(self):
        self.rows = slidelib.list_backups(self.main.db, self.main.lib)
        fill(self.table, [(sdb.short(self.main.cfg, b["deck"]), b["at"].strftime("%Y-%m-%d %H:%M:%S"), b["what"],
                           tr("파일이 없음") if b["gone"] else (tr("그 뒤에 또 바뀜") if b["edited"] else tr("그대로"))) for b in self.rows])
        for i, b in enumerate(self.rows):
            self.table.item(i, 0).setToolTip(tr("{0}\n백업: {1}").format(b['deck'], b['file']))
            if b["edited"]:
                self.table.item(i, 3).setForeground(QColor(STATE_COLOR["구버전"]))

    def picked(self):
        return self.rows[self.table.currentRow()] if 0 <= self.table.currentRow() < len(self.rows) else None

    def restore(self):
        b = self.picked()
        if not b:
            return QMessageBox.information(self, tr("교체 되돌리기"), tr("되돌릴 덱을 표에서 골라 주세요."))
        text = (tr("{0}\n\n이 덱을 {1:%Y-%m-%d %H:%M} 의 백업으로 되돌립니다. 그때 한 일: {2}\n").format(sdb.short(self.main.cfg, b['deck']), b['at'], b['what'])
                + (tr("\n※ 그 뒤에 덱이 또 바뀌었습니다. 되돌리면 그 뒤에 덱에서 고친 것도 함께 사라집니다.\n") if b["edited"] else "")
                + tr("\n지금의 덱은 새 백업으로 남습니다. 계속할까요?"))
        if QMessageBox.warning(self, tr("교체 되돌리기"), text, QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            slidelib.restore_backup(self.main.cfg, self.main.db, self.main.lib, b["deck"], b["file"])
            sy.refresh_usages(self.main.cfg, self.main.db)   # 되돌린 덱을 다시 읽어 사용처를 맞춘다
            sdb.export_where_used(self.main.db, self.main.lib / tr("사용처.xlsx"))
        except SystemExit as e:
            QApplication.restoreOverrideCursor()
            return QMessageBox.warning(self, tr("교체 되돌리기"), str(e))
        QApplication.restoreOverrideCursor()
        self.changed = True
        self.fill()
        QMessageBox.information(self, tr("교체 되돌리기"), tr("{0} 을(를) 되돌렸습니다.").format(Path(b['deck']).name))


class LogDialog(QDialog):
    """지금까지 한 일의 기록 (등록, 개정, 교체, 태그 기록, 제외, 합치기 …). 최근 것부터."""

    def __init__(self, main):
        super().__init__(main)
        self.main = main
        self.setWindowTitle(tr("작업 기록"))
        self.resize(1200, 640)
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr("⌕  작업 · 슬라이드 ID · 덱 이름 · 내용으로 거르기"))
        self.search.textChanged.connect(lambda *_: self.fill())
        self.table = table([tr("때"), tr("작업"), tr("슬라이드"), tr("덱"), tr("내용")], [150, 110, 130, 330, 0])
        self.info = QLabel()
        self.info.setObjectName("muted")
        b_close = QPushButton(tr("닫기"))
        b_close.clicked.connect(self.accept)
        row = QHBoxLayout()
        row.addWidget(self.info, 1)
        row.addWidget(b_close)
        lay = QVBoxLayout(self)
        lay.addWidget(self.search)
        lay.addWidget(self.table)
        lay.addLayout(row)
        self.fill()

    def fill(self):
        q = f"%{self.search.text().strip()}%"
        total = self.main.db.execute("SELECT COUNT(*) FROM log").fetchone()[0]
        word = self.search.text().strip().lower()   # 작업 이름은 대장에 한국어로 적혀 있다. 화면에 보이는 이름으로도 찾는다
        named = [a for (a,) in self.main.db.execute("SELECT DISTINCT action FROM log") if word in tr(a).lower()]
        rows = self.main.db.execute(
            "SELECT at, action, slide_id, short(deck_path), detail FROM log "
            f"WHERE action LIKE ? OR action IN ({','.join('?' * len(named))}) OR slide_id LIKE ? OR deck_path LIKE ? OR detail LIKE ? ORDER BY rowid DESC LIMIT 1000",
            (q, *named, q, q, q)).fetchall()
        fill(self.table, [(r[0], tr(r[1])) + tuple(r[2:]) for r in rows])   # 작업 이름은 대장에 한국어로 적혀 있다
        for i, r in enumerate(rows):
            self.table.item(i, 4).setToolTip(r[4] or "")
        self.info.setText(tr("기록 {total}건 중 {0}건").format(len(rows), total=total) + (tr("  (최근 1,000건까지 보여 줍니다. 더 앞의 것은 검색으로 찾으세요)") if len(rows) == 1000 else ""))


class RecipeList(QListWidget):
    """덱 빌더의 구성안. 안에서 끌어 순서를 바꾸고, 왼쪽 라이브러리 목록에서 끌어다 놓으면 놓은 자리에 담긴다."""
    dropped = Signal(list, int)   # (슬라이드 ID 들, 넣을 자리)

    def __init__(self):
        super().__init__()
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDragDropMode(QAbstractItemView.DragDrop)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setDropIndicatorShown(True)

    def outside(self, event):
        return isinstance(event.source(), QListWidget) and event.source() is not self

    def dragEnterEvent(self, event):
        if self.outside(event):
            event.setDropAction(Qt.CopyAction)
            event.accept()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if self.outside(event):
            event.setDropAction(Qt.CopyAction)
            event.accept()
        else:
            super().dragMoveEvent(event)

    def drop_row(self, pos):
        """놓은 자리: 칸의 아래쪽 절반에 놓으면 그 칸 다음."""
        index = self.indexAt(pos)
        if not index.isValid():
            return self.count()
        rect = self.visualRect(index)
        return index.row() + (1 if pos.y() > rect.center().y() else 0)

    def dropEvent(self, event):
        if not self.outside(event):
            return super().dropEvent(event)   # 안에서 순서 바꾸기
        src = event.source()
        ids = [src.item(i).data(SID) for i in range(src.count()) if src.item(i).isSelected()]
        event.setDropAction(Qt.CopyAction)   # 왼쪽 목록에서는 빼지 않는다
        event.accept()
        self.dropped.emit(ids, self.drop_row(event.position().toPoint()))


class DeckPickDialog(QDialog):
    """구성안을 불러올 덱을 고른다: 스캔한 덱(최근 것부터) 또는 다른 파일."""

    def __init__(self, main):
        super().__init__(main)
        self.main, self.path = main, None
        self.setWindowTitle(tr("지난 덱에서 시작"))
        self.resize(900, 560)
        info = QLabel(tr("고른 덱에 든 라이브러리 슬라이드를 덱의 순서대로 구성안에 담습니다. [PPT 만들기]를 누르면 모두 라이브러리 최신 Rev 로 들어가고, "
                      "서식(마스터)은 그 덱의 것을 씁니다. 표지·목차·간지처럼 라이브러리에 없는 장은 빠집니다."))
        info.setObjectName("muted")
        info.setWordWrap(True)
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr("⌕  덱 이름·폴더로 거르기"))
        self.search.textChanged.connect(lambda *_: self.fill())
        self.list = QListWidget()
        self.list.itemDoubleClicked.connect(lambda *_: self.pick())
        b_file = QPushButton(tr("다른 파일에서…"))
        b_file.clicked.connect(self.pick_file)
        b_ok = QPushButton(tr("이 덱으로 시작"))
        b_ok.setObjectName("primary")
        b_ok.clicked.connect(self.pick)
        b_cancel = QPushButton(tr("취소"))
        b_cancel.clicked.connect(self.reject)
        row = QHBoxLayout()
        row.addWidget(b_file)
        row.addStretch()
        row.addWidget(b_ok)
        row.addWidget(b_cancel)
        lay = QVBoxLayout(self)
        lay.addWidget(info)
        lay.addWidget(self.search)
        lay.addWidget(self.list)
        lay.addLayout(row)
        m = main
        self.decks = sorted(((m.deck_day.get(p, ""), p, i) for p, i in m.deck_info.items() if i["used"]), reverse=True)
        self.fill()

    def fill(self):
        q = self.search.text().strip().lower()
        self.list.clear()
        for day, path, info in self.decks:
            name = sdb.short(self.main.cfg, path)
            if q and q not in name.lower():
                continue
            old = sum(1 for st in info["state"].values() if st != "최신")
            item = QListWidgetItem(tr("{day}    {name}    ·  {0}장 중 {1}장이 라이브러리에 있음").format(info['count'], info['used'], day=day, name=name) + (tr("  ·  최신이 아닌 것 {old}장").format(old=old) if old else ""))
            item.setData(SID, path)
            item.setToolTip(path)
            self.list.addItem(item)
        if self.list.count():
            self.list.setCurrentRow(0)

    def pick(self):
        if self.list.currentItem():
            self.path = self.list.currentItem().data(SID)
            self.accept()

    def pick_file(self):
        start = str(Path(self.decks[0][1]).parent) if self.decks else ""
        path, _ = QFileDialog.getOpenFileName(self, tr("덱 고르기"), start, "PowerPoint (*.pptx)")
        if path:
            self.path = str(Path(path))
            self.accept()


class LineageDialog(QDialog):
    """한 슬라이드의 계보: Rev 를 왼쪽부터 차례로 놓고, 그 Rev 가 지금 어느 덱에 들어 있는지 보여 준다."""

    def __init__(self, main, sid):
        super().__init__(main)
        self.main, self.sid, self.images = main, sid, []
        s = main.slides[sid]
        self.setWindowTitle(tr("계보 — {sid}").format(sid=sid))
        area = main.screen().availableGeometry()
        revs = main.db.execute("SELECT rev, first_seen, source_deck, note FROM revisions WHERE slide_id = ? ORDER BY rev", (sid,)).fetchall()
        self.resize(min(area.width() - 80, 120 + 280 * (len(revs) + 1)), min(760, area.height() - 80))
        uses = collections.defaultdict(list)   # Rev → [(덱 날짜, 덱, 번호)]
        edited = []
        for deck, index, rev, state in main.db.execute("SELECT deck_path, slide_index, rev, state FROM usages WHERE slide_id = ?", (sid,)):
            (edited if state in ("로컬수정", "충돌") else uses[rev]).append((main.deck_day.get(deck, ""), deck, index, rev, state))
        head = QLabel(tr("{sid} · {0}\nRev 를 왼쪽(처음)부터 오른쪽(최신)으로 놓았습니다. 각 Rev 아래는 지금 그 Rev 가 그대로 들어 있는 덱입니다 (날짜가 늦은 것부터).").format(s['title'], sid=sid))
        head.setWordWrap(True)
        row = QHBoxLayout()
        self.sides = [main.lib_side(sid, rev) for rev, *_ in revs]
        for k, (rev, first_seen, source, note) in enumerate(revs):
            decks = sorted(uses.get(rev, []), reverse=True)
            row.addWidget(self.column(k, f"Rev {rev}" + (tr("  (최신)") if rev == s["rev"] else ""),
                                      tr("처음 나온 날 {0}\n처음 나온 곳 {1}").format(first_seen or '?', sdb.short(main.cfg, source) or '?') + (f"\n{note}" if note else ""),
                                      decks, k < len(revs) - 1))
        if edited:   # 덱에서 고쳐서 어느 Rev 와도 같지 않은 것
            row.addWidget(self.column(None, tr("덱에서 고친 것"), tr("어느 Rev 와도 같지 않습니다. 다음 스캔 때 새 Rev 가 되거나, 충돌이면 현황 탭에서 정합니다."),
                                      sorted(edited, reverse=True), False))
        row.addStretch()
        inner = QWidget()
        inner.setLayout(row)
        scroll = QScrollArea()
        scroll.setWidget(inner)
        scroll.setWidgetResizable(True)
        close = QPushButton(tr("닫기"))
        close.clicked.connect(self.accept)
        foot = QHBoxLayout()
        foot.addStretch()
        foot.addWidget(close)
        lay = QVBoxLayout(self)
        lay.addWidget(head)
        lay.addWidget(scroll, 1)
        lay.addLayout(foot)
        self.refresh()
        missing = [side for side in self.sides if not main.side_image(side)[0]]
        if missing:   # 그림이 없는 이전 Rev 는 만들어 채운다
            main.render(missing, self.refresh)

    def column(self, k, title, info, decks, compare_next):
        box = QFrame()
        box.setFrameShape(QFrame.StyledPanel)
        box.setFixedWidth(270)
        lay = QVBoxLayout(box)
        t = QLabel(title)
        t.setObjectName("h1")
        lay.addWidget(t)
        if k is not None:
            image = ClickLabel()
            image.setFixedSize(248, 140)
            image.setAlignment(Qt.AlignCenter)
            image.setObjectName("well")
            image.setToolTip(tr("누르면 크게 봅니다. ← → 로 Rev 를 차례로 넘깁니다."))
            image.clicked.connect(lambda k=k: PreviewDialog(self.main, self.sides, k, parent=self).exec())
            lay.addWidget(image)
            self.images.append((image, self.sides[k]))
        text = QLabel(info)
        text.setObjectName("muted")
        text.setWordWrap(True)
        lay.addWidget(text)
        lay.addWidget(QLabel(tr("이 Rev 가 든 덱  {0}개").format(len(decks)) if k is not None else tr("{0}곳").format(len(decks))))
        lst = QListWidget()
        for day, deck, index, rev, state in decks:
            item = QListWidgetItem(f"{day}  {Path(deck).stem}  #{index}" + ("" if k is not None else tr("  (r{rev} 을 고침{0})").format(tr(', 충돌') if state == '충돌' else '', rev=rev)))
            item.setToolTip(tr("{deck}\n더블클릭 = 덱 열기").format(deck=deck))
            item.setData(SID, deck)
            lst.addItem(item)
        lst.itemDoubleClicked.connect(lambda item: self.main.open_deck(item.data(SID), self))
        lay.addWidget(lst, 1)
        if compare_next:
            b = QPushButton(tr("다음 Rev 와 비교 →"))
            b.clicked.connect(lambda _=False, k=k: self.main.compare([{"title": f"{self.sid} · {self.main.slides[self.sid]['title']}",
                                                                         "left": self.sides[k], "right": self.sides[k + 1]}]))
            lay.addWidget(b)
        return box

    def refresh(self):
        for image, side in self.images:
            path, _ = self.main.side_image(side)
            if path:
                image.setPixmap(QPixmap(str(path)).scaled(image.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
            else:
                image.setText(tr("그림을 만드는 중…") if side["source"] else tr("이 Rev 의 파일이 남아 있지 않습니다"))


class NotesDialog(QDialog):
    """슬라이드에 키워드와 메모를 붙인다. 여러 장을 골랐으면 키워드를 더하기만 한다."""

    def __init__(self, main, ids):
        super().__init__(main)
        one, s = len(ids) == 1, main.slides[ids[0]]
        self.setWindowTitle(tr("키워드·메모"))
        self.resize(600, 380 if one else 210)
        head = QLabel(f"{ids[0]} · {s['title']}" if one else tr("고른 {0}장에 키워드를 더합니다. 이미 붙어 있는 키워드와 메모는 그대로 둡니다.").format(len(ids)))
        head.setWordWrap(True)
        self.words = QLineEdit(", ".join(main.words(s)) if one else "")
        self.words.setPlaceholderText(tr("쉼표로 구분합니다.  예) 임원보고, 일정, 26년 계획"))
        used = QLabel(tr("쓰고 있는 키워드:  ") + (", ".join(sorted(main.keywords)) or tr("아직 없음")))
        used.setObjectName("muted")
        used.setWordWrap(True)
        self.memo = QPlainTextEdit(s["memo"] or "") if one else None
        # 제안: 이 슬라이드에 유독 많이 나오고 다른 슬라이드의 제목에도 쓰이는 낱말. 누르면 키워드 칸에 더해진다
        hints = main.sim_index.keywords_for(ids[0]) if one and main.sim_index is not None else []
        self.hint_row = QHBoxLayout()
        self.hint_buttons = []
        if hints:
            label = QLabel(tr("제안 (누르면 더함):"))
            label.setObjectName("muted")
            self.hint_row.addWidget(label)
            for word in hints:
                b = QPushButton(word)
                b.setObjectName("chip")
                b.clicked.connect(lambda _=False, word=word, b=b: (self.add_word(word), b.setEnabled(False)))
                self.hint_row.addWidget(b)
                self.hint_buttons.append(b)
            self.hint_row.addStretch()
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.button(QDialogButtonBox.Ok).setText(tr("확인"))
        box.button(QDialogButtonBox.Cancel).setText(tr("취소"))
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addWidget(head)
        lay.addWidget(QLabel(tr("키워드") if one else tr("더할 키워드")))
        lay.addWidget(self.words)
        lay.addLayout(self.hint_row)
        lay.addWidget(used)
        if one:
            lay.addWidget(QLabel(tr("메모  (언제 쓰는 장표인지, 기준 날짜, 고칠 때 주의할 점 등. 검색에 걸립니다)")))
            lay.addWidget(self.memo)
        else:
            lay.addStretch()
        lay.addWidget(box)

    def add_word(self, word):
        have = [k.strip() for k in self.words.text().replace("，", ",").split(",") if k.strip()]
        if word not in have:
            self.words.setText(", ".join(have + [word]))

    def values(self):
        """(키워드 목록, 메모 또는 None)"""
        words = list(dict.fromkeys(k.strip() for k in self.words.text().replace("，", ",").split(",") if k.strip()))
        return words, self.memo.toPlainText() if self.memo is not None else None


class MergeDialog(QDialog):
    """따로 등록된 슬라이드들을 한 계보로 합치기 전에, 남길 ID 와 Rev 의 순서를 정한다."""

    def __init__(self, main, ids):
        super().__init__(main)
        self.main, self.ids = main, ids
        self.setWindowTitle(tr("슬라이드 합치기"))
        self.resize(860, 640)
        rows = sy.merge_order(main.db, ids)
        self.current = {(r["sid"], r["rev"]) for r in rows if r["current"]}
        intro = QLabel(tr("고른 슬라이드들을 한 슬라이드의 Rev 들로 합칩니다. 아래 목록의 순서대로 Rev 1, 2, … 가 되고 맨 아래가 최신입니다.\n"
                       "처음 나온 날짜순으로 놓았습니다. 순서가 다르면 끌어서 옮기거나 [위로]·[아래로]로 고쳐 주세요."))
        intro.setWordWrap(True)
        self.target = QComboBox()
        for sid in sorted(ids, key=lambda s: (main.slides[s]["prefix"], main.slides[s]["seq"])):
            self.target.addItem(f"{sid}  ·  {main.slides[sid]['title'][:40]}", sid)
        self.target.setCurrentIndex(self.target.findData(rows[0]["sid"]))   # 가장 먼저 나온 쪽의 ID 를 남기는 것을 기본으로
        self.target.currentIndexChanged.connect(self.refresh)
        top = QHBoxLayout()
        top.addWidget(QLabel(tr("남길 ID")))
        top.addWidget(self.target, 1)
        top.addWidget(QLabel(tr("나머지 ID 는 없어지고, 그 번호는 다시 쓰지 않습니다")))
        self.list = QListWidget()
        self.list.setIconSize(QSize(192, 108))
        self.list.setDragDropMode(QAbstractItemView.InternalMove)
        self.list.setDefaultDropAction(Qt.MoveAction)
        self.list.model().rowsMoved.connect(lambda *_: self.refresh())
        for r in rows:
            image = main.lib / "thumbs" / f"{r['sid']}.png" if r["current"] else sy.rev_thumb(main.lib, r["sid"], r["rev"])
            item = QListWidgetItem(QIcon(QPixmap(str(image))) if image.exists() else QIcon(), "")
            item.setData(SID, [r["sid"], r["rev"]])
            item.setSizeHint(QSize(0, 118))   # 그림이 없는 줄도 같은 높이로
            item.setData(SID + 1, f"{r['sid']} r{r['rev']}" + (tr("  (그 슬라이드의 최신)") if r["current"] else "") + tr("   ·   처음 나온 날 {0}\n{1}").format(r['first_seen'] or '?', sdb.short(main.cfg, r['deck']) or '') + (f"  #{r['index']}" if r["index"] else "")
                         + ("" if r["file"] else tr("   ·   이 Rev 의 파일은 보관되어 있지 않음")))
            self.list.addItem(item)
        moves = QVBoxLayout()
        for text, step in ((tr("▲ 위로"), -1), (tr("▼ 아래로"), 1)):
            b = QPushButton(text)
            b.clicked.connect(lambda _=False, s=step: self.move(s))
            moves.addWidget(b)
        moves.addStretch()
        mid = QHBoxLayout()
        mid.addWidget(self.list, 1)
        mid.addLayout(moves)
        self.note = QLabel()
        self.note.setWordWrap(True)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.ok = box.button(QDialogButtonBox.Ok)
        self.ok.setText(tr("합치기"))
        box.button(QDialogButtonBox.Cancel).setText(tr("취소"))
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addWidget(intro)
        lay.addLayout(top)
        lay.addLayout(mid, 1)
        lay.addWidget(self.note)
        lay.addWidget(box)
        self.refresh()

    def order(self):
        return [tuple(self.list.item(i).data(SID)) for i in range(self.list.count())]

    def choice(self):
        """(남길 ID, [(ID, Rev), …] 오래된 것부터)"""
        return self.target.currentData(), self.order()

    def move(self, step):
        r = self.list.currentRow()
        if r < 0 or not 0 <= r + step < self.list.count():
            return
        self.list.insertItem(r + step, self.list.takeItem(r))
        self.list.setCurrentRow(r + step)
        self.refresh()

    def refresh(self):
        target, order = self.choice()
        for n, key in enumerate(order, start=1):
            item = self.list.item(n - 1)
            item.setText(f"Rev {n}" + (tr("  = 최신") if n == len(order) else "") + f"   ←   {item.data(SID + 1)}")
        notes = []
        ok = order[-1] in self.current
        if not ok:
            notes.append(tr("※ 맨 아래(최신)에는 지금 어느 한 슬라이드의 최신인 Rev 를 두어야 합니다."))
        marks = ",".join("?" * len(self.ids))
        both = [sdb.short(self.main.cfg, d) for (d,) in self.main.db.execute(
            f"SELECT deck_path FROM usages WHERE slide_id IN ({marks}) GROUP BY deck_path HAVING COUNT(DISTINCT slide_id) > 1", self.ids)]
        if both:
            notes.append(tr("※ 고른 슬라이드가 한 덱에 함께 들어 있는 경우가 있습니다 ({0}개 덱: {1}{2}).\n   서로 다른 장표일 수 있으니 확인해 주세요. 합치면 그 덱에는 같은 슬라이드의 다른 Rev 가 여러 장 있는 것으로 나옵니다.").format(len(both), ', '.join(both[:3]), ' …' if len(both) > 3 else ''))
        gone = [sid for sid in self.ids if sid != target]
        notes.append(tr("합친 뒤:  {target} 이 Rev 1 ~ {0} 을 갖고, {1} 은(는) 없어집니다. 덱 파일은 건드리지 않습니다. 잘못 합쳤으면 개정 이력에서 Rev 를 골라 [새 ID 로 분리]할 수 있습니다.").format(len(order), ', '.join(gone), target=target))
        self.note.setText("\n".join(notes))
        self.ok.setEnabled(ok)


class ProgressDialog(QDialog):
    """진행 막대. [중단]을 누르면 지금 하던 슬라이드까지만 하고 멈춘다 (창은 끝날 때까지 떠 있다)."""

    def __init__(self, parent, title, total):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setModal(True)
        self.setMinimumWidth(620)
        self.stop, self.finished_ = False, False
        self.label = QLabel(tr("준비 중…  (전체 {total}개, 예상 약 {0}분)").format(max(1, round(total / sy.SLIDES_PER_MINUTE)), total=total))
        self.detail = QLabel(tr("PowerPoint 를 구동하고 있습니다. 진행하는 동안 PowerPoint 를 사용하지 말아 주세요."))
        self.detail.setObjectName("muted")
        self.bar = QProgressBar()
        self.bar.setRange(0, max(total, 1))
        self.button = QPushButton(tr("중단"))
        self.button.clicked.connect(self.request_stop)
        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(self.button)
        lay = QVBoxLayout(self)
        lay.addWidget(self.label)
        lay.addWidget(self.bar)
        lay.addWidget(self.detail)
        lay.addLayout(row)

    def update(self, done, total, text, elapsed):
        self.bar.setRange(0, max(total, done, 1))
        self.bar.setValue(done)
        remain = (total - done) * (elapsed / done if done >= 3 else 60 / sy.SLIDES_PER_MINUTE)
        left = tr("곧 끝납니다") if remain < 45 else tr("남은 시간 약 {0}분").format(round(remain / 60))
        self.label.setText(f"{done} / {total}   ·   {left}" + (tr("   ·   멈추는 중…") if self.stop else ""))
        self.detail.setText(text)

    def request_stop(self):
        self.stop = True
        self.button.setEnabled(False)
        self.button.setText(tr("멈추는 중…"))
        self.detail.setText(tr("지금 하던 슬라이드까지만 하고 멈춥니다. 나머지는 다음 스캔에서 이어서 합니다."))

    def finish(self):
        self.finished_ = True
        self.accept()

    def reject(self):      # 창 닫기(X, Esc)는 중단 요청으로 받는다
        if self.finished_:
            super().reject()
        else:
            self.request_stop()


class SkippedDialog(QDialog):
    """마지막 확인에서 읽지 못한 파일. OneDrive 에만 있는 PPT(☁)는 골라서 이 PC 로 받는다 ('이 장치에 항상 유지')."""

    def __init__(self, main):
        super().__init__(main)
        self.main = main
        self.setWindowTitle(tr("건너뛴 파일"))
        self.resize(840, 520)
        lay = QVBoxLayout(self)
        info = QLabel(tr("☁ = OneDrive 에만 있고 이 PC 에는 내용이 없는 PPT 입니다. 읽으려면 내려받아야 해서, 몰래 받지 않고 건너뛰었습니다.\n"
                      "골라서 [이 PC 로 받기]를 누르면 그 PPT 만 '이 장치에 항상 유지'로 바꿉니다 (폴더 안의 다른 파일은 받지 않습니다). "
                      "OneDrive 가 다 받으면 자동으로 읽습니다."))
        info.setWordWrap(True)
        lay.addWidget(info)
        self.list = QListWidget()
        self.list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        p = main.plan or {"skipped_files": [], "skipped_open": []}
        cloud = sorted((e for e in p["skipped_files"] if e[1] == sy.ONLINE), key=lambda e: e[0])
        for short, _, path in cloud:
            waiting = path in main.cloud_wait
            item = QListWidgetItem(f"☁  {short}   ({human_size(main.cloud.get(path, 0))})" + (tr("   — 받는 중") if waiting else ""))
            item.setData(SID, path)
            item.setData(SID + 1, main.cloud.get(path, 0))
            if waiting:
                item.setFlags(Qt.ItemIsEnabled)   # 이미 받는 중인 것은 고를 수 없다
            self.list.addItem(item)
        others = [(e[0], e[1]) for e in p["skipped_files"] if e[1] != sy.ONLINE] + \
                 [(sdb.short(main.cfg, d), tr("다른 곳에서 열려 있음 (또는 PowerPoint 가 응답하지 않음)")) for d in p["skipped_open"]]
        for short, why in others:
            item = QListWidgetItem(f"     {short}:  {why}")
            item.setFlags(Qt.ItemIsEnabled)   # 받을 수 있는 것이 아니므로 고르지 않는다
            item.setForeground(QColor(C["muted"]))
            self.list.addItem(item)
        lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        b_all = QPushButton(tr("☁ 모두 고르기"))
        b_all.clicked.connect(self.pick_all)
        self.b_get = QPushButton(tr("이 PC 로 받기"))
        self.b_get.setObjectName("primary")
        self.b_get.clicked.connect(self.download)
        self.picked_label = QLabel()
        self.picked_label.setObjectName("muted")
        b_close = QPushButton(tr("닫기"))
        b_close.clicked.connect(self.accept)
        for w in (b_all, self.b_get, self.picked_label):
            row.addWidget(w)
        row.addStretch()
        row.addWidget(b_close)
        lay.addLayout(row)
        b_all.setVisible(bool(cloud))
        self.b_get.setVisible(bool(cloud))
        self.list.itemSelectionChanged.connect(self.show_picked)
        self.pick_all()

    def picked(self):
        return [i.data(SID) for i in self.list.selectedItems() if i.data(SID)]

    def pick_all(self):
        for i in range(self.list.count()):
            item = self.list.item(i)
            item.setSelected(bool(item.data(SID)) and bool(item.flags() & Qt.ItemIsSelectable))
        self.show_picked()

    def show_picked(self):
        items = [i for i in self.list.selectedItems() if i.data(SID)]
        self.picked_label.setText(tr("고른 {0}개 · {1}").format(len(items), human_size(sum(i.data(SID + 1) or 0 for i in items))) if items else "")
        self.b_get.setEnabled(bool(items))

    def download(self):
        paths = self.picked()
        if paths:
            self.accept()
            self.main.ask_download(paths)


class RemovedDialog(QDialog):
    """제외한 슬라이드 목록. 골라서 되살리거나, 완전히 삭제해 용량을 비운다."""

    def __init__(self, main):
        super().__init__(main)
        self.main, self.restored = main, []
        self.setWindowTitle(tr("제외한 슬라이드"))
        self.resize(760, 560)
        lay = QVBoxLayout(self)
        self.info = QLabel()
        self.info.setObjectName("muted")
        self.info.setWordWrap(True)
        self.list = QListWidget()
        self.list.setIconSize(QSize(128, 72))
        self.list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list.itemSelectionChanged.connect(self.show_picked)
        self.order = QComboBox()
        self.order.addItems([tr("최근에 뺀 순"), tr("용량 큰 순")])
        self.order.currentIndexChanged.connect(self.fill)
        self.picked_label = QLabel()
        self.picked_label.setObjectName("muted")
        b_purge = QPushButton(tr("완전히 삭제"))
        b_purge.clicked.connect(self.purge)
        b_restore = QPushButton(tr("되살리기"))
        b_restore.setObjectName("primary")
        b_restore.clicked.connect(self.restore)
        b_close = QPushButton(tr("닫기"))
        b_close.clicked.connect(self.accept)
        top = QHBoxLayout()
        top.addWidget(self.info, 1)
        top.addWidget(self.order)
        row = QHBoxLayout()
        row.addWidget(b_purge)
        row.addWidget(self.picked_label)
        row.addStretch()
        row.addWidget(b_restore)
        row.addWidget(b_close)
        lay.addLayout(top)
        lay.addWidget(self.list)
        lay.addLayout(row)
        self.fill()

    @staticmethod
    def kept_size(folder, sid):
        """보관 폴더에서 이 슬라이드가 차지하는 바이트 (현재본, 이전 Rev, 썸네일). 완전히 삭제하면 비는 크기다."""
        return sum(f.stat().st_size for f in folder.iterdir()
                   if f.name in (f"{sid}.pptx", f"{sid}.png") or re.fullmatch(re.escape(sid) + r"_r\d+\.pptx", f.name))

    def fill(self):
        self.list.clear()
        # 완전히 삭제한 것은 보관 파일이 없으므로 목록에 나오지 않는다
        rows = [(*r, self.kept_size(r[3], r[0])) for r in slidelib.removed_list(self.main.db, self.main.lib) if r[3]]
        if self.order.currentIndex() == 1:
            rows.sort(key=lambda r: r[5], reverse=True)
        for sid, title, at, folder, reason, size in rows:
            thumb = folder / f"{sid}.png"
            how = {"folder": tr("폴더를 뺄 때 자동 제외"), "duplicate": tr("중복 정리 (같은 내용이 다른 ID 로 있음)"),
                   "unused": tr("쓰는 덱이 없어 자동 정리")}.get(reason, tr("직접 제외"))
            item = QListWidgetItem(QIcon(QPixmap(str(thumb))) if thumb.exists() else QIcon(),
                                   f"{sid}   {human_size(size)}\n{shown_title(title)}\n{at}  ·  {how}")
            item.setData(SID, sid)
            item.setData(SID + 1, size)
            self.list.addItem(item)
        self.show_picked()
        mb = slidelib.library_size(self.main.lib)["제외"]
        self.info.setText(tr("제외한 슬라이드 {0}건, 보관 용량 {mb:.0f}MB.  [되살리기] = 라이브러리로 되돌리고 사용처를 다시 스캔.  [완전히 삭제] = 보관 파일을 지워 용량을 비움.  Ctrl·Shift 로 여러 장 선택.  뺐던 스캔 폴더를 다시 넣으면 그 안의 슬라이드를 복구할지 묻습니다").format(len(rows), mb=mb)
                          if rows else tr("제외한 슬라이드가 없습니다."))

    def selected(self):
        return [item.data(SID) for item in self.list.selectedItems()]

    def show_picked(self):
        items = self.list.selectedItems()
        self.picked_label.setText(tr("고른 {0}건 · {1}").format(len(items), human_size(sum(i.data(SID + 1) or 0 for i in items))) if items else "")

    def restore(self):
        ids = self.selected()
        if not ids:
            return
        m = self.main
        self.setEnabled(False)
        QApplication.processEvents()
        try:
            before = {r[0] for r in m.db.execute("SELECT slide_id FROM slides")}
            text = captured(slidelib.restore, m.cfg, m.db, m.lib, ids, True)
            done = [sid for sid in ids if sid not in before and m.db.execute("SELECT 1 FROM slides WHERE slide_id = ?", (sid,)).fetchone()]
        finally:
            self.setEnabled(True)
        self.restored += done
        self.fill()
        if len(done) != len(ids):
            QMessageBox.warning(self, tr("되살리기"), text.strip())

    def purge(self):
        ids = self.selected()
        if not ids:
            return
        if QMessageBox.warning(self, tr("완전히 삭제"), tr("{0}장의 보관 파일을 완전히 지웁니다. 되살릴 수 없습니다.\n이 내용은 앞으로 스캔해도 다시 등록되지 않습니다.\n\n계속할까요?").format(len(ids)),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        freed = slidelib.purge(self.main.db, self.main.lib, ids)
        self.fill()
        self.main.statusBar().showMessage(tr("완전히 삭제: {0}장, {1:.0f}MB 비움").format(len(ids), freed / 1e6), 8000)


class FolderTree(QWidget):
    """스캔 폴더(발표자료를 찾을 곳)와, 그 안에서 덱을 고쳐도 되는 폴더(교체 대상)를 체크 상자가 달린 트리 하나로 정한다.
    설정 창과 첫 실행 마법사가 같이 쓴다.

    체크한 폴더와 그 아래(앞으로 생길 폴더 포함)의 덱은 프로그램이 태그를 적고 구버전을 바꿀 수 있다. 체크하지 않은 곳은 읽기만 한다.
    상위 폴더를 체크하면 하위 폴더는 회색 체크로 함께 대상이 되고, 상위를 다시 풀면 하위 폴더는 원래 체크 상태로 돌아간다.
    하위 폴더 하나만 빼는 기능은 두지 않는다 (사용자 결정).
    """
    changed = Signal()

    def __init__(self, scan, update, library=""):
        super().__init__()
        self.scan = [str(Path(f)) for f in scan]
        self.checked = {Path(u) for u in update}   # 직접 체크한 폴더. 상위 폴더를 체크해도 남겨 두었다가, 상위를 풀면 되살린다
        self.library = library                     # 라이브러리 폴더. 스캔 폴더와 겹치면 라이브러리의 1장짜리 파일을 덱으로 읽게 된다
        self.items, self.counts = {}, {}           # 폴더 → 트리의 줄, 폴더 → 그 안(하위 포함)의 PPT 수
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.tree = QTreeWidget()
        # 앱 스타일시트가 걸리면 Windows 11 스타일은 '체크됨' 상자를 그리지 않는다. 이 트리만 예전 Windows 스타일로 그린다
        self.tree_style = QStyleFactory.create("windowsvista") or QStyleFactory.create("Fusion")   # 참조를 쥐고 있어야 한다
        self.tree.setStyle(self.tree_style)
        self.tree.setTextElideMode(Qt.ElideMiddle)   # 긴 경로는 가운데를 줄여 끝의 폴더 이름이 보이게
        self.tree.setHeaderLabels([tr("폴더"), tr("덱")])
        self.tree.header().setStretchLastSection(False)
        self.tree.header().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tree.setColumnWidth(1, 56)
        self.tree.itemChanged.connect(self.toggled)
        self.tree.currentItemChanged.connect(lambda item, _: self.b_del.setEnabled(item is not None and item.parent() is None))
        lay.addWidget(self.tree, 1)
        row = QHBoxLayout()
        b_add, self.b_del = QPushButton(tr("스캔 폴더 추가…")), QPushButton(tr("스캔 폴더 빼기"))
        b_add.clicked.connect(self.add_scan)
        self.b_del.clicked.connect(self.remove_scan)
        self.b_del.setToolTip(tr("트리에서 맨 위의 스캔 폴더를 고른 뒤 누릅니다"))
        self.summary = QLabel()
        self.summary.setObjectName("muted")
        row.addWidget(b_add)
        row.addWidget(self.b_del)
        row.addStretch()
        row.addWidget(self.summary)
        lay.addLayout(row)
        self.fill()

    @staticmethod
    def pptx_counts(top):
        """폴더 → 그 안(하위 폴더 포함)의 PPT 수. PPT 가 든 폴더만 나온다. 파일은 열지 않고 이름만 본다."""
        counts = collections.Counter()
        for folder, _, files in os.walk(top):
            n = sum(f.lower().endswith(".pptx") and not f.startswith("~$") for f in files)
            if not n:
                continue
            p = Path(folder)
            while True:   # 위쪽 폴더들에도 더한다
                counts[p] += n
                if p == top or p == p.parent:
                    break
                p = p.parent
        return counts

    def fill(self):
        self.tree.blockSignals(True)
        self.tree.clear()
        self.items, self.counts = {}, {}
        for top in map(Path, self.scan):
            counts = self.pptx_counts(top) if top.is_dir() else collections.Counter()
            self.counts.update(counts)

            def item_for(p):
                if p not in self.items:
                    n = counts.get(p, 0)
                    it = QTreeWidgetItem([str(p) if p == top else p.name, str(n) if n else ""])
                    it.setData(0, SID, str(p))
                    it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                    it.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                    if p == top:
                        self.tree.addTopLevelItem(it)
                        if not top.is_dir():
                            it.setText(0, tr("{top}  (찾을 수 없음)").format(top=top))
                    else:
                        item_for(p.parent).addChild(it)
                    self.items[p] = it
                return self.items[p]

            item_for(top)
            kept = {c for c in self.checked if c.is_relative_to(top) and c.is_dir()}   # PPT 가 없어도 체크해 둔 폴더는 보여 준다
            for p in sorted(set(counts) | kept, key=lambda p: [s.lower() for s in p.parts]):
                item_for(p)
        self.refresh()
        for p, it in self.items.items():   # 스캔 폴더와, 체크한 폴더가 보이도록 펼친다
            if it.parent() is None or any(c != p and c.is_relative_to(p) for c in self.checked):
                it.setExpanded(True)
        self.tree.blockSignals(False)
        self.b_del.setEnabled(False)

    def refresh(self):
        """체크 상태를 다시 그린다. 상위 폴더가 체크되어 있으면 회색 체크(함께 대상)로 두고 누를 수 없게 한다."""
        blocked = self.tree.blockSignals(True)
        for p, it in self.items.items():
            owner = next((c for c in self.checked if c != p and p.is_relative_to(c)), None)
            it.setCheckState(0, Qt.Checked if owner is not None or p in self.checked else Qt.Unchecked)
            it.setDisabled(owner is not None)
            it.setToolTip(0, str(p) + (tr("\n상위 폴더 '{0}' 를 체크해서 함께 대상입니다").format(owner.name) if owner is not None else ""))
        self.tree.blockSignals(blocked)
        _, update = self.values()
        total = sum(self.counts.get(Path(s), 0) for s in self.scan)
        self.summary.setText(tr("고쳐도 되는 덱 {0}개 / 전체 {total}개").format(sum(self.counts.get(Path(u), 0) for u in update), total=total))
        self.changed.emit()

    def toggled(self, item, column):
        if column == 0:
            p = Path(item.data(0, SID))
            (self.checked.add if item.checkState(0) == Qt.Checked else self.checked.discard)(p)
            self.refresh()

    def add_scan(self):
        path = QFileDialog.getExistingDirectory(self, tr("스캔 폴더 선택"), self.scan[-1] if self.scan else "")
        if not path:
            return
        p = Path(path)
        if self.library and (p.is_relative_to(self.library) or Path(self.library).is_relative_to(p)):
            return QMessageBox.warning(self, tr("스캔 폴더"), tr("라이브러리 폴더와 겹칩니다:\n{0}\n\n라이브러리의 1장짜리 원본 파일을 발표자료로 읽게 되므로, 라이브러리는 발표자료 폴더 밖에 둡니다.").format(self.library))
        inside = next((s for s in self.scan if p.is_relative_to(s)), None)
        if inside:
            return QMessageBox.information(self, tr("스캔 폴더"), tr("이미 스캔 폴더 안에 있는 폴더입니다:\n{inside}\n\n그 안의 폴더는 트리에서 체크만 하면 교체 대상이 됩니다.").format(inside=inside))
        self.scan = [s for s in self.scan if not Path(s).is_relative_to(p)] + [str(p)]   # 이 폴더 안에 든 스캔 폴더는 이것으로 합친다
        self.fill()

    def remove_scan(self):
        it = self.tree.currentItem()
        if it is None or it.parent() is not None:
            return
        p = Path(it.data(0, SID))
        self.scan = [s for s in self.scan if Path(s) != p]
        self.checked = {c for c in self.checked if not c.is_relative_to(p)}
        self.fill()

    def values(self):
        """(스캔 폴더, 교체 대상 폴더). 교체 대상은 체크한 폴더 중 다른 체크한 폴더 안에 들지 않은 것만 적는다."""
        return list(self.scan), sdb.minimal_folders(sorted(str(c) for c in self.checked if c in self.items))


class RulesEditor(QWidget):
    """업무 규칙: 새로 등록하는 슬라이드의 분류, 등록하지 않는 장(표지·목차), 덱의 날짜. 설정 창과 첫 실행 마법사가 같이 쓴다.

    값은 설정 파일의 category_rules, cover_chars, toc_titles, folder_date 에 들어가고, 스캔 엔진이 sy.Rules 로 읽는다.
    슬라이드 ID 는 사용자가 정하지 않는다 (프로그램이 S-0001 처럼 매긴다).
    """

    def __init__(self, cfg):
        super().__init__()
        cfg = sdb.with_defaults(dict(cfg))
        self.id_example = cfg["id_format"].format(prefix=cfg["id_prefix"], seq=1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        guide = QLabel(tr("새로 등록하는 슬라이드의 분류(왼쪽 트리의 '분류')를 정하는 규칙입니다. 위의 줄부터 봅니다.\n"
                       "· 간지 제목: 덱 안의 간지 제목이 이것이면, 그 뒤의 슬라이드는 이 분류\n"
                       "· 폴더·파일 이름의 낱말: 간지가 없으면, 덱이 든 폴더나 파일 이름에 이 낱말이 들어 있을 때 이 분류\n"
                       "여러 개는 쉼표로 구분합니다. 규칙을 바꿔도 이미 등록된 슬라이드의 분류는 그대로이고, 새로 등록되는 것부터 적용됩니다. "
                       "이미 있는 분류는 [분류 바꾸기]와 트리의 분류 이름 바꾸기로 정리합니다."))
        guide.setWordWrap(True)
        lay.addWidget(guide)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels([tr("분류"), tr("간지 제목"), tr("폴더·파일 이름의 낱말")])
        self.table.verticalHeader().setVisible(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setColumnWidth(0, 130)
        for c in (1, 2):
            self.table.horizontalHeader().setSectionResizeMode(c, QHeaderView.Stretch)
        for p in cfg["category_rules"].get("rules", []):
            self.add_row(p["category"], ", ".join(p.get("dividers", [])), ", ".join(p.get("words", [])))
        self.table.itemChanged.connect(self.edited)
        lay.addWidget(self.table, 1)
        row = QHBoxLayout()
        for text, fn in ((tr("추가"), self.add_new), (tr("빼기"), self.remove), (tr("위로"), lambda: self.move(-1)), (tr("아래로"), lambda: self.move(1))):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch()
        row.addWidget(QLabel(tr("어디에도 맞지 않으면")))
        self.default = QLineEdit(cfg["category_rules"].get("default") or "공통")
        self.default.setFixedWidth(110)
        self.default.textChanged.connect(self.show_example)
        row.addWidget(self.default)
        lay.addLayout(row)
        self.example = QLabel()
        self.example.setObjectName("muted")
        lay.addWidget(self.example)
        form = QFormLayout()
        self.cover = QSpinBox()
        self.cover.setRange(0, 2000)
        self.cover.setSuffix(tr(" 자"))
        self.cover.setValue(int(cfg["cover_chars"]))
        form.addRow(tr("표지로 볼 첫 장: 글자 수가 이보다 적으면"), self.cover)
        self.toc = QLineEdit(", ".join(cfg["toc_titles"]))
        form.addRow(tr("목차로 볼 제목 (쉼표로 구분)"), self.toc)
        self.folder_date = QCheckBox(tr("폴더 이름 앞의 YY_MMDD (예: 26_0921 회의)를 덱의 날짜로 씁니다. 없으면 파일 수정일을 씁니다"))
        self.folder_date.setChecked(bool(cfg["folder_date"]))
        form.addRow(tr("덱의 날짜"), self.folder_date)
        self.skip_media = QCheckBox(tr("동영상·오디오가 든 장은 등록하지 않습니다 (크고, 고쳐 쓰는 일이 거의 없습니다)"))
        self.skip_media.setChecked(bool(cfg["skip_media"]))
        self.skip_media.setToolTip(tr("덱 보기에는 회색 칸 '동영상'으로 보이고, 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로]로 덱 파일에서 바로 복사합니다.\n"
                                   "이미 등록된 동영상 슬라이드는 '할 일' 줄의 안내로 한 번에 뺄 수 있습니다."))
        form.addRow(tr("동영상·오디오"), self.skip_media)
        self.max_mb = QSpinBox()
        self.max_mb.setRange(0, 5000)
        self.max_mb.setSuffix(" MB")
        self.max_mb.setSpecialValueText(tr("제한 없음"))
        self.max_mb.setValue(int(cfg["max_slide_mb"] or 0))
        self.max_mb.setToolTip(tr("한 장(슬라이드 + 그 장의 그림·미디어)이 이보다 크면 등록하지 않습니다. 고해상도 사진이 많이 든 장을 거를 때 씁니다."))
        form.addRow(tr("한 장의 크기가 이보다 크면 등록하지 않음"), self.max_mb)
        self.copies_new = QCheckBox(tr("덱 안에서 복제해 고친 장은 별개의 새 슬라이드로 등록합니다 (원본의 새 Rev·충돌로 보지 않음)"))
        self.copies_new.setChecked(bool(cfg["copies_as_new"]))
        self.copies_new.setToolTip(tr("PowerPoint 에서 슬라이드를 복제하면 숨은 태그(ID·Rev)도 복제됩니다. 한 덱에 같은 ID 의 장이 여럿이면\n"
                                   "먼저 만들어진 장을 원본으로 보고(고쳤으면 새 Rev), 나머지 가운데 내용이 달라진 장은 새 ID 로 등록합니다.\n"
                                   "끄면 전처럼 태그를 믿습니다 (복제본이 원본의 새 Rev 가 되거나 충돌로 나옵니다)."))
        form.addRow(tr("복제한 장"), self.copies_new)
        lay.addLayout(form)
        note = QLabel(tr("표지·목차·간지·빈 슬라이드는 덱마다 고쳐 쓰는 것이라 등록하지 않습니다. "
                      "덱의 날짜는 Rev 의 순서와 '최근에 쓴 순' 정렬, 라이브러리 보관 기한(마지막으로 쓰인 날)에 씁니다."))
        note.setObjectName("muted")
        note.setWordWrap(True)
        lay.addWidget(note)
        self.show_example()

    def add_row(self, name="", dividers="", words=""):
        r = self.table.rowCount()
        self.table.blockSignals(True)
        self.table.insertRow(r)
        for c, v in enumerate((name, dividers, words)):
            self.table.setItem(r, c, QTableWidgetItem(v))
        self.table.blockSignals(False)
        return r

    def add_new(self):
        r = self.add_row()
        self.table.setCurrentCell(r, 0)
        self.table.editItem(self.table.item(r, 0))

    def remove(self):
        if self.table.currentRow() >= 0:
            self.table.removeRow(self.table.currentRow())
            self.show_example()

    def move(self, step):
        r = self.table.currentRow()
        if r < 0 or not 0 <= r + step < self.table.rowCount():
            return
        self.table.blockSignals(True)
        for c in range(3):
            a, b = self.table.takeItem(r, c), self.table.takeItem(r + step, c)
            self.table.setItem(r, c, b)
            self.table.setItem(r + step, c, a)
        self.table.blockSignals(False)
        self.table.setCurrentCell(r + step, 0)

    def cell(self, r, c):
        return self.table.item(r, c).text().strip() if self.table.item(r, c) else ""

    def edited(self, item):
        """분류를 새로 적었는데 간지 제목·낱말이 비어 있으면, 분류 이름을 그대로 채워 둔다 (가장 흔한 경우)."""
        r = item.row()
        if item.column() == 0 and self.cell(r, 0) and not self.cell(r, 1) and not self.cell(r, 2):
            self.table.blockSignals(True)
            self.table.item(r, 1).setText(self.cell(r, 0))
            self.table.item(r, 2).setText(self.cell(r, 0))
            self.table.blockSignals(False)
        self.show_example()

    def show_example(self):
        names = [self.cell(r, 0) for r in range(self.table.rowCount()) if self.cell(r, 0)]
        self.example.setText(tr("분류 {0}개 + 어디에도 맞지 않으면 '{1}'   ·   슬라이드 ID 는 프로그램이 {2} 처럼 자동으로 붙입니다").format(len(names), self.default.text().strip() or '?', self.id_example))

    def values(self):
        def split(text):
            return [w.strip() for w in text.split(",") if w.strip()]

        rules = [{"category": self.cell(r, 0), "dividers": split(self.cell(r, 1)), "words": split(self.cell(r, 2))}
                 for r in range(self.table.rowCount()) if self.cell(r, 0)]
        return {"category_rules": {"default": self.default.text().strip(), "rules": rules},
                "cover_chars": self.cover.value(), "toc_titles": split(self.toc.text()), "folder_date": self.folder_date.isChecked(),
                "skip_media": self.skip_media.isChecked(), "max_slide_mb": self.max_mb.value(), "copies_as_new": self.copies_new.isChecked()}

    def problem(self):
        """저장할 수 없는 값이면 그 까닭, 괜찮으면 빈 문자열."""
        if not self.values()["category_rules"]["default"]:
            return tr("어디에도 맞지 않을 때의 분류를 적어 주세요.")
        return ""


class SettingsDialog(QDialog):
    """설정: 폴더(스캔 폴더와 교체 대상)와 업무 규칙(분류, 등록하지 않는 장, 덱의 날짜).
    [옮기기…]를 누르면 MOVE 로 닫히고, 본 창이 라이브러리 폴더를 옮긴다 (대장을 닫아야 하므로 이 창 밖에서 한다)."""
    MOVE = 2

    def __init__(self, parent, cfg):
        super().__init__(parent)
        self.setWindowTitle(tr("설정"))
        self.resize(780, 680)
        lay = QVBoxLayout(self)
        row = QHBoxLayout()
        lib = QLabel(tr("라이브러리 폴더:  {0}").format(cfg['library_root']))
        lib.setObjectName("muted")
        b_move = QPushButton(tr("옮기기…"))
        b_move.setToolTip(tr("라이브러리 폴더(원본·썸네일·대장·백업·제외 보관)를 통째로 다른 곳으로 옮깁니다.\n"
                          "이 창에서 바꾼 다른 설정은 저장하지 않고 닫습니다."))
        b_move.clicked.connect(lambda: self.done(self.MOVE))
        row.addWidget(lib, 1)
        row.addWidget(b_move)
        lay.addLayout(row)
        self.tabs = QTabWidget()
        page = QWidget()
        pl = QVBoxLayout(page)
        guide = QLabel(FOLDER_GUIDE)
        guide.setWordWrap(True)
        pl.addWidget(guide)
        self.folders = FolderTree(cfg["scan_folders"], sdb.update_roots(cfg), cfg["library_root"])
        pl.addWidget(self.folders, 1)
        self.tabs.addTab(page, tr("폴더"))
        page = QWidget()
        self.rules = RulesEditor(cfg)
        QVBoxLayout(page).addWidget(self.rules)
        self.tabs.addTab(page, tr("분류·등록 규칙"))
        self.storage = StoragePanel(parent, cfg)
        self.tabs.addTab(self.storage, tr("용량·보관"))
        lay.addWidget(self.tabs, 1)
        note = QLabel(tr("확인을 누르면 저장하고 다시 스캔합니다. 태그를 적거나 등록할 것이 있으면 무엇을 할지 먼저 보여 줍니다."))
        note.setObjectName("muted")
        lay.addWidget(note)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.button(QDialogButtonBox.Ok).setText(tr("확인"))
        box.button(QDialogButtonBox.Cancel).setText(tr("취소"))
        box.accepted.connect(self.check)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def values(self):
        """(스캔 폴더, 교체 대상 폴더, 업무 규칙, 용량·보관)"""
        return *self.folders.values(), self.rules.values(), self.storage.values()

    def check(self):
        scan, _, _, _ = self.values()
        if not scan:
            return QMessageBox.warning(self, tr("설정"), tr("스캔 폴더를 하나 이상 지정해 주세요."))
        missing = [f for f in scan if not Path(f).is_dir()]
        if missing:
            return QMessageBox.warning(self, tr("설정"), tr("찾을 수 없는 폴더입니다:\n") + "\n".join(missing))
        problem = self.rules.problem()
        if problem:
            self.tabs.setCurrentIndex(1)
            return QMessageBox.warning(self, tr("설정"), problem)
        self.accept()


class StoragePanel(QWidget):
    """설정의 용량·보관 탭: 라이브러리 폴더의 쓰임새, 한도, 보관 기한, [지금 정리]."""

    def __init__(self, main, cfg):
        super().__init__()
        self.main = main
        lay = QVBoxLayout(self)
        guide = QLabel(tr("라이브러리 폴더에는 현재본(등록된 슬라이드 파일), 이전 Rev 파일, 썸네일, 덱 백업, 제외한 슬라이드의 보관분이 들어 있습니다.\n"
                       "전체가 한도를 넘으면 ① 보관 기한이 지난 것을 지우고(오래 안 쓴 슬라이드는 제외 보관으로) ② 그래도 넘으면 덱 백업·제외 보관을 오래된 것부터 지우고 "
                       "③ 그래도 넘으면 오래 안 쓴 슬라이드부터 ID 단위로 뺍니다 (켤 때와 스캔 뒤에 자동).\n"
                       "오래 안 쓴 슬라이드는 ID 단위(현재본·이전 Rev·썸네일 함께)로 빠지고, 뺀 슬라이드는 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 대장은 지우지 않습니다.\n"
                       "이와 따로, 어느 덱에도 들어 있지 않은 Rev 는 스캔할 때 Rev 단위로 제외 보관에 옮깁니다 (맨 아래 체크)."))
        guide.setWordWrap(True)
        lay.addWidget(guide)
        self.table = table([tr("항목"), tr("크기"), tr("파일 수"), tr("설명")], [90, 80, 60, 0])
        self.table.setMaximumHeight(210)
        lay.addWidget(self.table)
        form = QFormLayout()
        self.max_gb = QDoubleSpinBox()
        self.max_gb.setRange(0, 10000)
        self.max_gb.setDecimals(1)
        self.max_gb.setSuffix(" GB")
        self.max_gb.setSpecialValueText(tr("한도 없음"))
        self.max_gb.setValue(float(cfg.get("max_gb") or 0))
        self.max_gb.setToolTip(tr("라이브러리 폴더 전체의 한도. 넘으면 보관분을 지워 맞춥니다. 기본 10GB"))
        form.addRow(tr("라이브러리 한도"), self.max_gb)
        self.days = {}
        for key, label, tip in (("keep_unused_days", tr("라이브러리 보관 (마지막으로 쓰인 날부터)"),
                                 tr("그 ID 의 어느 Rev 든 든 덱 중 가장 최근 덱의 날짜가 '마지막으로 쓰인 날'입니다. 이 날이 지난 슬라이드는 ID 단위로 "
                                 "(현재본·이전 Rev·썸네일 함께) 제외 보관으로 옮기고, 아래 제외 보관 기한이 지나면 완전히 지웁니다.\n"
                                 "뺀 뒤의 새 덱에 그 장이 다시 나타나면 다시 등록됩니다. 기본 365일")),
                                ("keep_backup_days", tr("덱 백업 보관"), tr("교체·태그 기록 직전의 덱 사본. 그 전 상태는 OneDrive 의 버전 기록에도 남습니다. 기본 180일")),
                                ("keep_removed_days", tr("제외한 슬라이드 보관"), tr("제외한 슬라이드의 파일. 지나면 완전히 지워져 되살릴 수 없습니다 (제외한 기록은 남음). 기본 180일"))):
            box = QSpinBox()
            box.setRange(0, 3650)
            box.setSuffix(tr(" 일"))
            box.setSpecialValueText(tr("기한 없음"))
            box.setValue(int(cfg.get(key) or 0))
            box.setToolTip(tip)
            form.addRow(label, box)
            self.days[key] = box
        self.by_date = QCheckBox(tr("용량에 여유가 있어도 보관 기한이 지난 것은 지운다"))
        self.by_date.setToolTip(tr("끄면(기본) 기한은 한도를 넘었을 때 먼저 지울 기준으로만 씁니다. 켜면 한도와 상관없이 기한이 지나면 지웁니다."))
        self.by_date.setChecked(bool(cfg.get("prune_by_date")))
        form.addRow("", self.by_date)
        self.auto_drop = QCheckBox(tr("한도를 맞추기 위해 오래 안 쓴 슬라이드를 뺄 때 묻지 않는다"))
        self.auto_drop.setToolTip(tr("끄면(기본) 보관분을 다 지워도 한도를 넘을 때 '할 일' 줄에 어떤 슬라이드를 빼면 맞는지 알리고, 목록을 보고 확인한 뒤 뺍니다."))
        self.auto_drop.setChecked(bool(cfg.get("auto_drop_unused")))
        form.addRow("", self.auto_drop)
        self.tidy_revs = QCheckBox(tr("쓰는 덱이 없는 Rev 는 스캔할 때 제외 보관으로 옮긴다"))
        self.tidy_revs.setToolTip(tr("덱이 지워졌거나 덱의 장이 다른 Rev 로 바뀌어 어느 덱에도 들어 있지 않은 Rev 를 스캔할 때 자동으로 뺍니다 (기본 켬).\n"
                                  "최신 Rev 도 쓰는 덱이 없으면 빼고, 덱이 쓰는 앞 Rev 가 다시 최신이 됩니다. 스캔 확인 창에 몇 개인지 먼저 보입니다.\n"
                                  "빼지 않는 것: 어느 덱에도 없는 슬라이드의 최신 Rev(위의 라이브러리 보관 기한을 따름), 라이브러리 원본을 직접 고쳐 올린 최신 Rev,\n"
                                  "읽지 못한 덱(OneDrive 에만 있는 PPT 등)에 들어 있던 Rev.\n"
                                  "뺀 Rev 는 [제외한 슬라이드…]에서 되살릴 수 있고(별개 슬라이드로 돌아옴), 제외 보관 기한이 지나면 완전히 지워집니다."))
        self.tidy_revs.setChecked(bool(cfg.get("tidy_unused_revs", True)))
        form.addRow("", self.tidy_revs)
        lay.addLayout(form)
        row = QHBoxLayout()
        b_now = QPushButton(tr("지금 정리"))
        b_now.setToolTip(tr("위의 보관 기한으로 기한 지난 것을 지우고, 한도를 넘으면 오래된 것부터 더 지웁니다 (설정을 저장하지 않아도 됩니다). 무엇을 지울지 먼저 보여 줍니다."))
        b_now.clicked.connect(self.prune_now)
        b_open = QPushButton(tr("라이브러리 폴더 열기"))
        b_open.clicked.connect(lambda: os.startfile(main.lib))
        self.note = QLabel()
        self.note.setObjectName("muted")
        self.note.setWordWrap(True)
        row.addWidget(b_now)
        row.addWidget(b_open)
        row.addStretch()
        lay.addLayout(row)
        lay.addWidget(self.note)
        lay.addStretch()
        self.show_usage(getattr(main, "usage", None))

    DESC = {"현재본": tr("등록된 슬라이드의 최신 파일. 줄이려면 목록을 '용량 큰 순'으로 놓고 안 쓰는 것을 제외"),
            "이전 Rev": tr("최신이 아닌 Rev 의 파일 (slides\\_history)"), "썸네일": tr("목록의 그림 (다시 만들 수 있음)"),
            "덱 백업": tr("덱을 고치기 직전의 사본 (_backup)"), "제외 보관": tr("제외한 슬라이드의 파일 (_removed). [제외한 슬라이드…]에서 되살리거나 완전 삭제"),
            "대장": tr("데이터베이스·설정 (_index)")}

    def show_usage(self, usage):
        if usage is None:
            usage = slidelib.storage_usage(self.main.lib)
        self.usage = usage
        rows = [(tr(k), human_size(usage[k][0]), usage[k][1], self.DESC.get(k, "")) for k, _, _ in slidelib.STORAGE_PARTS]
        rows.append((tr("전체"), human_size(usage["전체"][0]), usage["전체"][1], ""))
        fill(self.table, rows)
        for c in range(4):
            self.table.item(len(rows) - 1, c).setFont(QFont(self.table.font().family(), -1, QFont.Bold))
        limit = self.max_gb.value()
        self.note.setText(tr("전체 {0:.2f}GB").format(usage['전체'][0] / 1e9) + (tr(" / 한도 {limit:g}GB").format(limit=limit) + (tr(" — 초과") if usage["전체"][0] > limit * 1e9 else "") if limit else ""))

    def values(self):
        return {"max_gb": self.max_gb.value(), "prune_by_date": self.by_date.isChecked(), "auto_drop_unused": self.auto_drop.isChecked(),
                "tidy_unused_revs": self.tidy_revs.isChecked(), **{k: box.value() for k, box in self.days.items()}}

    def prune_now(self):
        days = {k: box.value() for k, box in self.days.items()}
        cfg = dict(self.main.cfg, max_gb=self.max_gb.value())   # 탭에 적은 한도로 본다 (아직 저장 전이어도)
        preview = slidelib.prune_storage(cfg, self.main.db, self.main.lib, False, days, True)
        total = preview["before"] - preview["after"]
        aged = preview["by_date"]["오래 안 쓴 슬라이드"][0]
        if total <= 0 and not aged:
            return QMessageBox.information(self, tr("지금 정리"), tr("지울 보관분이 없습니다.")
                                           + (tr("\n보관분을 다 지워도 한도를 넘습니다 ({0:.2f}GB). 오래 안 쓴 슬라이드를 빼는 안내가 '할 일' 줄에 나옵니다.").format(preview['before'] / 1e9)
                                              if preview["still_over"] else ""))
        text = slidelib.prune_text(preview).replace(" / ", "\n")
        if QMessageBox.question(self, tr("지금 정리"), tr("보관분 {0} 을 지웁니다.\n{text}\n\n제외 보관은 완전히 지워져 되살릴 수 없습니다(제외한 기록은 남음). 오래 안 쓴 슬라이드는 제외 보관으로 옮깁니다. 뺀 슬라이드는 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 계속할까요?").format(human_size(total), text=text)
                                + (tr("\n\n※ 다 지워도 한도를 넘습니다. 끝난 뒤 '할 일' 줄에서 오래 안 쓴 슬라이드를 빼세요.") if preview["still_over"] else "")) != QMessageBox.Yes:
            return
        self.note.setText(tr("정리하는 중…"))
        self.main.cfg["max_gb"] = self.max_gb.value()
        self.main.housekeep(days, lambda summary, usage: self.show_usage(usage) if usage else self.note.setText(tr("정리하지 못했습니다.")))


FOLDER_GUIDE = (tr("스캔 폴더 아래의 PPT 를 모두 읽어 사용처를 찾습니다. 읽기만 합니다.\n"
                "☑ 체크한 폴더의 덱은 고쳐도 되는 곳(교체 대상)입니다. 스캔할 때 태그를 적고, [구버전 최신화]가 구버전 슬라이드를 바꿉니다. "
                "고치기 전에 백업합니다.\n"
                "상위 폴더를 체크하면 그 아래 폴더(앞으로 생길 폴더 포함)도 모두 대상입니다. PPT 가 든 폴더만 보입니다."))


class WizardPage(QWizardPage):
    """마법사의 한 쪽. 다음으로 넘어가도 되는지(complete), 넘어갈 때의 확인(validate), 들어올 때 할 일(enter)을 함수로 받는다."""

    def __init__(self, title, subtitle, complete=None, validate=None, enter=None):
        super().__init__()
        self.setTitle(title)
        self.setSubTitle(subtitle)
        self.complete_fn, self.validate_fn, self.enter_fn = complete, validate, enter
        self.lay = QVBoxLayout(self)

    def isComplete(self):
        return self.complete_fn() if self.complete_fn else True

    def validatePage(self):
        return self.validate_fn() if self.validate_fn else True

    def initializePage(self):
        if self.enter_fn:
            self.enter_fn()


class SetupWizard(QWizard):
    """첫 실행 마법사: 라이브러리 폴더 → 발표자료 폴더(스캔·교체 대상) → ID 규칙 → 안내. 마치면 설정 파일을 만든다.

    설정 파일이 없거나, 적힌 라이브러리 폴더가 없을 때 뜬다 (sdb.needs_setup). 있던 설정이 있으면 그 값에서 시작한다.
    등록은 여기서 하지 않는다. 켜진 뒤 할 일 줄의 '⟳ 스캔하면'에서 예상 시간을 보고 사용자가 시작한다.
    """

    def __init__(self):
        super().__init__()
        try:
            old = json.loads(sdb.config_path().read_text(encoding="utf-8"))
        except (OSError, ValueError):
            old = {}
        self.cfg = sdb.with_defaults(old if isinstance(old, dict) else {})
        self.setWindowTitle(tr("SlideLib 시작하기"))
        self.setWizardStyle(QWizard.ModernStyle)
        self.resize(860, 680)
        for button, text in ((QWizard.BackButton, tr("< 이전")), (QWizard.NextButton, tr("다음 >")), (QWizard.FinishButton, tr("시작")),
                             (QWizard.CancelButton, tr("취소"))):
            self.setButtonText(button, text)
        self.setOption(QWizard.HaveCustomButton1, True)   # 왼쪽 아래: 다른 언어로 바꾸는 단추 (처음 켠 사람이 메뉴를 찾기 전에 고를 수 있게)
        self.setButtonText(QWizard.CustomButton1, "English" if i18n.LANG == "ko" else "한국어")
        self.customButtonClicked.connect(self.switch_language)
        self.currentIdChanged.connect(lambda i: self.button(QWizard.CustomButton1).setVisible(i == self.pageIds()[0]))   # 뒤쪽에서 누르면 적은 것이 사라진다
        self.addPage(self.library_page())
        self.addPage(self.folder_page())
        self.addPage(self.rules_page())
        self.addPage(self.finish_page())

    def switch_language(self, _button):
        """다른 언어로 다시 띄운다. 여기까지 적은 것은 버린다 (첫 쪽에서 누르는 단추다)."""
        try:
            i18n.save_choice("en" if i18n.LANG == "ko" else "ko")
        except OSError as e:
            return QMessageBox.warning(self, "Language · 언어", f"{i18n.ui_file()}\n{e}")
        relaunch()
        self.reject()

    def library_page(self):
        page = WizardPage(tr("1 / 4  라이브러리 폴더"), tr("슬라이드마다 만드는 1장짜리 원본 파일, 썸네일, 대장(사용처 기록)을 둘 폴더입니다."),
                          complete=lambda: bool(self.lib.text().strip()), validate=self.check_library)
        info = QLabel(tr("새 빈 폴더를 권합니다. 다음 쪽에서 고를 발표자료 폴더 안에 두면 안 됩니다.\n"
                      "예전에 쓰던 라이브러리 폴더를 고르면 그 슬라이드와 기록을 그대로 이어서 씁니다."))
        info.setWordWrap(True)
        page.lay.addWidget(info)
        row = QHBoxLayout()
        self.lib = QLineEdit(self.cfg.get("library_root") or str(Path.home() / "Documents" / tr("SlideLib 라이브러리")))
        b = QPushButton(tr("찾아보기…"))
        b.clicked.connect(self.pick_library)
        row.addWidget(self.lib, 1)
        row.addWidget(b)
        page.lay.addLayout(row)
        self.lib_note = QLabel()
        self.lib_note.setObjectName("muted")
        self.lib_note.setWordWrap(True)
        page.lay.addWidget(self.lib_note)
        page.lay.addStretch()
        self.lib.textChanged.connect(page.completeChanged)
        self.lib.textChanged.connect(self.show_library)
        self.show_library()
        return page

    def pick_library(self):
        start = self.lib.text().strip()
        path = QFileDialog.getExistingDirectory(self, tr("라이브러리 폴더"), start if Path(start).is_dir() else str(Path(start).parent))
        if path:
            self.lib.setText(str(Path(path)))

    def show_library(self):
        p = Path(self.lib.text().strip())
        if not self.lib.text().strip():
            text = ""
        elif (p / "_index" / "slidelib.db").exists():
            text = tr("예전에 쓰던 라이브러리입니다. 그대로 이어서 씁니다.")
        elif p.is_dir() and any(p.iterdir()):
            text = tr("비어 있지 않은 폴더입니다. 그 안에 slides, thumbs, _index 폴더를 만들어 씁니다.")
        elif p.is_dir():
            text = tr("빈 폴더입니다.")
        else:
            text = tr("아직 없는 폴더입니다. [시작]을 누를 때 만듭니다.")
        self.lib_note.setText(text)

    def check_library(self):
        p = Path(self.lib.text().strip())
        if not p.is_absolute():
            QMessageBox.warning(self, tr("라이브러리 폴더"), tr("C:\\… 처럼 전체 경로로 적어 주세요."))
            return False
        if p.is_file() or not (p.is_dir() or p.parent.is_dir()):
            QMessageBox.warning(self, tr("라이브러리 폴더"), tr("만들 수 없는 위치입니다. 있는 폴더를 고르거나, 있는 폴더 바로 아래의 새 폴더로 적어 주세요."))
            return False
        scan = next((s for s in self.folders.scan if p.is_relative_to(s) or Path(s).is_relative_to(p)), None)
        if scan:
            QMessageBox.warning(self, tr("라이브러리 폴더"), tr("발표자료 폴더(스캔 폴더)와 겹칩니다:\n{scan}\n\n라이브러리는 발표자료 폴더 밖에 둡니다.").format(scan=scan))
            return False
        return True

    def folder_page(self):
        page = WizardPage(tr("2 / 4  발표자료 폴더"), tr("PPT 가 있는 폴더를 추가하세요. 하위 폴더까지 모두 읽습니다."),
                          complete=lambda: bool(self.folders.scan),
                          enter=lambda: setattr(self.folders, "library", str(Path(self.lib.text().strip()))))
        guide = QLabel(FOLDER_GUIDE + tr("\n지금 작업 중인 덱이 있는 폴더만 체크하고, 지난 자료는 읽기만 하도록 두는 것을 권합니다. 나중에 바꿀 수 있습니다."))
        guide.setWordWrap(True)
        page.lay.addWidget(guide)
        self.folders = FolderTree(self.cfg["scan_folders"], sdb.update_roots(self.cfg), self.cfg.get("library_root", ""))
        self.folders.changed.connect(page.completeChanged)
        page.lay.addWidget(self.folders, 1)
        return page

    def rules_page(self):
        page = WizardPage(tr("3 / 4  분류 규칙"), tr("슬라이드를 처음 등록할 때 붙일 분류를 정합니다. 기본값 그대로 두어도 되고, 나중에 [설정]에서 바꾸거나 "
                                              "슬라이드마다 [분류 바꾸기]로 고칠 수 있습니다."),
                          validate=self.check_rules)
        self.rules = RulesEditor(self.cfg)
        page.lay.addWidget(self.rules, 1)
        return page

    def check_rules(self):
        problem = self.rules.problem()
        if problem:
            QMessageBox.warning(self, tr("분류 규칙"), problem)
        return not problem

    def finish_page(self):
        page = WizardPage(tr("4 / 4  준비 끝"), tr("[시작]을 누르면 설정을 저장하고 프로그램을 켭니다."), enter=self.show_summary)
        self.summary = QLabel()
        self.summary.setWordWrap(True)
        self.summary.setTextInteractionFlags(Qt.TextSelectableByMouse)
        page.lay.addWidget(self.summary)
        page.lay.addStretch()
        return page

    def show_summary(self):
        scan, update = self.folders.values()
        rules = self.rules.values()["category_rules"]
        decks = sum(self.folders.counts.get(Path(s), 0) for s in scan)
        target = sum(self.folders.counts.get(Path(u), 0) for u in update)
        self.summary.setText(
            tr("라이브러리:  {0}\n발표자료 폴더 {1}개 (PPT {decks}개), 교체 대상 {2}곳 (덱 {target}개)\n분류:  {3}  (어디에도 맞지 않으면 {4})\n슬라이드 ID:  프로그램이 {5} 처럼 자동으로 붙입니다\n\n켜진 뒤 몇 초 안에 위쪽 '할 일' 줄에 '⟳ 스캔하면: 등록 n건 (약 n분)'이 나옵니다. 누르면 무엇을 할지 먼저 보여 주고 확인을 받습니다.\n\n등록은 PowerPoint 로 슬라이드마다 1장짜리 원본 파일을 만드는 일이라, 수백 장이면 30분 넘게 걸립니다. 그동안 PowerPoint 를 쓰지 마세요. 중간에 멈춰도 다음 스캔에서 이어서 합니다.").format(Path(self.lib.text().strip()), len(scan), len(update), ', '.join(p['category'] for p in rules['rules']) or tr('없음'), rules['default'], self.rules.id_example, decks=decks, target=target))

    def accept(self):
        scan, update = self.folders.values()
        cfg = dict(self.cfg, library_root=str(Path(self.lib.text().strip())), scan_folders=scan, update_folders=update,
                   **self.rules.values())
        try:
            sdb.init_library(cfg["library_root"])
            sdb.config_path().parent.mkdir(parents=True, exist_ok=True)
            sdb.save_config(cfg)
        except OSError as e:
            return QMessageBox.critical(self, tr("SlideLib 시작하기"), tr("설정을 저장하지 못했습니다.\n{0}\n\n{e}").format(sdb.config_path(), e=e))
        super().accept()


def use_light(app):
    """밝은 화면으로 고정한다 (저장된 화면 색 설정도 따르지 않는다). 화면 그림을 견주는 시험이 쓴다."""
    global THEME_FIXED
    THEME_FIXED = "light"
    set_theme(app, "light")


def relaunch():
    """이 프로그램을 새 프로세스로 다시 띄운다 (언어를 바꿨을 때)."""
    import subprocess
    env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")   # exe 하나로 묶은 것이 스스로를 다시 띄울 때: 풀어 둔 임시 폴더를 물려받지 않게 한다
    env.pop("SLIDELIB_LANG", None)
    args = [sys.executable] + (sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv)
    subprocess.Popen(args, env=env, close_fds=True, creationflags=getattr(subprocess, "DETACHED_PROCESS", 0))


def main():
    # 작업 표시줄에서 파이썬 아이콘으로 묶이지 않고 이 프로그램의 아이콘으로 보이게 한다
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("SlideLib.App")
    except Exception:
        pass
    app = QApplication(sys.argv)
    icon = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "SlideLib.ico"   # exe 로 묶었으면 풀린 임시 폴더에 있다
    if icon.exists():
        app.setWindowIcon(QIcon(str(icon)))   # 창 제목 표시줄, 작업 표시줄, 모든 대화 창에 쓰인다
    set_theme(app, "auto")   # 저장된 화면 색은 라이브러리의 설정에 있어 Main 이 읽어서 다시 건다
    if sdb.needs_setup() and SetupWizard().exec() != QDialog.Accepted:   # 처음 켰으면 설정부터 만든다. 취소하면 끝낸다
        return
    try:
        other = sdb.other_instance(sdb.load_config())
    except (OSError, ValueError, KeyError):
        other = None
    if other and "--screenshot" not in sys.argv:   # 같은 라이브러리를 쓰는 SlideLib 이 이미 켜져 있다
        where = tr("이 PC ({0}, {1})").format(Path(other.get('exe', '')).name, other.get('at', '')) if other.get("host") == socket.gethostname() \
            else tr("다른 PC '{0}' ({1} 에 켬. 그 뒤 꺼졌는데 잠금이 남았을 수도 있습니다)").format(other.get('host'), other.get('at', ''))
        if QMessageBox.warning(None, "SlideLib", tr("같은 라이브러리를 쓰는 SlideLib 이 이미 켜져 있습니다: {where}\n\n둘을 함께 쓰면 스캔이 두 번 실행되어, 같은 슬라이드가 서로 다른 ID 로 두 번 등록될 수 있습니다.\n먼저 켜 둔 창을 쓰는 것을 권합니다.\n\n그래도 켤까요?").format(where=where),
                               QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
    try:
        w = Main()
    except Exception:   # 명령 창 없이 띄우므로, 시작에 실패하면 이유를 창으로 보여 준다
        QMessageBox.critical(None, "SlideLib", tr("시작하지 못했습니다.\n\n") + traceback.format_exc())
        return
    if "--screenshot" in sys.argv:
        out = Path(sys.argv[sys.argv.index("--screenshot") + 1])
        out.mkdir(parents=True, exist_ok=True)
        w.show()
        w.keep_outline = False   # 그림을 뜨려고 담는 것이다. 사용자의 구성안을 바꾸지 않는다
        for sid in list(w.slides)[:3]:
            w.add_to_recipe(sid)
        for i, name in enumerate(("1_library", "2_builder", "3_status")):
            w.tabs.setCurrentIndex(i)
            app.processEvents()
            w.grab().save(str(out / f"{name}.png"))
        return
    sdb.write_lock(w.cfg)
    app.aboutToQuit.connect(lambda: sdb.remove_lock(w.cfg))   # w.cfg 는 라이브러리를 옮기면 새 곳을 가리킨다 (잠금 파일도 함께 옮겨진다)
    w.show()
    code = app.exec()
    if getattr(w, "restart", False):   # 언어를 바꿨다: 같은 프로그램을 새로 띄운다
        relaunch()
    sys.exit(code)


if __name__ == "__main__":
    main()

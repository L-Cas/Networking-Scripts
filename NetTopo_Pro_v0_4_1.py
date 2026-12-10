#!/usr/bin/env python3
"""
NetTopo Pro v0.4.1
====================
A lightweight, data-driven network topology editor built with PySide6.

v0.4 workspace retained in v0.4.1
-----------------------------
- Fast, freeform editing canvas (Packet Tracer / Visio-like interaction).
- Adobe-style docked properties inspector.
- Spacebar + drag (or middle mouse drag) panning; mouse-wheel zoom.
- Devices and physical links are the source of truth, not canvas coordinates.
- Optional layout priority / preferred-root metadata for deterministic exports.
- Clean orthogonal (90-degree) link rendering.
- Export layout is reflowed independently from the working canvas.
- PDF and SVG vector export.
- Canvas/export display profiles (Compact, Engineering, Custom, All Info).
- Arbitrary custom fields on devices and links with independent canvas/export visibility.
- Optional native Microsoft Visio (.vsdx) export on Windows via pywin32/Visio Automation.
- JSON save/load, with forgiving loading of early v0.1-style field names.
- Optional per-direction next-hop annotations on links without introducing a
  full routing model yet.
- Endpoint labels identify both hostname and interface so link sides are unambiguous.
- Full viewport repaint while editing to eliminate stale drag/link rendering fragments.
- Visio connector text carries self-identifying endpoint labels for easier handoff/editing.

Requires:
    pip install PySide6

Optional for native Visio .vsdx export on Windows:
    pip install pywin32

Run:
    python NetTopo_Pro_v0_4.py
"""

from __future__ import annotations

import json
import math
import re
import sys
from collections import defaultdict, deque
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from PySide6.QtCore import QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QFont,
    QKeySequence,
    QPageLayout,
    QPageSize,
    QPainter,
    QPainterPath,
    QPdfWriter,
    QPen,
    QBrush,
    QPalette,
    QTransform,
)
from PySide6.QtSvg import QSvgGenerator
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDockWidget,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGraphicsItem,
    QGraphicsPathItem,
    QGraphicsScene,
    QGraphicsSimpleTextItem,
    QGraphicsView,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QStackedWidget,
    QStatusBar,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

APP_NAME = "NetTopo Pro"
APP_VERSION = "0.4.1"

NODE_W = 190.0
NODE_H = 86.0
GRID = 40

DEVICE_TYPES = ["Switch", "Router", "Firewall", "WAN", "Other"]
TOPOLOGY_ROLES = ["Auto", "Core", "Distribution", "Access", "Edge", "WAN", "Firewall", "Other"]
STATUSES = ["Active", "Planned", "Retired"]
MEDIA_TYPES = ["", "Fiber - SM", "Fiber - MM", "Copper", "DAC", "AOC", "Wireless", "Other"]
SPEEDS = ["", "100M", "1G", "2.5G", "5G", "10G", "25G", "40G", "50G", "100G", "400G", "Other"]
LINK_MODES = ["", "Access", "Trunk", "Routed", "Port-Channel Member", "Other"]
DISPLAY_PROFILES = ["Compact", "Engineering", "Custom", "All Info"]

DEVICE_FIELD_DEFS = [
    ("serial", "S/N"),
    ("loopback", "Loopback"),
    ("program", "Program"),
    ("site", "Site"),
    ("room_closet", "Room / Closet"),
    ("device_type", "Device Type"),
    ("model", "Model"),
    ("status", "Status"),
    ("topology_role", "Topology Role"),
    ("layout_priority", "Layout Priority"),
    ("preferred_root", "Preferred Root"),
    ("notes", "Notes"),
]

LINK_FIELD_DEFS = [
    ("interface_a", "Interface A"),
    ("interface_b", "Interface B"),
    ("media", "Media"),
    ("speed", "Speed"),
    ("mode", "Mode"),
    ("status", "Status"),
    ("networks", "Networks Carried"),
    ("next_hop_a_to_b", "Next Hop A → B"),
    ("next_hop_b_to_a", "Next Hop B → A"),
    ("show_next_hops", "Show Next Hops"),
    ("notes", "Notes"),
]

DEVICE_ENGINEERING_FIELDS = ["loopback", "program", "site", "room_closet", "model", "serial"]
LINK_ENGINEERING_FIELDS = ["speed", "media", "mode", "networks"]

ROLE_RANK = {
    "Core": 0,
    "Firewall": 1,
    "WAN": 2,
    "Distribution": 3,
    "Edge": 4,
    "Access": 5,
    "Other": 6,
    "Auto": 7,
}

TYPE_COLORS = {
    "Switch": QColor("#dfe8f5"),
    "Router": QColor("#e7e0f3"),
    "Firewall": QColor("#f4e1de"),
    "WAN": QColor("#e2eeee"),
    "Other": QColor("#e8e8e8"),
}


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def boolish(value: Any, default: bool = False) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    return str(value).strip().lower() in {"1", "true", "yes", "y", "on"}


def intish(value: Any, default: int = 0) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def first(d: dict[str, Any], *keys: str, default: Any = "") -> Any:
    for key in keys:
        if key in d and d[key] not in (None, ""):
            return d[key]
    return default



def display_value(value: Any) -> str:
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, list):
        return ", ".join(text(x) for x in value if text(x))
    return text(value)


def default_visibility(field_defs: list[tuple[str, str]], *, device: bool) -> dict[str, dict[str, bool]]:
    result: dict[str, dict[str, bool]] = {}
    for key, _label in field_defs:
        if device:
            canvas = key in {"model", "room_closet"}
            export = key in set(DEVICE_ENGINEERING_FIELDS)
        else:
            canvas = key in {"speed", "media", "mode"}
            export = key in set(LINK_ENGINEERING_FIELDS) or key in {"interface_a", "interface_b"}
        result[key] = {"canvas": canvas, "export": export}
    return result


def normalize_visibility(raw: Any, field_defs: list[tuple[str, str]], *, device: bool) -> dict[str, dict[str, bool]]:
    defaults = default_visibility(field_defs, device=device)
    if not isinstance(raw, dict):
        return defaults
    for key, _label in field_defs:
        row = raw.get(key)
        if isinstance(row, dict):
            defaults[key] = {
                "canvas": boolish(row.get("canvas"), defaults[key]["canvas"]),
                "export": boolish(row.get("export"), defaults[key]["export"]),
            }
    return defaults


def normalize_custom_fields(raw: Any) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    if isinstance(raw, dict):
        raw = [{"name": k, "value": v} for k, v in raw.items()]
    if not isinstance(raw, list):
        return result
    for item in raw:
        if isinstance(item, dict):
            name = text(first(item, "name", "field", "label"))
            value = display_value(first(item, "value", "data", default=""))
            if not name:
                continue
            result.append(
                {
                    "name": name,
                    "value": value,
                    "show_canvas": boolish(first(item, "show_canvas", "canvas", default=False)),
                    "show_export": boolish(first(item, "show_export", "export", default=True), True),
                }
            )
    return result


def builtin_rows(
    data: dict[str, Any],
    field_defs: list[tuple[str, str]],
    profile: str,
    context: str,
    engineering_keys: list[str],
) -> list[tuple[str, str]]:
    if profile == "Compact":
        return []
    lookup = dict(field_defs)
    rows: list[tuple[str, str]] = []
    if profile == "Engineering":
        keys = engineering_keys
    elif profile == "Custom":
        visibility = data.get("field_visibility", {})
        keys = [
            key
            for key, _label in field_defs
            if boolish((visibility.get(key) or {}).get(context), False)
        ]
    else:  # All Info
        keys = [key for key, _label in field_defs]

    for key in keys:
        value = display_value(data.get(key))
        if value:
            rows.append((lookup.get(key, key), value))
    return rows


def custom_rows(data: dict[str, Any], profile: str, context: str) -> list[tuple[str, str]]:
    fields = normalize_custom_fields(data.get("custom_fields", []))
    rows: list[tuple[str, str]] = []
    for field in fields:
        if profile == "All Info":
            include = True
        elif profile in {"Engineering", "Custom"}:
            include = boolish(field.get("show_canvas" if context == "canvas" else "show_export"))
        else:
            include = False
        if include and text(field.get("name")) and display_value(field.get("value")):
            rows.append((text(field.get("name")), display_value(field.get("value"))))
    return rows


def device_display_rows(data: dict[str, Any], profile: str, context: str) -> list[tuple[str, str]]:
    return builtin_rows(data, DEVICE_FIELD_DEFS, profile, context, DEVICE_ENGINEERING_FIELDS) + custom_rows(data, profile, context)


def link_display_rows(data: dict[str, Any], profile: str, context: str) -> list[tuple[str, str]]:
    rows = builtin_rows(data, LINK_FIELD_DEFS, profile, context, LINK_ENGINEERING_FIELDS)
    # Interface and directional next-hop labels have their own placement on LinkEdge.
    return [(label, value) for label, value in rows if label not in {"Interface A", "Interface B", "Next Hop A → B", "Next Hop B → A"}] + custom_rows(data, profile, context)


def safe_visio_row_name(label: str, used: set[str]) -> str:
    raw = re.sub(r"[^A-Za-z0-9_]", "_", label.strip()) or "Field"
    if raw[0].isdigit():
        raw = "F_" + raw
    candidate = raw[:28]
    i = 2
    while candidate.lower() in used:
        suffix = f"_{i}"
        candidate = (raw[: max(1, 28 - len(suffix))] + suffix)
        i += 1
    used.add(candidate.lower())
    return candidate


def visio_string(value: Any) -> str:
    # ShapeSheet string formula. Double internal quotes.
    return '"' + display_value(value).replace('"', '""') + '"'


class DeviceNode(QGraphicsItem):
    """Draggable network-device node with independent presentation profiles."""

    def __init__(self, data: dict[str, Any]):
        super().__init__()
        self.data = data
        self.links: list[LinkEdge] = []
        self.display_profile = "Compact"
        self.display_context = "canvas"
        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsMovable
            | QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
        )
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setZValue(10)

    def display_rows(self) -> list[tuple[str, str]]:
        return device_display_rows(self.data, self.display_profile, self.display_context)

    @staticmethod
    def _row_height(value: str, width_chars: int = 40) -> float:
        lines = max(1, math.ceil(max(1, len(value)) / width_chars))
        return 17.0 * min(lines, 8)

    def visual_size(self) -> tuple[float, float]:
        if self.display_profile == "Compact":
            return NODE_W, NODE_H
        rows = self.display_rows()
        width = 330.0 if self.display_profile == "All Info" else 292.0
        body_h = sum(self._row_height(value, 48 if width > 300 else 40) for _label, value in rows)
        height = max(110.0, 66.0 + max(18.0, body_h) + 12.0)
        return width, height

    def set_display(self, profile: str, context: str = "canvas") -> None:
        profile = profile if profile in DISPLAY_PROFILES else "Compact"
        if profile == self.display_profile and context == self.display_context:
            return
        self.prepareGeometryChange()
        self.display_profile = profile
        self.display_context = context
        self.update()
        for link in list(self.links):
            link.update_geometry()

    def boundingRect(self) -> QRectF:  # noqa: N802
        width, height = self.visual_size()
        return QRectF(-width / 2, -height / 2, width, height)

    def paint(self, painter: QPainter, option, widget=None) -> None:  # noqa: ANN001
        rect = self.boundingRect()
        dtype = text(self.data.get("device_type")) or "Other"
        fill = TYPE_COLORS.get(dtype, TYPE_COLORS["Other"])

        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        pen = QPen(QColor("#4c566a"), 1.5)
        if self.isSelected():
            pen = QPen(QColor("#2f6fed"), 3.0)
        painter.setPen(pen)
        painter.setBrush(QBrush(fill))
        painter.drawRoundedRect(rect, 10, 10)

        header = QRectF(rect.left(), rect.top(), rect.width(), 22)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(QColor("#2f3743")))
        painter.drawRoundedRect(header, 10, 10)
        painter.drawRect(QRectF(header.left(), header.bottom() - 10, header.width(), 10))

        painter.setPen(QColor("white"))
        font = painter.font()
        font.setBold(True)
        font.setPointSize(8)
        painter.setFont(font)
        painter.drawText(header.adjusted(8, 0, -8, 0), Qt.AlignmentFlag.AlignVCenter, dtype.upper())

        hostname = text(self.data.get("hostname")) or "UNNAMED"
        painter.setPen(QColor("#1f2933"))
        font.setPointSize(10)
        font.setBold(True)
        painter.setFont(font)
        painter.drawText(
            QRectF(rect.left() + 9, rect.top() + 28, rect.width() - 18, 22),
            Qt.AlignmentFlag.AlignCenter,
            hostname,
        )

        if self.display_profile == "Compact":
            detail_bits = [text(self.data.get("model")), text(self.data.get("room_closet"))]
            detail = " • ".join(bit for bit in detail_bits if bit)
            if not detail:
                detail = text(self.data.get("topology_role")) or ""
            painter.setPen(QColor("#5b6573"))
            font.setPointSize(8)
            font.setBold(False)
            painter.setFont(font)
            painter.drawText(
                QRectF(rect.left() + 9, rect.top() + 53, rect.width() - 18, 20),
                Qt.AlignmentFlag.AlignCenter,
                detail,
            )
        else:
            rows = self.display_rows()
            font.setPointSize(7)
            font.setBold(False)
            painter.setFont(font)
            y = rect.top() + 55
            label_w = 96.0
            chars = 48 if rect.width() > 300 else 40
            for label, value in rows:
                row_h = self._row_height(value, chars)
                painter.setPen(QColor("#596574"))
                painter.drawText(
                    QRectF(rect.left() + 10, y, label_w - 8, row_h),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop,
                    label[:24],
                )
                painter.setPen(QColor("#1f2933"))
                painter.drawText(
                    QRectF(rect.left() + label_w, y, rect.width() - label_w - 10, row_h),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap,
                    value,
                )
                y += row_h

        if boolish(self.data.get("preferred_root")):
            painter.setPen(QPen(QColor("#8a6417"), 1.2))
            painter.setBrush(QBrush(QColor("#fff3c4")))
            badge = QRectF(rect.right() - 48, rect.top() + 27, 39, 16)
            painter.drawRoundedRect(badge, 4, 4)
            painter.setPen(QColor("#604810"))
            font.setPointSize(6)
            font.setBold(True)
            painter.setFont(font)
            painter.drawText(badge, Qt.AlignmentFlag.AlignCenter, "ROOT")

    def itemChange(self, change, value):  # noqa: ANN001, N802
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            self.data["x"] = float(value.x())
            self.data["y"] = float(value.y())
            for link in list(self.links):
                link.update_geometry()
            # Moving a node also moves several child labels/path bounds.  Explicitly
            # invalidate the visible scene to prevent stale fragments on some Windows
            # graphics drivers / Qt paint backends.
            scene = self.scene()
            if scene is not None:
                scene.update()
        return super().itemChange(change, value)

    def add_link(self, link: "LinkEdge") -> None:
        if link not in self.links:
            self.links.append(link)

    def remove_link(self, link: "LinkEdge") -> None:
        if link in self.links:
            self.links.remove(link)


class LinkEdge(QGraphicsPathItem):
    """Selectable physical link rendered with an orthogonal path."""

    def __init__(self, node_a: DeviceNode, node_b: DeviceNode, data: dict[str, Any]):
        super().__init__()
        self.node_a = node_a
        self.node_b = node_b
        self.data = data
        self.display_profile = "Compact"
        self.display_context = "canvas"
        self.setFlags(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable)
        self.setZValue(0)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setPen(QPen(QColor("#5c6673"), 2.0))

        self.main_label = QGraphicsSimpleTextItem(self)
        self.a_label = QGraphicsSimpleTextItem(self)
        self.b_label = QGraphicsSimpleTextItem(self)
        self.a_route_label = QGraphicsSimpleTextItem(self)
        self.b_route_label = QGraphicsSimpleTextItem(self)
        for label in [self.main_label, self.a_label, self.b_label, self.a_route_label, self.b_route_label]:
            label.setZValue(2)
            f = label.font()
            f.setPointSize(7)
            label.setFont(f)
            label.setBrush(QBrush(QColor("#3f4752")))

        node_a.add_link(self)
        node_b.add_link(self)
        self.update_geometry()

    def set_display(self, profile: str, context: str = "canvas") -> None:
        self.display_profile = profile if profile in DISPLAY_PROFILES else "Compact"
        self.display_context = context
        self.update_geometry()

    def detach(self) -> None:
        self.node_a.remove_link(self)
        self.node_b.remove_link(self)

    def paint(self, painter: QPainter, option, widget=None) -> None:  # noqa: ANN001
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if self.isSelected():
            self.setPen(QPen(QColor("#2f6fed"), 3.2))
        else:
            self.setPen(QPen(QColor("#5c6673"), 2.0))
        super().paint(painter, option, widget)

    def _orthogonal_path(self, a: QPointF, b: QPointF) -> QPainterPath:
        path = QPainterPath(a)
        dx = b.x() - a.x()
        dy = b.y() - a.y()

        if abs(dx) >= abs(dy):
            mid_x = (a.x() + b.x()) / 2.0
            path.lineTo(mid_x, a.y())
            path.lineTo(mid_x, b.y())
        else:
            mid_y = (a.y() + b.y()) / 2.0
            path.lineTo(a.x(), mid_y)
            path.lineTo(b.x(), mid_y)
        path.lineTo(b)
        return path

    def update_geometry(self) -> None:
        a = self.node_a.scenePos()
        b = self.node_b.scenePos()
        path = self._orthogonal_path(a, b)
        self.setPath(path)
        self.update_labels()

    def update_labels(self) -> None:
        visibility = self.data.get("field_visibility", {})
        show_interfaces = self.display_profile != "Custom" or any(
            boolish((visibility.get(key) or {}).get(self.display_context), False)
            for key in ("interface_a", "interface_b")
        )
        if show_interfaces:
            a_host = text(self.node_a.data.get("hostname")) or "Device A"
            b_host = text(self.node_b.data.get("hostname")) or "Device B"
            a_int = text(self.data.get("interface_a")) or "?"
            b_int = text(self.data.get("interface_b")) or "?"
            # Hostname + interface makes the endpoint identity explicit.  No one
            # needs to infer A/B from hierarchy, root position, or line direction.
            self.a_label.setText(f"{a_host} • {a_int}")
            self.b_label.setText(f"{b_host} • {b_int}")
        else:
            self.a_label.setText("")
            self.b_label.setText("")

        if self.display_profile == "Compact":
            bits = [text(self.data.get("speed")), text(self.data.get("media")), text(self.data.get("mode"))]
            main_text = " • ".join(x for x in bits if x)
        else:
            rows = link_display_rows(self.data, self.display_profile, self.display_context)
            main_text = "\n".join(f"{label}: {value}" for label, value in rows)
        self.main_label.setText(main_text)

        show_routes = boolish(self.data.get("show_next_hops")) or self.display_profile == "All Info"
        if self.display_profile == "Custom":
            a_show = boolish((visibility.get("next_hop_a_to_b") or {}).get(self.display_context), False)
            b_show = boolish((visibility.get("next_hop_b_to_a") or {}).get(self.display_context), False)
        else:
            a_show = b_show = True
        a_hop = text(self.data.get("next_hop_a_to_b")) if show_routes and a_show else ""
        b_hop = text(self.data.get("next_hop_b_to_a")) if show_routes and b_show else ""
        self.a_route_label.setText(f"→ {a_hop}" if a_hop else "")
        self.b_route_label.setText(f"→ {b_hop}" if b_hop else "")

        path = self.path()
        if path.elementCount() == 0:
            return

        def place(label: QGraphicsSimpleTextItem, fraction: float, above: bool = True) -> None:
            if not label.text():
                return
            pt = path.pointAtPercent(fraction)
            box = label.boundingRect()
            x = pt.x() - box.width() / 2
            y = pt.y() - box.height() - 4 if above else pt.y() + 4
            label.setPos(x, y)

        place(self.a_label, 0.16, True)
        place(self.b_label, 0.84, True)
        place(self.main_label, 0.50, False)
        place(self.a_route_label, 0.25, False)
        place(self.b_route_label, 0.75, False)

    def refresh_from_data(self) -> None:
        self.update_geometry()
        self.update()

    def display_name(self) -> str:
        a = f"{text(self.node_a.data.get('hostname'))} {text(self.data.get('interface_a'))}".strip()
        b = f"{text(self.node_b.data.get('hostname'))} {text(self.data.get('interface_b'))}".strip()
        return f"{a} | {b}"


class TopologyScene(QGraphicsScene):
    linkRequested = Signal(object, object)
    statusMessage = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.connect_mode = False
        self.connect_source: DeviceNode | None = None
        self.setSceneRect(-5000, -5000, 10000, 10000)

    def set_connect_mode(self, enabled: bool) -> None:
        self.connect_mode = enabled
        self.connect_source = None
        if enabled:
            self.statusMessage.emit("Connect mode: click the first device, then the second device.")
        else:
            self.statusMessage.emit("Select mode.")

    def drawBackground(self, painter: QPainter, rect: QRectF) -> None:  # noqa: N802
        painter.fillRect(rect, QColor("#f7f8fa"))
        painter.setPen(QPen(QColor("#e5e8ec"), 0.0))
        left = math.floor(rect.left() / GRID) * GRID
        top = math.floor(rect.top() / GRID) * GRID
        x = left
        while x < rect.right():
            painter.drawLine(QPointF(x, rect.top()), QPointF(x, rect.bottom()))
            x += GRID
        y = top
        while y < rect.bottom():
            painter.drawLine(QPointF(rect.left(), y), QPointF(rect.right(), y))
            y += GRID

    @staticmethod
    def node_from_item(item: QGraphicsItem | None) -> DeviceNode | None:
        while item is not None:
            if isinstance(item, DeviceNode):
                return item
            item = item.parentItem()
        return None

    def mousePressEvent(self, event) -> None:  # noqa: ANN001, N802
        if self.connect_mode and event.button() == Qt.MouseButton.LeftButton:
            raw_item = self.itemAt(event.scenePos(), QTransform())
            node = self.node_from_item(raw_item)
            if node is None:
                self.statusMessage.emit("Connect mode: click a device.")
                event.accept()
                return

            if self.connect_source is None:
                self.clearSelection()
                self.connect_source = node
                node.setSelected(True)
                self.statusMessage.emit(
                    f"Connect from {text(node.data.get('hostname'))}: click the destination device."
                )
            else:
                source = self.connect_source
                self.connect_source = None
                if source is node:
                    self.statusMessage.emit("A physical link needs two different devices.")
                else:
                    self.clearSelection()
                    self.linkRequested.emit(source, node)
                    self.statusMessage.emit("Link created. Select it to enter interfaces and link details.")
                if source is node:
                    self.clearSelection()
            event.accept()
            return
        super().mousePressEvent(event)


class TopologyView(QGraphicsView):
    """Graphics view with Adobe-like spacebar pan and wheel zoom."""

    deleteRequested = Signal()
    selectRequested = Signal()

    def __init__(self, scene: QGraphicsScene, parent=None):
        super().__init__(scene, parent)
        self.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.TextAntialiasing)
        # v0.4.1: QGraphicsScene links and labels change geometry while a node is
        # dragged. BoundingRectViewportUpdate can leave old pixels behind on some
        # Windows/Qt combinations, so prefer a full repaint for visual correctness.
        self.setViewportUpdateMode(QGraphicsView.ViewportUpdateMode.FullViewportUpdate)
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorViewCenter)
        self.setDragMode(QGraphicsView.DragMode.RubberBandDrag)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._space_down = False
        self._panning = False
        self._last_pan_pos = None

    def keyPressEvent(self, event) -> None:  # noqa: ANN001, N802
        if event.key() == Qt.Key.Key_Delete:
            self.deleteRequested.emit()
            event.accept()
            return
        if event.key() == Qt.Key.Key_Escape:
            self.selectRequested.emit()
            event.accept()
            return
        if event.key() == Qt.Key.Key_Space and not event.isAutoRepeat():
            self._space_down = True
            self.viewport().setCursor(Qt.CursorShape.OpenHandCursor)
            event.accept()
            return
        super().keyPressEvent(event)

    def keyReleaseEvent(self, event) -> None:  # noqa: ANN001, N802
        if event.key() == Qt.Key.Key_Space and not event.isAutoRepeat():
            self._space_down = False
            if not self._panning:
                self.viewport().unsetCursor()
            event.accept()
            return
        super().keyReleaseEvent(event)

    def mousePressEvent(self, event) -> None:  # noqa: ANN001, N802
        if self._space_down or event.button() == Qt.MouseButton.MiddleButton:
            self._panning = True
            self._last_pan_pos = event.position()
            self.viewport().setCursor(Qt.CursorShape.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:  # noqa: ANN001, N802
        if self._panning and self._last_pan_pos is not None:
            delta = event.position() - self._last_pan_pos
            self._last_pan_pos = event.position()
            self.horizontalScrollBar().setValue(self.horizontalScrollBar().value() - int(delta.x()))
            self.verticalScrollBar().setValue(self.verticalScrollBar().value() - int(delta.y()))
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:  # noqa: ANN001, N802
        if self._panning:
            self._panning = False
            self._last_pan_pos = None
            self.viewport().setCursor(
                Qt.CursorShape.OpenHandCursor if self._space_down else Qt.CursorShape.ArrowCursor
            )
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def wheelEvent(self, event) -> None:  # noqa: ANN001, N802
        factor = 1.15 if event.angleDelta().y() > 0 else 1 / 1.15
        current = self.transform().m11()
        target = current * factor
        if 0.15 <= target <= 5.0:
            self.scale(factor, factor)
        event.accept()

    def fit_all(self) -> None:
        items_rect = self.scene().itemsBoundingRect()
        if not items_rect.isNull():
            self.fitInView(items_rect.adjusted(-80, -80, 80, 80), Qt.AspectRatioMode.KeepAspectRatio)


class FieldVisibilityDialog(QDialog):
    """Choose which built-in fields appear in Custom canvas/export profiles."""

    def __init__(self, title: str, field_defs: list[tuple[str, str]], visibility: dict[str, Any], parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(470, 520)
        self.field_defs = field_defs
        layout = QVBoxLayout(self)
        info = QLabel(
            "These switches affect the Custom display profile only. Compact, Engineering, and All Info have their own rules."
        )
        info.setWordWrap(True)
        layout.addWidget(info)

        self.table = QTableWidget(len(field_defs), 3)
        self.table.setHorizontalHeaderLabels(["Field", "Canvas", "Export"])
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        for row, (key, label) in enumerate(field_defs):
            field_item = QTableWidgetItem(label)
            field_item.setData(Qt.ItemDataRole.UserRole, key)
            field_item.setFlags(field_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(row, 0, field_item)
            current = visibility.get(key) if isinstance(visibility, dict) else {}
            for col, name in ((1, "canvas"), (2, "export")):
                item = QTableWidgetItem("")
                item.setFlags((item.flags() | Qt.ItemFlag.ItemIsUserCheckable) & ~Qt.ItemFlag.ItemIsEditable)
                item.setCheckState(Qt.CheckState.Checked if boolish((current or {}).get(name)) else Qt.CheckState.Unchecked)
                self.table.setItem(row, col, item)
        layout.addWidget(self.table, 1)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        cancel = QPushButton("Cancel")
        ok = QPushButton("Apply")
        ok.setDefault(True)
        cancel.clicked.connect(self.reject)
        ok.clicked.connect(self.accept)
        buttons.addWidget(cancel)
        buttons.addWidget(ok)
        layout.addLayout(buttons)

    def visibility(self) -> dict[str, dict[str, bool]]:
        result: dict[str, dict[str, bool]] = {}
        for row in range(self.table.rowCount()):
            key = text(self.table.item(row, 0).data(Qt.ItemDataRole.UserRole))
            result[key] = {
                "canvas": self.table.item(row, 1).checkState() == Qt.CheckState.Checked,
                "export": self.table.item(row, 2).checkState() == Qt.CheckState.Checked,
            }
        return result


class CustomFieldEditor(QWidget):
    changed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.loading = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Field", "Value", "Canvas", "Export"])
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setMinimumHeight(145)
        layout.addWidget(self.table)
        buttons = QHBoxLayout()
        self.add_btn = QPushButton("+ Add Field")
        self.remove_btn = QPushButton("− Remove")
        self.add_btn.clicked.connect(self.add_row)
        self.remove_btn.clicked.connect(self.remove_selected)
        buttons.addWidget(self.add_btn)
        buttons.addWidget(self.remove_btn)
        buttons.addStretch(1)
        layout.addLayout(buttons)
        self.table.cellChanged.connect(self._changed)

    def _changed(self, *args) -> None:  # noqa: ANN002
        if not self.loading:
            self.changed.emit()

    def add_row(self) -> None:
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem("New Field"))
        self.table.setItem(row, 1, QTableWidgetItem(""))
        for col, checked in ((2, False), (3, True)):
            item = QTableWidgetItem("")
            item.setFlags((item.flags() | Qt.ItemFlag.ItemIsUserCheckable) & ~Qt.ItemFlag.ItemIsEditable)
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.table.setItem(row, col, item)
        self.table.setCurrentCell(row, 0)
        self.table.editItem(self.table.item(row, 0))
        self.changed.emit()

    def remove_selected(self) -> None:
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()}, reverse=True)
        if not rows and self.table.currentRow() >= 0:
            rows = [self.table.currentRow()]
        for row in rows:
            self.table.removeRow(row)
        if rows:
            self.changed.emit()

    def set_fields(self, fields: Any) -> None:
        self.loading = True
        try:
            normalized = normalize_custom_fields(fields)
            self.table.setRowCount(len(normalized))
            for row, field in enumerate(normalized):
                self.table.setItem(row, 0, QTableWidgetItem(text(field.get("name"))))
                self.table.setItem(row, 1, QTableWidgetItem(display_value(field.get("value"))))
                for col, key in ((2, "show_canvas"), (3, "show_export")):
                    item = QTableWidgetItem("")
                    item.setFlags((item.flags() | Qt.ItemFlag.ItemIsUserCheckable) & ~Qt.ItemFlag.ItemIsEditable)
                    item.setCheckState(Qt.CheckState.Checked if boolish(field.get(key)) else Qt.CheckState.Unchecked)
                    self.table.setItem(row, col, item)
        finally:
            self.loading = False

    def fields(self) -> list[dict[str, Any]]:
        result: list[dict[str, Any]] = []
        for row in range(self.table.rowCount()):
            name_item = self.table.item(row, 0)
            value_item = self.table.item(row, 1)
            name = text(name_item.text() if name_item else "")
            if not name:
                continue
            result.append(
                {
                    "name": name,
                    "value": text(value_item.text() if value_item else ""),
                    "show_canvas": self.table.item(row, 2).checkState() == Qt.CheckState.Checked,
                    "show_export": self.table.item(row, 3).checkState() == Qt.CheckState.Checked,
                }
            )
        return result


class Inspector(QWidget):
    """Adobe-style context-sensitive properties panel."""

    itemEdited = Signal(object)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.current_item: DeviceNode | LinkEdge | None = None
        self.loading = False
        self.stack = QStackedWidget()
        self.empty_page = self._build_empty()
        self.device_page = self._build_device_page()
        self.link_page = self._build_link_page()
        self.stack.addWidget(self.empty_page)
        self.stack.addWidget(self.device_page)
        self.stack.addWidget(self.link_page)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(self.stack)

    @staticmethod
    def _section_label(title: str) -> QLabel:
        label = QLabel(title)
        f = label.font()
        f.setBold(True)
        f.setPointSize(10)
        label.setFont(f)
        return label

    def _scroll_form(self, title: str) -> tuple[QWidget, QFormLayout]:
        body = QWidget()
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(10, 10, 10, 10)
        body_layout.addWidget(self._section_label(title))
        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        body_layout.addWidget(line)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        body_layout.addLayout(form)
        body_layout.addStretch(1)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(body)
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(scroll)
        return page, form

    def _build_empty(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 14, 14, 14)
        title = QLabel("Properties")
        f = title.font()
        f.setBold(True)
        f.setPointSize(11)
        title.setFont(f)
        layout.addWidget(title)
        info = QLabel(
            "Select a device or physical link on the canvas.\n\n"
            "Device fields and link fields are edited here without opening a separate dialog."
        )
        info.setWordWrap(True)
        layout.addWidget(info)
        layout.addStretch(1)
        return page

    def _build_device_page(self) -> QWidget:
        page, form = self._scroll_form("Device Properties")
        self.d_hostname = QLineEdit()
        self.d_serial = QLineEdit()
        self.d_loopback = QLineEdit()
        self.d_program = QLineEdit()
        self.d_site = QLineEdit()
        self.d_room = QLineEdit()
        self.d_type = QComboBox(); self.d_type.addItems(DEVICE_TYPES)
        self.d_model = QLineEdit()
        self.d_status = QComboBox(); self.d_status.addItems(STATUSES)
        self.d_role = QComboBox(); self.d_role.addItems(TOPOLOGY_ROLES)
        self.d_priority = QSpinBox(); self.d_priority.setRange(0, 99); self.d_priority.setSpecialValueText("Auto")
        self.d_root = QCheckBox("Preferred export root")
        self.d_visibility_btn = QPushButton("Display Fields…")
        self.d_custom = CustomFieldEditor()
        self.d_notes = QTextEdit(); self.d_notes.setMinimumHeight(80)

        form.addRow("Hostname", self.d_hostname)
        form.addRow("S/N", self.d_serial)
        form.addRow("Loopback", self.d_loopback)
        form.addRow("Program", self.d_program)
        form.addRow("Site", self.d_site)
        form.addRow("Room / Closet", self.d_room)
        form.addRow("Device Type", self.d_type)
        form.addRow("Model", self.d_model)
        form.addRow("Status", self.d_status)
        form.addRow("Topology Role", self.d_role)
        form.addRow("Layout Priority", self.d_priority)
        form.addRow("", self.d_root)
        form.addRow("Custom profile", self.d_visibility_btn)
        form.addRow("Custom Fields", self.d_custom)
        form.addRow("Notes", self.d_notes)

        for widget in [
            self.d_hostname, self.d_serial, self.d_loopback, self.d_program,
            self.d_site, self.d_room, self.d_model,
        ]:
            widget.editingFinished.connect(self._write_device)
        for combo in [self.d_type, self.d_status, self.d_role]:
            combo.currentTextChanged.connect(self._write_device)
        self.d_priority.valueChanged.connect(self._write_device)
        self.d_root.toggled.connect(self._write_device)
        self.d_visibility_btn.clicked.connect(self._edit_device_visibility)
        self.d_custom.changed.connect(self._write_device)
        self.d_notes.textChanged.connect(self._write_device)
        return page

    def _build_link_page(self) -> QWidget:
        page, form = self._scroll_form("Physical Link Properties")
        self.l_a_host = QLineEdit(); self.l_a_host.setReadOnly(True)
        self.l_a_int = QLineEdit()
        self.l_b_host = QLineEdit(); self.l_b_host.setReadOnly(True)
        self.l_b_int = QLineEdit()
        self.l_media = QComboBox(); self.l_media.setEditable(True); self.l_media.addItems(MEDIA_TYPES)
        self.l_speed = QComboBox(); self.l_speed.setEditable(True); self.l_speed.addItems(SPEEDS)
        self.l_mode = QComboBox(); self.l_mode.setEditable(True); self.l_mode.addItems(LINK_MODES)
        self.l_status = QComboBox(); self.l_status.addItems(STATUSES)
        self.l_networks = QLineEdit(); self.l_networks.setPlaceholderText("Optional: Voice | 220, Data | 120")
        self.l_hop_a = QLineEdit(); self.l_hop_a.setPlaceholderText("Optional directional next hop")
        self.l_hop_b = QLineEdit(); self.l_hop_b.setPlaceholderText("Optional directional next hop")
        self.l_show_hops = QCheckBox("Show next-hop annotations on drawing/export")
        self.l_visibility_btn = QPushButton("Display Fields…")
        self.l_custom = CustomFieldEditor()
        self.l_notes = QTextEdit(); self.l_notes.setMinimumHeight(80)

        form.addRow("Hostname A", self.l_a_host)
        form.addRow("Interface A", self.l_a_int)
        form.addRow("Hostname B", self.l_b_host)
        form.addRow("Interface B", self.l_b_int)
        form.addRow("Media", self.l_media)
        form.addRow("Speed", self.l_speed)
        form.addRow("Mode", self.l_mode)
        form.addRow("Status", self.l_status)
        form.addRow("Networks Carried", self.l_networks)
        form.addRow("Next Hop A → B", self.l_hop_a)
        form.addRow("Next Hop B → A", self.l_hop_b)
        form.addRow("", self.l_show_hops)
        form.addRow("Custom profile", self.l_visibility_btn)
        form.addRow("Custom Fields", self.l_custom)
        form.addRow("Notes", self.l_notes)

        for widget in [self.l_a_int, self.l_b_int, self.l_networks, self.l_hop_a, self.l_hop_b]:
            widget.editingFinished.connect(self._write_link)
        for combo in [self.l_media, self.l_speed, self.l_mode, self.l_status]:
            combo.currentTextChanged.connect(self._write_link)
        self.l_show_hops.toggled.connect(self._write_link)
        self.l_visibility_btn.clicked.connect(self._edit_link_visibility)
        self.l_custom.changed.connect(self._write_link)
        self.l_notes.textChanged.connect(self._write_link)
        return page

    def set_item(self, item: DeviceNode | LinkEdge | None) -> None:
        self.current_item = item
        self.loading = True
        try:
            if isinstance(item, DeviceNode):
                d = item.data
                self.d_hostname.setText(text(d.get("hostname")))
                self.d_serial.setText(text(d.get("serial")))
                self.d_loopback.setText(text(d.get("loopback")))
                self.d_program.setText(text(d.get("program")))
                self.d_site.setText(text(d.get("site")))
                self.d_room.setText(text(d.get("room_closet")))
                self._set_combo(self.d_type, text(d.get("device_type")) or "Switch")
                self.d_model.setText(text(d.get("model")))
                self._set_combo(self.d_status, text(d.get("status")) or "Active")
                self._set_combo(self.d_role, text(d.get("topology_role")) or "Auto")
                self.d_priority.setValue(intish(d.get("layout_priority"), 0))
                self.d_root.setChecked(boolish(d.get("preferred_root")))
                self.d_custom.set_fields(d.get("custom_fields", []))
                self.d_notes.setPlainText(text(d.get("notes")))
                self.stack.setCurrentWidget(self.device_page)
            elif isinstance(item, LinkEdge):
                d = item.data
                self.l_a_host.setText(text(item.node_a.data.get("hostname")))
                self.l_a_int.setText(text(d.get("interface_a")))
                self.l_b_host.setText(text(item.node_b.data.get("hostname")))
                self.l_b_int.setText(text(d.get("interface_b")))
                self._set_combo(self.l_media, text(d.get("media")))
                self._set_combo(self.l_speed, text(d.get("speed")))
                self._set_combo(self.l_mode, text(d.get("mode")))
                self._set_combo(self.l_status, text(d.get("status")) or "Active")
                networks = d.get("networks", [])
                if isinstance(networks, list):
                    networks = ", ".join(text(x) for x in networks if text(x))
                self.l_networks.setText(text(networks))
                self.l_hop_a.setText(text(d.get("next_hop_a_to_b")))
                self.l_hop_b.setText(text(d.get("next_hop_b_to_a")))
                self.l_show_hops.setChecked(boolish(d.get("show_next_hops")))
                self.l_custom.set_fields(d.get("custom_fields", []))
                self.l_notes.setPlainText(text(d.get("notes")))
                self.stack.setCurrentWidget(self.link_page)
            else:
                self.stack.setCurrentWidget(self.empty_page)
        finally:
            self.loading = False

    @staticmethod
    def _set_combo(combo: QComboBox, value: str) -> None:
        index = combo.findText(value)
        if index >= 0:
            combo.setCurrentIndex(index)
        elif combo.isEditable():
            combo.setEditText(value)

    def _edit_device_visibility(self) -> None:
        if not isinstance(self.current_item, DeviceNode):
            return
        current = normalize_visibility(self.current_item.data.get("field_visibility"), DEVICE_FIELD_DEFS, device=True)
        dialog = FieldVisibilityDialog("Device Custom Display Fields", DEVICE_FIELD_DEFS, current, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.current_item.prepareGeometryChange()
            self.current_item.data["field_visibility"] = dialog.visibility()
            self.current_item.update()
            for link in list(self.current_item.links):
                link.refresh_from_data()
            self.itemEdited.emit(self.current_item)

    def _edit_link_visibility(self) -> None:
        if not isinstance(self.current_item, LinkEdge):
            return
        current = normalize_visibility(self.current_item.data.get("field_visibility"), LINK_FIELD_DEFS, device=False)
        dialog = FieldVisibilityDialog("Link Custom Display Fields", LINK_FIELD_DEFS, current, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.current_item.data["field_visibility"] = dialog.visibility()
            self.current_item.refresh_from_data()
            self.itemEdited.emit(self.current_item)

    def _write_device(self, *args) -> None:  # noqa: ANN002
        if self.loading or not isinstance(self.current_item, DeviceNode):
            return
        self.current_item.prepareGeometryChange()
        d = self.current_item.data
        d.update(
            {
                "hostname": self.d_hostname.text().strip(),
                "serial": self.d_serial.text().strip(),
                "loopback": self.d_loopback.text().strip(),
                "program": self.d_program.text().strip(),
                "site": self.d_site.text().strip(),
                "room_closet": self.d_room.text().strip(),
                "device_type": self.d_type.currentText().strip(),
                "model": self.d_model.text().strip(),
                "status": self.d_status.currentText().strip(),
                "topology_role": self.d_role.currentText().strip(),
                "layout_priority": self.d_priority.value(),
                "preferred_root": self.d_root.isChecked(),
                "custom_fields": self.d_custom.fields(),
                "notes": self.d_notes.toPlainText(),
            }
        )
        self.current_item.update()
        for link in list(self.current_item.links):
            link.refresh_from_data()
        self.itemEdited.emit(self.current_item)

    def _write_link(self, *args) -> None:  # noqa: ANN002
        if self.loading or not isinstance(self.current_item, LinkEdge):
            return
        d = self.current_item.data
        d.update(
            {
                "interface_a": self.l_a_int.text().strip(),
                "interface_b": self.l_b_int.text().strip(),
                "media": self.l_media.currentText().strip(),
                "speed": self.l_speed.currentText().strip(),
                "mode": self.l_mode.currentText().strip(),
                "status": self.l_status.currentText().strip(),
                "networks": [
                    part.strip() for part in self.l_networks.text().split(",") if part.strip()
                ],
                "next_hop_a_to_b": self.l_hop_a.text().strip(),
                "next_hop_b_to_a": self.l_hop_b.text().strip(),
                "show_next_hops": self.l_show_hops.isChecked(),
                "custom_fields": self.l_custom.fields(),
                "notes": self.l_notes.toPlainText(),
            }
        )
        self.current_item.refresh_from_data()
        self.itemEdited.emit(self.current_item)


@dataclass
class ComponentLayout:
    nodes: list[DeviceNode]
    root: DeviceNode
    levels: list[list[DeviceNode]]


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} v{APP_VERSION}")
        self.resize(1440, 860)
        self.current_file: Path | None = None
        self.dirty = False
        self.device_counter = defaultdict(int)
        self.canvas_display_profile = "Compact"
        self.export_display_profile = "Engineering"

        self.scene = TopologyScene(self)
        self.view = TopologyView(self.scene, self)
        self.setCentralWidget(self.view)

        self.inspector = Inspector()
        self._build_inspector_dock()
        self._build_palette_dock()
        self._build_window_menu()
        self._build_toolbar()
        self._build_statusbar()

        self.scene.selectionChanged.connect(self._selection_changed)
        self.scene.linkRequested.connect(self._create_link)
        self.scene.statusMessage.connect(self.statusBar().showMessage)
        self.inspector.itemEdited.connect(self._item_edited)
        self.view.deleteRequested.connect(self.delete_selected)
        self.view.selectRequested.connect(lambda: self._set_mode(False))

        self.statusBar().showMessage("Ready — add devices from the left. Hold Space and drag to pan.")

    # ---------- UI ----------
    def _build_inspector_dock(self) -> None:
        dock = QDockWidget("Properties", self)
        dock.setObjectName("propertiesDock")
        dock.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        dock.setWidget(self.inspector)
        dock.setMinimumWidth(310)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, dock)
        self.properties_dock = dock

    def _build_palette_dock(self) -> None:
        dock = QDockWidget("Devices", self)
        dock.setObjectName("paletteDock")
        dock.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(10, 10, 10, 10)
        description = QLabel("Add a device, drag it into place, then use Connect to create physical links.")
        description.setWordWrap(True)
        layout.addWidget(description)
        for dtype in ["Switch", "Router", "Firewall", "WAN"]:
            button = QPushButton(f"+  {dtype}")
            button.setMinimumHeight(38)
            button.clicked.connect(lambda checked=False, t=dtype: self.add_device(t))
            layout.addWidget(button)
        layout.addStretch(1)
        hint = QLabel("Navigation\n• Space + drag: pan\n• Middle drag: pan\n• Mouse wheel: zoom\n• Delete: remove selected")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        dock.setWidget(panel)
        dock.setMinimumWidth(190)
        self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, dock)
        self.devices_dock = dock

    def _build_window_menu(self) -> None:
        # v0.2.1 hotfix: closing a dock should never make it impossible to recover.
        # QDockWidget's native toggle action stays synchronized with dock visibility.
        window_menu = self.menuBar().addMenu("Window")

        devices_action = self.devices_dock.toggleViewAction()
        devices_action.setText("Devices")
        devices_action.setShortcut(QKeySequence("Ctrl+Shift+D"))
        window_menu.addAction(devices_action)

        properties_action = self.properties_dock.toggleViewAction()
        properties_action.setText("Properties")
        properties_action.setShortcut(QKeySequence("Ctrl+Shift+P"))
        window_menu.addAction(properties_action)

        window_menu.addSeparator()
        show_all_action = QAction("Show All Panels", self)
        show_all_action.triggered.connect(self._show_all_panels)
        window_menu.addAction(show_all_action)

    def _show_all_panels(self) -> None:
        self.devices_dock.show()
        self.properties_dock.show()
        self.devices_dock.raise_()
        self.properties_dock.raise_()

    def _build_toolbar(self) -> None:
        toolbar = QToolBar("Main", self)
        toolbar.setMovable(False)
        self.addToolBar(toolbar)

        self.select_action = QAction("Select", self)
        self.select_action.setCheckable(True)
        self.select_action.setChecked(True)
        self.select_action.triggered.connect(lambda checked=False: self._set_mode(False))
        toolbar.addAction(self.select_action)

        self.connect_action = QAction("Connect", self)
        self.connect_action.setCheckable(True)
        self.connect_action.triggered.connect(lambda checked=False: self._set_mode(True))
        toolbar.addAction(self.connect_action)

        toolbar.addSeparator()

        fit_action = QAction("Fit", self)
        fit_action.setShortcut(QKeySequence("Ctrl+0"))
        fit_action.triggered.connect(self.view.fit_all)
        toolbar.addAction(fit_action)

        delete_action = QAction("Delete", self)
        delete_action.triggered.connect(self.delete_selected)
        toolbar.addAction(delete_action)

        toolbar.addSeparator()
        toolbar.addWidget(QLabel("Canvas:"))
        self.canvas_display_combo = QComboBox()
        self.canvas_display_combo.addItems(DISPLAY_PROFILES)
        self.canvas_display_combo.setCurrentText(self.canvas_display_profile)
        self.canvas_display_combo.currentTextChanged.connect(self._set_canvas_display)
        toolbar.addWidget(self.canvas_display_combo)
        toolbar.addWidget(QLabel("Export:"))
        self.export_display_combo = QComboBox()
        self.export_display_combo.addItems(DISPLAY_PROFILES)
        self.export_display_combo.setCurrentText(self.export_display_profile)
        self.export_display_combo.currentTextChanged.connect(self._set_export_display)
        toolbar.addWidget(self.export_display_combo)

        toolbar.addSeparator()

        save_action = QAction("Save", self)
        save_action.setShortcut(QKeySequence.StandardKey.Save)
        save_action.triggered.connect(self.save)
        toolbar.addAction(save_action)

        load_action = QAction("Open", self)
        load_action.setShortcut(QKeySequence.StandardKey.Open)
        load_action.triggered.connect(self.load)
        toolbar.addAction(load_action)

        toolbar.addSeparator()

        preview_action = QAction("Export Preview", self)
        preview_action.triggered.connect(self.preview_export_layout)
        toolbar.addAction(preview_action)

        pdf_action = QAction("Export PDF", self)
        pdf_action.triggered.connect(self.export_pdf)
        toolbar.addAction(pdf_action)

        svg_action = QAction("Export SVG", self)
        svg_action.triggered.connect(self.export_svg)
        toolbar.addAction(svg_action)

        visio_action = QAction("Export Visio", self)
        visio_action.triggered.connect(self.export_visio)
        toolbar.addAction(visio_action)

        data_action = QAction("Export Data", self)
        data_action.triggered.connect(self.export_data_json)
        toolbar.addAction(data_action)

        toolbar.addSeparator()
        demo_action = QAction("Demo", self)
        demo_action.triggered.connect(self.load_demo)
        toolbar.addAction(demo_action)

    def _build_statusbar(self) -> None:
        status = QStatusBar(self)
        self.setStatusBar(status)
        self.count_label = QLabel()
        status.addPermanentWidget(self.count_label)
        self._update_counts()

    def _set_mode(self, connect: bool) -> None:
        self.scene.set_connect_mode(connect)
        self.connect_action.blockSignals(True)
        self.select_action.blockSignals(True)
        self.connect_action.setChecked(connect)
        self.select_action.setChecked(not connect)
        self.connect_action.blockSignals(False)
        self.select_action.blockSignals(False)

    def _set_canvas_display(self, profile: str) -> None:
        self.canvas_display_profile = profile if profile in DISPLAY_PROFILES else "Compact"
        for node in self.device_nodes():
            node.set_display(self.canvas_display_profile, "canvas")
        for edge in self.link_edges():
            edge.set_display(self.canvas_display_profile, "canvas")
        self.scene.update()

    def _set_export_display(self, profile: str) -> None:
        self.export_display_profile = profile if profile in DISPLAY_PROFILES else "Engineering"

    # ---------- Object helpers ----------
    def device_nodes(self) -> list[DeviceNode]:
        return [item for item in self.scene.items() if isinstance(item, DeviceNode)]

    def link_edges(self) -> list[LinkEdge]:
        return [item for item in self.scene.items() if isinstance(item, LinkEdge)]

    def _default_hostname(self, dtype: str) -> str:
        prefix = {
            "Switch": "SW",
            "Router": "RTR",
            "Firewall": "FW",
            "WAN": "WAN",
            "Other": "DEV",
        }.get(dtype, "DEV")
        used = {text(node.data.get("hostname")).upper() for node in self.device_nodes()}
        while True:
            self.device_counter[prefix] += 1
            candidate = f"{prefix}-{self.device_counter[prefix]:02d}"
            if candidate.upper() not in used:
                return candidate

    def add_device(self, dtype: str, pos: QPointF | None = None, data: dict[str, Any] | None = None) -> DeviceNode:
        if data is None:
            data = {
                "hostname": self._default_hostname(dtype),
                "serial": "",
                "loopback": "",
                "program": "",
                "site": "",
                "room_closet": "",
                "device_type": dtype,
                "model": "",
                "status": "Active",
                "notes": "",
                "topology_role": "Auto",
                "layout_priority": 0,
                "preferred_root": False,
                "field_visibility": default_visibility(DEVICE_FIELD_DEFS, device=True),
                "custom_fields": [],
                "x": 0.0,
                "y": 0.0,
            }
        else:
            data = self._normalize_device(data)

        node = DeviceNode(data)
        node.set_display(self.canvas_display_profile, "canvas")
        self.scene.addItem(node)
        if pos is None:
            center = self.view.mapToScene(self.view.viewport().rect().center())
            offset = len(self.device_nodes()) * 14
            pos = center + QPointF(offset, offset)
        node.setPos(pos)
        node.data["x"] = float(node.pos().x())
        node.data["y"] = float(node.pos().y())
        self.scene.clearSelection()
        node.setSelected(True)
        self._mark_dirty()
        self._update_counts()
        return node

    def _create_link(self, node_a: DeviceNode, node_b: DeviceNode, data: dict[str, Any] | None = None) -> LinkEdge:
        data = self._normalize_link(data or {})
        edge = LinkEdge(node_a, node_b, data)
        edge.set_display(self.canvas_display_profile, "canvas")
        self.scene.addItem(edge)
        self.scene.clearSelection()
        edge.setSelected(True)
        self._mark_dirty()
        self._update_counts()
        return edge

    @staticmethod
    def _normalize_device(raw: dict[str, Any]) -> dict[str, Any]:
        dtype = text(first(raw, "device_type", "type", default="Switch")) or "Switch"
        status_raw = first(raw, "status", "active", default="Active")
        if isinstance(status_raw, bool):
            status = "Active" if status_raw else "Retired"
        else:
            status = text(status_raw) or "Active"
        return {
            "hostname": text(first(raw, "hostname", "name", default="UNNAMED")),
            "serial": text(first(raw, "serial", "s_n", "sn")),
            "loopback": text(first(raw, "loopback", "loopback_ip")),
            "program": text(raw.get("program")),
            "site": text(raw.get("site")),
            "room_closet": text(first(raw, "room_closet", "room", "closet")),
            "device_type": dtype if dtype in DEVICE_TYPES else dtype,
            "model": text(raw.get("model")),
            "status": status,
            "notes": text(raw.get("notes")),
            "topology_role": text(first(raw, "topology_role", "role", default="Auto")) or "Auto",
            "layout_priority": intish(first(raw, "layout_priority", "priority", default=0), 0),
            "preferred_root": boolish(first(raw, "preferred_root", "root", default=False)),
            "field_visibility": normalize_visibility(raw.get("field_visibility"), DEVICE_FIELD_DEFS, device=True),
            "custom_fields": normalize_custom_fields(raw.get("custom_fields", raw.get("extra_fields", []))),
            "x": float(first(raw, "x", default=0.0) or 0.0),
            "y": float(first(raw, "y", default=0.0) or 0.0),
        }

    @staticmethod
    def _normalize_link(raw: dict[str, Any]) -> dict[str, Any]:
        networks = raw.get("networks", raw.get("networks_carried", []))
        if isinstance(networks, str):
            networks = [x.strip() for x in networks.split(",") if x.strip()]
        if not isinstance(networks, list):
            networks = []
        status_raw = first(raw, "status", "active", default="Active")
        if isinstance(status_raw, bool):
            status = "Active" if status_raw else "Retired"
        else:
            status = text(status_raw) or "Active"
        return {
            "interface_a": text(first(raw, "interface_a", "a_interface", "port_a")),
            "interface_b": text(first(raw, "interface_b", "b_interface", "port_b")),
            "media": text(raw.get("media")),
            "speed": text(raw.get("speed")),
            "mode": text(raw.get("mode")),
            "status": status,
            "notes": text(raw.get("notes")),
            "networks": [text(x) for x in networks if text(x)],
            "next_hop_a_to_b": text(first(raw, "next_hop_a_to_b", "next_hop_a")),
            "next_hop_b_to_a": text(first(raw, "next_hop_b_to_a", "next_hop_b")),
            "show_next_hops": boolish(first(raw, "show_next_hops", "show_route_labels", default=False)),
            "field_visibility": normalize_visibility(raw.get("field_visibility"), LINK_FIELD_DEFS, device=False),
            "custom_fields": normalize_custom_fields(raw.get("custom_fields", raw.get("extra_fields", []))),
        }

    # ---------- Selection / editing ----------
    def _selection_changed(self) -> None:
        selected = self.scene.selectedItems()
        editable = None
        for item in selected:
            if isinstance(item, (DeviceNode, LinkEdge)):
                editable = item
                break
        self.inspector.set_item(editable)

    def _item_edited(self, item) -> None:  # noqa: ANN001
        self._mark_dirty()
        if isinstance(item, DeviceNode):
            for edge in item.links:
                edge.refresh_from_data()
        self._update_counts()

    def delete_selected(self) -> None:
        selected = list(self.scene.selectedItems())
        if not selected:
            return
        links_to_remove: set[LinkEdge] = set()
        nodes_to_remove: set[DeviceNode] = set()
        for item in selected:
            if isinstance(item, LinkEdge):
                links_to_remove.add(item)
            elif isinstance(item, DeviceNode):
                nodes_to_remove.add(item)
                links_to_remove.update(item.links)

        for edge in links_to_remove:
            edge.detach()
            self.scene.removeItem(edge)
        for node in nodes_to_remove:
            self.scene.removeItem(node)
        self.inspector.set_item(None)
        self._mark_dirty()
        self._update_counts()

    def _update_counts(self) -> None:
        self.count_label.setText(f"Devices: {len(self.device_nodes())}    Links: {len(self.link_edges())}")

    def _mark_dirty(self) -> None:
        self.dirty = True
        base = self.current_file.name if self.current_file else f"{APP_NAME} v{APP_VERSION}"
        if not self.windowTitle().startswith("*"):
            self.setWindowTitle(f"* {base}")

    def _mark_clean(self) -> None:
        self.dirty = False
        base = self.current_file.name if self.current_file else f"{APP_NAME} v{APP_VERSION}"
        self.setWindowTitle(base)

    # ---------- Validation ----------
    def validate_topology(self, for_export: bool = False) -> list[str]:
        warnings: list[str] = []
        hostnames = [text(n.data.get("hostname")) for n in self.device_nodes()]
        blanks = [h for h in hostnames if not h]
        if blanks:
            warnings.append(f"{len(blanks)} device(s) have a blank hostname.")

        seen: set[str] = set()
        duplicates: set[str] = set()
        for hostname in hostnames:
            key = hostname.upper()
            if key and key in seen:
                duplicates.add(hostname)
            seen.add(key)
        if duplicates:
            warnings.append("Duplicate hostnames: " + ", ".join(sorted(duplicates)))

        if for_export and not self.device_nodes():
            warnings.append("There are no devices to export.")
        return warnings

    # ---------- JSON persistence ----------
    def topology_payload(self) -> dict[str, Any]:
        devices = []
        for node in sorted(self.device_nodes(), key=lambda n: text(n.data.get("hostname")).upper()):
            d = dict(node.data)
            d["x"] = float(node.pos().x())
            d["y"] = float(node.pos().y())
            devices.append(d)

        links = []
        for edge in self.link_edges():
            row = dict(edge.data)
            row["hostname_a"] = text(edge.node_a.data.get("hostname"))
            row["hostname_b"] = text(edge.node_b.data.get("hostname"))
            links.append(row)

        return {
            "format": "nettopo",
            "version": APP_VERSION,
            "settings": {
                "canvas_display": self.canvas_display_profile,
                "export_display": self.export_display_profile,
            },
            "devices": devices,
            "links": links,
        }

    def save(self) -> None:
        warnings = self.validate_topology()
        if any("Duplicate hostnames" in w or "blank hostname" in w for w in warnings):
            QMessageBox.warning(self, "Topology validation", "\n".join(warnings))

        if self.current_file is None:
            filename, _ = QFileDialog.getSaveFileName(
                self,
                "Save topology",
                "topology.json",
                "NetTopo JSON (*.json);;All files (*.*)",
                options=QFileDialog.Option.DontUseNativeDialog,
            )
            if not filename:
                return
            self.current_file = Path(filename)

        try:
            self.current_file.write_text(json.dumps(self.topology_payload(), indent=2), encoding="utf-8")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Save failed", str(exc))
            return
        self._mark_clean()
        self.statusBar().showMessage(f"Saved {self.current_file}", 5000)

    def load(self) -> None:
        filename, _ = QFileDialog.getOpenFileName(
            self,
            "Open topology",
            "",
            "NetTopo JSON (*.json);;All files (*.*)",
            options=QFileDialog.Option.DontUseNativeDialog,
        )
        if not filename:
            return
        try:
            payload = json.loads(Path(filename).read_text(encoding="utf-8"))
            self.load_payload(payload)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Open failed", str(exc))
            return
        self.current_file = Path(filename)
        self._mark_clean()
        self.statusBar().showMessage(f"Opened {filename}", 5000)
        self.view.fit_all()

    def clear_topology(self) -> None:
        for edge in self.link_edges():
            edge.detach()
        self.scene.clear()
        self.inspector.set_item(None)
        self._update_counts()

    def load_payload(self, payload: dict[str, Any]) -> None:
        self.clear_topology()
        settings = payload.get("settings", {}) if isinstance(payload.get("settings", {}), dict) else {}
        canvas_profile = text(settings.get("canvas_display")) or self.canvas_display_profile
        export_profile = text(settings.get("export_display")) or self.export_display_profile
        self.canvas_display_profile = canvas_profile if canvas_profile in DISPLAY_PROFILES else "Compact"
        self.export_display_profile = export_profile if export_profile in DISPLAY_PROFILES else "Engineering"
        if hasattr(self, "canvas_display_combo"):
            self.canvas_display_combo.blockSignals(True)
            self.canvas_display_combo.setCurrentText(self.canvas_display_profile)
            self.canvas_display_combo.blockSignals(False)
        if hasattr(self, "export_display_combo"):
            self.export_display_combo.blockSignals(True)
            self.export_display_combo.setCurrentText(self.export_display_profile)
            self.export_display_combo.blockSignals(False)
        devices_raw = payload.get("devices", payload.get("nodes", [])) or []
        links_raw = payload.get("links", payload.get("connections", [])) or []

        by_hostname: dict[str, DeviceNode] = {}
        for raw in devices_raw:
            if not isinstance(raw, dict):
                continue
            d = self._normalize_device(raw)
            node = self.add_device(
                d.get("device_type", "Switch"),
                QPointF(float(d.get("x", 0.0)), float(d.get("y", 0.0))),
                d,
            )
            by_hostname[text(d.get("hostname")).upper()] = node

        for raw in links_raw:
            if not isinstance(raw, dict):
                continue
            a_name = text(first(raw, "hostname_a", "a", "source", "from"))
            b_name = text(first(raw, "hostname_b", "b", "target", "to"))
            a = by_hostname.get(a_name.upper())
            b = by_hostname.get(b_name.upper())
            if a is None or b is None or a is b:
                continue
            self._create_link(a, b, raw)

        self.scene.clearSelection()
        self.inspector.set_item(None)
        self._update_counts()
        self.dirty = False

    # ---------- Export-layout engine ----------
    def _adjacency(self, nodes: Iterable[DeviceNode], links: Iterable[LinkEdge]) -> dict[DeviceNode, set[DeviceNode]]:
        adjacency: dict[DeviceNode, set[DeviceNode]] = {n: set() for n in nodes}
        for edge in links:
            if edge.node_a in adjacency and edge.node_b in adjacency:
                adjacency[edge.node_a].add(edge.node_b)
                adjacency[edge.node_b].add(edge.node_a)
        return adjacency

    def _connected_components(self, nodes: list[DeviceNode], adjacency: dict[DeviceNode, set[DeviceNode]]) -> list[list[DeviceNode]]:
        remaining = set(nodes)
        components: list[list[DeviceNode]] = []
        while remaining:
            start = next(iter(remaining))
            queue = [start]
            comp: list[DeviceNode] = []
            remaining.remove(start)
            while queue:
                node = queue.pop()
                comp.append(node)
                for neighbor in adjacency[node]:
                    if neighbor in remaining:
                        remaining.remove(neighbor)
                        queue.append(neighbor)
            components.append(comp)
        components.sort(key=lambda c: (-len(c), min(text(n.data.get("hostname")) for n in c)))
        return components

    def _root_for_component(self, comp: list[DeviceNode], adjacency: dict[DeviceNode, set[DeviceNode]]) -> DeviceNode:
        preferred = [n for n in comp if boolish(n.data.get("preferred_root"))]
        pool = preferred if preferred else comp

        explicit = [n for n in pool if intish(n.data.get("layout_priority"), 0) > 0]
        if explicit:
            return min(
                explicit,
                key=lambda n: (
                    intish(n.data.get("layout_priority"), 999),
                    ROLE_RANK.get(text(n.data.get("topology_role")), 99),
                    -len(adjacency[n]),
                    text(n.data.get("hostname")).upper(),
                ),
            )
        if preferred:
            return min(
                preferred,
                key=lambda n: (
                    ROLE_RANK.get(text(n.data.get("topology_role")), 99),
                    -len(adjacency[n]),
                    text(n.data.get("hostname")).upper(),
                ),
            )
        return min(
            comp,
            key=lambda n: (
                ROLE_RANK.get(text(n.data.get("topology_role")), 99),
                -len(adjacency[n]),
                text(n.data.get("hostname")).upper(),
            ),
        )

    def _component_layout(self, comp: list[DeviceNode], adjacency: dict[DeviceNode, set[DeviceNode]]) -> ComponentLayout:
        root = self._root_for_component(comp, adjacency)
        dist: dict[DeviceNode, int] = {root: 0}
        queue = deque([root])
        while queue:
            current = queue.popleft()
            for neighbor in sorted(adjacency[current], key=lambda n: text(n.data.get("hostname")).upper()):
                if neighbor not in dist:
                    dist[neighbor] = dist[current] + 1
                    queue.append(neighbor)

        max_level = max(dist.values(), default=0)
        levels: list[list[DeviceNode]] = []
        for level in range(max_level + 1):
            members = [n for n in comp if dist.get(n, 0) == level]
            members.sort(
                key=lambda n: (
                    intish(n.data.get("layout_priority"), 0) or 999,
                    ROLE_RANK.get(text(n.data.get("topology_role")), 99),
                    text(n.data.get("hostname")).upper(),
                )
            )
            levels.append(members)
        return ComponentLayout(comp, root, levels)

    def compute_export_positions(self) -> dict[DeviceNode, QPointF]:
        nodes = self.device_nodes()
        links = self.link_edges()
        adjacency = self._adjacency(nodes, links)
        components = self._connected_components(nodes, adjacency)

        result: dict[DeviceNode, QPointF] = {}
        component_gap = 440.0
        x_cursor = 0.0

        # Use the selected export profile to reserve enough room for information-rich cards.
        size_cache: dict[DeviceNode, tuple[float, float]] = {}
        for node in nodes:
            old_profile, old_context = node.display_profile, node.display_context
            node.display_profile = self.export_display_profile
            node.display_context = "export"
            size_cache[node] = node.visual_size()
            node.display_profile, node.display_context = old_profile, old_context

        for comp in components:
            layout = self._component_layout(comp, adjacency)
            max_w = max((size_cache[n][0] for n in comp), default=NODE_W)
            x_spacing = max_w + 110.0
            widest = max((len(level) for level in layout.levels), default=1)
            width = max(440.0, (widest - 1) * x_spacing + max_w + 150.0)
            center_x = x_cursor + width / 2
            y_cursor = 90.0
            for level in layout.levels:
                if not level:
                    continue
                max_h = max(size_cache[n][1] for n in level)
                row_width = (len(level) - 1) * x_spacing
                start_x = center_x - row_width / 2
                row_center_y = y_cursor + max_h / 2
                for i, node in enumerate(level):
                    result[node] = QPointF(start_x + i * x_spacing, row_center_y)
                y_cursor += max_h + 105.0
            x_cursor += width + component_gap
        return result

    def _export_scene(self) -> QGraphicsScene:
        export = QGraphicsScene()
        export.setBackgroundBrush(QBrush(QColor("white")))
        positions = self.compute_export_positions()
        clone_map: dict[DeviceNode, DeviceNode] = {}

        for source, pos in positions.items():
            clone = DeviceNode(dict(source.data))
            clone.set_display(self.export_display_profile, "export")
            clone.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, False)
            clone.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
            export.addItem(clone)
            clone.setPos(pos)
            clone_map[source] = clone

        for edge in self.link_edges():
            if edge.node_a not in clone_map or edge.node_b not in clone_map:
                continue
            clone_edge = LinkEdge(clone_map[edge.node_a], clone_map[edge.node_b], dict(edge.data))
            clone_edge.set_display(self.export_display_profile, "export")
            clone_edge.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, False)
            export.addItem(clone_edge)

        title = QGraphicsSimpleTextItem(self._export_title())
        f = QFont()
        f.setPointSize(16)
        f.setBold(True)
        title.setFont(f)
        title.setBrush(QBrush(QColor("#1f2933")))
        export.addItem(title)
        content = export.itemsBoundingRect()
        title.setPos(content.left(), max(-60.0, content.top() - 50.0))
        return export

    def _export_title(self) -> str:
        if self.current_file:
            return self.current_file.stem.replace("_", " ")
        return "Network Physical Topology"

    def _component_summary(self) -> tuple[int, list[int]]:
        nodes = self.device_nodes()
        adjacency = self._adjacency(nodes, self.link_edges())
        components = self._connected_components(nodes, adjacency) if nodes else []
        return len(components), [len(c) for c in components]

    def _confirm_export_warnings(self) -> bool:
        warnings = self.validate_topology(for_export=True)
        if not self.device_nodes():
            QMessageBox.warning(self, "Nothing to export", "Add at least one device first.")
            return False

        component_count, sizes = self._component_summary()
        if component_count > 1:
            warnings.append(
                f"Topology contains {component_count} disconnected physical groups "
                f"(sizes: {', '.join(map(str, sizes))}). They will be laid out separately; no links will be invented."
            )
        if warnings:
            response = QMessageBox.question(
                self,
                "Export validation",
                "\n\n".join(warnings) + "\n\nContinue with export?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            return response == QMessageBox.StandardButton.Yes
        return True

    def preview_export_layout(self) -> None:
        if not self._confirm_export_warnings():
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Clean Export Preview")
        dialog.resize(1180, 760)
        layout = QVBoxLayout(dialog)
        info = QLabel(
            "This preview uses the export layout, not your working canvas positions. "
            f"Preferred Root / Layout Priority guide the hierarchy; disconnected groups stay separate. "
            f"Export display profile: {self.export_display_profile}."
        )
        info.setWordWrap(True)
        layout.addWidget(info)
        scene = self._export_scene()
        view = TopologyView(scene, dialog)
        layout.addWidget(view, 1)
        buttons = QHBoxLayout()
        buttons.addStretch(1)
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(dialog.accept)
        buttons.addWidget(close_btn)
        layout.addLayout(buttons)
        dialog.show()
        view.fit_all()
        dialog.exec()

    def export_pdf(self) -> None:
        if not self._confirm_export_warnings():
            return
        filename, _ = QFileDialog.getSaveFileName(
            self,
            "Export clean PDF",
            "topology.pdf",
            "PDF (*.pdf)",
            options=QFileDialog.Option.DontUseNativeDialog,
        )
        if not filename:
            return
        if not filename.lower().endswith(".pdf"):
            filename += ".pdf"

        scene = self._export_scene()
        rect = scene.itemsBoundingRect().adjusted(-60, -60, 60, 60)
        writer = QPdfWriter(filename)
        writer.setResolution(300)
        writer.setPageSize(QPageSize(QPageSize.PageSizeId.A3))
        writer.setPageOrientation(QPageLayout.Orientation.Landscape)
        writer.setTitle(self._export_title())
        painter = QPainter(writer)
        try:
            target = QRectF(writer.pageLayout().paintRectPixels(writer.resolution()))
            target = target.adjusted(40, 40, -40, -40)
            scene.render(painter, target, rect, Qt.AspectRatioMode.KeepAspectRatio)
        finally:
            painter.end()
        self.statusBar().showMessage(f"Exported clean PDF: {filename}", 7000)

    def export_svg(self) -> None:
        if not self._confirm_export_warnings():
            return
        filename, _ = QFileDialog.getSaveFileName(
            self,
            "Export clean SVG",
            "topology.svg",
            "SVG (*.svg)",
            options=QFileDialog.Option.DontUseNativeDialog,
        )
        if not filename:
            return
        if not filename.lower().endswith(".svg"):
            filename += ".svg"

        scene = self._export_scene()
        rect = scene.itemsBoundingRect().adjusted(-60, -60, 60, 60)
        aligned = rect.toAlignedRect()
        generator = QSvgGenerator()
        generator.setFileName(filename)
        generator.setTitle(self._export_title())
        generator.setDescription(f"Generated by {APP_NAME} v{APP_VERSION}")
        generator.setSize(QSize(max(1, aligned.width()), max(1, aligned.height())))
        generator.setViewBox(aligned)
        painter = QPainter(generator)
        try:
            scene.render(painter, QRectF(aligned), rect, Qt.AspectRatioMode.KeepAspectRatio)
        finally:
            painter.end()
        self.statusBar().showMessage(
            f"Exported clean SVG: {filename} (vector format; useful for Visio import)", 7000
        )

    def export_data_json(self) -> None:
        filename, _ = QFileDialog.getSaveFileName(
            self,
            "Export complete topology data",
            "topology_data.json",
            "JSON (*.json);;All files (*.*)",
            options=QFileDialog.Option.DontUseNativeDialog,
        )
        if not filename:
            return
        if not filename.lower().endswith(".json"):
            filename += ".json"
        try:
            Path(filename).write_text(json.dumps(self.topology_payload(), indent=2), encoding="utf-8")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Data export failed", str(exc))
            return
        self.statusBar().showMessage(f"Exported complete topology data: {filename}", 7000)

    @staticmethod
    def _visio_device_text(data: dict[str, Any], profile: str) -> str:
        hostname = text(data.get("hostname")) or "UNNAMED"
        dtype = text(data.get("device_type")) or "Device"
        if profile == "Compact":
            detail = " • ".join(x for x in (text(data.get("model")), text(data.get("room_closet"))) if x)
            return f"{hostname}\n{detail or dtype}"
        rows = device_display_rows(data, profile, "export")
        body = "\n".join(f"{label}: {value}" for label, value in rows)
        return f"{hostname}\n{body}" if body else hostname

    @staticmethod
    def _all_shape_data(data: dict[str, Any], field_defs: list[tuple[str, str]]) -> list[tuple[str, str]]:
        rows: list[tuple[str, str]] = []
        if "hostname" in data and text(data.get("hostname")):
            rows.append(("Hostname", text(data.get("hostname"))))
        for key, label in field_defs:
            value = display_value(data.get(key))
            if value:
                rows.append((label, value))
        for custom in normalize_custom_fields(data.get("custom_fields", [])):
            if text(custom.get("name")):
                rows.append((text(custom.get("name")), display_value(custom.get("value"))))
        return rows

    @staticmethod
    def _add_visio_shape_data(shape, rows: list[tuple[str, str]]) -> None:  # noqa: ANN001
        VIS_SECTION_PROP = 243
        try:
            if not bool(shape.SectionExists(VIS_SECTION_PROP, 0)):
                shape.AddSection(VIS_SECTION_PROP)
        except Exception:
            try:
                shape.AddSection(VIS_SECTION_PROP)
            except Exception:
                pass
        used: set[str] = set()
        for label, value in rows:
            row_name = safe_visio_row_name(label, used)
            try:
                shape.AddNamedRow(VIS_SECTION_PROP, row_name, 0)
            except Exception:
                continue
            try:
                shape.CellsU(f"Prop.{row_name}.Label").FormulaU = visio_string(label)
                shape.CellsU(f"Prop.{row_name}.Value").FormulaU = visio_string(value)
                shape.CellsU(f"Prop.{row_name}.Type").FormulaU = "0"
            except Exception:
                pass

    def export_visio(self) -> None:
        if sys.platform != "win32":
            QMessageBox.information(
                self,
                "Visio export",
                "Native .vsdx export is available on Windows when desktop Microsoft Visio and pywin32 are installed. "
                "PDF/SVG export remains available on other platforms.",
            )
            return
        if not self._confirm_export_warnings():
            return
        try:
            import win32com.client  # type: ignore
        except Exception:
            QMessageBox.warning(
                self,
                "Visio export dependency",
                "Native Visio export needs pywin32 in addition to desktop Microsoft Visio.\n\n"
                "Install it with:\n    pip install pywin32",
            )
            return

        filename, _ = QFileDialog.getSaveFileName(
            self,
            "Export editable Microsoft Visio drawing",
            "topology.vsdx",
            "Visio Drawing (*.vsdx);;All files (*.*)",
            options=QFileDialog.Option.DontUseNativeDialog,
        )
        if not filename:
            return
        if not filename.lower().endswith(".vsdx"):
            filename += ".vsdx"

        visio = None
        doc = None
        try:
            visio = win32com.client.DispatchEx("Visio.Application")
            visio.Visible = False
            doc = visio.Documents.Add("")
            page = doc.Pages.Item(1)
            try:
                page.Name = self._export_title()[:30]
            except Exception:
                pass
            # Page-level routing default: right-angle.
            try:
                page.PageSheet.CellsU("RouteStyle").FormulaU = "1"
            except Exception:
                pass

            positions = self.compute_export_positions()
            if not positions:
                raise RuntimeError("No devices to export.")

            # Convert the Qt drawing coordinate system into Visio page inches.
            scale = 1.0 / 105.0
            min_x = min(pos.x() for pos in positions.values())
            max_y = max(pos.y() for pos in positions.values())
            shape_map: dict[DeviceNode, Any] = {}
            max_right = 0.0
            max_top = 0.0

            for node, pos in positions.items():
                old_profile, old_context = node.display_profile, node.display_context
                node.display_profile = self.export_display_profile
                node.display_context = "export"
                w_px, h_px = node.visual_size()
                node.display_profile, node.display_context = old_profile, old_context

                width = max(1.65, w_px * scale)
                height = max(0.78, h_px * scale)
                cx = 1.0 + (pos.x() - min_x) * scale + width / 2
                cy = 1.0 + (max_y - pos.y()) * scale + height / 2
                left, right = cx - width / 2, cx + width / 2
                bottom, top = cy - height / 2, cy + height / 2
                shape = page.DrawRectangle(left, bottom, right, top)
                shape.Text = self._visio_device_text(node.data, self.export_display_profile)
                shape_map[node] = shape
                max_right = max(max_right, right)
                max_top = max(max_top, top)

                try:
                    shape.CellsU("Rounding").FormulaU = "0.08 in"
                except Exception:
                    pass
                try:
                    shape.CellsU("FillForegnd").FormulaU = "RGB(235,239,244)"
                    shape.CellsU("LineColor").FormulaU = "RGB(76,86,106)"
                    shape.CellsU("LineWeight").FormulaU = "1.2 pt"
                    shape.CellsU("Char.Size").FormulaU = "8 pt"
                except Exception:
                    pass
                self._add_visio_shape_data(shape, self._all_shape_data(node.data, DEVICE_FIELD_DEFS))

            for edge in self.link_edges():
                a_shape = shape_map.get(edge.node_a)
                b_shape = shape_map.get(edge.node_b)
                if a_shape is None or b_shape is None:
                    continue
                connector = page.Drop(visio.ConnectorToolDataObject, 0, 0)
                try:
                    connector.CellsU("BeginX").GlueTo(a_shape.CellsU("PinX"))
                    connector.CellsU("EndX").GlueTo(b_shape.CellsU("PinX"))
                except Exception:
                    # Fallback to fixed endpoints if dynamic glue is unavailable.
                    connector.CellsU("BeginX").FormulaU = a_shape.CellsU("PinX").FormulaU
                    connector.CellsU("BeginY").FormulaU = a_shape.CellsU("PinY").FormulaU
                    connector.CellsU("EndX").FormulaU = b_shape.CellsU("PinX").FormulaU
                    connector.CellsU("EndY").FormulaU = b_shape.CellsU("PinY").FormulaU
                try:
                    connector.CellsU("ShapeRouteStyle").FormulaU = "1"
                except Exception:
                    pass

                label_rows = link_display_rows(edge.data, self.export_display_profile, "export")
                bits = []
                ia, ib = text(edge.data.get("interface_a")), text(edge.data.get("interface_b"))
                a_host = text(edge.node_a.data.get("hostname")) or "Device A"
                b_host = text(edge.node_b.data.get("hostname")) or "Device B"
                if ia or ib:
                    bits.append(f"{a_host} • {ia or '?'} ↔ {b_host} • {ib or '?'}")
                if self.export_display_profile == "Compact":
                    summary = " • ".join(x for x in (text(edge.data.get("speed")), text(edge.data.get("media")), text(edge.data.get("mode"))) if x)
                    if summary:
                        bits.append(summary)
                else:
                    bits.extend(f"{label}: {value}" for label, value in label_rows)
                connector.Text = "\n".join(bits)

                link_rows = [
                    ("Hostname A", text(edge.node_a.data.get("hostname"))),
                    ("Hostname B", text(edge.node_b.data.get("hostname"))),
                ] + self._all_shape_data(edge.data, LINK_FIELD_DEFS)
                self._add_visio_shape_data(connector, link_rows)

            try:
                page.PageSheet.CellsU("PageWidth").FormulaU = f"{max_right + 1.0} in"
                page.PageSheet.CellsU("PageHeight").FormulaU = f"{max_top + 1.0} in"
            except Exception:
                pass

            doc.SaveAs(str(Path(filename).resolve()))
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Visio export failed", str(exc))
            return
        finally:
            if doc is not None:
                try:
                    doc.Close()
                except Exception:
                    pass
            if visio is not None:
                try:
                    visio.Quit()
                except Exception:
                    pass

        self.statusBar().showMessage(f"Exported editable Visio drawing: {filename}", 8000)
        QMessageBox.information(
            self,
            "Visio export complete",
            "The .vsdx contains editable native device shapes, text, and dynamic connectors. "
            "Connection labels explicitly identify each hostname/interface endpoint. "
            "All built-in and custom engineering fields are also written into Visio Shape Data, even when hidden from the drawing, "
            "so engineers can replace imagery or add/edit text in Visio without losing the underlying topology data.",
        )

    # ---------- Demo ----------
    def load_demo(self) -> None:
        payload = {
            "version": APP_VERSION,
            "devices": [
                {
                    "hostname": "CORE-01", "device_type": "Switch", "model": "C9500",
                    "room_closet": "MDF", "topology_role": "Core", "preferred_root": True,
                    "layout_priority": 1, "status": "Active", "x": 0, "y": -120,
                    "custom_fields": [{"name": "Data WAN", "value": "158.186.15.1", "show_canvas": False, "show_export": True}],
                },
                {
                    "hostname": "DIST-01", "device_type": "Switch", "model": "C9300",
                    "room_closet": "IDF-A", "topology_role": "Distribution",
                    "status": "Active", "x": -240, "y": 80,
                },
                {
                    "hostname": "DIST-02", "device_type": "Switch", "model": "C9300",
                    "room_closet": "IDF-B", "topology_role": "Distribution",
                    "status": "Active", "x": 260, "y": 70,
                },
                {
                    "hostname": "ACC-01", "device_type": "Switch", "model": "C9300",
                    "room_closet": "IDF-A", "topology_role": "Access",
                    "status": "Active", "x": -350, "y": 300,
                },
                {
                    "hostname": "ACC-02", "device_type": "Switch", "model": "C9300",
                    "room_closet": "IDF-A", "topology_role": "Access",
                    "status": "Active", "x": -100, "y": 330,
                },
            ],
            "links": [
                {"hostname_a": "CORE-01", "interface_a": "Te1/0/1", "hostname_b": "DIST-01", "interface_b": "Te1/1/1", "speed": "10G", "media": "Fiber - SM", "mode": "Trunk"},
                {"hostname_a": "CORE-01", "interface_a": "Te1/0/2", "hostname_b": "DIST-02", "interface_b": "Te1/1/1", "speed": "10G", "media": "Fiber - SM", "mode": "Trunk"},
                {"hostname_a": "DIST-01", "interface_a": "Te1/0/1", "hostname_b": "ACC-01", "interface_b": "Te1/1/1", "speed": "10G", "media": "Fiber - MM", "mode": "Trunk"},
                {"hostname_a": "DIST-01", "interface_a": "Te1/0/2", "hostname_b": "ACC-02", "interface_b": "Te1/1/1", "speed": "10G", "media": "Fiber - MM", "mode": "Trunk"},
            ],
        }
        self.load_payload(payload)
        self.current_file = None
        self._mark_dirty()
        self.view.fit_all()
        self.statusBar().showMessage("Demo topology loaded. Canvas placement is intentionally freeform; PDF/SVG export will reflow it.", 7000)

    # ---------- Window close ----------
    def closeEvent(self, event) -> None:  # noqa: ANN001, N802
        if self.dirty:
            response = QMessageBox.question(
                self,
                "Unsaved topology",
                "Close without saving your current topology?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if response != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
        event.accept()


def apply_app_style(app: QApplication) -> None:
    """Apply v0.4's dark application chrome without recoloring the topology workspace."""
    # Fusion gives Qt-owned controls predictable cross-platform contrast.
    # Device nodes, links, and the canvas background are painted explicitly by
    # DeviceNode / LinkEdge / TopologyScene and therefore retain the v0.2 look.
    app.setStyle("Fusion")

    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#1d2128"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#f4f6f8"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#272c34"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#303640"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#111419"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#f4f6f8"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#2a3038"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#f4f6f8"))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#3b82f6"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor("#9aa4b2"))

    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, QColor("#8b949f"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, QColor("#8b949f"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, QColor("#8b949f"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Base, QColor("#22262d"))
    app.setPalette(palette)

    app.setStyleSheet(
        r"""
        /* ---------- Application shell ---------- */
        QMainWindow,
        QDialog,
        QMessageBox {
            background-color: #1d2128;
            color: #f4f6f8;
        }

        QWidget {
            color: #f4f6f8;
        }

        /* ---------- Top menu ---------- */
        QMenuBar {
            background-color: #171a1f;
            color: #f4f6f8;
            border-bottom: 1px solid #343b45;
            padding: 2px 4px;
        }
        QMenuBar::item {
            background: transparent;
            color: #f4f6f8;
            padding: 6px 10px;
            border-radius: 3px;
        }
        QMenuBar::item:selected {
            background-color: #303640;
            color: #ffffff;
        }
        QMenuBar::item:pressed {
            background-color: #3a4350;
            color: #ffffff;
        }

        QMenu {
            background-color: #20252c;
            color: #f4f6f8;
            border: 1px solid #444c58;
            padding: 5px;
        }
        QMenu::item {
            color: #f4f6f8;
            background: transparent;
            padding: 6px 28px 6px 24px;
            border-radius: 3px;
        }
        QMenu::item:selected {
            background-color: #315b96;
            color: #ffffff;
        }
        QMenu::item:disabled {
            color: #737d89;
        }
        QMenu::separator {
            height: 1px;
            background: #414955;
            margin: 5px 8px;
        }

        /* ---------- Main toolbar ---------- */
        QToolBar {
            background-color: #20252c;
            color: #f4f6f8;
            border: 0;
            border-bottom: 1px solid #343b45;
            spacing: 5px;
            padding: 5px 7px;
        }
        QToolBar::separator {
            background: #49515d;
            width: 1px;
            margin: 5px 6px;
        }
        QToolButton {
            background-color: transparent;
            color: #f4f6f8;
            border: 1px solid transparent;
            border-radius: 4px;
            padding: 6px 9px;
        }
        QToolButton:hover {
            background-color: #303640;
            border-color: #454e5a;
            color: #ffffff;
        }
        QToolButton:pressed {
            background-color: #252a31;
            color: #ffffff;
        }
        QToolButton:checked {
            background-color: #315b96;
            border-color: #4f83c8;
            color: #ffffff;
        }
        QToolButton:disabled {
            color: #737d89;
        }

        /* ---------- Dock panels ---------- */
        QDockWidget {
            background-color: #20252c;
            color: #f4f6f8;
            border: 1px solid #343b45;
        }
        QDockWidget::title {
            background-color: #171a1f;
            color: #ffffff;
            border-bottom: 1px solid #3b434e;
            padding: 8px 9px;
            font-weight: 700;
        }
        QDockWidget QWidget,
        QStackedWidget,
        QScrollArea,
        QScrollArea > QWidget > QWidget {
            background-color: #20252c;
            color: #f4f6f8;
        }

        QLabel,
        QCheckBox {
            color: #eef1f5;
            background: transparent;
        }
        QFrame {
            color: #46505c;
        }

        /* ---------- Buttons ---------- */
        QPushButton {
            background-color: #2d333c;
            color: #ffffff;
            border: 1px solid #4b5563;
            border-radius: 4px;
            padding: 7px 11px;
        }
        QPushButton:hover {
            background-color: #39414c;
            border-color: #657181;
        }
        QPushButton:pressed {
            background-color: #252a31;
        }
        QPushButton:default {
            border: 1px solid #5793e6;
            background-color: #315b96;
        }
        QPushButton:disabled {
            background-color: #242930;
            color: #737d89;
            border-color: #353c46;
        }

        /* ---------- Form fields ---------- */
        QLineEdit,
        QComboBox,
        QSpinBox,
        QTextEdit {
            background-color: #292f37;
            color: #ffffff;
            border: 1px solid #505a67;
            border-radius: 4px;
            padding: 5px;
            selection-background-color: #3b82f6;
            selection-color: #ffffff;
        }
        QLineEdit:hover,
        QComboBox:hover,
        QSpinBox:hover,
        QTextEdit:hover {
            border-color: #6a7687;
        }
        QLineEdit:focus,
        QComboBox:focus,
        QSpinBox:focus,
        QTextEdit:focus {
            border: 1px solid #68a7ff;
            background-color: #2d343d;
        }
        QLineEdit[readOnly="true"] {
            background-color: #232830;
            color: #c9d1da;
            border-color: #414a55;
        }
        QLineEdit:disabled,
        QComboBox:disabled,
        QSpinBox:disabled,
        QTextEdit:disabled {
            background-color: #22262d;
            color: #858f9b;
            border-color: #373e48;
        }

        /* Editable combo boxes have an internal line edit. */
        QComboBox QLineEdit {
            background-color: transparent;
            color: #ffffff;
            border: 0;
            padding: 0;
        }
        QComboBox::drop-down {
            background-color: #343b45;
            border: 0;
            border-left: 1px solid #505a67;
            width: 24px;
        }
        QComboBox::drop-down:hover {
            background-color: #414a55;
        }
        QComboBox QAbstractItemView {
            background-color: #242a31;
            color: #ffffff;
            border: 1px solid #596574;
            outline: 0;
            selection-background-color: #315b96;
            selection-color: #ffffff;
            padding: 3px;
        }

        QSpinBox::up-button,
        QSpinBox::down-button {
            background-color: #343b45;
            border-left: 1px solid #505a67;
            width: 18px;
        }
        QSpinBox::up-button:hover,
        QSpinBox::down-button:hover {
            background-color: #414a55;
        }

        /* ---------- Check boxes ---------- */
        QCheckBox {
            spacing: 7px;
        }

        /* ---------- Status bar ---------- */
        QStatusBar {
            background-color: #171a1f;
            color: #e9edf2;
            border-top: 1px solid #343b45;
        }
        QStatusBar QLabel {
            color: #e9edf2;
            background: transparent;
        }
        QStatusBar::item {
            border: 0;
        }

        /* ---------- Scroll bars ---------- */
        QScrollBar:vertical {
            background: #1b1f25;
            width: 13px;
            margin: 0;
        }
        QScrollBar::handle:vertical {
            background: #4a5360;
            min-height: 28px;
            border-radius: 5px;
            margin: 2px;
        }
        QScrollBar::handle:vertical:hover {
            background: #606b79;
        }
        QScrollBar::add-line:vertical,
        QScrollBar::sub-line:vertical {
            height: 0;
        }
        QScrollBar::add-page:vertical,
        QScrollBar::sub-page:vertical {
            background: transparent;
        }

        QScrollBar:horizontal {
            background: #1b1f25;
            height: 13px;
            margin: 0;
        }
        QScrollBar::handle:horizontal {
            background: #4a5360;
            min-width: 28px;
            border-radius: 5px;
            margin: 2px;
        }
        QScrollBar::handle:horizontal:hover {
            background: #606b79;
        }
        QScrollBar::add-line:horizontal,
        QScrollBar::sub-line:horizontal {
            width: 0;
        }
        QScrollBar::add-page:horizontal,
        QScrollBar::sub-page:horizontal {
            background: transparent;
        }

        /* ---------- Dialog/list support ---------- */
        QAbstractItemView {
            background-color: #242a31;
            color: #f4f6f8;
            alternate-background-color: #2b313a;
            selection-background-color: #315b96;
            selection-color: #ffffff;
            border: 1px solid #4a5360;
        }

        QTableWidget {
            background-color: #242a31;
            color: #f4f6f8;
            gridline-color: #46505c;
            border: 1px solid #4a5360;
        }
        QHeaderView::section {
            background-color: #303640;
            color: #ffffff;
            border: 0;
            border-right: 1px solid #46505c;
            border-bottom: 1px solid #46505c;
            padding: 5px;
            font-weight: 600;
        }
        QToolTip {
            background-color: #111419;
            color: #ffffff;
            border: 1px solid #66717f;
            padding: 4px;
        }

        /* Do NOT assign a background to QGraphicsView or its viewport here.
           TopologyScene.drawBackground() owns the workspace appearance. */
        QGraphicsView {
            border: 1px solid #39414c;
        }
        """
    )


def apply_windows_dark_titlebar(window: QMainWindow) -> None:
    """Ask Windows 10/11 to use a dark native title bar; harmless elsewhere."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        hwnd = int(window.winId())
        dwm = ctypes.windll.dwmapi
        enabled = ctypes.c_int(1)

        # 20 is DWMWA_USE_IMMERSIVE_DARK_MODE on current Windows builds;
        # older supported builds used 19. Try both without making either fatal.
        result = dwm.DwmSetWindowAttribute(
            hwnd, 20, ctypes.byref(enabled), ctypes.sizeof(enabled)
        )
        if result != 0:
            dwm.DwmSetWindowAttribute(
                hwnd, 19, ctypes.byref(enabled), ctypes.sizeof(enabled)
            )

        # Windows 11: explicitly keep the caption itself dark with white text.
        def colorref(hex_color: str) -> int:
            value = hex_color.lstrip("#")
            r, g, b = (int(value[i:i + 2], 16) for i in (0, 2, 4))
            return r | (g << 8) | (b << 16)

        caption = ctypes.c_int(colorref("#171a1f"))
        caption_text = ctypes.c_int(colorref("#ffffff"))
        dwm.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(caption), ctypes.sizeof(caption))
        dwm.DwmSetWindowAttribute(hwnd, 36, ctypes.byref(caption_text), ctypes.sizeof(caption_text))
    except Exception:
        # Theme support varies by Windows build; the Qt UI remains fully dark
        # even when native-title-bar theming is unavailable.
        pass


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    apply_app_style(app)
    window = MainWindow()
    window.show()
    apply_windows_dark_titlebar(window)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())

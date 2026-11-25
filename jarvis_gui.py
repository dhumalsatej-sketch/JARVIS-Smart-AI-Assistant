"""J.A.R.V.I.S. animated HUD interface.

Place jarvis_gui.py and jarvis_hud_background.png beside jarvis.py.
Run with: python jarvis_gui.py
"""

import sys
import os
import subprocess
import threading
import datetime
import math
import time
import html
import re

import psutil
from PyQt5.QtCore import Qt, QTimer, pyqtSignal, QPointF, QRectF
from PyQt5.QtGui import QPixmap, QPainter, QColor, QFont, QPen, QFontMetrics, QRadialGradient, QBrush, QImage, QTextCursor
from PyQt5.QtWidgets import QApplication, QWidget, QLabel, QTextBrowser

import jarvis

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BACKGROUND_PATH = os.path.join(BASE_DIR, "jarvis_hud_background.png")
REF_W, REF_H = 960.0, 540.0
CYAN = QColor(69, 239, 255)
PALE_CYAN = QColor(164, 250, 255)
GREEN = QColor(100, 255, 197)


class ShadowLabel(QLabel):
    """Speech caption with a soft, circular dark fade and no visible border."""

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)
        painter.setFont(self.font())

        # A radial gradient makes a soft circular dark area behind speech text.
        # The gradient fades to transparent at the edges; there is no outline.
        center = QPointF(self.width() / 2.0, self.height() / 2.0)
        radius = min(self.width(), self.height()) * 0.54
        fade = QRadialGradient(center, max(1.0, radius))
        fade.setColorAt(0.00, QColor(0, 5, 14, 190))
        fade.setColorAt(0.48, QColor(0, 5, 14, 145))
        fade.setColorAt(0.78, QColor(0, 5, 14, 64))
        fade.setColorAt(1.00, QColor(0, 5, 14, 0))
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(fade))
        inset = max(1.0, (min(self.width(), self.height()) * 0.025))
        painter.drawEllipse(self.rect().adjusted(int(inset), int(inset), -int(inset), -int(inset)))

        text = self.text()
        if text:
            # Keep text away from the ellipse edge so wrapped words remain readable.
            margin_x = max(15, int(self.width() * 0.16))
            margin_y = max(12, int(self.height() * 0.14))
            text_rect = self.rect().adjusted(margin_x, margin_y, -margin_x, -margin_y)
            flags = self.alignment()
            if self.wordWrap():
                flags |= Qt.TextWordWrap

            # A small text shadow provides contrast without drawing a panel border.
            shadow = QColor(0, 0, 0, 230)
            for dx, dy in ((-1, 0), (1, 0), (0, -1), (0, 1), (1, 2)):
                painter.setPen(shadow)
                painter.drawText(text_rect.translated(dx, dy), flags, text)

            painter.setPen(QColor("#8DEEFF"))
            painter.drawText(text_rect, flags, text)

        painter.end()


class CommandPanel(QWidget):
    """Compact cyan HUD panel showing the latest recognized user command."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.command_text = "Waiting for command..."
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def set_command(self, command):
        self.command_text = " ".join(str(command).split()).strip() or "Waiting for command..."
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)

        panel = self.rect().adjusted(0, 0, -1, -1)
        painter.setPen(QPen(QColor(40, 220, 255, 150), max(1.0, self.height() / 64.0)))
        painter.setBrush(QColor(2, 9, 18, 250))
        painter.drawRoundedRect(panel, 7.0, 7.0)

        # Geometry is based on a compact 260 x 66 reference panel.
        # The font scales with the panel so the text remains balanced.
        scale = max(0.85, min(self.width() / 260.0, self.height() / 66.0))
        title_font = QFont("Consolas")
        title_font.setBold(True)
        title_font.setPointSizeF(max(6.0, 6.9 * scale))
        painter.setFont(title_font)
        painter.setPen(QColor(74, 239, 255, 245))
        painter.drawText(int(round(12 * scale)), int(round(34 * scale)), "USER COMMAND")

        line_y = int(43 * scale)
        painter.setPen(QPen(QColor(40, 220, 255, 180), 1.0))
        painter.drawLine(12, line_y, max(12, self.width() - 12), line_y)

        command_font = QFont("Consolas")
        command_font.setBold(True)
        command_font.setPointSizeF(max(6.0, 7.0 * scale))
        painter.setFont(command_font)
        painter.setPen(QColor(83, 255, 214, 255))
        text_rect = self.rect().adjusted(round(12 * scale), line_y + round(3 * scale), round(-10 * scale), round(-4 * scale))
        painter.drawText(text_rect, Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap,
                         f"YOU: {self.command_text}")
        painter.end()


class TelemetryPanel(QWidget):
    """Framed cyan HUD panel for live CPU, RAM, and battery telemetry."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.cpu = 0
        self.ram = 0
        self.battery = "N/A"
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def set_metrics(self, cpu, ram, battery):
        self.cpu = max(0, min(100, int(cpu)))
        self.ram = max(0, min(100, int(ram)))
        self.battery = str(battery)
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)

        sx = self.width() / 230.0
        sy = self.height() / 82.0
        painter.save()
        painter.scale(sx, sy)

        panel = QRectF(0.5, 0.5, 229.0, 81.0)
        painter.setPen(QPen(QColor(40, 220, 255, 165), 1.0))
        painter.setBrush(QColor(2, 9, 18, 226))
        painter.drawRoundedRect(panel, 6.0, 6.0)

        title_font = QFont("Consolas")
        title_font.setBold(True)
        title_font.setPointSizeF(8.0)
        painter.setFont(title_font)
        painter.setPen(QColor(74, 239, 255, 255))
        painter.drawText(QRectF(10, 5, 210, 17), Qt.AlignLeft | Qt.AlignVCenter, "SYSTEM TELEMETRY")
        painter.setPen(QPen(QColor(40, 220, 255, 170), 1.0))
        painter.drawLine(QPointF(10, 25), QPointF(220, 25))

        rows = (("CPU", self.cpu), ("RAM", self.ram), ("BAT", None if self.battery.upper() == "N/A" else self._battery_value()))
        row_font = QFont("Consolas")
        row_font.setBold(True)
        row_font.setPointSizeF(7.0)
        painter.setFont(row_font)
        y_positions = (38, 53, 68)
        for (label, value), y in zip(rows, y_positions):
            shown = self.battery if label == "BAT" else f"{value}%"
            painter.setPen(QColor(100, 255, 197, 255))
            painter.drawText(QRectF(12, y - 8, 58, 14), Qt.AlignLeft | Qt.AlignVCenter, f"{label} {shown}")
            if value is not None:
                track = QRectF(86, y - 3, 128, 5)
                painter.setPen(Qt.NoPen)
                painter.setBrush(QColor(17, 54, 70, 230))
                painter.drawRoundedRect(track, 2.0, 2.0)
                fill = QRectF(track.x(), track.y(), track.width() * max(0, min(100, int(value))) / 100.0, track.height())
                painter.setBrush(QColor(45, 224, 255, 235))
                painter.drawRoundedRect(fill, 2.0, 2.0)

        painter.restore()
        painter.end()

    def _battery_value(self):
        try:
            return max(0, min(100, int(str(self.battery).replace("%", ""))))
        except (ValueError, TypeError):
            return None


class SchedulePanel(QWidget):
    """Compact HUD panel for live timers and pending reminders."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.timer_seconds = None
        self.reminders = []
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def set_schedule(self, timer_seconds, reminders):
        self.timer_seconds = timer_seconds
        self.reminders = list(reminders or [])
        self.update()

    @staticmethod
    def _format_timer(seconds):
        seconds = max(0, int(seconds))
        hours, remainder = divmod(seconds, 3600)
        minutes, secs = divmod(remainder, 60)
        if hours:
            return f"{hours}:{minutes:02d}:{secs:02d}"
        return f"{minutes:02d}:{secs:02d}"

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)

        scale = min(self.width() / 225.0, self.height() / 185.0)
        painter.save()
        painter.scale(scale, scale)
        panel = QRectF(0, 0, 225, 185).adjusted(0.5, 0.5, -0.5, -0.5)
        painter.setPen(QPen(QColor(40, 220, 255, 180), 1.0))
        painter.setBrush(QColor(2, 9, 18, 248))
        painter.drawRoundedRect(panel, 6.0, 6.0)

        title_font = QFont("Consolas")
        title_font.setBold(True)
        title_font.setPointSizeF(7.6)
        painter.setFont(title_font)
        painter.setPen(QColor(74, 239, 255, 255))
        painter.drawText(QRectF(10, 6, 205, 18), Qt.AlignLeft | Qt.AlignVCenter,
                         "TIMERS & REMINDERS")
        painter.setPen(QPen(QColor(40, 220, 255, 180), 1.0))
        painter.drawLine(QPointF(10, 27), QPointF(215, 27))

        y = 43
        if self.timer_seconds is not None:
            small_font = QFont("Consolas")
            small_font.setBold(True)
            small_font.setPointSizeF(7.0)
            painter.setFont(small_font)
            painter.setPen(QColor(83, 255, 214, 255))
            painter.drawText(QRectF(10, y - 10, 75, 18), Qt.AlignLeft | Qt.AlignVCenter, "TIMER RUNNING")
            timer_font = QFont("Consolas")
            timer_font.setBold(True)
            timer_font.setPointSizeF(9.2)
            painter.setFont(timer_font)
            painter.setPen(QColor(255, 194, 83, 255))
            painter.drawText(QRectF(116, y - 11, 99, 20), Qt.AlignRight | Qt.AlignVCenter,
                             self._format_timer(self.timer_seconds))
            y += 21
            painter.setPen(QPen(QColor(40, 220, 255, 100), 1.0))
            painter.drawLine(QPointF(10, y - 1), QPointF(215, y - 1))
            y += 14

        if self.reminders:
            label_font = QFont("Consolas")
            label_font.setBold(True)
            label_font.setPointSizeF(7.0)
            painter.setFont(label_font)
            painter.setPen(QColor(74, 239, 255, 245))
            painter.drawText(QRectF(10, y - 9, 205, 16), Qt.AlignLeft | Qt.AlignVCenter,
                             "PENDING REMINDERS")
            y += 12

            row_font = QFont("Consolas")
            row_font.setPointSizeF(6.5)
            painter.setFont(row_font)
            max_rows = 4 if self.timer_seconds is not None else 5
            visible = self.reminders[:max_rows]
            metrics = QFontMetrics(row_font)
            for reminder in visible:
                if y > 176:
                    break
                text = str(reminder.get("text", "Reminder")).strip()
                label = str(reminder.get("label", ""))
                line = f"{label}  {text}".strip()
                line = metrics.elidedText(line, Qt.ElideRight, 204)
                due = bool(reminder.get("due", False))
                painter.setPen(QColor(255, 194, 83, 255) if due else QColor(155, 234, 255, 255))
                painter.drawText(QRectF(10, y - 8, 205, 17), Qt.AlignLeft | Qt.AlignVCenter, line)
                y += 21

            remaining = len(self.reminders) - len(visible)
            if remaining > 0 and y <= 178:
                painter.setPen(QColor(100, 255, 197, 255))
                painter.drawText(QRectF(10, y - 8, 205, 16), Qt.AlignLeft | Qt.AlignVCenter,
                                 f"+ {remaining} more pending")
        elif self.timer_seconds is None:
            painter.setPen(QColor(155, 234, 255, 210))
            empty_font = QFont("Consolas")
            empty_font.setPointSizeF(6.7)
            painter.setFont(empty_font)
            painter.drawText(QRectF(10, y, 205, 22), Qt.AlignLeft | Qt.AlignVCenter,
                             "No active timers or reminders")

        painter.restore()
        painter.end()


class StopwatchPanel(QWidget):
    """Circular neon stopwatch display kept separate from the schedule panel."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.elapsed = 0.0
        self.running = False
        self.setAttribute(Qt.WA_TranslucentBackground, True)

    def set_stopwatch(self, elapsed, running):
        self.elapsed = max(0.0, float(elapsed))
        self.running = bool(running)
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)

        scale = min(self.width() / 225.0, self.height() / 185.0)
        painter.save()
        painter.scale(scale, scale)

        panel = QRectF(0.5, 0.5, 224.0, 184.0)
        painter.setPen(QPen(QColor(40, 220, 255, 180), 1.0))
        painter.setBrush(QColor(2, 9, 18, 248))
        painter.drawRoundedRect(panel, 7.0, 7.0)

        title_font = QFont("Consolas")
        title_font.setBold(True)
        title_font.setPointSizeF(7.6)
        painter.setFont(title_font)
        painter.setPen(QColor(74, 239, 255, 255))
        painter.drawText(QRectF(10, 6, 205, 18), Qt.AlignLeft | Qt.AlignVCenter,
                         "PRECISION STOPWATCH")
        painter.setPen(QPen(QColor(40, 220, 255, 180), 1.0))
        painter.drawLine(QPointF(10, 27), QPointF(215, 27))

        center = QPointF(112.5, 91.5)
        ring = QRectF(center.x() - 55.0, center.y() - 55.0, 110.0, 110.0)
        painter.setPen(QPen(QColor(25, 52, 69, 235), 7.0))
        painter.setBrush(Qt.NoBrush)
        painter.drawEllipse(ring)

        # The cyan sweep completes one revolution every 60 elapsed seconds.
        progress = (self.elapsed % 60.0) / 60.0
        painter.setPen(QPen(QColor(26, 135, 173, 75), 10.0))
        painter.drawArc(ring.adjusted(1.0, 1.0, -1.0, -1.0), 90 * 16,
                        -int(progress * 360.0 * 16))
        painter.setPen(QPen(QColor(45, 218, 255, 235), 3.0, Qt.SolidLine, Qt.RoundCap))
        painter.drawArc(ring.adjusted(1.0, 1.0, -1.0, -1.0), 90 * 16,
                        -int(progress * 360.0 * 16))

        # Sixty precision marks around the dial, with stronger five-second marks.
        for tick in range(60):
            angle = math.radians(tick * 6.0 - 90.0)
            outer_radius = 53.0
            inner_radius = 46.0 if tick % 5 == 0 else 49.0
            start = QPointF(
                center.x() + math.cos(angle) * inner_radius,
                center.y() + math.sin(angle) * inner_radius,
            )
            end = QPointF(
                center.x() + math.cos(angle) * outer_radius,
                center.y() + math.sin(angle) * outer_radius,
            )
            tick_color = QColor(111, 236, 255, 245) if tick % 5 == 0 else QColor(63, 132, 157, 185)
            tick_width = 1.35 if tick % 5 == 0 else 0.75
            painter.setPen(QPen(tick_color, tick_width))
            painter.drawLine(start, end)

        total_ms = int(self.elapsed * 1000.0)
        hours, remainder = divmod(total_ms // 1000, 3600)
        minutes, seconds = divmod(remainder, 60)
        milliseconds = total_ms % 1000

        time_font = QFont("Consolas")
        time_font.setBold(True)
        time_font.setPointSizeF(12.0)
        painter.setFont(time_font)
        painter.setPen(QColor(225, 250, 255, 255))
        painter.drawText(QRectF(62, 82, 101, 22), Qt.AlignCenter,
                         f"{hours:02d}:{minutes:02d}:{seconds:02d}")

        millis_font = QFont("Consolas")
        millis_font.setBold(True)
        millis_font.setPointSizeF(7.0)
        painter.setFont(millis_font)
        painter.setPen(QColor(65, 213, 255, 255))
        painter.drawText(QRectF(75, 105, 75, 13), Qt.AlignCenter,
                         f".{milliseconds:03d}")

        status_font = QFont("Consolas")
        status_font.setBold(True)
        status_font.setPointSizeF(6.0)
        painter.setFont(status_font)
        if self.running:
            status_text = "STOPWATCH RUNNING"
            status_color = QColor(74, 239, 255, 255)
        elif self.elapsed > 0:
            status_text = "PAUSED"
            status_color = QColor(255, 194, 83, 255)
        else:
            status_text = "READY"
            status_color = QColor(155, 190, 207, 230)
        painter.setPen(status_color)
        painter.drawText(QRectF(66, 132, 93, 13), Qt.AlignCenter, status_text)

        footer_font = QFont("Consolas")
        footer_font.setBold(True)
        footer_font.setPointSizeF(5.8)
        painter.setFont(footer_font)
        painter.setPen(QColor(95, 166, 185, 235))
        painter.drawText(QRectF(10, 164, 205, 13), Qt.AlignCenter,
                         "VOICE: START  •  STOP  •  RESET")

        painter.restore()
        painter.end()


class CameraPreviewPanel(QWidget):
    """Compact camera preview card positioned in the open right-side HUD area."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._image = QImage()
        self._paused = False
        self.setAttribute(Qt.WA_TranslucentBackground, False)
        self.setAttribute(Qt.WA_OpaquePaintEvent, True)

    def set_frame(self, image, paused=False):
        self._image = image
        self._paused = bool(paused)
        self.update()

    def clear_frame(self):
        self._image = QImage()
        self._paused = False
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)

        panel = self.rect().adjusted(0, 0, -1, -1)
        painter.setPen(QPen(QColor(40, 220, 255, 210), 1.4))
        painter.setBrush(QColor(2, 9, 18, 248))
        painter.drawRoundedRect(panel, 7, 7)

        header = self.rect().adjusted(8, 5, -8, -1)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(12, 39, 54, 245))
        painter.drawRoundedRect(QRectF(header.left(), header.top(), header.width(), 23), 4, 4)

        dot_color = QColor(255, 177, 52) if self._paused else QColor(255, 54, 54)
        painter.setBrush(dot_color)
        painter.drawEllipse(QPointF(18, 16), 4.0, 4.0)

        title_font = QFont("Consolas")
        title_font.setBold(True)
        title_font.setPointSizeF(8.0)
        painter.setFont(title_font)
        painter.setPen(QColor(112, 245, 255))
        painter.drawText(QRectF(29, 5, max(60, self.width() - 105), 22),
                         Qt.AlignVCenter | Qt.AlignLeft, "CAMERA PREVIEW")
        painter.setPen(dot_color)
        painter.drawText(QRectF(self.width() - 73, 5, 63, 22),
                         Qt.AlignVCenter | Qt.AlignRight,
                         "PAUSED" if self._paused else "REC")

        video_rect = QRectF(8, 32, max(1, self.width() - 16), max(1, self.height() - 40))
        painter.setPen(QPen(QColor(28, 104, 126, 190), 1.0))
        painter.setBrush(QColor(0, 3, 8))
        painter.drawRoundedRect(video_rect, 3, 3)

        if not self._image.isNull():
            target_size = video_rect.size().toSize()
            scaled = self._image.scaled(target_size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            x = video_rect.x() + (video_rect.width() - scaled.width()) / 2.0
            y = video_rect.y() + (video_rect.height() - scaled.height()) / 2.0
            painter.drawImage(QPointF(x, y), scaled)
        else:
            placeholder = QFont("Consolas")
            placeholder.setPointSizeF(7.0)
            painter.setFont(placeholder)
            painter.setPen(QColor(130, 199, 216))
            painter.drawText(video_rect, Qt.AlignCenter, "INITIALIZING CAMERA...")

        painter.end()


class JarvisHUD(QWidget):
    speech_signal = pyqtSignal(str)
    speech_stream_signal = pyqtSignal(str, str, bool)
    speech_finished_signal = pyqtSignal()
    status_signal = pyqtSignal(str)
    shutdown_signal = pyqtSignal()
    exit_signal = pyqtSignal()
    command_signal = pyqtSignal(str)

    def __init__(self):
        super().__init__()
        self.setWindowTitle("J.A.R.V.I.S. | Tactical Interface")
        self.setMinimumSize(960, 540)
        self.setStyleSheet("background-color: #02070c;")
        self.user_command_panel = CommandPanel(self)
        self.schedule_panel = SchedulePanel(self)
        self.schedule_panel.hide()
        self.stopwatch_panel = StopwatchPanel(self)
        # Keep the stopwatch hidden until the user starts it by voice.
        # It remains visible while running or paused, and hides again on reset.
        self.stopwatch_panel.hide()

        # Conversation panel remains hidden until an AI question is recognized.
        self.chat_session_active = False
        self.chat_awaiting_response = False
        self.chat_history_initialized = False
        self.chat_panel = QTextBrowser(self)
        self.chat_panel.setOpenExternalLinks(True)
        self.chat_panel.setStyleSheet("""
            QTextBrowser {
                background-color: rgba(2, 9, 18, 238);
                color: #D7FBFF;
                border: 1px solid #29DFFF;
                border-radius: 8px;
                padding: 9px;
                font-family: Consolas;
                font-size: 9pt;
            }
            QScrollBar:vertical {
                background: #020912; width: 7px; margin: 0px;
            }
            QScrollBar::handle:vertical { background: #168EB5; min-height: 18px; }
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0px; }
        """)
        self.chat_panel.document().setDefaultStyleSheet("p { margin: 5px 0; }")
        self.chat_panel.hide()
        self.chat_hide_timer = QTimer(self)
        self.chat_hide_timer.setSingleShot(True)
        self.chat_hide_timer.timeout.connect(self._hide_chat_panel)

        self.schedule_timer = QTimer(self)
        self.schedule_timer.timeout.connect(self.refresh_schedule_panel)
        self.schedule_timer.start(1000)

        self.stopwatch_display_timer = QTimer(self)
        self.stopwatch_display_timer.timeout.connect(self.refresh_stopwatch_panel)
        self.stopwatch_display_timer.start(50)

        self.background = QPixmap(BACKGROUND_PATH)
        if self.background.isNull():
            print("HUD background missing:", BACKGROUND_PATH)
            print("Keep jarvis_hud_background.png beside jarvis_gui.py")

        # Keep the existing JARVIS backend and route its output safely to Qt.
        self.speech_signal.connect(self._show_speech)
        self.speech_stream_signal.connect(self._show_streamed_speech)
        self.speech_finished_signal.connect(self._finish_caption)
        self.status_signal.connect(self._show_status)
        self.shutdown_signal.connect(self._shutdown_pc_from_gui)
        self.exit_signal.connect(self._exit_jarvis_from_gui)
        self.command_signal.connect(self._show_user_command)
        jarvis.speech_callback = self.speech_signal.emit
        jarvis.speech_stream_callback = self.speech_stream_signal.emit
        jarvis.speech_finished_callback = self.speech_finished_signal.emit
        jarvis.shutdown_callback = self.shutdown_signal.emit
        jarvis.exit_callback = self.exit_signal.emit
        jarvis.command_callback = self.command_signal.emit

        self.rotation = 0.0
        self.pulse = 0.0
        # Keep the reactor animation still until JARVIS starts speaking.
        self.is_speaking = False
        # Orbiting particles are distributed evenly across three clear lanes.
        # A few brighter nodes act as visual anchors around the reactor rim.
        self.particles = []
        lane_radii = (91.0, 100.0, 109.0)
        lane_speeds = (0.27, -0.21, 0.16)
        for i in range(48):
            lane = i % 3
            slot = i // 3
            angle = slot * 22.5 + lane * 7.5
            size = 2.65 if (slot % 4 == 0 and lane == 1) else 1.7 + (slot % 3) * 0.25
            speed = lane_speeds[lane] + ((slot % 3) - 1) * 0.012
            self.particles.append({
                "angle": (angle + ((slot % 3) - 1) * 1.2) % 360.0,
                "radius": lane_radii[lane] + (1.0 if slot % 2 == 0 else -1.0),
                "speed": speed,
                "size": size,
                "lane": lane,
            })
        self.status_text = "JARVIS ONLINE  /  LISTENING"
        self.speech_text = ""

        # These labels sit in the technical panel on the right, not over the reactor.
        self.clock_label = self._make_label("", "#45EFFF", True, Qt.AlignRight)
        self.date_label = self._make_label("", "#9BEAFF", False, Qt.AlignRight)
        # The reference wallpaper contains a static clock/date. Opaque label
        # backgrounds hide those baked-in values so only the live clock remains.
        self.clock_label.setStyleSheet(
            "QLabel { background-color: rgba(2, 9, 18, 245); color: #45EFFF; "
            "font-family: Consolas; font-weight: bold; padding: 0px; }"
        )
        self.date_label.setStyleSheet(
            "QLabel { background-color: rgba(2, 9, 18, 245); color: #9BEAFF; "
            "font-family: Consolas; padding: 0px; }"
        )
        self.status_label = self._make_label(self.status_text, "#64FFC5", True, Qt.AlignLeft)
        self.status_label.setStyleSheet(
            "QLabel { background-color: rgba(2, 9, 18, 245); color: #64FFC5; "
            "font-family: Consolas; font-weight: bold; padding: 0px; }"
        )
        self.speech_label = ShadowLabel(self.speech_text, self)
        self.speech_label.setAlignment(Qt.AlignCenter)
        self.speech_label.setStyleSheet("""
            QLabel {
                background: transparent;
                border: none;
                color: #8DEEFF;
                font-family: 'Roboto', 'Segoe UI', sans-serif;
                font-weight: 600;
                padding: 0px;
            }
        """)
        # Framed live CPU / RAM / battery panel, matching the User Command HUD style.
        self.metrics_panel = TelemetryPanel(self)

        # Live webcam preview appears only during camera recording. It reuses
        # frames from the recording worker, so it never opens a second camera.
        self.camera_preview_panel = CameraPreviewPanel(self)
        self.camera_preview_panel.hide()
        self.camera_preview_timer = QTimer(self)
        self.camera_preview_timer.timeout.connect(self._refresh_camera_preview)
        self.camera_preview_timer.start(200)  # cached preview is refreshed at 5 Hz

        self.speech_label.setWordWrap(True)
        self.speech_label.setAttribute(Qt.WA_TranslucentBackground, True)
        # The caption is shown when speech starts and hidden when SAPI reports
        # that speaking has finished. A long failsafe timer prevents stale text
        # if the speech backend unexpectedly fails to signal completion.
        self.speech_label.hide()
        self.speech_clear_timer = QTimer(self)
        self.speech_clear_timer.setSingleShot(True)
        self.speech_clear_timer.timeout.connect(self._clear_speech)

        # Reveal the response progressively while Windows SAPI speaks.
        self.speech_words = []
        self.speech_word_index = 0
        self.speech_full_text = ""
        self.caption_timer = QTimer(self)
        self.caption_timer.setInterval(300)
        self.caption_timer.timeout.connect(self._reveal_next_word)

        self.animation_timer = QTimer(self)
        self.animation_timer.timeout.connect(self._tick_animation)
        self.animation_timer.start(80)  # 25 FPS: smoother on typical laptops with less CPU load

        self.telemetry_timer = QTimer(self)
        self.telemetry_timer.timeout.connect(self.refresh_dashboard)
        self.telemetry_timer.start(1000)

        self.refresh_dashboard()
        self._place_overlays()
        self.refresh_schedule_panel()
        self.refresh_stopwatch_panel()
        QTimer.singleShot(500, self.start_engine)

    def _make_label(self, text, color, bold=False, align=Qt.AlignCenter):
        label = QLabel(text, self)
        label.setAlignment(align)
        label.setStyleSheet(
            "QLabel { background: transparent;"
            f"color: {color};"
            "font-family: Consolas, 'Courier New';"
            f"font-weight: {'bold' if bold else 'normal'};"
            "padding: 0px; }"
        )
        label.setAttribute(Qt.WA_TranslucentBackground, True)
        return label
    
    def _show_user_command(self, command):
        self.user_command_panel.set_command(command)

        raw_command = str(command).strip()
        body = re.sub(r"^(?:hey\s+)?jarvis[\s,:-]*", "", raw_command, flags=re.IGNORECASE).strip()
        lowered = body.lower()
        ai_prefixes = (
            "ask ", "tell me ", "explain ", "what is ", "what are ",
            "why ", "how ", "who ", "can you ", "give me ",
            "summarize notes", "summarise notes", "summarize my notes",
            "summarize latest meeting", "summarize meeting notes",
            "meeting summary", "extract action items", "find action items",
            "get action items", "ask notes", "ask my notes"
        )
        if any(lowered.startswith(prefix) for prefix in ai_prefixes):
            self.chat_hide_timer.stop()
            self.chat_session_active = True
            self.chat_awaiting_response = True
            if not self.chat_history_initialized:
                self.chat_panel.append(
                    "<h3 style='color:#45EFFF;'>J.A.R.V.I.S. CHAT</h3>"
                )
                self.chat_history_initialized = True
            self._append_chat_message("YOU", raw_command)
            self.chat_panel.show()
            self.chat_panel.raise_()

    def _append_chat_message(self, role, message):
        message = str(message).strip()
        if not message:
            return
        safe_message = html.escape(message).replace("\n", "<br>")
        color = "#53FFD6" if role == "YOU" else "#46B9FF"
        self.chat_panel.append(
            f'<p style="margin:6px 0; color:{color};">'
            f'<b>{role}:</b> {safe_message}</p>'
        )
        scrollbar = self.chat_panel.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def _hide_chat_panel(self):
        self.chat_panel.hide()
        self.chat_session_active = False
        self.chat_awaiting_response = False
        self._refresh_camera_preview()

    def _refresh_camera_preview(self):
        """Render the live camera preview independently of the AI chat panel."""
        status_reader = getattr(jarvis, "get_video_recording_status", None)
        frame_reader = getattr(jarvis, "get_camera_preview_frame", None)
        if not callable(status_reader) or not callable(frame_reader):
            self.camera_preview_panel.hide()
            return

        try:
            status = status_reader() or {}
            if not status.get("camera_active", False):
                self.camera_preview_panel.hide()
                self.camera_preview_panel.clear_frame()
                return

            frame = frame_reader()
            if frame is not None:
                # OpenCV supplies BGR; Qt's RGB888 image is backed by a safe copy.
                rgb = frame[:, :, ::-1].copy()
                height, width = rgb.shape[:2]
                image = QImage(
                    rgb.data, width, height, width * 3, QImage.Format_RGB888
                ).copy()
                self.camera_preview_panel.set_frame(
                    image, paused=status.get("camera_paused", False)
                )

            if not self.camera_preview_panel.isVisible():
                self.camera_preview_panel.show()
                self.camera_preview_panel.raise_()
        except Exception as exc:
            print("Camera HUD preview error:", exc)
            self.camera_preview_panel.hide()

    def refresh_schedule_panel(self):
        """Reflect timer/reminder state from jarvis.py on the HUD."""
        try:
            timer_end = getattr(jarvis, "active_timer_end", None)
            timer_seconds = None
            if timer_end is not None:
                timer_seconds = max(0, int(math.ceil(timer_end - time.monotonic())))

            now = datetime.datetime.now()
            reminder_rows = []
            for reminder in list(getattr(jarvis, "reminders", []) or []):
                reminder_time = reminder.get("time")
                is_due = bool(reminder.get("notified", False))
                if reminder_time is not None:
                    is_due = is_due or reminder_time <= now
                    label = "DUE" if is_due else reminder_time.strftime("%I:%M %p").lstrip("0")
                else:
                    label = "REMINDER"
                reminder_rows.append({
                    "time": reminder_time,
                    "label": label,
                    "text": reminder.get("text", "Reminder"),
                    "due": is_due,
                })

            reminder_rows.sort(key=lambda item: item.get("time") or now)
            self.schedule_panel.set_schedule(timer_seconds, reminder_rows)

            if timer_seconds is not None or reminder_rows:
                self.schedule_panel.show()
                self.schedule_panel.raise_()
            else:
                self.schedule_panel.hide()

        except Exception as exc:
            print("Schedule HUD Update Error:", exc)

    def refresh_stopwatch_panel(self):
        """Reflect the backend stopwatch clock on the HUD."""
        try:
            stopwatch_start = getattr(jarvis, "stopwatch_start", None)
            elapsed = float(getattr(jarvis, "stopwatch_elapsed", 0.0) or 0.0)
            running = stopwatch_start is not None
            if running:
                elapsed += max(0.0, time.monotonic() - stopwatch_start)

            self.stopwatch_panel.set_stopwatch(elapsed, running)

            # Show the panel only after the stopwatch has been started.
            # Keep it available while paused/stopped with a non-zero elapsed time;
            # reset returns it to the hidden idle state.
            should_show = running or elapsed > 0.0
            if should_show:
                if not self.stopwatch_panel.isVisible():
                    self.stopwatch_panel.show()
                    self.stopwatch_panel.raise_()
            elif self.stopwatch_panel.isVisible():
                self.stopwatch_panel.hide()
        except Exception as exc:
            print("Stopwatch HUD Update Error:", exc)

    def _canvas_transform(self):
        """Fit the reference artwork without stretching its proportions."""
        scale = min(self.width() / REF_W, self.height() / REF_H)
        draw_w, draw_h = REF_W * scale, REF_H * scale
        left = (self.width() - draw_w) / 2.0
        top = (self.height() - draw_h) / 2.0
        return scale, left, top

    def _tick_animation(self):
        # Keep the whole HUD alive continuously. The gold radial ring gets an
        # extra speech-reactive pulse while JARVIS is speaking.
        self.rotation = (self.rotation + 1.15) % 360.0
        self.pulse = (self.pulse + 0.085) % (2.0 * math.pi)
        for particle in self.particles:
            particle["angle"] = (particle["angle"] + particle["speed"]) % 360.0
        self.update()

    def paintEvent(self, event):  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        painter.fillRect(self.rect(), QColor("#02070c"))

        scale, left, top = self._canvas_transform()
        draw_rect = QRectF(left, top, REF_W * scale, REF_H * scale)
        if not self.background.isNull():
            painter.drawPixmap(draw_rect, self.background, QRectF(self.background.rect()))

        # All effects use the artwork's own 960x540 coordinates so they remain
        # aligned to the aperture and instrument dials at every window size.
        painter.save()
        painter.translate(left, top)
        painter.scale(scale, scale)

        # The wallpaper already contains the system telemetry frame and bars.
        cx, cy = 475.0, 253.0
        a = self.rotation
        glow = (math.sin(self.pulse) + 1.0) / 2.0

        def set_pen(color, width=1.0):
            painter.setPen(QPen(color, width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))

        # Two different centers are important here: the large orbital paths
        # surround the holographic Earth, while the tight rings below are centered
        # precisely on the reactor core drawn in the wallpaper.
        earth_cx, earth_cy = 475.0, 225.0
        painter.save()
        painter.translate(earth_cx, earth_cy)
        painter.rotate(a * 0.30)
        earth_orbit = QRectF(-321.0, -181.0, 642.0, 362.0)
        set_pen(QColor(38, 205, 255, int(20 + 15 * glow)), 5.0)
        painter.drawArc(earth_orbit, int((a * 0.70 + 10.0) * 16), 222 * 16)
        set_pen(QColor(70, 230, 255, int(70 + 35 * glow)), 1.15)
        painter.drawArc(earth_orbit, int((a * 0.70 + 10.0) * 16), 222 * 16)
        earth_orbit_inner = QRectF(-299.0, -163.0, 598.0, 326.0)
        set_pen(QColor(60, 200, 255, int(18 + 14 * glow)), 3.5)
        painter.drawArc(earth_orbit_inner, int((-a * 0.55 + 187.0) * 16), 151 * 16)
        set_pen(QColor(105, 244, 255, int(62 + 40 * glow)), 0.9)
        painter.drawArc(earth_orbit_inner, int((-a * 0.55 + 187.0) * 16), 151 * 16)
        painter.restore()

        # Sensor nodes orbit around the Earth's visual center (not the lower
        # reactor core), so their paths sit on the globe rather than the floor.
        earth_orbit_rotation = math.radians(a * 0.30)
        orbit_cos = math.cos(earth_orbit_rotation)
        orbit_sin = math.sin(earth_orbit_rotation)
        for node_index, (rx, ry, speed, phase, is_amber) in enumerate((
            (321.0, 181.0, 0.58, 18.0, False),
            (321.0, 181.0, -0.43, 153.0, True),
            (299.0, 163.0, 0.72, 244.0, False),
            (299.0, 163.0, -0.52, 306.0, True),
        )):
            theta = math.radians(a * speed + phase)
            local_x = math.cos(theta) * rx
            local_y = math.sin(theta) * ry
            # Rotate node coordinates by the same angle as the rendered ellipses.
            nx = earth_cx + local_x * orbit_cos - local_y * orbit_sin
            ny = earth_cy + local_x * orbit_sin + local_y * orbit_cos
            node_glow = 0.5 + 0.5 * math.sin(self.pulse * 1.5 + node_index)
            node_color = (255, 174, 64) if is_amber else (78, 238, 255)
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(node_color[0], node_color[1], node_color[2],
                                    int(22 + 28 * node_glow)))
            painter.drawEllipse(QPointF(nx, ny), 8.0, 8.0)
            painter.setBrush(QColor(node_color[0], node_color[1], node_color[2],
                                    int(95 + 95 * node_glow)))
            painter.drawEllipse(QPointF(nx, ny), 3.0, 3.0)
            set_pen(QColor(215, 255, 255, int(135 + 100 * node_glow)), 1.0)
            painter.drawEllipse(QPointF(nx, ny), 1.5, 1.5)

        # Layered reactor bloom. A radial gradient gives the center more depth,
        # while the original supplied artwork remains the background.
        halo = QRadialGradient(QPointF(cx, cy), 124.0)
        halo.setColorAt(0.00, QColor(25, 202, 255, int(17 + 16 * glow)))
        halo.setColorAt(0.40, QColor(12, 143, 205, int(14 + 12 * glow)))
        halo.setColorAt(0.72, QColor(5, 76, 132, int(10 + 8 * glow)))
        halo.setColorAt(1.00, QColor(0, 25, 58, 0))
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(halo))
        painter.drawEllipse(QPointF(cx, cy), 124.0, 124.0)
        painter.setBrush(Qt.NoBrush)

        # Larger tilted energy shells with layered neon bloom for a stronger
        # side-orbit effect. Broad, transparent strokes create glow without
        # needing blur effects or extra packages.
        shell_specs = (
            (252.0, 88.0, -22.0, 0.43, 116, (35, 145, 255)),
            (236.0, 76.0, 34.0, -0.34, 98, (60, 215, 255)),
            (216.0, 64.0, 67.0, 0.26, 82, (95, 235, 255)),
        )
        for shell_index, (width, height, tilt, speed, alpha, rgb) in enumerate(shell_specs):
            painter.save()
            painter.translate(cx, cy)
            painter.rotate(tilt + a * speed)
            shell_rect = QRectF(-width / 2, -height / 2, width, height)
            start_angle = int((a * (0.8 + shell_index * 0.2)) * 16)
            span_angle = int((222 - shell_index * 24) * 16)
            # Soft outer bloom, mid glow, bright edge, then a fine highlight.
            for pen_width, pen_alpha in (
                (8.0, int(10 + 8 * glow)),
                (5.0, int(19 + 13 * glow)),
                (2.8, int(38 + 20 * glow)),
                (1.45, min(245, alpha + int(32 * glow))),
            ):
                set_pen(QColor(rgb[0], rgb[1], rgb[2], pen_alpha), pen_width)
                painter.drawArc(shell_rect, start_angle, span_angle)
            set_pen(QColor(186, 250, 255, int(92 + 55 * glow)), 0.7)
            painter.drawArc(shell_rect, start_angle, span_angle)
            painter.restore()

        # Compact inner core bloom and two pulsing rings, beneath the live caption.
        core = QRadialGradient(QPointF(cx, cy), 49.0)
        core.setColorAt(0.00, QColor(117, 250, 255, int(24 + 24 * glow)))
        core.setColorAt(0.48, QColor(35, 203, 255, int(18 + 17 * glow)))
        core.setColorAt(1.00, QColor(0, 72, 150, 0))
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(core))
        painter.drawEllipse(QPointF(cx, cy), 49.0, 49.0)
        painter.setBrush(Qt.NoBrush)
        set_pen(QColor(89, 239, 255, int(72 + 75 * glow)), 1.05)
        painter.drawEllipse(QRectF(cx - 46.0, cy - 46.0, 92.0, 92.0))
        set_pen(QColor(125, 249, 255, int(45 + 48 * glow)), 0.8)
        painter.drawEllipse(QRectF(cx - 51.0, cy - 51.0, 102.0, 102.0))

        # Outer energy halos just inside the illustrated reactor ring.
        for radius, width, alpha, phase_speed in (
            (105.0, 1.1, 48, 0.28),
            (98.0, 2.0, 72, -0.45),
            (91.0, 1.2, 110, 0.65),
        ):
            set_pen(QColor(30, 224, 255, min(255, int(alpha + 38 * glow))), width)
            painter.drawArc(
                QRectF(cx - radius, cy - radius, radius * 2, radius * 2),
                int((a * phase_speed) * 16), int((244 if phase_speed > 0 else 292) * 16),
            )

        # Three segmented rotating rings: clockwise, counter-clockwise, faster inner ring.
        for radius, speed, segments, span, alpha, width, phase in (
            (84.0, 1.18, 5, 24.0, 195, 2.4, 0.0),
            (77.0, -0.91, 9, 12.0, 175, 1.8, 19.0),
            (69.0, 1.75, 14, 6.0, 150, 1.15, 7.0),
            (61.0, -0.68, 8, 18.0, 90, 0.9, 39.0),
        ):
            for i in range(segments):
                start_angle = a * speed + phase + i * (360.0 / segments)
                segment_alpha = min(255, alpha + (45 if i % 3 == 0 else 0) + int(20 * glow))
                set_pen(QColor(59, 236, 255, segment_alpha), width)
                painter.drawArc(
                    QRectF(cx - radius, cy - radius, radius * 2, radius * 2),
                    int(start_angle * 16), int(span * 16),
                )

        # Rotating radial tick system, alternating direction and brightness.
        for i in range(72):
            direction = 0.55 if i % 2 == 0 else -0.83
            deg = i * 5.0 + a * direction
            rad = math.radians(deg)
            r1 = 58.0 if i % 6 else 55.0
            r2 = 62.0 if i % 6 else 67.0
            p1 = QPointF(cx + math.cos(rad) * r1, cy + math.sin(rad) * r1)
            p2 = QPointF(cx + math.cos(rad) * r2, cy + math.sin(rad) * r2)
            alpha = 110 if i % 3 else int(175 + 70 * glow)
            set_pen(QColor(62, 238, 255, min(255, alpha)), 0.8 if i % 3 else 1.45)
            painter.drawLine(p1, p2)

        # Additional blue and warm amber orbital rings around the particle lanes.
        # Layered strokes fake a soft neon bloom while keeping the centre readable.
        def draw_glow_arc(rect, start_deg, span_deg, rgb, peak_alpha=145):
            start16 = int(start_deg * 16)
            span16 = int(span_deg * 16)
            core_rgb = tuple(min(255, int(channel + (255 - channel) * 0.58)) for channel in rgb)
            for width, alpha in (
                (7.0, int(10 + 9 * glow)),
                (4.0, int(19 + 16 * glow)),
                (2.0, int(42 + 24 * glow)),
                (1.15, int(peak_alpha + 28 * glow)),
            ):
                set_pen(QColor(rgb[0], rgb[1], rgb[2], min(255, alpha)), width)
                painter.drawArc(rect, start16, span16)
            set_pen(QColor(core_rgb[0], core_rgb[1], core_rgb[2], int(85 + 45 * glow)), 0.65)
            painter.drawArc(rect, start16, span16)

        # Larger outer electric-blue ring: almost closed, with a deliberate HUD gap.
        blue_outer = QRectF(cx - 127.0, cy - 127.0, 254.0, 254.0)
        draw_glow_arc(blue_outer, a * 0.50 + 14.0, 302.0, (34, 146, 255), 155)

        # Larger warm yellow-orange segments orbit in the opposite direction.
        # The changing gaps keep this from looking like a static decorative circle.
        amber_rect = QRectF(cx - 118.0, cy - 118.0, 236.0, 236.0)
        for segment in range(8):
            amber_start = -a * 0.62 + 11.0 + segment * 45.0
            amber_span = 19.0 if segment % 2 else 25.0
            draw_glow_arc(amber_rect, amber_start, amber_span, (255, 160, 44), 138)

        # Golden radial rays inspired by the reference videos. They stay visible
        # while idle; during speech their lengths and brightness pulse outward.
        ray_count = 88
        for i in range(ray_count):
            angle_deg = i * (360.0 / ray_count) - a * (0.20 if self.is_speaking else 0.07)
            theta = math.radians(angle_deg)
            wave = (math.sin(self.pulse * 2.6 + i * 0.42) + 1.0) / 2.0
            if self.is_speaking:
                inner_r = 116.0 + wave * 1.5
                outer_r = 128.0 + wave * 3.0
                alpha = int(150 + wave * 100)
            else:
                inner_r = 116.0
                outer_r = 127.0 + (1.5 if i % 4 == 0 else 0.0)
                alpha = 145 if i % 3 else 185
            x1 = cx + math.cos(theta) * inner_r
            y1 = cy + math.sin(theta) * inner_r
            x2 = cx + math.cos(theta) * outer_r
            y2 = cy + math.sin(theta) * outer_r
            # A soft under-stroke and a bright gold core create the neon effect.
            set_pen(QColor(255, 166, 42, max(20, alpha // 4)), 3.0)
            painter.drawLine(QPointF(x1, y1), QPointF(x2, y2))
            set_pen(QColor(255, 194, 83, alpha), 1.15 if i % 3 else 1.65)
            painter.drawLine(QPointF(x1, y1), QPointF(x2, y2))

        # A brighter, slightly larger cyan-blue orbit adds depth between amber segments.
        blue_inner = QRectF(cx - 106.0, cy - 106.0, 212.0, 212.0)
        draw_glow_arc(blue_inner, -a * 0.92 + 205.0, 108.0, (58, 205, 255), 105)
        draw_glow_arc(blue_inner, -a * 0.92 + 27.0, 42.0, (58, 205, 255), 100)

        # Rotating scan sweep with a soft sector and bright sweep-head.
        beam = math.radians(a * 1.45)
        painter.setPen(Qt.NoPen)
        # PyQt5-safe sweep line; the animated segments create the sector illusion.
        set_pen(QColor(72, 234, 255, 70), 1.0)
        painter.drawLine(QPointF(cx, cy), QPointF(cx + math.cos(beam) * 59.0, cy + math.sin(beam) * 59.0))
        set_pen(QColor(160, 250, 255, 170), 1.8)
        painter.drawLine(QPointF(cx, cy), QPointF(cx + math.cos(beam) * 59.0, cy + math.sin(beam) * 59.0))

        # Larger, clearly visible motes follow three evenly spaced orbital lanes.
        # Each mote has a short direction-aware trail, soft halo and bright core.
        painter.setPen(Qt.NoPen)
        for i, particle in enumerate(self.particles):
            theta = math.radians(particle["angle"])
            radius = particle["radius"] + math.sin(self.pulse + i * 0.31) * 1.1
            x = cx + math.cos(theta) * radius
            y = cy + math.sin(theta) * radius
            alpha = int(125 + 115 * ((math.sin(self.pulse + i * 0.3) + 1.0) / 2.0))
            sz = particle["size"]

            # Trail extends behind the particle in its current direction of travel.
            direction = 1.0 if particle["speed"] >= 0 else -1.0
            trail_degrees = 6.0 + sz * 0.8 + abs(particle["speed"]) * 7.0
            trail_theta = theta - math.radians(trail_degrees) * direction
            tx = cx + math.cos(trail_theta) * radius
            ty = cy + math.sin(trail_theta) * radius
            set_pen(QColor(82, 239, 255, max(50, alpha // 2)), max(0.9, sz * 0.55))
            painter.drawLine(QPointF(tx, ty), QPointF(x, y))

            painter.setPen(Qt.NoPen)
            # Soft outer glow keeps the dots readable against the background art.
            painter.setBrush(QColor(65, 226, 255, max(22, alpha // 4)))
            painter.drawEllipse(QPointF(x, y), sz * 2.7, sz * 2.7)
            painter.setBrush(QColor(105, 248, 255, max(55, int(alpha * 0.58))))
            painter.drawEllipse(QPointF(x, y), sz * 1.55, sz * 1.55)
            painter.setBrush(QColor(205, 255, 255, alpha))
            painter.drawEllipse(QPointF(x, y), sz, sz)

        # Animate the existing small gauges without covering their numbers.
        gauges = (
            # Align the animated rings with the radar, small lower-left dial,
            # and lower-right circular gauge embedded in the widescreen wallpaper.
            (126.0, 422.0, 49.0, 1.02, 215.0),
            (246.0, 440.0, 40.0, -0.88, 70.0),
        )
        for gx, gy, radius, speed, phase in gauges:
            sweep = (a * speed + phase) % 360.0
            is_side_ring = radius >= 38.0
            arc_span = 82 if is_side_ring else 58
            inner_span = 34 if is_side_ring else 22
            outer_rect = QRectF(gx-radius, gy-radius, radius*2, radius*2)
            inner_radius = radius * (0.74 if is_side_ring else 0.72)
            inner_rect = QRectF(gx-inner_radius, gy-inner_radius, inner_radius*2, inner_radius*2)
            if is_side_ring:
                # Multi-pass strokes create a visible blue neon bloom on side dials.
                set_pen(QColor(38, 165, 255, int(22 + 18 * glow)), 8.0)
                painter.drawArc(outer_rect, int(sweep*16), int(arc_span*16))
                set_pen(QColor(45, 210, 255, int(55 + 30 * glow)), 4.2)
                painter.drawArc(outer_rect, int(sweep*16), int(arc_span*16))
                set_pen(QColor(78, 239, 255, int(145 + 75 * glow)), 1.8)
                painter.drawArc(outer_rect, int(sweep*16), int(arc_span*16))
                # A warm amber counter-rotating inner arc gives the side rings contrast.
                amber_start = int((-sweep*0.78 + phase + 95.0) * 16)
                amber = QColor(255, 166, 48, int(135 + 95 * glow))
                set_pen(QColor(255, 153, 36, int(20 + 18 * glow)), 6.2)
                painter.drawArc(inner_rect, amber_start, int(inner_span*16))
                set_pen(amber, 1.7)
                painter.drawArc(inner_rect, amber_start, int(inner_span*16))
            else:
                set_pen(QColor(60, 236, 255, 94), 1.1)
                painter.drawArc(outer_rect, int(sweep*16), int(arc_span*16))
                set_pen(QColor(123, 249, 255, 160), 1.0)
                painter.drawArc(inner_rect, int((-sweep*0.65+82)*16), int(inner_span*16))
            mark = math.radians(sweep)
            mx, my = gx + math.cos(mark) * radius, gy + math.sin(mark) * radius
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(127, 250, 255, 235 if is_side_ring else 190))
            marker_size = 2.7 if is_side_ring else 1.7
            painter.drawEllipse(QPointF(mx, my), marker_size, marker_size)

        # Animated atomic schematic in the upper-right panel. The reference
        # artwork remains intact underneath; these brighter orbital tracks,
        # moving electrons and pulsing nucleus make this small graphic visibly
        # animated instead of relying on a single almost-invisible dot.
        atom_cx, atom_cy = 812.0, 123.0
        atom_glow = 0.5 + 0.5 * math.sin(self.pulse * 1.3)
        painter.save()
        painter.translate(atom_cx, atom_cy)
        painter.rotate(a * 1.45)
        painter.setBrush(Qt.NoBrush)
        orbit_rect = QRectF(-47.0, -19.0, 94.0, 38.0)
        set_pen(QColor(40, 203, 255, int(18 + atom_glow * 18)), 7.0)
        painter.drawEllipse(orbit_rect)
        set_pen(QColor(62, 224, 255, int(45 + atom_glow * 35)), 3.2)
        painter.drawEllipse(orbit_rect)
        set_pen(QColor(135, 250, 255, int(145 + atom_glow * 90)), 1.35)
        painter.drawEllipse(orbit_rect)
        painter.restore()

        painter.save()
        painter.translate(atom_cx, atom_cy)
        painter.rotate(-a * 1.15 + 55.0)
        painter.setBrush(Qt.NoBrush)
        orbit_rect = QRectF(-43.0, -17.0, 86.0, 34.0)
        set_pen(QColor(48, 210, 255, int(18 + atom_glow * 18)), 6.0)
        painter.drawEllipse(orbit_rect)
        set_pen(QColor(90, 238, 255, int(50 + atom_glow * 35)), 2.8)
        painter.drawEllipse(orbit_rect)
        set_pen(QColor(170, 255, 255, int(135 + atom_glow * 100)), 1.25)
        painter.drawEllipse(orbit_rect)
        painter.restore()

        painter.save()
        painter.translate(atom_cx, atom_cy)
        painter.rotate(a * 0.82 + 28.0)
        orbit_circle = QRectF(-38.0, -38.0, 76.0, 76.0)
        set_pen(QColor(40, 195, 255, int(18 + atom_glow * 18)), 7.0)
        painter.drawArc(orbit_circle, 10 * 16, 150 * 16)
        set_pen(QColor(53, 215, 255, int(50 + atom_glow * 35)), 3.0)
        painter.drawArc(orbit_circle, 10 * 16, 150 * 16)
        set_pen(QColor(155, 250, 255, int(140 + atom_glow * 80)), 1.3)
        painter.drawArc(orbit_circle, 10 * 16, 150 * 16)
        painter.restore()

        # Electrons follow the same rotated elliptical paths drawn above.
        # Their positions and short trails use each orbit's exact transform,
        # preventing the dots from drifting away from the mini-globe rings.
        for idx, (rx, ry, orbit_speed, orbit_phase, travel_speed, phase) in enumerate((
            (44.0, 17.0, 1.45, 0.0, 0.72, 15.0),
            (40.0, 16.0, -1.15, 55.0, -0.66, 148.0),
            (35.0, 35.0, 0.82, 28.0, 0.62, 215.0),
        )):
            theta = math.radians(a * travel_speed + phase)
            orbit_rotation = math.radians(a * orbit_speed + orbit_phase)
            orbit_cos = math.cos(orbit_rotation)
            orbit_sin = math.sin(orbit_rotation)
            local_x = math.cos(theta) * rx
            local_y = math.sin(theta) * ry
            ex = atom_cx + local_x * orbit_cos - local_y * orbit_sin
            ey = atom_cy + local_x * orbit_sin + local_y * orbit_cos

            # Tangent direction is transformed with the orbit, so the electron
            # highlight remains aligned to the curve as it moves.
            tangent_x = -rx * math.sin(theta)
            tangent_y = ry * math.cos(theta)
            tangent_length = max(1.0, math.hypot(tangent_x, tangent_y))
            tangent_x /= tangent_length
            tangent_y /= tangent_length
            tx = tangent_x * orbit_cos - tangent_y * orbit_sin
            ty = tangent_x * orbit_sin + tangent_y * orbit_cos

            radius = 2.9 if idx == 0 else 2.3
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(70, 228, 255, int(30 + 25 * atom_glow)))
            painter.drawEllipse(QPointF(ex, ey), radius * 3.0, radius * 3.0)
            painter.setBrush(QColor(185, 255, 255, int(190 + 65 * atom_glow)))
            painter.drawEllipse(QPointF(ex, ey), radius, radius)
            set_pen(QColor(60, 226, 255, int(120 + 110 * atom_glow)), 1.2)
            trail = radius * 2.7
            painter.drawLine(
                QPointF(ex - tx * trail, ey - ty * trail),
                QPointF(ex + tx * trail, ey + ty * trail),
            )

        # More visible, aligned animation for the lower yellow/cyan dial.
        # The short arcs rotate in opposite directions and the scan marker
        # moves around the gauge without obscuring the centre graphic.
        # The wallpaper dial is an open, slightly wide ellipse with its dot
        # near the lower-right; draw the animated arcs around that exact point.
        dial_cx, dial_cy = 906.0, 506.0
        dial_outer_rect = QRectF(dial_cx - 39.0, dial_cy - 35.0, 78.0, 70.0)
        # Make the sweep travel around the upper half of the gauge, not through
        # the bottom chart/edge where a full circle would look misaligned.
        dial_phase = (a * 0.85) % 80.0
        dial_blue_start = int((15.0 + dial_phase) * 16)
        set_pen(QColor(32, 158, 255, int(20 + 18 * glow)), 8.0)
        painter.drawArc(dial_outer_rect, dial_blue_start, 72 * 16)
        set_pen(QColor(44, 218, 255, int(55 + 35 * glow)), 4.0)
        painter.drawArc(dial_outer_rect, dial_blue_start, 72 * 16)
        set_pen(QColor(83, 245, 255, int(155 + 75 * glow)), 1.9)
        painter.drawArc(dial_outer_rect, dial_blue_start, 72 * 16)

        dial_inner_rect = QRectF(dial_cx - 30.0, dial_cy - 27.0, 60.0, 54.0)
        dial_amber_start = int((30.0 + ((-a * 0.75) % 90.0)) * 16)
        set_pen(QColor(255, 155, 34, int(24 + 20 * glow)), 7.0)
        painter.drawArc(dial_inner_rect, dial_amber_start, 58 * 16)
        set_pen(QColor(255, 184, 55, int(155 + 80 * glow)), 1.9)
        painter.drawArc(dial_inner_rect, dial_amber_start, 58 * 16)
        dial_theta = math.radians(10.0 + ((a * 0.65) % 160.0))
        dial_x = dial_cx + math.cos(dial_theta) * 34.0
        dial_y = dial_cy - math.sin(dial_theta) * 29.0
        set_pen(QColor(180, 255, 255, 220), 1.15)
        painter.drawLine(QPointF(dial_cx, dial_cy), QPointF(dial_x, dial_y))
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(255, 236, 130, 235))
        painter.drawEllipse(QPointF(dial_x, dial_y), 2.0, 2.0)

        painter.restore()
        painter.end()

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        self._place_overlays()

    def _place_overlays(self):
        scale, left, top = self._canvas_transform()

        def place(widget, x, y, w, h, points):
            widget.setGeometry(
                round(left + x * scale), round(top + y * scale),
                max(1, round(w * scale)), max(1, round(h * scale)),
            )
            family = "Roboto" if widget is self.speech_label else "Consolas"
            font = QFont(family)
            font.setStyleHint(QFont.SansSerif if widget is self.speech_label else QFont.Monospace)
            font.setBold(widget is self.speech_label or widget is self.status_label)
            font.setPointSizeF(max(7.0, points * scale * (0.78 if widget is self.speech_label else 0.9)))
            widget.setFont(font)

        # Small status/time labels blend into existing technical edge space.
        place(self.clock_label, 795, 8, 108, 20, 8.8)
        place(self.date_label, 795, 29, 110, 15, 6.0)
        # Live status sits over the matching status row in the reference image.
        place(self.status_label, 33, 49, 250, 17, 8.0)
        # Latest recognized command panel sits directly below the online/listening status.
        self.user_command_panel.setGeometry(
            round(left + 27 * scale), round(top + 44 * scale),
            max(1, round(260 * scale)), max(1, round(66 * scale)),
        )
        # Align the timer/reminder panel's left edge with the user command panel.
        # When active, the schedule replaces the static left-side menu area.
        self.schedule_panel.setGeometry(
            round(left + 27 * scale), round(top + 132 * scale),
            max(1, round(225 * scale)), max(1, round(185 * scale)),
        )
        # The new circular stopwatch sits below the existing Timer & Reminders panel.
        self.stopwatch_panel.setGeometry(
            round(left + 27 * scale), round(top + 325 * scale),
            max(1, round(225 * scale)), max(1, round(185 * scale)),
        )
        # Chat window on the right; it is only shown during AI questions.
        self.chat_panel.setGeometry(
            round(left + 680 * scale), round(top + 190 * scale),
            max(1, round(260 * scale)), max(1, round(175 * scale)),
        )
        # Speech caption is a borderless circular fade centered on the reactor core.
        # The square geometry produces a true circular glow instead of a rounded box.
        place(self.speech_label, 395, 173, 160, 160, 8.0)
        # Camera preview sits below the clock in the upper-right HUD area.
        # It has its own space, separate from the AI chat panel below it.
        self.camera_preview_panel.setGeometry(
            round(left + 690 * scale), round(top + 50 * scale),
            max(1, round(250 * scale)), max(1, round(135 * scale)),
        )
        # A dedicated telemetry card sits in the open lower-right HUD region.
        self.metrics_panel.setGeometry(
            round(left + 700 * scale), round(top + 398 * scale),
            max(1, round(230 * scale)), max(1, round(74 * scale)),
        )

    def start_engine(self):
        self.status_signal.emit("JARVIS ONLINE  /  LISTENING")
        self.engine_thread = threading.Thread(target=self._run_jarvis, daemon=True)
        self.engine_thread.start()

    def _run_jarvis(self):
        try:
            jarvis.main()
            self.status_signal.emit("VOICE ENGINE STOPPED")
        except Exception as exc:
            print("JARVIS GUI THREAD ERROR:", exc)
            self.status_signal.emit("ENGINE ERROR  /  CHECK TERMINAL")

    def _show_streamed_speech(self, full_text, chunk, first_chunk):
        """Update the HUD and one chat response incrementally as Ollama emits sentences."""
        self.is_speaking = True
        self.caption_timer.stop()
        self.speech_clear_timer.stop()
        full_text = " ".join(str(full_text).split()).strip()
        chunk = " ".join(str(chunk).split()).strip()
        if not full_text:
            return

        # Keep one continuous JARVIS message in the chat panel.
        if first_chunk:
            if self.chat_session_active and self.chat_awaiting_response:
                self._append_chat_message("JARVIS", chunk)
                self.chat_awaiting_response = False
            self._stream_chat_has_message = bool(self.chat_session_active)
        elif self.chat_session_active and getattr(self, "_stream_chat_has_message", False) and chunk:
            cursor = self.chat_panel.textCursor()
            cursor.movePosition(QTextCursor.End)
            cursor.insertText(" " + chunk)
            self.chat_panel.setTextCursor(cursor)
            self.chat_panel.verticalScrollBar().setValue(
                self.chat_panel.verticalScrollBar().maximum()
            )

        self.speech_full_text = full_text
        self.speech_words = full_text.split()
        self.speech_word_index = len(self.speech_words)
        scale, _, _ = self._canvas_transform()
        available = self.speech_label.rect().adjusted(25, 20, -25, -20)
        chosen_font = QFont("Roboto")
        chosen_font.setStyleHint(QFont.SansSerif)
        chosen_font.setBold(True)
        for points in (8.2, 7.8, 7.4, 7.0, 6.6, 6.2, 5.8, 5.4):
            candidate = QFont("Roboto")
            candidate.setStyleHint(QFont.SansSerif)
            candidate.setBold(True)
            candidate.setPointSizeF(max(5.5, points * scale * 0.78))
            bounds = QFontMetrics(candidate).boundingRect(
                available, Qt.TextWordWrap | Qt.AlignCenter, full_text
            )
            chosen_font = candidate
            if bounds.height() <= available.height():
                break

        self.speech_label.setFont(chosen_font)
        self.speech_label.setText(full_text)
        self.speech_label.show()
        self.speech_label.raise_()
        self.link_status = "STREAMING / SPEAKING"
        fallback_ms = max(12000, 5000 + len(self.speech_words) * 700)
        self.speech_clear_timer.start(fallback_ms)

    def _show_speech(self, text):
        """Reveal JARVIS speech and activate the circular HUD animation."""
        self.is_speaking = True
        self.caption_timer.stop()
        self.speech_clear_timer.stop()

        self.speech_full_text = " ".join(str(text).split()).strip()
        if self.chat_session_active and self.chat_awaiting_response:
            acknowledgement = self.speech_full_text.lower().strip()
            common_acknowledgements = {
                "yes sir.", "yes sir", "certainly, sir.", "right away, sir.",
                "as you wish, sir.", "of course, sir."
            }
            if acknowledgement not in common_acknowledgements:
                self._append_chat_message("JARVIS", self.speech_full_text)
                self.chat_awaiting_response = False
        self.speech_words = self.speech_full_text.split()
        self.speech_word_index = 0

        if not self.speech_words:
            self._clear_speech()
            return

        # Pick a font size that allows the complete response to fit in the HUD aperture.
        scale, _, _ = self._canvas_transform()
        chosen_font = QFont("Roboto")
        chosen_font.setStyleHint(QFont.SansSerif)
        chosen_font.setBold(True)
        available = self.speech_label.rect().adjusted(25, 20, -25, -20)
        for points in (8.2, 7.8, 7.4, 7.0, 6.6, 6.2, 5.8, 5.4):
            candidate = QFont("Roboto")
            candidate.setStyleHint(QFont.SansSerif)
            candidate.setBold(True)
            candidate.setPointSizeF(max(5.5, points * scale * 0.78))
            metrics = QFontMetrics(candidate)
            bounds = metrics.boundingRect(
                available,
                Qt.TextWordWrap | Qt.AlignCenter,
                self.speech_full_text,
            )
            chosen_font = candidate
            if bounds.height() <= available.height():
                break

        self.speech_label.setFont(chosen_font)
        self.speech_label.setText("")
        self.speech_label.show()
        self.speech_label.raise_()
        self.link_status = "SPEAKING / CAPTION ACTIVE"

        # Safety timeout if the speech engine does not signal completion.
        fallback_ms = max(12000, 5000 + len(self.speech_words) * 700)
        self.speech_clear_timer.start(fallback_ms)

        self._reveal_next_word()
        if self.speech_word_index < len(self.speech_words):
            self.caption_timer.start()

    def _reveal_next_word(self):
        """Add one more word as the voice response progresses."""
        if self.speech_word_index >= len(self.speech_words):
            self.caption_timer.stop()
            return

        self.speech_word_index += 1
        visible = " ".join(self.speech_words[:self.speech_word_index])
        self.speech_label.setText(visible)
        self.speech_label.show()
        self.speech_label.raise_()

        if self.speech_word_index >= len(self.speech_words):
            self.caption_timer.stop()

    def _finish_caption(self):
        """Return the gold rays to idle motion and briefly keep the caption."""
        self.is_speaking = False
        self.caption_timer.stop()
        if self.speech_full_text:
            self.speech_label.setText(self.speech_full_text)
            self.speech_label.show()
            self.speech_label.raise_()
            self.speech_clear_timer.start(1800)
        else:
            self._clear_speech()

        if self.chat_session_active and not self.chat_awaiting_response:
            self.chat_hide_timer.start(2200)

    def _clear_speech(self):
        """Clear the caption and stop caption timers."""
        if hasattr(self, "caption_timer"):
            self.caption_timer.stop()
        if hasattr(self, "speech_clear_timer"):
            self.speech_clear_timer.stop()
        if hasattr(self, "speech_label"):
            self.speech_label.clear()
            self.speech_label.hide()
        self.speech_words = []
        self.speech_word_index = 0
        self.speech_full_text = ""

    def _show_status(self, text):
        self.status_text = str(text)
        self.status_label.setText("●  " + self.status_text)

    def refresh_dashboard(self):
        try:
            cpu = int(psutil.cpu_percent(interval=None))
            ram = int(psutil.virtual_memory().percent)
            battery = psutil.sensors_battery()
            bat_text = "N/A" if battery is None else f"{int(battery.percent)}%"
            self.metrics_panel.set_metrics(cpu, ram, bat_text)
            now = datetime.datetime.now()
            self.clock_label.setText(now.strftime("%H:%M:%S"))
            self.date_label.setText(now.strftime("%a  |  %d %b %Y").upper())
        except Exception as exc:
            print("HUD refresh error:", exc)

    
    def _exit_jarvis_from_gui(self):
        """Close the JARVIS HUD without shutting down Windows."""
        print("JARVIS: Closing HUD.")

        self.close()

        app = QApplication.instance()
        if app is not None:
            app.quit()

    
    def _shutdown_pc_from_gui(self):
        print("PC shutdown blocked for safety.")
        self.status_text = "SHUTDOWN BLOCKED"
        self.update()



    def closeEvent(self, event):  # noqa: N802
        self.animation_timer.stop()
        self.telemetry_timer.stop()
        self.schedule_timer.stop()
        self.stopwatch_display_timer.stop()
        self.chat_hide_timer.stop()
        self.camera_preview_timer.stop()
        if getattr(jarvis, "speech_callback", None) is not None:
            jarvis.speech_callback = None
        if hasattr(jarvis, "speech_stream_callback"):
            jarvis.speech_stream_callback = None
        if hasattr(jarvis, "speech_finished_callback"):
            jarvis.speech_finished_callback = None
        if hasattr(jarvis, "shutdown_callback"):
            jarvis.shutdown_callback = None
        if hasattr(jarvis, "exit_callback"):
            jarvis.exit_callback = None
        if hasattr(jarvis, "command_callback"):
            jarvis.command_callback = None
        event.accept()


def main():
    print("=" * 50)
    print("        J.A.R.V.I.S. TACTICAL HUD")
    print("=" * 50)
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = JarvisHUD()
    window.showMaximized()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()

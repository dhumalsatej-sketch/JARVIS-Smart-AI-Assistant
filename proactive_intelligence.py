
import ctypes
import random
import threading
import time
from datetime import datetime

import psutil
import requests


class ProactiveIntelligence:
    """Proactive behavior for the existing JARVIS assistant."""

    def __init__(self, speak_callback, is_busy_callback=None):
        self.speak = speak_callback
        self.is_busy = is_busy_callback or (lambda: False)

        self.enabled = True
        self.running = False
        self.lock = threading.RLock()
        self.thread = None

        # Timing settings: automatic proactive remarks every 10 minutes.
        # The monitor checks every 10 seconds, so a remark can be delayed by
        # at most roughly one check cycle when JARVIS is busy.
        self.check_interval = 10
        self.remark_interval_seconds = 10 * 60

        # Monitoring settings
        self.ram_threshold = 85
        self.cpu_threshold = 90
        self.network_check_interval = 300

        self.last_remark_time = 0
        self.last_proactive_remark_time = time.time()
        self.last_network_check = 0
        self.last_network_status = None
        self.last_high_ram_alert = 0
        self.last_high_cpu_alert = 0
        self.last_idle_state = False
        self.last_remark = ""
        self.silenced_until = 0
        self.last_user_activity = time.time()

        self.remarks = [
            "Boss, shall we build something interesting today?",
            "I'm right here if you need a hand.",
            "Boss, is the code working, or is another error testing our patience?",
            "Got a new project idea, Boss?",
            "I hope your code is behaving better than expected today.",
            "Boss, ready to turn another idea into a working project?",
            "Everything is quiet. Are you planning something interesting?",
        ]

        self.coding_remarks = [
            "Boss, have you saved your code recently?",
            "Would you like me to help investigate any coding errors?",
            "Boss, remember to test your code before calling it finished.",
            "Working on another feature, Boss? Let me know if you need help.",
        ]

    def mark_user_activity(self):
        """Record a recognized voice command as user activity."""
        self.last_user_activity = time.time()
        self.last_idle_state = False

    # ---------------- WINDOWS IDLE DETECTION ----------------

    @staticmethod
    def get_idle_seconds():
        """Return Windows keyboard/mouse inactivity in seconds."""
        try:
            class LASTINPUTINFO(ctypes.Structure):
                _fields_ = [
                    ("cbSize", ctypes.c_uint),
                    ("dwTime", ctypes.c_uint),
                ]

            info = LASTINPUTINFO()
            info.cbSize = ctypes.sizeof(LASTINPUTINFO)

            if not ctypes.windll.user32.GetLastInputInfo(
                ctypes.byref(info)
            ):
                return 0

            tick = ctypes.windll.kernel32.GetTickCount()
            elapsed_ms = (tick - info.dwTime) & 0xFFFFFFFF
            return elapsed_ms / 1000.0

        except Exception:
            return 0

    @staticmethod
    def get_active_window_title():
        """Read the title of the currently active Windows window."""
        try:
            user32 = ctypes.windll.user32
            hwnd = user32.GetForegroundWindow()

            if not hwnd:
                return ""

            length = user32.GetWindowTextLengthW(hwnd)
            buffer = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buffer, length + 1)

            return buffer.value.lower()

        except Exception:
            return ""

    def is_coding_window(self):
        title = self.get_active_window_title()

        coding_keywords = (
            "visual studio code",
            " - vscode",
            "pycharm",
            "python",
            "eclipse",
            "intellij",
            "jupyter",
            "notepad++",
        )

        return any(word in title for word in coding_keywords)

    # ---------------- SPEECH CONTROL ----------------

    def safe_speak(self, message, force=False):
        """Queue speech only when proactive speech is permitted."""
        with self.lock:
            if not self.enabled or not self.running:
                return False

            if time.time() < self.silenced_until:
                return False

            if self.is_busy():
                return False

            # Prevent frequent repeated announcements. Explicit user-requested
            # tests and enable/resume confirmations may bypass this short cooldown.
            if not force and time.time() - self.last_remark_time < 8:
                return False

            self.last_remark_time = time.time()
            self.last_remark = message

        try:
            self.speak(message)
            # A proactive alert/test also counts as a recent announcement, so
            # JARVIS doesn't immediately follow it with a casual remark.
            with self.lock:
                self.last_proactive_remark_time = time.time()
            return True
        except Exception as exc:
            print(f"[Proactive Intelligence] Speech error: {exc}")
            return False

    def test_remark(self):
        return self.safe_speak(
            "Proactive intelligence is working, Boss.", force=True
        )

    def enable(self):
        with self.lock:
            self.enabled = True
            self.silenced_until = 0

        self.safe_speak("Proactive mode is enabled, Boss.", force=True)

    def disable(self):
        with self.lock:
            self.enabled = False

        # Do not speak here; the user requested silence.
        print("[Proactive Intelligence] Disabled.")

    def be_quiet(self, minutes=30):
        with self.lock:
            self.silenced_until = time.time() + minutes * 60
            # After quiet mode expires, wait a fresh 10 minutes before the next
            # casual remark instead of speaking immediately on the first tick.
            self.last_proactive_remark_time = self.silenced_until

        # Do not interrupt the user to confirm silence.
        print(f"[Proactive Intelligence] Quiet for {minutes} minutes.")

    def resume(self):
        with self.lock:
            self.silenced_until = 0
            self.enabled = True
            self.last_proactive_remark_time = time.time()

        self.safe_speak("I'm back, Boss. I'll keep checking in about every ten minutes.", force=True)

    # ---------------- SYSTEM MONITORING ----------------

    def check_system_resources(self):
        try:
            ram = psutil.virtual_memory().percent
            cpu = psutil.cpu_percent(interval=None)
            now = time.time()

            if ram >= self.ram_threshold:
                if now - self.last_high_ram_alert >= 600:
                    if self.safe_speak(
                        f"Boss, RAM usage is at {ram:.0f} percent. "
                        "Would you like to check which applications "
                        "are using the most memory?"
                    ):
                        self.last_high_ram_alert = now

            if cpu >= self.cpu_threshold:
                if now - self.last_high_cpu_alert >= 600:
                    if self.safe_speak(
                        f"Boss, CPU usage is at {cpu:.0f} percent. "
                        "Your system may be under heavy load."
                    ):
                        self.last_high_cpu_alert = now

        except Exception as exc:
            print(f"[Proactive Intelligence] Resource check: {exc}")

    def check_internet(self):
        now = time.time()

        if now - self.last_network_check < self.network_check_interval:
            return

        self.last_network_check = now

        try:
            response = requests.get(
                "https://www.google.com/generate_204",
                timeout=4,
            )
            connected = response.status_code in (200, 204)

        except requests.RequestException:
            connected = False

        previous = self.last_network_status
        self.last_network_status = connected

        # Announce only a confirmed status change after the first check.
        if previous is not None and previous != connected:
            if connected:
                self.safe_speak("Boss, the internet connection is back.")
            else:
                self.safe_speak(
                    "Boss, I cannot reach the internet. "
                    "Please check your connection."
                )

    # ---------------- SMART PROACTIVE REMARKS ----------------

    def maybe_make_remark(self):
        """Speak a conversational remark automatically about every 10 minutes.

        The schedule does not depend on Windows idle time. It does defer while
        JARVIS is speaking, dictating, or typing, and while quiet mode is active.
        """
        if not self.enabled:
            return

        now = time.time()
        if now < self.silenced_until:
            return

        if self.is_busy():
            return

        if now - self.last_proactive_remark_time < self.remark_interval_seconds:
            return

        if self.is_coding_window():
            options = self.coding_remarks
        else:
            options = self.remarks

        # Avoid saying the same casual remark twice in a row.
        choices = [item for item in options if item != self.last_remark]
        message = random.choice(choices or options)
        self.safe_speak(message)

    # ---------------- BACKGROUND WORKER ----------------

    def _monitor_loop(self):
        psutil.cpu_percent(interval=None)

        while self.running:
            try:
                if self.enabled and time.time() >= self.silenced_until:
                    self.check_system_resources()
                    self.check_internet()
                    self.maybe_make_remark()

            except Exception as exc:
                print(f"[Proactive Intelligence] Monitor error: {exc}")

            time.sleep(self.check_interval)

    def start(self):
        if self.running:
            return

        self.enabled = True  # Automatically enabled each time JARVIS starts.
        self.last_proactive_remark_time = time.time()
        self.running = True
        self.thread = threading.Thread(
            target=self._monitor_loop,
            name="JARVIS-Proactive-Monitor",
            daemon=True,
        )
        self.thread.start()
        print("[Proactive Intelligence] Started.")

    def stop(self):
        self.running = False
        print("[Proactive Intelligence] Stopped.")

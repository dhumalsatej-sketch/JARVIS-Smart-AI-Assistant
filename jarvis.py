import sys
# Set pywinauto COM threading mode to STA
sys.coinit_flags = 2

import speech_recognition as sr
import win32com.client
import datetime
import pythoncom
import webbrowser
import os
import re
import json
from urllib.parse import quote
import psutil
import random
import screen_brightness_control as sbc
import time
import subprocess
import shutil
import socket
from openai import OpenAI
import pyautogui
import requests
import threading
import queue
import sqlite3
import wikipedia
import re
from proactive_intelligence import ProactiveIntelligence

_typing_stop_event = threading.Event()
_typing_thread = None
_typing_mode_active = False
_typing_queue = queue.Queue()

# Lightweight, explicit-command video recording state.
_RECORDINGS_ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Recordings")
_RECORDING_LOCK = threading.RLock()
_RECORDING_SESSIONS = {"camera": None, "screen": None}
_SCREEN_RECORDING_FPS = 6  # deliberately modest to reduce CPU load
_SCREEN_RECORDING_MAX_SIZE = (1280, 720)
_CAMERA_RECORDING_FPS = 15

wikipedia.set_user_agent(
    "JARVISAssistant/1.0 (personal project)"
)



last_window_handle = None

# ============================================================
# REMINDER / TIMER / STOPWATCH STATE
# ============================================================

reminders = []
active_timer_end = None
stopwatch_start = None
stopwatch_elapsed = 0.0

# Local, offline-friendly notes and task storage.
MANAGEMENT_DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jarvis_management.db")
_note_dictation_active = False
_active_note_title = ""
_active_note_text = ""
print("Initializing JARVIS...")

# ============================================================
# AI CONFIGURATION
# ============================================================

# ============================================================
# LOCAL AI CONFIGURATION - OLLAMA
# ============================================================

try:
    ai_client = OpenAI(
        base_url="http://localhost:11434/v1/",
        api_key="ollama"
    )
    print("Local AI connected: Llama 3.2 3B")

except Exception as e:
    ai_client = None
    print("Local AI initialization error:", e)

ai_conversation_history = []

# ============================================================
# AI CONVERSATION MEMORY
# ============================================================

ai_conversation_history = []

# ============================================================
# VOICE ENGINE
# ============================================================

engine = None
speech_callback = None
speech_stream_callback = None
speech_finished_callback = None
_synchronous_speech_active = False


# ============================================================
# INITIALIZE VOICE ENGINE
# ============================================================

def initialize_voice():

    global engine

    try:

        engine = win32com.client.Dispatch(
            "SAPI.SpVoice"
        )

        voices = engine.GetVoices()

        if voices.Count > 0:

            engine.Voice = voices.Item(0)

        engine.Rate = 0
        engine.Volume = 100

        print(
            "JARVIS voice engine initialized."
        )

        return True

    except Exception as e:

        print(
            "Voice initialization error:",
            e
        )

        engine = None

        return False


# ============================================================
# VOICE-BASED SALUTATION (APPROXIMATE PITCH HEURISTIC)
# ============================================================
from collections import deque

VOICE_ADDRESS_SETTINGS_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "jarvis_voice_address_settings.json"
)
_CURRENT_HONORIFIC = "Sir"
_HONORIFIC_MODE = "auto"  # "auto" follows confident pitch estimates; "manual" respects the user's choice.
_RECENT_VOICE_PITCHES = deque(maxlen=5)


def _load_voice_address_settings():
    """Load a previous automatic estimate, but never load a manual/off mode."""
    global _CURRENT_HONORIFIC, _HONORIFIC_MODE
    _HONORIFIC_MODE = "auto"  # Automatic salutation is permanently enabled.
    try:
        with open(VOICE_ADDRESS_SETTINGS_PATH, "r", encoding="utf-8") as fh:
            config = json.load(fh)
        saved_mode = str(config.get("mode", "auto")).lower().strip()
        honorific = str(config.get("honorific", "Sir")).strip().title()
        # Ignore old manual settings from earlier versions, so a stale setting
        # cannot override automatic pitch-based selection at startup.
        if saved_mode == "auto" and honorific in {"Sir", "Mam"}:
            _CURRENT_HONORIFIC = honorific
    except (OSError, ValueError, TypeError):
        pass


def _save_voice_address_settings():
    try:
        with open(VOICE_ADDRESS_SETTINGS_PATH, "w", encoding="utf-8") as fh:
            json.dump(
                {"honorific": _CURRENT_HONORIFIC, "mode": "auto"},
                fh, ensure_ascii=False, indent=2
            )
    except OSError as exc:
        print("Could not save voice address preference:", exc)


def _set_voice_honorific(honorific, mode="auto"):
    """Set the current fallback title without allowing manual mode to persist."""
    global _CURRENT_HONORIFIC, _HONORIFIC_MODE
    _CURRENT_HONORIFIC = "Mam" if str(honorific).strip().lower() in {"mam", "ma'am", "ma’am"} else "Sir"
    _HONORIFIC_MODE = "auto"
    _save_voice_address_settings()
    print(f"Voice address set to {_CURRENT_HONORIFIC} (automatic mode always on).")


def _update_voice_honorific_from_pitch(pitch_hz):
    """Update the salutation only when the current recognized utterance has a clear pitch range.

    This is a pitch heuristic, not gender identification. Use the current utterance
    rather than a rolling history so a different speaker can be recognized promptly.
    """
    global _CURRENT_HONORIFIC
    # There is intentionally no disable/manual mode: every usable pitch estimate
    # can update the title automatically.
    if pitch_hz is None:
        return
    try:
        pitch_hz = float(pitch_hz)
    except (TypeError, ValueError):
        return
    if not 60 <= pitch_hz <= 350:
        return

    # Keep a deliberate overlap band: confident decisions only.
    # Voice pitch varies across people and with emotion, language, and loudness.
    if pitch_hz <= 145:
        chosen = "Sir"
    elif pitch_hz >= 185:
        chosen = "Mam"
    else:
        print(f"Voice salutation unchanged: pitch {pitch_hz:.1f} Hz is in the overlap band (145-185 Hz).")
        return

    if chosen != _CURRENT_HONORIFIC:
        _CURRENT_HONORIFIC = chosen
        _save_voice_address_settings()
        print(f"Automatic voice salutation changed to {chosen} (current utterance pitch {pitch_hz:.1f} Hz).")
    else:
        print(f"Automatic voice salutation remains {chosen} (current utterance pitch {pitch_hz:.1f} Hz).")


def _estimate_voice_pitch_from_audio(audio_data):
    """Estimate median fundamental frequency using a YIN-style difference method.

    The estimator is dependency-free and deliberately analyzes multiple voiced
    frames, rejecting weak or inconsistent measurements. It returns Hz, or None
    when the sample is too noisy/short. It cannot establish a speaker's gender.
    """
    import math
    from array import array

    raw = audio_data.get_raw_data(convert_rate=16000, convert_width=2)
    samples = array("h")
    samples.frombytes(raw)
    if sys.byteorder != "little":
        samples.byteswap()

    sample_rate = 16000
    # Analyze up to three seconds from the recognized utterance; later silence
    # is not useful, while more than two seconds often improves stability.
    samples = samples[:sample_rate * 3]
    frame_length = 640       # 40 ms
    frame_step = 320         # 20 ms
    min_lag = 46             # about 348 Hz
    max_lag = 246            # about 65 Hz
    compare_length = frame_length - max_lag
    frame_estimates = []

    if len(samples) < frame_length:
        return None

    for start in range(0, len(samples) - frame_length + 1, frame_step):
        raw_frame = samples[start:start + frame_length]
        mean_value = sum(raw_frame) / frame_length
        frame = [float(value) - mean_value for value in raw_frame]
        rms = math.sqrt(sum(value * value for value in frame) / frame_length)
        # Lower this threshold a little for quieter microphones while still
        # ignoring silence and most room noise.
        if rms < 100:
            continue

        # Difference function used by YIN. A fixed comparison window keeps the
        # lag values comparable and reduces a bias towards shorter lags.
        difference = [0.0] * (max_lag + 1)
        for lag in range(1, max_lag + 1):
            total = 0.0
            for index in range(compare_length):
                delta = frame[index] - frame[index + lag]
                total += delta * delta
            difference[lag] = total

        # Cumulative mean normalized difference.
        cmnd = [1.0] * (max_lag + 1)
        cumulative = 0.0
        for lag in range(1, max_lag + 1):
            cumulative += difference[lag]
            if cumulative > 0.0:
                cmnd[lag] = difference[lag] * lag / cumulative

        candidate = None
        threshold = 0.20
        lag = min_lag
        while lag <= max_lag:
            if cmnd[lag] < threshold:
                # Follow this trough to its local minimum.
                while lag < max_lag and cmnd[lag + 1] < cmnd[lag]:
                    lag += 1
                candidate = lag
                break
            lag += 1

        # No threshold crossing: accept only a clearly defined minimum.
        if candidate is None:
            best_lag = min(range(min_lag, max_lag + 1), key=lambda item: cmnd[item])
            if cmnd[best_lag] < 0.32:
                candidate = best_lag

        if candidate is None:
            continue

        # Parabolic interpolation around the trough for sub-sample precision.
        refined_lag = float(candidate)
        if min_lag < candidate < max_lag:
            left = cmnd[candidate - 1]
            center = cmnd[candidate]
            right = cmnd[candidate + 1]
            denominator = left - (2.0 * center) + right
            if abs(denominator) > 1e-9:
                offset = 0.5 * (left - right) / denominator
                refined_lag += max(-0.5, min(0.5, offset))

        if refined_lag <= 0:
            continue
        pitch_hz = sample_rate / refined_lag
        quality = cmnd[candidate]
        if 60 <= pitch_hz <= 350 and quality < 0.32:
            frame_estimates.append((pitch_hz, quality))

    # At least five voiced, reasonably periodic frames are needed for a useful
    # command-level estimate. This prevents a single noise spike changing title.
    if len(frame_estimates) < 5:
        return None

    # Prefer good-quality frames. If there are few, keep all eligible frames.
    good = [pitch for pitch, quality in frame_estimates if quality <= 0.25]
    pitches = good if len(good) >= 5 else [pitch for pitch, _ in frame_estimates]
    pitches.sort()
    mid = len(pitches) // 2
    median_pitch = pitches[mid] if len(pitches) % 2 else (pitches[mid - 1] + pitches[mid]) / 2.0

    # Remove octave errors and occasional pitch-tracking outliers, then recompute.
    tolerance = max(30.0, median_pitch * 0.22)
    inliers = [pitch for pitch in pitches if abs(pitch - median_pitch) <= tolerance]
    if len(inliers) >= 5:
        inliers.sort()
        mid = len(inliers) // 2
        median_pitch = inliers[mid] if len(inliers) % 2 else (inliers[mid - 1] + inliers[mid]) / 2.0

    print(f"Voice pitch estimate: {median_pitch:.1f} Hz from {len(inliers) if len(inliers) >= 5 else len(pitches)} stable frames.")
    return median_pitch


def _personalize_honorific(text):
    """Replace only explicit forms of address in JARVIS-generated replies."""
    return re.sub(r"\b(?:sir|mam|ma['’]?am)\b", _CURRENT_HONORIFIC, str(text), flags=re.IGNORECASE)


_load_voice_address_settings()


# ============================================================
# SPEAK
# ============================================================

def speak(text):
    global engine, _synchronous_speech_active
    _synchronous_speech_active = True
    text = _personalize_honorific(text)

    print("JARVIS:", text)

    if speech_callback is not None:
        try:
            speech_callback(str(text))
        except Exception as e:
            print("GUI Speech Error:", e)

    try:
        if engine is None:
            try:
                engine = win32com.client.Dispatch("SAPI.SpVoice")
            except Exception as e:
                print("Voice initialization error:", e)
                return False

        print("VOICE:", text)
        engine.Rate = 0
        engine.Volume = 100
        engine.Speak(str(text), 0)
        print("VOICE DONE")
        return True

    except Exception as e:
        print("Voice Error:", e)
        engine = None
        return False

    finally:
        callback = globals().get("speech_finished_callback")
        if callback is not None:
            try:
                callback()
            except Exception as e:
                print("GUI Speech Finished Error:", e)
        _synchronous_speech_active = False


# ============================================================
# PROACTIVE INTELLIGENCE INTEGRATION
# ============================================================

# Proactive worker threads must not call the SAPI COM voice object directly.
# They queue a message; the existing JARVIS main/COM thread speaks it safely.
_proactive_speech_queue = queue.Queue()


def _queue_proactive_speech(text):
    _proactive_speech_queue.put(str(text))


def _is_proactive_busy():
    """Avoid proactive speech while dictating or while JARVIS is speaking."""
    typing_thread = globals().get("_typing_thread")
    typing_thread_active = bool(
        typing_thread is not None and typing_thread.is_alive()
        and globals().get("_typing_mode_active", False)
    )
    return bool(
        globals().get("_typing_mode_active", False)
        or globals().get("_note_dictation_active", False)
        or typing_thread_active
        or globals().get("_ai_async_speech_active", False)
        or globals().get("_synchronous_speech_active", False)
    )


def _clear_proactive_speech_queue():
    while True:
        try:
            _proactive_speech_queue.get_nowait()
            _proactive_speech_queue.task_done()
        except queue.Empty:
            break


def _speak_pending_proactive_message():
    """Speak one queued proactive message on the JARVIS COM thread."""
    try:
        message = _proactive_speech_queue.get_nowait()
    except queue.Empty:
        return

    try:
        if (
            _is_proactive_busy()
            or not proactive.enabled
            or time.time() < proactive.silenced_until
        ):
            print("[Proactive Intelligence] Skipped queued speech while busy/quiet.")
            return
        speak(message)
    finally:
        _proactive_speech_queue.task_done()


proactive = ProactiveIntelligence(
    speak_callback=_queue_proactive_speech,
    is_busy_callback=_is_proactive_busy,
)


# ============================================================
# MICROPHONE / LISTENING
# ============================================================

recognizer = sr.Recognizer()

# HIGH VOICE LISTENING SENSITIVITY
recognizer.dynamic_energy_threshold = True
recognizer.dynamic_energy_adjustment_damping = 0.10
recognizer.dynamic_energy_ratio = 1.25

# FASTER COMMAND DETECTION
recognizer.pause_threshold = 0.5
recognizer.phrase_threshold = 0.2
recognizer.non_speaking_duration = 0.3

listening_started = False


def calibrate_microphone():

    try:

        with sr.Microphone() as source:

            print("Calibrating microphone...")

            # Keep the room quiet during this short calibration.
            recognizer.adjust_for_ambient_noise(
                source,
                duration=0.8
            )

            print(
                "Microphone sensitivity threshold:",
                recognizer.energy_threshold
            )

    except Exception as e:
        print("Microphone calibration error:", e)

# Recognize English, Hindi and Marathi speech automatically
def recognize_multilingual(audio):
    candidates = []
    errors = []

    languages = ["en-IN", "hi-IN", "mr-IN"]

    for language in languages:
        try:
            result = recognizer.recognize_google(
                audio,
                language=language,
                show_all=True
            )

            alternatives = (
                result.get("alternative", [])
                if isinstance(result, dict)
                else []
            )

            for alternative in alternatives:
                transcript = alternative.get("transcript", "").strip()

                if not transcript:
                    continue

                confidence = alternative.get("confidence", 0.0)
                try:
                    score = float(confidence)
                except (TypeError, ValueError):
                    score = 0.0

                # Prefer Hindi/Marathi recognition for Devanagari text
                has_devanagari = bool(
                    re.search(r"[\u0900-\u097F]", transcript)
                )

                if has_devanagari and language in ("hi-IN", "mr-IN"):
                    score += 0.04
                elif not has_devanagari and language == "en-IN":
                    score += 0.02

                candidates.append((score, transcript, language))

        except sr.UnknownValueError:
            continue
        except sr.RequestError as error:
            errors.append(str(error))

    if not candidates:
        if errors:
            raise sr.RequestError(
                "Speech recognition failed: " + errors[0]
            )
        raise sr.UnknownValueError()

    best = max(candidates, key=lambda item: item[0])
    print("Detected speech language:", best[2])
    return best[1]


# Convert common Hindi, Marathi and Hinglish commands
# into the English command names already used by JARVIS.
def normalize_multilingual_command(command):
    text = re.sub(r"\s+", " ", command.lower().strip())
    text = text.replace("wi-fi", "wifi")

    aliases = {
        # YouTube
        "youtube kholo": "open youtube",
        "youtube khol": "open youtube",
        "youtube khol do": "open youtube",
        "youtube open karo": "open youtube",
        "यूट्यूब खोलो": "open youtube",
        "यूट्यूब खोल दो": "open youtube",
        "यूट्यूब उघड": "open youtube",
        "युट्युब उघड": "open youtube",
        "यूट्यूब उघडा": "open youtube",

        "youtube band karo": "close youtube",
        "youtube band kar": "close youtube",
        "यूट्यूब बंद करो": "close youtube",
        "यूट्यूब बंद कर": "close youtube",
        "यूट्यूब बंद करा": "close youtube",
        "यूट्यूब बंद कर": "close youtube",

        # Other applications
        "chrome kholo": "open chrome",
        "chrome khol do": "open chrome",
        "क्रोम खोलो": "open chrome",
        "क्रोम उघड": "open chrome",

        "google kholo": "open google",
        "गूगल खोलो": "open google",
        "गूगल उघड": "open google",

        "notepad kholo": "open notepad",
        "नोटपैड खोलो": "open notepad",

        "calculator kholo": "open calculator",
        "कॅल्क्युलेटर उघड": "open calculator",

        # Volume
        "volume badhao": "increase volume",
        "volume badha do": "increase volume",
        "आवाज बढ़ाओ": "increase volume",
        "आवाज वाढवा": "increase volume",
        "व्हॉल्यूम वाढवा": "increase volume",

        "volume kam karo": "decrease volume",
        "आवाज कम करो": "decrease volume",
        "आवाज कमी करा": "decrease volume",
        "व्हॉल्यूम कमी करा": "decrease volume",

        # Brightness
        "brightness badhao": "increase brightness",
        "ब्राइटनेस बढ़ाओ": "increase brightness",
        "ब्राइटनेस वाढवा": "increase brightness",
        "brightness kami kara": "decrease brightness",
        "ब्राइटनेस कमी करा": "decrease brightness",

        # Time and date
        "time batao": "time",
        "samay batao": "time",
        "कितने बजे हैं": "time",
        "समय बताओ": "time",
        "वेळ सांग": "time",
        "वेळ सांगा": "time",
        "किती वाजले": "time",

        "date batao": "date",
        "आज की तारीख बताओ": "date",
        "आजची तारीख सांगा": "date",

        # Music
        "gaana chalao": "play music",
        "gana chalao": "play music",
        "गाना चलाओ": "play music",
        "गाणं लावा": "play music",
        "गाणी लावा": "play music",
    }

    if text in aliases:
        return aliases[text]

    return text


# ============================================================
# INTERRUPTIBLE AI SPEECH
# ============================================================

_ai_async_speech_active = False
_ai_streaming_generation_active = False
_ai_stream_cancel_event = threading.Event()
_ai_stream_has_spoken = False


def is_ai_speaking():
    """Report AI generation/playback as active, including gaps between streamed sentences."""
    global engine, _ai_async_speech_active, _ai_streaming_generation_active

    if _ai_streaming_generation_active:
        return True
    if not _ai_async_speech_active or engine is None:
        return False

    try:
        return engine.Status.RunningState == 2
    except Exception:
        return _ai_async_speech_active


def speak_ai_async(text):
    """Speak a complete AI answer asynchronously (legacy non-streaming helper)."""
    global engine, _ai_async_speech_active
    try:
        if engine is None:
            engine = win32com.client.Dispatch("SAPI.SpVoice")
        if speech_callback is not None:
            try:
                speech_callback(str(text))
            except Exception as exc:
                print("GUI Speech Error:", exc)
        engine.Rate = 0
        engine.Volume = 100
        engine.Speak(str(text), 1 | 2)
        _ai_async_speech_active = True
        print("JARVIS is speaking asynchronously.")
        return True
    except Exception as exc:
        print("Async Speech Error:", exc)
        _ai_async_speech_active = False
        speak(text)
        return False


def _speak_ai_stream_chunk(chunk, full_text, first_chunk):
    """Display a generated sentence and queue that sentence for immediate asynchronous speech."""
    global engine, _ai_async_speech_active, _ai_stream_has_spoken
    chunk = str(chunk or "").strip()
    if not chunk or _ai_stream_cancel_event.is_set():
        return False
    try:
        if engine is None:
            engine = win32com.client.Dispatch("SAPI.SpVoice")
        stream_callback = globals().get("speech_stream_callback")
        if callable(stream_callback):
            try:
                stream_callback(str(full_text), chunk, bool(first_chunk))
            except Exception as exc:
                print("GUI Streaming Speech Error:", exc)
        elif speech_callback is not None:
            try:
                speech_callback(str(full_text))
            except Exception as exc:
                print("GUI Speech Error:", exc)
        engine.Rate = 0
        engine.Volume = 100
        # Queue this sentence asynchronously without purging earlier sentences.
        engine.Speak(chunk, 1)
        _ai_async_speech_active = True
        if not _ai_stream_has_spoken:
            print("JARVIS is speaking streamed response asynchronously.")
        _ai_stream_has_spoken = True
        return True
    except Exception as exc:
        print("Streaming Speech Error:", exc)
        _ai_async_speech_active = False
        speak(chunk)
        return False


def stop_ai_speaking():
    """Stop current AI playback and cancel any response still arriving from Ollama."""
    global engine, _ai_async_speech_active, _ai_streaming_generation_active
    _ai_stream_cancel_event.set()
    _ai_streaming_generation_active = False
    try:
        if engine is not None:
            engine.Speak("", 2)
    except Exception as exc:
        print("Stop AI Speech Error:", exc)
    finally:
        _ai_async_speech_active = False
        callback = globals().get("speech_finished_callback")
        if callable(callback):
            try:
                callback()
            except Exception as exc:
                print("GUI Speech Finished Error:", exc)


def check_ai_speech_finished():
    """Update the GUI only after generation has ended and queued speech has finished."""
    global _ai_async_speech_active
    if _ai_streaming_generation_active:
        return
    if _ai_async_speech_active and not is_ai_speaking():
        _ai_async_speech_active = False
        callback = globals().get("speech_finished_callback")
        if callback is not None:
            try:
                callback()
            except Exception as exc:
                print("GUI Speech Finished Error:", exc)


def listen(ai_interrupt_mode=False):
    """Listen for a command; use shorter audio chunks during AI speech."""

    global listening_started

    try:

        with sr.Microphone() as source:

            if not listening_started:

                print("\nI Am Listening...")
                listening_started = True

            # Short chunks let the main loop react to "Jarvis, stop" while
            # an asynchronous AI answer is playing. Normal command listening
            # keeps the original timeout and phrase limit.
            audio = recognizer.listen(
                source,
                timeout=1.2 if ai_interrupt_mode else 4,
                phrase_time_limit=3.5 if ai_interrupt_mode else 10
            )

        # Recognize speech first. Only analyze pitch when the clip actually
        # contains a recognized utterance; this prevents room noise/silence from
        # changing the current salutation.
        command = recognizer.recognize_google(audio)

        try:
            pitch_estimate = _estimate_voice_pitch_from_audio(audio)
            if pitch_estimate is not None:
                _update_voice_honorific_from_pitch(pitch_estimate)
        except Exception as pitch_exc:
            # Pitch detection must never block ordinary voice commands.
            print("Automatic salutation pitch estimate skipped:", pitch_exc)

        command = command.lower()

        command = command.replace("wi-fi", "wifi")

        print("YOU:", command)
        callback = globals().get("command_callback")

        if callable(callback):
            try:
                callback(command)
            except Exception as e:
                print("GUI Command Display Error:", e)

        return command

    except sr.WaitTimeoutError:

        return ""

    except sr.UnknownValueError:
    # Ignore music and unintelligible background audio
        return ""

    except sr.RequestError as e:

        print(
            "Speech recognition service error:",
            e
        )

        speak(
            "Sir, I am having trouble connecting to the speech recognition service."
        )

        return ""

    except Exception as e:

        print(
            "Microphone Error:",
            e
        )

        return ""

# ============================================================
# LOCAL AI CONVERSATION
# ============================================================

def ask_ai(question):
    """Stream a local Ollama answer; display and speak each complete sentence as it arrives."""
    global ai_conversation_history, _ai_streaming_generation_active
    global _ai_stream_cancel_event, _ai_stream_has_spoken

    if ai_client is None:
        speak("Sir, the local AI service is not configured.")
        return
    question = str(question).strip()
    if not question:
        speak("Please ask me a question, Sir.")
        return

    messages = [
        {
            "role": "system",
            "content": (
                "You are JARVIS, a helpful, accurate and natural conversational assistant. "
                f"When directly addressing the user, use the user's current form of address: {_CURRENT_HONORIFIC}. "
                "This is only a salutation preference, not a verified statement about the user's gender. "
                "Answer the actual question and use recent context for follow-ups. "
                "Do not invent facts; admit uncertainty or missing information. "
                "Explain complex topics simply, with steps or examples when useful. "
                "Match the user's latest language (English, Hindi, Marathi or Hinglish) unless asked otherwise. "
                "Be concise by default, but provide detail when requested. "
                "Avoid repetition and long preambles. Do not reveal hidden reasoning."
            ),
        }
    ]
    messages.extend(ai_conversation_history[-8:])
    messages.append({"role": "user", "content": question})

    answer_parts = []
    sentence_buffer = ""
    spoken_text = ""
    first_chunk = True
    _ai_stream_cancel_event.clear()
    _ai_stream_has_spoken = False
    _ai_streaming_generation_active = True

    def emit_complete_sentences(buffer, final=False):
        nonlocal first_chunk, spoken_text
        boundary = re.compile(r"(?<=[.!?])[\"'’”)]*\s+|\n+")
        while True:
            match = boundary.search(buffer)
            if not match:
                break
            sentence = buffer[:match.start()].strip()
            buffer = buffer[match.end():]
            if sentence and not _ai_stream_cancel_event.is_set():
                spoken_text = (spoken_text + " " + sentence).strip()
                print("JARVIS AI:", sentence)
                _speak_ai_stream_chunk(sentence, spoken_text, first_chunk)
                first_chunk = False
        if final and buffer.strip() and not _ai_stream_cancel_event.is_set():
            sentence = buffer.strip()
            spoken_text = (spoken_text + " " + sentence).strip()
            print("JARVIS AI:", sentence)
            _speak_ai_stream_chunk(sentence, spoken_text, first_chunk)
            first_chunk = False
            buffer = ""
        return buffer

    try:
        print("JARVIS AI: Streaming response from local Llama 3.2 model...")
        with requests.post(
            "http://localhost:11434/api/chat",
            json={
                "model": "llama3.2:3b",
                "messages": messages,
                "think": False,
                "stream": True,
                "keep_alive": "30m",
                "options": {
                    "temperature": 0.5,
                    "num_predict": 180,
                    "num_ctx": 2048,
                },
            },
            stream=True,
            timeout=(5, 180),
        ) as response:
            response.raise_for_status()
            for raw_line in response.iter_lines(decode_unicode=True):
                if _ai_stream_cancel_event.is_set():
                    break
                if not raw_line:
                    continue
                if isinstance(raw_line, bytes):
                    raw_line = raw_line.decode("utf-8", errors="replace")
                try:
                    payload = json.loads(raw_line)
                except json.JSONDecodeError:
                    continue
                token = payload.get("message", {}).get("content") or ""
                if token:
                    answer_parts.append(token)
                    sentence_buffer += token
                    sentence_buffer = emit_complete_sentences(sentence_buffer)
                if payload.get("done"):
                    break

        if _ai_stream_cancel_event.is_set():
            print("AI response generation and playback interrupted.")
            return

        emit_complete_sentences(sentence_buffer, final=True)
        answer = "".join(answer_parts).strip()
        if not answer:
            speak("Sorry Sir, I could not generate a response.")
            return

        ai_conversation_history.extend([
            {"role": "user", "content": question},
            {"role": "assistant", "content": answer},
        ])
        ai_conversation_history = ai_conversation_history[-12:]
        print("JARVIS AI: Response generation complete.")

    except requests.exceptions.Timeout:
        print("Local AI Conversation Error: Ollama response timed out after 180 seconds.")
        if not answer_parts:
            speak("Sorry Sir, the local AI took too long to respond. Please try again.")
    except requests.exceptions.ConnectionError as exc:
        print("Local AI Connection Error:", exc)
        if not answer_parts:
            speak("Sir, I cannot connect to Ollama. Please make sure Ollama is running.")
    except Exception as exc:
        print("Local AI Conversation Error:", exc)
        if not answer_parts:
            speak("Sorry Sir, I could not get an answer from the local AI model.")
    finally:
        _ai_streaming_generation_active = False


# ============================================================
# JARVIS RESPONSE HELPER
# ============================================================

responses = [
    "Certainly, Sir.",
    "Right away, Sir.",
    "As you wish, Sir.",
    "Immediately, Sir.",
    "Of course, Sir."
]


def jarvis_reply(task):
    return f"{random.choice(responses)} {task}"

# ============================================================
# BATTERY + CPU + RAM MONITOR
# ============================================================

def check_system_status():

    try:

        # Battery
        battery = psutil.sensors_battery()

        if battery:
            battery_percent = battery.percent

            if battery.power_plugged:
                battery_status = "charging"
            else:
                battery_status = "not charging"

        else:
            battery_percent = 0
            battery_status = "battery information unavailable"

        # CPU
        cpu_percent = psutil.cpu_percent(interval=1)

        # RAM
        ram = psutil.virtual_memory()
        ram_percent = ram.percent

        speak(
            f"Sir, battery is at {battery_percent} percent and is {battery_status}. "
            f"CPU usage is {cpu_percent} percent. "
            f"RAM usage is {ram_percent} percent."
        )

        print(
            f"Battery: {battery_percent}% ({battery_status})"
        )

        print(
            f"CPU Usage: {cpu_percent}%"
        )

        print(
            f"RAM Usage: {ram_percent}%"
        )

    except Exception as e:

        print("System Status Error:", e)

        speak(
            "Sorry Sir, I could not check the system status."
        )


# ============================================================
# ADVANCED SYSTEM DIAGNOSTICS
# Voice command: "Jarvis, system report"
# ============================================================

def system_report():
    """Print a detailed Windows system report and speak a short summary."""
    try:
        # Overall system metrics.
        cpu_percent = psutil.cpu_percent(interval=0.5)
        ram = psutil.virtual_memory()

        # Check the drive Windows is installed on (usually C:). If it fails,
        # still provide the other diagnostics rather than aborting the report.
        disk = None
        drive = os.environ.get("SystemDrive", "C:").rstrip("\\/") + os.sep
        try:
            disk = psutil.disk_usage(drive)
        except (OSError, PermissionError) as disk_error:
            print(f"Disk information unavailable for {drive}: {disk_error}")

        # Battery information can legitimately be unavailable on desktops.
        try:
            battery = psutil.sensors_battery()
        except (AttributeError, OSError, RuntimeError):
            battery = None

        # Prime each process CPU counter, wait briefly, then sample it again.
        # This makes the per-process CPU ranking meaningful instead of relying
        # on psutil's first (usually 0.0) measurement.
        processes = []
        for proc in psutil.process_iter(["pid", "name"]):
            try:
                proc.cpu_percent(interval=None)
                processes.append(proc)
            except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
                continue

        time.sleep(0.5)
        process_rows = []
        for proc in processes:
            try:
                info = proc.info
                process_rows.append({
                    "pid": info.get("pid", proc.pid),
                    "name": info.get("name") or "Unknown process",
                    "cpu": float(proc.cpu_percent(interval=None)),
                    "memory": float(proc.memory_percent()),
                })
            except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess, OSError):
                continue

        top_cpu = sorted(process_rows, key=lambda item: item["cpu"], reverse=True)[:5]
        top_memory = sorted(process_rows, key=lambda item: item["memory"], reverse=True)[:5]

        now = datetime.datetime.now().strftime("%d %b %Y  %H:%M:%S")
        print("\n" + "=" * 68)
        print(" J.A.R.V.I.S. — ADVANCED SYSTEM DIAGNOSTICS")
        print(f" Generated: {now}")
        print("=" * 68)
        print(f"CPU usage       : {cpu_percent:.1f}%")
        print(
            f"RAM usage       : {ram.percent:.1f}% "
            f"({ram.used / (1024 ** 3):.2f} GB used / {ram.total / (1024 ** 3):.2f} GB total)"
        )

        if disk is not None:
            print(
                f"System drive    : {drive} — {disk.percent:.1f}% used, "
                f"{disk.free / (1024 ** 3):.2f} GB free of {disk.total / (1024 ** 3):.2f} GB"
            )
        else:
            print("System drive    : Information unavailable")

        if battery is not None:
            battery_state = "Charging" if battery.power_plugged else "Not charging"
            print(f"Battery         : {battery.percent:.0f}% ({battery_state})")
            battery_summary = f"Battery is at {battery.percent:.0f} percent and is {battery_state.lower()}."
        else:
            print("Battery         : Not detected or unavailable (common on desktop PCs)")
            battery_summary = "Battery information is unavailable."

        print("\nTOP 5 PROCESSES BY CPU")
        if top_cpu:
            for index, item in enumerate(top_cpu, start=1):
                print(f" {index}. {item['name']} (PID {item['pid']}) — CPU {item['cpu']:.1f}%")
        else:
            print(" No process CPU data available.")

        print("\nTOP 5 PROCESSES BY RAM")
        if top_memory:
            for index, item in enumerate(top_memory, start=1):
                print(f" {index}. {item['name']} (PID {item['pid']}) — RAM {item['memory']:.2f}%")
        else:
            print(" No process memory data available.")
        print("=" * 68 + "\n")

        disk_summary = (
            f"The system drive is {disk.percent:.0f} percent full, "
            f"with {disk.free / (1024 ** 3):.1f} gigabytes free. "
            if disk is not None
            else "System drive information is unavailable. "
        )
        speak(
            f"System report complete, Sir. CPU usage is {cpu_percent:.0f} percent. "
            f"RAM usage is {ram.percent:.0f} percent. "
            f"{disk_summary}{battery_summary} "
            "The top CPU and memory processes are listed in the terminal."
        )

    except Exception as e:
        print("System Diagnostics Error:", e)
        speak("Sorry Sir, I could not complete the system report.")



# ============================================================
# WINDOWS SECURITY MONITORING
# Voice command: "Jarvis, check security"
# Reads Windows Defender status only; it does not change settings.
# ============================================================

def check_security_status():
    """Read selected Microsoft Defender status flags through PowerShell."""
    powershell_command = r"""
$ErrorActionPreference = 'Stop'
$s = Get-MpComputerStatus
$signature = if ($s.AntivirusSignatureLastUpdated) {
    $s.AntivirusSignatureLastUpdated.ToString('yyyy-MM-dd HH:mm:ss')
} else {
    'Unavailable'
}
[PSCustomObject]@{
    AMServiceEnabled = [bool]$s.AMServiceEnabled
    AntivirusEnabled = [bool]$s.AntivirusEnabled
    RealTimeProtectionEnabled = [bool]$s.RealTimeProtectionEnabled
    BehaviorMonitorEnabled = [bool]$s.BehaviorMonitorEnabled
    IoavProtectionEnabled = [bool]$s.IoavProtectionEnabled
    AntivirusSignatureLastUpdated = [string]$signature
} | ConvertTo-Json -Compress
"""

    # PowerShell may be missing from PATH even when Windows PowerShell is
    # installed. Check PATH first, then standard Windows installation paths.
    powershell_exe = (
        shutil.which("powershell.exe")
        or shutil.which("powershell")
        or shutil.which("pwsh.exe")
        or shutil.which("pwsh")
    )

    if not powershell_exe:
        windows_root = os.environ.get("SystemRoot") or os.environ.get("WINDIR") or r"C:\Windows"
        candidate_paths = [
            os.path.join(windows_root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe"),
            # Sysnative lets 32-bit Python access the real 64-bit System32.
            os.path.join(windows_root, "Sysnative", "WindowsPowerShell", "v1.0", "powershell.exe"),
            os.path.join(windows_root, "SysWOW64", "WindowsPowerShell", "v1.0", "powershell.exe"),
            os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "PowerShell", "7", "pwsh.exe"),
        ]
        powershell_exe = next((path for path in candidate_paths if os.path.isfile(path)), None)

    if not powershell_exe:
        print("Windows Security Check Error: PowerShell executable was not found in PATH or standard Windows locations.")
        speak(
            "Sir, I could not locate PowerShell. Please check that Windows PowerShell is installed, "
            "then try the security check again."
        )
        return

    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        result = subprocess.run(
            [
                powershell_exe,
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                powershell_command,
            ],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=flags,
            check=False,
        )

        if result.returncode != 0:
            details = (result.stderr or result.stdout or "Unknown PowerShell error").strip()
            print("Windows Security Check Error:", details)
            speak(
                "Sir, I could not read Windows Defender status. "
                "Windows Security may be unavailable or managed by another antivirus."
            )
            return

        output = result.stdout.strip()
        if not output:
            print("Windows Security Check Error: No status data returned.")
            speak("Sir, Windows Defender did not return its security status.")
            return

        try:
            status = json.loads(output)
        except json.JSONDecodeError as exc:
            print("Windows Security Check Error: Invalid PowerShell output:", output, exc)
            speak("Sir, I could not interpret the Windows Defender status.")
            return

        required = (
            "AMServiceEnabled",
            "AntivirusEnabled",
            "RealTimeProtectionEnabled",
            "BehaviorMonitorEnabled",
            "IoavProtectionEnabled",
        )
        missing = [key for key in required if key not in status or status[key] is None]
        if missing:
            print("Windows Security Check Error: Missing status fields:", ", ".join(missing))
            speak("Sir, the Windows Defender status report was incomplete.")
            return

        def state_label(value):
            return "ON" if bool(value) else "OFF"

        checks = {
            "Defender service": bool(status["AMServiceEnabled"]),
            "Antivirus": bool(status["AntivirusEnabled"]),
            "Real-time protection": bool(status["RealTimeProtectionEnabled"]),
            "Behavior monitoring": bool(status["BehaviorMonitorEnabled"]),
            "Downloaded-file scanning": bool(status["IoavProtectionEnabled"]),
        }

        print("\n" + "=" * 58)
        print(" J.A.R.V.I.S. — WINDOWS SECURITY STATUS")
        print("=" * 58)
        print("PowerShell executable        :", powershell_exe)
        for label, enabled in checks.items():
            print(f"{label:<29}: {state_label(enabled)}")
        print("Defender signatures updated :", status.get("AntivirusSignatureLastUpdated", "Unavailable"))

        disabled = [label for label, enabled in checks.items() if not enabled]
        if not disabled:
            print("Result                       : Checked Defender protections are enabled")
        else:
            print("Result                       : One or more checked protections are OFF")
            print("Items to review              :", ", ".join(disabled))
        print("Note: This is a status check, not a full security audit.")
        print("=" * 58 + "\n")

        if not checks["Defender service"] or not checks["Antivirus"]:
            speak(
                "Security check complete, Sir. Windows Defender service or antivirus is reported off. "
                "Please open Windows Security to review the protection status."
            )
        elif not checks["Real-time protection"]:
            speak(
                "Security check complete, Sir. Windows Defender real-time protection is off. "
                "Please review it in Windows Security."
            )
        elif disabled:
            readable = ", ".join(disabled)
            speak(
                "Security check complete, Sir. Real-time protection is on, "
                f"but these checked protections are off: {readable}. Please review Windows Security."
            )
        else:
            speak(
                "Security check complete, Sir. The checked Windows Defender protections are enabled. "
                "This is not a full security audit."
            )

    except subprocess.TimeoutExpired:
        print("Windows Security Check Error: PowerShell timed out.")
        speak("Sir, the Windows security check took too long and was stopped.")
    except FileNotFoundError:
        print("Windows Security Check Error: PowerShell executable could not be launched:", powershell_exe)
        speak("Sir, Windows PowerShell could not be launched. Please check your Windows installation.")
    except Exception as exc:
        print("Windows Security Check Error:", exc)
        speak("Sorry Sir, I could not complete the Windows security check.")

# ============================================================
# POWER CONTROL
# ============================================================

def lock_pc():

    try:
        speak("Locking the computer, Sir.")
        subprocess.run(
            ["rundll32.exe", "user32.dll,LockWorkStation"]
        )

    except Exception as e:
        print("Lock Error:", e)
        speak("Sorry Sir, I could not lock the computer.")


def restart_pc():

    try:
        speak("Restarting the computer, Sir.")
        subprocess.run(
            ["shutdown", "/r", "/t", "0"]
        )

    except Exception as e:
        print("Restart Error:", e)
        speak("Sorry Sir, I could not restart the computer.")


def shutdown_pc():
    speak("PC shutdown is temporarily disabled, Sir.")
    print("Shutdown blocked for safety.")
    return




def sleep_pc():

    try:
        speak("Putting the computer to sleep, Sir.")
        subprocess.run(
            [
                "rundll32.exe",
                "powrprof.dll,SetSuspendState",
                "0,1,0"
            ]
        )

    except Exception as e:
        print("Sleep Error:", e)
        speak("Sorry Sir, I could not put the computer to sleep.")


# ============================================================
# BRIGHTNESS CONTROL
# ============================================================

def increase_brightness():

    try:
        sbc.set_brightness(
            min(sbc.get_brightness()[0] + 20, 100)
        )

        speak("Increasing the brightness, Sir.")

    except Exception as e:
        print("Brightness Error:", e)
        speak("Sorry Sir, I could not increase the brightness.")


def decrease_brightness():

    try:
        sbc.set_brightness(
            max(sbc.get_brightness()[0] - 20, 0)
        )

        speak("Decreasing the brightness, Sir.")

    except Exception as e:
        print("Brightness Error:", e)
        speak("Sorry Sir, I could not decrease the brightness.")


def set_brightness_level(level):

    try:
        level = max(0, min(level, 100))

        sbc.set_brightness(level)

        speak(
            f"Brightness set to {level} percent, Sir."
        )

    except Exception as e:
        print("Brightness Error:", e)
        speak("Sorry Sir, I could not set the brightness.")

# ============================================================
# AIRPLANE MODE
# ============================================================

def airplane_mode_on():

    try:
        speak("Turning airplane mode on, Sir.")

        pyautogui.hotkey("win", "a")
        time.sleep(1)

        pyautogui.press("tab", presses=6, interval=0.2)
        pyautogui.press("enter")

        time.sleep(1)
        pyautogui.press("escape")

    except Exception as e:

        print("Airplane Mode Error:", e)
        speak("Sorry Sir, I could not turn on airplane mode.")


def airplane_mode_off():

    try:
        speak("Turning airplane mode off, Sir.")

        pyautogui.hotkey("win", "a")
        time.sleep(1)

        pyautogui.press("tab", presses=6, interval=0.2)
        pyautogui.press("enter")

        time.sleep(1)
        pyautogui.press("escape")

    except Exception as e:

        print("Airplane Mode Error:", e)
        speak("Sorry Sir, I could not turn off airplane mode.")


# ============================================================
# MUSIC CONTROLS
# ============================================================

def music_play_pause():

    try:
        pyautogui.press("playpause")
        speak("Playing or pausing the music, Sir.")

    except Exception as e:
        print("Music Error:", e)
        speak("Sorry Sir, I could not control the music.")


def music_next():

    try:
        pyautogui.press("nexttrack")
        speak("Playing the next track, Sir.")

    except Exception as e:
        print("Music Error:", e)
        speak("Sorry Sir, I could not play the next track.")


def music_previous():

    try:
        pyautogui.press("prevtrack")
        speak("Playing the previous track, Sir.")

    except Exception as e:
        print("Music Error:", e)
        speak("Sorry Sir, I could not play the previous track.")

def youtube_pause():

    try:
        pyautogui.press("playpause")
        speak("YouTube video paused, Sir.")

    except Exception as e:
        print("YouTube Pause Error:", e)
        speak("Sorry Sir, I could not pause the video.")

def youtube_resume():
    try:
        pyautogui.press("playpause")
        speak("Trying to resume the YouTube video, Sir.")

    except Exception as e:
        print("YouTube Resume Error:", e)
        speak("Sorry Sir, I could not resume the video.")

def youtube_next():

    try:
        pyautogui.press("nexttrack")
        speak("Playing the next YouTube video, Sir.")

    except Exception as e:
        print("YouTube Next Error:", e)
        speak("Sorry Sir, I could not play the next video.")

def youtube_previous():
    try:
        pyautogui.hotkey("shift", "p")
        speak("Going to the previous YouTube video, Sir.")

    except Exception as e:
        print("YouTube Previous Error:", e)
        speak("Sorry Sir, I could not play the previous video.")

def youtube_stop():

    try:
        pyautogui.press("stop")
        speak("YouTube video stopped, Sir.")

    except Exception as e:
        print("YouTube Stop Error:", e)
        speak("Sorry Sir, I could not stop the video.")

# ============================================================
# SET SYSTEM VOLUME BY PERCENTAGE
# ============================================================

def set_system_volume(percent):

    try:

        from pycaw.pycaw import AudioUtilities

        devices = AudioUtilities.GetSpeakers()

        volume = devices.EndpointVolume

        percent = max(
            0,
            min(100, percent)
        )

        volume.SetMasterVolumeLevelScalar(
            percent / 100,
            None
        )

        speak(
            f"System volume set to {percent} percent, Sir."
        )

    except Exception as e:

        print(
            "Set Volume Error:",
            e
        )

        speak(
            "Sorry Sir, I could not set the system volume."
        )

# ============================================================
# CLIPBOARD CONTROL
# ============================================================

def read_clipboard():

    try:

        import pyperclip

        text = pyperclip.paste()

        if text:

            print("Clipboard:", text)

            speak(
                f"Your clipboard contains: {text}"
            )

        else:

            speak(
                "Sir, the clipboard is empty."
            )

    except Exception as e:

        print("Clipboard Read Error:", e)

        speak(
            "Sorry Sir, I could not read the clipboard."
        )


# ============================================================
# READ TEXT FROM THE ACTIVE WINDOW / SELECTED TEXT
# ============================================================

_screen_read_limit = 25000


def _active_window_info():
    """Return the active window handle, title and executable name on Windows."""
    try:
        import win32gui
        import win32process

        hwnd = win32gui.GetForegroundWindow()
        title = (win32gui.GetWindowText(hwnd) or "").strip()
        _thread_id, process_id = win32process.GetWindowThreadProcessId(hwnd)
        try:
            process_name = psutil.Process(process_id).name().lower()
        except Exception:
            process_name = ""
        return hwnd, title, process_name
    except Exception as exc:
        print("Active Window Detection Error:", exc)
        return None, "", ""


def _uia_text_from_control(control, selection_only=False):
    """Read text through Windows UI Automation patterns without changing focus."""
    # UIA TextPattern works well for Notepad, rich text editors and many text fields.
    try:
        text_pattern = control.iface_text
        if selection_only:
            selected = text_pattern.GetSelection()
            count = int(getattr(selected, "Length", 0))
            chunks = []
            for index in range(min(count, 20)):
                try:
                    chunk = selected.GetElement(index).GetText(-1)
                    if chunk and chunk.strip():
                        chunks.append(str(chunk))
                except Exception:
                    continue
            value = "\n".join(chunks).strip()
            if value:
                return value
        else:
            value = text_pattern.DocumentRange.GetText(-1)
            if value and str(value).strip():
                return str(value).strip()
    except Exception:
        pass

    # ValuePattern is commonly available for Edit controls and input fields.
    if not selection_only:
        try:
            value = control.get_value()
            if value and str(value).strip():
                return str(value).strip()
        except Exception:
            pass

        # Last accessibility fallback: the control's accessible name/text.
        try:
            value = control.window_text()
            if value and str(value).strip():
                return str(value).strip()
        except Exception:
            pass

    return ""


def _read_word_document_if_active(hwnd, process_name):
    """Use Word's object model for the actual document text if Word is foreground."""
    if "winword" not in (process_name or ""):
        return ""
    try:
        word = win32com.client.GetActiveObject("Word.Application")
        # Verify that the COM instance corresponds to the foreground Word window.
        try:
            if hwnd and int(word.Hwnd) != int(hwnd):
                return ""
        except Exception:
            pass
        document = word.ActiveDocument
        if document is not None:
            return str(document.Content.Text or "").strip()
    except Exception as exc:
        print("Word Document Read Error:", exc)
    return ""


def _read_selection_from_clipboard_fallback():
    """Copy the current selection as a last resort, restoring the previous text clipboard."""
    try:
        import pyperclip
        old_clipboard = pyperclip.paste()
        pyperclip.copy("")
        pyautogui.hotkey("ctrl", "c")
        time.sleep(0.2)
        selected_text = pyperclip.paste()
        try:
            pyperclip.copy(old_clipboard)
        except Exception:
            pass
        return (selected_text or "").strip()
    except Exception as exc:
        print("Selected Text Clipboard Fallback Error:", exc)
        return ""


def _copy_active_editor_text_preserving_clipboard():
    """Clipboard fallback for editors that expose no usable UI Automation text."""
    try:
        import pyperclip
        old_clipboard = pyperclip.paste()
        pyperclip.copy("")
        pyautogui.hotkey("ctrl", "a")
        pyautogui.hotkey("ctrl", "c")
        time.sleep(0.25)
        copied_text = (pyperclip.paste() or "").strip()
        # Collapse the temporary select-all selection without changing content.
        pyautogui.press("right")
        try:
            pyperclip.copy(old_clipboard)
        except Exception:
            pass
        return copied_text
    except Exception as exc:
        print("Active Editor Clipboard Fallback Error:", exc)
        return ""


def _is_likely_text_editor(title, process_name):
    process_name = (process_name or "").lower()
    known_editors = {
        "notepad.exe", "notepad++.exe", "code.exe", "sublime_text.exe",
        "wordpad.exe", "write.exe", "notepad.exe", "textpad.exe", "atom.exe",
        "devenv.exe", "cursor.exe", "windsurf.exe"
    }
    if process_name in known_editors:
        return True
    return bool(re.search(r"\.(?:txt|text|md|markdown|log|csv|json|xml|py|js|ts|html|css|yaml|yml|ini|toml|sql|rtf)\b", title or "", re.IGNORECASE))


def read_active_screen_text(mode="screen"):
    """Read selected text, a focused text field, or the active document aloud.

    Supported targets include Microsoft Word, Notepad, many text editors and
    UI Automation-enabled text fields. The function uses accessibility APIs
    first and does not select or replace document text.
    """
    hwnd, title, process_name = _active_window_info()
    if not hwnd:
        speak("Sorry, Sir. I could not identify the active window.")
        return False

    selected_mode = mode == "selection"
    focused_mode = mode == "focused"
    text = ""

    # Microsoft Word exposes full document text through its own automation API.
    if not selected_mode and not focused_mode:
        text = _read_word_document_if_active(hwnd, process_name)

    # Try the focused control first, then accessible controls in the active window.
    try:
        from pywinauto import Desktop
        window = Desktop(backend="uia").window(handle=hwnd)
        controls = []
        try:
            focused = window.get_focus()
            if focused is not None:
                controls.append(focused)
        except Exception:
            pass
        try:
            controls.extend(window.descendants())
        except Exception:
            pass

        seen = set()
        unique_controls = []
        for control in controls:
            try:
                key = (int(control.element_info.handle or 0), str(control.element_info.control_type), str(control.element_info.name))
            except Exception:
                key = (id(control), "", "")
            if key not in seen:
                seen.add(key)
                unique_controls.append(control)

        if selected_mode:
            for control in unique_controls:
                text = _uia_text_from_control(control, selection_only=True)
                if text:
                    break
        elif focused_mode:
            # Only the focused editor/input is read for the explicit field command.
            if unique_controls:
                text = _uia_text_from_control(unique_controls[0], selection_only=False)
        elif not text:
            candidates = []
            for control in unique_controls:
                try:
                    control_type = str(control.element_info.control_type or "")
                except Exception:
                    control_type = ""
                if control_type not in {"Edit", "Document", "Text", "Pane", "Group", "Custom", "ListItem", "DataItem"}:
                    continue
                value = _uia_text_from_control(control, selection_only=False)
                if value:
                    # Prefer document/edit controls when lengths are comparable.
                    type_bonus = 500 if control_type in {"Document", "Edit"} else 0
                    candidates.append((len(value) + type_bonus, len(value), value, control_type))
            if candidates:
                candidates.sort(reverse=True, key=lambda item: item[0])
                text = candidates[0][2]
                # If accessibility exposes short text fragments rather than one document
                # range, combine distinct visible text fragments as a practical fallback.
                if len(text) < 80:
                    fragments = []
                    fragment_seen = set()
                    for _score, _length, value, _type in sorted(candidates, key=lambda item: item[1], reverse=True):
                        value = value.strip()
                        if value and value not in fragment_seen:
                            fragment_seen.add(value)
                            fragments.append(value)
                    combined = "\n".join(reversed(fragments))
                    if len(combined) > len(text):
                        text = combined
    except Exception as exc:
        print("UI Automation Screen Read Error:", exc)

    # Clipboard fallbacks are used only when accessibility APIs cannot expose text.
    if selected_mode and not text:
        text = _read_selection_from_clipboard_fallback()
    elif not text and (focused_mode or _is_likely_text_editor(title, process_name)):
        text = _copy_active_editor_text_preserving_clipboard()

    text = re.sub(r"\x00", "", str(text or "")).strip()
    if not text:
        if selected_mode:
            speak("I could not find selected text. Please select the text and try again, Sir.")
        elif focused_mode:
            speak("I could not read the focused text field. Please click inside the text field and try again, Sir.")
        else:
            speak("I could not read text from the active window. Please open or focus the text document and try again, Sir.")
        return False

    was_truncated = len(text) > _screen_read_limit
    if was_truncated:
        text = text[:_screen_read_limit]
        text += "\nThe reading limit was reached. Say read screen again after scrolling or selecting the next section."

    mode_label = "selected text" if selected_mode else ("focused text field" if focused_mode else "text from the active window")
    print(f"Reading {mode_label} from '{title}' ({len(text)} characters).")
    # Async speech leaves the main voice loop available so the user can say
    # "Jarvis, stop reading" to interrupt a long document.
    speak_ai_async(text)
    return True


def copy_to_clipboard():

    try:

        import pyperclip

        speak(
            "What should I copy to the clipboard, Sir?"
        )

        text = listen()

        if text:

            pyperclip.copy(text)

            speak(
                "The text has been copied to the clipboard, Sir."
            )

            print(
                "Copied to clipboard:",
                text
            )

        else:

            speak(
                "Sorry Sir, I could not hear the text."
            )

    except Exception as e:

        print("Clipboard Copy Error:", e)

        speak(
            "Sorry Sir, I could not copy the text."
        )

# ============================================================
# VOICE APP SWITCHING
# ============================================================

def switch_to_application(app_name):

    app_name = app_name.strip().lower()

    if not app_name:
        speak("Sir, please tell me which application to switch to.")
        return

    # Match common applications and websites.
    app_keywords = {
        "chrome": ["chrome", "google chrome"],
        "google chrome": ["chrome", "google chrome"],
        "edge": ["edge", "microsoft edge"],
        "microsoft edge": ["edge", "microsoft edge"],
        "vs code": ["visual studio code", "vs code"],
        "visual studio code": ["visual studio code", "vs code"],
        "code": ["visual studio code", "vs code"],
        "whatsapp": ["whatsapp"],
        "spotify": ["spotify"],
        "linkedin": ["linkedin"],
        "instagram": ["instagram"],
        "chatgpt": ["chatgpt"],
        "chat gpt": ["chatgpt"],
        "youtube": ["youtube"],
        "notepad": ["notepad"],
        "calculator": ["calculator", "calc"],
        "paint": ["paint", "mspaint"],
        "file explorer": ["file explorer", "explorer"],
        "explorer": ["file explorer", "explorer"],
    }

    keywords = app_keywords.get(
        app_name,
        [app_name]
    )

    try:
        import ctypes
        import win32gui
        import win32process

        user32 = ctypes.windll.user32
        windows = []

        def enum_window(hwnd, _):

            if not user32.IsWindowVisible(hwnd):
                return True

            try:
                title = win32gui.GetWindowText(hwnd).strip()

                if not title:
                    return True

                _, pid = win32process.GetWindowThreadProcessId(hwnd)

                try:
                    process_name = psutil.Process(pid).name().lower()
                except Exception:
                    process_name = ""

                title_lower = title.lower()
                score = 0

                for keyword in keywords:
                    if keyword in title_lower:
                        score += 10
                    if keyword in process_name:
                        score += 8

                # Known executable matches.
                if app_name in ("chrome", "google chrome") and process_name == "chrome.exe":
                    score += 20
                elif app_name in ("edge", "microsoft edge") and process_name == "msedge.exe":
                    score += 20
                elif app_name in ("vs code", "visual studio code", "code") and process_name == "code.exe":
                    score += 20
                elif app_name == "whatsapp" and "whatsapp" in title_lower:
                    score += 20
                elif app_name == "spotify" and process_name == "spotify.exe":
                    score += 20
                elif app_name == "notepad" and process_name == "notepad.exe":
                    score += 20
                elif app_name == "calculator" and process_name in ("calculatorapp.exe", "calc.exe"):
                    score += 20
                elif app_name == "paint" and process_name == "mspaint.exe":
                    score += 20
                elif app_name in ("file explorer", "explorer") and process_name == "explorer.exe":
                    score += 20

                if score > 0:
                    windows.append((score, hwnd, title, process_name))

            except Exception:
                pass

            return True

        win32gui.EnumWindows(enum_window, None)

        if not windows:
            speak(f"Sorry Sir, I could not find {app_name} open.")
            return False

        windows.sort(key=lambda item: item[0], reverse=True)
        score, hwnd, title, process_name = windows[0]

        print(
            "Switch target:",
            title,
            "| Process:",
            process_name,
            "| Score:",
            score
        )

        # Restore a minimized window and bring it to the foreground.
        user32.ShowWindow(hwnd, 9)
        user32.SetForegroundWindow(hwnd)

        time.sleep(0.4)

        # Fallback through pywinauto when SetForegroundWindow is blocked.
        try:
            from pywinauto import Desktop
            Desktop(backend="uia").window(handle=hwnd).set_focus()
        except Exception:
            pass

        speak(f"Switching to {app_name}, Sir.")
        return True

    except Exception as e:

        print("App Switch Error:", e)
        speak("Sorry Sir, I could not switch to that application.")
        return False


# ============================================================
# ACTIVE WINDOW CONTROL
# ============================================================

def _window_control_api():
    """Return user32 with correctly declared HWND signatures on 64-bit Windows."""
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.IsWindow.argtypes = [wintypes.HWND]
    user32.IsWindow.restype = wintypes.BOOL
    user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.ShowWindow.restype = wintypes.BOOL
    user32.SetForegroundWindow.argtypes = [wintypes.HWND]
    user32.SetForegroundWindow.restype = wintypes.BOOL
    return user32


def minimize_window():
    """Minimize the currently focused Windows application (e.g. Edge/YouTube)."""
    global last_window_handle
    try:
        user32 = _window_control_api()
        hwnd = user32.GetForegroundWindow()
        if not hwnd:
            speak("Sorry Sir, I could not find the active window.")
            return

        last_window_handle = hwnd
        user32.ShowWindow(hwnd, 6)  # SW_MINIMIZE
        speak("Minimizing the current window, Sir.")
    except Exception as e:
        print("Minimize Window Error:", e)
        speak("Sorry Sir, I could not minimize the window.")


def maximize_window():
    """Maximize the last window minimized/restored, or the current one."""
    global last_window_handle
    try:
        user32 = _window_control_api()
        hwnd = last_window_handle
        if not hwnd or not user32.IsWindow(hwnd):
            hwnd = user32.GetForegroundWindow()

        if not hwnd:
            speak("Sorry Sir, I could not find the window.")
            return

        user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        time.sleep(0.15)
        user32.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
        user32.SetForegroundWindow(hwnd)
        speak("Maximizing the window, Sir.")
    except Exception as e:
        print("Maximize Window Error:", e)
        speak("Sorry Sir, I could not maximize the window.")


def restore_window():
    """Restore the last window that JARVIS controlled."""
    global last_window_handle
    try:
        user32 = _window_control_api()
        hwnd = last_window_handle
        if not hwnd or not user32.IsWindow(hwnd):
            hwnd = user32.GetForegroundWindow()

        if not hwnd:
            speak("Sorry Sir, I could not find the window.")
            return

        user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        user32.SetForegroundWindow(hwnd)
        speak("Restoring the window, Sir.")
    except Exception as e:
        print("Restore Window Error:", e)
        speak("Sorry Sir, I could not restore the window.")


def show_desktop():
    try:
        pyautogui.hotkey("win", "d")
        speak("Showing the desktop, Sir.")
    except Exception as e:
        print("Show Desktop Error:", e)
        speak("Sorry Sir, I could not show the desktop.")

# ============================================================
# OPEN APPLICATION
# ============================================================

def find_and_open_app(app_name):

    app_name = app_name.lower().strip()

    # Common Windows applications
    applications = {

        "notepad": "notepad.exe",

        "calculator": "calc.exe",

        "paint": "mspaint.exe",

        "cmd": "cmd.exe",

        "command prompt": "cmd.exe",

        "powershell": "powershell.exe",

        "explorer": "explorer.exe",

    }

    # Check known applications first
    if app_name in applications:

        try:

            subprocess.Popen(applications[app_name])

            speak(jarvis_reply(f"Opening {app_name}"))

            return True

        except Exception as e:

            print("Application Error:", e)

    # Search Windows Start Menu
    paths = [

        os.path.join(
            os.environ.get("PROGRAMDATA", ""),
            "Microsoft",
            "Windows",
            "Start Menu",
            "Programs"
        ),

        os.path.join(
            os.environ.get("APPDATA", ""),
            "Microsoft",
            "Windows",
            "Start Menu",
            "Programs"
        )

    ]

    for path in paths:

        if not os.path.exists(path):
            continue

        for root, dirs, files in os.walk(path):

            for file in files:

                if app_name in file.lower():

                    full_path = os.path.join(
                        root,
                        file
                    )

                    try:

                        speak(
                            jarvis_reply(
                                f"Opening {file.replace('.lnk', '')}"
                            )
                        )

                        os.startfile(full_path)

                        return True

                    except Exception as e:

                        print(
                            "Could not open application:",
                            e
                        )

    speak(
        f"Sorry, Sir. I could not find {app_name}."
    )

    return False


# ============================================================
# CLOSE SPECIFIC MICROSOFT EDGE TAB
# ============================================================

def close_browser_tab(target):
    """Close a matching tab in Microsoft Edge or Google Chrome."""
    import win32gui
    import win32con
    import win32process

    target = str(target).strip().lower()
    if not target:
        speak("Please tell me which tab to close, Sir.")
        return

    browser_windows = []
    supported_processes = {"msedge.exe", "chrome.exe"}

    def find_browser_windows(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        try:
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            process_name = psutil.Process(pid).name().lower()
            if process_name in supported_processes:
                browser_windows.append(hwnd)
        except (psutil.Error, OSError):
            pass
        return True

    try:
        win32gui.EnumWindows(find_browser_windows, None)
        if not browser_windows:
            speak("Sir, Chrome or Microsoft Edge is not open.")
            return

        for hwnd in browser_windows:
            if not win32gui.IsWindow(hwnd):
                continue
            try:
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd)
                time.sleep(0.2)
                if win32gui.GetForegroundWindow() != hwnd:
                    continue

                original_title = win32gui.GetWindowText(hwnd)
                visited_titles = set()
                for _ in range(40):
                    if not win32gui.IsWindow(hwnd):
                        break
                    title = win32gui.GetWindowText(hwnd).strip()
                    title_lower = title.lower()
                    if target in title_lower:
                        pyautogui.hotkey("ctrl", "w")
                        speak(f"Closed the {target} tab, Sir.")
                        return
                    # Stop if the tab cycle returns to a title already visited.
                    if title_lower in visited_titles:
                        break
                    visited_titles.add(title_lower)
                    pyautogui.hotkey("ctrl", "tab")
                    time.sleep(0.08)

                # Return to the tab that was active before checking this window.
                current_title = win32gui.GetWindowText(hwnd).strip().lower() if win32gui.IsWindow(hwnd) else ""
                if original_title and current_title != original_title.strip().lower():
                    for _ in range(40):
                        pyautogui.hotkey("ctrl", "shift", "tab")
                        time.sleep(0.04)
                        if not win32gui.IsWindow(hwnd):
                            break
                        if win32gui.GetWindowText(hwnd).strip() == original_title:
                            break
            except Exception as window_error:
                print("Browser window check error:", window_error)
                continue

        speak(f"Sir, I could not find a tab named {target} in Chrome or Edge.")
    except Exception as e:
        print("Close Browser Tab Error:", e)
        speak("Sorry Sir, I could not close that tab.")


# ============================================================
# LATEST SCREENSHOT
# ============================================================

def get_latest_screenshot():
    try:
        screenshot_folder = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "screenshots"
        )

        if not os.path.exists(screenshot_folder):
            return None

        image_files = []

        for filename in os.listdir(screenshot_folder):
            if filename.lower().endswith(
                (".png", ".jpg", ".jpeg", ".webp")
            ):
                image_files.append(
                    os.path.join(
                        screenshot_folder,
                        filename
                    )
                )

        if not image_files:
            return None

        return max(
            image_files,
            key=os.path.getmtime
        )

    except Exception as e:
        print("Latest Screenshot Error:", e)
        return None


def open_latest_screenshot():
    try:
        latest = get_latest_screenshot()

        if latest:
            speak("Opening your latest screenshot, Sir.")
            os.startfile(latest)
            print("Latest screenshot:", latest)

        else:
            speak(
                "Sir, I could not find any screenshots."
            )

    except Exception as e:
        print("Open Screenshot Error:", e)
        speak(
            "Sorry Sir, I could not open the latest screenshot."
        )


# ============================================================
# IMAGE ANALYSIS
# ============================================================

def analyze_latest_image():
    try:
        latest = get_latest_screenshot()

        if not latest:
            speak(
                "Sir, I could not find an image to analyze."
            )
            return

        if ai_client is None:
            speak(
                "Sir, the AI service is not configured."
            )
            return

        import base64
        import mimetypes

        mime_type, _ = mimetypes.guess_type(latest)

        if not mime_type:
            mime_type = "image/png"

        with open(latest, "rb") as image_file:
            image_data = base64.b64encode(
                image_file.read()
            ).decode("utf-8")

        image_url = (
            f"data:{mime_type};base64,{image_data}"
        )

        speak(
            "Analyzing the latest image, Sir."
        )

        response = ai_client.responses.create(
            model="gpt-5.6",
            instructions=(
                "You are JARVIS, a helpful visual assistant. "
                "Analyze the image clearly and concisely. "
                "Describe the important objects, text, "
                "and visible information. "
                "Keep the spoken answer reasonably short."
            ),
            input=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "input_text",
                            "text": (
                                "Analyze this image and "
                                "tell me what you can see."
                            )
                        },
                        {
                            "type": "input_image",
                            "image_url": image_url
                        }
                    ]
                }
            ]
        )

        answer = response.output_text.strip()

        if answer:
            print("\nIMAGE ANALYSIS:")
            print(answer)
            speak(answer)

        else:
            speak(
                "Sorry Sir, I could not analyze the image."
            )

    except Exception as e:
        print("Image Analysis Error:", e)
        speak(
            "Sorry Sir, I could not analyze the image."
        )


# ============================================================
# QR CODE GENERATOR
# ============================================================

def create_qr_code():
    try:
        

        speak(
            "Please tell me the link for the QR code, Sir."
        )

        link = listen()

        if not link:
            speak(
                "Sorry Sir, I could not hear the link."
            )
            return

        link = link.strip()

        if not (
            link.startswith("http://")
            or link.startswith("https://")
        ):
            link = "https://" + link

        qr_folder = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "qr_codes"
        )

        os.makedirs(
            qr_folder,
            exist_ok=True
        )

        filename = (
            "qr_"
            + datetime.datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )
            + ".png"
        )

        filepath = os.path.join(
            qr_folder,
            filename
        )

        qr = qrcode.QRCode(
            version=1,
            box_size=10,
            border=4
        )

        qr.add_data(link)
        qr.make(
            fit=True
        )

        image = qr.make_image(
            fill_color="black",
            back_color="white"
        )

        image.save(filepath)

        print(
            "QR code saved at:",
            filepath
        )

        speak(
            f"QR code created successfully as {filename}, Sir."
        )

        os.startfile(filepath)

    except Exception as e:
        print("QR Code Error:", e)
        speak(
            "Sorry Sir, I could not create the QR code."
        )

# ============================================================
# WEBSITE COMMANDS
# ============================================================

def open_website(name, url):

    speak(
        jarvis_reply(
            f"Opening {name}"
        )
    )

    webbrowser.open(url)

# ============================================================
# JARVIS EXTRA FEATURES
# ============================================================


# ------------------------------------------------------------
# WEBCAM
# ------------------------------------------------------------

def open_webcam():

    try:

        speak(
            jarvis_reply(
                "Opening the Camera"
            )
        )

        subprocess.Popen(
            [
                "cmd",
                "/c",
                "start",
                "microsoft.windows.camera:"
            ],
            shell=False
        )

    except Exception as e:

        print("Webcam Error:", e)

        speak(
            "Sorry Sir, I could not open the camera."
        )
    
# ------------------------------------------------------------
# FILE SEARCH
# ------------------------------------------------------------

def search_file(filename):

    speak(
        f"Searching for {filename}, Sir."
    )

    search_locations = [
        os.path.expanduser("~/Desktop"),
        os.path.expanduser("~/Documents"),
        os.path.expanduser("~/Downloads"),
    ]

    found_files = []

    try:

        for location in search_locations:

            if not os.path.exists(location):
                continue

            for root, dirs, files in os.walk(location):

                for file in files:

                    if filename.lower() in file.lower():

                        found_files.append(
                            os.path.join(root, file)
                        )

                        if len(found_files) >= 5:
                            break

                if len(found_files) >= 5:
                    break

            if len(found_files) >= 5:
                break

        if found_files:

            print("\nFiles found:")

            for file in found_files:
                print(file)

            speak(
                f"I found {len(found_files)} matching file"
                + ("s." if len(found_files) != 1 else ".")
            )

            os.startfile(
                os.path.dirname(found_files[0])
            )

        else:

            speak(
                f"Sorry Sir, I could not find {filename}."
            )

    except Exception as e:

        print("File Search Error:", e)

        speak(
            "Sorry Sir, there was a problem searching for the file."
        )


# ------------------------------------------------------------
# OPEN FOLDER
# ------------------------------------------------------------

def open_folder(folder_name):

    folder_name = folder_name.lower().strip()

    folders = {

        "desktop": os.path.expanduser("~/Desktop"),

        "documents": os.path.expanduser("~/Documents"),

        "downloads": os.path.expanduser("~/Downloads"),

        "pictures": os.path.expanduser("~/Pictures"),

        "music": os.path.expanduser("~/Music"),

        "videos": os.path.expanduser("~/Videos"),

    }

    if folder_name in folders:

        folder_path = folders[folder_name]

        try:

            os.startfile(folder_path)

            speak(
                jarvis_reply(
                    f"Opening {folder_name}"
                )
            )

        except Exception as e:

            print("Folder Error:", e)

            speak(
                "Sorry Sir, I could not open the folder."
            )

    else:

        speak(
            f"Sorry Sir, I do not know the {folder_name} folder."
        )



# ------------------------------------------------------------
# LOCAL NOTES + MANAGEMENT ASSISTANT (SQLite, no cloud required)
# ------------------------------------------------------------
def _management_db_connect():
    connection = sqlite3.connect(MANAGEMENT_DB_PATH, timeout=8)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute("""
        CREATE TABLE IF NOT EXISTS notes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            content TEXT NOT NULL,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
    """)
    connection.execute("""
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            due_at TEXT,
            priority TEXT NOT NULL DEFAULT 'normal',
            status TEXT NOT NULL DEFAULT 'pending',
            created_at TEXT NOT NULL,
            completed_at TEXT
        )
    """)
    connection.commit()
    return connection


def save_management_note(title, content):
    title = str(title or "Voice Note").strip() or "Voice Note"
    content = str(content or "").strip()
    if not content:
        raise ValueError("Note content is empty")
    now = datetime.datetime.now()
    stamp = now.isoformat(timespec="seconds")
    connection = _management_db_connect()
    try:
        cursor = connection.execute(
            "INSERT INTO notes (title, content, created_at, updated_at) VALUES (?, ?, ?, ?)",
            (title, content, stamp, stamp),
        )
        note_id = cursor.lastrowid
        connection.commit()
    finally:
        connection.close()
    notes_folder = os.path.join(os.path.dirname(os.path.abspath(__file__)), "notes")
    os.makedirs(notes_folder, exist_ok=True)
    filepath = os.path.join(notes_folder, f"note_{now.strftime('%Y%m%d_%H%M%S')}_{note_id}.txt")
    with open(filepath, "w", encoding="utf-8") as note_file:
        note_file.write(f"{title}\nCreated: {now.strftime('%d %b %Y %I:%M %p')}\n")
        note_file.write("=" * max(12, min(70, len(title))) + "\n\n")
        note_file.write(content + "\n")
    print(f"Management note saved: {filepath}")
    return note_id, filepath


def get_recent_notes(limit=5):
    connection = _management_db_connect()
    try:
        rows = connection.execute(
            "SELECT id, title, content, created_at FROM notes ORDER BY id DESC LIMIT ?",
            (max(1, min(int(limit), 20)),),
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        connection.close()


def search_saved_notes(query, limit=8):
    query = str(query or "").strip()
    if not query:
        return get_recent_notes(limit)
    terms = [term for term in re.findall(r"[a-zA-Z0-9_-]+", query) if len(term) > 1][:8]
    if not terms:
        return get_recent_notes(limit)
    where = " AND ".join("(title LIKE ? OR content LIKE ?)" for _ in terms)
    params = []
    for term in terms:
        params.extend((f"%{term}%", f"%{term}%"))
    params.append(max(1, min(int(limit), 20)))
    connection = _management_db_connect()
    try:
        rows = connection.execute(
            f"SELECT id, title, content, created_at FROM notes WHERE {where} ORDER BY id DESC LIMIT ?",
            tuple(params),
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        connection.close()


def add_management_task(command):
    task_text = re.sub(
        r"^(?:please\s+)?(?:add|create|make|new)\s+(?:a\s+)?task(?:\s+to)?\s*",
        "", str(command).strip(), flags=re.IGNORECASE
    ).strip(" .,!:")
    priority = "normal"
    match = re.search(
        r"\b(?:priority\s+)?(urgent|high|medium|normal|low)\s+priority\b"
        r"|\bpriority\s+(urgent|high|medium|normal|low)\b",
        task_text, re.IGNORECASE
    )
    if match:
        priority = (match.group(1) or match.group(2) or "normal").lower()
        task_text = task_text[:match.start()] + " " + task_text[match.end():]

    now = datetime.datetime.now()
    due_dt = None
    match = re.search(r"\b(?:due\s+)?(today|tomorrow|next week)\b", task_text, re.IGNORECASE)
    if match:
        phrase = match.group(1).lower()
        delta = 0 if phrase == "today" else 1 if phrase == "tomorrow" else 7
        due_dt = datetime.datetime.combine(now.date() + datetime.timedelta(days=delta), datetime.time(9))
        task_text = task_text[:match.start()] + " " + task_text[match.end():]
    else:
        match = re.search(r"\b(?:by|on|due)\s+(monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b", task_text, re.IGNORECASE)
        if match:
            weekdays = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
            delta = (weekdays.index(match.group(1).lower()) - now.weekday()) % 7 or 7
            due_dt = datetime.datetime.combine(now.date() + datetime.timedelta(days=delta), datetime.time(9))
            task_text = task_text[:match.start()] + " " + task_text[match.end():]

    if due_dt is not None:
        time_match = re.search(r"\bat\s+(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\b", task_text, re.IGNORECASE)
        if time_match:
            hour = int(time_match.group(1))
            minute = int(time_match.group(2) or 0)
            meridiem = (time_match.group(3) or "").lower()
            valid = minute < 60
            if meridiem:
                valid = valid and 1 <= hour <= 12
                if valid and meridiem == "pm" and hour != 12:
                    hour += 12
                elif valid and meridiem == "am" and hour == 12:
                    hour = 0
            else:
                valid = valid and 0 <= hour <= 23
            if valid:
                due_dt = due_dt.replace(hour=hour, minute=minute)
                task_text = task_text[:time_match.start()] + " " + task_text[time_match.end():]

    task_text = re.sub(r"\s+", " ", task_text).strip(" .,!:-")
    if not task_text:
        speak("Please tell me the task description, Sir.")
        return
    connection = _management_db_connect()
    try:
        connection.execute(
            "INSERT INTO tasks (title, due_at, priority, status, created_at) VALUES (?, ?, ?, 'pending', ?)",
            (task_text, due_dt.isoformat(timespec="minutes") if due_dt else None,
             priority, now.isoformat(timespec="seconds")),
        )
        connection.commit()
    finally:
        connection.close()
    due_text = f", due {due_dt.strftime('%A, %d %b at %I:%M %p')}" if due_dt else ""
    print(f"Task added: {task_text} | priority={priority} | due={due_dt}")
    speak(f"Task added: {task_text}. Priority {priority}{due_text}.")


def list_management_tasks(include_completed=False):
    connection = _management_db_connect()
    try:
        if include_completed:
            rows = connection.execute(
                """SELECT id, title, due_at, priority, status FROM tasks
                   ORDER BY CASE WHEN status='pending' THEN 0 ELSE 1 END, due_at IS NULL, due_at, id DESC LIMIT 12"""
            ).fetchall()
        else:
            rows = connection.execute(
                """SELECT id, title, due_at, priority, status FROM tasks
                   WHERE status='pending' ORDER BY due_at IS NULL, due_at, id DESC LIMIT 12"""
            ).fetchall()
        tasks = [dict(row) for row in rows]
    finally:
        connection.close()
    if not tasks:
        speak("There are no pending tasks, Sir." if not include_completed else "There are no saved tasks yet, Sir.")
        return
    print("\nJARVIS MANAGEMENT TASKS")
    spoken = []
    for i, task in enumerate(tasks, start=1):
        due = ""
        if task.get("due_at"):
            try:
                due = "; due " + datetime.datetime.fromisoformat(task["due_at"]).strftime("%d %b")
            except ValueError:
                due = "; due " + task["due_at"]
        print(f"{i}. [{task['status'].upper()}] {task['title']} | {task['priority']}{due}")
        if i <= 5:
            spoken.append(f"{i}. {task['title']}{due}")
    result = "Your pending tasks are: " + ". ".join(spoken) + "."
    if len(tasks) > 5:
        result += f" There are {len(tasks) - 5} more. See the terminal for the full list."
    speak(result)


def _find_pending_task(target):
    connection = _management_db_connect()
    try:
        rows = connection.execute(
            "SELECT id, title FROM tasks WHERE status='pending' ORDER BY id DESC"
        ).fetchall()
        tasks = [dict(row) for row in rows]
    finally:
        connection.close()
    target = str(target or "").strip().lower()
    if not target:
        return tasks[0] if len(tasks) == 1 else None
    matches = [task for task in tasks if target in task["title"].lower()]
    return matches[0] if len(matches) == 1 else None


def complete_management_task(command):
    target = re.sub(
        r"^(?:please\s+)?(?:complete|finish|close|done)\s+(?:the\s+)?task\s*"
        r"|^(?:please\s+)?mark\s+(?:the\s+)?task\s*",
        "", str(command).strip(), flags=re.IGNORECASE
    ).strip(" .,!:")
    target = re.sub(r"\s+(?:as\s+)?(?:done|complete|completed)$", "", target, flags=re.IGNORECASE).strip()
    selected = _find_pending_task(target)
    if not selected:
        speak("I could not uniquely identify that pending task. Please say complete task followed by more of its title.")
        return
    connection = _management_db_connect()
    try:
        connection.execute(
            "UPDATE tasks SET status='completed', completed_at=? WHERE id=?",
            (datetime.datetime.now().isoformat(timespec="seconds"), selected["id"]),
        )
        connection.commit()
    finally:
        connection.close()
    speak(f"Task completed: {selected['title']}.")
    print("Task completed:", selected["title"])


def delete_management_task(command):
    target = re.sub(
        r"^(?:please\s+)?(?:delete|remove)\s+(?:the\s+)?task\s*",
        "", str(command).strip(), flags=re.IGNORECASE
    ).strip(" .,!:")
    selected = _find_pending_task(target)
    if not selected:
        speak("I could not uniquely identify that pending task, Sir.")
        return
    connection = _management_db_connect()
    try:
        connection.execute("DELETE FROM tasks WHERE id=?", (selected["id"],))
        connection.commit()
    finally:
        connection.close()
    speak(f"Task deleted: {selected['title']}.")


def ask_management_about_notes(instruction, query=None):
    notes = search_saved_notes(query, limit=5) if query else get_recent_notes(limit=5)
    if not notes:
        speak("I could not find matching saved notes, Sir.")
        return
    context = "\n\n---\n\n".join(
        f"NOTE: {n['title']} ({n['created_at']})\n{n['content']}" for n in notes
    )[:8000]
    prompt = (
        "You are JARVIS, a local management assistant. Use only the local notes below. "
        "Do not invent people, decisions, deadlines, owners or action items. Say when information is missing. "
        f"Task: {instruction}\n\nSAVED LOCAL NOTES:\n{context}"
    )
    ask_ai(prompt)



def _generate_management_ai_text(prompt, num_predict=700):
    """Generate management text using the local Ollama model; return None if unavailable."""
    try:
        response = requests.post(
            "http://localhost:11434/api/chat",
            json={
                "model": "llama3.2:3b",
                "messages": [
                    {
                        "role": "system",
                        "content": (
                            "You are JARVIS, a careful management assistant. Use only supplied records. "
                            "Never invent tasks, dates, owners, decisions, or meeting facts. "
                            "Clearly label missing information. Make outputs practical and well structured."
                        ),
                    },
                    {"role": "user", "content": str(prompt)[:14000]},
                ],
                "stream": False,
                "keep_alive": "30m",
                "options": {
                    "temperature": 0.25,
                    "num_predict": max(200, min(int(num_predict), 1200)),
                    "num_ctx": 8192,
                },
            },
            timeout=(5, 240),
        )
        response.raise_for_status()
        answer = (response.json().get("message", {}).get("content") or "").strip()
        return answer or None
    except Exception as exc:
        print("Management AI generation unavailable:", exc)
        return None


def _save_management_document(title, content, open_after=True):
    """Save a management document in SQLite and the notes folder; optionally open it."""
    title = re.sub(r"\s+", " ", str(title or "Management Document")).strip()
    content = str(content or "").strip()
    if not content:
        speak("I could not create an empty management document, Sir.")
        return None
    try:
        note_id, filepath = save_management_note(title, content)
        print("\n" + "=" * 72 + f"\n{title}\n" + "=" * 72 + "\n" + content + "\n")
        if open_after:
            try:
                os.startfile(filepath)
            except Exception as exc:
                print("Could not automatically open document:", exc)
        speak(f"{title} has been saved locally. Note number {note_id}.")
        return filepath
    except Exception as exc:
        print("Save Management Document Error:", exc)
        speak("Sorry Sir, I could not save that management document.")
        return None


def _management_task_rows(start_dt=None, end_dt=None, include_all_pending=False):
    """Fetch task rows relevant to a reporting period or all pending work."""
    connection = _management_db_connect()
    try:
        if start_dt is None or end_dt is None:
            rows = connection.execute(
                "SELECT id, title, due_at, priority, status, created_at, completed_at FROM tasks "
                "WHERE status='pending' ORDER BY due_at IS NULL, due_at, id DESC LIMIT 80"
            ).fetchall()
        else:
            start_s = start_dt.isoformat(timespec="seconds")
            end_s = end_dt.isoformat(timespec="seconds")
            rows = connection.execute(
                """SELECT id, title, due_at, priority, status, created_at, completed_at FROM tasks
                   WHERE (created_at >= ? AND created_at <= ?)
                      OR (completed_at >= ? AND completed_at <= ?)
                      OR (due_at >= ? AND due_at <= ?)
                      OR (status='pending' AND due_at IS NOT NULL AND due_at < ?)
                   ORDER BY due_at IS NULL, due_at, id DESC LIMIT 100""",
                (start_s, end_s, start_s, end_s, start_s, end_s, start_s),
            ).fetchall()
        return [dict(row) for row in rows]
    finally:
        connection.close()


def show_overdue_tasks():
    """List pending tasks whose due time has passed."""
    now_text = datetime.datetime.now().isoformat(timespec="minutes")
    connection = _management_db_connect()
    try:
        rows = connection.execute(
            """SELECT id, title, due_at, priority FROM tasks
               WHERE status='pending' AND due_at IS NOT NULL AND due_at < ?
               ORDER BY due_at ASC LIMIT 30""",
            (now_text,),
        ).fetchall()
        tasks = [dict(row) for row in rows]
    finally:
        connection.close()

    if not tasks:
        print("No overdue tasks found.")
        speak("You have no overdue tasks, Sir.")
        return

    print("\nOVERDUE MANAGEMENT TASKS")
    for number, task in enumerate(tasks, start=1):
        try:
            due = datetime.datetime.fromisoformat(task["due_at"]).strftime("%d %b %Y at %I:%M %p")
        except Exception:
            due = task.get("due_at") or "date not available"
        print(f"{number}. {task['title']} | Priority: {task['priority']} | Due: {due}")
    speak(f"You have {len(tasks)} overdue task{'s' if len(tasks) != 1 else ''}. Details are printed in the JARVIS terminal.")


def create_work_report(period="daily"):
    """Create a daily or weekly report from actual local notes and task records."""
    now = datetime.datetime.now().replace(microsecond=0)
    if period == "weekly":
        start_date = now.date() - datetime.timedelta(days=now.weekday())
        label = "Weekly"
        period_title = f"Week of {start_date.strftime('%d %b %Y')}"
    else:
        start_date = now.date()
        label = "Daily"
        period_title = now.strftime("%d %b %Y")
    start_dt = datetime.datetime.combine(start_date, datetime.time.min)
    notes = []
    connection = _management_db_connect()
    try:
        notes = [dict(row) for row in connection.execute(
            """SELECT id, title, content, created_at FROM notes
               WHERE created_at >= ? AND created_at <= ?
               ORDER BY created_at DESC LIMIT 30""",
            (start_dt.isoformat(timespec="seconds"), now.isoformat(timespec="seconds")),
        ).fetchall()]
    finally:
        connection.close()
    tasks = _management_task_rows(start_dt, now)

    lines = [f"{label.upper()} WORK REPORT — {period_title}", f"Generated: {now.strftime('%d %b %Y %I:%M %p')}", ""]
    if tasks:
        lines.append("TASKS")
        for task in tasks:
            due = task.get("due_at") or "No deadline recorded"
            try:
                due = datetime.datetime.fromisoformat(due).strftime("%d %b %Y %I:%M %p") if due != "No deadline recorded" else due
            except Exception:
                pass
            lines.append(f"- [{task['status']}] {task['title']} | Priority: {task['priority']} | Due: {due}")
    else:
        lines.append("TASKS\n- No matching tasks were recorded during this period.")
    lines.append("")
    if notes:
        lines.append("NOTES / MEETINGS")
        for note in notes:
            excerpt = re.sub(r"\s+", " ", note.get("content", "")).strip()[:700]
            lines.append(f"- {note['title']} ({note['created_at']}): {excerpt}")
    else:
        lines.append("NOTES / MEETINGS\n- No notes were saved during this period.")

    source_material = "\n".join(lines)
    prompt = (
        f"Prepare a clear {period.lower()} work report for a manager. Date range: "
        f"{start_dt.strftime('%d %b %Y')} through {now.strftime('%d %b %Y %I:%M %p')}. "
        "Use only the source data below. Include an executive summary, completed work, pending work, "
        "overdue items, meeting/decision highlights, risks, and next actions where the source supports them. "
        "Do not claim a task is complete unless its status says completed. Do not invent data. "
        "If a section has no data, say no record was found.\n\nSOURCE DATA:\n" + source_material
    )
    report = _generate_management_ai_text(prompt, num_predict=900)
    if not report:
        report = source_material + "\n\nAI summary unavailable. This report contains the stored local records only."
    title = f"{label} Work Report - {period_title}"
    _save_management_document(title, report, open_after=True)


def create_meeting_agenda(command):
    """Create an editable meeting agenda template and save it locally."""
    raw = str(command or "").strip()
    tail = re.sub(
        r"^(?:please\s+)?(?:create|prepare|make)\s+(?:(?:a|the)\s+)?(?:meeting\s+)?agenda\s+(?:for|about)\s*",
        "", raw, flags=re.IGNORECASE,
    ).strip(" .,!:")
    if not tail:
        tail = "Team Meeting"

    now = datetime.datetime.now()
    meeting_date = None
    date_patterns = [
        (r"\btomorrow(?:'s)?\b", 1),
        (r"\btoday(?:'s)?\b", 0),
    ]
    for pattern, day_delta in date_patterns:
        match = re.search(pattern, tail, re.IGNORECASE)
        if match:
            meeting_date = now.date() + datetime.timedelta(days=day_delta)
            tail = tail[:match.start()] + " " + tail[match.end():]
            break
    if meeting_date is None:
        weekdays = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
        match = re.search(r"\b(?:next\s+|on\s+|this\s+)?(monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b", tail, re.IGNORECASE)
        if match:
            weekday = weekdays.index(match.group(1).lower())
            day_delta = (weekday - now.weekday()) % 7
            if day_delta == 0 or re.search(r"\bnext\s+", tail[max(0, match.start()-6):match.start()], re.IGNORECASE):
                day_delta = day_delta or 7
            meeting_date = now.date() + datetime.timedelta(days=day_delta)
            tail = tail[:match.start()] + " " + tail[match.end():]
    tail = re.sub(r"\b(?:on|for|at)\b", " ", tail, flags=re.IGNORECASE)
    tail = re.sub(r"\s+", " ", tail).strip(" '’.,!:-") or "Team Meeting"
    date_label = meeting_date.strftime("%A, %d %B %Y") if meeting_date else "Date to be confirmed"
    title = f"Meeting Agenda - {tail.title()}"
    content = (
        f"MEETING: {tail.title()}\nDATE: {date_label}\nTIME: To be confirmed\n"
        "MEETING OWNER: To be confirmed\n\n"
        "MEETING OBJECTIVE\n- What outcome should this meeting achieve?\n\n"
        "AGENDA\n"
        "1. Welcome and meeting objective\n"
        "2. Review previous action items\n"
        "3. Team updates and progress\n"
        "4. Key issues, blockers, and risks\n"
        "5. Decisions required\n"
        "6. New action items: task, owner, deadline\n"
        "7. Summary and next meeting\n\n"
        "DISCUSSION NOTES\n- Add notes here.\n\n"
        "DECISIONS MADE\n- Record confirmed decisions here.\n\n"
        "ACTION ITEMS\n- Task: ____________________ | Owner: __________ | Deadline: __________\n\n"
        "FOLLOW-UP\n- Follow-up date: __________\n- Items requiring escalation: __________\n"
    )
    _save_management_document(title, content, open_after=True)


def prepare_followup_list(command):
    """Use saved meeting notes and open tasks to prepare a grounded follow-up list."""
    raw = str(command or "").strip()
    target = re.sub(
        r"^(?:please\s+)?(?:prepare|create|make|show)\s+(?:a\s+)?(?:meeting\s+)?follow[ -]?up\s+list\s+(?:for|from|about)\s*",
        "", raw, flags=re.IGNORECASE,
    ).strip(" .,!:")
    target = re.sub(r"^(?:the|my)\s+", "", target, flags=re.IGNORECASE).strip()
    matched_notes = search_saved_notes(target, limit=8) if target else get_recent_notes(limit=8)
    if not matched_notes and target:
        print(f"No saved notes matched '{target}'. Using recent notes instead.")
        matched_notes = get_recent_notes(limit=5)
    tasks = _management_task_rows()
    note_context = "\n\n---\n\n".join(
        f"NOTE: {note['title']} | {note['created_at']}\n{note['content'][:1800]}"
        for note in matched_notes
    )[:9000]
    task_context = "\n".join(
        f"- {task['title']} | Status: {task['status']} | Priority: {task['priority']} | Due: {task.get('due_at') or 'not set'}"
        for task in tasks
    ) or "No pending tasks recorded."
    prompt = (
        f"Create a practical follow-up list for the management person after this meeting/topic: {target or 'recent meetings'}. "
        "Use only facts from the notes and existing task list. Separate confirmed action items from suggested questions. "
        "Include owner and deadline only when explicitly present; otherwise write 'Not assigned' or 'Not specified'. "
        "Do not automatically create new tasks.\n\nSAVED NOTES:\n" + (note_context or "No matching saved notes found.") +
        "\n\nCURRENT PENDING TASKS:\n" + task_context
    )
    followups = _generate_management_ai_text(prompt, num_predict=850)
    if not followups:
        followups = (
            f"FOLLOW-UP LIST — {target or 'Recent Meetings'}\n\n"
            "Saved notes matching this topic:\n" + (note_context or "- No matching saved notes were found.") +
            "\n\nCurrent pending tasks:\n" + task_context +
            "\n\nAI follow-up suggestions were unavailable. Review the source notes and assign owners/deadlines manually."
        )
    title = "Follow-up List - " + (target.title() if target else "Recent Meetings")
    _save_management_document(title, followups, open_after=True)


def show_saved_notes(query=None):
    notes = search_saved_notes(query, limit=8) if query else get_recent_notes(limit=8)
    if not notes:
        speak("I could not find any matching saved notes, Sir.")
        return
    print("\nJARVIS SAVED NOTES")
    for note in notes:
        print(f"[{note['id']}] {note['title']} | {note['created_at']}\n{note['content'][:350]}\n")
    titles = ". ".join(note["title"] for note in notes[:5])
    speak(f"I found {len(notes)} saved notes. The latest notes are: {titles}. Details are in the local notes folder and database.")


def start_note_dictation(command):
    """Open Notepad and save dictated text in Notepad, SQLite and a .txt file."""
    global _note_dictation_active, _active_note_title, _active_note_text, _typing_mode_active
    if _note_dictation_active:
        speak("Note dictation is already active, Sir. Say save notes to finish.")
        return
    if _typing_mode_active:
        speak("Please say stop typing before starting a separate note dictation session, Sir.")
        return
    raw = str(command).strip()
    prefixes = (
        "start note dictation", "start meeting notes", "take meeting notes",
        "start voice notes", "start notes", "take notes"
    )
    title = ""
    for prefix in prefixes:
        if raw.lower().startswith(prefix):
            title = raw[len(prefix):].strip(" .,!:-")
            break
    title = re.sub(r"^(?:called|named|about)\s+", "", title, flags=re.IGNORECASE).strip()
    if not title:
        title = "Meeting Notes" if "meeting" in raw.lower() else "Voice Note"
        title += " " + datetime.datetime.now().strftime("%d %b %Y %I:%M %p")
    try:
        subprocess.Popen(["notepad.exe"])
        time.sleep(1.2)
        try:
            import win32gui
            import win32con
            import win32process

            candidates = []
            def _find_notepad(hwnd, _):
                try:
                    if not win32gui.IsWindowVisible(hwnd):
                        return True
                    _, pid = win32process.GetWindowThreadProcessId(hwnd)
                    process_name = psutil.Process(pid).name().lower()
                    window_title = win32gui.GetWindowText(hwnd)
                    if process_name == "notepad.exe" or "notepad" in window_title.lower():
                        candidates.append(hwnd)
                except Exception:
                    pass
                return True

            win32gui.EnumWindows(_find_notepad, None)
            if candidates:
                hwnd = candidates[0]
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd)
                time.sleep(0.2)
        except Exception as focus_error:
            print("Notepad focus warning:", focus_error)
    except Exception as exc:
        print("Notepad Launch Error:", exc)
        speak("I could not open Notepad. Please open Notepad and try again, Sir.")
        return

    _active_note_title = title
    _active_note_text = ""
    _note_dictation_active = True
    _typing_stop_event.clear()
    try:
        while True:
            _typing_queue.get_nowait()
            _typing_queue.task_done()
    except queue.Empty:
        pass
    _typing_mode_active = True
    _start_typing_worker()
    _typing_queue.put(f"{title}\n{'=' * min(max(len(title), 12), 60)}\n\n")
    speak(f"Note dictation started in Notepad. Title: {title}. Speak naturally, then say save notes to finish.")
    print(f"Note dictation active: {title}")


def _remove_last_sentence_from_note_text(text):
    value = str(text or "").rstrip()
    if not value:
        return ""
    punctuation_positions = [value.rfind(mark) for mark in ".!?"]
    last = max(punctuation_positions)
    if value[-1] not in ".!?":
        # The final sentence may be unfinished; preserve the last completed sentence.
        return value[:last + 1].rstrip() + " " if last >= 0 else ""
    previous = max(value.rfind(".", 0, last), value.rfind("!", 0, last), value.rfind("?", 0, last))
    return value[:previous + 1].rstrip() + " " if previous >= 0 else ""


def _record_note_dictation_text(text):
    global _active_note_text
    text = str(text or "").strip()
    if not text:
        return
    controls = re.compile(
        r"\b(?:remove\s+(?:the\s+)?last\s+word|delete\s+(?:the\s+)?last\s+word|"
        r"remove\s+previous\s+word|delete\s+previous\s+word|remove\s+typed\s+word|"
        r"remove\s+word|delete\s+word|back\s*space)\b", re.IGNORECASE
    )
    matches = list(controls.finditer(text))
    if not matches:
        _active_note_text += text + " "
        _queue_voice_text(text)
        print("Note dictation queued:", text)
        return
    cursor = 0
    for match in matches:
        prefix = text[cursor:match.start()]
        if prefix:
            _active_note_text += prefix
            _typing_queue.put(prefix)
        _active_note_text = re.sub(r"\s*\S+\s*$", " ", _active_note_text.rstrip())
        _typing_queue.put(("remove_last_word",))
        cursor = match.end()
    suffix = text[cursor:]
    if suffix:
        _active_note_text += suffix + " "
        _typing_queue.put(suffix + " ")


def stop_note_dictation():
    global _note_dictation_active, _active_note_title, _active_note_text, _typing_mode_active
    if not _note_dictation_active:
        speak("Note dictation is not active, Sir.")
        return
    try:
        _typing_queue.join()
    except Exception as exc:
        print("Dictation queue flush warning:", exc)
    title = _active_note_title or "Voice Note"
    content = _active_note_text.strip()
    _note_dictation_active = False
    _typing_mode_active = False
    _typing_stop_event.set()
    worker = _typing_thread
    if worker is not None and worker.is_alive():
        worker.join(timeout=0.7)
    try:
        if not content:
            speak("The note is empty, so nothing was saved, Sir.")
            return
        note_id, filepath = save_management_note(title, content)
        speak(f"Notes saved locally, Sir. Note number {note_id}.")
        print("Saved note file:", filepath)
    except Exception as exc:
        print("Save Note Dictation Error:", exc)
        speak("Sorry Sir, I could not save the notes to local storage.")
    finally:
        _active_note_title = ""
        _active_note_text = ""


def create_note():
    speak("What should I write in the note, Sir?")
    note_text = listen()
    if not note_text:
        speak("Sorry Sir, I could not hear the note.")
        return
    title = "Voice Note " + datetime.datetime.now().strftime("%d %b %Y %I:%M %p")
    try:
        note_id, filepath = save_management_note(title, note_text)
        speak(f"Note saved locally, Sir. Note number {note_id}.")
        print(f"Note saved at: {filepath}")
    except Exception as exc:
        print("Note Error:", exc)
        speak("Sorry Sir, I could not create the note.")


# ------------------------------------------------------------
# WEATHER
# ------------------------------------------------------------

def get_weather(city):

    try:

        url = (
            "https://wttr.in/"
            + city.replace(" ", "+")
            + "?format=3"
        )

        response = requests.get(
            url,
            timeout=10
        )

        if response.status_code == 200:

            weather = response.text.strip()

            print("Weather:", weather)

            speak(
                f"The weather is {weather}"
            )

        else:

            speak(
                "Sorry Sir, I could not get the weather information."
            )

    except Exception as e:

        print("Weather Error:", e)

        speak(
            "Sorry Sir, I could not connect to the weather service."
        )


# ------------------------------------------------------------
# WIKIPEDIA
# ------------------------------------------------------------


def search_wikipedia(topic):
    topic = topic.strip()

    if not topic:
        speak("Sir, please tell me what to search on Wikipedia.")
        return

    try:
        wikipedia.set_lang("en")

        summary = wikipedia.summary(
            topic,
            sentences=2,
            auto_suggest=True,
            redirect=True
        )

        print("\nWikipedia:")
        print(summary)
        speak(summary)

    except wikipedia.exceptions.DisambiguationError as e:
        print("Wikipedia topics:", e.options[:5])
        speak(
            "Sir, I found multiple topics. "
            "Please specify which topic you mean."
        )

    except wikipedia.exceptions.PageError:
        speak(f"Sorry Sir, I could not find {topic} on Wikipedia.")

    except Exception as e:
        print("Wikipedia Error:", repr(e))

        # Retry once in case the response was temporarily invalid.
        try:
            time.sleep(0.5)
            summary = wikipedia.summary(
                topic,
                sentences=2,
                auto_suggest=True,
                redirect=True
            )
            print("\nWikipedia:")
            print(summary)
            speak(summary)

        except Exception as retry_error:
            print("Wikipedia Retry Error:", repr(retry_error))
            speak(
                "Sorry Sir, Wikipedia is temporarily unavailable. "
                "Please try again later."
            )



# ============================================================
# INTERNET STATUS
# ============================================================

def check_internet():

    try:

        response = requests.get(
            "https://www.google.com",
            timeout=5
        )

        if response.status_code == 200:

            speak("Yes Sir, the internet is working properly.")

        else:

            speak("Sir, the internet connection is not working properly.")

    except Exception as e:

        print("Internet Error:", e)

        speak("No Sir, the internet is not available.")



# ============================================================
# NETWORK DIAGNOSTICS
# Voice command: "Jarvis, network report"
# Uses Python sockets and built-in Windows networking commands.
# Does not change network settings or retrieve a public IP address.
# ============================================================

def network_report():
    """Report active network adapters, local IP, Wi-Fi details, and connectivity."""
    try:
        system_root = os.environ.get("SystemRoot") or os.environ.get("WINDIR") or r"C:\Windows"
        system32 = os.path.join(system_root, "System32")
        netsh_exe = os.path.join(system32, "netsh.exe")
        route_exe = os.path.join(system32, "route.exe")

        print("\n" + "=" * 68)
        print(" J.A.R.V.I.S. — NETWORK DIAGNOSTICS")
        print(" Generated:", datetime.datetime.now().strftime("%d %b %Y  %H:%M:%S"))
        print("=" * 68)

        # Adapter state and local IPv4 addresses from psutil.
        try:
            adapter_stats = psutil.net_if_stats()
            adapter_addresses = psutil.net_if_addrs()
        except Exception as exc:
            adapter_stats, adapter_addresses = {}, {}
            print("Adapter details unavailable:", exc)

        active_adapters = []
        local_ipv4 = []
        for adapter_name, stats in adapter_stats.items():
            # Skip loopback and virtual tunnel adapters when reporting likely active routes,
            # but keep any actual IPv4 addresses visible in the full adapter list.
            adapter_addresses_list = adapter_addresses.get(adapter_name, [])
            ipv4_addresses = [
                item.address for item in adapter_addresses_list
                if getattr(item, "family", None) == socket.AF_INET
                and item.address and not item.address.startswith("127.")
            ]
            is_up = bool(getattr(stats, "isup", False))
            if is_up:
                active_adapters.append(adapter_name)
            for address in ipv4_addresses:
                local_ipv4.append((adapter_name, address))

        # Prefer active-adapter addresses in the summary so a disconnected VPN
        # or virtual adapter is less likely to be reported as the primary IP.
        local_ipv4.sort(
            key=lambda item: not bool(getattr(adapter_stats.get(item[0]), "isup", False))
        )

        print("Active adapters:")
        if active_adapters:
            for name in active_adapters:
                stats = adapter_stats[name]
                speed = getattr(stats, "speed", 0)
                speed_text = f" | {speed} Mbps" if speed else ""
                print(f"  - {name}: UP{speed_text}")
        else:
            print("  No active network adapters reported.")

        print("Local IPv4 addresses:")
        if local_ipv4:
            for name, address in local_ipv4:
                print(f"  - {name}: {address}")
        else:
            print("  No non-loopback IPv4 address found.")

        # Wi-Fi details are optional; Ethernet-only PCs and Windows versions
        # without WLAN support should still complete the network report.
        wifi_ssid = None
        wifi_signal = None
        wifi_state = None
        if os.path.isfile(netsh_exe):
            try:
                result = subprocess.run(
                    [netsh_exe, "wlan", "show", "interfaces"],
                    capture_output=True,
                    text=True,
                    timeout=4,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    check=False,
                    errors="replace",
                )
                output = result.stdout or ""
                for line in output.splitlines():
                    if ":" not in line:
                        continue
                    label, value = line.split(":", 1)
                    label = label.strip().lower()
                    value = value.strip()
                    if label == "state" and value:
                        wifi_state = value
                    elif label == "ssid" and value and label != "bssid":
                        # A localized Windows label may differ; on English Windows this
                        # selects the current SSID. Never print BSSID/MAC identifiers.
                        wifi_ssid = value
                    elif label == "signal" and value:
                        wifi_signal = value
            except (subprocess.SubprocessError, OSError) as exc:
                print("Wi-Fi details unavailable:", exc)

        if wifi_state or wifi_ssid or wifi_signal:
            print("Wi-Fi status:")
            print("  State:", wifi_state or "Unavailable")
            print("  SSID:", wifi_ssid or "Not connected / unavailable")
            print("  Signal:", wifi_signal or "Unavailable")
        else:
            print("Wi-Fi status      : Not connected or WLAN details unavailable")

        # Discover the default gateway from the numeric IPv4 route table.
        gateway = None
        if os.path.isfile(route_exe):
            try:
                result = subprocess.run(
                    [route_exe, "print", "-4"],
                    capture_output=True,
                    text=True,
                    timeout=4,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    check=False,
                    errors="replace",
                )
                for line in (result.stdout or "").splitlines():
                    match = re.match(
                        r"^\s*0\.0\.0\.0\s+0\.0\.0\.0\s+(\d{1,3}(?:\.\d{1,3}){3})\s+",
                        line,
                    )
                    if match and match.group(1) != "0.0.0.0":
                        gateway = match.group(1)
                        break
            except (subprocess.SubprocessError, OSError) as exc:
                print("Default gateway unavailable:", exc)
        print("Default gateway  :", gateway or "Unavailable")

        # Internet reachability and latency via a short TCP connection attempt.
        # TCP tests are used instead of ICMP ping because some networks block ping.
        latency_ms = None
        tested_host = None
        for host in ("1.1.1.1", "8.8.8.8"):
            started = time.perf_counter()
            try:
                with socket.create_connection((host, 443), timeout=2.0):
                    latency_ms = (time.perf_counter() - started) * 1000.0
                    tested_host = host
                    break
            except OSError:
                continue

        dns_ok = False
        dns_address = None
        try:
            dns_started = time.perf_counter()
            dns_address = socket.gethostbyname("www.microsoft.com")
            dns_latency_ms = (time.perf_counter() - dns_started) * 1000.0
            dns_ok = True
        except OSError:
            dns_latency_ms = None

        internet_ok = latency_ms is not None
        print("Internet reachability:", "AVAILABLE" if internet_ok else "NOT CONFIRMED")
        if internet_ok:
            print(f"TCP connect latency : {latency_ms:.0f} ms (tested {tested_host}:443)")
        else:
            print("TCP connect latency : Unavailable (outbound connection failed)")
        print("DNS resolution      :", f"OK ({dns_address})" if dns_ok else "FAILED / BLOCKED")
        if dns_ok and dns_latency_ms is not None:
            print(f"DNS lookup time     : {dns_latency_ms:.0f} ms")
        print("Note: A blocked test endpoint or firewall can affect these checks.")
        print("=" * 68 + "\n")

        adapter_summary = active_adapters[0] if active_adapters else "no active adapter detected"
        ip_summary = local_ipv4[0][1] if local_ipv4 else None
        parts = ["Network report complete, Sir."]
        if wifi_state and wifi_state.lower() in ("connected", "connect\u00e9", "conectado"):
            if wifi_ssid:
                parts.append(f"Wi-Fi is connected to {wifi_ssid}.")
            else:
                parts.append("Wi-Fi is connected.")
            if wifi_signal:
                parts.append(f"Signal strength is {wifi_signal}.")
        else:
            parts.append(f"Network adapter status: {adapter_summary}.")
        if ip_summary:
            parts.append(f"A local IPv4 address is {ip_summary}.")
        if internet_ok:
            parts.append(f"Internet connectivity is available, with about {latency_ms:.0f} milliseconds TCP connection latency.")
        else:
            parts.append("Internet connectivity could not be confirmed by the connection test.")
        parts.append("The full details are shown in the terminal.")
        speak(" ".join(parts))

    except Exception as exc:
        print("Network Diagnostics Error:", exc)
        speak("Sorry Sir, I could not complete the network report.")


def add_reminder(command):
    global reminders

    try:
        text = command.strip()

        # Normalize different ways of saying AM / PM
        text = re.sub(
            r"\ba\s*\.?\s*m\s*\.?\b",
            "am",
            text,
            flags=re.IGNORECASE
        )

        text = re.sub(
            r"\bp\s*\.?\s*m\s*\.?\b",
            "pm",
            text,
            flags=re.IGNORECASE
        )

        match = re.search(
            r"\bat\s+(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\b",
            text,
            re.IGNORECASE
        )

        if not match:
            speak(
                "Sir, please specify the reminder time, for example six PM."
            )
            return

        hour = int(match.group(1))
        minute = int(match.group(2) or 0)
        am_pm = (match.group(3) or "").lower()

        if minute > 59:
            speak("Sir, that is not a valid minute value.")
            return

        if am_pm:
            if hour < 1 or hour > 12:
                speak("Sir, please give the time between 1 and 12.")
                return

            if am_pm == "pm" and hour != 12:
                hour += 12

            elif am_pm == "am" and hour == 12:
                hour = 0

        elif hour > 23:
            speak("Sir, that is not a valid time.")
            return

        reminder_text = text[:match.start()].strip()

        reminder_text = re.sub(
            r"^remind\s+me\s*",
            "",
            reminder_text,
            flags=re.IGNORECASE
        )

        reminder_text = re.sub(
            r"^to\s+",
            "",
            reminder_text,
            flags=re.IGNORECASE
        ).strip()

        if not reminder_text:
            speak("What should I remind you about, Sir?")
            reminder_text = listen()

        if not reminder_text:
            speak("Sorry Sir, I could not hear the reminder.")
            return

        now = datetime.datetime.now()

        target = now.replace(
            hour=hour,
            minute=minute,
            second=0,
            microsecond=0
        )

        if target <= now:
            target += datetime.timedelta(days=1)

        reminders.append({
            "time": target,
            "text": reminder_text,
            "notified": False
        })

        display_time = target.strftime("%I:%M %p").lstrip("0")

        speak(
            f"Reminder set for {display_time}, Sir."
        )

        print(
            f"Reminder set: {display_time} - {reminder_text}"
        )

    except Exception as e:
        print("Reminder Error:", e)
        speak(
            "Sorry Sir, I could not set the reminder."
        )


def cancel_reminders():
    global reminders
    reminders.clear()
    speak("All reminders have been cancelled, Sir.")


def complete_reminder(command):
    """Mark one pending reminder as done and remove it from the HUD list."""
    global reminders

    try:
        body = re.sub(
            r"^(?:hey\s+)?jarvis[\s,:-]*", "", str(command).strip(), flags=re.IGNORECASE
        )
        target = re.sub(
            r"^(?:mark\s+reminder\s+done|complete\s+reminder|finish\s+reminder|dismiss\s+reminder|reminder\s+done|done\s+reminder)\s*",
            "", body, flags=re.IGNORECASE
        ).strip(" .,!:")

        if not reminders:
            speak("There are no pending reminders, Sir.")
            return

        selected = None
        if target:
            target_lower = target.lower()
            matches = [r for r in reminders if target_lower in str(r.get("text", "")).lower()]
            if len(matches) == 1:
                selected = matches[0]
            elif len(matches) > 1:
                speak("More than one reminder matches that description. Please say more of the reminder text.")
                return
            else:
                speak("I could not find a reminder matching that description, Sir.")
                return
        else:
            now = datetime.datetime.now()
            due = [r for r in reminders if r.get("time") <= now]
            if len(due) == 1:
                selected = due[0]
            elif len(reminders) == 1:
                selected = reminders[0]
            elif due:
                selected = min(due, key=lambda r: r.get("time", now))
            else:
                speak("You have multiple reminders. Please say reminder done followed by the reminder text.")
                return

        reminders.remove(selected)
        speak(f"Reminder marked done: {selected.get('text', 'reminder')}, Sir.")
        print("Reminder completed:", selected.get("text", "reminder"))

    except Exception as exc:
        print("Complete Reminder Error:", exc)
        speak("Sorry Sir, I could not mark that reminder as done.")


# ============================================================
# TIMER
# ============================================================

def set_timer(command):
    global active_timer_end

    try:
        match = re.search(
            r"(?:set\s+(?:a\s+)?timer(?:\s+for)?|timer\s+for)\s*"
            r"(\d+)\s*(seconds?|secs?|minutes?|mins?|hours?|hrs?)",
            command,
            re.IGNORECASE
        )

        if not match:
            speak(
                "Sir, please say something like, set a timer for ten minutes."
            )
            return

        value = int(match.group(1))
        unit = match.group(2).lower()

        if value <= 0:
            speak("Sir, the timer duration must be greater than zero.")
            return

        if unit.startswith("second") or unit.startswith("sec"):
            seconds = value
        elif unit.startswith("minute") or unit.startswith("min"):
            seconds = value * 60
        else:
            seconds = value * 3600

        active_timer_end = time.monotonic() + seconds

        if seconds < 60:
            duration_text = f"{seconds} seconds"
        elif seconds % 3600 == 0:
            duration_text = f"{seconds // 3600} hours"
        else:
            duration_text = f"{seconds // 60} minutes"

        speak(
            f"Timer set for {duration_text}, Sir."
        )

    except Exception as e:
        print("Timer Error:", e)
        speak("Sorry Sir, I could not set the timer.")


def cancel_timer():
    global active_timer_end
    active_timer_end = None
    speak("The timer has been cancelled, Sir.")


# ============================================================
# STOPWATCH
# ============================================================

def start_stopwatch():
    global stopwatch_start, stopwatch_elapsed

    if stopwatch_start is not None:
        speak("The stopwatch is already running, Sir.")
        return

    was_paused = stopwatch_elapsed > 0
    speak("Stopwatch resumed, Sir." if was_paused else "Stopwatch started, Sir.")
    stopwatch_start = time.monotonic()


def stop_stopwatch():
    global stopwatch_start, stopwatch_elapsed

    if stopwatch_start is None:
        speak("Sir, the stopwatch is not running.")
        return

    stopwatch_elapsed += time.monotonic() - stopwatch_start
    stopwatch_start = None

    speak(
        f"Stopwatch stopped at {format_duration(stopwatch_elapsed)}, Sir."
    )


def read_stopwatch():
    if stopwatch_start is not None:
        elapsed = (
            stopwatch_elapsed
            + time.monotonic() - stopwatch_start
        )
    else:
        elapsed = stopwatch_elapsed

    if elapsed <= 0:
        speak("Sir, the stopwatch is at zero.")
        return

    speak(
        f"The stopwatch is at {format_duration(elapsed)}, Sir."
    )


def reset_stopwatch():
    global stopwatch_start, stopwatch_elapsed
    stopwatch_start = None
    stopwatch_elapsed = 0.0
    speak("Stopwatch reset, Sir.")


def format_duration(seconds):
    seconds = int(seconds)

    hours = seconds // 3600
    minutes = (seconds % 3600) // 60
    secs = seconds % 60

    if hours:
        return f"{hours} hours, {minutes} minutes, and {secs} seconds"

    if minutes:
        return f"{minutes} minutes and {secs} seconds"

    return f"{secs} seconds"


# ============================================================
# CAMERA + SCREEN VIDEO RECORDING
# ============================================================

def _recording_file_path(kind):
    folder = os.path.join(_RECORDINGS_ROOT, "Camera" if kind == "camera" else "Screen")
    os.makedirs(folder, exist_ok=True)
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(folder, f"{kind}_recording_{timestamp}.mp4")


def _finish_recording_session(kind, state):
    with _RECORDING_LOCK:
        if _RECORDING_SESSIONS.get(kind) is state:
            _RECORDING_SESSIONS[kind] = None


def get_video_recording_status():
    """Return lightweight recording state for the GUI without touching capture devices."""
    result = {}
    with _RECORDING_LOCK:
        for kind in ("camera", "screen"):
            state = _RECORDING_SESSIONS.get(kind)
            active = bool(
                state is not None
                and state.get("thread") is not None
                and state["thread"].is_alive()
                and not state["stop"].is_set()
            )
            result[f"{kind}_active"] = active
            result[f"{kind}_paused"] = bool(active and not state["resume"].is_set())
    return result


def get_camera_preview_frame():
    """Return a safe copy of the latest downscaled BGR webcam preview frame."""
    with _RECORDING_LOCK:
        state = _RECORDING_SESSIONS.get("camera")
    if state is None:
        return None

    preview_lock = state.get("preview_lock")
    if preview_lock is None:
        return None
    with preview_lock:
        frame = state.get("preview_frame")
        return None if frame is None else frame.copy()


def _camera_recording_worker(state):
    import cv2
    capture = None
    writer = None
    try:
        capture = cv2.VideoCapture(0, cv2.CAP_DSHOW)
        if not capture.isOpened():
            raise RuntimeError("Could not access the webcam.")

        capture.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
        capture.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
        capture.set(cv2.CAP_PROP_FPS, _CAMERA_RECORDING_FPS)

        first_ok, first_frame = capture.read()
        if not first_ok or first_frame is None:
            raise RuntimeError("The webcam opened but did not provide a frame.")

        height, width = first_frame.shape[:2]
        writer = cv2.VideoWriter(
            state["path"], cv2.VideoWriter_fourcc(*"mp4v"),
            float(_CAMERA_RECORDING_FPS), (width, height)
        )
        if not writer.isOpened():
            raise RuntimeError("Could not create the MP4 camera recording.")

        # Publish a small preview frame for the HUD. The recorder owns the only
        # webcam handle; the GUI reads copies of this cached frame (no 2nd capture).
        preview_width = 320
        preview_height = max(1, int(height * (preview_width / float(width))))
        initial_preview = cv2.resize(
            first_frame, (preview_width, preview_height), interpolation=cv2.INTER_AREA
        ) if width > preview_width else first_frame.copy()
        with state["preview_lock"]:
            state["preview_frame"] = initial_preview

        state["ready"].set()
        print("[REC] Camera recording started:", state["path"])
        next_frame = time.perf_counter()
        last_preview_update = 0.0
        while not state["stop"].is_set():
            ok, frame = capture.read()
            if ok and frame is not None:
                if state["resume"].is_set():
                    writer.write(frame)

                # Refresh the HUD preview at about 4 FPS to keep CPU usage low.
                now = time.perf_counter()
                if now - last_preview_update >= 0.25:
                    preview = cv2.resize(
                        frame, (preview_width, preview_height), interpolation=cv2.INTER_AREA
                    ) if width > preview_width else frame.copy()
                    with state["preview_lock"]:
                        state["preview_frame"] = preview
                    last_preview_update = now

            next_frame += 1.0 / _CAMERA_RECORDING_FPS
            delay = next_frame - time.perf_counter()
            if delay > 0:
                state["stop"].wait(min(delay, 0.05))
            else:
                next_frame = time.perf_counter()
    except Exception as exc:
        state["error"] = str(exc)
        print("Camera recording error:", exc)
    finally:
        if writer is not None:
            writer.release()
        if capture is not None:
            capture.release()
        state["ready"].set()
        if os.path.isfile(state["path"]):
            print("[REC] Camera recording saved:", state["path"])
        _finish_recording_session("camera", state)


def _screen_recording_worker(state):
    import cv2
    import numpy as np
    writer = None
    try:
        first_image = pyautogui.screenshot()
        first_frame = cv2.cvtColor(np.asarray(first_image), cv2.COLOR_RGB2BGR)
        height, width = first_frame.shape[:2]

        max_width, max_height = _SCREEN_RECORDING_MAX_SIZE
        scale = min(1.0, max_width / float(width), max_height / float(height))
        output_size = (max(1, int(width * scale)), max(1, int(height * scale)))
        if output_size != (width, height):
            first_frame = cv2.resize(first_frame, output_size, interpolation=cv2.INTER_AREA)

        writer = cv2.VideoWriter(
            state["path"], cv2.VideoWriter_fourcc(*"mp4v"),
            float(_SCREEN_RECORDING_FPS), output_size
        )
        if not writer.isOpened():
            raise RuntimeError("Could not create the MP4 screen recording.")

        writer.write(first_frame)
        state["ready"].set()
        print("[REC] Screen recording started:", state["path"])
        frame_interval = 1.0 / _SCREEN_RECORDING_FPS
        next_frame = time.perf_counter() + frame_interval

        while not state["stop"].is_set():
            if not state["resume"].is_set():
                state["stop"].wait(0.1)
                next_frame = time.perf_counter() + frame_interval
                continue

            remaining = next_frame - time.perf_counter()
            if remaining > 0 and state["stop"].wait(remaining):
                break
            if state["stop"].is_set():
                break

            image = pyautogui.screenshot()
            frame = cv2.cvtColor(np.asarray(image), cv2.COLOR_RGB2BGR)
            if frame.shape[1] != output_size[0] or frame.shape[0] != output_size[1]:
                frame = cv2.resize(frame, output_size, interpolation=cv2.INTER_AREA)
            writer.write(frame)
            next_frame = time.perf_counter() + frame_interval
    except Exception as exc:
        state["error"] = str(exc)
        print("Screen recording error:", exc)
    finally:
        if writer is not None:
            writer.release()
        state["ready"].set()
        if os.path.isfile(state["path"]):
            print("[REC] Screen recording saved:", state["path"])
        _finish_recording_session("screen", state)


def start_video_recording(kind):
    """Start a webcam or screen recording in a background thread."""
    if kind not in ("camera", "screen"):
        return

    with _RECORDING_LOCK:
        current = _RECORDING_SESSIONS.get(kind)
        if current is not None and current["thread"].is_alive():
            speak(f"{kind.title()} recording is already running, Sir.")
            return

        path = _recording_file_path(kind)
        state = {
            "kind": kind,
            "path": path,
            "stop": threading.Event(),
            "resume": threading.Event(),
            "ready": threading.Event(),
            "error": None,
            "preview_lock": threading.Lock(),
            "preview_frame": None,
        }
        state["resume"].set()
        worker = _camera_recording_worker if kind == "camera" else _screen_recording_worker
        thread = threading.Thread(
            target=worker, args=(state,), name=f"JARVIS-{kind}-recording", daemon=True
        )
        state["thread"] = thread
        _RECORDING_SESSIONS[kind] = state
        thread.start()

    # Give the capture device/writer a short chance to initialize, rather than
    # announcing success before we know the recording can actually begin.
    state["ready"].wait(timeout=5.0)
    if state["error"]:
        speak(f"Sorry Sir, I could not start {kind} recording. {state['error']}")
    elif not state["ready"].is_set():
        state["stop"].set()
        speak(f"Sorry Sir, {kind} recording did not initialize in time.")
    else:
        speak(f"{kind.title()} recording started, Sir.")


def stop_video_recording(kind=None):
    """Stop one recording type, or all active recordings when kind is None."""
    kinds = (kind,) if kind in ("camera", "screen") else ("camera", "screen")
    active = []
    with _RECORDING_LOCK:
        for item in kinds:
            state = _RECORDING_SESSIONS.get(item)
            if state is not None and state["thread"].is_alive():
                state["stop"].set()
                active.append((item, state))

    if not active:
        speak("There is no active recording to stop, Sir.")
        return

    for item, state in active:
        state["thread"].join(timeout=8.0)
        if state["thread"].is_alive():
            speak(f"{item.title()} recording is still closing. Please try again in a moment, Sir.")
        elif os.path.isfile(state["path"]):
            print(f"{item.title()} recording file:", state["path"])

    speak("Recording stopped. The video has been saved in the Recordings folder, Sir.")


def pause_video_recording(kind=None):
    kinds = (kind,) if kind in ("camera", "screen") else ("camera", "screen")
    changed = []
    with _RECORDING_LOCK:
        for item in kinds:
            state = _RECORDING_SESSIONS.get(item)
            if state is not None and state["thread"].is_alive() and state["resume"].is_set():
                state["resume"].clear()
                changed.append(item)
    if changed:
        speak(f"{', '.join(changed).title()} recording paused, Sir.")
    else:
        speak("There is no active recording to pause, Sir.")


def resume_video_recording(kind=None):
    kinds = (kind,) if kind in ("camera", "screen") else ("camera", "screen")
    changed = []
    with _RECORDING_LOCK:
        for item in kinds:
            state = _RECORDING_SESSIONS.get(item)
            if state is not None and state["thread"].is_alive() and not state["resume"].is_set():
                state["resume"].set()
                changed.append(item)
    if changed:
        speak(f"{', '.join(changed).title()} recording resumed, Sir.")
    else:
        speak("There is no paused recording to resume, Sir.")


def open_recordings_folder():
    os.makedirs(_RECORDINGS_ROOT, exist_ok=True)
    try:
        os.startfile(_RECORDINGS_ROOT)
        speak("Opening your recordings folder, Sir.")
    except Exception as exc:
        print("Open recordings folder error:", exc)
        speak("Sorry Sir, I could not open the recordings folder.")


# ============================================================
# CAMERA PHOTO CAPTURE
# ============================================================

def take_photo():
    try:
        import cv2

        photos_folder = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "photos"
        )

        os.makedirs(
            photos_folder,
            exist_ok=True
        )

        filename = (
            "photo_"
            + datetime.datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )
            + ".jpg"
        )

        filepath = os.path.join(
            photos_folder,
            filename
        )

        speak("Taking a photo, Sir.")

        camera = cv2.VideoCapture(
            0,
            cv2.CAP_DSHOW
        )

        if not camera.isOpened():
            camera.release()
            speak(
                "Sorry Sir, I could not access the camera."
            )
            return

        frame = None

        # Give the camera a moment to initialize and adjust exposure.
        for _ in range(10):
            success, current_frame = camera.read()
            if success:
                frame = current_frame
            time.sleep(0.05)

        camera.release()
        cv2.destroyAllWindows()

        if frame is None:
            speak(
                "Sorry Sir, I could not capture the photo."
            )
            return

        saved = cv2.imwrite(
            filepath,
            frame
        )

        if saved:
            print("Photo saved at:", filepath)
            speak(
                f"Photo captured successfully as {filename}, Sir."
            )
            os.startfile(filepath)
        else:
            speak(
                "Sorry Sir, I could not save the photo."
            )

    except ImportError:
        print("Photo Error: OpenCV is not installed.")
        speak(
            "Sir, OpenCV is not installed. Please install it first."
        )

    except Exception as e:
        print("Photo Error:", e)
        speak(
            "Sorry Sir, I could not take the photo."
        )


# ============================================================
# CHECK REMINDERS AND TIMER
# ============================================================

def check_scheduled_events():
    global reminders, active_timer_end

    now = datetime.datetime.now()

    # Notify each reminder once, but keep it pending and visible on the HUD
    # until the user says "reminder done" or cancels reminders.
    due_reminders = [
        reminder
        for reminder in list(reminders)
        if reminder["time"] <= now and not reminder.get("notified", False)
    ]

    for reminder in due_reminders:
        reminder["notified"] = True
        speak(
            f"Sir, reminder: {reminder['text']}. Say reminder done when completed."
        )

    if (
        active_timer_end is not None
        and time.monotonic() >= active_timer_end
    ):
        active_timer_end = None
        speak("Sir, your timer is finished.")


# ============================================================
# TIME-AWARE GREETINGS
# ============================================================

def get_time_period(now=None):
    """Return the current greeting period using the computer's local time.

    Morning:   05:00-11:59
    Afternoon: 12:00-16:59
    Evening:   17:00-20:59
    Night:     21:00-04:59
    """
    now = now or datetime.datetime.now()
    hour = now.hour

    if 5 <= hour < 12:
        return "morning"
    if 12 <= hour < 17:
        return "afternoon"
    if 17 <= hour < 21:
        return "evening"
    return "night"


def time_aware_greeting_response(user_greeting, now=None):
    """Return a greeting that gently corrects a time-of-day mismatch."""
    requested = str(user_greeting).lower().strip()
    requested = re.sub(r"^good\s+", "", requested)
    requested = "night" if requested == "goodnight" else requested

    if requested not in {"morning", "afternoon", "evening", "night"}:
        return None

    actual = get_time_period(now)
    greeting_text = {
        "morning": "Good morning",
        "afternoon": "Good afternoon",
        "evening": "Good evening",
        "night": "Good night",
    }

    if requested == actual:
        if actual == "morning":
            return "Good morning, Sir. I hope you have a productive day."
        if actual == "afternoon":
            return "Good afternoon, Sir. How may I assist you?"
        if actual == "evening":
            return "Good evening, Sir. I am ready to assist you."
        return "Good night, Sir. I hope you have a restful night."

    if actual == "night":
        return (
            f"It's nighttime now, Sir, not {requested}. "
            "Good night. I hope you have a restful night."
        )

    return (
        f"It's {actual} now, Sir, not {requested}. "
        f"{greeting_text[actual]}! How may I assist you?"
    )


# ============================================================
# STARTUP
# ============================================================

def startup():
    """Start JARVIS quietly; automatic pitch estimation runs during normal speech."""
    print("JARVIS system online.")
    print("Automatic voice salutation: ALWAYS ON (no enable/disable command needed).")

    calibrate_microphone()

    # Do not interrupt startup with a spoken calibration prompt or a separate
    # three-second recording. The normal listen() loop estimates pitch from
    # each successfully recognized utterance and updates the salutation then.
    print("Automatic voice pitch detection is ready; it will learn from normal commands.")

    speak("Good day, JARVIS system is now online.")
    time.sleep(1)


# ============================================================
# VOICE PITCH ANALYSIS (APPROXIMATE, NOT GENDER VERIFICATION)
# ============================================================
def analyze_voice_pitch(duration=4.0):
    """Estimate fundamental voice pitch from a short mic sample.

    This reports a coarse pitch range only. Vocal pitch overlaps across people
    and cannot reliably determine a person's gender or identity.
    Uses SpeechRecognition's existing microphone dependency and a small
    autocorrelation estimator; no additional package is required.
    """
    import math
    from array import array

    try:
        speak(
            "Voice pitch analysis starting. Please speak naturally for four seconds. "
            "This estimates pitch only and cannot verify gender."
        )
        print("Voice pitch analysis: recording for", duration, "seconds...")
        with sr.Microphone() as source:
            audio = recognizer.record(source, duration=duration)

        raw = audio.get_raw_data(convert_rate=16000, convert_width=2)
        samples = array("h")
        samples.frombytes(raw)
        if sys.byteorder != "little":
            samples.byteswap()

        sample_rate = 16000
        frame_length = 640  # 40 ms
        frame_step = 1600   # sample every 100 ms
        min_lag = 46        # about 348 Hz
        max_lag = 320       # 50 Hz
        pitches = []

        for start in range(0, max(0, len(samples) - frame_length + 1), frame_step):
            raw_frame = samples[start:start + frame_length]
            if len(raw_frame) < frame_length:
                continue

            mean_value = sum(raw_frame) / frame_length
            frame = [float(value) - mean_value for value in raw_frame]
            frame_energy = sum(value * value for value in frame) / frame_length
            rms = math.sqrt(frame_energy)
            # Ignore silence and very quiet frames (common near pauses).
            if rms < 180:
                continue

            # Prefix energies speed up normalization of the autocorrelation.
            energy_prefix = [0.0]
            running_energy = 0.0
            for value in frame:
                running_energy += value * value
                energy_prefix.append(running_energy)

            best_lag = None
            best_corr = -1.0
            frame_end = frame_length
            correlations = []
            for lag in range(min_lag, min(max_lag, frame_length - 2) + 1):
                overlap = frame_end - lag
                left_energy = energy_prefix[overlap]
                right_energy = energy_prefix[frame_end] - energy_prefix[lag]
                denom = math.sqrt(left_energy * right_energy) if left_energy > 0 and right_energy > 0 else 0
                if denom <= 0:
                    correlations.append(-1.0)
                    continue
                numerator = sum(frame[i] * frame[i + lag] for i in range(overlap))
                correlations.append(numerator / denom)

            # Prefer the first strong local peak to avoid selecting a multiple
            # of the vocal period (which can falsely report half the real pitch).
            for idx in range(1, len(correlations) - 1):
                corr = correlations[idx]
                if corr >= 0.28 and corr >= correlations[idx - 1] and corr >= correlations[idx + 1]:
                    best_lag, best_corr = min_lag + idx, corr
                    break
            if best_lag is None and correlations:
                best_idx = max(range(len(correlations)), key=lambda idx: correlations[idx])
                if correlations[best_idx] >= 0.28:
                    best_lag, best_corr = min_lag + best_idx, correlations[best_idx]

            if best_lag is not None and best_corr >= 0.28:
                # Parabolic interpolation around the autocorrelation peak gives
                # a slightly more stable estimate than an integer lag alone.
                lag_refined = float(best_lag)
                if min_lag < best_lag < max_lag:
                    def normalized_corr(lag):
                        overlap = frame_end - lag
                        left_energy = energy_prefix[overlap]
                        right_energy = energy_prefix[frame_end] - energy_prefix[lag]
                        den = math.sqrt(left_energy * right_energy) if left_energy > 0 and right_energy > 0 else 0
                        if den <= 0:
                            return -1.0
                        return sum(frame[i] * frame[i + lag] for i in range(overlap)) / den
                    left_corr = normalized_corr(best_lag - 1)
                    center_corr = best_corr
                    right_corr = normalized_corr(best_lag + 1)
                    denom = left_corr - 2 * center_corr + right_corr
                    if abs(denom) > 1e-8:
                        shift = 0.5 * (left_corr - right_corr) / denom
                        if -1.0 <= shift <= 1.0:
                            lag_refined += shift

                pitch_hz = sample_rate / lag_refined
                if 50 <= pitch_hz <= 350:
                    pitches.append(pitch_hz)

        if len(pitches) < 4:
            speak("I could not detect a stable voice pitch. Please try again in a quieter place and speak continuously.")
            print("Voice pitch analysis failed: too few voiced frames.")
            return None

        pitches.sort()
        mid = len(pitches) // 2
        if len(pitches) % 2:
            median_pitch = pitches[mid]
        else:
            median_pitch = (pitches[mid - 1] + pitches[mid]) / 2.0

        if median_pitch < 145:
            result = "lower pitch range, which is more commonly observed in adult masculine voices"
        elif median_pitch > 185:
            result = "higher pitch range, which is more commonly observed in adult feminine voices"
        else:
            result = "an overlapping pitch range that cannot be categorized confidently"

        _update_voice_honorific_from_pitch(median_pitch)
        print(
            f"VOICE PITCH ESTIMATE: median F0={median_pitch:.1f} Hz; "
            f"usable frames={len(pitches)}; category={result}"
        )
        salutation_note = f" My current automatic salutation is {_CURRENT_HONORIFIC}; automatic mode is always enabled."
        speak(
            f"The estimated median voice pitch is {round(median_pitch)} hertz. "
            f"This is in the {result}. Pitch alone cannot reliably identify gender, "
            "so please treat this as an approximate voice-range estimate. " + salutation_note
        )
        return {"median_pitch_hz": round(median_pitch, 1), "range_estimate": result, "frames": len(pitches)}

    except Exception as exc:
        print("Voice Pitch Analysis Error:", exc)
        speak("Sorry, I could not analyze the voice pitch. Please check the microphone and try again.")
        return None


# ============================================================
# MAIN JARVIS LOOP
# ============================================================

def search_using_icon(search_text):

    try:
        import cv2
        import numpy as np

        template_path = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "search_icon_template.png"
        )

        if not os.path.exists(template_path):
            speak("Sir, the search icon image is missing.")
            return

        screenshot = np.array(
            pyautogui.screenshot()
        )

        screen = cv2.cvtColor(
            screenshot,
            cv2.COLOR_RGB2GRAY
        )

        template = cv2.imread(
            template_path,
            cv2.IMREAD_GRAYSCALE
        )

        if template is None:
            speak("Sir, I could not load the search icon.")
            return

        result = cv2.matchTemplate(
            screen,
            template,
            cv2.TM_CCOEFF_NORMED
        )

        _, confidence, _, location = cv2.minMaxLoc(
            result
        )

        print(
            f"Search icon confidence: {confidence:.2f}"
        )

        if confidence < 0.60:
            speak(
                "Sir, I could not find the search icon."
            )
            return

        h, w = template.shape

        x = location[0] + (w // 2)
        y = location[1] + (h // 2)

        print(
            f"Search icon found at: ({x}, {y})"
        )

        pyautogui.click(x, y)

        time.sleep(0.5)

        pyautogui.write(
            search_text,
            interval=0.03
        )

        pyautogui.press("enter")

        speak(
            f"Searching for {search_text}, Sir."
        )

    except Exception as e:

        print(
            "Search Icon Error:",
            e
        )

        speak(
            "Sorry Sir, I could not perform the search."
        )


# ============================================================
# UNIVERSAL SEARCH USING WINDOWS UI AUTOMATION
# ============================================================

def search_whatsapp(search_text, window, process_name=""):

    """
    Search WhatsApp without using the browser address bar.

    Tries WhatsApp's accessible Search control first. If UI Automation
    cannot expose it, falls back to WhatsApp keyboard shortcuts.
    """

    search_text = search_text.strip()

    if not search_text:
        return False

    # ----------------------------------------------------
    # FIRST: USE WHATSAPP'S ACCESSIBLE SEARCH CONTROL
    # ----------------------------------------------------

    try:
        controls = window.descendants()

        search_button = None
        button_candidates = []

        for control in controls:
            try:
                control_type = (
                    control.element_info.control_type or ""
                ).lower()

                if control_type != "button":
                    continue

                name = (
                    control.element_info.name or ""
                ).strip().lower()

                automation_id = (
                    control.element_info.automation_id or ""
                ).strip().lower()

                if name in (
                    "search",
                    "search chats",
                    "search chat",
                    "search messages",
                    "search messages and media",
                ):
                    score = 20
                elif "search" in name and "tab" not in name:
                    score = 10
                elif "search" in automation_id and "tab" not in automation_id:
                    score = 9
                else:
                    continue

                button_candidates.append((score, control))

            except Exception:
                continue

        if button_candidates:
            button_candidates.sort(
                key=lambda item: item[0],
                reverse=True
            )

            _, search_button = button_candidates[0]

            print(
                "WhatsApp search button:",
                search_button.element_info.name
            )

            try:
                search_button.click_input()
            except Exception:
                search_button.click()

            time.sleep(0.7)

        # Look for WhatsApp's search Edit after opening Search.
        edit_candidates = []

        for control in window.descendants():
            try:
                if (
                    control.element_info.control_type or ""
                ).lower() != "edit":
                    continue

                name = (
                    control.element_info.name or ""
                ).strip().lower()

                automation_id = (
                    control.element_info.automation_id or ""
                ).strip().lower()

                if any(
                    blocked in name
                    for blocked in (
                        "address and search bar",
                        "search the web",
                        "address bar",
                        "omnibox",
                    )
                ):
                    continue

                score = 0

                for word in ("search", "find", "query"):
                    if word in name:
                        score += 8
                    if word in automation_id:
                        score += 5

                if score:
                    edit_candidates.append((score, control))

            except Exception:
                continue

        if edit_candidates:
            edit_candidates.sort(
                key=lambda item: item[0],
                reverse=True
            )

            _, search_edit = edit_candidates[0]

            print(
                "WhatsApp search field:",
                search_edit.element_info.name
            )

            try:
                search_edit.set_focus()
            except Exception:
                pass

            try:
                search_edit.set_edit_text(search_text)
            except Exception:
                search_edit.type_keys("^a", set_foreground=True)
                search_edit.type_keys(
                    search_text,
                    with_spaces=True,
                    set_foreground=True
                )

            time.sleep(0.2)
            try:
                search_edit.type_keys("{ENTER}", set_foreground=True)
            except Exception:
                pyautogui.press("enter")

            speak(
                f"Searching WhatsApp for {search_text}, Sir."
            )
            return True

    except Exception as e:
        print("WhatsApp UI Search Error:", e)

    # ----------------------------------------------------
    # SECOND: KEYBOARD SHORTCUT FALLBACKS
    # ----------------------------------------------------

    try:
        # WhatsApp for Windows documents Ctrl+Alt+/ for Search.
        if process_name == "whatsapp.exe":
            pyautogui.hotkey("ctrl", "alt", "/")
        else:
            # WhatsApp Web documents Ctrl+Alt+Shift+F for Search chat.
            # Try the global Search shortcut first; some web builds also
            # recognize it even though it is not listed as a Web shortcut.
            pyautogui.hotkey("ctrl", "alt", "/")
            time.sleep(0.5)

            # If the search field is not exposed yet, try Web Search Chat.
            found_edit = False
            try:
                for control in window.descendants():
                    if (
                        control.element_info.control_type or ""
                    ).lower() != "edit":
                        continue

                    name = (
                        control.element_info.name or ""
                    ).strip().lower()

                    if any(
                        blocked in name
                        for blocked in (
                            "address and search bar",
                            "search the web",
                            "address bar",
                            "omnibox",
                        )
                    ):
                        continue

                    if "search" in name or "find" in name:
                        found_edit = True
                        break
            except Exception:
                pass

            if not found_edit and process_name != "whatsapp.exe":
                pyautogui.hotkey("ctrl", "alt", "shift", "f")

        time.sleep(0.7)
        pyautogui.write(search_text, interval=0.03)
        pyautogui.press("enter")

        speak(
            f"Searching WhatsApp for {search_text}, Sir."
        )
        return True

    except Exception as e:
        print("WhatsApp Search Shortcut Error:", e)
        return False


def search_active_application(search_text):

    """
    Search inside the currently active application.

    Browser windows are handled with browser/site-aware fallbacks because
    Chrome/Edge expose their own address/search bar as a native Edit control,
    which is not the same thing as a webpage's search box.

    Native Windows applications are searched with UI Automation (UIA).
    """

    try:

        from pywinauto import Desktop

        search_text = search_text.strip()

        if not search_text:
            speak(
                "Sir, please tell me what you want to search."
            )
            return

        desktop = Desktop(backend="uia")

        # ----------------------------------------------------
        # GET ACTIVE WINDOW
        # ----------------------------------------------------

        import ctypes

        hwnd = ctypes.windll.user32.GetForegroundWindow()

        if not hwnd:
            raise RuntimeError("Could not detect the active application.")

        window = desktop.window(handle=hwnd)

        title = (window.window_text() or "").strip()
        title_lower = title.lower()

        try:
            process_name = psutil.Process(window.process_id()).name().lower()
        except Exception:
            process_name = ""

        print("Active Window:", title)
        print("Process:", process_name)

        # ----------------------------------------------------
        # BROWSER DETECTION
        # ----------------------------------------------------

        browsers = (
            "chrome.exe",
            "msedge.exe",
            "brave.exe",
            "firefox.exe",
        )

        is_browser = (
            process_name in browsers
            or "google chrome" in title_lower
            or "microsoft edge" in title_lower
            or "brave" in title_lower
            or "mozilla firefox" in title_lower
        )

        # ----------------------------------------------------
        # SITE-AWARE BROWSER SEARCH
        # ----------------------------------------------------

        if is_browser:

            search_url = None

            if "youtube" in title_lower:
                search_url = (
                    "https://www.youtube.com/results?search_query="
                    + quote(search_text)
                )

            elif "whatsapp" in title_lower:
                if search_whatsapp(search_text, window, process_name):
                    return

                speak(
                    "Sorry Sir, I could not search WhatsApp."
                )
                return

            elif "linkedin" in title_lower:
                search_url = (
                    "https://www.linkedin.com/search/results/all/?keywords="
                    + quote(search_text)
                )

            elif "github" in title_lower:
                search_url = (
                    "https://github.com/search?q="
                    + quote(search_text)
                )

            elif "wikipedia" in title_lower:
                search_url = (
                    "https://en.wikipedia.org/wiki/Special:Search?search="
                    + quote(search_text)
                )

            # Google/new-tab and ordinary browser pages are different:
            # never treat the browser's omnibox as the application's
            # webpage search field.
            elif (
                "google" in title_lower
                or "chrome://newtab" in title_lower
            ):
                search_url = (
                    "https://www.google.com/search?q="
                    + quote(search_text)
                )

            if search_url:

                try:
                    # Navigate in the currently active browser window.
                    pyautogui.hotkey("ctrl", "l")
                    time.sleep(0.15)
                    pyautogui.write(search_url, interval=0.005)
                    pyautogui.press("enter")
                    time.sleep(0.5)

                    speak(
                        f"Searching for {search_text}, Sir."
                    )
                    return

                except Exception as e:
                    print("Browser Search Navigation Error:", e)

            # For an unknown website, do NOT use the browser address bar
            # as a fake search field.
            speak(
                "Sir, I could not safely identify this website's search field."
            )
            return

        # ----------------------------------------------------
        # NATIVE WINDOWS APPLICATION SEARCH USING UIA
        # ----------------------------------------------------

        controls = window.descendants()
        search_edit = None
        search_button = None

        # ----------------------------------------------------
        # FIND SEARCH INPUT
        # ----------------------------------------------------

        edit_candidates = []

        blocked_edit_words = (
            "address and search bar",
            "search the web",
            "address bar",
            "omnibox",
        )

        search_words = (
            "search",
            "find",
            "query",
            "filter",
        )

        for control in controls:

            try:

                if control.element_info.control_type != "Edit":
                    continue

                name = (
                    control.element_info.name
                    or ""
                ).strip().lower()

                automation_id = (
                    control.element_info.automation_id
                    or ""
                ).strip().lower()

                class_name = (
                    control.element_info.class_name
                    or ""
                ).strip().lower()

                if any(word in name for word in blocked_edit_words):
                    continue

                score = 0

                for word in search_words:
                    if word in name:
                        score += 7
                    if word in automation_id:
                        score += 5
                    if word in class_name:
                        score += 2

                try:
                    rect = control.rectangle()
                    width = rect.width()
                    height = rect.height()

                    if width > 150:
                        score += 2

                    if height and width > height * 3:
                        score += 2

                except Exception:
                    pass

                # Do not select a random Edit control unless it has
                # at least one search-related signal.
                if score > 0:
                    edit_candidates.append(
                        (score, control)
                    )

            except Exception:
                continue

        if edit_candidates:

            edit_candidates.sort(
                key=lambda item: item[0],
                reverse=True
            )

            best_score, search_edit = edit_candidates[0]

            print(
                "Search field found:",
                search_edit.element_info.name,
                "score:",
                best_score
            )

        # ----------------------------------------------------
        # NO SEARCH FIELD
        # ----------------------------------------------------

        if search_edit is None:

            speak(
                "Sir, I could not find a searchable field in the current application."
            )
            return

        # ----------------------------------------------------
        # FOCUS + ENTER SEARCH TEXT
        # ----------------------------------------------------

        try:
            search_edit.set_focus()
        except Exception as e:
            print("Search Focus Error:", e)

        try:
            search_edit.set_edit_text(search_text)
        except Exception:
            try:
                search_edit.type_keys(
                    "^a",
                    set_foreground=True
                )
                search_edit.type_keys(
                    search_text,
                    with_spaces=True,
                    set_foreground=True
                )
            except Exception as e:
                print("Search Text Error:", e)
                speak(
                    "Sir, I found the search field but could not enter the text."
                )
                return

        time.sleep(0.3)

        # ----------------------------------------------------
        # FIND A REAL SEARCH BUTTON
        # ----------------------------------------------------

        button_candidates = []

        blocked_button_words = (
            "tab search",
            "search tabs",
        )

        for control in controls:

            try:

                if control.element_info.control_type != "Button":
                    continue

                name = (
                    control.element_info.name
                    or ""
                ).strip().lower()

                automation_id = (
                    control.element_info.automation_id
                    or ""
                ).strip().lower()

                if any(word in name for word in blocked_button_words):
                    continue

                score = 0

                if "search" in name:
                    score += 8

                if "find" in name:
                    score += 6

                if "search" in automation_id:
                    score += 6

                if "find" in automation_id:
                    score += 4

                if score > 0:
                    button_candidates.append(
                        (score, control)
                    )

            except Exception:
                continue

        if button_candidates:

            button_candidates.sort(
                key=lambda item: item[0],
                reverse=True
            )

            button_score, search_button = button_candidates[0]

            print(
                "Search button found:",
                search_button.element_info.name,
                "score:",
                button_score
            )

            # Only click the button for a native application.
            try:
                search_button.click()
                speak(
                    f"Searching for {search_text}, Sir."
                )
                return
            except Exception as e:
                print("Search button click error:", e)

        # ----------------------------------------------------
        # FALLBACK: ENTER
        # ----------------------------------------------------

        try:
            search_edit.type_keys(
                "{ENTER}",
                set_foreground=True
            )

            speak(
                f"Searching for {search_text}, Sir."
            )

        except Exception as e:

            print(
                "Search Enter Error:",
                e
            )

            speak(
                "Sir, I found the search field but could not start the search."
            )

    except Exception as e:

        print(
            "Universal Search Error:",
            e
        )

        # If pywinauto is unavailable, retain useful search support for
        # Chrome/Edge without adding another dependency.
        if "pywinauto" in str(e).lower():
            try:
                search_text = str(search_text or "").strip()
                if not search_text:
                    speak("Sir, please tell me what you want to search.")
                    return

                browser = _find_open_browser_window()
                title = browser[1].lower() if browser else ""

                if "youtube" in title:
                    search_url = (
                        "https://www.youtube.com/results?search_query="
                        + quote(search_text)
                    )
                elif "linkedin" in title:
                    search_url = (
                        "https://www.linkedin.com/search/results/all/?keywords="
                        + quote(search_text)
                    )
                elif "github" in title:
                    search_url = "https://github.com/search?q=" + quote(search_text)
                else:
                    search_url = "https://www.google.com/search?q=" + quote(search_text)

                _open_url_in_available_browser(search_url)
                speak(f"Searching for {search_text}, Sir.")
                return
            except Exception as fallback_error:
                print("Universal Search Fallback Error:", fallback_error)

        speak(
            "Sorry Sir, I could not search in the current application."
        )


# ============================================================
# FAST, BROWSER-INDEPENDENT YOUTUBE VIDEO PLAYBACK
# Uses yt-dlp to identify a result, then opens it in an existing
# Chrome/Edge window without Selenium or remote-debugging ports.
# ============================================================

def _find_open_browser_window():
    """Return (window_handle, title, process_name) for an open Chrome/Edge window."""
    import win32gui
    import win32process

    browser_processes = {"chrome.exe", "msedge.exe"}
    foreground = win32gui.GetForegroundWindow()
    candidates = []

    def inspect_window(hwnd, _):
        try:
            if not win32gui.IsWindowVisible(hwnd):
                return True

            title = (win32gui.GetWindowText(hwnd) or "").strip()
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            process_name = psutil.Process(pid).name().lower()
            if process_name in browser_processes:
                candidates.append((hwnd, title, process_name))
        except (psutil.NoSuchProcess, psutil.AccessDenied, OSError):
            pass
        except Exception as exc:
            print("Browser window detection error:", exc)
        return True

    win32gui.EnumWindows(inspect_window, None)

    # Prefer the browser which was actually in the foreground when the
    # command arrived; otherwise use the first visible browser in Z-order.
    for candidate in candidates:
        if candidate[0] == foreground:
            return candidate

    return candidates[0] if candidates else None


def _open_url_in_available_browser(url):
    """Navigate in an open Chrome/Edge window; otherwise use the default browser."""
    try:
        browser = _find_open_browser_window()
        if browser:
            import win32gui
            import win32con

            hwnd, title, process_name = browser
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            time.sleep(0.15)
            pyautogui.hotkey("ctrl", "l")
            pyautogui.write(url, interval=0.001)
            pyautogui.press("enter")
            print(f"Navigated {process_name} to: {url}")
            return process_name
    except Exception as exc:
        print("Open-in-browser navigation fallback:", exc)

    # If no existing browser window could be controlled, open with the
    # Windows default browser. This does not require Selenium/debugging ports.
    webbrowser.open(url, new=2)
    return "default browser"


def play_named_video_on_youtube(video_name):
    """Find a YouTube video and open it in a NEW browser tab."""

    import urllib.parse
    import webbrowser

    video_name = str(video_name or "").strip().strip(" .,!?:;\"'")

    if not video_name:
        speak("Please tell me the video name, Sir.")
        return

    video_url = None
    video_title = video_name

    # YouTube search URL as a fallback
    search_query = urllib.parse.quote_plus(video_name)
    search_url = (
        f"https://www.youtube.com/results?search_query={search_query}"
    )

    # Find the first matching YouTube video without downloading it
    try:
        import yt_dlp

        options = {
            "quiet": True,
            "no_warnings": True,
            "extract_flat": True,
            "skip_download": True,
            "noplaylist": True,
            "socket_timeout": 5,
            "retries": 0,
            "extractor_retries": 0,
        }

        with yt_dlp.YoutubeDL(options) as ydl:
            result = ydl.extract_info(
                f"ytsearch1:{video_name}",
                download=False,
            )

        entries = [
            item
            for item in (result.get("entries") or [])
            if item and item.get("id")
        ]

        if entries:
            first = entries[0]
            video_title = (first.get("title") or video_name).strip()

            video_url = first.get("webpage_url")

            if not video_url:
                video_url = (
                    "https://www.youtube.com/watch?v="
                    + str(first["id"])
                )

    except Exception as exc:
        print(
            "YouTube direct lookup unavailable; "
            "opening search results:",
            exc,
        )

    # Open the selected video in a NEW TAB
    if video_url:
        try:
            webbrowser.open_new_tab(video_url)
            print(f"Selected YouTube video: {video_title}")
            speak(f"Playing {video_title} on YouTube, Sir.")
            return

        except Exception as exc:
            print("YouTube playback navigation error:", exc)

    # Fallback: open search results in a NEW TAB
    try:
        webbrowser.open_new_tab(search_url)
        speak(f"I opened YouTube search results for {video_name}, Sir.")

    except Exception as exc:
        print("YouTube Video Selection Error:", exc)
        speak("Sorry Sir, I could not open YouTube search results.")


# ============================================================
# VOICE TYPING FEATURE
# ============================================================

def _type_text_in_background(_unused=None):
    """Consume queued dictation in the background while JARVIS listens."""
    while not _typing_stop_event.is_set():
        try:
            text = _typing_queue.get(timeout=0.1)
        except queue.Empty:
            continue

        try:
            # Queue items can be plain text or an instruction such as deleting
            # the previous word. Handling both here preserves typing order.
            if isinstance(text, tuple) and text and text[0] == "remove_last_word":
                _remove_last_typed_word()
                if len(text) > 1 and hasattr(text[1], "set"):
                    text[1].set()
                continue

            if isinstance(text, tuple) and text and text[0] == "replace_document":
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("backspace")
                replacement_text = str(text[1] if len(text) > 1 else "")
                for character in replacement_text:
                    if _typing_stop_event.is_set():
                        break
                    if character in "\r\n":
                        pyautogui.press("enter")
                    elif character == "\t":
                        pyautogui.press("tab")
                    else:
                        pyautogui.write(character, interval=0)
                    time.sleep(0.005)
                continue

            for character in str(text):
                if _typing_stop_event.is_set():
                    break
                if character in "\r\n":
                    pyautogui.press("enter")
                elif character == "\t":
                    pyautogui.press("tab")
                else:
                    pyautogui.write(character, interval=0)
                time.sleep(0.015)
        except Exception as exc:
            print("Voice Typing Error:", exc)
        finally:
            _typing_queue.task_done()


def _start_typing_worker():
    global _typing_thread
    if _typing_thread is None or not _typing_thread.is_alive():
        _typing_thread = threading.Thread(
            target=_type_text_in_background,
            daemon=True,
            name="JarvisContinuousTyping"
        )
        _typing_thread.start()


def _queue_voice_text(text):
    # Keep a space between separate speech-recognition chunks so that words
    # from consecutive utterances do not run together in the text field.
    text = str(text or "").strip()
    if text:
        if not text[-1].isspace():
            text += " "
        _typing_queue.put(text)


def _queue_dictation_with_controls(text):
    """Queue dictation text and embedded delete-word commands in order."""
    text = str(text or "")
    control_pattern = re.compile(
        r"\b(?:remove\s+(?:the\s+)?last\s+word|"
        r"delete\s+(?:the\s+)?last\s+word|"
        r"remove\s+previous\s+word|delete\s+previous\s+word|"
        r"remove\s+typed\s+word|remove\s+word|delete\s+word|"
        r"back\s*space)\b",
        flags=re.IGNORECASE,
    )
    matches = list(control_pattern.finditer(text))
    if not matches:
        return False

    cursor = 0
    for match in matches:
        prefix = text[cursor:match.start()]
        if prefix:
            _typing_queue.put(prefix)
        _typing_queue.put(("remove_last_word",))
        cursor = match.end()

    suffix = text[cursor:]
    if suffix:
        _typing_queue.put(suffix)
    return True



def handle_note_dictation_command(command, normalized_body, has_wake_word=False):
    """Handle a note-control command or treat ordinary speech as note dictation."""
    global _active_note_text
    if not _note_dictation_active:
        return False

    body = str(normalized_body or "").strip().lower()
    ai_playing = is_ai_speaking()
    ai_stop_phrases = {
        "stop", "stop speaking", "stop talking", "stop explanation",
        "stop explaining", "pause explanation", "cancel explanation",
        "stop ai", "stop ai answer", "stop ai response", "stop ai topic",
        "be quiet", "interrupt"
    }
    if ai_playing and body in ai_stop_phrases:
        return False

    stop_phrases = {
        "save notes", "save note", "stop dictation", "stop note dictation",
        "finish notes", "finish dictation", "stop voice notes", "stop meeting notes",
        "end meeting notes", "save meeting notes", "finish note dictation",
        "stop typing", "cancel typing", "stop voice typing"
    }
    if body in stop_phrases or body == "stop":
        if ai_playing:
            stop_ai_speaking()
        stop_note_dictation()
        return True

    # Do not accidentally dictate JARVIS's own AI answer while it is speaking.
    if ai_playing and not has_wake_word:
        print("Ignoring speech picked up during JARVIS AI playback.")
        return True

    if body in {"new line", "insert new line", "start new line"}:
        _active_note_text = _active_note_text.rstrip() + "\n"
        _typing_queue.put("\n")
        return True
    if body in {"new paragraph", "next paragraph", "insert paragraph"}:
        _active_note_text = _active_note_text.rstrip() + "\n\n"
        _typing_queue.put("\n\n")
        return True

    punctuation = {
        "comma": ", ", "period": ". ", "full stop": ". ",
        "question mark": "? ", "exclamation mark": "! ",
        "colon": ": ", "semicolon": "; ", "open bracket": "(",
        "close bracket": ")", "dash": " - "
    }
    if body in punctuation:
        token = punctuation[body]
        _active_note_text = _active_note_text.rstrip() + token
        _typing_queue.put(token)
        return True

    if body in {
        "delete last sentence", "remove last sentence", "erase last sentence",
        "delete previous sentence", "remove previous sentence"
    }:
        try:
            # Let all pending dictation finish before calculating the exact suffix
            # to remove. Do not use Ctrl+A or rebuild the document: that caused
            # Notepad to clear and retype the entire note.
            _typing_queue.join()
            original_text = _active_note_text
            updated_text = _remove_last_sentence_from_note_text(original_text)
            delete_count = max(0, len(original_text) - len(updated_text))

            if delete_count:
                # The caret is normally at the end of the note. Move it to the
                # real document end, select only the sentence suffix, and delete
                # that selection in-place. The note title/header remains intact.
                pyautogui.hotkey("ctrl", "end")
                pyautogui.keyDown("shift")
                try:
                    pyautogui.press("left", presses=delete_count, interval=0)
                finally:
                    pyautogui.keyUp("shift")
                pyautogui.press("backspace")

            _active_note_text = updated_text
        except Exception as exc:
            print("Delete Last Sentence Error:", exc)
            speak("Sorry, I could not delete the last sentence.")
        return True

    if body in {
        "back", "backspace", "back space", "delete word", "delete the word",
        "remove word", "remove the word", "remove last word", "delete last word",
        "remove typed word", "remove the last word", "delete the last word",
        "remove previous word", "delete previous word", "erase last word", "undo last word"
    }:
        _active_note_text = re.sub(r"\s*\S+\s*$", " ", _active_note_text.rstrip())
        _typing_queue.put(("remove_last_word",))
        return True

    # While this dedicated mode is active, ordinary utterances are note content.
    # To run a different JARVIS command, say the wake word ("Jarvis, set a timer...").
    if not has_wake_word:
        _record_note_dictation_text(command)
        return True
    return False


def start_voice_typing(text=""):
    """Enable continuous dictation; optionally queue the first phrase."""
    global _typing_mode_active

    _typing_mode_active = True
    _typing_stop_event.clear()
    # Remove any stale phrases left from a previous typing session.
    try:
        while True:
            _typing_queue.get_nowait()
            _typing_queue.task_done()
    except queue.Empty:
        pass

    _start_typing_worker()
    _queue_voice_text(text)
    speak("Continuous typing is on. Say stop typing when you are finished.")


def _remove_last_typed_word():
    """Remove the previous word from the focused text field."""
    try:
        pyautogui.hotkey("ctrl", "shift", "left")
        pyautogui.press("backspace")
        return True
    except Exception as exc:
        print("Remove Last Word Error:", exc)
        return False


def _send_or_post_message():
    """Click an accessible Send/Post/Submit button, otherwise press Enter."""
    try:
        from pywinauto import Desktop
        window = Desktop(backend="uia").get_active()
        for button in window.descendants(control_type="Button"):
            try:
                label = (button.window_text() or "").strip().lower()
                if label in {"send", "post", "submit", "send message", "publish"}:
                    button.click_input()
                    print("Clicked action button:", label)
                    return label
            except Exception:
                continue
    except Exception as exc:
        print("Send/Post button lookup unavailable; using Enter:", exc)

    pyautogui.press("enter")
    return "enter"



# ============================================================
# CLOSE APPLICATION WINDOW (used by close-app voice commands)
# ============================================================

def close_process(process_name):
    target_name = os.path.basename(process_name).lower()
    matched_windows = []

    try:
        import win32gui
        import win32con
        import win32process

        def find_matching_windows(hwnd, _):
            if not win32gui.IsWindowVisible(hwnd):
                return True
            try:
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                current_name = psutil.Process(pid).name().lower()
                if current_name == target_name:
                    matched_windows.append(hwnd)
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                pass
            except Exception as error:
                print("Window check error:", error)
            return True

        win32gui.EnumWindows(find_matching_windows, None)
        if not matched_windows:
            speak(f"Sir, I could not find an open window for {process_name}.")
            return False

        for hwnd in matched_windows:
            try:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception as error:
                print("Window close error:", error)

        speak(f"Closing {target_name.replace('.exe', '')}, Sir.")
        return True
    except Exception as error:
        print("Close Process Error:", error)
        speak("Sorry Sir, I could not close that application.")
        return False


def main():
    global _typing_mode_active, engine

    # Initialize COM for this JARVIS worker thread
    pythoncom.CoInitialize()

    try:
        # Initialize SAPI5 in the SAME thread where JARVIS will speak
        initialize_voice()
        startup()
        proactive.start()
        last_unknown_response_time = 0

        while True:
            # Speak queued proactive messages only from this existing worker/COM thread.
            _speak_pending_proactive_message()
            was_ai_speaking = is_ai_speaking()

            # Listen in short chunks only while the AI voice is active so an
            # interruption is handled quickly. Other command flows are unchanged.
            command = listen(ai_interrupt_mode=was_ai_speaking)
            check_ai_speech_finished()
            check_scheduled_events()

            if not command:
                continue

            proactive.mark_user_activity()
            raw_command = command.lower().strip()

            # Remove wake word for command comparison.
            command_body = re.sub(
                r"^(?:hey\s+)?jarvis\b[\s,:-]*",
                "",
                raw_command,
                count=1
            ).strip()

            normalized_body = re.sub(
                r"[^a-z0-9]+",
                " ",
                command_body
            ).strip()

            has_wake_word = bool(re.match(r"^(?:hey\s+)?jarvis\b", raw_command))

            # ============================================================
            # TIME-AWARE GREETINGS
            # Correct greetings that do not match the computer's local time.
            # For example, at 3 PM, "good morning" receives an afternoon reply.
            # ============================================================
            greeting_text = re.sub(r"^hey\s+", "", normalized_body).strip()
            greeting_text = re.sub(r"\s+(?:jarvis|sir|mam|maam)$", "", greeting_text).strip()
            greeting_aliases = {
                "good morning": "morning", "morning": "morning",
                "good afternoon": "afternoon", "afternoon": "afternoon",
                "good evening": "evening", "evening": "evening",
                "good night": "night", "goodnight": "night",
            }
            requested_greeting = greeting_aliases.get(greeting_text)
            if requested_greeting:
                response = time_aware_greeting_response(requested_greeting)
                if response:
                    speak(response)
                continue

            # ============================================================
            # AUTOMATIC PROACTIVE INTELLIGENCE
            # Remarks run automatically every ~10 minutes; no enable/disable
            # command is required. The legacy phrases receive helpful replies.
            # ============================================================
            if normalized_body in {
                "enable proactive mode", "enable proactive", "turn on proactive mode",
                "start proactive mode",
            }:
                speak("Proactive intelligence already runs automatically, Boss. I'll speak about every ten minutes.")
                continue

            if normalized_body in {
                "disable proactive mode", "disable proactive", "turn off proactive mode",
                "stop proactive mode",
            }:
                speak("Proactive remarks run automatically, Boss. Say be quiet to pause them for thirty minutes.")
                continue

            if normalized_body == "resume proactive mode":
                proactive.resume()
                continue

            if normalized_body in {
                "test proactive remark", "test proactive mode", "test proactive intelligence",
            }:
                if not proactive.test_remark():
                    print("[Proactive Intelligence] Test remark could not be queued right now.")
                continue

            if normalized_body in {"be quiet", "quiet mode", "be quiet for 30 minutes"}:
                proactive.be_quiet(30)
                _clear_proactive_speech_queue()
                if was_ai_speaking or is_ai_speaking():
                    stop_ai_speaking()
                continue

            if handle_note_dictation_command(command, normalized_body, has_wake_word):
                continue

            # Stop only the current AI explanation. These phrases work with or
            # without the wake word; a plain "stop" is treated as an AI-stop
            # command only while an AI answer is actually playing.
            stop_phrases = {
                "stop speaking",
                "stop talking",
                "stop explanation",
                "stop explaining",
                "pause explanation",
                "cancel explanation",
                "stop ai",
                "stop ai answer",
                "stop ai response",
                "stop ai topic",
                "stop reading",
                "stop read aloud",
                "be quiet",
                "interrupt",
            }

            should_stop_ai = (
                normalized_body in stop_phrases
                or (normalized_body == "stop" and was_ai_speaking)
            )

            if should_stop_ai:
                if was_ai_speaking or is_ai_speaking():
                    stop_ai_speaking()
                    print("AI explanation interrupted.")
                    if normalized_body in {"stop reading", "stop read aloud"}:
                        speak("Reading stopped, Sir.")
                    else:
                        speak("Okay Sir, I stopped the AI explanation.")
                else:
                    speak("No AI explanation is playing, Sir.")
                continue

            # While AI is speaking, require the wake word for other commands.
            # This helps prevent JARVIS from reacting to its own spoken answer.
            if was_ai_speaking and not has_wake_word:
                print("Ignoring speech without wake word during AI explanation.")
                continue

            # A recognised JARVIS command interrupts the current explanation.
            if was_ai_speaking and has_wake_word:
                stop_ai_speaking()
                command = command_body


   
            
            # ----------------------------------------------------
            # JARVIS ACKNOWLEDGEMENT
            # ----------------------------------------------------

            if command == "jarvis":

                speak("Yes Sir, I am listening.")
                continue


            if command == "hey jarvis":

                speak("Yes Sir, how may I assist you?")
                continue


            wake_match = re.match(r"^(?:hey\s+)?jarvis[\s,:-]+(.+)$", command, flags=re.IGNORECASE)
            if wake_match:
                command = wake_match.group(1).strip()

                # Do not add a spoken acknowledgement before operations
                # where latency matters, such as searching or playing video.
                if not command.startswith(("play ", "search ", "youtube search ")):
                    speak("Yes Sir.")

            
            # ============================================================
            # ALWAYS-ON VOICE-BASED SALUTATION
            # Legacy phrases cannot enable, disable, or manually override it.
            # ============================================================
            salutation_control_phrases = {
                "call me mam", "call me ma'am", "call me ma’am",
                "address me as mam", "address me as ma'am", "address me as ma’am",
                "use mam", "use ma'am", "use ma’am", "switch to mam", "i am not sir",
                "call me sir", "address me as sir", "use sir", "switch to sir",
                "i am not mam", "i am not ma’am",
                "enable automatic salutation", "switch to automatic salutation",
                "detect my voice automatically", "automatic voice salutation",
                "use automatic salutation", "enable voice salutation detection",
                "disable automatic salutation", "turn off automatic salutation",
                "disable voice salutation detection", "stop automatic salutation",
                "turn off voice salutation", "disable automatic voice salutation"
            }
            if normalized_body in salutation_control_phrases:
                _save_voice_address_settings()
                speak(
                    "Automatic voice salutation is always enabled. I will estimate voice pitch "
                    "from normal speech, so there is no enable or disable command."
                )
                continue

            if normalized_body in {
                "what will you call me", "what do you call me", "which salutation are you using",
                "what is my salutation", "check salutation"
            }:
                speak(f"I am currently addressing you as {_CURRENT_HONORIFIC}. Automatic voice salutation is always enabled.")
                continue

            # ============================================================
            # VOICE PITCH ANALYSIS COMMANDS
            # ============================================================
            voice_pitch_commands = {
                "analyze voice", "analyse voice", "analyze voice pitch", "analyse voice pitch",
                "check voice frequency", "check my voice frequency", "voice frequency",
                "voice pitch analysis", "analyze my voice", "analyse my voice",
                "identify voice", "identify this voice", "detect voice type",
                "recognize male female voice", "recognise male female voice",
                "recognize male or female voice", "recognise male or female voice",
                "detect male or female voice", "is this a male or female voice",
                "male or female voice", "voice gender detection"
            }
            pitch_command_text = normalized_body or command.lower().strip()
            is_voice_pitch_command = (
                pitch_command_text in voice_pitch_commands
                or pitch_command_text.startswith((
                    "analyze voice", "analyse voice", "check voice frequency",
                    "recognize male", "recognise female", "detect male",
                    "recognize voice", "recognise voice", "identify voice",
                    "voice frequency", "voice pitch", "voice gender",
                    "male or female voice", "is this a male or female voice"
                ))
            )
            if is_voice_pitch_command:
                analyze_voice_pitch()
                continue

            # ============================================================
            # VOICE TYPING COMMAND HANDLER
            # ============================================================

            # Stop continuous dictation.
            if command in ("stop typing", "cancel typing", "stop voice typing"):
                if _note_dictation_active:
                    stop_note_dictation()
                    continue
                was_active = _typing_mode_active or (
                    _typing_thread is not None and _typing_thread.is_alive()
                )
                _typing_stop_event.set()
                _typing_mode_active = False
                try:
                    while True:
                        _typing_queue.get_nowait()
                        _typing_queue.task_done()
                except queue.Empty:
                    pass
                if was_active:
                    speak("Typing stopped.")
                else:
                    speak("There is no active typing mode.")
                continue

            # Remove the last word from the focused field.
            normalized_typing_command = re.sub(
                r"[^a-z0-9]+", " ", command.lower()
            ).strip()
            if normalized_typing_command in (
                "back", "backspace", "back space", "delete word", "delete the word",
                "remove word", "remove the word", "remove last word",
                "delete last word", "remove typed word", "remove the last word",
                "delete the last word", "remove previous word", "delete previous word",
                "erase last word", "undo last word"
            ):
                if _typing_mode_active:
                    # Put the action after any text already waiting to be typed.
                    _typing_stop_event.clear()
                    _start_typing_worker()
                    completed = threading.Event()
                    _typing_queue.put(("remove_last_word", completed))
                    completed.wait(timeout=2.0)
                    speak("Last word removed.")
                elif _remove_last_typed_word():
                    speak("Last word removed.")
                else:
                    speak("Sorry Sir, I could not remove the last word.")
                continue

            # Send/post using an accessible action button when possible,
            # otherwise use Enter. This ends continuous dictation.
            if command in (
                "send", "send message", "post", "publish", "submit",
                "send it", "post it", "press enter", "hit enter", "enter key"
            ):
                _typing_mode_active = False
                try:
                    action_used = _send_or_post_message()
                    if action_used == "enter":
                        speak("Enter pressed.")
                    else:
                        speak(f"{action_used.title()} action selected.")
                except Exception as exc:
                    print("Send/Post Error:", exc)
                    speak("Sorry Sir, I could not send it.")
                continue

            # New line keeps continuous dictation enabled.
            if command in ("new line", "insert new line", "start new line"):
                if _typing_mode_active:
                    _typing_queue.put("\n")
                else:
                    pyautogui.press("enter")
                speak("New line inserted.")
                continue

            # Say only "type" to start dictation mode, or "type <words>"
            # to type the first phrase and continue listening for more text.
            if command in ("type", "start typing", "begin typing", "dictation mode"):
                start_voice_typing("")
                continue

            type_match = re.match(
                r"^(?:type(?: in (?:the )?search bar)?|start typing)\s+(.+)$",
                command,
                flags=re.IGNORECASE
            )
            if type_match:
                start_voice_typing(type_match.group(1))
                continue

            # While dictation is active, type ordinary speech, but allow
            # recognizable JARVIS actions to continue to the existing handlers.
            if _typing_mode_active:
                action_starts = (
                    "open ", "close ", "play ", "pause ", "resume ",
                    "stop ", "search ", "google ", "youtube ",
                    "increase ", "decrease ", "set ", "take ",
                    "capture ", "switch ", "minimize", "maximize",
                    "restore ", "show desktop", "system ", "check ",
                    "lock ", "restart ", "shutdown ", "shut down ",
                    "weather ", "time", "date", "battery", "volume",
                    "brightness", "airplane mode", "screenshot",
                    "scan ", "read clipboard", "read screen", "read this screen",
                    "read selected text", "read highlighted text", "read document",
                    "read this document", "read text field", "read text on screen",
                    "read visible text", "read aloud", "copy to clipboard",
                    "go to sleep", "exit jarvis", "quit jarvis",
                    "what time", "what is", "who are", "how are",
                    "hello", "hi", "hey", "good morning", "good afternoon",
                    "good evening", "good night", "thank you", "thanks",
                    "i am bored", "i am happy", "i am sad", "i am tired",
                    "you are funny", "you are awesome", "tell me", "explain ",
                    "add task", "create task", "make task", "new task",
                    "list tasks", "show tasks", "pending tasks", "my tasks",
                    "complete task", "finish task", "mark task", "done task",
                    "delete task", "remove task", "show notes", "list notes",
                    "search notes", "find notes", "summarize notes", "summarise notes",
                    "extract action items", "ask notes", "ask my notes",
                    "analyze voice", "analyse voice", "check voice frequency", "voice frequency",
                    "identify voice", "detect voice type", "recognize male female voice",
                    "recognise male female voice", "voice gender detection",
                    "call me mam", "call me sir", "address me as", "use mam", "use sir",
                    "enable automatic salutation", "switch to automatic salutation",
                    "detect my voice automatically", "automatic voice salutation",
                    "what will you call me", "what do you call me", "check salutation",
                    "show overdue tasks", "list overdue tasks", "overdue tasks",
                    "create my daily work report", "create daily work report", "prepare daily work report", "daily work report",
                    "create my weekly work report", "create weekly work report", "prepare weekly work report", "weekly work report",
                    "create agenda for", "prepare agenda for", "make agenda for", "create meeting agenda for", "prepare meeting agenda for",
                    "prepare follow-up list", "prepare follow up list", "create follow-up list", "create follow up list", "make follow-up list", "show follow-up list",
                    "search decisions about", "find decisions about", "what did we decide about"
                )
                if not command.startswith(action_starts):
                    if _queue_dictation_with_controls(command):
                        print("Voice dictation queued with a delete-word command:", command)
                    else:
                        _queue_voice_text(command)
                        print("Voice dictation queued:", command)
                    continue


            elif command.endswith(" jarvis"):

                command = command.replace(
                    " jarvis",
                    "",
                    1
                ).strip()
            
            if command == "go to sleep":

                speak(
                    "Goodbye, Sir. Shutting down all systems."
                )

                # The GUI listens for this Qt signal and closes the HUD.
                # Calling the callback (rather than self.close here) keeps
                # jarvis.py independent from the GUI implementation.
                callback = globals().get("exit_callback")
                if callable(callback):
                    callback()

                break

            if command in (
                "shutdown jarvis",
                "shut down jarvis",
                "stop jarvis",
                "exit jarvis",
                "quit jarvis"
            ):

                speak(
                    "Shutting down JARVIS. Goodbye, Sir."
                )

                break
            # -----------------------------------------
            # YOUR EXISTING COMMAND CODE
            # -----------------------------------------

            # keep everything that is currently
            # inside your while loop here

            # ----------------------------------------------------
            # GREETINGS
            # ----------------------------------------------------

            if (
                command == "hello"
                or command == "hi"
                or command == "hey jarvis"
                or command == "hello jarvis"
                or command == "hey"
            ):

                speak(
                    "Good day, Sir. How may I assist you?"
                )

                    # ----------------------------------------------------
            # CUSTOM RESPONSES
            # ----------------------------------------------------

            elif (
                "how are you" in command
                or "how are you doing" in command
            ):

                speak(
                    "I am functioning perfectly, Sir. "
                    "Thank you for asking."
                )

            elif (
                "who are you" in command
                or "what are you" in command
            ):

                speak(
                    "I am JARVIS, your personal voice assistant."
                )

            elif (
                "what can you do" in command
                or "what can you do for me" in command
            ):

                speak(
                    "I can play YouTube songs, take screenshots, "
                    "search Google, control system volume, "
                    "and answer questions using artificial intelligence."
                )

            elif "good morning" in command:

                speak(
                    "Good morning, Sir. "
                    "I hope you have a productive day."
                )

            elif "good afternoon" in command:

                speak(
                    "Good afternoon, Sir. How may I assist you?"
                )

            elif "good evening" in command:

                speak(
                    "Good evening, Sir. I am ready to assist you."
                )

            elif (
                "thank you" in command
                or "thanks jarvis" in command
            ):

                speak(
                    "You are welcome, Sir."
                )

            elif (
                "are you there" in command
                or "jarvis are you there" in command
            ):

                speak(
                    "Yes Sir. I am always listening."
                )

            elif "i love u" in command:

                speak(
                    "That is very kind of you, Sir."
                )
            
            elif "love u" in command:

                speak(
                    "That is very kind of you, Sir."
                )
            elif "love you" in command:

                speak(
                    "That is very kind of you, Sir."
                )

                        # ----------------------------------------------------
            # FRIENDLY CONVERSATION
            # ----------------------------------------------------

            elif (
                "how was your day" in command
                or "how is your day" in command
            ):

                speak(
                    "My day is going well, Sir. "
                    "It is always a pleasure to assist you."
                )


            elif (
                "i am bored" in command
                or "im bored" in command
            ):

                speak(
                    "Then let us do something interesting, Sir. "
                    "I can play music, search the web, or chat with you."
                )


            elif (
                "i am happy" in command
                or "im happy" in command
            ):

                speak(
                    "That is good to hear, Sir. "
                    "I am glad you are feeling happy."
                )


            elif (
                "i am sad" in command
                or "im sad" in command
            ):

                speak(
                    "I am here with you, Sir. "
                    "Things can get better. "
                    "Would you like to talk?"
                )


            elif (
                "you are funny" in command
                or "you are so funny" in command
            ):

                speak(
                    "Thank you, Sir. "
                    "I will consider that a successful system test."
                )


            elif (
                "you are awesome" in command
                or "you are great" in command
                or "you are nice" in command
                or "you are smart" in command
                
            ):

                speak(
                    "Thank you, Sir. "
                    "I appreciate that."
                )


            elif (
                "i am tired" in command
                or "im tired" in command
            ):

                speak(
                    "You should get some rest, Sir. "
                    "Even advanced systems need downtime."
                )


            elif (
                "good night" in command
                or "goodnight" in command
            ):

                speak(
                    "Good night, Sir. "
                    "Have a peaceful night and rest well."
                )


            elif (
                "thanks buddy" in command
                or "well done buddy" in command
                or "good job buddy" in command
            ):
            
                speak(
                "enjoy yourself, Sir. "
                )

            elif (
                "see you later" in command
                or "talk to you later" in command
            ):

                speak(
                    "Certainly, Sir. "
                    "I will be here when you return."
                )


            elif (
                "do you like me" in command
                or "do you like me jarvis" in command
            ):

                speak(
                    "Of course, Sir. "
                    "You are an important part of this system."
                )


            elif (
                "Jarvis, are you okay" in command
                or "are you okay" in command
            ):

                speak(
                    "Always operational, Sir. I was just wondering when you'd give me a challenging task!"
                )

            elif (
                "Jarvis, who is the boss" in command
                or "i am the boss" in command
            ):

                speak(
                    "You are the boss, Sir. I just manage the intelligence department."
                )

            elif (
                "Jarvis, are you smarter than me?" in command
                or "are you smart" in command
            ):

                speak(
                    "At calculations, perhaps, Sir. At deciding what to eat, I still require human supervision."
                )
            
            elif (
                "Jarvis, motivate me." in command
                or "Give me motivation" in command
            ):

                speak(
                    "Sir, even the most advanced AI started with a first line of code. Now stop procrastinating and build something remarkable."
                )


            # ----------------------------------------------------
            # MUTE / UNMUTE
            # ----------------------------------------------------

            elif (
                command == "mute"
                or "mute volume" in command
                or "mute the volume" in command
                or "mute sound" in command
            ):

                speak(
                    "Muting the system volume, Sir."
                )

                try:

                    pyautogui.press("volumemute")

                except Exception as e:

                    print("Mute Error:", e)

                    speak(
                        "Sorry Sir, I could not control the system volume."
                    )

            elif (
                command == "unmute"
                or "unmute volume" in command
                or "unmute the volume" in command
                or "unmute sound" in command
            ):

                speak(
                    "Restoring the system volume, Sir."
                )

                try:

                    pyautogui.press("volumemute")

                except Exception as e:

                    print("Unmute Error:", e)

                    speak(
                        "Sorry Sir, I could not control the system volume."
                    )

            # ----------------------------------------------------
            # TIME
            # ----------------------------------------------------

            elif (
                    command == "time"
                    or command == "what time is it"
                    or command == "what is the time"
                    or command == "current time"
                    or command == "tell me the time"
                ):

                current_time = datetime.datetime.now().strftime(
                    "%I:%M %p"
                )

                speak(
                    f"Sir, the current time is {current_time}."
                )

            # ----------------------------------------------------
            # DATE
            # ----------------------------------------------------

            elif "date" in command:

                current_date = datetime.datetime.now().strftime(
                    "%A, %B %d, %Y"
                )

                speak(
                    f"Today is {current_date}, Sir."
                )

            # ----------------------------------------------------
            # YOUTUBE
            # ----------------------------------------------------

            elif "open youtube" in command:

                open_website(
                    "YouTube",
                    "https://www.youtube.com"
                )

           
            elif command.startswith("close tab "):
                tab_name = command[len("close tab "):].strip()
                close_browser_tab(tab_name)

            elif command == "close youtube":
                close_browser_tab("youtube")


            elif (
                command.startswith("search youtube ")
                or command.startswith("search on youtube ")
                or command.startswith("youtube search ")
                ):

                search_query = command

                search_query = search_query.replace(
                    "search youtube ",
                    "",
                    1
                )
                
                search_query = search_query.replace(
                    "search on youtube ",
                    "",
                    1
                )

                search_query = search_query.replace(
                    "youtube search ",
                    "",
                    1
                )

                search_query = search_query.strip()

                if search_query:

                    speak(
                        f"Searching YouTube for {search_query}, Sir."
                    )

                    try:

                        youtube_url = (
                            "https://www.youtube.com/results?search_query="
                            + quote(search_query)
                        )

                        webbrowser.open(
                            youtube_url
                        )

                    except Exception as e:

                        print(
                            "YouTube Search Error:",
                            e
                        )

                        speak(
                            "Sorry Sir, I could not search YouTube."
                        )

                else:

                    speak(
                        "Sir, please tell me what you want to search on YouTube."
                    )

            
            elif (
                command.startswith("play ")
                and command not in (
                    "play previous video",
                    "play next video",
                    "play current video",
                    "play video",
                    "play music",
                    "play song",
                )
                and not any(
                    phrase in command
                    for phrase in (
                        "song", "songs", "music", "random", "shuffle",
                        "surprise me", "playlist", "on youtube",
                    )
                )
            ):
                video_name = command[len("play "):].strip()
                if video_name.endswith(" video"):
                    video_name = video_name[:-len(" video")].strip()
                play_named_video_on_youtube(video_name)

           
            # ----------------------------------------------------
            # YOUTUBE SONG PLAY - NAMED OR LANGUAGE-SPECIFIC RANDOM SONG
            # Voice examples:
            #   "play hindi songs"
            #   "play marathi songs"
            #   "english songs"
            #   "surprise me with a song"
            # ----------------------------------------------------
            elif (
                "play song" in command
                or "play music" in command
                or "play on youtube" in command
                or "random song" in command
                or "play hindi songs" in command
                or "play hindi song" in command
                or "play marathi songs" in command
                or "play marathi song" in command
                or "play random music" in command
                or "shuffle songs" in command
                or "shuffle music" in command
                or "play something random" in command
                or "surprise me with a song" in command
                or "surprise me with music" in command
                or "play hindi songs" in command
                or command.strip() == "hindi songs"
                or "play marathi songs" in command
                or command.strip() == "marathi songs"
                or "play english songs" in command
                or command.strip() == "english songs"
                or "play english music" in command
            ):

                surprise_request = (
                    "surprise me with a song" in command
                    or "surprise me with music" in command
                )

                language_song_request = any(
                    phrase in command
                    for phrase in (
                        "play hindi songs", "hindi songs",
                        "play marathi songs", "marathi songs",
                        "play english songs", "english songs",
                        "play english music",
                    )
                )

                random_request = (
                    any(
                        phrase in command
                        for phrase in (
                            "random song", "random songs",
                            "random hindi", "hindi random",
                            "random music", "shuffle songs",
                            "shuffle music", "play something random",
                            "surprise me with a song",
                            "surprise me with music",
                        )
                    )
                    or language_song_request
                )

                hindi_categories = [
                    "popular Hindi songs",
                    "latest Bollywood Hindi songs",
                    "Hindi romantic hit songs",
                    "Hindi sad songs",
                    "Hindi party songs",
                    "Hindi 90s hit songs",
                    "Hindi old classic songs",
                    "trending Hindi songs",
                    "Hindi devotional songs",
                    "Hindi lo-fi songs",
                ]

                marathi_categories = [
                    "popular Marathi songs",
                    "latest Marathi hit songs",
                    "Marathi romantic songs",
                    "Marathi sad songs",
                    "Marathi party songs",
                    "Marathi 90s hit songs",
                    "old classic Marathi songs",
                    "trending Marathi songs",
                    "Marathi devotional songs",
                    "Marathi lavani songs",
                ]

                english_categories = [
                    "popular English songs",
                    "latest English hit songs",
                    "English pop hits",
                    "English romantic songs",
                    "English sad songs",
                    "English party songs",
                    "classic English rock songs",
                    "trending English songs",
                    "English R and B hits",
                    "English chill songs",
                ]

                if random_request:
                    if surprise_request:
                        # Surprise mode can choose Hindi, Marathi, or English.
                        all_categories = (
                            hindi_categories
                            + marathi_categories
                            + english_categories
                        )
                        song = random.choice(all_categories)
                        speak("Surprising you with a random song, Sir.")
                    elif "marathi" in command:
                        song = random.choice(marathi_categories)
                        speak("Choosing a random Marathi song for you, Sir.")
                    elif "english" in command:
                        song = random.choice(english_categories)
                        speak("Choosing a random English song for you, Sir.")
                    else:
                        # Keep generic random-song commands Hindi by default.
                        song = random.choice(hindi_categories)
                        speak("Choosing a random Hindi song for you, Sir.")
                    search_count = 10
                else:
                    song = command
                    for phrase in (
                        "play song",
                        "play music",
                        "play on youtube",
                    ):
                        position = song.find(phrase)
                        if position != -1:
                            song = song[position + len(phrase):].strip()
                            break

                    song = song.strip(" .,!?:;\"'")
                    search_count = 1

                if not song:
                    speak("Sir, please tell me the name of the song.")
                else:
                    try:
                        import yt_dlp

                        if not random_request:
                            speak(f"Finding {song} on YouTube, Sir.")

                        options = {
                            "quiet": True,
                            "no_warnings": True,
                            "extract_flat": "in_playlist",
                            "skip_download": True,
                        }

                        with yt_dlp.YoutubeDL(options) as ydl:
                            result = ydl.extract_info(
                                f"ytsearch{search_count}:{song}",
                                download=False
                            )

                        entries = [
                            item for item in (result.get("entries") or [])
                            if item and item.get("id")
                        ]
                        video = (
                            random.choice(entries)
                            if random_request and entries
                            else (entries[0] if entries else None)
                        )

                        if video:
                            video_id = video["id"]
                            video_title = video.get("title", song)
                            youtube_url = (
                                "https://www.youtube.com/watch?v="
                                + quote(video_id)
                            )
                            webbrowser.open(youtube_url, new=2)
                            speak(f"Playing {video_title} on YouTube, Sir.")
                        else:
                            speak(
                                f"Sorry Sir, I could not find a song for {song} on YouTube."
                            )

                    except Exception as e:
                        print("YouTube Direct Play Error:", e)
                        speak("Sorry Sir, I could not play that song directly.")


            # ----------------------------------------------------
            # YOUTUBE VIDEO PLAY
            # ----------------------------------------------------

            elif "video on youtube" in command:

                video = command.replace(
                    "video on youtube",
                    "",
                    1
                ).strip()

                if video:

                    speak(
                        f"Searching YouTube for {video}, Sir."
                    )

                    try:
                        youtube_url = (
                            "https://www.youtube.com/results?search_query="
                            + quote(video)
                        )
                        webbrowser.open(youtube_url)

                    except Exception as e:
                        print("YouTube Video Error:", e)
                        speak(
                            "Sorry Sir, I could not open YouTube search results."
                        )

                else:

                    speak(
                        "Sir, please tell me the name of the video."
                    )

            # LINKEDIN
            # ----------------------------------------------------
            elif "open linkedin" in command:

                open_website(
                    "LinkedIn",
                    "https://www.linkedin.com"
                )
            elif "close linkedin" in command:

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("LinkedIn tab closed, Sir.")


            # ----------------------------------------------------
            # CHATGPT
            # ----------------------------------------------------

            elif (
                "open chat gpt" in command
                or "open chatgpt" in command
                or "open charge gpt" in command
            ):

                open_website(
                    "ChatGPT",
                    "https://chatgpt.com"
                )

            elif (
                "close chat gpt" in command
                or "close chatgpt" in command
            ):

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("ChatGPT tab closed, Sir.")

            # ----------------------------------------------------
            # INSTAGRAM
            # ----------------------------------------------------

            elif "open instagram" in command:

                open_website(
                    "Instagram",
                    "https://www.instagram.com"
                )

            elif "close instagram" in command:

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("Instagram tab closed, Sir.") 


            # ----------------------------------------------------
            # WATSAPP
            # ----------------------------------------------------

            elif "open whatsapp" in command:

                open_website(
                    "WhatsApp",
                    "https://web.whatsapp.com"
                )

            elif "close whatsapp" in command:

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("WhatsApp tab closed, Sir.") 

            # ----------------------------------------------------
            # SPOTIFY
            # ----------------------------------------------------

            elif "open spotify" in command:

                open_website(
                    "Spotify",
                    "https://open.spotify.com"
                )

            elif "close spotify" in command:

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("Spotify tab closed, Sir.")


            # ----------------------------------------------------
            # GOOGLE
            # ----------------------------------------------------

            elif "open google" in command:

                open_website(
                    "Google",
                    "https://www.google.com"
                )
            elif "close google" in command:

                pyautogui.hotkey("ctrl", "w")
                time.sleep(0.5)
                speak("Google tab closed, Sir.")


            # ----------------------------------------------------
            # GOOGLE SEARCH
            # ----------------------------------------------------

            elif (
                "search google for" in command
                or "google search" in command
            ):

                search_query = command

                search_query = search_query.replace(
                    "search google for", ""
                )

                search_query = search_query.replace(
                    "google search", ""
                )

                search_query = search_query.strip()

                if search_query:

                    speak(
                        jarvis_reply(
                            f"Searching Google for {search_query}"
                        )
                    )

                    search_url = (
                        "https://www.google.com/search?q="
                        + search_query.replace(" ", "+")
                    )

                    webbrowser.open(search_url)

                else:

                    speak(
                        "Sir, please tell me what you want to search."
                    )

            # ----------------------------------------------------
            # NOTEPAD
            # ----------------------------------------------------

            elif "open notepad" in command:

                speak(
                    jarvis_reply(
                        "Opening Notepad"
                    )
                )

                subprocess.Popen("notepad.exe")

            elif "close notepad" in command:
                close_process("notepad.exe")

            

            # ----------------------------------------------------
            # CALCULATOR
            # ----------------------------------------------------

            elif "open calculator" in command:

                speak(
                    jarvis_reply(
                        "Opening Calculator"
                    )
                )

                subprocess.Popen("calc.exe")

            elif "close calculator" in command:

                close_process(
                    "CalculatorApp.exe"
                )

            # ----------------------------------------------------
            # PAINT
            # ----------------------------------------------------

            elif "open paint" in command:

                speak(
                    jarvis_reply(
                        "Opening Paint"
                    )
                )

                subprocess.Popen("mspaint.exe")

            elif "close paint" in command:

                close_process("mspaint.exe")

            # ----------------------------------------------------
            # FILE EXPLORER
            # ----------------------------------------------------

            elif (
                "open file explorer" in command
                or "open explorer" in command
                 or "open file" in command
            ):

                speak(
                    jarvis_reply(
                        "Opening File Explorer"
                    )
                )

                subprocess.Popen("explorer.exe")
            elif "close file explorer" in command:

                close_process("explorer.exe")
            
            # ----------------------------------------------------
            # VS CODE
            # ----------------------------------------------------

            elif (
                "open code" in command
                or "open vs code" in command
                or "open visual studio code" in command
            ):

                speak(
                    jarvis_reply(
                        "Opening Visual Studio Code"
                    )
                )

                try:

                    # First try the PATH command
                    subprocess.Popen(
                        ["code"]
                    )

                except Exception:

                    # Try common installation locations
                    possible_paths = [

                        os.path.expandvars(
                            r"%LOCALAPPDATA%\Programs\Microsoft VS Code\Code.exe"
                        ),

                        os.path.expandvars(
                            r"%PROGRAMFILES%\Microsoft VS Code\Code.exe"
                        ),

                        os.path.expandvars(
                            r"%PROGRAMFILES(X86)%\Microsoft VS Code\Code.exe"
                        )

                    ]

                    opened = False

                    for path in possible_paths:

                        if os.path.exists(path):

                            subprocess.Popen(
                                [path]
                            )

                            opened = True
                            break

                    if not opened:

                        speak(
                            "Sir, I could not locate Visual Studio Code."
                        )

            elif (
                "close code" in command
                or "close vs code" in command
            ):

                close_process("Code.exe")

        
            # ----------------------------------------------------
            # SCREENSHOT
            # ----------------------------------------------------

            elif (
                "take screenshot" in command
                or "take a screenshot" in command
                or "screenshot" in command
            ):

                speak(
                    jarvis_reply(
                        "Taking a screenshot"
                    )
                )

                try:

                    screenshot = pyautogui.screenshot()

                    # Create screenshots folder beside jarvis.py
                    screenshot_folder = os.path.join(
                        os.path.dirname(os.path.abspath(__file__)),
                        "screenshots"
                    )

                    os.makedirs(
                        screenshot_folder,
                        exist_ok=True
                    )

                    filename = (
                        "screenshot_"
                        + datetime.datetime.now().strftime(
                            "%Y%m%d_%H%M%S"
                        )
                        + ".png"
                    )

                    filepath = os.path.join(
                        screenshot_folder,
                        filename
                    )

                    screenshot.save(filepath)

                    speak(
                        f"Screenshot saved in the screenshots folder as {filename}"
                    )

                    print(
                        f"Screenshot saved at: {filepath}"
                    )

                except Exception as e:

                    print("Screenshot Error:", e)

                    speak(
                        "Sorry Sir, I could not take the screenshot."
                    )
            

            # ====================================================
            # NEW FEATURES
            # ====================================================

            # ----------------------------------------------------
            # CAMERA / WEBCAM
            # ----------------------------------------------------

            elif (
                "open camera" in command
                or "open webcam" in command
                or (
                    ("start camera" in command or "start webcam" in command)
                    and "record" not in command
                )
            ):
                # A recording command must reach the in-process OpenCV recorder
                # below. Never launch the separate Windows Camera application
                # for phrases such as "start camera recording".
                open_webcam()


            elif (
                (
                    "close camera" in command
                    or "close webcam" in command
                    or "stop camera" in command
                    or "stop webcam" in command
                )
                and "record" not in command
            ):

                try:

                    closed = False

                    for process_name in [
                        "WindowsCamera.exe",
                        "CameraApp.exe"
                    ]:

                        result = subprocess.run(
                            [
                                "taskkill",
                                "/f",
                                "/im",
                                process_name
                            ],
                            capture_output=True,
                            text=True
                        )

                        if result.returncode == 0:
                            closed = True

                    if closed:

                        speak(
                            "Camera closed successfully, Sir."
                        )

                    else:

                        speak(
                            "Sir, the camera does not appear to be running."
                        )

                except Exception as e:

                    print("Camera Close Error:", e)

                    speak(
                        "Sorry Sir, I could not close the camera."
                    )
                        

            # VOLUME UP
                        # SET VOLUME TO PERCENTAGE
            elif (
                "set volume to" in command
                or "set volume at" in command
            ):

                match = re.search(
                    r"(\d{1,3})\s*(?:percent|%)?",
                    command
                )

                if match:

                    percent = int(
                        match.group(1)
                    )

                    if 0 <= percent <= 100:

                        set_system_volume(
                            percent
                        )

                    else:

                        speak(
                            "Sir, volume must be between 0 and 100 percent."
                        )

                else:

                    speak(
                        "Sir, please tell me the volume percentage."
                    )

            elif(
                "increase volume" in command
                or "volume up" in command
                or "turn up volume" in command
                or "increase the volume" in command
                ):
                    try:
                        pyautogui.press(
                        "volumeup",
                        presses=3,
                        interval=0.1
                        )
                        speak("Increasing the volume, Sir.")
                    except Exception as e:
                        print("Volume Error:", e)
                        speak("Sorry Sir, I could not increase the volume.")


            # VOLUME DOWN
            elif (
                "decrease volume" in command
                or "volume down" in command
                or "turn down volume" in command
                or "decrease the volume" in command
            ):
                try:
                    pyautogui.press(
                        "volumedown",
                        presses=3,
                        interval=0.1
                    )
                    speak("Decreasing the volume, Sir.")
                except Exception as e:
                    print("Volume Error:", e)
                    speak("Sorry Sir, I could not decrease the volume.")

            # ----------------------------------------------------
            # ACTIVE WINDOW CONTROL
            # ----------------------------------------------------

            elif (
                "minimize window" in command
                or "minimise window" in command
                or "minimize the window" in command
                or "minimise the window" in command
                or "minimize this window" in command
                or "minimise this window" in command
            ):
                minimize_window()


            elif (
                "maximize window" in command
                or "maximise window" in command
                or "maximize the window" in command
                or "maximise the window" in command
                or "maximize this window" in command
                or "maximise this window" in command
            ):
                maximize_window()


            elif (
                "restore window" in command
                or "restore the window" in command
                or "restore this window" in command
            ):
                restore_window()


            elif (
                "show desktop" in command
                or "show the desktop" in command
                or "go to desktop" in command
            ):
                show_desktop()
            # NETWORK DIAGNOSTICS
            elif (
                command == "network report"
                or "network report" in command
                or "network diagnostics" in command
                or "check network" in command
                or "network status" in command
                or "wifi report" in command
                or "wi-fi report" in command
            ):
                network_report()
                continue

            # ADVANCED SYSTEM DIAGNOSTICS
            elif (
                command == "system report"
                or "system report" in command
                or "system diagnostics" in command
                or "run diagnostics" in command
                or command == "diagnostics"
                or "check performance" in command
            ):
                system_report()
                continue

            # WINDOWS SECURITY MONITORING
            elif (
                command == "check security"
                or "check security" in command
                or "security status" in command
                or "check windows defender" in command
                or "defender status" in command
            ):
                check_security_status()
                continue

            # BATTERY + CPU/RAM
            elif (
                "check battery" in command
                or "battery status" in command
                or "system status" in command
                or "check system" in command
            ):

                check_system_status()

            # FILE SEARCH
            elif (
                command.startswith("search file ")
                or command.startswith("find file ")
            ):
                filename = command

                filename = filename.replace(
                    "search file ",
                    "",
                    1
                )

                filename = filename.replace(
                    "find file ",
                    "",
                    1
                )

                filename = filename.strip()

                if filename:
                    search_file(filename)
                else:
                    speak("Sir, please tell me the file name.")

                        # ----------------------------------------------------
            # POWER CONTROL
            # ----------------------------------------------------

            elif (
                "lock computer" in command
                or "lock pc" in command
                or "lock my computer" in command
            ):

                lock_pc()


            elif (
                "restart computer" in command
                or "restart pc" in command
                or "restart my computer" in command
            ):

                restart_pc()


            elif (
                "shut down computer" in command
                or "shut down pc" in command
                or "shutdown computer" in command
                or "shutdown pc" in command
            ):
                shutdown_pc()

            
                        # ----------------------------------------------------
            # BRIGHTNESS CONTROL
            # ----------------------------------------------------

            elif (
                "increase brightness" in command
                or "brightness up" in command
                or "turn up brightness" in command
            ):

                increase_brightness()


            elif (
                "decrease brightness" in command
                or "brightness down" in command
                or "turn down brightness" in command
            ):

                decrease_brightness()


            elif "set brightness" in command:

                try:
                    # Accept both spoken "50 percent" and dictated "50%" forms.
                    brightness_text = command.split("set brightness", 1)[1].strip()
                    brightness_text = re.sub(
                        r"\b(?:to|percent|percentage|per cent)\b",
                        " ",
                        brightness_text,
                        flags=re.IGNORECASE,
                    )
                    match = re.search(r"(?<!\d)(100|[1-9]?\d)(?!\d)", brightness_text)
                    if not match:
                        raise ValueError("A brightness value from 0 to 100 is required")

                    level = int(match.group(1))
                    set_brightness_level(level)

                except (ValueError, TypeError):
                    speak(
                        "Sir, please tell me a brightness percentage from zero to one hundred."
                    )
            
            

            # ----------------------------------------------------
            # REMINDER SYSTEM
            # ----------------------------------------------------

            elif (
                command.startswith("remind me")
                or command.startswith("set a reminder")
                or command.startswith("set reminder")
            ):

                add_reminder(command)


            elif (
                "cancel reminders" in command
                or "cancel all reminders" in command
            ):

                cancel_reminders()

            elif (
                command.startswith("reminder done")
                or command.startswith("mark reminder done")
                or command.startswith("complete reminder")
                or command.startswith("finish reminder")
                or command.startswith("dismiss reminder")
                or command.startswith("done reminder")
            ):

                complete_reminder(command)


            # ----------------------------------------------------
            # TIMER
            # ----------------------------------------------------

            elif (
                "set a timer" in command
                or "set timer" in command
                or command.startswith("timer for ")
            ):

                set_timer(command)


            elif (
                "cancel timer" in command
                or "stop timer" in command
            ):

                cancel_timer()


            # ----------------------------------------------------
            # STOPWATCH
            # ----------------------------------------------------

            elif "start stopwatch" in command:
                start_stopwatch()


            elif "stop stopwatch" in command or "pause stopwatch" in command:
                stop_stopwatch()


            elif "resume stopwatch" in command:
                start_stopwatch()


            elif (
                "read stopwatch" in command
                or "stopwatch status" in command
                or "check stopwatch" in command
                or "how long is the stopwatch" in command
            ):
                read_stopwatch()


            elif "reset stopwatch" in command:
                reset_stopwatch()


            # ----------------------------------------------------
            # CAMERA + SCREEN VIDEO RECORDING
            # Generic "start recording" aliases intentionally start the webcam.
            # Use the explicit screen phrase for screen capture.
            # ----------------------------------------------------

            elif command.strip().lower() in {
                "start screen recording", "begin screen recording",
                "record screen", "record my screen", "start recording screen"
            }:
                start_video_recording("screen")

            elif command.strip().lower() in {
                "start camera recording", "begin camera recording",
                "start webcam recording", "begin webcam recording",
                "start my recording", "start recording", "record video",
                "start video recording", "begin recording"
            }:
                start_video_recording("camera")

            elif command.strip().lower() in {
                "pause screen recording", "pause screen"
            }:
                pause_video_recording("screen")

            elif command.strip().lower() in {
                "pause camera recording", "pause webcam recording"
            }:
                pause_video_recording("camera")

            elif command.strip().lower() in {"pause recording", "pause my recording"}:
                pause_video_recording()

            elif command.strip().lower() in {
                "resume screen recording", "resume screen"
            }:
                resume_video_recording("screen")

            elif command.strip().lower() in {
                "resume camera recording", "resume webcam recording"
            }:
                resume_video_recording("camera")

            elif command.strip().lower() in {"resume recording", "resume my recording"}:
                resume_video_recording()

            elif command.strip().lower() in {
                "stop screen recording", "end screen recording"
            }:
                stop_video_recording("screen")

            elif command.strip().lower() in {
                "stop camera recording", "stop webcam recording",
                "stop my recording"
            }:
                stop_video_recording("camera")

            elif command.strip().lower() in {"stop recording", "end recording"}:
                stop_video_recording()

            elif command.strip().lower() in {
                "show my recordings", "open my recordings", "show recordings",
                "open recordings", "view recordings"
            }:
                open_recordings_folder()

            # ----------------------------------------------------
            # CAMERA PHOTO CAPTURE
            # ----------------------------------------------------

            elif (
                "take a photo" in command
                or "take photo" in command
                or "capture a photo" in command
                or "capture photo" in command
                or "take a picture" in command
                or "take picture" in command
            ):

                take_photo()


            # OPEN FOLDERS
            elif "open desktop" in command:
                open_folder("desktop")

            elif "open documents" in command:
                open_folder("documents")

            elif "open downloads" in command:
                open_folder("downloads")

            elif "open pictures" in command:
                open_folder("pictures")

            elif "open music folder" in command:
                open_folder("music")

            elif "open videos" in command:
                open_folder("videos")


            # ----------------------------------------------------
            # LOCAL NOTES + MANAGEMENT TASKS
            # ----------------------------------------------------
            elif (
                command.startswith("start note dictation")
                or command.startswith("start meeting notes")
                or command.startswith("take meeting notes")
                or command.startswith("start voice notes")
                or command == "start notes"
                or command == "take notes"
            ):
                start_note_dictation(command)

            elif (
                command.startswith("add task ")
                or command.startswith("create task ")
                or command.startswith("make task ")
                or command.startswith("new task ")
                or command in ("add task", "create task")
            ):
                add_management_task(command)

            elif (
                command in (
                    "list tasks", "show tasks", "show pending tasks", "pending tasks",
                    "my tasks", "what are my tasks", "what are my pending tasks", "tasks status"
                )
                or command.startswith("list my tasks")
                or command.startswith("show my tasks")
            ):
                list_management_tasks()

            elif (
                command.startswith("complete task")
                or command.startswith("finish task")
                or command.startswith("mark task")
                or command.startswith("done task")
            ):
                complete_management_task(command)

            elif command.startswith("delete task") or command.startswith("remove task"):
                delete_management_task(command)

            elif command in ("show overdue tasks", "list overdue tasks", "overdue tasks", "what tasks are overdue"):
                show_overdue_tasks()

            elif command in ("create my daily work report", "create daily work report", "prepare daily work report", "daily work report", "my daily report"):
                create_work_report("daily")

            elif command in ("create my weekly work report", "create weekly work report", "prepare weekly work report", "weekly work report", "my weekly report"):
                create_work_report("weekly")

            elif (
                command.startswith("create agenda for ")
                or command.startswith("prepare agenda for ")
                or command.startswith("make agenda for ")
                or command.startswith("create meeting agenda for ")
                or command.startswith("prepare meeting agenda for ")
            ):
                create_meeting_agenda(command)

            elif (
                command.startswith("prepare follow-up list for ")
                or command.startswith("prepare follow up list for ")
                or command.startswith("create follow-up list for ")
                or command.startswith("create follow up list for ")
                or command.startswith("make follow-up list for ")
                or command.startswith("show follow-up list for ")
            ):
                prepare_followup_list(command)

            elif command.startswith("search decisions about ") or command.startswith("find decisions about "):
                decision_query = re.sub(r"^(?:search|find) decisions about\s*", "", command, flags=re.IGNORECASE).strip()
                ask_management_about_notes(
                    f"Find and report only decisions explicitly recorded about {decision_query}. Include the meeting/date when available, and say if no decision is recorded.",
                    query=decision_query,
                )

            elif command.startswith("what did we decide about "):
                decision_query = re.sub(r"^what did we decide about\s*", "", command, flags=re.IGNORECASE).strip()
                ask_management_about_notes(
                    f"Answer what was decided about {decision_query}, using only explicit recorded decisions. If missing, say no decision was found.",
                    query=decision_query,
                )

            elif command in (
                "summarize notes", "summarise notes", "summarize my notes",
                "summarise my notes", "summarize latest meeting", "meeting summary",
                "summarize meeting notes"
            ):
                ask_management_about_notes(
                    "Summarize these notes for a manager. Highlight decisions, deadlines, risks, owners and next steps only when present."
                )

            elif command in (
                "extract action items", "find action items", "get action items",
                "action items from notes", "what actions came out of the meeting"
            ):
                ask_management_about_notes(
                    "Extract explicit action items as a checklist. Include owners and deadlines only if stated. Do not create tasks automatically."
                )

            elif command.startswith("ask my notes ") or command.startswith("ask notes "):
                note_question = re.sub(r"^(?:ask my notes|ask notes)\s*", "", command, flags=re.IGNORECASE).strip()
                ask_management_about_notes(f"Answer the user's question using the saved notes: {note_question}")

            elif command.startswith("search notes ") or command.startswith("find notes "):
                note_query = re.sub(r"^(?:search notes|find notes)\s*", "", command, flags=re.IGNORECASE).strip()
                show_saved_notes(note_query)

            elif command in ("show notes", "list notes", "my notes", "recent notes", "show saved notes"):
                show_saved_notes()

            # CREATE NOTE (single-utterance note; saved in SQLite and .txt)
            elif (
                "create note" in command
                or "make a note" in command
                or "write a note" in command
            ):
                create_note()

            # ----------------------------------------------------
            # INTERNET / WI-FI STATUS
            # ----------------------------------------------------

            elif (
                "check internet" in command
                or "check wifi" in command
                or "check wi-fi" in command
                or "is internet working" in command
                or "is wifi working" in command
                or "is wi-fi working" in command
                or "wifi working" in command
                or "wi-fi working" in command
                or "internet working" in command
                or "is wifi" in command
                or "is wi-fi" in command
                or command == "internet"
                or command == "wifi"
                or command == "wi-fi"
            ):

                check_internet()
            
            # WEATHER
            elif (
                "weather" in command
                or "temperature" in command
            ):
                speak(
                    "Which city should I check, Sir?"
                )

                city = listen()

                if city:
                    get_weather(city)
                else:
                    speak(
                        "Sorry Sir, I could not hear the city."
                    )


            # ----------------------------------------------------
            # WIKIPEDIA SEARCH
            # ----------------------------------------------------

            elif (
                command.startswith("wikipedia ")
                or command.startswith("search wikipedia ")
            ):

                topic = command

                topic = topic.replace(
                    "search wikipedia ",
                    "",
                    1
                )

                topic = topic.replace(
                    "wikipedia ",
                    "",
                    1
                )

                topic = topic.strip()

                if topic:

                    search_wikipedia(topic)

                else:

                    speak(
                        "Sir, please tell me what you want me to search on Wikipedia."
                    )


           # ----------------------------------------------------
            # SPOTIFY
            # ----------------------------------------------------

            elif "open spotify" in command:

                open_website(
                    "Spotify",
                    "https://open.spotify.com"
                )

            elif "close spotify" in command:

                speak("Closing Spotify, Sir.")
                pyautogui.hotkey("ctrl", "w")

            # ----------------------------------------------------
            # READ ACTIVE DOCUMENT / SCREEN TEXT ALOUD
            # ----------------------------------------------------

            elif command in (
                "read selected text", "read the selected text", "read highlighted text",
                "read selection", "read this selection", "read selected content"
            ):
                read_active_screen_text(mode="selection")

            elif command in (
                "read text field", "read focused field", "read focused text field",
                "read input field", "read current text field", "read this text"
            ):
                read_active_screen_text(mode="focused")

            elif command in (
                "read screen", "read the screen", "read this screen", "read text on screen",
                "read the text on screen", "read visible text", "read current screen",
                "read document", "read the document", "read this document", "read current document",
                "read this page", "read page", "read aloud", "read current window",
                "read active window", "read screen text"
            ):
                read_active_screen_text(mode="screen")

            # ----------------------------------------------------
            # CLIPBOARD CONTROL
            # ----------------------------------------------------

            elif (
                "read clipboard" in command
                or "what is in my clipboard" in command
                or "check clipboard" in command
            ):

                read_clipboard()


            elif (
                "copy to clipboard" in command
                or "copy this to clipboard" in command
                or "copy text" in command
            ):

                copy_to_clipboard()
            
                        # ----------------------------------------------------
            # SEARCH USING SEARCH ICON
            # ----------------------------------------------------

            elif command == "search" or command.startswith("search "):

                search_query = command[
                    len("search "):
                ].strip()

                if search_query:

                    search_active_application(
                        search_query
                    )

                else:

                    speak(
                        "Sir, please tell me what you want to search."
                    )
            
            # ----------------------------------------------------
            # SWITCH TO NEXT WINDOW
            # ----------------------------------------------------

            elif (
                command in (
                    "switch to next",
                    "switch to next window",
                    "switch to next application",
                    "next window",
                    "switch next window",
                )
                or command.startswith("switch to next ")
            ):
                try:
                    pyautogui.hotkey("alt", "tab")
                    speak("Switching to the next window, Sir.")
                except Exception as e:
                    print("Next Window Switch Error:", e)
                    speak("Sorry Sir, I could not switch windows.")

            # ----------------------------------------------------
            # VOICE APP SWITCHING
            # ----------------------------------------------------

            elif command.startswith("switch to "):

                app_name = command[len("switch to "):].strip()

                if app_name:
                    switch_to_application(app_name)
                else:
                    speak("Sir, please tell me which application to switch to.")

            # ----------------------------------------------------
            # VOICE APP SWITCHING
            # ----------------------------------------------------

            elif command.startswith("switch to "):

                app_name = command[len("switch to "):].strip()

                if app_name:
                    switch_to_application(app_name)
                else:
                    speak("Sir, please tell me which application to switch to.")

            # ----------------------------------------------------
            # UNIVERSAL OPEN
            # ----------------------------------------------------

            elif command.startswith("open "):

                app_name = command[5:].strip()

                if app_name:

                    find_and_open_app(
                        app_name
                    )
            # ----------------------------------------------------
            # YOUTUBE VIDEO CONTROLS
            # ----------------------------------------------------

            elif (
                "play previous video" in command
                or "previous youtube video" in command
                or command == "previous video"
            ):
                youtube_previous()

            elif (
                "pause video" in command
                or "pause youtube" in command
            ):
                youtube_pause()

            elif (
                "resume video" in command
                or "resume youtube" in command
                or command in ("play video", "start video")
            ):
                youtube_resume()

            elif (
                command in (
                    "new video",
                    "play another video",
                    "next video",
                    "next youtube video",
                    "skip video",
                )
            ):
                youtube_next()

            elif (
                "stop video" in command
                or "stop youtube" in command
            ):
                youtube_stop()
            # ----------------------------------------------------
            # MUSIC CONTROLS
            # ----------------------------------------------------

            elif (
                "pause music" in command
                or "play music" in command
                or "resume music" in command
                or "play pause" in command
            ):

                music_play_pause()


            elif (
                "next song" in command
                or "next track" in command
                or "skip song" in command
            ):

                music_next()


            elif (
                "previous song" in command
                or "previous track" in command
                or "back song" in command
            ):

                music_previous()
            
            # ============================================================

            # AI CONVERSATION
            # ----------------------------------------------------

            elif (
                command.startswith("ask ")
                or command.startswith("tell me ")
                or command.startswith("explain ")
                or command.startswith("what is ")
                or command.startswith("what are ")
                or command.startswith("why ")
                or command.startswith("how ")
                or command.startswith("who ")
                or command.startswith("can you ")
                or command.startswith("give me ")
                or command.startswith("where ")
            ):

                ask_ai(command)
            
            # ----------------------------------------------------
            # EXIT
            # ----------------------------------------------------
            
            elif command in (
                "shutdown computer",
                "shut down computer",
                "turn off computer",
            ):
                speak("Shutting down the computer, Sir." or "i am going to sleep Sir")

                callback = globals().get("shutdown_callback")

                if callable(callback):
                    callback()
                else:
                    print("Shutdown callback is not connected.")
                    break

                break

            elif (
                
                   command == "exit jarvis"
                or command == "quit jarvis"
                or command == "buy-buy"
                or command == "bye-bye"
                or command == "bye bye"
                or command == "bye-bye jarvis "
                or command == "bye bye jarvis"
                or command == "we will meet soon"
                or command == "we will meet soon jarvis"
                or command == "jarvis go to sleep"
                or command == "goodbye"
                or command == "goodbye jarvis"
            ):

                farewell = "Shutting down all systems. Goodbye, Sir."
                speak(farewell)

                # Let SAPI finish speaking before closing the HUD.
                try:
                    if engine is not None:
                        engine.WaitUntilDone(10000)
                except Exception as e:
                    print("Farewell voice error:", e)

                time.sleep(0.5)
                callback = globals().get("exit_callback")

                if callable(callback):
                    callback()

                break

             
            
            # ----------------------------------------------------
            # SCROLL UP / DOWN
            # ----------------------------------------------------

            elif command in (
                "scroll down",
                "scroll downward",
                "page down",
                "move down",
            ):
                pyautogui.press("pagedown")
                speak("Scrolling down")

            elif command in (
                "scroll up",
                "scroll upward",
                "page up",
                "move up",
            ):
                pyautogui.press("pageup")
                speak("Scrolling up")


            # ----------------------------------------------------
            # UNKNOWN COMMAND
            # ----------------------------------------------------
            
            else:

                speak(random.choice([
                "I did not understand that command, Sir.",
                "Sorry, I didn't catch that.",
                "Can you repeat that, please?",
                "I am not sure what you mean."
            ]))

                print(
                    "⚙️ Awaiting your next instruction..."
                )

                # Immediately listen for the next command
                continue



    finally:
        try:
            proactive.stop()
            _clear_proactive_speech_queue()
        except Exception as proactive_cleanup_error:
            print("Proactive cleanup error:", proactive_cleanup_error)

        engine = None
        pythoncom.CoUninitialize()

# ============================================================
# RUN DIRECTLY
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nJARVIS stopped.")

    except Exception as e:

        print(
            "\nJARVIS CRITICAL ERROR:",
            
        )

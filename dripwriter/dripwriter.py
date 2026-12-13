import configparser
import copy
import ctypes
import datetime
import difflib
import html.parser
import io
import json
import math
import os
import random
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import textwrap
import threading
import wave
from pathlib import Path
from time import monotonic, sleep

import keyboard

# ============================================================
#                         SETTINGS
#  To change how DripWriter works, edit the values in this block and save
#  the file, then start DripWriter again. The program never changes this
#  file itself - only you do.
# ============================================================

# ---------- Keys ----------
# Both keys are only listened for - DripWriter never blocks any key, so all
# your other shortcuts keep working while it runs.
# Start: press this after you've chosen a mode, a file and a time. Typing
# starts once you've let go of every key in it.
START_KEY = "ctrl+alt+s"
# Stop: press this once at any time during a run to PAUSE it. Then press
# 1 to continue (and the start key again) or Enter to go back to the menu.
# (Ctrl+Esc also opens the Windows Start menu; typing has already stopped
# by then, so nothing gets typed into it.)
STOP_KEY = "ctrl+escape"

# ---------- General ----------
EDITOR = "google_docs"              # "google_docs" or "word"

# ---------- Sounds ----------
# A rising chime when a run finishes, a low falling tone when you stop it
# (built-in, like the AI solver's). Optional: your own .wav files instead.
PLAY_SOUND = True
SOUND_VOLUME = 0.45                 # 0.0 - 1.0
DONE_SOUND_FILE = ""                # e.g. r"C:\Sounds\done.wav" ("" = built-in chime)
STOP_SOUND_FILE = ""                # e.g. r"C:\Sounds\stop.wav" ("" = built-in tone)
DONE_NOTES_HZ = (988, 1319)         # built-in chime: two rising notes
DONE_NOTE_MS = (90, 220)
STOP_NOTES_HZ = (392, 262)          # built-in stop tone: two falling notes
STOP_NOTE_MS = (160, 320)

# ---------- Run / pacing ----------
# How long a run should take. Leave blank to be asked each time
# (e.g. "10h", "90m", "1h 30m"; a plain number means minutes).
TARGET_TIME = ""
ASK_FOR_TARGET_TIME = True
# Only matters when the time you give is SHORTER than typing at normal speed
# would take: it then types faster, but never more than this many times
# faster than normal (3.0 = up to 3x). Longer times never speed it up.
MAX_SPEEDUP = 3.0
# Show breaks of a minute or more on the screen.
ANNOUNCE_LONG_BREAKS = True

# When you give a long time, the extra time becomes breaks:
#  - after each sentence: a short break of a random length in this range
#    (seconds), so sentences never wait more than about 15-20 s;
SENTENCE_BREAK = (3.0, 18.0)
#  - everything else is shared out over line breaks / paragraph ends and
#    headings, in proportion to these weights (each one randomly varied
#    x0.3-2.0, so no two breaks are the same length).
PAUSE_POINT_WEIGHTS = {
    "paragraph": 8.0,               # line breaks / end of each paragraph
    "section": 20.0,                # before each heading
    "references": 4.0,              # after the references are typed
}

# ---------- Typing speed ----------
MIN_WPM = 40                        # a speed between these is picked per run
MAX_WPM = 70

# ---------- Links ----------
# Web addresses (https://..., www....) are put in whole, like pasting them,
# instead of letter by letter - and never get typos.
PASTE_LINKS = True

# ---------- Typos ----------
# Both kinds can happen in the same run. Each is a chance per letter
# (0.06 = 6 letters in 100). Set one to 0 to turn that kind off.
#
# FIXED: hits a neighbouring key, keeps typing for a few letters, stops,
#        backspaces and retypes the word correctly.
FIXED_TYPO_CHANCE = 0.04
FIXED_TYPO_LETTERS_BEFORE_FIX = (0, 2)   # extra letters typed before it notices
FIXED_TYPO_NOTICE_PAUSE = (0.2, 1.0)     # seconds it stops before backspacing
#
# NOT FIXED: hits a neighbouring key and leaves the wrong letter in the
#            document.
UNFIXED_TYPO_CHANCE = 0.015

# ---------- Pauses while typing (seconds, random between the two) ----------
PAUSE_AFTER_SENTENCE = (1.0, 2.5)
PAUSE_AFTER_COMMA = (0.3, 1.0)
PAUSE_AFTER_NEWLINE = (1.5, 5.0)
PAUSE_BETWEEN_PARAGRAPHS = (1.5, 4.0)
THINK_CHANCE = 0.05                 # chance of a "thinking" pause before a word
THINK_PAUSE = (3.0, 7.0)

# ---------- Test mode ----------
# TEST_MODE skips pacing, delays and typos, to check a document quickly.
TEST_MODE = True
TEST_MODE_KEY_GAP = 0.02
TEST_MODE_SHORTCUT_GAP = 0.08
TEST_MODE_CATCH_UP_EVERY = 300
TEST_MODE_CATCH_UP_PAUSE = 1.5
TEST_MODE_FINISH_WAIT = 4.0

# ---------- Firefox (Background) ----------
# Only used when you pick "2. Firefox" at startup.

# The Firefox profile whose Google login is used.  The name must match
# about:profiles exactly.
FIREFOX_PROFILE_NAME = "Firefox 2"

# True: open that profile ITSELF (hidden).  If it's open, it gets closed
# first.  Its settings, open tabs and Sync sign-in are saved in your Firefox
# Profiles folder ("dripwriter-restore-...") and put back when DripWriter
# closes it at the end.  Google's login stays shared, so no more log-outs.
# False: use a temporary copy instead (your Firefox stays open, but Google
# may log that profile out, because two browsers use one login).
FIREFOX_USE_PROFILE_DIRECTLY = True

# Which Google account signed into that profile should open the doc.
#   0 = the first account you signed in with (the default one)
#   1 = the second, 2 = the third, and so on
# You can paste a plain link and this gets inserted for you, so
#   https://docs.google.com/document/d/FILEID/edit?tab=t.0
# becomes
#   https://docs.google.com/document/u/1/d/FILEID/edit?tab=t.0
# Set to None to leave whatever link you paste exactly as it is.
FIREFOX_ACCOUNT_INDEX = 1

# Run with no window at all.  Nothing can cover a window that doesn't exist,
# so this is the only configuration that CANNOT be interrupted by another
# window.  Set to False if you want to watch it type.
FIREFOX_HEADLESS = True

# The Google Doc link offered when it asks for one: press Enter to use it,
# or paste a different link. Leave "" to always paste one.
FIREFOX_DOC_URL = ""

# Full path to geckodriver.exe, or None to find it automatically.
GECKODRIVER_PATH = None

# ---------- DOCX recreation ----------
DOCX_MODE_ENABLED = True
DOCX_ALLOW_TYPOS = True
DOCX_SHOW_PROGRESS = True
DOCX_START_DELAY = 2.0
DOCX_FORMAT_PAUSE = (0.08, 0.22)
SUPERSCRIPTS = True
REAL_LISTS = True
LIST_MARKER_GAP = " "
COPY_INDENTS = True
# Google Docs in the hidden Firefox: copy line spacing (single / 1.5 /
# double...), space before/after paragraphs and hanging indents (reference
# lists) from the DOCX. Done through Docs' Format menu: "Normal text" is set
# to the DOCX's usual spacing and font once at the start, and only lines
# that differ get their own setting.
COPY_SPACING = True
KEEP_LIST_TOGETHER = True
PAGE_BREAKS = True

# ---------- Images ----------
# Pictures in the DOCX are inserted where they were. Firefox: through Google
# Docs' Insert > Image > Upload from computer (no file window opens).
# Windows input: copied to the clipboard and pasted with Ctrl+V (this
# replaces what was on your clipboard).
INSERT_IMAGES = True
IMAGE_UPLOAD_WAIT = 20.0            # seconds to wait for Docs to show each picture

# ---------- Tables ----------
# "table": a real Google Docs table (Insert > Table), cells typed with Tab
#          between them.  Hidden Firefox only - with Windows keystrokes it
#          types "rows" instead.  Tables bigger than 20 x 20 also use "rows".
# "rows": each table row is typed as one line, with Tab keys between the
#         cells so the columns line up at Google Docs' half-inch tab stops.
# "cells": the old way - every cell typed as its own line.
# "skip": tables are left out completely.
TABLES_AS = "table"

# ---------- References ----------
# Each reference is put in all at once (like pasting it; italics kept),
# then there's a wait before the next one: PAUSE_BETWEEN_REFERENCES
# seconds, plus - with a long time set - a short 3-18 s break.
PASTE_REFERENCES = True
PAUSE_BETWEEN_REFERENCES = (2.0, 6.0)
PAUSE_BEFORE_REFERENCES = (1.0, 3.0)
PAUSE_AFTER_REFERENCES = (0.8, 2.0)
REFERENCE_HEADINGS = [
    "references", "reference", "reference list", "bibliography", "works cited",
    "sources", "works consulted", "literature cited", "citations",
]

# ---------- Screen ----------
# The status screen at the top of the window. It is cleared and redrawn
# after each step, and (with LIVE_STATUS) at every paragraph and long break
# while it types.
CLEAR_SCREEN = True
LIVE_STATUS = True
USE_COLOR = True
SCREEN_WIDTH = 78                   # shrinks to fit a narrower window

# ---------- Safety / focus ----------
KEEP_PC_AWAKE = True
FOCUS_GUARD = True
FOCUS_LOCK_TO_THIS_DOC = True
FOCUS_RESUME_AFTER = 2.0
FOCUS_TITLE_MUST_CONTAIN = {"google_docs": "Google Docs", "word": ""}
FOCUS_STATUS_PREVIEW = 90
REANCHOR_AFTER_EVERY_SENTENCE = True

# ---------- Google Docs preferences ----------
# Before each run, list the Google Docs settings that change what's typed
# and ask y/n whether they're unchecked. False = don't ask.
CHECK_DOCS_PREFERENCES = True

# ---------- Fonts ----------
# Type each piece of text at its DOCX font size (Google Docs: Ctrl+Shift+. / ,
# one point per press; Word: the size box).
DOCX_TYPE_FONT_SIZES = True
# Switch Google Docs to the DOCX's font (through the "Search the menus" box,
# Alt+/). Only fonts Google Docs has are picked; others use the swap below.
DOCX_TYPE_FONTS = True
# Fonts Google Docs doesn't have -> the one to use instead (start of the name).
GOOGLE_DOCS_FONT_SWAPS = {
    "calibri": "Arial", "aptos": "Arial", "segoe": "Arial", "tahoma": "Arial",
    "helvetica": "Arial", "arial": "Arial", "century gothic": "Arial",
    "open sans": "Arial", "lato": "Arial", "noto sans": "Arial", "source sans": "Arial",
    "cambria": "Times New Roman", "caladea": "Times New Roman", "book antiqua": "Times New Roman",
    "palatino": "Times New Roman", "pt serif": "Times New Roman", "times": "Times New Roman",
    "garamond": "EB Garamond", "consolas": "Courier New", "courier": "Courier New",
    "lucida console": "Courier New",
}

# ---------- Microsoft Word only ----------
WINDOWS_WORD_EXACT_FORMAT = True

# ============================================================
#                    END OF SETTINGS
#  Nothing below here needs changing for normal use.
# ============================================================

# ---------- Input backend state (set while running) ----------
INPUT_BACKEND = "windows"
FIREFOX_DRIVER = None
FIREFOX_PROFILE_COPY = None       # temp dir holding the launched profile copy
FIREFOX_DIRECT_PROFILE = None     # the real profile opened directly (see FIREFOX_USE_PROFILE_DIRECTLY)
FIREFOX_MARIONETTE_PORT = 2828
SELENIUM_AVAILABLE = False
try:
    from selenium import webdriver
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.firefox.options import Options as FirefoxOptions
    from selenium.webdriver.firefox.service import Service as FirefoxService
    SELENIUM_AVAILABLE = True
except ImportError:
    webdriver = ActionChains = Keys = FirefoxOptions = FirefoxService = None

try:
    from docx import Document
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import win32com.client
    WIN32_WORD_AVAILABLE = sys.platform == "win32"
except ImportError:
    WIN32_WORD_AVAILABLE = False

MAC = sys.platform == "darwin"
WINDOWS = sys.platform == "win32"
MOD = "command" if MAC else "ctrl"

NEIGHBOURS = {
    "q": "wa", "w": "qes", "e": "wrd", "r": "etf", "t": "ryg", "y": "tuh",
    "u": "yij", "i": "uok", "o": "ipl", "p": "ol", "a": "qsz", "s": "awdx",
    "d": "sefc", "f": "drgv", "g": "fthb", "h": "gyjn", "j": "hukm",
    "k": "jil", "l": "kop", "z": "asx", "x": "zsdc", "c": "xdfv",
    "v": "cfgb", "b": "vghn", "n": "bhjm", "m": "njk",
}


def editor_keys(editor=None, mac=None):
    """Shortcut table for the chosen editor and operating system."""
    editor = editor or EDITOR
    mac = MAC if mac is None else mac
    mod = "command" if mac else "ctrl"
    if editor == "google_docs":
        return {
            "doc_end": f"{mod}+down" if mac else "ctrl+end",
            "para_up": "alt+up" if mac else "ctrl+up",
            "heading": lambda n: f"{mod}+alt+{min(max(n, 1), 6)}",
            "normal": f"{mod}+alt+0",
            "clear_char": f"{mod}+\\",
            "align": {"left": f"{mod}+shift+l", "center": f"{mod}+shift+e",
                      "right": f"{mod}+shift+r", "justify": f"{mod}+shift+j"},
            "font_size_box": None,
            "size_up": f"{mod}+shift+period", "size_down": f"{mod}+shift+comma",
            "font_search": "alt+/",
            "table_start": (f"{mod}+alt+shift+t", f"{mod}+alt+shift+s"),
            "link": f"{mod}+k",
            "strike": f"{mod}+shift+x" if mac else "alt+shift+5",
            "list": {"number": f"{mod}+shift+7", "bullet": f"{mod}+shift+8"},
            "superscript": f"{mod}+period", "subscript": f"{mod}+comma",
            "indent_more": f"{mod}+]", "indent_less": f"{mod}+[",
        }
    return {
        "doc_end": f"{mod}+end",
        "para_up": f"{mod}+up",
        "heading": lambda n: f"{mod}+alt+{min(max(n, 1), 3)}",
        "normal": f"{mod}+shift+n",
        "clear_char": "ctrl+space",
        "align": {"left": f"{mod}+l", "center": f"{mod}+e",
                  "right": f"{mod}+r", "justify": f"{mod}+j"},
        "font_size_box": None if mac else "ctrl+shift+p",
        "list": None,
        "superscript": f"{mod}+shift+equal", "subscript": f"{mod}+equal",
        "indent_more": f"{mod}+m", "indent_less": f"{mod}+shift+m",
    }


class Stopped(Exception):
    """Raised when the user holds the stop key."""


# ============================================================
# STATUS SCREEN
# ============================================================
#
# One bordered box at the top of the window:
#   Session  - what has been chosen so far (input, doc, file, time...)
#   Run      - live progress while it types
#   Settings - the switches that change how it types
#   Notes    - warnings and checks worth keeping on screen
# Prompts and step-by-step messages print underneath it. screen() clears
# the window and redraws the box, so each step starts clean.

APP_TITLE = "DRIP WRITER"
SESSION = {}            # label -> value, in the order they were set
RUN = {}                # label -> value, only while a job is running
_ANSI = re.compile(r"\x1b\[[0-9;]*m")
_VT_READY = [False]


def _enable_vt():
    """Let the Windows console understand clear-screen and colour codes."""
    if _VT_READY[0]:
        return
    _VT_READY[0] = True
    if sys.platform == "win32":
        try:
            os.system("")   # switches the console into VT mode
        except Exception:
            pass


def _color_on():
    return USE_COLOR and sys.stdout.isatty()


def paint(text, color):
    codes = {"ok": "32", "warn": "33", "bad": "31", "title": "1;36",
             "dim": "90", "bold": "1", "run": "1;32"}
    if not color or not _color_on() or color not in codes:
        return text
    return f"\x1b[{codes[color]}m{text}\x1b[0m"


def _box_chars():
    fancy = {"tl": "╔", "tr": "╗", "bl": "╚", "br": "╝", "h": "═", "v": "║",
             "ml": "╟", "mr": "╢", "mh": "─", "dots": "…", "dot": "·", "arrow": "›"}
    try:
        "".join(fancy.values()).encode(sys.stdout.encoding or "ascii")
        return fancy
    except (UnicodeEncodeError, LookupError):
        return {"tl": "+", "tr": "+", "bl": "+", "br": "+", "h": "=", "v": "|",
                "ml": "+", "mr": "+", "mh": "-", "dots": "~", "dot": "-", "arrow": ">"}


def _width():
    try:
        cols = shutil.get_terminal_size((SCREEN_WIDTH + 1, 30)).columns
    except Exception:
        cols = SCREEN_WIDTH + 1
    return max(50, min(SCREEN_WIDTH, cols - 1))


def value_room():
    """Characters that fit in a Session/Run value without wrapping."""
    return _width() - 2 - 3 - 16


def clear_screen():
    if not CLEAR_SCREEN:
        print()
        return
    _enable_vt()
    sys.stdout.write("\x1b[2J\x1b[3J\x1b[H")
    sys.stdout.flush()


def status(label, value):
    """Set (or with value=None, remove) a Session line."""
    if value is None:
        SESSION.pop(label, None)
    else:
        SESSION[label] = value


def run_status(label, value):
    if value is None:
        RUN.pop(label, None)
    else:
        RUN[label] = value


def note(text, level="", job=None):
    """A problem worth telling you about. Warnings and errors are shown in
    red/yellow under the box the next time the screen is drawn; other
    messages are not shown (the status box already says what matters)."""
    if level in ("warn", "bad"):
        flash(text, level)


JOB_ACTIVE = [False]
JOB_KEYS = ("Mode", "References", "File", "Typed so far", "Document", "Text", "Time")
# Session rows, in the order they're shown. Rows in SESSION_ALWAYS are shown
# from the start (blank) and filled in when they're chosen.
SESSION_ORDER = ["Input", "Profile", "Account", "Doc", "Mode", "References", "File",
                 "Typed so far", "Time"]
# Kept for the Run section instead of the Session section.
RUN_ONLY = ("Document", "Text")
SESSION_ALWAYS = ["Input", "Mode", "References", "Time"]
FLASH = []


def flash(text, level=""):
    """A one-off message shown under the box the next time it's drawn."""
    if (level, text) not in FLASH:
        FLASH.append((level, text))


def reset_job():
    JOB_ACTIVE[0] = False
    for key in JOB_KEYS:
        SESSION.pop(key, None)
    RUN.clear()


def rule(name=""):
    w = _width()
    b = _box_chars()
    head = f"{b['mh'] * 2} {name} " if name else ""
    print(paint(head + b["mh"] * (w - len(head)), "dim"))


def shorten(text, width):
    text = " ".join(str(text).split())
    if len(text) <= width:
        return text
    keep = width - 1
    return text[:keep * 2 // 3] + _box_chars()["dots"] + text[-(keep - keep * 2 // 3):]


def settings_rows():
    kinds = []
    if FIXED_TYPO_CHANCE > 0:
        kinds.append(f"{FIXED_TYPO_CHANCE * 100:g}% fixed")
    if UNFIXED_TYPO_CHANCE > 0:
        kinds.append(f"{UNFIXED_TYPO_CHANCE * 100:g}% left in (not fixed)")
    if kinds:
        kinds[0] = kinds[0].replace("%", "% of letters", 1)
    typos = ", ".join(kinds) if kinds else "off"
    typo_color = None
    rows = [
        ("Test mode", "ON - no pacing, delays or typos" if TEST_MODE else "off",
         "warn" if TEST_MODE else None),
        ("Typos", typos, typo_color),
        ("Speed", f"{MIN_WPM:g}-{MAX_WPM:g} WPM (picked at random each run)", None),
        ("Editor", "Google Docs" if EDITOR == "google_docs" else "Microsoft Word", None),
        ("Keys", f"start {key_label(START_KEY)}   pause {key_label(STOP_KEY)}", None),
    ]
    return rows


def screen(subtitle=None):
    """Clear the window and draw the status box."""
    clear_screen()
    b = _box_chars()
    w = _width()
    inner = w - 2
    label_w = 16
    out = []

    def divider(name=""):
        if name:
            head = f"{b['mh']} {name} "
            out.append(b["ml"] + head + b["mh"] * (inner - len(head)) + b["mr"])
        else:
            out.append(b["ml"] + b["mh"] * inner + b["mr"])

    def row(label, value, color=None):
        room = inner - 3 - label_w
        pieces = textwrap.wrap(str(value), room) or [""]
        for n, piece in enumerate(pieces):
            head = f"{label + ':':<{label_w}}" if n == 0 else " " * label_w
            text = head + piece
            pad = max(inner - 2 - len(text), 0)
            shown = head + (paint(piece, color) if color else piece)
            out.append(f"{b['v']}  {shown}{' ' * pad}{b['v']}")

    out.append(b["tl"] + b["h"] * inner + b["tr"])
    badge = "TEST MODE" if TEST_MODE else "LIVE"
    title = APP_TITLE + (f"  {b['dot']}  {subtitle}" if subtitle else "")
    gap = max(inner - 4 - len(title) - len(badge), 1)
    out.append(f"{b['v']}  {paint(title, 'title')}{' ' * gap}"
               f"{paint(badge, 'warn' if TEST_MODE else 'ok')}  {b['v']}")

    divider("Session")
    labels = [k for k in SESSION_ORDER if k in SESSION or k in SESSION_ALWAYS]
    labels += [k for k in SESSION if k not in SESSION_ORDER and k not in RUN_ONLY]
    for label in labels:
        row(label, SESSION.get(label, ""))

    if RUN:
        divider("Run")
        order = ["State", "Document", "Text", "Normal speed", "Plan", "Breaks", "Paragraph",
                 "Progress", "Now typing", "Elapsed", "Finishes", "Typed", "Missing pictures", "Screenshot",
                 "Locked to"]
        ranked = sorted(RUN.items(),
                        key=lambda kv: order.index(kv[0]) if kv[0] in order else len(order))
        for label, value in ranked:
            color = None
            if label == "State":
                low = str(value).lower()
                color = "bad" if ("paused" in low or "stopped" in low) else \
                        "ok" if "done" in low else "run"
            row(label, value, color)

    divider("Settings")
    for label, value, color in settings_rows():
        row(label, value, color)

    out.append(b["bl"] + b["h"] * inner + b["br"])
    print("\n".join(out))
    print()
    if FLASH:
        for level, text in FLASH:
            for n, piece in enumerate(textwrap.wrap(text, w - 4) or [""]):
                print(paint(f"  {piece}", level or None))
        print()
        FLASH.clear()


def menu(options, title=None):
    """Print numbered choices under the box. options = [(key, text), ...]"""
    if title:
        print(paint(title, "bold"))
    for key, text in options:
        print(f"  {paint(f'{key:>4}', 'title')}  {text}")
    print()


def ask(prompt):
    try:
        return input(paint(_box_chars()["arrow"] + " ", "title") + prompt).strip()
    except EOFError:            # input closed (Ctrl+Z / Ctrl+D): quit cleanly
        raise KeyboardInterrupt


def step(text):
    """A progress message under the box (cleared at the next screen())."""
    print(f"  {paint(_box_chars()['dots'], 'dim')} {text}")


def pause_for_enter(text="Press Enter to go back to the menu"):
    if _SKIP_ENTER[0]:
        _SKIP_ENTER[0] = False
        return
    print()
    ask(text + " ")


def clock_in(seconds):
    """Wall-clock time `seconds` from now, e.g. '3:42 AM' (+ day if not today)."""
    now = datetime.datetime.now()
    then = now + datetime.timedelta(seconds=max(seconds, 0))
    text = then.strftime("%I:%M %p").lstrip("0")
    days = (then.date() - now.date()).days
    if days == 1:
        text += " tomorrow"
    elif days > 1:
        text += then.strftime(" %a %b %d")
    return text


def live_refresh(state=None, **rows):
    """Update the Run section and, with LIVE_STATUS, redraw the screen."""
    if PACE.dry:
        return
    if state:
        RUN["State"] = state
    for label, value in rows.items():
        run_status(label.replace("_", " ").capitalize(), value)
    _clock_rows()
    if LIVE_STATUS:
        screen()
        _run_hint()


def _run_hint():
    extra = "   Press v here for a screenshot." if INPUT_BACKEND == "firefox" else ""
    print(f"  Press {key_label(STOP_KEY)} to pause.{extra}")


def _clock_rows():
    if PACE.active:
        elapsed = monotonic() - PACE.start
        total = PACE.deadline - PACE.start
        pct = min(elapsed / total * 100, 100) if total > 0 else 0
        RUN["Elapsed"] = f"{fmt_duration(elapsed)} of {fmt_duration(total)} ({pct:.0f}%)"
        RUN["Finishes"] = f"about {clock_in(PACE.deadline - monotonic())}"
    elif RUN_START[0]:
        RUN["Elapsed"] = fmt_duration(monotonic() - RUN_START[0])


RUN_START = [0.0]


# ============================================================
# PACING
# ============================================================


# Pause points that get a short break (SENTENCE_BREAK) instead of a share
# of the spare time: sentence ends and title-page / after-heading lines.
SHORT_BREAK_KINDS = ("sentence", "line", "reference")


class Pacer:
    def __init__(self):
        self.dry = False
        self.active = False
        self.factor = 1.0

    def start_dry_run(self):
        self.dry, self.clock, self.kinds = True, 0.0, []

    def end_dry_run(self):
        self.dry = False
        return self.clock, self.kinds

    def begin(self, target_seconds, natural_total, kinds):
        self.active = True
        self.start = monotonic()
        self.deadline = self.start + target_seconds
        self.natural_total = natural_total
        self.natural_done = 0.0
        # Own random generator: the typing replays the dry run's random
        # choices exactly, so the breaks mustn't draw from the same one.
        self.rng = random.Random()
        self.weights = [0.0 if k in SHORT_BREAK_KINDS else
                        PAUSE_POINT_WEIGHTS.get(k, 1.0) * self.rng.uniform(0.3, 2.0)
                        for k in kinds]
        self.next_point = 0
        self.weight_left = sum(self.weights)
        self.sentences_left = sum(1 for k in kinds if k in SHORT_BREAK_KINDS)
        self.factor = 1.0
        self._update_factor()

    def stop(self):
        self.active = False
        self.factor = 1.0

    def _update_factor(self):
        time_left = self.deadline - monotonic()
        natural_left = max(self.natural_total - self.natural_done, 0.001)
        if time_left >= natural_left:
            self.factor = 1.0
        else:
            self.factor = max(1.0 / MAX_SPEEDUP, max(time_left, 0) / natural_left)

    def natural_delay(self, seconds):
        if self.dry:
            self.clock += seconds
            return 0.0
        if self.active:
            self.natural_done += seconds
            return seconds * self.factor
        return seconds

    def point(self, kind):
        if self.dry:
            self.kinds.append(kind)
            return 0.0
        if not self.active:
            return 0.0
        if self.next_point < len(self.weights):
            weight = self.weights[self.next_point]
        else:
            weight = 0.0 if kind in SHORT_BREAK_KINDS else PAUSE_POINT_WEIGHTS.get(kind, 1.0)
        self.next_point += 1

        time_left = self.deadline - monotonic()
        natural_left = max(self.natural_total - self.natural_done, 0.0)
        spare = max(time_left - natural_left, 0.0)
        low, high = SENTENCE_BREAK
        if kind in SHORT_BREAK_KINDS:
            self.sentences_left = max(self.sentences_left - 1, 0)
            if self.weight_left <= 0:
                # No paragraph/heading breaks left (e.g. one long paragraph):
                # the sentences have to carry the rest of the time.
                extra = spare / (self.sentences_left + 1)
            else:
                # A random short break, but never more than an even share of
                # what's left (matters only for short targets).
                points_left = self.sentences_left + 1 + (len(self.weights) - self.next_point)
                extra = min(self.rng.uniform(low, high), spare / max(points_left, 1))
        else:
            reserve = self.sentences_left * (low + high) / 2
            available = max(spare - reserve, 0.0)
            extra = available * weight / self.weight_left if self.weight_left > 0 else 0.0
            self.weight_left = max(self.weight_left - weight, 0.0)
        self._update_factor()
        return extra

    def status(self):
        if not self.active:
            return ""
        elapsed = monotonic() - self.start
        total = self.deadline - self.start
        return f"[{fmt_duration(elapsed)} of {fmt_duration(total)}]"


PACE = Pacer()


def parse_duration(text):
    text = (text or "").strip().lower().replace(" ", "")
    if not text:
        return None
    if re.fullmatch(r"\d+(\.\d+)?", text):
        return float(text) * 60
    parts = re.findall(r"(\d+(?:\.\d+)?)(hours?|hrs|hr|h|minutes?|mins|min|m|seconds?|secs|sec|s)", text)
    if not parts or "".join(n + u for n, u in parts) != text:
        return None
    seconds = 0.0
    for number, unit in parts:
        seconds += float(number) * {"h": 3600, "m": 60, "s": 1}[unit[0]]
    return seconds if seconds > 0 else None


def fmt_duration(seconds):
    seconds = int(max(seconds, 0))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}h {m:02d}m"
    if m:
        return f"{m}m {s:02d}s"
    return f"{s}s"


# ============================================================
# SAFETY: keep awake, foreground window
# ============================================================


def keep_awake(on):
    if not (WINDOWS and KEEP_PC_AWAKE):
        return
    try:
        ES_CONTINUOUS, ES_SYSTEM, ES_DISPLAY = 0x80000000, 0x00000001, 0x00000002
        flags = ES_CONTINUOUS | ES_SYSTEM | ES_DISPLAY if on else ES_CONTINUOUS
        ctypes.windll.kernel32.SetThreadExecutionState(flags)
    except Exception:
        pass


def foreground_window():
    if not WINDOWS:
        return None, ""
    try:
        user32 = ctypes.windll.user32
        hwnd = user32.GetForegroundWindow()
        length = user32.GetWindowTextLengthW(hwnd)
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        return hwnd, buf.value
    except Exception:
        return None, ""


CURRENT_PROGRESS = {
    "paragraph": None,
    "total_paragraphs": None,
    "text": "",
    "position": 0,
    "context": "",
}


def set_progress(paragraph=None, total_paragraphs=None, text=None, position=None, context=None):
    if paragraph is not None:
        CURRENT_PROGRESS["paragraph"] = paragraph
    if total_paragraphs is not None:
        CURRENT_PROGRESS["total_paragraphs"] = total_paragraphs
    if text is not None:
        CURRENT_PROGRESS["text"] = text
    if position is not None:
        CURRENT_PROGRESS["position"] = position
    if context is not None:
        CURRENT_PROGRESS["context"] = context


def show_progress(label="Progress"):
    p = CURRENT_PROGRESS
    para = p["paragraph"]
    total = p["total_paragraphs"]
    where = f"paragraph {para}/{total}" if para and total else "current document position"
    context = p["context"] or "typing"
    text = p["text"] or ""
    pos = p["position"]
    preview = text[max(0, pos - FOCUS_STATUS_PREVIEW):pos].replace("\n", " ").strip()
    if len(preview) > FOCUS_STATUS_PREVIEW:
        preview = preview[-FOCUS_STATUS_PREVIEW:]
    print(f"{label}: {where}, {context}, about character {pos}.")
    if preview:
        print(f"Last text: ...{preview!r}")


# ============================================================
# WINDOWS INPUT (ctypes SendInput)
# ============================================================

VK_ESCAPE = 0x1B
MODIFIER_VKS = (0xA0, 0xA1, 0xA2, 0xA3, 0xA4, 0xA5, 0x5B, 0x5C)
EXTENDED_VKS = {0xA3, 0xA5, 0x5B, 0x5C}
KEYEVENTF_EXTENDEDKEY, KEYEVENTF_KEYUP, KEYEVENTF_UNICODE = 0x1, 0x2, 0x4

_WORD, _DWORD, _LONG, _ULONG_PTR = ctypes.c_uint16, ctypes.c_uint32, ctypes.c_int32, ctypes.c_size_t


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", _WORD), ("wScan", _WORD), ("dwFlags", _DWORD),
                ("time", _DWORD), ("dwExtraInfo", _ULONG_PTR)]


class _MOUSEINPUT(ctypes.Structure):
    _fields_ = [("dx", _LONG), ("dy", _LONG), ("mouseData", _DWORD),
                ("dwFlags", _DWORD), ("time", _DWORD), ("dwExtraInfo", _ULONG_PTR)]


class _INPUTUNION(ctypes.Union):
    _fields_ = [("ki", _KEYBDINPUT), ("mi", _MOUSEINPUT)]


class _INPUT(ctypes.Structure):
    _fields_ = [("type", _DWORD), ("u", _INPUTUNION)]


def send_key_events(events):
    if not events:
        return
    if not WINDOWS:
        raise RuntimeError("send_key_events is Windows-only")
    arr = (_INPUT * len(events))()
    for slot, (vk, scan, flags) in zip(arr, events):
        slot.type = 1
        slot.u.ki = _KEYBDINPUT(vk, scan, flags, 0, 0)
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    sent = user32.SendInput(len(events), arr, ctypes.sizeof(_INPUT))
    if sent != len(events):
        raise RuntimeError(
            f"Windows blocked the keystrokes (sent {sent} of {len(events)}, error "
            f"{ctypes.get_last_error()}). If your browser is running as administrator, "
            f"run the console as administrator too (or neither).")


def key_is_down(vk):
    if not WINDOWS:
        return False
    try:
        return bool(ctypes.windll.user32.GetAsyncKeyState(vk) & 0x8000)
    except Exception:
        return False


def modifiers_down():
    return [vk for vk in MODIFIER_VKS if key_is_down(vk)]


def release_modifiers():
    if WINDOWS:
        held = modifiers_down()
        send_key_events([(vk, 0, KEYEVENTF_KEYUP | (KEYEVENTF_EXTENDEDKEY if vk in EXTENDED_VKS else 0))
                         for vk in held])
        return held
    for name in ("ctrl", "shift", "alt"):
        try:
            keyboard.release(name)
        except Exception:
            pass
    return []


def type_unicode(char):
    if WINDOWS:
        units = char.encode("utf-16-le")
        events = []
        for i in range(0, len(units), 2):
            code = int.from_bytes(units[i:i + 2], "little")
            events += [(0, code, KEYEVENTF_UNICODE), (0, code, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP)]
        send_key_events(events)
    else:
        keyboard.write(char, restore_state_after=False)


_STOP_VKS = {"ctrl": 0x11, "control": 0x11, "alt": 0x12, "shift": 0x10,
             "escape": 0x1B, "esc": 0x1B}
STOP_EVENT = threading.Event()
_STOP_HANDLE = [None]


def arm_stop_key():
    """Start listening for STOP_KEY (only listens - the key still reaches
    other apps). A single press is caught even between polls."""
    STOP_EVENT.clear()
    disarm_stop_key()
    try:
        _STOP_HANDLE[0] = keyboard.add_hotkey(STOP_KEY, STOP_EVENT.set, suppress=False)
    except Exception as exc:
        note(f"Couldn't listen for the stop key {key_label(STOP_KEY)} ({exc}); "
             "it is still checked while typing.", "warn")


def disarm_stop_key():
    if _STOP_HANDLE[0] is not None:
        try:
            keyboard.remove_hotkey(_STOP_HANDLE[0])
        except Exception:
            pass
        _STOP_HANDLE[0] = None


def stop_pressed():
    if STOP_EVENT.is_set():
        return True
    try:
        if keyboard.is_pressed(STOP_KEY):
            return True
    except Exception:
        pass
    # Backup for Windows: read the physical key state directly.
    vks = [_STOP_VKS.get(p) for p in _hotkey_parts(STOP_KEY)]
    return WINDOWS and bool(vks) and None not in vks and all(key_is_down(v) for v in vks)


# ============================================================
# FIREFOX / SELENIUM BACKEND
# ============================================================


def find_geckodriver():
    """Locate geckodriver on PATH or in common install locations."""
    found = shutil.which("geckodriver")
    if found:
        return found
    candidates = [
        r"C:\Program Files\geckodriver.exe",
        r"C:\Program Files (x86)\geckodriver.exe",
        r"C:\geckodriver.exe",
        str(Path.home() / "geckodriver.exe"),
        str(Path(__file__).parent / "geckodriver.exe"),
        str(Path(__file__).parent / "geckodriver"),
        "/usr/local/bin/geckodriver",
        "/usr/bin/geckodriver",
        "/opt/homebrew/bin/geckodriver",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


def is_firefox_running():
    """Is any firefox process running?"""
    try:
        if WINDOWS:
            result = subprocess.run(
                ["tasklist", "/FI", "IMAGENAME eq firefox.exe", "/NH"],
                capture_output=True, text=True, timeout=5,
            )
            return "firefox.exe" in result.stdout.lower()
        else:
            result = subprocess.run(["pgrep", "-x", "firefox"], capture_output=True, text=True)
            return result.returncode == 0
    except Exception:
        return False


def kill_firefox():
    """Force-close every Firefox process. Returns True if none are running
    after the attempt."""
    try:
        if WINDOWS:
            subprocess.run(["taskkill", "/IM", "firefox.exe", "/F"],
                           capture_output=True, check=False)
        else:
            subprocess.run(["pkill", "-x", "firefox"], check=False)
    except Exception:
        pass
    for _ in range(20):
        if not is_firefox_running():
            return True
        sleep(0.5)
    return not is_firefox_running()


# What is NOT copied out of the real profile into the temporary one.
#
# The copy only needs your Google cookies (cookies.sqlite) so Docs opens
# signed in.  Everything below is left behind on purpose:
#
#   Firefox Account / Sync sign-in  (signedInUser.json, weave/)
#       CRITICAL.  The temporary Firefox runs with Mozilla's automation
#       preferences (password saving off, blank new tab, Safe Browsing off).
#       If the copy were signed into your Firefox Account, Sync would upload
#       those values and your OTHER profiles would download them.  Without
#       the sign-in file the copy is not signed in, so it cannot sync.
#
#   Saved passwords  (logins.json, key4.db, ...)
#       Not needed -- Google sign-in lives in cookies -- and leaving them out
#       means a leftover temp folder can never contain your passwords.
#
#   Locks, caches, crash data
#       Locks would stop the copy opening; the rest is just size.
_PROFILE_SKIP_DIRS = {
    "cache2", "startupCache", "shader-cache", "thumbnails",
    "minidumps", "crashes", "safebrowsing", "settings",
    "weave",                               # Sync state
}
_PROFILE_SKIP_FILES = {
    "parent.lock", ".parentlock", "lock",
    "signedInUser.json",                   # Firefox Account / Sync sign-in
    "logins.json", "logins-backup.json",   # saved passwords
    "key4.db", "key3.db", "signons.sqlite",
    "user.js",                             # never inherit stale overrides
}

# Prefix every temporary profile uses.  launch_firefox_driver() refuses to
# launch anything that is not one of these, so a real profile can never be
# handed to geckodriver by mistake.
_PROFILE_COPY_PREFIX = "dripwriter-prof-"


# Google editor paths that take a /u/<n>/ account segment.
_GOOGLE_EDITORS = {"document", "spreadsheets", "presentation",
                   "drawings", "forms", "file"}


_ACCOUNT_INDEX_UNSET = object()


def apply_google_account_index(url, index=_ACCOUNT_INDEX_UNSET):
    """Force a Google Docs link to open as a specific signed-in account.

    Google numbers the accounts in a browser profile: /u/0/ is the one you
    signed in with first, /u/1/ the next, and so on.  A link without that
    segment opens as whichever account is the default, which may not be the
    one that has access to the document.

    Given any of these, with index 1:
        .../document/d/FILEID/edit?tab=t.0#heading=h.abc
        .../document/u/3/d/FILEID/edit          (wrong account -> corrected)
        .../u/3/document/d/FILEID/edit          (older link shape)
    this returns:
        .../document/u/1/d/FILEID/edit?tab=t.0#heading=h.abc

    The query string and the #heading fragment are preserved untouched.
    Non-Google URLs, and index=None, are returned unchanged.
    """
    if index is _ACCOUNT_INDEX_UNSET:
        index = FIREFOX_ACCOUNT_INDEX
    if index is None or str(index).strip() == "":
        return url
    try:
        index = int(index)
    except (TypeError, ValueError):
        return url

    try:
        from urllib.parse import urlsplit, urlunsplit
        parts = urlsplit(url)
    except Exception:
        return url

    if "google." not in (parts.netloc or "").lower():
        return url

    segments = [s for s in parts.path.split("/") if s != ""]

    # Drop any account segment the link already carries, wherever it sits.
    cleaned = []
    i = 0
    while i < len(segments):
        if (segments[i] == "u" and i + 1 < len(segments)
                and segments[i + 1].isdigit()):
            i += 2
            continue
        cleaned.append(segments[i])
        i += 1

    # Re-insert it directly after the editor segment (/document/u/1/d/...).
    placed = False
    for pos, segment in enumerate(cleaned):
        if segment in _GOOGLE_EDITORS:
            cleaned[pos + 1:pos + 1] = ["u", str(index)]
            placed = True
            break
    if not placed:
        cleaned[0:0] = ["u", str(index)]

    new_path = "/" + "/".join(cleaned)
    if parts.path.endswith("/") and not new_path.endswith("/"):
        new_path += "/"
    return urlunsplit((parts.scheme, parts.netloc, new_path,
                       parts.query, parts.fragment))


def is_dripwriter_profile_copy(path):
    """True only for a temporary profile this script created."""
    import tempfile
    try:
        path = Path(path).resolve()
        temp_root = Path(tempfile.gettempdir()).resolve()
    except Exception:
        return False
    return (path.name.startswith(_PROFILE_COPY_PREFIX)
            and path.parent == temp_root)


def cleanup_stale_profile_copies():
    """Delete temp profiles left behind by runs that crashed or were killed.

    They hold Google cookies, so they shouldn't sit around in Temp.
    """
    import tempfile
    try:
        for leftover in Path(tempfile.gettempdir()).glob(_PROFILE_COPY_PREFIX + "*"):
            if leftover.is_dir() and leftover != FIREFOX_PROFILE_COPY:
                shutil.rmtree(leftover, ignore_errors=True)
    except Exception:
        pass


def copy_firefox_profile(src):
    """Copy a profile to a temp dir so we can launch it while the original
    stays open in your normal Firefox.

    The source profile is only ever READ.  Only what Docs needs comes along
    (cookies, site storage); the Firefox Account sign-in, saved passwords,
    locks and caches are left behind -- see _PROFILE_SKIP_FILES for why the
    Firefox Account part matters.
    """
    import tempfile
    dest = Path(tempfile.mkdtemp(prefix=_PROFILE_COPY_PREFIX))

    def ignore(directory, names):
        skipped = set()
        for name in names:
            if name in _PROFILE_SKIP_FILES:
                skipped.add(name)
            elif name in _PROFILE_SKIP_DIRS and (Path(directory) / name).is_dir():
                skipped.add(name)
        return skipped

    shutil.copytree(src, dest, ignore=ignore, dirs_exist_ok=True)
    return dest


def launch_firefox_driver(profile_dir, headless=None):
    """Let geckodriver launch Firefox itself, pointed at *profile_dir*.

    This replaces the old "we launch Firefox, then attach with
    --connect-existing" approach, which had two fatal problems:

      1. Launching `firefox -P "Firefox 2"` while another Firefox was
         running did NOT open that profile.  Firefox's remoting handed the
         command line to the already-running instance, which just opened a
         new window in ITS OWN profile and ignored -P (bugzilla 1367743,
         "just opens a new window in the same instance, using the currently
         open profile").  So the profile we wrote prefs into was never the
         profile that ran.
      2. With --connect-existing, geckodriver never creates a profile, so it
         never applies its recommended prefs -- including the one that fixes
         background typing -- and every options.set_preference() call was
         silently discarded.

    Letting geckodriver launch Firefox fixes both: it passes an absolute
    -profile path (no remoting ambiguity) and applies focusmanager.testmode
    itself.  We set the prefs explicitly too, so it does not matter which
    geckodriver version is installed.
    """
    global FIREFOX_DRIVER, GECKODRIVER_PATH
    if not SELENIUM_AVAILABLE:
        print("Selenium is not installed. Run: python -m pip install selenium")
        return False
    if GECKODRIVER_PATH is None:
        GECKODRIVER_PATH = find_geckodriver()

    headless = FIREFOX_HEADLESS if headless is None else headless

    # HARD GUARD.  geckodriver writes its automation preferences into whatever
    # profile it is given.  Only ever hand it a temporary copy we made, never
    # a real profile, no matter how this function is called.
    direct = FIREFOX_DIRECT_PROFILE is not None and \
        Path(profile_dir).resolve() == Path(FIREFOX_DIRECT_PROFILE).resolve() and \
        restore_folder(profile_dir).exists()           # only once its settings are saved
    if not direct and not is_dripwriter_profile_copy(profile_dir):
        print("REFUSING to launch: that is not a temporary profile copy.")
        print(f"  {profile_dir}")
        print("  Automation would write test settings into it. Nothing was done.")
        return False

    options = FirefoxOptions()
    options.add_argument("-profile")
    options.add_argument(str(profile_dir))
    if headless:
        options.add_argument("-headless")
    # These DO take effect now that geckodriver owns the launch.
    for key, value in FIREFOX_QUICK_EXIT_PREFS.items():
        options.set_preference(key, value)
    for key, value in FIREFOX_BACKGROUND_PREFS.items():
        options.set_preference(key, value)
    # Belt and braces: even if a Firefox Account sign-in somehow reached the
    # copy, make sure it can never sync anything to your other profiles.
    for key, value in FIREFOX_NO_SYNC_PREFS.items():
        options.set_preference(key, value)

    # If geckodriver isn't on PATH, leave executable_path unset so Selenium
    # Manager (Selenium 4.6+) downloads a matching geckodriver by itself.
    kwargs = {}
    if GECKODRIVER_PATH:
        kwargs["executable_path"] = GECKODRIVER_PATH
    else:
        print("  (geckodriver not on PATH — Selenium Manager will fetch it)")

    try:
        service = FirefoxService(**kwargs)
        FIREFOX_DRIVER = webdriver.Firefox(service=service, options=options)
        return True
    except Exception as exc:
        print(f"Could not launch Firefox: {exc}")
        print("If this mentions geckodriver, update Selenium:")
        print("  python -m pip install -U selenium")
        FIREFOX_DRIVER = None
        return False


# ============================================================
# BACKGROUND-TYPING PREFS  (the actual fix)
# ============================================================
#
# Why this exists
# ---------------
# Gecko has two separate notions of focus:
#   * the OS window focus, and
#   * nsFocusManager's internal "active window" + "focused element".
#
# When Windows tells Firefox its window was lowered (another window came on
# top), nsFocusManager::WindowLowered() clears the active window and fires a
# blur.  Google Docs captures keystrokes on a hidden iframe
# (iframe.docs-texteventtarget-iframe); once the focus manager drops the
# focused element, WebDriver keystrokes no longer route to that iframe, so
# typing stops.  It resumes the instant you click back, because the focus
# manager restores the stored focus.  No amount of JavaScript can fix this:
# overriding document.hasFocus() does not put the focused element back.
#
# Gecko ships a pref for precisely this.  geckodriver sets it by default,
# with this comment in testing/geckodriver/src/prefs.rs:
#
#     // Allow the application to have focus even it runs in the background
#     ("focusmanager.testmode", Pref::new(true)),
#
# With focusmanager.testmode = true, WindowLowered() skips lowering the
# window, so the active state and the focused element survive (Firefox 63+,
# bugzilla 1489967: "Keep active state when Firefox is moved to background
# and focusmanager test mode is enabled").
#
# These prefs are passed to geckodriver, which applies them to the temporary
# profile COPY it launches.  Nothing is ever written to one of your real
# Firefox profiles.
#
# (An earlier version did write a user.js into the real profile and started
# Firefox with --marionette.  Don't do that: Firefox applies a block of
# automation "recommended preferences" when it runs under Marionette, and
# they can persist in the profile afterwards -- disabling password autofill,
# blanking the homepage and turning off Safe Browsing.  fox_repair.py undoes
# that damage if it was ever done.)

FIREFOX_BACKGROUND_PREFS = {
    # THE fix: keep Gecko's focus state when the window is backgrounded.
    "focusmanager.testmode": True,

    # Don't pause/throttle the tab when the window is covered or occluded.
    "widget.windows.window_occlusion_tracking.enabled": False,
    "dom.min_background_timeout_value": 4,
    "dom.min_background_timeout_value_without_budget_throttling": 4,
    "dom.timeout.enable_budget_timer_throttling": False,
    "dom.suspend_inactive.enabled": False,
    "dom.animations.offscreen-throttling": False,
}

# Make closing Firefox quick: no "leave page?" holds, no disk cache to
# flush, no telemetry to send on the way out.
FIREFOX_QUICK_EXIT_PREFS = {
    "dom.disable_beforeunload": True,
    "browser.cache.disk.enable": False,
    "browser.sessionstore.interval": 600000,
    "toolkit.telemetry.enabled": False,
    "datareporting.healthreport.uploadEnabled": False,
    "datareporting.policy.dataSubmissionEnabled": False,
}

# Applied only to the temporary copy.  Firefox Sync carries exactly the
# settings automation changes (signon.rememberSignons, signon.autofillForms,
# browser.newtabpage.enabled, browser.safebrowsing.*, browser.startup.page)
# between every profile signed into the same Firefox Account -- see the
# services.sync.prefs.sync.* list in browser/app/profile/firefox.js.  The copy
# must never sync, or it would push automation values to your real profiles.
FIREFOX_NO_SYNC_PREFS = {
    "identity.fxaccounts.enabled": False,
    "services.sync.engine.prefs": False,
    "services.sync.engine.passwords": False,
    "services.sync.engine.bookmarks": False,
    "services.sync.engine.history": False,
    "services.sync.engine.tabs": False,
    "services.sync.engine.addons": False,
    "services.sync.engine.addresses": False,
    "services.sync.engine.creditcards": False,
    "services.sync.autoconnect": False,
}

def firefox_profiles_ini():
    """Return the Path to Firefox's profiles.ini, or None."""
    if WINDOWS:
        base = Path(os.environ.get("APPDATA", "")) / "Mozilla" / "Firefox"
    elif MAC:
        base = Path.home() / "Library" / "Application Support" / "Firefox"
    else:
        base = Path.home() / ".mozilla" / "firefox"
    ini = base / "profiles.ini"
    return ini if ini.is_file() else None


def find_firefox_profile_dir(profile_name):
    """Look up a named Firefox profile's directory via profiles.ini."""
    ini_path = firefox_profiles_ini()
    if ini_path is None:
        return None
    parser = configparser.ConfigParser()
    try:
        parser.read(ini_path, encoding="utf-8")
    except Exception:
        return None

    root = ini_path.parent
    for section in parser.sections():
        if not section.lower().startswith("profile"):
            continue
        if parser.get(section, "Name", fallback=None) != profile_name:
            continue
        rel_path = parser.get(section, "Path", fallback=None)
        if not rel_path:
            return None
        is_relative = parser.get(section, "IsRelative", fallback="1").strip() == "1"
        # profiles.ini always stores Path with forward slashes
        path = (root / rel_path.replace("/", os.sep)) if is_relative else Path(rel_path)
        return path if path.is_dir() else None
    return None


def firefox_runtime_report(driver):
    """Report what Firefox is ACTUALLY running: version, headless, the real
    profile directory, and whether the background-typing pref is live.

    The profile path matters because launching `firefox -P <name>` while
    another Firefox is open can silently open a DIFFERENT profile.  Reading
    it back is the only way to be sure.
    """
    info = {"version": None, "headless": None, "profile": None,
            "testmode": None, "error": None}

    try:
        driver.set_context("chrome")
    except Exception as exc:
        info["error"] = f"chrome context unavailable: {type(exc).__name__}"
        _runtime_report_fallback(driver, info)
        return info

    probes = {
        "version": "return Services.appinfo.version;",
        "headless": "return Services.appinfo.headless;",
        # Ci is not always defined in the chrome sandbox; use the string form.
        "profile": "return Services.dirsvc.get('ProfD', "
                   "Components.interfaces.nsIFile).path;",
        "testmode": "return Services.prefs.getBoolPref("
                    "'focusmanager.testmode', false);",
    }
    for key, script in probes.items():
        try:
            info[key] = driver.execute_script(script)
        except Exception as exc:
            if info["error"] is None:
                info["error"] = f"{key}: {type(exc).__name__}"

    try:
        driver.set_context("content")
    except Exception:
        pass

    if info["version"] is None:
        _runtime_report_fallback(driver, info)
    return info


def _runtime_report_fallback(driver, info):
    """If the chrome context is unavailable, get what we can from content."""
    try:
        ua = driver.execute_script("return navigator.userAgent;") or ""
        marker = "Firefox/"
        if marker in ua:
            info["version"] = ua.split(marker, 1)[1].split(" ")[0] + " (from UA)"
    except Exception:
        pass


# ------------------------------------------------------------
# Opening the real profile directly (FIREFOX_USE_PROFILE_DIRECTLY)
# ------------------------------------------------------------
# Running Firefox for typing changes some settings (background typing,
# Selenium's own prefs), its open tabs and window sizes.  These are saved
# first and put back afterwards.  The Firefox Account sign-in is moved out
# for the run, so Sync can't send the typing settings to your other
# devices, and moved back at the end.  Cookies (the Google login) are NOT
# put back: keeping Google's newest login is the whole point.
_RESTORE_FILES = ["prefs.js", "user.js", "user.js.bak", "xulstore.json",
                  "sessionstore.jsonlz4", "signedInUser.json"]
_RESTORE_DIRS = ["sessionstore-backups", "weave"]
_MOVE_OUT = {"signedInUser.json"}          # taken out during the run, not just copied


def restore_folder(profile_dir):
    """Where the saved settings go: next to the profile, in Profiles."""
    return Path(profile_dir).parent / f"dripwriter-restore-{Path(profile_dir).name}"


def profile_in_use(profile_dir):
    """Is a Firefox running on this profile? (It holds parent.lock.)"""
    lock = Path(profile_dir) / "parent.lock"
    if not WINDOWS:
        return (Path(profile_dir) / "lock").is_symlink()
    if not lock.exists():
        return False
    try:
        with open(lock, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def firefox_main_processes():
    """[(pid, command line)] of Firefox's main processes (not its tabs)."""
    if not WINDOWS:
        return []
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-CimInstance Win32_Process -Filter \"name='firefox.exe'\" | "
             "Select-Object ProcessId,CommandLine | ConvertTo-Json -Compress"],
            capture_output=True, text=True, timeout=20).stdout.strip()
        rows = json.loads(out) if out else []
        rows = [rows] if isinstance(rows, dict) else rows
        return [(r["ProcessId"], r.get("CommandLine") or "") for r in rows
                if "-contentproc" not in (r.get("CommandLine") or "")]
    except Exception:
        return []


def close_profile_firefox(profile_dir, profile_name):
    """Close the Firefox that has this profile open (like clicking X), so
    DripWriter can open it.  True when it's closed."""
    if not profile_in_use(profile_dir):
        return True
    mains = firefox_main_processes()
    want = (profile_name.lower(), str(profile_dir).lower(), Path(profile_dir).name.lower())
    mine = [pid for pid, cmd in mains if any(w in cmd.lower() for w in want)]
    if not mine and len(mains) == 1:
        mine = [mains[0][0]]              # only one Firefox running: that's it
    if mine:
        step(f"Closing {profile_name} so DripWriter can open it...")
        for pid in mine:
            subprocess.run(["taskkill", "/PID", str(pid)], capture_output=True, check=False)
        for _ in range(50):
            sleep(0.5)
            if not profile_in_use(profile_dir):
                sleep(1.0)                # let it finish saving
                return True
    while profile_in_use(profile_dir):
        print(paint(f"  Please close {profile_name} (menu > Exit), then press Enter.", "warn"))
        if ask("  Enter = it's closed, q = cancel: ").lower() == "q":
            return False
    return True


def save_profile_settings(profile_dir):
    """Save what the run changes; move the Firefox Account sign-in out."""
    profile_dir = Path(profile_dir)
    keep = restore_folder(profile_dir)
    if keep.exists():
        return                            # an earlier save is still waiting to go back
    keep.mkdir(parents=True)
    had = {}
    for name in _RESTORE_FILES:
        src = profile_dir / name
        had[name] = src.is_file()
        if had[name]:
            shutil.copy2(src, keep / name)
    for name in _RESTORE_DIRS:
        src = profile_dir / name
        had[name] = src.is_dir()
        if had[name]:
            shutil.copytree(src, keep / name)
    (keep / "saved.json").write_text(json.dumps(had), encoding="utf-8")
    for name in _MOVE_OUT:
        if had.get(name):
            (profile_dir / name).unlink()


def restore_profile_settings(profile_dir, quiet=False):
    """Put back everything save_profile_settings() saved.  Waits for
    Firefox to let go of the profile.  True when done (or nothing to do)."""
    profile_dir = Path(profile_dir)
    keep = restore_folder(profile_dir)
    if not keep.exists():
        return True
    for _ in range(150):
        if not profile_in_use(profile_dir):
            break
        sleep(0.2)
    else:
        if not quiet:
            note(f"Firefox is still using '{FIREFOX_PROFILE_NAME}', so its settings "
                 "weren't put back yet. They will be the next time DripWriter starts.", "bad")
        return False
    try:
        had = json.loads((keep / "saved.json").read_text(encoding="utf-8"))
    except Exception:
        had = {}
    # Moved back, not copied: the saved folder sits next to the profile, so
    # this is instant.
    for name in _RESTORE_FILES:
        dst = profile_dir / name
        if had.get(name):
            os.replace(keep / name, dst)
        elif name in had and dst.exists():
            dst.unlink()                  # wasn't there before the run
    for name in _RESTORE_DIRS:
        dst = profile_dir / name
        if name in had:
            shutil.rmtree(dst, ignore_errors=True)
            if had[name]:
                os.replace(keep / name, dst)
    shutil.rmtree(keep, ignore_errors=True)
    return True


def restore_leftover_profile_settings():
    """A run that was killed before it could put the settings back: do it now."""
    profile = find_firefox_profile_dir(FIREFOX_PROFILE_NAME)
    if profile is None or not restore_folder(profile).exists():
        return
    if profile_in_use(profile):
        if not close_profile_firefox(profile, FIREFOX_PROFILE_NAME):
            return
    if restore_profile_settings(profile, quiet=True):
        print(paint(f"  Put back the '{FIREFOX_PROFILE_NAME}' settings from an earlier run "
                    "that didn't finish.", "good"))


def shutdown_firefox():
    """Close the hidden Firefox quickly: leave the Google Doc first (Docs
    finishes saving), ask Firefox to quit, and if it hasn't within a few
    seconds, close its window the normal way, then force it."""
    global FIREFOX_DRIVER
    drv = FIREFOX_DRIVER
    if drv is None:
        return
    FIREFOX_DRIVER = None
    try:
        drv.set_page_load_timeout(5)
        drv.get("about:blank")
    except Exception:
        pass
    import threading
    quitter = threading.Thread(target=lambda: _quiet(drv.quit), daemon=True)
    quitter.start()
    quitter.join(8.0)
    if not quitter.is_alive():
        return
    profile = FIREFOX_DIRECT_PROFILE or FIREFOX_PROFILE_COPY
    if not (WINDOWS and profile):
        quitter.join(10.0)
        return
    want = str(profile).lower()
    pids = [pid for pid, cmd in firefox_main_processes() if want in cmd.lower()]
    for force in (False, True):
        for pid in pids:
            subprocess.run(["taskkill", "/PID", str(pid), "/T"] + (["/F"] if force else []),
                           capture_output=True, check=False)
        for _ in range(20):
            if not profile_in_use(profile):
                return
            sleep(0.2)


def _quiet(fn):
    try:
        fn()
    except Exception:
        pass


def cleanup_firefox_profile_copy():
    """Delete the temporary profile copy, or put the real profile's
    settings back, whichever this run used."""
    global FIREFOX_PROFILE_COPY, FIREFOX_DIRECT_PROFILE
    if FIREFOX_PROFILE_COPY:
        shutil.rmtree(FIREFOX_PROFILE_COPY, ignore_errors=True)
        FIREFOX_PROFILE_COPY = None
    if FIREFOX_DIRECT_PROFILE:
        if restore_profile_settings(FIREFOX_DIRECT_PROFILE):
            FIREFOX_DIRECT_PROFILE = None


def list_firefox_tabs(driver):
    """Return [(handle, title, url)] for every open tab."""
    tabs = []
    try:
        current = driver.current_window_handle
    except Exception:
        current = None
    for h in driver.window_handles:
        try:
            driver.switch_to.window(h)
            tabs.append((h, driver.title, driver.current_url))
        except Exception:
            tabs.append((h, "?", "?"))
    if current is not None:
        try:
            driver.switch_to.window(current)
        except Exception:
            pass
    return tabs


def focus_google_docs_tab(driver):
    """Switch to a tab that looks like Google Docs. Returns True if found."""
    for h, title, url in list_firefox_tabs(driver):
        if "docs.google.com" in url or "Google Docs" in title:
            driver.switch_to.window(h)
            print(f"Switched to Google Docs tab: {title[:70]!r}")
            return True
    return False


def firefox_click_body(driver):
    """Click inside the Google Docs editor so the cursor is active."""
    # Google Docs' editable area is inside a specific element; try several
    # selectors from most-specific to most-generic.
    selectors = [
        "div.kix-appview-editor",           # main Docs editor pane
        "div.kix-page",                     # a page inside the editor
        "canvas.kix-canvas-tile-content",   # canvas-based editor (newer Docs)
        "iframe.docs-texteventtarget",      # hidden event-capture iframe
        "body",                             # fallback
    ]
    for sel in selectors:
        try:
            elem = driver.find_element("css selector", sel)
            ActionChains(driver).move_to_element(elem).click().perform()
            return
        except Exception:
            continue
    note("Could not auto-focus the editor - click inside the Doc yourself.", "warn")
    print("  [Could not auto-focus the editor — click inside the Doc yourself.]")


_EDITOR_FOCUS_JS = """
var ae = document.activeElement;
if (!ae) return 'none';
if (ae.tagName === 'IFRAME' && (ae.className || '').indexOf('docs-texteventtarget') !== -1) return 'editor';
return (ae.tagName || '?') + '.' + (ae.className || '');
"""


def firefox_focus_editor(driver):
    """Make sure keystrokes will land in the Google Doc: Docs takes typing
    through a hidden iframe, which has focus once the cursor is in the page.
    If it doesn't, press Escape (closes any popup) and click into the page.
    Returns True when the editor has focus."""
    for attempt in range(3):
        try:
            if driver.execute_script(_EDITOR_FOCUS_JS) == "editor":
                return True
        except Exception:
            pass
        try:
            if attempt:
                ActionChains(driver).send_keys(Keys.ESCAPE).perform()
                sleep(0.5)
        except Exception:
            pass
        firefox_click_body(driver)
        sleep(1.0)
    try:
        return driver.execute_script(_EDITOR_FOCUS_JS) == "editor"
    except Exception:
        return False


SCREENSHOT_DIR = Path(__file__).with_name("tempscreenshots")
_OLD_VIEW_FILE = Path(__file__).with_name("firefox_view.png")   # older versions saved this


def clean_screenshots():
    """At start: empty tempscreenshots and remove the old firefox_view.png."""
    try:
        if _OLD_VIEW_FILE.exists():
            _OLD_VIEW_FILE.unlink()
        if SCREENSHOT_DIR.is_dir():
            for f in SCREENSHOT_DIR.glob("*.png"):
                f.unlink()
    except OSError:
        pass


def take_screenshot():
    """Save what the hidden Firefox shows into tempscreenshots and open it.
    Only happens when you press v in the DripWriter window."""
    if INPUT_BACKEND != "firefox" or FIREFOX_DRIVER is None:
        return None
    try:
        SCREENSHOT_DIR.mkdir(exist_ok=True)
        path = SCREENSHOT_DIR / f"firefox_{datetime.datetime.now():%H-%M-%S}.png"
        if not FIREFOX_DRIVER.save_screenshot(str(path)):
            raise OSError("Firefox didn't return a picture")
    except Exception as exc:
        flash(f"Couldn't take a screenshot: {exc}", "bad")
        return None
    try:
        if WINDOWS:
            os.startfile(str(path))
        elif MAC:
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass
    flash(f"Screenshot saved: {SCREENSHOT_DIR.name}{os.sep}{path.name}", "ok")
    return path


def poll_console_keys():
    """Read keys typed into the DripWriter window itself (not other apps)
    while it's busy. v = take a screenshot of the hidden Firefox."""
    if not WINDOWS:
        return
    try:
        import msvcrt
    except ImportError:
        return
    while msvcrt.kbhit():
        ch = msvcrt.getwch()
        if ch in ("\x00", "\xe0"):        # arrow/function keys come as two parts
            msvcrt.getwch()
            continue
        if ch.lower() == "v" and INPUT_BACKEND == "firefox":
            path = take_screenshot()
            if path and RUN:
                RUN["Screenshot"] = f"{SCREENSHOT_DIR.name}{os.sep}{path.name}"
                FLASH.clear()            # the Run row shows it instead
                if LIVE_STATUS:
                    screen()
                    _run_hint()


# ---------- Pictures ----------

def prepare_image(img):
    """Picture bytes ready for Google Docs: PNG/JPEG/GIF, sized so it appears
    as large as in the DOCX (Docs places pictures at 96 pixels per inch).
    Returns (bytes, mime, name) or None if the format can't be used."""
    data, mime = img["data"], (img.get("mime") or "").lower()
    name = img.get("name") or "picture.png"
    try:
        from PIL import Image
    except ImportError:
        Image = None
    if Image is None:
        if mime in ("image/png", "image/jpeg", "image/gif"):
            return data, mime, name
        return None
    try:
        pic = Image.open(io.BytesIO(data))
        pic.load()
    except Exception:
        return (data, mime, name) if mime in ("image/png", "image/jpeg", "image/gif") else None
    if img.get("cx") and img.get("cy"):
        w, h = round(img["cx"] / 9525), round(img["cy"] / 9525)   # EMU -> px at 96 dpi
        # Docs fits anything wider than the page to the page width by itself
        # (keeping full detail), so only pictures meant to be smaller than
        # the page are shrunk to their size in the DOCX.
        if 0 < w < 600 and w < pic.width and 0 < h:
            pic = pic.resize((w, h), Image.LANCZOS)

    if pic.size == Image.open(io.BytesIO(data)).size and mime in ("image/png", "image/jpeg", "image/gif"):
        return data, mime, name                  # already fine: send the original
    out = io.BytesIO()
    if mime == "image/jpeg" and pic.mode in ("RGB", "L"):
        pic.save(out, "JPEG", quality=92)
        return out.getvalue(), "image/jpeg", name.rsplit(".", 1)[0] + ".jpg"
    if pic.mode not in ("RGB", "RGBA", "L", "LA", "P"):
        pic = pic.convert("RGBA")
    pic.save(out, "PNG")
    return out.getvalue(), "image/png", name.rsplit(".", 1)[0] + ".png"


# Catch the upload box Docs creates for Insert > Image > Upload from computer,
# instead of letting it open a file window.
_IMG_HOOK_JS = """
if (!window.__dwHooked) {
  window.__dwHooked = true;
  const orig = HTMLInputElement.prototype.click;
  HTMLInputElement.prototype.click = function () {
    if (this.type === 'file' && window.__dwCatch) { window.__dwInputs.push(this); return; }
    return orig.apply(this, arguments);
  };
  if (HTMLInputElement.prototype.showPicker) {
    const origPick = HTMLInputElement.prototype.showPicker;
    HTMLInputElement.prototype.showPicker = function () {
      if (this.type === 'file' && window.__dwCatch) { window.__dwInputs.push(this); return; }
      return origPick.apply(this, arguments);
    };
  }
  document.addEventListener('click', e => {
    const t = e.target;
    if (window.__dwCatch && t && t.tagName === 'INPUT' && t.type === 'file') {
      e.preventDefault(); window.__dwInputs.push(t);
    }
  }, true);
}
window.__dwInputs = [];
window.__dwCatch = true;
"""

# Hand the picture to that upload box, as if it had been chosen in the window.
_IMG_FEED_JS = """
const done = arguments[arguments.length - 1];
try {
  const input = window.__dwInputs[window.__dwInputs.length - 1];
  const bin = atob(arguments[0]);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const file = new File([bytes], arguments[1], {type: arguments[2]});
  const dt = new DataTransfer();
  dt.items.add(file);
  input.files = dt.files;
  input.dispatchEvent(new Event('change', {bubbles: true}));
  window.__dwCatch = false;
  done(true);
} catch (e) { window.__dwCatch = false; done(String(e)); }
"""

_MENU_ITEM_JS = """
const re = new RegExp(arguments[0], 'i');
return [...document.querySelectorAll('.goog-menuitem')]
  .find(e => e.offsetParent && re.test((e.innerText || '').trim())) || null;
"""

_IMG_COUNT_JS = """
return document.querySelectorAll('.kix-embeddedobject-image, .kix-canvas-tile-content image, ' +
                                  'img[src*="googleusercontent"]').length;
"""


_SAVED_PICTURES_JS = """
const done = arguments[arguments.length - 1];
fetch(location.href.replace(/\\/(edit|view)([?#].*)?$/, '/mobilebasic'), {credentials: 'include'})
  .then(r => r.text())
  .then(t => { const i = t.indexOf('doc-content'); done(i < 0 ? -1 : (t.slice(i).match(/<img/g) || []).length); })
  .catch(() => done(-1));
"""

_REFOCUS_EDITOR_JS = """
const f = document.querySelector('iframe.docs-texteventtarget-iframe');
if (!f) return false;
f.focus();
try { (f.contentDocument.querySelector('[contenteditable]') || f.contentDocument.body).focus(); } catch (e) {}
return true;
"""


def firefox_saved_pictures(drv):
    """How many pictures Google Docs' saved copy of the doc has (-1 = unknown)."""
    try:
        drv.set_script_timeout(30)
        return int(drv.execute_async_script(_SAVED_PICTURES_JS))
    except Exception:
        return -1


def firefox_back_to_editor(drv):
    """Make sure typing goes into the document again (not a menu), without
    clicking - so the cursor stays where it is. True when it does."""
    for attempt in range(4):
        try:
            if drv.execute_script(_EDITOR_FOCUS_JS) == "editor":
                return True
            if attempt < 2:
                ActionChains(drv).send_keys(Keys.ESCAPE).perform()
            else:
                drv.execute_script(_REFOCUS_EDITOR_JS)
        except Exception:
            pass
        sleep(0.4)
    return False


def firefox_wait_picture(drv, shown_before, saved_before, wait=None):
    """Wait until the new picture is really in: on the page, or in Docs'
    saved copy. Pictures upload in the background, so typing must not go
    on before this (or the picture lands in the middle of the next words)."""
    end = monotonic() + (wait or IMAGE_UPLOAD_WAIT)
    while monotonic() < end:
        sleep(1.0)
        try:
            if (drv.execute_script(_IMG_COUNT_JS) or 0) > shown_before:
                return True
        except Exception:
            pass
        if saved_before >= 0 and firefox_saved_pictures(drv) > saved_before:
            return True
    return False


def firefox_insert_image(data, name, mime):
    firefox_lock_pause(True)
    try:
        return _firefox_insert_image(data, name, mime)
    finally:
        firefox_lock_pause(False)


def _firefox_insert_image(data, name, mime):
    """Insert a picture at the cursor in the Google Doc (hidden Firefox):
    Insert > Image > Upload from computer, hand Docs the picture, check it
    really went in, then put focus back in the document."""
    import base64
    drv = FIREFOX_DRIVER
    payload = base64.b64encode(data).decode()
    saved_before = firefox_saved_pictures(drv)
    try:
        shown_before = drv.execute_script(_IMG_COUNT_JS) or 0
    except Exception:
        shown_before = 0
    problem = "unknown"
    for attempt in range(1, 4):
        try:
            firefox_back_to_editor(drv)                 # no menu left open from before
            drv.execute_script(_IMG_HOOK_JS)
            # Insert > Image > Upload from computer, with events sent straight
            # to the menu (a real click fails if anything covers the spot).
            firefox_menu("#docs-insert-menu", r"^Image\b", r"^Upload from computer")
            for _ in range(40):
                if drv.execute_script("return (window.__dwInputs || []).length"):
                    break
                sleep(0.1)
            else:
                raise RuntimeError("Docs didn't open its upload box")
            drv.set_script_timeout(60)
            result = drv.execute_async_script(_IMG_FEED_JS, payload, name, mime)
            if result is not True:
                raise RuntimeError(f"couldn't hand over the picture: {result}")
            # Handed over: Docs is uploading it. Never insert it again (a slow
            # upload would then land twice, and pull the cursor back up).
            went_in = firefox_wait_picture(drv, shown_before, saved_before)
            if not went_in:
                went_in = firefox_wait_picture(drv, shown_before, saved_before, wait=60.0)
            if not firefox_back_to_editor(drv):
                raise Stopped
            if not went_in:
                MISSING_PICTURES.append(f"{name} (handed to Docs, but it never showed up)")
                note(f"A picture ({name}) was handed to Docs but never showed up. Check its "
                     "line and insert it yourself if it's missing.", "warn")
                return False
            return True
        except Stopped:
            RUN["State"] = "Stopped - typing couldn't get back into the document after a picture"
            flash("After inserting a picture the document didn't take the typing focus back, so "
                  "typing stopped instead of going into a menu. Use Continue (4) to carry on.", "bad")
            raise
        except Exception as exc:
            problem = str(exc)
            try:
                drv.execute_script("window.__dwCatch = false;")
            except Exception:
                pass
            if not firefox_back_to_editor(drv):
                RUN["State"] = "Stopped - typing couldn't get back into the document"
                flash("A picture insert left a Docs menu in the way and the document wouldn't "
                      "take the typing focus back, so typing stopped. Use Continue (4).", "bad")
                raise Stopped
            # Inserted after all (only the check was slow)? Then don't add a second copy.
            if saved_before >= 0 and firefox_saved_pictures(drv) > saved_before:
                return True
            sleep(1.5)
    MISSING_PICTURES.append(f"{name} ({problem})")
    note(f"A picture ({name}) couldn't be inserted after 3 tries ({problem}). Its line was "
         "left empty - insert it there yourself.", "warn")
    return False


MISSING_PICTURES = []


def _clipboard_put_image(png, dib):
    """Windows clipboard: the picture as PNG (and as a bitmap if available)."""
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    for _ in range(20):
        if user32.OpenClipboard(None):
            break
        sleep(0.1)
    else:
        raise RuntimeError("the clipboard is busy")
    try:
        user32.EmptyClipboard()
        for fmt, blob in ((user32.RegisterClipboardFormatW("PNG"), png), (8, dib)):   # 8 = CF_DIB
            if not blob:
                continue
            handle = kernel32.GlobalAlloc(0x0002, len(blob))              # GMEM_MOVEABLE
            ptr = kernel32.GlobalLock(handle)
            ctypes.memmove(ptr, blob, len(blob))
            kernel32.GlobalUnlock(handle)
            user32.SetClipboardData(fmt, handle)
    finally:
        user32.CloseClipboard()


def windows_paste_image(data, name, mime):
    """Windows input: put the picture on the clipboard and press Ctrl+V."""
    try:
        png, dib = data, None
        try:
            from PIL import Image
            pic = Image.open(io.BytesIO(data))
            out = io.BytesIO()
            pic.save(out, "PNG")
            png = out.getvalue()
            out = io.BytesIO()
            pic.convert("RGB").save(out, "BMP")
            dib = out.getvalue()[14:]                 # BMP file minus its 14-byte header
        except Exception:
            if mime != "image/png":
                raise RuntimeError("Pillow is needed for this picture: py -m pip install pillow")
        _clipboard_put_image(png, dib)
        send("ctrl+v")
        wait(3.0)
        send("end")
        return True
    except Stopped:
        raise
    except Exception as exc:
        note(f"A picture ({name}) couldn't be pasted: {exc}. Its line was left empty.", "warn")
        return False


def insert_image(img):
    """Insert one picture from the DOCX at the cursor."""
    if PACE.dry:
        PACE.natural_delay(6.0)          # roughly how long an insert takes
        return
    check_stop()
    ready = prepare_image(img)
    if ready is None:
        note(f"A picture ({img.get('name')}) is in a format Google Docs can't take "
             "(install Pillow to convert it: py -m pip install pillow).", "warn")
        return
    data, mime, name = ready
    if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
        firefox_insert_image(data, name, mime)
    else:
        windows_paste_image(data, name, mime)


def firefox_inject_focus_lock(driver):
    """Trick Google Docs into believing the window always has focus.

    Google Docs checks focus through several channels:
      1. document.hasFocus()  — polled by Docs' editor loop
      2. Page Visibility API  — document.hidden / visibilityState
      3. 'blur' events on window, document, and the hidden text-event iframe
      4. 'visibilitychange' events on the document
      5. 'focusout' events on the editor and the hidden iframe

    We override ALL of these on both the main document AND inside Google Docs'
    hidden text-event iframe (docs-texteventtarget-iframe), which is where Docs
    actually captures keyboard input.

    Safe to call repeatedly (idempotent overrides + one-time event hooks).
    """
    script = r"""
    (function() {
        // Paused while DripWriter uses a Docs box (font search, link box,
        // picture upload): those need the real focus events to reset.
        function paused() {
            try { return !!window.top.__dwLockPaused; } catch (e) { return false; }
        }

        // ---------- helper: lock one document/window pair ----------
        function lockContext(doc, win, label) {
            // hasFocus() → always true (on the prototype so it covers all docs)
            if (doc.constructor && doc.constructor.prototype) {
                doc.constructor.prototype.hasFocus = function() { return true; };
            }
            // Also override the instance directly in case Docs caches the ref
            doc.hasFocus = function() { return true; };

            // Page Visibility API
            try {
                Object.defineProperty(doc, 'hidden', {
                    get: function() { return false; }, configurable: true
                });
            } catch(e) {}
            try {
                Object.defineProperty(doc, 'visibilityState', {
                    get: function() { return 'visible'; }, configurable: true
                });
            } catch(e) {}

            // One-time event captures
            var flag = '__dripwriterLock';
            if (!win[flag]) {
                win[flag] = true;

                // Swallow blur on window
                win.addEventListener('blur', function(e) {
                    if (paused()) return;
                    e.stopImmediatePropagation();
                    e.preventDefault();
                }, true);

                // Swallow focusout on document (Docs listens for this too)
                doc.addEventListener('focusout', function(e) {
                    if (paused()) return;
                    e.stopImmediatePropagation();
                    e.preventDefault();
                }, true);

                // Swallow visibilitychange
                doc.addEventListener('visibilitychange', function(e) {
                    if (paused()) return;
                    e.stopImmediatePropagation();
                    e.preventDefault();
                }, true);

                // Swallow blur on document
                doc.addEventListener('blur', function(e) {
                    if (paused()) return;
                    e.stopImmediatePropagation();
                }, true);

                console.log('[DripWriter] Focus lock active on ' + label);
            }
        }

        // ---------- lock the MAIN document ----------
        lockContext(document, window, 'main');

        // ---------- lock the hidden text-event iframe ----------
        var iframes = document.querySelectorAll(
            'iframe.docs-texteventtarget-iframe, iframe.docs-texteventtarget'
        );
        for (var i = 0; i < iframes.length; i++) {
            try {
                var idoc = iframes[i].contentDocument;
                var iwin = iframes[i].contentWindow;
                if (idoc && iwin) {
                    lockContext(idoc, iwin, 'iframe#' + i);
                }
            } catch(e) {
                // cross-origin — can't access, but shouldn't happen for same-origin Docs
            }
        }

        // ---------- also lock every future iframe Docs might create ----------
        if (!window.__dripwriterObserver) {
            window.__dripwriterObserver = new MutationObserver(function(mutations) {
                for (var m = 0; m < mutations.length; m++) {
                    for (var n = 0; n < mutations[m].addedNodes.length; n++) {
                        var node = mutations[m].addedNodes[n];
                        if (node.tagName === 'IFRAME' &&
                            (node.className || '').indexOf('docs-texteventtarget') !== -1) {
                            try {
                                var d = node.contentDocument, w = node.contentWindow;
                                if (d && w) lockContext(d, w, 'new-iframe');
                            } catch(e) {}
                        }
                    }
                }
            });
            window.__dripwriterObserver.observe(document.documentElement, {
                childList: true, subtree: true
            });
        }
    })();
    """
    try:
        driver.execute_script(script)
        _FOCUS_LOCK_LAST[0] = monotonic()
        return True
    except Exception as exc:
        note(f"Could not inject the focus lock: {exc}", "warn")
        print(f"  [Warning: could not inject focus lock: {exc}]")
        return False


def choose_input_backend():
    """Ask at launch which input path to use; Firefox is optional."""
    global INPUT_BACKEND, FIREFOX_DRIVER

    problem = None
    while True:
        screen()
        if problem:
            print(paint(f"  {problem}", "bad"))
            print()
        menu([("1", "Windows        types keystrokes into the window in front"),
              ("2", "Firefox        background typing into a Google Doc"
                    f"{' (headless)' if FIREFOX_HEADLESS else ''}")],
             title="Choose input method")
        choice = ask("Input [1/2, Enter = 1]: ").lower() or "1"
        if choice in {"1", "windows", "keystrokes", "w"}:
            INPUT_BACKEND = "windows"
            break
        if choice in {"2", "firefox", "f"}:
            if not SELENIUM_AVAILABLE:
                problem = "Selenium is not installed. Install it with: python -m pip install selenium"
                continue
            INPUT_BACKEND = "firefox"
            break
        problem = "Please enter 1 or 2."

    if INPUT_BACKEND != "firefox":
        status("Input", "Windows keystrokes")
        return

    status("Input", "Firefox (background" + (", headless)" if FIREFOX_HEADLESS else ")"))
    status("Profile", FIREFOX_PROFILE_NAME + (" (opened itself, put back at the end)"
                                              if FIREFOX_USE_PROFILE_DIRECTLY else " (copy)"))

    # ----------------------------------------------------------------
    # Firefox (Background)
    #
    # We let geckodriver launch Firefox against a COPY of the profile,
    # rather than launching Firefox ourselves and attaching.  See
    # launch_firefox_driver() for why the old approach could never work.
    # ----------------------------------------------------------------
    global FIREFOX_PROFILE_COPY, FIREFOX_DIRECT_PROFILE

    source_profile = find_firefox_profile_dir(FIREFOX_PROFILE_NAME)
    def fall_back(reason):
        global INPUT_BACKEND
        INPUT_BACKEND = "windows"
        status("Input", "Windows keystrokes (Firefox didn't start)")
        for label in ("Profile", "Doc", "Account"):
            status(label, None)
        note(reason + " Fell back to Windows keystrokes.", "bad")

    if source_profile is None:
        fall_back(f"No Firefox profile named {FIREFOX_PROFILE_NAME!r}. Check the exact "
                  "name in about:profiles and set FIREFOX_PROFILE_NAME at the top of "
                  "the script.")
        return

    doc_url = ask_doc_link()
    if not doc_url:
        fall_back("No Doc link given.")
        return

    screen()
    cleanup_stale_profile_copies()
    if FIREFOX_USE_PROFILE_DIRECTLY:
        if not close_profile_firefox(source_profile, FIREFOX_PROFILE_NAME):
            fall_back(f"'{FIREFOX_PROFILE_NAME}' is still open.")
            return
        try:
            restore_profile_settings(source_profile, quiet=True)   # an old save first
            step(f"Saving the '{FIREFOX_PROFILE_NAME}' settings (put back at the end)...")
            save_profile_settings(source_profile)
        except Exception as exc:
            fall_back(f"Could not save the Firefox settings: {exc}.")
            return
        FIREFOX_DIRECT_PROFILE = source_profile
        launch_dir = source_profile
    else:
        step(f"Copying the '{FIREFOX_PROFILE_NAME}' profile (so your own Firefox stays usable)...")
        try:
            FIREFOX_PROFILE_COPY = copy_firefox_profile(source_profile)
        except Exception as exc:
            fall_back(f"Could not copy the Firefox profile: {exc}.")
            return
        launch_dir = FIREFOX_PROFILE_COPY

    step("Launching Firefox" + (" (headless - no window)..." if FIREFOX_HEADLESS else "..."))
    if not launch_firefox_driver(launch_dir):
        cleanup_firefox_profile_copy()
        fall_back("Firefox could not be launched (details were shown while starting).")
        return

    driver = FIREFOX_DRIVER

    # Only worth mentioning if a visible Firefox could be covered.
    if not FIREFOX_HEADLESS and firefox_runtime_report(driver).get("testmode") is False:
        note("focusmanager.testmode is OFF, so typing may pause when Firefox is "
             "covered. Set FIREFOX_HEADLESS = True at the top of the script.", "bad")

    # --- open the doc; if it doesn't open, ask for another link ---
    while True:
        step("Opening the doc...")
        problem = open_google_doc(driver, doc_url)
        if problem is None:
            break
        flash(problem, "bad")
        screen()
        new_url = ask("Paste another Doc link (Enter = use this one anyway): ")
        if not new_url:
            break
        doc_url = new_url
        screen()

    try:
        firefox_click_body(driver)
    except Exception:
        pass
    firefox_inject_focus_lock(driver)


def choose_next_doc():
    """After a job: which Google Doc next? Enter keeps the same one."""
    screen()
    print("  Paste the link of the next Google Doc to type into.")
    print("  Press Enter to keep using the same doc.")
    print()
    url = ask("Doc link: ")
    while url:
        step("Opening the doc...")
        problem = open_google_doc(FIREFOX_DRIVER, url)
        if problem is None:
            try:
                firefox_click_body(FIREFOX_DRIVER)
            except Exception:
                pass
            firefox_inject_focus_lock(FIREFOX_DRIVER)
            return
        flash(problem, "bad")
        screen()
        url = ask("Paste another Doc link (Enter = keep the doc that was open): ")
    # Enter: make sure the doc that was open is still the one showing.


def ask_doc_link():
    """Ask for the Google Doc link (Enter = FIREFOX_DOC_URL from the settings)."""
    screen()
    print("  Paste the link of the Google Doc to type into.")
    print(f"  (It must already be signed in on the '{FIREFOX_PROFILE_NAME}' profile.)")
    default = FIREFOX_DOC_URL.strip()
    if default:
        print(f"  Press Enter to use: {shorten(default, _width() - 24)}")
    print()
    return ask("Doc link: ") or default


_ACCOUNT_LABEL_JS = """
const els = document.querySelectorAll('[aria-label]');
for (const e of els) {
  const label = e.getAttribute('aria-label') || '';
  if (/@[^\\s()]+\\.[^\\s()]+/.test(label) && /account|compte|konto|cuenta/i.test(label)) {
    return label;
  }
}
return null;
"""


def google_account_of_page(driver, tries=6):
    """The email (or, failing that, the name) of the Google account the open
    Docs page is signed in as, read from the account button. None if not found."""
    for _ in range(tries):
        try:
            label = driver.execute_script(_ACCOUNT_LABEL_JS)
        except Exception:
            label = None
        if label:
            email = re.search(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", label)
            if email:
                return email.group(0)
            name = label.split(":", 1)[-1].split("(")[0].strip()
            if name:
                return name
        sleep(0.5)
    return None


def open_google_doc(driver, doc_url):
    """Open the doc and fill in the Doc and Account rows. Returns None if it
    opened as an editable doc, or a sentence saying what went wrong."""
    url = apply_google_account_index(doc_url)    # pin /u/<n>/ (FIREFOX_ACCOUNT_INDEX)
    status("Doc", None)
    status("Account", None)
    try:
        driver.get(url)
        sleep(4)
    except Exception as exc:
        return f"Could not open that link: {exc}"
    title = landed_url = body_text = ""
    try:
        title = driver.title or ""
        landed_url = driver.current_url or ""
    except Exception:
        pass
    try:
        body_text = (driver.find_element("css selector", "body").text or "")[:600]
    except Exception:
        pass
    low_title, low_url, low_body = title.lower(), landed_url.lower(), body_text.lower()

    if "sign in" in low_title or "accounts.google.com" in low_url:
        return ("That page is asking you to sign in, so the Firefox profile copy has no "
                f"live Google session. Open Firefox normally on the '{FIREFOX_PROFILE_NAME}' "
                "profile, sign into Google, close it, then restart this script.")
    if ("request access" in low_body or "you need access" in low_body
            or "request edit access" in low_body or "don't have access" in low_body
            or "denied" in low_title):
        return (f"Google account /u/{FIREFOX_ACCOUNT_INDEX}/ can't open that doc. Use a "
                "doc this account can edit, or set FIREFOX_ACCOUNT_INDEX to the account "
                "that can (the /u/<n>/ number in your normal Firefox's address bar).")
    if "view only" in low_body or "viewing only" in low_body:
        return ("This Google account can only VIEW that doc, so nothing could be typed. "
                "Use a doc it can edit.")
    if "google docs" not in low_title and "/edit" not in low_url:
        return f"That doesn't look like a Google Doc (page title: {title[:60]!r})."

    account = google_account_of_page(driver)
    if account:
        status("Account", account)
    name = re.sub(r"\s*-\s*Google Docs\s*$", "", title).strip()
    if name and name.lower() != "google docs":
        status("Doc", name)
    return None


def _selenium_key(name):
    """Translate keyboard-library key names into Selenium key constants."""
    names = {
        "enter": Keys.ENTER, "return": Keys.ENTER, "tab": Keys.TAB,
        "backspace": Keys.BACKSPACE, "delete": Keys.DELETE, "escape": Keys.ESCAPE,
        "esc": Keys.ESCAPE, "up": Keys.ARROW_UP, "down": Keys.ARROW_DOWN,
        "left": Keys.ARROW_LEFT, "right": Keys.ARROW_RIGHT, "home": Keys.HOME,
        "end": Keys.END, "pageup": Keys.PAGE_UP, "pagedown": Keys.PAGE_DOWN,
        "space": Keys.SPACE, "period": ".", "comma": ",",
        "equal": "=", "[": "[", "]": "]", "\\": "\\",
        "ctrl": Keys.CONTROL, "control": Keys.CONTROL, "alt": Keys.ALT,
        "shift": Keys.SHIFT, "command": Keys.COMMAND, "win": Keys.META,
    }
    return names.get(name.lower(), name)


def firefox_alive():
    """Return True if the WebDriver session is still usable."""
    if FIREFOX_DRIVER is None:
        return False
    try:
        _ = FIREFOX_DRIVER.title
        return True
    except Exception:
        return False


_FOCUS_LOCK_LAST = [0.0]          # monotonic timestamp of last re-injection
_FOCUS_LOCK_INTERVAL = 15         # seconds between re-injections

def _maybe_reinject_focus_lock():
    """Re-inject the focus lock periodically so Docs can't reclaim blur."""
    now = monotonic()
    if now - _FOCUS_LOCK_LAST[0] >= _FOCUS_LOCK_INTERVAL:
        if FIREFOX_DRIVER is not None:
            firefox_inject_focus_lock(FIREFOX_DRIVER)
        _FOCUS_LOCK_LAST[0] = now


def firefox_send(hotkey):
    """Send one keyboard shortcut through WebDriver ActionChains.

    ActionChains uses Firefox's nsITextInputProcessor, which produces
    isTrusted:true events.  The focus-lock injection prevents Google Docs
    from noticing that the OS window lost focus.
    """
    if FIREFOX_DRIVER is None:
        raise RuntimeError("Firefox backend is selected, but its WebDriver is unavailable.")
    parts = str(hotkey).replace(" ", "").lower().split("+")
    modifiers = []
    while len(parts) > 1:
        part = parts.pop(0)
        modifiers.append(_selenium_key(part))
    key = _selenium_key(parts[0])
    try:
        actions = ActionChains(FIREFOX_DRIVER)
        for modifier in modifiers:
            actions.key_down(modifier)
        actions.send_keys(key)
        for modifier in reversed(modifiers):
            actions.key_up(modifier)
        actions.perform()
    except Exception as exc:
        if not firefox_alive():
            raise RuntimeError(
                "Firefox was closed or crashed. Restart the script to reconnect.") from exc
        raise


def firefox_type_text(text):
    """Send a whole string through WebDriver ActionChains.

    Uses isTrusted:true events via Marionette.  The focus-lock injection
    keeps Google Docs from pausing when the window is in the background.
    """
    if FIREFOX_DRIVER is None:
        raise RuntimeError("Firefox WebDriver is not available.")
    _maybe_reinject_focus_lock()
    try:
        ActionChains(FIREFOX_DRIVER).send_keys(text).perform()
    except Exception as exc:
        if not firefox_alive():
            raise RuntimeError(
                "Firefox was closed or crashed. Restart the script to reconnect.") from exc
        raise


def firefox_type_char(char):
    firefox_type_text(char)


# ============================================================
# FOCUS GUARD (Windows global-keystroke mode only)
# ============================================================


class FocusGuard:
    def __init__(self):
        self.enabled = False
        self.hwnd = None
        self.lock = ""
        self.first_line = ""

    def _title_lock(self, title):
        need = FOCUS_TITLE_MUST_CONTAIN.get(EDITOR, "")
        if not need:
            return ""
        if FOCUS_LOCK_TO_THIS_DOC and need in title:
            return title[:title.index(need) + len(need)]
        return need

    def arm(self):
        # Only meaningful for global keystroke injection.
        self.enabled = (FOCUS_GUARD and WINDOWS and INPUT_BACKEND == "windows")
        if not self.enabled:
            return
        need = FOCUS_TITLE_MUST_CONTAIN.get(EDITOR, "")
        warned = False
        while True:
            hwnd, title = foreground_window()
            if hwnd and (not need or need in title):
                break
            if not warned:
                print(f"Waiting for a {need or 'document'} window to be in front "
                      f"(press {key_label(STOP_KEY)} to cancel)...")
                warned = True
            if stop_pressed():
                raise Stopped
            sleep(0.1)
        self.hwnd, self.lock = hwnd, self._title_lock(title)
        run_status("Locked to", title[:80])
        print(f"Locked to: {title[:80]!r}")

    def disarm(self):
        self.enabled = False

    def ok(self):
        hwnd, title = foreground_window()
        if not hwnd or hwnd != self.hwnd:
            return False
        if not self.lock.endswith(" - Google Docs"):
            return self.lock in title
        if title.startswith(self.lock):
            return True
        if " - Google Docs" in title:
            new_name = title.split(" - Google Docs")[0].strip().rstrip(".… ")
            first = " ".join(self.first_line.split())
            if new_name and first.startswith(new_name):
                self.lock = title.split(" - Google Docs")[0].strip() + " - Google Docs"
                note(f"Docs renamed the document to {new_name!r}; still typing into it.", "ok")
                print(f"[Docs renamed the document to {new_name!r}; still typing into it.]")
                return True
        return False

    def before_key(self):
        if not self.enabled:
            return
        if not self.ok():
            self._paused()
        if modifiers_down():
            end = monotonic() + 1.0
            while modifiers_down() and monotonic() < end:
                check_stop()
                sleep(0.02)
            if release_modifiers():
                print("[Released a held Ctrl/Alt/Shift/Win key before typing.]")
            if not self.ok():
                self._paused()

    def after_key(self):
        if self.enabled and not self.ok():
            release_modifiers()

    def _paused(self):
        release_modifiers()
        live_refresh(state="PAUSED - focus lost (switch back to the document)")
        print("========== FOCUS LOST - TYPING PAUSED ==========")
        print("The document isn't in front, so nothing is being typed.")
        print("To continue: switch back to the same document (Alt+Tab, or click its tab).")
        print(f"It resumes {FOCUS_RESUME_AFTER:g}s after the document is back. "
              f"Press {key_label(STOP_KEY)} to stop instead.")
        print("Don't click inside the page: that moves the typing position.")
        print(f"Expected window: {self.lock!r}")
        print(f"Window in front: {foreground_window()[1][:80]!r}")
        show_progress("Stopped at")
        print("================================================\n")
        back_since = None
        while True:
            check_stop()
            if self.ok() and not modifiers_down():
                back_since = back_since or monotonic()
                if monotonic() - back_since >= FOCUS_RESUME_AFTER:
                    print("[Document is back in front - resuming.]\n")
                    live_refresh(state="Typing")
                    return
            else:
                back_since = None
            sleep(0.05)


FOCUS = FocusGuard()


# ============================================================
# LOW-LEVEL KEY HELPERS
# ============================================================


def check_stop():
    if PACE.dry:
        return
    poll_console_keys()
    if stop_pressed():
        pause_run()


_QUIET_STOP = [False]       # True: going back to the menu from a pause (no 2nd sound)
_SKIP_ENTER = [False]       # True: skip the next "Press Enter to go back" prompt


def _flush_console_input():
    if WINDOWS:
        try:
            import msvcrt
            while msvcrt.kbhit():
                msvcrt.getwch()
        except Exception:
            pass


def pause_run():
    """The stop key pauses the run right where it is. 1 = continue (after
    pressing the start key again), Enter = back to the menu."""
    STOP_EVENT.clear()
    if INPUT_BACKEND != "firefox":
        release_modifiers()
    paused_at = monotonic()
    play_sound("stop")
    RUN.pop("Finishes", None)
    RUN["State"] = "Paused"
    while True:
        screen()
        menu([("1", "Continue typing"), ("Enter", "Back to the menu")], title="Paused")
        _flush_console_input()
        choice = ask("Choose [1, Enter]: ").lower()
        if choice == "1":
            break
        if choice == "":
            _QUIET_STOP[0] = True
            _SKIP_ENTER[0] = True        # you already chose to go back
            RUN["State"] = "Stopped by user"
            raise Stopped
        flash("Press 1 to continue, or Enter to go back to the menu.", "bad")

    RUN["State"] = f"Paused - press {key_label(START_KEY)} to continue"
    screen()
    if INPUT_BACKEND == "firefox":
        print(f"  Press {key_label(START_KEY)} anywhere to continue. "
              f"Press {key_label(STOP_KEY)} to pause again.")
    else:
        print(f"  Click back into your document (don't click inside the text), then "
              f"press {key_label(START_KEY)}.")
    wait_for_start()
    STOP_EVENT.clear()
    # The pause doesn't count against the time you chose.
    paused_for = monotonic() - paused_at
    if PACE.active:
        PACE.start += paused_for
        PACE.deadline += paused_for
    if RUN_START[0]:
        RUN_START[0] += paused_for
    live_refresh(state="Typing")


def wait(seconds):
    end = monotonic() + seconds
    while True:
        check_stop()
        left = end - monotonic()
        if left <= 0:
            return
        sleep(min(left, 0.05))


def pause(seconds):
    if TEST_MODE and not PACE.dry:
        return
    real = PACE.natural_delay(seconds)
    if real > 0:
        wait(real)


def pause_point(kind):
    extra = PACE.point(kind)
    if extra <= 0:
        return
    if ANNOUNCE_LONG_BREAKS and extra >= 60:
        names = {"sentence": "after a sentence", "line": "after a line",
                 "reference": "between references",
                 "paragraph": "between paragraphs",
                 "section": "before a new section", "references": "after the references"}
        live_refresh(state=f"Break {fmt_duration(extra)} {names.get(kind, '')}, "
                           f"back at {clock_in(extra)}")
        if not LIVE_STATUS:
            print(f"  [Break: {fmt_duration(extra)}] {PACE.status()}")
        wait(extra)
        live_refresh(state="Typing")
        return
    wait(extra)


KEYS_SENT = [0]


def test_mode_gap(seconds):
    if not TEST_MODE:
        return
    KEYS_SENT[0] += 1
    sleep(seconds)
    if TEST_MODE_CATCH_UP_EVERY and KEYS_SENT[0] % TEST_MODE_CATCH_UP_EVERY == 0:
        wait(TEST_MODE_CATCH_UP_PAUSE)


BLOCKED_HOTKEYS = {"ctrl+f", "control+f", "command+f", "ctrl+w", "ctrl+n", "ctrl+t",
                   "alt+f4", "ctrl+shift+w", "ctrl+q", "ctrl+p", "ctrl+o", "ctrl+s"}


def send(hotkey):
    if PACE.dry:
        return
    normalized = str(hotkey).replace(" ", "").lower()
    if normalized in BLOCKED_HOTKEYS:
        raise RuntimeError(f"Safety lock: {hotkey} is never sent by DripWriter.")
    check_stop()
    FOCUS.before_key()
    if INPUT_BACKEND == "firefox":
        firefox_send(hotkey)
    else:
        keyboard.send(hotkey)
        if "+" in normalized:
            release_modifiers()
    FOCUS.after_key()
    test_mode_gap(TEST_MODE_SHORTCUT_GAP)


def shortcut(hotkey):
    if not hotkey:
        return
    pause(random.uniform(*DOCX_FORMAT_PAUSE))
    send(hotkey)
    pause(random.uniform(*DOCX_FORMAT_PAUSE))


def type_char(char):
    if PACE.dry or char == "\r":
        return
    if char in "\n\t\f":
        send({"\n": "enter", "\t": "tab", "\f": f"{MOD}+enter"}[char])
        return
    check_stop()
    FOCUS.before_key()
    if INPUT_BACKEND == "firefox":
        firefox_type_char(char)
    else:
        type_unicode(char)
    FOCUS.after_key()
    test_mode_gap(TEST_MODE_KEY_GAP)


def type_literal(text):
    """Type text exactly. Firefox mode batches in chunks for speed;
    Windows mode goes char-by-char to keep the focus guard tight."""
    if INPUT_BACKEND == "firefox" and text and not PACE.dry:
        chunk = 40
        # Enter, Tab and page breaks must go as keys, not as characters.
        for part in re.split(r"([\n\t\f])", text):
            if part in ("\n", "\t", "\f"):
                type_char(part)
                continue
            for i in range(0, len(part), chunk):
                check_stop()
                firefox_type_text(part[i:i + chunk])
                test_mode_gap(TEST_MODE_KEY_GAP)
        return
    for char in text:
        type_char(char)


def typo_for(char):
    near = NEIGHBOURS.get(char.lower())
    if not near:
        return None
    wrong = random.choice(near)
    return wrong.upper() if char.isupper() else wrong


def say(*args, **kwargs):
    if not PACE.dry:
        print(*args, **kwargs)


# ---------- Sounds (built the same way as the AI solver's) ----------

try:
    import winsound
except ImportError:
    winsound = None

_SOUND_WAVS = {}     # kind -> WAV bytes, built once
_SOUND_FILES = {}    # kind -> temp .wav path (Mac/Linux players need a file)


def build_tone_wav(notes_hz, notes_ms, volume):
    """Synthesize a short run of soft bell-like notes as an in-memory WAV."""
    rate = 44100
    samples = []
    for hz, ms in zip(notes_hz, notes_ms):
        n = int(rate * ms / 1000)
        attack = max(1, int(rate * 0.004))          # 4 ms fade-in: no click
        for i in range(n):
            t = i / rate
            decay = math.exp(-t * 14.0)             # bell-like fade-out
            fade_in = min(1.0, i / attack)
            value = math.sin(2 * math.pi * hz * t) + 0.25 * math.sin(4 * math.pi * hz * t)
            samples.append(value / 1.25 * decay * fade_in)
    samples.extend([0.0] * int(rate * 0.03))        # tiny tail of silence
    peak = 32767 * max(0.0, min(1.0, float(volume)))
    frames = b"".join(struct.pack("<h", int(v * peak)) for v in samples)
    buf = io.BytesIO()
    with wave.open(buf, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(frames)
    return buf.getvalue()


def _sound_spec(kind):
    if kind == "stop":
        return STOP_SOUND_FILE, STOP_NOTES_HZ, STOP_NOTE_MS
    return DONE_SOUND_FILE, DONE_NOTES_HZ, DONE_NOTE_MS


def _sound_bytes(kind):
    _, notes, lengths = _sound_spec(kind)
    key = (kind, tuple(notes), tuple(lengths), SOUND_VOLUME)
    if key not in _SOUND_WAVS:
        _SOUND_WAVS[key] = build_tone_wav(notes, lengths, SOUND_VOLUME)
    return _SOUND_WAVS[key]


def _sound_file(kind):
    """The sound as a .wav file on disk (for players that need a file)."""
    own = _sound_spec(kind)[0]
    if own and os.path.isfile(own):
        return own
    path = _SOUND_FILES.get(kind)
    if path is None or not os.path.isfile(path):
        path = os.path.join(tempfile.gettempdir(), f"dripwriter_{kind}.wav")
        with open(path, "wb") as f:
            f.write(_sound_bytes(kind))
        _SOUND_FILES[kind] = path
    return path


def prepare_sounds():
    """Build the sounds at startup so playing them later is instant."""
    if not PLAY_SOUND:
        return
    try:
        for kind in ("done", "stop"):
            _sound_bytes(kind) if winsound is not None else _sound_file(kind)
    except Exception:
        pass


def play_sound(kind, wait_until_done=False):
    """kind = "done" (rising chime) or "stop" (low falling tone).
    Plays in the background unless wait_until_done is True."""
    if not PLAY_SOUND:
        return

    def _play():
        try:
            if winsound is not None:                # Windows
                own = _sound_spec(kind)[0]
                if own and os.path.isfile(own):
                    winsound.PlaySound(own, winsound.SND_FILENAME)
                else:
                    # SND_MEMORY can't be combined with SND_ASYNC, so this
                    # blocks - fine, it runs in its own thread.
                    winsound.PlaySound(_sound_bytes(kind), winsound.SND_MEMORY)
                return
            player = None
            if MAC and shutil.which("afplay"):
                player = ["afplay"]
            elif shutil.which("paplay"):
                player = ["paplay"]
            elif shutil.which("aplay"):
                player = ["aplay", "-q"]
            if player:
                proc = subprocess.Popen(player + [_sound_file(kind)],
                                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                if wait_until_done:
                    proc.wait(timeout=5)
            else:
                print("\a", end="", flush=True)    # terminal bell as a last resort
        except Exception:
            pass                                    # no sound device / bad file

    thread = threading.Thread(target=_play, daemon=True)
    thread.start()
    if wait_until_done:
        thread.join(timeout=5)


def beep():
    play_sound("done")


# ============================================================
# HUMAN-LIKE TYPING
# ============================================================


_LINK = re.compile(r"(?:https?://|www\.)[^\s<>\"]+")


def link_spans(text):
    """{start: end} of each web address in text (sentence punctuation after
    it isn't part of the link)."""
    spans = {}
    if PASTE_LINKS:
        for m in _LINK.finditer(text):
            link = m.group().rstrip(".,;:!?)]}'\"")
            if len(link) > 4:
                spans[m.start()] = m.start() + len(link)
    return spans


def type_like_a_human(text, allow_typos=True, wpm=None, after_sentence=None, progress_callback=None,
                      allow_unfixed=True, instant=False):
    if instant and not PACE.dry:
        # Put in all at once, like a paste.
        check_stop()
        type_literal(text)
        if progress_callback is not None:
            progress_callback(len(text))
        return
    if instant:
        return
    if TEST_MODE and not PACE.dry:
        if INPUT_BACKEND == "firefox":
            type_literal(text)
            if progress_callback is not None:
                progress_callback(len(text))
            if after_sentence is not None and any(c in text for c in ".!?"):
                after_sentence()
            return
        for char in text:
            type_char(char)
            if progress_callback is not None:
                progress_callback(1)
            if char in ".!?" and after_sentence is not None:
                after_sentence()
        return

    wpm = wpm or random.uniform(MIN_WPM, MAX_WPM)
    base = 60.0 / (wpm * 5)
    word_speed = 1.0
    links = link_spans(text)
    skip_to = 0

    for i, char in enumerate(text):
        if i < skip_to:
            continue
        if i in links:
            # A web address goes in whole (like pasting it), after a short
            # moment as if copying it.
            end = links[i]
            pause(random.uniform(0.8, 2.5))
            if not PACE.dry:
                check_stop()
                type_literal(text[i:end])
            if progress_callback is not None:
                progress_callback(end - i)
            skip_to = end
            continue
        if (i == 0 or text[i - 1] in " \n\t") and not char.isspace():
            word_speed = random.choice((0.6, 0.8, 1.0, 1.0, 1.3))
            if random.random() < THINK_CHANCE:
                pause(random.uniform(*THINK_PAUSE))

        # One roll decides: fixed typo, typo left in, or no typo.
        roll = random.random() if allow_typos else 1.0
        kind = ("fixed" if roll < FIXED_TYPO_CHANCE else
                "unfixed" if roll < FIXED_TYPO_CHANCE + UNFIXED_TYPO_CHANCE else None)
        if kind == "unfixed" and not allow_unfixed:
            kind = None                 # titles/headings: never leave a mistake in
        wrong = typo_for(char) if kind else None
        if wrong and kind == "unfixed":
            # Leave the mistake in: the wrong letter takes the right one's place.
            type_char(wrong)
            if progress_callback is not None:
                progress_callback(1)
            pause(base * word_speed * random.uniform(0.5, 1.5))
            continue
        if wrong:
            type_char(wrong)
            pause(base * random.uniform(0.5, 1.2))
            extra = 0
            for _ in range(random.randint(*FIXED_TYPO_LETTERS_BEFORE_FIX)):
                nxt = i + 1 + extra
                if nxt >= len(text) or not text[nxt].isalpha():
                    break
                type_char(text[nxt])
                pause(base * random.uniform(0.5, 1.2))
                extra += 1
            pause(random.uniform(*FIXED_TYPO_NOTICE_PAUSE))
            for _ in range(extra + 1):
                send("backspace")
                pause(base * random.uniform(0.3, 0.6))

        type_char(char)
        if progress_callback is not None:
            progress_callback(1)

        if char in ".!?":
            pause(random.uniform(*PAUSE_AFTER_SENTENCE))
            pause_point("sentence")
            if after_sentence is not None:
                after_sentence()
        elif char in ",;:":
            pause(random.uniform(*PAUSE_AFTER_COMMA))
        elif char == "\n":
            nxt = text[i + 1] if i + 1 < len(text) else ""
            if nxt in ("\n", ""):
                # An empty line follows: type it straight away, the break
                # comes once, just before the next line with text.
                pause(random.uniform(0.15, 0.5))
            else:
                pause(random.uniform(*PAUSE_AFTER_NEWLINE))
                pause_point("paragraph")
        elif char == " ":
            pause(base * random.uniform(1.0, 2.5))
        elif char == "\t":
            pause(base * random.uniform(1.0, 1.8))
        else:
            pause(base * word_speed * random.uniform(0.5, 1.5))


# ============================================================
# DOCX PARSING
# ============================================================

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def run_font_size(run):
    try:
        return round(run.font.size.pt, 1) if run.font.size else None
    except Exception:
        return None


def run_color(run):
    try:
        return str(run.font.color.rgb) if run.font.color and run.font.color.rgb else None
    except Exception:
        return None


def style_name(paragraph):
    try:
        return paragraph.style.name or ""
    except Exception:
        return ""


def paragraph_alignment(paragraph):
    try:
        return {
            WD_ALIGN_PARAGRAPH.LEFT: "left",
            WD_ALIGN_PARAGRAPH.CENTER: "center",
            WD_ALIGN_PARAGRAPH.RIGHT: "right",
            WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        }.get(paragraph.alignment)
    except Exception:
        return None


def points(length):
    try:
        return round(length.pt, 2) if length is not None else None
    except Exception:
        return None


def outline_level(paragraph):
    p_pr = paragraph._p.pPr
    found = p_pr.find(W_NS + "outlineLvl") if p_pr is not None else None
    style = paragraph.style if found is None else None
    while found is None and style is not None:
        s_pr = style.element.find(W_NS + "pPr")
        found = s_pr.find(W_NS + "outlineLvl") if s_pr is not None else None
        style = style.base_style
    try:
        value = int(found.get(W_NS + "val")) if found is not None else None
    except (TypeError, ValueError):
        return None
    return value if value is not None and value < 9 else None


def detect_heading_level(paragraph):
    name = style_name(paragraph).strip().lower()
    if name == "title":
        return 0
    if name == "subtitle":
        return 2
    match = re.match(r"heading\s*([1-9])$", name)
    if match:
        return int(match.group(1))
    level = outline_level(paragraph)
    return level + 1 if level is not None else None


def is_reference_heading(text):
    return text.strip().rstrip(":").strip().lower() in REFERENCE_HEADINGS


def detect_list(paragraph):
    style = style_name(paragraph).lower()
    if "list bullet" in style:
        return "bullet"
    if "list number" in style:
        return "number"
    try:
        p_pr = paragraph._p.pPr
        if p_pr is None or p_pr.numPr is None or p_pr.numPr.numId is None:
            return None
        num_id = str(p_pr.numPr.numId.val)
        ilvl = str(p_pr.numPr.ilvl.val) if p_pr.numPr.ilvl is not None else "0"
        numbering = paragraph.part.numbering_part.element
        abstract_id = None
        for num in numbering.findall(W_NS + "num"):
            if num.get(W_NS + "numId") == num_id:
                abstract = num.find(W_NS + "abstractNumId")
                abstract_id = abstract.get(W_NS + "val") if abstract is not None else None
                break
        for abstract in numbering.findall(W_NS + "abstractNum"):
            if abstract.get(W_NS + "abstractNumId") != abstract_id:
                continue
            for lvl in abstract.findall(W_NS + "lvl"):
                if lvl.get(W_NS + "ilvl") == ilvl:
                    fmt = lvl.find(W_NS + "numFmt")
                    return "bullet" if fmt is not None and fmt.get(W_NS + "val") == "bullet" else "number"
        return "bullet"
    except Exception:
        return None


def run_flag(run, attr, paragraph=None):
    """bold / italic / underline as Word shows it: set on the run, else its
    character style, else the paragraph's style (e.g. a bold Heading 1)."""
    value = getattr(run, attr)
    style = getattr(run, "style", None) if value is None else None
    while value is None and style is not None:
        value = getattr(style.font, attr)
        style = style.base_style
    style = getattr(paragraph, "style", None) if value is None and paragraph is not None else None
    seen = 0
    while value is None and style is not None and seen < 20:
        try:
            value = getattr(style.font, attr)
        except Exception:
            break
        style = style.base_style
        seen += 1
    return bool(value)


def list_level(paragraph):
    match = re.search(r"list (?:bullet|number) ([2-9])$", style_name(paragraph).lower())
    if match:
        return int(match.group(1)) - 1
    try:
        num_pr = paragraph._p.pPr.numPr
        return int(num_pr.ilvl.val) if num_pr is not None and num_pr.ilvl is not None else 0
    except Exception:
        return 0


def effective_format(paragraph, attr):
    value = getattr(paragraph.paragraph_format, attr, None)
    style = paragraph.style if value is None else None
    while value is None and style is not None:
        value = getattr(style.paragraph_format, attr, None)
        style = style.base_style
    return value


def doc_default_spacing(document):
    try:
        sp = document.styles.element.find(f"{W_NS}docDefaults/{W_NS}pPrDefault/{W_NS}pPr/{W_NS}spacing")
        if sp is None:
            return None, None, None
        line, rule, after = sp.get(W_NS + "line"), sp.get(W_NS + "lineRule"), sp.get(W_NS + "after")
        before = sp.get(W_NS + "before")
        if line is None:
            line_spacing = None
        elif rule in (None, "auto"):
            line_spacing = round(int(line) / 240, 2)
        else:
            line_spacing = Pt(int(line) / 20)
        return (line_spacing, round(int(after) / 20, 1) if after is not None else None,
                round(int(before) / 20, 1) if before is not None else None)
    except Exception:
        return None, None, None


DOCS_SETTINGS_TO_UNCHECK = [
    "Automatically capitalize words",
    "Automatically detect lists",
    "Use smart quotes",
    "Automatic substitution (Substitutions tab)",
]


def docs_settings_ok():
    """Ask before each run whether Google Docs' auto-changes are off.
    Returns True to go ahead."""
    if EDITOR != "google_docs" or not CHECK_DOCS_PREFERENCES:
        return True
    screen()
    print("  Settings to uncheck in Google Docs (Tools > Preferences):")
    for n, name in enumerate(DOCS_SETTINGS_TO_UNCHECK, 1):
        print(f"    {n}. {name}")
    print()
    while True:
        answer = ask("Unchecked them? (y/n): ").lower()
        if answer.startswith("y"):
            return True
        if answer.startswith("n"):
            flash("Uncheck those settings in Google Docs first, then start again.", "warn")
            return False


def uses_real_lists():
    return REAL_LISTS and editor_keys()["list"] is not None


def run_text(run):
    out = []
    for child in run._r:
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "t":
            out.append(child.text or "")
        elif tag == "tab":
            out.append("\t")
        elif tag == "br":
            kind = child.get(W_NS + "type")
            out.append("\f" if kind == "page" else ("" if kind == "column" else "\n"))
        elif tag == "cr":
            out.append("\n")
        elif tag == "noBreakHyphen":
            out.append("-")
    return "".join(out)


def list_id(paragraph):
    try:
        num_pr = paragraph._p.pPr.numPr if paragraph._p.pPr is not None else None
        if num_pr is not None and num_pr.numId is not None:
            return f"num{num_pr.numId.val}"
        style = paragraph.style
        while style is not None:
            s_pr = style.element.find(W_NS + "pPr")
            num = s_pr.find(f"{W_NS}numPr/{W_NS}numId") if s_pr is not None else None
            if num is not None:
                return f"num{num.get(W_NS + 'val')}"
            style = style.base_style
    except Exception:
        pass
    return "style:" + style_name(paragraph)


PASS_THROUGH = {"sdt", "sdtContent", "customXml", "smartTag", "ins", "moveTo",
                "tbl", "tr", "tc", "fldSimple", "hyperlink", "bdo", "dir"}
SKIP = {"del", "moveFrom", "txbxContent", "drawing", "pict", "object", "AlternateContent"}


def local_name(element):
    tag = element.tag
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def body_paragraphs(document):
    """(paragraph, in_table, cell) in reading order. cell = (table, row,
    column) of the outermost table the paragraph is in, else None."""
    out = []
    counter = [0]

    def walk(element, cell):
        for child in element.iterchildren():
            name = local_name(child)
            if name == "p":
                out.append((Paragraph(child, document._body), cell is not None, cell))
            elif name == "tbl" and cell is None:
                counter[0] += 1
                table = counter[0]
                rows = [r for r in child.iterchildren() if local_name(r) == "tr"]
                for r_i, row in enumerate(rows):
                    cols = [c for c in row.iterchildren() if local_name(c) == "tc"]
                    for c_i, col in enumerate(cols):
                        walk(col, (table, r_i, c_i))
            elif name in PASS_THROUGH:
                walk(child, cell)

    walk(document.element.body, None)
    return out


def run_elements(p_element):
    found = []

    def walk(element, in_link):
        for child in element.iterchildren():
            name = local_name(child)
            if name == "r":
                found.append((child, in_link))
            elif name in SKIP:
                continue
            elif name in PASS_THROUGH or name in ("sdt", "sdtContent"):
                walk(child, in_link or (child if name == "hyperlink" else False))

    walk(p_element, False)
    return found


def hyperlink_address(link, paragraph):
    """The web address a <w:hyperlink> points to (None for links inside the
    document, like a table of contents)."""
    if link is None or link is False:
        return None
    rid = link.get(f"{{{_NS_R}}}id")
    if not rid:
        return None
    try:
        target = paragraph.part.rels[rid].target_ref
    except Exception:
        return None
    return target if re.match(r"(https?|mailto):", target or "", re.I) else None


_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def paragraph_images(paragraph):
    """Pictures in a paragraph: [{data, name, mime, cx, cy}] (cx/cy in EMU).
    The fallback copy Word stores next to newer drawings is skipped."""
    found = []
    part = paragraph.part

    def in_fallback(el):
        while el is not None:
            if local_name(el) == "Fallback":
                return True
            el = el.getparent()
        return False

    for el in paragraph._p.iter():
        name = local_name(el)
        if name not in ("blip", "imagedata") or in_fallback(el):
            continue
        rid = el.get(f"{{{_NS_R}}}embed") or el.get(f"{{{_NS_R}}}id")
        if not rid or rid not in part.related_parts:
            continue
        img = part.related_parts[rid]
        cx = cy = None
        holder = el.getparent()
        while holder is not None and local_name(holder) not in ("inline", "anchor"):
            holder = holder.getparent()
        if holder is not None:
            for ext in holder.iterchildren():
                if local_name(ext) == "extent":
                    cx, cy = int(ext.get("cx", 0)) or None, int(ext.get("cy", 0)) or None
        found.append({"data": img.blob, "mime": getattr(img, "content_type", "image/png"),
                      "name": str(img.partname).rsplit("/", 1)[-1], "cx": cx, "cy": cy})
    return found


_THEME_FONTS = {}


def _theme_fonts(part):
    """{'major': name, 'minor': name} from the DOCX theme (Calibri/Cambria...)."""
    key = id(part.package)
    if key not in _THEME_FONTS:
        fonts = {}
        try:
            for rel in part.rels.values():
                if rel.reltype.endswith("/theme"):
                    from lxml import etree
                    root = etree.fromstring(rel.target_part.blob)
                    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                    for kind in ("major", "minor"):
                        el = root.find(f".//{a}{kind}Font/{a}latin")
                        if el is not None and el.get("typeface"):
                            fonts[kind] = el.get("typeface")
        except Exception:
            pass
        _THEME_FONTS[key] = fonts
    return _THEME_FONTS[key]


def _rpr_font(rpr, part):
    """(size in pt, font name) set directly in one <w:rPr> (None = not set)."""
    if rpr is None:
        return None, None
    size = name = None
    sz = rpr.find(W_NS + "sz")
    if sz is not None and sz.get(W_NS + "val"):
        try:
            size = int(sz.get(W_NS + "val")) / 2.0
        except ValueError:
            pass
    fonts = rpr.find(W_NS + "rFonts")
    if fonts is not None:
        name = fonts.get(W_NS + "ascii") or fonts.get(W_NS + "hAnsi")
        theme = fonts.get(W_NS + "asciiTheme") or fonts.get(W_NS + "hAnsiTheme")
        if not name and theme:
            name = _theme_fonts(part).get("major" if theme.startswith("major") else "minor")
    return size, name


def _style_font(style, part):
    """(size, name) a style gives text, following its based-on styles."""
    size = name = None
    seen = 0
    while style is not None and seen < 20 and (size is None or name is None):
        s, n = _rpr_font(style.element.find(W_NS + "rPr"), part)
        size = size if size is not None else s
        name = name or n
        style = style.base_style
        seen += 1
    return size, name


def _default_font(part):
    try:
        rpr = part.styles.element.find(f"{W_NS}docDefaults/{W_NS}rPrDefault/{W_NS}rPr")
    except Exception:
        rpr = None
    size, name = _rpr_font(rpr, part)
    return (size if size is not None else 10.0), (name or "Times New Roman")


def effective_run_font(run, paragraph):
    """The size (pt) and font a run really shows in Word: set on the run,
    else its character style, else the paragraph style, else the defaults."""
    part = paragraph.part
    size, name = _rpr_font(run._r.find(W_NS + "rPr"), part)
    try:
        if (size is None or name is None) and run.style is not None and run.style.type == 2:
            s, n = _style_font(run.style, part)
            size = size if size is not None else s
            name = name or n
    except Exception:
        pass
    if size is None or name is None:
        try:
            s, n = _style_font(paragraph.style, part)
        except Exception:
            s, n = None, None
        size = size if size is not None else s
        name = name or n
    if size is None or name is None:
        s, n = _default_font(part)
        size = size if size is not None else s
        name = name or n
    return round(size, 1), name


def paragraph_runs(paragraph):
    runs = [(Run(r, paragraph), link) for r, link in run_elements(paragraph._p)]
    texts = [run_text(run) for run, _ in runs]
    fonts = []
    for run, _ in runs:
        try:
            fonts.append(effective_run_font(run, paragraph))
        except Exception:
            fonts.append((run_font_size(run), run.font.name))
    return [{
        "text": text,
        "bold": run_flag(run, "bold", paragraph),
        "italic": run_flag(run, "italic", paragraph),
        "underline": run_flag(run, "underline", paragraph),
        "strike": bool(getattr(run.font, "strike", False)),
        "superscript": bool(getattr(run.font, "superscript", False)),
        "subscript": bool(getattr(run.font, "subscript", False)),
        "font_name": font[1],
        "font_size": font[0],
        "color": run_color(run),
        "link": hyperlink_address(link, paragraph),
    } for (run, link), text, font in zip(runs, texts, fonts) if text]


# Rough Arial character widths in em, to estimate where text ends on a line.
_NARROW = set("iljtfrI.,;:'!|()[]{} ")
_WIDE = set("mwMW@%")


def text_width_inches(text, size_pt=11.0):
    em = 0.0
    for ch in text:
        if ch in _NARROW:
            em += 0.30
        elif ch in _WIDE:
            em += 0.85
        elif ch.isupper() or ch.isdigit():
            em += 0.64
        else:
            em += 0.52
    return em * size_pt / 72.0


TAB_STOP = 0.5      # Google Docs / Word default tab stops, in inches

_MEASURE_JS = """
const c = document.createElement('canvas').getContext('2d');
return arguments[0].map(([t, bold, italic, pt]) => {
  c.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + (pt * 96 / 72) + 'px Arial';
  return c.measureText(t).width / 96;
});
"""


# Font files for measuring: (font, bold, italic) -> Windows file, or a
# same-sized Linux stand-in. Fonts not listed are measured as Arial.
_FONT_FILES = {
    "Arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf", "LiberationSans"),
    "Times New Roman": ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf", "LiberationSerif"),
    "Courier New": ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf", "LiberationMono"),
    "Georgia": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf", None),
    "Verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf", None),
    "Trebuchet MS": ("trebuc.ttf", "trebucbd.ttf", "trebucit.ttf", "trebucbi.ttf", None),
    "Comic Sans MS": ("comic.ttf", "comicbd.ttf", "comici.ttf", "comicz.ttf", None),
    "Impact": ("impact.ttf", "impact.ttf", "impact.ttf", "impact.ttf", None),
}
_FONT_CACHE = {}


def _font_files(font, bold, italic):
    files = _FONT_FILES.get(font) or _FONT_FILES["Arial"]
    win = files[(1 if bold else 0) + (2 if italic else 0)]
    style = {(False, False): "Regular", (True, False): "Bold",
             (False, True): "Italic", (True, True): "BoldItalic"}[(bool(bold), bool(italic))]
    return [win] + ([f"{files[4]}-{style}.ttf"] if files[4] else [])


def _arial(bold, italic, font="Arial"):
    key = (font if font in _FONT_FILES else "Arial", bool(bold), bool(italic))
    if key not in _FONT_CACHE:
        _FONT_CACHE[key] = None
        try:
            from PIL import ImageFont
            for name in _font_files(*key):
                for folder in ("", os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
                               "/usr/share/fonts/truetype/liberation",
                               "/usr/share/fonts/truetype/msttcorefonts", "/Library/Fonts"):
                    try:
                        _FONT_CACHE[key] = ImageFont.truetype(os.path.join(folder, name) if folder else name, 1000)
                        break
                    except Exception:
                        continue
                if _FONT_CACHE[key] is not None:
                    break
        except Exception:
            pass
    return _FONT_CACHE[key]


def measure_widths(pieces):
    """Widths in inches of [(text, bold, italic, size_pt)] as Arial. Exact
    from the Arial font file (works before Firefox is even started), else
    from the hidden Firefox, else estimated."""
    out = []
    for t, b, i, pt, *rest in pieces:
        font = _arial(b, i, rest[0] if rest and rest[0] else "Arial")
        if font is None:
            break
        try:
            out.append(font.getlength(t) / 1000.0 * pt / 72.0)
        except Exception:
            break
    if len(out) == len(pieces):
        return out
    if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None and pieces:
        try:
            got = FIREFOX_DRIVER.execute_script(_MEASURE_JS, [list(p[:4]) for p in pieces])
            if isinstance(got, list) and len(got) == len(pieces):
                return [float(x) for x in got]
        except Exception:
            pass
    return [text_width_inches(t, pt) * (1.05 if b else 1.0) for t, b, _, pt, *__ in pieces]


TAB_EDGE = 0.07     # text ending this close to a tab stop is ambiguous: pad it past


def real_tables():
    """Build real Google Docs tables? (Needs the hidden Firefox: the table
    is put in through the Insert menu.)"""
    return TABLES_AS == "table" and INPUT_BACKEND == "firefox"


MAX_TABLE_SIZE = 20     # Docs' Insert > Table grid goes up to 20 x 20


def mark_real_tables(items):
    """Cell paragraphs stay one item each; each gets item["tbl"] saying
    which table, its size, the cell (counted row by row) and whether it
    starts the table, starts a cell or ends the table."""
    out, i, n = [], 0, 0
    while i < len(items):
        cell = items[i].get("table_cell")
        if not cell:
            out.append(items[i])
            i += 1
            continue
        j = i
        while j < len(items) and items[j].get("table_cell") and items[j]["table_cell"][0] is cell[0]:
            j += 1
        group = items[i:j]
        rows = max(it["table_cell"][1] for it in group) + 1
        cols = max(it["table_cell"][2] for it in group) + 1
        n += 1
        if rows > MAX_TABLE_SIZE or cols > MAX_TABLE_SIZE:
            saved = TABLES_AS
            globals()["TABLES_AS"] = "rows"
            try:
                out += merge_table_rows(group)
            finally:
                globals()["TABLES_AS"] = saved
            i = j
            continue
        last_cell = None
        for k, it in enumerate(group):
            _, r, c = it["table_cell"]
            it = dict(it)
            it["tbl"] = {"id": n, "rows": rows, "cols": cols, "cell": r * cols + c,
                         "first": k == 0, "last": k == len(group) - 1,
                         "new_cell": (r, c) != last_cell}
            last_cell = (r, c)
            out.append(it)
        i = j
    return out


def merge_table_rows(items):
    """Tables become one line per row, cells separated by Tab keys chosen so
    every column starts at the same tab stop (a real table isn't built)."""
    if TABLES_AS == "skip":
        return [it for it in items if not it.get("table_cell")]
    if TABLES_AS == "table" and real_tables():
        return mark_real_tables(items)
    if TABLES_AS not in ("rows", "table"):
        return items
    out, i = [], 0
    while i < len(items):
        cell = items[i].get("table_cell")
        if not cell:
            out.append(items[i])
            i += 1
            continue
        table = cell[0]
        j = i
        while j < len(items) and (items[j].get("table_cell") or (None,))[0] == table:
            j += 1
        block = items[i:j]
        # rows -> columns -> list of paragraph items in that cell
        grid = {}
        for it in block:
            _, r, c = it["table_cell"]
            grid.setdefault(r, {}).setdefault(c, []).append(it)
        rows = [grid[r] for r in sorted(grid)]
        ncols = max(max(row) for row in rows) + 1

        def cell_runs(paras):
            runs = []
            for n, para in enumerate(paras):
                if n and para["text"].strip() and runs:
                    runs.append(dict(paras[0]["runs"][0] if paras[0]["runs"] else {}, text=" "))
                runs += [dict(r) for r in para["runs"]]
            return [r for r in runs if r.get("text")]

        # Google Docs has no font-size shortcut, so sizes are never typed there:
        # measure at the size the text will really have.
        sizes_typed = bool(DOCX_TYPE_FONT_SIZES and (editor_keys().get("font_size_box")
                                                      or editor_keys().get("size_up")))
        fonts_typed = bool(DOCX_TYPE_FONTS and editor_keys().get("font_search"))

        def size_of(paras):
            if not sizes_typed:
                return 11.0                      # sizes aren't typed: the editor's normal 11 pt
            for para in paras:
                for r in para["runs"]:
                    if r.get("font_size"):
                        return float(r["font_size"])
            return 11.0

        # Width of each cell: the sum of its runs (bold/italic measured as such).
        pieces, owner = [], []
        for r_i, row in enumerate(rows):
            for c in range(ncols):
                for run in cell_runs(row.get(c, [])):
                    pieces.append((run["text"], bool(run.get("bold")), bool(run.get("italic")),
                                   float((run.get("font_size") if sizes_typed else None)
                                         or size_of(row.get(c, []))),
                                   (docs_font_for(run.get("font_name")) if fonts_typed else None)
                                   or "Arial"))
                    owner.append((r_i, c))
        measured = measure_widths(pieces)
        widths = [[0.0] * ncols for _ in rows]
        for (r_i, c), w in zip(owner, measured):
            widths[r_i][c] += w
        starts = [0.0]
        for c in range(1, ncols):
            need = max(starts[c - 1] + widths[r][c - 1] for r in range(len(rows))) + 0.15
            starts.append(math.ceil(need / TAB_STOP) * TAB_STOP)
        for r, row in enumerate(rows):
            runs, pos = [], 0.0
            first = next((row[c][0] for c in sorted(row)), block[0])
            for c in range(ncols):
                if c:
                    # Ending right around a tab stop? Then a measuring error of a
                    # hair decides whether Docs uses that stop. Add spaces (invisible
                    # before a tab) so the text clearly passes it - no guessing.
                    near = round(pos / TAB_STOP) * TAB_STOP
                    if near > 0 and abs(pos - near) < TAB_EDGE and near + TAB_EDGE < starts[c]:
                        space = measure_widths([(" ", False, False, size_of(row.get(c - 1, [])))])[0] or 0.04
                        n = int(math.ceil((near + TAB_EDGE - pos) / space))
                        runs.append({"text": " " * n, "bold": False, "italic": False,
                                     "underline": False, "strike": False, "superscript": False,
                                     "subscript": False, "font_name": None, "font_size": None,
                                     "color": None, "link": False})
                        pos += n * space
                    tabs = int(starts[c] // TAB_STOP) - int(pos // TAB_STOP)
                    runs.append({"text": "\t" * max(tabs, 1), "bold": False, "italic": False,
                                 "underline": False, "strike": False, "superscript": False,
                                 "subscript": False, "font_name": None, "font_size": None,
                                 "color": None, "link": False})
                    pos = starts[c]
                cr = cell_runs(row.get(c, []))
                runs += cr
                pos += widths[r][c]
            merged = dict(first)
            merged.update({
                "text": "".join(x["text"] for x in runs), "runs": runs, "prefix": "",
                "heading_level": None, "list_kind": None, "list_number": None, "list_level": 0,
                "list_id": None, "alignment": "left", "table_row": True, "table_cell": (table, r, 0),
                "eff_first_line": 0, "first_line_indent": 0, "eff_left_indent": 0, "left_indent": 0,
                "images": [img for c in sorted(row) for para in row[c] for img in para.get("images", [])],
            })
            out.append(merged)
        i = j
    return out


def parse_docx(path):
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx is not installed")
    document = Document(str(path))
    items, counters = [], {}
    real_lists = uses_real_lists()
    default_line, default_after, default_before = doc_default_spacing(document)
    for index, (paragraph, in_table, cell) in enumerate(body_paragraphs(document), start=1):
        runs = paragraph_runs(paragraph)
        list_kind = detect_list(paragraph)
        level = list_level(paragraph) if list_kind else 0
        lid = list_id(paragraph) if list_kind else None
        if list_kind:
            levels = counters.setdefault(lid, {})
            for deeper in [l for l in levels if l > level]:
                del levels[deeper]
            if list_kind == "number":
                levels[level] = levels.get(level, 0) + 1
        counter = counters.get(lid, {}).get(level, 0) if list_kind else 0
        if real_lists or not list_kind:
            prefix = ""
        else:
            prefix = (f"{counter}." if list_kind == "number" else "•") + LIST_MARKER_GAP
        pf = paragraph.paragraph_format
        items.append({
            "index": index,
            "text": "".join(r["text"] for r in runs),
            "runs": runs,
            "style": style_name(paragraph),
            "heading_level": detect_heading_level(paragraph),
            "alignment": paragraph_alignment(paragraph),
            "list_kind": list_kind,
            "list_number": counter if list_kind == "number" else None,
            "list_level": level,
            "list_id": lid,
            "in_table": in_table,
            "table_cell": cell,
            "break_before": bool(effective_format(paragraph, "page_break_before")),
            "line_spacing": effective_format(paragraph, "line_spacing") or default_line,
            "eff_space_after": (points(effective_format(paragraph, "space_after"))
                                if effective_format(paragraph, "space_after") is not None
                                else default_after),
            "eff_space_before": (points(effective_format(paragraph, "space_before"))
                                 if effective_format(paragraph, "space_before") is not None
                                 else default_before),
            "eff_left_indent": points(effective_format(paragraph, "left_indent")),
            "eff_first_line": points(effective_format(paragraph, "first_line_indent")),
            "left_indent": points(pf.left_indent),
            "right_indent": points(pf.right_indent),
            "first_line_indent": points(pf.first_line_indent),
            "space_before": points(pf.space_before),
            "space_after": points(pf.space_after),
            "prefix": prefix,
            "images": paragraph_images(paragraph) if INSERT_IMAGES else [],
            "picture_only": not "".join(r["text"] for r in runs).strip() and any(
                local_name(el) in ("drawing", "pict") for el in paragraph._p.iter()),
        })
    items = merge_table_rows(items)
    if not INSERT_IMAGES:
        items = [it for it in items if not it.get("picture_only")]   # no empty picture lines
    mark_list_blocks(items)
    sections = [{"left": points(s.left_margin), "right": points(s.right_margin),
                 "top": points(s.top_margin), "bottom": points(s.bottom_margin)}
                for s in document.sections]
    return document, split_document(items), sections


def mark_list_blocks(items):
    block_kind, block_id, seen_ids = None, None, set()
    i = 0
    while i < len(items):
        item = items[i]
        kind = item["list_kind"]
        if kind and item["text"].strip():
            level = item.get("list_level") or 0
            if block_kind is None or level == 0 and (kind != block_kind or item["list_id"] != block_id):
                if block_kind is None and item["list_id"] in seen_ids and kind == "number":
                    item["continues_numbering"] = True
                elif block_kind == kind == "number":
                    item["list_restart"] = True
                block_kind, block_id = kind, item["list_id"]
            item["eff_list_kind"] = block_kind
            seen_ids.add(item["list_id"])
            j = i + 1
            while j < len(items) and not items[j]["text"].strip() and items[j]["heading_level"] is None \
                    and not items[j].get("images"):
                j += 1
            nxt = items[j] if j < len(items) else None
            if (KEEP_LIST_TOGETHER and j > i + 1 and nxt is not None and nxt["list_kind"]
                    and nxt["text"].strip() and nxt["heading_level"] is None
                    and (nxt["list_id"] == item["list_id"] or (nxt.get("list_level") or 0) > 0)):
                item["blank_lines_after"] = j - i - 1
                for k in range(i + 1, j):
                    items[k]["soft_blank"] = True
                i = j
                continue
        elif item["text"].strip() or item["heading_level"] is not None:
            block_kind = block_id = None
        elif not kind:
            block_kind = block_id = None
        i += 1


def split_document(items):
    for pos, item in enumerate(items):
        if is_reference_heading(item["text"]):
            refs, end = [], pos + 1
            while end < len(items) and items[end]["heading_level"] is None:
                if items[end]["text"].strip():
                    refs.append(items[end])
                end += 1
            return {"body": items[:pos], "ref_heading": item,
                    "refs": refs, "trailing": items[end:]}
    return {"body": items, "ref_heading": None, "refs": [], "trailing": []}


# ============================================================
# CITATION MATCHING
# ============================================================

YEAR_RE = re.compile(r"\b(?:1[89]\d{2}|20\d{2})[a-z]?\b|\bn\.d\.")


def reference_key(ref):
    text = ref["text"].strip()
    m = re.match(r"^\[(\d+)\]|^(\d+)[.)]\s", text)
    if m:
        return ("number", int(m.group(1) or m.group(2)))
    if ref.get("list_number"):
        return ("number", ref["list_number"])
    author = re.split(r",|\(|\.\s", text, maxsplit=1)[0].strip()
    year = YEAR_RE.search(text)
    return ("author", re.sub(r"\s+", " ", author), year.group(0) if year else None)


SUPER_DIGITS = str.maketrans({
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
})
SUPER_DIGIT_RE = re.compile(r"[⁰¹²³⁴⁵⁶⁷⁸⁹]+")

PLAIN_TEXT_TRANSLATION = str.maketrans({
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4",
    "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9",
    "⁺": "+", "⁻": "-", "⁽": "(", "⁾": ")",
})

SUPERSCRIPT_CHARS = set("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁽⁾")
SUBSCRIPT_CHARS = set("₀₁₂₃₄₅₆₇₈₉")


def script_pieces(text, run):
    pieces = []
    for char in text:
        sup = bool(run.get("superscript")) or char in SUPERSCRIPT_CHARS
        sub = not sup and (bool(run.get("subscript")) or char in SUBSCRIPT_CHARS)
        if not SUPERSCRIPTS:
            sup = sub = False
        char = plain_text(char)
        if pieces and pieces[-1][1:] == (sup, sub):
            pieces[-1] = (pieces[-1][0] + char, sup, sub)
        else:
            pieces.append((char, sup, sub))
    return pieces


def plain_text(text):
    return text.translate(PLAIN_TEXT_TRANSLATION)


def superscript_cited_numbers(item):
    found = set()
    for run in item.get("runs", []):
        text = run.get("text", "")
        is_sup = bool(run.get("superscript"))
        for match in SUPER_DIGIT_RE.finditer(text):
            if is_sup or any(ch in "⁰¹²³⁴⁵⁶⁷⁸⁹" for ch in match.group(0)):
                try:
                    found.add(int(match.group(0).translate(SUPER_DIGITS)))
                except ValueError:
                    pass
    return found


def citation_numbers_from_item(item):
    return cited_numbers(item.get("text", "")) | superscript_cited_numbers(item)


def cited_numbers(text):
    found = set()
    for group in re.findall(r"\[([\d,\s\-–]+)\]", text):
        for part in group.split(","):
            span = [s.strip() for s in re.split(r"[-–]", part.strip())]
            if len(span) == 2 and span[0].isdigit() and span[1].isdigit():
                a, b = int(span[0]), int(span[1])
                if a <= b and b - a < 100:
                    found.update(range(a, b + 1))
            elif len(span) == 1 and span[0].isdigit():
                found.add(int(span[0]))
    return found


def surname_of(key):
    return key[1].split(" ")[0] if key[0] == "author" and key[1] else ""


def cites(item, key):
    text = item.get("text", "") if isinstance(item, dict) else str(item)
    if key[0] == "number":
        if isinstance(item, dict):
            return key[1] in citation_numbers_from_item(item)
        return key[1] in cited_numbers(text)
    name, year = surname_of(key), key[2]
    if not name or not re.search(rf"\b{re.escape(name)}\b", text):
        return False
    return year is None or year in text


def cites_loosely(item, key):
    text = item.get("text", "") if isinstance(item, dict) else str(item)
    name = surname_of(key)
    if not name:
        return False
    n = re.escape(name)
    return bool(re.search(rf"\([^()]*\b{n}\b[^()]*\)|\b{n}\s*\(", text))


def plan_citations(parts):
    body = [(pos, item) for pos, item in enumerate(parts["body"]) if item["heading_level"] is None]
    first_cited = {}
    for ref_pos, ref in enumerate(parts["refs"]):
        key = reference_key(ref)
        for matcher in (cites, cites_loosely):
            hit = next((pos for pos, item in body if matcher(item, key)), None)
            if hit is not None:
                first_cited[ref_pos] = hit
                break
    per_paragraph = {}
    for ref_pos, body_pos in sorted(first_cited.items()):
        per_paragraph.setdefault(body_pos, []).append(ref_pos)
    uncited = [i for i in range(len(parts["refs"])) if i not in first_cited]
    return per_paragraph, uncited


# ============================================================
# OPTIONAL: MICROSOFT WORD EXACT FORMATTING
# ============================================================


def word_color(value):
    try:
        r, g, b = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
        return r + (g << 8) + (b << 16)
    except (TypeError, ValueError):
        return None


def get_word_app():
    if EDITOR != "word" or not (WIN32_WORD_AVAILABLE and WINDOWS_WORD_EXACT_FORMAT):
        return None
    try:
        app = win32com.client.GetActiveObject("Word.Application")
        app.ActiveDocument
        return app
    except Exception:
        return None


def word_polish_just_typed(app, item):
    try:
        doc = app.ActiveDocument
        end = app.Selection.Start
        start = max(end - len(item["text"]), 0)
        rng = doc.Range(start, end).Paragraphs(1).Range
        if item["style"]:
            try:
                rng.Style = item["style"]
            except Exception:
                pass
        fmt = rng.ParagraphFormat
        align = {"left": 0, "center": 1, "right": 2, "justify": 3}.get(item["alignment"])
        if align is not None:
            fmt.Alignment = align
        for attr, key in (("LeftIndent", "left_indent"), ("RightIndent", "right_indent"),
                          ("FirstLineIndent", "first_line_indent"),
                          ("SpaceBefore", "space_before"), ("SpaceAfter", "space_after")):
            if item[key] is not None:
                setattr(fmt, attr, item[key])
        offset = start
        for run in item["runs"]:
            font = doc.Range(offset, offset + len(run["text"])).Font
            if run["font_name"]:
                font.Name = run["font_name"]
            if run["font_size"] is not None:
                font.Size = run["font_size"]
            font.Bold = -1 if run["bold"] else 0
            font.Italic = -1 if run["italic"] else 0
            font.Underline = 1 if run["underline"] else 0
            font.StrikeThrough = -1 if run["strike"] else 0
            font.Superscript = 0
            font.Subscript = 0
            color = word_color(run["color"])
            if color is not None:
                font.Color = color
            offset += len(run["text"])
    except Exception as exc:
        print(f"  [Word exact formatting skipped for this paragraph: {exc}]")


def word_page_setup(app, sections):
    if not sections:
        return
    try:
        setup = app.ActiveDocument.Sections(1).PageSetup
        for attr, key in (("LeftMargin", "left"), ("RightMargin", "right"),
                          ("TopMargin", "top"), ("BottomMargin", "bottom")):
            if sections[0][key] is not None:
                setattr(setup, attr, sections[0][key])
    except Exception as exc:
        print(f"[Page setup skipped: {exc}]")


# ============================================================
# LIVE DOCX WRITER
# ============================================================


NO_FORMAT = {"bold": False, "italic": False, "underline": False, "strike": False,
             "superscript": False, "subscript": False}

# Google Docs' own sizes for its paragraph styles (what clear formatting
# leaves): Normal text 11, Heading 1 20, Heading 2 16, Heading 3 14...
DOCS_STYLE_SIZES = {None: 11, 0: 20, 1: 20, 2: 16, 3: 14, 4: 12, 5: 11, 6: 11}
DOCS_BASE_FONT = "Arial"

# Fonts the "Search the menus" box (Alt+/) offers as its first match, so
# Enter picks exactly that font (checked in Google Docs).
GOOGLE_DOCS_FONTS = ["Arial", "Times New Roman", "Courier New", "Georgia", "Verdana",
                     "Trebuchet MS", "Comic Sans MS", "Impact", "Roboto", "Montserrat",
                     "Merriweather", "Lora", "Oswald", "EB Garamond", "Playfair Display",
                     "Spectral", "Amatic SC"]


def docs_font_for(name):
    """The Google Docs font to use for a DOCX font (None = can't tell)."""
    if not name:
        return None
    low = name.strip().lower()
    for font in GOOGLE_DOCS_FONTS:
        if low == font.lower():
            return font
    for start in sorted(GOOGLE_DOCS_FONT_SWAPS, key=len, reverse=True):
        if low.startswith(start):
            return GOOGLE_DOCS_FONT_SWAPS[start]
    return DOCS_BASE_FONT


_OMNIBOX_FIRST_JS = """
const e = [...document.querySelectorAll('.docs-omnibox-autocomplete-item, [role="option"]')]
  .filter(x => x.offsetParent);
return e.length ? e[0].innerText.trim().replace(/\\s+/g, ' ') : '';
"""
_FONT_BOX_JS = "const f = document.querySelector('#docs-font-family'); return f ? f.innerText.trim() : '';"
_SIZE_BOX_JS = ("const i = document.querySelector('input[aria-label=\"Font size\"]'); "
                "return i ? i.value : '';")


def firefox_lock_pause(on):
    """Pause / resume the focus lock (see firefox_inject_focus_lock)."""
    if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
        try:
            FIREFOX_DRIVER.execute_script("window.__dwLockPaused = arguments[0];", bool(on))
        except Exception:
            pass


_ACTIVE_BOX_JS = """
const a = document.activeElement;
if (!a) return '';
return (a.tagName || '') + '|' + (a.className || '') + '|' + (a.getAttribute('aria-label') || '');
"""


def firefox_active_box():
    try:
        return FIREFOX_DRIVER.execute_script(_ACTIVE_BOX_JS) or ""
    except Exception:
        return ""


def pick_docs_font(font):
    """Switch Google Docs to `font` for what's typed next: Alt+/ (Search the
    menus), type the font's name, Enter. True when it's picked."""
    firefox = INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None
    if not firefox:
        send(editor_keys()["font_search"])
        sleep(0.8)
        type_literal(font)
        sleep(1.5)
        send("enter")
        sleep(0.5)
        return True
    firefox_lock_pause(True)
    try:
        send(editor_keys()["font_search"])
        sleep(0.8)
        if "docs-omnibox-input" not in firefox_active_box():
            # The search box didn't open: type nothing (the name would land in the doc).
            firefox_back_to_editor(FIREFOX_DRIVER)
            return False
        type_literal(font)
        sleep(1.5)
        try:
            first = FIREFOX_DRIVER.execute_script(_OMNIBOX_FIRST_JS)
        except Exception:
            first = ""
        send("enter" if first == font else "escape")
        sleep(0.7)
    finally:
        firefox_lock_pause(False)
    firefox_back_to_editor(FIREFOX_DRIVER)
    try:
        return FIREFOX_DRIVER.execute_script(_FONT_BOX_JS) == font
    except Exception:
        return True


def apply_docs_link(length, url):
    """Make the `length` characters just typed a link: select them, Ctrl+K,
    paste in the address, Enter, then step past it."""
    if PACE.dry or length <= 0 or not url:
        return
    pause(random.uniform(*DOCX_FORMAT_PAUSE))
    firefox = INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None
    for _ in range(length):
        send("shift+left")
    firefox_lock_pause(True)
    try:
        send(editor_keys()["link"])
        sleep(1.2)
        if firefox and "INPUT" not in firefox_active_box():
            # The link box didn't open: type nothing, just unselect the text.
            firefox_back_to_editor(FIREFOX_DRIVER)
            send("right")
            return
        type_literal(url)
        sleep(0.5)
        send("enter")
        sleep(0.6)
    finally:
        firefox_lock_pause(False)
    if firefox:
        firefox_back_to_editor(FIREFOX_DRIVER)
    send("right")


_PICKER_JS = """
const m = [...document.querySelectorAll('.goog-dimension-picker-mousecatcher')]
  .filter(e => e.offsetParent)[0];
if (!m) return null;
const em = parseFloat(getComputedStyle(m).fontSize) || 18;
const r = m.getBoundingClientRect();
return [m, em, r.width, r.height];
"""
_PICKER_STATUS_JS = """
const s = [...document.querySelectorAll('.goog-dimension-picker-status')].filter(e => e.offsetParent)[0];
return s ? s.innerText.replace(/[^0-9x ]/g, '').trim() : '';
"""


def insert_docs_table(rows, cols):
    """Put in an empty rows x cols table right after the paragraph the
    cursor is in (Insert > Table, then the size grid). The cursor ends up
    in the first cell. True when it worked."""
    if PACE.dry:
        PACE.natural_delay(4.0)
        return True
    drv = FIREFOX_DRIVER
    if drv is None:
        return False
    firefox_lock_pause(True)
    try:
        for attempt in range(3):
            try:
                firefox_back_to_editor(drv)
                _ui("top", "#docs-insert-menu")
                sleep(0.8)
                item = drv.execute_script(_MENU_ITEM_JS, r"^Table\b")
                if item is None:
                    raise RuntimeError("no Table item in the Insert menu")
                # The size grid needs the real mouse, so hover the item for real.
                ActionChains(drv).move_to_element(item).perform()
                sleep(1.0)
                got = drv.execute_script(_PICKER_JS)
                if not got:
                    raise RuntimeError("the table size grid didn't open")
                catcher, em, w, h = got
                # Offsets are from the middle of the grid's mouse area.
                def at(c, r):
                    return int((c - 0.5) * em - w / 2), int((r - 0.5) * em - h / 2)
                chain = ActionChains(drv)
                chain.move_to_element_with_offset(catcher, *at(1, 1))
                for k in range(1, 5):                       # grow it in steps, like a hand
                    chain.move_to_element_with_offset(
                        catcher, *at(1 + (cols - 1) * k / 4, 1 + (rows - 1) * k / 4))
                chain.perform()
                sleep(0.4)
                status = drv.execute_script(_PICKER_STATUS_JS)
                if status.replace(" ", "") != f"{cols}x{rows}":
                    raise RuntimeError(f"the grid showed {status!r}, not {cols} x {rows}")
                ActionChains(drv).click().perform()
                sleep(1.2)
                if not firefox_back_to_editor(drv):
                    raise Stopped
                return True
            except Stopped:
                raise
            except Exception as exc:
                problem = str(exc)
                firefox_back_to_editor(drv)
                sleep(1.0)
        note(f"Couldn't put in a {cols} x {rows} table ({problem}); its cells were typed as "
             "plain lines instead.", "warn")
        return False
    finally:
        firefox_lock_pause(False)


def spacing_on():
    """Copy spacing / hanging indents? (Same answer in the timing dry run
    and the real run, so both make the same choices.)"""
    return COPY_SPACING and INPUT_BACKEND == "firefox"


# Docs menus and dialogs are driven with events sent straight to their
# elements (not real mouse clicks): a real click fails when anything, like
# a toast or a tooltip, happens to be over the spot for a moment.
_UI_JS = """
const fire = (el, type, pointer) => {
  const r = el.getBoundingClientRect();
  const o = {bubbles: true, cancelable: true, view: window, button: 0,
             clientX: r.left + r.width / 2, clientY: r.top + r.height / 2,
             pointerId: 1, pointerType: 'mouse', isPrimary: true};
  el.dispatchEvent(pointer ? new PointerEvent(type, o) : new MouseEvent(type, o));
};
const tap = el => { fire(el, 'pointerover', 1); fire(el, 'mouseover');
  fire(el, 'pointerdown', 1); fire(el, 'mousedown');
  fire(el, 'pointerup', 1); fire(el, 'mouseup'); fire(el, 'click'); };
const hover = el => { ['mouseover', 'mouseenter', 'mousemove', 'mousedown', 'mouseup']
  .forEach(t => fire(el, t)); };
const dialog = () => [...document.querySelectorAll('[role="dialog"]')].filter(e => e.offsetParent).pop();
const [what, arg, last] = arguments;
if (what === 'top') {
  const t = document.querySelector(arg); if (!t) return 'no menu ' + arg;
  ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(x => fire(t, x)); return 'ok';
}
if (what === 'item') {
  const re = new RegExp(arg, 'i');
  const it = [...document.querySelectorAll('.goog-menuitem')]
    .find(e => e.offsetParent && re.test((e.innerText || '').trim()));
  if (!it) return 'no ' + arg + ' in the menu';
  if (last) ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(x => fire(it, x)); else hover(it);
  return 'ok';
}
const d = dialog();
if (what === 'dialog') return d ? 'ok' : 'none';
if (!d) return 'the dialog is not open';
if (what === 'special') {
  const s = [...d.querySelectorAll('[class*="WizSelect"]')].filter(e => e.offsetParent)[0];
  if (!s) return 'no Special indent choice';
  tap(s.querySelector('[role="combobox"],[aria-haspopup],[tabindex]') || s); return 'ok';
}
if (what === 'option') {
  const o = [...document.querySelectorAll('[role="option"]')]
    .find(e => e.offsetParent && (e.innerText || '').trim() === arg);
  if (!o) return 'no ' + arg + ' choice'; tap(o); return 'ok';
}
if (what === 'box') {
  const b = [...d.querySelectorAll('input')].filter(e => e.offsetParent)[arg];
  if (!b) return 'no box ' + arg; b.focus(); b.select(); return 'ok';
}
if (what === 'apply') {
  const b = [...d.querySelectorAll('button')].find(x => (x.innerText || '').trim().toLowerCase() === 'apply');
  if (!b) return 'no Apply button'; b.click(); return 'ok';
}
return 'unknown';
"""


def _ui(what, arg=None, last=False):
    result = FIREFOX_DRIVER.execute_script(_UI_JS, what, arg, last)
    if result != "ok":
        raise RuntimeError(result)


def firefox_menu(top, *path):
    """Open a Docs menu (e.g. #docs-format-menu) and go down `path` (item
    names, as regular expressions); the last one is clicked."""
    _ui("top", top)
    sleep(0.8)
    for n, name in enumerate(path):
        _ui("item", name, n == len(path) - 1)
        sleep(0.9)
    sleep(0.6)


def firefox_dialog(values, special=None):
    """Fill the open Docs dialog's boxes (index -> text), optionally pick a
    'Special indent' choice, then press Apply."""
    for _ in range(10):                         # wait for it to open
        if FIREFOX_DRIVER.execute_script(_UI_JS, "dialog", None, False) == "ok":
            break
        sleep(0.3)
    if special is not None:
        _ui("special")
        sleep(0.7)
        _ui("option", special)
        sleep(0.7)
    for index, text in values.items():
        _ui("box", index)
        ActionChains(FIREFOX_DRIVER).send_keys(text).perform()
        sleep(0.1)
    _ui("apply")
    sleep(1.0)
    if FIREFOX_DRIVER.execute_script(_UI_JS, "dialog", None, False) == "ok":
        raise RuntimeError("the dialog didn't close")


def _number(x):
    return ("%.2f" % x).rstrip("0").rstrip(".")


def docs_format(what, *args):
    """Run one Format-menu change in Docs (hidden Firefox). True if done."""
    if PACE.dry:
        PACE.natural_delay(3.0)
        return True
    if not spacing_on() or FIREFOX_DRIVER is None:
        return False
    drv = FIREFOX_DRIVER
    firefox_lock_pause(True)
    try:
        for attempt in range(3):
            try:
                firefox_back_to_editor(drv)
                if what == "spacing":
                    line, before, after = args
                    firefox_menu("#docs-format-menu", r"^Line & paragraph spacing", r"^Custom spacing")
                    firefox_dialog({0: _number(line), 1: _number(before), 2: _number(after)})
                elif what == "indent":
                    left, hanging = args
                    firefox_menu("#docs-format-menu", r"^Align & indent", r"^Indentation options")
                    values = {0: _number(left), 1: "0"}
                    if hanging:
                        values[2] = _number(hanging)
                    firefox_dialog(values, special="Hanging" if hanging else "None")
                elif what == "normal":
                    firefox_menu("#docs-format-menu", r"^Paragraph styles", r"^Normal text",
                                 r"^Update .Normal text. to match")
                if not firefox_back_to_editor(drv):
                    raise Stopped
                return True
            except Stopped:
                raise
            except Exception as exc:
                problem = str(exc)
                for _ in range(2):
                    send("escape")
                    sleep(0.3)
                firefox_back_to_editor(drv)
        note(f"Couldn't set the {what} in Docs ({problem}).", "warn")
        return False
    finally:
        firefox_lock_pause(False)


def item_spacing(item):
    """(line spacing, space before pt, space after pt) of a paragraph."""
    line = item.get("line_spacing")
    if not isinstance(line, (int, float)) or line <= 0:
        line = 1.0
    before = item.get("eff_space_before") or 0
    after = item.get("eff_space_after") or 0
    return round(float(line), 2), round(float(before)), round(float(after))


def base_format(parts):
    """The usual body paragraph: its spacing, font and size (what Docs'
    "Normal text" gets set to)."""
    from collections import Counter
    spacing, fonts, sizes = Counter(), Counter(), Counter()
    for it in parts["body"]:
        if not it["text"].strip() or it["heading_level"] is not None or it.get("table_cell"):
            continue
        weight = len(it["text"])
        spacing[item_spacing(it)] += weight
        for run in it["runs"]:
            if run.get("font_name"):
                fonts[run["font_name"]] += len(run["text"])
            if run.get("font_size"):
                sizes[run["font_size"]] += len(run["text"])
    pick = lambda c: c.most_common(1)[0][0] if c else None
    return pick(spacing), pick(fonts), pick(sizes)


def picture_moves_cursor():
    """Inserting a picture in the hidden Firefox can leave Docs' cursor
    somewhere else (Docs puts it on the picture when the upload lands)."""
    return INPUT_BACKEND == "firefox"


def docs_size_now():
    """The size in Google Docs' size box (Firefox only; None = unknown)."""
    if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
        try:
            return float(FIREFOX_DRIVER.execute_script(_SIZE_BOX_JS))
        except Exception:
            return None
    return None


def _visible(item):
    return item["text"].replace("\f", "").strip()


def title_page_end(body):
    """Index of the first paragraph after a title page, or None.
    A title page = everything before the first page break near the start,
    as long as those lines are short (name, course, date...)."""
    end = None
    for i, item in enumerate(body[:40]):
        if "\f" in item["text"]:
            end = i + 1
            break
        if item.get("break_before") and i > 0:
            end = i
            break
    if not end or end >= len(body):
        return None
    lines = [_visible(x) for x in body[:end] if _visible(x)]
    if not lines or any(len(t.split()) > 25 for t in lines):
        return None
    return end


def looks_like_heading(body, pos):
    """A real Word heading, or a short line without a full stop that is
    followed by a long paragraph (e.g. "1. Introduction")."""
    item = body[pos]
    if item.get("heading_level") is not None:
        return True
    text = _visible(item)
    if (not text or item.get("in_table") or len(text.split()) > 12
            or "http" in text.lower() or not any(c.isalpha() for c in text)):
        return False
    numbered = re.match(r"^(\d+(\.\d+)*|[IVXivx]+|[A-Za-z])[.)]\s+\S", text)
    if text[-1] in ".;:," or (text[-1] in "!?" and not numbered):
        return False
    for nxt in body[pos + 1:pos + 4]:
        nxt_text = _visible(nxt)
        if nxt_text:
            return len(nxt_text.split()) >= 20
    return False


def paragraph_role(body, pos, title_end):
    """blank / pagebreak / title / heading / text - decides the breaks."""
    item = body[pos]
    if not _visible(item):
        return "pagebreak" if ("\f" in item["text"] or item.get("break_before")) else "blank"
    if title_end is not None and pos < title_end:
        return "title"
    if item.get("table_row"):
        return "row"
    if looks_like_heading(body, pos):
        return "heading"
    return "text"


class LiveWriter:
    def __init__(self, parts, keys=None, word_app=None, wpm=None, references_mode=None,
                 resume=None):
        self.protect_from_typos = False
        self.resume = resume              # continue a stopped document (see find_resume_point)
        self.parts = parts
        self.keys = keys or editor_keys()
        self.word_app = word_app
        self.wpm = wpm or random.uniform(MIN_WPM, MAX_WPM)
        self.references_mode = references_mode or "last"
        self.page_breaks = PAGE_BREAKS and self.references_mode == "last"
        self.refs_started = False
        self.typed_refs = []
        self.fmt = dict(NO_FORMAT)
        self.size = None
        self.font = None
        self.after_table = False   # cursor is in the empty line Docs keeps under a table
        self.cell_at = None        # the table cell the cursor is in (None = not in a table)
        self.table_ok = True       # False: this table couldn't be put in, cells go on lines
        self.base = base_format(parts) if COPY_SPACING else (None, None, None)
        self.normal_size = None     # "Normal text" size / font once set to the DOCX's
        self.normal_font = None
        self.doc = []
        self.cur = -1

    @staticmethod
    def layout(item):
        has_text = bool(item["text"].strip())
        kind = (item.get("eff_list_kind") or item["list_kind"]) if (uses_real_lists() and has_text) else None
        level = min(item.get("list_level") or 0, 8) if kind else 0
        indent = tab = 0
        if COPY_INDENTS and not item["list_kind"] and item["heading_level"] is None:
            first = item.get("eff_first_line") or 0
            left = (item.get("eff_left_indent") or 0) if first >= 0 else 0
            indent = max(0, min(int(round(left / 36.0)), 8))
            tab = has_text and first >= 18
        return kind, level, indent, tab

    def here(self):
        return self.layout(self.doc[self.cur]) if self.cur >= 0 else (None, 0, 0, False)

    def go_end(self):
        shortcut(self.keys["doc_end"])
        self.cur = len(self.doc) - 1

    def type_table_cell(self, item, continuing=False, offset=0):
        """One paragraph of a table cell (real tables). The first one puts
        the table in; Tab moves on to the next cell; after the last one the
        cursor goes down to the empty line Docs keeps under the table."""
        t = item["tbl"]
        if not continuing:
            if t["first"]:
                self.table_ok = insert_docs_table(t["rows"], t["cols"])
                self.cell_at = 0
            elif not self.table_ok:
                send("enter")                          # no table: each cell on its own line
            elif t["new_cell"]:
                for _ in range(t["cell"] - (self.cell_at or 0)):
                    send("tab")
                self.cell_at = t["cell"]
            else:
                send("enter")                          # another paragraph in the same cell
            if t["first"] and not self.table_ok:
                send("enter")
        if not continuing and t["first"] and self.table_ok:
            self.table_spacing(item)
        self.doc.insert(self.cur + 1, item)
        self.cur += 1
        if offset:
            self.fmt = self.format_before(item, offset)
        elif not self.table_ok:
            self.clear_formatting()
        else:
            if t["new_cell"] or continuing:
                self.cell_defaults()
            if item.get("alignment") and item["alignment"] != "left":
                shortcut(self.keys["align"][item["alignment"]])
        self.type_item(item, start=offset)
        if t["last"]:
            if self.table_ok:
                send("down")
                self.after_table = True
            self.cell_at = None
            self.table_ok = True

    def cell_defaults(self):
        """A fresh cell starts as "Normal text" (no bold...); read the real
        size and font from Docs' toolbar where possible."""
        self.fmt = dict(NO_FORMAT)
        self.style_defaults(None)
        if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None and not PACE.dry:
            size = docs_size_now()
            if size:
                self.size = int(round(size))
            try:
                self.font = FIREFOX_DRIVER.execute_script(_FONT_BOX_JS) or self.font
            except Exception:
                pass

    def table_spacing(self, item):
        """Right after the table goes in (cursor in its first cell): give all
        its cells the DOCX table's spacing in one go, if it differs."""
        if self.base[0] is None or not spacing_on():
            return
        t = item["tbl"]
        from collections import Counter
        spacings = Counter(item_spacing(it) for it in self.parts["body"]
                           if it.get("tbl") and it["tbl"]["id"] == t["id"] and it["text"].strip())
        if not spacings:
            return
        spacing = spacings.most_common(1)[0][0]
        if spacing == self.base[0]:
            return
        for _ in range(t["rows"] - 1):
            send("shift+down")
        for _ in range(t["cols"] - 1):
            send("shift+right")
        docs_format("spacing", *spacing)
        for key in self.keys["table_start"]:              # back to the first cell
            send(key)

    def into_table_cell(self, cell):
        """From the empty line under a table: up into it, to its first cell,
        then Tab along to `cell` and to the end of its text."""
        send("up")
        for key in self.keys["table_start"]:
            send(key)
        for _ in range(cell):
            send("tab")
        send("end")                 # Tab selects the cell's text: unselect, go to its end
        self.cell_at = cell

    def to_typing_spot(self):
        """Put the cursor back at the end of the paragraph being typed (the
        last body paragraph: at the very end, or just above the references
        when they're already at the bottom). Used around pictures, which can
        move Docs' cursor."""
        if PACE.dry or not picture_moves_cursor():
            return
        shortcut(self.keys["doc_end"])
        if self.refs_started:
            for _ in range(len(self.typed_refs) + 1):
                shortcut(self.keys["para_up"])
            shortcut("left")

    def apply_layout(self, item, inherited):
        kind, level, indent, _ = self.layout(item)
        ikind, ilevel, iindent, _ = inherited
        restart = bool(item.get("list_restart")) and kind == ikind
        if ikind and (ikind != kind or restart):
            for _ in range(ilevel):
                send("shift+tab")
            shortcut(self.keys["list"][ikind])
            ilevel = 0
        if kind and (kind != ikind or restart):
            shortcut(self.keys["list"][kind])
            ilevel = 0
        if kind:
            for _ in range(level - ilevel):
                send("tab")
            for _ in range(ilevel - level):
                send("shift+tab")
        if COPY_INDENTS:
            for _ in range(iindent):
                shortcut(self.keys["indent_less"])
            for _ in range(indent):
                shortcut(self.keys["indent_more"])

    def set_toggle(self, name, on):
        if self.fmt[name] != on:
            key = {"bold": f"{MOD}+b", "italic": f"{MOD}+i", "underline": f"{MOD}+u"}.get(name) \
                or self.keys.get(name)
            if not key:
                return
            if on and name in ("superscript", "subscript"):
                other = "subscript" if name == "superscript" else "superscript"
                self.set_toggle(other, False)
            shortcut(key)
            self.fmt[name] = on

    def all_toggles_off(self):
        for name in NO_FORMAT:
            self.set_toggle(name, False)

    def clear_formatting(self, level=None):
        shortcut(self.keys["clear_char"])
        self.fmt = dict(NO_FORMAT)
        self.style_defaults(level)

    def style_defaults(self, level=None):
        """What size/font the editor shows after clear formatting."""
        if self.keys.get("size_up"):
            self.size = DOCS_STYLE_SIZES.get(level, 11)
            self.font = DOCS_BASE_FONT
            if level is None and self.normal_size:
                self.size, self.font = self.normal_size, self.normal_font
        else:
            self.size = None
            self.font = None

    def set_font(self, name):
        if not (DOCX_TYPE_FONTS and self.keys.get("font_search")) or PACE.dry:
            return
        font = docs_font_for(name)
        if not font or font == self.font:
            return
        if pick_docs_font(font):
            self.font = font

    def set_size(self, size):
        box = self.keys["font_size_box"]
        if DOCX_TYPE_FONT_SIZES and self.keys.get("size_up") and size:
            target = int(round(size))
            current = self.size if self.size is not None else docs_size_now()
            if current is None or PACE.dry:
                return
            steps = max(-60, min(60, target - int(round(current))))
            key = self.keys["size_up"] if steps > 0 else self.keys["size_down"]
            if steps:
                pause(random.uniform(*DOCX_FORMAT_PAUSE))
            for _ in range(abs(steps)):
                send(key)
            self.size = target
            return
        if DOCX_TYPE_FONT_SIZES and box and size and size != self.size:
            shortcut(box)
            type_literal(f"{size:g}")
            shortcut("enter")
            self.size = size

    def start_paragraph(self, item, inherited=(None, 0, 0, False), after_heading=False):
        self.clear_formatting()
        level = item["heading_level"]
        if level is not None:
            shortcut(self.keys["heading"](level or 1))
        elif after_heading:
            shortcut(self.keys["normal"])
        self.style_defaults(level)
        shortcut(self.keys["align"][item["alignment"] or "left"])
        self.apply_layout(item, inherited)
        self.paragraph_format(item)

    def paragraph_format(self, item):
        """Spacing / hanging indent that differ from "Normal text" (clear
        formatting just reset them)."""
        if not spacing_on() or not item["text"].strip():
            return
        if self.base[0] is None:
            return
        spacing = item_spacing(item)
        if spacing != self.base[0] or item["heading_level"] is not None:
            docs_format("spacing", *spacing)
        first = item.get("eff_first_line") or 0
        if first < 0 and not item["list_kind"]:
            left = max(0.0, ((item.get("eff_left_indent") or 0) + first) / 72.0)
            docs_format("indent", left, -first / 72.0)

    def setup_normal_style(self):
        """Once, in the empty first line: set "Normal text" to the DOCX's
        usual spacing, font and size, so every cleared line starts like that."""
        spacing, font, size = self.base
        if spacing is None or not spacing_on():
            return
        self.clear_formatting()
        if font:
            self.set_font(font)
        if size:
            self.set_size(size)
        docs_format("spacing", *spacing)
        if not docs_format("normal"):
            return
        self.clear_formatting()
        if PACE.dry:
            self.normal_size = int(round(size)) if size else None
            self.normal_font = docs_font_for(font) if font else None
        else:
            try:
                self.normal_size = int(round(float(FIREFOX_DRIVER.execute_script(_SIZE_BOX_JS))))
                self.normal_font = FIREFOX_DRIVER.execute_script(_FONT_BOX_JS) or DOCS_BASE_FONT
            except Exception:
                self.normal_size = int(round(size)) if size else None
                self.normal_font = docs_font_for(font) if font else None
        self.style_defaults(None)

    def format_before(self, item, offset):
        """The formatting of the character just before `offset` - what the
        editor will continue with when the cursor sits right after it."""
        fmt = dict(NO_FORMAT)
        pos = len(item["prefix"])
        if offset <= pos:
            return fmt
        for run in item["runs"]:
            end = pos + len(run["text"])
            if offset <= end:
                char = run["text"][offset - pos - 1]
                fmt["bold"], fmt["italic"], fmt["underline"] = \
                    bool(run["bold"]), bool(run["italic"]), bool(run["underline"])
                fmt["strike"] = bool(run.get("strike"))
                # The text typed there had this size and font, and Docs
                # carries them on from the cursor.
                if self.keys.get("size_up"):
                    if DOCX_TYPE_FONT_SIZES and run.get("font_size"):
                        self.size = int(round(run["font_size"]))
                    if DOCX_TYPE_FONTS and docs_font_for(run.get("font_name")):
                        self.font = docs_font_for(run.get("font_name"))
                for _, sup, sub in script_pieces(char, run):
                    fmt["superscript"], fmt["subscript"] = sup, sub
                return fmt
            pos = end
        return fmt

    def type_item(self, item, start=0, tab_done=False):
        """Type a paragraph's text. start > 0 continues a paragraph that was
        typed up to that character (the cursor must be right after it)."""
        full_text = item["prefix"] + "".join(run["text"] for run in item["runs"])
        typed_offset = start
        set_progress(text=full_text, position=start, context="typing paragraph")

        def progress(delta):
            nonlocal typed_offset
            typed_offset += delta
            set_progress(position=min(typed_offset, len(full_text)))

        reanchor = None
        if self.references_mode == "last" and REANCHOR_AFTER_EVERY_SENTENCE:
            reanchor = lambda: shortcut(self.keys["doc_end"])

        if self.layout(item)[3] and start == 0 and not tab_done:
            if item["runs"]:                         # the indent in the text's own font
                self.set_font(item["runs"][0].get("font_name"))
                self.set_size(item["runs"][0].get("font_size"))
            send("tab")
        prefix = item["prefix"][start:]
        if prefix:
            type_literal(prefix)
            progress(len(prefix))
        run_start = len(item["prefix"])
        link_url, link_len = None, 0           # the link being typed, and its length so far
        make_links = bool(self.keys.get("link")) and not any(item is r for r in self.parts["refs"])
        for run in item["runs"]:
            run_text = run["text"]
            run_end = run_start + len(run_text)
            if run_end <= start:                  # already typed
                run_start = run_end
                continue
            run_text = run_text[max(start - run_start, 0):]
            run_start = run_end
            url = run.get("link") if make_links else None
            if link_url and url != link_url:
                apply_docs_link(link_len, link_url)
                link_len = 0
            link_url = url
            self.set_toggle("bold", run["bold"])
            self.set_toggle("italic", run["italic"])
            self.set_toggle("underline", run["underline"])
            self.set_toggle("strike", bool(run.get("strike")))
            self.set_font(run.get("font_name"))
            self.set_size(run["font_size"])
            for n, piece in enumerate(run_text.split("\n")):
                if n:
                    send("shift+enter")
                if not self.page_breaks:
                    piece = piece.replace("\f", "")
                for text, sup, sub in script_pieces(piece, run):
                    self.set_toggle("superscript", sup)
                    self.set_toggle("subscript", sub)
                    if url:
                        link_len += len(text) + (n > 0)
                    type_like_a_human(
                        text,
                        allow_typos=DOCX_ALLOW_TYPOS and not (sup or sub),
                        allow_unfixed=not (self.protect_from_typos or url
                                           or item is self.parts.get("ref_heading")
                                           or item.get("heading_level") is not None),
                        wpm=self.wpm * random.uniform(0.9, 1.1),
                        after_sentence=reanchor,
                        progress_callback=progress,
                        instant=PASTE_REFERENCES and any(item is r for r in self.parts["refs"]),
                    )
        if link_url and link_len:
            apply_docs_link(link_len, link_url)
        if self.page_breaks and item["text"].endswith("\f") and start < len(item["text"]):
            self.after_table = True        # Ctrl+Enter left the cursor on a fresh line: use it
        if item.get("images") and INSERT_IMAGES:
            for img in item["images"]:
                self.to_typing_spot()
                insert_image(img)
            self.to_typing_spot()
        self.all_toggles_off()
        for _ in range(item.get("blank_lines_after", 0)):
            send("shift+enter")
        if self.word_app is not None and not PACE.dry:
            word_polish_just_typed(self.word_app, item)

    def new_paragraph(self, item):
        inherited = self.here()
        after_heading = self.cur >= 0 and self.doc[self.cur]["heading_level"] is not None
        if self.after_table:
            # Docs keeps an empty line under every table: use it.
            self.after_table = False
            if item.get("break_before") and self.page_breaks:
                send(f"{MOD}+enter")
        elif item.get("break_before") and self.page_breaks and self.cur >= 0:
            send(f"{MOD}+enter")
        else:
            send("enter")
        self.doc.insert(self.cur + 1, item)
        self.cur += 1
        self.start_paragraph(item, inherited, after_heading)
        self.type_item(item)

    def add_references(self, ref_positions, come_back=True):
        if not ref_positions:
            return
        under_table = self.after_table and come_back
        if under_table:
            self.after_table = False     # keep that empty line for the body's next paragraph
        refs = self.parts["refs"]
        if LIVE_STATUS:
            live_refresh(state="Typing",
                         now_typing=f"{len(ref_positions)} reference(s) at the bottom")
        else:
            say(f"  -> adding {len(ref_positions)} reference(s) at the bottom")
        pause(random.uniform(*PAUSE_BEFORE_REFERENCES))

        for n, ref_pos in enumerate(sorted(ref_positions)):
            if n:
                self.between_references()
            if not self.refs_started:
                self.new_paragraph(self.parts["ref_heading"])
                self.refs_started = True
                self.new_paragraph(refs[ref_pos])
                self.typed_refs.append(ref_pos)
                continue
            self.go_end()
            insert_at = sum(1 for p in self.typed_refs if p < ref_pos)
            after = len(self.typed_refs) - insert_at
            if after == 0:
                self.new_paragraph(refs[ref_pos])
            else:
                for _ in range(after):
                    shortcut(self.keys["para_up"])
                target = len(self.doc) - after
                self.clear_formatting()
                self.paragraph_format(refs[ref_pos])
                self.type_item(refs[ref_pos])
                send("enter")
                self.doc.insert(target, refs[ref_pos])
                self.cur = target + 1
            self.typed_refs.insert(insert_at, ref_pos)

        if come_back:
            shortcut(self.keys["doc_end"])
            for _ in range(len(self.typed_refs) + 1):
                shortcut(self.keys["para_up"])
            shortcut("left")
            heading = next(i for i, x in enumerate(self.doc) if x is self.parts["ref_heading"])
            self.cur = heading - 1
            self.after_table = under_table
            pause(random.uniform(*PAUSE_AFTER_REFERENCES))
        pause_point("references")

    def between_references(self):
        """The wait after putting in one reference, before the next."""
        if PASTE_REFERENCES:
            pause(random.uniform(*PAUSE_BETWEEN_REFERENCES))
            pause_point("reference")

    def tail_sequence(self):
        return last_mode_tail(self.parts)

    def continue_paragraph(self, item, offset, exists):
        """First paragraph of a continued run. offset > 0: it's partly typed
        and the cursor is right after the typed part. exists: an empty
        paragraph for it is already there (Enter was pressed)."""
        if offset > 0:
            self.doc.insert(self.cur + 1, item)
            self.cur += 1
            self.fmt = self.format_before(item, offset)
            self.type_item(item, start=offset)
        elif exists:
            inherited = self.here()
            after_heading = self.cur >= 0 and self.doc[self.cur]["heading_level"] is not None
            self.doc.insert(self.cur + 1, item)
            self.cur += 1
            tab_done = bool(self.resume and self.resume.get("tab_done"))
            if not tab_done:
                self.start_paragraph(item, inherited, after_heading)
            self.type_item(item, tab_done=tab_done)
        elif self.cur < 0:
            self.doc, self.cur = [item], 0
            self.start_paragraph(item)
            self.type_item(item)
        else:
            self.new_paragraph(item)

    def resume_setup(self, body):
        """Rebuild the model of what's already in the doc and move the cursor
        to where typing stopped. Returns (start position, offset, enters)."""
        r = self.resume
        start, offset, enters = r["index"], r["offset"], r["enters"]
        typed_refs = sorted(r.get("typed_refs", []))
        # Finish half-typed reference lines and remove stray empty lines at
        # the bottom (from the bottom up, so earlier positions stay valid).
        total = r.get("paragraphs", 0)
        for fix in sorted(r.get("fixes", []), key=lambda f: f[1], reverse=True):
            shortcut(self.keys["doc_end"])
            if fix[0] == "insert":
                # To the start of that line, then just past the half-typed part.
                for _ in range(total - fix[1]):
                    shortcut(self.keys["para_up"])
                for _ in range(fix[4]):
                    send("right")
                self.fmt = self.format_before(fix[2], fix[3])
                self.type_item(fix[2], start=fix[3])
                send("enter")
                total += 1
                continue
            below = total - 1 - fix[1]
            for _ in range(below):
                shortcut(self.keys["para_up"])
            if below:
                shortcut("left")
            if fix[0] == "finish":
                fix_item, fix_at = fix[2], fix[3]
                self.fmt = self.format_before(fix_item, fix_at)
                self.type_item(fix_item, start=fix_at)
            else:
                for _ in range(fix[2] + 1):
                    send("backspace")
                total -= 1
        upto = min(start, len(body))
        self.doc = [it for n, it in enumerate(body[:upto]) if not (it.get("soft_blank") and n > 0)]
        # Empty paragraphs (Enters) already there cover blank lines first.
        pics = list(r.get("pictures") or [])
        while enters and start < len(body) and not _visible(body[start]):
            if "\f" in body[start]["text"] and self.page_breaks:
                # A typed page break leaves two empty paragraphs: the one holding
                # the break, and the fresh one after it, which the next
                # paragraph uses. Only one: the break isn't typed yet.
                if enters < 2:
                    break
                self.doc.append(body[start])
                start, enters = start + 1, enters - 1
                pics = pics[1:]
                continue
            had_picture = pics.pop(0) if pics else True
            if body[start].get("images") and not had_picture:
                break                     # the line is there but its picture isn't yet
            self.doc.append(body[start])
            start, enters = start + 1, enters - 1
        self.cur = len(self.doc) - 1
        if (typed_refs or r.get("heading_done")) and self.parts["ref_heading"] is not None:
            self.doc += [self.parts["ref_heading"]] + [self.parts["refs"][i] for i in typed_refs]
            self.refs_started = True
            self.typed_refs = list(typed_refs)
            # Cursor to the end of the last body paragraph, above the references.
            shortcut(self.keys["doc_end"])
            for _ in range(len(typed_refs) + 1):
                shortcut(self.keys["para_up"])
            shortcut("left")
        else:
            shortcut(self.keys["doc_end"])
        if r.get("in_table"):
            # The cursor is on the empty line under the unfinished table.
            if start < len(body) and body[start].get("tbl"):
                t = body[start]["tbl"]
                self.into_table_cell(t["cell"])
                before = sum(1 for it in body[:start]
                             if it.get("tbl") and it["tbl"]["id"] == t["id"] and it["tbl"]["cell"] == t["cell"])
                for _ in range(before):              # a later paragraph of the same cell
                    send("down")
                if before:
                    send("end")
            else:
                self.after_table = True              # table done: type on the line under it
            return start, offset, 0
        if offset > 0:
            # Remove stray empty lines below the half-typed paragraph, so the
            # cursor ends up right after its last typed letter.
            for _ in range(r.get("stray_empty", 0)):
                send("backspace")
        return start, offset, enters

    def resume_tail(self, body):
        """Continue a 'last'-mode run that stopped after the body: in the
        reference heading, the references, or what follows them."""
        r = self.resume
        seq = self.tail_sequence()
        j = r["index"] - len(body)
        self.doc = [it for n, it in enumerate(body) if not (it.get("soft_blank") and n > 0)]
        self.doc += seq[:j]
        self.cur = len(self.doc) - 1
        shortcut(self.keys["doc_end"])
        if r.get("in_table"):
            self.after_table = True          # the empty line under the body's last table
        if j >= len(seq):
            return
        self.continue_paragraph(seq[j], r["offset"], r["enters"] > 0)
        prev = seq[j]
        for item in seq[j + 1:]:
            if any(item is x for x in self.parts["refs"]) and any(prev is x for x in self.parts["refs"]):
                self.between_references()
            self.new_paragraph(item)
            prev = item
        if any(it in self.parts["refs"] for it in seq[j:]):
            pause_point("references")

    def run(self):
        body = self.parts["body"]
        if self.resume and self.references_mode == "last" and self.resume["index"] >= len(body):
            self.resume_tail(body)
            return self._finish_summary()
        has_refs = bool(self.parts["refs"]) and self.parts["ref_heading"] is not None
        per_paragraph, uncited = plan_citations(self.parts) if has_refs else ({}, [])
        if self.references_mode == "last":
            per_paragraph, uncited = {}, list(range(len(self.parts["refs"])))
        # References cited inside a table are added after the whole table.
        moved = {}
        for p_, rs in per_paragraph.items():
            t_ = body[p_].get("tbl") if p_ < len(body) else None
            if t_ and not t_["last"]:
                end = next(q for q in range(p_, len(body)) if body[q].get("tbl", {}).get("last"))
                moved.setdefault(end, []).extend(rs)
            else:
                moved.setdefault(p_, []).extend(rs)
        per_paragraph = {p_: sorted(set(rs)) for p_, rs in moved.items()}

        start, start_offset, start_enters = 0, 0, 0
        if self.resume and spacing_on() and self.base[0] is not None:
            # The first run set "Normal text" to the DOCX's usual font and size.
            spacing, font, size = self.base
            self.normal_size = int(round(size)) if size else None
            self.normal_font = docs_font_for(font) if font else None
        if self.resume:
            done_refs = set(self.resume.get("typed_refs", []))
            per_paragraph = {p: [r for r in rs if r not in done_refs]
                             for p, rs in per_paragraph.items()}
            uncited = [r for r in uncited if r not in done_refs]
            start, start_offset, start_enters = self.resume_setup(body)
            # References owed by paragraphs that are already typed: add them
            # now (they were being added when it stopped).
            owed = []
            for p_, rs in list(per_paragraph.items()):
                if p_ < start:
                    owed += [r for r in rs if r not in owed]
                    del per_paragraph[p_]
            if owed and start_offset == 0 and start_enters == 0 and has_refs:
                self.add_references(sorted(owed), come_back=True)
            else:
                uncited = sorted(set(uncited) | set(owed))

        title_end = title_page_end(body)
        pending = None          # the break owed before the next line with text
        just_had_big_break = False
        for pos, item in enumerate(body):
            if item.get("soft_blank") and pos > 0:
                continue
            if pos < start:
                continue                        # already in the doc
            if item.get("tbl"):
                t_ = item["tbl"]
                self.protect_from_typos = False
                if self.resume and pos == start and self.resume.get("in_table"):
                    self.type_table_cell(item, continuing=True, offset=start_offset)
                else:
                    if t_["first"] and pending:
                        pause_point(pending)
                    elif t_["new_cell"] and t_["cell"] % t_["cols"] == 0:
                        pause_point("line")             # a short pause between rows
                    pause(random.uniform(0.15, 0.6))
                    self.type_table_cell(item)
                pending = "paragraph" if t_["last"] else None
                if has_refs and pos in per_paragraph:
                    self.add_references(per_paragraph[pos], come_back=True)
                continue
            role = paragraph_role(body, pos, title_end)
            # No left-in typos on the title page or in headings.
            self.protect_from_typos = role in ("title", "heading")
            set_progress(paragraph=pos + 1, total_paragraphs=len(body), text="", position=0,
                         context="starting paragraph")
            if DOCX_SHOW_PROGRESS and role not in ("blank", "pagebreak"):
                preview = item["text"].strip().replace("\n", " ")
                if LIVE_STATUS:
                    pct = pos / len(body) * 100 if body else 0
                    live_refresh(state="Typing",
                                 paragraph=f"{pos + 1} of {len(body)} ({pct:.0f}% done)",
                                 now_typing=shorten(preview, value_room()))
                else:
                    preview = preview[:60] + "..." if len(preview) > 63 else preview
                    say(f"Paragraph {pos + 1}/{len(body)} {PACE.status()}: {preview}")
            if self.resume and pos == start:
                self.continue_paragraph(item, start_offset, start_enters > 0)
            elif pos == 0:
                self.doc, self.cur = [item], 0
                self.setup_normal_style()
                self.start_paragraph(item)
                self.type_item(item)
            elif role in ("blank", "pagebreak"):
                # Empty lines and page breaks are typed straight away; the
                # break waits until just before the next line with text.
                pause(random.uniform(0.15, 0.5))
                self.new_paragraph(item)
            else:
                if title_end is not None and pos == title_end:
                    kind = "section"            # title page done -> one big break
                elif role == "heading":
                    # A big break before each heading - unless one was just
                    # taken and only a short line has been typed since.
                    kind = "line" if just_had_big_break else "section"
                else:
                    kind = pending
                if kind:
                    pause_point(kind)
                if kind == "section":
                    just_had_big_break = True
                elif role == "text" and len(_visible(item).split()) >= 20:
                    just_had_big_break = False
                pending = None
                pause(random.uniform(*PAUSE_BETWEEN_PARAGRAPHS))
                self.new_paragraph(item)
            if has_refs and pos in per_paragraph:
                self.add_references(per_paragraph[pos], come_back=True)
            if role in ("title", "row"):
                pending = "line"                # short pause between table rows
            elif role == "heading":
                pending = "line"                # short pause after a heading
            elif role == "text":
                pending = "paragraph"

        if has_refs and uncited:
            if self.references_mode == "as_you_go":
                say(f"{len(uncited)} reference(s) weren't matched to a paragraph; adding them now.")
            if self.refs_started:
                self.go_end()
            self.add_references(uncited, come_back=False)
        elif not has_refs and self.parts["ref_heading"] is not None:
            self.new_paragraph(self.parts["ref_heading"])

        if self.parts["trailing"]:
            self.go_end()
            for item in self.parts["trailing"]:
                if not item.get("soft_blank"):
                    self.new_paragraph(item)
        self._finish_summary()

    def _finish_summary(self):
        typed = [i for i in self.doc if i["text"].strip()]
        words = sum(len(i['text'].split()) for i in typed)
        if not PACE.dry:
            run_status("Typed", f"document has {len(typed)} paragraphs, {words:,} words")
            run_status("Paragraph", None)
            run_status("Now typing", None)
        if not LIVE_STATUS:
            say(f"\nTyped {len(typed)} paragraphs, {words} words.")


# ============================================================
# CONTINUING A STOPPED DOCUMENT
# ============================================================
#
# Reads what's already in the doc, finds where in the original DOCX the
# typing stopped (also mid-word, and despite left-in typos), and gives
# LiveWriter a resume point: which paragraph, how far into it, and how many
# empty paragraphs (Enters) already exist after the last typed text.

PICTURE_MARK = "\ufffc"


_QUOTES = str.maketrans({"‘": "'", "’": "'", "“": '"', "”": '"',
                         "–": "-", "—": "-", " ": " "})


def _norm(text):
    return plain_text(text).translate(_QUOTES).lower()


def item_typed_text(item):
    """The paragraph's characters in the order type_item() types them."""
    return item["prefix"] + "".join(run["text"] for run in item["runs"])


def _similar(a, b, cutoff=0.7):
    return a == b or difflib.SequenceMatcher(None, a, b).ratio() >= cutoff


def find_resume_point(seq, typed_paragraphs):
    """seq = the original paragraphs in typing order; typed_paragraphs = the
    paragraph texts already in the doc. Returns a dict with index, offset,
    enters, last_words, next_words - or None if nothing matches."""
    otoks = []                                   # (word, item index, start, end)
    for idx, item in enumerate(seq):
        text = item_typed_text(item)
        for m in re.finditer(r"\S+", text):
            otoks.append((_norm(m.group()), idx, m.start(), m.end()))
    pictures = [PICTURE_MARK in t for t in typed_paragraphs]
    typed_paragraphs = [t.replace(PICTURE_MARK, "") for t in typed_paragraphs]
    typed_text = "\n".join(typed_paragraphs)
    ptoks = [_norm(w) for w in re.findall(r"\S+", typed_text)]
    if not otoks:
        return None
    if not ptoks:
        # Nothing typed yet (maybe some empty lines): each existing empty
        # paragraph stands for one of the first paragraphs.
        return {"index": 0, "offset": 0, "enters": len(typed_paragraphs),
                "pictures": pictures,
                "last_words": "", "next_words": " ".join(
                    " ".join(item_typed_text(i) for i in seq[:4]).split()[:8])}
    ow = [t[0] for t in otoks]
    blocks = [b for b in difflib.SequenceMatcher(None, ow, ptoks, autojunk=False)
              .get_matching_blocks() if b.size]
    good = [b for b in blocks if b.size >= 2] or blocks
    if good:
        last = good[-1]
        a, b = last.a + last.size, last.b + last.size
    else:
        a = b = 0                                 # only a fragment of the first word
    tail = ptoks[b:]
    mid = None
    for n, word in enumerate(tail):
        if a >= len(ow):
            break
        if n < len(tail) - 1:
            a += 1                                # a word with a left-in typo
            continue
        target = ow[a]
        as_start = difflib.SequenceMatcher(None, word, target[:len(word)]).ratio()
        as_whole = difflib.SequenceMatcher(None, word, target).ratio()
        if len(word) < len(target) and as_start >= 0.6 and as_start > as_whole:
            mid = len(word)                       # stopped inside this word
        else:
            a += 1

    if mid is not None:
        _, idx, start, _ = otoks[a]
        offset = start + mid
    elif a == 0:
        idx, offset = otoks[0][1], 0
    else:
        _, idx, _, end = otoks[a - 1]
        offset = end
        text = item_typed_text(seq[idx])
        # Spaces / Tabs / line breaks already typed after that word (e.g.
        # between table cells, or a Shift+Enter just typed).
        last_para = typed_paragraphs[-1] if typed_paragraphs else ""
        typed_ws = len(last_para) - len(last_para.rstrip(" \t\n")) if last_para.strip() else \
            len(typed_text) - len(typed_text.rstrip(" \t"))
        while typed_ws and offset < len(text) and text[offset] in " \t\n":
            offset += 1
            typed_ws -= 1
    text = item_typed_text(seq[idx])
    enters = 0
    for para in reversed(typed_paragraphs):
        if para.strip():
            break
        enters += 1
    last_text = max((n for n, t in enumerate(typed_paragraphs) if t.strip()), default=None)
    picture_owed = bool(seq[idx].get("images")) and not enters and \
        last_text is not None and not pictures[last_text]
    if not text[offset:].strip() and mid is None and not picture_owed:
        idx, offset = idx + 1, 0                  # that paragraph is finished
    else:
        enters = 0                                # still inside a paragraph
    last_words = " ".join(re.findall(r"\S+", typed_text)[-8:])
    rest = ""
    if idx < len(seq):
        rest = item_typed_text(seq[idx])[offset:]
        for item in seq[idx + 1:idx + 4]:
            rest += " " + item_typed_text(item)
    next_words = " ".join(rest.split()[:8])
    # Empty lines after the last typed text that aren't Enters for the next
    # paragraph (continuing mid-paragraph): they must be removed first, or
    # the rest of the paragraph would land on a new line.
    stray = 0
    if offset > 0 or mid is not None:
        for para, pic in zip(reversed(typed_paragraphs), reversed(pictures)):
            if para.strip() or pic:
                break
            stray += 1
    tab_done = bool(enters) and "\t" in typed_paragraphs[-1] and not typed_paragraphs[-1].strip()
    return {"index": idx, "offset": offset, "enters": enters, "tab_done": tab_done,
            "stray_empty": stray,
            "pictures": pictures[len(pictures) - enters:] if enters else [],
            "last_words": last_words, "next_words": next_words}


def last_mode_tail(parts):
    """What 'references at the end' mode types after the body, in order."""
    seq = [parts["ref_heading"]] if parts["ref_heading"] is not None else []
    if parts["ref_heading"] is not None:
        seq += list(parts["refs"])
    seq += [t for t in parts["trailing"] if not t.get("soft_blank")]
    return seq


def plan_resume(parts, typed, references_mode):
    """Where to continue, for either reference mode. In 'as you go' mode the
    references section at the bottom is matched separately."""
    body, heading, refs = parts["body"], parts["ref_heading"], parts["refs"]
    cells = list(getattr(typed, "cells", ()) or ())
    typed_refs = []
    fixes = []        # ("finish", paragraph, item, offset) / ("delete", paragraph, length)
    heading_done = False
    body_typed = typed
    if references_mode == "as_you_go" and heading is not None:
        want = _norm(item_typed_text(heading)).strip()
        texts = [_norm(item_typed_text(r)) for r in refs]
        cuts = [i for i, t in enumerate(typed) if _norm(t).strip() == want]
        if not cuts:
            # Stopped while typing the References heading itself (last line)?
            last = max((i for i, t in enumerate(typed) if t.strip()), default=None)
            part = _norm(typed[last]).strip() if last is not None else ""
            if part and len(part) < len(want) and want.startswith(part) and \
                    part not in {_norm(item_typed_text(x)).strip() for x in body}:
                # Could also be the start of the next body paragraph ("R" for
                # "Rain..."): only the heading if references are due by now.
                spot_before = find_resume_point(body, typed[:last])
                per_paragraph, uncited = plan_citations(parts)
                due_now = spot_before is not None and (
                    any(p_ < spot_before["index"] for p_ in per_paragraph)
                    or (spot_before["index"] >= len(body) and uncited))
                starts_body = spot_before is not None and spot_before["index"] < len(body) and \
                    _norm(item_typed_text(body[spot_before["index"]])).strip().startswith(part)
                if due_now and not (starts_body and typed[last].startswith("\t")):
                    fixes.append(("finish", last, heading, len(typed[last])))
                    cuts = [last]
        if cuts:
            heading_done = True
            body_typed = typed[:cuts[-1]]
            # Which references were due by now (their paragraph is typed):
            # breaks ties between references that start the same way.
            spot_body = find_resume_point(body, body_typed)
            due = set(range(len(refs)))
            if spot_body is not None and refs:
                per_paragraph, uncited = plan_citations(parts)
                due = {r for p_, rs in per_paragraph.items() if p_ < spot_body["index"] for r in rs}
                if spot_body["index"] >= len(body):
                    due |= set(uncited)

            def pick(scores):
                order = sorted(range(len(scores)), key=lambda i: (scores[i], i in due), reverse=True)
                top = scores[order[0]]
                tied = [i for i in order if scores[i] >= top - 1e-9]
                return next((i for i in tied if i in due), tied[0])

            for n, t in enumerate(typed[cuts[-1] + 1:], cuts[-1] + 1):
                if not t.strip():
                    fixes.append(("delete", n, len(t)))        # stray empty line
                    continue
                if not refs:
                    continue
                nt = _norm(t)
                # A reference being inserted above another one stops glued to
                # the front of it ("Buttle ... headwSharpe, D. R. ..."):
                # finish it in place, then split the line.
                glued = None
                for y, ty in enumerate(texts):
                    if len(nt) > len(ty) and \
                            difflib.SequenceMatcher(None, nt[-len(ty):], ty).ratio() >= 0.9:
                        head = t[:len(t) - len(ty)]
                        nh = _norm(head)
                        starts = [difflib.SequenceMatcher(None, nh, x[:len(nh)]).ratio()
                                  if i not in typed_refs and i != y else 0
                                  for i, x in enumerate(texts)]
                        best = pick(starts)
                        if starts[best] >= 0.8:
                            spot = find_resume_point([refs[best]], [head])
                            if spot and spot["index"] in (0, 1):
                                at = spot["offset"] if spot["index"] == 0 else \
                                    len(item_typed_text(refs[best]))
                                glued = ("insert", n, refs[best], at, len(head))
                                typed_refs += [r for r in (best, y) if r not in typed_refs]
                        break
                if glued:
                    fixes.append(glued)
                    continue
                whole = [difflib.SequenceMatcher(None, nt, x).ratio() for x in texts]
                best = max(range(len(refs)), key=whole.__getitem__)
                if whole[best] >= 0.75 and len(nt) >= len(texts[best]):
                    if best not in typed_refs:
                        typed_refs.append(best)
                    continue
                # A reference that was being typed when it stopped: finish it.
                # (Only references not typed yet - several can start alike.)
                starts = [0 if i in typed_refs else
                          difflib.SequenceMatcher(None, nt, x[:len(nt)]).ratio()
                          for i, x in enumerate(texts)]
                best = pick(starts)
                if starts[best] >= 0.8 and best not in typed_refs:
                    spot = find_resume_point([refs[best]], [t])
                    if spot and spot["index"] == 0:
                        fixes.append(("finish", n, refs[best], spot["offset"]))
                    typed_refs.append(best)
        seq = body
    else:
        seq = body + last_mode_tail(parts)
    # Stopped inside a real table (it's the last thing in the body so far):
    # its empty cells and the empty line under it aren't Enters for blank
    # lines - leave them out, and continue inside the table.
    in_table = False
    body_cells = cells[:len(body_typed)]
    if any(body_cells):
        last_text = max((i for i, t in enumerate(body_typed)
                         if t.replace(PICTURE_MARK, "x").strip()), default=-1)
        last_cell = max(i for i, c in enumerate(body_cells) if c)
        if last_text <= last_cell:
            in_table = True
            body_typed = list(body_typed[:last_text + 1])
    point = find_resume_point(seq, body_typed)
    if point is not None and in_table:
        point["enters"], point["stray_empty"] = 0, 0
        point["in_table"] = True
    if point is not None and references_mode != "as_you_go" and point["offset"] == 0 \
            and point["enters"] and point["index"] < len(body) \
            and not any(_visible(it) or it.get("images") for it in body[point["index"]:]):
        left = point["enters"]
        for n, it in enumerate(body[point["index"]:], point["index"]):
            if it.get("soft_blank") and n > 0:
                continue
            is_break = "\f" in it["text"] and PAGE_BREAKS
            if left < (2 if is_break else 1):
                break
            left -= 1
        else:
            point["index"], point["enters"] = len(body), left
    if point is not None:
        point["typed_refs"] = sorted(typed_refs)
        point["heading_done"] = heading_done
        point["fixes"] = fixes
        point["paragraphs"] = len(typed)
    return point


def docx_paragraph_texts(source):
    """Paragraph texts of a .docx (path or bytes), tables included in order."""
    document = Document(io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else str(source))
    texts = []
    body = document.element.body
    def text_of(p):
        # A picture counts as one PICTURE_MARK, so an empty-looking line that
        # holds a picture isn't mistaken for a missing picture.
        pics = sum(1 for el in p.iter() if el.tag.rsplit("}", 1)[-1] in ("drawing", "pict"))
        return Paragraph(p, document).text + PICTURE_MARK * pics

    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            texts.append(text_of(child))
        elif tag == "tbl":
            for p in child.iter():
                if p.tag.rsplit("}", 1)[-1] == "p":
                    texts.append(text_of(p))
    return texts


_DOC_HTML_JS = """
const done = arguments[arguments.length - 1];
fetch(arguments[0], {credentials: 'include'})
  .then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); })
  .then(text => done({ok: true, html: text}))
  .catch(e => done({ok: false, error: String(e)}));
"""


class _DocsHTML(html.parser.HTMLParser):
    """Paragraph texts from Google Docs' simple (mobilebasic) page: each
    p / heading / list item is one paragraph, <br> a line break and each
    picture one PICTURE_MARK."""
    BLOCKS = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "li"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.inside, self.divs, self.cur, self.paras = False, 0, None, []
        self.tds, self.cells = 0, []      # inside a table cell? / per paragraph

    def _close(self):
        self.paras.append("".join(self.cur))
        self.cells.append(self.tds > 0)

    def handle_starttag(self, tag, attrs):
        if not self.inside:
            if tag == "div" and "doc-content" in (dict(attrs).get("class") or ""):
                self.inside, self.divs = True, 1
            return
        if tag == "div":
            self.divs += 1
        elif tag == "td":
            self.tds += 1
        elif tag in self.BLOCKS:
            if self.cur is not None:
                self._close()
            self.cur = []
        elif tag == "br" and self.cur is not None:
            self.cur.append("\n")
        elif tag == "img" and self.cur is not None:
            self.cur.append(PICTURE_MARK)

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag):
        if not self.inside:
            return
        if tag in self.BLOCKS and self.cur is not None:
            self._close()
            self.cur = None
        elif tag == "td":
            self.tds = max(0, self.tds - 1)
        elif tag == "div":
            self.divs -= 1
            if self.divs == 0:
                self.inside = False

    def handle_data(self, data):
        if self.inside and self.cur is not None:
            self.cur.append(data)


class TypedParagraphs(list):
    """Paragraph texts read back from the doc; .cells[i] = paragraph i is
    inside a table."""
    cells = ()


def docs_html_paragraphs(page):
    parser = _DocsHTML()
    parser.feed(page)
    parser.close()
    out = TypedParagraphs(parser.paras)
    out.cells = list(parser.cells)
    return out


def typed_paragraphs_from_firefox():
    """Read what's in the Google Doc open in the hidden Firefox, through
    Docs' simple view of it. Returns paragraph texts, or None (with a
    message) if that didn't work."""
    try:
        url = FIREFOX_DRIVER.current_url or ""
    except Exception:
        url = ""
    m = re.match(r"(https://docs\.google\.com/document/(?:u/\d+/)?d/[^/?#]+)", url)
    if not m:
        flash("The hidden Firefox isn't on a Google Doc, so it can't read it.", "bad")
        return None
    try:
        FIREFOX_DRIVER.set_script_timeout(90)
        result = FIREFOX_DRIVER.execute_async_script(_DOC_HTML_JS, m.group(1) + "/mobilebasic")
    except Exception as exc:
        flash(f"Couldn't read the Google Doc from Firefox: {exc}", "bad")
        return None
    if not result or not result.get("ok"):
        flash(f"Couldn't read the Google Doc from Firefox: {(result or {}).get('error')}", "bad")
        return None
    paras = docs_html_paragraphs(result.get("html") or "")
    if not paras:
        flash("Read the Google Doc but found no paragraphs in it.", "bad")
        return None
    return paras


# ============================================================
# RUNNING A JOB
# ============================================================


def fmt_time(seconds):
    """9h 39m 10s style (leaves out zero parts)."""
    seconds = int(round(seconds))
    h, rem = divmod(seconds, 3600)
    m, sec = divmod(rem, 60)
    parts = [f"{h}h"] * bool(h) + [f"{m}m"] * bool(m) + [f"{sec}s"] * bool(sec)
    return " ".join(parts) or "0s"


def ask_target_time():
    default = TARGET_TIME.strip()
    if not ASK_FOR_TARGET_TIME:
        seconds = parse_duration(default)
        status("Time", fmt_time(seconds) if seconds else "normal speed")
        return seconds
    screen()
    while True:
        hint = f" (Enter = {default})" if default else " (Enter = normal speed)"
        answer = ask(f"Select your time{hint} Ex: 9h 39m 10s: ") or default
        if not answer:
            status("Time", "normal speed")
            return None
        seconds = parse_duration(answer)
        if seconds:
            status("Time", fmt_time(seconds))
            return seconds
        print(paint("  Try something like 9h 39m 10s, 90m or 2h.", "bad"))


def key_label(hotkey):
    """'ctrl+alt+s' -> 'Ctrl+Alt+S', 'escape' -> 'Esc'."""
    names = {"ctrl": "Ctrl", "control": "Ctrl", "alt": "Alt", "shift": "Shift",
             "windows": "Win", "win": "Win", "command": "Cmd", "escape": "Esc",
             "esc": "Esc", "backspace": "Backspace", "space": "Space",
             "enter": "Enter", "tab": "Tab"}
    parts = [p.strip() for p in str(hotkey).lower().split("+") if p.strip()]
    return "+".join(names.get(p, p.upper() if len(p) == 1 else p.capitalize())
                    for p in parts)


def _hotkey_parts(hotkey):
    return [p.strip() for p in str(hotkey).lower().split("+") if p.strip()]


def _key_down(name):
    try:
        return keyboard.is_pressed(name)
    except Exception:
        return False


def check_start_key():
    """Make sure START_KEY is a combination the keyboard library understands."""
    try:
        keyboard.parse_hotkey(START_KEY)
        return True
    except Exception as exc:
        note(f"START_KEY = {START_KEY!r} isn't a valid key combination ({exc}). "
             "Use something like \"ctrl+alt+s\".", "bad", job=False)
        return False


def wait_for_start():
    """Wait for START_KEY (listening only), then wait until every key of it
    (and any Ctrl/Alt/Shift/Win) has been let go."""
    fired = threading.Event()
    # Only listens (suppress=False): the key presses still reach every app,
    # so no other shortcut is ever held back. The callback just sets a flag.
    handle = keyboard.add_hotkey(START_KEY, fired.set, suppress=False)
    try:
        while not fired.wait(0.05):
            poll_console_keys()
    finally:
        try:
            keyboard.remove_hotkey(handle)
        except Exception:
            pass
    # Wait until every key of it is let go, so a held Ctrl/Alt can't turn the
    # first typed letters into shortcuts.
    parts = _hotkey_parts(START_KEY)
    while any(_key_down(p) for p in parts) or (WINDOWS and modifiers_down()):
        sleep(0.02)
    sleep(0.3)


def finish_run():
    disarm_stop_key()
    PACE.stop()
    FOCUS.disarm()
    if INPUT_BACKEND != "firefox":
        release_modifiers()
    keep_awake(False)


def firefox_ready_to_type():
    """Right before typing: lock focus, put the cursor in the doc, and stop
    the run if the doc can't take typing."""
    live_refresh(state="Putting the cursor in the Google Doc...")
    firefox_inject_focus_lock(FIREFOX_DRIVER)
    if not firefox_focus_editor(FIREFOX_DRIVER):
        RUN["State"] = "Stopped - couldn't put the cursor in the Google Doc"
        flash("The Google Doc wouldn't take the cursor, so nothing was typed. "
              "Press v in the menu to see what Firefox shows.", "bad")
        raise Stopped


def _start_instructions():
    if INPUT_BACKEND == "firefox":
        print(f"  Press {key_label(START_KEY)} anywhere to start. "
              f"Press {key_label(STOP_KEY)} to pause. Press v here for a screenshot.")
    else:
        print(f"  Click into your document, then press {key_label(START_KEY)} to start. "
              f"Press {key_label(STOP_KEY)} to pause.")


def _break_plan(target_seconds, natural, kinds):
    """Average break per pause point, the same way Pacer.point() shares it out."""
    spare = target_seconds - natural
    if spare <= 0:
        return None
    low, high = SENTENCE_BREAK
    sentences = sum(1 for k in kinds if k in SHORT_BREAK_KINDS)
    others = [k for k in kinds if k not in SHORT_BREAK_KINDS]
    total = sum(PAUSE_POINT_WEIGHTS.get(k, 1.0) for k in others)
    parts = []
    if sentences:
        if total:
            parts.append(f"sentence {low:g}-{high:g}s")
        else:
            parts.append(f"sentence ~{fmt_duration(spare / sentences)}")
    available = max(spare - (sentences * (low + high) / 2 if total else spare), 0)
    if total and available <= 0:
        # Not much extra time: it's spread thin over every pause.
        return f"short breaks, ~{fmt_duration(spare / max(len(kinds), 1))} each".replace(" ", "\u00a0")
    names = {"paragraph": "paragraph", "section": "heading", "references": "references"}
    for kind in ("paragraph", "section", "references"):
        if kind in others and total:
            avg = available * PAUSE_POINT_WEIGHTS.get(kind, 1.0) / total
            parts.append(f"{names[kind]} ~{fmt_duration(avg)}")
    return ", ".join(p.replace(" ", "\u00a0") for p in parts)


def run_job(job, target_seconds, test_mode=None):
    instant = TEST_MODE if test_mode is None else test_mode
    RUN.clear()
    RUN_START[0] = 0.0
    for key in RUN_ONLY:                      # document size shows in Run
        if key in SESSION:
            RUN[key] = SESSION[key]
    waiting = f"Waiting - press {key_label(START_KEY)} to start"

    if instant:
        RUN["Plan"] = "test mode - no pacing, delays or typos"
        RUN["State"] = waiting
        screen()
        _start_instructions()
        wait_for_start()
        arm_stop_key()
        keep_awake(True)
        try:
            FOCUS.arm()
            if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
                firefox_ready_to_type()
            KEYS_SENT[0] = 0
            RUN_START[0] = monotonic()
            live_refresh(state="Typing (test mode)")
            job()
            live_refresh(state="Finishing - letting the editor catch up...")
            wait(TEST_MODE_FINISH_WAIT)
            beep()
            keys = f"{KEYS_SENT[0]:,} keys sent"
            RUN["Typed"] = f"{RUN['Typed']} ({keys})" if RUN.get("Typed") else keys
            RUN["State"] = f"Done - test complete in {fmt_duration(monotonic() - RUN_START[0])}"
        except Stopped:
            if not str(RUN.get("State", "")).startswith("Stopped -"):
                RUN["State"] = "Stopped by user"
            if not _QUIET_STOP[0]:
                play_sound("stop")
            _QUIET_STOP[0] = False
        finally:
            finish_run()
            screen()
        return

    RUN["State"] = "Working out how long it takes..."
    screen()
    seed = random.random()
    random.seed(seed)
    PACE.start_dry_run()
    try:
        job()
    finally:
        natural, kinds = PACE.end_dry_run()

    RUN["Normal speed"] = f"about {fmt_duration(natural)} of typing"
    if target_seconds:
        fastest = natural / MAX_SPEEDUP
        if target_seconds < fastest:
            RUN["Plan"] = f"as fast as allowed ({MAX_SPEEDUP:g}x) - about {fmt_duration(fastest)}"
            note(f"{fmt_time(target_seconds)} is too short; the quickest it can go is about "
                 f"{fmt_duration(fastest)}.", "warn")
        elif target_seconds >= natural:
            RUN["Plan"] = (f"{fmt_duration(natural)} typing + "
                           f"{fmt_duration(target_seconds - natural)} of breaks")
            plan = _break_plan(target_seconds, natural, kinds)
            if plan:
                RUN["Breaks"] = plan
        else:
            RUN["Plan"] = f"typing {natural / target_seconds:.1f}x faster than normal"
    else:
        RUN["Plan"] = "normal speed, no extra breaks"

    RUN["State"] = waiting
    screen()
    _start_instructions()
    wait_for_start()
    arm_stop_key()
    keep_awake(True)
    try:
        FOCUS.arm()
        if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
            firefox_ready_to_type()
        wait(DOCX_START_DELAY)
        if target_seconds:
            PACE.begin(target_seconds, natural, kinds)
        random.seed(seed)
        RUN_START[0] = start = monotonic()
        live_refresh(state="Typing")
        MISSING_PICTURES.clear()
        job()
        beep()
        RUN["State"] = f"Done in {fmt_duration(monotonic() - start)}"
        if MISSING_PICTURES:
            RUN["Missing pictures"] = ", ".join(MISSING_PICTURES) + " - insert these yourself"
    except Stopped:
        if not str(RUN.get("State", "")).startswith("Stopped -"):
            RUN["State"] = "Stopped by user"
        if not _QUIET_STOP[0]:
            play_sound("stop")
        _QUIET_STOP[0] = False
    finally:
        if PACE.active:
            _clock_rows()
            RUN.pop("Finishes", None)
        else:
            RUN.pop("Elapsed", None)
        finish_run()
        RUN.pop("Now typing", None)
        screen()


# ============================================================
# DOCX WORKFLOW
# ============================================================


def _pick_with_tkinter(prompt):
    """Native file dialog via tkinter, forced in front of every window.
    Returns a path, "" if cancelled, or None if tkinter isn't available."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None
    try:
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)    # the dialog opens on top
        root.update()
        root.lift()
        root.focus_force()
        path = filedialog.askopenfilename(parent=root, title=prompt,
                                          filetypes=[("Word documents", "*.docx")])
        root.destroy()
        return path or ""
    except Exception:
        return None


def _pick_with_powershell(prompt):
    """Windows Forms dialog with a top-most owner, so it can't open behind
    the console. Returns a path, "" if cancelled, or None if it failed."""
    title = prompt.replace("'", "''")
    ps = ("Add-Type -AssemblyName System.Windows.Forms; "
          "$owner = New-Object System.Windows.Forms.Form -Property @{TopMost=$true; "
          "ShowInTaskbar=$false; WindowState='Minimized'}; "
          "$d = New-Object System.Windows.Forms.OpenFileDialog; "
          '$d.Filter = "Word Documents (*.docx)|*.docx"; '
          f"$d.Title = '{title}'; "
          "if ($d.ShowDialog($owner) -eq 'OK') { Write-Output $d.FileName }; "
          "$owner.Dispose()")
    try:
        result = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", ps],
                                capture_output=True, text=True, check=False, timeout=600)
    except Exception:
        return None
    if result.returncode != 0 and not result.stdout.strip():
        return None
    return result.stdout.strip()


def _ask_typed_path(prompt):
    print(f"  {prompt}: the file window didn't open.")
    print("  Drag the .docx into this window (or paste its full path), then press Enter.")
    print()
    answer = ask("DOCX path (Enter = cancel): ").strip().strip('"').strip("'")
    return answer


def choose_docx(prompt="Choose the DOCX to recreate"):
    if not DOCX_AVAILABLE:
        flash("DOCX support needs python-docx:  py -m pip install python-docx", "bad")
        return None
    if MAC:
        try:
            result = subprocess.run(
                ["osascript", "-e",
                 'set f to choose file of type {"org.openxmlformats.wordprocessingml.document"} '
                 f'with prompt "{prompt}"', "-e", "POSIX path of f"],
                capture_output=True, text=True, check=False)
            path = result.stdout.strip()
        except Exception:
            path = None
    else:
        path = _pick_with_tkinter(prompt)
        if path is None and WINDOWS:
            path = _pick_with_powershell(prompt)
    if path is None:                      # no dialog could be shown at all
        path = _ask_typed_path(prompt)
    if not path:
        return None
    path = Path(path)
    if not path.is_file():
        flash(f"No file at {path}", "bad")
        return None
    if path.suffix.lower() != ".docx":
        flash(f"{path.name} isn't a .docx file.", "bad")
        return None
    return path


def docx_workflow(references_mode=None, test_mode=None):
    screen()
    step("Choose the DOCX in the file window...")
    path = choose_docx()
    if not path:
        flash("No DOCX selected.", "warn")
        return
    status("File", path.name)
    screen()
    step(f"Reading {path.name}...")
    try:
        document, parts, sections = parse_docx(path)
    except Exception as exc:
        flash(f"Could not read the DOCX: {exc}", "bad")
        return
    body = parts["body"]
    all_items = body + parts["refs"] + parts["trailing"] + \
        ([parts["ref_heading"]] if parts["ref_heading"] else [])
    words = sum(len(i["text"].split()) for i in all_items)
    def count(n, word):
        return f"{n:,} {word}{'' if n == 1 else 's'}"
    headings = sum(1 for i in body if i['heading_level'] is not None)
    status("Document", f"{count(len(body), 'paragraph')}, {count(headings, 'heading')}, "
                       f"{count(len(parts['refs']), 'reference')}, {count(words, 'word')}")
    instant = TEST_MODE if test_mode is None else test_mode
    if not docs_settings_ok():
        return
    if INPUT_BACKEND == "firefox" and not firefox_alive():
        flash("Firefox stopped responding. Restart the script.", "bad")
        return
    target = None if instant else ask_target_time()
    wpm = random.uniform(MIN_WPM, MAX_WPM)
    selected_reference_mode = references_mode or "last"
    state = {"word_app": None}

    FOCUS.first_line = next((i["text"] for i in parts["body"] if i["text"].strip()), "")

    def job():
        if not PACE.dry:
            state["word_app"] = get_word_app()
            if state["word_app"] is not None:
                note("Microsoft Word detected: exact formatting applied as it types.", "ok")
                word_page_setup(state["word_app"], sections)
        LiveWriter(parts, word_app=state["word_app"], wpm=wpm,
                   references_mode=selected_reference_mode).run()

    try:
        run_job(job, target, test_mode=instant)
    except Exception as exc:
        note(f"DOCX workflow error: {exc}", "bad")
        screen()
    pause_for_enter()


def continue_workflow():
    """Continue a document that was stopped part-way."""
    screen()
    step("Choose the ORIGINAL DOCX in the file window...")
    path = choose_docx("Choose the ORIGINAL DOCX you were typing")
    if not path:
        flash("No DOCX selected.", "warn")
        return
    status("File", path.name)
    try:
        _, parts, _ = parse_docx(path)
    except Exception as exc:
        flash(f"Could not read the DOCX: {exc}", "bad")
        return
    body = parts["body"]

    # What's already in the Google Doc
    typed = None
    if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
        screen()
        step("Reading what's already in the Google Doc...")
        typed = typed_paragraphs_from_firefox()
    if typed is None:
        screen()
        print("  In Google Docs: File > Download > Microsoft Word (.docx).")
        step("Then choose that downloaded copy in the file window...")
        copy = choose_docx("Choose the copy downloaded from Google Docs")
        if not copy:
            flash("No downloaded copy selected.", "warn")
            return
        try:
            typed = docx_paragraph_texts(copy)
        except Exception as exc:
            flash(f"Could not read {copy.name}: {exc}", "bad")
            return

    # Which reference mode was it typed in?
    mode = "last"
    has_refs = bool(parts["refs"]) and parts["ref_heading"] is not None
    if has_refs:
        rough = plan_resume(parts, typed, "last")
        body_unfinished = rough is not None and rough["index"] < len(body)
        heading = _norm(item_typed_text(parts["ref_heading"])).strip()
        if body_unfinished and any(_norm(t).strip() == heading for t in typed):
            mode = "as_you_go"
        elif body_unfinished:
            screen()
            menu([("1", "At the end (Enter)"), ("2", "As you go")],
                 title="How were the references being typed?")
            mode = "as_you_go" if ask("References [1/2]: ") == "2" else "last"
    status("References", REFERENCE_LABELS[mode])

    point = plan_resume(parts, typed, mode)
    seq = body if mode == "as_you_go" else body + last_mode_tail(parts)
    if point is None:
        flash("Couldn't find where the typing stopped - is that the right DOCX?", "bad")
        return
    if point["index"] >= len(seq) and not point.get("fixes") and \
            (mode == "last" or len(point.get("typed_refs", [])) >= len(parts["refs"])):
        flash("That document looks finished already - nothing left to type.", "ok")
        return

    total_words = sum(len(item_typed_text(i).split()) for i in seq)
    done_words = sum(len(item_typed_text(i).split()) for i in seq[:point["index"]])
    if point["index"] < len(seq):
        done_words += len(item_typed_text(seq[point["index"]])[:point["offset"]].split())
    status("Typed so far", f"{done_words / max(total_words, 1) * 100:.0f}% "
                           f"({done_words:,} of {total_words:,} words)")
    screen()
    print(f"  Typed so far ends:  ...{point['last_words']}")
    print(f"  Continues with:     {point['next_words']}...")
    print()
    while True:
        answer = ask("Continue from here? (y/n): ").lower()
        if answer.startswith("n"):
            flash("Nothing typed.", "warn")
            return
        if answer.startswith("y"):
            break

    target = ask_target_time()
    wpm = random.uniform(MIN_WPM, MAX_WPM)
    try:
        run_job(lambda: LiveWriter(parts, wpm=wpm, references_mode=mode, resume=point).run(),
                target)
    except Exception as exc:
        note(f"Continue error: {exc}", "bad")
        screen()
    pause_for_enter()


# ============================================================
# PASTE MODE
# ============================================================


def read_text():
    print("  Paste your text below, then press Enter twice when done.")
    print("  (Type exit on the first line to go back.)")
    rule()
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip().lower() == "exit" and not lines:
            return None
        if line == "" and lines and lines[-1] == "":
            break
        lines.append(line)
    if lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines)


def paste_workflow():
    screen()
    text = read_text()
    if text is None:
        return
    if not text.strip():
        flash("No text entered.", "warn")
        return
    status("Text", f"{len(text.split()):,} words, {len(text):,} characters")
    if not docs_settings_ok():
        return
    target = ask_target_time()
    wpm = random.uniform(MIN_WPM, MAX_WPM)
    total = len(text)
    done = [0]

    def progress(delta):
        done[0] += delta
        if PACE.dry:
            return
        RUN["Progress"] = f"{min(done[0], total):,} of {total:,} characters " \
                           f"({min(done[0] / total * 100, 100):.0f}% done)"

    try:
        run_job(lambda: type_like_a_human(text, allow_typos=True, wpm=wpm,
                                          progress_callback=progress), target)
    except Exception as exc:
        note(f"Paste mode error: {exc}", "bad")
        screen()
    pause_for_enter()


# ============================================================
# SETTINGS SCREEN
# ============================================================



# ============================================================
# MAIN MENU
# ============================================================


def show_flash():
    """Kept for older calls: screen() now prints pending messages itself."""
    return


REFERENCE_LABELS = {
    "last": "at the end, after the whole document",
    "as_you_go": "as you go, after the paragraph that cites them",
}


def dripwriter():
    check_start_key()
    if not DOCX_AVAILABLE:
        note("DOCX support is missing: py -m pip install python-docx", "warn")
    while True:
        reset_job()
        screen()
        menu([
            ("1", "Paste / type text"),
            ("2", "Recreate a DOCX - references at the end"),
            ("3", "Recreate a DOCX - references as you go"),
            ("4", "Continue a stopped document"),
            ("", ""),
        ] + ([("v", "Screenshot of the hidden Firefox")] if INPUT_BACKEND == "firefox" else [])
          + [("q", "Quit")], title="Choose a mode")
        choice = ask("Mode [1-4, q]: " if INPUT_BACKEND != "firefox" else "Mode [1-4, v, q]: ").lower()
        if choice in ("q", "exit", "quit"):
            clear_screen()
            return
        if choice == "v" and INPUT_BACKEND == "firefox":
            take_screenshot()
            continue
        if choice not in ("1", "2", "3", "4"):
            flash("Please choose 1-4, or q to quit.", "bad")
            continue
        if choice in ("2", "3", "4") and not DOCX_MODE_ENABLED:
            flash("DOCX mode is turned off in the settings (DOCX_MODE_ENABLED).", "bad")
            continue

        JOB_ACTIVE[0] = True
        if choice == "1":
            status("Mode", "Paste / type text")
            status("References", "not used for pasted text")
            paste_workflow()
        elif choice in ("2", "3"):
            refs = "last" if choice == "2" else "as_you_go"
            status("Mode", "Recreate a DOCX")
            status("References", REFERENCE_LABELS[refs])
            docx_workflow(references_mode=refs)
        else:
            status("Mode", "Continue a stopped document")
            continue_workflow()
        if INPUT_BACKEND == "firefox" and FIREFOX_DRIVER is not None:
            choose_next_doc()


if __name__ == "__main__":
    try:
        prepare_sounds()
        clean_screenshots()
        if FIREFOX_USE_PROFILE_DIRECTLY:
            restore_leftover_profile_settings()
        choose_input_backend()
        dripwriter()
    except KeyboardInterrupt:
        print()
    finally:
        # Say what's happening: closing Firefox and putting the profile's
        # settings back can take a little while.
        if FIREFOX_DRIVER is not None:
            print("  Closing the hidden Firefox...", flush=True)
            shutdown_firefox()
        if FIREFOX_DIRECT_PROFILE:
            print(f"  Putting the '{FIREFOX_PROFILE_NAME}' settings back...", flush=True)
        cleanup_firefox_profile_copy()
        if INPUT_BACKEND != "firefox":
            release_modifiers()
        print("  Goodbye!", flush=True)
        # Don't wait on the keyboard listener and other helper threads.
        os._exit(0)
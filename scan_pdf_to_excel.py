"""Convert scanned PDF pages to Excel using the OpenCode Go vision API."""
import base64
import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import requests
import openpyxl

API_URL = "https://opencode.ai/zen/go/v1/chat/completions"
MODEL = "mimo-v2.5"
BATCH_SIZE = 5
DPI = 150
CONFIG_FILE = os.path.join(str(Path.home()), ".opencode_go_key")


def load_api_key():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return f.read().strip()
    except FileNotFoundError:
        return ""


def save_api_key(key):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        f.write(key.strip())


def ensure_pymupdf():
    try:
        import pymupdf
    except ImportError:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pymupdf"]
        )

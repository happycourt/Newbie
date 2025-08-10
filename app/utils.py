import os
import re


def sanitize_filename(name: str) -> str:
    # Remove invalid filename chars
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
    name = name.strip().strip('.')
    return name or "untitled"


def ensure_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)
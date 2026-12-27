"""Limits shared by Office import and verification, and journal I/O."""
import os
import time


MAX_PART = 128 * 1024**2
MAX_TOTAL = 512 * 1024**2
MAX_ENTRIES = 20000


def check_archive(archive):
    entries = archive.infolist()
    if (len(entries) > MAX_ENTRIES or any(e.file_size > MAX_PART for e in entries)
            or sum(e.file_size for e in entries) > MAX_TOTAL):
        raise ValueError("Office package exceeds the permitted extraction budget")


def replace_state(candidate, target):
    """Briefly tolerate a scanner holding the journal open on Windows."""
    for delay in (0.02, 0.05, 0.1):
        try:
            return os.replace(candidate, target)
        except PermissionError:
            time.sleep(delay)
    os.replace(candidate, target)

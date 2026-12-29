"""Offline, per-Windows-user activation for personalized frozen builds.

The public template contains no secret or verifier. A private packaging step
appends a fixed-size record to the unsigned PyInstaller executable. PyInstaller
finds its archive cookie even with trailing data (tested on Windows CI).
This is a convenience gate, not DRM or encryption of business data.
"""
import hashlib
import hmac
import os
from pathlib import Path
import struct
import tempfile

MAGIC = b'UPDCHZ-ACT-V1\x00\x00\x00'
RECORD = struct.Struct('>16s16s32s')
ITERATIONS = 600_000
MAX_PASSWORD = 128


def derive(password, salt):
    return hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt, ITERATIONS)


def make_record(password):
    if not isinstance(password, str) or not 1 <= len(password) <= MAX_PASSWORD:
        raise ValueError('Invalid password length')
    salt = os.urandom(16)
    return RECORD.pack(MAGIC, salt, derive(password, salt))


def read_record(exe):
    """Read only the fixed footer, never load the executable into memory."""
    with Path(exe).open('rb') as f:
        f.seek(-RECORD.size, os.SEEK_END)
        record = f.read(RECORD.size)
    if len(record) != RECORD.size or RECORD.unpack(record)[0] != MAGIC:
        raise ValueError('EXE is not personalized')
    return record


def check_password(password, record):
    if not isinstance(password, str) or not 1 <= len(password) <= MAX_PASSWORD:
        return False
    magic, salt, expected = RECORD.unpack(record)
    return magic == MAGIC and hmac.compare_digest(derive(password, salt), expected)


def provision_exe(exe, password):
    exe = Path(exe)
    with exe.open('rb') as f:
        if f.read(2) != b'MZ':
            raise ValueError('Expected Windows executable')
    try:
        read_record(exe)
    except (OSError, ValueError):
        pass
    else:
        raise ValueError('Already personalized')
    record = make_record(password)
    with exe.open('ab') as f:
        f.write(record)
    return record


def machine_id():
    import winreg
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\Cryptography',
                        0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as key:
        value, _ = winreg.QueryValueEx(key, 'MachineGuid')
    if not isinstance(value, str) or not value:
        raise ValueError('Machine identity unavailable')
    return value.encode('utf-8')


class DPAPI:
    """Windows user-scope protection; includes machine and build binding."""
    def protect(self, data):
        import win32crypt
        return win32crypt.CryptProtectData(data, 'UPDCHZ activation', None, None, None, 1)

    def unprotect(self, data):
        import win32crypt
        return win32crypt.CryptUnprotectData(data, None, None, None, 1)[1]


class Activation:
    def __init__(self, record, path, machine, protector):
        self.record = record
        self.path = Path(path)
        self.protector = protector
        self.binding = hashlib.sha256(b'UPDCHZ-activation-v1\x00'+record+b'\x00'+machine).digest()

    def active(self):
        try:
            with self.path.open('rb') as f:
                encrypted = f.read(16_385)
            if not encrypted or len(encrypted)>16_384:
                return False
            return hmac.compare_digest(self.protector.unprotect(encrypted), self.binding)
        except Exception:
            # Missing/corrupt record or unreadable DPAPI data: prompt again.
            return False

    def activate(self, password):
        if not check_password(password, self.record):
            return False
        self.path.parent.mkdir(parents=True, exist_ok=True)
        encrypted = self.protector.protect(self.binding)
        fd, temp = tempfile.mkstemp(prefix='.activation-', dir=self.path.parent)
        try:
            with os.fdopen(fd, 'wb') as f:
                f.write(encrypted)
            os.replace(temp, self.path)
        finally:
            Path(temp).unlink(missing_ok=True)
        return True


def windows_activation(exe, *, path=None):
    if path is None:
        path = Path(os.environ['LOCALAPPDATA'])/'UPDCHZ'/'activation-v1.bin'
    return Activation(read_record(exe), path, machine_id(), DPAPI())


def ensure_activation(exe, ico_text):
    """Before any main window, certificate search, or CLI data processing."""
    import tkinter as tk
    from tkinter import messagebox
    from activation_ui import prompt
    try:
        activation = windows_activation(exe)
        if activation.active():
            return True
    except Exception:
        root = tk.Tk()
        root.withdraw()
        try:
            messagebox.showerror('UPDCHZ · Активация',
                'Не удалось прочитать параметры активации. Используйте персональный EXE или обратитесь к автору.',
                parent=root)
        finally:
            root.destroy()
        return False
    return prompt(activation, ico_text)

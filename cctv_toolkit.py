#!/usr/bin/env python3
"""
CCTV IP Toolkit v3.0 - Windows GUI Application
Created by Brian Preston

Features:
- Integrated camera list editor (no external files needed)
- Built-in password list manager
- Step-by-step wizards with validation
- Settings file to remember preferences
- "Don't show again" options for warnings
"""

import sys
# Enable per-monitor DPI awareness BEFORE Tkinter is imported. Without this,
# Windows scales the whole UI up as a bitmap (fuzzy + cut-off widgets) when
# the user runs at 125%/150% display scaling. With it, Tk renders at the
# correct logical pixel size and ttk widgets grow to accommodate text.
if sys.platform == 'win32':
    try:
        import ctypes
        # Try per-monitor DPI v2 first (Win10 1703+)
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()  # Win Vista+ fallback
        except Exception:
            pass

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog, simpledialog
import threading
import time
import requests
from requests.auth import HTTPDigestAuth, HTTPBasicAuth
# Cameras ship self-signed certs, so every HTTPS probe we make is verify=False.
# Without this the console fills with InsecureRequestWarning on each one.
try:
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
except Exception:
    pass
import os
import csv
import json
from datetime import datetime
import queue
import re
import socket
import struct
from io import BytesIO
import configparser
import ftplib
import shutil
import urllib.request
from pathlib import Path

try:
    from PIL import Image, ImageTk, ImageDraw, ImageFont
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# v5.3.0 — switch access (port map, PoE cycle, LLDP, "the port decides the
# camera"). Pure python; lives beside this file and is bundled by PyInstaller.
try:
    import switchlib
except ImportError:
    switchlib = None

# ============================================================================
# CONFIGURATION
# ============================================================================
APP_VERSION = "5.3.7"
GITHUB_LATEST_API = "https://api.github.com/repos/theLostPing/cctv-ip-toolkit/releases/latest"
GITHUB_ALL_RELEASES_API = "https://api.github.com/repos/theLostPing/cctv-ip-toolkit/releases?per_page=20"
GITHUB_RELEASES_PAGE = "https://github.com/theLostPing/cctv-ip-toolkit/releases/latest"
GITHUB_RELEASES_INDEX = "https://github.com/theLostPing/cctv-ip-toolkit/releases"
# In-app upgrade link routes through the fieldtoolkit.com tracker so upgrades
# show up in the same download analytics as the website. The tracker 302s
# straight to the GitHub release asset.
FIELDTOOLKIT_DOWNLOAD_URL = "https://fieldtoolkit.com/download.php?asset=CCTVIPToolkit.exe"

# v4.1 split: config (private, survives upgrades) vs. exports (visible, user-configurable).
#   CONFIG_DIR -> %APPDATA%\CCTVIPToolkit\       (passwords, cameras, settings)
#   EXPORT_DIR -> %USERPROFILE%\Documents\CCTV Toolkit\  (CSVs, screenshots, FTP pulls)
# Both are created on first launch; legacy ./data/ next to the .exe is auto-migrated once.
APP_NAME = "CCTVIPToolkit"

def _default_config_dir() -> Path:
    if sys.platform == 'win32':
        root = os.environ.get('APPDATA') or str(Path.home() / 'AppData' / 'Roaming')
    elif sys.platform == 'darwin':
        root = str(Path.home() / 'Library' / 'Application Support')
    else:
        root = os.environ.get('XDG_CONFIG_HOME') or str(Path.home() / '.config')
    return Path(root) / APP_NAME

def _windows_documents() -> Path:
    """Return the Windows-canonical Documents folder, honoring User Shell
    Folders redirection. Brian's Documents (and probably others') is
    redirected to a Nextcloud / OneDrive / Dropbox path; Path.home() /
    'Documents' would silently return the legacy default profile location
    where nothing actually goes anymore.

    Returns Path('') on non-Windows or if the registry read fails (caller
    should fall back to Path.home() / 'Documents')."""
    if sys.platform != 'win32':
        return Path('')
    try:
        import winreg
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        ) as k:
            val, _ = winreg.QueryValueEx(k, 'Personal')
        # Value can contain %USERPROFILE% etc. that need expansion.
        return Path(os.path.expandvars(val))
    except Exception:
        return Path('')


def _default_export_dir() -> Path:
    # Honor Windows User Shell Folders redirection (Nextcloud / OneDrive /
    # Dropbox-mapped Documents). Falls back to Path.home() / 'Documents' if
    # the registry read fails or we're on a non-Windows OS.
    docs = _windows_documents()
    if not docs or not docs.exists():
        docs = Path.home() / 'Documents'
    if not docs.exists():
        docs = Path.home()
    return docs / 'CCTV Toolkit'

CONFIG_DIR = _default_config_dir()
# EXPORT_DIR is mutable — settings may point it elsewhere after load. Initial value is the default;
# SettingsManager rebinds it via set_export_dir() during startup.
EXPORT_DIR = _default_export_dir()

# Config files (private, per-user)
SETTINGS_FILE         = str(CONFIG_DIR / "settings.ini")
CAMERAS_FILE          = str(CONFIG_DIR / "cameras.json")
PASSWORDS_FILE        = str(CONFIG_DIR / "passwords.json")
ADDITIONAL_USERS_FILE = str(CONFIG_DIR / "additional_users.json")
# v4.4.8-beta6 — last working password per MAC, so the wizard's pre-flight
# factory-reset doesn't have to re-walk 800+ entries on a camera we've already
# authenticated against. Format: {"<mac_no_separators_uppercase>": "<password>"}.
PASSWORD_CACHE_FILE   = str(CONFIG_DIR / "password_cache.json")

# Export files (visible, user-configurable). These are rebuilt whenever EXPORT_DIR changes
# via _rebind_export_paths() so the rest of the code can keep using the module-level names.
IMAGES_DIR = TRIPLETT_DIR = OUTPUT_CSV = PING_RESULTS = SUCCESSFUL_PASSWORDS = ""

def _rebind_export_paths():
    global IMAGES_DIR, TRIPLETT_DIR, OUTPUT_CSV, PING_RESULTS, SUCCESSFUL_PASSWORDS
    IMAGES_DIR           = str(EXPORT_DIR / "screenshots")
    TRIPLETT_DIR         = str(EXPORT_DIR / "triplett")
    OUTPUT_CSV           = str(EXPORT_DIR / "programmed_cameras.csv")
    PING_RESULTS         = str(EXPORT_DIR / "ping_results.csv")
    SUCCESSFUL_PASSWORDS = str(EXPORT_DIR / "found_passwords.csv")

_rebind_export_paths()

def _exe_dir() -> Path:
    # Directory of the running .exe (PyInstaller) or the .py script.
    return Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent

_MIGRATION_NOTE: list = []  # filled by _migrate_legacy_data(); surfaced as a one-time dialog

def _migrate_legacy_data():
    """One-time: if old ./data/ lives next to the .exe, split it into CONFIG_DIR and EXPORT_DIR.
    Copies (not moves) so the original stays as a belt-and-suspenders backup."""
    legacy = _exe_dir() / 'data'
    if not legacy.is_dir():
        return
    marker = CONFIG_DIR / '.migrated_from_data'
    if marker.exists():
        return
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    config_names = {'settings.ini', 'cameras.json', 'passwords.json', 'additional_users.json'}
    export_file_map = {
        'programmed_cameras.csv': 'programmed_cameras.csv',
        'ping_results.csv':       'ping_results.csv',
        'found_passwords.csv':    'found_passwords.csv',
    }
    export_dir_map = {
        'images':   'screenshots',
        'triplett': 'triplett',
    }
    copied = []
    for item in legacy.iterdir():
        try:
            if item.is_file() and item.name in config_names:
                dst = CONFIG_DIR / item.name
                if not dst.exists():
                    shutil.copy2(item, dst)
                    copied.append(('config', item.name))
            elif item.is_file() and item.name in export_file_map:
                dst = EXPORT_DIR / export_file_map[item.name]
                if not dst.exists():
                    shutil.copy2(item, dst)
                    copied.append(('export', item.name))
            elif item.is_dir() and item.name in export_dir_map:
                dst = EXPORT_DIR / export_dir_map[item.name]
                if not dst.exists():
                    shutil.copytree(item, dst)
                    copied.append(('export', item.name + '/'))
        except Exception as e:
            copied.append(('error', f'{item.name}: {e}'))
    # Record that we migrated, even if nothing copied (folder existed but was empty).
    try:
        marker.write_text(f"migrated at {datetime.now().isoformat()}\n")
    except Exception:
        pass
    if copied:
        _MIGRATION_NOTE.append((str(legacy), str(CONFIG_DIR), str(EXPORT_DIR), copied))

def _migrate_export_dir_to_redirected():
    """v4.5.3 — one-time copy of EXPORT_DIR contents from the legacy default
    profile path (~/Documents/CCTV Toolkit) into the Windows-redirected
    Documents path when they differ. Brian's Documents is redirected to
    Nextcloud, so prior versions of the toolkit (which used Path.home() /
    'Documents' verbatim) were writing to a path Windows doesn't consider
    Documents anymore. This catches existing users up so their CSVs / wizard
    logs / screenshots aren't orphaned.

    Idempotent — gated by a marker file. Source kept as a backup."""
    if sys.platform != 'win32':
        return
    legacy = Path.home() / 'Documents' / 'CCTV Toolkit'
    if not legacy.is_dir():
        return
    if EXPORT_DIR == legacy:
        return  # Documents isn't actually redirected on this machine
    marker = CONFIG_DIR / '.migrated_export_dir_to_redirected'
    if marker.exists():
        return
    # Only auto-copy if the new path is empty / nonexistent — never overwrite
    # something the user has already started using on the redirected side.
    try:
        new_has_content = EXPORT_DIR.is_dir() and any(EXPORT_DIR.iterdir())
    except Exception:
        new_has_content = False
    if new_has_content:
        # Both paths have data. Don't auto-merge — leave a marker explaining
        # the situation but don't touch anything.
        try:
            CONFIG_DIR.mkdir(parents=True, exist_ok=True)
            marker.write_text(
                f"skipped at {datetime.now().isoformat()}\n"
                f"legacy: {legacy}\n"
                f"redirected: {EXPORT_DIR}\n"
                f"reason: redirected path already has content; not auto-merging\n"
            )
        except Exception:
            pass
        _MIGRATION_NOTE.append(('export_dir_skipped', str(legacy), str(EXPORT_DIR), []))
        return
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    copied = []
    for item in legacy.iterdir():
        try:
            dst = EXPORT_DIR / item.name
            if dst.exists():
                continue
            if item.is_file():
                shutil.copy2(item, dst)
                copied.append(item.name)
            elif item.is_dir():
                shutil.copytree(item, dst)
                copied.append(item.name + '/')
        except Exception as e:
            copied.append(f'(error) {item.name}: {e}')
    try:
        marker.write_text(
            f"migrated at {datetime.now().isoformat()}\n"
            f"legacy: {legacy}\n"
            f"redirected: {EXPORT_DIR}\n"
            f"copied: {len(copied)} item(s)\n"
        )
    except Exception:
        pass
    if copied:
        _MIGRATION_NOTE.append(('export_dir_redirected', str(legacy), str(EXPORT_DIR), copied))


# Create dirs + run migrations before any data manager touches disk.
CONFIG_DIR.mkdir(parents=True, exist_ok=True)
EXPORT_DIR.mkdir(parents=True, exist_ok=True)
_migrate_legacy_data()
_migrate_export_dir_to_redirected()
TIMEOUT = 5

# Bosch camera constants
# 00:07:5f is the one on every modern Bosch camera. 00:04:63 and 00:1b:86 are
# older Bosch Security Systems blocks (the ex-Philips CSI range and the access
# line) — harmless to keep listening for, and they cost nothing when absent.
BOSCH_OUIS = [b'\x00\x07\x5f', b'\x00\x04\x63', b'\x00\x1b\x86']
BOSCH_DEFAULT_IP = '192.168.0.1'
BOSCH_DEFAULT_USER = 'service'
RCP_CMD = {
    'ip':            0x007c,
    'subnet':        0x007d,
    'gateway':       0x007f,
    'dhcp':          0x00af,
    'mac':           0x00bc,
    'hw_ver':        0x002e,
    'sw_ver':        0x002f,
    'unit_name':     0x0024,
    'factory_reset': 0x09a0,
    'reboot':        0x0811,
    'password':      0x028b,  # P_STRING, num: 1=LIVE, 2=USER, 3=SERVICE
}

# Hanwha/Wisenet camera constants
HANWHA_OUIS = [b'\x00\x09\x18', b'\x00\x16\x6c', b'\x00\x09\x12', b'\xc4\xf1\xd1', b'\x9c\xdc\x71']
HANWHA_DEFAULT_IP = '192.168.1.100'
HANWHA_DEFAULT_USER = 'admin'
HANWHA_DEFAULT_PASSWORD = 'admin'  # Factory default before initial setup
HANWHA_LOCKOUT_COOLDOWN = 35  # seconds after 490 lockout

# Default settings
DEFAULT_SETTINGS = {
    'general': {
        'factory_ip': '192.168.0.90',
        'bosch_factory_ip': '192.168.0.1',
        'username': 'root',
        'android_ip': '',
        'first_run': 'true',
        'brand': 'axis',
        'interface_index': '',
        'export_dir': '',  # blank = use default Documents/CCTV Toolkit
        'last_seen_version': '',  # for "what's new" popup on first launch of a new version
        'last_dismissed_version': '',  # suppresses nag when user chose "remind me later"
        'update_channel': 'stable',  # 'stable' (tagged v* releases only) or 'beta' (also includes beta/** prereleases)
        # Bundled DHCP MAC filter — keeps non-camera devices on the programming
        # switch (managed PoE switches with web UIs, stray laptops, printers)
        # from racing the cameras for the single lease IP. Defaults ON: only
        # MACs whose OUI matches the active brand are ACK'd. Whitelist accepts
        # additional full MACs (one per line, any common format).
        'dhcp_mac_filter_enabled': 'true',
        'dhcp_mac_whitelist': '',
        # v5.3.0 — Switch Loading, hardened. The switch the cameras hang off
        # (remembered per PC), how it is read, and the run limits that came out
        # of a 7-switch / 151-camera site: verify 4 cameras at a time, stop a
        # run that has seen nothing new for 4 minutes, and try at most 5 logins
        # per camera (the job's own, not an 800-entry list).
        'switch_ip': '',
        'switch_community': 'public',
        'switch_telnet_user': '',
        'switch_telnet_password': '',
        'switch_profile': 'edgecore',
        'sl_parallel_verify': '4',
        'sl_idle_exit_s': '240',
        'sl_max_logins': '5',
        # v5.3.1 — DYMO label print server (Projects/dymo-label-server on Boss)
        'dymo_server': 'http://127.0.0.1:8099',
        'dymo_auto_print': 'false',
    },
    'warnings': {
        'show_incomplete_camera_warning': 'true',
        'show_batch_test_explanation': 'true',
        'show_programming_intro': 'true',
        'show_ip_update_intro': 'true',
        'show_hash_warning': 'true'
    }
}

OUTPUT_CSV_HEADER = ['CameraName', 'IPAddress', 'SerialNumber', 'MACAddress', 'Model', 'Firmware', 'BuildingReportsLabel', 'Timestamp']

# v4.3 #11 — Auto NIC multi-home state file. Lists IPs the toolkit added to a
# NIC during a wizard run so cleanup can find + remove them. Persisted across
# crashes — on next launch we offer to remove anything that didn't get torn
# down cleanly. Lives in EXPORT_DIR so it survives a toolkit reinstall but
# stays per-user.
MULTIHOME_STATE_FILE = lambda: EXPORT_DIR / 'multihome_state.json'


def _is_admin_windows():
    """v4.3 #11 — true if the toolkit was started elevated (admin / UAC).
    Multi-home netsh add requires admin. If False, we tell the operator to
    relaunch as admin instead of trying to elevate per-call."""
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _netsh_add_ip(iface_index, ip, mask, return_error=False):
    """Add a TEMPORARY secondary IPv4 address to a NIC. Requires admin.

    Uses New-NetIPAddress -PolicyStore ActiveStore, the same mechanism the
    link-local path already relies on. The old implementation shelled
    `netsh interface ipv4 add address` with no `store=` argument, which writes
    to the PERSISTENT store — on a DHCP interface that silently converts the
    NIC to static configuration and the stray address survives a reboot. A
    tech could leave site with a previous customer's camera subnet still
    bolted to their laptop and DHCP no longer working.

    Returns True/False, or (ok, error_text) when return_error=True — callers
    that report failures to the operator need the real reason, not a guess.

    v5.2.1 — NO -SkipAsSource here. That flag bars Windows from sending FROM
    the address, so traffic to the camera left from the NIC's other address
    and a factory camera can't answer that. Proven on Boss 2026-09-28: alias
    192.168.77.99/24 beside 192.168.192.1/20, Find-NetRoute to .77.1 picked
    source 192.168.192.1 with the flag and 192.168.77.99 without. (The
    link-local path keeps its flag — field-proven since v4.2.5.)"""
    import subprocess
    prefix = _mask_to_prefix_len(mask)
    last_err = ''

    try:
        cmd = (f"New-NetIPAddress -InterfaceIndex {iface_index} "
               f"-IPAddress '{ip}' -PrefixLength {prefix} "
               f"-PolicyStore ActiveStore "
               f"-ErrorAction Stop | Out-Null")
        r = subprocess.run(
            ['powershell', '-NoProfile', '-Command', cmd],
            capture_output=True, text=True, timeout=15,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if r.returncode == 0:
            return (True, '') if return_error else True
        blob = ((r.stderr or '') + (r.stdout or '')).strip()
        if 'already exists' in blob.lower() or 'DuplicateObject' in blob:
            return (True, '') if return_error else True
        last_err = blob
    except Exception as e:
        last_err = str(e)

    # Fallback: netsh, but pinned to the ACTIVE store so it still can't write
    # a permanent address onto the operator's adapter.
    try:
        r = subprocess.run(
            ['netsh', 'interface', 'ipv4', 'add', 'address',
             f"name={iface_index}",  # by InterfaceIndex
             f"address={ip}",
             f"mask={mask}",
             "store=active"],
            capture_output=True, text=True, timeout=10,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        # netsh sometimes returns 1 for "address already exists" — check stderr text
        if r.returncode == 0:
            return (True, '') if return_error else True
        if 'already exists' in (r.stdout + r.stderr).lower():
            return (True, '') if return_error else True  # idempotent
        nerr = ((r.stderr or '') + (r.stdout or '')).strip()
        if nerr:
            last_err = nerr
    except Exception as e:
        if not last_err:
            last_err = str(e)

    if not last_err:
        last_err = 'unknown error'
    if not _is_admin_windows():
        last_err += ' (toolkit is NOT running elevated)'
    return (False, last_err) if return_error else False


def _mask_to_prefix_len(mask):
    """'255.255.255.0' → 24. Falls back to 24 on anything unparseable."""
    try:
        octets = [int(x) for x in str(mask).split('.')]
        if len(octets) != 4 or any(o < 0 or o > 255 for o in octets):
            return 24
        return sum(bin(o).count('1') for o in octets)
    except Exception:
        return 24


def _netsh_remove_ip(iface_index, ip):
    """Remove a secondary IPv4 address from a NIC. Requires admin."""
    import subprocess
    try:
        r = subprocess.run(
            ['netsh', 'interface', 'ipv4', 'delete', 'address',
             f"name={iface_index}", f"address={ip}", "store=active"],
            capture_output=True, text=True, timeout=10,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if r.returncode == 0:
            return True
        if 'not found' in (r.stdout + r.stderr).lower() or 'not configured' in (r.stdout + r.stderr).lower():
            return True  # already gone — success
    except Exception:
        pass
    # Belt and braces: the address may have been written to the persistent
    # store by a pre-v5.2 build, or parked on a different interface after a
    # dock re-enumeration shifted the index. Remove it wherever it lives.
    try:
        cmd = (f"Remove-NetIPAddress -IPAddress '{ip}' -Confirm:$false "
               f"-ErrorAction SilentlyContinue")
        subprocess.run(
            ['powershell', '-NoProfile', '-Command', cmd],
            capture_output=True, text=True, timeout=15,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        return True
    except Exception:
        return False


def _ip_in_use(ip, timeout_s=0.4):
    """Quick ping probe — True if something answers, False if no response.
    Used to pick a free host IP for the toolkit to add to a subnet."""
    import subprocess
    try:
        # Windows: -n 1 single ping, -w timeout in ms
        r = subprocess.run(
            ['ping', '-n', '1', '-w', str(int(timeout_s * 1000)), ip],
            capture_output=True, text=True, timeout=timeout_s + 1,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        return r.returncode == 0
    except Exception:
        return False


def _pick_free_host_ip(subnet_base, mask, candidates=(99, 98, 97, 250, 249, 200, 150, 100)):
    """Pick a free host IP in the subnet for the toolkit to add to its NIC.
    Tries 99, 98, 97, 250, 249, 200, 150, 100 by default.
    subnet_base: first 3 octets like '10.0.42'  (assumes /24-style subnetting
    for picking; for /16 the same .99 in the right /24 still works).
    Returns the IP string or None if all candidates are in use."""
    for last in candidates:
        candidate = f"{subnet_base}.{last}"
        if not _ip_in_use(candidate):
            return candidate
    return None


def _unique_camera_subnets(cameras):
    """Walk the camera list, return [{'gateway': ..., 'mask': ..., 'subnet_base': '10.0.42'}, ...]
    with one entry per unique subnet. Deduped — 50 cameras at 10.0.42.x = ONE entry."""
    seen = set()
    out = []
    for c in cameras:
        gw = (c.get('gateway') or '').strip()
        mask = (c.get('subnet') or '255.255.255.0').strip()
        if not gw or '.' not in gw:
            continue
        parts = gw.split('.')
        if len(parts) != 4:
            continue
        # subnet_base: first 3 octets of the gateway. Crude but covers 99% of
        # camera VLAN deployments which are /24 or /16 with cameras in the
        # last octet ranges. For /16, picking .99 in the same first-3-octet
        # group still puts the host in the routable subnet.
        subnet_base = '.'.join(parts[:3])
        key = (subnet_base, mask)
        if key in seen:
            continue
        seen.add(key)
        out.append({'gateway': gw, 'mask': mask, 'subnet_base': subnet_base})
    return out


def _get_local_ipv4_prefixes():
    """v4.4.7 — list of {ip, prefix_len, iface_index} for every UP IPv4 address
    on the host. Used to decide whether the toolkit already has a route to a
    candidate camera IP (and therefore doesn't need to alias)."""
    import subprocess
    try:
        result = subprocess.run(
            ['powershell', '-NoProfile', '-Command',
             "Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
             "Where-Object { $_.IPAddress -notlike '127.*' -and $_.AddressState -eq 'Preferred' } | "
             "Select-Object IPAddress,PrefixLength,InterfaceIndex | ConvertTo-Json -Compress"],
            capture_output=True, text=True, timeout=8,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if result.returncode != 0 or not result.stdout.strip():
            return []
        data = json.loads(result.stdout)
        if isinstance(data, dict):
            data = [data]
        out = []
        for d in data:
            ip = d.get('IPAddress')
            if not ip:
                continue
            out.append({'ip': ip,
                        'prefix_len': int(d.get('PrefixLength') or 0),
                        'iface_index': int(d.get('InterfaceIndex') or 0)})
        return out
    except Exception:
        return []


def _ipv4_to_int(s):
    try:
        a, b, c, d = (int(x) for x in s.split('.'))
        return (a << 24) | (b << 16) | (c << 8) | d
    except Exception:
        return None


def _ip_in_same_subnet(target_ip, my_ip, prefix_len):
    """True if target_ip is in the same /prefix_len subnet as my_ip."""
    if not (1 <= prefix_len <= 32):
        return False
    ti = _ipv4_to_int(target_ip)
    mi = _ipv4_to_int(my_ip)
    if ti is None or mi is None:
        return False
    mask = (0xFFFFFFFF << (32 - prefix_len)) & 0xFFFFFFFF
    return (ti & mask) == (mi & mask)


def _have_route_to(target_ip):
    """If any current local IPv4 covers target_ip's subnet, return that entry
    dict ({ip, prefix_len, iface_index}). Else None."""
    if not target_ip or '.' not in target_ip:
        return None
    for entry in _get_local_ipv4_prefixes():
        if _ip_in_same_subnet(target_ip, entry['ip'], entry['prefix_len']):
            return entry
    return None


def _iface_ipv4_state(iface_index):
    """v5.2.1 — one NIC's own IPv4 addresses in EVERY AddressState, plus its
    link status. _have_route_to() only counts 'Preferred' addresses, and
    Windows parks a static IP as 'Tentative' while the port has no link, so on
    its own it reports an unplugged cable as "different subnet".
    Returns {'up': True/False/None (unknown), 'addrs': [{ip, prefix_len, state}]}."""
    import subprocess
    out = {'up': None, 'addrs': []}
    try:
        idx = int(iface_index)
    except (TypeError, ValueError):
        return out
    cmd = (f"$a = Get-NetAdapter -InterfaceIndex {idx} -ErrorAction SilentlyContinue; "
           f"$ips = @(Get-NetIPAddress -InterfaceIndex {idx} -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
           "Select-Object IPAddress,PrefixLength,@{n='State';e={[string]$_.AddressState}}); "
           "[pscustomobject]@{Status=[string]$a.Status; Ips=$ips} | ConvertTo-Json -Compress -Depth 3")
    try:
        result = subprocess.run(
            ['powershell', '-NoProfile', '-Command', cmd],
            capture_output=True, text=True, timeout=8,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if result.returncode != 0 or not result.stdout.strip():
            return out
        data = json.loads(result.stdout)
    except Exception:
        return out
    status = (data.get('Status') or '').strip()
    if status:
        out['up'] = (status == 'Up')
    ips = data.get('Ips') or []
    if isinstance(ips, dict):
        ips = [ips]
    for d in ips:
        ip = d.get('IPAddress')
        if ip and not ip.startswith('169.254.'):
            out['addrs'].append({'ip': ip,
                                 'prefix_len': int(d.get('PrefixLength') or 0),
                                 'state': d.get('State') or ''})
    # Active addresses first, so a caller's "first covering address" is the
    # usable one when a NIC holds two on the same subnet.
    out['addrs'].sort(key=lambda a: a['state'] != 'Preferred')
    return out


def _confirm_alias(iface_index, ip, target_ip, timeout_s=8.0):
    """v5.2.1 — prove an alias the toolkit just added is really usable: on
    THIS interface, activated by Windows (Preferred), and the address Windows
    will send from when talking to target_ip. _netsh_add_ip() alone can't say
    that — it counts "already exists" as success even when the address sits
    on another NIC. Polls until Preferred or timeout (Windows runs a duplicate
    check on a new address first). Blocking; call it off the Tk thread.
    Returns {'ok', 'state', 'iface', 'source', 'elapsed'}."""
    import subprocess
    try:
        want_idx = int(iface_index)
    except (TypeError, ValueError):
        want_idx = None
    cmd = (f"$a = @(Get-NetIPAddress -IPAddress '{ip}' -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
           "Select-Object InterfaceIndex,@{n='State';e={[string]$_.AddressState}}); "
           f"$r = Find-NetRoute -RemoteIPAddress '{target_ip}' -ErrorAction SilentlyContinue | "
           "Where-Object { $_.IPAddress } | Select-Object -First 1; "
           "[pscustomobject]@{Addr=$a; Src=[string]$r.IPAddress} | ConvertTo-Json -Compress -Depth 3")
    res = {'ok': False, 'state': '', 'iface': None, 'source': '', 'elapsed': 0.0}
    t0 = time.time()
    while True:
        try:
            r = subprocess.run(['powershell', '-NoProfile', '-Command', cmd],
                               capture_output=True, text=True, timeout=10,
                               creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            data = json.loads(r.stdout) if r.returncode == 0 and r.stdout.strip() else {}
        except Exception:
            data = {}
        addrs = data.get('Addr') or []
        if isinstance(addrs, dict):
            addrs = [addrs]
        mine = next((a for a in addrs if want_idx is not None
                     and int(a.get('InterfaceIndex') or 0) == want_idx), None)
        pick = mine or (addrs[0] if addrs else None)
        res['state'] = (pick or {}).get('State') or ''
        res['iface'] = int(pick.get('InterfaceIndex') or 0) if pick else None
        res['source'] = (data.get('Src') or '').strip()
        res['elapsed'] = round(time.time() - t0, 1)
        # Stop as soon as the answer can't improve: live, a clash, or gone.
        if mine and res['state'] == 'Preferred':
            res['ok'] = (res['source'] == ip)
            return res
        if res['state'] == 'Duplicate' or res['elapsed'] >= timeout_s:
            return res
        time.sleep(0.7)


# v4.4.8 — Find Camera Anywhere defaults.
# Common /24 ranges where reused cameras tend to live. Covers ~90% of
# real-world "tech plugs in a camera from a prior customer site" scenarios.
DEFAULT_FIND_ANYWHERE_SUBNETS = (
    '10.0.0', '10.0.1', '192.168.0', '192.168.1', '192.168.50', '172.16.0',
)
# Axis OUI prefixes — dash-formatted to match Get-NetNeighbor output.
# Kept only as a last-resort default; every live caller now passes the active
# protocol's MAC_OUIS instead, so a Bosch/Hanwha job harvests its own vendor.
AXIS_OUI_PREFIXES = ('B8-A4-4F', '00-40-8C', 'AC-CC-8E', 'E8-27-25')


def _placeholder_model(model):
    """v5.3.6 — True for 'models' that are really discovery placeholders:
    blank, '?', '(Auth Required)', 'Bosch Camera (needs initial password)',
    'Bosch Camera (f000b643)' (a hardware id) or plain 'Bosch Camera'."""
    m = (model or '').strip()
    if not m or m in ('?', '(Auth Required)', 'Unknown', '(any)', 'Bosch Camera'):
        return True
    low = m.lower()
    return 'needs initial password' in low or low.startswith('bosch camera (')


def _normalize_mac(mac):
    """'B8:A4:4F:8B:F3:BB' / 'b8-a4-4f-8b-f3-bb' / 'B8A44F8BF3BB' → 'B8A44F8BF3BB'.
    Returns '' if not parseable as a 12-hex-digit MAC."""
    if not mac:
        return ''
    s = ''.join(c for c in str(mac) if c not in ':-. ').upper()
    if len(s) == 12 and all(c in '0123456789ABCDEF' for c in s):
        return s
    return ''


def _parse_mac_whitelist(text):
    """Split free-form text (lines, commas, semicolons) into a set of normalized
    12-hex-digit MACs. Used to allow specific non-camera-OUI devices through
    the bundled DHCP MAC filter (e.g. an unusual rebadged camera, a deliberate
    test rig)."""
    out = set()
    if not text:
        return out
    for chunk in str(text).replace(',', '\n').replace(';', '\n').splitlines():
        m = _normalize_mac(chunk.strip())
        if m:
            out.add(m)
    return out


def _mac_oui_allowed(mac, oui_bytes_list):
    """True if the MAC's first 3 bytes match any entry in oui_bytes_list.
    oui_bytes_list is the same b'\\x..\\x..\\x..' form used by per-protocol
    MAC_OUIS class attributes (so we can pass `protocol.MAC_OUIS` directly)."""
    norm = _normalize_mac(mac)
    if not norm or not oui_bytes_list:
        return False
    try:
        prefix = bytes.fromhex(norm[:6])
    except ValueError:
        return False
    return any(prefix == oui for oui in oui_bytes_list)


def _arp_table():
    """v4.4.8 — Snapshot of the OS ARP table across all NICs. Used by
    Find Anywhere to harvest MAC matches after a TCP probe sweep."""
    import subprocess
    try:
        result = subprocess.run(
            ['powershell', '-NoProfile', '-Command',
             "Get-NetNeighbor -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
             "Where-Object { $_.LinkLayerAddress -and $_.LinkLayerAddress -ne '00-00-00-00-00-00' "
             "-and $_.LinkLayerAddress -ne 'FF-FF-FF-FF-FF-FF' "
             "-and $_.IPAddress -notlike '224.*' "
             "-and $_.IPAddress -notlike '239.*' "
             "-and $_.IPAddress -notlike '255.*' } | "
             "Select-Object IPAddress,LinkLayerAddress,InterfaceIndex,InterfaceAlias,State | "
             "ConvertTo-Json -Compress"],
            capture_output=True, text=True, timeout=8,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if result.returncode != 0 or not result.stdout.strip():
            return []
        data = json.loads(result.stdout)
        if isinstance(data, dict):
            data = [data]
        out = []
        for d in data:
            ip = d.get('IPAddress')
            mac = d.get('LinkLayerAddress')
            if not ip or not mac:
                continue
            out.append({'ip': ip, 'mac': mac.upper(),
                        'iface_index': d.get('InterfaceIndex'),
                        'iface_alias': d.get('InterfaceAlias'),
                        'state': d.get('State')})
        return out
    except Exception:
        return []


def _tcp_probe_sweep(subnet_base, ports=(80, 443), timeout_s=0.4,
                    max_concurrent=64, on_progress=None, cancel_flag=None):
    """v4.4.8 — Probe TCP/80 (then /443) on every host in a /24. The
    intent is not to find HTTP listeners directly — it's to populate the
    OS ARP cache. Even a connection that ultimately times out will trigger
    an ARP request, and the camera (alive at L2) will reply, so we can
    read the cache afterwards.

    Returns count of probes that actually got a TCP connection (informational).
    Caller reads the ARP table separately."""
    import socket
    import concurrent.futures

    targets = [f"{subnet_base}.{n}" for n in range(1, 255)]
    hits = 0

    def probe(ip):
        if cancel_flag is not None and cancel_flag.get('cancel'):
            return False
        for port in ports:
            try:
                with socket.create_connection((ip, port), timeout=timeout_s):
                    return True
            except Exception:
                continue
        return False

    completed = 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=max_concurrent) as ex:
        futures = {ex.submit(probe, ip): ip for ip in targets}
        for fut in concurrent.futures.as_completed(futures):
            completed += 1
            try:
                if fut.result():
                    hits += 1
            except Exception:
                pass
            if on_progress:
                try:
                    on_progress(completed, len(targets))
                except Exception:
                    pass
            if cancel_flag is not None and cancel_flag.get('cancel'):
                break
    return hits


def _arp_matches_in_subnet(subnet_base, mac_oui_prefixes=None, oui_bytes=None):
    """Read the ARP table, return entries whose IP is in subnet_base.x AND
    whose MAC belongs to the camera vendor we're looking for.

    Pass `oui_bytes` — the active protocol's MAC_OUIS — so a Bosch or Hanwha
    job harvests its own vendor. The old dash-string `mac_oui_prefixes` form is
    still accepted for callers that have prefixes but no protocol handy.
    Before v5.2 this defaulted to Axis, so every sweep in every brand mode
    could only ever "find" Axis cameras and silently dropped the others."""
    out = []
    seen_macs = set()
    if oui_bytes is None and mac_oui_prefixes is None:
        mac_oui_prefixes = AXIS_OUI_PREFIXES
    oui_set = tuple(p.upper() for p in (mac_oui_prefixes or ()))
    for entry in _arp_table():
        ip = entry.get('ip', '')
        mac = entry.get('mac', '')
        if not ip or not mac:
            continue
        if not ip.startswith(subnet_base + '.'):
            continue
        if oui_bytes is not None:
            if not _mac_oui_allowed(mac, oui_bytes):
                continue
        elif not any(mac.startswith(prefix) for prefix in oui_set):
            continue
        if mac in seen_macs:
            continue
        seen_macs.add(mac)
        out.append(entry)
    return out


def _save_multihome_state(entries):
    try:
        path = MULTIHOME_STATE_FILE()
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(entries, f, indent=2)
    except Exception:
        pass


def _load_multihome_state():
    try:
        path = MULTIHOME_STATE_FILE()
        if not path.exists():
            return []
        with open(path, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return []


def _clear_multihome_state():
    try:
        path = MULTIHOME_STATE_FILE()
        if path.exists():
            path.unlink()
    except Exception:
        pass


def _ensure_output_csv_header():
    """Create programmed_cameras.csv with current header, or migrate older headers
    in-place. Migrations supported (newest-first):
      - 7-col (no BuildingReportsLabel) → add blank cell before Timestamp
      - 6-col (no Firmware, no BuildingReportsLabel) → add both blanks"""
    if not os.path.exists(OUTPUT_CSV):
        os.makedirs(os.path.dirname(OUTPUT_CSV) or '.', exist_ok=True)
        with open(OUTPUT_CSV, 'w', newline='') as f:
            csv.writer(f).writerow(OUTPUT_CSV_HEADER)
        return
    try:
        with open(OUTPUT_CSV, 'r', newline='') as f:
            rows = list(csv.reader(f))
    except Exception:
        return
    if not rows:
        with open(OUTPUT_CSV, 'w', newline='') as f:
            csv.writer(f).writerow(OUTPUT_CSV_HEADER)
        return
    header = rows[0]
    if header == OUTPUT_CSV_HEADER:
        return
    # Migrate
    new_rows = [OUTPUT_CSV_HEADER]
    for row in rows[1:]:
        if len(row) == 7 and 'Firmware' in header:
            # 7-col: CameraName,IPAddress,SerialNumber,MACAddress,Model,Firmware,Timestamp
            new_rows.append(row[:6] + [''] + row[6:])
        elif len(row) == 6:
            # 6-col: CameraName,IPAddress,SerialNumber,MACAddress,Model,Timestamp
            new_rows.append(row[:5] + ['', ''] + row[5:])
        else:
            new_rows.append(row)
    with open(OUTPUT_CSV, 'w', newline='') as f:
        csv.writer(f).writerows(new_rows)


# ============================================================================
# SETTINGS MANAGER
# ============================================================================
class SettingsManager:
    def __init__(self):
        self.config = configparser.ConfigParser()
        self.load()
        self.apply_export_dir()

    def load(self):
        if os.path.exists(SETTINGS_FILE):
            self.config.read(SETTINGS_FILE)
        # Ensure all default sections/keys exist
        for section, values in DEFAULT_SETTINGS.items():
            if section not in self.config:
                self.config[section] = {}
            for key, val in values.items():
                if key not in self.config[section]:
                    self.config[section][key] = val
        self.save()

    def save(self):
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        with open(SETTINGS_FILE, 'w') as f:
            self.config.write(f)

    def apply_export_dir(self):
        """Point EXPORT_DIR at the user's configured folder (or the default) and rebind the
        module-level export paths so the rest of the code picks it up without further work."""
        global EXPORT_DIR
        configured = (self.config.get('general', 'export_dir', fallback='') or '').strip()
        target = Path(configured) if configured else _default_export_dir()
        try:
            target.mkdir(parents=True, exist_ok=True)
        except Exception:
            target = _default_export_dir()
            target.mkdir(parents=True, exist_ok=True)
        EXPORT_DIR = target
        _rebind_export_paths()
    
    def get(self, section, key):
        return self.config.get(section, key, fallback=DEFAULT_SETTINGS.get(section, {}).get(key, ''))
    
    def get_bool(self, section, key):
        return self.config.getboolean(section, key, fallback=True)
    
    def set(self, section, key, value):
        if section not in self.config:
            self.config[section] = {}
        self.config[section][key] = str(value)
        self.save()


# ============================================================================
# DATA MANAGERS
# ============================================================================
class CameraDataManager:
    """Manages camera list - stored as JSON internally"""
    def __init__(self):
        self.cameras = []
        self.load()
    
    def load(self):
        if os.path.exists(CAMERAS_FILE):
            try:
                with open(CAMERAS_FILE, 'r') as f:
                    self.cameras = json.load(f)
            except:
                self.cameras = []
        # Auto-clean duplicates on load
        removed = self.dedup_camera_list()
        if removed:
            self.save()
        return self.cameras
    
    def save(self):
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        with open(CAMERAS_FILE, 'w') as f:
            json.dump(self.cameras, f, indent=2)
    
    def add(self, camera):
        self.cameras.append(camera)
        self.save()
    
    def upsert(self, camera):
        """Add or update camera. Match by serial first, then MAC, then IP fallback.
        When updating, merges new data INTO existing — doesn't wipe user edits.
        Also removes any duplicate entries sharing the same serial or MAC."""
        def merge_into(existing, new_data):
            """Merge new_data into existing, only filling empty/placeholder fields"""
            for key, val in new_data.items():
                old_val = existing.get(key, '')
                if val and (not old_val or old_val == '(Auth Required)'):
                    existing[key] = val
            return existing
        
        def normalize_mac(mac):
            return mac.upper().replace(':', '').replace('-', '').strip() if mac else ''
        
        def dedup_after_merge(keep_index):
            """Remove any OTHER entries that share the same serial or MAC as the kept entry."""
            kept = self.cameras[keep_index]
            kept_serial = kept.get('serial', '')
            kept_mac = normalize_mac(kept.get('mac', ''))
            to_remove = []
            for i, cam in enumerate(self.cameras):
                if i == keep_index:
                    continue
                if kept_serial and cam.get('serial') == kept_serial:
                    to_remove.append(i)
                elif kept_mac and normalize_mac(cam.get('mac', '')) == kept_mac:
                    to_remove.append(i)
            for i in sorted(to_remove, reverse=True):
                del self.cameras[i]
            return len(to_remove)
        
        # 1. Match by serial (hardware identity)
        cam_serial = camera.get('serial')
        if cam_serial:
            for i, existing in enumerate(self.cameras):
                if existing.get('serial') == cam_serial:
                    merge_into(existing, camera)
                    dedup_after_merge(i)
                    return 'updated'
        
        # 2. Match by MAC if no serial match
        cam_mac = normalize_mac(camera.get('mac', ''))
        if cam_mac:
            for i, existing in enumerate(self.cameras):
                if normalize_mac(existing.get('mac', '')) == cam_mac:
                    merge_into(existing, camera)
                    dedup_after_merge(i)
                    return 'updated'
        
        # 3. Match by IP as last resort (only if existing has no serial/mac)
        cam_ip = camera.get('ip')
        if cam_ip:
            for i, existing in enumerate(self.cameras):
                if existing.get('ip') == cam_ip:
                    if not existing.get('serial') and not existing.get('mac'):
                        merge_into(existing, camera)
                        return 'updated'
        
        self.cameras.append(camera)
        # Clean up stale entries: if this new camera has identity (serial/MAC),
        # remove any existing entries at the same IP (or new_ip) with NO identity — 
        # those are stale auth-required ghosts of the same physical camera
        new_idx = len(self.cameras) - 1
        new_serial = camera.get('serial', '')
        new_mac = normalize_mac(camera.get('mac', ''))
        if new_serial or new_mac:
            new_ips = set()
            for key in ('ip', 'new_ip'):
                val = camera.get(key, '')
                if val:
                    new_ips.add(val)
            if new_ips:
                to_remove = []
                for i, existing in enumerate(self.cameras):
                    if i == new_idx:
                        continue
                    if not existing.get('serial') and not normalize_mac(existing.get('mac', '')):
                        existing_ips = set()
                        for key in ('ip', 'new_ip'):
                            val = existing.get(key, '')
                            if val:
                                existing_ips.add(val)
                        if new_ips & existing_ips:
                            to_remove.append(i)
                for i in sorted(to_remove, reverse=True):
                    if i < new_idx:
                        new_idx -= 1
                    del self.cameras[i]
        return 'added'
    
    def update(self, index, camera):
        if 0 <= index < len(self.cameras):
            self.cameras[index] = camera
            self.save()
    
    def delete(self, index):
        if 0 <= index < len(self.cameras):
            del self.cameras[index]
            self.save()
    
    def clear(self):
        self.cameras = []
        self.save()
    
    def get_all(self):
        return self.cameras
    
    def dedup_camera_list(self):
        """Remove duplicate entries sharing the same serial or MAC.
        When duplicates found, keep the entry with the most data (most non-empty fields),
        but merge any missing fields from removed entries first.
        Returns number of entries removed."""
        def normalize_mac(mac):
            return mac.upper().replace(':', '').replace('-', '').strip() if mac else ''
        
        def richness(cam):
            """Count non-empty meaningful fields — richer entry wins"""
            score = 0
            for key in ('name', 'hostname', 'ip', 'model', 'serial', 'mac', 'gateway', 'subnet', 'number',
                        'switch', 'port'):
                val = cam.get(key, '')
                if val and val != '(Auth Required)':
                    score += 1
            return score
        
        def merge_into(target, source):
            """Fill empty fields in target from source"""
            for key, val in source.items():
                old_val = target.get(key, '')
                if val and (not old_val or old_val == '(Auth Required)'):
                    target[key] = val
        
        # Group by serial
        serial_groups = {}
        for i, cam in enumerate(self.cameras):
            s = cam.get('serial', '')
            if s:
                serial_groups.setdefault(s, []).append(i)
        
        # Group by MAC
        mac_groups = {}
        for i, cam in enumerate(self.cameras):
            m = normalize_mac(cam.get('mac', ''))
            if m:
                mac_groups.setdefault(m, []).append(i)
        
        to_remove = set()
        
        # For each group with duplicates, keep richest entry, merge others into it
        for group in list(serial_groups.values()) + list(mac_groups.values()):
            if len(group) <= 1:
                continue
            best = max(group, key=lambda i: richness(self.cameras[i]))
            for i in group:
                if i != best:
                    # Merge data from duplicate into the keeper before removing
                    merge_into(self.cameras[best], self.cameras[i])
                    to_remove.add(i)
        
        for i in sorted(to_remove, reverse=True):
            del self.cameras[i]
        
        return len(to_remove)
    
    def get_valid_for_programming(self):
        """Returns cameras with all required fields for programming"""
        return [c for c in self.cameras if c.get('ip') and c.get('gateway') and c.get('subnet') and not c.get('processed')]
    
    def get_valid_for_basic_ops(self):
        """Returns cameras with at least name and IP"""
        return [c for c in self.cameras if c.get('ip')]
    
    def mark_processed(self, index):
        if 0 <= index < len(self.cameras):
            self.cameras[index]['processed'] = True
            self.cameras[index]['status'] = 'done'
            self.save()
    
    def mark_failed(self, index, reason=''):
        if 0 <= index < len(self.cameras):
            self.cameras[index]['processed'] = False
            self.cameras[index]['status'] = 'failed'
            self.cameras[index]['fail_reason'] = reason
            self.save()
    
    def import_from_csv(self, filepath):
        """Import from CSV/TXT file"""
        imported = 0
        with open(filepath, 'r') as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith('#'):
                    parts = line.split(',')
                    if len(parts) >= 2:
                        mac_raw = parts[6].strip() if len(parts) > 6 else ''
                        cam = {
                            'name': parts[0].strip(),
                            'ip': parts[1].strip(),
                            'gateway': parts[2].strip() if len(parts) > 2 else '',
                            'subnet': parts[3].strip() if len(parts) > 3 else '',
                            'model': parts[4].strip() if len(parts) > 4 else '',
                            'new_ip': parts[5].strip() if len(parts) > 5 else '',
                            'mac': mac_raw.upper(),
                            'processed': False
                        }
                        self.cameras.append(cam)
                        imported += 1
        self.save()
        return imported

    def export_to_csv(self, filepath):
        """Export to CSV file"""
        with open(filepath, 'w', newline='') as f:
            w = csv.writer(f)
            w.writerow(['Camera Name', 'IP Address', 'Gateway', 'Subnet', 'Model', 'New IP', 'MAC Address', 'Processed',
                        'Switch', 'Port'])
            for cam in self.cameras:
                w.writerow([cam.get('name',''), cam.get('ip',''), cam.get('gateway',''),
                           cam.get('subnet',''), cam.get('model',''), cam.get('new_ip',''),
                           cam.get('mac',''),
                           'Yes' if cam.get('processed') else 'No',
                           cam.get('switch', ''), cam.get('port', '')])

    def rows_with_ports(self):
        """v5.3.0 — cameras that carry a switch port (the sheet said where each one plugs in)."""
        return [c for c in self.cameras if str(c.get('port') or '').strip()]


class PasswordDataManager:
    """Manages password list - stored as JSON"""
    def __init__(self):
        self.passwords = []
        self.load()
    
    def load(self):
        if os.path.exists(PASSWORDS_FILE):
            try:
                with open(PASSWORDS_FILE, 'r') as f:
                    self.passwords = json.load(f)
            except:
                self.passwords = []
        return self.passwords
    
    def save(self):
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        with open(PASSWORDS_FILE, 'w') as f:
            json.dump(self.passwords, f, indent=2)
    
    def add(self, password):
        if password and password not in self.passwords:
            self.passwords.append(password)
            self.save()
    
    def delete(self, index):
        if 0 <= index < len(self.passwords):
            del self.passwords[index]
            self.save()
    
    def clear(self):
        self.passwords = []
        self.save()
    
    def get_all(self):
        return self.passwords


class AdditionalUsersDataManager:
    """Manages additional camera users - stored as JSON list of {username, password, role}"""
    # ROLES — Axis user role options.
    # 'Administrator', 'Operator', 'Viewer' = added to BOTH VAPIX and ONVIF
    #   databases. Standard for users who need web-UI access AND VMS pickup.
    # 'ONVIF-only Operator' (v4.3 #10c) = added ONLY to the ONVIF database,
    #   not VAPIX. For VMS service accounts (Milestone, Genetec, exacqVision)
    #   that don't need web-UI access. add_user() detects this role and
    #   skips the VAPIX pwdgrp.cgi POST.
    ROLES = ['Administrator', 'Operator', 'Viewer', 'ONVIF-only Operator']

    def __init__(self):
        self.users = []
        self.load()

    def load(self):
        if os.path.exists(ADDITIONAL_USERS_FILE):
            try:
                with open(ADDITIONAL_USERS_FILE, 'r') as f:
                    self.users = json.load(f)
            except:
                self.users = []
        return self.users

    def save(self):
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        with open(ADDITIONAL_USERS_FILE, 'w') as f:
            json.dump(self.users, f, indent=2)

    def add(self, username, password, role='Operator'):
        if not username:
            return False
        # Don't add duplicate usernames
        for u in self.users:
            if u['username'].lower() == username.lower():
                return False
        self.users.append({'username': username, 'password': password, 'role': role})
        self.save()
        return True

    def update(self, index, username, password, role='Operator'):
        """v5.2.1 — edit one user in place (double-click on the list). Same
        duplicate rule as add(), ignoring the row being edited."""
        if not username or not (0 <= index < len(self.users)):
            return False
        for i, u in enumerate(self.users):
            if i != index and u['username'].lower() == username.lower():
                return False
        self.users[index] = {'username': username, 'password': password, 'role': role}
        self.save()
        return True

    def delete(self, index):
        if 0 <= index < len(self.users):
            del self.users[index]
            self.save()

    def clear(self):
        self.users = []
        self.save()

    def get_all(self):
        return self.users


# AxisDiscovery (UDP 19540, the AXIS IP Utility protocol) lived here.
# Nothing in the app ever called it - every discovery path uses DHCP
# snooping, mDNS, SSDP or L2 instead. It carried its own fourth copy of
# the Axis OUI table, so it was a standing invitation to 'fix' discovery
# in a class that never runs. Removed in v5.2 (~160 lines).


# ============================================================================
# AXIS CAMERA DISCOVERY via DHCP SNOOPING
# ============================================================================
class AxisDHCPDiscovery:
    """
    Discovers Axis cameras by listening for DHCP DISCOVER broadcasts.
    Firmware 12.0+ cameras with no DHCP server broadcast DHCPDISCOVER
    every few seconds with hostname, model, MAC embedded in DHCP options.
    This is the fastest discovery method — purely passive, Layer 2 broadcast,
    no routing or multicast required. Works on any subnet.
    """
    DHCP_SERVER_PORT = 67
    DHCP_CLIENT_PORT = 68
    DHCP_MAGIC = b'\x63\x82\x53\x63'

    # Known Axis MAC OUI prefixes (e8:27:25 is Axis's 2023 block)
    AXIS_OUIS = [b'\x00\x40\x8c', b'\xac\xcc\x8e', b'\xb8\xa4\x4f', b'\xe8\x27\x25']

    @staticmethod
    def discover(timeout=5, callback=None):
        """Listen for DHCP DISCOVER broadcasts from Axis cameras.
        Returns list of camera dicts with mac, model, serial, hostname."""
        cameras = []
        seen_macs = set()

        try:
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
            sock.bind(('', AxisDHCPDiscovery.DHCP_SERVER_PORT))
            sock.settimeout(0.5)
        except OSError:
            # Port 67 in use (DHCP server running) — can't snoop
            return cameras

        end_time = time.time() + timeout
        while time.time() < end_time:
            try:
                data, addr = sock.recvfrom(2048)
                camera = AxisDHCPDiscovery._parse_dhcp(data)
                if camera:
                    key = camera['mac']
                    if key not in seen_macs:
                        seen_macs.add(key)
                        cameras.append(camera)
                        if callback:
                            callback(camera)
            except socket.timeout:
                continue
            except Exception:
                continue

        sock.close()
        return cameras

    @staticmethod
    def _parse_dhcp(data):
        """Parse a DHCP packet and extract Axis camera info.
        Returns camera dict or None if not an Axis camera."""
        if len(data) < 240:
            return None

        op = data[0]
        if op != 1:  # Not a BOOTP request
            return None

        hlen = data[2]
        if hlen != 6:
            return None

        # Client MAC address at bytes 28-33
        mac_bytes = data[28:34]
        mac = ':'.join(f'{b:02X}' for b in mac_bytes)

        # Which camera vendor owns this MAC?
        is_axis_mac = any(mac_bytes[:3] == oui for oui in AxisDHCPDiscovery.AXIS_OUIS)
        is_bosch_mac = any(mac_bytes[:3] == oui for oui in BOSCH_OUIS)
        is_hanwha_mac = any(mac_bytes[:3] == oui for oui in HANWHA_OUIS)

        # Check for DHCP magic cookie at offset 236
        if data[236:240] != AxisDHCPDiscovery.DHCP_MAGIC:
            return None

        # Parse DHCP options
        hostname = ''
        vendor = ''
        msg_type = 0
        i = 240
        while i < len(data):
            opt = data[i]
            if opt == 255:  # End
                break
            if opt == 0:  # Pad
                i += 1
                continue
            if i + 1 >= len(data):
                break
            olen = data[i + 1]
            if i + 2 + olen > len(data):
                break
            oval = data[i + 2:i + 2 + olen]
            if opt == 53:   # Message Type
                msg_type = oval[0]
            elif opt == 12:  # Hostname
                hostname = oval.decode('ascii', errors='ignore')
            elif opt == 60:  # Vendor Class Identifier
                vendor = oval.decode('ascii', errors='ignore')
            i += 2 + olen

        # Only care about DISCOVER (type 1) from a camera we recognize
        hl = hostname.lower()
        vl = vendor.lower()
        says_axis = 'axis' in hl or 'axis' in vl
        says_bosch = 'bosch' in hl or 'bosch' in vl
        says_hanwha = any(s in hl or s in vl for s in ('hanwha', 'wisenet', 'samsung'))
        if msg_type != 1:
            return None
        if not (is_axis_mac or is_bosch_mac or is_hanwha_mac
                or says_axis or says_bosch or says_hanwha):
            return None

        # Determine brand. OUI wins; vendor/hostname strings are the fallback.
        # Never default an unrecognized device to Axis — that mislabeling is
        # what made every unknown broadcaster look like an Axis camera.
        if is_bosch_mac or (says_bosch and not is_axis_mac):
            brand = 'bosch'
        elif is_hanwha_mac or (says_hanwha and not is_axis_mac):
            brand = 'hanwha'
        else:
            brand = 'axis'

        # Parse vendor string: "AXIS,Dome Camera,P3268-LV,12.3.56"
        model = ''
        serial = ''
        if vendor and brand == 'axis':
            parts = vendor.split(',')
            if len(parts) >= 3:
                model = f"AXIS {parts[2].strip()}"

        # Derive serial from MAC (Axis serials = MAC without colons)
        serial = mac.replace(':', '')

        # Derive link-local IP from MAC (RFC 3927 — camera picks one, but we
        # know it from mDNS or can compute a guess). For now, leave IP empty
        # since DHCP DISCOVER comes from 0.0.0.0.
        # The actual IP will be found via mDNS A record after route is added.

        name_prefix = brand
        return {
            'ip': '',  # Camera has no routable IP yet — we'll find it
            'mac': mac,
            'model': model,
            'serial': serial,
            'hostname': hostname,
            'name': hostname or f"{name_prefix}-{serial.lower()}",
            'vendor': vendor,
            'brand': brand,
            '_source': 'dhcp',
        }


# ============================================================================
# BOSCH RCP-OVER-HTTP HELPER
# ============================================================================
class BoschRCP:
    """Static helper for Bosch RCP (Remote Control Protocol) over HTTP(S).
    Bosch cameras expose /rcp.xml for reading and writing configuration.

    v5.2.1 — rebuilt after the first real Bosch programming run (Boss,
    2026-09-28, hw F000B643 / sw 23500784), where every authenticated call
    had silently gone out anonymous:
      * /rcp.xml never sends an HTTP auth challenge. It answers 200 with
        <auth>0</auth><err>0x60</err>, and requests' HTTPDigestAuth only sends
        credentials AFTER a 401 challenge — so nothing ever logged in.
      * Basic credentials are honoured over HTTPS (<auth>2</auth>) and ignored
        over plain HTTP. HTTPS + pre-emptive Basic first; plain HTTP (with
        Digest, the old behaviour) only as a fallback for firmware without it.
      * The reply's <auth> level is the only proof of a login: public
        registers (IP, MAC, versions) read fine anonymously.
      * Types matter and a wrong one errors (0x60) or is silently ignored:
        unit name is P_UNICODE (hex UTF-16BE, NUL-terminated — the camera's
        own UI sends 'test' as 0x00740065007300740000), DHCP is T_OCTET, MAC
        is P_OCTET, reboot is F_FLAG 1 (all taken from the camera's rcp.js)."""

    @staticmethod
    def unicode_payload(text):
        """'test' -> '0x00740065007300740000' (P_UNICODE write payload)."""
        return '0x' + ''.join(f'{ord(c):04X}' for c in text) + '0000'

    @staticmethod
    def _request(ip, params, auth=None, timeout=5, scheme=None):
        """One RCP round-trip. Returns (reply_text, auth_level) or (None, 0).
        scheme None = HTTPS first, then HTTP. A blank password sends no
        credentials (factory-fresh cameras take their first password write
        anonymously)."""
        creds = auth if (auth and auth[1]) else None
        for sch in ([scheme] if scheme else ['https', 'http']):
            kwargs = {'params': params, 'timeout': timeout}
            if sch == 'https':
                kwargs['verify'] = False
                if creds:
                    kwargs['auth'] = HTTPBasicAuth(creds[0], creds[1])
            elif creds:
                kwargs['auth'] = HTTPDigestAuth(creds[0], creds[1])
            try:
                r = requests.get(f'{sch}://{ip}/rcp.xml', **kwargs)
            except (requests.exceptions.SSLError, requests.exceptions.ConnectionError):
                continue
            except Exception:
                return None, 0
            if r.status_code != 200 or '<rcp>' not in r.text:
                continue
            m = re.search(r'<auth>\s*(\d+)\s*</auth>', r.text)
            return r.text, (int(m.group(1)) if m else 0)
        return None, 0

    @staticmethod
    def auth_level(ip, auth, timeout=4):
        """The login level the camera grants these credentials (0 = none).
        Uses a public register, so the answer is about the login alone."""
        text, level = BoschRCP._request(
            ip, {'command': f"0x{RCP_CMD['hw_ver']:04x}", 'type': 'P_STRING',
                 'direction': 'READ', 'num': '1'}, auth=auth, timeout=timeout)
        return level if text else 0

    @staticmethod
    def rcp_read(ip, cmd_hex, rcp_type='P_STRING', auth=None, timeout=3, scheme=None, num=1):
        """Read a value from a Bosch camera via RCP.
        rcp_type: P_STRING, P_UNICODE (-> str), P_OCTET (-> '00 07 5f ...'),
        T_DWORD / T_OCTET / T_WORD / F_FLAG (-> int).
        scheme: None = HTTPS then HTTP; 'http'/'https' to pin one.
        Returns the parsed value, or None on error."""
        try:
            text, _level = BoschRCP._request(
                ip, {'command': f'0x{cmd_hex:04x}', 'type': rcp_type,
                     'direction': 'READ', 'num': str(num)},
                auth=auth, timeout=timeout, scheme=scheme)
            if not text or re.search(r'<err>', text):
                return None
            if rcp_type in ('P_STRING', 'P_OCTET'):
                m = re.search(r'<str>([^<]*)</str>', text)
                return m.group(1).strip() if m else None
            if rcp_type == 'P_UNICODE':
                m = re.search(r'<str>([^<]*)</str>', text)
                if not m:
                    return None
                raw = bytes(int(b, 16) for b in m.group(1).split())
                return raw.decode('utf-16-be', errors='ignore').split('\x00')[0]
            m = re.search(r'<result>.*?<dec>\s*(\d+)\s*</dec>', text, re.S)
            return int(m.group(1)) if m else None
        except Exception:
            return None

    @staticmethod
    def rcp_write(ip, cmd_hex, rcp_type, payload, auth, timeout=5, num=1):
        """Write a value to a Bosch camera via RCP. auth: (user, password).
        True only when the camera took it: no <err>, and — when credentials
        were given — the reply shows it actually logged us in."""
        try:
            if rcp_type == 'P_UNICODE' and not str(payload).startswith('0x'):
                payload = BoschRCP.unicode_payload(str(payload))
            text, level = BoschRCP._request(
                ip, {'command': f'0x{cmd_hex:04x}', 'type': rcp_type,
                     'direction': 'WRITE', 'num': str(num), 'payload': str(payload)},
                auth=auth, timeout=timeout)
            if not text or re.search(r'<err>', text):
                return False
            if auth and auth[1] and level == 0:
                return False
            return True
        except Exception:
            return False

    @staticmethod
    def probe_rcp(ip, timeout=2):
        """Positive Bosch identification that survives a locked-down camera.

        /config.js (the model source used below) is only readable once the
        camera has an initial password — a factory-fresh unit 303-redirects
        every page to /setpwd.htm, so config.js comes back as the password
        setup form with no device data in it. /rcp.xml keeps answering
        unauthenticated the whole time, and a well-formed <rcp> reply is
        something only a Bosch emits, so identification never has to depend on
        config.js. Individual registers may still return <err> on a locked
        camera; that's fine, the shape of the reply is the fingerprint.

        Returns {'scheme', 'hardware'?, 'firmware'?} or None if not a Bosch.
        Verified 2026-07-28 against a factory-state camera that returned
        hw F000B643 / sw 23500784 with no credentials."""
        for scheme in ('http', 'https'):
            kwargs = {'timeout': timeout}
            if scheme == 'https':
                kwargs['verify'] = False
            try:
                r = requests.get(
                    f'{scheme}://{ip}/rcp.xml',
                    params={'command': f"0x{RCP_CMD['hw_ver']:04x}",
                            'type': 'P_STRING', 'direction': 'READ', 'num': '1'},
                    **kwargs)
            except Exception:
                continue
            if '<rcp>' not in r.text:
                continue
            out = {'scheme': scheme}
            m = re.search(r'<result>\s*<str>([^<]*)</str>', r.text)
            if m and m.group(1).strip():
                out['hardware'] = m.group(1).strip()
            sw = BoschRCP.rcp_read(ip, RCP_CMD['sw_ver'], 'P_STRING',
                                   timeout=timeout, scheme=scheme)
            if sw:
                out['firmware'] = sw
            return out
        return None

    @staticmethod
    def needs_initial_password(ip, timeout=2):
        """True when the camera is still in factory 'set a password' mode.
        Bosch redirects the whole web UI to /setpwd.htm until that's done."""
        for scheme in ('http', 'https'):
            kwargs = {'timeout': timeout}
            if scheme == 'https':
                kwargs['verify'] = False
            try:
                r = requests.get(f'{scheme}://{ip}/', **kwargs)
            except Exception:
                continue
            if 'setpwd' in r.url.lower() or 'setpwd' in r.text.lower()[:4000]:
                return True
            return False
        return False

    @staticmethod
    def get_device_info(ip, timeout=3, password=None):
        """Get Bosch camera model/firmware/hardware from /config.js.
        v5.3.6 — once a camera has a password, config.js answers 401 to an
        anonymous read, so pass the password to get the real model (CTN, e.g.
        'FLEXIDOME IP indoor 8000i') instead of the RCP placeholder.
        Returns dict with 'model', 'firmware', 'hardware' or None.
        Older Bosch cameras may not have CTN (model) but will have HI/SW/Unit.

        Falls back to the RCP fingerprint when config.js is unreadable, so a
        factory-fresh or HTTPS-only camera still identifies as a Bosch."""
        info = {}
        try:
            _kw = {'auth': HTTPDigestAuth(BOSCH_DEFAULT_USER, password)} if password else {}
            r = requests.get(f'http://{ip}/config.js', timeout=timeout, **_kw)
            if r.status_code != 200:
                return BoschRCP._info_from_rcp(ip, timeout)

            for line in r.text.split('\n'):
                line = line.strip().rstrip(';')
                if line.startswith('var CTN'):
                    m = re.search(r'"([^"]+)"', line)
                    if m:
                        info['model'] = m.group(1)
                elif line.startswith('var SW'):
                    m = re.search(r"['\"]([^'\"]+)['\"]", line)
                    if m:
                        info['firmware'] = m.group(1)
                elif line.startswith('var HI'):
                    m = re.search(r"['\"]([^'\"]+)['\"]", line)
                    if m:
                        info['hardware'] = m.group(1)
                elif line.startswith('var Unit'):
                    m = re.search(r"['\"]([^'\"]+)['\"]", line)
                    if m:
                        info['unit'] = m.group(1)
            # Detect as Bosch if we got any Bosch-specific fields
            if info:
                if not info.get('model'):
                    # Older cameras: use Unit or hardware as model fallback
                    info['model'] = info.get('unit', info.get('hardware', 'Bosch Camera'))
                return info
            # config.js answered 200 but carried no device data — that's the
            # /setpwd.htm redirect on a factory-fresh camera. Ask RCP instead.
            return BoschRCP._info_from_rcp(ip, timeout)
        except Exception:
            return BoschRCP._info_from_rcp(ip, timeout)

    @staticmethod
    def _info_from_rcp(ip, timeout=3):
        """Model/firmware via the RCP fingerprint, for cameras whose config.js
        is unreadable. Returns None when the device isn't a Bosch at all."""
        probe = BoschRCP.probe_rcp(ip, timeout=min(timeout, 2))
        if not probe:
            return None
        info = {'_scheme': probe.get('scheme', 'http')}
        if probe.get('hardware'):
            info['hardware'] = probe['hardware']
        if probe.get('firmware'):
            info['firmware'] = probe['firmware']
        if BoschRCP.needs_initial_password(ip, timeout=min(timeout, 2)):
            info['needs_initial_password'] = True
            info['model'] = 'Bosch Camera (needs initial password)'
        else:
            info['model'] = f"Bosch Camera ({probe['hardware']})" if probe.get('hardware') \
                else 'Bosch Camera'
        return info

    @staticmethod
    def get_network_config(ip, timeout=3, scheme='http'):
        """Read network config from Bosch camera via RCP (no auth required).
        Returns dict with ip, subnet, gateway, dhcp, mac or empty dict."""
        config = {}
        val = BoschRCP.rcp_read(ip, RCP_CMD['ip'], 'P_STRING', timeout=timeout, scheme=scheme)
        if val:
            config['ip'] = val
        val = BoschRCP.rcp_read(ip, RCP_CMD['subnet'], 'P_STRING', timeout=timeout, scheme=scheme)
        if val:
            config['subnet'] = val
        val = BoschRCP.rcp_read(ip, RCP_CMD['gateway'], 'P_STRING', timeout=timeout, scheme=scheme)
        if val:
            config['gateway'] = val
        val = BoschRCP.rcp_read(ip, RCP_CMD['dhcp'], 'T_OCTET', timeout=timeout, scheme=scheme)
        if val is not None:
            config['dhcp'] = 'Yes' if val else 'No'   # factory reads 3, off = 0
        val = BoschRCP.rcp_read(ip, RCP_CMD['mac'], 'P_OCTET', timeout=timeout, scheme=scheme)
        if val:
            # MAC comes as "00 07 5f 9c 9e 75 " — normalize to colon-separated
            parts = val.split()
            if len(parts) >= 6:
                config['mac'] = ':'.join(p.upper() for p in parts[:6])
        return config


# ============================================================================
# LOCKOUT ERROR (Hanwha 490 response)
# ============================================================================
class LockoutError(Exception):
    """Raised when a Hanwha camera returns HTTP 490 (lockout)."""
    pass


# ============================================================================
# CAMERA PROTOCOL ABSTRACTION (ABC)
# ============================================================================
from abc import ABC, abstractmethod


class ProtocolCancelled(Exception):
    """Raised inside protocol methods when the wizard's cancel_flag fires
    while the call is in flight (during a retry sleep, between attempts).
    Caller should treat this as a clean abort, not a transient failure."""


class CameraProtocol(ABC):
    """Abstract base class for brand-specific camera operations.
    Each brand implements this interface so all operations can be
    brand-agnostic — just call self.protocol.method()."""

    # Subclasses set these
    BRAND_NAME = ''
    BRAND_KEY = ''
    DEFAULT_USER = ''
    DEFAULT_PASSWORD = ''
    FACTORY_IP = ''
    MAC_OUIS = []

    # v4.5.3 — cancel-aware machinery so set_network etc. respond to the
    # wizard's Cancel button within ~100ms instead of letting a 15s ReadTimeout
    # play out. App wires `protocol.cancel_check = lambda: self.cancel_flag`
    # next to log_callback at protocol-construction sites.
    cancel_check = None

    def _is_cancelled(self):
        """True if the wizard has set cancel_flag. Safe to call when the
        attribute isn't wired (returns False)."""
        cb = getattr(self, 'cancel_check', None)
        try:
            return bool(cb and cb())
        except Exception:
            return False

    def _cancellable_sleep(self, seconds, tick=0.1):
        """Sleep up to `seconds`, polling cancel_check every `tick` seconds.
        Raises ProtocolCancelled if cancelled mid-sleep. Use this in retry
        backoffs and settling delays so Cancel is responsive."""
        end = time.time() + seconds
        while True:
            if self._is_cancelled():
                raise ProtocolCancelled('cancelled during sleep')
            remaining = end - time.time()
            if remaining <= 0:
                return
            time.sleep(min(tick, remaining))

    def _check_cancel(self):
        """Raise ProtocolCancelled if the wizard has cancelled. Call before
        each retry attempt and before each protocol leg so we don't fire
        more requests after the user has asked to stop."""
        if self._is_cancelled():
            raise ProtocolCancelled('cancelled')

    @abstractmethod
    def create_initial_user(self, ip, password, existing_pwd=None):
        """Set password on a factory-default camera. Returns True/False.
        existing_pwd is an optional fallback for protocols that can change
        an existing root user's password when bootstrap fails (Axis v4.5.1)."""

    @abstractmethod
    def set_network(self, ip, password, new_ip, subnet, gateway):
        """Set static IP, subnet, gateway and disable DHCP. Returns True/False."""

    @abstractmethod
    def set_hostname(self, ip, password, hostname):
        """Set network hostname. Returns True/False."""

    @abstractmethod
    def reboot(self, ip, password):
        """Reboot camera. Returns True/False."""

    @abstractmethod
    def get_serial(self, ip, password):
        """Get serial number (requires auth). Returns string or 'UNKNOWN'."""

    @abstractmethod
    def get_model_noauth(self, ip):
        """Query model without authentication. Returns string or None."""

    def probe_unrestricted(self, ip):
        """Single no-auth probe returning model + serial + MAC + firmware +
        hardware in one dict. Brands that don't have an unauthenticated
        rich-info endpoint return what they can. AxisProtocol overrides with
        the basicdeviceinfo.cgi getAllUnrestrictedProperties call which works
        on factory AND password-locked cameras.
        Returns dict with keys: model, model_full, serial, mac, firmware,
        hardware, brand. Any/all may be None on failure."""
        out = {'model': None, 'model_full': None, 'serial': None, 'mac': None,
               'firmware': None, 'hardware': None, 'brand': None}
        try:
            out['model'] = self.get_model_noauth(ip)
        except Exception:
            pass
        return out

    def get_firmware(self, ip, password):
        """Get firmware version. Returns string or 'UNKNOWN'.
        Default implementation returns 'UNKNOWN' — subclasses should override."""
        return 'UNKNOWN'

    @abstractmethod
    def get_image(self, ip, username, password):
        """Get JPEG snapshot bytes. Returns bytes or None."""

    @abstractmethod
    def test_password(self, ip, username, password):
        """Test if credentials work. Returns True/False. May raise LockoutError for Hanwha."""

    @abstractmethod
    def change_password(self, ip, username, old_pwd, new_pwd):
        """Change password. Returns True/False."""

    @abstractmethod
    def set_dhcp(self, ip, password, enable=True):
        """Enable or disable DHCP. Returns True/False."""

    @abstractmethod
    def factory_reset(self, ip, password):
        """Factory reset camera. Returns True/False."""

    def add_user(self, ip, admin_password, username, user_password, role='Operator'):
        """Add an additional user account to the camera. Returns True/False.
        Default implementation returns False (not supported)."""
        return False

    @abstractmethod
    def get_programming_steps(self, cam, password, options=None):
        """Return ordered list of (description, callable) steps for programming a factory-default camera.
        Each callable returns True on success, False on failure."""

    def get_discovery_info(self, ip, timeout=2):
        """Try to identify this brand's camera at the given IP without auth.
        Returns a dict with camera info, or None if not this brand."""
        return None


# ============================================================================
# AXIS PROTOCOL
# ============================================================================
class AxisProtocol(CameraProtocol):
    # Axis is the cleanest of the three brands by a mile. VAPIX has been
    # backwards-compatible since like firmware 5.x (2013-ish) — the same
    # pwdgrp.cgi / param.cgi calls below still work on 11.x. Easy money.
    BRAND_NAME = 'Axis'
    BRAND_KEY = 'axis'
    DEFAULT_USER = 'root'
    DEFAULT_PASSWORD = ''  # factory cameras are unauthenticated until you set the root pwd
    FACTORY_IP = '192.168.0.90'
    # OUIs cover the bulk of what shows up on jobs. The b8:a4:4f range is the
    # newer ARTPEC chips (M30/M32 series and up); 00:40:8c is older P-series.
    MAC_OUIS = [b'\x00\x40\x8c', b'\xac\xcc\x8e', b'\xb8\xa4\x4f']

    def create_initial_user(self, ip, password, existing_pwd=None):
        # FW 11+: factory cams accept pwdgrp.cgi with NO auth — the first call
        #         creates root and locks the camera down.
        # FW 10.x and earlier: pwdgrp.cgi ALWAYS requires auth, even on a
        #         factory camera. The camera creates root from the auth header
        #         on the very first request. So we try open first, and on 401
        #         retry with HTTP Digest using root:<the password we're setting>.
        # v4.5.1: 3rd tier — if we still 401 and the operator gave us
        #         existing_pwd, the camera has root with that pwd; use action=
        #         update to change it to the new pwd.
        self._last_create_user_error = None
        params = {"action": "add", "user": "root", "pwd": password,
                  "grp": "root", "sgrp": "admin:operator:viewer:ptz"}
        url = f"http://{ip}/axis-cgi/pwdgrp.cgi"
        try:
            r = requests.get(url, params=params, timeout=TIMEOUT)
            if r.status_code == 401:
                # Older firmware: retry authed with the password we're setting.
                # The auth header is what creates the user on these cams.
                r = requests.get(url, params=params,
                                 auth=HTTPDigestAuth("root", password),
                                 timeout=TIMEOUT)
            if r.status_code == 401 and existing_pwd:
                # 3rd tier — root already exists with existing_pwd; switch the
                # call to action=update and re-aim with old creds. Net effect:
                # change root's password to the new one, no factory reset.
                upd = {"action": "update", "user": "root", "pwd": password}
                r = requests.get(url, params=upd,
                                 auth=HTTPDigestAuth("root", existing_pwd),
                                 timeout=TIMEOUT)
                if r.status_code == 200:
                    body_text = (r.text or '').strip().lower()
                    if not (body_text.startswith('error') or 'error:' in body_text[:60]):
                        # password updated. Skip ONVIF-CreateUsers below — root
                        # already exists in ONVIF too, just trust new pwd.
                        return True
            if r.status_code != 200:
                body = (r.text or '')[:300].replace('\n', ' | ').replace('\r', '')
                self._last_create_user_error = (
                    f"VAPIX pwdgrp.cgi → HTTP {r.status_code} "
                    f"(content-type: {r.headers.get('Content-Type', '?')}) "
                    f"body[:300]: {body!r}")
                return False
            # Some Axis firmwares return 200 with an `Error:` body instead of
            # a non-2xx code. Detect and surface.
            body_text = (r.text or '').strip()
            low = body_text.lower()
            if low.startswith('error') or 'error:' in low[:60]:
                self._last_create_user_error = (
                    f"VAPIX pwdgrp.cgi → HTTP 200 but body indicates failure: "
                    f"{body_text[:300]!r}")
                return False
        except Exception as e:
            self._last_create_user_error = f"VAPIX pwdgrp.cgi raised {type(e).__name__}: {e}"
            return False

        # The ONVIF user is a SEPARATE database from the VAPIX user. Same name,
        # same password, different table inside the camera. If you only create
        # the VAPIX one, ONVIF clients (Milestone, Genetec, exacqVision) can't
        # log in even though the web UI works fine. Found that out the hard way
        # on a Chase job in 2014. Now I always create both up-front.
        # 2026-05-02 v4.3 #10: this ONVIF "root" user is REQUIRED for set_network
        # SOAP. After programming, the wizard calls delete_onvif_user(static_ip)
        # to remove it (unless the operator opted to keep it). Net effect:
        # camera ends with VAPIX root only, no leftover ONVIF account.
        # v4.6.0b5 — proper logging + settling delay + retry. Was: bare except
        # silently swallowed every error, leaving FW 10.x cameras with no
        # ONVIF user (live verified: GetUsers returned empty body on a
        # toolkit-programmed FW 10.12.240). VMS clients (Milestone, Genetec)
        # using ONVIF auth would then fail to connect. Live test with the
        # same SOAP payload + 45s timeout against the same camera, but a few
        # minutes after programming, completed in 106ms. Conclusion: the
        # ONVIF auth state on the camera hadn't propagated the just-created
        # VAPIX root password by the time CreateUsers fired immediately
        # after pwdgrp.cgi action=add. Fix: small settling delay + retry on
        # auth-related failures, with proper diagnostic logging instead of
        # silent swallow.
        cb = getattr(self, 'log_callback', None)
        def _diag(msg):
            if callable(cb):
                try: cb(f"      [create_initial_user] {msg}")
                except Exception: pass
        # Settle: give the ONVIF service a beat to pick up the new VAPIX
        # auth state. Empirical: 2s avoids the 401 race on FW 10.x.
        try:
            time.sleep(2)
        except Exception:
            pass
        soap = (f'<?xml version="1.0"?>'
                f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                f'<CreateUsers xmlns="http://www.onvif.org/ver10/device/wsdl" '
                f'xmlns:tt="http://www.onvif.org/ver10/schema">'
                f'<User><tt:Username>root</tt:Username>'
                f'<tt:Password>{password}</tt:Password>'
                f'<tt:UserLevel>Administrator</tt:UserLevel>'
                f'</User></CreateUsers></Body></Envelope>')
        for attempt in range(3):
            try:
                r = requests.post(f"http://{ip}/vapix/services", data=soap,
                    headers={"Content-Type": "application/soap+xml"},
                    auth=HTTPDigestAuth("root", password), timeout=15)
                # Success body: <CreateUsersResponse/> (empty self-closing).
                # Already-exists: SOAP fault with 'UsernameClash'/'username already exists'.
                body = (r.text or '')
                if r.status_code in (200, 204):
                    if 'CreateUsersResponse' in body and 'Fault' not in body:
                        _diag(f"ONVIF CreateUsers root → success (attempt {attempt+1})")
                        return True
                    if 'UsernameClash' in body or 'already exist' in body.lower():
                        _diag(f"ONVIF CreateUsers root → already exists (attempt {attempt+1}) — fine")
                        return True
                    # 200 with unexpected body — log it and treat as success
                    # since the user might have been created anyway
                    _diag(f"ONVIF CreateUsers root → status=200 unexpected body[:200]={body[:200]!r}")
                    return True
                if r.status_code == 401 and attempt < 2:
                    _diag(f"ONVIF CreateUsers root → 401 on attempt {attempt+1}, retrying in 3s (auth state may still be propagating)")
                    try:
                        time.sleep(3)
                    except Exception:
                        pass
                    continue
                _diag(f"ONVIF CreateUsers root → status={r.status_code} body[:200]={body[:200]!r}")
                # Non-fatal: VAPIX user already created above, programming proceeds.
                # ONVIF clients won't auth until this is rerun or the user is
                # added some other way.
                return True
            except (requests.exceptions.ReadTimeout,
                    requests.exceptions.ConnectionError) as e:
                if attempt < 2:
                    _diag(f"ONVIF CreateUsers root → {type(e).__name__} on attempt {attempt+1}, retrying in 3s")
                    try:
                        time.sleep(3)
                    except Exception:
                        pass
                    continue
                _diag(f"ONVIF CreateUsers root → exhausted retries: {type(e).__name__}: {e}")
                return True  # don't fail the whole step
            except Exception as e:
                _diag(f"ONVIF CreateUsers root → unexpected: {type(e).__name__}: {e}")
                return True  # don't fail the whole step
        return True

    def add_onvif_user(self, ip, password, new_username, new_password, level='Operator'):
        """v4.3 #10b — create a NAMED ONVIF user (e.g. for VMS service account)
        AFTER programming completes. Used in the rename pattern: the wizard
        deletes the transient ONVIF root, then calls this to create the
        operator-specified named user. Auths via VAPIX root (same admin creds
        the rest of the wizard uses). level: 'Administrator' / 'Operator' /
        'User'. Returns True on success."""
        try:
            soap = (f'<?xml version="1.0"?>'
                    f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                    f'<CreateUsers xmlns="http://www.onvif.org/ver10/device/wsdl" '
                    f'xmlns:tt="http://www.onvif.org/ver10/schema">'
                    f'<User><tt:Username>{new_username}</tt:Username>'
                    f'<tt:Password>{new_password}</tt:Password>'
                    f'<tt:UserLevel>{level}</tt:UserLevel>'
                    f'</User></CreateUsers></Body></Envelope>')
            r = requests.post(f"http://{ip}/vapix/services", data=soap,
                headers={"Content-Type": "application/soap+xml"},
                auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            return r.status_code in (200, 204)
        except Exception:
            return False

    def verify_camera_state(self, ip, password):
        """v4.3 #12 — Confirm Programming. Audit one camera at one IP, return
        a dict of read-only checks. Caller compares against the expected
        camera entry to decide pass/fail.
        Checks:
          - reachable      : probe_unrestricted got something back
          - mac/model/firmware : from no-auth probe (Axis serial == MAC)
          - auth_ok        : root+password gets 200 from param.cgi (Network)
          - dhcp_off       : Network.BootProto != 'dhcp'
          - actual_ip / actual_gateway / actual_subnet / actual_hostname :
                             what the camera says its config is, for diff
                             against expected entry
        Returns a dict with all fields; missing/unread fields are None/False.
        2026-05-03 fix: substring matching on Network.BootProto/HostName/etc
        — Axis returns lines prefixed `root.` (e.g. `root.Network.BootProto=
        dhcp`), the previous strict startswith check missed every one of
        them and dhcp_off always came back None."""
        out = {
            'reachable': False, 'mac': None, 'model': None, 'firmware': None,
            'auth_ok': False, 'dhcp_off': None,
            'actual_ip': None, 'actual_gateway': None, 'actual_subnet': None,
            'actual_hostname': None,
        }
        probe = self.probe_unrestricted(ip)
        if probe.get('mac') or probe.get('model'):
            out['reachable'] = True
            out['mac'] = probe.get('mac')
            out['model'] = probe.get('model')
            out['firmware'] = probe.get('firmware')
        if not out['reachable']:
            return out
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "list", "group": "Network"},
                auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            if r.status_code == 200:
                out['auth_ok'] = True
                for line in r.text.split('\n'):
                    line = line.strip()
                    if not line or '=' not in line:
                        continue
                    val = line.split('=', 1)[1].strip()
                    # Substring matches — Axis prefixes lines with `root.`
                    # so startswith() was missing them. Use eth0 variant
                    # preferentially when both exist on a multi-iface cam.
                    if 'Network.eth0.IPAddress=' in line:
                        out['actual_ip'] = val
                    elif 'Network.IPAddress=' in line and not out['actual_ip']:
                        out['actual_ip'] = val
                    elif 'Network.eth0.DefaultRouter=' in line:
                        out['actual_gateway'] = val
                    elif 'Network.Routing.DefaultRouter=' in line and not out['actual_gateway']:
                        out['actual_gateway'] = val
                    elif 'Network.eth0.SubnetMask=' in line:
                        out['actual_subnet'] = val
                    elif 'Network.SubnetMask=' in line and not out['actual_subnet']:
                        out['actual_subnet'] = val
                    elif 'Network.BootProto=' in line:
                        out['dhcp_off'] = (val.lower() != 'dhcp')
                    elif 'Network.HostName=' in line or 'Network.eth0.HostName=' in line:
                        out['actual_hostname'] = val
        except Exception:
            pass
        return out

    def delete_onvif_user(self, ip, password, username='root'):
        """v4.3 #10 — security cleanup after programming completes. The ONVIF
        user that create_initial_user added is a transient TOOL needed for
        set_network's ONVIF SOAP call; once set_network is done it's just a
        leftover account. Delete via ONVIF DeleteUsers SOAP.

        v4.6.0b4: pre-flight GetUsers first. On FW 10.x the CreateUsers call
        in create_initial_user fails silently (bare except) because the
        ONVIF service is finicky there — so the camera has no ONVIF user in
        the first place, and the previous "delete failed → leftover account"
        warning was a false alarm (there was nothing to leave behind). Now
        we check the user table first and only attempt the delete if the
        target user actually exists. Returns:
          True  -> no user present (nothing to delete) OR delete succeeded
          False -> user exists and delete genuinely failed
        Non-fatal at the wizard level either way."""
        # Pre-flight: does the user actually exist?
        get_soap = ('<?xml version="1.0"?>'
                    '<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                    '<GetUsers xmlns="http://www.onvif.org/ver10/device/wsdl"/>'
                    '</Body></Envelope>')
        try:
            r_get = requests.post(f"http://{ip}/vapix/services", data=get_soap,
                headers={"Content-Type": "application/soap+xml"},
                auth=HTTPDigestAuth("root", password), timeout=10)
            if r_get.status_code == 200:
                body = r_get.text or ''
                # User present iff the response contains a <tt:Username>NAME</tt:Username>
                # for our target. An empty <GetUsersResponse/> means no ONVIF users.
                if f'<tt:Username>{username}</tt:Username>' not in body:
                    cb = getattr(self, 'log_callback', None)
                    if callable(cb):
                        try:
                            cb(f"      [delete_onvif_user] no ONVIF '{username}' present — nothing to delete (CreateUsers likely silently failed during programming, common on FW 10.x).")
                        except Exception:
                            pass
                    return True
        except Exception:
            # GetUsers itself failed; fall through to attempting the delete.
            # Better to try than skip and report a false-positive "kept user".
            pass

        # User does exist (or GetUsers itself failed) — attempt the delete.
        # v4.6.0b6 — settling delay before the SOAP write, same fix pattern
        # that made CreateUsers stop silently failing in b5. The camera just
        # swapped IPs in set_network; ONVIF auth state propagation lags the
        # IP change, so an immediate DeleteUsers hits 401 retries that each
        # eat the 30s timeout (~80s sit on '⚠ ONVIF user delete failed' that
        # Brian flagged in the b5 test run).
        try:
            time.sleep(2)
        except Exception:
            pass
        cb = getattr(self, 'log_callback', None)
        def _diag(msg):
            if callable(cb):
                try: cb(f"      [delete_onvif_user] {msg}")
                except Exception: pass
        del_soap = (f'<?xml version="1.0"?>'
                    f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                    f'<DeleteUsers xmlns="http://www.onvif.org/ver10/device/wsdl">'
                    f'<Username>{username}</Username>'
                    f'</DeleteUsers></Body></Envelope>')
        for attempt in range(3):
            try:
                r = requests.post(f"http://{ip}/vapix/services", data=del_soap,
                    headers={"Content-Type": "application/soap+xml"},
                    auth=HTTPDigestAuth("root", password), timeout=30)
                if r.status_code in (200, 204):
                    _diag(f"DeleteUsers '{username}' → success (attempt {attempt+1})")
                    return True
                # 4xx with "user not found" SOAP fault = already deleted; treat as ok
                if 'NoSuchUser' in r.text or 'not found' in r.text.lower():
                    _diag(f"DeleteUsers '{username}' → already absent (attempt {attempt+1})")
                    return True
                # Transient 401 / 500 / 503 — retry with auth-propagation back-off
                if r.status_code in (401, 500, 503) and attempt < 2:
                    _diag(f"DeleteUsers '{username}' → {r.status_code} (attempt {attempt+1}), retrying in 3s")
                    time.sleep(3)
                    continue
                _diag(f"DeleteUsers '{username}' → status={r.status_code} body[:200]={(r.text or '')[:200]!r}")
                return False
            except (requests.exceptions.ReadTimeout,
                    requests.exceptions.ConnectionError) as e:
                if attempt < 2:
                    _diag(f"DeleteUsers '{username}' → {type(e).__name__} (attempt {attempt+1}), retrying in 3s")
                    time.sleep(3)
                    continue
                _diag(f"DeleteUsers '{username}' → exhausted retries: {type(e).__name__}: {e}")
                return False
            except Exception as e:
                _diag(f"DeleteUsers '{username}' → unexpected: {type(e).__name__}: {e}")
                return False
        return False

    def _probe_firmware_quick(self, ip, timeout=2):
        """Cheap no-auth firmware probe via basicdeviceinfo.cgi. Returns the
        Version string (e.g. '10.12.240' or '12.10.68') or '' on failure.
        Used by set_network when the caller didn't supply firmware so we can
        choose the right path-ordering without an extra DHCP-roundtrip's worth
        of latency.

        Axis OS 10.x and 11.x both respond no-auth to this endpoint with the
        unrestricted properties; OS 12 also responds. ~50ms on a healthy LAN."""
        try:
            r = requests.post(
                f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                timeout=timeout)
            if r.status_code == 200:
                data = r.json()
                return ((data.get('data') or {}).get('propertyList') or {}).get('Version', '') or ''
        except Exception:
            pass
        return ''

    def set_network(self, ip, password, new_ip, subnet, gateway, firmware=None):
        # Two paths: ONVIF SOAP and VAPIX param.cgi. Which goes first depends
        # on firmware (v4.6.0 — the big perf win):
        #
        # FW 12.0+ : ONVIF SOAP is FAST (~1s commit). It's atomic — gateway/
        #   IP/DHCP flip together so the camera can't end up half-configured
        #   if the connection drops mid-write. Original design choice.
        # FW < 12  : ONVIF SetNetworkDefaultGateway takes 60-90 seconds to
        #   commit on FW 10.12.x (camera ACKs the request, holds the TCP
        #   connection open, eventually responds 200/500 a minute later).
        #   The toolkit's 15s read timeout × 3 retries fires before the
        #   camera finishes, and the retries stack up behind the in-flight
        #   write (each one takes a full 60s to drain). Browser/web-UI is
        #   fast on the same camera because the web UI uses VAPIX
        #   /axis-cgi/network_settings.cgi, NOT ONVIF SOAP — different
        #   handler, different commit pipeline, ~5s end-to-end.
        #   So on FW < 12 we skip ONVIF entirely and use VAPIX first.
        #   Trade-off: VAPIX is 4 separate param.cgi calls (DHCP=no, gateway,
        #   subnet, IP) — if the link drops between calls the camera ends
        #   up in a partial state. On FW 10.x that's a fair price for going
        #   from ~90s to ~5s per camera.
        auth = HTTPDigestAuth("root", password)
        cidr = sum(bin(int(x)).count('1') for x in subnet.split('.')) if subnet else 24

        # Resolve firmware version. If caller passed it (wizard already knows
        # it from probe_unrestricted), use that. Otherwise probe quickly via
        # the no-auth basicdeviceinfo endpoint so we don't blow away the
        # speed advantage we're trying to gain.
        prefer_vapix = False
        fw_resolved = ''  # what we actually decided based on (caller's value or our probe)
        try:
            fw_resolved = firmware or self._probe_firmware_quick(ip)
            if fw_resolved:
                # Match a leading major.minor — anything < 12 prefers VAPIX
                m = re.match(r'^(\d+)', str(fw_resolved))
                if m and int(m.group(1)) < 12:
                    prefer_vapix = True
        except Exception:
            prefer_vapix = False  # safe default: try ONVIF first (current behavior)

        # v4.4.8-beta6 — diagnostic capture. Each leg appends one line; on
        # overall failure the wizard logger gets the full breakdown so we can
        # see which path/status caused the failure without re-running with a
        # packet sniffer.
        def _diag(msg):
            try:
                cb = getattr(self, 'log_callback', None)
                if callable(cb):
                    cb(f"      [set_network] {msg}")
            except Exception:
                pass

        _diag(f"target ip={new_ip}/{cidr} gw={gateway} via current_ip={ip} as user=root")

        # v4.6.0b7 — settling delay DROPPED. The 5s blind sleep used to be
        # needed because FW 10.12.240 returned 503 with empty body for ~5s
        # after fresh user creation, and the toolkit had no retry handling.
        # b6 added 503-busy retry on the VAPIX atomic update + on _retry()
        # for ONVIF SOAP, so a first-attempt 503 is now handled gracefully.
        # The 5s blind sleep was duplicate insurance — drop it, let the retry
        # logic do the work. Save: ~5s per camera. (Cancel still responsive
        # because the retry sleeps are cancellable.)

        # v4.5.1-beta2 — retry helper. Transient 503 / ReadTimeout /
        # ConnectionError on the network-config endpoints means the camera
        # is busy, not broken. Three attempts with 4s back-off. Returns the
        # last response object (or None on total exception). Distinct from
        # the raw try-blocks below because each leg needs its own diag log.
        # v4.5.3: cancellable — checks cancel_flag before each attempt and
        # during the back-off sleep, so Cancel takes effect within ~100ms
        # instead of waiting for the full 15s ReadTimeout + 4s retry sleep
        # to play out (worst case was previously 53s of "sticking around"
        # after a click; now it's bounded by the ONE in-flight request).
        proto_self = self
        def _retry(method, url, *, attempts=3, delay=4, **kwargs):
            last_exc = None
            last_resp = None
            for i in range(attempts):
                # Don't fire another request if the user has asked to stop.
                if proto_self._is_cancelled():
                    _diag(f"  cancelled before attempt {i+1}/{attempts}")
                    raise ProtocolCancelled('cancelled before retry attempt')
                try:
                    r = method(url, **kwargs)
                    last_resp = r
                    # 503 + empty body = camera busy. Retry.
                    if r.status_code == 503 and not (r.text or '').strip():
                        if i + 1 < attempts:
                            _diag(f"  503-busy on attempt {i+1}/{attempts}; retrying in {delay}s")
                            try:
                                proto_self._cancellable_sleep(delay)
                            except ProtocolCancelled:
                                _diag(f"  cancelled during 503-busy back-off (attempt {i+1})")
                                raise
                            continue
                    return r
                except (requests.exceptions.ReadTimeout,
                        requests.exceptions.ConnectionError) as e:
                    last_exc = e
                    if i + 1 < attempts:
                        _diag(f"  {type(e).__name__} on attempt {i+1}/{attempts}; retrying in {delay}s")
                        try:
                            proto_self._cancellable_sleep(delay)
                        except ProtocolCancelled:
                            _diag(f"  cancelled during {type(e).__name__} back-off (attempt {i+1})")
                            raise
                        continue
                    raise
            if last_resp is not None:
                return last_resp
            if last_exc:
                raise last_exc
            return None

        # --- ONVIF SOAP path (extracted into closure for v4.6 path-ordering) ---
        def _try_onvif():
            onvif_ok = False
            # Gateway has to go in its own SOAP call. Tried merging it into the
            # SetNetworkInterfaces envelope once — Axis silently ignored it. This
            # is the supported pattern in the ONVIF Network Configuration spec.
            gw_soap = (f'<?xml version="1.0"?>'
                       f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                       f'<SetNetworkDefaultGateway xmlns="http://www.onvif.org/ver10/device/wsdl">'
                       f'<IPv4Address>{gateway}</IPv4Address>'
                       f'</SetNetworkDefaultGateway></Body></Envelope>')
            try:
                r_gw = _retry(requests.post,
                    f"http://{ip}/vapix/services", data=gw_soap,
                    headers={"Content-Type": "application/soap+xml"},
                    auth=auth, timeout=15)
                snippet = (r_gw.text or '')[:240].replace('\n', ' ').replace('\r', '')
                _diag(f"ONVIF SetNetworkDefaultGateway → status={r_gw.status_code} body[:240]={snippet}")
            except ProtocolCancelled:
                raise
            except Exception as e:
                _diag(f"ONVIF SetNetworkDefaultGateway → exception: {type(e).__name__}: {e}")

            ip_soap = (f'<?xml version="1.0"?>'
                       f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope" '
                       f'xmlns:tds="http://www.onvif.org/ver10/device/wsdl" '
                       f'xmlns:tt="http://www.onvif.org/ver10/schema"><Header/><Body>'
                       f'<tds:SetNetworkInterfaces>'
                       f'<tds:InterfaceToken>eth0</tds:InterfaceToken>'
                       f'<tds:NetworkInterface><tt:Enabled>true</tt:Enabled>'
                       f'<tt:IPv4><tt:Enabled>true</tt:Enabled>'
                       f'<tt:Manual><tt:Address>{new_ip}</tt:Address>'
                       f'<tt:PrefixLength>{cidr}</tt:PrefixLength></tt:Manual>'
                       f'<tt:DHCP>false</tt:DHCP></tt:IPv4></tds:NetworkInterface>'
                       f'</tds:SetNetworkInterfaces></Body></Envelope>')
            try:
                r = _retry(requests.post,
                    f"http://{ip}/vapix/services", data=ip_soap,
                    headers={"Content-Type": "application/soap+xml"},
                    auth=auth, timeout=15)
                snippet = (r.text or '')[:240].replace('\n', ' ').replace('\r', '')
                has_fault = 'Fault' in (r.text or '')
                _diag(f"ONVIF SetNetworkInterfaces → status={r.status_code} fault_in_body={has_fault} body[:240]={snippet}")
                if r.status_code == 200 and not has_fault:
                    onvif_ok = True
            except ProtocolCancelled:
                raise
            except Exception as e:
                _diag(f"ONVIF SetNetworkInterfaces → exception: {type(e).__name__}: {e}")
            return onvif_ok

        # --- VAPIX param.cgi path (extracted into closure for v4.6 path-ordering) ---
        # Order matters here. If you set IP first then DHCP, the camera goes
        # offline mid-config and you can't finish. DHCP off first, gateway,
        # subnet, IP last — that order has been bulletproof since at least
        # the M-series firmware in 2012.
        # v4.6.0b2 — DHCP-off param fix. The previous `root.Network.IPv4.DHCP=no`
        # only exists on FW 11+; on FW 10.x the camera returns
        # `# Error: Error setting 'root.Network.IPv4.DHCP' to 'no'!` with HTTP
        # 200 (param.cgi error-via-200-with-error-body pattern) and the toolkit
        # missed it. Result: static IP got set but BootProto stayed `dhcp`,
        # leaving the camera in a half-configured state — confirmed live on
        # 192.168.0.100 by reading params after a v4.6.0b1 program. The right
        # param on FW 10.x is `root.Network.BootProto=none` (verified: returns
        # plain `OK` and BootProto value flips to `none` immediately). It also
        # works on FW 11+, so use it unconditionally on the VAPIX path.
        def _vapix_ok(resp_text):
            """param.cgi returns HTTP 200 even on errors. Real success bodies
            are short (`OK`, `OK\\r\\n`, or echoed value). Real failure bodies
            start with `# Error:`. Treat any `# Error:` prefix as failure."""
            t = (resp_text or '').strip()
            return not t.startswith('# Error:')

        def _try_vapix():
            # v4.6.0b3 — atomic single-call update. Previous b2 sent 4 separate
            # param.cgi calls (BootProto=none, then gateway, subnet, IP). On a
            # camera holding a bundled-DHCP lease, the BootProto=none arrived
            # FIRST, the camera immediately released the lease before the
            # static-IP write could land, and fell back to factory IP 192.168.
            # 0.90 — leaving the toolkit still talking to the now-dead lease IP
            # and never reaching step 9. Confirmed in 4.6nevercompleted.pcap:
            # camera at .50 → BootProto=none + DefaultRouter sent → camera ARPs
            # for gateway from .90 ten seconds later.
            #
            # Fix: pack all 4 params into a single GET. param.cgi supports
            # multiple ?root.X=Y query pairs and applies them atomically. The
            # camera switches to the new static IP on the same write, so the
            # connection drops mid-response (handled below as success). No
            # window where DHCP is off and static isn't set yet.
            # v4.6.0b6 — 503-busy retry. Brian's 4.6b1slow log showed the
            # camera returning HTTP 503 with empty body on the first atomic
            # update (Axis "service busy, retry me" pattern). Without retry
            # the path falls through to ONVIF SOAP fallback, which is fast
            # by accident but skips the perf win on FW 10.x. One 4s back-off
            # retry catches the 503-busy case cleanly.
            r = None
            for vapix_attempt in range(3):
                try:
                    r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                        params={
                            "action": "update",
                            "root.Network.BootProto": "none",
                            "root.Network.IPAddress": new_ip,
                            "root.Network.SubnetMask": subnet,
                            "root.Network.DefaultRouter": gateway,
                        },
                        auth=auth, timeout=10)
                except (requests.exceptions.ConnectionError,
                        requests.exceptions.ReadTimeout):
                    # Camera swapped IPs mid-response — the standard success
                    # signal. Bubble out and let the outer handler treat it
                    # as success.
                    raise
                if r.status_code == 503 and not (r.text or '').strip():
                    if vapix_attempt < 2:
                        # v4.6.0b7 — back-off tightened from 4s to 2s. Camera
                        # busy-window after user-create is typically <2s on
                        # FW 10.x; 4s was overkill. Save ~4s on the common
                        # case of 1-2 busy retries before success.
                        _diag(f"VAPIX atomic update → 503-busy (attempt {vapix_attempt+1}/3), retrying in 2s")
                        try:
                            proto_self._cancellable_sleep(2)
                        except ProtocolCancelled:
                            raise
                        continue
                break
            try:
                body = (r.text or '')[:240]
                _diag(f"VAPIX atomic update (BootProto=none, IP={new_ip}, mask={subnet}, gw={gateway}) → status={r.status_code} body[:240]={body!r}")
                ok = r.status_code == 200 and _vapix_ok(r.text)
                _diag(f"VAPIX path → {'SUCCESS' if ok else 'FAILED (status not 200 or # Error body)'}")
                return ok
            except ProtocolCancelled:
                raise
            except requests.exceptions.ConnectionError:
                # Camera switched to the new IP mid-response and dropped the
                # TCP connection — kernel swapped interfaces before ack. This
                # is the EXPECTED success signal for an atomic IP-change call.
                _diag("VAPIX atomic update → ConnectionError on response — treating as SUCCESS (camera swapped to new IP mid-response)")
                return True
            except requests.exceptions.ReadTimeout:
                # Same idea — camera processed the update, switched IPs, and
                # the response never came back because we can't reach the old
                # IP anymore. Treat as success; verification step confirms.
                _diag("VAPIX atomic update → ReadTimeout on response — treating as SUCCESS (camera swapped to new IP mid-response)")
                return True
            except Exception as e:
                _diag(f"VAPIX path → exception: {type(e).__name__}: {e}")
                return False

        # --- v4.6.0 — orchestrate based on firmware version ---
        # FW < 12 (e.g. 10.12.x): VAPIX is ~5s, ONVIF SOAP is ~90s on the
        # SetNetworkDefaultGateway call. Browser/web-UI uses VAPIX exclusively
        # and that's why opening the camera in a browser is fast on the same
        # camera that takes 90s for the toolkit's ONVIF path.
        # FW >= 12: ONVIF is ~1s, atomic, safer if the link drops mid-write.
        # If the preferred path returns False (not raised), fall back to the
        # other path as a safety net.
        if prefer_vapix:
            _diag(f"firmware {fw_resolved or 'unknown'} prefers VAPIX path (FW < 12 ONVIF SOAP is slow)")
            if _try_vapix():
                _diag("VAPIX path SUCCESS")
                return True
            _diag("VAPIX path failed — falling back to ONVIF SOAP")
            if _try_onvif():
                _diag("ONVIF path SUCCESS (after VAPIX fallback)")
                return True
            return False
        else:
            if _try_onvif():
                _diag("ONVIF path SUCCESS")
                return True
            _diag("ONVIF path failed — falling back to VAPIX param.cgi")
            return _try_vapix()

    def set_hostname(self, ip, password, hostname):
        # 63-char DNS limit, anything not alphanum or dash gets sanitized to a dash.
        # Cameras themselves are more permissive than RFC 952 but switches and
        # NVRs aren't — Genetec in particular barfs on underscores in hostnames.
        clean = re.sub(r'[^a-zA-Z0-9-]', '-', hostname).strip('-')[:63]
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "update", "root.Network.HostName": clean},
                auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            # Also stamp the Bonjour name — most NVRs that auto-populate camera
            # inventories pull this for the friendly label, not HostName. AXIS
            # Camera Station and Milestone do, anyway.
            try:
                requests.get(f"http://{ip}/axis-cgi/param.cgi",
                    params={"action": "update", "root.Network.Bonjour.FriendlyName": clean},
                    auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            except:
                pass  # Bonjour is best-effort; some MFA-locked-down builds disable it
            return r.status_code == 200 and 'OK' in r.text
        except:
            return False

    def reboot(self, ip, password):
        # Note: cameras already reboot themselves after a network change, so this
        # is mostly for the "user clicked Reboot" path. Hitting it twice in a
        # row is harmless — Axis just queues the second request and ignores it.
        try:
            r = requests.get(f"http://{ip}/axis-cgi/restart.cgi",
                auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            return r.status_code == 200
        except:
            return False

    def set_dhcp(self, ip, password, enable=True):
        # Used for the "I need to reset this back to DHCP for staging" workflow.
        # Camera will renew immediately and probably end up at a different IP,
        # so the caller is responsible for re-discovery.
        val = 'yes' if enable else 'no'
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "update", "root.Network.IPv4.DHCP": val},
                auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            return r.status_code == 200 and 'OK' in r.text
        except:
            return False

    def get_serial(self, ip, password):
        # Three retries because freshly-booted cameras (especially after a
        # factory reset) sometimes 503 the first time you hit this. Web UI
        # is up but the param subsystem isn't ready. Sleep a sec and try again.
        for attempt in range(3):
            try:
                # param.cgi path — works on every Axis I've ever touched. If this
                # call fails it's almost always a wrong-password thing, not a
                # missing-feature thing.
                r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                    params={"action": "list", "group": "Properties.System.SerialNumber"},
                    auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
                if r.status_code == 200:
                    for line in r.text.split('\n'):
                        if 'SerialNumber=' in line:
                            return line.split('=')[1].strip()
            except:
                pass
            # Backup path: basicdeviceinfo.cgi — newer (5.50+) but cleaner JSON.
            # Some really old M-series only have param.cgi, which is why this
            # is the second choice not the first.
            try:
                r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                    json={"apiVersion": "1.0", "method": "getAllProperties"},
                    auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
                if r.status_code == 200:
                    data = r.json()
                    if 'data' in data and 'propertyList' in data['data']:
                        serial = data['data']['propertyList'].get('SerialNumber')
                        if serial:
                            return serial
            except:
                pass
            time.sleep(1)
        # Returning the literal string "UNKNOWN" not None so it survives a
        # CSV export without breaking the column. Caller flags these for
        # manual entry on the report.
        return "UNKNOWN"

    def get_model_noauth(self, ip):
        # Backward-compatible thin wrapper around probe_unrestricted — returns
        # just the ProdNbr string. New code should call probe_unrestricted
        # directly to get model + serial + MAC + firmware in one call.
        m = self.probe_unrestricted(ip).get('model')
        if m:
            return m
        # Fallback for pre-7.x firmware — basicdeviceinfo.cgi doesn't exist there
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "list", "group": "Brand.ProdNbr"},
                timeout=TIMEOUT)
            if r.status_code == 200:
                for line in r.text.split('\n'):
                    if 'ProdNbr=' in line:
                        return line.split('=')[1].strip()
        except:
            pass
        return None

    def probe_unrestricted(self, ip):
        """Single no-auth probe via basicdeviceinfo.cgi getAllUnrestrictedProperties.
        Works on factory AND password-locked cameras (the *Unrestricted* variant
        doesn't require auth even when root is set; plain getAllProperties returns
        401 on configured cams). Returns model + serial + MAC + firmware + hardware
        in one round trip. For Axis the SerialNumber IS the MAC (12-char hex).
        Used by the wizard's verify_model step so MAC and model are both captured
        together, eliminating the "expected model, got ?" path when ARP pin missed
        AND the legacy single-method getModel fell through."""
        out = {'model': None, 'model_full': None, 'serial': None, 'mac': None,
               'firmware': None, 'hardware': None, 'brand': None}
        try:
            r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                timeout=TIMEOUT)
            if r.status_code == 200:
                props = (r.json().get('data') or {}).get('propertyList') or {}
                out['model'] = (props.get('ProdNbr') or '').strip() or None
                out['model_full'] = (props.get('ProdFullName') or '').strip() or None
                out['serial'] = (props.get('SerialNumber') or '').strip() or None
                out['firmware'] = (props.get('Version') or '').strip() or None
                out['hardware'] = (props.get('HardwareID') or '').strip() or None
                out['brand'] = (props.get('Brand') or '').strip() or None
                if out['serial'] and len(out['serial']) == 12 and all(c in '0123456789ABCDEFabcdef' for c in out['serial']):
                    s = out['serial'].upper()
                    out['mac'] = ':'.join(s[i:i+2] for i in range(0, 12, 2))
        except Exception:
            pass
        return out

    def get_firmware(self, ip, password):
        # Three-tier fallback because firmware version is THE thing customers
        # ask about and the most-supported endpoint changed twice between
        # firmware 5.x, 6.x, and 9.x. Don't ask me why this is so hard. Below
        # in order of preference: no-auth JSON, auth JSON, auth param.cgi.

        # No-auth basicdeviceinfo via getAllUnrestrictedProperties — works on
        # factory AND configured cameras (the *Unrestricted* variant doesn't
        # require auth even when root is set; plain getAllProperties returns 401).
        try:
            r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                timeout=TIMEOUT)
            if r.status_code == 200:
                data = r.json()
                if 'data' in data and 'propertyList' in data['data']:
                    fw = data['data']['propertyList'].get('Version')
                    if fw:
                        return fw
        except:
            pass

        # Auth basicdeviceinfo — once root is set, no-auth gets 401. Same call,
        # different auth posture.
        if password:
            try:
                r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                    json={"apiVersion": "1.0", "method": "getAllProperties"},
                    auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
                if r.status_code == 200:
                    data = r.json()
                    if 'data' in data and 'propertyList' in data['data']:
                        fw = data['data']['propertyList'].get('Version')
                        if fw:
                            return fw
            except:
                pass

        # Last resort: param.cgi. Older M10/M11 cameras only have this.
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "list", "group": "Properties.Firmware.Version"},
                auth=HTTPDigestAuth("root", password) if password else None,
                timeout=TIMEOUT)
            if r.status_code == 200:
                for line in r.text.split('\n'):
                    if 'Version=' in line:
                        # split with maxsplit=1 because firmware strings can
                        # contain '=' (build metadata) — losing it would lie.
                        return line.split('=', 1)[1].strip()
        except:
            pass
        return 'UNKNOWN'

    def get_image(self, ip, username, password):
        # Pulls a single JPEG snapshot for the verification panel. Resolution
        # is whatever the camera's main stream is set to — we don't try to
        # downscale here, the GUI handles fitting. Bandwidth on this is
        # noticeable when you've got 30 of these running in parallel during
        # discovery; that's why TIMEOUT is short.
        # v5.3.0 — two tries: the first request to a camera right after this PC
        # gained an address on its subnet always missed (ARP took longer than
        # the connect timeout). A second try a moment later gets the picture.
        for attempt in range(2):
            try:
                r = requests.get(f"http://{ip}/axis-cgi/jpg/image.cgi",
                    auth=HTTPDigestAuth(username, password), timeout=TIMEOUT)
                if r.status_code == 200:
                    return r.content
                if r.status_code == 401:
                    break
            except Exception:
                pass
            time.sleep(1.5)
        return None

    def user_exists(self, ip, password, username):
        """v5.3.0 — True/False whether `username` is on the camera; None when the
        camera would not tell us (no auth, odd firmware). 'Done' for a camera means
        right IP + root login + every extra user present, so a re-run can skip it."""
        try:
            r = requests.get(f"http://{ip}/axis-cgi/pwdgrp.cgi", params={"action": "get"},
                             auth=HTTPDigestAuth("root", password), timeout=TIMEOUT)
            if r.status_code != 200:
                return None
            names = set()
            for line in r.text.splitlines():
                if '=' in line:
                    names.update(x.strip().strip('"') for x in line.split('=', 1)[1].split(','))
            return username in names
        except Exception:
            return None

    def test_password(self, ip, username, password):
        # Cheapest authenticated call I can think of — Brand group is tiny,
        # always present, and 200/Brand-in-text is a definitive yes/no.
        # Don't replace this with a get_serial test, that's like 4x slower.
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "list", "group": "Brand"},
                auth=HTTPDigestAuth(username, password), timeout=TIMEOUT)
            return r.status_code == 200 and 'Brand' in r.text
        except:
            return False

    def change_password(self, ip, username, old_pwd, new_pwd):
        # Note: changing root's password while logged in as root works. The
        # session doesn't get invalidated mid-call. (Bosch is NOT this nice.)
        try:
            return requests.get(f"http://{ip}/axis-cgi/pwdgrp.cgi",
                params={"action": "update", "user": username, "pwd": new_pwd},
                auth=HTTPDigestAuth(username, old_pwd), timeout=TIMEOUT).status_code == 200
        except:
            return False

    def add_user(self, ip, admin_password, username, user_password, role='Operator'):
        # sgrp is Axis-speak for "secondary groups". You stack the privileges
        # by colon-separating them. Operator implies viewer + ptz, Viewer is
        # view-only. Customer reqs almost always end up with Operator for the
        # NVR account and Viewer for VMS-of-last-resort.
        role_groups = {
            'Administrator': 'admin:operator:viewer:ptz',
            'Operator': 'operator:viewer:ptz',
            'Viewer': 'viewer',
        }
        sgrp = role_groups.get(role, 'operator:viewer:ptz')

        # v4.3 #10c — 'ONVIF-only Operator' role skips the VAPIX side entirely.
        # The user only exists in the ONVIF user database, so they can hit the
        # camera via ONVIF (Milestone/Genetec/exacqVision) but cannot log into
        # the web UI. Useful for VMS service accounts where you want zero
        # human-facing creds.
        onvif_only = (role == 'ONVIF-only Operator')

        if not onvif_only:
            # VAPIX user first (this is the auth gate), ONVIF after for VMS hookup.
            try:
                r = requests.get(f"http://{ip}/axis-cgi/pwdgrp.cgi",
                    params={"action": "add", "user": username, "pwd": user_password,
                            "grp": "users", "sgrp": sgrp},
                    auth=HTTPDigestAuth("root", admin_password), timeout=TIMEOUT)
                if r.status_code != 200:
                    return False
            except:
                return False

        # ONVIF level only has Administrator / Operator / User — Axis maps
        # Viewer to "User". 'ONVIF-only Operator' maps to 'Operator'. Same
        # caveat as create_initial_user about needing both records or VMS-side
        # login fails.
        if role in ('Administrator', 'Operator', 'ONVIF-only Operator'):
            onvif_level = 'Administrator' if role == 'Administrator' else 'Operator'
        else:
            onvif_level = 'User'
        try:
            soap = (f'<?xml version="1.0"?>'
                    f'<Envelope xmlns="http://www.w3.org/2003/05/soap-envelope"><Header/><Body>'
                    f'<CreateUsers xmlns="http://www.onvif.org/ver10/device/wsdl" '
                    f'xmlns:tt="http://www.onvif.org/ver10/schema">'
                    f'<User><tt:Username>{username}</tt:Username>'
                    f'<tt:Password>{user_password}</tt:Password>'
                    f'<tt:UserLevel>{onvif_level}</tt:UserLevel>'
                    f'</User></CreateUsers></Body></Envelope>')
            r = requests.post(f"http://{ip}/vapix/services", data=soap,
                headers={"Content-Type": "application/soap+xml"},
                auth=HTTPDigestAuth("root", admin_password), timeout=TIMEOUT)
            # For ONVIF-only role, ONVIF write must succeed (it's the ONLY user
            # creation). For dual-write roles, ONVIF is best-effort (VAPIX is
            # already gold-pathed).
            if onvif_only and r.status_code not in (200, 204):
                return False
        except:
            if onvif_only:
                return False  # ONVIF write failed AND it's our only user creation path
            pass  # dual-write: ONVIF best-effort
        return True

    def factory_reset(self, ip, password):
        # THREE different reset endpoints because Axis has changed their mind
        # twice. Walk them in newest-first order; older firmware just won't
        # know about the newer ones.
        #
        # Hard reset wipes EVERYTHING — IP, password, certs, the lot. There's
        # also a "soft" mode that preserves network config but in 17 years of
        # this I've never wanted that. If a camera needs resetting, I want it
        # blank.

        # firmwaremanagement.cgi — current API (firmware 9.x+).
        try:
            r = requests.post(f"http://{ip}/axis-cgi/firmwaremanagement.cgi",
                json={"apiVersion": "1.0", "method": "factoryDefault",
                      "params": {"mode": "hard"}},
                auth=HTTPDigestAuth("root", password), timeout=10)
            if r.status_code == 200:
                try:
                    data = r.json()
                    if 'error' not in data:
                        return True
                except:
                    # Some firmware doesn't actually return JSON despite the
                    # API contract saying it does. If body has no 'error'
                    # string, call it good.
                    if 'error' not in r.text.lower():
                        return True
        except requests.exceptions.Timeout:
            # Camera reset and dropped the TCP connection mid-response. That's
            # the success path for a destructive call like this.
            return True
        except:
            pass

        # Legacy hardfactorydefault.cgi — Axis 6.x and earlier.
        try:
            r = requests.get(f"http://{ip}/axis-cgi/hardfactorydefault.cgi",
                auth=HTTPDigestAuth("root", password), timeout=10)
            if r.status_code == 200:
                return True
        except requests.exceptions.Timeout:
            return True  # see above — connection drop = win
        except:
            pass

        # param.cgi route — really old (5.x). Last ditch.
        try:
            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                params={"action": "update", "System.HardFactoryDefault": "yes"},
                auth=HTTPDigestAuth("root", password), timeout=10)
            if r.status_code == 200:
                return True
        except requests.exceptions.Timeout:
            return True
        except:
            pass
        return False

    def get_programming_steps(self, cam, password, options=None):
        # Returns the sequenced list of (label, callable) tuples that the
        # programmer worker chews through. Order is mandatory: user FIRST,
        # because everything after needs auth; network SECOND, because the
        # IP change is the moment the camera "moves" off its factory
        # 192.168.0.90 (or DHCP) onto the project subnet.
        ip = cam.get('_program_ip', cam['ip'])  # factory/link-local IP we found it on
        static_ip = cam['ip']
        gateway = cam['gateway']
        subnet = cam['subnet']
        set_hostname = options.get('set_hostname', False) if options else False
        # v4.5.1: forward existing_root_pwd into create_initial_user so the
        # 3rd-tier change-password fallback can fire if open + new-pwd both 401.
        existing_root_pwd = options.get('existing_root_pwd') if options else None

        # v4.6.0 — pass firmware version into set_network so it can pick the
        # fast path without probing. Wizard learned the firmware in the
        # discovery phase and stored it on the cam dict.
        cam_firmware = cam.get('firmware', '')
        steps = [
            ("Creating system user + ONVIF user",
             lambda: self.create_initial_user(ip, password, existing_pwd=existing_root_pwd)),
            ("Setting gateway + IP + disabling DHCP",
             lambda: self.set_network(ip, password, static_ip, subnet, gateway, firmware=cam_firmware)),
        ]
        if set_hostname:
            # Hostname format I've used for a decade: <position>-<brand>-<serial>.
            # That sorts cleanly in any NVR camera list and makes the truck
            # paperwork match the hostname when somebody pulls a stream months
            # later trying to figure out which camera went down.
            cam_number = cam.get('number', '1')
            serial = cam.get('serial', 'unknown')
            hostname = f"{cam_number}-axis-{serial.lower()}"
            steps.append(("Setting hostname",
                lambda: self.set_hostname(static_ip, password, hostname)))
        return steps

    def get_discovery_info(self, ip, timeout=2):
        # Used by the network sweeper to figure out who's home at a given IP.
        # JSON path is the cleanest fingerprint. 401 means "Axis camera, but
        # configured" — that's still useful info (we know it's there, just
        # need a password to do anything else).
        try:
            r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                json={"apiVersion": "1.0", "method": "getAllProperties"},
                timeout=timeout)
            if r.status_code == 200:
                data = r.json()
                if 'data' in data and 'propertyList' in data['data']:
                    props = data['data']['propertyList']
                    return {
                        'ip': ip,
                        'model': props.get('ProdFullName', props.get('ProdShortName', '')),
                        'serial': props.get('SerialNumber', ''),
                        'brand': 'axis',
                    }
            elif r.status_code == 401:
                return {'ip': ip, 'model': '(Auth Required)', 'brand': 'axis'}
        except:
            pass
        # Last-ditch: tickle the snapshot endpoint. Even with no creds, factory
        # cameras serve image.cgi. A 401 here is gold — it means there IS an
        # Axis on the IP, just with auth on. (Used to use this as the primary
        # check before basicdeviceinfo existed.)
        try:
            r = requests.get(f"http://{ip}/axis-cgi/jpg/image.cgi", timeout=1)
            if r.status_code == 401:
                return {'ip': ip, 'model': '(Auth Required)', 'brand': 'axis'}
        except:
            pass
        return None


# ============================================================================
# BOSCH PROTOCOL
# ============================================================================
# RCP+ is Bosch's binary control protocol — it's older than the cameras most of
# us are still installing, predates ONVIF, and almost zero documentation exists
# online. Reverse-engineered from packet captures of the Configuration Manager
# tool (Bosch's own provisioning software). The good news: once you have the
# command numbers and type tags right, it's deterministic. The bad news: every
# value gets typed (P_STRING, T_DWORD, T_OCTET, F_FLAG) and the wrong type just
# returns "OK" with no actual write happening. Don't trust the ack — verify.
#
# Also: Bosch has THREE password levels (service=admin, user=ops, live=viewer)
# and the customer almost never knows that. They ask "what's the password" and
# you have to ask which one. So we just set all three to the same value.
class BoschProtocol(CameraProtocol):
    BRAND_NAME = 'Bosch'
    BRAND_KEY = 'bosch'
    DEFAULT_USER = 'service'
    DEFAULT_PASSWORD = 'service'    # Bosch ships with service/service. Yes really.
    FACTORY_IP = '192.168.0.1'      # which is also the gateway IP on most home
                                    # networks — fun for tech support calls
    MAC_OUIS = BOSCH_OUIS           # Robert Bosch GmbH blocks — see BOSCH_OUIS

    def _resolve_current_auth(self, ip, target_password, existing_pwd=None):
        """Work out which credential this camera answers to right now.

        Bosch's "current password" is not one fixed value. Legacy units ship
        service with a BLANK password; firmware 6.32+ ships passwordless and
        forces a password on first login; a camera we already programmed wants
        the project password; and a camera the operator knows the password for
        wants that. Assuming 'service'/'service' meant re-running the wizard on
        an already-programmed camera always failed at step 1.

        test_password is a cheap authed READ, so probing costs little and can't
        trip the lockout that write attempts can."""
        candidates = []
        for pwd in (existing_pwd, '', 'service', self.DEFAULT_PASSWORD, target_password):
            if pwd is not None and pwd not in candidates:
                candidates.append(pwd)
        for pwd in candidates:
            try:
                if self.test_password(ip, BOSCH_DEFAULT_USER, pwd):
                    return (BOSCH_DEFAULT_USER, pwd)
            except Exception:
                continue
        # Nothing authenticated. On a factory-fresh camera the password
        # registers are writable unauthenticated, so a blank credential is the
        # best remaining guess — better than refusing to try.
        return (BOSCH_DEFAULT_USER, existing_pwd if existing_pwd else '')

    def create_initial_user(self, ip, password, existing_pwd=None):
        # Change all three password tiers in one shot. Walking high->low so if
        # the service write fails (the only one that's REALLY bad), we bail
        # before partially-resetting the lower-priv ones. Return False only on
        # service failure — failing on user/live is annoying but not blocking.
        auth = self._resolve_current_auth(ip, password, existing_pwd)
        ok = True
        for num, name in [(3, 'service'), (2, 'user'), (1, 'live')]:
            if not BoschRCP.rcp_write(ip, RCP_CMD['password'], 'P_STRING',
                                       password, auth, num=num):
                if num == 3:
                    ok = False
        # Verify rather than trust the ack — a wrong-typed RCP write returns
        # OK without changing anything (see the note above this class).
        # v5.2.1 — and verify the RESULT, with a few seconds' grace, instead of
        # the write's reply: the camera applies a new password asynchronously.
        # 2026-09-28 a factory Bosch logged "✗ Setting password failed" on a
        # password that had in fact taken (the next writes authenticated with
        # it five seconds later).
        # A factory-fresh camera logs ANY password in, so "our password works"
        # proves nothing until the camera also REJECTS a wrong one.
        deadline = time.time() + 10
        while True:
            if (self.test_password(ip, BOSCH_DEFAULT_USER, password)
                    and not self.test_password(ip, BOSCH_DEFAULT_USER, password + '#wrong')):
                return True
            if time.time() >= deadline:
                return False
            time.sleep(1)

    def set_network(self, ip, password, new_ip, subnet, gateway):
        # Same ordering principle as Axis: do everything that DOESN'T move the
        # camera first, then yank the rug at the end. Gateway, subnet, DHCP off,
        # then IP last. RCP is connectionless on UDP so the IP change doesn't
        # tear down a TCP session — but the camera still drops off the L2 with
        # the old ARP, so callers should re-resolve.
        #
        # v5.2.1 — every value is written AND read back. The camera holds the
        # new values without applying them until a reboot (the reboot step
        # follows this one), so the read-back sees what we wrote. DHCP is a
        # T_OCTET on current firmware (factory value 3, off = 0); T_DWORD
        # errors. Proven 2026-09-28: write + read-back + F_FLAG reboot moved a
        # camera from DHCP 10.0.0.47 to static 10.206.195.3 in ~31 s.
        auth = (BOSCH_DEFAULT_USER, password)
        ok = True
        writes = []
        if gateway:
            writes.append(('gateway', 'P_STRING', gateway))
        if subnet:
            writes.append(('subnet', 'P_STRING', subnet))
        writes.append(('dhcp', 'T_OCTET', '0'))
        writes.append(('ip', 'P_STRING', new_ip))   # IP last — see above
        for key, typ, value in writes:
            if not BoschRCP.rcp_write(ip, RCP_CMD[key], typ, value, auth):
                ok = False
                continue
            readback = BoschRCP.rcp_read(ip, RCP_CMD[key], typ, auth=auth)
            if readback is None or str(readback) != str(value):
                ok = False
        return ok

    def set_hostname(self, ip, password, hostname):
        # Bosch calls hostname "unit name" because RCP predates DNS-everywhere
        # conventions. It DOES end up being the camera's announced hostname on
        # the network though, so set it the same way you would a real hostname.
        # v5.2.1 — P_UNICODE (P_STRING errors) + read-back.
        auth = (BOSCH_DEFAULT_USER, password)
        if not BoschRCP.rcp_write(ip, RCP_CMD['unit_name'], 'P_UNICODE', hostname, auth):
            return False
        return BoschRCP.rcp_read(ip, RCP_CMD['unit_name'], 'P_UNICODE', auth=auth) == hostname

    def reboot(self, ip, password):
        # Bosch took two firmware revs to settle on the right TYPE for the
        # reboot RCP command. F_FLAG was the original (5.x firmware), T_DWORD
        # is current. Try both. If neither sticks, fall back to the HTTP /reset
        # endpoint which always works. This thing was 4 hours of head-scratching.
        auth = (BOSCH_DEFAULT_USER, password)
        if BoschRCP.rcp_write(ip, RCP_CMD['reboot'], 'F_FLAG', '1', auth, timeout=10):
            return True
        if BoschRCP.rcp_write(ip, RCP_CMD['reboot'], 'T_DWORD', '1', auth, timeout=10):
            return True
        # HTTP fallback. Only treat a dropped connection as success if the
        # camera was actually reachable a moment ago — otherwise an offline or
        # unplugged camera "reboots" successfully and the wizard sails past a
        # step that never happened.
        was_reachable = self._http_alive(ip)
        try:
            r = requests.get(f'http://{ip}/reset', timeout=5,
                             auth=HTTPDigestAuth(BOSCH_DEFAULT_USER, password))
            if r.status_code == 200:
                return True
            if r.status_code == 401:
                return False
        except requests.exceptions.ConnectionError:
            # Camera dropped while booting — only good news if it was there.
            return was_reachable
        except:
            pass
        return False

    @staticmethod
    def _http_alive(ip, timeout=2):
        """True if anything answers HTTP here right now. Used to tell 'the
        camera rebooted and dropped the connection' apart from 'the camera was
        never reachable in the first place'."""
        try:
            requests.get(f'http://{ip}/', timeout=timeout)
            return True
        except Exception:
            return False

    def set_dhcp(self, ip, password, enable=True):
        # Same T_DWORD typing gotcha as set_network — do not pass strings here.
        auth = (BOSCH_DEFAULT_USER, password)
        payload = '1' if enable else '0'
        return BoschRCP.rcp_write(ip, RCP_CMD['dhcp'], 'T_OCTET', payload, auth) or False

    def get_serial(self, ip, password):
        # Bosch doesn't expose a serial number over RCP the way Axis does
        # (Properties.System.SerialNumber). Closest we get is the MAC, which
        # is also engraved on the box. We dehyphenate it and pretend that's
        # the serial — it's unique per camera and that's what matters for
        # the report. T_OCTET is byte-level, comes back as space-separated hex.
        mac = BoschRCP.rcp_read(ip, RCP_CMD['mac'], 'P_OCTET')
        if mac:
            parts = mac.split()
            if len(parts) >= 6:
                return ''.join(p.upper() for p in parts[:6])
        return 'UNKNOWN'

    def get_model_noauth(self, ip):
        # /config.js is a public endpoint Bosch ships with the web UI. No auth.
        # That's where Configuration Manager pulls the model string from too,
        # which is how I found it.
        info = BoschRCP.get_device_info(ip, timeout=2)
        if info and info.get('model'):
            return info['model']
        return None

    def get_firmware(self, ip, password):
        # Same /config.js path as above — model and firmware live in the same
        # blob. password is unused here on purpose (Bosch coughs it up to
        # everyone), kept in the signature to match the abstract interface.
        info = BoschRCP.get_device_info(ip, timeout=3)
        if info and info.get('firmware'):
            return info['firmware']
        return 'UNKNOWN'

    @staticmethod
    def _jpeg_mean(content):
        """Mean brightness 0-255 of a JPEG, or None if PIL can't read it."""
        if not HAS_PIL:
            return None
        try:
            from PIL import ImageStat
            return ImageStat.Stat(Image.open(BytesIO(content)).convert('L')).mean[0]
        except Exception:
            return None

    def get_image(self, ip, username, password, settle_s=25):
        """v5.3.4 — the wizard grabs the still ~2 s after the camera first
        answers HTTP following its reboot, and a Bosch encoder serves BLACK
        frames for a while after boot (2026-11-29: every CMH63 preview black,
        the same request a few minutes later gave a normal picture). Keep
        pulling until the frame isn't black, up to settle_s, then return the
        best frame we got."""
        deadline = time.time() + max(0, settle_s)
        best, best_mean = None, -1.0
        self.last_image_attempts = []
        while True:
            img = self._get_image_once(ip, username, password)
            if img:
                m = self._jpeg_mean(img)
                if m is None or m >= 12:
                    return img
                if m > best_mean:
                    best, best_mean = img, m
            if time.time() >= deadline:
                return best
            time.sleep(2)

    def _get_image_once(self, ip, username, password):
        # Two attempts: with auth, then without. Bosch snapshots are usually
        # auth-required but some firmware/SKU combos (notably the FLEXIDOME
        # IP starlight 7000 line at one point) shipped with snap.jpg open by
        # default. Try authed first, that's the right way; fall back so we
        # still get a thumbnail for the verification panel.
        #
        # JpegSize=M is "medium" — about 640x480 in most camera configs.
        # Bandwidth-friendly for the discovery wizard. Caller can re-pull L
        # if they want something better for the report.
        # v5.3.6 — every attempt is recorded in self.last_image_attempts (URL,
        # auth, HTTP code, bytes, brightness) and the wizard logs them: CMH63
        # cameras showed no image with not one line in the log about why.
        # HTTPS + Basic added: it is what a just-booted camera answered.
        # >1000 byte check — some cams return a 200 with a tiny stub image
        # ("no signal" placeholder) when the encoder isn't ready yet.
        attempts = [
            ('http', 'digest', lambda: requests.get(f'http://{ip}/snap.jpg?JpegSize=M',
                auth=HTTPDigestAuth(username, password), timeout=TIMEOUT)),
            ('https', 'basic', lambda: requests.get(f'https://{ip}/snap.jpg?JpegSize=M',
                auth=HTTPBasicAuth(username, password), timeout=TIMEOUT, verify=False)),
            ('http', 'none', lambda: requests.get(f'http://{ip}/snap.jpg?JpegSize=M', timeout=TIMEOUT)),
        ]
        log = getattr(self, 'last_image_attempts', None)
        if log is None:
            log = self.last_image_attempts = []
        for scheme, auth, call in attempts:
            try:
                r = call()
                n = len(r.content or b'')
                mean = self._jpeg_mean(r.content) if (r.status_code == 200 and n > 1000) else None
                log.append(f"{scheme}://{ip}/snap.jpg?JpegSize=M auth={auth} user={username!r} -> "
                           f"HTTP {r.status_code}, {n} bytes"
                           + (f", mean {mean:.0f}" if mean is not None else ''))
                if r.status_code == 200 and n > 1000:
                    return r.content
            except Exception as e:
                log.append(f"{scheme}://{ip}/snap.jpg?JpegSize=M auth={auth} -> {e.__class__.__name__}")
        return None

    def test_password(self, ip, username, password):
        # A READ is cheap and won't lock the account on a wrong pw. Don't use
        # anything that writes — Bosch's lockout logic is aggressive if you
        # fat-finger the service password too many times.
        # v5.2.1 — the old test read unit_name as P_STRING, which errors on
        # current firmware whatever the password, AND was sent anonymously
        # (see BoschRCP) — so it could never pass. The login level in the
        # reply is the real answer.
        return BoschRCP.auth_level(ip, (username, password)) > 0

    def change_password(self, ip, username, old_pwd, new_pwd):
        # Same three-tier walk as create_initial_user. Use auth = (service, old)
        # because the service-level account is the only one allowed to write
        # password fields. Doing this from a non-service login is a 401.
        auth = (BOSCH_DEFAULT_USER, old_pwd)
        ok = True
        for num, name in [(3, 'service'), (2, 'user'), (1, 'live')]:
            if not BoschRCP.rcp_write(ip, RCP_CMD['password'], 'P_STRING',
                                       new_pwd, auth, num=num):
                if num == 3:
                    ok = False
        return ok

    def is_factory_state(self, ip, existing_pwd=None):
        """v5.3.1 — a Bosch still asking for its first password IS factory
        state. Without this the wizard's 'factory default first' option
        'reset' a brand-new camera, waited for it to go offline (it never
        did), bailed the slot at 120 s and then waited forever (2026-11-29)."""
        try:
            return bool(BoschRCP.needs_initial_password(ip))
        except Exception:
            return False

    def factory_reset(self, ip, password):
        # Two paths. RCP factory_reset first — it's the documented one and
        # respects the 'preserve network' flag if the camera supports it
        # (firmware-dependent, FLEXIDOME 7000 series and up). HTTP /reset is
        # a sledgehammer that wipes everything; that's our fallback.
        # v5.2.1 — F_FLAG, not T_DWORD. The T_DWORD write errors (0x60), and
        # the /reset fallback below is a plain REBOOT on current firmware, so
        # this used to "succeed" without resetting anything (2026-09-28: same
        # password + unit name after, and the camera fell into a ~110 s reboot
        # cycle). F_FLAG 1 wiped it and it was back on DHCP in ~30 s.
        auth = (BOSCH_DEFAULT_USER, password)
        if BoschRCP.rcp_write(ip, RCP_CMD['factory_reset'], 'F_FLAG', '1', auth, timeout=10):
            return True
        # Same reachability guard as reboot(): claiming a camera was wiped when
        # it was simply unplugged is the worst false positive in the toolkit.
        was_reachable = self._http_alive(ip)
        try:
            r = requests.get(f'http://{ip}/reset', timeout=5,
                             auth=HTTPDigestAuth(BOSCH_DEFAULT_USER, password))
            # v5.3.1 — a factory-fresh camera answers EVERY page with its
            # set-password page (HTTP 200). That is not a reset, and it was
            # logged as "Reset issued" on a camera we could not even log into.
            if 'setpwd' in (r.url or '').lower() or 'setpwd' in (r.text or '').lower()[:4000]:
                return False
            if r.status_code == 200:
                return True
            if r.status_code == 401:
                return False
        except requests.exceptions.ConnectionError:
            return was_reachable  # boot dropped the connection -> success
        except:
            pass
        return False

    def get_programming_steps(self, cam, password, options=None):
        # Bosch needs a reboot after network change — the new IP doesn't fully
        # commit to flash without one. Found this when staged cameras would
        # forget their static IP after a power cycle on site. Add the reboot
        # step explicitly and tail the programming with it.
        ip = cam.get('_program_ip', cam['ip'])
        static_ip = cam['ip']
        gateway = cam['gateway']
        subnet = cam['subnet']
        set_hostname = options.get('set_hostname', False) if options else False
        # Forward the operator's known password. Axis already does this; Bosch
        # dropped it, so a camera that was half-programmed (or that the tech
        # has the password for) could never get past the first step.
        existing_pwd = options.get('existing_pwd') if options else None

        # v5.2.1 — the wizard splits steps into auth/network phases by keyword
        # in the label ('network', 'ip', 'gateway', 'dhcp'). "Rebooting camera"
        # matched none, so it ran in the AUTH phase — BEFORE set_network — and
        # the new IP was written after the only reboot and never applied
        # (Boss 2026-09-28: camera stayed on 10.0.0.47). The label now keeps it
        # in the network phase, after set_network. Unit name is written at the
        # CURRENT address (it used static_ip, which doesn't exist yet).
        steps = [
            ("Setting password via RCP",
             lambda: self.create_initial_user(ip, password, existing_pwd=existing_pwd)),
        ]
        if set_hostname:
            cam_number = cam.get('number', '1')
            serial = cam.get('serial', 'unknown')
            hostname = f"{cam_number}-bosch-{serial.lower()}"
            steps.append(("Setting unit name",
                lambda: self.set_hostname(ip, password, hostname)))
        steps += [
            ("Setting network via RCP",
             lambda: self.set_network(ip, password, static_ip, subnet, gateway)),
            ("Rebooting camera to apply the network settings",
             lambda: self.reboot(ip, password)),
        ]
        return steps

    def get_discovery_info(self, ip, timeout=2):
        # Returns enough metadata for the discovery dialog to pre-populate a
        # camera row with model, MAC-as-serial, current network config. The
        # network read matters because we want to TELL the user what the
        # camera currently has set, not just our defaults.
        info = BoschRCP.get_device_info(ip, timeout=timeout)
        if info:
            scheme = info.get('_scheme', 'http')
            net = BoschRCP.get_network_config(ip, timeout=timeout, scheme=scheme)
            cam = {
                'ip': ip,
                'model': info.get('model', ''),
                'serial': '',
                'brand': 'bosch',
            }
            if info.get('needs_initial_password'):
                # Factory-fresh: the web UI is parked on /setpwd.htm and the
                # MAC register is auth-gated, so this row will be thin. Say so
                # rather than dropping the camera — this is the state a tech is
                # most likely to be holding.
                cam['needs_initial_password'] = True
            if info.get('firmware'):
                cam['firmware'] = info['firmware']
            if net.get('mac'):
                cam['mac'] = net['mac']
                # Use bare MAC as serial to keep it stable across reboots.
                # Customer paperwork already expects a 12-char hex string.
                cam['serial'] = net['mac'].replace(':', '')
            if net.get('subnet'):
                cam['subnet'] = net['subnet']
            # 0.0.0.0 gateway means "no gateway set" not "literal 0.0.0.0",
            # so swallow that as a missing value rather than report it.
            if net.get('gateway') and net['gateway'] != '0.0.0.0':
                cam['gateway'] = net['gateway']
            if net.get('dhcp'):
                cam['dhcp'] = net['dhcp']
            return cam
        return None


# ============================================================================
# HANWHA/WISENET PROTOCOL
# ============================================================================
class HanwhaProtocol(CameraProtocol):
    BRAND_NAME = 'Hanwha'
    BRAND_KEY = 'hanwha'
    DEFAULT_USER = 'admin'
    DEFAULT_PASSWORD = 'admin'
    FACTORY_IP = '192.168.1.100'
    MAC_OUIS = [b'\x00\x09\x18', b'\x00\x16\x6c', b'\x00\x09\x12', b'\xc4\xf1\xd1', b'\x9c\xdc\x71']
    LOCKOUT_COOLDOWN = HANWHA_LOCKOUT_COOLDOWN

    def _stw_get(self, ip, path, auth=None, timeout=None):
        # GET wrapper. Hanwha is digest auth (HTTPDigestAuth) — DO NOT use
        # basic. Tried that for an hour once when a tcpdump showed plaintext
        # auth flying back; turned out the camera was sending a 401 with a
        # WWW-Authenticate: Digest the requests lib was happily ignoring
        # because I'd handed it HTTPBasicAuth.
        if timeout is None:
            timeout = TIMEOUT
        kwargs = {'timeout': timeout}
        if auth:
            kwargs['auth'] = HTTPDigestAuth(auth[0], auth[1])
        return requests.get(f"http://{ip}{path}", **kwargs)

    def _stw_post(self, ip, path, data=None, auth=None, timeout=None):
        # POST wrapper. STW-CGI uses form-urlencoded data, NOT JSON.
        # The newer Hanwha cameras have a JSON-y endpoint behind /stw-cgi/json
        # but the form path is older and supported on every camera I've ever
        # touched, including the 4MP QND series from 2017. Backwards compat
        # wins here.
        if timeout is None:
            timeout = TIMEOUT
        kwargs = {'timeout': timeout}
        if auth:
            kwargs['auth'] = HTTPDigestAuth(auth[0], auth[1])
        if data:
            kwargs['data'] = data
        return requests.post(f"http://{ip}{path}", **kwargs)

    def create_initial_user(self, ip, password, existing_pwd=None):
        # Hanwha factory cameras don't have a default password — they REQUIRE
        # you to set one before anything else works (similar to Axis 7.10+).
        # Password rules are 8-15 chars and 3+ character types (upper/lower/
        # digit/special). If the customer hands you a 6-char password, this
        # call will 200 OK and silently not save it. Validate before sending.
        try:
            r = self._stw_post(ip,
                '/stw-cgi/user.cgi?msubmenu=admin&action=set',
                data={'NewPassword': password, 'ID': 'admin'},
                timeout=10)
            return r.status_code == 200
        except:
            return False

    def set_network(self, ip, password, new_ip, subnet, gateway):
        # Hanwha is the easiest of the three for network config — one POST
        # sets all four fields atomically. The Type='Static' is what flips
        # DHCP off as a side effect; you don't have to set DHCP separately.
        # Wisenet labels the field 'Type' (not 'IPType') in the API even
        # though the web UI calls it "IP Type". Took me a minute to find that.
        try:
            r = self._stw_post(ip,
                '/stw-cgi/network.cgi?msubmenu=ethernet&action=set',
                data={
                    'Type': 'Static',
                    'IPAddress': new_ip,
                    'SubnetMask': subnet,
                    'DefaultGateway': gateway,
                },
                auth=('admin', password),
                timeout=10)
            return r.status_code == 200
        except:
            return False

    def set_hostname(self, ip, password, hostname):
        # Same DNS-clean rule as the others. Hanwha calls it "HostName" on the
        # general system page, doesn't expose a Bonjour/mDNS field separately.
        clean = re.sub(r'[^a-zA-Z0-9-]', '-', hostname).strip('-')[:63]
        try:
            r = self._stw_post(ip,
                '/stw-cgi/system.cgi?msubmenu=general&action=set',
                data={'HostName': clean},
                auth=('admin', password))
            return r.status_code == 200
        except:
            return False

    def reboot(self, ip, password):
        # The reboot endpoint immediately drops the connection — POST returns
        # ConnectionError or Timeout, both of which mean "successfully rebooted".
        # If you get a 200 back something is weird (camera queued the reboot
        # for later? rare).
        try:
            r = self._stw_post(ip,
                '/stw-cgi/system.cgi?msubmenu=reboot&action=execute',
                auth=('admin', password), timeout=10)
            return r.status_code == 200
        except requests.exceptions.ConnectionError:
            return True  # camera bounced before sending the response
        except requests.exceptions.Timeout:
            return True
        except:
            return False

    def set_dhcp(self, ip, password, enable=True):
        # Just flip the Type back to DHCP. Same endpoint as set_network but
        # we don't include the IP/subnet/gateway fields — camera will pull
        # those from DHCP after the next renew.
        try:
            mode = 'DHCP' if enable else 'Static'
            r = self._stw_post(ip,
                '/stw-cgi/network.cgi?msubmenu=ethernet&action=set',
                data={'Type': mode},
                auth=('admin', password))
            return r.status_code == 200
        except:
            return False

    def get_serial(self, ip, password):
        # The deviceinfo endpoint returns a flat key=value text block (NOT
        # JSON despite what you'd expect from an API named STW-CGI). Walk it
        # twice: first looking for explicit "SerialNumber=" / "Serial=" keys,
        # then a fuzzy match on anything containing "serial" — different
        # firmware revisions use different exact key names. Standard Wisenet
        # spelling has been moving target since at least the QND-7080R era.
        try:
            r = self._stw_get(ip,
                '/stw-cgi/system.cgi?msubmenu=deviceinfo&action=view',
                auth=('admin', password))
            if r.status_code == 200:
                for line in r.text.split('\n'):
                    if 'SerialNumber=' in line or 'Serial=' in line:
                        return line.split('=', 1)[1].strip()
                # Fuzzy fallback for variant key names
                for line in r.text.split('\n'):
                    line = line.strip()
                    if '=' in line:
                        key, val = line.split('=', 1)
                        if 'serial' in key.lower():
                            return val.strip()
        except:
            pass
        return 'UNKNOWN'

    def get_model_noauth(self, ip):
        # Most Hanwha firmware leaves deviceinfo open without auth (just the
        # model field, not the serial). Used during discovery to fingerprint
        # without needing a password. Newer locked-down builds (post 2.20)
        # might 401 this; that's why discovery has the 401 fallback path.
        try:
            r = self._stw_get(ip,
                '/stw-cgi/system.cgi?msubmenu=deviceinfo&action=view',
                timeout=3)
            if r.status_code == 200:
                for line in r.text.split('\n'):
                    line = line.strip()
                    if '=' in line:
                        key, val = line.split('=', 1)
                        if 'model' in key.lower():
                            return val.strip()
        except:
            pass
        return None

    def get_firmware(self, ip, password):
        # Two-pass: authed first (most reliable, gets the full firmware string
        # including patch level), then no-auth (some firmware leaks the version
        # to anonymous probes). Walk the response for any key that smells like
        # a firmware version — the field name has changed between Wisenet
        # firmware lines (FwVersion, FirmwareVersion, AppFwVersion, etc.).
        for auth in [('admin', password) if password else None, None]:
            try:
                r = self._stw_get(ip,
                    '/stw-cgi/system.cgi?msubmenu=deviceinfo&action=view',
                    auth=auth, timeout=3)
                if r.status_code == 200:
                    for line in r.text.split('\n'):
                        line = line.strip()
                        if '=' in line:
                            key, val = line.split('=', 1)
                            kl = key.lower()
                            if 'firmware' in kl or 'fwversion' in kl or kl.endswith('version'):
                                v = val.strip()
                                if v:
                                    return v
            except:
                pass
        return 'UNKNOWN'

    def get_image(self, ip, username, password):
        # Hanwha snapshot path. Same >1000-byte sanity check as Bosch — if a
        # camera returns a 200 with a tiny image it's usually the placeholder
        # because the encoder is still warming up post-reboot.
        try:
            r = self._stw_get(ip,
                '/stw-cgi/image.cgi?msubmenu=snapshot&action=view',
                auth=(username, password))
            if r.status_code == 200 and len(r.content) > 1000:
                return r.content
        except:
            pass
        return None

    def test_password(self, ip, username, password):
        # Hanwha lockout is the worst of the three brands. After ~5 wrong
        # passwords the camera returns HTTP 490 (a non-standard code Hanwha
        # invented for "you've been bad") and the account is unusable for
        # 30 minutes. Even with the right password. There's no way to clear
        # the lockout short of a factory reset or waiting it out.
        #
        # We propagate LockoutError up the stack so the GUI can disable the
        # row and stop hammering. Not catching this and treating it as a
        # generic auth fail will keep the lockout timer rolling forever.
        try:
            r = self._stw_get(ip,
                '/stw-cgi/system.cgi?msubmenu=deviceinfo&action=view',
                auth=(username, password))
            if r.status_code == 200:
                return True
            elif r.status_code == 490:
                raise LockoutError(f"Camera {ip} is locked out (HTTP 490)")
            elif r.status_code == 401:
                return False
            return False
        except LockoutError:
            raise
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout):
            # Hanwha sometimes goes silent during lockout instead of returning
            # 490 — same effective behavior, treat it the same way so we
            # don't keep retrying and extending the cooldown.
            raise LockoutError(f"Camera {ip} not responding (likely locked out)")
        except:
            return False

    def change_password(self, ip, username, old_pwd, new_pwd):
        # Note Hanwha REQUIRES OldPassword in the same call as NewPassword —
        # it's a CSRF guard, not just for verification. Sending only NewPassword
        # silently no-ops. Found out the hard way during a customer pw rotation
        # where every camera "succeeded" but kept the old password.
        try:
            r = self._stw_post(ip,
                '/stw-cgi/user.cgi?msubmenu=admin&action=set',
                data={'OldPassword': old_pwd, 'NewPassword': new_pwd, 'ID': 'admin'},
                auth=('admin', old_pwd))
            return r.status_code == 200
        except:
            return False

    def add_user(self, ip, admin_password, username, user_password, role='Operator'):
        # Hanwha role names: admin / manager / user. Manager == Axis Operator,
        # User == Axis Viewer. Sticking with our standard Administrator/Operator/
        # Viewer terminology in the GUI and remapping here.
        role_map = {
            'Administrator': 'admin',
            'Operator': 'manager',
            'Viewer': 'user',
        }
        group = role_map.get(role, 'manager')
        try:
            r = self._stw_post(ip,
                '/stw-cgi/user.cgi?msubmenu=adduser&action=set',
                data={'UserID': username, 'Password': user_password, 'UserGroup': group},
                auth=('admin', admin_password))
            return r.status_code == 200
        except:
            return False

    def factory_reset(self, ip, password):
        # No mode flag on Hanwha — factory reset is always a full hard reset.
        # Network config, password, certs, schedules, all gone. The camera comes
        # back up factory-default and waiting for the initial admin password.
        try:
            r = self._stw_post(ip,
                '/stw-cgi/system.cgi?msubmenu=factory&action=execute',
                auth=('admin', password), timeout=10)
            return r.status_code == 200
        except requests.exceptions.ConnectionError:
            return True  # camera dropped during reset, that's the win path
        except requests.exceptions.Timeout:
            return True
        except:
            return False

    def get_programming_steps(self, cam, password, options=None):
        # Reboot at the end is mandatory on Hanwha — the network change
        # technically takes effect immediately but a freshly-programmed camera
        # behaves weirdly until it's been power-cycled (RTSP stream stutters,
        # ONVIF discovery skips it). Single-rev older firmware especially.
        # Easier to just reboot and skip the troubleshooting.
        ip = cam.get('_program_ip', cam['ip'])
        static_ip = cam['ip']
        gateway = cam['gateway']
        subnet = cam['subnet']
        set_hostname = options.get('set_hostname', False) if options else False

        steps = [
            ("Setting admin password",
             lambda: self.create_initial_user(ip, password)),
            ("Setting network (IP, subnet, gateway, static)",
             lambda: self.set_network(ip, password, static_ip, subnet, gateway)),
            ("Rebooting camera",
             lambda: self.reboot(ip, password)),
        ]
        if set_hostname:
            cam_number = cam.get('number', '1')
            serial = cam.get('serial', 'unknown')
            hostname = f"{cam_number}-hanwha-{serial.lower()}"
            steps.append(("Setting hostname",
                lambda: self.set_hostname(static_ip, password, hostname)))
        return steps

    def get_discovery_info(self, ip, timeout=2):
        # 200 OR 401 both mean "Hanwha is here." 401 means it's locked down,
        # which is still useful info for the discovery dialog. Anything else
        # (timeout, 404, connection refused) and we return None so the
        # multi-protocol scanner can try the next brand.
        try:
            r = requests.get(f"http://{ip}/stw-cgi/system.cgi?msubmenu=deviceinfo&action=view",
                             timeout=timeout)
            if r.status_code in (200, 401):
                cam = {'ip': ip, 'brand': 'hanwha'}
                if r.status_code == 200:
                    for line in r.text.split('\n'):
                        line = line.strip()
                        if '=' in line:
                            key, val = line.split('=', 1)
                            if 'model' in key.lower():
                                cam['model'] = val.strip()
                            elif 'serial' in key.lower():
                                cam['serial'] = val.strip()
                    cam.setdefault('model', 'Hanwha Camera')
                else:
                    cam['model'] = '(Auth Required)'
                return cam
        except:
            pass
        return None


# Vendor protocol registry. Order doesn't matter for lookup but does matter
# for the multi-brand discovery sweep — that walks this dict in declaration
# order and tries each brand's discovery probe in turn. Axis first because
# their discovery is the cheapest (basicdeviceinfo no-auth), Hanwha last
# because of the lockout risk on a wrong probe.
PROTOCOLS = {
    'axis': AxisProtocol,
    'bosch': BoschProtocol,
    'hanwha': HanwhaProtocol,
}


# ============================================================================
# BUNDLED DHCP SERVER — single-lease, scoped to one interface
# ============================================================================
# Hands one fixed IP to whatever camera plugs in, so the wizard can hit a
# known address every time. Off by default; user must explicitly enable with
# typed confirmation. Pre-flight probe refuses to start if another DHCP server
# already answers on the chosen interface (rogue-DHCP risk on customer LANs).

import struct as _bs_struct
import threading as _bs_threading

_DHCP_SERVER_PORT = 67
_DHCP_CLIENT_PORT = 68
_DHCP_MAGIC_COOKIE = b'\x63\x82\x53\x63'

_DHCP_MSG_DISCOVER = 1
_DHCP_MSG_OFFER    = 2
_DHCP_MSG_REQUEST  = 3
_DHCP_MSG_ACK      = 5
_DHCP_MSG_NAK      = 6


def _bs_pack_dhcp_packet(*, op, xid, chaddr, yiaddr, server_ip, msg_type, lease_secs,
                          subnet_mask, router_ip, dns_ip, requested_ip=None):
    """Build a minimal DHCP packet (BOOTP body + DHCP options)."""
    pkt = b''
    pkt += _bs_struct.pack('!BBBB', op, 1, 6, 0)        # op, htype, hlen, hops
    pkt += _bs_struct.pack('!I', xid)                    # xid
    pkt += _bs_struct.pack('!HH', 0, 0)                  # secs, flags
    pkt += b'\x00' * 4                                    # ciaddr
    pkt += socket.inet_aton(yiaddr)                       # yiaddr
    pkt += socket.inet_aton(server_ip)                    # siaddr
    pkt += b'\x00' * 4                                    # giaddr
    pkt += chaddr + b'\x00' * (16 - len(chaddr))          # chaddr (16 bytes)
    pkt += b'\x00' * 64                                    # sname
    pkt += b'\x00' * 128                                   # file
    pkt += _DHCP_MAGIC_COOKIE
    # Options
    pkt += bytes([53, 1, msg_type])                       # DHCP Message Type
    pkt += bytes([54, 4]) + socket.inet_aton(server_ip)   # Server Identifier
    pkt += bytes([51, 4]) + _bs_struct.pack('!I', lease_secs)  # Lease Time
    pkt += bytes([1, 4]) + socket.inet_aton(subnet_mask)  # Subnet Mask
    if router_ip:
        pkt += bytes([3, 4]) + socket.inet_aton(router_ip)
    if dns_ip:
        pkt += bytes([6, 4]) + socket.inet_aton(dns_ip)
    if requested_ip:
        pkt += bytes([50, 4]) + socket.inet_aton(requested_ip)
    pkt += bytes([255])                                    # End
    return pkt


def _bs_parse_dhcp_packet(data):
    """Minimal parser. Returns dict with op, xid, chaddr (mac str), msg_type."""
    if len(data) < 240:
        return None
    op = data[0]
    xid = _bs_struct.unpack('!I', data[4:8])[0]
    chaddr = data[28:34]
    mac = ':'.join(f'{b:02X}' for b in chaddr)
    if data[236:240] != _DHCP_MAGIC_COOKIE:
        return None
    msg_type = None
    requested_ip = None
    i = 240
    while i < len(data):
        opt = data[i]
        if opt == 255:
            break
        if opt == 0:
            i += 1
            continue
        if i + 1 >= len(data):
            break
        ln = data[i + 1]
        val = data[i + 2:i + 2 + ln]
        if opt == 53 and ln == 1:
            msg_type = val[0]
        elif opt == 50 and ln == 4:
            requested_ip = socket.inet_ntoa(val)
        i += 2 + ln
    return {'op': op, 'xid': xid, 'chaddr': chaddr, 'mac': mac,
            'msg_type': msg_type, 'requested_ip': requested_ip}


def probe_existing_dhcp(iface_ip, timeout=3.0):
    """Send a DHCP DISCOVER from iface_ip and listen for any OFFER reply.
    Returns dict {found: bool, server_ip: str|None} — found=True means an
    existing DHCP server is already serving this interface; refuse to enable
    bundled DHCP."""
    try:
        # Send socket — bound to chosen iface IP, broadcast-enabled
        send_sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        send_sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        send_sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        try:
            send_sock.bind((iface_ip, _DHCP_CLIENT_PORT))
        except OSError:
            # Port 68 may be claimed; bind to ephemeral and accept that we
            # won't see broadcast OFFERs as cleanly. Best-effort still useful.
            send_sock.bind((iface_ip, 0))
        send_sock.settimeout(timeout)

        xid = int(time.time()) & 0xFFFFFFFF
        # Use a fake-but-unique MAC so any sane DHCP won't intersect a real lease
        fake_mac = b'\x02\xCC\xCC' + os.urandom(3)
        discover = _bs_pack_dhcp_packet(
            op=1, xid=xid, chaddr=fake_mac,
            yiaddr='0.0.0.0', server_ip='0.0.0.0',
            msg_type=_DHCP_MSG_DISCOVER, lease_secs=60,
            subnet_mask='0.0.0.0', router_ip=None, dns_ip=None,
        )
        send_sock.sendto(discover, ('255.255.255.255', _DHCP_SERVER_PORT))

        end = time.time() + timeout
        while time.time() < end:
            try:
                data, addr = send_sock.recvfrom(1500)
            except socket.timeout:
                break
            parsed = _bs_parse_dhcp_packet(data)
            if parsed and parsed.get('msg_type') == _DHCP_MSG_OFFER and parsed.get('xid') == xid:
                send_sock.close()
                return {'found': True, 'server_ip': addr[0]}
        send_sock.close()
    except Exception as e:
        return {'found': False, 'server_ip': None, 'error': str(e)}
    return {'found': False, 'server_ip': None}


class BundledDHCPServer:
    """Tiny single-lease DHCP server, bound to one interface IP.
    Hands the configured lease_ip to whatever camera DISCOVERs. Designed for
    isolated camera-programming networks — see probe_existing_dhcp() before
    starting on any non-isolated network."""

    def __init__(self, iface_ip, lease_ip, subnet_mask='255.255.255.0',
                 router_ip=None, dns_ip='8.8.8.8', lease_secs=300, log_fn=None,
                 is_allowed_mac=None):
        self.iface_ip = iface_ip
        self.lease_ip = lease_ip
        self.subnet_mask = subnet_mask
        self.router_ip = router_ip or iface_ip
        self.dns_ip = dns_ip
        self.lease_secs = lease_secs
        self._log = log_fn or (lambda msg: None)
        self._sock = None
        self._thread = None
        self._stop = _bs_threading.Event()
        self._last_client_mac = None
        self._lease_active = False
        # MAC filter — when set, only ACK leases to MACs that pass this check.
        # Keeps managed PoE switches and other non-camera devices on the
        # programming segment from racing the camera for the single lease IP.
        # None = no filter (back-compat for any caller that doesn't pass one).
        self._is_allowed_mac = is_allowed_mac
        # Throttle the per-MAC "ignored" log so a chatty foreign device doesn't
        # flood the wizard log. Map: normalized-MAC → last-logged epoch.
        self._ignored_log_at = {}

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop.clear()
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        # Bind to chosen iface IP only — Windows routes the broadcast send
        # back out the matching NIC, scoping us to one network.
        sock.bind((self.iface_ip, _DHCP_SERVER_PORT))
        sock.settimeout(0.5)
        self._sock = sock
        self._thread = _bs_threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        self._log(f"DHCP server started on {self.iface_ip} → leasing {self.lease_ip}")

    def stop(self):
        self._stop.set()
        if self._sock:
            try:
                self._sock.close()
            except Exception:
                pass
            self._sock = None
        if self._thread:
            self._thread.join(timeout=2)
            self._thread = None
        self._log("DHCP server stopped.")

    @property
    def last_client_mac(self):
        return self._last_client_mac

    @property
    def lease_active(self):
        return self._lease_active

    def _send_reply(self, parsed, msg_type):
        pkt = _bs_pack_dhcp_packet(
            op=2, xid=parsed['xid'], chaddr=parsed['chaddr'],
            yiaddr=self.lease_ip, server_ip=self.iface_ip,
            msg_type=msg_type, lease_secs=self.lease_secs,
            subnet_mask=self.subnet_mask, router_ip=self.router_ip, dns_ip=self.dns_ip,
        )
        try:
            self._sock.sendto(pkt, ('255.255.255.255', _DHCP_CLIENT_PORT))
        except Exception as e:
            self._log(f"DHCP reply send failed: {e}")

    def _run(self):
        while not self._stop.is_set():
            try:
                data, addr = self._sock.recvfrom(1500)
            except socket.timeout:
                continue
            except OSError:
                break
            parsed = _bs_parse_dhcp_packet(data)
            if not parsed or parsed.get('op') != 1:
                continue
            mt = parsed.get('msg_type')
            mac = parsed.get('mac', '?')
            # MAC filter — drop disallowed MACs before they enter the lease
            # state machine. Throttled to one log line per MAC per 60s so a
            # noisy foreign device (managed switch, rogue laptop) doesn't
            # flood the wizard log.
            if self._is_allowed_mac is not None and not self._is_allowed_mac(mac):
                now = time.time()
                key = _normalize_mac(mac) or mac
                if now - self._ignored_log_at.get(key, 0) >= 60:
                    self._log(f"DHCP from {mac} IGNORED — not in MAC filter (whitelist or camera-vendor OUI)")
                    self._ignored_log_at[key] = now
                continue
            if mt == _DHCP_MSG_DISCOVER:
                self._log(f"DHCP DISCOVER from {mac} → offering {self.lease_ip}")
                self._send_reply(parsed, _DHCP_MSG_OFFER)
            elif mt == _DHCP_MSG_REQUEST:
                req = parsed.get('requested_ip')
                # Only ACK if the client is asking for our offered IP, OR if no
                # specific IP was requested (some clients put it in ciaddr).
                if not req or req == self.lease_ip:
                    self._log(f"DHCP REQUEST from {mac} → ACK {self.lease_ip}")
                    self._last_client_mac = mac
                    self._lease_active = True
                    self._send_reply(parsed, _DHCP_MSG_ACK)
                else:
                    self._log(f"DHCP REQUEST from {mac} for {req} (we serve {self.lease_ip}) → NAK")
                    self._send_reply(parsed, _DHCP_MSG_NAK)


# ============================================================================
# AXIS CAMERA DISCOVERY via SSDP / UPnP (NOTIFY + M-SEARCH)
# ============================================================================
class AxisL2Discovery:
    """v5.1.0b7 — Raw L2 packet capture via scapy + npcap. Bypasses Windows
    OS multicast routing entirely.

    The OS socket path (AxisSSDPDiscovery, AxisMDNSDiscovery) misses
    link-local cameras on multi-IP NICs because Windows treats logical
    subnets as isolated for multicast even when sharing a physical wire:
    even after IP_ADD_MEMBERSHIP on both the link-local helper IP AND the
    routable iface IP, SSDP NOTIFY from 169.254.x.x cameras doesn't make
    it to the socket. SSDPSRV also likely steals port 1900 even with
    SO_REUSEADDR.

    scapy via npcap captures frames at L2 BEFORE the OS network stack
    sees them, so multicast routing rules and port-binding contention
    don't apply. Confirmed working against Brian's bench (iputility.pcapng
    captured on Ethernet 3 was readable by scapy and contained all 4
    cameras' SSDP NOTIFY traffic).

    Returns list of {ip, mac, model, proto} for each discovered camera.

    Detects via:
      • SSDP NOTIFY (UDP src or dst port 1900) — payload check 'AXIS'
      • mDNS responses (UDP port 5353) — source MAC OUI check
      • Gratuitous ARP / ARP-ANNOUNCE — source MAC OUI check, gives MAC↔IP
        in one packet, the most prolific source for fresh link-local
        cameras (every ~few seconds during boot)
    """

    AXIS_OUIS = ("B8:A4:4F", "AC:CC:8E", "00:40:8C", "E8:27:EB")
    BPF_FILTER = "(udp port 1900) or (udp port 5353) or arp"

    @staticmethod
    def _resolve_scapy_iface(iface_ip=None, iface_index=None):
        """Resolve a scapy iface name from an IP address or Windows iface index.
        scapy's get_windows_if_list() returns dicts with 'name', 'win_index',
        and 'ips'. Match by win_index first (exact), then by IP (any match)."""
        try:
            from scapy.arch.windows import get_windows_if_list
        except Exception:
            return None
        target_ips = []
        if iface_ip:
            if isinstance(iface_ip, str):
                target_ips = [iface_ip]
            else:
                target_ips = [ip for ip in iface_ip if ip]
        try:
            for entry in get_windows_if_list():
                ename = entry.get('name')
                if iface_index is not None:
                    try:
                        # v5.3.1 — scapy 2.5+ names the key 'index'; 'win_index'
                        # is the old name. Reading only the old one meant the L2
                        # sniff never found its NIC ("could not resolve scapy
                        # iface") on every pass of every run.
                        _ei = entry.get('win_index')
                        if _ei is None:
                            _ei = entry.get('index')
                        if int(_ei if _ei is not None else -1) == int(iface_index):
                            return ename
                    except Exception:
                        pass
                if target_ips:
                    entry_ips = entry.get('ips') or []
                    if any(ip in entry_ips for ip in target_ips):
                        return ename
        except Exception:
            pass
        return None

    @staticmethod
    def discover(timeout=5, callback=None, iface_ip=None, iface_index=None):
        cameras = []
        seen_macs = set()
        seen_ips = set()

        try:
            from scapy.all import sniff, Ether, ARP, IP, UDP, Raw
        except Exception as e:
            AxisL2Discovery._last_error = f"scapy import failed: {e!r}"
            return cameras

        iface_name = AxisL2Discovery._resolve_scapy_iface(
            iface_ip=iface_ip, iface_index=iface_index)
        AxisL2Discovery._last_iface = iface_name
        if not iface_name:
            AxisL2Discovery._last_error = "could not resolve scapy iface from iface_ip/iface_index"
            return cameras

        def is_axis_mac(mac_str):
            if not mac_str:
                return False
            m = mac_str.upper()
            return any(m.startswith(o) for o in AxisL2Discovery.AXIS_OUIS)

        def add(mac, ip, proto, model=''):
            if not mac:
                return
            mac = mac.upper()
            if not is_axis_mac(mac):
                return
            key = (mac, ip or '')
            if key in seen_macs:
                return
            seen_macs.add(key)
            if ip:
                seen_ips.add(ip)
            cam = {'mac': mac, 'ip': ip or '', 'model': model, 'proto': proto,
                   'serial': '', 'name': ''}
            cameras.append(cam)
            if callback:
                try:
                    callback(cam)
                except Exception:
                    pass

        def on_pkt(pkt):
            try:
                if pkt.haslayer(ARP):
                    a = pkt[ARP]
                    src_mac = (a.hwsrc or pkt[Ether].src if pkt.haslayer(Ether) else a.hwsrc) or ''
                    src_ip = a.psrc or ''
                    if src_ip and src_ip != '0.0.0.0' and is_axis_mac(src_mac):
                        add(src_mac, src_ip, 'arp')
                    return
                if pkt.haslayer(UDP) and pkt.haslayer(IP) and pkt.haslayer(Ether):
                    u = pkt[UDP]
                    src_mac = pkt[Ether].src
                    src_ip = pkt[IP].src
                    # mDNS response — any Axis-OUI source is a hit
                    if u.sport == 5353 or u.dport == 5353:
                        if is_axis_mac(src_mac) and src_ip and src_ip != '0.0.0.0':
                            add(src_mac, src_ip, 'mdns')
                            return
                    # SSDP — payload sniff for AXIS regardless of OUI (the
                    # OUI check is also done, but SSDP confirms it's a
                    # camera not just any vendor with the same OUI prefix)
                    if u.sport == 1900 or u.dport == 1900:
                        payload = bytes(pkt[Raw]) if pkt.haslayer(Raw) else b''
                        if is_axis_mac(src_mac) or b'AXIS' in payload.upper():
                            # try to grab model from SERVER: header
                            model = ''
                            try:
                                txt = payload.decode('ascii', errors='ignore')
                                m = re.search(r'AXIS[\s_\-]*([A-Z0-9\-]+)', txt, re.IGNORECASE)
                                if m:
                                    model = m.group(1)
                            except Exception:
                                pass
                            if src_ip and src_ip != '0.0.0.0':
                                add(src_mac, src_ip, 'ssdp', model=model)
            except Exception:
                pass

        try:
            AxisL2Discovery._last_error = None
            sniff(iface=iface_name, prn=on_pkt, store=False,
                  timeout=timeout, filter=AxisL2Discovery.BPF_FILTER)
        except Exception as e:
            AxisL2Discovery._last_error = f"scapy sniff failed: {e!r}"

        return cameras


class AxisSSDPDiscovery:
    """v5.1.1 — SSDP/UPnP discovery, bound to a specific NIC.

    Axis cameras send periodic SSDP NOTIFY announcements to
    239.255.255.250:1900 and also answer SSDP M-SEARCH queries. This is
    the primary protocol AXIS IP Utility uses to find link-local cameras
    that don't have a routable IP yet — they're often louder on SSDP than
    on mDNS, especially before they've fully bootstrapped Bonjour.

    Returns a list of dicts: {'ip': str, 'server': str, 'usn': str,
    'location': str}. The wizard then ARP-resolves MAC from the IP.

    `iface_ip` is REQUIRED for correctness on multi-NIC machines — without
    it, the OS picks the default-route interface and link-local cameras on
    other NICs are missed entirely. When None we fall back to all-NICs
    behavior (works on single-NIC hosts).
    """
    SSDP_ADDR = '239.255.255.250'
    SSDP_PORT = 1900

    @staticmethod
    def discover(timeout=5, callback=None, iface_ip=None):
        """`iface_ip` accepts a string or a list of strings. Multiple IPs are
        useful on multi-NIC hosts where the cameras live on a link-local
        subnet (169.254.x.x) but the toolkit's "real" IP for the same NIC is
        on a different subnet (e.g. 192.168.0.x multihome). Joining multicast
        on EACH listed IP makes the socket a member of the SSDP group on
        every logical subnet sharing the physical wire."""
        cameras = []
        seen = set()
        sock = None
        # Normalize iface_ip to a list of unique non-empty IPs
        if isinstance(iface_ip, str):
            ips = [iface_ip] if iface_ip else []
        elif iface_ip:
            ips = [ip for ip in iface_ip if ip]
        else:
            ips = []
        try:
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM, socket.IPPROTO_UDP)
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            bound_to_port = False
            bind_error = None
            try:
                # Listen on all addresses for the SSDP port — multicast group
                # membership is what scopes us to the right NIC.
                sock.bind(('', AxisSSDPDiscovery.SSDP_PORT))
                bound_to_port = True
            except OSError as _be:
                # Port 1900 may be in use by Windows SSDPSRV. Fall back to
                # an ephemeral port — we can still send M-SEARCH and receive
                # unicast replies; we just miss passive NOTIFY traffic.
                bind_error = repr(_be)
                sock.bind(('', 0))
            # Stash for caller's diagnostics
            AxisSSDPDiscovery._last_bound_to_port = bound_to_port
            AxisSSDPDiscovery._last_bind_error = bind_error

            # Join the SSDP multicast group on EACH interface IP — critical for
            # cross-subnet multicast reception on multi-IP NICs (link-local
            # cameras' NOTIFY won't reach a socket only joined on 192.168.0.x).
            join_targets = ips or ['0.0.0.0']
            joined_count = 0
            for jip in join_targets:
                try:
                    mreq = socket.inet_aton(AxisSSDPDiscovery.SSDP_ADDR) + socket.inet_aton(jip)
                    sock.setsockopt(socket.IPPROTO_IP, socket.IP_ADD_MEMBERSHIP, mreq)
                    joined_count += 1
                except OSError:
                    pass
            AxisSSDPDiscovery._last_join_targets = join_targets
            AxisSSDPDiscovery._last_join_count = joined_count

            # Pin OUTBOUND multicast to the FIRST listed IP so M-SEARCH lands
            # on the right wire. Callers should put the link-local IP first
            # when targeting link-local cameras (replies to M-SEARCH need a
            # source the camera can ARP back to, and a link-local camera
            # can only ARP a link-local source).
            if ips:
                try:
                    sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_IF,
                                    socket.inet_aton(ips[0]))
                except OSError:
                    pass

            sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_TTL, 4)
            sock.settimeout(0.5)

            # Active M-SEARCH probe — cameras reply unicast within MX seconds.
            # MX=2 keeps the storm short. ST=ssdp:all matches everything;
            # we filter by "AXIS" in the response below.
            msearch = (
                "M-SEARCH * HTTP/1.1\r\n"
                f"HOST: {AxisSSDPDiscovery.SSDP_ADDR}:{AxisSSDPDiscovery.SSDP_PORT}\r\n"
                'MAN: "ssdp:discover"\r\n'
                "MX: 2\r\n"
                "ST: ssdp:all\r\n"
                "\r\n"
            ).encode('ascii')
            try:
                sock.sendto(msearch, (AxisSSDPDiscovery.SSDP_ADDR, AxisSSDPDiscovery.SSDP_PORT))
                # Send a second one ~1s in for late-joiners
                _msearch_sent_at = time.time()
            except OSError:
                _msearch_sent_at = 0

            end_time = time.time() + timeout
            while time.time() < end_time:
                try:
                    data, addr = sock.recvfrom(8192)
                    src_ip = addr[0]
                    try:
                        text = data.decode('ascii', errors='ignore')
                    except Exception:
                        continue

                    # Only care about Axis-ish packets — server string OR
                    # NOTIFY-with-axis URN. Filter aggressively to stay fast.
                    upper = text.upper()
                    is_axis = ('AXIS' in upper) or ('AXIS-COM' in upper)
                    if not is_axis:
                        continue

                    # Already seen this camera? dedupe by source IP.
                    if src_ip in seen:
                        continue
                    seen.add(src_ip)

                    server = ''
                    usn = ''
                    location = ''
                    for line in text.split('\r\n'):
                        low = line.lower()
                        if low.startswith('server:'):
                            server = line.split(':', 1)[1].strip()
                        elif low.startswith('usn:'):
                            usn = line.split(':', 1)[1].strip()
                        elif low.startswith('location:'):
                            location = line.split(':', 1)[1].strip()

                    cam = {
                        'ip': src_ip,
                        'mac': '',  # caller ARP-resolves
                        'model': '',
                        'serial': '',
                        'name': '',
                        'server': server,
                        'usn': usn,
                        'location': location,
                    }
                    # Try to pull model out of server string (e.g. "AXIS P3268-LV/...")
                    m = re.search(r'AXIS\s+([A-Z0-9\-]+)', server, re.IGNORECASE)
                    if m:
                        cam['model'] = m.group(1)

                    cameras.append(cam)
                    if callback:
                        try:
                            callback(cam)
                        except Exception:
                            pass

                    # Re-fire M-SEARCH once around the 1s mark to catch
                    # cameras that just joined the wire.
                    if _msearch_sent_at and time.time() - _msearch_sent_at > 1.0:
                        try:
                            sock.sendto(msearch,
                                        (AxisSSDPDiscovery.SSDP_ADDR, AxisSSDPDiscovery.SSDP_PORT))
                            _msearch_sent_at = 0  # only re-fire once
                        except OSError:
                            pass
                except socket.timeout:
                    continue
                except Exception:
                    continue
        finally:
            if sock:
                try: sock.close()
                except Exception: pass

        return cameras


# ============================================================================
# AXIS CAMERA DISCOVERY via mDNS (Multicast DNS / Bonjour)
# ============================================================================
class AxisMDNSDiscovery:
    """
    Discovers Axis cameras using mDNS (Multicast DNS / Bonjour).
    This is the same method used by AXIS IP Utility.
    Works with link-local (169.254.x.x) addresses on firmware 12.0+.
    Returns model, serial, MAC, IP without authentication.
    """
    MDNS_ADDR = '224.0.0.251'
    MDNS_PORT = 5353
    
    # Service types to query (Axis cameras respond to these)
    SERVICE_TYPES = [
        '_axis-video._tcp.local',
        '_vapix-http._tcp.local', 
        '_vapix-https._tcp.local',
    ]
    
    @staticmethod
    def build_mdns_query(service_name):
        """Build an mDNS PTR query packet for the given service"""
        # DNS header: ID=0, Flags=0 (standard query), QDCOUNT=1
        header = b'\x00\x00'  # Transaction ID
        header += b'\x00\x00'  # Flags: standard query
        header += b'\x00\x01'  # Questions: 1
        header += b'\x00\x00'  # Answer RRs: 0
        header += b'\x00\x00'  # Authority RRs: 0
        header += b'\x00\x00'  # Additional RRs: 0
        
        # Build the question section
        # Service name like "_axis-video._tcp.local" becomes labels
        question = b''
        for part in service_name.split('.'):
            question += bytes([len(part)]) + part.encode('utf-8')
        question += b'\x00'  # Null terminator
        question += b'\x00\x0c'  # Type: PTR (12)
        question += b'\x00\x01'  # Class: IN (1)
        
        return header + question
    
    @staticmethod
    def parse_dns_name(data, offset):
        """Parse a DNS name from packet data, handling compression"""
        parts = []
        original_offset = offset
        jumped = False
        max_jumps = 10  # Prevent infinite loops
        jumps = 0
        
        while True:
            if offset >= len(data):
                break
            length = data[offset]
            
            if length == 0:
                offset += 1
                break
            elif (length & 0xc0) == 0xc0:
                # Compression pointer
                if offset + 1 >= len(data):
                    break
                pointer = ((length & 0x3f) << 8) | data[offset + 1]
                if not jumped:
                    original_offset = offset + 2
                jumped = True
                offset = pointer
                jumps += 1
                if jumps > max_jumps:
                    break
            else:
                offset += 1
                if offset + length > len(data):
                    break
                parts.append(data[offset:offset + length].decode('utf-8', errors='ignore'))
                offset += length
        
        name = '.'.join(parts)
        return name, (original_offset if jumped else offset)
    
    @staticmethod
    def parse_mdns_response(data, source_ip, source_mac=None):
        """Parse an mDNS response packet and extract camera info"""
        try:
            if len(data) < 12:
                return None
            
            # Parse DNS header
            flags = (data[2] << 8) | data[3]
            is_response = (flags & 0x8000) != 0
            if not is_response:
                return None
            
            qdcount = (data[4] << 8) | data[5]
            ancount = (data[6] << 8) | data[7]
            nscount = (data[8] << 8) | data[9]
            arcount = (data[10] << 8) | data[11]
            
            camera = {
                'ip': source_ip,
                'mac': source_mac or '',
                'model': '',
                'serial': '',
                'name': '',
                'hostname': '',
                'ipv6': '',
            }
            
            offset = 12
            
            # Skip questions
            for _ in range(qdcount):
                _, offset = AxisMDNSDiscovery.parse_dns_name(data, offset)
                offset += 4  # Skip QTYPE and QCLASS
            
            # Parse answers and additional records
            for _ in range(ancount + nscount + arcount):
                if offset >= len(data):
                    break
                    
                name, offset = AxisMDNSDiscovery.parse_dns_name(data, offset)
                
                if offset + 10 > len(data):
                    break
                
                rtype = (data[offset] << 8) | data[offset + 1]
                rclass = (data[offset + 2] << 8) | data[offset + 3]
                ttl = (data[offset + 4] << 24) | (data[offset + 5] << 16) | (data[offset + 6] << 8) | data[offset + 7]
                rdlength = (data[offset + 8] << 8) | data[offset + 9]
                offset += 10
                
                if offset + rdlength > len(data):
                    break
                
                rdata = data[offset:offset + rdlength]
                offset += rdlength
                
                # PTR record (12) - contains service instance name with model
                if rtype == 12:
                    ptr_name, _ = AxisMDNSDiscovery.parse_dns_name(data, offset - rdlength)
                    # Extract model from PTR like "AXIS P3268-LV._axis-video._tcp.local"
                    if 'AXIS' in ptr_name.upper():
                        parts = ptr_name.split('._')
                        if parts:
                            model_part = parts[0]
                            # Handle "AXIS P3268-LV - B8A44F8BF3BB" format
                            if ' - ' in model_part:
                                model_part = model_part.split(' - ')[0]
                            camera['model'] = model_part.strip()
                
                # A record (1) - IPv4 address
                elif rtype == 1 and rdlength == 4:
                    ip = f"{rdata[0]}.{rdata[1]}.{rdata[2]}.{rdata[3]}"
                    camera['ip'] = ip
                
                # AAAA record (28) - IPv6 address  
                elif rtype == 28 and rdlength == 16:
                    ipv6_parts = [f"{rdata[i]:02x}{rdata[i+1]:02x}" for i in range(0, 16, 2)]
                    camera['ipv6'] = ':'.join(ipv6_parts)
                
                # TXT record (16) - contains serial number and other info
                elif rtype == 16:
                    txt_offset = 0
                    while txt_offset < len(rdata):
                        txt_len = rdata[txt_offset]
                        txt_offset += 1
                        if txt_offset + txt_len > len(rdata):
                            break
                        txt = rdata[txt_offset:txt_offset + txt_len].decode('utf-8', errors='ignore')
                        txt_offset += txt_len
                        
                        # Parse key=value pairs
                        if '=' in txt:
                            key, value = txt.split('=', 1)
                            if key.lower() == 'sn':
                                camera['serial'] = value.upper()
                                # Derive MAC from serial (Axis serials are MAC addresses)
                                if len(value) == 12 and not camera['mac']:
                                    camera['mac'] = ':'.join(value[i:i+2].upper() for i in range(0, 12, 2))
                
                # SRV record (33) - contains hostname
                elif rtype == 33 and rdlength >= 6:
                    # SRV format: priority(2) + weight(2) + port(2) + target
                    srv_target, _ = AxisMDNSDiscovery.parse_dns_name(data, offset - rdlength + 6)
                    if srv_target:
                        camera['hostname'] = srv_target.replace('.local', '')
            
            # Generate name from serial or hostname
            if camera['serial']:
                camera['name'] = f"axis-{camera['serial'].lower()}"
            elif camera['hostname']:
                camera['name'] = camera['hostname']
            else:
                camera['name'] = source_ip
            
            # Only return if we got meaningful data
            if camera['model'] or camera['serial']:
                return camera
            return None
            
        except Exception as e:
            return None
    
    @staticmethod
    def discover(timeout=5, callback=None, iface_ip=None):
        """
        Discover Axis cameras using mDNS.
        Returns list of dicts with camera info.
        callback(camera_dict) is called for each camera found (optional).

        Tries zeroconf library first (handles Windows quirks), falls back to manual.

        v5.1.1: `iface_ip` pins multicast send + receive to a specific NIC.
        Critical on multi-NIC machines; without it, link-local cameras on
        non-default-route interfaces are invisible. None = legacy (all-NICs).
        """
        # Try using zeroconf library if available (handles all edge cases)
        try:
            return AxisMDNSDiscovery._discover_zeroconf(timeout, callback, iface_ip)
        except ImportError:
            pass
        except Exception:
            pass

        # Fall back to manual mDNS implementation
        return AxisMDNSDiscovery._discover_manual(timeout, callback, iface_ip)

    @staticmethod
    def _discover_zeroconf(timeout=5, callback=None, iface_ip=None):
        """Discover using zeroconf library (pip install zeroconf)"""
        from zeroconf import Zeroconf, ServiceBrowser, ServiceListener
        
        cameras = []
        seen = set()
        
        class AxisListener(ServiceListener):
            def add_service(self, zc, type_, name):
                info = zc.get_service_info(type_, name)
                if info:
                    camera = {
                        'ip': '',
                        'mac': '',
                        'model': '',
                        'serial': '',
                        'name': '',
                        'hostname': info.server.rstrip('.').replace('.local', '') if info.server else '',
                    }
                    
                    # Get IP addresses
                    if info.addresses:
                        import socket
                        camera['ip'] = socket.inet_ntoa(info.addresses[0])
                    
                    # Parse service name for model (e.g., "AXIS P3268-LV._axis-video._tcp.local")
                    if 'AXIS' in name.upper():
                        parts = name.split('._')
                        if parts:
                            model_part = parts[0]
                            if ' - ' in model_part:
                                model_part = model_part.split(' - ')[0]
                            camera['model'] = model_part.strip()
                    
                    # Parse TXT records for serial
                    if info.properties:
                        for key, val in info.properties.items():
                            if isinstance(key, bytes):
                                key = key.decode('utf-8', errors='ignore')
                            if isinstance(val, bytes):
                                val = val.decode('utf-8', errors='ignore')
                            if key.lower() == 'sn':
                                camera['serial'] = val.upper()
                                if len(val) == 12:
                                    camera['mac'] = ':'.join(val[i:i+2].upper() for i in range(0, 12, 2))
                    
                    # Generate name
                    if camera['serial']:
                        camera['name'] = f"axis-{camera['serial'].lower()}"
                    elif camera['hostname']:
                        camera['name'] = camera['hostname']
                    else:
                        camera['name'] = camera['ip']
                    
                    # Dedupe and add
                    key = camera.get('mac') or camera.get('ip')
                    if key and key not in seen and (camera['model'] or camera['serial']):
                        seen.add(key)
                        cameras.append(camera)
                        if callback:
                            callback(camera)
            
            def remove_service(self, zc, type_, name):
                pass
            
            def update_service(self, zc, type_, name):
                pass
        
        # v5.1.1/b6: pin Zeroconf to specific NIC IPs. Accepts str or list so
        # callers can pass [link_local_ip, routable_ip] for multi-IP NICs.
        if iface_ip:
            if isinstance(iface_ip, str):
                _zc_ifaces = [iface_ip]
            else:
                _zc_ifaces = [ip for ip in iface_ip if ip]
            zc = Zeroconf(interfaces=_zc_ifaces) if _zc_ifaces else Zeroconf()
        else:
            zc = Zeroconf()
        listener = AxisListener()
        browsers = []
        
        for service in AxisMDNSDiscovery.SERVICE_TYPES:
            browsers.append(ServiceBrowser(zc, service, listener))
        
        time.sleep(timeout)
        
        for browser in browsers:
            browser.cancel()
        zc.close()
        
        return cameras
    
    @staticmethod
    def _discover_manual(timeout=5, callback=None, iface_ip=None):
        """Manual mDNS discovery (fallback when zeroconf not available)"""
        cameras = []
        seen = set()  # Track by MAC or IP to avoid duplicates
        
        try:
            # Create UDP socket for mDNS
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM, socket.IPPROTO_UDP)
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            
            # On Windows, try SO_EXCLUSIVEADDRUSE = False to allow port sharing
            try:
                sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
            except:
                pass
            
            # Set multicast TTL to 255 (required for mDNS)
            sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_TTL, 255)
            
            # Enable multicast loopback (to see our own queries, helps debugging)
            sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_LOOP, 1)
            
            # Try to bind to mDNS port - may fail if already in use
            bound = False
            try:
                sock.bind(('', AxisMDNSDiscovery.MDNS_PORT))
                bound = True
            except OSError:
                # Port 5353 in use (e.g., Bonjour service) - bind to any port
                sock.bind(('', 0))
            
            # Normalize iface_ip to list (v5.1.0b6 — multi-IP NICs)
            if isinstance(iface_ip, str):
                _mdns_ips = [iface_ip] if iface_ip else []
            elif iface_ip:
                _mdns_ips = [ip for ip in iface_ip if ip]
            else:
                _mdns_ips = []

            # Join multicast group on EACH listed IP — critical for receiving
            # multicast across multi-subnet NICs (link-local cameras' mDNS
            # responses come from 169.254.x.x even when our "main" IP is
            # 192.168.0.x, and Windows requires explicit membership on the
            # logical subnet the traffic is on).
            for jip in (_mdns_ips or ['0.0.0.0']):
                try:
                    mreq = socket.inet_aton(AxisMDNSDiscovery.MDNS_ADDR) + socket.inet_aton(jip)
                    sock.setsockopt(socket.IPPROTO_IP, socket.IP_ADD_MEMBERSHIP, mreq)
                except Exception:
                    pass

            # Pin OUTBOUND multicast send to the FIRST listed IP. Callers put
            # the link-local helper IP first when targeting link-local cams.
            if _mdns_ips:
                try:
                    sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_IF,
                                    socket.inet_aton(_mdns_ips[0]))
                except Exception:
                    pass
            
            sock.settimeout(0.5)
            
            # Send queries for each service type
            for service in AxisMDNSDiscovery.SERVICE_TYPES:
                try:
                    query = AxisMDNSDiscovery.build_mdns_query(service)
                    sock.sendto(query, (AxisMDNSDiscovery.MDNS_ADDR, AxisMDNSDiscovery.MDNS_PORT))
                except Exception as e:
                    pass
            
            # Listen for responses
            end_time = time.time() + timeout
            queries_sent = 1
            while time.time() < end_time:
                try:
                    data, addr = sock.recvfrom(4096)
                    source_ip = addr[0]
                    
                    camera = AxisMDNSDiscovery.parse_mdns_response(data, source_ip)
                    if camera:
                        # Dedupe by MAC or IP
                        key = camera.get('mac') or camera.get('ip')
                        if key and key not in seen:
                            seen.add(key)
                            cameras.append(camera)
                            if callback:
                                callback(camera)
                                
                except socket.timeout:
                    # Send more queries periodically
                    if queries_sent < 3 and time.time() < end_time - 1:
                        for service in AxisMDNSDiscovery.SERVICE_TYPES:
                            try:
                                query = AxisMDNSDiscovery.build_mdns_query(service)
                                sock.sendto(query, (AxisMDNSDiscovery.MDNS_ADDR, AxisMDNSDiscovery.MDNS_PORT))
                            except:
                                pass
                        queries_sent += 1
                except Exception:
                    continue
            
            sock.close()
        except Exception as e:
            print(f"mDNS Discovery error: {e}")
        
        return cameras


# ============================================================================
# SMART DATA ANALYZER
# ============================================================================
class SmartDataAnalyzer:
    """Analyzes data columns to guess what they contain"""
    
    @staticmethod
    def is_ip_address(value):
        """Check if value looks like an IP address"""
        pattern = r'^(\d{1,3}\.){3}\d{1,3}$'
        if re.match(pattern, value):
            parts = value.split('.')
            return all(0 <= int(p) <= 255 for p in parts)
        return False
    
    @staticmethod
    def is_subnet_mask(value):
        """Check if value looks like a subnet mask (255.x.x.x)"""
        if not SmartDataAnalyzer.is_ip_address(value):
            return False
        return value.startswith('255.')
    
    @staticmethod
    def is_likely_gateway(value):
        """Check if value looks like a gateway (ends in .1, .254, etc.)"""
        if not SmartDataAnalyzer.is_ip_address(value):
            return False
        last_octet = int(value.split('.')[-1])
        return last_octet in [1, 2, 254]
    
    @staticmethod
    def is_mac_address(value):
        """Check if value looks like a MAC address"""
        value = value.upper().strip()
        if re.match(r'^([0-9A-F]{2}:){5}[0-9A-F]{2}$', value):
            return True
        if re.match(r'^([0-9A-F]{2}-){5}[0-9A-F]{2}$', value):
            return True
        if re.match(r'^[0-9A-F]{12}$', value):
            return True
        return False
    
    @staticmethod
    def is_model(value):
        """Check if value looks like an Axis model"""
        value = value.upper().strip()
        if re.match(r'^[PMQVFAT]\d{4}', value):
            return True
        if 'AXIS' in value:
            return True
        return False
    
    @staticmethod
    def find_repeated_ips(values):
        """Find IPs that repeat - likely gateways"""
        ip_counts = {}
        for v in values:
            v = v.strip()
            if SmartDataAnalyzer.is_ip_address(v):
                ip_counts[v] = ip_counts.get(v, 0) + 1
        
        # If any IP appears more than once, it's likely a gateway
        repeated = [ip for ip, count in ip_counts.items() if count > 1]
        return repeated
    
    @staticmethod
    def guess_column_type(values, all_columns_data=None):
        """Guess what type of data a column contains"""
        non_empty = [v.strip() for v in values if v.strip()]
        if not non_empty:
            return 'unknown', 0
        
        total = len(non_empty)
        
        # Check for subnet first (most specific: 255.x.x.x)
        subnet_count = sum(1 for v in non_empty if SmartDataAnalyzer.is_subnet_mask(v))
        if subnet_count > total * 0.5:
            return 'subnet', subnet_count / total
        
        # Check for repeated IPs (strong gateway indicator)
        repeated_ips = SmartDataAnalyzer.find_repeated_ips(non_empty)
        if repeated_ips:
            repeated_count = sum(1 for v in non_empty if v.strip() in repeated_ips)
            if repeated_count > total * 0.5:
                return 'gateway', repeated_count / total
        
        # Check for gateway pattern (ends in .1, .254)
        gateway_count = sum(1 for v in non_empty if SmartDataAnalyzer.is_likely_gateway(v))
        if gateway_count > total * 0.7:
            return 'gateway', gateway_count / total
        
        # Check for MAC address
        mac_count = sum(1 for v in non_empty if SmartDataAnalyzer.is_mac_address(v))
        if mac_count > total * 0.5:
            return 'mac', mac_count / total
        
        # Check for regular IP (not subnet, not gateway)
        ip_count = sum(1 for v in non_empty if SmartDataAnalyzer.is_ip_address(v))
        if ip_count > total * 0.7:
            if subnet_count == 0 and gateway_count < total * 0.3:
                return 'ip', ip_count / total
        
        # Check for model (Axis model patterns)
        model_count = sum(1 for v in non_empty if SmartDataAnalyzer.is_model(v))
        if model_count > total * 0.3:
            return 'model', model_count / total
        
        # Check for small integers (1-3 digits, likely row numbers, phase, DI, port)
        small_int_count = sum(1 for v in non_empty if re.match(r'^\d{1,3}$', v))
        if small_int_count > total * 0.5:
            return 'unknown', small_int_count / total
        
        # Check for switch-like names (contain "sw", "switch", "acc", etc.)
        switch_count = sum(1 for v in non_empty if re.search(
            r'(sw\d|switch|acc[- ]|dist[- ]|core[- ]|mdf|idf)', v, re.IGNORECASE))
        if switch_count > total * 0.3:
            return 'unknown', switch_count / total
        
        # Check for rack-like names (contain "rack", "room", "zone", "closet", "mdf")
        rack_count = sum(1 for v in non_empty if re.search(
            r'(rack|room|zone|closet|mdf|idf|cabinet|row)', v, re.IGNORECASE))
        if rack_count > total * 0.3:
            return 'unknown', rack_count / total
        
        # Check for port patterns (Gi1/0/1, Fa0/1, ge-0/0/1, etc.)
        port_count = sum(1 for v in non_empty if re.match(
            r'^(Gi|Fa|Te|Eth|ge-|xe-|et-)', v, re.IGNORECASE))
        if port_count > total * 0.3:
            return 'unknown', port_count / total
        
        # Default to name - long text with mixed chars is most likely camera name
        return 'name', 0.5
    
    # Header keywords to field mapping
    HEADER_MAP = {
        'name': 'name', 'camera': 'name', 'camera name': 'name', 'camera_name': 'name',
        'cam': 'name', 'description': 'name',
        'ip': 'ip', 'ip address': 'ip', 'ip_address': 'ip', 'ipaddress': 'ip', 'address': 'ip',
        'gateway': 'gateway', 'default gateway': 'gateway', 'router': 'gateway', 
        'broadcast/router': 'gateway', 'broadcast router': 'gateway',
        'broadcast/router/gateway': 'gateway', 'broadcast router gateway': 'gateway',
        'default router': 'gateway', 'defaultrouter': 'gateway',
        'subnet': 'subnet', 'subnet mask': 'subnet', 'subnetmask': 'subnet', 'mask': 'subnet',
        'netmask': 'subnet', 'subnet_mask': 'subnet',
        'model': 'model', 'camera model': 'model', 'type': 'model',
        'mac': 'mac', 'mac address': 'mac', 'mac_address': 'mac', 'macaddress': 'mac',
        'serial': 'serial', 'serial number': 'serial', 'serialnumber': 'serial',
        'rack': 'rack', 'rack location': 'rack', 'rack_location': 'rack',
        'switch': 'switch', 'switch name': 'switch', 'switch_name': 'switch',
        'port': 'port', 'switch port': 'port', 'switch_port': 'port', 'switchport': 'port',
        'new ip': 'new_ip', 'new_ip': 'new_ip', 'target ip': 'new_ip',
        # Common spreadsheet columns to skip
        'number': 'unknown', 'num': 'unknown', '#': 'unknown',
        'phase': 'unknown', 'phase/rom': 'unknown', 'phase rom': 'unknown', 'rom': 'unknown',
        'di': 'unknown', 'di#': 'unknown', 'di #': 'unknown',
        'vlan': 'unknown', 'notes': 'unknown', 'comments': 'unknown', 'location': 'unknown',
    }
    
    @staticmethod
    def detect_header_row(row):
        """Check if a row looks like a header. Returns field mapping dict or None."""
        matches = {}
        for col_idx, val in enumerate(row):
            clean = val.strip().strip('#').strip().lower()
            # Remove common punctuation and normalize whitespace
            clean = re.sub(r'[:/\n\r]', ' ', clean).strip()
            clean = re.sub(r'\s+', ' ', clean)
            # Try exact match first
            if clean in SmartDataAnalyzer.HEADER_MAP:
                matches[col_idx] = SmartDataAnalyzer.HEADER_MAP[clean]
                continue
            # Try partial/keyword match
            for keyword, field in SmartDataAnalyzer.HEADER_MAP.items():
                if keyword in clean or clean in keyword:
                    matches[col_idx] = field
                    break
            # If still no match, check individual words
            if col_idx not in matches:
                words = clean.split()
                for word in words:
                    if word in SmartDataAnalyzer.HEADER_MAP:
                        matches[col_idx] = SmartDataAnalyzer.HEADER_MAP[word]
                        break
        
        # If we matched 2+ columns including IP, it's a header row
        if len(matches) >= 2 and 'ip' in matches.values():
            return matches
        return None
    
    @staticmethod
    def analyze_data(rows):
        """
        Analyze rows of data and return column mapping.
        Returns dict: {column_index: {'type': str, 'confidence': float, 'sample': str}}
        """
        if not rows:
            return {}
        
        # Check first row for headers
        header_map = SmartDataAnalyzer.detect_header_row(rows[0])
        if header_map:
            # First row is headers - use header mapping and skip header row
            rows = rows[1:]  # NOTE: modifies local reference only
            column_types = {}
            for col_idx in range(max(len(rows[0]) if rows else 0, len(header_map))):
                field = header_map.get(col_idx, 'unknown')
                # Skip non-camera fields. v5.3.0: switch + port are camera
                # fields now — the port map needs them.
                if field in ('rack', 'unknown'):
                    field = 'unknown'
                sample = rows[0][col_idx] if rows and col_idx < len(rows[0]) else ''
                column_types[col_idx] = {
                    'type': field,
                    'confidence': 1.0,
                    'sample': sample
                }
            return column_types
        
        num_cols = max(len(row) for row in rows)
        
        # First pass: collect all column data
        all_columns = {}
        for col_idx in range(num_cols):
            all_columns[col_idx] = [row[col_idx] if col_idx < len(row) else '' for row in rows]
        
        # Second pass: analyze each column with awareness of other columns
        column_types = {}
        assigned_types = set()
        
        for col_idx in range(num_cols):
            values = all_columns[col_idx]
            col_type, confidence = SmartDataAnalyzer.guess_column_type(values, all_columns)
            
            # Skip non-camera fields (v5.3.0: switch / port are kept)
            if col_type in ('rack',):
                col_type = 'unknown'
            
            # Avoid duplicate assignments (prefer first match)
            if col_type in assigned_types and col_type in ['ip', 'gateway', 'subnet']:
                # Check if this might be new_ip
                if col_type == 'ip':
                    col_type = 'new_ip'
                else:
                    col_type = 'unknown'
            
            if col_type != 'unknown':
                assigned_types.add(col_type)
            
            column_types[col_idx] = {
                'type': col_type,
                'confidence': confidence,
                'sample': values[0] if values else ''
            }
        
        # Promote first small-integer 'unknown' column to 'number' (camera ID for hostname)
        if 'number' not in assigned_types:
            for col_idx in range(num_cols):
                if column_types[col_idx]['type'] == 'unknown':
                    values = [v.strip() for v in all_columns[col_idx] if v.strip()]
                    int_count = sum(1 for v in values if re.match(r'^\d+$', v))
                    if values and int_count > len(values) * 0.5:
                        column_types[col_idx]['type'] = 'number'
                        break  # Only the first one
        
        return column_types


# ============================================================================
# SMART IMPORT DIALOG
# ============================================================================
class SmartImportDialog(tk.Toplevel):
    """Dialog for importing data with smart column detection"""
    
    def __init__(self, parent, initial_data=None):
        super().__init__(parent)
        self.title("Smart Import")
        self.result = None
        self.transient(parent)
        self.grab_set()
        
        # Center on PARENT monitor (not monitor 1) — multi-monitor fix 2026-04-30.
        # Use _center_on_parent which uses parent.winfo_rootx/y to track which
        # screen the parent is on. winfo_screenwidth() is the PRIMARY screen,
        # not the screen that contains parent.
        _center_on_parent(self, parent, 1400, 800)
        
        self.rows = []
        self.column_mappings = {}
        
        frame = ttk.Frame(self, padding="15")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Instructions
        ttk.Label(frame, text="Smart Import - Paste or Load Camera Data", 
                 font=('Helvetica', 14, 'bold')).pack(anchor=tk.W)
        ttk.Label(frame, text="Paste data below or load from file. Columns are auto-detected.", 
                 font=('Helvetica', 10), foreground='gray').pack(anchor=tk.W, pady=(0, 10))
        
        # Text area for pasting
        paste_frame = ttk.LabelFrame(frame, text="Paste Data Here (CSV, tab-separated, or any format)", padding="5")
        paste_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        self.paste_text = scrolledtext.ScrolledText(paste_frame, font=('Courier', 10), height=10)
        self.paste_text.pack(fill=tk.BOTH, expand=True)
        
        # Right-click context menu for paste area
        self.context_menu = tk.Menu(self.paste_text, tearoff=0)
        self.context_menu.add_command(label="Paste", command=self._paste)
        self.context_menu.add_command(label="Select All", command=lambda: self.paste_text.tag_add('sel', '1.0', 'end'))
        self.context_menu.add_command(label="Clear", command=lambda: self.paste_text.delete('1.0', tk.END))
        self.context_menu.add_separator()
        self.context_menu.add_command(label="Paste & Analyze", command=self._paste_and_analyze)
        self.paste_text.bind("<Button-3>", self._show_context_menu)
        
        if initial_data:
            self.paste_text.insert('1.0', initial_data)
        
        # Buttons for paste area
        paste_btn_frame = ttk.Frame(paste_frame)
        paste_btn_frame.pack(fill=tk.X, pady=(5, 0))
        ttk.Button(paste_btn_frame, text="📁 Load from File", command=self.load_file).pack(side=tk.LEFT, padx=2)
        ttk.Button(paste_btn_frame, text="🔍 Analyze Data", command=self.analyze_data).pack(side=tk.LEFT, padx=2)
        ttk.Button(paste_btn_frame, text="📋 Paste from Clipboard", command=self.paste_clipboard).pack(side=tk.LEFT, padx=2)
        
        # Column mapping area - scrollable for wide data
        mapping_outer = ttk.LabelFrame(frame, text="Column Mapping (click to change)", padding="10")
        mapping_outer.pack(fill=tk.X, pady=(0, 10))
        
        mapping_canvas = tk.Canvas(mapping_outer, height=90)
        mapping_scroll = ttk.Scrollbar(mapping_outer, orient='horizontal', command=mapping_canvas.xview)
        self.mapping_container = ttk.Frame(mapping_canvas)
        
        self.mapping_container.bind("<Configure>", lambda e: mapping_canvas.configure(scrollregion=mapping_canvas.bbox("all")))
        mapping_canvas.create_window((0, 0), window=self.mapping_container, anchor='nw')
        mapping_canvas.configure(xscrollcommand=mapping_scroll.set)
        
        mapping_canvas.pack(fill=tk.X, expand=True)
        mapping_scroll.pack(fill=tk.X)
        
        self.mapping_label = ttk.Label(mapping_outer, text="Paste data above and click 'Analyze Data'", 
                                       foreground='gray')
        self.mapping_label.pack()
        
        # Preview area
        preview_frame = ttk.LabelFrame(frame, text="Preview (first 5 rows)", padding="5")
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        columns = ('number', 'name', 'ip', 'gateway', 'subnet', 'model', 'mac')
        self.preview_tree = ttk.Treeview(preview_frame, columns=columns, show='headings', height=5)
        for col in columns:
            heading = '#' if col == 'number' else ('MAC' if col == 'mac' else col.title())
            self.preview_tree.heading(col, text=heading)
            if col == 'number':
                width = 50
            elif col == 'mac':
                width = 140
            else:
                width = 120
            self.preview_tree.column(col, width=width)
        self.preview_tree.pack(fill=tk.BOTH, expand=True)
        
        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X)
        ttk.Button(btn_frame, text="✓ Import Cameras", command=self.do_import).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.cancel).pack(side=tk.RIGHT)
        
        self.wait_window(self)
    
    def _show_context_menu(self, event):
        self.context_menu.tk_popup(event.x_root, event.y_root)
    
    def _paste(self):
        try:
            clipboard = self.clipboard_get()
            self.paste_text.insert(tk.INSERT, clipboard)
        except:
            pass
    
    def _paste_and_analyze(self):
        try:
            clipboard = self.clipboard_get()
            self.paste_text.delete('1.0', tk.END)
            self.paste_text.insert('1.0', clipboard)
            self.analyze_data()
        except:
            pass
    
    def paste_clipboard(self):
        try:
            clipboard = self.clipboard_get()
            self.paste_text.delete('1.0', tk.END)
            self.paste_text.insert('1.0', clipboard)
            self.analyze_data()
        except:
            messagebox.showwarning("Clipboard", "Nothing in clipboard or unable to paste")
    
    def load_file(self):
        filepath = filedialog.askopenfilename(
            title="Load Data File",
            filetypes=[("All Supported", "*.csv *.txt *.tsv"), ("CSV Files", "*.csv"), 
                      ("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if filepath:
            try:
                with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                    self.paste_text.delete('1.0', tk.END)
                    self.paste_text.insert('1.0', f.read())
                self.analyze_data()
            except Exception as e:
                messagebox.showerror("Error", f"Could not load file: {e}")
    
    def parse_data(self):
        """Parse the pasted data into rows"""
        text = self.paste_text.get('1.0', tk.END).strip()
        if not text:
            return []
        
        rows = []
        for line in text.split('\n'):
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            
            # Try different delimiters
            if '\t' in line:
                parts = line.split('\t')
            elif ',' in line:
                parts = line.split(',')
            elif ';' in line:
                parts = line.split(';')
            else:
                parts = line.split()
            
            parts = [p.strip() for p in parts]
            if parts:
                rows.append(parts)
        
        return rows
    
    def analyze_data(self):
        """Analyze the pasted data and show column mappings"""
        self.rows = self.parse_data()
        
        if not self.rows:
            messagebox.showinfo("No Data", "No valid data found. Please paste some camera data.")
            return
        
        # Check if first row is a header and strip it
        header_map = SmartDataAnalyzer.detect_header_row(self.rows[0])
        if header_map:
            self.rows = self.rows[1:]
            if not self.rows:
                messagebox.showinfo("No Data", "Only found a header row, no camera data.")
                return
        
        # Analyze columns
        analysis = SmartDataAnalyzer.analyze_data(self.rows if not header_map else self.rows)
        # If header was detected, use that mapping instead
        if header_map:
            for col_idx, field in header_map.items():
                if field in ('rack', 'unknown'):
                    field = 'unknown'
                sample = self.rows[0][col_idx] if col_idx < len(self.rows[0]) else ''
                analysis[col_idx] = {'type': field, 'confidence': 1.0, 'sample': sample}
        
        # Clear existing mapping widgets
        for widget in self.mapping_container.winfo_children():
            widget.destroy()
        self.mapping_label.pack_forget()
        
        # Create mapping dropdowns
        field_options = ['(skip)', 'number', 'name', 'ip', 'gateway', 'subnet', 'model', 'mac', 'serial', 'new_ip',
                         'switch', 'port']
        self.column_vars = []
        
        num_cols = max(len(row) for row in self.rows)
        
        for col_idx in range(min(num_cols, 20)):  # Support up to 20 columns
            col_frame = ttk.Frame(self.mapping_container)
            col_frame.pack(side=tk.LEFT, padx=5, pady=5)
            
            # Sample value
            sample = self.rows[0][col_idx] if col_idx < len(self.rows[0]) else ''
            if len(sample) > 15:
                sample = sample[:15] + '...'
            ttk.Label(col_frame, text=f"Col {col_idx + 1}", font=('Helvetica', 9, 'bold')).pack()
            ttk.Label(col_frame, text=f'"{sample}"', font=('Courier', 8), foreground='gray').pack()
            
            # Dropdown
            var = tk.StringVar()
            guess = analysis.get(col_idx, {}).get('type', 'name')
            if guess == 'unknown':
                guess = '(skip)'
            var.set(guess)
            self.column_vars.append(var)
            
            combo = ttk.Combobox(col_frame, textvariable=var, values=field_options, width=10, state='readonly')
            combo.pack()
            combo.bind('<<ComboboxSelected>>', lambda e: self.update_preview())
        
        # Show confidence note
        ttk.Label(self.mapping_container, 
                 text=f"\n✓ Analyzed {len(self.rows)} rows", 
                 foreground='green').pack(side=tk.LEFT, padx=20)
        
        self.update_preview()
    
    def update_preview(self):
        """Update the preview based on current mappings"""
        self.preview_tree.delete(*self.preview_tree.get_children())
        
        if not self.rows or not hasattr(self, 'column_vars'):
            return
        
        # Build mapping
        self.column_mappings = {}
        for idx, var in enumerate(self.column_vars):
            field = var.get()
            if field != '(skip)':
                self.column_mappings[field] = idx
        
        # Show preview
        for row in self.rows[:5]:
            preview_row = []
            for field in ['number', 'name', 'ip', 'gateway', 'subnet', 'model', 'mac']:
                if field in self.column_mappings:
                    col_idx = self.column_mappings[field]
                    value = row[col_idx] if col_idx < len(row) else ''
                else:
                    value = ''
                preview_row.append(value)
            self.preview_tree.insert('', 'end', values=preview_row)
    
    def do_import(self):
        """Import the data with current mappings"""
        if not self.rows:
            messagebox.showwarning("No Data", "No data to import")
            return
        
        if 'ip' not in self.column_mappings:
            messagebox.showwarning("Missing IP", "You must map at least an IP Address column")
            return
        
        cameras = []
        for i, row in enumerate(self.rows, start=1):
            cam = {'processed': False}
            
            for field, col_idx in self.column_mappings.items():
                if col_idx < len(row):
                    value = row[col_idx].strip()
                    if value:
                        if field == 'mac':
                            value = value.upper()
                        cam[field] = value
            
            # Default number to sequential if not mapped
            if 'number' not in cam:
                cam['number'] = str(i)
            
            # Name logic:
            # - If CSV gave a name, use it
            # - If CSV gave a number and serial exists, name = {number}-axis-{serial}
            # - If CSV gave a number but no serial, name = {number}
            # - Otherwise name = IP
            if 'name' not in cam:
                if cam.get('serial'):
                    cam['name'] = f"{cam['number']}-axis-{cam['serial'].lower()}"
                elif cam.get('number'):
                    cam['name'] = cam['number']
                elif cam.get('ip'):
                    cam['name'] = cam['ip']
            
            if cam.get('ip'):
                cameras.append(cam)
        
        self.result = cameras
        self.destroy()
    
    def cancel(self):
        self.result = None
        self.destroy()


# ============================================================================
# DISCOVERY RESULTS DIALOG
# ============================================================================
class DiscoveryResultsDialog(tk.Toplevel):
    """Dialog to show discovered cameras and select which to add"""
    
    def __init__(self, parent, cameras, settings=None):
        super().__init__(parent)
        self.title("Discovered Cameras")
        self.result = None
        self.transient(parent)
        self.grab_set()
        _center_on_parent(self, parent, 950, 600)
        self.settings = settings
        
        self.cameras = cameras
        
        frame = ttk.Frame(self, padding="15")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Header
        header = ttk.Frame(frame)
        header.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(header, text=f"Found {len(cameras)} Axis Camera(s)", 
                 font=('Helvetica', 14, 'bold')).pack(side=tk.LEFT)
        
        # Option to get more details with password
        detail_frame = ttk.Frame(header)
        detail_frame.pack(side=tk.RIGHT)
        ttk.Label(detail_frame, text="Password (optional):").pack(side=tk.LEFT, padx=(0, 5))
        self.password_var = tk.StringVar()
        pwd_entry = ttk.Entry(detail_frame, textvariable=self.password_var, show="*", width=15)
        pwd_entry.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(detail_frame, text="🔍 Get Details", command=self.fetch_details).pack(side=tk.LEFT)
        ToolTip(pwd_entry, "Enter password to fetch DHCP status, gateway, subnet from cameras")
        
        ttk.Label(frame, text="Click checkboxes to select • Double-click name to edit • Enter password above for more details", 
                 foreground='gray').pack(anchor=tk.W, pady=(0, 10))
        
        # Treeview container
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # Treeview with checkboxes
        columns = ('select', 'ip', 'mac', 'model', 'serial', 'dhcp', 'gateway', 'name')
        self.tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=15)
        
        self.tree.heading('select', text='Add')
        self.tree.heading('ip', text='IP Address')
        self.tree.heading('mac', text='MAC Address')
        self.tree.heading('model', text='Model')
        self.tree.heading('serial', text='Serial')
        self.tree.heading('dhcp', text='DHCP')
        self.tree.heading('gateway', text='Gateway')
        self.tree.heading('name', text='Name')
        
        self.tree.column('select', width=40, anchor='center')
        self.tree.column('ip', width=110)
        self.tree.column('mac', width=130)
        self.tree.column('model', width=100)
        self.tree.column('serial', width=120)
        self.tree.column('dhcp', width=50, anchor='center')
        self.tree.column('gateway', width=100)
        self.tree.column('name', width=130)
        
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Populate tree
        self.check_vars = {}
        for i, cam in enumerate(cameras):
            self.check_vars[i] = True  # All selected by default
            self.tree.insert('', 'end', iid=str(i), values=(
                '☑' if self.check_vars[i] else '☐',
                cam.get('ip', ''),
                cam.get('mac', ''),
                cam.get('model', ''),
                cam.get('serial', ''),
                cam.get('dhcp', '?'),
                cam.get('gateway', ''),
                cam.get('name', '')
            ))
        
        self.tree.bind('<Button-1>', self.on_click)
        self.tree.bind('<Double-1>', self.on_double_click)
        
        # Buttons at bottom
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(btn_frame, text="☑ Select All", command=self.select_all).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="☐ Select None", command=self.select_none).pack(side=tk.LEFT, padx=2)
        
        # Big add button
        add_btn = tk.Button(btn_frame, text="✓ Add Selected to Camera List", 
                           command=self.add_selected, bg='#4CAF50', fg='white',
                           font=('Helvetica', 10, 'bold'), padx=20)
        add_btn.pack(side=tk.RIGHT, padx=5)
        
        ttk.Button(btn_frame, text="Cancel", command=self.cancel).pack(side=tk.RIGHT, padx=2)
        
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.wait_window(self)
    
    def fetch_details(self):
        """Fetch ALL details from cameras using password"""
        password = self.password_var.get()
        if not password:
            messagebox.showinfo("Password Required", "Enter a password to fetch camera details")
            return
        
        for i, cam in enumerate(self.cameras):
            ip = cam.get('ip', '')
            if not ip:
                continue
            
            try:
                auth = HTTPDigestAuth("root", password)
                
                # Get model via basicdeviceinfo (try with auth)
                try:
                    r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                        json={"apiVersion": "1.0", "method": "getAllProperties"},
                        auth=auth, timeout=3)
                    if r.status_code == 200:
                        data = r.json()
                        if 'data' in data and 'propertyList' in data['data']:
                            props = data['data']['propertyList']
                            cam['model'] = props.get('ProdFullName', props.get('ProdShortName', cam.get('model', '')))
                            if not cam.get('serial'):
                                cam['serial'] = props.get('SerialNumber', '')
                except:
                    pass
                
                # Fallback model from Brand.ProdFullName
                if not cam.get('model') or cam['model'] == '(Auth Required)':
                    try:
                        r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                            params={"action": "list", "group": "Brand"},
                            auth=auth, timeout=3)
                        if r.status_code == 200:
                            for line in r.text.split('\n'):
                                if 'ProdFullName=' in line:
                                    cam['model'] = line.split('=', 1)[1].strip()
                    except:
                        pass
                
                # Get network info (gateway, subnet, DHCP)
                r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                    params={"action": "list", "group": "Network"},
                    auth=auth, timeout=3)
                
                if r.status_code == 200:
                    for line in r.text.split('\n'):
                        line = line.strip()
                        if '=' not in line:
                            continue
                        if 'Network.eth0.DefaultRouter=' in line:
                            cam['gateway'] = line.split('=', 1)[1].strip()
                        elif 'Network.eth0.SubnetMask=' in line:
                            cam['subnet'] = line.split('=', 1)[1].strip()
                        elif 'Network.eth0.BootProto=' in line or 'Network.BootProto=' in line:
                            proto = line.split('=', 1)[1].strip().lower()
                            cam['dhcp'] = 'Yes' if proto == 'dhcp' else 'No'
                
                # Get serial if still missing
                if not cam.get('serial'):
                    try:
                        r2 = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                            params={"action": "list", "group": "Properties.System.SerialNumber"},
                            auth=auth, timeout=3)
                        if r2.status_code == 200:
                            for line in r2.text.split('\n'):
                                if 'SerialNumber=' in line:
                                    cam['serial'] = line.split('=', 1)[1].strip()
                    except:
                        pass
                
                # Derive MAC from serial
                if cam.get('serial') and len(cam['serial']) == 12 and not cam.get('mac'):
                    cam['mac'] = ':'.join(cam['serial'][j:j+2] for j in range(0, 12, 2))
                
                # Update tree row
                values = list(self.tree.item(str(i), 'values'))
                values[2] = cam.get('mac', '')       # MAC
                values[3] = cam.get('model', '')      # Model
                values[4] = cam.get('serial', '')     # Serial
                values[5] = cam.get('dhcp', '?')      # DHCP
                values[6] = cam.get('gateway', '')    # Gateway
                self.tree.item(str(i), values=values)
                
            except Exception as e:
                pass
        
        messagebox.showinfo("Done", "Finished fetching camera details")
    
    def on_click(self, event):
        """Toggle checkbox on click"""
        region = self.tree.identify_region(event.x, event.y)
        if region == 'cell':
            col = self.tree.identify_column(event.x)
            if col == '#1':  # Select column
                item = self.tree.identify_row(event.y)
                if item:
                    idx = int(item)
                    self.check_vars[idx] = not self.check_vars[idx]
                    values = list(self.tree.item(item, 'values'))
                    values[0] = '☑' if self.check_vars[idx] else '☐'
                    self.tree.item(item, values=values)
    
    def on_double_click(self, event):
        """Edit camera name on double-click"""
        col = self.tree.identify_column(event.x)
        item = self.tree.identify_row(event.y)
        if item and col == '#8':  # Name column
            idx = int(item)
            cam = self.cameras[idx]
            
            new_name = simpledialog.askstring("Edit Name", 
                f"Camera name for {cam.get('ip', '')}:",
                initialvalue=cam.get('name', ''),
                parent=self)
            if new_name:
                self.cameras[idx]['name'] = new_name
                values = list(self.tree.item(item, 'values'))
                values[7] = new_name
                self.tree.item(item, values=values)
    
    def select_all(self):
        for i in range(len(self.cameras)):
            self.check_vars[i] = True
            values = list(self.tree.item(str(i), 'values'))
            values[0] = '☑'
            self.tree.item(str(i), values=values)
    
    def select_none(self):
        for i in range(len(self.cameras)):
            self.check_vars[i] = False
            values = list(self.tree.item(str(i), 'values'))
            values[0] = '☐'
            self.tree.item(str(i), values=values)
    
    def add_selected(self):
        self.result = [self.cameras[i] for i in range(len(self.cameras)) if self.check_vars.get(i)]
        if not self.result:
            messagebox.showinfo("None Selected", "Please select at least one camera to add")
            return
        self.destroy()
    
    def cancel(self):
        self.result = None
        self.destroy()


# ============================================================================
# HELPER DIALOGS
# ============================================================================
class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tooltip = None
        self.widget.bind("<Enter>", self.show)
        self.widget.bind("<Leave>", self.hide)
        
    def show(self, event=None):
        x = self.widget.winfo_rootx() + 25
        y = self.widget.winfo_rooty() + 25
        self.tooltip = tk.Toplevel(self.widget)
        self.tooltip.wm_overrideredirect(True)
        self.tooltip.wm_geometry(f"+{x}+{y}")
        label = ttk.Label(self.tooltip, text=self.text, background="#ffffe0", 
                         relief="solid", borderwidth=1, padding=(5, 2))
        label.pack()
        
    def hide(self, event=None):
        if self.tooltip:
            self.tooltip.destroy()
            self.tooltip = None


def _center_on_parent(dialog, parent, width, height):
    """Center a dialog on its parent window. Works across multiple monitors.
    The width/height args act as MINIMUM sizes — if the dialog's content
    requests more space (likely under DPI scaling), the dialog grows so
    nothing is cut off. Also clamps to virtual-desktop bounds so dialogs
    follow the parent across monitors instead of snapping home to monitor 1
    (b13 fix — the previous clamp used winfo_screenwidth which on Windows
    Tk returns the PRIMARY monitor's width, yanking every popup back to
    monitor 1 even when the parent toolkit window was on monitor 2)."""
    parent.update_idletasks()
    dialog.update_idletasks()
    req_w = dialog.winfo_reqwidth()
    req_h = dialog.winfo_reqheight()
    width = max(width, req_w) if width > 0 else req_w
    height = max(height, req_h) if height > 0 else req_h
    # Virtual desktop bounds span all monitors on Windows Tk; primary-only
    # screenwidth/height was the bug.
    vx = dialog.winfo_vrootx()
    vy = dialog.winfo_vrooty()
    vw = dialog.winfo_vrootwidth()
    vh = dialog.winfo_vrootheight()
    # Cap dialog to the smallest single monitor so it can't be wider than any
    # one display — using primary monitor as a sane proxy.
    sw_one = dialog.winfo_screenwidth()
    sh_one = dialog.winfo_screenheight()
    width = min(width, sw_one - 40)
    height = min(height, sh_one - 80)
    # Center on parent's actual position on its actual monitor.
    px = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
    py = parent.winfo_rooty() + (parent.winfo_height() - height) // 2
    # Clamp to the FULL virtual desktop, not just the primary monitor.
    px = max(vx, min(px, vx + vw - width))
    py = max(vy, min(py, vy + vh - height))
    dialog.geometry(f"{width}x{height}+{px}+{py}")
    dialog.minsize(width, height)


class PasswordDialog(tk.Toplevel):
    def __init__(self, parent, title="Enter Password", prompt="Password:"):
        super().__init__(parent)
        self.title(title)
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)

        frame = ttk.Frame(self, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frame, text=prompt, font=('Helvetica', 12), wraplength=520, justify=tk.LEFT).pack(anchor=tk.W, fill=tk.X)

        pwd_frame = ttk.Frame(frame)
        pwd_frame.pack(fill=tk.X, pady=(8, 14))
        self.password_var = tk.StringVar()
        self.show_password = tk.BooleanVar(value=False)
        self.pwd_entry = ttk.Entry(pwd_frame, textvariable=self.password_var, show="*", width=30, font=('Helvetica', 12))
        self.pwd_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2)
        ttk.Checkbutton(pwd_frame, text="Show", variable=self.show_password,
                       command=self.toggle_show).pack(side=tk.LEFT, padx=(8, 0))

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(4, 0))
        ttk.Button(btn_frame, text="OK", command=self.ok, width=10).pack(side=tk.RIGHT, padx=(8, 0))
        ttk.Button(btn_frame, text="Cancel", command=self.cancel, width=10).pack(side=tk.RIGHT)
        # Center AFTER widgets are packed so winfo_reqwidth includes content
        _center_on_parent(self, parent, 480, 220)
        
        self.pwd_entry.bind("<Return>", lambda e: self.ok())
        self.bind("<Escape>", lambda e: self.cancel())
        self.after(10, self._set_focus)
        self.wait_window(self)
    
    def _set_focus(self):
        self.pwd_entry.focus_force()
        
    def toggle_show(self):
        self.pwd_entry.config(show="" if self.show_password.get() else "*")
    
    def ok(self):
        self.result = self.password_var.get()
        self.destroy()
    
    def cancel(self):
        self.result = None
        self.destroy()


class WarningDialog(tk.Toplevel):
    """Warning dialog with 'Don't show again' option"""
    def __init__(self, parent, title, message, setting_key=None, settings_manager=None):
        super().__init__(parent)
        self.title(title)
        self.result = False
        self.transient(parent)
        self.grab_set()
        _center_on_parent(self, parent, 550, 430)
        self.setting_key = setting_key
        self.settings_manager = settings_manager
        
        frame = ttk.Frame(self, padding="25")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Warning icon and message
        msg_frame = ttk.Frame(frame)
        msg_frame.pack(fill=tk.X, pady=(0, 20))
        ttk.Label(msg_frame, text="⚠️", font=('Helvetica', 36)).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Label(msg_frame, text=message, font=('Helvetica', 11), wraplength=420, justify=tk.LEFT).pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # Don't show again checkbox
        self.dont_show_var = tk.BooleanVar(value=False)
        if setting_key:
            ttk.Checkbutton(frame, text="Don't show this message again", variable=self.dont_show_var).pack(pady=(0, 15))
        
        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack()
        ttk.Button(btn_frame, text="Continue", command=self.on_continue).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.on_cancel).pack(side=tk.LEFT, padx=5)
        
        self.wait_window(self)
    
    def on_continue(self):
        if self.setting_key and self.dont_show_var.get() and self.settings_manager:
            self.settings_manager.set('warnings', self.setting_key, 'false')
        self.result = True
        self.destroy()
    
    def on_cancel(self):
        self.result = False
        self.destroy()


class ContinueDialog(tk.Toplevel):
    """Dialog shown between camera programming with preview"""
    def __init__(self, parent, message, next_camera=None, next_model=None, image_data=None):
        super().__init__(parent)
        self.title("Camera Complete")
        self.result = False
        self.transient(parent)
        self.grab_set()
        self.preview_image = None

        frame = ttk.Frame(self, padding="15")
        frame.pack(fill=tk.BOTH, expand=True)

        # Top section with message and image side by side
        top_frame = ttk.Frame(frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))

        info_frame = ttk.Frame(top_frame)
        info_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ttk.Label(info_frame, text="✓ " + message, font=('Helvetica', 12, 'bold'), foreground='green').pack(anchor=tk.W)

        if image_data and HAS_PIL:
            try:
                img = Image.open(BytesIO(image_data))
                img.thumbnail((240, 180), Image.Resampling.LANCZOS)
                self.preview_image = ImageTk.PhotoImage(img)
                preview_frame = ttk.LabelFrame(top_frame, text="Preview", padding="3")
                preview_frame.pack(side=tk.RIGHT, padx=(10, 0))
                ttk.Label(preview_frame, image=self.preview_image).pack()
            except: pass

        if next_camera:
            ttk.Separator(frame, orient='horizontal').pack(fill=tk.X, pady=5)
            ttk.Label(frame, text="NEXT CAMERA:", font=('Helvetica', 11, 'bold')).pack()
            ttk.Label(frame, text=next_camera, font=('Courier', 22, 'bold')).pack(pady=(3, 3))
            if next_model:
                ttk.Label(frame, text=next_model, font=('Courier', 16, 'bold')).pack(pady=(0, 5))

        ttk.Label(frame, text="Connect next camera and press Continue", font=('Helvetica', 10)).pack(pady=(8, 10))

        btn_frame = ttk.Frame(frame)
        btn_frame.pack()
        self.continue_btn = ttk.Button(btn_frame, text="Continue (Space/Enter)", command=self.on_continue)
        self.continue_btn.pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="Stop", command=self.on_cancel).pack(side=tk.LEFT, padx=10)

        self.continue_btn.focus_set()
        # Auto-size to content then center on parent
        _center_on_parent(self, parent, 0, 0)
        self.bind("<space>", lambda e: self.on_continue())
        self.bind("<Return>", lambda e: self.on_continue())
        self.bind("<Escape>", lambda e: self.on_cancel())
        self.wait_window(self)
    
    def on_continue(self):
        self.result = True
        self.destroy()
    
    def on_cancel(self):
        self.result = False
        self.destroy()


# ============================================================================
# PROGRAM OPTIONS DIALOG
# ============================================================================
class ProgramOptionsDialog(tk.Toplevel):
    """Dialog to set factory IP and programming options before starting"""

    @staticmethod
    def _get_network_interfaces():
        """Get list of network interfaces with IP addresses for the dropdown."""
        import subprocess
        interfaces = []
        try:
            cmd = ("Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
                   "Where-Object { $_.IPAddress -ne '127.0.0.1' -and "
                   "-not $_.IPAddress.StartsWith('169.254.') } | "
                   "Select-Object IPAddress,InterfaceIndex,InterfaceAlias | "
                   "ConvertTo-Json -Compress")
            result = subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0 and result.stdout.strip():
                entries = json.loads(result.stdout)
                if isinstance(entries, dict):
                    entries = [entries]
                for e in entries:
                    ip = e.get('IPAddress', '')
                    idx = e.get('InterfaceIndex', '')
                    alias = e.get('InterfaceAlias', '')
                    if ip:
                        interfaces.append({
                            'ip': ip, 'index': idx,
                            'label': f"{alias} ({ip})",
                        })
        except:
            pass
        return interfaces

    def __init__(self, parent, factory_ip='192.168.0.90', additional_users_count=0):
        super().__init__(parent)
        self.title("Programming Options")
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)

        frame = ttk.Frame(self, padding="15")
        frame.pack(fill=tk.BOTH, expand=True)

        # Network interface selector
        self._interfaces = self._get_network_interfaces()
        if self._interfaces:
            ttk.Label(frame, text="Programming Interface:", font=('Helvetica', 10, 'bold')).grid(
                row=0, column=0, columnspan=2, sticky='w', pady=(0, 5))
            iface_labels = [i['label'] for i in self._interfaces]
            iface_labels.insert(0, "Auto-detect (default)")
            self.iface_var = tk.StringVar(value=iface_labels[0])
            iface_combo = ttk.Combobox(frame, textvariable=self.iface_var,
                                       values=iface_labels, state='readonly', width=40)
            iface_combo.grid(row=1, column=0, columnspan=2, sticky='w', padx=(10, 0), pady=(0, 5))
            ttk.Label(frame, text="Select which NIC is connected to the cameras",
                     foreground='gray', font=('Helvetica', 8)).grid(
                row=2, column=0, columnspan=2, sticky='w', padx=(10, 0))
            sep_row = 3
        else:
            self.iface_var = tk.StringVar(value='')
            sep_row = 0

        # Separator before discovery
        ttk.Separator(frame, orient='horizontal').grid(
            row=sep_row, column=0, columnspan=2, sticky='ew', pady=8)

        # Discovery method section
        base_row = sep_row + 1
        ttk.Label(frame, text="Camera Discovery Method:", font=('Helvetica', 10, 'bold')).grid(
            row=base_row, column=0, columnspan=2, sticky='w', pady=(0, 5))

        self.discovery_var = tk.StringVar(value='both')
        r = base_row + 1  # running row counter

        # DHCP/mDNS only (for firmware 12.0+ link-local cameras)
        ttk.Radiobutton(frame, text="DHCP/mDNS only (firmware 12.0+ link-local)",
            variable=self.discovery_var, value='mdns',
            command=self._update_ip_state).grid(row=r, column=0, columnspan=2, sticky='w', padx=(10, 0))
        r += 1

        # Factory IP only (legacy)
        ttk.Radiobutton(frame, text="Factory IP only",
            variable=self.discovery_var, value='factory',
            command=self._update_ip_state).grid(row=r, column=0, columnspan=2, sticky='w', padx=(10, 0))
        r += 1

        # Both (recommended)
        ttk.Radiobutton(frame, text="Both DHCP/mDNS + Factory IP (recommended)",
            variable=self.discovery_var, value='both',
            command=self._update_ip_state).grid(row=r, column=0, columnspan=2, sticky='w', padx=(10, 0))
        r += 1

        # Factory IP entry
        self.ip_label = ttk.Label(frame, text="Factory Default IP:", font=('Helvetica', 10))
        self.ip_label.grid(row=r, column=0, sticky='w', pady=(10, 5))
        self.ip_entry = ttk.Entry(frame, width=20)
        self.ip_entry.insert(0, factory_ip)
        self.ip_entry.grid(row=r, column=1, sticky='w', pady=(10, 5), padx=(10, 0))
        r += 1

        # Separator
        ttk.Separator(frame, orient='horizontal').grid(
            row=r, column=0, columnspan=2, sticky='ew', pady=10)
        r += 1

        # Hostname checkbox — default ON 2026-05-03 (Brian's beta found the
        # off default confusing; auto-set is the better default for almost
        # every install workflow).
        self.hostname_var = tk.BooleanVar(value=False)
        self.hostname_check = ttk.Checkbutton(frame,
            text="Change network hostname",
            variable=self.hostname_var)
        self.hostname_check.grid(row=r, column=0, columnspan=2, sticky='w', pady=2)
        r += 1
        ttk.Label(frame, text="Sets hostname to <number>-<brand>-<serial> (lowercase)",
                 foreground='gray', font=('Helvetica', 8)).grid(
            row=r, column=0, columnspan=2, sticky='w', padx=(22, 0))
        r += 1

        # Additional users checkbox
        self.additional_users_var = tk.BooleanVar(value=False)
        user_label = f"Create additional users ({additional_users_count} defined)"
        if additional_users_count == 0:
            user_label = "Create additional users (none defined)"
        self.additional_users_check = ttk.Checkbutton(frame,
            text=user_label,
            variable=self.additional_users_var)
        self.additional_users_check.grid(row=r, column=0, columnspan=2, sticky='w', pady=2)
        if additional_users_count == 0:
            self.additional_users_check.configure(state='disabled')
        r += 1
        ttk.Label(frame, text="Add users in the Passwords tab before programming",
                 foreground='gray', font=('Helvetica', 8)).grid(
            row=r, column=0, columnspan=2, sticky='w', padx=(22, 0))
        r += 1

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=r, column=0, columnspan=2, pady=(15, 0))
        ttk.Button(btn_frame, text="Start Programming", command=self.ok).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.cancel).pack(side=tk.LEFT, padx=5)
        
        self._update_ip_state()
        self.ip_entry.focus_set()
        self.bind("<Return>", lambda e: self.ok())
        self.bind("<Escape>", lambda e: self.cancel())
        # Center on parent after content is laid out (auto-size: width=0, height=0)
        _center_on_parent(self, parent, 0, 0)
        self.wait_window(self)
    
    def _update_ip_state(self):
        """Enable/disable factory IP entry based on discovery method"""
        if self.discovery_var.get() == 'mdns':
            self.ip_entry.configure(state='disabled')
            self.ip_label.configure(foreground='gray')
        else:
            self.ip_entry.configure(state='normal')
            self.ip_label.configure(foreground='black')
    
    def ok(self):
        discovery = self.discovery_var.get()
        ip = self.ip_entry.get().strip()
        
        # Factory IP required unless mDNS-only mode
        if discovery != 'mdns' and not ip:
            messagebox.showwarning("Required", "Factory IP is required for this mode", parent=self)
            return
        
        # Resolve selected interface
        selected_iface = None
        iface_selection = self.iface_var.get()
        if iface_selection and iface_selection != 'Auto-detect (default)':
            for iface in self._interfaces:
                if iface['label'] == iface_selection:
                    selected_iface = iface
                    break

        self.result = {
            'factory_ip': ip if discovery != 'mdns' else None,
            'discovery_mode': discovery,  # 'mdns', 'factory', or 'both'
            'set_hostname': self.hostname_var.get(),
            'add_additional_users': self.additional_users_var.get(),
            'interface': selected_iface,  # {'ip': ..., 'index': ..., 'label': ...} or None
        }
        self.destroy()
    
    def cancel(self):
        self.destroy()


# ============================================================================
# PROGRAM WIZARD DIALOG (step-by-step setup)
# ============================================================================
class ProgramWizardDialog(tk.Toplevel):
    """Step-by-step wizard for programming new cameras.
    Replaces the all-in-one ProgramOptionsDialog with one decision per screen.
    Returns a result dict with password + all options, or None on cancel."""

    def __init__(self, parent, brand_name, factory_ip='192.168.0.90',
                 camera_count=0, additional_users_count=0, brand_key='axis'):
        super().__init__(parent)
        self.title(f"Program {brand_name} Cameras — Setup Wizard")
        self.result = None
        self.brand_name = brand_name
        # Display names drift ('Hanwha' vs 'Hanwha / Wisenet'); the key doesn't.
        self.brand_key = brand_key
        self.camera_count = camera_count
        self.additional_users_count = additional_users_count
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)

        # Variables (shared across steps)
        self.password_var = tk.StringVar()
        self.password_confirm_var = tk.StringVar()
        self.discovery_var = tk.StringVar(value='both')
        self.factory_ip_var = tk.StringVar(value=factory_ip)
        # Default hostname-set to ON 2026-05-03 (per Brian beta-run feedback).
        # The comment said ON but the value said False for three releases, so
        # the beta complaint it was meant to fix — cameras finishing with an
        # empty Hostname column — kept happening.
        self.hostname_var = tk.BooleanVar(value=True)
        self.additional_users_var = tk.BooleanVar(value=False)
        # v4.3 #10: by default the wizard creates an ONVIF root user (required
        # by set_network's ONVIF SOAP) AND deletes it after programming so the
        # camera ends with VAPIX root only. Operator can opt to keep it (e.g.
        # customer requires ONVIF account for VMS handoff).
        self.keep_onvif_user_var = tk.BooleanVar(value=False)
        # Default hostname-set to ON 2026-05-03 — Brian's first beta run
        # showed the empty Hostname column was confusing because the box
        # defaulted off. Auto-set is the better default for nearly every
        # workflow. Operator can uncheck if they have a different naming
        # scheme they're applying manually.
        # v4.3 #10b — optional custom ONVIF user/password. If both are filled
        # AND keep_onvif_user is checked, the wizard deletes the transient
        # ONVIF root and creates this named user instead (rename pattern).
        # If empty, the kept ONVIF user remains as 'root'/(VAPIX password).
        self.onvif_username_var = tk.StringVar(value='')
        self.onvif_password_var = tk.StringVar(value='')
        # v4.3 #13 — Building Reports sticker numbering. If enabled, each
        # successfully-programmed camera gets the next sequential sticker
        # number assigned (8-digit per Brian's rolls), starting from the
        # operator-supplied seed. Saved into the OUTPUT_CSV's
        # BuildingReportsLabel column. Operator peels stickers off the
        # spool in order as cameras complete.
        self.add_br_stickers_var = tk.BooleanVar(value=False)
        self.br_first_label_var = tk.StringVar(value='')
        # v4.3 — "Factory default before programming" workflow. For the case
        # where Brian gets a USED camera (already configured for a previous
        # site, has a known root password) and wants to wipe + reprogram for
        # the new install. If checked + existing pwd is filled, the wizard
        # fires factory_reset(camera_ip, existing_pwd) right after MAC-
        # freshness gate, waits for the camera to come back into factory
        # state, THEN proceeds with create_initial_user + set_network.
        # Also addresses the eager-grab problem (operator couldn't physically
        # hold the factory-reset button before wizard started writing).
        self.factory_first_var = tk.BooleanVar(value=False)
        self.existing_root_pwd_var = tk.StringVar(value='')
        # v4.3 #11 — Auto NIC multi-home. When checked, the wizard derives
        # every unique camera-list subnet, picks a free host IP per subnet,
        # and adds those addresses to the selected interface via netsh.
        # Cleanup at wizard end (or crash recovery on next launch).
        # Requires admin elevation — toolkit detects + prompts to relaunch
        # if not. Operator gets an explicit consent dialog before any netsh
        # fires (per Brian's "MUST ASK FIRST" rule 2026-05-03).
        self.auto_multihome_var = tk.BooleanVar(value=False)
        self.iface_var = tk.StringVar(value='Auto-detect (default)')
        self._interfaces = ProgramOptionsDialog._get_network_interfaces()
        # v4.3 — Bundled DHCP server. When enabled, the toolkit hands a
        # single fixed IP to whatever camera plugs in (gated behind a typed
        # confirmation + pre-flight DHCPDISCOVER probe to refuse if existing
        # DHCP already serves the chosen interface). Wizard discovery checks
        # this lease IP first when the server is on. Designed for isolated
        # camera-programming networks; mDNS + factory IP stay as fallbacks.
        self.dhcp_server_var = tk.BooleanVar(value=False)
        self.dhcp_lease_ip_var = tk.StringVar(value='192.168.0.50')
        self._dhcp_confirmed = False  # set True only after pre-flight + typed confirm

        # Layout: header bar + step area + nav bar
        outer = ttk.Frame(self, padding=(0, 0, 0, 0))
        outer.pack(fill=tk.BOTH, expand=True)

        # Header
        header = tk.Frame(outer, bg='#4CAF50', padx=20, pady=14)
        header.pack(fill=tk.X)
        self.header_title = tk.Label(header, text='', bg='#4CAF50', fg='white',
                                     font=('Helvetica', 16, 'bold'), anchor='w')
        self.header_title.pack(fill=tk.X)
        self.header_subtitle = tk.Label(header, text='', bg='#4CAF50', fg='white',
                                        font=('Helvetica', 10), anchor='w')
        self.header_subtitle.pack(fill=tk.X)

        # Step content area
        self.body = ttk.Frame(outer, padding=20)
        self.body.pack(fill=tk.BOTH, expand=True)

        # v5.0 b4 — reordered to fold the old pre-flight confirm dialog
        # into the wizard itself (one wizard, not two). Step labels updated
        # per Brian's UX rethink: Credentials replaces "Password," Factory
        # Default becomes its own step (was a checkbox in old Extras),
        # Extras is slimmed to hostname + building reports.
        self.steps = []
        self._build_step_welcome()
        self._build_step_credentials()   # was _build_step_password — now user+pwd+extras-yes/no
        self._build_step_discovery()
        self._build_step_factory_default()  # NEW step
        self._build_step_extras()        # slimmed
        self._build_step_review()

        # Nav bar
        nav = ttk.Frame(outer, padding=(20, 10, 20, 15))
        nav.pack(fill=tk.X)
        self.back_btn = ttk.Button(nav, text='← Back', command=self.go_back, width=12)
        self.back_btn.pack(side=tk.LEFT)
        ttk.Button(nav, text='Cancel', command=self.cancel, width=12).pack(side=tk.LEFT, padx=(8, 0))
        self.next_btn = tk.Button(nav, text='Next →', command=self.go_next,
                                  bg='#4CAF50', fg='white', font=('Helvetica', 10, 'bold'),
                                  padx=14, pady=6, relief=tk.RAISED, cursor='hand2', width=18)
        self.next_btn.pack(side=tk.RIGHT)
        self.step_label = ttk.Label(nav, text='', font=('Helvetica', 9), foreground='gray')
        self.step_label.pack(side=tk.RIGHT, padx=(0, 12))

        self.current_step = 0
        self.show_step(0)

        self.bind("<Escape>", lambda e: self.cancel())
        # v4.3 — Enter advances to the next step. Skip if focus is on a
        # multiline Text widget (the review pane is read-only Text). Same
        # binding fires Start Programming on the final step.
        def _on_enter(event=None):
            try:
                w = self.focus_get()
                if isinstance(w, tk.Text):
                    return None
            except Exception:
                pass
            self.go_next()
            return 'break'
        self.bind("<Return>", _on_enter)
        self.bind("<KP_Enter>", _on_enter)
        # Alt+Left/Right = Back/Next (browser-style)
        self.bind("<Alt-Left>", lambda e: self.go_back())
        self.bind("<Alt-Right>", lambda e: self.go_next())
        # Min size 800x820 — Step 3 (Extras) accumulated a lot of options in
        # v4.3-pre work (hostname / extra users / Keep ONVIF + custom creds /
        # Building Reports stickers / Auto multi-home / factory-default-before-
        # program), each with a help-text block. 600 high clipped the bottom
        # checkboxes. Brian flagged 2026-05-03. Bumped wider too so the
        # custom-ONVIF inline username/password row doesn't push the Next
        # button off the right edge.
        _center_on_parent(self, parent, 800, 820)
        self.wait_window(self)

    # ------------------------------------------------------------------
    # Step builders
    # ------------------------------------------------------------------
    def _admin_account_name(self):
        """The admin account this brand actually ships: Axis root, Bosch
        service, Hanwha admin. Several screens used to hardcode 'root', which
        sent a Bosch tech hunting for an account his camera doesn't have."""
        return {'axis': 'root', 'bosch': 'service',
                'hanwha': 'admin'}.get(getattr(self, 'brand_key', 'axis'), 'root')

    def _new_step(self, title, subtitle):
        f = ttk.Frame(self.body)
        self.steps.append({'frame': f, 'title': title, 'subtitle': subtitle})
        return f

    def _build_step_welcome(self):
        f = self._new_step("Step 1 of 6 — Welcome",
                           f"You're about to program {self.camera_count} {self.brand_name} camera(s).")
        msg = (
            "This wizard walks you through programming brand-new cameras one at a time.\n\n"
            "What to expect:\n"
            "  •  You'll set a password and a few options on the next screens.\n"
            "  •  Then you'll be told when to plug in each camera.\n"
            "  •  Programming each camera takes about 1–2 minutes.\n"
            "  •  A live checklist will show exactly what's happening.\n\n"
            "Before you continue, make sure:\n"
            "  ✓  You have your camera list ready in the Camera List tab.\n"
            "  ✓  Your laptop is plugged into the camera switch.\n"
            "  ✓  PoE is powering the cameras.\n\n"
            "When you're ready, click  Next →"
        )
        ttk.Label(f, text=msg, justify=tk.LEFT, font=('Helvetica', 10)).pack(
            anchor='w', pady=(10, 0))

    def _build_step_credentials(self):
        # v5.0 b4 — Credentials step. Was just a password screen; now includes
        # admin user, double-typed password, AND "extra users? Y/N" — the
        # three high-stakes inputs the operator used to be asked in a
        # separate pre-flight confirm dialog. Folded into the wizard so
        # there's one wizard, not two.
        f = self._new_step("Step 2 of 6 — Credentials & users",
                           "Confirm the admin user, set the password, and decide on extra users.")

        # Admin user
        ttk.Label(f, text="Admin user:", font=('Helvetica', 11, 'bold')).pack(
            anchor='w', pady=(20, 4))
        if not hasattr(self, 'admin_user_var'):
            self.admin_user_var = tk.StringVar(value='root')
        # Keyed on BRAND_KEY, not the display name. The old map keyed on
        # 'Hanwha / Wisenet' while HanwhaProtocol.BRAND_NAME is just 'Hanwha',
        # so a Hanwha job fell through to Axis's 'root'.
        from_brand = {'axis': 'root', 'bosch': 'service',
                      'hanwha': 'admin'}.get(self.brand_key, 'root')
        try:
            self.admin_user_var.set(from_brand)
        except Exception:
            pass
        user_entry = ttk.Entry(f, textvariable=self.admin_user_var, width=20, font=('Helvetica', 11))
        user_entry.pack(anchor='w', ipady=4)
        # Say what the default actually IS. "see Help" was a dead end at the
        # exact moment the operator needs the answer.
        ttk.Label(f, text=f"{self.brand_name} default: {from_brand}. "
                          f"Override only if your install uses a non-default admin name.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w', pady=(2, 0))

        # Password
        ttk.Label(f, text="Programming password:", font=('Helvetica', 11, 'bold')).pack(
            anchor='w', pady=(16, 4))
        # v5.3.1 — eye button to reveal / hide what was typed (Brian 11/29).
        pwd_row = ttk.Frame(f)
        pwd_row.pack(anchor='w')
        e1 = ttk.Entry(pwd_row, textvariable=self.password_var, show='•', width=40, font=('Helvetica', 11))
        e1.pack(side=tk.LEFT, ipady=4)
        self._pwd_entry = e1

        ttk.Label(f, text="Confirm password:", font=('Helvetica', 11, 'bold')).pack(
            anchor='w', pady=(12, 4))
        e2 = ttk.Entry(f, textvariable=self.password_confirm_var, show='•', width=40, font=('Helvetica', 11))
        e2.pack(anchor='w', ipady=4)

        def _toggle_reveal(btn=None):
            hidden = e1.cget('show') != ''
            for e in (e1, e2):
                e.config(show='' if hidden else '•')
            eye_btn.config(text='🙈 Hide' if hidden else '👁 Show')
        eye_btn = ttk.Button(pwd_row, text='👁 Show', width=8, command=_toggle_reveal)
        eye_btn.pack(side=tk.LEFT, padx=(6, 0))
        ToolTip(eye_btn, "Show or hide the password you typed")

        # Extra users yes/no — replaces the Step 3 checkbox from v4.x.
        # Disabled if no additional users are defined (operator must add
        # them in Users & Passwords before this checkbox does anything).
        ttk.Label(f, text="Add extra users on every camera?", font=('Helvetica', 11, 'bold')).pack(
            anchor='w', pady=(20, 4))
        extras_row = ttk.Frame(f); extras_row.pack(anchor='w', pady=(0, 4))
        if self.additional_users_count > 0:
            ttk.Radiobutton(extras_row, text=f"Yes ({self.additional_users_count} configured)",
                            variable=self.additional_users_var, value=True).pack(side=tk.LEFT, padx=(0, 12))
            ttk.Radiobutton(extras_row, text="No",
                            variable=self.additional_users_var, value=False).pack(side=tk.LEFT)
        else:
            ttk.Label(extras_row,
                      text="(none configured — add them in Users & Passwords if you need them)",
                      foreground='gray', font=('Helvetica', 9)).pack(side=tk.LEFT)
            self.additional_users_var.set(False)

    def _build_step_discovery(self):
        f = self._new_step("Step 3 of 6 — How to find cameras",
                           "Pick how the toolkit should discover the camera when you plug it in.")

        # Interface is declared once in the Setup flow (session-level). The
        # wizard inherits it — no per-wizard override. This label used to say
        # "at the top of the main window", pointing at a bar that hasn't been
        # displayed since v5.0.
        ttk.Label(f, text="Network adapter and DHCP server are set in Setup — Steps 2 and 3.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w', pady=(15, 0))

        ttk.Label(f, text="Discovery method:", font=('Helvetica', 10, 'bold')).pack(
            anchor='w', pady=(18, 4))

        rb_frame = ttk.Frame(f)
        rb_frame.pack(fill=tk.X)

        ttk.Radiobutton(rb_frame, text="Both — DHCP/mDNS + Factory IP  (recommended)",
                        variable=self.discovery_var, value='both',
                        command=self._update_factory_state).pack(anchor='w', pady=2)
        ttk.Label(rb_frame, text="    Works for both old and new (firmware 12+) cameras.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

        ttk.Radiobutton(rb_frame, text="DHCP/mDNS only",
                        variable=self.discovery_var, value='mdns',
                        command=self._update_factory_state).pack(anchor='w', pady=(10, 2))
        ttk.Label(rb_frame, text="    For firmware 12.0+ cameras with link-local 169.254.x.x addresses.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

        ttk.Radiobutton(rb_frame, text="Factory IP only",
                        variable=self.discovery_var, value='factory',
                        command=self._update_factory_state).pack(anchor='w', pady=(10, 2))
        ttk.Label(rb_frame, text="    Older cameras with a fixed factory IP address.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

        ip_row = ttk.Frame(f)
        ip_row.pack(fill=tk.X, pady=(18, 0))
        self.ip_label = ttk.Label(ip_row, text="Factory default IP:", font=('Helvetica', 10, 'bold'))
        self.ip_label.pack(side=tk.LEFT)
        self.ip_entry = ttk.Entry(ip_row, textvariable=self.factory_ip_var, width=20, font=('Helvetica', 10))
        self.ip_entry.pack(side=tk.LEFT, padx=(10, 0), ipady=3)

    def _on_dhcp_toggle(self):
        """Handle the bundled-DHCP checkbox. On enable: pre-flight probe +
        typed-confirmation modal. On disable: clear confirmed state."""
        if not self.dhcp_server_var.get():
            self._dhcp_confirmed = False
            self._dhcp_status_label.configure(text="    Status: disabled.", foreground='gray')
            return

        # Resolve the chosen interface IP — needed for the pre-flight probe
        iface_ip = None
        sel = self.iface_var.get()
        if sel and sel != 'Auto-detect (default)':
            for iface in self._interfaces:
                if iface['label'] == sel:
                    iface_ip = iface['ip']
                    break
        if not iface_ip:
            messagebox.showwarning(
                "Pick an interface first",
                "Choose a specific Network interface above before enabling the\n"
                "bundled DHCP server. Auto-detect won't work — the server has to\n"
                "bind to one specific NIC.",
                parent=self)
            self.dhcp_server_var.set(False)
            return

        lease_ip = self.dhcp_lease_ip_var.get().strip()
        if not lease_ip:
            messagebox.showwarning("Lease IP required",
                                   "Enter a lease IP to hand out (e.g. 192.168.0.50).",
                                   parent=self)
            self.dhcp_server_var.set(False)
            return

        # Pre-flight: detect existing DHCP on this interface
        self._dhcp_status_label.configure(
            text=f"    Pre-flight: probing {iface_ip} for existing DHCP...",
            foreground='#1565C0')
        self.update_idletasks()
        probe = probe_existing_dhcp(iface_ip, timeout=3.0)
        if probe.get('found'):
            messagebox.showerror(
                "Existing DHCP detected — REFUSING",
                f"Another DHCP server replied on {iface_ip}\n"
                f"(server: {probe.get('server_ip', 'unknown')}).\n\n"
                "Running our DHCP server here would conflict with the existing\n"
                "one and could break the network. Refusing to enable.\n\n"
                "If you're SURE this is an isolated programming network and the\n"
                "reply was a stray, unplug the upstream DHCP source and try again.",
                parent=self)
            self.dhcp_server_var.set(False)
            self._dhcp_confirmed = False
            self._dhcp_status_label.configure(
                text="    Status: blocked — existing DHCP found.", foreground='#B71C1C')
            return

        # Typed-confirmation modal
        confirmed = self._dhcp_typed_confirm(iface_ip, lease_ip)
        if not confirmed:
            self.dhcp_server_var.set(False)
            self._dhcp_confirmed = False
            self._dhcp_status_label.configure(text="    Status: cancelled.", foreground='gray')
            return

        self._dhcp_confirmed = True
        self._dhcp_status_label.configure(
            text=f"    Status: ARMED. Will serve {lease_ip} on {iface_ip} when programming starts.",
            foreground='#2E7D32')

    def _dhcp_typed_confirm(self, iface_ip, lease_ip):
        """Modal that requires typing OFFER LEASES to confirm enabling the
        bundled DHCP server. Returns True if confirmed, False otherwise."""
        dlg = tk.Toplevel(self)
        dlg.title("Confirm: enable bundled DHCP server")
        dlg.transient(self)
        dlg.grab_set()
        dlg.resizable(False, False)
        result = {'ok': False}

        warn = tk.Label(dlg,
            text="⚠  ABOUT TO RUN A DHCP SERVER  ⚠",
            bg='#B71C1C', fg='white', font=('Helvetica', 14, 'bold'),
            padx=20, pady=10)
        warn.pack(fill=tk.X)

        body = ttk.Frame(dlg, padding=20)
        body.pack(fill=tk.BOTH, expand=True)
        msg = (
            f"Interface : {iface_ip}\n"
            f"Lease IP  : {lease_ip}  (handed to whatever camera plugs in)\n\n"
            "DO NOT enable this on a corporate or residential network.\n"
            "Cameras AND laptops AND phones AND TVs will all try to take this\n"
            "lease and you will break things.\n\n"
            "Pre-flight saw no existing DHCP on this interface, but pre-flight\n"
            "is not magic. If you're not 100% sure this is an isolated\n"
            "camera-only network, click Cancel.\n\n"
            "Type  OFFER LEASES  below to confirm:"
        )
        ttk.Label(body, text=msg, justify=tk.LEFT, font=('Helvetica', 10)).pack(anchor='w')
        entry = ttk.Entry(body, width=30, font=('Helvetica', 11))
        entry.pack(anchor='w', pady=(10, 0), ipady=3)
        entry.focus_set()

        btns = ttk.Frame(body)
        btns.pack(anchor='e', pady=(15, 0))

        def _ok():
            if entry.get().strip() == 'OFFER LEASES':
                result['ok'] = True
                dlg.destroy()
            else:
                messagebox.showwarning("Not confirmed",
                                       "Type OFFER LEASES exactly (case-sensitive) to enable.",
                                       parent=dlg)

        def _cancel():
            dlg.destroy()

        ttk.Button(btns, text="Cancel", command=_cancel).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Enable DHCP", command=_ok).pack(side=tk.RIGHT, padx=4)
        dlg.bind("<Escape>", lambda e: _cancel())

        _center_on_parent(dlg, self, 0, 0)
        self.wait_window(dlg)
        return result['ok']

    def _build_step_factory_default(self):
        # v5.0 b4 — NEW step. Was a checkbox buried in the old Step 3 Extras.
        # Promoted to its own step because it's a major decision (wipes the
        # camera) and deserves the operator's attention. Y/N first, then the
        # existing-password field only renders when Yes.
        f = self._new_step("Step 4 of 6 — Factory default first?",
                           "If your cameras are coming from a previous install, wipe them before programming.")
        ttk.Label(f, text="Should the wizard factory-default each camera before programming it?",
                  font=('Helvetica', 11, 'bold')).pack(anchor='w', pady=(20, 6))
        ttk.Label(f,
            text=f"If YES: the wizard will use the camera's existing {self._admin_account_name()} password to issue a factory reset, wait for the camera to come back to factory state, THEN program it. Use this for cameras you're re-provisioning from a previous site (have an old password and old config).\n\nIf NO: the wizard assumes each camera is already factory-clean (brand-new out of the box, or you've already physically held the paperclip-reset button).",
            foreground='gray', font=('Helvetica', 9), wraplength=820, justify=tk.LEFT).pack(anchor='w', pady=(0, 12))

        row = ttk.Frame(f); row.pack(anchor='w', pady=(0, 14))
        ttk.Radiobutton(row, text="No — cameras are already factory-clean",
                        variable=self.factory_first_var, value=False,
                        command=self._update_factory_first_state).pack(anchor='w', pady=2)
        ttk.Radiobutton(row, text="Yes — wipe them first using their existing password",
                        variable=self.factory_first_var, value=True,
                        command=self._update_factory_first_state).pack(anchor='w', pady=2)

        # Existing-password field, only relevant when Yes
        self._factory_first_pwd_row = ttk.Frame(f)
        self._factory_first_pwd_row.pack(anchor='w', pady=(8, 0))
        # Name the account this brand actually has — Bosch has no 'root'.
        ttk.Label(self._factory_first_pwd_row,
                  text=f"Existing {self._admin_account_name()} password:",
                  font=('Helvetica', 10)).pack(side=tk.LEFT)
        self._factory_first_pwd_entry = ttk.Entry(self._factory_first_pwd_row,
                                                  textvariable=self.existing_root_pwd_var,
                                                  show='*', width=24, font=('Helvetica', 10))
        self._factory_first_pwd_entry.pack(side=tk.LEFT, padx=(8, 0))
        self._update_factory_first_state()

    def _update_factory_first_state(self):
        """Show the existing-password field only when Yes is selected."""
        try:
            yes = bool(self.factory_first_var.get())
            self._factory_first_pwd_entry.configure(state='normal' if yes else 'disabled')
        except Exception:
            pass

    def _build_step_extras(self):
        # v5.0 b4 — RADICALLY slimmed. Per Brian: "extras become: Building
        # reports, hostname (with rewording), and I think ONVIF goes to the
        # users tab." Auto multi-home is removed from the UI (handled
        # automatically when a cross-subnet target is detected). Factory
        # default got promoted to its own step. Additional users yes/no
        # moved to the Credentials step. ONVIF user controls moved to the
        # Users & Passwords tab. What's left:
        outer = self._new_step("Step 5 of 6 — Extras",
                               "Two optional polish items.")
        canvas = tk.Canvas(outer, highlightthickness=0)
        vbar = ttk.Scrollbar(outer, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vbar.set)
        canvas.pack(side='left', fill='both', expand=True)
        vbar.pack(side='right', fill='y')
        f = ttk.Frame(canvas)
        win_id = canvas.create_window((0, 0), window=f, anchor='nw')
        # Resize the inner frame to match canvas width so widgets wrap
        # naturally instead of getting their right edge clipped.
        def _on_canvas_resize(event):
            canvas.itemconfigure(win_id, width=event.width)
        canvas.bind('<Configure>', _on_canvas_resize)
        # Update scroll region whenever the inner frame changes size
        f.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        # Mousewheel — bind only when pointer is over the canvas
        def _on_mw(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        canvas.bind('<Enter>', lambda e: canvas.bind_all('<MouseWheel>', _on_mw))
        canvas.bind('<Leave>', lambda e: canvas.unbind_all('<MouseWheel>'))

        # Hostname (with reworded help per Brian's ask)
        ttk.Checkbutton(f, text="Set network hostname automatically",
                        variable=self.hostname_var).pack(anchor='w', pady=(20, 2))
        ttk.Label(f, text="    Sets hostname to <number>-<brand>-<serial> on each camera. Useful when\n"
                          "    your network has hostname support (DNS-resolvable cameras) — your VMS\n"
                          "    or switch admin can find cameras by name instead of IP. Leave off if\n"
                          "    your install doesn't route hostnames.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

        # Building Reports stickers
        ttk.Checkbutton(f, text="Add Building Reports stickers (sequential 8-digit labels)",
                        variable=self.add_br_stickers_var).pack(anchor='w', pady=(20, 2))
        br_row = ttk.Frame(f)
        br_row.pack(fill=tk.X, pady=(0, 2))
        ttk.Label(br_row, text="    First sticker number on roll:",
                  font=('Helvetica', 9)).pack(side=tk.LEFT)
        ttk.Entry(br_row, textvariable=self.br_first_label_var, width=14).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Label(f, text="    Each programmed camera gets the next sequential number assigned.\n"
                          "    Saved in the BuildingReportsLabel column of the success CSV.\n"
                          "    Peel stickers off the spool in order as cameras complete.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

        ttk.Label(f, text="\nNothing needed here? Just click  Next →",
                  foreground='gray', font=('Helvetica', 10)).pack(anchor='w', pady=(20, 0))

    def _build_step_review(self):
        f = self._new_step("Step 6 of 6 — Review",
                           "Last check before you start programming.")
        self._review_text = tk.Text(f, height=14, width=70, font=('Consolas', 10),
                                    relief=tk.SUNKEN, borderwidth=1, wrap=tk.WORD,
                                    bg='#f8f8f8')
        self._review_text.pack(fill=tk.BOTH, expand=True, pady=(15, 0))
        self._review_text.configure(state='disabled')

    def _populate_review(self):
        iface = self.iface_var.get()
        mode = self.discovery_var.get()
        mode_name = {'both': 'Both DHCP/mDNS + Factory IP',
                     'mdns': 'DHCP/mDNS only',
                     'factory': 'Factory IP only'}.get(mode, mode)
        admin_user = getattr(self, 'admin_user_var', None)
        admin_user_str = admin_user.get().strip() if admin_user else 'root'
        lines = [
            f"Brand                : {self.brand_name}",
            f"Cameras to program   : {self.camera_count}",
            "",
            f"Admin user           : {admin_user_str}",
            f"Password             : {'•' * len(self.password_var.get())}",
            f"Add extra users      : {'YES' if self.additional_users_var.get() else 'no'}",
            "",
            f"Network interface    : {iface}",
            f"Discovery method     : {mode_name}",
        ]
        if mode != 'mdns':
            lines.append(f"Factory IP           : {self.factory_ip_var.get()}")
        lines.append("")
        if self.factory_first_var.get():
            lines.append(f"Factory default first: YES (existing pwd supplied)")
        else:
            lines.append(f"Factory default first: no")
        lines.append("")
        lines.append(f"Set hostname         : {'YES' if self.hostname_var.get() else 'no'}")
        lines.append(f"Building Reports     : {'YES (start ' + self.br_first_label_var.get() + ')' if self.add_br_stickers_var.get() else 'no'}")
        lines.append("")
        lines.append("Click  Start Programming  to begin.")
        lines.append("You'll be prompted to plug in each camera one at a time.")

        self._review_text.configure(state='normal')
        self._review_text.delete('1.0', tk.END)
        self._review_text.insert('1.0', '\n'.join(lines))
        self._review_text.configure(state='disabled')

    # ------------------------------------------------------------------
    # Navigation
    # ------------------------------------------------------------------
    def show_step(self, idx):
        for s in self.steps:
            s['frame'].pack_forget()
        self.current_step = idx
        step = self.steps[idx]
        step['frame'].pack(fill=tk.BOTH, expand=True)
        self.header_title.config(text=step['title'])
        self.header_subtitle.config(text=step['subtitle'])
        # v5.0 b7 — Welcome counts as Step 1, so all 6 screens are numbered
        # 1..6 of 6 in both the top banner AND each step's own title text.
        self.step_label.config(text=f"Step {idx + 1} of {len(self.steps)}")
        self.back_btn.config(state='normal' if idx > 0 else 'disabled')
        if idx == len(self.steps) - 1:
            self.next_btn.config(text='✓ Start Programming')
            self._populate_review()
        else:
            self.next_btn.config(text='Next →')
        # Focus first input on the password step; focus the (now ✓ Start
        # Programming) button on the review step so Enter ships it.
        if idx == 1:
            self.after(50, self._pwd_entry.focus_set)
        elif idx == len(self.steps) - 1:
            self.after(50, self.next_btn.focus_set)

    def go_back(self):
        if self.current_step > 0:
            self.show_step(self.current_step - 1)

    def go_next(self):
        # Validate current step
        idx = self.current_step
        if idx == 1:  # credentials (admin user + password + extras)
            user = self.admin_user_var.get().strip() if hasattr(self, 'admin_user_var') else ''
            if not user:
                messagebox.showwarning("Required", "Admin user is required.", parent=self)
                return
            pwd = self.password_var.get()
            if not pwd:
                messagebox.showwarning("Required", "Password is required.", parent=self)
                return
            if pwd != self.password_confirm_var.get():
                messagebox.showerror("Mismatch", "Passwords don't match!", parent=self)
                return
        elif idx == 2:  # discovery
            mode = self.discovery_var.get()
            if mode != 'mdns' and not self.factory_ip_var.get().strip():
                messagebox.showwarning("Required",
                                       "Factory IP is required for this mode.", parent=self)
                return
        elif idx == 3:  # factory-default first
            if self.factory_first_var.get() and not self.existing_root_pwd_var.get():
                messagebox.showwarning(
                    "Required",
                    f"The existing {self._admin_account_name()} password is required to "
                    f"factory-default a used camera.",
                    parent=self)
                return

        if idx == len(self.steps) - 1:
            self.finish()
        else:
            self.show_step(idx + 1)

    def _update_factory_state(self):
        if self.discovery_var.get() == 'mdns':
            self.ip_entry.configure(state='disabled')
            self.ip_label.configure(foreground='gray')
        else:
            self.ip_entry.configure(state='normal')
            self.ip_label.configure(foreground='black')

    def _on_multihome_toggle(self):
        """Called when the Auto multi-home checkbox changes. On enable, hit
        the user with a hard reminder that this requires a specific INTERFACE
        in the top bar of the main window — without one, the run will be
        aborted at start-time. They can OK to proceed (assumes they will pick
        one before clicking Start) or Cancel to uncheck."""
        if not self.auto_multihome_var.get():
            return
        proceed = messagebox.askokcancel(
            "Auto multi-home — INTERFACE required",
            "Auto multi-home REQUIRES a specific INTERFACE selected in the\n"
            "top bar of the main window (NOT 'Auto-detect').\n\n"
            "Without one, the toolkit cannot add the per-subnet host IPs that\n"
            "let it reach cameras after they move to their target IPs — "
            "programming would write the new IP and then have no route to\n"
            "verify the camera came back online.\n\n"
            "Click OK if you've picked (or will pick) a specific interface\n"
            "in the top bar before starting. Click Cancel to turn this off.",
            parent=self, icon='warning')
        if not proceed:
            self.auto_multihome_var.set(False)

    def finish(self):
        # Resolve interface selection
        selected_iface = None
        sel = self.iface_var.get()
        if sel and sel != 'Auto-detect (default)':
            for iface in self._interfaces:
                if iface['label'] == sel:
                    selected_iface = iface
                    break
        mode = self.discovery_var.get()
        admin_user = self.admin_user_var.get().strip() if hasattr(self, 'admin_user_var') else ''
        if admin_user:
            try:
                self.protocol.DEFAULT_USER = admin_user
            except Exception:
                pass
        self.result = {
            'admin_user': admin_user,
            'password': self.password_var.get(),
            'factory_ip': self.factory_ip_var.get().strip() if mode != 'mdns' else None,
            'discovery_mode': mode,
            'set_hostname': self.hostname_var.get(),
            'add_additional_users': self.additional_users_var.get(),
            'keep_onvif_user': self.keep_onvif_user_var.get(),
            'onvif_username': self.onvif_username_var.get().strip(),
            'onvif_password': self.onvif_password_var.get().strip(),
            'add_br_stickers': self.add_br_stickers_var.get(),
            'br_first_label': self.br_first_label_var.get().strip(),
            'factory_first': self.factory_first_var.get(),
            'existing_root_pwd': self.existing_root_pwd_var.get(),
            'auto_multihome': self.auto_multihome_var.get(),
            'interface': selected_iface,
            # Bundled DHCP server (only honored if confirmed via typed gate +
            # pre-flight). Refuse to enable without a specific interface picked.
            'dhcp_server_enabled': bool(self.dhcp_server_var.get() and self._dhcp_confirmed and selected_iface),
            'dhcp_lease_ip': self.dhcp_lease_ip_var.get().strip(),
        }
        self.destroy()

    def cancel(self):
        self.result = None
        self.destroy()


# ============================================================================
# BRAND SELECTION DIALOG
# ============================================================================
class BrandSelectionDialog(tk.Toplevel):
    """Modal dialog to select camera brand. Shown on first run or when switching."""
    def __init__(self, parent, current_brand='axis'):
        super().__init__(parent)
        self.title("Select Camera Brand")
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)

        _center_on_parent(self, parent, 500, 350)

        frame = ttk.Frame(self, padding="25")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="Select Camera Brand",
                 font=('Helvetica', 16, 'bold')).pack(pady=(0, 5))
        # Was "switch anytime from the brand bar" — that bar hasn't been
        # displayed since v5.0, so the one instruction users got for changing
        # brand pointed at nothing.
        ttk.Label(frame, text="All operations will use this brand's protocol.\n"
                              "You can change it later in Setup — Step 1.",
                 font=('Helvetica', 10), foreground='gray', justify=tk.CENTER).pack(pady=(0, 15))

        self.brand_var = tk.StringVar(value=current_brand)

        brands = [
            ('axis', 'Axis', 'VAPIX/ONVIF  •  Factory IP: 192.168.0.90  •  User: root'),
            ('bosch', 'Bosch', 'RCP-over-HTTP  •  Factory IP: 192.168.0.1  •  User: service'),
            ('hanwha', 'Hanwha / Wisenet', 'STW-CGI/Sunapi  •  Factory IP: 192.168.1.100  •  User: admin'),
        ]

        for key, name, desc in brands:
            btn_frame = ttk.Frame(frame)
            btn_frame.pack(fill=tk.X, pady=4)
            # Plain radiobuttons, not style='Toolbutton' — the toolbutton style
            # made the selected brand nearly indistinguishable, so an operator
            # could close this dialog with no idea which brand was active.
            rb = ttk.Radiobutton(btn_frame, text=name, variable=self.brand_var, value=key)
            rb.pack(side=tk.LEFT, padx=(10, 0))
            ttk.Label(btn_frame, text=desc, foreground='gray',
                     font=('Helvetica', 9)).pack(side=tk.LEFT, padx=(15, 0))

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(pady=(20, 0))
        ok_btn = tk.Button(btn_frame, text="Select Brand", command=self.ok,
                          bg='#4CAF50', fg='white', font=('Helvetica', 11, 'bold'),
                          padx=20, pady=5)
        ok_btn.pack(side=tk.LEFT, padx=5)

        self.bind("<Return>", lambda e: self.ok())
        # Closing with X commits whatever is highlighted, which on first run is
        # Axis — so dismissing this dialog silently started an Axis session.
        # Make X an explicit confirm of the visible selection.
        self.protocol("WM_DELETE_WINDOW", self._confirm_close)
        self.wait_window(self)

    def _confirm_close(self):
        chosen = dict(
            axis='Axis', bosch='Bosch', hanwha='Hanwha / Wisenet'
        ).get(self.brand_var.get(), self.brand_var.get())
        if messagebox.askyesno(
                "Use this brand?",
                f"Start the session in {chosen} mode?\n\n"
                f"Discovery and programming will use {chosen}'s protocol. "
                f"You can change it later in Setup — Step 1.",
                parent=self):
            self.ok()

    def ok(self):
        self.result = self.brand_var.get()
        self.destroy()


# ============================================================================
# CAMERA EDITOR DIALOG
# ============================================================================
class CameraEditorDialog(tk.Toplevel):
    """Dialog for adding/editing a single camera"""
    def __init__(self, parent, camera=None, settings=None):
        super().__init__(parent)
        self.title("Add Camera" if camera is None else "Edit Camera")
        self.result = None
        self.camera = camera
        self.settings = settings
        self.transient(parent)
        self.grab_set()
        _center_on_parent(self, parent, 550, 500)

        frame = ttk.Frame(self, padding="25")
        frame.pack(fill=tk.BOTH, expand=True)

        self.entries = {}
        row = 0

        # IP Address — always editable (user needs to set target IP for programming)
        ttk.Label(frame, text="IP Address:").grid(row=row, column=0, sticky='w', pady=3)
        ip_val = camera.get('ip', '') if camera else ''
        ip_entry = ttk.Entry(frame, width=30)
        ip_entry.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
        if ip_val:
            ip_entry.insert(0, ip_val)
        self.entries['ip'] = ip_entry
        ip_entry.bind('<FocusOut>', lambda e: self._auto_fill_gateway())
        row += 1

        # Camera Name
        ttk.Label(frame, text="Camera Name:").grid(row=row, column=0, sticky='w', pady=3)
        name_entry = ttk.Entry(frame, width=30)
        name_entry.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
        if camera and camera.get('name'):
            name_entry.insert(0, camera['name'])
        self.entries['name'] = name_entry
        row += 1

        # Gateway — auto-filled from IP (.1)
        ttk.Label(frame, text="Gateway:").grid(row=row, column=0, sticky='w', pady=3)
        gw_entry = ttk.Entry(frame, width=30)
        gw_entry.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
        if camera and camera.get('gateway'):
            gw_entry.insert(0, camera['gateway'])
        elif ip_val and not ip_val.startswith('169.254.'):
            parts = ip_val.split('.')
            if len(parts) == 4:
                gw_entry.insert(0, f"{parts[0]}.{parts[1]}.{parts[2]}.1")
        self.entries['gateway'] = gw_entry
        row += 1

        # Subnet Mask — with quick-select buttons
        ttk.Label(frame, text="Subnet Mask:").grid(row=row, column=0, sticky='w', pady=3)
        subnet_frame = ttk.Frame(frame)
        subnet_frame.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
        subnet_entry = ttk.Entry(subnet_frame, width=18)
        subnet_entry.pack(side=tk.LEFT)
        if camera and camera.get('subnet'):
            subnet_entry.insert(0, camera['subnet'])
        else:
            subnet_entry.insert(0, '255.255.255.0')
        self.entries['subnet'] = subnet_entry
        def set_subnet(mask):
            subnet_entry.delete(0, tk.END)
            subnet_entry.insert(0, mask)
        ttk.Button(subnet_frame, text="/24", width=4,
                   command=lambda: set_subnet('255.255.255.0')).pack(side=tk.LEFT, padx=2)
        ttk.Button(subnet_frame, text="/16", width=4,
                   command=lambda: set_subnet('255.255.0.0')).pack(side=tk.LEFT, padx=2)
        ttk.Button(subnet_frame, text="/8", width=4,
                   command=lambda: set_subnet('255.0.0.0')).pack(side=tk.LEFT, padx=2)
        row += 1

        # Brand check (first 6 of MAC = OUI). v5.0 b2 rethink: the field
        # isn't a per-camera binding anymore — it's a brand-validation hint.
        # Just the first 6 hex chars (the OUI) tells the toolkit "this slot
        # is an Axis camera" (or Bosch, or Hanwha) so it can refuse to
        # program the wrong brand. Empty = no brand-check, accept whatever
        # plugs in. Pre-discovered MAC gets truncated to its OUI for display.
        ttk.Label(frame, text="Brand check (MAC OUI):").grid(row=row, column=0, sticky='w', pady=3)
        mac_frame = ttk.Frame(frame)
        mac_frame.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
        mac_entry = ttk.Entry(mac_frame, width=14)
        mac_entry.pack(side=tk.LEFT)
        # Pre-populate with OUI (first 6 hex) of any existing MAC binding.
        existing_mac = (camera or {}).get('mac', '') or ''
        oui_existing = ''.join(c for c in existing_mac if c not in ':-. ')[:6].upper()
        if oui_existing:
            mac_entry.insert(0, oui_existing)
        self.entries['mac'] = mac_entry
        def _clear_mac():
            mac_entry.delete(0, tk.END)
        ttk.Button(mac_frame, text="Clear", width=7,
                   command=_clear_mac).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Label(frame, text="(first 6 hex chars of MAC — used to confirm the brand. Empty = accept any brand.)",
                  foreground='gray', font=('Helvetica', 8)).grid(
            row=row + 1, column=1, sticky='w', padx=(10, 0))
        row += 2

        # Remaining fields
        for label, key in [("New IP (for updates):", "new_ip"),
                           ("Hostname (optional):", "hostname"),
                           ("Model (optional):", "model"),
                           ("Switch (optional):", "switch"),
                           ("Switch port (optional):", "port")]:
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', pady=3)
            entry = ttk.Entry(frame, width=30)
            entry.grid(row=row, column=1, sticky='ew', pady=3, padx=(10, 0))
            if camera and camera.get(key):
                entry.insert(0, camera[key])
            self.entries[key] = entry
            row += 1
        
        # DHCP checkbox after the form fields
        next_row = row
        self.dhcp_var = tk.BooleanVar(value=False)
        if camera and camera.get('dhcp', '').lower() == 'yes':
            self.dhcp_var.set(True)
        
        dhcp_frame = ttk.Frame(frame)
        dhcp_frame.grid(row=next_row, column=0, columnspan=2, sticky='w', pady=(8, 0))
        self.dhcp_check = ttk.Checkbutton(dhcp_frame, text="DHCP Enabled", variable=self.dhcp_var)
        self.dhcp_check.pack(side=tk.LEFT)
        ttk.Label(dhcp_frame, text="(uncheck to set static IP during programming)", 
                 foreground='gray', font=('Helvetica', 8)).pack(side=tk.LEFT, padx=(10, 0))
        
        frame.columnconfigure(1, weight=1)
        
        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=next_row + 1, column=0, columnspan=2, pady=(20, 0))
        ttk.Button(btn_frame, text="Save", command=self.save).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.cancel).pack(side=tk.LEFT, padx=5)
        
        self.entries['name'].focus_set()
        self.bind("<Return>", lambda e: self.save())
        self.bind("<Escape>", lambda e: self.cancel())
        self.wait_window(self)
    
    def _auto_fill_gateway(self):
        """Auto-fill gateway from IP address (replace last octet with .1) if gateway is empty."""
        try:
            ip = self.entries['ip'].get().strip()
            gw = self.entries['gateway'].get().strip()
            if ip and (not gw or gw == '0.0.0.0') and not ip.startswith('169.254.'):
                parts = ip.split('.')
                if len(parts) == 4 and all(p.isdigit() for p in parts):
                    self.entries['gateway'].delete(0, 'end')
                    self.entries['gateway'].insert(0, f"{parts[0]}.{parts[1]}.{parts[2]}.1")
        except:
            pass

    def validate_ip(self, ip):
        if not ip: return True  # Empty is OK for optional fields
        pattern = r'^(\d{1,3}\.){3}\d{1,3}$'
        if not re.match(pattern, ip): return False
        parts = ip.split('.')
        return all(0 <= int(p) <= 255 for p in parts)
    
    def save(self):
        # Validate
        name = self.entries['name'].get().strip()
        ip = self.entries['ip'].get().strip()
        
        if not name:
            messagebox.showwarning("Required", "Camera Name is required")
            self.entries['name'].focus_set()
            return
        
        if not ip:
            messagebox.showwarning("Required", "IP Address is required")
            return
        
        if not self.validate_ip(ip):
            messagebox.showwarning("Invalid", "IP Address format is invalid")
            return
        
        gateway = self.entries['gateway'].get().strip()
        if gateway and not self.validate_ip(gateway):
            messagebox.showwarning("Invalid", "Gateway format is invalid")
            self.entries['gateway'].focus_set()
            return
        
        # Track what user actually changed
        pending = []
        if self.camera:
            new_hostname = self.entries['hostname'].get().strip()
            if new_hostname and new_hostname != self.camera.get('hostname', ''):
                pending.append('hostname')
            new_dhcp = 'Yes' if self.dhcp_var.get() else 'No'
            if new_dhcp != self.camera.get('dhcp', 'No'):
                pending.append('dhcp')
            new_ip_val = self.entries['new_ip'].get().strip()
            if new_ip_val:
                pending.append('ip')
        
        self.result = {
            'name': name,
            'hostname': self.entries['hostname'].get().strip(),
            'ip': ip,
            'gateway': gateway,
            'subnet': self.entries['subnet'].get().strip(),
            'model': self.entries['model'].get().strip(),
            'new_ip': self.entries['new_ip'].get().strip(),
            'dhcp': 'Yes' if self.dhcp_var.get() else 'No',
            'serial': self.camera.get('serial', '') if self.camera else '',
            # v5.0 b2: MAC field is the 6-hex OUI for brand validation, not a
            # per-camera binding. Strip non-hex, uppercase, cap at 6 chars.
            # Empty stays empty = no brand check.
            # v5.3.0: a FULL MAC (from the sheet or the port map) must survive
            # an edit — Switch Loading matches on it. Untouched OUI = keep the
            # row's full MAC; a typed 12-hex MAC is kept whole.
            'mac': self._mac_result(),
            'brand': self.camera.get('brand', 'axis') if self.camera else 'axis',
            'pending': pending,
            'processed': False,
            'switch': self.entries['switch'].get().strip(),
            'port': self.entries['port'].get().strip(),
        }
        self.destroy()

    def _mac_result(self):
        typed = ''.join(c for c in self.entries['mac'].get().strip()
                        if c in '0123456789abcdefABCDEF').upper()
        existing = ''.join(c for c in (self.camera or {}).get('mac', '') or ''
                           if c in '0123456789abcdefABCDEF').upper()
        if len(existing) == 12 and typed == existing[:6]:
            return (self.camera or {}).get('mac', '')
        if len(typed) == 12:
            return ':'.join(typed[i:i + 2] for i in range(0, 12, 2))
        return typed[:6]
    
    def cancel(self):
        self.result = None
        self.destroy()


# ============================================================================
# LLDP SWITCH PORT DISCOVERY
# ============================================================================

class LldpDiscoveryDialog(tk.Toplevel):
    """Listens for LLDP frames to identify the connected switch and port.
    Uses pktmon (built-in Windows 10/11) for packet capture."""

    CAPTURE_TIMEOUT = 35  # LLDP default interval is 30s

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Identify Switch Port (LLDP)")
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)
        self._thread = None
        self._cancel = threading.Event()
        self._temp_files = []
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        frame = ttk.Frame(self, padding=15)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="LLDP Switch Port Discovery",
                  font=('Helvetica', 14, 'bold')).pack(anchor='w')
        ttk.Label(frame, text="Listens for LLDP advertisements from connected switches.\n"
                  "Most managed switches broadcast every 30 seconds.",
                  foreground='gray', font=('Helvetica', 9)).pack(anchor='w', pady=(2, 10))

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(0, 8))
        self.listen_btn = ttk.Button(btn_frame, text="Start Listening",
                                      command=self._start)
        self.listen_btn.pack(side=tk.LEFT)
        self.stop_btn = ttk.Button(btn_frame, text="Stop",
                                    command=self._stop, state='disabled')
        self.stop_btn.pack(side=tk.LEFT, padx=(10, 0))

        self.status_var = tk.StringVar(value="Ready.")
        ttk.Label(frame, textvariable=self.status_var,
                  font=('Helvetica', 10)).pack(anchor='w')
        self.progress = ttk.Progressbar(frame, mode='determinate',
                                         maximum=self.CAPTURE_TIMEOUT)
        self.progress.pack(fill=tk.X, pady=(4, 10))

        results_lf = ttk.LabelFrame(frame, text="Results", padding=8)
        results_lf.pack(fill=tk.BOTH, expand=True)
        self.results_text = tk.Text(results_lf, height=14, width=65,
                                     state='disabled', font=('Consolas', 10),
                                     wrap='word')
        scroll = ttk.Scrollbar(results_lf, orient='vertical',
                                command=self.results_text.yview)
        self.results_text.configure(yscrollcommand=scroll.set)
        self.results_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        bottom = ttk.Frame(frame)
        bottom.pack(fill=tk.X, pady=(8, 0))
        self.copy_btn = ttk.Button(bottom, text="Copy to Clipboard",
                                    command=self._copy, state='disabled')
        self.copy_btn.pack(side=tk.RIGHT)
        ttk.Button(bottom, text="Close",
                   command=self._on_close).pack(side=tk.RIGHT, padx=(0, 8))

        # Use _center_on_parent for multi-monitor correctness + content-aware sizing
        _center_on_parent(self, parent, 580, 500)

    def _start(self):
        self._cancel.clear()
        self.listen_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.copy_btn.config(state='disabled')
        self.progress['value'] = 0
        self._set_results("")
        self.status_var.set("Starting packet capture...")
        self._thread = threading.Thread(target=self._capture_worker, daemon=True)
        self._thread.start()
        self._tick(0)

    def _tick(self, elapsed):
        if self._cancel.is_set() or self._thread is None or not self._thread.is_alive():
            return
        self.progress['value'] = elapsed
        remaining = self.CAPTURE_TIMEOUT - elapsed
        self.status_var.set(f"Listening for LLDP frames... {remaining}s remaining")
        if elapsed < self.CAPTURE_TIMEOUT:
            self.after(1000, self._tick, elapsed + 1)

    def _stop(self):
        self._cancel.set()
        self.stop_btn.config(state='disabled')
        self.status_var.set("Stopping capture...")

    def _on_close(self):
        self._cancel.set()
        self.after(500, self.destroy)

    def _set_results(self, text):
        self.results_text.config(state='normal')
        self.results_text.delete('1.0', tk.END)
        if text:
            self.results_text.insert('1.0', text)
        self.results_text.config(state='disabled')

    def _copy(self):
        text = self.results_text.get('1.0', tk.END).strip()
        if text:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.status_var.set("Copied to clipboard!")

    def _capture_worker(self):
        """Background thread: capture LLDP via pktmon, parse results."""
        import subprocess as sp
        import tempfile

        etl = tempfile.mktemp(suffix='.etl')
        pcap = tempfile.mktemp(suffix='.pcapng')
        self._temp_files = [etl, pcap]
        kw = dict(capture_output=True, timeout=10,
                  creationflags=0x08000000)  # CREATE_NO_WINDOW

        try:
            # Clean slate
            sp.run(['pktmon', 'stop'], **kw)
            sp.run(['pktmon', 'filter', 'remove'], **kw)

            # Filter for LLDP EtherType 0x88CC.
            # Modern pktmon (Win10 2004+ / Win11) uses -d for ethertype/datalink;
            # older versions used -t. Try new syntax first, fall back to old.
            r = sp.run(['pktmon', 'filter', 'add', 'LLDP', '-d', '0x88CC'], **kw)
            if r.returncode != 0:
                # Fallback to legacy syntax for pre-2004 pktmon
                r = sp.run(['pktmon', 'filter', 'add', 'LLDP', '-t', '0x88CC'], **kw)
            if r.returncode != 0:
                self.after(0, self._done, None,
                           "pktmon filter failed:\n" +
                           r.stderr.decode(errors='replace') +
                           "\n(Need Windows 10 2004+ or Windows 11, with admin rights.)")
                return

            # Start capture
            r = sp.run(['pktmon', 'start', '-c', '--pkt-size', '512',
                         '-f', etl], **kw)
            if r.returncode != 0:
                self.after(0, self._done, None,
                           "pktmon start failed:\n" +
                           r.stderr.decode(errors='replace'))
                return

            # Wait for frames or cancellation
            t0 = time.time()
            while time.time() - t0 < self.CAPTURE_TIMEOUT:
                if self._cancel.is_set():
                    break
                time.sleep(0.5)

            sp.run(['pktmon', 'stop'], **kw)
            time.sleep(0.3)

            # Convert ETL -> pcapng
            sp.run(['pktmon', 'etl2pcap', etl, '-o', pcap], **kw)

            if not os.path.exists(pcap) or os.path.getsize(pcap) < 100:
                self.after(0, self._done, [], None)
                return

            # Parse
            packets = self._read_pcapng(pcap)
            results = []
            seen = set()
            for pkt in packets:
                info = self._parse_lldp(pkt)
                if info:
                    key = (info['switch_name'], info['port_id'])
                    if key not in seen:
                        seen.add(key)
                        results.append(info)

            self.after(0, self._done, results, None)

        except Exception as e:
            self.after(0, self._done, None, f"Error: {e}")
        finally:
            try:
                sp.run(['pktmon', 'filter', 'remove'], capture_output=True,
                       timeout=5, creationflags=0x08000000)
            except:
                pass
            for f in self._temp_files:
                try:
                    os.remove(f)
                except:
                    pass

    def _done(self, results, error):
        """Main-thread callback when capture finishes."""
        self.listen_btn.config(state='normal')
        self.stop_btn.config(state='disabled')
        self.progress['value'] = self.CAPTURE_TIMEOUT

        if error:
            self.status_var.set("Capture failed.")
            self._set_results(error)
            return

        if not results:
            self.status_var.set("No LLDP frames received.")
            self._set_results(
                "No LLDP advertisements detected.\n\n"
                "Possible causes:\n"
                "  - LLDP is not enabled on the switch\n"
                "  - Not connected via wired Ethernet\n"
                "  - Switch interval > 35s — try again\n"
                "  - Some unmanaged switches don't support LLDP")
            return

        self.status_var.set(f"Found {len(results)} switch port(s)!")
        self.copy_btn.config(state='normal')

        lines = []
        for i, r in enumerate(results):
            if i > 0:
                lines.append("\n" + "\u2500" * 48)
            lines.append(f"Switch Name : {r['switch_name'] or '(not advertised)'}")
            lines.append(f"Port ID     : {r['port_id'] or '(not advertised)'}")
            if r['port_desc']:
                lines.append(f"Port Desc   : {r['port_desc']}")
            if r['chassis_id']:
                lines.append(f"Chassis ID  : {r['chassis_id']}")
            lines.append(f"Switch MAC  : {r['switch_mac']}")
            if r['mgmt_ip']:
                lines.append(f"Mgmt IP     : {r['mgmt_ip']}")
            if r['vlan']:
                lines.append(f"VLAN        : {r['vlan']}")
            if r['system_desc']:
                # Truncate long sysDescr to keep it readable
                desc = r['system_desc']
                if len(desc) > 120:
                    desc = desc[:117] + '...'
                lines.append(f"System      : {desc}")

        self._set_results('\n'.join(lines))

    @staticmethod
    def _read_pcapng(filepath):
        """Extract raw packet data from a pcapng file."""
        packets = []
        with open(filepath, 'rb') as f:
            data = f.read()
        offset = 0
        while offset + 12 <= len(data):
            btype = struct.unpack('<I', data[offset:offset + 4])[0]
            blen = struct.unpack('<I', data[offset + 4:offset + 8])[0]
            if blen < 12 or offset + blen > len(data):
                break
            if btype == 0x00000006:  # Enhanced Packet Block
                if offset + 28 <= len(data):
                    cap_len = struct.unpack('<I', data[offset + 20:offset + 24])[0]
                    end = offset + 28 + cap_len
                    if end <= len(data):
                        packets.append(data[offset + 28:end])
            offset += blen
        return packets

    @staticmethod
    def _parse_lldp(frame):
        """Parse LLDP TLVs from a raw Ethernet frame."""
        if len(frame) < 16:
            return None

        # Standard Ethernet: dst(6) src(6) ethertype(2)
        ethertype = struct.unpack('!H', frame[12:14])[0]
        payload_off = 14

        # Skip 802.1Q tag
        if ethertype == 0x8100 and len(frame) >= 18:
            ethertype = struct.unpack('!H', frame[16:18])[0]
            payload_off = 18

        # pktmon may prepend metadata — scan for 0x88CC in first 64 bytes
        if ethertype != 0x88CC:
            for i in range(12, min(64, len(frame) - 1)):
                if frame[i] == 0x88 and frame[i + 1] == 0xCC:
                    payload_off = i + 2
                    ethertype = 0x88CC
                    break
        if ethertype != 0x88CC:
            return None

        # Source MAC is 6 bytes before ethertype
        mac_start = payload_off - 8  # src is 6 bytes before the 2-byte ethertype
        if mac_start < 0:
            mac_start = 6
        src_mac = frame[mac_start:mac_start + 6]

        r = {'switch_mac': ':'.join(f'{b:02X}' for b in src_mac),
             'switch_name': '', 'port_id': '', 'port_desc': '',
             'system_desc': '', 'mgmt_ip': '', 'chassis_id': '',
             'ttl': 0, 'vlan': ''}

        off = payload_off
        while off + 2 <= len(frame):
            hdr = struct.unpack('!H', frame[off:off + 2])[0]
            ttype = (hdr >> 9) & 0x7F
            tlen = hdr & 0x01FF
            off += 2
            if ttype == 0:
                break
            if off + tlen > len(frame):
                break
            val = frame[off:off + tlen]
            off += tlen

            if ttype == 1 and len(val) > 1:        # Chassis ID
                sub = val[0]
                if sub == 4 and len(val) >= 7:
                    r['chassis_id'] = ':'.join(f'{b:02X}' for b in val[1:7])
                elif sub == 5 and len(val) >= 6 and val[1] == 1:
                    r['chassis_id'] = socket.inet_ntoa(val[2:6])
                else:
                    r['chassis_id'] = val[1:].decode('utf-8', errors='replace').rstrip('\x00')

            elif ttype == 2 and len(val) > 1:       # Port ID
                sub = val[0]
                if sub == 3 and len(val) >= 7:
                    r['port_id'] = ':'.join(f'{b:02X}' for b in val[1:7])
                else:
                    r['port_id'] = val[1:].decode('utf-8', errors='replace').rstrip('\x00')

            elif ttype == 3 and len(val) >= 2:      # TTL
                r['ttl'] = struct.unpack('!H', val[:2])[0]

            elif ttype == 4:                         # Port Description
                r['port_desc'] = val.decode('utf-8', errors='replace').rstrip('\x00')

            elif ttype == 5:                         # System Name
                r['switch_name'] = val.decode('utf-8', errors='replace').rstrip('\x00')

            elif ttype == 6:                         # System Description
                r['system_desc'] = val.decode('utf-8', errors='replace').rstrip('\x00')

            elif ttype == 8 and len(val) >= 6:       # Management Address
                if val[0] >= 5 and val[1] == 1:
                    r['mgmt_ip'] = socket.inet_ntoa(val[2:6])

            elif ttype == 127 and len(val) >= 6:     # Org-specific
                oui, sub = val[0:3], val[3]
                if oui == b'\x00\x80\xc2' and sub == 1:       # Port VLAN ID
                    r['vlan'] = str(struct.unpack('!H', val[4:6])[0])
                elif oui == b'\x00\x80\xc2' and sub == 3 and len(val) >= 7:  # VLAN Name
                    vid = struct.unpack('!H', val[4:6])[0]
                    nlen = val[6]
                    vname = val[7:7 + nlen].decode('utf-8', errors='replace') if nlen else ''
                    r['vlan'] = f"{vid}" + (f" ({vname})" if vname else '')

        return r


# ============================================================================
# SWITCH PORT MAP (v5.3.0) — "the port decides the camera"
# ============================================================================
class SwitchPortMapDialog(tk.Toplevel):
    """Read the PoE switch the cameras hang off and line its ports up against
    the camera list: the list row for (switch, port) gives the name, IP,
    gateway and mask; the switch gives the MAC. Then Switch Loading can match
    every camera by MAC, and a camera that never shows up has a port number
    next to its name.

    Born on a 7-switch / 151-camera site where the integrator sheet's MAC
    column was wrong for every single camera and the physical ports were
    right. Also: PoE-cycle a port, find the switch's address, say where this
    PC is plugged in, and plan the second pass (this PC occupies one camera
    port; that camera is done last from a port whose camera is finished)."""

    PROFILES = [('edgecore', 'Edgecore / Accton'), ('cisco', 'Cisco'), ('aruba', 'Aruba / HPE'), ('generic', 'Other')]

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Switch Port Map")
        self.transient(parent)
        self.resizable(True, True)
        self._cancel = threading.Event()
        self._busy = False
        self._result = None
        self._read = None
        self._key = ''
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        s = app.settings

        frame = ttk.Frame(self, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frame, text="Switch Port Map", font=('Helvetica', 14, 'bold')).pack(anchor='w')
        ttk.Label(frame, text="Read the switch, see which camera is on which port, and fill the MACs in the "
                              "camera list from the ports. The list row for a port gives the name and IP; the "
                              "switch gives the MAC. Plug this PC into a CAMERA port, not an uplink.",
                  foreground='gray', font=('Helvetica', 9), wraplength=900, justify='left').pack(anchor='w', pady=(2, 8))

        top = ttk.Frame(frame)
        top.pack(fill=tk.X)
        ttk.Label(top, text="Switch in the list:").grid(row=0, column=0, sticky='w', pady=2)
        self.switch_var = tk.StringVar()
        self.switch_cb = ttk.Combobox(top, textvariable=self.switch_var, width=28, state='readonly')
        self.switch_cb.grid(row=0, column=1, sticky='w', padx=(6, 14), pady=2)
        ttk.Label(top, text="Switch IP:").grid(row=0, column=2, sticky='w')
        self.ip_var = tk.StringVar(value=s.get('general', 'switch_ip') or '')
        ttk.Entry(top, textvariable=self.ip_var, width=18).grid(row=0, column=3, sticky='w', padx=(6, 6))
        self.find_btn = ttk.Button(top, text="Find my switch", command=self._find)
        self.find_btn.grid(row=0, column=4, sticky='w')

        ttk.Label(top, text="SNMP community:").grid(row=1, column=0, sticky='w', pady=2)
        self.comm_var = tk.StringVar(value=s.get('general', 'switch_community') or 'public')
        ttk.Entry(top, textvariable=self.comm_var, width=16).grid(row=1, column=1, sticky='w', padx=(6, 14), pady=2)
        ttk.Label(top, text="Telnet user / password:").grid(row=1, column=2, sticky='w')
        tp = ttk.Frame(top)
        tp.grid(row=1, column=3, columnspan=2, sticky='w', padx=(6, 0))
        self.tuser_var = tk.StringVar(value=s.get('general', 'switch_telnet_user') or '')
        self.tpass_var = tk.StringVar(value=s.get('general', 'switch_telnet_password') or '')
        ttk.Entry(tp, textvariable=self.tuser_var, width=10).pack(side=tk.LEFT)
        ttk.Entry(tp, textvariable=self.tpass_var, width=12, show='*').pack(side=tk.LEFT, padx=(4, 8))
        ttk.Label(tp, text="type:").pack(side=tk.LEFT)
        self.prof_var = tk.StringVar(value=s.get('general', 'switch_profile') or 'edgecore')
        self.prof_cb = ttk.Combobox(tp, textvariable=self.prof_var, width=16, state='readonly',
                                    values=[k for k, _ in self.PROFILES])
        self.prof_cb.pack(side=tk.LEFT, padx=(4, 0))

        btns = ttk.Frame(frame)
        btns.pack(fill=tk.X, pady=(8, 4))
        self.read_btn = ttk.Button(btns, text="📖 Read switch", command=self._read_switch)
        self.read_btn.pack(side=tk.LEFT)
        self.assign_btn = ttk.Button(btns, text="→ Fill MACs in the camera list by port", command=self._assign, state='disabled')
        self.assign_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.poe_btn = ttk.Button(btns, text="⚡ PoE cycle selected port", command=self._poe, state='disabled')
        self.poe_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.export_btn = ttk.Button(btns, text="💾 Export port map", command=self._export, state='disabled')
        self.export_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.sl_btn = ttk.Button(btns, text="⚡ Start Switch Loading", command=self._start_sl)
        self.sl_btn.pack(side=tk.RIGHT)

        self.status_var = tk.StringVar(value="Pick the switch, plug this PC into one of its camera ports, click Read switch.")
        ttk.Label(frame, textvariable=self.status_var, font=('Helvetica', 10)).pack(anchor='w')

        cols = ('port', 'status', 'mac', 'vendor', 'ip', 'expected', 'flags')
        self.tree = ttk.Treeview(frame, columns=cols, show='headings', height=18, selectmode='browse')
        for c, t, w in (('port', 'Port', 50), ('status', 'Status', 110), ('mac', 'MAC on port', 140),
                        ('vendor', 'Vendor', 80), ('ip', 'Answers at', 110), ('expected', 'List says (name → IP)', 220),
                        ('flags', 'Notes', 420)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor='w')
        vsb = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, pady=(4, 0))
        vsb.pack(side=tk.RIGHT, fill=tk.Y, pady=(4, 0))
        self.tree.tag_configure('ok', foreground='#2E7D32')
        self.tree.tag_configure('warn', foreground='#E65100')
        self.tree.tag_configure('bad', foreground='#C62828')
        self.tree.tag_configure('dim', foreground='#9E9E9E')
        self.tree.tag_configure('me', foreground='#1565C0')

        self.advice_var = tk.StringVar(value='')
        ttk.Label(self, textvariable=self.advice_var, foreground='#1565C0', font=('Helvetica', 10, 'bold'),
                  wraplength=980, justify='left', padding=(12, 4)).pack(fill=tk.X, side=tk.BOTTOM)
        self._fill_switches()
        _center_on_parent(self, parent, 1100, 640)

    # ------------------------------------------------------------ helpers
    def _log(self, m):
        try:
            self.app.log(m)
        except Exception:
            pass

    def _set_status(self, m):
        self.after(0, lambda: self.status_var.set(m))

    def _fill_switches(self):
        cams = self.app.camera_data.get_all()
        keys = sorted({str(c.get('switch') or '').strip() for c in cams if str(c.get('switch') or '').strip()},
                      key=lambda k: (switchlib.switch_no(k) is None, switchlib.switch_no(k) or 0, k))
        with_ports = len(self.app.camera_data.rows_with_ports())
        values = keys if keys else []
        values = values + ['(every row with a port)']
        self.switch_cb['values'] = values
        self.switch_var.set(values[0])
        if not with_ports:
            self.status_var.set("The camera list has no Switch / Port columns. Import the sheet with them "
                                "(Smart Import maps 'Switch' and 'Switch Port'), or the port map can only show who is where.")

    def _switch_key(self):
        v = self.switch_var.get()
        return '' if v.startswith('(') else v

    def _creds(self):
        return (self.ip_var.get().strip(), self.comm_var.get().strip(), self.tuser_var.get().strip(),
                self.tpass_var.get(), self.prof_var.get().strip() or 'generic')

    def _save_creds(self):
        ip, comm, tu, tpw, prof = self._creds()
        s = self.app.settings
        s.set('general', 'switch_ip', ip)
        s.set('general', 'switch_community', comm)
        s.set('general', 'switch_telnet_user', tu)
        s.set('general', 'switch_telnet_password', tpw)
        s.set('general', 'switch_profile', prof)

    def _subnets(self):
        """The camera subnets of the selected switch's rows (the switch usually lives in one)."""
        import ipaddress
        nets = []
        key = self._switch_key()
        for c in self.app.camera_data.get_all():
            if key and not switchlib.same_switch(c.get('switch'), key):
                continue
            if not key and not c.get('port'):
                continue
            try:
                n = ipaddress.ip_network(f"{c.get('ip')}/{c.get('subnet') or '255.255.255.0'}", strict=False)
                if n not in nets:
                    nets.append(n)
            except Exception:
                pass
        return nets

    def _busy_on(self, on):
        self._busy = on
        for b in (self.read_btn, self.find_btn):
            b.config(state='disabled' if on else 'normal')

    # ------------------------------------------------------------ find
    def _find(self):
        if self._busy:
            return
        self._busy_on(True)
        self._set_status("Looking for the switch: LLDP, the usual addresses, then a sweep of the camera subnet…")
        nets = self._subnets()
        hints = [h for h in (self.ip_var.get().strip(),) if h]
        ip, comm, tu, tpw, prof = self._creds()

        def work():
            try:
                found = switchlib.find_switch(nets, hints=hints, community=comm, telnet_user=tu,
                                              telnet_password=tpw, lldp_seconds=35 if _is_admin_windows() else 0,
                                              cancel=self._cancel, log=self._log)
            except Exception as e:
                found = []
                self._log(f"find switch: {e}")
            def done():
                self._busy_on(False)
                if not found:
                    self.status_var.set("No switch found. Type its IP (usually the top host of the camera subnet) and Read.")
                    return
                best = found[0]
                self.ip_var.set(best['ip'])
                self.status_var.set(f"Switch candidates: " + '; '.join(
                    f"{f['ip']} ({f['via']}{', ' + f['sysname'] if f['sysname'] else ''})" for f in found[:4])
                    + ". Best one is filled in — click Read switch.")
            self.after(0, done)
        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------ read
    def _read_switch(self):
        if self._busy:
            return
        ip, comm, tu, tpw, prof = self._creds()
        if not ip:
            messagebox.showwarning("Switch IP", "Type the switch's IP, or click Find my switch.", parent=self)
            return
        self._save_creds()
        self._key = self._switch_key()
        self._busy_on(True)
        self._set_status(f"Reading {ip}…")
        key = self._key
        cams = self.app.camera_data.get_all()

        def work():
            res = switchlib.read_switch(ip, community=comm, telnet_user=tu, telnet_password=tpw, profile=prof, log=self._log)
            live = {}
            if res['ok']:
                # wake the ARP table: ping the rows' target IPs for this switch, then ask
                # each one that answers who it is (model + MAC), so the map shows where
                # every camera currently answers.
                self._set_status(f"Read {len(res['table'])} MACs from {res['sysname'] or ip} via {res['via']}; checking who answers…")
                targets = []
                for rows in switchlib.rows_for_switch(cams, key).values():
                    for c in rows:
                        if c.get('ip'):
                            targets.append(c['ip'])
                fip = getattr(self.app.protocol, 'FACTORY_IP', '')
                if fip:
                    targets.append(fip)
                from concurrent.futures import ThreadPoolExecutor
                with ThreadPoolExecutor(max_workers=32) as ex:
                    alive = [t for t, ok in zip(targets, ex.map(lambda t: switchlib.ping(t, 500), targets)) if ok]
                arp = switchlib.arp_table()
                arp_rev = {v: k for k, v in arp.items()}
                for t in alive:
                    try:
                        info = self.app.protocol.probe_unrestricted(t) or {}
                    except Exception:
                        info = {}
                    m = switchlib.norm_mac(info.get('mac') or '') or arp_rev.get(t, '')
                    if m:
                        live[m] = {'ip': t, 'model': info.get('model', '')}
                for m, a in arp.items():
                    live.setdefault(m, {'ip': a, 'model': ''})
            self.after(0, lambda: self._show(res, live))
        threading.Thread(target=work, daemon=True).start()

    def _show(self, res, live):
        self._busy_on(False)
        self._read = res
        self.tree.delete(*self.tree.get_children())
        if not res['ok']:
            self.status_var.set("Could not read the switch: " + '; '.join(res['errors'] or ['no answer']))
            self.assign_btn.config(state='disabled')
            return
        cams = self.app.camera_data.get_all()
        extra = tuple(':'.join(f'{b:02x}' for b in o) for o in (getattr(self.app.protocol, 'MAC_OUIS', None) or []))
        result = switchlib.assign_by_port(cams, res['table'], switch_key=self._key,
                                          laptop_macs=switchlib.my_macs(), live=live, extra_ouis=extra)
        self._result = result
        n_match = n_wins = n_dark = 0
        for r in result['ports']:
            st = r['status']
            cam = r.get('cam')
            exp = f"{cam.get('name', '?')} → {cam.get('ip', '?')}" if cam else ''
            tag = 'dim'
            if st.startswith('MATCH'):
                tag = 'ok'; n_match += 1
            elif st.startswith(('PORT WINS', 'NEW MAC')):
                tag = 'warn'; n_wins += 1
            elif st.startswith(('DARK', 'NOT A CAMERA', 'CABLING', 'MODEL?')):
                tag = 'bad'; n_dark += st.startswith('DARK')
            elif st == 'THIS PC':
                tag = 'me'
            self.tree.insert('', 'end', iid=str(r['port']), values=(
                r['port'], st, r['mac'], r['vendor'], r['ip'], exp, '; '.join(r['flags'])), tags=(tag,))
        name = res['sysname'] or self.ip_var.get()
        listed = f" The list calls it {self._key}." if (self._key and res['sysname'] and
                                                               not switchlib.same_switch(self._key, res['sysname'])) else ''
        self.status_var.set(f"{name} via {res['via']}: {len(res['table'])} MACs, {len(result['assign'])} cameras matched to list rows "
                            f"({n_match} as listed, {n_wins} where the port wins over the list), {n_dark} dark ports."
                            f"{listed}" + (f" This PC is on port {', '.join(map(str, sorted(result['laptop_ports'])))}." if result['laptop_ports'] else ''))
        for n in result['notes']:
            self._log(f"port map: {n}")
        if result['laptop_on_camera_port'] is None and result['notes']:
            self.advice_var.set(result['notes'][-1])
        else:
            self.advice_var.set(switchlib.next_pass_advice(result, cams, self._key))
        self.assign_btn.config(state='normal' if result['assign'] else 'disabled')
        self.export_btn.config(state='normal')
        self.poe_btn.config(state='normal')

    # ------------------------------------------------------------ assign
    def _assign(self):
        if not self._result:
            return
        assign = self._result['assign']
        wins = [(c, m, f) for c, m, f in assign if switchlib.norm_mac(c.get('mac', '')) not in ('', m)]
        msg = (f"Write {len(assign)} MAC(s) into the camera list from the switch ports?\n\n"
               f"{len(wins)} row(s) currently hold a DIFFERENT MAC and will be overwritten "
               f"(the port decides the camera; the sheet's MAC column was wrong for every camera on the site this was built on).")
        if not messagebox.askyesno("Fill MACs by port", msg, parent=self):
            return
        cams = self.app.camera_data.get_all()
        cleared = 0
        for cam, mac, flags in assign:
            for other in cams:
                if other is not cam and switchlib.norm_mac(other.get('mac', '')) == mac:
                    other['mac'] = ''
                    cleared += 1
            cam['mac'] = mac
            if self._key and not cam.get('switch'):
                cam['switch'] = self._key
        self.app.camera_data.save()
        self.app.refresh_camera_list()
        self._log(f"Port map: {len(assign)} MAC(s) written from switch ports" + (f", {cleared} other row(s) had that MAC and were cleared" if cleared else ''))
        self.status_var.set(f"{len(assign)} MAC(s) written to the camera list. Switch Loading can match them now.")
        self._show(self._read, {m: {'ip': r['ip'], 'model': r['model']} for r in self._result['ports'] for m in [r['mac']] if m})

    # ------------------------------------------------------------ PoE
    def _poe(self):
        sel = self.tree.selection()
        if not sel or self._busy:
            return
        port = int(sel[0])
        ip, comm, tu, tpw, prof = self._creds()
        row = next((r for r in (self._result or {}).get('ports', []) if r['port'] == port), None)
        if row and row['status'] == 'THIS PC':
            messagebox.showwarning("That is this PC's port", "Cycling your own port drops this PC off the switch.", parent=self)
            return
        who = (row or {}).get('cam', {}) or {}
        if not messagebox.askyesno("PoE cycle", f"Power port {port} off for 6 s and back on?\n\n"
                                   f"{who.get('name', 'The camera there')} reboots and announces itself again "
                                   f"(DHCP / link-local), which is what discovery listens for.", parent=self):
            return
        self._busy_on(True)
        self._set_status(f"PoE cycling port {port}…")
        wcomm = comm if comm != 'public' else 'private'

        def work():
            ok, how = switchlib.poe_cycle(ip, port, community=wcomm, telnet_user=tu, telnet_password=tpw,
                                          profile=prof, ifname=(row or {}).get('port_token', ''), log=self._log)
            self.after(0, lambda: (self._busy_on(False), self.status_var.set(
                f"Port {port} power-cycled ({how})." if ok else f"Could not cycle port {port}: {how}")))
        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------ export
    def _export(self):
        if not self._result:
            return
        name = (self._read or {}).get('sysname') or self.ip_var.get().replace('.', '_')
        safe = re.sub(r'[^A-Za-z0-9_.-]+', '_', name)
        path = EXPORT_DIR / f"switch_ports_{safe}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        try:
            with open(path, 'w', newline='', encoding='utf-8') as f:
                w = csv.writer(f)
                w.writerow(['Switch', 'Port', 'Status', 'MAC', 'Vendor', 'AnswersAt', 'Model', 'ListName', 'ListIP', 'Notes'])
                for r in self._result['ports']:
                    cam = r.get('cam') or {}
                    w.writerow([name, r['port'], r['status'], r['mac'], r['vendor'], r['ip'], r['model'],
                                cam.get('name', ''), cam.get('ip', ''), '; '.join(r['flags'])])
            self.status_var.set(f"Port map saved: {path}")
            self._log(f"Port map exported to {path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e), parent=self)

    def _start_sl(self):
        self._on_close()
        try:
            self.app.start_switch_loading_wizard()
        except Exception as e:
            self._log(f"Switch Loading did not start: {e}")

    def _on_close(self):
        self._cancel.set()
        try:
            self._save_creds()
        except Exception:
            pass
        self.destroy()


# ============================================================================
# MAIN APPLICATION
# ============================================================================
class CCTVToolkitApp:
    def __init__(self, root):
        self.root = root
        # v4.5.3 — initialize log infrastructure FIRST so anything later in
        # __init__ that logs (icon loader, startup banner, migration notice,
        # etc.) doesn't AttributeError on self.log_queue. Was previously
        # initialized later, which broke the new icon-loader success log.
        self.log_queue = queue.Queue()
        self.cancel_flag = False
        # v4.6.0b6 — wizard re-entry guard. True while any programming run
        # thread is alive; gates start_program_wizard / start_program_wizard_classic
        # so a click on Program while one is already running can't spawn a
        # second concurrent run() thread.
        self._wizard_running = False
        # v4.5.3 — visible build identifier in title. CI injects APP_VERSION
        # at build time (e.g. "4.5.3b6.f5178c4" for beta, "4.5.3" for stable)
        # so this shows the running build's identifier without the operator
        # having to open Help → About. Beta / dev / rc builds get a "⚠ BETA"
        # suffix that's hard to miss at a glance.
        title_v = APP_VERSION
        # Stable = strictly major.minor.patch (e.g. "4.5.3"). Anything else
        # has been injected by CI for a beta/dev/rc/manual build.
        is_stable_format = bool(re.match(r'^\d+\.\d+\.\d+$', title_v))
        if not is_stable_format:
            title_v = f"{title_v} ⚠ BETA"
        self._title_version = title_v
        self.root.title(f"CCTV IP Toolkit v{title_v} - Brian Preston")
        self.root.geometry("1200x800")
        self.root.minsize(1000, 700)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        
        # Start maximized
        try:
            self.root.state('zoomed')
        except tk.TclError:
            # Fallback: get screen size and set geometry
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            self.root.geometry(f"{sw}x{sh}+0+0")
        
        # Set the window/taskbar icon. v4.5.3 robustness: previously this used
        # iconbitmap() with a bare except:pass, which silently fell back to the
        # default Tk feather whenever the ICO contained PNG-encoded sub-images
        # (Tk's iconbitmap on Windows is finicky about PNG-in-ICO). Our app.ico
        # has all-PNG sub-images, so the feather was visible despite app.ico
        # being on disk and the AUMI being correct. Now uses iconphoto via PIL,
        # which handles PNG-encoded ICO entries natively.
        try:
            import sys
            if getattr(sys, 'frozen', False):
                icon_path = os.path.join(sys._MEIPASS, 'app.ico')
            else:
                icon_path = 'app.ico'
            if not os.path.exists(icon_path):
                self.log(f"Icon file not found at {icon_path} — using Tk default")
            else:
                icon_loaded_via = None
                # Preferred: PIL/ImageTk handles PNG-in-ICO natively
                try:
                    from PIL import Image, ImageTk
                    img = Image.open(icon_path)
                    self._app_icon_photo = ImageTk.PhotoImage(img)  # GC anchor on self
                    self.root.iconphoto(True, self._app_icon_photo)
                    icon_loaded_via = 'iconphoto via PIL'
                except Exception as e_pil:
                    self.log(f"[icon] iconphoto via PIL failed: {e_pil} — falling back to iconbitmap")
                # Fallback: native iconbitmap (works on BMP-encoded ICO entries)
                if not icon_loaded_via:
                    try:
                        self.root.iconbitmap(default=icon_path)
                        icon_loaded_via = 'iconbitmap (fallback)'
                    except Exception as e_ib:
                        self.log(f"[icon] iconbitmap also failed: {e_ib} — Tk default feather will show")
                if icon_loaded_via:
                    self.log(f"[icon] loaded {icon_path} via {icon_loaded_via}")
        except Exception as e:
            self.log(f"Icon setup error: {e}")
        
        # Initialize managers
        self.settings = SettingsManager()
        self.camera_data = CameraDataManager()
        self.password_data = PasswordDataManager()
        self.additional_users_data = AdditionalUsersDataManager()

        # Initialize protocol from saved brand
        saved_brand = self.settings.get('general', 'brand')
        if saved_brand not in PROTOCOLS:
            saved_brand = 'axis'
        self.protocol = PROTOCOLS[saved_brand]()
        # v4.4.8-beta6 — wire diagnostic logging so set_network etc can write to the wizard log
        self.protocol.log_callback = self.log
        # v4.5.3 — wire cancel-check so protocol-level retry sleeps and
        # between-attempt checks honor the wizard's Cancel button within
        # ~100ms instead of letting full timeouts play out.
        self.protocol.cancel_check = lambda: self.cancel_flag

        # v4.5.0 — atexit cleanup so app close (not just wizard end) tears down
        # any temp NIC aliases. Combined with the existing wizard-end cleanup and
        # next-launch crash-recovery, NIC pollution can't outlive a single
        # wizard step.
        import atexit as _atexit
        _atexit.register(self._cleanup_multihome)

        # log_queue + cancel_flag hoisted to top of __init__ in v4.5.3.
        self.preview_image = None
        self.startup_scan_complete = False
        self._scan_running = False
        self._periodic_scan_id = None
        self._post_op_scan_id = None
        self._countdown_tick_id = None

        # Session-level networking (v4.3 — declared once, applies to everything)
        # Interface picked here is used by every wizard, factory reset, and
        # discovery in this run. DHCP server is also session-scoped.
        self.session_iface = None  # dict {'ip', 'index', 'label'} or None
        self.session_iface_var = tk.StringVar(value='Auto-detect')
        self.session_dhcp_var = tk.BooleanVar(value=False)
        self.session_dhcp_confirmed = False
        self.session_dhcp_server = None  # BundledDHCPServer or None
        self.session_dhcp_config = {
            'lease_ip': '192.168.0.50',
            'subnet_mask': '255.255.255.0',
            'router_ip': '192.168.0.1',
            'dns_ip': '8.8.8.8',
            'lease_secs': 300,
        }

        # Create UI
        self.create_menu()
        self.create_main_ui()
        self._update_window_title()

        # v4.5.3 — startup banner so the operator can confirm at a glance
        # which build is running, and where exports are landing. Goes to the
        # 📊 Log & Results tab.
        self.log(f"=== CCTV IP Toolkit v{APP_VERSION} starting ===")
        self.log(f"  CONFIG_DIR  : {CONFIG_DIR}")
        self.log(f"  EXPORT_DIR  : {EXPORT_DIR}")
        # Surface migration marker state so 'why didn't migration run?' has a
        # visible answer instead of a silent no-op.
        marker = CONFIG_DIR / '.migrated_export_dir_to_redirected'
        legacy = Path.home() / 'Documents' / 'CCTV Toolkit'
        if marker.exists():
            try:
                self.log(f"  migration   : ran previously — marker says: "
                         + marker.read_text().strip().replace('\n', ' | '))
            except Exception as e:
                self.log(f"  migration   : marker exists but unreadable: {e}")
        elif legacy.is_dir() and legacy != EXPORT_DIR:
            self.log(f"  migration   : DID NOT RUN. Legacy folder still has data at {legacy}")
            self.log(f"                 New EXPORT_DIR is {EXPORT_DIR}. "
                     f"Use Help → Re-run Documents migration to copy old data over.")
        else:
            self.log("  migration   : not needed (no legacy folder, or already on the redirected path)")

        # One-time notice for any startup data migrations
        for note in _MIGRATION_NOTE:
            if not note:
                continue
            # Discriminate by length / first element
            if len(note) == 4 and isinstance(note[0], str) and note[0] == 'export_dir_redirected':
                _, legacy, new_path, copied = note
                n = len(copied)
                self.root.after(400, lambda lg=legacy, np=new_path, n=n: messagebox.showinfo(
                    "Documents folder is redirected — data moved",
                    "Windows reports your Documents folder is at a redirected\n"
                    "location (Nextcloud / OneDrive / similar). Earlier toolkit\n"
                    "versions wrote to the legacy default profile path.\n\n"
                    f"Copied {n} item(s) into your real Documents folder:\n"
                    f"  {np}\n\n"
                    f"Your original folder is untouched at:\n  {lg}\n"
                    "You can delete it after confirming the new folder looks right."
                ))
            elif len(note) == 4 and isinstance(note[0], str) and note[0] == 'export_dir_skipped':
                _, legacy, new_path, _ = note
                self.root.after(400, lambda lg=legacy, np=new_path: messagebox.showinfo(
                    "Two CCTV Toolkit data folders detected",
                    "Both your legacy Documents folder AND your redirected\n"
                    "Documents folder have CCTV Toolkit data — the toolkit\n"
                    "didn't auto-merge to avoid surprises.\n\n"
                    f"  Legacy:     {lg}\n"
                    f"  Redirected: {np}\n\n"
                    "Going forward the toolkit writes to the redirected path.\n"
                    "Manually copy anything you want from the legacy folder."
                ))
            else:
                # Original ./data/ split notice (4-tuple of strings + typed list)
                try:
                    legacy, cfg, exp, copied = note
                    n_cfg = sum(1 for kind, _ in copied if kind == 'config')
                    n_exp = sum(1 for kind, _ in copied if kind == 'export')
                    self.root.after(400, lambda lg=legacy, c=cfg, e=exp, nc=n_cfg, ne=n_exp: messagebox.showinfo(
                        "Data folders moved",
                        "Your existing data folder has been split so upgrades don't wipe it out:\n\n"
                        f"  Config ({nc} file(s)): {c}\n"
                        f"    • passwords, camera list, settings\n\n"
                        f"  Exports ({ne} item(s)): {e}\n"
                        f"    • CSVs, screenshots, FTP pulls\n\n"
                        f"Your original folder is untouched at:\n  {lg}\n"
                        "You can delete it after confirming the new folders look right."
                    ))
                except Exception:
                    pass

        # Check for first run
        if self.settings.get_bool('general', 'first_run'):
            self.show_welcome()
            # Show brand selection on first run
            dialog = BrandSelectionDialog(self.root, self.protocol.BRAND_KEY)
            if dialog.result:
                self.protocol = PROTOCOLS[dialog.result]()
                self.protocol.log_callback = self.log
                self.protocol.cancel_check = lambda: self.cancel_flag
                self.brand_var.set(dialog.result)
                self.settings.set('general', 'brand', dialog.result)
                self.factory_ip_label.config(
                    text=f"Factory IP: {self.protocol.FACTORY_IP}  |  User: {self.protocol.DEFAULT_USER}")
            self.settings.set('general', 'first_run', 'false')
        
        self.process_log_queue()

        # Start background network scan
        self.root.after(500, self.background_scan)

        # First-launch-of-this-version: show What's New popup once.
        last_seen = self.settings.get('general', 'last_seen_version') or ''
        if last_seen != APP_VERSION:
            # Delay so main UI is visible first, then fire the what's-new popup.
            self.root.after(1200, lambda: self.show_whats_new(APP_VERSION))
            self.settings.set('general', 'last_seen_version', APP_VERSION)

        # Silent update check on every launch. Runs off the UI thread so a slow
        # network call can't block startup; if a newer version exists and the user
        # hasn't dismissed that exact version, the dialog fires on the main thread.
        threading.Thread(
            target=lambda: self.root.after(2500, lambda: self.check_for_update(silent=True)),
            daemon=True,
        ).start()
    
    def create_menu(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)
        file_menu.add_command(label="Discover Cameras on Network...", command=self.discover_cameras)
        file_menu.add_command(label="Smart Import/Paste...", command=self.smart_import)
        file_menu.add_command(label="Export Cameras to CSV...", command=self.export_cameras)
        file_menu.add_separator()
        file_menu.add_command(label="Open Export Folder", command=self.open_export_folder)
        file_menu.add_command(label="Open Config Folder", command=self.open_config_folder)
        file_menu.add_separator()
        file_menu.add_command(label="Settings", command=self.show_settings)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.quit)
        
        tools_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Tools", menu=tools_menu)
        tools_menu.add_command(label="Switch Port Map…",
                               command=self.show_switch_port_map)
        tools_menu.add_command(label="Identify Switch Port (LLDP)...",
                               command=self.show_lldp_discovery)
        tools_menu.add_command(label="Find Camera Anywhere…",
                               command=self.show_find_camera_anywhere)
        tools_menu.add_separator()
        tools_menu.add_checkbutton(label="Print a DYMO label as each camera finishes",
                                   variable=self._dymo_auto_var_get())
        tools_menu.add_command(label="Print DYMO labels for selected cameras…",
                               command=self.print_dymo_labels_from_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Help", menu=help_menu)
        help_menu.add_command(label="Quick Start Guide", command=self.show_quick_start)
        help_menu.add_command(label="What's New", command=self.show_whats_new)
        help_menu.add_command(label="Check for Updates...", command=lambda: self.check_for_update(silent=False))
        help_menu.add_command(label="About", command=self.show_about)
        help_menu.add_separator()
        help_menu.add_command(label="Re-run Documents migration...",
                              command=self.rerun_documents_migration)
        help_menu.add_separator()
        help_menu.add_command(label="Buy Me A Coffee ☕", command=lambda: __import__('webbrowser').open('https://buymeacoffee.com/thelostping'))
        help_menu.add_command(label="Report Issues", command=lambda: __import__('webbrowser').open('mailto:axisprogrammer@thelostping.net'))

    def rerun_documents_migration(self):
        """Manual trigger for _migrate_export_dir_to_redirected. Wipes the
        marker file and re-runs, then surfaces the result. Useful when the
        automatic startup migration didn't fire (operator was on an older
        build) or when the legacy folder gained new content after the first
        migration ran."""
        if not messagebox.askyesno(
            "Re-run Documents migration?",
            f"This will copy any items from your legacy Documents folder\n"
            f"into the redirected one:\n\n"
            f"  Legacy:     {Path.home() / 'Documents' / 'CCTV Toolkit'}\n"
            f"  Redirected: {EXPORT_DIR}\n\n"
            "Existing files in the redirected folder are NOT overwritten —\n"
            "only new items get copied. Originals stay put as a backup.\n\n"
            "Continue?",
            parent=self.root):
            return
        marker = CONFIG_DIR / '.migrated_export_dir_to_redirected'
        try:
            if marker.exists():
                marker.unlink()
        except Exception as e:
            self.log(f"Couldn't clear migration marker: {e}")
        # Reset the global note buffer so we don't dialog twice
        try:
            _MIGRATION_NOTE.clear()
        except Exception:
            pass
        try:
            _migrate_export_dir_to_redirected()
        except Exception as e:
            messagebox.showerror("Migration failed", f"{type(e).__name__}: {e}",
                                 parent=self.root)
            return
        # Surface the result
        if _MIGRATION_NOTE:
            note = _MIGRATION_NOTE[0]
            if note and note[0] == 'export_dir_redirected':
                _, lg, np, copied = note
                messagebox.showinfo(
                    "Migration complete",
                    f"Copied {len(copied)} item(s) from\n  {lg}\nto\n  {np}\n\n"
                    "Originals kept as a backup.",
                    parent=self.root)
            elif note and note[0] == 'export_dir_skipped':
                _, lg, np, _ = note
                messagebox.showinfo(
                    "Migration skipped",
                    f"Both folders have data; not auto-merging:\n\n"
                    f"  Legacy:     {lg}\n"
                    f"  Redirected: {np}\n\n"
                    "Manually copy whatever you want from the legacy folder.",
                    parent=self.root)
        else:
            legacy = Path.home() / 'Documents' / 'CCTV Toolkit'
            messagebox.showinfo(
                "Nothing to migrate",
                f"No legacy folder at {legacy}, or it's the same as the\n"
                f"redirected path ({EXPORT_DIR}). Nothing to do.",
                parent=self.root)
    
    def create_main_ui(self):
        # v5.0 — App header: thin top bar with version + Home + Tools menu.
        # Replaces the v4.x session+brand bars (interface, DHCP, brand are
        # now inside the linear Setup flow). Power-user / one-off screens
        # (Users & Passwords, Discovered, Log, Find Anywhere) accessible
        # via the Tools menu so they don't clutter the primary path.
        header = tk.Frame(self.root, bg='#263238', height=42)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        tk.Label(header, text="  CCTV Toolkit", bg='#263238', fg='white',
                 font=('Helvetica', 13, 'bold')).pack(side=tk.LEFT, padx=(8, 0), pady=8)
        version_tag = f"v{APP_VERSION}"
        is_beta = not re.match(r'^\d+\.\d+\.\d+$', APP_VERSION)
        if is_beta:
            version_tag += "  ⚠ BETA"
        tk.Label(header, text=version_tag, bg='#263238', fg='#90A4AE',
                 font=('Helvetica', 9)).pack(side=tk.LEFT, padx=(8, 0), pady=8)

        # v5.2.1 — '← Back to wizard' moved out of this header into a bottom
        # bar on every Tools page (_add_tab_footer), in the slot Setup's
        # 'Next →' uses. Brian: "I feel like the back to wizard needs to be in
        # the bottom right. All the same style of layout".

        # Tools menubutton — secondary screens
        tools_mb = tk.Menubutton(header, text='Tools ▾', bg='#37474F', fg='white',
                                 font=('Helvetica', 9), relief=tk.FLAT, cursor='hand2', padx=10)
        tools_menu = tk.Menu(tools_mb, tearoff=0)
        tools_mb['menu'] = tools_menu
        def _select_tab(t):
            try: self.notebook.select(t)
            except Exception: pass
        tools_menu.add_command(label="📋 Camera List",
                               command=lambda: _select_tab(self.cameras_tab))
        tools_menu.add_command(label="📡 Discovered",
                               command=lambda: _select_tab(self.discovered_tab))
        tools_menu.add_command(label="🔑 Users & Passwords",
                               command=lambda: _select_tab(self.passwords_tab))
        tools_menu.add_command(label="⚡ Operations",
                               command=lambda: _select_tab(self.operations_tab))
        tools_menu.add_command(label="🟢 Programming Status",
                               command=lambda: _select_tab(self.status_tab))
        tools_menu.add_separator()
        tools_menu.add_command(label="📊 Log & Results",
                               command=lambda: _select_tab(self.log_tab))
        tools_menu.add_separator()
        tools_menu.add_checkbutton(label="🏷 Print a DYMO label as each camera finishes",
                                   variable=self._dymo_auto_var_get())
        tools_menu.add_command(label="🏷 Print DYMO labels for selected cameras…",
                               command=self.print_dymo_labels_from_menu)
        tools_mb.pack(side=tk.RIGHT, padx=0, pady=6)
        self._tools_mb = tools_mb

        # Hide ttk.Notebook tab strip — the user never sees tabs in v5.0.
        # Navigation is via the Setup stepper and the Home/Tools header.
        try:
            ttk.Style().layout('TNotebook.Tab', [])
        except Exception:
            pass

        # The session bar and brand bar widgets are CREATED below for
        # backwards-compat (other code may reference self.session_iface_var,
        # self.brand_var, self.session_dhcp_status, etc.) but NOT packed —
        # so they're invisible in v5.0. The Setup flow re-renders these
        # controls inline within their respective steps.
        self.session_bar = ttk.Frame(self.root, padding=(10, 6, 10, 6))
        # NOTE: not packed in v5.0 (was: self.session_bar.pack(fill=tk.X))
        self.session_bar.configure(style='Session.TFrame')
        try:
            ttk.Style().configure('Session.TFrame', background='#ECEFF1')
        except Exception:
            pass

        ttk.Label(self.session_bar, text="INTERFACE:",
                  font=('Helvetica', 10, 'bold'), background='#ECEFF1').pack(side=tk.LEFT)
        ifaces = ProgramOptionsDialog._get_network_interfaces()
        self._session_interfaces = ifaces
        iface_labels = ['Auto-detect'] + [i['label'] for i in ifaces]
        self.session_iface_combo = ttk.Combobox(self.session_bar,
            textvariable=self.session_iface_var, values=iface_labels,
            state='readonly', width=42)
        self.session_iface_combo.pack(side=tk.LEFT, padx=(8, 0))
        self.session_iface_combo.bind('<<ComboboxSelected>>', self._on_session_iface_change)

        ttk.Separator(self.session_bar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=15)

        ttk.Label(self.session_bar, text="DHCP SERVER:",
                  font=('Helvetica', 10, 'bold'), background='#ECEFF1').pack(side=tk.LEFT)
        self.session_dhcp_check = ttk.Checkbutton(self.session_bar,
            text="On", variable=self.session_dhcp_var,
            command=self._on_session_dhcp_toggle)
        self.session_dhcp_check.pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(self.session_bar, text="Configure DHCP...",
                   command=self.show_dhcp_config_dialog).pack(side=tk.LEFT, padx=(8, 0))
        self.session_dhcp_status = ttk.Label(self.session_bar,
            text="(disabled)", foreground='gray',
            font=('Helvetica', 9), background='#ECEFF1')
        self.session_dhcp_status.pack(side=tk.LEFT, padx=(10, 0))

        # Brand selection bar
        # v5.0 — created for backwards-compat (brand_var, factory_ip_label
        # are referenced elsewhere) but NOT packed. Setup Step 3 renders
        # the brand picker inline.
        self.brand_bar = ttk.Frame(self.root)
        # NOTE: not packed in v5.0 (was: self.brand_bar.pack(...))

        ttk.Label(self.brand_bar, text="BRAND:", font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT)

        self.brand_var = tk.StringVar(value=self.protocol.BRAND_KEY)
        for key, name in [('axis', 'Axis'), ('bosch', 'Bosch'), ('hanwha', 'Hanwha')]:
            rb = ttk.Radiobutton(self.brand_bar, text=name, variable=self.brand_var,
                                value=key, command=self._on_brand_change)
            rb.pack(side=tk.LEFT, padx=(10, 0))

        ttk.Separator(self.brand_bar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=15)

        self.factory_ip_label = ttk.Label(self.brand_bar,
            text=f"Factory IP: {self.protocol.FACTORY_IP}  |  User: {self.protocol.DEFAULT_USER}",
            font=('Courier', 9), foreground='#666666')
        self.factory_ip_label.pack(side=tk.LEFT)

        # Main container with notebook (tabs)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # v5.0 — NEW DEFAULT TAB: linear guided Setup flow.
        # Brian's UX rethink 2026-05-11: tabs invite the user to wander
        # ("do I need Discovered? what's Passwords for?"). A real job is
        # linear: pick interface → DHCP on/off → pick brand → load camera
        # list → choose operation → watch programming status. The Setup tab
        # lays that out as numbered steps so the operator follows the job
        # instead of decoding the toolkit's information architecture.
        # Other tabs remain accessible for power-user / one-off tasks.
        self.setup_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.setup_tab, text="🚀 Setup")
        self.create_setup_tab()

        # Tab: Camera List
        self.cameras_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.cameras_tab, text="📋 Camera List")
        self._add_tab_footer(self.cameras_tab)
        self.create_cameras_tab()

        # Tab: Discovered Cameras
        self.discovered_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.discovered_tab, text="📡 Discovered")
        self._add_tab_footer(self.discovered_tab)
        self.create_discovered_tab()

        # Tab: Users & Passwords (renamed from "Passwords" in v5.0 to reflect
        # that this tab manages both the system-user accounts created during
        # programming AND the saved password list used for auth attempts).
        self.passwords_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.passwords_tab, text="🔑 Users & Passwords")
        self._add_tab_footer(self.passwords_tab)
        self.create_passwords_tab()

        # Tab: Operations
        self.operations_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.operations_tab, text="⚡ Operations")
        self._add_tab_footer(self.operations_tab)
        self.create_operations_tab()

        # Tab: Programming Status (live checklist for new wizard)
        self.status_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.status_tab, text="🟢 Programming Status")
        self._add_tab_footer(self.status_tab)
        self.create_status_tab()

        # Tab: Log/Results
        self.log_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.log_tab, text="📊 Log & Results")
        self._add_tab_footer(self.log_tab)
        self.create_log_tab()

        # v5.0 — Setup is the default landing tab. The intent: new operators
        # see the linear flow, not the tab grid.
        self.notebook.select(self.setup_tab)

        # v5.2.1 — ONE live status view, shown in whichever place is on
        # screen: Setup Step 6 or Tools → Programming Status.
        def _remount_status(_evt=None):
            try:
                sel = self.notebook.select()
                if sel == str(self.status_tab):
                    self._mount_status_view(self.status_tab)
                elif (sel == str(self.setup_tab)
                      and self._setup_step == len(self._setup_steps_meta) - 1):
                    holder = getattr(self, '_setup_status_holder', None)
                    if holder is not None and holder.winfo_exists():
                        self._mount_status_view(holder)
            except Exception:
                pass
        self.notebook.bind('<<NotebookTabChanged>>', _remount_status, add='+')

    def _go_to_wizard(self):
        try:
            self.notebook.select(self.setup_tab)
        except Exception:
            pass

    def _add_tab_footer(self, tab):
        """v5.2.1 — the wizard's bottom bar on a Tools page: '← Back to wizard'
        in the exact slot Setup's 'Next →' sits in (same size, colour, font,
        15px in from the right, 10px up). Must be packed BEFORE the tab's own
        content so that content's fill/expand only gets the space above it."""
        bar = ttk.Frame(tab, padding=(15, 10, 15, 10))
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Button(bar, text='← Back to wizard', width=18,
                  bg='#4CAF50', fg='white', font=('Helvetica', 10, 'bold'),
                  relief=tk.RAISED, cursor='hand2',
                  activebackground='#43A047', activeforeground='white',
                  command=self._go_to_wizard).pack(side=tk.RIGHT)
        return bar

    def _mount_status_view(self, container):
        """v5.2.1 — show the live status view (banner, checklist, log) inside
        `container`. The view is a child of root, so Tk lets it be packed into
        any frame (pack -in); it's re-homed rather than rebuilt, so the worker
        thread's updates land wherever the operator is looking."""
        v = getattr(self, '_status_view', None)
        if v is None or container is None:
            return
        try:
            v.pack_forget()
            v.configure(padding=15 if container is self.status_tab else (0, 4, 0, 0))
            v.pack(in_=container, fill=tk.BOTH, expand=True)
            v.lift()
        except tk.TclError:
            pass

    # ========================================================================
    # v5.0 — Setup tab: linear guided flow
    # ========================================================================
    def create_setup_tab(self):
        """Linear setup-then-go flow. Each step is one decision; Next moves on.
        The underlying state (interface, DHCP, brand, camera list) is shared
        with the rest of the app, so jumping to a 'classic' tab and back is
        non-destructive. Steps:
          1. Interface
          2. DHCP server (on/off + config)
          3. Camera brand
          4. Camera list (paste / load)
          5. Operations (what to do with these cameras)
          6. Status (shows the live programming screen)
        """
        self._setup_step = 0
        # v5.0 b2 — Brand moved to Step 1. Brand drives everything downstream
        # (factory IP, default user, protocol) so the operator should pick it
        # before the others.
        self._setup_steps_meta = [
            ('1', 'Brand',         'Axis, Bosch, or Hanwha'),
            ('2', 'Interface',     'Pick the programming NIC'),
            ('3', 'DHCP server',   'Turn the bundled DHCP server on or off'),
            ('4', 'Camera list',   'Paste or load the CSV of cameras to program'),
            ('5', 'Operations',    'What to do with these cameras'),
            ('6', 'Status',        'Live programming progress'),
        ]

        outer = ttk.Frame(self.setup_tab, padding=(15, 15, 15, 10))
        outer.pack(fill=tk.BOTH, expand=True)

        # ---- Stepper header ----
        stepper = ttk.Frame(outer)
        stepper.pack(fill=tk.X, pady=(0, 14))
        self._setup_step_chips = []
        for i, (num, title, _sub) in enumerate(self._setup_steps_meta):
            chip = tk.Frame(stepper, bg='#E0E0E0', padx=12, pady=8, cursor='hand2')
            chip.grid(row=0, column=i*2, sticky='nsew')
            stepper.columnconfigure(i*2, weight=1)
            num_lbl = tk.Label(chip, text=num, bg='#E0E0E0', fg='#666',
                               font=('Helvetica', 14, 'bold'))
            num_lbl.pack(side=tk.LEFT, padx=(0, 8))
            title_lbl = tk.Label(chip, text=title, bg='#E0E0E0', fg='#333',
                                 font=('Helvetica', 11))
            title_lbl.pack(side=tk.LEFT)
            for w in (chip, num_lbl, title_lbl):
                w.bind('<Button-1>', lambda e, idx=i: self._setup_goto(idx))
            self._setup_step_chips.append({'chip': chip, 'num': num_lbl, 'title': title_lbl})
            # Separator arrow between chips (not after the last one)
            if i < len(self._setup_steps_meta) - 1:
                arrow = tk.Label(stepper, text='›', font=('Helvetica', 18, 'bold'),
                                 fg='#999')
                arrow.grid(row=0, column=i*2 + 1, padx=4)

        # ---- Subtitle (current step description) ----
        self._setup_subtitle = tk.Label(outer, text='',
                                        font=('Helvetica', 10), fg='#666',
                                        anchor='w', justify=tk.LEFT)
        self._setup_subtitle.pack(fill=tk.X, pady=(0, 10))

        # ---- Body (current step content fills here) ----
        self._setup_body = ttk.Frame(outer)
        self._setup_body.pack(fill=tk.BOTH, expand=True)

        # ---- Nav row ----
        nav = ttk.Frame(outer)
        nav.pack(fill=tk.X, pady=(10, 0))
        self._setup_back_btn = ttk.Button(nav, text='← Back', width=12,
                                          command=lambda: self._setup_goto(self._setup_step - 1))
        self._setup_back_btn.pack(side=tk.LEFT)
        self._setup_next_btn = tk.Button(nav, text='Next →', width=18,
                                         bg='#4CAF50', fg='white',
                                         font=('Helvetica', 10, 'bold'),
                                         relief=tk.RAISED, cursor='hand2',
                                         command=lambda: self._setup_goto(self._setup_step + 1))
        self._setup_next_btn.pack(side=tk.RIGHT)
        self._setup_progress_lbl = ttk.Label(nav, text='',
                                             font=('Helvetica', 9), foreground='gray')
        self._setup_progress_lbl.pack(side=tk.RIGHT, padx=(0, 12))

        self._setup_goto(0)

        # v5.0 b2 — Enter = Next throughout the Setup flow. Brian's ask:
        # 'on next run, please make sure Enter is the approved next/yes/
        # auto-select all the way through the program.' Smart handler:
        # in a multi-line Text widget Enter inserts newline (normal); in a
        # Combobox / Entry / Button it advances the Setup step (or invokes
        # the focused button). Idempotent — repeat-binding is fine.
        def _enter_advances(event=None):
            try:
                w = self.root.focus_get()
                # Multi-line text input: let Enter do its normal thing
                if isinstance(w, tk.Text):
                    return None
                # Focused button: invoke it directly
                if isinstance(w, (tk.Button, ttk.Button)):
                    try:
                        w.invoke()
                        return 'break'
                    except Exception:
                        pass
                # Only advance if we're currently on a Setup step (i.e. the
                # Setup tab is selected). Otherwise leave default behavior.
                if self.notebook.select() == str(self.setup_tab):
                    self._setup_goto(self._setup_step + 1)
                    return 'break'
            except Exception:
                pass
            return None
        try:
            self.root.bind('<Return>', _enter_advances)
            self.root.bind('<KP_Enter>', _enter_advances)
        except Exception:
            pass

    def _setup_goto(self, idx):
        if idx < 0 or idx >= len(self._setup_steps_meta):
            return
        self._setup_step = idx
        # Update stepper chip styling
        for i, chip_set in enumerate(self._setup_step_chips):
            if i == idx:
                bg, fg = '#4CAF50', 'white'
            elif i < idx:
                bg, fg = '#A5D6A7', '#1B5E20'
            else:
                bg, fg = '#E0E0E0', '#666'
            chip_set['chip'].configure(bg=bg)
            chip_set['num'].configure(bg=bg, fg=fg)
            chip_set['title'].configure(bg=bg, fg=fg)
        # Subtitle
        num, title, sub = self._setup_steps_meta[idx]
        self._setup_subtitle.configure(text=f"Step {num} of {len(self._setup_steps_meta)} — {title}: {sub}")
        self._setup_progress_lbl.configure(text=f"Step {num} of {len(self._setup_steps_meta)}")
        # Nav state
        self._setup_back_btn.configure(state='normal' if idx > 0 else 'disabled')
        # v5.2.1 — no Next on the last step (was a greyed '— last step —'
        # button that did nothing).
        if idx == len(self._setup_steps_meta) - 1:
            self._setup_next_btn.pack_forget()
        else:
            # v5.3.7 — Operations: no walking past it. Next stays off until an
            # operation is picked (Brian 11/29: 'shouldn't allow NEXT until I
            # choose a setting').
            if self._setup_steps_meta[idx][1] == 'Operations':
                self._setup_next_btn.configure(state='disabled', text='Pick one first ↑')
            else:
                self._setup_next_btn.configure(state='normal', text='Next →')
            if not self._setup_next_btn.winfo_manager():
                self._setup_next_btn.pack(side=tk.RIGHT, before=self._setup_progress_lbl)
        # Render body. Park the shared status view on its own tab first —
        # Step 6's holder is about to be destroyed along with the rest.
        self._mount_status_view(getattr(self, 'status_tab', None))
        for w in self._setup_body.winfo_children():
            w.destroy()
        # v5.0 b2 — Brand first per Brian's reorder
        renderer = [
            self._setup_render_brand,
            self._setup_render_interface,
            self._setup_render_dhcp,
            self._setup_render_camera_list,
            self._setup_render_operations,
            self._setup_render_status,
        ][idx]
        renderer(self._setup_body)

    def _setup_render_interface(self, body):
        ttk.Label(body, text="Which network interface is the camera switch plugged into?",
                  font=('Helvetica', 12, 'bold')).pack(anchor='w', pady=(10, 8))
        ttk.Label(body, text="This is the NIC the toolkit will talk to cameras on. Auto-detect picks the first usable one — fine for single-NIC laptops; pick explicitly for multi-NIC.",
                  foreground='gray', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(0, 12))
        # v5.0.1 — re-enumerate every time Step 2 renders. Interfaces gain/lose
        # IPs while the app is open (auto-multihome adds/removes, the OS hands
        # out a new DHCP lease, VPN connects/disconnects, the user manually
        # configures a new alias). Previously this was cached on first render
        # and only refreshed by close+reopen.
        ifaces = ProgramOptionsDialog._get_network_interfaces()
        self._session_interfaces = ifaces
        labels = ['Auto-detect'] + [i['label'] for i in ifaces]
        # Preserve the operator's selection if it survived the refresh.
        if self.session_iface_var.get() not in labels:
            self.session_iface_var.set('Auto-detect')
        row = ttk.Frame(body)
        row.pack(anchor='w', pady=(4, 0))
        ttk.Label(row, text="Interface:", font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT)
        cb = ttk.Combobox(row, textvariable=self.session_iface_var, values=labels,
                          state='readonly', width=50, font=('Helvetica', 10))
        cb.pack(side=tk.LEFT, padx=(10, 0))
        ttk.Button(row, text='↻ Refresh', width=11,
                   command=lambda: self._setup_goto(self._setup_step)).pack(side=tk.LEFT, padx=(8, 0))
        cb.bind('<<ComboboxSelected>>', self._on_session_iface_change_with_subnet_check)

        # v5.0.1 — subnet-reachability hint. When the selected interface can't
        # reach the brand's factory IP (e.g. NIC at 10.0.0.2 trying to program
        # an Axis camera at 192.168.0.90), surface that here and offer to add
        # a temporary same-subnet alias before the operator hits a wall mid-run.
        self._setup_subnet_check_frame = ttk.Frame(body)
        self._setup_subnet_check_frame.pack(fill=tk.X, anchor='w', pady=(16, 0))
        self._render_subnet_check()

    def _on_session_iface_change_with_subnet_check(self, event=None):
        """v5.0.1 — wraps _on_session_iface_change so Step 2's reachability
        hint refreshes whenever the operator picks a different interface."""
        self._on_session_iface_change(event)
        self._step2_alias_verdict = None
        self._render_subnet_check()

    def _render_subnet_check(self):
        """v5.0.1 — paint the Step 2 reachability hint. Idempotent; safe to
        call from the combobox handler and after a successful alias-add."""
        frame = getattr(self, '_setup_subnet_check_frame', None)
        if frame is None:
            return
        try:
            if not frame.winfo_exists():
                return
        except tk.TclError:
            return
        for w in frame.winfo_children():
            w.destroy()
        factory_ip = ''
        if hasattr(self, 'protocol') and self.protocol is not None:
            factory_ip = getattr(self.protocol, 'FACTORY_IP', '') or ''
        if not factory_ip or '.' not in factory_ip:
            return
        iface = self._resolve_session_iface()
        if iface is None:
            ttk.Label(frame, text=f"ℹ Auto-detect selected — the toolkit will pick whichever NIC has a route to the factory IP ({factory_ip}) at run-time.",
                      foreground='#666', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w')
            return
        name = (iface.get('label') or '').rsplit(' (', 1)[0] or 'this port'
        # v5.2.1 — the alias button's verdict, kept until the operator changes
        # interface. While the check runs, show only that (no second button).
        verdict = getattr(self, '_step2_alias_verdict', None)
        if verdict and (verdict['factory_ip'] != factory_ip
                        or str(verdict['iface_index']) != str(iface.get('index'))):
            verdict = self._step2_alias_verdict = None
        if verdict and verdict.get('pending'):
            ttk.Label(frame, text=f"⏳ Adding {verdict['ip']}/24 to {name} — confirming with Windows that it's in…",
                      foreground='#1565C0', font=('Helvetica', 10, 'bold'),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w')
            return
        # v5.2.1 — judge the selected NIC by its own addresses in any state
        # first. An unplugged port used to read as "different subnet" and
        # offer an alias that goes Tentative too, so every click just offered
        # the next candidate IP.
        state = _iface_ipv4_state(iface.get('index'))
        if verdict and verdict['ok'] and not any(a['ip'] == verdict['ip'] for a in state['addrs']):
            verdict = self._step2_alias_verdict = None  # cleaned up since — stale
        if verdict and state['up'] is not False:
            ttk.Label(frame, text=verdict['headline'], foreground=verdict['color'],
                      font=('Helvetica', 10, 'bold'), wraplength=900, justify=tk.LEFT).pack(anchor='w')
            ttk.Label(frame, text=verdict['detail'], foreground='#555', font=('Helvetica', 9),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(2, 10))
            if verdict['ok']:
                return
        covering = next((a for a in state['addrs']
                         if _ip_in_same_subnet(factory_ip, a['ip'], a['prefix_len'])), None)
        if state['up'] is False:
            ttk.Label(frame, text=f"⚠ No link on {name} — nothing is plugged into that port, or the switch / PoE is off.",
                      foreground='#E65100', font=('Helvetica', 10, 'bold'),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w')
            if covering:
                detail = (f"The address is fine: {covering['ip']}/{covering['prefix_len']} already covers "
                          f"the factory IP {factory_ip}, so no extra IP is needed.")
            else:
                detail = (f"This port's address isn't on the factory subnet either. Once it has link, "
                          f"this step will offer a temporary {factory_ip.rsplit('.', 1)[0]}.x address.")
            ttk.Label(frame, text=f"{detail}\nPlug the camera switch into this port, then hit ↻ Refresh.",
                      foreground='#555', font=('Helvetica', 9),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(4, 0))
            return
        # A failed alias verdict above already says what's wrong; the generic
        # lines below would contradict it ("✓ Reachable" under "✗ ...").
        verdict_failed = bool(verdict) and not verdict['ok'] and state['up'] is not False
        if covering and covering['state'] != 'Preferred':
            if verdict_failed:
                return
            hint = (f" Another device on this switch is already using {covering['ip']} — change this NIC's address."
                    if covering['state'] == 'Duplicate' else " Give it a few seconds, then hit ↻ Refresh.")
            ttk.Label(frame, text=f"⚠ {covering['ip']} on {name} isn't active yet (Windows says: {covering['state']}).{hint}",
                      foreground='#E65100', font=('Helvetica', 10, 'bold'),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w')
            return
        route = covering or _have_route_to(factory_ip)
        if route:
            if not verdict_failed:
                ttk.Label(frame, text=f"✓ Reachable — this interface can talk to the factory IP {factory_ip} directly.",
                          foreground='#1B5E20', font=('Helvetica', 10, 'bold')).pack(anchor='w')
            return
        parts = factory_ip.split('.')
        subnet_base = '.'.join(parts[:3]) if len(parts) == 4 else ''
        # .89 is in the candidate list per Brian's "make 0.89 a thing" request;
        # _pick_free_host_ip walks in order and takes the first unused entry.
        # Addresses Windows already refused as duplicates this session are
        # skipped even when the device holding them ignores ping.
        refused = getattr(self, '_step2_refused_ips', set())
        candidates = tuple(n for n in (99, 98, 97, 89, 250, 249, 200, 150, 100, 50)
                           if f"{subnet_base}.{n}" not in refused)
        chosen = _pick_free_host_ip(subnet_base, '255.255.255.0', candidates=candidates) if subnet_base else None
        ttk.Label(frame, text=f"⚠ {iface.get('ip', '?')} can't reach the factory IP {factory_ip} — different subnet.",
                  foreground='#C62828', font=('Helvetica', 10, 'bold'),
                  wraplength=900, justify=tk.LEFT).pack(anchor='w')
        if not chosen:
            ttk.Label(frame, text=f"Couldn't find a free host IP in {subnet_base}.x to alias.",
                      foreground='gray', font=('Helvetica', 9)).pack(anchor='w', pady=(2, 0))
            return
        if not _is_admin_windows():
            ttk.Label(frame, text=f"Relaunch the toolkit as admin to auto-add {chosen}/24 to this NIC so it can reach the factory camera.",
                      foreground='gray', font=('Helvetica', 9),
                      wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(2, 0))
            return
        ttk.Label(frame, text=f"Add {chosen}/24 to this NIC as a temporary alias so the toolkit can reach the factory camera at {factory_ip}.\nCleanup runs automatically at wizard end and on app close.",
                  foreground='#555', font=('Helvetica', 9),
                  wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(4, 4))
        tk.Button(frame, text=f"➕ Add {chosen}/24 alias",
                  font=('Helvetica', 10, 'bold'), bg='#FFA000', fg='white',
                  relief=tk.RAISED, padx=12, pady=4, cursor='hand2',
                  command=lambda c=chosen: self._add_factory_subnet_alias(factory_ip, c)).pack(anchor='w')

    def _add_factory_subnet_alias(self, factory_ip, chosen=None):
        """v5.0.1 — Step 2 'Add alias' button. Adds a same-subnet IP to the
        selected NIC via netsh, registers it in multihome_state.json so the
        existing teardown machinery cleans it up, then re-renders the hint.
        v5.2.1 — adds the address the button SHOWED (was re-picked here, so
        the label could say .99 and .98 went on), then proves it's in via
        _confirm_alias() on a worker thread and shows the verdict in Step 2."""
        iface = self._resolve_session_iface()
        if not iface:
            messagebox.showwarning("Pick an interface",
                                   "Pick a specific interface above first (not Auto-detect) "
                                   "so the toolkit knows which NIC to add the alias to.",
                                   parent=self.root)
            return
        iface_idx = iface.get('index')
        if not iface_idx:
            messagebox.showerror("No interface index",
                                 "Selected interface has no usable InterfaceIndex.",
                                 parent=self.root)
            return
        parts = factory_ip.split('.')
        if len(parts) != 4:
            return
        subnet_base = '.'.join(parts[:3])
        if not chosen:
            chosen = _pick_free_host_ip(subnet_base, '255.255.255.0',
                                        candidates=(99, 98, 97, 89, 250, 249, 200, 150, 100, 50))
        if not chosen:
            messagebox.showinfo("No free host IP",
                                f"All candidate IPs in {subnet_base}.x are already in use.",
                                parent=self.root)
            return
        ok, err = _netsh_add_ip(iface_idx, chosen, '255.255.255.0', return_error=True)
        if not ok:
            messagebox.showerror("Add alias failed",
                                 f"Windows refused to add {chosen}/24 to interface {iface_idx}:\n\n{err}",
                                 parent=self.root)
            self._render_subnet_check()
            return
        existing = _load_multihome_state() or []
        existing.append({'iface_index': iface_idx, 'ip': chosen,
                         'mask': '255.255.255.0', 'subnet_base': subnet_base,
                         '_added_by': 'step2_subnet_check',
                         '_for_target': factory_ip})
        _save_multihome_state(existing)
        try:
            self.log(f"Step 2: added subnet alias {chosen}/24 on iface {iface_idx} for factory IP {factory_ip} — confirming")
        except Exception:
            pass
        self._step2_alias_verdict = {'pending': True, 'ok': False, 'ip': chosen,
                                     'factory_ip': factory_ip, 'iface_index': iface_idx}
        self._render_subnet_check()

        def _worker():
            res = _confirm_alias(iface_idx, chosen, factory_ip)
            self.root.after(0, lambda: self._finish_alias_confirm(factory_ip, iface, chosen, res))
        threading.Thread(target=_worker, daemon=True).start()

    def _finish_alias_confirm(self, factory_ip, iface, ip, res):
        """v5.2.1 — turn _confirm_alias()'s result into the Step 2 verdict
        banner + a log line. A duplicate is removed on the spot so the button
        can offer the next free address."""
        name = (iface.get('label') or '').rsplit(' (', 1)[0] or 'this port'
        idx = iface.get('index')
        ok, state, secs = res['ok'], res['state'], res['elapsed']
        if ok:
            head = f"✓ Confirmed: {ip}/24 is on {name} and active."
            detail = (f"Windows will talk to the factory IP {factory_ip} from {ip} (checked in {secs}s). "
                      f"It's removed automatically at wizard end and on app close.")
            color = '#1B5E20'
        elif state == 'Duplicate':
            _netsh_remove_ip(idx, ip)
            _save_multihome_state([e for e in (_load_multihome_state() or []) if e.get('ip') != ip])
            head = f"✗ Another device on this switch already has {ip} — Windows refused it."
            detail = "Removed it. Use the button below to add a different free address."
            color = '#C62828'
        elif res['iface'] is None:
            head = f"✗ Windows said the add worked, but {ip} isn't on any port."
            detail = "Hit ↻ Refresh and try again. If it repeats, the log has the add command's output."
            color = '#C62828'
        elif str(res['iface']) != str(idx):
            head = f"✗ {ip} landed on interface #{res['iface']}, not {name}."
            detail = ("A dock or USB adapter re-plug can renumber ports. Hit ↻ Refresh, "
                      "pick the camera port again, then re-add.")
            color = '#C62828'
        elif state != 'Preferred':
            head = f"⚠ {ip} is on {name}, but Windows still hasn't activated it after {secs}s (state: {state or 'unknown'})."
            detail = "That usually means the port has no link. Check the cable / switch power, then hit ↻ Refresh."
            color = '#E65100'
        else:
            head = f"✗ {ip} is on {name} and active, but Windows would talk to {factory_ip} from {res['source'] or 'no address'}."
            detail = ("The camera won't answer that. Another port may also be on this subnet — unplug or "
                      "disable it, then hit ↻ Refresh.")
            color = '#C62828'
        self._step2_alias_verdict = {'pending': False, 'ok': ok, 'ip': ip, 'factory_ip': factory_ip,
                                     'iface_index': idx, 'headline': head, 'detail': detail, 'color': color}
        try:
            self.log(f"Step 2: alias {ip}/24 on iface {idx} — {'CONFIRMED' if ok else 'NOT confirmed'} "
                     f"(state={state or '-'}, on_iface={res['iface']}, source={res['source'] or '-'}, {secs}s)")
        except Exception:
            pass
        self._render_subnet_check()

    def _setup_render_dhcp(self, body):
        ttk.Label(body, text="Run the bundled DHCP server?",
                  font=('Helvetica', 12, 'bold')).pack(anchor='w', pady=(10, 8))
        # The MAC filter follows the selected brand, so this text has to as
        # well — it used to say "Axis-vendor" in every mode, which read as
        # "the DHCP path is Axis-only" to anyone doing a Bosch job.
        ttk.Label(body,
            text=(f"Turn this ON when the programming switch has no DHCP server. The bundled "
                  f"server hands a single fixed lease IP (default 192.168.0.50) to whatever "
                  f"{self.protocol.BRAND_NAME}-vendor camera plugs in. The toolkit's MAC filter "
                  f"ignores non-camera devices so a managed PoE switch on the segment can't "
                  f"steal the lease."),
            foreground='gray', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(0, 12))
        row = ttk.Frame(body)
        row.pack(anchor='w', pady=(4, 0))
        ttk.Checkbutton(row, text="Bundled DHCP server", variable=self.session_dhcp_var,
                        command=self._on_session_dhcp_toggle).pack(side=tk.LEFT)
        ttk.Button(row, text="Configure...", command=self.show_dhcp_config_dialog).pack(side=tk.LEFT, padx=(12, 0))

    def _setup_render_brand(self, body):
        ttk.Label(body, text="What brand of camera are you programming?",
                  font=('Helvetica', 12, 'bold')).pack(anchor='w', pady=(10, 8))
        ttk.Label(body,
            text="The toolkit talks the brand's native protocol. Axis = VAPIX + ONVIF. Bosch = RCP+. Hanwha = STW-CGI / Sunapi. The default IP and root username differ per brand.",
            foreground='gray', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(0, 12))
        brands = [
            ('axis', 'Axis', 'VAPIX/ONVIF · factory 192.168.0.90 · user root'),
            ('bosch', 'Bosch', 'RCP-over-HTTP · factory 192.168.0.1 · user service'),
            ('hanwha', 'Hanwha / Wisenet', 'STW-CGI/Sunapi · factory 192.168.1.100 · user admin'),
        ]
        for key, name, desc in brands:
            row = ttk.Frame(body)
            row.pack(anchor='w', pady=4)
            ttk.Radiobutton(row, text=name, variable=self.brand_var, value=key,
                            command=self._on_brand_change).pack(side=tk.LEFT)
            ttk.Label(row, text=desc, foreground='gray', font=('Helvetica', 9)).pack(side=tk.LEFT, padx=(12, 0))

    def _setup_render_camera_list(self, body):
        ttk.Label(body, text="Load the cameras you want to program",
                  font=('Helvetica', 12, 'bold')).pack(anchor='w', pady=(10, 8))
        ttk.Label(body,
            text="99% of jobs come with a CSV. Paste the contents into the Smart Import dialog, or open the Camera List tab to add entries manually.",
            foreground='gray', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(0, 12))
        btns = ttk.Frame(body)
        btns.pack(anchor='w', pady=(4, 14))
        if hasattr(self, 'show_smart_import_dialog'):
            ttk.Button(btns, text="📋 Smart Import (paste CSV)…", width=32,
                       command=self.show_smart_import_dialog).pack(side=tk.LEFT)
        ttk.Button(btns, text="📂 Open Camera List tab", width=24,
                   command=lambda: self.notebook.select(self.cameras_tab)).pack(side=tk.LEFT, padx=(10, 0))
        # Live count
        try:
            count = len(self.camera_data.get_all())
        except Exception:
            count = 0
        ttk.Label(body, text=f"Current camera list: {count} entries",
                  font=('Helvetica', 10)).pack(anchor='w')

    def _make_scrollable_frame(self, parent):
        """v5.0.1 — return a Frame that grows beyond `parent`'s visible area.
        A vertical scrollbar appears automatically. MouseWheel scrolls when
        the cursor is over the canvas. Used by step renderers whose content
        clips on shorter screens / higher DPI scaling."""
        canvas = tk.Canvas(parent, borderwidth=0, highlightthickness=0)
        vsb = ttk.Scrollbar(parent, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        inner = ttk.Frame(canvas)
        inner_id = canvas.create_window((0, 0), window=inner, anchor='nw')

        def _on_inner_configure(_e):
            canvas.configure(scrollregion=canvas.bbox('all'))
        def _on_canvas_configure(e):
            canvas.itemconfigure(inner_id, width=e.width)
        inner.bind('<Configure>', _on_inner_configure)
        canvas.bind('<Configure>', _on_canvas_configure)

        def _on_mousewheel(e):
            canvas.yview_scroll(int(-1 * (e.delta / 120)), 'units')
        canvas.bind('<Enter>', lambda _e: canvas.bind_all('<MouseWheel>', _on_mousewheel))
        canvas.bind('<Leave>', lambda _e: canvas.unbind_all('<MouseWheel>'))
        canvas.bind('<Destroy>', lambda _e: canvas.unbind_all('<MouseWheel>'))
        return inner

    def _operations_registry(self):
        """Single source of truth for the operations the app offers.

        Setup Step 5 renders these grouped as a list; the Operations tab
        renders the same set as a colored grid. They used to be two
        hand-maintained lists that had already drifted apart — the same
        handler carried different names on each screen ("Batch Test" vs
        "Batch Password Test", "Grab Snapshots" vs "Capture Images"), and two
        operations existed on only one of them, so an operator following the
        Setup flow could never find Validate Password at all.

        Returns (group, label, blurb, handler_or_None, tile_color) tuples.
        A missing handler renders disabled rather than crashing."""
        def h(name):
            return getattr(self, name, None)
        return [
            ('Prep', "🔑  Users & Passwords",
             "Make sure your password list is loaded (and any extra user accounts are "
             "configured) before programming.",
             lambda: self.notebook.select(self.passwords_tab), '#607D8B'),

            ('Programming', "🟢  Program New Cameras",
             "Step-by-step programming wizard with admin/password confirm, optional "
             "factory-default-first, and review screen.",
             h('start_program_wizard'), '#4CAF50'),
            ('Programming', "⚡  Switch Loading",
             "Plug ALL cameras into the switch at once — the toolkit programs each in "
             "whatever order it's discovered, matching cameras to CSV rows by MAC. "
             "Requires every CSV row to have a MAC.",
             h('start_switch_loading_wizard'), '#FF6F00'),
            ('Programming', "🔌  Switch Port Map",
             "Read the PoE switch: which camera is on which port, fill the MACs in the "
             "list from the ports, PoE-cycle a port, plan the second pass. Pairs with "
             "Switch Loading.",
             h('show_switch_port_map'), '#5D4037'),
            ('Programming', "🔄  Update / Change Settings",
             "Push IP / hostname / DHCP-toggle changes to cameras that are ALREADY "
             "programmed.",
             h('start_update_wizard'), '#2196F3'),
            ('Programming', "🔐  Change Password",
             "Rotate the admin password on already-programmed cameras.",
             h('start_change_password_wizard'), '#F44336'),

            ('Verify', "✅  Confirm Programming",
             "Walk the camera list, verify each is at its assigned IP with correct "
             "hostname / users / network config.",
             h('start_confirm_wizard'), '#00ACC1'),
            ('Verify', "📡  Test / Ping",
             "Quick reachability check — ping every camera at its assigned IP and "
             "export the results.",
             h('start_ping_wizard'), '#FF9800'),
            ('Verify', "✓  Validate Password",
             "Test ONE password against ALL cameras in the list.",
             h('start_validate_wizard'), '#607D8B'),
            ('Verify', "🧪  Batch Password Test",
             "Test MULTIPLE passwords to find unknown camera credentials.",
             h('start_batch_test_wizard'), '#795548'),

            ('Capture / Reset', "📷  Grab Snapshots",
             "Capture and save a still image from each camera. Used for install "
             "documentation.",
             h('start_capture_wizard'), '#9C27B0'),
            ('Capture / Reset', "⚠   Factory Default",
             "Wipe one or more cameras back to factory state (prompts for IP and the "
             "existing password).",
             h('start_factory_default_wizard'), '#E91E63'),
        ]

    def _setup_render_operations(self, body):
        # v5.0.1 — wrap operations content in a scrollable frame. At 1920x1080
        # with 150% DPI scaling the four ops groups overrun the visible window,
        # hiding Factory Default and the bottom-right scroll affordance. The
        # canvas+scrollbar pairing keeps everything reachable at any DPI.
        body = self._make_scrollable_frame(body)
        ttk.Label(body, text="What do you want to do with these cameras?",
                  font=('Helvetica', 12, 'bold')).pack(anchor='w', pady=(10, 8))
        # v5.3.7 — Next is locked on this step until an operation is picked.
        ttk.Label(body, text="Pick what to do first — Next unlocks once you choose an operation below.",
                  foreground='#E65100', font=('Helvetica', 10, 'bold')).pack(anchor='w', pady=(0, 6))
        ttk.Label(body,
            text="Pick the operation. Each one runs against the camera list you loaded in Step 4. Configure passwords first if you need to (top button).",
            foreground='gray', font=('Helvetica', 9), wraplength=900, justify=tk.LEFT).pack(anchor='w', pady=(0, 10))
        # v5.3.5 — auto-print a DYMO label per finished camera (also in Tools ▾,
        # so it can be flipped mid-run).
        ttk.Checkbutton(body, text="🏷  Print a DYMO label as each camera finishes  (#number / IP / model)",
                        variable=self._dymo_auto_var_get()).pack(anchor='w', pady=(0, 8))

        # v5.0 b2 — full ops grid wired to the REAL wizard methods. Each
        # button now resolves to the proper handler (e.g. update_wizard
        # not the classic programmer). Disabled state ONLY when the
        # underlying method genuinely doesn't exist on the app.
        # Grouped view of the shared registry — same set, same names as the
        # Operations tab, because both read from one list now.
        ops_grouped = []
        for group, label, blurb, cmd, _color in self._operations_registry():
            if not ops_grouped or ops_grouped[-1][0] != group:
                ops_grouped.append((group, []))
            ops_grouped[-1][1].append((label, blurb, cmd))
        for group_name, group_ops in ops_grouped:
            ttk.Label(body, text=group_name, font=('Helvetica', 10, 'bold'),
                      foreground='#555').pack(anchor='w', pady=(10, 4))
            for label, desc, cmd in group_ops:
                row = ttk.Frame(body)
                row.pack(fill=tk.X, pady=2)
                enabled = bool(cmd)
                bg = '#E8F5E9' if enabled else '#EEEEEE'
                fg = '#1B5E20' if enabled else '#999999'
                def _picked(c=cmd):
                    # v5.3.7 — picking an operation is what unlocks Next.
                    try:
                        self._setup_next_btn.configure(state='normal', text='Next →')
                    except Exception:
                        pass
                    c()
                btn = tk.Button(row, text=label, anchor='w', width=28,
                                font=('Helvetica', 10, 'bold'), bg=bg, fg=fg,
                                relief=tk.RAISED, padx=10, pady=6, cursor='hand2',
                                command=_picked if enabled else (lambda: None))
                btn.pack(side=tk.LEFT)
                if not enabled:
                    btn.configure(state='disabled')
                ttk.Label(row, text=desc, foreground='gray', font=('Helvetica', 9),
                          wraplength=520, justify=tk.LEFT).pack(side=tk.LEFT, padx=(12, 0))

    def _setup_render_status(self, body):
        # v5.2.1 — Step 6 IS the live status screen (banner, checklist, log),
        # not a page with a button that jumped to it.
        holder = ttk.Frame(body)
        holder.pack(fill=tk.BOTH, expand=True)
        self._setup_status_holder = holder
        self._mount_status_view(holder)

    def _update_window_title(self):
        """Keep the active brand in the title bar. A session running in the
        wrong brand used to be invisible until discovery results looked odd."""
        try:
            v = getattr(self, '_title_version', APP_VERSION)
            self.root.title(f"CCTV IP Toolkit v{v}  —  {self.protocol.BRAND_NAME} mode"
                            f"  -  Brian Preston")
        except Exception:
            pass

    def _on_brand_change(self):
        """Handle brand radio button change."""
        new_brand = self.brand_var.get()
        if new_brand not in PROTOCOLS:
            return
        self.protocol = PROTOCOLS[new_brand]()
        self.protocol.log_callback = self.log
        self.protocol.cancel_check = lambda: self.cancel_flag
        self.settings.set('general', 'brand', new_brand)
        self._update_window_title()
        self.factory_ip_label.config(
            text=f"Factory IP: {self.protocol.FACTORY_IP}  |  User: {self.protocol.DEFAULT_USER}")
        # Clear discovered list (different brand = different cameras)
        self.discovered_cameras = []
        self.refresh_discovered_list()
        self.log(f"Switched to {self.protocol.BRAND_NAME} protocol")
        # Restart background scan for new brand
        self.root.after(1000, lambda: self.background_scan(force=True, quiet=False))

    # ------------------------------------------------------------------
    # Session-level interface + DHCP server (v4.3 — declared once, top-bar)
    # ------------------------------------------------------------------
    def _resolve_session_iface(self):
        """Returns the dict for the currently selected session interface, or None
        for Auto-detect. Updates self.session_iface as a side effect."""
        sel = self.session_iface_var.get()
        if not sel or sel == 'Auto-detect':
            self.session_iface = None
            return None
        for iface in self._session_interfaces:
            if iface['label'] == sel:
                self.session_iface = iface
                return iface
        self.session_iface = None
        return None

    def _current_ipv4_for_index(self, iface_index):
        """Live-lookup the current IPv4 assigned to a given InterfaceIndex.
        Returns the first non-link-local IPv4 found (preferring public/RFC1918
        over 169.254), or '' if the NIC has no IPv4. Used at DHCP enable time
        to avoid binding to the dropdown's stale snapshot (WinError 10049).
        """
        if iface_index in (None, '', 0):
            return ''
        try:
            import subprocess
            cmd = (f"Get-NetIPAddress -InterfaceIndex {int(iface_index)} -AddressFamily IPv4 "
                   "-ErrorAction SilentlyContinue | Select-Object -ExpandProperty IPAddress")
            r = subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, text=True, timeout=5,
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if r.returncode != 0:
                return ''
            ips = [ln.strip() for ln in r.stdout.splitlines() if ln.strip()]
            # Prefer non-link-local
            non_ll = [ip for ip in ips if not ip.startswith('169.254.')]
            if non_ll:
                return non_ll[0]
            if ips:
                return ips[0]
        except Exception:
            pass
        return ''

    def _mac_for_ip(self, ip):
        """Look up the MAC that's currently answering for `ip` via the OS ARP
        table. Returns the normalized 12-hex MAC, or '' if not resolvable.
        Used by the wait-loop OUI gate to verify lease holders."""
        try:
            import subprocess
            r = subprocess.run(['arp', '-a', ip],
                               capture_output=True, text=True, timeout=3,
                               creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if r.returncode != 0:
                return ''
            for line in r.stdout.splitlines():
                # Look for a hex-MAC token on the same line as the IP
                parts = line.split()
                for tok in parts:
                    if _normalize_mac(tok):
                        return _normalize_mac(tok)
        except Exception:
            pass
        return ''

    def _lease_holder_is_camera(self, mac):
        """True if the given MAC is consistent with the active brand's
        camera-vendor OUI list OR the user's MAC whitelist. Empty MAC means
        we couldn't resolve — treat as "yes, give it a chance" so we don't
        block legitimate cameras when ARP hasn't populated yet."""
        if not mac:
            return True  # ARP not populated yet — let downstream auth decide
        try:
            whitelist = _parse_mac_whitelist(self.settings.get('general', 'dhcp_mac_whitelist') or '')
        except Exception:
            whitelist = set()
        norm = _normalize_mac(mac)
        if norm and norm in whitelist:
            return True
        try:
            brand_ouis = list(getattr(self.protocol, 'MAC_OUIS', []) or [])
        except Exception:
            brand_ouis = []
        if not brand_ouis:
            return True  # No brand-OUIs registered — fail open, can't enforce
        return _mac_oui_allowed(mac, brand_ouis)

    def _build_dhcp_mac_filter(self):
        """Build the MAC-allowlist callable passed into BundledDHCPServer.
        Returns a function(mac_str) → bool. None means "filter disabled —
        accept everyone" (back-compat with the old DHCP behavior).

        The filter passes a MAC if EITHER:
          1. Its OUI (first 3 bytes) is in the active brand's MAC_OUIS, OR
          2. The full MAC is in the user's whitelist setting.

        Built fresh on every DHCP enable so brand switches and whitelist
        edits take effect on the next DHCP toggle (no app restart needed)."""
        try:
            enabled = (self.settings.get('general', 'dhcp_mac_filter_enabled') or 'true').strip().lower() == 'true'
        except Exception:
            enabled = True
        if not enabled:
            return None

        try:
            brand_ouis = list(getattr(self.protocol, 'MAC_OUIS', []) or [])
        except Exception:
            brand_ouis = []
        try:
            whitelist = _parse_mac_whitelist(self.settings.get('general', 'dhcp_mac_whitelist') or '')
        except Exception:
            whitelist = set()

        if not brand_ouis and not whitelist:
            # Nothing to enforce — treat as disabled rather than refusing every
            # request (would leave the DHCP server functionally dead).
            self.log("[dhcp] MAC filter ON but active brand has no OUIs and whitelist is empty — filter inactive for this run.")
            return None

        # Snapshot for closure capture
        ouis_snapshot = tuple(brand_ouis)
        wl_snapshot = frozenset(whitelist)

        def is_allowed(mac):
            norm = _normalize_mac(mac)
            if not norm:
                return False
            if norm in wl_snapshot:
                return True
            return _mac_oui_allowed(mac, ouis_snapshot)

        return is_allowed

    def _on_session_iface_change(self, event=None):
        """Interface picker changed — if DHCP server is running, stop it
        (it was bound to the previous NIC)."""
        self._resolve_session_iface()
        if self.session_dhcp_server:
            self.log("Interface changed — stopping bundled DHCP server "
                     "(must re-arm on new interface)")
            try:
                self.session_dhcp_server.stop()
            except Exception:
                pass
            self.session_dhcp_server = None
            self.session_dhcp_var.set(False)
            self.session_dhcp_confirmed = False
            self.session_dhcp_status.configure(text="(disabled)", foreground='gray')

    def _on_session_dhcp_toggle(self):
        """DHCP toggle clicked. Enable: pre-flight + typed confirm + start
        server. Disable: stop server."""
        if not self.session_dhcp_var.get():
            # Disable
            if self.session_dhcp_server:
                try:
                    self.session_dhcp_server.stop()
                except Exception:
                    pass
                self.session_dhcp_server = None
            self.session_dhcp_confirmed = False
            self.session_dhcp_status.configure(text="(disabled)", foreground='gray')
            self.log("Bundled DHCP server: disabled")
            return

        # Enable path
        iface = self._resolve_session_iface()
        if not iface:
            messagebox.showwarning(
                "Pick an interface first",
                "Choose a specific Network Interface above before enabling the\n"
                "bundled DHCP server. Auto-detect won't work — the server has to\n"
                "bind to one specific NIC.",
                parent=self.root)
            self.session_dhcp_var.set(False)
            return

        # v4.5.x — re-resolve the iface IP RIGHT NOW. The dropdown's snapshot
        # of `iface['ip']` was taken when the dropdown was populated and can
        # be stale: auto-multihome adds/removes IPs, the user reselects the
        # interface, DHCP renews on the laptop's own NIC, etc. If the cached
        # IP is no longer assigned, sock.bind() fails with WinError 10049
        # (WSAEADDRNOTAVAIL). Look up the current IPv4 by InterfaceIndex
        # instead and refuse cleanly if the NIC has no IPv4.
        fresh_ip = self._current_ipv4_for_index(iface.get('index'))
        if not fresh_ip:
            messagebox.showerror(
                "Interface has no IPv4",
                f"The selected interface (index {iface.get('index')}, "
                f"label '{iface.get('label', '?')}') currently has NO IPv4 "
                "address assigned.\n\n"
                "Pick a different interface, or assign an IPv4 to this one "
                "(static or via DHCP) and try again.",
                parent=self.root)
            self.session_dhcp_var.set(False)
            return
        if fresh_ip != iface.get('ip'):
            self.log(f"Bundled DHCP: iface IP refreshed {iface.get('ip')} → {fresh_ip} (snapshot was stale)")
            iface = dict(iface)  # don't mutate the dropdown's stored dict
            iface['ip'] = fresh_ip

        cfg = self.session_dhcp_config
        lease_ip = cfg.get('lease_ip', '').strip()
        if not lease_ip:
            messagebox.showwarning("Lease IP required",
                                   "Open Configure DHCP... and set a lease IP first.",
                                   parent=self.root)
            self.session_dhcp_var.set(False)
            return

        # Pre-flight: detect existing DHCP on this interface
        self.session_dhcp_status.configure(
            text=f"pre-flight probing {iface['ip']}...",
            foreground='#1565C0')
        self.root.update_idletasks()
        probe = probe_existing_dhcp(iface['ip'], timeout=3.0)
        if probe.get('found'):
            messagebox.showerror(
                "Existing DHCP detected — REFUSING",
                f"Another DHCP server replied on {iface['ip']}\n"
                f"(server: {probe.get('server_ip', 'unknown')}).\n\n"
                "Running our DHCP server here would conflict and could break\n"
                "the network. Refusing to enable.\n\n"
                "If this is supposed to be an isolated programming network,\n"
                "unplug the upstream DHCP source and try again.",
                parent=self.root)
            self.session_dhcp_var.set(False)
            self.session_dhcp_confirmed = False
            self.session_dhcp_status.configure(
                text="blocked — existing DHCP found", foreground='#B71C1C')
            return

        # Typed-confirmation modal
        if not self._dhcp_typed_confirm_session(iface['ip'], lease_ip):
            self.session_dhcp_var.set(False)
            self.session_dhcp_confirmed = False
            self.session_dhcp_status.configure(text="cancelled", foreground='gray')
            return

        # MAC filter — only ACK leases to camera-vendor OUIs (active brand) +
        # user-whitelisted MACs. Disabling the filter restores the old
        # accept-everyone behavior. Built fresh on every start so brand /
        # whitelist changes take effect on the next DHCP toggle.
        is_allowed_mac = self._build_dhcp_mac_filter()

        # Start the server
        try:
            self.session_dhcp_server = BundledDHCPServer(
                iface_ip=iface['ip'],
                lease_ip=lease_ip,
                subnet_mask=cfg.get('subnet_mask', '255.255.255.0'),
                router_ip=cfg.get('router_ip') or iface['ip'],
                dns_ip=cfg.get('dns_ip', '8.8.8.8'),
                lease_secs=int(cfg.get('lease_secs', 300)),
                log_fn=lambda m: self.log(f"[dhcp] {m}"),
                is_allowed_mac=is_allowed_mac,
            )
            self.session_dhcp_server.start()
            self.session_dhcp_confirmed = True
            self.session_dhcp_status.configure(
                text=f"serving {lease_ip} on {iface['ip']}", foreground='#2E7D32')
            self.log(f"Bundled DHCP server started — leasing {lease_ip} on {iface['ip']}")
        except Exception as e:
            # Translate the most common cryptic Windows error.
            err_msg = str(e)
            if '10049' in err_msg or 'WSAEADDRNOTAVAIL' in err_msg.upper() or 'requested address is not valid' in err_msg.lower():
                err_msg = (f"WinError 10049: The IP we tried to bind to "
                           f"({iface['ip']}) is not currently assigned to any "
                           f"NIC.\n\n"
                           "This usually means the dropdown's snapshot is stale. "
                           "Re-select the interface from the top-bar dropdown to "
                           "refresh, then try again.\n\n"
                           f"(Original: {e})")
            messagebox.showerror("DHCP server failed to start",
                                 f"Could not start bundled DHCP server:\n\n{err_msg}",
                                 parent=self.root)
            self.session_dhcp_server = None
            self.session_dhcp_var.set(False)
            self.session_dhcp_confirmed = False
            self.session_dhcp_status.configure(text=f"failed: {e}", foreground='#B71C1C')

    def _dhcp_typed_confirm_session(self, iface_ip, lease_ip):
        """Modal — type OFFER LEASES to confirm enabling the bundled DHCP."""
        dlg = tk.Toplevel(self.root)
        dlg.title("Confirm: enable bundled DHCP server")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        result = {'ok': False}

        warn = tk.Label(dlg, text="⚠  ABOUT TO RUN A DHCP SERVER  ⚠",
                        bg='#B71C1C', fg='white',
                        font=('Helvetica', 14, 'bold'), padx=20, pady=10)
        warn.pack(fill=tk.X)

        body = ttk.Frame(dlg, padding=20)
        body.pack(fill=tk.BOTH, expand=True)
        msg = (
            f"Interface : {iface_ip}\n"
            f"Lease IP  : {lease_ip}\n\n"
            "DO NOT enable this on a corporate or residential network.\n"
            "Cameras AND laptops AND phones AND TVs will all try to take this\n"
            "lease and you will break things.\n\n"
            "Pre-flight saw no existing DHCP on this interface, but pre-flight\n"
            "is not magic. Use only on isolated camera-programming networks.\n\n"
            "Type  OFFER LEASES  below to confirm:"
        )
        ttk.Label(body, text=msg, justify=tk.LEFT,
                  font=('Helvetica', 10)).pack(anchor='w')
        entry = ttk.Entry(body, width=30, font=('Helvetica', 11))
        entry.pack(anchor='w', pady=(10, 0), ipady=3)
        entry.focus_set()

        btns = ttk.Frame(body)
        btns.pack(anchor='e', pady=(15, 0))

        def _ok():
            if entry.get().strip() == 'OFFER LEASES':
                result['ok'] = True
                dlg.destroy()
            else:
                messagebox.showwarning("Not confirmed",
                                       "Type OFFER LEASES exactly (case-sensitive).",
                                       parent=dlg)

        ttk.Button(btns, text="Cancel", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Enable DHCP", command=_ok).pack(side=tk.RIGHT, padx=4)
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        _center_on_parent(dlg, self.root, 0, 0)
        self.root.wait_window(dlg)
        return result['ok']

    def show_dhcp_config_dialog(self):
        """Configure the bundled DHCP server's parameters (lease IP, mask,
        router, DNS, lease seconds). Changes apply on next enable; if the
        server is currently running, prompt to restart."""
        cfg = self.session_dhcp_config
        dlg = tk.Toplevel(self.root)
        dlg.title("Configure bundled DHCP server")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        body = ttk.Frame(dlg, padding=20)
        body.pack(fill=tk.BOTH, expand=True)
        ttk.Label(body, text="Bundled DHCP parameters",
                  font=('Helvetica', 12, 'bold')).grid(
            row=0, column=0, columnspan=2, sticky='w', pady=(0, 12))
        ttk.Label(body,
            text="Hands ONE fixed IP to whatever camera plugs in. Used as the\n"
                 "rendezvous IP after factory reset and as the primary discovery\n"
                 "address when the server is on. Changes apply when DHCP is\n"
                 "next enabled.",
            foreground='gray', font=('Helvetica', 9)).grid(
            row=1, column=0, columnspan=2, sticky='w', pady=(0, 14))

        fields = [
            ('Lease IP',           'lease_ip'),
            ('Subnet mask',        'subnet_mask'),
            ('Default gateway',    'router_ip'),
            ('DNS server',         'dns_ip'),
            ('Lease seconds',      'lease_secs'),
        ]
        entries = {}
        for i, (label, key) in enumerate(fields, start=2):
            ttk.Label(body, text=label + ':', font=('Helvetica', 10)).grid(
                row=i, column=0, sticky='w', pady=3, padx=(0, 8))
            v = tk.StringVar(value=str(cfg.get(key, '')))
            ent = ttk.Entry(body, textvariable=v, width=22, font=('Helvetica', 10))
            ent.grid(row=i, column=1, sticky='w', pady=3, ipady=2)
            entries[key] = v

        # MAC filter section — keeps managed switches and stray devices on the
        # programming segment from racing the cameras for the single lease IP.
        # Default ON: only camera-vendor OUIs (active brand) get leases.
        # Whitelist accepts additional full MACs.
        ttk.Separator(body, orient='horizontal').grid(
            row=10, column=0, columnspan=2, sticky='ew', pady=(14, 8))
        ttk.Label(body, text="MAC filter (anti-race protection)",
                  font=('Helvetica', 11, 'bold')).grid(
            row=11, column=0, columnspan=2, sticky='w')
        ttk.Label(body,
            text="Without this, a managed PoE switch with a web UI (or any\n"
                 "stray DHCP client on the segment) can grab the lease IP\n"
                 "before your camera does. The filter ACKs only camera-vendor\n"
                 "OUIs for the active brand, plus the whitelist below.",
            foreground='gray', font=('Helvetica', 9)).grid(
            row=12, column=0, columnspan=2, sticky='w', pady=(2, 6))

        filter_enabled_var = tk.BooleanVar(
            value=(self.settings.get('general', 'dhcp_mac_filter_enabled') or 'true').strip().lower() == 'true')
        ttk.Checkbutton(body, text="Enable MAC filter (recommended — default ON)",
                        variable=filter_enabled_var).grid(
            row=13, column=0, columnspan=2, sticky='w', pady=(0, 6))

        ttk.Label(body, text="Whitelist (extra MACs to allow — one per line):",
                  font=('Helvetica', 10)).grid(
            row=14, column=0, columnspan=2, sticky='w')
        whitelist_text = tk.Text(body, height=4, width=36, font=('Consolas', 9),
                                 relief=tk.SUNKEN, borderwidth=1)
        whitelist_text.grid(row=15, column=0, columnspan=2, sticky='w', pady=(2, 2))
        whitelist_text.insert('1.0', self.settings.get('general', 'dhcp_mac_whitelist') or '')
        ttk.Label(body,
            text="Format: B8:A4:4F:8B:F3:BB or B8-A4-4F-8B-F3-BB or B8A44F8BF3BB.\n"
                 "One per line, or comma/semicolon separated.",
            foreground='gray', font=('Helvetica', 8)).grid(
            row=16, column=0, columnspan=2, sticky='w', pady=(0, 4))

        btns = ttk.Frame(body)
        btns.grid(row=20, column=0, columnspan=2, sticky='e', pady=(15, 0))

        def _save():
            new_cfg = dict(cfg)
            for key, var in entries.items():
                val = var.get().strip()
                if key == 'lease_secs':
                    try:
                        new_cfg[key] = max(60, int(val))
                    except ValueError:
                        messagebox.showwarning("Invalid", "Lease seconds must be an integer.",
                                               parent=dlg)
                        return
                else:
                    new_cfg[key] = val
            self.session_dhcp_config = new_cfg
            # Persist MAC filter settings (these are global, not per-config-dict)
            self.settings.set('general', 'dhcp_mac_filter_enabled',
                              'true' if filter_enabled_var.get() else 'false')
            wl_raw = whitelist_text.get('1.0', tk.END).strip()
            self.settings.set('general', 'dhcp_mac_whitelist', wl_raw)
            self.log("Bundled DHCP config updated.")
            if self.session_dhcp_server:
                if messagebox.askyesno(
                    "Restart DHCP server?",
                    "DHCP server is running with the OLD config. Restart with\n"
                    "the new settings now?",
                    parent=dlg):
                    self.session_dhcp_var.set(False)
                    self._on_session_dhcp_toggle()
                    dlg.destroy()
                    self.session_dhcp_var.set(True)
                    self._on_session_dhcp_toggle()
                    return
            dlg.destroy()

        ttk.Button(btns, text="Cancel", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Save", command=_save).pack(side=tk.RIGHT, padx=4)
        _center_on_parent(dlg, self.root, 0, 0)

    def _build_tab_header(self, parent, title, subtitle=None, title_size=16):
        """Standardized top-of-tab header: screen title plus optional subtitle.

        This used to draw its own green '← Back to wizard' button, which meant
        every one of these screens showed that button TWICE — once here at the
        top-left and again in the app header at the top-right. One exit
        affordance, always in the same place, is the whole point; the app
        header owns it now."""
        header = ttk.Frame(parent)
        header.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(header, text=f"{title}",
                  font=('Helvetica', title_size, 'bold')).pack(side=tk.LEFT)
        if subtitle:
            ttk.Label(header, text=f"  •  {subtitle}",
                      font=('Helvetica', 10), foreground='gray').pack(side=tk.LEFT, padx=(10, 0))
        return header

    def create_cameras_tab(self):
        """Camera list editor tab"""
        self.cameras_frame = ttk.Frame(self.cameras_tab, padding="10")
        self.cameras_frame.pack(fill=tk.BOTH, expand=True)
        frame = self.cameras_frame

        self._build_tab_header(
            frame, "Camera List",
            "Add cameras here for programming, pinging, and other operations")
        
        # Toolbar
        toolbar = ttk.Frame(frame)
        toolbar.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(toolbar, text="➕ Add Camera", command=self.add_camera).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="✏️ Edit", command=self.edit_camera).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🗑️ Delete", command=self.delete_camera).pack(side=tk.LEFT, padx=2)
        ttk.Separator(toolbar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=10)
        ttk.Button(toolbar, text="📋 Smart Import/Paste", command=self.smart_import).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="📤 Export CSV", command=self.export_cameras).pack(side=tk.LEFT, padx=2)
        ttk.Separator(toolbar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=10)
        ttk.Button(toolbar, text="🔄 Reset Status", command=self.reset_status).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🗑️ Clear Done", command=self.clear_processed).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🗑️ Clear All", command=self.clear_all_cameras).pack(side=tk.LEFT, padx=2)
        ttk.Separator(toolbar, orient='vertical').pack(side=tk.LEFT, fill=tk.Y, padx=10)
        ttk.Button(toolbar, text="⚠️ Factory Default", command=self.factory_default_camera).pack(side=tk.LEFT, padx=2)
        
        # Camera list treeview
        columns = ('name', 'hostname', 'ip', 'mac', 'gateway', 'subnet', 'model', 'new_ip', 'swport', 'status')
        self.camera_tree = ttk.Treeview(frame, columns=columns, show='headings', height=15, selectmode='extended')
        # v5.3.0 — where the camera plugs in (switch / port), from the sheet or the port map.
        self.camera_tree.heading('swport', text='Switch / Port')
        self.camera_tree.column('swport', width=110)
        
        self.camera_tree.heading('name', text='Camera Name')
        self.camera_tree.heading('hostname', text='Hostname')
        self.camera_tree.heading('ip', text='IP Address')
        self.camera_tree.heading('mac', text='MAC Address')
        self.camera_tree.heading('gateway', text='Gateway')
        self.camera_tree.heading('subnet', text='Subnet')
        self.camera_tree.heading('model', text='Model')
        self.camera_tree.heading('new_ip', text='New IP')
        self.camera_tree.heading('status', text='Status')
        
        self.camera_tree.column('name', width=130)
        self.camera_tree.column('hostname', width=130)
        self.camera_tree.column('ip', width=110)
        self.camera_tree.column('mac', width=130)
        self.camera_tree.column('gateway', width=100)
        self.camera_tree.column('subnet', width=100)
        self.camera_tree.column('model', width=100)
        self.camera_tree.column('new_ip', width=110)
        self.camera_tree.column('status', width=80)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=self.camera_tree.yview)
        self.camera_tree.configure(yscrollcommand=scrollbar.set)
        
        self.camera_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Double-click to edit
        self.camera_tree.bind('<Double-1>', lambda e: self.edit_camera())
        # Right-click context menu (v4.3)
        self.camera_tree.bind('<Button-3>', self._on_camera_right_click)
        # Keyboard shortcuts
        self.camera_tree.bind('<Delete>', lambda e: self.delete_camera())
        self.camera_tree.bind('<Return>', lambda e: self.edit_camera())
        self.camera_tree.bind('<Control-a>', lambda e: self.camera_tree.selection_set(self.camera_tree.get_children()))
        
        # Status bar
        self.camera_status = tk.StringVar(value="0 cameras")
        ttk.Label(frame, textvariable=self.camera_status, font=('Helvetica', 10)).pack(anchor=tk.W, pady=(5, 0))
        
        # Refresh list
        self.refresh_camera_list()
    
    def create_discovered_tab(self):
        """Discovered cameras tab - shows what's on the network"""
        frame = ttk.Frame(self.discovered_tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)

        self._build_tab_header(
            frame, "Discovered Cameras",
            "Cameras found on the network (not your programming list)")
        
        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(0, 5))
        self.rescan_btn = ttk.Button(btn_frame, text="🔄 Rescan Network", command=self.rescan_network)
        self.rescan_btn.pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="📋 Copy Selected to Camera List", command=self.copy_discovered_to_list).pack(side=tk.LEFT, padx=2)
        self.copy_new_btn = ttk.Button(btn_frame, text="📋 Copy All New to Camera List", command=self.copy_new_discovered_to_list)
        self.copy_new_btn.pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="🗑 Clear", command=self.clear_discovered).pack(side=tk.LEFT, padx=2)
        
        # Password bar placeholder for discovered tab
        self.discovered_password_bar = tk.Frame(frame)
        self.discovered_password_bar.pack(fill=tk.X)
        
        # Treeview
        columns = ('ip', 'hostname', 'model', 'mac', 'gateway', 'subnet', 'dhcp', 'on_list')
        self.discovered_tree = ttk.Treeview(frame, columns=columns, show='headings', selectmode='extended')
        
        col_widths = {'ip': 120, 'hostname': 150, 'model': 140, 'mac': 140, 'gateway': 110, 'subnet': 100, 'dhcp': 50, 'on_list': 200}
        col_labels = {'ip': 'IP', 'hostname': 'HOSTNAME', 'model': 'MODEL', 'mac': 'MAC', 
                      'gateway': 'GATEWAY', 'subnet': 'SUBNET', 'dhcp': 'DHCP', 'on_list': 'ON LIST'}
        for col in columns:
            self.discovered_tree.heading(col, text=col_labels.get(col, col.upper()))
            self.discovered_tree.column(col, width=col_widths.get(col, 100))
        
        # Tag for cameras already on list (gray out)
        self.discovered_tree.tag_configure('on_list', foreground='#999999')
        self.discovered_tree.tag_configure('new_cam', foreground='#000000')
        self.discovered_tree.tag_configure('mismatch', foreground='#CC6600')
        self.discovered_tree.tag_configure('linklocal', foreground='#0066CC', font=('Helvetica', 9, 'bold'))
        self.discovered_tree.tag_configure('bosch', foreground='#006633')
        self.discovered_tree.tag_configure('bosch_new', foreground='#006633', font=('Helvetica', 9, 'bold'))
        
        scroll = ttk.Scrollbar(frame, orient='vertical', command=self.discovered_tree.yview)
        self.discovered_tree.configure(yscrollcommand=scroll.set)
        self.discovered_tree.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scroll.pack(fill=tk.Y, side=tk.RIGHT)
        # Keyboard shortcuts for discovered tree
        self.discovered_tree.bind('<Return>', lambda e: self.copy_discovered_to_list())
        self.discovered_tree.bind('<Control-a>', lambda e: self.discovered_tree.selection_set(self.discovered_tree.get_children()))
        
        # Status bar with countdown
        status_frame = ttk.Frame(frame)
        status_frame.pack(fill=tk.X, pady=(5, 0))
        self.discovered_status = tk.StringVar(value="Startup scan running...")
        ttk.Label(status_frame, textvariable=self.discovered_status, font=('Helvetica', 10)).pack(side=tk.LEFT)
        self.rescan_countdown_var = tk.StringVar(value="")
        ttk.Label(status_frame, textvariable=self.rescan_countdown_var, 
                 font=('Helvetica', 9), foreground='#888888').pack(side=tk.RIGHT)
        self._rescan_seconds_left = 0
        
        # Store discovered cameras separately
        self.discovered_cameras = []
    
    def _get_camera_list_macs(self):
        """Get dict of MAC → camera data for duplicate/mismatch checking"""
        mac_map = {}
        for cam in self.camera_data.cameras:
            mac = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
            if mac:
                mac_map[mac] = cam
        return mac_map
    
    def _check_discovered_vs_list(self, discovered_cam, list_cam):
        """Compare discovered camera against Camera List entry, return list of mismatches"""
        mismatches = []
        placeholder = '(Auth Required)'
        
        # Compare IP
        disc_ip = discovered_cam.get('ip', '').strip()
        list_ip = list_cam.get('ip', '').strip()
        if disc_ip and list_ip and disc_ip != list_ip:
            mismatches.append(f"IP: {disc_ip} ≠ {list_ip}")
        
        # Compare hostname — flag if discovered has one but list doesn't
        disc_host = discovered_cam.get('hostname', '').strip().lower()
        list_host = list_cam.get('hostname', '').strip().lower()
        if disc_host and list_host and disc_host != list_host:
            mismatches.append(f"hostname differs")
        elif disc_host and not list_host:
            mismatches.append("hostname missing")
        
        # Compare model — flag placeholder
        disc_model = discovered_cam.get('model', '').strip()
        list_model = list_cam.get('model', '').strip()
        if list_model == placeholder and disc_model and disc_model != placeholder:
            mismatches.append("model outdated")
        elif disc_model and list_model and disc_model != list_model and list_model != placeholder:
            mismatches.append("model differs")
        
        # Compare gateway
        disc_gw = discovered_cam.get('gateway', '').strip()
        list_gw = list_cam.get('gateway', '').strip()
        if disc_gw and list_gw and disc_gw != list_gw:
            mismatches.append("gateway")
        
        # Compare subnet
        disc_sub = discovered_cam.get('subnet', '').strip()
        list_sub = list_cam.get('subnet', '').strip()
        if disc_sub and list_sub and disc_sub != list_sub:
            mismatches.append("subnet")
        
        return mismatches
    
    def refresh_discovered_list(self):
        """Refresh the discovered cameras treeview"""
        self.discovered_tree.delete(*self.discovered_tree.get_children())
        mac_map = self._get_camera_list_macs()
        # Also build IP and serial maps for matching auth-required cameras
        ip_map = {}
        serial_map = {}
        for cam in self.camera_data.cameras:
            ip = cam.get('ip', '').strip()
            if ip:
                ip_map[ip] = cam
            serial = cam.get('serial', '')
            if serial:
                serial_map[serial] = cam
        
        new_count = 0
        mismatch_count = 0
        linklocal_count = 0
        other_brand_count = 0
        active_brand = self.protocol.BRAND_KEY
        for cam in self.discovered_cameras:
            # Only show cameras of the brand this session is programming. The
            # list used to be unfiltered, so a Bosch job displayed every Axis
            # camera on the LAN with no way to tell which row was the target.
            cam_brand = cam.get('brand', '')
            if cam_brand and cam_brand != active_brand:
                other_brand_count += 1
                continue

            # Check MAC against camera list first, then serial, then IP
            cam_mac = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
            cam_serial = cam.get('serial', '')
            cam_ip = cam.get('ip', '').strip()
            is_linklocal = cam_ip.startswith('169.254.')

            if is_linklocal:
                linklocal_count += 1
            
            list_cam = None
            if cam_mac:
                list_cam = mac_map.get(cam_mac)
            if not list_cam and cam_serial:
                list_cam = serial_map.get(cam_serial)
            if not list_cam and cam_ip and not is_linklocal:
                # Don't match link-local IPs since they're temporary
                list_cam = ip_map.get(cam_ip)
            
            if list_cam:
                mismatches = self._check_discovered_vs_list(cam, list_cam)
                if mismatches:
                    on_list = f"⚠ Changed: {', '.join(mismatches[:2])}"
                    tag = 'mismatch'
                    mismatch_count += 1
                else:
                    on_list = '✓ Match'
                    tag = 'on_list'
            else:
                if is_linklocal:
                    on_list = '🔧 UNPROGRAMMED'  # Link-local = factory default
                    tag = 'linklocal'
                elif cam.get('needs_initial_password'):
                    # Factory-fresh Bosch: web UI parked on the set-password
                    # page. Nothing is wrong with it — it just hasn't been
                    # commissioned yet, which is exactly what we want to say.
                    on_list = '🔧 NEEDS PASSWORD SET'
                    tag = 'linklocal'
                else:
                    on_list = ''
                    tag = 'new_cam'
                new_count += 1

            # Show link-local marker in IP column
            display_ip = cam_ip
            if is_linklocal:
                display_ip = f"{cam_ip} [LL]"

            display_model = cam.get('model', '')

            self.discovered_tree.insert('', 'end', values=(
                display_ip,
                cam.get('hostname', ''),
                display_model,
                cam.get('mac', ''),
                cam.get('gateway', ''),
                cam.get('subnet', ''),
                cam.get('dhcp', ''),
                on_list
            ), tags=(tag,))
        total = len(self.discovered_cameras) - other_brand_count
        on = total - new_count - mismatch_count
        parts = [f"{total} {self.protocol.BRAND_NAME} discovered"]
        if linklocal_count:
            parts.append(f"{linklocal_count} link-local")
        if new_count:
            parts.append(f"{new_count} new")
        if mismatch_count:
            parts.append(f"{mismatch_count} changed")
        if on:
            parts.append(f"{on} match")
        if other_brand_count:
            parts.append(f"{other_brand_count} other-brand hidden")
        self.discovered_status.set("  •  ".join(parts))
        # Grey out Copy All New button if nothing new
        if new_count == 0:
            self.copy_new_btn.state(['disabled'])
        else:
            self.copy_new_btn.state(['!disabled'])
        self._update_tab_counts()
    
    def copy_discovered_to_list(self):
        """Copy selected discovered cameras to the main camera list"""
        selected = self.discovered_tree.selection()
        if not selected:
            messagebox.showinfo("No Selection", "Select cameras to copy to the Camera List.")
            return
        
        added = 0
        for item in selected:
            idx = self.discovered_tree.index(item)
            if idx >= len(self.discovered_cameras):
                continue
            src = self.discovered_cameras[idx]
            
            cam = {
                'name': src.get('hostname', src.get('ip', '')),
                'ip': src.get('ip', ''),
                'hostname': src.get('hostname', ''),
                'model': src.get('model', '') if src.get('model', '') != '(Auth Required)' else '',
                'serial': src.get('serial', ''),
                'mac': src.get('mac', ''),
                'gateway': src.get('gateway', ''),
                'subnet': src.get('subnet', ''),
                'dhcp': src.get('dhcp', ''),
                'brand': src.get('brand', 'axis'),
                'processed': False
            }
            result = self.camera_data.upsert(cam)
            if result == 'added':
                added += 1
        
        # Dedup pass
        removed = self.camera_data.dedup_camera_list()
        
        if added or removed:
            self.camera_data.save()
            self.refresh_camera_list()
            self.refresh_discovered_list()
            msg = f"Copied {added} camera(s) from Discovered to Camera List"
            if removed:
                msg += f", removed {removed} duplicate(s)"
            self.log(msg)
            messagebox.showinfo("Copied", msg)
    
    def copy_new_discovered_to_list(self):
        """Copy only cameras NOT already on the Camera List (by MAC, serial, or IP)"""
        existing_macs = {}
        existing_serials = {}
        existing_ips = {}
        for cam in self.camera_data.cameras:
            mac = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
            if mac:
                existing_macs[mac] = cam
            serial = cam.get('serial', '')
            if serial:
                existing_serials[serial] = cam
            ip = cam.get('ip', '').strip()
            if ip:
                existing_ips[ip] = cam
        
        added = 0
        skipped = 0
        for src in self.discovered_cameras:
            cam_mac = src.get('mac', '').upper().replace(':', '').replace('-', '').strip()
            cam_serial = src.get('serial', '')
            cam_ip = src.get('ip', '').strip()
            
            # Skip if MAC, serial, or IP already on list
            if cam_mac and cam_mac in existing_macs:
                skipped += 1
                continue
            if cam_serial and cam_serial in existing_serials:
                skipped += 1
                continue
            if cam_ip and cam_ip in existing_ips:
                skipped += 1
                continue
            
            cam = {
                'name': src.get('hostname', src.get('ip', '')),
                'ip': src.get('ip', ''),
                'hostname': src.get('hostname', ''),
                'model': src.get('model', '') if src.get('model', '') != '(Auth Required)' else '',
                'serial': src.get('serial', ''),
                'mac': src.get('mac', ''),
                'gateway': src.get('gateway', ''),
                'subnet': src.get('subnet', ''),
                'dhcp': src.get('dhcp', ''),
                'brand': src.get('brand', 'axis'),
                'processed': False
            }
            result = self.camera_data.upsert(cam)
            if result == 'added':
                added += 1
                # Update maps so next iteration sees it
                if cam_mac:
                    existing_macs[cam_mac] = cam
                if cam_serial:
                    existing_serials[cam_serial] = cam
                if cam_ip:
                    existing_ips[cam_ip] = cam
        
        # Full dedup pass — after adds/merges, remove entries that now share a MAC/serial
        # with a richer entry (catches stale auth-required ghosts)
        removed = self.camera_data.dedup_camera_list()
        
        if added or removed:
            self.camera_data.save()
            self.refresh_camera_list()
            self.refresh_discovered_list()
            msg = f"Copied {added} new camera(s) to Camera List (skipped {skipped} already on list)"
            if removed:
                msg += f", removed {removed} duplicate(s)"
            self.log(msg)
            messagebox.showinfo("Copied", msg)
        else:
            messagebox.showinfo("Nothing New", f"All discovered cameras are already on the Camera List.")
    
    def clear_discovered(self):
        """Clear the discovered cameras list"""
        self.discovered_cameras = []
        self.refresh_discovered_list()
    
    def rescan_network(self):
        """Manual rescan from Discovered tab"""
        self.discovered_cameras = []
        self.refresh_discovered_list()
        self.rescan_btn.configure(text="⏳ Scanning...", state='disabled')
        self.discovered_status.set("Scanning network...")
        self._rescan_seconds_left = 0
        self.rescan_countdown_var.set("Scanning...")
        self.background_scan(force=True)
    
    def _reset_rescan_btn(self):
        """Re-enable the Rescan button after scan completes"""
        try:
            self.rescan_btn.configure(text="🔄 Rescan Network", state='normal')
        except:
            pass

    def create_passwords_tab(self):
        """Password list editor tab + additional users section"""
        # v5.0 b5 — Back-to-wizard at top, ABOVE the vertical split, so the
        # standardized exit button is always visible regardless of how the
        # operator drags the inner panes.
        wrapper = ttk.Frame(self.passwords_tab, padding=(10, 10, 10, 0))
        wrapper.pack(fill=tk.X)
        self._build_tab_header(
            wrapper, "Users & Passwords",
            "Password list for batch testing  +  additional user accounts to create on each camera")

        # v5.0 b8 — Brian: 'move users above the password list stuff'. Flipped
        # so Additional Users is the TOP pane (was being crushed at the
        # bottom). Password List takes the bottom and gets more vertical
        # space proportionally since its scrollable listbox can absorb it.
        outer_split = ttk.PanedWindow(self.passwords_tab, orient=tk.VERTICAL)
        outer_split.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # ---- TOP: Additional Users ----
        users_frame = ttk.LabelFrame(outer_split, text="Additional Users  •  Created on each camera during programming",
                                     padding="10")
        outer_split.add(users_frame, weight=2)

        # Controls FIRST (pack side=BOTTOM so the Add User row is always
        # anchored to the bottom of the pane even when the tree grows).
        users_controls = ttk.Frame(users_frame)
        users_controls.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

        ttk.Label(users_controls, text="Username:").pack(side=tk.LEFT, padx=(0, 3))
        self.new_user_name_var = tk.StringVar()
        self._user_name_entry = ttk.Entry(users_controls, textvariable=self.new_user_name_var, width=14)
        self._user_name_entry.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(users_controls, text="Password:").pack(side=tk.LEFT, padx=(0, 3))
        self.new_user_pwd_var = tk.StringVar()
        ttk.Entry(users_controls, textvariable=self.new_user_pwd_var, width=14).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(users_controls, text="Role:").pack(side=tk.LEFT, padx=(0, 3))
        self.new_user_role_var = tk.StringVar(value='Operator')
        role_combo = ttk.Combobox(users_controls, textvariable=self.new_user_role_var,
                                  values=AdditionalUsersDataManager.ROLES, state='readonly', width=12)
        role_combo.pack(side=tk.LEFT, padx=(0, 8))

        self._add_user_btn = ttk.Button(users_controls, text="Add User", command=self.add_additional_user)
        self._add_user_btn.pack(side=tk.LEFT, padx=3)
        # v5.2.1 — shown only while a double-clicked user is loaded for editing.
        self._cancel_user_edit_btn = ttk.Button(users_controls, text="Cancel Edit",
                                                command=self._cancel_additional_user_edit)
        self._editing_user_idx = None
        ttk.Button(users_controls, text="Delete Selected", command=self.delete_additional_user).pack(side=tk.LEFT, padx=3)
        ttk.Button(users_controls, text="Clear All", command=self.clear_additional_users).pack(side=tk.LEFT, padx=3)

        self.additional_users_status = tk.StringVar(value="0 additional users")
        ttk.Label(users_controls, textvariable=self.additional_users_status,
                 font=('Helvetica', 9), foreground='gray').pack(side=tk.RIGHT)

        # Treeview fills above the controls
        users_top = ttk.Frame(users_frame)
        users_top.pack(fill=tk.BOTH, expand=True)

        cols = ('username', 'password', 'role')
        self.users_tree = ttk.Treeview(users_top, columns=cols, show='headings', height=4)
        self.users_tree.heading('username', text='Username')
        self.users_tree.heading('password', text='Password')
        self.users_tree.heading('role', text='Role')
        self.users_tree.column('username', width=150, anchor='center')
        self.users_tree.column('password', width=150, anchor='center')
        self.users_tree.column('role', width=120, anchor='center')
        users_scroll = ttk.Scrollbar(users_top, orient=tk.VERTICAL, command=self.users_tree.yview)
        self.users_tree.configure(yscrollcommand=users_scroll.set)
        self.users_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        users_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        # v5.2.1 — double-click a user to load it into the row below and edit.
        self.users_tree.bind('<Double-1>', self._edit_additional_user)
        users_frame.bind_all('<Escape>', lambda e: self._cancel_additional_user_edit(), add='+')

        self.refresh_additional_users_list()

        # ---- BOTTOM: Password List ----
        frame = ttk.Frame(outer_split)
        outer_split.add(frame, weight=3)

        # Section header (no Back button here — moved to tab-level header above)
        header = ttk.Frame(frame)
        header.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(header, text="Password List", font=('Helvetica', 13, 'bold')).pack(side=tk.LEFT)
        ttk.Label(header, text="  •  Used for batch password testing to find unknown camera passwords",
                 font=('Helvetica', 10), foreground='gray').pack(side=tk.LEFT, padx=(10, 0))

        # Split view: list on left, add on right
        split = ttk.PanedWindow(frame, orient=tk.HORIZONTAL)
        split.pack(fill=tk.BOTH, expand=True)
        
        # Left: password list
        left_frame = ttk.Frame(split)
        split.add(left_frame, weight=2)
        
        toolbar = ttk.Frame(left_frame)
        toolbar.pack(fill=tk.X, pady=(0, 5))
        
        # Show/hide toggle
        self.passwords_visible = tk.BooleanVar(value=False)
        self.show_hide_btn = ttk.Button(toolbar, text="👁 Show", command=self.toggle_password_visibility)
        self.show_hide_btn.pack(side=tk.LEFT, padx=2)
        
        ttk.Button(toolbar, text="🗑️ Delete Selected", command=self.delete_password).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🗑️ Clear All", command=self.clear_all_passwords).pack(side=tk.LEFT, padx=2)
        
        self.password_listbox = tk.Listbox(left_frame, font=('Courier', 11), height=15)
        pwd_scroll = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.password_listbox.yview)
        self.password_listbox.configure(yscrollcommand=pwd_scroll.set)
        self.password_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        pwd_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Right: add password
        right_frame = ttk.LabelFrame(split, text="Add Password", padding="15")
        split.add(right_frame, weight=1)
        
        # Single entry
        ttk.Label(right_frame, text="Enter a password to add:", font=('Helvetica', 10)).pack(anchor=tk.W)
        self.new_password_var = tk.StringVar()
        pwd_entry = ttk.Entry(right_frame, textvariable=self.new_password_var, font=('Helvetica', 12), width=25)
        pwd_entry.pack(fill=tk.X, pady=(5, 10))
        pwd_entry.bind('<Return>', lambda e: self.add_password())
        
        ttk.Button(right_frame, text="➕ Add Password", command=self.add_password).pack()

        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # v5.0 b8 — Common Defaults promoted ABOVE Bulk Add. Brian flagged
        # b7 layout: bulk-add textbox at height=6 plus Import button pushed
        # the defaults grid off the visible area when the tab header above
        # ate vertical space. Quick-defaults are higher-frequency than bulk
        # imports, so they belong nearer the top of the column.
        ttk.Label(right_frame, text="Common defaults:", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(0, 4))
        defaults_grid = ttk.Frame(right_frame)
        defaults_grid.pack(fill=tk.X, pady=(0, 8))
        common = ["pass", "admin", "root", "password", "123456", "camera", "axis"]
        for i, pwd in enumerate(common):
            r, c = divmod(i, 2)
            btn = ttk.Button(defaults_grid, text=f"+ '{pwd}'",
                             command=lambda p=pwd: self.add_password_quick(p))
            btn.grid(row=r, column=c, padx=2, pady=2, sticky='ew')
        defaults_grid.columnconfigure(0, weight=1)
        defaults_grid.columnconfigure(1, weight=1)

        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # Mass entry — moved BELOW defaults so it can be shorter without
        # eating the quick-add grid. height=4 (was 6) keeps the whole column
        # compact enough to fit alongside the v5.0 b5 tab header.
        ttk.Label(right_frame, text="Bulk add (one per line):", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W)
        self.mass_password_text = scrolledtext.ScrolledText(right_frame, font=('Courier', 10), height=4, width=25)
        self.mass_password_text.pack(fill=tk.X, pady=(5, 5))

        # Right-click menu for mass entry
        mass_menu = tk.Menu(self.mass_password_text, tearoff=0)
        mass_menu.add_command(label="Paste", command=lambda: self.mass_password_text.event_generate('<<Paste>>'))
        mass_menu.add_command(label="Clear", command=lambda: self.mass_password_text.delete('1.0', tk.END))
        self.mass_password_text.bind("<Button-3>", lambda e: mass_menu.tk_popup(e.x_root, e.y_root))

        ttk.Button(right_frame, text="➕ Add All", command=self.mass_add_passwords).pack(pady=(0, 6))

        # Import from file (compact — single button, no extra labels)
        ttk.Button(right_frame, text="📂 Import from file…  (.txt / .csv / .md)",
                   command=self.import_passwords_from_file).pack(pady=(2, 0), fill=tk.X)
        
        # Status
        self.password_status = tk.StringVar(value="0 passwords")
        ttk.Label(left_frame, textvariable=self.password_status, font=('Helvetica', 10)).pack(anchor=tk.W, pady=(5, 0))
        
        self.refresh_password_list()

    def create_operations_tab(self):
        """Operations tab with big buttons and wizards"""
        frame = ttk.Frame(self.operations_tab, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        self._build_tab_header(
            frame, "Operations",
            "Pick what to do with the loaded camera list",
            title_size=20)
        # Spacer below the header
        ttk.Frame(frame, height=10).pack()
        
        # Grid of operation buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.BOTH, expand=True)
        
        # Same registry the Setup flow renders, so the two screens can never
        # again offer different operations under different names. The Prep
        # entry is a navigation shortcut, not an operation — skip it here.
        operations = [(label, blurb, cmd, color)
                      for group, label, blurb, cmd, color in self._operations_registry()
                      if group != 'Prep']

        for i, (text, desc, cmd, color) in enumerate(operations):
            row, col = divmod(i, 3)
            
            btn_container = ttk.Frame(btn_frame)
            btn_container.grid(row=row, column=col, padx=10, pady=10, sticky='nsew')
            
            btn = tk.Button(btn_container, text=text, font=('Helvetica', 12, 'bold'),
                          width=25, height=2, command=cmd, bg='#f0f0f0', relief=tk.RAISED,
                          state=('normal' if cmd else 'disabled'))
            btn.pack(pady=(0, 5))

            # wraplength so the shared (longer) descriptions don't stretch the
            # grid columns out of shape
            ttk.Label(btn_container, text=desc, font=('Helvetica', 9),
                     foreground='gray', justify=tk.CENTER, wraplength=250).pack()
        
        for i in range(3):
            btn_frame.columnconfigure(i, weight=1)
        
        # Cancel button and status
        bottom_frame = ttk.Frame(frame)
        bottom_frame.pack(fill=tk.X, pady=(20, 0))
        
        self.cancel_btn = ttk.Button(bottom_frame, text="⏹️ Cancel Operation", 
                                    command=self.cancel_operation, state='disabled')
        self.cancel_btn.pack(side=tk.LEFT)
        
        # Current operation display
        display_frame = ttk.LabelFrame(bottom_frame, text="Current Operation", padding="10")
        display_frame.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(20, 0))
        
        self.current_camera_label = ttk.Label(display_frame, text="----", font=('Courier', 24, 'bold'))
        self.current_camera_label.pack(side=tk.LEFT)
        
        self.current_status_label = ttk.Label(display_frame, text="Ready", font=('Helvetica', 12))
        self.current_status_label.pack(side=tk.LEFT, padx=(20, 0))
        
        # Preview
        self.preview_frame = ttk.LabelFrame(bottom_frame, text="Preview", padding="5")
        self.preview_label = ttk.Label(self.preview_frame, text="No image")
        self.preview_label.pack()
        
        # ---- Triplett FTP Section ----
        # DORMANT in v4.1 — Triplett Android integration is coming in a future release.
        # The UI is hidden; the implementation (send/retrieve/csv builders, see
        # triplett_send_cameras / _send_passwords / _send_file / _retrieve / _build_triplett_csv_lines /
        # _get_triplett_address / _ftp_push methods below) stays in the file and is
        # re-exposed by flipping TRIPLETT_UI_ENABLED to True.
        TRIPLETT_UI_ENABLED = False
        if TRIPLETT_UI_ENABLED:
            triplett_frame = ttk.LabelFrame(frame, text="📱 Send to Triplett", padding="10")
            triplett_frame.pack(fill=tk.X, pady=(15, 0))

            ttk.Label(triplett_frame,
                     text="Start FTP on the Triplett, then type the address shown on its screen.",
                     foreground='gray', font=('Helvetica', 9)).pack(anchor='w')

            addr_row = ttk.Frame(triplett_frame)
            addr_row.pack(fill=tk.X, pady=(8, 8))
            ttk.Label(addr_row, text="Triplett address:", font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT)
            self.triplett_addr_var = tk.StringVar()
            triplett_entry = ttk.Entry(addr_row, textvariable=self.triplett_addr_var, width=28, font=('Courier', 11))
            triplett_entry.pack(side=tk.LEFT, padx=(10, 0))
            ttk.Label(addr_row, text="e.g. ftp://<device-ip>:2121",
                     foreground='gray', font=('Helvetica', 9)).pack(side=tk.LEFT, padx=(10, 0))

            send_row = ttk.Frame(triplett_frame)
            send_row.pack(fill=tk.X)
            self.triplett_cam_btn = tk.Button(send_row, text="📋 Send Camera List",
                                             command=self.triplett_send_cameras,
                                             bg='#4CAF50', fg='white', font=('Helvetica', 10, 'bold'),
                                             padx=12, pady=4, cursor='hand2')
            self.triplett_cam_btn.pack(side=tk.LEFT, padx=(0, 8))
            self.triplett_pwd_btn = tk.Button(send_row, text="🔑 Send Passwords",
                                             command=self.triplett_send_passwords,
                                             bg='#607D8B', fg='white', font=('Helvetica', 10, 'bold'),
                                             padx=12, pady=4, cursor='hand2')
            self.triplett_pwd_btn.pack(side=tk.LEFT, padx=(0, 8))
            self.triplett_file_btn = tk.Button(send_row, text="📁 Send File...",
                                              command=self.triplett_send_file,
                                              bg='#795548', fg='white', font=('Helvetica', 10, 'bold'),
                                              padx=12, pady=4, cursor='hand2')
            self.triplett_file_btn.pack(side=tk.LEFT)

            recv_row = ttk.Frame(triplett_frame)
            recv_row.pack(fill=tk.X, pady=(8, 0))
            self.triplett_recv_btn = tk.Button(recv_row, text="📥 Retrieve from Triplett",
                                               command=self.triplett_retrieve,
                                               bg='#1976D2', fg='white', font=('Helvetica', 10, 'bold'),
                                               padx=12, pady=4, cursor='hand2')
            self.triplett_recv_btn.pack(side=tk.LEFT, padx=(0, 8))
            ttk.Label(recv_row, text="Downloads images, logs, passwords & results → <export folder>/triplett/",
                     foreground='gray', font=('Helvetica', 9)).pack(side=tk.LEFT)
        else:
            # Placeholder so the user sees the feature is on the roadmap.
            placeholder = ttk.LabelFrame(frame, text="📱 Triplett Android Integration — Coming Soon",
                                         padding="10")
            placeholder.pack(fill=tk.X, pady=(15, 0))
            ttk.Label(placeholder,
                      text="Send camera lists, passwords, and files to the Triplett handheld over FTP, "
                           "and pull back images / logs / results when you're done. Re-enabled in a future build.",
                      foreground='gray', font=('Helvetica', 9), wraplength=720, justify=tk.LEFT).pack(anchor='w')

    # ========================================================================
    # PROGRAMMING STATUS TAB (live checklist for new wizard)
    # ========================================================================
    PROG_STEPS = [
        ('discover',     '1. Detect camera on the network'),
        ('pin',          '2. Lock onto camera (ARP pin)'),
        ('verify_model', '3. Verify camera model'),
        ('firmware',     '4. Read firmware version'),
        ('auth',         '5. Set password / create user'),
        ('extra_users',  '6. Create additional users'),
        ('hostname',     '7. Set hostname'),
        ('network',      '8. Apply IP / network settings'),
        ('verify_online','9. Wait for camera at new IP'),
        ('capture',      '10. Capture serial / MAC / image'),
        ('verify_mac',   '11. Confirm MAC at new IP matches CSV row'),
    ]

    def create_status_tab(self):
        """Live programming status: banner, checklist, log.
        v5.2.1 — parented to root, not the tab, so _mount_status_view() can
        show this same view in Setup Step 6 as well as here."""
        frame = ttk.Frame(self.root, padding="15")
        self._status_view = frame
        frame.pack(in_=self.status_tab, fill=tk.BOTH, expand=True)

        # ---- Big banner ----
        # v4.5.1-beta2: bumped fonts so the wizard banner is legible
        # from across the room. Brian's training-room ask 2026-05-05.
        self._status_banner_frame = tk.Frame(frame, bg='#9E9E9E', padx=20, pady=22)
        self._status_banner_frame.pack(fill=tk.X)
        # v5.2.1 — idle said "READY", which read as "ready for a camera".
        # Nothing is running here; a run shows PLUG IN CAMERA when it wants one.
        self._status_banner_label = tk.Label(self._status_banner_frame,
            text="NOT RUNNING", bg='#9E9E9E', fg='white',
            font=('Helvetica', 42, 'bold'))
        self._status_banner_label.pack()
        self._status_banner_sub = tk.Label(self._status_banner_frame,
            text="Nothing is being programmed. Pick an operation in Step 5 to start.",
            bg='#9E9E9E', fg='white', font=('Helvetica', 18, 'bold'))
        self._status_banner_sub.pack(pady=(6, 0))

        # ---- Camera + progress row ----
        info_row = ttk.Frame(frame)
        info_row.pack(fill=tk.X, pady=(18, 5))
        self._status_camera_label = ttk.Label(info_row,
            text="—", font=('Helvetica', 24, 'bold'))
        self._status_camera_label.pack(side=tk.LEFT)
        self._status_progress_label = ttk.Label(info_row,
            text="", font=('Helvetica', 14), foreground='#555')
        self._status_progress_label.pack(side=tk.RIGHT)

        # ---- Two columns: checklist on left, preview on right ----
        body = ttk.Frame(frame)
        body.pack(fill=tk.BOTH, expand=True, pady=(5, 5))

        # Checklist column
        check_frame = ttk.LabelFrame(body, text="Programming Steps", padding=10)
        check_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self._status_step_widgets = {}
        for step_id, label in self.PROG_STEPS:
            row = ttk.Frame(check_frame)
            row.pack(fill=tk.X, pady=2)
            icon = tk.Label(row, text='○', font=('Helvetica', 14),
                            fg='#999', width=2)
            icon.pack(side=tk.LEFT)
            text = tk.Label(row, text=label, font=('Helvetica', 11),
                            fg='#666', anchor='w')
            text.pack(side=tk.LEFT, fill=tk.X, expand=True)
            detail = tk.Label(row, text='', font=('Helvetica', 9),
                              fg='#888', anchor='e')
            detail.pack(side=tk.RIGHT)
            self._status_step_widgets[step_id] = {
                'icon': icon, 'text': text, 'detail': detail,
            }

        # Preview column
        preview_col = ttk.Frame(body)
        preview_col.pack(side=tk.RIGHT, fill=tk.Y, padx=(15, 0))
        prev_box = ttk.LabelFrame(preview_col, text="Camera Preview", padding=8)
        prev_box.pack(fill=tk.BOTH, expand=False)
        self._status_preview_label = ttk.Label(prev_box, text="(no image yet)",
                                               width=40, anchor='center')
        self._status_preview_label.pack(padx=4, pady=4)

        # ---- Bottom: cancel + log toggle ----
        bottom = ttk.Frame(frame)
        bottom.pack(fill=tk.X, pady=(10, 0))
        self._status_cancel_btn = ttk.Button(bottom, text="⏹️ Cancel",
                                             command=self.cancel_operation,
                                             state='disabled')
        self._status_cancel_btn.pack(side=tk.LEFT)

        self._status_log_visible = tk.BooleanVar(value=True)
        ttk.Checkbutton(bottom, text="Show detailed log",
                        variable=self._status_log_visible,
                        command=self._toggle_status_log).pack(side=tk.LEFT, padx=(15, 0))

        # ---- Detailed log (collapsible) ----
        self._status_log_container = ttk.LabelFrame(frame, text="Detailed Log", padding=5)
        self._status_log_container.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        self._status_log_text = scrolledtext.ScrolledText(
            self._status_log_container, font=('Courier', 9), height=8)
        self._status_log_text.pack(fill=tk.BOTH, expand=True)

        # Tally
        self._status_ok_count = 0
        self._status_fail_count = 0

    def _toggle_status_log(self):
        if self._status_log_visible.get():
            self._status_log_container.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        else:
            self._status_log_container.pack_forget()

    # ---------- Status view API (called from worker thread via root.after) ----
    def status_set_banner(self, text, subtitle='', color='#9E9E9E'):
        self._status_banner_frame.config(bg=color)
        self._status_banner_label.config(text=text, bg=color,
            font=('Helvetica', 42, 'bold'))
        self._status_banner_sub.config(text=subtitle, bg=color,
            font=('Helvetica', 18, 'bold'))

    def status_set_banner_big(self, text, subtitle='', color='#4CAF50'):
        """v4.5.1-beta2: extra-large, room-visible success callout. Used
        for per-camera DONE so it survives a tech glancing away."""
        self._status_banner_frame.config(bg=color)
        self._status_banner_label.config(text=text, bg=color,
            font=('Helvetica', 60, 'bold'))
        self._status_banner_sub.config(text=subtitle, bg=color,
            font=('Helvetica', 22, 'bold'))

    def status_set_camera(self, name='—', detail=''):
        self._status_camera_label.config(text=name)
        self._status_progress_label.config(text=detail)

    def status_reset_steps(self, used_steps=None):
        """Reset all step icons. If used_steps given, dim unused ones."""
        for step_id, w in self._status_step_widgets.items():
            if used_steps is not None and step_id not in used_steps:
                w['icon'].config(text='—', fg='#ccc')
                w['text'].config(fg='#bbb')
            else:
                w['icon'].config(text='○', fg='#999')
                w['text'].config(fg='#666')
            w['detail'].config(text='')

    def status_set_step(self, step_id, state, detail=''):
        """state: 'pending', 'active', 'ok', 'fail', 'skip'."""
        w = self._status_step_widgets.get(step_id)
        if not w:
            return
        if state == 'active':
            w['icon'].config(text='⏳', fg='#FF9800')
            w['text'].config(fg='#000', font=('Helvetica', 11, 'bold'))
        elif state == 'ok':
            w['icon'].config(text='✓', fg='#4CAF50')
            w['text'].config(fg='#444', font=('Helvetica', 11))
        elif state == 'fail':
            w['icon'].config(text='✗', fg='#F44336')
            w['text'].config(fg='#444', font=('Helvetica', 11))
        elif state == 'skip':
            w['icon'].config(text='—', fg='#bbb')
            w['text'].config(fg='#bbb', font=('Helvetica', 11))
        else:  # pending
            w['icon'].config(text='○', fg='#999')
            w['text'].config(fg='#666', font=('Helvetica', 11))
        if detail:
            w['detail'].config(text=detail)

    def status_log(self, msg):
        """Append a line to the embedded detailed log + the main log tab + the
        wizard-run log file (if a run is active — see _open_wizard_run_log)."""
        timestamp = datetime.now().strftime("%H:%M:%S")
        try:
            self._status_log_text.insert(tk.END, f"[{timestamp}] {msg}\n")
            self._status_log_text.see(tk.END)
        except Exception:
            pass
        # Auto-persist to disk for the active wizard run (#11)
        fh = getattr(self, '_wizard_run_log_fh', None)
        if fh:
            try:
                fh.write(f"[{timestamp}] {msg}\n")
                fh.flush()
            except Exception:
                pass
        self.log(msg, _persist_to_file=False)  # main log tab only — file already written

    def _offer_multihome(self, opts, cameras):
        """v4.3 #11 — Auto NIC multi-home setup. Brian's MUST-ASK-FIRST rule.
        If opts['auto_multihome'] is True:
          1. Check elevation. Not admin → friendly message + skip (toolkit
             continues, just without auto multi-home).
          2. Derive every unique subnet from the camera list.
          3. Show explicit consent dialog with the exact wording: which
             interface, how many IPs, that admin is being used.
          4. If consent granted: pick free host IP per subnet, run netsh add,
             save state file for crash-safe cleanup.
          5. Log a summary line per add.
        Returns count of IPs added (for the operator's confidence)."""
        if not opts.get('auto_multihome'):
            return 0
        iface = opts.get('interface') or {}
        iface_index = iface.get('index')
        if not iface_index:
            self.log("⚠ Auto multi-home requested but no interface was selected — skipping.")
            return 0
        # Elevation check
        if not _is_admin_windows():
            messagebox.showwarning("Auto Multi-Home — admin required",
                "Auto Multi-Home needs administrator privileges to add IP addresses to your "
                "network adapter.\n\n"
                "Close the toolkit, right-click → 'Run as administrator', and try again.\n\n"
                "(Programming will continue WITHOUT multi-home for this run.)",
                parent=self.root)
            self.log("⚠ Auto multi-home skipped — toolkit not running as admin.")
            return 0
        # Derive subnets
        subnets = _unique_camera_subnets(cameras)
        if not subnets:
            self.log("⚠ Auto multi-home requested but no usable subnets in camera list — skipping.")
            return 0
        # MUST ASK FIRST — explicit consent dialog
        iface_label = iface.get('label', f"interface index {iface_index}")
        consent_msg = (
            f"In order to program these cameras AND CONFIRM PROGRAMMING, "
            f"the toolkit can set additional IP addresses on:\n\n"
            f"  {iface_label}\n\n"
            f"This run needs {len(subnets)} additional address(es) — one per "
            f"camera-subnet:\n"
            f"  " + "\n  ".join(f"{s['subnet_base']}.x" for s in subnets[:8])
            + (f"\n  ...and {len(subnets) - 8} more" if len(subnets) > 8 else "") + "\n\n"
            f"This requires administrator privileges (which you have, since you launched "
            f"as admin).\n\n"
            f"Cleanup will run automatically at wizard end. If the toolkit crashes, the "
            f"next launch will offer to clean up the leftover addresses.\n\n"
            f"Allow this?"
        )
        if not messagebox.askyesno("Auto Multi-Home — confirm", consent_msg, parent=self.root):
            self.log("⚠ Auto multi-home declined by operator — continuing without.")
            return 0
        # Pick free IPs + add via netsh
        added = []
        for s in subnets:
            chosen = _pick_free_host_ip(s['subnet_base'], s['mask'])
            if not chosen:
                self.log(f"⚠ Auto multi-home: no free host IP found in {s['subnet_base']}.x — skipped.")
                continue
            if _netsh_add_ip(iface_index, chosen, s['mask']):
                added.append({'iface_index': iface_index, 'ip': chosen,
                              'mask': s['mask'], 'subnet_base': s['subnet_base']})
                self.log(f"  ✓ Auto multi-home: added {chosen}/{s['mask']} to {iface_label}")
            else:
                self.log(f"  ✗ Auto multi-home: netsh add failed for {chosen}")
        if added:
            _save_multihome_state(added)
            self.log(f"Auto multi-home: {len(added)} address(es) added. Cleanup at wizard end.")
        return len(added)

    def show_find_camera_anywhere(self):
        """v4.4.8 — Tools menu entry. Opens a non-modal dialog that lets
        the operator sweep multiple /24 subnets for Axis cameras using
        temporary aliases on the selected NIC. Built for the common reuse
        case: a tech plugs in a camera that was previously deployed at a
        customer site with a hardcoded IP and no longer responds to mDNS
        because its services are bound to its (now-unreachable) configured
        static. Aliases are reused from the existing multihome machinery —
        cleanup at dialog close is automatic and crash-resilient."""
        if not _is_admin_windows():
            messagebox.showwarning(
                "Find Camera Anywhere — admin required",
                "Find Anywhere needs administrator privileges to add temporary "
                "IP addresses to your selected network adapter.\n\n"
                "Close the toolkit, right-click → 'Run as administrator', and try again.",
                parent=self.root)
            return
        iface_idx = self._get_interface_index() if hasattr(self, '_get_interface_index') else None
        if not iface_idx:
            messagebox.showwarning(
                "Find Camera Anywhere",
                "No network interface is selected. Choose an interface in the "
                "main window's Interface picker, then re-open this tool.",
                parent=self.root)
            return

        win = tk.Toplevel(self.root)
        win.title("Find Camera Anywhere")
        win.transient(self.root)
        _center_on_parent(win, self.root, 760, 540)

        intro = ("Sweep common deployment /24s for Axis cameras. Each subnet is "
                 "temporarily aliased on the selected NIC, TCP-probed to populate "
                 "ARP, and matched against Axis OUIs. Empty-subnet aliases are "
                 "removed; aliases for hits stay so the wizard can reach them.")
        intro_lbl = ttk.Label(win, text=intro, justify='left')
        intro_lbl.pack(anchor='w', padx=12, pady=(10, 6), fill='x')
        # Bind wraplength to actual width so resizing the dialog re-wraps
        # cleanly instead of clipping (v4.4.8-beta3 layout bug).
        def _rewrap(event=None):
            try:
                w = max(360, win.winfo_width() - 36)
                intro_lbl.configure(wraplength=w)
            except Exception:
                pass
        win.bind('<Configure>', _rewrap)
        win.after(50, _rewrap)

        cfg = ttk.Frame(win); cfg.pack(fill='x', padx=12, pady=4)
        ttk.Label(cfg, text="Candidate /24 subnets (one per line):").pack(anchor='w')
        subnets_text = tk.Text(cfg, height=5, width=30)
        subnets_text.insert('1.0', '\n'.join(DEFAULT_FIND_ANYWHERE_SUBNETS))
        subnets_text.pack(fill='x', pady=2)

        ctl = ttk.Frame(win); ctl.pack(fill='x', padx=12, pady=4)
        sweep_btn = ttk.Button(ctl, text="Sweep")
        sweep_btn.pack(side='left')
        cancel_btn = ttk.Button(ctl, text="Cancel sweep", state='disabled')
        cancel_btn.pack(side='left', padx=(8, 0))
        progress_var = tk.StringVar(value="Idle.")
        ttk.Label(ctl, textvariable=progress_var).pack(side='left', padx=12)

        ttk.Label(win, text="Found cameras:").pack(anchor='w', padx=12, pady=(8, 2))
        results_frame = ttk.Frame(win); results_frame.pack(fill='both', expand=True, padx=12)
        cols = ('ip', 'mac', 'subnet', 'state')
        tree = ttk.Treeview(results_frame, columns=cols, show='headings', height=10)
        for c, w in (('ip', 140), ('mac', 160), ('subnet', 100), ('state', 220)):
            tree.heading(c, text=c.upper())
            tree.column(c, width=w, anchor='w')
        tree.pack(side='left', fill='both', expand=True)
        ysb = ttk.Scrollbar(results_frame, orient='vertical', command=tree.yview)
        ysb.pack(side='right', fill='y')
        tree.configure(yscrollcommand=ysb.set)

        actions = ttk.Frame(win); actions.pack(fill='x', padx=12, pady=(6, 10))

        def _open_web():
            sel = tree.selection()
            if not sel: return
            ip = tree.item(sel[0])['values'][0]
            import webbrowser
            webbrowser.open(f"http://{ip}/")

        def _factory_default():
            sel = tree.selection()
            if not sel: return
            ip = tree.item(sel[0])['values'][0]
            self.start_factory_default_wizard(prefill_ip=ip)

        def _copy_ip():
            sel = tree.selection()
            if not sel: return
            ip = tree.item(sel[0])['values'][0]
            self.root.clipboard_clear(); self.root.clipboard_append(ip)
            messagebox.showinfo("Copied", f"{ip} copied to clipboard.", parent=win)

        ttk.Button(actions, text="Open Web UI", command=_open_web).pack(side='left')
        ttk.Button(actions, text="Factory Default…", command=_factory_default).pack(side='left', padx=(8, 0))
        ttk.Button(actions, text="Copy IP", command=_copy_ip).pack(side='left', padx=(8, 0))
        ttk.Button(actions, text="Close", command=win.destroy).pack(side='right')

        cancel_token = {'cancel': False}

        def do_sweep():
            subnets = [s.strip() for s in subnets_text.get('1.0', 'end').splitlines() if s.strip()]
            # Light validation: each line must look like X.Y.Z (3 octets, all 0-255).
            valid = []
            for s in subnets:
                parts = s.split('.')
                if len(parts) != 3:
                    continue
                try:
                    if all(0 <= int(p) <= 255 for p in parts):
                        valid.append(s)
                except ValueError:
                    pass
            if not valid:
                messagebox.showwarning("Find Anywhere",
                    "No valid /24 subnets in the list. Each line must be 'X.Y.Z' "
                    "(three octets).", parent=win)
                return

            for item in tree.get_children():
                tree.delete(item)
            sweep_btn.config(state='disabled')
            cancel_btn.config(state='normal')
            cancel_token['cancel'] = False

            def work():
                self.log(f"\n{'='*50}\nFind Anywhere: sweeping {len(valid)} subnet(s)\n{'='*50}")
                added_aliases = []  # (iface_idx, ip, subnet_base) to remove if no hit
                kept_aliases = []   # alias entries we keep (registered in multihome state)
                try:
                    for sn in valid:
                        if cancel_token['cancel']:
                            break
                        # Skip aliasing only if PC already has an IP in this /24 ON THE
                        # SELECTED INTERFACE. If a different NIC covers the subnet (e.g.
                        # home-LAN Ethernet has 10.0.7.11/16 which technically covers
                        # 10.0.0.0/24), the OS would route via that NIC — not the
                        # programming NIC where the camera is physically attached. In
                        # that case we still need to alias /24 on the selected iface
                        # so a more-specific /24 route wins for our probes.
                        already = _have_route_to(f"{sn}.1")
                        alias_ip = None
                        if already and already.get('iface_index') == iface_idx:
                            self.log(f"  [{sn}.x] already routable on selected iface from {already['ip']}/{already['prefix_len']}")
                        else:
                            if already:
                                self.log(f"  [{sn}.x] {already['ip']}/{already['prefix_len']} is on iface {already.get('iface_index')} (wrong NIC) — aliasing /24 on selected iface {iface_idx} for a more-specific match")
                            # Pick a free host (skip .1 gateway slot).
                            chosen = _pick_free_host_ip(sn, '255.255.255.0',
                                candidates=(99, 98, 97, 250, 249, 200, 150, 100, 50))
                            if not chosen:
                                self.log(f"  [{sn}.x] no free host IP — skipped")
                                continue
                            if not _netsh_add_ip(iface_idx, chosen, '255.255.255.0'):
                                self.log(f"  [{sn}.x] netsh add {chosen}/24 failed — skipped")
                                continue
                            alias_ip = chosen
                            added_aliases.append((iface_idx, chosen, sn))
                            self.log(f"  [{sn}.x] aliased {chosen}/24 on iface {iface_idx}")
                            time.sleep(0.5)

                        # Sweep.
                        progress_var.set(f"Sweeping {sn}.0/24…")
                        win.update_idletasks()
                        def _prog(done, total):
                            progress_var.set(f"{sn}.0/24 — {done}/{total}")
                            try: win.update_idletasks()
                            except Exception: pass
                        _tcp_probe_sweep(sn, on_progress=_prog, cancel_flag=cancel_token)

                        # Harvest. Filter by the ACTIVE brand's OUIs — this
                        # used to default to Axis in every mode, so a Bosch
                        # camera was swept, seen in ARP, then discarded as a
                        # non-match and its routing alias torn down.
                        time.sleep(0.5)  # let ARP cache settle
                        matches = _arp_matches_in_subnet(
                            sn, oui_bytes=getattr(self.protocol, 'MAC_OUIS', None))
                        if matches:
                            for m in matches:
                                # Fingerprint quickly (no-auth basicdeviceinfo).
                                ident = '?'
                                try:
                                    info = self.protocol.probe_unrestricted(m['ip']) if hasattr(self, 'protocol') else {}
                                    if info.get('model'):
                                        ident = info['model']
                                except Exception:
                                    pass
                                state = f"HTTP-up · {ident}" if ident != '?' else "ARP-only · HTTP not responding"
                                tree.insert('', 'end', values=(m['ip'], m['mac'], f"{sn}.0/24", state))
                                self.log(f"  [{sn}.x] FOUND: {m['ip']}  MAC={m['mac']}  {state}")
                            # Keep this alias — register in multihome state for auto-cleanup.
                            if alias_ip:
                                existing = _load_multihome_state() or []
                                existing.append({'iface_index': iface_idx, 'ip': alias_ip,
                                                 'mask': '255.255.255.0', 'subnet_base': sn,
                                                 '_added_by': 'find_anywhere', '_kept': True})
                                _save_multihome_state(existing)
                                kept_aliases.append(alias_ip)
                        else:
                            # No hit — clean up the alias we added.
                            if alias_ip:
                                _netsh_remove_ip(iface_idx, alias_ip)
                                added_aliases = [a for a in added_aliases if a[1] != alias_ip]
                                self.log(f"  [{sn}.x] no {self.protocol.BRAND_NAME} MACs — "
                                         f"alias {alias_ip} removed")

                    # Final summary.
                    n_found = len(tree.get_children())
                    if cancel_token['cancel']:
                        progress_var.set(f"Cancelled. {n_found} found before stop.")
                    else:
                        progress_var.set(f"Done. {n_found} camera(s) found across {len(valid)} subnet(s).")
                    if kept_aliases:
                        self.log(f"Find Anywhere: kept {len(kept_aliases)} alias(es) for routing to hits.")
                finally:
                    sweep_btn.config(state='normal')
                    cancel_btn.config(state='disabled')

            threading.Thread(target=work, daemon=True).start()

        sweep_btn.config(command=do_sweep)
        cancel_btn.config(command=lambda: cancel_token.update({'cancel': True}))

    def _ensure_route_to_camera(self, target_ip, ask_consent=True):
        """v4.4.7 — When discovery surfaces a camera at an IP we have no path
        to (typical case: the camera was previously programmed with a static
        like 10.0.0.26 and is now plugged into our isolated programming NIC
        on a different subnet), offer to add a same-subnet alias to the
        chosen interface so the toolkit can reach the camera long enough to
        factory-default and reprogram it.

        Skips for link-local (169.254/16) — that path is handled by
        add_linklocal_route(). Skips silently if the route already exists.
        Adds added IPs to the same multihome_state.json that
        _offer_multihome / _cleanup_multihome use, so teardown is automatic
        at wizard end and crash-resilient.

        Returns True if a route now exists, False if we have no route and
        couldn't / weren't allowed to add one (caller should skip the
        candidate camera)."""
        if not target_ip or '.' not in target_ip:
            return False
        if target_ip.startswith('169.254.'):
            return True  # add_linklocal_route handles this lane.
        if _have_route_to(target_ip):
            return True

        iface_idx = self._get_interface_index() if hasattr(self, '_get_interface_index') else None
        if not iface_idx:
            self.log(f"  ⚠ Camera advertised at {target_ip} but no interface selected — can't add a route.")
            return False
        if not _is_admin_windows():
            self.log(f"  ⚠ Camera advertised at {target_ip} on a subnet we have no route to. "
                     f"Relaunch the toolkit as admin to auto-alias and reach it.")
            return False

        parts = target_ip.split('.')
        if len(parts) != 4:
            return False
        subnet_base = '.'.join(parts[:3])
        try:
            target_last = int(parts[3])
        except ValueError:
            return False
        candidates = tuple(n for n in (99, 98, 97, 250, 249, 200, 150, 100, 50)
                           if n != target_last and n != 1)
        chosen = _pick_free_host_ip(subnet_base, '255.255.255.0', candidates=candidates)
        if not chosen:
            self.log(f"  ⚠ No free host IP in {subnet_base}.x to alias for {target_ip}.")
            return False

        if ask_consent:
            consent = [None]
            def _ask():
                consent[0] = messagebox.askyesno(
                    "Add route to discovered camera?",
                    f"Camera discovered at {target_ip}, but the selected adapter\n"
                    f"has no IP on that subnet — there is no route to reach it.\n\n"
                    f"Add a temporary alias  {chosen}/24  to interface {iface_idx}?\n\n"
                    f"Cleanup runs automatically at wizard end.\n"
                    f"(Requires admin — which the toolkit has.)",
                    parent=self.root)
            self.root.after(0, _ask)
            while consent[0] is None and not getattr(self, 'cancel_flag', False):
                time.sleep(0.05)
            if not consent[0]:
                self.log(f"  Operator declined alias for {target_ip} — skipping this candidate.")
                return False

        if _netsh_add_ip(iface_idx, chosen, '255.255.255.0'):
            existing = _load_multihome_state() or []
            existing.append({'iface_index': iface_idx, 'ip': chosen,
                             'mask': '255.255.255.0', 'subnet_base': subnet_base,
                             '_added_by': 'ensure_route_to_camera',
                             '_for_target': target_ip})
            _save_multihome_state(existing)
            self.log(f"  ✓ Added {chosen}/24 to interface {iface_idx} so we can reach {target_ip}")
            time.sleep(1.0)  # Let the OS wire up the address.
            return True
        self.log(f"  ✗ netsh add {chosen}/24 to interface {iface_idx} failed.")
        return False

    def _load_password_cache(self):
        """v4.4.8-beta6 — load {mac_no_sep_upper: password} cache."""
        try:
            if not os.path.exists(PASSWORD_CACHE_FILE):
                return {}
            with open(PASSWORD_CACHE_FILE, 'r', encoding='utf-8') as f:
                return json.load(f) or {}
        except Exception:
            return {}

    def _save_password_cache_entry(self, mac_clean, password):
        """v4.4.8-beta6 — persist a working password for a MAC."""
        if not mac_clean:
            return
        try:
            cache = self._load_password_cache()
            cache[mac_clean] = password
            CONFIG_DIR.mkdir(parents=True, exist_ok=True)
            with open(PASSWORD_CACHE_FILE, 'w', encoding='utf-8') as f:
                json.dump(cache, f, indent=2)
        except Exception:
            pass

    def _find_working_password(self, ip, timeout_per=2, known_mac=None, max_tries=0, first=()):
        """v4.4.8 — Find a password that authenticates against the camera at
        `ip` via basicdeviceinfo.cgi. Tries HTTP Digest first (Axis FW 10+
        default) then Basic.

        beta6: if `known_mac` is given (or we can probe one cheaply via
        no-auth basicdeviceinfo), check the per-MAC password cache first —
        that turns a 2-minute walk into one HTTP roundtrip on cameras we've
        already authenticated against. On success, the working password is
        saved back to the cache for next time.

        Returns the working password string, or None."""
        # Cheap MAC probe so we can hit the cache. Axis basicdeviceinfo
        # no-auth returns SerialNumber == MAC.
        mac_clean = (known_mac or '').upper().replace(':', '').replace('-', '') or None
        if not mac_clean:
            try:
                info = self.protocol.probe_unrestricted(ip) if hasattr(self, 'protocol') else {}
                m = (info or {}).get('mac', '')
                mac_clean = (m or '').upper().replace(':', '').replace('-', '') or None
            except Exception:
                pass

        from requests.auth import HTTPBasicAuth, HTTPDigestAuth

        def _try(pwd):
            for auth_cls in (HTTPDigestAuth, HTTPBasicAuth):
                try:
                    r = requests.post(
                        f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                        json={"apiVersion": "1.0", "method": "getAllProperties"},
                        auth=auth_cls('root', pwd),
                        timeout=timeout_per)
                    if r.status_code == 200:
                        return True
                except Exception:
                    continue
            return False

        # 1. Cache hit?
        if mac_clean:
            cache = self._load_password_cache()
            cached = cache.get(mac_clean)
            if cached is not None and _try(cached):
                self.log(f"  {ip}: auth via cached password for MAC {mac_clean}")
                return cached

        # 2. Walk the saved list.
        # v5.3.0 — `first` (the job's own logins: wizard password, existing
        # password) go ahead of the saved list, and `max_tries` caps the walk.
        # On site an 800-entry list cost 4 minutes per camera and told us
        # nothing a 5-entry job list would not have; a camera that takes none
        # of the job's logins gets a factory reset, not a dictionary attack.
        pwds = [p for p in first if p]
        for p in (self.password_data.get_all() or []):
            if p not in pwds:
                pwds.append(p)
        if max_tries and max_tries > 0:
            pwds = pwds[:max_tries]
        if '' not in pwds:
            pwds.insert(0, '')
        for pwd in pwds:
            if getattr(self, 'cancel_flag', False):
                return None
            if _try(pwd):
                if mac_clean:
                    self._save_password_cache_entry(mac_clean, pwd)
                return pwd
        return None

    def _smart_preflight_via_linklocal(self, iface_idx):
        """v4.4.8-beta10 — Smart pre-flight: ask the camera where it lives.

        Steps:
          1. mDNS scan on the selected interface — finds cameras at link-local.
          2. Probe basicdeviceinfo no-auth at the link-local IP — confirms
             camera HTTP is alive and gets model + serial.
          3. Walk the saved password list (with per-MAC cache + add-pwd-prompt
             fallback) to authenticate via Digest.
          4. With creds, call verify_camera_state at the link-local IP. The
             camera tells us its configured Network.eth0.IPAddress / Subnet /
             Gateway — its REAL operating address, not the link-local fallback.
          5. If that configured IP is on a subnet our selected NIC can't reach,
             auto-alias just that /24 (no per-camera prompt — implicit consent
             from running pre-flight) and re-probe at the configured IP to
             confirm.
          6. Return list of {ip, mac, model, working_pwd, subnet, link_local_ip}.

        Falls back gracefully to (returns []) when:
          - mDNS finds nothing,
          - HTTP at link-local doesn't respond (camera userspace wedged or
            bound only to its configured static — dumb /24 sweep handles those).

        Costs ONE temporary alias per camera at its actual subnet, vs the dumb
        sweep's six. No NIC pollution for empty subnets."""
        out = []
        # v5.2.1 — Axis mDNS + VAPIX password walk: on a Bosch/Hanwha job this
        # can only ever find Axis gear (e.g. a C1004-E speaker on the LAN) and
        # would try the whole password list against it. Axis jobs only.
        if getattr(self.protocol, 'BRAND_KEY', 'axis') != 'axis':
            return out
        try:
            mdns_cams = AxisMDNSDiscovery.discover(timeout=4)
        except Exception:
            return out
        if not mdns_cams:
            return out

        # Make sure link-local route is up so we can talk over 169.254.x.x
        try:
            self.add_linklocal_route()
        except Exception:
            pass

        for mc in mdns_cams:
            if getattr(self, 'cancel_flag', False):
                break
            ll_ip = mc.get('ip', '')
            ll_mac = (mc.get('mac', '') or '').upper()
            if not ll_ip or not ll_mac:
                continue
            mac_clean = ll_mac.replace(':', '').replace('-', '')

            # Confirm HTTP at link-local actually responds (no-auth probe).
            try:
                noauth = self.protocol.probe_unrestricted(ll_ip) or {}
            except Exception:
                noauth = {}
            model = noauth.get('model') or mc.get('model', '?')
            if not noauth.get('model'):
                # No-auth probe failed — the camera might require auth even
                # for getAllUnrestrictedProperties (some FW does), or HTTP
                # isn't bound at link-local. Try a quick TCP connect to /80
                # — if that's dead, the dumb sweep is our only path.
                import socket
                try:
                    with socket.create_connection((ll_ip, 80), timeout=1.5):
                        pass
                except Exception:
                    self.log(f"  smart: {ll_ip} ({ll_mac}) — HTTP dead at link-local, deferring to dumb sweep")
                    continue

            # v4.6.0b9 — short-circuit factory-clean cameras. Brian's 4.6b8
            # test 2026-05-10: smart pass walked all 803 saved passwords
            # against a factory-clean camera (no auth set) for 37 seconds
            # before giving up. The camera has NO password to match — the
            # walk was guaranteed to fail. Fast factory-state probe (single
            # no-auth HTTP request, <100ms): if pwdgrp.cgi action=list
            # returns 200 without auth, the camera is in factory state with
            # no users yet. Skip the walk entirely — the dumb sweep / wait
            # loop will pick this camera up as factory-clean / ready to
            # program. Saves ~37s on retest cycles where the camera was
            # just factory-defaulted.
            try:
                fc_resp = requests.get(
                    f"http://{ll_ip}/axis-cgi/pwdgrp.cgi",
                    params={"action": "list"},
                    timeout=3)
                if fc_resp.status_code == 200:
                    self.log(f"  smart: {ll_ip} ({ll_mac}) — camera is factory-clean (pwdgrp.cgi action=list no-auth=200) — skipping password walk")
                    continue
            except Exception:
                pass  # fall through to the password walk if the probe fails

            # Walk passwords (cache hits in <100ms on a known camera).
            self.log(f"  smart: {ll_ip} ({ll_mac}, {model}) — auth via saved passwords…")
            pwd = self._find_working_password(ll_ip, known_mac=mac_clean)
            if pwd is None:
                self.log(f"  smart: {ll_ip} — no saved pwd authenticated, deferring to dumb sweep")
                continue

            # Ask the camera what it thinks its real address is.
            try:
                state = self.protocol.verify_camera_state(ll_ip, pwd)
            except Exception:
                state = {}
            actual_ip = (state or {}).get('actual_ip') or ''
            actual_subnet = (state or {}).get('actual_subnet') or '255.255.255.0'

            target_ip = actual_ip if actual_ip else ll_ip
            subnet_base = '.'.join(target_ip.split('.')[:3]) if '.' in target_ip else None

            if actual_ip and actual_ip != ll_ip and not actual_ip.startswith('169.254.'):
                # Need a route to the configured IP. Auto-alias without per-camera
                # consent prompt (running pre-flight = implicit consent).
                self.log(f"  smart: {ll_ip} → camera reports its real IP is {actual_ip}/{actual_subnet}")
                if self._ensure_route_to_camera(actual_ip, ask_consent=False):
                    # Re-probe at the configured IP to confirm reachability.
                    try:
                        confirm = self.protocol.probe_unrestricted(actual_ip) or {}
                        if confirm.get('model'):
                            self.log(f"  smart: confirmed reachable at {actual_ip}")
                            target_ip = actual_ip
                    except Exception:
                        pass

            out.append({'ip': target_ip, 'mac': ll_mac, 'model': model,
                        'subnet': subnet_base or 'unknown',
                        'link_local_ip': ll_ip,
                        'working_pwd': pwd,
                        '_via': 'smart'})
        return out

    def _wizard_findreset_pass(self, opts):
        """v4.4.8 — Pre-flight pass at wizard start. Two stages now:

        1. SMART pass (beta10): mDNS at link-local, no-auth probe + saved-pwd
           walk + verify_camera_state to learn the camera's real configured
           IP, then auto-alias just that /24. One alias, one camera, exact
           subnet.

        2. DUMB /24 sweep (beta5): six default deployment subnets, blind
           ARP-probe. Catches cameras where HTTP at link-local is dead OR
           mDNS doesn't surface them.

        Cameras found by stage 1 are MAC-deduped from stage 2 so we don't
        double-prompt. After both stages, per-camera factory-reset prompt
        with cached creds (smart) or fresh pwd walk (dumb).

        Skipped silently when:
          - toolkit not running as admin (alias adds need it)
          - no interface is selected
          - protocol doesn't expose factory_reset"""
        if not _is_admin_windows():
            return 0
        if not hasattr(self, 'protocol') or not hasattr(self.protocol, 'factory_reset'):
            return 0
        iface = (opts or {}).get('interface') or {}
        iface_idx = iface.get('index') or (
            self._get_interface_index() if hasattr(self, '_get_interface_index') else None)
        if not iface_idx:
            return 0

        # v4.6.0b10 — short-circuit pre-flight entirely when the bundled DHCP
        # server says it already has an active lease for a camera-vendor MAC.
        # The server only ACKs leases to camera-OUI MACs (b1 MAC filter), and
        # lease_active flips True the instant it sends the ACK — so a True
        # value means a camera just grabbed the lease, just rebooted, and is
        # in factory-clean state ready to program. No need to scan 6 /24s
        # (~34s) looking for previously-configured cameras to reset; there
        # are none to find. Brian's 4.6b9 test 2026-05-10: 34s of dumb
        # sweep producing 'already factory-clean — no reset prompt needed'
        # — pure overhead.
        srv = getattr(self, 'session_dhcp_server', None)
        try:
            if srv and getattr(srv, 'lease_active', False) and getattr(srv, 'last_client_mac', ''):
                lease_mac = srv.last_client_mac
                if self._lease_holder_is_camera(lease_mac):
                    self.log(f"\nPre-flight: bundled DHCP shows camera {lease_mac} at lease IP — already factory-clean, ready to program. Skipping pre-flight discovery scan.")
                    return 0
        except Exception:
            pass  # Fall through to the normal pre-flight if anything goes wrong

        # ---- Stage 1: smart pass via link-local mDNS + camera self-report ----
        self.log("\nPre-flight (smart): mDNS on link-local + ask each camera its real IP…")
        smart_found = self._smart_preflight_via_linklocal(iface_idx)
        seen_macs_smart = set((f['mac'] or '').upper().replace(':', '').replace('-', '')
                              for f in smart_found if f.get('mac'))
        if smart_found:
            self.log(f"Pre-flight (smart): {len(smart_found)} camera(s) located via self-report.")
        else:
            self.log("Pre-flight (smart): nothing found via link-local — falling through to subnet sweep.")

        # ---- Stage 2: dumb /24 sweep for everything smart pass missed ----
        self.log(f"Pre-flight (sweep): scanning {len(DEFAULT_FIND_ANYWHERE_SUBNETS)} /24(s) on the programming NIC…")

        found = list(smart_found)
        for sn in DEFAULT_FIND_ANYWHERE_SUBNETS:
            if getattr(self, 'cancel_flag', False):
                break
            # v4.6.0b11 — bail mid-sweep when bundled DHCP gets an active
            # camera lease. The b10 entry-check missed this case: pre-flight
            # had already started before the camera grabbed its lease.
            # Without this in-loop check, the dumb sweep churns through 5-6
            # subnets looking for cameras while the answer arrived 13s in.
            # Brian's 4.6b10 trace 2026-05-10: lease ACK at 18:53:00, dumb
            # sweep didn't finish until 18:53:21 = 21 wasted seconds.
            try:
                _srv = getattr(self, 'session_dhcp_server', None)
                if _srv and getattr(_srv, 'lease_active', False) and getattr(_srv, 'last_client_mac', ''):
                    _lease_mac = _srv.last_client_mac
                    if self._lease_holder_is_camera(_lease_mac):
                        self.log(f"Pre-flight (sweep): bundled DHCP picked up camera {_lease_mac} at lease IP mid-sweep — aborting remaining subnet scans.")
                        break
            except Exception:
                pass
            already = _have_route_to(f"{sn}.1")
            alias_ip = None
            if already and already.get('iface_index') == iface_idx:
                pass
            else:
                chosen = _pick_free_host_ip(sn, '255.255.255.0',
                    candidates=(99, 98, 97, 250, 249, 200, 150, 100, 50))
                if not chosen:
                    continue
                if not _netsh_add_ip(iface_idx, chosen, '255.255.255.0'):
                    continue
                alias_ip = chosen
                time.sleep(0.5)
            _tcp_probe_sweep(sn)
            time.sleep(0.5)
            # Brand-filtered: see the note at the Find Anywhere harvest.
            matches = _arp_matches_in_subnet(
                sn, oui_bytes=getattr(self.protocol, 'MAC_OUIS', None))
            # v4.4.8-beta10 — drop matches whose MAC was already located by the
            # smart pass; otherwise we'd prompt the operator twice.
            matches = [m for m in matches if (m.get('mac', '') or '').upper().replace(':', '').replace('-', '') not in seen_macs_smart]
            if matches:
                for m in matches:
                    model = '?'
                    try:
                        info = self.protocol.probe_unrestricted(m['ip']) or {}
                        if info.get('model'):
                            model = info['model']
                    except Exception:
                        pass
                    found.append({'ip': m['ip'], 'mac': m['mac'], 'model': model,
                                  'subnet': sn, '_via': 'sweep'})
                if alias_ip:
                    existing = _load_multihome_state() or []
                    existing.append({'iface_index': iface_idx, 'ip': alias_ip,
                                     'mask': '255.255.255.0', 'subnet_base': sn,
                                     '_added_by': 'wizard_findreset', '_kept': True})
                    _save_multihome_state(existing)
            else:
                if alias_ip:
                    _netsh_remove_ip(iface_idx, alias_ip)

        if not found:
            self.log("Pre-flight: none found — proceeding to normal wait loop.")
            return 0

        # v5.3.0 — Switch Loading: a camera whose MAC is not in the list is not
        # ours. Don't probe its password, don't offer to reset it, don't
        # mention it beyond one line. (The site with 800 production cameras.)
        _sl_mode = bool((opts or {}).get('switch_loading_mode'))
        if _sl_mode:
            _listed = {(c.get('mac') or '').upper().replace(':', '').replace('-', '')
                       for c in self.camera_data.get_all()}
            _listed.discard('')
            _ours, _theirs = [], []
            for f in found:
                _m = (f.get('mac') or '').upper().replace(':', '').replace('-', '')
                (_ours if (_m and _m in _listed) else _theirs).append(f)
            if _theirs:
                self.log(f"Pre-flight: {len(_theirs)} camera(s) on the wire are not in the list — left alone.")
            found = _ours
            if not found:
                self.log("Pre-flight: nothing of ours needs a reset — proceeding to the wait loop.")
                return 0
        _job_pwd = (opts or {}).get('password') or ''
        _sl_cap = 0
        if _sl_mode:
            try:
                _sl_cap = int(self.settings.get('general', 'sl_max_logins') or 5)
            except Exception:
                _sl_cap = 5

        # v4.5.1-beta3: filter out cameras that are already factory-clean.
        # If the operator has already manually reset a camera (paperclip)
        # but its MAC still matches one in the Camera List, the old code
        # would still prompt "Factory-reset?" and demand the existing
        # password — which is blank because the camera IS factory.
        # Detection: no-auth basicdeviceinfo probe AND no-auth pwdgrp.cgi
        # action=list returns 200 (only true on FW 11+ factory cams).
        # FW 10.x factory cams will fall through to the normal flow and
        # the wizard's auth-fallback handles them.
        already_clean = []
        truly_used = []
        brand_key = getattr(self.protocol, 'BRAND_KEY', 'axis')
        # v5.2.1 — one entry per camera. The neighbor table can list the same
        # IP on two interfaces, so one Bosch showed up as both "already
        # factory-clean" AND "previously configured" (reset prompt) 2026-09-28.
        _seen_found = set()
        for f in found:
            _fk = (f.get('mac') or f.get('ip') or '').upper().replace(':', '').replace('-', '')
            if _fk in _seen_found:
                continue
            _seen_found.add(_fk)
            # v5.2.1 — the probes below are axis-cgi only, so every Bosch
            # counted as "previously configured": a factory-fresh Bosch got a
            # factory-reset prompt and an 800-password walk it could never
            # pass (2026-09-28). Bosch has its own factory signal.
            if brand_key != 'axis':
                # Also "ours": a Bosch that already takes THIS job's password
                # (a run that stopped part-way) — program it, don't reset it.
                try:
                    fresh = brand_key == 'bosch' and (
                        BoschRCP.needs_initial_password(f['ip'])
                        or (opts.get('password') and self.protocol.test_password(
                            f['ip'], BOSCH_DEFAULT_USER, opts['password'])))
                except Exception:
                    fresh = False
                (already_clean if fresh else truly_used).append(f)
                continue
            try:
                r1 = requests.post(
                    f"http://{f['ip']}/axis-cgi/basicdeviceinfo.cgi",
                    json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                    timeout=4)
                if r1.status_code == 200:
                    r2 = requests.get(
                        f"http://{f['ip']}/axis-cgi/pwdgrp.cgi",
                        params={"action": "list"},
                        timeout=4)
                    if r2.status_code == 200:
                        already_clean.append(f)
                        continue
                    # v5.3.0 — two more honest answers before "previously
                    # configured, walk passwords, reset":
                    # (a) it already has THIS job's password (a run that
                    #     stopped part-way) — program it, don't reset it;
                    # (b) FW 10.x factory cameras answer 401 to EVERYTHING,
                    #     the user list included, until root is created by an
                    #     authenticated add. The old check called every one of
                    #     them "needs factory reset" on site. Try the add: on a
                    #     factory camera it creates root; on a configured
                    #     camera it is refused and nothing changes.
                    if _job_pwd:
                        try:
                            if self.protocol.test_password(f['ip'], self.protocol.DEFAULT_USER, _job_pwd):
                                f['_has_job_pwd'] = True
                                self.log(f"  {f['ip']}: already has this job's password — will be programmed, not reset")
                                already_clean.append(f)
                                continue
                        except Exception:
                            pass
                        try:
                            if self.protocol.create_initial_user(f['ip'], _job_pwd):
                                _ok = False
                                for _ in range(6):   # a just-reset camera takes a few seconds to accept root
                                    if self.protocol.test_password(f['ip'], self.protocol.DEFAULT_USER, _job_pwd):
                                        _ok = True
                                        break
                                    time.sleep(3)
                                if _ok:
                                    f['_has_job_pwd'] = True
                                    self.log(f"  {f['ip']}: factory camera on older firmware — root password set, will be programmed")
                                    already_clean.append(f)
                                    continue
                        except Exception:
                            pass
            except Exception:
                pass
            truly_used.append(f)

        if already_clean:
            self.log(f"Pre-flight: {len(already_clean)} camera(s) already factory-clean — no reset prompt needed:")
            for f in already_clean:
                self.log(f"  ✓ {f['ip']}  MAC {f['mac']}  ({f.get('model', '?')})  — will be programmed as fresh")
            # v5.2.1 — hand these straight to the wait loop. A non-Axis camera
            # on a DHCP lease (Bosch on the office LAN) is invisible to every
            # wait-loop path unless it reboots, so it waited forever in view.
            # v5.3.0 — Axis too: a camera parked on a foreign static IP with
            # the job's password (or just given root) will never announce
            # itself either; the wait loop pings it where we found it.
            if brand_key != 'axis':
                self._preflight_clean_cams = list(already_clean)
            else:
                self._preflight_clean_cams = [f for f in already_clean if f.get('_has_job_pwd')]
        found = truly_used

        if not found:
            self.log("Pre-flight: every detected camera is already factory-clean — proceeding to normal wait loop.")
            return 0

        self.log(f"Pre-flight: {len(found)} previously-configured camera(s) detected.")
        reset_count = 0
        for f in found:
            if getattr(self, 'cancel_flag', False):
                break
            result = [None]
            def _show(f=f):
                msg = (f"Pre-existing camera detected on the programming NIC:\n\n"
                       f"  IP:    {f['ip']}\n"
                       f"  MAC:   {f['mac']}\n"
                       f"  Model: {f['model']}\n\n"
                       f"This camera carries a hardcoded IP from a previous "
                       f"deployment. Factory-reset it so the wizard can program "
                       f"it as a fresh slot from your camera list?\n\n"
                       f"  Yes    — walk saved passwords, factory-reset, continue\n"
                       f"  No     — leave it alone (skip this camera)\n"
                       f"  Cancel — abort the wizard run")
                result[0] = messagebox.askyesnocancel(
                    f"Factory-reset {f['ip']}?", msg, parent=self.root)
            self.root.after(0, _show)
            while result[0] is None and not getattr(self, 'cancel_flag', False):
                time.sleep(0.05)
            if result[0] is None:
                self.cancel_flag = True
                break
            if not result[0]:
                self.log(f"  {f['ip']}: skipped by operator")
                continue
            # v4.4.8-beta10 — smart pass already authenticated; reuse the pwd.
            if f.get('working_pwd') is not None:
                working_pwd = f['working_pwd']
                self.log(f"  {f['ip']}: reusing pwd from smart-pass auth")
            elif brand_key != 'axis':
                # v5.2.1 — the saved-password walk speaks axis-cgi only.
                self.log(f"  {f['ip']}: saved-password check is Axis-only — asking you")
                working_pwd = None
            else:
                self.log(f"  {f['ip']}: trying the job's logins" + (f" (at most {_sl_cap})" if _sl_cap else " and the saved list") + "…")
                working_pwd = self._find_working_password(
                    f['ip'], known_mac=f.get('mac'), max_tries=_sl_cap,
                    first=(_job_pwd, (opts or {}).get('existing_root_pwd') or ''))
            if working_pwd is None:
                # v4.4.8-beta8 — saved walk failed. Don't silently skip; prompt
                # the operator inline so they can type the password they know
                # without going hunting in the Passwords tab. If it works, save
                # it (list + per-MAC cache) so this never happens again for
                # this camera or any other camera using the same root pwd.
                # v4.5.1-beta3: ALSO offer "Already factory-reset, skip" so
                # the operator who already paperclipped the camera doesn't
                # get stuck in an infinite password loop. (Brian KBO field
                # session 2026-05-05 — manually-reset camera with MAC still
                # in Camera List was unprogrammable because there was no way
                # past the password prompt.)
                self.log(f"  {f['ip']}: no saved password authenticated — prompting operator")

                # Custom 3-button dialog: [OK with pwd] / [Already Factory-Reset] / [Skip]
                choice = [None]  # 'pwd' / 'already_factory' / 'skip'
                pwd_holder = [None]
                def _ask_pwd(f=f):
                    dlg = tk.Toplevel(self.root)
                    dlg.title("Provide camera password")
                    dlg.resizable(False, False)
                    dlg.transient(self.root)
                    dlg.grab_set()
                    body = ttk.Frame(dlg, padding=15)
                    body.pack(fill='both', expand=True)
                    _where = ''
                    try:
                        _fm = (f.get('mac') or '').upper().replace(':', '').replace('-', '')
                        for _c in self.camera_data.get_all():
                            if _fm and (_c.get('mac') or '').upper().replace(':', '').replace('-', '') == _fm:
                                _where = f"  (list: {_c.get('name', '?')}" + (
                                    f", switch {_c.get('switch')} port {_c.get('port')}" if _c.get('port') else '') + ")"
                                break
                    except Exception:
                        pass
                    _guide = switchlib.reset_guide(f.get('model', ''), getattr(self.protocol, 'BRAND_NAME', '')) if switchlib else ''
                    msg = (f"None of the logins tried authenticated against {f['ip']} "
                           f"({f.get('model', '?')}){_where}.\n\n"
                           f"Three options:\n"
                           f"  • Type the password and click OK to factory-reset\n"
                           f"  • Click 'Already factory-reset' if you've already "
                           f"reset this camera by hand (no password needed)\n"
                           f"  • Click Skip to leave this camera alone\n\n"
                           f"How to reset it by hand: {_guide}")
                    ttk.Label(body, text=msg, wraplength=460,
                              justify='left').pack(anchor='w', pady=(0, 10))
                    pwd_var = tk.StringVar()
                    row = ttk.Frame(body)
                    row.pack(fill='x', pady=(0, 12))
                    ttk.Label(row, text="Password:").pack(side='left')
                    e = ttk.Entry(row, textvariable=pwd_var, show='*', width=30)
                    e.pack(side='left', padx=(6, 0))
                    e.focus_set()
                    def _ok():
                        choice[0] = 'pwd'
                        pwd_holder[0] = pwd_var.get()
                        dlg.destroy()
                    def _already():
                        choice[0] = 'already_factory'
                        dlg.destroy()
                    def _skip():
                        choice[0] = 'skip'
                        dlg.destroy()
                    btn_row = ttk.Frame(body)
                    btn_row.pack(fill='x')
                    ttk.Button(btn_row, text="OK", command=_ok, width=10).pack(side='right')
                    ttk.Button(btn_row, text="Skip", command=_skip,
                               width=10).pack(side='right', padx=(0, 6))
                    ttk.Button(btn_row, text="Already factory-reset",
                               command=_already, width=22).pack(side='left')
                    dlg.bind('<Return>', lambda _e: _ok())
                    dlg.bind('<Escape>', lambda _e: _skip())
                    try:
                        self._center_on_parent(dlg)
                    except Exception:
                        pass
                self.root.after(0, _ask_pwd)
                while choice[0] is None and not getattr(self, 'cancel_flag', False):
                    time.sleep(0.05)

                if choice[0] == 'skip' or choice[0] is None:
                    self.log(f"  {f['ip']}: operator skipped")
                    continue
                if choice[0] == 'already_factory':
                    self.log(f"  {f['ip']}: operator confirmed already factory — no reset needed; wizard will program it as fresh")
                    reset_count += 1  # treat as if reset succeeded — wizard's main loop will program it on next discovery
                    continue
                typed_pwd = pwd_holder[0]
                if not typed_pwd:
                    self.log(f"  {f['ip']}: empty password — skipped")
                    continue
                # Try the typed password.
                from requests.auth import HTTPBasicAuth, HTTPDigestAuth
                authed = False
                for auth_cls in (HTTPDigestAuth, HTTPBasicAuth):
                    try:
                        r = requests.post(
                            f"http://{f['ip']}/axis-cgi/basicdeviceinfo.cgi",
                            json={"apiVersion": "1.0", "method": "getAllProperties"},
                            auth=auth_cls('root', typed_pwd), timeout=3)
                        if r.status_code == 200:
                            authed = True
                            break
                    except Exception:
                        continue
                if not authed:
                    self.log(f"  {f['ip']}: typed password also rejected — skipped")
                    self.root.after(0, lambda f=f: messagebox.showwarning(
                        "Password rejected",
                        f"The password you typed didn't authenticate against "
                        f"{f['ip']} either. Camera might be in a non-standard "
                        f"state — try the existing Tools → Factory Default "
                        f"flow, or hard-reset via the camera's physical button.",
                        parent=self.root))
                    continue
                # Persist for next time.
                self.password_data.add(typed_pwd)
                mac_clean = (f.get('mac', '') or '').upper().replace(':', '').replace('-', '') or None
                if mac_clean:
                    self._save_password_cache_entry(mac_clean, typed_pwd)
                self.log(f"  {f['ip']}: typed password authenticated — saved to list + cache")
                working_pwd = typed_pwd
            self.log(f"  ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
            self.log(f"  ▸ Pre-flight chain for {f['ip']} ({f.get('model','?')})")
            self.log(f"    1/3  Located via {f.get('_via','?')} pass — MAC {f['mac']}")
            self.log(f"    2/3  Authenticated as root with saved password{' (cached)' if f.get('working_pwd') else ''}")
            self.log(f"    3/3  Sending factory_reset…")
            try:
                ok = self.protocol.factory_reset(f['ip'], working_pwd)
                if ok:
                    self.log(f"         ✓ accepted — camera rebooting now")
                    self.log(f"         awaiting fresh DHCP DISCOVER / mDNS announce on the wait loop")
                    reset_count += 1
                else:
                    self.log(f"         ✗ factory_reset returned False — skipping this slot")
            except Exception as e:
                self.log(f"         ✗ factory_reset exception: {e}")
            self.log(f"  ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")

        if reset_count:
            self.log(f"\nPre-flight complete: {reset_count} camera(s) factory-reset and rebooting.")
            # v4.6.0b7 — was: blind time.sleep(8) regardless of actual camera
            # state. Now: poll the reset IPs every 500ms for up to 8s, exit
            # as soon as ALL of them have stopped responding to ping (which
            # means they've successfully gone offline for the reboot). On a
            # fast camera (most modern Axis), this saves 5-7s vs the blind
            # sleep. Worst case still capped at 8s like before.
            self.log(f"Waiting (up to 8s) for camera(s) to drop offline before the wait loop catches them coming back…")
            reset_ips = []
            for entry in found:
                ip = entry.get('ip', '')
                if ip and ip not in reset_ips:
                    reset_ips.append(ip)
            deadline = time.time() + 8.0
            while time.time() < deadline:
                all_offline = True
                for ip in reset_ips:
                    if self.ping_camera(ip, timeout_ms=400):
                        all_offline = False
                        break
                if all_offline:
                    elapsed = 8.0 - (deadline - time.time())
                    self.log(f"  ✓ All {reset_count} camera(s) confirmed offline after {elapsed:.1f}s")
                    break
                time.sleep(0.5)
        return reset_count

    def _cleanup_multihome(self):
        """Tear down whatever _offer_multihome added. Idempotent — safe to
        call even if no multi-home was set up. Removes the state file when
        all entries are removed."""
        entries = _load_multihome_state()
        if not entries:
            return
        if not _is_admin_windows():
            self.log("⚠ Cleanup needed for auto multi-home but toolkit is not admin — leaving state file for next launch.")
            return
        removed = 0
        leftover = []
        for e in entries:
            if _netsh_remove_ip(e['iface_index'], e['ip']):
                removed += 1
            else:
                leftover.append(e)
        if removed:
            self.log(f"Auto multi-home cleanup: removed {removed} address(es).")
        if leftover:
            self.log(f"⚠ {len(leftover)} address(es) couldn't be removed — kept in state for retry.")
            _save_multihome_state(leftover)
        else:
            _clear_multihome_state()

    def _open_wizard_run_log(self):
        """Auto-open EXPORT_DIR/wizard_logs/wizard_run_<timestamp>.log for the
        duration of a wizard run. Every status_log/log line is also written to
        disk so a crashed/interrupted run still leaves a complete log artifact.
        Brian's CMH 2026-04-30 ask (v4.3 list item k / #11): the manual Save
        Log button is fine but operators forget to click it, and a crash mid-
        run loses everything. This makes persistence automatic.
        Returns path string or None on failure."""
        try:
            from datetime import datetime as _dt
            ts = _dt.now().strftime('%Y%m%d_%H%M%S')
            log_dir = EXPORT_DIR / 'wizard_logs'
            log_dir.mkdir(parents=True, exist_ok=True)
            path = log_dir / f'wizard_run_{ts}.log'
            self._wizard_run_log_fh = open(path, 'w', encoding='utf-8', buffering=1)
            self._wizard_run_log_fh.write(f"=== Wizard run started {_dt.now().isoformat()} "
                                          f"(CCTV IP Toolkit {getattr(self, '_title_version', APP_VERSION)}) ===\n")
            self._wizard_run_log_fh.flush()
            return str(path)
        except Exception:
            self._wizard_run_log_fh = None
            return None

    def _close_wizard_run_log(self):
        fh = getattr(self, '_wizard_run_log_fh', None)
        if fh:
            try:
                from datetime import datetime as _dt
                fh.write(f"=== Wizard run ended {_dt.now().isoformat()} ===\n")
                fh.close()
            except Exception:
                pass
            self._wizard_run_log_fh = None

    def status_set_preview(self, image_data=None):
        if not HAS_PIL:
            return
        if image_data is None:
            self._status_preview_label.config(image='', text='(no image yet)')
            self._status_preview_image = None
            return
        try:
            img = Image.open(BytesIO(image_data))
            img.thumbnail((280, 200), Image.Resampling.LANCZOS)
            self._status_preview_image = ImageTk.PhotoImage(img)
            self._status_preview_label.config(image=self._status_preview_image, text='')
        except Exception as e:
            self._status_preview_label.config(image='', text='(preview error)')
            try:
                self.log(f"  Camera Preview could not draw the picture: {e!r}")
            except Exception:
                pass

    def _status_preview_text(self, text):
        """v5.3.6 — say in the preview box why there is no picture."""
        try:
            self._status_preview_image = None
            self._status_preview_label.config(image='', text=text)
        except Exception:
            pass

    def status_enable_cancel(self, enable):
        self._status_cancel_btn.config(state='normal' if enable else 'disabled')

    def create_log_tab(self):
        """Log and results tab"""
        frame = ttk.Frame(self.log_tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Header
        header = ttk.Frame(frame)
        header.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(header, text="Operation Log", font=('Helvetica', 16, 'bold')).pack(side=tk.LEFT)
        ttk.Button(header, text="Clear Log", command=self.clear_log).pack(side=tk.RIGHT)
        ttk.Button(header, text="Save Log...", command=self.save_log).pack(side=tk.RIGHT, padx=(0, 5))
        self.log_cancel_btn = ttk.Button(header, text="⏹️ Cancel Operation", 
                                         command=self.cancel_operation, state='disabled')
        self.log_cancel_btn.pack(side=tk.RIGHT, padx=(0, 10))
        
        # Log text
        self.log_text = scrolledtext.ScrolledText(frame, font=('Courier', 10), height=25)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Right-click context menu for log
        log_menu = tk.Menu(self.log_text, tearoff=0)
        log_menu.add_command(label="Copy", command=lambda: self.log_copy_selection())
        log_menu.add_command(label="Copy All", command=lambda: self.log_copy_all())
        log_menu.add_separator()
        log_menu.add_command(label="Select All", command=lambda: self.log_text.tag_add('sel', '1.0', 'end'))
        log_menu.add_separator()
        log_menu.add_command(label="Clear Log", command=self.clear_log)
        self.log_text.bind('<Button-3>', lambda e: log_menu.tk_popup(e.x_root, e.y_root))
        
        # Status bar
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(frame, textvariable=self.status_var, font=('Helvetica', 10), 
                 relief=tk.SUNKEN, anchor=tk.W).pack(fill=tk.X, pady=(10, 0))
    
    # ========================================================================
    # CAMERA LIST MANAGEMENT
    # ========================================================================
    def refresh_camera_list(self):
        self.camera_tree.delete(*self.camera_tree.get_children())
        cameras = self.camera_data.get_all()
        valid = 0
        for i, cam in enumerate(cameras):
            if cam.get('status') == 'failed':
                reason = cam.get('fail_reason', 'unknown')
                status = f"✗ Failed: {reason}" if reason else "✗ Failed"
            elif cam.get('processed'):
                status = "✓ Done"
            elif cam.get('ip') and cam.get('gateway') and cam.get('subnet'):
                status = "Ready"
                valid += 1
            else:
                missing = []
                if not cam.get('ip'):
                    missing.append("IP")
                if not cam.get('gateway'):
                    missing.append("GW")
                if not cam.get('subnet'):
                    missing.append("Subnet")
                status = f"⚠ Need {', '.join(missing)}"
            display_model = cam.get('model', '')
            pass  # Brand is global — no per-camera prefix needed
            sw, pt = str(cam.get('switch') or '').strip(), str(cam.get('port') or '').strip()
            swport = f"{sw} / {pt}" if (sw and pt) else (sw or pt)
            self.camera_tree.insert('', 'end', iid=str(i), values=(
                cam.get('name', ''), cam.get('hostname', ''), cam.get('ip', ''), cam.get('mac', ''),
                cam.get('gateway', ''), cam.get('subnet', ''), display_model,
                cam.get('new_ip', ''), swport, status
            ))
        self.camera_status.set(f"{len(cameras)} cameras total, {valid} ready for programming")
        self._update_tab_counts()
    
    def _update_tab_counts(self):
        """Update tab labels with counts"""
        cam_count = len(self.camera_data.get_all())
        self.notebook.tab(self.cameras_tab, text=f"📋 Camera List ({cam_count})")
        if hasattr(self, 'discovered_tab'):
            disc_count = len(getattr(self, 'discovered_cameras', []))
            self.notebook.tab(self.discovered_tab, text=f"📡 Discovered ({disc_count})")
    
    def add_camera(self):
        dialog = CameraEditorDialog(self.root, settings=self.settings)
        if dialog.result:
            self.camera_data.add(dialog.result)
            self.refresh_camera_list()
            self.log(f"Added camera: {dialog.result['name']}")
    
    def edit_camera(self):
        selected = self.camera_tree.selection()
        if not selected:
            messagebox.showinfo("Select Camera", "Please select a camera to edit")
            return
        idx = int(selected[0])
        cameras = self.camera_data.get_all()
        if idx < len(cameras):
            dialog = CameraEditorDialog(self.root, camera=cameras[idx], settings=self.settings)
            if dialog.result:
                self.camera_data.update(idx, dialog.result)
                self.refresh_camera_list()
                self.log(f"Updated camera: {dialog.result['name']}")
    
    def delete_camera(self):
        selected = self.camera_tree.selection()
        if not selected:
            messagebox.showinfo("Select Camera", "Please select a camera to delete")
            return
        count = len(selected)
        label = "camera" if count == 1 else f"{count} cameras"
        if messagebox.askyesno("Confirm Delete", f"Delete {label}?"):
            # Delete in reverse order so indexes don't shift
            for item in sorted(selected, key=lambda x: int(x), reverse=True):
                self.camera_data.delete(int(item))
            self.refresh_camera_list()
            self.log(f"Deleted {count} camera(s)")
    
    def clear_all_cameras(self):
        if messagebox.askyesno("Confirm", "Delete ALL cameras from the list?"):
            self.camera_data.clear()
            self.refresh_camera_list()
            self.log("Cleared all cameras")
    
    def reset_status(self):
        """Reset all processed/failed flags back to Ready"""
        cameras = self.camera_data.get_all()
        count = sum(1 for cam in cameras if cam.get('processed') or cam.get('status') == 'failed')
        if count == 0:
            messagebox.showinfo("Nothing to Reset",
                "No cameras are marked as done or failed.\n\n"
                "All cameras already show 'Ready' status.")
            return
        for cam in cameras:
            cam['processed'] = False
            cam.pop('status', None)
            cam.pop('fail_reason', None)
        self.camera_data.save()
        self.refresh_camera_list()
        self.log(f"Reset status on {count} camera(s) back to Ready")

    def reset_status_selected(self):
        """Reset processed/failed flags back to Ready for SELECTED rows only."""
        sel = self.camera_tree.selection()
        if not sel:
            return
        cameras = self.camera_data.get_all()
        # v5.3.2 — by row, not by name: two real cameras can share a name
        # (CMH63 C1.02.135 is both #11 and #26) and the name match hit both.
        count = 0
        for cam in self._selected_cameras():
            if cam.get('processed') or cam.get('status') == 'failed':
                cam['processed'] = False
                cam.pop('status', None)
                cam.pop('fail_reason', None)
                count += 1
        if count == 0:
            messagebox.showinfo("Nothing to Reset",
                "Selected rows are already in 'Ready' state.")
            return
        self.camera_data.save()
        self.refresh_camera_list()
        self.log(f"Reset status on {count} selected camera(s) back to Ready")

    # ------------------------------------------------------------------
    # v5.3.1 — DYMO labels: install number, IP and model (no camera name)
    # ------------------------------------------------------------------
    def _dymo_server(self):
        url = (self.settings.get('general', 'dymo_server') or '').strip() or 'http://127.0.0.1:8099'
        return url.rstrip('/')

    @staticmethod
    def _dymo_label_text(cam, row_index):
        num = str(cam.get('number') or '').strip() or str(row_index + 1)
        ip = (cam.get('new_ip') or cam.get('ip') or '').strip()
        model = (cam.get('model') or '').strip()
        if _placeholder_model(model):
            model = ''
        lines = [f"#{num}"]
        if ip:
            lines.append(ip)
        if model:
            lines.append(model)
        return '\n'.join(lines)

    @staticmethod
    def _dymo_label_pt(text):
        # Fixed size, not auto-fit (Brian 9/28: auto-fit was "that big"). 145 pt
        # fits a 15-character line across a 30256 label; longer lines (a model
        # name) shrink the whole label in proportion.
        longest = max((len(l) for l in text.split('\n')), default=1)
        return max(40, min(145, int(145 * 15 / max(longest, 1))))

    def _dymo_idle(self, timeout_s=60):
        """True once the label server reports no jobs in the Windows queue."""
        t0 = time.time()
        while time.time() - t0 < timeout_s:
            try:
                h = requests.get(self._dymo_server() + '/api/health', timeout=5).json()
                if h.get('ok') and int(h.get('jobs') or 0) == 0:
                    return True
            except Exception:
                return False
            time.sleep(1)
        return False

    def _dymo_print_one(self, text):
        body = {'text': text, 'auto': False, 'pt': self._dymo_label_pt(text), 'family': 'Arial',
                'bold': True, 'line_spacing': 1.0, 'copies': 1}
        r = requests.post(self._dymo_server() + '/api/print', json=body, timeout=30)
        j = r.json() if r.content else {}
        if not j.get('ok'):
            raise RuntimeError(j.get('error') or f"HTTP {r.status_code}")

    def _dymo_auto_var_get(self):
        """v5.3.5 — the one 'auto-print a label per camera' switch, shared by the
        Operations step and both Tools menus. A plain bool mirrors it for the
        run threads (Tk variables are not safe to read off the main thread)."""
        v = getattr(self, '_dymo_auto_var', None)
        if v is None:
            on = (self.settings.get('general', 'dymo_auto_print') or '').strip().lower() == 'true'
            v = self._dymo_auto_var = tk.BooleanVar(master=self.root, value=on)
            self._dymo_auto_flag = on
            def _changed(*_):
                try:
                    self._dymo_auto_flag = bool(v.get())
                    self.settings.set('general', 'dymo_auto_print', 'true' if self._dymo_auto_flag else 'false')
                    self.log("DYMO auto-print " + ("ON — a label prints as each camera finishes"
                                                    if self._dymo_auto_flag else "OFF"))
                except Exception:
                    pass
            v.trace_add('write', _changed)
        return v

    def _dymo_auto_enqueue(self, cam, ip, model):
        if not getattr(self, '_dymo_auto_flag', False):
            return
        text = self._dymo_label_text({'number': cam.get('number'), 'ip': ip or cam.get('ip'),
                                      'model': model or cam.get('model')}, 0)
        import queue as _queue
        if getattr(self, '_dymo_q', None) is None:
            self._dymo_q = _queue.Queue()
            threading.Thread(target=self._dymo_auto_worker, daemon=True).start()
        self._dymo_q.put(text)

    def _dymo_auto_worker(self):
        """Prints queued auto labels one at a time. The first one of a run waits
        for the operator's OK; a No turns auto-print off."""
        while True:
            text = self._dymo_q.get()
            if not getattr(self, '_dymo_auto_flag', False):
                continue
            flat = text.replace('\n', ' / ')
            try:
                if not self._dymo_idle():
                    self.log(f"DYMO auto-print: printer busy or unreachable — skipped {flat}")
                    continue
                self._dymo_print_one(text)
                self.log(f"DYMO label printed: {flat}")
            except Exception as e:
                self.log(f"DYMO auto-print failed for {flat}: {e}")
                continue
            if not getattr(self, '_dymo_run_confirmed', False):
                ans, ev = [None], threading.Event()
                def ask():
                    ans[0] = messagebox.askyesno(
                        "DYMO labels",
                        f"First label of this run printed ({flat}).\n\n"
                        "Did it come out right? Keep printing a label as each camera finishes?")
                    ev.set()
                self.root.after(0, ask)
                ev.wait()
                if ans[0]:
                    self._dymo_run_confirmed = True
                else:
                    self.root.after(0, lambda: self._dymo_auto_var_get().set(False))
                    self._dymo_auto_flag = False

    def print_dymo_labels_from_menu(self):
        """Tools menu entry: print labels for the rows selected in the Camera List."""
        try:
            self.notebook.select(self.cameras_tab)
        except Exception:
            pass
        if not self.camera_tree.selection():
            messagebox.showinfo("DYMO labels",
                "Select the cameras in the Camera List first (click, Ctrl-click or Shift-click), "
                "then choose this again. You can also right-click the selected rows → Print DYMO label.")
            return
        self.print_dymo_labels_selected()

    def print_dymo_labels_selected(self):
        """Print one DYMO label per selected Camera List row: '#N / IP / model'.
        A batch starts with ONE label; the rest go only after the operator says
        it came out right, one at a time, each after the printer queue is empty
        (a burst after a killed queue fed blank labels, 2026-09-28)."""
        sel = list(self.camera_tree.selection())
        if not sel:
            return
        cameras = self.camera_data.get_all()
        rows = []
        for iid in sorted(sel, key=lambda x: int(x) if str(x).isdigit() else 0):
            try:
                i = int(iid)
                rows.append((cameras[i], self._dymo_label_text(cameras[i], i)))
            except Exception:
                continue
        if not rows:
            return
        server = self._dymo_server()
        try:
            h = requests.get(server + '/api/health', timeout=5).json()
            if not h.get('ok'):
                raise RuntimeError(h.get('error') or 'printer not ready')
        except Exception as e:
            messagebox.showerror("DYMO label printer",
                f"Can't reach the label printer at {server}.\n\n{e}\n\n"
                "It runs on Boss (Dymo Label Server). On another PC, set dymo_server "
                "in settings.ini to that server's address.")
            return

        def worker():
            done, failed = 0, []
            for k, (cam, text) in enumerate(rows):
                if self.cancel_flag and k:
                    break
                if not self._dymo_idle():
                    failed.append(text.split('\n')[0] + ' (printer busy)')
                    break
                try:
                    self._dymo_print_one(text)
                    done += 1
                    self.log(f"DYMO label printed: {text.replace(chr(10), ' / ')}")
                except Exception as e:
                    failed.append(f"{text.split(chr(10))[0]} ({e})")
                if k == 0 and len(rows) > 1:
                    ans = [None]
                    ev = threading.Event()
                    def ask():
                        ans[0] = messagebox.askyesno(
                            "DYMO labels",
                            f"First label printed ({rows[0][1].replace(chr(10), ' / ')}).\n\n"
                            f"Did it come out right? Print the other {len(rows) - 1}?")
                        ev.set()
                    self.root.after(0, ask)
                    ev.wait()
                    if not ans[0]:
                        break
                time.sleep(1)
            self._dymo_idle()
            msg = f"{done} DYMO label(s) printed." + (
                "\n\nNot printed:\n" + "\n".join(failed) if failed else "")
            self.root.after(0, lambda: (messagebox.showwarning if failed else messagebox.showinfo)(
                "DYMO labels", msg))

        threading.Thread(target=worker, daemon=True).start()

    @staticmethod
    def _cam_tag(cam):
        """v5.3.6 — how the UI and log name a camera: '#15 C1.02.092'."""
        num = str((cam or {}).get('number') or '').strip()
        name = (cam or {}).get('name', '?')
        return f"#{num} {name}" if num else name

    def _banner_cam_line(self, cam, list_model=''):
        """v5.3.3 — '#6 COF.01.077 - Bosch FLEXIDOME ...' for the PLUG IN banner.
        Model = the list's model, else the last model programmed this run (one
        brand per run), else left out."""
        num = str((cam or {}).get('number') or '').strip()
        name = (cam or {}).get('name', '?')
        model = (list_model or '').strip()
        if _placeholder_model(model):
            model = ''
        model = model or (getattr(self, '_wiz_last_model', '') or '').strip()
        line = (f"#{num} " if num else '') + name
        return line + (f" - {model}" if model else '')

    def _selected_cameras(self):
        """Camera dicts for the selected Camera List rows (row iid = list index)."""
        cameras = self.camera_data.get_all()
        out = []
        for iid in self.camera_tree.selection():
            try:
                out.append(cameras[int(iid)])
            except (ValueError, IndexError):
                continue
        return out

    def mark_done_selected(self):
        """v5.3.2 — mark selected rows Done by hand: a camera programmed some
        other way (by hand, or a run that was cancelled after it finished) no
        longer has to be deleted from the list to keep the wizard off it."""
        cams = [c for c in self._selected_cameras() if not c.get('processed')]
        if not cams:
            messagebox.showinfo("Nothing to Mark", "Selected rows are already Done.")
            return
        for cam in cams:
            cam['processed'] = True
            cam['status'] = 'done'
            cam.pop('fail_reason', None)
        self.camera_data.save()
        self.refresh_camera_list()
        self.log(f"Marked {len(cams)} camera(s) Done by hand: " + ', '.join(c.get('name', '?') for c in cams))

    def _on_camera_right_click(self, event):
        """Context menu on Camera List rows: Edit, Reset Status, Factory Default, Delete."""
        iid = self.camera_tree.identify_row(event.y)
        if iid and iid not in self.camera_tree.selection():
            # Right-clicked an unselected row → make it the selection
            self.camera_tree.selection_set(iid)
        sel = self.camera_tree.selection()

        menu = tk.Menu(self.root, tearoff=0)
        if sel:
            single = len(sel) == 1
            menu.add_command(label="Edit..." if single else f"Edit selected ({len(sel)})...",
                             command=self.edit_camera,
                             state='normal' if single else 'disabled')
            menu.add_command(label="Mark done" if single else f"Mark done ({len(sel)})",
                             command=self.mark_done_selected)
            menu.add_command(label="Mark not done" if single else f"Mark not done ({len(sel)})",
                             command=self.reset_status_selected)
            menu.add_separator()
            menu.add_command(label="Print DYMO label" if single else f"Print DYMO labels ({len(sel)})...",
                             command=self.print_dymo_labels_selected)
            menu.add_separator()
            menu.add_command(label="Factory default this camera...",
                             command=self.factory_default_camera,
                             state='normal' if single else 'disabled')
            menu.add_separator()
            menu.add_command(label=f"Delete ({len(sel)})",
                             command=self.delete_camera)
        else:
            menu.add_command(label="Add Camera...", command=self.add_camera)
            menu.add_separator()
            menu.add_command(label="Reset all statuses", command=self.reset_status)
            menu.add_command(label="Clear Done", command=self.clear_processed)

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
    
    def clear_processed(self):
        """Delete cameras marked as Done from the list"""
        cameras = self.camera_data.get_all()
        done = [cam for cam in cameras if cam.get('processed')]
        if not done:
            messagebox.showinfo("Nothing to Clear", 
                "No cameras are marked as done.")
            return
        if messagebox.askyesno("Confirm", 
            f"Remove {len(done)} completed camera(s) from the list?\n\n"
            "This deletes them — use 'Reset Status' if you\n"
            "just want to reprogram them."):
            self.camera_data.cameras = [cam for cam in cameras if not cam.get('processed')]
            self.camera_data.save()
            self.refresh_camera_list()
            self.log(f"Removed {len(done)} completed camera(s) from list")
    
    def factory_default_camera(self):
        """Factory default a SINGLE selected camera — requires typing YES"""
        selected = self.camera_tree.selection()
        
        if not selected:
            messagebox.showinfo("No Selection", "Select ONE camera to factory default.")
            return
        
        if len(selected) > 1:
            messagebox.showwarning("One Camera Only", 
                "Factory default operates on ONE camera at a time.\n\n"
                "Please select exactly one camera.")
            return
        
        idx = int(selected[0])
        cam = self.camera_data.cameras[idx]
        cam_name = cam.get('name', cam.get('ip', '?'))
        cam_ip = cam.get('ip', '')
        
        if not cam_ip:
            messagebox.showwarning("No IP", "This camera has no IP address.")
            return
        
        # Scary confirmation dialog — must type YES
        confirm = simpledialog.askstring("⚠️ FACTORY DEFAULT ⚠️",
            f"You are about to FACTORY DEFAULT:\n\n"
            f"  Camera: {cam_name}\n"
            f"  IP: {cam_ip}\n\n"
            f"This will ERASE ALL SETTINGS on the camera.\n"
            f"The camera will reboot to factory defaults.\n"
            f"This cannot be undone.\n\n"
            f"Type YES to confirm:",
            parent=self.root)
        
        if not confirm or confirm.strip().upper() != 'YES':
            self.log(f"Factory default cancelled for {cam_name}")
            return
        
        # Get password
        password = self.get_password("Factory Default", 
            f"Enter current password for {cam_name}:")
        if not password:
            return
        
        self.notebook.select(self.log_tab)
        self.log(f"\n⚠️ FACTORY DEFAULTING: {cam_name} ({cam_ip})")
        
        def run():
            success = False

            self.log(f"  Sending {self.protocol.BRAND_NAME} factory reset...")
            try:
                if self.protocol.factory_reset(cam_ip, password):
                    success = True
                    self.log(f"  ✓ Factory reset command accepted")
            except requests.exceptions.Timeout:
                success = True
                self.log("  ✓ Camera stopped responding (likely rebooting)")
            except Exception as e:
                self.log(f"  Factory reset failed: {e}")

            if success:
                self.log(f"\n  Camera is rebooting to factory defaults.")
                self.log(f"  This takes 2-5 minutes. Camera will come back at factory IP.")
                
                # Ask to remove from Camera List (on main thread)
                cam_mac = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                def ask_remove():
                    if messagebox.askyesno("Remove from Camera List?",
                        f"Camera '{cam_name}' has been factory defaulted.\n"
                        f"Its old programming is now invalid.\n\n"
                        f"Remove it from the Camera List?\n\n"
                        f"(It will reappear in Discovered once it reboots)"):
                        # Remove ALL entries with this MAC (cleans up duplicates)
                        if cam_mac:
                            before = len(self.camera_data.cameras)
                            self.camera_data.cameras = [
                                c for c in self.camera_data.cameras
                                if c.get('mac', '').upper().replace(':', '').replace('-', '').strip() != cam_mac
                            ]
                            removed = before - len(self.camera_data.cameras)
                        else:
                            # No MAC — just remove by index
                            try:
                                self.camera_data.cameras.pop(idx)
                                removed = 1
                            except IndexError:
                                removed = 0
                        self.camera_data.save()
                        self.refresh_camera_list()
                        self.log(f"  Removed {removed} entry/entries for {cam_name} from Camera List")
                self.root.after(0, ask_remove)
                # Camera takes 45-60s to reboot after factory default — stagger rescans
                self.log("  Waiting for camera to reboot... (rescanning at 30s, 60s, 90s)")
                self.root.after(30000, lambda: self.background_scan(force=True, quiet=True))
                self.root.after(60000, lambda: self.background_scan(force=True, quiet=True))
                self.root.after(90000, lambda: self.background_scan(force=True, quiet=True))
            else:
                self.log(f"\n  ✗ Factory default FAILED — could not reach camera or wrong password.")
        
        threading.Thread(target=run, daemon=True).start()
    
    def smart_import(self):
        """Smart import with column detection"""
        dialog = SmartImportDialog(self.root)
        if dialog.result:
            added = updated = 0
            for cam in dialog.result:
                result = self.camera_data.upsert(cam)
                if result == 'added':
                    added += 1
                else:
                    updated += 1
            self.camera_data.save()
            self.camera_data.dedup_camera_list()
            self.camera_data.save()
            self.refresh_camera_list()
            msg = []
            if added:
                msg.append(f"{added} added")
            if updated:
                msg.append(f"{updated} updated")
            summary = ', '.join(msg)
            self.log(f"Imported cameras: {summary}")
            messagebox.showinfo("Import Complete", f"Imported cameras: {summary}")
    
    def get_local_network_info(self):
        """Get local IP address, subnet mask, and suggest appropriate scan range.
        Works on any Windows PC — isolated networks, any locale, any adapter name.
        Uses factory_ip to pick the correct adapter on multi-adapter systems."""
        import subprocess

        local_ip = None
        subnet_mask = None
        suggested_range = "192.168.1.1-254"
        self._detected_iface_index = None  # numeric interface index for netsh
        self._detected_local_ip = None

        # Get factory IP for subnet matching. v5.2.1 — the ACTIVE brand's
        # (settings 'factory_ip' is the Axis one; a Bosch job scored NICs
        # against 192.168.0.90 instead of 192.168.0.1).
        factory_ip = getattr(getattr(self, 'protocol', None), 'FACTORY_IP', '') or ''
        if not factory_ip:
            try:
                factory_ip = self.settings.get('general', 'factory_ip') if hasattr(self, 'settings') else '192.168.0.90'
            except:
                factory_ip = '192.168.0.90'

        # --- Step 1: Get ALL IPv4 addresses via PowerShell (locale-independent) ---
        # Returns IP + PrefixLength + InterfaceIndex in one query.
        # We score candidates to pick the right adapter — not VPN/tunnel.
        # v5.2.1 — also AddressState + alias: a static IP on an UNPLUGGED
        # port stays listed (as Tentative) and used to win on subnet match,
        # so Auto-detect ran the whole wizard on a dead USB adapter
        # (2026-09-28, Dell dongle at 192.168.0.88/16 with no cable).
        try:
            cmd = ("Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | "
                   "Select-Object IPAddress,PrefixLength,InterfaceIndex,InterfaceAlias,"
                   "@{n='State';e={[string]$_.AddressState}} | "
                   "ConvertTo-Json -Compress")
            result = subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0 and result.stdout.strip():
                entries = json.loads(result.stdout)
                if isinstance(entries, dict):
                    entries = [entries]

                candidates = []
                for e in entries:
                    ip = e.get('IPAddress', '')
                    prefix = int(e.get('PrefixLength', 24))
                    idx = e.get('InterfaceIndex')

                    # Skip unsuitable addresses
                    if not ip or ip.startswith('127.') or ip.startswith('169.254.') or ip == '0.0.0.0':
                        continue
                    # v5.2.1 — no link (Tentative) / conflict (Duplicate) = unusable
                    if (e.get('State') or 'Preferred') != 'Preferred':
                        continue

                    # Compute subnet mask from prefix length
                    mask_int = (0xFFFFFFFF << (32 - prefix)) & 0xFFFFFFFF
                    mask = '.'.join(str((mask_int >> (8 * i)) & 0xFF) for i in [3, 2, 1, 0])

                    score = 0
                    ip_parts = [int(x) for x in ip.split('.')]

                    # Best: same subnet as factory_ip (this is the camera's adapter)
                    if factory_ip:
                        try:
                            fip_parts = [int(x) for x in factory_ip.split('.')]
                            mask_parts = [int(x) for x in mask.split('.')]
                            if all((a & m) == (b & m) for a, b, m in zip(ip_parts, fip_parts, mask_parts)):
                                score += 100
                        except:
                            pass

                    # Penalize CGNAT / Tailscale (100.64.0.0/10)
                    if ip_parts[0] == 100 and 64 <= ip_parts[1] <= 127:
                        score -= 50
                    # v5.2.1 — virtual switches (WSL/Hyper-V/VM/VPN) tie a real
                    # NIC on the "private IP" bonus; cameras are never there.
                    if re.search(r'vEthernet|WSL|Hyper-V|VirtualBox|VMware|Tailscale|ZeroTier|Loopback|TAP-',
                                 e.get('InterfaceAlias') or '', re.I):
                        score -= 40

                    # Prefer private IPs
                    if ip_parts[0] == 192 and ip_parts[1] == 168:
                        score += 10
                    elif ip_parts[0] == 10:
                        score += 10
                    elif ip_parts[0] == 172 and 16 <= ip_parts[1] <= 31:
                        score += 10

                    candidates.append({'ip': ip, 'mask': mask, 'index': idx, 'score': score})

                if candidates:
                    candidates.sort(key=lambda c: c['score'], reverse=True)
                    best = candidates[0]
                    local_ip = best['ip']
                    subnet_mask = best['mask']
                    self._detected_iface_index = best['index']
        except:
            pass

        # --- Fallback methods if PowerShell failed ---

        if not local_ip:
            # Method A: socket trick (fast, needs internet route)
            try:
                s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
                s.settimeout(1)
                s.connect(("8.8.8.8", 80))
                candidate = s.getsockname()[0]
                s.close()
                # Reject CGNAT/Tailscale
                parts = [int(x) for x in candidate.split('.')]
                if not (parts[0] == 100 and 64 <= parts[1] <= 127):
                    local_ip = candidate
            except:
                pass

        if not local_ip:
            # Method B: hostname resolution (works on isolated networks)
            try:
                for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
                    ip = info[4][0]
                    if ip.startswith('127.') or ip.startswith('169.254.'):
                        continue
                    parts = [int(x) for x in ip.split('.')]
                    if parts[0] == 100 and 64 <= parts[1] <= 127:
                        continue
                    local_ip = ip
                    break
            except:
                pass

        if not local_ip:
            # Method C: regex-parse ipconfig output (locale-independent)
            local_ip, subnet_mask = self._parse_ipconfig_for_ip()

        # --- Step 2: Get subnet mask + interface index if not from PowerShell ---

        if local_ip and not subnet_mask:
            ps = self._query_interface_powershell(local_ip)
            if ps:
                subnet_mask = ps.get('mask')
                if self._detected_iface_index is None:
                    self._detected_iface_index = ps.get('index')

        if local_ip and not subnet_mask:
            _, subnet_mask = self._parse_ipconfig_for_ip(target_ip=local_ip)

        if not subnet_mask:
            subnet_mask = '255.255.255.0'

        if local_ip and self._detected_iface_index is None:
            self._detected_iface_index = self._find_interface_index(local_ip)

        # Cache local IP for route/mDNS methods
        if local_ip:
            self._detected_local_ip = local_ip

        # Calculate scan range
        if local_ip:
            parts = local_ip.split('.')
            suggested_range = f"{parts[0]}.{parts[1]}.{parts[2]}.1-254"

        return local_ip, subnet_mask, suggested_range

    def _parse_ipconfig_for_ip(self, target_ip=None):
        """Parse ipconfig output using regex only — works on any Windows locale.
        If target_ip given, finds its subnet mask.
        If target_ip is None, returns the first usable (IP, mask) pair."""
        import subprocess
        try:
            result = subprocess.run(['ipconfig'], capture_output=True, text=True,
                                   creationflags=subprocess.CREATE_NO_WINDOW)
            ip_re = re.compile(r'(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})')
            prev_ip = None
            for line in result.stdout.split('\n'):
                m = ipre.search(line)
                if not m:
                    # blank line or header — reset pair tracking
                    if not line.strip() or (line and not line[0].isspace()):
                        prev_ip = None
                    continue
                val = m.group(1)
                if val.startswith('255.'):
                    # This is a subnet mask — prev_ip is the matching address
                    if target_ip and prev_ip == target_ip:
                        return prev_ip, val
                    if not target_ip and prev_ip and not prev_ip.startswith('127.') and not prev_ip.startswith('169.254.'):
                        return prev_ip, val
                    prev_ip = None
                else:
                    prev_ip = val
        except:
            pass
        return None, None

    def _query_interface_powershell(self, target_ip):
        """Use PowerShell Get-NetIPAddress to get subnet mask + interface index.
        Returns dict with 'mask' and 'index', or None. Locale-independent (JSON)."""
        import subprocess
        try:
            cmd = (f"Get-NetIPAddress -IPAddress '{target_ip}' -ErrorAction SilentlyContinue | "
                   f"Select-Object InterfaceIndex,PrefixLength | ConvertTo-Json -Compress")
            result = subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0 and result.stdout.strip():
                data = json.loads(result.stdout)
                if isinstance(data, list):
                    data = data[0]
                prefix = int(data.get('PrefixLength', 24))
                mask_int = (0xFFFFFFFF << (32 - prefix)) & 0xFFFFFFFF
                mask = '.'.join(str((mask_int >> (8 * i)) & 0xFF) for i in [3, 2, 1, 0])
                return {'mask': mask, 'index': data.get('InterfaceIndex')}
        except:
            pass
        return None

    def _find_interface_index(self, target_ip):
        """Find the Windows interface index for a given IP address.
        Parses 'route print -4' which is locale-independent (uses numbers/IPs)."""
        import subprocess
        try:
            result = subprocess.run(
                ['route', 'print', '-4'],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            output = result.stdout

            # Build idx→name map from Interface List section
            # Lines like: " 12...b8 a4 4f xx xx xx ......Intel(R) Ethernet"
            iface_indices = []
            in_iface_list = False
            for line in output.split('\n'):
                if '===' in line:
                    if in_iface_list:
                        in_iface_list = False
                    continue
                if 'Interface List' in line or line.strip().startswith('Interface'):
                    in_iface_list = True
                    continue
                if in_iface_list:
                    m = re.match(r'\s*(\d+)\.\.\.', line)
                    if m:
                        idx = int(m.group(1))
                        if idx != 1:  # Skip loopback (always index 1)
                            iface_indices.append(idx)

            # Try to match target_ip in routing table to find its interface
            # Route table has columns: Destination, Netmask, Gateway, Interface, Metric
            # A route with our IP as "Interface" tells us which adapter it's on
            for line in output.split('\n'):
                if target_ip not in line:
                    continue
                parts = line.split()
                # Find our target_ip as the Interface column (usually 4th)
                for i, p in enumerate(parts):
                    if p == target_ip and i >= 3:
                        # This is likely the Interface column
                        # We know this route belongs to our interface
                        # Return the first non-loopback index (most common case)
                        if iface_indices:
                            return iface_indices[0]

            # No route match — just return first non-loopback interface
            if iface_indices:
                return iface_indices[0]
        except:
            pass
        return None
    
    def background_scan(self, force=False, quiet=False):
        """Scan network for cameras. Runs on startup, periodically, and after operations."""
        if self.startup_scan_complete and not force and not quiet:
            return
        
        # Prevent overlapping scans
        if getattr(self, '_scan_running', False):
            return
        self._scan_running = True
        
        self.startup_scan_complete = True

        if not quiet:
            self.log("Scanning network for cameras...")

        def _scan_thread():
            self._run_scan(force, quiet)
        threading.Thread(target=_scan_thread, daemon=True).start()

    def _run_scan(self, force=False, quiet=False):
        """Scan logic — runs in a background thread to avoid blocking GUI."""
        from concurrent.futures import ThreadPoolExecutor, as_completed

        # =====================================================================
        # PHASE 1: DHCP + mDNS Discovery (finds link-local cameras)
        # =====================================================================
        discovered_cameras = {}  # key=MAC_no_colons → camera dict

        # Everything in Phase 1 is brand-filtered. Before v5.2 it wasn't: a
        # Bosch job ran the Axis DHCP snoop and the Axis-only mDNS query, so
        # the Discovered tab filled with Axis cameras and a Bosch could never
        # appear in it at all.
        brand = self.protocol.BRAND_KEY

        # 1a. DHCP snooping — fastest method: cameras broadcast DHCP DISCOVER
        #     with hostname, model, MAC. Works on any subnet (Layer 2 broadcast).
        #     The snoop is vendor-neutral; results carry a 'brand' tag we honor.
        if not quiet:
            self.log("  Phase 1a: DHCP snooping (listening for camera broadcasts)...")
        try:
            dhcp_results = AxisDHCPDiscovery.discover(timeout=4)
            skipped = 0
            for cam in dhcp_results:
                if cam.get('brand') and cam['brand'] != brand:
                    skipped += 1
                    continue
                key = cam.get('mac', '').upper().replace(':', '')
                if key:
                    discovered_cameras[key] = cam
                    if not quiet:
                        self.log(f"    [DHCP] {cam.get('model', '?')} | MAC: {cam.get('mac', '')} | {cam.get('hostname', '')}")
            if skipped and not quiet:
                self.log(f"    ({skipped} other-brand camera(s) ignored — this is a "
                         f"{self.protocol.BRAND_NAME} session)")
        except Exception as e:
            if not quiet:
                self.log(f"    DHCP snooping failed: {e}")

        # 1b. mDNS — finds cameras with IPs (including 169.254.x.x link-local).
        #     Axis-only by construction: the service types it queries are
        #     _axis-video/_vapix-*, which no other vendor answers. Running it
        #     in Bosch or Hanwha mode can only ever return the wrong brand.
        if brand == 'axis':
            if not quiet:
                self.log("  Phase 1b: mDNS discovery...")
            try:
                mdns_results = AxisMDNSDiscovery.discover(timeout=3)
                for cam in mdns_results:
                    key = cam.get('mac', '').upper().replace(':', '') or cam.get('ip', '')
                    if key:
                        cam.setdefault('brand', 'axis')
                        if key in discovered_cameras:
                            # Merge mDNS data into DHCP result (mDNS has IP)
                            existing = discovered_cameras[key]
                            for field in ['ip', 'ipv6', 'model', 'hostname']:
                                if cam.get(field) and not existing.get(field):
                                    existing[field] = cam[field]
                        else:
                            discovered_cameras[key] = cam
                        if not quiet:
                            self.log(f"    [mDNS] {cam.get('model', '?')} @ {cam.get('ip', '?')} (SN: {cam.get('serial', '')})")
                if not quiet and not mdns_results:
                    self.log("    No cameras found via mDNS")
            except Exception as e:
                if not quiet:
                    self.log(f"    mDNS failed: {e}")
        elif not quiet:
            self.log(f"  Phase 1b: mDNS skipped — {self.protocol.BRAND_NAME} cameras don't "
                     f"answer the Axis mDNS services. Using the direct scan instead.")

        if not quiet and not discovered_cameras:
            self.log("    No cameras found in Phase 1")

        # If we found link-local cameras, try targeted mDNS to resolve IPs
        # NOTE: do NOT add link-local route here — that modifies network adapters
        # and should only happen during programming when the user explicitly chooses
        has_linklocal = any(c.get('ip', '').startswith('169.254.') for c in discovered_cameras.values())
        has_dhcp_only = any(not c.get('ip') for c in discovered_cameras.values())
        if has_linklocal or has_dhcp_only:
            # Phase 1c: Targeted mDNS on correct interface for DHCP-only cameras
            # This resolves IPs that regular mDNS missed (multi-adapter issue)
            if has_dhcp_only and getattr(self, '_linklocal_route_active', False):
                if not quiet:
                    self.log("  Phase 1c: Resolving IPs via targeted mDNS...")
                try:
                    resolved_cams = self._resolve_linklocal_cameras(timeout=4)
                    for cam in resolved_cams:
                        key = cam.get('mac', '').upper().replace(':', '') or cam.get('ip', '')
                        if key and key in discovered_cameras:
                            # Fill in the IP from targeted mDNS
                            existing = discovered_cameras[key]
                            for field in ['ip', 'ipv6', 'model', 'hostname']:
                                if cam.get(field) and not existing.get(field):
                                    existing[field] = cam[field]
                            if not quiet:
                                self.log(f"    [targeted mDNS] {existing.get('model', '?')} @ {existing.get('ip', '?')}")
                        elif key:
                            discovered_cameras[key] = cam
                            if not quiet:
                                self.log(f"    [targeted mDNS] {cam.get('model', '?')} @ {cam.get('ip', '?')}")
                except Exception as e:
                    if not quiet:
                        self.log(f"    Targeted mDNS failed: {e}")

        # Get network info from THIS PC
        local_ip, subnet_mask, _ = self.get_local_network_info()
        if not local_ip:
            if not quiet:
                self.log("Could not detect network")
            # Even if no local network, mDNS may have found cameras
            if discovered_cameras:
                found = list(discovered_cameras.values())
                self.root.after(0, lambda: self._on_scan_complete(found, quiet))
            else:
                self._scan_running = False
                self.root.after(0, self._reset_rescan_btn)
            return

        parts = local_ip.split('.')

        if not quiet:
            self.log(f"  Phase 2: HTTP scan | Your IP: {local_ip} | Subnet: {subnet_mask}")
        
        # Build scan ranges based on subnet
        ips = []
        if subnet_mask == '255.255.0.0':
            # /16 network: scan local /24 + .0.x (factory defaults) + common factory subnets
            for i in range(1, 255):
                ips.append(f"{parts[0]}.{parts[1]}.{parts[2]}.{i}")  # local /24
                ips.append(f"{parts[0]}.{parts[1]}.0.{i}")           # x.x.0.x subnet
            # Also scan 192.168.0.x and 192.168.1.x (common factory defaults)
            if parts[0] != '192' or parts[1] != '168':
                for i in range(1, 255):
                    ips.append(f"192.168.0.{i}")
                    ips.append(f"192.168.1.{i}")
            ips = list(set(ips))
        else:
            ips = [f"{parts[0]}.{parts[1]}.{parts[2]}.{i}" for i in range(1, 255)]

        # Always probe the selected brand's factory address, whatever subnet
        # we're on. The UI advertises "Factory IP: x.x.x.x" but before v5.2 that
        # address was only ever scanned when the laptop happened to sit on a
        # /16 or on 192.168.0.x — so a factory Bosch at 192.168.0.1 was
        # invisible on a normal /24 jobsite network.
        factory_ip = getattr(self.protocol, 'FACTORY_IP', '')
        if factory_ip and factory_ip not in ips:
            ips.append(factory_ip)

        # Add any IPs discovered via mDNS (including link-local 169.254.x.x)
        # so we can try to get network config from them
        for key, cam in discovered_cameras.items():
            mdns_ip = cam.get('ip', '')
            if mdns_ip and mdns_ip not in ips:
                ips.append(mdns_ip)
        
        # Collect passwords to try for network config
        passwords_to_try = self.password_data.get_all()[:]
        user_count = len(passwords_to_try)
        for p in ['pass', 'admin', 'root', 'Admin123', 'password', 'service']:
            if p not in passwords_to_try:
                passwords_to_try.append(p)
        default_count = len(passwords_to_try) - user_count
        
        if not quiet:
            if user_count:
                self.log(f"Scanning {len(ips)} IPs ({user_count} saved + {default_count} default passwords)")
            else:
                self.log(f"Scanning {len(ips)} IPs ({default_count} default passwords)")
        
        found = []
        
        def parse_network_params(text, cam):
            """Parse param.cgi Network output into cam dict"""
            for line in text.split('\n'):
                line = line.strip()
                if '=' not in line:
                    continue
                key, val = line.split('=', 1)
                val = val.strip()
                if 'SubnetMask' in key and val:
                    cam['subnet'] = val
                elif 'DefaultRouter' in key and val:
                    cam['gateway'] = val
                elif 'BootProto' in key and val:
                    cam['dhcp'] = 'Yes' if val.lower() == 'dhcp' else 'No'
        
        def check_camera(ip):
            """Detect camera of the selected brand and get its network config"""
            # Step 1: Protocol-based detection (no auth)
            cam = self.protocol.get_discovery_info(ip, timeout=2)

            # Step 1b: If auth required, try known passwords for more details
            if cam and cam.get('model') == '(Auth Required)' and passwords_to_try:
                username = self.protocol.DEFAULT_USER
                max_attempts = 2 if self.protocol.BRAND_KEY == 'hanwha' else 8
                for pwd in passwords_to_try[:max_attempts]:
                    try:
                        if self.protocol.test_password(ip, username, pwd):
                            model = self.protocol.get_model_noauth(ip)
                            if model:
                                cam['model'] = model
                            serial = self.protocol.get_serial(ip, pwd)
                            if serial and serial != 'UNKNOWN':
                                cam['serial'] = serial
                            cam['_auth_pwd'] = pwd
                            break
                    except LockoutError:
                        break
                    except:
                        continue

            if not cam:
                return None

            # Step 2: Axis-specific network config via param.cgi
            if self.protocol.BRAND_KEY == 'axis':
                try:
                    r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                        params={"action": "list", "group": "Network"},
                        timeout=1.5)
                    if r.status_code == 200:
                        if 'SubnetMask' in r.text:
                            parse_network_params(r.text, cam)
                        for line in r.text.split('\n'):
                            if 'root.Network.HostName=' in line:
                                hostname = line.split('=', 1)[1].strip()
                                if hostname:
                                    cam['hostname'] = hostname
                                    cam['original_hostname'] = hostname
                                break
                except:
                    pass

                if not cam.get('subnet') or not cam.get('hostname'):
                    pwds_to_check = []
                    if cam.get('_auth_pwd'):
                        pwds_to_check.append(cam['_auth_pwd'])
                    for p in passwords_to_try[:8]:
                        if p not in pwds_to_check:
                            pwds_to_check.append(p)

                    for pwd in pwds_to_check:
                        try:
                            r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                                params={"action": "list", "group": "Network"},
                                auth=HTTPDigestAuth("root", pwd), timeout=1.5)
                            if r.status_code == 200:
                                if 'SubnetMask' in r.text and not cam.get('subnet'):
                                    parse_network_params(r.text, cam)
                                if not cam.get('hostname'):
                                    for line in r.text.split('\n'):
                                        if 'root.Network.HostName=' in line:
                                            hostname = line.split('=', 1)[1].strip()
                                            if hostname:
                                                cam['hostname'] = hostname
                                            break
                                break
                            elif r.status_code == 401:
                                continue
                        except:
                            break

            # Clean up internal tracking field
            if '_auth_pwd' in cam:
                del cam['_auth_pwd']

            # Set camera name from hostname
            cam['name'] = cam.get('hostname', cam['ip'])

            # MAC from serial
            if cam.get('serial') and len(cam['serial']) == 12 and not cam.get('mac'):
                cam['mac'] = ':'.join(cam['serial'][i:i+2] for i in range(0, 12, 2))

            return cam
        
        def do_scan():
            with ThreadPoolExecutor(max_workers=100) as executor:
                futures = {executor.submit(check_camera, ip): ip for ip in ips}
                for future in as_completed(futures):
                    try:
                        result = future.result()
                        if result:
                            found.append(result)
                    except:
                        pass
            
            # Merge mDNS results with HTTP scan results
            # mDNS provides model/serial/MAC, HTTP provides gateway/subnet/hostname
            merged = {}
            
            # First, add all mDNS cameras (these might be link-local)
            for key, cam in discovered_cameras.items():
                merged[key] = cam.copy()
            
            # Then merge/add HTTP scan results
            for cam in found:
                cam_mac = cam.get('mac', '').upper().replace(':', '').replace('-', '')
                cam_serial = cam.get('serial', '').upper()
                cam_ip = cam.get('ip', '')
                
                # Find matching mDNS entry
                match_key = None
                for key, mcam in discovered_cameras.items():
                    mcam_mac = mcam.get('mac', '').upper().replace(':', '').replace('-', '')
                    mcam_serial = mcam.get('serial', '').upper()
                    mcam_ip = mcam.get('ip', '')
                    
                    if (cam_mac and mcam_mac and cam_mac == mcam_mac) or \
                       (cam_serial and mcam_serial and cam_serial == mcam_serial) or \
                       (cam_ip and mcam_ip and cam_ip == mcam_ip):
                        match_key = key
                        break
                
                if match_key:
                    # Merge: HTTP provides network config, mDNS provides model/serial
                    existing = merged[match_key]
                    for field in ['ip', 'gateway', 'subnet', 'dhcp', 'hostname', 'original_hostname', 'brand']:
                        if cam.get(field) and not existing.get(field):
                            existing[field] = cam[field]
                    # HTTP might have better model info if mDNS didn't get it
                    if cam.get('model') and (not existing.get('model') or existing.get('model') == '(Auth Required)'):
                        existing['model'] = cam['model']
                else:
                    # New camera only found via HTTP
                    key = cam_mac or cam_serial or cam_ip
                    if key:
                        merged[key] = cam
            
            # Deduplicate by MAC — same physical camera should appear once
            seen_macs = set()
            all_cameras = []
            for cam in merged.values():
                mac = cam.get('mac', '').upper().replace(':', '').replace('-', '')
                if mac:
                    if mac in seen_macs:
                        continue
                    seen_macs.add(mac)
                all_cameras.append(cam)
            self.root.after(0, lambda: self._on_scan_complete(all_cameras, quiet))
        
        threading.Thread(target=do_scan, daemon=True).start()
    
    def _on_scan_complete(self, cameras, quiet=False):
        """Handle scan completion - update UI with found cameras"""
        self._scan_running = False
        self._reset_rescan_btn()
        if cameras:
            if not quiet:
                self.log(f"✓ Found {len(cameras)} camera(s) on network!")
            
            # Populate discovered tab
            self.discovered_cameras = cameras
            self.refresh_discovered_list()
            
            needs_auth = []
            updated = 0
            for cam in cameras:
                gateway = cam.get('gateway', '')
                subnet = cam.get('subnet', '')
                model = cam.get('model', '')
                
                # A 401 is the only thing that actually means "needs a
                # password". A blank gateway/subnet just means the camera has
                # none set — normal on a factory unit — and treating that as an
                # auth problem sent the operator hunting for a password no one
                # was asking for.
                missing = []
                if model == '(Auth Required)':
                    missing.append("model/serial")

                incomplete = []
                if not gateway:
                    incomplete.append("gateway")
                if not subnet:
                    incomplete.append("subnet")

                # Mark link-local cameras specially
                is_linklocal = cam.get('ip', '').startswith('169.254.')
                linklocal_marker = " [LINK-LOCAL]" if is_linklocal else ""
                
                if not quiet:
                    self.log(f"  {model or '?'} @ {cam['ip']}{linklocal_marker}"
                            + (f" | {cam.get('hostname', '')}" if cam.get('hostname') else "")
                            + (f" | SN: {cam.get('serial', '')}" if cam.get('serial') else "")
                            + (f" | GW: {gateway}" if gateway else "")
                            + (f" | (needs auth for {', '.join(missing)})" if missing and not is_linklocal else "")
                            + (f" | (no {', '.join(incomplete)} set)" if incomplete and not missing and not is_linklocal else ""))
                
                # Also enrich any matching cameras already in the list
                cam_mac_norm = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                for i, existing in enumerate(self.camera_data.cameras):
                    ex_mac_norm = existing.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                    if (existing.get('ip') == cam.get('ip') or 
                        (cam.get('serial') and existing.get('serial') == cam.get('serial')) or
                        (cam_mac_norm and ex_mac_norm and cam_mac_norm == ex_mac_norm)):
                        for field in ['model', 'serial', 'mac', 'gateway', 'subnet', 'dhcp', 'hostname', 'brand']:
                            new_val = cam.get(field, '')
                            old_val = existing.get(field, '')
                            if new_val and (not old_val or old_val == '(Auth Required)'):
                                existing[field] = new_val
                        updated += 1
                        break
                
                if missing and not is_linklocal:
                    needs_auth.append(cam)
            
            if updated:
                self.camera_data.save()
                self.refresh_camera_list()
                if not quiet:
                    self.log(f"Enriched {updated} camera(s) in Camera List with scan data")
            
            if not quiet:
                self.log(f"See Discovered tab for all {len(cameras)} camera(s)")
            
            # Show or hide password bar on Discovered tab
            if needs_auth and not quiet:
                self.notebook.select(self.discovered_tab)
                self.show_discovered_password_bar(needs_auth)
                self.log(f"⚠ {len(needs_auth)} camera(s) need password — see Discovered tab")
            else:
                # Password list resolved everything (or nothing needed auth) — clear bar
                for w in self.discovered_password_bar.winfo_children():
                    w.destroy()
        else:
            if not quiet:
                self.log("No cameras found on local network")

        # Schedule next periodic scan (90 seconds)
        self._schedule_periodic_scan()
    
    def _schedule_periodic_scan(self):
        """Schedule the next quiet background rescan"""
        if hasattr(self, '_periodic_scan_id') and self._periodic_scan_id:
            self.root.after_cancel(self._periodic_scan_id)
        self._periodic_scan_id = self.root.after(90000, lambda: self.background_scan(force=True, quiet=True))
        # Start countdown
        self._rescan_seconds_left = 90
        self._tick_rescan_countdown()
    
    def _tick_rescan_countdown(self):
        """Update the rescan countdown display every second"""
        if hasattr(self, '_countdown_tick_id') and self._countdown_tick_id:
            self.root.after_cancel(self._countdown_tick_id)
            self._countdown_tick_id = None
        if self._rescan_seconds_left > 0:
            self.rescan_countdown_var.set(f"Next rescan in {self._rescan_seconds_left}s")
            self._rescan_seconds_left -= 1
            self._countdown_tick_id = self.root.after(1000, self._tick_rescan_countdown)
        else:
            self.rescan_countdown_var.set("Rescanning...")
            self._countdown_tick_id = None
    
    def rescan_after_operation(self):
        """Trigger a quiet rescan shortly after an operation completes"""
        if hasattr(self, '_post_op_scan_id') and self._post_op_scan_id:
            self.root.after_cancel(self._post_op_scan_id)
        self._post_op_scan_id = self.root.after(10000, lambda: self.background_scan(force=True, quiet=True))
    
    def show_discovered_password_bar(self, cameras_needing_auth):
        """Show a bar on the Discovered tab to enter password for network info"""

        # Clear any existing bar content
        for w in self.discovered_password_bar.winfo_children():
            w.destroy()

        # The retry below authenticates as root against axis-cgi, so the bar
        # can only ever resolve an Axis camera. Offering it in Bosch or Hanwha
        # mode asks the operator for a password that cannot possibly work.
        if self.protocol.BRAND_KEY != 'axis':
            return

        bar = tk.Frame(self.discovered_password_bar, bg='#FFF3CD', relief='solid', bd=1)
        bar.pack(fill=tk.X, pady=(0, 5))
        
        inner = tk.Frame(bar, bg='#FFF3CD')
        inner.pack(fill=tk.X, padx=10, pady=8)
        
        tk.Label(inner, text=f"⚠ {len(cameras_needing_auth)} camera(s) need authentication for full info", 
                bg='#FFF3CD', font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT)
        
        tk.Label(inner, text="  Password:", bg='#FFF3CD').pack(side=tk.LEFT, padx=(15, 0))
        
        pwd_var = tk.StringVar()
        pwd_entry = tk.Entry(inner, textvariable=pwd_var, show='•', width=20, font=('Courier', 10))
        pwd_entry.pack(side=tk.LEFT, padx=(5, 5))
        
        def try_password():
            pwd = pwd_var.get().strip()
            if not pwd:
                return
            
            try_btn.config(state='disabled', text='Checking...')
            bar.update()
            
            def do_auth():
                updated = 0
                for cam in cameras_needing_auth:
                    ip = cam.get('ip', '')
                    if not ip:
                        continue
                    try:
                        auth = HTTPDigestAuth("root", pwd)
                        got_something = False
                        
                        # Get model if missing
                        if not cam.get('model') or cam['model'] == '(Auth Required)':
                            try:
                                r = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                                    json={"apiVersion": "1.0", "method": "getAllProperties"},
                                    auth=auth, timeout=2)
                                if r.status_code == 200:
                                    data = r.json()
                                    if 'data' in data and 'propertyList' in data['data']:
                                        props = data['data']['propertyList']
                                        cam['model'] = props.get('ProdFullName', props.get('ProdShortName', ''))
                                        if not cam.get('serial'):
                                            cam['serial'] = props.get('SerialNumber', '')
                                        got_something = True
                            except:
                                pass
                        
                        # Get network info - use full Network group
                        r = requests.get(f"http://{ip}/axis-cgi/param.cgi",
                            params={"action": "list", "group": "Network"},
                            auth=auth, timeout=3)
                        if r.status_code == 200:
                            self.root.after(0, lambda t=r.text[:500], i=ip: self.log(f"  [{i}] Network params: {t}"))
                            for line in r.text.split('\n'):
                                line = line.strip()
                                if '=' not in line:
                                    continue
                                key, val = line.split('=', 1)
                                val = val.strip()
                                if 'DefaultRouter' in key and val and not cam.get('gateway'):
                                    cam['gateway'] = val
                                    got_something = True
                                elif 'SubnetMask' in key and val and not cam.get('subnet'):
                                    cam['subnet'] = val
                                    got_something = True
                                elif key.endswith('.BootProto') and val:
                                    cam['dhcp'] = 'Yes' if val.lower() == 'dhcp' else 'No'
                                elif 'root.Network.HostName' == key and val and not cam.get('hostname'):
                                    cam['hostname'] = val
                                    got_something = True
                        else:
                            self.root.after(0, lambda s=r.status_code, i=ip: self.log(f"  [{i}] param.cgi returned {s}"))
                        
                        # Derive MAC from serial
                        if cam.get('serial') and len(cam['serial']) == 12 and not cam.get('mac'):
                            cam['mac'] = ':'.join(cam['serial'][j:j+2] for j in range(0, 12, 2))
                        
                        # Update name from hostname
                        if cam.get('hostname'):
                            cam['name'] = cam['hostname']
                        
                        if got_something:
                            updated += 1
                        
                        self.root.after(0, lambda c=dict(cam): self.log(f"  Result: gw={c.get('gateway','')}, subnet={c.get('subnet','')}, model={c.get('model','')}"))
                    except Exception as e:
                        self.root.after(0, lambda err=str(e), i=ip: self.log(f"  [{i}] Error: {err}"))
                
                self.root.after(0, lambda: on_auth_complete(updated, pwd))
            
            def on_auth_complete(count, password):
                if count > 0:
                    # Refresh discovered list with new data
                    self.refresh_discovered_list()
                    
                    # Also enrich any matching cameras in the Camera List
                    enriched = 0
                    for cam in cameras_needing_auth:
                        cam_mac_norm = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                        for existing in self.camera_data.cameras:
                            ex_mac_norm = existing.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                            if (existing.get('ip') == cam.get('ip') or
                                (cam_mac_norm and ex_mac_norm and cam_mac_norm == ex_mac_norm)):
                                for field in ['model', 'serial', 'mac', 'gateway', 'subnet', 'dhcp', 'hostname', 'brand']:
                                    new_val = cam.get(field, '')
                                    old_val = existing.get(field, '')
                                    if new_val and (not old_val or old_val == '(Auth Required)'):
                                        existing[field] = new_val
                                enriched += 1
                                break
                        self.camera_data.save()
                        self.refresh_camera_list()
                    
                    self.log(f"✓ Updated {count}/{len(cameras_needing_auth)} discovered camera(s) with network info")
                    
                    # Save password to password list if not already there
                    existing_pwds = self.password_data.get_all()
                    if password not in existing_pwds:
                        self.password_data.passwords.append(password)
                        self.password_data.save()
                        self.log(f"  Saved password to password list")
                    
                    dismiss_bar()
                else:
                    self.log("✗ Password didn't work for any cameras")
                    try_btn.config(state='normal', text='Try Password')
                    pwd_entry.delete(0, tk.END)
                    pwd_entry.focus_set()
            
            threading.Thread(target=do_auth, daemon=True).start()
        
        def dismiss_bar():
            for w in self.discovered_password_bar.winfo_children():
                w.destroy()
        
        try_btn = tk.Button(inner, text="Try Password", command=try_password,
                           bg='#4CAF50', fg='white', font=('Helvetica', 9, 'bold'),
                           padx=10, cursor='hand2')
        try_btn.pack(side=tk.LEFT, padx=(5, 5))
        
        # Dismiss button
        tk.Button(inner, text="✕", command=dismiss_bar, bg='#FFF3CD', 
                 relief='flat', font=('Helvetica', 10), cursor='hand2').pack(side=tk.RIGHT)
        
        # Enter key triggers try
        pwd_entry.bind('<Return>', lambda e: try_password())
        pwd_entry.focus_set()
    
    def discover_cameras(self):
        """Discover cameras of the selected brand on the network via IP scan"""
        self.scan_ip_range()

    def scan_ip_range(self):
        """Scan a range of IPs for cameras of the SELECTED brand, in parallel"""
        from concurrent.futures import ThreadPoolExecutor, as_completed
        
        # Get local network info
        local_ip, subnet_mask, suggested_range = self.get_local_network_info()
        
        # Show scan configuration dialog
        scan_dialog = tk.Toplevel(self.root)
        scan_dialog.title("Network Scan Configuration")
        scan_dialog.transient(self.root)
        scan_dialog.grab_set()
        
        # Main frame with buttons pinned at bottom
        outer = ttk.Frame(scan_dialog)
        outer.pack(fill=tk.BOTH, expand=True)
        
        frame = ttk.Frame(outer, padding="15")
        frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(frame, text=f"📡 Scan Network for {self.protocol.BRAND_NAME} Cameras",
                 font=('Helvetica', 14, 'bold')).pack(anchor=tk.W)
        
        # Network info display
        info_frame = ttk.LabelFrame(frame, text="Your Network", padding="8")
        info_frame.pack(fill=tk.X, pady=(8, 8))
        
        if local_ip:
            ttk.Label(info_frame, text=f"IP Address: {local_ip}", 
                     font=('Courier', 10)).grid(row=0, column=0, sticky='w')
        if subnet_mask:
            ttk.Label(info_frame, text=f"Subnet Mask: {subnet_mask}", 
                     font=('Courier', 10)).grid(row=0, column=1, sticky='w', padx=(20, 0))
            
            # Explain subnet size
            if subnet_mask == '255.255.255.0':
                size_text = "/24 (254 hosts)"
            elif subnet_mask == '255.255.0.0':
                size_text = "/16 (65,534 hosts)"
            elif subnet_mask == '255.0.0.0':
                size_text = "/8 (16 million hosts)"
            else:
                size_text = ""
            if size_text:
                ttk.Label(info_frame, text=size_text, foreground='blue').grid(row=0, column=2, padx=(10, 0))
        
        ttk.Label(frame, text="Enter IP range to scan:", font=('Helvetica', 10)).pack(anchor=tk.W, pady=(5, 0))
        
        # Range input
        range_var = tk.StringVar(value=suggested_range)
        range_entry = ttk.Entry(frame, textvariable=range_var, width=45, font=('Courier', 11))
        range_entry.pack(fill=tk.X, pady=(5, 8))
        
        # Build dynamic examples based on detected network
        examples_frame = ttk.LabelFrame(frame, text="Quick Presets (click to use)", padding="5")
        examples_frame.pack(fill=tk.X, pady=(0, 8))
        
        examples = []
        if local_ip:
            parts = local_ip.split('.')
            examples.append((f"Your /24 subnet:", f"{parts[0]}.{parts[1]}.{parts[2]}.1-254", "~254 IPs, ~10 sec"))
            
            if subnet_mask == '255.255.0.0':
                examples.append((f"Full /16 network:", f"{parts[0]}.{parts[1]}.0.1-{parts[0]}.{parts[1]}.255.254", "~65K IPs, ~20 min"))
                examples.append((f"First few /24s:", f"{parts[0]}.{parts[1]}.0.1-{parts[0]}.{parts[1]}.3.254", "~1K IPs, ~30 sec"))
                examples.append((f"x.x.0.x range:", f"{parts[0]}.{parts[1]}.0.1-254", "~254 IPs, ~10 sec"))
            elif subnet_mask == '255.0.0.0':
                examples.append((f"Your /16 block:", f"{parts[0]}.{parts[1]}.0.1-{parts[0]}.{parts[1]}.255.254", "~65K IPs"))
        
        examples.append(("Custom small range:", "10.0.0.1-50", "50 IPs"))
        
        for i, (label, example, note) in enumerate(examples):
            row = ttk.Frame(examples_frame)
            row.pack(fill=tk.X, pady=1)
            ttk.Label(row, text=label, width=18).pack(side=tk.LEFT)
            btn = ttk.Button(row, text=example, width=30,
                           command=lambda e=example: range_var.set(e))
            btn.pack(side=tk.LEFT, padx=(5, 10))
            ttk.Label(row, text=note, foreground='gray', font=('Helvetica', 8)).pack(side=tk.LEFT)
        
        # Thread count
        thread_frame = ttk.Frame(frame)
        thread_frame.pack(fill=tk.X, pady=(5, 0))
        ttk.Label(thread_frame, text="Parallel threads:").pack(side=tk.LEFT)
        thread_var = tk.IntVar(value=50)
        thread_spin = ttk.Spinbox(thread_frame, from_=10, to=200, width=5, textvariable=thread_var)
        thread_spin.pack(side=tk.LEFT, padx=(5, 10))
        ttk.Label(thread_frame, text="(higher = faster but more network load)", 
                 foreground='gray').pack(side=tk.LEFT)
        
        result = {'start': False}
        
        def start_scan():
            result['start'] = True
            result['range'] = range_var.get()
            result['threads'] = thread_var.get()
            scan_dialog.destroy()
        
        def cancel():
            scan_dialog.destroy()
        
        # Buttons pinned at bottom with separator
        ttk.Separator(outer, orient='horizontal').pack(fill=tk.X, padx=10)
        
        btn_frame = ttk.Frame(outer, padding="10")
        btn_frame.pack(fill=tk.X)
        
        start_btn = tk.Button(btn_frame, text="🔍 START SCAN", command=start_scan,
                             bg='#4CAF50', fg='white', font=('Helvetica', 12, 'bold'),
                             padx=20, pady=5, cursor='hand2')
        start_btn.pack(side=tk.RIGHT, padx=5)
        
        cancel_btn = tk.Button(btn_frame, text="Cancel", command=cancel,
                              font=('Helvetica', 10), padx=10)
        cancel_btn.pack(side=tk.RIGHT, padx=5)
        
        # Enter key starts scan
        scan_dialog.bind('<Return>', lambda e: start_scan())
        range_entry.focus_set()
        _center_on_parent(scan_dialog, self.root, 600, 560)

        scan_dialog.wait_window()
        
        if not result.get('start'):
            return
        
        ip_range = result['range']
        num_threads = result['threads']
        
        # Parse range - support multiple formats
        ips = []
        try:
            if '-' in ip_range:
                # Check if it's full IP-to-IP format (10.0.0.1-10.0.255.254)
                if ip_range.count('.') > 3:
                    # Full range: 10.0.0.1-10.0.255.254
                    start_ip, end_ip = ip_range.split('-')
                    start_parts = list(map(int, start_ip.split('.')))
                    end_parts = list(map(int, end_ip.split('.')))
                    
                    # Generate all IPs in range
                    current = start_parts.copy()
                    while current <= end_parts:
                        ips.append('.'.join(map(str, current)))
                        # Increment
                        current[3] += 1
                        for i in range(3, 0, -1):
                            if current[i] > 255:
                                current[i] = 0
                                current[i-1] += 1
                        if current[0] > 255:
                            break
                else:
                    # Short format: 10.0.7.1-254
                    parts = ip_range.split('-')
                    base_ip = parts[0].rsplit('.', 1)[0]
                    start = int(parts[0].rsplit('.', 1)[1])
                    end = int(parts[1])
                    ips = [f"{base_ip}.{i}" for i in range(start, end + 1)]
            else:
                ips = [ip_range]
        except Exception as e:
            messagebox.showerror("Invalid Range", f"Could not parse IP range: {e}")
            return
        
        if len(ips) > 10000:
            if not messagebox.askyesno("Large Scan", 
                f"This will scan {len(ips)} IP addresses.\n"
                f"With {num_threads} threads, this may take several minutes.\n\n"
                "Continue?"):
                return
        
        # Show progress
        progress = tk.Toplevel(self.root)
        progress.title("Scanning Network...")
        progress.transient(self.root)

        frame = ttk.Frame(progress, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(frame, text=f"Scanning {len(ips)} IP addresses ({num_threads} threads)...", 
                 font=('Helvetica', 12)).pack(pady=(0, 10))
        
        progress_bar = ttk.Progressbar(frame, mode='determinate', length=350, maximum=len(ips))
        progress_bar.pack(pady=10)
        
        status_var = tk.StringVar(value="Starting scan...")
        ttk.Label(frame, textvariable=status_var).pack()
        
        found_var = tk.StringVar(value="Found: 0 cameras")
        ttk.Label(frame, textvariable=found_var, font=('Helvetica', 10, 'bold'), 
                 foreground='green').pack(pady=(5, 0))
        
        cancel_flag = [False]
        
        def cancel_scan():
            cancel_flag[0] = True
            progress.destroy()
        
        ttk.Button(frame, text="Cancel", command=cancel_scan).pack(pady=(10, 0))
        _center_on_parent(progress, self.root, 500, 220)

        found = []
        scanned_count = [0]
        
        def get_camera_info(ip):
            """Ask the SELECTED brand whether there's a camera at this IP.

            This used to probe Axis CGI endpoints directly, which meant the
            one discovery action the operator invokes on purpose could only
            ever find Axis cameras — in Bosch mode it returned a list of the
            wrong brand and the Bosch device on the wire never appeared."""
            if cancel_flag[0]:
                return None
            try:
                cam = self.protocol.get_discovery_info(ip, timeout=2)
            except Exception:
                return None
            if not cam:
                return None
            cam.setdefault('ip', ip)
            cam.setdefault('brand', self.protocol.BRAND_KEY)
            if not cam.get('name'):
                cam['name'] = cam.get('hostname') or ip
            return cam
        
        def do_scan():
            with ThreadPoolExecutor(max_workers=num_threads) as executor:
                futures = {executor.submit(get_camera_info, ip): ip for ip in ips}
                
                for future in as_completed(futures):
                    if cancel_flag[0]:
                        break
                    
                    scanned_count[0] += 1
                    ip = futures[future]
                    
                    try:
                        cam = future.result()
                        if cam:
                            found.append(cam)
                            if progress.winfo_exists():
                                progress.after(0, lambda: found_var.set(f"Found: {len(found)} cameras"))
                    except:
                        pass
                    
                    if progress.winfo_exists():
                        progress.after(0, lambda v=scanned_count[0]: progress_bar.configure(value=v))
                        if scanned_count[0] % 10 == 0:
                            progress.after(0, lambda s=f"Scanned {scanned_count[0]}/{len(ips)} IPs...": status_var.set(s))
            
            if progress.winfo_exists():
                progress.after(0, on_scan_complete)
        
        def on_scan_complete():
            progress.destroy()
            if found:
                dialog = DiscoveryResultsDialog(self.root, found, self.settings)
                if dialog.result:
                    # Add to Discovered tab
                    self.discovered_cameras = dialog.result
                    self.refresh_discovered_list()
                    
                    # Enrich matching cameras in Camera List
                    enriched = 0
                    for cam in dialog.result:
                        cam_mac_norm = cam.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                        for existing in self.camera_data.cameras:
                            ex_mac_norm = existing.get('mac', '').upper().replace(':', '').replace('-', '').strip()
                            if (existing.get('ip') == cam.get('ip') or
                                (ex_mac_norm and cam_mac_norm and ex_mac_norm == cam_mac_norm) or
                                (existing.get('serial') and existing.get('serial') == cam.get('serial'))):
                                for field in ['model', 'serial', 'mac', 'gateway', 'subnet', 'dhcp', 'hostname', 'brand']:
                                    new_val = cam.get(field, '')
                                    old_val = existing.get(field, '')
                                    if new_val and (not old_val or old_val == '(Auth Required)'):
                                        existing[field] = new_val
                                enriched += 1
                                break
                    
                    if enriched:
                        self.camera_data.save()
                        self.refresh_camera_list()
                        self.log(f"Enriched {enriched} camera(s) in Camera List")
                    
                    self.log(f"Discovered {len(dialog.result)} camera(s) — see Discovered tab")
            else:
                messagebox.showinfo("Scan Complete", 
                    f"Scanned {len(ips)} addresses.\n"
                    "No cameras found in the specified range.")
        
        threading.Thread(target=do_scan, daemon=True).start()
    
    def export_cameras(self):
        filepath = filedialog.asksaveasfilename(
            title="Export Cameras",
            defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")]
        )
        if filepath:
            try:
                self.camera_data.export_to_csv(filepath)
                self.log(f"Exported cameras to {filepath}")
                messagebox.showinfo("Export Complete", f"Exported to {filepath}")
            except Exception as e:
                messagebox.showerror("Export Error", str(e))
    
    def _build_triplett_csv_lines(self):
        """Build Triplett-format CSV lines from camera list. Returns list of strings."""
        cameras = self.camera_data.get_all()
        if not cameras:
            return []
        lines = []
        for i, cam in enumerate(cameras):
            num = cam.get('number', '') or str(i + 1)
            ip = cam.get('new_ip', '') or cam.get('ip', '')
            gateway = cam.get('gateway', '')
            subnet = cam.get('subnet', '255.255.255.0')
            model = cam.get('model', '')
            if model == '(Auth Required)':
                model = ''
            hostname = cam.get('hostname', '') or ''
            lines.append(f'{num},{ip},{gateway},{subnet},{model},{hostname}')
        return lines
    
    def _get_triplett_address(self):
        """Parse and validate the Triplett address field. Returns (ip, port) or None."""
        raw = self.triplett_addr_var.get().strip()
        if not raw:
            messagebox.showwarning("Missing Address", 
                "Type the address shown on the Triplett screen.\n\nExample: ftp://192.168.1.50:2121")
            return None
        
        # Strip protocol prefix
        cleaned = re.sub(r'^(ftp|http|https)://', '', raw)
        
        if ':' not in cleaned:
            messagebox.showwarning("Missing Port", 
                f"Include the port number — type the full address shown on the Triplett.\n\n"
                f"Example: ftp://{cleaned}:2121")
            return None
        
        parts = cleaned.rsplit(':', 1)
        ip = parts[0].strip()
        try:
            port = int(parts[1].strip().rstrip('/'))
        except ValueError:
            messagebox.showerror("Invalid Port", 
                f"Port '{parts[1].strip()}' is not a number.\n\nType exactly what the Triplett shows.")
            return None
        
        octets = ip.split('.')
        if len(octets) != 4:
            messagebox.showerror("Invalid Address", 
                f"'{ip}' doesn't look like an IP address.\n\nType exactly what the Triplett shows.")
            return None
        
        # Remember working address
        self.settings.set('general', 'android_ip', raw)
        return (ip, port)
    
    def _ftp_send_data(self, ip, port, filename, data_bytes, btn, orig_text):
        """FTP push bytes to Triplett. Runs in thread."""
        def do_ftp():
            try:
                self.root.after(0, lambda: self.log(f"Connecting to {ip}:{port}..."))
                ftp = ftplib.FTP()
                ftp.connect(ip, port, timeout=10)
                ftp.login()  # anonymous
                # FTP root IS /storage/emulated/0/Download — no CWD needed
                from io import BytesIO
                ftp.storbinary(f'STOR {filename}', BytesIO(data_bytes))
                ftp.quit()
                
                self.root.after(0, lambda: self.log(f"✓ Sent {filename} to {ip}:{port}"))
                self.root.after(0, lambda: messagebox.showinfo("Sent", 
                    f"✓ Sent {filename} to Triplett\n\n"
                    f"Address: {ip}:{port}"))
            except ConnectionRefusedError:
                self.root.after(0, lambda: self.log(f"✗ Connection refused at {ip}:{port}"))
                self.root.after(0, lambda: messagebox.showerror("Connection Refused", 
                    f"Nothing is listening at {ip}:{port}\n\n"
                    f"• Is the FTP server running on the Triplett?\n"
                    f"• Does the address match what the Triplett shows?"))
            except socket.timeout:
                self.root.after(0, lambda: self.log(f"✗ Timeout connecting to {ip}:{port}"))
                self.root.after(0, lambda: messagebox.showerror("Timeout", 
                    f"No response from {ip}:{port}\n\n"
                    f"• Is the Triplett on the same network?\n"
                    f"• Is the IP address correct?"))
            except Exception as e:
                self.root.after(0, lambda: self.log(f"✗ FTP error: {e}"))
                self.root.after(0, lambda: messagebox.showerror("FTP Error", 
                    f"Failed to send to {ip}:{port}\n\n{e}"))
            finally:
                self.root.after(0, lambda: btn.config(state='normal', text=orig_text))
        
        btn.config(state='disabled', text='Sending...')
        threading.Thread(target=do_ftp, daemon=True).start()
    
    def triplett_send_cameras(self):
        """Send camera list CSV to Triplett via FTP."""
        addr = self._get_triplett_address()
        if not addr:
            return
        lines = self._build_triplett_csv_lines()
        if not lines:
            messagebox.showwarning("Send Cameras", "No cameras in the list.")
            return
        data = '\n'.join(lines) + '\n'
        self.log(f"Sending {len(lines)} cameras as cameras.csv...")
        self._ftp_send_data(addr[0], addr[1], 'cameras.csv', data.encode('utf-8'),
                           self.triplett_cam_btn, '📋 Send Camera List')
    
    def triplett_send_passwords(self):
        """Send passwords.txt to Triplett via FTP."""
        addr = self._get_triplett_address()
        if not addr:
            return
        passwords = self.password_data.get_all()
        if not passwords:
            messagebox.showwarning("Send Passwords", "No passwords in the list.")
            return
        data = '\n'.join(passwords) + '\n'
        self.log(f"Sending {len(passwords)} passwords as passwords.txt...")
        self._ftp_send_data(addr[0], addr[1], 'passwords.txt', data.encode('utf-8'),
                           self.triplett_pwd_btn, '🔑 Send Passwords')
    
    def triplett_send_file(self):
        """Send any file to Triplett via FTP."""
        addr = self._get_triplett_address()
        if not addr:
            return
        filepath = filedialog.askopenfilename(
            title="Select file to send to Triplett",
            filetypes=[("All Files", "*.*"), ("CSV Files", "*.csv"), ("Text Files", "*.txt")]
        )
        if not filepath:
            return
        try:
            with open(filepath, 'rb') as f:
                data = f.read()
            filename = os.path.basename(filepath)
            self.log(f"Sending {filename} ({len(data)} bytes)...")
            self._ftp_send_data(addr[0], addr[1], filename, data,
                               self.triplett_file_btn, '📁 Send File...')
        except Exception as e:
            messagebox.showerror("File Error", f"Could not read file:\n\n{e}")
    
    def triplett_retrieve(self):
        """Retrieve files from Triplett via FTP into the export folder's triplett/ subdir."""
        addr = self._get_triplett_address()
        if not addr:
            return
        ip, port = addr
        
        self.triplett_recv_btn.config(state='disabled', text='Retrieving...')
        
        def do_retrieve():
            try:
                self.root.after(0, lambda: self.log(f"Connecting to {ip}:{port} for retrieval..."))
                ftp = ftplib.FTP()
                ftp.connect(ip, port, timeout=10)
                ftp.login()  # anonymous
                
                # List all files (FTP root IS /storage/emulated/0/Download)
                filenames = ftp.nlst()
                
                # Filter for files we want
                targets = []
                for fn in filenames:
                    fn_lower = fn.lower()
                    if fn_lower.startswith('img_') and fn_lower.endswith('.zip'):
                        targets.append(fn)
                    elif fn_lower.startswith('log_') and fn_lower.endswith('.txt'):
                        targets.append(fn)
                    elif fn_lower == 'successful_passwords.txt':
                        targets.append(fn)
                    elif fn_lower == 'results.txt':
                        targets.append(fn)
                
                if not targets:
                    self.root.after(0, lambda: self.log("No image zips, passwords, or results found on Triplett."))
                    self.root.after(0, lambda: messagebox.showinfo("Nothing Found", 
                        "No files to retrieve.\n\n"
                        "Looking for: img_*.zip, log_*.txt, successful_passwords.txt, results.txt\n\n"
                        "Run operations on the Triplett first."))
                    return
                
                # Create output directory
                os.makedirs(TRIPLETT_DIR, exist_ok=True)
                
                downloaded = []
                for fn in targets:
                    local_path = os.path.join(TRIPLETT_DIR, fn)
                    with open(local_path, 'wb') as f:
                        ftp.retrbinary(f'RETR {fn}', f.write)
                    downloaded.append(fn)
                    self.root.after(0, lambda fn=fn: self.log(f"  ✓ Retrieved {fn}"))
                
                ftp.quit()
                
                summary = f"Retrieved {len(downloaded)} file(s) → {TRIPLETT_DIR}\n\n"
                summary += '\n'.join(f"  • {fn}" for fn in downloaded)

                self.root.after(0, lambda: self.log(
                    f"✓ Retrieved {len(downloaded)} file(s) from Triplett → {TRIPLETT_DIR}"))
                self.root.after(0, lambda: messagebox.showinfo("Retrieved", summary))
                
            except ConnectionRefusedError:
                self.root.after(0, lambda: self.log(f"✗ Connection refused at {ip}:{port}"))
                self.root.after(0, lambda: messagebox.showerror("Connection Refused", 
                    f"Nothing is listening at {ip}:{port}\n\n"
                    f"• Is the FTP server running on the Triplett?\n"
                    f"• Does the address match what the Triplett shows?"))
            except socket.timeout:
                self.root.after(0, lambda: self.log(f"✗ Timeout connecting to {ip}:{port}"))
                self.root.after(0, lambda: messagebox.showerror("Timeout", 
                    f"No response from {ip}:{port}\n\n"
                    f"• Is the Triplett on the same network?\n"
                    f"• Is the IP address correct?"))
            except Exception as e:
                self.root.after(0, lambda: self.log(f"✗ FTP retrieve error: {e}"))
                self.root.after(0, lambda: messagebox.showerror("FTP Error", 
                    f"Failed to retrieve from {ip}:{port}\n\n{e}"))
            finally:
                self.root.after(0, lambda: self.triplett_recv_btn.config(
                    state='normal', text='📥 Retrieve from Triplett'))
        
        threading.Thread(target=do_retrieve, daemon=True).start()
    
    # ========================================================================
    # PASSWORD LIST MANAGEMENT
    # ========================================================================
    def refresh_password_list(self):
        self.password_listbox.delete(0, tk.END)
        passwords = self.password_data.get_all()
        visible = self.passwords_visible.get()
        for pwd in passwords:
            if visible:
                self.password_listbox.insert(tk.END, pwd)
            else:
                self.password_listbox.insert(tk.END, '•' * len(pwd))
        self.password_status.set(f"{len(passwords)} passwords in list")
    
    def toggle_password_visibility(self):
        self.passwords_visible.set(not self.passwords_visible.get())
        if self.passwords_visible.get():
            self.show_hide_btn.config(text="👁 Hide")
        else:
            self.show_hide_btn.config(text="👁 Show")
        self.refresh_password_list()
    
    def add_password(self):
        pwd = self.new_password_var.get().strip()
        if pwd:
            self.password_data.add(pwd)
            self.new_password_var.set("")
            self.refresh_password_list()
            self.log(f"Added password to list")
    
    def mass_add_passwords(self):
        text = self.mass_password_text.get('1.0', tk.END).strip()
        if not text:
            return
        added = 0
        for line in text.split('\n'):
            pwd = line.strip()
            if pwd:
                existing = self.password_data.get_all()
                if pwd not in existing:
                    self.password_data.add(pwd)
                    added += 1
        self.mass_password_text.delete('1.0', tk.END)
        self.refresh_password_list()
        self.log(f"Bulk added {added} password(s)")

    def import_passwords_from_file(self):
        """Import passwords from a .txt / .csv / .md file.

        - .md: extracts content between ``` fenced code blocks (concatenated).
          Anything outside the fences (markdown headers, prose, instructions)
          is ignored. Multiple code blocks are supported.
        - .txt / .csv / .tsv / anything else: one password per line. Blank
          lines and lines starting with # are skipped. CSV: takes the first
          non-empty column per row.

        Reports: total imported, new added, duplicates skipped.
        """
        filepath = filedialog.askopenfilename(
            title="Import Password List",
            filetypes=[
                ("All supported", "*.txt *.csv *.tsv *.md *.list"),
                ("Text", "*.txt"),
                ("CSV / TSV", "*.csv *.tsv"),
                ("Markdown", "*.md"),
                ("All Files", "*.*"),
            ],
        )
        if not filepath:
            return

        try:
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
        except Exception as e:
            messagebox.showerror("Import failed", f"Could not read file:\n{e}")
            return

        # Markdown: extract everything between fenced code blocks
        is_markdown = filepath.lower().endswith('.md') or '```' in content[:2000]
        if is_markdown and '```' in content:
            blocks = re.findall(r'```[^\n]*\n(.*?)```', content, flags=re.DOTALL)
            if blocks:
                content = '\n'.join(blocks)

        candidates = []
        for line in content.splitlines():
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            # CSV/TSV: take first non-empty column
            if ',' in line or '\t' in line:
                parts = re.split(r'[,\t]', line)
                line = next((p.strip() for p in parts if p.strip()), '')
                if not line:
                    continue
            candidates.append(line)

        if not candidates:
            messagebox.showinfo("Import",
                "No passwords found in that file.\n\n"
                "For .md files, passwords must be inside ``` code fences.\n"
                "For .txt/.csv, one password per line, # for comments.")
            return

        existing = set(self.password_data.get_all())
        added = 0
        dupes = 0
        for pwd in candidates:
            if pwd in existing:
                dupes += 1
                continue
            self.password_data.add(pwd)
            existing.add(pwd)
            added += 1

        self.refresh_password_list()
        msg = f"Imported {added} new password(s) from {os.path.basename(filepath)}."
        if dupes:
            msg += f"\n{dupes} were already in your list (skipped)."
        self.log(msg)
        messagebox.showinfo("Import complete", msg)
    
    def add_password_quick(self, pwd):
        self.password_data.add(pwd)
        self.refresh_password_list()
        self.log(f"Added common password to list")
    
    def delete_password(self):
        selected = self.password_listbox.curselection()
        if selected:
            self.password_data.delete(selected[0])
            self.refresh_password_list()
    
    def clear_all_passwords(self):
        if messagebox.askyesno("Confirm", "Delete ALL passwords from the list?"):
            self.password_data.clear()
            self.refresh_password_list()

    # ========================================================================
    # ADDITIONAL USERS MANAGEMENT
    # ========================================================================
    def refresh_additional_users_list(self):
        for item in self.users_tree.get_children():
            self.users_tree.delete(item)
        users = self.additional_users_data.get_all()
        for u in users:
            self.users_tree.insert('', tk.END, values=(u['username'], u['password'], u['role']))
        self.additional_users_status.set(f"{len(users)} additional user{'s' if len(users) != 1 else ''}")

    def _edit_additional_user(self, event):
        """v5.2.1 — double-click: load that user into the Username / Password /
        Role row; 'Add User' becomes 'Save Changes' until saved or cancelled."""
        row = self.users_tree.identify_row(event.y)
        if not row:
            return
        idx = self.users_tree.index(row)
        users = self.additional_users_data.get_all()
        if not (0 <= idx < len(users)):
            return
        u = users[idx]
        self._editing_user_idx = idx
        self.new_user_name_var.set(u['username'])
        self.new_user_pwd_var.set(u['password'])
        self.new_user_role_var.set(u['role'])
        self._add_user_btn.configure(text="Save Changes")
        if not self._cancel_user_edit_btn.winfo_manager():
            self._cancel_user_edit_btn.pack(side=tk.LEFT, padx=3, after=self._add_user_btn)
        self.additional_users_status.set(f"Editing '{u['username']}' — Save Changes, or Esc to cancel")
        self._user_name_entry.focus_set()
        self._user_name_entry.select_range(0, tk.END)

    def _cancel_additional_user_edit(self):
        if getattr(self, '_editing_user_idx', None) is None:
            return
        self._editing_user_idx = None
        self.new_user_name_var.set("")
        self.new_user_pwd_var.set("")
        self._add_user_btn.configure(text="Add User")
        self._cancel_user_edit_btn.pack_forget()
        self.refresh_additional_users_list()

    def add_additional_user(self):
        name = self.new_user_name_var.get().strip()
        pwd = self.new_user_pwd_var.get().strip()
        role = self.new_user_role_var.get()
        if not name:
            messagebox.showwarning("Required", "Username is required.")
            return
        if not pwd:
            messagebox.showwarning("Required", "Password is required.")
            return
        idx = getattr(self, '_editing_user_idx', None)
        if idx is not None:
            old = self.additional_users_data.get_all()[idx]['username']
            if self.additional_users_data.update(idx, name, pwd, role):
                self._cancel_additional_user_edit()
                self.log(f"Updated additional user: {old} -> {name} ({role})")
            else:
                messagebox.showwarning("Duplicate", f"Another user is already named '{name}'.")
            return
        if self.additional_users_data.add(name, pwd, role):
            self.new_user_name_var.set("")
            self.new_user_pwd_var.set("")
            self.refresh_additional_users_list()
            self.log(f"Added additional user: {name} ({role})")
        else:
            messagebox.showwarning("Duplicate", f"User '{name}' already exists.")

    def delete_additional_user(self):
        selected = self.users_tree.selection()
        if selected:
            idx = self.users_tree.index(selected[0])
            self._cancel_additional_user_edit()  # row indexes are about to shift
            self.additional_users_data.delete(idx)
            self.refresh_additional_users_list()

    def clear_additional_users(self):
        if messagebox.askyesno("Confirm", "Delete ALL additional users?"):
            self._cancel_additional_user_edit()
            self.additional_users_data.clear()
            self.refresh_additional_users_list()

    # ========================================================================
    # LOGGING
    # ========================================================================
    def log(self, message, _persist_to_file=True):
        self.log_queue.put(message)
        # Auto-persist to wizard-run log file (#11). status_log() passes
        # _persist_to_file=False because it already wrote — avoids double lines.
        if _persist_to_file:
            fh = getattr(self, '_wizard_run_log_fh', None)
            if fh:
                try:
                    fh.write(f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
                    fh.flush()
                except Exception:
                    pass
    
    def process_log_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                timestamp = datetime.now().strftime("%H:%M:%S")
                self.log_text.insert(tk.END, f"[{timestamp}] {msg}\n")
                self.log_text.see(tk.END)
        except queue.Empty:
            pass
        self.root.after(100, self.process_log_queue)
    
    def clear_log(self):
        self.log_text.delete(1.0, tk.END)
    
    def log_copy_selection(self):
        """Copy selected text from log"""
        try:
            text = self.log_text.get(tk.SEL_FIRST, tk.SEL_LAST)
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
        except tk.TclError:
            pass  # No selection
    
    def log_copy_all(self):
        """Copy entire log content"""
        text = self.log_text.get('1.0', 'end-1c')
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
    
    def on_close(self):
        """Close all child windows and exit the application"""
        self.cancel_flag = True
        # Stop the bundled DHCP server if it's running (v4.3 — session-level)
        try:
            if getattr(self, 'session_dhcp_server', None):
                self.session_dhcp_server.stop()
                self.session_dhcp_server = None
        except Exception:
            pass
        # Destroy all toplevel windows
        for widget in self.root.winfo_children():
            if isinstance(widget, tk.Toplevel):
                widget.destroy()
        self.root.destroy()
        import sys
        sys.exit(0)
    
    def save_log(self):
        # The toolkit has TWO log widgets: self.log_text (legacy/general tab)
        # and self._status_log_text (new wizard view). Older versions only
        # saved self.log_text — which was empty when the wizard had been the
        # only thing run, producing an empty file. Save BOTH with section
        # headers so the user gets whichever has content (or both).
        legacy = self.log_text.get('1.0', 'end-1c').strip() if hasattr(self, 'log_text') else ''
        wizard = self._status_log_text.get('1.0', 'end-1c').strip() if hasattr(self, '_status_log_text') else ''
        if not legacy and not wizard:
            messagebox.showinfo("Save Log", "No log content to save (both general log and wizard log are empty).")
            return
        filepath = filedialog.asksaveasfilename(
            title="Save Log",
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        sections = []
        if wizard:
            sections.append(f"========== WIZARD LOG ({len(wizard.splitlines())} lines) ==========\n{wizard}\n")
        if legacy:
            sections.append(f"========== GENERAL LOG ({len(legacy.splitlines())} lines) ==========\n{legacy}\n")
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write("\n".join(sections))
        self.log(f"Log saved to {filepath}")
    
    # ========================================================================
    # UI HELPERS
    # ========================================================================
    def update_display(self, camera="----", status=""):
        self.current_camera_label.config(text=camera)
        self.current_status_label.config(text=status)
    
    def update_preview(self, image_data=None):
        if not HAS_PIL:
            return
        if image_data is None:
            self.preview_label.config(image='', text="No image")
            self.preview_image = None
            return
        try:
            img = Image.open(BytesIO(image_data))
            img.thumbnail((320, 240), Image.Resampling.LANCZOS)
            self.preview_image = ImageTk.PhotoImage(img)
            self.preview_label.config(image=self.preview_image, text="")
        except:
            self.preview_label.config(image='', text="Preview error")
    
    def clear_preview(self):
        self.root.after(0, lambda: self.update_preview(None))
    
    def enable_cancel(self, enable=True):
        state = 'normal' if enable else 'disabled'
        self.cancel_btn.config(state=state)
        self.log_cancel_btn.config(state=state)
    
    def cancel_operation(self):
        self.cancel_flag = True
        self.log("Cancelling operation...")
        # v4.5.3 — fire multi-home cleanup immediately on cancel so the user
        # sees added per-subnet host IPs disappear from the NIC right away
        # instead of "only successful wizards remove them." _cleanup_multihome
        # is idempotent and threadsafe-enough; if the run thread later reaches
        # its own cleanup at end-of-run, it's a no-op (empty state).
        try:
            self._cleanup_multihome()
        except Exception as e:
            self.log(f"  (cleanup-on-cancel raised: {e})")
    
    def get_password(self, title="Password", prompt="Enter password:"):
        return PasswordDialog(self.root, title, prompt).result
    
    # ========================================================================
    # DIALOGS
    # ========================================================================
    def show_welcome(self):
        msg = """Welcome to CCTV IP Toolkit!

This tool helps you configure IP cameras quickly and efficiently.

QUICK START:
1. The app auto-scans your network — check the 'Discovered' tab
2. Copy cameras to 'Camera List' and edit their settings
3. Go to 'Operations' tab and run what you need
4. Smart Import: paste CSV data or use File → Smart Import

Need help? Click Help → Quick Start Guide"""
        messagebox.showinfo("Welcome!", msg)
    
    def show_quick_start(self):
        w = tk.Toplevel(self.root)
        w.title("Quick Start Guide")
        w.transient(self.root)
        t = scrolledtext.ScrolledText(w, font=('Helvetica', 11), wrap=tk.WORD)
        t.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        t.insert(tk.END, """
CCTV IP TOOLKIT - QUICK START GUIDE
====================================

DISCOVERED TAB (Auto-Scan)
--------------------------
The app automatically scans your network for IP cameras
(Axis, Bosch, and more) on startup and every 90 seconds.

• Cameras found on your network appear in the Discovered tab
• "ON LIST" column shows which ones are already in your Camera List
• "Copy All New" button adds only cameras not yet on your list
• "Copy Selected" lets you pick specific cameras to add
• Rescan runs automatically after operations complete

ADDING CAMERAS TO THE LIST
---------------------------
Option 1: Copy from the Discovered tab (easiest)
Option 2: File → Smart Import (paste or import CSV data)
Option 3: Click "Add Camera" on the Camera List tab

Smart Import auto-detects columns from CSV/spreadsheet data.
Just paste rows and it figures out which columns are IP,
name, gateway, etc.

CAMERA LIST
-----------
Your working list of cameras. Double-click or press Enter to edit.

• Camera Name — your local reference (not sent to camera)
• Hostname — the network hostname ON the camera
• IP Address — current IP (read-only when editing; use New IP to change)
• New IP — set this to change a camera's IP via Update Cameras
• DHCP — toggle in the editor to enable/disable

Keyboard: Delete = remove, Enter = edit, Ctrl+A = select all

OPERATIONS
----------
Go to the "Operations" tab and click what you need:

• PROGRAM NEW CAMERAS
  For factory-fresh cameras. Discovers cameras via DHCP/mDNS
  or connects at the factory default IP. Sets the static IP,
  creates a user (Axis), and optionally sets the hostname.

• UPDATE CAMERAS
  Push any changes you've made in the editor: IP changes,
  hostname changes, or DHCP on/off. The wizard detects what
  changed and only pushes what's needed.

• PING TEST — Quick reachability check

• CAPTURE IMAGES — Download a snapshot from each camera
  Images are timestamped and watermarked (marked as
  "NOT FROM CAMERA OVERLAY" so it's clear).

• CHANGE PASSWORDS — Set a new password on all cameras

• VALIDATE PASSWORD — Test if a password works

• BATCH PASSWORD TEST — Try multiple passwords to find
  the right one (add passwords in the "Passwords" tab first)

PASSWORDS TAB
-------------
Manage passwords for batch testing. Passwords are never
shown in the operations log — only masked values appear.

SETTINGS
--------
File → Settings to configure:
  • Default username (usually "root")
  • Factory default IP for new cameras
  • Warning dialog preferences

KEYBOARD SHORTCUTS
------------------
Camera List:
  Delete    — Delete selected camera(s)
  Enter     — Edit selected camera
  Ctrl+A    — Select all

Discovered List:
  Enter     — Copy selected to Camera List
  Ctrl+A    — Select all

Log Tab:
  Right-click — Copy selection, Copy All, Clear

NEED MORE HELP?
---------------
Email: axisprogrammer@thelostping.net
""")
        t.config(state=tk.DISABLED)
        _center_on_parent(w, self.root, 700, 650)
    
    # ------------------------------------------------------------------
    # Update checking
    # ------------------------------------------------------------------
    def _fetch_latest_release(self, timeout=6):
        """Return (tag, body, html_url, installer_url, is_prerelease) of the
        most recent applicable release, or None.

        Channel-aware (v4.5.1+):
          - 'stable' (default): only tagged v* releases (GitHub /releases/latest).
          - 'beta':              the most recent release of ANY kind, including
                                 beta/** branch prereleases. If a stable is newer
                                 than any beta, stable wins.

        installer_url is the direct download URL of the Inno Setup installer
        asset; None if the release shipped only the bare exe."""
        channel = 'stable'
        try:
            channel = (self.settings.get('general', 'update_channel') or 'stable').strip().lower()
        except Exception:
            pass
        if channel not in ('stable', 'beta'):
            channel = 'stable'

        def _pick_installer(assets):
            for asset in (assets or []):
                name = (asset.get("name") or "").lower()
                if "setup" in name and name.endswith(".exe"):
                    return asset.get("browser_download_url")
            return None

        headers = {"User-Agent": f"CCTVIPToolkit/{APP_VERSION}",
                   "Accept": "application/vnd.github+json"}
        try:
            if channel == 'beta':
                # Fetch the recent-releases list and pick the most recent that
                # isn't a draft. Includes prereleases. Compare published_at to
                # find "most recent" rather than relying on order alone.
                req = urllib.request.Request(GITHUB_ALL_RELEASES_API, headers=headers)
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    rels = json.loads(resp.read().decode("utf-8"))
                if not isinstance(rels, list) or not rels:
                    return None
                rels = [r for r in rels if not r.get('draft')]
                if not rels:
                    return None
                rels.sort(key=lambda r: r.get('published_at') or '', reverse=True)
                data = rels[0]
            else:
                req = urllib.request.Request(GITHUB_LATEST_API, headers=headers)
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))

            tag = (data.get("tag_name") or "").lstrip("vV").strip()
            body = (data.get("body") or "").strip()
            url = data.get("html_url") or GITHUB_RELEASES_PAGE
            installer_url = _pick_installer(data.get("assets"))
            is_prerelease = bool(data.get("prerelease"))
            return tag, body, url, installer_url, is_prerelease
        except Exception:
            return None

    @staticmethod
    def _version_tuple(v):
        """Parse a release tag into a comparable tuple.

        Handles all of:
          '4.2'                          -> (4, 2)
          'v4.2.1'                       -> (4, 2, 1)
          '4.5.3-beta1'                  -> (4, 5, 3)
          'beta-v4.5.3-beta.8e1f789'     -> (4, 5, 3)   ← old CI prerelease tag
          'beta-v4.5.3b1.cf6583d'        -> (4, 5, 3)   ← new CI prerelease tag

        v4.5.3b? regression: the prior split-on-[.\\-+] approach broke on the
        new `<base>b<N>.<sha>` format because '3b1' has no delimiter between
        the patch digit and the 'b'. Result was (4, 5) instead of (4, 5, 3),
        which made the running 4.5.3 think it was AHEAD of any 4.5.3bN beta
        and report "up to date" without prompting. Fix: anchor at start and
        regex-extract the leading numeric major[.minor[.patch]] only — what
        comes after (b1 / -beta.sha / -rc1 / dev123 / ...) is build metadata,
        not version, and gets ignored at the tuple level. The string-equality
        check in check_for_update() distinguishes same-tuple-different-build
        cases."""
        s = (v or '').strip()
        s = re.sub(r'^(beta-|rc-|alpha-|preview-)', '', s, flags=re.I)
        s = s.lstrip('vV')
        m = re.match(r'^(\d+)(?:\.(\d+))?(?:\.(\d+))?', s)
        if not m:
            return (0,)
        return tuple(int(g) for g in m.groups() if g is not None)

    def check_for_update(self, silent=False):
        """Hit GitHub's latest-release API, compare tags. If newer available, show
        dialog with release notes + Download / Remind Later buttons. When silent=True,
        stay quiet if there's nothing new (used for the startup auto-check)."""
        result = self._fetch_latest_release()
        if not result:
            if not silent:
                messagebox.showwarning(
                    "Update Check Failed",
                    "Couldn't reach GitHub to check for updates.\n\n"
                    f"Running version: {APP_VERSION}\n\n"
                    f"You can check manually at:\n{GITHUB_RELEASES_PAGE}",
                )
            return
        latest_tag, body, url, installer_url, is_prerelease = result
        latest_tup = self._version_tuple(latest_tag)
        current_tup = self._version_tuple(APP_VERSION)

        # Normalize tags for exact-string comparison. CI injects the resolved
        # version into APP_VERSION at build time so a beta built from SHA
        # f84a9aa has APP_VERSION = "4.5.3-beta.f84a9aa" rather than "4.5.3".
        # That lets us distinguish two betas of the same base version: same
        # tuple, different SHA suffix → still "newer build available."
        def _norm_tag(s):
            s = (s or '').strip()
            s = re.sub(r'^(beta-|rc-|alpha-|preview-)', '', s, flags=re.I)
            return s.lstrip('vV')
        latest_norm = _norm_tag(latest_tag)
        current_norm = _norm_tag(APP_VERSION)

        # "Up to date" if EITHER:
        #   - latest tuple is strictly less than current (older release on the
        #     channel), OR
        #   - tuples equal AND normalized tags are identical (same exact
        #     build — most common after a successful update).
        # Any other case (different SHA suffix, different base version, etc.)
        # is treated as "newer available" so users on the beta channel see
        # incremental SHAs without false-positive loops.
        if latest_tup < current_tup or (latest_tup == current_tup and latest_norm == current_norm):
            if not silent:
                ch = (self.settings.get('general', 'update_channel') or 'stable').strip().lower()
                ch_label = 'beta' if ch == 'beta' else 'stable'
                messagebox.showinfo(
                    "You're Up to Date",
                    f"Running v{APP_VERSION} - latest on the {ch_label} channel is v{latest_tag}.\n\nYou're current.",
                )
            return

        # Newer version exists. If user already dismissed this specific version, stay silent.
        if silent and self.settings.get('general', 'last_dismissed_version') == latest_tag:
            return

        self._show_update_dialog(latest_tag, body, url, installer_url, is_prerelease=is_prerelease)

    def _show_update_dialog(self, latest_tag, body, url, installer_url=None, is_prerelease=False):
        """Toplevel showing version diff + release notes + action buttons."""
        w = tk.Toplevel(self.root)
        w.title("Update Available" + (" — beta" if is_prerelease else ""))
        w.transient(self.root)
        w.grab_set()

        title_text = f"New version: v{latest_tag}"
        if is_prerelease:
            title_text += "  (beta)"
        ttk.Label(w, text=title_text,
                  font=('Helvetica', 16, 'bold')).pack(pady=(18, 4))
        ttk.Label(w, text=f"You're on v{APP_VERSION}",
                  foreground='gray', font=('Helvetica', 10)).pack(pady=(0, 2))
        if is_prerelease:
            ttk.Label(w,
                text="Beta build — not a stable release. You opted in via Settings → Update channel.",
                foreground='#d97706', font=('Helvetica', 9)).pack(pady=(0, 8))

        notes_frame = ttk.LabelFrame(w, text="Release Notes", padding=8)
        notes_frame.pack(fill=tk.BOTH, expand=True, padx=18, pady=6)
        txt = scrolledtext.ScrolledText(notes_frame, wrap=tk.WORD, height=14,
                                        font=('Helvetica', 10))
        txt.pack(fill=tk.BOTH, expand=True)
        txt.insert('1.0', body if body else "(no release notes published)")
        txt.config(state=tk.DISABLED)

        btns = ttk.Frame(w)
        btns.pack(fill=tk.X, padx=18, pady=(6, 14))

        def open_browser_download():
            # Fallback path used when the release didn't publish an installer asset
            # (older releases only had the bare .exe). Routes through fieldtoolkit.com
            # tracker so upgrades count in analytics the same as fresh downloads.
            import webbrowser
            tracked_url = f"{FIELDTOOLKIT_DOWNLOAD_URL}&v=v{latest_tag}"
            webbrowser.open(tracked_url)

        def install_now():
            """Download the installer to a temp file, launch it detached, exit the app.
            The Inno installer handles the rest: if our exe is still in use it shows
            "Close apps to continue" via Restart Manager, then installs in place,
            then auto-relaunches us via the [Run] section in installer.iss."""
            if not installer_url:
                # Older release — fall back to browser download
                open_browser_download()
                w.destroy()
                return

            # Disable buttons and show progress
            for child in btns.winfo_children():
                try: child.config(state='disabled')
                except Exception: pass
            progress_label = ttk.Label(btns, text="Preparing download...", foreground='#7da7d9')
            progress_label.pack(side=tk.LEFT, padx=(12, 0))
            w.update_idletasks()

            import tempfile, subprocess
            try:
                # Download to %TEMP%\CCTVIPToolkit-Setup-vX.Y.Z.exe
                fname = f"CCTVIPToolkit-Setup-v{latest_tag}.exe"
                dest = os.path.join(tempfile.gettempdir(), fname)
                req = urllib.request.Request(installer_url,
                    headers={"User-Agent": f"CCTVIPToolkit/{APP_VERSION}"})
                with urllib.request.urlopen(req, timeout=30) as resp:
                    total = int(resp.headers.get('Content-Length') or 0)
                    downloaded = 0
                    with open(dest, 'wb') as fh:
                        while True:
                            chunk = resp.read(65536)
                            if not chunk: break
                            fh.write(chunk)
                            downloaded += len(chunk)
                            if total:
                                pct = int(downloaded * 100 / total)
                                progress_label.config(text=f"Downloading... {pct}% ({downloaded//1048576} / {total//1048576} MB)")
                                w.update_idletasks()
                progress_label.config(
                    text="Launching installer...\nWhen install finishes, open the toolkit from your Start Menu / Desktop shortcut.",
                    justify=tk.LEFT,
                )
                w.update_idletasks()

                # Detached launch so the installer survives our exit.
                # CREATE_NEW_PROCESS_GROUP + DETACHED_PROCESS = installer fully owns its lifecycle.
                CREATE_NEW_PROCESS_GROUP = 0x00000200
                DETACHED_PROCESS = 0x00000008
                subprocess.Popen(
                    [dest, "/SP-"],   # /SP- = skip the "this will install..." preamble
                    creationflags=CREATE_NEW_PROCESS_GROUP | DETACHED_PROCESS,
                    close_fds=True,
                )
                # Give the installer ~half a second to spawn before we exit so its
                # "scan for in-use files" begins after the OS has registered the new process.
                self.root.after(600, lambda: (self.root.destroy(), os._exit(0)))
            except Exception as e:
                progress_label.config(text=f"Failed: {e}", foreground='#ff6b6b')
                # Re-enable buttons so user can try again or fall back to browser
                for child in btns.winfo_children():
                    if isinstance(child, ttk.Button):
                        try: child.config(state='normal')
                        except Exception: pass

        def open_release_notes():
            import webbrowser
            webbrowser.open(url)

        def remind_later():
            self.settings.set('general', 'last_dismissed_version', latest_tag)
            w.destroy()

        # Primary action: in-app download + install (only if release has an installer asset)
        if installer_url:
            ttk.Button(btns, text=f"Install v{latest_tag} now", command=install_now).pack(side=tk.LEFT)
        else:
            ttk.Button(btns, text=f"Download v{latest_tag}", command=open_browser_download).pack(side=tk.LEFT)
        ttk.Button(btns, text="Release Notes on GitHub", command=open_release_notes).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(btns, text="Remind Me Later", command=remind_later).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(btns, text="Close", command=w.destroy).pack(side=tk.RIGHT)
        _center_on_parent(w, self.root, 640, 520)

    # ------------------------------------------------------------------
    # What's New (first launch of a new version)
    # ------------------------------------------------------------------
    WHATS_NEW = {
        "5.3.7": (
            "What's new in v5.3.7",
            [
                "\u2022 Step 5 (Operations): Next stays off until you pick what to do, like Program New Cameras. No more walking past it by accident.",
            ],
        ),
        "5.3.6": (
            "What's new in v5.3.6",
            [
                "\u2022 The camera's install number shows everywhere it names a camera: the big heading, PROGRAMMING, DONE, the unplug line and the log ('#15 C1.02.092').",
                "\u2022 The log says 'Waiting for camera #15 C1.02.092 (14 of 16 this run)', not a run counter that looked one off.",
                "\u2022 The DONE screen reads 'Just programmed #15 C1.02.092 - FLEXIDOME IP indoor 8000i - 10.206.195.16'.",
                "\u2022 Fixed: Bosch cameras now get their real model (e.g. FLEXIDOME IP indoor 8000i) on screen, in programmed_cameras.csv and on labels, not 'needs initial password'.",
            ],
        ),
        "5.3.5": (
            "What's new in v5.3.5",
            [
                "\u2022 NEW: print a DYMO label as each camera finishes. Turn it on in Operations or in the Tools \u25be menu, even in the middle of a run.",
                "\u2022 Each label shows the camera's number, IP and the model read from the camera itself.",
                "\u2022 The first label of a run waits for your OK. Say No and auto-print turns off.",
                "\u2022 Tools \u25be menu: Print DYMO labels for selected cameras.",
            ],
        ),
        "5.3.4": (
            "What's new in v5.3.4",
            [
                "\u2022 Fixed: the Bosch camera picture was black. The toolkit now waits for the camera to show a real picture after its restart (up to 25 seconds).",
            ],
        ),
        "5.3.3": (
            "What's new in v5.3.3",
            [
                "\u2022 The PLUG IN CAMERA screen shows the camera's number and model, e.g. 'Plug in: #6 COF.01.077 - Bosch ...'.",
                "\u2022 When your list has no model, it shows the model of the last camera programmed in this run.",
                "\u2022 The green DONE screen shows the camera's number and model too.",
            ],
        ),
        "5.3.2": (
            "What's new in v5.3.2",
            [
                "\u2022 Right-click cameras in the Camera List \u2192 Mark done / Mark not done. No more deleting a camera you programmed another way.",
                "\u2022 Fixed: Mark not done on one of two cameras with the same name no longer changes both.",
            ],
        ),
        "5.3.1": (
            "What's new in v5.3.1",
            [
                "\u2022 Print DYMO labels: right-click cameras in the Camera List \u2192 Print DYMO label. Each label shows the camera's number, IP and model.",
                "\u2022 Printing several labels starts with one, so you can check it before the rest print.",
                "\u2022 The programming password has an eye button to show or hide what you typed.",
                "\u2022 A camera that gets an address from any network's DHCP while the wizard waits is now found, not lost.",
                "\u2022 Once a minute while waiting, the wizard also looks for a brand-new camera of the brand you're programming.",
                "\u2022 Fixed: the quick network listen (L2 sniff) never started on newer installs.",
            ],
        ),
        "5.3.0": (
            "What's new in v5.3.0 — Switch Loading, hardened",
            [
                "• NEW Switch Port Map: read the switch (or find it) and see which camera is on which port.",
                "• The port decides the camera: MACs in your list are filled in from the switch ports.",
                "• Switch and Port columns from your sheet are kept, shown and editable.",
                "• Re-running a switch is safe: cameras already done are checked and skipped.",
                "• Up to 4 cameras finish in the background while the next one is programmed.",
                "• Older-firmware factory cameras no longer get called 'needs a reset'.",
                "• A camera that already has the job password is programmed, not reset.",
                "• A run that sees nothing new for 4 minutes stops and lists what is not done, with ports.",
                "• PoE-cycle a port from the map to make a stubborn camera announce itself.",
                "• Second-pass advice: where to move the PC so its own port's camera gets done.",
                "• One master list per run with every camera, done or not.",
                "• Only the job's logins are tried per camera, not the whole saved list.",
                "• Everything from the 5.2.1 beta (real Bosch programming) is included.",
            ],
        ),
        "5.2.1": (
            "What's new in v5.2.1",
            [
                "• Bosch cameras now program for real: password, name and new IP all checked on the camera.",
                "• Bosch factory reset actually resets the camera.",
                "• A brand-new Bosch sitting on the network is found and programmed without a reset prompt.",
                "• Auto-detect skips network ports with no cable.",
                "• The wizard can check a camera on its new IP even when that's a different subnet (it asks first).",
                "• Bosch and Hanwha jobs no longer grab Axis gear (like an Axis speaker) as the camera.",
                "• The temporary address the toolkit adds can now actually reach the camera.",
                "• After adding it, Step 2 checks it really works and tells you.",
                "• Step 2 says when a port has no cable, instead of 'different subnet'.",
                "• Step 6 shows the live programming progress right in the wizard.",
                "• 'Back to wizard' is now at the bottom right of every tools page.",
                "• When nothing is running, the status says NOT RUNNING instead of READY.",
                "• Double-click an extra user to edit it.",
            ],
        ),
        "5.2.0": (
            "What's new in v5.2.0",
            [
                "• Fixed Bosch discovery — picking Bosch now actually finds Bosch cameras.",
                "• Brand-new Bosch cameras show up instead of being skipped.",
                "• Discovered list only shows the brand you picked.",
                "• Scan Network searches your selected brand, not always Axis.",
                "• Brand now shown in the title bar.",
                "• Bosch: reboot and factory reset stop claiming success when the camera is unreachable.",
                "• Bosch: cameras that already have a password can be re-run.",
                "• Fixed a freeze after a failed factory default.",
                "• Fixed a temporary network address sticking permanently and breaking DHCP.",
                "• Fixed factory reset waiting at the wrong address for non-Axis brands.",
                "• One 'Back to wizard' button instead of two.",
                "• Setup and Operations now offer the same list of jobs.",
                "• Wrong camera model lets you skip that one instead of quitting the run.",
                "• Set hostname is on by default.",
            ],
        ),
        "5.1.1": (
            "What's new in v5.1.1",
            [
                "• THE TRAINING-DAY BUG, root-caused and fixed. The 'Link-local: FAILED — Run as Administrator' spam (2026-05-13 training session) was a misdiagnosis: the app was already elevated, and the real failure was Windows refusing to add 169.254.100.1 because it was still parked on a DIFFERENT interface — dock/USB re-enumeration shifts interface indexes between runs, and the pre-flight and wait-loop could disagree about which NIC to use. The one error message that would have said so was being discarded.",
                "• Link-local setup is now self-healing: if the address is stranded on another interface it's evicted and re-added on the right one; a just-removed address in tentative state gets a settle-and-retry; and if PowerShell's New-NetIPAddress still refuses, the toolkit falls back to netsh (the same mechanism the subnet sweep already uses successfully on the same NIC).",
                "• When link-local setup genuinely fails, the log now prints the REAL Windows error — 'Run as Administrator' is only claimed when the app actually isn't elevated.",
                "• No camera-side changes. Programming, Switch Loading, and the wizard are untouched.",
            ],
        ),
        "5.1.0": (
            "What's new in v5.1.0",
            [
                "• HEADLINE: NEW 'Switch Loading' button — plug all your cameras into a switch at once, hit the button, and the toolkit programs them in whatever order they're discovered, matching each by MAC to its CSV row. No more 'plug them in one at a time in the right order.'",
                "• The CSV must have a MAC column populated for every row. The Smart Import dialog already recognizes 'MAC' / 'MAC Address' / 'macaddress' headers, and the importer auto-detects MAC columns by value pattern.",
                "• How it works: discovery runs continuously; every time a camera appears on the wire, its MAC is checked against the loaded CSV. Known MAC → that row's config is programmed and the camera is moved to its new IP. Unknown MAC → silently skipped (no factory-reset, no programming). Idempotent — already-done cameras stay done across re-runs.",
                "• Works on sites with hundreds of pre-existing cameras already on the same subnet. The early MAC gate filters at discovery time, before any mutating action, so the 800 production cameras nobody asked you to touch are never touched.",
                "• NEW pipeline step #11: 'Confirm MAC at new IP matches CSV row'. After programming, the toolkit re-fetches the MAC from the camera at its new IP and verifies it equals the row's MAC. Catches any MAC↔IP slip — if two cameras accidentally got each other's configs, this step fails loud and marks both rows as failed.",
                "• The classic 'plug in one at a time' wizard is unchanged. Switch Loading is a separate button for the bulk case.",
            ],
        ),
        "5.0.1": (
            "What's new in v5.0.1",
            [
                "• Step 5 'Operations' no longer hides the bottom buttons on smaller screens or at 125% / 150% Windows scaling. The list now scrolls, so Factory Default and the rest of the Capture / Reset row are always reachable.",
                "• Step 2 'Interface' now refreshes the network adapter list every time you land on the step. Before, the list was captured once at app launch — if you minimized the toolkit, picked up a new IP (VPN, DHCP renew, plugged a new NIC in), and came back, the dropdown was stale until you closed and reopened the whole app. Now it always reflects what your PC has right now. (There's also a manual ↻ Refresh button next to the dropdown.)",
                "• NEW on Step 2: when the interface you picked can't reach the factory IP of the brand you chose in Step 1 (typical case: laptop on 10.0.0.x, programming an Axis camera at 192.168.0.90), the toolkit now tells you up-front and offers a one-click button to add a temporary same-subnet IP (like 192.168.0.89) to that NIC. No more discovering the gap during the wizard and having to back out. Cleanup runs automatically — same machinery as the existing Auto Multi-Home.",
            ],
        ),
        "5.0.0": (
            "What's new in v5.0.0",
            [
                "• MAJOR UX REWRITE: tabs are gone. The toolkit now opens to a linear, numbered Setup flow that walks you through Interface → DHCP → Brand → Camera List → Operations → Status — one decision per screen, the way a real job actually unfolds. No more 'do I need Discovered? what's Passwords for?' wandering.",
                "• The old session bar (interface + DHCP at the top) and the brand selector are now Setup Steps 1, 2, and 3 — inline where they belong instead of slapped on every screen.",
                "• 'Passwords' is renamed 'Users & Passwords' to reflect that the tab manages both the system-user accounts created during programming AND the saved password list used for auth attempts.",
                "• Power-user / one-off screens (Camera List editor, Discovered, Users & Passwords, Operations, Programming Status, Log & Results) are still there — reach them via the 'Tools ▾' menu in the top-right of the new header bar. Home button in the same header returns you to Setup any time.",
                "• Everything from v4.6 carries forward: the FW-aware set_network path (90s → 5s on FW 10.x), bundled DHCP MAC filter, wizard re-entry guard, ONVIF user CreateUsers/DeleteUsers fixes, instant camera-found via bundled DHCP lease state, MAC editor in the camera list. Two cameras programmed end-to-end in under two minutes in the last v4.6 field test.",
            ],
        ),
        "4.6.0": (
            "What's new in v4.6.0",
            [
                "• HEADLINE: FW 10.x cameras program in ~5 seconds instead of ~90. The set_network step now picks its path based on the camera's firmware — older firmware (anything before AXIS OS 12) skips the slow ONVIF SOAP route and uses VAPIX param.cgi directly, which is the same path the camera's own web UI uses and is dramatically faster on those cameras.",
                "• Why it was slow before: on FW 10.12.x, the camera's ONVIF SetNetworkDefaultGateway handler takes 60-90 seconds to commit network config to flash. The toolkit's 15-second read timeout fired three times during that one commit, retried, stacked ghost requests behind the in-flight one, and then SetNetworkInterfaces sat behind the queue. Net effect: ~90s of wait time per FW 10.x camera. FW 12 wasn't affected because its ONVIF service was rewritten to commit in ~1s.",
                "• Why VAPIX is fast on FW 10.x: the camera's web UI uses /axis-cgi/network_settings.cgi (and friends) which calls a different camera-side handler that writes the running config directly without the slow ONVIF validate-commit-restart pipeline. Browser opens to a freshly-defaulted FW 10.x camera in seconds. Now the toolkit gets the same speed.",
                "• Safety: VAPIX is 4 separate calls (DHCP=no, gateway, subnet, IP) instead of ONVIF's single atomic SOAP envelope. If the link drops between calls the camera could end up partially configured. On FW 10.x this is a fair trade for going from 90s to 5s — and ONVIF still runs as a fallback if VAPIX fails. FW 12 keeps the ONVIF-first path (fast and atomic, no trade-off).",
                "• If the wizard didn't capture the firmware version during discovery, set_network does a quick no-auth basicdeviceinfo.cgi probe (~50ms) to figure it out before picking the path.",
            ],
        ),
        "4.5.3": (
            "What's new in v4.5.3",
            [
                "• HEADLINE: Bundled DHCP server now ignores non-camera devices on the programming switch. Managed PoE switches with web UIs and other stray devices were grabbing the lease IP before the camera could, causing programming to falsely 'find' the wrong device and fail. The DHCP server now ACKs leases only to camera-vendor MACs (active brand's OUI) plus anything you whitelist.",
                "• NEW: MAC whitelist setting in Configure DHCP… → Whitelist. Drop in any specific full MACs you want allowed (rebadged cameras, test rigs). Format: B8:A4:4F:8B:F3:BB or any common form, one per line.",
                "• NEW: Wait-loop now verifies the MAC of whatever holds the lease IP before declaring 'Camera found.' Stops the 'try to factory-reset a network switch' false-positive cold.",
                "• Wizard refuses to start with Auto multi-home enabled but no specific interface picked in the top bar. Previously it would silently 'skip multi-home' and the post-program verify would time out — now you get a clear modal at toggle-time AND at run-start so the run isn't doomed before it begins.",
                "• Bundled DHCP no longer fails with cryptic 'WinError 10049' when the dropdown's stored IP is stale. The toolkit now re-resolves the interface's current IPv4 by InterfaceIndex at server-start time, and surfaces a friendly message if the NIC has no IPv4 (instead of the raw Windows socket error).",
                "• FIX: Cancelling a wizard mid-run now removes auto-multihome IP addresses from the NIC immediately. Previously only successful runs cleaned up; cancelled runs left orphan IPs on the NIC until the toolkit was restarted.",
                "• FIX: Beta-channel update prompt false-positive. The version parser was misreading CI prerelease tags like 'beta-v4.5.3-beta.8e1f789' as '(5,3,8)' instead of '(4,5,3)', making the running build think a newer beta of its own version was available — loop. Now correctly stops at the first non-numeric chunk.",
                "• FIX: Taskbar icon now matches the file/EXE icon (both lens-style branding). app.ico had drifted to an older tray-with-camera asset while logo.ico was updated to the lens; runtime taskbar icon was loading the stale one. ALSO switched the runtime loader from iconbitmap to iconphoto via PIL — Tk's iconbitmap silently falls back to the default feather on PNG-encoded ICO entries (which ours are), and the previous bare except:pass was hiding the symptom.",
                "• FIX: Documents folder location now honors Windows User Shell Folders redirection. If your Documents is redirected (Nextcloud, OneDrive, Dropbox), the toolkit's CSVs / wizard logs / screenshots were quietly going to the legacy default profile path. Now reads the canonical Documents location from the registry, AND auto-migrates existing data from the legacy path on first launch (originals kept as a backup).",
                "• Misleading 'bailing this slot' log line softened to 'skipping this attempt and continuing to wait' — the wait-loop already had a 30s pause + retry under the hood, but the message made it sound permanent.",
            ],
        ),
        "4.5.2": (
            "What's new in v4.5.2",
            [
                "• New 'Update Channel' setting in Settings → Update Channel. Pick 'Stable releases only' (the default) or 'Beta + stable' to also receive beta builds for early access to fixes being tested in the field.",
                "• Beta updates show a clear 'beta' label in the update prompt so you always know what kind of build you're about to install. Switch back to Stable any time and the toolkit goes back to tagged releases only.",
            ],
        ),
        "4.5.1": (
            "What's new in v4.5.1",
            [
                "• Programming screen now reads from across the room. Bigger banner, bigger camera name, bigger 'plug in / programming / done' callout.",
                "• When a camera finishes, the green ✓ DONE flashes large and stays up for a few seconds before the next 'plug in camera' message. No more glancing back at the screen and missing whether the previous one worked.",
                "• Cameras that took a moment to finish setting up before the toolkit tried to assign them an IP — fixed. The toolkit now gives the camera a beat to catch its breath, and retries automatically if the camera is briefly busy.",
                "• Smarter detection of which cameras really need a factory reset and which are already clean. Old check would sometimes claim a camera was clean when it wasn't, then get stuck. New check is honest about it.",
                "• Reusing a camera that already has a password? If the password you typed in matches what's on the camera, the toolkit just changes it to the new one — no factory reset needed.",
                "• If the toolkit gets stuck logging in during programming, it now tries one auto-rescue: factory-reset with the password you provided, wait for the camera to come back, and pick up where it left off. You don't have to do anything.",
                "• If you've already factory-reset a camera by hand and put it back on the bench, the toolkit recognizes that and stops nagging you for the old password. New 'Already factory-reset' button on the password prompt for the older cameras that don't auto-detect.",
                "• Stuck-camera retry spam — fixed. If the same camera fails factory-reset twice in a row, the toolkit now stops hammering it, prints clear instructions to paperclip-reset it, and waits quietly for 30 seconds. No more 30-times-in-a-row 'wrong existing password' messages while you're already trying to physically reset the camera.",
                "• The big green ✓ DONE banner now stays on the screen until you actually unplug the just-programmed camera. As soon as the toolkit sees the camera disappear from the network, the screen flips to PLUG IN CAMERA for the next one. No more guessing whether the previous camera finished — the banner waits for you, not the other way around.",
                "• ONVIF cleanup at the end of programming retries automatically if the camera is briefly busy. Stops the cosmetic 'leftover ONVIF account' warning that used to show up on a few percent of cameras even though the camera itself was fine.",
                "• Net effect: plug in, click Program, and the toolkit handles the awkward middle states (reused cameras, stale passwords, slow cameras) without bouncing back to you.",
            ],
        ),
        "4.5.0": (
            "What's new in v4.5.0",
            [
                "• HEADLINE: 'Plug in, click Program, camera IS here, defaulting to HERE.' The programming wizard now hunts down previously-configured cameras autonomously and brings them back to programmable state — no manual factory-resets, no manual IP arithmetic, no per-tech-PC network gymnastics.",
                "• NEW: Two-stage pre-flight at wizard start. Stage 1 (smart): mDNS at link-local → no-auth probe → walk saved passwords (per-MAC cache means subsequent runs are instant) → ask the camera its real configured IP via param.cgi Network → auto-alias just that /24 on the selected NIC. One alias, one camera, exact subnet. Stage 2 (sweep, fallback): six common deployment /24s ARP-probed for cameras smart-pass missed (HTTP-dead at link-local cases). Per-camera factory-reset prompt; walks pwd list with inline 'Provide camera password' prompt if the saved walk fails.",
                "• NEW: Tools → Find Camera Anywhere… A manual one-off version of the same wide-net discovery, with per-result actions (Open Web UI, Factory Default…, Copy IP).",
                "• NEW: Auto-route to discovered cameras on unknown subnets — the wizard's mDNS Phase 3 fallback now offers (per-camera, with consent) to add a same-subnet alias when discovery surfaces a camera at a previously-configured static IP outside any of your NICs' subnets.",
                "• NEW: Per-MAC password cache (CONFIG_DIR/password_cache.json). First successful auth on a camera saves the working pwd; subsequent factory-resets on the same camera (or any camera using the same root pwd) skip the 800-entry walk and authenticate in one HTTP roundtrip.",
                "• NEW: Wizard auto-saves chosen password to the Passwords list at run start. Closes the partial-failure trap where create_initial_user succeeded but set_network failed — the new pwd was on the camera but not in the toolkit's saved list, so retries couldn't authenticate.",
                "• NEW: Wait-loop heartbeat every 15s with elapsed time + active discovery modes + 'plug in / reboot to trigger fresh DHCP DISCOVER' hint. No more silent 30-60s stretches that look frozen.",
                "• NEW: set_network diagnostic logging. Every leg (ONVIF gw / SetNetworkInterfaces / VAPIX DHCP/router/subnet/IP) writes status code + body snippet to the wizard log, so when set_network fails on quirky firmware we can see exactly which call rejected what.",
                "• NEW: atexit cleanup. Aliases added during a run are removed on app close even if the wizard didn't finish. Combined with the existing wizard-end cleanup and next-launch crash-recovery, NIC pollution is now bounded by the duration of a wizard step at worst.",
                "• NEW: Pre-flight chain log lines around the factory-reset prompt. You see explicitly: located via smart/sweep pass → authenticated → factory_reset sent → awaiting reboot → step 1/N programming → … so you always know which stage of the chain a camera is in.",
                "• Find Anywhere dialog: opens centered on the toolkit's parent window (not monitor 1), description re-wraps cleanly when resized.",
                "• start_factory_default_wizard accepts an optional prefill_ip (for the Find Anywhere → Factory Default handoff).",
                "• All temp aliases register in multihome_state.json — same machinery as v4.3 Auto Multi-Home — so cleanup is automatic at wizard end + at app close + crash-resilient on next launch.",
                "• Cooked over a long real-world reuse session 2026-05-04/05 against a P3265-LV with a hardcoded 10.0.0.26 from a prior site, on a programming NIC with no 10.0.0.x address. Beta1 → beta10 iteration log lives in the cctv_ip_toolkit Gitea repo.",
            ],
        ),
        "4.4.7": (
            "What's new in v4.4.7",
            [
                "• NEW: Auto-route to discovered cameras on unknown subnets. When mDNS surfaces a camera at a previously-configured static IP that's not on any of your NICs (e.g. camera advertises 10.0.0.26 but your programming NIC is on 192.168.0.0/24), the toolkit now offers — per-camera, with explicit consent — to add a temporary same-subnet alias so the wizard can actually talk to it. Closes the 'discovered but unreachable' gap that previously made the toolkit silently skip such cameras during the 'Waiting for camera...' loop.",
                "• Aliases added this way are tracked in the same multihome_state.json as the existing Auto Multi-Home flow, so cleanup runs automatically at wizard end and crash-resilient cleanup happens on next launch.",
                "• Requires admin (same as Auto Multi-Home). When not elevated, the toolkit logs a clear message instead of silently failing.",
            ],
        ),
        "4.4.6": (
            "What's new in v4.4.6",
            [
                "• REVERT: v4.4.5's 3-second-delay auto-relaunch (`cmd /c \"timeout 3 && start <exe>\"`) still hit the PyInstaller DLL-load race during the in-app update download → install → relaunch flow. The 3s window wasn't always enough on slower disks / antivirus-active systems.",
                "• Auto-launch dropped again — installer now ends with the standard 'Setup complete' page. Open the toolkit from your Start Menu / Desktop shortcut after install (same as v4.4.4 behavior).",
                "• In-app updater download progress + 'launch installer' flow unchanged; the only difference is the final 'click Start Menu' step instead of waiting for auto-relaunch.",
            ],
        ),
        "4.4.5": (
            "What's new in v4.4.5",
            [
                "• Installer now auto-launches the toolkit after install via a 3-second delay launcher (`cmd /c \"timeout 3 && start <exe>\"`). The delay lets Windows release file locks on the freshly-extracted PyInstaller temp dir, fixing the v4.4.0 'Failed to load Python DLL' race that forced auto-relaunch to be dropped in v4.4.4.",
                "• In-app update flow now ends with the new version launching automatically — no manual click on the Start Menu shortcut after install.",
                "• Standard Inno 'Launch CCTVIPToolkit' checkbox on the Setup Complete page is back, ticked by default.",
            ],
        ),
        "4.4.4": (
            "What's new in v4.4.4",
            [
                "• FIX: Taskbar icon was reverting to the generic Tk feather on CI builds. The PyInstaller .spec was bundling logo.ico (the file/EXE icon) but not app.ico (the runtime taskbar icon the code actually loads at startup). Both are now bundled.",
                "• FIX: Add User row at the bottom of the Passwords tab was clipped on default window heights — the new Import-from-file section in v4.4.3 was eating too much vertical space. Compacted to a single button so the Additional Users controls are fully visible again.",
                "• FIX: In-app update flow occasionally died with 'Failed to load Python DLL' (PyInstaller bootloader race when Inno's auto-relaunch fired before the OS released file locks on the freshly-extracted temp dir). Auto-relaunch dropped — installer now ends with the standard 'Setup complete' page; you launch the new version once from your Start Menu / Desktop shortcut.",
            ],
        ),
        "4.4.3": (
            "What's new in v4.4.3",
            [
                "• NEW: Passwords tab → 'Import from file…' button. Accepts .txt, .csv, .tsv, .md, .list (and 'all files').",
                "• Markdown handling: extracts passwords from inside ``` fenced code blocks. Headers, prose, and instructions outside the fences are ignored. Multiple code blocks combine.",
                "• Plain text / CSV: one password per line, blank lines and # comments skipped, CSV first non-empty column wins.",
                "• Reports counts on import: \"Imported N new (X already in your list).\"",
            ],
        ),
        "4.4.2": (
            "What's new in v4.4.2",
            [
                "• First release built and published by GitHub Actions CI. Same app code as v4.4.1 — the change is in how releases are produced.",
                "• Tag push v* on the repo now triggers a windows-latest runner that installs Python + Inno Setup, runs PyInstaller + ISCC, and attaches all artifacts to the GitHub release. No more laptop-only builds.",
                "• Beta builds: push to a beta/** branch and CI publishes a prerelease.",
                "• SignPath Foundation integration block is ready to enable in the workflow once the application is approved.",
            ],
        ),
        "4.4.1": (
            "What's new in v4.4.1",
            [
                "• FIX: Installer's post-install \"Launch CCTVIPToolkit\" option failed with CreateProcess code 740 (\"The requested operation requires elevation\") because the app's manifest requires admin (for bundled DHCP + static IP) but Inno's [Run] entry was launching in user context. Added shellexec flag so ShellExecute is used — Windows shows a UAC prompt and the app actually launches.",
                "• No code changes to the toolkit itself; v4.4.1 is purely an installer fix.",
            ],
        ),
        "4.4.0": (
            "What's new in v4.4.0",
            [
                "• NEW: Inno Setup installer ships alongside the bare .exe. CCTVIPToolkit-Setup-vX.Y.Z.exe puts the toolkit in Program Files (or %LocalAppData%\\Programs without admin), creates a Start Menu shortcut, optional Desktop shortcut, and registers an uninstaller in Add/Remove Programs.",
                "• NEW: One-click in-app update. When a newer release is published, the Update Available dialog now offers 'Install vX.Y.Z now' as the primary action — downloads the installer to %TEMP% with inline progress, launches it detached, exits cleanly. Inno's Restart Manager handles the close-and-replace if the timing is tight.",
                "• Update flow auto-relaunches the app post-install (Inno RestartApplications=yes + [Run] entry).",
                "• Bare .exe download path still available via the existing 'Download' button when a release was published without the installer asset (older releases).",
                "• Stable AppId GUID across all installer versions: every future installer detects prior installs and upgrades in place, preserving install location + user choices (desktop shortcut, etc.).",
                "• build.bat now produces both artifacts in dist/. Auto-installs Inno Setup via winget if missing.",
            ],
        ),
        "4.3.0": (
            "What's new in v4.3.0",
            [
                "• Session-level Interface + DHCP Server controls at the top of the main window — declared once, applies to every wizard. No more per-wizard interface picker.",
                "• Bundled DHCP server (advanced, opt-in): hands a single fixed lease IP to whatever camera plugs in, so the wizard hits a deterministic address every time. Pre-flight DHCPDISCOVER probe refuses to start if existing DHCP is already serving the chosen interface; typed-confirmation gate prevents accidental rogue DHCP on customer/home LANs. Auto-stops on app close.",
                "• Configure DHCP… dialog: lease IP, subnet mask, gateway, DNS, lease seconds. Hot-restart prompt when changed mid-session.",
                "• Factory-reset rendezvous via DHCP: when the bundled server is on, the post-reset wait polls the lease IP first. Camera lands deterministically — no mDNS guessing.",
                "• Two-phase factory_reset wait: Phase A confirms the camera actually went offline before declaring reset complete (fixes the 'every event in the same second' false-positive where ICMP responded for several seconds before reboot kicked in). Phase B re-discovers via DHCP lease → old IP → factory IP → mDNS, in that order.",
                "• Skip factory_reset when the camera is already factory-clean. No more bailing on a freshly-reset camera because the 'existing password' is now invalid.",
                "• HTTP-confirmed factory IP discovery: ICMP alone no longer counts. The toolkit requires basicdeviceinfo.cgi to actually respond with model/firmware before declaring 'Camera found at factory IP X'. Fixes the boot-blip ghost where a camera ICMP-responds at 192.168.0.90 for a few seconds during reboot before settling on its real address.",
                "• create_initial_user FW 10.x compatibility: older Axis firmware requires HTTP Digest auth even on factory cams (the auth header itself triggers user creation). On a 401 from open pwdgrp.cgi, retries with HTTPDigestAuth(root, password). FW 11+ open-auth path still tried first.",
                "• MAC freshness gate falls back to ARP when probe_unrestricted returns no MAC (older firmware doesn't expose SerialNumber via basicdeviceinfo). First-iteration short-circuit when seen_macs is empty — nothing to be stale against.",
                "• Right-click context menu on the Camera List: Edit, Reset status (selected), Factory default this camera, Delete. Selection-aware menu items.",
                "• Wizard keyboard polish: Enter advances to next step (skips inside multi-line Text widgets), Alt+Left/Right for back/forward, focus moves to Start Programming button on the review step so Enter ships it.",
                "• Multi-monitor dialog placement fixed: every popup (wizard, ContinueDialog, LLDP, scan progress, settings, update notice, etc.) now centers on the parent window's actual monitor instead of snapping back to monitor 1. Helper now clamps to virtual desktop bounds (winfo_vroot*) instead of primary-monitor-only winfo_screen*.",
                "• Taskbar icon fix: AppUserModelID set before Tk init so Windows shows app.ico in the taskbar instead of the generic Tk feather.",
                "• Wizard 'Set network hostname automatically' default flipped to OFF (you can still tick it per-run). The auto-default created confusing hostnames for techs not expecting it.",
                "• mDNS hostname no longer matched as model: 'axis-<mac>.local' was lighting up an over-broad AXIS-anywhere regex and getting written into the model field. Now requires real product strings (e.g. 'AXIS P3268-LV').",
                "• create_initial_user diagnostic: on failure, the wizard log now includes [debug] HTTP status + content-type + first 300 chars of body, so unknown-firmware failures surface what the camera is actually returning.",
            ],
        ),
        "4.2.8": (
            "What's new in v4.2.8",
            [
                "• Critical bug fix: after a successful programming, if the user hadn't yet unplugged the previous camera (still on factory IP), the toolkit would IMMEDIATELY try to program the next slot onto that same camera — auth would fail, the network step would appear to succeed but actually do nothing useful, and the script would bail with PROGRAMMING COMPLETE: 1 succeeded.",
                "• Root cause #1: ARP query (the seen_macs check from v4.2.7) returned None because arp_unpin had cleared the static entry and the OS dynamic ARP cache had aged out — bypassing the seen_macs guard entirely.",
                "• Root cause #2: even with ARP working, there was no positive 'wait for previous camera to leave' before next discovery.",
                "• Fix #1: get_mac_from_arp now actively pings the IP first to force ARP resolution, and retries up to 3 times. ARP-based detection is reliable again.",
                "• Fix #2: after every successful camera completion, the toolkit now waits for the factory IP to become unreachable before starting the next discovery. Logs a heartbeat every 30 seconds during the wait. Cancel-aware. Applied to BOTH the named-list flow and the unprogrammed-cameras flow (with continue-dialog confirmation).",
                "• Net effect: even if you click \"continue\" on the dialog before unplugging the camera, the toolkit will not advance until the previous camera is physically gone from factory IP.",
            ],
        ),
        "4.2.7": (
            "What's new in v4.2.7",
            [
                "• Bug fix: when a previously-programmed camera was still rebooting on the factory IP, the toolkit appeared to flash through cameras every 3 seconds (\"Waiting for camera 17: KBW-005\" incrementing rapidly even though only one camera had been done).",
                "• Root cause: the \"already programmed, waiting for reboot\" branch was bouncing back to the outer loop, which re-printed the banner and bumped the camera counter on every retry.",
                "• Fix: the wait now happens IN PLACE — the toolkit silently waits for the old camera to leave the factory IP (with a heartbeat log every 30s), then re-enters discovery for the SAME slot. The camera number stays accurate.",
                "• Same fix applied to both the auto-name-from-list flow and the unprogrammed-cameras flow.",
            ],
        ),
        "4.2.6": (
            "What's new in v4.2.6",
            [
                "• Update dialog: 'Download' button now pulls the new EXE directly from fieldtoolkit.com instead of routing you to the GitHub release page.",
                "• 'Release Notes on GitHub' added as a separate button so you can read the changelog without grabbing the EXE.",
                "• Internal: source file renamed to cctv_toolkit.py to match the multi-brand reality (Axis + Bosch + Hanwha). No effect on the app or your data.",
            ],
        ),
        "4.2.4": (
            "What's new in v4.2.4",
            [
                "• Heavy comment pass on the vendor protocol code (Axis, Bosch, Hanwha).",
                "• Field-tech context, vendor-quirk notes, and the why-it's-written-this-way is now in the source for anyone reading the public mirror.",
                "• Zero functional changes — same app, same APIs, same workflow.",
            ],
        ),
        "4.2.3": (
            "What's new in v4.2.3",
            [
                "• New canonical home: https://fieldtoolkit.com (was cctv.thelostping.net).",
                "• The old URL still works — it 301 redirects to fieldtoolkit.com.",
                "• No functional app changes from 4.2.2.",
            ],
        ),
        "4.2.2": (
            "What's new in v4.2.2",
            [
                "• New app icon — cleaner, more professional mark.",
                "• No functional changes from 4.2.1.",
            ],
        ),
        "4.2.1": (
            "What's new in v4.2.1",
            [
                "• Patch release: corrects a stray release-note bullet that mentioned an unrelated project.",
                "• Same functionality as v4.2 otherwise.",
            ],
        ),
        "4.2": (
            "What's new in v4.2",
            [
                "• Built-in update checker — Help menu + silent check on startup.",
                "• First-launch \"What's New\" popup (this dialog) so version bumps don't sneak past you.",
                "• Data split in v4.1 carried forward: config in %APPDATA%, exports in Documents.",
                "• Triplett Android integration stays dormant -- placeholder in the UI, code preserved for future re-enable.",
            ],
        ),
        "4.1": (
            "What's new in v4.1",
            [
                "• Config moved to %APPDATA%\\CCTVIPToolkit\\ so upgrades never wipe your password list or camera list.",
                "• Exports moved to Documents\\CCTV Toolkit (user-configurable in Settings).",
                "• File menu: Open Export Folder + Open Config Folder replace the old Open Data Folder.",
                "• One-time migration copies any legacy ./data/ next to the .exe into both new locations, leaves the original as a safety net.",
                "• Triplett Android integration UI hidden pending a future release (code kept intact).",
            ],
        ),
    }

    def show_whats_new(self, version=None):
        """Show the release notes for a specific version (default: current APP_VERSION).
        Called automatically on first launch of a new version; also available from Help menu."""
        v = version or APP_VERSION
        # Beta builds run as e.g. "5.2.1b1.997e304" — fall back to "5.2.1".
        entry = (self.WHATS_NEW.get(v)
                 or self.WHATS_NEW.get('.'.join(str(n) for n in self._version_tuple(v))))
        if not entry:
            messagebox.showinfo("What's New",
                                f"No local release notes for v{v}.\n\nFull changelog on GitHub:\n{GITHUB_RELEASES_PAGE}")
            return
        title, bullets = entry
        messagebox.showinfo(title, "\n".join(bullets) + f"\n\nFull changelog: {GITHUB_RELEASES_PAGE}")

    def show_about(self):
        messagebox.showinfo("About", f"""CCTV IP Toolkit v{APP_VERSION}

Created by Brian Preston

Features:
• Auto-discover cameras on network (Axis, Bosch)
• Program new cameras (IP, user, hostname, DHCP)
• Update cameras (IP, hostname, DHCP changes)
• Smart CSV import with auto-detection
• Batch ping, image capture, password testing
• Background rescanning every 90 seconds
• Timestamped image snapshots

https://buymeacoffee.com/thelostping""")
    
    def show_lldp_discovery(self):
        LldpDiscoveryDialog(self.root)

    def show_settings(self):
        w = tk.Toplevel(self.root)
        w.title("Settings")
        w.transient(self.root)
        w.grab_set()
        
        # Scrollable interior
        canvas = tk.Canvas(w, highlightthickness=0)
        scrollbar = ttk.Scrollbar(w, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        frame = ttk.Frame(canvas, padding="25")
        canvas.create_window((0, 0), window=frame, anchor='nw')
        frame.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind_all('<MouseWheel>', lambda e: canvas.yview_scroll(-1 * (e.delta // 120), 'units'))
        
        ttk.Label(frame, text="Settings", font=('Helvetica', 18, 'bold')).pack(pady=(0, 20))
        
        # Defaults section
        defaults_frame = ttk.LabelFrame(frame, text="Default Values", padding="15")
        defaults_frame.pack(fill=tk.X, pady=(0, 15))
        
        settings_entries = {}
        defaults = [
            ('Username:', 'username'),
        ]
        
        for i, (label, key) in enumerate(defaults):
            ttk.Label(defaults_frame, text=label, font=('Helvetica', 10)).grid(row=i, column=0, sticky='w', pady=5)
            entry = ttk.Entry(defaults_frame, width=25, font=('Helvetica', 10))
            entry.insert(0, self.settings.get('general', key))
            entry.grid(row=i, column=1, sticky='w', padx=(15, 0), pady=5)
            settings_entries[key] = entry
        
        # Export folder section
        export_frame = ttk.LabelFrame(frame, text="Export Folder (CSVs, screenshots, FTP pulls)", padding="15")
        export_frame.pack(fill=tk.X, pady=(0, 15))

        current_export = self.settings.get('general', 'export_dir') or str(_default_export_dir())
        export_var = tk.StringVar(value=current_export)
        export_row = ttk.Frame(export_frame)
        export_row.pack(fill=tk.X)
        export_entry = ttk.Entry(export_row, textvariable=export_var, font=('Helvetica', 10))
        export_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)

        def pick_export_dir():
            chosen = filedialog.askdirectory(
                parent=w,
                title="Choose export folder",
                initialdir=export_var.get() or str(Path.home()),
            )
            if chosen:
                export_var.set(chosen)
        ttk.Button(export_row, text="Browse…", command=pick_export_dir).pack(side=tk.LEFT, padx=(8, 0))

        def reset_export_dir():
            export_var.set(str(_default_export_dir()))
        ttk.Button(export_row, text="Reset", command=reset_export_dir).pack(side=tk.LEFT, padx=(4, 0))

        ttk.Label(export_frame,
                  text="Config (passwords, camera list, settings) always stays in your user profile and survives upgrades.",
                  foreground='gray', font=('Helvetica', 9), wraplength=540, justify=tk.LEFT).pack(anchor=tk.W, pady=(8, 0))

        # Warnings section
        warnings_frame = ttk.LabelFrame(frame, text="Show Warnings", padding="15")
        warnings_frame.pack(fill=tk.X, pady=(0, 15))

        warning_vars = {}
        warnings = [
            ('show_incomplete_camera_warning', 'Incomplete camera data warning'),
            ('show_batch_test_explanation', 'Batch test explanation'),
            ('show_programming_intro', 'Programming introduction'),
        ]

        for key, label in warnings:
            var = tk.BooleanVar(value=self.settings.get_bool('warnings', key))
            ttk.Checkbutton(warnings_frame, text=label, variable=var).pack(anchor=tk.W, pady=3)
            warning_vars[key] = var

        # Switch Loading limits (v5.3.0)
        sl_frame = ttk.LabelFrame(frame, text="Switch Loading", padding="15")
        sl_frame.pack(fill=tk.X, pady=(0, 15))
        sl_fields = [
            ('Cameras finishing at once:', 'sl_parallel_verify', "how many cameras wait for their new IP in the background while the next one is programmed (4 is a good number)"),
            ('Stop after this many idle seconds:', 'sl_idle_exit_s', "a run that has found nothing new for this long ends with a list of what is not done (0 = never)"),
            ('Logins to try per camera:', 'sl_max_logins', "the job's password plus the first N saved passwords; a camera that takes none gets a factory reset, not a dictionary walk (0 = the whole list)"),
        ]
        for i, (label, key, hint) in enumerate(sl_fields):
            ttk.Label(sl_frame, text=label, font=('Helvetica', 10)).grid(row=i, column=0, sticky='w', pady=4)
            entry = ttk.Entry(sl_frame, width=8, font=('Helvetica', 10))
            entry.insert(0, self.settings.get('general', key))
            entry.grid(row=i, column=1, sticky='w', padx=(15, 10), pady=4)
            ttk.Label(sl_frame, text=hint, foreground='gray', font=('Helvetica', 9), wraplength=380,
                      justify=tk.LEFT).grid(row=i, column=2, sticky='w')
            settings_entries[key] = entry

        # Update channel section (v4.5.1+)
        update_frame = ttk.LabelFrame(frame, text="Update Channel", padding="15")
        update_frame.pack(fill=tk.X, pady=(0, 15))

        current_channel = (self.settings.get('general', 'update_channel') or 'stable').strip().lower()
        if current_channel not in ('stable', 'beta'):
            current_channel = 'stable'
        channel_var = tk.StringVar(value=current_channel)
        ttk.Radiobutton(update_frame, text="Stable releases only (recommended)",
                        variable=channel_var, value='stable').pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(update_frame, text="Beta + stable (early access to new features and fixes)",
                        variable=channel_var, value='beta').pack(anchor=tk.W, pady=2)
        ttk.Label(update_frame,
                  text="Beta builds are pushed automatically when fixes are being tested in the field. "
                       "They may be less polished than stable releases. The auto-update prompt clearly labels each build.",
                  foreground='gray', font=('Helvetica', 9), wraplength=540, justify=tk.LEFT).pack(anchor=tk.W, pady=(8, 0))

        # Save button
        def save_settings():
            for key, entry in settings_entries.items():
                self.settings.set('general', key, entry.get())
            for key, var in warning_vars.items():
                self.settings.set('warnings', key, str(var.get()).lower())
            # Update channel
            new_channel = channel_var.get()
            if new_channel != current_channel:
                # Clear last_dismissed_version so the user immediately sees a beta
                # offer if one is newer than current; otherwise the stale dismiss
                # would suppress it.
                self.settings.set('general', 'last_dismissed_version', '')
            self.settings.set('general', 'update_channel', new_channel)
            # Export dir: blank = default
            new_export = (export_var.get() or '').strip()
            default_export = str(_default_export_dir())
            persisted = '' if (not new_export or new_export == default_export) else new_export
            self.settings.set('general', 'export_dir', persisted)
            self.settings.apply_export_dir()
            w.destroy()
            messagebox.showinfo("Saved", f"Settings saved.\n\nExport folder: {EXPORT_DIR}")
        
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text="💾 Save Settings", command=save_settings).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancel", command=w.destroy).pack(side=tk.LEFT, padx=5)
        _center_on_parent(w, self.root, 680, 720)

    def open_export_folder(self):
        """Open the folder where CSVs, screenshots, and FTP pulls land."""
        EXPORT_DIR.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(EXPORT_DIR))
        except AttributeError:
            import subprocess
            subprocess.Popen(['xdg-open' if sys.platform.startswith('linux') else 'open', str(EXPORT_DIR)])

    def open_config_folder(self):
        """Open the private folder with saved passwords, camera list, and settings."""
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(CONFIG_DIR))
        except AttributeError:
            import subprocess
            subprocess.Popen(['xdg-open' if sys.platform.startswith('linux') else 'open', str(CONFIG_DIR)])
    
    # ========================================================================
    # OPERATION WIZARDS
    # ========================================================================
    def validate_cameras_for_programming(self):
        """Check if camera list is ready for programming"""
        cameras = self.camera_data.get_valid_for_programming()
        if not cameras:
            all_cams = self.camera_data.get_all()
            if not all_cams:
                messagebox.showwarning("No Cameras", 
                    "Your camera list is empty!\n\n"
                    "Go to the 'Camera List' tab and add cameras first.\n\n"
                    "Each camera needs:\n"
                    "• Camera Name\n"
                    "• IP Address\n"
                    "• Gateway\n"
                    "• Subnet Mask")
                self.notebook.select(self.cameras_tab)  # Switch to camera list tab
                return None
            else:
                # Have cameras but none valid
                incomplete = [c['name'] for c in all_cams if not c.get('gateway') or not c.get('subnet')]
                if incomplete:
                    messagebox.showwarning("Incomplete Data",
                        f"These cameras are missing Gateway or Subnet:\n\n"
                        f"{', '.join(incomplete[:5])}{'...' if len(incomplete) > 5 else ''}\n\n"
                        "Programming requires:\n"
                        "• IP Address\n"
                        "• Gateway\n"
                        "• Subnet Mask\n\n"
                        "Please edit these cameras in the Camera List tab.")
                    self.notebook.select(self.cameras_tab)
                    return None
                
                processed = [c['name'] for c in all_cams if c.get('processed')]
                if processed:
                    if messagebox.askyesno("All Processed",
                        "All cameras are marked as processed.\n\n"
                        "Would you like to clear the processed flags\n"
                        "and program them again?"):
                        self.reset_status()
                        return self.camera_data.get_valid_for_programming()
                return None
        return cameras
    
    def validate_cameras_for_basic_ops(self):
        """Check if camera list has basic data for ping/capture/etc"""
        cameras = self.camera_data.get_valid_for_basic_ops()
        if not cameras:
            messagebox.showwarning("No Cameras",
                "Your camera list is empty or has no valid IPs!\n\n"
                "Go to the 'Camera List' tab and add cameras.\n\n"
                "At minimum, each camera needs:\n"
                "• Camera Name\n"
                "• IP Address")
            self.notebook.select(self.cameras_tab)
            return None
        return cameras
    
    def start_program_wizard_classic(self):
        """Classic programming flow — original combined-options dialog + log-only UI."""
        # v4.6.0b6 — same re-entry guard as start_program_wizard.
        if getattr(self, '_wizard_running', False):
            messagebox.showwarning(
                "A programming run is already active",
                "Click Cancel on the active run first, or wait for it to "
                "finish.",
                parent=self.root)
            return
        cameras = self.validate_cameras_for_programming()
        if not cameras:
            return

        # Show intro if enabled
        if self.settings.get_bool('warnings', 'show_programming_intro'):
            factory_ip = self.settings.get('general', 'factory_ip')
            dialog = WarningDialog(self.root, "Program New Cameras (Classic)",
                f"Ready to program {len(cameras)} camera(s).\n\n"
                "This will:\n"
                f"1. Discover cameras via DHCP/mDNS (finds link-local 169.254.x.x)\n"
                f"   or connect to factory IP ({factory_ip})\n"
                "2. ARP-pin to lock onto that specific camera\n"
                "3. Verify model matches (if specified)\n"
                "4. Create system user with your password\n"
                "5. Set static IP and disable DHCP\n"
                "6. Capture serial/MAC after programming\n"
                "7. Optionally create additional users\n\n"
                "Supports factory default IPs and link-local cameras.\n"
                "Multiple cameras can be connected simultaneously\n"
                "- each programmed one at a time.",
                'show_programming_intro', self.settings)
            if not dialog.result:
                return
        
        # Get password
        password = self.get_password("Set Camera Password", 
            "Enter the password to set on all cameras:")
        if not password:
            return
        
        confirm = self.get_password("Confirm Password", "Confirm password:")
        if password != confirm:
            messagebox.showerror("Mismatch", "Passwords don't match!")
            return

        # v4.4.8-beta7 — auto-save the wizard's password to the saved list. If
        # this run partially succeeds (create_initial_user OK, set_network
        # fails), the camera ends up with this password set; future pre-flight
        # walks need to find it in the list to authenticate. Without this,
        # we'd silently lock ourselves out of cameras we just programmed.
        if password and password not in self.password_data.get_all():
            self.password_data.add(password)
            self.log(f"Saved wizard password to Passwords list (auto, so retries can authenticate).")

        # Get factory IP and hostname option
        prog_opts = ProgramOptionsDialog(self.root,
            factory_ip=self.protocol.FACTORY_IP,
            additional_users_count=len(self.additional_users_data.get_all()))
        if not prog_opts.result:
            return
        factory_ip = prog_opts.result['factory_ip']
        discovery_mode = prog_opts.result.get('discovery_mode', 'both')
        set_hostname = prog_opts.result['set_hostname']
        add_additional_users = prog_opts.result.get('add_additional_users', False)
        selected_iface = prog_opts.result.get('interface')

        # Override detected interface if user selected one — persist in settings
        if selected_iface:
            self._detected_iface_index = selected_iface['index']
            self._detected_local_ip = selected_iface['ip']
            self.settings.set('general', 'interface_index', str(selected_iface['index']))
            self.log(f"Using interface: {selected_iface['label']}")

        # Start programming
        self.notebook.select(self.log_tab)  # Switch to log tab
        self.cancel_flag = False
        self.enable_cancel(True)

        def run():
            wizard_log_path = self._open_wizard_run_log()
            username = self.protocol.DEFAULT_USER
            total_ok = total_fail = 0

            # v4.3 #13 — Building Reports sticker counter
            _r0 = (prog_opts.result if (prog_opts and prog_opts.result) else {})
            br_enabled = bool(_r0.get('add_br_stickers', False))
            br_counter = None
            if br_enabled:
                try:
                    br_counter = int(str(_r0.get('br_first_label', '')).strip())
                except (ValueError, TypeError):
                    br_enabled = False
                    self.log("⚠ Building Reports stickers requested but seed value is not a number — skipping.")

            # v4.3 #11 — Auto NIC multi-home (with explicit consent dialog)
            self._offer_multihome(_r0, cameras)

            # v4.4.8 — Pre-flight: find any previously-configured cameras on
            # the programming NIC across common /24s and offer to factory-reset
            # them so they come back as fresh slots in the wait loop below.
            self._wizard_findreset_pass(_r0)

            _ensure_output_csv_header()

            if wizard_log_path:
                self.log(f"Wizard run log: {wizard_log_path}")
            if br_enabled:
                self.log(f"Building Reports stickers: starting at #{br_counter}")
            self.log(f"Discovery mode: {discovery_mode}")
            if factory_ip:
                self.log(f"Factory IP: {factory_ip}")

            # Pre-add link-local route when discovery mode includes link-local cameras
            if discovery_mode in ('mdns', 'both'):
                self.log("Adding link-local route for camera discovery...")
                self.add_linklocal_route()

            # Track which cameras still need programming
            remaining = list(cameras)  # copy — we'll remove as we go
            programmed_count = 0
            seen_macs = set()  # Track MACs we've already programmed to avoid re-hitting same camera
            consecutive_skips = 0
            # Suppress banner re-print + counter bump when re-entering the outer
            # loop after a wait-for-reboot wait (2026-04-30 bug fix).
            last_announced_remaining_count = None

            while remaining and not self.cancel_flag:
                pinned_mac = None
                camera_ip = None  # Will be factory_ip OR link-local from discovery

                # Only bump counter + re-announce when remaining shrinks (real new slot).
                if len(remaining) != last_announced_remaining_count:
                    programmed_count += 1
                    self.root.after(0, lambda: self.update_display("Waiting...",
                        f"{len(remaining)} cameras remaining"))
                    self.log(f"\n{'='*50}")
                    self.log(f"Waiting for unprogrammed camera...")
                    if discovery_mode == 'mdns':
                        self.log(f"  Checking: DHCP + mDNS discovery (link-local)")
                    elif discovery_mode == 'factory':
                        self.log(f"  Checking: factory IP ({factory_ip}) only")
                    else:
                        self.log(f"  Checking: factory IP ({factory_ip}) + DHCP/mDNS (link-local)")
                    self.log(f"{len(remaining)} cameras remaining to program")
                    self.log(f"{'='*50}")
                    last_announced_remaining_count = len(remaining)

                # Wait for a camera based on discovery mode
                # v4.4.8-beta9 — heartbeat so the operator sees the loop is alive,
                # not silent-frozen, while Phase 1a/1b/2 cycle through with no hits.
                _wait_start = time.time()
                _last_heartbeat = _wait_start
                while not self.cancel_flag:
                    # Try factory default IP if enabled (fast 1s ping — local LAN)
                    if discovery_mode in ('factory', 'both'):
                        if factory_ip and self.ping_camera(factory_ip, timeout_ms=1000):
                            camera_ip = factory_ip
                            self.log(f"Camera found at {factory_ip}")
                            break

                    if discovery_mode in ('mdns', 'both'):
                        # Phase 1: DHCP snooping — listen for camera broadcasts
                        # Cameras send DHCP DISCOVER every few seconds with MAC/model/hostname.
                        # This is passive and works on any subnet (Layer 2 broadcast).
                        dhcp_found_mac = None
                        dhcp_found_brand = None
                        try:
                            dhcp_cams = AxisDHCPDiscovery.discover(timeout=3)
                            for dc in dhcp_cams:
                                dc_mac = dc.get('mac', '').upper().replace(':', '').replace('-', '')
                                if dc_mac and dc_mac not in seen_macs:
                                    dhcp_found_mac = dc.get('mac', '')
                                    dhcp_found_brand = dc.get('brand', self.protocol.BRAND_KEY)
                                    self.log(f"Camera detected via DHCP broadcast:")
                                    self.log(f"  Brand: {dhcp_found_brand} | Model: {dc.get('model', '?')} | MAC: {dc.get('mac', '?')}")
                                    self.add_linklocal_route()
                                    break
                        except Exception:
                            pass

                        # Brand shortcut — try factory IP for DHCP-discovered camera
                        if dhcp_found_mac and not camera_ip:
                            try:
                                if self.ping_camera(factory_ip, timeout_ms=1000):
                                    info = self.protocol.get_discovery_info(factory_ip, timeout=2)
                                    if info:
                                        camera_ip = factory_ip
                                        pinned_mac = dhcp_found_mac
                                        self.log(f"Camera found at {factory_ip}")
                                        self.log(f"  Model: {info.get('model', '?')}")
                                        break
                            except Exception:
                                pass

                        # Phase 2: targeted mDNS to resolve camera IP (Axis cameras)
                        # Binds to 169.254.100.1 so multicast goes out on correct adapter.
                        if not camera_ip:
                            try:
                                resolved_cams = self._resolve_linklocal_cameras(
                                    target_mac=dhcp_found_mac, timeout=4)
                                for mc in resolved_cams:
                                    mc_ip = mc.get('ip', '')
                                    mc_mac = mc.get('mac', '').upper().replace(':', '').replace('-', '')
                                    if mc_mac and mc_mac in seen_macs:
                                        continue
                                    if self._wrong_brand(mc.get('mac', ''), mc_ip):
                                        continue
                                    if mc_ip and self.ping_camera(mc_ip, timeout_ms=1000):
                                        camera_ip = mc_ip
                                        pinned_mac = mc.get('mac', '')
                                        self.log(f"Camera found: {mc_ip}")
                                        self.log(f"  Model: {mc.get('model', '?')} | Serial: {mc.get('serial', '?')}")
                                        break
                                if camera_ip:
                                    break
                            except Exception:
                                pass

                        # Phase 3: fallback — regular mDNS (finds non-link-local cameras too)
                        if not camera_ip:
                            try:
                                mdns_cams = AxisMDNSDiscovery.discover(timeout=2)
                                for mc in mdns_cams:
                                    mc_ip = mc.get('ip', '')
                                    mc_mac = mc.get('mac', '').upper().replace(':', '').replace('-', '')
                                    if mc_mac and mc_mac in seen_macs:
                                        continue
                                    if mc_ip:
                                        if mc_ip.startswith('169.254.'):
                                            self.add_linklocal_route()
                                        elif not self._ensure_route_to_camera(mc_ip):
                                            continue  # v4.4.7 — no route, operator declined or admin missing
                                    if self._wrong_brand(mc.get('mac', ''), mc_ip):
                                        continue
                                    if mc_ip and self.ping_camera(mc_ip, timeout_ms=1000):
                                        camera_ip = mc_ip
                                        pinned_mac = mc.get('mac', '')
                                        self.log(f"Camera found via mDNS: {mc_ip}")
                                        self.log(f"  Model: {mc.get('model', '?')} | Serial: {mc.get('serial', '?')}")
                                        break
                                if camera_ip:
                                    break
                            except Exception:
                                pass

                    time.sleep(1)
                    # v4.4.8-beta9 — emit heartbeat every 15s so silent-loop
                    # doesn't look frozen. Lists what's been tried and how long
                    # we've been waiting.
                    _now = time.time()
                    if _now - _last_heartbeat >= 15:
                        _elapsed = int(_now - _wait_start)
                        _modes = []
                        if discovery_mode in ('factory', 'both'):
                            _modes.append(f"factory IP {factory_ip}")
                        if discovery_mode in ('mdns', 'both'):
                            _modes.append("DHCP snoop + mDNS (link-local)")
                        self.log(f"  ...still searching for {next_name if 'next_name' in dir() else 'camera'} ({_elapsed}s) — checking: {', '.join(_modes)}. Plug in / reboot to trigger fresh DHCP DISCOVER.")
                        _last_heartbeat = _now

                if self.cancel_flag:
                    break

                # ---- MAC freshness gate (v4.3 #9) ----
                # Backend-only loop. Don't announce "programming new camera"
                # to the operator until probe_unrestricted has confirmed the
                # discovered MAC is NOT in seen_macs. Brian 2026-05-03 spec:
                # "I see a camera ip-(no matter what it is), scan- Can I see
                # the mac? yes, Mac is/is not pre-existing, if not pre-existing
                # 'Hey User! I found a new camera, programming now!'"
                # This eliminates the phantom-reprogram race where a just-
                # programmed camera transients through factory/link-local IPs
                # during its reboot and the wizard would have re-grabbed it.
                mac_settled = False
                last_heartbeat = time.time()
                while not self.cancel_flag and not mac_settled:
                    pre_probe = self.protocol.probe_unrestricted(camera_ip)
                    mac = pre_probe.get('mac')
                    if mac:
                        mac_norm = mac.upper().replace(':', '').replace('-', '')
                        if mac_norm not in seen_macs:
                            pinned_mac = mac
                            mac_settled = True
                            break
                    if not self.ping_camera(camera_ip, timeout_ms=1000):
                        self.log(f"Camera left {camera_ip} — re-running discovery...")
                        camera_ip = None
                        pinned_mac = None
                        break
                    now_t = time.time()
                    if now_t - last_heartbeat >= 30:
                        seen_str = (mac.upper() if mac else 'unreadable')
                        self.log(f"  Waiting for new camera... (current at {camera_ip}: {seen_str} — already programmed; unplug + plug next)")
                        last_heartbeat = now_t
                    time.sleep(2)

                if not mac_settled:
                    continue

                # ARP pin — lock onto this specific camera's MAC
                if not pinned_mac:
                    pinned_mac = self.get_mac_from_arp(camera_ip)
                if pinned_mac:
                    # Check if we already programmed this MAC (camera hasn't rebooted yet)
                    if pinned_mac.upper().replace(':', '').replace('-', '') in seen_macs:
                        # Wait IN PLACE for the old camera to leave factory IP. Don't bounce
                        # back to the outer while — that increments programmed_count and
                        # re-prints "Waiting for camera N" on every 3s tick, which looks
                        # like the toolkit is flashing through cameras (2026-04-30 bug).
                        self.log(f"Camera {pinned_mac} just programmed — waiting for it to leave factory IP {camera_ip}...")
                        self.arp_unpin(camera_ip)
                        wait_start = time.time()
                        last_heartbeat = wait_start
                        while not self.cancel_flag:
                            if not self.ping_camera(camera_ip, timeout_ms=800):
                                self.log(f"  Old camera left factory IP after {int(time.time() - wait_start)}s — ready for next one")
                                break
                            now_t = time.time()
                            if now_t - last_heartbeat >= 30:
                                self.log(f"  ...still rebooting ({int(now_t - wait_start)}s elapsed). Plug in next camera if ready.")
                                last_heartbeat = now_t
                            time.sleep(2)
                        camera_ip = None
                        pinned_mac = None
                        continue

                    if self.arp_pin(camera_ip, pinned_mac):
                        self.log(f"Camera detected! ARP pinned to {pinned_mac}")
                    else:
                        self.log(f"Camera detected! MAC: {pinned_mac} (ARP pin failed — proceeding)")
                else:
                    self.log("Camera detected! (could not read MAC from ARP table)")
                
                # Single no-auth probe: model + serial(=MAC for Axis) + firmware + hardware
                probe = self.protocol.probe_unrestricted(camera_ip)
                actual_model = probe.get('model')
                if actual_model:
                    self.log(f"Camera model: {actual_model}")
                else:
                    self.log("Camera model: could not query (will match any entry)")
                # If ARP didn't give us MAC, harvest from the probe (Axis serial == MAC)
                if probe.get('mac') and not pinned_mac:
                    pinned_mac = probe['mac']
                    self.log(f"MAC (from probe, ARP missed): {pinned_mac}")

                actual_firmware = probe.get('firmware') or 'UNKNOWN'
                if not probe.get('firmware'):
                    try:
                        actual_firmware = self.protocol.get_firmware(camera_ip, '') or 'UNKNOWN'
                    except Exception:
                        actual_firmware = 'UNKNOWN'
                if actual_firmware and actual_firmware != 'UNKNOWN':
                    self.log(f"Camera firmware: {actual_firmware}")

                # Find a matching camera entry from the remaining list
                cam = None
                cam_idx = None
                if actual_model:
                    norm_actual = actual_model.upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                    for idx, c in enumerate(remaining):
                        c_model = c.get('model', '')
                        if not c_model:
                            # Entry has no model specified — matches anything
                            cam = c
                            cam_idx = idx
                            break
                        norm_expected = c_model.upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                        if norm_expected in norm_actual or norm_actual in norm_expected:
                            cam = c
                            cam_idx = idx
                            break
                    
                    if not cam:
                        # Wrong model — tell user what we need
                        models_needed = sorted(set(c.get('model', '(any)') for c in remaining))
                        self.log(f"⚠ MODEL MISMATCH: got {actual_model}")
                        self.log(f"  Need: {', '.join(models_needed)}")
                        self.arp_unpin(camera_ip)
                        consecutive_skips += 1
                        
                        # Always show dialog on mismatch so user knows what to plug in
                        result = [None]
                        skip_count = consecutive_skips
                        def show_mismatch_warning():
                            msg = (f"Wrong camera model detected!\n\n"
                                   f"Connected camera: {actual_model}\n\n"
                                   f"Models still needed:\n")
                            # Show count per model
                            model_counts = {}
                            for c in remaining:
                                m = c.get('model', '(any)')
                                model_counts[m] = model_counts.get(m, 0) + 1
                            for m, count in sorted(model_counts.items()):
                                msg += f"  • {m}  ×{count}\n"
                            msg += (f"\nPlease connect a matching camera.\n\n"
                                    f"({skip_count} mismatch{'es' if skip_count != 1 else ''} so far)\n\n"
                                    "Try again?")
                            result[0] = messagebox.askyesno("Wrong Camera Model", msg)
                        self.root.after(0, show_mismatch_warning)
                        while result[0] is None and not self.cancel_flag:
                            time.sleep(0.1)
                        if not result[0]:
                            self.cancel_flag = True
                            break
                        
                        time.sleep(2)  # Brief delay before trying again
                        continue
                else:
                    # Probe returned no model — same v4.3 #8 confirm dialog as
                    # new wizard (askyesnocancel: Try Again / Proceed Anyway / Cancel)
                    next_name = remaining[0].get('name', '?')
                    next_model = remaining[0].get('model', '(any)') or '(any)'
                    result = [None]
                    def show_no_model_classic():
                        msg = (f"Could not identify the camera at {camera_ip}.\n\n"
                               f"Probe returned no model — camera may be rebooting, "
                               f"unreachable on HTTP, or have firmware that doesn't "
                               f"answer basicdeviceinfo.cgi.\n\n"
                               f"Yes    → Try again (re-probe — camera may respond now)\n"
                               f"No     → Proceed anyway, treat as: {next_name} ({next_model})\n"
                               f"Cancel → Bail the whole wizard run")
                        result[0] = messagebox.askyesnocancel(
                            "Cannot Confirm Camera Model", msg)
                    self.root.after(0, show_no_model_classic)
                    while result[0] is None and not self.cancel_flag:
                        time.sleep(0.1)
                    if self.cancel_flag or result[0] is None:
                        self.cancel_flag = True
                        self.log("Cancelled by user — bailing wizard.")
                        break
                    if result[0] is True:
                        self.log("Retrying probe for this camera slot...")
                        self.arp_unpin(camera_ip)
                        camera_ip = None
                        pinned_mac = None
                        time.sleep(2)
                        continue
                    self.log(f"Proceeding without model verification — assuming {next_name}.")
                    cam = remaining[0]
                    cam_idx = 0

                consecutive_skips = 0  # Reset skip counter on match
                
                cam_name = cam['name']
                static_ip = cam['ip']
                gateway = cam['gateway']
                subnet = cam['subnet']
                expected_model = cam.get('model', '')
                cidr = self.subnet_to_cidr(subnet)
                errors = []
                
                self.root.after(0, lambda n=cam_name, m=actual_model or expected_model: 
                    self.update_display(n, f"Programming... ({m})"))
                self.log(f"\nAssigned to: {cam_name} → {static_ip}")
                self.log(f"Programming from: {camera_ip}" + (" [link-local]" if camera_ip.startswith('169.254.') else ""))
                if expected_model:
                    self.log(f"Model match: expected {expected_model}, got {actual_model} ✓")
                
                # Program via protocol — brand-agnostic steps
                # Network change MUST be last — after that the camera may be unreachable
                cam['_program_ip'] = camera_ip  # Tell protocol which IP to program from
                steps = self.protocol.get_programming_steps(cam, password)

                # Split: auth steps first, network change last
                # Convention: "Setting gateway" / "Setting network" / "Setting password" are
                # identified by looking for network-change keywords
                network_keywords = ('gateway', 'network', 'ip', 'dhcp')
                auth_steps = []
                network_steps = []
                for desc, fn in steps:
                    desc_lower = desc.lower()
                    if any(kw in desc_lower for kw in network_keywords):
                        network_steps.append((desc, fn))
                    else:
                        auth_steps.append((desc, fn))

                # Phase 1: Auth steps (create user, set password)
                total_steps = len(auth_steps) + len(network_steps)
                extra_count = 0
                if add_additional_users and self.additional_users_data.get_all():
                    extra_count += len(self.additional_users_data.get_all())
                if set_hostname:
                    extra_count += 1
                total_steps += extra_count
                step_num = 0

                # Cancel checks at every step boundary (#12 hard-bail). Same as
                # new wizard: check before each step within phase + after each
                # phase to bail outer while.
                for desc, step_fn in auth_steps:
                    if self.cancel_flag: break
                    step_num += 1
                    self.log(f"[{step_num}/{total_steps}] {desc}")
                    if step_fn():
                        self.log("      ✓ Done.")
                    else:
                        self.log(f"      ✗ {desc} failed")
                        errors.append(desc.split(' via ')[0].lower())
                if self.cancel_flag:
                    self.log("Cancelled by user — bailing wizard.")
                    break

                # Phase 2: Additional users + hostname at CURRENT IP (before network change)
                if add_additional_users:
                    extra_users = self.additional_users_data.get_all()
                    if extra_users:
                        for eu in extra_users:
                            if self.cancel_flag: break
                            step_num += 1
                            eu_name = eu['username']
                            eu_pwd = eu['password']
                            eu_role = eu['role']
                            self.log(f"[{step_num}/{total_steps}] Creating user '{eu_name}' ({eu_role})")
                            result = self.protocol.add_user(camera_ip, password, eu_name, eu_pwd, eu_role)
                            if result:
                                self.log(f"      ✓ Done.")
                            else:
                                self.log(f"      ✗ Failed (may not be supported for {self.protocol.BRAND_NAME})")
                                errors.append(f"user:{eu_name}")
                if self.cancel_flag:
                    self.log("Cancelled by user — bailing wizard.")
                    break

                # Try to get serial while still at factory IP
                try:
                    pre_serial = self.protocol.get_serial(camera_ip, password)
                    if pre_serial and pre_serial != 'UNKNOWN':
                        cam['serial'] = pre_serial
                        if len(pre_serial) == 12:
                            cam['mac'] = ':'.join(pre_serial[j:j+2] for j in range(0, 12, 2))
                        self.log(f"Serial (pre-network): {pre_serial}")
                except:
                    pass

                if set_hostname and not self.cancel_flag:
                    step_num += 1
                    # v5.2.1 — never write '-unknown': serial, then the MAC we pinned,
                    # then the list's MAC, then ARP. Nothing at all -> skip the step.
                    hostname = self._hostname_for(cam, camera_ip, pinned_mac, programmed_count)
                    if hostname is None:
                        self.log("  Hostname skipped — the camera hasn't given a serial or MAC yet (not writing 'unknown').")
                    else:
                        self.log(f"[{step_num}/{total_steps}] Setting hostname: {hostname}")
                        result = self.protocol.set_hostname(camera_ip, password, hostname)
                        if result:
                            self.log("      ✓ Done.")
                            cam['hostname'] = hostname
                            # v5.2.1 — keep the CSV name (COF.01.121); hostname is its own field.
                        else:
                            self.log("      ✗ Hostname failed")
                            errors.append("hostname")
                if self.cancel_flag:
                    self.log("Cancelled by user — bailing wizard.")
                    break

                # Phase 3: Network change — LAST (camera may become unreachable).
                # Cancel mid-network-change can leave camera in partial state but
                # we still honor the operator's choice.
                for desc, step_fn in network_steps:
                    if self.cancel_flag:
                        self.log("  ⚠ Cancelled mid-network-change — camera may be in partial state.")
                        break
                    step_num += 1
                    self.log(f"[{step_num}/{total_steps}] {desc}")
                    if step_fn():
                        self.log("      ✓ Done.")
                    else:
                        self.log(f"      ✗ {desc} failed")
                        errors.append(desc.split(' via ')[0].lower())
                if self.cancel_flag:
                    self.log("Cancelled by user — bailing wizard.")
                    break

                # Track this MAC as programmed and release ARP pin
                if pinned_mac:
                    seen_macs.add(pinned_mac.upper().replace(':', '').replace('-', ''))
                    # Always save MAC from ARP immediately
                    if not cam.get('mac'):
                        cam['mac'] = pinned_mac
                self.arp_unpin(camera_ip)

                # Wait for camera to come back at new IP.
                # v4.3 #15 fix — Brian's empirical test 2026-05-03 confirmed
                # set_network DOES persist (HTTP responds at new IP within 15s
                # of the SOAP call), but pure-ICMP ping_camera was sometimes
                # failing the 45s window — likely some firmwares delay ICMP
                # echo response longer than HTTP comes up. Try ICMP first
                # (cheap), fall back to a no-auth HTTP probe via
                # protocol.probe_unrestricted (all brand classes implement it
                # — Axis returns rich data, others return model via base-class
                # fallback to get_model_noauth). Either succeeding proves the
                # camera is alive at the new IP.
                camera_reachable = False
                self.log(f"Waiting for camera at new IP ({static_ip})...")
                time.sleep(3)
                wait_count = 0
                while not self.cancel_flag and wait_count < 60:
                    if self.ping_camera(static_ip, timeout_ms=1500):
                        camera_reachable = True
                        break
                    # ICMP didn't answer — try HTTP probe (some firmwares
                    # serve HTTP before ICMP, or never serve ICMP)
                    try:
                        p = self.protocol.probe_unrestricted(static_ip)
                        if p and (p.get('mac') or p.get('model')):
                            camera_reachable = True
                            self.log(f"  Camera answered HTTP probe at {static_ip} (ICMP silent)")
                            break
                    except Exception:
                        pass
                    wait_count += 1
                    if wait_count % 10 == 0:
                        self.log(f"  Still waiting... ({wait_count}s)")
                    time.sleep(1)

                if self.cancel_flag:
                    break

                if not camera_reachable:
                    self.log(f"✗ Camera not responding at {static_ip} after {wait_count}s")
                    errors.append("unreachable")
                else:
                    self.log(f"Camera online at {static_ip} (after {wait_count + 3}s)")
                    time.sleep(1)

                # v4.3 #10 — ONVIF user teardown + optional rename:
                #   keep=False              → delete ONVIF root (default — clean)
                #   keep=True, no creds     → don't delete, root remains
                #   keep=True, custom creds → delete root, create custom (rename)
                # Classic's older ProgramOptionsDialog doesn't expose custom
                # creds yet, so the rename path never triggers from classic —
                # but the code is wired anyway so it Just Works if/when the
                # older dialog gets the fields.
                if camera_reachable and hasattr(self.protocol, 'delete_onvif_user'):
                    _r = (prog_opts.result if (prog_opts and prog_opts.result) else {})
                    keep_onvif = bool(_r.get('keep_onvif_user', False))
                    custom_u = (_r.get('onvif_username') or '').strip()
                    custom_p = (_r.get('onvif_password') or '').strip()
                    if not keep_onvif:
                        if self.protocol.delete_onvif_user(static_ip, password, 'root'):
                            self.log("ONVIF user deleted — camera ends with VAPIX root only.")
                        else:
                            self.log("⚠ ONVIF user delete failed — leftover ONVIF account on camera.")
                    elif custom_u and custom_p and hasattr(self.protocol, 'add_onvif_user'):
                        if not self.protocol.delete_onvif_user(static_ip, password, 'root'):
                            self.log("⚠ Could not delete ONVIF root before custom-user create — proceeding anyway.")
                        if self.protocol.add_onvif_user(static_ip, password, custom_u, custom_p):
                            self.log(f"ONVIF user replaced: 'root' → '{custom_u}'.")
                        else:
                            self.log(f"⚠ Could not create ONVIF user '{custom_u}' — camera may have NO ONVIF user.")
                    else:
                        self.log("ONVIF user kept as 'root' (operator-requested).")

                # Get serial/MAC if camera is reachable
                serial = 'UNKNOWN'
                if camera_reachable:
                    serial = self.protocol.get_serial(static_ip, password)
                    self.log(f"Serial: {serial}")

                    if serial and serial != 'UNKNOWN':
                        cam['serial'] = serial
                        if len(serial) == 12:
                            cam['mac'] = ':'.join(serial[j:j+2] for j in range(0, 12, 2))
                            self.log(f"MAC: {cam['mac']}")
                    elif pinned_mac:
                        cam['mac'] = pinned_mac
                        self.log(f"MAC (from ARP): {pinned_mac}")
                else:
                    # Not reachable (different subnet or timed out) — use ARP MAC
                    if pinned_mac:
                        cam['mac'] = pinned_mac
                        mac_clean = pinned_mac.upper().replace(':', '').replace('-', '')
                        cam['serial'] = mac_clean
                        self.log(f"MAC (from ARP): {pinned_mac}")
                        serial = mac_clean
                
                # Update model from actual if entry had none
                if actual_model and not expected_model:
                    cam['model'] = actual_model

                # Post-network: try to get image if reachable + retry firmware with auth
                if camera_reachable:
                    img = self.protocol.get_image(static_ip, username, password)
                    if img:
                        self.root.after(0, lambda d=img: self.update_preview(d))
                    if actual_firmware == 'UNKNOWN':
                        try:
                            fw = self.protocol.get_firmware(static_ip, password)
                            if fw and fw != 'UNKNOWN':
                                actual_firmware = fw
                                self.log(f"Camera firmware: {actual_firmware}")
                        except Exception:
                            pass
                    # 2026-05-03 — always read hostname back so the camera list
                    # populates even when "Set hostname" wasn't checked OR when
                    # set_hostname returned False but the change actually persisted.
                    # Brian's beta-run feedback: empty Hostname column was confusing.
                    if hasattr(self.protocol, 'verify_camera_state'):
                        try:
                            vstate = self.protocol.verify_camera_state(static_ip, password)
                            if vstate.get('actual_hostname') and not cam.get('hostname'):
                                cam['hostname'] = vstate['actual_hostname']
                                self.log(f"Backfilled hostname from camera: {cam['hostname']}")
                        except Exception:
                            pass

                cam['firmware'] = actual_firmware

                # Save updated camera data
                self.camera_data.save()
                self.root.after(0, self.refresh_camera_list)

                # v4.3 #13 — assign Building Reports sticker number if enabled.
                # Assigned BEFORE CSV write so the row carries the label. Only
                # increments on successful programming (errors → no sticker
                # assigned, no counter bump, operator can re-program later).
                br_label = ''
                if br_enabled and br_counter is not None and not errors:
                    br_label = str(br_counter)
                    self.log(f"Building Reports sticker: #{br_label}  ← peel and apply to {cam.get('name', cam_name)}")
                    br_counter += 1

                # Save to output CSV (always — success or partial fail)
                cam_mac = cam.get('mac', pinned_mac or '')
                with open(OUTPUT_CSV, 'a', newline='') as f:
                    csv.writer(f).writerow([cam.get('name', cam_name), static_ip, serial, cam_mac,
                                           actual_model or expected_model, actual_firmware,
                                           br_label,
                                           datetime.now().isoformat()])

                # Mark based on results
                cam_mac = cam.get('mac', pinned_mac or 'unknown')
                if 'unreachable' in errors:
                    self._mark_cam_failed(cam, ', '.join(errors))
                    total_fail += 1
                    self.log(f"\n*** CAMERA {cam_name} FAILED: {', '.join(errors)} ***")
                    self.log(f"    IP: {static_ip}, Serial: {serial}, MAC: {cam_mac}")
                elif errors:
                    self._mark_cam_failed(cam, ', '.join(errors))
                    total_fail += 1
                    self.log(f"\n*** CAMERA {cam_name} PARTIAL FAIL: {', '.join(errors)} ***")
                    self.log(f"    IP: {static_ip}, Serial: {serial}, MAC: {cam_mac}")
                else:
                    idx = self.camera_data.get_all().index(cam)
                    self.camera_data.mark_processed(idx)
                    total_ok += 1
                    self.log(f"\n*** CAMERA {cam_name} COMPLETE ***")
                    self.log(f"    IP: {static_ip}, DHCP: DISABLED, Serial: {serial}, MAC: {cam_mac}")
                
                # Remove from remaining list
                remaining.pop(cam_idx)
                
                # Show continue dialog if more cameras
                if remaining:
                    next_name = remaining[0]['name']
                    next_model = remaining[0].get('model', '')
                    status_msg = f"Camera {cam_name} {'complete' if not errors else 'PARTIAL FAIL'}!"
                    result = [None]
                    def show():
                        result[0] = ContinueDialog(self.root, status_msg,
                                                   next_name, next_model, img).result
                    self.root.after(0, show)
                    while result[0] is None and not self.cancel_flag:
                        time.sleep(0.1)
                    if not result[0]:
                        self.cancel_flag = True
                        break
                    self.clear_preview()

                    # 2026-04-30 hot fix: even after user confirms continue, ensure
                    # the previous camera has actually left factory IP before next
                    # discovery. Otherwise a too-quick "yes" click while the camera
                    # is still plugged in causes the next slot to program onto it.
                    if factory_ip:
                        wait_start = time.time()
                        last_heartbeat = wait_start
                        announced = False
                        while not self.cancel_flag:
                            if not self.ping_camera(factory_ip, timeout_ms=800):
                                if announced:
                                    self.log(f"  Previous camera left factory IP after {int(time.time() - wait_start)}s")
                                break
                            now_t = time.time()
                            if not announced and now_t - wait_start >= 5:
                                self.log(f"  Waiting for {cam_name} to leave factory IP {factory_ip} (unplug it / let it reboot)...")
                                announced = True
                                last_heartbeat = now_t
                            elif announced and now_t - last_heartbeat >= 30:
                                self.log(f"  ...still at factory IP ({int(now_t - wait_start)}s elapsed)")
                                last_heartbeat = now_t
                            time.sleep(2)

            # Clean up link-local route if we added one
            self.remove_linklocal_route()

            self.log(f"\n{'='*50}")
            self.log(f"PROGRAMMING COMPLETE: {total_ok} succeeded, {total_fail} failed")
            if remaining:
                self.log(f"  {len(remaining)} cameras not programmed")
            self.log(f"Results saved to {OUTPUT_CSV}")
            self.log(f"{'='*50}")
            self.root.after(0, lambda: self.update_display("DONE", f"{total_ok} OK, {total_fail} failed"))
            self.root.after(0, lambda: self.enable_cancel(False))
            self.root.after(0, self.refresh_camera_list)
            self.root.after(0, self.rescan_after_operation)
            self.clear_preview()
            self._cleanup_multihome()  # v4.3 #11 — tear down any auto-added IPs
            self._close_wizard_run_log()

        # v4.6.0b6 — re-entry guard. Set BEFORE thread spawn (race window),
        # cleared in finally inside the wrapper so any exit path releases it.
        self._wizard_running = True
        def _run_with_flag():
            try:
                run()
            finally:
                self._wizard_running = False
        threading.Thread(target=_run_with_flag, daemon=True).start()

    # ========================================================================
    # NEW PROGRAMMING FLOW (step-by-step wizard + live status view)
    # ========================================================================
    # start_program_wizard_with_confirm() lived here as a shim forwarding to
    # start_program_wizard. Nothing called it — the confirm step became Step 2
    # of the wizard itself in v5.0 b4 — so it went in v5.2 along with the
    # deprecated confirm dialog it used to pair with.

    def show_switch_port_map(self):
        """v5.3.0 — Tools → Switch Port Map / Operations tile."""
        if switchlib is None:
            messagebox.showerror("Switch Port Map", "switchlib.py is missing next to the toolkit.", parent=self.root)
            return
        SwitchPortMapDialog(self.root, self)

    def _sl_precheck_done(self, cameras, password, check_users=True):
        """v5.3.0 — Switch Loading pre-check. A camera that already answers at
        its listed IP with its listed MAC, takes the job password and has every
        extra user is DONE: mark it, skip it. Makes a second pass on a switch
        (laptop moved to another port) fast and harmless. Returns the rows."""
        done = []
        users = (self.additional_users_data.get_all() or []) if check_users else []
        user_exists = getattr(self.protocol, 'user_exists', None)
        for c in list(cameras):
            if getattr(self, 'cancel_flag', False):
                break
            ip = (c.get('ip') or '').strip()
            mac = _normalize_mac(c.get('mac', ''))
            if not ip or not mac:
                continue
            if not self.ping_camera(ip, timeout_ms=600):
                continue
            try:
                p = self.protocol.probe_unrestricted(ip) or {}
            except Exception:
                p = {}
            seen = _normalize_mac(p.get('mac') or '') or _normalize_mac(self.get_mac_from_arp(ip) or '')
            if seen != mac:
                if seen:
                    self.status_log(f"  {c.get('name', '?')}: {ip} answers but it is {seen}, not {mac} — another camera has its address")
                continue
            try:
                if not self.protocol.test_password(ip, self.protocol.DEFAULT_USER, password):
                    self.status_log(f"  {c.get('name', '?')}: at {ip} but the password is not this job's — will be re-programmed")
                    continue
            except Exception:
                continue
            ok = True
            if users and user_exists:
                for u in users:
                    try:
                        present = user_exists(ip, password, u['username'])
                    except Exception:
                        present = None
                    if present is False:
                        self.status_log(f"  {c.get('name', '?')}: at {ip}, password OK, but user '{u['username']}' is missing — not done")
                        ok = False
                        break
            if not ok:
                continue
            try:
                idx = self.camera_data.get_all().index(c)
                self.camera_data.mark_processed(idx)
            except ValueError:
                pass
            done.append(c)
            self.status_log(f"  ✓ {c.get('name', '?')} at {ip} is already complete")
        if done:
            self.root.after(0, self.refresh_camera_list)
        return done

    def _sl_write_master(self, cameras, remaining):
        """v5.3.0 — one master list per Switch Loading run with EVERY row, done
        or not. programmed_cameras.csv only ever had the rows programmed by a
        run, so cameras that were already complete were missing from the
        site's final list and had to be pulled back out of the switch tables."""
        path = EXPORT_DIR / f"switch_master_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        left = {id(c) for c in remaining}
        rows = sorted(cameras, key=lambda c: (str(c.get('switch') or ''), switchlib.port_num(c.get('port')) if switchlib else 0,
                                              str(c.get('name') or '')))
        with open(path, 'w', newline='', encoding='utf-8') as f:
            w = csv.writer(f)
            w.writerow(['CameraName', 'Switch', 'Port', 'IPAddress', 'MACAddress', 'SerialNumber', 'Model', 'Firmware',
                        'Hostname', 'Status'])
            for c in rows:
                if id(c) in left:
                    status = 'NOT DONE'
                elif c.get('status') == 'failed':
                    status = 'FAILED: ' + (c.get('fail_reason') or '')
                elif c.get('processed'):
                    status = 'done'
                else:
                    status = c.get('status') or ''
                w.writerow([c.get('name', ''), c.get('switch', ''), c.get('port', ''), c.get('ip', ''), c.get('mac', ''),
                            c.get('serial', ''), c.get('model', ''), c.get('firmware', ''), c.get('hostname', ''), status])
        return path

    def switch_loading_available(self):
        """v5.1.0 — Switch Loading is only offered when every loaded camera
        row has a MAC address populated. Returns (bool_available, reason_str).
        Hooked into UI button enable/disable state."""
        cams = self.camera_data.get_all()
        if not cams:
            return False, "No cameras loaded"
        missing = [c for c in cams if not (c.get('mac') or '').strip()]
        if missing:
            return False, f"{len(missing)} of {len(cams)} cameras missing MAC"
        return True, f"All {len(cams)} cameras have MAC populated"

    def start_switch_loading_wizard(self):
        """v5.1.0 — Bulk programming via switch.

        Operator plugs every camera into the switch at once, hits this
        button, and the toolkit programs each one in whatever order it's
        discovered, matching cameras to CSV rows by MAC. Production cameras
        on the same wire whose MACs aren't in the CSV are silently skipped.

        Hard prerequisite: every loaded camera must have a MAC. The button
        won't appear available otherwise (see switch_loading_available).

        This is a thin wrapper that sets a flag and forwards to the main
        programming wizard — the wizard handles the mode-gated branches
        for early MAC filter, MAC-based row matching, and post-program
        MAC verification."""
        available, reason = self.switch_loading_available()
        if not available and switchlib is not None and self.camera_data.rows_with_ports():
            # v5.3.0 — the list knows the ports; the switch knows the MACs.
            if messagebox.askyesno(
                    "Fill the MACs from the switch?",
                    f"{reason}.\n\nThe camera list has switch ports, so the toolkit can read the "
                    "switch and fill each row's MAC from the port it is on (the port decides the "
                    "camera).\n\nOpen the Switch Port Map now?", parent=self.root):
                self.show_switch_port_map()
            return
        if not available:
            messagebox.showerror(
                "Switch Loading needs MAC for every camera",
                f"{reason}.\n\n"
                "Switch Loading discovers cameras on the wire and matches each "
                "one to a CSV row by its MAC address. Rows without a MAC can't "
                "be matched, so this button is only available when every loaded "
                "row has a MAC.\n\n"
                "Fix: re-import your CSV with a MAC column (the Smart Importer "
                "recognizes columns named MAC / 'MAC Address' / 'mac_address'), "
                "or edit the Camera List to fill in the missing MACs.",
                parent=self.root)
            return
        # Signal start_program_wizard to enable switch_loading_mode in opts.
        # Cleared inside the wizard after it picks up the flag.
        self._switch_loading_pending = True
        self.start_program_wizard()

    # _start_program_wizard_with_confirm_DEPRECATED() lived here: a full
    # confirm dialog that stashed _preconfirmed_password /
    # _preconfirmed_add_extra_users for the wizard to read. Nothing ever
    # read them and nothing ever called it, so re-wiring it would have
    # asked the operator to confirm a password and then silently ignored
    # the answer. Removed in v5.2 (~130 lines).

    def start_program_wizard(self):
        """Step-by-step programming flow with live checklist UI."""
        # v4.6.0b6 — re-entry guard. Without this, clicking Program a second
        # time before the first run fully exits leaves TWO run() threads
        # alive. They both look at the same camera list, both factory-reset
        # the same camera, and their set_network calls race. Brian's
        # 4.6b1slow.pcap from 2026-05-10 caught it: thread #1's
        # set_network was atomically writing the new IP while thread #2's
        # factory_first reset path was wiping the camera that #1 had just
        # finished programming. ~80s of redo + interleaved log spam.
        if getattr(self, '_wizard_running', False):
            messagebox.showwarning(
                "A programming run is already active",
                "Click Cancel on the active run first, or wait for it to "
                "finish.\n\nStarting a second run while another is in flight "
                "races both runs on the same camera list and can corrupt "
                "in-progress programming.",
                parent=self.root)
            return
        cameras = self.validate_cameras_for_programming()
        if not cameras:
            return

        # v5.1.0 — Switch Loading flag: picked up from
        # start_switch_loading_wizard. Consumed (cleared) here so a subsequent
        # plain Program click doesn't accidentally inherit the mode.
        _sl_pending = bool(getattr(self, '_switch_loading_pending', False))
        self._switch_loading_pending = False

        # Show wizard
        wiz = ProgramWizardDialog(self.root,
            brand_name=self.protocol.BRAND_NAME,
            brand_key=self.protocol.BRAND_KEY,
            factory_ip=self.protocol.FACTORY_IP,
            camera_count=len(cameras),
            additional_users_count=len(self.additional_users_data.get_all()))
        if not wiz.result:
            return

        opts = wiz.result

        # v5.1.0b3 — Switch Loading IMPLIES auto-multihome. Without it the
        # toolkit programs cameras to (e.g.) 10.20.30.x but can't reach any
        # of them to verify because the NIC has no route to that subnet.
        # In v5.0b4 the UI checkbox was removed (intended to be auto-driven),
        # so we set the opts flag explicitly here before the hard gate fires.
        if _sl_pending:
            opts['switch_loading_mode'] = True
            opts['auto_multihome'] = True

        password = opts['password']
        factory_ip = opts['factory_ip']
        discovery_mode = opts['discovery_mode']
        set_hostname = opts['set_hostname']
        add_additional_users = opts['add_additional_users']

        # v4.4.8-beta7 — auto-save the wizard's password to the saved list so
        # retries after a partial-failure run can authenticate. See note in
        # classic wizard counterpart.
        if password and password not in self.password_data.get_all():
            self.password_data.add(password)
            self.log(f"Saved wizard password to Passwords list (auto, so retries can authenticate).")
        # v4.3 — session top-bar overrides the wizard. Interface and DHCP
        # are declared once for the whole app, not per-wizard.
        session_iface = self._resolve_session_iface()
        if session_iface:
            selected_iface = session_iface
            opts['interface'] = session_iface
        else:
            selected_iface = opts.get('interface')

        # v5.2.1 — confirming a camera at its NEW address needs a route to that
        # subnet, and auto multi-home was only switched on for Switch Loading.
        # A normal run programming onto a subnet this PC isn't on (Boss
        # 10.0.7.11 -> 10.206.195.x, 2026-09-28) could only time out at
        # "Waiting for camera at <new IP>". Switch it on whenever a target
        # subnet is unreachable — _offer_multihome still asks first.
        if not opts.get('auto_multihome'):
            try:
                if any(not _have_route_to(s['gateway']) for s in _unique_camera_subnets(cameras)):
                    opts['auto_multihome'] = True
            except Exception:
                pass
        # ...and on Auto-detect, use the port Auto-detect picks instead of
        # tripping the hard gate below.
        if opts.get('auto_multihome') and not selected_iface:
            _idx = self._get_interface_index()
            _st = _iface_ipv4_state(_idx) if _idx else {'up': None, 'addrs': []}
            _ip0 = next((a['ip'] for a in _st['addrs'] if a['state'] == 'Preferred'), '')
            if _st['up'] and _ip0:
                selected_iface = {'index': _idx, 'ip': _ip0,
                                  'label': f"auto-detected port #{_idx} ({_ip0})"}
                opts['interface'] = selected_iface

        # HARD GATE — Auto multi-home requires a specific interface. Without
        # one, set_network would write the camera's new IP and then have no
        # route to verify it came back online (the post-program wait loop
        # would silently time out). Refuse to start the run rather than
        # silently "skipping" multi-home and burning a factory reset.
        if opts.get('auto_multihome') and not selected_iface:
            # This message used to offer two fixes, both impossible: there is
            # no "top bar" (it's unpacked since v5.0) and no Auto multi-home
            # checkbox on Step 3 (removed in v5.0 b4). The operator bounced
            # wizard → error → wizard with nothing they could actually do.
            # Point at the control that exists, and offer to go there.
            go = messagebox.askyesno(
                "Cannot start — no network interface picked",
                "Switch Loading needs to know WHICH network adapter your\n"
                "cameras are plugged into. Right now it's set to Auto-detect.\n\n"
                "Without a specific adapter the toolkit can't add the extra\n"
                "addresses it needs to reach cameras after they move to their\n"
                "new IPs — programming would look like it worked, then fail\n"
                "the check afterwards.\n\n"
                "Go to Setup → Step 2 (Interface) and pick your adapter now?",
                parent=self.root)
            self.log("Programming aborted — Switch Loading needs a specific interface (Setup Step 2).")
            if go:
                try:
                    self.notebook.select(self.setup_tab)
                    self._setup_goto(1)  # Step 2 — Interface
                except Exception:
                    pass
            return

        if self.session_dhcp_server and self.session_dhcp_confirmed:
            opts['dhcp_server_enabled'] = True
            opts['dhcp_lease_ip'] = self.session_dhcp_config.get('lease_ip')
            opts['_session_dhcp'] = True   # marker: server already running, don't start/stop here
        else:
            opts['dhcp_server_enabled'] = False
            opts['dhcp_lease_ip'] = None
            opts['_session_dhcp'] = False

        # Persist factory IP if user changed it
        if factory_ip and factory_ip != self.protocol.FACTORY_IP:
            self.protocol.FACTORY_IP = factory_ip
            try:
                key = 'bosch_factory_ip' if self.protocol.BRAND_KEY == 'bosch' else 'factory_ip'
                self.settings.set('general', key, factory_ip)
            except Exception:
                pass

        # Override interface if user picked one
        if selected_iface:
            self._detected_iface_index = selected_iface['index']
            self._detected_local_ip = selected_iface['ip']
            self.settings.set('general', 'interface_index', str(selected_iface['index']))

        # v5.1.0: Switch Loading mode — bulk programming where the operator
        # plugs all cameras into the switch at once and the toolkit programs
        # them by MAC match to the CSV. Flag was already set earlier (before
        # the hard gate) when _sl_pending was True, so here we just read it.
        switch_loading_mode = bool(opts.get('switch_loading_mode', False))

        # v5.1.1: pin discovery sockets to the chosen NIC. Without this on a
        # multi-NIC host, mDNS / SSDP / broadcast probes go out the system's
        # default-route interface and link-local cameras on other NICs are
        # invisible. selected_iface comes from the session top bar (Setup
        # Step 2). None falls back to all-NICs behavior (legacy).
        wizard_iface_ip = (selected_iface or {}).get('ip') if selected_iface else None
        # v5.3.1 — Auto-detect has no selected_iface, so every multicast probe
        # (SSDP / mDNS) bound only to 169.254.100.1 and never to the NIC's real
        # address (2026-11-29 run). Ask the NIC for its live address instead.
        if not wizard_iface_ip:
            try:
                _wi = self._current_ipv4_for_index(self._get_interface_index())
                if _wi and not _wi.startswith('169.254.'):
                    wizard_iface_ip = _wi
            except Exception:
                pass

        # v5.1.0b6: discovery_ips is a LIST passed to AxisMDNSDiscovery /
        # AxisSSDPDiscovery so multicast group join happens on BOTH the
        # link-local helper IP (169.254.100.1) and the routable iface IP.
        # On Brian's bench, cameras at 169.254.x.x announce SSDP/mDNS on the
        # link-local logical subnet — joining the group only on the routable
        # 192.168.0.x multihome address didn't receive their traffic even
        # though it's the same physical wire (Windows treats logical subnets
        # as isolated for multicast even when sharing an interface).
        # The link-local helper IP 169.254.100.1 is added later by
        # add_linklocal_route(); we'll refresh the list inside the loop after
        # that call too. Initial population:
        discovery_ips = []
        if getattr(self, '_linklocal_route_active', False):
            discovery_ips.append('169.254.100.1')
        if wizard_iface_ip:
            discovery_ips.append(wizard_iface_ip)

        # Determine which checklist steps will actually run for this config
        used_steps = ['discover', 'pin', 'verify_model', 'firmware', 'auth']
        if add_additional_users and self.additional_users_data.get_all():
            used_steps.append('extra_users')
        if set_hostname:
            used_steps.append('hostname')
        used_steps.extend(['network', 'verify_online', 'capture'])
        if switch_loading_mode:
            # v5.1.0: post-program MAC re-check (anti-slip). Only meaningful when
            # we matched the cam by MAC at the start, so it's mode-gated.
            used_steps.append('verify_mac')

        # Show the live status (Setup Step 6 — the wizard's own status step)
        # and prep the UI
        self.notebook.select(self.setup_tab)
        self._setup_goto(len(self._setup_steps_meta) - 1)
        self._brand_verdicts = {}  # fresh per run (see _wrong_brand)
        self._preflight_clean_cams = []
        self._wiz_last_model = ''  # v5.3.3 — banner model fallback (see _banner_cam_line)
        self._dymo_run_confirmed = False  # v5.3.5 — first auto label of a run is checked by the operator
        self.cancel_flag = False
        self.enable_cancel(True)
        self.status_enable_cancel(True)
        self.root.after(0, lambda: self.status_reset_steps(used_steps))
        self.root.after(0, lambda: self.status_set_camera('—', f'0 of {len(cameras)} done'))
        self.root.after(0, lambda: self.status_set_banner(
            'STARTING…', f'Programming {len(cameras)} {self.protocol.BRAND_NAME} camera(s)', '#2196F3'))
        self.root.after(0, lambda: self.status_set_preview(None))

        def _ui(fn, *args, **kwargs):
            self.root.after(0, lambda: fn(*args, **kwargs))

        def run():
            wizard_log_path = self._open_wizard_run_log()
            username = self.protocol.DEFAULT_USER
            total_ok = total_fail = 0

            # v4.3 #13 — Building Reports sticker counter
            br_enabled = bool(opts.get('add_br_stickers', False))
            br_counter = None
            if br_enabled:
                try:
                    br_counter = int(str(opts.get('br_first_label', '')).strip())
                except (ValueError, TypeError):
                    br_enabled = False
                    self.status_log("⚠ Building Reports stickers requested but seed value is not a number — skipping.")

            # v4.3 #11 — Auto NIC multi-home (with explicit consent dialog)
            self._offer_multihome(opts, cameras)

            # ================================================================
            # v5.3.0 — Switch Loading, hardened with the lessons of a 7-switch
            # / 151-camera site (2026-10):
            #   * pre-check: a camera already at its IP with the job password
            #     and its users is DONE — re-running a switch is safe and fast
            #   * the ~65 s a camera takes to come back on its new IP is spent
            #     in a background pool (4 at a time) while the next camera is
            #     found and programmed; cameras at the shared factory IP are
            #     still programmed one at a time behind the ARP pin
            #   * a run that has seen nothing new for N minutes stops with a
            #     list of what is not done and where it plugs in
            #   * one master list per run with every row, done or not
            # ================================================================
            _fin_lock = threading.Lock()
            _sl_inflight = {}
            _sl_pool = None
            _sl_last_progress = [time.time()]
            _sl_idle_stop = [False]
            _sl_already = []
            _sl_needs_reset = []
            try:
                _sl_parallel = max(1, int(self.settings.get('general', 'sl_parallel_verify') or 4))
            except Exception:
                _sl_parallel = 4
            try:
                _sl_idle_s = int(self.settings.get('general', 'sl_idle_exit_s') or 240)
            except Exception:
                _sl_idle_s = 240
            if switch_loading_mode:
                from concurrent.futures import ThreadPoolExecutor
                _sl_pool = ThreadPoolExecutor(max_workers=_sl_parallel, thread_name_prefix='sl-verify')
                self.status_log(f"Pre-check: looking for cameras that are already complete ({len(cameras)} in the list)…")
                _sl_already = self._sl_precheck_done(cameras, password, add_additional_users)
                for _c in _sl_already:
                    try:
                        cameras.remove(_c)
                    except ValueError:
                        pass
                self.status_log(f"Pre-check: {len(_sl_already)} already complete, {len(cameras)} to do.")

            def _sl_counts():
                with _fin_lock:
                    return total_ok + len(_sl_already), total_fail, len(_sl_inflight)

            def _sl_refresh_counts():
                if not switch_loading_mode:
                    return
                done, fails, inflight = _sl_counts()
                _ui(self.status_set_camera, '(awaiting MAC match)',
                    f'{done} done · {fails} failed · {inflight} finishing in background · {len(remaining)} remaining')

            def _finish(ctx, ui=True):
                """Everything after the IP change: wait for the camera at its new
                address, ONVIF cleanup, serial / MAC / picture, the MAC re-check,
                the CSV row, done or failed. Inline for the classic wizard; Switch
                Loading runs it in the background pool (v5.3.0)."""
                nonlocal total_ok, total_fail
                cam = ctx['cam']
                cam_name = ctx['cam_name']
                static_ip = ctx['static_ip']
                pinned_mac = ctx['pinned_mac']
                errors = ctx['errors']
                actual_model = ctx['actual_model']
                expected_model = ctx['expected_model']
                actual_firmware = ctx['actual_firmware']
                programmed_count = ctx['programmed_count']
                tag = '' if ui else f'[{cam_name}] '
                cam_tag = self._cam_tag(cam)  # v5.3.6 — '#15 C1.02.092' everywhere

                def slog(m):
                    self.status_log(tag + m)

                def ustep(step, state, detail=''):
                    if ui:
                        _ui(self.status_set_step, step, state, detail)

                # ---- Wait for camera at new IP ----
                # v4.3 #15 fix — see classic wizard for full rationale. ICMP
                # first (cheap), HTTP probe via protocol.probe_unrestricted
                # as the reliable backup (works on all brands).
                ustep('verify_online', 'active')
                camera_reachable = False
                slog(f"Waiting for {cam_tag} at {static_ip}...")
                time.sleep(3)
                # v5.2.1 — real seconds. This counted LOOPS as seconds, and each
                # loop is a ping timeout + an HTTP probe + a sleep, so "60s" took
                # 8.5 minutes on Boss (2026-09-28). 180 s wall clock covers a
                # Bosch (~30 s to come back) and a slow Axis with margin.
                _vo_start = time.time()
                _vo_next_note = 15
                while not self.cancel_flag and time.time() - _vo_start < 180:
                    if self.ping_camera(static_ip, timeout_ms=1500):
                        camera_reachable = True
                        break
                    try:
                        p = self.protocol.probe_unrestricted(static_ip)
                        if p and (p.get('mac') or p.get('model')):
                            camera_reachable = True
                            slog(f"  Camera answered HTTP probe at {static_ip} (ICMP silent)")
                            break
                    except Exception:
                        pass
                    if time.time() - _vo_start >= _vo_next_note:
                        slog(f"  Still waiting... ({int(time.time() - _vo_start)}s)")
                        _vo_next_note += 15
                    time.sleep(1)
                wait_count = int(time.time() - _vo_start)

                if self.cancel_flag:
                    return

                if not camera_reachable:
                    slog(f"✗ Camera not responding at {static_ip} after {wait_count}s")
                    errors.append("unreachable")
                    ustep('verify_online', 'fail', f'{wait_count}s timeout')
                else:
                    slog(f"Camera online at {static_ip} (after {wait_count + 3}s)")
                    ustep('verify_online', 'ok', f'{wait_count + 3}s')
                    time.sleep(1)
                    # v5.3.0 — on site one camera answered on its new IP but
                    # refused its own password for a while after the restart.
                    # Give the login up to 20 s to settle before anything
                    # authenticated below is tried.
                    for _ in range(10):
                        try:
                            if self.protocol.test_password(static_ip, username, password):
                                break
                        except Exception:
                            pass
                        if self.cancel_flag:
                            return
                        time.sleep(2)

                # v4.3 #10: ONVIF user teardown — see classic wizard for full
                # rationale. New wizard's ProgramWizardDialog exposes the
                # "Keep ONVIF user" checkbox + optional custom user/password.
                # Behavior matrix:
                #   keep=False           → delete ONVIF root (default — clean state)
                #   keep=True, no creds  → don't delete, root remains
                #   keep=True, custom    → delete root, create custom (rename)
                if camera_reachable and hasattr(self.protocol, 'delete_onvif_user'):
                    keep_onvif = bool(opts.get('keep_onvif_user', False))
                    custom_u = (opts.get('onvif_username') or '').strip()
                    custom_p = (opts.get('onvif_password') or '').strip()
                    if not keep_onvif:
                        if self.protocol.delete_onvif_user(static_ip, password, 'root'):
                            slog("ONVIF user deleted — camera ends with VAPIX root only.")
                        else:
                            slog("⚠ ONVIF user delete failed — leftover ONVIF account on camera.")
                    elif custom_u and custom_p and hasattr(self.protocol, 'add_onvif_user'):
                        # Rename pattern: delete transient root, create operator-named user
                        if not self.protocol.delete_onvif_user(static_ip, password, 'root'):
                            slog("⚠ Could not delete ONVIF root before custom-user create — proceeding anyway.")
                        if self.protocol.add_onvif_user(static_ip, password, custom_u, custom_p):
                            slog(f"ONVIF user replaced: 'root' → '{custom_u}'.")
                        else:
                            slog(f"⚠ Could not create ONVIF user '{custom_u}' — camera may have NO ONVIF user.")
                    else:
                        slog("ONVIF user kept as 'root' (operator-requested).")

                # ---- Capture serial / MAC / image ----
                ustep('capture', 'active')
                serial = 'UNKNOWN'
                if camera_reachable:
                    serial = self.protocol.get_serial(static_ip, password)
                    slog(f"Serial: {serial}")
                    if serial and serial != 'UNKNOWN':
                        cam['serial'] = serial
                        if len(serial) == 12:
                            cam['mac'] = ':'.join(serial[j:j+2] for j in range(0, 12, 2))
                            slog(f"MAC: {cam['mac']}")
                    elif pinned_mac:
                        cam['mac'] = pinned_mac
                        slog(f"MAC (from ARP): {pinned_mac}")
                else:
                    if pinned_mac:
                        cam['mac'] = pinned_mac
                        mac_clean = pinned_mac.upper().replace(':', '').replace('-', '')
                        cam['serial'] = mac_clean
                        slog(f"MAC (from ARP): {pinned_mac}")
                        serial = mac_clean

                # v5.3.6 — a factory-fresh Bosch reports 'Bosch Camera (needs
                # initial password)' at discovery. That is not a model; it went
                # into programmed_cameras.csv for every CMH63 camera. Now that
                # the password is set, read the real one.
                if camera_reachable and _placeholder_model(actual_model) \
                        and getattr(self.protocol, 'BRAND_KEY', '') == 'bosch':
                    try:
                        _di = BoschRCP.get_device_info(static_ip, timeout=4, password=password) or {}
                        if _di.get('model') and not _placeholder_model(_di['model']):
                            actual_model = _di['model']
                            slog(f"Model: {actual_model}")
                    except Exception:
                        pass
                if _placeholder_model(cam.get('model')) and actual_model and not _placeholder_model(actual_model):
                    cam['model'] = actual_model
                if actual_model and not expected_model:
                    cam['model'] = actual_model

                if camera_reachable:
                    ustep('capture', 'active', 'picture…')
                    _t_img = time.time()
                    try:
                        img = self.protocol.get_image(static_ip, username, password)
                    except Exception as _ie:
                        img = None
                        slog(f"  Image: error {_ie!r}")
                    for _a in (getattr(self.protocol, 'last_image_attempts', None) or [])[-6:]:
                        slog(f"  Image try: {_a}")
                    if img:
                        _sz = ''
                        try:
                            _im = Image.open(BytesIO(img))
                            _sz = f"{_im.size[0]}x{_im.size[1]}"
                        except Exception:
                            pass
                        _mn = self.protocol._jpeg_mean(img) if hasattr(self.protocol, '_jpeg_mean') else None
                        slog(f"  Image: {len(img)} bytes {_sz}"
                             + (f", mean brightness {_mn:.0f}" if _mn is not None else '')
                             + f" after {time.time() - _t_img:.0f}s — shown in Camera Preview")
                        if ui:
                            _ui(self.status_set_preview, img)
                    else:
                        slog(f"  Image: NONE after {time.time() - _t_img:.0f}s (see the tries above)")
                        if ui:
                            _ui(self._status_preview_text, f"No picture from {cam_tag}\n(see the log)")
                    # Retry firmware with auth if we didn't get it before
                    if actual_firmware == 'UNKNOWN':
                        try:
                            fw = self.protocol.get_firmware(static_ip, password)
                            if fw and fw != 'UNKNOWN':
                                actual_firmware = fw
                                slog(f"Firmware: {actual_firmware}")
                                ustep('firmware', 'ok', actual_firmware)
                        except Exception:
                            pass
                    # 2026-05-03 — always read hostname back so the camera list
                    # populates even when "Set hostname" wasn't checked OR when
                    # set_hostname returned False but the change actually persisted.
                    if hasattr(self.protocol, 'verify_camera_state'):
                        try:
                            vstate = self.protocol.verify_camera_state(static_ip, password)
                            if vstate.get('actual_hostname') and not cam.get('hostname'):
                                cam['hostname'] = vstate['actual_hostname']
                                slog(f"Backfilled hostname from camera: {cam['hostname']}")
                        except Exception:
                            pass
                    # v5.3.0 — "done" means the extra users are on the camera
                    # too; a camera missing one is not done.
                    if add_additional_users and hasattr(self.protocol, 'user_exists'):
                        for eu in (self.additional_users_data.get_all() or []):
                            try:
                                present = self.protocol.user_exists(static_ip, password, eu['username'])
                            except Exception:
                                present = None
                            if present is False:
                                slog(f"  User '{eu['username']}' is missing — adding it")
                                if not self.protocol.add_user(static_ip, password, eu['username'], eu['password'], eu['role']):
                                    errors.append(f"user:{eu['username']}")

                if actual_firmware == 'UNKNOWN':
                    ustep('firmware', 'fail', 'UNKNOWN')

                cam['firmware'] = actual_firmware
                ustep('capture', 'ok', f"{serial} / {cam.get('mac', '?')}")

                # v5.1.0 — Switch Loading post-program MAC confirmation.
                # We programmed this row based on a MAC match at discovery.
                # Now that the camera is at its new IP, re-fetch its MAC and
                # verify it equals the CSV row's MAC. Catches the rare case
                # where two simultaneous programmings could swap configs
                # mid-flight, or where the post-program camera is somehow
                # a different one than we expected.
                if switch_loading_mode and 'verify_mac' in used_steps:
                    ustep('verify_mac', 'active')
                    expected_mac_norm = (cam.get('mac', '') or '').upper().replace(':', '').replace('-', '').replace('.', '')
                    seen_mac_raw = ''
                    if camera_reachable:
                        try:
                            probe2 = self.protocol.probe_unrestricted(static_ip)
                            seen_mac_raw = probe2.get('mac') or ''
                        except Exception:
                            seen_mac_raw = ''
                        if not seen_mac_raw:
                            seen_mac_raw = self.get_mac_from_arp(static_ip) or ''
                    seen_mac_norm = seen_mac_raw.upper().replace(':', '').replace('-', '').replace('.', '')
                    if not seen_mac_norm:
                        slog(
                            f"⚠ verify_mac: could not read MAC at {static_ip} — "
                            "treating as soft-fail (camera reachable but MAC not exposed by API/ARP).")
                        errors.append('verify_mac_unreadable')
                        ustep('verify_mac', 'fail', '(unreadable)')
                    elif seen_mac_norm == expected_mac_norm:
                        slog(f"✓ verify_mac: camera at {static_ip} reports MAC {seen_mac_raw} — matches CSV row")
                        ustep('verify_mac', 'ok', seen_mac_raw)
                    else:
                        slog(
                            f"✗ verify_mac: SLIP DETECTED at {static_ip}.\n"
                            f"    expected MAC: {cam.get('mac', '?')}\n"
                            f"    found    MAC: {seen_mac_raw}\n"
                            f"    Programming this row's config landed on the wrong camera. "
                            f"Likely cause: two cameras with the same factory IP racing the "
                            f"set_network step. Investigate before shipping this row.")
                        errors.append('mac_mismatch')
                        ustep('verify_mac', 'fail', f'got {seen_mac_raw}')

                with _fin_lock:
                    self.camera_data.save()
                _ui(self.refresh_camera_list)

                # v4.3 #13 — assign Building Reports sticker number if enabled
                br_label = ''
                with _fin_lock:
                    if br_enabled and ctx.get('br_counter') is not None and not errors:
                        br_label = str(ctx['br_counter'])
                        slog(f"Building Reports sticker: #{br_label}  ← peel and apply to {cam.get('name', cam_name)}")

                # ---- Write CSV row ----
                cam_mac = cam.get('mac', pinned_mac or '')
                with _fin_lock:
                    with open(OUTPUT_CSV, 'a', newline='') as f:
                        csv.writer(f).writerow([cam.get('name', cam_name), static_ip, serial, cam_mac,
                                               actual_model or expected_model, actual_firmware,
                                               br_label,
                                               datetime.now().isoformat()])

                # ---- Mark success/fail ----
                if 'unreachable' in errors:
                    with _fin_lock:
                        self._mark_cam_failed(cam, ', '.join(errors))
                        total_fail += 1
                        ok_n, fail_n = total_ok, total_fail
                    slog(f"\n*** {cam_tag} FAILED: {', '.join(errors)} ***")
                    if ui:
                        _ui(self.status_set_banner, f'FAILED  ({ok_n} OK / {fail_n} fail)',
                            f"{cam_tag} failed — plug in next camera", '#F44336')
                elif errors:
                    with _fin_lock:
                        self._mark_cam_failed(cam, ', '.join(errors))
                        total_fail += 1
                        ok_n, fail_n = total_ok, total_fail
                    slog(f"\n*** {cam_tag} PARTIAL FAIL: {', '.join(errors)} ***")
                    if ui:
                        _ui(self.status_set_banner, f'PARTIAL  ({ok_n} OK / {fail_n} fail)',
                            f"{cam_tag} had errors — plug in next camera", '#FF9800')
                else:
                    with _fin_lock:
                        try:
                            idx = self.camera_data.get_all().index(cam)
                            self.camera_data.mark_processed(idx)
                        except ValueError:
                            pass
                        total_ok += 1
                        ok_n, fail_n = total_ok, total_fail
                    slog(f"\n*** {cam_tag} COMPLETE ***")
                    # v4.5.1-beta2: extra-large + long-hold success callout —
                    # Brian asked for bigger/longer 'success' so a tech who
                    # looks away during programming doesn't return to find
                    # only "PLUG IN CAMERA" with no signal that the previous
                    # one finished. 60pt + 5s hold per ask.
                    # v5.3.3 — remember what this brand's cameras really are, so the
                    # next PLUG IN line can show a model when the list has none.
                    if actual_model and not _placeholder_model(actual_model):
                        self._wiz_last_model = actual_model
                    # v5.3.5 — auto DYMO label, from the model read off THIS camera.
                    try:
                        self._dymo_auto_enqueue(cam, static_ip, actual_model or expected_model or '')
                    except Exception as _de:
                        slog(f"  DYMO auto-print skipped: {_de}")
                    _title = f'✓  {cam_tag}  DONE'
                    _mdl = actual_model if not _placeholder_model(actual_model) else (
                        expected_model if not _placeholder_model(expected_model) else '')
                    _just = f"Just programmed {cam_tag}" + (f" - {_mdl}" if _mdl else '') + f" - {static_ip}"
                    _mdl = f'{_mdl} · ' if _mdl else ''
                    if ui:
                        _ui(self.status_set_banner_big, _title,
                            f'  {_just}  ·  ({ok_n} OK / {fail_n} fail) — plug in next camera  ',
                            '#4CAF50')
                    else:
                        done_n, _f, _i = _sl_counts()
                        _ui(self.status_set_banner_big, _title,
                            f'  {_mdl}{done_n} done · {len(remaining)} remaining  ', '#4CAF50')

            def _sl_submit(ctx):
                """Hand a programmed camera to the background pool; wait when the
                pool is full so no more than _sl_parallel are finishing at once."""
                while not self.cancel_flag:
                    with _fin_lock:
                        n = len(_sl_inflight)
                    if n < _sl_parallel:
                        break
                    time.sleep(1)
                with _fin_lock:
                    _sl_inflight[ctx['cam_name']] = time.time()
                _sl_refresh_counts()

                def _job():
                    try:
                        _finish(ctx, ui=False)
                    except Exception as e:
                        self.status_log(f"[{ctx['cam_name']}] ✗ finishing failed: {e!r}")
                        try:
                            with _fin_lock:
                                self._mark_cam_failed(ctx['cam'], f'finish: {e}')
                        except Exception:
                            pass
                    finally:
                        with _fin_lock:
                            _sl_inflight.pop(ctx['cam_name'], None)
                        _sl_last_progress[0] = time.time()
                        _sl_refresh_counts()
                _sl_pool.submit(_job)

            # v4.4.8 — Pre-flight: find any previously-configured cameras on
            # the programming NIC across common /24s and offer to factory-reset
            # them so they come back as fresh slots in the wait loop below.
            self._wizard_findreset_pass(opts)

            _ensure_output_csv_header()

            if wizard_log_path:
                self.status_log(f"Wizard run log: {wizard_log_path}")
            if br_enabled:
                self.status_log(f"Building Reports stickers: starting at #{br_counter}")
            self.status_log(f"Discovery mode: {discovery_mode}")
            if factory_ip:
                self.status_log(f"Factory IP: {factory_ip}")

            if discovery_mode in ('mdns', 'both'):
                self.status_log("Adding link-local route for camera discovery...")
                self.add_linklocal_route()

            # Bundled DHCP — session-level (v4.3). The server (if any) is
            # already running from the top-bar toggle; we just read its state.
            dhcp_enabled = bool(opts.get('dhcp_server_enabled'))
            dhcp_lease_ip = (opts.get('dhcp_lease_ip') or '').strip() or None
            self._bundled_dhcp = self.session_dhcp_server if dhcp_enabled else None
            if dhcp_enabled and dhcp_lease_ip:
                self.status_log(f"Bundled DHCP active — leasing {dhcp_lease_ip} (session)")

            remaining = list(cameras)
            programmed_count = 0
            seen_macs = set()
            consecutive_skips = 0
            # v4.5.1-beta4: per-MAC factory_reset failure counter. After
            # the same MAC fails reset 2 times in a row we stop hammering
            # the camera and tell the operator in plain English to paperclip
            # it. Field session 2026-05-05: KBO-033 / KBO-034 burned ~5min
            # each looping factory-reset → 401 → bail-this-slot → re-discover
            # → repeat 30+ times before the camera came back factory-clean.
            factory_reset_fail_count = {}

            # Banner suppression: only print "Waiting for camera N" once per real new
            # camera. When we re-enter the outer loop after waiting for the previous
            # camera to leave factory IP (already-programmed branch below), the slot
            # hasn't changed and the user shouldn't see "Waiting for camera 17: KBW-005"
            # flashing past — that was the 2026-04-30 bug. last_announced_name tracks
            # what we last announced; only re-announce when remaining[0] actually changes.
            last_announced_name = None

            while remaining and not self.cancel_flag:
                pinned_mac = None
                camera_ip = None
                # Initialized here, not just before the programming steps far
                # below: the factory-default-first block appends to `errors`
                # while still inside discovery. Binding it late raised
                # UnboundLocalError, which killed this worker thread with no
                # visible message and froze the status checklist mid-run.
                errors = []

                if switch_loading_mode:
                    # v5.1.0: Switch Loading — don't pre-announce a specific cam;
                    # we won't know which CSV row we're filling until discovery
                    # returns a MAC. Generic banner, set once per "slot."
                    next_cam = None
                    next_name = None
                    next_model = None
                    if last_announced_name != '__switch_loading__':
                        _ui(self.status_set_banner, 'LOOKING FOR ANY CAMERA',
                            f'Switch Loading — {len(remaining)} of {len(cameras)} remaining',
                            '#FF9800')
                        _ui(self.status_set_camera, '(awaiting MAC match)',
                            f'{programmed_count} of {len(cameras)} done · {len(remaining)} remaining')
                        _ui(self.status_reset_steps, used_steps)
                        _ui(self.status_set_step, 'discover', 'active')
                        self.status_log(f"\n{'=' * 50}")
                        self.status_log(f"Switch Loading: scanning for any of {len(remaining)} unprogrammed MACs...")
                        self.status_log(f"{'=' * 50}")
                        last_announced_name = '__switch_loading__'
                    else:
                        _ui(self.status_set_step, 'discover', 'active')
                else:
                    next_cam = remaining[0]
                    next_name = next_cam['name']
                    next_model = next_cam.get('model', '')

                    if next_name != last_announced_name:
                        # Real new slot — bump counter, print banner + log header.
                        programmed_count += 1
                        _ui(self.status_set_banner, 'PLUG IN CAMERA',
                            "Plug in: " + self._banner_cam_line(next_cam, next_model),
                            '#FF9800')
                        _ui(self.status_set_camera, self._cam_tag(next_cam),
                            f"{programmed_count - 1} of {len(cameras)} done · {len(remaining)} remaining")
                        _ui(self.status_reset_steps, used_steps)
                        _ui(self.status_set_step, 'discover', 'active')
                        self.status_log(f"\n{'=' * 50}")
                        # v5.3.6 — the INSTALL number, not the run counter (the
                        # counter read as 'camera 9' for install #10 = 'off by one').
                        self.status_log(f"Waiting for camera {self._cam_tag(next_cam)}  "
                                        f"({programmed_count} of {len(cameras)} this run)")
                        self.status_log(f"{'=' * 50}")
                        last_announced_name = next_name
                    else:
                        # Re-entry after wait-for-reboot. Stay quiet, just put discover step
                        # back to active state.
                        _ui(self.status_set_step, 'discover', 'active')

                # ---- Discovery phase ----
                # v4.4.8-beta9 — heartbeat so the operator sees the loop is alive.
                _wait_start = time.time()
                _last_heartbeat = _wait_start
                # v5.3.1 — a camera can appear on ANY DHCP while we wait (a
                # Bosch reset on the house LAN, 2026-11-29). DHCP snoop saw its
                # MAC, the neighbour table still held the old lease, one ping
                # failed and the MAC was dropped for good. Keep such MACs for
                # 3 minutes and re-find them by sweeping; and once a minute look
                # for any factory-fresh camera of this brand on reachable /24s.
                _wl_iface_idx = (selected_iface or {}).get('index') or self._get_interface_index()
                _pending_dhcp = {}
                _last_pending_check = 0.0
                _last_harvest = time.time()
                while not self.cancel_flag:
                    # v5.3.1 — DHCP-seen MAC re-found by sweep, then the periodic
                    # fresh-camera harvest (see _sweep_find_mac / _harvest_fresh_camera).
                    _now = time.time()
                    if _pending_dhcp and _now - _last_pending_check >= 15:
                        _last_pending_check = _now
                        _hit = None
                        for _pm, _pi in list(_pending_dhcp.items()):
                            if _pm in seen_macs or _now - _pi['t'] > 180:
                                _pending_dhcp.pop(_pm, None)
                                continue
                            _ip = self._sweep_find_mac(_pi['mac'], _pi.get('hint'), _wl_iface_idx)
                            if (_ip and not self._wrong_brand(_pi['mac'], _ip)
                                    and self.ping_camera(_ip, timeout_ms=1500)):
                                _hit = (_ip, _pi['mac'])
                                _pending_dhcp.pop(_pm, None)
                                break
                        if _hit:
                            camera_ip, pinned_mac = _hit
                            self.status_log(f"Camera (DHCP MAC re-found by sweep): {camera_ip}  MAC {pinned_mac}")
                            break
                    if not switch_loading_mode and _now - _last_harvest >= 60:
                        _last_harvest = _now
                        _hc = self._harvest_fresh_camera(_wl_iface_idx, seen_macs)
                        _last_harvest = time.time()
                        if _hc:
                            camera_ip, pinned_mac = _hc['ip'], _hc['mac']
                            self.status_log(
                                f"Camera (factory-fresh {self.protocol.BRAND_NAME} found while waiting): "
                                f"{camera_ip}  MAC {pinned_mac}")
                            break
                    # v5.2.1 — a factory-clean camera the pre-flight sweep
                    # already found goes first (see _preflight_clean_cams).
                    _handoff = None
                    for pc in list(getattr(self, '_preflight_clean_cams', None) or []):
                        pc_mac = (pc.get('mac') or '').upper().replace(':', '').replace('-', '')
                        if pc_mac and pc_mac in seen_macs:
                            continue
                        if self._wrong_brand(pc.get('mac', ''), pc.get('ip', '')):
                            continue
                        if pc.get('ip') and self.ping_camera(pc['ip'], timeout_ms=1000):
                            _handoff = pc
                            break
                    if _handoff:
                        self._preflight_clean_cams.remove(_handoff)
                        camera_ip = _handoff['ip']
                        pinned_mac = _handoff.get('mac', '')
                        self.status_log(f"Camera (pre-flight sweep): {camera_ip}  MAC {pinned_mac}")
                        break
                    # v4.6.0b8 — FASTEST path: the bundled DHCP server itself
                    # is the authoritative source of "camera just grabbed the
                    # lease". `lease_active` flips True the instant the
                    # server ACKs a REQUEST, and the b1 MAC filter ensures
                    # only camera-vendor OUIs ever get to that point.
                    # No need to ICMP-probe — the lease ACK IS the signal.
                    # Brian 4.6b1 test 2026-05-10: camera at .50 from
                    # 18:20:36 (DHCP ACK timestamp), toolkit took 42s of
                    # ping-based polling to find it via mDNS instead. FW 12
                    # cameras can ARP-probe for tens of seconds before
                    # responding to ICMP at the new IP, so ICMP-based
                    # polling is unreliable. Server-side lease state is
                    # instant and reliable.
                    if self._bundled_dhcp and dhcp_lease_ip:
                        try:
                            lease_active = bool(getattr(self._bundled_dhcp, 'lease_active', False))
                            lease_mac_from_server = getattr(self._bundled_dhcp, 'last_client_mac', '') or ''
                        except Exception:
                            lease_active = False
                            lease_mac_from_server = ''
                        if lease_active and lease_mac_from_server:
                            # MAC filter at the DHCP server already guarantees this is
                            # a camera-vendor MAC, but verify once more for safety.
                            if self._lease_holder_is_camera(lease_mac_from_server):
                                camera_ip = dhcp_lease_ip
                                self.status_log(f"Camera found at bundled DHCP lease {dhcp_lease_ip} (server says {lease_mac_from_server} is active)")
                                break
                        # Older slower path: ICMP probe as fallback when the
                        # lease isn't active yet (e.g. server just started,
                        # camera hasn't requested DHCP yet, or camera is on a
                        # static IP at the lease address from a previous run).
                        if self.ping_camera(dhcp_lease_ip, timeout_ms=1000):
                            lease_mac = self._mac_for_ip(dhcp_lease_ip)
                            if not self._lease_holder_is_camera(lease_mac):
                                self.status_log(
                                    f"  Lease {dhcp_lease_ip} is held by "
                                    f"{lease_mac or '?'} — not a {self.protocol.BRAND_NAME} camera, "
                                    f"ignoring and continuing to wait")
                                time.sleep(2)
                            else:
                                camera_ip = dhcp_lease_ip
                                self.status_log(f"Camera found at bundled DHCP lease {dhcp_lease_ip}")
                                break

                    if discovery_mode in ('factory', 'both'):
                        # b12 — require HTTP confirmation, not just ICMP. Older
                        # Axis cams ICMP-respond on 192.168.0.90 briefly during
                        # boot, then move to DHCP/link-local. A naive ping-only
                        # check latches onto that ghost and the wizard chases
                        # an empty IP for the rest of the run (Brian, 2026-05-03).
                        if factory_ip and self.ping_camera(factory_ip, timeout_ms=1000):
                            probe = self.protocol.probe_unrestricted(factory_ip)
                            if probe.get('model') or probe.get('firmware'):
                                camera_ip = factory_ip
                                self.status_log(f"Camera found at factory IP {factory_ip}")
                                break
                            else:
                                self.status_log(
                                    f"  (ICMP at {factory_ip} but no HTTP — boot blip, ignoring)")

                    if discovery_mode in ('mdns', 'both'):
                        dhcp_found_mac = None
                        try:
                            dhcp_cams = AxisDHCPDiscovery.discover(timeout=3)
                            for dc in dhcp_cams:
                                dc_mac = dc.get('mac', '').upper().replace(':', '').replace('-', '')
                                if dc_mac and dc_mac not in seen_macs:
                                    dhcp_found_mac = dc.get('mac', '')
                                    self.status_log(f"DHCP broadcast: {dc.get('model', '?')} MAC {dhcp_found_mac}")
                                    self.add_linklocal_route()
                                    break
                        except Exception:
                            pass

                        # v5.1.0b8 — Switch Loading "fire and forget": DHCP
                        # gave us a MAC. Axis cameras in factory state listen
                        # at 192.168.0.90 even when multiple are plugged in
                        # simultaneously. ARP-pin the discovered MAC to that
                        # IP — our traffic to .90 now goes specifically to
                        # this MAC regardless of who else is ARP-claiming it
                        # on the wire — and proceed to programming. No
                        # discovery dance, no neighbor-table dependency, no
                        # multicast voodoo. Per Brian: "Mac found > arp pin
                        # mac --> factory_ip > fire programmer."
                        if switch_loading_mode and dhcp_found_mac and not camera_ip:
                            try:
                                pinned_ok = self.arp_pin(factory_ip, dhcp_found_mac)
                                if pinned_ok:
                                    self.status_log(
                                        f"  ARP-pinned {dhcp_found_mac} → {factory_ip} "
                                        f"(switch_loading fire-and-forget)")
                                else:
                                    self.status_log(
                                        f"  ⚠ arp_pin returned False — need admin? "
                                        f"Proceeding anyway and letting HTTP fail-fast tell us.")
                                # Set the slot and bail out of discovery. The
                                # programming pipeline takes over from here.
                                camera_ip = factory_ip
                                pinned_mac = dhcp_found_mac
                                break
                            except Exception as _ap_e:
                                self.status_log(f"  [diag] arp_pin error: {_ap_e!r}")

                        # v5.1.0b4 — reverse ARP lookup: cameras emit
                        # ARP-ANNOUNCE for their link-local self-assigned IPs
                        # (RFC 3927) so the OS neighbor table almost always
                        # already knows the MAC↔IP binding even before mDNS
                        # comes around in its window. Pivot DHCP MAC → IP via
                        # Get-NetNeighbor on the selected NIC and use it
                        # directly. Scoped to the chosen interface so we
                        # don't pick up the same MAC's stale entry from
                        # another NIC.
                        if dhcp_found_mac and not camera_ip:
                            try:
                                iface_alias = None
                                if selected_iface:
                                    iface_alias = (selected_iface.get('alias')
                                                   or selected_iface.get('name')
                                                   or selected_iface.get('label'))
                                self.status_log(
                                    f"  [diag] reverse-ARP lookup: MAC {dhcp_found_mac} "
                                    f"on iface={iface_alias!r}")
                                neighbor_ip = self.get_ip_from_neighbor_for_mac(
                                    dhcp_found_mac, iface_alias=iface_alias)
                                if not neighbor_ip and iface_alias:
                                    # Fall back to system-wide lookup if scoped lookup empty
                                    neighbor_ip = self.get_ip_from_neighbor_for_mac(dhcp_found_mac)
                                    if neighbor_ip:
                                        self.status_log(
                                            f"  [diag] found in system-wide neighbor table at {neighbor_ip}")
                                if not neighbor_ip:
                                    # v5.1.0b5: provoke ARP — Windows doesn't auto-fill
                                    # neighbor table from unsolicited ARP-ANNOUNCE, but
                                    # mDNS/SSDP responses we've seen DO populate it as a
                                    # side effect because they unicast to our IP. Force
                                    # the issue with a quick mDNS ping query — cameras
                                    # answer unicast, OS captures their IP/MAC.
                                    self.status_log(
                                        f"  [diag] not in neighbor table — provoking via mDNS query")
                                    # Refresh discovery_ips in case link-local route
                                    # was added between wizard start and now.
                                    _provoke_ips = []
                                    if getattr(self, '_linklocal_route_active', False):
                                        _provoke_ips.append('169.254.100.1')
                                    if wizard_iface_ip:
                                        _provoke_ips.append(wizard_iface_ip)
                                    try:
                                        AxisMDNSDiscovery.discover(timeout=2, iface_ip=_provoke_ips)
                                    except Exception:
                                        pass
                                    neighbor_ip = self.get_ip_from_neighbor_for_mac(
                                        dhcp_found_mac, iface_alias=iface_alias)
                                    if not neighbor_ip:
                                        neighbor_ip = self.get_ip_from_neighbor_for_mac(dhcp_found_mac)
                                    if neighbor_ip:
                                        self.status_log(
                                            f"  [diag] provoke worked — neighbor table now has {neighbor_ip}")
                                if neighbor_ip:
                                    if neighbor_ip.startswith('169.254.'):
                                        self.add_linklocal_route()
                                    if self.ping_camera(neighbor_ip, timeout_ms=1500):
                                        camera_ip = neighbor_ip
                                        pinned_mac = dhcp_found_mac
                                        self.status_log(
                                            f"Camera (neighbor table): {neighbor_ip}  MAC {dhcp_found_mac}")
                                        break
                                    else:
                                        self.status_log(
                                            f"  Neighbor table has {dhcp_found_mac} at {neighbor_ip} "
                                            f"but ping failed — will re-find it by sweep for 3 min")
                                        _pending_dhcp.setdefault(
                                            _normalize_mac(dhcp_found_mac),
                                            {'mac': dhcp_found_mac, 'hint': neighbor_ip, 't': time.time()})
                                else:
                                    self.status_log(
                                        f"  [diag] still no neighbor entry for {dhcp_found_mac} after provoke — "
                                        f"will re-find it by sweep for 3 min")
                                    _pending_dhcp.setdefault(
                                        _normalize_mac(dhcp_found_mac),
                                        {'mac': dhcp_found_mac, 'hint': None, 't': time.time()})
                            except Exception as _e:
                                self.status_log(f"  [diag] reverse-ARP error: {_e!r}")

                        if dhcp_found_mac and not camera_ip:
                            try:
                                if self.ping_camera(factory_ip, timeout_ms=1000):
                                    info = self.protocol.get_discovery_info(factory_ip, timeout=2)
                                    if info:
                                        camera_ip = factory_ip
                                        pinned_mac = dhcp_found_mac
                                        self.status_log(f"Camera at {factory_ip}  Model: {info.get('model', '?')}")
                                        break
                            except Exception:
                                pass

                        if not camera_ip:
                            try:
                                resolved_cams = self._resolve_linklocal_cameras(
                                    target_mac=dhcp_found_mac, timeout=4)
                                for mc in resolved_cams:
                                    mc_ip = mc.get('ip', '')
                                    mc_mac = mc.get('mac', '').upper().replace(':', '').replace('-', '')
                                    if mc_mac and mc_mac in seen_macs:
                                        continue
                                    if self._wrong_brand(mc.get('mac', ''), mc_ip):
                                        continue
                                    if mc_ip and self.ping_camera(mc_ip, timeout_ms=1000):
                                        camera_ip = mc_ip
                                        pinned_mac = mc.get('mac', '')
                                        self.status_log(f"Camera at {mc_ip}  Model: {mc.get('model', '?')}")
                                        break
                                if camera_ip:
                                    break
                            except Exception:
                                pass

                        # v5.1.0b7 — L2 raw capture via scapy/npcap. Tried FIRST
                        # because it bypasses Windows OS multicast routing
                        # entirely. Catches SSDP NOTIFY, mDNS responses, and
                        # Axis-OUI ARP/ANNOUNCE packets at the wire level.
                        if not camera_ip:
                            try:
                                # v5.2.1 — Auto-detect has no selected_iface; use the detected one
                                _l2_iface_idx = (selected_iface or {}).get('index') or self._get_interface_index()
                                self.status_log(
                                    f"  [diag] L2 sniff starting (iface_idx={_l2_iface_idx})")
                                l2_cams = AxisL2Discovery.discover(
                                    timeout=4,
                                    iface_ip=wizard_iface_ip,
                                    iface_index=_l2_iface_idx)
                                _l2_err = getattr(AxisL2Discovery, '_last_error', None)
                                _l2_resolved = getattr(AxisL2Discovery, '_last_iface', None)
                                self.status_log(
                                    f"  [diag] L2 sniff returned {len(l2_cams)} hit(s) "
                                    f"(iface={_l2_resolved!r}"
                                    + (f", err={_l2_err}" if _l2_err else "")
                                    + ")")
                                for lc in l2_cams:
                                    lc_ip = lc.get('ip', '')
                                    lc_mac = lc.get('mac', '').upper().replace(':', '').replace('-', '')
                                    if lc_mac and lc_mac in seen_macs:
                                        continue
                                    if not lc_ip:
                                        continue
                                    if lc_ip.startswith('169.254.'):
                                        self.add_linklocal_route()
                                    elif not self._ensure_route_to_camera(lc_ip):
                                        continue
                                    if self._wrong_brand(lc.get('mac', ''), lc_ip):
                                        continue
                                    if self.ping_camera(lc_ip, timeout_ms=1000):
                                        camera_ip = lc_ip
                                        pinned_mac = lc.get('mac', '')
                                        self.status_log(
                                            f"Camera (L2 {lc.get('proto','?')}): {lc_ip}  MAC {pinned_mac}"
                                            + (f"  {lc.get('model','')}" if lc.get('model') else ''))
                                        break
                                if camera_ip:
                                    break
                            except Exception as _l2e:
                                self.status_log(f"  [diag] L2 sniff exception: {_l2e!r}")

                        if not camera_ip:
                            try:
                                # v5.1.0b6 — refresh + use multi-IP list so we
                                # join multicast on the link-local logical
                                # subnet (where the cameras live) too.
                                _disc_ips = []
                                if getattr(self, '_linklocal_route_active', False):
                                    _disc_ips.append('169.254.100.1')
                                if wizard_iface_ip:
                                    _disc_ips.append(wizard_iface_ip)
                                mdns_cams = AxisMDNSDiscovery.discover(timeout=2, iface_ip=_disc_ips)
                                for mc in mdns_cams:
                                    mc_ip = mc.get('ip', '')
                                    mc_mac = mc.get('mac', '').upper().replace(':', '').replace('-', '')
                                    if mc_mac and mc_mac in seen_macs:
                                        continue
                                    if mc_ip:
                                        if mc_ip.startswith('169.254.'):
                                            self.add_linklocal_route()
                                        elif not self._ensure_route_to_camera(mc_ip):
                                            continue  # v4.4.7 — no route, operator declined or admin missing
                                    if self._wrong_brand(mc.get('mac', ''), mc_ip):
                                        continue
                                    if mc_ip and self.ping_camera(mc_ip, timeout_ms=1000):
                                        camera_ip = mc_ip
                                        pinned_mac = mc.get('mac', '')
                                        self.status_log(f"Camera (mDNS): {mc_ip}  Model: {mc.get('model', '?')}")
                                        break
                                if camera_ip:
                                    break
                            except Exception:
                                pass

                        # v5.1.1 — SSDP/UPnP discovery (the protocol AXIS IP
                        # Utility relies on most heavily). Axis cameras
                        # announce themselves loudly via SSDP NOTIFY and
                        # answer SSDP M-SEARCH, often before mDNS catches up.
                        # IP-bound to the selected NIC so multi-NIC hosts
                        # see link-local cameras on the right wire.
                        if not camera_ip:
                            try:
                                # v5.1.0b6 — pass multi-IP list so we join SSDP
                                # multicast on both link-local AND routable
                                # subnets sharing the physical wire.
                                _ssdp_ips = []
                                if getattr(self, '_linklocal_route_active', False):
                                    _ssdp_ips.append('169.254.100.1')
                                if wizard_iface_ip:
                                    _ssdp_ips.append(wizard_iface_ip)
                                self.status_log(
                                    f"  [diag] SSDP discover starting (iface_ips={_ssdp_ips})")
                                ssdp_cams = AxisSSDPDiscovery.discover(
                                    timeout=3, iface_ip=_ssdp_ips)
                                _sl_bound = getattr(AxisSSDPDiscovery, '_last_bound_to_port', None)
                                _sl_err = getattr(AxisSSDPDiscovery, '_last_bind_error', None)
                                self.status_log(
                                    f"  [diag] SSDP returned {len(ssdp_cams)} candidate(s) "
                                    f"(bound_port_1900={_sl_bound}"
                                    + (f", bind_err={_sl_err}" if _sl_err else "")
                                    + ")")
                                for sc in ssdp_cams:
                                    sc_ip = sc.get('ip', '')
                                    if not sc_ip:
                                        continue
                                    # SSDP gives us an IP — resolve MAC via ARP.
                                    sc_mac = self.get_mac_from_arp(sc_ip) or ''
                                    sc_mac_norm = sc_mac.upper().replace(':', '').replace('-', '')
                                    if sc_mac_norm and sc_mac_norm in seen_macs:
                                        continue
                                    if sc_ip.startswith('169.254.'):
                                        self.add_linklocal_route()
                                    elif not self._ensure_route_to_camera(sc_ip):
                                        continue
                                    if self._wrong_brand(sc_mac, sc_ip):
                                        continue
                                    if self.ping_camera(sc_ip, timeout_ms=1000):
                                        camera_ip = sc_ip
                                        pinned_mac = sc_mac
                                        self.status_log(
                                            f"Camera (SSDP): {sc_ip}  "
                                            f"{sc.get('model','?')}  via {sc.get('server','')[:40]}")
                                        break
                                if camera_ip:
                                    break
                            except Exception:
                                pass

                    time.sleep(1)
                    # v4.4.8-beta9 — heartbeat (status_log so it shows in the
                    # step-by-step UI's log pane).
                    _now = time.time()
                    if _now - _last_heartbeat >= 15:
                        _elapsed = int(_now - _wait_start)
                        _modes = []
                        if self._bundled_dhcp and dhcp_lease_ip:
                            _modes.append(f"bundled DHCP lease {dhcp_lease_ip}")
                        if discovery_mode in ('factory', 'both'):
                            _modes.append(f"factory IP {factory_ip}")
                        if discovery_mode in ('mdns', 'both'):
                            _modes.append("DHCP snoop + mDNS (link-local)")
                        _heartbeat_target = '(any unprogrammed camera in CSV)' if switch_loading_mode else next_name
                        self.status_log(f"  ...still searching for {_heartbeat_target} ({_elapsed}s) — checking: {', '.join(_modes)}. Plug in / reboot to trigger fresh DHCP DISCOVER.")
                        _last_heartbeat = _now
                        if switch_loading_mode:
                            # the background finishers flash DONE over this banner; put it back
                            _ui(self.status_set_banner, 'LOOKING FOR ANY CAMERA',
                                f'Switch Loading — {len(remaining)} of {len(cameras)} remaining', '#FF9800')
                            _sl_refresh_counts()
                            # v5.3.0 — idle exit: nothing new for N minutes and nothing
                            # finishing in the background = this pass is over. The run
                            # used to sit here forever on one missing camera.
                            with _fin_lock:
                                _busy = len(_sl_inflight)
                            if _sl_idle_s and not _busy and (_now - _sl_last_progress[0]) > _sl_idle_s:
                                _sl_idle_stop[0] = True
                                self.status_log(f"Nothing new for {int((_now - _sl_last_progress[0]) // 60)} min — finishing this pass.")
                                break

                if self.cancel_flag or _sl_idle_stop[0]:
                    break

                # ---- MAC freshness gate (v4.3 #9) ----
                # Don't announce "programming new camera" until the backend has
                # confirmed the discovered camera's MAC is NOT in seen_macs.
                # Brian 2026-05-03: previous fix (pre_probe + seen_macs) leaked
                # because if probe FAILED to return a MAC at all, the seen_macs
                # check was silently bypassed. Inverted logic: REQUIRE a fresh
                # MAC before proceeding. No fresh MAC → keep polling silently.
                # This also covers the "camera doing a quick reset, transient
                # appearance during reboot" case Brian flagged: the just-
                # programmed cam keeps showing up, but its MAC stays in
                # seen_macs, so the wizard quietly waits until operator
                # actually unplugs A and plugs in B.
                mac_settled = False
                last_heartbeat = time.time()
                while not self.cancel_flag and not mac_settled:
                    pre_probe = self.protocol.probe_unrestricted(camera_ip)
                    mac = pre_probe.get('mac')
                    # b11 — fall back to ARP when probe doesn't return a MAC.
                    # Older Axis firmware (FW 10.x) responds to basicdeviceinfo
                    # but doesn't expose SerialNumber → probe returns mac=None
                    # and the freshness gate hangs forever. ARP is the truth
                    # source; the camera just answered ICMP from us.
                    if not mac:
                        mac = self.get_mac_from_arp(camera_ip)
                    # v4.6.0b12 — last-resort fallback: when bundled DHCP fed
                    # us this camera, the server already KNOWS the MAC from
                    # the DHCP REQUEST. Probe_unrestricted may return empty
                    # mac during the camera's HTTP-not-yet-ready window post
                    # DHCP ACK (FW 12 ARP-probe phase, etc.) and ARP cache
                    # may not be populated yet either. The server-side
                    # last_client_mac is authoritative. Brian's 4.6b11 test
                    # 2026-05-10 hit exactly this: 'No MAC from ARP' even
                    # though session_dhcp_server.last_client_mac was set
                    # to the correct value 8 seconds prior. Use it.
                    if not mac:
                        try:
                            srv = getattr(self, '_bundled_dhcp', None)
                            if srv and camera_ip == dhcp_lease_ip:
                                fallback_mac = getattr(srv, 'last_client_mac', '') or ''
                                if fallback_mac:
                                    mac = fallback_mac
                        except Exception:
                            pass
                    if mac:
                        mac_norm = mac.upper().replace(':', '').replace('-', '')
                        if mac_norm not in seen_macs:
                            # Fresh camera! Proceed.
                            pinned_mac = mac
                            mac_settled = True
                            break
                    # b11 — when seen_macs is empty (first iteration of the
                    # run), there's nothing this MAC could be stale against.
                    # Don't wait for a MAC we may never get — proceed and let
                    # downstream ARP-pin handle MAC resolution.
                    elif not seen_macs:
                        pinned_mac = None  # ARP pin step below will populate
                        mac_settled = True
                        break
                    # MAC unreachable OR stale → keep waiting silently
                    if not self.ping_camera(camera_ip, timeout_ms=1000):
                        # Camera left this IP — re-discover (might be a new IP now)
                        self.status_log(f"Camera left {camera_ip} — re-running discovery...")
                        camera_ip = None
                        pinned_mac = None
                        _ui(self.status_set_step, 'discover', 'active')
                        break
                    # Heartbeat every 30s so operator knows we're alive
                    now_t = time.time()
                    if now_t - last_heartbeat >= 30:
                        seen_str = (mac.upper() if mac else 'unreadable')
                        self.status_log(f"  Waiting for new camera... (current at {camera_ip}: {seen_str} — already programmed; unplug + plug next)")
                        last_heartbeat = now_t
                    time.sleep(2)

                if not mac_settled:
                    # Inner loop bailed via re-discover OR cancel — outer loop continues
                    continue

                _ui(self.status_set_step, 'discover', 'ok', camera_ip)

                # v5.1.0 — Switch Loading early MAC gate.
                # Critical: this runs BEFORE any mutating action (no
                # factory-reset, no auth changes, no network config). If the
                # discovered camera's MAC isn't in the loaded CSV, it's a
                # production camera that doesn't belong to this job and we
                # leave it alone. Idempotent across re-runs because already-
                # programmed CSV rows are absent from `remaining`.
                if switch_loading_mode:
                    norm_pinned = (pinned_mac or '').upper().replace(':', '').replace('-', '').replace('.', '')
                    sl_match_idx = None
                    if norm_pinned:
                        for sl_idx, sl_c in enumerate(remaining):
                            sl_c_mac = (sl_c.get('mac', '') or '').upper().replace(':', '').replace('-', '').replace('.', '')
                            if sl_c_mac and sl_c_mac == norm_pinned:
                                sl_match_idx = sl_idx
                                break
                    if sl_match_idx is None:
                        # Unknown MAC — not in this job's CSV. Don't touch it.
                        if norm_pinned:
                            seen_macs.add(norm_pinned)
                        self.status_log(
                            f"  Skipping {pinned_mac or '(no MAC)'} at {camera_ip} — not in loaded CSV "
                            f"({len(remaining)} of {len(cameras)} still to program)")
                        self.arp_unpin(camera_ip)
                        _ui(self.status_set_step, 'discover', 'active')
                        time.sleep(1)
                        continue
                    # MAC matched — promote the cam from remaining and announce.
                    next_cam = remaining[sl_match_idx]
                    next_name = next_cam.get('name', '?')
                    next_model = next_cam.get('model', '')
                    programmed_count += 1
                    _sl_last_progress[0] = time.time()
                    self.status_log(
                        f"  ✓ MAC {pinned_mac} matches CSV row '{next_name}' "
                        f"(#{next_cam.get('number','?')})"
                        + (f" — switch {next_cam.get('switch')} port {next_cam.get('port')}" if next_cam.get('port') else '')
                        + " — programming")
                    _ui(self.status_set_camera, self._cam_tag(next_cam),
                        f"{programmed_count - 1} of {len(cameras)} done · {len(remaining)} remaining")

                _ui(self.status_set_banner, 'PROGRAMMING…',
                    f"{self._cam_tag(next_cam)}  →  working on it", '#2196F3')

                # ---- Factory-default-before-program (v4.3 reuse-camera workflow) ----
                # Operator opted to wipe the camera before applying the new
                # config. Wipes via the existing root password they provided.
                # Solves the case where Brian's reusing a camera from a prior
                # site (has old password + old config) and wants a clean program.
                # Also addresses the "couldn't hold the factory-reset button
                # before wizard wrote to it" race — wizard does the wipe FOR you.
                factory_first = bool(opts.get('factory_first', False))
                existing_pwd = opts.get('existing_root_pwd') or ''
                if factory_first and existing_pwd and hasattr(self.protocol, 'factory_reset'):
                    # Skip the reset if the camera is ALREADY factory-clean.
                    # v4.5.1 fix: the old detection trusted a 401 from
                    # restart.cgi+existing_pwd as proof of "no users yet."
                    # That's ambiguous — a 401 also fires when root EXISTS
                    # but our existing_pwd is wrong, leading to a false
                    # positive that broke create_initial_user (also 401)
                    # and bailed the slot mid-job (P3267-LV / FW 10.12.240,
                    # 2026-05-05).
                    # New detection requires a POSITIVE factory signal:
                    # either (a) the existing_pwd actually authenticates
                    # successfully (camera is not factory but creds work,
                    # we'll change_password later) — bail this branch and
                    # let the reset path or the auth-fallback handle it; OR
                    # (b) the camera responds 200 to an unauthenticated
                    # bootstrap probe that ONLY a true factory cam answers.
                    already_factory = False
                    try:
                        if hasattr(self.protocol, 'is_factory_state'):
                            already_factory = bool(self.protocol.is_factory_state(camera_ip, existing_pwd))
                        elif hasattr(self.protocol, 'BRAND_KEY') and self.protocol.BRAND_KEY == 'axis':
                            # Probe 1: no-auth basicdeviceinfo (proves L7 alive).
                            r1 = requests.post(
                                f"http://{camera_ip}/axis-cgi/basicdeviceinfo.cgi",
                                json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                                timeout=4)
                            if r1.status_code == 200:
                                # Probe 2: positive factory signal — pwdgrp.cgi
                                # action=list with NO auth. On FW 11+ factory
                                # cams this responds 200 (no users to list yet).
                                # On any configured cam: 401. Distinguishes
                                # truly clean from "wrong-pwd-on-configured."
                                # FW 10.x factory cams 401 here too — they
                                # require auth even on the bootstrap call —
                                # but that's fine: we'll fall through to the
                                # reset path, which will succeed if existing_pwd
                                # works, and otherwise the new bootstrap
                                # auth-fallback in create_initial_user picks it
                                # up downstream.
                                try:
                                    r2 = requests.get(
                                        f"http://{camera_ip}/axis-cgi/pwdgrp.cgi",
                                        params={"action": "list"},
                                        timeout=4)
                                    if r2.status_code == 200:
                                        already_factory = True
                                except Exception:
                                    pass
                    except Exception:
                        pass
                    if already_factory:
                        # Already factory — keep camera_ip as-is, skip the
                        # whole reset+wait dance. Programming proceeds normally.
                        self.status_log("  ✓ Camera is already factory-clean — skipping reset")
                    else:
                        # v4.5.1-beta4: cap the bail-and-retry loop. After 2
                        # consecutive factory_reset failures for the same MAC,
                        # stop hammering and pause for 30s with clear plain-
                        # English instructions, then keep waiting (don't bail
                        # the whole wizard, just stop the spam). Lets the
                        # operator paperclip-reset the camera in peace.
                        mac_key = (pinned_mac or '').upper().replace(':', '').replace('-', '')
                        prior_fails = factory_reset_fail_count.get(mac_key, 0)

                        self.status_log(f"Factory-resetting {pinned_mac} via existing password...")
                        if not self.protocol.factory_reset(camera_ip, existing_pwd):
                            self.status_log("  ✗ Factory reset failed — wrong existing password? skipping this attempt and continuing to wait")
                            errors.append('factory_reset_failed')
                            new_fails = prior_fails + 1
                            factory_reset_fail_count[mac_key] = new_fails
                            if new_fails >= 2:
                                self.status_log(
                                    f"  ⚠ {pinned_mac} has failed factory-reset {new_fails}× in a row.")
                                self.status_log(
                                    f"  ⚠ The 'existing password' you provided isn't accepted by this camera.")
                                self.status_log(
                                    f"  ⚠ ACTION: paperclip-reset the camera (hold the button for ~10s")
                                self.status_log(
                                    f"  ⚠         until the LED blinks amber, then release). The wizard")
                                self.status_log(
                                    f"  ⚠         will pick it up at {self.protocol.FACTORY_IP} once it's back.")
                                self.status_log(
                                    f"  ⚠ Pausing 30s before re-checking — paperclip now.")
                                # Quiet wait. Don't bounce back to outer loop;
                                # let the camera come back to factory state
                                # without retry-spam. Reset the per-MAC counter
                                # so we don't immediately re-trip after the
                                # paperclip when it shows up factory-clean.
                                factory_reset_fail_count[mac_key] = 0
                                for _ in range(30):
                                    if self.cancel_flag:
                                        break
                                    time.sleep(1)
                            continue

                        self.status_log("  ✓ Reset issued.")
                        old_ip = camera_ip
                        target_mac_norm = pinned_mac.upper().replace(':', '').replace('-', '')
                        camera_ip = None

                        # Phase A — confirm the reset actually took.
                        # The camera answers ICMP for several seconds before
                        # reboot kicks in. Without this gate we accept the
                        # still-pre-reset camera as "back" instantly (Brian
                        # 2026-05-03: every event in the same second).
                        self.status_log("  Waiting for camera to go offline (confirming reset)...")
                        went_down = False
                        for _ in range(30):  # up to ~60s
                            if self.cancel_flag: break
                            if not self.ping_camera(old_ip, timeout_ms=800):
                                went_down = True
                                break
                            time.sleep(2)
                        if self.cancel_flag:
                            continue
                        if went_down:
                            self.status_log("  ✓ Camera offline. Waiting for it to come back...")
                        else:
                            self.status_log(f"  ⚠ Camera at {old_ip} never went offline — reset may not have applied; will still try to find it by MAC")

                        # Phase B — re-discover. When the bundled DHCP server
                        # is on, the camera lands deterministically at the
                        # lease IP. Otherwise fall back to old_ip + factory
                        # fallback + mDNS.
                        deadline = time.time() + 120
                        rendezvous_ips = []
                        if self._bundled_dhcp and dhcp_lease_ip:
                            rendezvous_ips.append(dhcp_lease_ip)
                        # The brand's own factory address, not Axis's. Polling
                        # 192.168.0.90 during a Bosch run meant the camera
                        # never "came back" and the slot always bailed at 120s.
                        rendezvous_ips.extend([old_ip, factory_ip, self.protocol.FACTORY_IP])
                        while time.time() < deadline and not self.cancel_flag:
                            for try_ip in rendezvous_ips:
                                if not try_ip:
                                    continue
                                if self.ping_camera(try_ip, timeout_ms=800):
                                    p = self.protocol.probe_unrestricted(try_ip)
                                    p_mac = (p.get('mac') or '').upper().replace(':', '').replace('-', '')
                                    if p_mac == target_mac_norm:
                                        camera_ip = try_ip
                                        if try_ip == dhcp_lease_ip:
                                            self.status_log(f"  ✓ Camera grabbed our DHCP lease at {camera_ip}")
                                        break
                            if camera_ip:
                                break
                            # mDNS only when DHCP isn't doing the rendezvous
                            if not self._bundled_dhcp:
                                try:
                                    mdns_cams = AxisMDNSDiscovery.discover(timeout=4)
                                    for cam in mdns_cams:
                                        cam_mac_norm = (cam.get('mac') or '').upper().replace(':', '').replace('-', '')
                                        if cam_mac_norm == target_mac_norm and cam.get('ip'):
                                            camera_ip = cam['ip']
                                            self.status_log(f"  ✓ Found via mDNS at {camera_ip}")
                                            break
                                except Exception:
                                    pass
                            if camera_ip:
                                break
                            time.sleep(2)

                        if not camera_ip:
                            self.status_log("  ✗ Camera didn't reappear within 120s — bailing this slot")
                            errors.append('factory_reset_no_return')
                            # v5.3.1 — if it was a pre-flight handoff (or any
                            # camera we know by MAC), its handoff entry is
                            # already used up and nothing else would ever look
                            # at it again. Put it back once so the wait loop
                            # re-checks it where it was.
                            _ra = getattr(self, '_handoff_readded', None)
                            if _ra is None:
                                _ra = self._handoff_readded = set()
                            if target_mac_norm and target_mac_norm not in _ra and old_ip:
                                _ra.add(target_mac_norm)
                                self._preflight_clean_cams = list(getattr(self, '_preflight_clean_cams', None) or [])
                                self._preflight_clean_cams.append({'ip': old_ip, 'mac': pinned_mac or ''})
                                self.status_log(f"  ↻ Will look for {pinned_mac} at {old_ip} again")
                            continue
                        self.status_log(f"  ✓ Camera back at {camera_ip} (factory state)")

                # ---- ARP pin ----
                _ui(self.status_set_step, 'pin', 'active')
                if not pinned_mac:
                    pinned_mac = self.get_mac_from_arp(camera_ip)
                if pinned_mac:
                    if pinned_mac.upper().replace(':', '').replace('-', '') in seen_macs:
                        # Previously-programmed camera is still on the factory IP because it
                        # hasn't finished rebooting yet. Wait IN PLACE until it's gone — DO NOT
                        # bounce back to the outer loop, that re-banners and increments the
                        # camera counter every 3s ("Waiting for camera 17: KBW-005" flashing).
                        # Bug fix 2026-04-30 — Brian saw the toolkit appear to flash through
                        # 17 cameras in seconds after one real success.
                        self.status_log(f"MAC {pinned_mac} just programmed — waiting for it to leave factory IP {camera_ip}...")
                        self.arp_unpin(camera_ip)
                        _ui(self.status_set_step, 'pin', 'pending', 'reboot...')
                        wait_start = time.time()
                        last_heartbeat = wait_start
                        while not self.cancel_flag:
                            # Camera off factory IP? -> previous one rebooted, retry discovery
                            if not self.ping_camera(camera_ip, timeout_ms=800):
                                self.status_log(f"  Old camera left factory IP after {int(time.time() - wait_start)}s — ready for next one")
                                break
                            # Same MAC still there? Heartbeat every 30s, then keep waiting.
                            now_t = time.time()
                            if now_t - last_heartbeat >= 30:
                                self.status_log(f"  ...still rebooting ({int(now_t - wait_start)}s elapsed). Plug in next camera if ready.")
                                last_heartbeat = now_t
                            time.sleep(2)
                        # Reset state and re-enter discovery for THIS slot (no counter bump).
                        camera_ip = None
                        pinned_mac = None
                        _ui(self.status_set_step, 'discover', 'active')
                        continue
                    if self.arp_pin(camera_ip, pinned_mac):
                        self.status_log(f"ARP pinned to {pinned_mac}")
                        _ui(self.status_set_step, 'pin', 'ok', pinned_mac)
                    else:
                        self.status_log(f"ARP pin failed for {pinned_mac} (continuing)")
                        _ui(self.status_set_step, 'pin', 'ok', pinned_mac)
                else:
                    self.status_log("No MAC from ARP")
                    _ui(self.status_set_step, 'pin', 'fail', 'no MAC')

                # ---- Verify model ----
                # Single no-auth probe via basicdeviceinfo.cgi getAllUnrestrictedProperties
                # — works on factory AND password-locked cameras. Returns model + serial
                # (which IS the MAC for Axis) + firmware + hardware in one round trip.
                # This eliminates the "expected model, got ?" path when ARP pin missed:
                # the probe always gives us MAC if the camera is reachable on HTTP.
                _ui(self.status_set_step, 'verify_model', 'active')
                probe = self.protocol.probe_unrestricted(camera_ip)
                actual_model = probe.get('model')
                if actual_model:
                    self.status_log(f"Camera model: {actual_model}")
                else:
                    self.status_log("Could not query model — will match any entry")
                # If ARP didn't pin a MAC, harvest from the probe and pin retroactively
                if probe.get('mac') and not pinned_mac:
                    pinned_mac = probe['mac']
                    self.status_log(f"MAC (from probe, ARP missed): {pinned_mac}")
                    if self.arp_pin(camera_ip, pinned_mac):
                        _ui(self.status_set_step, 'pin', 'ok', pinned_mac)

                # ---- Read firmware (use probe value if we got it, else fall back) ----
                _ui(self.status_set_step, 'firmware', 'active')
                actual_firmware = probe.get('firmware') or 'UNKNOWN'
                if not probe.get('firmware'):
                    try:
                        actual_firmware = self.protocol.get_firmware(camera_ip, '') or 'UNKNOWN'
                    except Exception:
                        actual_firmware = 'UNKNOWN'
                if actual_firmware and actual_firmware != 'UNKNOWN':
                    self.status_log(f"Firmware: {actual_firmware}")
                    _ui(self.status_set_step, 'firmware', 'ok', actual_firmware)
                else:
                    _ui(self.status_set_step, 'firmware', 'pending', '(retry after auth)')

                # ---- Match camera entry ----
                cam = None
                cam_idx = None

                # v5.1.0 — Switch Loading: MAC is the join key, not model.
                # The early MAC gate above already confirmed the MAC is in the
                # CSV; here we re-find the index to drive the rest of the loop.
                # Model mismatch in this mode is logged but not fatal — the
                # operator's CSV may carry a wrong/blank model and the MAC
                # match is authoritative.
                if switch_loading_mode:
                    norm_pinned = (pinned_mac or '').upper().replace(':', '').replace('-', '').replace('.', '')
                    for idx, c in enumerate(remaining):
                        c_mac_norm = (c.get('mac', '') or '').upper().replace(':', '').replace('-', '').replace('.', '')
                        if c_mac_norm and c_mac_norm == norm_pinned:
                            cam = c
                            cam_idx = idx
                            break
                    if not cam:
                        # Shouldn't happen — early MAC gate should have caught it.
                        # Defensive: re-discover this slot.
                        self.status_log(
                            f"  ⚠ Internal: MAC {pinned_mac} matched early gate but lost before model step — re-discovering")
                        self.arp_unpin(camera_ip)
                        camera_ip = None
                        pinned_mac = None
                        _ui(self.status_set_step, 'discover', 'active')
                        time.sleep(1)
                        continue
                    # Model sanity-check (informational only in switch_loading)
                    if actual_model and cam.get('model'):
                        norm_actual = actual_model.upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                        norm_expected = cam['model'].upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                        if not (norm_expected in norm_actual or norm_actual in norm_expected):
                            self.status_log(
                                f"  ⚠ Model in CSV ({cam['model']}) doesn't match camera ({actual_model}) — "
                                f"MAC matches so programming anyway; verify the CSV row is correct.")
                elif actual_model:
                    norm_actual = actual_model.upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                    for idx, c in enumerate(remaining):
                        c_model = c.get('model', '')
                        if not c_model:
                            cam = c
                            cam_idx = idx
                            break
                        norm_expected = c_model.upper().replace('AXIS-', '').replace('AXIS ', '').strip()
                        if norm_expected in norm_actual or norm_actual in norm_expected:
                            cam = c
                            cam_idx = idx
                            break

                    if not cam:
                        # Defensive: actual_model could theoretically be empty here even
                        # though we entered this branch on truthy actual_model — guard so
                        # the UI never shows "got None" or bare "got " (Brian's "got ?")
                        shown_model = actual_model if actual_model else "(probe failed)"
                        self.status_log(f"⚠ MODEL MISMATCH: got {shown_model}")
                        _ui(self.status_set_step, 'verify_model', 'fail', f'got {shown_model}')
                        _ui(self.status_set_banner, 'WRONG MODEL',
                            f'Got {shown_model} — plug in a different camera', '#F44336')
                        self.arp_unpin(camera_ip)
                        consecutive_skips += 1

                        # Three-way, not yes/no. "No" used to mean "abort the
                        # whole run", so the natural answer to "this isn't a
                        # camera I want" threw away every camera still queued.
                        #   Yes    = try again (re-probe this slot)
                        #   No     = leave this camera alone, keep going
                        #   Cancel = stop the whole run
                        result = ['__pending__']
                        skip_count = consecutive_skips
                        mismatch_mac = (pinned_mac or '').upper().replace(':', '').replace('-', '')
                        def show_mismatch():
                            msg = (f"Wrong camera model detected!\n\n"
                                   f"Connected: {actual_model}\n\n"
                                   f"Models still needed:\n")
                            model_counts = {}
                            for c in remaining:
                                m = c.get('model', '(any)')
                                model_counts[m] = model_counts.get(m, 0) + 1
                            for m, count in sorted(model_counts.items()):
                                msg += f"  • {m}  ×{count}\n"
                            msg += (f"\n({skip_count} mismatch{'es' if skip_count != 1 else ''} so far)\n\n"
                                    "Yes = try this camera again\n"
                                    "No = leave this one alone and keep going\n"
                                    "Cancel = stop the whole run")
                            result[0] = messagebox.askyesnocancel("Wrong Camera Model", msg)
                        self.root.after(0, show_mismatch)
                        while result[0] == '__pending__' and not self.cancel_flag:
                            time.sleep(0.1)
                        if result[0] is None:
                            # Cancel (button or window close) — stop everything.
                            self.cancel_flag = True
                            break
                        if result[0] is False:
                            # Ignore this camera: remember its MAC so discovery
                            # stops re-offering it, then carry on with the rest.
                            if mismatch_mac:
                                seen_macs.add(mismatch_mac)
                            self.status_log(f"  → Ignoring {actual_model} — leave it plugged in or "
                                            f"remove it; moving on to the next camera.")
                            time.sleep(1)
                            continue
                        time.sleep(2)
                        continue
                else:
                    # Probe returned no model at all — camera mid-reboot, weird
                    # firmware, network glitch, etc. v4.3 #8: replace the silent
                    # "take first remaining" fallback with an explicit confirm
                    # so the operator chooses what to do. askyesnocancel:
                    #   Yes    = Try again (re-probe the same slot — camera
                    #            may respond on the next pass)
                    #   No     = Proceed anyway, assume next-in-list
                    #   Cancel = Bail the whole run
                    next_name = remaining[0].get('name', '?')
                    next_model = remaining[0].get('model', '(any)') or '(any)'
                    result = [None]
                    def show_no_model():
                        msg = (f"Could not identify the camera at {camera_ip}.\n\n"
                               f"Probe returned no model — camera may be rebooting, "
                               f"unreachable on HTTP, or have firmware that doesn't "
                               f"answer basicdeviceinfo.cgi.\n\n"
                               f"Yes    → Try again (re-probe — camera may respond now)\n"
                               f"No     → Proceed anyway, treat as: {next_name} ({next_model})\n"
                               f"Cancel → Bail the whole wizard run")
                        result[0] = messagebox.askyesnocancel(
                            "Cannot Confirm Camera Model", msg)
                    self.root.after(0, show_no_model)
                    while result[0] is None and not self.cancel_flag:
                        time.sleep(0.1)
                    if self.cancel_flag or result[0] is None:
                        # Cancel pressed — bail
                        self.cancel_flag = True
                        self.status_log("Cancelled by user — bailing wizard.")
                        break
                    if result[0] is True:
                        # Try again — re-loop discovery for this slot
                        self.status_log("Retrying probe for this camera slot...")
                        self.arp_unpin(camera_ip)
                        camera_ip = None
                        pinned_mac = None
                        _ui(self.status_set_step, 'discover', 'active')
                        time.sleep(2)
                        continue
                    # result[0] is False → Proceed anyway with first remaining
                    self.status_log(f"Proceeding without model verification — assuming {next_name}.")
                    cam = remaining[0]
                    cam_idx = 0

                consecutive_skips = 0
                _ui(self.status_set_step, 'verify_model', 'ok', actual_model or '(unverified)')

                cam_name = cam['name']
                static_ip = cam['ip']
                gateway = cam['gateway']
                subnet = cam['subnet']
                expected_model = cam.get('model', '')
                cidr = self.subnet_to_cidr(subnet)
                errors = []

                _ui(self.status_set_camera, self._cam_tag(cam),
                    f"Programming → {static_ip}  ({programmed_count} of {len(cameras)})")
                self.status_log(f"\nAssigned to: {self._cam_tag(cam)} → {static_ip}")
                self.status_log(f"Programming from: {camera_ip}" + (" [link-local]" if camera_ip.startswith('169.254.') else ""))

                # ---- Build steps and split ----
                cam['_program_ip'] = camera_ip
                # v4.5.1: forward opts so create_initial_user gets existing_root_pwd
                # for the change-password fallback tier.
                steps = self.protocol.get_programming_steps(cam, password, options=opts)
                network_keywords = ('gateway', 'network', 'ip', 'dhcp')
                auth_steps = []
                network_steps = []
                for desc, fn in steps:
                    desc_lower = desc.lower()
                    if any(kw in desc_lower for kw in network_keywords):
                        network_steps.append((desc, fn))
                    else:
                        auth_steps.append((desc, fn))

                # ---- Phase 1: Auth ----
                # Cancel checks at every step boundary (#12 hard-bail). Brian's
                # 2026-04-30 complaint: cancel was advancing to the next step
                # ("Cancel" mid-"Attempting to write user" → moved to "Setting
                # IP" anyway). Now: check before each step, and check after the
                # phase to bail the outer while loop immediately.
                _ui(self.status_set_step, 'auth', 'active')
                auth_ok = True
                # v5.3.0 — a camera that already takes the job's password (a run
                # that stopped part-way, or the pre-flight just gave it root)
                # must not fail on "create user": skip that step.
                _already_authed = False
                try:
                    _already_authed = bool(self.protocol.test_password(camera_ip, username, password))
                except Exception:
                    _already_authed = False
                if _already_authed:
                    self.status_log("  Camera already accepts this job's password — skipping user creation.")
                    auth_steps = [(d, f) for (d, f) in auth_steps if 'user' not in d.lower()]
                for desc, step_fn in auth_steps:
                    if self.cancel_flag: break
                    self.status_log(f"  {desc}")
                    try:
                        step_result = step_fn()
                        # v5.3.0 — a just-reset camera takes a few seconds to
                        # accept its first root login. Retry the user step while
                        # the camera is still answering HTTP instead of calling
                        # it a failure on the first 401.
                        if not step_result and 'user' in desc.lower():
                            for _try in range(5):
                                if self.cancel_flag:
                                    break
                                time.sleep(3)
                                try:
                                    if not (self.protocol.probe_unrestricted(camera_ip) or {}).get('model'):
                                        continue
                                except Exception:
                                    continue
                                self.status_log(f"    …camera still settling, retry {_try + 1}/5")
                                step_result = step_fn()
                                if step_result:
                                    break
                    except ProtocolCancelled:
                        # Cancel button hit while a retry was in-flight or
                        # a back-off was sleeping. Clean abort, no crash.
                        self.status_log("    ⚠ Cancelled mid-step — bailing.")
                        self.cancel_flag = True
                        break
                    if step_result:
                        self.status_log("    ✓ Done.")
                    else:
                        # v4.5.1 rescue: if the failing step is create_initial_user
                        # AND factory_first gave us existing_pwd, the detection
                        # was a false positive — camera has root with some pwd
                        # we don't know, but maybe existing_pwd works against
                        # factory_reset itself. Try the reset, wait for the
                        # camera back, retry the step. ONE SHOT only — if reset
                        # fails too, fall through to the normal failure path.
                        is_user_step = ('user' in desc.lower())
                        rescue_pwd = (opts.get('existing_root_pwd') or '') if is_user_step else ''
                        rescued = False
                        if (is_user_step and rescue_pwd
                                and hasattr(self.protocol, 'factory_reset')):
                            self.status_log(
                                "    ↺ Bootstrap 401 — attempting auto-rescue via factory_reset(existing_pwd)…")
                            try:
                                rr = self.protocol.factory_reset(camera_ip, rescue_pwd)
                            except Exception:
                                rr = False
                            if rr:
                                self.status_log(
                                    "      ✓ Reset issued. Waiting up to 120s for camera to return…")
                                old_ip = camera_ip
                                target_mac_norm = (pinned_mac or '').upper().replace(':', '').replace('-', '')
                                rescue_ip = None
                                rescue_deadline = time.time() + 120
                                rendezvous = [old_ip, factory_ip, self.protocol.FACTORY_IP]
                                while time.time() < rescue_deadline and not self.cancel_flag:
                                    for try_ip in rendezvous:
                                        if not try_ip:
                                            continue
                                        if self.ping_camera(try_ip, timeout_ms=800):
                                            p = self.protocol.probe_unrestricted(try_ip)
                                            p_mac = (p.get('mac') or '').upper().replace(':', '').replace('-', '')
                                            if not target_mac_norm or p_mac == target_mac_norm:
                                                rescue_ip = try_ip
                                                break
                                    if rescue_ip:
                                        break
                                    time.sleep(2)
                                if rescue_ip:
                                    camera_ip = rescue_ip
                                    cam['_program_ip'] = camera_ip
                                    self.status_log(f"      ✓ Camera back at {camera_ip} (factory state) — retrying bootstrap")
                                    # Rebuild steps so the new ip is captured
                                    new_steps = self.protocol.get_programming_steps(cam, password, options=opts)
                                    new_user_fn = None
                                    for d2, f2 in new_steps:
                                        if 'user' in d2.lower():
                                            new_user_fn = f2
                                            break
                                    if new_user_fn and new_user_fn():
                                        self.status_log("    ✓ Done. (rescued)")
                                        rescued = True
                                        # Replace the remaining work with the
                                        # freshly-built steps so they bind the new
                                        # camera IP. Drop the user step (already
                                        # done) and run any other auth steps now,
                                        # then swap network_steps for later phase 3.
                                        new_auth_remaining = [
                                            (d2, f2) for (d2, f2) in new_steps
                                            if 'user' not in d2.lower()
                                            and not any(kw in d2.lower() for kw in network_keywords)
                                        ]
                                        for d3, f3 in new_auth_remaining:
                                            if self.cancel_flag: break
                                            self.status_log(f"  {d3}")
                                            if f3():
                                                self.status_log("    ✓ Done.")
                                            else:
                                                self.status_log(f"    ✗ {d3} failed")
                                                errors.append(d3.split(' via ')[0].lower())
                                                auth_ok = False
                                        network_steps[:] = [
                                            (d2, f2) for (d2, f2) in new_steps
                                            if any(kw in d2.lower() for kw in network_keywords)
                                        ]
                                else:
                                    self.status_log("      ✗ Camera didn't return within 120s")
                            else:
                                self.status_log("      ✗ factory_reset(existing_pwd) failed too — giving up the rescue")
                        if rescued:
                            # Remaining auth work was handled in the rescue
                            # block against the new camera_ip. Bail the original
                            # iteration (its closures still bind the old ip).
                            break
                        self.status_log(f"    ✗ {desc} failed")
                        # b9 — surface protocol-level last-error if the step set one.
                        # Currently Axis create_initial_user populates this on
                        # failure so we can see what FW 10.x is actually returning.
                        last_err = getattr(self.protocol, '_last_create_user_error', None)
                        if last_err:
                            self.status_log(f"      [debug] {last_err}")
                            self.protocol._last_create_user_error = None
                        errors.append(desc.split(' via ')[0].lower())
                        auth_ok = False
                _ui(self.status_set_step, 'auth', 'ok' if auth_ok else 'fail')
                if self.cancel_flag:
                    self.status_log("Cancelled by user — bailing wizard.")
                    break

                # ---- Phase 2a: Additional users ----
                if add_additional_users:
                    extra_users = self.additional_users_data.get_all()
                    if extra_users:
                        _ui(self.status_set_step, 'extra_users', 'active')
                        eu_ok = True
                        for eu in extra_users:
                            if self.cancel_flag: break
                            self.status_log(f"  Creating user '{eu['username']}' ({eu['role']})")
                            if self.protocol.add_user(camera_ip, password,
                                                       eu['username'], eu['password'], eu['role']):
                                self.status_log("    ✓ Done.")
                            else:
                                self.status_log(f"    ✗ Failed")
                                errors.append(f"user:{eu['username']}")
                                eu_ok = False
                        _ui(self.status_set_step, 'extra_users', 'ok' if eu_ok else 'fail')
                        if self.cancel_flag:
                            self.status_log("Cancelled by user — bailing wizard.")
                            break

                # Try to get serial while still at factory IP
                try:
                    pre_serial = self.protocol.get_serial(camera_ip, password)
                    if pre_serial and pre_serial != 'UNKNOWN':
                        cam['serial'] = pre_serial
                        if len(pre_serial) == 12:
                            cam['mac'] = ':'.join(pre_serial[j:j+2] for j in range(0, 12, 2))
                        self.status_log(f"Pre-network serial: {pre_serial}")
                except Exception:
                    pass

                # ---- Phase 2b: Hostname ----
                if set_hostname and not self.cancel_flag:
                    _ui(self.status_set_step, 'hostname', 'active')
                    # v5.2.1 — never write '-unknown': serial, then the MAC we pinned,
                    # then the list's MAC, then ARP. Nothing at all -> skip the step.
                    hostname = self._hostname_for(cam, camera_ip, pinned_mac, programmed_count)
                    if hostname is None:
                        self.status_log("  Hostname skipped — the camera hasn't given a serial or MAC yet (not writing 'unknown').")
                    else:
                        self.status_log(f"  Setting hostname: {hostname}")
                        if self.protocol.set_hostname(camera_ip, password, hostname):
                            self.status_log("    ✓ Done.")
                            cam['hostname'] = hostname
                            # v5.2.1 — keep the CSV name (COF.01.121); hostname is its own field.
                            _ui(self.status_set_step, 'hostname', 'ok', hostname)
                        else:
                            self.status_log("    ✗ Hostname failed")
                            errors.append("hostname")
                            _ui(self.status_set_step, 'hostname', 'fail')
                if self.cancel_flag:
                    self.status_log("Cancelled by user — bailing wizard.")
                    break

                # ---- Phase 3: Network change ----
                # Network change is the riskiest cancel point — partial set_network
                # leaves the camera in a half-configured state. Still honor the
                # cancel; operator chose to bail. Camera may need factory reset.
                _ui(self.status_set_step, 'network', 'active')
                net_ok = True
                for desc, step_fn in network_steps:
                    if self.cancel_flag:
                        self.status_log("  ⚠ Cancelled mid-network-change — camera may be in partial state.")
                        break
                    self.status_log(f"  {desc}")
                    try:
                        step_result = step_fn()
                    except ProtocolCancelled:
                        # Cancel hit during in-flight ONVIF retry or sleep.
                        # Camera may be in a partial state — same warning the
                        # cancel-flag check above prints, but caught here so
                        # the wizard exits cleanly instead of throwing.
                        self.status_log("  ⚠ Cancelled mid-network-change — camera may be in partial state.")
                        self.cancel_flag = True
                        net_ok = False
                        break
                    if step_result:
                        self.status_log("    ✓ Done.")
                    else:
                        self.status_log(f"    ✗ {desc} failed")
                        errors.append(desc.split(' via ')[0].lower())
                        net_ok = False
                _ui(self.status_set_step, 'network', 'ok' if net_ok else 'fail')
                if self.cancel_flag:
                    self.status_log("Cancelled by user — bailing wizard.")
                    break

                # Track this MAC and release pin
                if pinned_mac:
                    seen_macs.add(pinned_mac.upper().replace(':', '').replace('-', ''))
                    if not cam.get('mac'):
                        cam['mac'] = pinned_mac
                self.arp_unpin(camera_ip)

                # ---- Hand off: wait at the new IP, verify, record ----
                # v5.3.0 — the classic wizard finishes the camera right here;
                # Switch Loading hands it to the background pool and goes
                # looking for the next one.
                _ctx = {'cam': cam, 'cam_name': cam_name, 'static_ip': static_ip,
                        'pinned_mac': pinned_mac, 'errors': errors, 'actual_model': actual_model,
                        'expected_model': expected_model, 'actual_firmware': actual_firmware,
                        'programmed_count': programmed_count, 'br_counter': None}
                if br_enabled and br_counter is not None:
                    _ctx['br_counter'] = br_counter
                    br_counter += 1
                remaining.pop(cam_idx)
                if switch_loading_mode:
                    last_announced_name = None
                    _ui(self.status_set_step, 'verify_online', 'pending', '(in background)')
                    _ui(self.status_set_step, 'capture', 'pending', '(in background)')
                    _ui(self.status_set_step, 'verify_mac', 'pending', '(in background)')
                    _sl_submit(_ctx)
                    continue
                _finish(_ctx, ui=True)

                if remaining and not self.cancel_flag and not switch_loading_mode:
                    # v4.5.1-beta5: keep the SUCCESS banner up until the
                    # camera physically disappears from the network (ping
                    # at its programmed IP fails). Brian's ask 2026-05-05:
                    # "keep the completion note up UNTIL you see the
                    # programmed camera disappear from the network. I
                    # unplugged > Plug in camera x". So the screen flips
                    # to PLUG IN exactly when the operator unplugs.
                    #
                    # v5.1.0: Switch Loading mode skips this — the operator
                    # plugged ALL cameras in at once and we want to move to
                    # the next discovered MAC immediately, no unplug step.
                    #
                    # 3s minimum hold for fast-unplug case (so the banner
                    # is at least seen even if you're already unplugging),
                    # then poll ping(static_ip) every 1s. Two consecutive
                    # ping failures = unplugged → transition.
                    time.sleep(3)
                    ping_target = static_ip
                    if ping_target and self.ping_camera(ping_target, timeout_ms=800):
                        self.status_log(
                            f"  Holding ✓ {self._cam_tag(cam)} DONE banner until you unplug the camera…")
                        miss_streak = 0
                        wait_start = time.time()
                        last_heartbeat = wait_start
                        while not self.cancel_flag:
                            if self.ping_camera(ping_target, timeout_ms=800):
                                miss_streak = 0
                            else:
                                miss_streak += 1
                                if miss_streak >= 2:
                                    self.status_log(
                                        f"  ✓ {cam_name} unplugged after {int(time.time() - wait_start)}s — moving on.")
                                    break
                            now_t = time.time()
                            if now_t - last_heartbeat >= 30:
                                self.status_log(
                                    f"  ...still plugged in at {ping_target} ({int(now_t - wait_start)}s elapsed) — unplug when ready")
                                last_heartbeat = now_t
                            time.sleep(1)

                    _ui(self.status_set_camera, '—',
                        f'{programmed_count} of {len(cameras)} done · {len(remaining)} remaining')

                    # Belt-and-suspenders factory_ip wait — only fires if
                    # somehow the camera is still answering at 192.168.0.90
                    # (rare, mostly defensive against the 2026-04-30 same-MAC
                    # double-program case).
                    if factory_ip and self.ping_camera(factory_ip, timeout_ms=800):
                        wait_start = time.time()
                        last_heartbeat = wait_start
                        announced = False
                        while not self.cancel_flag:
                            if not self.ping_camera(factory_ip, timeout_ms=800):
                                if announced:
                                    self.status_log(f"  Previous camera left factory IP after {int(time.time() - wait_start)}s")
                                break
                            now_t = time.time()
                            if not announced and now_t - wait_start >= 5:
                                self.status_log(f"  Waiting for {cam_name} to leave factory IP {factory_ip} (unplug it / let it reboot)...")
                                announced = True
                                last_heartbeat = now_t
                            elif announced and now_t - last_heartbeat >= 30:
                                self.status_log(f"  ...still at factory IP ({int(now_t - wait_start)}s elapsed)")
                                last_heartbeat = now_t
                            time.sleep(2)

            # v5.3.0 — let the background finishers land before the summary.
            if _sl_pool is not None:
                _drain_start = time.time()
                while True:
                    with _fin_lock:
                        busy = list(_sl_inflight)
                    if not busy:
                        break
                    if int(time.time() - _drain_start) % 15 == 0:
                        _ui(self.status_set_banner, 'FINISHING…',
                            f"waiting for {len(busy)} camera(s): {', '.join(busy[:4])}", '#2196F3')
                    time.sleep(1)
                _sl_pool.shutdown(wait=True)
            self.remove_linklocal_route()

            self.status_log(f"\n{'=' * 50}")
            self.status_log(f"PROGRAMMING COMPLETE: {total_ok} succeeded, {total_fail} failed"
                            + (f", {len(_sl_already)} were already complete" if _sl_already else ''))
            if remaining:
                self.status_log(f"  {len(remaining)} cameras not programmed")
                if switch_loading_mode:
                    for _c in remaining:
                        _w = (f" — switch {_c.get('switch')} port {_c.get('port')}" if _c.get('port') else '')
                        self.status_log(f"    NOT DONE: {_c.get('name', '?')} ({_c.get('mac', 'no MAC')}){_w}")
                    self.status_log("  A camera that never showed up is on a foreign address or has a password that is not the job's: "
                                    "factory-reset it on its port (PoE cycle from the Switch Port Map helps it re-announce), then run again.")
            self.status_log(f"Results saved to {OUTPUT_CSV}")
            if switch_loading_mode:
                try:
                    _mp = self._sl_write_master(cameras + _sl_already, remaining)
                    if _mp:
                        self.status_log(f"Master list (every row, done or not): {_mp}")
                except Exception as _me:
                    self.status_log(f"  (master list not written: {_me})")
            self.status_log(f"{'=' * 50}")

            if self.cancel_flag:
                _ui(self.status_set_banner, 'CANCELLED',
                    f'{total_ok} OK / {total_fail} failed / {len(remaining)} skipped', '#9E9E9E')
            elif total_fail == 0 and not remaining:
                _ui(self.status_set_banner, 'ALL DONE!',
                    f'All {total_ok} cameras programmed successfully', '#4CAF50')
            else:
                _ui(self.status_set_banner,
                    f'FINISHED  ({total_ok} OK / {total_fail} fail)',
                    f'{len(remaining)} cameras not programmed' if remaining else '',
                    '#FF9800' if total_fail else '#4CAF50')
            _ui(self.status_set_camera, '—', f'{total_ok + total_fail} of {len(cameras)} processed')
            _ui(self.enable_cancel, False)
            _ui(self.status_enable_cancel, False)
            _ui(self.refresh_camera_list)
            _ui(self.rescan_after_operation)
            self._cleanup_multihome()  # v4.3 #11 — tear down any auto-added IPs
            # NOTE: bundled DHCP server is session-level (v4.3) — do NOT stop
            # it here. It's owned by the top-bar toggle and persists across
            # wizard runs until the user disables it.
            self._bundled_dhcp = None
            self._close_wizard_run_log()

        # v4.6.0b6 — re-entry guard wrapper (see comment in classic flow).
        self._wizard_running = True
        def _run_with_flag():
            try:
                run()
            finally:
                self._wizard_running = False
        threading.Thread(target=_run_with_flag, daemon=True).start()

    def start_factory_default_wizard(self, prefill_ip=None):
        """v4.3 — Standalone factory default. Asks for IP + existing root
        password, fires factory_reset, polls for camera to come back. Useful
        for one-off cleanups outside the programming flow (camera came in
        from a prior site and needs to be wiped before it goes on the shelf
        as inventory).

        v4.4.8 — `prefill_ip` lets Find Anywhere hand off the IP it located
        without forcing the operator to retype it."""
        if not hasattr(self.protocol, 'factory_reset'):
            messagebox.showinfo("Factory Default",
                                f"{self.protocol.BRAND_NAME} protocol does not support factory_reset yet.")
            return
        ip = prefill_ip if prefill_ip else simpledialog.askstring("Factory Default",
            "Camera IP to wipe:", parent=self.root)
        if not ip:
            return
        ip = ip.strip()
        password = simpledialog.askstring("Factory Default",
            f"Existing {self.protocol.DEFAULT_USER} password for {ip}:", show='*', parent=self.root)
        if password is None:
            return
        if not messagebox.askyesno("Factory Default — confirm",
            f"This will WIPE the camera at {ip} back to factory state. ALL config, "
            f"users, network settings, certs will be lost. Continue?"):
            return

        self.cancel_flag = False
        self.enable_cancel(True)

        def run():
            self.log(f"\n{'='*60}")
            self.log(f"FACTORY DEFAULT — {ip}")
            self.log(f"{'='*60}")
            # Capture identity before reset so we can recognize the camera coming back
            probe = self.protocol.probe_unrestricted(ip)
            target_mac = (probe.get('mac') or '').upper().replace(':', '').replace('-', '')
            if target_mac:
                self.log(f"Camera identified: {probe.get('model','?')}  serial={probe.get('serial','?')}")
            else:
                self.log("⚠ Could not identify camera before reset (continuing anyway)")
            self.log(f"Firing factory_reset on {ip}...")
            ok = self.protocol.factory_reset(ip, password)
            if not ok:
                self.log("✗ Factory reset call failed (wrong password? unsupported endpoint?)")
                self.root.after(0, lambda: self.enable_cancel(False))
                return
            self.log("  ✓ Reset issued. Waiting for camera to come back (up to 120s)...")
            found_at = None
            for attempt in range(60):
                if self.cancel_flag:
                    self.log("Cancelled by user.")
                    break
                # The selected brand's factory address, not Axis's hardcoded
                # one — a reset Bosch returns to 192.168.0.1.
                for try_ip in (ip, self.protocol.FACTORY_IP):
                    if self.ping_camera(try_ip, timeout_ms=1000):
                        p = self.protocol.probe_unrestricted(try_ip)
                        p_mac = (p.get('mac') or '').upper().replace(':', '').replace('-', '')
                        if not target_mac or p_mac == target_mac:
                            found_at = try_ip
                            break
                if found_at:
                    break
                time.sleep(2)
            if found_at:
                self.log(f"\n✓ Camera back at {found_at} (factory state — no users yet)")
                self.log("  Use 'Program New Cameras' to apply a new config.")
                self.root.after(0, lambda: self.update_display("DONE", f"Camera factory-reset, now at {found_at}"))
            else:
                self.log("\n⚠ Camera didn't reappear within 120s")
                self.log("  Reset may have succeeded but camera is on a different IP.")
                self.log("  Check the network or wait + scan manually.")
                self.root.after(0, lambda: self.update_display("DONE", "Reset issued, camera not seen"))
            self.root.after(0, lambda: self.enable_cancel(False))

        threading.Thread(target=run, daemon=True).start()

    def start_confirm_wizard(self):
        """v4.3 #12 — Confirm Programming. Audit each camera in the list against
        what was expected: IP matches? Auth (root + master password) returns
        200? DHCP is off? MAC matches the expected serial? Read-only — never
        mutates the camera. Reports per-camera pass/fail to the main log
        widget AND writes EXPORT_DIR/verification_<timestamp>.csv."""
        cameras = self.camera_data.get_all()
        if not cameras:
            messagebox.showinfo("Confirm Programming",
                                "No cameras in the list to verify.")
            return
        if not hasattr(self.protocol, 'verify_camera_state'):
            messagebox.showinfo("Confirm Programming",
                                f"{self.protocol.BRAND_NAME} protocol does not support verification yet.")
            return
        password = simpledialog.askstring("Confirm Programming",
            f"Master password (root) to verify {len(cameras)} camera(s):",
            show='*', parent=self.root)
        if not password:
            return

        self.cancel_flag = False
        self.enable_cancel(True)

        def run():
            from datetime import datetime as _dt
            ts = _dt.now().strftime('%Y%m%d_%H%M%S')
            report_path = EXPORT_DIR / f'verification_{ts}.csv'
            EXPORT_DIR.mkdir(parents=True, exist_ok=True)
            header = ['CameraName', 'ExpectedIP', 'ActualIP', 'IPMatch', 'AuthOK',
                      'DHCPOff', 'ActualMAC', 'ExpectedMAC', 'MACMatch',
                      'ActualHostname', 'ExpectedHostname', 'HostnameMatch',
                      'Model', 'Firmware', 'Status', 'Timestamp']
            ok_count = warn_count = fail_count = 0
            self.log(f"\n{'='*60}")
            self.log(f"CONFIRM PROGRAMMING — {len(cameras)} camera(s)")
            self.log(f"Report: {report_path}")
            self.log(f"{'='*60}")
            with open(report_path, 'w', newline='', encoding='utf-8') as f:
                w = csv.writer(f)
                w.writerow(header)
                for cam in cameras:
                    if self.cancel_flag:
                        self.log("Cancelled by user.")
                        break
                    name = cam.get('name', '?')
                    expected_ip = cam.get('ip', '')
                    expected_mac = (cam.get('mac') or '').upper().replace('-', ':')
                    expected_hostname = (cam.get('hostname') or '').strip()
                    self.log(f"\n--- {name} (expected {expected_ip}) ---")
                    if not expected_ip:
                        self.log("  ⚠ No expected IP in list — skipping.")
                        w.writerow([name, '', '', '', '', '', '', expected_mac, '',
                                    '', expected_hostname, '',
                                    '', '', 'NO_EXPECTED_IP', _dt.now().isoformat()])
                        warn_count += 1
                        continue
                    state = self.protocol.verify_camera_state(expected_ip, password)
                    actual_mac = (state.get('mac') or '').upper()
                    actual_ip = state.get('actual_ip') or ''
                    actual_hostname = (state.get('actual_hostname') or '').strip()
                    ip_match = (actual_ip == expected_ip) if actual_ip else state.get('reachable', False)
                    mac_match = (actual_mac and expected_mac and actual_mac == expected_mac)
                    hostname_match = (actual_hostname and expected_hostname and actual_hostname.lower() == expected_hostname.lower())
                    # Status decision
                    issues = []
                    if not state['reachable']:
                        issues.append('UNREACHABLE')
                    if state['reachable'] and not state['auth_ok']:
                        issues.append('AUTH_FAIL')
                    if state['reachable'] and state['auth_ok'] and state['dhcp_off'] is False:
                        issues.append('DHCP_ON')
                    if expected_mac and actual_mac and not mac_match:
                        issues.append('MAC_MISMATCH')
                    if state['reachable'] and actual_ip and actual_ip != expected_ip:
                        issues.append('IP_MISMATCH')
                    if expected_hostname and actual_hostname and not hostname_match:
                        issues.append('HOSTNAME_MISMATCH')
                    status = 'OK' if not issues else ('FAIL' if 'UNREACHABLE' in issues or 'AUTH_FAIL' in issues or 'MAC_MISMATCH' in issues else 'WARN')
                    # Log
                    self.log(f"  reachable={state['reachable']}  auth_ok={state['auth_ok']}  "
                             f"dhcp_off={state['dhcp_off']}  actual_ip={actual_ip or '?'}  "
                             f"actual_mac={actual_mac or '?'}  actual_hostname={actual_hostname or '?'}")
                    if status == 'OK':
                        self.log(f"  ✓ OK")
                        ok_count += 1
                    elif status == 'WARN':
                        self.log(f"  ⚠ WARN: {', '.join(issues)}")
                        warn_count += 1
                    else:
                        self.log(f"  ✗ FAIL: {', '.join(issues)}")
                        fail_count += 1
                    w.writerow([name, expected_ip, actual_ip,
                                'Y' if ip_match else 'N',
                                'Y' if state['auth_ok'] else 'N',
                                'Y' if state['dhcp_off'] else ('N' if state['dhcp_off'] is False else '?'),
                                actual_mac, expected_mac,
                                'Y' if mac_match else ('N' if expected_mac and actual_mac else '?'),
                                actual_hostname, expected_hostname,
                                'Y' if hostname_match else ('N' if expected_hostname and actual_hostname else '?'),
                                state.get('model') or '', state.get('firmware') or '',
                                status, _dt.now().isoformat()])
            self.log(f"\n{'='*60}")
            self.log(f"VERIFICATION DONE  —  ✓{ok_count}  ⚠{warn_count}  ✗{fail_count}  of {len(cameras)}")
            self.log(f"Report saved: {report_path}")
            self.log(f"{'='*60}")
            self.root.after(0, lambda: self.update_display("DONE", f"✓{ok_count} ⚠{warn_count} ✗{fail_count}"))
            self.root.after(0, lambda: self.enable_cancel(False))
            # v4.3 — switch to Log tab so operator sees results without
            # having to navigate, then summary popup so they don't miss it.
            def _show_summary():
                try:
                    self.notebook.select(self.log_tab)
                except Exception:
                    pass
                tone = ('Verification complete' if fail_count == 0 else 'Verification — issues found')
                messagebox.showinfo(tone,
                    f"✓ {ok_count} OK\n⚠ {warn_count} warnings\n✗ {fail_count} failed\n\n"
                    f"Details in the Log tab.\nFull CSV: {report_path}",
                    parent=self.root)
            self.root.after(0, _show_summary)

        threading.Thread(target=run, daemon=True).start()

    def start_update_wizard(self):
        """Smart update — pushes any changes (IP, hostname, DHCP) to cameras"""
        cameras = self.camera_data.get_all()
        if not cameras:
            messagebox.showwarning("No Cameras", "No cameras in the Camera List.")
            return
        
        # Figure out what each camera needs
        updates = []
        for cam in cameras:
            if not cam.get('ip') or cam.get('processed'):
                continue
            # Use pending list from editor if available, otherwise detect changes
            pending = cam.get('pending', [])
            tasks = []
            if 'ip' in pending or cam.get('new_ip'):
                tasks.append('ip')
            if 'hostname' in pending:
                tasks.append('hostname')
            if 'dhcp' in pending:
                if cam.get('dhcp', '').lower() == 'yes':
                    tasks.append('dhcp_on')
                else:
                    tasks.append('dhcp_off')
            if tasks:
                updates.append((cam, tasks))
        
        if not updates:
            messagebox.showinfo("Nothing to Update",
                "No cameras have changes to push.\n\n"
                "Updatable fields:\n"
                "• New IP — set in the 'New IP' column\n"
                "• Hostname — set in the editor\n"
                "• DHCP — toggle in the editor")
            return
        
        # Build summary
        summary_lines = []
        for cam, tasks in updates[:8]:
            parts = []
            if 'ip' in tasks:
                parts.append(f"IP → {cam['new_ip']}")
            if 'hostname' in tasks:
                parts.append(f"hostname → {cam['hostname']}")
            if 'dhcp_on' in tasks:
                parts.append("DHCP on")
            if 'dhcp_off' in tasks:
                parts.append("DHCP off")
            summary_lines.append(f"  {cam['name']}: {', '.join(parts)}")
        
        summary = "\n".join(summary_lines)
        if len(updates) > 8:
            summary += f"\n  ... and {len(updates) - 8} more"
        
        if not messagebox.askyesno("Confirm Update",
            f"Push changes to {len(updates)} camera(s)?\n\n{summary}"):
            return
        
        password = self.get_password("Camera Password", "Enter current camera password:")
        if not password:
            return
        
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            try:
                ok = fail = 0
                for cam, tasks in updates:
                    if self.cancel_flag:
                        break
                    
                    current_ip = cam['ip']
                    cam_name = cam.get('name', current_ip)
                    errors = []
                    self.root.after(0, lambda n=cam_name: self.update_display(n, "Updating..."))
                    self.log(f"\nUpdating {cam_name} ({current_ip})")

                    # 1. Network (IP + subnet + gateway + disable DHCP)
                    if 'ip' in tasks:
                        gateway = cam.get('gateway', '')
                        subnet = cam.get('subnet', '255.255.255.0')
                        new_ip = cam['new_ip']

                        self.root.after(0, lambda n=cam_name: self.update_display(n, "Setting network..."))
                        self.log(f"  Setting IP: {current_ip} → {new_ip}")
                        if not self.protocol.set_network(current_ip, password, new_ip, subnet, gateway):
                            self.log(f"  ✗ Network config failed")
                            errors.append("ip")
                            self._mark_cam_failed(cam, "IP change failed")
                            fail += 1
                            continue

                        # Wait for camera at new IP for subsequent operations
                        if 'hostname' in tasks or 'dhcp_on' in tasks or 'dhcp_off' in tasks:
                            self.root.after(0, lambda n=cam_name: self.update_display(n, "Waiting for camera at new IP..."))
                            came_online = False
                            for attempt in range(15):
                                if self.cancel_flag:
                                    break
                                if self.ping_camera(new_ip):
                                    came_online = True
                                    break
                                time.sleep(2)
                            if came_online:
                                time.sleep(1)
                                current_ip = new_ip
                            elif not self.cancel_flag:
                                self.log(f"  ⚠ Camera not responding at {new_ip} — skipping remaining updates")
                                errors.append("unreachable at new IP")
                                self._mark_cam_failed(cam, "unreachable at new IP")
                                fail += 1
                                continue

                    # 2. Hostname
                    if 'hostname' in tasks and not self.cancel_flag:
                        target_ip = cam['new_ip'] if 'ip' in tasks else current_ip
                        hostname = cam['hostname']
                        self.root.after(0, lambda n=cam_name: self.update_display(n, "Setting hostname..."))
                        self.log(f"  Setting hostname: {hostname}")

                        if 'ip' not in tasks:
                            if not self.ping_camera(target_ip):
                                self.log(f"  ✗ Camera not responding at {target_ip}")
                                errors.append("unreachable")
                                self._mark_cam_failed(cam, "unreachable")
                                fail += 1
                                continue

                        result = self.protocol.set_hostname(target_ip, password, hostname)
                        if result:
                            self.log("  ✓ Hostname set")
                        else:
                            self.log("  Hostname failed, retrying...")
                            time.sleep(3)
                            result = self.protocol.set_hostname(target_ip, password, hostname)
                            if result:
                                self.log("  ✓ Hostname set on retry")
                            else:
                                self.log("  ✗ Hostname set failed")
                                errors.append("hostname")

                    # 3. DHCP
                    if ('dhcp_on' in tasks or 'dhcp_off' in tasks) and not self.cancel_flag:
                        target_ip = cam['new_ip'] if 'ip' in tasks else current_ip
                        enable = 'dhcp_on' in tasks
                        action = "Enabling" if enable else "Disabling"
                        self.root.after(0, lambda n=cam_name, a=action: self.update_display(n, f"{a} DHCP..."))
                        self.log(f"  {action} DHCP")
                        result = self.protocol.set_dhcp(target_ip, password, enable=enable)
                        if result:
                            self.log(f"  ✓ DHCP {'enabled' if enable else 'disabled'}")
                        else:
                            self.log(f"  ✗ DHCP {'enable' if enable else 'disable'} failed")
                            errors.append("dhcp")
                    
                    # Final status
                    if errors:
                        self.log(f"  ⚠ Partial failure: {', '.join(errors)}")
                        self._mark_cam_failed(cam, ', '.join(errors))
                        fail += 1
                    else:
                        self.log("  ✓ All changes applied")
                        self._mark_cam_processed(cam)
                        ok += 1
                    
            except Exception as e:
                self.log(f"Error during update: {e}")
            finally:
                self.log(f"\nUpdate complete: {ok} succeeded, {fail} failed")
                self.root.after(0, lambda: self.update_display("DONE", f"{ok} OK, {fail} failed"))
                self.root.after(0, lambda: self.enable_cancel(False))
                self.root.after(0, self.rescan_after_operation)
        
        threading.Thread(target=run, daemon=True).start()
    
    def _mark_cam_processed(self, cam):
        """Mark a camera as processed, promote new_ip to ip, clear pending, and refresh"""
        try:
            cam['pending'] = []
            # Promote new_ip to ip and clear new_ip
            if cam.get('new_ip'):
                cam['ip'] = cam['new_ip']
                cam['new_ip'] = ''
            idx = self.camera_data.get_all().index(cam)
            self.camera_data.mark_processed(idx)
            self.camera_data.save()
            self.root.after(0, self.refresh_camera_list)
        except ValueError:
            pass
    
    def _mark_cam_failed(self, cam, reason=''):
        """Mark a camera as failed and refresh"""
        try:
            idx = self.camera_data.get_all().index(cam)
            self.camera_data.mark_failed(idx, reason)
            self.root.after(0, self.refresh_camera_list)
        except ValueError:
            pass
    
    def start_capture_wizard(self):
        """Wizard for capturing images"""
        cameras = self.validate_cameras_for_basic_ops()
        if not cameras:
            return
        
        password = self.get_password("Capture Images", "Enter camera password:")
        if not password:
            return
        
        os.makedirs(IMAGES_DIR, exist_ok=True)
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            username = self.settings.get('general', 'username')
            captured = failed = 0
            
            for cam in cameras:
                if self.cancel_flag:
                    break
                self.root.after(0, lambda n=cam['name']: self.update_display(n, "Capturing..."))
                
                img = self.protocol.get_image(cam['ip'], self.protocol.DEFAULT_USER, password)
                fn = os.path.join(IMAGES_DIR, f"{self.sanitize_filename(cam['name'])}.jpg")
                
                if img:
                    img = self.watermark_image(img, cam['name'])
                    with open(fn, 'wb') as f:
                        f.write(img)
                    self.log(f"[OK] {cam['name']} → {fn}")
                    captured += 1
                    self.root.after(0, lambda d=img: self.update_preview(d))
                else:
                    self.log(f"[FAIL] {cam['name']}")
                    failed += 1
            
            self.log(f"\nCapture complete: {captured} OK, {failed} failed")
            self.log(f"Images saved to {IMAGES_DIR}")
            self.root.after(0, lambda: self.update_display("DONE", f"{captured} OK, {failed} failed"))
            self.root.after(0, lambda: self.enable_cancel(False))
            self.clear_preview()
        
        threading.Thread(target=run, daemon=True).start()
    
    def start_ping_wizard(self):
        """Wizard for ping test"""
        cameras = self.validate_cameras_for_basic_ops()
        if not cameras:
            return
        
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            results = []
            ok = fail = 0
            
            for cam in cameras:
                if self.cancel_flag:
                    break
                self.root.after(0, lambda n=cam['name'], ip=cam['ip']: self.update_display(n, f"Pinging {ip}..."))
                
                if self.ping_camera(cam['ip']):
                    self.log(f"[OK] {cam['name']} ({cam['ip']})")
                    results.append((cam['name'], cam['ip'], 'Success'))
                    ok += 1
                else:
                    self.log(f"[FAIL] {cam['name']} ({cam['ip']})")
                    results.append((cam['name'], cam['ip'], 'Failed'))
                    fail += 1
            
            with open(PING_RESULTS, 'w', newline='') as f:
                w = csv.writer(f)
                w.writerow(['CameraName', 'IPAddress', 'Status'])
                w.writerows(results)
            
            self.log(f"\nPing complete: {ok} OK, {fail} failed")
            self.log(f"Results saved to {PING_RESULTS}")
            self.root.after(0, lambda: self.update_display("DONE", f"{ok} OK, {fail} failed"))
            self.root.after(0, lambda: self.enable_cancel(False))
        
        threading.Thread(target=run, daemon=True).start()
    
    def start_validate_wizard(self):
        """Wizard for validating a password"""
        cameras = self.validate_cameras_for_basic_ops()
        if not cameras:
            return
        
        password = self.get_password("Validate Password", "Enter password to test:")
        if not password:
            return
        
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            username = self.settings.get('general', 'username')
            ok = fail = 0
            
            for cam in cameras:
                if self.cancel_flag:
                    break
                self.root.after(0, lambda n=cam['name']: self.update_display(n, "Testing password..."))
                
                if self.protocol.test_password(cam['ip'], self.protocol.DEFAULT_USER, password):
                    self.log(f"[OK] {cam['name']}")
                    ok += 1
                else:
                    self.log(f"[FAIL] {cam['name']}")
                    fail += 1

            self.log(f"\n{ok} OK, {fail} failed")
            self.root.after(0, lambda: self.update_display("DONE", f"{ok} OK, {fail} failed"))
            self.root.after(0, lambda: self.enable_cancel(False))
        
        threading.Thread(target=run, daemon=True).start()
    
    def start_change_password_wizard(self):
        """Wizard for changing passwords"""
        cameras = self.validate_cameras_for_basic_ops()
        if not cameras:
            return
        
        old_pwd = self.get_password("Change Passwords", "CURRENT password:")
        if not old_pwd:
            return
        
        new_pwd = self.get_password("Change Passwords", "NEW password:")
        if not new_pwd:
            return
        
        confirm = self.get_password("Change Passwords", "CONFIRM new password:")
        if new_pwd != confirm:
            messagebox.showerror("Mismatch", "Passwords don't match!")
            return
        
        if not messagebox.askyesno("Confirm", f"Change password on {len(cameras)} camera(s)?"):
            return
        
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            username = self.settings.get('general', 'username')
            ok = fail = 0
            
            for cam in cameras:
                if self.cancel_flag:
                    break
                self.root.after(0, lambda n=cam['name']: self.update_display(n, "Changing password..."))
                
                if self.protocol.change_password(cam['ip'], self.protocol.DEFAULT_USER, old_pwd, new_pwd):
                    self.log(f"[OK] {cam['name']}")
                    ok += 1
                else:
                    self.log(f"[FAIL] {cam['name']}")
                    fail += 1
            
            self.log(f"\n{ok} changed, {fail} failed")
            self.root.after(0, lambda: self.update_display("DONE", f"{ok} changed, {fail} failed"))
            self.root.after(0, lambda: self.enable_cancel(False))
        
        threading.Thread(target=run, daemon=True).start()
    
    def start_batch_test_wizard(self):
        """Wizard for batch password testing"""
        cameras = self.validate_cameras_for_basic_ops()
        if not cameras:
            return
        
        passwords = self.password_data.get_all()
        if not passwords:
            if self.settings.get_bool('warnings', 'show_batch_test_explanation'):
                dialog = WarningDialog(self.root, "Batch Password Test",
                    "This feature tests multiple passwords against your cameras "
                    "to find unknown credentials.\n\n"
                    "You need to add passwords to test first!\n\n"
                    "Go to the 'Passwords' tab and add potential passwords.",
                    'show_batch_test_explanation', self.settings)
            else:
                messagebox.showinfo("No Passwords",
                    "Add passwords to the 'Passwords' tab first.")
            self.notebook.select(self.passwords_tab)
            return
        
        if not messagebox.askyesno("Confirm",
            f"Test {len(passwords)} password(s) against {len(cameras)} camera(s)?\n\n"
            "This may take a while."):
            return
        
        self.notebook.select(self.log_tab)
        self.cancel_flag = False
        self.enable_cancel(True)
        
        def run():
            username = self.settings.get('general', 'username')
            found = []
            total_cams = len(cameras)
            total_pwds = len(passwords)
            
            for ci, cam in enumerate(cameras, 1):
                if self.cancel_flag:
                    break
                cam_label = f"{cam['name']} ({cam['ip']})"
                self.log(f"\nTesting {cam_label} (camera {ci}/{total_cams})...")
                self.root.after(0, lambda n=cam['name'], c=ci, t=total_cams: 
                    self.update_display(n, f"Camera {c}/{t} — testing passwords..."))
                
                matched = False
                for pi, pwd in enumerate(passwords, 1):
                    if self.cancel_flag:
                        break
                    masked = pwd[0] + '*' * (len(pwd) - 1) if len(pwd) > 1 else '*'
                    if self.protocol.test_password(cam['ip'], self.protocol.DEFAULT_USER, pwd):
                        self.log(f"  Trying {masked} ({pi}/{total_pwds})... ✓ FOUND")
                        found.append((cam['name'], cam['ip'], pwd))
                        matched = True
                        break
                    else:
                        self.log(f"  Trying {masked} ({pi}/{total_pwds})... ✗")
                
                if not matched and not self.cancel_flag:
                    self.log(f"  No password matched for {cam_label}")
            
            self.log("")
            if found:
                with open(SUCCESSFUL_PASSWORDS, 'w', newline='') as f:
                    w = csv.writer(f)
                    w.writerow(['CameraName', 'IPAddress', 'Password'])
                    w.writerows(found)
                self.log(f"Found {len(found)} password(s) → {SUCCESSFUL_PASSWORDS}")
            else:
                self.log("No passwords found")
            self.log(f"Summary: {len(found)} found, {total_cams - len(found)} no match")
            
            self.root.after(0, lambda: self.update_display("DONE", f"Found {len(found)}/{total_cams}"))
            self.root.after(0, lambda: self.enable_cancel(False))
        
        threading.Thread(target=run, daemon=True).start()
    
    # ========================================================================
    # CAMERA API FUNCTIONS (unchanged from original)
    # ========================================================================
    def sanitize_filename(self, name):
        return re.sub(r'[\\/:*?"<>|]', '_', str(name))
    
    def subnet_to_cidr(self, subnet):
        if not subnet:
            return 24
        return sum(bin(int(x)).count('1') for x in subnet.split('.'))
    
    def get_mac_from_arp(self, ip):
        """Get MAC address from ARP table after actively resolving the IP.

        Hardened 2026-04-30: previously returned None when arp_unpin had cleared
        the static entry and the dynamic ARP cache had aged out. Now does an
        active ping FIRST to force the OS to ARP-resolve, then reads the table.
        Retries up to 3 times because Windows occasionally needs more than one
        ping to populate the table.
        """
        import subprocess
        for attempt in range(3):
            try:
                # Force ARP resolution by pinging. Windows populates the ARP cache
                # only when traffic is exchanged with the IP.
                self.ping_camera(ip, timeout_ms=600)
            except Exception:
                pass
            try:
                startupinfo = subprocess.STARTUPINFO()
                startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                startupinfo.wShowWindow = subprocess.SW_HIDE
                result = subprocess.run(['arp', '-a', ip],
                    capture_output=True, text=True, timeout=5, startupinfo=startupinfo,
                    creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    for line in result.stdout.split('\n'):
                        line = line.strip()
                        if ip in line:
                            # Windows ARP output: "192.168.0.90  aa-bb-cc-dd-ee-ff  dynamic"
                            parts = line.split()
                            for part in parts:
                                if len(part.replace('-', '').replace(':', '')) == 12 and part != ip:
                                    return part.upper().replace('-', ':')
            except Exception:
                pass
            # Brief backoff before retry
            if attempt < 2:
                import time as _t
                _t.sleep(0.4)
        return None
    
    def get_ip_from_neighbor_for_mac(self, mac, iface_alias=None):
        """v5.1.0b4 — reverse ARP lookup: given a MAC, return the IP currently
        associated with it in the Windows neighbor table. Optionally scoped to
        a single interface by alias.

        This is the "they're screaming, listen to who said it" path: when DHCP
        snoop tells us a camera-vendor MAC is on the wire, the cameras have
        almost always also sent ARP-ANNOUNCE / ARP-PROBE for their link-local
        self-assigned IPs (RFC 3927). Those land in Get-NetNeighbor and let
        us go MAC → IP without needing mDNS to come around in its own window.

        Returns IP string or None. Filters out 0.0.0.0 / multicast / broadcast
        / unreachable / incomplete entries."""
        import subprocess
        norm = (mac or '').upper().replace(':', '-').replace('.', '-')
        if len(norm.replace('-', '')) != 12:
            return None
        # Build the PowerShell filter. Quote interface alias if given.
        if iface_alias:
            cmd = (f"Get-NetNeighbor -AddressFamily IPv4 "
                   f"-InterfaceAlias '{iface_alias}' "
                   f"-ErrorAction SilentlyContinue | "
                   f"Where-Object {{ $_.LinkLayerAddress -eq '{norm}' -and "
                   f"$_.State -ne 'Unreachable' }} | "
                   f"Select-Object -ExpandProperty IPAddress")
        else:
            cmd = (f"Get-NetNeighbor -AddressFamily IPv4 "
                   f"-ErrorAction SilentlyContinue | "
                   f"Where-Object {{ $_.LinkLayerAddress -eq '{norm}' -and "
                   f"$_.State -ne 'Unreachable' }} | "
                   f"Select-Object -ExpandProperty IPAddress")
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            result = subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, text=True, timeout=5,
                startupinfo=startupinfo,
                creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode != 0:
                return None
            for line in result.stdout.splitlines():
                ip = line.strip()
                if not ip:
                    continue
                # Filter out garbage: 0.0.0.0, multicast (224-239), broadcast
                if ip == '0.0.0.0' or ip == '255.255.255.255':
                    continue
                try:
                    first_octet = int(ip.split('.')[0])
                    if 224 <= first_octet <= 239:
                        continue
                except (ValueError, IndexError):
                    continue
                return ip
        except Exception:
            pass
        return None

    def arp_pin(self, ip, mac):
        """Pin ARP entry so all traffic to IP goes to specific MAC.
        Note: requires Run as Administrator on Windows for arp -s to work.
        If not admin, pin will fail silently and programming proceeds without it."""
        import subprocess
        try:
            # Windows needs MAC with dashes
            mac_dashes = mac.replace(':', '-').lower()
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            # First delete any existing entry
            subprocess.run(['arp', '-d', ip], capture_output=True, timeout=5,
                startupinfo=startupinfo, creationflags=subprocess.CREATE_NO_WINDOW)
            # Add static entry
            result = subprocess.run(['arp', '-s', ip, mac_dashes],
                capture_output=True, text=True, timeout=5, startupinfo=startupinfo,
                creationflags=subprocess.CREATE_NO_WINDOW)
            return result.returncode == 0
        except:
            return False
    
    def arp_unpin(self, ip):
        """Remove static ARP entry"""
        import subprocess
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            subprocess.run(['arp', '-d', ip], capture_output=True, timeout=5,
                startupinfo=startupinfo, creationflags=subprocess.CREATE_NO_WINDOW)
        except:
            pass

    # =========================================================================
    # LINK-LOCAL ROUTE — reach 169.254.x.x cameras from a static-IP PC
    # Adds a temporary secondary 169.254.100.1 address to the detected
    # interface. This is needed because cameras at 169.254.x.x won't respond
    # to ARP from IPs outside their subnet. The secondary address gives us
    # a source IP the camera can route back to. Your existing IP stays.
    # Uses interface index (a number) — works on any Windows PC.
    # Removed automatically at end of session. Non-persistent on reboot.
    # =========================================================================

    LINKLOCAL_IP = '169.254.100.1'
    LINKLOCAL_MASK = '255.255.0.0'

    def _has_linklocal_route(self):
        """Check if 169.254.100.1 is already on the detected interface.
        Must check the specific IP on the specific interface — other adapters
        often have random 169.254.x.x addresses that don't help us."""
        import subprocess
        iface_idx = getattr(self, '_detected_iface_index', None)
        if iface_idx is None:
            return False
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            result = subprocess.run(
                ['netsh', 'interface', 'ipv4', 'show', 'addresses', str(iface_idx)],
                capture_output=True, text=True, timeout=5,
                startupinfo=startupinfo, creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0 and self.LINKLOCAL_IP in result.stdout:
                return True
        except:
            pass
        return False

    def _hostname_for(self, cam, camera_ip, pinned_mac, programmed_count):
        """v5.2.1 — '<number>-<brand>-<serial-or-mac>' or None. Serial first
        (Axis), else the pinned MAC (Bosch hides its serial while locked),
        else the list's MAC, else ARP for camera_ip. Never 'unknown'."""
        ident = cam.get('serial') or ''
        if not ident or ident.upper() == 'UNKNOWN':
            ident = pinned_mac or cam.get('mac') or ''
        if not ident:
            try:
                ident = self.get_mac_from_arp(camera_ip) or ''
            except Exception:
                ident = ''
        ident = ident.replace(':', '').replace('-', '').strip().lower()
        if not ident or ident == 'unknown':
            return None
        return f"{cam.get('number', str(programmed_count))}-{self.protocol.BRAND_KEY}-{ident}"

    # ------------------------------------------------------------------
    # v5.3.1 — find a camera that landed on some DHCP while the wizard waits
    # ------------------------------------------------------------------
    def _wait_sweep_subnets(self, iface_idx, hint_ip=None):
        """/24 bases worth sweeping from here, without adding aliases: the
        hint's /24, the programming NIC's own /24s, and every Find-Anywhere /24
        this PC already has a route to."""
        out = []
        def _add(base):
            if base and base not in out:
                out.append(base)
        if hint_ip and '.' in hint_ip and not hint_ip.startswith('169.254.'):
            _add(hint_ip.rsplit('.', 1)[0])
        try:
            for a in (_iface_ipv4_state(iface_idx).get('addrs') or []):
                if int(a.get('prefix_len') or 0) >= 16:
                    _add(a['ip'].rsplit('.', 1)[0])
        except Exception:
            pass
        for sn in DEFAULT_FIND_ANYWHERE_SUBNETS:
            try:
                if _have_route_to(f"{sn}.1"):
                    _add(sn)
            except Exception:
                pass
        return out

    def _sweep_find_mac(self, mac, hint_ip, iface_idx):
        """Where is this MAC now? Sweep the likely /24s (fills the ARP table)
        and read the answer from it. Returns an IP or None."""
        want = _normalize_mac(mac)
        if not want:
            return None
        for sn in self._wait_sweep_subnets(iface_idx, hint_ip):
            if self.cancel_flag:
                return None
            try:
                _tcp_probe_sweep(sn)
            except Exception:
                continue
            for e in _arp_table():
                ip = e.get('ip', '')
                if _normalize_mac(e.get('mac')) == want and ip.startswith(sn + '.'):
                    return ip
        return None

    def _camera_is_factory_fresh(self, ip):
        """Strictly factory state, never 'already has a password': a camera
        found this way is programmed without asking, so a configured one must
        never qualify."""
        brand = getattr(self.protocol, 'BRAND_KEY', 'axis')
        try:
            if brand == 'bosch':
                return bool(BoschRCP.needs_initial_password(ip))
            if brand == 'axis':
                r1 = requests.post(f"http://{ip}/axis-cgi/basicdeviceinfo.cgi",
                                   json={"apiVersion": "1.0", "method": "getAllUnrestrictedProperties"},
                                   timeout=4)
                if r1.status_code != 200:
                    return False
                r2 = requests.get(f"http://{ip}/axis-cgi/pwdgrp.cgi", params={"action": "list"}, timeout=4)
                return r2.status_code == 200
        except Exception:
            return False
        return False

    def _harvest_fresh_camera(self, iface_idx, seen_macs):
        """Once a minute while waiting: a factory-fresh camera of this brand on
        any reachable /24 that this run hasn't programmed and the list doesn't
        mark done. Returns {'ip', 'mac'} or None."""
        done = set()
        try:
            for c in self.camera_data.get_all():
                if c.get('processed') and c.get('mac'):
                    done.add(_normalize_mac(c['mac']))
        except Exception:
            pass
        ouis = getattr(self.protocol, 'MAC_OUIS', None)
        for sn in self._wait_sweep_subnets(iface_idx):
            if self.cancel_flag:
                return None
            try:
                _tcp_probe_sweep(sn)
                matches = _arp_matches_in_subnet(sn, oui_bytes=ouis)
            except Exception:
                continue
            for m in matches:
                mk = _normalize_mac(m.get('mac'))
                if not mk or mk in seen_macs or mk in done:
                    continue
                ip = m.get('ip', '')
                if self._wrong_brand(m.get('mac', ''), ip):
                    continue
                if self._camera_is_factory_fresh(ip):
                    return {'ip': ip, 'mac': (m.get('mac', '') or '').replace('-', ':')}
        return None

    def _wrong_brand(self, mac, ip=''):
        """v5.2.1 — True when a device the wizard's wait loop just found is
        NOT the selected brand. The link-local / L2 / mDNS / SSDP pickups are
        Axis-built, so on a Bosch job they grabbed Axis gear: 2026-09-28 an
        AXIS C1004-E speaker on the LAN got ARP-pinned as camera 1 of a Bosch
        run. Axis jobs are untouched. Other brands: own MAC prefix = yes,
        another brand's prefix = no, unknown = one probe in the brand's own
        protocol. Verdicts are cached per run so a skipped device isn't
        re-probed every loop."""
        if getattr(self.protocol, 'BRAND_KEY', 'axis') == 'axis':
            return False
        norm = (mac or '').upper().replace(':', '').replace('-', '')
        key = norm or ip
        cache = self.__dict__.setdefault('_brand_verdicts', {})
        if key in cache:
            return cache[key]
        mine = {bytes(o[:3]).hex().upper() for o in (getattr(self.protocol, 'MAC_OUIS', None) or [])}
        others = {p.replace('-', '').upper() for p in AXIS_OUI_PREFIXES}
        for bkey, cls in PROTOCOLS.items():
            if bkey != self.protocol.BRAND_KEY:
                others |= {bytes(o[:3]).hex().upper() for o in (getattr(cls, 'MAC_OUIS', None) or [])}
        if len(norm) >= 6 and norm[:6] in mine:
            wrong = False
        elif len(norm) >= 6 and norm[:6] in others:
            wrong = True
        elif ip:
            try:
                wrong = not self.protocol.get_discovery_info(ip, timeout=2)
            except Exception:
                wrong = True
        else:
            wrong = True
        cache[key] = wrong
        if wrong:
            self.status_log(f"  Skipping {ip or '?'} ({mac or 'no MAC'}) — not a {self.protocol.BRAND_NAME} camera")
        return wrong

    def _get_interface_index(self):
        """Get the interface index for the active network adapter.
        Returns an integer or None. Checks: cached value, saved setting, then auto-detect."""
        idx = getattr(self, '_detected_iface_index', None)
        if idx is not None:
            return idx
        # Check saved preference from settings. v5.2.1 — only if that port
        # still exists and has link; USB adapters/docks renumber (a saved 19
        # pointed at nothing on Boss 2026-09-28).
        try:
            saved = self.settings.get('general', 'interface_index')
            if saved and _iface_ipv4_state(int(saved))['up']:
                self._detected_iface_index = int(saved)
                return self._detected_iface_index
        except:
            pass
        local_ip, _, _ = self.get_local_network_info()
        return getattr(self, '_detected_iface_index', None)

    def add_linklocal_route(self):
        """Add a temporary secondary 169.254.100.1 to the detected interface.
        Uses PowerShell New-NetIPAddress which adds a secondary address
        WITHOUT converting DHCP to static (netsh add address does that).
        Your existing IP and DHCP lease stay untouched.
        Removed at end of session. Non-persistent: gone on reboot.
        Returns True on success."""
        import subprocess

        if self._has_linklocal_route():
            self._linklocal_route_active = True
            self._linklocal_iface_idx = self._get_interface_index()
            return True  # Already on the correct interface

        iface_idx = self._get_interface_index()
        if iface_idx is None:
            self.log("  Link-local: FAILED — could not detect interface")
            return False

        self._linklocal_route_active = False

        # Training day 2026-05-13, root-caused 2026-07-11: the link-local IP
        # can end up parked on a DIFFERENT interface than the one we're about
        # to add to (dock/USB re-enumeration shifts InterfaceIndex between
        # runs — the training logs show interface 9 in run 1 and interface 3
        # in run 2 — and an earlier pre-flight pass may have added it via a
        # different index). Windows refuses to hold the same unicast IP on
        # two interfaces, so the add fails — and the old code reported that
        # as "Run as Administrator", which was a lie (the app is
        # manifest-elevated). Evict a stray copy before adding.
        try:
            r = subprocess.run(
                ['powershell', '-NoProfile', '-Command',
                 f"(Get-NetIPAddress -IPAddress '{self.LINKLOCAL_IP}' "
                 f"-ErrorAction SilentlyContinue).InterfaceIndex"],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            stray_idxs = [s for s in (r.stdout or '').split() if s.isdigit()]
            if stray_idxs and str(iface_idx) not in stray_idxs:
                subprocess.run(
                    ['powershell', '-NoProfile', '-Command',
                     f"Remove-NetIPAddress -IPAddress '{self.LINKLOCAL_IP}' "
                     f"-Confirm:$false -ErrorAction SilentlyContinue"],
                    capture_output=True, text=True, timeout=10,
                    creationflags=subprocess.CREATE_NO_WINDOW)
                self.log(f"  Link-local: {self.LINKLOCAL_IP} was parked on interface "
                         f"{'/'.join(stray_idxs)} — evicted, re-adding on {iface_idx}")
                time.sleep(1)
        except Exception:
            pass

        # PowerShell New-NetIPAddress adds a secondary address cleanly.
        # Unlike 'netsh add address', it does NOT convert DHCP to static.
        # Two attempts with a settle pause between them: a just-removed
        # address can linger in tentative/DAD state for a moment and make
        # the first re-add fail.
        last_err = ''
        for attempt in (1, 2):
            try:
                cmd = (f"New-NetIPAddress -InterfaceIndex {iface_idx} "
                       f"-IPAddress '{self.LINKLOCAL_IP}' -PrefixLength 16 "
                       f"-SkipAsSource $true -PolicyStore ActiveStore "
                       f"-ErrorAction Stop")
                result = subprocess.run(
                    ['powershell', '-NoProfile', '-Command', cmd],
                    capture_output=True, text=True, timeout=10,
                    creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    self._linklocal_route_active = True
                    self._linklocal_iface_idx = iface_idx
                    self.log(f"  Link-local: {self.LINKLOCAL_IP} on interface {iface_idx}")
                    time.sleep(1)
                    return True
                # Address may already exist on this interface
                if self._has_linklocal_route():
                    self._linklocal_route_active = True
                    self._linklocal_iface_idx = iface_idx
                    self.log(f"  Link-local: {self.LINKLOCAL_IP} already on interface {iface_idx}")
                    return True
                last_err = (result.stderr or result.stdout or '').strip()
            except Exception as e:
                last_err = str(e)
            if attempt == 1:
                time.sleep(2)
        if last_err:
            self.log(f"  Link-local: New-NetIPAddress failed: {last_err.splitlines()[0][:200]}")

        # Last resort: netsh with store=active — the same mechanism the /24
        # pre-flight sweep uses successfully on the same NIC, so if the
        # PowerShell path is blocked (interface state, corporate policy),
        # this one has a proven track record. Non-persistent, gone on reboot.
        try:
            r = subprocess.run(
                ['netsh', 'interface', 'ipv4', 'add', 'address',
                 f"name={iface_idx}", f"address={self.LINKLOCAL_IP}",
                 "mask=255.255.0.0", "store=active"],
                capture_output=True, text=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            if r.returncode == 0 or 'already exists' in (r.stdout + r.stderr).lower():
                time.sleep(1)
                if self._has_linklocal_route():
                    self._linklocal_route_active = True
                    self._linklocal_iface_idx = iface_idx
                    self.log(f"  Link-local: {self.LINKLOCAL_IP} on interface {iface_idx} (netsh fallback)")
                    return True
            nerr = (r.stderr or r.stdout or '').strip()
            if nerr:
                self.log(f"  Link-local: netsh fallback failed: {nerr.splitlines()[0][:200]}")
        except Exception as e:
            self.log(f"  Link-local: netsh fallback error: {e}")

        if not _is_admin_windows():
            self.log("  Link-local: FAILED — Run as Administrator")
        else:
            self.log("  Link-local: FAILED (already elevated — real reason logged above)")
        return False

    def remove_linklocal_route(self):
        """Remove the temporary 169.254.100.1 secondary address."""
        import subprocess

        if not getattr(self, '_linklocal_route_active', False):
            return

        iface_idx = getattr(self, '_linklocal_iface_idx', None)
        if iface_idx is None:
            return

        try:
            cmd = (f"Remove-NetIPAddress -IPAddress '{self.LINKLOCAL_IP}' "
                   f"-InterfaceIndex {iface_idx} -Confirm:$false "
                   f"-ErrorAction SilentlyContinue")
            subprocess.run(
                ['powershell', '-NoProfile', '-Command', cmd],
                capture_output=True, timeout=10,
                creationflags=subprocess.CREATE_NO_WINDOW)
            self._linklocal_route_active = False
            self.log(f"  Link-local: removed {self.LINKLOCAL_IP}")
        except:
            pass

    def _resolve_linklocal_cameras(self, target_mac=None, timeout=4):
        """Probe for link-local cameras via mDNS on the correct interface.
        Uses IP_MULTICAST_IF bound to 169.254.100.1 to force multicast out
        on the link-local interface — critical on multi-adapter systems.
        If target_mac is given, only return cameras matching that MAC.
        Returns list of camera dicts with ip, mac, model, serial."""
        cameras = []
        seen = set()

        # Use the link-local IP for multicast if available, else fall back to detected IP
        multicast_ip = self.LINKLOCAL_IP if getattr(self, '_linklocal_route_active', False) else None
        if not multicast_ip:
            multicast_ip = getattr(self, '_detected_local_ip', None)
        if not multicast_ip:
            multicast_ip, _, _ = self.get_local_network_info()
        if not multicast_ip:
            return cameras

        try:
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM, socket.IPPROTO_UDP)
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_TTL, 255)

            # Force multicast out on link-local interface
            sock.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_IF,
                            socket.inet_aton(multicast_ip))

            sock.bind(('', AxisMDNSDiscovery.MDNS_PORT))

            # Join mDNS multicast on our interface
            mreq = socket.inet_aton(AxisMDNSDiscovery.MDNS_ADDR) + socket.inet_aton(multicast_ip)
            sock.setsockopt(socket.IPPROTO_IP, socket.IP_ADD_MEMBERSHIP, mreq)

            sock.settimeout(0.5)

            # Send mDNS queries
            for service in AxisMDNSDiscovery.SERVICE_TYPES:
                try:
                    query = AxisMDNSDiscovery.build_mdns_query(service)
                    sock.sendto(query, (AxisMDNSDiscovery.MDNS_ADDR, AxisMDNSDiscovery.MDNS_PORT))
                except Exception:
                    pass

            # Listen for responses
            end_time = time.time() + timeout
            queries_sent = 1
            while time.time() < end_time:
                try:
                    data, addr = sock.recvfrom(4096)
                    camera = AxisMDNSDiscovery.parse_mdns_response(data, addr[0])
                    if camera and camera.get('ip'):
                        cam_mac = camera.get('mac', '').upper().replace(':', '')
                        key = cam_mac or camera['ip']
                        if key not in seen:
                            seen.add(key)
                            if target_mac:
                                target_clean = target_mac.upper().replace(':', '').replace('-', '')
                                if cam_mac != target_clean:
                                    continue
                            cameras.append(camera)
                except socket.timeout:
                    if queries_sent < 3:
                        for service in AxisMDNSDiscovery.SERVICE_TYPES:
                            try:
                                query = AxisMDNSDiscovery.build_mdns_query(service)
                                sock.sendto(query, (AxisMDNSDiscovery.MDNS_ADDR, AxisMDNSDiscovery.MDNS_PORT))
                            except Exception:
                                pass
                        queries_sent += 1
                    continue
                except Exception:
                    continue

            sock.close()
        except Exception:
            pass
        return cameras

    def ping_camera(self, ip, timeout_ms=None):
        import subprocess
        if timeout_ms is None:
            timeout_ms = TIMEOUT * 1000
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            cmd = ['ping', '-n', '1', '-w', str(timeout_ms), ip]
            result = subprocess.run(cmd,
                capture_output=True, timeout=(timeout_ms / 1000) + 2, startupinfo=startupinfo,
                creationflags=subprocess.CREATE_NO_WINDOW)
            # Check stdout for "Reply from" — returncode alone can be unreliable
            # when there are multiple adapters or "Destination host unreachable"
            output = result.stdout.decode('utf-8', errors='ignore') if result.stdout else ''
            if 'Reply from' in output and 'unreachable' not in output.lower():
                return True
            return result.returncode == 0 and 'Reply from' in output
        except:
            return False
    
    def watermark_image(self, img_bytes, cam_name=''):
        """Add timestamp watermark to bottom-right corner of image"""
        if not HAS_PIL:
            return img_bytes
        try:
            img = Image.open(BytesIO(img_bytes))
            draw = ImageDraw.Draw(img)
            
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            text = f"{cam_name}  {timestamp}" if cam_name else timestamp
            disclaimer = "NOT FROM CAMERA OVERLAY — added by CCTV IP Toolkit"
            
            # Pick font size based on image width
            img_w, img_h = img.size
            font_size = max(14, img_w // 50)
            disclaimer_font_size = max(10, font_size // 2)
            try:
                font = ImageFont.truetype("arial.ttf", font_size)
                small_font = ImageFont.truetype("arial.ttf", disclaimer_font_size)
            except:
                try:
                    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", font_size)
                    small_font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", disclaimer_font_size)
                except:
                    font = ImageFont.load_default()
                    small_font = font
            
            # Measure main text
            bbox = draw.textbbox((0, 0), text, font=font)
            text_w = bbox[2] - bbox[0]
            text_h = bbox[3] - bbox[1]
            
            # Measure disclaimer
            dbbox = draw.textbbox((0, 0), disclaimer, font=small_font)
            disc_w = dbbox[2] - dbbox[0]
            disc_h = dbbox[3] - dbbox[1]
            
            # Position: bottom-right with padding
            pad = 10
            total_w = max(text_w, disc_w)
            total_h = text_h + disc_h + 4
            x = img_w - total_w - pad
            y = img_h - total_h - pad
            
            # Draw dark background rectangle for readability
            draw.rectangle([x - 6, y - 4, img_w - pad + 6, img_h - pad + 4], fill=(0, 0, 0, 180))
            draw.text((x, y), text, fill=(255, 255, 255), font=font)
            draw.text((x, y + text_h + 2), disclaimer, fill=(200, 200, 200), font=small_font)
            
            buf = BytesIO()
            img.save(buf, format='JPEG', quality=95)
            return buf.getvalue()
        except:
            return img_bytes
    

# ============================================================================
# MAIN
# ============================================================================
def _ensure_admin():
    """Re-launch as Administrator if not already elevated.
    Needed for link-local route and ARP pinning."""
    import ctypes, sys
    try:
        if ctypes.windll.shell32.IsUserAnAdmin():
            return True
    except:
        return True  # Not Windows — skip elevation

    # Re-launch ourselves elevated
    # Works for both .py scripts and PyInstaller .exe
    if getattr(sys, 'frozen', False):
        # Running as compiled .exe
        exe = sys.executable
        args = ' '.join(sys.argv[1:])
    else:
        # Running as .py script
        exe = sys.executable  # python.exe
        args = '"' + '" "'.join(sys.argv) + '"'

    try:
        ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, args, None, 1)
    except:
        pass
    sys.exit(0)


if __name__ == "__main__":
    _ensure_admin()
    # Without an explicit AppUserModelID, Windows groups this PyInstaller-frozen
    # Python app under the generic Python AUMI and the taskbar shows Tk's feather
    # icon regardless of iconbitmap(). Setting our own AUMI before Tk init makes
    # Windows pick up app.ico for the taskbar.
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('thelostping.cctv.toolkit')
    except Exception:
        pass
    root = tk.Tk()
    app = CCTVToolkitApp(root)
    root.mainloop()

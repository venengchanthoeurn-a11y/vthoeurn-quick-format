#!/usr/bin/env python3
"""
E.C.THOEURN-Q-FORMAT — MacBook Local Offline HTTPS Server & Auto-Sync Engine
Runs strictly on 127.0.0.1:47821 (loopback only) via macOS LaunchAgent.
- 100% Offline Ready: serves taskpane, templates, logos & bundled Microsoft office.js locally.
- Auto-Sync: when online, checks GitHub Pages version.json on startup, every 30 min, or on /api/sync,
  and atomically updates local files without ever breaking offline capability.
"""

import concurrent.futures
import http.server
import json
import mimetypes
import os
import platform
import posixpath
import re
import shutil
import socketserver
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

HOST = "127.0.0.1"
PORT = int(os.environ.get("VTHOEURN_PORT", "47821"))
BASE_DIR = os.environ.get(
    "VTHOEURN_HOME",
    os.path.join(os.path.expanduser("~"), "Library", "Application Support", "VthoeurnQuickFormat"),
)
WWW_DIR = os.path.join(BASE_DIR, "www")
CERT_FILE = os.path.join(BASE_DIR, "certs", "localhost.crt")
KEY_FILE = os.path.join(BASE_DIR, "certs", "localhost.key")
STATE_FILE = os.path.join(WWW_DIR, ".sync_state.json")

REMOTE_BASE = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
REMOTE_RAW_BASE = "https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main"
REMOTE_VERSION_URL = REMOTE_BASE + "/version.json"
REMOTE_MAC_BASE = REMOTE_BASE + "/mac"
REMOTE_MAC_RAW_BASE = REMOTE_RAW_BASE + "/mac"

RIBBON_ICON_KEYS = [
    "thesis", "autoslide", "slideupd", "justify", "cleanai", "paste",
    "toc", "math", "khdate", "numword", "calc", "char", "line", "para",
    "mergepdf", "tocupd", "list", "pagenum", "fontsync", "imgtbl", "perf",
    "visual", "lang",
]

SYNC_FILES = [
    "taskpane.html",
    "commands.html",
    "thesis_dialog.html",
    "slide_dialog.html",
    "taskpane.js",
    "commands.js",
    "taskpane.css",
    "icons.js",
    "lang.js",
    "chart_editor.js",
    "ooxml_tools.js",
    "math_omml.js",
    "visual_templates.js",
    "visual_catalog.js",
    "kbach_textures.js",
    "ume_logos.js",
    "khmer_templates.js",
    "khmer_tools.js",
    "auto_slide_mac.js",
    "ppt_mac.js",
    "assets/icon-16.png",
    "assets/icon-32.png",
    "assets/icon-80.png",
    "assets/wu_logo.png",
] + [
    f"assets/ribbon/r_{k}_{sz}.png"
    for k in RIBBON_ICON_KEYS
    for sz in (16, 32, 80)
]

SYNC_LOCK = threading.Lock()
SYNC_STATUS = {
    "version": 42,
    "updatedAt": "",
    "lang": "kh",
    "ribbonSeq": 1,
    "lastSyncOk": False,
    "lastSyncTime": 0,
    "online": False,
}

# Exact 1-line Ribbon translations (<=12 chars, crisp 1-line!) matching Windows KH / EN / KH+EN
RIBBON_STRINGS_EN = {
    "B.Brand": "E.C.THOEURN",
    "B.Lang": "Lang•v42",
    "I.LKh": "Khmer (KH)",
    "I.LEn": "English (EN)",
    "I.LBo": "Khmer + English",
    "I.Sync": "Update / System Info (v42)",
    "B.Thesis": "Thesis",
    "B.Just": "Justify",
    "B.Cln": "Clean AI",
    "B.Paste": "Smart Paste",
    "B.Toc": "Auto TOC",
    "B.Math": "Math AI",
    "B.AutoSl": "Auto Slide Design",
    "B.SlUpd": "Update Slides",
    "I.SlLay": "Update Slide Layout",
    "I.SlTpl": "Update Theme / Color",
    "I.SlRed": "Redesign Old Slides",
    "B.JustP": "Smart Justify",
    "B.ClnP": "Clean AI",
    "B.TocSl": "Agenda Slide",
    "B.Date": "KhmerDate",
    "I.DtNow": "Insert Today (Shape 11pt)",
    "I.DtSel": "Convert Selected Date",
    "I.DtDlg": "Khmer Calendar (Lunar↔Solar)",
    "B.Num": "Num→Words",
    "I.NmSel": "Convert Selected Number",
    "I.NmDlg": "Open Number → Words",
    "B.Calc": "CalcChart",
    "B.Chr": "Char+",
    "I.CM1": "Tighten -0.1 pt",
    "I.CP1": "Expand +0.1 pt",
    "I.CM2": "Tighten -0.2 pt",
    "I.CP2": "Expand +0.2 pt",
    "I.CM5": "Tighten -0.5 pt",
    "I.CP5": "Expand +0.5 pt",
    "I.CRst": "Reset Spacing (0 pt)",
    "B.Ln": "Line+",
    "I.L10": "Line 1.0 (Single)",
    "I.L115": "Line 1.15",
    "I.L125": "Line 1.25",
    "I.L15": "Line 1.5",
    "I.L20": "Line 2.0 (Double)",
    "B.Pr": "Para+",
    "I.ALft": "Align Left",
    "I.FSpc": "Fix Extra Spaces",
    "I.FBrk": "Fix Shift+Enter",
    "I.PBp": "Space Before +6 pt",
    "I.PBm": "Space Before -6 pt",
    "I.PAp": "Space After +6 pt",
    "I.PAm": "Space After -6 pt",
    "I.PRst": "Reset Paragraph (0 pt)",
    "B.ClnDoc": "CleanAll",
    "B.ClnSl": "CleanAll",
    "B.Pdf": "MergePDF",
    "B.MthDoc": "MathAll",
    "B.MthSl": "MathAll",
    "B.TocUp": "UpdateTOC",
    "B.Lst": "Lists",
    "I.H1": "Level 1 (Heading 1)",
    "I.H2": "Level 2 (Heading 2)",
    "I.H3": "Level 3 (Heading 3)",
    "I.H4": "Level 4 (Heading 4)",
    "I.HRm": "Remove from TOC",
    "I.FxL": "Fix List Indent",
    "I.Rs1": "Restart Numbering at 1",
    "B.Pg": "Pages+",
    "I.Pg3": "3-Part Page Setup (Thesis)",
    "I.PgK": "Khmer Numbers (១, ២, ៣)",
    "I.PgR": "Roman Numbers (i, ii, iii)",
    "I.PgA": "Arabic Numbers (1, 2, 3)",
    "I.PgX": "Remove Page Numbers",
    "I.Sec": "Insert Next Section",
    "I.Lnd": "Landscape Page",
    "B.Font": "FontSync",
    "B.IT": "Img•Table",
    "I.ImI": "Image In Line",
    "I.ImT": "Image Top & Bottom",
    "I.ImS": "Image Square Wrap",
    "I.ImF": "Fit Image to Page",
    "I.ImA": "Fix All Images",
    "I.TbC": "Fix Current Table",
    "I.TbA": "Fix All Tables",
    "I.TbH2": "Repeat 2 Header Rows",
    "I.TbF": "AutoFit Table 100%",
    "B.Prf": "Speed",
    "I.Opt": "Optimize Document Speed",
    "I.Cmp": "Compress Images",
    "B.TplW": "Coverbook",
    "B.TplP": "100Slides",
    "B.Vis": "VisualPro",
    "I.TplW": "School Coverbooks (77)",
    "I.TplP": "Khmer Hol Slides (100)",
    "I.Vis": "Chart (+Excel) & SmartArt",
    "I.All": "Open Full Taskpane",
}

RIBBON_STRINGS_BOTH = {
    "B.Brand": "អ.ច.ធឿន",
    "B.Lang": "KH/EN•v42",
    "B.Thesis": "Thesis",
    "B.Just": "តម្រឹម•Just",
    "B.Cln": "លុប•CleanAI",
    "B.Date": "ថ្ងៃខែ•Date",
    "B.Num": "លេខ→Words",
    "B.Calc": "គណនា•Calc",
    "B.Chr": "អក្សរ•Char+",
    "B.Ln": "បន្ទាត់•Ln+",
    "B.Pr": "កថាខណ្ឌ+",
    "B.ClnDoc": "សម្អាត•All",
    "B.ClnSl": "សម្អាត•All",
    "B.Pdf": "តភ្ជាប់PDF",
    "B.MthDoc": "គណិត•Math",
    "B.MthSl": "គណិត•Math",
    "B.TocUp": "UpdateTOC",
    "B.Lst": "លេខ•Lists",
    "B.Pg": "ទំព័រ•Pg+",
    "B.Font": "Font•ខ្មែរ",
    "B.IT": "រូប•Table",
    "B.Prf": "ល្បឿន•Spd",
    "B.TplW": "Coverbook",
    "B.TplP": "100Slide",
    "B.Vis": "រចនា•Pro",
}


def get_macos_device_info():
    """Collect real macOS version, build number, chip & device name for System Info dialog."""
    os_ver = ""
    os_build = ""
    dev_name = ""
    arch = platform.machine() or "arm64"
    chip = "Apple Silicon (arm64)" if "arm" in arch.lower() else f"Intel ({arch})"
    if sys.platform == "darwin":
        for cmd, target in [
            (["/usr/bin/sw_vers", "-productVersion"], "ver"),
            (["/usr/bin/sw_vers", "-buildVersion"], "build"),
            (["/usr/sbin/scutil", "--get", "ComputerName"], "name"),
        ]:
            try:
                out = subprocess.check_output(cmd, stderr=subprocess.DEVNULL, timeout=2).decode("utf-8", errors="ignore").strip()
                if target == "ver" and out:
                    os_ver = out
                elif target == "build" and out:
                    os_build = out
                elif target == "name" and out:
                    dev_name = out
            except Exception:
                pass
    if not os_ver:
        try:
            os_ver = platform.mac_ver()[0] or ""
        except Exception:
            os_ver = ""
    if not dev_name:
        dev_name = platform.node() or "MacBook"
    os_lbl = f"macOS {os_ver} ({arch})" if os_ver else f"macOS ({arch})"
    return {
        "osLabel": os_lbl,
        "osVersion": f"macOS {os_ver}" if os_ver else "macOS",
        "osBuild": f"{os_build} (64-bit)" if os_build else f"64-bit ({arch})",
        "deviceName": dev_name,
        "chip": chip,
        "arch": arch,
    }


def notify_macos(title, message):
    """Best-effort non-blocking native macOS notification banner (ZERO modal/floating window!)."""
    if sys.platform != "darwin":
        return
    def _send():
        try:
            t_esc = str(title).replace("\\", "\\\\").replace('"', '\\"')
            m_esc = str(message).replace("\\", "\\\\").replace('"', '\\"')
            subprocess.run(
                ["/usr/bin/osascript", "-e", f'display notification "{m_esc}" with title "{t_esc}"'],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=3,
            )
        except Exception:
            pass
    threading.Thread(target=_send, daemon=True).start()


def clear_office_wef_caches():
    """Clear macOS Word & PowerPoint WEF Ribbon caches so new Ribbon language/labels load immediately on reopen!"""
    home = os.path.expanduser("~")
    cache_dirs = [
        os.path.join(home, "Library", "Containers", "com.microsoft.Word", "Data", "Library", "Application Support", "Microsoft", "Office", "16.0", "Wef"),
        os.path.join(home, "Library", "Containers", "com.microsoft.Powerpoint", "Data", "Library", "Application Support", "Microsoft", "Office", "16.0", "Wef"),
        os.path.join(home, "Library", "Containers", "com.microsoft.PowerPoint", "Data", "Library", "Application Support", "Microsoft", "Office", "16.0", "Wef"),
        os.path.join(home, "Library", "Group Containers", "UBF8T346G9.Office", "Wef"),
    ]
    cleared = 0
    for cdir in cache_dirs:
        if not os.path.isdir(cdir):
            continue
        try:
            for entry in os.listdir(cdir):
                ep = os.path.join(cdir, entry)
                try:
                    if os.path.isdir(ep):
                        shutil.rmtree(ep, ignore_errors=True)
                    else:
                        os.remove(ep)
                    cleared += 1
                except Exception:
                    pass
        except Exception:
            pass
    return cleared


def prompt_reopen_office_for_ribbon(lang):
    """Non-blocking native macOS 1-click prompt to reopen Word/PowerPoint so the translated Ribbon labels appear immediately!"""
    if sys.platform != "darwin":
        return
    lbl = {"kh": "ភាសាខ្មែរ (KH)", "en": "English (EN)", "both": "ខ្មែរ + English"}[lang]
    ex_txt = {"kh": "លុបAI, តម្រឹមស្អាត, ថ្ងៃខែខ្មែរ...", "en": "Clean AI, Justify, KhmerDate...", "both": "លុប•CleanAI, តម្រឹម•Just..."}[lang]
    def _run():
        try:
            msg = (
                f"បានប្តូរភាសាទៅជា {lbl} រួចរាល់!\\n\\n"
                f"ចុច «បើកឡើងវិញឥឡូវ» ដើម្បីឱ្យប៊ូតុងលើ Ribbon ({ex_txt}) ប្តូរភាសាភ្លាមៗ។\\n"
                f"(Word/PowerPoint នឹងសួររក្សាទុក បើមានឯកសារមិនទាន់ Save)"
            )
            script = (
                f'display dialog "{msg}" with title "E.C.THOEURN-Q-FORMAT" '
                'buttons {"ពេលក្រោយ", "បើកឡើងវិញឥឡូវ"} default button "បើកឡើងវិញឥឡូវ" '
                'with icon note giving up after 25'
            )
            res = subprocess.run(["/usr/bin/osascript", "-e", script], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=30)
            out = res.stdout.decode("utf-8", errors="ignore")
            if "បើកឡើងវិញឥឡូវ" not in out:
                return
            apps_to_reopen = []
            for app_name in ("Microsoft Word", "Microsoft PowerPoint"):
                chk = subprocess.run(["/usr/bin/pgrep", "-x", app_name], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                if chk.returncode == 0:
                    apps_to_reopen.append(app_name)
                    subprocess.run(["/usr/bin/osascript", "-e", f'tell application "{app_name}" to quit saving ask'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=10)
            # Wait up to 8s for graceful exit
            for _ in range(16):
                still_running = False
                for app_name in apps_to_reopen:
                    if subprocess.run(["/usr/bin/pgrep", "-x", app_name], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode == 0:
                        still_running = True
                if not still_running:
                    break
                time.sleep(0.5)
            clear_office_wef_caches()
            for app_name in apps_to_reopen:
                subprocess.run(["/usr/bin/open", "-a", app_name], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=5)
        except Exception:
            pass
    threading.Thread(target=_run, daemon=True).start()


def apply_manifest_language(mdata, lang, seq=None):
    """Translate <bt:String id="..." DefaultValue="..." /> inside manifest XML for kh / en / both + bump 4th build digit to defeat macOS Wef cache!"""
    try:
        text = mdata.decode("utf-8")
        if seq is not None:
            build_num = max(1, int(seq) % 65000)
            text = re.sub(r"<Version>\s*42\.0\.0\.\d+\s*</Version>", f"<Version>42.0.0.{build_num}</Version>", text, count=1)
        if lang in ("en", "both"):
            table = RIBBON_STRINGS_EN if lang == "en" else RIBBON_STRINGS_BOTH
            def _rep(m):
                sid = m.group(1)
                if sid in table:
                    val = (
                        table[sid]
                        .replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;")
                        .replace('"', "&quot;")
                    )
                    return f'<bt:String id="{sid}" DefaultValue="{val}" />'
                return m.group(0)
            text = re.sub(r'<bt:String id="([^"]+)" DefaultValue="[^"]*"\s*/>', _rep, text)
        return text.encode("utf-8")
    except Exception:
        return mdata

EXTRA_MIME = {
    ".js": "application/javascript; charset=utf-8",
    ".mjs": "application/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".html": "text/html; charset=utf-8",
    ".htm": "text/html; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".xml": "application/xml; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".woff2": "font/woff2",
}


def detect_disk_version():
    try:
        tp = os.path.join(WWW_DIR, "taskpane.js")
        if os.path.isfile(tp):
            with open(tp, "r", encoding="utf-8", errors="ignore") as f:
                head = f.read(1024)
            m = re.search(r"CURRENT_MAC_VERSION\s*=\s*(\d+)", head)
            if m:
                return int(m.group(1))
    except Exception:
        pass
    return 0


def load_sync_state():
    disk_ver = detect_disk_version()
    if disk_ver > 0:
        SYNC_STATUS["version"] = disk_ver
    try:
        if os.path.isfile(STATE_FILE):
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    st_ver = int(data.get("version", 0) or 0)
                    SYNC_STATUS["version"] = disk_ver if disk_ver > 0 else (st_ver or 42)
                    if disk_ver == 0 or st_ver == disk_ver:
                        SYNC_STATUS["updatedAt"] = str(data.get("updatedAt", ""))
                    st_lang = str(data.get("lang", "") or "")
                    if st_lang in ("kh", "en", "both"):
                        SYNC_STATUS["lang"] = st_lang
                    st_seq = int(data.get("ribbonSeq", 0) or 0)
                    if st_seq > 0:
                        SYNC_STATUS["ribbonSeq"] = st_seq
    except Exception:
        pass


def save_sync_state(ver, updated_at, lang=None, ribbon_seq=None):
    try:
        os.makedirs(WWW_DIR, exist_ok=True)
        if lang in ("kh", "en", "both"):
            SYNC_STATUS["lang"] = lang
        if ribbon_seq is not None and int(ribbon_seq) > 0:
            SYNC_STATUS["ribbonSeq"] = int(ribbon_seq)
        tmp = STATE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(
                {
                    "version": ver,
                    "updatedAt": updated_at,
                    "lang": SYNC_STATUS.get("lang", "kh"),
                    "ribbonSeq": SYNC_STATUS.get("ribbonSeq", 1),
                    "syncedAt": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
                },
                f,
                indent=2,
            )
        os.replace(tmp, STATE_FILE)
    except Exception:
        pass


def _curl_fetch_bytes(url, timeout=12):
    curl_bin = "/usr/bin/curl" if os.path.isfile("/usr/bin/curl") else shutil.which("curl")
    if not curl_bin:
        raise RuntimeError("curl not found")
    res = subprocess.run(
        [
            curl_bin,
            "-fsSL",
            "--max-time",
            str(int(max(3, timeout))),
            "-H",
            "Cache-Control: no-cache",
            "-H",
            "Pragma: no-cache",
            "-A",
            "ECThoeurnQFormatMac-OfflineSync/36",
            url,
        ],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=int(max(5, timeout)) + 4,
    )
    if res.returncode != 0:
        err = res.stderr.decode("utf-8", errors="ignore").strip()
        raise RuntimeError(f"curl exit {res.returncode}: {err[:160]}")
    return res.stdout


def fetch_bytes(url, timeout=10):
    # On macOS, /usr/bin/curl uses Apple's native Keychain/SecureTransport trust store,
    # avoiding Python's common SSL: CERTIFICATE_VERIFY_FAILED error on macOS!
    if sys.platform == "darwin" and os.path.isfile("/usr/bin/curl"):
        return _curl_fetch_bytes(url, timeout=timeout)
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "ECThoeurnQFormatMac-OfflineSync/36",
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if getattr(resp, "status", 200) != 200:
                raise RuntimeError(f"HTTP {resp.status}")
            return resp.read()
    except Exception as e:
        if shutil.which("curl") or os.path.isfile("/usr/bin/curl"):
            return _curl_fetch_bytes(url, timeout=timeout)
        raise e


def check_internet_fast():
    """Ultra-fast real internet connectivity check (<300ms when online, <=3s when offline)."""
    ts = int(time.time())
    probes = [
        f"{REMOTE_VERSION_URL}?t={ts}",
        "https://captive.apple.com/hotspot-detect.html",
    ]
    curl_bin = "/usr/bin/curl" if os.path.isfile("/usr/bin/curl") else shutil.which("curl")
    for url in probes:
        try:
            if curl_bin:
                res = subprocess.run(
                    [curl_bin, "-fsSI", "--connect-timeout", "2", "--max-time", "3", "-H", "Cache-Control: no-cache", url],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5,
                )
                if res.returncode == 0:
                    SYNC_STATUS["online"] = True
                    return True
            else:
                req = urllib.request.Request(url, method="HEAD", headers={"Cache-Control": "no-cache"})
                with urllib.request.urlopen(req, timeout=3) as resp:
                    if getattr(resp, "status", 200) < 400:
                        SYNC_STATUS["online"] = True
                        return True
        except Exception:
            continue
    SYNC_STATUS["online"] = False
    return False


def write_wef_manifests(mdata):
    """Atomically write manifest bytes into existing Word & PowerPoint wef/ directories."""
    home = os.path.expanduser("~")
    targets = [
        os.path.join(home, "Library", "Containers", "com.microsoft.Word", "Data", "Documents", "wef", "vthoeurn-quick-format.xml"),
        os.path.join(home, "Library", "Containers", "com.microsoft.Word", "Data", "Documents", "wef", "VthoeurnQuickFormat.xml"),
        os.path.join(home, "Library", "Containers", "com.microsoft.Powerpoint", "Data", "Documents", "wef", "vthoeurn-quick-format.xml"),
        os.path.join(home, "Library", "Containers", "com.microsoft.Powerpoint", "Data", "Documents", "wef", "VthoeurnQuickFormat.xml"),
        os.path.join(home, "Library", "Containers", "com.microsoft.PowerPoint", "Data", "Documents", "wef", "vthoeurn-quick-format.xml"),
    ]
    updated_any = False
    for tpath in targets:
        try:
            if os.path.isfile(tpath):
                existing = open(tpath, "rb").read()
                if existing != mdata:
                    tmp = tpath + ".tmp"
                    with open(tmp, "wb") as f:
                        f.write(mdata)
                    os.replace(tmp, tpath)
                    updated_any = True
        except Exception:
            pass
    return updated_any


def sync_office_manifests_best_effort(ts):
    """Best-effort update of Word/PowerPoint wef/ manifests while preserving user's Ribbon language."""
    try:
        mdata = fetch_bytes(f"{REMOTE_MAC_BASE}/manifest-offline.xml?t={ts}", timeout=12)
        if b"<OfficeApp" not in mdata or b"7a4e9c21-5f8b-4d3a-9e12-6c3b8a9f4d10" not in mdata:
            return False
        # Keep clean Khmer master copy in BASE_DIR so /api/set-lang works 100% offline!
        try:
            master_mf = os.path.join(BASE_DIR, "manifest-offline.xml")
            tmp_m = master_mf + ".tmp"
            with open(tmp_m, "wb") as f:
                f.write(mdata)
            os.replace(tmp_m, master_mf)
        except Exception:
            pass
        localized = apply_manifest_language(mdata, SYNC_STATUS.get("lang", "kh"), seq=SYNC_STATUS.get("ribbonSeq", 1))
        changed = write_wef_manifests(localized)
        if changed:
            clear_office_wef_caches()
        return changed
    except Exception:
        return False


def apply_ribbon_language_offline(lang):
    """Switch Word & PowerPoint wef/ Ribbon manifest to kh / en / both 100% offline + bust Office Wef cache!"""
    if lang not in ("kh", "en", "both"):
        lang = "kh"
    next_seq = int(SYNC_STATUS.get("ribbonSeq", 1) or 1) + 1
    save_sync_state(SYNC_STATUS.get("version", 42), SYNC_STATUS.get("updatedAt", ""), lang=lang, ribbon_seq=next_seq)
    master_mf = os.path.join(BASE_DIR, "manifest-offline.xml")
    mdata = None
    try:
        if os.path.isfile(master_mf):
            mdata = open(master_mf, "rb").read()
    except Exception:
        mdata = None
    if not mdata or b"<OfficeApp" not in mdata:
        try:
            mdata = fetch_bytes(f"{REMOTE_MAC_BASE}/manifest-offline.xml?t={int(time.time())}", timeout=8)
            if mdata and b"<OfficeApp" in mdata:
                with open(master_mf, "wb") as f:
                    f.write(mdata)
        except Exception:
            mdata = None
    manifest_updated = False
    if mdata and b"<OfficeApp" in mdata:
        localized = apply_manifest_language(mdata, lang, seq=next_seq)
        manifest_updated = write_wef_manifests(localized)
        clear_office_wef_caches()
    return manifest_updated


def perform_sync(force=False):
    if not SYNC_LOCK.acquire(blocking=False):
        return {
            "ok": True,
            "busy": True,
            "online": SYNC_STATUS["online"],
            "updated": False,
            "version": SYNC_STATUS["version"],
            "updatedAt": SYNC_STATUS["updatedAt"],
        }
    try:
        ts = int(time.time())
        disk_ver = detect_disk_version()
        if disk_ver > 0:
            SYNC_STATUS["version"] = disk_ver

        try:
            raw_ver = fetch_bytes(f"{REMOTE_VERSION_URL}?t={ts}", timeout=8)
            meta = json.loads(raw_ver.decode("utf-8-sig"))
        except Exception as e:
            SYNC_STATUS["online"] = False
            SYNC_STATUS["lastSyncOk"] = False
            return {
                "ok": True,
                "online": False,
                "updated": False,
                "version": SYNC_STATUS["version"],
                "updatedAt": SYNC_STATUS["updatedAt"],
                "reason": str(e),
            }

        SYNC_STATUS["online"] = True
        remote_ver = int(meta.get("version", SYNC_STATUS["version"]))
        remote_upd = str(meta.get("updatedAt", ""))

        if (
            not force
            and disk_ver >= remote_ver
            and SYNC_STATUS["updatedAt"]
            and remote_upd == SYNC_STATUS["updatedAt"]
            and remote_ver == SYNC_STATUS["version"]
        ):
            SYNC_STATUS["lastSyncOk"] = True
            SYNC_STATUS["lastSyncTime"] = ts
            return {
                "ok": True,
                "online": True,
                "updated": False,
                "version": SYNC_STATUS["version"],
                "updatedAt": SYNC_STATUS["updatedAt"],
            }

        # Atomic parallel staging download with automatic retry + raw.githubusercontent.com mirror fallback!
        stage_dir = tempfile.mkdtemp(prefix="vth_sync_", dir=BASE_DIR)
        try:
            def _dl_one(rel):
                urls = [
                    f"{REMOTE_MAC_BASE}/{rel}?t={ts}",
                    f"{REMOTE_MAC_RAW_BASE}/{rel}?t={ts}",
                ]
                last_err = None
                for u in urls:
                    try:
                        data = fetch_bytes(u, timeout=20)
                        if len(data) < 32:
                            raise RuntimeError(f"File too small: {rel}")
                        if rel.endswith(".html") and b"<html" not in data.lower():
                            raise RuntimeError(f"Invalid HTML: {rel}")
                        dst = os.path.join(stage_dir, *rel.split("/"))
                        os.makedirs(os.path.dirname(dst), exist_ok=True)
                        with open(dst, "wb") as f:
                            f.write(data)
                        return (rel, dst)
                    except Exception as ex:
                        last_err = ex
                raise last_err

            downloaded = []
            failed = []
            with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
                fut_map = {pool.submit(_dl_one, rel): rel for rel in SYNC_FILES}
                for fut, rel in fut_map.items():
                    try:
                        downloaded.append(fut.result())
                    except Exception as ex:
                        failed.append(f"{rel}:{ex}")

            # Commit every downloaded core file even if a non-critical icon had a transient blip
            core_ok = any(rel == "thesis_dialog.html" for rel, _ in downloaded) and any(rel == "taskpane.js" for rel, _ in downloaded)
            if not core_ok and failed:
                raise RuntimeError("Core sync failed: " + "; ".join(failed[:3]))

            for rel, staged_path in downloaded:
                target = os.path.join(WWW_DIR, *rel.split("/"))
                os.makedirs(os.path.dirname(target), exist_ok=True)
                os.replace(staged_path, target)

            # Best-effort update Word & PowerPoint wef/ manifests + server script too
            manifest_updated = sync_office_manifests_best_effort(ts)
            try:
                srv_path = os.path.join(BASE_DIR, "vthoeurn_mac_server.py")
                if os.path.isfile(srv_path):
                    srv_bytes = fetch_bytes(f"{REMOTE_MAC_BASE}/vthoeurn_mac_server.py?t={ts}", timeout=12)
                    if b"def perform_sync" in srv_bytes and b"def check_internet_fast" in srv_bytes:
                        compile(srv_bytes.decode("utf-8"), "vthoeurn_mac_server.py", "exec")
                        if open(srv_path, "rb").read() != srv_bytes:
                            tmp_srv = srv_path + ".tmp"
                            with open(tmp_srv, "wb") as f:
                                f.write(srv_bytes)
                            os.replace(tmp_srv, srv_path)
                            # Let macOS LaunchAgent (KeepAlive=true) restart with the updated server code & new SYNC_FILES
                            threading.Timer(1.8, lambda: os._exit(0)).start()
            except Exception:
                pass

            SYNC_STATUS["version"] = detect_disk_version() or remote_ver
            SYNC_STATUS["updatedAt"] = remote_upd
            SYNC_STATUS["lastSyncOk"] = True
            SYNC_STATUS["lastSyncTime"] = ts
            save_sync_state(SYNC_STATUS["version"], remote_upd)
            return {
                "ok": True,
                "online": True,
                "updated": True,
                "manifestUpdated": manifest_updated,
                "files": len(downloaded),
                "version": SYNC_STATUS["version"],
                "updatedAt": remote_upd,
            }
        finally:
            shutil.rmtree(stage_dir, ignore_errors=True)
    except Exception as e:
        SYNC_STATUS["lastSyncOk"] = False
        return {
            "ok": True,
            "online": SYNC_STATUS["online"],
            "updated": False,
            "version": SYNC_STATUS["version"],
            "updatedAt": SYNC_STATUS["updatedAt"],
            "error": str(e),
        }
    finally:
        SYNC_LOCK.release()


def background_sync_loop():
    time.sleep(3)
    while True:
        try:
            perform_sync(force=False)
        except Exception:
            pass
        time.sleep(180)  # Re-check every 3 minutes when Mac is online


class VthoeurnHandler(http.server.BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        # Quiet background daemon logging (only errors go to stderr)
        pass

    def _send_bytes(self, status, ctype, payload):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Connection", "close")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(payload)

    def _send_json(self, status, obj):
        self._send_bytes(
            status,
            "application/json; charset=utf-8",
            json.dumps(obj, ensure_ascii=False).encode("utf-8"),
        )

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, HEAD, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Content-Length", "0")
        self.send_header("Connection", "close")
        self.end_headers()

    def do_HEAD(self):
        self.do_GET()

    def do_GET(self):
        parsed = urllib.parse.urlsplit(self.path)
        req_path = urllib.parse.unquote(parsed.path or "/")

        if req_path == "/api/health":
            dev = get_macos_device_info()
            self._send_json(
                200,
                {
                    "ok": True,
                    "mode": "offline",
                    "version": SYNC_STATUS["version"],
                    "updatedAt": SYNC_STATUS["updatedAt"],
                    "lang": SYNC_STATUS.get("lang", "kh"),
                    "online": SYNC_STATUS["online"],
                    "lastSyncOk": SYNC_STATUS["lastSyncOk"],
                    "osLabel": dev["osLabel"],
                    "osVersion": dev["osVersion"],
                    "osBuild": dev["osBuild"],
                    "deviceName": dev["deviceName"],
                    "chip": dev["chip"],
                },
            )
            return

        if req_path == "/api/netcheck":
            online_now = check_internet_fast()
            self._send_json(
                200,
                {
                    "ok": True,
                    "online": online_now,
                    "version": detect_disk_version() or SYNC_STATUS["version"],
                    "checkedAt": int(time.time()),
                },
            )
            return

        if req_path == "/api/set-lang":
            qs = urllib.parse.parse_qs(parsed.query)
            lang = qs.get("lang", ["kh"])[0].lower()
            if lang not in ("kh", "en", "both"):
                lang = "kh"
            silent = qs.get("silent", ["0"])[0] in ("1", "true", "yes")
            mf_upd = apply_ribbon_language_offline(lang)
            if not silent:
                if mf_upd:
                    prompt_reopen_office_for_ribbon(lang)
                else:
                    lbl = {"kh": "ភាសាខ្មែរ (KH)", "en": "English (EN)", "both": "ខ្មែរ + English"}[lang]
                    notify_macos("E.C.THOEURN-Q-FORMAT", f"បានប្តូរភាសាទៅជា {lbl} រួចរាល់!")
            self._send_json(200, {"ok": True, "lang": lang, "manifestUpdated": mf_upd})
            return

        if req_path == "/api/sync":
            qs = urllib.parse.parse_qs(parsed.query)
            force = qs.get("force", ["0"])[0] in ("1", "true", "yes")
            do_notify = qs.get("notify", ["0"])[0] in ("1", "true", "yes")
            res = perform_sync(force=force)
            if do_notify:
                ver = res.get("version", SYNC_STATUS.get("version", 42))
                if not res.get("online"):
                    notify_macos("E.C.THOEURN-Q-FORMAT", f"ម៉ូដ Offline — កម្មវិធីនៅតែប្រើបាន ១០០% (v{ver})")
                elif res.get("updated"):
                    extra = " • បើក Word/PPT ឡើងវិញដើម្បីឃើញ Ribbon ថ្មី" if res.get("manifestUpdated") else ""
                    notify_macos("E.C.THOEURN-Q-FORMAT", f"អាប់ដេតជោគជ័យ v{ver} ({res.get('files', 0)} ឯកសារ){extra}")
                else:
                    notify_macos("E.C.THOEURN-Q-FORMAT", f"កម្មវិធីរបស់អ្នកជាកំណែថ្មីបំផុតហើយ (v{ver})")
            self._send_json(200, res)
            return

        if req_path in ("/", ""):
            req_path = "/taskpane.html"

        # Normalize & prevent directory traversal
        norm = posixpath.normpath(req_path).lstrip("/")
        if norm.startswith("..") or "/.." in norm:
            self._send_bytes(403, "text/plain; charset=utf-8", b"Forbidden")
            return

        full = os.path.realpath(os.path.join(WWW_DIR, *norm.split("/")))
        www_real = os.path.realpath(WWW_DIR)
        if not (full == www_real or full.startswith(www_real + os.sep)):
            self._send_bytes(403, "text/plain; charset=utf-8", b"Forbidden")
            return

        # Smart Office.js locale & telemetry fallbacks so ANY macOS UI language works 100% offline!
        if not os.path.isfile(full):
            lower_norm = norm.lower()
            if lower_norm.startswith("officejs/") and lower_norm.endswith("/office_strings.js"):
                fallback = os.path.join(WWW_DIR, "officejs", "en-us", "office_strings.js")
                if os.path.isfile(fallback):
                    full = fallback
            elif lower_norm.startswith("officejs/telemetry/") and lower_norm.endswith(".js"):
                self._send_bytes(200, "application/javascript; charset=utf-8", b"/* offline telemetry stub */\n")
                return

        # On-demand auto-fetch & permanent offline cache for any newly added ribbon icon / command file
        if not os.path.isfile(full):
            ext_try = os.path.splitext(norm)[1].lower()
            if ext_try in (".png", ".jpg", ".jpeg", ".svg", ".js", ".html", ".css"):
                ts_now = int(time.time())
                for base_u in (REMOTE_MAC_BASE, REMOTE_MAC_RAW_BASE):
                    try:
                        fetched = fetch_bytes(f"{base_u}/{norm}?t={ts_now}", timeout=8)
                        if len(fetched) >= 32 and (ext_try != ".png" or fetched[:4] == b"\x89PNG"):
                            os.makedirs(os.path.dirname(full), exist_ok=True)
                            tmp_f = full + ".tmp"
                            with open(tmp_f, "wb") as wf:
                                wf.write(fetched)
                            os.replace(tmp_f, full)
                            break
                    except Exception:
                        continue

        if not os.path.isfile(full):
            self._send_bytes(404, "text/plain; charset=utf-8", b"Not Found")
            return

        ext = os.path.splitext(full)[1].lower()
        ctype = EXTRA_MIME.get(ext) or mimetypes.guess_type(full)[0] or "application/octet-stream"
        try:
            with open(full, "rb") as f:
                data = f.read()
            self._send_bytes(200, ctype, data)
        except Exception:
            self._send_bytes(500, "text/plain; charset=utf-8", b"Read Error")


class ThreadingTCPServerReuse(socketserver.ThreadingMixIn, http.server.HTTPServer):
    allow_reuse_address = True
    daemon_threads = True


def main():
    load_sync_state()
    if not os.path.isfile(CERT_FILE) or not os.path.isfile(KEY_FILE):
        sys.stderr.write(f"[VthoeurnServer] Missing TLS cert/key in {os.path.dirname(CERT_FILE)}\n")
        sys.exit(1)

    t = threading.Thread(target=background_sync_loop, daemon=True)
    t.start()

    httpd = ThreadingTCPServerReuse((HOST, PORT), VthoeurnHandler)
    ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    ctx.load_cert_chain(certfile=CERT_FILE, keyfile=KEY_FILE)
    httpd.socket = ctx.wrap_socket(httpd.socket, server_side=True)
    sys.stderr.write(f"[VthoeurnServer] Offline HTTPS ready on https://localhost:{PORT} (www={WWW_DIR})\n")
    sys.stderr.flush()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()

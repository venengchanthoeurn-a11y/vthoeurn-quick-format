#!/usr/bin/env python3
"""
E.C.THOEURN-Q-FORMAT — MacBook Local Offline HTTPS Server & Auto-Sync Engine
Runs strictly on 127.0.0.1:47821 (loopback only) via macOS LaunchAgent.
- 100% Offline Ready: serves taskpane, templates, logos & bundled Microsoft office.js locally.
- Auto-Sync: when online, checks GitHub Pages version.json on startup, every 30 min, or on /api/sync,
  and atomically updates local files without ever breaking offline capability.
"""

import base64
import concurrent.futures
import functools
import gzip
import http.server
import io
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
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape as xml_escape, unescape as xml_unescape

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
REMOTE_VERSION_RAW_URL = REMOTE_RAW_BASE + "/version.json"
REMOTE_MAC_BASE = REMOTE_BASE + "/mac"
REMOTE_MAC_RAW_BASE = REMOTE_RAW_BASE + "/mac"

RIBBON_ICON_KEYS = [
    "thesis", "autoslide", "slideupd", "justify", "cleanai", "paste",
    "toc", "math", "khdate", "numword", "calc", "char", "line", "para",
    "mergepdf", "tocupd", "list", "pagenum", "fontsync", "imgtbl", "perf",
    "visual", "lang", "update", "sysinfo",
    "mailmerge", "dedup", "cleanall", "coverbook", "footnotes",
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
    "mail_merge_mac.js",
    "mail_merge_dialog.html",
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
    "version": 45,
    "displayVersion": "V1.2.1",
    "updatedAt": "",
    "lang": "kh",
    "ribbonSeq": 1,
    "lastSyncOk": False,
    "lastSyncTime": 0,
    "online": False,
}

# Exact 1-line Ribbon translations (100% of ALL 102 ShortStrings!) matching Windows KH / EN / KH+EN
RIBBON_STRINGS_EN = {
    "GS.Title": "E.C.THOEURN-Q-FORMAT",
    "Tab.Label": "E.C.THOEURN-Q-FORMAT",
    "H.GrpLbl": "E.C.THOEURN-Q-FORMAT",
    "H.BtnLbl": "E.C.THOEURN-Q-FORMAT",
    "G.Brand": "E.C.THOEURN",
    "G.Ess": "Essentials (1-Click)",
    "G.Create": "Thesis • Mail Merge",
    "G.Clean": "Justify • Clean AI",
    "G.Batch": "Clean All • Paste • Math",
    "G.Khmer": "Khmer Calendar • Calc",
    "G.Space": "Fonts • Spacing",
    "G.Toc": "TOC • Lists • Footnotes",
    "G.Page": "Pages • Tables • Speed",
    "G.Design": "Templates • Visual Pro",
    "G.Fmt": "Calendar • Spacing • Clean",
    "G.Pro": "TOC • Tables • Visual Pro",
    "B.Brand": "E.C.THOEURN",
    "B.Lang": "Lang (KH/EN)",
    "B.Upd": "Update V1.2.1",
    "I.LKh": "Khmer (KH)",
    "I.LEn": "English (EN)",
    "I.LBo": "Khmer + English",
    "I.Sync": "Update / Sync V1.2.1",
    "B.Thesis": "Thesis",
    "B.Just": "Justify",
    "B.Cln": "CleanAI",
    "B.Dedup": "DedupSpc",
    "B.Paste": "Smart Paste",
    "B.Toc": "AutoTOC",
    "B.Math": "MathAI",
    "B.AutoSl": "AutoSlide",
    "B.SlUpd": "UpdSlide",
    "I.SlLay": "Update Slide Layout",
    "I.SlTpl": "Update Theme / Color",
    "I.SlRed": "Redesign Old Slides",
    "B.JustP": "Smart Justify",
    "B.ClnP": "Clean AI",
    "B.TocSl": "Agenda Slide",
    "I.MthS": "Math AI (This Slide)",
    "I.MthA": "Math AI (All Slides)",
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
    "I.FSpc": "Remove Double Spaces",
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
    "B.Fn": "Footnotes+",
    "I.FnC": "Convert AI/Web → Footnotes",
    "I.FnF": "Fix & Standardize Footnotes",
    "I.FnR": "Renumber Footnotes 1, 2, 3...",
    "I.FnCp": "Copy All + Footnotes ⌘A",
    "I.FnPs": "Paste & Keep Footnotes",
    "I.FnDl": "Delete Footnotes Select/Page",
    "I.FnAp": "Format APA 7th Standard",
    "I.FnIe": "Format IEEE [1] Standard",
    "I.FnEn": "Convert Endnotes → Footnotes",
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
    "B.TplW": "Cover77",
    "B.TplP": "100Slides",
    "B.MailM": "MailMerge",
    "B.Vis": "VisualPro",
    "B.Pane": "FullPane",
    "I.TplW": "School Coverbooks (77)",
    "I.TplP": "Khmer Hol Slides (100)",
    "I.Vis": "Chart (+Excel) & SmartArt",
    "I.All": "Open Full Taskpane",
}

RIBBON_STRINGS_BOTH = {
    "GS.Title": "E.C.THOEURN-Q-FORMAT",
    "Tab.Label": "E.C.THOEURN-Q-FORMAT",
    "H.GrpLbl": "E.C.THOEURN-Q-FORMAT",
    "H.BtnLbl": "E.C.THOEURN-Q-FORMAT",
    "G.Brand": "អ.ច.ធឿន • Brand",
    "G.Ess": "សំខាន់ • Essentials",
    "G.Create": "សារណា • Mail Merge",
    "G.Clean": "តម្រឹម • Clean AI",
    "G.Batch": "សម្អាត • Paste • Math",
    "G.Khmer": "ខ្មែរ • Calendar • Calc",
    "G.Space": "Font • Spacing",
    "G.Toc": "មាតិកា • Footnotes",
    "G.Page": "ទំព័រ • តារាង • Speed",
    "G.Design": "គំរូ • Visual Pro",
    "G.Fmt": "គម្លាត • Clean AI",
    "G.Pro": "មាតិកា • Visual Pro",
    "B.Brand": "អ.ច.ធឿន",
    "B.Lang": "ភាសា / Lang",
    "B.Upd": "Update V1.2.1",
    "B.MailM": "MailMerge",
    "B.Dedup": "ដកឃ្លា•Spc",
    "I.LKh": "ភាសាខ្មែរ (KH)",
    "I.LEn": "English (EN)",
    "I.LBo": "ខ្មែរ + English (KH+EN)",
    "B.Thesis": "Thesis",
    "B.AutoSl": "ស្លាយ•SlideAI",
    "B.SlUpd": "Update•ស្លាយ",
    "I.SlLay": "Update ទម្រង់ • Layout",
    "I.SlTpl": "Update គំរូ • Theme",
    "I.SlRed": "Redesign ស្លាយចាស់",
    "B.Just": "តម្រឹម•Just",
    "B.Cln": "លុប•CleanAI",
    "B.Paste": "Paste•ស្អាត",
    "B.Toc": "មាតិកា•TOC",
    "B.TocSl": "មាតិកា•TOC",
    "B.Math": "គណិត•Math",
    "I.MthS": "គណិត Slide នេះ • Math",
    "I.MthA": "គណិតទាំងអស់ • MathAll",
    "B.Date": "ថ្ងៃខែ•Date",
    "I.DtNow": "ថ្ងៃនេះ • Insert Today",
    "I.DtSel": "បំលែងថ្ងៃ • Convert Date",
    "I.DtDlg": "ប្រតិទិនខ្មែរ • Calendar",
    "B.Num": "លេខ→Words",
    "I.NmSel": "បំលែងលេខ • Quick Convert",
    "I.NmDlg": "លេខ→អក្សរ • Num→Words",
    "B.Calc": "គណនា•Calc",
    "B.Chr": "អក្សរ•Char+",
    "I.CM1": "បង្រួម -0.1 pt • Tighten",
    "I.CP1": "ពង្រីក +0.1 pt • Expand",
    "I.CM2": "បង្រួម -0.2 pt • Tighten",
    "I.CP2": "ពង្រីក +0.2 pt • Expand",
    "I.CM5": "បង្រួម -0.5 pt • Tighten",
    "I.CP5": "ពង្រីក +0.5 pt • Expand",
    "I.CRst": "ស្ដារដើម 0 pt • Reset",
    "B.Ln": "បន្ទាត់•Ln+",
    "I.L10": "បន្ទាត់ 1.0 • Single",
    "I.L115": "បន្ទាត់ 1.15 • Line",
    "I.L125": "បន្ទាត់ 1.25 • Line",
    "I.L15": "បន្ទាត់ 1.5 • Line",
    "I.L20": "បន្ទាត់ 2.0 • Double",
    "B.Pr": "កថាខណ្ឌ•Para",
    "I.ALft": "តម្រឹមឆ្វេង • Align Left",
    "I.FSpc": "លុបដកឃ្លា • Fix Spaces",
    "I.FBrk": "កែ Shift+Enter • Breaks",
    "I.PBp": "មុន +6 pt • Before +6",
    "I.PBm": "មុន -6 pt • Before -6",
    "I.PAp": "ក្រោយ +6 pt • After +6",
    "I.PAm": "ក្រោយ -6 pt • After -6",
    "I.PRst": "ស្ដារ 0 pt • Reset Para",
    "B.ClnDoc": "សម្អាត•All",
    "B.ClnSl": "សម្អាត•All",
    "B.Pdf": "តភ្ជាប់•PDF",
    "B.MthDoc": "គណិត•All",
    "B.MthSl": "គណិត•All",
    "B.TocUp": "Update•TOC",
    "B.Lst": "លេខ•Lists",
    "I.H1": "កម្រិត ១ • Heading 1",
    "I.H2": "កម្រិត ២ • Heading 2",
    "I.H3": "កម្រិត ៣ • Heading 3",
    "I.H4": "កម្រិត ៤ • Heading 4",
    "I.HRm": "ដកពីមាតិកា • Remove TOC",
    "I.FxL": "តម្រៀបបញ្ជី • Fix Indent",
    "I.Rs1": "ចាប់ផ្តើម ១ • Restart 1",
    "B.Fn": "Footnotes+",
    "I.FnC": "បម្លែង AI/Web → Footnotes",
    "I.FnF": "ជួសជុល Footnotes ស្ដង់ដារ",
    "I.FnR": "រៀបលេខរៀង 1, 2, 3...",
    "I.FnCp": "Copy ទាំងអស់+Footnotes ⌘A",
    "I.FnPs": "Paste រក្សា/បម្លែង Footnotes",
    "I.FnDl": "លុប Footnotes តាមចិត្ត...",
    "I.FnAp": "ស្តង់ដារ APA 7th",
    "I.FnIe": "ស្តង់ដារ IEEE [1]",
    "I.FnEn": "Endnotes → Footnotes",
    "B.Pg": "ទំព័រ•Pg+",
    "I.Pg3": "លេខ ៣ ផ្នែក • 3-Part",
    "I.PgK": "លេខខ្មែរ • Khmer (១,២)",
    "I.PgR": "លេខរ៉ូមាំង • Roman (i,ii)",
    "I.PgA": "លេខអារ៉ាប់ • Arabic (1,2)",
    "I.PgX": "លុបលេខទំព័រ • Remove",
    "I.Sec": "បំបែក Section • Break",
    "I.Lnd": "ទំព័រផ្តេក • Landscape",
    "B.Font": "Font•ខ្មែរ",
    "B.IT": "រូប•Table",
    "I.ImI": "រូប In Line • Wrap",
    "I.ImT": "រូប Top & Bottom",
    "I.ImS": "រូប Square Wrap",
    "I.ImF": "សម្រួលរូប • Fit Page",
    "I.ImA": "ជួសជុលរូបទាំងអស់ • All",
    "I.TbC": "ជួសជុលតារាង • Fix Table",
    "I.TbA": "តារាងទាំងអស់ • Fix All",
    "I.TbH2": "ក្បាល ២ ជួរ • 2 Headers",
    "I.TbF": "តម្រូវតារាង • AutoFit",
    "B.Prf": "ល្បឿន•Spd",
    "I.Opt": "បង្កើនល្បឿន • Optimize",
    "I.Cmp": "បង្រួមរូបភាព • Compress",
    "B.TplW": "Coverbook",
    "B.TplP": "100Slides",
    "B.Vis": "រចនា•Pro",
    "B.Pane": "ផ្ទាំង•Pane",
    "I.TplW": "Coverbook 77 ម៉ូដ",
    "I.TplP": "100 Slides ហូលខ្មែរ",
    "I.Vis": "Chart (+Excel) • SmartArt",
}


_CACHED_MAC_INFO = None
_NETCHECK_CACHE = {"ts": 0.0, "online": None}
_STATIC_CACHE = {}
_STATIC_CACHE_LOCK = threading.Lock()
_STATIC_CACHE_MAX = 160
_PRINT_HTML_LOCK = threading.Lock()
_LATEST_PRINT_HTML = b"<!DOCTYPE html><html><body style='font-family:sans-serif;padding:24px;'>No print preview queued yet.</body></html>"


def save_file_to_downloads(filename, raw_bytes, open_file=True, reveal=False):
    """Save generated .docx / .csv directly to ~/Downloads on macOS and optionally open it via /usr/bin/open.
    Works reliably even from inside Office for Mac WKWebView sandbox dialogs where <a download> is blocked!"""
    raw_name = os.path.basename(str(filename or "Vthoeurn_MailMerge.docx")).strip()
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", raw_name).strip(" .")
    if not safe_name:
        safe_name = "Vthoeurn_MailMerge.docx"
    dl_dir = os.path.join(os.path.expanduser("~"), "Downloads")
    os.makedirs(dl_dir, exist_ok=True)
    target = os.path.join(dl_dir, safe_name)
    # If file exists and is open/locked, append timestamp suffix so we never fail
    if os.path.exists(target):
        stem, ext = os.path.splitext(safe_name)
        target = os.path.join(dl_dir, f"{stem}_{time.strftime('%H%M%S')}{ext}")
    tmp_path = target + ".tmp"
    with open(tmp_path, "wb") as wf:
        wf.write(raw_bytes)
    os.replace(tmp_path, target)
    opened = False
    if sys.platform == "darwin":
        try:
            if reveal:
                subprocess.Popen(["/usr/bin/open", "-R", target], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                opened = True
            elif open_file:
                subprocess.Popen(["/usr/bin/open", target], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                opened = True
        except Exception:
            opened = False
    return {
        "ok": True,
        "path": target,
        "filename": os.path.basename(target),
        "size": len(raw_bytes),
        "opened": opened,
    }

# ==============================================================================
# ULTRA-FAST OOXML POWERPOINT CLEAN ENGINE (1-500 SLIDES IN < 0.8s ON M1!)
# Permanently removes 100% of red spellcheck squiggly underlines across ALL runs,
# endParaRPr, defRPr, SlideLayouts & SlideMasters (stays gone EVEN WHEN EDITING!)
# while 100% preserving original shapes, colors, sizes, images, tables & charts!
# ==============================================================================
_KHMER_RANGE_RE = re.compile(r"[\u1780-\u17FF]")
_AI_JUNK_CHARS_RE = re.compile(r"[\u25CC\uFFFD\u200C\u200D\uFEFF\u2060\u00AD\u200E\u200F\u202A-\u202E\u2028\u2029]")
_NBSP_RE = re.compile(r"[\u00A0\u2000-\u200A\u202F\u205F\u3000]")
_AI_CITATIONS_RE = re.compile(
    r"【[^】]{1,80}】|\[cite:\s*[^\]]{1,40}\]|\bciteturn\d+[a-z0-9_]*\b|\uE200[^\uE201]{1,120}\uE201|\(utm_source=chatgpt\.com[^)]*\)",
    re.IGNORECASE,
)
_AI_MD_LINK_RE = re.compile(r"\[([^\]\r\n]{1,140})\]\((https?:\/\/[^)\s]{4,300})\)", re.IGNORECASE)
_AI_MD_BOLD_RE = re.compile(r"\*\*\*|\*\*|~~|`")
_MUOL_FONT_RE = re.compile(r"muol|moul|khmer m1|khmer m2", re.IGNORECASE)
_AI_WEB_FONT_RE = re.compile(
    r"^(?:söhne|sohne|inter|roboto|segoe ui(?: variable)?|helvetica neue|open sans|google sans(?: text)?|"
    r"consolas|menlo|monaco|courier new|sf pro(?: text| display)?|system-ui|-apple-system|source sans(?: pro| 3)?|noto sans)$",
    re.IGNORECASE,
)
_COMMON_KH_WORDS = sorted([
    "សាកលវិទ្យាល័យ", "គណៈកម្មាធិការ", "អធិបតេយ្យភាព", "រដ្ឋធម្មនុញ្ញ", "ប្រជាពលរដ្ឋ",
    "ប្រវត្តិសាស្ត្រ", "ប្រជាធិបតេយ្យ", "សិក្សាស្រាវជ្រាវ", "សេចក្ដីសន្និដ្ឋាន", "សេចក្តីសន្និដ្ឋាន",
    "បច្ចេកវិទ្យា", "គោលនយោបាយ", "ព្រះមហាក្សត្រ", "ឧត្តមសិក្សា", "សាធារណរដ្ឋ",
    "សេចក្ដីផ្ដើម", "សេចក្តីផ្តើម", "ឆ្លុះបញ្ចាំង", "ម្យ៉ាងវិញទៀត", "ទស្សនវិជ្ជា",
    "វិធីសាស្ត្រ", "ភូមិសាស្ត្រ", "ទំនាក់ទំនង", "សន្និដ្ឋាន", "ប្រៀបធៀប",
    "ក្របខ័ណ្ឌ", "ទស្សនវិទូ", "អភិវឌ្ឍន៍", "សេដ្ឋកិច្ច", "ស្រាវជ្រាវ",
    "អន្តរជាតិ", "សាធារណៈ", "គោលការណ៍", "គោលបំណង", "កែសម្រួល",
    "វាយតម្លៃ", "ស្ថិរភាព", "យុត្តិធម៌", "ឯករាជ្យ", "បូរណភាព",
    "សកម្មភាព", "ស័ក្តិសម", "គ្រប់គ្រង", "នយោបាយ", "វិទ្យាល័យ",
    "សហគមន៍", "សេចក្ដី", "សេចក្តី", "សមាជិក", "ប្រជាជន",
    "ព្រមទាំង", "ក៏ដូចជា", "ដោយឡែក", "ខាងក្រោម", "ខាងក្រោយ",
    "ខាងស្ដាំ", "ខាងឆ្វេង", "លទ្ធផល", "អរិយធម៌", "រដ្ឋបាល",
    "ប្រព័ន្ធ", "ស្ថាប័ន", "នីតិរដ្ឋ", "ទស្សនៈ", "អនុវត្ត",
    "ខាងលើ", "ខាងមុខ", "បរិបទ", "នីមួយៗ", "សំណួរ",
    "ដើម្បី", "សម្រាប់", "ជាមួយ", "ចំពោះ", "ប៉ុន្តែ",
    "ទោះបី", "ដូច្នេះ", "ក្រសួង", "សង្គម", "វប្បធម៌",
    "មាត្រា", "ប្រការ", "ជំពូក", "ផ្នែក", "ច្បាប់",
    "អំពី", "រវាង", "ក្រោម", "សាលា", "កម្រិត",
    "វិធី", "ស្តីពី", "ស្ដីពី", "ដោយ", "ក្នុង",
    "ក្រៅ", "តាម", "ដល់", "ដែល", "របស់",
    "ភ្ជាប់", "សង្ខេប", "សរុប", "ជាតិ", "ទៅជា",
    "ដូចជា", "សាមញ្ញ", "ម្ដង", "ម្តង", "រីឯ",
    "នេះ", "នោះ", "ទាំង", "អស់", "មួយ",
    "ត្រូវ", "បាន", "មាន", "នឹង", "និង",
    "នៃ", "លើ", "នៅ", "ពី", "ទៅ",
    "មក", "ឱ្យ", "ជា", "គឺ", "មិន", "ការ", "ភាព",
    "រដ្ឋាភិបាល", "រាជ", "បន្ទុក", "ទំនើប", "ទទួល", "ស្លាយ", "គោល",
    "កម្ពស់", "កាត់បន្ថយ", "លើក", "បន្ថយ", "បង្កើត", "បង្កើន", "សមរម្យ", "បរិមាណ", "គុណភាព", "យុវជន",
], key=len, reverse=True)
_KH_WORDS_BY_FIRST = {}
for _kw in _COMMON_KH_WORDS:
    _KH_WORDS_BY_FIRST.setdefault(_kw[0], []).append(_kw)


def _is_kh_dep_or_sign(ch):
    c = ord(ch)
    return (0x17B6 <= c <= 0x17D1) or c in (0x17D3, 0x17D6, 0x17DD)


def _is_kh_cons_or_indep(ch):
    return "\u1780" <= ch <= "\u17B3"


def _is_kh_letter(ch):
    c = ord(ch)
    return (0x1780 <= c <= 0x17D3) or c in (0x17D7, 0x17DC, 0x17DD)


def _skip_kh_cluster(s, idx):
    n = len(s)
    j = idx + 1
    while j < n:
        if s[j] == "\u17D2" and j + 1 < n and _is_kh_cons_or_indep(s[j + 1]):
            j += 2
            continue
        if _is_kh_dep_or_sign(s[j]):
            j += 1
            continue
        break
    return j


_CF_TOKENIZER_INIT = False
_CF_LIB = None
_CF_KH_LOCALE = None


class _CFRange(object):
    pass


def _get_macos_cf_khmer_breaks(text):
    """Use macOS native CoreFoundation CFStringTokenizer (Apple ICU 40,000-word Khmer dictionary!)
    for exact dictionary-grade Khmer word boundaries at native C speed on MacBook M1."""
    global _CF_TOKENIZER_INIT, _CF_LIB, _CF_KH_LOCALE
    if sys.platform != "darwin":
        return None
    if not _CF_TOKENIZER_INIT:
        _CF_TOKENIZER_INIT = True
        try:
            import ctypes

            class CFRange(ctypes.Structure):
                _fields_ = [("location", ctypes.c_long), ("length", ctypes.c_long)]

            cf = ctypes.CDLL("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation")
            cf.CFStringCreateWithCharacters.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long]
            cf.CFStringCreateWithCharacters.restype = ctypes.c_void_p
            cf.CFLocaleCreate.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
            cf.CFLocaleCreate.restype = ctypes.c_void_p
            cf.CFStringTokenizerCreate.argtypes = [ctypes.c_void_p, ctypes.c_void_p, CFRange, ctypes.c_ulong, ctypes.c_void_p]
            cf.CFStringTokenizerCreate.restype = ctypes.c_void_p
            cf.CFStringTokenizerAdvanceToNextToken.argtypes = [ctypes.c_void_p]
            cf.CFStringTokenizerAdvanceToNextToken.restype = ctypes.c_ulong
            cf.CFStringTokenizerGetCurrentTokenRange.argtypes = [ctypes.c_void_p]
            cf.CFStringTokenizerGetCurrentTokenRange.restype = CFRange
            cf.CFRelease.argtypes = [ctypes.c_void_p]
            cf.CFRelease.restype = None

            loc_u16 = "km_KH".encode("utf-16-le")
            loc_str = cf.CFStringCreateWithCharacters(None, loc_u16, len(loc_u16) // 2)
            _CF_KH_LOCALE = cf.CFLocaleCreate(None, loc_str)
            cf.CFRelease(loc_str)
            _CF_LIB = (cf, CFRange)
        except Exception:
            _CF_LIB = None
            _CF_KH_LOCALE = None
    if not _CF_LIB or not _CF_KH_LOCALE:
        return None
    try:
        cf, CFRange = _CF_LIB
        # Only BMP chars in Khmer; guard against non-BMP surrogate offset drift
        if any(ord(c) > 0xFFFF for c in text):
            return None
        u16 = text.encode("utf-16-le")
        n_units = len(u16) // 2
        cf_str = cf.CFStringCreateWithCharacters(None, u16, n_units)
        if not cf_str:
            return None
        tok = cf.CFStringTokenizerCreate(None, cf_str, CFRange(0, n_units), 0, _CF_KH_LOCALE)
        breaks = []
        if tok:
            while cf.CFStringTokenizerAdvanceToNextToken(tok) != 0:
                rng = cf.CFStringTokenizerGetCurrentTokenRange(tok)
                end_pos = rng.location + rng.length
                if 0 < end_pos < len(text):
                    breaks.append(end_pos)
            cf.CFRelease(tok)
        cf.CFRelease(cf_str)
        return breaks
    except Exception:
        return None


def _is_valid_kh_break(s, pos):
    n = len(s)
    if pos <= 0 or pos >= n:
        return False
    prev, curr = s[pos - 1], s[pos]
    if prev.isspace() or curr.isspace() or prev == "\u200B" or curr == "\u200B":
        return False
    if prev == "\u17D2" or curr == "\u17D2" or prev == "\u17D0" or _is_kh_dep_or_sign(curr):
        return False
    # Khmer phonology guard: NEVER break before a coda consonant carrying Bantoc/Robat/Toandakhiat/Ahsda (ដំណាក់|កាល, ជាក់|ស្ដែង, សំ|ខាន់ៗ)
    if pos + 1 < n and s[pos + 1] in "\u17CB\u17CC\u17CD\u17CF":
        return False
    # Khmer Prefix-Coeng guard: NEVER split a bare prefix consonant from its Coeng cluster (បន្ថយ, បន្ទុក, បង្កើត, កម្ពស់, សម្រេច)
    if pos + 1 < n and s[pos + 1] == "\u17D2" and _is_kh_cons_or_indep(prev) and (pos < 2 or s[pos - 2] != "\u17D2"):
        if pos == 1 or not _is_kh_cons_or_indep(s[pos - 2]):
            return False
    if curr in "។៕៖ៗ៚៙,.;:?!)]}»\u201D\u2019\"'%-–—/" or prev in "([{«\u201C\u2018$":
        return False
    if prev.isascii() and prev.isalnum() and curr.isascii() and curr.isalnum():
        return False
    if ("\u17E0" <= prev <= "\u17E9") and ("\u17E0" <= curr <= "\u17E9"):
        return False
    if _is_kh_letter(prev) and _is_kh_cons_or_indep(curr):
        return True
    if _is_kh_letter(prev) and (("\u17E0" <= curr <= "\u17E9") or (curr.isascii() and curr.isalnum()) or curr in "([{«"):
        return True
    if (("\u17E0" <= prev <= "\u17E9") or (prev.isascii() and prev.isalnum()) or prev in ")]»-\u2013\u2014/") and (_is_kh_cons_or_indep(curr) or ("\u17E0" <= curr <= "\u17E9")):
        return True
    return False


def _has_kh_vowel_after(s, idx):
    n = len(s)
    j = idx + 1
    while j + 1 < n and s[j] == "\u17D2" and _is_kh_cons_or_indep(s[j + 1]):
        j += 2
    return j < n and _is_kh_dep_or_sign(s[j])


def _split_long_kh_span(text, start, end, breaks):
    if end - start < 6:
        return
    cur = start
    last_sp = start
    while cur < end:
        if cur in breaks:
            last_sp = cur
        nxt = _skip_kh_cluster(text, cur)
        if cur - last_sp >= 3 and nxt < end and _is_valid_kh_break(text, cur):
            has_v = _has_kh_vowel_after(text, cur)
            has_c = (cur + 2 < end and text[cur + 1] == "\u17D2")
            is_final_bare_coda = (not has_v and not has_c and (nxt >= end or text[nxt] in "។៕៖ៗ៚៙,.;:?!)]}»\u201D\u2019\"'%-–—/" or not _is_kh_letter(text[nxt])))
            is_mid_bare_coda = (not has_v and not has_c and nxt < end and _is_kh_cons_or_indep(text[nxt]) and (_has_kh_vowel_after(text, nxt) or (nxt + 2 < end and text[nxt + 1] == "\u17D2")))
            if not is_final_bare_coda and not is_mid_bare_coda and (has_v or has_c or (cur - last_sp >= 6)):
                breaks.add(cur)
                last_sp = cur
        cur = nxt


def _apply_smart_khmer_anti_stretch_py(seg_str):
    """Keep normal U+0020 spaces alive so algn='just' pulls BOTH left & right edges flush straight!
    Micro-space runs (sz='100') at Khmer word boundaries distribute slack evenly so spaces NEVER explode into craters."""
    if not seg_str:
        return seg_str
    return seg_str.replace("\u2005\u200B", " ").replace("\u2005", " ")


@functools.lru_cache(maxsize=4096)
def _segment_khmer_fast(text):
    """Dictionary-grade Khmer ZWSP segmentation (Apple ICU CFStringTokenizer on macOS + syllable auto-flow + smart anti-stretch)
    so Standard Justify (algn='just') wraps Khmer lines cleanly with 100% Normal letter spacing & ZERO giant space gaps!"""
    if not text or not _KHMER_RANGE_RE.search(text):
        return text
    clean = text.replace("\u200B", "")
    n = len(clean)
    if n < 5:
        return clean
    breaks = set()
    locked = bytearray(n)
    pos = 0
    while pos < n:
        ch = clean[pos]
        if not _is_kh_letter(ch):
            pos += 1
            continue
        hit = None
        cands = _KH_WORDS_BY_FIRST.get(ch)
        if cands:
            for w in cands:
                wl = len(w)
                if pos + wl <= n and clean.startswith(w, pos):
                    after = pos + wl
                    if after >= n or (not _is_kh_dep_or_sign(clean[after]) and clean[after] != "\u17D2"):
                        hit = w
                        break
        if hit:
            if _is_valid_kh_break(clean, pos):
                breaks.add(pos)
            # Only lock short indivisible words (<= 6 chars) so multi-syllable compounds auto-flow smoothly!
            if len(hit) <= 6:
                for k in range(pos + 1, pos + len(hit)):
                    locked[k] = 1
            else:
                _split_long_kh_span(clean, pos, pos + len(hit), breaks)
            pos += len(hit)
            if _is_valid_kh_break(clean, pos):
                breaks.add(pos)
        else:
            pos = _skip_kh_cluster(clean, pos)

    # Native macOS Apple ICU Khmer word tokenizer (exact Windows ICU parity!)
    cf_brks = _get_macos_cf_khmer_breaks(clean)
    if cf_brks:
        for b in cf_brks:
            if 0 < b < n and not locked[b] and _is_valid_kh_break(clean, b):
                breaks.add(b)

    # Ensure breaks after -, –, —, / before Khmer consonants & around digits/ASCII
    for i in range(1, n):
        if not locked[i] and _is_valid_kh_break(clean, i):
            prev, curr = clean[i - 1], clean[i]
            if prev in "-\u2013\u2014/)]»" or (prev.isascii() and prev.isalnum()) or ("\u17E0" <= prev <= "\u17E9") or (curr.isascii() and curr.isalnum()) or ("\u17E0" <= curr <= "\u17E9"):
                breaks.add(i)

    # Auto-flow sweep: split any remaining unbroken Khmer span >= 7 chars (between breaks or spaces) at clean syllable boundaries!
    split_pts = {b for b in breaks if 0 < b < n and not locked[b]}
    for i, ch in enumerate(clean):
        if ch == " ":
            split_pts.add(i)
            if i + 1 < n:
                split_pts.add(i + 1)
    sorted_pre = sorted(split_pts)
    prev_pt = 0
    for next_pt in sorted_pre + [n]:
        if next_pt - prev_pt >= 7:
            sub = clean[prev_pt:next_pt]
            if _KHMER_RANGE_RE.search(sub):
                _split_long_kh_span(clean, prev_pt, next_pt, breaks)
        prev_pt = next_pt

    if not breaks:
        return _apply_smart_khmer_anti_stretch_py(clean)
    out = []
    prev = 0
    for idx in sorted(breaks):
        if idx > prev and idx < n and not locked[idx]:
            out.append(clean[prev:idx])
            out.append("\u200B")
            prev = idx
    out.append(clean[prev:])
    return _apply_smart_khmer_anti_stretch_py("".join(out))


def _clean_ai_run_text(raw, clean_ai=True):
    if not raw:
        return raw
    s = _AI_JUNK_CHARS_RE.sub("", raw)
    s = _NBSP_RE.sub(" ", s)
    if clean_ai:
        s = _AI_CITATIONS_RE.sub("", s)
        s = _AI_MD_LINK_RE.sub(r"\1", s)
        s = _AI_MD_BOLD_RE.sub("", s)
        s = re.sub(r"[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE00-\uFE0F\u23F0\u23F3\u2B50\u2B55]", "", s)
        s = s.replace(" \u2014 ", " - ").replace("\u2014", "-").replace("\u2013", "-")
        s = s.replace("\u201C", '"').replace("\u201D", '"').replace("\u2018", "'").replace("\u2019", "'")
    # Canonical Khmer vowel/coeng repair (PDF/AI broken cluster order)
    s = re.sub(r"[ \t]+(?=[\u17B6-\u17D3\u17DD])", "", s)
    s = re.sub(r"\u17D2[ \t]+(?=[\u1780-\u17B3])", "\u17D2", s)
    s = s.replace("\u17C1\u17B6", "\u17C4").replace("\u17B6\u17C1", "\u17C4")
    s = s.replace("\u17C1\u17B8", "\u17BE").replace("\u17B8\u17C1", "\u17BE")
    s = s.replace("\u17C1\u17B9", "\u17BF").replace("\u17C1\u17BA", "\u17C0")
    s = re.sub(r"([\u17B6-\u17C5])(\u17D2[\u1780-\u17B3])", r"\2\1", s)
    s = re.sub(r"[ ]{2,}", " ", s)
    s = re.sub(r"[ ]+([។៕៖ៗ៚,.;:?!)\]\u00BB])", r"\1", s)
    s = re.sub(r"([(\[\u00AB])[ ]+", r"\1", s)
    return s


def _segment_runs_exact_py(run_texts, clean_ai=True):
    """Exact character-to-run mapped AI cleanup + Khmer ICU ZWSP segmentation across split <a:r> runs.
    Preserves 100% of every run's exact color, bold, italic & font size boundary (ZERO color bleed!)"""
    if not run_texts:
        return run_texts
    # Pass 1: Cross-run AI citation & markdown link/bold stripping
    raw_runs = [_clean_ai_run_text(t or "", clean_ai=clean_ai) for t in run_texts]
    if clean_ai and len(raw_runs) > 1:
        chars = []
        r_map = []
        l_map = []
        keep = [[True] * len(s) for s in raw_runs]
        for r_i, s in enumerate(raw_runs):
            for c_i, ch in enumerate(s):
                chars.append(ch)
                r_map.append(r_i)
                l_map.append(c_i)
        full = "".join(chars)
        for m in _AI_CITATIONS_RE.finditer(full):
            for k in range(m.start(), m.end()):
                keep[r_map[k]][l_map[k]] = False
        if "](http" in full.lower():
            for m in _AI_MD_LINK_RE.finditer(full):
                keep[r_map[m.start()]][l_map[m.start()]] = False
                close_b = m.start() + 1 + len(m.group(1))
                for k in range(close_b, m.end()):
                    keep[r_map[k]][l_map[k]] = False
        raw_runs = [
            "".join(ch for ch, kp in zip(s, klist) if kp)
            for s, klist in zip(raw_runs, keep)
        ]

    # Pass 2: Build clean joined paragraph + char->run owner map
    joined = []
    owners = []
    prev_sp = False
    for r_i, s in enumerate(raw_runs):
        s2 = s.replace("\u200B", "").replace("\u2005", " ")
        for ch in s2:
            if ch == " ":
                if prev_sp:
                    continue
                if joined and joined[-1] in "([{«\u201C\u2018":
                    continue
                prev_sp = True
            else:
                if prev_sp and ch in "។៕៖ៗ៚,.;:?!)]»" and joined and joined[-1] == " ":
                    joined.pop()
                    owners.pop()
                prev_sp = False
            joined.append(ch)
            owners.append(r_i)

    st = 0
    while st < len(joined) and joined[st] == " ":
        st += 1
    en = len(joined)
    while en > st and joined[en - 1] == " ":
        en -= 1
    if en <= st:
        return ["" for _ in run_texts]

    clean_str = "".join(joined[st:en])
    seg_str = _segment_khmer_fast(clean_str) if _KHMER_RANGE_RE.search(clean_str) else clean_str
    out_bufs = [[] for _ in run_texts]
    c_pos = 0
    max_idx = len(clean_str) - 1
    for ch in seg_str:
        owner = owners[st + min(c_pos, max_idx)]
        out_bufs[owner].append(ch)
        if ch != "\u200B":
            c_pos += 1
    return ["".join(b) for b in out_bufs]


_ATTR_NO_PROOF_STRIP_RE = re.compile(r'\s+(?:noProof|err|dirty|smtClean|lang|altLang)="[^"]*"')
_ATTR_LANG_RE = re.compile(r'\s+(?:lang|altLang)="[^"]*"')
_ATTR_UL_STRIKE_RE = re.compile(r'\s+(?:u|strike)="[^"]*"')
_ATTR_SPC_RE = re.compile(r'\s+spc="[^"]*"')
_ATTR_BOLD_RE = re.compile(r'\s+b="[^"]*"')
_TYPEFACE_RE = re.compile(r'typeface="([^"]*)"')
_RPR_OPEN_RE = re.compile(r"<(a:(?:rPr|endParaRPr|defRPr))\b([^>]*?)(/?)>")
_RUN_BLOCK_RE = re.compile(r"<a:r\b[^>]*>.*?</a:r>", re.DOTALL)
_FLD_BLOCK_RE = re.compile(r"<a:fld\b[^>]*>.*?</a:fld>", re.DOTALL)
_PARA_BLOCK_RE = re.compile(r"<a:p\b[^>]*>.*?</a:p>", re.DOTALL)
_TEXT_TAG_RE = re.compile(r"(<a:t\b[^>]*>)(.*?)(</a:t>)", re.DOTALL)
_HIGHLIGHT_TAG_RE = re.compile(r"<a:highlight\b[^>]*/>|<a:highlight\b[^>]*>.*?</a:highlight>", re.DOTALL)
_LST_LVL_RE = re.compile(r"<(a:(?:defPPr|lvl[1-9]pPr))\b([^>]*?)(?:/>|>(.*?)</\1>)", re.DOTALL)
_PPR_BLOCK_RE = re.compile(r"<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>", re.DOTALL)
_PPR_OPEN_RE = re.compile(r"<a:pPr\b([^>]*?)(/?)>")
_RPR_BLOCK_RE = re.compile(r"<a:rPr\b[^>]*/>|<a:rPr\b[^>]*>.*?</a:rPr>", re.DOTALL)
_RPR_SINGLE_OPEN_RE = re.compile(r"<(a:rPr)\b([^>]*?)(/?)>")
_ENDPARA_OPEN_RE = re.compile(r"<(a:endParaRPr)\b([^>]*?)(/?)>")
_DEFRPR_OPEN_RE = re.compile(r"<(a:defRPr)\b([^>]*?)(/?)>")
_ALGN_ATTR_RE = re.compile(r'\balgn="([^"]+)"')
_ALGN_MARR_STRIP_RE = re.compile(r'\s+(?:algn|marR)="[^"]*"')
_MARR_STRIP_RE = re.compile(r'\s+marR="[^"]*"')
_LN_BEF_AFT_RE = re.compile(r"<a:(?:lnSpc|spcBef|spcAft)\b[^>]*/>|<a:(?:lnSpc|spcBef|spcAft)\b[^>]*>.*?</a:(?:lnSpc|spcBef|spcAft)>", re.DOTALL)
_LNSPC_BLOCK_RE = re.compile(r"<a:lnSpc\b[^>]*/>|<a:lnSpc\b[^>]*>.*?</a:lnSpc>", re.DOTALL)
_SP_BLOCK_RE = re.compile(r"<p:sp\b[^>]*>.*?</p:sp>", re.DOTALL)
_GRPSP_BLOCK_RE = re.compile(r"<p:grpSp\b[^>]*>.*?</p:grpSp>", re.DOTALL)
_TBL_BLOCK_RE = re.compile(r"<a:tbl\b[^>]*>.*?</a:tbl>", re.DOTALL)
_TR_BLOCK_RE = re.compile(r"<a:tr\b[^>]*>.*?</a:tr>", re.DOTALL)
_GF_BLOCK_RE = re.compile(r"<p:graphicFrame\b[^>]*>.*?</p:graphicFrame>", re.DOTALL)
_CNVPR_NAME_RE = re.compile(r'<p:cNvPr\b[^>]*\bname="([^"]*)"')
_GRPCNVPR_NAME_RE = re.compile(r'<p:nvGrpSpPr>.*?<p:cNvPr\b[^>]*\bname="([^"]*)"', re.DOTALL)
_PH_TITLE_RE = re.compile(r'<p:ph\b[^>]*\btype="(?:title|ctrTitle|subTitle)"')
_PARA_OPEN_RE = re.compile(r"(<a:p\b[^>]*>)")
_RUN_OPEN_RE = re.compile(r"(<a:r\b[^>]*>)")
_REL_TARGET_RE = re.compile(r'Target="([^"]+)"')


def _patch_rpr_tag_attrs(tag_name, attrs, self_close, force_noproof=True, set_kh_lang=False, strip_ul=False, strip_spc=False, force_unbold=False):
    a = attrs or ""
    if force_noproof:
        # V1.2.1 Universal Mac PPT Red-Underline Elimination:
        # ALWAYS strip lang/altLang/noProof/err/dirty/smtClean and force lang="km-KH" altLang="km-KH" noProof="1" err="0" dirty="0" smtClean="0"
        # so macOS PowerPoint NEVER triggers English dictionary red squiggly lines on Khmer text!
        a = _ATTR_NO_PROOF_STRIP_RE.sub("", a)
        a = ' lang="km-KH" altLang="km-KH" noProof="1" err="0" dirty="0" smtClean="0"' + a
    if strip_ul:
        a = _ATTR_UL_STRIKE_RE.sub("", a)
    if strip_spc:
        # Explicitly set spc="0" (Normal 0 pt) so PowerPoint for Mac overrides any SlideLayout/Master Expanded spacing!
        a = _ATTR_SPC_RE.sub("", a) + ' spc="0"'
    if force_unbold:
        a = _ATTR_BOLD_RE.sub("", a) + ' b="0"'
    return f"<{tag_name}{a}{self_close}>"


def _set_rpr_typeface(rpr_xml, font_name, strip_highlight=False):
    """Set <a:latin>, <a:ea>, <a:cs> typeface inside an <a:rPr> in STRICT ECMA-376 DrawingML child order
    while 100% preserving fills/colors/effects/size!"""
    if rpr_xml.endswith("/>"):
        head = rpr_xml[:-2] + ">"
        return (
            f'{head}<a:latin typeface="{font_name}"/>'
            f'<a:ea typeface="{font_name}"/>'
            f'<a:cs typeface="{font_name}"/></a:rPr>'
        )
    out = rpr_xml
    if strip_highlight:
        out = _HIGHLIGHT_TAG_RE.sub("", out)
    # Remove any existing a:latin / a:ea / a:cs (self-closing or paired) so we re-insert in EXACT ECMA-376 order: latin -> ea -> cs!
    for ftag in ("a:latin", "a:ea", "a:cs"):
        out = re.sub(rf"<{ftag}\b[^>]*/>|<{ftag}\b[^>]*>.*?</{ftag}>", "", out, flags=re.DOTALL)
    ins = (
        f'<a:latin typeface="{font_name}"/>'
        f'<a:ea typeface="{font_name}"/>'
        f'<a:cs typeface="{font_name}"/>'
    )
    m_pos = re.search(r"<a:(?:sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b|</a:rPr>", out)
    if m_pos:
        out = out[:m_pos.start()] + ins + out[m_pos.start():]
    else:
        out = out.replace("</a:rPr>", ins + "</a:rPr>", 1)
    return out


def _inject_noproof_only_xml(xml_str):
    """V1.2.1 Universal PPT Mac No-Proofing Sweeper:
    Inject permanent lang='km-KH' altLang='km-KH' noProof='1' err='0' dirty='0' smtClean='0' on EVERY rPr/endParaRPr/defRPr,
    add missing <a:rPr> to bare <a:r> runs, add missing <a:endParaRPr> to <a:p>, AND inject <a:defRPr> into any empty
    lvl1pPr..lvl9pPr/defPPr in SlideLayouts, SlideMasters, Notes, SmartArt, Charts & Presentation defaults!"""
    def _rep_tag(m):
        return _patch_rpr_tag_attrs(m.group(1), m.group(2), m.group(3), force_noproof=True, set_kh_lang=True, strip_ul=False)
    out = _RPR_OPEN_RE.sub(_rep_tag, xml_str)

    # Inject <a:rPr .../> into any <a:r> that has NO <a:rPr> child!
    def _ensure_run_rpr(m):
        r_xml = m.group(0)
        if "<a:rPr" in r_xml:
            return r_xml
        return _RUN_OPEN_RE.sub(r'\1<a:rPr lang="km-KH" altLang="km-KH" noProof="1" err="0" dirty="0" smtClean="0"/>', r_xml, count=1)
    out = _RUN_BLOCK_RE.sub(_ensure_run_rpr, out)

    def _ensure_lvl_defrpr(m):
        tag = m.group(1)
        attrs = m.group(2) or ""
        inner = m.group(3)
        if inner is None:
            return f'<{tag}{attrs}><a:defRPr lang="km-KH" altLang="km-KH" noProof="1" err="0" dirty="0" smtClean="0"/></{tag}>'
        if "<a:defRPr" in inner:
            return m.group(0)
        ins = '<a:defRPr lang="km-KH" altLang="km-KH" noProof="1" err="0" dirty="0" smtClean="0"/>'
        ext_m = re.search(r"<a:extLst\b", inner)
        if ext_m:
            inner = inner[:ext_m.start()] + ins + inner[ext_m.start():]
        else:
            inner = inner + ins
        return f"<{tag}{attrs}>{inner}</{tag}>"

    out = _LST_LVL_RE.sub(_ensure_lvl_defrpr, out)
    return out


def _dedup_spaces_in_block(block_xml):
    """V1.2.1 Surgical Double-Space Remover for PPT Mac:
    Collapses any 2+ consecutive spaces (normal, NBSP, Unicode spaces) across single & adjacent <a:t> runs
    WITHOUT changing alignment, font, color, size, or layout — plus eliminates 100% of red spellcheck underlines!"""
    _SPACE_LIKE = frozenset(" \u00A0\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u202F\u205F\u3000")

    def _proc_p_dedup(pm):
        p_xml = pm.group(0)
        run_matches = list(_RUN_BLOCK_RE.finditer(p_xml))
        if not run_matches:
            return p_xml
        prev_sp = False
        parts = []
        last = 0
        for rm in run_matches:
            parts.append(p_xml[last:rm.start()])
            r_xml = rm.group(0)
            tm = _TEXT_TAG_RE.search(r_xml)
            if tm:
                orig_t = xml_unescape(tm.group(2))
                out_chars = []
                for ch in orig_t:
                    if ch in _SPACE_LIKE:
                        if prev_sp:
                            continue
                        out_chars.append(" ")
                        prev_sp = True
                    else:
                        out_chars.append(ch)
                        prev_sp = False
                new_t = "".join(out_chars)
                if new_t != orig_t:
                    r_xml = r_xml[:tm.start(2)] + xml_escape(new_t) + r_xml[tm.end(2):]
            else:
                prev_sp = False
            parts.append(r_xml)
            last = rm.end()
        parts.append(p_xml[last:])
        return "".join(parts)

    out = _PARA_BLOCK_RE.sub(_proc_p_dedup, block_xml)
    return _inject_noproof_only_xml(out)


def _normalize_ppr_for_thai_dist(ppr_xml, set_algn_thai=True, line_pct=150000):
    """Apply standard Normal-spacing Justify (algn='just' — NEVER thaiDist which expands letter spacing on Mac!)
    + marR='0' + 1.5 line spacing (150000) + Before 0pt + After 0pt in STRICT ECMA-376 <a:pPr> child order!"""
    open_pm = _PPR_OPEN_RE.match(ppr_xml)
    if not open_pm:
        return ppr_xml
    attrs_p = open_pm.group(1) or ""
    if set_algn_thai:
        attrs_p = _ALGN_MARR_STRIP_RE.sub("", attrs_p) + ' algn="just" marR="0"'
    else:
        attrs_p = _MARR_STRIP_RE.sub("", attrs_p) + ' marR="0"'
    inner = "" if open_pm.group(2) == "/" else ppr_xml[open_pm.end():-len("</a:pPr>")]
    # Strip old lnSpc/spcBef/spcAft and re-insert at the very front of <a:pPr> (exact ECMA-376 CT_TextParagraphProperties order!)
    inner = _LN_BEF_AFT_RE.sub("", inner)
    spc_prefix = f'<a:lnSpc><a:spcPct val="{int(line_pct)}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>'
    return f"<a:pPr{attrs_p}>{spc_prefix}{inner}</a:pPr>"


def _clean_paragraphs_in_block(block_xml, clean_ai=True, preserve_center_title=False, explicit_target=False):
    """Clean & Smart-Justify (standard algn='just' + Normal spc='0' + 1.5 line spacing + ICU Khmer ZWSP + permanent noProof='1' err='0' dirty='0')
    every <a:p> inside a shape/table/diagram XML block while 100% preserving geometry, fills, colors & sizes!"""
    # 1. Patch every <a:defRPr> and <a:lvl*pPr> inside this block (and reset any expanded spc on defRPr to spc="0")
    block_xml = _inject_noproof_only_xml(block_xml)
    block_xml = _DEFRPR_OPEN_RE.sub(
        lambda m: _patch_rpr_tag_attrs(m.group(1), m.group(2), m.group(3), force_noproof=True, set_kh_lang=False, strip_spc=True),
        block_xml,
    )

    # 2. Patch <a:fld> (slide numbers / date fields) so fields never get red underlines
    def _proc_fld(fm):
        f_xml = fm.group(0)
        return _RPR_OPEN_RE.sub(
            lambda m: _patch_rpr_tag_attrs(m.group(1), m.group(2), m.group(3), force_noproof=True, set_kh_lang=False),
            f_xml,
        )
    block_xml = _FLD_BLOCK_RE.sub(_proc_fld, block_xml)

    # 3. Process every <a:p> paragraph cleanly at paragraph level (cross-run aware!)
    _ppt_micro_re = re.compile(r'<a:r\b[^>]*><a:rPr\b[^>]*\bsz="100"[^>]*/>(?:\s*)<a:t(?:\s+xml:space="preserve")?> </a:t></a:r>', re.DOTALL)
    _ppt_micro_run = '<a:r><a:rPr lang="km-KH" sz="100" spc="0" noProof="1" err="0" dirty="0"/><a:t xml:space="preserve"> </a:t></a:r>'

    def _proc_para(pm):
        p_xml = pm.group(0)
        # Strip any previously injected 1pt micro-space runs for 100% idempotency!
        if 'sz="100"' in p_xml:
            p_xml = _ppt_micro_re.sub("", p_xml)
        p_has_kh = bool(_KHMER_RANGE_RE.search(p_xml))

        # Collect all <a:r> matches in this paragraph for exact cross-run text mapping
        run_matches = list(_RUN_BLOCK_RE.finditer(p_xml))
        orig_texts = []
        t_matches = []
        for rm in run_matches:
            tm = _TEXT_TAG_RE.search(rm.group(0))
            t_matches.append(tm)
            orig_texts.append(xml_unescape(tm.group(2)) if tm else "")

        mapped_texts = _segment_runs_exact_py(orig_texts, clean_ai=clean_ai) if run_matches else []
        if clean_ai and mapped_texts:
            # Strip leading markdown heading hashes / blockquotes on first non-empty run
            for idx_m in range(len(mapped_texts)):
                if mapped_texts[idx_m].strip():
                    mapped_texts[idx_m] = re.sub(r"^(?:#{1,6}\s+|>\s+)", "", mapped_texts[idx_m])
                    break

        # Determine upfront whether this paragraph will be justified (algn="just") so we can emit
        # 1pt invisible breakable micro-spaces at Khmer word boundaries for razor-sharp Left & Right alignment!
        pre_plain = "".join(mapped_texts).replace("\u200B", "").strip()
        will_justify = False
        if len(pre_plain) > 0:
            force_just_pre = bool(explicit_target and not clean_ai)
            wants_just_pre = force_just_pre or (len(pre_plain) >= 10)
            ppr_pre = _PPR_BLOCK_RE.search(p_xml)
            if ppr_pre:
                al_pre = _ALGN_ATTR_RE.search(ppr_pre.group(0))
                cur_al_pre = (al_pre.group(1).lower() if al_pre else "")
                keep_al_pre = (not wants_just_pre) or (
                    False if force_just_pre else ((cur_al_pre in ("ctr", "r")) or (preserve_center_title and cur_al_pre == ""))
                )
                will_justify = not keep_al_pre
            else:
                will_justify = wants_just_pre and (force_just_pre or not preserve_center_title)

        # Rebuild paragraph with cleaned/segmented runs + strict ECMA-376 <a:rPr> (forcing Normal spc="0"!)
        rebuilt_parts = []
        last_pos = 0
        for r_idx, rm in enumerate(run_matches):
            rebuilt_parts.append(p_xml[last_pos:rm.start()])
            r_xml = rm.group(0)
            tm = t_matches[r_idx]
            new_raw = mapped_texts[r_idx] if r_idx < len(mapped_texts) else orig_texts[r_idx]
            run_has_kh = bool(_KHMER_RANGE_RE.search(new_raw or orig_texts[r_idx]))
            if tm and new_raw != orig_texts[r_idx]:
                r_xml = r_xml[:tm.start(2)] + xml_escape(new_raw) + r_xml[tm.end(2):]

            rpr_m = _RPR_BLOCK_RE.search(r_xml)
            if rpr_m:
                rpr_old = rpr_m.group(0)
                has_hlink = "<a:hlinkClick" in rpr_old
                tf_names = _TYPEFACE_RE.findall(rpr_old)
                is_muol = any(_MUOL_FONT_RE.search(fn) for fn in tf_names)
                is_ai_web_font = any(_AI_WEB_FONT_RE.match(fn.strip()) for fn in tf_names)
                open_m = _RPR_SINGLE_OPEN_RE.match(rpr_old)
                rpr_new = (
                    _patch_rpr_tag_attrs(
                        open_m.group(1),
                        open_m.group(2),
                        open_m.group(3),
                        force_noproof=True,
                        set_kh_lang=run_has_kh,
                        strip_ul=(clean_ai and not has_hlink),
                        strip_spc=True,
                        force_unbold=is_muol,
                    )
                    + rpr_old[open_m.end():]
                )
                if clean_ai and (run_has_kh or is_ai_web_font):
                    target_font = "Khmer OS Muol Light" if is_muol else "Khmer OS Siemreap"
                    rpr_new = _set_rpr_typeface(rpr_new, target_font, strip_highlight=True)
                elif clean_ai:
                    rpr_new = _HIGHLIGHT_TAG_RE.sub("", rpr_new)
                r_xml = r_xml[:rpr_m.start()] + rpr_new + r_xml[rpr_m.end():]
            else:
                if clean_ai and run_has_kh:
                    rpr_new = (
                        '<a:rPr lang="km-KH" noProof="1" err="0" dirty="0" spc="0">'
                        '<a:latin typeface="Khmer OS Siemreap"/>'
                        '<a:ea typeface="Khmer OS Siemreap"/>'
                        '<a:cs typeface="Khmer OS Siemreap"/>'
                        '</a:rPr>'
                    )
                else:
                    rpr_new = '<a:rPr lang="km-KH" noProof="1" err="0" dirty="0" spc="0"/>'
                r_xml = _RUN_OPEN_RE.sub(r"\1" + rpr_new, r_xml, count=1)

            # For justified Khmer paragraphs on Mac PowerPoint: split \u200B boundaries into 1pt invisible
            # stretchable micro-space runs so algn="just" pulls both margins straight with 0 giant gaps!
            if will_justify and "\u200B" in new_raw and tm:
                parts_kh = new_raw.split("\u200B")
                if len(parts_kh) > 1:
                    split_runs = []
                    for p_i, pt in enumerate(parts_kh):
                        if pt:
                            split_runs.append(f'<a:r>{rpr_new}<a:t>{xml_escape(pt)}</a:t></a:r>')
                        if p_i < len(parts_kh) - 1:
                            nxt_pt = parts_kh[p_i + 1]
                            if (pt and pt.endswith(" ")) or (nxt_pt and nxt_pt.startswith(" ")):
                                continue
                            split_runs.append(_ppt_micro_run)
                    r_xml = "".join(split_runs)

            rebuilt_parts.append(r_xml)
            last_pos = rm.end()
        rebuilt_parts.append(p_xml[last_pos:])
        p_xml = "".join(rebuilt_parts)

        # Patch or inject <a:endParaRPr lang="km-KH" noProof="1" err="0" dirty="0" spc="0"/> so editing/typing later NEVER shows red lines or expanded spacing!
        if "<a:endParaRPr" in p_xml:
            p_xml = _ENDPARA_OPEN_RE.sub(
                lambda m: _patch_rpr_tag_attrs(
                    m.group(1), m.group(2), m.group(3),
                    force_noproof=True, set_kh_lang=p_has_kh, strip_ul=clean_ai, strip_spc=True
                ),
                p_xml,
            )
        else:
            p_xml = p_xml.replace("</a:p>", '<a:endParaRPr lang="km-KH" noProof="1" err="0" dirty="0" spc="0"/></a:p>', 1)

        # PowerPoint Standard: Standard Normal-spacing Justify (algn="just" — NEVER Expanded!) + 1.5 line spacing (150000) + 0pt Before/After!
        # EVERY non-empty paragraph gets 1.5 line spacing so Khmer subscripts/superscripts NEVER overlap (even short bullets & titles!),
        # while preserving centered/right titles & short labels when not explicitly targeted!
        plain_txt = "".join(xml_unescape(m.group(2)) for m in _TEXT_TAG_RE.finditer(p_xml)).replace("\u200B", "").strip()
        if len(plain_txt) > 0:
            force_just = bool(explicit_target and not clean_ai)
            wants_just = force_just or (len(plain_txt) >= 10)
            ppr_m = _PPR_BLOCK_RE.search(p_xml)
            if ppr_m:
                ppr_old = ppr_m.group(0)
                al_m = _ALGN_ATTR_RE.search(ppr_old)
                cur_al = (al_m.group(1).lower() if al_m else "")
                keep_al = (not wants_just) or (
                    False if force_just else ((cur_al in ("ctr", "r")) or (preserve_center_title and cur_al == ""))
                )
                ppr_new = _normalize_ppr_for_thai_dist(ppr_old, set_algn_thai=(not keep_al), line_pct=150000)
                p_xml = p_xml[:ppr_m.start()] + ppr_new + p_xml[ppr_m.end():]
            else:
                set_al = wants_just and (force_just or not preserve_center_title)
                al_attr = ' algn="just" marR="0"' if set_al else ' marR="0"'
                p_xml = _PARA_OPEN_RE.sub(
                    r'\1<a:pPr' + al_attr + '><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>',
                    p_xml,
                    count=1,
                )

        return p_xml

    return _PARA_BLOCK_RE.sub(_proc_para, block_xml)


def _set_linespc_in_block(block_xml, line_mult):
    """Apply real OOXML paragraph line spacing (<a:lnSpc><a:spcPct val='...'/></a:lnSpc>) in strict ECMA-376 <a:pPr> order
    across Shapes, TextBoxes, Groups, Tables & SmartArt, while preserving existing alignment & injecting noProof='1'!"""
    pct = max(50000, min(500000, int(round(float(line_mult) * 100000))))
    ln_tag = f'<a:lnSpc><a:spcPct val="{pct}"/></a:lnSpc>'

    def _proc_p_ln(pm):
        p_xml = pm.group(0)
        if not _TEXT_TAG_RE.search(p_xml):
            return p_xml
        ppr_m = re.search(r"<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>", p_xml, re.DOTALL)
        if ppr_m:
            ppr_old = ppr_m.group(0)
            open_pm = re.match(r"<a:pPr\b([^>]*?)(/?)>", ppr_old)
            if open_pm:
                attrs_p = open_pm.group(1) or ""
                inner = "" if open_pm.group(2) == "/" else ppr_old[open_pm.end():-len("</a:pPr>")]
                inner = re.sub(r"<a:lnSpc\b[^>]*/>|<a:lnSpc\b[^>]*>.*?</a:lnSpc>", "", inner, flags=re.DOTALL)
                ppr_new = f"<a:pPr{attrs_p}>{ln_tag}{inner}</a:pPr>"
                p_xml = p_xml[:ppr_m.start()] + ppr_new + p_xml[ppr_m.end():]
        else:
            p_xml = re.sub(r"(<a:p\b[^>]*>)", r"\1<a:pPr>" + ln_tag + "</a:pPr>", p_xml, count=1)
        return p_xml

    out = _PARA_BLOCK_RE.sub(_proc_p_ln, block_xml)
    return _inject_noproof_only_xml(out)


def _set_charspc_in_block(block_xml, delta_pt=0.0, reset=False, is_abs=False):
    """Apply real OOXML character spacing (<a:rPr spc='...'/> in hundredths of a point, 1pt=100)
    matching Windows PowerPoint Font2.Spacing across Shapes, TextBoxes, Groups, Tables & SmartArt!"""
    delta_units = int(round(float(delta_pt) * 100))

    def _proc_run(rm):
        r_xml = rm.group(0)
        if not _TEXT_TAG_RE.search(r_xml):
            return r_xml
        rpr_m = re.search(r"<a:rPr\b([^>]*?)(/?)>", r_xml)
        if rpr_m:
            attrs = rpr_m.group(1) or ""
            slash = rpr_m.group(2) or ""
            if reset:
                attrs_new = re.sub(r'\s*\bspc="[^"]*"', "", attrs) + ' spc="0"'
            else:
                cur_m = re.search(r'\bspc="(-?\d+)"', attrs)
                cur_val = int(cur_m.group(1)) if cur_m else 0
                nxt_val = max(-1000, min(4000, delta_units if is_abs else (cur_val + delta_units)))
                if cur_m:
                    attrs_new = re.sub(r'\bspc="-?\d+"', f'spc="{nxt_val}"', attrs, count=1)
                else:
                    attrs_new = f'{attrs} spc="{nxt_val}"'
            return r_xml[:rpr_m.start()] + f"<a:rPr{attrs_new}{slash}>" + r_xml[rpr_m.end():]
        elif not reset and delta_units != 0:
            nxt_val = max(-1000, min(4000, delta_units))
            return re.sub(r"(<a:r\b[^>]*>)", rf'\1<a:rPr spc="{nxt_val}" noProof="1" err="0" dirty="0"/>', r_xml, count=1)
        return r_xml

    out = re.sub(r"<a:r\b[^>]*>.*?</a:r>", _proc_run, block_xml, flags=re.DOTALL)
    return _inject_noproof_only_xml(out)


def _set_paraspc_in_block(block_xml, before_delta=0.0, after_delta=0.0, reset=False):
    """Apply real OOXML paragraph Before/After spacing (<a:spcBef>/<a:spcAft><a:spcPts val='...'/>) in strict ECMA-376 <a:pPr> order!"""
    bef_du = int(round(float(before_delta) * 100))
    aft_du = int(round(float(after_delta) * 100))

    def _read_pts(tag_xml):
        if not tag_xml:
            return 0
        m = re.search(r'<a:spcPts\b[^>]*\bval="(-?\d+)"', tag_xml)
        return int(m.group(1)) if m else 0

    def _proc_p_sp(pm):
        p_xml = pm.group(0)
        if not _TEXT_TAG_RE.search(p_xml):
            return p_xml
        ppr_m = re.search(r"<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>", p_xml, re.DOTALL)
        if ppr_m:
            ppr_old = ppr_m.group(0)
            open_pm = re.match(r"<a:pPr\b([^>]*?)(/?)>", ppr_old)
            if not open_pm:
                return p_xml
            attrs_p = open_pm.group(1) or ""
            inner = "" if open_pm.group(2) == "/" else ppr_old[open_pm.end():-len("</a:pPr>")]
            ln_m = re.search(r"<a:lnSpc\b[^>]*/>|<a:lnSpc\b[^>]*>.*?</a:lnSpc>", inner, flags=re.DOTALL)
            bef_m = re.search(r"<a:spcBef\b[^>]*/>|<a:spcBef\b[^>]*>.*?</a:spcBef>", inner, flags=re.DOTALL)
            aft_m = re.search(r"<a:spcAft\b[^>]*/>|<a:spcAft\b[^>]*>.*?</a:spcAft>", inner, flags=re.DOTALL)
            ln_part = ln_m.group(0) if ln_m else ""
            bef_part = bef_m.group(0) if bef_m else ""
            aft_part = aft_m.group(0) if aft_m else ""
            rest = re.sub(r"<a:(?:lnSpc|spcBef|spcAft)\b[^>]*/>|<a:(?:lnSpc|spcBef|spcAft)\b[^>]*>.*?</a:(?:lnSpc|spcBef|spcAft)>", "", inner, flags=re.DOTALL)
            if reset:
                bef_part = '<a:spcBef><a:spcPts val="0"/></a:spcBef>'
                aft_part = '<a:spcAft><a:spcPts val="0"/></a:spcAft>'
            else:
                if bef_du != 0:
                    nb = max(0, min(12000, _read_pts(bef_part) + bef_du))
                    bef_part = f'<a:spcBef><a:spcPts val="{nb}"/></a:spcBef>'
                if aft_du != 0:
                    na = max(0, min(12000, _read_pts(aft_part) + aft_du))
                    aft_part = f'<a:spcAft><a:spcPts val="{na}"/></a:spcAft>'
            ppr_new = f"<a:pPr{attrs_p}>{ln_part}{bef_part}{aft_part}{rest}</a:pPr>"
            return p_xml[:ppr_m.start()] + ppr_new + p_xml[ppr_m.end():]
        else:
            if reset:
                new_ppr = '<a:pPr><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>'
            else:
                parts = []
                if bef_du != 0:
                    parts.append(f'<a:spcBef><a:spcPts val="{max(0, min(12000, bef_du))}"/></a:spcBef>')
                if aft_du != 0:
                    parts.append(f'<a:spcAft><a:spcPts val="{max(0, min(12000, aft_du))}"/></a:spcAft>')
                if not parts:
                    return p_xml
                new_ppr = "<a:pPr>" + "".join(parts) + "</a:pPr>"
            return re.sub(r"(<a:p\b[^>]*>)", r"\1" + new_ppr, p_xml, count=1)

    out = _PARA_BLOCK_RE.sub(_proc_p_sp, block_xml)
    return _inject_noproof_only_xml(out)


def _apply_block_op_to_slide(xml_str, block_fn, target_shape_names=None):
    """Apply a block-level OOXML transform (line spacing, char spacing, paragraph spacing) to all or targeted shapes, groups & tables."""
    xml_str = _inject_noproof_only_xml(xml_str)
    wanted_names = {n.strip().lower() for n in (target_shape_names or []) if n and n.strip()}
    matched_any = [False]

    def _run_pass(active_wanted):
        def _proc_grp_op(gm):
            g_xml = gm.group(0)
            if active_wanted:
                nm_m = re.search(r'<p:nvGrpSpPr>.*?<p:cNvPr\b[^>]*\bname="([^"]*)"', g_xml, flags=re.DOTALL)
                g_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if g_name in active_wanted:
                    matched_any[0] = True
                    return re.sub(r"<p:sp\b[^>]*>.*?</p:sp>", lambda m: block_fn(m.group(0)), g_xml, flags=re.DOTALL)
            return g_xml

        out_p = re.sub(r"<p:grpSp\b[^>]*>.*?</p:grpSp>", _proc_grp_op, xml_str, flags=re.DOTALL) if active_wanted else xml_str

        def _proc_sp_op(sm):
            sp_xml = sm.group(0)
            if active_wanted:
                nm_m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', sp_xml)
                sp_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if sp_name not in active_wanted:
                    return _inject_noproof_only_xml(sp_xml)
                matched_any[0] = True
            return block_fn(sp_xml)

        out_p = re.sub(r"<p:sp\b[^>]*>.*?</p:sp>", _proc_sp_op, out_p, flags=re.DOTALL)
        if not active_wanted:
            out_p = re.sub(r"<a:tbl\b[^>]*>.*?</a:tbl>", lambda m: block_fn(m.group(0)), out_p, flags=re.DOTALL)
        else:
            def _proc_gf_op(gm):
                gf_xml = gm.group(0)
                nm_m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', gf_xml)
                gf_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if gf_name in active_wanted:
                    matched_any[0] = True
                    return re.sub(r"<a:tbl\b[^>]*>.*?</a:tbl>", lambda m: block_fn(m.group(0)), gf_xml, flags=re.DOTALL)
                return _inject_noproof_only_xml(gf_xml)
            out_p = re.sub(r"<p:graphicFrame\b[^>]*>.*?</p:graphicFrame>", _proc_gf_op, out_p, flags=re.DOTALL)
        return out_p

    out = _run_pass(wanted_names)
    # If targeted shape name(s) didn't match any shape/group/table on the slide, apply to whole slide instead of silently doing nothing!
    if wanted_names and not matched_any[0]:
        out = _run_pass(set())
    return _inject_noproof_only_xml(out)


def _clean_slide_xml_full(xml_str, clean_ai=True, target_shape_names=None, line_spacing_mult=None, char_spc_op=None, para_spc_op=None, dedup_spaces=False):
    """Full OOXML cleaner for a single slide XML: 100% permanent noProof='1' err='0' dirty='0' lang='km-KH' + AI cleanup
    + Smart Justify + Apple ICU Khmer ZWSP + real Line/Char/Paragraph Spacing + Remove Double Spaces, 100% shape/color/title-safe!"""
    if dedup_spaces:
        return _apply_block_op_to_slide(xml_str, _dedup_spaces_in_block, target_shape_names)
    if line_spacing_mult is not None:
        return _apply_block_op_to_slide(xml_str, lambda b: _set_linespc_in_block(b, line_spacing_mult), target_shape_names)
    if char_spc_op is not None:
        return _apply_block_op_to_slide(xml_str, lambda b: _set_charspc_in_block(b, delta_pt=char_spc_op[0], reset=char_spc_op[1], is_abs=(len(char_spc_op) > 2 and char_spc_op[2])), target_shape_names)
    if para_spc_op is not None:
        return _apply_block_op_to_slide(xml_str, lambda b: _set_paraspc_in_block(b, before_delta=para_spc_op[0], after_delta=para_spc_op[1], reset=para_spc_op[2]), target_shape_names)

    # Always ensure slide-level <a:defRPr> and <a:lvl*pPr> have noProof="1" err="0" dirty="0"
    xml_str = _inject_noproof_only_xml(xml_str)
    wanted_names = {n.strip().lower() for n in (target_shape_names or []) if n and n.strip()}

    # Process each <p:sp> shape, <p:grpSp> group, and <a:tbl> table individually; if wanted_names matched 0 shapes, fall back to full slide!
    matched_any = [False]

    def _run_clean_pass(active_wanted):
        def _proc_grp(gm):
            g_xml = gm.group(0)
            if active_wanted:
                nm_m = re.search(r'<p:nvGrpSpPr>.*?<p:cNvPr\b[^>]*\bname="([^"]*)"', g_xml, flags=re.DOTALL)
                g_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if g_name in active_wanted:
                    matched_any[0] = True
                    return re.sub(
                        r"<p:sp\b[^>]*>.*?</p:sp>",
                        lambda m: _clean_paragraphs_in_block(m.group(0), clean_ai=clean_ai, preserve_center_title=False, explicit_target=True),
                        g_xml,
                        flags=re.DOTALL,
                    )
            return g_xml

        out_p = re.sub(r"<p:grpSp\b[^>]*>.*?</p:grpSp>", _proc_grp, xml_str, flags=re.DOTALL) if active_wanted else xml_str

        def _proc_sp(sm):
            sp_xml = sm.group(0)
            is_title_ph = bool(re.search(r'<p:ph\b[^>]*\btype="(?:title|ctrTitle|subTitle)"', sp_xml))
            if active_wanted:
                nm_m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', sp_xml)
                sp_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if sp_name not in active_wanted:
                    return _inject_noproof_only_xml(sp_xml)
                matched_any[0] = True
                return _clean_paragraphs_in_block(sp_xml, clean_ai=clean_ai, preserve_center_title=is_title_ph, explicit_target=True)
            return _clean_paragraphs_in_block(sp_xml, clean_ai=clean_ai, preserve_center_title=is_title_ph, explicit_target=False)

        out_p = re.sub(r"<p:sp\b[^>]*>.*?</p:sp>", _proc_sp, out_p, flags=re.DOTALL)

        # Process Tables (<a:tbl>) inside <p:graphicFrame> (preserving Table Header Row 0 short labels!)
        def _proc_tbl(tm):
            tbl_xml = tm.group(0)
            rows = list(re.finditer(r"<a:tr\b[^>]*>.*?</a:tr>", tbl_xml, flags=re.DOTALL))
            if not rows:
                return _clean_paragraphs_in_block(tbl_xml, clean_ai=clean_ai, preserve_center_title=False, explicit_target=bool(active_wanted))
            is_single_row = (len(rows) == 1)
            parts = []
            last = 0
            for r_idx, rm in enumerate(rows):
                parts.append(tbl_xml[last:rm.start()])
                row_xml = rm.group(0)
                parts.append(_clean_paragraphs_in_block(row_xml, clean_ai=clean_ai, preserve_center_title=(r_idx == 0 and not is_single_row), explicit_target=bool(active_wanted and is_single_row)))
                last = rm.end()
            parts.append(tbl_xml[last:])
            return "".join(parts)

        if not active_wanted:
            out_p = re.sub(r"<a:tbl\b[^>]*>.*?</a:tbl>", _proc_tbl, out_p, flags=re.DOTALL)
        else:
            def _proc_gf(gm):
                gf_xml = gm.group(0)
                nm_m = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', gf_xml)
                gf_name = (xml_unescape(nm_m.group(1)).strip().lower() if nm_m else "")
                if gf_name in active_wanted:
                    matched_any[0] = True
                    return re.sub(r"<a:tbl\b[^>]*>.*?</a:tbl>", _proc_tbl, gf_xml, flags=re.DOTALL)
                return _inject_noproof_only_xml(gf_xml)
            out_p = re.sub(r"<p:graphicFrame\b[^>]*>.*?</p:graphicFrame>", _proc_gf, out_p, flags=re.DOTALL)
        return out_p

    out = _run_clean_pass(wanted_names)
    if wanted_names and not matched_any[0]:
        out = _run_clean_pass(set())

    # Final safety sweep: catch any remaining <a:rPr>/<a:endParaRPr> outside <p:sp>/<a:tbl>
    out = _inject_noproof_only_xml(out)
    return out


def _build_slim_batch_pptx(cleaned_files_map, all_slides_info, keep_slide_entries):
    """Build a strict ECMA-376 valid standalone .pptx containing ONLY `keep_slide_entries`
    so `insertSlidesFromBase64(b64, { targetSlideId, formatting: 'KeepSourceFormatting' })`
    requires ZERO `sourceSlideIds` and ZERO dangling notesSlides / sectionLst references!"""
    keep_paths = {e[1] for e in keep_slide_entries}
    keep_rids = {e[3] for e in keep_slide_entries}
    drop_paths = {e[1] for e in all_slides_info if e[1] not in keep_paths}
    drop_rids = {e[3] for e in all_slides_info if e[3] not in keep_rids}
    drop_sld_nums = {e[2].rstrip("#") for e in all_slides_info if e[1] not in keep_paths}
    drop_rels_paths = {
        posixpath.join(posixpath.dirname(p), "_rels", posixpath.basename(p) + ".rels")
        for p in drop_paths
    }
    # Also drop notesSlides whose rels reference dropped slides so there are ZERO dangling relationships!
    drop_notes_paths = set()
    for drel in list(drop_rels_paths):
        entry = cleaned_files_map.get(drel)
        if entry:
            rtxt_d = entry[0].decode("utf-8", errors="ignore")
            for tm in re.finditer(r'Target="([^"]*notesSlide[^"]*\.xml)"', rtxt_d):
                nt = posixpath.normpath(posixpath.join("ppt/slides", tm.group(1)))
                drop_notes_paths.add(nt)
                drop_notes_paths.add(posixpath.join(posixpath.dirname(nt), "_rels", posixpath.basename(nt) + ".rels"))
    drop_part_names = {"/" + p for p in (drop_paths | drop_notes_paths) if not p.endswith(".rels")}

    # Prune unreferenced ppt/media/* belonging EXCLUSIVELY to dropped slides so 1-slide ops on 50MB decks stay ~80KB (100x faster!)
    referenced_media = None
    if drop_paths:
        referenced_media = set()
        for rname, (rraw, _) in cleaned_files_map.items():
            if not rname.endswith(".rels"):
                continue
            if rname in drop_rels_paths or rname in drop_notes_paths:
                continue
            base_dir = posixpath.dirname(posixpath.dirname(rname))
            rtxt_m = rraw.decode("utf-8", errors="ignore")
            for tm in _REL_TARGET_RE.finditer(rtxt_m):
                tgt = tm.group(1)
                if "media/" in tgt:
                    resolved = posixpath.normpath(tgt.lstrip("/") if tgt.startswith("/") else posixpath.join(base_dir, tgt))
                    referenced_media.add(resolved)
        for fname in cleaned_files_map.keys():
            if fname.startswith("ppt/media/") and fname not in referenced_media:
                drop_part_names.add("/" + fname)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zout:
        for fname, (raw, date_time) in cleaned_files_map.items():
            if fname in drop_paths or fname in drop_rels_paths or fname in drop_notes_paths:
                continue
            if referenced_media is not None and fname.startswith("ppt/media/") and fname not in referenced_media:
                continue
            payload = raw
            if drop_paths:
                if fname == "ppt/presentation.xml":
                    ptxt = raw.decode("utf-8", errors="ignore")
                    # Keep ONLY <p:sldId .../> whose r:id is in keep_rids
                    def _filt_sldid(m):
                        tag = m.group(0)
                        rm = re.search(r'r:id="([^"]+)"', tag)
                        if rm and rm.group(1) in drop_rids:
                            return ""
                        return tag
                    ptxt = re.sub(r"<p:sldId\b[^>]*/>|<p:sldId\b[^>]*>.*?</p:sldId>", _filt_sldid, ptxt, flags=re.DOTALL)
                    # Also strip dropped slide IDs from <p14:sectionLst> so PowerPoint never hits orphaned section refs!
                    if drop_sld_nums and "sectionLst" in ptxt:
                        def _filt_sec_sldid(m):
                            tag = m.group(0)
                            im = re.search(r'\bid="([^"]+)"', tag)
                            if im and im.group(1) in drop_sld_nums:
                                return ""
                            return tag
                        ptxt = re.sub(r"<p14:sldId\b[^>]*/>", _filt_sec_sldid, ptxt)
                    payload = ptxt.encode("utf-8")
                elif fname == "ppt/_rels/presentation.xml.rels":
                    rtxt = raw.decode("utf-8", errors="ignore")
                    def _filt_rel(m):
                        tag = m.group(0)
                        im = re.search(r'Id="([^"]+)"', tag)
                        if im and im.group(1) in drop_rids:
                            return ""
                        return tag
                    rtxt = re.sub(r"<Relationship\b[^>]*/>|<Relationship\b[^>]*>.*?</Relationship>", _filt_rel, rtxt, flags=re.DOTALL)
                    payload = rtxt.encode("utf-8")
                elif fname == "[Content_Types].xml":
                    ctxt = raw.decode("utf-8", errors="ignore")
                    def _filt_ct(m):
                        tag = m.group(0)
                        pm = re.search(r'PartName="([^"]+)"', tag)
                        if pm and pm.group(1) in drop_part_names:
                            return ""
                        return tag
                    ctxt = re.sub(r"<Override\b[^>]*/>", _filt_ct, ctxt)
                    payload = ctxt.encode("utf-8")

            zi = zipfile.ZipInfo(fname, date_time=date_time)
            zi.compress_type = (
                zipfile.ZIP_STORED
                if fname.startswith("ppt/media/") and os.path.splitext(fname)[1].lower() in (".png", ".jpg", ".jpeg", ".mp4", ".m4a", ".mov")
                else zipfile.ZIP_DEFLATED
            )
            zout.writestr(zi, payload)
    return out_buf.getvalue()


def clean_pptx_ooxml_package(pptx_bytes, target_indices=None, clean_ai=True, batch_size=0, target_shape_names=None, line_spacing_mult=None, char_spc_op=None, para_spc_op=None, dedup_spaces=False):
    """Process an entire 1-500 slide .pptx package in memory with pure C-speed zipfile + regex.
    Injects permanent noProof='1' err='0' dirty='0' on slides, layouts, masters, notes, SmartArt (diagrams), charts & presentation defaults!
    Also applies FULL Thai Distributed + Khmer ICU ZWSP + Clean AI on SmartArt diagrams!"""
    src_buf = io.BytesIO(pptx_bytes)
    with zipfile.ZipFile(src_buf, "r") as zin:
        pres_xml = zin.read("ppt/presentation.xml").decode("utf-8", errors="ignore")
        rels_xml = zin.read("ppt/_rels/presentation.xml.rels").decode("utf-8", errors="ignore")

        rid_to_target = {}
        try:
            rels_root = ET.fromstring(rels_xml)
            for rel in rels_root:
                rid = rel.attrib.get("Id")
                tgt = rel.attrib.get("Target", "")
                if rid and tgt:
                    tgt_clean = tgt.lstrip("/")
                    if not tgt_clean.startswith("ppt/"):
                        tgt_clean = "ppt/" + tgt_clean
                    rid_to_target[rid] = posixpath.normpath(tgt_clean)
        except Exception:
            pass

        ordered_slides = []  # [(0-based idx, zip_path, slide_id_str, rid)]
        try:
            pres_root = ET.fromstring(pres_xml)
            r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            for el in pres_root.iter():
                if el.tag.endswith("}sldId"):
                    sid_num = el.attrib.get("id", "")
                    rid = el.attrib.get(r_id_attr, "")
                    spath = rid_to_target.get(rid, "")
                    if sid_num and spath:
                        ordered_slides.append((len(ordered_slides), spath, f"{sid_num}#", rid))
        except Exception:
            pass

        total_slides = len(ordered_slides)
        if target_indices is None:
            selected_entries = list(ordered_slides)
        else:
            idx_set = set(target_indices)
            selected_entries = [s for s in ordered_slides if s[0] in idx_set]
            if not selected_entries:
                selected_entries = list(ordered_slides)

        target_set = {s[1] for s in selected_entries}
        selected_slide_ids = [s[2] for s in selected_entries]
        # Only filter by shape names when targeting a single slide
        active_shape_names = target_shape_names if (target_shape_names and len(selected_entries) == 1) else None

        # Clean EVERY targeted slide + SmartArt diagrams + inject noProof="1" err="0" dirty="0" across layouts, masters, notes & charts!
        cleaned_files_map = {}
        cleaned_count = 0
        for item in zin.infolist():
            raw = zin.read(item.filename)
            fname = item.filename
            if fname in target_set:
                txt = raw.decode("utf-8", errors="ignore")
                raw = _clean_slide_xml_full(txt, clean_ai=clean_ai, target_shape_names=active_shape_names, line_spacing_mult=line_spacing_mult, char_spc_op=char_spc_op, para_spc_op=para_spc_op, dedup_spaces=dedup_spaces).encode("utf-8")
                cleaned_count += 1
            elif fname.startswith("ppt/diagrams/") and fname.endswith(".xml"):
                txt = raw.decode("utf-8", errors="ignore")
                if "drawing" in posixpath.basename(fname) or "data" in posixpath.basename(fname):
                    if dedup_spaces:
                        raw = _dedup_spaces_in_block(txt).encode("utf-8")
                    elif line_spacing_mult is not None:
                        raw = _set_linespc_in_block(txt, line_spacing_mult).encode("utf-8")
                    elif char_spc_op is not None:
                        raw = _set_charspc_in_block(txt, delta_pt=char_spc_op[0], reset=char_spc_op[1], is_abs=(len(char_spc_op) > 2 and char_spc_op[2])).encode("utf-8")
                    elif para_spc_op is not None:
                        raw = _set_paraspc_in_block(txt, before_delta=para_spc_op[0], after_delta=para_spc_op[1], reset=para_spc_op[2]).encode("utf-8")
                    else:
                        raw = _clean_paragraphs_in_block(txt, clean_ai=clean_ai, preserve_center_title=True).encode("utf-8")
                else:
                    raw = _inject_noproof_only_xml(txt).encode("utf-8")
            elif (
                fname == "ppt/presentation.xml"
                or (fname.startswith("ppt/slideLayouts/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/slideMasters/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/notesSlides/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/notesMasters/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/charts/") and fname.endswith(".xml"))
            ):
                txt = raw.decode("utf-8", errors="ignore")
                raw = _inject_noproof_only_xml(txt).encode("utf-8")
            cleaned_files_map[fname] = (raw, item.date_time)

        if batch_size and batch_size > 0:
            # Group selected_entries into contiguous runs, then split each run into slim standalone .pptx batches!
            runs = []
            cur_run = []
            for entry in selected_entries:
                if not cur_run or entry[0] == cur_run[-1][0] + 1:
                    cur_run.append(entry)
                else:
                    runs.append(cur_run)
                    cur_run = [entry]
            if cur_run:
                runs.append(cur_run)

            run_batches = []
            for run in runs:
                start_idx = run[0][0]
                end_idx = run[-1][0]
                chunks = []
                for b in range(0, len(run), batch_size):
                    sub = run[b : b + batch_size]
                    sub_bytes = _build_slim_batch_pptx(cleaned_files_map, ordered_slides, sub)
                    chunks.append((len(sub), sub_bytes))
                run_batches.append((start_idx, end_idx, chunks))
            return run_batches, selected_slide_ids, total_slides, cleaned_count

        full_bytes = _build_slim_batch_pptx(cleaned_files_map, ordered_slides, ordered_slides)
        return full_bytes, selected_slide_ids, total_slides, cleaned_count


def parse_xlsx_bytes_smart(xlsx_bytes):
    """V1.2.1 Zero-Corruption Excel (.xlsx) Parser for Smart Mail Merge:
    Reads xl/sharedStrings.xml, xl/styles.xml (built-in & custom numFmts), xl/workbook.xml (1904 Mac date flag),
    and xl/worksheets/sheet1.xml — preserving exact Dates, Currencies, Leading Zeros & eliminating IEEE float noise!"""
    import datetime as _dt
    BUILTIN_DATE_IDS = {14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58}
    BUILTIN_FMT_CODES = {
        1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
        9: "0%", 10: "0.00%", 14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
        22: "dd/mm/yyyy hh:mm", 37: "#,##0", 38: "#,##0", 39: "#,##0.00", 40: "#,##0.00",
        44: "$#,##0.00", 49: "@"
    }

    def _is_date_fmt(fmt_id, fmt_code):
        if fmt_id in BUILTIN_DATE_IDS:
            return True
        if not fmt_code:
            return False
        s = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", fmt_code).lower()
        return any(ch in s for ch in ("y", "d")) or ("m" in s and not ("#" in s or "0" in s))

    def _col_idx_from_ref(ref):
        m = re.match(r"([A-Za-z]+)", ref or "")
        if not m:
            return 0
        idx = 0
        for ch in m.group(1).upper():
            idx = idx * 26 + (ord(ch) - 64)
        return idx - 1

    def _excel_serial_to_iso(serial, is_1904):
        try:
            v = float(serial)
            base = _dt.datetime(1904, 1, 1) if is_1904 else _dt.datetime(1899, 12, 30)
            d = base + _dt.timedelta(days=int(v))
            return d.strftime("%Y-%m-%d")
        except Exception:
            return str(serial)

    def _format_num_clean(raw_val, fmt_code):
        try:
            f = float(raw_val)
            # Eliminate IEEE-754 float noise (e.g. 48.430000000000007 -> 48.43)
            f_clean = round(f, 10)
            fc = fmt_code or ""
            if "%" in fc:
                dec = 2 if ".00" in fc else (1 if ".0" in fc else 0)
                return f"{f_clean * 100:,.{dec}f}%"
            is_usd = "$" in fc
            is_khr = ("៛" in fc) or ("KHR" in fc.upper())
            m_dec = re.search(r"\.(0+)", fc)
            if m_dec:
                dec = len(m_dec.group(1))
                num_s = f"{f_clean:,.{dec}f}" if "," in fc else f"{f_clean:.{dec}f}"
            elif "," in fc:
                num_s = f"{int(round(f_clean)):,}" if abs(f_clean - round(f_clean)) < 1e-9 else f"{f_clean:,.2f}"
            else:
                if abs(f_clean - round(f_clean)) < 1e-9:
                    num_s = str(int(round(f_clean)))
                else:
                    num_s = f"{f_clean:.10f}".rstrip("0").rstrip(".")
            if is_usd:
                return "$" + num_s
            if is_khr:
                return num_s + " ៛"
            return num_s
        except Exception:
            return str(raw_val)

    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
        names = set(zf.namelist())
        # 1. Check 1904 date system (common on Mac Excel!)
        is_1904 = False
        if "xl/workbook.xml" in names:
            wb_txt = zf.read("xl/workbook.xml").decode("utf-8", errors="ignore")
            if 'date1904="1"' in wb_txt or 'date1904="true"' in wb_txt:
                is_1904 = True

        # 2. Parse sharedStrings.xml
        shared = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root:
                if si.tag.endswith("}si") or si.tag == "si":
                    parts = []
                    for t in si.iter():
                        if t.tag.endswith("}t") or t.tag == "t":
                            if t.text:
                                parts.append(t.text)
                    shared.append("".join(parts))

        # 3. Parse styles.xml (custom numFmts + cellXfs)
        custom_fmts = dict(BUILTIN_FMT_CODES)
        xf_fmt_ids = []
        if "xl/styles.xml" in names:
            st_root = ET.fromstring(zf.read("xl/styles.xml"))
            for el in st_root.iter():
                tag = el.tag.split("}")[-1]
                if tag == "numFmt":
                    fid = int(el.attrib.get("numFmtId", "0") or "0")
                    custom_fmts[fid] = el.attrib.get("formatCode", "")
                elif tag == "cellXfs":
                    for xf in el:
                        if xf.tag.split("}")[-1] == "xf":
                            xf_fmt_ids.append(int(xf.attrib.get("numFmtId", "0") or "0"))

        # 4. Find first worksheet
        sheet_path = "xl/worksheets/sheet1.xml"
        if sheet_path not in names:
            cands = sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not cands:
                return {"ok": False, "error": "No worksheet found in .xlsx"}
            sheet_path = cands[0]

        sh_root = ET.fromstring(zf.read(sheet_path))
        grid = []
        col_types = {}
        max_cols = 0

        for row_el in sh_root.iter():
            if row_el.tag.split("}")[-1] != "row":
                continue
            row_cells = {}
            for c_el in row_el:
                if c_el.tag.split("}")[-1] != "c":
                    continue
                ref = c_el.attrib.get("r", "")
                ci = _col_idx_from_ref(ref)
                ctype = c_el.attrib.get("t", "")
                s_idx = int(c_el.attrib.get("s", "-1") or "-1")
                fmt_id = xf_fmt_ids[s_idx] if 0 <= s_idx < len(xf_fmt_ids) else 0
                fmt_code = custom_fmts.get(fmt_id, "")

                val = ""
                is_date = False
                is_num = False
                raw_num = None
                if ctype == "inlineStr":
                    parts = [t.text for t in c_el.iter() if t.tag.split("}")[-1] == "t" and t.text]
                    val = "".join(parts)
                else:
                    v_el = next((ch for ch in c_el if ch.tag.split("}")[-1] == "v"), None)
                    raw = (v_el.text or "") if v_el is not None else ""
                    if ctype == "s":
                        si_idx = int(raw) if raw.isdigit() else -1
                        val = shared[si_idx] if 0 <= si_idx < len(shared) else ""
                    elif ctype == "b":
                        val = "TRUE" if raw == "1" else "FALSE"
                    elif ctype in ("str", "e"):
                        val = raw
                    elif raw != "":
                        if _is_date_fmt(fmt_id, fmt_code):
                            is_date = True
                            val = _excel_serial_to_iso(raw, is_1904)
                        else:
                            is_num = True
                            raw_num = raw
                            val = _format_num_clean(raw, fmt_code)

                row_cells[ci] = {
                    "v": val,
                    "raw": raw_num if raw_num is not None else val,
                    "t": "date" if is_date else ("num" if is_num else "text"),
                    "fmt": fmt_code,
                }
                if ci + 1 > max_cols:
                    max_cols = ci + 1
            if row_cells:
                grid.append(row_cells)

        if not grid:
            return {"ok": False, "error": "Worksheet is empty"}

        # First non-empty row = headers
        hdr_row = grid[0]
        headers = []
        for ci in range(max_cols):
            h = (hdr_row.get(ci, {}).get("v") or "").strip()
            headers.append(h if h else f"Col{ci + 1}")

        rows = []
        for r in grid[1:]:
            obj = {}
            meta = {}
            any_val = False
            for ci in range(max_cols):
                cell = r.get(ci, {"v": "", "raw": "", "t": "text", "fmt": ""})
                hk = headers[ci]
                obj[hk] = cell["v"]
                meta[hk] = {"raw": cell["raw"], "t": cell["t"], "fmt": cell["fmt"]}
                if cell["v"].strip():
                    any_val = True
                if cell["t"] in ("date", "num") and hk not in col_types:
                    col_types[hk] = cell["t"]
            if any_val:
                rows.append({"values": obj, "meta": meta})

        return {
            "ok": True,
            "headers": headers,
            "colTypes": col_types,
            "rows": rows,
            "rowCount": len(rows),
            "is1904": is_1904,
        }


def get_macos_device_info():
    """Collect real macOS version, build number, chip & device name ONCE and cache in RAM (<0.1ms per call!)."""
    global _CACHED_MAC_INFO
    if _CACHED_MAC_INFO is not None:
        return _CACHED_MAC_INFO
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
    short_ver = ".".join(os_ver.split(".")[:2]) if os_ver else ""
    short_os = f"macOS {short_ver}" if short_ver else "macOS"
    os_lbl = f"macOS {os_ver} ({arch})" if os_ver else f"macOS ({arch})"
    _CACHED_MAC_INFO = {
        "osLabel": os_lbl,
        "shortOs": short_os,
        "osVersion": f"macOS {os_ver}" if os_ver else "macOS",
        "osBuild": f"{os_build} (64-bit)" if os_build else f"64-bit ({arch})",
        "deviceName": dev_name,
        "chip": chip,
        "arch": arch,
    }
    return _CACHED_MAC_INFO


def apply_manifest_language(mdata, lang, seq=None):
    """Translate <bt:String id="..." DefaultValue="..." /> inside manifest XML for kh / en / both + inject real macOS version & bump 4th build digit."""
    try:
        text = mdata.decode("utf-8")
        if seq is not None:
            build_num = max(1, int(seq) % 65000)
            text = re.sub(r"<Version>\s*(\d+)\.0\.0\.\d+\s*</Version>", rf"<Version>\g<1>.0.0.{build_num}</Version>", text, count=1)
        table = dict(RIBBON_STRINGS_EN if lang == "en" else (RIBBON_STRINGS_BOTH if lang == "both" else {}))
        # Always inject exact real macOS version on Group 1's 3rd button (matching Windows 'Win 11 (22H2)')
        dev = get_macos_device_info()
        if dev and dev.get("shortOs"):
            table["B.Os"] = dev["shortOs"]
        if table:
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


def check_internet_fast(force=False):
    """Ultra-fast real internet connectivity check with 25s RAM cache to prevent curl storms on M1."""
    now = time.time()
    if not force and _NETCHECK_CACHE["online"] is not None and (now - _NETCHECK_CACHE["ts"]) < 25.0:
        return _NETCHECK_CACHE["online"]
    ts = int(now)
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
                    _NETCHECK_CACHE["ts"] = time.time()
                    _NETCHECK_CACHE["online"] = True
                    return True
            else:
                req = urllib.request.Request(url, method="HEAD", headers={"Cache-Control": "no-cache"})
                with urllib.request.urlopen(req, timeout=3) as resp:
                    if getattr(resp, "status", 200) < 400:
                        SYNC_STATUS["online"] = True
                        _NETCHECK_CACHE["ts"] = time.time()
                        _NETCHECK_CACHE["online"] = True
                        return True
        except Exception:
            continue
    SYNC_STATUS["online"] = False
    _NETCHECK_CACHE["ts"] = time.time()
    _NETCHECK_CACHE["online"] = False
    return False


def write_active_manifest_inplace(mdata):
    """Write translated/updated manifest IN-PLACE inside our OWN Application Support folder.
    Because install-mac.sh APFS hard-links Word & PowerPoint wef/vthoeurn-quick-format.xml to this exact inode,
    writing in-place updates both Office apps WITHOUT EVER touching another app's sandbox folder (ZERO Python TCC popups!)."""
    active_mf = os.path.join(BASE_DIR, "active-manifest.xml")
    try:
        os.makedirs(BASE_DIR, exist_ok=True)
        if os.path.isfile(active_mf):
            existing = open(active_mf, "rb").read()
            if existing == mdata:
                return False
        # Strictly open("wb") in-place (NEVER os.replace!) to preserve APFS hard link inode!
        with open(active_mf, "wb") as f:
            f.write(mdata)
            f.flush()
            try:
                os.fsync(f.fileno())
            except Exception:
                pass
        return True
    except Exception:
        return False


def sync_office_manifests_best_effort(ts):
    """Update master & active manifest inside our own Application Support folder (dual GitHub Pages + Raw mirror, ZERO macOS TCC prompts!)."""
    try:
        mdata = None
        for base_u in (REMOTE_MAC_RAW_BASE, REMOTE_MAC_BASE):
            try:
                cand = fetch_bytes(f"{base_u}/manifest-offline.xml?t={ts}", timeout=12)
                if b"<OfficeApp" in cand and b"7a4e9c21-5f8b-4d3a-9e12-6c3b8a9f4d10" in cand and b"ECThoeurn.WordTab" in cand:
                    mdata = cand
                    break
            except Exception:
                continue
        if not mdata:
            return False
        try:
            master_mf = os.path.join(BASE_DIR, "manifest-offline.xml")
            tmp_m = master_mf + ".tmp"
            with open(tmp_m, "wb") as f:
                f.write(mdata)
            os.replace(tmp_m, master_mf)
        except Exception:
            pass
        next_seq = int(SYNC_STATUS.get("ribbonSeq", 1) or 1) + 1
        localized = apply_manifest_language(mdata, SYNC_STATUS.get("lang", "kh"), seq=next_seq)
        changed = write_active_manifest_inplace(localized)
        if changed:
            SYNC_STATUS["ribbonSeq"] = next_seq
        return changed
    except Exception:
        return False


def apply_ribbon_language_offline(lang):
    """Switch active Ribbon manifest to kh / en / both 100% offline & silently (ZERO popups, ZERO TCC!)."""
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
        manifest_updated = write_active_manifest_inplace(localized)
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

        meta = None
        last_meta_err = None
        for v_url in (REMOTE_VERSION_RAW_URL, REMOTE_VERSION_URL):
            try:
                raw_ver = fetch_bytes(f"{v_url}?t={ts}", timeout=8)
                meta = json.loads(raw_ver.decode("utf-8-sig"))
                if isinstance(meta, dict) and meta.get("version"):
                    break
            except Exception as e:
                last_meta_err = e
                meta = None
        if not meta:
            SYNC_STATUS["online"] = False
            SYNC_STATUS["lastSyncOk"] = False
            return {
                "ok": True,
                "online": False,
                "updated": False,
                "version": SYNC_STATUS["version"],
                "updatedAt": SYNC_STATUS["updatedAt"],
                "reason": str(last_meta_err or "offline"),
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
                    f"{REMOTE_MAC_RAW_BASE}/{rel}?t={ts}",
                    f"{REMOTE_MAC_BASE}/{rel}?t={ts}",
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

            # Clear RAM static cache immediately so WKWebView receives brand-new JS/HTML on next load!
            with _STATIC_CACHE_LOCK:
                _STATIC_CACHE.clear()

            # Best-effort update Word & PowerPoint wef/ manifests + server script too (dual mirror!)
            manifest_updated = sync_office_manifests_best_effort(ts)
            try:
                srv_path = os.path.join(BASE_DIR, "vthoeurn_mac_server.py")
                if os.path.isfile(srv_path):
                    srv_bytes = None
                    for base_u in (REMOTE_MAC_RAW_BASE, REMOTE_MAC_BASE):
                        try:
                            cand = fetch_bytes(f"{base_u}/vthoeurn_mac_server.py?t={ts}", timeout=12)
                            if b"def perform_sync" in cand and b"def check_internet_fast" in cand:
                                srv_bytes = cand
                                break
                        except Exception:
                            continue
                    if srv_bytes:
                        compile(srv_bytes.decode("utf-8"), "vthoeurn_mac_server.py", "exec")
                        if open(srv_path, "rb").read() != srv_bytes:
                            tmp_srv = srv_path + ".tmp"
                            with open(tmp_srv, "wb") as f:
                                f.write(srv_bytes)
                            os.replace(tmp_srv, srv_path)
                            # Let macOS LaunchAgent (KeepAlive=true) restart with the updated server code & new SYNC_FILES
                            threading.Timer(1.5, lambda: os._exit(0)).start()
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
    timeout = 15
    # Eliminate macOS localhost 40-200ms Nagle / Delayed-ACK stutter on HTTP/1.1 Keep-Alive responses!
    disable_nagle_algorithm = True

    def log_message(self, fmt, *args):
        # Quiet background daemon logging (only errors go to stderr)
        pass

    def _wants_keep_alive(self):
        conn = (self.headers.get("Connection") or "").lower()
        if "close" in conn:
            return False
        return True

    def _send_bytes(self, status, ctype, payload, cacheable=False, pre_gzipped=False, skip_gzip=False):
        use_gzip = pre_gzipped
        if (
            not pre_gzipped
            and not skip_gzip
            and status == 200
            and len(payload) > 1024
            and ("javascript" in ctype or "css" in ctype or "html" in ctype or "json" in ctype or "xml" in ctype)
            and "gzip" in (self.headers.get("Accept-Encoding") or "").lower()
        ):
            payload = gzip.compress(payload, compresslevel=4)
            use_gzip = True
        keep_alive = self._wants_keep_alive()
        self.close_connection = not keep_alive
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        if use_gzip:
            self.send_header("Content-Encoding", "gzip")
            self.send_header("Vary", "Accept-Encoding")
        self.send_header("Content-Length", str(len(payload)))
        if cacheable:
            self.send_header("Cache-Control", "public, max-age=86400")
        else:
            self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
            self.send_header("Pragma", "no-cache")
            self.send_header("Expires", "0")
        self.send_header("Access-Control-Allow-Origin", "*")
        if keep_alive:
            self.send_header("Connection", "keep-alive")
            self.send_header("Keep-Alive", "timeout=15, max=200")
        else:
            self.send_header("Connection", "close")
        self.end_headers()
        if self.command != "HEAD":
            try:
                self.wfile.write(payload)
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
                self.close_connection = True

    def _send_json(self, status, obj, skip_gzip=False):
        self._send_bytes(
            status,
            "application/json; charset=utf-8",
            json.dumps(obj, ensure_ascii=False).encode("utf-8"),
            skip_gzip=skip_gzip,
        )

    def do_OPTIONS(self):
        keep_alive = self._wants_keep_alive()
        self.close_connection = not keep_alive
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, HEAD, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Content-Length", "0")
        self.send_header("Connection", "keep-alive" if keep_alive else "close")
        self.end_headers()

    def do_POST(self):
        parsed = urllib.parse.urlsplit(self.path)
        req_path = urllib.parse.unquote(parsed.path or "/")
        if req_path == "/api/copy-rich-clipboard":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 32 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid clipboard payload size"})
                    return
                payload = json.loads(self.rfile.read(clen).decode("utf-8", errors="replace"))
                html_str = str(payload.get("html") or "")
                plain_str = str(payload.get("text") or "")
                ok_multi = False
                if sys.platform == "darwin":
                    rtf_bytes = b""
                    if html_str:
                        try:
                            p_tu = subprocess.run(
                                ["/usr/bin/textutil", "-stdin", "-stdout", "-format", "html", "-convert", "rtf"],
                                input=html_str.encode("utf-8"),
                                stdout=subprocess.PIPE,
                                stderr=subprocess.PIPE,
                                timeout=8,
                            )
                            if p_tu.returncode == 0 and p_tu.stdout:
                                rtf_bytes = p_tu.stdout
                        except Exception:
                            rtf_bytes = b""
                    try:
                        with tempfile.TemporaryDirectory() as td:
                            p_txt = os.path.join(td, "clip.txt")
                            p_htm = os.path.join(td, "clip.html")
                            p_rtf = os.path.join(td, "clip.rtf")
                            with open(p_txt, "wb") as f:
                                f.write(plain_str.encode("utf-8"))
                            with open(p_htm, "wb") as f:
                                f.write(html_str.encode("utf-8"))
                            if rtf_bytes:
                                with open(p_rtf, "wb") as f:
                                    f.write(rtf_bytes)
                            jxa = (
                                "ObjC.import('AppKit');ObjC.import('Foundation');"
                                "var pb=$.NSPasteboard.generalPasteboard;pb.clearContents;"
                                f"var dTxt=$.NSData.dataWithContentsOfFile({json.dumps(p_txt)});"
                                f"var dHtm=$.NSData.dataWithContentsOfFile({json.dumps(p_htm)});"
                                f"var dRtf={('$.NSData.dataWithContentsOfFile(' + json.dumps(p_rtf) + ')') if rtf_bytes else 'null'};"
                                "var types=[];"
                                "if(dRtf)types.push('public.rtf');"
                                "if(dHtm)types.push('public.html');"
                                "if(dTxt)types.push('public.utf8-plain-text');"
                                "pb.declareTypesOwner(types,null);"
                                "if(dRtf)pb.setDataForType(dRtf,'public.rtf');"
                                "if(dHtm)pb.setDataForType(dHtm,'public.html');"
                                "if(dTxt)pb.setDataForType(dTxt,'public.utf8-plain-text');"
                            )
                            pr = subprocess.run(["/usr/bin/osascript", "-l", "JavaScript", "-e", jxa], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=8)
                            if pr.returncode == 0:
                                ok_multi = True
                    except Exception:
                        ok_multi = False
                    if not ok_multi and plain_str:
                        try:
                            subprocess.run(["/usr/bin/pbcopy"], input=plain_str.encode("utf-8"), timeout=5, check=True)
                            ok_multi = True
                        except Exception:
                            pass
                self._send_json(200, {"ok": ok_multi, "multiFormat": ok_multi})
            except Exception as exc:
                self._send_json(500, {"ok": False, "error": str(exc)})
            return

        if req_path == "/api/parse-xlsx":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 40 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid XLSX size"})
                    return
                body = self.rfile.read(clen)
                parsed_xlsx = parse_xlsx_bytes_smart(body)
                self._send_json(200, parsed_xlsx)
            except Exception as ex:
                self._send_json(500, {"ok": False, "error": str(ex)})
            return

        if req_path == "/api/save-and-open-file":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 100 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid file size"})
                    return
                body = self.rfile.read(clen)
                qs = urllib.parse.parse_qs(parsed.query)
                fname = (qs.get("name", ["Vthoeurn_MailMerge.docx"])[0] or "Vthoeurn_MailMerge.docx")
                open_flag = (qs.get("open", ["1"])[0] or "1") not in ("0", "false", "no")
                reveal_flag = (qs.get("reveal", ["0"])[0] or "0") in ("1", "true", "yes")
                res_save = save_file_to_downloads(fname, body, open_file=open_flag, reveal=reveal_flag)
                self._send_json(200, res_save)
            except Exception as ex:
                self._send_json(500, {"ok": False, "error": str(ex)})
            return

        if req_path == "/api/print-mailmerge":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 100 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid print payload size"})
                    return
                html_bytes = self.rfile.read(clen)
                with _PRINT_HTML_LOCK:
                    global _LATEST_PRINT_HTML
                    _LATEST_PRINT_HTML = html_bytes
                print_url = f"https://localhost:{PORT}/api/print-preview-page?t={int(time.time() * 1000)}"
                opened = False
                if sys.platform == "darwin":
                    try:
                        subprocess.Popen(["/usr/bin/open", print_url], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                        opened = True
                    except Exception:
                        opened = False
                self._send_json(200, {"ok": True, "url": print_url, "opened": opened})
            except Exception as ex:
                self._send_json(500, {"ok": False, "error": str(ex)})
            return

        if req_path == "/api/ppt-clean-ooxml":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 160 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid PPTX payload size"})
                    return
                body = self.rfile.read(clen)
                qs = urllib.parse.parse_qs(parsed.query)
                mode = (qs.get("mode", ["cleanai"])[0] or "cleanai").lower()
                clean_ai = (mode == "cleanai")
                dedup_spaces = (mode == "dedupspaces")
                line_mult = None
                char_spc_op = None
                para_spc_op = None
                if mode == "linespc":
                    clean_ai = False
                    try:
                        line_mult = float(qs.get("val", ["1.15"])[0] or "1.15")
                    except Exception:
                        line_mult = 1.15
                elif mode == "charspc":
                    clean_ai = False
                    vraw = (qs.get("val", ["0"])[0] or "0").strip().lower()
                    if vraw == "reset":
                        char_spc_op = (0.0, True, False)
                    elif vraw.startswith("abs:"):
                        try:
                            char_spc_op = (float(vraw[4:]), False, True)
                        except Exception:
                            char_spc_op = (0.0, True, False)
                    else:
                        try:
                            char_spc_op = (float(vraw), False, False)
                        except Exception:
                            char_spc_op = (0.0, True, False)
                elif mode == "paraspc":
                    clean_ai = False
                    vraw = (qs.get("val", ["reset"])[0] or "reset").strip().lower()
                    if vraw == "reset":
                        para_spc_op = (0.0, 0.0, True)
                    else:
                        parts_p = vraw.split(",")
                        try:
                            bd = float(parts_p[0]) if len(parts_p) > 0 and parts_p[0] else 0.0
                            ad = float(parts_p[1]) if len(parts_p) > 1 and parts_p[1] else 0.0
                            para_spc_op = (bd, ad, False)
                        except Exception:
                            para_spc_op = (0.0, 0.0, True)
                idx_str = (qs.get("indices", [""])[0] or "").strip()
                target_indices = None
                if idx_str and idx_str.lower() != "all":
                    target_indices = [int(x) for x in idx_str.split(",") if x.strip().isdigit()]
                shapes_raw = (qs.get("shapes", [""])[0] or "").strip()
                target_shape_names = [s.strip() for s in shapes_raw.split("||") if s.strip()] if shapes_raw else None
                batch_sz = int(qs.get("batchSize", ["25"])[0] or "25")
                if batch_sz > 0:
                    run_batches, source_ids, total_slides, cleaned_cnt = clean_pptx_ooxml_package(
                        body, target_indices=target_indices, clean_ai=clean_ai, batch_size=batch_sz, target_shape_names=target_shape_names, line_spacing_mult=line_mult, char_spc_op=char_spc_op, para_spc_op=para_spc_op, dedup_spaces=dedup_spaces
                    )
                    runs_json = [
                        {
                            "start": st,
                            "end": en,
                            "batches": [
                                {"count": cnt_b, "pptxBase64": base64.b64encode(b_bytes).decode("ascii")}
                                for cnt_b, b_bytes in chunks
                            ],
                        }
                        for st, en, chunks in run_batches
                    ]
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "totalSlides": total_slides,
                            "cleanedSlides": cleaned_cnt,
                            "sourceSlideIds": source_ids,
                            "runs": runs_json,
                        },
                        skip_gzip=True,
                    )
                else:
                    cleaned_bytes, source_ids, total_slides, cleaned_cnt = clean_pptx_ooxml_package(
                        body, target_indices=target_indices, clean_ai=clean_ai, batch_size=0, target_shape_names=target_shape_names, line_spacing_mult=line_mult, char_spc_op=char_spc_op, para_spc_op=para_spc_op, dedup_spaces=dedup_spaces
                    )
                    b64 = base64.b64encode(cleaned_bytes).decode("ascii")
                    self._send_json(
                        200,
                        {
                            "ok": True,
                            "totalSlides": total_slides,
                            "cleanedSlides": cleaned_cnt,
                            "sourceSlideIds": source_ids,
                            "pptxBase64": b64,
                        },
                        skip_gzip=True,
                    )
            except Exception as ex:
                self._send_json(500, {"ok": False, "error": str(ex)})
            return
        self._send_bytes(404, "text/plain; charset=utf-8", b"Not Found")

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

        if req_path == "/api/read-rich-clipboard":
            out_txt, out_html = "", ""
            if sys.platform == "darwin":
                try:
                    jxa = (
                        "ObjC.import('AppKit');ObjC.import('Foundation');"
                        "var pb=$.NSPasteboard.generalPasteboard;"
                        "var h=pb.stringForType('public.html');var t=pb.stringForType('public.utf8-plain-text');"
                        "JSON.stringify({html:h?ObjC.unwrap(h):'',text:t?ObjC.unwrap(t):''});"
                    )
                    pr = subprocess.run(["/usr/bin/osascript", "-l", "JavaScript", "-e", jxa], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=5)
                    if pr.returncode == 0 and pr.stdout:
                        obj = json.loads(pr.stdout.decode("utf-8", errors="replace").strip() or "{}")
                        out_html = str(obj.get("html") or "")
                        out_txt = str(obj.get("text") or "")
                except Exception:
                    try:
                        pr2 = subprocess.run(["/usr/bin/pbpaste"], stdout=subprocess.PIPE, timeout=4)
                        if pr2.returncode == 0:
                            out_txt = pr2.stdout.decode("utf-8", errors="replace")
                    except Exception:
                        pass
            self._send_json(200, {"ok": bool(out_txt or out_html), "text": out_txt, "html": out_html})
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
            mf_upd = apply_ribbon_language_offline(lang)
            self._send_json(200, {"ok": True, "lang": lang, "manifestUpdated": mf_upd})
            return

        if req_path == "/api/sync":
            qs = urllib.parse.parse_qs(parsed.query)
            force = qs.get("force", ["0"])[0] in ("1", "true", "yes")
            res = perform_sync(force=force)
            self._send_json(200, res)
            return

        if req_path == "/api/print-preview-page":
            with _PRINT_HTML_LOCK:
                payload_html = _LATEST_PRINT_HTML
            self._send_bytes(200, "text/html; charset=utf-8", payload_html, cacheable=False)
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
        # Only long-cache immutable binary icons/images; NEVER long-cache JS/CSS/HTML so Auto-Sync updates apply immediately on WKWebView!
        has_ver_q = ("v=" in (parsed.query or ""))
        is_cacheable = has_ver_q and ext in (".png", ".jpg", ".jpeg", ".svg", ".woff2")
        wants_gz = (
            "gzip" in (self.headers.get("Accept-Encoding") or "").lower()
            and ("javascript" in ctype or "css" in ctype or "html" in ctype or "json" in ctype or "xml" in ctype)
        )
        try:
            st = os.stat(full)
            cache_key = (full, st.st_mtime_ns, st.st_size)
            entry = None
            with _STATIC_CACHE_LOCK:
                entry = _STATIC_CACHE.get(cache_key)
            if entry is None:
                with open(full, "rb") as f:
                    raw_data = f.read()
                gz_data = (
                    gzip.compress(raw_data, compresslevel=5)
                    if len(raw_data) > 1024 and ("javascript" in ctype or "css" in ctype or "html" in ctype or "json" in ctype or "xml" in ctype)
                    else None
                )
                entry = (raw_data, gz_data)
                with _STATIC_CACHE_LOCK:
                    if len(_STATIC_CACHE) >= _STATIC_CACHE_MAX:
                        _STATIC_CACHE.clear()
                    _STATIC_CACHE[cache_key] = entry
            raw_data, gz_data = entry
            if wants_gz and gz_data is not None:
                self._send_bytes(200, ctype, gz_data, cacheable=is_cacheable, pre_gzipped=True)
            else:
                self._send_bytes(200, ctype, raw_data, cacheable=is_cacheable, pre_gzipped=False)
        except Exception:
            self._send_bytes(500, "text/plain; charset=utf-8", b"Read Error")


class ThreadingTCPServerReuse(socketserver.ThreadingMixIn, http.server.HTTPServer):
    allow_reuse_address = True
    daemon_threads = True

    def server_bind(self):
        # Skip HTTPServer's socket.getfqdn() reverse-DNS/mDNS lookup which triggers
        # macOS Sequoia/Tahoe's "Allow Python to find devices on local networks" prompt.
        socketserver.TCPServer.server_bind(self)
        host, port = self.server_address[:2]
        self.server_name = host or "localhost"
        self.server_port = port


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

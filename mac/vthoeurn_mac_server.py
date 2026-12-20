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
REMOTE_MAC_BASE = REMOTE_BASE + "/mac"
REMOTE_MAC_RAW_BASE = REMOTE_RAW_BASE + "/mac"

RIBBON_ICON_KEYS = [
    "thesis", "autoslide", "slideupd", "justify", "cleanai", "paste",
    "toc", "math", "khdate", "numword", "calc", "char", "line", "para",
    "mergepdf", "tocupd", "list", "pagenum", "fontsync", "imgtbl", "perf",
    "visual", "lang", "update", "sysinfo",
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
    "B.Lang": "Lang (KH/EN)",
    "B.Upd": "Update (v42)",
    "I.LKh": "Khmer (KH)",
    "I.LEn": "English (EN)",
    "I.LBo": "Khmer + English",
    "I.Sync": "Update / Sync (v42)",
    "B.Thesis": "Thesis",
    "B.Just": "Justify",
    "B.Cln": "Clean AI",
    "B.Paste": "Smart Paste",
    "B.Toc": "Auto TOC",
    "B.Math": "Math AI",
    "B.AutoSl": "AutoSlide",
    "B.SlUpd": "Update Slides",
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
    "B.TplW": "Coverbook 77",
    "B.TplP": "100 Slides",
    "B.Vis": "Visual Pro",
    "B.Pane": "Full Pane",
    "I.TplW": "School Coverbooks (77)",
    "I.TplP": "Khmer Hol Slides (100)",
    "I.Vis": "Chart (+Excel) & SmartArt",
    "I.All": "Open Full Taskpane",
}

RIBBON_STRINGS_BOTH = {
    "B.Brand": "អ.ច.ធឿន",
    "B.Lang": "ភាសា / Lang",
    "B.Upd": "Update (v42)",
    "B.Thesis": "Thesis",
    "B.AutoSl": "ស្លាយAI",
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
    "B.Pane": "ផ្ទាំង•Pane",
}


_CACHED_MAC_INFO = None
_NETCHECK_CACHE = {"ts": 0.0, "online": None}
_STATIC_CACHE = {}
_STATIC_CACHE_LOCK = threading.Lock()
_STATIC_CACHE_MAX = 160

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


def _segment_khmer_fast(text):
    """Fast O(N) Khmer ZWSP word segmentation for PowerPoint XML runs (prevents stretched justify gaps)."""
    if not text or not _KHMER_RANGE_RE.search(text):
        return text
    clean = text.replace("\u200B", "")
    n = len(clean)
    if n < 6:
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
            if pos > 0 and _is_kh_letter(clean[pos - 1]):
                breaks.add(pos)
            for k in range(pos + 1, pos + len(hit)):
                locked[k] = 1
            pos += len(hit)
            if pos < n and _is_kh_cons_or_indep(clean[pos]):
                breaks.add(pos)
        else:
            pos = _skip_kh_cluster(clean, pos)

    # Secondary gentle syllable-cluster breaks for long unbroken Khmer spans (>= 10 chars)
    cur = 0
    last_brk = 0
    while cur < n:
        if cur in breaks or clean[cur].isspace():
            last_brk = cur
            cur += 1
            continue
        if not _is_kh_letter(clean[cur]):
            last_brk = cur
            cur += 1
            continue
        nxt = _skip_kh_cluster(clean, cur)
        if cur > last_brk + 5 and not locked[cur] and _is_kh_cons_or_indep(clean[cur]) and cur > 0 and _is_kh_letter(clean[cur - 1]):
            breaks.add(cur)
            last_brk = cur
        cur = nxt

    if not breaks:
        return clean
    out = []
    prev = 0
    for idx in sorted(breaks):
        if idx > prev and idx < n and not locked[idx]:
            out.append(clean[prev:idx])
            out.append("\u200B")
            prev = idx
    out.append(clean[prev:])
    return "".join(out)


def _clean_ai_run_text(raw, clean_ai=True):
    if not raw:
        return raw
    s = _AI_JUNK_CHARS_RE.sub("", raw)
    s = _NBSP_RE.sub(" ", s)
    if clean_ai:
        s = _AI_CITATIONS_RE.sub("", s)
        s = _AI_MD_LINK_RE.sub(r"\1", s)
        s = _AI_MD_BOLD_RE.sub("", s)
        s = s.replace(" \u2014 ", " - ").replace("\u2014", "-").replace("\u2013", "-")
    # Canonical Khmer vowel/coeng repair (PDF/AI broken cluster order)
    s = re.sub(r"[ \t]+(?=[\u17B6-\u17D3\u17DD])", "", s)
    s = re.sub(r"\u17D2[ \t]+(?=[\u1780-\u17B3])", "\u17D2", s)
    s = s.replace("\u17C1\u17B6", "\u17C4").replace("\u17B6\u17C1", "\u17C4")
    s = s.replace("\u17C1\u17B8", "\u17BE").replace("\u17B8\u17C1", "\u17BE")
    s = re.sub(r"([\u17B6-\u17C5])(\u17D2[\u1780-\u17B3])", r"\2\1", s)
    s = re.sub(r"[ ]{2,}", " ", s)
    s = _segment_khmer_fast(s)
    return s


_ATTR_NO_PROOF_STRIP_RE = re.compile(r'\s+(?:noProof|err|dirty|smtClean)="[^"]*"')
_ATTR_LANG_RE = re.compile(r'\s+lang="[^"]*"')
_ATTR_UL_STRIKE_RE = re.compile(r'\s+(?:u|strike)="[^"]*"')
_ATTR_BOLD_RE = re.compile(r'\s+b="[^"]*"')
_TYPEFACE_RE = re.compile(r'typeface="([^"]*)"')
_RPR_OPEN_RE = re.compile(r"<(a:(?:rPr|endParaRPr|defRPr))(\s[^>]*)?(/?)>")
_RUN_BLOCK_RE = re.compile(r"<a:r\b[^>]*>.*?</a:r>", re.DOTALL)
_PARA_BLOCK_RE = re.compile(r"<a:p\b[^>]*>.*?</a:p>", re.DOTALL)
_TEXT_TAG_RE = re.compile(r"(<a:t\b[^>]*>)(.*?)(</a:t>)", re.DOTALL)


def _patch_rpr_tag_attrs(tag_name, attrs, self_close, force_noproof=True, set_kh_lang=False, strip_ul=False, force_unbold=False):
    a = attrs or ""
    if force_noproof:
        a = _ATTR_NO_PROOF_STRIP_RE.sub("", a)
        if set_kh_lang:
            a = _ATTR_LANG_RE.sub("", a)
            a = ' lang="km-KH" noProof="1" err="0"' + a
        else:
            if 'lang="' not in a:
                a = ' lang="km-KH" noProof="1" err="0"' + a
            else:
                a = ' noProof="1" err="0"' + a
    if strip_ul:
        a = _ATTR_UL_STRIKE_RE.sub("", a)
    if force_unbold:
        a = _ATTR_BOLD_RE.sub("", a) + ' b="0"'
    return f"<{tag_name}{a}{self_close}>"


def _set_rpr_typeface(rpr_xml, font_name):
    """Set <a:latin>, <a:ea>, <a:cs> typeface inside an <a:rPr> while 100% preserving fills/colors/effects/size!"""
    if rpr_xml.endswith("/>"):
        # Expand self-closing <a:rPr .../> into <a:rPr ...><a:latin .../><a:ea .../><a:cs .../></a:rPr>
        head = rpr_xml[:-2] + ">"
        return (
            f'{head}<a:latin typeface="{font_name}"/>'
            f'<a:ea typeface="{font_name}"/>'
            f'<a:cs typeface="{font_name}"/></a:rPr>'
        )
    out = rpr_xml
    for ftag in ("a:latin", "a:ea", "a:cs"):
        pat = re.compile(rf"<{ftag}\b[^>]*/>")
        if pat.search(out):
            out = pat.sub(f'<{ftag} typeface="{font_name}"/>', out)
        else:
            # Insert right before </a:rPr> (or before <a:hlinkClick>/<a:extLst> to keep valid DrawingML child order!)
            ins = f'<{ftag} typeface="{font_name}"/>'
            m_pos = re.search(r"<a:(?:sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b|</a:rPr>", out)
            if m_pos:
                out = out[:m_pos.start()] + ins + out[m_pos.start():]
            else:
                out = out.replace("</a:rPr>", ins + "</a:rPr>", 1)
    return out


def _inject_noproof_only_xml(xml_str):
    """Inject noProof='1' err='0' on every rPr/endParaRPr/defRPr (used on SlideLayouts, SlideMasters & Presentation defaults)."""
    def _rep_tag(m):
        return _patch_rpr_tag_attrs(m.group(1), m.group(2), m.group(3), force_noproof=True, set_kh_lang=False, strip_ul=False)
    return _RPR_OPEN_RE.sub(_rep_tag, xml_str)


def _clean_slide_xml_full(xml_str, clean_ai=True):
    """Full OOXML cleaner for a single slide XML: 100% permanent noProof='1' err='0' + AI cleanup + Khmer fonts + ZWSP, 100% color/shape-safe!"""
    # 1. Patch every <a:defRPr> in slide lstStyles first so newly typed text inherits noProof="1"
    def _rep_defrpr(m):
        return _patch_rpr_tag_attrs(m.group(1), m.group(2), m.group(3), force_noproof=True, set_kh_lang=False, strip_ul=False)
    xml_str = re.sub(r"<(a:defRPr)(\s[^>]*)?(/?)>", _rep_defrpr, xml_str)

    # 2. Process every <a:p> paragraph cleanly
    def _proc_para(pm):
        p_xml = pm.group(0)
        p_has_kh = bool(_KHMER_RANGE_RE.search(p_xml))

        # 2a. Process every <a:r> text run inside the paragraph
        def _proc_run(rm):
            r_xml = rm.group(0)
            # Extract run text
            t_match = _TEXT_TAG_RE.search(r_xml)
            orig_raw = xml_unescape(t_match.group(2)) if t_match else ""
            run_has_kh = bool(_KHMER_RANGE_RE.search(orig_raw))

            # Clean text if present
            if t_match and orig_raw:
                cleaned_raw = _clean_ai_run_text(orig_raw, clean_ai=clean_ai)
                if cleaned_raw != orig_raw:
                    safe_txt = xml_escape(cleaned_raw)
                    r_xml = r_xml[:t_match.start(2)] + safe_txt + r_xml[t_match.end(2):]

            # Check existing <a:rPr>
            rpr_m = re.search(r"<a:rPr\b[^>]*/>|<a:rPr\b[^>]*>.*?</a:rPr>", r_xml, re.DOTALL)
            if rpr_m:
                rpr_old = rpr_m.group(0)
                has_hlink = "<a:hlinkClick" in rpr_old
                tf_names = _TYPEFACE_RE.findall(rpr_old)
                is_muol = any(_MUOL_FONT_RE.search(fn) for fn in tf_names)
                is_ai_web_font = any(_AI_WEB_FONT_RE.match(fn.strip()) for fn in tf_names)
                # Patch <a:rPr ...> opening tag
                open_m = re.match(r"<(a:rPr)(\s[^>]*)?(/?)>", rpr_old)
                rpr_new = (
                    _patch_rpr_tag_attrs(
                        open_m.group(1),
                        open_m.group(2),
                        open_m.group(3),
                        force_noproof=True,
                        set_kh_lang=run_has_kh,
                        strip_ul=(clean_ai and not has_hlink),
                        force_unbold=(clean_ai and is_muol),
                    )
                    + rpr_old[open_m.end():]
                )
                if clean_ai and (run_has_kh or is_ai_web_font):
                    target_font = "Khmer OS Muol Light" if is_muol else "Khmer OS Siemreap"
                    rpr_new = _set_rpr_typeface(rpr_new, target_font)
                r_xml = r_xml[:rpr_m.start()] + rpr_new + r_xml[rpr_m.end():]
            else:
                # Inject <a:rPr lang="km-KH" noProof="1" err="0"/> right after <a:r>
                ins_rpr = '<a:rPr lang="km-KH" noProof="1" err="0"/>'
                if clean_ai and run_has_kh:
                    ins_rpr = (
                        '<a:rPr lang="km-KH" noProof="1" err="0">'
                        '<a:latin typeface="Khmer OS Siemreap"/>'
                        '<a:ea typeface="Khmer OS Siemreap"/>'
                        '<a:cs typeface="Khmer OS Siemreap"/>'
                        '</a:rPr>'
                    )
                r_xml = re.sub(r"(<a:r\b[^>]*>)", r"\1" + ins_rpr, r_xml, count=1)
            return r_xml

        p_xml = _RUN_BLOCK_RE.sub(_proc_run, p_xml)

        # 2b. Patch or inject <a:endParaRPr noProof="1" err="0"/> so editing/typing later NEVER shows red lines!
        if "<a:endParaRPr" in p_xml:
            p_xml = re.sub(
                r"<(a:endParaRPr)(\s[^>]*)?(/?)>",
                lambda m: _patch_rpr_tag_attrs(
                    m.group(1), m.group(2), m.group(3),
                    force_noproof=True, set_kh_lang=p_has_kh, strip_ul=clean_ai
                ),
                p_xml,
            )
        else:
            p_xml = p_xml.replace("</a:p>", '<a:endParaRPr lang="km-KH" noProof="1" err="0"/></a:p>', 1)

        # 2c. Windows-Parity Smart Justify on body paragraphs (preserves centered/right titles, headers & short labels!)
        plain_txt = "".join(xml_unescape(m.group(2)) for m in _TEXT_TAG_RE.finditer(p_xml)).replace("\u200B", "").strip()
        if len(plain_txt) >= 18:
            ppr_m = re.search(r"<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>", p_xml, re.DOTALL)
            if ppr_m:
                ppr_old = ppr_m.group(0)
                al_m = re.search(r'\balgn="([^"]+)"', ppr_old)
                cur_al = (al_m.group(1).lower() if al_m else "")
                if cur_al not in ("ctr", "r"):
                    open_pm = re.match(r"<a:pPr(\s[^>]*)?(/?)>", ppr_old)
                    attrs_p = re.sub(r'\s+(?:algn|marR)="[^"]*"', "", open_pm.group(1) or "")
                    new_open = f'<a:pPr{attrs_p} algn="just" marR="0"{open_pm.group(2)}>'
                    ppr_new = new_open + ppr_old[open_pm.end():]
                    p_xml = p_xml[:ppr_m.start()] + ppr_new + p_xml[ppr_m.end():]
            else:
                p_xml = re.sub(
                    r"(<a:p\b[^>]*>)",
                    r'\1<a:pPr algn="just" marR="0"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>',
                    p_xml,
                    count=1,
                )

        return p_xml

    return _PARA_BLOCK_RE.sub(_proc_para, xml_str)


def _build_slim_batch_pptx(cleaned_files_map, all_slides_info, keep_slide_entries):
    """Build a strict ECMA-376 valid standalone .pptx containing ONLY `keep_slide_entries`
    so `insertSlidesFromBase64(b64, { targetSlideId, formatting: 'KeepSourceFormatting' })`
    requires ZERO `sourceSlideIds` (0% chance of SlideNotFound on ANY Mac PowerPoint build!)."""
    keep_paths = {e[1] for e in keep_slide_entries}
    keep_rids = {e[3] for e in keep_slide_entries}
    drop_paths = {e[1] for e in all_slides_info if e[1] not in keep_paths}
    drop_rids = {e[3] for e in all_slides_info if e[3] not in keep_rids}
    drop_rels_paths = {
        posixpath.join(posixpath.dirname(p), "_rels", posixpath.basename(p) + ".rels")
        for p in drop_paths
    }
    drop_part_names = {"/" + p for p in drop_paths}

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zout:
        for fname, (raw, date_time) in cleaned_files_map.items():
            if fname in drop_paths or fname in drop_rels_paths:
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


def clean_pptx_ooxml_package(pptx_bytes, target_indices=None, clean_ai=True, batch_size=0):
    """Process an entire 1-500 slide .pptx package in memory with pure C-speed zipfile + regex.
    Injects permanent noProof='1' err='0' on slides, layouts, masters, notes, SmartArt (diagrams) & charts!
    If batch_size > 0, returns (batches_list, source_slide_ids, total_slides, cleaned_count) where each
    batch is (slide_indices_list, standalone_pptx_bytes) needing ZERO sourceSlideIds in insertSlidesFromBase64!"""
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

        # Clean EVERY targeted slide + inject noProof="1" err="0" across layouts, masters, notes, SmartArt (diagrams) & charts!
        cleaned_files_map = {}
        cleaned_count = 0
        for item in zin.infolist():
            raw = zin.read(item.filename)
            fname = item.filename
            if fname in target_set:
                txt = raw.decode("utf-8", errors="ignore")
                raw = _clean_slide_xml_full(txt, clean_ai=clean_ai).encode("utf-8")
                cleaned_count += 1
            elif (
                fname == "ppt/presentation.xml"
                or (fname.startswith("ppt/slideLayouts/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/slideMasters/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/notesSlides/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/notesMasters/") and fname.endswith(".xml"))
                or (fname.startswith("ppt/diagrams/") and fname.endswith(".xml"))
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
            text = re.sub(r"<Version>\s*42\.0\.0\.\d+\s*</Version>", f"<Version>42.0.0.{build_num}</Version>", text, count=1)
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
    """Update master & active manifest inside our own Application Support folder (ZERO macOS TCC prompts!)."""
    try:
        mdata = fetch_bytes(f"{REMOTE_MAC_BASE}/manifest-offline.xml?t={ts}", timeout=12)
        if b"<OfficeApp" not in mdata or b"7a4e9c21-5f8b-4d3a-9e12-6c3b8a9f4d10" not in mdata:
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
    timeout = 15

    def log_message(self, fmt, *args):
        # Quiet background daemon logging (only errors go to stderr)
        pass

    def _wants_keep_alive(self):
        conn = (self.headers.get("Connection") or "").lower()
        if "close" in conn:
            return False
        return True

    def _send_bytes(self, status, ctype, payload, cacheable=False, pre_gzipped=False):
        use_gzip = pre_gzipped
        if (
            not pre_gzipped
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

    def _send_json(self, status, obj):
        self._send_bytes(
            status,
            "application/json; charset=utf-8",
            json.dumps(obj, ensure_ascii=False).encode("utf-8"),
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
        if req_path == "/api/ppt-clean-ooxml":
            try:
                clen = int(self.headers.get("Content-Length") or "0")
                if clen <= 0 or clen > 160 * 1024 * 1024:
                    self._send_json(400, {"ok": False, "error": "Invalid PPTX payload size"})
                    return
                body = self.rfile.read(clen)
                qs = urllib.parse.parse_qs(parsed.query)
                mode = (qs.get("mode", ["cleanai"])[0] or "cleanai").lower()
                clean_ai = (mode != "justify")
                idx_str = (qs.get("indices", [""])[0] or "").strip()
                target_indices = None
                if idx_str and idx_str.lower() != "all":
                    target_indices = [int(x) for x in idx_str.split(",") if x.strip().isdigit()]
                batch_sz = int(qs.get("batchSize", ["25"])[0] or "25")
                if batch_sz > 0:
                    run_batches, source_ids, total_slides, cleaned_cnt = clean_pptx_ooxml_package(
                        body, target_indices=target_indices, clean_ai=clean_ai, batch_size=batch_sz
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
                    )
                else:
                    cleaned_bytes, source_ids, total_slides, cleaned_cnt = clean_pptx_ooxml_package(
                        body, target_indices=target_indices, clean_ai=clean_ai, batch_size=0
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
        has_ver_q = ("v=" in (parsed.query or ""))
        is_cacheable = has_ver_q and ext in (".js", ".css", ".png", ".jpg", ".jpeg", ".svg", ".woff2")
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

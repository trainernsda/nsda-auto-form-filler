import io
import os
import re
import tempfile
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.keys import Keys
import streamlit as st
import base64
from PIL import Image, ImageOps
import threading
from concurrent.futures import ThreadPoolExecutor, wait as _futures_wait, FIRST_COMPLETED
try:
    from streamlit.runtime.scriptrunner import add_script_run_ctx, get_script_run_ctx
except Exception:
    try: from streamlit.scriptrunner import add_script_run_ctx, get_script_run_ctx
    except Exception: add_script_run_ctx = get_script_run_ctx = None

ICON_PATH = "my_icon.png"
try:
    _icon_img = Image.open(ICON_PATH).convert("RGBA")
except Exception:
    _icon_img = "👑"

st.set_page_config(page_title="NSDA Executive Auto-Filler", page_icon=_icon_img, layout="wide")

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&display=swap');
    header[data-testid="stHeader"] {
        background: transparent !important;
        backdrop-filter: none !important;
        border-bottom: none !important;
        box-shadow: none !important;
    }
    html, body, [class*="css"] { font-family: 'Plus Jakarta Sans', sans-serif; background-color: #030712; color: #f8fafc !important; }
    .stApp { background: radial-gradient(circle at 50% -20%, #2e1065 0%, #0f172a 50%, #020617 100%) !important; }
    .block-container { max-width: 950px !important; padding-top: 3.5rem !important; padding-bottom: 3rem !important; padding-left: 1rem !important; padding-right: 1rem !important; }
    .premium-card { position: relative; background: rgba(15, 23, 42, 0.75); border-radius: 24px; padding: 28px; margin-bottom: 28px; backdrop-filter: blur(20px); box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.7); border: 1px solid rgba(255, 255, 255, 0.15); overflow: hidden; }
    .main-title { font-size: 2.5rem; font-weight: 800; background: linear-gradient(135deg, #ffffff 10%, #a5b4fc 50%, #c084fc 100%); -webkit-background-clip: text; -webkit-text-fill-color: transparent; text-align: center; margin-top: 20px; margin-bottom: 8px; }
    .sub-title { color: #cbd5e1 !important; text-align: center; font-size: 1.05rem; margin-bottom: 30px; }
    .card-heading-light { font-size: 1.4rem; font-weight: 700; background: linear-gradient(135deg, #38bdf8 0%, #818cf8 50%, #e879f9 100%); -webkit-background-clip: text; -webkit-text-fill-color: transparent; margin-bottom: 16px; display: inline-block; }
    div.stButton > button { width: 100% !important; background: linear-gradient(135deg, #6366f1 0%, #3b82f6 50%, #2563eb 100%) !important; color: #ffffff !important; font-weight: 700 !important; padding: 16px 28px !important; border-radius: 16px !important; border: 1px solid rgba(255, 255, 255, 0.35) !important; box-shadow: 0 10px 25px -5px rgba(99, 102, 241, 0.5) !important; }
    .trainee-badge { background: linear-gradient(135deg, rgba(79, 70, 229, 0.3) 0%, rgba(147, 51, 234, 0.3) 100%); border: 1px solid rgba(165, 180, 252, 0.5); border-radius: 16px; padding: 16px 24px; color: #ffffff !important; font-weight: 700; text-align: center; font-size: 1.15rem; }
    .executive-footer { margin-top: 50px; padding: 24px; background: rgba(15, 23, 42, 0.75); border-radius: 20px; text-align: center; }
    .footer-name-link { font-size: 1.35rem; font-weight: 800; background: linear-gradient(135deg, #38bdf8 0%, #818cf8 50%, #e879f9 100%); -webkit-background-clip: text; -webkit-text-fill-color: transparent; text-decoration: none; }
</style>
""", unsafe_allow_html=True)

LOGIN_URL = "https://www.skillsportal.gov.bd/#/login?returnUrl=%2Fhome%2Fstp-operations%2Ftrainee%2Ftrainee-create"

DOC_ALIASES = { "photo": ["Photo", "Photo_File", "Trainee_Photo", "Picture"], "nid": ["NID_Copy", "NID_File", "NID_Photo", "NID_Document", "NID_Doc", "ID_Document", "ID_Copy"], "signature": ["Signature", "Signature_File", "Signature_Photo", "Sign"] }
DOC_LABELS = {"photo": "Photo", "nid": "NID/Birth Certificate/Passport", "signature": "Signature Photo"}
DOC_ORDER = ["photo", "nid", "signature"]
ALLOWED_UPLOAD_EXT = (".png", ".jpg", ".jpeg")
MAX_UPLOAD_BYTES = 3 * 1024 * 1024 - 60 * 1024
_UPLOAD_TMP_DIR = None

def _norm_key(s): return re.sub(r"[^a-z0-9]", "", str(s).lower())
def _find_doc_column(df, key):
    wanted = {_norm_key(a) for a in DOC_ALIASES[key]}
    for col in df.columns:
        if _norm_key(col) in wanted: return col
    return None

def extract_embedded_images(xlsx_bytes):
    result = {}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(xlsx_bytes))
        ws = wb.worksheets[0]
        headers = {}
        for c in ws[1]:
            if c.value is not None and str(c.value).strip(): headers[c.column - 1] = str(c.value).strip()
        for img in getattr(ws, "_images", []):
            try:
                a = img.anchor._from; row0, col0 = a.row, a.col; data = img._data(); fmt = (getattr(img, "format", None) or "png").lower()
            except Exception: continue
            col_name = headers.get(col0)
            if row0 < 1 or not col_name: continue
            result.setdefault(row0 - 1, {})[col_name] = (data, fmt)
    except Exception: pass
    return result

def _find_in_folder(folder, val):
    val = str(val).strip().strip('"').strip("'"); folder = (folder or "").strip().strip('"').strip("'")
    cands = []; cands.append(val if os.path.isabs(val) else os.path.join(folder, val) if folder else val)
    for c in cands:
        if os.path.isfile(c): return c
        for ext in ALLOWED_UPLOAD_EXT:
            if os.path.isfile(c + ext): return c + ext
    base_dir = os.path.dirname(cands[0]) if os.path.isabs(val) else (folder or os.getcwd())
    target = os.path.basename(val).lower(); target_stem = os.path.splitext(target)[0]
    try:
        for n in sorted(os.listdir(base_dir)):
            nl = n.lower()
            if nl == target or os.path.splitext(nl)[0] in (target, target_stem):
                p = os.path.join(base_dir, n)
                if os.path.isfile(p): return p
    except Exception: pass
    return None

def prepare_upload_file(data, ext, stem):
    global _UPLOAD_TMP_DIR
    if _UPLOAD_TMP_DIR is None or not os.path.isdir(_UPLOAD_TMP_DIR): _UPLOAD_TMP_DIR = tempfile.mkdtemp(prefix="nsda_upload_")
    ext = (ext or "").lower().lstrip(".")
    if ext in ("png", "jpg", "jpeg") and len(data) <= MAX_UPLOAD_BYTES:
        out = os.path.join(_UPLOAD_TMP_DIR, "%s.%s" % (stem, ext))
        with open(out, "wb") as f: f.write(data)
        return out
    from PIL import Image, ImageOps
    im = Image.open(io.BytesIO(data))
    try: im = ImageOps.exif_transpose(im)
    except Exception: pass
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA"); bg = Image.new("RGB", im.size, (255, 255, 255)); bg.paste(im, mask=im.split()[-1]); im = bg
    else: im = im.convert("RGB")
    quality, scale, buf = 92, 1.0, None
    for _ in range(40):
        w, h = im.size; cur = im if scale == 1.0 else im.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
        buf = io.BytesIO(); cur.save(buf, "JPEG", quality=quality, optimize=True)
        if buf.tell() <= MAX_UPLOAD_BYTES: break
        if quality > 60: quality -= 8
        else: scale *= 0.85
    if buf.tell() > MAX_UPLOAD_BYTES: raise RuntimeError("ছবি ৩MB-এর নিচে আনা যায়নি")
    out = os.path.join(_UPLOAD_TMP_DIR, "%s.jpg" % stem)
    with open(out, "wb") as f: f.write(buf.getvalue())
    return out

def _classify_upload_box(text):
    t = re.sub(r"\s+", " ", (text or "").lower())
    if "signature" in t: return "signature"
    if (re.search(r"\bnid\b", t) or "birth" in t or "passport" in t or "certificate" in t or "national id" in t): return "nid"
    if "photo" in t: return "photo"
    return None

def _map_file_inputs(driver):
    inputs = driver.find_elements(By.CSS_SELECTOR, "input[type='file']")
    levels = driver.execute_script("""return Array.from(document.querySelectorAll('input[type=file]')).map(function(inp) { var node = inp, out = []; for (var i = 0; i < 8 && node.parentElement; i++) { node = node.parentElement; if (node.querySelectorAll('input[type=file]').length !== 1) break; var t = (node.innerText || node.textContent || '').trim().toLowerCase(); if (t) out.push(t); } return out; });""") or []
    mapping = {}
    for pos, texts in enumerate(levels):
        for txt in texts:
            key = _classify_upload_box(txt)
            if key:
                if key not in mapping: mapping[key] = pos
                break
    used = set(mapping.values()); unused = [p for p in range(len(inputs)) if p not in used]; missing = [k for k in DOC_ORDER if k not in mapping]
    if missing:
        if len(missing) == 1 and unused:
            k = missing[0]
            if k == "nid" and "photo" in mapping and "signature" in mapping:
                between = [p for p in unused if mapping["photo"] < p < mapping["signature"]]
                if between: mapping[k] = between[0]
            if k not in mapping and len(unused) == 1: mapping[k] = unused[0]
        elif len(inputs) == len(DOC_ORDER):
            for pos, key in enumerate(DOC_ORDER):
                if key not in mapping and pos not in set(mapping.values()): mapping[key] = pos
    return inputs, mapping

def _upload_state(driver, pos):
    return driver.execute_script("""var inp = document.querySelectorAll('input[type=file]')[arguments[0]]; var node = inp, box = null; for (var i = 0; i < 7 && node && node.parentElement; i++) { node = node.parentElement; if (node.querySelectorAll('input[type=file]').length !== 1) break; box = node; } if (!box) return {items: 0, uploading: 0, error: 0, done: 0, text: ''}; return { items: box.querySelectorAll('.ant-upload-list-item').length, uploading: box.querySelectorAll('.ant-upload-list-item-uploading').length, error: box.querySelectorAll('.ant-upload-list-item-error').length, done: box.querySelectorAll('.ant-upload-list-item-done').length, text: (box.innerText || '').toLowerCase() };""", pos) or {}

def _send_file(driver, inp, path, pos):
    before = _upload_state(driver, pos)
    driver.execute_script("var e=arguments[0]; e.removeAttribute('hidden'); e.style.display='block'; e.style.visibility='visible'; e.style.opacity='1'; e.style.width='1px'; e.style.height='1px';", inp)
    inp.send_keys(os.path.abspath(path))
    base = os.path.basename(path).lower(); end = time.time() + 15; time.sleep(0.5)
    while time.time() < end:
        s = _upload_state(driver, pos)
        if s.get("error", 0) > 0: return "error"
        if s.get("uploading", 0) == 0 and (s.get("items", 0) > before.get("items", 0) or s.get("done", 0) > before.get("done", 0) or base in s.get("text", "")): return "ok"
        time.sleep(0.4)
    return "unconfirmed"

def upload_documents(driver, row, idx, df, folder, embedded):
    msgs, jobs, any_col = [], [], False
    for key in DOC_ORDER:
        col = _find_doc_column(df, key); label = DOC_LABELS[key]
        if col is None: continue
        any_col = True; emb = (embedded or {}).get(idx, {}).get(col)
        if emb: data, ext = emb[0], "." + (emb[1] or "png")
        else:
            val = row.get(col)
            if pd.isna(val) or str(val).strip() == "" or str(val).strip().lower() in ("nan", "none", "null"): msgs.append("%s: Excel-এ ফাইল/ছবি নেই" % label); continue
            path = _find_in_folder(folder, val)
            if not path: msgs.append("%s: ফাইল পাওয়া যায়নি ('%s')" % (label, val)); continue
            with open(path, "rb") as f: data = f.read()
            ext = os.path.splitext(path)[1]
        try: jobs.append((key, label, prepare_upload_file(data, ext, "%s_%d" % (key, idx + 1))))
        except Exception as e: msgs.append("%s: ফাইল প্রস্তুত করা যায়নি (%s)" % (label, e))
    if not any_col: return ["Excel-এ Photo / NID_Copy / Signature কলাম পাওয়া যায়নি"]
    if not jobs: return msgs
    try: WebDriverWait(driver, 6).until(lambda d: d.find_elements(By.CSS_SELECTOR, "input[type='file']"))
    except Exception: return msgs + ["পেজে আপলোডের ঘর পাওয়া যায়নি"]
    for key, label, up in jobs:
        res = None
        for attempt in range(5):
            try:
                inputs, mapping = _map_file_inputs(driver); pos = mapping.get(key)
                if pos is None or pos >= len(inputs): res = "no_box"; time.sleep(0.8); continue
                try: driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inputs[pos].find_element(By.XPATH, "./.."))
                except Exception: pass
                res = _send_file(driver, inputs[pos], up, pos)
            except Exception as e: res = "exception: %r" % (e,); time.sleep(0.8); continue
            if res in ("ok", "unconfirmed"): break
            time.sleep(0.8)
        if res == "no_box": msgs.append("%s: পেজে এর আপলোড ঘর চেনা যায়নি" % label)
        elif res == "error": msgs.append("%s: পোর্টাল আপলোডে ত্রুটি দেখিয়েছে" % label)
        elif res == "unconfirmed": msgs.append("%s: ফাইল পাঠানো হয়েছে কিন্তু নিশ্চিত হওয়া যায়নি" % label)
        elif res != "ok": msgs.append("%s: আপলোড ব্যর্থ (%s)" % (label, res))
    return msgs

import logging
ADDR_WAIT_TIMEOUT = float(os.environ.get("NSDA_ADDR_TIMEOUT", "30"))
ADDR_OPTION_WAIT = float(os.environ.get("NSDA_ADDR_OPTION_WAIT", "6"))
ADDR_POLL = float(os.environ.get("NSDA_ADDR_POLL", "0.25"))
ADDR_COMMIT_WAIT = float(os.environ.get("NSDA_ADDR_COMMIT_WAIT", "1.0"))
ADDR_MAX_PASSES = 2
ADDR_PERM_CONTROLS = ("permanentDivision", "permanentDistrict", "permanentUpazilla", "permanentAddress")
ADDR_PRES_CONTROLS = ("presentDivision", "presentDistrict", "presentUpazilla", "presentAddress")
ADDR_PERM_COLUMNS = (("Division_Perm",), ("District_Perm",), ("Upazilla_Perm",), ("Address_Perm",))
ADDR_PRES_COLUMNS = (("Division_Pres",), ("District_Pres",), ("Upazilla_Pres",), ("Address_Pres",))
ADDR_FIELD_NAMES = ("Division", "District", "Upazila", "Address")
SAME_AS_PERM_XPATH = "//button[@type='button' and contains(concat(' ', normalize-space(@class), ' '), ' btn-info ') and contains(concat(' ', normalize-space(@class), ' '), ' cari ') and normalize-space(.)='Same as Permanent']"
_addr_log = logging.getLogger("nsda.address")
if not _addr_log.handlers:
    _addr_log.setLevel(logging.INFO)
    try:
        _h = logging.FileHandler("address_debug.txt", encoding="utf-8")
        _h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        _addr_log.addHandler(_h)
    except Exception: _addr_log.addHandler(logging.NullHandler())

def _addr_clean(v):
    if v is None: return None
    try:
        if pd.isna(v): return None
    except Exception: pass
    s = str(v).strip(); return s if s and s.lower() not in ("nan", "none", "null") else None

def _norm_ws(s): return re.sub(r"[\s\u00a0\u200b\u200c\u200d\ufeff]+", " ", s).strip()
def _addr_wanted(row, columns):
    out = []
    for names in columns:
        val = None
        for n in names:
            try: val = _addr_clean(row.get(n))
            except Exception: val = None
            if val is not None: break
        out.append(val)
    return tuple(_norm_ws(v) if (i < 3 and v) else v for i, v in enumerate(out))

def _xpath_literal(s):
    if "'" not in s: return "'" + s + "'"
    if '"' not in s: return '"' + s + '"'
    return "concat(" + ", \"'\", ".join("'" + p + "'" for p in s.split("'")) + ")"

_JS_SELECT_STATE = """var el = document.querySelector("nz-select[formcontrolname='" + arguments[0] + "']"); if (!el) return null; var item = el.querySelector('.ant-select-selection-item'); var txt = item ? ((item.textContent || item.getAttribute('title') || '')) : ''; return {text: txt.replace(/[\\s\\u00a0\\u200b-\\u200d\\ufeff]+/g, ' ').trim(), disabled: el.classList.contains('ant-select-disabled')};"""
_JS_TEXT_STATE = """var root = document.querySelector("[formcontrolname='" + arguments[0] + "']"); if (!root) return null; var el = root.matches('input,textarea') ? root : (root.querySelector('input') || root.querySelector('textarea')); if (!el) return null; return {value: el.value || '', disabled: !!(el.disabled || el.readOnly)};"""
_JS_TEXT_WRITE = """var root = document.querySelector("[formcontrolname='" + arguments[0] + "']"); if (!root) return false; var el = root.matches('input,textarea') ? root : (root.querySelector('input') || root.querySelector('textarea')); if (!el) return false; el.focus(); el.value = arguments[1]; ['input', 'change', 'blur'].forEach(function(t){ el.dispatchEvent(new Event(t, {bubbles: true})); }); return true;"""
_JS_LIST_SCROLL = """var vp = document.querySelector('.ant-select-dropdown:not(.ant-select-dropdown-hidden) cdk-virtual-scroll-viewport'); if (!vp) return 'none'; if (arguments[0] === 'top') { vp.scrollTop = 0; return 'ok'; } var before = vp.scrollTop; vp.scrollTop = before + Math.max(vp.clientHeight * 0.8, 40); return vp.scrollTop === before ? 'end' : 'ok';"""
_JS_LIST_TEXTS = """var out = []; document.querySelectorAll('.ant-select-dropdown:not(.ant-select-dropdown-hidden) .ant-select-item-option-content').forEach(function(e){ out.push((e.textContent || '').trim()); }); return out;"""
_JS_DROPDOWN_HTML = """var d = document.querySelector('.ant-select-dropdown:not(.ant-select-dropdown-hidden)') || document.querySelector('.cdk-overlay-container'); return d ? d.outerHTML.slice(0, 1500) : 'no dropdown element in DOM';"""
_JS_OPT_CLICK = """var el = arguments[0]; var host = (el.closest && el.closest('nz-option-item')) || el; ['mousedown', 'mouseup', 'click'].forEach(function(t){ host.dispatchEvent(new MouseEvent(t, {bubbles: true, cancelable: true, view: window})); }); return true;"""
_JS_ACTIVE_OPTION = """var a = document.querySelector('.ant-select-dropdown:not(.ant-select-dropdown-hidden) .ant-select-item-option-active .ant-select-item-option-content'); return a ? a.textContent.replace(/[\\s\\u00a0\\u200b-\\u200d\\ufeff]+/g, ' ').trim() : null;"""

def _read_select(driver, name):
    try: return driver.execute_script(_JS_SELECT_STATE, name)
    except Exception: return None
def _read_text(driver, name):
    try: return driver.execute_script(_JS_TEXT_STATE, name)
    except Exception: return None
def _write_text(driver, name, value):
    try: return bool(driver.execute_script(_JS_TEXT_WRITE, name, value))
    except Exception: return False
def _close_dropdown(driver):
    try: driver.switch_to.active_element.send_keys(Keys.ESCAPE)
    except Exception: pass

def _pick_by_keyboard(driver, sel, wanted):
    try:
        if not driver.execute_script(_JS_LIST_TEXTS): sel.click(); time.sleep(ADDR_POLL)
        inp = sel.find_element(By.CSS_SELECTOR, "input.ant-select-selection-search-input")
        _clear_search(inp)
        try: inp.send_keys(wanted)
        except Exception: pass
        for _ in range(60):
            if driver.execute_script(_JS_ACTIVE_OPTION) == wanted: inp.send_keys(Keys.ENTER); return True
            inp.send_keys(Keys.ARROW_DOWN); time.sleep(ADDR_POLL)
    except Exception: pass
    return False

_JS_OPT_RECT = """var r = arguments[0].getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top), Math.round(r.width), Math.round(r.height)];"""
_JS_SELECT_HTML = """var el = document.querySelector("nz-select[formcontrolname='" + arguments[0] + "']"); return el ? el.outerHTML.slice(0, 1200) : 'nz-select not found';"""
_JS_OPEN_DROPDOWNS = "return document.querySelectorAll('.ant-select-dropdown:not(.ant-select-dropdown-hidden)').length;"
_JS_FIND_OPTION = """var want = arguments[0]; var norm = function(s){ return (s || '').replace(/[\\s\\u00a0\\u200b-\\u200d\\ufeff]+/g, ' ').trim(); }; var nodes = document.querySelectorAll('.ant-select-dropdown:not(.ant-select-dropdown-hidden) .ant-select-item-option-content'); for (var i = 0; i < nodes.length; i++) { if (norm(nodes[i].textContent) === want) return nodes[i]; } return null;"""

def _find_option(driver, wanted):
    try: el = driver.execute_script(_JS_FIND_OPTION, wanted)
    except Exception: el = None
    return [el] if el is not None else []

def _dropdown_is_open(driver):
    try: return bool(driver.execute_script(_JS_OPEN_DROPDOWNS))
    except Exception: return False
def _wait_dropdown_open(driver, wait):
    end = time.time() + wait
    while True:
        if _dropdown_is_open(driver): return True
        if time.time() >= end: return False
        time.sleep(0.1)
def _clear_search(inp):
    try:
        if inp.get_attribute("value"): inp.send_keys(Keys.CONTROL, "a"); inp.send_keys(Keys.DELETE)
    except Exception: pass
def _wait_option_stable(driver, wanted, timeout=2.5):
    end = time.time() + timeout; last = None
    while time.time() < end:
        try:
            found = _find_option(driver, wanted)
            if found:
                r = driver.execute_script(_JS_OPT_RECT, found[0])
                if r and r[2] > 0 and r[3] > 0 and r == last: return found[0]
                last = r
            else: last = None
        except Exception: last = None
        time.sleep(0.12)
    return None

def _commit_option(driver, sel, name, wanted, errors):
    from selenium.webdriver.common.action_chains import ActionChains
    methods = (("click", lambda el: el.click()), ("actions-click", lambda el: ActionChains(driver).move_to_element(el).pause(0.15).click().perform()), ("js-click", lambda el: driver.execute_script(_JS_OPT_CLICK, el)))
    for label, action in methods:
        cur = _read_select(driver, name)
        if cur and cur.get("text") == wanted: return True
        if not _dropdown_is_open(driver):
            try: sel.click()
            except Exception as e: errors.append("%s: could not re-open dropdown: %r" % (label, e)); continue
            if not _wait_dropdown_open(driver, 2): errors.append("%s: dropdown did not re-open" % label); continue
        el = _wait_option_stable(driver, wanted)
        if el is None: errors.append("%s: option not visible/stable in the open list" % label); continue
        try: action(el)
        except Exception as e: errors.append("%s: %r" % (label, e)); continue
        if _wait_select_value(driver, name, wanted, ADDR_COMMIT_WAIT): return True
        errors.append("%s: no effect" % label)
    if _pick_by_keyboard(driver, sel, wanted):
        if _wait_select_value(driver, name, wanted, ADDR_COMMIT_WAIT): return True
        errors.append("keyboard: Enter pressed but value not set")
    else: errors.append("keyboard: could not activate the option")
    try: _addr_log.error("%s: selection of %r failed. nz-select HTML: %s | dropdown HTML: %s", name, wanted, driver.execute_script(_JS_SELECT_HTML, name), driver.execute_script(_JS_DROPDOWN_HTML))
    except Exception: pass
    return False

def _open_and_pick(driver, name, wanted, wait):
    try:
        sel = driver.find_element(By.XPATH, "//nz-select[@formcontrolname=%s]" % _xpath_literal(name))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", sel); sel.click()
        if not _wait_dropdown_open(driver, 1.5):
            sel.click()
            if not _wait_dropdown_open(driver, 2.5): return "error", "dropdown did not open after clicking the nz-select"
    except Exception as e: return "error", "could not open dropdown: %r" % (e,)
    try: _clear_search(sel.find_element(By.CSS_SELECTOR, "input.ant-select-selection-search-input"))
    except Exception: pass
    start = time.time(); deadline = start + wait; seen, typed = [], False
    while True:
        found = _find_option(driver, wanted)
        if found:
            errs = []
            if _commit_option(driver, sel, name, wanted, errs): return "picked", ""
            return "error", "option %r was found but selecting it had no effect: %s" % (wanted, "; ".join(errs))
        if not typed and time.time() - start >= min(1.5, wait / 2.0):
            typed = True
            try:
                inp = sel.find_element(By.CSS_SELECTOR, "input.ant-select-selection-search-input")
                _clear_search(inp); inp.send_keys(wanted)
            except Exception: pass
        try:
            lst = driver.execute_script(_JS_LIST_TEXTS) or []
            if lst and (not typed or not seen): seen = lst
            if not typed and driver.execute_script(_JS_LIST_SCROLL, "down") == "end": driver.execute_script(_JS_LIST_SCROLL, "top")
        except Exception: pass
        if time.time() >= deadline: break
        time.sleep(ADDR_POLL)
    try: _addr_log.error("%s: dropdown DOM when option %r was not selectable: %s", name, wanted, driver.execute_script(_JS_DROPDOWN_HTML))
    except Exception: pass
    return "no_option", "option %r not found; options seen: %s" % (wanted, (seen[:12] if seen else "none/still loading"))

def _wait_select_value(driver, name, wanted, wait):
    deadline = time.time() + wait
    while True:
        s = _read_select(driver, name)
        if s and s.get("text") == wanted: return True
        if time.time() >= deadline: return False
        time.sleep(ADDR_POLL)

ADDR_UPAZILA_IDS = {"permanentUpazilla": "permanent_upazila_id", "presentUpazilla": "present_upazila_id"}
ADDR_UPAZILA_SETTLE = float(os.environ.get("NSDA_ADDR_UPAZILA_SETTLE", "1.0"))
_JS_UPAZILA_STATE = """var el = document.getElementById(arguments[0]); if (!el) return null; if (el.tagName !== 'SELECT') return {tag: el.tagName}; var ph = function(o){ return o.value === '' || /^\\s*(select|choose|--)/i.test(o.text || ''); }; var opts = []; for (var i = 0; i < el.options.length; i++) { var o = el.options[i]; if (!ph(o)) opts.push((o.text || '').trim()); } var cur = el.selectedIndex >= 0 ? el.options[el.selectedIndex] : null; return {tag: 'SELECT', disabled: !!el.disabled, options: opts, selected: (cur && !ph(cur)) ? (cur.text || '').trim() : ''};"""
_JS_UPAZILA_PICK = """var el = document.getElementById(arguments[0]); if (!el || el.tagName !== 'SELECT') return false; var ph = function(o){ return o.value === '' || /^\\s*(select|choose|--)/i.test(o.text || ''); }; var hit = null; for (var i = 0; i < el.options.length; i++) { if (!ph(el.options[i]) && (el.options[i].text || '').trim() === arguments[1]) { hit = el.options[i]; break; } } if (!hit) return false; el.value = hit.value; ['input', 'change'].forEach(function(t){ el.dispatchEvent(new Event(t, {bubbles: true})); }); if (window.jQuery) { try { window.jQuery(el).trigger('change'); } catch (e) {} } return true;"""
ADDR_NATIVE_HINT = {"permanentDivision": ("permanent_division_id", "permanent", "division"), "permanentDistrict": ("permanent_district_id", "permanent", "district"), "presentDivision": ("present_division_id", "present", "division"), "presentDistrict": ("present_district_id", "present", "district"), "permanentUpazilla": ("permanent_upazila_id", "permanent", "upazil"), "presentUpazilla": ("present_upazila_id", "present", "upazil")}
_JS_NATIVE_ID = """var el = document.getElementById(arguments[0]); if (el && el.tagName === 'SELECT') return el.id; var all = document.querySelectorAll('select[id]'); for (var i = 0; i < all.length; i++) { var s = all[i].id.toLowerCase(); if (s.indexOf(arguments[1]) === 0 && s.indexOf(arguments[2]) !== -1) return all[i].id; } return null;"""
_JS_DUMP_SELECTS = """var out = []; document.querySelectorAll('select, nz-select, ng-select, [role=combobox]').forEach(function(e){ var s = e.tagName.toLowerCase() + (e.id ? '#' + e.id : ''); ['name', 'formcontrolname'].forEach(function(a){ if (e.getAttribute(a)) s += '[' + a + '=' + e.getAttribute(a) + ']'; }); out.push(s); }); return out.slice(0, 40);"""

def _native_id(driver, ctrl):
    hint = ADDR_NATIVE_HINT.get(ctrl)
    if not hint: return None
    try: return driver.execute_script(_JS_NATIVE_ID, *hint)
    except Exception: return None
def _dump_selects(driver):
    try: return driver.execute_script(_JS_DUMP_SELECTS)
    except Exception: return "unavailable"
def _read_dd(driver, ctrl):
    nid = _native_id(driver, ctrl)
    if nid: s = _read_upazila(driver, nid); return s["selected"] if s and s.get("selected") else None
    s = _read_select(driver, ctrl); return s["text"].strip() if s and s.get("text") else None
def _read_upazila(driver, css_id):
    try: return driver.execute_script(_JS_UPAZILA_STATE, css_id)
    except Exception: return None

def select_native_verified(driver, css_id, wanted, label, problems, parent_control=None, parent_wanted=None, timeout=None):
    timeout = ADDR_WAIT_TIMEOUT if timeout is None else timeout; deadline = time.time() + timeout; reason = "not attempted"; last_sig, stable_since = None, time.time()
    while time.time() < deadline:
        d = _read_dd(driver, parent_control) if parent_control else parent_wanted
        if d != parent_wanted: reason = "parent dropdown is %r, expected %r - not touched" % (d, parent_wanted); last_sig = None
        else:
            s = _read_upazila(driver, css_id)
            if s is None: reason = "element #%s not found on the page" % css_id
            elif s.get("tag") != "SELECT": reason = "#%s is a <%s>, not a native <select>; cannot handle it" % (css_id, s.get("tag"))
            elif s.get("disabled"): reason = "dropdown is disabled"
            elif not s.get("options"): reason = "options not loaded yet"; last_sig = None
            else:
                sig = tuple(s["options"])
                if sig != last_sig: last_sig, stable_since = sig, time.time()
                if time.time() - stable_since < ADDR_UPAZILA_SETTLE: reason = "options still changing (%d so far)" % len(sig)
                else:
                    n = sig.count(wanted)
                    if n == 0: reason = "option %r not found among %d options: %s" % (wanted, len(sig), list(sig[:15]))
                    elif n > 1: reason = "option %r appears %d times - ambiguous, refusing to guess" % (wanted, n); break
                    elif s.get("selected") == wanted: return True
                    else:
                        _read = None
                        try: driver.execute_script(_JS_UPAZILA_PICK, css_id, wanted)
                        except Exception as e: reason = "selecting option failed: %r" % (e,)
                        end = time.time() + min(3.0, max(deadline - time.time(), 0.5))
                        while time.time() < end:
                            _read = _read_upazila(driver, css_id)
                            if _read and _read.get("selected") == wanted: return True
                            time.sleep(ADDR_POLL)
                        reason = "option selected but field reads back %r (expected %r)" % ((_read or {}).get("selected"), wanted)
                        last_sig = None
        time.sleep(ADDR_POLL)
    msg = "%s: could not set %r within %ss - %s" % (label, wanted, timeout, reason)
    _addr_log.error(msg); problems.append(msg); return False

def select_dropdown_verified(driver, name, wanted, label, problems, timeout=None, parent_control=None, parent_wanted=None):
    timeout = ADDR_WAIT_TIMEOUT if timeout is None else timeout; deadline = time.time() + timeout; reason = "not attempted"
    while time.time() < deadline:
        if parent_control is not None:
            d = _read_dd(driver, parent_control)
            if d != parent_wanted: reason = "parent dropdown is %r, expected %r - not touched" % (d, parent_wanted); time.sleep(ADDR_POLL); continue
        s = _read_select(driver, name)
        if s is None: reason = "dropdown element '%s' not found on the page" % name
        elif s.get("disabled"): reason = "dropdown is disabled"
        elif s.get("text") == wanted: return True
        else:
            remaining = max(deadline - time.time(), 0.5)
            res, detail = _open_and_pick(driver, name, wanted, min(ADDR_OPTION_WAIT, remaining))
            if res == "picked":
                if _wait_select_value(driver, name, wanted, min(3.0, max(deadline - time.time(), 0.5))): return True
                after = _read_select(driver, name); reason = "option clicked but field reads back %r (expected %r)" % ((after or {}).get("text"), wanted)
            else: reason = detail
            _close_dropdown(driver)
        time.sleep(ADDR_POLL)
    if "not found on the page" in reason: reason += "; select-like elements on page: %s" % _dump_selects(driver)
    msg = "%s: could not set %r within %ss - %s" % (label, wanted, timeout, reason)
    _addr_log.error(msg); problems.append(msg); return False

def fill_text_verified(driver, name, wanted, label, problems, timeout=None):
    timeout = ADDR_WAIT_TIMEOUT if timeout is None else timeout; deadline = time.time() + timeout; reason = "not attempted"
    while time.time() < deadline:
        s = _read_text(driver, name)
        if s is None: reason = "input element '%s' not found on the page" % name
        elif s.get("disabled"): reason = "input is disabled/read-only"
        else:
            if (s.get("value") or "").strip() != wanted:
                _write_text(driver, name, wanted); time.sleep(ADDR_POLL); s = _read_text(driver, name) or {}
            if (s.get("value") or "").strip() == wanted: return True
            reason = "field reads back %r (expected %r)" % (s.get("value"), wanted)
        time.sleep(ADDR_POLL)
    msg = "%s: could not set %r within %ss - %s" % (label, wanted, timeout, reason)
    _addr_log.error(msg); problems.append(msg); return False

def read_address_block(driver, controls):
    out = []
    for i, ctrl in enumerate(controls):
        if i < 3: out.append(_read_dd(driver, ctrl))
        else:
            s = _read_text(driver, ctrl); out.append(s["value"].strip() if s and (s.get("value") or "").strip() else None)
    return tuple(out)

def fill_address_block(driver, kind, controls, wanted, problems):
    all_ok = False; read_back = (None,) * 4
    for attempt in range(ADDR_MAX_PASSES):
        local = []; chain_ok = True
        for i, (ctrl, val) in enumerate(zip(controls, wanted)):
            label = "%s %s" % (kind, ADDR_FIELD_NAMES[i])
            if val is None:
                msg = "%s: Excel value is missing - field left unfilled" % label; _addr_log.error(msg); local.append(msg)
                if i < 3: chain_ok = False
                continue
            if i in (1, 2) and not chain_ok:
                msg = "%s: skipped because the previous dropdown was not verified" % label; _addr_log.error(msg); local.append(msg); continue
            nid = _native_id(driver, ctrl) if i < 3 else None
            if nid:
                if not select_native_verified(driver, nid, val, label, local, controls[i - 1] if i else None, wanted[i - 1] if i else None): chain_ok = False
            elif i < 3:
                if not select_dropdown_verified(driver, ctrl, val, label, local, parent_control=(controls[i - 1] if i else None), parent_wanted=(wanted[i - 1] if i else None)): chain_ok = False
            else: fill_text_verified(driver, ctrl, val, label, local)
        read_back = read_address_block(driver, controls)
        all_ok = all(w is not None and r == w for w, r in zip(wanted, read_back))
        if all_ok: return True, read_back
        late_reset = not local
        if late_reset and attempt + 1 < ADDR_MAX_PASSES:
            _addr_log.warning("%s: values changed after filling %r -> %r; re-filling once", kind, wanted, read_back); continue
        if late_reset:
            for i, (w, r) in enumerate(zip(wanted, read_back)):
                if r != w: local.append("%s %s: final read-back %r does not match expected %r" % (kind, ADDR_FIELD_NAMES[i], r, w))
        problems.extend(local); return False, read_back
    return all_ok, read_back

_JS_PWD_FIND = """var el = document.querySelector("nz-select[formcontrolname='pwdDetails']") || document.querySelector("[formcontrolname='pwdDetails']"); if (!el) { var kw = 'type of disability'; var labels = document.querySelectorAll('label, .ant-form-item-label, nz-form-label'); for (var i = 0; i < labels.length && !el; i++) { var t = (labels[i].textContent || '').replace(/\\s+/g, ' ').trim().toLowerCase(); if (!t || t.indexOf(kw) === -1 || t.length > kw.length + 30) continue; var node = labels[i]; for (var d = 0; d < 6 && node.parentElement && !el; d++) { node = node.parentElement; el = node.querySelector('nz-select, select, input:not([type=file]):not([type=hidden]), textarea'); } } } if (!el) return null; var inner = el.matches('nz-select, select, input, textarea') ? el : (el.querySelector('nz-select') || el.querySelector('select') || el.querySelector('input') || el.querySelector('textarea') || el); return {tag: inner.tagName.toLowerCase(), id: inner.id || '', fc: inner.getAttribute('formcontrolname') || el.getAttribute('formcontrolname') || '', visible: !!(inner.offsetParent || inner.getClientRects().length)};"""

def fill_pwd_disability(driver, value, problems, timeout=None):
    label = "PWD If 'Yes' Type of Disability"; value = _addr_clean(value); value = _norm_ws(value) if value else value
    if value is None: problems.append("%s: Excel value missing" % label); return False
    timeout = ADDR_WAIT_TIMEOUT if timeout is None else timeout; deadline = time.time() + timeout; info = None
    while time.time() < deadline:
        try: info = driver.execute_script(_JS_PWD_FIND)
        except Exception: info = None
        if info and info.get("visible"): break
        time.sleep(ADDR_POLL)
    else: problems.append("%s: field did not become visible within %ss" % (label, timeout)); return False
    tag, fc, eid = info.get("tag"), info.get("fc"), info.get("id"); remaining = max(deadline - time.time(), 5.0)
    if tag == "nz-select" and fc: return select_dropdown_verified(driver, fc, value, label, problems, timeout=remaining)
    if tag == "select" and eid: return select_native_verified(driver, eid, value, label, problems, timeout=remaining)
    if tag in ("input", "textarea") and fc: return fill_text_verified(driver, fc, value, label, problems, timeout=remaining)
    problems.append("%s: unsupported element <%s>" % (label, tag)); return False

def addresses_match(perm, pres):
    if len(perm) != 4 or len(pres) != 4: return False
    for a, b in zip(perm, pres):
        if a is None or b is None: return False
        a, b = a.strip(), b.strip()
        if not a or not b or a != b: return False
    return True

def _click_same_as_permanent(driver, timeout):
    deadline = time.time() + timeout
    while True:
        try: btns = [b for b in driver.find_elements(By.XPATH, SAME_AS_PERM_XPATH) if b.is_displayed()]
        except Exception: btns = []
        if btns:
            try: driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btns[0]); btns[0].click(); return True
            except Exception as e: _addr_log.error("Same as Permanent: click failed: %r", e)
        if time.time() >= deadline: return False
        time.sleep(ADDR_POLL)

def handle_same_as_permanent(driver, perm_ok, perm_read, pres_ok, pres_read, pres_wanted, problems, warnings):
    if not (perm_ok and pres_ok): return False
    if not addresses_match(perm_read, pres_read): return False
    if not _click_same_as_permanent(driver, min(ADDR_WAIT_TIMEOUT, 10)):
        warnings.append("Same as Permanent: button not found/clickable"); return False
    deadline = time.time() + ADDR_WAIT_TIMEOUT; after = read_address_block(driver, ADDR_PRES_CONTROLS)
    while after != tuple(perm_read) and time.time() < deadline:
        time.sleep(ADDR_POLL); after = read_address_block(driver, ADDR_PRES_CONTROLS)
    if after == tuple(perm_read): return True
    fixed, fixed_read = fill_address_block(driver, "Present", ADDR_PRES_CONTROLS, tuple(pres_wanted), problems)
    if fixed and fixed_read == tuple(perm_read):
        warnings.append("Same as Permanent copied wrong values; Present was re-filled and verified"); return True
    problems.append("Present address does not match Permanent after 'Same as Permanent'"); return False

st.markdown("<h1 class='main-title'>✨ NSDA Executive Smart Auto-Filler</h1>", unsafe_allow_html=True)
st.markdown("<p class='sub-title'>Next-Gen Automated Student Registration System • Executive Edition</p>", unsafe_allow_html=True)

st.markdown("<div class='premium-card'>", unsafe_allow_html=True)
st.markdown("<div class='card-heading-light'>🔢 Serial Range Selection</div>", unsafe_allow_html=True)
col1, col2 = st.columns(2)
with col1: start_serial = st.number_input("Starting Serial", min_value=1, value=1, step=1)
with col2: end_serial = st.number_input("Ending Serial (Optional - 0 means Last)", min_value=0, value=0, step=1)
st.markdown("</div>", unsafe_allow_html=True)

st.markdown("<div class='premium-card'>", unsafe_allow_html=True)
st.markdown("<div class='card-heading-light'>📁 Upload Trainee Database</div>", unsafe_allow_html=True)
uploaded_file = st.file_uploader("Select your Excel database (.xlsx)", type=["xlsx", "xls"], label_visibility="collapsed")
st.markdown("</div>", unsafe_allow_html=True)

if uploaded_file is not None:
    file_name = uploaded_file.name
    
    if "df" not in st.session_state or st.session_state.get("file_name") != file_name:
        st.session_state.df = pd.read_excel(uploaded_file, dtype=str)
        st.session_state.embedded = extract_embedded_images(uploaded_file.getvalue())
        st.session_state.file_name = file_name
        st.session_state.currentIndex = start_serial - 1 

    df = st.session_state.df
    total_rows = len(df)
    actual_end = total_rows if end_serial == 0 or end_serial > total_rows else end_serial

    st.markdown(f"<div class='trainee-badge'>📊 Total Database: {total_rows} Records</div><br>", unsafe_allow_html=True)

    st.markdown("<div class='premium-card'>", unsafe_allow_html=True)
    st.markdown("<div class='card-heading-light'>📎 Documents Auto-Upload</div>", unsafe_allow_html=True)
    st.checkbox("Photo, NID/Birth Certificate/Passport ও Signature স্বয়ংক্রিয়ভাবে আপলোড হবে", value=True, key="auto_upload_docs")
    st.text_input("ছবির ফোল্ডার", key="docs_folder", placeholder=r"যেমন: D:\NSDA\Batch1\Documents")
    st.markdown("</div>", unsafe_allow_html=True)

    if "driver" not in st.session_state:
        st.markdown("<div class='premium-card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-heading-light'>🌐 Portal Authentication & Browser Initialization</div>", unsafe_allow_html=True)
        if st.button("🚀 NSDA Portal Log In"):
            try:
                _chrome_opts = webdriver.ChromeOptions()
                for _flag in ("--disable-background-timer-throttling", "--disable-renderer-backgrounding", "--disable-backgrounding-occluded-windows", "--disable-features=CalculateNativeWinOcclusion"): _chrome_opts.add_argument(_flag)  # একসাথে অনেক উইন্ডো চললে ব্যাকগ্রাউন্ড উইন্ডো যেন ধীর/স্থির না হয়
                driver = webdriver.Chrome(options=_chrome_opts)
                driver.maximize_window()
                driver.get(LOGIN_URL)
                st.session_state.driver = driver
                st.success("✨ Browser opened successfully! Please log in manually on the portal.")
                st.rerun()
            except Exception as e: st.error(f"Browser initialization error: {e}")
        st.markdown("</div>", unsafe_allow_html=True)

    def select_nz_dropdown(driver, control_name, option_text):
        if pd.isna(option_text) or str(option_text).strip() == "" or str(option_text).lower() in ["nan", "none", "null"]: return
        opt_str = str(option_text).strip()
        try:
            select_elem = WebDriverWait(driver, 3).until(EC.element_to_be_clickable((By.XPATH, f"//nz-select[@formcontrolname='{control_name}']")))
            select_elem.click(); time.sleep(0.4)
            option_elem = WebDriverWait(driver, 3).until(EC.element_to_be_clickable((By.XPATH, f"//nz-option-item[.//div[normalize-space()='{opt_str}']] | //div[contains(@class, 'ant-select-item-option-content') and normalize-space()='{opt_str}']")))
            option_elem.click(); time.sleep(0.3)
        except: pass

    def js_fill(driver, control_name, value):
        if pd.isna(value) or str(value).strip() == "" or str(value).lower() in ["nan", "none", "null"]: return
        val_str = str(value).strip()
        try:
            driver.execute_script(f"""var elem = document.querySelector("[formcontrolname='{control_name}'] input") || document.querySelector("[formcontrolname='{control_name}'] textarea") || document.querySelector("[formcontrolname='{control_name}']"); if (elem) {{ elem.focus(); elem.value = arguments[0]; elem.dispatchEvent(new Event('input', {{ bubbles: true }})); elem.dispatchEvent(new Event('change', {{ bubbles: true }})); elem.dispatchEvent(new Event('blur', {{ bubbles: true }})); return true; }} return false;""", val_str)
        except: pass

    def extract_year_month_day(date_val):
        if pd.isna(date_val) or str(date_val).strip() == "" or str(date_val).lower() in ["nan", "none", "null"]: return None
        raw_str = str(date_val).strip().split()[0]
        month_map = {'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6, 'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12}
        parts = re.split(r'[-/\.\s]+', raw_str)
        if len(parts) == 3:
            p1, p2, p3 = parts[0].strip(), parts[1].strip(), parts[2].strip()
            if p2.lower()[:3] in month_map: return int(p3), month_map[p2.lower()[:3]], int(p1)
            elif p1.isdigit() and p2.isdigit() and p3.isdigit():
                if len(p3) == 4: return int(p3), int(p2), int(p1)
                elif len(p1) == 4: return int(p1), int(p2), int(p3)
                else: return int(p3), int(p2), int(p1)
        try: dt = pd.to_datetime(raw_str, dayfirst=True); return dt.year, dt.month, dt.day
        except: return None

    ALLOW_TYPING_FALLBACK = False
    MONTH_ABBR = {'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6, 'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12}
    MONTH_NAMES = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

    def _calendar_panel(driver, timeout=3):
        end = time.time() + timeout
        while True:
            try: el = driver.execute_script("""var ps = document.querySelectorAll('div.ant-picker-dropdown'); for (var i = ps.length - 1; i >= 0; i--) { var p = ps[i]; if (p.classList.contains('ant-picker-dropdown-hidden')) continue; var r = p.getBoundingClientRect(); if (r.width > 0 && r.height > 0) return p; } return null;""")
            except Exception: el = None
            if el is not None: return el
            if time.time() >= end: return None
            time.sleep(0.15)

    def _header_info(panel):
        info = {"mode": None, "year": None, "month": None, "decade_start": None, "year_btn": None, "month_btn": None, "decade_btn": None, "sprev": None, "prev": None, "next": None, "snext": None}
        try: btns = panel.find_elements(By.CSS_SELECTOR, ".ant-picker-header button")
        except Exception: return info
        blank = []
        for b in btns:
            try: cls = b.get_attribute("class") or ""; txt = (b.get_attribute("textContent") or "").strip()
            except Exception: continue
            if "super-prev" in cls: info["sprev"] = b
            elif "super-next" in cls: info["snext"] = b
            elif "header-prev" in cls: info["prev"] = b
            elif "header-next" in cls: info["next"] = b
            elif re.fullmatch(r"\d{4}\s*[-–—~]\s*\d{4}", txt): info["decade_btn"] = b; info["decade_start"] = int(re.findall(r"\d{4}", txt)[0])
            elif re.fullmatch(r"\d{4}", txt): info["year_btn"] = b; info["year"] = int(txt)
            elif txt[:3].lower() in MONTH_ABBR: info["month_btn"] = b; info["month"] = MONTH_ABBR[txt[:3].lower()]
            elif txt == "": blank.append(b)
        if len(blank) == 4 and not (info["sprev"] or info["prev"] or info["next"] or info["snext"]): info["sprev"], info["prev"], info["next"], info["snext"] = blank
        if info["decade_btn"] is not None: info["mode"] = "year"
        elif info["year_btn"] is not None and info["month_btn"] is not None: info["mode"] = "date"
        elif info["year_btn"] is not None: info["mode"] = "month"
        return info

    def _wait_mode(driver, wanted, timeout=3):
        if isinstance(wanted, str): wanted = (wanted,)
        end = time.time() + timeout
        while True:
            p = _calendar_panel(driver, 0.3)
            if p is not None:
                info = _header_info(p)
                if info["mode"] in wanted: return p, info
            if time.time() >= end: return None, None
            time.sleep(0.12)

    def _robust_click(driver, el, attempt=0):
        from selenium.webdriver.common.action_chains import ActionChains
        target = el
        try:
            if (el.tag_name or "").lower() == "td":
                inner = el.find_elements(By.CSS_SELECTOR, "div.ant-picker-cell-inner")
                if inner: target = inner[0]
        except Exception: pass
        method = attempt % 4
        try:
            if method == 0: driver.execute_script("""var e = arguments[0]; ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(function(t) { e.dispatchEvent(new MouseEvent(t, {bubbles: true, cancelable: true, view: window})); });""", target)
            elif method == 1: ActionChains(driver).move_to_element(target).pause(0.1).click().perform()
            elif method == 2: target.click()
            else: driver.execute_script("arguments[0].click();", el)
        except Exception:
            try: driver.execute_script("arguments[0].click();", el)
            except Exception: pass

    def _js_find_cell(driver, panel, title=None, text=None, in_view=True, index=None, abbr=None):
        return driver.execute_script("""var panel = arguments[0], title = arguments[1], text = arguments[2]; var inView = arguments[3], index = arguments[4], abbr = arguments[5]; var tds = panel.querySelectorAll('td.ant-picker-cell'); if (index !== null && index !== undefined) { return tds.length > index ? tds[index] : null; } for (var i = 0; i < tds.length; i++) { var td = tds[i], cls = td.className || ''; if (cls.indexOf('disabled') > -1) continue; if (inView && cls.indexOf('in-view') === -1) continue; var t = (td.textContent || '').trim(); if (title && td.getAttribute('title') === title) return td; if (text !== null && text !== undefined && t === text) return td; if (abbr && t.toLowerCase().indexOf(abbr) === 0) return td; } return null;""", panel, title, text, in_view, index, abbr)

    def _click_until_mode(driver, pick, wanted, L, label):
        if isinstance(wanted, str): wanted = (wanted,)
        for attempt in range(4):
            panel = _calendar_panel(driver, 1.5)
            if panel is None: L(label + ": ক্যালেন্ডার প্যানেল পাওয়া যায়নি"); return None, None
            info = _header_info(panel)
            if info["mode"] in wanted: return panel, info
            btn = pick(info)
            if btn is None: L(label + ": বাটন পাওয়া যায়নি (mode=%s)" % info["mode"]); return None, None
            _robust_click(driver, btn, attempt)
            p, i = _wait_mode(driver, wanted, 1.5)
            if p is not None: return p, i
            L(label + ": ক্লিক পদ্ধতি %d কাজ করেনি" % attempt)
        return None, None

    def _click_cell_until_mode(driver, finder, wanted, L, label):
        if isinstance(wanted, str): wanted = (wanted,)
        for attempt in range(4):
            panel = _calendar_panel(driver, 1.5)
            if panel is None: L(label + ": ক্যালেন্ডার প্যানেল পাওয়া যায়নি"); return None, None
            info = _header_info(panel)
            if info["mode"] in wanted: return panel, info
            cell = finder(driver, panel)
            if cell is None: L(label + ": ঘর পাওয়া যায়নি বা disabled (mode=%s)" % info["mode"]); return None, None
            _robust_click(driver, cell, attempt)
            p, i = _wait_mode(driver, wanted, 1.5)
            if p is not None: return p, i
            L(label + ": ক্লিক পদ্ধতি %d কাজ করেনি" % attempt)
        return None, None

    def _click_day(driver, year, month, day, L):
        title = "%d-%02d-%02d" % (year, month, day)
        for attempt in range(4):
            panel = _calendar_panel(driver, 1.5)
            if panel is None: return True
            info = _header_info(panel)
            if info["mode"] != "date": L("day: প্যানেল date অবস্থায় নেই (mode=%s)" % info["mode"]); return False
            cell = (_js_find_cell(driver, panel, title=title) or _js_find_cell(driver, panel, text=str(day)))
            if cell is None: L("day: %s তারিখের ঘর পাওয়া যায়নি বা disabled" % title); return False
            _robust_click(driver, cell, attempt)
            end = time.time() + 1.5
            while time.time() < end:
                if _calendar_panel(driver, 0.2) is None: return True
                time.sleep(0.1)
        L("day: ক্লিকের পরও ক্যালেন্ডার বন্ধ হয়নি"); return False

    def _arrow_to_month(driver, year, month, L):
        target = year * 12 + month
        for _ in range(150):
            panel = _calendar_panel(driver, 1.5)
            if panel is None: L("arrows: প্যানেল হারিয়ে গেছে"); return False
            info = _header_info(panel)
            if info["mode"] != "date" or info["year"] is None or info["month"] is None: L("arrows: date অবস্থায় নেই (mode=%s)" % info["mode"]); return False
            diff = target - (info["year"] * 12 + info["month"])
            if diff == 0: return True
            before = (info["year"], info["month"]); changed = False
            for attempt in range(4):
                panel = _calendar_panel(driver, 1.5)
                if panel is None: return False
                info = _header_info(panel)
                if abs(diff) >= 12: btn = info["snext"] if diff > 0 else info["sprev"]
                else: btn = info["next"] if diff > 0 else info["prev"]
                if btn is None: L("arrows: তীর বাটন পাওয়া যায়নি"); return False
                _robust_click(driver, btn, attempt)
                end = time.time() + 1.2
                while time.time() < end:
                    p = _calendar_panel(driver, 0.3)
                    if p is not None:
                        i2 = _header_info(p)
                        if (i2["year"], i2["month"]) != before: changed = True; break
                    time.sleep(0.1)
                if changed: break
            if not changed: L("arrows: তীরে ক্লিক করেও মাস বদলায়নি"); return False
        L("arrows: সীমার মধ্যে পৌঁছানো গেল না"); return False

    def _strategy_panels(driver, year, month, day, L):
        panel, info = _click_until_mode(driver, lambda i: i["year_btn"], "year", L, "সাল-প্যানেল")
        if panel is None: return False
        for _ in range(40):
            panel = _calendar_panel(driver, 1.5)
            if panel is None: L("সাল: প্যানেল হারিয়ে গেছে"); return False
            info = _header_info(panel)
            if info["mode"] != "year": L("সাল: অপ্রত্যাশিত অবস্থা mode=%s" % info["mode"]); return False
            if _js_find_cell(driver, panel, text=str(year)) is not None: break
            start = info["decade_start"]; btn = info["sprev"] if (start is not None and year < start) else info["snext"]
            if start is None or btn is None: L("সাল: দশক বদলানো যাচ্ছে না"); return False
            _robust_click(driver, btn, 0)
            end = time.time() + 1.5
            while time.time() < end:
                p = _calendar_panel(driver, 0.3)
                if p is not None and _header_info(p)["decade_start"] != start: break
                time.sleep(0.1)
        else: L("সাল: %d তালিকায় পাওয়া গেল না" % year); return False
        panel, info = _click_cell_until_mode(driver, lambda d, p: _js_find_cell(d, p, text=str(year)), ("month", "date"), L, "সাল-ঘর")
        if panel is None: return False
        if info["mode"] == "month":
            abbr = MONTH_NAMES[month - 1]
            panel, info = _click_cell_until_mode(driver, lambda d, p: (_js_find_cell(d, p, title="%d-%02d" % (year, month)) or _js_find_cell(d, p, abbr=abbr) or _js_find_cell(d, p, index=month - 1)), "date", L, "মাস-ঘর")
            if panel is None: return False
        if info["year"] != year or info["month"] != month:
            L("হেডারে %s-%s, প্রয়োজন %d-%d → তীর দিয়ে ঠিক করছি" % (info["year"], info["month"], year, month))
            if not _arrow_to_month(driver, year, month, L): return False
        return _click_day(driver, year, month, day, L)

    def _strategy_arrows(driver, year, month, day, L):
        panel, info = _wait_mode(driver, "date", 2)
        if panel is None: L("arrows: ক্যালেন্ডার date অবস্থায় খোলেনি"); return False
        if not _arrow_to_month(driver, year, month, L): return False
        return _click_day(driver, year, month, day, L)

    def _close_calendar(driver):
        from selenium.webdriver.common.action_chains import ActionChains
        for _ in range(2):
            if _calendar_panel(driver, 0.2) is None: return
            try: ActionChains(driver).send_keys(Keys.ESCAPE).perform()
            except Exception: pass
            time.sleep(0.3)
            if _calendar_panel(driver, 0.2) is None: return
            try: driver.execute_script("document.body.dispatchEvent(new MouseEvent('mousedown',{bubbles:true}));document.body.click();")
            except Exception: pass
            time.sleep(0.3)

    def _open_calendar(driver, control_name, L):
        picker_css = "nz-date-picker[formcontrolname='%s']" % control_name
        if _calendar_panel(driver, 0.2) is not None: _close_calendar(driver)
        for sel in (picker_css + " input", picker_css + " .ant-picker", picker_css):
            try:
                el = WebDriverWait(driver, 4).until(EC.presence_of_element_located((By.CSS_SELECTOR, sel)))
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el); time.sleep(0.2)
                try: el.click()
                except Exception: driver.execute_script("arguments[0].click();", el)
                if _calendar_panel(driver, 2) is not None: return True
            except Exception as e: L("open(%s): %r" % (sel, e))
        L("ক্যালেন্ডার খোলেনি"); return False

    def _read_value(driver, control_name):
        try: return driver.execute_script("var e=document.querySelector(\"nz-date-picker[formcontrolname='\"+arguments[0]+\"'] input\");return e ? e.value : null;", control_name)
        except Exception: return None

    def _value_matches(val, y, m, d):
        if not val: return False
        v = str(val).lower(); nums = [int(x) for x in re.findall(r"\d+", v)]
        if y not in nums or d not in nums: return False
        if m in nums: return True
        return any(MONTH_ABBR.get(w[:3]) == m for w in re.findall(r"[a-z]{3,}", v))

    def _log_failure(driver, control_name, y, m, d, log):
        try:
            _open_calendar(driver, control_name, lambda s: None)
            p = _calendar_panel(driver, 1)
            html = driver.execute_script("return arguments[0] ? arguments[0].outerHTML : null;", p) if p else None
        except Exception: html = None
        try:
            with open("calendar_debug.txt", "a", encoding="utf-8") as f:
                f.write("=" * 70 + "\n"); f.write("%s  target=%02d-%02d-%d  input_value=%r\n" % (control_name, d, m, y, _read_value(driver, control_name)))
                f.write("\n".join(log) + "\n"); f.write("--- calendar HTML ---\n" + (html[:30000] if html else "(calendar not open)") + "\n")
        except Exception: pass
        _close_calendar(driver)

    def select_ng_zorro_calendar(driver, control_name, date_value):
        parsed = extract_year_month_day(date_value)
        if not parsed: return
        year, month, day = parsed; log = []
        def L(msg): log.append(msg)
        if _value_matches(_read_value(driver, control_name), year, month, day): return
        plan = [("A:সাল→মাস→দিন", _strategy_panels), ("A:সাল→মাস→দিন", _strategy_panels), ("B:তীর-নেভিগেশন", _strategy_arrows)]
        for name, strategy in plan:
            try:
                if not _open_calendar(driver, control_name, L): continue
                strategy(driver, year, month, day, L)
            except Exception as e: L("%s: exception %r" % (name, e))
            time.sleep(0.4)
            if _value_matches(_read_value(driver, control_name), year, month, day): return
            L("%s: ইনপুটে তারিখ বসেনি (মান=%r)" % (name, _read_value(driver, control_name))); _close_calendar(driver)
        if ALLOW_TYPING_FALLBACK:
            try:
                el = driver.find_element(By.CSS_SELECTOR, "nz-date-picker[formcontrolname='%s'] input" % control_name)
                el.click(); el.send_keys(Keys.CONTROL, "a"); el.send_keys("%02d-%02d-%d" % (day, month, year)); el.send_keys(Keys.ENTER); time.sleep(0.3)
            except Exception: pass
        _log_failure(driver, control_name, year, month, day, log)
        try:
            errs = st.session_state.setdefault("calendar_errors", [])
            errs.append("'%s' (%02d-%02d-%d): %s" % (control_name, day, month, year, " | ".join(log[-4:])))
        except Exception: pass

    def get_val(row, names):
        wanted = {_norm_key(n) for n in names}
        for col in row.index:
            if _norm_key(col) in wanted:
                v = row[col]
                if not pd.isna(v) and str(v).strip().lower() not in ("", "nan", "none", "null"): return v
        return None

    def fill_by_label(driver, label_kw, value):
        if value is None or pd.isna(value) or str(value).strip() == "": return False
        val = str(value).strip(); kw = label_kw.lower(); kind = None
        for _try in range(4):
            try:
                kind = driver.execute_script("""var kw = arguments[0]; document.querySelectorAll('[data-nsda-target]').forEach(function(e){ e.removeAttribute('data-nsda-target'); }); var labels = document.querySelectorAll('label, .ant-form-item-label, nz-form-label'); for (var i = 0; i < labels.length; i++) { var t = (labels[i].textContent || '').replace(/\\s+/g, ' ').trim().toLowerCase(); if (!t || t.indexOf(kw) === -1 || t.length > kw.length + 30) continue; var node = labels[i]; for (var d = 0; d < 6 && node.parentElement; d++) { node = node.parentElement; var c = node.querySelector('nz-select, input:not([type=file]):not([type=hidden]), textarea'); if (c) { var sel = node.querySelector('nz-select'); (sel || c).setAttribute('data-nsda-target', '1'); return sel ? 'select' : 'input'; } } } return null;""", kw)
            except Exception: kind = None
            if kind: break
            time.sleep(0.5)
        if not kind: return False
        try:
            el = driver.find_element(By.CSS_SELECTOR, "[data-nsda-target='1']")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
            if kind == "input": driver.execute_script("""var e = arguments[0]; e.focus(); e.value = arguments[1]; ['input', 'change', 'blur'].forEach(function(t){ e.dispatchEvent(new Event(t, {bubbles: true})); });""", el, val)
            else:
                el.click(); time.sleep(0.4)
                opt = WebDriverWait(driver, 3).until(EC.element_to_be_clickable((By.XPATH, f"//nz-option-item[.//div[normalize-space()='{val}']] | //div[contains(@class, 'ant-select-item-option-content') and normalize-space()='{val}']")))
                opt.click(); time.sleep(0.3)
            return True
        except Exception: return False

    TRAINEE_CREATE_URL = "https://www.skillsportal.gov.bd/#/home/stp-operations/trainee/trainee-create"
    _FORM_READY_CSS = "nz-date-picker[formcontrolname='enrollmentDate']"

    def open_trainee_form_tab(driver, use_current_tab, origin=None):
        # প্রথম row: বর্তমান ট্যাব; পরের row: লগইন-করা ট্যাব থেকে window.open (sessionStorage কপি হয়, তাই আবার লগইন লাগে না)
        if use_current_tab:
            try:
                WebDriverWait(driver, 3).until(EC.presence_of_element_located((By.CSS_SELECTOR, _FORM_READY_CSS)))
                return
            except Exception:
                driver.get(TRAINEE_CREATE_URL)
        else:
            if origin:
                driver.switch_to.window(origin)
            before = set(driver.window_handles)
            driver.execute_script("window.open(arguments[0], '_blank');", TRAINEE_CREATE_URL)
            end = time.time() + 10
            new = []
            while time.time() < end and not new:
                new = [h for h in driver.window_handles if h not in before]
                time.sleep(0.1)
            if not new: raise RuntimeError("নতুন ট্যাব খোলা যায়নি")
            driver.switch_to.window(new[0])
        try:
            WebDriverWait(driver, 40).until(EC.presence_of_element_located((By.CSS_SELECTOR, _FORM_READY_CSS)))
        except Exception:
            raise RuntimeError("ফর্ম লোড হয়নি (লগইন সেশন শেষ হয়েছে কি না দেখুন), URL: %s" % driver.current_url)
        time.sleep(0.5)

    # ═════════ PARALLEL-BEGIN: একসাথে সর্বোচ্চ ২৪টি ফর্ম (প্রতিটি আলাদা উইন্ডোতে, একই সময়ে) ═════════
    PARALLEL_MAX = 24
    PARALLEL_FORM_TIMEOUT = 90
    PARALLEL_WINDOW_FEATURES = "popup=yes,width=1280,height=860,left=%d,top=%d"

    def _pl_open_windows(driver, origin, n):
        # লগইন-করা মূল ট্যাব থেকে n টি নতুন উইন্ডো খোলে (window.open → sessionStorage কপি হয়, তাই আবার লগইন লাগে না)
        handles, err = [], None
        try:
            driver.switch_to.window(origin)
            for i in range(n):
                before = set(driver.window_handles)
                driver.execute_script("window.open(arguments[0], '_blank', arguments[1]);", TRAINEE_CREATE_URL, PARALLEL_WINDOW_FEATURES % (20 + (i % 12) * 28, 20 + (i % 12) * 22))
                end = time.time() + 10
                new = []
                while time.time() < end and not new:
                    new = [h for h in driver.window_handles if h not in before]
                    if not new: time.sleep(0.05)
                if not new: raise RuntimeError("নতুন উইন্ডো খোলা যায়নি (%d/%d)" % (i + 1, n))
                handles.append(new[0])
        except Exception as e:
            err = str(e)
        return handles, err

    def _pl_attach_driver(addr, driver_path=None):
        # একই Chrome-এর সাথে আরেকটি আলাদা chromedriver সেশন জুড়ে দেয়; প্রতিটি সেশন নিজের উইন্ডো চালায়, তাই সত্যিকারের সমান্তরাল
        opts = webdriver.ChromeOptions()
        opts.add_experimental_option("debuggerAddress", addr)
        if driver_path:
            from selenium.webdriver.chrome.service import Service
            return webdriver.Chrome(service=Service(executable_path=driver_path), options=opts)
        return webdriver.Chrome(options=opts)

    def _pl_release_driver(sd):
        # শুধু অতিরিক্ত chromedriver প্রসেস বন্ধ হয়; Chrome ও পূরণ-করা উইন্ডোগুলো খোলা থাকে (quit() ইচ্ছা করেই ব্যবহার করা হয়নি)
        try: sd.service.stop()
        except Exception: pass

    def _pl_fill_row(sd, idx, row, docs_on, docs_folder, embedded, res):
        # নিচের ক্রম হুবহু আগের "Auto-Fill All Trainees" লুপের মতো; শুধু st.* বার্তাগুলো res-এ জমা হয় (থ্রেড থেকে UI আঁকা হয় না)
        select_ng_zorro_calendar(sd, "enrollmentDate", row.get("Date_of_Enrollment"))
        select_nz_dropdown(sd, "batchId", row.get("Batch"))
        js_fill(sd, "nameEnglish", row.get("Name_En"))
        js_fill(sd, "nameBangla", row.get("Name_Bn"))
        select_ng_zorro_calendar(sd, "dobDate", row.get("Date_of_Birth"))
        select_nz_dropdown(sd, "idTypeId", row.get("Identification_type"))
        time.sleep(0.3)
        nid_val = row.get("Nid_No") or row.get("NID_No") or row.get("Nid No")
        js_fill(sd, "idNo", nid_val)
        select_nz_dropdown(sd, "genderId", row.get("Sex"))
        pwd_val = row.get("PWD")
        select_nz_dropdown(sd, "pwd", pwd_val)
        if pwd_val and str(pwd_val).strip().lower() in ["yes", "হ্যাঁ", "true", "1"]:
            time.sleep(0.6)
            disability_val = get_val(row, ["If_Yes_Type_of_PWD", "If 'Yes' Type of PWD", "If 'Yes' Type of Disability", "Disability_Type"])
            _pwd_problems = []
            fill_pwd_disability(sd, disability_val, _pwd_problems)
            for _pp in _pwd_problems:
                res["warnings"].append("♿ " + _pp)
                res["doc_msgs"].append(_pp)

        mobile = str(row.get("Contact_Number", ""))
        if mobile and not mobile.startswith("0") and len(mobile) == 10: mobile = "0" + mobile
        js_fill(sd, "contactNo", mobile)
        js_fill(sd, "email", row.get("Email_ID"))

        if docs_on:
            _doc_msgs = upload_documents(sd, row, idx, df, docs_folder, embedded)
            for _m in _doc_msgs:
                res["doc_msgs"].append("%s → %s" % (row.get("Name_En", idx + 1), _m))

        addr_problems, addr_warnings = [], []
        perm_wanted = _addr_wanted(row, ADDR_PERM_COLUMNS)
        pres_wanted = _addr_wanted(row, ADDR_PRES_COLUMNS)
        perm_ok, perm_read = fill_address_block(sd, "Permanent", ADDR_PERM_CONTROLS, perm_wanted, addr_problems)
        select_nz_dropdown(sd, "ruralOrUrbanArea", row.get("Rural_Urban"))
        pres_ok, pres_read = fill_address_block(sd, "Present", ADDR_PRES_CONTROLS, pres_wanted, addr_problems)
        handle_same_as_permanent(sd, perm_ok, perm_read, pres_ok, pres_read, pres_wanted, addr_problems, addr_warnings)

        select_nz_dropdown(sd, "religionId", row.get("Religion"))
        select_nz_dropdown(sd, "ethnicityId", row.get("Ethnicity"))
        select_nz_dropdown(sd, "educationId", row.get("Educational_Qualification"))
        select_nz_dropdown(sd, "maritalStatusId", row.get("Marital_Status"))
        js_fill(sd, "fatherNameEnglish", row.get("Father_Name_En"))
        js_fill(sd, "fatherNameBangla", row.get("Father_Name_Bn"))
        js_fill(sd, "motherNameEnglish", row.get("Mother_Name_En"))
        js_fill(sd, "motherNameBangla", row.get("Mother_Name_Bn"))
        js_fill(sd, "emergencyContactNo", row.get("Emergency_Contact"))
        js_fill(sd, "noOfFamilyMember", row.get("Household_Member"))
        js_fill(sd, "familyIncomeSource", row.get("Source_Income"))
        js_fill(sd, "familyMonthlyIncome", row.get("Monthly_Income"))
        js_fill(sd, "familyPerHeadPerDayIncome", row.get("Income_Per_Person"))

        select_nz_dropdown(sd, "anyBankAcc", row.get("Bank_Account"))
        time.sleep(0.5)
        fill_by_label(sd, "name of bank", get_val(row, ["Bank_Name", "Name_of_Bank", "BankName"]))
        fill_by_label(sd, "branch of bank", get_val(row, ["Branch_Name", "Bank_Branch", "Branch_of_Bank", "Branch"]))
        fill_by_label(sd, "account number", get_val(row, ["Account_Number", "Account_No", "Bank_Account_No", "Bank_Account_Number"]))

        select_nz_dropdown(sd, "anyTrainingInPast", row.get("Skills_Training"))
        time.sleep(0.5)
        fill_by_label(sd, "name of course", get_val(row, ["Course_Name", "Name_of_Course", "Training_Course_Name"]))
        fill_by_label(sd, "duration of course", get_val(row, ["Course_Duration", "Duration_of_Course", "Duration_Hours", "Duration"]))
        fill_by_label(sd, "name of training provider", get_val(row, ["Training_Provider", "Provider_Name", "Name_of_Training_Provider"]))
        fill_by_label(sd, "received certificate", get_val(row, ["Received_Certificate", "Certificate_Received", "Certificate"]))

        select_nz_dropdown(sd, "empStatusBeforeTrainingId", row.get("Employment_Status"))
        time.sleep(0.5)
        fill_by_label(sd, "nature of work", get_val(row, ["Nature_of_Work", "Work_Nature", "Nature_Work"]))
        js_fill(sd, "monthlyIncome", row.get("Monthly_Income_Cash"))
        select_nz_dropdown(sd, "learnAboutThisTrainingId", row.get("Learn_About_Training"))
        if addr_problems:
            res["errors"].append(f"⛔ {row.get('Name_En')}: ঠিকানার কিছু required ফিল্ড পূরণ/যাচাই হয়নি।")
            for _p in addr_problems: res["errors"].append("📍 " + _p)
            for _w in addr_warnings: res["warnings"].append("📍 " + _w)
        else:
            res["addr_msgs"].extend(addr_warnings)
            res["success"] = f"🎉 Trainee {row.get('Name_En')} data successfully populated!"

    def _pl_worker(addr, driver_path, handle, idx, row, docs_on, docs_folder, embedded):
        res = {"idx": idx, "name": str(row.get("Name_En")), "filled": False, "errors": [], "warnings": [], "doc_msgs": [], "addr_msgs": [], "success": None}
        sd = None
        try:
            sd = _pl_attach_driver(addr, driver_path)
            sd.switch_to.window(handle)
            try: sd.execute_cdp_cmd("Emulation.setFocusEmulationEnabled", {"enabled": True})  # পেছনের উইন্ডোও "ফোকাসড" ধরে কাজ করবে
            except Exception: pass
            try: WebDriverWait(sd, PARALLEL_FORM_TIMEOUT).until(EC.presence_of_element_located((By.CSS_SELECTOR, _FORM_READY_CSS)))
            except Exception: raise RuntimeError("ফর্ম লোড হয়নি (লগইন সেশন শেষ হয়েছে কি না দেখুন)")
            time.sleep(0.5)
            _pl_fill_row(sd, idx, row, docs_on, docs_folder, embedded, res)
            res["filled"] = True
        except Exception as e:
            res["errors"].append(f"Data entry execution error ({res['name']}): {e}")
        finally:
            if sd is not None: _pl_release_driver(sd)
        return res

    def _pl_run_batch(driver, origin, indices, docs_on, docs_folder, embedded, on_progress=None, ctx=None):
        # indices-এর প্রতিটির জন্য একটি করে উইন্ডো খুলে সবগুলো একই সময়ে পূরণ করে; (পূরণ-করা indices, ফলাফল, উইন্ডো-খোলার ত্রুটি) ফেরত দেয়
        addr = (driver.capabilities.get("goog:chromeOptions") or {}).get("debuggerAddress")
        if not addr: raise RuntimeError("Chrome-এর debuggerAddress পাওয়া যায়নি; Log In বাটন থেকে Chrome নতুন করে খুলুন।")
        _svc_path = getattr(getattr(driver, "service", None), "path", None)
        driver_path = _svc_path if (_svc_path and os.path.isfile(str(_svc_path))) else None
        handles, open_err = _pl_open_windows(driver, origin, len(indices))
        run = list(indices[:len(handles)])
        results = []
        if run:
            def _init_thread():
                if ctx is not None and add_script_run_ctx is not None:
                    try: add_script_run_ctx(threading.current_thread(), ctx)
                    except Exception: pass
            with ThreadPoolExecutor(max_workers=len(run), initializer=_init_thread) as ex:
                futs = [ex.submit(_pl_worker, addr, driver_path, handles[k], i, df.iloc[i], docs_on, docs_folder, embedded) for k, i in enumerate(run)]
                pending = set(futs)
                while pending:
                    _done, pending = _futures_wait(pending, timeout=0.5, return_when=FIRST_COMPLETED)
                    if on_progress: on_progress(len(futs) - len(pending), len(futs))
            results = [f.result() for f in futs]
        return run, results, open_err
    # ═════════ PARALLEL-END ═════════

    if "driver" in st.session_state:
        current_idx = st.session_state.get("currentIndex", start_serial - 1)
        if current_idx < (start_serial - 1): current_idx = start_serial - 1
        if current_idx >= actual_end: current_idx = actual_end - 1

        st.markdown("<div class='premium-card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-heading-light'>⚡ Automated Trainee Data Population</div>", unsafe_allow_html=True)

        total_target = actual_end - start_serial + 1
        completed_count = max(0, current_idx - (start_serial - 1))
        remaining_count = max(0, actual_end - current_idx)
        
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Target", total_target)
        c2.metric("Current", current_idx + 1 if current_idx < actual_end else "Done")
        c3.metric("Completed", completed_count)
        c4.metric("Remaining", remaining_count)
        st.progress(min(1.0, completed_count / max(1, total_target)))

        student_list = [f"{i+1}. {row.get('Name_En', 'N/A')}" for i, row in df.iterrows()]
        default_index = current_idx if current_idx < len(student_list) else 0
        selected_student = st.selectbox("👤 প্রশিক্ষণার্থী নির্বাচন করুন", options=student_list, index=default_index)
        
        selected_idx = student_list.index(selected_student)
        if selected_idx != current_idx:
            st.session_state.currentIndex = selected_idx
            st.rerun()

        if current_idx < actual_end:
            current_row = df.iloc[current_idx]
            for _err in st.session_state.get("calendar_errors", [])[-4:]: st.warning("⚠️ ক্যালেন্ডার থেকে তারিখ সিলেক্ট হয়নি → " + _err)
            for _dm in st.session_state.get("doc_messages", [])[-6:]: st.warning("📎 " + _dm)
            for _am in st.session_state.get("address_messages", [])[-6:]: st.warning("📍 " + _am)

            _pl_n = min(PARALLEL_MAX, actual_end - current_idx)
            st.caption(f"⚡⚡ Parallel: এই চাপে একসাথে {_pl_n} টি ফর্ম আলাদা উইন্ডোতে খুলে একই সময়ে পূরণ হবে (সর্বোচ্চ {PARALLEL_MAX})। শেষ হলে উইন্ডোগুলো দেখে Submit দিন, তারপর বাটন আবার চাপলে পরের ব্যাচ আসবে।")
            if st.button(f"⚡⚡ একসাথে {_pl_n} টি ফর্ম পূরণ (Parallel — Max {PARALLEL_MAX})"):
                driver = st.session_state.driver
                st.session_state.calendar_errors = []
                st.session_state.doc_messages = []
                st.session_state.address_messages = []
                _batch = list(range(current_idx, current_idx + _pl_n))
                _pl_status = st.empty()
                _pl_bar = st.progress(0.0)
                _pl_status.info(f"⏳ {len(_batch)} টি উইন্ডো একসাথে খোলা হচ্ছে ও পূরণ চলছে...")
                def _pl_on_progress(done, total):
                    _pl_bar.progress(min(1.0, done / max(1, total)))
                    _pl_status.info(f"⏳ পূরণ চলছে: {done}/{total} টি সম্পন্ন")
                try:
                    _pl_run, _pl_results, _pl_open_err = _pl_run_batch(driver, driver.current_window_handle, _batch, st.session_state.get("auto_upload_docs", True), st.session_state.get("docs_folder", ""), st.session_state.get("embedded", {}), _pl_on_progress, get_script_run_ctx() if get_script_run_ctx else None)
                except Exception as e:
                    _pl_run, _pl_results, _pl_open_err = [], [], str(e)
                _pl_status.empty(); _pl_bar.empty()
                for _r in _pl_results:
                    for _e in _r["errors"]: st.error(_e)
                    for _w in _r["warnings"]: st.warning(_w)
                    if _r["success"]: st.success(_r["success"])
                    st.session_state.setdefault("doc_messages", []).extend(_r["doc_msgs"])
                    st.session_state.setdefault("address_messages", []).extend(_r["addr_msgs"])
                if _pl_open_err: st.error(f"⛔ উইন্ডো খোলায় সমস্যা: {_pl_open_err}")
                _pl_filled = sum(1 for _r in _pl_results if _r["filled"])
                if _pl_run: st.session_state.currentIndex = _pl_run[-1] + 1
                _pl_left = max(0, actual_end - (_pl_run[-1] + 1 if _pl_run else current_idx))
                st.success(f"✅ {_pl_filled}/{len(_batch)} টি ফর্মে ডেটা বসানো হয়েছে। এখন প্রতিটা উইন্ডো দেখে ম্যানুয়ালি Submit দিন।" + (f" বাকি {_pl_left} জন — Submit শেষে বাটন আবার চাপুন।" if _pl_left else ""))

            if st.button("⚡ Auto-Fill All Trainees (One Tab Per Row)"):
                driver = st.session_state.driver
                st.session_state.calendar_errors = []
                st.session_state.doc_messages = []
                st.session_state.address_messages = []
                _filled, _total_run = 0, actual_end - current_idx
                _origin = driver.current_window_handle

                for current_idx in range(current_idx, actual_end):
                    current_row = df.iloc[current_idx]
                    st.info(f"⏳ ({current_idx + 1}/{actual_end}) {current_row.get('Name_En')} — নতুন ট্যাবে ফিল্ড পূরণ চলছে...")
                    try:
                        open_trainee_form_tab(driver, use_current_tab=(current_idx == st.session_state.get("currentIndex", current_idx)), origin=_origin)
                        select_ng_zorro_calendar(driver, "enrollmentDate", current_row.get("Date_of_Enrollment"))
                        select_nz_dropdown(driver, "batchId", current_row.get("Batch"))
                        js_fill(driver, "nameEnglish", current_row.get("Name_En"))
                        js_fill(driver, "nameBangla", current_row.get("Name_Bn"))
                        select_ng_zorro_calendar(driver, "dobDate", current_row.get("Date_of_Birth"))
                        select_nz_dropdown(driver, "idTypeId", current_row.get("Identification_type"))
                        time.sleep(0.3)
                        nid_val = current_row.get("Nid_No") or current_row.get("NID_No") or current_row.get("Nid No")
                        js_fill(driver, "idNo", nid_val)
                        select_nz_dropdown(driver, "genderId", current_row.get("Sex"))
                        pwd_val = current_row.get("PWD")
                        select_nz_dropdown(driver, "pwd", pwd_val)
                        if pwd_val and str(pwd_val).strip().lower() in ["yes", "হ্যাঁ", "true", "1"]:
                            time.sleep(0.6)
                            disability_val = get_val(current_row, ["If_Yes_Type_of_PWD", "If 'Yes' Type of PWD", "If 'Yes' Type of Disability", "Disability_Type"])
                            _pwd_problems = []
                            fill_pwd_disability(driver, disability_val, _pwd_problems)
                            for _pp in _pwd_problems:
                                st.warning("♿ " + _pp)
                                st.session_state.setdefault("doc_messages", []).append(_pp)

                        mobile = str(current_row.get("Contact_Number", ""))
                        if mobile and not mobile.startswith("0") and len(mobile) == 10: mobile = "0" + mobile
                        js_fill(driver, "contactNo", mobile)
                        js_fill(driver, "email", current_row.get("Email_ID"))

                        if st.session_state.get("auto_upload_docs", True):
                            _doc_msgs = upload_documents(driver, current_row, current_idx, df, st.session_state.get("docs_folder", ""), st.session_state.get("embedded", {}))
                            for _m in _doc_msgs:
                                st.session_state.setdefault("doc_messages", []).append("%s → %s" % (current_row.get("Name_En", current_idx + 1), _m))

                        addr_problems, addr_warnings = [], []
                        perm_wanted = _addr_wanted(current_row, ADDR_PERM_COLUMNS)
                        pres_wanted = _addr_wanted(current_row, ADDR_PRES_COLUMNS)
                        perm_ok, perm_read = fill_address_block(driver, "Permanent", ADDR_PERM_CONTROLS, perm_wanted, addr_problems)
                        select_nz_dropdown(driver, "ruralOrUrbanArea", current_row.get("Rural_Urban"))
                        pres_ok, pres_read = fill_address_block(driver, "Present", ADDR_PRES_CONTROLS, pres_wanted, addr_problems)
                        handle_same_as_permanent(driver, perm_ok, perm_read, pres_ok, pres_read, pres_wanted, addr_problems, addr_warnings)

                        select_nz_dropdown(driver, "religionId", current_row.get("Religion"))
                        select_nz_dropdown(driver, "ethnicityId", current_row.get("Ethnicity"))
                        select_nz_dropdown(driver, "educationId", current_row.get("Educational_Qualification"))
                        select_nz_dropdown(driver, "maritalStatusId", current_row.get("Marital_Status"))
                        js_fill(driver, "fatherNameEnglish", current_row.get("Father_Name_En"))
                        js_fill(driver, "fatherNameBangla", current_row.get("Father_Name_Bn"))
                        js_fill(driver, "motherNameEnglish", current_row.get("Mother_Name_En"))
                        js_fill(driver, "motherNameBangla", current_row.get("Mother_Name_Bn"))
                        js_fill(driver, "emergencyContactNo", current_row.get("Emergency_Contact"))
                        js_fill(driver, "noOfFamilyMember", current_row.get("Household_Member"))
                        js_fill(driver, "familyIncomeSource", current_row.get("Source_Income"))
                        js_fill(driver, "familyMonthlyIncome", current_row.get("Monthly_Income"))
                        js_fill(driver, "familyPerHeadPerDayIncome", current_row.get("Income_Per_Person"))

                        select_nz_dropdown(driver, "anyBankAcc", current_row.get("Bank_Account"))
                        time.sleep(0.5)
                        fill_by_label(driver, "name of bank", get_val(current_row, ["Bank_Name", "Name_of_Bank", "BankName"]))
                        fill_by_label(driver, "branch of bank", get_val(current_row, ["Branch_Name", "Bank_Branch", "Branch_of_Bank", "Branch"]))
                        fill_by_label(driver, "account number", get_val(current_row, ["Account_Number", "Account_No", "Bank_Account_No", "Bank_Account_Number"]))

                        select_nz_dropdown(driver, "anyTrainingInPast", current_row.get("Skills_Training"))
                        time.sleep(0.5)
                        fill_by_label(driver, "name of course", get_val(current_row, ["Course_Name", "Name_of_Course", "Training_Course_Name"]))
                        fill_by_label(driver, "duration of course", get_val(current_row, ["Course_Duration", "Duration_of_Course", "Duration_Hours", "Duration"]))
                        fill_by_label(driver, "name of training provider", get_val(current_row, ["Training_Provider", "Provider_Name", "Name_of_Training_Provider"]))
                        fill_by_label(driver, "received certificate", get_val(current_row, ["Received_Certificate", "Certificate_Received", "Certificate"]))

                        select_nz_dropdown(driver, "empStatusBeforeTrainingId", current_row.get("Employment_Status"))
                        time.sleep(0.5)
                        fill_by_label(driver, "nature of work", get_val(current_row, ["Nature_of_Work", "Work_Nature", "Nature_Work"]))
                        js_fill(driver, "monthlyIncome", current_row.get("Monthly_Income_Cash"))
                        select_nz_dropdown(driver, "learnAboutThisTrainingId", current_row.get("Learn_About_Training"))
                        if addr_problems:
                            st.error(f"⛔ {current_row.get('Name_En')}: ঠিকানার কিছু required ফিল্ড পূরণ/যাচাই হয়নি।")
                            for _p in addr_problems: st.error("📍 " + _p)
                            for _w in addr_warnings: st.warning("📍 " + _w)
                        else:
                            st.session_state.setdefault("address_messages", []).extend(addr_warnings)
                            st.success(f"🎉 Trainee {current_row.get('Name_En')} data successfully populated!")
                        _filled += 1
                    except Exception as e: st.error(f"Data entry execution error ({current_row.get('Name_En')}): {e}")

                st.session_state.currentIndex = actual_end
                st.success(f"✅ {_filled}/{_total_run} টি ট্যাবে ডেটা বসানো হয়েছে। এখন প্রতিটা ট্যাব দেখে ম্যানুয়ালি Submit দিন।")
        else:
            st.balloons()
            st.success("🏆 Congratulations! All trainee records within the selected range have been successfully processed.")

        st.markdown("</div>", unsafe_allow_html=True)

def _icon_b64():
    if _icon_img is None or isinstance(_icon_img, str): return ""
    buf = io.BytesIO(); ImageOps.fit(_icon_img, (160, 160), Image.LANCZOS).save(buf, "PNG")
    return base64.b64encode(buf.getvalue()).decode()

_b64 = _icon_b64()
_icon_html = (f"<div style='display:inline-block; padding:4px; border-radius:50%; margin:6px 0 10px 0; background:linear-gradient(135deg,#ec4899,#8b5cf6,#3b82f6,#06b6d4); box-shadow:0 0 22px rgba(139,92,246,0.6);'><img src='data:image/png;base64,{_b64}' style='width:84px; height:84px; border-radius:50%; object-fit:cover; display:block; background:#0f172a;'/></div>") if _b64 else ""

st.markdown(f"""
<div class='executive-footer'>
    <div class='footer-dev-title' style='color: #94a3b8;'>Design Development & Maintenance by</div>
    <div>{_icon_html}</div>
    <div><a href='https://golammostafaedu.blogspot.com/' target='_blank' rel='noopener noreferrer' class='footer-name-link'>Golam Mostafa</a></div>
    <div><a href='tel:01876763481' style='color: #38bdf8; text-decoration: none; font-weight: bold;'>📞 Mobile: 01876763481</a></div>
    <div style='color: #cbd5e1; margin-top: 8px;'>Digital Solution Specialist</div>
</div>
""", unsafe_allow_html=True)
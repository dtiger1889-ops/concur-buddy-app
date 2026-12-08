
import os, re, csv, json, sqlite3, shutil, subprocess, webbrowser, sys, calendar, base64, zipfile, difflib
import io, threading, urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import date, datetime, timedelta, timezone
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont

APP_TITLE = "Concur Buddy"
APP_VERSION = "2026.12.08.1"  # date-based (YYYY.MM.DD; append .N for an Nth release same day). Shown in the title bar
# + footer, and mirrored by the repo-root VERSION_<APP_VERSION>.txt marker so GitHub shows it at a glance.
# Bump this AND rename the marker together on every release — dev/run_tests.py fails if they diverge.
DB_NAME = "concur_buddy.sqlite3"
LEGACY_DB_NAME = "expense_stager.sqlite3"
CONCUR_URL = "https://us2.concursolutions.com/"
# A record can hold BOTH a receipt and an invoice; status tracks where the item is in the staging lifecycle.
STATUSES = ["Draft", "Awaiting invoice", "Awaiting receipt", "Receipt received", "Ready to file", "Filed"]
# Old status spellings -> new (applied as a one-time data migration on existing DBs).
STATUS_MIGRATE = {"Expected": "Awaiting receipt", "Receipt Received": "Receipt received", "Ready": "Ready to file"}
PAYMENT_TYPES = ["Corporate Card", "Out of Pocket", "Other"]
OLD_PERSONAL_PAYMENT = "Personal / reimbursable"  # pre-2026-11-16 name; the DB is moved to Concur's "Out of Pocket" on open
def normalize_payment(v):
    """The old personal payment name (any case or padding) becomes "Out of Pocket"; anything else is kept as is."""
    return PAYMENT_TYPES[1] if isinstance(v, str) and v.strip().casefold() == OLD_PERSONAL_PAYMENT.casefold() else v
def normalize_template_fields(body):
    """A template's saved fields (JSON text) with its payment type renamed; only that field, never other text."""
    try: d = json.loads(body) if isinstance(body, str) else body
    except Exception: return body
    if not isinstance(d, dict) or 'payment_type' not in d: return body
    new = normalize_payment(d['payment_type'])
    if new == d['payment_type']: return body
    d = dict(d); d['payment_type'] = new
    return json.dumps(d) if isinstance(body, str) else d
DEFAULT_CARD_LABEL = PAYMENT_TYPES[0]  # fallback only; the live label is the database's 'corporate_card_label' setting
# Org wording kept in the DB settings table: (setting key, table, column whose schema DEFAULT seeds it on first run).
ORG_SETTING_COLUMNS = [('corporate_card_label', 'expenses', 'payment_type'), ('expense_group_id', 'reports', 'expense_group_id')]
CURRENCIES = ["USD"]
TRAVEL_TYPES = ["No Travel", "Domestic Travel", "International Travel"]
GRANT_TYPES = ["(GL) Non-Grant", "Grant"]
# Seed list of oracle/account codes (editable later in the Oracle Codes glossary).
ORACLE_SEED = [
    ("", "Unknown", ""),
]
# Expense codes bookmarked (favorited) on first run. Fill in the GL codes YOUR reports use most.
# Names/definitions come from your own expense_codes.csv (see README: export it from your org's Concur
# expense-type picker; it is your org's internal data and deliberately does not ship with this app).
# NB: a GL code can name more than one official expense type — favorites star every row sharing the code.
FAVORITE_CODES = []
RECEIPT_LIMIT_DEFAULT = 75.0  # spend at or above this needs a receipt (a common expense-policy figure).
# Adjustable in Settings -> "Receipt needed at or above"; stored in the DB, not the per-machine file, because
# it is a policy number rather than a path. Cached per run so painting a long list doesn't hit the DB per row.
_RECEIPT_LIMIT = [None]
def receipt_limit(reload=False):
    if reload or _RECEIPT_LIMIT[0] is None:
        try: _RECEIPT_LIMIT[0] = float(clean_number(S.get_setting('receipt_limit') or RECEIPT_LIMIT_DEFAULT))
        except Exception: _RECEIPT_LIMIT[0] = RECEIPT_LIMIT_DEFAULT
    return _RECEIPT_LIMIT[0]
def needs_receipt(e):
    """True when this expense actually OWES a receipt: still open, nothing attached, no missing-receipt
    acknowledgement on file, and big enough for the policy to care. Small spend is not chasing work."""
    if q(e['status']) == 'Filed': return False
    if q(e['receipt_path']).strip() or q(e['invoice_path']).strip(): return False
    if 'missing_receipt_ack' in e.keys() and e['missing_receipt_ack']: return False  # column absent on pre-migration rows
    try: return abs(float(e['amount'] or 0)) >= receipt_limit()
    except Exception: return False
# --- attendees -------------------------------------------------------------------------------------------
# Read straight out of Concur's own AttendeeImportTemplate.xls (the lookup sheet inside it). The CODE is what
# the import file wants; the label is what the person picking sees. Employee leads the list because it is the
# common case — the sheet's own order is alphabetical and would bury it.
ATTENDEE_TYPES = [('SYSEMP', 'Employee'), ('BUSGUEST', 'Business Guest'), ('SPOUSE', 'Spouse'),
                  ('STUDENT', 'Student'), ('PARTNER', 'Partner/Collaborator')]
# The template's Attendees sheet, header for header — read out of the file itself, not guessed. It carries
# TWO header rows: Concur's internal field names, then the labels a person reads. Title is the FOURTH column
# and Company the fifth. (Shipped the other way round until 2026-08-11; a real import had only names filled
# in, so the swap went unnoticed.) A successful import needed only the first three — the rest are optional.
ATTENDEE_KEYS = ['AtnTypeKey', 'LastName', 'FirstName', 'Title', 'Company']
ATTENDEE_COLUMNS = ['Attendee Type', 'Last Name', 'First Name', 'Attendee Title', 'Company']
EMAIL_RE = re.compile(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+')
def email_rewrites():
    """Optional `from=to` domain fixes, one per line in Settings. OFF by default: Concur turned out not to
    care which of an organisation's domains an address uses, so rewriting was solving a problem nobody had."""
    out = []
    for line in q(S.get_setting('email_rewrites') or '').splitlines():
        if '=' in line:
            a, b = line.split('=', 1)
            if a.strip(): out.append((a.strip().lower(), b.strip().lower()))
    return out
def normalize_email(addr):
    """Trim, unwrap <>, lowercase — enough to spot the same person twice. No domain surgery unless asked."""
    a = q(addr).strip().strip('<>').lower()
    if '@' not in a: return a
    user, _, dom = a.partition('@')
    for frm, to in email_rewrites():
        if dom == frm: dom = to; break
    return f'{user}@{dom}'
def split_name(raw):
    """'Okafor, Chidi' / 'Chidi Okafor' / 'c.okafor@example.edu' -> (last, first). Concur's import is keyed on the two
    names, so guessing them well matters more than anything else here."""
    s = re.sub(r'\s+', ' ', q(raw).strip().strip(',;'))
    if not s: return '', ''
    if ',' in s:                                   # "Last, First" — the unambiguous form
        last, _, first = s.partition(',')
        return last.strip(), first.strip()
    if '@' in s and ' ' not in s:                  # bare address: fall back to the local part
        local = s.split('@')[0]
        bits = re.split(r'[._-]+', local)
        if len(bits) >= 2: return bits[-1].title(), bits[0].title()
        return local.title(), ''
    bits = s.split(' ')
    if len(bits) == 1: return bits[0], ''
    return bits[-1], ' '.join(bits[:-1])           # "Chidi Okafor" -> Okafor / Chidi
def parse_contact_blob(text, default_type='SYSEMP'):
    """Turn pasted anything into contacts. Deliberately forgiving — Concur's own importer is not, and the
    point of doing it here is that a paste out of an email, a calendar invite or a spreadsheet should just
    work. One person per line; these all read correctly:

        Chidi Okafor <c.okafor@mail.example.edu>  Whitfield, Dana; dwhitfield@example.edu; Example Co
        c.okafor@mail.example.edu                 Reyes<TAB>Marisol<TAB>mreyes@example.edu

    Two rules earn their keep. A comma only separates FIELDS when there is no tab or semicolon and there are
    at least two of them — otherwise "Okafor, Chidi" would be torn in half. And a line whose first field is a
    single word with no space is read as spreadsheet columns in the template's own order (Last, First, …);
    anything else treats the first field as a whole name, so "Chidi Okafor; Example Co" keeps the company.
    De-duplicates on email, or on the name when there is none."""
    people = []
    for raw in q(text).replace('\r', '\n').split('\n'):
        line = raw.strip()
        if not line: continue
        emails = EMAIL_RE.findall(line)
        if '\t' in line: fields = line.split('\t')
        elif ';' in line: fields = line.split(';')
        elif line.count(',') >= 2: fields = line.split(',')
        else: fields = [line]
        fields = [EMAIL_RE.sub('', f).strip(' <>,;\t') for f in fields]
        fields = [f for f in fields if f]
        if len(fields) >= 2 and ' ' not in fields[0] and ',' not in fields[0]:
            last, first = fields[0], fields[1]          # spreadsheet columns, template order
            company, title = (fields + ['', ''])[2:4]
        elif fields:
            last, first = split_name(fields[0])         # a whole name, then company/title
            company, title = (fields + ['', ''])[1:3]
        elif emails:
            last, first = split_name(emails[0]); company = title = ''
        else: continue
        if not last and not first: continue
        people.append({'last_name': last.strip(), 'first_name': first.strip(),
                       'email': normalize_email(emails[0]) if emails else '',
                       'company': company.strip(), 'title': title.strip(), 'atn_type': default_type})
    seen = set(); out = []
    for p in people:
        key = p['email'] or f"{p['last_name'].lower()}|{p['first_name'].lower()}"
        if key in seen: continue
        seen.add(key); out.append(p)
    return out
def write_xlsx(path, rows, sheet='Attendees'):
    """Write a minimal .xlsx (stdlib zip + XML, same no-installs promise as the reader). Concur's attendee
    import accepts .xls/.xlsx/.xlsm, and .xlsx is the one that can be written honestly without Excel."""
    def esc(v): return q(v).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    body = []
    for r, row in enumerate(rows, start=1):
        cells = ''.join(f'<c r="{_col_name(c)}{r}" t="inlineStr"><is><t xml:space="preserve">{esc(v)}</t></is></c>'
                        for c, v in enumerate(row) if q(v) != '')
        body.append(f'<row r="{r}">{cells}</row>')
    sheet_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns='
                 '"http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + ''.join(body) +
                 '</sheetData></worksheet>')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-'
                   'officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns='
                   '"http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type='
                   '"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
                   'Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns='
                   '"http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.'
                   'openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + esc(sheet) +
                   '" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return path
def attendee_rows(contacts):
    """Contacts -> the template's own sheet, both header rows and all.

    Both headers go in because the file Concur hands out has both, so its importer cannot be skipping
    exactly one row — a file with one header risks losing whoever is on the first data line. Type CODE in
    the first column: that is what a real import needed."""
    return [list(ATTENDEE_KEYS), list(ATTENDEE_COLUMNS)] + \
           [[q(c['atn_type']) or 'SYSEMP', q(c['last_name']), q(c['first_name']),
             q(c['title']), q(c['company'])] for c in contacts]
REIMBURSE_ALERT_DAYS = 7    # how much warning you get before either deadline below
REIMBURSE_DEADLINE_DAYS = 30  # personal spend has to be claimed back within 30 days of the transaction
def days_to_month_end(d=None):
    d = d or date.today()
    return (date(d.year + (d.month == 12), (d.month % 12) + 1, 1) - d).days - 1
def days_since(iso, d=None):
    try: return ((d or date.today()) - date.fromisoformat(q(iso)[:10])).days
    except Exception: return 0
def reimbursement_due(e, d=None):
    """True when this is money you are owed and one of the two clocks is running out.

    There are two, and either is enough. The expense's OWN 30-day claim deadline — that is the rule the
    policy actually states, and it is per-expense, so a mid-month expense can be nearly out of time while
    the month is young. And the month-end reimbursement RUN, which is when a claim has to be in. Warning
    window for both is REIMBURSE_ALERT_DAYS."""
    if q(e['status']) == 'Filed': return False
    if q(e['payment_type']).strip() != PAYMENT_TYPES[1]: return False  # 'Out of Pocket'
    if 'personal_no_reimburse' in e.keys() and e['personal_no_reimburse']: return False  # not claiming this one
    if days_since(e['transaction_date'], d) >= REIMBURSE_DEADLINE_DAYS - REIMBURSE_ALERT_DAYS: return True
    return days_to_month_end(d) <= REIMBURSE_ALERT_DAYS
def days_left_to_claim(e, d=None):
    """Days remaining on this expense's own 30-day clock (negative once it is over)."""
    return REIMBURSE_DEADLINE_DAYS - days_since(e['transaction_date'], d)
# --- reading a card off a receipt -------------------------------------------------------------------------
# Receipts, card slips and airline emails all name a card differently: "Visa ending in 1234", "MASTERCARD
# *1234", "Chip Card: Mastercard" with "XXXXXXXXXXXX1234" three lines away, "AMEX ...1234". Matching on the
# number alone hits invoice numbers and phone digits; matching on the network alone hits any payment footer.
# So a card is only recognised when BOTH its network and its last four appear, and how CLOSE they sit decides
# how sure we are.
CARD_NETWORKS = {
    'Visa': r'visas?\b',
    # [mh]? = photo OCR drops or misreads the M ('ASTERCARD', 'HASTERCARD' on real slips, 2026-09-23); the bare
    # 'MASTER' counts only when a 4-digit group follows it, the way hotel folios print 'MASTER-1234'.
    'Mastercard': r'[mh]?aster\s?card|\bmc\b|\bmcard\b|\bmaster(?=[\s-]*\d{4}\b)',
    'Amex': r'american\s+express|\bamex\b|\bax\b',
    'Discover': r'discover(?:\s+card)?|\bdisc\b',
    'Diners': r'diners(?:\s+club)?',
    'JCB': r'\bjcb\b',
}
# Masked-number shapes seen in the wild, plus the spelled-out "ending in" phrasings.
LAST4_PATTERNS = [
    r'(?:ending(?:\s+(?:in|with))?|end(?:s)?\s+in|last\s*4(?:\s*digits)?(?:\s*[:#])?)\s*[:#-]?\s*(\d{4})\b',
    r'[*x#•·]{2,}[\s-]*(\d{4})\b',            # ****1234, xxxx-1234, ••••1234
    r'(?:\d{4}[\s-]){2,3}(\d{4})\b',           # 4111 1111 1111 1234
    r'\(\s*(\d{4})\s*\)',                      # (1234)
    r'\b(?:master|visa|amex|mc)[\s-]+(\d{4})\b',  # MASTER-1234, VISA 1234 (hotel folios)
    r'[*x#]\s*(\d{4})\b',                      # *1234, x1234  (also catches "Mastercard\t*1234")
    r'(?:card|acct|account)\s*(?:no\.?|number|#)?\s*[:#]?\s*(?:[*x#•·\d]{4,}[\s-]*)?(\d{4})\b',
]
CARD_PROXIMITY = 120  # characters between the network word and the digits before the match is called "loose"
_RAPIDOCR = None   # built on first use: loading its models takes a second or two
def _open_image(src):
    """A path or an already-open PIL image (a rendered PDF page) -> a PIL image."""
    from PIL import Image
    return src if isinstance(src, Image.Image) else Image.open(src)
def rapidocr_text(path):
    """Read a receipt photo with RapidOCR (the PP-OCR models on ONNX Runtime: CPU only, installs with pip alone).
    On a test set of real phone-photo receipts it read the card on 4 of 9 and the total on 8 of 9, where
    Tesseract managed 1 and 3. Takes a path or a PIL image (a rendered PDF page).
    Raises ImportError when it isn't installed; returns '' when it finds no text."""
    global _RAPIDOCR
    from rapidocr_onnxruntime import RapidOCR
    import numpy
    from PIL import ImageOps
    if _RAPIDOCR is None: _RAPIDOCR = RapidOCR()
    img = ImageOps.exif_transpose(_open_image(path)).convert('RGB')   # honour phone rotation, flatten MPO/alpha
    lines, _ = _RAPIDOCR(numpy.array(img))
    return '\n'.join(line[1] for line in (lines or []))
def tesseract_text(path):
    """Read an image (a path or a PIL image) with Tesseract, the fallback engine. Raises if pytesseract or the
    program is missing."""
    import pytesseract
    from PIL import ImageOps
    # The Windows installer does NOT put tesseract.exe on PATH, so a normal install still read as
    # "not installed". Fall back to the standard install folders when PATH has nothing.
    if not shutil.which('tesseract'):
        for cand in (Path(os.environ.get('ProgramFiles', r'C:\Program Files'))/'Tesseract-OCR'/'tesseract.exe',
                     Path(os.environ.get('LOCALAPPDATA', ''))/'Programs'/'Tesseract-OCR'/'tesseract.exe'):
            if cand.is_file(): pytesseract.pytesseract.tesseract_cmd=str(cand); break
    # Normalize before OCR: exif_transpose honors phone-photo rotation, and convert('L')
    # grayscales it (better for OCR) AND clears PIL's detected .format. That format reset is
    # the fix for phone JPEGs PIL reports as MPO (multi-picture) or other: pytesseract only
    # accepts a fixed format whitelist and otherwise raises "Unsupported image format/type",
    # even with Tesseract correctly installed.
    return pytesseract.image_to_string(ImageOps.exif_transpose(_open_image(path)).convert('L'))
OCR_INSTALL_HINT = "OCR needs RapidOCR: run  pip install rapidocr-onnxruntime==1.4.4  and restart Concur Buddy (see README setup)."
NO_TEXT_IN_IMAGE = "No text found in this image."
def ocr_image_text(path):
    """The OCR engine selector. Photos (a path or a PIL image, such as a rendered PDF page) go to RapidOCR first;
    Tesseract runs when RapidOCR isn't installed, fails, or reads nothing. A PDF PATH still goes straight to
    Tesseract; receipt_text() renders scanned PDF pages to images first when pypdfium2 is installed.
    Always returns text for the OCR box, including a plain reason when nothing worked."""
    rapid_ran = False
    if not (isinstance(path, str) and path.lower().endswith('.pdf')):
        try:
            text = rapidocr_text(path); rapid_ran = True
            if text.strip(): return text
        except Exception:
            pass   # not installed, or this image beat it: Tesseract gets a go below
    try:
        return tesseract_text(path)
    except ImportError:
        return "No text found in this image." if rapid_ran else OCR_INSTALL_HINT
    except Exception as e:
        # A missing Tesseract binary arrives as pytesseract.TesseractNotFoundError; anything else
        # (an image that still can't be read) lands here too. Report the real reason instead of
        # telling the user to install something they already have.
        if e.__class__.__name__=='TesseractNotFoundError':
            return "No text found in this image." if rapid_ran else OCR_INSTALL_HINT
        return f"Couldn't read text from this file: {e}"
PDF_RENDER_HINT = ("This PDF has no text in it, only a picture this computer can't open. "
                   "Install pypdfium2 to read scanned PDFs:  pip install pypdfium2  (see README setup).")
PDF_OCR_PAGE_LIMIT = 10   # a receipt is a page or two; this keeps a stray 200-page PDF from stalling the read
def _pdf_reader(path):
    try: from pypdf import PdfReader
    except Exception: from PyPDF2 import PdfReader
    return PdfReader(path)
def pdf_text_layer(path):
    """The text a PDF already carries (emailed and downloaded receipts have it). '' for a scan."""
    return '\n'.join([(page.extract_text() or '') for page in _pdf_reader(path).pages])
def pdf_page_count(path):
    try: return len(_pdf_reader(path).pages)
    except Exception: return 0
_PDFIUM_LOCK = threading.Lock()   # every pypdfium2 call goes through this (see pdf_render_page)
def pdf_render_page(path, index=0, scale=2.0):
    """One PDF page drawn as a PIL image by pypdfium2 (optional install). Raises ImportError without it.
    PDFium must never be called from two threads at once, not even for different documents (pypdfium2's
    'Incompatibility with Threading'), and the Match window's preview and reader workers can both get here,
    so the whole open/render/convert/close runs under one lock."""
    import pypdfium2 as pdfium
    with _PDFIUM_LOCK:
        pdf = pdfium.PdfDocument(path)
        try: return pdf[index].render(scale=scale).to_pil()
        finally: pdf.close()
def pdf_embedded_images(path, index=0):
    """The pictures stored inside one PDF page, via pypdf (no extra install). A scanner or a phone 'save as PDF'
    usually stores the whole page as one picture, so this shows and reads a scan without pypdfium2."""
    out = []
    try:
        for item in _pdf_reader(path).pages[index].images:
            try:
                img = item.image
                if img is not None: out.append(img)
            except Exception: pass   # one odd image must not hide the others
    except Exception: pass
    return out
def pdf_page_images(path, index=0):
    """Pictures for one PDF page: pypdfium2's rendering when it is installed, else the page's embedded
    pictures via pypdf. [] when neither gives anything."""
    try: return [pdf_render_page(path, index)]
    except ImportError: pass
    except Exception: pass
    return pdf_embedded_images(path, index)
def pdf_preview_image(path, index=0):
    """The picture to show for one PDF page in the Match window, or None to show a message instead.
    pypdfium2's rendering is the real page. Without it, an embedded picture stands in for the page only when the
    page has no text layer (a scan): an emailed receipt's embedded pictures are its logo, not the page. Several
    pictures -> the largest, which on a scan is the page itself."""
    try:
        img = pdf_render_page(path, index); img.info['cb_rendered'] = True   # the whole page: no tile note needed
        return img
    except Exception: pass
    try:
        if (_pdf_reader(path).pages[index].extract_text() or '').strip(): return None
    except Exception: pass
    imgs = pdf_embedded_images(path, index)
    return max(imgs, key=lambda im: im.width * im.height) if imgs else None
TILE_MIN_SHARE = 0.10   # a picture under 10% of the largest one's area is a logo or stamp, not part of the page
def pdf_preview_note(path, index=0):
    """When a scan's page is stored as several real pictures (tiles), the preview shows only the largest; this
    says so. '' when there is one picture plus small logos. The caller skips it when pypdfium2 actually rendered the
    page (pdf_preview_image marks that image), not merely when pypdfium2 is installed: a render can still fail."""
    imgs = pdf_embedded_images(path, index)
    if len(imgs) < 2: return ''
    areas = [im.width * im.height for im in imgs]; big = max(areas)
    n = sum(1 for a in areas if a >= TILE_MIN_SHARE * big)
    return (f'This page is stored as {n} pictures; only the largest is shown here. '
            '"Open in default viewer" shows the whole page.') if n > 1 else ''
def receipt_text(path):
    """The one text reader for every receipt file. A PDF's own text layer first; a PDF without one (a scan)
    has its pages turned into pictures (pdf_page_images) and OCR'd; photos go straight to OCR. Never raises:
    a failure comes back as a plain sentence for the OCR box."""
    try:
        if path.lower().endswith('.pdf'):
            # A text layer pypdf can't extract (an odd font, a damaged content stream) counts as no text, so the
            # picture routes still get their turn instead of the read stopping at the error.
            try: text = pdf_text_layer(path)
            except Exception: text = ''
            if text.strip(): return text
            parts = []; got_image = False
            for i in range(min(pdf_page_count(path), PDF_OCR_PAGE_LIMIT)):
                for img in pdf_page_images(path, i):
                    got_image = True
                    t = ocr_image_text(img)
                    if t == OCR_INSTALL_HINT: return t
                    if t.strip() and t != NO_TEXT_IN_IMAGE: parts.append(t)
            if not got_image: return PDF_RENDER_HINT
            return '\n'.join(parts) if parts else "No text found in this PDF."
        return ocr_image_text(path)
    except Exception as e:
        return f"Text extraction failed: {e}"
def cards_for(user_id):
    """That user's cards, plus any left as everyone's. Two people's cards are different cards — matching
    one person's receipt against another's personal Visa would set the wrong payment type on their
    expense."""
    return S.rows('SELECT * FROM cards WHERE user_id=? OR user_id IS NULL ORDER BY last4', (user_id,))
def find_card_mentions(text):
    """Every (network, position) and (last4, position) the text contains, lowercased and de-duplicated."""
    t = q(text); low = t.lower()
    nets = [(name, m.start()) for name, pat in CARD_NETWORKS.items() for m in re.finditer(pat, low)]
    fours = []
    for pat in LAST4_PATTERNS:
        for m in re.finditer(pat, low):
            fours.append((m.group(1), m.start(1)))
    seen = set(); uniq = []
    for d, pos in fours:
        if (d, pos) in seen: continue
        seen.add((d, pos)); uniq.append((d, pos))
    return nets, uniq
# A MASKED number (****1234, xxxx1234) is a card by construction: nothing else on a receipt is printed with its
# digits blanked out, so a masked last four that matches one of your cards is enough on its own.
MASKED_LAST4 = '[*x#•·�]{2,}' + r'[\s-]*(\d{4})\b'  # stars, x's, bullets, OCR's replacement char
def detect_card(text, cards):
    """Match the OCR'd text against the cards set up in My cards. Returns (card_row, confidence, why) or
    (None, None, reason). Three tiers, most specific first; any tie is no guess at all:

    1. network + last four both in the text -> 'sure' when close together, 'likely' when far apart.
    2. a MASKED last four of one of your cards, network not named (or named and agreeing) -> 'likely'.
    3. a network RULE: a card row with no last four means "any card on this network is this payment type"
       (e.g. any Visa = personal, any Mastercard = the purchasing card). Fires only when exactly ONE network
       is named, so a "we accept Visa, Mastercard" footer never triggers it -> 'network'.
    A row owned by the receipt's user beats an everyone row for the same network rule."""
    nets, fours = find_card_mentions(text)
    if not nets and not fours: return None, None, 'no card details found in the text'
    numbered = [c for c in cards if q(c['last4']).strip()]
    rules = [c for c in cards if not q(c['last4']).strip()]
    # tier 1
    hits = []
    for c in numbered:
        last4 = q(c['last4']).strip(); net = q(c['network']).strip()
        d_pos = [p for d, p in fours if d == last4]
        n_pos = [p for n, p in nets if not net or n == net]
        if not d_pos or not n_pos: continue
        gap = min(abs(dp - np) for dp in d_pos for np in n_pos)
        hits.append((c, 'sure' if gap <= CARD_PROXIMITY else 'likely', gap))
    if hits:
        hits.sort(key=lambda h: h[2])
        if len(hits) > 1 and hits[0][2] == hits[1][2]:
            return None, None, 'more than one of your cards matches this text — set the payment type by hand'
        c, conf, gap = hits[0]
        why = f"{q(c['network']) or 'card'} ending {q(c['last4'])} found in the text"
        return c, conf, why + ('' if conf == 'sure' else ' (network and digits were far apart, so double-check)')
    # tier 2
    named = {n for n, _ in nets}
    masked = {m.group(1) for m in re.finditer(MASKED_LAST4, q(text).lower())}
    mhits = [c for c in numbered if q(c['last4']).strip() in masked
             and (not named or not q(c['network']).strip() or q(c['network']).strip() in named)]
    if len(mhits) > 1:
        return None, None, 'more than one of your cards matches this text — set the payment type by hand'
    if mhits:
        c = mhits[0]
        return c, 'likely', f"masked card number ending {q(c['last4'])} found (your {q(c['network']) or 'card'})"
    # tier 3
    if len(named) == 1:
        net = next(iter(named))
        cands = [c for c in rules if q(c['network']).strip() == net]
        own = [c for c in cands if c['user_id'] is not None]
        pick = own or cands
        if len(pick) == 1:
            c = pick[0]
            return c, 'network', (f"only {net} is named on the receipt (no card number of yours), and your rule "
                                  f"says any {net} means \"{q(c['payment_type'])}\"")
        if len(pick) > 1:
            return None, None, f'two of your rules cover any {net} card — set the payment type by hand'
    if len(named) > 1 and not fours:
        return None, None, 'several card networks are named and no card number, so no guess'
    if not nets: return None, None, 'found digits that could be a card, but nothing naming the network'
    if not fours: return None, None, 'found a card network, but no last four digits'
    return None, None, 'card details found, but none match a card you have set up'
CC_FEE_RATE = 0.03  # industry-standard credit-card surcharge used by the "Amount after CC fee" auto-calc
NO_REPORT = '(No report)'  # sentinel shown in the expense dialog's report dropdown = leave the expense unassigned
NO_TEMPLATE = '(none)'  # leading entry in the Apply-template dropdown = no template chosen, and the way back out of one
NEW_REPORT = '(none)'  # sentinel in the importer's merge picker = don't join an existing report

def report_choice_label(r):
    """How a report reads in a one-line picker. A filed report keeps its name but says so, because
    'which of these can I still add to' is the only question a report list has to answer."""
    return f"{q(r['name'])}   (filed)" if q(r['status'])=='Filed' else q(r['name'])
# Expense fields that make sense to bake into a reusable template. Per-instance fields (transaction date,
# attached file paths, invoice number, OCR text, missing-receipt ack) are intentionally excluded.
TEMPLATE_FIELDS = [
    ('vendor', 'Vendor'), ('amount', 'Amount'), ('amount_after_fee', 'Amount after CC fee'),
    ('currency', 'Currency'), ('status', 'Status'), ('expense_type_code', 'Expense type code'),
    ('expense_type_label', 'Expense type label'), ('business_purpose', 'Business purpose'),
    ('business_name', 'Business name'), ('city', 'City'), ('state', 'State'), ('country', 'Country'),
    ('payment_type', 'Payment type'), ('is_vendor_invoice', 'Is vendor invoice'),
    ('personal_no_reimburse', 'Personal / no reimburse'), ('comment', 'Comment'),
    ('loose_notes', 'Loose notes'), ('attendees', 'Attendees'),
]
TEMPLATE_BOOL_FIELDS = {'is_vendor_invoice', 'personal_no_reimburse'}
# Default templates seeded on first run. Vendor is always required in a template. Ships with common
# vendors but NO expense-type codes/labels — those are your org's internal data. Fill in each template's
# code + label (from your own expense_codes.csv) via the template editor or Save-as-Template.
TEMPLATE_SEED = [
    ('Uber ride', {'vendor': 'Uber', 'payment_type': PAYMENT_TYPES[0]}),
    ('Amazon order', {'vendor': 'Amazon', 'payment_type': PAYMENT_TYPES[0]}),
    ('ClickUp subscription', {'vendor': 'ClickUp', 'business_purpose': 'Productivity software', 'payment_type': PAYMENT_TYPES[0]}),
    ('Calendly subscription', {'vendor': 'Calendly', 'business_purpose': 'Scheduling software', 'payment_type': PAYMENT_TYPES[0]}),
    ('Doodle subscription', {'vendor': 'Doodle', 'business_purpose': 'Productivity software', 'payment_type': PAYMENT_TYPES[0]}),
    ('Staples office supplies', {'vendor': 'Staples', 'business_purpose': 'Office supplies', 'payment_type': PAYMENT_TYPES[0]}),
    ('Amazon Business office supplies', {'vendor': 'Amazon Business', 'business_purpose': 'Office supplies', 'payment_type': PAYMENT_TYPES[0]}),
]
# Seed templates added after the v2 top-up. Existing databases get just these once (seed_templates_v3), so a
# default the user deleted earlier stays deleted.
TEMPLATE_SEED_V3 = {'Amazon Business office supplies'}
# Recurring vendors pre-loaded on first run so they autocomplete and appear in the Vendor glossary without
# being typed by hand. Name only — the app learns each vendor's usual expense code the first time you file
# with it. (The public build ships this list empty; add your own recurring vendors here or in the glossary.)
VENDOR_SEED = []
APPDATA_ROOT = Path(os.getenv("APPDATA", str(Path.home())))
APP_DIR = APPDATA_ROOT / "ConcurBuddy"
LEGACY_APP_DIR = APPDATA_ROOT / "ExpenseStager"

def migrate_legacy_app_data(app_dir=APP_DIR, legacy_app_dir=LEGACY_APP_DIR):
    """Copy pre-rebrand local state forward once, preserving the old files as a rollback copy.

    A custom/synced database pointer stays pointed at the same file. Only the old default database is
    copied to the new Concur Buddy default path and repointed, so upgrades do not strand existing data.
    """
    app_dir = Path(app_dir); legacy_app_dir = Path(legacy_app_dir)
    app_dir.mkdir(parents=True, exist_ok=True)
    if not legacy_app_dir.exists() or legacy_app_dir.resolve() == app_dir.resolve():
        return False
    changed = False
    for name in ("db_location.txt", "local_settings.json"):
        old, new = legacy_app_dir / name, app_dir / name
        if old.exists() and not new.exists():
            shutil.copy2(old, new); changed = True
    old_default = legacy_app_dir / LEGACY_DB_NAME
    new_default = app_dir / DB_NAME
    if old_default.exists() and not new_default.exists():
        shutil.copy2(old_default, new_default); changed = True
    pointer = app_dir / "db_location.txt"
    if pointer.exists() and new_default.exists():
        try:
            if Path(pointer.read_text(encoding="utf-8").strip()).resolve() == old_default.resolve():
                pointer.write_text(str(new_default), encoding="utf-8"); changed = True
        except Exception:
            pass
    return changed

migrate_legacy_app_data()
DEFAULT_DB_PATH = APP_DIR / DB_NAME
# The DB itself can be relocated (e.g. to a Google-Drive-synced folder). Its location is recorded in a tiny
# pointer file that ALWAYS lives in the fixed %APPDATA% dir -- the DB can't store its own location (chicken/egg).
DB_POINTER = APP_DIR / "db_location.txt"

def read_db_pointer():
    try:
        p = DB_POINTER.read_text(encoding="utf-8").strip()
        return Path(p) if p else None
    except Exception:
        return None
def write_db_pointer(path):
    try: DB_POINTER.write_text(str(path), encoding="utf-8")
    except Exception: pass
def resolve_db_path():
    """Where the DB lives now: the pointer target if its parent folder is reachable, else the default."""
    p = read_db_pointer()
    if p and p.parent.exists(): return p
    return DEFAULT_DB_PATH
def first_run_needed():
    """True when there is no recorded DB and no default DB yet -- a genuine first launch."""
    return read_db_pointer() is None and not DEFAULT_DB_PATH.exists()

# inbox_path / receipt_root are MACHINE-SPECIFIC folders (a Drive mount is J:\ on one PC, C:\Users\x\My Drive
# on another). They must NOT live in the shared/synced DB, or a second machine inherits paths it can't use
# (attach then tries to mkdir a foreign C:\Users\<other-user>\... and dies with Access denied). So they live in
# a tiny per-machine JSON next to the DB pointer, in the fixed local %APPDATA% dir.
LOCAL_SETTINGS = APP_DIR / "local_settings.json"
LOCAL_DEFAULTS = {'inbox_path': str(Path.home() / 'Downloads'),
                  'receipt_root': str(Path.home() / 'Documents' / 'Expense Receipts')}
def read_local_settings():
    try: return json.loads(LOCAL_SETTINGS.read_text(encoding="utf-8"))
    except Exception: return {}
def write_local_settings(d):
    try: LOCAL_SETTINGS.write_text(json.dumps(d, indent=2), encoding="utf-8")
    except Exception: pass
def get_local_setting(key, default=None):
    v = read_local_settings().get(key)
    return v if v not in (None, '') else (default if default is not None else LOCAL_DEFAULTS.get(key, ''))
def set_local_setting(key, value):
    d = read_local_settings(); d[key] = value; write_local_settings(d)
def ensure_local_paths():
    """Seed this machine's local inbox/receipt paths once. If the (legacy) synced DB carried a path that actually
    exists here, adopt it; otherwise fall back to a safe, creatable local default (never a foreign machine's path)."""
    d = read_local_settings(); changed = False
    for key, default in LOCAL_DEFAULTS.items():
        if key not in d:
            legacy = S.get_setting(key) if S is not None else None
            d[key] = legacy if (legacy and os.path.exists(legacy)) else default
            changed = True
    if changed: write_local_settings(d)

def q(s): return '' if s is None else str(s)
def sql_literal_text(v):
    """A column default as PRAGMA table_info reports it ("'It''s'") -> plain text ("It's"); None -> ''."""
    v = q(v).strip()
    if len(v) >= 2 and v[0] == v[-1] == "'": v = v[1:-1].replace("''", "'")
    return v
def apply_org_settings(store):
    """Point the payment-type list at this database's corporate-card label. Index 0 means 'the corporate card'
    everywhere (new expenses, templates, card rules), so updating it in place reaches every user of the list."""
    PAYMENT_TYPES[0] = q(store.get_setting('corporate_card_label')).strip() or DEFAULT_CARD_LABEL
def today(): return date.today().isoformat()
def safe_filename(s):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', q(s)).strip()
    s = re.sub(r'\s+', ' ', s)
    return s[:120] or 'Unknown Vendor'
def money_part(amount):
    try: return f"{float(clean_number(amount)):.2f}"
    except Exception: return "0.00"
MONEY_FIELDS = ('amount', 'amount_after_fee')
def field_text(name, val):
    """How a stored value reads in an entry box: money always to the cent (4752.8 -> 4752.80), blanks stay blank."""
    return money_part(val) if name in MONEY_FIELDS and q(val).strip() else q(val)
def autofill_filename(n, total):
    """A unique-per-export name so successive exports never collide or overwrite each other.
    Everything in it is procedurally derived: a UTC stamp to the second, how many expenses the
    file holds, and their dollar total — e.g. staged_expenses_20260820T143012Z_7exp_1234.56.json."""
    stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')
    return f"staged_expenses_{stamp}_{n}exp_{total:.2f}.json"
def clean_number(s):
    """Coerce free-typed money text into a clean float string. Strips $, commas, spaces, stray chars;
    keeps digits, one dot, and a leading minus. '' / junk -> '0'. Used so numeric fields never store '1,405.00'."""
    s = q(s).strip()
    if not s: return '0'
    neg = s.lstrip().startswith('-')
    s = re.sub(r'[^0-9.]', '', s)            # drop $ , spaces letters etc.
    if s.count('.') > 1:                      # keep only the first dot
        head, _, tail = s.partition('.'); s = head + '.' + tail.replace('.', '')
    s = s.lstrip('0') or '0'                   # tidy leading zeros but keep one
    if s.startswith('.'): s = '0' + s
    if not re.search(r'\d', s): return '0'
    return ('-' + s) if neg else s
def _num_validate(proposed):
    """Tk validatecommand: allow only chars that can build a money value as the user types (digits . , $ -)."""
    return re.fullmatch(r'[-$ ]?[0-9,]*\.?[0-9]*', proposed or '') is not None
def open_path(path):
    if not path: return
    try:
        if sys.platform.startswith('win'): os.startfile(path)
        elif sys.platform == 'darwin': subprocess.Popen(['open', path])
        else: subprocess.Popen(['xdg-open', path])
    except Exception as e: messagebox.showerror("Open failed", str(e))
def open_folder(path, label='folder'):
    """Open a configured folder (inbox / receipt root). If it's unset or missing, guide the user instead
    of throwing a raw WinError — a Drive path that never synced is a config problem, not a crash."""
    if not path:
        messagebox.showinfo("Not set", f"No {label} is configured yet.\nSet it in Settings."); return
    p=Path(path)
    if not p.exists():
        if messagebox.askyesno("Folder missing", f"The {label} doesn't exist:\n{path}\n\nCreate it now?\n\n(If this is a Google Drive path, make sure Drive for desktop is running and pointing at the right location first — fix the path in Settings if not.)"):
            try: p.mkdir(parents=True, exist_ok=True)
            except Exception as e: messagebox.showerror("Couldn't create folder", str(e)); return
        else: return
    open_path(str(p))
def find_chrome():
    """Absolute path to Chrome, or None. Checked in the order a Windows box actually installs it:
    per-machine (both bitnesses), then per-user, then whatever is on PATH."""
    cands=[os.path.join(os.environ.get('PROGRAMFILES', r'C:\Program Files'), 'Google', 'Chrome', 'Application', 'chrome.exe'),
           os.path.join(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)'), 'Google', 'Chrome', 'Application', 'chrome.exe'),
           os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Google', 'Chrome', 'Application', 'chrome.exe')]
    for c in cands:
        if c and os.path.isfile(c): return c
    return shutil.which('chrome') or shutil.which('google-chrome') or shutil.which('chromium')

def open_concur(status=None):
    """Open Concur in CHROME specifically, not the OS default browser.

    The autofill extension is a Chrome extension. Opening Concur in Edge/Firefox gets you a Concur tab
    with none of the autofill this app exists to feed, which looks like the extension being broken. So
    launch Chrome by path, and fall back to the default browser only when Chrome genuinely isn't there —
    saying so, because a silent fallback is exactly the confusing case.
    `status` is an optional one-line reporter (App.flash_status)."""
    chrome=find_chrome()
    if chrome:
        try:
            subprocess.Popen([chrome, CONCUR_URL])
            if status: status('Opening Concur in Chrome')
            return True
        except Exception:
            pass  # fall through to the default browser rather than leaving the click dead
    webbrowser.open(CONCUR_URL)
    if status: status('Chrome not found — opened your default browser (the autofill extension is Chrome-only)')
    return False

def _path_parts(s):
    """Split a stored path into components regardless of separator or drive prefix."""
    return [c for c in re.split(r'[\\/]+', str(s)) if c and not c.endswith(':')]
def resolve_attachment(stored):
    """Re-anchor a stored attachment path onto THIS machine's receipt root.

    Attachment paths are saved absolute, so the prefix BEFORE the receipt root
    (drive letter, Windows username, Google-Drive mount point) differs per machine.
    But the folder tree UNDER the receipt root is synced identically across machines,
    so when the stored path doesn't resolve as-is we re-root its tail onto the current
    receipt root(s). Requires only that the receipt root points at the synced folder."""
    if not stored: return stored
    try:
        if os.path.exists(stored): return stored
    except Exception: return stored
    parts=_path_parts(stored)
    if not parts: return stored
    # THIS machine's receipt root comes first. It lives in local_settings.json; the DB's own receipt_root row is a
    # legacy value written by whichever PC created the DB (a foreign C:\Users\<other-user>\... path elsewhere).
    # Reading only the DB row meant every receipt attached on the other PC failed Open/OCR here (2026-09-23).
    anchors=[get_local_setting('receipt_root')]
    try:
        rr=S.get_setting('receipt_root')
        if rr: anchors.append(rr)
        for r in S.rows("SELECT receipt_root FROM users WHERE receipt_root IS NOT NULL AND receipt_root!=''"):
            if r[0]: anchors.append(r[0])
    except Exception: pass
    for anchor in anchors:
        for k in range(min(4,len(parts)),0,-1):  # try longest tail first (User/Year/file) down to just the filename
            try:
                cand=Path(anchor).joinpath(*parts[-k:])
                if cand.exists(): return str(cand)
            except Exception: pass
    # Self-heal a pointer to a deleted "<name> (2).ext" whose canonical original survives — the usual
    # aftermath of the old duplicate-on-reattach bug. Retry every anchor with the " (n)" stripped, then
    # look right next to the stored path itself in case only the exact copy was removed.
    mnum=re.match(r'^(.*) \(\d+\)(\.[^.]*)$', parts[-1])
    if mnum:
        canon_parts=parts[:-1]+[mnum.group(1)+mnum.group(2)]
        for anchor in anchors:
            for k in range(min(4,len(canon_parts)),0,-1):
                try:
                    cand=Path(anchor).joinpath(*canon_parts[-k:])
                    if cand.exists(): return str(cand)
                except Exception: pass
        try:
            sib=Path(stored).with_name(mnum.group(1)+mnum.group(2))
            if sib.exists(): return str(sib)
        except Exception: pass
    return stored  # no anchor matched -> hand back the original so the caller's error is truthful
def open_file_location(path):
    """Open the containing folder for an attached file, selecting the file where the OS supports it."""
    if not path: messagebox.showinfo("No file", "No file is attached."); return
    path=resolve_attachment(path)
    p=Path(path)
    if not p.exists(): messagebox.showinfo("Not found", f"File no longer exists:\n{path}"); return
    try:
        if sys.platform.startswith('win'): subprocess.Popen(f'explorer /select,"{p}"')
        elif sys.platform == 'darwin': subprocess.Popen(['open', '-R', str(p)])
        else: open_path(str(p.parent))
    except Exception as e: messagebox.showerror("Open failed", str(e))
def open_attachment(path):
    """Open an attached file ITSELF (in the OS default viewer), re-anchored to this machine's receipt root.
    Same friendly empty/missing handling as open_file_location, which opens the containing folder instead."""
    if not path: messagebox.showinfo("No file", "No file is attached."); return
    path=resolve_attachment(path)
    if not Path(path).exists(): messagebox.showinfo("Not found", f"File no longer exists:\n{path}"); return
    open_path(path)
def scrolled_text(parent, height):
    """A word-wrapped multi-line text box with its own vertical scrollbar, in a frame that stretches to fill
    its grid cell. Returns (frame, text) — grid the frame with sticky='nsew' and give its row weight so the
    box grows with the window. Fixes the "only a sliver visible" detail panes (comment/notes/attendees/OCR)."""
    f=ttk.Frame(parent); f.columnconfigure(0, weight=1); f.rowconfigure(0, weight=1)
    t=tk.Text(f, height=height, width=1, wrap='word'); t.grid(row=0, column=0, sticky='nsew')
    sb=ttk.Scrollbar(f, orient='vertical', command=t.yview); sb.grid(row=0, column=1, sticky='ns')
    t.configure(yscrollcommand=sb.set)
    return f, t
class VScrollFrame(ttk.Frame):
    """A form area that SCROLLS instead of squashing when the window is shorter than its content.

    Grid shrinks weighted rows first when a window is too short, so on a small laptop screen the multi-line
    boxes (Comment, Loose notes) collapsed to a sliver with their labels cut in half. Here the form lives on a
    canvas: it always gets at least its full requested height, and a scrollbar appears only when it doesn't fit.
    When there IS spare room the inner frame is stretched to fill it, so weighted rows still grow with the window.
    Put widgets in `.inner`; call `.fit_content()` once they're built so the dialog opens at the form's size."""
    SELF_SCROLLING = ('Text', 'Listbox', 'TCombobox', 'Treeview')
    def __init__(self, parent, **inner_kw):
        super().__init__(parent)
        self.columnconfigure(0, weight=1); self.rowconfigure(0, weight=1)
        self.canvas=tk.Canvas(self, highlightthickness=0, borderwidth=0, width=1, height=1)
        self.canvas.grid(row=0, column=0, sticky='nsew')
        self.vsb=ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self._yset)
        self.inner=ttk.Frame(self.canvas, **inner_kw)
        self._win=self.canvas.create_window(0, 0, window=self.inner, anchor='nw')
        self.canvas.bind('<Configure>', self._sync)
        top=self.winfo_toplevel()
        top.bind('<MouseWheel>', self._wheel, add='+')
        top.bind('<FocusIn>', self._reveal, add='+')  # Tab into an off-screen field scrolls it into view
    def _yset(self, first, last):
        """The canvas reports every scroll here. Besides the scrollbar, tell the window the form moved, so a
        floating suggestion list (FloatingListPicker) can follow its entry or close."""
        self.vsb.set(first, last)
        try: self.event_generate('<<FormScrolled>>', when='tail')
        except Exception: pass
    def fit_content(self):
        """Ask for the inner form's full natural size, so fit_to_screen sizes the dialog to the whole form."""
        self.inner.update_idletasks()
        self.canvas.configure(width=self.inner.winfo_reqwidth(), height=self.inner.winfo_reqheight())
    def _sync(self, e=None):
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height(); rh = self.inner.winfo_reqheight()
        h = max(ch, rh)
        self.canvas.itemconfigure(self._win, width=cw, height=h)
        self.canvas.configure(scrollregion=(0, 0, cw, h))
        if rh > ch + 1: self.vsb.grid(row=0, column=1, sticky='ns')
        else: self.vsb.grid_remove(); self.canvas.yview_moveto(0)
    def _inside(self, w):
        return isinstance(w, tk.Misc) and str(w).startswith(str(self.inner))
    def _wheel(self, e):
        if not self.vsb.winfo_ismapped() or not self._inside(e.widget): return
        if e.widget.winfo_class() in self.SELF_SCROLLING: return  # that box scrolls its own text
        self.canvas.yview_scroll(-1 if e.delta > 0 else 1, 'units')
    def _reveal(self, e):
        w = e.widget
        if not self.vsb.winfo_ismapped() or not self._inside(w): return
        try:
            y = w.winfo_rooty() - self.inner.winfo_rooty(); h = w.winfo_height()
            total = max(1, self.inner.winfo_height()); top = self.canvas.canvasy(0); view = self.canvas.winfo_height()
            if y < top: self.canvas.yview_moveto(max(0, y - 8) / total)
            elif y + h > top + view: self.canvas.yview_moveto(max(0, y + h + 8 - view) / total)
        except Exception: pass
def work_area():
    """The usable desktop rectangle EXCLUDING the taskbar (Windows SPI_GETWORKAREA), as (x, y, w, h).
    winfo_screenheight() ignores the taskbar, which is why a near-full-height dialog tucks under it."""
    try:
        import ctypes
        class RECT(ctypes.Structure):
            _fields_=[("left",ctypes.c_long),("top",ctypes.c_long),("right",ctypes.c_long),("bottom",ctypes.c_long)]
        r=RECT(); ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(r), 0)  # 0x0030 = SPI_GETWORKAREA
        if r.right>r.left and r.bottom>r.top: return (r.left, r.top, r.right-r.left, r.bottom-r.top)
    except Exception: pass
    return None
def fit_to_screen(win, min_w=700, min_h=480, margin=24):
    """Size a dialog to its content (capped to the taskbar-free work area) and CENTER it on its parent window,
    clamped to stay fully on-screen. Uses withdraw -> idle -> geometry -> deiconify (Tk best practice) so the
    window never flashes in the wrong spot first. Replaces the old fixed top-left +30+10 placement."""
    try: win.withdraw()
    except Exception: pass
    win.update_idletasks()
    wa = work_area()
    ax, ay, aw, ah = wa if wa else (0, 0, win.winfo_screenwidth(), win.winfo_screenheight()-48)
    w = max(min(win.winfo_reqwidth(),  aw-margin), min(min_w, aw-margin))
    h = max(min(win.winfo_reqheight(), ah-margin), min(min_h, ah-margin))
    parent = win.master
    try:
        if parent and parent.winfo_ismapped() and parent.winfo_width() > 1:
            cx = parent.winfo_rootx() + parent.winfo_width()//2; cy = parent.winfo_rooty() + parent.winfo_height()//2
        else: cx, cy = ax + aw//2, ay + ah//2
    except Exception: cx, cy = ax + aw//2, ay + ah//2
    x = max(ax, min(int(cx - w/2), ax + aw - w))  # clamp fully inside the work area (never under taskbar / off-top)
    y = max(ay, min(int(cy - h/2), ay + ah - h))
    win.geometry(f"{w}x{h}+{x}+{y}"); win.minsize(min(w, min_w), min(h, min_h))
    # Esc closes the dialog (standard Windows behavior). Dialogs with an unsaved-changes guard expose
    # a .close() method; Esc routes through it so edits are never silently discarded.
    win.bind('<Escape>', lambda e: getattr(win, 'close', win.destroy)())
    try: win.deiconify()
    except Exception: pass
    # Belt and braces: the numbers above are an ESTIMATE made before the window manager has placed the
    # window. Display scaling and title-bar/border height both make that estimate too tall, and the result
    # is a dialog whose bottom row (Save, Attach…) sits under the taskbar until you drag the window up.
    # So measure where it actually landed and correct: slide it up first, and only then shrink it.
    try:
        win.update_idletasks()
        h_now = win.winfo_height(); top = win.winfo_rooty(); chrome = max(0, top - win.winfo_y())
        overflow = (top + h_now) - (ay + ah)
        if overflow > 0:
            new_y = max(ay + chrome, top - overflow)
            room = (ay + ah) - new_y
            if room < h_now: win.geometry(f"{win.winfo_width()}x{room}")
            win.geometry(f"+{win.winfo_x()}+{max(ay, new_y - chrome)}")
    except Exception: pass

class FlowBar(ttk.Frame):
    """A row of buttons that WRAPS to additional rows when the window is too narrow, so buttons
    can never be clipped off the right edge at any width. Add buttons via .button(text, cmd),
    thin vertical group dividers via .separator(), and any pre-built widget via .attach()."""
    def __init__(self, master, pad=4, **kw):
        super().__init__(master, **kw); self.pad=pad; self.items=[]; self._reflow_job=None
        self.bind('<Configure>', self._reflow)
    def button(self, text, command):
        b=ttk.Button(self, text=text, command=command); self.items.append(b); self._queue_reflow(); return b
    def separator(self):
        s=ttk.Separator(self, orient='vertical'); s._flow_w=9  # small fixed slot in the flow
        self.items.append(s); self._queue_reflow(); return s
    def attach(self, widget):
        """Add an externally-created child widget (e.g. a Menubutton) into the wrap flow."""
        self.items.append(widget); self._queue_reflow(); return widget
    def _queue_reflow(self):
        """One pending idle reflow per bar, however many items were added; destroy() cancels it, so a bar torn
        down before the idle pass leaves no callback behind for Tk to complain about."""
        if self._reflow_job is None: self._reflow_job=self.after_idle(self._idle_reflow)
    def _idle_reflow(self):
        self._reflow_job=None; self._reflow()
    def destroy(self):
        if self._reflow_job is not None:
            try: self.after_cancel(self._reflow_job)
            except Exception: pass
            self._reflow_job=None
        super().destroy()
    def _reflow(self, e=None):
        width=self.winfo_width()
        if width<=1: width=self.winfo_reqwidth() or self.winfo_screenwidth()
        btnh=max([w.winfo_reqheight() for w in self.items if not isinstance(w, ttk.Separator)] or [26])
        x=y=rowh=0
        for w in self.items:
            sep=isinstance(w, ttk.Separator)
            ww=getattr(w, '_flow_w', None) or w.winfo_reqwidth(); wh=btnh if sep else w.winfo_reqheight()
            if x>0 and x+ww>width: x=0; y+=rowh+self.pad; rowh=0  # wrap to next row
            if sep and x==0: w.place_forget(); continue  # never lead a wrapped row with a divider
            if sep: w.place(x=x+ww//2, y=y+2, height=btnh-4)
            else: w.place(x=x, y=y)
            x+=ww+self.pad; rowh=max(rowh, wh)
        self.configure(height=y+rowh+self.pad+self._pad_v())
    def _pad_v(self):
        """The frame's OWN vertical ttk padding. `place` coordinates start after it, but -height sets the
        frame's total requested height — so leaving it out makes the bar request less room than its buttons
        occupy, and a dialog sized to its content clips the last few pixels of the button row."""
        p=self.cget('padding')
        if isinstance(p,str): p=p.split()
        try: p=[int(float(str(v))) for v in (p or ())]
        except Exception: return 0
        if not p: return 0
        if len(p)==1: return p[0]*2          # one value pads every side
        if len(p)>=4: return p[1]+p[3]       # left top right bottom
        return p[1]*2                        # 2 or 3 values: bottom mirrors top
class Tooltip:
    """Lightweight hover tooltip for any widget — used to explain non-obvious toolbar buttons in-app."""
    def __init__(self, widget, text):
        self.widget=widget; self.text=text; self.tip=None
        widget.bind('<Enter>', self._show, add='+'); widget.bind('<Leave>', self._hide, add='+')
    def _show(self, e=None):
        if self.tip or not self.text: return
        x=self.widget.winfo_rootx()+12; y=self.widget.winfo_rooty()+self.widget.winfo_height()+4
        self.tip=tk.Toplevel(self.widget); self.tip.wm_overrideredirect(True); self.tip.wm_geometry(f'+{x}+{y}')
        tk.Label(self.tip, text=self.text, justify='left', background='#ffffe0', relief='solid', borderwidth=1,
                 wraplength=320, padx=6, pady=3).pack()
    def _hide(self, e=None):
        if self.tip: self.tip.destroy(); self.tip=None
CHECKBOX_PX = 16  # tk Treeview has no checkbox column, so every row carries a small check-box IMAGE in the
# tree column (left-aligned, like Concur's own "Available Expenses" list). The images are drawn in code —
# no icon files to ship, and nothing to go missing in a frozen build.
def make_checkbox_images(master):
    """{False: empty box, True: ticked box} as PhotoImages. A fresh PhotoImage starts fully transparent
    and only the pixels we `put` become opaque, so the box sits cleanly on a selected (highlighted) row."""
    border, body, ticked, tick = '#5a5a5a', '#ffffff', '#1668b8', '#ffffff'
    imgs = {}
    for checked in (False, True):
        img = tk.PhotoImage(master=master, width=CHECKBOX_PX, height=CHECKBOX_PX)
        img.put(ticked if checked else body, to=(2, 2, 14, 14))  # box body
        for edge in [(2, 2, 14, 3), (2, 13, 14, 14), (2, 2, 3, 14), (13, 2, 14, 14)]:
            img.put(ticked if checked else border, to=edge)      # 1px outline
        if checked:
            for x, y in [(3, 7), (4, 8), (5, 9), (6, 8), (7, 7), (8, 6), (9, 5), (10, 4)]:
                img.put(tick, to=(x, y, x + 2, y + 2))           # the tick, 2px thick
        imgs[checked] = img
    return imgs
def is_within(child, parent):
    try: return parent and Path(child).resolve().parent == Path(parent).resolve() or str(Path(child).resolve()).startswith(str(Path(parent).resolve()) + os.sep)
    except Exception: return False

class Store:
    def __init__(self, path=None):
        self.path = Path(path) if path else resolve_db_path()
        self._connect()
    def _connect(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.con = sqlite3.connect(self.path); self.con.row_factory = sqlite3.Row; self.init()
    def relocate(self, new_dir, delete_old=False):
        """Move the live DB to new_dir (copying its data), repoint, and reconnect. Optionally remove the old file."""
        new_path = Path(new_dir) / DB_NAME; old = self.path
        try: self.con.commit(); self.con.close()
        except Exception: pass
        new_path.parent.mkdir(parents=True, exist_ok=True)
        if old.resolve() != new_path.resolve(): shutil.copy2(old, new_path)
        self.path = new_path; self._connect(); write_db_pointer(str(new_path))
        if delete_old and old.resolve() != new_path.resolve():
            try: old.unlink()
            except Exception: pass
        return new_path
    def use_existing(self, db_file):
        """Point at an already-existing DB elsewhere (e.g. a Drive-synced file on another device) and reconnect."""
        try: self.con.close()
        except Exception: pass
        self.path = Path(db_file); self._connect(); write_db_pointer(str(self.path))
        import_codes_if_present(); self.apply_favorite_bookmarks()
    def init(self):
        c=self.con.cursor()
        c.execute("CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT)")
        c.execute("CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL)")
        # Codes are NOT unique in Concur (one GL code can name several official expense types),
        # and the rule is that a code needs MULTIPLE identities: the official listing
        # AND the colloquial name accounting actually uses (searchable via `tags`, explained in `notes`).
        # So the key is (code, name), not code alone.
        c.execute("CREATE TABLE IF NOT EXISTS expense_codes(id INTEGER PRIMARY KEY, code TEXT, name TEXT, tags TEXT DEFAULT '', favorite INTEGER DEFAULT 0, notes TEXT DEFAULT '', UNIQUE(code,name))")
        c.execute("CREATE TABLE IF NOT EXISTS oracle_codes(id INTEGER PRIMARY KEY, code TEXT DEFAULT '', name TEXT, notes TEXT DEFAULT '', favorite INTEGER DEFAULT 0, UNIQUE(code,name))")
        # Cards you might pay with, so OCR can tell a personal swipe from the corporate one. last4+network
        # together are the key: two cards can share either half.
        # People who turn up on meal/event expenses. Concur's own import wants type code + last + first;
        # email is kept HERE because that is how you find an employee in Concur's search, not in the file.
        c.execute("CREATE TABLE IF NOT EXISTS contacts(id INTEGER PRIMARY KEY, last_name TEXT DEFAULT '', first_name TEXT DEFAULT '', "
                  "email TEXT DEFAULT '', company TEXT DEFAULT '', title TEXT DEFAULT '', atn_type TEXT DEFAULT 'SYSEMP', "
                  "notes TEXT DEFAULT '', favorite INTEGER DEFAULT 0, use_count INTEGER DEFAULT 0)")
        c.execute("CREATE UNIQUE INDEX IF NOT EXISTS contacts_key ON contacts(last_name,first_name,email)")
        c.execute("CREATE TABLE IF NOT EXISTS cards(id INTEGER PRIMARY KEY, user_id INTEGER, last4 TEXT NOT NULL, "
                  "network TEXT DEFAULT '', payment_type TEXT DEFAULT '', label TEXT DEFAULT '', UNIQUE(last4,network,user_id))")
        c.execute("CREATE TABLE IF NOT EXISTS vendors(name TEXT PRIMARY KEY, favorite INTEGER DEFAULT 0, notes TEXT DEFAULT '', last_code TEXT DEFAULT '', last_label TEXT DEFAULT '')")
        c.execute("""CREATE TABLE IF NOT EXISTS reports(
            id INTEGER PRIMARY KEY, user_id INTEGER, name TEXT NOT NULL, report_date TEXT, start_date TEXT, end_date TEXT,
            travel_purpose TEXT, travel_type TEXT DEFAULT 'No Travel', expense_group_id TEXT DEFAULT '',
            report_id TEXT, currency TEXT DEFAULT 'US, Dollar', approval_status TEXT DEFAULT 'Not Submitted', payment_status TEXT DEFAULT 'Not Paid',
            grant_type TEXT DEFAULT '(GL) Non-Grant', oracle_alias TEXT, expense_report_for TEXT, business_unit TEXT, comment TEXT,
            status TEXT DEFAULT 'Draft', created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
        c.execute("""CREATE TABLE IF NOT EXISTS expenses(
            id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL, report_id INTEGER, transaction_date TEXT NOT NULL, vendor TEXT NOT NULL,
            amount REAL DEFAULT 0, amount_after_fee REAL DEFAULT 0, currency TEXT DEFAULT 'USD', status TEXT DEFAULT 'Draft', doc_type TEXT DEFAULT 'Receipt',
            expense_type_code TEXT, expense_type_label TEXT, business_purpose TEXT, business_name TEXT, city TEXT, state TEXT, country TEXT DEFAULT 'US',
            payment_type TEXT DEFAULT 'Corporate Card', is_vendor_invoice INTEGER DEFAULT 0,
            personal_no_reimburse INTEGER DEFAULT 0, missing_receipt_ack INTEGER DEFAULT 0, comment TEXT, loose_notes TEXT,
            oracle_alias TEXT DEFAULT '', attendees TEXT, receipt_path TEXT, invoice_path TEXT, invoice_number TEXT DEFAULT '', ocr_text TEXT, filed_at TEXT, created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
        # A template is a named, reusable set of expense field values (stored as a JSON dict in `fields`); vendor is required.
        c.execute("""CREATE TABLE IF NOT EXISTS templates(
            id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, vendor TEXT NOT NULL DEFAULT '',
            fields TEXT DEFAULT '{}', is_default INTEGER DEFAULT 0, created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
        self.con.commit()
        # --- migrations for DBs created before these columns/statuses existed ---
        # expense_codes: rebuild old code-PK tables into the (code,name)-unique shape, keeping
        # favorites/tags/notes. SQLite can't alter a PK, so rename -> recreate -> copy -> drop.
        ccols=[r['name'] for r in self.rows("PRAGMA table_info(expense_codes)")]
        if 'id' not in ccols:
            self.execute("ALTER TABLE expense_codes RENAME TO expense_codes_old")
            self.execute("CREATE TABLE expense_codes(id INTEGER PRIMARY KEY, code TEXT, name TEXT, tags TEXT DEFAULT '', favorite INTEGER DEFAULT 0, notes TEXT DEFAULT '', UNIQUE(code,name))")
            self.execute("INSERT OR IGNORE INTO expense_codes(code,name,tags,favorite,notes) SELECT code,name,COALESCE(tags,''),COALESCE(favorite,0),COALESCE(notes,'') FROM expense_codes_old")
            self.execute("DROP TABLE expense_codes_old")
        # Drop old code-as-name placeholder rows once a real named row exists for the same code.
        self.execute("DELETE FROM expense_codes WHERE name=code AND EXISTS(SELECT 1 FROM expense_codes e2 WHERE e2.code=expense_codes.code AND e2.name<>e2.code)")
        # cards gained an owner (two people's cards are different cards). SQLite cannot alter a
        # UNIQUE constraint, so rebuild: rename -> recreate -> copy -> drop. Existing rows keep user_id NULL,
        # which reads as "everyone's", so nobody loses a card they had set up.
        if 'user_id' not in [r['name'] for r in self.rows("PRAGMA table_info(cards)")]:
            self.execute("ALTER TABLE cards RENAME TO cards_old")
            self.execute("CREATE TABLE cards(id INTEGER PRIMARY KEY, user_id INTEGER, last4 TEXT NOT NULL, network TEXT DEFAULT '', "
                         "payment_type TEXT DEFAULT '', label TEXT DEFAULT '', UNIQUE(last4,network,user_id))")
            self.execute("INSERT INTO cards(id,last4,network,payment_type,label) SELECT id,last4,network,payment_type,label FROM cards_old")
            self.execute("DROP TABLE cards_old")
        cols=[r['name'] for r in self.rows("PRAGMA table_info(expenses)")]
        if 'invoice_number' not in cols: self.execute("ALTER TABLE expenses ADD COLUMN invoice_number TEXT DEFAULT ''")
        if 'amount_after_fee' not in cols: self.execute("ALTER TABLE expenses ADD COLUMN amount_after_fee REAL DEFAULT 0")
        # An expense can be coded to an org alias on its own — most spend never becomes a report.
        if 'oracle_alias' not in cols: self.execute("ALTER TABLE expenses ADD COLUMN oracle_alias TEXT DEFAULT ''")
        # Set when a Concur export import creates or updates the expense. "Update existing" offers every
        # expense still without it, so one staged under a different amount can still be linked by hand.
        if 'export_matched_at' not in cols: self.execute("ALTER TABLE expenses ADD COLUMN export_matched_at TEXT DEFAULT ''")
        # Who still owes this expense's receipt ("Sam, from the shared travel account"). Shown on NEEDED rows and used to
        # group the Ask for Receipts list. Concur Buddy's own note: never written into a Concur file.
        if 'receipt_from' not in cols: self.execute("ALTER TABLE expenses ADD COLUMN receipt_from TEXT DEFAULT ''")
        # The personal payment type is named the way a Concur export names it, so an import and a hand entry agree.
        for tbl in ('expenses', 'cards'):   # a very old database may not have the column yet
            if 'payment_type' in [r['name'] for r in self.rows(f"PRAGMA table_info({tbl})")]:
                for r in self.rows(f"SELECT DISTINCT payment_type v FROM {tbl}"):   # a handful of values; Python decides
                    if normalize_payment(r['v']) != r['v']:
                        self.execute(f"UPDATE {tbl} SET payment_type=? WHERE payment_type=?", (PAYMENT_TYPES[1], r['v']))
        for r in self.rows("SELECT id,fields FROM templates"):
            new = normalize_template_fields(r['fields'])
            if new != r['fields']: self.execute("UPDATE templates SET fields=? WHERE id=?", (new, r['id']))
        ucols=[r['name'] for r in self.rows("PRAGMA table_info(users)")]
        if 'receipt_root' not in ucols: self.execute("ALTER TABLE users ADD COLUMN receipt_root TEXT DEFAULT ''")
        # Clean any money values stored as text (e.g. '1,405.00', '$59.69') from older builds into real numbers.
        for col in ('amount','amount_after_fee'):
            for r in self.rows(f"SELECT id,{col} v FROM expenses WHERE typeof({col})='text'"):
                self.execute(f"UPDATE expenses SET {col}=? WHERE id=?", (float(clean_number(r['v'])), r['id']))
        for old,new in STATUS_MIGRATE.items(): self.execute("UPDATE expenses SET status=? WHERE status=?", (new, old))
        if self.scalar('SELECT COUNT(*) FROM users') == 0:
            self.execute('INSERT INTO users(name) VALUES (?)', ('Me',))
        # Seed the default templates only when the table is empty, so a user-deleted default stays deleted.
        if self.scalar('SELECT COUNT(*) FROM templates') == 0:
            for name, fields in TEMPLATE_SEED:
                self.execute('INSERT OR IGNORE INTO templates(name,vendor,fields,is_default) VALUES(?,?,?,1)', (name, fields.get('vendor',''), json.dumps(fields)))
                self.add_template_vendor(fields.get('vendor',''), fields)
        # One-time top-up for DBs seeded by an older build that only had the single "Uber ride" default:
        # add the newer common-vendor templates once (guarded by a flag so a user who deletes one keeps it gone).
        elif self.get_setting('seed_templates_v2') is None:
            for name, fields in TEMPLATE_SEED:
                if not self.row('SELECT id FROM templates WHERE name=?', (name,)):
                    self.execute('INSERT INTO templates(name,vendor,fields,is_default) VALUES(?,?,?,1)', (name, fields.get('vendor',''), json.dumps(fields)))
                    self.add_template_vendor(fields.get('vendor',''), fields)
        if self.get_setting('seed_templates_v2') is None:
            self.set_setting('seed_templates_v2', '1')
        if self.get_setting('seed_templates_v3') is None:
            for name, fields in TEMPLATE_SEED:
                if name in TEMPLATE_SEED_V3 and not self.row('SELECT id FROM templates WHERE name=?', (name,)):
                    self.execute('INSERT INTO templates(name,vendor,fields,is_default) VALUES(?,?,?,1)', (name, fields.get('vendor',''), json.dumps(fields)))
                    self.add_template_vendor(fields.get('vendor',''), fields)
            self.set_setting('seed_templates_v3', '1')
        # One-time backfill: templates made before a template's vendor joined the vendor list (the "subscription
        # I use every month that isn't in my vendors" gap). Runs once per database, flag-guarded like the seeds
        # above, so a vendor you delete later stays deleted even while its template remains. Insert-only.
        if self.get_setting('vendors_from_templates_v1') is None:
            for r in self.rows('SELECT vendor,fields FROM templates ORDER BY id'):
                self.add_template_vendor(r['vendor'], r['fields'])
            self.set_setting('vendors_from_templates_v1', '1')
        # One-time seed of known recurring vendors, so they exist (and autocomplete) even in a DB created
        # before this list. Guarded by a flag so a vendor the user later deletes stays gone — same contract
        # as the template seed above.
        if self.get_setting('seed_vendors_v1') is None:
            for vname in VENDOR_SEED:
                self.execute('INSERT OR IGNORE INTO vendors(name) VALUES(?)', (vname,))
            self.set_setting('seed_vendors_v1', '1')
        for k,v in [('inbox_path', str(Path.home()/ 'Downloads')), ('receipt_root', str(Path.home()/ 'Documents' / 'Expense Receipts'))]:
            if self.get_setting(k) is None: self.set_setting(k,v)
        for code,name,notes in ORACLE_SEED:
            self.execute('INSERT OR IGNORE INTO oracle_codes(code,name,notes) VALUES(?,?,?)', (code,name,notes))
        pass  # legacy private-build data migrations removed in the public build
        self.heal_report_owners()
        self.seed_org_settings()
    def assign_to_report(self, eid, rid):
        """Put an expense in a report (Add to report, drag onto a report). It takes the report's user with it, so
        an assignment can never leave one person's expense inside another person's report. None takes it out of its
        report. A report that no longer exists changes nothing (returns False); one with no owner takes this one's."""
        if rid is None:
            self.execute('UPDATE expenses SET report_id=NULL WHERE id=?', (eid,)); return True
        rep = self.row('SELECT id, user_id FROM reports WHERE id=?', (rid,))
        if not rep: return False
        if rep['user_id'] is None:
            self.execute('UPDATE reports SET user_id=(SELECT user_id FROM expenses WHERE id=?) WHERE id=?', (eid, rid))
        self.execute('UPDATE expenses SET report_id=?, user_id=(SELECT user_id FROM reports WHERE id=?) WHERE id=?', (rid, rid, eid))
        return True
    def heal_report_owners(self):
        """An expense inside a report belongs to that report's user. Older builds could split them (changing a
        report's user in its window left its expenses behind), which mis-counted them, filed their receipts under
        the wrong person and dropped them from the report on Save. Repaired at every start; a no-op once clean.
        A report with no owner recorded first takes the owner of its earliest expense, so it can be healed too."""
        self.execute("UPDATE reports SET user_id=(SELECT e.user_id FROM expenses e WHERE e.report_id=reports.id ORDER BY e.id LIMIT 1) "
                     "WHERE user_id IS NULL AND EXISTS(SELECT 1 FROM expenses e WHERE e.report_id=reports.id)")
        self.execute("UPDATE expenses SET user_id=(SELECT r.user_id FROM reports r WHERE r.id=expenses.report_id) "
                     "WHERE report_id IS NOT NULL AND EXISTS(SELECT 1 FROM reports r WHERE r.id=expenses.report_id "
                     "AND r.user_id IS NOT NULL AND r.user_id<>expenses.user_id)")
    def seed_org_settings(self):
        """The organisation's corporate-card label and default Expense Group ID live in the settings table (Settings
        window), so they ride with the database instead of the build. Seeded once from this DB's OWN column
        defaults: a database created by a build that spelled them out keeps its wording after an update to a build
        with generic defaults, and a brand-new database gets this build's defaults."""
        for key, table, col in ORG_SETTING_COLUMNS:
            if self.get_setting(key) is None:
                dflt = next((r['dflt_value'] for r in self.rows(f'PRAGMA table_info({table})') if r['name'] == col), None)
                self.set_setting(key, sql_literal_text(dflt))
        apply_org_settings(self)
    def apply_favorite_bookmarks(self):
        """Flag the report-derived favorite codes. Run AFTER the CSV import so names come from the master list.
        A code with multiple official names gets ALL its rows starred (they share the GL code the reports used)."""
        # Retire any old code-as-name placeholder once the CSV import has supplied real named rows.
        self.execute("DELETE FROM expense_codes WHERE name=code AND EXISTS(SELECT 1 FROM expense_codes e2 WHERE e2.code=expense_codes.code AND e2.name<>e2.code)")
        for code in FAVORITE_CODES:
            if not self.row('SELECT 1 FROM expense_codes WHERE code=?', (code,)):  # placeholder only when truly unknown
                self.execute('INSERT INTO expense_codes(code,name) VALUES(?,?)', (code, code))
            self.execute('UPDATE expense_codes SET favorite=1 WHERE code=?', (code,))
    def execute(self, sql, params=()): cur=self.con.execute(sql, params); self.con.commit(); return cur
    def rows(self, sql, params=()): return self.con.execute(sql, params).fetchall()
    def row(self, sql, params=()): return self.con.execute(sql, params).fetchone()
    def scalar(self, sql, params=()):
        r=self.con.execute(sql, params).fetchone(); return None if r is None else r[0]
    def get_setting(self,k): return self.scalar('SELECT value FROM settings WHERE key=?',(k,))
    def set_setting(self,k,v): self.execute('INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)',(k,v))
    def upsert_vendor(self, name, code='', label=''):
        name=q(name).strip()
        if not name: return
        if self.row('SELECT 1 FROM vendors WHERE name=?', (name,)):
            if code: self.execute('UPDATE vendors SET last_code=?, last_label=? WHERE name=?', (code,label,name))
        else:
            self.execute('INSERT INTO vendors(name,last_code,last_label) VALUES(?,?,?)', (name,code,label))
    def add_template_vendor(self, vendor, fields=None):
        """A template's vendor joins the vendor list, carrying the template's expense type, so a vendor you only
        ever reach through a template (a monthly subscription) still autocomplete and shows in the glossary.
        Insert-only: a vendor already on the list keeps its own favorite, notes and remembered code."""
        name=q(vendor).strip()
        if not name: return
        if isinstance(fields, str):
            try: fields=json.loads(fields) if fields else {}
            except Exception: fields={}
        if not isinstance(fields, dict): fields={}
        self.execute('INSERT OR IGNORE INTO vendors(name,last_code,last_label) VALUES(?,?,?)',
                     (name, q(fields.get('expense_type_code')).strip(), q(fields.get('expense_type_label')).strip()))
    def upsert_contact(self, c):
        """Insert or top-up one contact. Never blanks a field you already filled in from a thinner paste."""
        row=self.row('SELECT * FROM contacts WHERE last_name=? AND first_name=? AND email=?',
                     (q(c.get('last_name')), q(c.get('first_name')), q(c.get('email'))))
        if not row and q(c.get('email')):
            row=self.row('SELECT * FROM contacts WHERE email=? AND email<>\'\'', (q(c.get('email')),))
        if row:
            for f in ('email','company','title','atn_type'):
                if q(c.get(f)).strip() and not q(row[f]).strip():
                    self.execute(f'UPDATE contacts SET {f}=? WHERE id=?', (q(c[f]).strip(), row['id']))
            return row['id'], False
        cur=self.execute('INSERT INTO contacts(last_name,first_name,email,company,title,atn_type) VALUES(?,?,?,?,?,?)',
                         (q(c.get('last_name')), q(c.get('first_name')), q(c.get('email')),
                          q(c.get('company')), q(c.get('title')), q(c.get('atn_type')) or 'SYSEMP'))
        return cur.lastrowid, True
    def add_oracle(self, text):
        text=q(text).strip()
        if not text: return
        code = text if text.replace('-','').isdigit() else ''
        name = '' if code else text
        # If the entered value already matches a known code or name, do nothing.
        if self.row('SELECT 1 FROM oracle_codes WHERE code=? OR name=?', (text, text)): return
        try: self.execute('INSERT OR IGNORE INTO oracle_codes(code,name) VALUES(?,?)', (code, name or text))
        except Exception: pass
    def get_templates(self): return self.rows('SELECT * FROM templates ORDER BY is_default DESC, name')
    def template_fields(self, name):
        """The saved field dict for a template name ({} if missing/corrupt/non-dict — e.g. a hand-edited
        config with "fields": null, which json.loads decodes to None without raising)."""
        r=self.row('SELECT fields FROM templates WHERE name=?', (name,))
        try: d=json.loads(r['fields']) if r and r['fields'] else {}
        except Exception: d={}
        return d if isinstance(d, dict) else {}
    def upsert_template(self, name, vendor, fields, is_default=None):
        """Create or replace a template BY NAME (used by Save-as-Template and config import). On a name
        collision this UPDATEs in place, so the existing row's id and is_default survive an overwrite
        (an INSERT OR REPLACE would silently drop a seeded default's star). is_default is preserved unless
        passed explicitly. `fields` is normalized to a dict so a null/non-dict import value can't poison it."""
        name=q(name).strip(); vendor=q(vendor).strip()
        if not name or not vendor: return False
        if not isinstance(fields, (str, dict)): fields={}
        body=normalize_template_fields(fields if isinstance(fields, str) else json.dumps(fields))  # an old export's payment name
        existing=self.row('SELECT id,is_default FROM templates WHERE name=?', (name,))
        if existing:
            flag=existing['is_default'] if is_default is None else is_default
            self.execute('UPDATE templates SET vendor=?,fields=?,is_default=? WHERE id=?', (vendor, body, flag, existing['id']))
        else:
            self.execute('INSERT INTO templates(name,vendor,fields,is_default) VALUES(?,?,?,?)', (name, vendor, body, is_default or 0))
        self.add_template_vendor(vendor, body)
        return True
    def update_template(self, tpl_id, name, vendor, fields):
        """Update an existing template BY ID (lets the editor rename without losing the row)."""
        self.execute('UPDATE templates SET name=?,vendor=?,fields=? WHERE id=?', (q(name).strip(), q(vendor).strip(), json.dumps(fields), tpl_id))
        self.add_template_vendor(vendor, fields)
_FIRST_RUN = first_run_needed()  # capture BEFORE the Store creates the default DB file
_SUPPRESS_PROMPTS = bool(os.getenv('CONCUR_BUDDY_SUPPRESS_PROMPTS'))  # set by selfcheck/headless tests to skip modal dialogs
S = None  # the live Store; created by open_store() (after the optional first-run location prompt)

def import_codes_if_present():
    for p in [Path('expense_codes.csv'), Path(__file__).with_name('expense_codes.csv')]:
        if p.exists():
            with p.open(newline='', encoding='utf-8-sig') as f:
                for r in csv.DictReader(f):
                    code,name,tags=r.get('code',''),r.get('name',''),r.get('tags','')
                    S.execute('INSERT OR IGNORE INTO expense_codes(code,name,tags) VALUES(?,?,?)',(code,name,tags))
                    # Backfill the CSV's category tag onto pre-existing rows that have no tags yet —
                    # user-entered tags (colloquial aliases) are never overwritten.
                    if tags: S.execute("UPDATE expense_codes SET tags=? WHERE code=? AND name=? AND (tags IS NULL OR tags='')",(tags,code,name))
            return
def open_store():
    global S
    S = Store()
    import_codes_if_present()
    S.apply_favorite_bookmarks()  # bookmark the report-derived codes now that the master list is loaded
    ensure_local_paths()  # migrate/seed this machine's own inbox + receipt-root paths (never from a foreign machine)
    return S
open_store()  # default startup; the GUI entrypoint re-runs the first-run prompt before this when launched directly

def report_folder(rid):
    """<receipt root>/<user>/Reports/<report name> — where a report's receipts are gathered."""
    r=S.row('SELECT r.name, u.name AS user, u.receipt_root FROM reports r JOIN users u ON u.id=r.user_id WHERE r.id=?',(rid,))
    if not r: return None
    root=q(r['receipt_root']).strip() or get_local_setting('receipt_root')
    if not root: return None
    return Path(root)/safe_filename(r['user'])/'Reports'/safe_filename(r['name'])
def collect_report_receipts(rid):
    """COPY every file attached to a report's expenses into that report's folder.

    Copies, never moves: the originals stay filed under User\\Year exactly where the database expects them,
    so this can run automatically without ever being the reason an attachment goes missing. Returns
    (folder, copied, skipped_already_there, missing_files)."""
    folder=report_folder(rid)
    if not folder: return None, 0, 0, []
    copied=already=0; missing=[]
    rows=S.rows('SELECT * FROM expenses WHERE report_id=?',(rid,))
    for e in rows:
        for field in ('receipt_path','invoice_path'):
            stored=q(e[field]).strip()
            if not stored: continue
            src=resolve_attachment(stored)
            if not src or not Path(src).exists(): missing.append(f"{q(e['vendor'])} ({'receipt' if field=='receipt_path' else 'invoice'})"); continue
            dest=folder/Path(src).name
            try:
                if dest.exists() and dest.stat().st_size==Path(src).stat().st_size: already+=1; continue
                folder.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src, dest); copied+=1
            except Exception: missing.append(f"{q(e['vendor'])} (could not copy)")
    return folder, copied, already, missing

def duplicate_expense(exp_id):
    """Duplicate an expense as a fresh Draft: drop the identity/lifecycle + attachment/OCR fields, keep the
    reusable data (vendor, amount, code, purpose, report grouping). Returns the new expense id."""
    src=dict(S.row('SELECT * FROM expenses WHERE id=?',(exp_id,)))
    for k in ('id','created_at','filed_at','receipt_path','invoice_path','ocr_text','missing_receipt_ack'): src.pop(k, None)
    src['status']='Draft'
    cols=list(src)
    return S.execute('INSERT INTO expenses('+','.join(cols)+') VALUES('+','.join(['?']*len(cols))+')', tuple(src[c] for c in cols)).lastrowid

# ---------------------------------------------------------------- Concur export (.xlsx) import
# The reverse of the filing flow: read a report exported OUT of Concur and reconcile it against what is
# already staged here. An .xlsx is just a zip of XML, so this is parsed with the standard library alone —
# the app keeps its "no installs" promise (openpyxl/pandas would break it).
CONCUR_COLUMNS = {  # normalised export header -> expense field ('_' names are handled specially below)
    'date': 'transaction_date', 'transaction date': 'transaction_date', 'expense date': 'transaction_date',
    'vendor details': 'vendor', 'vendor': 'vendor', 'vendor name': 'vendor', 'merchant': 'vendor', 'merchant name': 'vendor',
    'requested': 'amount', 'amount': 'amount', 'transaction amount': 'amount', 'approved': 'amount', 'expense amount': 'amount',
    'payment type': 'payment_type', 'currency': 'currency', 'expense type': '_expense_type', 'expense type name': '_expense_type',
    'business purpose': 'business_purpose', 'purpose': 'business_purpose', 'business name': 'business_name',
    'city': 'city', 'city of purchase': 'city', 'location': 'city', 'state': 'state', 'country': 'country',
    'comment': 'comment', 'comments': 'comment', 'attendees': 'attendees',
    'is this a vendor invoice': 'is_vendor_invoice', 'vendor invoice': 'is_vendor_invoice',
    'personal expense (do not reimburse)': 'personal_no_reimburse', 'personal expense': 'personal_no_reimburse',
    'missing receipt acknowledgment form attached': 'missing_receipt_ack', 'missing receipt acknowledgment': 'missing_receipt_ack',
    'missing receipt affidavit': 'missing_receipt_ack', 'missing receipt declaration': 'missing_receipt_ack',
    'receipt': '_receipt_in_concur', 'receipt status': '_receipt_in_concur', 'report name': '_report_name',
}
# Concur greys these out on the expense form because they arrive from the card feed and nothing in Concur
# (or here) can edit them. The export is therefore the authoritative copy: a merge always takes them from
# the file. They are shown before you apply, but never asked about — there is nothing to decide.
CARD_FIELDS = ('transaction_date', 'vendor', 'amount', 'payment_type', 'currency')
# Everything else in an export IS editable in Concur, so a filled-in Concur Buddy value that disagrees is a
# real conflict and the user picks a side. Empty here = just take the export's value.
MERGE_FIELDS = ('business_purpose', 'business_name', 'city', 'state', 'country', 'comment', 'attendees',
                'is_vendor_invoice', 'personal_no_reimburse', 'missing_receipt_ack')
# The expense type's code and its name are two halves of ONE fact, so they are decided TOGETHER under the
# pseudo-field '_expense_type'. Deciding them apart would let "keep my code" + "take their name" mint a
# code/name pair that exists in neither system (one code carrying another type's official name).
TYPE_PAIR = ('expense_type_code', 'expense_type_label')
FIELD_LABELS = {'_expense_type': 'Expense type', 'transaction_date': 'Transaction date', 'vendor': 'Vendor name', 'amount': 'Amount',
                'payment_type': 'Payment type', 'currency': 'Currency', 'expense_type_code': 'Expense type code',
                'expense_type_label': 'Expense type', 'business_purpose': 'Business purpose', 'business_name': 'Business name',
                'city': 'City', 'state': 'State', 'country': 'Country', 'comment': 'Comment', 'attendees': 'Attendees',
                'is_vendor_invoice': 'Is a vendor invoice', 'personal_no_reimburse': 'Personal / no reimburse',
                'missing_receipt_ack': 'Missing receipt acknowledgment'}
# Several headers mean "amount". When an export carries more than one, the charge wins (it is what a staged
# expense records and what matching anchors on; Approved can be cut by an approver) and the rest go to _extra.
AMOUNT_HEADER_ORDER = ('transaction amount', 'requested', 'expense amount', 'amount', 'approved')
MATCH_DAY_WINDOW = 0  # how far apart two dates can be and still be PROPOSED as the same charge (same day only)
# Receipt match window (specs/receipt-match.md). Looser than the import on purpose: a paper receipt often shows
# the pre-tip amount and a date a day or two off the card's. Model defaults, not measured; retune here.
RECEIPT_DATE_WINDOW = 3      # days between a receipt date and the expense date
RECEIPT_TIP_MAX = 0.25       # the expense may be up to 25% above a receipt amount (the tip)
RECEIPT_ROUND_SLACK = 1.00   # ...or within a dollar of it either way (rounding, a small fee)
RECEIPT_MAX_SUGGESTIONS = 8
RECEIPT_DATE_RANGE = 400     # dates further than this from today are not receipt dates (a phone number, a "since 1998")
def _col_index(ref):
    n = 0
    for ch in ref: n = n * 26 + (ord(ch) - 64)
    return n - 1
def _col_name(i):
    s = ''; i += 1
    while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
    return s
def read_xlsx(path):
    """Minimal .xlsx reader: first worksheet -> list of rows, each a list of cell strings. Stdlib only."""
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    with zipfile.ZipFile(path) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall(f'{ns}si'):
                shared.append(''.join(t.text or '' for t in si.iter(f'{ns}t')))
        sheets = sorted(n for n in z.namelist() if n.startswith('xl/worksheets/') and n.endswith('.xml'))
        if not sheets: raise ValueError('no worksheet found in this .xlsx')
        sheet = ET.fromstring(z.read(sheets[0]))
    rows = []
    for row in sheet.iter(f'{ns}row'):
        cells = {}
        for c in row.findall(f'{ns}c'):
            col = re.match(r'[A-Z]+', c.get('r') or 'A').group(0)
            t = c.get('t'); inline = c.find(f'{ns}is'); v = c.find(f'{ns}v')
            if inline is not None: val = ''.join(x.text or '' for x in inline.iter(f'{ns}t'))
            elif v is None or v.text is None: val = ''
            elif t == 's': val = shared[int(v.text)] if int(v.text) < len(shared) else ''
            else: val = v.text
            cells[col] = val.strip()
        width = max((_col_index(k) for k in cells), default=-1) + 1
        rows.append([cells.get(_col_name(i), '') for i in range(width)])
    return rows
def parse_export_money(s):
    """'$1,405.00' -> 1405.0 ; '($23.00)' -> -23.0 (Concur brackets credits/refunds rather than signing them)."""
    s = q(s).strip()
    v = float(clean_number(s) or 0)
    return -abs(v) if (s.startswith('(') and s.endswith(')')) else v
EXPORT_DATE_FORMATS = ('%m/%d/%Y', '%Y-%m-%d', '%m/%d/%y', '%d %b %Y', '%b %d, %Y')
RECEIPT_DATE_FORMATS = EXPORT_DATE_FORMATS + ('%d %B %Y', '%B %d, %Y')   # receipts also spell the month out
def parse_export_date(s):
    """Concur exports MM/DD/YYYY text; a sheet edited in Excel can hand back a serial number instead."""
    s = q(s).strip()
    if re.fullmatch(r'\d{1,6}(\.\d+)?', s):
        try: return (date(1899, 12, 30) + timedelta(days=int(float(s)))).isoformat()
        except Exception: return ''
    for fmt in EXPORT_DATE_FORMATS:
        try: return datetime.strptime(s, fmt).date().isoformat()
        except ValueError: pass
    return s
def _yes(s): return q(s).strip().lower()[:1] in ('y', 't', '1', 'x')
def parse_concur_export(path):
    """A Concur report export -> (rows, report_name, unknown_headers).

    Each row is a dict of expense fields plus `_receipt_in_concur` (Concur's own Yes/No receipt column)
    and `_extra` — any column this app has no field for, kept so an import never silently drops data."""
    raw = read_xlsx(path)
    head = head_raw = None; rows = []; unknown = []
    for cells in raw:
        cells = [q(c).strip() for c in cells]
        if not any(cells): continue
        if head is None:  # first non-empty row is the header
            head_raw = cells
            head = [re.sub(r'\s+', ' ', c.lower()).strip(' *') for c in cells]
            unknown = [r for r, h in zip(head_raw, head) if h and h not in CONCUR_COLUMNS]
            amount_cols = [head.index(h) for h in AMOUNT_HEADER_ORDER if h in head]
            continue
        # Per row: the first amount column, in preference order, that this row actually fills.
        amount_col = next((i for i in amount_cols if i < len(cells) and cells[i]), None)
        row = {'_extra': {}, '_receipt_in_concur': None}
        for i, val in enumerate(cells):
            h = head[i] if i < len(head) else ''
            if not h or not val: continue
            f = CONCUR_COLUMNS.get(h)
            if f is None or (f == 'amount' and i != amount_col): row['_extra'][head_raw[i]] = val
            elif f == 'transaction_date': row[f] = parse_export_date(val)
            elif f == 'amount': row[f] = parse_export_money(val)
            elif f == '_receipt_in_concur': row[f] = _yes(val)
            elif f in ('is_vendor_invoice', 'personal_no_reimburse', 'missing_receipt_ack'): row[f] = 1 if _yes(val) else 0
            elif f == '_expense_type':
                # "12345-SOME EXPENSE TYPE" -> ('12345', 'SOME EXPENSE TYPE'). Split on the FIRST
                # hyphen only, and never inside the code: type names carry hyphens of their own.
                m = re.match(r'\s*([0-9][0-9.]*)\s*[-–]\s*(.+)$', val)
                row['expense_type_code'], row['expense_type_label'] = (m.group(1), m.group(2).strip()) if m else ('', val)
            else: row[f] = val
        # Total/footer rows carry neither a vendor nor a date — they are not expenses.
        if not row.get('vendor') and not row.get('transaction_date'): continue
        rows.append(row)
    name = q(rows[0].get('_report_name')) if rows and rows[0].get('_report_name') else Path(path).stem
    return rows, re.sub(r'\s+', ' ', name.replace('_', ' ')).strip(), unknown
def vendor_similarity(a, b):
    """0..1 likeness of two vendor strings, ignoring case/punctuation. The card feed's descriptor rarely
    matches what you typed ('EXAMPLE PARKING 123' vs 'Sample Parking'), so this only RANKS candidates."""
    norm = lambda s: re.sub(r'[^a-z0-9 ]', ' ', q(s).lower()).strip()
    return difflib.SequenceMatcher(None, norm(a), norm(b)).ratio()
def date_gap(a, b):
    try: return abs((date.fromisoformat(q(a)[:10]) - date.fromisoformat(q(b)[:10])).days)
    except Exception: return 999
def match_concur_row(row, expenses, taken=()):
    """Rank staged expenses as candidates for one imported row, best first.

    AMOUNT is the anchor: at this volume a to-the-cent match is close to unique, so only same-amount rows
    are candidates at all. Date distance and vendor similarity merely ORDER them — they never promote a
    row whose amount differs. Returns [(expense, days_apart, vendor_similarity), ...]."""
    cents = round(float(row.get('amount') or 0) * 100)
    out = [(e, date_gap(row.get('transaction_date'), e['transaction_date']), vendor_similarity(row.get('vendor'), e['vendor']))
           for e in expenses if e['id'] not in taken and round(float(e['amount'] or 0) * 100) == cents]
    out.sort(key=lambda t: (t[1], -t[2]))
    return out
# Receipt match window helpers (specs/receipt-match.md, steps 2-4). Every amount and every date on the
# receipt is used; nothing here picks "the total" (ROADMAP item 14 fences that off).
_DATE_SHAPED = re.compile(r'\b\d{1,4}[./-]\d{1,2}[./-]\d{2,4}\b')
_MONEY = re.compile(r'(?<![\d.,/-])\$?(\d{1,3}(?:,\d{3})+|\d+)\.(\d{2})(?![\d,/]|[.-]\d)')
def money_values(text):
    """Every dollar figure on a receipt, in order, duplicates dropped. A value must show cents, and date-shaped
    tokens are blanked first, so '11.04.2026', a card's last four, a phone number or a ZIP never read as money."""
    out = []
    for whole, cents in _MONEY.findall(_DATE_SHAPED.sub(' ', q(text))):
        v = round(float(whole.replace(',', '') + '.' + cents), 2)
        if v not in out: out.append(v)
    return out
_MONTH_WORD = r'[A-Za-z]{3,9}'
_DATE_PATTERNS = [
    (re.compile(r'\b(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})\b'), lambda g: f'{g[0]}/{g[1]}/{g[2]}'),
    (re.compile(r'\b(\d{4})-(\d{1,2})-(\d{1,2})\b'), lambda g: f'{g[0]}-{int(g[1]):02d}-{int(g[2]):02d}'),
    (re.compile(r'\b(' + _MONTH_WORD + r')\.? (\d{1,2}),? (\d{4})\b'), lambda g: f'{g[0]} {g[1]}, {g[2]}'),
    (re.compile(r'\b(\d{1,2}) (' + _MONTH_WORD + r')\.?,? (\d{4})\b'), lambda g: f'{g[0]} {g[1]} {g[2]}'),
]
def _receipt_date(s):
    for cand in (s, re.sub(r'\b([A-Za-z]{3})[A-Za-z]*\b', r'\1', s)):   # 'Sept 3, 2026' -> 'Sep 3, 2026'
        for fmt in RECEIPT_DATE_FORMATS:
            try: return datetime.strptime(cand, fmt).date()
            except ValueError: pass
    return None
def text_dates(text, today=None):
    """Every date on a receipt (ISO strings, in order, no repeats) that falls within RECEIPT_DATE_RANGE days
    of today. Reads MM/DD/YYYY, MM/DD/YY, YYYY-MM-DD, 'Oct 3, 2026', '3 Oct 2026' and 'October 3, 2026'."""
    t = today or date.today()
    if isinstance(t, str): t = date.fromisoformat(t[:10])
    found = []
    for rx, shape in _DATE_PATTERNS:
        for m in rx.finditer(q(text)):
            d = _receipt_date(shape(m.groups()))
            if d and abs((d - t).days) <= RECEIPT_DATE_RANGE: found.append((m.start(), d.isoformat()))
    out = []
    for _, iso in sorted(found):
        if iso not in out: out.append(iso)
    return out
def nice_receipt_date(iso):
    """'2026-11-03' -> 'Tue Nov 3, 2026'; anything unreadable comes back as given."""
    try: d = date.fromisoformat(q(iso)[:10]); return f'{d:%a} {d:%b} {d.day}, {d.year}'
    except Exception: return q(iso)
def _field(e, k):
    try: return e[k]
    except (KeyError, IndexError): return None
def _gap_words(gap):
    return 'same day' if gap == 0 else ('1 day apart' if gap == 1 else f'{gap} days apart')
_VENDOR_NOISE = {'the', 'inc', 'llc', 'ltd', 'corp', 'trip', 'tst', 'www', 'com', 'and', 'pos', 'store'}
def vendor_on_receipt(vendor, text):
    """True when a real word of the expense's vendor (3+ letters, not 'TRIP'/'TST'/'INC'...) appears anywhere on the
    receipt. Card descriptors are messy ('TST* SAMPLE NOODLES', 'RIDESHARE *TRIP'), but one word nearly always survives."""
    words = set(re.findall(r'[a-z]{3,}', q(text).lower()))
    return any(t in words for t in re.findall(r'[a-z]{3,}', q(vendor).lower()) if t not in _VENDOR_NOISE)
def receipt_amount_fit(amt, amounts):
    """(exact, near): the receipt amount equal to the expense to the cent, else the closest receipt amount the
    expense may be a tip above (up to RECEIPT_TIP_MAX) or a rounding of (RECEIPT_ROUND_SLACK either way). The one
    amount rule the ranking, the fit column and the green highlight all use."""
    amt = round(float(amt or 0), 2)
    if amt <= 0: return None, None
    exact = next((a for a in amounts if round(a * 100) == round(amt * 100)), None)
    if exact is not None: return exact, None
    fits = [a for a in amounts if (0 < amt - a <= a * RECEIPT_TIP_MAX + 0.005) or abs(amt - a) <= RECEIPT_ROUND_SLACK + 0.005]
    # Ties go to the smaller amount (a tip on top of it), so the answer never depends on the order amounts came in:
    # the ranking passes them in receipt order, the highlight largest first.
    return None, (min(fits, key=lambda a: (abs(amt - a), a)) if fits else None)
def receipt_match_marks(text, amounts, dates, e):
    """The three short 'fit' cells the match list shows for one expense: (amount, date, vendor). Plain marks a
    reader scans down a column instead of a sentence per row. amounts/dates are money_values/text_dates of text."""
    exact, near = receipt_amount_fit(_field(e, 'amount'), amounts)
    am = '✓ exact' if exact is not None else (f'≈ ${near:,.2f}' if near is not None else ('✗' if amounts else '—'))
    gap = min((date_gap(d, _field(e, 'transaction_date')) for d in dates), default=999)
    dm = '—' if gap >= 999 else ('✓ same day' if gap == 0 else (f'✓ {_gap_words(gap)}' if gap <= RECEIPT_DATE_WINDOW else f'✗ {gap} days'))
    return am, dm, '✓' if vendor_on_receipt(_field(e, 'vendor'), text) else '—'
def match_sort_keys(e, vals, amounts, dates):
    """Sort keys for one Match-window row, per column: (missing, value). Missing values sort last both ways;
    the fit columns sort best fit first. vals is the row as shown; amounts/dates are what the receipt shows."""
    def text(s): s=q(s).strip(); return (s=='', s.casefold())
    amt=round(float(_field(e, 'amount') or 0), 2)
    exact, near = receipt_amount_fit(amt, amounts)
    amt_fit = 0 if exact is not None else (1+abs(near-amt) if near is not None else None)
    gap = min((date_gap(d, _field(e, 'transaction_date')) for d in dates), default=999)
    return {'date': text(vals[0]), 'vendor': text(vals[1]), 'amount': (False, amt),
            'amt_fit': (amt_fit is None, amt_fit or 0), 'date_fit': (gap >= 999, gap),
            'vendor_fit': (False, 0 if vals[5] == '✓' else 1), 'report': text(vals[6])}
def rank_receipt_matches(text, expenses, today=None):
    """Open expenses that fit a receipt, best first: [(expense, tier, why)], at most RECEIPT_MAX_SUGGESTIONS.

    Tier 1: an amount equals the expense to the cent AND a date is within RECEIPT_DATE_WINDOW days.
    Tier 2: the amount equals to the cent, but no date on the receipt is in the window. When the receipt shows
            dates and none is close, the vendor must also be on the receipt (a $4.00 line on another day's
            receipt is otherwise a coincidence).
    Tier 3: the expense is up to RECEIPT_TIP_MAX above a receipt amount (tip) or within RECEIPT_ROUND_SLACK
            either way, AND a date is in the window, AND the vendor is on the receipt. Without that last test any
            ride or coffee within a dollar of some line on an unrelated receipt was suggested.
    Tier 4: the receipt shows no amount at all, but a date matches the expense date exactly.
    Within a tier: the smaller date gap first, then the vendor most like the top of the receipt.
    Filed expenses and ones that already have a receipt are never suggested."""
    amounts = money_values(text); dates = text_dates(text, today)
    head = '\n'.join(q(text).splitlines()[:5])
    out = []
    for e in expenses:
        if q(_field(e, 'status')) == 'Filed' or q(_field(e, 'receipt_path')).strip(): continue
        amt = round(float(_field(e, 'amount') or 0), 2)
        gap = min((date_gap(d, _field(e, 'transaction_date')) for d in dates), default=None)
        if gap is not None and gap >= 999: gap = None
        in_window = gap is not None and gap <= RECEIPT_DATE_WINDOW
        named = vendor_on_receipt(_field(e, 'vendor'), text)
        exact, near = receipt_amount_fit(amt, amounts)
        when = _gap_words(gap) if in_window else ('no date on the receipt' if not dates else 'no date on the receipt is close')
        if exact is not None and in_window:
            tier, why = 1, f'${exact:,.2f} on the receipt = this expense; {when}'
        elif exact is not None and (named or not dates):
            tier, why = 2, f'${exact:,.2f} on the receipt = this expense; {when}'
        elif near is not None and in_window and named:
            tier, why = 3, f'${near:,.2f} on the receipt, this expense is ${amt:,.2f} (tip or rounding?); {when}'
        elif not amounts and gap == 0:
            tier, why = 4, 'same date; the receipt shows no amount'
        else: continue
        out.append((e, tier, why, gap if gap is not None else 999, vendor_similarity(_field(e, 'vendor'), head)))
    out.sort(key=lambda t: (t[1], t[3], -t[4]))
    return [(e, tier, why) for e, tier, why, _, _ in out[:RECEIPT_MAX_SUGGESTIONS]]
def receipt_match_pool(user_id=None, all_users=False):
    """The expenses a receipt can be matched to: not Filed, no receipt attached yet, and (unless all_users)
    belonging to the given user. Carries the report name for the match list."""
    sql = ("SELECT e.*, r.name AS report_name, u.name AS user_name FROM expenses e "
           "LEFT JOIN reports r ON r.id=e.report_id LEFT JOIN users u ON u.id=e.user_id "
           "WHERE COALESCE(e.status,'')<>'Filed' AND TRIM(COALESCE(e.receipt_path,''))=''")
    args = ()
    if not all_users:
        sql += " AND e.user_id=?"; args = (user_id,)
    return S.rows(sql + " ORDER BY e.transaction_date DESC, e.id DESC", args)
def propose_matches(rows, expenses):
    """For every imported row: (candidates, index of the proposed merge or None for "add as new").

    A same-amount row is only PROPOSED when its date is within MATCH_DAY_WINDOW, i.e. the same day. A
    month-wide window folded a monthly charge into last month's still-open expense (user report,
    2026-10-14), and a lookalike vendor name can't help: a subscription is the same vendor at the same
    amount every month. A same-amount expense on another date is still listed for review, one click away;
    a wrong default there costs a visible extra row, where a wrong merge silently rewrites an old expense.
    Pairs are claimed closest-date-first across the WHOLE file,
    not in file order, so two identical charges each land on their own nearest expense. One staged expense
    absorbs at most one row; anything left over defaults to new, with its candidates one click away."""
    ranked = [match_concur_row(r, expenses) for r in rows]
    # A row with no amount has no anchor: it reads as $0 and would claim an amount-less staged expense.
    pairs = sorted((gap, -sim, i, e['id']) for i, cands in enumerate(ranked)
                   if q(rows[i].get('amount')).strip() for e, gap, sim in cands if gap <= MATCH_DAY_WINDOW)
    claimed = {}; taken = set()
    for _, _, i, eid in pairs:
        if i in claimed or eid in taken: continue
        claimed[i] = eid; taken.add(eid)
    out = []
    for i, cands in enumerate(ranked):
        mine = claimed.get(i)
        cands = [c for c in cands if c[0]['id'] == mine or c[0]['id'] not in taken]  # never offer another row's match
        out.append((cands, next((k for k, c in enumerate(cands) if c[0]['id'] == mine), None)))
    return out
def plan_pool(plan):
    """Everything an import row can update: its same-amount candidates first, then the expenses no export has
    matched yet ('others'). `cand_index` indexes this list."""
    return plan['candidates'] + plan.get('others', [])
def plan_target(plan):
    """The staged expense an import row will update."""
    return plan_pool(plan)[plan['cand_index']][0]
def merge_plan(row, exp):
    """What merging `row` into staged expense `exp` would do, as (card, conflicts, fills) — each a list of
    (field, staged_value, export_value):
      card      — card-fed fields the export overrules outright (no decision to make);
      conflicts — editable fields where BOTH sides have a value and they differ (the user picks a side);
      fills     — editable fields empty here that the export can fill in for free."""
    card, conflicts, fills = [], [], []
    for f in CARD_FIELDS:
        if f not in row or row[f] in ('', None): continue
        old, new = exp[f] if f in exp.keys() else '', row[f]
        if f == 'amount':
            if round(float(old or 0) * 100) == round(float(new) * 100): continue
            old, new = money_part(old), money_part(new)
        elif q(old).strip() == q(new).strip(): continue
        card.append((f, q(old), q(new)))
    for f in MERGE_FIELDS:
        if f not in row or row[f] in ('', None): continue
        old, new = exp[f] if f in exp.keys() else '', row[f]
        if q(old).strip() == q(new).strip(): continue
        (fills if q(old).strip() == '' else conflicts).append((f, q(old), q(new)))
    pair = lambda d: ' '.join(x for x in (q(d[TYPE_PAIR[0]] if TYPE_PAIR[0] in (d.keys() if hasattr(d,'keys') else d) else '').strip(),
                                          q(d[TYPE_PAIR[1]] if TYPE_PAIR[1] in (d.keys() if hasattr(d,'keys') else d) else '').strip()) if x)
    old_t, new_t = pair(exp), pair(row)
    if new_t and old_t != new_t: (fills if not old_t else conflicts).append(('_expense_type', old_t, new_t))
    return card, conflicts, fills
def plan_rows(row, exp):
    """EVERY field a merge would touch, as (field, staged_value, export_value, default, why) — one row per
    field, so the dialog and the writer share a single source of truth and nothing is applied off-screen.
    Only `why == 'both'` is a real decision; the other two are settled by the rules, not by taste:
      card  — Concur GREYS THE FIELD OUT because it comes from the card feed. Not negotiable: the export wins.
      both  — both sides have a value and they differ. This is the one the user picks, per field or in bulk.
      blank — nothing staged here, so the export just fills it in. No decision to make."""
    card, conflicts, fills = merge_plan(row, exp)
    return ([(f, o, n, 'concur', 'card') for f, o, n in card]
            + [(f, o, n, 'buddy', 'both') for f, o, n in conflicts]
            + [(f, o, n, 'concur', 'blank') for f, o, n in fills])
def apply_field(vals, row, field):
    """Copy one decided field out of an export row into a column->value dict, expanding the expense-type
    pseudo-field back into its two real columns."""
    if field == '_expense_type':
        for f in TYPE_PAIR: vals[f] = row.get(f, '')
    else: vals[field] = row[field]
    return vals
# Template fields an import may fill. Vendor/amount/status describe THIS charge, so they never come from a template.
IMPORT_TEMPLATE_SKIP = {'vendor', 'amount', 'amount_after_fee', 'status'}
# Leading card-processor tags ('TST* CAFE', 'SQ *SHOP', 'WWW.DOODLE.COM') that come before the real name.
CARD_PREFIX_WORDS = {'www', 'tst', 'sq', 'sp', 'fsp', 'in', 'py', 'pp', 'paypal'}
def template_for_vendor(vendor):
    """The saved template whose vendor names this card-feed vendor, or None. The card descriptor carries the
    name plus noise ('AMAZON MKTPL*AB12CD34', 'UBER *TRIP', 'WWW.DOODLE.COM', 'SALT AND PEPPER CAFE' for
    'Salt & Pepper Cafe', 'ACMEEVENTS' for 'Acme Events'), so the match is whole words from the start, either
    way round, case/punctuation/'and' blind, or the same letters with the spaces squeezed out. The longest
    template vendor wins a tie."""
    def norm(s):
        w = [x for x in re.sub(r'[^a-z0-9]+', ' ', q(s).lower()).split() if x != 'and']
        while len(w) > 1 and w[0] in CARD_PREFIX_WORDS: w = w[1:]
        return ' '.join(w)
    v = norm(vendor); best = None
    if not v: return None
    for t in S.get_templates():
        tv = norm(t['vendor'])
        if len(tv) < 3: continue
        if not ((v + ' ').startswith(tv + ' ') or (tv + ' ').startswith(v + ' ')
                or (' ' in tv and v.replace(' ', '').startswith(tv.replace(' ', '')))): continue
        if best is None or len(tv) > len(norm(best['vendor'])): best = t
    return best
def template_fills(row, exp=None):
    """(template name, {field: value}) — what a known vendor's template adds to an imported row. It only
    fills fields that would otherwise be BLANK on both sides (the export's and, on an update, the staged
    expense's), so it never overrules Concur or anything already typed. (None, {}) when no template fits."""
    t = template_for_vendor(row.get('vendor'))
    if not t: return None, {}
    # An export column that is present counts even when it says No (0); a staged 0 is just the default.
    in_row = lambda f: row.get(f) not in ('', None)
    in_exp = lambda f: exp is not None and f in exp.keys() and q(exp[f]).strip() not in ('', '0', 'None')
    fills = {}
    for f, val in S.template_fields(t['name']).items():
        if f in IMPORT_TEMPLATE_SKIP or q(val).strip() in ('', '0', 'None'): continue
        if f in TYPE_PAIR:  # a pair: the template's type only goes in when neither side has a type at all
            if any(in_row(g) or in_exp(g) for g in TYPE_PAIR): continue
        elif in_row(f) or in_exp(f): continue
        fills[f] = val
    return t['name'], fills

# --- Expense-type search engine -------------------------------------------------------------------
# The whole point of the app is FINDING the right expense type when you don't know its official name.
# Institutional expense-type names (e.g. a "Promotional Items" or "Uniforms" line) are never the words a
# person reaches for ("clothing", "swag", "giveaway"). So the search does three things a plain LIKE can't:
# multi-word matching across code+name+tags+notes (any order), everyday-English synonym expansion, and
# a typo-tolerant fallback. All of it only widens what a search FINDS — the value stored is still the
# verbatim Concur code/name. The synonym table is org-neutral English, safe for the public build.
PICKER_STOPWORDS = {'the','a','an','to','of','for','and','or','with','in','on','at','by','from',
                    'item','items','expense','type','stuff','thing','things','some','my','our',
                    'give','away','giving','need','buy','bought','paid','pay'}
FIELD_W = {'code':6,'name':5,'tags':3,'notes':2}  # which field a match landed in, most trustworthy first
# Everyday word <-> the institutional vocabulary official expense-type names use. Each group is matched by
# WHOLE WORD, so it deliberately carries BOTH the human word AND the official term: typing "clothing"
# reaches a type named with words like "promotion"/"publicity"/"uniforms" because those live in the same
# group. Whole-word matching is why short members ('cap','air') are safe — they no longer hit inside
# 'capitalized' or 'repairs'. Org-neutral English, safe to ship in the public build.
SYNONYM_GROUPS = [
    # branded clothing / promo giveaways -> promotion / publicity / uniforms type names
    {'clothing','clothes','apparel','uniform','uniforms','shirt','shirts','tshirt','tshirts','jacket','jackets',
     'hat','hats','cap','caps','swag','merch','merchandise','branded','giveaway','giveaways','promotional',
     'promotion','promotions','promo','publicity','wearable','wearables','logo','logos','tote','totes'},
    {'food','meal','meals','lunch','dinner','breakfast','catering','catered','restaurant','dining',
     'refreshments','snacks','snack','beverage','beverages','coffee','banquet'},
    {'taxi','cab','cabs','rideshare','uber','lyft','transportation','transport','local','metro','subway',
     'bus','train','rail','commute','mileage','parking'},
    {'flight','flights','airfare','airfares','plane','airline','airlines'},
    {'hotel','hotels','lodging','motel','accommodation','accommodations','stay','room','rooms','airbnb'},
    {'software','saas','subscription','subscriptions','app','apps','application','license','licence',
     'licenses','cloud','online','computing'},
    {'computer','computing','laptop','laptops','hardware','equipment','monitor','monitors','peripheral',
     'peripherals','device','devices','electronics','tech'},
    {'office','supplies','supply','stationery','stationary','paper','pens','toner','ink'},
    {'printing','print','prints','reproduction','copies','copying','flyer','flyers','brochure','brochures',
     'poster','posters','banner','banners','signage','binding'},
    {'event','events','conference','conferences','reception','receptions','venue','venues','meeting',
     'meetings','hosting','host','special','activity','activities'},
    {'registration','training','course','courses','seminar','seminars','workshop','workshops','tuition',
     'education','educational'},
    {'membership','memberships','dues','association','associations'},
    {'postage','shipping','mail','mailing','freight','courier','fedex','ups','usps','delivery'},
    {'phone','telephone','telecom','mobile','cell','cellular','internet','wifi','data','broadband'},
    {'gift','gifts','award','awards','recognition','prize','prizes','incentive','incentives'},
    {'car','vehicle','rental','fuel','gas','gasoline','toll','tolls'},
    {'entertainment','tickets','ticket','show','shows','sponsorship','sponsor'},
    {'marketing','advertising','advertisement','advertisements','ads','media','campaign','outreach','publicity'},
    {'consultant','consulting','contractor','contract','freelance','honorarium','speaker','professional'},
]
_SYN_INDEX = {}
for _g in SYNONYM_GROUPS:
    for _w in _g: _SYN_INDEX.setdefault(_w, set()).update(_g)
_SYN_VOCAB = sorted(_SYN_INDEX)
def _expand_word(word):
    """A query word plus every everyday-synonym in its group(s). A word we don't know is first snapped to
    the nearest known everyday word (so 'clohting' -> 'clothing'), giving typo tolerance where it matters."""
    word=word.lower()
    if word in _SYN_INDEX: return {word} | _SYN_INDEX[word]
    near=difflib.get_close_matches(word, _SYN_VOCAB, n=1, cutoff=0.84)
    if near: return {word, near[0]} | _SYN_INDEX[near[0]]
    return {word}
def picker_query_words(term):
    """Split a free-typed query into meaningful lowercase words (drop punctuation + stopwords)."""
    return [w for w in re.split(r'[^0-9a-z]+', (term or '').lower()) if w and w not in PICKER_STOPWORDS]
def _tokens(s):
    return {t for t in re.split(r'[^a-z0-9]+', (s or '').lower()) if t}
def _match_word(w, alts, field_toks, code_raw):
    """Best way query-word w hits a row: (score, field, matched_term, is_direct) or (0,...). The literal
    word may match a whole token, a token PREFIX (>=3 chars, so 'print'->'printing'), or a code substring;
    synonyms match a whole token only — that whole-word rule is what stops 'cap' hitting 'capitalized'."""
    best=(0,None,None,False)
    for field,toks in field_toks.items():
        weight=FIELD_W[field]
        if w in toks or (len(w)>=3 and any(t.startswith(w) for t in toks)) or (field=='code' and w in code_raw):
            if weight+2>best[0]: best=(weight+2, field, w, True)   # a literal hit beats a synonym hit
            continue
        hit=next((a for a in alts if a!=w and a in toks), None)
        if hit and weight>best[0]: best=(weight, field, hit, False)
    return best
def rank_expense_codes(rows, term, vendor_codes=(), limit=12):
    """Rank expense-code rows for a free-typed query. Multi-word AND across code/name/tags/notes with
    everyday-English synonym expansion and typo snapping. `vendor_codes` = codes already used with the
    vendor on the form (a ranking nudge, never a filter). Returns [(row_dict, why), ...] best first.
    Pure and GUI-free so it is unit-testable without Tk."""
    words=picker_query_words(term)
    if not words: return []
    vendor_codes={str(c) for c in vendor_codes if c}
    scored=[]
    for r in rows:
        code_raw=q(r['code']).lower()
        field_toks={'code':_tokens(r['code']),'name':_tokens(r['name']),'tags':_tokens(r['tags']),'notes':_tokens(r['notes'])}
        total=0; matched=0; reasons=[]
        for w in words:
            score,field,termhit,direct=_match_word(w, _expand_word(w), field_toks, code_raw)
            if score: total+=score; matched+=1; reasons.append((w,field,termhit,direct))
        if not matched: continue
        all_matched=matched==len(words); fav=int(r['favorite'] or 0); code=q(r['code'])
        # AND-complete matches float above partial ones; then raw score; favorites and this vendor's own
        # history are tie-breakers, so the code you actually use for this vendor tends to come up first.
        boost=(1000 if all_matched else 0)+total+(4 if fav else 0)+(20 if code in vendor_codes else 0)
        scored.append((boost, all_matched, fav, code, dict(r), reasons))
    if not scored:  # nothing matched even with synonyms -> typo-tolerant fallback on whole name/tag tokens
        for r in rows:
            toks=_tokens(f"{q(r['name'])} {q(r['tags'])}")
            ratio=max((difflib.SequenceMatcher(None,w,t).ratio() for w in words for t in toks), default=0)
            if ratio>=0.78:
                scored.append((ratio, False, int(r['favorite'] or 0), q(r['code']), dict(r), [('~','name',None,False)]))
    scored.sort(key=lambda t:(-t[0], -t[1], -t[2], t[3]))
    return [(r, _why_label(reasons)) for _,_,_,_,r,reasons in scored[:limit]]
def _why_label(reasons):
    """A short 'why this surfaced' note for a picker row — shown only when the reason isn't obvious from
    the visible name/code (i.e. it matched a hidden tag/note, or came in through a synonym / near-miss)."""
    if reasons and reasons[0][0]=='~': return 'closest match'
    bits=[]
    for w,field,term,direct in reasons:
        if direct and field in ('name','code'): continue       # self-evident from the row text
        if term and term!=w: bits.append(f'{w}→{term}')       # matched via a synonym (word -> term)
        elif field in ('tags','notes'): bits.append(term or w)  # matched a hidden field
    seen=set(); uniq=[b for b in bits if not (b in seen or seen.add(b))]
    return ('matches ' + ', '.join(uniq[:2])) if uniq else ''

class FloatingListPicker(ttk.Frame):
    """Shared show/hide plumbing for an entry with a suggestion list that FLOATS over the form (`place`).

    A list packed into the picker's own frame takes a layout row, so opening it shoves every field below it
    down and closing it yanks them back: the Expense form visibly jerked each time focus landed on Expense
    type or Org alias (reported 2026-11-23). Floating it leaves the form still. The list closes once focus has
    left the picker altogether (deferred, so a click on a suggestion or the button still lands)."""
    def _float_init(self, rows):
        self.lb=tk.Listbox(self.winfo_toplevel(), height=rows, exportselection=False)
        # A pending deferred hide MUST die with the widget: closing the dialog within 150ms of a
        # focus-out otherwise leaves Tk holding a callback whose command no longer exists, and it
        # logs `invalid command name "...<lambda>"` from the event loop.
        self._hide_job=None; self._place_job=None
        self.bind('<Destroy>', self._on_destroy, add='+')
        # An open list is placed in window coordinates, so it must follow when the window is resized or the
        # form scrolls under it (VScrollFrame fires <<FormScrolled>>). A toplevel binding also sees its children's
        # events; _follow is cheap when the list is closed. _on_destroy removes only THESE lines: in Python 3.11
        # unbind(seq, funcid) drops EVERY binding on that sequence, including other widgets' on the same toplevel.
        top=self.winfo_toplevel()
        self._top_binds=[(seq, top.bind(seq, self._follow, add='+')) for seq in ('<Configure>', '<<FormScrolled>>')]
    def _watch_leave(self, *widgets):
        """Run the leave check when focus leaves ANY focusable part of the picker (entry, button, list), not
        just the entry: Tab from the entry to the button and then away used to leave the list open."""
        for w in (self.entry, self.lb) + widgets: w.bind('<FocusOut>', self._maybe_hide, add='+')
    def _position(self):
        """Open below the entry; when the window has too little room below (a field near the bottom of a short
        window), open above it if there is more room there. Either way the list is cut to the room it has, so
        it does not run past the window's edge. `_follow` re-runs this after a resize or a scroll."""
        top=self.winfo_toplevel()
        x=self.entry.winfo_rootx()-top.winfo_rootx()
        ey=self.entry.winfo_rooty()-top.winfo_rooty(); eh=self.entry.winfo_height()
        want=self.lb.winfo_reqheight(); below=top.winfo_height()-(ey+eh); above=ey
        w=max(self.entry.winfo_width(), 120)
        if want <= below or below >= above:
            self.lb.place(in_=top, x=x, y=ey+eh, width=w, height=max(1, min(want, below)))
        else:
            h=min(want, above); self.lb.place(in_=top, x=x, y=ey-h, width=w, height=h)
        self.lb.lift()
    def _show(self):
        try: self._position()
        except Exception:
            self.hide(); return  # geometry not realized yet — better no list than a stray one in the corner
        # Focusing a field can scroll the form (VScrollFrame._reveal runs after this picker's own FocusIn),
        # so line the list up again once that has settled.
        self._cancel_job('_place_job'); self._place_job=self.after_idle(self._settle)
    def _follow(self, e=None):
        try:
            if self.winfo_exists() and self.lb.winfo_manager()=='place' and not self._place_job:
                self._place_job=self.after_idle(self._settle)
        except Exception: pass
    def _entry_in_view(self):
        """False once the form has scrolled the entry out of its scroll area (a canvas clips what it holds)."""
        ey=self.entry.winfo_rooty(); eb=ey+self.entry.winfo_height(); w=self.entry.master
        while w is not None and w is not self.winfo_toplevel():
            if isinstance(w, tk.Canvas):
                cy=w.winfo_rooty()
                if eb <= cy or ey >= cy+w.winfo_height(): return False
            w=w.master
        return True
    def _settle(self):
        self._place_job=None
        try:
            if not (self.winfo_exists() and self.lb.winfo_manager()=='place'): return
            if self._entry_in_view(): self._position()
            else: self.hide()
        except Exception: pass
    def hide(self):
        try: self.lb.place_forget()
        except Exception: pass
    def visible(self):
        return bool(self.lb.winfo_ismapped())
    def _owns(self, w):
        """True when `w` is part of this picker — the entry, its button, or the floating list."""
        if w is None: return False          # focus left the app entirely; not our business
        if w is self.lb or w is self.entry: return True
        me=str(self); wp=str(w)
        return wp==me or wp.startswith(me+'.')
    def _maybe_hide(self, e=None):
        """Close the list only once focus has left the picker ALTOGETHER.

        Deferred because clicking a suggestion (or the button) fires the entry's FocusOut first, so an
        immediate hide would kill the click. And the test is "does anything in this picker still have
        focus", not "is the listbox focused": while the list is open the caret normally sits in the ENTRY,
        so the narrower test closed the list ~150ms after ▾ opened it — reported from live use 2026-08-31
        as the dropdown shutting instantly."""
        self._cancel_hide()
        self._hide_job=self.after(150, self._hide_if_unfocused)
    def _hide_if_unfocused(self):
        self._hide_job=None
        try:
            if not self.winfo_exists(): return
        except Exception: return
        if not self._owns(self.focus_get()): self.hide()
    def _cancel_job(self, attr):
        if getattr(self, attr, None):
            try: self.after_cancel(getattr(self, attr))
            except Exception: pass
            setattr(self, attr, None)
    def _cancel_hide(self, e=None):
        self._cancel_job('_hide_job')
    def _on_destroy(self, e=None):
        if e is not None and e.widget is not self: return
        self._cancel_job('_hide_job'); self._cancel_job('_place_job')
        try: self.lb.destroy()  # it lives on the toplevel, so it would outlive a picker destroyed on its own
        except Exception: pass
        try:   # the toplevel's follow bindings too, keeping every other widget's lines on those sequences
            top=self.winfo_toplevel()
            for seq, fid in getattr(self, '_top_binds', ()):
                top.bind(seq, '\n'.join(l for l in (top.bind(seq) or '').split('\n') if fid not in l))
                top.deletecommand(fid)
            self._top_binds=[]
        except Exception: pass

class CodePicker(FloatingListPicker):
    """Find-the-right-expense-type box. Type anything — a number, the official name, or the everyday word
    you actually think in ('clothing', 'swag', 'taxi', 'flight') — and it searches code + name + tags +
    notes at once, expands common words to the institutional terms (so 'clothing' also finds a promotion-
    or uniforms-type line), tolerates typos, and ranks the code you use for this vendor
    first. Each row shows WHY it surfaced when that isn't obvious. Empty box lists your ★ favorites. When
    you pick a code the plain word you searched is remembered on it, so next time it's a direct hit."""
    def __init__(self, master, code_var, label_var, vendor_var=None):
        super().__init__(master); self.code_var=code_var; self.label_var=label_var; self.vendor_var=vendor_var
        self._results=[]; self._last_words=[]
        top=ttk.Frame(self); top.pack(fill='x')
        self.entry=ttk.Entry(top, textvariable=code_var); self.entry.pack(side='left', fill='x', expand=True)
        fav=ttk.Button(top, text='★ Favorites', width=11, command=self.show_favorites); fav.pack(side='left')
        self._float_init(7)
        self.entry.bind('<KeyRelease>', self.search); self.entry.bind('<FocusIn>', self.search); self.lb.bind('<<ListboxSelect>>', self.pick)
        self._watch_leave(fav)
    def show_favorites(self):
        self.code_var.set(''); self.entry.focus_set(); self.search()
    def _vendor_name(self):
        return q(self.vendor_var.get()).strip() if self.vendor_var is not None else ''
    def _vendor_history(self):
        """(code, label) pairs this vendor has actually been filed under, most-used first, with the vendor's
        remembered last code pinned to the top — so a known vendor's usual code is row 1 before any typing."""
        v=self._vendor_name()
        if not v: return []
        out=[(r['code'], q(r['name'])) for r in S.rows(
            "SELECT expense_type_code code, expense_type_label name, COUNT(*) n FROM expenses "
            "WHERE vendor=? AND expense_type_code<>'' GROUP BY expense_type_code, expense_type_label ORDER BY n DESC, code",(v,))]
        last=S.row('SELECT last_code, last_label FROM vendors WHERE name=?',(v,))
        if last and last['last_code']:
            pair=(last['last_code'], q(last['last_label']))
            out=[pair]+[p for p in out if p!=pair]
        return out
    def _vendor_codes(self):
        """Just the codes from this vendor's history — the ranking nudge passed to rank_expense_codes."""
        return [c for c,_ in self._vendor_history()]
    def search(self, e=None):
        term=self.code_var.get().strip(); self.lb.delete(0,'end'); self._results=[]
        self._last_words=picker_query_words(term)
        if term:
            allrows=S.rows("SELECT code,name,tags,favorite,notes FROM expense_codes")
            ranked=rank_expense_codes(allrows, term, vendor_codes=self._vendor_codes(), limit=12)
            for r,why in ranked:
                star='★ ' if r.get('favorite') else ''
                self.lb.insert('end', f"{star}{r['code']} — {r['name']}" + (f"    · {why}" if why else ''))
                self._results.append((r['code'], r['name']))
            if not ranked:
                self.lb.insert('end', '  (no match — try a plainer word, e.g. "clothing", "taxi", "food")')
        else:
            # Empty box: a known vendor's own codes first (row 1 = the usual answer), then your ★ favorites.
            shown=set()
            for code,name in self._vendor_history():
                r=S.row('SELECT code,name FROM expense_codes WHERE code=? AND name=?',(code,name)) or S.row('SELECT code,name FROM expense_codes WHERE code=? ORDER BY name LIMIT 1',(code,))
                key=(r['code'], r['name']) if r else (code, name)
                if key in shown: continue
                self.lb.insert('end', f"{key[0]} — {key[1]}    · used for {self._vendor_name()}")
                self._results.append(key); shown.add(key)
            for r in S.rows("SELECT code,name FROM expense_codes WHERE favorite=1 ORDER BY code"):
                key=(r['code'], r['name'])
                if key in shown: continue
                self.lb.insert('end', f"★ {key[0]} — {key[1]}"); self._results.append(key); shown.add(key)
        self._show() if self.lb.size() else self.hide()
    def pick(self, e=None):
        sel=self.lb.curselection()
        if not sel or sel[0]>=len(self._results): return  # the 'no match' hint row isn't pickable
        code,name=self._results[sel[0]]  # kept alongside the list so the ' · why' suffix never confuses parsing
        r=S.row('SELECT * FROM expense_codes WHERE code=? AND name=?',(code,name)) or S.row('SELECT * FROM expense_codes WHERE code=?',(code,))
        if r:
            self.code_var.set(r['code']); self.label_var.set(r['name']); self._learn(r['code'], r['name'])
        self.hide()
    def _learn(self, code, name):
        """Remember the everyday word you searched as a tag on the code you chose, so the same search is a
        direct hit next time. Only genuinely-new words (>=3 letters, not already in the code/name/tags) are
        added — numbers and words it already matches are skipped, so this stays low-noise and self-correcting
        (edit or clear tags any time in More ▾ -> Glossaries -> Expense Codes)."""
        if not self._last_words: return
        row=S.row('SELECT tags FROM expense_codes WHERE code=? AND name=?',(code,name))
        if not row: return
        have=f"{code} {name} {q(row['tags'])}".lower()
        add=[w for w in dict.fromkeys(self._last_words) if len(w)>=3 and not w.isdigit() and w not in have]
        if not add: return
        tags=q(row['tags']).strip()
        S.execute('UPDATE expense_codes SET tags=? WHERE code=? AND name=?',
                  ((tags+', ' if tags else '')+', '.join(add), code, name))

class OraclePicker(FloatingListPicker):
    """Autocomplete for org/oracle aliases. Clicking the box lists what you already have (favourites first) —
    it used to search only on a keystroke, which made every existing code unreachable unless you already knew
    how it started. New values still grow the list when the record is saved."""
    def __init__(self, master, value_var):
        super().__init__(master); self.value_var=value_var
        row=ttk.Frame(self); row.pack(fill='x')
        self.entry=ttk.Entry(row, textvariable=value_var); self.entry.pack(side='left', fill='x', expand=True)
        drop=ttk.Button(row, text='▾', width=3, command=self.show_all); drop.pack(side='left')
        self._float_init(6)
        self.entry.bind('<KeyRelease>', self.search); self.entry.bind('<FocusIn>', self.search)
        self._watch_leave(drop)
        self.lb.bind('<<ListboxSelect>>', self.pick)
    def show_all(self):
        self.value_var.set(''); self.entry.focus_set(); self.search()
    def search(self, e=None):
        term=self.value_var.get().strip(); self.lb.delete(0,'end')
        rows=S.rows("SELECT code,name FROM oracle_codes WHERE code LIKE ? OR name LIKE ? ORDER BY favorite DESC, code, name LIMIT 20",
                    ('%'+term+'%', '%'+term+'%'))
        for r in rows: self.lb.insert('end', f"{r['code']} — {r['name']}" if r['code'] else r['name'])
        self._show() if rows else self.hide()
    def pick(self, e=None):
        sel=self.lb.curselection()
        if not sel: return
        val=self.lb.get(sel[0]); code=val.split(' — ')[0] if ' — ' in val else ''
        self.value_var.set(code or val); self.hide()

class VendorPicker(FloatingListPicker):
    """Type-ahead on the Vendor field itself.

    The field used to be a bare Entry: vendor search existed only in the separate Vendor Glossary window,
    so logging a repeat expense meant retyping a name you had already used a dozen times, exactly right,
    or silently creating a near-duplicate vendor ("Amazon" vs "Amazon.com").

    Ordering is favourites, then genuinely RECENT — `vendors` has no timestamp, so recency comes from the
    latest expense actually filed against each name. No schema change, and it reflects real use rather than
    when the row happened to be created.

    The list FLOATS (`place`) rather than occupying a layout row. Vendor sits near the top of a long form,
    and a list that reflowed would shove every field below it down on each keystroke."""
    ROWS = 6
    def __init__(self, master, value_var, on_pick=None):
        super().__init__(master)
        self.value_var=value_var; self.on_pick=on_pick; self._names=[]
        self.entry=ttk.Entry(self, textvariable=value_var); self.entry.pack(side='left', fill='x', expand=True)
        b=ttk.Button(self, text='▾', width=3, command=self.show_all); b.pack(side='left')
        Tooltip(b, 'Vendors you have used before — favourites first, then most recently used.')
        self._float_init(self.ROWS)
        self.lb.bind('<<ListboxSelect>>', self.pick); self.lb.bind('<Return>', self.pick)
        self.entry.bind('<KeyRelease>', self._typed)
        self.entry.bind('<Down>', self._into_list)
        self.entry.bind('<Escape>', self._escape)
        self._watch_leave(b)
    # ---- data -------------------------------------------------------------------------------
    def _matches(self, term):
        return S.rows("SELECT v.name, v.favorite, v.last_code, v.last_label, "
                      "(SELECT MAX(e.created_at) FROM expenses e WHERE e.vendor=v.name) AS last_used "
                      "FROM vendors v WHERE v.name LIKE ? "
                      "ORDER BY v.favorite DESC, last_used DESC, v.name LIMIT 12", ('%'+term+'%',))
    @staticmethod
    def _label(r):
        code=' — '.join(x for x in (q(r['last_code']), q(r['last_label'])) if x)
        return ('★ ' if r['favorite'] else '') + q(r['name']) + (f"   ({code})" if code else '')
    # ---- show / hide ------------------------------------------------------------------------
    def _fill(self, rows):
        self.lb.delete(0,'end'); self._names=[q(r['name']) for r in rows]
        for r in rows: self.lb.insert('end', self._label(r))
        self._show() if rows else self.hide()
    # ---- events -----------------------------------------------------------------------------
    def _typed(self, e=None):
        if e is not None and e.keysym in ('Up','Down','Return','Escape','Tab'): return
        term=self.value_var.get().strip()
        self._fill(self._matches(term)) if term else self.hide()
    def show_all(self):
        # A dropdown button toggles: pressing ▾ again with the list open should shut it, not rebuild it.
        if self.visible(): self.hide(); self.entry.focus_set(); return
        self.entry.focus_set(); self._fill(self._matches(''))
    def _into_list(self, e=None):
        if not self.visible(): return
        self.lb.focus_set(); self.lb.selection_clear(0,'end'); self.lb.selection_set(0); self.lb.activate(0)
        return 'break'
    def _escape(self, e=None):
        # Only swallow Esc when the list is actually open, so Esc still closes the dialog otherwise.
        if self.visible(): self.hide(); return 'break'
    def pick(self, e=None):
        sel=self.lb.curselection()
        if not sel: return
        self.value_var.set(self._names[sel[0]]); self.hide(); self.entry.focus_set()
        if self.on_pick: self.on_pick()

class CalendarPopup(tk.Toplevel):
    """Tiny dependency-free month calendar. Clicking a day writes YYYY-MM-DD into the bound StringVar."""
    def __init__(self, master, date_var):
        super().__init__(master); self.date_var=date_var; self.title('Pick a date'); self.transient(master); self.grab_set()
        try: d=datetime.strptime(date_var.get().strip(), '%Y-%m-%d').date()
        except Exception: d=date.today()
        self.year, self.month = d.year, d.month
        self.head=ttk.Frame(self,padding=6); self.head.pack(fill='x')
        ttk.Button(self.head,text='◀',width=3,command=lambda:self.shift(-1)).pack(side='left')
        self.title_var=tk.StringVar(); ttk.Label(self.head,textvariable=self.title_var,anchor='center',width=18).pack(side='left',expand=True)
        ttk.Button(self.head,text='▶',width=3,command=lambda:self.shift(1)).pack(side='left')
        self.grid_frame=ttk.Frame(self,padding=(6,0,6,6)); self.grid_frame.pack()
        bottom=ttk.Frame(self,padding=4); bottom.pack(fill='x')
        ttk.Button(bottom,text='Today',command=self.set_today).pack(side='left')
        ttk.Button(bottom,text='Close',command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy()); self.draw()
    def shift(self, n):
        m=self.month+n; self.year+=(m-1)//12; self.month=(m-1)%12+1; self.draw()
    def set_today(self):
        self._choose(date.today())
    def draw(self):
        for w in self.grid_frame.winfo_children(): w.destroy()
        self.title_var.set(f"{calendar.month_name[self.month]} {self.year}")
        for c,wd in enumerate(['Mo','Tu','We','Th','Fr','Sa','Su']):
            ttk.Label(self.grid_frame,text=wd,width=4,anchor='center').grid(row=0,column=c,padx=1,pady=1)
        for r,week in enumerate(calendar.Calendar().monthdayscalendar(self.year,self.month), start=1):
            for c,day in enumerate(week):
                if day==0: continue
                ttk.Button(self.grid_frame,text=str(day),width=4,
                           command=lambda dd=day:self._choose(date(self.year,self.month,dd))).grid(row=r,column=c,padx=1,pady=1)
    def _choose(self, d):
        self.date_var.set(d.isoformat()); self.destroy()

class ExpenseDialog(tk.Toplevel):
    def __init__(self, master, exp_id=None, default_user_id=None):
        super().__init__(master); self.exp_id=exp_id; self.title('Expense'); self.transient(master); self.grab_set()
        self.vars={}; self.user_map={r['name']:r['id'] for r in S.rows('SELECT * FROM users ORDER BY name')}
        data=dict(S.row('SELECT * FROM expenses WHERE id=?',(exp_id,))) if exp_id else {}
        def v(name, default=''): self.vars[name]=tk.StringVar(value=field_text(name, data.get(name, default))); return self.vars[name]
        def b(name): self.vars[name]=tk.IntVar(value=int(data.get(name,0) or 0)); return self.vars[name]
        user_name=next((n for n,i in self.user_map.items() if i==data.get('user_id')), None) or next((n for n,i in self.user_map.items() if i==default_user_id), None) or list(self.user_map)[0]
        self.user_var=tk.StringVar(value=user_name)
        # Button bar pinned to the bottom (packed first) so it is ALWAYS visible; FlowBar wraps it when narrow.
        btn=FlowBar(self,padding=4); btn.pack(side='bottom',fill='x')
        # Prev/next lead the bar: navigation reads first, and the counter beside them says where you are.
        # Ends DISABLE rather than wrap — silently teleporting from the last expense to the first reads as
        # a bug, and a greyed arrow tells you you are at the end without you having to test it.
        self._nav_prev=btn.button('◀', lambda: self._step(-1)); Tooltip(self._nav_prev, 'Previous expense in the list behind this dialog (same order, same filter).')
        self._nav_next=btn.button('▶', lambda: self._step(1)); Tooltip(self._nav_next, 'Next expense in the list behind this dialog (same order, same filter).')
        self.nav_var=tk.StringVar(); btn.attach(ttk.Label(btn, textvariable=self.nav_var, foreground='#555'))
        btn.separator()
        for txt,cmd in [('Save',self.save),('Attach Receipt',lambda:self.attach('Receipt')),('Attach Invoice',lambda:self.attach('Invoice')),
                        ('Detach Receipt',lambda:self.detach('Receipt')),('Detach Invoice',lambda:self.detach('Invoice')),
                        ('OCR Receipt',lambda:self.ocr('receipt_path')),('OCR Invoice',lambda:self.ocr('invoice_path')),
                        ('Open Receipt',lambda:open_attachment(self.vars['receipt_path'].get())),('Open Receipt Loc',lambda:open_file_location(self.vars['receipt_path'].get())),
                        ('Open Invoice',lambda:open_attachment(self.vars['invoice_path'].get())),('Open Invoice Loc',lambda:open_file_location(self.vars['invoice_path'].get())),
                        ('Mark Ready',lambda:self.vars['status'].set('Ready to file')),('Copy to New',self.copy_to_new),('Save as Template',self.save_as_template),('Close',self.close)]:
            btn.button(txt,cmd)
        # Live "what Concur will require" hints — passive, never blocks a save (Concur enforces; we just warn).
        self.hint_var=tk.StringVar(); self.hint_lbl=ttk.Label(self, textvariable=self.hint_var, padding=(8,0), foreground='#996600')
        self.hint_lbl.pack(side='bottom', fill='x')
        # The form scrolls rather than squashing: on a short screen grid used to crush Comment / Loose notes to a sliver.
        self.form_scroll=VScrollFrame(self, padding=10); self.form_scroll.pack(side='top',fill='both',expand=True)
        row=0; frm=self.form_scroll.inner; frm.columnconfigure(1, weight=1)
        def add(label, widget):
            nonlocal row; ttk.Label(frm,text=label).grid(row=row,column=0,sticky='w',pady=3); widget.grid(row=row,column=1,sticky='ew',pady=3); row+=1
        # Apply-template selector: picking a template fills the matching fields (also re-appliable via the Apply button).
        tpl_row=ttk.Frame(frm); tpl_row.columnconfigure(0, weight=1)
        self.tpl_var=tk.StringVar(value=NO_TEMPLATE)
        self.tpl_cb=ttk.Combobox(tpl_row, textvariable=self.tpl_var, values=[NO_TEMPLATE]+[r['name'] for r in S.get_templates()], state='readonly')
        self.tpl_cb.grid(row=0,column=0,sticky='ew'); self.tpl_cb.bind('<<ComboboxSelected>>', self.apply_template)
        # Esc in the picker means "I didn't want a template", not "throw the whole expense away" — the
        # dialog-wide Esc binding closes the window, so this must swallow the key ('break').
        self.tpl_cb.bind('<Escape>', lambda e: (self.tpl_var.set(NO_TEMPLATE), 'break')[1])
        Tooltip(self.tpl_cb, 'Picking a template fills the matching fields below. '
                             f'Choose {NO_TEMPLATE} to go back to no template — it clears the choice, '
                             'it does not wipe fields that are already filled in.')
        ttk.Button(tpl_row, text='Apply', width=8, command=self.apply_template).grid(row=0,column=1,padx=(4,0))
        add('Apply template', tpl_row)
        user_cb=ttk.Combobox(frm, textvariable=self.user_var, values=list(self.user_map), state='readonly')
        user_cb.bind('<<ComboboxSelected>>', self._user_changed)
        add('User', user_cb)
        # Assign the expense to one of this user's reports right here (no need for the separate Assign-to-Report step).
        # The dropdown lists only reports you can still add to; filed ones stay reachable from the main window's
        # Add to report… (2026-10-12). The one this expense already sits in is listed even when filed, so opening
        # it never silently reads "(No report)". report_map keeps every report so a label always maps back.
        self._build_report_map(self._owner_for(data.get('report_id')), data.get('report_id'))
        cur_rep=next((n for n,i in self.report_map.items() if i==data.get('report_id')), NO_REPORT)
        self.report_var=tk.StringVar(value=cur_rep)
        self.report_cb=ttk.Combobox(frm, textvariable=self.report_var, state='readonly')
        self._report_choices(data.get('report_id'))
        add('Expense report', self.report_cb)
        date_frame=ttk.Frame(frm); date_frame.columnconfigure(0, weight=1)
        ttk.Entry(date_frame, textvariable=v('transaction_date', today())).grid(row=0,column=0,sticky='ew')
        ttk.Button(date_frame, text='📅', width=3, command=lambda:CalendarPopup(self, self.vars['transaction_date'])).grid(row=0,column=1,padx=(4,0))
        add('Transaction date', date_frame)
        self.vendor_pick=VendorPicker(frm, v('vendor',''), on_pick=self.apply_vendor_template)
        add('Vendor *', self.vendor_pick); vendor_entry=self.vendor_pick.entry
        vendor_entry.bind('<FocusOut>', self.apply_vendor_template, add='+')
        vcmd=(self.register(_num_validate), '%P')  # restrict numeric fields to money-shaped input as typed
        add('Amount', ttk.Entry(frm, textvariable=v('amount','0.00'), validate='key', validatecommand=vcmd))
        fee_frame=ttk.Frame(frm); fee_frame.columnconfigure(0, weight=1)
        ttk.Entry(fee_frame, textvariable=v('amount_after_fee','0.00'), validate='key', validatecommand=vcmd).grid(row=0,column=0,sticky='ew')
        ttk.Button(fee_frame, text=f'Auto ({int(CC_FEE_RATE*100)}%)', width=10, command=self.calc_after_fee).grid(row=0,column=1,padx=(4,0))
        add('Amount after CC fee', fee_frame)
        add('Currency', ttk.Combobox(frm, textvariable=v('currency','USD'), values=CURRENCIES)); add('Status', ttk.Combobox(frm, textvariable=v('status','Draft'), values=STATUSES, state='readonly'))
        # No binary "Document type" dropdown: a single record holds both a Receipt and an Invoice (see paths + attach buttons below).
        add('Expense type code', CodePicker(frm, v('expense_type_code',''), v('expense_type_label',''), vendor_var=self.vars.get('vendor'))); add('Expense type label', ttk.Entry(frm, textvariable=self.vars['expense_type_label']))
        # Org alias per EXPENSE: most spend is coded and filed without ever becoming a report, and it is
        # usually the same alias with the occasional exception, so it belongs here as well as on the report.
        self.vars['oracle_alias']=tk.StringVar(value=q(data.get('oracle_alias','')))
        oa=ttk.Frame(frm); oa.columnconfigure(0,weight=1)
        OraclePicker(oa, self.vars['oracle_alias']).grid(row=0,column=0,sticky='ew')
        add('Org / Oracle alias', oa)
        for fld,label in [('business_purpose','Business purpose'),('business_name','Business name'),('city','City'),('state','State'),('country','Country')]: add(label, ttk.Entry(frm, textvariable=v(fld, 'US' if fld=='country' else '')))
        add('Payment type', ttk.Combobox(frm, textvariable=v('payment_type',PAYMENT_TYPES[0]), values=PAYMENT_TYPES))
        for fld,label in [('is_vendor_invoice','Is this a vendor invoice?'),('personal_no_reimburse','Personal expense / do not reimburse'),('missing_receipt_ack','Missing receipt acknowledgement attached')]: ttk.Checkbutton(frm,text=label,variable=b(fld)).grid(row=row,column=1,sticky='w',pady=1); row+=1
        # Comment / Loose notes / Attendees / OCR are multi-line: each gets its own scrollbar + word wrap, and
        # its row is weighted so the box grows when you enlarge the window (OCR text is longest, so it grows most).
        for fld,label,h,wt in [('comment','Comment',3,1),('loose_notes','Loose notes',3,1),('attendees','Attendees',4,1),('ocr_text','OCR / extracted text',6,2)]:
            ttk.Label(frm,text=label).grid(row=row,column=0,sticky='nw',pady=3)
            box,t=scrolled_text(frm,h); box.grid(row=row,column=1,sticky='nsew',pady=3); frm.rowconfigure(row, weight=wt)
            t.insert('1.0', q(data.get(fld,''))); self.vars[fld]=t; row+=1
            if fld=='attendees':  # address book button sits directly UNDER the attendees box, not out in a 3rd column (which widened the form)
                ab_btn=ttk.Button(frm,text='Address book…',command=self.pick_attendees); ab_btn.grid(row=row,column=1,sticky='w',pady=(0,4)); row+=1
                Tooltip(ab_btn, 'Pick attendees you have used before (or paste new ones in), then export the file '
                                'Concur\'s importer wants.')
        add('Receipt path', ttk.Entry(frm, textvariable=v('receipt_path','')))
        waiting=ttk.Entry(frm, textvariable=v('receipt_from','')); add('Waiting on', waiting)
        Tooltip(waiting, 'Who still owes you this receipt, e.g. "Sam, from the shared travel account". It shows on the '
                         'main list next to NEEDED, and Ask for Receipts groups the list by person.')
        add('Invoice path', ttk.Entry(frm, textvariable=v('invoice_path','')))
        add('Invoice number', ttk.Entry(frm, textvariable=v('invoice_number','')))
        self.form_scroll.fit_content()
        fit_to_screen(self, min_w=820, min_h=520)
        # Concur required-field hints update live as the relevant fields change.
        for fld in ('amount','receipt_path','invoice_number','business_purpose','is_vendor_invoice','missing_receipt_ack'):
            self.vars[fld].trace_add('write', self._concur_hints)
        self._concur_hints()
        # Unsaved-changes guard: window [X] and Esc both route through close(), which prompts if edits are pending.
        # Files this dialog organized onto disk that are NOT yet committed to an expense; see
        # _undo_staged_files(). (dest, where it came from, whether we MOVED it rather than copied.)
        self._staged=[]
        self._baseline=self._snapshot()
        self._update_nav()
        self.protocol('WM_DELETE_WINDOW', self.close)
    def _snapshot(self):
        out={k:(v.get('1.0','end') if isinstance(v, tk.Text) else v.get()) for k,v in self.vars.items()}
        out['_user']=self.user_var.get(); out['_report']=self.report_var.get()
        return out
    def _build_report_map(self, uid, rid=None):
        """This user's reports, rebuilt from scratch each time (opening, paging, switching User), so one expense's
        choices never carry over to another's. The expense's own report is kept only when this user owns it: an
        expense in a report belongs to that report's user (heal_report_owners), as Move to User already enforces."""
        self.report_map={report_choice_label(r):r['id'] for r in
                         S.rows("SELECT id,name,status FROM reports WHERE user_id=? "
                                "ORDER BY (status='Filed'), created_at DESC",(uid,))}
        if rid and S.scalar('SELECT user_id FROM reports WHERE id=?', (rid,)) == uid: self._keep_own_report(rid)
    def _owner_for(self, rid):
        """The user this expense is shown under: the owner of the report it sits in, when it sits in one. An older
        split (expense under one person, report under another) then shows its report and heals on Save."""
        owner=S.scalar('SELECT user_id FROM reports WHERE id=?', (rid,)) if rid else None
        name=next((n for n,i in self.user_map.items() if i==owner), None)
        if name: self.user_var.set(name)
        return self.user_map.get(self.user_var.get())
    def _user_changed(self, e=None):
        """Switching User keeps the report only if the new user owns it; otherwise it reads (No report), so Save
        can never put one person's expense inside another person's report."""
        rid=self.report_map.get(self.report_var.get())
        self._build_report_map(self.user_map.get(self.user_var.get()), rid)
        self.report_var.set(next((n for n,i in self.report_map.items() if i==rid), NO_REPORT))
        self._report_choices(rid)
    def _keep_own_report(self, rid):
        """The report this expense already sits in is always in the list, even when another user owns it.
        Otherwise the dropdown read "(No report)" and Save wrote that back, silently taking it out of the report."""
        if rid and rid not in self.report_map.values():
            r=S.row('SELECT id,name,status FROM reports WHERE id=?', (rid,))
            if r: self.report_map[report_choice_label(r)]=r['id']
    def _report_choices(self, current_id=None):
        """Open reports, plus the expense's own report if that one is already filed."""
        self.report_cb['values']=[NO_REPORT]+[n for n,i in self.report_map.items()
                                              if not n.endswith('(filed)') or i==current_id]
    def _nav_ids(self):
        """The expense ids the main list is showing, in the order it is showing them.

        Taken from the TREE, not re-queried: ◀/▶ has to match what is on screen, including the current
        search box and status filter, and expenses nested under a report in their displayed position."""
        get=getattr(self.master, 'visible_expense_ids', None)
        try: return list(get()) if get else []
        except Exception: return []
    def _update_nav(self):
        ids=self._nav_ids(); i=ids.index(self.exp_id) if self.exp_id in ids else -1
        for btn, ok in ((self._nav_prev, i>0), (self._nav_next, 0<=i<len(ids)-1)):
            try: btn.state(['!disabled'] if ok else ['disabled'])
            except Exception: pass
        self.nav_var.set(f'{i+1} of {len(ids)}' if i>=0 else '')
    def load_expense(self, exp_id):
        """Repopulate this dialog from another expense, in place — the point of ◀/▶ is not closing and
        reopening. Only real columns are written, so a var that is not a DB field is left alone."""
        row=S.row('SELECT * FROM expenses WHERE id=?',(exp_id,))
        if not row: return False
        data=dict(row); self.exp_id=exp_id
        for name, var in self.vars.items():
            if name not in data: continue
            val=data[name]
            if isinstance(var, tk.Text): var.delete('1.0','end'); var.insert('1.0', q(val))
            elif isinstance(var, tk.IntVar): var.set(int(val or 0))
            else: var.set(field_text(name, val))
        self.user_var.set(next((n for n,i in self.user_map.items() if i==data.get('user_id')), self.user_var.get()))
        self._build_report_map(self._owner_for(data.get('report_id')), data.get('report_id'))
        self.report_var.set(next((n for n,i in self.report_map.items() if i==data.get('report_id')), NO_REPORT))
        self._report_choices(data.get('report_id'))
        self.tpl_var.set(NO_TEMPLATE)
        self._staged=[]  # files staged for the expense we just left belong to IT, not to this one
        self._baseline=self._snapshot(); self._update_nav()
        try: self._concur_hints()
        except Exception: pass
        return True
    def _step(self, delta):
        """Move one expense, honouring the same unsaved-edits prompt as closing does."""
        ids=self._nav_ids()
        if self.exp_id not in ids: return
        i=ids.index(self.exp_id)+delta
        if not 0<=i<len(ids): return
        if self._snapshot()!=self._baseline:
            ans=messagebox.askyesnocancel('Unsaved changes','Save your changes to this expense before moving on?', parent=self)
            if ans is None: return                      # Cancel = stay put
            if ans and not self.save(close=False): return  # validation failed — do not silently move off it
            if not ans: self._undo_staged_files()       # discarded: leave no orphan attachment behind
        self.load_expense(ids[i])
    def _undo_staged_files(self):
        """Put the disk back the way it was when a dialog is abandoned without saving.

        `attach()` organizes the file the moment you pick it — it has to, because OCR and the Open
        buttons work on the organized copy. But nothing undid that if you then pressed Cancel, so
        'Add Expense -> attach -> Cancel' left the receipt renamed and moved OUT of the inbox with no
        expense pointing at it: the file looked filed and was actually lost. Only files THIS dialog
        staged and never saved are touched; save() empties the list, so a later Cancel can never reach
        an attachment that is already committed."""
        problems=[]
        for dest, origin, was_move in self._staged:
            try:
                if not os.path.exists(dest): continue  # already moved on (e.g. detached) — leave it alone
                if was_move:
                    # Came out of the inbox: put it back, under its original name where that is free.
                    back=Path(origin)
                    if back.parent.exists():
                        stem,ext=back.stem, back.suffix; i=2
                        while back.exists(): back=back.parent/f"{stem} ({i}){ext}"; i+=1
                        shutil.move(dest, str(back))
                    else:
                        problems.append(f"{Path(dest).name} — its inbox folder is gone, so it was left at {dest}")
                elif os.path.exists(origin):
                    # We only ever made a COPY here; the original is still where the user keeps it, so
                    # removing our duplicate loses nothing. If the original has vanished, keep the copy.
                    os.remove(dest)
            except Exception as e:
                problems.append(f"{Path(dest).name} — {type(e).__name__}: {e}")
        self._staged=[]
        if problems:
            messagebox.showwarning('Some files could not be put back',
                                   'You cancelled, so these were meant to return to where they came from:\n\n  '
                                   + '\n  '.join(problems[:8]) + '\n\nNothing was deleted.', parent=self)
    def close(self):
        """Close with a save prompt when there are unsaved edits (Yes=save, No=discard, Cancel=stay)."""
        if self._snapshot()!=self._baseline:
            ans=messagebox.askyesnocancel('Unsaved changes','Save your changes to this expense before closing?', parent=self)
            if ans is None: return
            if ans: self.save(); return  # save() closes on success; on a validation warning the dialog stays open
        self._undo_staged_files()  # discarded, or never dirty — either way this dialog leaves no orphans
        self.destroy()
    def _concur_hints(self, *a):
        msgs=[]
        try: amt=float(clean_number(self.vars['amount'].get()))
        except Exception: amt=0
        if amt>=receipt_limit() and not self.vars['receipt_path'].get().strip() and not self.vars['missing_receipt_ack'].get():
            msgs.append(f'receipt needed at or over ${receipt_limit():.0f}')
        if self.vars['is_vendor_invoice'].get() and not self.vars['invoice_number'].get().strip():
            msgs.append('a vendor invoice needs an invoice number')
        if not self.vars['business_purpose'].get().strip():
            msgs.append('Business purpose is blank (Concur requires it)')
        self.hint_var.set(('⚠ '+ ' · '.join(msgs)) if msgs else '✓ Meets the Concur required-field checks')
        try: self.hint_lbl.configure(foreground='#996600' if msgs else '#2a7a2a')
        except Exception: pass
    def copy_to_new(self):
        """Save the expense as shown, then open a fresh Draft copy of it (the in-dialog Copy button)."""
        if not self.save(close=False): return
        newid=duplicate_expense(self.exp_id); master=self.master
        self.destroy(); master.refresh(); ExpenseDialog(master, newid)
    def calc_after_fee(self):
        try: base=float(clean_number(self.vars['amount'].get()))
        except ValueError: messagebox.showwarning('Amount','Enter a numeric Amount first.'); return
        self.vars['amount_after_fee'].set(f"{base*(1+CC_FEE_RATE):.2f}")
    def apply_vendor_template(self, e=None):
        name=self.vars['vendor'].get().strip()
        if not name: return
        r=S.row('SELECT last_code,last_label FROM vendors WHERE name=?', (name,))
        if r and r['last_code'] and not self.vars['expense_type_code'].get().strip():
            self.vars['expense_type_code'].set(r['last_code']); self.vars['expense_type_label'].set(r['last_label'] or '')
    def set_field(self, name, value):
        """Write a value into one of this dialog's fields, handling StringVar / IntVar / Text widgets alike."""
        v=self.vars.get(name)
        if v is None: return
        if isinstance(v, tk.Text): v.delete('1.0','end'); v.insert('1.0', q(value))
        elif isinstance(v, tk.IntVar):
            try: v.set(int(value) if q(value) not in ('','None') else 0)
            except Exception: pass
        else: v.set(field_text(name, value))
    def apply_template(self, e=None):
        name=self.tpl_var.get().strip()
        if not name or name==NO_TEMPLATE: return  # "(none)" is the way OUT of a template, not one to apply
        for k,val in S.template_fields(name).items(): self.set_field(k, val)
    def current_template_values(self):
        """Snapshot every template-eligible field's current value (string-ified) for Save-as-Template."""
        out={}
        for f,_ in TEMPLATE_FIELDS:
            v=self.vars.get(f)
            if v is None: continue
            out[f]=self.txt(f) if isinstance(v, tk.Text) else (str(v.get()) if isinstance(v, tk.IntVar) else v.get().strip())
        return out
    def pick_attendees(self):
        """Open the address book pre-ticked with whoever is already on this expense, and write back a
        readable list. Concur only needs the names; the emails ride along because that is how you find an
        employee in Concur's own search."""
        def took(rows):
            lines=[f"{q(r['first_name'])} {q(r['last_name'])}".strip() + (f" <{q(r['email'])}>" if q(r['email']).strip() else '')
                   for r in rows]
            box=self.vars['attendees']; box.delete('1.0','end'); box.insert('1.0', '\n'.join(lines))
        AttendeeDialog(self, on_pick=took, preselect=self.vars['attendees'].get('1.0','end-1c'))

    def save_as_template(self):
        if not self.txt('vendor').strip(): messagebox.showwarning('Vendor required','A template must have a vendor — enter the vendor first.', parent=self); return
        SaveTemplateDialog(self, self.current_template_values(), on_saved=self.refresh_templates)
    def refresh_templates(self):
        self.tpl_cb['values']=[NO_TEMPLATE]+[r['name'] for r in S.get_templates()]
    def txt(self, name):
        v=self.vars[name]; return v.get('1.0','end').strip() if isinstance(v, tk.Text) else v.get()
    def save(self, close=True):
        if not self.txt('vendor').strip(): messagebox.showwarning('Required','Vendor name is required.', parent=self); return False
        self._rename_organized_files()  # keep the organized receipt/invoice filename in sync with vendor/amount/date
        keys=['transaction_date','vendor','amount','amount_after_fee','currency','status','expense_type_code','expense_type_label','business_purpose','business_name','city','state','country','payment_type','oracle_alias','comment','loose_notes','attendees','receipt_path','invoice_path','invoice_number','receipt_from','ocr_text']
        vals={k:self.txt(k) for k in keys}; vals['receipt_from']=vals['receipt_from'].strip(); vals.update({k:self.vars[k].get() for k in ['is_vendor_invoice','personal_no_reimburse','missing_receipt_ack']}); vals['user_id']=self.user_map[self.user_var.get()]
        for nk in ('amount','amount_after_fee'): vals[nk]=float(clean_number(vals.get(nk)))  # store numbers, never '1,405.00'
        vals['report_id']=self.report_map.get(self.report_var.get())  # chosen report, or None when '(No report)'
        if self.exp_id: S.execute('UPDATE expenses SET '+', '.join([f'{k}=?' for k in vals])+' WHERE id=?', tuple(vals.values())+(self.exp_id,))
        else: self.exp_id=S.execute('INSERT INTO expenses('+', '.join(vals)+') VALUES('+', '.join(['?']*len(vals))+')', tuple(vals.values())).lastrowid
        S.upsert_vendor(vals['vendor'], vals['expense_type_code'], vals['expense_type_label'])  # remember last code for this vendor
        self._staged=[]  # committed: an expense now points at these, so Cancel must never claw them back
        self._baseline=self._snapshot()  # what's on screen is now what's on disk
        self.master.refresh()
        if close: self.destroy()
        return True
    def organized_root(self):
        """The folder an attachment for THIS expense files into: the user's own receipt folder\\Year, or the
        shared receipt root\\User\\Year. Filesystem path — machine-specific, and may not exist yet."""
        year=(self.vars['transaction_date'].get() or today())[:4]
        user_root=S.scalar('SELECT receipt_root FROM users WHERE id=?', (self.user_map[self.user_var.get()],))
        return (Path(user_root) / year) if user_root else (Path(get_local_setting('receipt_root')) / safe_filename(self.user_var.get()) / year)
    def organized_name(self, doc, ext, exclude=None):
        """Collision-safe organized path `date vendor amount [Receipt|Invoice].ext` from the CURRENT form
        fields. `exclude` (a path) is not counted as a collision, so a file can keep its own slot on rename."""
        root=self.organized_root(); root.mkdir(parents=True, exist_ok=True)
        base=f"{self.vars['transaction_date'].get()} {safe_filename(self.vars['vendor'].get())} {money_part(self.vars['amount'].get())} {doc}"
        ex=Path(exclude).resolve() if exclude else None
        dest=root/f"{base}{ext}"; i=2
        while dest.exists() and dest.resolve()!=ex: dest=root/f"{base} ({i}){ext}"; i+=1
        return dest
    def _rename_organized_files(self):
        """On save, re-derive each attached file's name from the current date/vendor/amount and rename it to
        match. This is the fix for attaching a receipt BEFORE the vendor/amount is known (common: the card feed
        supplies the real vendor a day or two later) — otherwise the file keeps its blank-vendor / 0.00 name and
        the OCR->autofill pipeline can't find it. Best-effort: any problem (unreachable receipt root, file
        already moved) leaves the file and stored path untouched and NEVER blocks the save."""
        for doc, fld in (('Receipt','receipt_path'), ('Invoice','invoice_path')):
            stored=self.vars[fld].get().strip()
            if not stored: continue
            try:
                cur=resolve_attachment(stored)
                if not (cur and os.path.exists(cur)): continue
                dest=self.organized_name(doc, Path(cur).suffix, exclude=cur)
                if Path(cur).resolve()==dest.resolve(): continue  # already named right
                shutil.move(cur, dest)
                self.vars[fld].set(str(dest))
            except Exception:
                pass  # a rename is a nicety; the DB save must always go through
    def _supersede_old(self, old_path):
        """A re-attach is replacing THIS expense's current file. NEVER destroy the old one (this app does
        not delete receipts — see detach): move the old organized copy somewhere recoverable and report
        the slot as freed so the new file can reuse the canonical name. Preference: back to the inbox so
        it can be re-filed to the RIGHT expense; failing that, a `_superseded` folder under the receipt
        root. Returns True when the old file no longer occupies its slot (safe to reuse the name), False
        to leave the slot as-is (then the caller gives the new file a fresh, non-colliding name instead of
        overwriting). Conservative: a file that is NOT under the receipt tree, or that another expense
        still points at, is left exactly where it is. Never raises."""
        try:
            if not old_path or not Path(old_path).exists(): return True  # nothing occupies the slot
            anchors=[get_local_setting('receipt_root'),
                     S.scalar('SELECT receipt_root FROM users WHERE id=?', (self.user_map[self.user_var.get()],))]
            if not any(a and is_within(old_path, a) for a in anchors): return False  # not an organized file -> don't touch
            target=Path(old_path).resolve()
            for r in S.rows('SELECT id,receipt_path,invoice_path FROM expenses'):
                if r[0]==getattr(self,'exp_id',None): continue
                for stored in (r[1], r[2]):
                    if not stored: continue
                    try:
                        if Path(resolve_attachment(stored)).resolve()==target: return False  # still in use elsewhere
                    except Exception: pass
            inbox=get_local_setting('inbox_path')
            keep=Path(inbox) if (inbox and Path(inbox).exists()) else Path(get_local_setting('receipt_root'))/'_superseded'
            keep.mkdir(parents=True, exist_ok=True)
            stem,ext=Path(old_path).stem, Path(old_path).suffix
            d=keep/Path(old_path).name; i=2
            while d.exists(): d=keep/f"{stem} ({i}){ext}"; i+=1
            shutil.move(old_path, str(d)); return True
        except Exception: return False
    def attach(self, doc, path=None):
        """Attach a receipt or invoice. `path` given (the receipt match window) skips the file picker."""
        fld='receipt_path' if doc=='Receipt' else 'invoice_path'
        if path: p=path
        else:
            _inbox=get_local_setting('inbox_path'); _initial=_inbox if (_inbox and Path(_inbox).exists()) else str(Path.home())
            p=filedialog.askopenfilename(initialdir=_initial, title=f'Select {doc.lower()}')
        if not p: return
        # A RE-attach must REPLACE this expense's file, not spawn a "<name> (2)" copy and repoint the DB at
        # the copy (the bug that stranded a receipt once the duplicate was deleted). But it must ALSO never
        # destroy the file it is replacing — you might have put it on the wrong expense and still need it.
        # So: preserve the old file first (move it aside, recoverable), and only reuse its name once it is
        # safely out of the slot; if it can't be moved safely, the new file gets a fresh name instead of
        # overwriting anything.
        old=self.vars[fld].get().strip()
        old_resolved=resolve_attachment(old) if old else ''
        try:
            if old_resolved and os.path.exists(old_resolved) and os.path.exists(p) and os.path.samefile(p, old_resolved):
                return  # re-picked the exact same file already attached — nothing to do
        except Exception: pass
        freed=self._supersede_old(old_resolved) if old_resolved else True
        try:
            ext=Path(p).suffix; dest=self.organized_name(doc, ext, exclude=(old_resolved if freed else None))
            inbox=get_local_setting('inbox_path')
            if is_within(p, inbox):  # came from the inbox -> move it out entirely (copy+rename then drop original)
                shutil.move(p, dest); self._staged.append((str(dest), p, True))
            else:
                shutil.copy2(p, dest); self._staged.append((str(dest), p, False))
        except Exception as e:
            # Most often the Receipt root is unset/unreachable on THIS machine — tell the user where to fix it
            # instead of silently doing nothing (the old behavior swallowed the error in the button callback).
            messagebox.showerror('Could not save the receipt',
                f"Couldn't file the {doc.lower()} under:\n{self.organized_root()}\n\n{type(e).__name__}: {e}\n\n"
                f"Fix your Receipt root in Settings (it must be a folder that exists on THIS computer — "
                f"e.g. your Google Drive receipts folder on this machine).", parent=self)
            return
        self.vars[fld].set(str(dest))
        # A record can hold both docs; nudge the status forward without clobbering a later stage.
        cur=self.vars['status'].get()
        if doc=='Receipt':
            if cur in ('', 'Draft', 'Awaiting invoice', 'Awaiting receipt'): self.vars['status'].set('Receipt received')
        else:  # invoice attached; if no receipt yet, we're awaiting the paid receipt
            if not self.vars['receipt_path'].get() and cur in ('', 'Draft', 'Awaiting invoice'): self.vars['status'].set('Awaiting receipt')
    def detach(self, doc):
        """Un-link a misattributed receipt/invoice from this expense. NEVER deletes anything:
        clears the path (saved when you click Save) and optionally moves the file back to the
        inbox so it can be re-attached to the RIGHT expense. NB: the file keeps the name it got
        when it was attached here (date/vendor/amount of THIS expense) — rename if misleading."""
        fld='receipt_path' if doc=='Receipt' else 'invoice_path'
        p=self.vars[fld].get().strip()
        if not p: messagebox.showinfo(f'Detach {doc}', f'No {doc.lower()} is attached.', parent=self); return
        rp=resolve_attachment(p)
        self.vars[fld].set('')
        # Undo attach()'s forward status nudge, but only the receipt-driven stage and only if untouched since.
        if doc=='Receipt' and self.vars['status'].get()=='Receipt received':
            self.vars['status'].set('Awaiting receipt')
        if rp and os.path.exists(rp):
            inbox=get_local_setting('inbox_path')
            if inbox and Path(inbox).exists() and messagebox.askyesno(f'Detach {doc}',
                    f'{doc} detached (takes effect when you Save).\n\nAlso move the file back to your inbox so you can re-attach it to the right expense?\n\n{rp}\n→ {inbox}\n\n(No = leave the file where it is. Nothing is ever deleted.)', parent=self):
                try:
                    stem,ext=Path(rp).stem, Path(rp).suffix
                    dest=Path(inbox)/Path(rp).name; i=2
                    while dest.exists(): dest=Path(inbox)/f"{stem} ({i}){ext}"; i+=1
                    shutil.move(rp, str(dest))
                    messagebox.showinfo(f'Detach {doc}', f'File moved back to the inbox:\n{dest}', parent=self)
                except Exception as e:
                    messagebox.showerror('Move failed', f'{type(e).__name__}: {e}\n\nThe file is untouched at:\n{rp}', parent=self)
    def ocr(self, path_field):
        p=resolve_attachment(self.vars[path_field].get())
        if not p: messagebox.showinfo('No file', f'Attach a {("receipt" if path_field=="receipt_path" else "invoice")} first.'); return
        text=receipt_text(p)
        self.vars['ocr_text'].delete('1.0','end'); self.vars['ocr_text'].insert('1.0', text)
        self.detect_payment_card(text)
    def detect_payment_card(self, text):
        """After OCR, work out WHICH card paid — the difference between 'file it' and 'claim it back'."""
        cards=cards_for(self.user_map.get(self.user_var.get()))
        if not cards: return
        card, conf, why = detect_card(text, cards)
        if not card:
            self.hint_var.set(f'Card not identified: {why}'); return
        want=q(card['payment_type']).strip() or PAYMENT_TYPES[0]
        cur=self.vars['payment_type'].get()
        label=q(card['label']).strip() or f"{q(card['network'])} {q(card['last4'])}".strip()
        if cur==want:
            messagebox.showinfo('Card recognised', f'{why}.\n\nPayment type is already "{want}" — nothing to change.', parent=self); return
        personal = want==PAYMENT_TYPES[1]
        is_rule = not q(card['last4']).strip()  # an any-network rule, not a specific card
        msg=(f'{why}.\n\n' + ('' if is_rule else f'That is your "{label}" card, which you have set up as:\n    {want}\n\n')
             + ('This looks like money you paid yourself and need claiming back.\n\n' if personal else '')
             + f'Change the payment type from "{cur}" to "{want}"?')
        if messagebox.askyesno('Card recognised', msg, parent=self):
            self.vars['payment_type'].set(want); self._concur_hints()

class ReportDialog(tk.Toplevel):
    def __init__(self, master, rep_id=None, default_user_id=None):
        super().__init__(master); self.rep_id=rep_id; self.title('Expense Report'); self.transient(master); self.grab_set()
        data=dict(S.row('SELECT * FROM reports WHERE id=?',(rep_id,))) if rep_id else {}; self.vars={}; self.user_map={r['name']:r['id'] for r in S.rows('SELECT * FROM users ORDER BY name')}
        user_name=next((n for n,i in self.user_map.items() if i==data.get('user_id')), None) or next((n for n,i in self.user_map.items() if i==default_user_id), None) or list(self.user_map)[0]
        self.user_var=tk.StringVar(value=user_name)
        btn=FlowBar(self,padding=4); btn.pack(side='bottom',fill='x'); btn.button('Save',self.save); btn.button('Oracle Codes',self.pick_oracle); btn.button('Close',self.close)
        frm=ttk.Frame(self,padding=10); frm.pack(side='top',fill='both',expand=True); frm.columnconfigure(1,weight=1); row=0
        def add(label, var, values=None):
            nonlocal row; ttk.Label(frm,text=label).grid(row=row,column=0,sticky='w',pady=4); w=ttk.Combobox(frm,textvariable=var,values=values) if values else ttk.Entry(frm,textvariable=var); w.grid(row=row,column=1,sticky='ew',pady=4); row+=1
        add('User', self.user_var, list(self.user_map))
        fields=[('name','Report Name *',''),('report_date','Report Date',today()),('start_date','Start Date',''),('end_date','End Date',''),('travel_purpose','Travel Destination/Business Purpose',''),('travel_type','Travel type',TRAVEL_TYPES),('expense_group_id','Expense Group ID',q(S.get_setting('expense_group_id'))),('report_id','Report Id',''),('currency','Report Currency','US, Dollar'),('approval_status','Approval Status','Not Submitted'),('payment_status','Payment Status','Not Paid'),('grant_type','Grant/Non Grant',GRANT_TYPES),('expense_report_for','Expense Report For',''),('business_unit','Business Unit',''),('comment','Comment','')]
        for f,label,default in fields:
            self.vars[f]=tk.StringVar(value=q(data.get(f, default if isinstance(default,str) else ''))); add(label,self.vars[f], default if isinstance(default,list) else None)
        # Oracle alias gets an autocomplete picker; new reports default to "Unknown"; new entries grow the list on save.
        self.vars['oracle_alias']=tk.StringVar(value=q(data.get('oracle_alias','')) or ('' if rep_id else 'Unknown'))
        ttk.Label(frm,text='Oracle Alias / Code').grid(row=row,column=0,sticky='w',pady=4); OraclePicker(frm, self.vars['oracle_alias']).grid(row=row,column=1,sticky='ew',pady=4); row+=1
        fit_to_screen(self, min_w=720, min_h=500)
        self._baseline=self._snapshot(); self.protocol('WM_DELETE_WINDOW', self.close)
    def pick_oracle(self):
        """Open the oracle list as a PICKER and write the chosen code into this report.

        Two things this has to get right, both of which the old one-liner did not:
        it opened the glossary parented to the MAIN WINDOW with no way to return a value, so the codes
        were there to look at and impossible to actually use; and this dialog holds a modal grab, so a
        child window opened over it takes no clicks until the grab is handed across and back."""
        def done(vals):
            # (code, name, favorite, notes) — same convention as OraclePicker: the code, or the bare
            # name for an entry that has none (e.g. "Unknown").
            self.vars['oracle_alias'].set(q(vals[0]) or q(vals[1]))
        try: self.grab_release()
        except Exception: pass
        g=OracleGlossary(self, on_pick=done)
        g.transient(self)
        try: g.grab_set()
        except Exception: pass
        self.wait_window(g)
        try: self.grab_set()  # take the modal grab back, or the report dialog goes dead
        except Exception: pass
    def _snapshot(self):
        out={k:v.get() for k,v in self.vars.items()}; out['_user']=self.user_var.get(); return out
    def close(self):
        if self._snapshot()!=self._baseline:
            ans=messagebox.askyesnocancel('Unsaved changes','Save your changes to this report before closing?', parent=self)
            if ans is None: return
            if ans: self.save(); return
        self.destroy()
    def save(self):
        if not self.vars['name'].get().strip(): messagebox.showwarning('Required','Report name is required.', parent=self); return
        vals={k:v.get() for k,v in self.vars.items()}; vals['user_id']=self.user_map[self.user_var.get()]
        S.add_oracle(vals.get('oracle_alias',''))  # grow the oracle list if this is a new code
        if self.rep_id:
            S.execute('UPDATE reports SET '+', '.join(f'{k}=?' for k in vals)+' WHERE id=?', tuple(vals.values())+(self.rep_id,))
            # A report's expenses belong to its owner (as Move to User does): changing the user here used to move
            # the report alone, leaving its expenses under the old person, where their own window then lost the report.
            S.execute('UPDATE expenses SET user_id=? WHERE report_id=?', (vals['user_id'], self.rep_id))
        else: S.execute('INSERT INTO reports('+','.join(vals)+') VALUES('+','.join('?'*len(vals))+')', tuple(vals.values()))
        self.master.refresh(); self.destroy()

class ListGlossary(tk.Toplevel):
    """Shared editor for the generated lists (expense codes, oracle codes, vendors): edit notes, toggle favorite, delete.

    With `on_pick` it is also a PICKER: opened from a form that wants one of these values, the list has to
    hand a row back, not just let you curate it. Without it, double-click still means "edit notes" — the
    management use (More ▾ → Glossaries) has no form to answer to."""
    def __init__(self, master, title, columns, load_fn, key_index, fav_col, notes_col, delete_fn,
                 on_pick=None, pick_label='Use this'):
        super().__init__(master); self.title(title); self.geometry('780x520'); self.minsize(640, 400)
        self.load_fn=load_fn; self.key_index=key_index; self.fav_col=fav_col; self.notes_col=notes_col; self.delete_fn=delete_fn; self.cols=columns
        self.on_pick=on_pick
        top=ttk.Frame(self,padding=8); top.pack(fill='x')
        self.search=tk.StringVar(); ttk.Entry(top,textvariable=self.search).pack(side='left',fill='x',expand=True); ttk.Button(top,text='Search',command=self.refresh).pack(side='left')
        self.bar=FlowBar(self,padding=(8,2)); self.bar.pack(fill='x')
        # In pick mode the picking action leads the bar: it is why the window was opened.
        if on_pick: Tooltip(self.bar.button(pick_label,self.pick), 'Put the selected row into the form you came from. Double-click a row (or press Enter) does the same.')
        self.bar.button('Toggle Favorite',self.toggle_fav); self.bar.button('Edit Notes',self.edit_notes); self.bar.button('Delete',self.delete)
        self.tree=ttk.Treeview(self,columns=columns,show='headings')
        for c in columns: self.tree.heading(c,text=c.title()); self.tree.column(c,width=130)
        self.tree.pack(fill='both',expand=True)
        self.tree.bind('<Double-1>', (lambda e: self.pick()) if on_pick else (lambda e: self.edit_notes()))
        if on_pick:
            self.bind('<Return>', lambda e: self.pick())
            ttk.Label(self,text=f'Double-click a row (or select it and press {pick_label}) to put it into the form.',
                      padding=(8,2),foreground='#555').pack(anchor='w',side='bottom')
        self.bind('<Escape>', lambda e: self.destroy()); self.refresh()
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for vals in self.load_fn(self.search.get().strip()): self.tree.insert('', 'end', values=vals)
    def _sel(self):
        item=self.tree.focus(); vals=self.tree.item(item,'values'); return vals or None
    def pick(self):
        """Hand the selected row back to whatever opened this, then close."""
        vals=self._sel()
        if not vals:
            messagebox.showinfo('Pick a row','Select a row first.',parent=self); return
        self.on_pick(vals); self.destroy()
    def toggle_fav(self):
        vals=self._sel()
        if not vals: return
        new=0 if (vals[self.fav_col] in ('1','★','Yes')) else 1; self._update(vals, favorite=new); self.refresh()
    def edit_notes(self):
        vals=self._sel()
        if not vals: return
        notes=simpledialog.askstring('Notes', f'Notes for {vals[self.key_index]}:', initialvalue=vals[self.notes_col], parent=self)
        if notes is not None: self._update(vals, notes=notes); self.refresh()
    def delete(self):
        vals=self._sel()
        if vals and messagebox.askyesno('Confirm delete', f'Delete {vals[self.key_index]}?', parent=self): self.delete_fn(vals); self.refresh()
    def _update(self, vals, favorite=None, notes=None): pass  # overridden per subclass; receives the full row

class CodeGlossary(ListGlossary):
    """Keyed by (code, name) — the same GL code can be listed as several official expense types.
    `tags` holds the colloquial names/aliases your accounting team actually uses (searchable from
    the picker), `notes` explains WHY a code gets used for things that don't literally match it."""
    def __init__(self, master):
        super().__init__(master, 'Expense Code Glossary', ('code','name','tags','favorite','notes'),
                         load_fn=self._load, key_index=0, fav_col=3, notes_col=4,
                         delete_fn=lambda vals: S.execute('DELETE FROM expense_codes WHERE code=? AND name=?',(vals[0],vals[1])))
        self.bar.button('Edit Tags/Aliases', self.edit_tags)
    def _load(self, term):
        t='%'+term+'%'; return [(r['code'],r['name'],r['tags'],'★' if r['favorite'] else '',r['notes']) for r in S.rows('SELECT * FROM expense_codes WHERE code LIKE ? OR name LIKE ? OR tags LIKE ? ORDER BY favorite DESC, code',(t,t,t))]
    def _update(self, vals, favorite=None, notes=None):
        if favorite is not None: S.execute('UPDATE expense_codes SET favorite=? WHERE code=? AND name=?',(favorite,vals[0],vals[1]))
        if notes is not None: S.execute('UPDATE expense_codes SET notes=? WHERE code=? AND name=?',(notes,vals[0],vals[1]))
    def edit_tags(self):
        vals=self._sel()
        if not vals: return
        tags=simpledialog.askstring('Tags / aliases', f'Colloquial names & search tags for {vals[0]} — {vals[1]}\n(comma-separated; the code picker matches these too):', initialvalue=vals[2], parent=self)
        if tags is not None: S.execute('UPDATE expense_codes SET tags=? WHERE code=? AND name=?',(tags,vals[0],vals[1])); self.refresh()

class OracleGlossary(ListGlossary):
    def __init__(self, master, on_pick=None):
        super().__init__(master, 'Oracle / Account Codes', ('code','name','favorite','notes'),
                         load_fn=self._load, key_index=1, fav_col=2, notes_col=3, delete_fn=lambda vals: S.execute('DELETE FROM oracle_codes WHERE name=?',(vals[1],)),
                         on_pick=on_pick, pick_label='Use this code')
        self.bar.button('Add Oracle Code', self.add)
    def _load(self, term):
        t='%'+term+'%'; return [(r['code'],r['name'],'★' if r['favorite'] else '',r['notes']) for r in S.rows('SELECT * FROM oracle_codes WHERE code LIKE ? OR name LIKE ? ORDER BY favorite DESC, name',(t,t))]
    def _update(self, vals, favorite=None, notes=None):
        if favorite is not None: S.execute('UPDATE oracle_codes SET favorite=? WHERE name=?',(favorite,vals[1]))
        if notes is not None: S.execute('UPDATE oracle_codes SET notes=? WHERE name=?',(notes,vals[1]))
    def add(self): OracleEditor(self, self.refresh)

class OracleEditor(tk.Toplevel):
    """Add one org/oracle alias: code and name together in a single window.

    This replaced a chain of two prompt boxes opened off the glossary. Chained modals are how you end up
    with input grabbed by a window that is behind another one, which reads to the user as a freeze."""
    def __init__(self, master, on_saved):
        super().__init__(master); self.title('Add Oracle Code'); self.transient(master); self.grab_set()
        self.on_saved=on_saved
        frm=ttk.Frame(self,padding=10); frm.pack(fill='both',expand=True); frm.columnconfigure(1,weight=1)
        self.code=tk.StringVar(); self.name=tk.StringVar(); self.notes=tk.StringVar()
        for i,(label,var,hint) in enumerate([('Code',self.code,'the number Concur shows in brackets'),
                                             ('Name',self.name,'what it is called on the report'),
                                             ('Notes',self.notes,'when you use it (optional)')]):
            ttk.Label(frm,text=label).grid(row=i,column=0,sticky='w',pady=3)
            ttk.Entry(frm,textvariable=var).grid(row=i,column=1,sticky='ew')
            ttk.Label(frm,text=hint,foreground='#777').grid(row=i,column=2,sticky='w',padx=(6,0))
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        bar.button('Save',self.save); bar.button('Cancel',self.destroy)
        self.bind('<Escape>', lambda e: self.destroy()); self.bind('<Return>', lambda e: self.save())
        fit_to_screen(self, min_w=520, min_h=220)
    def save(self):
        code=self.code.get().strip(); name=self.name.get().strip()
        if not code and not name: messagebox.showerror('Add Oracle Code','Give it a code or a name.',parent=self); return
        try: S.execute('INSERT OR IGNORE INTO oracle_codes(code,name,notes) VALUES(?,?,?)',(code,name or code,self.notes.get().strip()))
        except Exception as e: messagebox.showerror('Add failed', str(e), parent=self); return
        self.on_saved(); self.destroy()

class VendorGlossary(ListGlossary):
    def __init__(self, master):
        super().__init__(master, 'Vendors & Templates', ('name','favorite','last_code','last_label','notes'),
                         load_fn=self._load, key_index=0, fav_col=1, notes_col=4, delete_fn=lambda vals: S.execute('DELETE FROM vendors WHERE name=?',(vals[0],)))
    def _load(self, term):
        t='%'+term+'%'; return [(r['name'],'★' if r['favorite'] else '',r['last_code'],r['last_label'],r['notes']) for r in S.rows('SELECT * FROM vendors WHERE name LIKE ? OR last_code LIKE ? ORDER BY favorite DESC, name',(t,t))]
    def _update(self, vals, favorite=None, notes=None):
        if favorite is not None: S.execute('UPDATE vendors SET favorite=? WHERE name=?',(favorite,vals[0]))
        if notes is not None: S.execute('UPDATE vendors SET notes=? WHERE name=?',(notes,vals[0]))

class SaveTemplateDialog(tk.Toplevel):
    """Field-picker for 'Save this expense as a template': name it, then tick which of the current expense's
    filled fields to bake in. Vendor is always required and always included (it is the template's anchor)."""
    def __init__(self, master, values, on_saved=None):
        super().__init__(master); self.title('Save as Template'); self.transient(master); self.grab_set()
        self.values=values or {}; self.on_saved=on_saved; self.checks={}
        frm=ttk.Frame(self,padding=10); frm.pack(side='top',fill='both',expand=True); frm.columnconfigure(1,weight=1); row=0
        ttk.Label(frm,text='Template name *').grid(row=row,column=0,sticky='w',pady=3)
        self.name_var=tk.StringVar(value=(q(self.values.get('vendor','')).strip() or 'New template'))
        ttk.Entry(frm,textvariable=self.name_var).grid(row=row,column=1,sticky='ew',pady=3); row+=1
        ttk.Label(frm,text='Include these fields:').grid(row=row,column=0,columnspan=2,sticky='w',pady=(8,2)); row+=1
        for f,label in TEMPLATE_FIELDS:
            val=q(self.values.get(f,'')).strip()
            if not val and f!='vendor': continue  # only offer fields that actually have a value (vendor always shown)
            var=tk.IntVar(value=1); self.checks[f]=var
            cb=ttk.Checkbutton(frm, variable=var, text=label); cb.grid(row=row,column=0,sticky='w')
            if f=='vendor': cb.state(['disabled','selected'])  # vendor is mandatory in every template
            ttk.Label(frm,text=(val[:60] or '(empty)')).grid(row=row,column=1,sticky='w'); row+=1
        btn=FlowBar(self,padding=4); btn.pack(side='bottom',fill='x'); btn.button('Save Template',self.save); btn.button('Cancel',self.destroy)
        fit_to_screen(self, min_w=480, min_h=320)
    def save(self):
        name=self.name_var.get().strip()
        if not name: messagebox.showwarning('Name required','Enter a template name.', parent=self); return
        vendor=q(self.values.get('vendor','')).strip()
        if not vendor: messagebox.showwarning('Vendor required','A template must include a vendor.', parent=self); return
        fields={f:self.values.get(f,'') for f,var in self.checks.items() if var.get()}; fields['vendor']=vendor
        if S.row('SELECT 1 FROM templates WHERE name=?',(name,)) and not messagebox.askyesno('Overwrite?', f'A template named "{name}" already exists. Replace it?', parent=self): return
        S.upsert_template(name, vendor, fields)
        if self.on_saved: self.on_saved()
        self.destroy()

class TemplateEditor(tk.Toplevel):
    """Create or edit a template directly (home-screen management). Name + every template-eligible field."""
    def __init__(self, master, tpl_id=None, on_saved=None):
        super().__init__(master); self.title('Template'); self.transient(master); self.grab_set()
        self.tpl_id=tpl_id; self.on_saved=on_saved; self.vars={}
        data=dict(S.row('SELECT * FROM templates WHERE id=?',(tpl_id,))) if tpl_id else {}
        try: fields=json.loads(data['fields']) if data.get('fields') else {}
        except Exception: fields={}
        btn=FlowBar(self,padding=4); btn.pack(side='bottom',fill='x'); btn.button('Save',self.save); btn.button('Close',self.destroy)
        frm=ttk.Frame(self,padding=10); frm.pack(side='top',fill='both',expand=True); frm.columnconfigure(1,weight=1); row=0
        ttk.Label(frm,text='Template name *').grid(row=row,column=0,sticky='w',pady=3)
        self.name_var=tk.StringVar(value=q(data.get('name',''))); ttk.Entry(frm,textvariable=self.name_var).grid(row=row,column=1,sticky='ew',pady=3); row+=1
        # Pre-create all vars first so the CodePicker can bind the label var that appears later in the field list.
        for f,_ in TEMPLATE_FIELDS:
            self.vars[f]=tk.IntVar(value=int(fields.get(f,0) or 0)) if f in TEMPLATE_BOOL_FIELDS else tk.StringVar(value=q(fields.get(f,'')))
        for f,label in TEMPLATE_FIELDS:
            if f in TEMPLATE_BOOL_FIELDS:
                ttk.Checkbutton(frm,text=label,variable=self.vars[f]).grid(row=row,column=1,sticky='w',pady=1); row+=1; continue
            ttk.Label(frm,text=label+(' *' if f=='vendor' else '')).grid(row=row,column=0,sticky='w',pady=2)
            if f=='expense_type_code': CodePicker(frm, self.vars['expense_type_code'], self.vars['expense_type_label'], vendor_var=self.vars.get('vendor')).grid(row=row,column=1,sticky='ew',pady=2)
            else: ttk.Entry(frm,textvariable=self.vars[f]).grid(row=row,column=1,sticky='ew',pady=2)
            row+=1
        fit_to_screen(self, min_w=520, min_h=480)
    def save(self):
        name=self.name_var.get().strip(); vendor=self.vars['vendor'].get().strip()
        if not name: messagebox.showwarning('Name required','Enter a template name.', parent=self); return
        if not vendor: messagebox.showwarning('Vendor required','A template must have a vendor.', parent=self); return
        fields={}
        for f,_ in TEMPLATE_FIELDS:
            v=self.vars[f]
            if isinstance(v, tk.IntVar):
                if v.get(): fields[f]=int(v.get())
            elif v.get().strip(): fields[f]=v.get().strip()
        fields['vendor']=vendor
        if self.tpl_id: S.update_template(self.tpl_id, name, vendor, fields)
        else:
            if S.row('SELECT 1 FROM templates WHERE name=?',(name,)) and not messagebox.askyesno('Overwrite?', f'A template named "{name}" already exists. Replace it?', parent=self): return
            S.upsert_template(name, vendor, fields)
        if self.on_saved: self.on_saved()
        self.destroy()

class TemplateGlossary(tk.Toplevel):
    """Home-screen template management: list, create, edit, and delete expense templates."""
    def __init__(self, master):
        super().__init__(master); self.title('Templates'); self.transient(master)
        bar=FlowBar(self,padding=8); bar.pack(side='top',fill='x')
        for txt,cmd in [('New',self.new),('Edit',self.edit),('Delete',self.delete),('Close',self.destroy)]: bar.button(txt,cmd)
        self.tree=ttk.Treeview(self,columns=('name','vendor','code','summary'),show='headings')
        for c,w in [('name',160),('vendor',140),('code',90),('summary',340)]: self.tree.heading(c,text=c.title()); self.tree.column(c,width=w)
        self.tree.pack(fill='both',expand=True,padx=6,pady=6); self.tree.bind('<Double-1>', lambda e: self.edit())
        self.ids={}; self.refresh(); fit_to_screen(self, min_w=640, min_h=380)
    def refresh(self):
        self.tree.delete(*self.tree.get_children()); self.ids={}
        for r in S.get_templates():
            try: f=json.loads(r['fields']) if r['fields'] else {}
            except Exception: f={}
            summary=', '.join(f"{k}={v}" for k,v in f.items() if k!='vendor' and v not in ('',0,'0'))[:120]
            iid=self.tree.insert('', 'end', values=(('★ ' if r['is_default'] else '')+r['name'], r['vendor'], f.get('expense_type_code',''), summary))
            self.ids[iid]=r['id']
    def _sel_id(self): return self.ids.get(self.tree.focus())
    def new(self): TemplateEditor(self, on_saved=self.refresh)
    def edit(self):
        tid=self._sel_id()
        if tid: TemplateEditor(self, tpl_id=tid, on_saved=self.refresh)
        else: messagebox.showinfo('Edit template','Select a template first.', parent=self)
    def delete(self):
        tid=self._sel_id()
        if tid and messagebox.askyesno('Delete template','Delete the selected template?', parent=self):
            S.execute('DELETE FROM templates WHERE id=?',(tid,)); self.refresh()

class AssignReportDialog(tk.Toplevel):
    """Pick an existing report from a list (or unassign) instead of typing the name. Accepts one expense id
    or a list of them (bulk assign from a multi-selection).

    The list is SPLIT: reports still open (not yet submitted in Concur) sit at the top, already-filed ones
    below a heading. A flat A-Z list buried the three reports he can actually still add to among a year of
    dead ones — the whole point of picking from a list is not having to remember which is which."""
    def __init__(self, master, exp_id, user_id, on_done):
        super().__init__(master); self.title('Assign to Report'); self.geometry('460x400'); self.minsize(380, 320)
        self.transient(master); self.grab_set(); self.on_done=on_done
        self.exp_ids=list(exp_id) if isinstance(exp_id,(list,tuple,set)) else [exp_id]
        self.reps=S.rows('SELECT id,name,status FROM reports WHERE user_id=? ORDER BY name',(user_id,))
        openr=[r for r in self.reps if q(r['status'])!='Filed']; filed=[r for r in self.reps if q(r['status'])=='Filed']
        n=len(self.exp_ids)
        ttk.Label(self,text=(f'Assign these {n} expenses to:' if n!=1 else 'Assign this expense to:'),padding=8).pack(anchor='w')
        self.lb=tk.Listbox(self); self.lb.pack(fill='both',expand=True,padx=8)
        # `entries` runs line-for-line with the listbox: a report id, None for <Unassigned>, or the HEADING
        # sentinel for the two grey divider lines (which are not a choice you can make).
        self.entries=[]
        def add_line(text, entry, grey=False):
            self.lb.insert('end', text); self.entries.append(entry)
            if grey: self.lb.itemconfig(self.lb.size()-1, foreground='#7a7a7a')
        add_line('<Unassigned>', None)
        if openr:
            add_line('— Open reports (not filed yet) —', self.HEADING, grey=True)
            for r in openr: add_line(r['name'], r['id'])
        if filed:
            add_line('— Already filed in Concur —', self.HEADING, grey=True)
            for r in filed: add_line(r['name'], r['id'], grey=True)
        if not self.reps: add_line('(no reports yet for this user)', self.HEADING, grey=True)
        ttk.Label(self,text='Open reports are the ones you can still add to. Filed ones are already submitted —\n'
                            'assigning to one is allowed, but it will not change what Concur already has.',
                  padding=(8,4),foreground='#555',justify='left').pack(anchor='w')
        btn=FlowBar(self,padding=8); btn.pack(side='bottom',fill='x'); btn.button('Assign',self.assign); btn.button('Cancel',self.destroy)
        self.lb.bind('<Double-1>', lambda e: self.assign()); self.bind('<Escape>', lambda e: self.destroy())
    HEADING = object()  # marks a divider line: shown, greyed, and never assignable
    def assign(self):
        sel=self.lb.curselection()
        if not sel: return
        rid=self.entries[sel[0]]
        if rid is self.HEADING:
            messagebox.showinfo('Assign to Report','That line is a heading — pick one of the reports under it.',parent=self); return
        for eid in self.exp_ids: S.assign_to_report(eid, rid)
        if rid:
            try: collect_report_receipts(rid)  # keep the report's folder of receipts current
            except Exception: pass
        self.on_done(); self.destroy()

def receipt_request_text(rows, include_total=True):
    """Plain text for chasing receipts by email. Deliberately dumb formatting: no tabs, no aligned columns,
    no markdown — those all fall apart when pasted into Gmail or Outlook. One expense per line, in the only
    three facts the other person needs to FIND the receipt (vendor, amount, date). Nothing about Concur.
    When any expense says who it is waiting on, the lines are grouped under each person's name."""
    def when(d):
        try: return datetime.strptime(q(d)[:10], '%Y-%m-%d').strftime('%b %-d, %Y')
        except Exception:
            try: return datetime.strptime(q(d)[:10], '%Y-%m-%d').strftime('%b %d, %Y').replace(' 0', ' ')
            except Exception: return q(d)
    def line(r, note=''):
        return (f"• {q(r['vendor']).strip() or '(no vendor)'} — ${money_part(r['amount'])} — {when(r['transaction_date'])}"
                + (f" ({note})" if note else ''))
    def waiting_on(r):
        return q(r['receipt_from']).strip() if 'receipt_from' in r.keys() else ''
    if not any(waiting_on(r) for r in rows):
        lines=[line(r) for r in rows]   # nobody named: exactly the list it has always been
    else:
        # Grouped by WHO, so each block can go to the person who has those receipts. "Sam, from the shared
        # travel account" files under Sam, and the rest of what was typed rides on that line as a reminder.
        groups={}; heads={}; nobody=[]
        for r in rows:
            who, _, note = waiting_on(r).partition(',')
            who=' '.join(who.split()); note=note.strip()
            if not who: nobody.append(r); continue
            key=who.casefold(); heads.setdefault(key, who)
            groups.setdefault(key, []).append(line(r, note))
        lines=[]
        for key, group in groups.items():
            if lines: lines.append('')
            lines.append(f"{heads[key]}:"); lines.extend(group)
        if nobody:
            lines.append(''); lines.append('Everyone else:'); lines.extend(line(r) for r in nobody)
    if include_total and rows:
        total=sum(abs(float(r['amount'] or 0)) for r in rows)
        lines.append('')
        lines.append(f"{len(rows)} receipt{'' if len(rows)==1 else 's'}, ${total:,.2f} total")
    return '\n'.join(lines)

class AttendeeDialog(tk.Toplevel):
    """Your own address book of attendees, and the bridge to Concur's import.

    Concur's version makes you search one person at a time and is fussy about what it will take. This one
    accepts a paste of almost anything, tidies it, and hands back a file Concur's importer will swallow."""
    TYPE_LABELS = dict(ATTENDEE_TYPES)
    def __init__(self, master, on_pick=None, preselect=''):
        super().__init__(master); self.title('Attendees'); self.transient(master); self.grab_set()
        self.on_pick=on_pick
        top=ttk.Frame(self,padding=(10,8,10,2)); top.pack(fill='x')
        ttk.Label(top,text='Search').pack(side='left')
        self.term=tk.StringVar(); e=ttk.Entry(top,textvariable=self.term,width=28); e.pack(side='left',padx=6)
        self.term.trace_add('write', lambda *a: self.refresh())
        ttk.Label(top,text='Ticked people go onto the expense and into the Concur file.',foreground='#555').pack(side='left',padx=8)
        self.tree=ttk.Treeview(self,columns=('name','email','type','company'),show='headings',selectmode='extended')
        for c,w,t in [('name',190,'Name'),('email',210,'Email'),('type',140,'Attendee type'),('company',150,'Company')]:
            self.tree.heading(c,text=t); self.tree.column(c,width=w)
        self.tree.pack(fill='both',expand=True,padx=10,pady=6)
        bar=FlowBar(self,padding=(10,4)); bar.pack(fill='x')
        pick=ttk.LabelFrame(bar,text=' Ticked people ',padding=(6,2))
        for txt,cmd,tip in [('Use on this expense',self.use,'Put the ticked people on the expense you came from.'),
                            ('Export for Concur…',self.export,'Write the Concur attendee-import spreadsheet for the ticked people, ready to upload under Add Attendees → Import Attendees.'),
                            ('Copy emails',self.copy_emails,'Copy their addresses, tidied to the domain Concur holds — for finding employees in Concur\'s own search.')]:
            b=ttk.Button(pick,text=txt,command=cmd); b.pack(side='left',padx=2); Tooltip(b,tip)
        bar.attach(pick)
        book=ttk.LabelFrame(bar,text=' Address book ',padding=(6,2))
        for txt,cmd in [('Paste people…',self.paste_import),('Edit…',self.edit),('Delete',self.delete),('Close',self.destroy)]:
            ttk.Button(book,text=txt,command=cmd).pack(side='left',padx=2)
        bar.attach(book)
        self.bind('<Escape>', lambda e: self.destroy()); self.tree.bind('<Double-1>', lambda e: self.edit())
        self.refresh()
        if preselect: self.preselect(preselect)
        fit_to_screen(self, min_w=760, min_h=420)
    def refresh(self):
        keep={self.tree.item(i,'values')[1] for i in self.tree.selection()}
        self.tree.delete(*self.tree.get_children())
        t=f"%{self.term.get().strip()}%"
        rows=S.rows('SELECT * FROM contacts WHERE last_name LIKE ? OR first_name LIKE ? OR email LIKE ? OR company LIKE ? '
                    'ORDER BY use_count DESC, last_name, first_name',(t,t,t,t))
        for r in rows:
            self.tree.insert('','end',iid=str(r['id']),
                             values=(f"{q(r['last_name'])}, {q(r['first_name'])}".strip(', '), q(r['email']),
                                     self.TYPE_LABELS.get(q(r['atn_type']), q(r['atn_type'])), q(r['company'])))
        if keep:
            back=[i for i in self.tree.get_children() if self.tree.item(i,'values')[1] in keep]
            if back: self.tree.selection_set(*back)
    def preselect(self, names):
        want={n.strip().lower() for n in q(names).replace(';','\n').split('\n') if n.strip()}
        hit=[i for i in self.tree.get_children()
             if self.tree.item(i,'values')[0].lower() in want or self.tree.item(i,'values')[1].lower() in want]
        if hit: self.tree.selection_set(*hit)
    def chosen(self):
        return [S.row('SELECT * FROM contacts WHERE id=?',(int(i),)) for i in self.tree.selection()]
    def paste_import(self): ContactPasteDialog(self, self.refresh)
    def edit(self):
        f=self.tree.focus()
        if not f: messagebox.showinfo('Attendees','Pick someone first.',parent=self); return
        ContactEditor(self, S.row('SELECT * FROM contacts WHERE id=?',(int(f),)), self.refresh)
    def delete(self):
        rows=self.chosen()
        if rows and messagebox.askyesno('Delete', f'Remove {len(rows)} person(s) from your address book?', parent=self):
            for r in rows: S.execute('DELETE FROM contacts WHERE id=?',(r['id'],))
            self.refresh()
    def _need(self):
        rows=self.chosen()
        if not rows: messagebox.showinfo('Attendees','Tick the people you want first.',parent=self)
        return rows
    def use(self):
        rows=self._need()
        if not rows: return
        for r in rows: S.execute('UPDATE contacts SET use_count=use_count+1 WHERE id=?',(r['id'],))
        if self.on_pick: self.on_pick(rows)
        self.destroy()
    def copy_emails(self):
        rows=self._need()
        if not rows: return
        body='; '.join(q(r['email']) for r in rows if q(r['email']).strip())
        self.clipboard_clear(); self.clipboard_append(body); self.update()
        messagebox.showinfo('Copied', f'{len(body.split(";")) if body else 0} address(es) copied.\n\n{body}', parent=self)
    def export(self):
        rows=self._need()
        if not rows: return
        p=filedialog.asksaveasfilename(defaultextension='.xlsx', initialfile='ConcurAttendees.xlsx',
                                       filetypes=[('Excel','*.xlsx')], title='Save the Concur attendee import file', parent=self)
        if not p: return
        try: write_xlsx(p, attendee_rows(rows))
        except Exception as e: messagebox.showerror('Export failed', str(e), parent=self); return
        for r in rows: S.execute('UPDATE contacts SET use_count=use_count+1 WHERE id=?',(r['id'],))
        if messagebox.askyesno('Saved', f'{len(rows)} attendee(s) written to:\n{p}\n\nIn Concur: Add Attendees → '
                               'Import Attendees → Upload Spreadsheet.\n\nOpen the folder now?', parent=self):
            open_file_location(p)

class ContactPasteDialog(tk.Toplevel):
    """Paste people in from anywhere. Shows what it understood BEFORE anything is saved."""
    def __init__(self, master, on_saved):
        super().__init__(master); self.title('Paste people'); self.transient(master); self.grab_set()
        self.on_saved=on_saved
        ttk.Label(self,padding=(10,8,10,2),justify='left',text=
                  'Paste names, addresses, or both — one per line. All of these work:\n'
                  '    Chidi Okafor <c.okafor@mail.example.edu>   Whitfield, Dana; dwhitfield@example.edu; Example Co\n'
                  '    c.okafor@mail.example.edu                  Reyes⇥Marisol⇥mreyes@example.edu').pack(anchor='w')
        self.txt=tk.Text(self,height=9,width=68,wrap='none'); self.txt.pack(fill='both',expand=True,padx=10,pady=4)
        row=ttk.Frame(self,padding=(10,2)); row.pack(fill='x')
        ttk.Label(row,text='Treat them as').pack(side='left')
        self.kind=tk.StringVar(value='Employee')
        ttk.Combobox(row,textvariable=self.kind,values=[lbl for _,lbl in ATTENDEE_TYPES],state='readonly',width=22).pack(side='left',padx=6)
        self.preview=ttk.Label(self,text='',padding=(10,2),foreground='#555',justify='left',wraplength=560)
        self.preview.pack(anchor='w')
        self.txt.bind('<KeyRelease>', lambda e: self.show_preview())
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        bar.button('Add them',self.save); bar.button('Cancel',self.destroy)
        self.bind('<Escape>', lambda e: self.destroy()); self.txt.focus_set()
        fit_to_screen(self, min_w=600, min_h=380)
    def _code(self): return next((c for c,l in ATTENDEE_TYPES if l==self.kind.get()), 'SYSEMP')
    def parsed(self): return parse_contact_blob(self.txt.get('1.0','end-1c'), self._code())
    def show_preview(self):
        got=self.parsed()
        if not got: self.preview.configure(text=''); return
        shown=', '.join(f"{p['first_name']} {p['last_name']}".strip() + (f" <{p['email']}>" if p['email'] else '') for p in got[:4])
        self.preview.configure(text=f"Understood {len(got)} person(s): {shown}" + (' …' if len(got)>4 else ''))
    def save(self):
        got=self.parsed()
        if not got: messagebox.showinfo('Paste people','Nothing recognisable in there yet.',parent=self); return
        added=updated=0
        for c in got:
            _id, is_new = S.upsert_contact(c)
            added += 1 if is_new else 0; updated += 0 if is_new else 1
        self.on_saved()
        messagebox.showinfo('Added', f'{added} new, {updated} already known.', parent=self)
        self.destroy()

class ContactEditor(tk.Toplevel):
    """One person. Email is tidied to the domain Concur holds as you save."""
    def __init__(self, master, row, on_saved):
        super().__init__(master); self.title('Attendee'); self.transient(master); self.grab_set()
        self.row=row; self.on_saved=on_saved
        frm=ttk.Frame(self,padding=10); frm.pack(fill='both',expand=True); frm.columnconfigure(1,weight=1)
        self.v={}
        for i,(f,label) in enumerate([('last_name','Last name'),('first_name','First name'),('email','Email'),
                                      ('company','Company'),('title','Attendee title')]):
            ttk.Label(frm,text=label).grid(row=i,column=0,sticky='w',pady=3)
            self.v[f]=tk.StringVar(value=q(row[f]) if row else '')
            ttk.Entry(frm,textvariable=self.v[f]).grid(row=i,column=1,sticky='ew')
        ttk.Label(frm,text='Attendee type').grid(row=5,column=0,sticky='w',pady=3)
        cur=dict(ATTENDEE_TYPES).get(q(row['atn_type']) if row else 'SYSEMP','Employee')
        self.kind=tk.StringVar(value=cur)
        ttk.Combobox(frm,textvariable=self.kind,values=[l for _,l in ATTENDEE_TYPES],state='readonly').grid(row=5,column=1,sticky='ew')
        ttk.Label(frm,text='Only the type, last name and first name reach Concur\'s import file.',
                  foreground='#555').grid(row=6,column=1,sticky='w',pady=(4,0))
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        bar.button('Save',self.save); bar.button('Cancel',self.destroy)
        self.bind('<Escape>', lambda e: self.destroy()); fit_to_screen(self, min_w=480, min_h=300)
    def save(self):
        last=self.v['last_name'].get().strip(); first=self.v['first_name'].get().strip()
        if not last and not first: messagebox.showerror('Attendee','A name is required.',parent=self); return
        code=next((c for c,l in ATTENDEE_TYPES if l==self.kind.get()),'SYSEMP')
        vals=(last, first, normalize_email(self.v['email'].get()), self.v['company'].get().strip(),
              self.v['title'].get().strip(), code)
        if self.row: S.execute('UPDATE contacts SET last_name=?,first_name=?,email=?,company=?,title=?,atn_type=? WHERE id=?', vals+(self.row['id'],))
        else: S.upsert_contact(dict(zip(('last_name','first_name','email','company','title','atn_type'), vals)))
        self.on_saved(); self.destroy()

class CardsDialog(tk.Toplevel):
    """The cards you might pay with, so OCR can tell whose money it was.

    Each row is last four + network + which payment type that card means. Both halves matter: matching a
    receipt on the digits alone snags invoice numbers, on the network alone snags every payment footer."""
    def __init__(self, master, user_id=None):
        super().__init__(master); self.title('My cards'); self.transient(master); self.grab_set()
        self.user_id=user_id if user_id is not None else getattr(master,'current_user_id',lambda: None)()
        ttk.Label(self,text='Cards you pay with. When you OCR a receipt, Concur Buddy matches the last four first.\n'
                            'A row with NO last four is a rule for any card on that network (e.g. any Visa = personal),\n'
                            'used only when the receipt names one network and none of your card numbers.',padding=(10,8,10,4)).pack(anchor='w')
        self.tree=ttk.Treeview(self,columns=('last4','network','pay','label','who'),show='headings',height=6)
        for c,w,t in [('last4',66,'Last 4'),('network',100,'Network'),('pay',240,'Means this payment type'),('label',140,'Your name for it'),('who',110,'Whose card')]:
            self.tree.heading(c,text=t); self.tree.column(c,width=w)
        self.tree.pack(fill='both',expand=True,padx=10,pady=4); self.tree.bind('<Double-1>', lambda e: self.edit())
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        for txt,cmd in [('Add…',self.add),('Edit…',self.edit),('Delete',self.delete),('Close',self.destroy)]: bar.button(txt,cmd)
        self.bind('<Escape>', lambda e: self.destroy())
        self.refresh(); fit_to_screen(self, min_w=620, min_h=320)
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        names={i:n for n,i in {r['name']:r['id'] for r in S.rows('SELECT id,name FROM users')}.items()}
        for r in cards_for(self.user_id):
            self.tree.insert('','end',iid=str(r['id']),values=(q(r['last4']).strip() or 'any',r['network'],r['payment_type'],r['label'],
                                                               names.get(r['user_id'],'everyone')))
    def _sel(self):
        f=self.tree.focus(); return S.row('SELECT * FROM cards WHERE id=?',(int(f),)) if f else None
    def add(self): CardEditor(self, None, self.refresh, self.user_id)
    def edit(self):
        r=self._sel()
        if r: CardEditor(self, r, self.refresh, self.user_id)
        else: messagebox.showinfo('My cards','Pick a card first.',parent=self)
    def delete(self):
        r=self._sel()
        what=(f"the card ending {r['last4']}" if q(r['last4']).strip() else f"the any-{r['network']} rule") if r else ''
        if r and messagebox.askyesno('Delete card', f"Forget {what}?", parent=self):
            S.execute('DELETE FROM cards WHERE id=?',(r['id'],)); self.refresh()

class CardEditor(tk.Toplevel):
    """Add or change one card."""
    def __init__(self, master, row, on_saved, user_id=None):
        super().__init__(master); self.title('Card'); self.transient(master); self.grab_set()
        self.row=row; self.on_saved=on_saved
        self.users={r['name']:r['id'] for r in S.rows('SELECT id,name FROM users ORDER BY name')}
        owner=next((n for n,i in self.users.items() if i==(row['user_id'] if row else user_id)), 'everyone')
        frm=ttk.Frame(self,padding=10); frm.pack(fill='both',expand=True); frm.columnconfigure(1,weight=1)
        get=lambda k,d='': q(row[k]) if row else d
        self.last4=tk.StringVar(value=get('last4')); self.net=tk.StringVar(value=get('network','Visa'))
        self.pay=tk.StringVar(value=get('payment_type',PAYMENT_TYPES[1])); self.label=tk.StringVar(value=get('label'))
        ttk.Label(frm,text='Last 4 digits').grid(row=0,column=0,sticky='w',pady=3)
        l4=ttk.Frame(frm); l4.grid(row=0,column=1,sticky='w')
        ttk.Entry(l4,textvariable=self.last4,width=8).pack(side='left')
        ttk.Label(l4,text='  blank = any card on this network',foreground='#555').pack(side='left')
        ttk.Label(frm,text='Network').grid(row=1,column=0,sticky='w',pady=3)
        ttk.Combobox(frm,textvariable=self.net,values=list(CARD_NETWORKS),state='readonly',width=16).grid(row=1,column=1,sticky='w')
        ttk.Label(frm,text='Means this payment type').grid(row=2,column=0,sticky='w',pady=3)
        ttk.Combobox(frm,textvariable=self.pay,values=PAYMENT_TYPES,state='readonly').grid(row=2,column=1,sticky='ew')
        ttk.Label(frm,text='Your name for it').grid(row=3,column=0,sticky='w',pady=3)
        ttk.Entry(frm,textvariable=self.label).grid(row=3,column=1,sticky='ew')
        ttk.Label(frm,text='Whose card').grid(row=4,column=0,sticky='w',pady=3)
        self.owner=tk.StringVar(value=owner)
        ttk.Combobox(frm,textvariable=self.owner,values=['everyone']+list(self.users),state='readonly').grid(row=4,column=1,sticky='ew')
        ttk.Label(frm,text='e.g. "personal Visa" — only ever shown to you. Two people\'s cards are separate:\n'
                           'a card set to one user is never matched against another user\'s receipt.',
                  foreground='#555',justify='left').grid(row=5,column=1,sticky='w',pady=(4,0))
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        bar.button('Save',self.save); bar.button('Cancel',self.destroy)
        self.bind('<Escape>', lambda e: self.destroy()); fit_to_screen(self, min_w=460, min_h=260)
    def save(self):
        d=re.sub(r'\D','',self.last4.get())[-4:]
        if len(d) not in (0,4):
            messagebox.showerror('Card','Enter the last 4 digits, or leave it blank for "any card on this network".',parent=self); return
        uid=self.users.get(self.owner.get())  # None = everyone's
        if self.row: S.execute('UPDATE cards SET last4=?,network=?,payment_type=?,label=?,user_id=? WHERE id=?',
                               (d,self.net.get(),self.pay.get(),self.label.get().strip(),uid,self.row['id']))
        else:
            if S.row('SELECT 1 FROM cards WHERE last4=? AND network=? AND (user_id IS ? OR user_id=?)',(d,self.net.get(),uid,uid)):
                what=f'A {self.net.get()} ending {d}' if d else f'An any-{self.net.get()} rule'
                messagebox.showerror('Card',f'{what} is already set up for {self.owner.get()}.',parent=self); return
            S.execute('INSERT INTO cards(last4,network,payment_type,label,user_id) VALUES(?,?,?,?,?)',
                      (d,self.net.get(),self.pay.get(),self.label.get().strip(),uid))
        self.on_saved(); self.destroy()

class ReceiptRequestDialog(tk.Toplevel):
    """The 'please send me these receipts' list, ready to paste into an email.

    Deliberately NOT an email client: it hands over plain text and gets out of the way, because the message
    around it is his to write and every mail app mangles rich formatting differently."""
    def __init__(self, master, rows):
        super().__init__(master); self.title('Receipt request'); self.transient(master); self.grab_set()
        ttk.Label(self,text=f"{len(rows)} expense{'' if len(rows)==1 else 's'} — plain text, safe to paste "
                            "straight into Gmail or Outlook.",padding=(10,8,10,2)).pack(anchor='w')
        self.txt=tk.Text(self,height=12,width=64,wrap='word'); self.txt.pack(fill='both',expand=True,padx=10,pady=4)
        self.txt.insert('1.0', receipt_request_text(rows))
        ttk.Label(self,text='Edit it here first if you like — Copy takes whatever is in the box.',
                  padding=(10,0),foreground='#555').pack(anchor='w')
        bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        Tooltip(bar.button('Copy to clipboard',self.copy),'Puts the text on the clipboard, ready to paste into an email.')
        bar.button('Select all',self.select_all); bar.button('Close',self.destroy)
        self.bind('<Escape>', lambda e: self.destroy())
        self.txt.focus_set(); fit_to_screen(self, min_w=520, min_h=340)
    def select_all(self):
        self.txt.tag_add('sel','1.0','end-1c'); self.txt.focus_set()
    def copy(self):
        body=self.txt.get('1.0','end-1c')
        self.clipboard_clear(); self.clipboard_append(body); self.update()
        try: self.master.flash_status('Receipt list copied to clipboard')
        except Exception: pass
        self.destroy()

RECEIPT_EXTS = ('.pdf', '.jpg', '.jpeg', '.png')
NOTHING_TO_MATCH = "Nothing to match on. Pick from all open expenses, or start a new one."
NO_FIT = "No open expense fits this receipt's dates and amounts. Pick from all open expenses, or start a new one."
def inbox_receipts(folder):
    """Receipt files (PDF, JPG, PNG) sitting in the inbox folder, newest first."""
    out = []
    try:
        for p in Path(folder).iterdir():
            try:
                if p.is_file() and p.suffix.lower() in RECEIPT_EXTS: out.append((p.stat().st_mtime, str(p)))
            except OSError: pass
    except Exception: return []
    return [p for _, p in sorted(out, key=lambda t: (-t[0], t[1].lower()))]

def _module_present(name):
    import importlib.util
    try: return importlib.util.find_spec(name) is not None
    except Exception: return False
def _tesseract_present():
    if not _module_present('pytesseract'): return False
    return bool(shutil.which('tesseract')) or any(p.is_file() for p in (
        Path(os.environ.get('ProgramFiles', r'C:\Program Files'))/'Tesseract-OCR'/'tesseract.exe',
        Path(os.environ.get('LOCALAPPDATA', ''))/'Programs'/'Tesseract-OCR'/'tesseract.exe'))
# The optional add-ons the Match window (and OCR) can use: (name, what it adds, install command, page, installed?).
OPTIONAL_TOOLS = [
    ('pypdfium2', 'shows PDF pages as pictures and reads scanned PDFs', 'pip install pypdfium2',
     'https://pypi.org/project/pypdfium2/', lambda: _module_present('pypdfium2')),
    ('RapidOCR', 'reads the text on photo receipts', 'pip install rapidocr-onnxruntime==1.4.4',
     'https://pypi.org/project/rapidocr-onnxruntime/', lambda: _module_present('rapidocr_onnxruntime')),
    ('Pillow', 'shows photo receipts; OCR needs it too', 'pip install pillow',
     'https://pypi.org/project/pillow/', lambda: _module_present('PIL')),
    ('pypdf', 'reads the text inside PDFs', 'pip install pypdf',
     'https://pypi.org/project/pypdf/', lambda: _module_present('pypdf')),
    ('Tesseract', 'backup reader for photos when RapidOCR is missing (a Windows installer, then pip install pytesseract)',
     'pip install pytesseract', 'https://github.com/UB-Mannheim/tesseract/wiki', _tesseract_present),
]
def optional_tool_notice(tool, installed):
    """The words shown before an optional tool's web page opens: what it adds, whether it is here, how to add it,
    and that the link leaves the app for an outside site."""
    name, adds, cmd, url, _ = tool
    return (f'{name} {adds}.\n\n'
            + ('It is installed on this computer.\n\n' if installed else
               f'It is not installed. To add it, run this in a command prompt, then restart Concur Buddy:\n    {cmd}\n'
               '(OK also copies that line for you.)\n\n')
            + f'OK opens {url} in your web browser. That is an outside site: Concur Buddy does not run it or vouch '
              'for what it offers, so look it over before you download or install anything.')
def show_optional_tool(parent, tool):
    """Explain one optional tool, and only on OK copy its install line and open its page."""
    installed = bool(tool[4]())
    if not messagebox.askokcancel(f'{tool[0]} (opens an outside website)', optional_tool_notice(tool, installed), parent=parent): return False
    if not installed:
        try: parent.clipboard_clear(); parent.clipboard_append(tool[2])
        except Exception: pass
    webbrowser.open(tool[3]); return True
def optional_tools_button(parent):
    """'Optional tools ▾': each add-on with a ✓ when it is installed; picking one explains it first."""
    mb = ttk.Menubutton(parent, text='Optional tools ▾')
    menu = tk.Menu(mb, tearoff=0); mb['menu'] = menu
    def build():
        menu.delete(0, 'end')
        for tool in OPTIONAL_TOOLS:
            ok = tool[4]()
            menu.add_command(label=f"{'✓' if ok else '   '}  {tool[0]}: {tool[1]}{'' if ok else '  (not installed)'}",
                             command=lambda t=tool: show_optional_tool(parent, t))
        menu.add_separator()
        menu.add_command(label='These links open outside websites in your browser.', state='disabled')
    menu.configure(postcommand=build); build()
    return mb
class ReceiptMatchDialog(tk.Toplevel):
    """Match a receipt (specs/receipt-match.md): pick an inbox file, see it, read it, and attach it to the open
    expense whose date and amount fit, or start a new expense from it.

    Non-modal, so it can sit beside the main list. Nothing is written here: every attach opens the expense
    editor, and closing that without saving (No = discard) puts the file back in the inbox. The read runs on a
    worker thread, and each read carries a number so a slow read of an earlier file can never land on a later one."""
    def __init__(self, master):
        super().__init__(master); self.title('Match a receipt'); self.transient(master)
        self.files=[]; self.cur=None; self._text=''; self._read_gen=0; self._poll_job=None; self._busy=False
        self._page=0; self._pages=1; self._preview_img=None; self._preview_msg=''; self._photo=None
        self._flip=0; self._preview_job=None
        self.all_users=tk.IntVar(value=0); self.show_all=tk.IntVar(value=0); self.doc_kind=tk.StringVar(value='Receipt')
        self.pick_amount=tk.StringVar(value=''); self.pick_date=tk.StringVar(value=''); self.status_var=tk.StringVar()
        # Buttons first, pinned to the bottom, so they are never the part that gets cut off.
        bar=FlowBar(self,padding=6); bar.pack(side='bottom',fill='x')
        self.attach_btn=bar.button('Attach to selected expense', self.attach_to_selected)
        Tooltip(self.attach_btn, 'Opens the expense picked in the list with this file attached. Check it and press Save. '
                                 'Closing it without saving puts the file back in your inbox.')
        self.new_btn=bar.button('New expense from this receipt', self.new_from_receipt)
        Tooltip(self.new_btn, 'Starts a new expense with this file attached. A date or amount you clicked above '
                              'is filled in for you; nothing else is.')
        bar.separator()
        for val in ('Receipt', 'Invoice'): bar.attach(ttk.Radiobutton(bar, text=val, value=val, variable=self.doc_kind))
        bar.separator()
        Tooltip(bar.button('Skip', self.skip), 'Leave this file in the inbox and go to the next one.')
        bar.separator()
        cb=ttk.Checkbutton(bar, text='All users', variable=self.all_users, command=self.fill_matches); bar.attach(cb)
        Tooltip(cb, "Also look through other users' open expenses.")
        cb=ttk.Checkbutton(bar, text='Show all open expenses', variable=self.show_all, command=self.fill_matches); bar.attach(cb)
        Tooltip(cb, "List every open expense under the suggestions, so you can match a receipt the app couldn't read.")
        bar.separator()
        tools=optional_tools_button(bar); bar.attach(tools)
        Tooltip(tools, 'Add-ons that let this window show and read more kinds of receipts. A ✓ means it is installed.')
        bar.button('Close', self.destroy)
        self._why={}; self._rows={}; self._hit_font=tkfont.nametofont('TkDefaultFont').copy(); self._hit_font.configure(weight='bold')
        st=ttk.Style(self); st.configure('Hit.Toolbutton', foreground='#0a6b2b', font=self._hit_font)
        # Three columns with draggable dividers (inbox | preview | read + matches): every box can be widened.
        body=ttk.PanedWindow(self, orient='horizontal'); body.pack(side='top', fill='both', expand=True, padx=6, pady=(6,0))
        # Inbox list (horizontal scroll too: receipt file names are long)
        lf=ttk.Frame(body); lf.rowconfigure(1, weight=1); lf.columnconfigure(0, weight=1); body.add(lf, weight=2)
        ttk.Label(lf, text='Inbox').grid(row=0, column=0, sticky='w')
        self.inbox_list=tk.Listbox(lf, width=28, height=8, exportselection=False, activestyle='dotbox')
        self.inbox_list.grid(row=1, column=0, sticky='nsew')
        sb=ttk.Scrollbar(lf, orient='vertical', command=self.inbox_list.yview); sb.grid(row=1, column=1, sticky='ns')
        hsb=ttk.Scrollbar(lf, orient='horizontal', command=self.inbox_list.xview); hsb.grid(row=2, column=0, sticky='ew')
        self.inbox_list.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.inbox_list.bind('<<ListboxSelect>>', self._on_list_select)
        # Preview
        pf=ttk.Frame(body, padding=(6,0,0,0)); pf.rowconfigure(1, weight=1); pf.columnconfigure(0, weight=1); body.add(pf, weight=3)
        ttk.Label(pf, text='Preview').grid(row=0, column=0, sticky='w')
        self.canvas=tk.Canvas(pf, width=240, height=200, background='#f4f4f4', highlightthickness=0)
        self.canvas.grid(row=1, column=0, sticky='nsew')
        csb=ttk.Scrollbar(pf, orient='vertical', command=self.canvas.yview); csb.grid(row=1, column=1, sticky='ns')
        self.canvas.configure(yscrollcommand=csb.set)
        self.canvas.bind('<Configure>', self._draw_preview)
        self.canvas.bind('<MouseWheel>', lambda e: self.canvas.yview_scroll(-1 if e.delta > 0 else 1, 'units'))
        pbar=FlowBar(pf, padding=(0,4)); pbar.grid(row=2, column=0, columnspan=2, sticky='ew')
        self.prev_btn=pbar.button('‹', lambda: self.show_page(-1)); Tooltip(self.prev_btn, 'Previous page')
        self.next_btn=pbar.button('›', lambda: self.show_page(1)); Tooltip(self.next_btn, 'Next page')
        self.page_var=tk.StringVar(); pbar.attach(ttk.Label(pbar, textvariable=self.page_var))
        Tooltip(pbar.button('Open in default viewer', self.open_viewer), 'Open this file in the program Windows uses for it.')
        # Read + match
        rf=ttk.Frame(body, padding=(6,0,0,0)); rf.columnconfigure(0, weight=1); rf.rowconfigure(2, weight=1); body.add(rf, weight=5)
        self.status_lbl=ttk.Label(rf, textvariable=self.status_var, foreground='#1668b8', wraplength=360, justify='left')
        self.status_lbl.grid(row=0, column=0, sticky='ew', pady=(0,4))
        rf.bind('<Configure>', lambda e: self.status_lbl.configure(wraplength=max(120, e.width-8)), add='+')
        # What was found: one labeled row each, largest amount first (usually the total); a ✓ marks the values the
        # picked expense matched, and clicking one fills it into a new expense.
        found=ttk.LabelFrame(rf, text='Found on the receipt', padding=(6,2,6,4)); found.grid(row=1, column=0, sticky='ew', pady=(0,4))
        found.columnconfigure(1, weight=1)
        ttk.Label(found, text='Amounts', width=9, foreground='#444').grid(row=0, column=0, sticky='nw', pady=3)
        self.amount_bar=FlowBar(found, padding=(0,0)); self.amount_bar.grid(row=0, column=1, sticky='ew')
        ttk.Label(found, text='Dates', width=9, foreground='#444').grid(row=1, column=0, sticky='nw', pady=3)
        self.date_bar=FlowBar(found, padding=(0,0)); self.date_bar.grid(row=1, column=1, sticky='ew')
        hint=ttk.Label(found, text='Green = what the picked expense matches. Click an amount or date to fill it into a new expense.',
                       foreground='#666', wraplength=420, justify='left'); hint.grid(row=2, column=0, columnspan=2, sticky='w', pady=(2,0))
        found.bind('<Configure>', lambda e: hint.configure(wraplength=max(120, e.width-16)), add='+')
        # The read text and the match list share one draggable divider, so either can be made taller.
        vp=ttk.PanedWindow(rf, orient='vertical'); vp.grid(row=2, column=0, sticky='nsew')
        xf=ttk.Frame(vp); xf.columnconfigure(0, weight=1); xf.rowconfigure(1, weight=1); vp.add(xf, weight=2)
        ttk.Label(xf, text='Text read from the receipt').grid(row=0, column=0, sticky='w')
        box, self.text_box=scrolled_text(xf, 6); box.grid(row=1, column=0, sticky='nsew', pady=(0,4))
        self.text_box.configure(state='disabled')
        mf=ttk.Frame(vp); mf.columnconfigure(0, weight=1); mf.rowconfigure(1, weight=1); vp.add(mf, weight=3)
        ttk.Label(mf, text='Possible matches').grid(row=0, column=0, sticky='w')
        tf=ttk.Frame(mf); tf.grid(row=1, column=0, sticky='nsew'); tf.rowconfigure(0, weight=1); tf.columnconfigure(0, weight=1)
        cols=(('date','Date',84), ('vendor','Vendor',140), ('amount','Amount',64), ('amt_fit','Amount fit',84),
              ('date_fit','Date fit',96), ('vendor_fit','Name on receipt',100), ('report','Report',110))
        self.tree=ttk.Treeview(tf, columns=[c for c,_,_ in cols], show='headings', height=5, selectmode='browse')
        self.msort_titles={c: title for c, title, _ in cols}; self.msort_col=self.msort_dir=None
        self._rank_order=[]; self._sort_keys={}
        for c, title, w in cols:
            self.tree.heading(c, text=title, command=lambda c=c: self.sort_matches(c))
            self.tree.column(c, width=w, minwidth=40, stretch=True, anchor='e' if c=='amount' else 'w')
        self.tree.grid(row=0, column=0, sticky='nsew')
        tsb=ttk.Scrollbar(tf, orient='vertical', command=self.tree.yview); tsb.grid(row=0, column=1, sticky='ns')
        txb=ttk.Scrollbar(tf, orient='horizontal', command=self.tree.xview); txb.grid(row=1, column=0, sticky='ew')
        self.tree.configure(yscrollcommand=tsb.set, xscrollcommand=txb.set)
        self.tree.tag_configure('sep', foreground='#777')
        self.tree.bind('<Double-1>', lambda e: self.attach_to_selected())
        self.tree.bind('<<TreeviewSelect>>', lambda e: self._mark_found(), add='+')
        self.why_var=tk.StringVar()
        self.why_lbl=ttk.Label(mf, textvariable=self.why_var, foreground='#333', wraplength=420, justify='left')
        self.why_lbl.grid(row=2, column=0, sticky='ew', pady=(4,0))
        mf.bind('<Configure>', lambda e: self.why_lbl.configure(wraplength=max(120, e.width-8)), add='+')
        self._fill_found([], [])
        fit_to_screen(self, min_w=1000, min_h=620)
        self.load_inbox()
        if self.files: self.pick_index(0)
        else: self._idle_message()
    # ---- inbox
    def _user_id(self):
        try: return self.master.current_user_id()
        except Exception: return None
    def load_inbox(self):
        """Re-list the inbox, keeping the current file selected when it is still there."""
        self.files=inbox_receipts(get_local_setting('inbox_path') or '')
        self.inbox_list.delete(0, 'end')
        for p in self.files: self.inbox_list.insert('end', Path(p).name)
        if self.cur in self.files:
            i=self.files.index(self.cur); self.inbox_list.selection_set(i); self.inbox_list.see(i)
    def refresh(self):
        """Called by the expense editor after a save: refresh the main list, then this window's inbox."""
        try: self.master.refresh()
        except Exception: pass
        try: self.load_inbox()
        except Exception: pass
    def _idle_message(self):
        self.cur=None; self._flip+=1; self._set_busy(True); self._set_text('')   # _flip: a pending preview lands nowhere
        self._preview_img=None; self._preview_msg=''; self._draw_preview()
        self.tree.delete(*self.tree.get_children()); self.why_var.set(''); self._fill_found([], [])
        self.status_var.set('Your inbox has no receipts in it (PDF, JPG or PNG).' if not self.files else 'Pick a file in the inbox list.')
    def pick_index(self, i):
        if not 0 <= i < len(self.files): return
        self.inbox_list.selection_clear(0, 'end'); self.inbox_list.selection_set(i); self.inbox_list.see(i)
        self._start(self.files[i])
    def _on_list_select(self, e=None):
        sel=self.inbox_list.curselection()
        if sel and sel[0] < len(self.files) and self.files[sel[0]] != self.cur: self._start(self.files[sel[0]])
    def skip(self):
        if not self.files: return
        i=self.files.index(self.cur)+1 if self.cur in self.files else 0
        if i < len(self.files): self.pick_index(i)
        else: self.status_var.set('That was the last file in the inbox.')
    # ---- reading (off the UI thread)
    def _start(self, path):
        self.cur=path; self._read_gen+=1; gen=self._read_gen
        if self._poll_job is not None:
            try: self.after_cancel(self._poll_job)
            except Exception: pass
            self._poll_job=None
        self._text=''; self.pick_amount.set(''); self.pick_date.set('')
        self._set_text(''); self.tree.delete(*self.tree.get_children()); self.why_var.set(''); self._fill_found([], [])
        self.status_var.set('Reading the receipt…'); self._set_busy(True)
        self._load_preview(path)
        box={}
        def work():
            try: box['text']=receipt_text(path)
            except Exception as e: box['text']=f'Text extraction failed: {e}'
        threading.Thread(target=work, daemon=True).start()
        self._poll_job=self.after(100, self._poll, gen, box)
    def _poll(self, gen, box):
        self._poll_job=None
        try:
            if not self.winfo_exists(): return
        except Exception: return
        if gen != self._read_gen: return            # a later file was picked: this result is stale, drop it
        if 'text' not in box: self._poll_job=self.after(100, self._poll, gen, box); return
        self._apply(box['text'])
    def _apply(self, text):
        self._text=text or ''
        self._set_text(self._text)
        self._fill_found(text_dates(self._text), money_values(self._text))
        self._set_busy(False)
        self.fill_matches()
    def _set_busy(self, busy):
        self._busy=busy
        for b in (self.attach_btn, self.new_btn):
            try: b.state(['disabled'] if busy else ['!disabled'])
            except Exception: pass
    def _set_text(self, text):
        t=self.text_box; t.configure(state='normal'); t.delete('1.0', 'end'); t.insert('1.0', text); t.configure(state='disabled')
    def _fill_found(self, dates, amounts):
        """The dates and amounts found, as toggles: at most one of each picked (clicking it again un-picks).
        Amounts largest first, because the largest is usually the total; dates spelled out ('Tue Nov 3, 2026')
        so month and day can't be swapped by eye."""
        for bar, values, var, shown, tip in (
                (self.date_bar, list(dates), self.pick_date, nice_receipt_date, None),
                (self.amount_bar, [f'{a:.2f}' for a in sorted(amounts, reverse=True)], self.pick_amount,
                 lambda v: f'${float(v):,.2f}', 'The largest amount, usually the total.')):
            for w in bar.items: w.destroy()
            bar.items=[]
            if not values: bar.attach(ttk.Label(bar, text='none found', foreground='#777'))
            for i, v in enumerate(values):
                w=ttk.Checkbutton(bar, text=shown(v), variable=var, onvalue=v, offvalue='', style='Toolbutton')
                w._cb_value=v; bar.attach(w)
                if i == 0 and tip and len(values) > 1: Tooltip(w, tip)
    def _mark_found(self):
        """Turn the found values the picked expense matches green and bold, and spell out why it was suggested."""
        sel=[i for i in self.tree.selection() if i.startswith('E')]
        e=self._rows.get(sel[0]) if sel else None
        amounts=[float(w._cb_value) for w in self.amount_bar.items if hasattr(w, '_cb_value')]
        exact, near = receipt_amount_fit(e['amount'], amounts) if e else (None, None)
        used = exact if exact is not None else near   # the amount the ranking used, never just the nearest number
        dates=[w._cb_value for w in self.date_bar.items if hasattr(w, '_cb_value')]
        gaps={d: date_gap(d, e['transaction_date']) for d in dates} if e else {}
        best=min(gaps.values(), default=999)
        for w in self.amount_bar.items + self.date_bar.items:
            if not hasattr(w, '_cb_value'): continue
            v=w._cb_value
            if w in self.amount_bar.items: hit = used is not None and abs(float(v)-used) < 0.005
            else: hit = e is not None and gaps.get(v) == best and best <= RECEIPT_DATE_WINDOW
            w.configure(style='Hit.Toolbutton' if hit else 'Toolbutton')
        self.why_var.set(f'Why suggested: {self._why[sel[0]]}' if sel and self._why.get(sel[0]) else '')
    def fill_matches(self):
        """Rank the open expenses against what was read; optionally list every other open expense below."""
        self.tree.delete(*self.tree.get_children()); self._why={}; self._rows={}; self.why_var.set('')
        if self.tree.exists('sep'): self.tree.delete('sep')   # hidden (detached) while sorted, so not a child above
        self._rank_order=[]; self._sort_keys={}
        if self.cur is None or self._busy: self._mark_found(); return
        everyone=bool(self.all_users.get())
        pool=receipt_match_pool(self._user_id(), everyone)
        sugg=rank_receipt_matches(self._text, pool)
        amounts=money_values(self._text); dates=text_dates(self._text)
        def row(e):
            vendor=q(e['vendor']) + (f" ({q(e['user_name'])})" if everyone and q(e['user_name']) else '')
            am, dm, vm = receipt_match_marks(self._text, amounts, dates, e)
            return (q(e['transaction_date']), vendor, f"{float(e['amount'] or 0):,.2f}", am, dm, vm, q(e['report_name']))
        def add(e):
            iid=f"E{e['id']}"; vals=row(e); self.tree.insert('', 'end', iid=iid, values=vals)
            self._rows[iid]=e; self._rank_order.append(iid)
            self._sort_keys[iid]=match_sort_keys(e, vals, amounts, dates)
            return iid
        shown=set()
        for e, tier, why in sugg:
            self._why[add(e)]=why; shown.add(e['id'])
        if self.show_all.get():
            rest=[e for e in pool if e['id'] not in shown]
            if rest:
                self.tree.insert('', 'end', iid='sep', values=('', '— every other open expense —', '', '', '', '', ''), tags=('sep',))
                self._rank_order.append('sep')
            for e in rest: add(e)
        self._order_matches()
        if sugg and sugg[0][1] == 1: self.tree.selection_set(f"E{sugg[0][0]['id']}")
        self._mark_found()
        if not money_values(self._text) and not text_dates(self._text): self.status_var.set(NOTHING_TO_MATCH)
        elif not sugg: self.status_var.set(NO_FIT)
        else:
            n=len(sugg); self.status_var.set(f"{n} possible match{'es' if n != 1 else ''}. Pick one and press Attach, or double-click it.")
    # Same clicks as the main list: first click sorts the most useful way (newest / biggest first, A→Z, best
    # fit first), the second reverses it, the third goes back to the ranked order with its divider.
    MSORT_FIRST_DESC=('date','amount')
    def sort_matches(self, col):
        first='desc' if col in self.MSORT_FIRST_DESC else 'asc'
        if col!=self.msort_col: self.msort_col,self.msort_dir=col,first
        elif self.msort_dir==first: self.msort_dir={'asc':'desc','desc':'asc'}[first]
        else: self.msort_col=self.msort_dir=None
        for c,t in self.msort_titles.items():
            arrow=(' ▼' if self.msort_dir=='desc' else ' ▲') if c==self.msort_col else ''
            self.tree.heading(c, text=t+arrow)
        self._order_matches()
    def _order_matches(self):
        """Put the rows in the chosen column order (blank values last either way), or back in ranked order.
        A sorted list mixes suggestions and the rest, so the divider is hidden while sorted."""
        ranked=[i for i in self._rank_order if self.tree.exists(i)]
        col=self.msort_col
        if col is None: order=ranked
        else:
            rows=[i for i in ranked if i!='sep']
            rows.sort(key=lambda i: self._sort_keys[i][col][1], reverse=self.msort_dir=='desc')
            rows.sort(key=lambda i: self._sort_keys[i][col][0])
            order=rows
            if self.tree.exists('sep'): self.tree.detach('sep')
        for n, i in enumerate(order): self.tree.move(i, '', n)
        sel=self.tree.selection()
        if sel: self.tree.see(sel[0])
    # ---- preview
    def _load_preview(self, path):
        self._page=0; self._pages=1
        self._render_page(count=True)
    def show_page(self, step):
        if self.cur and 0 <= self._page+step < self._pages: self._page+=step; self._render_page()
    def _render_page(self, count=False):
        """Build the preview picture on a worker thread (opening or drawing a PDF page can take a while) and
        apply it on the Tk thread, only if it is still for the file and page on screen."""
        p=self.cur; page=self._page; self._flip+=1; key=(self._read_gen, self._flip)
        if self._preview_job is not None:
            try: self.after_cancel(self._preview_job)
            except Exception: pass
            self._preview_job=None
        self._preview_img=None; self._preview_msg='Loading the preview…'; self._update_page_controls(); self._draw_preview()
        box={}
        def work():
            img=None; msg=''; pages=None
            try:
                if p.lower().endswith('.pdf'):
                    if count: pages=max(1, pdf_page_count(p))
                    img=pdf_preview_image(p, page)
                    if img is None: msg=('No picture of this PDF can be shown here. The text read from it is on the right, and '
                                         '"Open in default viewer" shows the page. To see PDF pages here, add pypdfium2 '
                                         '(Optional tools ▾, at the bottom of this window).')
                    elif not img.info.get('cb_rendered'): msg=pdf_preview_note(p, page)   # above the picture when the page is several tiles
                else:
                    from PIL import Image, ImageOps
                    img=ImageOps.exif_transpose(Image.open(p)); img.load()
            except ImportError: msg='Photo previews need Pillow:  pip install pillow'
            except Exception: img=None; msg="This file can't be previewed here. Try \"Open in default viewer\"."
            box['result']=(img, msg, pages)
        threading.Thread(target=work, daemon=True).start()
        self._preview_job=self.after(50, self._poll_preview, key, box)
    def _poll_preview(self, key, box):
        self._preview_job=None
        try:
            if not self.winfo_exists(): return
        except Exception: return
        if key != (self._read_gen, self._flip): return     # another file or page was picked since: drop it
        if 'result' not in box: self._preview_job=self.after(50, self._poll_preview, key, box); return
        img, msg, pages = box['result']
        if pages is not None: self._pages=pages
        self._preview_img=img; self._preview_msg=msg
        self._update_page_controls(); self._draw_preview()
    def _update_page_controls(self):
        self.page_var.set(f'Page {self._page+1} of {self._pages}' if self._pages > 1 else '')
        for b, ok in ((self.prev_btn, self._page > 0), (self.next_btn, self._page < self._pages-1)):
            try: b.state(['!disabled'] if ok else ['disabled'])
            except Exception: pass
    def _draw_preview(self, e=None):
        """The picture fitted to the canvas width. With a picture, _preview_msg is an optional note drawn above it;
        without one, it is the message shown instead."""
        c=self.canvas; c.delete('all'); w=max(c.winfo_width(), 60); h=max(c.winfo_height(), 60)
        img=self._preview_img
        if img is not None:
            try:
                from PIL import ImageTk
                top=2
                if self._preview_msg:
                    note=c.create_text(8, 6, anchor='nw', text=self._preview_msg, width=w-16, fill='#7a4b00')
                    top=(c.bbox(note) or (0, 0, 0, 20))[3] + 6
                size=(max(1, w-4), max(1, int(img.height*(w-4)/max(1, img.width))))
                self._photo=ImageTk.PhotoImage(img.convert('RGB').resize(size), master=c)
                c.create_image(2, top, anchor='nw', image=self._photo); c.configure(scrollregion=(0, 0, w, top+size[1]+4)); return
            except Exception:
                c.delete('all'); self._preview_img=None
                self._preview_msg="This file can't be previewed here. Try \"Open in default viewer\"."
        self._photo=None
        c.create_text(10, 10, anchor='nw', text=self._preview_msg, width=w-20, fill='#555'); c.configure(scrollregion=(0, 0, w, h))
    def open_viewer(self):
        if self.cur: open_path(self.cur)
    # ---- the two actions
    def _ready_file(self):
        if not self.cur or not os.path.exists(self.cur):
            messagebox.showinfo('Match a receipt', 'Pick a file in the inbox list first.', parent=self); return None
        return self.cur
    def attach_to_selected(self):
        if self._busy: return
        p=self._ready_file()
        if not p: return
        sel=[i for i in self.tree.selection() if i.startswith('E')]
        if not sel:
            messagebox.showinfo('Match a receipt', 'Pick an expense in the list first, or start a new one from this receipt.', parent=self); return
        dlg=ExpenseDialog(self, int(sel[0][1:]))
        dlg.attach(self.doc_kind.get(), path=p)
        if self._text: dlg.set_field('ocr_text', self._text)
        self._edit_then_next(dlg, p)
    def new_from_receipt(self):
        if self._busy: return
        p=self._ready_file()
        if not p: return
        picked_date, picked_amount = self.pick_date.get(), self.pick_amount.get()  # chosen here BEFORE the click
        dlg=ExpenseDialog(self, default_user_id=self._user_id())
        dlg.attach(self.doc_kind.get(), path=p)
        if picked_date: dlg.set_field('transaction_date', picked_date)
        if picked_amount: dlg.set_field('amount', picked_amount)
        if self._text: dlg.set_field('ocr_text', self._text)
        self._edit_then_next(dlg, p)
    def _edit_then_next(self, dlg, p):
        """Wait for the expense editor to close, then move on to the next inbox file. An attached file has left
        the inbox; a discarded one is back and the next file after it is picked."""
        old=self.files.index(p) if p in self.files else 0
        self.wait_window(dlg)
        try:
            if not self.winfo_exists(): return
        except Exception: return
        self.load_inbox()
        if not self.files: self._idle_message(); return
        i=min(self.files.index(p)+1 if p in self.files else old, len(self.files)-1)
        if self.files[i] == self.cur: self.inbox_list.selection_set(i); return
        self.pick_index(i)
    def destroy(self):
        self._read_gen+=1   # any read or preview still running lands nowhere
        for attr in ('_poll_job', '_preview_job'):
            job=getattr(self, attr, None)
            if job is not None:
                try: self.after_cancel(job)
                except Exception: pass
                setattr(self, attr, None)
        super().destroy()

class ImportRowDialog(tk.Toplevel):
    """Review ONE imported row: pick which staged expense it is, then choose a side for EVERY field that
    differs — one row per field, in a plain comparison table. Nothing is forced: the card-fed fields just
    default to the export (Concur greys them out, so its copy is the one that matches the card statement)."""
    WRAP = 140  # value-column width; every cell wraps inside it so the table can't overflow sideways
    # Column minimum widths: chip, Field, two value columns, Keep. With the frame and cell padding they add up to
    # just under the 600px a 620px-wide dialog has inside, so the Keep cell is never pushed off the right edge.
    COLS = (62, 116, WRAP, WRAP, 104)
    def __init__(self, master, plan, on_done=None):
        super().__init__(master); self.title('Review imported expense'); self.transient(master); self.grab_set()
        self.plan=plan; self.on_done=on_done; self.row=plan['row']; self.choice_vars={}
        self.bold=tkfont.nametofont('TkDefaultFont').copy(); self.bold.configure(weight='bold')
        r=self.row
        bits=[q(r.get('transaction_date')), q(r.get('vendor')), money_part(r.get('amount'))]
        if r.get('expense_type_code'): bits.append(q(r.get('expense_type_code')))
        head=ttk.Frame(self,padding=(10,8,10,2)); head.pack(fill='x')
        ttk.Label(head,text='This expense, as Concur has it',foreground='#555').pack(anchor='w')
        ttk.Label(head,text='   '.join(bits),font=self.bold,wraplength=560).pack(anchor='w')
        pick=ttk.Frame(self,padding=(10,6,10,0)); pick.pack(fill='x')
        ttk.Label(pick,text='Update which expense?',font=self.bold).pack(anchor='w')
        others=plan.get('others',[])
        if others:
            ttk.Label(pick,text=('Same-amount matches come first. After them is every expense of yours that no Concur '
                                 'export has matched yet; updating one takes Concur\'s amount.'),
                      foreground='#555',wraplength=560,justify='left').pack(anchor='w')
        lbox=ttk.Frame(pick); lbox.pack(fill='x',pady=(2,0))
        sb=ttk.Scrollbar(lbox,orient='vertical')
        self.lb=tk.Listbox(lbox,height=8 if others else 4,exportselection=False,yscrollcommand=sb.set)
        sb.config(command=self.lb.yview); sb.pack(side='right',fill='y'); self.lb.pack(side='left',fill='x',expand=True)
        self.lb.insert('end','None of these — add it as a new expense')
        for n,(e,gap,sim) in enumerate(plan_pool(plan)):
            apart=f"{gap} day{'' if gap==1 else 's'} apart" if gap<999 else 'no date'
            tail=(f"   ({apart}, {int(sim*100)}% name match)" if n<len(plan['candidates'])
                  else f"   (different amount, {apart})")
            self.lb.insert('end', f"#{e['id']}   {q(e['transaction_date'])}   {q(e['vendor'])}   {money_part(e['amount'])}{tail}")
        at=0 if plan['action']!='merge' else 1+plan['cand_index']
        self.lb.selection_set(at); self.lb.see(at)
        self.lb.bind('<<ListboxSelect>>', lambda e: self.refresh_fields())
        # The bar is packed BEFORE the table and the table scrolls: with many fields the lines (two stacked
        # picks on each DECIDE line) are taller than a laptop screen, and a packed table pushed Done off it.
        self.bar=bar=FlowBar(self,padding=8); bar.pack(side='bottom',fill='x')
        Tooltip(bar.button('Done',self.ok),'Keep these choices and go back to the list. Nothing is written until you press Apply there.')
        Tooltip(bar.button('Ignore this row',self.skip),'Leave this row out of the import. Nothing is created or changed.')
        Tooltip(bar.button('Cancel',self.destroy),'Close without changing anything you chose for this row.')
        self.fields_scroll=VScrollFrame(self,padding=(10,8)); self.fields_scroll.pack(fill='both',expand=True)
        self.fields=self.fields_scroll.inner
        self.bind('<Escape>', lambda e: self.destroy())
        self.build_fields(); self.fields_scroll.fit_content(); fit_to_screen(self, min_w=620, min_h=420)
    def refresh_fields(self):
        """Rebuild the table for the picked expense and let the scroll area re-measure it."""
        self.build_fields(); self.update_idletasks(); self.fields_scroll._sync()
    def _selected_candidate(self):
        sel=self.lb.curselection(); i=(sel[0] if sel else 0)-1
        return i if 0<=i<len(plan_pool(self.plan)) else None
    def build_fields(self):
        for w in self.fields.winfo_children(): w.destroy()
        self.choice_vars={}; self.row_keep={}; self.bulk_bar=None
        i=self._selected_candidate()
        if i is None:
            ttk.Label(self.fields,text='It will be added as a new expense, exactly as Concur has it.').grid(row=0,column=0,sticky='w')
            return
        rows=plan_rows(self.row, plan_pool(self.plan)[i][0])
        if not rows:
            ttk.Label(self.fields,text='Both copies already agree, so updating changes no fields. It just links the two.').grid(row=0,column=0,sticky='w')
            return
        decide=[r for r in rows if r[4]=='both']
        nd=len(decide)
        banner=tk.Label(self.fields,padx=8,pady=4,anchor='w',justify='left',wraplength=560,
                        text=(f"  Each line is one field, with its own choice. Pick a side on the DECIDE "
                              f"line{'' if nd==1 else 's'}; the other lines are already settled."
                              if decide else '  Nothing to decide. The changes below happen when you press Apply.'),
                        background='#fff3cd' if decide else '#e6f4ea', foreground='#4a3a00' if decide else '#14532d')
        banner.grid(row=0,column=0,columnspan=5,sticky='ew',pady=(0,6))
        for c,w in enumerate(self.COLS): self.fields.columnconfigure(c,minsize=w)
        for c,t in enumerate(('','Field','In Concur Buddy','In Concur','Keep')):
            ttk.Label(self.fields,text=t,font=self.bold).grid(row=1,column=c,sticky='w',padx=(0,10),pady=(0,2))
        ttk.Separator(self.fields,orient='horizontal').grid(row=2,column=0,columnspan=5,sticky='ew',pady=(0,4))
        # One chip per line says what KIND of line it is, so "what do I actually have to do here" is a glance,
        # not a read. Every line ends in its own Keep cell, ruled off from the next, so each field reads as its
        # own choice (asked for 2026-11-30): DECIDE lines get their own pick, the other two say why they're settled.
        chips={'both':('DECIDE','#fff3cd','#4a3a00'),'card':('LOCKED','#f1f3f4','#5f6368'),'blank':('FILL','#e8f0fe','#1a3d7c')}
        settled={'card':"Concur's (from the card charge, can't change)",'blank':"Concur's (yours is empty)"}
        self.row_keep={}
        n=3
        for f,old_v,new_v,default,why in rows:
            label,bg,fg=chips[why]
            tk.Label(self.fields,text=label,background=bg,foreground=fg,font=self.bold,
                     padx=5,relief='solid',borderwidth=1).grid(row=n,column=0,sticky='nw',pady=4)
            ttk.Label(self.fields,text=FIELD_LABELS.get(f,f),wraplength=112,
                      font=self.bold if why=='both' else None).grid(row=n,column=1,sticky='nw',padx=(6,10),pady=4)
            ttk.Label(self.fields,text=old_v or '—',wraplength=self.WRAP,foreground='#444').grid(row=n,column=2,sticky='nw',padx=(0,10),pady=4)
            ttk.Label(self.fields,text=new_v or '—',wraplength=self.WRAP,foreground='#444').grid(row=n,column=3,sticky='nw',padx=(0,10),pady=4)
            if why!='both':
                cell=ttk.Label(self.fields,text=settled[why],wraplength=100,foreground='#777')
                cell.grid(row=n,column=4,sticky='nw',pady=4)
            else:
                v=tk.StringVar(value=self.plan['choices'].get(f,default)); self.choice_vars[f]=v
                cell=ttk.Frame(self.fields); cell.grid(row=n,column=4,sticky='nw',pady=3)
                ttk.Radiobutton(cell,text='Mine',variable=v,value='buddy').pack(anchor='w')
                ttk.Radiobutton(cell,text="Concur's",variable=v,value='concur').pack(anchor='w')
            self.row_keep[f]=cell
            ttk.Separator(self.fields,orient='horizontal').grid(row=n+1,column=0,columnspan=5,sticky='ew')
            n+=2
        # The bulk buttons are a shortcut for the DECIDE lines only, so they show only when there are two or
        # more of those, and say so. A FlowBar, so they wrap instead of clipping in a narrow window.
        self.bulk_bar=None
        if nd>=2:
            self.bulk_bar=FlowBar(self.fields,padding=(0,6,0,0)); self.bulk_bar.grid(row=n,column=0,columnspan=5,sticky='ew')
            self.bulk_bar.attach(ttk.Label(self.bulk_bar,text=f'Shortcut for the {nd} DECIDE lines only:'))
            Tooltip(self.bulk_bar.button("All Concur's",lambda:self.set_all('concur')),
                    "Set every DECIDE line to Concur's value. LOCKED and FILL lines are not affected.")
            Tooltip(self.bulk_bar.button('All mine',lambda:self.set_all('buddy')),
                    'Set every DECIDE line to your Concur Buddy value. LOCKED and FILL lines are not affected.')
        note=('LOCKED: Concur greys these out because they come from the card feed (the charge as the card '
              'company reported it), so Concur\'s copy is used.    FILL: empty in Concur Buddy, so Concur\'s value '
              'fills it in.    DECIDE: both copies have a value and they differ. You pick, on that line.')
        ttk.Label(self.fields,text=note,wraplength=560,foreground='#555').grid(row=n+1,column=0,columnspan=5,sticky='w',pady=(6,0))
    def set_all(self, side):
        """The bulk shortcut: every DECIDE line (the only ones with a choice) to one side."""
        for v in self.choice_vars.values(): v.set(side)
    def ok(self):
        i=self._selected_candidate()
        if i is None: self.plan['action']='new'; self.plan['cand_index']=None
        else:
            self.plan['action']='merge'; self.plan['cand_index']=i
            self.plan['choices']={f:v.get() for f,v in self.choice_vars.items()}
        self.plan['reviewed']=True  # ticks the ✓ back on the list so you can see what you've already been through
        self._close()
    def skip(self): self.plan['action']='skip'; self._close()
    def _close(self):
        if self.on_done: self.on_done()
        self.destroy()

class ConcurImportDialog(tk.Toplevel):
    """Import a report exported OUT of Concur and reconcile it with what is already staged here.

    Nothing is written until Apply. Every row's proposed action is on screen first: merge into a staged
    expense (amount-matched), add as new, or skip. Attachments are never touched by a merge — the export
    has no files — so a staged receipt survives being reconciled with Concur."""
    def __init__(self, master, path, user_id, on_done=None):
        super().__init__(master); self.title('Import Concur export'); self.transient(master); self.grab_set()
        self.user_id=user_id; self.on_done=on_done; self.path=path
        rows, report_name, unknown = parse_concur_export(path)
        if not rows: raise ValueError('no expense rows found in that file')
        self.unknown=unknown
        staged=S.rows('SELECT * FROM expenses WHERE user_id=? ORDER BY transaction_date DESC',(user_id,))
        proposals=propose_matches(rows, staged)
        self.plans=[{'row':r,'candidates':cands,'cand_index':pick if pick is not None else (0 if cands else None),
                     'action':'new' if pick is None else 'merge','choices':{},'reviewed':False}
                    for r,(cands,pick) in zip(rows, proposals)]
        # Beyond the same-amount candidates, every expense no export has matched yet can be picked by hand
        # (listed after them, closest date first). Without this, a charge staged at the wrong amount, or before
        # a tip, could never be linked, and "Update existing" did nothing exactly when it was needed.
        self.unmatched=[e for e in staged if not q(e['export_matched_at']).strip()]
        self._rebuild_others()
        top=ttk.Frame(self,padding=(8,6)); top.pack(fill='x')
        ttk.Label(top,text=f"{len(rows)} expense{'' if len(rows)==1 else 's'} in {Path(path).name}, checked against the "
                           f"{len(staged)} this user already has in Concur Buddy").pack(anchor='w')
        # The report row. Two controls, because there are two different jobs: NAME the report (Concur's own
        # name is the canonical one, so it is prefilled from the export) and, optionally, say that this import
        # belongs to a report already staged here under a name he typed himself before Concur had one.
        rep=FlowBar(self,padding=(8,2)); rep.pack(fill='x')
        namebox=ttk.LabelFrame(rep,text=' Report name (from Concur) ',padding=(6,2))
        self.report_name=tk.StringVar(value=report_name)
        ttk.Entry(namebox,textvariable=self.report_name,width=30).pack(side='left')
        ttk.Label(namebox,text=' leave blank for no report',foreground='#555').pack(side='left')
        rep.attach(namebox)
        mergebox=ttk.LabelFrame(rep,text=' Or add them to a report you already have ',padding=(6,2))
        self.existing=S.rows("SELECT id,name,status FROM reports WHERE user_id=? ORDER BY (status='Filed'), name",(user_id,))
        self.merge_labels={report_choice_label(r):r['id'] for r in self.existing}
        # When every matched expense that already sits in a report sits in the SAME one, this export is that
        # report coming back from Concur: preselect it, so the import joins it instead of making a second,
        # empty one (2026-10-12). The note under the controls says what Apply will do before anything is written.
        homes={plan_target(p)['report_id'] for p in self.plans if p['action']=='merge'}-{None}
        home=next((n for n,i in self.merge_labels.items() if i in homes), None) if len(homes)==1 else None
        self.merge_choice=tk.StringVar(value=home or NEW_REPORT)
        cb=ttk.Combobox(mergebox,textvariable=self.merge_choice,width=26,state='readonly',
                        values=[NEW_REPORT]+list(self.merge_labels))
        cb.pack(side='left'); cb.bind('<<ComboboxSelected>>', lambda e: self._merge_note())
        Tooltip(cb,"Already started this trip as a report in Concur Buddy under your own name? Pick it. Its "
                   "expenses stay where they are, and the import joins it instead of making a second report for the same trip.")
        self.rename_var=tk.IntVar(value=1)
        ttk.Checkbutton(mergebox,text="Rename it to Concur's name",variable=self.rename_var,
                        command=self._merge_note).pack(side='left',padx=(6,0))
        rep.attach(mergebox)
        # Retyping the name changes what the merge is about to do, so the note follows every keystroke.
        self.report_name.trace_add('write', lambda *a: self._merge_note())
        self.merge_note=tk.StringVar()
        ttk.Label(self,textvariable=self.merge_note,padding=(8,0),foreground='#1a3d7c',wraplength=880,justify='left').pack(anchor='w')
        self._merge_note()
        # Saved templates fill blanks on known vendors automatically, so the screen says so up front rather
        # than leaving him to discover a purpose he never typed after Apply.
        self.tpl_note=tk.StringVar()
        ttk.Label(self,textvariable=self.tpl_note,padding=(8,0),foreground='#1e6b34',wraplength=880,justify='left').pack(anchor='w')
        # Every button says what it acts on, and each carries a hover hint — the three middle ones only
        # retag the rows you have selected, which is not guessable from a bare verb.
        # Buttons live in LABELLED boxes, not behind hover text: which rows a button acts on has to be
        # readable at a glance, and a tooltip you have to discover isn't that. Tooltips stay as detail.
        bar=FlowBar(self,padding=(8,4)); bar.pack(fill='x')
        rowbox=ttk.LabelFrame(bar,text=' Selected row(s) ',padding=(6,2))
        for txt,cmd,tip in [('Review…',self.review,'Open the selected row to choose which of your expenses it updates, and to settle any field where the two copies differ. Double-clicking a row does the same.'),
                            ('Update existing',lambda:self.set_action('merge'),'Use this when you already have this expense in Concur Buddy. Concur\'s details go into your copy, so you don\'t end up with two. Your receipt, notes and status stay. When none of your expenses has the same amount, it opens a list of every expense no Concur export has matched yet, so you can pick the right one.'),
                            ('Add as new',lambda:self.set_action('new'),'You don\'t have this one in Concur Buddy yet: make a new expense from it. Use this when the suggested match is wrong.'),
                            ('Ignore',lambda:self.set_action('skip'),'Leave the selected row(s) out entirely — nothing created, nothing changed.')]:
            b=ttk.Button(rowbox,text=txt,command=cmd); b.pack(side='left',padx=2); Tooltip(b,tip)
        bar.attach(rowbox)
        allbox=ttk.LabelFrame(bar,text=' Whole import ',padding=(6,2))
        for txt,cmd,tip in [('Apply',self.apply,'Do what the "What will happen" column says, for every row. Nothing is saved until you press this.'),
                            ('Cancel',self.destroy,'Close and import nothing.')]:
            b=ttk.Button(allbox,text=txt,command=cmd); b.pack(side='left',padx=2); Tooltip(b,tip)
        bar.attach(allbox)
        self.tree=ttk.Treeview(self,columns=('ok','date','vendor','amount','type','action','detail'),show='headings',selectmode='extended')
        for c,w,t in [('ok',34,'✓'),('date',90,'Date'),('vendor',175,'Vendor (from Concur)'),('amount',80,'Amount'),
                      ('type',185,'Expense type'),('action',180,'What will happen'),('detail',330,'Notes')]:
            self.tree.heading(c,text=t); self.tree.column(c,width=w,anchor='center' if c=='ok' else 'w')
        # Colour carries the one thing that matters at a glance: does this row still want something from you?
        self.tree.tag_configure('needs', background='#fff3cd')   # amber - a field is still undecided
        self.tree.tag_configure('ready', background='#e6f4ea')   # green - will merge, nothing left to settle
        self.tree.tag_configure('new',   background='#e8f0fe')   # blue  - becomes a new expense
        self.tree.tag_configure('skip',  background='#f1f3f4', foreground='#80868b')
        self.tree.pack(fill='both',expand=True,padx=8,pady=(6,2)); self.tree.bind('<Double-1>', lambda e: self.review())
        legend=ttk.Frame(self,padding=(8,0)); legend.pack(fill='x')
        for text,bg in [('needs a decision','#fff3cd'),('will update','#e6f4ea'),('new expense','#e8f0fe'),('ignored','#f1f3f4')]:
            tk.Label(legend,text='   ',background=bg,relief='solid',borderwidth=1,width=3).pack(side='left',pady=1)
            ttk.Label(legend,text=f' {text}   ',foreground='#555').pack(side='left')
        hint=('Each row does one of three things:   UPDATE an expense you already have in Concur Buddy (your receipt, '
              'notes and status stay) · ADD it as a new expense · IGNORE it.\n'
              'Nothing is saved until you press Apply.   A ✓ means you have reviewed that row.')
        if unknown: hint+=f"\nColumns Concur Buddy has no field for are saved in the notes of new expenses: {', '.join(unknown[:6])}"
        ttk.Label(self,text=hint,padding=(8,2),foreground='#555',wraplength=900).pack(anchor='w',side='bottom')
        self.bind('<Escape>', lambda e: self.destroy())
        self.refresh(); fit_to_screen(self, min_w=980, min_h=500)
    def _template_fills(self, p):
        """The template fill for one plan as it stands now (an update fills only what the staged copy lacks)."""
        if p['action']=='skip': return None, {}
        return template_fills(p['row'], plan_target(p) if p['action']=='merge' else None)
    def _rebuild_others(self):
        """Recompute every row's 'others' from the rows as they stand now: an expense another row is set to
        update is left out (two rows must never update one expense), and one a row let go of comes back.
        Each row keeps pointing at the same expense; only its position in the list may move."""
        for p in self.plans:
            tid=plan_target(p)['id'] if p['action']=='merge' else None
            busy={plan_target(o)['id'] for o in self.plans if o is not p and o['action']=='merge'}
            have={c[0]['id'] for c in p['candidates']}; r=p['row']
            others=[(e,date_gap(r.get('transaction_date'),e['transaction_date']),vendor_similarity(r.get('vendor'),e['vendor']))
                    for e in self.unmatched if e['id'] not in have and (e['id']==tid or e['id'] not in busy)]
            others.sort(key=lambda t:(t[1],-t[2])); p['others']=others
            if tid is not None: p['cand_index']=next(k for k,c in enumerate(plan_pool(p)) if c[0]['id']==tid)
            # A row not updating anything keeps no pointer into a list that just moved: turning it back on
            # starts from its own same-amount match, never from a stale position that now means another expense.
            else: p['cand_index']=0 if p['candidates'] else None
    def refresh(self):
        self._rebuild_others()
        self.tree.delete(*self.tree.get_children())
        used={}
        for i,p in enumerate(self.plans):
            r=p['row']; undecided=0
            tname,tfill=self._template_fills(p)
            if tfill: used[tname]=used.get(tname,0)+1
            # The Notes cell is the only place that says WHY a row proposes what it proposes, so it is written
            # as short sentences, not counters-and-jargon: "1 from card" told him nothing he could act on.
            plural=lambda n,one,many: f"{n} {one if n==1 else many}"
            if p['action']=='merge':
                e=plan_target(p)
                rows=plan_rows(r,e); undecided=sum(1 for f,_,_,_,why in rows if why=='both')
                act=f"Update #{e['id']} {q(e['vendor'])}"
                bits=[]
                if undecided: bits.append(plural(undecided,'field needs','fields need')+' your decision' if not p.get('reviewed')
                                          else 'you settled '+plural(undecided,'field','fields'))
                n_card=sum(1 for _,_,_,_,why in rows if why=='card'); n_fill=sum(1 for _,_,_,_,why in rows if why=='blank')
                if n_card: bits.append(plural(n_card,'field','fields')+" taken from Concur's card feed")
                if n_fill: bits.append(plural(n_fill,'empty field','empty fields')+' will be filled in from Concur')
                if len(p['candidates'])>1: bits.append(f"{len(p['candidates'])} expenses in Concur Buddy could be this one")
                if r.get('_receipt_in_concur') is False and (e['receipt_path'] or e['invoice_path']):
                    bits.append('you have the receipt, Concur does not')
                detail=' · '.join(bits) or 'both copies already agree — this just links them'
                tag='needs' if (undecided and not p.get('reviewed')) else 'ready'
            elif p['action']=='new':
                act='Add as a new expense'; tag='new'
                detail=(('no expense in Concur Buddy has this amount'
                         +(' — Update existing lets you pick one anyway' if p.get('others') else '')) if not p['candidates']
                        else plural(len(p['candidates']),'expense in Concur Buddy has','expenses in Concur Buddy have')+' this amount — use Review… to link one')
            else: act='Ignore — nothing happens'; detail='left out of this import'; tag='skip'
            if tfill:
                names=', '.join(dict.fromkeys(FIELD_LABELS.get('_expense_type' if f in TYPE_PAIR else f, f).lower() for f in tfill))
                detail=f'Template "{tname}" fills in {names} · '+detail
            etype=' '.join(x for x in (q(r.get('expense_type_code')), q(r.get('expense_type_label'))) if x)
            self.tree.insert('','end',iid=str(i),tags=(tag,),
                             values=('✓' if p.get('reviewed') else '', q(r.get('transaction_date')), q(r.get('vendor')),
                                     money_part(r.get('amount')), etype, act, detail))
        n=sum(used.values())
        self.tpl_note.set('' if not n else
                          f"Your saved templates will fill in blank fields on {n} row{'' if n==1 else 's'}: "
                          + ', '.join(f'"{k}"' + (f' ({c} rows)' if c>1 else '') for k,c in used.items())
                          + ". They never change anything Concur or you already filled in.")
        self._merge_note()  # retagging rows can change whether the report is renamed
    def _merge_target(self):
        """The existing report this import should join, or None when it should find/create one by name."""
        return self.merge_labels.get(self.merge_choice.get())
    def _lands(self, rid):
        """Whether any row will end up in report `rid` (None: one not made yet): a new expense, or an update to
        one with no report or already in that one. Updated expenses never move out of their report."""
        return any(p['action']=='new' or (p['action']=='merge' and plan_target(p)['report_id'] in (None,rid))
                   for p in self.plans)
    def _merge_note(self):
        """Say in one sentence what the two report controls are about to do — a rename is destructive enough
        that it must never be a surprise discovered after Apply."""
        rid=self._merge_target(); name=self.report_name.get().strip()
        if all(p['action']=='skip' for p in self.plans):
            self.merge_note.set('Every row is ignored, so no report changes.'); return
        if rid is None:
            self.merge_note.set('' if name else 'These expenses will not go into any report.'); return
        cur=q(S.scalar('SELECT name FROM reports WHERE id=?',(rid,)))
        if name and self.rename_var.get() and name!=cur and not self._lands(rid):
            self.merge_note.set(f'"{cur}" keeps its name: every expense being updated sits in another report.')
        elif name and self.rename_var.get() and name!=cur:
            note=f'Joining "{cur}" — and renaming it to "{name}", since Concur\'s name is the real one.'
            # Report names are not unique, so a rename CAN leave two reports called the same thing. Say so
            # rather than quietly making a pair he then has to tell apart in every picker.
            if S.row('SELECT 1 FROM reports WHERE user_id=? AND name=? AND id<>?',(self.user_id,name,rid)):
                note+=f'  ⚠ You already have another report called "{name}" — you would end up with two.'
            self.merge_note.set(note)
        else:
            self.merge_note.set(f'Joining "{cur}" — its name is kept.')
    def _sel(self): return [self.plans[int(i)] for i in self.tree.selection()]
    def set_action(self, action):
        pick=[]  # rows with no same-amount match: there is no safe guess, so he picks the expense himself
        for p in self._sel():
            if action=='merge' and not p['candidates']:
                if p.get('others'): pick.append(p)  # Cancel in that window stops the run of windows
                continue
            p['action']=action
            if action=='merge' and p['cand_index'] is None: p['cand_index']=0
            p['reviewed']=False  # retagging a row invalidates any earlier review of it
        self.refresh()
        self._review_each(pick)
    def _review_each(self, plans):
        """Open Review… for each plan in turn; the next opens when the previous one closes."""
        if not plans: return
        def done():
            self.refresh()
            if self.winfo_exists(): self.after_idle(lambda: self._review_each(plans[1:]))
        ImportRowDialog(self, plans[0], on_done=done)
    def review(self):
        sel=self._sel()
        if not sel: messagebox.showinfo('Review','Select a row first.',parent=self); return
        ImportRowDialog(self, sel[0], on_done=self.refresh)
    def apply(self):
        # Two rows updating one expense would leave only the second charge and lose the first. Stop before
        # anything is written and say which rows, so he can point one of them elsewhere.
        seen={}; clash=[]
        for i,p in enumerate(self.plans):
            if p['action']!='merge': continue
            e=plan_target(p)
            if e['id'] in seen: clash.append(f"#{e['id']} {q(e['vendor'])}: rows {seen[e['id']]+1} and {i+1}")
            else: seen[e['id']]=i
        if clash:
            messagebox.showwarning('Two rows, one expense',
                'More than one row is set to update the same expense. Nothing was saved. Point one of them at a '
                'different expense with Review…, or make it a new expense:\n  '+'\n  '.join(clash[:8]),parent=self)
            return
        name=self.report_name.get().strip(); rid=self._merge_target(); renamed=None; skipped_report=None
        # Ignoring every row changes nothing, the report's name included.
        if all(p['action']=='skip' for p in self.plans): rid=None; name=''
        if rid is not None:
            # Merging into a report already here. Concur's name is canonical, so it wins over whatever he
            # called it before the report existed in Concur — unless he unticks the rename box.
            was=q(S.scalar('SELECT name FROM reports WHERE id=?',(rid,)))
            # Renamed only if an expense ends up in it; otherwise Concur's name belongs to some other report.
            if name and self.rename_var.get() and name!=was and self._lands(rid):
                S.execute('UPDATE reports SET name=? WHERE id=?',(name,rid)); renamed=(was,name)
            else: name=was
        elif name:
            got=S.row('SELECT id FROM reports WHERE user_id=? AND name=?',(self.user_id,name))
            # A new report is made only if something will land in it: a new expense, or an update to one not
            # in a report yet. Updated expenses never move out of their report, so otherwise it stays empty.
            if got: rid=got['id']
            elif self._lands(None): rid=S.execute('INSERT INTO reports(user_id,name,report_date) VALUES(?,?,?)',(self.user_id,name,today())).lastrowid
            else: skipped_report=name
        merged=new=skipped=codes=templated=0; flags=[]
        for p in self.plans:
            r=p['row']
            if p['action']=='skip': skipped+=1; continue
            _,tfill=self._template_fills(p)  # computed before any write, against the row as shown on screen
            templated+=bool(tfill)
            if r.get('expense_type_code') and r.get('expense_type_label'):
                if not S.row('SELECT 1 FROM expense_codes WHERE code=? AND name=?',(r['expense_type_code'],r['expense_type_label'])):
                    S.execute('INSERT OR IGNORE INTO expense_codes(code,name) VALUES(?,?)',(r['expense_type_code'],r['expense_type_label'])); codes+=1
            if p['action']=='merge':
                exp=plan_target(p)
                vals={'export_matched_at':today()}
                for f,_,_,default,why in plan_rows(r,exp):
                    # Only a both-sides-filled row is the user's call; card-fed and blank rows follow the rule.
                    if why!='both' or p['choices'].get(f,default)=='concur': apply_field(vals, r, f)
                for f,val in tfill.items(): vals.setdefault(f,val)
                # Columns with no field here go into the notes, as for a new expense; a re-import adds no repeats.
                # Matched as a whole block of lines, so a multi-line cell is recognised too, whatever its line endings.
                nl=lambda s: s.replace('\r\n','\n').replace('\r','\n')
                old=q(exp['loose_notes']); add=[f'{k}: {v}' for k,v in r['_extra'].items() if nl(f'\n{k}: {v}\n') not in nl(f'\n{old}\n')]
                if add: vals['loose_notes']='\n'.join(([old] if old else [])+add)
                if rid and exp['report_id'] is None: vals['report_id']=rid  # never move one already in a report
                if vals:
                    S.execute('UPDATE expenses SET '+','.join(f'{f}=?' for f in vals)+' WHERE id=?', tuple(vals.values())+(exp['id'],))
                if r.get('_receipt_in_concur') is False and (exp['receipt_path'] or exp['invoice_path']):
                    flags.append(f"#{exp['id']} {q(exp['vendor'])}")
                merged+=1
            else:
                vals={f:r[f] for f in CARD_FIELDS+MERGE_FIELDS+TYPE_PAIR if r.get(f) not in ('',None)}
                vals.setdefault('transaction_date', today()); vals.setdefault('vendor','(unknown vendor)')
                vals['user_id']=self.user_id; vals['report_id']=rid; vals['export_matched_at']=today()
                # Concur already holds the receipt image when the export says so; otherwise it's still owed.
                vals['status']='Receipt received' if r.get('_receipt_in_concur') else 'Awaiting receipt'
                if r['_extra']: vals['loose_notes']='\n'.join(f'{k}: {v}' for k,v in r['_extra'].items())
                for f,val in tfill.items(): vals.setdefault(f,val)
                S.execute('INSERT INTO expenses('+','.join(vals)+') VALUES('+','.join(['?']*len(vals))+')', tuple(vals.values()))
                new+=1
            if r.get('vendor'): S.upsert_vendor(r['vendor'], q(r.get('expense_type_code')), q(r.get('expense_type_label')))
        msg=f"Updated: {merged}\nAdded as new: {new}\nIgnored: {skipped}"
        if templated: msg+=f"\nFilled in from your saved templates: {templated}"
        if rid: msg+=f'\n\nReport: "{name}"'
        if skipped_report: msg+=(f'\n\nNo report "{skipped_report}" was made: every expense updated is already in a '
                                 'report, and it stays there.')
        if renamed: msg+=f'\nRenamed report "{renamed[0]}" to "{renamed[1]}" (Concur\'s name).'
        if codes: msg+=f"\nAdded {codes} new expense type{'' if codes==1 else 's'} to your Expense Codes list."
        if flags: msg+=('\n\nYou have a receipt for these in Concur Buddy, but Concur says it does not have one yet. '
                        'Upload them to Concur:\n  '
                        +'\n  '.join(flags[:12])+('\n  …' if len(flags)>12 else ''))
        messagebox.showinfo('Import complete', msg, parent=self)
        if self.on_done: self.on_done()
        self.destroy()

# --- In-app updater (More ▾ → Check for updates). Pulls the published build; specs/in-app-updater.md. ---
UPDATE_REPO = 'dtiger1889-ops/concur-buddy-app'
UPDATE_PAGE = f'https://github.com/{UPDATE_REPO}'
UPDATE_LISTING = f'https://api.github.com/repos/{UPDATE_REPO}/contents/'
UPDATE_RAW = f'https://raw.githubusercontent.com/{UPDATE_REPO}/main/'
UPDATE_ZIP = f'https://codeload.github.com/{UPDATE_REPO}/zip/refs/heads/main'
APP_CODE_DIR = Path(__file__).resolve().parent
UPDATE_BACKUPS = APP_DIR / 'app_backups'
# Repo plumbing that isn't part of the app: dotfiles, the VERSION_ marker, the README screenshots.
UPDATE_SKIP = re.compile(r'(^|/)\.|^VERSION_|^screenshots/')

def version_key(v):
    """'2026.10.07.1' -> (2026, 10, 7, 1); a same-day '.N' release sorts after the plain date."""
    return tuple(int(p) for p in re.findall(r'\d+', q(v)))

def http_get(url, timeout=30):
    req = urllib.request.Request(url, headers={'User-Agent': f'ConcurBuddy/{APP_VERSION}'})
    with urllib.request.urlopen(req, timeout=timeout) as r: return r.read()

def latest_release(fetch=http_get):
    """(version, release-notes text) of the newest published build. The version comes from the repo-root
    VERSION_<version>.txt marker, which every release renames, so one small listing call answers it."""
    listing = json.loads(fetch(UPDATE_LISTING))
    found = [m.group(1) for e in listing if isinstance(e, dict)
             for m in [re.fullmatch(r'VERSION_(\d[\d.]*)\.txt', q(e.get('name')))] if m]
    if not found: raise ValueError('the download page has no version marker')
    v = max(found, key=version_key)
    return v, fetch(UPDATE_RAW + f'VERSION_{v}.txt').decode('utf-8', 'replace')

def notes_since(notes, current):
    """The release-note entries newer than `current`. Each entry starts at a line beginning 'YYYY.MM.DD[.N] — '."""
    out, keep = [], False
    for line in q(notes).splitlines():
        m = re.match(r'(\d{4}\.\d{2}\.\d{2}(?:\.\d+)?) [—-] ', line)
        if m: keep = version_key(m.group(1)) > version_key(current)
        if keep: out.append(line)
    return '\n'.join(out).strip()

def install_update(zip_bytes, expected_version, app_dir=None, backup_root=None):
    """Swap this folder's code for the release in zip_bytes; return the backup folder.

    Fails closed: nothing is written unless the download carries concur_buddy.py, that file's APP_VERSION is the
    version that was offered, and it compiles. Every file about to be overwritten is copied to the backup first,
    and a failure part-way through puts those copies back. Files the release doesn't carry (the database lives
    elsewhere; a local code list, notes) are left alone."""
    app_dir = Path(app_dir or APP_CODE_DIR); backup_root = Path(backup_root or UPDATE_BACKUPS)
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as z:
        names = [n for n in z.namelist() if not n.endswith('/')]
        top = {n.split('/', 1)[0] for n in names}
        prefix = (top.pop() + '/') if len(top) == 1 and all('/' in n for n in names) else ''
        files = {}
        for n in names:
            rel = n[len(prefix):]
            if rel.startswith('/') or '..' in rel.split('/') or ':' in rel: raise ValueError(f'unsafe path in the download: {rel}')
            if not rel or UPDATE_SKIP.search(rel): continue
            files[rel] = z.read(n)
    code = files.get('concur_buddy.py')
    if code is None: raise ValueError('the download has no concur_buddy.py')
    m = re.search(rb'^APP_VERSION = "([^"]+)"', code, re.M)
    got = m.group(1).decode() if m else '?'
    if got != expected_version: raise ValueError(f'the download is version {got}, not the {expected_version} that was offered')
    compile(code, 'concur_buddy.py', 'exec')  # a truncated or garbled file raises here, before anything is touched
    backup = backup_root / APP_VERSION
    if backup.exists(): backup = backup_root / f"{APP_VERSION} {datetime.now().strftime('%Y%m%d-%H%M%S')}"
    changed = [rel for rel, data in files.items() if not ((app_dir / rel).is_file() and (app_dir / rel).read_bytes() == data)]
    for rel in changed:
        if (app_dir / rel).is_file():
            (backup / rel).parent.mkdir(parents=True, exist_ok=True); shutil.copy2(app_dir / rel, backup / rel)
    written = []
    try:
        for rel in changed:
            dst = app_dir / rel; dst.parent.mkdir(parents=True, exist_ok=True)
            tmp = dst.with_name(dst.name + '.cb_new')
            try: tmp.write_bytes(files[rel]); os.replace(tmp, dst)
            except Exception: tmp.unlink(missing_ok=True); raise
            written.append(rel)
    except Exception:
        for rel in written:
            if (backup / rel).is_file(): shutil.copy2(backup / rel, app_dir / rel)
            else: (app_dir / rel).unlink(missing_ok=True)
        raise
    return backup

def restart_app():
    """Start the freshly installed copy the way this one was started. From run_concur_buddy.bat the batch file
    relaunches in its own console window; the old console closes because the app exits cleanly."""
    exe = Path(sys.executable); bat = APP_CODE_DIR / 'run_concur_buddy.bat'
    new_console = getattr(subprocess, 'CREATE_NEW_CONSOLE', 0)
    if exe.name.lower() == 'pythonw.exe': subprocess.Popen([str(exe), str(APP_CODE_DIR / 'concur_buddy.py')], cwd=str(APP_CODE_DIR))
    elif bat.exists() and os.name == 'nt': subprocess.Popen(['cmd', '/c', str(bat)], cwd=str(APP_CODE_DIR), creationflags=new_console)
    else: subprocess.Popen([str(exe), str(APP_CODE_DIR / 'concur_buddy.py')], cwd=str(APP_CODE_DIR), creationflags=new_console)

class UpdateDialog(tk.Toplevel):
    """More ▾ → Check for updates: compare with the published build, show what's new, install on one click.
    Network calls run on a worker thread so the window never freezes; `release` skips the check (layout tests)."""
    def __init__(self, master, release=None, fetch=http_get):
        super().__init__(master); self.title('Check for updates'); self.transient(master); self.fetch = fetch
        self.msg = ttk.Label(self, padding=(10, 10, 10, 4), wraplength=520, justify='left'); self.msg.pack(anchor='w', fill='x')
        self.bar = FlowBar(self, padding=8); self.bar.pack(side='bottom', fill='x')
        self.body = ttk.Frame(self, padding=(10, 0)); self.body.pack(fill='both', expand=True)
        self.bind('<Escape>', lambda e: self.destroy())
        fit_to_screen(self, min_w=560, min_h=360)
        if release: self.offer(*release)
        else:
            self.msg.config(text='Checking for a newer version…'); self._buttons(('Close', self.destroy))
            self._run(lambda: latest_release(self.fetch), self._checked)
    def _run(self, work, done):
        """Run work() off the UI thread, then hand done() its result (or the exception) back on the UI thread."""
        box = {}
        def worker():
            try: box['ok'] = work()
            except Exception as e: box['err'] = e
        t = threading.Thread(target=worker, daemon=True); t.start()
        def poll():
            if not self.winfo_exists(): return
            if t.is_alive(): self.after(150, poll); return
            done(box.get('ok'), box.get('err'))
        self.after(150, poll)
    def _buttons(self, *spec):
        for w in list(self.bar.items): w.destroy()
        self.bar.items.clear()
        for text, cmd in spec: self.bar.button(text, cmd)
        self.bar._reflow()
    def _checked(self, result, err):
        if err: return self.failed(f"Concur Buddy couldn't reach the download page ({err}).", changed=False)
        v, notes = result
        if version_key(v) <= version_key(APP_VERSION):
            self.msg.config(text=f'You have the newest version (v{APP_VERSION}).'); self._buttons(('Close', self.destroy)); return
        self.offer(v, notes)
    def offer(self, v, notes):
        self.version = v
        self.msg.config(text=f'Version {v} is ready to install. You have v{APP_VERSION}.')
        for w in self.body.winfo_children(): w.destroy()
        ttk.Label(self.body, text="What's new:").pack(anchor='w')
        txt = tk.Text(self.body, height=10, width=64, wrap='word'); txt.pack(fill='both', expand=True, pady=4)
        txt.insert('1.0', notes_since(notes, APP_VERSION) or 'No notes were written for this version.'); txt.config(state='disabled')
        ttk.Label(self.body, wraplength=520, justify='left', foreground='#555',
                  text='Your expenses, receipts and settings stay exactly as they are. The current version is kept '
                       f'as a backup in {UPDATE_BACKUPS}. Concur Buddy closes and reopens to finish.').pack(anchor='w')
        self._buttons(('Update and restart', self.install), ('Not now', self.destroy))
    def install(self):
        self.msg.config(text=f'Downloading version {self.version}…'); self._buttons()
        self._run(lambda: install_update(self.fetch(UPDATE_ZIP), self.version), self._installed)
    def _installed(self, backup, err):
        if err: return self.failed(f"The update didn't install ({err}).", changed=False)
        self.msg.config(text=f'Version {self.version} is installed. Reopening Concur Buddy…'); self.update()
        try: restart_app()
        except Exception as e:
            messagebox.showinfo('Update installed', f'Version {self.version} is installed. Close Concur Buddy and open it '
                                f'again to start using it.\n\n(It could not reopen itself: {e})', parent=self); return
        self.master.destroy()
    def failed(self, text, changed):
        self.msg.config(text=text + ('' if changed else ' Nothing was changed.') +
                        ' You can download the newest version in your browser instead.')
        self._buttons(('Open download page', lambda: webbrowser.open(UPDATE_PAGE)), ('Close', self.destroy))

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        if _FIRST_RUN and not _SUPPRESS_PROMPTS: self.withdraw(); self.prompt_first_run_location(); self.deiconify()
        self.title(f"{APP_TITLE} — v{APP_VERSION}"); self.geometry('1240x740'); self.minsize(1000, 600); self.user_map={}; self.build(); self.refresh()
    def prompt_first_run_location(self):
        """On a genuine first launch, let the user park the DB somewhere synced (e.g. Google Drive) instead of %APPDATA%."""
        use_default=messagebox.askyesno('Welcome to Concur Buddy',
            'Where should Concur Buddy keep its database?\n\n'
            f'• Yes — default location:\n   {DEFAULT_DB_PATH}\n\n'
            '• No — pick a folder yourself (e.g. a Google Drive folder, so it backs up and can be shared\n'
            '   across your devices). You can create a new folder in the next dialog.',
            parent=self)
        if use_default: return
        d=filedialog.askdirectory(title='Choose a folder for the Concur Buddy database (you can create a new folder here)', parent=self)
        if not d: return  # cancelled -> stay on the default
        try:
            S.relocate(d, delete_old=True)  # the just-created default DB is empty; move it to the chosen folder
            messagebox.showinfo('Database location', f'Database will be kept at:\n{S.path}\n\n'
                                'Tip: don\'t open the app on two devices at the same time while it syncs.', parent=self)
        except Exception as e:
            messagebox.showerror('Could not set location', f'{e}\n\nStaying on the default location.', parent=self)
    def build(self):
        self.search=tk.StringVar(); self.status=tk.StringVar(value='All'); self.user=tk.StringVar()
        self.filter_col=tk.StringVar(value='Any'); self.show_filed=tk.IntVar(value=0)
        # Row 1: filters/search only (kept short). Action buttons live in wrapping FlowBars below — never on this row.
        top=ttk.Frame(self,padding=4); top.pack(fill='x')
        ttk.Label(top,text='User').pack(side='left'); self.user_cb=ttk.Combobox(top,textvariable=self.user,state='readonly',width=14); self.user_cb.pack(side='left',padx=3); self.user_cb.bind('<<ComboboxSelected>>',lambda e:self.refresh())
        ttk.Label(top,text='Filter').pack(side='left'); ttk.Combobox(top,textvariable=self.filter_col,values=['Any','vendor','amount','status','doc','type','purpose','date'],state='readonly',width=8).pack(side='left',padx=2); self.filter_col.trace_add('write',lambda *a:self.refresh())
        ttk.Entry(top,textvariable=self.search,width=26).pack(side='left'); self.search.trace_add('write',lambda *a:self.refresh())
        ttk.Label(top,text='Status').pack(side='left',padx=(8,0)); ttk.Combobox(top,textvariable=self.status,values=['All']+STATUSES,state='readonly',width=14).pack(side='left'); self.status.trace_add('write',lambda *a:self.refresh())
        ttk.Checkbutton(top,text='Show Filed',variable=self.show_filed,command=self.refresh).pack(side='left',padx=4)
        # ONE slim, grouped toolbar of the frequent actions; the long tail lives in the "More ▾" dropdown
        # (single window + More dropdown, no menu bar).
        actions=FlowBar(self,padding=(4,2)); actions.pack(fill='x'); self.actions_bar=actions
        hints={'Quick Add':'Log a new expense (Ctrl+N).',
               'New Report':'Create a new expense report (Ctrl+Shift+N).',
               'Edit':'Open the selected expense or report (F2, or double-click an expense).',
               'Match':'Match a receipt from your inbox to an expense (Ctrl+M).',
               'Mark Filed':'Mark the selection Filed in Concur (hides it from the default view).',
               'Add to Report':'Put the selected expense(s) into a report. Tip: you can also drag rows onto a report.',
               'Open Receipt/Invoice':'Open the file attached to the selected expense.',
               'Delete':'Delete the selection (asks for confirmation first).',
               'Open Concur':'Open SAP Concur in your browser to do the real filing.',
               'Ask for Receipts':'Turn the ticked expenses (or a selected report) into a plain-text list you can paste into an email. With nothing selected it offers the ones marked NEEDED.',
               'More ▾':'Everything else: glossaries, copy helpers, folders, import/export, settings.'}
        toolbar=[('Quick Add',self.quick_add),('New Report',self.new_report),None,
                 ('Edit',self.edit),('Match',self.match_receipts),('Mark Filed',self.mark_filed),None,
                 ('Add to Report',self.assign_report),('Open Receipt/Invoice',self.open_doc),None,
                 ('Delete',self.delete),None,
                 ('Ask for Receipts',self.request_receipts),('Open Concur',lambda:open_concur(self.flash_status))]
        for item in toolbar:
            if item is None: actions.separator(); continue
            txt,cmd=item; b=actions.button(txt,cmd)
            if txt in hints: Tooltip(b, hints[txt])
        self.more_btn=ttk.Menubutton(actions, text='More ▾'); actions.attach(self.more_btn)
        Tooltip(self.more_btn, hints['More ▾'])
        self.more_menu=self._build_more_menu(self.more_btn); self.more_btn.configure(menu=self.more_menu)
        # At-a-glance counter of what's still on the pile: everything not yet marked Filed, plus the two
        # sub-counts that actually drive the next action (no file attached yet / already Ready to file).
        # Recomputed on every refresh; scoped to the user picked in the filter row.
        countbar=ttk.Frame(self,padding=(6,2)); countbar.pack(fill='x')
        self.open_count=tk.StringVar()
        self.count_font=tkfont.nametofont('TkDefaultFont').copy(); self.count_font.configure(weight='bold')
        self.count_lbl=ttk.Label(countbar,textvariable=self.open_count,font=self.count_font,foreground='#1668b8')
        self.count_lbl.pack(side='left')
        self.count_lbl.bind('<Button-1>', lambda e: self.select_needed_receipts())
        Tooltip(self.count_lbl,'Open = every expense for this user that is not marked Filed.\n'
                               '"need a receipt" = nothing attached AND at or over the receipt limit in Settings.\n'
                               'Counts ignore the search box, so this is always the full pile.\n'
                               'Click here to tick every expense that still owes a receipt.')
        # Version footer at the very bottom-left — always visible so it's obvious which build is running.
        # The right side doubles as a transient status line (e.g. "Copied to clipboard").
        ver=ttk.Frame(self,padding=(6,1)); ver.pack(side='bottom',fill='x')
        ttk.Label(ver,text=f"Concur Buddy  v{APP_VERSION}",foreground='#777').pack(side='left')
        # Colour key for the list's row backgrounds (same colours as the tag_configure calls below).
        for text,bg,tip in [('owes a receipt','#fff3cd','No receipt attached yet, and the amount is at or over the receipt limit in Settings.'),
                            ("claim it soon: you're owed this money",'#fce8e6',
                             f'You paid personally (Out of Pocket), it is not filed yet, and it is within '
                             f'{REIMBURSE_ALERT_DAYS} days of its {REIMBURSE_DEADLINE_DAYS}-day claim deadline or of month-end.')]:
            sw=tk.Label(ver,text='   ',background=bg,relief='solid',borderwidth=1,width=3); sw.pack(side='left',padx=(14,0),pady=1)
            Tooltip(ttk.Label(ver,text=f' {text}',foreground='#555'),tip).widget.pack(side='left'); Tooltip(sw,tip)
        self.status_msg=tk.StringVar(); ttk.Label(ver,textvariable=self.status_msg,foreground='#2a7a2a').pack(side='right')
        self.sel_info=tk.StringVar(); ttk.Label(ver,textvariable=self.sel_info,font=('Segoe UI',9,'bold')).pack(side='right',padx=(0,16))
        # Taller rows give the report expand/collapse (+/−) control a much bigger hit target.
        ttk.Style().configure('Treeview', rowheight=30)
        # 'id' stays in `columns` (values tuples are positional) but is hidden from view via displaycolumns —
        # the internal row id isn't useful to the user and just adds clutter.
        self.tree=ttk.Treeview(self,columns=('id','date','vendor','amount','status','doc','code','purpose','ready'),displaycolumns=('date','vendor','amount','status','doc','code','purpose','ready'),show='tree headings',selectmode='extended'); self.tree.column('#0',width=265)
        # Left-aligned row check boxes, like Concur's expense list. The box IS the selection: ticking one
        # does exactly what Ctrl-click does (adds/removes that row without clearing the rest), and
        # Ctrl/Shift-click ticks the boxes back. The heading box selects/clears every expense at once.
        self.chk_img=make_checkbox_images(self); self._chk_state={}
        # ttk's stock heading layout parks the heading image on the RIGHT; copy the current theme's layout
        # with the image moved left so the select-all box sits directly above the row boxes. Purely
        # cosmetic and theme-specific, so a theme that won't take it just keeps the stock placement.
        try:
            stl=ttk.Style()
            def image_left(nodes):
                out=[]
                for name,opts in nodes:
                    opts=dict(opts)
                    if name.endswith('image'): opts['side']='left'
                    if 'children' in opts: opts['children']=image_left(opts['children'])
                    out.append((name,opts))
                return out
            stl.layout('Checkbox.Treeview.Heading', image_left(stl.layout('Treeview.Heading')))
            self.tree.configure(style='Checkbox.Treeview')
        except Exception: pass
        # Every heading sorts. On the first heading only its check box selects all; its words sort by name
        # (2026-10-12) — _heading_press records where the click landed so the command can tell which.
        self.tree.heading('#0',text='Report / Expense',image=self.chk_img[False],anchor='w',command=self._name_heading_click)
        for c,w in [('id',55),('date',95),('vendor',190),('amount',85),('status',120),('doc',110),('code',170),('purpose',210),('ready',60)]: self.tree.heading(c,text=c.title()); self.tree.column(c,width=w)
        # The 'code' column shows the human-readable expense-type LABEL (not the bare GL number, which is
        # meaningless at a glance) — truncated by width is fine. Right-click-to-change-field is ROADMAP item 15.
        self.tree.heading('code', text='Expense Type')
        self.sort_titles={'#0':'Report / Expense', **{c:self.tree.heading(c,'text') for c in self.tree['displaycolumns']}}
        self.sort_col=None; self.sort_dir=None; self._head_press=None
        for c in self.tree['displaycolumns']: self.tree.heading(c, command=lambda c=c: self.sort_by(c))
        self.tree.pack(fill='both',expand=True,padx=4,pady=4); self.tree.bind('<Double-1>',self.on_double)
        # Multi-select (Ctrl/Shift-click) + two ways to file a batch into a report: right-click menu, or drag onto a report row.
        self.menu=tk.Menu(self, tearoff=0)
        self.menu.add_command(label='Add to report…', command=self.assign_report)
        self.menu.add_command(label='Copy expense', command=self.copy_expense)
        self.menu.add_command(label='Edit', command=self.edit)
        self.menu.add_separator()
        self.menu.add_command(label='Open receipt/invoice', command=self.open_doc)
        self.menu.add_command(label='Open file location', command=self.open_doc_location)
        self.menu.add_command(label='Open report folder…', command=self.report_folder_action)
        self.menu.add_command(label='Copy Concur summary', command=self.copy_summary)
        # On a report row this exports every expense inside it (export_autofill fans a report out to its expenses).
        self.menu.add_command(label='Export for autofill…', command=self.export_autofill)
        self.menu.add_command(label='Ask for these receipts…', command=self.request_receipts)
        self.menu.add_separator()
        self.menu.add_command(label='Move to user…', command=self.switch_user)
        self.menu.add_command(label='Mark filed', command=self.mark_filed)
        self.menu.add_command(label='Delete', command=self.delete)
        self.tree.bind('<Button-3>', self.popup_menu)
        self.tree.tag_configure('needreceipt', background='#fff3cd')  # amber = this one owes a receipt
        self.tree.tag_configure('reimburse', background='#fce8e6')    # red = you are owed money and the month is nearly out
        self.tree.tag_configure('droptarget', background='#cce6ff')  # report row lights up while a drag hovers it
        self._drag_ids=[]; self._drag_from=None; self._dragging=False; self._press_xy=(0,0); self._drop_row=None; self._ghost=None
        # NB: the check-box handler must be bound BEFORE the drag handler — it returns 'break' on a box
        # click, which stops the rest of the chain (including tk's own click-collapses-the-selection).
        self.tree.bind('<ButtonPress-1>', self._heading_press, add='+')
        self.tree.bind('<ButtonPress-1>', self._check_click, add='+')
        self.tree.bind('<<TreeviewSelect>>', self._sync_checks, add='+')
        self.tree.bind('<space>', self._space_toggle)
        self.tree.bind('<ButtonPress-1>', self._drag_start, add='+')
        self.tree.bind('<B1-Motion>', self._drag_motion, add='+')
        self.tree.bind('<ButtonRelease-1>', self._drag_drop, add='+')
        self._bind_accelerators()
    def _build_more_menu(self, parent):
        """The 'More ▾' dropdown: the complete long tail of infrequent actions, grouped."""
        m=tk.Menu(parent, tearoff=0)
        gloss=tk.Menu(m, tearoff=0)
        gloss.add_command(label='Expense Codes…', command=lambda:CodeGlossary(self))
        gloss.add_command(label='Oracle Codes…', command=lambda:OracleGlossary(self))
        gloss.add_command(label='Vendors…', command=lambda:VendorGlossary(self))
        gloss.add_command(label='Templates…', command=lambda:TemplateGlossary(self))
        gloss.add_command(label='My Cards…', command=lambda:CardsDialog(self))
        gloss.add_command(label='Attendees…', command=lambda:AttendeeDialog(self))
        m.add_cascade(label='Glossaries', menu=gloss)
        m.add_separator()
        m.add_command(label='Copy Expense', command=self.copy_expense, accelerator='Ctrl+D')
        m.add_command(label='Move to User…', command=self.switch_user)
        m.add_command(label='Add User…', command=self.add_user)
        m.add_separator()
        m.add_command(label='Copy Concur Summary', command=self.copy_summary)
        m.add_command(label='Copy Attendees', command=self.copy_attendees)
        m.add_separator()
        m.add_command(label='Select the receipts I am owed', command=self.select_needed_receipts)
        m.add_command(label='Ask for Receipts…', command=self.request_receipts)
        m.add_separator()
        # Attach File lived on the toolbar until Match took its slot (2026-11-04); the toolbar holds at most 10 buttons.
        m.add_command(label='Attach File', command=self.attach_selected)
        m.add_command(label='Open File Location', command=self.open_doc_location)
        m.add_command(label='Open Report Folder…', command=self.report_folder_action)
        m.add_command(label='Open Receipt Root', command=lambda:open_folder(get_local_setting('receipt_root'),'receipt root'))
        m.add_command(label='Open Inbox', command=lambda:open_folder(get_local_setting('inbox_path'),'inbox'))
        m.add_separator()
        m.add_command(label='Import Concur Export (.xlsx)…', command=self.import_concur_export)
        m.add_command(label='Export Expenses to CSV…', command=self.export)
        m.add_command(label='Export for Autofill…', command=self.export_autofill)
        m.add_command(label='Export Setup…', command=self.export_config)
        m.add_command(label='Import Setup…', command=self.import_config)
        m.add_separator()
        m.add_command(label='Refresh', command=self.refresh, accelerator='F5')
        m.add_command(label='Settings…', command=self.settings)
        m.add_command(label='Check for Updates…', command=lambda:UpdateDialog(self))
        m.add_command(label='About Concur Buddy', command=self.about)
        return m
    def _bind_accelerators(self):
        """Keyboard shortcuts for the frequent actions. Skipped while a modal dialog owns input; the
        selection-scoped ones (Delete / Ctrl+D) only fire when the table itself has keyboard focus,
        so pressing Delete inside the search box can never delete an expense."""
        def h(fn, tree_only=False):
            def run(e):
                try:
                    if self.grab_current() is not None: return
                    if tree_only and self.focus_get() is not self.tree: return
                except Exception: pass
                fn()
            return run
        self.bind_all('<Control-n>', h(self.quick_add)); self.bind_all('<Control-N>', h(self.new_report))
        self.bind_all('<Control-m>', h(self.match_receipts))
        self.bind_all('<F2>', h(self.edit)); self.bind_all('<F5>', h(self.refresh))
        self.bind_all('<Control-d>', h(self.copy_expense, tree_only=True))
        self.bind_all('<Delete>', h(self.delete, tree_only=True))
    def about(self):
        messagebox.showinfo('About Concur Buddy',
            f'Concur Buddy v{APP_VERSION}\n\nReceipt & expense staging companion for SAP Concur.\n\nDatabase: {S.path}', parent=self)
    def flash_status(self, msg, ms=4000):
        """Transient feedback in the footer (e.g. after a clipboard copy) — visible but never modal."""
        self.status_msg.set(msg)
        self._cancel_flash()
        self._flash_job=self.after(ms, self._clear_flash, msg)
    def _clear_flash(self, msg):
        self._flash_job=None
        if self.status_msg.get()==msg: self.status_msg.set('')
    def _cancel_flash(self):
        if getattr(self, '_flash_job', None):
            try: self.after_cancel(self._flash_job)
            except Exception: pass
            self._flash_job=None
    def destroy(self):
        self._cancel_flash()  # a pending 4s clear must not outlive the window (Tk logs "invalid command name")
        super().destroy()
    def current_user_id(self): return self.user_map.get(self.user.get())
    def refresh_users(self):
        self.user_map={r['name']:r['id'] for r in S.rows('SELECT * FROM users ORDER BY name')}; self.user_cb['values']=list(self.user_map)
        if not self.user.get() and self.user_map: self.user.set(list(self.user_map)[0])
    def refresh(self):
        # Remember which reports are expanded so a rebuild (e.g. after attaching to an expense) doesn't collapse them.
        open_ids={iid for iid in self.tree.get_children('') if self.tree.item(iid,'open')}
        self.refresh_users(); self.tree.delete(*self.tree.get_children()); self._chk_state={}; uid=self.current_user_id(); term=self.search.get(); st=self.status.get()
        for r in S.rows('SELECT * FROM reports WHERE user_id=? ORDER BY created_at DESC',(uid,)) if uid else []:
            # A Filed report disappears from the default view (with its filed expenses) just like a filed expense does.
            if not self.show_filed.get() and st!='Filed' and r['status']=='Filed': continue
            n,total=S.row('SELECT COUNT(*), COALESCE(SUM(amount),0) FROM expenses WHERE report_id=?',(r['id'],)); parent=self.tree.insert('', 'end', iid=f"R{r['id']}", text='[Report] '+r['name'], image=self.chk_img[False], values=(r['id'],r['report_date'] or '', '', f"{total:.2f}", r['status'], f"{n} expense{'' if n==1 else 's'}", '', r['travel_purpose'] or '', ''), open=(f"R{r['id']}" in open_ids))
            self._chk_state[parent]=False
            for e in S.rows('SELECT * FROM expenses WHERE report_id=? ORDER BY transaction_date DESC',(r['id'],)):
                if self.match(e,term,st): self.insert_exp(parent,e)
        for e in S.rows('SELECT * FROM expenses WHERE user_id=? AND report_id IS NULL ORDER BY transaction_date DESC, id DESC',(uid,)) if uid else []:
            if self.match(e,term,st): self.insert_exp('',e)
        self._apply_sort(); self._sync_checks(); self.refresh_counter()
    # First click on a heading sorts the way you'd most often want it (biggest/newest first for numbers and
    # dates, A→Z for words, lifecycle order for Status); the second reverses it; the third goes back to date order.
    SORT_FIRST_DESC=('amount','date')
    def sort_by(self, col):
        first='desc' if col in self.SORT_FIRST_DESC else 'asc'
        if col!=self.sort_col: self.sort_col,self.sort_dir=col,first
        elif self.sort_dir==first: self.sort_dir={'asc':'desc','desc':'asc'}[first]
        else: self.sort_col=self.sort_dir=None
        for c,t in self.sort_titles.items():
            arrow=(' ▼' if self.sort_dir=='desc' else ' ▲') if c==self.sort_col else ''
            self.tree.heading(c, text=t+arrow)
        self.refresh()
    def _heading_press(self, e):
        """Remember where a heading was pressed: tk calls a heading's command on release with no event."""
        if self.tree.identify_region(e.x, e.y)=='heading': self._head_press=(e.x, e.y)
    def _name_heading_click(self):
        """'Report / Expense' heading: its check box selects every expense; anywhere else on it sorts by name."""
        hit=self._head_press; self._head_press=None
        if hit and self._hits_heading_box(*hit): self.toggle_select_all()
        else: self.sort_by('#0')
    def _hits_heading_box(self, x, y):
        el=str(self.tree.identify_element(x, y) or '')
        if 'image' in el: return True
        if 'text' in el: return False
        return self.tree.identify_column(x)=='#0' and x <= CHECKBOX_PX+10  # theme with unnamed elements: the box is leftmost
    def _sort_key(self, col):
        """(blank?, value) for one row of a column — dates as dates, money as numbers, Status in lifecycle order."""
        def key(iid):
            raw=self.tree.item(iid,'text').split('] ',1)[-1] if col=='#0' else self.tree.set(iid,col)
            raw=(raw or '').strip()
            if not raw: return None
            if col=='amount':
                try: return float(raw.replace(',','').replace('$',''))
                except ValueError: return None
            if col=='date':
                for fmt in ('%Y-%m-%d','%m/%d/%Y','%m/%d/%y'):
                    try: return datetime.strptime(raw[:10], fmt).date()
                    except ValueError: pass
                return None
            if col=='status': return (STATUSES.index(raw) if raw in STATUSES else len(STATUSES), raw.lower())
            if col=='doc':  # a report's "3 expenses" sorts by its count; an expense's words sort as words
                m=re.match(r'(\d+) expense', raw)
                if m: return (1, int(m.group(1)), '')
                return (0, 0, raw.lower())
            return raw.lower()
        return key
    def _apply_sort(self):
        """Reorder by the chosen heading without breaking reports apart: reports and loose expenses sort
        together at the top level, and each report's expenses sort inside it. Blank cells always go last,
        and ties keep the date order."""
        if not self.sort_col: return
        key=self._sort_key(self.sort_col)
        for parent in ['']+list(self.tree.get_children('')):
            kids=[(iid,key(iid)) for iid in self.tree.get_children(parent)]
            full=sorted((k for k in kids if k[1] is not None), key=lambda t:t[1], reverse=self.sort_dir=='desc')
            for i,(iid,_) in enumerate(full+[k for k in kids if k[1] is None]):
                self.tree.move(iid,parent,i)
    def visible_expense_ids(self):
        """Every expense id the tree is currently showing, in display order — report children included,
        in the position they appear. This is what the expense dialog's prev/next walks, so the arrows
        follow the search box and status filter instead of some other order."""
        out=[]
        def walk(parent):
            for iid in self.tree.get_children(parent):
                if iid.startswith('E'):
                    try: out.append(int(iid[1:]))
                    except ValueError: pass
                walk(iid)
        walk('')
        return out
    def match(self,e,term,st):
        if not self.show_filed.get() and st!='Filed' and e['status']=='Filed': return False  # default-hide the filed archive
        if not (st=='All' or e['status']==st): return False
        term=term.strip().lower()
        if not term: return True
        col=self.filter_col.get()
        field_map={'vendor':'vendor','amount':'amount','status':'status','code':'expense_type_code','purpose':'business_purpose','date':'transaction_date'}
        # Money is searched as shown (4752.80), so typing what you see on screen finds it.
        if col=='Any': hay=' '.join(field_text(k, e[k]) for k in e.keys()).lower()
        elif col=='amount': hay=field_text('amount', e['amount'])
        elif col=='doc': hay=self._docs(e).lower()
        elif col=='type': hay=(q(e['expense_type_code'])+' '+q(e['expense_type_label'])).lower()  # 'Expense Type' column: filter code AND label
        else: hay=q(e[field_map.get(col,'vendor')]).lower()
        return term in hay
    @staticmethod
    def _docs(e):
        # Both docs can coexist on one record. With NEITHER attached the cell answers the only question that
        # matters — does this one actually owe a receipt, or is it under the limit and none of your problem?
        # A NEEDED row also says who you are waiting on, who first, so a narrow column still shows the name.
        got='+'.join(x for x,p in [('Receipt', e['receipt_path']),('Invoice', e['invoice_path'])] if p)
        if got: return got
        if not needs_receipt(e): return 'not needed'
        who=q(e['receipt_from']).strip() if 'receipt_from' in e.keys() else ''  # column absent on pre-migration rows
        return f'NEEDED: {who}' if who else 'NEEDED'
    def insert_exp(self,parent,e):
        self.tree.insert(parent,'end',iid=f"E{e['id']}", text='[Expense] '+e['vendor'], image=self.chk_img[False],
                         tags=('reimburse',) if reimbursement_due(e) else (('needreceipt',) if needs_receipt(e) else ()), values=(e['id'],e['transaction_date'],e['vendor'],money_part(e['amount']),e['status'],self._docs(e),(e['expense_type_label'] or e['expense_type_code'] or ''),e['business_purpose'] or '','✓' if e['status'] in ('Ready to file','Filed') else ''))
        self._chk_state[f"E{e['id']}"]=False
    def refresh_counter(self):
        """The home-screen counter. Deliberately NOT filtered by the search box / status dropdown — it
        answers "how much is still on my plate", which a filtered view would understate."""
        uid=self.current_user_id()
        if not uid: self.open_count.set(''); return
        n=lambda where: S.scalar(f"SELECT COUNT(*) FROM expenses WHERE user_id=? {where}",(uid,)) or 0
        openn=n("AND status<>'Filed'")
        if not openn: self.open_count.set('No open receipts — all caught up.'); return
        need=n("AND status<>'Filed' AND COALESCE(receipt_path,'')='' AND COALESCE(invoice_path,'')='' "
               "AND COALESCE(missing_receipt_ack,0)=0 AND ABS(COALESCE(amount,0))>=%f" % receipt_limit())
        ready=n("AND status='Ready to file'")
        owed=sum(1 for r in S.rows("SELECT * FROM expenses WHERE user_id=? AND status<>'Filed'",(uid,)) if reimbursement_due(r))
        parts=[f"{openn} open receipt{'' if openn==1 else 's'}"]
        if need: parts.append(f"{need} need{'s' if need==1 else ''} a receipt")
        if ready: parts.append(f"{ready} ready to file")
        if owed: parts.append(f"{owed} to claim back before the month ends")
        self.open_count.set('   ·   '.join(parts))
    def _hits_checkbox(self, e, row):
        """True when the click landed on the row's check box. Element hit-test first (tk names it
        'image'/'Treeitem.image'); geometry fallback for any theme that names its elements differently."""
        el=str(self.tree.identify_element(e.x, e.y) or '')
        if 'image' in el: return True
        if 'text' in el or 'indicator' in el: return False
        bb=self.tree.bbox(row,'#0')
        if not bb: return False
        try: indent=int(ttk.Style().lookup('Treeview','indent') or 20)
        except Exception: indent=20
        x0=bb[0]+indent*(2 if self.tree.parent(row) else 1)  # the indicator (expander) owns the first slot
        return x0-6 <= e.x <= x0+CHECKBOX_PX+6
    def _check_click(self, e):
        """Clicking a row's box == Ctrl-clicking the row: it toggles just that row in/out of the
        selection and leaves the rest alone. Clicks anywhere else on the row fall through untouched."""
        if self.tree.identify_region(e.x, e.y)!='tree': return
        row=self.tree.identify_row(e.y)
        if not row or not self._hits_checkbox(e, row): return
        self._drag_from=None; self._dragging=False  # a box click never starts a drag
        if row in self.tree.selection():
            self.tree.selection_remove(row)
            if self.tree.focus()==row: self.tree.focus('')
        else: self.tree.selection_add(row); self.tree.focus(row)
        self._sync_checks(); return 'break'  # repaint now — <<TreeviewSelect>> only lands on the next idle pass
    def _space_toggle(self, e):
        """Space ticks/unticks the row you're on — keyboard parity with clicking its box."""
        row=self.tree.focus()
        if not row: return
        if row in self.tree.selection(): self.tree.selection_remove(row)
        else: self.tree.selection_add(row)
        self._sync_checks(); return 'break'
    def toggle_select_all(self):
        """The heading check box: tick every expense row, or clear them all if they're already ticked."""
        rows=[iid for iid in self._chk_state if iid.startswith('E')]
        if not rows: return
        sel=set(self.tree.selection())
        if all(r in sel for r in rows): self.tree.selection_remove(*rows)
        else: self.tree.selection_add(*rows)
        self._sync_checks()
    def _sync_checks(self, e=None):
        """Keep every box in step with the real selection, so Ctrl/Shift-click (and the right-click menu)
        tick the boxes too — the box is a view of the selection, never a second source of truth."""
        sel=set(self.tree.selection())
        for iid,was in list(self._chk_state.items()):
            if not self.tree.exists(iid): self._chk_state.pop(iid,None); continue
            now=iid in sel
            if now!=was: self.tree.item(iid,image=self.chk_img[now]); self._chk_state[iid]=now
        exp=[iid for iid in self._chk_state if iid.startswith('E')]
        self.tree.heading('#0',image=self.chk_img[bool(exp) and all(i in sel for i in exp)])
        # Selection readout: a ticked report counts every expense it is showing, each expense counted once.
        ids={i for i in sel if i.startswith('E')}|{c for i in sel if i.startswith('R') for c in self.tree.get_children(i)}
        total=sum(float(self.tree.set(i,'amount') or 0) for i in ids if self.tree.exists(i))
        self.sel_info.set(f"{len(ids)} expense{'' if len(ids)==1 else 's'} selected · ${total:,.2f}" if ids else '')
    def selected(self):
        iid=self.tree.focus(); return (iid[0], int(iid[1:])) if iid else (None,None)
    def quick_add(self): ExpenseDialog(self, default_user_id=self.current_user_id())
    def match_receipts(self):
        """Open the receipt match window, or bring the open one forward (one at a time)."""
        w=getattr(self, '_match_win', None)
        try:
            if w is not None and w.winfo_exists(): w.deiconify(); w.lift(); w.focus_set(); return w
        except Exception: pass
        self._match_win=ReceiptMatchDialog(self); return self._match_win
    def new_report(self): ReportDialog(self, default_user_id=self.current_user_id())
    def on_double(self, e):
        # Double-click opens whatever you clicked: an expense, or a report's header fields — the ones Concur
        # demands on Create Expense Report. Expanding a report to see what is inside it
        # stays on the +/- control, which is why the rows are tall.
        iid=self.tree.identify_row(e.y)
        if iid.startswith('R'): ReportDialog(self, int(iid[1:]))
        elif iid.startswith('E'): self.edit()
    def edit(self):
        typ,id=self.selected()
        if typ=='E': ExpenseDialog(self,id)
        elif typ=='R': ReportDialog(self,id)
    def copy_expense(self):
        typ,id=self.selected()
        if typ!='E': messagebox.showinfo('Copy Expense','Select an expense to copy first.'); return
        newid=duplicate_expense(id)  # a copy is a fresh Draft; shared with the in-dialog Copy to New button
        self.refresh(); ExpenseDialog(self, newid)
    def add_user(self):
        name=simpledialog.askstring('Add User','New user name:', parent=self)
        if not name or not name.strip(): return
        name=name.strip()
        # Ask where THIS user's receipts should be saved (first use). Folder dialog lets them make a new folder;
        # Cancel = fall back to the shared receipt root (<root>\<User>\<Year>).
        d=filedialog.askdirectory(title=f"Choose {name}'s receipt save folder (you can create a new folder). Cancel = use the default receipt root.", parent=self)
        S.execute('INSERT OR IGNORE INTO users(name,receipt_root) VALUES(?,?)', (name, d or ''))
        if d:  # also set it on an existing user of the same name (INSERT OR IGNORE wouldn't update)
            S.execute('UPDATE users SET receipt_root=? WHERE name=? AND (receipt_root IS NULL OR receipt_root=\'\')', (d, name))
        self.refresh_users(); self.user.set(name); self.refresh()
    def needed_receipt_ids(self):
        """Every expense this user still owes a receipt for, newest first — the rows the list marks NEEDED."""
        return [r['id'] for r in S.rows('SELECT * FROM expenses WHERE user_id=? ORDER BY transaction_date DESC',
                                        (self.current_user_id(),)) if needs_receipt(r)]
    def select_needed_receipts(self):
        """Tick every row that owes a receipt, so a chase list is one click instead of hunting the amber rows."""
        ids=[f'E{i}' for i in self.needed_receipt_ids() if self.tree.exists(f'E{i}')]
        self.tree.selection_set(*ids) if ids else self.tree.selection_set(())
        self._sync_checks()
        self.flash_status(f"{len(ids)} receipt{'' if len(ids)==1 else 's'} selected" if ids else 'No receipts are owed')
        return ids
    def request_receipts(self):
        """Ticked expenses (or a selected report's expenses) -> a plain-text list to paste into an email.
        Nothing selected = offer the owed ones."""
        ids=self.scoped_expense_ids()
        if not ids:
            owed=self.needed_receipt_ids()
            if not owed: messagebox.showinfo('Ask for Receipts','Nothing is waiting on a receipt right now.',parent=self); return
            if not messagebox.askyesno('Ask for Receipts', f"Nothing is ticked. Use the {len(owed)} expense(s) "
                                       "marked NEEDED instead?", parent=self): return
            ids=owed; self.select_needed_receipts()
        rows=[S.row('SELECT * FROM expenses WHERE id=?',(i,)) for i in ids]
        rows=[r for r in rows if r]
        rows.sort(key=lambda r: q(r['transaction_date']))
        ReceiptRequestDialog(self, rows)
    def selected_expense_ids(self):
        """Every EXPENSE row currently selected (multi-select via Ctrl/Shift-click). Report rows are ignored."""
        return [int(iid[1:]) for iid in self.tree.selection() if iid.startswith('E')]
    def selected_report_ids(self):
        """Every REPORT row currently selected."""
        return [int(iid[1:]) for iid in self.tree.selection() if iid.startswith('R')]
    def scoped_expense_ids(self):
        """The expenses a batch action should touch, given what's selected: the ticked expense rows
        PLUS every expense inside any selected REPORT. Selecting a report therefore means 'act on
        everything in this report' — the action fans out to its expenses WITHOUT ticking each child
        box (that would just be a noisy select-all). De-duplicated; a report's members follow it."""
        ids=[]
        for iid in self.tree.selection():
            if iid.startswith('R'):
                ids += [r['id'] for r in S.rows('SELECT id FROM expenses WHERE report_id=? ORDER BY transaction_date DESC',(int(iid[1:]),))]
            elif iid.startswith('E'):
                ids.append(int(iid[1:]))
        seen=set(); out=[]
        for i in ids:
            if i not in seen: seen.add(i); out.append(i)
        return out
    def _report_scope_label(self):
        """A short ' from report …' / ' from N reports' suffix for feedback, when the action's scope
        came from selecting report row(s) rather than individual expenses. '' when no report is selected."""
        reps=self.selected_report_ids()
        if not reps: return ''
        if len(reps)==1: return f" from report {S.scalar('SELECT name FROM reports WHERE id=?',(reps[0],)) or ''}".rstrip()
        return f" from {len(reps)} reports"
    def assign_report(self):
        ids=self.selected_expense_ids()
        if not ids: messagebox.showinfo('Assign to Report','Select one or more expenses first.'); return
        AssignReportDialog(self, ids, self.current_user_id(), self.refresh)
    def _assign_expenses_to_report(self, ids, rid):
        for eid in ids: S.assign_to_report(eid, rid)
        if rid: self.gather_report_files(rid, quiet=True)  # keep the report's own folder of receipts current
        self.refresh()
    def gather_report_files(self, rid, quiet=False, reveal=False):
        """Copy the report's receipts into its own folder on disk. Copies — the originals stay filed under
        User\\Year where the database points, so this can run on every assignment without risking anything."""
        try: folder, copied, already, missing = collect_report_receipts(rid)
        except Exception as e:
            if not quiet: messagebox.showerror('Report folder', str(e), parent=self)
            return None
        if not folder:
            if not quiet: messagebox.showinfo('Report folder','Set a receipt root in Settings first.',parent=self)
            return None
        if copied and quiet: self.flash_status(f"{copied} receipt{'' if copied==1 else 's'} copied into the report folder")
        if not quiet:
            note=f'{folder}\n\nCopied {copied}, already there {already}.'
            if missing: note+='\n\nNo file found for:\n  '+'\n  '.join(missing[:10])
            note+='\n\nThese are COPIES — the originals stay where they were filed.'
            messagebox.showinfo('Report folder', note, parent=self)
        if reveal and folder.exists(): open_folder(str(folder), 'report folder')
        return folder
    def report_folder_action(self):
        """More ▾ / right-click: refresh the selected report's folder and open it."""
        typ,rid=self.selected()
        if typ!='R':
            typ2,eid=self.selected()
            row=S.row('SELECT report_id FROM expenses WHERE id=?',(eid,)) if typ2=='E' else None
            rid=row['report_id'] if row and row['report_id'] else None
            if not rid: messagebox.showinfo('Report folder','Select a report (or an expense inside one) first.',parent=self); return
        self.gather_report_files(rid, quiet=False, reveal=True)
    def popup_menu(self, e):
        # Right-click: if the clicked row isn't part of the current selection, select just it, then show the menu.
        row=self.tree.identify_row(e.y)
        if row and row not in self.tree.selection(): self.tree.selection_set(row); self.tree.focus(row)
        if self.tree.selection(): self.menu.tk_popup(e.x_root, e.y_root)
    def _drag_start(self, e):
        # Capture the selection BEFORE the default press handler collapses it, so a multi-row drag keeps the group.
        self._drag_from=self.tree.identify_row(e.y); self._drag_ids=self.selected_expense_ids(); self._dragging=False
        self._press_xy=(e.x_root, e.y_root); self._drop_row=None
    def _drag_motion(self, e):
        if not (self._drag_from and self._drag_from.startswith('E')): return  # only expenses are draggable
        if not self._dragging:
            # Movement threshold: a plain click (or a sloppy one) never reads as a drag.
            if abs(e.x_root-self._press_xy[0])+abs(e.y_root-self._press_xy[1]) < 7: return
            self._dragging=True; self.tree.configure(cursor='hand2')
            n=len(self._drag_ids) or 1  # ghost badge follows the cursor so it's obvious what's in hand
            self._ghost=tk.Toplevel(self); self._ghost.wm_overrideredirect(True)
            try: self._ghost.attributes('-topmost', True)
            except Exception: pass
            tk.Label(self._ghost, text=f"{n} expense{'s' if n!=1 else ''}", background='#ffffe0',
                     relief='solid', borderwidth=1, padx=6, pady=2).pack()
        if self._ghost: self._ghost.wm_geometry(f'+{e.x_root+14}+{e.y_root+10}')
        row=self.tree.identify_row(e.y); tgt=row if row.startswith('R') else None
        if tgt!=self._drop_row:  # highlight the report row under the cursor; un-highlight the previous one
            if self._drop_row and self.tree.exists(self._drop_row): self.tree.item(self._drop_row, tags=())
            if tgt: self.tree.item(tgt, tags=('droptarget',))
            self._drop_row=tgt
    def _drag_drop(self, e):
        self.tree.configure(cursor='')
        if getattr(self,'_drop_row',None) and self.tree.exists(self._drop_row): self.tree.item(self._drop_row, tags=())
        self._drop_row=None
        if getattr(self,'_ghost',None): self._ghost.destroy(); self._ghost=None
        if not self._dragging: self._drag_from=None; return
        self._dragging=False; target=self.tree.identify_row(e.y); ids=list(self._drag_ids)
        if self._drag_from and self._drag_from.startswith('E'):
            di=int(self._drag_from[1:])
            if di not in ids: ids.append(di)  # include the row you grabbed even if the press collapsed selection
        self._drag_from=None
        if target.startswith('R') and ids: self._assign_expenses_to_report(ids, int(target[1:]))  # dropped on a report
    def switch_user(self):
        # NB: this MOVES the selected expense/report to another user (reassigns the owner) — it does not
        # change whose expenses you're viewing (that's the User dropdown in the filter row). Labeled
        # "Move to User…" everywhere the user sees it; the method name stays for compatibility.
        typ,id=self.selected()
        if typ not in ('E','R'): messagebox.showinfo('Move to User','Select an expense or report first.'); return
        names=list(self.user_map)
        target=simpledialog.askstring('Move to User', f'Move to which user?\nOptions: {", ".join(names)}', parent=self)
        if not target or target not in self.user_map: return
        uid=self.user_map[target]
        if typ=='E': S.execute('UPDATE expenses SET user_id=?, report_id=NULL WHERE id=?',(uid,id))  # detach from report to avoid cross-user grouping
        else: S.execute('UPDATE reports SET user_id=? WHERE id=?',(uid,id)); S.execute('UPDATE expenses SET user_id=? WHERE report_id=?',(uid,id))
        self.refresh()
    def attach_selected(self):
        typ,id=self.selected()
        if typ=='E': ExpenseDialog(self,id)
        else: open_folder(get_local_setting('receipt_root'), 'receipt root')  # attaching with nothing selected opens the root folder
    def delete(self):
        ids=self.selected_expense_ids(); typ,id=self.selected()
        if ids:  # one or more expenses selected
            msg=f'Delete {len(ids)} selected expenses?' if len(ids)>1 else 'Delete selected item?'
            if messagebox.askyesno('Confirm delete', msg):
                for eid in ids: S.execute('DELETE FROM expenses WHERE id=?',(eid,))
                self.refresh()
        elif typ=='R' and messagebox.askyesno('Confirm delete','Delete selected item?'):
            S.execute('UPDATE expenses SET report_id=NULL WHERE report_id=?',(id,)); S.execute('DELETE FROM reports WHERE id=?',(id,))
            self.refresh()
    def mark_filed(self):
        # Only ticked rows count. The keyboard focus can sit on a row whose box was just unticked (Space), so it
        # is never used as a fallback: filing a report you can see is unticked would be a surprise (audit 2026-11-16).
        ids=self.selected_expense_ids(); rids=self.selected_report_ids()
        now=datetime.now().isoformat(timespec='seconds')
        if rids:
            # Filing a REPORT files the report and every expense under it (that's what "filed in Concur" means).
            # Several selected reports are each filed this way; ticked expenses outside them are filed too.
            # Before 2026-11-16 a selection holding expense rows skipped this branch, so the expenses were
            # filed and the reports were not.
            n=sum(S.scalar('SELECT COUNT(*) FROM expenses WHERE report_id=?',(r,)) or 0 for r in rids)
            inside={e['id'] for r in rids for e in S.rows('SELECT id FROM expenses WHERE report_id=?',(r,))}
            loose=[e for e in ids if e not in inside]
            if len(rids)==1:
                name=S.scalar('SELECT name FROM reports WHERE id=?',(rids[0],)) or 'this report'
                what=f'report "{name}" and its {n} expense(s)'
            else: what=f'{len(rids)} reports and their {n} expense(s)'
            if loose: what+=f', plus {len(loose)} other selected expense(s),'
            if not messagebox.askyesno('Mark report filed', f'Mark {what} as Filed?', parent=self): return
            for r in rids:
                S.execute("UPDATE expenses SET status='Filed', filed_at=? WHERE report_id=?",(now,r))
                S.execute("UPDATE reports SET status='Filed' WHERE id=?",(r,))
            for eid in loose: S.execute("UPDATE expenses SET status='Filed', filed_at=? WHERE id=?",(now,eid))
            self.refresh()
        elif ids:
            for eid in ids: S.execute("UPDATE expenses SET status='Filed', filed_at=? WHERE id=?",(now,eid))
            self.refresh()
        else:
            messagebox.showinfo('Mark Filed','Select an expense or a report first.', parent=self)
    def get_exp(self):
        typ,id=self.selected(); return S.row('SELECT * FROM expenses WHERE id=?',(id,)) if typ=='E' else None
    def copy_summary(self):
        e=self.get_exp()
        if not e: self.flash_status('Select an expense first'); return
        self.clipboard_clear(); self.clipboard_append(f"{e['transaction_date']} | {e['vendor']} | ${money_part(e['amount'])} | {e['expense_type_code']} {e['expense_type_label']} | {e['business_purpose']} | {e['comment']}")
        self.flash_status('Concur summary copied to clipboard')
    def copy_attendees(self):
        e=self.get_exp()
        if not e: self.flash_status('Select an expense first'); return
        self.clipboard_clear(); self.clipboard_append(e['attendees'] or '')
        self.flash_status('Attendees copied to clipboard')
    def open_doc(self):
        e=self.get_exp()
        if e: open_path(resolve_attachment(e['receipt_path'] or e['invoice_path']))
    def open_doc_location(self):
        e=self.get_exp()
        if e: open_file_location(e['receipt_path'] or e['invoice_path'])
    def settings(self):
        win=tk.Toplevel(self); win.title('Settings'); win.minsize(620, 300); vars={}; frm=ttk.Frame(win,padding=10); frm.pack(fill='both',expand=True); frm.columnconfigure(1,weight=1)
        # These two are per-machine (stored locally, not in the synced DB) — label them so it's clear.
        for i,k in enumerate(['inbox_path','receipt_root']):
            vars[k]=tk.StringVar(value=get_local_setting(k)); ttk.Label(frm,text=k+'  (this PC)').grid(row=i,column=0,sticky='w'); ttk.Entry(frm,textvariable=vars[k]).grid(row=i,column=1,sticky='ew'); ttk.Button(frm,text='Browse',command=lambda kk=k: vars[kk].set(filedialog.askdirectory() or vars[kk].get())).grid(row=i,column=2)
        # Policy number, not a path -> DB setting, so it follows the synced database across machines.
        lim=tk.StringVar(value=f"{receipt_limit():.2f}"); vars_db={'receipt_limit': lim}
        ttk.Label(frm,text='Receipt needed at or above').grid(row=2,column=0,sticky='w')
        ttk.Entry(frm,textvariable=lim,width=12,validate='key',validatecommand=(self.register(_num_validate),'%P')).grid(row=2,column=1,sticky='w')
        ttk.Label(frm,text='$  — below this, the list shows "not needed" and stops nagging').grid(row=2,column=2,sticky='w')
        # Your organisation's wording, exactly as Concur shows it. Text, not paths -> DB settings, synced like the data.
        org={}
        for i,(k,label,hint) in enumerate([('corporate_card_label','Corporate card name','as Concur lists it under Payment Type'),
                                            ('expense_group_id','Expense Group ID','filled in on new reports')], start=3):
            org[k]=tk.StringVar(value=q(S.get_setting(k))); ttk.Label(frm,text=label).grid(row=i,column=0,sticky='w')
            ttk.Entry(frm,textvariable=org[k]).grid(row=i,column=1,sticky='ew'); ttk.Label(frm,text=hint,foreground='#555').grid(row=i,column=2,sticky='w')
        # --- Database location (move to a Drive-synced folder, or point at an existing DB on another device) ---
        ttk.Separator(frm,orient='horizontal').grid(row=5,column=0,columnspan=3,sticky='ew',pady=8)
        ttk.Label(frm,text='Database').grid(row=6,column=0,sticky='w')
        db_var=tk.StringVar(value=str(S.path)); ttk.Entry(frm,textvariable=db_var,state='readonly').grid(row=6,column=1,sticky='ew')
        dbbar=FlowBar(frm,padding=(0,2)); dbbar.grid(row=7,column=0,columnspan=3,sticky='ew')
        def move_db():
            d=filedialog.askdirectory(title='Move the database to which folder? (you can create a new folder)', parent=win)
            if not d: return
            try:
                S.relocate(d, delete_old=messagebox.askyesno('Move database','Move complete after you confirm.\n\nAlso delete the old copy at the previous location?', parent=win))
                db_var.set(str(S.path)); self.refresh()
                messagebox.showinfo('Database moved', f'Now using:\n{S.path}\n\nTip: don\'t open the app on two devices at once while it syncs.', parent=win)
            except Exception as e: messagebox.showerror('Move failed', str(e), parent=win)
        def use_existing_db():
            p=filedialog.askopenfilename(title='Select an existing Concur Buddy database', filetypes=[('SQLite DB','*.sqlite3 *.db'),('All files','*.*')], parent=win)
            if not p: return
            try:
                S.use_existing(p); db_var.set(str(S.path)); self.refresh()
                messagebox.showinfo('Database switched', f'Now using:\n{S.path}', parent=win)
            except Exception as e: messagebox.showerror('Switch failed', str(e), parent=win)
        dbbar.button('Move database…', move_db); dbbar.button('Use existing database…', use_existing_db)
        dbbar.button('My cards…', lambda: CardsDialog(self))
        def save():
            for k,v in vars.items(): set_local_setting(k, v.get())  # inbox_path/receipt_root are per-machine local
            for k,v in vars_db.items(): S.set_setting(k, clean_number(v.get()))  # policy numbers ride with the DB
            for k,v in org.items(): S.set_setting(k, v.get().strip())
            apply_org_settings(S)
            receipt_limit(reload=True); self.refresh()  # repaint the list against the new limit straight away
            win.destroy()
        actbar=FlowBar(frm,padding=(0,8)); actbar.grid(row=8,column=0,columnspan=3,sticky='ew')
        actbar.button('Add User', self.add_user); actbar.button('Save', save)
        fit_to_screen(win, min_w=620, min_h=300)
        return win
    def import_concur_export(self):
        """More ▾ → Import Concur Export: reconcile a report exported out of Concur with what's staged here."""
        uid=self.current_user_id()
        if not uid: messagebox.showinfo('Import Concur Export','Pick a user first.',parent=self); return
        p=filedialog.askopenfilename(title='Choose a Concur report export (.xlsx)',
                                     filetypes=[('Excel export','*.xlsx'),('All files','*.*')], parent=self)
        if not p: return
        try: ConcurImportDialog(self, p, uid, self.refresh)
        except Exception as e:
            messagebox.showerror('Import failed', f"Concur Buddy couldn't read that file:\n{e}\n\nIn Concur, export the report "
                                                  "as Excel (.xlsx) from the entries view (one row per expense), then try again.", parent=self)
    def export(self):
        p=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')])
        if not p: return
        rows=S.rows('SELECT * FROM expenses ORDER BY transaction_date DESC')
        with open(p,'w',newline='',encoding='utf-8') as f:
            w=csv.writer(f); w.writerow(rows[0].keys() if rows else ['no rows']); [w.writerow(tuple(field_text(k, r[k]) if k in MONEY_FIELDS else r[k] for k in r.keys())) for r in rows]
    def export_autofill(self):
        """Write staged expenses as JSON for the Concur Buddy Autofill browser extension.
        Exports the current selection; with nothing selected, every 'Ready to file' expense of the
        current user. Keys under concur_fields/concur_checkboxes are Concur's own field names
        (the extension matches them to data-nuiexp selectors); manual_fields is the human checklist
        (comboboxes and per-type fields the MVP doesn't auto-fill)."""
        # Selecting a report exports everything inside it (scoped_expense_ids fans the report out to its
        # expenses); selecting expenses exports just those; selecting nothing falls back to Ready-to-file.
        ids=self.scoped_expense_ids()
        rows=[S.row('SELECT * FROM expenses WHERE id=?',(i,)) for i in ids] if ids \
            else S.rows("SELECT * FROM expenses WHERE user_id=? AND status='Ready to file' ORDER BY transaction_date",(self.current_user_id(),))
        rows=[r for r in rows if r]
        if not rows:
            messagebox.showinfo('Export for Autofill','Select one or more expenses, or a report, first (or mark some "Ready to file").'); return
        total=sum(float(r['amount'] or 0) for r in rows)
        p=filedialog.asksaveasfilename(defaultextension='.json', initialfile=autofill_filename(len(rows), total),
                                       filetypes=[('JSON','*.json')], title='Export staged expenses for the autofill extension')
        if not p: return
        def us_date(iso):
            try: y,m,d=q(iso).split('-'); return f'{m}/{d}/{y}'  # Concur types dates as MM/DD/YYYY
            except Exception: return q(iso)
        def receipt_payload(path):
            """Embed the receipt file as base64 so the extension can drop it into Concur's upload
            input (verified live 2026-07-05: DataTransfer + change event uploads for real). Only
            Concur-accepted types; capped at 15 MB to keep the JSON manageable."""
            rp=resolve_attachment(q(path))
            if not rp: return None
            try:
                if not os.path.exists(rp) or os.path.getsize(rp) > 15*1024*1024: return None
                ext=Path(rp).suffix.lower()
                if ext not in ('.png','.jpg','.jpeg','.pdf','.tif','.tiff'): return None
                with open(rp,'rb') as f: return {'name': Path(rp).name, 'b64': base64.b64encode(f.read()).decode()}
            except Exception:
                return None
        out=[]
        for e in rows:
            d=dict(e)
            rec={
                'id': d['id'], 'vendor': d['vendor'],
                'expense_type_code': q(d['expense_type_code']), 'expense_type_label': q(d['expense_type_label']),
                'concur_fields': {
                    'transactionDate': us_date(d['transaction_date']), 'businessPurpose': q(d['business_purpose']),
                    'vendorName': d['vendor'], 'custom34': q(d['business_name']),
                    'transactionAmount': money_part(d['amount']), 'comment': q(d['comment'])},
                'concur_checkboxes': {'isPersonalExpense': bool(d['personal_no_reimburse']),
                                      'custom3': bool(d['missing_receipt_ack'])},
                'manual_fields': {'city': q(d['city']), 'payment_type': q(d['payment_type']),
                                  'is_vendor_invoice': bool(d['is_vendor_invoice']),
                                  'invoice_number': q(d['invoice_number']), 'attendees': q(d['attendees'])},
                'receipt': receipt_payload(d['receipt_path']),
            }
            # A receipt IS attached in Concur Buddy but its file couldn't be found/read on disk: say so
            # loudly instead of exporting a silent null (that silence once masked a deleted-duplicate
            # pointer and made the whole tool look like it had no receipt at all).
            rp_raw=q(d['receipt_path'])
            if rp_raw and rec['receipt'] is None:
                cur=resolve_attachment(rp_raw)
                if not (cur and os.path.exists(cur)):
                    _pp=_path_parts(cur or rp_raw)  # separator-agnostic: a Windows path keeps its basename
                    rec['receipt_missing']=_pp[-1] if _pp else (cur or rp_raw)
            out.append(rec)
        with open(p,'w',encoding='utf-8') as f:
            json.dump({'generated': datetime.now().isoformat(timespec='seconds'), 'app_version': APP_VERSION,
                       'expenses': out}, f, indent=2)
        self.flash_status(f'Exported {len(out)} expense(s){self._report_scope_label()} for autofill')
    def export_config(self):
        p=filedialog.asksaveasfilename(defaultextension='.json',filetypes=[('JSON','*.json')], title='Export config (users, codes, vendors — no expenses)')
        if not p: return
        config={
            # inbox_path/receipt_root are per-machine (local, not the DB) — intentionally NOT exported so a shared
            # config can't stamp one machine's folders onto another.
            'users':[r['name'] for r in S.rows('SELECT name FROM users ORDER BY name')],
            'oracle_codes':[dict(r) for r in S.rows('SELECT code,name,notes,favorite FROM oracle_codes')],
            'vendors':[dict(r) for r in S.rows('SELECT name,favorite,notes,last_code,last_label FROM vendors')],
            'expense_codes':[dict(r) for r in S.rows('SELECT code,name,tags,favorite,notes FROM expense_codes')],
            'templates':[dict(r) for r in S.rows('SELECT name,vendor,fields,is_default FROM templates')],
        }
        with open(p,'w',encoding='utf-8') as f: json.dump(config, f, indent=2)
        messagebox.showinfo('Export Config', f'Config written to:\n{p}')
    def import_config(self):
        p=filedialog.askopenfilename(filetypes=[('JSON','*.json')], title='Import config')
        if not p: return
        try:
            with open(p,encoding='utf-8') as f: config=json.load(f)
        except Exception as e: messagebox.showerror('Import failed', str(e)); return
        for k,v in (config.get('settings') or {}).items():  # legacy configs may carry these; keep them machine-local
            if k in ('inbox_path','receipt_root'): set_local_setting(k, v)
        for n in config.get('users',[]): S.execute('INSERT OR IGNORE INTO users(name) VALUES(?)',(n,))
        for r in config.get('oracle_codes',[]): S.execute('INSERT OR IGNORE INTO oracle_codes(code,name,notes,favorite) VALUES(?,?,?,?)',(r.get('code',''),r.get('name',''),r.get('notes',''),r.get('favorite',0)))
        for r in config.get('vendors',[]): S.execute('INSERT OR REPLACE INTO vendors(name,favorite,notes,last_code,last_label) VALUES(?,?,?,?,?)',(r.get('name',''),r.get('favorite',0),r.get('notes',''),r.get('last_code',''),r.get('last_label','')))
        for r in config.get('expense_codes',[]): S.execute('INSERT OR REPLACE INTO expense_codes(code,name,tags,favorite,notes) VALUES(?,?,?,?,?)',(r.get('code',''),r.get('name',''),r.get('tags',''),r.get('favorite',0),r.get('notes','')))
        for r in config.get('templates',[]): S.upsert_template(r.get('name',''), r.get('vendor',''), r.get('fields','{}'), r.get('is_default',0))
        self.refresh(); messagebox.showinfo('Import Config','Config imported.')

if __name__ == '__main__': App().mainloop()

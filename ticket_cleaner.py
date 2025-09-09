# ticket_cleaner.py
# Windows 11-style UI (customtkinter), live PDF preview, emailing via Brevo SMTP.
# Accent: #4cc2ff

import os, re, sys, io, tempfile, json
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path

from fpdf import FPDF
from PIL import Image, ImageTk
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Inches, Pt
import customtkinter as ctk   # modern rounded UI

# Email
import smtplib, ssl
from email.message import EmailMessage
from email.utils import formataddr, make_msgid

# Optional secure password storage (Windows Credential Manager / OS keychain)
try:
    import keyring
except Exception:
    keyring = None

# ---------- Branding ----------
LOGO_FILENAME = "logo.png"
AGENCY_LINES = [
    "Aff Travel Net Ltd",
    "Luton LU1 1HG",
    "United Kingdom",
    "Telephone: 01582 411404",
    "Email: afftravelnet@gmail.com",
    "www.afftravelnet.com",
]

AGENCY_EMAILS  = {"sales@afftravelnet.co.uk", "afftravelnet@gmail.com"}
AGENCY_DOMAINS = {"afftravelnet.co.uk", "travellink.co.uk"}

# ---------- UI constants ----------
ACCENT       = "#4cc2ff"
ACCENT_HOVER = "#35b5f7"

OUTLINE_L    = "#e5e7eb"
OUTLINE_D    = "#2a2d31"

CANVAS_L     = "#ffffff"
CANVAS_D     = "#101215"

# slightly-grey panels for the two large boxes (editor + preview)
PANEL_LIGHT  = "#f5f7fa"
PANEL_DARK   = CANVAS_D

# Light / Dark pairs
ENTRY_BG      = ("white", "#0F1115")
TEXT_MAIN     = ("#111111", "#E8EAED")
TEXT_SUBTLE   = ("#777777", "#B2B8BE")
BORDER_COLOR  = (OUTLINE_L, OUTLINE_D)
PANEL_BG      = (PANEL_LIGHT, PANEL_DARK)
BTN_HOVER     = ("#f4f4f4", "#1f2937")

# Grid spacing used by flight header and the 4-column meta grid
GRID_GAP = 5.0


# ---------- Email defaults (Brevo) ----------
BREVO_SMTP_DEFAULTS = {
    "host": "smtp-relay.brevo.com",
    "port": 587,                 # STARTTLS
    "use_starttls": True,
    "username": "9621b3001@smtp-brevo.com",  # your Brevo SMTP login
}
DEFAULT_FROM_EMAIL = "sales@afftravelnet.co.uk"
DEFAULT_FROM_NAME  = "Aff Travel Net Ltd"
DEFAULT_REPLY_TO   = "afftravelnet@gmail.com"

# Settings locations
def _config_dir() -> Path:
    base = os.getenv("APPDATA") or os.path.expanduser("~/.config")
    return Path(base) / "TicketCleaner"

CONFIG_FILE = _config_dir() / "settings.json"
KEYRING_SERVICE = "TicketCleaner/BrevoSMTP"

# ---------- Helpers ----------
def resource_path(rel: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return os.path.join(base, rel)

def find_logo_path() -> str | None:
    for name in [LOGO_FILENAME, "Logo.png", "logo.jpg", "logo.jpeg", "Logo.jpg", "Logo.jpeg"]:
        p = resource_path(name)
        if os.path.exists(p): return p
    try:
        for fn in os.listdir(resource_path(".")):
            lf = fn.lower()
            if lf.startswith("logo") and lf.endswith((".png",".jpg",".jpeg")):
                return resource_path(fn)
    except Exception:
        pass
    return None

def uniq_preserve(seq):
    seen=set(); out=[]
    for x in seq:
        if x not in seen:
            seen.add(x); out.append(x)
    return out

def normalize_ws(s: str) -> str:
    if s is None: return ""
    s = (
        s.replace("\u00A0"," ")
         .replace("\u2011","-").replace("\u2012","-").replace("\u2013","-").replace("\u2014","-")
         .replace("–","-").replace("—","-")
         .replace("\u200B","").replace("\u200C","").replace("\u200D","").replace("\uFEFF","")
    )
    return re.sub(r"[ \t]+", " ", s).strip()

def safe(s: str) -> str:
    if s is None: return ""
    repl = {
        "\u00A0":" ","\u2011":"-","\u2012":"-","\u2013":"-","\u2014":"-",
        "\u2026":"...","\u2018":"'", "\u2019":"'", "\u201C":'"', "\u201D":'"',
        "\u2212":"-","\u200B":"", "\u200C":"", "\u200D":"", "\uFEFF":"",
        "–":"-","—":"-","’":"'", "“":'"', "”":'"',
    }
    for k,v in repl.items(): s=s.replace(k,v)
    return s

# --------- Parsing ----------
NAME_SUFFIX = r"(?:MR|MRS|MS|MISS|MSTR|DR|PROF|SIR|LADY)"

def name_key(n: str) -> str:
    n = normalize_ws(n).upper()
    n = re.sub(rf"\b{NAME_SUFFIX}\b\s*$","",n).strip()
    n = re.sub(r"\s+"," ",n)
    return n

def parse_booking_ref(text: str) -> str:
    m=re.search(r"BOOKING\s*REF\s*:\s*([A-Z0-9]{5,8})", text, re.I)
    return m.group(1).upper() if m else ""

def parse_issue_date(text: str) -> str:
    m=re.search(r"DATE\s*:\s*([A-Z0-9 ]+)", text, re.I)
    return (m.group(1).strip() if m else "")

def format_lead_passenger(amadeus_name: str) -> str:
    s = normalize_ws(amadeus_name)
    m = re.match(rf"^\s*([A-Z][A-Z/'\-]+)\s*/\s*([A-Z0-9 .'\-]+?)\s+(?:{NAME_SUFFIX})\s*$", s, re.I)
    if m:
        last = normalize_ws(m.group(1))
        first = normalize_ws(m.group(2))
        suf_m = re.search(rf"({NAME_SUFFIX})\s*$", s, re.I)
        suffix = suf_m.group(1).upper() if suf_m else ""
        return f"{suffix} {first} {last}".strip()
    return s

# ---- Saved recipients helpers ----
EMAIL_RE = re.compile(r"[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}", re.I)

def parse_emails(s: str) -> list[str]:
    if not s: return []
    return [m.group(0).lower() for m in re.finditer(
        r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", s, flags=re.I
    )]

def get_recent_emails(settings: dict) -> list[str]:
    return settings.get("recent_emails", [])

def add_recent_emails(settings: dict, emails: list[str], max_items: int = 200) -> None:
    current = get_recent_emails(settings)
    merged = uniq_preserve([*parse_emails(",".join(emails)), *current])
    settings["recent_emails"] = merged[:max_items]

def email_attachment_name(data: dict) -> str:
    pax = (data or {}).get("passengers") or []
    if not pax:
        return f"{(data.get('booking_ref') or 'TICKET').upper()}-ETICKET.pdf"

    raw = normalize_ws(pax[0])
    m = re.match(
        rf"^\s*([A-Z][A-Z/'\-]+)\s*/\s*([A-Z0-9 .'\-]+?)\s+({NAME_SUFFIX})\s*$",
        raw, re.I
    )
    if m:
        first = normalize_ws(m.group(2)).split()[0]
        suffix = m.group(3).upper()
        return f"{suffix}-{first.upper()}-ETICKET.pdf"

    lead = format_lead_passenger(raw)
    toks = [t for t in lead.split() if t.strip()]
    if len(toks) >= 2:
        suffix = toks[0].upper()
        first  = toks[1].upper()
        return f"{suffix}-{first}-ETICKET.pdf"

    return f"{(data.get('booking_ref') or 'TICKET').upper()}-ETICKET.pdf"

def build_subject(data: dict) -> str:
    ref = (data.get("booking_ref") or "").upper()
    pax = data.get("passengers") or []
    lead = format_lead_passenger(pax[0]).upper() if pax else ""
    if lead and ref:
        return f"Electronic Ticket – {lead} - {ref}"
    if lead:
        return f"Electronic Ticket – {lead}"
    if ref:
        return f"Electronic Ticket – {ref}"
    return "Electronic Ticket"

def parse_tickets_all(text: str):
    tickets={}
    t = re.sub(
        rf"(TIC(?:KET|KETS?)\s*:\s*[A-Z0-9\/ \-]+)\s*\n\s*(FOR\s+[A-Z][A-Z\/'\-]+/[^\n]+)",
        r"\1 \2",
        text, flags=re.I
    )
    for m in re.finditer(r"^TIC(?:KET|KETS?)\s*:\s*([A-Z0-9\/ \-]+?)\s+FOR\s+(.+)$", t, re.I | re.M):
        ticket=normalize_ws(m.group(1)); pax=normalize_ws(m.group(2))
        tickets[name_key(pax)]=ticket
    return tickets

def parse_passengers(text: str):
    names=re.findall(rf"\b([A-Z][A-Z\/'\-]+/[A-Z0-9 .'\-]+ {NAME_SUFFIX})\b", text)
    return uniq_preserve([normalize_ws(n) for n in names])

DATE_TIME_RE = r"(\d{1,2}\s+[A-Z]{3}\s+\d{2}:\d{2})"

def _station_bits(line: str):
    """Parse 'CITY, CC (AIRPORT), TERMINAL X  ...  27 SEP 09:35'."""
    line=normalize_ws(line)
    city=airport=term=when=""
# --- inside _station_bits(line) ---
    m = re.search(r"^\s*([^()]+)\(([^)]+)\)", line)
    if m:
        city_raw = normalize_ws(m.group(1))
        # remove: ", XX" (country code) OR a lone trailing comma, plus any spaces
        city = re.sub(r",\s*(?:[A-Z]{2,3})?\s*$", "", city_raw)
        city = normalize_ws(city).rstrip(", ")   # <- ensure no trailing comma/space
        airport = normalize_ws(m.group(2))

    mt=re.search(r"TERMINAL\s*([0-9A-Z]+)", line, re.I)
    if mt: term=mt.group(1)
    dts=re.findall(DATE_TIME_RE, line)
    if dts: when=dts[-1]
    return city,airport,term,when

# ---------- PDF helpers ----------
def gap_after_header(pdf: FPDF, gap: float = 1.6):
    pdf.ln(gap)

def parse_flights(text: str):
    flights=[]
    blocks=re.split(r"\n\s*(?=FLIGHT\s+[A-Z0-9]{2}\s*\d{2,4}[^\n]*)", text, flags=re.I)
    for b in blocks:
        if not b.strip().upper().startswith("FLIGHT"): continue

        code     = re.search(r"FLIGHT\s+([A-Z]{2}\s*\d{2,4})", b, re.I)
        airline  = re.search(r"FLIGHT\s+[A-Z0-9 ]+\s*-\s*([^\n]+)", b, re.I)
        dow_date = re.search(r"(SUN|MON|TUE|WED|THU|FRI|SAT)\s+([0-9]{1,2}\s+[A-Z]{3,9}\s+[0-9]{4})", b, re.I)
        dep_m    = re.search(r"DEPARTURE:\s*([^\n]+)", b, re.I)
        arr_m    = re.search(r"ARRIVAL:\s*([^\n]+)",  b, re.I)
        if not (code and dep_m and arr_m): continue

        dep_city,dep_air,dep_term,dep_when=_station_bits(dep_m.group(1))
        arr_city,arr_air,arr_term,arr_when=_station_bits(arr_m.group(1))
        pnr     = re.search(r"FLIGHT\s+BOOKING\s+REF\s*:\s*([A-Z0-9\/]+)", b, re.I)
        status  = re.search(r"RESERVATION\s+CONFIRMED,\s*([^\n]+)", b, re.I)
        dur     = re.search(r"DURATION\s*:\s*([0-9]{2}:[0-9]{2})", b, re.I)
        bag     = re.search(r"BAGGAGE\s+ALLOWANCE\s*:\s*([^\n]+)", b, re.I)
        meal    = re.search(r"MEAL\s*:\s*([^\n]+)", b, re.I)
        equip   = re.search(r"EQUIPMENT\s*:\s*([^\n]+)", b, re.I)

        airline_str=""
        if airline:
            airline_full=normalize_ws(airline.group(1))
            m_date=re.search(r"(SUN|MON|TUE|WED|THU|FRI|SAT)\s+[0-9]{1,2}\s+[A-Z]{3,9}\s+[0-9]{4}$", airline_full, re.I)
            airline_str = airline_full[:m_date.start()].strip() if m_date else airline_full

        # Seats (multi-line tolerant)
        seats_by_pax={}
        seat_pat = re.compile(
            rf"SEAT\s*:\s*([A-Z0-9]+)\s*(?:[A-Z ]*?)FOR\s+"
            rf"([A-Z][A-Z\/'\-]+\/[\sA-Z0-9.'\-]+?)\s+({NAME_SUFFIX})\b",
            re.I | re.S
        )
        for sm in seat_pat.finditer(b):
            seat = normalize_ws(sm.group(1))
            pax_full = normalize_ws(f"{sm.group(2)} {sm.group(3)}")
            seats_by_pax[name_key(pax_full)] = seat

        flights.append({
            "flight": code.group(1).replace(" ",""),
            "airline": airline_str,
            "dow": (dow_date.group(1).upper() if dow_date else ""),
            "date": (dow_date.group(2) if dow_date else ""),
            "depart": {"city": dep_city, "airport": dep_air, "terminal": dep_term, "time": dep_when},
            "arrive": {"city": arr_city, "airport": arr_air, "terminal": arr_term, "time": arr_when},
            "pnr": pnr.group(1) if pnr else "",
            "statusClass": normalize_ws(status.group(1)) if status else "",
            "duration": dur.group(1) if dur else "",
            "baggage": normalize_ws(bag.group(1)) if bag else "",
            "meal": normalize_ws(meal.group(1)) if meal else "",
            "equipment": normalize_ws(equip.group(1)) if equip else "",
            "seats_by_pax": seats_by_pax,
            "status": "CONFIRMED" if re.search(r"RESERVATION\s+CONFIRMED", b, re.I) else "",
        })
    return flights

def parse_all(text: str):
    t=normalize_ws(text.replace("\t"," "))
    return {
        "booking_ref": parse_booking_ref(t),
        "issue_date": parse_issue_date(t),
        "passengers": parse_passengers(t),
        "flights": parse_flights(text),
        "tickets_map": parse_tickets_all(text),
    }

def extract_ctce_emails(raw_text: str) -> list[str]:
    t = raw_text or ""
    found_ctce: list[str] = []
    found_std: list[str]  = []
    for m in re.finditer(r"SSR\s+CTCE\b[^\n]*?\b([A-Z0-9._\-]+)//([A-Z0-9._\-]+)\b", t, flags=re.I):
        local  = m.group(1).strip(".-")
        domain = re.sub(r"/P\d+$", "", m.group(2), flags=re.I)
        email  = f"{local}@{domain}".lower()
        if re.match(r"^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$", email):
            found_ctce.append(email)
    for e in re.findall(r"\b[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}\b", t, flags=re.I):
        found_std.append(e.lower())

    def _is_agency(e: str) -> bool:
        if e in AGENCY_EMAILS: return True
        return e.split("@")[-1] in AGENCY_DOMAINS

    merged = [e for e in found_ctce if not _is_agency(e)] + \
             [e for e in found_std  if not _is_agency(e)]
    out, seen = [], set()
    for e in merged:
        if e not in seen:
            seen.add(e); out.append(e)
    return out

def slugify(s: str) -> str:
    s = safe(s).upper()
    s = re.sub(r"[^A-Z0-9]+","-",s)
    s = re.sub(r"-+","-",s).strip("-")
    return s

def suggested_filename(data, ext: str) -> str:
    pax = data.get("passengers") or []
    if pax:
        lead = format_lead_passenger(pax[0]) or pax[0]
        parts = lead.split()
        base = f"{parts[0]}-{parts[1]}-{parts[-1]}" if len(parts)>=2 else lead
    else:
        base = data.get("booking_ref") or "ITINERARY"
    slug = slugify(base) or slugify(data.get("booking_ref") or "ITINERARY")
    return f"{slug}.{ext.lstrip('.')}"

# -------- PDF (lighter headers + matching borders) --------
INK    = (28, 28, 30)
MUTED  = (110, 110, 115)
HEADING_FILL_RGB = (225, 244, 255)  # lighter fill for headings (prints nicely)
LINE   = HEADING_FILL_RGB           # borders/lines match the header fill
ACCENT_RGB = (76, 194, 255)         # accent (kept for small dividers)

class TicketPDF(FPDF):
    def header(self):
        if self.page_no()==1:
            lp=find_logo_path()
            if lp and os.path.exists(lp):
                try: self.image(lp, x=self.l_margin, y=self.t_margin-1, w=40)
                except Exception: pass
            self.set_xy(self.l_margin, self.t_margin-1)
            for i,line in enumerate(AGENCY_LINES):
                txt=safe(line)
                self.set_font("Helvetica","B" if i==0 else "",8)
                wtxt=self.get_string_width(txt)+1
                x=self.w-self.r_margin-wtxt
                y=self.get_y()
                self.set_xy(x,y); self.cell(wtxt,4.2,txt,ln=1)
            self.set_y(max(self.t_margin+18, self.get_y()+1))
        else:
            self.ln(2)
        x1=self.l_margin; x2=self.w-self.r_margin; y=self.get_y()
        self.set_draw_color(*LINE); self.set_line_width(0.25); self.line(x1,y,x2,y); self.ln(1.0)

    def footer(self):
        self.set_y(-12)
        self.set_draw_color(*LINE); self.set_line_width(0.25)
        self.line(self.l_margin, self.get_y(), self.w-self.r_margin, self.get_y())
        self.ln(1.0)
        self.set_font("Helvetica","",8); self.set_text_color(*MUTED)
        self.cell(0,6,f"Page {self.page_no()}",align="C")

def draw_rule(pdf, y_pad=1.0):
    pdf.ln(y_pad)
    x1=pdf.l_margin; x2=pdf.w-pdf.r_margin; y=pdf.get_y()
    pdf.set_draw_color(*LINE); pdf.set_line_width(0.2); pdf.line(x1,y,x2,y); pdf.ln(y_pad)

def accent_divider(pdf, top_pad=1.0, bot_pad=1.0, thickness=0.6):
    pdf.ln(top_pad)
    x1 = pdf.l_margin
    x2 = pdf.w - pdf.r_margin
    y  = pdf.get_y()
    # use same family as header fill/border but slightly thicker than rule
    pdf.set_draw_color(*LINE)
    pdf.set_line_width(thickness)
    pdf.line(x1, y, x2, y)
    pdf.ln(bot_pad)
    pdf.set_draw_color(*LINE)
    pdf.set_line_width(0.2)

def section_title(pdf, title: str):
    pdf.set_fill_color(*HEADING_FILL_RGB)
    pdf.set_text_color(*INK)
    pdf.set_font("Helvetica","B",11)
    pdf.cell(0,7,safe(title), ln=1, fill=True)
    pdf.set_text_color(*INK)
    pdf.ln(1.0)

def inline_meta_two_cols(pdf: FPDF, left_label: str, left_value: str, right_label: str, right_value: str, gap: float = 6):
    x_left = pdf.l_margin
    full_w = pdf.w - pdf.l_margin - pdf.r_margin
    col_w  = (full_w - gap) / 2
    x_right = x_left + col_w + gap
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(*INK)
    pdf.set_xy(x_left, pdf.get_y())
    pdf.cell(col_w, 5.2, safe(f"{left_label}: {left_value or '—'}"))
    pdf.set_xy(x_right, pdf.get_y())
    pdf.cell(col_w, 5.2, safe(f"{right_label}: {right_value or '—'}"), ln=1)

def flight_header(
    pdf: FPDF,
    left_text: str,
    right_text: str,
    h: float = 6.0,
    left_size: float = 9.8,
    right_size: float = 9.8,
):
    """
    Header where the right-hand date is drawn INSIDE column 4,
    aligned with the 'Baggage' column below.
    """
    # ---- compute the same grid as the 4-col block ----
    full_w = pdf.w - pdf.l_margin - pdf.r_margin
    gap    = GRID_GAP
    col_w  = (full_w - 3 * gap) / 4
    x_col4 = pdf.l_margin + 3 * (col_w + gap)   # X of column 4

    # starting Y
    y0 = pdf.get_y()

    # Right block: date inside col-4 box, right aligned within that box
    pdf.set_xy(x_col4, y0)
    pdf.set_font("Helvetica", "B", right_size)
    pdf.set_text_color(*INK)
    pdf.cell(col_w, h, safe(right_text or ""), align="R")

    # Left block: flight number/airline spans columns 1–3
    left_box_w = x_col4 - pdf.l_margin
    pdf.set_xy(pdf.l_margin, y0)
    pdf.set_font("Helvetica", "B", left_size)
    pdf.set_text_color(*INK)
    pdf.multi_cell(left_box_w, h, safe(left_text))

    # Advance Y to the taller of the two sides
    pdf.set_y(max(y0 + h, pdf.get_y()))





def draw_passenger_names(pdf: FPDF, pax_list: list[str], per_col: int = 5, gap: float = 8.0):
    if not pax_list:
        pdf.set_text_color(*MUTED)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(0, 5, "No passengers found.", ln=1)
        pdf.set_text_color(*INK)
        return

    section_title(pdf, "Passenger Name(s)")

    full_w = pdf.w - pdf.l_margin - pdf.r_margin
    col_w  = (full_w - gap) / 2
    x_left = pdf.l_margin
    x_right = x_left + col_w + gap

    left_items = pax_list[:per_col]
    right_items = pax_list[per_col:]

    pdf.set_font("Helvetica", "", 9.2)
    pdf.set_text_color(*INK)

    y_start = pdf.get_y()
    y_left = y_start
    for idx, name in enumerate(left_items, start=1):
        pdf.set_xy(x_left, y_left)
        pdf.cell(col_w, 5.5, safe(f"{idx}. {name}"), ln=0)
        y_left += 5.6

    y_right = y_start
    for j, name in enumerate(right_items, start=per_col+1):
        pdf.set_xy(x_right, y_right)
        pdf.cell(col_w, 5.5, safe(f"{j}. {name}"), ln=0)
        y_right += 5.6

    bottom = max(y_left, y_right)
    pdf.set_y(bottom + 2)  # precise, no extra big gap

def flight_meta_four_cols(pdf: FPDF, f: dict, top_pad: float = 1.2):
    pdf.ln(top_pad)
    dep = f["depart"]; arr = f["arrive"]

    def term(st): return st.get('terminal') or "—"
    def val(s):  return s or "—"

    # --- compute widths up-front so we can measure fit ---
    full_w = pdf.w - pdf.l_margin - pdf.r_margin
    gap    = GRID_GAP
    col_w  = (full_w - 3 * gap) / 4

    def airport_value(st):
        """Return 'CITY (AIRPORT)' on one line if it fits; otherwise split to two lines."""
        city = normalize_ws((st.get("city") or "").rstrip(", "))
        air  = normalize_ws(st.get("airport") or "")
        one  = f"{city} ({air})"

        # measure in the same font used for the VALUE (bold 8.4)
        pdf.set_font("Helvetica", "B", 8.4)
        if pdf.get_string_width(one) <= col_w - 1:   # small safety margin
            return one
        return f"{city}\n({air})"

    rows = [
        [("Departure Airport", airport_value(dep)), ("Terminal", term(dep)),
         ("Departure Time", val(dep.get("time"))), ("Baggage", val(f.get("baggage")))],
        [("Arrival Airport",   airport_value(arr)), ("Terminal", term(arr)),
         ("Arrival Time",   val(arr.get("time"))), ("Meal",     val(f.get("meal")))],
        [("Equipment", val(f.get("equipment"))), ("Duration", val(f.get("duration"))),
         ("Flight PNR", val(f.get("pnr"))), ("Status", val(f.get("status")))],
    ]

    x1 = pdf.l_margin
    for row in rows:
        y0 = round(pdf.get_y(), 2)
        x = x1
        max_y = y0
        for label, value in row:
            pdf.set_xy(x, y0)
            pdf.set_font("Helvetica", "", 7.8); pdf.set_text_color(*MUTED)
            pdf.multi_cell(col_w, 3.8, safe(label))
            vy = pdf.get_y() - 0.3
            pdf.set_xy(x, vy)
            pdf.set_font("Helvetica", "B", 8.4); pdf.set_text_color(*INK)
            pdf.multi_cell(col_w, 4.0, safe(value))
            max_y = max(max_y, pdf.get_y())
            x += col_w + gap
        pdf.set_y(max_y + 0.8)


def draw_tickets_list(pdf: FPDF, pax_list, tickets_map, flights):
    def seat_summary(nk: str) -> str:
        bits=[]
        for idx,f in enumerate(flights, start=1):
            s = f.get("seats_by_pax",{}).get(nk)
            if s: bits.append(f"{idx}. {s}")
        return "  ·  ".join(bits)

    rows = len(pax_list)
    est = 7 + (rows*6.0) + 3
    avail = pdf.h - pdf.b_margin - pdf.get_y()
    if est > avail: pdf.add_page()

    section_title(pdf, "Flight Ticket(s)")

    full_w = pdf.w - pdf.l_margin - pdf.r_margin
    num_w  = 8
    pax_w  = max(80, full_w * 0.48)   # was ~0.35 → gives names more space
    tix_w  = max(60, full_w * 0.32)   # keep tickets readable
    seat_w = full_w - (num_w + pax_w + tix_w)

    pdf.set_font("Helvetica","B",8.6); pdf.set_text_color(60,60,65)
    pdf.cell(num_w, 6, "#")
    pdf.cell(pax_w, 6, "Passenger")
    pdf.cell(tix_w, 6, "Ticket")
    pdf.cell(seat_w, 6, "Seats", ln=1)
    x1=pdf.l_margin; x2=pdf.w-pdf.r_margin
    pdf.set_draw_color(*LINE); pdf.set_line_width(0.2); pdf.line(x1, pdf.get_y(), x2, pdf.get_y())

    pdf.set_font("Helvetica","",8.8); pdf.set_text_color(*INK)
    def maybe_new_page_for_row():
        if pdf.get_y() + 6.4 > pdf.h - pdf.b_margin:
            pdf.add_page()
            section_title(pdf, "Flight Ticket(s)")
            pdf.set_font("Helvetica","B",8.6); pdf.set_text_color(60,60,65)
            pdf.cell(num_w, 6, "#"); pdf.cell(pax_w, 6, "Passenger")
            pdf.cell(tix_w, 6, "Ticket"); pdf.cell(seat_w, 6, "Seats", ln=1)
            pdf.set_draw_color(*LINE); pdf.set_line_width(0.2)
            pdf.line(x1, pdf.get_y(), x2, pdf.get_y())
            pdf.set_font("Helvetica","",8.8); pdf.set_text_color(*INK)

    for idx, p in enumerate(pax_list, start=1):
        maybe_new_page_for_row()
        nk = name_key(p)
        tix = tickets_map.get(nk, "")
        seats = seat_summary(nk)
        pdf.cell(num_w, 6.0, str(idx))
        pdf.cell(pax_w, 6.0, safe(p))
        pdf.cell(tix_w, 6.0, safe(tix))
        pdf.cell(seat_w, 6.0, safe(seats), ln=1)
        pdf.set_draw_color(*LINE); pdf.set_line_width(0.2)
        pdf.line(x1, pdf.get_y(), x2, pdf.get_y())

def generate_pdf_bytes(data: dict) -> bytes:
    pdf = TicketPDF(orientation="P", unit="mm", format="A4")
    pdf.set_left_margin(12); pdf.set_right_margin(12); pdf.set_top_margin(10)
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pax = data.get("passengers") or []

    # Title
    section_title(pdf, "Electronic Ticket")

    # Meta (single-line, two columns)
    inline_meta_two_cols(
        pdf,
        "Ticket Issue Date", data.get("issue_date", ""),
        "Booking Ref",       data.get("booking_ref", ""),
    )

    draw_rule(pdf, 0.8)

    # Passenger names (two columns, exactly measured bottom)
    draw_passenger_names(pdf, pax, per_col=5)

    draw_rule(pdf, 0.8)

    # Flights
    section_title(pdf, "Flight Information")
    flights = data.get("flights", [])
    if flights:
        for i, f in enumerate(flights, 1):
            left  = f"{i}. {f['flight']}  ·  {f.get('airline','')}"
            right = f"{f.get('dow','')} {f.get('date','')}".strip()
            flight_header(pdf, left, right)  # uses GRID_GAP internally
            flight_meta_four_cols(pdf, f, top_pad=1.0)
            if i != len(flights):
                accent_divider(pdf, top_pad=0.6, bot_pad=0.6, thickness=0.6)
    else:
        pdf.set_text_color(*MUTED); pdf.cell(0,5,safe("No flights found."), ln=1)
        pdf.set_text_color(*INK)

    draw_rule(pdf, 0.8)

    # Tickets
    draw_tickets_list(pdf, pax, data.get("tickets_map",{}) or {}, flights)

    return pdf.output(dest="S").encode("latin-1")

def save_pdf(data, out_path:str):
    with open(out_path,"wb") as f: f.write(generate_pdf_bytes(data))

def save_docx(data, out_path:str):
    doc=Document()
    head=doc.sections[0].header; p=head.paragraphs[0]; run=p.add_run()
    lp=find_logo_path()
    if lp and os.path.exists(lp):
        try: run.add_picture(lp, width=Inches(1.4))
        except Exception: pass
    p.add_run("\t")
    for i,line in enumerate(AGENCY_LINES):
        r=p.add_run(line+"\n"); 
        if i==0: r.bold=True
        r.font.size=Pt(9)

    title=doc.add_paragraph(); t=title.add_run("Electronic Ticket"); t.bold=True; t.font.size=Pt(14)

    pax=data.get("passengers") or []; flights=data.get("flights",[])

    meta_tbl = doc.add_table(rows=1, cols=2)
    meta_tbl.autofit = True
    c1 = meta_tbl.rows[0].cells[0].paragraphs[0]
    c1.add_run("Ticket Issue Date: ").bold = True
    c1.add_run(data.get("issue_date",""))
    c2 = meta_tbl.rows[0].cells[1].paragraphs[0]
    c2.add_run("Booking Ref: ").bold = True
    c2.add_run(data.get("booking_ref",""))

    doc.add_heading("Passenger Name(s)", level=2)
    names_tbl = doc.add_table(rows=1, cols=2)
    names_tbl.autofit = True
    left_par = names_tbl.rows[0].cells[0].paragraphs[0]
    right_par = names_tbl.rows[0].cells[1].paragraphs[0]
    left_items = pax[:5]
    right_items = pax[5:]
    for i, name in enumerate(left_items, start=1):
        left_par.add_run(f"{i}. {name}\n")
    for j, name in enumerate(right_items, start=6):
        right_par.add_run(f"{j}. {name}\n")

    doc.add_heading("Flight Information", level=2)
    for i,f in enumerate(flights,1):
        h=doc.add_paragraph().add_run(f"{i}. {f['flight']} · {f.get('airline','')}    {f.get('dow','')} {f.get('date','')}")
        h.bold=True

        dep=f["depart"]; arr=f["arrive"]
        def airport(st): return f"{st['city']} ({st['airport']})"

        tbl = doc.add_table(rows=3, cols=4)
        # Row 1
        tbl.rows[0].cells[0].paragraphs[0].add_run("Departure Airport: ").bold = True
        tbl.rows[0].cells[0].paragraphs[0].add_run(airport(dep))
        tbl.rows[0].cells[1].paragraphs[0].add_run("Terminal: ").bold = True
        tbl.rows[0].cells[1].paragraphs[0].add_run(dep.get('terminal') or "—")
        tbl.rows[0].cells[2].paragraphs[0].add_run("Departure Time: ").bold = True
        tbl.rows[0].cells[2].paragraphs[0].add_run(dep.get('time') or "—")
        tbl.rows[0].cells[3].paragraphs[0].add_run("Baggage: ").bold = True
        tbl.rows[0].cells[3].paragraphs[0].add_run(f.get('baggage') or "—")
        # Row 2
        tbl.rows[1].cells[0].paragraphs[0].add_run("Arrival Airport: ").bold = True
        tbl.rows[1].cells[0].paragraphs[0].add_run(airport(arr))
        tbl.rows[1].cells[1].paragraphs[0].add_run("Terminal: ").bold = True
        tbl.rows[1].cells[1].paragraphs[0].add_run(arr.get('terminal') or "—")
        tbl.rows[1].cells[2].paragraphs[0].add_run("Arrival Time: ").bold = True
        tbl.rows[1].cells[2].paragraphs[0].add_run(arr.get('time') or "—")
        tbl.rows[1].cells[3].paragraphs[0].add_run("Meal: ").bold = True
        tbl.rows[1].cells[3].paragraphs[0].add_run(f.get('meal') or "—")
        # Row 3
        tbl.rows[2].cells[0].paragraphs[0].add_run("Equipment: ").bold = True
        tbl.rows[2].cells[0].paragraphs[0].add_run(f.get('equipment') or "—")
        tbl.rows[2].cells[1].paragraphs[0].add_run("Duration: ").bold = True
        tbl.rows[2].cells[1].paragraphs[0].add_run(f.get('duration') or "—")
        tbl.rows[2].cells[2].paragraphs[0].add_run("Flight PNR: ").bold = True
        tbl.rows[2].cells[2].paragraphs[0].add_run(f.get('pnr') or "—")
        tbl.rows[2].cells[3].paragraphs[0].add_run("Status: ").bold = True
        tbl.rows[2].cells[3].paragraphs[0].add_run(f.get('status') or "—")

    doc.add_heading("Flight Ticket(s)", level=2)
    tmap=data.get("tickets_map",{}) or {}
    def seats_for(nk):
        bits=[]
        for idx,f in enumerate(flights,1):
            s=f.get("seats_by_pax",{}).get(nk)
            if s: bits.append(f"{idx}. {s}")
        return " · ".join(bits)
    for idx, p in enumerate(pax,1):
        nk=name_key(p)
        doc.add_paragraph(f"{idx}. {p}")
        doc.add_paragraph(f"   Ticket: {tmap.get(nk,'')}")
        doc.add_paragraph(f"   Seats:  {seats_for(nk)}")

    doc.save(out_path)

# ---------- settings & keyring ----------
def load_settings() -> dict:
    try:
        if CONFIG_FILE.exists():
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}

def save_settings(d: dict):
    try:
        _config_dir().mkdir(parents=True, exist_ok=True)
        CONFIG_FILE.write_text(json.dumps(d, indent=2), encoding="utf-8")
    except Exception:
        pass

def get_saved_password(username: str) -> str:
    if not (keyring and username):
        return ""
    try:
        return keyring.get_password(KEYRING_SERVICE, username) or ""
    except Exception:
        return ""

def set_saved_password(username: str, password: str | None):
    if not keyring or not username:
        return
    try:
        if password:
            keyring.set_password(KEYRING_SERVICE, username, password)
        else:
            try:
                keyring.delete_password(KEYRING_SERVICE, username)
            except Exception:
                pass
    except Exception:
        pass

def _render_html_email(subject: str, body_text: str) -> str:
    import html
    safe_body = "<br>".join(html.escape(body_text).splitlines())
    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>{html.escape(subject)}</title></head>
<body style="margin:0;padding:0;background:#f5f7fa;font:14px/1.5 -apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#111">
  <table width="100%" cellpadding="0" cellspacing="0" role="presentation">
    <tr><td align="center" style="padding:28px 16px">
      <table width="640" cellpadding="0" cellspacing="0" role="presentation" style="max-width:640px;background:#fff;border:1px solid rgb(225,244,255);border-radius:12px;overflow:hidden">
        <tr><td style="background:#4cc2ff;color:#fff;padding:14px 18px;font-weight:700;font-size:16px">
          Aff Travel Net Ltd – Electronic Ticket
        </td></tr>
        <tr><td style="padding:18px">
          <div style="white-space:normal">{safe_body}</div>
          <p style="margin-top:18px;color:#444">PDF e-ticket is attached.</p>
        </td></tr>
        <tr><td style="padding:14px 18px;color:#718096;font-size:12px;border-top:1px solid #f1f3f6">
          Aff Travel Net Ltd • Luton LU1 1HG • United Kingdom
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>"""

# ---------- Email autocomplete ----------
class AutoEmailSuggest:
    def __init__(self, dlg: tk.Toplevel, entry: ctk.CTkEntry, var: tk.StringVar, source_fn):
        self.dlg, self.entry, self.var, self.source_fn = dlg, entry, var, source_fn
        self.win = None
        self.lb = None
        self.matches = []
        self._bind()
        self._suppress_hide = False


    def _bind(self):
        e = self.entry
        e.bind("<KeyRelease>", self._on_key, add="+")
        e.bind("<FocusOut>", self._on_focus_out, add="+")
        e.bind("<Down>", self._focus_list, add="+")
        e.bind("<Alt-Down>", lambda _e: self.show_all(), add="+")
        e.bind("<Escape>", lambda _e: self.hide(), add="+")

    def _on_focus_out(self, _e=None):
        # If we're intentionally opening the popup (e.g., via ▼), don't hide now.
        if getattr(self, "_suppress_hide", False):
            return
        # Don't hide if focus moved into the popup itself
        try:
            focus = self.dlg.focus_get()
            if self.win and focus and (focus == self.lb or str(focus).startswith(str(self.win))):
                return
        except Exception:
            pass
        self.hide()

    def _focus_list(self, _e=None):
        if self.lb and self.win and self.win.winfo_ismapped():
            self.lb.focus_set()
            if self.lb.size() > 0:
                self.lb.selection_clear(0, "end")
                self.lb.selection_set(0)
                self.lb.activate(0)

    def _on_key(self, event=None):
        val = self.var.get()
        frag = val.split(",")[-1].strip().lower()
        src = self.source_fn() or []
        self.matches = [s for s in src if frag and frag in s.lower()]
        if self.matches:
            self._show()
        else:
            self.hide()

    def _ensure_popup(self):
        if self.win and self.lb: return
        self.win = tk.Toplevel(self.dlg)
        self.win.overrideredirect(True)
        self.win.attributes("-topmost", True)
        self.win.bind("<FocusOut>", lambda _e: self.hide(), add="+")
        self.lb = tk.Listbox(self.win, height=8, activestyle="none", selectmode="browse", exportselection=False)
        try: self.lb.configure(selectbackground="#E6F4FF", selectforeground="#111111")
        except Exception: pass
        self.lb.pack(fill="both", expand=True)
        self.lb.bind("<Button-1>", self._click_select)   # ensure row selects on click
        self.lb.bind("<Return>", self._commit)
        self.lb.bind("<Double-1>", self._commit)
        self.lb.bind("<ButtonRelease-1>", self._commit)
        self.lb.bind("<Escape>", lambda _e: self.hide())
        self.lb.bind("<Motion>", self._hover_select)
        self.lb.bind("<Leave>", lambda _e: self.lb.selection_clear(0, "end"))



    def _hover_select(self, event):
        if not self.lb.size(): return
        idx = self.lb.nearest(event.y)
        if 0 <= idx < self.lb.size():
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(idx)
            self.lb.activate(idx)
   
    def _click_select(self, event):
        """Ensure the row under the mouse becomes the active selection on click."""
        if not self.lb or not self.lb.size():
            return
        idx = self.lb.nearest(event.y)
        if 0 <= idx < self.lb.size():
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(idx)
            self.lb.activate(idx)


    def _place_below_entry(self):
        x = self.entry.winfo_rootx()
        y = self.entry.winfo_rooty() + self.entry.winfo_height()
        w = self.entry.winfo_width()
        h = min(8, len(self.matches)) * 22 + 4
        self.win.geometry(f"{w}x{h}+{x}+{y}")

    def _show(self):
        self._ensure_popup()
        self.lb.delete(0, "end")
        for m in self.matches: self.lb.insert("end", m)
        self._place_below_entry()
        self.win.deiconify()
        self.win.lift()
        self.lb.focus_set()
        if self.lb.size() > 0:
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(0)
            self.lb.activate(0)

    def show_all(self):
        self._suppress_hide = True            # <-- prevent FocusOut from hiding
        try:
            src = self.source_fn() or []
            self.matches = list(src)
            if not self.matches:
                self.hide()
                return
            self._ensure_popup()
            self.lb.delete(0, "end")
            for m in self.matches:
                self.lb.insert("end", m)
            self._place_below_entry()
            self.win.deiconify()
            self.win.lift()
            self.lb.focus_set()
            if self.lb.size() > 0:
                self.lb.selection_clear(0, "end")
                self.lb.selection_set(0)
                self.lb.activate(0)
        finally:
            # allow normal hide behavior shortly after the popup is shown
            self.dlg.after(120, lambda: setattr(self, "_suppress_hide", False))

    def _commit(self, event=None):
        if not self.lb or self.lb.size() == 0:
            return

        # prefer current selection
        sel = self.lb.curselection()
        if sel:
            idx = sel[0]
        else:
            # fall back to the row under the mouse when called from a click
            idx = None
            if event is not None and hasattr(event, "y"):
                try:
                    idx = self.lb.nearest(event.y)
                except Exception:
                    idx = None
            if idx is None or not (0 <= idx < self.lb.size()):
                return

        chosen = self.lb.get(idx)

        current = self.var.get()
        tokens = [t.strip() for t in current.split(",")]

        if len(tokens) >= 2:
            earlier = [t for t in tokens[:-1] if t]
            new_val = ", ".join(uniq_preserve([*earlier, chosen]))
        else:
            new_val = chosen

        self.var.set(new_val)
        try:
            self.entry.icursor("end")
            self.entry.focus_set()
        except Exception:
            pass
        self.hide()


    def hide(self):
        if self.win:
            try: self.win.withdraw()
            except Exception: pass

# --------------- Modern GUI (CustomTkinter) ---------------
class App(ctk.CTkFrame):
    def __init__(self, master: ctk.CTk):
        super().__init__(master, corner_radius=0, fg_color="white")
        self.pack(fill="both", expand=True)

        # appearance
        ctk.set_appearance_mode("Light")
        ctk.set_default_color_theme("blue")
        master.title("Amadeus Ticket → PDF/Word (TicketCleaner)")
        master.geometry("1440x900")
        master.minsize(1120, 700)
        master.configure(fg_color="white")

        # ---- layout grid ----
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=3)
        self.grid_columnconfigure(1, weight=5)

        # ---------- LEFT column ----------
        self.left = ctk.CTkFrame(self, corner_radius=12, fg_color=PANEL_LIGHT)
        self.left.grid(row=0, column=0, sticky="nsew", padx=(12, 6), pady=12)
        self.left.grid_rowconfigure(2, weight=1)
        self.left.grid_columnconfigure(0, weight=1)

        self.hdr_left = ctk.CTkLabel(
            self.left, text="Paste raw e-ticket text", anchor="w",
            font=ctk.CTkFont(size=12, weight="bold"), text_color="#111111"
        )
        self.hdr_left.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))

        self.tools = ctk.CTkFrame(self.left, fg_color=PANEL_LIGHT)
        self.tools.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))
        for i in range(7): self.tools.grid_columnconfigure(i, weight=0)
        self.tools.grid_columnconfigure(7, weight=1)

        primary_btn = dict(fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white", height=32)
        ctk.CTkButton(self.tools, text="Save as PDF", command=self.on_save_pdf, width=130, **primary_btn).grid(row=0, column=0, padx=(0, 8))
        ctk.CTkButton(self.tools, text="Save as Word", command=self.on_save_docx, width=130, **primary_btn).grid(row=0, column=1, padx=(0, 8))
        ctk.CTkButton(self.tools, text="Send Email", command=self.on_email, width=110, **primary_btn).grid(row=0, column=2, padx=(0, 8))

        outline_btn = dict(fg_color=PANEL_LIGHT, hover_color="#f4f4f4", text_color="#111111", border_width=1, border_color=OUTLINE_L, height=32)
        ctk.CTkButton(self.tools, text="Paste", command=self.on_paste, width=110, **outline_btn).grid(row=0, column=3, padx=(8, 0))
        ctk.CTkButton(self.tools, text="Clear", command=self.on_clear, width=110, **outline_btn).grid(row=0, column=4, padx=(8, 0))

        self.dark_var = tk.BooleanVar(value=False)
        self.dark_switch = ctk.CTkSwitch(self.tools, text="Dark mode", variable=self.dark_var, command=self.toggle_dark, text_color="#444444")
        self.dark_switch.grid(row=0, column=7, sticky="e")

        self.text = ctk.CTkTextbox(self.left, wrap="word", font=("Consolas", 11), fg_color="white", text_color="#111111", border_color=OUTLINE_L, border_width=1)
        self.text.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.text.bind("<KeyRelease>",  self._on_text_change)
        self.text.bind("<<Paste>>",     self._on_text_change)
        self.text.bind("<Control-v>",   self._on_text_change)
        self.text.bind("<FocusOut>",    self._on_text_change)

        # ---------- RIGHT column ----------
        self.right = ctk.CTkFrame(self, corner_radius=12, fg_color=PANEL_LIGHT)
        self.right.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)
        self.right.grid_rowconfigure(2, weight=1)
        self.right.grid_columnconfigure(0, weight=1)

        self.hdr_right = ctk.CTkLabel(self.right, text="PDF Preview", anchor="w", font=ctk.CTkFont(size=12, weight="bold"), text_color="#111111")
        self.hdr_right.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))

        self.r_tools = ctk.CTkFrame(self.right, fg_color=PANEL_LIGHT)
        self.r_tools.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))
        for i in range(8): self.r_tools.grid_columnconfigure(i, weight=0)
        self.r_tools.grid_columnconfigure(8, weight=1)

        outline_btn_r = dict(fg_color=PANEL_LIGHT, hover_color="#f4f4f4", text_color="#111111", border_width=1, border_color=OUTLINE_L, height=32)
        self.prev_btn = ctk.CTkButton(self.r_tools, text="◀ Prev", width=84, command=self.prev_page, **outline_btn_r); self.prev_btn.grid(row=0, column=0, padx=(0, 6))
        self.page_lbl = ctk.CTkLabel(self.r_tools, text="Page 0 / 0", text_color="#444444"); self.page_lbl.grid(row=0, column=1, padx=6)
        self.next_btn = ctk.CTkButton(self.r_tools, text="Next ▶", width=84, command=self.next_page, **outline_btn_r); self.next_btn.grid(row=0, column=2, padx=(6, 12))
        self.prev_btn.configure(state="disabled"); self.next_btn.configure(state="disabled")
        ctk.CTkButton(self.r_tools, text="Zoom −", width=84, command=lambda: self.change_zoom(0.9), **outline_btn_r).grid(row=0, column=3, padx=(0, 6))
        ctk.CTkButton(self.r_tools, text="Zoom +", width=84, command=lambda: self.change_zoom(1.1), **outline_btn_r).grid(row=0, column=4, padx=(0, 6))
        ctk.CTkButton(self.r_tools, text="Open in PDF viewer", width=170, fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white", command=self.open_in_viewer).grid(row=0, column=8, sticky="e")

        self.canvas_wrap = ctk.CTkFrame(self.right, corner_radius=10, fg_color=PANEL_LIGHT)
        self.canvas_wrap.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self.canvas_wrap.grid_rowconfigure(0, weight=1)
        self.canvas_wrap.grid_columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(self.canvas_wrap, bg=CANVAS_L, highlightthickness=1, highlightbackground=OUTLINE_L)
        self.vbar = tk.Scrollbar(self.canvas_wrap, orient="vertical", command=self.canvas.yview)
        self.hbar = tk.Scrollbar(self.canvas_wrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=self.vbar.set, xscrollcommand=self.hbar.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vbar.grid(row=0, column=1, sticky="ns")
        self.hbar.grid(row=1, column=0, sticky="ew")
        self.canvas.bind("<Configure>", lambda e: self.update_preview_view())

        # state
        self.preview_images = []
        self.tk_image = None
        self.curr_page = 0
        self.preview_pdf_bytes = None
        self.preview_pdf_path = None
        self.zoom = 1.0
        self._preview_after = None

        self.settings = load_settings()
        self.after(200, self.schedule_preview)

    # theming
    def toggle_dark(self):
        dark = self.dark_var.get()
        ctk.set_appearance_mode("Dark" if dark else "Light")
        panel_bg = PANEL_DARK if dark else PANEL_LIGHT
        outline  = OUTLINE_D if dark else OUTLINE_L
        text_col = "#E8EAED" if dark else "#111111"
        sub_text = "#AAB0B6" if dark else "#444444"
        hover_bg = "#1f2937"  if dark else "#f4f4f4"
        for w in (self, self.left, self.tools, self.right, self.r_tools, self.canvas_wrap):
            try: w.configure(fg_color=panel_bg)
            except Exception: pass
        self.text.configure(fg_color=("black" if dark else "white"), text_color=text_col, border_color=outline)
        self.canvas.configure(bg=(CANVAS_D if dark else CANVAS_L), highlightbackground=outline)
        for b in (self.prev_btn, self.next_btn):
            b.configure(fg_color=panel_bg, text_color=text_col, border_color=outline, hover_color=hover_bg)
        self.page_lbl.configure(text_color=sub_text)

    # live preview
    def _on_text_change(self, *_): self.schedule_preview(400)
    def schedule_preview(self, delay_ms=500):
        prev_id = getattr(self, "_preview_after", None)
        if prev_id:
            try: self.after_cancel(prev_id)
            except Exception: pass
        self._preview_after = self.after(delay_ms, self.on_preview)

    # helpers
    def get_data(self):
        raw = self.text.get("1.0", "end-1c")
        if not raw.strip(): return None
        return parse_all(raw)

    def update_preview_view(self):
        if not self.preview_images:
            self.canvas.delete("all")
            self.page_lbl.configure(text="Page 0 / 0")
            self.prev_btn.configure(state="disabled")
            self.next_btn.configure(state="disabled")
            return
        self.curr_page = max(0, min(self.curr_page, len(self.preview_images) - 1))
        img = self.preview_images[self.curr_page]
        cw = max(50, self.canvas.winfo_width() - 20)
        ch = max(50, self.canvas.winfo_height() - 20)
        fit = min(cw / img.width, ch / img.height)
        scale = max(0.2, fit * self.zoom)
        w = int(img.width * scale)
        h = int(img.height * scale)
        shown = img.resize((w, h), Image.LANCZOS)
        self.tk_image = ImageTk.PhotoImage(shown)
        self.canvas.delete("all")
        self.canvas.create_image(10, 10, image=self.tk_image, anchor="nw")
        self.canvas.config(scrollregion=(0, 0, w + 20, h + 20))
        self.page_lbl.configure(text=f"Page {self.curr_page+1} / {len(self.preview_images)}")
        self.prev_btn.configure(state=("normal" if self.curr_page > 0 else "disabled"))
        self.next_btn.configure(state=("normal" if self.curr_page < len(self.preview_images) - 1 else "disabled"))

    def change_zoom(self, factor):
        self.zoom = max(0.3, min(3.0, self.zoom * factor))
        self.update_preview_view()

    def prev_page(self):
        if self.curr_page > 0:
            self.curr_page -= 1
            self.update_preview_view()

    def next_page(self):
        if self.curr_page < len(self.preview_images) - 1:
            self.curr_page += 1
            self.update_preview_view()

    def on_clear(self):
        self.text.delete("1.0", "end-1c")
        self.schedule_preview(100)

    def on_paste(self):
        try: clip = self.clipboard_get()
        except tk.TclError: clip = ""
        if clip:
            self.text.delete("1.0", "end-1c")
            self.text.insert("1.0", clip)
            self.schedule_preview(100)

    def on_preview(self):
        data = self.get_data()
        if not data:
            self.preview_images = []
            self.update_preview_view()
            return
        try:
            self.preview_pdf_bytes = generate_pdf_bytes(data)
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
            tmp.write(self.preview_pdf_bytes); tmp.flush(); tmp.close()
            self.preview_pdf_path = tmp.name
        except Exception as e:
            messagebox.showerror("Preview error", f"Couldn't render PDF:\n{e}")
            return
        try:
            self.preview_images = []
            doc = fitz.open(stream=self.preview_pdf_bytes, filetype="pdf")
            mat = fitz.Matrix(3, 3)
            for page in doc:
                pix = page.get_pixmap(matrix=mat)
                mode = "RGBA" if pix.alpha else "RGB"
                img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
                if mode == "RGBA": img = img.convert("RGB")
                self.preview_images.append(img)
            self.curr_page = 0
            self.zoom = 1.0
            self.update_preview_view()
        except Exception as e:
            messagebox.showerror("Preview render error", f"Couldn't display PDF:\n{e}")

    def open_in_viewer(self):
        if not self.preview_pdf_path or not os.path.exists(self.preview_pdf_path):
            messagebox.showinfo("Open PDF", "No preview yet."); return
        try:
            if sys.platform.startswith("win"): os.startfile(self.preview_pdf_path)
            elif sys.platform == "darwin": os.system(f'open "{self.preview_pdf_path}"')
            else: os.system(f'xdg-open "{self.preview_pdf_path}"')
        except Exception as e:
            messagebox.showerror("Open PDF", f"Couldn't open PDF:\n{e}")

    def ensure_preview_pdf(self) -> str:
        data = self.get_data()
        if not data: raise RuntimeError("No e-ticket text to email.")
        if not getattr(self, "preview_pdf_bytes", None):
            self.preview_pdf_bytes = generate_pdf_bytes(data)
        if not getattr(self, "preview_pdf_path", None) or not os.path.exists(self.preview_pdf_path):
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
            tmp.write(self.preview_pdf_bytes); tmp.flush(); tmp.close()
            self.preview_pdf_path = tmp.name
        return self.preview_pdf_path

    # ------- Email -------
    def on_email(self):
        try:
            pdf_path = self.ensure_preview_pdf()
        except Exception as e:
            messagebox.showerror("Email", f"Couldn't prepare PDF:\n{e}")
            return
        self._email_via_smtp_dialog(pdf_path)

    def _email_via_smtp_dialog(self, pdf_path: str):
        """
        Tabbed email window with persistence:
        - 'Customer' tab: To / Cc / Bcc
        - 'Content'  tab: Subject / Body / From name / From email / Reply-To
        - 'SMTP'     tab: Host / Port / Username / Password / STARTTLS
        Remembers everything (JSON) and stores password securely in OS keychain,
        BUT does not remember subject/body (they are rebuilt each time).
        """

        # ---- gather dynamic defaults ----
        raw_all_text = self.text.get("1.0", "end-1c")
        auto_to_list = extract_ctce_emails(raw_all_text)

        # Load last prefs (but not subject/body)
        s = (self.settings.get("email_prefs") or {})
        last_to      = s.get("to", "")
        last_cc      = s.get("cc", "")
        last_bcc     = s.get("bcc", "")
        last_from_nm = s.get("from_name", DEFAULT_FROM_NAME)
        last_from    = s.get("from_email", DEFAULT_FROM_EMAIL)
        last_reply   = s.get("reply_to", DEFAULT_REPLY_TO)
        last_host    = s.get("host", BREVO_SMTP_DEFAULTS["host"])
        last_port    = s.get("port", BREVO_SMTP_DEFAULTS["port"])
        last_user    = s.get("username", BREVO_SMTP_DEFAULTS["username"])
        last_tls     = s.get("use_starttls", BREVO_SMTP_DEFAULTS["use_starttls"])

        data = self.get_data() or {}
        default_subject = build_subject(data)
        default_body = (
            "Dear customer,\n\n"
            "Please find your electronic ticket attached.\n\n"
            "If you have any questions, just reply to this email.\n\n"
            "Best regards,\nAff Travel Net Ltd"
        )

        # ---- dialog & tabs (create BEFORE adding tab widgets) ----
        dlg = ctk.CTkToplevel(self)
        dlg.title("Send email (SMTP – Brevo)")
        dlg.geometry("760x700")
        dlg.grab_set()
        dlg.grid_rowconfigure(0, weight=1)
        dlg.grid_columnconfigure(0, weight=1)

        tabs = ctk.CTkTabview(
            dlg, width=720, height=560,
            segmented_button_selected_color=ACCENT,
            segmented_button_selected_hover_color=ACCENT_HOVER
        )
        tabs.grid(row=0, column=0, sticky="nsew", padx=12, pady=(12, 0))

        tab_customer = tabs.add("Customer")
        tab_content  = tabs.add("Content")
        tab_smtp     = tabs.add("SMTP")

        # ---------------- Customer tab ----------------
        tab_customer.grid_columnconfigure(0, weight=0)  # labels
        tab_customer.grid_columnconfigure(1, weight=1)  # entry stretches
        tab_customer.grid_columnconfigure(2, weight=0)  # ▼ button
        tab_customer.grid_columnconfigure(3, weight=0)  # helper text

        row = 0
        ctk.CTkLabel(tab_customer, text="To", anchor="e")\
            .grid(row=row, column=0, sticky="e", padx=(12, 8), pady=(12, 6))

        initial_to = (auto_to_list[0] if auto_to_list else (last_to or ""))
        to_var = tk.StringVar(value=initial_to)
        to_entry = ctk.CTkEntry(
            tab_customer,
            textvariable=to_var,
            fg_color=ENTRY_BG, text_color=TEXT_MAIN,
            border_color=BORDER_COLOR, border_width=1
        )
        to_entry.grid(row=row, column=1, sticky="ew", padx=(0, 8), pady=(12, 6))

        # suggestions: CTCE emails first, then remembered
        seed_suggestions = uniq_preserve(
            (auto_to_list or []) +
            get_recent_emails(self.settings) +
            parse_emails(",".join([last_to or "", last_cc or "", last_bcc or ""]))
        )
        _auto = AutoEmailSuggest(
            dlg,
            entry=to_entry,
            var=to_var,
            source_fn=lambda: seed_suggestions
        )
        show_btn = ctk.CTkButton(
            tab_customer, text="▼", width=36, height=30,
            fg_color=PANEL_BG, hover_color=BTN_HOVER, text_color=TEXT_MAIN,
            border_width=1, border_color=BORDER_COLOR,
            command=_auto.show_all
        )
        show_btn.grid(row=row, column=2, padx=(0, 8), pady=(12, 6))

        ctk.CTkLabel(tab_customer, text="Type to search, use commas for multiple", text_color="#777")\
            .grid(row=row, column=3, sticky="w", padx=(0, 12), pady=(12, 6))
        row += 1

        ctk.CTkLabel(tab_customer, text="Cc (optional)", anchor="e")\
            .grid(row=row, column=0, sticky="e", padx=(12, 8), pady=(0, 6))
        cc_var = tk.StringVar(value=last_cc or "")
        cc_entry = ctk.CTkEntry(
            tab_customer, textvariable=cc_var,
            fg_color=ENTRY_BG, text_color=TEXT_MAIN,
            border_color=BORDER_COLOR, border_width=1
        )
        cc_entry.grid(row=row, column=1, sticky="ew", padx=(0, 8), pady=(0, 6))
        ctk.CTkLabel(tab_customer, text="Comma-separated", text_color="#777")\
            .grid(row=row, column=3, sticky="w", padx=(0, 12), pady=(0, 6))
        row += 1

        ctk.CTkLabel(tab_customer, text="Bcc (optional)", anchor="e")\
            .grid(row=row, column=0, sticky="e", padx=(12, 8), pady=(0, 6))
        bcc_var = tk.StringVar(value=last_bcc or "")
        bcc_entry = ctk.CTkEntry(
            tab_customer, textvariable=bcc_var,
            fg_color=ENTRY_BG, text_color=TEXT_MAIN,
            border_color=BORDER_COLOR, border_width=1
        )
        bcc_entry.grid(row=row, column=1, sticky="ew", padx=(0, 8), pady=(0, 6))
        ctk.CTkLabel(tab_customer, text="Comma-separated", text_color="#777")\
            .grid(row=row, column=3, sticky="w", padx=(0, 12), pady=(0, 6))

        # ---------------- Content tab ----------------
        def L(parent, text):
            return ctk.CTkLabel(parent, text=text, anchor="w")

        row = 0
        L(tab_content, "Subject").grid(row=row, column=0, sticky="w", padx=12, pady=(12, 4)); row += 1
        subj_entry = ctk.CTkEntry(tab_content, width=680)
        subj_entry.insert(0, default_subject)  # always dynamic
        subj_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_content, "Message").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        body_box = ctk.CTkTextbox(tab_content, width=680, height=220)
        body_box.insert("1.0", default_body)   # always default
        body_box.grid(row=row, column=0, padx=12, pady=(0, 12)); row += 1

        L(tab_content, "From name").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        fromname_entry = ctk.CTkEntry(tab_content, width=680)
        fromname_entry.insert(0, last_from_nm)
        fromname_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_content, "From email").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        from_entry = ctk.CTkEntry(tab_content, width=680)
        from_entry.insert(0, last_from)
        from_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_content, "Reply-To (optional)").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        replyto_entry = ctk.CTkEntry(tab_content, width=680)
        replyto_entry.insert(0, last_reply)
        replyto_entry.grid(row=row, column=0, padx=12, pady=(0, 12)); row += 1

        # ---------------- SMTP tab ----------------
        row = 0
        L(tab_smtp, "SMTP host").grid(row=row, column=0, sticky="w", padx=12, pady=(12, 4)); row += 1
        host_entry = ctk.CTkEntry(tab_smtp, width=680); host_entry.insert(0, last_host)
        host_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_smtp, "Port").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        port_entry = ctk.CTkEntry(tab_smtp, width=140); port_entry.insert(0, str(last_port))
        port_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_smtp, "Username (Brevo SMTP login)").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        user_entry = ctk.CTkEntry(tab_smtp, width=680); user_entry.insert(0, last_user)
        user_entry.grid(row=row, column=0, padx=12, pady=(0, 10)); row += 1

        L(tab_smtp, "Password (SMTP key)").grid(row=row, column=0, sticky="w", padx=12, pady=(0, 4)); row += 1
        pass_entry = ctk.CTkEntry(tab_smtp, width=680, show="•")
        saved_pw = get_saved_password(last_user)
        if saved_pw:
            pass_entry.insert(0, saved_pw)
        pass_entry.grid(row=row, column=0, padx=12, pady=(0, 12)); row += 1

        use_tls = tk.BooleanVar(value=bool(last_tls))
        tls_switch = ctk.CTkSwitch(tab_smtp, text="Use STARTTLS (port 587)", variable=use_tls)
        tls_switch.grid(row=row, column=0, sticky="w", padx=12, pady=(0, 12)); row += 1

        def _refresh_pw(_=None):
            u = user_entry.get().strip()
            pw = get_saved_password(u)
            if pw:
                pass_entry.delete(0, "end")
                pass_entry.insert(0, pw)
        user_entry.bind("<FocusOut>", _refresh_pw)

        bar = ctk.CTkFrame(dlg, fg_color="transparent"); bar.grid(row=1, column=0, sticky="ew", padx=12, pady=12)
        bar.grid_columnconfigure(0, weight=1)
        remember_details = tk.BooleanVar(value=True)
        remember_pw      = tk.BooleanVar(value=bool(saved_pw))
        ctk.CTkCheckBox(bar, text="Remember details", variable=remember_details).grid(row=0, column=0, sticky="w")
        ctk.CTkCheckBox(bar, text="Remember password (secure)", variable=remember_pw).grid(row=1, column=0, sticky="w")

        btn_row = ctk.CTkFrame(bar, fg_color="transparent"); btn_row.grid(row=0, column=1, rowspan=2, sticky="e")
        def do_send():
            import re

            def _split_emails(s: str) -> list[str]:
                # accept commas or semicolons; trim whitespace; drop empties
                return [x.strip() for x in re.split(r"[;,]", s or "") if x.strip()]

            # Recipients
            to_raw  = to_var.get().strip()
            cc_raw  = cc_var.get().strip()
            bcc_raw = bcc_var.get().strip()

            to_list  = _split_emails(to_raw)
            cc_list  = _split_emails(cc_raw)
            bcc_list = _split_emails(bcc_raw)

            if not to_list:
                messagebox.showerror("Email", "Please enter at least one recipient.")
                return

            # Deduplicate while preserving order
            def _uniq(seq):
                seen = set(); out = []
                for x in seq:
                    if x.lower() not in seen:
                        seen.add(x.lower()); out.append(x)
                return out

            to_list  = _uniq(to_list)
            cc_list  = _uniq(cc_list)
            bcc_list = _uniq(bcc_list)

            # Content
            data_for_mail = self.get_data() or {}
            subject   = subj_entry.get().strip() or build_subject(data_for_mail)
            body      = body_box.get("1.0", "end-1c")
            from_name = fromname_entry.get().strip() or DEFAULT_FROM_NAME
            from_email= from_entry.get().strip() or DEFAULT_FROM_EMAIL
            reply_to  = replyto_entry.get().strip()

            # SMTP
            host = host_entry.get().strip()
            try:
                port = int(port_entry.get().strip())
            except Exception:
                port = 587
            user = user_entry.get().strip()
            pwd  = pass_entry.get()

            if not (host and user and pwd and from_email):
                messagebox.showerror("Email", "Fill host, username, password and from email.")
                return

            # Build message
            msg = EmailMessage()
            msg["From"] = formataddr((from_name, from_email))
            msg["To"]   = ", ".join(to_list)
            if cc_list:
                msg["Cc"] = ", ".join(cc_list)
            # Some SMTP relays (incl. certain Brevo routes) may drop envelope-only Bcc.
            # Adding the header increases compatibility; servers typically strip it.
            if bcc_list:
                msg["Bcc"] = ", ".join(bcc_list)

            if reply_to:
                msg["Reply-To"] = reply_to
            msg["Subject"] = subject
            msg["Message-ID"] = make_msgid(domain=from_email.split("@")[-1])
            msg["X-Mailer"] = "TicketCleaner/1.0"
            msg["List-Unsubscribe"] = f"<mailto:{from_email}?subject=unsubscribe>"

            html_body = _render_html_email(subject, body)
            msg.set_content(body)
            msg.add_alternative(html_body, subtype="html")

            att_name = email_attachment_name(data_for_mail)
            with open(pdf_path, "rb") as f:
                pdf_bytes = f.read()
            msg.add_attachment(pdf_bytes, maintype="application", subtype="pdf", filename=att_name)

            # Envelope recipients = To + Cc + Bcc
            to_addrs_all = _uniq(to_list + cc_list + bcc_list)

            try:
                if use_tls.get():
                    with smtplib.SMTP(host, port, timeout=45) as smtp:
                        smtp.ehlo()
                        smtp.starttls(context=ssl.create_default_context())
                        smtp.ehlo()
                        smtp.login(user, pwd)
                        smtp.send_message(msg, to_addrs=to_addrs_all)
                else:
                    with smtplib.SMTP_SSL(host, port, context=ssl.create_default_context(), timeout=45) as smtp:
                        smtp.login(user, pwd)
                        smtp.send_message(msg, to_addrs=to_addrs_all)

                messagebox.showinfo("Email", "Sent!")

                if remember_details.get():
                    self.settings["email_prefs"] = {
                        "to": to_raw, "cc": cc_raw, "bcc": bcc_raw,
                        "from_name": from_name, "from_email": from_email,
                        "reply_to": reply_to,
                        "host": host, "port": port, "username": user,
                        "use_starttls": bool(use_tls.get())
                    }
                    add_recent_emails(self.settings, to_addrs_all)
                    save_settings(self.settings)

                if remember_pw.get():
                    set_saved_password(user, pwd)
                else:
                    set_saved_password(user, None)

                dlg.destroy()
            except Exception as e:
                messagebox.showerror("Email", f"Couldn't send email:\n{e}")



        ctk.CTkButton(btn_row, text="Cancel", fg_color=PANEL_LIGHT, hover_color="#f4f4f4", text_color="#111111", border_width=1, border_color=OUTLINE_L, width=100, command=dlg.destroy).pack(side="right", padx=(8,0))
        ctk.CTkButton(btn_row, text="Send", fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white", width=120, command=do_send).pack(side="right")

    # Save actions
    def on_save_pdf(self):
        data = self.get_data()
        if not data:
            messagebox.showerror("No input", "Paste your raw e-ticket text first."); return
        default_name = suggested_filename(data, ".pdf")
        out_path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=default_name, filetypes=[("PDF files","*.pdf")], title="Save PDF as…")
        if not out_path: return
        try:
            save_pdf(data, out_path)
            if sys.platform.startswith("win"): os.startfile(out_path)
        except Exception as e:
            messagebox.showerror("PDF error", f"Couldn't create PDF:\n{e}")

    def on_save_docx(self):
        data = self.get_data()
        if not data:
            messagebox.showerror("No input", "Paste your raw e-ticket text first."); return
        default_name = suggested_filename(data, ".docx")
        out_path = filedialog.asksaveasfilename(defaultextension=".docx", initialfile=default_name, filetypes=[("Word Document","*.docx")], title="Save Word as…")
        if not out_path: return
        try:
            save_docx(data, out_path)
            if sys.platform.startswith("win"): os.startfile(out_path)
        except Exception as e:
            messagebox.showerror("Word error", f"Couldn't create Word document:\n{e}")

# ----- main -----
if __name__ == "__main__":
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AFFTravelNet.TicketCleaner")
        except Exception:
            pass

    root = ctk.CTk()
    ico = resource_path("icon.ico")
    try:
        if os.path.exists(ico): root.iconbitmap(ico)
    except Exception:
        pass

    App(root)
    root.mainloop()

#!/usr/bin/env python3

"""
MMSS Airport Matrix Builder

This script reads the MMSS travel form from either:
1. A Google Sheets link, or
2. A downloaded CSV file

It creates an Excel workbook with:
- Summary
- Settings
- Clean Student Travel Data
- Review Flags
- Arrival Flight Tracker
- Departure Flight Tracker
- Session 1 Arrival Matrix
- Session 2 Arrival Matrix
- Session 3 Arrival Matrix
- Session 1 Departure Matrix
- Session 2 Departure Matrix
- Session 3 Departure Matrix

Review flag labels for flight numbers:
- Missing flight number
- Multi-leg flight needs review
- Invalid flight number format

Timing rules:
- Arrivals: shuttle leaves campus 30 minutes before scheduled landing.
- Departures: leave-campus time is manual for staff/counselors.
"""

import argparse
import csv
import io
import re
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


# ============================================================
# 1. PASTE GOOGLE SHEET LINK HERE
# ============================================================

# Paste the Google Sheets link between the quotes below.
# Use only public, fictional demo sheets here. For real student records, use an authorized local CSV export.
GOOGLE_SHEET_LINK = ""


# ============================================================
# 2. AIRLINE / TERMINAL SETTINGS
# ============================================================

TERMINAL_BY_AIRLINE = {
    "Aeromexico": "M",
    "Air France": "M",
    "Delta": "M",
    "WestJet Airlines": "M",

    "Air Canada": "E",
    "Alaska Airlines": "E",
    "American Airlines": "E",
    "Avelo Airlines": "E",
    "Frontier Airlines": "E",
    "JetBlue": "E",
    "Lufthansa": "E",
    "Royal Jordanian Airlines": "E",
    "Southwest Airlines": "E",
    "Sun Country Airlines": "E",
    "Turkish Airlines": "E",
    "United Airlines": "E",
    "Volaris": "E",
}

MCNAMARA_AIRLINES = {
    "Aeromexico",
    "Air France",
    "Delta",
    "WestJet Airlines",
}

EVANS_AIRLINES = {
    "Air Canada",
    "Alaska Airlines",
    "American Airlines",
    "Avelo Airlines",
    "Frontier Airlines",
    "JetBlue",
    "Lufthansa",
    "Royal Jordanian Airlines",
    "Southwest Airlines",
    "Sun Country Airlines",
    "Turkish Airlines",
    "United Airlines",
    "Volaris",
}

FLIGHT_PREFIX_TO_AIRLINE = {
    "AM": "Aeromexico",
    "AF": "Air France",
    "DL": "Delta",
    "WS": "WestJet Airlines",

    "AC": "Air Canada",
    "AS": "Alaska Airlines",
    "AA": "American Airlines",
    "XP": "Avelo Airlines",
    "F9": "Frontier Airlines",
    "B6": "JetBlue",
    "LH": "Lufthansa",
    "RJ": "Royal Jordanian Airlines",
    "WN": "Southwest Airlines",
    "SY": "Sun Country Airlines",
    "TK": "Turkish Airlines",
    "UA": "United Airlines",
    "Y4": "Volaris",

    # Codeshares / other airlines that may appear in the form.
    # These are left as REVIEW unless staff confirms the operating terminal.
    "KE": "Korean Air",
    "VS": "Virgin Atlantic",
}

AIRLINE_TO_PREFIX = {
    airline: prefix
    for prefix, airline in FLIGHT_PREFIX_TO_AIRLINE.items()
}

AIRLINE_ALIASES = {
    # McNamara
    "aeromexico": "Aeromexico",
    "aero mexico": "Aeromexico",
    "air france": "Air France",

    "delta": "Delta",
    "delta airline": "Delta",
    "delta airlines": "Delta",
    "delta air line": "Delta",
    "delta air lines": "Delta",
    "delta airlines inc": "Delta",
    "delta air lines inc": "Delta",

    "westjet": "WestJet Airlines",
    "westjet airlines": "WestJet Airlines",
    "west jet": "WestJet Airlines",
    "west jet airlines": "WestJet Airlines",

    # Evans
    "air canada": "Air Canada",

    "alaska": "Alaska Airlines",
    "alaska airline": "Alaska Airlines",
    "alaska airlines": "Alaska Airlines",

    "american": "American Airlines",
    "america airline": "American Airlines",
    "america airlines": "American Airlines",
    "american airline": "American Airlines",
    "american airlines": "American Airlines",
    "american eagle": "American Airlines",
    "american eagle envoy air": "American Airlines",
    "envoy air": "American Airlines",

    "avelo": "Avelo Airlines",
    "avelo airlines": "Avelo Airlines",

    "frontier": "Frontier Airlines",
    "frontier airlines": "Frontier Airlines",

    "jetblue": "JetBlue",
    "jet blue": "JetBlue",
    "jetblue airways": "JetBlue",

    "lufthansa": "Lufthansa",

    "royal jordanian": "Royal Jordanian Airlines",
    "royal jordanian airlines": "Royal Jordanian Airlines",

    "southwest": "Southwest Airlines",
    "southwest airline": "Southwest Airlines",
    "southwest airlines": "Southwest Airlines",

    "sun country": "Sun Country Airlines",
    "sun country airlines": "Sun Country Airlines",

    "turkish": "Turkish Airlines",
    "turkish airlines": "Turkish Airlines",

    "united": "United Airlines",
    "united airline": "United Airlines",
    "united airlines": "United Airlines",

    "volaris": "Volaris",
}

AIRLINE_WORD_REPLACEMENTS = {
    "AEROMEXICO": "AM",
    "AERO MEXICO": "AM",
    "AIR FRANCE": "AF",

    "DELTA AIR LINES INC": "DL",
    "DELTA AIRLINES INC": "DL",
    "DELTA AIR LINES": "DL",
    "DELTA AIRLINE": "DL",
    "DELTA AIRLINES": "DL",
    "DELTA": "DL",

    "WESTJET AIRLINES": "WS",
    "WEST JET AIRLINES": "WS",
    "WESTJET": "WS",
    "WEST JET": "WS",

    "AIR CANADA": "AC",

    "ALASKA AIRLINES": "AS",
    "ALASKA AIRLINE": "AS",
    "ALASKA": "AS",

    "AMERICAN EAGLE ENVOY AIR": "AA",
    "AMERICAN EAGLE": "AA",
    "ENVOY AIR": "AA",
    "AMERICA AIRLINES": "AA",
    "AMERICA AIRLINE": "AA",
    "AMERICAN AIRLINES": "AA",
    "AMERICAN AIRLINE": "AA",
    "AMERICAN": "AA",

    "AVELO AIRLINES": "XP",
    "AVELO": "XP",

    "FRONTIER AIRLINES": "F9",
    "FRONTIER": "F9",

    "JETBLUE AIRWAYS": "B6",
    "JET BLUE": "B6",
    "JETBLUE": "B6",

    "LUFTHANSA": "LH",

    "ROYAL JORDANIAN AIRLINES": "RJ",
    "ROYAL JORDANIAN": "RJ",

    "SOUTHWEST AIRLINES": "WN",
    "SOUTHWEST AIRLINE": "WN",
    "SOUTHWEST": "WN",

    "SUN COUNTRY AIRLINES": "SY",
    "SUN COUNTRY": "SY",

    "TURKISH AIRLINES": "TK",
    "TURKISH": "TK",

    "UNITED AIRLINES": "UA",
    "UNITED AIRLINE": "UA",
    "UNITED": "UA",

    "VOLARIS": "Y4",

    # Codeshares / other airlines that may appear.
    "KOREAN AIR": "KE",
    "VIRGIN ATLANTIC": "VS",
}

SESSION_NAMES = ["Session 1", "Session 2", "Session 3"]


# ============================================================
# 3. HELPER FUNCTIONS
# ============================================================

def norm_text(value: Optional[str]) -> str:
    """Clean text for display."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def norm_key(value: Optional[str]) -> str:
    """Lowercase cleaned text for matching."""
    return norm_text(value).lower()


def airline_lookup_key(value: Optional[str]) -> str:
    """Normalize airline names so messy entries can match aliases."""
    key = norm_key(value)
    key = re.sub(r"[^a-z0-9]+", " ", key)
    key = re.sub(r"\s+", " ", key).strip()
    return key


def is_blankish(value: str) -> bool:
    """Treat common empty answers as missing."""
    key = airline_lookup_key(value)
    return key in {"", "n a", "na", "none", "nothing", "null"}


def parse_session(value: str) -> str:
    value = norm_text(value)
    match = re.search(r"Session\s*([123])", value, re.IGNORECASE)
    if match:
        return f"Session {match.group(1)}"
    return "Review"


def needs_airport_matrix(transportation: str, notes: str = "") -> bool:
    transportation_text = norm_key(transportation)

    # Exclude students who are not using the MMSS airport shuttle.
    if transportation_text.startswith("automobile - parent or permitted designee"):
        return False

    if transportation_text == "train" or transportation_text.startswith("train"):
        return False

    # Include only airplane/DTW shuttle-related responses.
    return (
        "airplane" in transportation_text
        or "flight" in transportation_text
        or "landing at dtw" in transportation_text
        or "takeoff from dtw" in transportation_text
    )


def format_phone(value: str) -> str:
    digits = re.sub(r"\D", "", norm_text(value))
    if len(digits) == 10:
        return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"
    return norm_text(value)


def parse_date(value: str) -> Optional[datetime]:
    value = norm_text(value)
    if not value:
        return None

    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass

    return None


def parse_time(value: str) -> Optional[datetime]:
    value = norm_text(value)
    if not value:
        return None

    for fmt in ("%I:%M:%S %p", "%I:%M %p", "%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass

    return None


def combine_date_time(date_value: str, time_value: str) -> Optional[datetime]:
    date_part = parse_date(date_value)
    time_part = parse_time(time_value)

    if not date_part or not time_part:
        return None

    return datetime(
        date_part.year,
        date_part.month,
        date_part.day,
        time_part.hour,
        time_part.minute,
        time_part.second,
    )


def dt_format(value: Optional[datetime], fmt: str) -> str:
    if not value:
        return ""
    return value.strftime(fmt).lstrip("0").replace(" 0", " ")


def replace_airline_words_with_codes(value: str) -> str:
    """
    Convert entries like:
    - Delta 559 -> DL 559
    - American Airlines AA 3980 -> AA AA 3980
    - Southwest 752/2808 -> WN 752/2808
    """
    text = norm_text(value).upper()

    for name, code in sorted(AIRLINE_WORD_REPLACEMENTS.items(), key=lambda x: len(x[0]), reverse=True):
        text = re.sub(rf"\b{re.escape(name)}\b", code, text)

    return text


def extract_flight_candidates(raw_value: str, carrier: str = "") -> List[str]:
    """
    Extract valid-looking flight candidates from messy text.

    Examples:
    - DL 158 -> ["DL158"]
    - Delta 559 -> ["DL559"]
    - Southwest 752/2808 -> ["WN752", "WN2808"]
    - TK089&TK205 -> ["TK089", "TK205"]
    - AC1902-AC8773 -> ["AC1902", "AC8773"]
    """
    raw = norm_text(raw_value)
    carrier = norm_text(carrier)

    if is_blankish(raw):
        return []

    text = replace_airline_words_with_codes(raw)

    # If carrier gives us a known prefix and the route is just a number,
    # use the carrier prefix.
    canonical_carrier = canonicalize_carrier(carrier)
    carrier_prefix = AIRLINE_TO_PREFIX.get(canonical_carrier, "")

    candidates = []

    # Pattern for full flight codes, like DL158, DL 158, AA3980, UA 1863.
    for prefix, number in re.findall(r"\b([A-Z0-9]{2})\s*0*(\d{1,4})\b", text):
        candidate = f"{prefix}{number}"
        if prefix in FLIGHT_PREFIX_TO_AIRLINE:
            candidates.append(candidate)

    # If no full flight code was found but carrier is known,
    # look for plain flight numbers.
    if not candidates and carrier_prefix:
        numbers = re.findall(r"\b0*(\d{1,4})\b", text)
        for number in numbers:
            candidates.append(f"{carrier_prefix}{number}")

    # Remove duplicates while keeping order.
    unique = []
    for candidate in candidates:
        if candidate not in unique:
            unique.append(candidate)

    return unique


def is_valid_flight_number(value: str) -> bool:
    value = norm_text(value).upper()
    return bool(re.fullmatch(r"[A-Z0-9]{2}\d{1,4}", value))


def clean_flight_number(value: str, carrier: str = "") -> str:
    """
    Clean a single valid flight number.

    If there are multiple flight candidates, return blank so staff reviews it.
    """
    candidates = extract_flight_candidates(value, carrier)

    if len(candidates) == 1 and not re.search(r"[/&-]\s*(?:[A-Z0-9]{2}\s*)?\d", norm_text(value), re.I):
        return candidates[0]

    return ""


def flight_number_review_issue(raw_value: str, cleaned_flight: str, carrier: str = "") -> str:
    """
    Return a specific review-label issue for the Review Flags sheet.

    Labels used:
    - Missing flight number
    - Multi-leg flight needs review
    - Invalid flight number format
    """
    raw = norm_text(raw_value)
    candidates = extract_flight_candidates(raw, carrier)

    if is_valid_flight_number(cleaned_flight) and len(candidates) <= 1:
        canonical = canonicalize_carrier(carrier)
        inferred = infer_airline_from_flight(cleaned_flight)
        if canonical in AIRLINE_TO_PREFIX and inferred and canonical != inferred:
            return "Carrier and flight number disagree"
        return ""

    if is_blankish(raw):
        return "Missing flight number"

    if len(candidates) > 1 or (candidates and re.search(r"[/&-]\s*(?:[A-Z0-9]{2}\s*)?\d", raw, re.I)):
        return "Multi-leg flight needs review"

    return "Invalid flight number format"


def infer_airline_from_flight(flight_number: str) -> str:
    flight_number = norm_text(flight_number).upper()
    match = re.match(r"([A-Z0-9]{2})\d+", flight_number)

    if not match:
        return ""

    prefix = match.group(1)
    return FLIGHT_PREFIX_TO_AIRLINE.get(prefix, "")


def canonicalize_carrier(carrier: str) -> str:
    """
    Convert messy carrier names into canonical names.

    Examples:
    - Delta Airlines INC -> Delta
    - America Airlines -> American Airlines
    - American Eagle -> American Airlines
    """
    key = airline_lookup_key(carrier)

    if key in AIRLINE_ALIASES:
        return AIRLINE_ALIASES[key]

    # If carrier is just a flight prefix, map it.
    upper = norm_text(carrier).upper()
    if upper in FLIGHT_PREFIX_TO_AIRLINE:
        return FLIGHT_PREFIX_TO_AIRLINE[upper]

    # These are not useful airline names by themselves.
    if key in {"airplane", "flight"}:
        return ""

    return norm_text(carrier)


def clean_carrier(carrier: str, flight_number: str) -> str:
    """
    Clean carrier name. If carrier is blank/weird, infer from flight prefix.
    """
    canonical = canonicalize_carrier(carrier)

    if canonical and canonical not in {"Airplane", "Flight"}:
        return canonical

    inferred = infer_airline_from_flight(flight_number)
    return inferred or canonical


def terminal_for_airline(carrier: str, flight_number: str = "") -> str:
    """
    Get terminal from carrier. If carrier is unknown, try flight prefix.
    """
    canonical = canonicalize_carrier(carrier)

    inferred = infer_airline_from_flight(flight_number)
    if canonical in AIRLINE_TO_PREFIX and inferred and canonical != inferred:
        return "REVIEW"

    if canonical in TERMINAL_BY_AIRLINE:
        return TERMINAL_BY_AIRLINE[canonical]

    if inferred in TERMINAL_BY_AIRLINE:
        return TERMINAL_BY_AIRLINE[inferred]

    return "REVIEW"


def make_flight_key(session: str, flight: str, dt: Optional[datetime], direction: str) -> str:
    date_text = dt.strftime("%Y-%m-%d") if dt else "MISSING_DATE"
    flight_text = norm_text(flight).upper() or "MISSING_FLIGHT"
    return f"{direction}_{session.replace(' ', '')}_{flight_text}_{date_text}"


def pick_city(row: Dict[str, str], direction: str) -> str:
    """
    Looks for city/airport-related columns if they exist in the form.
    If no city column exists, this returns blank.
    """
    possible_names = [
        f"{direction} City",
        f"{direction} Airport",
        f"{direction} Location",
        f"{direction} From",
        f"{direction} To",
    ]

    for name in possible_names:
        if name in row and norm_text(row[name]):
            return norm_text(row[name])

    return ""


def get_first_existing(row: Dict[str, str], names: List[str]) -> str:
    for name in names:
        if name in row:
            return row.get(name, "")
    return ""


# ============================================================
# 4. GOOGLE SHEETS / CSV READING
# ============================================================

def google_sheet_url_to_csv_url(url: str) -> str:
    """
    Convert a normal Google Sheets link into a CSV export link.
    Only use this public export method for non-confidential demo data.
    """
    if "docs.google.com/spreadsheets" not in url:
        return url

    if "/export" in url and "format=csv" in url:
        return url

    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)

    if not match:
        return url

    sheet_id = match.group(1)

    parsed = urlparse(url)
    query = parse_qs(parsed.query)

    gid = "0"

    if "gid" in query and query["gid"]:
        gid = query["gid"][0]
    else:
        fragment_match = re.search(r"gid=([0-9]+)", parsed.fragment)
        if fragment_match:
            gid = fragment_match.group(1)

    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"


def google_sheet_url_to_gviz_csv_url(url: str) -> str:
    """
    Backup Google Sheets CSV export format.
    Sometimes this works if the normal export link does not.
    """
    if "docs.google.com/spreadsheets" not in url:
        return url

    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)

    if not match:
        return url

    sheet_id = match.group(1)

    parsed = urlparse(url)
    query = parse_qs(parsed.query)

    gid = "0"

    if "gid" in query and query["gid"]:
        gid = query["gid"][0]
    else:
        fragment_match = re.search(r"gid=([0-9]+)", parsed.fragment)
        if fragment_match:
            gid = fragment_match.group(1)

    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&gid={gid}"


def read_csv_rows(input_source: str) -> List[Dict[str, str]]:
    """
    Read rows from either:
    - a local CSV file
    - a Google Sheets link
    - a direct CSV URL
    """
    source = str(input_source)

    if source.startswith("http://") or source.startswith("https://"):
        urls_to_try = [
            google_sheet_url_to_csv_url(source),
            google_sheet_url_to_gviz_csv_url(source),
        ]

        last_error = None

        for csv_url in urls_to_try:
            try:
                print("Trying to read:")
                print(csv_url)

                request = Request(csv_url, headers={"User-Agent": "Mozilla/5.0"})

                with urlopen(request, timeout=30) as response:
                    content = response.read().decode("utf-8-sig")

                if content.lstrip().startswith("<"):
                    raise ValueError(
                        "Google returned HTML instead of CSV. "
                        "The sheet may be private or the link may not be a Google Sheets link."
                    )

                return list(csv.DictReader(io.StringIO(content)))

            except Exception as error:
                last_error = error
                print(f"That URL did not work: {error}")

        raise SystemExit(
            "Could not read the Google Sheet as CSV. "
            "Check that the link is a Google Sheets link and that sharing is set to "
            "public access for non-confidential data only; never make confidential records public."
        ) from last_error

    input_csv = Path(source)

    with input_csv.open("r", encoding="utf-8-sig", newline="") as file:
        return list(csv.DictReader(file))


# ============================================================
# 5. CLEAN RAW FORM DATA
# ============================================================

def clean_student_rows(raw_rows: List[Dict[str, str]]) -> List[Dict[str, object]]:
    cleaned = []

    for row in raw_rows:
        email = get_first_existing(row, ["Email Address", "Email"])
        name = get_first_existing(row, ["Student Name:", "Student Name", "Full Name"])
        phone = get_first_existing(row, ["Student Cell Phone Number:", "Student Cell Phone Number", "Phone", "Phone Number"])

        notes = get_first_existing(row, [
            "Notes\nThis section may not be read until the week before your session. Please direct urgent questions to mmss@umich.edu.",
            "Notes",
        ])

        arrival_session_raw = get_first_existing(row, ["Arrival Session"])
        departure_session_raw = get_first_existing(row, ["Departure Session"])

        arrival_transport = get_first_existing(row, ["Arrival Transportation"])
        departure_transport = get_first_existing(row, ["Departure Transportation"])

        arrival_route = get_first_existing(row, ["Arrival Route Number", "Arrival Flight Number"])
        departure_route = get_first_existing(row, ["Departure Route Number", "Departure Flight Number"])

        raw_arrival_carrier = get_first_existing(row, ["Arrival Carrier"])
        raw_departure_carrier = get_first_existing(row, ["Departure Carrier"])

        arrival_flight = clean_flight_number(arrival_route, raw_arrival_carrier)
        departure_flight = clean_flight_number(departure_route, raw_departure_carrier)

        arrival_carrier = clean_carrier(raw_arrival_carrier, arrival_flight or arrival_route)
        departure_carrier = clean_carrier(raw_departure_carrier, departure_flight or departure_route)

        arrival_dt = combine_date_time(
            get_first_existing(row, ["Arrival Date"]),
            get_first_existing(row, ["Arrival Time"])
        )

        departure_dt = combine_date_time(
            get_first_existing(row, ["Departure Date"]),
            get_first_existing(row, ["Departure Time"])
        )

        arrival_session = parse_session(arrival_session_raw)
        departure_session = parse_session(departure_session_raw)

        arrival_matrix_needed = needs_airport_matrix(arrival_transport, notes)
        departure_matrix_needed = needs_airport_matrix(departure_transport, notes)

        arrival_flight_issue = flight_number_review_issue(arrival_route, arrival_flight, raw_arrival_carrier)
        departure_flight_issue = flight_number_review_issue(departure_route, departure_flight, raw_departure_carrier)

        cleaned.append({
            "Student Name": norm_text(name),
            "Phone": format_phone(phone),
            "Email": norm_text(email),
            "Notes": norm_text(notes),

            "Arrival Session": arrival_session,
            "Arrival Transportation": norm_text(arrival_transport),
            "Arrival Matrix Needed": "Yes" if arrival_matrix_needed else "No",
            "Arrival Carrier": norm_text(arrival_carrier) if arrival_matrix_needed else "",
            "Arrival Flight": arrival_flight if arrival_matrix_needed else "",
            "Arrival Flight Issue": arrival_flight_issue if arrival_matrix_needed else "",
            "Arrival DateTime": arrival_dt,
            "Arrival Date": dt_format(arrival_dt, "%m/%d/%Y"),
            "Arrival Time": dt_format(arrival_dt, "%I:%M %p"),
            "Arrival City": pick_city(row, "Arrival"),
            "Arrival Terminal": terminal_for_airline(arrival_carrier, arrival_flight) if arrival_matrix_needed else "N/A",
            "Arrival Flight Key": make_flight_key(arrival_session, arrival_flight, arrival_dt, "ARR") if arrival_matrix_needed else "",

            "Departure Session": departure_session,
            "Departure Transportation": norm_text(departure_transport),
            "Departure Matrix Needed": "Yes" if departure_matrix_needed else "No",
            "Departure Carrier": norm_text(departure_carrier) if departure_matrix_needed else "",
            "Departure Flight": departure_flight if departure_matrix_needed else "",
            "Departure Flight Issue": departure_flight_issue if departure_matrix_needed else "",
            "Departure DateTime": departure_dt,
            "Departure Date": dt_format(departure_dt, "%m/%d/%Y"),
            "Departure Time": dt_format(departure_dt, "%I:%M %p"),
            "Departure City": pick_city(row, "Departure"),
            "Departure Terminal": terminal_for_airline(departure_carrier, departure_flight) if departure_matrix_needed else "N/A",
            "Departure Flight Key": make_flight_key(departure_session, departure_flight, departure_dt, "DEP") if departure_matrix_needed else "",
            "Flight Type": "Review" if departure_matrix_needed else "N/A",
        })

    return cleaned


# ============================================================
# 6. BUILD MATRICES
# ============================================================

def build_arrival_matrix(cleaned_rows: List[Dict[str, object]], session: str) -> List[List[object]]:
    rows = []

    for r in cleaned_rows:
        if r["Arrival Session"] != session:
            continue

        if r.get("Arrival Matrix Needed") != "Yes":
            continue

        arrival_dt = r["Arrival DateTime"]
        shuttle_time = arrival_dt - timedelta(minutes=30) if isinstance(arrival_dt, datetime) else None

        rows.append([
            r["Student Name"],
            r["Phone"],
            r["Email"],
            r["Arrival Flight"],
            r["Arrival Terminal"],
            r["Arrival Date"],
            r["Arrival Time"],
            dt_format(shuttle_time, "%m/%d/%Y %I:%M %p") if shuttle_time and isinstance(arrival_dt, datetime) and shuttle_time.date() != arrival_dt.date() else dt_format(shuttle_time, "%I:%M %p"),
            r["Notes"],
            "",
            "",
        ])

    rows.sort(key=lambda x: (combine_date_time(x[5], x[6]) or datetime.max, x[4], x[0]))
    return rows


def build_departure_matrix(cleaned_rows: List[Dict[str, object]], session: str) -> List[List[object]]:
    rows = []

    for r in cleaned_rows:
        if r["Departure Session"] != session:
            continue

        if r.get("Departure Matrix Needed") != "Yes":
            continue

        rows.append([
            r["Student Name"],
            r["Phone"],
            r["Email"],
            r["Departure Flight"],
            r["Departure Terminal"],
            r["Departure Date"],
            r["Departure Time"],
            "Review",
            "",
            r["Notes"],
            "",
            "",
        ])

    rows.sort(key=lambda x: (combine_date_time(x[5], x[6]) or datetime.max, x[4], x[0]))
    return rows


# ============================================================
# 7. BUILD FLIGHT TRACKERS
# ============================================================

def build_arrival_tracker(cleaned_rows: List[Dict[str, object]]) -> List[List[object]]:
    grouped = defaultdict(list)

    for r in cleaned_rows:
        if r.get("Arrival Matrix Needed") == "Yes":
            grouped[r["Arrival Flight Key"]].append(r)

    tracker = []

    for key, students in grouped.items():
        first = students[0]

        tracker.append([
            first["Arrival Session"],
            key,
            first["Arrival Carrier"],
            first["Arrival Flight"],
            first["Arrival Date"],
            first["Arrival Time"],
            "",
            "",
            first["Arrival Terminal"],
            len(students),
            ", ".join(str(s["Student Name"]) for s in students),
            "Not Checked",
            "",
            "No Change",
            "",
        ])

    tracker.sort(key=lambda x: (x[0], combine_date_time(x[4], x[5]) or datetime.max, x[3]))
    return tracker


def build_departure_tracker(cleaned_rows: List[Dict[str, object]]) -> List[List[object]]:
    grouped = defaultdict(list)

    for r in cleaned_rows:
        if r.get("Departure Matrix Needed") == "Yes":
            grouped[r["Departure Flight Key"]].append(r)

    tracker = []

    for key, students in grouped.items():
        first = students[0]

        tracker.append([
            first["Departure Session"],
            key,
            first["Departure Carrier"],
            first["Departure Flight"],
            first["Departure Date"],
            first["Departure Time"],
            "",
            "",
            first["Departure Terminal"],
            "Review",
            "",
            "",
            len(students),
            ", ".join(str(s["Student Name"]) for s in students),
            "Not Checked",
            "",
            "No Change",
            "",
        ])

    tracker.sort(key=lambda x: (x[0], combine_date_time(x[4], x[5]) or datetime.max, x[3]))
    return tracker


# ============================================================
# 8. REVIEW FLAGS
# ============================================================

def build_review_flags(cleaned_rows: List[Dict[str, object]]) -> List[List[object]]:
    flags = []

    for r in cleaned_rows:
        name = r["Student Name"]

        if r.get("Arrival Matrix Needed") == "Yes":
            if r["Arrival Session"] == "Review":
                flags.append([name, "Arrival", "Session needs review"])

            if r.get("Arrival Flight Issue"):
                flags.append([name, "Arrival", r["Arrival Flight Issue"]])

            if r["Arrival Terminal"] == "REVIEW":
                flags.append([name, "Arrival", "Terminal needs review"])

            if not r["Arrival DateTime"]:
                flags.append([name, "Arrival", "Missing or invalid arrival date/time"])

        if r.get("Departure Matrix Needed") == "Yes":
            if r["Departure Session"] == "Review":
                flags.append([name, "Departure", "Session needs review"])

            if r.get("Departure Flight Issue"):
                flags.append([name, "Departure", r["Departure Flight Issue"]])

            if r["Departure Terminal"] == "REVIEW":
                flags.append([name, "Departure", "Terminal needs review"])

            if not r["Departure DateTime"]:
                flags.append([name, "Departure", "Missing or invalid departure date/time"])

    return flags


# ============================================================
# 9. EXCEL FORMATTING
# ============================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SUBTLE_FILL = PatternFill("solid", fgColor="D9EAF7")
REVIEW_FILL = PatternFill("solid", fgColor="FFF2CC")
BAD_FILL = PatternFill("solid", fgColor="F4CCCC")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def write_sheet(ws, headers: List[str], rows: List[List[object]]) -> None:
    ws.append(headers)

    for row in rows:
        ws.append(row)
        # Treat untrusted form strings as literal text, not Excel formulas.
        for cell in ws[ws.max_row]:
            if cell.data_type == "f":
                cell.data_type = "s"

    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = THIN_BORDER

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_len = 0

        for cell in column_cells:
            text = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(text))

        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 12), 35)

    header_to_col = {cell.value: cell.column for cell in ws[1]}

    manual_columns = [
        "Van #",
        "Check-In",
        "Check-Out",
        "Flight Type",
        "Updated Arrival",
        "Updated Departure",
        "Status",
        "Last Checked",
        "Matrix Update Needed?",
    ]

    for manual_header in manual_columns:
        if manual_header in header_to_col:
            col = header_to_col[manual_header]

            for row_num in range(2, ws.max_row + 1):
                ws.cell(row=row_num, column=col).fill = REVIEW_FILL

    if "Terminal" in header_to_col:
        col = header_to_col["Terminal"]

        for row_num in range(2, ws.max_row + 1):
            value = ws.cell(row=row_num, column=col).value
            cell = ws.cell(row=row_num, column=col)

            if value == "M":
                cell.font = Font(color="C00000", bold=True)

            elif value == "E":
                cell.font = Font(color="0070C0", bold=True)

            elif value == "REVIEW":
                cell.fill = BAD_FILL

    add_dropdowns(ws, header_to_col)


def add_dropdowns(ws, header_to_col: Dict[str, int]) -> None:
    if "Flight Type" in header_to_col:
        col_letter = get_column_letter(header_to_col["Flight Type"])
        dv = DataValidation(type="list", formula1='"Review,Domestic,International,N/A"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}2:{col_letter}{max(ws.max_row, 500)}")

    if "Status" in header_to_col:
        col_letter = get_column_letter(header_to_col["Status"])
        dv = DataValidation(type="list", formula1='"Not Checked,On Time,Delayed,Landed,Cancelled,Review"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}2:{col_letter}{max(ws.max_row, 500)}")

    if "Matrix Update Needed?" in header_to_col:
        col_letter = get_column_letter(header_to_col["Matrix Update Needed?"])
        dv = DataValidation(type="list", formula1='"No Change,Review,Update Needed"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}2:{col_letter}{max(ws.max_row, 500)}")


# ============================================================
# 10. WORKBOOK CREATION
# ============================================================

def create_summary(ws, cleaned_rows: List[Dict[str, object]]) -> None:
    airport_arrivals = sum(1 for r in cleaned_rows if r.get("Arrival Matrix Needed") == "Yes")
    airport_departures = sum(1 for r in cleaned_rows if r.get("Departure Matrix Needed") == "Yes")

    rows = [
        ["MMSS Airport Matrix Builder", ""],
        ["Generated", datetime.now().strftime("%m/%d/%Y %I:%M %p")],
        ["Total students in raw form", len(cleaned_rows)],
        ["Airport arrivals", airport_arrivals],
        ["Airport departures", airport_departures],
        ["Arrival timing rule", "Shuttle leaves campus 30 minutes before scheduled landing."],
        ["Departure timing rule", "Leave-campus time is manual."],
        ["Review flag labels", "Missing flight number; Multi-leg flight needs review; Invalid flight number format"],
        ["Manual fields", "Van #, Check-In, Check-Out, Flight Type, Status, Last Checked"],
    ]

    for row in rows:
        ws.append(row)

    ws["A1"].font = Font(bold=True, size=16, color="1F4E78")
    ws["A1"].fill = SUBTLE_FILL
    ws.merge_cells("A1:B1")

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = THIN_BORDER

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 80


def create_settings(ws) -> None:
    rows = [["Terminal", "Airline"]]

    for airline in sorted(MCNAMARA_AIRLINES):
        rows.append(["M", airline])

    for airline in sorted(EVANS_AIRLINES):
        rows.append(["E", airline])

    write_sheet(ws, rows[0], rows[1:])


def create_workbook(cleaned_rows: List[Dict[str, object]], output_xlsx: Path) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    ws = wb.create_sheet("Summary")
    create_summary(ws, cleaned_rows)

    ws = wb.create_sheet("Settings")
    create_settings(ws)

    clean_headers = [
        "Student Name", "Phone", "Email", "Notes",

        "Arrival Session", "Arrival Transportation", "Arrival Matrix Needed",
        "Arrival Carrier", "Arrival Flight", "Arrival Flight Issue",
        "Arrival Terminal", "Arrival Date", "Arrival Time", "Arrival Flight Key",

        "Departure Session", "Departure Transportation", "Departure Matrix Needed",
        "Departure Carrier", "Departure Flight", "Departure Flight Issue",
        "Departure Terminal", "Departure Date", "Departure Time", "Departure Flight Key",
        "Flight Type",
    ]

    clean_rows = [[r[h] for h in clean_headers] for r in cleaned_rows]

    ws = wb.create_sheet("Clean Student Travel Data")
    write_sheet(ws, clean_headers, clean_rows)

    ws = wb.create_sheet("Review Flags")
    write_sheet(ws, ["Student Name", "Direction", "Issue"], build_review_flags(cleaned_rows))

    ws = wb.create_sheet("Arrival Flight Tracker")
    write_sheet(ws, [
        "Session", "Flight Key", "Carrier", "Flight Number", "Arrival Date", "Scheduled Arrival",
        "Updated Arrival", "Delay Minutes", "Terminal", "Students on Flight", "Student Names",
        "Status", "Last Checked", "Matrix Update Needed?", "Reason",
    ], build_arrival_tracker(cleaned_rows))

    ws = wb.create_sheet("Departure Flight Tracker")
    write_sheet(ws, [
        "Session", "Flight Key", "Carrier", "Flight Number", "Departure Date", "Scheduled Departure",
        "Updated Departure", "Delay Minutes", "Terminal", "Flight Type",
        "Leave Campus Time", "Updated Leave Campus Time", "Students on Flight", "Student Names",
        "Status", "Last Checked", "Matrix Update Needed?", "Reason",
    ], build_departure_tracker(cleaned_rows))

    arrival_headers = [
        "Student Name", "Phone", "Email", "Flight", "Terminal", "Arrival Date", "Arrival Time",
        "Shuttle Leaves Campus", "Notes", "Van #", "Check-In",
    ]

    departure_headers = [
        "Student Name", "Phone", "Email", "Flight", "Terminal", "Departure Date", "Departure Time",
        "Flight Type", "Shuttle Leaves Campus", "Notes", "Van #", "Check-Out",
    ]

    for session in SESSION_NAMES:
        ws = wb.create_sheet(f"{session} Arrival Matrix")
        write_sheet(ws, arrival_headers, build_arrival_matrix(cleaned_rows, session))

    for session in SESSION_NAMES:
        ws = wb.create_sheet(f"{session} Departure Matrix")
        write_sheet(ws, departure_headers, build_departure_matrix(cleaned_rows, session))

    wb.save(output_xlsx)


# ============================================================
# 11. RUN SCRIPT
# ============================================================

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build MMSS airport matrix workbook from travel form CSV or Google Sheets link."
    )

    parser.add_argument(
        "input_csv",
        nargs="?",
        default=None,
        help="Optional: local CSV path or public Google Sheets link",
    )

    parser.add_argument(
        "-o",
        "--output",
        default="mmss_airport_matrix_output.xlsx",
        help="Output workbook path",
    )

    args = parser.parse_args()

    input_source = args.input_csv or GOOGLE_SHEET_LINK

    if not input_source or input_source == "PASTE_YOUR_GOOGLE_SHEET_LINK_HERE":
        raise SystemExit(
            "No input found. Paste your Google Sheets link into GOOGLE_SHEET_LINK "
            "near the top of the code, or run the script with a CSV file path."
        )

    output_xlsx = Path(args.output)

    raw_rows = read_csv_rows(input_source)
    cleaned_rows = clean_student_rows(raw_rows)
    create_workbook(cleaned_rows, output_xlsx)

    print(f"Created: {output_xlsx.resolve()}")


if __name__ == "__main__":
    main()
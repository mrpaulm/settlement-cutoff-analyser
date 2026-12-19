#!/usr/bin/env python3
"""Add settlement cut-off columns to a customer trade file (CSV, TSV, XML,
Excel .xlsx/.xlsm, or pasted text saved as .txt).

Original data is preserved exactly; new columns are appended on the right
(CSV/TSV/TXT: appended to each raw line; XML: appended as child elements;
Excel: appended as new cells beside the header row, original cells untouched).

Usage:
  python add_cutoff_columns.py --input trades.csv [--output out.csv]
         [--reference Settlement_Cut_Off_Times.xlsx] [options]

Prints a JSON summary on stdout.  Exit codes: 0 = file produced (rows may be
flagged), 2 = could not process (bad format, missing columns, ...).
Requires: Python 3.8+, openpyxl.
"""
import argparse, csv, datetime as dt, difflib, io, json, os, re, sys
import xml.etree.ElementTree as ET
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_REF = os.path.join(HERE, "..", "assets", "Settlement_Cut_Off_Times.xlsx")

NEW_COLS = [
    "Cutoff_Time_Customer_Local",   # HH:MM, 24h, in the customer's time zone
    "Cutoff_Day_vs_Market",         # Same / Next / Previous calendar day vs market
    "Cutoff_Hours_Difference",      # customer clock minus market clock, hours
    "Cutoff_Market_Event_Used",     # market | event | market-local time
    "Cutoff_Confidence",            # High / Medium / Low (from Sources sheet)
    "Cutoff_Status",                # OK, or why the row could not be calculated
]


class Fatal(Exception):
    pass


def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower().replace("&", "and"))


def norm_words(s):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", str(s).lower())).strip()


# ----------------------------------------------------------------- reference
MARKET_ALIASES = {
    "CREST": ["euroclear uk", "euroclear uk and ireland", "euroclear uk and international", "eui"],
    "T2S": ["target2 securities", "target 2 securities"],
    "EUROCLEAR BANK": ["euroclear bank sa", "eb"],
    "EUROCLEAR SWEDEN": ["euroclear sverige"],
    "SIX SIS": ["six", "sis", "six securities services"],
    "DTC": ["dtcc", "depository trust company", "depository trust and clearing"],
    "FEDWIRE SECURITIES": ["fedwire", "fedwire book entry", "fed book entry"],
    "CDS": ["cdsx", "cds clearing"],
    "CAJA DE VALORES": ["caja"],
    "CHESS": ["asx", "asx settlement"],
    "BOJ-NET": ["bojnet"],
    "CCASS": ["hkscc", "hkex"],
    "SGX CDP": ["cdp", "sgx"],
    "NZCLEAR": ["nz clear", "nzx"],
    "BURSA DEPOSITORY": ["bursa", "bursa malaysia depository"],
}

# abbreviation -> (a location that exists in / maps to the workbook, is-daylight-label)
TZ_ABBREV = {
    "utc": ("london", 0), "gmt": ("london", 0), "wet": ("london", 0), "z": ("london", 0),
    "bst": ("london", 1),
    "cet": ("paris", 0), "cest": ("paris", 1),
    "eet": ("johannesburg", 0), "eest": ("johannesburg", 1), "sast": ("johannesburg", 0),
    "msk": ("moscow", 0), "trt": ("istanbul", 0),
    "est": ("new york", 0), "edt": ("new york", 1),
    "pst": ("los angeles", 0), "pdt": ("los angeles", 1),
    "cdt": ("chicago", 1),
    "jst": ("tokyo", 0), "kst": ("seoul", 0),
    "hkt": ("hk", 0), "sgt": ("singapore", 0), "myt": ("singapore", 0),
    "wib": ("jakarta", 0), "ict": ("bangkok", 0),
    "aest": ("sydney", 0), "aedt": ("sydney", 1),
    "nzst": ("auckland", 0), "nzdt": ("auckland", 1),
    "brt": ("sao paulo", 0), "art": ("buenos aires", 0), "gst": ("dubai", 0),
}
AMBIGUOUS_TZ = {
    "cst": "CST could be US Central, China or Cuba",
    "ist": "IST could be India, Ireland or Israel",
    "ast": "AST could be Arabia or Atlantic",
    "pt": "no city given", "et": "no city given", "ct": "no city given",
}
# place names not in the workbook's 'Example Locations' -> a location that is
TZ_LOCATION_ALIASES = {
    "kolkata": "mumbai", "calcutta": "mumbai", "new delhi": "mumbai", "india": "mumbai",
    "shanghai": "china", "beijing": "china", "hong kong": "hk", "hongkong": "hk",
    "brasilia": "sao paulo", "brazil": "sao paulo", "argentina": "buenos aires",
    "uk": "london", "united kingdom": "london", "dublin": "london", "lisbon": "london",
    "madrid": "paris", "rome": "paris", "amsterdam": "paris", "zurich": "paris",
    "frankfurt": "paris", "stockholm": "paris", "brussels": "paris", "geneva": "paris",
    "toronto": "new york", "nyc": "new york", "washington": "new york",
    "san francisco": "los angeles", "tel aviv": "istanbul", "kuala lumpur": "singapore",
    "taipei": "china", "manila": "china", "abu dhabi": "dubai",
    "cape town": "johannesburg", "nairobi": "istanbul",
    "melbourne": "sydney", "canberra": "sydney", "wellington": "auckland",
}


def _cell_time(v):
    if isinstance(v, (dt.datetime, dt.time)):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)) and 0 <= v < 1:
        return round(v * 1440)
    m = re.match(r"^\s*(\d{1,2}):(\d{2})", str(v))
    if m:
        return int(m.group(1)) * 60 + int(m.group(2))
    raise Fatal(f"Cannot read cut-off time value {v!r} in the reference workbook")


def _sheet_rows(wb, name):
    if name not in wb.sheetnames:
        raise Fatal(f"Reference workbook has no sheet named '{name}'")
    rows = list(wb[name].iter_rows(values_only=True))
    return [norm(h) for h in rows[0]], rows[1:]


def _col(hdr, *names):
    for n in names:
        if norm(n) in hdr:
            return hdr.index(norm(n))
    for i, h in enumerate(hdr):  # prefix match, e.g. 'utcoffsethoursedit...'
        if any(h.startswith(norm(n)) for n in names):
            return i
    raise Fatal(f"Reference workbook: cannot find a column like {names[0]!r}")


class Reference:
    def __init__(self, path, overrides=None):
        import openpyxl
        if not os.path.exists(path):
            raise Fatal(f"Reference workbook not found: {path}")
        self.path = os.path.abspath(path)
        self.modified = dt.datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec="seconds")
        wb = openpyxl.load_workbook(path, data_only=False)

        h, rows = _sheet_rows(wb, "Time Zones")
        i_def, i_loc, i_off = _col(h, "Time Zone Definition"), _col(h, "Example Locations"), _col(h, "UTC Offset")
        self.tz = {}            # definition -> offset hours
        self.tz_keys = {}       # normalised alias -> definition
        for r in rows:
            if r[i_def] is None:
                continue
            d = str(r[i_def]).strip()
            self.tz[d] = float(r[i_off])
            self.tz_keys[norm(d)] = d
            for loc in str(r[i_loc] or "").split(","):
                if loc.strip():
                    self.tz_keys.setdefault(norm(loc), d)

        h, rows = _sheet_rows(wb, "Markets")
        i_m, i_o, i_op = _col(h, "Securities Market"), _col(h, "Market UTC Offset"), _col(h, "Operator")
        self.market_offset, self.market_keys = {}, {}
        for r in rows:
            if r[i_m] is None:
                continue
            m = str(r[i_m]).strip()
            self.market_offset[m.upper()] = float(r[i_o])
            self.market_keys[norm(m)] = m.upper()
            op = re.split(r"[(/]", str(r[i_op] or ""))[0].strip()
            if op:
                self.market_keys.setdefault(norm(op), m.upper())
        for m, al in MARKET_ALIASES.items():
            if m in self.market_offset:
                for a in al:
                    self.market_keys.setdefault(norm(a), m)

        h, rows = _sheet_rows(wb, "Cut Off Times")
        i_m, i_e, i_c = _col(h, "Securities Market"), _col(h, "Market Event"), _col(h, "Cut-Off")
        self.events = defaultdict(list)   # market -> [event names] (document order)
        self.cutoff = {}                  # (market, event) -> minutes after midnight, market local
        self.conflicts = []
        for r in rows:
            if r[i_m] is None or r[i_e] is None or r[i_c] is None:
                continue
            key = (str(r[i_m]).strip().upper(), str(r[i_e]).strip())
            mins = _cell_time(r[i_c])
            if key not in self.cutoff:
                self.cutoff[key] = mins
                self.events[key[0]].append(key[1])
            elif self.cutoff[key] != mins:
                self.conflicts.append(f"{key[0]} / {key[1]} has different cut-off times on different rows")
        unknown = [m for m in self.events if m not in self.market_offset]
        if unknown:
            raise Fatal(f"Markets in 'Cut Off Times' missing from the 'Markets' sheet: {unknown}")

        self.confidence = {}
        if "Sources" in wb.sheetnames:
            h, rows = _sheet_rows(wb, "Sources")
            i_m, i_e, i_cf = _col(h, "Securities Market"), _col(h, "Market Event"), _col(h, "Confidence")
            for r in rows:
                if r[i_m] and r[i_e]:
                    self.confidence[(str(r[i_m]).strip().upper(), str(r[i_e]).strip())] = str(r[i_cf] or "")

        for spec in overrides or []:      # NAME=hours, for daylight saving etc.
            name, _, val = spec.rpartition("=")
            try:
                hrs = float(val)
            except ValueError:
                raise Fatal(f"--offset-override must look like NAME=HOURS, got {spec!r}")
            k = norm(name)
            if k in self.market_keys:
                self.market_offset[self.market_keys[k]] = hrs
            elif k in self.tz_keys:
                self.tz[self.tz_keys[k]] = hrs
            else:
                raise Fatal(f"--offset-override: {name!r} is neither a market nor a time zone in the workbook")

    # --- lookups -----------------------------------------------------------
    def find_market(self, text):
        k = norm(text)
        if k in self.market_keys:
            return self.market_keys[k], None
        close = difflib.get_close_matches(str(text).upper(), list(self.market_offset), n=3, cutoff=0.6)
        hint = f" Closest: {', '.join(close)}." if close else ""
        return None, f"Unknown market '{text}'.{hint} Known markets: {', '.join(sorted(self.market_offset))}"

    def resolve_tz(self, text):
        """-> (offset_hours, label, warning, error)"""
        raw = str(text).strip()
        if not raw:
            return None, None, None, "Time zone is blank"
        k = norm(raw)
        if k in self.tz_keys:
            d = self.tz_keys[k]
            return self.tz[d], d, None, None
        low = raw.lower().replace("\u2212", "-")
        m = re.match(r"^(?:utc|gmt)?\s*([+-])\s*(\d{1,2})(?::?(\d{2}))?$", low)
        if m:
            off = (int(m.group(2)) + int(m.group(3) or 0) / 60) * (-1 if m.group(1) == "-" else 1)
            return off, f"UTC{off:+g} (as given)", None, None
        if low in AMBIGUOUS_TZ:
            return None, None, None, f"Time zone '{raw}' is ambiguous ({AMBIGUOUS_TZ[low]}); use a city or UTC offset"
        if low in TZ_ABBREV:
            loc, dst = TZ_ABBREV[low]
            d = self.tz_keys.get(norm(loc))
            if d:
                warn = (f"'{raw}' is a daylight-time label but the workbook offset for {d} is standard time"
                        if dst else None)
                return self.tz[d], d, warn, None
        for cand in (raw.split("/")[-1].replace("_", " "), raw.replace("_", " ")):
            kk = norm(cand)
            if kk in self.tz_keys:
                d = self.tz_keys[kk]
                return self.tz[d], d, None, None
            alias = TZ_LOCATION_ALIASES.get(norm_words(cand))
            if alias and norm(alias) in self.tz_keys:
                d = self.tz_keys[norm(alias)]
                return self.tz[d], d, None, None
        return None, None, None, (f"Unrecognised time zone '{raw}'. Use a city/zone from the workbook "
                                  f"(e.g. 'London', 'Tokyo Seoul') or a UTC offset like 'UTC+1'")


# ----------------------------------------------------------- event selection
def norm_type(v):
    s = str(v or "").strip().lower()
    if not s:
        return None
    if re.search(r"fop|free", s):
        return "FOP"
    if re.search(r"dvp|rvp|dap|rap|against|versus|vs ?payment|payment", s):
        return "DVP"
    return "OTHER"


def event_currencies(ev):
    m = re.search(r"\(([^)]*)\)", ev)
    return [t for t in re.split(r"[/,\s]+", m.group(1)) if re.fullmatch(r"[A-Z]{3}", t)] if m else []


def select_event(ref, market, stype_raw, ccy, default_type, choices):
    events = ref.events.get(market, [])
    if not events:
        return None, f"No cut-off times are defined for {market} in the workbook"
    stype = norm_type(stype_raw) or default_type
    if (market, stype) in choices:
        ev = choices[(market, stype)]
        if ev not in events:
            return None, f"--event-choice names '{ev}', which is not an event of {market}: {events}"
        return ev, None
    if stype in ("DVP", "FOP"):
        cands = [e for e in events if e.upper().startswith(stype)]
        if not cands:   # markets that publish a single same-day close
            cands = [e for e in events if e.lower().startswith("same-day close")]
            if not cands:
                return None, f"{market} has no {stype} cut-off in the workbook (events: {', '.join(events)})"
    elif stype == "OTHER":
        cands = [e for e in events if norm(e) == norm(stype_raw)] or \
                [e for e in events if norm(stype_raw) in norm(e)]
        if not cands:
            return None, f"Settlement type '{stype_raw}' not understood (events: {', '.join(events)})"
    else:
        cands = list(events)
    if len(cands) > 1 and (ccy or "").strip():
        ccy = ccy.strip().upper()
        hit = [e for e in cands if ccy in event_currencies(e)]
        if hit:
            cands = hit
        elif all(event_currencies(e) for e in cands):
            return None, f"{market} has no {stype or ''} cut-off for currency {ccy} (available: {', '.join(cands)})"
    if len(cands) == 1:
        return cands[0], None
    why = "settlement type missing" if stype is None else "several cut-offs apply"
    return None, (f"Ambiguous: {why} for {market}. Options: {', '.join(cands)}. "
                  f"Add a settlement type / currency column, or use --event-choice")


def calculate(ref, market, event, cust_off):
    mkt_off = ref.market_offset[market]
    total = round(ref.cutoff[(market, event)] + (cust_off - mkt_off) * 60)
    day = "Next" if total >= 1440 else "Previous" if total < 0 else "Same"
    t = total % 1440
    return f"{t // 60:02d}:{t % 60:02d}", day, cust_off - mkt_off


# ------------------------------------------------------------- column roles
ROLE_NAMES = {
    "market": ["market", "securitiesmarket", "settlementmarket", "csd", "depository", "settlementlocation",
               "placeofsettlement", "pset", "psett", "settlementsystem", "settlementvenue", "settlementplace"],
    "type": ["settlementtype", "settlementmethod", "dvpfop", "dvporfop", "deliverytype", "settlementinstructiontype",
             "instructiontype", "paymenttype", "settlementevent", "marketevent", "event", "settlementmode",
             "deliverymethod", "settlementbasis"],
    "tz": ["timezone", "customertimezone", "clienttimezone", "localtimezone", "tz", "customertz", "clienttz",
           "customerlocation", "clientlocation", "location", "utcoffset", "customerutcoffset", "localutcoffset",
           "customertimezoneindicator", "timezoneindicator"],
    "ccy": ["currency", "settlementcurrency", "ccy", "settlementccy", "cashcurrency", "paymentcurrency"],
}


def detect_roles(headers, forced):
    roles, notes = {}, []
    nh = [norm(h) for h in headers]
    for role, names in ROLE_NAMES.items():
        if forced.get(role):
            f = norm(forced[role])
            if f not in nh:
                raise Fatal(f"--{role}-col '{forced[role]}' is not a column. Columns: {headers}")
            roles[role] = headers[nh.index(f)]
            continue
        hits = [n for n in names if n in nh]          # in priority order
        if hits:
            roles[role] = headers[nh.index(hits[0])]
            others = [headers[nh.index(n)] for n in hits[1:]]
            if others:
                notes.append(f"Several columns could be the {role} column; used '{roles[role]}' "
                             f"(others: {others})")
    missing = [r for r in ("market", "tz") if r not in roles]
    if missing:
        label = {"market": "securities market (e.g. 'Market')", "tz": "customer time zone (e.g. 'Time Zone')"}
        raise Fatal("Could not identify required column(s): " + ", ".join(label[m] for m in missing) +
                    f". Columns found: {headers}. Re-label the columns or pass "
                    "--market-col / --tz-col / --type-col / --currency-col.")
    return roles, notes


class Stats:
    def __init__(self):
        self.ok = 0
        self.flagged = []
        self.warnings = defaultdict(int)
        self.low = 0
        self.rows = 0
        self.notes = []


def process_record(ref, get, roles, opts, stats, rownum):
    stats.rows += 1
    status, vals = "OK", ["", "", "", "", ""]
    try:
        market, err = ref.find_market(get(roles["market"]))
        if err:
            raise ValueError(err)
        off, label, warn, err = ref.resolve_tz(get(roles["tz"]))
        if err:
            raise ValueError(err)
        ev, err = select_event(ref, market, get(roles["type"]) if "type" in roles else "",
                               get(roles["ccy"]) if "ccy" in roles else "", opts.default_type, opts.choices)
        if err:
            raise ValueError(err)
        t, day, diff = calculate(ref, market, ev, off)
        conf = ref.confidence.get((market, ev), "")
        mt = ref.cutoff[(market, ev)]
        vals = [t, day, f"{diff:g}", f"{market} | {ev} | {mt // 60:02d}:{mt % 60:02d} market local", conf]
        if warn:
            status = "OK - WARNING: " + warn
            stats.warnings[warn] += 1
        stats.ok += 1
        stats.low += conf.lower() == "low"
    except ValueError as e:
        status = "NOT CALCULATED: " + str(e)
        stats.flagged.append({"row": rownum, "reason": str(e)})
    return vals + [status]


# ----------------------------------------------------------------- CSV / TSV
def decode(raw):
    if raw.startswith(b"\xef\xbb\xbf"):      # keep a BOM only if the customer's file had one
        return raw.decode("utf-8-sig"), "utf-8-sig"
    for enc in ("utf-8", "cp1252"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1"), "latin-1"


def _fmt(vals, delim):
    s = io.StringIO()
    csv.writer(s, delimiter=delim, lineterminator="").writerow(vals)
    return s.getvalue()


def _unique(cols, existing):
    taken, res = set(existing), []
    for c in cols:
        n, i = c, 2
        while n in taken:
            n, i = f"{c}_{i}", i + 1
        taken.add(n)
        res.append(n)
    return res


def run_delimited(path, out, ref, opts, stats):
    text, enc = decode(open(path, "rb").read())
    if not text.strip():
        raise Fatal("The trade file is empty")
    ext = os.path.splitext(path)[1].lower()
    first = text.split("\n", 1)[0]
    if ext in (".tsv", ".tab") or (ext == ".txt" and "\t" in first):
        delim = "\t"
    else:
        try:
            delim = csv.Sniffer().sniff(first, delimiters=",;|\t").delimiter
        except csv.Error:
            delim = ","
    lines = [l for l in re.split(r"(?<=\n)", text) if l != ""]
    reader = csv.reader(lines, delimiter=delim)
    out_lines, prev, headers, roles = [], 0, None, {}
    for rec in reader:
        raw_rec = "".join(lines[prev:reader.line_num])
        prev = reader.line_num
        body = raw_rec.rstrip("\r\n")
        ending = raw_rec[len(body):]
        if headers is None:
            headers = [h.strip() for h in rec]
            roles, stats.notes = detect_roles(headers, opts.forced)
            out_lines.append(body + delim + _fmt(_unique(NEW_COLS, headers), delim) + ending)
            continue
        if not rec:                       # blank line: keep untouched
            out_lines.append(raw_rec)
            continue

        def get(name, rec=rec):
            i = headers.index(name)
            return rec[i].strip() if i < len(rec) else ""
        vals = process_record(ref, get, roles, opts, stats, reader.line_num)
        pad = delim * max(0, len(headers) - len(rec))
        out_lines.append(body + pad + delim + _fmt(vals, delim) + ending)
    if headers is None:
        raise Fatal("No header row found in trade file")
    with open(out, "wb") as f:
        f.write("".join(out_lines).encode(enc))
    stats.format = "tsv" if delim == "\t" else f"csv (delimiter {delim!r})"
    stats.roles = roles


# ----------------------------------------------------------------------- XML
def _local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def find_records(root, forced_tag):
    cands = defaultdict(list)
    for el in root.iter():
        if not isinstance(el.tag, str) or el is root:
            continue
        n_fields = len(el.attrib) + sum(1 for c in el if isinstance(c.tag, str) and len(c) == 0)
        if (forced_tag and _local(el.tag) == forced_tag) or (not forced_tag and n_fields >= 2):
            cands[_local(el.tag)].append(el)
    if not cands:
        raise Fatal("Could not find repeating trade records in the XML. Pass --xml-record-tag.")
    tag = forced_tag or max(cands, key=lambda t: len(cands[t]))
    return tag, cands[tag]


def run_xml(path, out, ref, opts, stats):
    raw = open(path, "rb").read()
    try:
        for p, u in dict(ev for _, ev in ET.iterparse(io.BytesIO(raw), events=("start-ns",))).items():
            ET.register_namespace(p, u)
        parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True))
        tree = ET.ElementTree(ET.fromstring(raw, parser=parser))
    except ET.ParseError as e:
        raise Fatal(f"XML could not be parsed: {e}")
    tag, records = find_records(tree.getroot(), opts.xml_record_tag)
    headers = []
    for r in records:
        for k in list(r.attrib) + [_local(c.tag) for c in r if isinstance(c.tag, str) and len(c) == 0]:
            if k not in headers:
                headers.append(k)
    roles, stats.notes = detect_roles(headers, opts.forced)
    cols = _unique(NEW_COLS, headers)
    for i, r in enumerate(records, 1):
        def get(name, r=r):
            if name in r.attrib:
                return r.attrib[name].strip()
            for c in r:
                if isinstance(c.tag, str) and _local(c.tag) == name:
                    return (c.text or "").strip()
            return ""
        vals = process_record(ref, get, roles, opts, stats, i)
        ns = r.tag[: r.tag.index("}") + 1] if r.tag.startswith("{") else ""
        pretty = bool(len(r)) and r.text is not None and not r.text.strip()
        inner, closing = (r.text, r[-1].tail) if pretty else (None, None)
        for name, v in zip(cols, vals):
            el = ET.Element(ns + name)
            el.text = v
            if pretty:                    # keep the file's indentation style
                r[-1].tail = inner
                el.tail = closing
            r.append(el)
    tree.write(out, encoding="utf-8", xml_declaration=True if raw.lstrip().startswith(b"<?xml") else None)
    stats.format = f"xml (record element <{tag}>, {len(records)} records)"
    stats.roles = roles


# --------------------------------------------------------------------- Excel
def run_excel(path, out, ref, opts, stats):
    import openpyxl
    from copy import copy
    from openpyxl.utils import get_column_letter
    try:
        wb = openpyxl.load_workbook(path, keep_vba=path.lower().endswith(".xlsm"))   # formulas kept
        wbv = openpyxl.load_workbook(path, data_only=True)                           # values to read
    except Exception as e:
        raise Fatal(f"The Excel file could not be opened ({e}). Is it password-protected or corrupt?")
    names = [opts.sheet] if opts.sheet else wb.sheetnames
    found, first_err = None, None
    for name in names:
        if name not in wb.sheetnames:
            raise Fatal(f"No sheet named '{name}'. Sheets in the file: {wb.sheetnames}")
        wsv = wbv[name]
        for hr in range(1, min(wsv.max_row, 30) + 1):       # header need not be on row 1
            vals = [wsv.cell(hr, c).value for c in range(1, wsv.max_column + 1)]
            last = max((i for i, v in enumerate(vals, 1) if v not in (None, "")), default=0)
            if last < 2:
                continue
            headers = [str(v).strip() if v is not None else "" for v in vals[:last]]
            try:
                roles, notes = detect_roles(headers, opts.forced)
            except Fatal as e:
                first_err = first_err or f"Sheet '{name}', row {hr}: {e}"
                continue
            found = (name, hr, headers, last, roles, notes)
            break
        if found:
            break
    if not found:
        raise Fatal("Could not find a labelled header row with market and time zone columns in "
                    f"sheet(s) {names}. {first_err or ''} Use --sheet to choose the sheet.")
    name, hr, headers, last, roles, notes = found
    ws, wsv = wb[name], wbv[name]
    stats.notes = notes + [
        "Excel output: original cells are unchanged, but features openpyxl cannot carry over "
        "(charts, pivot tables, some images) may not survive; the original file was not modified."]
    cols = _unique(NEW_COLS, headers)
    style = ws.cell(hr, last)._style
    for i, c in enumerate(cols, 1):
        cell = ws.cell(hr, last + i, c)
        cell._style = copy(style)
        ws.column_dimensions[get_column_letter(last + i)].width = 48 if "Event" in c else 20 if "Status" not in c else 60
    idx = {}
    for i, h in enumerate(headers, 1):
        idx.setdefault(h, i)
    for r in range(hr + 1, wsv.max_row + 1):
        if all(wsv.cell(r, c).value in (None, "") for c in range(1, last + 1)):
            continue                                        # blank row: leave alone

        def get(col, r=r):
            v = wsv.cell(r, idx[col]).value
            return "" if v is None else str(v).strip()
        vals = process_record(ref, get, roles, opts, stats, r)
        for i, v in enumerate(vals, 1):
            if v == "":
                v = None
            elif i == 3:
                v = float(v)                                # hours difference as a real number
            ws.cell(r, last + i, v)
    wb.save(out)
    stats.format = f"excel (sheet '{name}', header on row {hr})"
    stats.roles = roles


# ---------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", required=True)
    ap.add_argument("--output")
    ap.add_argument("--reference", default=DEFAULT_REF)
    ap.add_argument("--market-col")
    ap.add_argument("--tz-col")
    ap.add_argument("--type-col")
    ap.add_argument("--currency-col")
    ap.add_argument("--default-type", choices=["DVP", "FOP"], help="used when a row has no settlement type")
    ap.add_argument("--offset-override", action="append", help="NAME=HOURS, e.g. Sydney=11 or CHESS=11")
    ap.add_argument("--event-choice", action="append", help="MARKET:TYPE=Event name")
    ap.add_argument("--xml-record-tag")
    ap.add_argument("--sheet", help="Excel only: sheet name (default: first sheet with a usable header row)")
    opts = ap.parse_args()
    opts.forced = {"market": opts.market_col, "tz": opts.tz_col, "type": opts.type_col, "ccy": opts.currency_col}
    opts.choices = {}
    try:
        for c in opts.event_choice or []:
            left, _, ev = c.partition("=")
            m, _, t = left.partition(":")
            opts.choices[(m.strip().upper(), t.strip().upper())] = ev.strip()
        ext = os.path.splitext(opts.input)[1].lower()
        if ext not in (".csv", ".tsv", ".tab", ".txt", ".xml", ".xlsx", ".xlsm"):
            hint = (" Old Excel formats (.xls, .xlsb) are not supported: open the file and use "
                    "File > Save As > Excel Workbook (.xlsx).") if ext in (".xls", ".xlsb") else ""
            raise Fatal(f"Unsupported file type '{ext}'. Accepted: CSV, tab-delimited (TSV/TXT), XML, "
                        f"Excel (.xlsx/.xlsm) or pasted text saved as .txt.{hint}")
        if not os.path.exists(opts.input):
            raise Fatal(f"Trade file not found: {opts.input}")
        out = opts.output or os.path.splitext(opts.input)[0] + "_with_cutoffs" + ext
        ref = Reference(opts.reference, opts.offset_override)
        stats = Stats()
        {".xml": run_xml, ".xlsx": run_excel, ".xlsm": run_excel}.get(ext, run_delimited)(
            opts.input, out, ref, opts, stats)
    except Fatal as e:
        print(json.dumps({"ok": False, "error": str(e)}, indent=2))
        sys.exit(2)
    print(json.dumps({
        "ok": True, "output_file": os.path.abspath(out), "format": stats.format,
        "columns_detected": stats.roles, "columns_added": _unique(NEW_COLS, []),
        "rows": stats.rows, "calculated": stats.ok, "not_calculated": len(stats.flagged),
        "low_confidence_rows": stats.low, "flagged": stats.flagged[:50],
        "warnings": dict(stats.warnings), "notes": stats.notes + ref.conflicts,
        "reference_workbook": ref.path, "reference_last_modified": ref.modified,
        "offset_overrides": opts.offset_override or [],
    }, indent=2))


if __name__ == "__main__":
    main()

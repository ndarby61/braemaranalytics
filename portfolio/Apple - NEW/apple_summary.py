#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
apple_summary.py
================
Turns Apple's law-enforcement XLSX returns (device/IMEI response + account/DSID
response) into a short, readable summary for the investigating officer.

USAGE
    python apple_summary.py  file1.xlsx file2.xlsx          (any number of files)
    python apple_summary.py  C:\\path\\to\\folder              (every .xlsx in it)
    python apple_summary.py                                   (every .xlsx in the current folder)
    python apple_summary.py  files... -o C:\\output\\folder    (choose where reports go)

    On Windows you can also drag the XLSX files onto this script.

OUTPUT
    APPLE_SUMMARY_<DSID>_<timestamp>.docx   (needs python-docx; skipped if missing)
    APPLE_SUMMARY_<DSID>_<timestamp>.txt    (always written)

REQUIRES   Python 3.8+ and openpyxl  (pip install openpyxl)
OPTIONAL   python-docx               (pip install python-docx)  -> Word output

Everything runs locally. Nothing is sent anywhere, and no IP look-ups are made.
All times are converted to UTC (UK local time is shown alongside during BST).
"""
import sys
import os
import re
import glob
import argparse
import ipaddress
import datetime as dt
from collections import defaultdict, Counter

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("This tool needs openpyxl.  Install it with:  pip install openpyxl")

# --------------------------------------------------------------------------
# SETTINGS you may want to change
# --------------------------------------------------------------------------
MARKING = "OFFICIAL-SENSITIVE"      # shown in header/footer of the Word file
TOP_IPS = 10                        # rows in the main-body IP table
TOP_CONTACTS = 12                   # rows in the main-body contacts table
RECENT_RUNS = 12                    # rows in the recent connection timeline

# Words used to flag apps that may justify further enquiries with other providers
APP_FLAGS = {
    "Messaging / social": ["whatsapp", "instagram", "messenger", "facebook", "snapchat",
                           "tiktok", "telegram", "signal", "viber", "discord", "twitter",
                           "linkedin", "reddit", "pinterest", "bumble", "tinder",
                           "hinge", "grindr", "skype", "teams", "zoom", "kik", "wechat",
                           "threads", "bereal", "gmail", "outlook"],
    "Maps / location / travel": ["maps", "waze", "life360", "find my", "citymapper", "uber",
                                 "bolt", "trainline", "tfl", "national rail", "google earth"],
}

# Common iPhone identifiers -> marketing names (anything else is shown raw)
MODEL_NAMES = {
    "iPhone12,1": "iPhone 11", "iPhone12,3": "iPhone 11 Pro", "iPhone12,5": "iPhone 11 Pro Max",
    "iPhone13,1": "iPhone 12 mini", "iPhone13,2": "iPhone 12", "iPhone13,3": "iPhone 12 Pro",
    "iPhone13,4": "iPhone 12 Pro Max", "iPhone14,4": "iPhone 13 mini", "iPhone14,5": "iPhone 13",
    "iPhone14,2": "iPhone 13 Pro", "iPhone14,3": "iPhone 13 Pro Max", "iPhone14,6": "iPhone SE (3rd gen)",
    "iPhone14,7": "iPhone 14", "iPhone14,8": "iPhone 14 Plus", "iPhone15,2": "iPhone 14 Pro",
    "iPhone15,3": "iPhone 14 Pro Max", "iPhone15,4": "iPhone 15", "iPhone15,5": "iPhone 15 Plus",
    "iPhone16,1": "iPhone 15 Pro", "iPhone16,2": "iPhone 15 Pro Max", "iPhone17,1": "iPhone 16 Pro",
    "iPhone17,2": "iPhone 16 Pro Max", "iPhone17,3": "iPhone 16", "iPhone17,4": "iPhone 16 Plus",
}

UTC = dt.timezone.utc


# --------------------------------------------------------------------------
# Time handling (no external tz database needed - works on locked-down Windows)
# --------------------------------------------------------------------------
def _nth_sunday(y, m, n):
    """n=1 first Sunday, n=2 second, n=-1 last Sunday of the month."""
    if n > 0:
        d = dt.date(y, m, 1)
        d += dt.timedelta(days=(6 - d.weekday()) % 7)
        return d + dt.timedelta(weeks=n - 1)
    nxt = dt.date(y + (m == 12), m % 12 + 1, 1)
    d = nxt - dt.timedelta(days=1)
    return d - dt.timedelta(days=(d.weekday() + 1) % 7)


def us_pacific_offset(naive):
    y = naive.year
    start = dt.datetime.combine(_nth_sunday(y, 3, 2), dt.time(2))
    end = dt.datetime.combine(_nth_sunday(y, 11, 1), dt.time(2))
    return -7 if start <= naive < end else -8


def uk_is_bst(naive_utc):
    y = naive_utc.year
    return (dt.datetime.combine(_nth_sunday(y, 3, -1), dt.time(1)) <= naive_utc <
            dt.datetime.combine(_nth_sunday(y, 10, -1), dt.time(1)))


ABBR = {"UTC": 0, "GMT": 0, "Z": 0, "BST": 1, "PST": -8, "PDT": -7, "EST": -5, "EDT": -4,
        "CET": 1, "CEST": 2}
MON = {m: i for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), 1)}


def to_utc(naive, zone):
    z = (zone or "GMT").upper()
    if z in ("PT", "PST/PDT", "PACIFIC"):
        off = us_pacific_offset(naive)
    elif z in ABBR:
        off = ABBR[z]
    else:
        m = re.fullmatch(r"([+-])(\d{2}):?(\d{2})", z)
        off = (1 if m.group(1) == "+" else -1) * (int(m.group(2)) + int(m.group(3)) / 60) if m else 0
    return (naive - dt.timedelta(hours=off)).replace(tzinfo=UTC)


def _mk(y, mo, d, H, M, S, frac, zone, hint):
    micro = int((frac or "0").ljust(6, "0")[:6])
    naive = dt.datetime(int(y), int(mo), int(d), int(H), int(M), int(S or 0), micro)
    return to_utc(naive, zone or hint)


def parse_time(v, hint="GMT"):
    """Return an aware UTC datetime, or None. `hint` = timezone named in the sheet header."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return to_utc(v.replace(tzinfo=None), hint)
    if isinstance(v, (int, float)) and v > 1e9:
        return dt.datetime.fromtimestamp(v / 1000 if v > 1e11 else v, UTC)
    s = clean(v).strip('"')
    if not s:
        return None
    # Thu Feb 06 14:56:42.705 PST 2025
    m = re.search(r"([A-Za-z]{3}) (\d{1,2}) (\d{2}):(\d{2}):(\d{2})(?:\.(\d+))? ([A-Z]{2,4}) (\d{4})", s)
    if m and m.group(1) in MON:
        mon, d, H, M, S, frac, z, y = m.groups()
        return _mk(y, MON[mon], d, H, M, S, frac, z, hint)
    # 2025-02-05 02:35:07.960 PST   /  2025-02-05T02:35:07Z  /  2025-02-05 18:44:33
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?\s*(Z|[A-Z]{2,4}|[+-]\d{2}:?\d{2})?$", s)
    if m:
        y, mo, d, H, M, S, frac, z = m.groups()
        return _mk(y, mo, d, H, M, S, frac, z, hint)
    # Wed, 03 Aug 22 09:46(PT)
    m = re.match(r"(?:\w{3},\s*)?(\d{1,2}) ([A-Za-z]{3}) (\d{2,4}) (\d{2}):(\d{2})(?::(\d{2}))?\s*\(?([A-Z]{2,4})?\)?", s)
    if m and m.group(2) in MON:
        d, mon, y, H, M, S, z = m.groups()
        y = int(y) + (2000 if int(y) < 100 else 0)
        return _mk(y, MON[mon], d, H, M, S, None, z, hint)
    # 05-February-2025 14:58:00 PST
    m = re.match(r"(\d{1,2})-([A-Za-z]+)-(\d{4}) (\d{2}):(\d{2}):(\d{2})\s*([A-Z]{2,4})?", s)
    if m and m.group(2)[:3] in MON:
        d, mon, y, H, M, S, z = m.groups()
        return _mk(y, MON[mon[:3]], d, H, M, S, None, z, hint)
    return None


def ft(t):
    return t.strftime("%Y-%m-%d %H:%M:%S") if t else ""


def ft_uk(t):
    """UTC string, plus UK local time when UK is on BST."""
    if not t:
        return ""
    s = ft(t) + " UTC"
    if uk_is_bst(t.replace(tzinfo=None)):
        s += " (%s BST)" % (t + dt.timedelta(hours=1)).strftime("%H:%M:%S")
    return s


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------
def clean(v):
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return str(v)
    s = str(v).replace("_x000D_", " ").replace("\r", " ").replace("\n", " ").replace("\t", " ")
    return re.sub(r"[ \u00a0]+", " ", s).strip()


def split_multi(v):
    if v is None:
        return []
    return [clean(p) for p in re.split(r"_x000D_|\r|\n", str(v)) if clean(p)]


def norm_key(h):
    return re.sub(r"\s+", " ", clean(h).lower()).rstrip("*").strip()


def g(row, *keys):
    """Fetch a cell by (lower-case) header name; exact match first, then 'contains'."""
    for k in keys:
        if k in row:
            return clean(row[k])
    for k in keys:
        for hk in row:
            if k in hk:
                return clean(row[hk])
    return ""


def norm_phone(*parts):
    digits = re.sub(r"\D", "", "".join(str(p) for p in parts if p))
    if not digits:
        return ""
    if digits.startswith("0044"):
        digits = digits[2:]
    if digits.startswith("440") and len(digits) >= 12:      # 44-0782... (trunk 0 left in)
        digits = "44" + digits[3:]
    if digits.startswith("44") and len(digits) >= 11:
        return "+" + digits
    if digits.startswith("0") and len(digits) >= 10:
        return "+44" + digits[1:]
    if len(digits) == 10 and digits.startswith("7"):
        return "+44" + digits
    return "+" + digits


def fmt_phone(n):
    """UK numbers as '07557 471142 (+447557471142)': local format to read, E.164 to search/copy."""
    if n.startswith("+44") and 12 <= len(n) <= 14:
        nat = "0" + n[3:]
        return "%s %s (%s)" % (nat[:5], nat[5:], n)
    return n


def phone_type(n):
    if n.startswith("+4470"):
        return "UK personal no. (070)"
    if n.startswith("+4476"):
        return "UK pager (076)"
    if n.startswith("+447"):
        return "UK mobile"
    if n.startswith("+441") or n.startswith("+442"):
        return "UK landline"
    if n.startswith("+443") or n.startswith("+448") or n.startswith("+449"):
        return "UK non-geographic"
    if n.startswith("+44"):
        return "UK other"
    return "International" if n.startswith("+") else ""


def fix_postcode(s):
    return re.sub(r"\b([A-Za-z]{1,2}\d[A-Za-z\d]? ?\d[A-Za-z]{2})\b", lambda m: m.group(1).upper(), s)


def fmt_mac(m):
    m = re.sub(r"[^0-9A-Fa-f]", "", m or "")
    return ":".join(m[i:i + 2] for i in range(0, 12, 2)).upper() if len(m) == 12 else (m or "")


def model_id(s):
    m = re.search(r"\b((?:iPhone|iPad|iPod|Watch|Mac)[A-Za-z]*\d+[,_]\d+)", s or "")
    return m.group(1).replace("_", ",") if m else ""


def model_label(mid):
    return "%s (%s)" % (mid, MODEL_NAMES[mid]) if mid in MODEL_NAMES else mid


APPLE_NET = ipaddress.ip_network("17.0.0.0/8")


def ip_info(s):
    """-> (kind, key, address) where kind = public | apple | internal | none"""
    s = clean(s).strip("[]")
    try:
        a = ipaddress.ip_address(s)
    except ValueError:
        return ("none", "", "")
    if a.version == 4:
        if a in APPLE_NET:
            return ("apple", str(a), str(a))
        return (("public" if a.is_global else "internal"), str(a), str(a))
    if a.is_global:
        return ("public", str(ipaddress.ip_network("%s/64" % a, strict=False)), str(a))
    return ("internal", str(a), str(a))


# --------------------------------------------------------------------------
# Sheet loading
# --------------------------------------------------------------------------
class Sheet:
    def __init__(self, fname, name):
        self.fname, self.name = fname, name
        self.notes, self.headers, self.rows = [], [], []
        self.nodata, self.tz, self.period, self.dsid = False, "GMT", "", ""
        self.status = ""

    @property
    def kind(self):
        n = self.name.lower()
        for key, k in (("_icloudlogs", "icloud"), ("ids_querylogs", "ids"), ("_facetime", "facetime"),
                       ("_accountdetails", "account"), ("gcrm", "gcrm"), ("registrations", "reg"),
                       ("ams subscriber", "amssub"), ("ams updates", "amsupd"),
                       ("ams transactions", "amstx"), ("idms signons", "idms"),
                       ("game center", "gamecentre"), ("device key", "key")):
            if key in n:
                return k
        return "other"


def load_sheet(fname, ws):
    sh = Sheet(fname, ws.title)
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    hdr = None
    for i, r in enumerate(rows[:40]):
        if sum(1 for c in r if clean(c)) >= 3:
            hdr = i
            break
    pre = rows if hdr is None else rows[:hdr]
    for r in pre:
        t = clean(r[0]) if r else ""
        if t:
            sh.notes.append(t)
    for n in sh.notes:
        m = re.match(r"Timezone:\s*(\S+)", n, re.I)
        if m:
            sh.tz = m.group(1)
        if n.lower().startswith("period:"):
            sh.period = n
        m = re.match(r"DSID:\s*(\d+)", n, re.I)
        if m:
            sh.dsid = m.group(1)
    m = re.match(r"(\d{8,})_", ws.title)
    if m and not sh.dsid:
        sh.dsid = m.group(1)
    if hdr is None:
        sh.nodata = any(n.lower().startswith("no data") for n in sh.notes)
        return sh
    sh.headers = [norm_key(c) for c in rows[hdr]]
    for r in rows[hdr + 1:]:
        if not any(clean(c) for c in r):
            continue
        sh.rows.append({h: (r[i] if i < len(r) else None) for i, h in enumerate(sh.headers) if h})
    return sh


# --------------------------------------------------------------------------
# Collect + analyse
# --------------------------------------------------------------------------
class Data:
    def __init__(self):
        self.sheets, self.events, self._seen = [], [], set()
        self.account, self.gcrm, self.key = {}, [], {}
        self.reg_rows, self.subs, self.historic_ips = [], [], []
        self.lookups = []            # (t, handle, devcount, ip, source)
        self.own_handles = set()
        self.periods = []            # (start_utc, end_utc) where parseable
        self.dsids = set()
        self.files = []

    def add(self, t, src, ip, kind, model="", detail="", guid="", extra=""):
        if t is None:
            return
        k = (src, t, ip, detail, model)
        if k in self._seen:
            return
        self._seen.add(k)
        self.events.append(dict(t=t, src=src, ip=clean(ip), kind=kind, model=model,
                                detail=detail, guid=guid.lower(), extra=extra))


def collect(paths):
    D = Data()
    for p in paths:
        D.files.append(os.path.basename(p))
        wb = load_workbook(p, read_only=True, data_only=True)
        for ws in wb.worksheets:
            sh = load_sheet(os.path.basename(p), ws)
            D.sheets.append(sh)
            if sh.dsid:
                D.dsids.add(sh.dsid)
            process(D, sh)
    return D


def process(D, sh):
    k, tz = sh.kind, sh.tz
    if sh.rows or sh.nodata:
        sh.status = "Parsed" if (sh.rows and k != "other") else ("No data" if sh.nodata or not sh.rows else "")
    if k == "other" and sh.rows:
        sh.status = "NOT PARSED - review manually"
    elif not sh.rows:
        sh.status = "No data"
    m = re.search(r"From (\d{1,2}-\w+-\d{4} \d{2}:\d{2}:\d{2}) (\w+) to (\d{1,2}-\w+-\d{4} \d{2}:\d{2}:\d{2}) (\w+)", sh.period)
    if m:
        D.periods.append((parse_time(m.group(1) + " " + m.group(2)), parse_time(m.group(3) + " " + m.group(4))))

    for r in sh.rows:
        if k == "icloud":
            svc = re.sub(r"^Service=", "", g(r, "service"))
            t = parse_time(re.sub(r"^timestamp=", "", g(r, "timestamp")), tz)
            dev = re.sub(r"^Device Type and OS=", "", g(r, "device type"))
            dev = re.sub(r"-INTER-PARTITION$", "", dev)
            isdev = bool(dev) and dev.lower() != "null"
            D.add(t, ("iCloud / %s (%s)" % (svc or "log", "device-originated" if isdev else "server-side")), g(r, "ip address"),
                  "device" if isdev else "server", model_id(dev), (svc + (" - " + dev if isdev else "")))
        elif k == "ids":
            t = parse_time(g(r, "_time", "time"), tz)
            src_h = g(r, "source handle").strip("[]")
            look = g(r, "lookup handle")
            cnt = g(r, "count of lookup devices")
            D.own_handles.add(src_h.lower())
            D.add(t, "iMessage lookup", g(r, "cip"), "device", model_id(g(r, "hwv")),
                  look, extra=g(r, "osv"))
            D.lookups.append((t, look, cnt, g(r, "cip"), "iMessage"))
        elif k == "facetime":
            t = parse_time(g(r, "time"), tz)
            s_h, r_h, req = g(r, "source handle"), g(r, "recipient handle"), g(r, "req")
            D.own_handles.add(s_h.lower())
            D.add(t, "FaceTime invite", g(r, "natip"), "device", model_id(g(r, "hwv")),
                  "%s %s -> %s" % (req, s_h, r_h))
            D.lookups.append((t, r_h, "", g(r, "natip"), "FaceTime (%s)" % req))
        elif k == "amsupd":
            D.add(parse_time(g(r, "create_ts"), tz), "App Store", g(r, "ip_addr_txt"), "device",
                  g(r, "device_version_nr"), g(r, "content_name"), guid=g(r, "global_unique_id"),
                  extra=g(r, "platform_version_nr"))
        elif k == "gamecentre":
            D.add(parse_time(g(r, "create_ts"), tz), "Game Center", g(r, "ip_address_txt"), "device",
                  "", g(r, "content_name"), guid=g(r, "unique_device_id"))
        elif k == "idms":
            failed = g(r, "failed_signon_ind") not in ("", "0")
            D.add(parse_time(g(r, "signon_ts"), tz), "Apple ID sign-on", g(r, "login_machine_ip_addr_txt"),
                  "device", "", g(r, "app_name") + (" [FAILED]" if failed else ""),
                  guid=g(r, "login_machine_guid_nr"))
        elif k == "account" and not D.account:
            D.account = r
            ip = g(r, "registration ip address")
            if ip:
                D.historic_ips.append((parse_time(g(r, "apple id creation date"), "PT"), ip,
                                       "Apple ID registration"))
        elif k == "gcrm":
            D.gcrm.append(r)
        elif k == "reg":
            D.reg_rows.append(r)
        elif k == "amssub":
            D.subs.append(r)
            ip = g(r, "billing_profile_create_ip")
            if ip:
                D.historic_ips.append((parse_time(g(r, "billing_profile_create_ts"), tz), ip,
                                       "Billing profile created"))
        elif k == "key" and not D.key:
            D.key = r


def analyse(D):
    A = {}
    key_guid = g(D.key, "guid").lower()
    key_serial = g(D.key, "serial_nr", "serial").upper()
    key_imei = g(D.key, "imei")
    for e in D.events:
        e["own"] = bool(key_guid and e["guid"] == key_guid)
    D.events.sort(key=lambda e: e["t"])

    # models of the requested handset (seen with its GUID), then everything else
    A["req_models"] = {e["model"] for e in D.events if e["own"] and e["model"]}
    gc = D.gcrm[0] if D.gcrm else {}
    desc = g(gc, "description")
    for mid, nm in MODEL_NAMES.items():
        if desc and nm.lower() == desc.lower():
            A["req_models"].add(mid)

    # ---- IP analysis ------------------------------------------------------
    ipstat = {}
    nonpub = Counter()
    for e in D.events:
        kind, ikey, addr = ip_info(e["ip"])
        e["ipkind"], e["ipkey"], e["addr"] = kind, ikey, addr
        if kind == "public":
            s = ipstat.setdefault(ikey, dict(first=e["t"], last=e["t"], n=0, src=Counter(),
                                             models=set(), addrs={}, dev=0))
            s["first"], s["last"] = min(s["first"], e["t"]), max(s["last"], e["t"])
            s["n"] += 1
            s["src"][e["src"]] += 1
            if e["model"]:
                s["models"].add(e["model"])
            if e["kind"] == "device":
                s["dev"] += 1
            a = s["addrs"].setdefault(addr, dict(first=e["t"], last=e["t"], n=0, src=Counter()))
            a["first"], a["last"] = min(a["first"], e["t"]), max(a["last"], e["t"])
            a["n"] += 1
            a["src"][e["src"]] += 1
        elif kind in ("apple", "internal"):
            nonpub[kind] += 1
    A["ipstat"], A["nonpub"] = ipstat, nonpub

    # ---- connection timeline: unbroken runs on one public network, tracked per handset ----
    req_model = sorted(A["req_models"])[0] if A["req_models"] else ""

    def handset(e):
        return e["model"] or (req_model if e["own"] else "")

    pub = [e for e in D.events if e["ipkind"] == "public"]
    runs, cur = [], {}
    for e in pub:
        h = handset(e)
        r = cur.get(h)
        if r and r["key"] == e["ipkey"]:
            r["to"], r["n"] = e["t"], r["n"] + 1
            r["src"][e["src"]] += 1
            r["addrs"].add(e["addr"])
        else:
            r = dict(key=e["ipkey"], frm=e["t"], to=e["t"], n=1, src=Counter({e["src"]: 1}),
                     addrs={e["addr"]}, model=h)
            runs.append(r)
            cur[h] = r
    A["runs"] = sorted(runs, key=lambda r: r["frm"])
    net_models = defaultdict(set)
    for e in pub:
        if handset(e):
            net_models[e["ipkey"]].add(handset(e))
    A["shared_nets"] = {k: v for k, v in net_models.items() if len(v) >= 2}

    # ---- latest activity per source ----------------------------------------
    bysrc = defaultdict(list)
    for e in D.events:
        bysrc[e["src"]].append(e)
    A["bysrc"] = bysrc
    dev_events = [e for e in D.events if e["kind"] == "device" and e["ipkind"] == "public"]
    A["last_device"] = max(dev_events, key=lambda e: e["t"]) if dev_events else None
    own_events = [e for e in D.events if e["own"]]
    A["last_own"] = max(own_events, key=lambda e: e["t"]) if own_events else None

    # models seen in logs
    mstat = {}
    for e in D.events:
        if e["model"]:
            m = mstat.setdefault(e["model"], dict(n=0, last=e["t"], ip=e["addr"]))
            m["n"] += 1
            if e["t"] >= m["last"]:
                m["last"], m["ip"] = e["t"], e["addr"]
    A["models"] = mstat

    # ---- contacts ----
    own = set(D.own_handles)
    acct_phones, acct_emails = account_contacts(D)
    own |= {"tel:" + p for p in acct_phones} | {"mailto:" + m.lower() for m in acct_emails}
    lk = sorted((x for x in D.lookups if x[0] and x[1]), key=lambda x: x[0])
    # a "bulk burst" = >=5 different handles queried with gaps of <=10 s (automatic contacts refresh)
    clusters, curc = [], []
    for x in lk:
        if curc and (x[0] - curc[-1][0]).total_seconds() > 10:
            clusters.append(curc)
            curc = []
        curc.append(x)
    if curc:
        clusters.append(curc)
    bulk_ids, bursts = set(), []
    for c in clusters:
        if len({x[1].lower() for x in c}) >= 5:
            bulk_ids |= {id(x) for x in c}
            bursts.append((c[0][0], c[-1][0], len({x[1].lower() for x in c})))
    A["bursts"] = bursts
    contacts = {}
    for x in lk:
        t, handle, cnt, ip, via = x
        h = handle.strip().lower()
        if h in own:
            continue
        typ = "email" if h.startswith("mailto:") else "number"
        val = h.split(":", 1)[1] if ":" in h else h
        if typ == "number":
            val = norm_phone(val)
        c = contacts.setdefault(val, dict(type=typ, n=0, direct=0, first=t, last=t, dev=None, via=set()))
        c["n"] += 1
        if id(x) not in bulk_ids:
            c["direct"] += 1
        c["first"], c["last"] = min(c["first"], t), max(c["last"], t)
        c["via"].add(via)
        if cnt.isdigit():
            c["dev"] = max(c["dev"] or 0, int(cnt))
    A["contacts"] = contacts
    A["facetime_n"] = sum(1 for e in D.events if e["src"] == "FaceTime invite")
    A["failed_signons"] = [e for e in D.events if e["src"] == "Apple ID sign-on" and "[FAILED]" in e["detail"]]

    # ---- window -------------------------------------------------------------
    ends = [p[1] for p in D.periods if p[1]]
    starts = [p[0] for p in D.periods if p[0]]
    A["win"] = (min(starts) if starts else None, max(ends) if ends else None)
    A["key_serial"], A["key_imei"], A["key_guid"] = key_serial, key_imei, key_guid

    # ---- time-zone sanity check on sign-on entries (labelled GMT by Apple) ----
    warns = []
    for e in D.events:
        if e["src"] != "Apple ID sign-on" or e["ipkind"] != "public":
            continue
        others = [o["t"] for o in D.events if o["src"] != "Apple ID sign-on" and o["addr"] == e["addr"]]
        if not others:
            continue

        def nearest(shift_h, e=e, others=others):
            return min(abs((o - (e["t"] + dt.timedelta(hours=shift_h))).total_seconds()) for o in others)
        if nearest(0) > 3600 and min(nearest(8), nearest(7)) < 120:
            sh_ = 8 if nearest(8) <= nearest(7) else 7
            warns.append("Sign-on logged as %s UTC from %s (sheet labelled GMT). The nearest other log from that IP is hours away, but if the "
                         "time were actually Pacific it would be %s UTC - within 2 minutes of another entry on the same IP. "
                         "Confirm the time zone with Apple before relying on that sign-on time." % (
                             ft(e["t"]), e["addr"], ft(e["t"] + dt.timedelta(hours=sh_))))
    A["tz_warnings"] = warns
    return A


def account_contacts(D):
    """Return (set of own phone numbers, set of own emails) from account-type sheets."""
    phones, emails = set(), set()
    a = D.account
    for f in ("day phone", "evening phone", "facetime / imessage phone", "verified phone", "unverified phone"):
        for v in split_multi(a.get(f)):
            n = norm_phone(v)
            if n:
                phones.add(n)
    for r in D.reg_rows + D.subs:
        n = norm_phone(g(r, "mobile phone country code"), g(r, "mobile phone area code"), g(r, "mobile phone number"))
        if n:
            phones.add(n)
        for pre in ("home", "business"):
            n = norm_phone(g(r, pre + " phone country code"), g(r, pre + " phone area code"), g(r, pre + " phone number"))
            if n:
                phones.add(n)
        n = norm_phone(g(r, "area_cd"), g(r, "phone_nr")) if g(r, "phone_nr") else ""
        if n:
            phones.add(n)
        e = g(r, "email address", "email_addr_txt")
        if e:
            emails.add(e)
    if g(a, "apple id"):
        emails.add(g(a, "apple id"))
    return phones, emails


# --------------------------------------------------------------------------
# Report content (format-neutral blocks, rendered to DOCX and TXT)
# --------------------------------------------------------------------------
def short_ip(key, addrs):
    return "%s  (%d addresses)" % (key, len(addrs)) if ":" in key and len(addrs) > 1 else (list(addrs)[0] if addrs else key)


def build(D, A):
    B = []
    acc = D.account
    name = " ".join(x for x in (g(acc, "first name"), g(acc, "last name")) if x)
    if not name and D.reg_rows:
        name = " ".join(x for x in (g(D.reg_rows[0], "first name"), g(D.reg_rows[0], "last name")) if x)
    dsid = g(acc, "ds id") or (sorted(D.dsids)[0] if D.dsids else "")
    gc = D.gcrm[0] if D.gcrm else {}
    ws, we = A["win"]

    B.append(("title", "Apple Disclosure - Summary"))
    B.append(("sub", "Account holder: %s   |   DSID: %s   |   Apple ID: %s" %
              (name or "unknown", dsid or "unknown", g(acc, "apple id") or "unknown")))
    B.append(("sub", "Source files: %s" % "; ".join("%d = %s" % (i + 1, f) for i, f in enumerate(D.files))))
    B.append(("sub", "Prepared %s UTC.  All times are UTC unless stated.  Summary generated automatically - "
                     "verify against the original Apple response before acting." %
              dt.datetime.now(UTC).strftime("%Y-%m-%d %H:%M")))
    if len(D.dsids) > 1:
        B.append(("warn", "WARNING: more than one DSID found in these files (%s). Check you have not mixed "
                          "responses for different subjects." % ", ".join(sorted(D.dsids))))

    # ---------------- key points ----------------
    kp = []
    imei1, imei2 = g(gc, "imei number") or A["key_imei"], g(gc, "imei number2")
    if gc or A["key_serial"]:
        kp.append(("Requested device",
                   "%s%s, S/N %s, IMEI %s%s." % (
                       g(gc, "description") or "device", " (%s)" % g(gc, "product description") if g(gc, "product description") else "",
                       A["key_serial"] or g(gc, "serial number"), imei1,
                       (" / " + imei2 + " (second IMEI - eSIM/dual SIM)") if imei2 else "")))
    ld = A["last_device"]
    if ld:
        gap = ""
        if we:
            mins = int((we - ld["t"]).total_seconds() // 60)
            gap = " Apple's data window ends %s UTC, %s later." % (
                ft(we), ("%d min" % mins) if mins < 180 else ("%.1f h" % (mins / 60.0)))
        who = ""
        if not A["req_models"] and not ld["own"]:
            who = " (requested handset not identifiable - was the device/IMEI workbook supplied?)"
        elif ld["own"] or (ld["model"] and ld["model"] in A["req_models"]):
            who = " - matches the requested handset"
        elif ld["model"]:
            who = " - NOT the requested handset"
        kp.append(("Last device-originated activity",
                   "%s from public IP %s. Source: %s; handset %s%s.%s" % (
                       ft_uk(ld["t"]), ld["addr"], ld["src"], model_label(ld["model"]) if ld["model"] else "not stated", who, gap)))
    if A["runs"]:
        req_runs = [r for r in A["runs"] if r["model"] in A["req_models"]] if A["req_models"] else []
        use = req_runs or A["runs"]
        recent = []
        for r in reversed(use):
            lab = short_ip(r["key"], r["addrs"]) + " (last " + ft(r["to"]) + ")"
            if lab not in recent and short_ip(r["key"], r["addrs"]) not in [x.split(" (last")[0] for x in recent]:
                recent.append(lab)
            if len(recent) == 3:
                break
        kp.append(("Most recent public IPs%s (newest first)" % (" for the requested handset" if req_runs else ""),
                   "; ".join(recent) + ".  Attribute via the ISP/mobile operator (exact time + timezone needed)."))
    if A["shared_nets"]:
        kp.append(("Networks used by more than one device",
                   "; ".join("%s (%s)" % (k_, " + ".join(sorted(model_label(m) for m in ms)))
                             for k_, ms in A["shared_nets"].items()) +
                   ". Possibly a shared location/premises (e.g. the same Wi-Fi) - or just the same carrier range."))
    if g(acc, "account status") or acc:
        kp.append(("Apple account", "%s, %s, status: %s, iCloud account created %s. Advanced Data Protection: %s." % (
            g(acc, "account type") or "type n/a", g(acc, "person type") or "", g(acc, "account status") or "n/a",
            ft(parse_time(g(acc, "icloud account creation date"), "PT")) + " UTC" if g(acc, "icloud account creation date") else "n/a",
            g(acc, "advanced data protection enabled") or "n/a")))
    phones, emails = account_contacts(D)
    if phones:
        kp.append(("Phone number(s) on the account", "; ".join(fmt_phone(p) for p in sorted(phones)) + "."))
    # other devices on the account
    devs = devices(D, A)
    others = [d for d in devs if not d["requested"]]
    if others:
        parts = []
        for d in others:
            imeis = "/".join(i for i in d["imeis"] if i)
            parts.append("%s%s" % (d["model"], (" (IMEI %s)" % imeis) if imeis else ""))
        kp.append(("Other devices registered to the Apple ID", "; ".join(parts) + "."))
    req_m = A["req_models"]
    oth_models = [(m, st) for m, st in A["models"].items() if m not in req_m]
    for m, st in oth_models:
        if m.startswith(("iPhone", "iPad")):
            kp.append(("Another handset was active in the logs",
                       "%s - %d entries, last %s UTC from %s. Not the requested handset: a second tracing route." % (
                           model_label(m), st["n"], ft(st["last"]), st["ip"])))
        else:
            kp.append(("Another Apple device appears in the logs",
                       "%s - %d entries, last %s UTC from %s. Compare with the registered devices above (identifier as logged by Apple)." % (
                           m, st["n"], ft(st["last"]), st["ip"])))
    nc = len(A["contacts"])
    if nc:
        direct = sorted(((k, v) for k, v in A["contacts"].items() if v["direct"]),
                        key=lambda kv: (-kv[1]["direct"], -kv[1]["n"]))
        bulk_only = nc - len(direct)
        txt = "%d distinct numbers/emails queried in the window" % nc
        if A["bursts"]:
            txt += "; %d were seen only inside %d bulk burst(s) (>=5 handles within seconds, typical of an automatic contacts refresh)" % (bulk_only, len(A["bursts"]))
        if direct:
            txt += ". Queried outside bursts (more likely deliberate): %d. Most frequent: %s" % (
                len(direct), "; ".join("%s (%dx)" % (fmt_phone(k) if v["type"] == "number" else k, v["direct"]) for k, v in direct[:3]))
        kp.append(("iMessage/FaceTime contacts", txt + "."))
    for w in A["tz_warnings"]:
        kp.append(("CHECK - time zone", w))
    kp.append(("FaceTime", "%d invitation log entries in the window." % A["facetime_n"] if A["facetime_n"]
               else "No FaceTime invitation logs in the window."))
    if A["failed_signons"]:
        kp.append(("Failed sign-ons", "%d failed Apple ID sign-on(s) in the window." % len(A["failed_signons"])))
    B.append(("h", "Key points"))
    B.append(("bul", kp))

    # ---------------- account holder ----------------
    B.append(("h", "Account holder"))
    kv = []
    kv.append(("Name", name))
    kv.append(("Apple ID / DSID", "%s / %s" % (g(acc, "apple id"), dsid)))
    kv.append(("Account status", " | ".join(x for x in (g(acc, "account type"), g(acc, "person type"), g(acc, "account status")) if x)))
    kv.append(("Apple ID created", ft(parse_time(g(acc, "apple id creation date"), "PT")) + " UTC" if g(acc, "apple id creation date") else ""))
    kv.append(("Country / language", " / ".join(x for x in (g(acc, "country"), g(acc, "language")) if x)))
    addrs, seen = [], set()
    cand = []
    if acc:
        cand.append(", ".join(x for x in (g(acc, "address line 1"), g(acc, "address line 2"), g(acc, "address line 3"),
                                           g(acc, "address line 4"), g(acc, "city"), g(acc, "postal code")) if x))
    for r in D.reg_rows:
        cand.append(", ".join(x for x in (g(r, "mail address1"), g(r, "mail address2"), g(r, "mail city"), g(r, "mail postal")) if x))
    for r in D.subs:
        cand.append(", ".join(x for x in (g(r, "street_1_name"), g(r, "street_2_name"), g(r, "city_name"), g(r, "postal_cd")) if x))
    for c in cand:
        c = fix_postcode(c)
        if c and c.lower() not in seen:
            seen.add(c.lower())
            addrs.append(c)
    kv.append(("Address(es) on record", "; ".join(addrs)))
    # phones with labels
    plab = defaultdict(set)
    for f, lab in (("day phone", "day phone"), ("evening phone", "evening phone"),
                   ("facetime / imessage phone", "FaceTime/iMessage"), ("verified phone", "verified"),
                   ("unverified phone", "unverified")):
        for v in split_multi(acc.get(f)):
            n = norm_phone(v)
            if n:
                plab[n].add(lab)
    for r in D.reg_rows:
        for pre in ("home", "business", "mobile"):
            n = norm_phone(g(r, pre + " phone country code"), g(r, pre + " phone area code"), g(r, pre + " phone number"))
            if n:
                plab[n].add("device registration")
    for r in D.subs:
        n = norm_phone(g(r, "area_cd"), g(r, "phone_nr"))
        if n:
            plab[n].add("App Store/iTunes profile")
    kv.append(("Phone number(s)", "; ".join("%s - %s" % (fmt_phone(n), ", ".join(sorted(l))) for n, l in plab.items())))
    em = {}
    for e in emails:
        em.setdefault(e.lower(), e)
    extra_emails = []
    for v in split_multi(acc.get("additional emails_type_vetting status")):
        m_ = re.search(r"[\w.+-]+@[\w.-]+", v)
        if m_ and m_.group(0).lower() not in em:
            extra_emails.append(v)
    kv.append(("Email address(es)", "; ".join(em.values()) + (("; additional: " + "; ".join(extra_emails)) if extra_emails else "")))
    relay = split_multi(acc.get("sign in with apple private email relay address"))
    if relay:
        kv.append(("Sign in with Apple relay addresses", "%d (listed in Appendix D)" % len(relay)))
    aliases = [a for a in split_multi(acc.get("icloud mail aliases_type_created on_ modified on")) if a]
    if aliases:
        kv.append(("iCloud mail aliases", "; ".join(aliases)))
    if g(acc, "game center nickname"):
        kv.append(("Game Center nickname", g(acc, "game center nickname")))
    kv.append(("Advanced Data Protection", g(acc, "advanced data protection enabled")))
    if D.historic_ips:
        kv.append(("Historic IPs (not in window)", "; ".join(
            "%s - %s%s" % (ip, lab, (" at " + ft(t) + " UTC") if t else "") for t, ip, lab in D.historic_ips)))
    B.append(("kv", [(k, v) for k, v in kv if v]))

    # ---------------- devices ----------------
    B.append(("h", "Devices"))
    rows = []
    for d in devs:
        rows.append(["YES" if d["requested"] else "", d["model"], d["serial"], " / ".join(i for i in d["imeis"] if i) or "-",
                     d["date"] or "-", d["note"]])
    B.append(("tbl", ["Requested", "Device", "Serial", "IMEI(s)", "Registered (UTC)", "Notes"], rows, [1.5, 3.1, 1.8, 3.1, 2.1, 2.8]))
    if gc or D.key:
        dk = []
        dk.append(("Purchase / supply", " | ".join(x for x in (
            ("purchased " + g(gc, "purchase date")) if g(gc, "purchase date") else "", g(gc, "channel type"),
            g(gc, "ship point name"), g(gc, "ship point city"),
            ("shipped " + g(gc, "ship date")) if g(gc, "ship date") else "") if x)))
        dk.append(("Activation", " | ".join(x for x in (
            ("activated " + g(gc, "activation date") + " UTC") if g(gc, "activation date") else "",
            ("policy: " + g(gc, "activation policy")) if g(gc, "activation policy") else "") if x)))
        dk.append(("Apple 'network name'", (g(gc, "network name") + "  (field recorded at activation/supply - not necessarily the current network; "
                                            "confirm the live network via an IMEI check with the CSP)") if g(gc, "network name") else ""))
        dk.append(("SIM identifiers (ICCID / MEID)", " / ".join(x for x in (g(gc, "iccid"), g(gc, "meid")) if x)))
        dk.append(("Software version", (g(gc, "software version") + " at GCRM record dated %s" % g(gc, "date last modified")) if g(gc, "software version") else ""))
        ver = sorted({e["extra"] for e in D.events if e["own"] and e["src"] == "App Store" and e["extra"]})
        if ver:
            dk.append(("iOS seen in activity logs", ", ".join(ver)))
        dk.append(("Wi-Fi MAC", fmt_mac(g(D.key, "wifi_mac_addr") or g(gc, "mac address"))))
        dk.append(("Bluetooth MAC", fmt_mac(g(D.key, "bluetooth_mac_addr") or g(gc, "bluetooth macaddress"))))
        dk.append(("GUID (matches Apple ID sign-on / App Store logs)", g(D.key, "guid")))
        dk.append(("Warranty", " ".join(x for x in (g(gc, "warranty type"), g(gc, "warranty start date"),
                                                    ("to " + g(gc, "warranty end date")) if g(gc, "warranty end date") else "") if x)))
        cust = " | ".join(x for x in (g(gc, "customer name"), g(gc, "email address"), g(gc, "mobile phone nr"),
                                       g(gc, "street address"), g(gc, "city"), g(gc, "postal code")) if x)
        dk.append(("Customer details on GCRM record", cust or "none recorded"))
        B.append(("kv", [(k, v) for k, v in dk if v]))

    # ---------------- activity ----------------
    B.append(("h", "Latest activity in the window"))
    rows = []
    for src, evs in sorted(A["bysrc"].items(), key=lambda kv: max(e["t"] for e in kv[1]), reverse=True):
        last = max(evs, key=lambda e: e["t"])
        rows.append([src, str(len(evs)), ft(min(e["t"] for e in evs)), ft(last["t"]),
                     last["addr"] or last["ip"] or "-", last["ipkind"] if last["ipkind"] != "none" else "-"])
    B.append(("tbl", ["Source", "Entries", "First (UTC)", "Last (UTC)", "IP on last entry", "IP type"], rows, [3.6, 1.4, 2.7, 2.7, 4.2, 1.5]))
    np_ = A["nonpub"]
    B.append(("note", "IP type: 'public' = routable internet address (attributable via an ISP/mobile network). 'apple'/'internal' = "
                      "Apple infrastructure or private/carrier-internal address - not attributable to the subscriber. "
                      "Entries with no device type and an Apple/internal IP are server-side Find My/iCloud traffic (%d apple, %d internal entries in total)." %
              (np_["apple"], np_["internal"])))

    B.append(("h", "Recent connection timeline (public IPs, newest first)"))
    rows = []
    for r in sorted(A["runs"], key=lambda r: r["to"], reverse=True)[:RECENT_RUNS]:
        rows.append([ft(r["frm"]), ft(r["to"]), short_ip(r["key"], r["addrs"]), str(r["n"]),
                     ", ".join("%s x%d" % (s, n) for s, n in r["src"].most_common(3)),
                     model_label(r["model"]) if r["model"] else "not stated (e.g. Find My app)"])
    B.append(("tbl", ["From (UTC)", "To (UTC)", "Public IP / network", "Entries", "Sources", "Device model"], rows, [2.6, 2.6, 3.6, 1.4, 3.4, 2.6]))
    B.append(("note", "Each row is an unbroken run of entries from one network for one handset, so a change of IP marks a change of connection "
                      "(e.g. Wi-Fi to mobile data, or a different place). Handsets are tracked separately. Apple holds IP addresses, not GPS location."))

    # ---------------- IPs ----------------
    B.append(("h", "Public IP addresses seen (by most recent)"))
    rows = []
    ips_sorted = sorted(A["ipstat"].items(), key=lambda kv: kv[1]["last"], reverse=True)
    for key, s in ips_sorted[:TOP_IPS]:
        rows.append([short_ip(key, s["addrs"]), ft(s["first"]), ft(s["last"]), str(s["n"]),
                     ", ".join("%s x%d" % (a, n) for a, n in s["src"].most_common(3))])
    B.append(("tbl", ["IP / network", "First seen (UTC)", "Last seen (UTC)", "Entries", "Sources"], rows, [4.0, 2.8, 2.8, 1.4, 5.2]))
    if len(ips_sorted) > TOP_IPS:
        B.append(("note", "%d further IPs are listed in Appendix A." % (len(ips_sorted) - TOP_IPS)))

    # ---------------- contacts ----------------
    B.append(("h", "Numbers/emails the device queried via iMessage or FaceTime"))
    rows = []
    cs = sorted(A["contacts"].items(), key=lambda kv: (-kv[1]["direct"], -kv[1]["n"], kv[1]["last"]))
    for k, v in cs[:TOP_CONTACTS]:
        rows.append([fmt_phone(k) if v["type"] == "number" else k,
                     phone_type(k) if v["type"] == "number" else "email", "%d (%d outside bursts)" % (v["n"], v["direct"]),
                     ft(v["first"]), ft(v["last"]), "-" if v["dev"] is None else ("%d" % v["dev"])])
    B.append(("tbl", ["Number / email", "Type", "Queries", "First (UTC)", "Last (UTC)", "iMessage devices"], rows, [4.6, 2.4, 2.4, 2.6, 2.6, 1.6]))
    B.append(("note", "Apple states these logs do NOT prove any message or call took place: they record the phone asking whether a "
                      "number/email is iMessage-capable (this also happens automatically when a contact is viewed or typed). 'iMessage devices' = "
                      "number of Apple devices that answered; 0 usually means not on iMessage. Sorted by queries made outside bulk bursts. Treat as associate leads only. "
                      "%d further entries in Appendix B." % max(0, len(cs) - TOP_CONTACTS)))

    # ---------------- other ----------------
    apps = defaultdict(list)
    for e in D.events:
        if e["src"] == "App Store":
            apps[e["detail"]].append(e["t"])
    gcg = defaultdict(list)
    for e in D.events:
        if e["src"] == "Game Center":
            gcg[e["detail"]].append(e["t"])
    if apps or gcg:
        B.append(("h", "Apps and other activity"))
        bl = []
        if apps:
            flagged = []
            for cat, words in APP_FLAGS.items():
                hit = sorted(a for a in apps if any(re.search(r"\b" + re.escape(w) + r"\b", a.lower()) for w in words))
                if hit:
                    flagged.append("%s: %s" % (cat, ", ".join(hit)))
            bl.append(("App Store updates/downloads",
                       "%d apps in the window (full list, Appendix C). %s" % (len(apps), ("Possible further-enquiry leads - " + "; ".join(flagged)) if flagged else "")))
        if gcg:
            bl.append(("Game Center", "; ".join("%s (%d sessions, last %s UTC)" % (a, len(t), ft(max(t))) for a, t in gcg.items())))
        B.append(("bul", bl))

    # ---------------- coverage ----------------
    B.append(("h", "Sheet coverage (nothing silently dropped)"))
    rows = []
    for sh in D.sheets:
        rows.append(["File %d" % (D.files.index(sh.fname) + 1), sh.name, str(len(sh.rows)), sh.status or "-"])
    B.append(("tbl", ["File", "Sheet", "Data rows", "Status"], rows, [1.6, 7.0, 1.8, 4.0]))

    B.append(("h", "Limitations"))
    B.append(("bul", [
        ("Location", "Apple's response contains IP addresses, not device location. IPs show which network the device used and when; they "
                     "must be attributed by the ISP/mobile operator and may be shared (CGNAT), VPN/Private Relay-masked or Wi-Fi at an address the person visited."),
        ("Time zones", "Source sheets use GMT or PST/PDT; all have been converted to UTC here. Check any entry you rely on against the source sheet."),
        ("Window", "Only the period stated in the Apple response is covered; absence of activity is not proof the device was off."),
        ("Logs", "iMessage-query and FaceTime logs are not evidence that communication occurred (Apple's own caveat). FMIP entries with no device type are usually server-side."),
        ("Accuracy", "Generated by script. Always confirm IMEIs, numbers, IPs and times against the Apple original before use in an application or intelligence log."),
    ]))

    # ---------------- appendices ----------------
    B.append(("pagebreak",))
    B.append(("h", "Appendix A - All public IP addresses (for ISP / CSP requests)"))
    rows = []
    for key, s in ips_sorted:
        for addr, a in sorted(s["addrs"].items(), key=lambda kv: kv[1]["last"], reverse=True):
            rows.append([addr, ft(a["first"]), ft(a["last"]), str(a["n"]), ", ".join("%s x%d" % (x, n) for x, n in a["src"].most_common())])
    B.append(("tbl", ["IP address", "First seen (UTC)", "Last seen (UTC)", "Entries", "Sources"], rows, [5.0, 2.8, 2.8, 1.4, 5.2]))
    B.append(("h", "Appendix B - All iMessage / FaceTime lookups"))
    rows = []
    for k, v in cs:
        rows.append([fmt_phone(k) if v["type"] == "number" else k, phone_type(k) if v["type"] == "number" else "email",
                     "%d (%d outside bursts)" % (v["n"], v["direct"]),
                     ft(v["first"]), ft(v["last"]), "-" if v["dev"] is None else str(v["dev"])])
    B.append(("tbl", ["Number / email", "Type", "Queries", "First (UTC)", "Last (UTC)", "iMessage devices"], rows, [4.6, 2.4, 2.4, 2.6, 2.6, 1.6]))
    if A["bursts"]:
        B.append(("note", "Bulk bursts (>=5 handles within seconds, UTC): " + "; ".join(
            "%s-%s (%d handles)" % (ft(a_), ft(b_)[11:], n_) for a_, b_, n_ in A["bursts"]) + "."))
    if apps:
        B.append(("h", "Appendix C - App Store updates / downloads"))
        rows = [[a, str(len(t)), ft(min(t)), ft(max(t))] for a, t in sorted(apps.items(), key=lambda kv: -max(kv[1]).timestamp())]
        B.append(("tbl", ["App", "Entries", "First (UTC)", "Last (UTC)"], rows, [7.0, 1.4, 3.2, 3.2]))
    if relay:
        B.append(("h", "Appendix D - Sign in with Apple private relay addresses"))
        B.append(("bul", [("", r) for r in relay]))
    return B


def devices(D, A):
    """Merge registered devices + requested device into one list."""
    out, by_serial = [], {}
    gc = D.gcrm[0] if D.gcrm else {}
    key_serial = A["key_serial"]
    for r in D.reg_rows:
        s = g(r, "serial number").upper()
        if not s or s in by_serial:
            continue
        imeis = [g(r, "imei number"), g(r, "imei number2")]
        d = dict(serial=s, model=g(r, "product description"), imeis=imeis,
                 date=ft(parse_time(g(r, "date reg received"), "GMT")) if g(r, "date reg received") else "",
                 note="", requested=(s == key_serial))
        if re.search(r"WATCH", d["model"], re.I) and re.search(r"CEL", d["model"], re.I):
            d["note"] = "Cellular watch - has its own IMEI/SIM"
        by_serial[s] = d
        out.append(d)
    if key_serial:
        d = by_serial.get(key_serial)
        if not d:
            d = dict(serial=key_serial, model=g(gc, "product description") or g(gc, "description"), imeis=["", ""],
                     date="", note="", requested=True)
            out.insert(0, d)
        d["requested"] = True
        d["imeis"] = [g(gc, "imei number") or A["key_imei"] or d["imeis"][0], g(gc, "imei number2") or d["imeis"][1]]
        d["model"] = d["model"] or g(gc, "product description")
        d["note"] = "Handset named in the request"
    out.sort(key=lambda d: (not d["requested"], d["date"] or ""))
    return out


# --------------------------------------------------------------------------
# Renderers
# --------------------------------------------------------------------------
def render_txt(B):
    L = []
    for b in B:
        t = b[0]
        if t == "title":
            L += [MARKING, "=" * 78, b[1].upper(), "=" * 78]
        elif t == "sub":
            L.append(b[1])
        elif t == "warn":
            L += ["", "!!! " + b[1]]
        elif t == "h":
            L += ["", b[1].upper(), "-" * min(78, len(b[1]))]
        elif t == "p":
            L.append(b[1])
        elif t == "note":
            L.append("  (%s)" % b[1])
        elif t == "bul":
            for lab, txt in b[1]:
                L.append("  * %s%s" % (lab + ": " if lab else "", txt))
        elif t == "kv":
            w = max(len(k) for k, _ in b[1]) if b[1] else 0
            for k, v in b[1]:
                L.append("  %s  %s" % (k.ljust(w), v))
        elif t == "tbl":
            hdr, rows = b[1], b[2]
            if not rows:
                L.append("  (none)")
                continue
            w = [max(len(str(x)) for x in [h] + [r[i] for r in rows]) for i, h in enumerate(hdr)]
            L.append("  " + " | ".join(h.ljust(w[i]) for i, h in enumerate(hdr)))
            L.append("  " + "-+-".join("-" * x for x in w))
            for r in rows:
                L.append("  " + " | ".join(str(c).ljust(w[i]) for i, c in enumerate(r)))
        elif t == "pagebreak":
            L += ["", "=" * 78, "APPENDICES", "=" * 78]
    L += ["", MARKING]
    return "\n".join(L)


def render_docx(B, path):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_BREAK
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin, sec.bottom_margin = Cm(1.8), Cm(1.6)
    usable = 21.0 - 3.6

    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(10)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    st.paragraph_format.space_after = Pt(3)
    for name, size in (("Heading 1", 12.5), ("Title", 20)):
        s = doc.styles[name]
        s.font.name, s.font.size, s.font.bold = "Calibri", Pt(size), True
        s.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
        s.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    doc.styles["Heading 1"].paragraph_format.space_before = Pt(11)
    doc.styles["Heading 1"].paragraph_format.space_after = Pt(3)
    doc.styles["Heading 1"].paragraph_format.keep_with_next = True

    def field(par, instr):
        r = par.add_run()
        for typ, txt in (("begin", None), (None, instr), ("end", None)):
            if typ:
                e = OxmlElement("w:fldChar")
                e.set(qn("w:fldCharType"), typ)
            else:
                e = OxmlElement("w:instrText")
                e.set(qn("xml:space"), "preserve")
                e.text = txt
            r._r.append(e)
        return r

    for part in (sec.header, sec.footer):
        p = part.paragraphs[0]
        p.alignment = 1
        r = p.add_run(MARKING)
        r.bold, r.font.size = True, Pt(9)
    fp = sec.footer.add_paragraph()
    fp.alignment = 1
    fr = fp.add_run("Page ")
    fr.font.size = Pt(8)
    field(fp, "PAGE").font.size = Pt(8)

    def shade(cell, fill):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill)
        tcPr.append(shd)

    def set_cell(cell, text, size=8.5, bold=False, width=None):
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(text))
        r.font.size, r.bold = Pt(size), bold
        if width:
            cell.width = Cm(width)

    def repeat_header(row):
        trPr = row._tr.get_or_add_trPr()
        h = OxmlElement("w:tblHeader")
        h.set(qn("w:val"), "true")
        trPr.append(h)

    def no_split(row):
        trPr = row._tr.get_or_add_trPr()
        c = OxmlElement("w:cantSplit")
        c.set(qn("w:val"), "true")
        trPr.append(c)

    for b in B:
        t = b[0]
        if t == "title":
            doc.add_paragraph(b[1], style="Title").paragraph_format.space_after = Pt(2)
        elif t == "sub":
            p = doc.add_paragraph()
            r = p.add_run(b[1])
            r.font.size, r.font.color.rgb = Pt(8.5), RGBColor(0x55, 0x55, 0x55)
            p.paragraph_format.space_after = Pt(1)
        elif t == "warn":
            p = doc.add_paragraph()
            r = p.add_run(b[1])
            r.bold, r.font.color.rgb = True, RGBColor(0xC0, 0x00, 0x00)
        elif t == "h":
            doc.add_paragraph(b[1], style="Heading 1")
        elif t == "note":
            p = doc.add_paragraph()
            r = p.add_run(b[1])
            r.italic, r.font.size, r.font.color.rgb = True, Pt(8), RGBColor(0x55, 0x55, 0x55)
        elif t == "bul":
            for lab, txt in b[1]:
                p = doc.add_paragraph(style="List Bullet")
                p.paragraph_format.space_after = Pt(2)
                if lab:
                    p.add_run(lab + ": ").bold = True
                p.add_run(txt)
        elif t == "kv":
            tb = doc.add_table(rows=0, cols=2)
            tb.style = "Table Grid"
            tb.autofit = False
            for k, v in b[1]:
                row = tb.add_row()
                no_split(row)
                set_cell(row.cells[0], k, 8.5, True, 4.6)
                set_cell(row.cells[1], v, 8.5, False, usable - 4.6)
                shade(row.cells[0], "EAEFF7")
            tb.columns[0].width, tb.columns[1].width = Cm(4.6), Cm(usable - 4.6)
            doc.add_paragraph().paragraph_format.space_after = Pt(0)
        elif t == "tbl":
            hdr, rows, wts = b[1], b[2], b[3]
            if not rows:
                doc.add_paragraph("None.")
                continue
            tot = float(sum(wts))
            widths = [usable * w / tot for w in wts]
            tb = doc.add_table(rows=1, cols=len(hdr))
            tb.style = "Table Grid"
            tb.autofit = False
            for i, h in enumerate(hdr):
                set_cell(tb.rows[0].cells[i], h, 8.5, True, widths[i])
                shade(tb.rows[0].cells[i], "D9E2F3")
            repeat_header(tb.rows[0])
            for r_ in rows:
                row = tb.add_row()
                no_split(row)
                for i, c in enumerate(r_):
                    set_cell(row.cells[i], c, 8, False, widths[i])
            for i, w_ in enumerate(widths):
                tb.columns[i].width = Cm(w_)
            doc.add_paragraph().paragraph_format.space_after = Pt(0)
        elif t == "pagebreak":
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    doc.save(path)


# --------------------------------------------------------------------------
def find_inputs(args):
    paths = []
    for a in args or ["."]:
        if os.path.isdir(a):
            paths += glob.glob(os.path.join(a, "*.xlsx")) + glob.glob(os.path.join(a, "*.XLSX"))
        else:
            paths.append(a)
    seen, out = set(), []
    for p in paths:
        ap = os.path.abspath(p)
        if os.path.basename(p).startswith("~$") or ap.lower() in seen or "APPLE_SUMMARY" in os.path.basename(p):
            continue
        seen.add(ap.lower())
        out.append(p)
    return sorted(out)


def main():
    ap = argparse.ArgumentParser(description="Summarise Apple law-enforcement XLSX returns.")
    ap.add_argument("paths", nargs="*", help="XLSX files or folders (default: current folder)")
    ap.add_argument("-o", "--outdir", default=None, help="folder for the reports (default: next to the first input)")
    ap.add_argument("--no-docx", action="store_true", help="text summary only")
    a = ap.parse_args()

    files = find_inputs(a.paths)
    if not files:
        sys.exit("No .xlsx files found.")
    print("Reading %d file(s):" % len(files))
    for f in files:
        print("   ", f)
    D = collect(files)
    A = analyse(D)
    B = build(D, A)

    outdir = a.outdir or os.path.dirname(os.path.abspath(files[0]))
    os.makedirs(outdir, exist_ok=True)
    dsid = sorted(D.dsids)[0] if D.dsids else "UNKNOWN"
    stem = os.path.join(outdir, "APPLE_SUMMARY_%s_%s" % (dsid, dt.datetime.now().strftime("%Y%m%d_%H%M%S")))
    with open(stem + ".txt", "w", encoding="utf-8") as fh:
        fh.write(render_txt(B))
    print("Written:", stem + ".txt")
    if not a.no_docx:
        try:
            render_docx(B, stem + ".docx")
            print("Written:", stem + ".docx")
        except ImportError:
            print("python-docx not installed - Word file skipped (pip install python-docx).")
    unparsed = [s for s in D.sheets if s.status.startswith("NOT PARSED")]
    if unparsed:
        print("\nNOTE: these sheets contain data this tool does not understand - review them manually:")
        for s in unparsed:
            print("   ", s.fname, "/", s.name)


if __name__ == "__main__":
    main()

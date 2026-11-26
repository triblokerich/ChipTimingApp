#!/usr/bin/env python3
"""
Ipico Lite live timing + announcer screen + results pages + result editor.

  python ipico_timing.py            (--xlsx old_workbook.xlsx once, to import an old workbook into the database)

* Reads every reader on the Readers screen (TCP port 10000) and stores each crossing in a
  database (race_results.db, SQLite - or MySQL with --mysql).  The database is the master copy of EVERYTHING (races, event
  types, athletes, readers, chips, starts, reads, penalties), so a restart mid-race loses nothing and the results can be
  edited safely while timing continues.  No workbook is needed; an old one can be imported once with --xlsx.
* Writes results/overall.html (by event), results/agegroup.html and results/agegroup_gender.html every minute (and straight
  after any edit); the same pages are built from the database whenever they are opened.
* Announcer screen  http://localhost:8080      Result editor  http://localhost:8080/edit
Test without hardware: see README.txt (--replay IP=file, repeatable).  Needs: pip install pyserial (USB chip reader); openpyxl only to import an old workbook
"""
import argparse, csv, datetime as dt, io, json, os, queue, re, socket, socketserver, sqlite3
import sys, threading, time, urllib.parse
from collections import deque
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try: import openpyxl                    # only needed to import an old workbook
except ImportError: openpyxl = None

DEFAULT_PORT = 10000          # Ipico Lite raw TCP stream port
LOCK = threading.RLock()


# ---------------------------------------------------------------- helpers
def fmt(sec):
    """seconds (float) -> hh:mm:ss.cc"""
    cs = int(round(sec * 100))
    h, r = divmod(cs, 360000)
    m, r = divmod(r, 6000)
    s, c = divmod(r, 100)
    return f"{h:02d}:{m:02d}:{s:02d}.{c:02d}"


def to_sec(v):
    if isinstance(v, dt.datetime): v = v.time()
    if isinstance(v, dt.time):
        return v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6
    if isinstance(v, (int, float)): return (v % 1) * 86400
    if isinstance(v, str) and re.match(r"\d+:\d+", v): return parse_hms(v)
    return None


def parse_hms(t):
    """'30' -> 30s, '1:30' -> 90s, '08:15:30.25' -> seconds. None if not a time."""
    try:
        p = [float(x) for x in str(t).strip().split(":")]
    except ValueError:
        return None
    if not 1 <= len(p) <= 3 or any(x < 0 for x in p): return None
    sec = 0.0
    for x in p: sec = sec * 60 + x
    return sec


def key(x):
    """Case/space-insensitive key for race codes and timing point names."""
    return re.sub(r"\s+", "", str(x or "")).lower()


def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ---------------------------------------------------------------- event types
# One row per segment: (Race code, order, segment name, timing point where the segment ends).
# Order 0 = the race START is the crossing of that point (a start mat, instead of a recorded wave start).
# These are the event types a new database starts with; each race keeps its own copy in the race_events table,
# edited on the Events screen.  The last segment of every event ends at Finish.
DEFAULT_EVENTS = [
    ("Triathlon", 1, "Swim", "Swim Out"), ("Triathlon", 2, "T1", "Bike Out"), ("Triathlon", 3, "Bike", "Bike In"),
    ("Triathlon", 4, "T2", "Run Out"), ("Triathlon", 5, "Run", "Finish"),
    ("Triathlon3", 1, "Swim", "Swim Out"), ("Triathlon3", 2, "Bike", "Bike In"), ("Triathlon3", 3, "Run", "Finish"),
    ("Aquathlon", 1, "Swim", "Swim Out"), ("Aquathlon", 2, "T1", "Run Out"), ("Aquathlon", 3, "Run", "Finish"),
    ("Aquathlon2", 1, "Swim", "Swim Out"), ("Aquathlon2", 2, "Run", "Finish"),
    ("Duathlon", 1, "Run 1", "Swim Out"), ("Duathlon", 2, "T1", "Bike Out"), ("Duathlon", 3, "Bike", "Bike In"),
    ("Duathlon", 4, "T2", "Run Out"), ("Duathlon", 5, "Run 2", "Finish"),
    ("Duathlon3", 1, "Run 1", "Swim Out"), ("Duathlon3", 2, "Bike", "Bike In"), ("Duathlon3", 3, "Run 2", "Finish"),
    ("Aquabike", 1, "Swim", "Swim Out"), ("Aquabike", 2, "T1", "Bike Out"), ("Aquabike", 3, "Bike", "Finish"),
    ("Aquabike2", 1, "Swim", "Swim Out"), ("Aquabike2", 2, "Bike", "Finish"),
    ("Run", 0, "Start", "Run Start"), ("Run", 1, "Run", "Finish")]


# the supplied tag data files used by "test mode": reader IP -> file name (looked for beside the workbook / app)
DEFAULT_TEST_FILES = {"10.19.1.58": "TAGDATAGRAYS2026SWIMRUN.TXT", "10.19.1.59": "TAGDATAGRAYS2026BIKE.TXT",
                      "10.19.1.51": "TAGDATAGRAYS2026FINISH.TXT"}


HELD_NOTES = ("athlete has no start time", "read before start")   # reads kept but not counted, released when a start arrives


def load_events(rows):
    """rows: [(race, order, segment, point)] -> {key(race): dict(name, start, segs=[(segment, point)])}"""
    ev = {}
    for race, order, seg, point in rows:
        if race is None or point is None: continue
        try: order = int(order)
        except (TypeError, ValueError): continue
        e = ev.setdefault(key(race), dict(name=str(race).strip(), start=None, parts=[]))
        e["parts"].append((order, str(seg).strip(), str(point).strip()))
    for e in ev.values():
        e["parts"].sort()
        e["start"] = next((p for o, s, p in e["parts"] if o == 0), None)
        e["segs"] = [(s, p) for o, s, p in e["parts"] if o > 0]
    return ev


def wb_event_rows(wb):
    """Events tab -> [(race, order, segment, point)]; no tab = the built-in event types."""
    ws = wb["Events"] if "Events" in wb.sheetnames else None
    return list(ws.iter_rows(min_row=2, max_col=4, values_only=True)) if ws else list(DEFAULT_EVENTS)


def clean_event_rows(rows):
    """Events-tab rows kept with a race ([race, order, segment, point] each) -> list of tuples, or ValueError if they are not that."""
    if not isinstance(rows, list) or not rows or len(rows) > 2000: raise ValueError("no event rows")
    out = []
    for r in rows:
        if not isinstance(r, (list, tuple)) or len(r) != 4 or any(not isinstance(v, (str, int, float, type(None))) for v in r):
            raise ValueError("bad event row")
        out.append(tuple(r))
    return out


def race_name(events, text, age_group=""):
    """Athlete 'Race' value -> canonical event name (None if not recognised)."""
    k = key(text)
    if not k:                                          # blank: old files put the event in Age Group
        k = key(age_group) if key(age_group) in events else "triathlon"
    return events[k]["name"] if k in events else None


def dup_start_msg(bib, times):
    """times: the live wave-start times (seconds) recorded for one race number, oldest first, when there is more than one."""
    t = [fmt(x) for x in times]
    if len(t) == 2:
        return f"Race no {bib} has two start times ({t[0]} and {t[1]}). The first ({t[0]}) has been ignored and the second ({t[1]}) is being used."
    return (f"Race no {bib} has {len(t)} start times ({', '.join(t)}). All but the last have been ignored: "
            f"the earlier ones ({', '.join(t[:-1])}) are not used and the last ({t[-1]}) is being used.")


def agegroup(a, events):
    x = a.get("age")
    return "No age group" if not x or key(x) in events else str(x).strip()


# ---------------------------------------------------------------- Ipico Lite
def parse_tag(line):
    """aa 00 <chip12> <ant/flags 4> <yymmdd> <hhmmss> <cc hex> <chk>  (36 hex chars)
    Returns (chip, time_of_day_seconds, 'yyyy-mm-dd') or None for non-tag lines."""
    line = line.strip().lower()
    if len(line) != 36 or not line.startswith("aa"):
        return None
    try:
        chip = line[4:16]
        yy, mo, dd = int(line[20:22]), int(line[22:24]), int(line[24:26])
        h, mi, s = int(line[26:28]), int(line[28:30]), int(line[30:32])
        cc = int(line[32:34], 16)            # hundredths, one hex byte
        if h > 23 or mi > 59 or s > 59 or cc > 99:
            return None
        return chip, h * 3600 + mi * 60 + s + cc / 100.0, f"20{yy:02d}-{mo:02d}-{dd:02d}"
    except ValueError:
        return None


# ---------------------------------------------------------------- database
class Store:
    """All race data, in SQLite (default) or MySQL (--mysql).
    Tables: races (one row per race), reads, penalties, wave_starts.  Every data row carries the race's
    race_id, so one database can hold many races.  A Store is bound to one race (self.rid)."""

    def __init__(self, a):
        self.lock = threading.RLock()
        self.rid = None
        if a.mysql:                                   # user:password@host:port/database
            import pymysql
            u = urllib.parse.urlparse("//" + a.mysql)
            self.kind, self.where = "mysql", f"MySQL {u.hostname}/{u.path.lstrip('/')}"
            self.cargs = dict(host=u.hostname, port=u.port or 3306, user=urllib.parse.unquote(u.username or ""),
                              password=urllib.parse.unquote(u.password or ""), database=u.path.lstrip("/"),
                              autocommit=True, charset="utf8mb4")
            self.db = pymysql.connect(**self.cargs)
            pk, real = "INTEGER PRIMARY KEY AUTO_INCREMENT", "DOUBLE"
        else:
            self.kind, self.where = "sqlite", os.path.abspath(a.db)
            self.db = sqlite3.connect(a.db, check_same_thread=False, isolation_level=None, timeout=30)
            # a OneDrive/network folder cannot share WAL's side files, so use the plain journal there
            self.db.execute("PRAGMA journal_mode=" + ("DELETE" if "onedrive" in self.where.lower() else "WAL"))
            pk, real = "INTEGER PRIMARY KEY AUTOINCREMENT", "REAL"
            if "onedrive" in self.where.lower():
                print("! Database is in a OneDrive folder: fine for ONE PC at a time. Two PCs writing to it at once "
                      "can corrupt it - use MySQL (--mysql) for that. See README.")
        self.q(f"CREATE TABLE IF NOT EXISTS races (id {pk}, name VARCHAR(150), race_date VARCHAR(10), "
               "venue VARCHAR(250), extra VARCHAR(2000), created VARCHAR(30))")
        self.q(f"CREATE TABLE IF NOT EXISTS reads (id {pk}, race_id INTEGER, race_no INTEGER, point VARCHAR(60), "
               f"tod {real}, chip VARCHAR(24), ip VARCHAR(45), source VARCHAR(10), deleted INTEGER DEFAULT 0, "
               "note VARCHAR(200), created VARCHAR(30))")
        self.q(f"CREATE TABLE IF NOT EXISTS penalties (id {pk}, race_id INTEGER, race_no INTEGER, seconds {real}, "
               "reason VARCHAR(200), deleted INTEGER DEFAULT 0, created VARCHAR(30))")
        self.q(f"CREATE TABLE IF NOT EXISTS wave_starts (id {pk}, race_id INTEGER, race_no INTEGER, start_tod {real}, "
               "source VARCHAR(20), station VARCHAR(60), deleted INTEGER DEFAULT 0, created VARCHAR(30))")
        self.q(f"CREATE TABLE IF NOT EXISTS readers (id {pk}, race_id INTEGER, ip VARCHAR(45), point VARCHAR(60), "
               "port INTEGER, seq INTEGER)")
        self.q(f"CREATE TABLE IF NOT EXISTS athletes (id {pk}, race_id INTEGER, race_no INTEGER, forename VARCHAR(60), "
               "surname VARCHAR(80), category VARCHAR(20), club VARCHAR(100), age_group VARCHAR(60), race VARCHAR(40), "
               "planned_start VARCHAR(20), btf_pass VARCHAR(40), dob VARCHAR(20))")
        self.q(f"CREATE TABLE IF NOT EXISTS chips (id {pk}, race_id INTEGER, race_no INTEGER, chip VARCHAR(24))")
        self.q(f"CREATE TABLE IF NOT EXISTS race_events (id {pk}, race_id INTEGER, race VARCHAR(40), step INTEGER, "
               "segment VARCHAR(60), point VARCHAR(60))")
        self.q("CREATE TABLE IF NOT EXISTS settings (name VARCHAR(60) PRIMARY KEY, value VARCHAR(200))")
        for t in ("reads", "penalties"):              # databases made before races existed: add the key column
            if "race_id" not in self.columns(t):
                self.q(f"ALTER TABLE {t} ADD COLUMN race_id INTEGER")
        if self.q("SELECT COUNT(*) FROM reads WHERE race_id IS NULL")[0][0][0] or \
                self.q("SELECT COUNT(*) FROM penalties WHERE race_id IS NULL")[0][0][0]:
            old = self.find_or_create("Legacy data (before races were added)", "", "", "")
            for t in ("reads", "penalties"):
                self.q(f"UPDATE {t} SET race_id=? WHERE race_id IS NULL", (old,))

    def q(self, sql, args=()):
        with self.lock:
            if self.kind == "mysql":
                self.db.ping(reconnect=True)
                sql = sql.replace("?", "%s")
            cur = self.db.cursor()
            cur.execute(sql, args)
            rows = cur.fetchall() if cur.description else []
            last = cur.lastrowid
            cur.close()
            return rows, last

    def columns(self, table):
        if self.kind == "mysql":
            return [r[0].lower() for r in self.q("SELECT column_name FROM information_schema.columns "
                                                 "WHERE table_schema=DATABASE() AND table_name=?", (table,))[0]]
        return [r[1].lower() for r in self.q(f"PRAGMA table_info({table})")[0]]

    # ---- races
    def find_or_create(self, name, date, venue="", extra=""):
        rows = self.q("SELECT id,venue,extra FROM races WHERE name=? AND race_date=?", (name, date))[0]
        if rows:
            if (rows[0][1] or "", rows[0][2] or "") != (venue, extra):
                self.q("UPDATE races SET venue=?, extra=? WHERE id=?", (venue, extra, rows[0][0]))
            return rows[0][0]
        return self.q("INSERT INTO races (name,race_date,venue,extra,created) VALUES (?,?,?,?,?)",
                      (name, date, venue, extra, now()))[1]

    def races(self):
        out = []
        for r in self.q("SELECT id,name,race_date,venue FROM races ORDER BY race_date DESC, id DESC")[0]:
            n = lambda t, live=False: self.q(f"SELECT COUNT(*) FROM {t} WHERE race_id=?" + (" AND deleted=0" if live else ""), (r[0],))[0][0][0]
            out.append(dict(id=r[0], name=r[1], date=r[2] or "", venue=r[3] or "", athletes=n("athletes"), readers=n("readers"),
                            chips=n("chips"), reads=n("reads", True), starts=n("wave_starts", True), penalties=n("penalties", True)))
        return out

    def race(self, rid):
        r = self.q("SELECT id,name,race_date,venue,extra FROM races WHERE id=?", (rid,))[0]
        return dict(id=r[0][0], name=r[0][1], date=r[0][2] or "", venue=r[0][3] or "", extra=r[0][4] or "") if r else None

    def race_exists(self, name, date):
        r = self.q("SELECT id FROM races WHERE name=? AND race_date=?", (name, date))[0]
        return r[0][0] if r else None

    def race_add(self, name, date, venue=""):
        return self.q("INSERT INTO races (name,race_date,venue,extra,created) VALUES (?,?,?,?,?)", (name, date, venue, "", now()))[1]

    def export_race(self, rid):
        """Everything belonging to one race (its details and every table), as a dict ready for json.dumps."""
        r = self.q("SELECT name,race_date,venue,extra,created FROM races WHERE id=?", (rid,))[0]
        if not r: raise ValueError("No such race")
        tables = {}
        for t in RACE_TABLES:
            cols = [c for c in self.columns(t) if c not in ("id", "race_id")]
            rows = self.q(f"SELECT {','.join(cols)} FROM {t} WHERE race_id=? ORDER BY id", (rid,))[0]
            tables[t] = dict(columns=cols, rows=[list(x) for x in rows])
        return dict(format=EXPORT_FORMAT, version=EXPORT_VERSION, exported=now(),
                    race=dict(name=r[0][0], date=r[0][1] or "", venue=r[0][2] or "", extra=r[0][3] or "", created=r[0][4] or ""),
                    tables=tables)

    def _insert_many(self, table, rid, cols, rows):
        if not cols or not rows: return
        sql = f"INSERT INTO {table} (race_id,{','.join(cols)}) VALUES (?{',?' * len(cols)})"
        if self.kind == "mysql": sql = sql.replace("?", "%s")
        cur = self.db.cursor()
        try: cur.executemany(sql, [(rid,) + tuple(r) for r in rows])
        finally: cur.close()

    def import_race(self, data, on_exists="copy"):
        """Load a file made by export_race into this database, all or nothing.
        on_exists 'copy': a race with the same name and date is left alone and this one is added as '... (imported)';
        'replace': that race's data is deleted and replaced by the file's.  -> (race id, race name, {table: rows}, replaced)"""
        if not isinstance(data, dict) or data.get("format") != EXPORT_FORMAT:
            raise ValueError("That is not a race export file (one made by Export on the Races screen)")
        if not isinstance(data.get("version"), int) or data["version"] > EXPORT_VERSION:
            raise ValueError("This file was made by a newer version of the program - update this PC's copy first")
        meta = data.get("race")
        if not isinstance(meta, dict): raise ValueError("The file has no race details")
        name, date = str(meta.get("name") or "").strip(), str(meta.get("date") or "").strip()
        venue, extra = str(meta.get("venue") or ""), str(meta.get("extra") or "")
        if not name or name.endswith("[TEST]"): raise ValueError("The race name in the file cannot be used")
        tabs = data.get("tables") if isinstance(data.get("tables"), dict) else {}
        plan = {}
        for t in RACE_TABLES:
            spec = tabs.get(t)
            if spec is None: plan[t] = ([], []); continue
            if not (isinstance(spec, dict) and isinstance(spec.get("columns"), list) and isinstance(spec.get("rows"), list)):
                raise ValueError(f"The '{t}' table in the file is damaged")
            cols, rows = spec["columns"], spec["rows"]
            ok = [c for c in self.columns(t) if c not in ("id", "race_id")]
            keep = [i for i, c in enumerate(cols) if c in ok]
            for r in rows:
                if not isinstance(r, list) or len(r) != len(cols) or any(not isinstance(v, (str, int, float, type(None))) for v in r):
                    raise ValueError(f"The '{t}' table in the file is damaged")
            plan[t] = ([cols[i] for i in keep], [[r[i] for i in keep] for r in rows])
        with self.lock:
            self.q("BEGIN" if self.kind == "sqlite" else "START TRANSACTION")
            try:
                ex, replaced = self.race_exists(name, date), False
                if ex and on_exists != "replace" and not any(       # a new PC's empty race made from the workbook: just fill it
                        self.q(f"SELECT COUNT(*) FROM {t} WHERE race_id=?", (ex,))[0][0][0] for t in EMPTY_TABLES):
                    on_exists = "replace"
                if ex and on_exists == "replace":
                    rid, replaced = ex, True
                    self.q("UPDATE races SET venue=?, extra=? WHERE id=?", (venue, extra, rid))
                    for t in RACE_TABLES: self.q(f"DELETE FROM {t} WHERE race_id=?", (rid,))
                else:
                    if ex:
                        n, new = 1, f"{name[:120]} (imported)"
                        while self.race_exists(new, date): n += 1; new = f"{name[:120]} (imported {n})"
                        name = new
                    rid = self.q("INSERT INTO races (name,race_date,venue,extra,created) VALUES (?,?,?,?,?)",
                                 (name, date, venue, extra, now()))[1]
                for t, (cols, rows) in plan.items(): self._insert_many(t, rid, cols, rows)
                self.q("COMMIT")
            except Exception as e:
                try: self.q("ROLLBACK")
                except Exception: pass
                raise ValueError(f"Import failed - nothing was changed ({e})")
        return rid, name, {t: len(r) for t, (c, r) in plan.items()}, replaced

    # ---- event types (race_events): one set per race, edited on the Events screen
    def events_rows(self, rid=None):
        return [tuple(r) for r in self.q("SELECT race,step,segment,point FROM race_events WHERE race_id=? ORDER BY id", (rid or self.rid,))[0]]

    def events_list(self):
        return [dict(id=r[0], race=r[1], step=r[2], segment=r[3] or "", point=r[4])
                for r in self.q("SELECT id,race,step,segment,point FROM race_events WHERE race_id=? ORDER BY id", (self.rid,))[0]]

    def events_replace(self, rid, rows):
        """rows: [(race code, order, segment, point)].  Rows without a race code, a point or a whole-number order are skipped."""
        with self.lock:
            self.q("DELETE FROM race_events WHERE race_id=?", (rid,))
            for race, step, seg, point in rows:
                try: step = int(step)
                except (TypeError, ValueError): continue
                if race is None or point is None or not str(race).strip() or not str(point).strip(): continue
                self.q("INSERT INTO race_events (race_id,race,step,segment,point) VALUES (?,?,?,?,?)",
                       (rid, str(race).strip(), step, str(seg or "").strip(), str(point).strip()))

    def event_save(self, eid, race, step, seg, point):
        if eid: self.q("UPDATE race_events SET race=?, step=?, segment=?, point=? WHERE id=? AND race_id=?", (race, step, seg, point, eid, self.rid))
        else: self.q("INSERT INTO race_events (race_id,race,step,segment,point) VALUES (?,?,?,?,?)", (self.rid, race, step, seg, point))

    def event_delete(self, eid):
        self.q("DELETE FROM race_events WHERE id=? AND race_id=?", (eid, self.rid))

    def copy_race_data(self, src, dst, readers=True, athletes=False, chips=False, starts=False, events=False):
        with self.lock:
            if starts:
                for r in self.q("SELECT race_no,start_tod,source,station,created FROM wave_starts WHERE race_id=? AND deleted=0 ORDER BY id", (src,))[0]:
                    self.q("INSERT INTO wave_starts (race_id,race_no,start_tod,source,station,deleted,created) VALUES (?,?,?,?,?,0,?)", (dst,) + tuple(r))
            if events:
                for r in self.q("SELECT race,step,segment,point FROM race_events WHERE race_id=? ORDER BY id", (src,))[0]:
                    self.q("INSERT INTO race_events (race_id,race,step,segment,point) VALUES (?,?,?,?,?)", (dst,) + tuple(r))
            if readers:
                for r in self.q("SELECT ip,point,port,seq FROM readers WHERE race_id=? ORDER BY seq,id", (src,))[0]:
                    self.q("INSERT INTO readers (race_id,ip,point,port,seq) VALUES (?,?,?,?,?)", (dst,) + tuple(r))
            if athletes:
                cols = ",".join(ATH_FIELDS)
                for r in self.q(f"SELECT {cols} FROM athletes WHERE race_id=?", (src,))[0]:
                    self.q(f"INSERT INTO athletes (race_id,{cols}) VALUES (?{',?' * len(ATH_FIELDS)})", (dst,) + tuple(r))
            if chips:
                for r in self.q("SELECT race_no,chip FROM chips WHERE race_id=?", (src,))[0]:
                    self.q("INSERT INTO chips (race_id,race_no,chip) VALUES (?,?,?)", (dst,) + tuple(r))

    # ---- settings shared by every program using this database (e.g. which race is current)
    def setting(self, name, default=None):
        r = self.q("SELECT value FROM settings WHERE name=?", (name,))[0]
        return r[0][0] if r else default

    def set_setting(self, name, value):
        with self.lock:
            if self.q("SELECT name FROM settings WHERE name=?", (name,))[0]:
                self.q("UPDATE settings SET value=? WHERE name=?", (str(value), name))
            else:
                self.q("INSERT INTO settings (name,value) VALUES (?,?)", (name, str(value)))

    # ---- chips (what used to be the ChipAssignment tab)
    def chips(self):
        return [dict(id=r[0], race_no=r[1], chip=r[2]) for r in
                self.q("SELECT id,race_no,chip FROM chips WHERE race_id=? ORDER BY race_no,id", (self.rid,))[0]]

    def chip_map(self):
        """{chip id: race no} for the active race"""
        return {str(r[0]).lower(): int(r[1]) for r in self.q("SELECT chip,race_no FROM chips WHERE race_id=?", (self.rid,))[0]}

    def chip_save(self, cid, race_no, chip):
        if cid:
            self.q("UPDATE chips SET race_no=?, chip=? WHERE id=? AND race_id=?", (race_no, chip, cid, self.rid))
        else:
            self.q("INSERT INTO chips (race_id,race_no,chip) VALUES (?,?,?)", (self.rid, race_no, chip))

    def chip_set(self, race_no, chip):
        """One chip per race number: change the athlete's chip, or add it."""
        with self.lock:
            if self.q("SELECT id FROM chips WHERE race_id=? AND race_no=?", (self.rid, race_no))[0]:
                self.q("UPDATE chips SET chip=? WHERE race_id=? AND race_no=?", (chip, self.rid, race_no))
            else:
                self.q("INSERT INTO chips (race_id,race_no,chip) VALUES (?,?,?)", (self.rid, race_no, chip))

    def chip_delete(self, cid):
        self.q("DELETE FROM chips WHERE id=? AND race_id=?", (cid, self.rid))

    def chips_replace(self, rows):
        with self.lock:
            self.q("DELETE FROM chips WHERE race_id=?", (self.rid,))
            for no, chip in rows: self.q("INSERT INTO chips (race_id,race_no,chip) VALUES (?,?,?)", (self.rid, no, chip))

    # ---- crossings
    def add_read(self, bib, point, tod, chip, ip, source, note="", deleted=0):
        return self.q("INSERT INTO reads (race_id,race_no,point,tod,chip,ip,source,deleted,note,created) "
                      "VALUES (?,?,?,?,?,?,?,?,?,?)", (self.rid, bib, point, tod, chip, ip, source, deleted, note, now()))[1]

    def reads(self, bib=None, deleted=False):
        sql, args, cond = "SELECT id,race_no,point,tod,chip,ip,source,deleted,note FROM reads", [self.rid], ["race_id=?"]
        if bib is not None: cond.append("race_no=?"); args.append(bib)
        if not deleted: cond.append("deleted=0")
        rows = self.q(sql + " WHERE " + " AND ".join(cond) + " ORDER BY tod,id", args)[0]
        return [dict(id=r[0], bib=r[1], point=r[2], tod=r[3], chip=r[4] or "", ip=r[5] or "", source=r[6],
                     deleted=r[7], note=r[8] or "") for r in rows]

    def set_deleted(self, table, rid, flag):
        assert table in ("reads", "penalties", "wave_starts")
        self.q(f"UPDATE {table} SET deleted=? WHERE id=?", (flag, rid))

    def relabel(self, rid, point):
        self.q("UPDATE reads SET point=?, note=? WHERE id=?", (point, "point changed by operator", rid))

    # ---- penalties
    def add_penalty(self, bib, seconds, reason):
        return self.q("INSERT INTO penalties (race_id,race_no,seconds,reason,deleted,created) VALUES (?,?,?,?,0,?)",
                      (self.rid, bib, seconds, reason, now()))[1]

    def penalties(self, bib=None, deleted=False):
        sql, args, cond = "SELECT id,race_no,seconds,reason,deleted FROM penalties", [self.rid], ["race_id=?"]
        if bib is not None: cond.append("race_no=?"); args.append(bib)
        if not deleted: cond.append("deleted=0")
        return [dict(id=r[0], bib=r[1], seconds=r[2], reason=r[3] or "", deleted=r[4])
                for r in self.q(sql + " WHERE " + " AND ".join(cond) + " ORDER BY id", args)[0]]

    # ---- wave start times (written by the start app)
    def wave_starts(self):
        """{race no: start time of day in seconds}. If an athlete has more than one live start, the earlier ones are
        ignored and the latest (highest id) is used - see start_duplicates()."""
        return {r[0]: r[1] for r in self.q("SELECT race_no,start_tod FROM wave_starts WHERE race_id=? "
                                           "AND deleted=0 ORDER BY id", (self.rid,))[0]}

    def start_duplicates(self):
        """{race no: [(id, start time), ...oldest first]} for athletes with more than one live start."""
        by = {}
        for i, b, t in self.q("SELECT id,race_no,start_tod FROM wave_starts WHERE race_id=? AND deleted=0 ORDER BY id", (self.rid,))[0]:
            by.setdefault(b, []).append((i, t))
        return {b: r for b, r in by.items() if len(r) > 1}

    def start_rows(self):
        return [dict(id=r[0], bib=r[1], tod=r[2], source=r[3] or "", station=r[4] or "")
                for r in self.q("SELECT id,race_no,start_tod,source,station FROM wave_starts WHERE race_id=? "
                                "AND deleted=0 ORDER BY id", (self.rid,))[0]]

    def add_start(self, bib, tod, source="start app", station=""):
        with self.lock:                               # a restart replaces the earlier start (kept, marked deleted)
            self.q("UPDATE wave_starts SET deleted=1 WHERE race_id=? AND race_no=? AND deleted=0", (self.rid, bib))
            return self.q("INSERT INTO wave_starts (race_id,race_no,start_tod,source,station,deleted,created) "
                          "VALUES (?,?,?,?,?,0,?)", (self.rid, bib, tod, source, station, now()))[1]

    # ---- readers (what used to be the Reader tab)
    def readers(self):
        return [dict(id=r[0], ip=r[1], point=r[2], port=r[3], seq=r[4]) for r in
                self.q("SELECT id,ip,point,port,seq FROM readers WHERE race_id=? ORDER BY seq,id", (self.rid,))[0]]

    def reader_add(self, ip, point, port=None):
        with self.lock:
            m = self.q("SELECT MAX(seq) FROM readers WHERE race_id=?", (self.rid,))[0][0][0] or 0
            return self.q("INSERT INTO readers (race_id,ip,point,port,seq) VALUES (?,?,?,?,?)",
                          (self.rid, ip, point, port, m + 1))[1]

    def reader_update(self, rid, ip, point, port):
        self.q("UPDATE readers SET ip=?, point=?, port=? WHERE id=? AND race_id=?", (ip, point, port, rid, self.rid))

    def reader_delete(self, rid):
        self.q("DELETE FROM readers WHERE id=? AND race_id=?", (rid, self.rid))

    def reader_move(self, rid, delta):
        with self.lock:
            rows = self.readers()
            i = next((k for k, r in enumerate(rows) if r["id"] == rid), None)
            if i is None or not 0 <= i + delta < len(rows): return
            rows[i], rows[i + delta] = rows[i + delta], rows[i]
            for k, r in enumerate(rows, 1): self.q("UPDATE readers SET seq=? WHERE id=?", (k, r["id"]))

    def readers_replace(self, rows):
        with self.lock:
            self.q("DELETE FROM readers WHERE race_id=?", (self.rid,))
            for ip, point, port in rows: self.reader_add(ip, point, port)

    # ---- athletes (what used to be the Athlete tab)
    def athletes(self):
        sql = "SELECT " + ",".join(ATH_FIELDS) + " FROM athletes WHERE race_id=? ORDER BY race_no"
        return [{f: ("" if v is None else v) for f, v in zip(ATH_FIELDS, r)} for r in self.q(sql, (self.rid,))[0]]

    def athlete_save(self, d):
        """Insert or update by race number. Returns 'added' or 'updated'."""
        with self.lock:
            have = self.q("SELECT id FROM athletes WHERE race_id=? AND race_no=?", (self.rid, d["race_no"]))[0]
            vals = [d[f] for f in ATH_FIELDS]
            if have:
                sets = ",".join(f"{f}=?" for f in ATH_FIELDS[1:])
                self.q(f"UPDATE athletes SET {sets} WHERE id=?", vals[1:] + [have[0][0]]); return "updated"
            self.q(f"INSERT INTO athletes (race_id,{','.join(ATH_FIELDS)}) VALUES (?{',?' * len(ATH_FIELDS)})",
                   [self.rid] + vals); return "added"

    def athlete_delete(self, race_no):
        self.q("DELETE FROM athletes WHERE race_id=? AND race_no=?", (self.rid, race_no))

    def athletes_replace(self, rows):
        with self.lock:
            self.q("DELETE FROM athletes WHERE race_id=?", (self.rid,))
            for d in rows: self.athlete_save(d)

    def start_history(self, bib):
        """Every wave start ever recorded for this athlete (including replaced / deleted ones)."""
        return [dict(id=r[0], tod=r[1], source=r[2] or "", station=r[3] or "", deleted=r[4])
                for r in self.q("SELECT id,start_tod,source,station,deleted FROM wave_starts WHERE race_id=? "
                                "AND race_no=? ORDER BY id", (self.rid, bib))[0]]

    def restore_start(self, sid, bib):
        with self.lock:                                 # only one start can be live
            self.q("UPDATE wave_starts SET deleted=1 WHERE race_id=? AND race_no=? AND deleted=0", (self.rid, bib))
            self.q("UPDATE wave_starts SET deleted=0 WHERE id=?", (sid,))

    def clear(self):
        """Empty this race's crossings and penalties (never other races, never wave starts)."""
        self.q("DELETE FROM reads WHERE race_id=?", (self.rid,))
        self.q("DELETE FROM penalties WHERE race_id=?", (self.rid,))


def read_race_details(wb, path):
    """'Race Details' tab = label/value rows (Name, Date, Venue, ...). Missing tab -> name from the file name."""
    info = dict(name="", date="", venue="", extra={})
    if wb is not None and "Race Details" in wb.sheetnames:
        for r in wb["Race Details"].iter_rows(values_only=True):
            if not r or not r[0] or len(r) < 2 or r[1] is None: continue
            lab, val = key(r[0]), r[1]
            if isinstance(val, (dt.datetime, dt.date)): val = val.strftime("%Y-%m-%d")
            if lab == "name": info["name"] = str(val).strip()
            elif lab == "date": info["date"] = str(val).strip()
            elif lab == "venue": info["venue"] = str(val).strip()
            else: info["extra"][str(r[0]).strip()] = str(val)
    if not info["name"]:
        info["name"] = os.path.splitext(os.path.basename(path))[0]
    info["extra"] = json.dumps(info["extra"]) if info["extra"] else ""
    return info


def resolve_db_path(p):
    """Accept a pasted path with quotes, or just the folder: a folder means <folder>\\race_results.db."""
    p = str(p or "").strip().strip('"').strip("'")
    return os.path.join(p, "race_results.db") if p and os.path.isdir(p) else p


def parse_clock(t):
    """'08:29:51', '8:29', '08:29:51.25', '8:29:51 AM' -> seconds after midnight (None if not a time of day)"""
    m = re.fullmatch(r"\s*(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(am|pm)?\s*", str(t), re.I)
    if not m: return None
    h, mi, sec, ap = int(m[1]), int(m[2]), float(m[3] or 0), (m[4] or "").lower()
    if ap == "pm" and h < 12: h += 12
    if ap == "am" and h == 12: h = 0
    if h > 23 or mi > 59 or sec >= 60: return None
    return round(h * 3600 + mi * 60 + sec, 2)


def pretty_date(d):
    try: return dt.datetime.strptime(d, "%Y-%m-%d").strftime("%d %b %Y").lstrip("0")
    except (ValueError, TypeError): return d or ""


# ---------------------------------------------------------------- athlete / reader data helpers
RACE_TABLES = ("readers", "athletes", "chips", "wave_starts", "penalties", "reads", "race_events")     # every table that holds a race's data
EMPTY_TABLES = tuple(t for t in RACE_TABLES if t != "race_events")      # a race with rows in none of these counts as empty
TEST_SOURCE = "Test data [TEST]"          # hidden race holding the data test mode starts from (athletes, readers, chips, starts, events)
EXPORT_FORMAT, EXPORT_VERSION = "ipico-race-export", 1
ATH_FIELDS = ("race_no", "forename", "surname", "category", "club", "age_group", "race", "planned_start", "btf_pass", "dob")
ATH_HEADERS = ["Race No", "Start Time", "Forename", "Surname", "Category", "Club", "Age Group", "BTF/Pass", "DOB", "Race"]
ATH_FIELD_OF = {"race no": "race_no", "raceno": "race_no", "number": "race_no", "start time": "planned_start",
                "forename": "forename", "first name": "forename", "firstname": "forename", "surname": "surname",
                "last name": "surname", "lastname": "surname", "category": "category", "club": "club",
                "age group": "age_group", "agegroup": "age_group", "btf/pass": "btf_pass", "btf pass": "btf_pass",
                "btf": "btf_pass", "dob": "dob", "date of birth": "dob", "race": "race"}


def clean_athlete(raw, events):
    """raw: dict of field -> text. Returns (clean dict, [problems])."""
    errs, c = [], {}
    g = lambda k: ("" if raw.get(k) is None else str(raw.get(k))).strip()
    try:
        n = float(g("race_no"))
        if n != int(n) or n <= 0: raise ValueError
        c["race_no"] = int(n)
    except ValueError:
        errs.append("Race No must be a whole number above 0"); c["race_no"] = None
    c["forename"], c["surname"] = g("forename"), g("surname")
    c["club"], c["age_group"], c["btf_pass"] = g("club"), g("age_group"), g("btf_pass")
    cat = g("category"); c["category"] = {"female": "Female", "open": "Open"}.get(cat.lower(), cat)
    rc = g("race")
    if rc:
        if key(rc) in events: rc = events[key(rc)]["name"]
        else: errs.append(f"Race '{rc}' is not one of: " + ", ".join(e["name"] for e in events.values()))
    c["race"] = rc
    ps = g("planned_start"); c["planned_start"] = ""
    if ps:
        try:
            p = [float(x) for x in ps.split(":")]
            if len(p) not in (2, 3) or p[0] > 23 or p[1] > 59: raise ValueError
            c["planned_start"] = f"{int(p[0]):02d}:{int(p[1]):02d}:{int(p[2]) if len(p) == 3 else 0:02d}"
        except ValueError:
            errs.append("Start Time must be hh:mm or hh:mm:ss")
    d = g("dob"); c["dob"] = d
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%Y/%m/%d"):
        try: c["dob"] = dt.datetime.strptime(d, f).strftime("%Y-%m-%d"); break
        except ValueError: pass
    return c, errs


def wb_athlete_rows(wb):
    """Athlete tab -> [(line, {field: text})]"""
    out = []
    if "Athlete" not in wb.sheetnames: return out
    rows = list(wb["Athlete"].iter_rows(values_only=True))
    if not rows: return out
    h = {ATH_FIELD_OF[str(c).strip().lower()]: i for i, c in enumerate(rows[0]) if c and str(c).strip().lower() in ATH_FIELD_OF}
    for line, r in enumerate(rows[1:], 2):
        if r and isinstance(r[0], (int, float)):
            d = {}
            for f, i in h.items():
                v = r[i] if i < len(r) else None
                if f == "planned_start":
                    sec = to_sec(v); v = fmt(sec)[:8] if sec is not None else ""
                elif isinstance(v, (dt.datetime, dt.date)): v = v.strftime("%Y-%m-%d")
                d[f] = "" if v is None else v
            out.append((line, d))
    return out


def wb_reader_rows(wb):
    """Reader tab -> [(ip, point, port)]; 'Swim out / Run Out' in one cell becomes two rows."""
    out = []
    if "Reader" not in wb.sheetnames: return out
    for r in wb["Reader"].iter_rows(min_row=2, values_only=True):
        if r and r[0] and len(r) > 1 and r[1]:
            for lab in str(r[1]).split("/"):
                if lab.strip(): out.append((str(r[0]).strip(), lab.strip(), None))
    return out


def wb_chip_rows(wb):
    """ChipAssignment tab (BIB, CHIP) -> [(race no, chip)]"""
    out = []
    if "ChipAssignment" in wb.sheetnames:
        for r in wb["ChipAssignment"].iter_rows(min_row=2, values_only=True):
            if r and isinstance(r[0], (int, float)) and len(r) > 1 and r[1]:
                out.append((int(r[0]), re.sub(r"\s+", "", str(r[1])).lower()))
    return out


def clean_chip(num, chip):
    """-> (race no or None, chip id lowercase, [problems])"""
    errs, bib = [], None
    try:
        n = float(str(num).strip())
        if n != int(n) or n <= 0: raise ValueError
        bib = int(n)
    except ValueError:
        errs.append("Race Number must be a whole number above 0")
    c = re.sub(r"\s+", "", str(chip or "")).lower()
    if not re.fullmatch(r"[0-9a-f]{8,16}", c):
        errs.append("the chip must be hexadecimal characters 0-9 a-f (normally 12, e.g. 058000a7ae1e)")
    return bib, c, errs


def parse_chip_csv(text):
    """CSV text: first column race number, second column chip (a heading row is optional) -> [(line, number, chip)]"""
    text = text.lstrip("\ufeff")
    if not text.strip(): raise ValueError("The file is empty")
    delim = max((",", ";", "\t"), key=text.splitlines()[0].count)
    rows = [(n, r) for n, r in enumerate(csv.reader(io.StringIO(text), delimiter=delim), 1) if any(c.strip() for c in r)]
    items = [(n, (r[0] if r else "").strip(), (r[1] if len(r) > 1 else "").strip()) for n, r in rows]
    if items and not re.fullmatch(r"\d+(\.0+)?", items[0][1]): items = items[1:]
    return items


def wb_tab_starts(wb):
    """The old StartTime tab -> {race no: start seconds}"""
    out = {}
    if "StartTime" in wb.sheetnames:
        for r in wb["StartTime"].iter_rows(min_row=2, values_only=True):
            if r and isinstance(r[0], (int, float)) and len(r) > 1 and to_sec(r[1]) is not None:
                out[int(r[0])] = to_sec(r[1])
    return out


def parse_athlete_csv(text):
    """CSV text (comma, semicolon or tab separated; header row names the columns) -> [(line, {field: text})]"""
    text = text.lstrip("\ufeff")
    if not text.strip(): raise ValueError("The file is empty")
    first = text.splitlines()[0]
    delim = max((",", ";", "\t"), key=first.count)
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    header = [h.strip().lower() for h in rows[0]]
    cols = {ATH_FIELD_OF[h]: i for i, h in enumerate(header) if h in ATH_FIELD_OF}
    if "race_no" not in cols:
        raise ValueError("The first row must be a header containing 'Race No' (expected columns: " + ", ".join(ATH_HEADERS) + ")")
    return [(n, {f: (r[i] if i < len(r) else "") for f, i in cols.items()})
            for n, r in enumerate(rows[1:], 2) if any(c.strip() for c in r)]


# ---------------------------------------------------------------- race data
# ---------------------------------------------------------------- USB / serial chip reader (assigns chips to race numbers)
LITE_RE = re.compile(r"aa[0-9a-f]{34}", re.I)
HEX12_RE = re.compile(r"(?<![0-9a-fA-F])[0-9a-fA-F]{12}(?![0-9a-fA-F])")


def chips_in(text):
    """Chip ids found in text from a reader: Lite-style 'aa..' records, else any 12-hex-character id."""
    out = [m.group(0)[4:16].lower() for m in LITE_RE.finditer(text)]
    return out or [m.group(0).lower() for m in HEX12_RE.finditer(text)]


def norm_port(p):
    p = str(p or "").strip()
    return f"COM{p}" if p.isdigit() else p


class ChipReader:
    """Reads chip ids from an Ipico reader attached to a COM port (pyserial).
    mode 'assign': type a race number (arm), scan the chip -> it is assigned.   mode 'check': scan -> which race number?"""
    BAUDS = [9600, 115200, 57600, 38400, 19200, 4800]

    def __init__(self, race):
        self.race = race
        self.lock = threading.RLock()
        self.status, self.port, self.baud, self.message = "disconnected", "", 0, ""
        self.mode, self.armed = "assign", None
        self.events, self.raw, self.next_id = deque(maxlen=40), deque(maxlen=25), 1
        self.stop, self.thread, self.last_seen, self.find_stop = threading.Event(), None, {}, threading.Event()

    @staticmethod
    def serial_module():
        try:
            import serial
            import serial.tools.list_ports
            return serial
        except ImportError:
            return None

    def ports(self):
        ser = self.serial_module()
        if not ser: return []
        try: return [dict(device=p.device, description=p.description or "") for p in ser.tools.list_ports.comports()]
        except Exception: return []

    def add_event(self, kind, **kw):
        with self.lock:
            e = dict(id=self.next_id, kind=kind, time=dt.datetime.now().strftime("%H:%M:%S"), **kw)
            self.next_id += 1
            self.events.append(e)
            return e

    def state(self):
        with self.lock:
            a = self.armed
            return dict(ok=True, available=self.serial_module() is not None, ports=self.ports(), status=self.status,
                        port=self.port, baud=self.baud, message=self.message, mode=self.mode,
                        saved_port=self.race.store.setting("chipreader_port", ""), saved_baud=self.race.store.setting("chipreader_baud", ""),
                        bauds=self.BAUDS, armed=dict(bib=a, name=(self.race.athletes.get(a) or {}).get("name", ""),
                                                      chip=self.race.chip_of(a)) if a else None,
                        events=list(self.events), raw=list(self.raw))

    # ---- connection
    def connect(self, port, baud):
        ser_mod = self.serial_module()
        if not ser_mod: raise ValueError("Chip reader support needs the 'pyserial' package: run  pip install pyserial  and restart the program")
        port = norm_port(port)
        if not port: raise ValueError("Choose the reader's port (or type its COM number, 1-20)")
        try: baud = int(baud or 9600)
        except ValueError: raise ValueError("Choose a speed (baud rate)")
        self.disconnect()
        try:
            ser = ser_mod.Serial(port, baud, timeout=0.3)
        except Exception as e:
            raise ValueError(f"Could not open {port}: {e}. Is it the right port, and is another program using the reader?")
        with self.lock:
            self.stop = threading.Event()
            self.status, self.port, self.baud, self.message = "connected", port, baud, f"Connected to {port} at {baud} baud"
            self.thread = threading.Thread(target=self._loop, args=(ser, self.stop), daemon=True)
            self.thread.start()
        self.race.store.set_setting("chipreader_port", port); self.race.store.set_setting("chipreader_baud", baud)

    def disconnect(self):
        with self.lock:
            self.find_stop.set(); self.stop.set(); t = self.thread
        if t and t.is_alive() and t is not threading.current_thread(): t.join(2)
        with self.lock:
            self.status, self.thread, self.armed = "disconnected", None, None
            self.message = "Disconnected"

    def _loop(self, ser, stop):
        buf = ""
        try:
            while not stop.is_set():
                data = ser.read(256)
                if not data: continue
                buf += data.decode("latin1")
                for m in list(LITE_RE.finditer(buf)):                      # whole Lite-style records
                    self._seen(m.group(0), [m.group(0)[4:16].lower()])
                buf = LITE_RE.sub("", buf)
                *lines, buf = re.split(r"[\r\n]+", buf)
                if len(buf) > 300: lines.append(buf); buf = ""
                for ln in lines:
                    if ln.strip(): self._seen(ln, chips_in(ln))
        except Exception as e:
            with self.lock:
                if not stop.is_set(): self.status, self.message = "error", f"The reader stopped sending data ({e}). Unplugged? Press Connect to try again."
        finally:
            try: ser.close()
            except Exception: pass

    def _seen(self, raw, chips):
        with self.lock:
            self.raw.append(raw.strip()[:120])
        for c in chips: self.on_chip(c)

    # ---- find the reader: listen on every port (all speeds) while the operator scans a chip
    def find(self):
        ser_mod = self.serial_module()
        if not ser_mod: raise ValueError("Chip reader support needs the 'pyserial' package: run  pip install pyserial  and restart the program")
        with self.lock:
            if self.status == "searching": return
        self.disconnect()
        with self.lock:
            self.find_stop = threading.Event(); self.status = "searching"
        threading.Thread(target=self._find, args=(ser_mod, self.find_stop), daemon=True).start()

    def _find(self, ser_mod, stopev):
        cands = [p["device"] for p in self.ports()]
        if os.name == "nt": cands += [f"COM{i}" for i in range(1, 21) if f"COM{i}" not in cands]
        found = {}
        for baud in self.BAUDS:
            if stopev.is_set() or found: break
            with self.lock: self.message = f"Searching ({len(cands)} ports, speed {baud}) - keep scanning a chip on the reader"
            probe_stop = threading.Event()

            def probe(port, baud=baud):
                try: ser = ser_mod.Serial(port, baud, timeout=0.2)
                except Exception: return
                buf, end = "", time.time() + 5
                try:
                    while time.time() < end and not probe_stop.is_set() and not stopev.is_set():
                        d = ser.read(256)
                        if d:
                            buf += d.decode("latin1")
                            if chips_in(buf): found.update(port=port, baud=baud); probe_stop.set(); return
                            buf = buf[-200:]
                finally:
                    try: ser.close()
                    except Exception: pass
            ts = [threading.Thread(target=probe, args=(p,), daemon=True) for p in cands]
            for t in ts: t.start()
            for t in ts: t.join()
        if stopev.is_set(): return
        if found:
            try: self.connect(found["port"], found["baud"]); self.message = f"Found the reader on {found['port']} at {found['baud']} baud - connected"
            except ValueError as e:
                with self.lock: self.status, self.message = "disconnected", str(e)
        else:
            with self.lock:
                self.status, self.message = "disconnected", ("No reader found. Check it is plugged in and switched on, keep scanning a chip while it searches, "
                                                              "or choose the port by hand.")

    # ---- what to do with a scanned chip
    def on_chip(self, chip):
        now = time.time()
        with self.lock:
            if now - self.last_seen.get(chip, 0) < 3: return        # the reader repeats a chip held on it
            self.last_seen[chip] = now
            mode, armed = self.mode, self.armed
        race = self.race
        if mode == "check":
            bib = race.chips.get(chip)
            if bib is None: self.add_event("unassigned", chip=chip)
            else: self.add_event("check", chip=chip, bib=bib, name=(race.athletes.get(bib) or {}).get("name", ""))
        elif armed is None:
            self.add_event("no_number", chip=chip)
        else:
            self.assign(armed, chip, replace=False)

    def assign(self, bib, chip, replace):
        r = self.race.chip_assign(bib, chip, replace)
        name = (self.race.athletes.get(bib) or {}).get("name", "")
        if r["status"] in ("assigned", "same"):
            with self.lock: self.armed = None
            self.add_event(r["status"], chip=chip, bib=bib, name=name, replaced=r.get("replaced"), moved_from=r.get("moved_from"))
        else:
            self.add_event("conflict", chip=chip, bib=bib, name=name, owner=r.get("owner"),
                           owner_name=(self.race.athletes.get(r.get("owner")) or {}).get("name", ""), bib_chip=r.get("bib_chip"))


class ImportReport(Exception):
    """Carries an import report (with its problems) back to the screen."""
    def __init__(self, report): super().__init__(report.get("error", "")); self.report = report


class Race:
    def __init__(self, a):
        self.a = a
        self.chips = {}                       # chip id -> race no (from the chips table)
        self.events = {}                      # this race's event types (from the race_events table)
        self.page_cache, self.page_lock = {}, threading.RLock()       # results pages built from the database, kept for a few seconds
        self.athletes, self.bad_race, self.fallback_start = {}, {}, {}
        self.readers, self.reader_ports = {}, {}
        self.starts = {}                      # wave start per athlete - from the database (start app)
        self.dup_warned = set()               # duplicate start times already reported on the console
        self.mode, self.message, self.is_test = "idle", "", False     # idle | test | online | offline
        self.stop_flag, self.run_thread, self.mode_lock = False, None, threading.RLock()
        self.start_only = set()
        self.seen = {}
        self.status = {}
        self.clients, self.force_html = [], False
        self.recent = deque(maxlen=300)
        self.store = Store(a)
        self.wb_info = None                   # Race Details of the optional workbook (for the Races screen)
        self.migrate_event_snapshots()
        wb = None
        if a.xlsx:                            # the workbook is optional: it is only ever an import source
            if not self.workbook_available():
                print(f"Note: the workbook {a.xlsx} was not found (or openpyxl is missing) - carrying on with the database alone.")
            else:
                try: wb = self.workbook()
                except ValueError as e: print("! " + str(e))
        if wb is not None:
            self.wb_info = read_race_details(wb, a.xlsx)
            done = self.store.setting("workbook_imported")
            if not done or getattr(a, "reimport_workbook", False): self.import_workbook(wb, force=bool(done))
            else:
                print(f"Note: the workbook was already imported into the database ({done}) and is not read again - the database is "
                      "the master copy.  Run with --reimport-workbook to import it again.")
        cur = str(self.store.setting("current_race_id") or "")
        if cur.isdigit() and self.store.race(int(cur)):          # the race chosen on the Races screen
            rid = int(cur)
        else:
            real = [r for r in self.store.races() if not r["name"].endswith("[TEST]")]
            rid = real[0]["id"] if real else self.store.find_or_create("First race", dt.date.today().strftime("%Y-%m-%d"), "", "")
            self.store.set_setting("current_race_id", rid)
            if not real: print("Note: the database was empty, so a race called 'First race' was created - make your own on the Races screen.")
        self.store.rid = self.real_rid = rid
        self.real_title = self.race_title(rid)
        self.set_events(self.event_rows_for(rid))
        self.chipreader = ChipReader(self)
        self.refresh_starts()
        self.refresh_config()
        points = {key(l) for ls in self.readers.values() for l in ls}
        if not points: print("Note: no readers are set up for this race yet - add them on the Readers screen.")
        else:
            for e in self.events.values():
                for p in ([e["start"]] if e["start"] else []) + [p for _, p in e["segs"]]:
                    if key(p) not in points:
                        print(f"! Event '{e['name']}' uses point '{p}' which is not on the Readers list")
        for code, bibs in self.bad_race.items():
            print(f"! Race '{code}' (race nos {bibs[:8]}) is not on the Events screen - treated as Triathlon")

    # ---- the old workbook: optional, an import source only
    def workbook_available(self):
        return bool(self.a.xlsx and openpyxl is not None and os.path.isfile(self.a.xlsx))

    def workbook(self):
        if not self.workbook_available(): return None
        try: return openpyxl.load_workbook(self.a.xlsx, data_only=True)
        except Exception as e: raise ValueError(f"Could not read the workbook {self.a.xlsx}: {e}")

    def need_workbook(self):
        wb = self.workbook()
        if wb is None: raise ValueError("No workbook is available - start the program with --xlsx <workbook> to import from one")
        return wb

    def migrate_event_snapshots(self):
        """Older versions kept a race's event types as JSON in the settings table; move them into race_events."""
        for n, v in self.store.q("SELECT name,value FROM settings WHERE name LIKE 'events_%'")[0]:
            rid = n[7:]
            if rid.isdigit() and self.store.race(int(rid)) and not self.store.events_rows(int(rid)):
                try: self.store.events_replace(int(rid), clean_event_rows(json.loads(v)))
                except ValueError: continue
            self.store.q("DELETE FROM settings WHERE name=?", (n,))

    def import_workbook(self, wb, force=False):
        """One-off move of what only the workbook held into the database: the race named in Race Details (first run), its event
        types (Events tab), any athletes / readers / chips the race does not have yet, and the data test mode starts from.
        After this the workbook is not read again (the database is the master copy)."""
        st, a = self.store, self.a
        info, ev_rows = read_race_details(wb, a.xlsx), wb_event_rows(wb)
        events = load_events(ev_rows)
        real = lambda: [r for r in st.races() if not r["name"].endswith("[TEST]")]
        wrid = st.race_exists(info["name"], info["date"])
        if wrid is None and not real():
            wrid = st.find_or_create(info["name"], info["date"], info["venue"], info["extra"])
            print(f"Race '{info['name']}' created from the workbook's Race Details.")
        cur = str(st.setting("current_race_id") or "")
        if wrid and not (cur.isdigit() and st.race(int(cur))): st.set_setting("current_race_id", wrid)
        for r in real():                                      # event types: the workbook's for its own race and any race without
            if (force and r["id"] == wrid) or not st.events_rows(r["id"]):
                st.events_replace(r["id"], ev_rows)
        keep = st.rid
        try:
            if wrid:
                st.rid = wrid
                self.seed_from_workbook(wb, events)
            tsrc = st.find_or_create(TEST_SOURCE, "", "", "")           # what test mode starts from
            st.rid = tsrc
            if force or not st.athletes():
                st.athletes_replace([c for c in (clean_athlete(d, events)[0] for _, d in wb_athlete_rows(wb)) if c["race_no"]])
                st.readers_replace(wb_reader_rows(wb)); st.chips_replace(wb_chip_rows(wb))
                st.q("DELETE FROM wave_starts WHERE race_id=?", (tsrc,))
                for bib, tod in wb_tab_starts(wb).items(): st.add_start(bib, tod, source="StartTime tab", station="test")
                st.events_replace(tsrc, ev_rows)
        finally:
            st.rid = keep
        st.set_setting("workbook_imported", f"{now()} {os.path.basename(a.xlsx)}")
        print("The workbook has been copied into the database: event types, test data" + (", and the race's athletes, readers and chips." if wrid else "."))
        print("From now on the database is the master copy - the workbook is not read again.")

    def race_title(self, rid):
        r = self.store.race(rid)
        return r["name"] + (f" - {pretty_date(r['date'])}" if r["date"] else "")

    @property
    def title(self):
        if self.is_test: return self.real_title + "  [TEST]"
        return self.real_title

    def seed_from_workbook(self, wb, events):
        """Fill THIS race's empty athletes / readers / chips tables from the workbook's tabs."""
        arows, rrows, crows = wb_athlete_rows(wb), wb_reader_rows(wb), wb_chip_rows(wb)
        clean = [clean_athlete(d, events)[0] for _, d in arows]
        if not self.store.chips() and crows:
            self.store.chips_replace(crows)
            print(f"Chips: {len(crows)} chip assignments copied from the workbook into the database.")
        if not self.store.readers() and rrows:
            self.store.readers_replace(rrows)
            print(f"Readers: {len(rrows)} reader points copied from the workbook into the database.")
        if not self.store.athletes() and clean:
            self.store.athletes_replace([c for c in clean if c["race_no"]])
            print(f"Athletes: {len(clean)} copied from the workbook into the database.")

    def sync_config(self, wb):
        self.seed_from_workbook(wb, self.events)
        self.refresh_config()

    def refresh_config(self):
        """Reload athletes and readers from the database (changes made on the Athletes / Readers screens)."""
        ath, bad, plan, readers, ports = {}, {}, {}, {}, {}
        for r in self.store.athletes():
            rn = race_name(self.events, r["race"], r["age_group"])
            if rn is None:
                bad.setdefault(str(r["race"]), []).append(r["race_no"])
                rn = self.events["triathlon"]["name"] if "triathlon" in self.events else ""
            ath[r["race_no"]] = dict(name=f"{r['forename']} {r['surname']}".strip(), club=r["club"], age=r["age_group"],
                                     cat=r["category"], race=rn)
            plan[r["race_no"]] = to_sec(r["planned_start"]) if r["planned_start"] else None
        for r in self.store.readers():
            for lab in str(r["point"]).split("/"):
                if lab.strip(): readers.setdefault(r["ip"], []).append(lab.strip())
            if r["port"]: ports[r["ip"]] = int(r["port"])
        self.athletes, self.bad_race, self.fallback_start = ath, bad, plan
        self.chips = self.store.chip_map()
        self.readers, self.reader_ports = readers, ports
        for ip in readers: self.status.setdefault(ip, "idle" if self.mode == "idle" else "waiting")
        if self.mode in ("idle", "online"):
            for ip in [i for i in self.status if i not in readers]: self.status.pop(ip, None)

    def refresh_starts(self):
        new = self.store.wave_starts()
        for bib, rows in self.store.start_duplicates().items():          # two live starts: the earlier is ignored - say so once
            sig = (self.store.rid, bib, tuple(i for i, _ in rows))
            if sig not in self.dup_warned:
                self.dup_warned.add(sig); print("! " + dup_start_msg(bib, [t for _, t in rows]))
        changed = [b for b, t in new.items() if self.starts.get(b) != t]
        self.starts = new
        for b in changed: self.release_held(b)      # a start has arrived (or changed): count the reads that were waiting

    def release_held(self, bib):
        """Reads kept 'not counted' because the athlete had no start: count those at or after the start."""
        st = self.starts.get(bib)
        if st is None: return
        with LOCK:
            held = [r for r in self.store.reads(bib, deleted=True) if r["deleted"] and r["note"] in HELD_NOTES and r["tod"] >= st]
            if not held: return
            for r in held: self.store.q("UPDATE reads SET deleted=0, note='' WHERE id=?", (r["id"],))
            self.relabel_in_order(bib)
            self.force_html = True

    def import_starts(self):
        """One-off: copy the old workbook's StartTime tab into the wave_starts table (skips athletes already there)."""
        tab = wb_tab_starts(self.need_workbook())
        have, n = set(self.store.wave_starts()), 0
        for bib, tod in tab.items():
            if bib not in have:
                self.store.add_start(bib, tod, source="StartTime tab", station="import"); n += 1
        self.refresh_starts()
        print(f"Imported {n} start times from the StartTime tab ({len(tab) - n} already in the database).")

    # ---- which timing point is this crossing?
    def labels_for(self, ip, evt):
        labs = self.readers.get(ip, [ip])
        s = key(evt["start"]) if evt and evt["start"] else None
        if s:                                         # start-mat event (Run): only its own points, start first
            pts = {s} | {key(p) for _, p in evt["segs"]}
            labs = [l for l in labs if key(l) in pts]
            return [l for l in labs if key(l) == s] + [l for l in labs if key(l) != s]
        return [l for l in labs if key(l) not in self.start_only]

    def start_of(self, bib, mat):
        ath = self.athletes.get(bib)
        evt = self.events.get(key(ath["race"])) if ath else None
        if evt and evt["start"]: return mat.get(bib)
        st = self.starts.get(bib)                     # wave start recorded by the start app / editor
        if st is None and self.a.use_planned_starts: st = self.fallback_start.get(bib)
        return st

    def row(self, r, st):
        ath = self.athletes.get(r["bib"]) or dict(name=f"Race No {r['bib']}", club="", age="", cat="", race="Triathlon")
        sec = r["tod"] - st if st is not None else None
        return dict(id=r["id"], bib=r["bib"], name=ath["name"], age=ath["age"], club=ath["club"], cat=ath["cat"],
                    race=ath["race"], point=r["point"], tod=fmt(r["tod"]), todsec=r["tod"], sec=sec,
                    elapsed=fmt(sec) if sec is not None else "", start=fmt(st) if st is not None else "",
                    chip=r["chip"], ip=r["ip"], source=r["source"], note=r["note"], deleted=r["deleted"])

    def rows(self, deleted=False, bib=None):
        """All crossings with athlete details and time since start (edits applied)."""
        self.refresh_starts()
        reads = self.store.reads(bib, deleted=True)
        mat = {}
        for r in reads:                                # start-mat events: first live start read = start
            ath = self.athletes.get(r["bib"])
            evt = self.events.get(key(ath["race"])) if ath else None
            if not r["deleted"] and evt and evt["start"] and key(r["point"]) == key(evt["start"]):
                mat.setdefault(r["bib"], r["tod"])
        return [self.row(r, self.start_of(r["bib"], mat)) for r in reads if deleted or not r["deleted"]]

    def handle(self, ip, chip, tod, date):
        bib = self.chips.get(chip)
        if bib is None:
            ev = dict(unknown=True, chip=chip, ip=ip, point=" / ".join(self.readers.get(ip, [ip])), tod=fmt(tod))
            self.push(ev); return
        ath = self.athletes.get(bib) or dict(name=f"Race No {bib}", club="", age="", cat="", race="Triathlon")
        evt = self.events.get(key(ath["race"]))
        with LOCK:
            allr = self.store.reads(bib, deleted=True)
            if any(r["ip"] == ip and abs(r["tod"] - tod) < self.a.debounce for r in allr):
                return          # same crossing already stored (also catches records re-sent after a reconnect)
            have = [r for r in allr if not r["deleted"]]
            keys = {key(r["point"]) for r in have}
            mat = bool(evt and evt["start"])
            if mat:
                st, held = next((r["tod"] for r in have if key(r["point"]) == key(evt["start"])), None), ""
            else:
                st = self.starts.get(bib)
                if st is None and self.a.use_planned_starts: st = self.fallback_start.get(bib)
                held = HELD_NOTES[0] if st is None else (HELD_NOTES[1] if tod < st else "")
            last = self.seen.get((ip, bib)); self.seen[(ip, bib)] = tod
            if last is not None and 0 <= tod - last < self.a.debounce:   # same crossing
                return
            point = next((l for l in self.labels_for(ip, evt) if key(l) not in keys), None)
            if point is None: return                              # athlete already has every point here
            if held:      # tag test, or the starter has not recorded this athlete: keep it (restorable) but don't count it
                self.store.add_read(bib, point, tod, chip, ip, "reader", held, deleted=1)
                self.push(dict(unknown=True, chip=chip, ip=ip, tod=fmt(tod),
                               point=f"No.{bib} {ath['name']} - read NOT counted: {held}"))
                return
            if mat and key(point) == key(evt["start"]): st = tod  # crossing the start mat starts the clock
            rid = self.store.add_read(bib, point, tod, chip, ip, "reader")
            ev = self.row(dict(id=rid, bib=bib, point=point, tod=tod, chip=chip, ip=ip, source="reader",
                               note="", deleted=0), st)
            ev.update(self.seg_info(evt, point, tod, st, have))
            self.recent.append(ev)
            self.push(ev)

    def seg_info(self, evt, point, tod, st, have):
        """Which segment does this crossing complete, and how long did it take? (for the voice)"""
        if not evt: return {}
        if evt["start"] and key(point) == key(evt["start"]): return dict(startmat=True)
        segs = evt["segs"]
        for i, (name, pt) in enumerate(segs):
            if key(pt) != key(point): continue
            info = dict(seg=name, final=i == len(segs) - 1, nextseg="" if i == len(segs) - 1 else segs[i + 1][0],
                        trans=bool(re.fullmatch(r"T\d+", name, re.I)))
            prev = 0.0 if i == 0 else next((r["tod"] - st for r in have if st is not None
                                            and key(r["point"]) == key(segs[i - 1][1])), None)
            if st is not None and prev is not None:
                info["segsec"] = (tod - st) - prev
                # a time over 15 minutes is a missed read, not a slow transition - don't joke about it
                info["slow"] = info["trans"] and self.a.slow_transition < info["segsec"] <= 900
            return info
        return {}

    def push(self, ev):
        for q in list(self.clients):
            q.put(ev)

    # ---- results per athlete (used by both HTML pages)
    def event_rows_for(self, rid):
        """The event types of a race, from the database. A race with none yet gets the built-in set (so it can be edited)."""
        rows = self.store.events_rows(rid)
        if not rows:
            rows = list(DEFAULT_EVENTS)
            self.store.events_replace(rid, rows)
        return rows

    def set_events(self, rows):
        self.events = load_events(rows)
        in_segs = {key(p) for e in self.events.values() for _, p in e["segs"]}
        self.start_only = {key(e["start"]) for e in self.events.values() if e["start"]} - in_segs
        self.page_cache.clear()

    def page_specs(self):
        a = self.a
        return [("event", a.html, "Event results"), ("age", a.age_html, "Age group results"),
                ("agegender", a.agegender_html, "Age group (gender) results")]

    def results_page(self, kind, ttl=3.0):
        """A results page ('event' or 'age') built now from the database for the current race. Kept for a few seconds so many
        viewers do not each rebuild it."""
        with self.page_lock:
            k = (kind, self.store.rid, self.is_test)
            c = self.page_cache.get(k)
            if c and ttl and time.time() - c[0] < ttl: return c[1]
            a = self.a
            other = [(os.path.basename(path), label) for k, path, label in self.page_specs() if k != kind]
            text = build_page(kind, self.entries(), self.events, a.html_every, other, self.title)
            self.page_cache[k] = (time.time(), text)
            return text

    def entries(self):
        pens = {}
        for p in self.store.penalties(): pens[p["bib"]] = pens.get(p["bib"], 0) + p["seconds"]
        ath = {}
        for r in self.rows():
            e = ath.setdefault(r["bib"], dict(bib=r["bib"], name=r["name"], club=r["club"], cat=r["cat"],
                                              age=r["age"], rk=key(r["race"]), pts={}))
            if r["sec"] is not None and key(r["point"]) not in e["pts"]:
                e["pts"][key(r["point"])] = r["sec"]
        out = []
        for e in ath.values():
            ev = self.events.get(e["rk"])
            if not ev or not ev["segs"]: continue
            segs = ev["segs"]
            ends = [e["pts"].get(key(pt)) for _, pt in segs]       # elapsed at the end of each segment
            reached = max([i for i, x in enumerate(ends) if x is not None], default=-1)
            split = [fmt(ends[i] - (0 if i == 0 else ends[i - 1]))
                     if ends[i] is not None and (i == 0 or ends[i - 1] is not None) else "" for i in range(len(segs))]
            pen = pens.get(e["bib"], 0)
            fin = ends[-1] is not None
            nxt = segs[reached + 1][0] if reached + 1 < len(segs) else ""
            status = "" if fin else (f"In {nxt}" if re.fullmatch(r"T\d+", nxt, re.I) else f"On {nxt.lower()}")
            out.append(dict(a=e, rk=e["rk"], finished=fin, fin_sec=(ends[-1] + pen) if fin else 0,
                            pen=pen, split=split, stage=reached + 1, t=max(e["pts"].values(), default=0),
                            status=status, pos=""))
        return out

    def relabel_in_order(self, bib):
        """After reads are restored: give the athlete's reader crossings their points again, in time order."""
        ath = self.athletes.get(bib)
        evt = self.events.get(key(ath["race"])) if ath else None
        live = self.store.reads(bib)
        keep = lambda r: r["source"] != "reader" or r["note"] == "point changed by operator"
        used = {key(r["point"]) for r in live if keep(r)}            # manual / operator-chosen points stay put
        for r in sorted((r for r in live if not keep(r)), key=lambda r: r["tod"]):
            labs = [l for l in self.labels_for(r["ip"], evt) if key(l) not in used]
            if not labs: continue
            if key(labs[0]) != key(r["point"]):
                self.store.q("UPDATE reads SET point=? WHERE id=?", (labs[0], r["id"]))
            used.add(key(labs[0]))

    # ---- modes: nothing is read until a button is pressed
    def use_race(self, test):
        """Switch the active race: the real one, or its disposable '[TEST]' twin - a fresh copy of the stored test data
        (athletes, readers, chips, start times and event types), or of the real race if no test data was ever imported."""
        if test:
            real = self.store.race(self.real_rid)
            src = self.store.race_exists(TEST_SOURCE, "") or self.real_rid
            rid = self.store.find_or_create(real["name"] + " [TEST]", real["date"], real["venue"], real["extra"])
            self.store.rid = rid
            for t in ("readers", "athletes", "chips", "wave_starts", "race_events"):
                self.store.q(f"DELETE FROM {t} WHERE race_id=?", (rid,))
            self.store.clear()
            self.store.copy_race_data(src, rid, readers=True, athletes=True, chips=True, starts=True, events=True)
            self.set_events(self.event_rows_for(rid))
        else:
            self.store.rid = self.real_rid
            self.set_events(self.event_rows_for(self.real_rid))
        self.is_test = test
        self.seen = {}; self.recent.clear()
        self.refresh_config(); self.refresh_starts()
        self.recent.extend(self.rows()[-60:])
        self.push(dict(reset=True))

    def test_file_spec(self):
        return dict(self.a.test_files) if self.a.test_files else dict(DEFAULT_TEST_FILES)

    def find_test_files(self):
        folders = [getattr(self.a, "folder", None) or os.getcwd(), os.path.dirname(os.path.abspath(__file__)), os.getcwd()]
        found, missing = [], []
        for ip, name in self.test_file_spec().items():
            cands = [name] if os.path.isabs(name) else [os.path.join(f, name) for f in folders]
            p = next((c for c in cands if os.path.isfile(c)), None)
            (found if p else missing).append((ip, p or name))
        if missing:
            raise ValueError("Test mode needs these tag data files, which were not found: " + ", ".join(n for _, n in missing)
                             + ". Put them in the same folder as the program, or use Offline mode to choose them.")
        return found

    def load_reads(self, sources):
        """sources [(ip, label, text)] -> all tag reads, sorted by time"""
        reads = []
        for ip, label, text in sources:
            n0 = len(reads)
            for ln in text.splitlines():
                t = parse_tag(ln)
                if t: reads.append((t[1], ip, t))
            if len(reads) == n0: raise ValueError(f"{label} contains no tag reads - is it the right file?")
        reads.sort(key=lambda r: r[0])
        return reads

    def control_state(self):
        return dict(mode=self.mode, message=self.message, test=self.is_test, status=self.status,
                    readers=sorted(self.readers), race=self.title, test_files=list(self.test_file_spec().items()))

    def push_control(self):
        self.push(dict(control=self.control_state()))

    def start_mode(self, kind, paths=None, uploads=None, speed=None):
        with self.mode_lock:
            if self.mode != "idle": raise ValueError("Stop the current mode first")
            self.stop_flag, self.seen = False, {}
            if kind == "online":
                if not self.readers: raise ValueError("No readers are listed - add them on the Readers screen first")
                if self.is_test: self.use_race(False)
                self.message, self.mode = "", "online"
                for ip in self.readers: self.status[ip] = "waiting"
            else:
                if kind == "test":
                    sources = [(ip, os.path.basename(p), open(p, encoding="latin1").read()) for ip, p in (paths or self.find_test_files())]
                else:
                    sources = uploads or []
                    if not sources: raise ValueError("Choose at least one tag data file")
                reads = self.load_reads(sources)               # checked before anything is changed
                self.use_race(kind == "test")
                self.message, self.mode = "", kind
                for ip, _, _ in sources: self.status[ip] = "replay"
                self.run_thread = threading.Thread(target=self.replay, args=(reads, speed, kind), daemon=True)
                self.run_thread.start()
        self.push_control()

    def replay(self, reads, speed, kind):
        n, prev = 0, None
        for tod, ip, t in reads:
            if self.stop_flag: break
            if speed and prev is not None and tod > prev:
                wait = min((tod - prev) / speed, 5)
                while wait > 0 and not self.stop_flag:
                    time.sleep(min(wait, 0.2)); wait -= 0.2
            prev = tod
            if self.stop_flag: break
            self.handle(ip, *t); n += 1
        with self.mode_lock:
            self.message = f"{'Test' if kind == 'test' else 'Offline'} mode {'stopped' if self.stop_flag else 'finished'}: {n} of {len(reads)} reads processed"
            self.mode, self.stop_flag = "idle", False
            for ip in list(self.status): self.status[ip] = "idle"
            self.refresh_config(); self.force_html = True
        self.push_control()

    def stop_mode(self):
        with self.mode_lock:
            if self.mode == "idle": return
            was, t = self.mode, self.run_thread
            self.stop_flag = True
            if was == "online":
                self.mode, self.message = "idle", "Online mode stopped"
                for ip in self.status: self.status[ip] = "idle"
        if was != "online" and t: t.join(10)
        self.push_control()

    def mode_api(self, d):
        act = d.get("action")
        sp = d.get("speed")
        speed = None if str(sp).lower() == "max" else (float(sp) if sp not in (None, "") else None)
        if act == "stop": self.stop_mode()
        elif act == "online": self.start_mode("online")
        elif act == "test": self.start_mode("test", speed=30.0 if sp in (None, "") else speed)
        elif act == "offline":
            ups = []
            for f in d.get("files") or []:
                ip = str(f.get("ip", "")).strip()
                if not re.fullmatch(r"[A-Za-z0-9._:\-]+", ip): raise ValueError(f"Say which reader {f.get('name', 'a file')} is for")
                ups.append((ip, str(f.get("name", ip)), str(f.get("text", ""))))
            self.start_mode("offline", uploads=ups, speed=speed)
        else: raise ValueError("Unknown action")
        return dict(ok=True, **self.control_state())

    # ---- start times from a CSV file (Race Number, start time)
    def parse_starts_csv(self, text):
        text = text.lstrip("\ufeff")
        if not text.strip(): raise ValueError("The file is empty")
        delim = max((",", ";", "\t"), key=text.splitlines()[0].count)
        rows = [(n, r) for n, r in enumerate(csv.reader(io.StringIO(text), delimiter=delim), 1) if any(c.strip() for c in r)]
        items = [(n, (r[0] if r else "").strip(), (r[1] if len(r) > 1 else "").strip()) for n, r in rows]
        if items and not re.fullmatch(r"\d+(\.0+)?", items[0][1]): items = items[1:]      # optional heading row
        return items

    def starts_edit(self, d):
        if d.get("action") != "import": raise ValueError("Unknown action")
        self.refresh_starts()
        mode = "new" if d.get("mode") == "new" else "replace"
        errs, good, line_of = [], {}, {}
        for line, num, tm in self.parse_starts_csv(str(d.get("text", ""))):
            e, bib = [], None
            try:
                n = float(num)
                if n != int(n) or n <= 0: raise ValueError
                bib = int(n)
            except ValueError:
                e.append("Race Number must be a whole number above 0")
            sec = parse_clock(tm)
            if sec is None: e.append("start time must look like hh:mm:ss (e.g. 08:29:51)")
            if bib and bib not in self.athletes: e.append("no athlete has this race number (add the athlete first)")
            if bib and bib in good: e.append(f"appears twice (also on line {line_of[bib]})")
            if e: errs.append(dict(line=line, race_no=num, error="; ".join(e))); continue
            good[bib], line_of[bib] = sec, line
        add, rep, same, kept = [], [], [], []
        for bib, sec in good.items():
            cur = self.starts.get(bib)
            if cur is None: add.append(bib)
            elif abs(cur - sec) < 0.005: same.append(bib)
            elif mode == "replace": rep.append(bib)
            else: kept.append(bib)
        out = dict(ok=True, rows=len(good), added=len(add), replaced=len(rep), unchanged=len(same), kept=len(kept),
                   error_count=len(errs), errors=errs[:40], mode=mode, applied=False)
        out["diff"] = [dict(race_no=b, name=(self.athletes.get(b) or {}).get("name", ""), existing=fmt(self.starts[b]), new=fmt(good[b]))
                       for b in rep + kept][:20]
        if not d.get("dry"):
            for bib in add + rep: self.store.add_start(bib, good[bib], "csv import", "import")
            self.refresh_starts(); self.force_html = True; out["applied"] = True
        return out

    # ---- chip reader (Chips screen)
    def chip_of(self, bib):
        return next((c for c, b in self.chips.items() if b == bib), "")

    def chip_assign(self, bib, chip, replace=False):
        """Give this chip to this race number. -> dict(status 'assigned' | 'same' | 'conflict', ...)"""
        rows = self.store.chips()
        holder = next((r for r in rows if r["chip"] == chip), None)
        mine = next((r for r in rows if r["race_no"] == bib), None)
        if holder and holder["race_no"] == bib: return dict(status="same")
        if (holder or mine) and not replace:
            return dict(status="conflict", owner=holder["race_no"] if holder else None, bib_chip=mine["chip"] if mine else None)
        out = dict(status="assigned", replaced=mine["chip"] if mine else None, moved_from=holder["race_no"] if holder else None)
        if holder: self.store.chip_delete(holder["id"])          # the chip leaves its previous owner
        self.store.chip_save(mine["id"] if mine else None, bib, chip)
        self.refresh_config()
        return out

    def chipreader_edit(self, d):
        cr, act = self.chipreader, d.get("action")
        if act == "connect": cr.connect(d.get("port") or d.get("port_number"), d.get("baud"))
        elif act == "disconnect": cr.disconnect()
        elif act == "find": cr.find()
        elif act == "mode":
            if d.get("mode") not in ("assign", "check"): raise ValueError("Unknown mode")
            with cr.lock: cr.mode, cr.armed = d["mode"], None
        elif act == "arm":
            try: bib = int(str(d.get("bib", "")).strip())
            except ValueError: raise ValueError("Enter the race number")
            if bib <= 0: raise ValueError("Enter the race number")
            with cr.lock: cr.armed, cr.mode = bib, "assign"
        elif act == "disarm":
            with cr.lock: cr.armed = None
        elif act == "confirm":
            bib = int(d["bib"]); chip = re.sub(r"\s+", "", str(d.get("chip", ""))).lower()
            if not re.fullmatch(r"[0-9a-f]{8,16}", chip): raise ValueError("Bad chip")
            cr.assign(bib, chip, replace=True)
        elif act == "clear":
            with cr.lock: cr.events.clear(); cr.raw.clear()
        else: raise ValueError("Unknown action")
        return cr.state()

    # ---- chips screen
    def chips_view(self):
        rows = self.store.chips()
        have = {r["race_no"] for r in rows}
        for r in rows:
            r["name"] = (self.athletes.get(r["race_no"]) or {}).get("name", "")
            r["has_athlete"] = r["race_no"] in self.athletes
        none = sorted(n for n in self.athletes if n not in have)
        return dict(ok=True, chips=rows, athletes=len(self.athletes), no_chip=none[:60], no_chip_count=len(none))

    def plan_chip_import(self, items, mode):
        """items [(line, number, chip)] -> (report, final {race no: chip}, changes {race no: chip})"""
        errs, good, line_of, chip_line = [], {}, {}, {}
        for line, num, chip in items:
            bib, c, e = clean_chip(num, chip)
            if bib and bib in good: e.append(f"race number {bib} appears twice (also on line {line_of[bib]})")
            if c in chip_line: e.append(f"this chip appears twice (also on line {chip_line[c]})")
            if e: errs.append(dict(line=line, race_no=num, error="; ".join(e))); continue
            good[bib], line_of[bib], chip_line[c] = c, line, line
        have = {r["race_no"]: r["chip"] for r in self.store.chips()}
        final = {} if mode == "replace" else {b: c for b, c in have.items() if b not in good}   # athletes not in the file
        held = {c: b for b, c in final.items()}
        changes = {}
        for bib, c in good.items():
            if c in held:                                   # chip already belongs to another athlete who is staying
                errs.append(dict(line=line_of[bib], race_no=str(bib),
                                 error=f"chip {c} is already assigned to race number {held[c]}, who is not in this file")); continue
            final[bib] = c; changes[bib] = c
        added = [b for b in changes if b not in have]
        updated = [b for b in changes if b in have and have[b] != changes[b]]
        removed = [b for b in have if b not in final] if mode == "replace" else []
        rep = dict(ok=True, rows=len(changes), added=len(added), updated=len(updated),
                   unchanged=len(changes) - len(added) - len(updated), removed=len(removed), error_count=len(errs),
                   errors=errs[:40], mode=mode, applied=False)
        return rep, final, changes

    def chips_edit(self, d):
        act = d.get("action")
        if act == "save":
            bib, c, e = clean_chip(d.get("race_no"), d.get("chip"))
            if e: raise ValueError("; ".join(e))
            cid = int(d["id"]) if d.get("id") else None
            for r in self.store.chips():
                if r["id"] == cid: continue
                if r["chip"] == c: raise ValueError(f"chip {c} is already assigned to race number {r['race_no']}")
                if r["race_no"] == bib: raise ValueError(f"race number {bib} already has chip {r['chip']} - edit or delete that row")
            self.store.chip_save(cid, bib, c)
        elif act == "delete":
            self.store.chip_delete(int(d["id"]))
        elif act in ("import_csv", "import_workbook"):
            mode = "replace" if d.get("mode") == "replace" else "merge"
            if act == "import_csv": items = parse_chip_csv(str(d.get("text", "")))
            else: items = [(n + 2, str(b), c) for n, (b, c) in enumerate(wb_chip_rows(self.need_workbook()))]
            rep, final, changes = self.plan_chip_import(items, mode)
            if mode == "replace" and rep["error_count"]:
                rep.update(ok=False, error="'Replace all' is not applied while any row has a problem - fix the rows listed below first")
                raise ImportReport(rep)
            if not d.get("dry"):
                if mode == "replace": self.store.chips_replace(sorted(final.items()))
                else:
                    for bib, c in changes.items(): self.store.chip_set(bib, c)
                self.refresh_config(); rep["applied"] = True
            return rep
        else:
            raise ValueError("Unknown action")
        self.refresh_config()
        return self.chips_view()

    def chips_csv(self):
        out = io.StringIO(); w = csv.writer(out); w.writerow(["Race No", "Chip"])
        for r in self.store.chips(): w.writerow([r["race_no"], r["chip"]])
        return "\ufeff" + out.getvalue()

    # ---- races screen: create a race, choose the current race
    def races_view(self):
        rs = [r for r in self.store.races() if not r["name"].endswith("[TEST]")]
        return dict(ok=True, races=rs, current=self.real_rid, can_switch=self.mode == "idle", test_active=self.is_test,
                    workbook=dict(available=self.workbook_available(), name=(self.wb_info or {}).get("name", ""), date=(self.wb_info or {}).get("date", "")))

    def select_race(self, rid):
        with self.mode_lock:
            if self.mode != "idle": raise ValueError("Stop reading first - the race cannot be changed while Test, Online or Offline mode is running")
            r = self.store.race(rid)
            if not r or r["name"].endswith("[TEST]"): raise ValueError("No such race")
            self.real_rid = rid
            self.real_title = self.race_title(rid)
            self.store.set_setting("current_race_id", rid)
            self.use_race(False)                         # loads that race's athletes, readers, chips and starts
            self.force_html = True
        self.push_control()

    def races_edit(self, d):
        act, note = d.get("action"), ""
        if act == "select":
            self.select_race(int(d["id"]))
        elif act in ("create", "from_workbook"):
            if act == "from_workbook":
                wb = self.need_workbook(); i = read_race_details(wb, self.a.xlsx); name, date, venue = i["name"], i["date"], i["venue"]
            else:
                name, venue = str(d.get("name", "")).strip(), str(d.get("venue", "")).strip()
                date = str(d.get("date", "")).strip()
                for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
                    try: date = dt.datetime.strptime(date, f).strftime("%Y-%m-%d"); break
                    except ValueError: pass
                else:
                    if date: raise ValueError("Enter the date as yyyy-mm-dd or dd/mm/yyyy")
            if not name: raise ValueError("Enter a race name")
            if len(name) > 140 or name.endswith("[TEST]"): raise ValueError("Choose a different race name")
            if self.store.race_exists(name, date):
                raise ValueError(f"A race called '{name}' on {pretty_date(date) or 'no date'} already exists - choose it in the list instead")
            rid = self.store.race_add(name, date, venue)
            src = int(d["copy_from"]) if str(d.get("copy_from") or "").isdigit() else None
            if src and self.store.race(src):
                self.store.copy_race_data(src, rid, bool(d.get("copy_readers")), bool(d.get("copy_athletes")), bool(d.get("copy_chips")))
            if act == "from_workbook": self.store.events_replace(rid, wb_event_rows(wb))
            else:                                    # a new race starts with the event types of the race it was copied from, or the current race
                self.store.copy_race_data(src if (src and self.store.race(src)) else self.real_rid, rid, False, False, False, events=True)
            if d.get("make_current", True):
                if self.mode == "idle":
                    self.select_race(rid)
                    if act == "from_workbook":           # new race made from the workbook: bring in its tabs too
                        self.sync_config(wb)
                else:
                    note = "Race created, but not made current because a reading mode is running - stop it, then choose the race in the list."
        elif act == "import":
            note = self.race_import(d, bool(d.get("make_current", True)))
        else:
            raise ValueError("Unknown action")
        return dict(self.races_view(), note=note)

    def race_export_json(self, rid):
        r = self.store.race(rid)
        if not r or r["name"].endswith("[TEST]"): raise ValueError("No such race")
        self.event_rows_for(rid)                      # a race that never had event types gets the built-in set first
        return json.dumps(self.store.export_race(rid), separators=(",", ":"), default=str)

    def race_import(self, d, make_current):
        data = d.get("data")
        replace = d.get("on_exists") == "replace"
        meta = data.get("race") if isinstance(data, dict) and isinstance(data.get("race"), dict) else {}
        ex = self.store.race_exists(str(meta.get("name") or "").strip(), str(meta.get("date") or "").strip())
        if replace and ex and ex == self.real_rid and self.mode != "idle":
            raise ValueError("Stop reading first - the current race cannot be replaced while Test, Online or Offline mode is running")
        rid, name, counts, replaced = self.store.import_race(data, "replace" if replace else "copy")
        if not self.store.events_rows(rid) and isinstance(data, dict) and data.get("events"):      # files from before events became a table
            try: self.store.events_replace(rid, clean_event_rows(data["events"]))
            except ValueError: pass
        note = (f"{'Replaced' if replaced else 'Imported'} '{name}': {counts['athletes']} athletes, {counts['chips']} chips, {counts['readers']} readers, "
                f"{counts['reads']} crossings, {counts['wave_starts']} wave starts, {counts['penalties']} penalties.")
        if make_current or rid == self.real_rid:
            if self.mode == "idle": self.select_race(rid)
            else: note += " Not made current because a reading mode is running - stop it, then choose the race in the list."
        codes = {str(r[0] or "").strip() for r in self.store.q("SELECT DISTINCT race FROM athletes WHERE race_id=?", (rid,))[0]}
        evs = load_events(self.event_rows_for(rid))
        missing = sorted(c for c in codes if c and race_name(evs, c, "") is None)
        if missing: note += f" Warning: the race's event types have no event called {', '.join(missing)} - add it on the Events screen."
        return note

    # ---- screens: events (the race types of the current race)
    def apply_events(self):
        self.set_events(self.store.events_rows(self.store.rid))
        self.refresh_config()
        self.force_html = True

    def events_view(self):
        rows = self.store.events_list()
        first = {}
        for r in rows: first.setdefault(key(r["race"]), len(first))
        rows.sort(key=lambda r: (first[key(r["race"])], r["step"], r["id"]))
        have = {key(l) for ls in self.readers.values() for l in ls}
        warns = []
        for e in self.events.values():
            if not e["segs"]: warns.append(f"'{e['name']}' has no segments - add rows with an Order of 1 or more.")
            elif key(e["segs"][-1][1]) != "finish": warns.append(f"'{e['name']}' does not end at Finish (its last segment ends at '{e['segs'][-1][1]}').")
            miss = list(dict.fromkeys(p for p in ([e["start"]] if e["start"] else []) + [p for _, p in e["segs"]] if key(p) not in have))
            if miss: warns.append(f"'{e['name']}' uses {', '.join(miss)}, which no reader covers (see the Readers screen).")
        for code, bibs in self.bad_race.items():
            warns.append(f"Race numbers {', '.join(str(b) for b in bibs[:8])}{'...' if len(bibs) > 8 else ''} are in the event '{code}', which is not defined here - they are treated as Triathlon.")
        pts = list(dict.fromkeys(self.event_points() + [l for ls in self.readers.values() for l in ls]))
        others = [dict(id=r["id"], name=r["name"], date=r["date"]) for r in self.store.races()
                  if not r["name"].endswith("[TEST]") and r["id"] != self.store.rid]
        return dict(ok=True, rows=rows, warnings=warns, points=pts, races=others, race=self.title, workbook=self.workbook_available())

    def events_edit(self, d):
        act = d.get("action")
        if act in ("add", "update"):
            code, seg, point = str(d.get("race", "")).strip(), str(d.get("segment", "")).strip(), str(d.get("point", "")).strip()
            try: step = int(str(d.get("step", "")).strip())
            except ValueError: raise ValueError("Order must be a whole number: 0 for a start mat, then 1, 2, 3... for the segments in sequence")
            if not code or len(code) > 40: raise ValueError("Enter the race type name (up to 40 characters), e.g. Triathlon")
            if not 0 <= step <= 50: raise ValueError("Order must be between 0 and 50")
            if not point or "/" in point: raise ValueError("Enter one timing point name (without '/')")
            if step > 0 and not seg: raise ValueError("Enter the segment name, e.g. Swim")
            seg = seg or "Start"
            eid = int(d["id"]) if act == "update" else None
            for r in self.store.events_list():
                if r["id"] != eid and key(r["race"]) == key(code) and r["step"] == step:
                    raise ValueError(f"'{r['race']}' already has a row with Order {step} - edit that row, or use a different order")
            self.store.event_save(eid, code, step, seg, point)
        elif act == "delete":
            if len(self.store.events_list()) <= 1: raise ValueError("There must be at least one event row - add the new ones first, or use 'Reset'")
            self.store.event_delete(int(d["id"]))
        elif act == "defaults":
            self.store.events_replace(self.store.rid, DEFAULT_EVENTS)
        elif act == "copy":
            src = int(d["from"])
            if not self.store.race(src) or src == self.store.rid: raise ValueError("Choose another race to copy from")
            rows = self.store.events_rows(src)
            if not rows: raise ValueError("That race has no event types")
            self.store.events_replace(self.store.rid, rows)
        elif act == "import_workbook":
            self.store.events_replace(self.store.rid, wb_event_rows(self.need_workbook()))
        else: raise ValueError("Unknown action")
        self.apply_events()
        return self.events_view()

    # ---- screens: menu info, readers, athletes
    def info(self):
        return dict(race=self.title, db=self.store.where, test=self.is_test, mode=self.mode, status=self.status,
                    counts=dict(athletes=len(self.athletes), readers=sum(len(v) for v in self.readers.values()),
                                reads=len(self.store.reads()), starts=len(self.starts),
                                penalties=len(self.store.penalties())))

    def event_points(self):
        return list(dict.fromkeys(p for e in self.events.values()
                                  for p in ([e["start"]] if e["start"] else []) + [p for _, p in e["segs"]]))

    def readers_view(self):
        have = {key(l) for ls in self.readers.values() for l in ls}
        return dict(ok=True, readers=self.store.readers(), status=self.status, suggest=self.event_points(),
                    missing=[p for p in self.event_points() if key(p) not in have])

    def readers_edit(self, d):
        act = d.get("action")
        if act in ("add", "update"):
            ip, point = str(d.get("ip", "")).strip(), str(d.get("point", "")).strip()
            if not re.fullmatch(r"[A-Za-z0-9._:\-]+", ip): raise ValueError("Enter the reader's IP address (e.g. 10.19.1.58)")
            if not point or "/" in point: raise ValueError("Enter one timing point name (without '/')")
            port = str(d.get("port") or "").strip()
            port = int(port) if port.isdigit() else (None if not port else -1)
            if port == -1 or (port is not None and not 1 <= port <= 65535): raise ValueError("Port must be a number from 1 to 65535")
            if any(r["ip"] == ip and key(r["point"]) == key(point) and r["id"] != d.get("id") for r in self.store.readers()):
                raise ValueError(f"{ip} already has the point '{point}'")
            if act == "add": self.store.reader_add(ip, point, port)
            else: self.store.reader_update(int(d["id"]), ip, point, port)
        elif act == "delete": self.store.reader_delete(int(d["id"]))
        elif act == "move": self.store.reader_move(int(d["id"]), -1 if d.get("dir") == "up" else 1)
        elif act == "import_workbook":
            rows = wb_reader_rows(self.need_workbook())
            if not rows: raise ValueError("The workbook's Reader tab has no rows")
            self.store.readers_replace(rows)
        else: raise ValueError("Unknown action")
        self.refresh_config()
        return self.readers_view()

    def athletes_view(self):
        return dict(ok=True, athletes=self.store.athletes(), events=[e["name"] for e in self.events.values()],
                    bad_race={k: v[:10] for k, v in self.bad_race.items()})

    def plan_import(self, items, mode):
        """items [(line, raw dict)] -> (report, valid athletes, race nos to remove)"""
        errs, good, line_of = [], {}, {}
        for line, raw in items:
            c, e = clean_athlete(raw, self.events)
            if not e and c["race_no"] in good:
                e = [f"Race No {c['race_no']} appears twice (also on line {line_of[c['race_no']]})"]
            if e:
                errs.append(dict(line=line, race_no=str(raw.get("race_no", "")), error="; ".join(e))); continue
            good[c["race_no"]], line_of[c["race_no"]] = c, line
        have = {a["race_no"]: a for a in self.store.athletes()}
        added = [n for n in good if n not in have]
        updated = [n for n in good if n in have and any(str(have[n][f]) != str(good[n][f]) for f in ATH_FIELDS)]
        removed = [n for n in have if n not in good] if mode == "replace" else []
        rep = dict(ok=True, rows=len(good), added=len(added), updated=len(updated),
                   unchanged=len(good) - len(added) - len(updated), removed=len(removed), error_count=len(errs),
                   errors=errs[:40], mode=mode, applied=False)
        return rep, list(good.values()), removed

    def athletes_edit(self, d):
        act = d.get("action")
        if act == "save":
            c, e = clean_athlete(d.get("athlete") or {}, self.events)
            if e: raise ValueError("; ".join(e))
            self.store.athlete_save(c)
        elif act == "delete":
            self.store.athlete_delete(int(d["race_no"]))
        elif act in ("import_csv", "import_workbook"):
            mode = "replace" if d.get("mode") == "replace" else "merge"
            items = (parse_athlete_csv(str(d.get("text", ""))) if act == "import_csv"
                     else wb_athlete_rows(self.need_workbook()))
            rep, good, removed = self.plan_import(items, mode)
            if mode == "replace" and rep["error_count"]:
                rep.update(ok=False, error="'Replace all' is not applied while any row has a problem - fix the rows listed below first")
                raise ImportReport(rep)
            if not d.get("dry"):
                for c in good: self.store.athlete_save(c)
                for n in removed: self.store.athlete_delete(n)
                self.refresh_config(); rep["applied"] = True
            return rep
        else:
            raise ValueError("Unknown action")
        self.refresh_config()
        return self.athletes_view()

    def athletes_csv(self, template=False):
        out = io.StringIO(); w = csv.writer(out); w.writerow(ATH_HEADERS)
        order = ("race_no", "planned_start", "forename", "surname", "category", "club", "age_group", "btf_pass", "dob", "race")
        rows = ([dict(race_no=1, planned_start="07:00:00", forename="Jane", surname="Smith", category="Female",
                      club="Example Tri Club", age_group="Senior (17-39)", btf_pass="12345", dob="1990-05-17",
                      race="Triathlon")] if template else self.store.athletes())
        for r in rows: w.writerow([r[f] for f in order])
        return "\ufeff" + out.getvalue()

    # ---- editing (called from the /edit page)
    def athlete_view(self, bib):
        ath = self.athletes.get(bib)
        if not ath: raise ValueError(f"No athlete with race no {bib}")
        evt = self.events.get(key(ath["race"])) or {"segs": [], "start": None}
        pts = ([evt["start"]] if evt["start"] else []) + [p for _, p in evt["segs"]]
        allpts = list(dict.fromkeys(pts + [l for ls in self.readers.values() for l in ls]))
        hist = self.store.start_history(bib)
        live = [x for x in hist if not x["deleted"]]
        ignored = {x["id"] for x in live[:-1]}                           # more than one live start: only the latest counts
        return dict(ok=True, bib=bib, name=ath["name"], club=ath["club"], cat=ath["cat"], race=ath["race"],
                    start_warning=dup_start_msg(bib, [x["tod"] for x in live]) if len(live) > 1 else "",
                    points=pts, allpoints=allpts, reads=self.rows(deleted=True, bib=bib),
                    start=fmt(self.starts[bib]) if bib in self.starts else "", mat_start=bool(evt["start"]),
                    starts=[dict(x, txt=fmt(x["tod"]), ignored=x["id"] in ignored) for x in hist],
                    penalties=[dict(p, txt=fmt(p["seconds"])) for p in self.store.penalties(bib, deleted=True)])

    def edit(self, d):
        act, bib = d.get("action"), d.get("bib")
        if bib is None or int(bib) not in self.athletes: raise ValueError("Unknown race number")
        bib = int(bib)
        mine = lambda rid: any(r["id"] == int(rid) for r in self.store.reads(bib, deleted=True))
        if act in ("delete_read", "restore_read", "relabel"):
            if not mine(d.get("id")): raise ValueError("That time does not belong to this athlete")
            if act == "relabel":
                if not str(d.get("point", "")).strip(): raise ValueError("Choose a timing point")
                self.store.relabel(int(d["id"]), str(d["point"]).strip())
            else:
                self.store.set_deleted("reads", int(d["id"]), 1 if act == "delete_read" else 0)
                if act == "restore_read": self.relabel_in_order(bib)
        elif act == "add_read":
            t = str(d.get("time", "")).strip()
            sec = parse_hms(t) if t.count(":") >= 2 else None
            if sec is None or sec >= 86400: raise ValueError("Enter the time of day as hh:mm:ss or hh:mm:ss.cc")
            if not str(d.get("point", "")).strip(): raise ValueError("Choose a timing point")
            self.store.add_read(bib, str(d["point"]).strip(), sec, "", "", "manual", "added by operator")
        elif act == "add_penalty":
            sec = parse_hms(d.get("amount", ""))
            if not sec or sec <= 0: raise ValueError("Penalty must be a positive time: seconds (30) or m:ss (1:00)")
            self.store.add_penalty(bib, sec, str(d.get("reason", ""))[:190])
        elif act in ("delete_start", "restore_start"):
            sid = int(d.get("id"))
            if not any(x["id"] == sid for x in self.store.start_history(bib)):
                raise ValueError("That start time does not belong to this athlete")
            if act == "delete_start": self.store.set_deleted("wave_starts", sid, 1)
            else: self.store.restore_start(sid, bib)
            self.refresh_starts()
        elif act in ("set_start", "add_start"):
            t = str(d.get("time", "")).strip()
            sec = parse_hms(t) if t.count(":") >= 2 else None
            if sec is None or sec >= 86400: raise ValueError("Enter the start as time of day: hh:mm:ss or hh:mm:ss.cc")
            self.store.add_start(bib, sec, "editor", "timing app"); self.refresh_starts()
        elif act in ("delete_penalty", "restore_penalty"):
            if not any(p["id"] == int(d.get("id")) for p in self.store.penalties(bib, deleted=True)):
                raise ValueError("That penalty does not belong to this athlete")
            self.store.set_deleted("penalties", int(d["id"]), 1 if act == "delete_penalty" else 0)
        else:
            raise ValueError("Unknown action")
        self.force_html = True
        return self.athlete_view(bib)


# ---------------------------------------------------------------- results pages
CSS = """body{font-family:system-ui,Segoe UI,Arial,sans-serif;margin:0;padding:18px;background:#fff;color:#111}
h1{margin:0 0 4px;font-size:26px}h2{margin:22px 0 6px;font-size:21px}.m{color:#555;font-weight:400;font-size:.8em}
nav a{margin-right:16px;font-weight:600;color:#0b5cad}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th{background:#12263f;color:#fff;text-align:left;padding:8px 10px;position:sticky;top:0}
td{padding:7px 10px;border-bottom:1px solid #ddd}tr:nth-child(even){background:#f4f7fb}
.b{font-weight:700}.f{font-weight:700;color:#0a5}.s{color:#a60;font-style:italic}.p{color:#b00;font-weight:600}
@media(prefers-color-scheme:dark){body{background:#0b1220;color:#f1f5fb}.m{color:#9ab}nav a{color:#7db7ff}
td{border-color:#26364f}tr:nth-child(even){background:#111c30}.f{color:#4fd48f}.s{color:#f0b35a}.p{color:#ff7a7a}}"""

esc = lambda x: str(x).replace("&", "&amp;").replace("<", "&lt;")


def section(title, ents, segs, mode):
    """mode 'cat': place within Category (event page). mode 'all': place within the group (age group page)."""
    ents.sort(key=lambda e: (0, e["fin_sec"]) if e["finished"] else (1, -e["stage"], e["t"]))
    cnt = {}
    for e in ents:
        if e["finished"]:
            k = e["a"]["cat"] if mode == "cat" else ""
            cnt[k] = cnt.get(k, 0) + 1
            e["pos"] = cnt[k]
    body = []
    for e in ents:
        a = e["a"]
        fin = (f'<td class="f">{fmt(e["fin_sec"])}</td>' if e["finished"] else f'<td class="s">{esc(e["status"])}</td>')
        pen = f'<td class="p">+{fmt(e["pen"])}</td>' if e["pen"] else "<td></td>"
        pos = f'<td class="b">{e["pos"]}</td>'
        first = pos if mode == "all" else ""
        mid = pos if mode == "cat" else ""
        body.append(f'<tr>{first}<td class="b">{a["bib"]}</td><td>{esc(a["name"])}</td><td>{esc(a["club"])}</td>'
                    f'<td>{esc(a["cat"])}</td>{mid}{fin}{pen}' + "".join(f"<td>{x}</td>" for x in e["split"]) + "</tr>")
    f = sum(e["finished"] for e in ents)
    heads = "".join(f"<th>{esc(n)}</th>" for n, _ in segs)
    ph = "<th>Pos</th>" if mode == "all" else ""
    ch = "<th>Cat Pos</th>" if mode == "cat" else ""
    return (f'<h2>{esc(title)} <span class="m">- {f} finished, {len(ents) - f} still racing</span></h2>'
            f'<div style="overflow-x:auto"><table><tr>{ph}<th>Race No</th><th>Name</th><th>Club</th><th>Category</th>'
            f'{ch}<th>Finish Time</th><th>Penalty</th>{heads}</tr>{"".join(body)}</table></div>'), f, len(ents)


def gender_of(a):
    """Category as shown in the Age Group (Gender) report: Female, Open, or whatever else was entered."""
    c = str(a.get("cat") or "").strip()
    return "Female" if c.lower() == "female" else "Open" if c.lower() == "open" else c or "No category"


PAGE_TITLES = {"event": "Results by event", "age": "Results by age group", "agegender": "Results by age group (gender)"}
HELP_KEYS = {"event": "RESULTS_EVENT", "age": "RESULTS_AGE", "agegender": "RESULTS_AGEGENDER"}


def build_page(kind, ents, events, every, other, race_title=""):
    """kind: 'event', 'age' or 'agegender'.  other: [(file name, link text)] for the other results pages."""
    secs, nfin, nall = [], 0, 0
    for k, ev in events.items():
        mine = [e for e in ents if e["rk"] == k]
        if not mine: continue
        if kind == "event":
            groups = [(ev["name"], mine, "cat")]
        else:
            by = {}
            for e in mine: by.setdefault(agegroup(e["a"], events), []).append(e)
            def order(s):
                m = re.search(r"\d+", s)
                return (s == "No age group", int(m[0]) if m else 999, s)
            if kind == "age":
                groups = [(f'{ev["name"]} - {ag}', by[ag], "all") for ag in sorted(by, key=order)]
            else:                                                         # age group, then Female / Open within it
                groups = []
                for ag in sorted(by, key=order):
                    sx = {}
                    for e in by[ag]: sx.setdefault(gender_of(e["a"]), []).append(e)
                    for g in sorted(sx, key=lambda c: ({"Female": 0, "Open": 1}.get(c, 2), c)):
                        groups.append((f'{ev["name"]} - {ag} - {g}', sx[g], "all"))
        for title, g, mode in groups:
            html, f, n = section(title, g, ev["segs"], mode)
            secs.append(html); nfin += f; nall += n
    title = PAGE_TITLES[kind]
    if race_title: title = f"{esc(race_title)} - {title}"
    nav = "<nav>" + "".join(f'<a href="{h}">{esc(t)}</a>' for h, t in other) + "</nav>"
    help_block = ('<details id="hlp" class="hp"><summary><b>Help</b></summary>' + HELP[HELP_KEYS[kind]]
                  + "</details>" + RESULTS_HELP_JS)
    return f"""<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="refresh" content="{every}">
<title>{title}</title><meta name="viewport" content="width=device-width,initial-scale=1"><style>{CSS}</style></head><body>
<h1>{title}</h1>{nav}
<div class="m">{nfin} finished, {nall - nfin} still racing &middot; updated {dt.datetime.now():%H:%M:%S} (refreshes every {every}s)
&middot; Finish Time includes any penalty</div>
{help_block}
{"".join(secs) or "<p>No results yet</p>"}</body></html>"""


def write_pages(race):
    a = race.a
    try:
        for kind, path, _ in race.page_specs():
            text = race.results_page(kind, ttl=0)
            os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
            open(path + ".tmp", "w", encoding="utf-8").write(text)
            os.replace(path + ".tmp", path)
    except Exception as e:                      # file locked etc. - try again next minute
        print("! Results pages not updated:", repr(e))


# ---------------------------------------------------------------- readers
def reader_thread(race, ip, host, port):
    buf = ""
    while True:
        if ip not in race.readers or race.mode != "online":   # removed on the Readers screen, or mode stopped
            return
        try:
            with socket.create_connection((host, port), timeout=5) as s:
                s.settimeout(5)
                race.status[ip] = "connected"; race.push(dict(status=race.status))
                print(f"Connected to {ip} ({host}:{port})")
                while True:
                    try: data = s.recv(4096)
                    except socket.timeout:
                        if ip not in race.readers or race.mode != "online": return
                        continue
                    if not data:
                        race.status[ip] = "offline"; race.push(dict(status=race.status))
                        print(f"Reader {ip} closed the connection; reconnecting in 3s")
                        time.sleep(3); break
                    buf += data.decode("latin1")
                    *lines, buf = re.split(r"[\r\n]+", buf)
                    for ln in lines:
                        t = parse_tag(ln)
                        if t: race.handle(ip, *t)
                    if ip not in race.readers or race.mode != "online": return
        except (OSError, socket.timeout) as e:
            race.status[ip] = "offline"; race.push(dict(status=race.status))
            print(f"Reader {ip}: {e}; retrying in 3s")
            time.sleep(3)
            buf = ""


def replay_thread(race, specs, speed):
    """specs = [(reader_ip, file)]. All files are merged by tag time so the readers stay in step."""
    reads = []
    for ip, path in specs:
        race.status[ip] = "replay"
        for ln in open(path, encoding="latin1"):
            t = parse_tag(ln)
            if t: reads.append((t[1], ip, t))
    reads.sort(key=lambda r: r[0])
    race.push(dict(status=race.status))
    print(f"Replaying {len(reads)} reads from {len(specs)} file(s)")
    prev = None
    for tod, ip, t in reads:
        if prev is not None and tod > prev:
            time.sleep(min((tod - prev) / speed, 5))
        prev = tod
        race.handle(ip, *t)
    print("Replay finished")


def mock_reader(path, port, speed):
    """Pretend to be an Ipico Lite: stream the file to anyone who connects."""
    lines = [l for l in open(path, encoding="latin1")]

    class H(socketserver.BaseRequestHandler):
        def handle(self):
            prev = None
            for ln in lines:
                t = parse_tag(ln)
                if t:
                    if prev is not None and t[1] > prev: time.sleep(min((t[1] - prev) / speed, 5))
                    prev = t[1]
                self.request.sendall(ln.strip().encode() + b"\r\n")
    socketserver.ThreadingTCPServer.allow_reuse_address = True
    socketserver.ThreadingTCPServer(("0.0.0.0", port), H).serve_forever()


# ---------------------------------------------------------------- web
def make_handler(race):
    pages = {"/": MENU_PAGE, "/menu": MENU_PAGE, "/announcer": PAGE, "/edit": EDIT_PAGE,
             "/readers": READERS_PAGE, "/athletes": ATHLETES_PAGE, "/chips": CHIPS_PAGE, "/races": RACES_PAGE,
             "/eventtypes": EVENTS_PAGE}
    files = {"/results/" + os.path.basename(path): path for _, path, _ in race.page_specs()}
    kinds = {"/results/" + os.path.basename(path): k for k, path, _ in race.page_specs()}

    class H(BaseHTTPRequestHandler):
        def log_message(self, *a): pass

        def allowed(self):          # changing things: this PC only, or anywhere with the right --admin-pin
            if self.client_address[0] in ("127.0.0.1", "::1", "::ffff:127.0.0.1"): return True
            return bool(race.a.admin_pin) and self.headers.get("X-Pin") == race.a.admin_pin

        def send(self, body, ctype="application/json", code=200, headers=None):
            body = body if isinstance(body, bytes) else body.encode()
            self.send_response(code); self.send_header("Content-Type", ctype)
            for k, v in (headers or {}).items(): self.send_header(k, v)
            self.send_header("Content-Length", str(len(body))); self.end_headers()
            self.wfile.write(body)

        def jerr(self, msg, code=400, **extra):
            self.send(json.dumps(dict(ok=False, error=msg, **extra)), code=code)

        def do_GET(self):
            u = urllib.parse.urlparse(self.path); p = u.path
            if p == "/events":
                q = queue.Queue(); race.clients.append(q)
                self.send_response(200)
                self.send_header("Content-Type", "text/event-stream")
                self.send_header("Cache-Control", "no-cache"); self.end_headers()
                try:
                    self.wfile.write(f"data: {json.dumps(dict(status=race.status))}\n\n".encode())
                    while True:
                        try: ev = q.get(timeout=15); msg = f"data: {json.dumps(ev)}\n\n"
                        except queue.Empty: msg = ": ping\n\n"
                        self.wfile.write(msg.encode()); self.wfile.flush()
                except OSError: pass
                finally: race.clients.remove(q)
            elif p == "/state":
                self.send(json.dumps(dict(results=list(race.recent)[-300:], status=race.status, race=race.title,
                                          control=race.control_state(), can_control=self.allowed())))
            elif p == "/api/info":
                self.send(json.dumps(race.info()))
            elif p in pages:
                page = pages[p]
                if not race.workbook_available():             # buttons that import from the old workbook only show when one was given
                    page = page.replace("</head>", "<style>.wbonly{display:none!important}</style></head>", 1)
                self.send(page, "text/html; charset=utf-8")
            elif p in files:
                try: text = race.results_page(kinds[p])                      # built now, from the database
                except Exception as e:
                    print("! Results page could not be built, sending the last saved file:", repr(e))
                    try: text = open(files[p], encoding="utf-8").read()
                    except OSError: text = "<nav></nav><p>This results page could not be produced - try again in a minute. <a href='/'>Menu</a></p>"
                text = text.replace("<nav>", '<nav><a href="/">Menu</a>', 1)
                self.send(text, "text/html; charset=utf-8", headers={"Cache-Control": "no-store"})
            elif p.startswith("/api/"):
                if not self.allowed(): return self.jerr("This is only allowed from the timing PC", 403)
                try:
                    if p == "/api/athlete":
                        self.send(json.dumps(race.athlete_view(int(urllib.parse.parse_qs(u.query).get("bib", [""])[0]))))
                    elif p == "/api/readers": self.send(json.dumps(race.readers_view()))
                    elif p == "/api/eventtypes": self.send(json.dumps(race.events_view()))
                    elif p == "/api/athletes": self.send(json.dumps(race.athletes_view()))
                    elif p == "/api/chips": self.send(json.dumps(race.chips_view()))
                    elif p == "/api/chipreader": self.send(json.dumps(race.chipreader.state()))
                    elif p == "/api/races": self.send(json.dumps(race.races_view()))
                    elif p == "/api/race_export":
                        self.send(race.race_export_json(int(urllib.parse.parse_qs(u.query).get("id", [""])[0])), "application/json; charset=utf-8")
                    elif p == "/api/chips.csv": self.send(race.chips_csv(), "text/csv; charset=utf-8")
                    elif p in ("/api/athletes.csv", "/api/athletes_template.csv"):
                        self.send(race.athletes_csv(template="template" in p), "text/csv; charset=utf-8")
                    else: self.jerr("Not found", 404)
                except ValueError as e: self.jerr(str(e))
            else:
                self.send("<p>Page not found. <a href='/'>Menu</a></p>", "text/html; charset=utf-8", 404)

        def do_POST(self):
            routes = {"/api/edit": race.edit, "/api/readers": race.readers_edit, "/api/athletes": race.athletes_edit,
                      "/api/starts": race.starts_edit, "/api/mode": race.mode_api,
                      "/api/chips": race.chips_edit, "/api/races": race.races_edit, "/api/eventtypes": race.events_edit,
                      "/api/chipreader": race.chipreader_edit}
            if self.path not in routes: return self.jerr("Not found", 404)
            if not self.allowed(): return self.jerr("This is only allowed from the timing PC", 403)
            try:
                d = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
                self.send(json.dumps(routes[self.path](d)))
            except ImportReport as e:
                self.send(json.dumps(e.report))
            except (ValueError, TypeError, KeyError) as e:
                self.jerr(str(e) or "Bad request")
    return H


PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Announcer</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>
:root{--bg:#0b1220;--card:#152238;--fg:#f4f7fb;--mut:#8da2c0;--acc:#ffd23f}
@media(prefers-color-scheme:light){:root{--bg:#0b1220}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:system-ui,Segoe UI,Arial,sans-serif}
#bar{display:flex;gap:14px;padding:8px 18px;font-size:14px;color:var(--mut);align-items:center;border-bottom:1px solid #22324d}
.dot{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:6px;background:#c0392b}
.dot.connected,.dot.replay{background:#2ecc71}.dot.waiting{background:#e0a800}.dot.idle{background:#667}
#ctl{display:flex;gap:10px;align-items:center;padding:8px 18px;border-bottom:1px solid #22324d;flex-wrap:wrap}
#ctl button,#ctl select{font-size:15px;padding:6px 14px;border-radius:8px;border:1px solid #3a4c6b;background:#1b2a44;color:#f4f7fb;cursor:pointer}
#ctl button.go{background:#1e7a46;border-color:#2ecc71;font-weight:700}#ctl button.stop{background:#8a2b2b;border-color:#d9534f;font-weight:700}
#mode{font-weight:700;padding:4px 12px;border-radius:14px;background:#33415c}#mode.test{background:#a87b00;color:#fff}#mode.online{background:#1e7a46;color:#fff}#mode.offline{background:#2a5f9e;color:#fff}
#note{color:var(--mut);font-size:15px}#testbanner{display:none;background:#a33;color:#fff;font-weight:700;text-align:center;padding:6px}
#dlg{display:none;position:fixed;inset:0;background:#000a;z-index:20;align-items:center;justify-content:center}
#dlg .dbox{background:#152238;border:1px solid #3a4c6b;border-radius:12px;padding:20px 24px;width:min(760px,94vw);max-height:90vh;overflow:auto}
#dlg input,#dlg select{font-size:15px;padding:5px 8px;background:#10192b;color:#f4f7fb;border:1px solid #3a4c6b;border-radius:6px}
#dlg .r{display:flex;gap:10px;align-items:center;margin:6px 0;flex-wrap:wrap}#dlg .r b{flex:1;min-width:200px;overflow-wrap:anywhere}#derr{color:#ff8a8a;margin-top:8px}
#bar button,#bar select{max-width:230px}
#latest{margin:14px 18px;padding:16px 28px;background:var(--card);border-left:12px solid var(--acc);border-radius:10px}
#latest .l1{display:flex;align-items:baseline;gap:.4em;flex-wrap:wrap}
#latest .bib{font-size:clamp(40px,6vw,92px);font-weight:800;color:var(--acc);line-height:1.05}
#latest .name{font-size:clamp(32px,4.8vw,76px);font-weight:700;line-height:1.05}
#latest .l2{display:flex;align-items:center;gap:.6em;flex-wrap:wrap;margin-top:8px;font-size:clamp(20px,2.6vw,40px);color:var(--mut)}
#latest .pt{background:var(--acc);color:#111;font-weight:800;padding:1px 16px;border-radius:8px}
#latest .l3{margin-top:10px;font-size:clamp(28px,4vw,64px);font-weight:700;font-variant-numeric:tabular-nums;display:flex;align-items:baseline;gap:.5em;flex-wrap:wrap}
#latest .l3 small{font-size:.45em;color:var(--mut);font-weight:500}
#latest .l3 .tod{font-size:.6em;color:var(--mut);font-weight:500;margin-left:.6em}
#latest .sub{font-size:clamp(20px,2.6vw,40px);color:var(--mut)}
#bar button,#bar select{font-size:14px;padding:3px 10px;border-radius:6px;border:1px solid #3a4c6b;background:#1b2a44;color:#f4f7fb;cursor:pointer;max-width:260px}
#bar button.on{background:#1e7a46;border-color:#2ecc71}
.flash{animation:fl .9s}@keyframes fl{from{background:#31507d}to{background:var(--card)}}
#list{margin:0 18px 30px}.row{display:grid;grid-template-columns:90px 1.6fr 1.4fr 1fr 1fr 1fr;gap:10px;
padding:10px 16px;font-size:24px;border-bottom:1px solid #22324d;align-items:center;font-variant-numeric:tabular-nums}
.row .b{font-weight:800;color:var(--acc);font-size:30px}.row .m{color:var(--mut);font-size:19px}.row.unk{opacity:.5}
@media(max-width:800px){.row{grid-template-columns:70px 1fr 1fr;font-size:18px}.row .m{display:none}}
</style></head><body>
<div id="bar"><a href="/" style="color:#8dc3ff;font-weight:600;text-decoration:none">&larr; Menu</a><b id="rt" style="color:#fff">ANNOUNCER</b><span id="st"></span><span style="margin-left:auto"></span>
<select id="vmode" title="Spoken announcements"><option value="off">No voice</option><option value="announce">Announcement voice only</option><option value="full">Announcement + amusing/motivational voice</option></select><select id="vsel" style="display:none" title="Announcement voice"></select><select id="vsel2" style="display:none" title="Amusing / motivational comment voice"></select></div>
<div id="testbanner">TEST RACE - these results are in a separate test race, not your real race</div>
<div id="ctl"><span id="mode">...</span><button class="go" id="b-test" style="display:none">Start in test mode</button><select id="spd" style="display:none" title="Test mode speed"><option value="1">real time</option><option value="10">10x</option><option value="30" selected>30x</option><option value="100">100x</option><option value="max">as fast as possible</option></select><button class="go" id="b-online" style="display:none">Online mode</button><button class="go" id="b-offline" style="display:none">Offline mode</button><button class="stop" id="b-stop" style="display:none">Stop</button><span id="note"></span></div>
<div id="dlg"><div class="dbox"><h3 style="margin-top:0">Offline mode - process recorded tag data files</h3><div>Choose the tag data file(s), then say which reader each one came from. The reads go into the <b>real race</b>: <b id="dlgrace"></b></div><div class="r"><input type="file" id="files" multiple></div><div id="frows"></div><div class="r">Speed <select id="ospd"><option value="max" selected>as fast as possible</option><option value="100">100x</option><option value="30">30x</option><option value="10">10x</option><option value="1">real time</option></select></div><div class="r"><button class="go" id="ostart" style="padding:6px 16px;border-radius:8px;border:1px solid #2ecc71;background:#1e7a46;color:#fff;font-weight:700;cursor:pointer">Start</button><button id="ocancel" style="padding:6px 16px;border-radius:8px;border:1px solid #3a4c6b;background:#1b2a44;color:#f4f7fb;cursor:pointer">Cancel</button></div><div id="derr"></div></div></div>
<div id="latest"><div class="sub">Waiting for first read&hellip;</div></div><div id="list"></div>
<script>
const $=id=>document.getElementById(id);
const L=document.getElementById('latest'),list=document.getElementById('list');let cur=null;
const esc=s=>String(s??'').replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
function big(e){L.classList.remove('flash');void L.offsetWidth;L.classList.add('flash');
 if(e.unknown){L.innerHTML=`<div class="l1"><span class="name">Unknown chip ${esc(e.chip)}</span></div><div class="l2"><span class="pt">${esc(e.point)}</span></div><div class="l3"><small>TIME OF DAY</small>${esc(e.tod)}</div>`;return}
 L.innerHTML=`<div class="l1"><span class="bib">${e.bib}</span><span class="name">${esc(e.name)}</span></div>
 <div class="l2"><span class="pt">${esc(e.point)}</span><span>${[e.cat,e.age,e.club,e.race&&e.race.toLowerCase()!='triathlon'?e.race:''].filter(Boolean).map(esc).join(' &middot; ')}</span></div>
 <div class="l3"><small>TIME</small>${esc(e.elapsed||'--')}<span class="tod">Time of day ${esc(e.tod)}</span></div>`}
function row(e){const d=document.createElement('div');d.className='row'+(e.unknown?' unk':'');
 d.innerHTML=e.unknown?`<span class="b">?</span><span>Unknown chip ${esc(e.chip)}</span><span class="m"></span><span>${esc(e.point)}</span><span></span><span>${esc(e.tod)}</span>`:
 `<span class="b">${e.bib}</span><span>${esc(e.name)}</span><span class="m">${esc(e.club||e.age)}</span><span>${esc(e.point)}</span><span><b>${esc(e.elapsed)}</b></span><span class="m">${esc(e.tod)}</span>`;return d}
function add(e){if(cur)list.prepend(row(cur));cur=e;big(e);while(list.children.length>150)list.lastChild.remove()}
function status(s){document.getElementById('st').innerHTML=Object.entries(s).map(([k,v])=>`<span><span class="dot ${v}"></span>${k} ${v}</span>`).join('')}

/* ---- spoken announcements (browser speech synthesis; reads that arrive while speaking are skipped) ---- */
const pick=a=>a[Math.floor(Math.random()*a.length)];
const plural=(n,w)=>n+' '+w+(n==1?'':'s');
function mins(sec){sec=Math.round(sec);const m=Math.floor(sec/60),r=sec%60,p=[];if(m)p.push(plural(m,'minute'));if(r||!m)p.push(plural(r,'second'));return p.join(' and ')}
function spokenTime(t){const [h,m,s]=String(t).split(':'),p=[];if(+h)p.push(plural(+h,'hour'));if(+m)p.push(plural(+m,'minute'));p.push(plural(Math.floor(+s),'second'));
 return p.length>1?p.slice(0,-1).join(', ')+' and '+p[p.length-1]:p[0]}
const first=n=>String(n||'').trim().split(/\s+/)[0]||'our athlete';
/* every aside names the athlete and/or quotes their own time, so it always relates to the read just announced */
const SLOW=[(t,f)=>`${f} took ${t} in transition. Was there a coffee stop?`,(t,f)=>`${t} in transition for ${f}. Plenty of time to check the tyre pressures!`,
 (t,f)=>`${f} has spent ${t} in transition, I hope they stopped for a snack!`,(t,f)=>`${f} is taking it nice and steady, ${t} in transition.`,
 (t,f)=>`That transition took ${f} ${t}. Everything where they left it?`,(t,f)=>`${t} in transition. ${f} is clearly enjoying the day out!`];
function aside(e){
 const f=first(e.name),seg=String(e.seg||'').toLowerCase(),has=e.segsec>0,t=has?mins(e.segsec):'';
 if(e.trans)return e.slow?pick(SLOW)(t,f):'';            /* transitions: only comment when slow (over the limit) */
 if(e.final){const cl=e.club?` of ${e.club}`:'';
  return pick([`Well done ${f}${cl}!`,`Congratulations ${f}, a great effort!`,`Fantastic finish from ${f}!`,`${f} has earned some cake!`,
   `That deserves a cup of tea, ${f}!`,...(has&&seg.startsWith('run')?[`${f} ran that final leg in ${t}.`]:[])])}
 if(Math.random()>0.3)return '';
 if(seg==='swim')return pick([`${f} makes that look easy!`,`A strong swim from ${f}.`,...(has?[`That was a swim of ${t} for ${f}.`]:[])]);
 if(seg==='bike'&&has)return pick([`That bike leg took ${f} ${t}.`,`${f} was ${t} on the bike.`]);
 if(seg==='run 1'&&has)return pick([`${f} ran that first leg in ${t}.`,`A first run of ${t} for ${f}.`]);
 return ''}
function composeParts(e){
 const n=e.name||('number '+e.bib),seg=String(e.seg||'').toLowerCase();let t,q='';
 if(e.final){t=`${n} has finished in ${spokenTime(e.elapsed)}`;}
 else if(e.startmat){t=`${n} is off and running`}
 else if(seg==='swim'){t=`${n} is out of the swim`}
 else if(e.trans){t=`${n} is out of transition and onto the ${String(e.nextseg||'').toLowerCase().replace(/ \d+$/,'')||'next leg'}`}
 else if(seg==='bike'){t=`${n} is off the bike`}
 else if(seg==='run 1'){t=`${n} has finished the first run`}
 else if(seg){t=`${n} has completed the ${seg}`}
 else t=`${n}, ${e.point}`;
 q=aside(e);
 return q?[`${t}.`,q]:[`${t}.`]}
const compose=e=>composeParts(e).join(' ');
/* mixed commentators: each part is spoken by a different voice, pitch and pace */
function pickMixed(pool,last){const fresh=pool.filter(v=>!last.includes(v.name));const c=fresh.length?fresh:pool;return c[Math.floor(Math.random()*c.length)]}
const mixPitch=()=>0.8+Math.random()*0.5,mixRate=()=>0.95+Math.random()*0.17;

let vmode='off',speaking=false,pending=null,watchdog=null,lastV=[],lastMain=null;
const vmodeEl=document.getElementById('vmode'),vsel=document.getElementById('vsel'),vsel2=document.getElementById('vsel2'),synth=window.speechSynthesis;
function mixPool(ukOnly){const all=synth.getVoices(),en=all.filter(v=>/^en/i.test(v.lang)),uk=en.filter(v=>/^en[-_]GB/i.test(v.lang));
 return ukOnly&&uk.length?uk:(en.length?en:all)}
function loadVoices(){if(!synth)return;const vs=synth.getVoices();if(!vs.length)return;
 const opts='<option value="mix">Mixed (a different voice each time)</option><option value="mixuk">Mixed (British voices)</option>'+
  vs.map(v=>`<option value="${esc(v.name)}">${esc(v.name)} (${esc(v.lang)})</option>`).join('');
 vsel.innerHTML=opts;vsel2.innerHTML=opts;
 const has=n=>[...vsel.options].some(o=>o.value===n),best=vs.find(v=>/^en[-_]GB/i.test(v.lang))||vs.find(v=>/^en/i.test(v.lang))||vs[0];
 const a=localStorage.getItem('voiceAnnouncer'),c=localStorage.getItem('voiceComment');
 vsel.value=a&&has(a)?a:best.name;vsel2.value=c&&has(c)?c:'mix'}
function voiceFor(role){const m=(role==='aside'?vsel2:vsel).value||'mix';
 if(m==='mix'||m==='mixuk'){const pool=mixPool(m==='mixuk');if(!pool.length)return{v:null,pitch:1,rate:1};
  const avoid=lastV.concat(role==='aside'&&lastMain?[lastMain]:[]);const f=pool.filter(v=>!avoid.includes(v.name));
  const v=(f.length?f:pool)[Math.floor(Math.random()*(f.length?f.length:pool.length))];
  lastV.push(v.name);while(lastV.length>Math.max(0,Math.min(2,pool.length-1)))lastV.shift();
  if(role!=='aside')lastMain=v.name;return{v,pitch:0.8+Math.random()*0.5,rate:0.95+Math.random()*0.17}}
 const v=synth.getVoices().find(x=>x.name===m)||null;if(role!=='aside')lastMain=m;return{v,pitch:1,rate:1}}
function speakParts(parts){speaking=true;let i=0;
 const done=()=>{clearTimeout(watchdog);speaking=false;maybeSpeak()};
 const next=()=>{if(i>=parts.length)return done();const role=i===0?'main':'aside',f=voiceFor(role),u=new SpeechSynthesisUtterance(parts[i++]);
  if(f.v){u.voice=f.v;u.lang=f.v.lang}else u.lang='en-GB';u.pitch=f.pitch;u.rate=f.rate;u.onend=next;u.onerror=done;
  clearTimeout(watchdog);watchdog=setTimeout(done,25000);synth.speak(u)};
 next()}
function maybeSpeak(){if(vmode==='off'||speaking||!pending)return;const e=pending;pending=null;const p=composeParts(e);speakParts(vmode==='full'?p:[p[0]])}
function queueSpeak(e){if(vmode==='off'||e.unknown||!e.name)return;if(!e.seg&&!e.startmat)return;/* mat not part of this athlete's event */pending=e;maybeSpeak()}
if(!synth){vmodeEl.disabled=true;vmodeEl.title='Voice is not supported in this browser'}else{
 loadVoices();synth.onvoiceschanged=loadVoices;
 const test=(txt)=>{pending=null;speaking=false;synth.cancel();speakParts(txt)};
 vmodeEl.onchange=()=>{vmode=vmodeEl.value;vsel.style.display=vmode==='off'?'none':'inline-block';vsel2.style.display=vmode==='full'?'inline-block':'none';
  if(vmode==='off'){pending=null;speaking=false;synth.cancel()}else test(vmode==='full'?['Announcer voice is on.','And we are underway!']:['Announcer voice is on.'])};
 vsel.onchange=()=>{localStorage.setItem('voiceAnnouncer',vsel.value);if(vmode!=='off')test(['This is the announcement voice.'])};
 vsel2.onchange=()=>{localStorage.setItem('voiceComment',vsel2.value);if(vmode==='full')test(['Announcement voice.','And this is the comment voice!'])}}
/* ---- reading modes: nothing is read until a button is pressed ---- */
let CAN=false,CTL={readers:[]};
async function post(u,b){const r=await fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});const j=await r.json();if(!j.ok)throw new Error(j.error||'Error');return j}
function control(c){CTL=c;const idle=c.mode==='idle';
 $('mode').textContent={idle:'Idle - not reading',test:'TEST MODE - replaying the test files',online:'ONLINE - reading from the readers',offline:'OFFLINE - processing tag data files'}[c.mode]||c.mode;
 $('mode').className=c.mode;
 for(const id of ['b-test','b-online','b-offline','spd'])$(id).style.display=(CAN&&idle)?'inline-block':'none';
 $('b-stop').style.display=(CAN&&!idle)?'inline-block':'none';
 $('note').textContent=c.message||'';$('testbanner').style.display=c.test?'block':'none';
 if(c.race)$('rt').textContent='ANNOUNCER - '+c.race;if(c.status)status(c.status)}
async function setMode(b){try{control(await post('/api/mode',b))}catch(e){alert(e.message)}}
$('b-test').onclick=()=>{if(confirm('Start in test mode?\n\nThe supplied test tag data files are replayed into a separate TEST race (athletes, readers, chips and start times copied from the stored test data). Your real race is not touched.'))setMode({action:'test',speed:$('spd').value})};
$('b-online').onclick=()=>{if(confirm('Online mode: connect to the readers now?\n\nReads will be recorded in the REAL race: '+(CTL.race||'')))setMode({action:'online'})};
$('b-stop').onclick=()=>{if(confirm('Stop reading?'))setMode({action:'stop'})};
let FILES=[];
$('b-offline').onclick=()=>{FILES=[];$('files').value='';$('frows').innerHTML='';$('derr').textContent='';$('dlgrace').textContent=(CTL.race||'').replace(/\s*\[TEST\]$/,'');$('dlg').style.display='flex'};
$('ocancel').onclick=()=>{$('dlg').style.display='none'};
function ipOptions(){return (CTL.readers||[]).map(ip=>`<option>${esc(ip)}</option>`).join('')+'<option value="">other / type it...</option>'}
$('files').onchange=async()=>{FILES=[];for(const f of $('files').files)FILES.push({name:f.name,text:await f.text(),ip:''});
 $('frows').innerHTML=FILES.map((f,i)=>`<div class="r"><b>${esc(f.name)}</b> is for reader <select data-i="${i}" class="ipsel"><option value="" disabled selected>choose...</option>${ipOptions()}</select>
 <input data-i="${i}" class="ipin" placeholder="IP address" style="display:none;width:140px"></div>`).join('');
 document.querySelectorAll('.ipsel').forEach(sel=>sel.onchange=()=>{const i=+sel.dataset.i,inp=document.querySelector(`.ipin[data-i="${i}"]`);
  if(sel.value===''){inp.style.display='inline-block';inp.focus();FILES[i].ip=''}else{inp.style.display='none';FILES[i].ip=sel.value}});
 document.querySelectorAll('.ipin').forEach(inp=>inp.oninput=()=>{FILES[+inp.dataset.i].ip=inp.value.trim()})};
$('ostart').onclick=async()=>{if(!FILES.length){$('derr').textContent='Choose at least one tag data file.';return}
 const missing=FILES.find(f=>!f.ip);if(missing){$('derr').textContent='Say which reader '+missing.name+' came from.';return}
 try{control(await post('/api/mode',{action:'offline',files:FILES,speed:$('ospd').value}));$('dlg').style.display='none'}catch(e){$('derr').textContent=e.message}};
fetch('/state').then(r=>r.json()).then(d=>{CAN=!!d.can_control;if(d.control)control(d.control);else status(d.status);if(d.race)document.getElementById('rt').textContent='ANNOUNCER - '+d.race;d.results.slice(-60).forEach(add)});
const es=new EventSource('/events');es.onmessage=m=>{const e=JSON.parse(m.data);if(e.control){control(e.control);return}if(e.reset){list.innerHTML='';cur=null;L.innerHTML='<div class="sub">Waiting for first read&hellip;</div>';return}
 if(e.status&&!e.name&&!e.unknown)status(e.status);else{add(e);queueSpeak(e)}};
</script></body></html>"""


# ---------------------------------------------------------------- menu + management screens
MENU = [   # (group, title, description, address, only works on the timing PC?)  - add new screens here
    ("Pre Race", "Races", "Create a new race and choose the race currently in use", "/races", True),
    ("Pre Race", "Events", "Race types (Triathlon, Aquathlon, Run...) and their segments", "/eventtypes", True),
    ("Pre Race", "Readers", "Reader IP addresses and their timing points", "/readers", True),
    ("Pre Race", "Athletes", "Add, edit or delete athletes - or load them from a CSV file", "/athletes", True),
    ("Pre Race", "Chips", "Chip assignments: add, edit, delete, import from / export to a CSV file", "/chips", True),
    ("Race Day", "Announcer", "The latest reads on a big screen, with spoken announcements - and the Test / Online / Offline buttons", "/announcer", False),
    ("Race Day", "Edit results", "Delete or add times, change points, add or delete start times, add penalties", "/edit", True),
    ("Results", "Overall", "Live results, one table per event", "/results/overall.html", False),
    ("Results", "By Age", "Each age group as its own race", "/results/agegroup.html", False),
    ("Results", "By Age (Gender)", "Each age group split into Female and Open", "/results/agegroup_gender.html", False),
]

# ---------------------------------------------------------------- Help tabs (one per screen)
HELP_JS = r"""
function helpToggle(force){const b=document.getElementById('helpbox'),t=document.getElementById('helptab');if(!b||!t)return false;
 const open=force!==undefined?force:b.style.display==='none';b.style.display=open?'block':'none';t.classList.toggle('on',open);
 try{sessionStorage.setItem('help'+location.pathname,open?'1':'')}catch(e){}return false}
try{if(sessionStorage.getItem('help'+location.pathname))helpToggle(true)}catch(e){}
"""
RESULTS_HELP_JS = ("<script>(function(){var d=document.getElementById('hlp');try{if(sessionStorage.getItem('hlp'+location.pathname))d.open=true;"
                   "d.addEventListener('toggle',function(){sessionStorage.setItem('hlp'+location.pathname,d.open?'1':'')})}catch(e){}})()</script>")
HELP = {}

HELP["MENU_PAGE"] = r"""
<h3>What this screen does</h3>
<p>The home screen. It shows the current race, a summary line (the database in use and the number of athletes, reader points, reads, start times and penalties) and the status of each reader. Below that is a card for every other screen - click one to open it. Every screen has its own Help tab like this one.</p>
<h3>The screens</h3>
<ul>
<li><b>Races</b> - create a race, choose the current race, export a whole race to a file or import one from another PC.</li>
<li><b>Events</b> - the race types (Triathlon, Aquathlon, Run...) with their segments and timing points.</li>
<li><b>Readers</b> - the IP address of each Ipico reader and the timing point it covers.</li>
<li><b>Athletes</b> - add, edit or delete athletes, or load them from a CSV file.</li>
<li><b>Chips</b> - which chip belongs to which race number; scan chips with a USB reader; CSV import and export.</li>
<li><b>Announcer</b> - the latest reads on a big screen, spoken announcements, and the Test / Online / Offline buttons.</li>
<li><b>Edit results</b> - correct one athlete's times, start times and penalties; import start times from a CSV file.</li>
<li><b>Overall</b>, <b>By Age</b> and <b>By Age (Gender)</b> - the live results pages (by event, by age group, and by age group split into Female and Open).</li>
</ul>
<h3>Suggested order</h3>
<p>Before the race: <b>Races</b> (choose or create the race) &rarr; <b>Events</b> (check the race types) &rarr; <b>Readers</b> &rarr; <b>Athletes</b> &rarr; <b>Chips</b> &rarr; try Test mode on the <b>Announcer</b>. On race day: <b>Announcer</b> &rarr; Online mode. Use <b>Edit results</b> to fix problems; the results pages update by themselves.</p>
<h3>Using it from other PCs</h3>
<p>Use the timing PC's address instead of <code>localhost</code>. Screens marked "timing PC only" (the ones that change data) open from other PCs only if the program was started with <code>--admin-pin</code>, and then the PIN must be typed in. The Announcer and the results pages can be viewed from any PC.</p>
<h3>Files the program reads and creates</h3>
<table><tr><th>File</th><th>What it is</th><th>Read / created</th><th>Details</th></tr>
<tr><td>Old race workbook (<code>.xlsx</code>) - optional</td><td>The previous set-up file: Race Details, Events, Reader, Athlete, ChipAssignment and StartTime tabs</td><td>Not needed. If given with <code>--xlsx</code> it is copied into the database once (and read again only with <code>--reimport-workbook</code>); it is never changed</td><td>Everything it held now lives in the database</td></tr>
<tr><td><code>race_results.db</code></td><td>The database - the master copy of everything: every race with its event types, athletes, chips, readers, reads, wave starts and penalties, plus the test data</td><td>Created and updated</td><td>Races screen</td></tr>
<tr><td><code>results/overall.html</code>, <code>results/agegroup.html</code>, <code>results/agegroup_gender.html</code></td><td>The results pages</td><td>Built from the database whenever a page is opened; a copy is saved every minute and after any edit</td><td>Results pages</td></tr>
<tr><td><code>athletes.csv</code>, <code>athletes_template.csv</code></td><td>Athlete list</td><td>Created (download) and read (import)</td><td>Athletes screen</td></tr>
<tr><td><code>chips.csv</code></td><td>Chip assignments</td><td>Created (export) and read (import)</td><td>Chips screen</td></tr>
<tr><td>Start times <code>.csv</code></td><td>Race number and start time</td><td>Read (import)</td><td>Edit results screen</td></tr>
<tr><td><code>*.race.json</code></td><td>A whole race, to move it to another PC</td><td>Created (export) and read (import)</td><td>Races screen</td></tr>
<tr><td>Tag data <code>.TXT</code></td><td>Raw reads recorded by a reader</td><td>Read (Offline and Test modes)</td><td>Announcer screen</td></tr></table>
"""

HELP["RACES_PAGE"] = r"""
<h3>What this screen does</h3>
<p>One database can hold many races. This screen lists them, lets you choose the <b>current race</b> (the one the timing, the announcer, the edit screen and the results pages use), create new races, and move a whole race to another PC.</p>
<h3>The race list</h3>
<ul>
<li><b>Use this race</b> makes that race current. It can only be changed while nothing is being read (Test, Online and Offline modes stopped).</li>
<li><b>Export</b> saves the race to a file - see below.</li>
<li>The counts show athletes, readers, chips, reads, starts and penalties held for each race.</li>
</ul>
<h3>Create a new race</h3>
<p>Give it a name, a date (<code>yyyy-mm-dd</code> or <code>dd/mm/yyyy</code>) and an optional venue. A race with the same name and date cannot be created twice. A new race starts empty apart from its event types, which are copied from the race you choose in <b>Copy from</b> (or from the current race); to reuse more of another race's set-up tick what to copy (readers, athletes, chips). "Make it the current race" switches to it straight away. If the program was started with <code>--xlsx</code> an extra button creates the race named in that old workbook's Race Details tab and loads its tabs into it.</p>
<h3>Export / import a whole race</h3>
<p><b>Export</b> downloads one file named like <code>RaceName_2026-11-25.race.json</code>. It holds the race details and every table for that race: readers, athletes, chips, wave starts (including replaced ones), penalties and reads (including deleted ones). It also carries the race's event types, so its results come out the same on any PC. The PC's own settings (such as the chip reader COM port) are not included.</p>
<p><b>Import</b> reads such a file on another PC. If a race with the same name and date already exists you choose: <i>add the file as a separate copy</i> (named "... (imported)") or <i>REPLACE it</i> with the file's data. An existing race that is completely empty (such as the one made automatically from the workbook on a new PC) is simply filled in. An import is all-or-nothing: a damaged file changes nothing. Replacing the current race is refused while a reading mode is running.</p>
<h3>File format</h3>
<p>This screen does not use CSV. The export file is JSON text. It is meant to be created and read by this program, not edited by hand:</p>
<pre>{ "format": "ipico-race-export", "version": 1, "exported": "2026-11-25 18:30:00",
  "race":   { "name": "...", "date": "2026-11-25", "venue": "...", "extra": "...", "created": "..." },
  "tables": { "readers":     { "columns": ["ip","point","port","seq"], "rows": [ ["10.19.1.58","Swim Out",null,1], ... ] },
              "athletes":    { "columns": ["race_no","forename","surname","category","club","age_group","race","planned_start","btf_pass","dob"], "rows": [...] },
              "chips":       { "columns": ["race_no","chip"], "rows": [...] },
              "wave_starts": { "columns": ["race_no","start_tod","source","station","deleted","created"], "rows": [...] },
              "penalties":   { "columns": ["race_no","seconds","reason","deleted","created"], "rows": [...] },
              "reads":       { "columns": ["race_no","point","tod","chip","ip","source","deleted","note","created"], "rows": [...] },
              "race_events": { "columns": ["race","step","segment","point"], "rows": [ ["Run",0,"Start","Run Start"], ["Run",1,"Run","Finish"], ... ] } } }</pre>
<p>Times (<code>start_tod</code>, <code>tod</code>) are seconds after midnight; in <code>race_events</code>, <code>step</code> 0 is a start mat and 1, 2, 3... are the segments; <code>deleted</code> is 1 for rows that have been deleted or replaced. Files made by a newer version of the program are refused.</p>
"""

HELP["EVENTS_PAGE"] = r"""
<h3>What this screen does</h3>
<p>Defines the <b>race types</b> (Triathlon, Aquathlon, Duathlon, Run, ...) of the current race: the segments of each and the timing point where each segment ends. This is what turns reads into segment times and finish times, and it is stored in the database with the race (the old workbook's Events tab is no longer needed). An athlete is put in a race type by the Race column on the Athletes screen.</p>
<h3>The rows</h3>
<table><tr><th>Column</th><th>Meaning</th></tr>
<tr><td>Race type</td><td>The name used in the Athletes "Race" column (capitals do not matter), e.g. <code>Triathlon</code>.</td></tr>
<tr><td>Order</td><td><code>0</code> = the race starts when the athlete crosses that point (a start mat - used by events such as Run). <code>1, 2, 3...</code> = the segments in sequence.</td></tr>
<tr><td>Segment</td><td>The name shown in the results column, e.g. <code>Swim</code>, <code>T1</code>, <code>Bike</code>.</td></tr>
<tr><td>Ends at (timing point)</td><td>The timing point (as named on the Readers screen) where that segment ends. The last segment should end at <code>Finish</code>.</td></tr></table>
<p>Example - a swim-bike-run with no transition times:</p>
<pre>Triathlon3   1   Swim   Swim Out
Triathlon3   2   Bike   Bike In
Triathlon3   3   Run    Finish</pre>
<h3>Changing them</h3>
<ul>
<li><b>Add a row</b> with the form, or <b>Edit</b> / <b>Delete</b> a row. Changes apply straight away to the timing and to the results pages.</li>
<li><b>Reset to the built-in race types</b> replaces the set with the standard one (Triathlon, Triathlon3, Aquathlon, Aquathlon2, Duathlon, Duathlon3, Aquabike, Aquabike2, Run).</li>
<li><b>Copy from another race</b> replaces the set with another race's. A new race on the Races screen starts with a copy of the current race's.</li>
<li>Each race keeps its own set, so changing the types for a new race never changes the results of an old one.</li>
</ul>
<p>Warnings appear above the table if a race type has no segments, does not end at Finish, uses a timing point no reader covers, or if athletes are in a race type that is not defined (they are treated as Triathlon).</p>
<h3>CSV files</h3>
<p>This screen does not read or create CSV files. The events travel with a race when you export it on the Races screen.</p>
"""

HELP["READERS_PAGE"] = r"""
<h3>What this screen does</h3>
<p>Lists the Ipico readers and the timing point each one covers (for example Swim Out, Bike In, Finish). In Online mode the program connects to every reader on this list. The events (on the Events screen) say which points each race type passes through, so every point an event uses needs a reader here - a warning appears if one is missing.</p>
<h3>The list</h3>
<ul>
<li><b>Order</b> matters when one reader sees the same athlete more than once. The first crossing of a reader is that reader's first listed point, the second crossing its second, and so on. Use the arrows to reorder.</li>
<li>A reader that covers several points (for example a mat used for both the swim exit and the bike exit) is listed on several rows with the same IP address, in the order the athletes cross it. A timing point name cannot contain <code>/</code>.</li>
<li><b>Status</b>: idle (not reading), waiting (trying to connect), connected, replay (Test / Offline mode), offline (could not connect, or the connection was lost).</li>
<li><b>Edit</b> and <b>Delete</b> change a row. Changes take effect within a few seconds - no restart needed.</li>
</ul>
<h3>Add a reader point</h3>
<p>IP address (for example <code>10.19.1.58</code>), timing point name (type a new one or pick an event point from the suggestions), and an optional port. Ipico Lite readers normally use port 10000, which is the default.</p>
<p>If the program was started with <code>--xlsx</code> an extra button, <b>Load from the workbook's Reader tab</b>, replaces the whole list with that old workbook's Reader tab.</p>
<h3>CSV files</h3>
<p>This screen does not read or create CSV files.</p>
"""

HELP["ATHLETES_PAGE"] = r"""
<h3>What this screen does</h3>
<p>Holds the list of athletes for the current race: race number, name, club, category, age group and event. Add or change one athlete with the form at the top (an existing Race No is updated, a new one is added), delete from the table, or load a whole list from a CSV file. Use the search box to find a name, club or number.</p>
<h3>The fields</h3>
<table><tr><th>Field</th><th>Meaning</th><th>Rules</th></tr>
<tr><td>Race No</td><td>The athlete's race number (required)</td><td>Whole number above 0; each used once</td></tr>
<tr><td>Forename, Surname</td><td>Name</td><td>Free text</td></tr>
<tr><td>Category</td><td>Used to rank by category</td><td><code>Female</code> or <code>Open</code> (any capitals); other text is kept as typed</td></tr>
<tr><td>Club</td><td>Club name</td><td>Free text</td></tr>
<tr><td>Age Group</td><td>Age group for the By Age results</td><td>Free text; blank = "No age group"</td></tr>
<tr><td>Race</td><td>The event type the athlete is in</td><td>Must be a race type on the Events screen (built-in set: Triathlon, Triathlon3, Aquathlon, Aquathlon2, Duathlon, Duathlon3, Aquabike, Aquabike2, Run). Blank = Triathlon</td></tr>
<tr><td>Start Time</td><td>Planned start time of day</td><td><code>hh:mm</code> or <code>hh:mm:ss</code>; optional. Only used as the start if the program was run with <code>--use-planned-starts</code> and no real start has been recorded</td></tr>
<tr><td>BTF/Pass</td><td>Licence or pass number</td><td>Free text</td></tr>
<tr><td>DOB</td><td>Date of birth</td><td><code>yyyy-mm-dd</code>, <code>dd/mm/yyyy</code>, <code>dd-mm-yyyy</code>, <code>dd/mm/yy</code> or <code>yyyy/mm/dd</code>; stored as <code>yyyy-mm-dd</code></td></tr></table>
<h3>CSV file you can create (Download current / Download template)</h3>
<p>Comma-separated, UTF-8 with a byte-order mark (opens correctly in Excel). The first row is the heading row, then one row per athlete. "Download template" gives the headings and one example row:</p>
<pre>Race No,Start Time,Forename,Surname,Category,Club,Age Group,BTF/Pass,DOB,Race
1,07:00:00,Jane,Smith,Female,Example Tri Club,Senior (17-39),12345,1990-05-17,Triathlon</pre>
<h3>CSV file you can load (Load from a CSV file)</h3>
<ul>
<li>The <b>first row must be a heading row</b> and must contain <b>Race No</b>. Other columns are found by heading name, in any order; unknown columns are ignored and missing ones are left blank.</li>
<li>Accepted headings (capitals do not matter): Race No / RaceNo / Number; Start Time; Forename / First Name / FirstName; Surname / Last Name / LastName; Category; Club; Age Group / AgeGroup; BTF/Pass / BTF Pass / BTF; DOB / Date of Birth; Race.</li>
<li>Columns can be separated by commas, semicolons or tabs (detected from the heading row). Blank lines are skipped. Text containing the separator goes in double quotes, as Excel does.</li>
<li>Each row is checked with the rules in the table above. A race number that appears twice in the file is a problem.</li>
</ul>
<p><b>Check file</b> reports how many rows would be added, updated, unchanged or removed and lists problem rows (with their line numbers) without changing anything. <b>Apply</b> then loads the valid rows; rows with problems are skipped. <b>Add new and update existing</b> keeps athletes that are not in the file; <b>Replace ALL athletes</b> deletes them, and is not applied at all while any row has a problem. If the program was started with <code>--xlsx</code>, <b>Check workbook's Athlete tab</b> does the same from that old workbook.</p>
"""

HELP["CHIPS_PAGE"] = r"""
<h3>What this screen does</h3>
<p>Records which chip belongs to which race number. A chip belongs to one race number and a race number has one chip. Changes apply to the timing within a few seconds. You can use a USB / serial chip reader to assign chips by scanning, type them in, or load them from a CSV file. Race numbers with no chip yet are listed under the table.</p>
<h3>Chip reader (USB / serial)</h3>
<ul>
<li>Choose the port (or type its COM number, 1-20) and the speed, then <b>Connect</b>. Or press <b>Find the reader...</b> and keep scanning a chip while it searches all ports and speeds. This needs the <code>pyserial</code> package.</li>
<li><b>Assign chips</b>: type the race number (it is armed after a moment, or press Enter / <b>Wait for chip</b>) and then scan the chip. If the chip is already assigned to another number, or that number already has a chip, you are asked whether to <b>Replace</b>. If a chip is read when no race number is waiting, the log says it was read but not assigned.</li>
<li><b>Check chips</b>: scan a chip to see which race number (and athlete) it belongs to.</li>
<li>A chip held on the reader is only counted once every 3 seconds. The "Raw data from the reader" box shows exactly what the reader sent, for diagnosing problems.</li>
</ul>
<h3>Add or edit a chip by hand</h3>
<p>Race No and chip. A chip id is the hexadecimal characters 0-9 and a-f, normally 12 (for example <code>058000a7ae1e</code>); 8 to 16 characters are accepted, capitals and spaces are ignored.</p>
<h3>CSV file you can create (Export to CSV)</h3>
<p>Comma-separated, UTF-8 with a byte-order mark. A heading row, then one row per chip:</p>
<pre>Race No,Chip
12,058000a7ae1e
13,058000a7ae1f</pre>
<h3>CSV file you can load (Import)</h3>
<ul>
<li>Two columns: <b>first the race number, second the chip</b>, for example <code>12,058000a7ae1e</code>.</li>
<li>A heading row is optional: if the first column of the first row is not a whole number the row is treated as a heading.</li>
<li>Columns can be separated by commas, semicolons or tabs (detected from the first row). Blank lines are skipped.</li>
<li>Race number: a whole number above 0. Chip: hexadecimal, 8 to 16 characters. Each race number and each chip may appear only once in the file, and a chip cannot already belong to a different race number that is not in the file.</li>
</ul>
<p><b>Check file</b> lists what would be added or updated and any problem rows (with line numbers) without changing anything; <b>Apply</b> then loads the valid rows. <b>Add new and update existing</b> keeps the other chips; <b>Replace ALL chip assignments</b> deletes the others, and is not applied while any row has a problem. If the program was started with <code>--xlsx</code>, <b>Check workbook's ChipAssignment tab</b> loads from that old workbook's tab (columns <code>BIB</code> and <code>CHIP</code>).</p>
"""

HELP["EDIT_PAGE"] = r"""
<h3>What this screen does</h3>
<p>Corrects the results of one athlete at a time, or loads many start times from a file. Type a race number and press <b>Load athlete</b>. Nothing is ever erased: deleted or replaced items stay in the list, struck through, and can be restored. Changes appear on the results pages within moments.</p>
<h3>Start time</h3>
<ul>
<li>Shown for events that do not start on a start mat. <b>Add start time</b> (time of day <code>hh:mm:ss</code> or <code>hh:mm:ss.cc</code>) replaces the current one; the old one stays listed as "replaced / deleted" and can be restored.</li>
<li>If an athlete somehow has <b>two live start times</b>, the first is ignored, the second is used, and a yellow warning says so (with three or more, only the last is used). Delete the unwanted one to clear the warning.</li>
<li>An athlete with no start shows <b>NOT STARTED</b>. Reads before the start, or with no start, are kept as "not counted" and are counted automatically once a correct start exists.</li>
</ul>
<h3>Times</h3>
<p>One row per crossing: timing point, time of day, time since start, and the source (reader, manual, ...). <b>Delete</b> removes a time from the results, <b>Restore</b> brings it back, <b>Change point</b> relabels it to a different timing point. <b>Add a missed time</b> adds a time by choosing the point and typing the time of day as <code>hh:mm:ss</code> or <code>hh:mm:ss.cc</code>.</p>
<h3>Penalties</h3>
<p><b>Add penalty</b>: enter seconds (<code>30</code>) or minutes:seconds (<code>1:00</code>) and an optional reason. A penalty is added to the finish time. <b>Remove</b> and <b>Restore</b> work as for times.</p>
<h3>CSV file you can load: start times</h3>
<p>Use <b>Import start times from a CSV file</b> to give many athletes a start time at once. This screen only reads CSV; it does not create any.</p>
<pre>Race Number,Start Time
12,08:29:51
13,08:30:02.50</pre>
<ul>
<li>Two columns: <b>race number, then start time</b>. The heading row is optional (a first row whose first column is not a whole number is treated as a heading).</li>
<li>Columns can be separated by commas, semicolons or tabs. Blank lines are skipped.</li>
<li>Start time: a time of day such as <code>08:29:51</code>, <code>8:29</code>, <code>08:29:51.25</code> or <code>8:29:51 AM</code>.</li>
<li>Every race number must already be on the Athletes screen, and may appear only once in the file.</li>
</ul>
<p><b>Check file</b> shows how many starts would be added, replaced, unchanged or kept, plus any problem rows with their line numbers. <b>Apply</b> loads them. <b>Add new and replace changed start times</b> overwrites an athlete's existing start; <b>Add new only</b> leaves existing starts alone. Imported starts are recorded with the source "csv import", and replaced starts are kept in each athlete's history.</p>
"""

HELP["PAGE"] = r"""
<h3>What this screen does</h3>
<p>The race-day screen. It shows the latest read in large type - race number, name, timing point, time since the start and time of day - and a scrolling list of earlier reads. A chip that is not assigned to anyone appears as "Unknown chip". The coloured dots at the top show the state of each reader.</p>
<h3>Modes (buttons appear on the timing PC)</h3>
<ul>
<li><b>Online mode</b> - connects to every reader on the Readers screen over the network (port 10000 unless set) and records live reads in the real race.</li>
<li><b>Test mode</b> - replays the recorded test tag files (<code>TAGDATAGRAYS2026SWIMRUN.TXT</code>, <code>...BIKE.TXT</code>, <code>...FINISH.TXT</code>, kept in the program folder) into a separate <b>[TEST]</b> race, at the speed you choose, so nothing touches the real race. The test race is a fresh copy of the stored test data (athletes, readers, chips, start times and race types - copied from the old workbook when it was imported); if there is none, it is a copy of the current race. A red banner shows while a test race is active.</li>
<li><b>Offline mode</b> - processes tag data files recorded earlier into the <b>real race</b>. Choose the file(s), say which reader (IP address) each one came from, choose a speed, and Start.</li>
<li><b>Stop</b> ends the current mode. The race can only be changed on the Races screen while no mode is running.</li>
</ul>
<h3>Voice</h3>
<p>The drop-down at the top chooses <b>No voice</b>, <b>Announcement voice only</b>, or <b>Announcement + amusing/motivational voice</b> (comments such as a slow transition or a finish). Voices come from the browser on the PC showing the screen; reads that arrive while speaking are skipped.</p>
<h3>File format: tag data (not CSV)</h3>
<p>This screen does not read or create CSV files. Offline and Test modes read plain-text <b>tag data files</b> recorded from an Ipico Lite reader: one read per line, exactly 36 hexadecimal characters. Lines that are not in this form are ignored:</p>
<pre>aa00 058000a7ae1e 0000 261125 083012 2c 5f      (shown with spaces; in the file there are none)
aa 00 | chip (12) | antenna/flags (4) | date yymmdd | time hhmmss | hundredths (hex) | checksum</pre>
<p>Live reads from a reader arrive in the same form.</p>
"""

HELP["RESULTS_EVENT"] = r"""
<p><b>What this page shows.</b> Results with one table per event, built from the database for the current race each time the page is opened - so an old, completed race shows its full results when you choose it on the Races screen. It refreshes by itself at the interval shown above.</p>
<ul>
<li><b>Race No, Name, Club, Category</b> - from the athlete list.</li>
<li><b>Cat Pos</b> - finishing position within the athlete's category (Female / Open) in that event.</li>
<li><b>Finish Time</b> - total time from the start, <b>including any penalty</b>. Athletes still racing show their latest status instead.</li>
<li><b>Penalty</b> - time added, shown as +mm:ss.</li>
<li>The remaining columns are the <b>segment times</b> for that event (for example Swim, T1, Bike, T2, Run).</li>
<li>Finishers are listed first in time order, then athletes still racing, furthest along first.</li>
</ul>
<p>The links at the top switch to the other results pages. A copy of this page is also saved as the file <code>results/overall.html</code> every minute and after any edit; it does not read or create CSV files.</p>
"""
HELP["RESULTS_AGEGENDER"] = r"""
<p><b>What this page shows.</b> The age group results with each age group split by <b>Category</b>: Female first, then Open (any other category entered for an athlete follows them). Each table is one event, one age group and one category, for example "Triathlon - M40 - Female". It is built from the database for the current race each time the page is opened and refreshes by itself at the interval shown above.</p>
<ul>
<li><b>Pos</b> - finishing position within that event, age group and category.</li>
<li><b>Race No, Name, Club, Category</b> - from the athlete list.</li>
<li><b>Finish Time</b> - total time from the start, <b>including any penalty</b>. Athletes still racing show their latest status instead.</li>
<li><b>Penalty</b> - time added, shown as +mm:ss.</li>
<li>The remaining columns are the <b>segment times</b> for that event.</li>
<li>Athletes with no age group are listed under "No age group"; athletes with no category under "No category".</li>
</ul>
<p>The links at the top switch to the other results pages. A copy of this page is also saved as the file <code>results/agegroup_gender.html</code> every minute and after any edit; it does not read or create CSV files.</p>
"""
HELP["RESULTS_AGE"] = r"""
<p><b>What this page shows.</b> The same results, with each age group as its own race, built from the database for the current race each time the page is opened. It refreshes by itself at the interval shown above.</p>
<ul>
<li><b>Pos</b> - finishing position within the event and age group.</li>
<li><b>Race No, Name, Club, Category</b> - from the athlete list.</li>
<li><b>Finish Time</b> - total time from the start, <b>including any penalty</b>. Athletes still racing show their latest status instead.</li>
<li><b>Penalty</b> - time added, shown as +mm:ss.</li>
<li>The remaining columns are the <b>segment times</b> for that event.</li>
<li>Athletes with no age group are listed under "No age group".</li>
</ul>
<p>The links at the top switch to the other results pages. A copy of this page is also saved as the file <code>results/agegroup.html</code> every minute and after any edit; it does not read or create CSV files.</p>
"""


ADMIN_CSS = r"""
:root{--bg:#fff;--fg:#111;--mut:#667;--line:#ddd;--hd:#12263f;--acc:#0b5cad;--box:#ccc;--ok:#0a5;--bad:#b00;--alt:#f4f7fb}
@media(prefers-color-scheme:dark){:root{--bg:#0b1220;--fg:#f1f5fb;--mut:#9ab;--line:#26364f;--hd:#12263f;--acc:#7db7ff;--box:#3a4c6b;--ok:#4fd48f;--bad:#ff7a7a;--alt:#111c30}}
*{box-sizing:border-box}body{font-family:system-ui,Segoe UI,Arial,sans-serif;margin:0;padding:18px 22px;background:var(--bg);color:var(--fg);max-width:1250px}
a{color:var(--acc)}h1{margin:6px 0 4px;font-size:26px}h2{margin:16px 0 4px;font-size:19px}.m{color:var(--mut)}
.nav{display:flex;gap:18px;align-items:center;margin-bottom:6px}.nav a{font-weight:600;text-decoration:none}
input,select,button{font-size:16px;padding:6px 10px;margin:2px;color:var(--fg);background:var(--bg);border:1px solid var(--box);border-radius:6px}button{cursor:pointer}
button.p{background:var(--acc);color:#fff;border-color:var(--acc)}button.d{color:var(--bad)}
table{border-collapse:collapse;width:100%;margin:8px 0;font-variant-numeric:tabular-nums}
th{background:var(--hd);color:#fff;text-align:left;padding:7px 9px;position:sticky;top:0}td{padding:5px 9px;border-bottom:1px solid var(--line)}tr:nth-child(even){background:var(--alt)}
.box{border:1px solid var(--box);border-radius:8px;padding:10px 12px;margin:12px 0}#msg{font-weight:600}.err{color:var(--bad)}.ok{color:var(--ok)}
.warn{background:#7a5a00;color:#fff;border-radius:8px;padding:8px 12px;margin:8px 0}.pill{border-radius:10px;padding:1px 9px;font-size:13px;color:#fff;background:#888}
.pill.connected,.pill.replay{background:#1e7a46}.pill.offline{background:#a33}.pill.waiting{background:#a87b00}
.nav a#helptab{border:1px solid var(--box);border-radius:8px;padding:3px 14px}.nav a#helptab.on{background:var(--acc);color:#fff;border-color:var(--acc)}
.helpbox{line-height:1.45}.helpbox h3{margin:14px 0 4px;font-size:17px}.helpbox h3:first-child{margin-top:0}.helpbox p{margin:4px 0}.helpbox ul{margin:4px 0 4px 20px;padding:0}
.helpbox code,.helpbox pre{background:var(--alt);border:1px solid var(--line);border-radius:4px;padding:1px 5px}.helpbox pre{padding:8px 10px;overflow-x:auto;margin:6px 0}
.helpbox table{width:auto;margin:6px 0}.helpbox th{position:static}
"""
ADMIN_HEAD = ('<div class="nav"><a href="/">&larr; Menu</a><a href="#help" id="helptab" onclick="return helpToggle()">Help</a><span id="pinbox" style="display:none">PIN '
              '<input id="pin" type="password" style="width:90px"></span><span id="msg"></span></div>'
              '<div id="helpbox" class="box helpbox" style="display:none">%%HELP%%</div>')
ADMIN_JS = r"""
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
if(!['localhost','127.0.0.1','[::1]'].includes(location.hostname))$('pinbox').style.display='inline';
function msg(t,bad){$('msg').textContent=t;$('msg').className=bad?'err':'ok'}
fetch('/api/info').then(r=>r.json()).then(d=>{if(d.test){const b=document.createElement('div');b.className='warn';
 b.textContent='TEST RACE is active - changes made on this screen apply to the test race, not your real race';document.body.insertBefore(b,document.body.firstChild)}}).catch(()=>{});
async function api(url,body){const o={headers:{'Content-Type':'application/json','X-Pin':($('pin')||{}).value||''}};
 if(body){o.method='POST';o.body=JSON.stringify(body)}
 const r=await fetch(url,o);const j=await r.json();if(!j.ok)throw Object.assign(new Error(j.error||('Error '+r.status)),{data:j});return j}
async function download(url,name){try{const r=await fetch(url,{headers:{'X-Pin':($('pin')||{}).value||''}});if(!r.ok)throw new Error('Not allowed from this PC');
 const b=await r.blob(),a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=name;a.click()}catch(e){msg(e.message,1)}}
"""

MENU_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Race timing</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:14px;margin:8px 0 6px}
.grp{margin:26px 0 0;font-size:15px;letter-spacing:.12em;text-transform:uppercase;color:var(--mut);border-bottom:1px solid var(--line);padding-bottom:6px}
.card{display:block;border:1px solid var(--box);border-radius:12px;padding:16px 18px;text-decoration:none;color:var(--fg);background:var(--alt)}
.card:hover{border-color:var(--acc)}.card b{font-size:21px;color:var(--acc)}.card div{color:var(--mut);margin-top:6px}.card small{color:var(--mut)}
#info span{margin-right:18px}
</style></head><body>
<div class="nav"><a href="#help" id="helptab" onclick="return helpToggle()">Help</a></div><div id="helpbox" class="box helpbox" style="display:none">%%HELP%%</div>
<h1 id="race">Race timing</h1><div id="info" class="m"></div><div id="rd" class="m"></div>
<div id="grid"></div>
<div class="m">Other PCs on this network: use this PC's address instead of localhost. Screens marked "timing PC only" can be
opened from other PCs only if the app was started with --admin-pin.</div>
<script>
%%HELPJS%%
const MENU=/*MENU*/[];const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const groups=[...new Set(MENU.map(m=>m.group))];
$('grid').innerHTML=groups.map(g=>`<h2 class="grp">${esc(g)}</h2><div class="grid">`+MENU.filter(m=>m.group===g).map(m=>`<a class="card" href="${esc(m.href)}"${m.ext?' target="_blank"':''}><b>${esc(m.title)}</b><div>${esc(m.desc)}</div>${m.admin?'<small>timing PC only</small>':''}</a>`).join('')+'</div>').join('');
async function load(){try{const d=await (await fetch('/api/info')).json();$('race').textContent=d.race+(d.test?'  [TEST RUN]':'');
 const c=d.counts;$('info').innerHTML=`<span>Database: ${esc(d.db)}</span><span>${c.athletes} athletes</span><span>${c.readers} reader points</span><span>${c.reads} reads</span><span>${c.starts} starts</span><span>${c.penalties} penalties</span>`;
 $('rd').innerHTML='Readers: '+(Object.keys(d.status).length?Object.entries(d.status).map(([k,v])=>`${esc(k)} <b>${esc(v)}</b>`).join(' &nbsp; '):'none listed')}catch(e){}}
load();setInterval(load,4000);
</script></body></html>"""

EVENTS_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Events</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%</style></head><body>
%%HEAD%%<h1>Events</h1>
<div class="m">The race types used by this race and the segments of each. An athlete is put in a race type by the Race column on the Athletes screen.
<b>Order 0</b> = the race starts when the athlete crosses that point (a start mat). <b>Orders 1, 2, 3...</b> are the segments in sequence, each ending at the timing point shown;
the last should end at Finish. Changes take effect straight away - no restart needed.</div>
<div id="warn"></div><table id="t"></table>
<div class="box"><b id="ft">Add a row</b><br>
Race type <input id="rc" list="codes" placeholder="Triathlon" style="width:150px"> Order <input id="st" placeholder="1" style="width:60px">
Segment <input id="sg" placeholder="Swim" style="width:130px"> Ends at (timing point) <input id="pt" list="pts" placeholder="Swim Out" style="width:160px">
<datalist id="codes"></datalist><datalist id="pts"></datalist>
<button class="p" id="save" onclick="save()">Add</button><button id="cancel" onclick="reset()" style="display:none">Cancel</button></div>
<div class="box"><b>Whole set</b><br><button onclick="defaults()">Reset to the built-in race types</button>
&nbsp;|&nbsp; Copy from another race <select id="src"></select> <button onclick="copyFrom()">Copy</button>
<span class="wbonly">&nbsp;|&nbsp; <button onclick="importWb()">Load from the workbook's Events tab</button></span></div>
<script>%%JS%%
let EDIT=null,D=null;
async function load(){try{draw(await api('/api/eventtypes'))}catch(e){msg(e.message,1)}}
function draw(d){D=d;
 $('warn').innerHTML=d.warnings.map(w=>`<div class="warn">${esc(w)}</div>`).join('');
 $('codes').innerHTML=[...new Set(d.rows.map(r=>r.race))].map(c=>`<option value="${esc(c)}">`).join('');
 $('pts').innerHTML=d.points.map(p=>`<option value="${esc(p)}">`).join('');
 $('src').innerHTML=d.races.map(r=>`<option value="${r.id}">${esc(r.name)}${r.date?' - '+esc(r.date):''}</option>`).join('')||'<option value="">(no other races)</option>';
 let last=null;
 $('t').innerHTML='<tr><th>Race type</th><th>Order</th><th>Segment</th><th>Ends at (timing point)</th><th></th></tr>'+
  d.rows.map(r=>{const k=r.race.toLowerCase(),first=k!==last;last=k;
   return `<tr${first?' style="border-top:3px solid var(--box)"':''}><td>${first?'<b>'+esc(r.race)+'</b>':''}</td><td>${r.step}${r.step===0?' (start)':''}</td><td>${esc(r.segment)}</td><td>${esc(r.point)}</td>
   <td><button onclick="edit(${r.id})">Edit</button><button class="d" onclick="del(${r.id})">Delete</button></td></tr>`}).join('')||'<tr><td colspan=5>No rows</td></tr>'}
async function act(b){try{draw(await api('/api/eventtypes',b));msg('Saved')}catch(e){msg(e.message,1)}}
function save(){const b={action:EDIT?'update':'add',id:EDIT,race:$('rc').value.trim(),step:$('st').value.trim(),segment:$('sg').value.trim(),point:$('pt').value.trim()};
 act(b).then(()=>{if(!$('msg').classList.contains('err'))reset()})}
function edit(id){const r=D.rows.find(x=>x.id===id);if(!r)return;EDIT=id;$('rc').value=r.race;$('st').value=r.step;$('sg').value=r.segment;$('pt').value=r.point;
 $('ft').textContent='Edit row';$('save').textContent='Save changes';$('cancel').style.display='inline'}
function reset(){EDIT=null;$('rc').value=$('st').value=$('sg').value=$('pt').value='';$('ft').textContent='Add a row';$('save').textContent='Add';$('cancel').style.display='none'}
function del(id){const r=D.rows.find(x=>x.id===id);if(r&&confirm(`Delete ${r.race} - order ${r.step} (${r.segment})?`))act({action:'delete',id})}
function defaults(){if(confirm("Replace this race's event types with the built-in set? Any changes you made here are lost."))act({action:'defaults'})}
function copyFrom(){const v=$('src').value;if(v&&confirm("Replace this race's event types with those of the chosen race?"))act({action:'copy',from:v})}
function importWb(){if(confirm("Replace this race's event types with the workbook's Events tab?"))act({action:'import_workbook'})}
load();setInterval(()=>{if(!EDIT&&document.activeElement.tagName!=='INPUT')load()},4000);
</script></body></html>"""


READERS_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Readers</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%</style></head><body>
%%HEAD%%<h1>Readers</h1>
<div class="m">One row per place a reader sees athletes. The order matters: the first time an athlete crosses a reader it is that reader's
first listed point, the next crossing its second, and so on. Changes take effect within a few seconds - no restart needed.</div>
<div id="warn"></div><table id="t"></table>
<div class="box"><b id="ft">Add a reader point</b><br>
IP address <input id="ip" placeholder="10.19.1.58" style="width:150px"> Timing point <input id="pt" list="pts" placeholder="Swim out" style="width:170px">
<datalist id="pts"></datalist> Port <input id="port" placeholder="10000" style="width:90px">
<button class="p" id="save" onclick="save()">Add</button><button id="cancel" onclick="reset()" style="display:none">Cancel</button>
<div class="m">Port is optional (Ipico Lite readers normally use 10000).</div></div>
<div class="box wbonly"><button onclick="importWb()">Load from the workbook's Reader tab (replaces this list)</button></div>
<script>%%JS%%
let EDIT=null;
async function load(){try{draw(await api('/api/readers'))}catch(e){msg(e.message,1)}}
function draw(d){
 $('warn').innerHTML=d.missing.length?`<div class="warn">No reader covers these event points: ${d.missing.map(esc).join(', ')} - athletes in those events will not be timed there.</div>`:'';
 $('pts').innerHTML=d.suggest.map(p=>`<option value="${esc(p)}">`).join('');
 $('t').innerHTML='<tr><th>Order</th><th>IP address</th><th>Timing point</th><th>Port</th><th>Status</th><th></th></tr>'+
  d.readers.map((r,i)=>`<tr><td>${i+1}</td><td>${esc(r.ip)}</td><td>${esc(r.point)}</td><td>${r.port||''}</td>
  <td><span class="pill ${esc(d.status[r.ip]||'')}">${esc(d.status[r.ip]||'-')}</span></td><td>
  <button onclick="act({action:'move',id:${r.id},dir:'up'})">&#9650;</button><button onclick="act({action:'move',id:${r.id},dir:'down'})">&#9660;</button>
  <button onclick='edit(${JSON.stringify(r)})'>Edit</button><button class="d" onclick="del(${r.id},'${esc(r.ip)}','${esc(r.point).replace(/'/g,'')}')">Delete</button></td></tr>`).join('')||'<tr><td colspan=6>No readers yet</td></tr>'}
async function act(b){try{draw(await api('/api/readers',b));msg('Saved')}catch(e){msg(e.message,1)}}
function save(){const b={action:EDIT?'update':'add',id:EDIT,ip:$('ip').value.trim(),point:$('pt').value.trim(),port:$('port').value.trim()};act(b).then(()=>{if(!$('msg').classList.contains('err'))reset()})}
function edit(r){EDIT=r.id;$('ip').value=r.ip;$('pt').value=r.point;$('port').value=r.port||'';$('ft').textContent='Edit reader point';$('save').textContent='Save changes';$('cancel').style.display='inline'}
function reset(){EDIT=null;$('ip').value=$('pt').value=$('port').value='';$('ft').textContent='Add a reader point';$('save').textContent='Add';$('cancel').style.display='none'}
function del(id,ip,pt){if(confirm(`Delete ${ip} - ${pt}?`))act({action:'delete',id})}
function importWb(){if(confirm("Replace the whole reader list with the workbook's Reader tab?"))act({action:'import_workbook'})}
load();setInterval(()=>{if(!EDIT&&document.activeElement.tagName!=='INPUT')load()},4000);
</script></body></html>"""

ATHLETES_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Athletes</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%
.f{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:6px}.f label{font-size:13px;color:var(--mut);display:block}.f input,.f select{width:100%;margin:0}
.rep td,.rep th{padding:3px 8px}.rep{width:auto}
</style></head><body>
%%HEAD%%<h1>Athletes</h1>
<div class="box"><b id="ft">Add an athlete</b>
<div class="f"><div><label>Race No</label><input id="race_no" inputmode="numeric"></div><div><label>Forename</label><input id="forename"></div>
<div><label>Surname</label><input id="surname"></div><div><label>Category</label><select id="category"><option></option><option>Female</option><option>Open</option></select></div>
<div><label>Club</label><input id="club"></div><div><label>Age Group</label><input id="age_group"></div><div><label>Race (event)</label><select id="race"></select></div>
<div><label>Start Time (planned hh:mm:ss)</label><input id="planned_start"></div><div><label>BTF/Pass</label><input id="btf_pass"></div><div><label>DOB</label><input id="dob" placeholder="yyyy-mm-dd"></div></div>
<button class="p" onclick="save()">Save athlete</button><button onclick="reset()">Clear</button>
<span class="m"> An existing Race No is updated, a new one is added.</span></div>
<div class="box"><b>Load from a CSV file</b>
<div class="m">First row = headings, in this format: <code>Race No, Start Time, Forename, Surname, Category, Club, Age Group, BTF/Pass, DOB, Race</code>
(same as the Athlete tab; commas or semicolons). Race must be an event type from the Events list. Use the template or "Download current" to see the format.</div>
<input type="file" id="file" accept=".csv,.txt" onchange="pick(this.files[0])">
<select id="mode"><option value="merge">Add new and update existing (keep the others)</option><option value="replace">Replace ALL athletes with this file</option></select>
<button onclick="check('import_csv')">Check file</button> <button class="p" id="apply" disabled onclick="apply()">Apply</button>
<span class="wbonly">&nbsp;|&nbsp; <button onclick="check('import_workbook')">Check workbook's Athlete tab</button></span>
&nbsp;|&nbsp; <button onclick="download('/api/athletes.csv','athletes.csv')">Download current</button>
<button onclick="download('/api/athletes_template.csv','athletes_template.csv')">Download template</button>
<div id="rep"></div></div>
<div><input id="q" placeholder="Search name, club, number..." oninput="draw()" style="width:300px"> <span id="count" class="m"></span></div>
<table id="t"></table>
<script>%%JS%%
let A=[],EV=[],CSV='',SRC='',BAD={};
async function load(){try{const d=await api('/api/athletes');A=d.athletes;EV=d.events;BAD=d.bad_race;
 $('race').innerHTML='<option></option>'+EV.map(e=>`<option>${esc(e)}</option>`).join('');draw()}catch(e){msg(e.message,1)}}
function draw(){const q=$('q').value.trim().toLowerCase();
 const rows=A.filter(a=>!q||`${a.race_no} ${a.forename} ${a.surname} ${a.club} ${a.age_group} ${a.race} ${a.category}`.toLowerCase().includes(q));
 $('count').textContent=`${rows.length} of ${A.length} athletes`+(Object.keys(BAD).length?` - unknown Race codes: ${Object.keys(BAD).join(', ')}`:'');
 $('t').innerHTML='<tr><th>No</th><th>Name</th><th>Category</th><th>Club</th><th>Age Group</th><th>Race</th><th>Start</th><th>BTF/Pass</th><th>DOB</th><th></th></tr>'+
 rows.map(a=>`<tr><td><b>${a.race_no}</b></td><td>${esc(a.forename)} ${esc(a.surname)}</td><td>${esc(a.category)}</td><td>${esc(a.club)}</td><td>${esc(a.age_group)}</td><td>${esc(a.race)}</td>
 <td>${esc(a.planned_start)}</td><td>${esc(a.btf_pass)}</td><td>${esc(a.dob)}</td><td><button onclick="edit(${a.race_no})">Edit</button><button class="d" onclick="del(${a.race_no})">Delete</button></td></tr>`).join('')}
const F=['race_no','forename','surname','category','club','age_group','race','planned_start','btf_pass','dob'];
function edit(n){const a=A.find(x=>x.race_no===n);F.forEach(f=>$(f).value=a[f]??'');$('ft').textContent='Edit athlete '+n;window.scrollTo(0,0)}
function reset(){F.forEach(f=>$(f).value='');$('ft').textContent='Add an athlete'}
async function save(){const a={};F.forEach(f=>a[f]=$(f).value);try{const d=await api('/api/athletes',{action:'save',athlete:a});A=d.athletes;BAD=d.bad_race;msg('Saved athlete '+a.race_no);reset();draw()}catch(e){msg(e.message,1)}}
async function del(n){const a=A.find(x=>x.race_no===n);if(!confirm(`Delete #${n} ${a.forename} ${a.surname}? Their times stay in the database but will show as just a number.`))return;
 try{const d=await api('/api/athletes',{action:'delete',race_no:n});A=d.athletes;msg('Deleted #'+n);draw()}catch(e){msg(e.message,1)}}
function pick(f){if(!f)return;const r=new FileReader();r.onload=()=>{CSV=r.result;SRC='import_csv';$('rep').innerHTML=`<div class="m">${esc(f.name)} loaded - press Check file.</div>`;$('apply').disabled=true};r.readAsText(f)}
function report(d){const e=d.errors||[];$('rep').innerHTML=(d.ok?'':`<div class="err"><b>${esc(d.error)}</b></div>`)+
 `<div><b>${d.rows}</b> valid rows: <b>${d.added}</b> to add, <b>${d.updated}</b> to update, ${d.unchanged} unchanged`+(d.mode==='replace'?`, <b>${d.removed}</b> to remove`:'')+
 (d.error_count?`, <span class="err"><b>${d.error_count}</b> with problems (skipped)</span>`:'')+(d.applied?' &mdash; <b class="ok">APPLIED</b>':'')+`</div>`+
 (e.length?`<table class="rep"><tr><th>Line</th><th>Race No</th><th>Problem</th></tr>${e.map(x=>`<tr><td>${x.line}</td><td>${esc(x.race_no)}</td><td>${esc(x.error)}</td></tr>`).join('')}</table>`:'')}
async function check(src){SRC=src;if(src==='import_csv'&&!CSV){msg('Choose a CSV file first',1);return}
 try{const d=await api('/api/athletes',{action:src,text:CSV,mode:$('mode').value,dry:true});report(d);$('apply').disabled=!(d.rows>0);msg('')}catch(e){if(e.data&&e.data.rows!==undefined)report(e.data);else $('rep').innerHTML='';msg(e.message,1);$('apply').disabled=true}}
async function apply(){const rep=$('mode').value==='replace';if(rep&&!confirm('Replace ALL athletes with the file? Athletes not in the file will be deleted.'))return;
 try{const d=await api('/api/athletes',{action:SRC,text:CSV,mode:$('mode').value,dry:false});report(d);$('apply').disabled=true;msg('Imported');load()}catch(e){msg(e.message,1)}}
load();
</script></body></html>"""

CHIPS_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Chips</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%.rep td,.rep th{padding:3px 8px}.rep{width:auto}</style></head><body>
%%HEAD%%<h1>Chips</h1>
<div class="m">Which chip belongs to which race number. A chip can belong to one race number, and a race number has one chip.
Changes apply to the timing within a few seconds.</div>
<div class="box" id="reader"><b>Chip reader (USB / serial)</b> <span id="rpill" class="pill">disconnected</span>
<div id="rwarn" class="warn" style="display:none"></div>
<div>Port <select id="rport" style="min-width:230px"></select> or COM number (1-20) <input id="rportn" inputmode="numeric" style="width:70px">
Speed <select id="rbaud"></select>
<button class="p" id="rconnect" onclick="rconnect()">Connect</button><button id="rdisc" onclick="rpost({action:'disconnect'})">Disconnect</button>
<button id="rfind" onclick="rpost({action:'find'})">Find the reader...</button></div>
<div id="rmsg" class="m"></div>
<div id="rwork" style="display:none;margin-top:8px">
 <label><input type="radio" name="rmode" value="assign" checked onchange="rmode(this.value)"> <b>Assign chips</b> - type a race number, then scan the chip</label> &nbsp;
 <label><input type="radio" name="rmode" value="check" onchange="rmode(this.value)"> <b>Check chips</b> - scan a chip to see its race number</label>
 <div id="rarm" style="margin-top:6px">Race No <input id="rbib" inputmode="numeric" style="width:120px;font-size:22px" placeholder="number"> <button onclick="rarm()">Wait for chip</button>
  <button onclick="rpost({action:'disarm'})">Cancel</button></div>
 <div id="rbig" style="margin:8px 0;padding:14px 18px;border-radius:10px;border:2px solid var(--box);font-size:24px;font-weight:700;min-height:62px"></div>
 <div id="rhist"></div></div>
<details style="margin-top:6px"><summary class="m">Raw data from the reader (for diagnosing)</summary><pre id="rraw" class="m" style="white-space:pre-wrap"></pre></details></div>
<div class="box"><b id="ft">Add a chip</b><br>Race No <input id="race_no" inputmode="numeric" style="width:110px"> Chip <input id="chip" placeholder="058000a7ae1e" style="width:230px">
<button class="p" onclick="save()">Save chip</button><button onclick="reset()">Clear</button>
<span class="m"> Chip ids are the letters/numbers 0-9 a-f (normally 12 characters).</span></div>
<div class="box"><b>Import from / export to a CSV file</b>
<div class="m">Two columns: first the race number, second the chip, e.g. <code>12,058000a7ae1e</code> (a heading row is optional; commas or semicolons).</div>
<input type="file" id="file" accept=".csv,.txt" onchange="pick(this.files[0])">
<select id="mode"><option value="merge">Add new and update existing (keep the others)</option><option value="replace">Replace ALL chip assignments with this file</option></select>
<button onclick="check('import_csv')">Check file</button> <button class="p" id="apply" disabled onclick="apply()">Apply</button>
<span class="wbonly">&nbsp;|&nbsp; <button onclick="check('import_workbook')">Check workbook's ChipAssignment tab</button></span>
&nbsp;|&nbsp; <button onclick="download('/api/chips.csv','chips.csv')">Export to CSV</button><div id="rep"></div></div>
<div id="gaps" class="m"></div>
<div><input id="q" placeholder="Search race number, name or chip..." oninput="draw()" style="width:320px"> <span id="count" class="m"></span></div>
<table id="t"></table>
<script>%%JS%%
let C=[],NOCHIP=[],NOCOUNT=0,CSV='',SRC='';
async function load(){try{const d=await api('/api/chips');C=d.chips;NOCHIP=d.no_chip;NOCOUNT=d.no_chip_count;draw()}catch(e){msg(e.message,1)}}
function draw(){const q=$('q').value.trim().toLowerCase();
 const rows=C.filter(r=>!q||`${r.race_no} ${r.name} ${r.chip}`.toLowerCase().includes(q));
 $('count').textContent=`${rows.length} of ${C.length} chips`;
 $('gaps').innerHTML=NOCOUNT?`${NOCOUNT} athlete(s) have no chip: ${NOCHIP.join(', ')}${NOCOUNT>NOCHIP.length?' ...':''}`:'';
 $('t').innerHTML='<tr><th>Race No</th><th>Athlete</th><th>Chip</th><th></th></tr>'+rows.map(r=>`<tr><td><b>${r.race_no}</b></td><td>${r.has_athlete?esc(r.name||'(unnamed)'):'<span class="m">no athlete with this number</span>'}</td><td><code>${esc(r.chip)}</code></td>
 <td><button onclick="edit(${r.id})">Edit</button><button class="d" onclick="del(${r.id})">Delete</button></td></tr>`).join('')}
let EID=null;
function edit(id){const r=C.find(x=>x.id===id);EID=id;$('race_no').value=r.race_no;$('chip').value=r.chip;$('ft').textContent='Edit chip for #'+r.race_no;window.scrollTo(0,0)}
function reset(){EID=null;$('race_no').value=$('chip').value='';$('ft').textContent='Add a chip'}
async function save(){try{const d=await api('/api/chips',{action:'save',id:EID,race_no:$('race_no').value,chip:$('chip').value});C=d.chips;NOCHIP=d.no_chip;NOCOUNT=d.no_chip_count;msg('Saved');reset();draw()}catch(e){msg(e.message,1)}}
async function del(id){const r=C.find(x=>x.id===id);if(!confirm(`Delete the chip for #${r.race_no} (${r.chip})? Reads from this chip will then be shown as an unknown chip.`))return;
 try{const d=await api('/api/chips',{action:'delete',id});C=d.chips;NOCHIP=d.no_chip;NOCOUNT=d.no_chip_count;msg('Deleted');draw()}catch(e){msg(e.message,1)}}
function pick(f){if(!f)return;const r=new FileReader();r.onload=()=>{CSV=r.result;SRC='import_csv';$('rep').innerHTML=`<div class="m">${esc(f.name)} loaded - press Check file.</div>`;$('apply').disabled=true};r.readAsText(f)}
function report(d){const e=d.errors||[];$('rep').innerHTML=(d.ok?'':`<div class="err"><b>${esc(d.error)}</b></div>`)+
 `<div><b>${d.rows}</b> valid rows: <b>${d.added}</b> to add, <b>${d.updated}</b> to update, ${d.unchanged} unchanged`+(d.mode==='replace'?`, <b>${d.removed}</b> to remove`:'')+
 (d.error_count?`, <span class="err"><b>${d.error_count}</b> with problems (skipped)</span>`:'')+(d.applied?' &mdash; <b class="ok">APPLIED</b>':'')+`</div>`+
 (e.length?`<table class="rep"><tr><th>Line</th><th>Race No</th><th>Problem</th></tr>${e.map(x=>`<tr><td>${x.line}</td><td>${esc(x.race_no)}</td><td>${esc(x.error)}</td></tr>`).join('')}</table>`:'')}
async function check(src){SRC=src;if(src==='import_csv'&&!CSV){msg('Choose a CSV file first',1);return}
 try{const d=await api('/api/chips',{action:src,text:CSV,mode:$('mode').value,dry:true});report(d);$('apply').disabled=!(d.rows>0);msg('')}catch(e){if(e.data&&e.data.rows!==undefined)report(e.data);else $('rep').innerHTML='';msg(e.message,1);$('apply').disabled=true}}
async function apply(){if($('mode').value==='replace'&&!confirm('Replace ALL chip assignments with the file? Chips not in the file will be deleted.'))return;
 try{const d=await api('/api/chips',{action:SRC,text:CSV,mode:$('mode').value,dry:false});report(d);$('apply').disabled=true;msg('Imported');load()}catch(e){msg(e.message,1)}}
/* ---- chip reader ---- */
let RS=null,SEENID=0,PORTSIG='';
async function rpoll(){try{RS=await api('/api/chipreader');rdraw(RS)}catch(e){}}
async function rpost(b){try{RS=await api('/api/chipreader',b);rdraw(RS);msg('')}catch(e){msg(e.message,1)}}
function rconnect(){const n=$('rportn').value.trim();rpost({action:'connect',port:n||$('rport').value,baud:$('rbaud').value})}
function rmode(m){rpost({action:'mode',mode:m})}
function rarm(){const v=$('rbib').value.trim();if(!v){msg('Type the race number first',1);return}rpost({action:'arm',bib:v}).then(()=>{$('rbib').blur()})}
$('rbib').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();rarm()}});
let ARMT=null;$('rbib').addEventListener('input',()=>{clearTimeout(ARMT);const v=$('rbib').value.trim();
 if(/^[1-9][0-9]*$/.test(v))ARMT=setTimeout(()=>rpost({action:'arm',bib:v}),250)});   // typing the number is enough: no Enter needed
function evText(e){const w=e.name?` ${esc(e.name)}`:'';
 switch(e.kind){
  case 'assigned':return [`Chip ${e.chip} assigned to #${e.bib}${w}`+(e.replaced?` (replaced chip ${e.replaced})`:'')+(e.moved_from?` (moved from #${e.moved_from})`:''),'ok'];
  case 'same':return [`Chip ${e.chip} is already assigned to #${e.bib}${w} - no change`,'ok'];
  case 'check':return [`Chip ${e.chip} belongs to  #${e.bib}${w}`,'ok'];
  case 'unassigned':return [`Chip ${e.chip} is not assigned to any race number`,'warn'];
  case 'no_number':return [`Chip ${e.chip} was read but NOT assigned - no race number is waiting. Type the race number first, then scan.`,'warn'];
  case 'conflict':return [(e.owner?`Chip ${e.chip} is already assigned to #${e.owner}${e.owner_name?' '+esc(e.owner_name):''}. `:'')+(e.bib_chip?`#${e.bib}${w} already has chip ${e.bib_chip}. `:''),'conflict'];
  default:return [esc(e.kind),'']}}
function rdraw(s){
 $('rwarn').style.display=s.available?'none':'block';
 if(!s.available)$('rwarn').innerHTML='Chip reader support needs the "pyserial" package: open a Command Prompt and run <code>pip install pyserial</code> (RunRace.bat does this for you), then restart the program.';
 const sig=JSON.stringify(s.ports)+s.saved_port+s.saved_baud;
 if(sig!==PORTSIG){PORTSIG=sig;$('rport').innerHTML=s.ports.map(p=>`<option value="${esc(p.device)}">${esc(p.device)} - ${esc(p.description)}</option>`).join('')||'<option value="">(no ports found - type its COM number)</option>';
  if(s.saved_port&&s.ports.some(p=>p.device===s.saved_port))$('rport').value=s.saved_port;
  $('rbaud').innerHTML=s.bauds.map(b=>`<option>${b}</option>`).join('');if(s.saved_baud)$('rbaud').value=s.saved_baud}
 const pill=$('rpill');pill.className='pill '+(s.status==='connected'?'connected':s.status==='searching'?'waiting':s.status==='error'?'offline':'');
 pill.textContent=s.status==='connected'?`connected: ${s.port} at ${s.baud}`:s.status;
 $('rmsg').textContent=s.message||'';const on=s.status==='connected',busy=s.status==='searching';
 $('rconnect').disabled=on||busy;$('rfind').disabled=on||busy;$('rdisc').disabled=!(on||busy);$('rwork').style.display=on?'block':'none';
 document.querySelectorAll('input[name=rmode]').forEach(r=>r.checked=r.value===s.mode);$('rarm').style.display=s.mode==='assign'?'block':'none';
 let big='',cls='';const ev=s.events,last=ev[ev.length-1];
 if(s.mode==='assign'&&s.armed&&!(last&&last.kind==='conflict'&&last.bib===s.armed.bib)){big=`Scan the chip for  #${s.armed.bib}${s.armed.name?' '+esc(s.armed.name):''} now...`+(s.armed.chip?`<div class="m" style="font-size:15px;font-weight:400">It already has chip ${s.armed.chip} - you will be asked before replacing it.</div>`:'');cls='waiting'}
 else if(last){const [t,k]=evText(last);big=t;cls=k;
  if(k==='conflict'&&s.armed)big+=`<div style="margin-top:8px"><button class="p" onclick="rpost({action:'confirm',bib:${last.bib},chip:'${last.chip}'})">Replace</button> <button onclick="rpost({action:'disarm'})">Cancel</button></div>`}
 else big=s.mode==='check'?'Scan a chip...':'Type a race number, press Enter, then scan its chip.';
 const b=$('rbig');b.innerHTML=big;b.style.borderColor={ok:'#1e9a55',warn:'#c89a00',conflict:'#c0392b',waiting:'#2a5f9e'}[cls]||'';
 $('rhist').innerHTML=ev.slice(0,-1).reverse().slice(0,8).map(e=>`<div class="m">${e.time} &nbsp; ${evText(e)[0]}</div>`).join('');
 $('rraw').textContent=(s.raw||[]).join('\n')||'(nothing received yet)';
 if(ev.length&&last.id>SEENID){if(SEENID&&['assigned','same'].includes(last.kind)){$('rbib').value='';load()}SEENID=last.id}
 if(s.mode==='assign'&&on&&!s.armed&&!$('rbib').value&&document.activeElement.tagName!=='INPUT'){ $('rbib').focus() }}
rpoll();setInterval(rpoll,700);
load();
</script></body></html>"""

RACES_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Races</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>%%CSS%%.cur{background:#1e7a46;color:#fff;border-radius:10px;padding:1px 10px;font-size:13px}.f{display:flex;gap:10px;flex-wrap:wrap;align-items:end}.f label{display:block;font-size:13px;color:var(--mut)}</style></head><body>
%%HEAD%%<h1>Races</h1>
<div class="m">One database can hold many races. The <b>current race</b> is the one the timing app, the screens and the start app use.
It can only be changed while the timing app is idle (not reading).</div>
<div id="warn"></div><table id="t"></table>
<div class="box"><b>Create a new race</b>
<div class="f"><div><label>Race name</label><input id="name" style="width:260px"></div><div><label>Date</label><input id="date" type="date"></div>
<div><label>Venue</label><input id="venue" style="width:300px"></div></div>
<div class="f" style="margin-top:8px"><div><label>Copy from</label><select id="src" onchange="srcChanged()"></select></div>
<label><input type="checkbox" id="cr" checked disabled> readers</label><label><input type="checkbox" id="ca" disabled> athletes</label><label><input type="checkbox" id="cc" disabled> chips</label></div>
<div style="margin-top:8px"><label style="display:inline"><input type="checkbox" id="mk" checked> make it the current race</label>
<button class="p" onclick="create()">Create race</button></div>
<div class="m">A new race starts empty. Copying readers is usually what you want (same equipment). Add athletes and chips on their screens, or by CSV.</div></div>
<div class="box"><b>Export / import a whole race</b>
<div class="m">Use <b>Export</b> beside a race in the list to save one file holding everything for that race: its details, athletes, chips, readers, crossings, wave starts and penalties.
Import that file on another PC (running this program with the same workbook) to carry on there.</div>
<div style="margin-top:8px"><input type="file" id="impf" accept=".json,application/json"></div>
<div style="margin-top:6px">If a race with the same name and date is already here: <select id="impx"><option value="copy">add the file as a separate copy</option><option value="replace">REPLACE it with the file's data</option></select>
<label><input type="checkbox" id="impm" checked> make it the current race</label> <button class="p" onclick="doImport()">Import race</button></div></div>
<div class="box wbonly"><button onclick="fromWb()">Create the race named in the workbook's Race Details tab</button> <span id="wbinfo" class="m"></span></div>
<script>%%JS%%
let D=null;
async function load(){try{D=await api('/api/races');draw()}catch(e){msg(e.message,1)}}
function draw(){const d=D;
 $('warn').innerHTML=(d.can_switch?'':'<div class="warn">A reading mode is running - stop it on the announcer screen before changing the race.</div>')+(d.test_active?'<div class="warn">The TEST race is active. Choosing a race switches back to a real race.</div>':'');
 $('t').innerHTML='<tr><th></th><th>Race</th><th>Date</th><th>Venue</th><th>Athletes</th><th>Readers</th><th>Chips</th><th>Reads</th><th>Starts</th><th></th><th></th></tr>'+
 d.races.map(r=>`<tr><td>${r.id===d.current?'<span class="cur">CURRENT</span>':''}</td><td><b>${esc(r.name)}</b></td><td>${esc(r.date)}</td><td>${esc(r.venue)}</td><td>${r.athletes}</td><td>${r.readers}</td><td>${r.chips}</td><td>${r.reads}</td><td>${r.starts}</td>
 <td>${r.id===d.current&&!d.test_active?'':`<button ${d.can_switch?'':'disabled'} onclick="sel(${r.id},'${esc(r.name).replace(/'/g,'')}')">Use this race</button>`}</td>
 <td><button onclick="exp(${r.id})">Export</button></td></tr>`).join('')||'<tr><td colspan=11>No races yet</td></tr>';
 $('src').innerHTML='<option value="">(nothing - start empty)</option>'+d.races.map(r=>`<option value="${r.id}">${esc(r.name)} ${esc(r.date)}</option>`).join('');
 const w=d.workbook;$('wbinfo').textContent=`Workbook: ${w.name}${w.date?' - '+w.date:''}`}
function srcChanged(){const on=!!$('src').value;['cr','ca','cc'].forEach(i=>$(i).disabled=!on)}
async function act(b){try{D=await api('/api/races',b);draw();msg(D.note||'Done',!!D.note&&D.note.startsWith('Race created, but'))}catch(e){msg(e.message,1)}}
function exp(id){const r=D.races.find(x=>x.id===id);if(!r)return;download('/api/race_export?id='+id,((r.name+'_'+r.date).replace(/[^A-Za-z0-9_-]+/g,'_')||'race')+'.race.json')}
function doImport(){const f=$('impf').files[0];if(!f){msg('Choose an export file first',1);return}
 if($('impx').value==='replace'&&!confirm('REPLACE the existing race with the data in this file? Its present athletes, chips, readers, crossings, starts and penalties will be deleted.'))return;
 const fr=new FileReader();fr.onload=()=>{let data;try{data=JSON.parse(fr.result)}catch(e){msg('That is not a race export file',1);return}
  act({action:'import',data,on_exists:$('impx').value,make_current:$('impm').checked}).then(()=>{$('impf').value=''})};
 fr.onerror=()=>msg('Could not read the file',1);fr.readAsText(f)}
function sel(id,name){if(confirm(`Make "${name}" the current race?`))act({action:'select',id})}
function create(){act({action:'create',name:$('name').value,date:$('date').value,venue:$('venue').value,copy_from:$('src').value,copy_readers:$('cr').checked,
 copy_athletes:$('ca').checked,copy_chips:$('cc').checked,make_current:$('mk').checked}).then(()=>{if(!$('msg').classList.contains('err')){$('name').value=$('venue').value=$('date').value=''}})}
function fromWb(){if(confirm("Create the race from the workbook's Race Details and make it current? Its readers, athletes and chips are copied from the workbook."))act({action:'from_workbook',make_current:true})}
load();setInterval(()=>{if(document.activeElement.tagName!=='INPUT'&&document.activeElement.tagName!=='SELECT')load()},5000);
</script></body></html>"""

ADMIN_JS += HELP_JS
for _n in ("MENU_PAGE", "EVENTS_PAGE", "READERS_PAGE", "ATHLETES_PAGE", "CHIPS_PAGE", "RACES_PAGE"):
    globals()[_n] = (globals()[_n].replace("%%CSS%%", ADMIN_CSS).replace("%%HEAD%%", ADMIN_HEAD).replace("%%JS%%", ADMIN_JS)
                     .replace("%%HELP%%", HELP[_n]).replace("%%HELPJS%%", HELP_JS))
MENU_PAGE = MENU_PAGE.replace("/*MENU*/[]", json.dumps(
    [dict(group=g, title=t, desc=d, href=h, admin=a, ext=h.startswith("/") and h.endswith(".html")) for g, t, d, h, a in MENU]))


EDIT_PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Edit results</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>
body{font-family:system-ui,Segoe UI,Arial,sans-serif;margin:0;padding:18px;background:#fff;color:#111;max-width:1000px}
input,select,button{font-size:16px;padding:6px 10px;margin:2px}button{cursor:pointer}
table{border-collapse:collapse;width:100%;margin:8px 0;font-variant-numeric:tabular-nums}
th{background:#12263f;color:#fff;text-align:left;padding:7px 9px}td{padding:6px 9px;border-bottom:1px solid #ddd}
.del td{text-decoration:line-through;color:#888}.del td:last-child{text-decoration:none}
#msg{font-weight:600;margin-left:10px}.err{color:#b00}.ok{color:#0a5}.box{border:1px solid #ccc;border-radius:8px;padding:10px;margin:12px 0}
h2{margin:16px 0 4px;font-size:19px}.m{color:#666}
@media(prefers-color-scheme:dark){body{background:#0b1220;color:#f1f5fb}td{border-color:#26364f}.box{border-color:#3a4c6b}.m{color:#9ab}
input,select,button{background:#1b2a44;color:#f1f5fb;border:1px solid #3a4c6b;border-radius:5px}}
</style></head><body>
<div style="margin-bottom:6px"><a href="/" style="font-weight:600;text-decoration:none">&larr; Menu</a></div><h1>Edit results</h1>
<div>Race no <input id="bib" type="number" min="1" style="width:100px"> <button onclick="load()">Load athlete</button>
<span id="pinbox" style="display:none">PIN <input id="pin" type="password" style="width:90px"></span><span id="msg"></span></div>
<div class="box" id="simp"><b>Import start times from a CSV file</b>
<div class="m">Two columns: Race Number, start time (hh:mm:ss) - a heading row is optional. Example line: <code>12,08:29:51</code></div>
<input type="file" id="sfile" accept=".csv,.txt" onchange="pickStarts(this.files[0])">
<select id="smode"><option value="replace">Add new and replace changed start times</option><option value="new">Add new only (keep existing start times)</option></select>
<button onclick="checkStarts()">Check file</button> <button id="sapply" disabled onclick="applyStarts()">Apply</button><div id="srep"></div></div>
<div id="out"></div>
<script>
let BIB=null,D=null;
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const $=id=>document.getElementById(id);
if(!['localhost','127.0.0.1','[::1]'].includes(location.hostname)){$('pinbox').style.display='inline'}
function msg(t,bad){$('msg').textContent=t;$('msg').className=bad?'err':'ok'}
async function api(url,body){
 const o={headers:{'Content-Type':'application/json','X-Pin':($('pin')||{}).value||''}};
 if(body){o.method='POST';o.body=JSON.stringify(body)}
 const r=await fetch(url,o);const j=await r.json();if(!j.ok)throw new Error(j.error||('Error '+r.status));return j}
async function load(){const b=parseInt($('bib').value);if(!b){msg('Enter a race number',1);return}
 try{D=await api('/api/athlete?bib='+b);BIB=b;msg('');draw()}catch(e){msg(e.message,1);$('out').innerHTML=''}}
async function act(body,ask){if(ask&&!confirm(ask))return;
 try{D=await api('/api/edit',Object.assign({bib:BIB},body));msg('Saved');draw()}catch(e){msg(e.message,1)}}
function penalty(){const a=prompt('How big is the penalty?\nEnter seconds (e.g. 30) or minutes:seconds (e.g. 1:00)');
 if(a===null||a.trim()==='')return;const why=prompt('Reason (optional)')||'';
 act({action:'add_penalty',amount:a.trim(),reason:why})}
function setStart(){act({action:'add_start',time:$('ns').value.trim()})}
function addRead(){act({action:'add_read',point:$('np').value,time:$('nt').value.trim()})}
function draw(){const d=D,opts=(sel)=>d.allpoints.map(p=>`<option ${p===sel?'selected':''}>${esc(p)}</option>`).join('');
 let h=`<h2>${d.bib} ${esc(d.name)}</h2><div class="m">${esc([d.cat,d.club,d.race].filter(Boolean).join(' · '))}
 &nbsp;|&nbsp; points for this event: ${d.points.map(esc).join(' → ')}</div>`;
 h+=`<h2>Start time</h2>`;
 if(d.mat_start){h+=`<div class="m">This event starts when the athlete crosses the start mat - nothing to set here.</div>`}
 else{h+=(d.start_warning?`<div style="background:#fff3cd;border:1px solid #c89a00;border-radius:8px;padding:8px 12px;margin:6px 0"><b>&#9888; Warning:</b> ${esc(d.start_warning)}</div>`:'')+`<table><tr><th>Start time</th><th>Source</th><th>Status</th><th></th></tr>`;
  d.starts.forEach(s=>{h+=`<tr class="${s.deleted||s.ignored?'del':''}"><td>${s.txt}</td><td>${esc(s.source)}${s.station?' ('+esc(s.station)+')':''}</td><td>${s.deleted?'replaced / deleted':s.ignored?'<b>IGNORED</b> - earlier duplicate; the later start is used':'<b>current</b>'}</td><td>`+(s.deleted?
   `<button onclick="act({action:'restore_start',id:${s.id}})">Restore</button>`:
   `<button onclick="act({action:'delete_start',id:${s.id}},'Delete this start time? The athlete will have no start time.')">Delete</button>`)+`</td></tr>`});
  if(!d.starts.length)h+=`<tr><td colspan=4><b>NOT STARTED</b> - no start time recorded</td></tr>`;
  h+=`</table><div class="box">Add a start time (replaces the current one): <input id="ns" placeholder="hh:mm:ss.cc" style="width:140px"><button onclick="setStart()">Add start time</button>
  <div class="m">Reads kept as "not counted" (no start / before start) can be restored below once the start is right.</div></div>`}
 h+=`<h2>Times</h2><table><tr><th>Point</th><th>Time of day</th><th>Since start</th><th>Source</th><th></th></tr>`;
 d.reads.forEach(r=>{h+=`<tr class="${r.deleted?'del':''}"><td>${esc(r.point)}</td><td>${r.tod}</td><td>${r.elapsed||'--'}</td>
 <td>${r.source}${r.note?' ('+esc(r.note)+')':''}</td><td>`+(r.deleted?
 `<button onclick="act({action:'restore_read',id:${r.id}})">Restore</button>`:
 `<button onclick="act({action:'delete_read',id:${r.id}},'Delete this time?')">Delete</button>
  <select id="rl${r.id}">${opts(r.point)}</select><button onclick="act({action:'relabel',id:${r.id},point:$('rl${r.id}').value})">Change point</button>`)+`</td></tr>`});
 if(!d.reads.length)h+=`<tr><td colspan=5>No times recorded yet</td></tr>`;
 h+=`</table><div class="box"><b>Add a missed time</b><br><select id="np">${opts(d.points[0])}</select>
 time of day <input id="nt" placeholder="hh:mm:ss.cc" style="width:140px"><button onclick="addRead()">Add time</button></div>`;
 h+=`<h2>Penalties</h2><table><tr><th>Penalty</th><th>Reason</th><th></th></tr>`;
 d.penalties.forEach(p=>{h+=`<tr class="${p.deleted?'del':''}"><td>+${p.txt}</td><td>${esc(p.reason)}</td><td>`+(p.deleted?
 `<button onclick="act({action:'restore_penalty',id:${p.id}})">Restore</button>`:
 `<button onclick="act({action:'delete_penalty',id:${p.id}},'Remove this penalty?')">Remove</button>`)+`</td></tr>`});
 if(!d.penalties.length)h+=`<tr><td colspan=3>No penalties</td></tr>`;
 h+=`</table><button onclick="penalty()">Add penalty…</button>`;$('out').innerHTML=h}
let SCSV='';
function pickStarts(f){if(!f)return;const r=new FileReader();r.onload=()=>{SCSV=r.result;$('srep').innerHTML='<div class="m">'+esc(f.name)+' loaded - press Check file.</div>';$('sapply').disabled=true};r.readAsText(f)}
function sreport(d){const x=d.errors||[],nothing=d.rows>0&&d.added+d.replaced===0;let why='';
 if(!d.applied){
  if(d.rows===0)why='No valid rows to import'+(d.error_count?' - see the problems below.':'.');
  else if(nothing&&d.kept)why=`Nothing to apply: ${d.kept} athlete(s) already have a different start time. To overwrite them, choose "Add new and replace changed start times" above and press Check file again.`;
  else if(nothing)why='Nothing to apply: every start time in this file is already in the database.'}
 $('srep').innerHTML=`<div><b>${d.rows}</b> valid rows: <b>${d.added}</b> to add, <b>${d.replaced}</b> to replace, ${d.unchanged} unchanged`+
 (d.kept?`, ${d.kept} existing kept`:'')+(d.error_count?`, <span class="err"><b>${d.error_count}</b> with problems (skipped)</span>`:'')+(d.applied?' &mdash; <b class="ok">APPLIED</b>':'')+'</div>'+
 (why?`<div class="err"><b>${esc(why)}</b></div>`:'')+
 ((d.diff||[]).length?'<div class="m">Existing start times that differ from the file:</div><table><tr><th>Race No</th><th>Athlete</th><th>In the database</th><th>In the file</th></tr>'+
  d.diff.map(r=>`<tr><td>${r.race_no}</td><td>${esc(r.name)}</td><td>${r.existing}</td><td>${r.new}</td></tr>`).join('')+'</table>':'')+
 (x.length?'<table><tr><th>Line</th><th>Race No</th><th>Problem</th></tr>'+x.map(r=>`<tr><td>${r.line}</td><td>${esc(r.race_no)}</td><td>${esc(r.error)}</td></tr>`).join('')+'</table>':'')}
async function checkStarts(){if(!SCSV){msg('Choose a CSV file first',1);return}
 try{const d=await api('/api/starts',{action:'import',text:SCSV,mode:$('smode').value,dry:true});sreport(d);$('sapply').disabled=!(d.added+d.replaced>0);msg('')}catch(e){msg(e.message,1);$('sapply').disabled=true}}
async function applyStarts(){try{const d=await api('/api/starts',{action:'import',text:SCSV,mode:$('smode').value,dry:false});sreport(d);$('sapply').disabled=true;msg('Start times imported');if(BIB)load()}catch(e){msg(e.message,1)}}
fetch('/api/info').then(r=>r.json()).then(d=>{if(d.test){const b=document.createElement('div');b.style.cssText='background:#a33;color:#fff;padding:8px 12px;border-radius:8px;margin:8px 0';
 b.textContent='TEST RACE is active - changes made on this screen apply to the test race, not your real race';document.body.insertBefore(b,document.body.firstChild)}}).catch(()=>{});
$('bib').addEventListener('keydown',e=>{if(e.key==='Enter')load()});
</script></body></html>"""


# ---------------------------------------------------------------- main
def config_loop(race):
    """Pick up wave starts (every 2s) and edits to athletes / readers (every 6s) made from any screen or PC."""
    n = 0
    while True:
        time.sleep(2); n += 1
        try:
            race.refresh_starts()
            if n % 3 == 0: race.refresh_config()
        except Exception as e: print("! Could not refresh from the database:", repr(e))


def reader_manager(race, over):
    """One connection thread per reader on the Readers list: new readers connect, removed ones disconnect."""
    active = {}
    while True:
        for ip in (list(race.readers) if race.mode == "online" else []):
            t = active.get(ip)
            if t is None or not t.is_alive():
                host, _, port = over.get(ip, ip).partition(":")
                port = int(port or race.reader_ports.get(ip) or DEFAULT_PORT)
                t = threading.Thread(target=reader_thread, args=(race, ip, host, port), daemon=True)
                t.start(); active[ip] = t
        time.sleep(3)


# ---- Help tabs for the pages that have their own look: announcer, edit results, results pages
PAGE = (PAGE.replace(".flash{animation:fl .9s}",
        "#helpbox{margin:10px 18px;padding:12px 20px;background:var(--card);border-radius:10px;line-height:1.45;max-height:70vh;overflow:auto}"
        "#helpbox h3{margin:14px 0 4px;color:var(--acc)}#helpbox h3:first-child{margin-top:0}#helpbox p{margin:4px 0}#helpbox ul{margin:4px 0 4px 20px;padding:0}"
        "#helpbox code,#helpbox pre{background:#0b1220;border:1px solid #3a4c6b;border-radius:4px;padding:1px 5px}#helpbox pre{padding:8px 10px;overflow-x:auto}\n"
        ".flash{animation:fl .9s}", 1)
        .replace('<div id="bar"><a href="/" style="color:#8dc3ff;font-weight:600;text-decoration:none">&larr; Menu</a>',
                 '<div id="bar"><a href="/" style="color:#8dc3ff;font-weight:600;text-decoration:none">&larr; Menu</a><button id="helptab" onclick="helpToggle()">Help</button>', 1)
        .replace('<div id="testbanner">', '<div id="helpbox" style="display:none">%%HELP%%</div>\n<div id="testbanner">', 1)
        .replace("const L=document.getElementById('latest'),list=", "%%HELPJS%%\nconst L=document.getElementById('latest'),list=", 1)
        .replace("%%HELP%%", HELP["PAGE"]).replace("%%HELPJS%%", HELP_JS))
EDIT_PAGE = (EDIT_PAGE.replace("h2{margin:16px 0 4px;font-size:19px}.m{color:#666}",
        "h2{margin:16px 0 4px;font-size:19px}.m{color:#666}\n#helptab{font-weight:600;text-decoration:none;border:1px solid #888;border-radius:8px;padding:3px 14px}#helptab.on{background:#0b5cad;color:#fff;border-color:#0b5cad}\n"
        "#helpbox{line-height:1.45}#helpbox h3{margin:14px 0 4px;font-size:17px}#helpbox h3:first-child{margin-top:0}#helpbox p{margin:4px 0}#helpbox ul{margin:4px 0 4px 20px;padding:0}"
        "#helpbox code,#helpbox pre{background:rgba(128,128,128,.18);border-radius:4px;padding:1px 5px}#helpbox pre{padding:8px 10px;overflow-x:auto}", 1)
        .replace('<div style="margin-bottom:6px"><a href="/" style="font-weight:600;text-decoration:none">&larr; Menu</a></div>',
                 '<div style="margin-bottom:6px;display:flex;gap:18px;align-items:center"><a href="/" style="font-weight:600;text-decoration:none">&larr; Menu</a>'
                 '<a href="#help" id="helptab" onclick="return helpToggle()">Help</a></div>\n<div id="helpbox" class="box" style="display:none">%%HELP%%</div>', 1)
        .replace("let BIB=null,D=null;", "%%HELPJS%%\nlet BIB=null,D=null;", 1)
        .replace("%%HELP%%", HELP["EDIT_PAGE"]).replace("%%HELPJS%%", HELP_JS))
CSS += "details.hp{border:1px solid #999;border-radius:8px;padding:6px 14px;margin:10px 0}details.hp summary{cursor:pointer}details.hp h3{margin:8px 0 2px}details.hp code{background:rgba(128,128,128,.18);padding:1px 4px;border-radius:4px}\n"


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--xlsx", help="OPTIONAL old race workbook: imported into the database once (event types, athletes, readers, chips, "
                                  "test data), then not read again")
    p.add_argument("--reimport-workbook", action="store_true", help="import the workbook again (replaces the workbook race's event types and the test data)")
    p.add_argument("--check-db", action="store_true", help="test the database connection, list the races in it, exit")
    p.add_argument("--import-starts", action="store_true",
                   help="copy the workbook's old StartTime tab into the wave_starts table (skips those already there)")
    p.add_argument("--add-events-tab", action="store_true",
                   help="no longer needed - event types are edited on the Events screen")
    p.add_argument("--db", help="SQLite database file (default: race_results.db in the program folder)")
    p.add_argument("--mysql", help="use MySQL instead: user:password@host:port/database")
    p.add_argument("--use-planned-starts", action="store_true",
                   help="athletes with no recorded start fall back to the Athlete tab Start Time (default: reads are held)")
    p.add_argument("--fresh", action="store_true", help="empty the results database before starting")
    p.add_argument("--test-files", action="append", default=[],
                   help="IP=file for test mode (default: the three TAGDATAGRAYS2026 files in the program folder)")
    p.add_argument("--admin-pin", help="allow /edit from other PCs when they enter this PIN")
    p.add_argument("--http-port", type=int, default=8080)
    p.add_argument("--debounce", type=float, default=20.0,
                   help="seconds: reads of one chip at one reader closer than this = one crossing")
    p.add_argument("--reader-map", action="append", default=[],
                   help="IP=host:port to override where a reader is reached (testing)")
    p.add_argument("--replay", action="append", default=[], help="IP=file  (repeatable)")
    p.add_argument("--mock-reader"); p.add_argument("--mock-port", type=int, default=10000)
    p.add_argument("--html", help="event results page (default: results/overall.html in the program folder)")
    p.add_argument("--age-html", help="age group results page (default: results/agegroup.html in the program folder)")
    p.add_argument("--age-gender-html", help="age group (gender) results page (default: results/agegroup_gender.html in the program folder)")
    p.add_argument("--html-every", type=int, default=60, help="seconds between results page updates")
    p.add_argument("--slow-transition", type=float, default=120.0,
                   help="seconds: transitions longer than this get a light-hearted comment from the voice")
    p.add_argument("--speed", type=float, default=1.0)
    a = p.parse_args()
    a.test_files = dict(x.split("=", 1) for x in a.test_files)
    if a.mock_reader:
        print(f"Mock reader streaming {a.mock_reader} on port {a.mock_port}")
        return mock_reader(a.mock_reader, a.mock_port, a.speed)
    if a.check_db:
        a.db = a.db or os.path.join(os.path.dirname(os.path.abspath(a.xlsx)) if a.xlsx else os.getcwd(), "race_results.db")
        st = Store(a)
        probe = st.find_or_create("__connection test__", "", "", "")      # prove we can write, then tidy up
        st.q("DELETE FROM races WHERE id=?", (probe,))
        print(f"Database OK: {st.where}")
        rs = st.races()
        print(f"{len(rs)} race(s) in the database:" if rs else "No races yet.")
        for r in rs:
            print(f"  race_id {r['id']}: {r['name']}  {pretty_date(r['date'])}  [{r['reads']} reads, "
                  f"{r['starts']} wave starts, {r['penalties']} penalties]")
        return
    if a.add_events_tab:
        return print("No longer needed: event types are stored in the database and edited on the Events screen (menu > Events).")
    folder = os.path.dirname(os.path.abspath(a.xlsx)) if a.xlsx else os.getcwd()
    a.folder = folder
    a.db = resolve_db_path(a.db) or os.path.join(folder, "race_results.db")
    a.html = a.html or os.path.join(folder, "results", "overall.html")
    a.age_html = a.age_html or os.path.join(folder, "results", "agegroup.html")
    a.agegender_html = a.age_gender_html or os.path.join(folder, "results", "agegroup_gender.html")
    race = Race(a)
    if a.fresh:
        race.store.clear(); print("This race's reads and penalties were emptied (--fresh).")
    if a.import_starts:
        try: race.import_starts()
        except ValueError as e: sys.exit(str(e))
    race.recent.extend(race.rows()[-60:])
    n = len(race.store.reads())
    print(f"{len(race.chips)} chips, {len(race.athletes)} athletes, {len(race.starts)} start times, "
          f"readers: {race.readers}")
    print(f"Race: {race.title}  (race_id {race.store.rid})")
    print(f"Database: {race.store.where}  ({n} crossings already stored, {len(race.starts)} wave start times)")
    threading.Thread(target=config_loop, args=(race,), daemon=True).start()
    try:
        srv = ThreadingHTTPServer(("0.0.0.0", a.http_port), make_handler(race))
    except OSError as e:
        sys.exit(f"Cannot start the web server on port {a.http_port}: {e}\n"
                 "Is the timing app already running in another window? Close that one first (or use --http-port 8090).")
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    print(f"Menu: http://localhost:{a.http_port}   Announcer: http://localhost:{a.http_port}/announcer")
    print(f"Results pages: {a.html}, {a.age_html}  and  {a.agegender_html}")
    threading.Thread(target=reader_manager, args=(race, dict(m.split("=", 1) for m in a.reader_map)), daemon=True).start()
    if a.replay:                                  # scripted use: start test mode straight away with these files
        race.start_mode("test", paths=[tuple(x.split("=", 1)) for x in a.replay], speed=a.speed)
    else:
        print("Nothing is being read yet - open the announcer screen and choose Test, Online or Offline mode.")
    next_html = 0
    try:
        while True:
            time.sleep(0.5)
            if race.force_html or time.time() >= next_html:
                race.force_html = False
                write_pages(race); next_html = time.time() + a.html_every
    except KeyboardInterrupt:
        write_pages(race); print("Results pages written. Stopped.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Race start app - stand-alone, no database.

Type a race number in the browser screen and press Enter.  The PC's clock time is saved to a CSV file:

    101,09:00:03
    57,09:00:05

(first column = race number as entered, second column = start time hh:mm:ss, no heading row)

  python start_app.py                      -> writes start_times.csv next to this script
  python start_app.py my_race.csv          -> choose another file
  python start_app.py --title "Grays Triathlon 2026"
  python start_app.py --lan                -> let a tablet / other PC on the network use the start screen
  python start_app.py --port 8081 --no-browser

Needs only Python 3 (nothing to install).  This PC's clock should be correct - it is the start time.
Tip: don't keep the CSV open in Excel while recording (Windows locks it); the app copes and retries, but open a copy.
"""
import argparse, csv, datetime as dt, json, os, threading, time, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))


class StartApp:
    def __init__(self, path, title):
        self.path, self.title = path, title
        self.lock = threading.RLock()
        self.entries, self.uid = [], 0          # active starts, in the order they were taken
        self.dirty, self.last_err = False, ""   # dirty = changes not yet written to the CSV
        try:
            with open(path, newline="") as f:
                for row in csv.reader(f):
                    if len(row) >= 2 and row[0].strip():
                        self.add(row[0].strip(), row[1].strip())
        except OSError:
            pass

    def add(self, bib, t):
        self.uid += 1
        e = dict(uid=self.uid, bib=bib, time=t)
        self.entries.append(e)
        return e

    def flush(self):
        """Write the whole list to the CSV (small file, so simply rewrite it; temp file + replace = never half-written)."""
        with self.lock:
            if not self.dirty:
                return
            tmp = self.path + ".tmp"
            try:
                with open(tmp, "w", newline="") as f:
                    w = csv.writer(f)
                    for e in self.entries:
                        w.writerow([e["bib"], e["time"]])
                    f.flush(); os.fsync(f.fileno())
                os.replace(tmp, self.path)
                self.dirty, self.last_err = False, ""
            except OSError as ex:
                self.last_err = str(ex)[:200]

    def start(self, bib, force, stamp):
        with self.lock:
            old = next((e for e in reversed(self.entries) if e["bib"] == bib), None)
            if old and not force:
                return dict(ok=False, duplicate=True, bib=bib, existing=old["time"])
            e = self.add(bib, stamp)
            self.dirty = True
            self.flush()
            return dict(ok=True, bib=bib, time=e["time"], saved=not self.dirty)

    def undo(self, uid):
        with self.lock:
            e = next((x for x in self.entries if x["uid"] == uid), None)
            if not e:
                raise ValueError("That start is not in the list any more")
            self.entries.remove(e)
            self.dirty = True
            self.flush()

    def archive_current(self):
        """Archive the current batch and start a fresh CSV, without racing CSV writes."""
        with self.lock:
            # Make sure every accepted start is safely in the file before rotating it.
            self.flush()
            if self.dirty:
                raise OSError(self.last_err or "The current CSV could not be saved")

            folder, filename = os.path.split(self.path)
            stem, ext = os.path.splitext(filename)
            if not ext:
                ext = ".csv"
            n = 1
            while True:
                archive = os.path.join(folder, f"{stem}_{n}{ext}")
                if not os.path.exists(archive):
                    break
                n += 1

            # Prepare the new empty file before moving the current one.
            fresh = self.path + ".new"
            try:
                with open(fresh, "w", newline=""):
                    pass
                os.replace(self.path, archive)
                try:
                    os.replace(fresh, self.path)
                except OSError:
                    # If creating the new active file fails, put the original back.
                    os.replace(archive, self.path)
                    raise
            finally:
                try:
                    if os.path.exists(fresh):
                        os.remove(fresh)
                except OSError:
                    pass

            count = len(self.entries)
            self.entries.clear()
            self.uid = 0
            self.dirty, self.last_err = False, ""
            return dict(ok=True, archive=os.path.basename(archive), count=count)

    def retry_loop(self):
        while True:
            time.sleep(5)
            self.flush()

    def state(self):
        with self.lock:
            n = dt.datetime.now()
            return dict(title=self.title, file=self.path, count=len(self.entries), unsaved=self.dirty, err=self.last_err,
                        sod=n.hour * 3600 + n.minute * 60 + n.second + n.microsecond / 1e6,
                        starts=[dict(uid=e["uid"], bib=e["bib"], time=e["time"], dup=False) for e in reversed(self.entries)][:300])


PAGE = r"""<!doctype html><html><head><meta charset="utf-8"><title>Race start</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><style>
:root{--bg:#0b1220;--card:#152238;--fg:#f4f7fb;--mut:#8da2c0;--acc:#ffd23f;--ok:#2ecc71;--bad:#ff6b6b}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:system-ui,Segoe UI,Arial,sans-serif}
#top{display:flex;justify-content:space-between;align-items:baseline;padding:10px 22px;border-bottom:1px solid #22324d;flex-wrap:wrap;gap:8px}
#race{font-size:26px;font-weight:700}#clock{font-size:34px;font-variant-numeric:tabular-nums;color:var(--acc)}
#warn{display:none;background:#7a2a2a;padding:8px 22px;font-weight:600}
#entry{padding:22px;display:flex;gap:14px;align-items:center;flex-wrap:wrap}
#bib{font-size:64px;width:min(100%,420px);padding:6px 18px;border-radius:12px;border:3px solid #3a4c6b;background:#10192b;color:var(--fg)}
#bib:focus{outline:none;border-color:var(--acc)}#go{font-size:30px;padding:16px 30px;border-radius:12px;border:0;background:var(--acc);color:#111;font-weight:700;cursor:pointer}
#save{font-size:22px;padding:16px 22px;border-radius:12px;border:1px solid #58708f;background:#263b59;color:var(--fg);font-weight:700;cursor:pointer}
#save:disabled{opacity:.55;cursor:wait}
label{font-size:22px;color:var(--mut)}
#msg{margin:0 22px;padding:16px 24px;border-radius:12px;font-size:34px;font-weight:700;min-height:74px;background:var(--card)}
#msg.ok{border-left:14px solid var(--ok)}#msg.err{border-left:14px solid var(--bad);color:var(--bad)}
#msg small{display:block;font-size:20px;font-weight:400;color:var(--mut)}
#list{margin:18px 22px 40px}.row{display:grid;grid-template-columns:150px 110px 1fr 90px;gap:10px;align-items:center;padding:9px 12px;
 border-bottom:1px solid #22324d;font-size:22px;font-variant-numeric:tabular-nums}.row .b{font-weight:800;color:var(--acc)}
.row .sv{color:var(--ok)}.row .pend{color:#f0b35a}.row button{font-size:15px;padding:5px 10px;border-radius:6px;border:1px solid #3a4c6b;background:#1b2a44;color:var(--fg);cursor:pointer}
h3{margin:0 22px;color:var(--mut);font-weight:500}
</style></head><body>
<div id="top"><div><div id="race">Race start</div><div id="sub" style="color:var(--mut)"></div></div><div id="clock">--:--:--</div></div>
<div id="warn"></div>
<div id="entry"><label for="bib">Race number</label><input id="bib" inputmode="numeric" autocomplete="off" autofocus>
<button id="go">START (Enter)</button>
<button id="save" type="button">Save current times</button></div>
<div id="msg">Type a race number and press Enter.</div>
<h3 id="cnt"></h3><div id="list"></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
function say(cls,html){const m=$('msg');m.className=cls;m.innerHTML=html}
async function post(url,body){const r=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});return r.json()}
let busy=false,sod=null,t0=0;
const hms=s=>{s=Math.floor(s)%86400;const p=n=>String(n).padStart(2,'0');return p(s/3600|0)+':'+p((s%3600)/60|0)+':'+p(s%60)};
async function go(force){const v=$('bib').value.trim();if(!v||busy)return;
 if(!/^\d+$/.test(v)){say('err','Race numbers are digits only');return}
 busy=true;try{const d=await post('/api/start',{bib:v,force:!!force});
  if(d.duplicate){if(confirm(`#${d.bib} was already started at ${d.existing}.\nStart again now?`)){busy=false;return go(true)}
   say('err',`#${d.bib} already started at ${d.existing} - not changed`)}
  else if(!d.ok){say('err',esc(d.error||'Error'))}
  else{say('ok',`#${esc(d.bib)} started at ${d.time}<small>${d.saved?'saved to the CSV file':'kept on this PC - will be written to the CSV as soon as the file is free'}</small>`);$('bib').value=''}
 }catch(e){say('err','Could not reach the start app: '+e)}
 busy=false;$('bib').focus();load()}
async function undo(uid){if(!confirm('Remove this start?'))return;const d=await post('/api/undo',{uid});if(!d.ok)say('err',esc(d.error));load();$('bib').focus()}
async function saveCurrent(){
 if(busy)return;
 const countText=$('cnt').textContent||'current times';
 if(!confirm(`Save and archive ${countText}? The screen will then be cleared for the next batch.`))return;
 const b=$('save');b.disabled=true;
 try{
  const d=await post('/api/save-current',{});
  if(!d.ok)say('err',esc(d.error||'Could not archive the times'));
  else say('ok',`Current times saved as ${esc(d.archive)}<small>${d.count} start(s) archived. Ready for the next batch.</small>`);
  await load();
 }catch(e){say('err','Could not archive the current times: '+e)}
 b.disabled=false;$('bib').focus();
}
async function load(){try{const d=await (await fetch('/api/state')).json();
 sod=d.sod;t0=performance.now();
 $('race').textContent=d.title;$('sub').textContent='Saving to '+d.file;
 const w=$('warn');if(d.unsaved){w.style.display='block';w.textContent='Cannot write to the CSV file (is it open in Excel?) - starts are kept on this PC and will be saved automatically'+(d.err?` (${d.err})`:'')}else w.style.display='none';
 $('cnt').textContent=d.count+' started';
 $('list').innerHTML=d.starts.map(s=>`<div class="row"><span>${s.time}</span><span class="b">${esc(s.bib)}</span><span class="${d.unsaved?'pend':'sv'}">${d.unsaved?'waiting to save':'saved'}</span><button onclick="undo(${s.uid})">Undo</button></div>`).join('')}catch(e){}}
$('bib').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();go(false)}});
$('go').onclick=()=>go(false);
$('save').onclick=saveCurrent;
setInterval(()=>{if(sod!==null)$('clock').textContent=hms(sod+(performance.now()-t0)/1000)},200);setInterval(load,1500);load();
document.addEventListener('click',e=>{if(e.target.tagName!=='BUTTON')$('bib').focus()});
</script></body></html>"""


def make_handler(app):
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a): pass

        def send(self, body, ctype="application/json"):
            body = body if isinstance(body, bytes) else body.encode()
            self.send_response(200); self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body))); self.end_headers(); self.wfile.write(body)

        def do_GET(self):
            if self.path.startswith("/api/state"): self.send(json.dumps(app.state()))
            else: self.send(PAGE, "text/html; charset=utf-8")

        def do_POST(self):
            stamp = dt.datetime.now().strftime("%H:%M:%S")      # the instant the Enter key reached us
            try:
                d = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
                if self.path == "/api/start":
                    bib = str(d.get("bib", "")).strip()
                    if not bib.isdigit(): raise ValueError("Race numbers are digits only")
                    self.send(json.dumps(app.start(str(int(bib)), bool(d.get("force")), stamp)))
                elif self.path == "/api/undo":
                    app.undo(int(d["uid"])); self.send(json.dumps(dict(ok=True)))
                elif self.path == "/api/save-current":
                    self.send(json.dumps(app.archive_current()))
                else:
                    self.send(json.dumps(dict(ok=False, error="Not found")))
            except (ValueError, KeyError, TypeError, OSError) as e:
                self.send(json.dumps(dict(ok=False, error=str(e) or "Bad request")))
    return H


def main():
    p = argparse.ArgumentParser(description="Race start app (writes race number + start time to a CSV)")
    p.add_argument("csv", nargs="?", default=os.path.join(HERE, "start_times.csv"), help="CSV file to write (default: start_times.csv beside this script)")
    p.add_argument("--title", default="Race start", help="heading shown on the screen")
    p.add_argument("--port", type=int, default=8081)
    p.add_argument("--lan", action="store_true", help="let tablets/other PCs on the network use this start screen")
    p.add_argument("--no-browser", action="store_true")
    a = p.parse_args()

    app = StartApp(os.path.abspath(a.csv), a.title)
    threading.Thread(target=app.retry_loop, daemon=True).start()
    srv = ThreadingHTTPServer(("0.0.0.0" if a.lan else "127.0.0.1", a.port), make_handler(app))
    url = f"http://localhost:{a.port}"
    print(f"Saving to: {app.path}\nStart screen: {url}" + ("   (also reachable from other devices on this network)" if a.lan else ""))
    print(f"{len(app.entries)} already in the file.  Ctrl+C to stop.")
    if not a.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try: srv.serve_forever()
    except KeyboardInterrupt: print("Stopped.")


if __name__ == "__main__":
    main()

import json, os, sys, ctypes, threading, queue, winreg, tkinter as tk
from ctypes import wintypes
from tkinter import messagebox
from datetime import date, datetime, timedelta

APPDIR = os.path.join(os.environ.get("APPDATA", "."), "EisenhowerNotes")
DATA = os.path.join(APPDIR, "tasks.json")
ARCHIVE = os.path.join(APPDIR, "archive.json")
CONFIG = os.path.join(APPDIR, "config.json")   # {"autostart": true/false, "todo_client_id": "..."}
SOON_DAYS = 2          # Frist in <= 2 Tagen -> automatisch dringend
FOCUS_MIN, BREAK_MIN = 25, 5
QUADS = [
    ("Sofort erledigen", "#ff8a80"),
    ("Einplanen", "#fff176"),
    ("Abgeben / kurz erledigen", "#81d4fa"),
    ("Wenn der Rest erledigt ist", "#c5e1a5"),
]
# iPhone-Erinnerungen über Microsoft To Do (Liste im Outlook-Konto); nur aktiv mit "todo_client_id" in config.json
TODO_LIST = "Sofort"       # Name der Liste in der Erinnerungen-App
TODO_SYNC_SEC = 60         # Abgleich jede Minute
TODO_SCOPES = ["Tasks.ReadWrite"]
TODO_CACHE = os.path.join(APPDIR, "msal_cache.bin")
PENDING = os.path.join(APPDIR, "todo_pending.json")   # am PC erledigt, noch nicht an Microsoft gemeldet
GRAPH = "https://graph.microsoft.com/v1.0"
PHONE = "☎ "
# ---------- Daten ----------
DEFEKT = []    # Sicherungen beschädigter Dateien, die die App noch melden muss

def load(path):
    """Beschädigte Dateien werden beiseitegelegt, damit das nächste Speichern sie nicht überschreibt."""
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return data
    except FileNotFoundError:
        return []
    except ValueError:
        pass
    backup = f"{path}.defekt-{datetime.now():%Y%m%d-%H%M%S}"
    os.replace(path, backup)
    DEFEKT.append(backup)
    return []

def save(path, data):
    os.makedirs(APPDIR, exist_ok=True)
    tmp = path + ".tmp"                # erst vollständig schreiben, dann tauschen: Absturz lässt die alte Datei heil
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        f.flush(); os.fsync(f.fileno())
    os.replace(tmp, path)

def load_config():
    """Fehlt die Datei: {}. Unlesbar: None, damit sie nicht überschrieben wird."""
    try:
        with open(CONFIG, encoding="utf-8-sig") as f:
            cfg = json.load(f)
        return cfg if isinstance(cfg, dict) else None
    except FileNotFoundError:
        return {}
    except ValueError:
        return None

def parse(d):
    for fmt in ("%d.%m.%Y", "%d.%m.%y"):   # vier- oder zweistellige Jahreszahl
        try: return datetime.strptime(d, fmt).date()
        except ValueError: pass
    raise ValueError(d)

def frist_date(t):
    return parse(t["frist"]) if t.get("frist") else None

def quadrant(t):
    if t.get("schnell"):          # 2-Minuten-Regel: sofort erledigen
        return 0
    dringend = t["dringend"]
    d = frist_date(t)
    if d and (d - date.today()).days <= SOON_DAYS:
        dringend = True
    if t["wichtig"] and dringend: return 0
    if t["wichtig"]: return 1
    if dringend: return 2
    return 3

def todo_date(due):
    """'2026-12-03' -> '03.12.2026'"""
    return datetime.strptime(due, "%Y-%m-%d").strftime("%d.%m.%Y") if due else ""

def merge_todo(tasks, remote, pending):
    """Gleicht lokale Aufgaben mit den offenen Einträgen der To-Do-Liste ab.
    remote: [{"id", "title", "due"}]; pending: am PC erledigte IDs, die Microsoft noch als offen führt.
    Rückgabe: (neue Aufgaben, entfernte Aufgaben, neue pending-Liste, geändert?)"""
    by_id = {r["id"]: r for r in remote}
    pending = [p for p in pending if p in by_id]       # nicht mehr offen -> Meldung angekommen
    out, removed, changed = [], [], False
    for t in tasks:
        tid = t.get("todo_id")
        if not tid:
            out.append(t); continue
        r = by_id.get(tid)
        if r is None:                                    # am iPhone erledigt oder gelöscht
            removed.append(t); changed = True; continue
        if r["title"] != t.get("todo_text"):             # am iPhone umbenannt
            t = {**t, "text": r["title"], "todo_text": r["title"]}; changed = True
        if r["due"] != t.get("todo_due"):                # Fälligkeit am iPhone geändert
            t = {**t, "frist": todo_date(r["due"]), "todo_due": r["due"]}; changed = True
        out.append(t)
    known = {t.get("todo_id") for t in out} | {t.get("todo_id") for t in removed}
    for r in remote:
        if r["id"] in known or r["id"] in pending:
            continue
        out.append({"text": r["title"], "wichtig": True, "dringend": True,
                    "frist": todo_date(r["due"]), "schnell": False,
                    "todo_id": r["id"], "todo_text": r["title"], "todo_due": r["due"]})
        changed = True
    return out, removed, pending, changed

class TodoSync:
    """Hintergrund-Thread: holt die Liste von Microsoft und meldet Erledigtes zurück.
    Spricht mit der Oberfläche nur über die Queue."""
    def __init__(self, q, client_id):
        self.client_id = client_id
        self.q, self.out, self.wake = q, queue.Queue(), threading.Event()
        self.list_id, self.warned, self.login_failed = None, set(), False

    def warn(self, key, text):
        if key not in self.warned:
            self.warned.add(key); self.q.put(("notify", text))

    def run(self):
        try:
            import msal, requests
        except ImportError:
            self.warn("msal", "Für den iPhone-Abgleich fehlt ein Zusatzpaket.\n"
                              "Einmal in der Eingabeaufforderung ausführen:\n\n   py -m pip install msal\n\n"
                              "Danach die App neu starten.")
            return
        self.http = requests
        self.cache = msal.SerializableTokenCache()
        if os.path.exists(TODO_CACHE):
            with open(TODO_CACHE, encoding="utf-8") as f:
                self.cache.deserialize(f.read())
        self.app = msal.PublicClientApplication(
            self.client_id, authority="https://login.microsoftonline.com/consumers",
            token_cache=self.cache)
        while not self.login_failed:
            try:
                self.flush(); self.pull()
            except Exception:
                pass                     # offline o. Ä.: beim nächsten Durchlauf erneut
            self.wake.wait(TODO_SYNC_SEC)   # warten, aber sofort weiter, wenn etwas erledigt wurde
            self.wake.clear()

    def token(self):
        accts = self.app.get_accounts()
        res = self.app.acquire_token_silent(TODO_SCOPES, account=accts[0]) if accts else None
        if not res:                      # erster Start: Anmeldung im Browser
            res = self.app.acquire_token_interactive(TODO_SCOPES, prompt="select_account", timeout=300)
        if self.cache.has_state_changed:
            os.makedirs(APPDIR, exist_ok=True)
            with open(TODO_CACHE, "w", encoding="utf-8") as f:
                f.write(self.cache.serialize())
        if not res or "access_token" not in res:
            self.login_failed = True
            self.warn("login", "Anmeldung bei Microsoft hat nicht geklappt.\n"
                               "Der iPhone-Abgleich ist bis zum nächsten Start der App aus.")
            raise RuntimeError("login")
        return res["access_token"]

    def call(self, method, url, **kw):
        r = self.http.request(method, url, headers={"Authorization": "Bearer " + self.token()},
                              timeout=20, **kw)
        return r

    def get_all(self, url):
        items = []
        while url:
            r = self.call("GET", url); r.raise_for_status()
            js = r.json(); items += js.get("value", []); url = js.get("@odata.nextLink")
        return items

    def pull(self):
        if not self.list_id:
            lists = self.get_all(f"{GRAPH}/me/todo/lists")
            match = [l for l in lists if l.get("displayName", "").strip().lower() == TODO_LIST.lower()]
            if not match:
                self.warn("list", f"In Microsoft To Do gibt es keine Liste „{TODO_LIST}“.\n"
                                  "Bitte in der Erinnerungen-App unter „Outlook“ anlegen.")
                return
            self.list_id = match[0]["id"]
        url = f"{GRAPH}/me/todo/lists/{self.list_id}/tasks?$filter=status ne 'completed'"
        r = self.call("GET", url)
        if r.status_code == 404:         # Liste gelöscht/umbenannt -> neu suchen
            self.list_id = None; return
        r.raise_for_status()
        items = r.json().get("value", [])
        nxt = r.json().get("@odata.nextLink")
        if nxt: items += self.get_all(nxt)
        remote = [{"id": t["id"], "title": t.get("title", "").strip() or "(ohne Text)",
                   "due": ((t.get("dueDateTime") or {}).get("dateTime") or "")[:10]} for t in items]
        self.q.put(("todo", remote))

    def complete(self, tid):
        self.out.put(tid); self.wake.set()

    def flush(self):
        while True:
            try: tid = self.out.get_nowait()
            except queue.Empty: return
            if not self.list_id:
                self.out.put(tid); return
            r = self.call("PATCH", f"{GRAPH}/me/todo/lists/{self.list_id}/tasks/{tid}",
                          json={"status": "completed"})
            if r.status_code not in (200, 404):   # 404: am iPhone schon gelöscht
                self.out.put(tid); r.raise_for_status()

# ---------- Windows ----------
def set_autostart():
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    cmd = f'"{pyw}" "{os.path.abspath(__file__)}"'
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                        r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_SET_VALUE) as k:
        winreg.SetValueEx(k, "EisenhowerNotes", 0, winreg.REG_SZ, cmd)

def hotkey_thread(q):
    u = ctypes.windll.user32
    if not u.RegisterHotKey(None, 1, 0x0002 | 0x0001 | 0x4000, 0x4E):  # Strg+Alt+N
        q.put("hotkey_fail"); return
    msg = wintypes.MSG()
    while u.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
        if msg.message == 0x0312:
            q.put("add")

# ---------- App ----------
class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()
        self.tasks = load(DATA)
        self.dialog = None
        self.timer_job = None
        self.q = queue.Queue()
        cfg = load_config()
        if cfg is None:
            self.notify("Hinweis", f"Die Einstellungen sind nicht lesbar und werden ignoriert:\n{CONFIG}")
            cfg = {"autostart": False}
        if "autostart" not in cfg:        # erster Start
            cfg["autostart"] = messagebox.askyesno(
                "Autostart", "Eisenhower-Notizen künftig automatisch mit Windows starten?")
            save(CONFIG, cfg)
        if cfg["autostart"]:
            try: set_autostart()
            except OSError: pass
        threading.Thread(target=hotkey_thread, args=(self.q,), daemon=True).start()
        self.pending = load(PENDING)
        self.sync = TodoSync(self.q, cfg.get("todo_client_id"))
        for tid in self.pending:          # beim letzten Mal nicht mehr gemeldet
            self.sync.complete(tid)
        if self.sync.client_id:
            threading.Thread(target=self.sync.run, daemon=True).start()

        sw = self.root.winfo_screenwidth()
        self.notes = []
        for i, (title, color) in enumerate(QUADS):
            w = tk.Toplevel(self.root)
            w.overrideredirect(True)
            w.geometry(f"260x200+{sw-280}+{20+i*215}")
            w.configure(bg=color)
            hdr = tk.Frame(w, bg=color); hdr.pack(fill="x")
            lbl = tk.Label(hdr, text=title, bg=color, font=("Segoe UI", 11, "bold"))
            lbl.pack(side="left", padx=6, pady=4)
            btn = dict(relief="flat", bg=color, font=("Segoe UI", 10, "bold"))
            if i == 0:
                tk.Button(hdr, text="+", command=self.add, **btn).pack(side="right", padx=2)
                self.timer_btn = tk.Button(hdr, text="Fokus", command=self.toggle_timer, **btn)
                self.timer_btn.pack(side="right", padx=2)
            if i == 3:
                tk.Button(hdr, text="Σ", command=self.review, **btn).pack(side="right", padx=4)
            lb = tk.Listbox(w, bg=color, bd=0, highlightthickness=0,
                            font=("Segoe UI", 10), activestyle="none")
            lb.pack(fill="both", expand=True, padx=6, pady=(0, 6))
            lb.bind("<Double-Button-1>", lambda e, q=i: self.done(q))
            lb.bind("<Button-3>", lambda e, q=i: self.edit_at(e, q))
            self.notes.append((w, lb))

        self.refresh()
        self.keep_bottom()
        self.auto_refresh()
        self.poll_queue()
        self.root.mainloop()

    # --- Hilfsfenster, immer im Vordergrund ---
    def notify(self, title, text):
        n = tk.Toplevel(self.root)
        n.title(title); n.attributes("-topmost", True); n.resizable(False, False)
        tk.Label(n, text=text, justify="left", font=("Segoe UI", 10), padx=14, pady=10).pack()
        tk.Button(n, text="OK", width=10, command=n.destroy).pack(pady=(0, 10))
        n.bell(); n.after(50, n.focus_force)

    # --- Anzeige ---
    def refresh(self):
        self.shown = [[] for _ in QUADS]
        for _, lb in self.notes:
            lb.delete(0, "end")
        order = sorted(range(len(self.tasks)), key=lambda i: frist_date(self.tasks[i]) or date.max)
        today = date.today()
        for idx in order:
            t = self.tasks[idx]
            q = quadrant(t)
            self.shown[q].append(idx)
            d = frist_date(t)
            txt = ("⚡ " if t.get("schnell") else PHONE if t.get("todo_id") else "• ") + t["text"] + (f"  (bis {t['frist'][:5]})" if d else "")
            lb = self.notes[q][1]
            lb.insert("end", txt)
            if d and d < today:
                lb.itemconfig("end", fg="#b00020")

    # --- Erledigen / Archiv ---
    def done(self, q):
        sel = self.notes[q][1].curselection()
        if not sel: return
        idx = self.shown[q][sel[0]]
        t = self.tasks[idx]
        if messagebox.askyesno("Erledigt?", t["text"] + "\n\nAls erledigt ins Archiv verschieben?"):
            arch = load(ARCHIVE)
            arch.append({**t, "erledigt": date.today().strftime("%d.%m.%Y")})
            save(ARCHIVE, arch)
            self.remote_done(t)
            del self.tasks[idx]
            save(DATA, self.tasks)
            self.refresh()

    # --- Anlegen / Bearbeiten ---
    def edit_at(self, event, q):
        lb = self.notes[q][1]
        i = lb.nearest(event.y)
        if i < 0 or i >= len(self.shown[q]): return
        self.add(self.shown[q][i])

    def add(self, idx=None):
        if self.dialog and self.dialog.winfo_exists():
            self.dialog.destroy()
        t = self.tasks[idx] if idx is not None else {}
        d = self.dialog = tk.Toplevel(self.root)
        d.title("Aufgabe bearbeiten" if t else "Neue Aufgabe")
        d.attributes("-topmost", True); d.resizable(False, False)

        tk.Label(d, text="Aufgabe:").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        e_text = tk.Entry(d, width=35); e_text.grid(row=0, column=1, padx=8)
        e_text.insert(0, t.get("text", ""))
        v_s = tk.BooleanVar(value=t.get("schnell", False))
        v_w = tk.BooleanVar(value=t.get("wichtig", False))
        v_d = tk.BooleanVar(value=t.get("dringend", False))
        tk.Checkbutton(d, text="Dauert unter 2 Minuten?", variable=v_s).grid(row=1, column=1, sticky="w")
        tk.Checkbutton(d, text="Wichtig?", variable=v_w).grid(row=2, column=1, sticky="w")
        tk.Checkbutton(d, text="Dringend?", variable=v_d).grid(row=3, column=1, sticky="w")
        tk.Label(d, text="Frist (TT.MM.JJ, optional):").grid(row=4, column=0, sticky="w", padx=8, pady=6)
        e_frist = tk.Entry(d, width=12); e_frist.grid(row=4, column=1, sticky="w", padx=8)
        e_frist.insert(0, t.get("frist", ""))

        def ok(event=None):
            text, frist = e_text.get().strip(), e_frist.get().strip()
            if not text: return
            if frist:
                try: frist = parse(frist).strftime("%d.%m.%Y")
                except ValueError:
                    messagebox.showerror("Fehler", "Datum bitte als TT.MM.JJ", parent=d); return
            new = {**t, "text": text, "wichtig": v_w.get(), "dringend": v_d.get(),
                   "frist": frist, "schnell": v_s.get()}
            if idx is None: self.tasks.append(new)
            else: self.tasks[idx] = new
            save(DATA, self.tasks); self.refresh(); d.destroy()
            if v_s.get() and idx is None:
                self.notify("2-Minuten-Regel", f"„{text}“ dauert unter 2 Minuten.\nAm besten jetzt sofort erledigen!")

        def delete():
            if messagebox.askyesno("Löschen?", "Aufgabe ohne Archiv löschen?", parent=d):
                self.remote_done(self.tasks[idx])
                del self.tasks[idx]; save(DATA, self.tasks); self.refresh(); d.destroy()

        bar = tk.Frame(d); bar.grid(row=5, column=1, sticky="e", padx=8, pady=8)
        if idx is not None:
            tk.Button(bar, text="Löschen", command=delete).pack(side="left", padx=4)
        tk.Button(bar, text="Speichern", command=ok).pack(side="left")
        d.bind("<Return>", ok)
        d.bind("<Escape>", lambda e: d.destroy())
        d.after(50, lambda: (d.focus_force(), e_text.focus_set()))

    # --- iPhone-Abgleich ---
    def remote_done(self, t):
        tid = t.get("todo_id")
        if tid and tid not in self.pending:
            self.pending.append(tid); save(PENDING, self.pending)
            self.sync.complete(tid)

    def apply_todo(self, remote):
        if self.dialog and self.dialog.winfo_exists():   # Bearbeiten offen: nächste Runde abgleichen
            return
        self.tasks, removed, pending, changed = merge_todo(self.tasks, remote, self.pending)
        if removed:                       # am iPhone abgehakt -> ins Archiv
            arch = load(ARCHIVE)
            heute = date.today().strftime("%d.%m.%Y")
            arch += [{**t, "erledigt": heute} for t in removed]
            save(ARCHIVE, arch)
        if pending != self.pending:
            self.pending = pending; save(PENDING, pending)
        if changed:
            save(DATA, self.tasks); self.refresh()

    # --- Pomodoro ---
    def toggle_timer(self):
        if self.timer_job:
            self.root.after_cancel(self.timer_job); self.timer_job = None
            self.timer_btn.config(text="Fokus"); return
        self.start_phase("Fokus", FOCUS_MIN)

    def start_phase(self, phase, minutes):
        self.phase = phase
        self.end = datetime.now() + timedelta(minutes=minutes)
        self.tick()

    def tick(self):
        rest = int((self.end - datetime.now()).total_seconds())
        if rest <= 0:
            self.timer_job = None
            if self.phase == "Fokus":
                self.notify("Pomodoro", f"{FOCUS_MIN} Minuten geschafft!\nJetzt {BREAK_MIN} Minuten Pause.")
                self.start_phase("Pause", BREAK_MIN)
            else:
                self.timer_btn.config(text="Fokus")
                self.notify("Pomodoro", "Pause vorbei. Bereit für die nächste Runde?")
            return
        m, s = divmod(rest, 60)
        self.timer_btn.config(text=f"{'P ' if self.phase == 'Pause' else ''}{m:02d}:{s:02d}")
        self.timer_job = self.root.after(1000, self.tick)

    # --- Wochenrückschau ---
    def review(self):
        today = date.today()
        week = [a for a in load(ARCHIVE)
                if a.get("erledigt") and (today - parse(a["erledigt"])).days < 7]
        per_q = [0, 0, 0, 0]
        for a in week: per_q[quadrant(a)] += 1
        offen = [0, 0, 0, 0]
        for t in self.tasks: offen[quadrant(t)] += 1
        overdue = sum(1 for t in self.tasks if frist_date(t) and frist_date(t) < today)
        lines = [f"Erledigt in den letzten 7 Tagen: {len(week)}"]
        lines += [f"   {QUADS[i][0]}: {per_q[i]}" for i in range(4)]
        lines += ["", f"Noch offen: {len(self.tasks)}  (davon überfällig: {overdue})"]
        lines += [f"   {QUADS[i][0]}: {offen[i]}" for i in range(4)]
        if offen[0] > offen[1]:
            lines += ["", "Tipp: Viel im roten Feld. Mehr vorausplanen,", "damit Wichtiges nicht erst dringend wird."]
        self.notify("Wochenrückschau", "\n".join(lines))

    # --- Hintergrund ---
    def poll_queue(self):
        while DEFEKT:
            self.notify("Datei beschädigt", "Eine Datei war nicht lesbar, die App beginnt sie neu.\n"
                                            f"Die beschädigte Fassung liegt hier:\n{DEFEKT.pop()}")
        try:
            while True:
                m = self.q.get_nowait()
                if isinstance(m, tuple):
                    if m[0] == "todo": self.apply_todo(m[1])
                    elif m[0] == "notify": self.notify("iPhone-Abgleich", m[1])
                elif m == "add": self.add()
                elif m == "hotkey_fail":
                    self.notify("Hinweis", "Strg+Alt+N ist schon belegt.\nNutze das + auf dem roten Zettel.")
        except queue.Empty:
            pass
        self.root.after(200, self.poll_queue)

    def keep_bottom(self):
        u = ctypes.windll.user32
        for w, _ in self.notes:
            hwnd = u.GetParent(w.winfo_id()) or w.winfo_id()
            u.SetWindowPos(hwnd, 1, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010)
        self.root.after(1000, self.keep_bottom)

    def auto_refresh(self):
        self.refresh()
        self.root.after(30 * 60 * 1000, self.auto_refresh)

if __name__ == "__main__":
    App()

# Konstruktions-Hub – stündlicher OneDrive-Abgleich über GitHub Actions (unabhängig von Claude und vom Laptop)
# Gleicht hub-daten.json, Materialbestand.xlsx, die Excel-Listen und das Rechnungsjournal mit hub_sync.py ab.
# Schreibt NIE Daten ins öffentliche Log (das Repository ist öffentlich): nur "OK" oder eine kurze Fehlerart.
import os, sys, json, time, subprocess, shutil, tempfile, urllib.parse
from datetime import datetime, timezone
import requests

CLIENT_ID = "4dff5c63-70fe-48f3-a39b-67a345816937"
BASE = "Dokumente/Privat/Dokumente/Hobby/Konstruktions-Hub/"
G = "https://graph.microsoft.com/v1.0/me/drive/root:/"
REPO = os.environ.get("GITHUB_REPOSITORY", "DominikK333/3d-hub")
S = requests.Session()

def die(kind):
    print("Abgleich abgebrochen:", kind); sys.exit(1)

def token():
    rt = os.environ.get("MS_REFRESH_TOKEN", "").strip()
    if not rt: die("Secret MS_REFRESH_TOKEN fehlt (einmal anmelden, siehe Anleitung)")
    r = requests.post("https://login.microsoftonline.com/consumers/oauth2/v2.0/token", data={
        "client_id": CLIENT_ID, "grant_type": "refresh_token", "refresh_token": rt,
        "scope": "Files.ReadWrite offline_access"}, timeout=30)
    if r.status_code != 200: die("Microsoft-Anmeldung abgelaufen – github_abgleich_anmelden.bat erneut ausführen")
    j = r.json(); new = j.get("refresh_token")
    if new and new != rt and os.environ.get("GH_TOKEN"):
        p = subprocess.run(["gh", "secret", "set", "MS_REFRESH_TOKEN", "--repo", REPO], input=new, text=True, capture_output=True)
        if p.returncode != 0: print("Hinweis: neuer Anmeldeschlüssel konnte nicht gespeichert werden (Secret GH_PAT prüfen)")
    S.headers["Authorization"] = "Bearer " + j["access_token"]

def q(rel): return urllib.parse.quote(BASE + rel)
def meta(rel):
    r = S.get(G + q(rel), timeout=30)
    return r.json() if r.status_code == 200 else None
def get(rel, dest):
    m = meta(rel)
    if not m: return None
    r = S.get(G + q(rel) + ":/content", timeout=120)
    if r.status_code != 200: return None
    with open(dest, "wb") as f: f.write(r.content)
    ts = datetime.fromisoformat(m["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp()
    os.utime(dest, (ts, ts))
    return m
def put(rel, src, etag=None):
    data = open(src, "rb").read()
    h = {"Content-Type": "application/octet-stream"}
    if etag: h["If-Match"] = etag
    if len(data) <= 3_900_000:
        r = S.put(G + q(rel) + ":/content", data=data, headers=h, timeout=120)
        if r.status_code == 412: raise RuntimeError("geändert")
        if r.status_code not in (200, 201): raise RuntimeError("Upload %d" % r.status_code)
        return
    s = S.post(G + q(rel) + ":/createUploadSession", json={"item": {"@microsoft.graph.conflictBehavior": "replace"}}, headers={"If-Match": etag} if etag else {}, timeout=30)
    if s.status_code == 412: raise RuntimeError("geändert")
    url = s.json()["uploadUrl"]; CH = 320 * 1024 * 20
    for o in range(0, len(data), CH):
        part = data[o:o + CH]
        r = requests.put(url, data=part, headers={"Content-Range": "bytes %d-%d/%d" % (o, o + len(part) - 1, len(data))}, timeout=120)
        if r.status_code not in (200, 201, 202): raise RuntimeError("Upload %d" % r.status_code)
def children(rel):
    r = S.get(G + q(rel) + ":/children?$top=200", timeout=30)
    return r.json().get("value", []) if r.status_code == 200 else []
def same(a, b):
    if not (os.path.exists(a) and os.path.exists(b)): return False
    if open(a, "rb").read() == open(b, "rb").read(): return True
    if a.endswith(".xlsx"):  # Excel: nur Inhalt vergleichen (Datei-Zeitstempel ändern sich bei jedem Schreiben)
        try:
            import openpyxl
            def cells(f):
                wb = openpyxl.load_workbook(f, read_only=True, data_only=False)
                return [(ws.title, [tuple(c for c in r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
            return cells(a) == cells(b)
        except Exception: return False
    if a.endswith(".json"):
        try: return json.load(open(a, encoding="utf-8")) == json.load(open(b, encoding="utf-8"))
        except Exception: return False
    return False

def log(entry):
    t = tempfile.mktemp(); rel = "00_HUB/System/github_abgleich_log.json"
    old = []
    if get(rel, t):
        try: old = json.load(open(t, encoding="utf-8"))
        except Exception: old = []
    old = (old if isinstance(old, list) else [])[-199:] + [entry]
    json.dump(old, open(t, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    try: put(rel, t)
    except Exception: pass

def mkdir(parent_rel, name):
    r = S.post(G + q(parent_rel) + ":/children", json={"name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"}, timeout=30)
    return r.json() if r.status_code in (200, 201) else meta(parent_rel + "/" + name)

def backup():
    # Tägliche Sicherung (einmal pro Tag): Kopien nach 00_HUB/System/backup/<Datum>, älter als 30 Tage -> _zu_loeschen/Backups_alt (nie löschen)
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Europe/Zurich")); day = now.strftime("%Y-%m-%d"); root = "00_HUB/System/backup"
    if not meta(root) and not mkdir("00_HUB/System", "backup"): return "Sicherungsordner fehlt"
    if meta(root + "/" + day): return None
    d = mkdir(root, day)
    if not d: return "Sicherungsordner fehlt"
    n = 0
    for rel in ("00_HUB/hub-daten.json", "01_Material/Materialbestand.xlsx", "00_HUB/Listen/Projekte.xlsx", "00_HUB/Listen/Wartung.xlsx",
                "00_HUB/Listen/Station.xlsx", "00_HUB/System/journal.json", "00_HUB/System/excel_stand.json", "00_HUB/System/listen_stand.json"):
        m = meta(rel)
        if not m: continue
        r = S.post("https://graph.microsoft.com/v1.0/me/drive/items/%s/copy" % m["id"], json={"parentReference": {"id": d["id"]}, "name": m["name"]}, timeout=30)
        if r.status_code in (200, 201, 202): n += 1
    alt = [c for c in children(root) if "folder" in c and len(c.get("name", "")) == 10 and c["name"] < (now.date() - __import__("datetime").timedelta(days=30)).isoformat()]
    if alt:
        z = meta("_zu_loeschen/Backups_alt") or (meta("_zu_loeschen") and mkdir("_zu_loeschen", "Backups_alt"))
        if z:
            for c in alt:
                S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + c["id"], json={"parentReference": {"id": z["id"]}}, timeout=30)
    return "Sicherung %s: %d Dateien" % (day, n)


def push_step():
    # Mitteilungen aufs Handy/PC senden – nur wenn der Laptop aus ist (sonst sendet die Hauptapp selbst)
    b = tempfile.mkdtemp(); sysd = os.path.join(b, "00_HUB", "System")
    for d in ("cloud", "mitteilungen", "push"): os.makedirs(os.path.join(sysd, d), exist_ok=True)
    hb = os.path.join(b, "hb.json")
    if get("00_HUB/System/laptop_status.json", hb):
        try:
            if time.time() * 1000 - json.load(open(hb, encoding="utf-8")).get("laptop", 0) < 20 * 60000: return
        except Exception: pass
    if not get("00_HUB/System/push/geraete.json", os.path.join(sysd, "push", "geraete.json")): return
    for rel in ("00_HUB/hub-daten.json", "00_HUB/System/automatik_log.txt", "00_HUB/System/github_abgleich_log.json", "00_HUB/System/cloud/cloud_log.json",
                "00_HUB/System/push/einstellungen.json", "00_HUB/System/push/gesendet.json"):
        get(rel, os.path.join(b, *rel.split("/")))
    for c in children("00_HUB/System/mitteilungen"):
        if c.get("name", "").endswith(".json"): get("00_HUB/System/mitteilungen/" + c["name"], os.path.join(sysd, "mitteilungen", c["name"]))
    ps = os.path.join(b, "push_senden.py")
    if not get("00_HUB/System/push_senden.py", ps): return
    alt = {n: open(os.path.join(sysd, "push", n), "rb").read() if os.path.exists(os.path.join(sysd, "push", n)) else None for n in ("gesendet.json", "geraete.json")}
    key = None  # Sende-Schlüssel: Secret VAPID_PRIVATE_KEY oder direkt aus OneDrive (00_HUB/System/schluessel) – wird nie ausgegeben
    if not os.environ.get("VAPID_PRIVATE_KEY", "").strip():
        key = os.path.join(tempfile.mkdtemp(), "k.pem")
        if not get("00_HUB/System/schluessel/push_vapid_privat.pem", key): return
    try: r = subprocess.run([sys.executable, ps, "--basis", b] + (["--key", key] if key else []), capture_output=True, text=True)
    finally:
        if key and os.path.exists(key): os.remove(key)
    out = (r.stdout or "").strip().splitlines()
    for n in ("gesendet.json", "geraete.json"):
        f = os.path.join(sysd, "push", n)
        if os.path.exists(f) and open(f, "rb").read() != alt[n]:
            try: put("00_HUB/System/push/" + n, f)
            except Exception: pass
    return out[-1] if out else ("Mitteilungen: Fehler" if r.returncode else None)

def main():
    token()
    try: BK = backup()
    except Exception: BK = "Sicherung fehlgeschlagen"
    w = tempfile.mkdtemp(); L = os.path.join(w, "L"); out = os.path.join(w, "out"); os.makedirs(L)
    # Läuft die Windows-App gerade (Herzschlag < 20 Min), gleicht sie selbst ab -> diesen Lauf auslassen
    hb = os.path.join(w, "hb.json")
    if get("00_HUB/System/laptop_status.json", hb):
        try:
            if time.time() * 1000 - json.load(open(hb, encoding="utf-8")).get("laptop", 0) < 20 * 60000:
                log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": True, "text": "übersprungen – Windows-App aktiv", **({"backup": BK} if BK else {})}); print("OK (Windows-App aktiv, übersprungen)"); return
        except Exception: pass
    files = {"hub": ("00_HUB/hub-daten.json", "hub-daten.json"), "xlsx": ("01_Material/Materialbestand.xlsx", "Materialbestand.xlsx"),
             "stand": ("00_HUB/System/excel_stand.json", "excel_stand.json"), "journal": ("00_HUB/System/journal.json", "journal.json"),
             "jstand": ("00_HUB/System/journal_stand.json", "journal_stand.json"), "lstand": ("00_HUB/System/listen_stand.json", "listen_stand.json")}
    M = {k: get(rel, os.path.join(w, n)) for k, (rel, n) in files.items()}
    if not M["hub"]: die("hub-daten.json nicht gefunden")
    lists = {}
    for n in ("Projekte.xlsx", "Wartung.xlsx", "Station.xlsx"):
        lists[n] = get("00_HUB/Listen/" + n, os.path.join(L, n))
    extra = []
    for c in children("00_HUB"):
        nm = c.get("name", "")
        if nm.startswith("hub-daten-") and nm.endswith(".json"):
            p = os.path.join(w, nm)
            if get("00_HUB/" + nm, p): extra.append((nm, c["id"], p))
    P = lambda n: os.path.join(w, n)
    hs = os.path.join(w, "hub_sync.py")  # immer die aktuelle Version von OneDrive (gleiche wie Cloud-Check und Laptop)
    if not get("00_HUB/System/hub_sync.py", hs): die("hub_sync.py auf OneDrive nicht gefunden")
    cmd = [sys.executable, hs, "--json", P("hub-daten.json"), "--out", out, "--listen", L, "--listen-stand", P("listen_stand.json")]
    if M["xlsx"]:
        cmd += ["--xlsx", P("Materialbestand.xlsx"), "--xlsx-mtime", str(os.path.getmtime(P("Materialbestand.xlsx")) * 1000)]
    if M["stand"]: cmd += ["--stand", P("excel_stand.json")]
    if M["journal"]: cmd += ["--journal", P("journal.json")] + (["--journal-stand", P("journal_stand.json")] if M["jstand"] else [])
    if extra: cmd += ["--extra"] + [p for _, _, p in extra]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0: die("hub_sync.py Fehler")
    bericht = open(os.path.join(out, "bericht.txt"), encoding="utf-8").read() if os.path.exists(os.path.join(out, "bericht.txt")) else ""
    up = 0
    def up1(rel, src, local, m):
        nonlocal up
        if not os.path.exists(src) or (local and same(src, local)): return
        put(rel, src, m.get("eTag") if m else None); up += 1
    try:
        def norm(f):
            try: d = json.load(open(f, encoding="utf-8")); d.pop("gespeichert", None); return json.dumps(d, sort_keys=True, ensure_ascii=False)
            except Exception: return None
        if norm(os.path.join(out, "hub-daten.json")) != norm(P("hub-daten.json")):
            put("00_HUB/hub-daten.json", os.path.join(out, "hub-daten.json"), M["hub"].get("eTag")); up += 1
        if M["xlsx"]: up1("01_Material/Materialbestand.xlsx", os.path.join(out, "Materialbestand.xlsx"), P("Materialbestand.xlsx"), M["xlsx"])
        up1("00_HUB/System/excel_stand.json", os.path.join(out, "excel_stand.json"), P("excel_stand.json"), None)
        up1("00_HUB/System/journal_stand.json", os.path.join(out, "journal_stand.json"), P("journal_stand.json"), None)
        up1("00_HUB/System/listen_stand.json", os.path.join(out, "listen_stand.json"), P("listen_stand.json"), None)
        for n, m in lists.items():
            up1("00_HUB/Listen/" + n, os.path.join(out, "Listen", n), os.path.join(L, n), m)
        ju = os.path.join(out, "journal_updates.json")
        if os.path.exists(ju):
            neu = json.load(open(ju, encoding="utf-8"))
            if neu:
                cur = os.path.join(w, "ju_cur.json"); alt = []
                if get("00_HUB/System/rechnungen/journal_updates.json", cur):
                    try: alt = json.load(open(cur, encoding="utf-8"))
                    except Exception: alt = []
                alt = alt if isinstance(alt, list) else []
                byk = {}
                for e in alt + neu:
                    k = str(e.get("nr")) if isinstance(e, dict) and e.get("nr") else json.dumps(e, sort_keys=True)
                    byk[k] = {**byk.get(k, {}), **e} if isinstance(e, dict) else e
                merged = list(byk.values())
                if json.dumps(merged, sort_keys=True) != json.dumps(alt, sort_keys=True):
                    json.dump(merged, open(ju, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                    put("00_HUB/System/rechnungen/journal_updates.json", ju); up += 1
    except RuntimeError as e:
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Datei wurde während des Abgleichs geändert – nächster Lauf holt es nach" if str(e) == "geändert" else "Upload-Fehler"})
        print("Abgleich verschoben (Datei gerade geändert)"); return
    # verarbeitete Konfliktkopien nach _zu_loeschen verschieben (nie löschen)
    if extra:
        dz = meta("_zu_loeschen")
        if dz:
            for nm, iid, _ in extra:
                S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, json={"parentReference": {"id": dz["id"]}, "name": nm.replace(".json", "_%d.json" % int(time.time()))}, timeout=30)
    fehler = "Listen-Abgleich FEHLER" in bericht
    log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": not fehler, "hochgeladen": up, "konfliktkopien": len(extra), "text": "Listen-Abgleich mit Fehler" if fehler else "ok", **({"backup": BK} if BK else {})})
    try: pm = push_step()
    except Exception: pm = "Mitteilungen: Fehler"
    print("OK – %d Datei(en) aktualisiert" % up + (" · Mitteilungen gesendet" if pm and "gesendet" in pm else ""))

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: die(type(e).__name__)

# Konstruktions-Hub – stündlicher OneDrive-Abgleich über GitHub Actions (unabhängig von Claude und vom Laptop)
# Gleicht hub-daten.json, Materialbestand.xlsx, die Excel-Listen und das Rechnungsjournal mit hub_sync.py ab.
# Schreibt NIE Daten ins öffentliche Log (das Repository ist öffentlich): nur "OK" oder eine kurze Fehlerart.
import os, re, sys, json, time, subprocess, shutil, tempfile, urllib.parse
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
    if r.status_code == 200: return r.json()
    if r.status_code == 404: return None
    raise Unklar("HTTP %d" % r.status_code)
def get(rel, dest):
    m = meta(rel)
    if not m: return None
    r = S.get(G + q(rel) + ":/content", timeout=120)
    if r.status_code != 200: raise Unklar("HTTP %d" % r.status_code)  # Metadaten da, Inhalt nicht lesbar (auch 404): unklar, nie «fehlt»
    with open(dest, "wb") as f: f.write(r.content)
    ts = datetime.fromisoformat(m["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp()
    os.utime(dest, (ts, ts))
    return m
def get_v(rel, dest):
    """Wie get, aber eine vorhandene Datei ohne Versionskennung wird bis zu zweimal nochmals gelesen (kommt bei OneDrive einzeln vor)."""
    m = get(rel, dest)
    for _ in range(2):
        if not m or m.get("eTag"): break
        m = get(rel, dest)
    return m
class Unklar(RuntimeError):
    """OneDrive hat nicht geantwortet (z. B. HTTP 503): NICHT als «Datei fehlt» behandeln."""
def put(rel, src, etag=None, neu=False, frei=False):
    """Hochladen. Eine vorhandene Datei wird nur mit ihrer Versionskennung (If-Match) ersetzt; neu=True legt nur an.
    frei=True nur für eigene Hilfsdateien (Stand-, Journal-Updates), die nie Eingaben anderer Geräte enthalten."""
    if not etag and not neu and not frei: raise RuntimeError("ohne Versionskennung")  # nie blind über eine neuere Eingabe schreiben
    data = open(src, "rb").read()
    h = {"Content-Type": "application/octet-stream"}
    if etag: h["If-Match"] = etag
    if len(data) <= 3_900_000:
        r = S.put(G + q(rel) + ":/content" + ("?@microsoft.graph.conflictBehavior=fail" if neu and not etag else ""), data=data, headers=h, timeout=120)
        if r.status_code in (409, 412): raise RuntimeError("geändert")
        if r.status_code not in (200, 201): raise RuntimeError("Upload %d" % r.status_code)
        return
    s = S.post(G + q(rel) + ":/createUploadSession", json={"item": {"@microsoft.graph.conflictBehavior": "fail" if neu and not etag else "replace"}}, headers={"If-Match": etag} if etag else {}, timeout=30)  # neue Datei: nie eine inzwischen angelegte ersetzen
    if s.status_code in (409, 412): raise RuntimeError("geändert")
    if s.status_code not in (200, 201): raise RuntimeError("Upload %d" % s.status_code)
    url = s.json()["uploadUrl"]; CH = 320 * 1024 * 20; fertig = False
    for o in range(0, len(data), CH):
        part = data[o:o + CH]; letzter = o + len(part) >= len(data)
        r = requests.put(url, data=part, headers={"Content-Range": "bytes %d-%d/%d" % (o, o + len(part) - 1, len(data))}, timeout=120)
        if r.status_code in (409, 412): raise RuntimeError("geändert")
        if r.status_code not in ((200, 201) if letzter else (202,)): raise RuntimeError("Upload unvollständig (%d)" % r.status_code)  # 202 beim letzten Block heisst: noch nicht fertig – nie als gespeichert zählen
        fertig = letzter
    if not fertig: raise RuntimeError("Upload unvollständig")
def bericht_step():
    """Eigener Bericht am Morgen und Abend, gebuchte Druckdateien wegräumen (bericht.py). Stört den Abgleich nie."""
    if "__file__" not in globals() or globals().get("BERICHT_DA"): return
    globals()["BERICHT_DA"] = True
    try:
        import bericht
        t = bericht.lauf(sys.modules[__name__])
        if t: print("Hinweis: " + t)
    except Exception as e: print("Hinweis: Bericht übersprungen (%s)" % type(e).__name__)
def kopien_weg(hoechstens=30):
    """Konfliktkopien der Statusdatei und der Versandliste nach _zu_loeschen verschieben, nie löschen (Dominik, 31.12.2026). Beide liest niemand, gelesen wird nur die Datei ohne Zusatz. Erst nach zwei Stunden, damit OneDrive am PC fertig ist."""
    L = [c for o, n in (("00_HUB/System", "laptop_status"), ("00_HUB/System/push", "gesendet")) for c in children(o) if "file" in c and re.fullmatch(n + r"-(?:Dominik|Laptop_onway)(?:-\d+)?\.json", str(c.get("name") or ""), re.I) and datetime.fromisoformat(c["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp() < time.time() - 7200]
    if not L: return
    z = meta("_zu_loeschen/Konfliktkopien_Status")
    if not z:
        w = meta("_zu_loeschen")
        if not w: return
        r = S.post("https://graph.microsoft.com/v1.0/me/drive/items/%s/children" % w["id"], json={"name": "Konfliktkopien_Status", "folder": {}, "@microsoft.graph.conflictBehavior": "fail"}, timeout=30)
        if r.status_code != 201: return
        z = r.json()
    for c in L[:hoechstens]: S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + c["id"], json={"parentReference": {"id": z["id"]}, "name": c["name"].replace(".json", "_%d.json" % int(time.time()))}, timeout=30)
def children(rel, streng=False):
    """Alle Einträge eines Ordners (auch weitere Seiten). streng: Lesefehler als Unklar statt leerer Liste."""
    out = []; url = G + q(rel) + ":/children?$top=200"
    for _ in range(50):
        r = S.get(url, timeout=30)
        if r.status_code != 200:
            if streng: raise Unklar("HTTP %d" % r.status_code)
            return out
        try: j = r.json()
        except Exception:
            if streng: raise Unklar("Ordnerliste unlesbar")
            return out
        if streng and not isinstance(j.get("value") if isinstance(j, dict) else None, list): raise Unklar("Ordnerliste ohne Einträge-Feld")  # Antwort 200 ohne Liste ≠ leerer Ordner
        out += (j.get("value", []) if isinstance(j, dict) else []) or []; url = j.get("@odata.nextLink") if isinstance(j, dict) else None
        if not url: return out
    if streng: raise Unklar("Ordnerliste zu lang")
    return out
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

RG_FEHLT = "Der Auftrag liegt nicht mehr beim Rechnungstool"
def pc_stand():
    """Rechnungs-PC und Lebenszeichen der PCs, wie sie in der Cloud stehen. Die Windows-Automatik erstellt Belege nur mit dieser Bestätigung (28.12.2026)."""
    try:
        def text(rel):
            t = tempfile.mktemp(); m = get(rel, t)
            return open(t, encoding="utf-8-sig").read().strip()[:200] if m else ""
        d = {"pc_aktiv_": {}, "pc_sicht_": {}}
        for c in children("00_HUB/System", streng=True):
            m = re.fullmatch(r"(pc_aktiv_|pc_sicht_)([A-Za-z0-9_]{1,63}|[A-Za-z0-9_-]{1,15})\.txt", str(c.get("name") or ""))
            if m: d[m[1]][m[2]] = text("00_HUB/System/" + m[0])
        if not d["pc_aktiv_"]: return None
        # Aufträge, die nicht mehr beim Rechnungstool liegen, aber ohne Rückmeldung sind (siehe _rg_fehlt): der Beleg steckt vielleicht noch am anderen PC fest
        t = tempfile.mktemp(); jetzt = time.time() * 1000
        if not get("00_HUB/hub-daten.json", t): return None
        u = [str(p.get("id")) for p in json.load(open(t, encoding="utf-8-sig")).get("projects") or [] if isinstance(p, dict) and not p.get("geloescht") and (
            (p.get("rg_anfrage") and p.get("rg_anfrage_fehlt")) or (str(p.get("rg_fehler") or "").startswith(RG_FEHLT) and jetzt - (_betr(p.get("rg_fehler_t")) or 0) < 14 * 864e5))]
        o = {str(c["name"]): str(c.get("createdDateTime") or "") for c in children("00_HUB/System/rechnungen", streng=True) if "file" in c and str(c.get("name") or "").endswith(".json") and c["name"] != "journal_updates.json"}  # noch offene Aufträge
        return {"rechnungs_pc": text("00_HUB/System/rechnungs_pc.txt"), "aktiv": d["pc_aktiv_"], "sicht": d["pc_sicht_"], "ungeklaert": u, "offen": o}
    except Exception: print("Hinweis: Rechnungs-PC gerade nicht lesbar – ohne Bestätigung"); return None  # ohne Bestätigung wartet die Windows-Automatik

def log(entry):
    rel = "00_HUB/System/github_abgleich_log.json"
    ps = pc_stand()
    if ps: entry = {**entry, "pc": ps}
    for _ in range(3):  # Verlauf nur mit passender Version ersetzen; bei gleichzeitiger Änderung neu lesen und Eintrag anhängen
        t = tempfile.mktemp(); old = []
        try: m = get(rel, t)
        except Exception: print("Hinweis: Verlauf gerade nicht lesbar – nicht überschrieben"); return  # sonst ginge der bisherige Verlauf verloren
        if m and not m.get("eTag"): continue  # ohne Versionskennung: nochmals lesen statt den Eintrag zu verwerfen
        if m:
            try: old = json.load(open(t, encoding="utf-8-sig"))
            except Exception: print("Hinweis: Verlauf beschädigt – nicht überschrieben"); return
        old = (old if isinstance(old, list) else [old] if isinstance(old, dict) and old else [])[-199:] + [entry]  # ein einzelner Eintrag (ohne Liste) bleibt erhalten
        json.dump(old, open(t, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        try: put(rel, t, m.get("eTag") if m else None, neu=not m); return
        except RuntimeError as e:
            if str(e) != "geändert": print("Hinweis: Verlauf nicht gespeichert (%s)" % e); return
        except Exception as e: print("Hinweis: Verlauf nicht gespeichert (%s)" % type(e).__name__); return
    print("Hinweis: Verlauf dreimal gleichzeitig geändert – Eintrag nicht gespeichert")

def mkdir(parent_rel, name):
    r = S.post(G + q(parent_rel) + ":/children", json={"name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"}, timeout=30)
    return r.json() if r.status_code in (200, 201) else meta(parent_rel + "/" + name)

def backup():
    # Tägliche Sicherung: Kopien nach 00_HUB/System/backup/<Datum>; fehlt eine Datei (z. B. Lesefehler), wird sie im nächsten Lauf am selben Tag nachgeholt.
    # Älter als 30 Tage -> _zu_loeschen/Backups_alt (nie löschen). Gibt Text zurück; beginnt er mit «FEHLER», ist die Sicherung unvollständig.
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Europe/Zurich")); day = now.strftime("%Y-%m-%d"); root = "00_HUB/System/backup"
    if not meta(root) and not mkdir("00_HUB/System", "backup"): return "FEHLER Sicherungsordner fehlt"
    d = meta(root + "/" + day); neu_tag = not d
    if not d: d = mkdir(root, day)
    if not d: return "FEHLER Sicherungsordner fehlt"
    da = set()
    def inhalt():
        vv = []; url = G + q(root + "/" + day) + ":/children?$top=200"
        for _ in range(50):  # alle Seiten (eine Datei kann auf Seite 2 liegen)
            rr = S.get(url, timeout=30)
            if rr.status_code != 200: return None
            try: jj = rr.json()
            except Exception: return None
            vv += jj.get("value", []) or []; url = jj.get("@odata.nextLink")
            if not url: break
        else: return None
        return {c.get("name") for c in vv if "folder" not in c and (c.get("size") is not None and c.get("size") >= (100 if str(c.get("name", "")).lower().endswith((".xlsx", ".xlsm")) else 2))}  # nur Dateien (kein gleichnamiger Ordner), nicht leer oder zu klein
    if not neu_tag:
        da = inhalt()
        if da is None: return "FEHLER Sicherung %s: Ordner nicht lesbar – Vollständigkeit unbekannt (nächster Lauf prüft nochmals)" % day
    files = ("00_HUB/hub-daten.json", "01_Material/Materialbestand.xlsx", "00_HUB/Listen/Projekte.xlsx", "00_HUB/Listen/Wartung.xlsx",
             "00_HUB/Listen/Station.xlsx", "00_HUB/System/journal.json", "00_HUB/System/excel_stand.json", "00_HUB/System/listen_stand.json")
    n = 0; fehlt = []
    for rel in files:
        name = rel.split("/")[-1]
        if name in da: continue
        m = meta(rel)
        if not m: fehlt.append(name); continue
        r = S.post("https://graph.microsoft.com/v1.0/me/drive/items/%s/copy" % m["id"], json={"parentReference": {"id": d["id"]}, "name": m["name"]}, timeout=30)
        if r.status_code in (200, 201, 202): n += 1
        else: fehlt.append(name)
    if n:  # Kopieren läuft bei OneDrive im Hintergrund (HTTP 202): erst zählen, was wirklich im Ordner liegt
        soll = {rel.split("/")[-1] for rel in files}; ist = None
        for w in (0, 2, 3, 4):  # sofort prüfen, sonst kurz warten (Kopie läuft im Hintergrund)
            if w: __import__("time").sleep(w)
            ist = inhalt()
            if ist is not None and soll - set(fehlt) <= ist: break
        if ist is None: return "FEHLER Sicherung %s: Ordner nach dem Kopieren nicht lesbar – Vollständigkeit unbekannt" % day
        fehlt = sorted(soll - ist); n = len(soll) - len(fehlt) - len(set(da) & soll)  # fremde Dateien im Ordner zählen nicht
    if neu_tag:
        alt = [c for c in children(root) if "folder" in c and len(c.get("name", "")) == 10 and c["name"] < (now.date() - __import__("datetime").timedelta(days=30)).isoformat()]
        if alt:
            z = meta("_zu_loeschen/Backups_alt") or (meta("_zu_loeschen") and mkdir("_zu_loeschen", "Backups_alt"))
            if z:
                for c in alt:
                    S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + c["id"], json={"parentReference": {"id": z["id"]}}, timeout=30)
    if not neu_tag and not n and not fehlt: return None  # heute schon vollständig
    if fehlt: return "FEHLER Sicherung %s unvollständig: fehlt %s (nächster Lauf versucht es nochmals)" % (day, ", ".join(fehlt))  # jede fehlende Datei zählt als Fehler
    return "Sicherung %s: %d Dateien%s" % (day, n, "" if neu_tag else " nachgeholt")

def put_gesendet(f, gm):
    """Versandliste nur mit passender Version hochladen (keine Konfliktkopien). Wurde sie inzwischen geändert: zusammenführen und nochmals."""
    rel = "00_HUB/System/push/gesendet.json"
    for _ in range(3):
        try:
            if gm and not gm.get("eTag"): raise RuntimeError("geändert")  # Liste vorhanden, aber ohne Version: zuerst neu lesen und zusammenführen
            put(rel, f, gm.get("eTag") if gm else None, neu=not gm); return
        except RuntimeError as e:
            if str(e) != "geändert": raise
        cur = tempfile.mktemp(); gm = get(rel, cur)  # Lesefehler -> Ausnahme (nie ohne Versionsschutz schreiben)
        if not gm: raise RuntimeError("Versandliste fehlt nach Konflikt")
        if not gm.get("eTag"): raise RuntimeError("Versandliste ohne Versionskennung – nicht überschrieben")
        try: a = json.load(open(f, encoding="utf-8")); c = json.load(open(cur, encoding="utf-8"))
        except Exception: raise RuntimeError("Versandliste beschädigt – nicht überschrieben")
        ids = list(dict.fromkeys(list(c.get("ids") or []) + list(a.get("ids") or [])))
        zc, za = dict(c.get("zugestellt") or {}), dict(a.get("zugestellt") or {})
        zu = {k: (max(zc[k], za[k]) if k in zc and k in za and isinstance(zc[k], (int, float)) and isinstance(za[k], (int, float)) else za.get(k, zc.get(k))) for k in set(zc) | set(za)}  # je Eintrag der neuere Zeitwert
        teil = {k: sorted(set(c.get("teil", {}).get(k, [])) | set(a.get("teil", {}).get(k, []))) for k in set(c.get("teil") or {}) | set(a.get("teil") or {}) if k not in set(ids)}
        oben = {k: (max(c[k], a[k]) if k in c and k in a and isinstance(c[k], (int, float)) and isinstance(a[k], (int, float)) and not isinstance(c[k], bool) else a.get(k, c.get(k))) for k in set(c) | set(a) if k not in ("ids", "zugestellt", "teil")}  # z. B. «zuletzt»: nie zurück auf einen älteren Wert
        json.dump({**oben, "ids": ids[-1000:], "zugestellt": dict(sorted(zu.items(), key=lambda kv: kv[1])[-300:]), "teil": teil}, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    raise RuntimeError("Versandliste dreimal gleichzeitig geändert")

AL_KEIN = re.compile(r"uebersprungen|Laeuft bereits|Rechnungs-PC |Hauptlaptop |Excel fehlt |nichts gemacht")  # Läufe ohne eigene Arbeit und ohne Versand
def push_step():
    # Mitteilungen aufs Handy/PC senden – nur wenn der Laptop aus ist (sonst sendet die Hauptapp selbst)
    b = tempfile.mkdtemp(); sysd = os.path.join(b, "00_HUB", "System")
    for d in ("cloud", "mitteilungen", "push"): os.makedirs(os.path.join(sysd, d), exist_ok=True)
    hb = os.path.join(b, "hb.json")
    try: hbm = get("00_HUB/System/laptop_status.json", hb)
    except Unklar: return "Mitteilungen: übersprungen (Laptop-Status nicht lesbar)"
    if hbm:
        try:
            if time.time() * 1000 - json.load(open(hb, encoding="utf-8-sig")).get("laptop", 0) < 20 * 60000: return
        except Exception: return "Mitteilungen: übersprungen (Laptop-Status nicht lesbar)"
    # Ein Absender: läuft die Windows-Automatik am Laptop (Lauf in den letzten 45 Min), sendet sie selbst – sonst entstehen zwei Versandlisten
    try: alogs = [c for c in children("00_HUB/System", streng=True) if re.fullmatch(r"automatik_log(_[A-Za-z0-9_]+)?\.txt", str(c.get("name") or ""))]  # ein Protokoll je Laptop, dazu das alte gemeinsame
    except Unklar: return "Mitteilungen: übersprungen (Laptop-Status nicht lesbar)"  # im Zweifel nicht zweiter Absender
    for c in alogs:
        f = os.path.join(sysd, c["name"])
        try:
            t_am = datetime.fromisoformat(c["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp()
            if time.time() - t_am >= 45 * 60: continue  # dieser Laptop ist aus
            if not get("00_HUB/System/" + c["name"], f): raise Unklar("404")
            letzt = open(f, encoding="utf-8-sig", errors="replace").read().rpartition("--- Start")[2]
        except Exception: return "Mitteilungen: übersprungen (Zeit der Windows-Automatik unbekannt)"  # im Zweifel nicht zweiter Absender
        # Ein Laptop, der nur «übersprungen» schreibt, sendet nicht: dann muss GitHub senden
        if "Mitteilungen:" in letzt or "--- Ende" not in letzt or "FEHLER" in letzt or not all(AL_KEIN.search(z) for z in letzt.splitlines()[1:] if z.strip() and "---" not in z): return "Laptop sendet selbst"
    gm_ger = get_v("00_HUB/System/push/geraete.json", os.path.join(sysd, "push", "geraete.json"))
    if not gm_ger: return
    try: ger = json.load(open(os.path.join(sysd, "push", "geraete.json"), encoding="utf-8-sig"))
    except Exception: ger = None
    if not isinstance(ger, list): return "Mitteilungen: Fehler – Geräteliste beschädigt"
    if not ger: return  # kein Gerät angemeldet: nichts zu senden
    gm = None
    for rel in ("00_HUB/hub-daten.json", *("00_HUB/System/" + c["name"] for c in alogs), "00_HUB/System/github_abgleich_log.json", "00_HUB/System/cloud/cloud_log.json",
                "00_HUB/System/push/einstellungen.json", "00_HUB/System/push/gesendet.json"):
        m0 = get(rel, os.path.join(b, *rel.split("/")))
        if rel.endswith("gesendet.json"): gm = m0
    try: mt = children("00_HUB/System/mitteilungen", streng=True)
    except Unklar: return "Mitteilungen: übersprungen (Meldungsordner nicht lesbar)"  # sonst würden rote Meldungen still fehlen
    for c in mt:
        if c.get("name", "").endswith(".json"):
            try: gm1 = get("00_HUB/System/mitteilungen/" + c["name"], os.path.join(sysd, "mitteilungen", c["name"]))
            except Unklar: return "Mitteilungen: übersprungen (Meldung nicht lesbar)"
            if not gm1: return "Mitteilungen: übersprungen (gelistete Meldung nicht lesbar)"  # in der Liste, aber 404: nie still ohne diese Meldung senden
    ps = os.path.join(b, "push_senden.py")
    if not get("00_HUB/System/push_senden.py", ps): return "Mitteilungen: Fehler – Sender push_senden.py fehlt in OneDrive, nichts zugestellt"
    alt = {n: open(os.path.join(sysd, "push", n), "rb").read() if os.path.exists(os.path.join(sysd, "push", n)) else None for n in ("gesendet.json", "geraete.json")}
    key = None  # Sende-Schlüssel: Secret VAPID_PRIVATE_KEY oder direkt aus OneDrive (00_HUB/System/schluessel) – wird nie ausgegeben
    if not os.environ.get("VAPID_PRIVATE_KEY", "").strip():
        key = os.path.join(tempfile.mkdtemp(), "k.pem")
        if not get("00_HUB/System/schluessel/push_vapid_privat.pem", key): return "Mitteilungen: Fehler – Sende-Schlüssel fehlt, nichts zugestellt"
    try: r = subprocess.run([sys.executable, ps, "--basis", b] + (["--key", key] if key else []), capture_output=True, text=True)
    finally:
        if key and os.path.exists(key): os.remove(key)
    out = (r.stdout or "").strip().splitlines(); fehler_push = False
    for n in ("gesendet.json", "geraete.json"):
        f = os.path.join(sysd, "push", n)
        if os.path.exists(f) and open(f, "rb").read() != alt[n]:
            try:
                if n == "gesendet.json": put_gesendet(f, gm)
                else: put("00_HUB/System/push/" + n, f, gm_ger.get("eTag"))  # Geräteliste nur ersetzen, wenn seit dem Lesen unverändert (neue Anmeldung bleibt)
            except Exception as e: fehler_push = "Geräteliste inzwischen geändert – nicht überschrieben, nächster Lauf" if n == "geraete.json" and str(e) in ("geändert", "ohne Versionskennung") else True
    if r.returncode: return "Mitteilungen: Fehler beim Senden"
    if fehler_push: return "Mitteilungen: Fehler – " + (fehler_push if isinstance(fehler_push, str) else "Versandliste nicht gespeichert")
    return out[-1] if out else None

# --- Offerte + Rechnung aus der Cloud anstossen (gleiche Rechnung wie die App: invPositions) ---
import re, math
RG_AB = 1797796800000  # 2026-12-20 20:00 UTC: nur Aufträge, die ab dann angelegt wurden
FS = dict(strom=0.32, kw=0.15, masch=0.2, fehl=0.1, freunde=15, gewerbe=30, marge=0.2, nach=10, einr=15, gph=15, rund=0.05, masch_g=2, eng_f=40, eng_g=80)
def _jr(x): return math.floor(x + 0.5)  # wie Math.round
def _n(v):
    try: f = float(v)
    except (TypeError, ValueError): return 0.0
    return 0.0 if f != f else f
def _nm(m): return re.sub(r"[\s\-_+]", "", re.sub(r"\bBASIC\b", "", str(m or "").upper()))
def _nat(v):
    return [(0, int(c), "") if c.isdigit() else (1, 0, c) for c in re.findall(r"\d+|\D+", str(v if v is not None else ""))]
def _natcmp(a, b):
    A, B = re.findall(r"\d+|\D+", str(a if a is not None else "")), re.findall(r"\d+|\D+", str(b if b is not None else ""))
    for i in range(max(len(A), len(B))):
        if i >= len(A): return -1
        if i >= len(B): return 1
        x, y = A[i], B[i]
        if x.isdigit() and y.isdigit():
            if int(x) != int(y): return -1 if int(x) < int(y) else 1
        elif x != y: return -1 if x < y else 1
    sa, sb = str(a if a is not None else ""), str(b if b is not None else "")  # R1 und R01 haben eine feste Reihenfolge
    return -1 if sa < sb else 1 if sa > sb else 0
def _preis_spule(fil, mat, farbe, hersteller=None, g=0):
    """Preisquelle wie preisSpule() in der App: gleiche Art (PLA/PLA+), gewünschte Marke, dann Rollenwahl B – unabhängig von der Reihenfolge im Lager."""
    import functools
    plus = bool(re.search(r"\+|plus", str(mat or ""), re.I)); hk = str(hersteller).split()[0].lower() if hersteller and str(hersteller).split() else ""
    pl = lambda f: bool(re.search(r"\+|plus", str(f.get("material") or "") + " " + str(f.get("hersteller") or ""), re.I))
    mk = lambda f: (not hk) or hk in str(f.get("hersteller") or "").lower()
    rs = lambda f: 0 if f.get("status") == "Leer" else (_n(f.get("netto")) or 1000) if f.get("rest") in (None, "") else _n(f.get("rest"))
    zw = lambda f: 2 if rs(f) <= 0 else 1 if g > 0 and rs(f) < g else 0  # leere Rollen zuletzt, zu kleine nach den ausreichenden – dieselbe Rolle wie «+1»
    l = [f for f in fil if not f.get("geloescht") and f.get("preis") and _nm(f.get("material")) == _nm(mat) and (not farbe or str(f.get("farbe") or "").lower() == str(farbe).lower())]
    def cmp(a, b):
        for ka, kb in (((pl(a) != plus), (pl(b) != plus)), ((not mk(a)), (not mk(b))), (zw(a), zw(b)), ((a.get("status") == "Neu / verschlossen"), (b.get("status") == "Neu / verschlossen"))):
            if ka != kb: return int(ka) - int(kb)
        sa, sb = str(a.get("angelegt") or ""), str(b.get("angelegt") or "")
        if sa != sb: return -1 if sa < sb else 1
        return _natcmp(a.get("id"), b.get("id"))
    l.sort(key=functools.cmp_to_key(cmp))
    return l[0] if l else None
def _kg(fil, mat, farbe, hersteller=None, g=0):
    f = _preis_spule(fil, mat, farbe, hersteller, g)
    if f: return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    m = str(mat or "").lower()
    return 35 if "tpu" in m else 30 if "asa" in m else 28 if ("silk" in m or "matt" in m) else 25 if ("petg" in m or "pla" in m) else 30
KG_STD = {"PLA": 25, "PLA Silk / Matt": 28, "PETG": 25, "TPU": 35, "ASA": 30, "Sonstiges": 30}
SATZ_MAX = dict(strom=10, kw=10, masch=100, fehl=5, freunde=1000, gewerbe=1000, marge=10, nach=1000, einr=1000, rund=1, masch_g=100, eng_f=1000, eng_g=1000)
FS_STD = dict(FS); KG = dict(KG_STD)
def tarif_setzen(d):
    """Kalkulationssätze und feste Verrechnungspreise aus der Einstellung «tarife» (vom Rechnungstool bestätigt), sonst Standard – gleiche Regel wie FS/kgSatz in index.html."""
    FS.clear(); FS.update(FS_STD); KG.clear(); KG.update(KG_STD)
    ok = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and v == v and abs(v) != float("inf")
    t = next((x for x in ((d or {}).get("einstellungen") or []) if isinstance(x, dict) and x.get("id") == "tarife" and not x.get("geloescht")), None)
    if not t: return
    s = t.get("saetze") if isinstance(t.get("saetze"), dict) else {}; k = t.get("kg") if isinstance(t.get("kg"), dict) else {}
    for f, m in SATZ_MAX.items():
        if ok(s.get(f)) and (s[f] >= 0.01 if f == "rund" else s[f] >= 0) and s[f] <= m: FS[f] = s[f]
    for f in KG_STD:
        if ok(k.get(f)) and 0 < k[f] <= 1000: KG[f] = k[f]
def mat_kl(m):
    m = str(m or "").upper()  # gleiche Reihenfolge wie MaterialZuordnen im Rechnungstool
    return "PETG" if "PETG" in m else "TPU" if "TPU" in m else "ASA" if "ASA" in m else "PLA Silk / Matt" if ("SILK" in m or "MATT" in m) else "PLA" if "PLA" in m else "Sonstiges"
def kg_satz(mat): return KG[mat_kl(mat)]  # fester Verrechnungspreis CHF/kg – nie der Preis einer Spule
def _kgx(fil, x):  # Preis der Spule: nur noch zum Erkennen früherer Aufträge
    if x.get("spule"):  # feste Spule: deren Preis zählt (wie die App)
        for f in fil:
            if f.get("id") == x["spule"] and f.get("preis") and not f.get("geloescht"): return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    return _kg(fil, x.get("material"), x.get("farbe"), x.get("hersteller"), _n(x.get("gramm")))
def ptyp(p): return p.get("preistyp") or ("Nur Filament" if re.search("nur filament", str(p.get("abrechnung") or ""), re.I) else "Freunde")
def ceil05(v): return math.ceil(_jr(v / FS["rund"] * 1e9) / 1e9) * FS["rund"]  # wie AUFRUNDEN(x/0.05;0)*0.05 im Rechnungstool
# Engineering-Zeit und reine Dateien («nur Modell/STEP/STL/Slice») – gleiche Regel wie engZ/zusatzR/zusatzS in index.html
NUR = {"modell": "3D-Modell (Datei)", "step": "STEP-Datei", "stl": "STL-Datei", "slice": "Druckdatei (Slice)"}
ENG_AB = "2026-12-23"; ANP_AB = "2026-12-23"
CADF = re.compile(r"\.(ipt|iam|step|stp|iges|igs|stl|3mf|obj|f3d|sldprt|sldasm|dwg|dxf|x_t|sat)$", re.I)
def nur_d(p): return p.get("nur") if isinstance(p.get("nur"), str) and p["nur"] in NUR and not (p.get("positionen") or []) else None  # sobald Teile zum Drucken da sind, ist es ein normaler Auftrag
def vk_fix(p): v = p.get("verkaufspreis"); return None if v in (None, "") else _n(v)
def _gz(v): v = float(v); return int(v) if v.is_integer() else v
def eng_z(p):
    t = ptyp(p); h = _nz(p.get("eng")); h = _jr(h * 100) / 100 if 0 < h <= 1000 else 0
    s = _nz(p.get("eng_satz")) if p.get("eng_satz") not in (None, "") else float("nan"); eig = _jr(s * 100) / 100 if 0 <= s <= 1000 else None
    if not h > 0 or (eig is None and not nur_d(p) and re.match("Material|Nur Filament", t)): return None  # ohne Lohn: Engineering nur mit eigenem Stundensatz
    satz = _jr((eig if eig is not None else FS["eng_g"] if t.startswith("Gewerblich") else FS["eng_f"]) * 100) / 100
    return dict(h=_gz(h), eig=None if eig is None else _gz(eig), satz=satz, txt="Engineering, %s h à CHF %.2f" % (_gz(h), satz), preis=_jr(ceil05(h * satz) * 100) / 100)
def zusatz(p):
    n = nur_d(p); fix = vk_fix(p); e = eng_z(p)
    return [{"beschreibung": NUR[n] + " (Fixpreis)", "menge": 1, "preis": _gz(_jr(fix * 100) / 100)}] if n and fix is not None else [] if fix is not None or not e else [{"beschreibung": e["txt"], "menge": 1, "preis": _gz(e["preis"])}]  # Fixpreis: Engineering ist inbegriffen
def zusatz_sig(p):
    z = zusatz(p); fix = vk_fix(p); e = eng_z(p)
    return [[nur_d(p), 0 if fix is not None else e["h"], None if fix is not None else e["eig"], [x["beschreibung"] for x in z]]] if z else []
def _zuerich(ms):
    from zoneinfo import ZoneInfo
    return datetime.fromtimestamp(int(ms) / 1000, ZoneInfo("Europe/Zurich"))
def eng_wartet(p, now):
    """Die erste Offerte wartet auf Claudes Schätzung (täglich 19:17) oder die eigene Zahl, längstens bis zum nächsten 20 Uhr danach (wie engWartet)."""
    if p.get("eng_quelle") != "richtwert" or vk_fix(p) is not None or not eng_z(p): return False
    from datetime import timedelta
    d = _zuerich((_betr(p.get("eng_t")) or 0) + 45 * 60000); b = d.replace(hour=20, minute=0, second=0, microsecond=0)
    if b <= d: b += timedelta(days=1)
    return _zuerich(now) < b
def eng_richt(p, d):
    """Richtwert der Engineering-Zeit (wie engRicht): Slice 0.25 h, Modell/STEP/STL 1 h (0.25 h, wenn der Kunde schon eine CAD- oder Netzdatei bringt). Gedruckte Teile nur, wenn das Modell selbst konstruiert wurde."""
    if p.get("eng") is not None or p.get("eng_quelle") or p.get("geloescht") or not rg_faehig(p) or str(p.get("erstellt") or "") < ENG_AB or p.get("offerte_nr") or p.get("rechnung_nr"): return None
    x = next((y for y in d.get("inputs") or [] if isinstance(y, dict) and not y.get("geloescht") and (y.get("projekt_id") == p.get("id") or (p.get("eingabe_id") and y.get("id") == p["eingabe_id"]))), {})
    n = nur_d(p); L = lambda k: [e for e in x.get(k) or [] if isinstance(e, dict)] if isinstance(x.get(k), list) else []; pf = lambda e: str(e.get("pfad") or e.get("name") or "")
    da = {pf(e) for e in L("dateien")}; mit = any(CADF.search(f) for f in da)
    return 0.25 if n == "slice" else (0.25 if mit else 1) if n else 1 if not mit and any(e.get("von") != "Upload" and pf(e) not in da and CADF.search(pf(e)) for e in L("modelle")) else None
def pl_x(x):
    """Gehört der Eintrag zu einer Druckplatte? Dann steht jede Farbe der Platte als eigener Eintrag da, zusammengehalten über pl.k (wie plX in index.html)."""
    q = x.get("pl") if isinstance(x, dict) else None
    return q if isinstance(q, dict) and isinstance(q.get("k"), str) and q["k"] else None
def pl_zeilen(pos, zus=0):
    """Zeilen für Offerte und Rechnung: jedes Teil einzeln, auch wenn mehrere auf einer Platte liegen. Höchstens 12: sonst wird zuerst die Platte mit den meisten Teilen zu einer Zeile (genau gleich wie plZeilen in index.html)."""
    G = []; M = {}
    for x in pos:
        q = pl_x(x); k = q["k"] + "|" + str(int(_n(x.get("anzahl")) or 1)) if q else None
        if k is None: G.append([x])
        elif k in M: M[k].append(x)
        else: M[k] = [x]; G.append(M[k])
    Z = []
    for g in G:
        x = g[0]; n = _n(x.get("anzahl")) or 1
        if not pl_x(x): z = [{"teil": str(x.get("teil") or "Teil"), "n": n, "s": 1, "m": [(x, _n(x.get("gramm")), _n(x.get("minuten")))]}]; Z.append((z, z)); continue
        O = {}; ok = True
        for y in g:
            o = pl_x(y).get("o")
            if not isinstance(o, list) or not o: ok = False; break
            for q in o:
                if not (isinstance(q, list) and len(q) == 3 and isinstance(q[0], str) and q[0].strip(WS) and _n(q[1]) >= 1 and _n(q[2]) >= 0): ok = False; break
                e = O.setdefault(q[0], {"st": _n(q[1]), "m": []})
                if _n(q[2]) > 0: e["m"].append((y, _n(y.get("gramm")) * _n(q[2]) / e["st"], _n(y.get("minuten")) * _n(q[2]) / e["st"]))
            if not ok: break
        ok = ok and all(e["m"] for e in O.values())
        grob = [{"teil": ", ".join(O) if ok else str(pl_x(x).get("n") or x.get("teil") or "Teil"), "n": n, "s": sum(e["st"] for e in O.values()) if ok else 1, "m": [(y, _n(y.get("gramm")), _n(y.get("minuten"))) for y in g]}]
        Z.append(([{"teil": k, "n": n * e["st"], "s": 1, "m": e["m"]} for k, e in O.items()] if ok else grob, grob))
    f = [z[0] for z in Z]
    while sum(len(z) for z in f) + zus > 12:
        i = max(range(len(f)), key=lambda i: (len(f[i]), -i)) if f else 0
        if not f or len(f[i]) < 2: break
        f[i] = Z[i][1]
    return [z for l in f for z in l]
def pl_text(z, t):
    """Beschreibung einer Zeile (wie plText in index.html)."""
    m = z["m"]; x = m[0][0]
    suf = " (" + (" ".join(v for v in [x.get("material"), x.get("farbe")] if v) if len(m) == 1 else "/".join(dict.fromkeys(str(y.get("material")) for y, _, _ in m if y.get("material"))) + ", %d Farben" % len(m)) + (", %d g" % _jr(sum(g for _, g, _ in m)) if t == "Nur Filament" else "") + ")"
    tl = z["teil"]
    return (tl[:max(20, 89 - len(suf))] + "…" if len(tl) + len(suf) > 90 else tl) + suf
def ready(p):
    if nur_d(p): return bool(zusatz(p))
    pos = [x for x in (p.get("positionen") or []) if (_n(x.get("anzahl")) or 1) > 0]
    return 0 < len(pos) and len(pl_zeilen(pos, len(zusatz(p)))) + len(zusatz(p)) <= 12 and all(_n(x.get("gramm")) > 0 for x in pos)
def fix_rest(P, M, D):
    """Rest eines Fixpreises (D Rappen) auf Stückpreise verteilen – genau gleich wie fixRest in der App."""
    n = len(P)
    if not all(isinstance(m, int) for m in M): return None
    def ok(i, a): return P[i] + a > (0 if P[i] > 0 else -1)
    if M[n - 1] == 1 and ok(n - 1, D):
        r = [0] * n; r[n - 1] = D; return r
    for st in ([5, 1] if D % 5 == 0 else [1]):
        best = [None]
        def take(idx, av):
            c = [max(abs(v) for v in av), sum(abs(v) for v in av), len(idx)] + list(idx)
            if best[0] is None or c < best[0][0]:
                r = [0] * n
                for k, i in enumerate(idx): r[i] = av[k]
                best[0] = (c, r)
        for i in range(n):
            if D % (M[i] * st) == 0:
                a = D // M[i]
                if ok(i, a): take([i], [a])
        if not best[0]:
            K = 20 if st == 5 else 100
            for i in range(n):
                for j in range(i + 1, n):
                    for k in range(-K, K + 1):
                        if not k: continue
                        ai = k * st; rem = D - M[i] * ai
                        if rem % (M[j] * st) != 0: continue
                        aj = rem // M[j]
                        if not aj or abs(aj) > K * st or not ok(i, ai) or not ok(j, aj): continue
                        take([i, j], [ai, aj])
        if not best[0]:
            K = 6 if st == 5 else 30
            for i in range(n):
                for j in range(i + 1, n):
                    for l in range(j + 1, n):
                        for k1 in range(-K, K + 1):
                            if not k1: continue
                            for k2 in range(-K, K + 1):
                                if not k2: continue
                                ai = k1 * st; aj = k2 * st; rem = D - M[i] * ai - M[j] * aj
                                if rem % (M[l] * st) != 0: continue
                                al = rem // M[l]
                                if not al or abs(al) > K * st or not ok(i, ai) or not ok(j, aj) or not ok(l, al): continue
                                take([i, j, l], [ai, aj, al])
        if best[0]: return best[0][1]
    for st in ([5, 1] if D % 5 == 0 else [1]):
        r = fix_vert(P, M, D, st, ok)
        if r: return r
    for st in ([5, 1] if D % 5 == 0 else [1]):  # lösbar, aber für die Gruppensuche zu gross (z. B. CHF 259.15): exakte Restklassen-Suche
        r = fix_exakt(P, M, D, st, ok)
        if r: return r
    return None
def fix_exakt(P, M, D, st, ok):
    """Exakte Verteilung – genau gleich wie fixExakt in der App (kürzester Weg über die Reste modulo der kleinsten Stückzahl, Rest auf die Positionen mit dieser Stückzahl)."""
    n = len(P)
    if not n or n > 12 or D % st != 0 or not all(isinstance(v, int) and v > 0 for v in M): return None
    d = D // st; m = min(M)
    if m > 20000: return None
    I0 = [i for i in range(n) if M[i] == m]
    def lo(i):
        k = 0
        while k > -1e6 and ok(i, (k - 1) * st): k -= 1
        return k
    verbot = set()
    for _ in range(4 * n + 1):
        INF = float("inf"); dist = [INF] * m; via = [None] * m; dist[0] = 0; q = [(0, 0)]
        while q:
            q.sort(key=lambda t: t[0]); v, k = q.pop(0)
            if v != dist[k]: continue
            for i in range(n):
                if M[i] % m == 0: continue
                for sg in (1, -1):
                    if (i, sg) in verbot: continue
                    j = (k + sg * M[i]) % m
                    if v + 1 < dist[j]: dist[j] = v + 1; via[j] = (i, sg, k); q.append((v + 1, j))
        r0 = d % m
        if dist[r0] == INF: return None
        a = [0] * n; k = r0
        while k != 0:
            i, sg, k0 = via[k]; a[i] += sg; k = k0
        bad = next((i for i, v in enumerate(a) if v != 0 and not ok(i, v * st)), -1)
        if bad >= 0: verbot.add((bad, 1 if a[bad] > 0 else -1)); continue
        tot = d - sum(v * M[i] for i, v in enumerate(a))
        if tot % m: return None
        rest = tot // m; c = len(I0); x = [0] * c
        if rest >= 0:
            qq = rest // c; rr = rest - qq * c
            x = [qq + (1 if j < rr else 0) for j in range(c)]
        else:
            amt = -rest; cap = [-lo(i) for i in I0]
            if sum(cap) < amt:
                f0 = next((i for i, v in enumerate(a) if v != 0), -1)
                if f0 < 0: return None
                verbot.add((f0, 1 if a[f0] > 0 else -1)); continue
            L0, L1 = 0, amt
            while L0 < L1:
                mid = (L0 + L1) // 2
                if sum(min(v, mid) for v in cap) >= amt: L1 = mid
                else: L0 = mid + 1
            used = 0
            for j in range(c): x[j] = -min(cap[j], L0 - 1 if L0 - 1 > 0 else 0); used -= x[j]
            left = amt - used
            for j in range(c):
                if left <= 0: break
                if cap[j] >= L0 and L0 > 0: x[j] -= 1; left -= 1
            if left != 0: return None
        for j, i in enumerate(I0): a[i] = x[j]
        out = [v * st for v in a]
        return out if all(ok(i, v) for i, v in enumerate(out)) and sum(v * M[i] for i, v in enumerate(out)) == D else None
    return None
def fix_vert(P, M, D, st, ok):
    """Rest auf beliebig viele Positionen verteilen – genau gleich wie fixVert in der App (Gruppen, Binärsuche, gleichmässig)."""
    n = len(P)
    if not n or n > 12: return None
    def lo0(i):
        k = 0
        while k > -1000000 and ok(i, (k - 1) * st): k -= 1
        return k
    L = [lo0(i) for i in range(n)]
    grp = []
    for i in range(n):
        g = next((x for x in grp if x["m"] == M[i] and x["lo"] == L[i]), None)
        if g is None: g = {"m": M[i], "lo": L[i], "ix": []}; grp.append(g)
        g["ix"].append(i)
    SM = sum(M)
    if not SM: return None
    def dp(t):
        mp = {0: (0, [])}
        for gk, g in enumerate(grp):
            c = len(g["ix"]); a = c * max(g["lo"], -t); b = c * t; nm = {}
            if gk == len(grp) - 1:  # letzte Gruppe direkt ausrechnen
                bst = None
                for sm, (cc, KK) in mp.items():
                    z = D - sm; dv = g["m"] * st
                    if z % dv != 0: continue
                    K = z // dv
                    if K < a or K > b: continue
                    c2 = cc + abs(K)
                    if bst is None or c2 < bst[0]: bst = (c2, KK + [K])
                return bst
            if len(mp) * (b - a + 1) > 2000000: return "gross"  # Rechenaufwand begrenzen (gleiche Grenze wie die App)
            for sm, (cc, KK) in mp.items():
                for K in range(a, b + 1):
                    s2 = sm + g["m"] * K * st; c2 = cc + abs(K); e = nm.get(s2)
                    if e is None or c2 < e[0]: nm[s2] = (c2, KK + [K])
            if len(nm) > 200000: return "gross"
            mp = nm
        return mp.get(D)
    lo = max(1, -(-abs(D) // (st * SM))); hi = max(lo, -(-abs(D) // st) + max(M) + 1)
    if hi > 200000: return None
    t = lo; prev = lo - 1; best = None
    while True:  # von unten verdoppeln (wie die App)
        r = dp(t)
        if r == "gross": return None
        if r: best = r; break
        if t >= hi: return None
        prev = t; t = min(hi, t * 2)
    hi = t; lo = prev + 1
    while lo < hi:
        mid = (lo + hi) // 2; r = dp(mid)
        if r and r != "gross": hi = mid; best = r
        else: lo = mid + 1
    out = [0] * n
    for k, g in enumerate(grp):
        K = best[1][k]; c = len(g["ix"]); q = int(K / c); r = K - q * c; sg = (r > 0) - (r < 0)
        for j, i in enumerate(g["ix"]): out[i] = (q + (sg if j < abs(r) else 0)) * st
    return out if all(ok(i, v) for i, v in enumerate(out)) and sum(v * M[i] for i, v in enumerate(out)) == D else None
def fix_voll(P, M, T, frei): return fix_voll0(P, M, T, frei, 1) or fix_voll0(P, M, T, frei, 0)  # Stückpreis 0 nur, wenn es sonst keine genaue Aufteilung gibt (nie darunter)
def fix_voll0(P, M, T, frei, mi):
    """Vollständige Suche – genau gleich wie fixVoll in der App. Rückgabe (Stückpreise in Rappen, Rundungsausgleich) oder None."""
    n = len(P)
    if not n or not all(isinstance(v, int) and v > 0 for v in M) or T < 0: return None
    m = min(M); INF = float("inf")
    if m > 20000: return None
    N = [INF] * m; via = [-1] * m; N[0] = 0
    for i in range(n):
        c = M[i]; d = math.gcd(m, c)
        if c % m == 0: continue
        for r in range(d):
            v = min(N[r::d])
            if v == INF: continue
            for _ in range(2 * m // d):
                w = v + c; z = w % m
                if w < N[z]: N[z] = w; via[z] = i; v = w
                else: v = N[z]
    unter = lambda k: [max(mi if p > 0 else 0, p * k // 100) for p in P]
    rest = lambda b: T - sum(v * M[i] for i, v in enumerate(b))
    def luft(R):
        if R < 0: return None
        e = z = None
        for r in range(m):
            if N[r] > R: continue
            x = (R - r) % m
            if e is None or x < e: e = x; z = r
        return None if e is None else (e, z)
    g = luft(rest(unter(0)))
    if not g or (g[0] > 0 and not frei): return None
    for k in range(100, -1, -1):
        b = unter(k); R = rest(b); l = luft(R)
        if not l or l[0] != g[0]: continue
        q = list(b); v = N[l[1]]; r = l[1]; x = (R - l[0] - v) // m
        while v > 0:
            i = via[r]; q[i] += 1; v -= M[i]; r = v % m
        I0 = [i for i in range(n) if M[i] == m]; qq = x // len(I0); rr = x - qq * len(I0)
        for j, i in enumerate(I0): q[i] += qq + (1 if j < rr else 0)
        return q, l[0]
    return None
def _nz(v):  # nur echte Zahl oder Zahlentext, sonst NaN (wie nurZahl in index.html)
    try: return float(v) if (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and re.fullmatch(r"\s*[-+]?\d+(\.\d+)?\s*", v, re.A)) else float("nan")
    except Exception: return float("nan")
def stk_ok(v): return v is None or v == "" or (_nz(v).is_integer() and _nz(v) >= 1)  # leer = 1, sonst ganze Zahl ab 1 (wie stkOk in index.html)
def vk_ok(v): return v is None or v == "" or 0 <= _nz(v) < float("inf")  # Fixpreis leer oder ab 0
def zahl_neg(v): return v is not None and v != "" and not 0 <= _nz(v) < float("inf")
def positionen(p, fil, alt=False):  # alt: Formel bis 202612220454 (Preis der Spule, «Nur Filament» ohne Zuschlag), nur zum Erkennen laufender Aufträge
    pos = p.get("positionen") or []
    if zahl_neg(p.get("eng")) or _n(p.get("eng")) > 1000 or zahl_neg(p.get("eng_satz")) or _n(p.get("eng_satz")) > 1000: raise ValueError("Engineering-Zeit oder -Satz ungültig – 0 bis 1000 eintragen, oder leer lassen")
    if nur_d(p):
        if not vk_ok(p.get("verkaufspreis")): raise ValueError("Fixpreis ungültig – 0 oder mehr eintragen, oder leer lassen")
        z = zusatz(p)
        if not z: raise ValueError("Fixpreis oder Engineering-Zeit fehlt – eines von beiden eintragen")
        return z
    if not pos: raise ValueError("Keine Teile im Projekt")  # gleiche Prüfungen wie invPositions in der App
    f0 = [str(x.get("teil")) for x in pos if not stk_ok(x.get("anzahl")) or zahl_neg(x.get("minuten"))]
    if f0: raise ValueError("Stückzahl oder Druckzeit ungültig bei: " + ", ".join(f0) + " – ganze Stückzahl ab 1 eintragen")
    if not vk_ok(p.get("verkaufspreis")): raise ValueError("Fixpreis ungültig – 0 oder mehr eintragen, oder leer lassen")
    miss = [str(x.get("teil")) for x in pos if not _n(x.get("gramm")) > 0]
    if miss: raise ValueError("Gramm fehlen bei: " + ", ".join(miss) + " – zuerst slicen oder eintragen")
    zus = zusatz(p); Z = pl_zeilen(pos, len(zus))
    if len(Z) + len(zus) > 12: raise ValueError("Mehr als 12 Positionen (Teile und Engineering) – das Rechnungstool fasst höchstens 12" if zus else "Mehr als 12 Teile – das Rechnungstool fasst höchstens 12 Positionen")
    msatz = FS["masch_g"] if ptyp(p).startswith("Gewerblich") and not alt else FS["masch"]; alt = alt is True  # alt=3: heutige Formel mit dem früheren Maschinensatz (bis 202612231059)
    t = ptyp(p); stk = sum(z["n"] * z["s"] for z in Z); rows = []  # Teile, auch wenn eine Platte zu einer Zeile zusammengefasst ist
    for z in Z:
        filk = 0.0; kst = 0.0
        for x, g, mi in z["m"]:
            kg = _kgx(fil, x) if alt else kg_satz(x.get("material")); h = mi / 60 if mi else g / FS["gph"]
            filk += g / 1000 * kg; kst += h * FS["kw"] * FS["strom"] + h * msatz
        kost = (filk + kst) * (1 + FS["fehl"])  # Zuschlag auf Material, Strom und Maschine – wie Spalte L im Rechnungstool
        arb = z["s"] * (FS["nach"] + FS["einr"] / stk) / 60  # pro Teil
        u = (filk if alt else filk * (1 + FS["fehl"])) if t == "Nur Filament" else kost if t == "Material (ohne Lohn)" else kost + arb * FS["freunde"] if t == "Freunde" else kost + arb * FS["gewerbe"]
        if t == "Gewerblich + Marge": u *= 1 + FS["marge"]
        rows.append({"beschreibung": pl_text(z, t), "menge": z["n"], "u": u})
    vk = p.get("verkaufspreis"); fix = _n(vk) if vk not in (None, "") else None
    if fix is not None:
        su = sum(r["u"] * r["menge"] for r in rows) or 1
        for r in rows: r["preis"] = _jr(_jr(r["u"] * fix / su * 20 * 1e9) / 1e9) / 20  # wie die App: Rechenungenauigkeit vor dem Runden entfernen
        T = _jr(fix * 100); P = [_jr(r["preis"] * 100) for r in rows]; M = [int(r["menge"]) if float(r["menge"]).is_integer() else r["menge"] for r in rows]
        D = T - sum(P[i] * M[i] for i in range(len(rows)))
        def voll():  # letzte Stufe: findet jede überhaupt mögliche Aufteilung (wie fixVoll in der App)
            v = fix_voll(P, M, T, len(rows) < 12)
            if not v: return False
            for i, q in enumerate(v[0]): rows[i]["preis"] = q / 100
            if v[1]: rows.append({"beschreibung": "Rundungsausgleich", "menge": 1, "preis": v[1] / 100})
            return True
        if D:
            a = fix_rest(P, M, D)
            if a:
                for i, v in enumerate(a): rows[i]["preis"] = (P[i] + v) / 100
            elif D > 0 and len(rows) < 12: rows.append({"beschreibung": "Rundungsausgleich", "menge": 1, "preis": D / 100})
            elif D < 0 and len(rows) < 12 and all(isinstance(m, int) for m in M):  # Stückpreis leicht senken, Rest als positiver Ausgleich (wie die App)
                wb = None
                for i in range(len(rows)):
                    r = -((D) // M[i]); d2 = D + M[i] * r
                    if P[i] - r > 0 and (wb is None or d2 < wb[2] or (d2 == wb[2] and r < wb[1])): wb = (i, r, d2)
                if not wb and voll(): wb = "voll"
                if not wb: raise ValueError("Fixpreis lässt sich mit diesen Teilen (höchstens 12 Positionen) nicht ohne negative Stückpreise auf den Rappen genau verteilen (Rest CHF %.2f) – Fixpreis leicht anpassen" % (D / 100))
                if wb != "voll": rows[wb[0]]["preis"] = (P[wb[0]] - wb[1]) / 100
                if wb != "voll" and wb[2]: rows.append({"beschreibung": "Rundungsausgleich", "menge": 1, "preis": wb[2] / 100})
            elif not voll(): raise ValueError("Fixpreis lässt sich mit diesen Teilen (höchstens 12 Positionen) nicht ohne negative Stückpreise auf den Rappen genau verteilen (Rest CHF %.2f) – Fixpreis leicht anpassen" % (D / 100))
    else:
        for r in rows: r["preis"] = ceil05(r["u"])
    def num(v): return int(v) if float(v).is_integer() else v
    return [{"beschreibung": r["beschreibung"], "menge": num(r["menge"]), "preis": num(_jr(r["preis"] * 100) / 100)} for r in rows] + zus
def sig(p, fil=None, alt=False):
    def num(v): v = _n(v); return int(v) if v.is_integer() else v
    pos = p.get("positionen") or []
    try: pr = [r["preis"] for r in positionen(p, fil or [], alt)]
    except Exception: pr = None
    alt = alt is True
    a = [[[x.get("teil"), x.get("material"), x.get("farbe"), num(x.get("gramm")), num(_n(x.get("anzahl")) or 1), num(x.get("minuten"))] + ([[[pl_text(z, ptyp(p)), num(z["n"])] for z in pl_zeilen(pos, len(zusatz(p)))]] if i == 0 and any(pl_x(y) for y in pos) else []) for i, x in enumerate(pos)], ptyp(p), (num(p.get("verkaufspreis")) if isinstance(p.get("verkaufspreis"), float) else p.get("verkaufspreis")),
         [num(_jr((_kgx(fil or [], x) if alt else kg_satz(x.get("material"))) * 100) / 100) for x in pos], pr]  # inkl. Kilopreis und der daraus berechneten Stückpreise (wie die App)
    return json.dumps(a + (zusatz_sig(p) if pr is not None else []), ensure_ascii=False, separators=(",", ":"))
def rg_faehig(p):  # nur echte Kundenaufträge – eigene Projekte und Geschenke nie
    return p.get("typ") == "Kundenauftrag" or (bool(str(p.get("kunde") or "").strip()) and p.get("typ") not in ("Eigenes", "Geschenk"))
def _tag(ms):  # Kalendertag in der Schweiz (nicht UTC: sonst gilt ein Fehler kurz nach Mitternacht als «vom Vortag»)
    from zoneinfo import ZoneInfo
    return datetime.fromtimestamp(int(ms) / 1000, ZoneInfo("Europe/Zurich")).strftime("%Y-%m-%d")
def fehler_erledigt(p):
    """Ein Fehler gilt nur als erledigt, wenn NACH ihm der betroffene Beleg neu entstanden ist (Offerte-Fehler: neuere Offerte, Rechnung-Fehler: neuere Rechnung)."""
    fe = str(p.get("rg_fehler") or ""); t = p.get("rg_fehler_t")
    if not t: return ("Offerte" not in fe or p.get("offerte_nr")) and bool(p.get("rechnung_nr"))
    tag = _tag(t)
    if "Offerte" in fe and not str(p.get("offerte_datum") or "") > tag: return False
    if ("Rechnung" in fe or "Offerte" not in fe) and not str(p.get("rechnung_datum") or "") > tag: return False
    return True
def _kn(v):  # Kundenname vergleichen – gleiche Regel wie kn in index.html
    import unicodedata
    s = re.sub(r"[\t-\r \xa0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000\ufeff]+", " ", unicodedata.normalize("NFC", str(v or ""))).strip(" ")
    return s.lower().replace("ß", "ss").replace("ς", "σ")
def _da(v): return not (v is None or v == "" or v is False or (isinstance(v, (int, float)) and v == 0))  # vorhanden wie in JavaScript ({} und [] gelten als vorhanden)
def _nr(v): return v.strip(WS) if isinstance(v, str) else (str(int(v)) if isinstance(v, (int, float)) and not isinstance(v, bool) and v == v and 0 <= v <= 9007199254740991 and int(v) == v else "")  # Belegnummer: nur Text oder eine genau darstellbare ganze Zahl (wie rgNr)
RG_FREI = dict(rg_anfrage=None, rg_art=None, rg_anfrage_sig=None, rg_anfrage_total=None, rg_anfrage_nr=None, rg_anfrage_of_nr=None, rg_anfrage_rid=None, rg_anfrage_kunde=None, rg_anfrage_fp=None, rg_anfrage_fehlt=None)
def fe_rest(fe, art): return [x for x in str(fe or "").split(" · ") if x and ((art == "offerte" and re.match(r"Rechnung\b", x)) or (art == "rechnung" and re.match(r"Offerte\b", x)))]  # Fehler des nicht angeforderten Belegs bleibt stehen
def rg_fp(l):
    """Inhalt der Beleg-Positionen (wie rgFp in index.html): unterscheidet Anfragen mit gleichem Betrag. None = nicht mitgeschickt, "ungültig" = leer, Menge 0, Preis oder Text fehlt – bestätigt nie eine Anfrage."""
    if l is None: return None
    if isinstance(l, dict): l = [l]
    if not isinstance(l, list) or not l: return "ungültig"
    num = lambda v: int(v) if float(v).is_integer() else float(v); z = []
    for r in l:
        if not isinstance(r, dict) or not isinstance(r.get("beschreibung"), str) or not r["beschreibung"].strip(WS): return "ungültig"
        m = _betr(r.get("menge")); c = _betr(r.get("preis"))
        if m is None or not m > 0 or c is None: return "ungültig"
        z.append([r["beschreibung"].strip(WS), num(m), _jr(c * 100)])
    return json.dumps(z, ensure_ascii=False, separators=(",", ":"))
def rg_sig_fp(s0):
    """Positionen, die zu einer Signatur gehören (wie rgSigFp in index.html): Signatur und Positionen einer Rückmeldung müssen einander entsprechen."""
    try:
        s = json.loads(s0)
        if not isinstance(s, list) or not isinstance(s[0], list) or not isinstance(s[4], list): return None
        t = s[1]; R = []; num = lambda v: int(v) if float(v).is_integer() else float(v)
        x5 = s[5][3] if len(s) > 5 and isinstance(s[5], list) and len(s[5]) > 3 and isinstance(s[5][3], list) else None
        pz = s[0][0][6] if s[0] and len(s[0][0]) > 6 and isinstance(s[0][0][6], list) else None; nz = len(pz if pz is not None else s[0])  # Druckplatten: die Zeilen stehen schon fertig da
        if len(s) > 5 and (x5 is None or len(s[4]) != nz + len(x5)): return None
        if len(s) <= 5 and len(s[4]) not in (nz, nz + 1): return None
        for i, z in enumerate(pz or []): R.append([str(z[0]).strip(WS), num(z[1]), _jr(float(s[4][i]) * 100)])
        for i, x in enumerate(s[0] if pz is None else []):
            suf = " (" + " ".join(str(v) for v in [x[1], x[2]] if v) + (", %d g" % _jr(float(x[3])) if t == "Nur Filament" else "") + ")"; tl = str(x[0] or "Teil")
            R.append([((tl[:max(20, 89 - len(suf))] + "…" if len(tl) + len(suf) > 90 else tl) + suf).strip(WS), num(x[4]), _jr(float(s[4][i]) * 100)])
        for b in x5 or []: R.append([str(b).strip(WS), 1, _jr(float(s[4][len(R)]) * 100)])
        if x5 is None and len(s[4]) == len(R) + 1: R.append(["Rundungsausgleich", 1, _jr(float(s[4][-1]) * 100)])
        return json.dumps(R, ensure_ascii=False, separators=(",", ":"))
    except Exception: return None
def rg_belegt(d, p, neu):
    """Gehört die zurückgemeldete Nummer schon jemand anderem? (wie rgBelegt in index.html)"""
    def f(nr, art):
        F = "rechnung_nr" if art == "rg" else "offerte_nr"; k = _kn(p.get("kunde")); pr = [o for o in (d.get("projects") or []) if isinstance(o, dict)]
        if art == "rg":
            z = [i for i in (d.get("invoices") or []) if isinstance(i, dict) and not i.get("geloescht") and _nr(i.get("nr")) == nr]
            fremd = next((i for i in z if _kn(i.get("kunde")) and _kn(i.get("kunde")) != k), None)
            if fremd: return fremd.get("kunde")  # auch wenn dieselbe Nummer zusätzlich ohne oder mit dem eigenen Kunden im Journal steht: nicht eindeutig
            if neu:
                for i in z:
                    m = re.search(r"Hub-Auftrag (\S+)", str(i.get("bemerkung") or "")); o = next((o for o in pr if m and o.get("id") == m.group(1) and o.get("id") != p.get("id")), None)
                    if o: return "Projekt «%s»" % o.get("name")
        o = next((o for o in pr if not o.get("geloescht") and o.get("id") != p.get("id") and _nr(o.get(F)) == nr and (neu or _kn(o.get("kunde")) != k)), None)
        return None if not o else (o.get("kunde") if _kn(o.get("kunde")) != k else "Projekt «%s»" % o.get("name"))
    return f
def _erst(p):
    m = re.match(r"^pr([0-9a-z]{6,})$", str(p.get("id") or ""))
    return int(m.group(1), 36) if m else RG_AB if str(p.get("erstellt") or "") >= ENG_AB and re.match(r"^pr-(in|eg)", str(p.get("id") or "")) else 0  # Aufträge aus einer Eingabe tragen deren Nummer: dort zählt das Anlagedatum
def ord_teil(s):
    """Der Auftrag selbst aus einer Signatur, ohne Sätze und Preise (wie ordTeil in index.html)."""
    try:
        a = json.loads(s); t = lambda v: str(v if v is not None else "").strip(WS); z = lambda v: None if v in (None, "") else float(v)
        if not isinstance(a, list) or not isinstance(a[0], list): return None
        return json.dumps([[[t(x[0]), t(x[1]), t(x[2]), _n(x[3]), _n(x[4]) or 1.0, _n(x[5])] for x in a[0]], t(a[1]), z(a[2]), [a[5][0], z(a[5][1]), z(a[5][2])] if len(a) > 5 and isinstance(a[5], list) else None], ensure_ascii=False)
    except Exception: return None
def rg_anp(p, d, fil):
    """Bestehende Belege automatisch anpassen? Nur wenn sich am Auftrag selbst etwas geändert hat, nie wegen geänderter Sätze (wie rgAnp in index.html). None = nein."""
    if p.get("geloescht") or not rg_faehig(p) or not str(p.get("kunde") or "").strip() or p.get("rg_auto_aus") or p.get("rg_anfrage") or p.get("rg_laeuft") or p.get("rg_storno_offen") or not ready(p): return None
    try: positionen(p, fil)
    except ValueError: return None
    s = sig(p, fil); o = ord_teil(s)
    def anders(nr, s0, tag): a = ord_teil(s0) if _nr(nr) and str(tag or "") >= ANP_AB else None; return a is not None and a != o
    s_of = p.get("rg_sig_of") if p.get("rg_sig_of") is not None else p.get("rg_sig"); s_rg = p.get("rg_sig_rg") if p.get("rg_sig_rg") is not None else p.get("rg_sig")
    of = anders(p.get("offerte_nr"), s_of, p.get("offerte_datum")); rg = anders(p.get("rechnung_nr"), s_rg, p.get("rechnung_datum"))
    if not of and not rg: return None
    nr = _nr(p.get("rechnung_nr")); J = [i for i in d.get("invoices") or [] if isinstance(i, dict) and not i.get("geloescht") and _nr(i.get("nr")) == nr] if nr else []
    if any(_kn(i.get("kunde")) and _kn(i.get("kunde")) != _kn(p.get("kunde")) for i in J): return None  # Nummer steht auch bei einem anderen Kunden: nie automatisch
    return dict(art="beide" if of and rg else "offerte" if of else "rechnung", bezahlt=any(i.get("bezahlt_am") for i in J), sig=s)
def _rg_meldung(p, titel, text, stufe, was): RG_MELD.append(dict(id="ra-%s-%s" % (p["id"], was), t=int(time.time() * 1000), quelle="app", geraet="github", titel=titel, text=text, stufe=stufe, link="#auftraege", projekt=str(p["id"])))
def anp_text(p, of, rg):
    """Gleiche Nummer neu erstellt: alten und neuen Betrag nennen (wie rgAnpTxt). None = neuer Beleg."""
    L = []
    for l, b, nr, alt in (("Offerte", of, p.get("offerte_nr"), p.get("offerte_betrag")), ("Rechnung", rg, p.get("rechnung_nr"), p.get("rechnung_betrag"))):
        if not b: continue
        if not nr or _nr(b["nr"]) != _nr(nr): return None
        a = _betr(alt); L.append("%s %s: %s" % (l, b["nr"], "CHF %.2f (gleicher Betrag)" % b["total"] if a is None or abs(a - b["total"]) < 0.005 else "CHF %.2f → CHF %.2f" % (a, b["total"])))
    return ("🔄 " + ("Offerte und Rechnung" if of and rg else "Rechnung" if rg else "Offerte") + " angepasst", "%s · %s – %s" % (p.get("kunde") or "", p.get("name"), " · ".join(L))) if L else None
def meld_speichern(w):
    """Mitteilungen dieses Laufs anhängen (gleiche Datei wie das Verteilen). Scheitert es, bleibt der Beleg trotzdem richtig."""
    rel = "00_HUB/System/mitteilungen/github.json"
    for _ in range(4):
        if not RG_MELD: return
        f = os.path.join(w, "meld.json"); m = get_v(rel, f); L = []
        if m:
            L = json.load(open(f, encoding="utf-8-sig"))
            if not isinstance(L, list): return  # beschädigt: nie überschreiben
        ids = {e.get("id") for e in L if isinstance(e, dict)}; L = (L + [e for e in RG_MELD if e["id"] not in ids])[-200:]; f2 = os.path.join(w, "meld2.json"); json.dump(L, open(f2, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        try: put(rel, f2, m.get("eTag") if m else None, **({} if m else {"neu": True})); RG_MELD.clear(); return
        except RuntimeError as e:
            if str(e) != "geändert": raise
RG_ARTEN = ("offerte", "rechnung", "beide")
RG_WID = "Der wartende Auftrag ans Rechnungstool ist widersprüchlich (Positionen passen nicht zum Projekt) – zurückgezogen, ein neuer folgt automatisch."
def _betr(v):
    try:
        if v is None or v == "" or isinstance(v, bool): return None
        if not (isinstance(v, (int, float)) or (isinstance(v, str) and re.fullmatch(r"[-+]?\d+(\.\d+)?", v.strip(WS), re.A))): return None  # wie rgBetr in index.html
        x = float(v.strip(WS) if isinstance(v, str) else v); return x if x == x and abs(x) != float("inf") else None
    except Exception: return None
def _wahr(v): return not (v is None or v is False or (isinstance(v, (int, float)) and v == 0) or v == "")  # «vorhanden» wie in der App: auch [] und {} zählen als (fremder) Wert
def _hat(e): return isinstance(e, dict) and ((e.get("nr") is not None and e.get("nr") != "" and e.get("nr") is not False) or _da(e.get("offerte")))  # Rückmeldung nennt einen Beleg – auch eine Nummer 0 zählt als (zu prüfende) Angabe (wie rgHat)
def rg_pruefe(a, e):
    """Rückmeldung gegen GENAU die gestellte Anfrage prüfen – dieselbe Regel wie rgPruefe in index.html (Web und Desktop).
    a = {id, anfrage, rid, art, sig, fp, kunde, total, nr, ofnr, belegt}. Rückgabe (ok, grund, of, rg, fe)."""
    if not isinstance(e, dict): return False, "Rückmeldung des Rechnungstools ist unlesbar – nichts übernommen.", None, None, []
    if e.get("anfrage") in (None, ""): return False, "Rückmeldung des Rechnungstools ohne Anfragezeit – nichts übernommen, bitte im Rechnungstool prüfen.", None, None, []
    an = _betr(e.get("anfrage"))
    if an is None or an != float(a["anfrage"]) or e.get("job_id") != a["id"] or (_wahr(e.get("rid")) and _wahr(a.get("rid")) and e["rid"] != a["rid"]): return False, "andere", None, None, []
    if a.get("art") not in RG_ARTEN or e.get("art") != a.get("art"):
        return False, "Rückmeldung ohne passende Belegart (%s statt %s) – nichts übernommen, bitte im Rechnungstool prüfen." % ("fehlt" if e.get("art") is None else str(e.get("art"))[:20], {"offerte": "Offerte", "rechnung": "Rechnung", "beide": "Offerte + Rechnung"}.get(a.get("art"), a.get("art"))), None, None, []
    if _wahr(e.get("sig")) and _wahr(a.get("sig")) and "unbekannt" not in (e.get("sig"), a.get("sig")) and e.get("sig") != a.get("sig"): return False, "andere", None, None, []
    sig_ok = _wahr(e.get("sig")) and _wahr(a.get("sig")) and "unbekannt" not in (e.get("sig"), a.get("sig"))
    gleich = (_wahr(e.get("rid")) and _wahr(a.get("rid"))) or sig_ok; fp_e = rg_fp(e.get("positionen"))
    if fp_e == "ungültig": return False, "Die Positionen des zurückgemeldeten Belegs sind leer oder unlesbar (Text, Menge oder Preis fehlt) – nichts übernommen, bitte im Rechnungstool prüfen.", None, None, []
    if a.get("fp") and fp_e and fp_e != a["fp"]:  # der Inhalt muss immer passen – auch bei richtiger Kennung
        return False, "Die Positionen des zurückgemeldeten Belegs stimmen nicht mit der Anfrage überein – nichts übernommen, bitte im Rechnungstool prüfen." if gleich else "andere", None, None, []
    if _hat(e) and _wahr(a.get("rid")) and not gleich and not (a.get("fp") and fp_e): return False, "andere", None, None, []  # Beleg ganz ohne Bezug: Zeit, Kunde und Betrag allein beweisen nichts
    ek = e.get("kunde"); ekn = ek.get("name") if isinstance(ek, dict) else ek
    hat = _hat(e)
    if (hat and not str(ekn or "").strip()) or (str(ekn or "").strip() and _kn(ekn) != _kn(a.get("kunde"))): return False, "andere", None, None, []
    if _kn(a.get("akunde")) and _kn(a.get("akunde")) != _kn(a.get("kunde")): return False, "Die Anfrage lautete auf «%s», das Projekt jetzt auf «%s» – nichts übernommen. Bitte klären, für wen der Beleg gilt." % (a.get("akunde"), a.get("kunde")), None, None, []  # gespeicherter Kunde der Anfrage widerspricht dem Projekt
    w_of, w_rg = a["art"] != "rechnung", a["art"] != "offerte"; fe = []; soll = _betr(a.get("total")); of = rg = None
    passt = lambda b: (b >= 0 or (soll is not None and soll < 0)) and (soll is None or abs(b - soll) <= 0.05 + 1e-9)
    betr_txt = lambda b: ("negativer Betrag CHF %.2f" % b) if b < 0 and not (soll is not None and soll < 0) else "Betrag CHF %.2f statt CHF %.2f angefragt" % (b, soll or 0)
    if w_of:
        o = e.get("offerte")
        if isinstance(o, dict) and o:
            nr = _nr(o.get("nr")); b = _betr(o.get("total")); wem = a["belegt"](nr, "of") if nr and a.get("belegt") else None
            if not nr: fe.append("Offerte: Rückmeldung ohne Nummer – nicht übernommen")
            elif e.get("offerte_fehler"): fe.append("Offerte %s: %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, e["offerte_fehler"]))
            elif a.get("ofnr") and nr != str(a["ofnr"]): fe.append("Offerte %s statt %s zurückgemeldet – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, a["ofnr"]))
            elif wem: fe.append("Offerte %s gehört schon zu %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, wem))
            elif b is None: fe.append("Offerte %s: Rückmeldung ohne Betrag – nicht übernommen" % nr)
            elif not passt(b): fe.append("Offerte %s: %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, betr_txt(b)))
            else: of = {"nr": nr, "total": b if isinstance(o.get("total"), str) else o.get("total"), "pdf": o.get("pdf"), "datum": o.get("datum"), "gueltig": o.get("gueltig")}
        elif e.get("offerte_fehler"): fe.append("Offerte: " + str(e["offerte_fehler"]))
        else: fe.append("Offerte: Rückmeldung ohne Beleg und ohne Fehlermeldung")
    elif _da(e.get("offerte")): fe.append("Offerte %s zurückgemeldet, aber nicht angefordert – nicht eingetragen" % ((_nr(e["offerte"].get("nr")) or "?") if isinstance(e["offerte"], dict) else "?"))
    if w_rg:
        nr = _nr(e.get("nr"))
        if nr and (e.get("ok") is not True or e.get("fehler")): fe.append("Rechnung %s: %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, e.get("fehler") or "Rückmeldung ohne eindeutige Erfolgsmeldung"))
        elif nr:
            b = _betr(e.get("total")); wem = a["belegt"](nr, "rg") if a.get("belegt") else None
            if a.get("nr") and nr != str(a["nr"]): fe.append("Rechnung %s statt %s zurückgemeldet – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, a["nr"]))
            elif wem: fe.append("Rechnung %s gehört schon zu %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, wem))
            elif b is None: fe.append("Rechnung %s: Rückmeldung ohne Betrag – nicht übernommen" % nr)
            elif not passt(b): fe.append("Rechnung %s: %s – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, betr_txt(b)))
            elif _betr(a.get("bez")) is not None and abs(b - _betr(a["bez"])) >= 0.005: fe.append("Rechnung %s ist schon bezahlt (CHF %.2f), der neue Betrag CHF %.2f gilt darum nicht – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, _betr(a["bez"]), b))
            else: rg = {"nr": nr, "total": b if isinstance(e.get("total"), str) else e.get("total"), "pdf": e.get("pdf"), "datum": e.get("datum")}
        elif e.get("fehler"): fe.append("Rechnung: " + str(e["fehler"]))
        else: fe.append("Rechnung: Rückmeldung ohne gültige Nummer – nicht übernommen" if _hat({"nr": e.get("nr")}) else "Rechnung: Rückmeldung ohne Beleg und ohne Fehlermeldung")
    elif _hat({"nr": e.get("nr")}): fe.append("Rechnung %s zurückgemeldet, aber nur eine Offerte angefordert – nicht eingetragen, bitte im Rechnungstool prüfen" % (_nr(e["nr"]) or "?"))
    return True, None, of, rg, fe
def rg_soll(p, fil):
    """Erwarteter Betrag der Anfrage: gespeichert bei der Anfrage, sonst – wenn Signatur unverändert – heutige Kalkulation (gleiche Preise)."""
    t = _betr(p.get("rg_anfrage_total"))
    if t is not None: return t
    try:
        if p.get("rg_anfrage_sig") and p.get("rg_anfrage_sig") == sig(p, fil): return round(sum(round(float(r["preis"]) * 100) * float(r["menge"]) for r in positionen(p, fil)) / 100, 2)
    except Exception: pass
    return None
def _gleich(x, y):
    """Zwei Auftragsdateien = dieselbe Anfrage (Zeit, Art, Signatur, Kunde) – für Storno."""
    k = lambda v: _kn(v.get("name") if isinstance(v, dict) else v)
    return isinstance(x, dict) and isinstance(y, dict) and bool(x.get("rid") or x.get("sig")) and x.get("job_id") is not None and _betr(x.get("anfrage")) is not None and _betr(x.get("anfrage")) == _betr(y.get("anfrage")) and (x.get("rid") or "") == (y.get("rid") or "") and x.get("job_id") == y.get("job_id") and (x.get("art") or "") == (y.get("art") or "") and (x.get("sig") or "") == (y.get("sig") or "") and k(x.get("kunde")) == k(y.get("kunde"))
def _rg_key(e):
    """Kennung einer Rückmeldung (wie rgKey in index.html): einmal abgelehnt bleibt abgelehnt."""
    o = e.get("offerte") if isinstance(e.get("offerte"), dict) else {}
    c = lambda v: "" if _betr(v) is None else str(_jr(_betr(v) * 100))
    an = _betr(e.get("anfrage")); an = "" if an is None else (str(int(an)) if an == int(an) else repr(an))
    return "|".join([an, str(e.get("rid") or ""), _nr(e.get("nr")), _nr(o.get("nr")), c(e.get("total")), c(o.get("total"))])
def _rg_ablehnen(p, e):
    l = p.get("rg_abgelehnt") if isinstance(p.get("rg_abgelehnt"), list) else []; k = _rg_key(e)
    if k not in l: p["rg_abgelehnt"] = (l + [k])[-10:]
def rg_wieder(p, e, fil):
    """Zu welcher Anfrage gehört eine liegen gebliebene Rückmeldung? (wie rgWieder in index.html) None = nicht bewiesen."""
    L = p.get("rg_letzte") if isinstance(p.get("rg_letzte"), dict) else None; an = _betr(e.get("anfrage"))
    if L and _betr(L.get("anfrage")) == an and (not L.get("rid") or e.get("rid") == L.get("rid") or not e.get("rid")):
        return dict(rg_anfrage=int(an), rg_art=L.get("art"), rg_anfrage_sig=L.get("sig"), rg_anfrage_rid=L.get("rid"), rg_anfrage_kunde=L.get("kunde") or p.get("kunde"), rg_anfrage_total=L.get("total"), rg_anfrage_nr=L.get("nr"), rg_anfrage_of_nr=L.get("ofnr"), rg_anfrage_fp=L.get("fp"))
    if (_betr(p.get("rg_anfrage")) or 0) > an or (L and not an > (_betr(L.get("anfrage")) or 0)): return None
    fpw = rg_fp(e.get("positionen"))
    if fpw == "ungültig": return None
    sig_da = e.get("sig") and e.get("sig") != "unbekannt"
    if sig_da and fpw and fpw != rg_sig_fp(e.get("sig")): return None  # Signatur und Positionen widersprechen sich: nichts beweist, zu welcher Anfrage der Beleg gehört
    if str(e.get("rid") or "").startswith("cl") and not (_betr(p.get("rg_letzte_anfrage")) or 0) >= an and fpw and sig_da:  # eigener Auftrag dieses Skripts, dessen Hub-Stand damals nicht gespeichert wurde: gilt mit den Preisen von damals
        l = e["positionen"] if isinstance(e["positionen"], list) else [e["positionen"]]
        return dict(rg_anfrage=int(an), rg_art=e.get("art"), rg_anfrage_sig=e.get("sig") or "unbekannt", rg_anfrage_rid=e.get("rid"), rg_anfrage_kunde=str(p["kunde"]).strip(), rg_anfrage_total=round(sum(_jr(float(r["preis"]) * 100) * float(r.get("menge") or 1) for r in l) / 100, 2), rg_anfrage_nr=None, rg_anfrage_of_nr=None, rg_anfrage_fp=rg_fp(l))
    try: rows = positionen(p, fil)
    except ValueError: return None
    fe = rg_fp(e.get("positionen"))
    if (fe != rg_fp(rows)) if fe else not (e.get("sig") and e.get("sig") != "unbekannt" and e.get("sig") == sig(p, fil)): return None
    return dict(rg_anfrage=int(an), rg_art=e.get("art"), rg_anfrage_sig=e.get("sig") or "unbekannt", rg_anfrage_rid=e.get("rid"), rg_anfrage_kunde=str(p["kunde"]).strip(), rg_anfrage_total=round(sum(round(float(r["preis"]) * 100) * float(r["menge"]) for r in rows) / 100, 2), rg_anfrage_nr=None, rg_anfrage_of_nr=None, rg_anfrage_fp=rg_fp(rows))
def rg_warten(d, w, now):
    """Wartet ein Auftrag aufs Rechnungstool und läuft der Rechnungs-PC gerade nicht: einmal je Auftrag melden (Dominik, 28.12.2026). Ändert nie etwas am Auftrag."""
    P = [p for p in d.get("projects") or [] if not p.get("geloescht") and not p.get("archiviert") and rg_faehig(p) and p.get("rg_anfrage") and not p.get("rg_fehler")]
    if not P: return
    if any(isinstance(x, dict) and x.get("id") == "status" and isinstance(x.get("laptop"), (int, float)) and now - x["laptop"] < 20 * 60000 for x in d.get("einstellungen") or []): return  # Hauptapp offen
    f = os.path.join(w, "rgpc.txt")
    try:
        if get("00_HUB/System/rechnungs_pc.txt", f):  # NAME|letzter Lauf in Ortszeit, bei jedem Lauf der Windows-Automatik erneuert
            from zoneinfo import ZoneInfo
            t = datetime.fromisoformat(open(f, encoding="utf-8-sig").read().strip().split("|")[1].strip()).replace(tzinfo=ZoneInfo("Europe/Zurich")).timestamp() * 1000
            if now - t < 45 * 60000: return
    except Exception: return  # nicht lesbar: lieber nicht melden als falsch
    for p in P:
        beide, off = p.get("rg_art") == "beide", p.get("rg_art") == "offerte"
        _rg_meldung(p, "Laptop einschalten: %s" % ("Offerte und Rechnung warten" if beide else "Offerte wartet" if off else "Rechnung wartet"), "%s · %s – %s, sobald der Rechnungs-PC läuft (innert 30 Min., Rechnungstool geschlossen)." % (p.get("kunde") or "", p.get("name"), "entstehen" if beide else "entsteht"), "warn", "wartet-%s" % p["rg_anfrage"])
def rg_step(w, hubfile):
    """Liest hub-daten (Ergebnis von hub_sync), trägt fertige Offerten/Rechnungen ein und legt Aufträge fürs Rechnungstool ab.
    Die Windows-Automatik am Laptop erstellt daraus Offerte + Rechnung im Excel. Gibt (geändert, Anzahl neue Aufträge, Anzahl übernommen) zurück."""
    d = json.load(open(hubfile, encoding="utf-8")); now = int(time.time() * 1000); fil = d.get("filaments") or []; tarif_setzen(d)
    changed = False; RG_UNKLAR.clear(); RG_JOBS.clear(); RG_MELD.clear(); RG_Z.update(neu=0, uebern=0, unlesbar=0, storno_fehler=0)
    rg_waisen(d, w)
    for p in d.get("projects") or []:
        if p.get("geloescht") or not rg_faehig(p) or not str(p.get("kunde") or "").strip(): continue
        try: changed = _rg_eins(p, d, w, now, fil) or changed
        except Unklar: RG_UNKLAR.append(p["id"]); continue  # OneDrive gerade nicht lesbar: dieses Projekt nicht anfassen (nie «Datei fehlt» annehmen)
        except Exception:
            rg_zurueck(w); raise  # z. B. Upload eines späteren Auftrags gescheitert: schon abgelegte Aufträge dieses Laufs zurückziehen (sonst Datei ohne Anfrage im Hub)
    if changed: json.dump(d, open(hubfile, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    try: rg_warten(d, w, now)
    except Exception: print("Hinweis: Mitteilung zu wartenden Belegen nicht erstellt")  # eine Mitteilung darf den Abgleich nie stoppen
    return changed, RG_Z["neu"], RG_Z["uebern"]
def rg_storno(w, rel, a, m, grund, abstand=2):
    """Auftragsdatei zurückziehen: nur genau diese Fassung (If-Match), bis zu drei Versuche. True = sicher erledigt."""
    for i in range(3):
        try:
            cur = os.path.join(w, "stc_%d.json" % abs(hash(rel))); m = get(rel, cur)
            if not m: return True
            try: c = json.load(open(cur, encoding="utf-8-sig"))
            except Exception: return False
            if not _gleich(c, a) or c.get("abgebrochen"): return True  # inzwischen ein anderer Auftrag oder schon zurückgezogen: nicht anfassen
            f = os.path.join(w, "storno_%d.json" % abs(hash(rel))); json.dump({**c, "abgebrochen": True, "grund": grund}, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            put(rel, f, m.get("eTag")); return True
        except Exception:
            if i < 2:
                from time import sleep
                sleep(abstand)
    return False
def rg_waisen(d, w):
    """Eigene (Cloud-)Aufträge, deren Projekt inzwischen kein Kundenauftrag mehr ist oder gelöscht wurde, zurückziehen – sonst entstünde ein Beleg ohne Anfrage im Hub."""
    try: L = children("00_HUB/System/rechnungen") or []
    except Exception: return
    pr = {str(p.get("id")): p for p in (d.get("projects") or []) if isinstance(p, dict)}
    for x in L:
        n = str((x or {}).get("name") or "") if isinstance(x, dict) else ""
        if not n.endswith(".json") or n == "journal_updates.json": continue
        p = pr.get(n[:-5])
        if p and not p.get("geloescht") and rg_faehig(p) and str(p.get("kunde") or "").strip(): continue
        rel = "00_HUB/System/rechnungen/" + n; f = os.path.join(w, "waise.json")
        try:
            m = get(rel, f); a = json.load(open(f, encoding="utf-8-sig")) if m else None
        except Exception: continue
        if isinstance(a, dict) and a.get("quelle") == "cloud" and str(a.get("job_id") or "") == n[:-5] and not a.get("abgebrochen") and not rg_storno(w, rel, a, m, "Projekt ist kein Kundenauftrag mehr"): RG_Z["storno_fehler"] = RG_Z.get("storno_fehler", 0) + 1
RG_UNKLAR = []; RG_Z = {"neu": 0, "uebern": 0}; RG_JOBS = []; RG_MELD = []  # RG_MELD: Mitteilungen dieses Laufs (angepasste Belege, bezahlt und geändert)
def rg_zurueck(w):
    """Hub-Stand konnte nicht gespeichert werden: in diesem Lauf abgelegte Aufträge als abgebrochen markieren (sonst Auftrag ohne Anfrage im Hub)."""
    for rel, a in RG_JOBS:
        if not rg_storno(w, rel, a, None, "Hub-Stand nicht gespeichert"): RG_Z["storno_fehler"] = RG_Z.get("storno_fehler", 0) + 1  # Rückzug gescheitert: rot protokollieren; der nächste Lauf übernimmt den noch wartenden eigenen Auftrag als Anfrage
    RG_JOBS.clear()
WS = "\t\n\x0b\x0c\r \xa0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff"  # Leerraum wie in JavaScript (trim und \s)
# Kerninhalt je Datenart – gleiche Liste wie KERN in index.html (gekürzter Datensatz = unvollständig)
KERN = {"projects": ["name", "positionen", "typ", "status"], "filaments": ["material", "farbe", "rest", "netto"], "invoices": ["nr", "betrag", "kunde"],
        "purchases": ["artikel", "status"], "maintenance": ["aufgabe"], "jobs": ["titel"], "equipment": ["name"], "requests": ["typ"], "inputs": ["titel"], "station": ["name"]}
def _leer(v): return v is None or (isinstance(v, str) and not v.strip(WS)) or (isinstance(v, float) and (v != v or abs(v) == float("inf"))) or (isinstance(v, (list, dict)) and not v)  # Leerzeichen allein sind kein Inhalt (wie leerW)
def _zahl(v):  # Zahlentext wie zahlW in index.html (auch Dezimalkomma, auch mit geschütztem Leerzeichen)
    return float(v.strip(WS).replace(",", ".")) if isinstance(v, str) and re.fullmatch(r"-?\d+(?:[.,]\d+)?", v.strip(WS), re.A) else v
def zahl_defekt(v): return v is not None and (isinstance(v, (list, dict, bool)) or (isinstance(v, float) and (v != v or abs(v) == float("inf"))) or (isinstance(v, str) and bool(v.strip(WS)) and isinstance(_zahl(v), str)))  # wie zahlDefekt in index.html
LISTP = ("abbuchungen", "fehldrucke", "druck_daten", "druck_ts", "ab_weg")
def menge_ok(v):  # Stückzahl leer oder ganze Zahl ab 1 (wie mengeOk in index.html)
    if v is None or v == "": return True
    n = _zahl(v); return isinstance(n, (int, float)) and not isinstance(n, bool) and n == n and abs(n) != float("inf") and float(n).is_integer() and n >= 1
def _klasse(v): return None if v is None or v == "" else "liste" if isinstance(v, list) else "objekt" if isinstance(v, dict) else "einfach"
def _kl_falsch(a, n): return bool(_klasse(a) and _klasse(n) and _klasse(a) != _klasse(n))  # z. B. [42] statt 42 (wie klasseFalsch)
def kl_felder(a, n): return [k for k in (n or {}) if k not in ("id", "geaendert", "_ft") and _kl_falsch((a or {}).get(k), n[k])]
def pos_defekt(l): return isinstance(l, list) and any(not isinstance(x, dict) or not any(not _leer(v) for v in x.values()) or any(zahl_defekt(x.get(f)) for f in ("gramm", "anzahl", "minuten", "gedruckt")) or any(isinstance(x.get(f), (list, dict)) for f in ("teil", "material", "farbe")) or all(_leer(x.get(f)) for f in ("material", "gramm", "anzahl")) or not menge_ok(x.get("anzahl")) or any(isinstance(_zahl(x.get(f)), (int, float)) and _zahl(x.get(f)) < 0 for f in ("gramm", "anzahl", "minuten", "gedruckt")) or any(x.get(f) is not None and (not isinstance(x[f], list) or (f in ("abbuchungen", "fehldrucke") and any(_klasse(e) != "objekt" for e in x[f]))) for f in LISTP) for x in l)  # wie posDefekt in index.html
def pos_verlust(a, n):
    if not isinstance(a, list) or not a: return False
    if not isinstance(n, list) or not n: return True
    if pos_defekt(n) and not pos_defekt(a): return True
    for i, x in enumerate(n):
        if not isinstance(x, dict): continue
        o = next((y for y in a if isinstance(y, dict) and not _leer(y.get("teil")) and y.get("teil") == x.get("teil")), None)
        if o is None: o = a[i] if len(a) == len(n) else None
        if isinstance(o, dict) and any(not _leer(o.get(f)) and _leer(x.get(f)) for f in ("teil", "material", "gramm", "anzahl")): return True
    return False
def _typ_defekt(f, v, c=None): return v is not None and ((not isinstance(v, list) or pos_defekt(v)) if f == "positionen" else (zahl_defekt(v) or (f == "verkaufspreis" and isinstance(_zahl(v), (int, float)) and _zahl(v) < 0)) if f in ZAHLF.get(c, []) else isinstance(v, (dict, list)))  # wie typDefekt in index.html
def neu_defekt(c, r):
    """Eintrag ohne Vergleichsstand: welches Feld ist unbrauchbar? (wie neuDefekt in index.html)"""
    return next((f for f in KERN.get(c, []) + [z for z in ZAHLF.get(c, []) if z not in KERN.get(c, [])] if _typ_defekt(f, r.get(f), c)), None)
def kern_verlust(c, alt, neu):
    for f in KERN.get(c, []):
        if _typ_defekt(f, neu.get(f), c) and not _typ_defekt(f, alt.get(f), c): return f
        if not _leer(alt.get(f)) and _leer(neu.get(f)): return f
        if f == "positionen" and pos_verlust(alt.get(f), neu.get(f)): return f
    return next((f for f in ZAHLF.get(c, []) if f not in KERN.get(c, []) and _typ_defekt(f, neu.get(f), c) and not _typ_defekt(f, alt.get(f), c)), None) or next(iter(kl_felder(alt, neu)), None)
def dr_verlust(a, n):  # Druckerwerte verloren? (wie drVerlust in index.html)
    if n is not None and not isinstance(n, dict): return True
    if not isinstance(a, dict) or not a: return False
    if not isinstance(n, dict) or not n: return True
    return any(k not in ("geaendert", "_ft") and not _leer(a[k]) and _leer(n.get(k)) for k in a) or dr_defekt(a, n) is not None
DR_KL = {"humidity": "einfach", "nozzle": "einfach", "ams": "liste", "hints": "liste", "druck": "objekt", "fertig": "objekt"}
def dr_defekt(a, n):  # Druckerwert mit falschem Aufbau (wie drDefekt in index.html)
    zahl = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    for k in (n or {}):
        if k in ("geaendert", "_ft"): continue
        x = (a or {}).get(k); y = n[k]
        if _kl_falsch(x, y) or (DR_KL.get(k) and _klasse(y) and _klasse(y) != DR_KL[k] and _klasse(x) != _klasse(y)) or (zahl(x) and not zahl(y) and _klasse(y) == "einfach" and not zahl(_zahl(y))): return k
    return None
BEREICHE = ["filaments", "equipment", "purchases", "jobs", "requests", "projects", "maintenance", "invoices", "station", "inputs", "chats", "kiusage", "abos", "einstellungen"]  # gleiche Datenarten wie C in index.html
ZAHLF = {"filaments": ["rest", "netto", "preis"], "purchases": ["menge", "preis", "bedarf"], "invoices": ["betrag"], "projects": ["verkaufspreis"]}
def norm_zahlen(d, alt=None):
    """Zahlfelder aus Excel mit Dezimalkomma oder als Text überall als Zahl führen (wie normZahl in index.html). Gibt die Anzahl Korrekturen zurück."""
    n = 0; zahl = _zahl
    schoen = lambda v: int(v) if isinstance(v, float) and v.is_integer() else v
    for c in BEREICHE:
        am = {str(r.get("id")): r for r in ((alt or {}).get(c) or []) if isinstance(r, dict)} if isinstance((alt or {}).get(c), list) else {}
        for r in (d.get(c) if isinstance(d.get(c), list) else []):
            if not isinstance(r, dict): continue
            a = am.get(str(r.get("id"))) or {}
            for f in list(r):
                if isinstance(r[f], str) and (f in ZAHLF.get(c, []) or (isinstance(a.get(f), (int, float)) and not isinstance(a.get(f), bool))):
                    v = zahl(r[f])
                    if not isinstance(v, str): r[f] = schoen(v); n += 1
            if c == "projects" and isinstance(r.get("positionen"), list):
                for x in r["positionen"]:
                    for f in ("gramm", "anzahl", "minuten", "gedruckt"):
                        if isinstance(x, dict) and isinstance(x.get(f), str) and not isinstance(zahl(x[f]), str): x[f] = schoen(zahl(x[f])); n += 1
    pn, pa = d.get("printer"), (alt or {}).get("printer")
    if isinstance(pn, dict) and isinstance(pa, dict):
        for f in pn:
            if isinstance(pn[f], str) and isinstance(pa.get(f), (int, float)) and not isinstance(pa.get(f), bool) and not isinstance(zahl(pn[f]), str): pn[f] = schoen(zahl(pn[f])); n += 1
    return n
def neu_kennzeichnen(alt, neu, extra=()):
    """Im Excel neu angelegte Einträge kennzeichnen (Feld _neu wie in der Hauptapp): legt ein Gerät gleichzeitig unter derselben Nummer einen anderen an, werden die beiden nie vermischt."""
    n = json.load(open(neu, encoding="utf-8-sig")); z = 0; A = [json.load(open(x, encoding="utf-8-sig")) for x in (alt, *extra)]  # Einträge aus Konfliktkopien stammen aus dem Hub, nicht aus Excel
    for c in BEREICHE:
        da = {str(r.get("id")) for a in A for r in (a.get(c) or []) if isinstance(r, dict)}
        for r in (n.get(c) or []):
            if isinstance(r, dict) and r.get("id") is not None and str(r["id"]) not in da and "_neu" not in r and any(k not in ("id", "geaendert", "_ft") for k in r): r["_neu"] = "g" + os.urandom(5).hex(); z += 1
    if z: json.dump(n, open(neu, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return z
def hub_voll(alt, neu):
    """Ergebnis des Listen-Abgleichs vollständig? Alle Datenarten als Listen, keine doppelten oder fehlenden IDs, jeder Eintrag ein Objekt."""
    def _streng(c): raise ValueError("ungültige Zahl " + c)  # NaN/Infinity sind kein gültiges JSON (die App lehnt sie ab)
    try: a = json.load(open(alt, encoding="utf-8-sig"), parse_constant=_streng); n = json.load(open(neu, encoding="utf-8-sig"), parse_constant=_streng)
    except Exception: return "kein gültiges JSON"
    if not isinstance(n, dict): return "kein Objekt"
    if not isinstance(a, dict): a = {}
    inh = lambda r: [f for f in r if f not in ("id", "geaendert", "_ft")]
    if not any(isinstance(n.get(k), list) for k in BEREICHE): return "keine Datenbereiche"
    for k in BEREICHE:  # genau dieselbe Reihenfolge und Regel wie hubValid/hubVoll in index.html
        nv = n.get(k); av = a.get(k) if isinstance(a.get(k), list) else None
        if nv is None:
            if av: return "%s fehlt" % k
            continue
        if not isinstance(nv, list): return "%s ungültig" % k
        if any(not isinstance(x, dict) or x.get("id") is None or not str(x.get("id")).strip(WS) for x in nv): return "%s: ungültige Einträge" % k
        ids = [str(x["id"]) for x in nv]
        if len(ids) != len(set(ids)): return "%s: doppelte IDs" % k
        am = {str(y.get("id")): y for y in (av or []) if isinstance(y, dict) and y.get("id") is not None}
        weg = set(am) - set(ids)
        if weg: return "%s: %d Einträge fehlen" % (k, len(weg))
        leer = [x for x in nv if not inh(x) and (inh(am[str(x["id"])]) if str(x["id"]) in am else True)]
        if leer: return ("%s: %d Einträge ohne Inhalt" % (k, len(leer))) if str(leer[0]["id"]) in am else "%s: neuer Eintrag nur mit ID" % k
        nd = next((x for x in nv if str(x["id"]) not in am and neu_defekt(k, x)), None)
        if nd: return "%s: neuer Eintrag %s mit unlesbaren Angaben (%s)" % (k, nd["id"], neu_defekt(k, nd))
        if av is None: continue
        kv = [x for x in nv if str(x["id"]) in am and kern_verlust(k, am[str(x["id"])], x)]
        if kv: return "%s: %s gekürzt (%s leer)" % (k, kv[0]["id"], kern_verlust(k, am[str(kv[0]["id"])], kv[0]))
        if k == "projects" and any(pos_defekt(x.get("positionen")) and not pos_defekt((am.get(str(x["id"])) or {}).get("positionen")) for x in nv): return "projects: ungültige Teile"
        if KERN.get(k) and any(str(x["id"]) not in am and all(_leer(x[f]) for f in inh(x)) for x in nv): return "%s: neuer Eintrag ohne Inhalt" % k
    if dr_verlust(a.get("printer"), n.get("printer")): return "Druckerstatus ungültig, fehlt oder gekürzt"
    return None
def _rg_merk(p, a, now):
    """Abgelegten Auftrag als offene Anfrage im Projekt führen."""
    pos = a.get("positionen") or []; pos = [pos] if isinstance(pos, dict) else pos; p.update(RG_FREI)  # eine einzelne Position kann als Objekt statt Liste kommen (PowerShell)
    p.update(rg_anfrage=int(_betr(a["anfrage"])), rg_art=a["art"], rg_anfrage_sig=a.get("sig"), rg_anfrage_total=round(sum(round(float(r["preis"]) * 100) * float(r["menge"]) for r in pos) / 100, 2),
             rg_anfrage_rid=a.get("rid"), rg_letzte_rid=a.get("rid"), rg_anfrage_fp=rg_fp(pos), rg_anfrage_kunde=str(p["kunde"]).strip(), rg_anfrage_nr=a.get("nr"), rg_anfrage_of_nr=(a.get("offerte_ersetzt") or {}).get("nr"), rg_letzte_anfrage=int(_betr(a["anfrage"])), rg_auto_versuch=now, geaendert=now)
    p["rg_letzte"] = dict(anfrage=p["rg_anfrage"], rid=a.get("rid"), sig=a.get("sig"), fp=p["rg_anfrage_fp"], total=p["rg_anfrage_total"], art=a["art"], kunde=p["rg_anfrage_kunde"], nr=p["rg_anfrage_nr"], ofnr=p["rg_anfrage_of_nr"])  # bleibt nach dem Schliessen der Anfrage stehen (wie index.html)
def _fp_soll(p, fil):
    if p.get("rg_anfrage_fp"): return p["rg_anfrage_fp"]
    try: return rg_fp(positionen(p, fil)) if p.get("rg_anfrage_sig") and p["rg_anfrage_sig"] == sig(p, fil) else None
    except Exception: return None
def rg_bezahlt(p, d):
    """Bezahlte Rechnung, die der offene Auftrag ersetzen würde (None = keine). Ausnahme: beim Anstossen von Hand wurde «schon BEZAHLT» bestätigt. Gleiche Regel wie rgBezahlt in index.html."""
    nr = _nr(p.get("rg_anfrage_nr")); l = p.get("rg_letzte")
    if not nr or p.get("rg_art") == "offerte" or (isinstance(l, dict) and l.get("bez") and l.get("rid") == p.get("rg_anfrage_rid")): return None
    k = _kn(p.get("rg_anfrage_kunde") or p.get("kunde"))
    return next((i for i in d.get("invoices") or [] if isinstance(i, dict) and not i.get("geloescht") and _nr(i.get("nr")) == nr and i.get("bezahlt_am") and (not _kn(i.get("kunde")) or _kn(i.get("kunde")) == k)), None)
def _rg_schutz(p, d, w, now):
    """Der Auftrag wartet noch, die Rechnung ist inzwischen bezahlt: zurückziehen, bevor das Rechnungstool ihn ausführt (wie rgApply in index.html)."""
    b = rg_bezahlt(p, d)
    if not b: return False
    rel = "00_HUB/System/rechnungen/%s.json" % p["id"]; f = os.path.join(w, "rgbez_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
    def eigen():
        m = get(rel, f)
        try: a = json.loads(open(f, encoding="utf-8-sig").read()) if m else None
        except Exception: a = None
        return (a, m) if isinstance(a, dict) and a.get("job_id") == p["id"] and _betr(a.get("anfrage")) == _betr(p.get("rg_anfrage")) and (not a.get("rid") or not p.get("rg_anfrage_rid") or a["rid"] == p["rg_anfrage_rid"]) else (None, None)
    a, m = eigen()
    if not a: return False  # das Rechnungstool hat ihn schon geholt: die Rückmeldung wird geprüft (rg_pruefe, bez)
    if not a.get("abgebrochen"):
        if not rg_storno(w, rel, a, m, "Rechnung %s ist inzwischen bezahlt" % b.get("nr")): RG_Z["storno_fehler"] = RG_Z.get("storno_fehler", 0) + 1; return False
        a, m = eigen()
        if not a or not a.get("abgebrochen"): return False
    s = p.get("rg_anfrage_sig"); p.update(RG_FREI); p.update(rg_anp_sig=s, rg_anp_t=now, geaendert=now)
    if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
    _rg_meldung(p, "Rechnung bezahlt, Änderung gestoppt", "«%s»: Rechnung %s über CHF %.2f wurde bezahlt, bevor die Änderung erstellt war. Die Belege bleiben wie sie sind. Sollen sie trotzdem neu: beim Auftrag «Neu kalkulieren»." % (p.get("name"), b.get("nr"), _betr(b.get("betrag")) or 0), "warn", now); return True
def _rg_fehlt(p, now):
    """Offene Anfrage ohne eigene Rückmeldung: liegt auch der Auftrag nicht mehr da, nach 2 Stunden sichtbar machen (wie rgApply in index.html)."""
    if now - int(p["rg_anfrage"]) < 600000: return False
    if meta("00_HUB/System/rechnungen/%s.json" % p["id"]):
        if p.get("rg_anfrage_fehlt"): p["rg_anfrage_fehlt"] = None; p["geaendert"] = now; return True
        return False
    f = _betr(p.get("rg_anfrage_fehlt"))
    if not f: p["rg_anfrage_fehlt"] = now; p["geaendert"] = now; return True
    if now - f <= 2 * 3600000: return False
    p.update(RG_FREI); p["rg_fehler"] = RG_FEHLT + " und es gibt keine Rückmeldung dazu – bitte im Rechnungstool prüfen und bei Bedarf neu anstossen."; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now
    if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
    RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
def _rg_anpassen(p, d, w, now, fil):
    a = rg_anp(p, d, fil)
    if not a or now - int(p.get("geaendert") or 0) < 600000: return False  # zehn Minuten Ruhe: mehrere Änderungen kurz nacheinander geben nur eine Anpassung mit dem letzten Stand
    if p.get("rg_anp_sig") == a["sig"] and (a["bezahlt"] or now - int(p.get("rg_anp_t") or 0) < 6 * 3600000): return False
    if a["bezahlt"]:
        p.update(rg_anp_sig=a["sig"], rg_anp_t=now, geaendert=now)
        _rg_meldung(p, "Auftrag geändert, Rechnung schon bezahlt", "«%s»: Rechnung %s ist bezahlt und wird darum nicht automatisch angepasst. Soll sie trotzdem neu: beim Auftrag «Neu kalkulieren»." % (p.get("name"), p.get("rechnung_nr")), "warn", now); return True
    rel_j = "00_HUB/System/rechnungen/%s.json" % p["id"]
    if meta(rel_j): return False  # es wartet schon ein Auftrag: zuerst dessen Ergebnis
    f0 = os.path.join(w, "rganp_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
    if get("00_HUB/System/rechnungen/erledigt/%s.ergebnis.json" % p["id"], f0):  # liegt noch ein nicht eingetragener Beleg da? Dann nichts Neues bestellen
        try: e0 = json.loads(open(f0, encoding="utf-8-sig").read())
        except Exception: return False
        if _hat(e0) and _rg_key(e0) not in (p.get("rg_abgelehnt") if isinstance(p.get("rg_abgelehnt"), list) else []):
            alte = {str(b.get(k)) for b in p.get("belege_alt") or [] if isinstance(b, dict) for k in ("rechnung_nr", "offerte_nr") if b.get(k)}; of0 = e0.get("offerte") if isinstance(e0.get("offerte"), dict) else {}
            if any(n and n not in alte and n != _nr(p.get(k)) for n, k in ((_nr(e0.get("nr")), "rechnung_nr"), (_nr(of0.get("nr")), "offerte_nr"))): return False
    ku = str(p["kunde"]).strip(); adr = p.get("kunde_adresse") or {}
    if adr.get("fuer") and adr.get("fuer") != ku: adr = {}
    pos = positionen(p, fil); art = a["art"]; stempel = max(now - now % 1000, *[int(_betr(p.get(k)) or 0) // 1000 * 1000 + 1000 if p.get(k) else 0 for k in ("rg_letzte_anfrage", "rg_anfrage")])
    auftrag = {"job_id": p["id"], "art": art, "anfrage": stempel, "rid": "cl" + os.urandom(8).hex(), "quelle": "cloud", "sig": a["sig"], "kunde": {"name": ku, **({k: adr[k] for k in ("strasse", "plzort") if adr.get(k)})},
               "betreff": p.get("name"), "positionen": pos, "rabatt": None, **({} if adr.get("strasse") else {"nur_bekannt": True}),
               **({"nr": p["rechnung_nr"], "ersetzt": {"nr": p["rechnung_nr"], "kunde": ku}} if art != "offerte" else {}), **({"offerte_ersetzt": {"nr": str(p["offerte_nr"]), "kunde": ku}} if art != "rechnung" else {})}
    f = os.path.join(w, "auftrag_%d.json" % RG_Z["neu"]); json.dump(auftrag, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    try: put(rel_j, f, neu=True)  # nur anlegen, nie eine vorhandene Datei ersetzen
    except RuntimeError as x:
        if str(x) == "geändert": return False
        raise
    RG_JOBS.append((rel_j, auftrag)); _rg_merk(p, auftrag, now); p.update(rg_anp_sig=a["sig"], rg_anp_t=now); RG_Z["neu"] += 1; return True
def _rg_eins(p, d, w, now, fil):
    changed = False
    # 0. Veraltete Fehlermeldung entfernen: Rechnung existiert schon, kein Auftrag offen
    nrs = {i.get("nr") for i in (d.get("invoices") or []) if not i.get("geloescht")}
    if (p.get("rg_fehler") or p.get("rechnung") == "angefordert") and not p.get("rg_anfrage") and not p.get("rg_laeuft") and p.get("rechnung_nr") in nrs \
            and fehler_erledigt(p):
        p["rg_fehler"] = None; p["rg_fehler_t"] = None; p["rechnung"] = "erstellt"; p["geaendert"] = now; changed = True
    # 1. Ergebnis eines Cloud-Auftrags übernehmen
    if p.get("rg_anfrage"):
        f = os.path.join(w, "rg_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
        if get("00_HUB/System/rechnungen/erledigt/%s.ergebnis.json" % p["id"], f):
            try: e = json.loads(open(f, encoding="utf-8-sig").read(), parse_constant=lambda c: (_ for _ in ()).throw(ValueError(c)))
            except Exception: e = None
            if not isinstance(e, dict):  # Rückmeldung vorhanden, aber unlesbar: sichtbar machen statt 48 h still zu warten
                t = "Rückmeldung des Rechnungstools ist unlesbar (kein gültiges JSON) – nichts übernommen, bitte im Rechnungstool prüfen."
                if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["geaendert"] = now; changed = True
                RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1
                return changed
            frei = RG_FREI
            alte_r = False
            if e.get("anfrage") in (None, ""):  # Rückmeldung ohne Zeit: gehört sie nachweislich nicht zur laufenden Anfrage (andere Kennung, anderer Kunde oder der eigene Auftrag wartet noch), bleibt die Anfrage offen – wie rgApply
                ek = e.get("kunde"); ek = ek.get("name") if isinstance(ek, dict) else ek
                alte_r = (e.get("job_id") is not None and e.get("job_id") != p["id"]) or bool(e.get("rid") and p.get("rg_anfrage_rid") and e["rid"] != p["rg_anfrage_rid"]) or bool(_kn(ek) and _kn(ek) != _kn(p.get("kunde")))
                fw = os.path.join(w, "rgw_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
                if not alte_r and get("00_HUB/System/rechnungen/%s.json" % p["id"], fw):
                    try: aw = json.loads(open(fw, encoding="utf-8-sig").read())
                    except Exception: aw = None
                    alte_r = isinstance(aw, dict) and not aw.get("abgebrochen") and _betr(aw.get("anfrage")) == _betr(p.get("rg_anfrage")) and (not aw.get("rid") or not p.get("rg_anfrage_rid") or aw["rid"] == p["rg_anfrage_rid"])
            if not alte_r and e.get("job_id") in (None, p["id"]) and e.get("anfrage") in (None, ""):  # ohne Anfragezeit: sichtbar, nie endlos «wartet»
                p.update(frei); p["rg_fehler"] = "Rückmeldung des Rechnungstools ohne Anfragezeit – nichts übernommen, bitte im Rechnungstool prüfen und bei Bedarf neu anstossen."; p["rg_fehler_t"] = now
                if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
                p["geaendert"] = now; RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
            an_e = _betr(e.get("anfrage"))
            if not alte_r and (an_e is None or an_e < int(p["rg_anfrage"]) - (1000 if e.get("rid") and p.get("rg_anfrage_rid") else 0)): return _rg_schutz(p, d, w, now) or _rg_fehlt(p, now) or changed  # ältere Rückmeldung: weiter warten
            ok, grund, of, rg, fe_x = (False, "andere", None, None, []) if alte_r else rg_pruefe({"id": p["id"], "akunde": p.get("rg_anfrage_kunde"), "anfrage": p["rg_anfrage"], "art": p.get("rg_art") or (e.get("art") if e.get("art") in RG_ARTEN else ""), "sig": p.get("rg_anfrage_sig"), "kunde": p.get("kunde"), "total": rg_soll(p, fil), "nr": p.get("rg_anfrage_nr"), "rid": p.get("rg_anfrage_rid"), "fp": _fp_soll(p, fil), "ofnr": p.get("rg_anfrage_of_nr"), "bez": (rg_bezahlt(p, d) or {}).get("betrag"), "belegt": rg_belegt(d, p, not p.get("rg_anfrage_nr"))}, e)
            if not ok and grund == "andere" and now - int(p["rg_anfrage"]) < 48 * 3600000:  # fremde Rückmeldung: melden, weiter auf die eigene warten
                ek = e.get("kunde"); key = json.dumps([e.get("anfrage"), e.get("art"), ek.get("name") if isinstance(ek, dict) else ek, e.get("nr"), (e.get("offerte") or {}).get("nr") if isinstance(e.get("offerte"), dict) else None], ensure_ascii=False)
                if p.get("rg_fehler_key") != key:
                    p["rg_fehler"] = "Rückmeldung des Rechnungstools passt nicht zu dieser Anfrage oder diesem Kunden – nichts übernommen. Der Hub wartet weiter auf die eigene Rückmeldung; bitte im Rechnungstool prüfen."; p["rg_fehler_t"] = now; p["rg_fehler_key"] = key; _rg_ablehnen(p, e); p["geaendert"] = now; changed = True
                RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
            if not ok:
                _rg_ablehnen(p, e); p.update(frei); p["rg_auto_versuch"] = now
                p["rg_fehler"] = "Rückmeldung des Rechnungstools passt nicht zu dieser Anfrage oder diesem Kunden – nichts übernommen. Bitte Offerte/Rechnung neu anstossen." if grund == "andere" else grund; p["rg_fehler_t"] = now
                if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
                p["geaendert"] = now; RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
            sg = p.get("rg_anfrage_sig") or e.get("sig") or "unbekannt"  # nie die heutige Signatur: der Beleg zeigt den Stand der Anfrage
            if p.get("rg_sig") and "rg_sig_of" not in p: p["rg_sig_of"] = p["rg_sig"]
            if p.get("rg_sig") and "rg_sig_rg" not in p: p["rg_sig_rg"] = p["rg_sig"]
            art = p.get("rg_art") or e.get("art"); at = anp_text(p, of, rg)
            if at: _rg_meldung(p, at[0], at[1], "ok", int(p["rg_anfrage"]))
            if of: p.update(offerte_nr=of["nr"], offerte_betrag=of["total"], offerte_pdf=of.get("pdf"), offerte_datum=of.get("datum"), offerte_gueltig=of.get("gueltig"), rg_sig_of=sg)
            if rg: p.update(rechnung="erstellt", rechnung_nr=rg["nr"], rechnung_betrag=rg["total"], rechnung_pdf=rg.get("pdf"), rechnung_datum=rg.get("datum"), rg_sig_rg=sg)
            elif p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
            fe = list(fe_x) + fe_rest(p.get("rg_fehler"), art)
            p["rg_fehler"] = " · ".join(fe)[:250] if fe else None; p["rg_fehler_t"] = now if fe else None; p["rg_fehler_key"] = None
            p.update(frei); p["geaendert"] = now; changed = True
            if of or rg: RG_Z["uebern"] += 1
            if (_nr(e.get("nr")) and not rg) or (isinstance(e.get("offerte"), dict) and _nr(e["offerte"].get("nr")) and not of): _rg_ablehnen(p, e)
            if fe_x: RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1  # (ganz oder teilweise) nicht übernommen: nie als Erfolg protokollieren
        else: return _rg_schutz(p, d, w, now) or _rg_fehlt(p, now) or changed
        return changed
    # 1b. Richtwert der Engineering-Zeit festhalten (ändert sich danach nicht mehr von selbst)
    er = eng_richt(p, d)
    if er is not None:
        p.update(eng=er, eng_quelle="richtwert", eng_t=now, geaendert=now); ft = p.get("_ft") if isinstance(p.get("_ft"), dict) else {}; ft.update(eng=now, eng_quelle=now, eng_t=now); p["_ft"] = ft; return True
    # 1c. Bestehende Belege: Auftrag geändert -> mit derselben Nummer neu erstellen lassen
    if p.get("offerte_nr") or p.get("rechnung_nr"): return _rg_anpassen(p, d, w, now, fil) or changed
    # 2. Neuer Kundenauftrag, alle Teile geslict -> Auftrag Offerte + Rechnung
    if eng_wartet(p, now) or p.get("offerte_nr") or p.get("rechnung_nr") or p.get("rg_auto_aus") or _erst(p) < RG_AB or not ready(p): return changed
    if now - int(p.get("geaendert") or 0) < 120000: return changed
    if p.get("rg_laeuft") and now - int(p["rg_laeuft"]) < 20 * 60000: return changed
    if p.get("rg_auto_versuch") and now - int(p["rg_auto_versuch"]) < 6 * 3600000: return changed
    fj = os.path.join(w, "rgjob_%s.json" % re.sub(r"[^\w\-]", "_", p["id"])); mj = get("00_HUB/System/rechnungen/%s.json" % p["id"], fj)
    if mj:  # wartender Auftrag: gehört er der Cloud und fehlt er nur im Hub (Hub-Stand wurde damals nicht gespeichert), wird er als offene Anfrage geführt
        try: aj = json.loads(open(fj, encoding="utf-8-sig").read())
        except Exception: aj = None
        if isinstance(aj, dict) and aj.get("quelle") == "cloud" and not aj.get("abgebrochen") and not p.get("rg_anfrage") and aj.get("job_id") == p["id"]:
            ka = aj.get("kunde"); ka = ka.get("name") if isinstance(ka, dict) else ka
            if _kn(ka) == _kn(p["kunde"]) and aj.get("sig") in (sig(p, fil), sig(p, fil, True)) and aj.get("art") in RG_ARTEN and _betr(aj.get("anfrage")) is not None and rg_fp(aj.get("positionen")) == rg_sig_fp(aj.get("sig")):  # auch die Positionen müssen zur Signatur gehören
                _rg_merk(p, aj, now); return True
            if not rg_storno(w, "00_HUB/System/rechnungen/%s.json" % p["id"], aj, mj, "Projekt inzwischen geändert oder Auftrag widersprüchlich"): RG_Z["storno_fehler"] = RG_Z.get("storno_fehler", 0) + 1
            if _kn(ka) == _kn(p["kunde"]) and aj.get("sig") in (sig(p, fil), sig(p, fil, True)) and p.get("rg_fehler") != RG_WID:  # Signatur stimmt, Positionen nicht: sichtbar machen
                p["rg_fehler"] = RG_WID; p["rg_fehler_t"] = now; p["geaendert"] = now; RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
        return changed
    # Ergebnis eines früheren Auftrags liegt schon vor (Hub-Stand wurde damals nicht gespeichert): übernehmen statt neu bestellen
    fe0 = os.path.join(w, "rgalt_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
    if get("00_HUB/System/rechnungen/erledigt/%s.ergebnis.json" % p["id"], fe0):
        try: e0 = json.loads(open(fe0, encoding="utf-8-sig").read(), parse_constant=lambda c: (_ for _ in ()).throw(ValueError(c)))
        except Exception: e0 = None
        if not isinstance(e0, dict):  # Rückmeldung da, aber unlesbar: keinen zweiten Auftrag erzeugen, sondern sichtbar machen
            t = "Rückmeldung des Rechnungstools ist unlesbar (kein gültiges JSON) – kein neuer Auftrag, bitte im Rechnungstool prüfen."
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            return changed
        alte = ({b.get("rechnung_nr") for b in (p.get("belege_alt") or [])} | {b.get("offerte_nr") for b in (p.get("belege_alt") or [])}) - {None, ""}  # leere Nummern zählen nicht als archivierter Beleg
        k0 = (e0 or {}).get("kunde"); k0 = k0.get("name") if isinstance(k0, dict) else k0
        beleg0 = _hat(e0); of0 = e0.get("offerte") if isinstance(e0.get("offerte"), dict) else {}; nrn = [x for x in (_nr(e0.get("nr")), _nr(of0.get("nr"))) if x]; alte = {str(x) for x in alte}
        if beleg0 and nrn and all(x in alte for x in nrn): beleg0 = False; e0 = {"fehler": "archiviert"}  # Belege des früheren Kunden: schon archiviert, ein neuer Auftrag ist richtig
        if beleg0 and e0.get("art") not in RG_ARTEN and e0.get("job_id") == p["id"]:  # unbekannte/fehlende Belegart: nie selbst zur Anfrage machen
            t = "Rückmeldung des Rechnungstools mit unbekannter Belegart (%s) – nichts übernommen, kein neuer Auftrag, bitte im Rechnungstool prüfen." % str(e0.get("art"))[:20]
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
        if beleg0 and _rg_key(e0) in (p.get("rg_abgelehnt") if isinstance(p.get("rg_abgelehnt"), list) else []):  # schon einmal abgelehnt: bleibt abgelehnt, kein neuer Auftrag
            t = "Diese Rückmeldung des Rechnungstools (%s) wurde schon als nicht passend abgelehnt – nichts übernommen, kein neuer Auftrag. Bitte im Rechnungstool prüfen und bei Bedarf selbst neu anstossen." % (" und ".join(x for x in (_nr(of0.get("nr")) and "Offerte " + _nr(of0.get("nr")), _nr(e0.get("nr")) and "Rechnung " + _nr(e0.get("nr"))) if x) or "Beleg ohne Nummer")
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
        wd = rg_wieder(p, e0, fil) if beleg0 and e0.get("job_id") == p["id"] and _kn(k0) == _kn(p["kunde"]) and _betr(e0.get("anfrage")) is not None and not any(x in alte for x in nrn) else None
        if wd:
            p.update(RG_FREI); p.update(wd); p["geaendert"] = now; changed = True; return changed  # eigene Rückmeldung: der nächste Durchgang prüft sie gegen genau diese Angaben (samt Betrag)
        if isinstance(e0, dict) and not beleg0 and not e0.get("fehler") and not e0.get("offerte_fehler") and e0.get("job_id") in (None, p["id"]):  # Rückmeldung ohne Beleg und ohne Fehler ({} oder nur job_id): unklar – kein zweiter Auftrag
            t = "Rückmeldung des Rechnungstools ohne Beleg und ohne Fehlermeldung – kein neuer Auftrag, bitte im Rechnungstool prüfen."
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
        if beleg0:  # Beleg vorhanden, aber nicht eindeutig zuzuordnen (auch: nur einer von zweien schon archiviert): keinen zweiten Auftrag erzeugen
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; p["rg_fehler"] = "Rückmeldung des Rechnungstools konnte nicht eindeutig zugeordnet werden (Kunde oder Kennung fehlt oder nur ein Teil der Belege gehört zum früheren Kunden) – kein neuer Auftrag, bitte im Rechnungstool prüfen."; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; return changed
    adr = p.get("kunde_adresse") or {}
    if adr.get("fuer") and adr.get("fuer") != str(p["kunde"]).strip(): adr = {}  # Adresse gehört zu einem anderen Kunden
    try: pos = positionen(p, fil)
    except ValueError as x:
        p["rg_fehler"] = str(x)[:250]; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; return changed
    sg_now = sig(p, fil); stempel = max(now - now % 1000, *[int(_betr(p.get(k)) or 0) // 1000 * 1000 + 1000 if p.get(k) else 0 for k in ("rg_letzte_anfrage", "rg_anfrage")]); rid = "cl" + os.urandom(8).hex()  # letzte Stellen 000 = Cloud, nie dieselbe Anfragezeit wie ein Gerät
    auftrag = {"job_id": p["id"], "art": "beide", "anfrage": stempel, "rid": rid, "quelle": "cloud", "sig": sg_now, "kunde": {"name": str(p["kunde"]).strip(), **({k: adr[k] for k in ("strasse", "plzort") if adr.get(k)})},
               "betreff": p.get("name"), "positionen": pos, "rabatt": None, **({} if adr.get("strasse") else {"nur_bekannt": True})}
    f = os.path.join(w, "auftrag_%d.json" % RG_Z["neu"])
    json.dump(auftrag, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    rel_j = "00_HUB/System/rechnungen/%s.json" % p["id"]
    if meta(rel_j): return changed  # inzwischen hat ein anderes Gerät einen Auftrag abgelegt: nie überschreiben
    try: put(rel_j, f, **({"neu": True} if "neu" in getattr(put, "__code__", put).co_varnames else {}))  # nur anlegen, nie eine vorhandene Datei ersetzen
    except RuntimeError as x:
        if str(x) == "geändert": return changed  # gleichzeitig angelegt (409): den fremden Auftrag stehen lassen
        raise
    RG_JOBS.append((rel_j, auftrag))
    _rg_merk(p, auftrag, now); changed = True; RG_Z["neu"] += 1
    return changed


VT_LAUF = {"t": ""}  # Text des letzten Verteilens fürs Protokoll
POS_ZAEHL = {"gedruckt", "druck_daten", "druck_ts", "abbuchungen", "ab_weg", "fehldrucke"}
def pos_h(t):
    h = 2166136261; b = str(t).encode("utf-16-le", "surrogatepass")
    for i in range(0, len(b), 2): h = ((h ^ (b[i] | b[i + 1] << 8)) * 16777619) & 0xffffffff
    return "%x" % h
def pos_zeiten(a, n, ft, t):
    """Teile-Liste: vermerkt je Teil ergänzt (pn_), entfernt (pw_), von Hand gezählt (pm_) und je Angabe die Änderungszeit (pf_), gleich wie posStempel in der App. Kennung: tid, sonst der Name."""
    def karte(l):
        if not isinstance(l, list): return None
        m = {}
        for x in l:
            k = str(x.get("tid") or x.get("teil") or "") if isinstance(x, dict) else ""
            if not k or k in m: return None
            m[k] = x
        return m
    A, N = karte(a), karte(n)
    if A is None or N is None: return
    def st(k): ft[k] = int(max(t, (ft.get(k) or 0) + 1))
    def hand(x):
        try: return max(0, (float(x.get("gedruckt") or 0)) - len(x.get("abbuchungen") or []))
        except (TypeError, ValueError): return 0
    ft["pz"] = int(max(t, (ft.get("pz") or 0) + 1, ft.get("positionen") or 0))
    for k, x in N.items():
        h = pos_h(k); y = A.get(k)
        if y is None: st("pn_" + h); continue
        for f in set(x) | set(y):
            if f not in POS_ZAEHL and f != "tid" and x.get(f) != y.get(f): st("pf_%s_%s" % (h, f if re.fullmatch(r"\w+", f, re.A) else pos_h(f)))
        if hand(x) != hand(y): st("pm_" + h)
    weg = [e["id"] for k in A if k not in N for e in (A[k].get("abbuchungen") or []) + (A[k].get("fehldrucke") or []) if isinstance(e, dict) and e.get("id")]
    for k in A:
        if k not in N: st("pw_" + pos_h(k))
    return weg  # Drucke der entfernten Teile: werden wie in der App als entfernt vermerkt (jd_)
def feldzeiten(alt, neu):
    """Jedes Feld, das dieser Lauf ändert, bekommt seine Feldzeit (_ft). Sonst hält ein Gerät ohne gemeinsamen Stand den älteren eigenen Wert für neuer. Spulenrest und Buchungen haben eigene Regeln."""
    A = json.load(open(alt, encoding="utf-8-sig")); N = json.load(open(neu, encoding="utf-8-sig")); z = 0; jetzt = int(time.time() * 1000)
    for c, L in N.items():
        if not isinstance(L, list) or not isinstance(A.get(c), list): continue
        da = {str(r.get("id")): r for r in A[c] if isinstance(r, dict) and r.get("id") is not None}
        for r in L:
            a = da.get(str(r.get("id"))) if isinstance(r, dict) else None
            if not a: continue
            fa = a.get("_ft") if isinstance(a.get("_ft"), dict) else {}; fn = dict(r["_ft"]) if isinstance(r.get("_ft"), dict) else {}
            t = r.get("geaendert") if isinstance(r.get("geaendert"), (int, float)) and r["geaendert"] > (a.get("geaendert") or 0) else jetzt; m = 0
            jw = []
            for f in set(a) | set(r):
                if f in ("id", "geaendert", "_ft") or c == "filaments" and (f in ("rest", "status", "genutzt", "notiz_verbrauch") or f.startswith(("bk", "xl_"))): continue
                if a.get(f) != r.get(f) and (fn.get(f) or 0) == (fa.get(f) or 0) and (fn.get(f) or 0) < t: fn[f] = int(t); m = 1
                if c == "projects" and f == "positionen" and a.get(f) != r.get(f) and (fn.get("pz") or 0) == (fa.get("pz") or 0): jw = pos_zeiten(a.get(f), r.get(f), fn, max(t, fn.get(f) or 0)) or []; m = 1
            noch = {e.get("id") for x in r.get("positionen") or [] if isinstance(x, dict) for e in (x.get("abbuchungen") or []) + (x.get("fehldrucke") or []) if isinstance(e, dict)} if jw else ()
            for i in jw:
                if i not in noch: r["jd_%s" % i] = {"weg": 1, "t": int(t)}
            if m: r["_ft"] = fn; z += 1
    if z: json.dump(N, open(neu, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return z
def main():
    VT_LAUF = globals().setdefault("VT_LAUF", {"t": ""})
    def verteilen_step(aktiv):
        """Eingaben und Dateien aus 00_EINGANG in die Projektordner verteilen (verteilen.py). Stört den übrigen Abgleich nie."""
        if "__file__" not in globals() or getattr(os, "environ", {}).get("OHNE_VERTEILEN"): VT_LAUF["t"] = ""; return ""  # nur ältere Prüfstände, die den Baustein nicht kennen
        try:
            import verteilen
            VT_LAUF["t"] = str(verteilen.lauf(sys.modules[__name__], aktiv) or "")
        except Exception as e: VT_LAUF["t"] = "" if isinstance(e, ImportError) and not getattr(os, "environ", {}).get("GITHUB_ACTIONS") else "FEHLER Verteilen (%s)" % type(e).__name__  # auf GitHub ist ein fehlender Baustein immer ein Fehler
        return VT_LAUF["t"]
    token()
    try: BK = backup()
    except Exception: BK = "FEHLER Sicherung fehlgeschlagen"
    bk_ok = not str(BK or "").startswith("FEHLER")
    w = tempfile.mkdtemp(); L = os.path.join(w, "L"); out = os.path.join(w, "out"); os.makedirs(L)
    # Läuft die Windows-App gerade (Herzschlag < 20 Min)? Speichert sie im Ordner am PC, gleicht sie selbst ab -> diesen Lauf auslassen.
    # Speichert sie direkt in der Cloud (cloud = true, seit 27.12.2026), macht dieser Abgleich alles ausser den Rechnungsaufträgen: die legt die Hauptapp selbst an.
    fest = bool(globals().get("WDH")) and bool(globals().get("HAUPT"))  # Wiederholung desselben Laufs: war die Hauptapp beim ersten Versuch offen, legt dieser Lauf nie Rechnungsaufträge an, auch wenn ihr Lebenszeichen inzwischen abgelaufen ist
    globals()["HAUPT"] = fest; hb = os.path.join(w, "hb.json"); hst = os.path.join(w, "hst.json"); LZ = []
    try:
        if get("00_HUB/System/laptop_status.json", hb): LZ.append(json.load(open(hb, encoding="utf-8-sig")))
    except Unklar: raise
    except Exception: pass
    try:  # dasselbe Lebenszeichen steht in den Hub-Daten: kommt auch an, wenn OneDrive am PC mit dem Hochladen nicht nachkommt
        if get("00_HUB/hub-daten.json", hst): LZ += [x for x in json.load(open(hst, encoding="utf-8-sig")).get("einstellungen") or [] if isinstance(x, dict) and x.get("id") == "status"]
    except Unklar: raise
    except Exception: pass
    LZ = [x for x in LZ if isinstance(x, dict) and str(x.get("geraet", "")).startswith("Windows-App") and isinstance(x.get("laptop"), (int, float)) and time.time() * 1000 - x["laptop"] < 20 * 60000]
    hbj = max(LZ, key=lambda x: x["laptop"]) if LZ else None
    if hbj and hbj.get("cloud") is True: globals()["HAUPT"] = True
    elif hbj:
        VT = verteilen_step(True)  # Projektordner und Verteilen laufen auch, wenn die Windows-App offen ist
        if VT.startswith("FEHLER"): bk_ok = False; BK = "; ".join(x for x in (VT, str(BK or "")) if x)
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": bk_ok, "uebersprungen": True, "text": "übersprungen – Windows-App aktiv" + ("" if bk_ok else " · " + BK) + (" · " + VT if VT and bk_ok else ""), **({"backup": BK} if BK else {})}); bericht_step(); print("OK (Windows-App aktiv, übersprungen)"); return
    verteilen_step(False)
    files = {"hub": ("00_HUB/hub-daten.json", "hub-daten.json"), "xlsx": ("01_Material/Materialbestand.xlsx", "Materialbestand.xlsx"),
             "stand": ("00_HUB/System/excel_stand.json", "excel_stand.json"), "journal": ("00_HUB/System/journal.json", "journal.json"),
             "jstand": ("00_HUB/System/journal_stand.json", "journal_stand.json"), "lstand": ("00_HUB/System/listen_stand.json", "listen_stand.json")}
    M = {k: get(rel, os.path.join(w, n)) for k, (rel, n) in files.items()}
    if not M["hub"]: die("hub-daten.json nicht gefunden")
    lists = {}
    for n in ("Projekte.xlsx", "Wartung.xlsx", "Station.xlsx", "Eingaben.xlsx", "Auswertung.xlsx"):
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
    try:  # Zahlen mit Dezimalkomma aus Excel überall als Zahl
        with open(os.path.join(out, "hub-daten.json"), encoding="utf-8-sig") as f0: hn = json.load(f0)
        with open(P("hub-daten.json"), encoding="utf-8-sig") as f0: ha = json.load(f0)
        if isinstance(hn, dict) and norm_zahlen(hn, ha if isinstance(ha, dict) else None):
            with open(os.path.join(out, "hub-daten.json"), "w", encoding="utf-8") as f0: json.dump(hn, f0, ensure_ascii=False, indent=1)
    except Exception: pass  # ungültiges JSON meldet die Prüfung danach
    try: neu_kennzeichnen(P("hub-daten.json"), os.path.join(out, "hub-daten.json"), [x for _, _, x in extra])
    except Exception: pass  # ungültiges JSON meldet die Prüfung danach
    hv = hub_voll(P("hub-daten.json"), os.path.join(out, "hub-daten.json"))
    if hv:  # unvollständiges oder kaputtes Ergebnis: nichts hochladen (nie einen vollständigen Stand ersetzen)
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Listen-Abgleich lieferte ein unvollständiges Ergebnis (%s) – nichts hochgeladen" % hv, **({"backup": BK} if BK else {})}); print("FEHLER: Ergebnis unvollständig – nichts hochgeladen"); return
    try: bericht = open(os.path.join(out, "bericht.txt"), encoding="utf-8-sig").read()
    except Exception: bericht = "FEHLER Bericht fehlt oder nicht lesbar"  # ohne Bericht ist unklar, ob alles stimmt (wie die Hauptapp)
    if not bericht.strip(): bericht = "FEHLER Bericht leer"
    if re.search("fehler", re.sub("«[^»\n]*»", "", bericht), re.I):  # gemeldeter Listenfehler: wie die Hauptapp nichts hochladen
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Listen-Abgleich mit Fehler – nichts hochgeladen, der nächste Lauf versucht es nochmals", **({"backup": BK} if BK else {})}); print("FEHLER: Listen-Abgleich – nichts hochgeladen"); return
    try:  # Teile im Excel nicht eindeutig zuzuordnen: im Protokoll nennen, damit die Änderung nicht still wegfällt
        uk = re.findall(r"Teile von \[(.+?)\] nicht übernommen", bericht); nm = {str(x.get("id")): str(x.get("name") or "") for x in json.load(open(os.path.join(out, "hub-daten.json"), encoding="utf-8-sig")).get("projects") or []} if uk else {}
        uk = "Projekte.xlsx: Teile von %s nicht übernommen, weil nicht eindeutig ist, welche Zeile welches Teil ist – bitte im Hub ändern" % ", ".join("«%s»" % (nm.get(i) or i)[:40] for i in uk) if uk else ""
    except Exception: uk = ""
    uk = "; ".join([uk] * bool(uk) + re.findall(r"^Rechnungsjournal: (Rechnung .+ nicht übernommen .+)$", bericht, re.M))  # bezahlte Rechnung im Excel mit anderem Betrag
    globals()["TEILE_UNKLAR"] = uk
    rg_err = None
    rg_neu = rg_ue = 0  # läuft die Hauptapp, legt nur sie Rechnungsaufträge an (nie zwei Aufträge für denselben Beleg)
    try:
        if not globals().get("HAUPT"): _, rg_neu, rg_ue = rg_step(w, os.path.join(out, "hub-daten.json"))
    except Exception as e: rg_neu = rg_ue = 0; rg_err = type(e).__name__; print("Hinweis: Offerte/Rechnung übersprungen (%s)" % rg_err)
    try: feldzeiten(P("hub-daten.json"), os.path.join(out, "hub-daten.json"))
    except Exception: pass  # nur Zusatzangaben, ohne sie gilt wie bisher die Änderungszeit des Eintrags
    up = 0; fehler = ""
    def up1(rel, src, local, m, hilf=False):
        nonlocal up
        if not os.path.exists(src) or (local and same(src, local)): return
        put(rel, src, m.get("eTag") if m else None, **({"frei": True} if hilf else {} if m else {"neu": True})); up += 1  # Listen/Excel nur mit Version, fehlende nur neu anlegen (nie über eine inzwischen erstellte Datei); Standdateien sind eigene Hilfsdateien
    try:
        def norm(f):
            try: d = json.load(open(f, encoding="utf-8")); d.pop("gespeichert", None); return json.dumps(d, sort_keys=True, ensure_ascii=False)
            except Exception: return None
        if norm(os.path.join(out, "hub-daten.json")) != norm(P("hub-daten.json")):
            put("00_HUB/hub-daten.json", os.path.join(out, "hub-daten.json"), M["hub"].get("eTag")); up += 1
        if M["xlsx"]: up1("01_Material/Materialbestand.xlsx", os.path.join(out, "Materialbestand.xlsx"), P("Materialbestand.xlsx"), M["xlsx"])
        up1("00_HUB/System/excel_stand.json", os.path.join(out, "excel_stand.json"), P("excel_stand.json"), None, True)
        for n, m in lists.items():
            try: up1("00_HUB/Listen/" + n, os.path.join(out, "Listen", n), os.path.join(L, n), m)
            except RuntimeError:
                if n != "Auswertung.xlsx": raise  # nur zum Lesen: gerade geöffnet oder geändert stört den Abgleich nie, der nächste Lauf schreibt sie neu
        up1("00_HUB/System/listen_stand.json", os.path.join(out, "listen_stand.json"), P("listen_stand.json"), None, True)  # erst nach allen Listen: scheitert eine Liste, bleibt der alte Stand und der nächste Lauf prüft sie nochmals
        ju = os.path.join(out, "journal_updates.json")
        if os.path.exists(ju):
            neu = json.load(open(ju, encoding="utf-8"))
            if neu:
                rj = "00_HUB/System/rechnungen/journal_updates.json"; jok = False; jbasis = None; jkonf = []
                for _ in range(3):  # nur mit Version ersetzen; bei gleichzeitiger Änderung neu lesen und zusammenführen
                    cur = os.path.join(w, "ju_cur.json"); alt = []; mj = get(rj, cur)
                    if mj:
                        try: alt = json.load(open(cur, encoding="utf-8-sig"))
                        except Exception: alt = None
                        if not isinstance(alt, list): break  # beschädigt: nie überschreiben, sichtbar melden
                    jk = lambda e: json.dumps([str(e.get("nr")), str(e.get("kunde") or "").strip()]) if isinstance(e, dict) and e.get("nr") else json.dumps(e, sort_keys=True)
                    byk = {}; jkonf = []; jweg = []
                    for e in alt: byk[jk(e)] = {**byk.get(jk(e), {}), **e} if isinstance(e, dict) else e
                    if jbasis is None: jbasis = json.loads(json.dumps(byk))  # Stand beim ersten Lesen
                    for e in neu:
                        k = jk(e)
                        if not isinstance(e, dict): byk[k] = e; continue
                        da = byk.get(k) if isinstance(byk.get(k), dict) else {}; b0 = jbasis.get(k) if isinstance(jbasis.get(k), dict) else {}
                        if b0 and not da: jweg.append("Rechnung %s (%s)" % (e.get("nr"), e.get("kunde") or "?")); continue  # ganze Zeile seit dem ersten Lesen gelöscht: bleibt gelöscht, nie ein Rest ohne Nummer und Kunde
                        # seit dem ersten Lesen von jemand anderem geändert und anders als hier: der gespeicherte Wert bleibt, beide werden genannt
                        streit = [f for f in e if (da.get(f) or None) != (b0.get(f) or None) and (da.get(f) or None) != (e[f] or None)]  # auch eine gleichzeitige Löschung ist eine Änderung
                        jkonf += ["Rechnung %s (%s) %s: «%s» gespeichert, «%s» aus dem Hub nicht eingetragen" % (e.get("nr"), e.get("kunde") or "?", f, da.get(f) or "gelöscht", e[f] or "gelöscht") for f in streit]
                        byk[k] = {**da, **{f: v for f, v in e.items() if f not in streit}, **({"konflikt": {f: e[f] for f in streit}} if streit else {})}
                    merged = list(byk.values())
                    if json.dumps(merged, sort_keys=True) == json.dumps(alt, sort_keys=True): jok = True; break
                    json.dump(merged, open(ju, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                    try: put(rj, ju, mj.get("eTag") if mj else None, **({} if mj else {"neu": True})); up += 1; jok = True; break
                    except RuntimeError as e:
                        if str(e) not in ("geändert", "ohne Versionskennung"): raise
                if jok and (jkonf or jweg): fehler = "Bezahlt-Angabe gleichzeitig verschieden geändert – bitte prüfen: " + "; ".join([z + ": Eintrag gleichzeitig gelöscht – bleibt gelöscht, Angabe aus dem Hub nicht eingetragen" for z in jweg] + jkonf)[:400]
                if not jok: fehler = "Bezahlt-Angaben fürs Rechnungsjournal nicht gespeichert (%s) – nichts überschrieben, bitte journal_updates.json prüfen" % ("Datei beschädigt" if not isinstance(alt, list) else "gleichzeitig geändert")
        if not fehler or fehler.startswith("Bezahlt-Angabe gleichzeitig"): up1("00_HUB/System/journal_stand.json", os.path.join(out, "journal_stand.json"), P("journal_stand.json"), None, True)  # erst nach den Bezahlt-Angaben
    except RuntimeError as e:
        if not up: rg_zurueck(w)  # Hub-Stand nicht gespeichert: neue Rechnungsaufträge dieses Laufs gelten nicht
        if str(e) == "geändert" and not up and globals().get("WDH", 0) < 2:  # die Hub-Daten wurden gerade von einem Gerät gespeichert: mit dem neuen Stand nochmals
            globals()["WDH"] = globals().get("WDH", 0) + 1; time.sleep(5); return main()
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Datei wurde während des Abgleichs geändert – nächster Lauf holt es nach" if str(e) == "geändert" else ("OneDrive meldete keine Versionskennung – nicht überschrieben, nächster Lauf holt es nach" if str(e) == "ohne Versionskennung" else "Upload-Fehler")})
        print("Abgleich verschoben (Datei gerade geändert)"); return
    try: meld_speichern(w)
    except Exception: print("Hinweis: Mitteilung zu angepassten Belegen nicht gespeichert")
    # verarbeitete Konfliktkopien nach _zu_loeschen verschieben (nie löschen)
    if extra:
        dz = meta("_zu_loeschen")
        if dz:
            for nm, iid, _ in extra:
                S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, json={"parentReference": {"id": dz["id"]}, "name": nm.replace(".json", "_%d.json" % int(time.time()))}, timeout=30)
    try: kopien_weg()
    except Exception: pass  # nur Aufräumen: der nächste Lauf versucht es wieder
    # fehler: sichtbarer Text aus dem Hochladen oder leer
    txt = "; ".join(t for t in [str(fehler) if fehler else "", str(globals().get("TEILE_UNKLAR") or ""), (globals().get("VT_LAUF") or {}).get("t", ""), "" if bk_ok else str(BK), ("Offerte/Rechnung: Fehler (%s) – nächster Lauf versucht es nochmals" % rg_err) if rg_err else "", ("Offerte/Rechnung: OneDrive bei %d Auftrag/Aufträgen nicht lesbar – nächster Lauf" % len(RG_UNKLAR)) if RG_UNKLAR else "", ("Offerte/Rechnung: %d Rückmeldung(en) unlesbar, nicht passend oder mit Fehler – im Hub als Fehler markiert" % (globals().get("RG_Z") or {}).get("unlesbar", 0)) if (globals().get("RG_Z") or {}).get("unlesbar") else "", ("Offerte/Rechnung: %d Auftrag/Aufträge konnten nicht zurückgezogen werden – bitte im Rechnungsordner prüfen" % (globals().get("RG_Z") or {}).get("storno_fehler", 0)) if (globals().get("RG_Z") or {}).get("storno_fehler") else ""] if t) or "ok"
    log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": not fehler and bk_ok and not str((globals().get("VT_LAUF") or {}).get("t", "")).startswith("FEHLER") and not rg_err and not RG_UNKLAR and not (globals().get("RG_Z") or {}).get("unlesbar") and not (globals().get("RG_Z") or {}).get("storno_fehler"), "hochgeladen": up, "konfliktkopien": len(extra), **({"rechnungsauftraege": rg_neu} if rg_neu else {}), **({"rechnungen_uebernommen": rg_ue} if rg_ue else {}), "text": txt, **({"backup": BK} if BK else {})})
    bericht_step()  # vor dem Versand, damit der Bericht gleich mitgeht
    try: pm = push_step()
    except Exception: pm = "Mitteilungen: Fehler"
    if pm and (str(pm).startswith("Mitteilungen: Fehler") or str(pm).startswith("Mitteilungen: übersprungen")):  # Versand gescheitert oder unklar: eigener roter Eintrag, damit der Lauf nicht grün erscheint
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "nur_push": True, "text": str(pm)})
    print("OK – %d Datei(en) aktualisiert" % up + (" · Mitteilungen gesendet" if pm and "gesendet" in pm else ""))

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: die(type(e).__name__)
    finally: bericht_step()  # endete der Abgleich vorher (z. B. Listenfehler), kommt der Bericht trotzdem

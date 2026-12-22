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
    s = S.post(G + q(rel) + ":/createUploadSession", json={"item": {"@microsoft.graph.conflictBehavior": "replace"}}, headers={"If-Match": etag} if etag else {}, timeout=30)
    if s.status_code == 412: raise RuntimeError("geändert")
    url = s.json()["uploadUrl"]; CH = 320 * 1024 * 20
    for o in range(0, len(data), CH):
        part = data[o:o + CH]
        r = requests.put(url, data=part, headers={"Content-Range": "bytes %d-%d/%d" % (o, o + len(part) - 1, len(data))}, timeout=120)
        if r.status_code not in (200, 201, 202): raise RuntimeError("Upload %d" % r.status_code)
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

def log(entry):
    rel = "00_HUB/System/github_abgleich_log.json"
    for _ in range(3):  # Verlauf nur mit passender Version ersetzen; bei gleichzeitiger Änderung neu lesen und Eintrag anhängen
        t = tempfile.mktemp(); old = []
        try: m = get(rel, t)
        except Exception: print("Hinweis: Verlauf gerade nicht lesbar – nicht überschrieben"); return  # sonst ginge der bisherige Verlauf verloren
        if m:
            try: old = json.load(open(t, encoding="utf-8"))
            except Exception: print("Hinweis: Verlauf beschädigt – nicht überschrieben"); return
        old = (old if isinstance(old, list) else [])[-199:] + [entry]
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
    try: am = meta("00_HUB/System/automatik_log.txt")
    except Unklar: return "Mitteilungen: übersprungen (Laptop-Status nicht lesbar)"  # im Zweifel nicht zweiter Absender
    if am:
        try: t_am = datetime.fromisoformat(am["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp()
        except Exception: return "Mitteilungen: übersprungen (Zeit der Windows-Automatik unbekannt)"  # im Zweifel nicht zweiter Absender
        if time.time() - t_am < 45 * 60: return "Laptop sendet selbst"
    gm_ger = get("00_HUB/System/push/geraete.json", os.path.join(sysd, "push", "geraete.json"))
    if not gm_ger: return
    gm = None
    for rel in ("00_HUB/hub-daten.json", "00_HUB/System/automatik_log.txt", "00_HUB/System/github_abgleich_log.json", "00_HUB/System/cloud/cloud_log.json",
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
    if not get("00_HUB/System/push_senden.py", ps): return
    alt = {n: open(os.path.join(sysd, "push", n), "rb").read() if os.path.exists(os.path.join(sysd, "push", n)) else None for n in ("gesendet.json", "geraete.json")}
    key = None  # Sende-Schlüssel: Secret VAPID_PRIVATE_KEY oder direkt aus OneDrive (00_HUB/System/schluessel) – wird nie ausgegeben
    if not os.environ.get("VAPID_PRIVATE_KEY", "").strip():
        key = os.path.join(tempfile.mkdtemp(), "k.pem")
        if not get("00_HUB/System/schluessel/push_vapid_privat.pem", key): return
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
FS = dict(strom=0.32, kw=0.15, masch=0.2, fehl=0.1, freunde=15, gewerbe=30, marge=0.2, nach=10, einr=15, gph=15, rund=0.05)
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
    return 0
def _preis_spule(fil, mat, farbe, hersteller=None):
    """Preisquelle wie preisSpule() in der App: gleiche Art (PLA/PLA+), gewünschte Marke, dann Rollenwahl B – unabhängig von der Reihenfolge im Lager."""
    import functools
    plus = bool(re.search(r"\+|plus", str(mat or ""), re.I)); hk = str(hersteller).split()[0].lower() if hersteller and str(hersteller).split() else ""
    pl = lambda f: bool(re.search(r"\+|plus", str(f.get("material") or "") + " " + str(f.get("hersteller") or ""), re.I))
    mk = lambda f: (not hk) or str(f.get("hersteller") or "").lower().startswith(hk)
    l = [f for f in fil if not f.get("geloescht") and f.get("preis") and _nm(f.get("material")) == _nm(mat) and (not farbe or str(f.get("farbe") or "").lower() == str(farbe).lower())]
    def cmp(a, b):
        for ka, kb in (((pl(a) != plus), (pl(b) != plus)), ((not mk(a)), (not mk(b))), ((a.get("status") == "Neu / verschlossen"), (b.get("status") == "Neu / verschlossen"))):
            if ka != kb: return int(ka) - int(kb)
        sa, sb = str(a.get("angelegt") or ""), str(b.get("angelegt") or "")
        if sa != sb: return -1 if sa < sb else 1
        return _natcmp(a.get("id"), b.get("id"))
    l.sort(key=functools.cmp_to_key(cmp))
    return l[0] if l else None
def _kg(fil, mat, farbe, hersteller=None):
    f = _preis_spule(fil, mat, farbe, hersteller)
    if f: return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    m = str(mat or "").lower()
    return 35 if "tpu" in m else 30 if "asa" in m else 28 if ("silk" in m or "matt" in m) else 25 if ("petg" in m or "pla" in m) else 30
def _kgx(fil, x):
    if x.get("spule"):  # feste Spule: deren Preis zählt (wie die App)
        for f in fil:
            if f.get("id") == x["spule"] and f.get("preis") and not f.get("geloescht"): return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    return _kg(fil, x.get("material"), x.get("farbe"), x.get("hersteller"))
def ptyp(p): return p.get("preistyp") or ("Nur Filament" if re.search("nur filament", str(p.get("abrechnung") or ""), re.I) else "Freunde")
def ceil05(v): return math.ceil(_jr(v * 1000) / 1000 / FS["rund"]) * FS["rund"]
def ready(p):
    pos = [x for x in (p.get("positionen") or []) if (_n(x.get("anzahl")) or 1) > 0]
    return 0 < len(pos) <= 12 and all(_n(x.get("gramm")) > 0 for x in pos)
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
def positionen(p, fil):
    pos = [x for x in (p.get("positionen") or []) if (_n(x.get("anzahl")) or 1) > 0]
    if not pos: raise ValueError("Keine Teile im Projekt")  # gleiche Prüfungen wie invPositions in der App
    miss = [str(x.get("teil")) for x in pos if not _n(x.get("gramm")) > 0]
    if miss: raise ValueError("Gramm fehlen bei: " + ", ".join(miss) + " – zuerst slicen oder eintragen")
    if len(pos) > 12: raise ValueError("Mehr als 12 Teile – das Rechnungstool fasst höchstens 12 Positionen")
    t = ptyp(p); stk = sum((_n(x.get("anzahl")) or 1) for x in pos); rows = []
    for x in pos:
        n = _n(x.get("anzahl")) or 1; g = _n(x.get("gramm")); kg = _kgx(fil, x)
        h = _n(x.get("minuten")) / 60 if _n(x.get("minuten")) else g / FS["gph"]
        filk = g / 1000 * kg; mat = g * (1 + FS["fehl"]) / 1000 * kg; kost = mat + h * FS["kw"] * FS["strom"] + h * FS["masch"]; arb = (FS["nach"] + FS["einr"] / stk) / 60
        u = filk if t == "Nur Filament" else kost if t == "Material (ohne Lohn)" else kost + arb * FS["freunde"] if t == "Freunde" else kost + arb * FS["gewerbe"]
        if t == "Gewerblich + Marge": u *= 1 + FS["marge"]
        suf = " (" + " ".join(v for v in [x.get("material"), x.get("farbe")] if v) + (", %d g" % _jr(g) if t == "Nur Filament" else "") + ")"
        tl = str(x.get("teil") or "Teil")
        rows.append({"beschreibung": (tl[:max(20, 89 - len(suf))] + "…" if len(tl) + len(suf) > 90 else tl) + suf, "menge": n, "u": u})
    vk = p.get("verkaufspreis"); fix = _n(vk) if vk not in (None, "") else None
    if fix is not None:
        su = sum(r["u"] * r["menge"] for r in rows) or 1
        for r in rows: r["preis"] = _jr(_jr(r["u"] * fix / su * 20 * 1e9) / 1e9) / 20  # wie die App: Rechenungenauigkeit vor dem Runden entfernen
        T = _jr(fix * 100); P = [_jr(r["preis"] * 100) for r in rows]; M = [int(r["menge"]) if float(r["menge"]).is_integer() else r["menge"] for r in rows]
        D = T - sum(P[i] * M[i] for i in range(len(rows)))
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
                if not wb: raise ValueError("Fixpreis lässt sich mit diesen Teilen (höchstens 12 Positionen) nicht ohne negative Stückpreise auf den Rappen genau verteilen (Rest CHF %.2f) – Fixpreis leicht anpassen" % (D / 100))
                rows[wb[0]]["preis"] = (P[wb[0]] - wb[1]) / 100
                if wb[2]: rows.append({"beschreibung": "Rundungsausgleich", "menge": 1, "preis": wb[2] / 100})
            else: raise ValueError("Fixpreis lässt sich mit diesen Teilen (höchstens 12 Positionen) nicht ohne negative Stückpreise auf den Rappen genau verteilen (Rest CHF %.2f) – Fixpreis leicht anpassen" % (D / 100))
    else:
        for r in rows: r["preis"] = ceil05(r["u"])
    def num(v): return int(v) if float(v).is_integer() else v
    return [{"beschreibung": r["beschreibung"], "menge": num(r["menge"]), "preis": num(_jr(r["preis"] * 100) / 100)} for r in rows]
def sig(p, fil=None):
    def num(v): v = _n(v); return int(v) if v.is_integer() else v
    pos = p.get("positionen") or []
    try: pr = [r["preis"] for r in positionen(p, fil or [])]
    except Exception: pr = None
    a = [[[x.get("teil"), x.get("material"), x.get("farbe"), num(x.get("gramm")), num(_n(x.get("anzahl")) or 1), num(x.get("minuten"))] for x in pos], ptyp(p), (num(p.get("verkaufspreis")) if isinstance(p.get("verkaufspreis"), float) else p.get("verkaufspreis")),
         [num(_jr(_kgx(fil or [], x) * 100) / 100) for x in pos], pr]  # inkl. Kilopreis der Spule und der daraus berechneten Stückpreise (wie die App)
    return json.dumps(a, ensure_ascii=False, separators=(",", ":"))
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
def _kn(v): return " ".join(str(v or "").split()).casefold()
def _erst(p):
    m = re.match(r"^pr([0-9a-z]{6,})$", str(p.get("id") or ""))
    return int(m.group(1), 36) if m else 0
RG_ARTEN = ("offerte", "rechnung", "beide")
def _betr(v):
    try:
        if v is None or v == "" or isinstance(v, bool): return None
        x = float(v); return x if x == x and abs(x) != float("inf") else None
    except Exception: return None
def rg_pruefe(a, e):
    """Rückmeldung gegen GENAU die gestellte Anfrage prüfen – dieselbe Regel wie rgPruefe in index.html (Web und Desktop).
    a = {id, anfrage, art, sig, kunde, total, nr}. Rückgabe (ok, grund, of, rg, fe)."""
    if not isinstance(e, dict): return False, "Rückmeldung des Rechnungstools ist unlesbar – nichts übernommen.", None, None, []
    if e.get("anfrage") in (None, ""): return False, "Rückmeldung des Rechnungstools ohne Anfragezeit – nichts übernommen, bitte im Rechnungstool prüfen.", None, None, []
    try: an = int(e.get("anfrage"))
    except Exception: return False, "andere", None, None, []
    if an != int(a["anfrage"]) or e.get("job_id") != a["id"]: return False, "andere", None, None, []
    if a.get("art") not in RG_ARTEN or e.get("art") != a.get("art"):
        return False, "Rückmeldung ohne passende Belegart (%s statt %s) – nichts übernommen, bitte im Rechnungstool prüfen." % ("fehlt" if e.get("art") is None else str(e.get("art"))[:20], a.get("art")), None, None, []
    if e.get("sig") and a.get("sig") and "unbekannt" not in (e.get("sig"), a.get("sig")) and e.get("sig") != a.get("sig"): return False, "andere", None, None, []
    ek = e.get("kunde"); ekn = ek.get("name") if isinstance(ek, dict) else ek
    hat = bool(e.get("nr") or e.get("offerte"))
    if (hat and not str(ekn or "").strip()) or (str(ekn or "").strip() and _kn(ekn) != _kn(a.get("kunde"))): return False, "andere", None, None, []
    w_of, w_rg = a["art"] != "rechnung", a["art"] != "offerte"; fe = []; soll = _betr(a.get("total")); of = rg = None
    passt = lambda b: soll is None or abs(b - soll) <= 0.05 + 1e-9
    if w_of:
        o = e.get("offerte")
        if isinstance(o, dict) and o:
            nr = str(o.get("nr") or "").strip(); b = _betr(o.get("total"))
            if not nr: fe.append("Offerte: Rückmeldung ohne Nummer – nicht übernommen")
            elif b is None: fe.append("Offerte %s: Rückmeldung ohne Betrag – nicht übernommen" % nr)
            elif not passt(b): fe.append("Offerte %s: Betrag CHF %.2f statt CHF %.2f angefragt – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, b, soll))
            else: of = {"nr": nr, "total": o.get("total"), "pdf": o.get("pdf"), "datum": o.get("datum"), "gueltig": o.get("gueltig")}
        elif e.get("offerte_fehler"): fe.append("Offerte: " + str(e["offerte_fehler"]))
        else: fe.append("Offerte: Rückmeldung ohne Beleg und ohne Fehlermeldung")
    elif e.get("offerte"): fe.append("Offerte %s zurückgemeldet, aber nicht angefordert – nicht eingetragen" % ((e["offerte"] or {}).get("nr") if isinstance(e["offerte"], dict) else "?"))
    if w_rg:
        if e.get("ok") and str(e.get("nr") or "").strip():
            nr = str(e["nr"]).strip(); b = _betr(e.get("total"))
            if a.get("nr") and nr != str(a["nr"]): fe.append("Rechnung %s statt %s zurückgemeldet – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, a["nr"]))
            elif b is None: fe.append("Rechnung %s: Rückmeldung ohne Betrag – nicht übernommen" % nr)
            elif not passt(b): fe.append("Rechnung %s: Betrag CHF %.2f statt CHF %.2f angefragt – nicht übernommen, bitte im Rechnungstool prüfen" % (nr, b, soll))
            else: rg = {"nr": nr, "total": e.get("total"), "pdf": e.get("pdf"), "datum": e.get("datum")}
        elif e.get("fehler"): fe.append("Rechnung: " + str(e["fehler"]))
        else: fe.append("Rechnung: Rückmeldung ohne Beleg und ohne Fehlermeldung")
    elif e.get("nr"): fe.append("Rechnung %s zurückgemeldet, aber nur eine Offerte angefordert – nicht eingetragen, bitte im Rechnungstool prüfen" % e["nr"])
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
    return isinstance(x, dict) and isinstance(y, dict) and str(x.get("anfrage")) == str(y.get("anfrage")) and x.get("job_id") == y.get("job_id") and (x.get("art") or "") == (y.get("art") or "") and (x.get("sig") or "") == (y.get("sig") or "") and k(x.get("kunde")) == k(y.get("kunde"))
def rg_step(w, hubfile):
    """Liest hub-daten (Ergebnis von hub_sync), trägt fertige Offerten/Rechnungen ein und legt Aufträge fürs Rechnungstool ab.
    Die Windows-Automatik am Laptop erstellt daraus Offerte + Rechnung im Excel. Gibt (geändert, Anzahl neue Aufträge, Anzahl übernommen) zurück."""
    d = json.load(open(hubfile, encoding="utf-8")); now = int(time.time() * 1000); fil = d.get("filaments") or []
    changed = False; RG_UNKLAR.clear(); RG_JOBS.clear(); RG_Z.update(neu=0, uebern=0, unlesbar=0, storno_fehler=0)
    for p in d.get("projects") or []:
        if p.get("geloescht") or not rg_faehig(p) or not str(p.get("kunde") or "").strip(): continue
        try: changed = _rg_eins(p, d, w, now, fil) or changed
        except Unklar: RG_UNKLAR.append(p["id"]); continue  # OneDrive gerade nicht lesbar: dieses Projekt nicht anfassen (nie «Datei fehlt» annehmen)
        except Exception:
            rg_zurueck(w); raise  # z. B. Upload eines späteren Auftrags gescheitert: schon abgelegte Aufträge dieses Laufs zurückziehen (sonst Datei ohne Anfrage im Hub)
    if changed: json.dump(d, open(hubfile, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return changed, RG_Z["neu"], RG_Z["uebern"]
RG_UNKLAR = []; RG_Z = {"neu": 0, "uebern": 0}; RG_JOBS = []
def rg_zurueck(w):
    """Hub-Stand konnte nicht gespeichert werden: in diesem Lauf abgelegte Aufträge als abgebrochen markieren (sonst Auftrag ohne Anfrage im Hub)."""
    for rel, a in RG_JOBS:
        try:
            cur = os.path.join(w, "stc_%d.json" % abs(hash(rel))); m = get(rel, cur)
            if not m: continue
            try: c = json.load(open(cur, encoding="utf-8-sig"))
            except Exception: continue
            if not _gleich(c, a) or c.get("abgebrochen"): continue  # inzwischen ein neuerer Auftrag (anderes Gerät): nicht anfassen
            f = os.path.join(w, "storno_%d.json" % abs(hash(rel))); json.dump({**a, "abgebrochen": True, "grund": "Hub-Stand nicht gespeichert"}, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            put(rel, f, m.get("eTag"))  # nur genau diese Fassung überschreiben (sonst 412)
        except Exception: RG_Z["storno_fehler"] = RG_Z.get("storno_fehler", 0) + 1  # Rückzug gescheitert: rot protokollieren (der nächste Lauf übernimmt ein trotzdem erstelltes Ergebnis über den rgalt-Weg)
    RG_JOBS.clear()
# Kerninhalt je Datenart – gleiche Liste wie KERN in index.html (gekürzter Datensatz = unvollständig)
KERN = {"projects": ["name", "positionen", "typ", "status"], "filaments": ["material", "farbe", "rest", "netto"], "invoices": ["nr", "betrag", "kunde"],
        "purchases": ["artikel", "status"], "maintenance": ["aufgabe"], "jobs": ["titel"], "equipment": ["name"], "requests": ["typ"], "inputs": ["titel"], "station": ["name"]}
def _leer(v): return v is None or v == "" or (isinstance(v, (list, dict)) and not v)
def kern_verlust(c, alt, neu):
    for f in KERN.get(c, []):
        if not _leer(alt.get(f)) and _leer(neu.get(f)): return f
    return None
def hub_voll(alt, neu):
    """Ergebnis des Listen-Abgleichs vollständig? Alle Datenarten als Listen, keine doppelten oder fehlenden IDs, jeder Eintrag ein Objekt."""
    def _streng(c): raise ValueError("ungültige Zahl " + c)  # NaN/Infinity sind kein gültiges JSON (die App lehnt sie ab)
    try: a = json.load(open(alt, encoding="utf-8-sig"), parse_constant=_streng); n = json.load(open(neu, encoding="utf-8-sig"), parse_constant=_streng)
    except Exception: return "kein gültiges JSON"
    if not isinstance(n, dict): return "kein Objekt"
    if not isinstance(a, dict): a = {}
    for k in list(a) + [x for x in n if x not in a]:  # auch Bereiche, die vorher fehlten (z. B. jobs): ihre Einträge müssen ebenso gültig sein
        nv = n.get(k)
        if k in a:
            if not isinstance(a[k], list): continue
            v = a[k]
        else:
            if k not in KERN or nv is None: continue
            if not isinstance(nv, list): return "%s ungültig" % k
            v = []
        if not isinstance(nv, list): return "%s fehlt" % k
        if any(not isinstance(x, dict) or x.get("id") in (None, "") for x in nv): return "%s: ungültige Einträge" % k
        ids = [str(x["id"]) for x in nv]
        if len(ids) != len(set(ids)): return "%s: doppelte IDs" % k
        weg = {str(x.get("id")) for x in v if isinstance(x, dict)} - set(ids)
        if weg: return "%s: %d Einträge fehlen" % (k, len(weg))
        leer = [x for x in nv if len([f for f in x if f not in ("id", "geaendert", "_ft")]) == 0 and any(isinstance(y, dict) and str(y.get("id")) == str(x["id"]) and len([f for f in y if f not in ("id", "geaendert", "_ft")]) for y in v)]
        if leer: return "%s: %d Einträge ohne Inhalt" % (k, len(leer))
        am = {str(y.get("id")): y for y in v if isinstance(y, dict)}
        kv = [x for x in nv if str(x["id"]) in am and kern_verlust(k, am[str(x["id"])], x)]
        if kv: return "%s: %s gekürzt (%s leer)" % (k, kv[0]["id"], kern_verlust(k, am[str(kv[0]["id"])], kv[0]))
        altids = {str(y.get("id")) for y in v if isinstance(y, dict)}
        if any(str(x["id"]) not in altids and len([f for f in x if f not in ("id", "geaendert", "_ft")]) == 0 for x in nv): return "%s: neuer Eintrag nur mit ID" % k
    if n.get("printer") is not None and not isinstance(n.get("printer"), dict): return "Druckerstatus ungültig"
    _pi = lambda p: isinstance(p, dict) and any(f not in ("geaendert", "_ft") for f in p)
    if _pi(a.get("printer")) and not _pi(n.get("printer")): return "Druckerstatus fehlt oder leer"
    return None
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
            frei = dict(rg_anfrage=None, rg_art=None, rg_anfrage_sig=None, rg_anfrage_total=None, rg_anfrage_nr=None)
            if e.get("job_id") == p["id"] and e.get("anfrage") in (None, ""):  # ohne Anfragezeit: sichtbar, nie endlos «wartet»
                p.update(frei); p["rg_fehler"] = "Rückmeldung des Rechnungstools ohne Anfragezeit – nichts übernommen, bitte im Rechnungstool prüfen und bei Bedarf neu anstossen."; p["rg_fehler_t"] = now
                if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
                p["geaendert"] = now; RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
            try: an_e = int(e.get("anfrage"))
            except Exception: an_e = -1
            if an_e < int(p["rg_anfrage"]): return changed  # ältere Rückmeldung: weiter warten
            ok, grund, of, rg, fe_x = rg_pruefe({"id": p["id"], "anfrage": p["rg_anfrage"], "art": p.get("rg_art") or (e.get("art") if e.get("art") in RG_ARTEN else ""), "sig": p.get("rg_anfrage_sig"), "kunde": p.get("kunde"), "total": rg_soll(p, fil), "nr": p.get("rg_anfrage_nr")}, e)
            if not ok and grund == "andere" and now - int(p["rg_anfrage"]) < 48 * 3600000:  # fremde Rückmeldung: melden, weiter auf die eigene warten
                ek = e.get("kunde"); key = json.dumps([e.get("anfrage"), e.get("art"), ek.get("name") if isinstance(ek, dict) else ek, e.get("nr"), (e.get("offerte") or {}).get("nr") if isinstance(e.get("offerte"), dict) else None], ensure_ascii=False)
                if p.get("rg_fehler_key") != key:
                    p["rg_fehler"] = "Rückmeldung des Rechnungstools passt nicht zu dieser Anfrage oder diesem Kunden – nichts übernommen. Der Hub wartet weiter auf die eigene Rückmeldung; bitte im Rechnungstool prüfen."; p["rg_fehler_t"] = now; p["rg_fehler_key"] = key; p["geaendert"] = now; changed = True
                RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
            if not ok:
                p.update(frei); p["rg_auto_versuch"] = now
                p["rg_fehler"] = "Rückmeldung des Rechnungstools passt nicht zu dieser Anfrage oder diesem Kunden – nichts übernommen. Bitte Offerte/Rechnung neu anstossen." if grund == "andere" else grund; p["rg_fehler_t"] = now
                if p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
                p["geaendert"] = now; RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return True
            sg = p.get("rg_anfrage_sig") or e.get("sig") or "unbekannt"  # nie die heutige Signatur: der Beleg zeigt den Stand der Anfrage
            if p.get("rg_sig") and "rg_sig_of" not in p: p["rg_sig_of"] = p["rg_sig"]
            if p.get("rg_sig") and "rg_sig_rg" not in p: p["rg_sig_rg"] = p["rg_sig"]
            art = p.get("rg_art") or e.get("art")
            if of: p.update(offerte_nr=of["nr"], offerte_betrag=of["total"], offerte_pdf=of.get("pdf"), offerte_datum=of.get("datum"), offerte_gueltig=of.get("gueltig"), rg_sig_of=sg)
            if rg: p.update(rechnung="erstellt", rechnung_nr=rg["nr"], rechnung_betrag=rg["total"], rechnung_pdf=rg.get("pdf"), rechnung_datum=rg.get("datum"), rg_sig_rg=sg)
            elif p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
            fe = list(fe_x) + [x for x in str(p.get("rg_fehler") or "").split(" · ") if x and ((art == "offerte" and x.startswith("Rechnung")) or (art == "rechnung" and x.startswith("Offerte")))]
            p["rg_fehler"] = " · ".join(fe)[:250] if fe else None; p["rg_fehler_t"] = now if fe else None; p["rg_fehler_key"] = None
            p.update(frei); p["geaendert"] = now; changed = True; RG_Z["uebern"] += 1
        return changed
    # 2. Neuer Kundenauftrag, alle Teile geslict -> Auftrag Offerte + Rechnung
    if p.get("offerte_nr") or p.get("rechnung_nr") or p.get("rg_auto_aus") or _erst(p) < RG_AB or not ready(p): return changed
    if now - int(p.get("geaendert") or 0) < 120000: return changed
    if p.get("rg_laeuft") and now - int(p["rg_laeuft"]) < 20 * 60000: return changed
    if p.get("rg_auto_versuch") and now - int(p["rg_auto_versuch"]) < 6 * 3600000: return changed
    if meta("00_HUB/System/rechnungen/%s.json" % p["id"]): return changed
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
        beleg0 = bool(e0 and ((e0.get("ok") and e0.get("nr")) or e0.get("offerte")))
        if beleg0 and e0.get("art") not in RG_ARTEN and e0.get("job_id") == p["id"]:  # unbekannte/fehlende Belegart: nie selbst zur Anfrage machen
            t = "Rückmeldung des Rechnungstools mit unbekannter Belegart (%s) – nichts übernommen, kein neuer Auftrag, bitte im Rechnungstool prüfen." % str(e0.get("art"))[:20]
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
        if beleg0 and e0.get("anfrage") is not None and e0.get("job_id") == p["id"] and _kn(k0) == _kn(p["kunde"]) \
                and e0.get("nr") not in alte and (e0.get("offerte") or {}).get("nr") not in alte:
            p["rg_anfrage"] = int(e0["anfrage"]); p["rg_art"] = e0["art"]; p["rg_anfrage_sig"] = e0.get("sig") or "unbekannt"; p["geaendert"] = now; changed = True; return changed  # Art aus der Rückmeldung nur, wenn gültig; Betrag unbekannt -> Prüfung über Signatur/Kalkulation  # Stand der damaligen Anfrage unbekannt -> «geändert»-Hinweis statt stiller Übernahme
        if isinstance(e0, dict) and not beleg0 and not e0.get("fehler") and not e0.get("offerte_fehler") and e0.get("job_id") in (None, p["id"]):  # Rückmeldung ohne Beleg und ohne Fehler ({} oder nur job_id): unklar – kein zweiter Auftrag
            t = "Rückmeldung des Rechnungstools ohne Beleg und ohne Fehlermeldung – kein neuer Auftrag, bitte im Rechnungstool prüfen."
            if p.get("rg_fehler") != t: p["rg_fehler"] = t; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True
            RG_Z["unlesbar"] = RG_Z.get("unlesbar", 0) + 1; return changed
        if beleg0 and (e0.get("nr") not in alte and (e0.get("offerte") or {}).get("nr") not in alte):  # Beleg vorhanden, aber nicht eindeutig zuzuordnen: keinen zweiten Auftrag erzeugen
            p["rg_fehler"] = "Rückmeldung des Rechnungstools konnte nicht eindeutig zugeordnet werden (Kunde oder Kennung fehlt) – kein neuer Auftrag, bitte im Rechnungstool prüfen."; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; return changed
    adr = p.get("kunde_adresse") or {}
    if adr.get("fuer") and adr.get("fuer") != str(p["kunde"]).strip(): adr = {}  # Adresse gehört zu einem anderen Kunden
    try: pos = positionen(p, fil)
    except ValueError as x:
        p["rg_fehler"] = str(x)[:250]; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; return changed
    sg_now = sig(p, fil)
    auftrag = {"job_id": p["id"], "art": "beide", "anfrage": now, "quelle": "cloud", "sig": sg_now, "kunde": {"name": str(p["kunde"]).strip(), **({k: adr[k] for k in ("strasse", "plzort") if adr.get(k)})},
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
    p["rg_anfrage"] = now; p["rg_art"] = "beide"; p["rg_anfrage_sig"] = sg_now; p["rg_anfrage_total"] = round(sum(round(float(r["preis"]) * 100) * float(r["menge"]) for r in pos) / 100, 2); p["rg_anfrage_nr"] = None; p["rg_letzte_anfrage"] = now
    p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; RG_Z["neu"] += 1
    return changed


def main():
    token()
    try: BK = backup()
    except Exception: BK = "FEHLER Sicherung fehlgeschlagen"
    bk_ok = not str(BK or "").startswith("FEHLER")
    w = tempfile.mkdtemp(); L = os.path.join(w, "L"); out = os.path.join(w, "out"); os.makedirs(L)
    # Läuft die Windows-App gerade (Herzschlag < 20 Min), gleicht sie selbst ab -> diesen Lauf auslassen
    hb = os.path.join(w, "hb.json")
    if get("00_HUB/System/laptop_status.json", hb):
        try:
            hbj = json.load(open(hb, encoding="utf-8-sig"))
            if str(hbj.get("geraet", "")).startswith("Windows-App") and time.time() * 1000 - hbj.get("laptop", 0) < 20 * 60000:
                log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": bk_ok, "uebersprungen": True, "text": "übersprungen – Windows-App aktiv" + ("" if bk_ok else " · " + BK), **({"backup": BK} if BK else {})}); print("OK (Windows-App aktiv, übersprungen)"); return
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
    hv = hub_voll(P("hub-daten.json"), os.path.join(out, "hub-daten.json"))
    if hv:  # unvollständiges oder kaputtes Ergebnis: nichts hochladen (nie einen vollständigen Stand ersetzen)
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Listen-Abgleich lieferte ein unvollständiges Ergebnis (%s) – nichts hochgeladen" % hv, **({"backup": BK} if BK else {})}); print("FEHLER: Ergebnis unvollständig – nichts hochgeladen"); return
    bericht = open(os.path.join(out, "bericht.txt"), encoding="utf-8").read() if os.path.exists(os.path.join(out, "bericht.txt")) else ""
    rg_err = None
    try: _, rg_neu, rg_ue = rg_step(w, os.path.join(out, "hub-daten.json"))
    except Exception as e: rg_neu = rg_ue = 0; rg_err = type(e).__name__; print("Hinweis: Offerte/Rechnung übersprungen (%s)" % rg_err)
    up = 0
    def up1(rel, src, local, m):
        nonlocal up
        if not os.path.exists(src) or (local and same(src, local)): return
        put(rel, src, m.get("eTag") if m else None, frei=not m); up += 1  # Listen/Excel nur mit Version; Standdateien sind eigene Hilfsdateien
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
                    put("00_HUB/System/rechnungen/journal_updates.json", ju, frei=True); up += 1
    except RuntimeError as e:
        if not up: rg_zurueck(w)  # Hub-Stand nicht gespeichert: neue Rechnungsaufträge dieses Laufs gelten nicht
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "text": "Datei wurde während des Abgleichs geändert – nächster Lauf holt es nach" if str(e) == "geändert" else ("OneDrive meldete keine Versionskennung – nicht überschrieben, nächster Lauf holt es nach" if str(e) == "ohne Versionskennung" else "Upload-Fehler")})
        print("Abgleich verschoben (Datei gerade geändert)"); return
    # verarbeitete Konfliktkopien nach _zu_loeschen verschieben (nie löschen)
    if extra:
        dz = meta("_zu_loeschen")
        if dz:
            for nm, iid, _ in extra:
                S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, json={"parentReference": {"id": dz["id"]}, "name": nm.replace(".json", "_%d.json" % int(time.time()))}, timeout=30)
    fehler = "Listen-Abgleich FEHLER" in bericht
    txt = "; ".join(t for t in ["Listen-Abgleich mit Fehler" if fehler else "", "" if bk_ok else str(BK), ("Offerte/Rechnung: Fehler (%s) – nächster Lauf versucht es nochmals" % rg_err) if rg_err else "", ("Offerte/Rechnung: OneDrive bei %d Auftrag/Aufträgen nicht lesbar – nächster Lauf" % len(RG_UNKLAR)) if RG_UNKLAR else "", ("Offerte/Rechnung: %d Rückmeldung(en) unlesbar oder nicht passend – im Hub als Fehler markiert" % (globals().get("RG_Z") or {}).get("unlesbar", 0)) if (globals().get("RG_Z") or {}).get("unlesbar") else "", ("Offerte/Rechnung: %d Auftrag/Aufträge konnten nicht zurückgezogen werden – bitte im Rechnungsordner prüfen" % (globals().get("RG_Z") or {}).get("storno_fehler", 0)) if (globals().get("RG_Z") or {}).get("storno_fehler") else ""] if t) or "ok"
    log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": not fehler and bk_ok and not rg_err and not RG_UNKLAR and not (globals().get("RG_Z") or {}).get("unlesbar") and not (globals().get("RG_Z") or {}).get("storno_fehler"), "hochgeladen": up, "konfliktkopien": len(extra), **({"rechnungsauftraege": rg_neu} if rg_neu else {}), **({"rechnungen_uebernommen": rg_ue} if rg_ue else {}), "text": txt, **({"backup": BK} if BK else {})})
    try: pm = push_step()
    except Exception: pm = "Mitteilungen: Fehler"
    if pm and (str(pm).startswith("Mitteilungen: Fehler") or str(pm).startswith("Mitteilungen: übersprungen")):  # Versand gescheitert oder unklar: eigener roter Eintrag, damit der Lauf nicht grün erscheint
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "nur_push": True, "text": str(pm)})
    print("OK – %d Datei(en) aktualisiert" % up + (" · Mitteilungen gesendet" if pm and "gesendet" in pm else ""))

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: die(type(e).__name__)

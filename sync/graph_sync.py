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
    # Tägliche Sicherung: Kopien nach 00_HUB/System/backup/<Datum>; fehlt eine Datei (z. B. Lesefehler), wird sie im nächsten Lauf am selben Tag nachgeholt.
    # Älter als 30 Tage -> _zu_loeschen/Backups_alt (nie löschen). Gibt Text zurück; beginnt er mit «FEHLER», ist die Sicherung unvollständig.
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Europe/Zurich")); day = now.strftime("%Y-%m-%d"); root = "00_HUB/System/backup"
    if not meta(root) and not mkdir("00_HUB/System", "backup"): return "FEHLER Sicherungsordner fehlt"
    d = meta(root + "/" + day); neu_tag = not d
    if not d: d = mkdir(root, day)
    if not d: return "FEHLER Sicherungsordner fehlt"
    da = set()
    if not neu_tag:
        rr = S.get(G + q(root + "/" + day) + ":/children?$top=200", timeout=30)
        if rr.status_code != 200: return "Sicherung %s: Prüfung übersprungen (Ordner gerade nicht lesbar)" % day
        da = {c.get("name") for c in rr.json().get("value", [])}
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
    if neu_tag:
        alt = [c for c in children(root) if "folder" in c and len(c.get("name", "")) == 10 and c["name"] < (now.date() - __import__("datetime").timedelta(days=30)).isoformat()]
        if alt:
            z = meta("_zu_loeschen/Backups_alt") or (meta("_zu_loeschen") and mkdir("_zu_loeschen", "Backups_alt"))
            if z:
                for c in alt:
                    S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + c["id"], json={"parentReference": {"id": z["id"]}}, timeout=30)
    if not neu_tag and not n and not fehlt: return None  # heute schon vollständig
    if "hub-daten.json" in fehlt: return "FEHLER Sicherung %s unvollständig: hub-daten.json fehlt (nächster Lauf versucht es nochmals)" % day
    if fehlt: return "Sicherung %s: %d Dateien, fehlt noch: %s (nächster Lauf versucht es nochmals)" % (day, n, ", ".join(fehlt))
    return "Sicherung %s: %d Dateien%s" % (day, n, "" if neu_tag else " nachgeholt")

def put_gesendet(f, gm):
    """Versandliste nur mit passender Version hochladen (keine Konfliktkopien). Wurde sie inzwischen geändert: zusammenführen und nochmals."""
    rel = "00_HUB/System/push/gesendet.json"
    for _ in range(3):
        try: put(rel, f, gm.get("eTag") if gm else None); return
        except RuntimeError as e:
            if str(e) != "geändert": raise
        cur = tempfile.mktemp(); gm = get(rel, cur)
        try: a = json.load(open(f, encoding="utf-8")); c = json.load(open(cur, encoding="utf-8")) if gm else {}
        except Exception: return
        ids = list(dict.fromkeys(list(c.get("ids") or []) + list(a.get("ids") or [])))
        zu = {**dict(c.get("zugestellt") or {}), **dict(a.get("zugestellt") or {})}
        teil = {k: sorted(set(c.get("teil", {}).get(k, [])) | set(a.get("teil", {}).get(k, []))) for k in set(c.get("teil") or {}) | set(a.get("teil") or {}) if k not in set(ids)}
        json.dump({**c, **a, "ids": ids[-1000:], "zugestellt": dict(sorted(zu.items(), key=lambda kv: kv[1])[-300:]), "teil": teil}, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    raise RuntimeError("Versandliste dreimal gleichzeitig geändert")

def push_step():
    # Mitteilungen aufs Handy/PC senden – nur wenn der Laptop aus ist (sonst sendet die Hauptapp selbst)
    b = tempfile.mkdtemp(); sysd = os.path.join(b, "00_HUB", "System")
    for d in ("cloud", "mitteilungen", "push"): os.makedirs(os.path.join(sysd, d), exist_ok=True)
    hb = os.path.join(b, "hb.json")
    if get("00_HUB/System/laptop_status.json", hb):
        try:
            if time.time() * 1000 - json.load(open(hb, encoding="utf-8-sig")).get("laptop", 0) < 20 * 60000: return
        except Exception: pass
    # Ein Absender: läuft die Windows-Automatik am Laptop (Lauf in den letzten 45 Min), sendet sie selbst – sonst entstehen zwei Versandlisten
    am = meta("00_HUB/System/automatik_log.txt")
    if am:
        try:
            if time.time() - datetime.fromisoformat(am["lastModifiedDateTime"].replace("Z", "+00:00")).timestamp() < 45 * 60: return "Laptop sendet selbst"
        except Exception: pass
    if not get("00_HUB/System/push/geraete.json", os.path.join(sysd, "push", "geraete.json")): return
    gm = None
    for rel in ("00_HUB/hub-daten.json", "00_HUB/System/automatik_log.txt", "00_HUB/System/github_abgleich_log.json", "00_HUB/System/cloud/cloud_log.json",
                "00_HUB/System/push/einstellungen.json", "00_HUB/System/push/gesendet.json"):
        m0 = get(rel, os.path.join(b, *rel.split("/")))
        if rel.endswith("gesendet.json"): gm = m0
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
    out = (r.stdout or "").strip().splitlines(); fehler_push = False
    for n in ("gesendet.json", "geraete.json"):
        f = os.path.join(sysd, "push", n)
        if os.path.exists(f) and open(f, "rb").read() != alt[n]:
            try:
                if n == "gesendet.json": put_gesendet(f, gm)
                else: put("00_HUB/System/push/" + n, f)
            except Exception: fehler_push = True
    if r.returncode: return "Mitteilungen: Fehler beim Senden"
    if fehler_push: return "Mitteilungen: Fehler – Versandliste nicht gespeichert"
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
def _kg(fil, mat, farbe):
    for f in fil:
        if f.get("preis") and _nm(f.get("material")) == _nm(mat) and (not farbe or str(f.get("farbe") or "").lower() == str(farbe).lower()):
            return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    m = str(mat or "").lower()
    return 35 if "tpu" in m else 30 if "asa" in m else 28 if ("silk" in m or "matt" in m) else 25 if ("petg" in m or "pla" in m) else 30
def _kgx(fil, x):
    if x.get("spule"):  # feste Spule: deren Preis zählt (wie die App)
        for f in fil:
            if f.get("id") == x["spule"] and f.get("preis"): return _n(f["preis"]) / ((_n(f.get("netto")) or 1000) / 1000)
    return _kg(fil, x.get("material"), x.get("farbe"))
def ptyp(p): return p.get("preistyp") or ("Nur Filament" if re.search("nur filament", str(p.get("abrechnung") or ""), re.I) else "Freunde")
def ceil05(v): return math.ceil(_jr(v * 1000) / 1000 / FS["rund"]) * FS["rund"]
def ready(p):
    pos = [x for x in (p.get("positionen") or []) if (_n(x.get("anzahl")) or 1) > 0]
    return 0 < len(pos) <= 12 and all(_n(x.get("gramm")) > 0 for x in pos)
def positionen(p, fil):
    pos = [x for x in (p.get("positionen") or []) if (_n(x.get("anzahl")) or 1) > 0]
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
        for r in rows: r["preis"] = _jr(r["u"] * fix / su * 20) / 20
        diff = _jr((fix - sum(r["preis"] * r["menge"] for r in rows)) * 100) / 100
        if diff:
            last = rows[-1]
            if last["menge"] == 1: last["preis"] = _jr((last["preis"] + diff) * 100) / 100
            elif len(rows) < 12: rows.append({"beschreibung": "Rundungsausgleich", "menge": 1, "preis": diff})
            else:  # nie mehr als 12 Zeilen (wie die App)
                c = next((r for r in rows if r["menge"] == 1), None) or next((r for r in rows if _jr(diff * 100) % r["menge"] == 0), None)
                if not c: raise ValueError("Fixpreis lässt sich mit 12 Positionen nicht auf den Rappen genau verteilen (Rest CHF %.2f) – Fixpreis leicht anpassen oder zwei Teile zusammenfassen" % diff)
                c["preis"] = _jr((c["preis"] + diff / c["menge"]) * 100) / 100
    else:
        for r in rows: r["preis"] = ceil05(r["u"])
    def num(v): return int(v) if float(v).is_integer() else v
    return [{"beschreibung": r["beschreibung"], "menge": num(r["menge"]), "preis": num(_jr(r["preis"] * 100) / 100)} for r in rows]
def sig(p, fil=None):
    def num(v): v = _n(v); return int(v) if v.is_integer() else v
    pos = p.get("positionen") or []
    a = [[[x.get("teil"), x.get("material"), x.get("farbe"), num(x.get("gramm")), num(_n(x.get("anzahl")) or 1), num(x.get("minuten"))] for x in pos], ptyp(p), (num(p.get("verkaufspreis")) if isinstance(p.get("verkaufspreis"), float) else p.get("verkaufspreis")),
         [num(_jr(_kgx(fil or [], x) * 100) / 100) for x in pos]]  # inkl. Kilopreis der Spule (wie die App)
    return json.dumps(a, ensure_ascii=False, separators=(",", ":"))
def rg_faehig(p):  # nur echte Kundenaufträge – eigene Projekte und Geschenke nie
    return p.get("typ") == "Kundenauftrag" or (bool(str(p.get("kunde") or "").strip()) and p.get("typ") not in ("Eigenes", "Geschenk"))
def _erst(p):
    m = re.match(r"^pr([0-9a-z]{6,})$", str(p.get("id") or ""))
    return int(m.group(1), 36) if m else 0
def rg_step(w, hubfile):
    """Liest hub-daten (Ergebnis von hub_sync), trägt fertige Offerten/Rechnungen ein und legt Aufträge fürs Rechnungstool ab.
    Die Windows-Automatik am Laptop erstellt daraus Offerte + Rechnung im Excel. Gibt (geändert, Anzahl neue Aufträge, Anzahl übernommen) zurück."""
    d = json.load(open(hubfile, encoding="utf-8")); now = int(time.time() * 1000); fil = d.get("filaments") or []
    neu = uebern = 0; changed = False
    for p in d.get("projects") or []:
        if p.get("geloescht") or not rg_faehig(p) or not str(p.get("kunde") or "").strip(): continue
        # 0. Veraltete Fehlermeldung entfernen: Rechnung existiert schon, kein Auftrag offen
        nrs = {i.get("nr") for i in (d.get("invoices") or []) if not i.get("geloescht")}
        if (p.get("rg_fehler") or p.get("rechnung") == "angefordert") and not p.get("rg_anfrage") and not p.get("rg_laeuft") and p.get("rechnung_nr") in nrs \
                and ("Offerte" not in str(p.get("rg_fehler") or "") or p.get("offerte_nr")) \
                and (not p.get("rg_fehler_t") or str(p.get("rechnung_datum") or "") > datetime.fromtimestamp(int(p["rg_fehler_t"]) / 1000, timezone.utc).strftime("%Y-%m-%d")):
            p["rg_fehler"] = None; p["rg_fehler_t"] = None; p["rechnung"] = "erstellt"; p["geaendert"] = now; changed = True
        # 1. Ergebnis eines Cloud-Auftrags übernehmen
        if p.get("rg_anfrage"):
            f = os.path.join(w, "rg_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
            if get("00_HUB/System/rechnungen/erledigt/%s.ergebnis.json" % p["id"], f):
                try: e = json.loads(open(f, encoding="utf-8-sig").read())
                except Exception: e = None
                if e and e.get("anfrage") is not None and int(e.get("anfrage") or 0) >= int(p["rg_anfrage"]):
                    sg = p.get("rg_anfrage_sig") or sig(p, fil)
                    if p.get("rg_sig") and "rg_sig_of" not in p: p["rg_sig_of"] = p["rg_sig"]
                    if p.get("rg_sig") and "rg_sig_rg" not in p: p["rg_sig_rg"] = p["rg_sig"]
                    if e.get("offerte"):
                        o = e["offerte"]; p.update(offerte_nr=o.get("nr"), offerte_betrag=o.get("total"), offerte_pdf=o.get("pdf"), offerte_datum=o.get("datum"), offerte_gueltig=o.get("gueltig"), rg_sig_of=sg)
                    if e.get("ok") and e.get("nr"):
                        p.update(rechnung="erstellt", rechnung_nr=e.get("nr"), rechnung_betrag=e.get("total"), rechnung_pdf=e.get("pdf"), rechnung_datum=e.get("datum"), rg_sig_rg=sg)
                    elif p.get("rechnung") == "angefordert": p["rechnung"] = "erstellt" if p.get("rechnung_nr") else None
                    fe = [x for x in (("Offerte: " + str(e["offerte_fehler"])) if e.get("offerte_fehler") else None, ("Rechnung: " + str(e["fehler"])) if (not e.get("ok") and e.get("fehler")) else None) if x]
                    p["rg_fehler"] = " · ".join(fe)[:250] if fe else None; p["rg_fehler_t"] = now if fe else None
                    p["rg_anfrage"] = None; p["rg_art"] = None; p["rg_anfrage_sig"] = None; p["geaendert"] = now; changed = True; uebern += 1
            continue
        # 2. Neuer Kundenauftrag, alle Teile geslict -> Auftrag Offerte + Rechnung
        if p.get("offerte_nr") or p.get("rechnung_nr") or p.get("rg_auto_aus") or _erst(p) < RG_AB or not ready(p): continue
        if now - int(p.get("geaendert") or 0) < 120000: continue
        if p.get("rg_laeuft") and now - int(p["rg_laeuft"]) < 20 * 60000: continue
        if p.get("rg_auto_versuch") and now - int(p["rg_auto_versuch"]) < 6 * 3600000: continue
        if meta("00_HUB/System/rechnungen/%s.json" % p["id"]): continue
        # Ergebnis eines früheren Auftrags liegt schon vor (Hub-Stand wurde damals nicht gespeichert): übernehmen statt neu bestellen
        fe0 = os.path.join(w, "rgalt_%s.json" % re.sub(r"[^\w\-]", "_", p["id"]))
        if get("00_HUB/System/rechnungen/erledigt/%s.ergebnis.json" % p["id"], fe0):
            try: e0 = json.loads(open(fe0, encoding="utf-8-sig").read())
            except Exception: e0 = None
            alte = {b.get("rechnung_nr") for b in (p.get("belege_alt") or [])} | {b.get("offerte_nr") for b in (p.get("belege_alt") or [])}
            if e0 and (e0.get("ok") or e0.get("offerte")) and e0.get("anfrage") is not None and str(e0.get("kunde") or "").strip() == str(p["kunde"]).strip() \
                    and e0.get("nr") not in alte and (e0.get("offerte") or {}).get("nr") not in alte:
                p["rg_anfrage"] = int(e0["anfrage"]); p["geaendert"] = now; changed = True; continue
        adr = p.get("kunde_adresse") or {}
        if adr.get("fuer") and adr.get("fuer") != str(p["kunde"]).strip(): adr = {}  # Adresse gehört zu einem anderen Kunden
        try: pos = positionen(p, fil)
        except ValueError as x:
            p["rg_fehler"] = str(x)[:250]; p["rg_fehler_t"] = now; p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; continue
        auftrag = {"job_id": p["id"], "art": "beide", "anfrage": now, "quelle": "cloud", "kunde": {"name": str(p["kunde"]).strip(), **({k: adr[k] for k in ("strasse", "plzort") if adr.get(k)})},
                   "betreff": p.get("name"), "positionen": pos, "rabatt": None, **({} if adr.get("strasse") else {"nur_bekannt": True})}
        f = os.path.join(w, "auftrag_%d.json" % neu)
        json.dump(auftrag, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        put("00_HUB/System/rechnungen/%s.json" % p["id"], f)
        p["rg_anfrage"] = now; p["rg_anfrage_sig"] = sig(p, fil); p["rg_auto_versuch"] = now; p["geaendert"] = now; changed = True; neu += 1
    if changed: json.dump(d, open(hubfile, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return changed, neu, uebern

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
    bericht = open(os.path.join(out, "bericht.txt"), encoding="utf-8").read() if os.path.exists(os.path.join(out, "bericht.txt")) else ""
    try: _, rg_neu, rg_ue = rg_step(w, os.path.join(out, "hub-daten.json"))
    except Exception as e: rg_neu = rg_ue = 0; print("Hinweis: Offerte/Rechnung übersprungen (%s)" % type(e).__name__)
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
    txt = "; ".join(t for t in ["Listen-Abgleich mit Fehler" if fehler else "", "" if bk_ok else str(BK)] if t) or "ok"
    log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": not fehler and bk_ok, "hochgeladen": up, "konfliktkopien": len(extra), **({"rechnungsauftraege": rg_neu} if rg_neu else {}), **({"rechnungen_uebernommen": rg_ue} if rg_ue else {}), "text": txt, **({"backup": BK} if BK else {})})
    try: pm = push_step()
    except Exception: pm = "Mitteilungen: Fehler"
    if pm and str(pm).startswith("Mitteilungen: Fehler"):  # Versand gescheitert: als eigener roter Eintrag, damit der Lauf nicht grün erscheint
        log({"zeit": datetime.now(timezone.utc).isoformat(), "ok": False, "nur_push": True, "text": str(pm)})
    print("OK – %d Datei(en) aktualisiert" % up + (" · Mitteilungen gesendet" if pm and "gesendet" in pm else ""))

if __name__ == "__main__":
    try: main()
    except SystemExit: raise
    except Exception as e: die(type(e).__name__)

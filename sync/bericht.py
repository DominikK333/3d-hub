# Konstruktions-Hub – eigener Bericht am Morgen und am Abend, dazu gebuchte Druckdateien wegräumen (läuft im GitHub-Abgleich, ohne KI und ohne Laptop)
# Liest nur. Geschrieben werden einzig eine Mitteilung (00_HUB/System/mitteilungen/github.json) und die Kennungen weggeräumter Dateien (gedruckt_weggeraeumt.json). Verschoben werden nur Dateien, die im Protokoll eingang_log.json als gebucht vermerkt sind (weg = true).
# Regeln: nie löschen, nie überschreiben, nie raten. Schreibt NIE Namen oder Beträge ins öffentliche Log von GitHub.
import json, os, re, tempfile, time
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

TZ = ZoneInfo("Europe/Zurich"); SYS = "00_HUB/System/"; MELD = SYS + "mitteilungen/github.json"
GEDRUCKT = "00_EINGANG/gedruckt/"; WEG = "_zu_loeschen/Eingang/gedruckt"; GEMERKT = SYS + "gedruckt_weggeraeumt.json"
KEIN = re.compile(r"uebersprungen|Laeuft bereits|Rechnungs-PC |Hauptlaptop |Excel fehlt |nichts gemacht|Rechnungstool bleibt zu|Protokoll eingerichtet|^Mitteilungen:")  # Zeilen ohne eigene Arbeit
UNTERWEGS = ("Geplant", "Im Warenkorb", "Bestellt", "Unterwegs")


def zahl(v):
    try: f = float(v)
    except (TypeError, ValueError): return None
    return f if f == f and abs(f) != float("inf") else None
def zeit(s):
    """Zeitangabe → Zeitpunkt; ohne Zeitzone gilt Schweizer Zeit. None = nicht lesbar."""
    try: d = datetime.fromisoformat(str(s).strip().replace("Z", "+00:00"))
    except Exception: return None
    return d if d.tzinfo else d.replace(tzinfo=TZ)
def tag(s):
    try: return datetime.strptime(str(s)[:10], "%Y-%m-%d").date()
    except Exception: return None
def lebt(L):
    if L is not None and not isinstance(L, list): raise TypeError("keine Liste")  # beschädigt: der Punkt gilt als nicht lesbar, nie als «nichts fällig»
    return [x for x in L or [] if isinstance(x, dict) and not x.get("geloescht")]
def kurz(t, n): t = " ".join(str(t or "").split()); return t if len(t) <= n else t[:n - 1].rstrip() + "…"
def liste(L, n=3): return ", ".join(L[:n]) + (" und %d weitere" % (len(L) - n) if len(L) > n else "")
def dm(d): return d.strftime("%d.%m.")


def lesen(g, rel):
    """Inhalt einer JSON-Datei; None = gibt es nicht. Nicht lesbar oder beschädigt: Ausnahme."""
    f = tempfile.mktemp()
    try: return json.load(open(f, encoding="utf-8-sig")) if g.get(rel, f) else None
    finally:
        if os.path.exists(f): os.remove(f)


def anhaengen(g, neu):
    """Mitteilungen anhängen, jede Kennung nur einmal. Eine beschädigte Datei wird nie überschrieben."""
    for _ in range(4):
        f = tempfile.mktemp(); m = g.get_v(MELD, f); L = []
        if m:
            L = json.load(open(f, encoding="utf-8-sig"))
            if not isinstance(L, list): return False
        ids = {e.get("id") for e in L if isinstance(e, dict)}; dazu = [e for e in neu if e["id"] not in ids]
        dazu = [e for e in dazu if e.get("quelle") != "bericht"][:5] + [e for e in dazu if e.get("quelle") == "bericht"]  # höchstens 5 neue Hinweise pro Lauf, der Rest folgt
        if not dazu: return False
        json.dump((L + dazu)[-200:], open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        try: g.put(MELD, f, m.get("eTag") if m else None, neu=not m); return True
        except RuntimeError as e:
            if str(e) != "geändert": raise
    return False


# ---------- Gebuchte Druckdateien wegräumen ----------
def ordner(g, rel):
    m = g.meta(rel)
    if m: return m if "folder" in m else None
    o, _, n = rel.rpartition("/")
    if not o: return None  # _zu_loeschen selbst wird nie angelegt
    return g.mkdir(o, n) if ordner(g, o) else None
def wegraeumen(g, hoechstens=20):
    """Dateien aus 00_EINGANG/gedruckt, die der Laptop-Check gebucht hat (weg = true), nach _zu_loeschen verschieben. Gibt (verschoben, Mitteilungen) zurück."""
    start = time.time(); da = {c["name"].lower(): c for c in g.children(GEDRUCKT.rstrip("/"), streng=True) if "file" in c and str(c.get("name") or "").lower().endswith(".3mf")}
    if not da: return 0, []
    log = lesen(g, SYS + "eingang_log.json"); B = log.get("verarbeitet") if isinstance(log, dict) else None
    if not isinstance(B, list): return 0, []
    schon = lesen(g, GEMERKT)  # schon einmal weggeräumt: liegt so eine Datei wieder da, hat sie jemand zurückgeholt
    if schon is None and not g.meta(GEMERKT): schon = {}  # gibt es noch nicht; eine leere oder beschädigte Merkliste zählt nicht als «fehlt»
    if not isinstance(schon, dict) or any(type(x) not in (int, float) or zahl(x) is None for x in schon.values()): return 0, []
    n = v = 0; meld = []; ziel = None; belegt = set(); neu_weg = {}
    for name, c in list(da.items()):
        passt = []
        for e in B:
            if not isinstance(e, dict) or e.get("weg") is not True: continue
            if str(e.get("pfad") or "").replace("\\", "/").lower() != (GEDRUCKT + name).lower(): continue
            mt = zahl(e.get("mtime")); am = zeit(e.get("am")); t = zeit((c.get("fileSystemInfo") or {}).get("lastModifiedDateTime")); an = zeit(c.get("createdDateTime"))
            if mt is None or not am or not t or not an or zahl(e.get("groesse")) != c.get("size") or abs(t.timestamp() - mt / 1000) >= 1: continue  # nicht genau diese Datei
            passt.append((am, an, "b|%s|%s|%s|%s" % (name, e.get("mtime"), e.get("groesse"), e.get("am"))))
        if not passt: continue
        am, an, buchung = max(passt)
        if an > am or c["id"] in schon or buchung in schon:  # nach der Buchung nochmals hineingelegt: vielleicht ein zweiter Druck, nie still wegräumen. Eine Buchung räumt höchstens eine Datei weg
            meld.append(dict(id="gd-" + str(c["id"]), t=int(time.time() * 1000), quelle="app", geraet="github", titel="🖨 Druckdatei liegt nochmals im Eingang", text="%s wurde am %s schon gebucht. War es ein zweiter Druck, beim Projekt «+1 gedruckt» wählen. Die Datei bleibt liegen." % (c["name"], am.strftime("%d.%m., %H:%M")), stufe="warn", link="#projekte"))
            continue
        if v >= hoechstens or time.time() - start > 60: break  # auch erfolglose Versuche zählen: der Abgleich darf nie aufgehalten werden
        if not c.get("eTag"): continue  # ohne Versionskennung wäre nicht sicher, dass es noch diese Fassung ist
        if not ziel:
            ziel = ordner(g, WEG)
            if not ziel: break
            belegt = {str(x.get("name") or "").lower() for x in g.children(WEG, streng=True)}
        s, x = os.path.splitext(c["name"]); neu = c["name"]; k = 2
        while neu.lower() in belegt: neu = "%s_%d%s" % (s, k, x); k += 1
        v += 1
        try: r = g.S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + c["id"], json={"parentReference": {"id": ziel["id"]}, "name": neu, "@microsoft.graph.conflictBehavior": "fail"}, headers={"If-Match": c["eTag"]}, timeout=10)
        except Exception: break  # keine Antwort: was schon verschoben ist, wird trotzdem gemerkt
        if r.status_code == 200: n += 1; belegt.add(neu.lower()); neu_weg[c["id"]] = neu_weg[buchung] = int(time.time() * 1000)
        elif r.status_code not in (404, 409, 412): break  # OneDrive hat einen Aussetzer: der nächste Lauf versucht es wieder
    if neu_weg: merken(g, neu_weg)
    return n, meld
def merken(g, neu):
    for _ in range(4):
        f = tempfile.mktemp(); m = g.get_v(GEMERKT, f); D = json.load(open(f, encoding="utf-8-sig")) if m else {}
        if not isinstance(D, dict): return
        D = dict(sorted({**D, **neu}.items(), key=lambda x: zahl(x[1]) or 0)[-2000:]); json.dump(D, open(f, "w", encoding="utf-8"), indent=1)
        try: g.put(GEMERKT, f, m.get("eTag") if m else None, neu=not m); return
        except RuntimeError as e:
            if str(e) != "geändert": raise


# ---------- Bericht ----------
def fenster(jetzt):
    """('Morgen'|'Abend', Kennung) oder None. Kurz nach dem Bericht von Claude (06:43 und 21:43), jeder nur einmal pro Tag."""
    hm = jetzt.hour * 60 + jetzt.minute
    art = "Morgen" if 6 * 60 + 45 <= hm < 12 * 60 else "Abend" if hm >= 21 * 60 + 45 else None
    return (art, "ghb-%s-%s" % (jetzt.strftime("%Y-%m-%d"), art.lower())) if art else None
def automatik(texte):
    """Letzter Lauf, der wirklich gearbeitet hat, über alle Laptops: (Zeitpunkt, Fehlerzeile, alle Zeilen mit Zeitpunkt)."""
    letzt = None; Z = []
    for t in texte:
        lauf = None
        for l in str(t).lstrip("\ufeff").splitlines():
            m = re.match(r"^(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d) (.*)$", l)
            if not m: continue
            d, x = zeit(m[1]), m[2]
            if not d: continue
            if x.startswith("--- Start"): lauf = [d, []]; continue
            if x.startswith("--- Ende"): lauf = None; continue
            Z.append((d, x))
            if lauf is None or KEIN.search(x): continue
            lauf[1].append(x)
            f = next((q for q in lauf[1] if "FEHLER" in q), "")
            if not letzt or lauf[0] >= letzt[0]: letzt = (lauf[0], f)
    return (letzt or (None, "")) + (Z,)
def farbe(f): return re.sub(r"#[0-9a-fA-F]{3,8}|\(.*?\)", "", str(f or "")).strip().lower()
def stoff(x): m = str(x.get("material") or "").upper(); p = "+" in m or "PLUS" in m or "+" in str(x.get("hersteller") or ""); return re.sub(r"[\s\-_+]|BASIC|PLUS", "", m) + ("+" if p else ""), farbe(x.get("farbe"))


def punkte(g, art, jetzt):
    """Alle Punkte des Berichts: [(Ampel, Text, Kurztext oder '')]. Ein Punkt, der nicht lesbar ist, wird genannt und stört die anderen nicht."""
    P = []; heute = jetzt.date(); ab = datetime(heute.year, heute.month, heute.day, tzinfo=TZ) if art == "Abend" else jetzt - timedelta(hours=10)
    def p(a, t, k=""): P.append((a, t, k))
    def versuch(name, f):
        try: f()
        except Exception: p("gelb", name + ": gerade nicht lesbar", name + " nicht lesbar")

    def abgleich():
        L = [e for e in lesen(g, SYS + "github_abgleich_log.json") or [] if isinstance(e, dict) and not e.get("nur_push") and zeit(e.get("zeit"))]
        R = [e for e in L if zeit(e["zeit"]) >= ab]; F = [e for e in R if e.get("ok") is False]
        if not L: return p("gelb", "GitHub-Abgleich: noch kein Eintrag im Protokoll", "Kein Abgleich im Protokoll")
        if L[-1].get("ok") is False: return p("rot", "GitHub-Abgleich: letzter Lauf mit Fehler – " + kurz(L[-1].get("text"), 160), "Abgleich mit Fehler")
        p("gruen", "GitHub-Abgleich: %d Läufe %s, letzter um %s in Ordnung" % (len(R), "heute" if art == "Abend" else "seit gestern Abend", zeit(L[-1]["zeit"]).astimezone(TZ).strftime("%H:%M")) + (", %d fehlgeschlagen und danach nachgeholt" % len(F) if F else ""))
    versuch("GitHub-Abgleich", abgleich)

    def sicherung():
        n = len([c for c in g.children(SYS + "backup/" + heute.isoformat(), streng=True) if "file" in c]) if g.meta(SYS + "backup/" + heute.isoformat()) else 0
        p("gruen", "Sicherung von heute: %d Dateien" % n) if n >= 8 else p("gelb", "Sicherung von heute %s" % ("unvollständig (%d von 8 Dateien)" % n if n else "fehlt noch"), "Sicherung unvollständig")
    versuch("Sicherung", sicherung)

    def windows():
        T = []
        for c in g.children(SYS.rstrip("/"), streng=True):
            if not re.fullmatch(r"automatik_log(_[A-Za-z0-9_]+)?\.txt", str(c.get("name") or "")): continue
            f = tempfile.mktemp()
            if g.get(SYS + c["name"], f): T.append(open(f, encoding="utf-8-sig", errors="replace").read()); os.remove(f)
        d, f, Z = automatik(T)
        if not d: return p("gelb", "Windows-Automatik: kein Lauf gefunden", "Windows-Automatik ohne Lauf")
        wann = d.astimezone(TZ).strftime("%d.%m., %H:%M")
        if f: p("rot", "Windows-Automatik: Fehler am %s – %s" % (wann, kurz(f, 160)), "Windows-Automatik mit Fehler")
        elif jetzt - d > timedelta(hours=26): p("gelb", "Windows-Automatik: letzter Lauf am %s. Offerten und Rechnungen warten, bis ein Laptop läuft" % wann, "Laptop länger aus")
        else: p("gruen", "Windows-Automatik: letzter Lauf am %s ohne Fehler" % wann)
        B = [kurz(x.split(" -> ")[0], 90) for t, x in Z if t >= ab and re.match(r"(Rechnung|Offerte) .+ -> ", x)]
        if B: p("gruen", "Erstellt: " + liste(B, 4), "%d Beleg%s erstellt" % (len(B), "" if len(B) == 1 else "e"))
    versuch("Windows-Automatik", windows)

    def cloud():
        L = [e for e in lesen(g, SYS + "cloud/cloud_log.json") or [] if isinstance(e, dict) and zeit(e.get("zeit")) and zeit(e["zeit"]) <= jetzt + timedelta(minutes=5)]
        e = max(L, key=lambda x: zeit(x["zeit"])) if L else None
        if not e or jetzt - zeit(e["zeit"]) > timedelta(hours=30): return p("gelb", "Cloud-Check von Claude: seit über 30 Stunden kein Eintrag", "Cloud-Check fehlt")
        fe = e.get("fehler") or []; w = zeit(e["zeit"]).astimezone(TZ).strftime("%d.%m., %H:%M")
        p("gelb", "Cloud-Check am %s mit Hinweis: %s" % (w, kurz(fe[0], 140)), "Hinweis vom Cloud-Check") if fe else p("gruen", "Cloud-Check am %s in Ordnung" % w)
    versuch("Cloud-Check", cloud)

    def kopien():
        n = len([c for c in g.children("00_HUB", streng=True) if re.fullmatch(r"hub-daten-.+\.json", str(c.get("name") or ""))])
        if n: p("gelb", "%d Konfliktkopie%s der Hub-Daten, der nächste Abgleich räumt auf" % (n, "" if n == 1 else "n"), "Konfliktkopien")
    versuch("Konfliktkopien", kopien)

    try: d = lesen(g, "00_HUB/hub-daten.json")
    except Exception: d = None
    if not isinstance(d, dict): p("gelb", "Hub-Daten: gerade nicht lesbar, darum fehlen Rechnungen, Lager und Projekte in diesem Bericht", "Hub-Daten nicht lesbar"); return P

    def rechnungen():
        O = [(tag(i.get("faellig")), i) for i in lebt(d.get("invoices")) if not i.get("bezahlt_am") and not i.get("ersetzt_durch") and tag(i.get("faellig"))]
        n = lambda t, i: "%s %s, CHF %.2f, fällig %s" % (i.get("nr") or "?", kurz(i.get("kunde"), 30), zahl(i.get("betrag")) or 0, dm(t))
        U = sorted([x for x in O if x[0] < heute], key=lambda x: x[0]); B = sorted([x for x in O if heute <= x[0] <= heute + timedelta(days=7)], key=lambda x: x[0])
        if U: p("rot" if (heute - U[0][0]).days > 30 else "gelb", "Überfällige Rechnungen: " + liste([n(*x) for x in U]), "%d Rechnung%s überfällig" % (len(U), "" if len(U) == 1 else "en"))
        if B: p("gruen", "Rechnungen fällig in 7 Tagen: " + liste([n(*x) for x in B]))
        if not U and not B: p("gruen", "Rechnungen: keine überfällig, keine in den nächsten 7 Tagen fällig")
    versuch("Rechnungen", rechnungen)

    def fristen():
        F = sorted([(tag(q.get("frist")), q) for q in lebt(d.get("projects")) if not q.get("archiviert") and not re.search("fertig", str(q.get("status") or ""), re.I) and tag(q.get("frist")) and tag(q.get("frist")) <= heute + timedelta(days=7)], key=lambda x: x[0])
        if F: v = F[0][0] < heute; p("rot" if v else "gelb", "Fristen: " + liste(["%s (%s%s)" % (kurz(q.get("name"), 40), dm(t), ", vorbei" if t < heute else "") for t, q in F]), "Frist vorbei" if v else "Frist in den nächsten Tagen")
    versuch("Fristen", fristen)

    def drucke():
        D = {}
        for q in lebt(d.get("projects")):
            E = [v.get("e") for k, v in q.items() if k.startswith("jd_") and isinstance(v, dict) and not v.get("weg")] + [e for x in q.get("positionen") or [] if isinstance(x, dict) for e in x.get("abbuchungen") or []]
            for e in E:
                if isinstance(e, dict) and e.get("id") and str(e.get("d") or "")[:10] == heute.isoformat(): D[e["id"]] = q.get("name")
        if D: N = {}; [N.__setitem__(v, N.get(v, 0) + 1) for v in D.values()]; p("gruen", "Heute gebucht: " + liste(["%d × %s" % (z, kurz(n, 40)) for n, z in sorted(N.items(), key=lambda x: -x[1])]), "%d Druck%s gebucht" % (len(D), "" if len(D) == 1 else "e"))
    if art == "Abend": versuch("Drucke", drucke)

    def wartung():
        W = []
        for m in lebt(d.get("maintenance")):
            t = tag(m.get("letzte")); iv = zahl(m.get("intervall")) or 30; bis = t + timedelta(days=int(iv)) if t else heute
            if bis <= heute + timedelta(days=1): W.append((bis, kurz(m.get("aufgabe"), 50)))
        F = [w for b, w in sorted(W) if b <= heute]; M = [w for b, w in sorted(W) if b > heute]
        if F: p("gelb", "Wartung fällig: " + liste(F), "%d Wartung%s fällig" % (len(F), "" if len(F) == 1 else "en"))
        if M: p("gruen", "Wartung morgen: " + liste(M))
        if not W: p("gruen", "Wartung: nichts fällig")
    versuch("Wartung", wartung)

    ek = lambda: lebt(d.get("purchases"))
    def filament():
        G = {}
        for f in lebt(d.get("filaments")):
            if f.get("status") != "Leer": G.setdefault(stoff(f), []).append(f)
        da = {stoff(x) for x in ek() if x.get("status") in UNTERWEGS and x.get("material")}; K = []
        for k, L in G.items():
            r = [zahl(f.get("rest")) if f.get("rest") is not None else (zahl(f.get("netto")) or 1000) if f.get("status") == "Neu / verschlossen" else None for f in L]
            if None in r or sum(r) >= 250 or k in da or all(f.get("nachbestellen") is False for f in L): continue
            K.append("%s %s (%d g)" % (L[0].get("material"), L[0].get("farbe"), sum(r)))
        if K: p("gelb", "Filament geht aus, nichts bestellt: " + liste(sorted(K)), "%d Filament%s geh%s aus" % (len(K), "" if len(K) == 1 else "e", "t" if len(K) == 1 else "en"))
    versuch("Filament", filament)

    def einkauf():
        EK = ek(); A = lambda s: [kurz(x.get("artikel"), 50) for x in EK if x.get("status") == s]; W = [x for x in EK if x.get("status") == "Im Warenkorb"]
        if W: p("gelb", "Im Warenkorb, nur noch bestellen (%s): " % liste(sorted({str(x.get("shop") or "Shop unbekannt") for x in W})) + liste([kurz(x.get("artikel"), 50) for x in W]), "Warenkorb wartet auf Bestellung")
        for s, t in (("Geplant", "Geplant, kommt in den Warenkorb"), ("Bestellt", "Bestellt"), ("Unterwegs", "Unterwegs")):
            if A(s): p("gruen", t + ": " + liste(A(s)))
    versuch("Einkäufe", einkauf)

    def eingaben():
        I = lebt(d.get("inputs")); n = lambda L: liste(["«%s»" % kurz(x.get("titel"), 40) for x in L])
        F = [x for x in I if x.get("stufe") == "freigabe"]; Q = [x for x in I if x.get("frage")]; V = [x for x in I if isinstance(x.get("verteilen"), dict) and x["verteilen"].get("offen")]
        if F: p("gelb", "Wartet auf deine Freigabe: " + n(F), "%d Modell%s zur Freigabe" % (len(F), "" if len(F) == 1 else "e"))
        if Q: p("gelb", "Offene Frage von Claude: " + n(Q), "%d offene Frage%s" % (len(Q), "" if len(Q) == 1 else "n"))
        if V: p("gelb", "Wohin gehört das? (Tab Eingabe): " + n(V), "%d Zuordnung%s offen" % (len(V), "" if len(V) == 1 else "en"))
    versuch("Eingaben", eingaben)
    return P


def bericht(g, jetzt=None):
    """Mitteilung mit dem Bericht oder None (nicht die Zeit dafür oder heute schon gemacht)."""
    jetzt = (jetzt or datetime.now(timezone.utc)).astimezone(TZ); w = fenster(jetzt)
    if not w: return None
    art, kid = w; alt = lesen(g, MELD)
    if alt is not None and not isinstance(alt, list): return None  # beschädigt: nie überschreiben
    if any(isinstance(e, dict) and e.get("id") == kid for e in alt or []): return None
    P = punkte(g, art, jetzt); stark = {"rot": 0, "gelb": 1, "gruen": 2}; P.sort(key=lambda x: stark[x[0]]); a = P[0][0]
    K = [k for q, _, k in P if k and q != "gruen"] or ["Alles läuft"] + [k for q, _, k in P if k]
    return dict(id=kid, t=int(jetzt.timestamp() * 1000), quelle="bericht", geraet="github", immer=True, titel="GitHub-%sbericht" % art, text=kurz(" · ".join(K), 140), stufe={"rot": "fehler", "gelb": "warn", "gruen": "ok"}[a], link="#mitteilungen", mehr=[{"rot": "🔴 ", "gelb": "🟡 ", "gruen": "🟢 "}[q] + t for q, t, _ in P])


def lauf(g, jetzt=None):
    """Beides, jedes für sich: ein Fehler stört weder das andere noch den Abgleich. Gibt einen Hinweis ohne Namen zurück."""
    M = []; H = []
    try: n, m = wegraeumen(g); M += m; H += ["%d gebuchte Druckdatei(en) weggeräumt" % n] if n else []
    except Exception as e: H.append("Druckdateien nicht weggeräumt (%s)" % type(e).__name__)
    try: b = bericht(g, jetzt); M += [b] if b else []
    except Exception as e: H.append("Bericht nicht erstellt (%s)" % type(e).__name__)
    try:
        if M and anhaengen(g, M) and any(x["quelle"] == "bericht" for x in M): H.append("Bericht geschrieben")
    except Exception as e: H.append("Mitteilung nicht gespeichert (%s)" % type(e).__name__)
    return "; ".join(H)

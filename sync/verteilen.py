# Konstruktions-Hub – Projektordner und Verteilen (läuft im GitHub-Abgleich, ohne Claude und ohne Laptop)
# Eingaben im Hub (00_HUB/Eingaben) und Dateien in 00_EINGANG kommen in den Projektordner:
#   11_Projekte/<Name>/ bzw. 02_Kundenauftraege/<Name>/ mit Eingaben/{01_Input,02_Konzept,03_Modell}, Bilder, Dokumente, Konstruktionen, Modelle, Slices
# In 04_Konstruktionen, 05_Modelle und 06_Slices steht nur eine Verknüpfung (.url) auf den Projektordner.
# Regeln: nie löschen, nie überschreiben, nie raten, Inventor-Ordner immer ganz, alles protokolliert und zurücknehmbar.
# Schreibt NIE Namen oder Daten ins öffentliche Log von GitHub.
import re, json, time, functools, hashlib, io, os, tempfile, unicodedata, urllib.parse, zipfile
from datetime import datetime, timezone

STAND = "00_HUB/System/verteilen.json"; PROTOKOLL = "00_HUB/System/verteil_log.json"; MELD = "00_HUB/System/mitteilungen/github.json"
INV = "00_HUB/System/dateien.json"; NEUES = "00_HUB/System/dateien_neu.json"; BELEGE = "00_HUB/System/belege.json"; AUSSEN = ("_zu_loeschen", "00_HUB"); BELEGORDNER = ("03_Rechnungen/Offerten_PDF/", "03_Rechnungen/Rechnungen_PDF/")
EIN = "00_EINGANG"; HUBEIN = "00_HUB/Eingaben"; WEG = "_zu_loeschen"
WURZEL = {"projekt": "11_Projekte", "kunde": "02_Kundenauftraege"}; ARCHIV = "99_Archiv"
UNTER = ("Eingaben", "Bilder", "Dokumente", "Konstruktionen", "Modelle", "Slices"); EUNTER = ("01_Input", "02_Konzept", "03_Modell")
FACHNAME = {"eingaben": "Eingaben", "konstruktionen": "Konstruktionen", "konstruktion": "Konstruktionen", "modelle": "Modelle", "modell": "Modelle", "slices": "Slices", "slice": "Slices", "bilder": "Bilder", "bild": "Bilder", "fotos": "Bilder", "foto": "Bilder", "dokumente": "Dokumente", "dokument": "Dokumente", "pdf": "Dokumente", "pdfs": "Dokumente"}
LINKZIEL = {"Konstruktionen": "04_Konstruktionen", "Modelle": "05_Modelle", "Slices": "06_Slices"}
INVENTOR = (".ipt", ".iam", ".idw", ".ipn", ".ipj", ".ide"); CAD = INVENTOR + (".step", ".stp", ".dwg", ".dxf", ".f3d", ".f3z", ".sldprt", ".sldasm", ".slddrw", ".sat", ".igs", ".iges", ".scad", ".fcstd", ".sc", ".scprt", ".scasm", ".scdwg", ".solidcraft")
NETZ = (".stl", ".obj", ".ply", ".amf", ".glb", ".gltf", ".off"); SLICE = (".gcode", ".bgcode"); LISTE = (".xlsx", ".xls", ".csv", ".pdf", ".docx", ".doc", ".txt", ".md", ".url")
BILD = (".png", ".jpg", ".jpeg", ".webp", ".heic", ".gif", ".bmp"); DOK = (".pdf", ".docx", ".doc", ".odt", ".rtf", ".xlsx", ".xls", ".ods", ".csv", ".pptx", ".ppt", ".odp"); TON = (".m4a", ".mp3", ".wav", ".ogg", ".webm", ".aac")
ZUSTAND = ("offen", "grund", "seit", "vorschlag", "namen", "ids", "ordner", "gruppe", "laeuft", "fertig", "ziel", "lauf", "anzahl", "zurueck"); VORSCHLAG = ("art", "name", "kunde", "projekt_id")
LISTEN = ("dateien", "modelle", "konzept", "slices")  # Dateilisten einer Eingabe, deren Pfade mitziehen
RUHE = 5 * 60; MAXDATEIEN = 400; UNBENANNT = re.compile(r"^(neuer ordner|new folder|unbenannt\w*|untitled\w*|ordner|temp|tmp|test|diverses|sonstiges|[\W\d_]*)(\s*[-(]?\s*(kopie|copy|\d+)\)?)*$", re.I)


class Warten(Exception):
    """Noch nicht sicher (z. B. Datei wird gerade hochgeladen oder OneDrive antwortet nicht): nächster Lauf."""


FREI = ("freigegeben", "gesliced", "material", "druck", "fertig", "rechnung")  # Stufen ab der Freigabe
NUR = ("modell", "step", "stl", "slice")  # «Was brauchst du?»: nur diese Datei, kein Druck
def von_bei(e, o):  # gleicher Ort auf beiden Seiten: die Vermerke früherer Orte bleiben von beiden
    v = dict(e.get("frueher") or {}); n = 0
    for p, z in (o.get("frueher") or {}).items():
        if not (p in v and float(v[p] or 0) >= float(z or 0)): v[p] = z; n += 1
    return {**e, "frueher": v} if n else e
def in_drei(base, mein, dort):  # wie inDrei im Hub: Ergänzungen beider Seiten bleiben, entfernt ist nur, was eine Seite wirklich entfernt hat, Umgezogenes kommt nicht doppelt
    k = lambda e: str(e.get("pfad") or e.get("asset") or e.get("name") or ""); L = lambda l: [e for e in l or [] if isinstance(e, dict)]; B, M, D = ({k(e): e for e in L(l)} for l in (base, mein, dort))
    da = set(); R = []; w = lambda x, y: float((x.get("frueher") or {}).get(y.get("pfad")) or 0) if isinstance(x.get("frueher"), dict) else 0; zur = lambda x, y: w(x, y) > w(y, x)  # x war schon am Ort von y und ist seither zurückgeholt
    for e in L(dort):
        q = k(e)
        if q in B and q not in M:  # hier entfernt; umgezogen: an derselben Stelle
            if any(zur(e, z) for z in L(mein)): R.append(e); continue
            n = next((z for z in L(mein) if z.get("name") == e.get("name") and k(z) not in B and k(z) not in D and k(z) not in da), None)
            if n: da.add(k(n)); R.append(n)
        else: R.append(e if q not in M else M[q] if B.get(q) == e else von_bei(e, M[q]))
    return R + [e for e in L(mein) if k(e) not in D and k(e) not in da and not (k(e) in B and any(z.get("name") == e.get("name") and k(z) not in B and not zur(e, z) for z in L(dort)))]
def mit_von(alt, neu, z):  # der frühere Ort reist mit der Datei: so erkennt jedes Gerät sie auch in einer älteren Liste
    v = {**(alt.get("frueher") if isinstance(alt.get("frueher"), dict) else {}), alt["pfad"]: z}; v.pop(neu["pfad"], None); return {**neu, "frueher": v}
def in_orte(x):  # wie inOrte im Hub: steht noch ein früherer Ort in einer Liste, bekommt der Eintrag den neuen und kommt nicht doppelt
    V = {}; q = {}; gut = lambda e: isinstance(e, dict) and isinstance(e.get("pfad"), str)
    for k in LISTEN:
        for e in x.get(k) if isinstance(x.get(k), list) else []:
            if gut(e) and isinstance(e.get("frueher"), dict):
                for p, z in e["frueher"].items():
                    if p != e["pfad"] and not (p in V and V[p][1] >= float(z or 0)): V[p] = (e["pfad"], float(z or 0), e)
    if not V: return q
    def neu(e):
        p = e["pfad"]; da = {p}; letzt = None
        while p in V and V[p][0] not in da and not float(e.get("t") or 0) > V[p][1] and not float((e.get("frueher") or {}).get(V[p][0]) or 0) > V[p][1]: letzt = V[p]; p = letzt[0]; da.add(p)
        return letzt
    for k in LISTEN:
        l = x.get(k)
        if not isinstance(l, list): continue
        Z = [neu(e) if gut(e) else None for e in l]
        if not any(Z): continue
        da = {e["pfad"] for e, n in zip(l, Z) if gut(e) and not n}; q[k] = []
        for e, n in zip(l, Z):
            if not n: q[k].append(e); continue
            if n[0] in da: continue
            da.add(n[0]); q[k].append({**{a: b for a, b in e.items() if a not in ("od_id", "od_rest")}, "pfad": n[0], **{a: n[2][a] for a in ("od_id", "od_rest") if n[2].get(a)}, "frueher": dict(n[2].get("frueher") or {})})
    return q
def in_verl(base, x, y):
    k = lambda e: (int(e.get("t") or 0), str(e.get("text") or "")); L = lambda l: [e for e in l or [] if isinstance(e, dict)]; B, A, N = ({k(e) for e in L(l)} for l in (base, x, y)); G = {k(e): e for e in L(x) + L(y) if k(e) not in B or k(e) in A and k(e) in N}
    return [G[q] for q in sorted(G)]
def jetzt(): return int(time.time() * 1000)
def endung(n):
    """Dateiendung. Was wie eine Zahl beginnt, gehört zum Namen («Clip v1.2», «Rad 2.5 mm»), ausser bei bekannten Endungen wie .3mf."""
    e = os.path.splitext(str(n).lower())[1]
    return "" if e[1:2].isdigit() and e not in (".3mf", ".3ds", ".3dm", ".3dxml", ".7z") else e
def norm(s): return re.sub(r"\s+", " ", re.sub(r"[_\-–—.,;:]+", " ", unicodedata.normalize("NFC", str(s or "")))).strip().lower().replace("ß", "ss")
def ordnername(s, n=60):
    s = str(s or "")
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("Ä", "Ae"), ("Ö", "Oe"), ("Ü", "Ue"), ("ß", "ss"), ("'", ""), ("’", "")): s = unicodedata.normalize("NFC", s).replace(a, b)
    s = unicodedata.normalize("NFD", s); s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")[:n].strip("_") or "Ohne_Name"
@functools.lru_cache(20000)
def stamm(n):
    """Grundname ohne Endung und Versionszusatz: «Halter_v2 (1).stl» und «Halter.step» gehören zusammen."""
    s = re.sub(r"\.gcode\.3mf$", "", str(n), flags=re.I); s = os.path.splitext(s)[0] if endung(s) else s
    for _ in range(3): s = re.sub(r"([\s_\-]*(v|ver|version|rev)\s*\d+(\.\d+)*|\s*\(\d+\)|[\s_\-]+kopie|[\s_\-]+copy)$", "", s, flags=re.I)
    return s.strip(" _-") or str(n)
def ueberfluessig(n): return n.startswith(("~$", ".")) or n.lower() in ("desktop.ini", "thumbs.db", "so_gehts.txt", "liesmich.txt") or endung(n) in (".tmp", ".partial", ".crdownload", ".lck", ".lock")
# ---- Gramm und Druckzeit aus gesliceten 3MF-Dateien ----
SL_MAX = 150_000_000; SL_TOL = {"g": 0.5, "m": 1}  # bis zu diesem Unterschied gilt ein Wert als gleich (von Hand gerundet)
SL_ANZ = re.compile(r"(?:^|[\s_\-(+])(\d{1,3})\s*(?:x|×|stk|stück|stueck|pcs)(?=$|[\s_\-)+.])|(?:^|[\s_\-(+])x(\d{1,3})(?=$|[\s_\-)+.])", re.I)
def sl_k(s): return re.sub(r"[\W_]+", " ", unicodedata.normalize("NFC", str(s or "")).lower().replace("ß", "ss")).strip()
def sl_zahl(v):
    try: v = float(str(v).replace(",", ".")) if v not in (None, "") and not isinstance(v, bool) else 0.0
    except ValueError: return 0.0
    return v if v == v and abs(v) != float("inf") else 0.0
def sl_farbe(h):
    m = re.match(r"^#?([0-9a-f]{6})", str(h or ""), re.I)
    if not m: return None
    if m.group(1).upper() == "00AE42": return None  # Vorgabe von Bambu Studio, wenn keine Farbe gewählt ist: sagt nichts aus
    r = [int(m.group(1)[i:i + 2], 16) for i in (0, 2, 4)]
    return min(SL_PAL, key=lambda q: sum((int(q[1][i:i + 2], 16) - r[i // 2]) ** 2 for i in (0, 2, 4)))[0]
SL_PAL = [("Schwarz", "151515"), ("Weiss", "f4f4f2"), ("Grau", "9aa0a6"), ("Anthrazit", "3a3d42"), ("Rot", "c12e1f"), ("Orange", "ff9016"), ("Gelb", "f4ee2a"), ("Grün", "2f9b4a"), ("Dunkelgrün", "2f6b2f"), ("Hellblau", "a8c6ee"), ("Cyan", "22a8dc"), ("Blau", "2850e0"), ("Navy", "1d2b5a"), ("Lila", "5b3a8c"), ("Pink", "e7a1c5"), ("Beige", "efe0c4"), ("Braun", "6f5034"), ("Silber", "c0c4c8"), ("Gold", "c9a63c")]
def sl_anteile(z, nr, ids, soll_mm):
    """Anteil jedes Objekts am Filament einer Platte, aus den Marken im Druckprogramm gezählt. None = nicht sicher feststellbar."""
    n = "metadata/plate_%s.gcode" % nr; i = next((i for i in z.infolist() if i.filename.lower() == n), None)
    if i is None or i.file_size > 400_000_000 or not soll_mm or len(set(ids)) != len(ids) or not all(ids): return None
    S = dict.fromkeys(ids, 0.0); ob = None; rel = None; e0 = 0.0; wisch = False  # gezählt werden nur Bewegungen mit Material: ohne Rückzug (nur E) und ohne Abwischen; rel: M83 = jede Zeile nennt die Länge, M82 = Zeilen nennen den Zählerstand
    with z.open(i) as f:
        for l in f:
            if l[:1] == b"G":
                k = l.find(b" E")
                if k < 0: continue
                a = l[1:3]
                if a not in (b"1 ", b"2 ", b"3 ", b"0 ", b"92"): continue
                try: e = float(l[k + 2:].split(None, 1)[0].split(b";", 1)[0])
                except (ValueError, IndexError): return None
                if a == b"92": e0 = e; continue
                if ob is not None:
                    if rel is None: return None
                    d = e if rel else e - e0
                    if d > 0 and not wisch and (b" X" in l or b" Y" in l or b" I" in l or b" J" in l): S[ob] += d
                if not rel: e0 = e
            elif l[:1] == b";":
                if l.startswith(b"; start printing object"):
                    ob = l.rsplit(b":", 1)[-1].strip().decode("ascii", "replace")
                    if ob not in S: return None
                elif l.startswith(b"; stop printing object"): ob = None
                elif l.startswith((b"; WIPE_START", b";WIPE_START")): wisch = True
                elif l.startswith((b"; WIPE_END", b";WIPE_END")): wisch = False
            elif l[:3] == b"M83": rel = True
            elif l[:3] == b"M82": rel = False
    s = sum(S.values())
    return [S[k] / s for k in ids] if min(S.values()) > 0 and 0.8 * soll_mm <= s <= 1.02 * soll_mm else None
def sl_lesen(b):
    """Platten einer 3MF: [{g, m, fil:[[Typ, Farbe]], obj:[Namen]}], bei verschiedenen Objekten auf einer Platte dazu an:[Anteil je Objekt]. None = nicht gesliced. ValueError = nicht verlässlich lesbar."""
    import xml.etree.ElementTree as ET
    try:
        z = zipfile.ZipFile(io.BytesIO(b)); i = next((i for i in z.infolist() if i.filename.lower() == "metadata/slice_info.config"), None)
        if i is None: return None
        if i.file_size > 5_000_000: raise ValueError("Slice-Angaben zu gross")
        x = z.read(i)
        if b"<!DOCTYPE" in x or b"<!ENTITY" in x: raise ValueError("Slice-Angaben unerwartet")
        w = ET.fromstring(x)
    except ValueError: raise
    except Exception: raise ValueError("Datei beschädigt")
    P = []
    for pl in w.findall("plate"):
        M = {m.get("key"): m.get("value") for m in pl.findall("metadata")}; g = sl_zahl(M.get("weight")); s = sl_zahl(M.get("prediction"))
        F = [(str(f.get("type") or "").strip(), f.get("color"), sl_zahl(f.get("used_g"))) for f in pl.findall("filament")]; OO = [o for o in pl.findall("object") if str(o.get("skipped")).lower() != "true"]; O = [str(o.get("name") or "").strip() for o in OO]
        if not O and g <= 0: continue  # leere Platte
        sf = sum(q[2] for q in F)
        if not (0 < g < 20000 and 0 < s < 60 * 86400) or not F or abs(sf - g) > max(0.5, g * 0.02): raise ValueError("Gewicht oder Druckzeit fehlt oder passt nicht zusammen")
        q = {"g": g, "m": s / 60, "fil": [[t, c] for t, c, q in F if q > 0], "obj": O}
        if len({sl_k(stamm(o)) for o in O}) > 1 and len(q["fil"]) == 1:
            try: an = sl_anteile(z, M.get("index"), [str(o.get("identify_id") or "") for o in OO], sum(sl_zahl(f.get("used_m")) for f in pl.findall("filament")) * 1000)
            except Exception: an = None
            if an: q["an"] = [round(a, 5) for a in an]
        P.append(q)
    return P or None
def sl_stk(namen, datei=None):
    """Stück auf den Platten: gleiche Objekte zählen; steht im Namen eines Objekts oder der Datei eine Anzahl, die nicht dazu passt -> None (nie raten)."""
    n = len(namen) if namen and len({sl_k(stamm(q)) for q in namen}) == 1 else 1
    for q in {str(q) for q in namen}:
        a = SL_ANZ.search(stamm(q) if endung(q) else q)
        if a and int(a.group(1) or a.group(2)) not in (1, n): return None
    a = SL_ANZ.search(datei) if datei else None
    return None if a and int(a.group(1) or a.group(2)) not in (1, n) else n
def sl_zuordnen(teile, D, hand=()):
    """Geslicete Dateien den Teilen zuordnen. teile: Namen der Teile; D: [{id, n, h, t, p: Platten oder None, f: Fehlertext}]; hand: [{id, teil, st}] von Dominik oder Claude. -> (Einträge, Unklare)"""
    T = {}
    for t in teile:
        if sl_k(t): T.setdefault(sl_k(t), str(t))
    H = {str(q.get("id")): q for q in hand or [] if isinstance(q, dict) and (q.get("kein") is True or sl_k(q.get("teil")) in T and sl_zahl(q.get("st")) >= 1)}; HH = {str(q["h"]): q for q in H.values() if q.get("h")}; E = []; U = []; rest = []
    def gewaehlt(f):  # Eine Wahl gilt nur für genau die Fassung, für die sie getroffen wurde. Neu gesliced: neu zuordnen. Liegt genau dieselbe Datei auch in einem anderen Ordner, gilt die Wahl für beide
        q = H.get(str(f["id"])); t = sl_zahl(q.get("t")) if q else 0
        return q if q and (str(q["h"]) == str(f["h"]) if q.get("h") else (t / 1000 if t > 1e11 else t) >= sl_zahl(f["t"])) else HH.get(str(f["h"])) if f.get("h") else None
    def name_ohne(n): return re.sub(r"\.gcode\.3mf$|\.3mf$", "", n, flags=re.I)
    def rein(f, teil, pl, n):
        fil = {(str(a).upper(), str(b).upper()) for q in pl for a, b in q["fil"]}; typ = {a for a, _ in fil}; g = sum(q["g"] for q in pl) / n; m = sum(q["m"] for q in pl) / n
        E.append({"id": f["id"], "n": f["n"], "h": f["h"], "t": f["t"], "teil": teil, "g": int(g * 100 + 0.5) / 100, "m": max(1, int(m + 0.5)), "st": int(n), "mat": next(iter(typ)) if len(typ) == 1 else None, "far": sl_farbe(next(iter(fil))[1]) if len(fil) == 1 else None})
    def unkl(f, grund): U.append({"id": f["id"], "n": f["n"], "h": f["h"], "grund": grund})
    for f in D:
        q = gewaehlt(f)
        if q and q.get("kein") is True: continue  # Dominik: gehört zu keinem Teil
        if f.get("f"): unkl(f, f["f"]); continue
        if not f.get("p"): continue
        if q: rein(f, T[sl_k(q["teil"])], f["p"], int(sl_zahl(q["st"]))); continue
        O = [o for q in f["p"] for o in q["obj"]]; K = [[next((x for x in (sl_k(os.path.splitext(o)[0] if endung(o) else o), sl_k(stamm(o))) if x in T), None) for o in q["obj"]] for q in f["p"]]
        da = {k for q in K for k in q if k}; alle = bool(O) and all(k for q in K for k in q); roh = name_ohne(f["n"]); kn = next((x for x in (sl_k(roh), sl_k(stamm(f["n"]))) if x in T), None)
        if da and not alle: unkl(f, "Auf der Platte liegt etwas, das zu keinem Teil passt"); continue  # der Inhalt zählt mehr als der Dateiname
        if alle:
            if not all(len(set(q)) == 1 or len(p.get("an") or []) == len(q) for q, p in zip(K, f["p"])): unkl(f, "Verschiedene Teile auf einer Platte"); continue
            for k in dict.fromkeys(k for q in K for k in q):  # liegen verschiedene Teile auf einer Platte, zählt der im Druckprogramm gemessene Anteil
                pl = []; ob = []
                for q, z in zip(f["p"], K):
                    if k not in z: continue
                    a = 1 if len(set(z)) == 1 else sum(w for w, y in zip(q["an"], z) if y == k); pl.append({"g": q["g"] * a, "m": q["m"] * a, "fil": q["fil"]}); ob += [o for o, y in zip(q["obj"], z) if y == k]
                n = sl_stk(ob, roh if len(da) == 1 else None); rein(f, T[k], pl, n) if n else unkl(f, "Wie viele Stück «%s» sind auf der Platte?" % T[k][:40] if len(da) > 1 else "Wie viele Stück sind auf der Platte?")
        elif kn: n = sl_stk(O, roh); rein(f, T[kn], f["p"], n) if n else unkl(f, "Wie viele Stück sind auf der Platte?")
        else: rest.append(f)
    allein = len(T) == 1 and not E and len({sl_k(stamm(q["n"])) for q in rest}) == 1
    for f in rest:
        O = [o for q in f["p"] for o in q["obj"]]
        fremd = any(sl_k(stamm(q)) == sl_k(stamm(t)) for q in [f["n"]] + O for t in T.values())  # gleicher Grundname, aber eine andere Fassung als das Teil: nicht raten
        if allein and not fremd and len({sl_k(stamm(o)) for o in O}) == 1: n = sl_stk(O, name_ohne(f["n"])); rein(f, next(iter(T.values())), f["p"], n) if n else unkl(f, "Wie viele Stück sind auf der Platte?")
        else: unkl(f, "Zu welchem Teil gehört die Datei?")
    neu = {}
    for e in sorted(E, key=lambda e: (e["t"], e["id"])): neu[sl_k(e["teil"])] = e  # pro Teil gilt die neueste Datei
    U.sort(key=lambda u: (u["n"], u["id"])); da = set()
    return [neu[k] for k in sorted(neu)], [u for u in U if not (u["h"] and ((u["n"], u["h"], u["grund"]) in da or da.add((u["n"], u["h"], u["grund"]))))]  # genau dieselbe Datei in zwei Ordnern: nur einmal fragen
def sl_namen(namen):
    """Namen von Teilen oder Projekten für sl_passt: {Schlüssel: {Schlüssel ohne Fassung}}. Der Zusatz («v1.2», «(2)», «Kopie») muss am ungekürzten Namen erkannt werden, im Schlüssel fehlen Punkt und Klammer."""
    T = {}
    for n in namen:
        if sl_k(n): T.setdefault(sl_k(n), set()).update({sl_k(n), sl_k(stamm(str(n)))})
    return T
def sl_passt(name, teile):
    """Zu welchen Teilen gehört eine Modelldatei? teile: aus sl_namen. Heisst sie genau wie ein Teil, gehört sie nur dazu. Sonst zählt der Name ohne Fassung auf beiden Seiten: «Clip_v3.stl» gehört zum Teil «Clip v2». Passen mehrere, zählen alle: lieber einmal zu viel «bitte neu slicen» als ein falscher Preis."""
    n = re.sub(r"\.gcode\.3mf$", "", str(name), flags=re.I); a = sl_k(os.path.splitext(n)[0] if endung(n) else n); b = sl_k(stamm(name))
    return {a} if a in teile else {t for t, s in teile.items() if b in s}
def sl_offen(p, d):
    """Darf an diesem Auftrag etwas aus einer Datei übernommen werden? Nicht, wenn er fertig, archiviert oder seine Rechnung bezahlt ist."""
    if p.get("geloescht") or p.get("archiviert") or re.search("fertig", str(p.get("status") or ""), re.I) or not isinstance(p.get("positionen"), list) or not p["positionen"]: return False
    nr = sl_k(p.get("rechnung_nr")); k = sl_k(p.get("kunde"))
    return not (nr and any(isinstance(i, dict) and not i.get("geloescht") and i.get("bezahlt_am") and sl_k(i.get("nr")) == nr and (not sl_k(i.get("kunde")) or sl_k(i.get("kunde")) == k) for i in d.get("invoices") or []))
def sl_anwenden(p):
    """Gelesene Werte in die Teile übernehmen – genau gleich wie slAnw in index.html. -> None oder {pos, stand, aend, frage}
    Ohne Frage geändert wird nur, was leer ist oder was dieser Dienst selbst eingetragen hat (stand.v) und seither niemand geändert hat. Ist schon etwas gedruckt, wird immer gefragt. Ist das Modell neuer als die Druckdatei, gilt ihr Inhalt nicht."""
    S = {sl_k(e.get("teil")): e for e in p.get("slices") or [] if isinstance(e, dict) and sl_k(e.get("teil"))}; stand = {sl_k(e.get("teil")): e for e in p.get("sl_stand") or [] if isinstance(e, dict) and sl_k(e.get("teil"))}
    pos = json.loads(json.dumps(p.get("positionen") or [])); aend = []; fragen = []; los = False
    for k in sorted(stand):  # Frage zu einer Druckdatei, die es so nicht mehr gibt: nichts Altes mehr anbieten
        s = stand[k]; e = S.get(k)
        if s.get("frage") and (not e or e.get("id") != s.get("id") or e.get("h") != s.get("h")): stand[k] = {**{a: b for a, b in s.items() if a != "frage"}, "h": ""}; los = True
    for k in sorted(S):
        e = S[k]; s = stand.get(k); X = [x for x in pos if isinstance(x, dict) and sl_k(x.get("teil")) == k]
        if not X or e.get("neuer") or s and (s.get("h") == e.get("h") and s.get("id") == e.get("id") and sl_zahl(s.get("g")) == sl_zahl(e.get("g")) and sl_zahl(s.get("m")) == sl_zahl(e.get("m")) or sl_zahl(s.get("t")) > sl_zahl(e.get("t"))): continue
        los = True; fr = {}; v = (s or {}).get("v") if isinstance((s or {}).get("v"), dict) else {}; w = {}; gedr = any(sl_zahl(x.get("gedruckt")) > 0 or bool(x.get("fehldrucke")) for x in X)
        mat = str(e.get("mat") or "").upper()
        if mat and any(not sl_k(a).startswith(sl_k(mat)) and not sl_k(mat).startswith(sl_k(a)) for a in (str(x.get("material") or "").strip() for x in X) if sl_k(a)): fr["mat"] = e["mat"]
        fest = gedr or "mat" in fr
        for x in X:
            if mat and not sl_k(x.get("material")):
                if gedr: fr["mat"] = e["mat"]
                elif "mat" not in fr: x["material"] = e["mat"]
        far = str(e.get("far") or "")
        if far:
            C = [str(x.get("farbe") or "").strip() for x in X]; eigen = [not c or bool(v.get("far")) and c == v["far"] for c in C]  # leer oder von hier eingetragen
            if any(a and c != far for a, c in zip(eigen, C)):
                if fest: fr["far"] = far
                else:
                    for x, a, c in zip(X, eigen, C):
                        if a and c != far: x["farbe"] = far; aend.append([str(x.get("teil")), "farbe", c, far]) if c else None
            if all(eigen) and "far" not in fr: w["far"] = far
            elif "far" in fr and v.get("far"): w["far"] = v["far"]
        elif v.get("far"): w["far"] = v["far"]
        for f, z in (("gramm", "g"), ("minuten", "m")):
            A = [sl_zahl(x.get(f)) for x in X]; n = e[z]; eigen = [a <= 0 or v.get(z) is not None and abs(a - sl_zahl(v[z])) < 0.005 for a in A]
            nah = [a > 0 and abs(a - n) <= SL_TOL[z] for a in A]
            if all(nah):
                if all(eigen) and v.get(z) is not None: w[z] = v[z]
                continue
            for x, a, ei, na in zip(X, A, eigen, nah):
                if na: continue
                if ei and not fest: x[f] = n; aend.append([str(x.get("teil")), f, a, n])
                else: fr[z] = n
            if all(eigen) and not fest and not any(nah): w[z] = n
        stand[k] = {"teil": e["teil"], "id": e["id"], "h": e["h"], "t": e["t"], "n": e["n"], "g": e["g"], "m": e["m"], **({"v": w} if w else {}), **({"frage": fr} if fr else {})}
        if fr: fragen.append([str(X[0].get("teil")), fr, e["n"]])
    return {"pos": pos, "stand": [stand[k] for k in sorted(stand)], "aend": aend, "frage": fragen} if los else None


def ms(z):
    try: return datetime.fromisoformat(str(z).replace("Z", "+00:00")).timestamp()
    except Exception: return None


class Verteiler:
    def __init__(self, g, aktiv):
        self.g = g; self.aktiv = aktiv; self.S = g.S; self.t0 = jetzt(); self.lauf = "vt" + str(self.t0)
        self.meld = []; self.prot = []; self.warn = []; self.kinder = {}; self.zahl = dict(verteilt=0, offen=0, dateien=0)

    # ---- OneDrive ----
    def liste(self, rel, frisch=False):
        if frisch or rel not in self.kinder: self.kinder[rel] = self.g.children(rel, streng=True)
        return self.kinder[rel]
    def da(self, rel): return self.g.meta(rel)
    def ordner(self, rel):
        """Ordner samt übergeordneten anlegen, falls er fehlt."""
        m = self.g.meta(rel)
        if m:
            if "folder" not in m: raise Warten("Ziel ist kein Ordner")
            return m
        o, _, n = rel.rpartition("/"); self.ordner(o) if o else None
        if o: r = self.g.mkdir(o, n)
        else:
            r = self.S.post(self.g.G + urllib.parse.quote(self.g.BASE.rstrip("/")) + ":/children", json={"name": n, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"}, timeout=30)
            r = r.json() if r.status_code in (200, 201) else self.g.meta(rel)
        if not r or "id" not in r: raise Warten("Ordner nicht angelegt")
        self.kinder.pop(o, None); return r
    def eintrag(self, iid):
        r = self.S.get("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, timeout=30)
        if r.status_code == 404: return None
        if r.status_code != 200: raise Warten("Eintrag nicht lesbar")
        return r.json()
    def pfad(self, m):
        """Pfad eines Eintrags ab dem Hub-Ordner (None = ausserhalb)."""
        p = urllib.parse.unquote(str((m.get("parentReference") or {}).get("path") or "")).split("root:", 1)[-1].strip("/")
        p = (p + "/" + m["name"]).strip("/"); b = self.g.BASE
        return p[len(b):] if p.startswith(b) else None
    def schieben(self, iid, ziel_id, name, etag=None):
        """'ok', 'besetzt' (Name am Ziel vorhanden), 'geändert' (nicht mehr die Fassung etag) oder 'fehlt'. Überschreibt nie."""
        r = self.S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, json={"parentReference": {"id": ziel_id}, "name": name, "@microsoft.graph.conflictBehavior": "fail"}, timeout=60, **({"headers": {"If-Match": etag}} if etag else {}))
        if r.status_code == 200: return "ok"
        if r.status_code == 409: return "besetzt"
        if r.status_code == 412: return "geändert"
        if r.status_code == 404: return "fehlt"
        raise Warten("Verschieben %d" % r.status_code)
    def lesen(self, rel):
        """(Inhalt oder None, Metadaten oder None); beschädigt oder ohne Versionskennung -> Warten."""
        f = tempfile.mktemp(); m = self.g.get_v(rel, f)
        if not m: return None, None
        if not m.get("eTag"): raise Warten("ohne Versionskennung")
        try: d = json.load(open(f, encoding="utf-8-sig"))
        except Exception: raise Warten("Datei beschädigt")
        return d, m
    def schreiben(self, rel, d, m):
        f = tempfile.mktemp(); json.dump(d, open(f, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        for i in range(2):  # kurzer Aussetzer von OneDrive: gleich nochmals. Kam der erste Versuch doch an, meldet OneDrive «geändert» und der Aufrufer liest neu
            try: return self.g.put(rel, f, m.get("eTag") if m else None, neu=not m)
            except RuntimeError as e:
                if i or not re.search(r"^Upload (429|5\d\d)$", str(e)): raise
                time.sleep(2)
    def anhaengen(self, rel, neu, maxn):
        for _ in range(4):
            d, m = self.lesen(rel); d = d if isinstance(d, list) else []; ids = {e.get("id") for e in d if isinstance(e, dict)}
            dazu = [e for e in neu if e.get("id") not in ids]
            if not dazu: return
            try: self.schreiben(rel, (d + dazu)[-maxn:], m); return
            except RuntimeError as e:
                if str(e) != "geändert": raise
        raise Warten("Protokoll dreimal gleichzeitig geändert")

    # ---- Änderungen am Hub: zuerst im Stand gemerkt, dann feldweise übernommen (eine neuere Eingabe gewinnt immer) ----
    @staticmethod
    def anwenden(d, u):
        l = d.setdefault(u["c"], []); r = next((x for x in l if isinstance(x, dict) and str(x.get("id")) == u["id"]), None)
        if r is None:
            if not u.get("neu"): return False
            l.append({"id": u["id"], **json.loads(json.dumps(u["f"])), "_neu": "v" + u["id"], "_ft": {k: u["t"] for k in u["f"]}, "geaendert": u["t"]}); return True
        if r.get("geloescht"): return False
        z = False; ft = r.get("_ft") if isinstance(r.get("_ft"), dict) else {}
        if u.get("pf"):  # Datei umgezogen: in der neuesten Liste nur diesen Pfad ändern. Die Feldzeit rückt nur um eins vor, damit eine gleichzeitige Eingabe auf einem Gerät (neuer Anhang) immer gewinnt; ihr alter Pfad wird beim nächsten Lauf nachgeführt (pf_alt)
            for k in LISTEN:
                l = r.get(k)
                if not isinstance(l, list) or int(ft.get(k) or 0) > u["t"] or not any(isinstance(e, dict) and e.get("pfad") in u["pf"] for e in l): continue  # später gespeicherte Listen prüft erst pf_alt: der alte Pfad kann inzwischen neu belegt sein
                um = lambda e: isinstance(e, dict) and e.get("pfad") in u["pf"]; da = {e.get("pfad") for e in l if isinstance(e, dict) and not um(e)}  # steht der neue Ort schon in der Liste, kommt die Datei nicht doppelt
                r[k] = [mit_von(e, {**e, "pfad": u["pf"][e["pfad"]]}, u["t"]) if um(e) else e for e in l if not (um(e) and u["pf"][e["pfad"]] in da)]; ft[k] = int(ft.get(k) or r.get("geaendert") or 0) + 1; z = True
            if z: r["_ft"] = ft; r["geaendert"] = max(int(r.get("geaendert") or 0) + 1, *[ft[k] for k in LISTEN if k in ft])
            return z
        for k, v in u["f"].items():
            alt = ft.get(k) or (0 if k not in r else 0)
            if (alt or 0) >= u["t"] or r.get(k) == v: continue
            b = (u.get("b") or {}).get(k)  # Listen: nur die eigene Änderung auf die neueste Fassung anwenden, inzwischen Angehängtes bleibt
            r[k] = json.loads(json.dumps(v if b is None or not isinstance(r.get(k), list) else in_verl(b, v, r[k]) if k == "verlauf" else in_drei(b, v, r[k]))); ft[k] = u["t"]; z = True
        if u["c"] == "inputs" and any(k in u["f"] for k in LISTEN):
            for k, l in in_orte(r).items():
                if l != r[k]: r[k] = json.loads(json.dumps(l)); ft[k] = max(u["t"], int(ft.get(k) or 0) + 1); z = True
        if z: r["_ft"] = ft; r["geaendert"] = max(int(r.get("geaendert") or 0), u["t"])
        return z
    def setze(self, c, r, felder, neu=False):
        if isinstance(felder.get("verteilen"), dict):  # die Datenbank des Hubs führt Unterfelder zusammen: was nicht mehr gilt, muss ausdrücklich leer sein
            v = felder["verteilen"]; v = {**{k: None for k in ZUSTAND}, **v}; vs = v.get("vorschlag")
            felder = {**felder, "verteilen": {**v, "vorschlag": {**{k: None for k in VORSCHLAG}, **(vs if isinstance(vs, dict) else {})}}}
        t = max(jetzt(), self.t0, max([int(v) for v in (r.get("_ft") or {}).values() if isinstance(v, (int, float))] + [0]) + 1); 
        for k in LISTEN if c == "inputs" else ():  # Einträge stehen hier immer in der gleichen Reihenfolge wie vorher
            if isinstance(felder.get(k), list) and isinstance(r.get(k), list): felder = {**felder, k: [mit_von(r[k][i], e, t) if i < len(r[k]) and isinstance(e, dict) and isinstance(r[k][i], dict) and e.get("pfad") and r[k][i].get("pfad") and e["pfad"] != r[k][i]["pfad"] else e for i, e in enumerate(felder[k])]}
        bas = {k: r[k] for k in (*LISTEN, "verlauf") if c == "inputs" and isinstance(felder.get(k), list) and isinstance(r.get(k), list)}
        u = {"c": c, "id": str(r["id"]), "t": t, "f": felder, **({"b": bas} if bas else {}), **({"neu": True} if neu else {})}
        self.st["offen"].append(json.loads(json.dumps(u))); self.anwenden(self.d, u)
    def umgezogen(self, x, neu):
        """Pfade einzelner Dateien in einer Eingabe nachführen, ohne ihre Listen zu ersetzen."""
        pf = {e["pfad"]: neu[e["pfad"]] for k in LISTEN for e in x.get(k) or [] if isinstance(e, dict) and e.get("pfad") in neu}
        if not pf: return
        u = {"c": "inputs", "id": str(x["id"]), "t": max(jetzt(), self.t0), "f": {}, "pf": pf}; self.st["offen"].append(json.loads(json.dumps(u))); self.anwenden(self.d, u)
    def hub_speichern(self):
        """Gemerkte Änderungen in hub-daten.json übernehmen. Läuft die Windows-App, holt sie sich die Änderungen selbst (sonst entstehen Konfliktkopien)."""
        if self.aktiv or not self.st["offen"] and not any(sl_offen(p, self.d) and sl_anwenden(p) for p in self.projekte()): return
        for _ in range(4):
            d, m = self.lesen("00_HUB/hub-daten.json")
            if not isinstance(d, dict) or not isinstance(d.get("projects"), list): raise Warten("Hub-Daten unvollständig")
            n = len([1 for u in self.st["offen"] if self.anwenden(d, u)])
            for p in d["projects"]:  # gelesene Gramm und Zeiten gleich mit einrechnen; läuft die Windows-App, macht sie das
                r = sl_anwenden(p) if isinstance(p, dict) and sl_offen(p, d) else None
                if not r: continue
                ft = p["_ft"] if isinstance(p.get("_ft"), dict) else {}; t = max([jetzt()] + [int(v) + 1 for k, v in ft.items() if k in ("positionen", "sl_stand") and isinstance(v, (int, float))]); n += 1
                p.update(positionen=r["pos"], sl_stand=r["stand"], geaendert=max(int(p.get("geaendert") or 0), t)); p["_ft"] = {**ft, "positionen": t, "sl_stand": t}
            if not n: return
            d["gespeichert"] = datetime.now(timezone.utc).isoformat()
            try: self.schreiben("00_HUB/hub-daten.json", d, m); return
            except RuntimeError as e:
                if str(e) != "geändert": raise
        self.warn.append("Hub-Daten viermal gleichzeitig geändert")

    # ---- Einordnen ----
    def kunden(self):
        n = {}
        c = next((x for x in self.d.get("einstellungen") or [] if isinstance(x, dict) and x.get("id") == "kunden"), {})
        for k in list(c.get("alle") or []) + [x.get("kunde") for b in ("projects", "invoices", "jobs") for x in self.d.get(b) or [] if isinstance(x, dict) and not x.get("geloescht")]:
            if isinstance(k, str) and k.strip(): n.setdefault(norm(k), k.strip())
        return n
    def projekte(self): return [p for p in self.d.get("projects") or [] if isinstance(p, dict) and not p.get("geloescht")]
    @staticmethod
    def fertig(p): return bool(p.get("archiviert")) and not p.get("ordner_id") or bool(re.search("fertig", str(p.get("status") or ""), re.I))  # mit eigenem Projektordner zählt der Status: wieder auf «aktiv» gesetzt = zurück aus dem Archiv
    def einordnen(self, name, benannt):
        """{'klar':…} nur, wenn es sicher ist; sonst {'grund':…, 'vorschlag':…}. Nie raten."""
        K = self.kunden(); n = norm(name); auf = re.match(r"^auftrag\b\s*(.*)$", n); rest = auf.group(1) if auf else n
        gleich = [p for p in self.projekte() if norm(p.get("name")) == n or (p.get("ordner") and norm(str(p["ordner"]).split("/")[-1]) == n)]
        offen = [p for p in gleich if not self.fertig(p)]
        if len(offen) == 1: return {"klar": {"projekt_id": str(offen[0]["id"])}}
        if len(gleich): return {"grund": "Ein Projekt mit diesem Namen gibt es schon (%s)" % ("mehrfach" if len(offen) > 1 else "fertig"), "vorschlag": {"art": "projekt", "name": name}}
        treff = [k for k in K if re.search(r"(^|\W)%s($|\W)" % re.escape(k), rest)]
        treff = [k for k in treff if not any(k != o and k in o for o in treff)]
        if len(treff) == 1 and (auf or rest == treff[0]):
            i = norm(name).find(treff[0]); titel = re.sub(r"\s+", " ", (rest.replace(treff[0], " "))).strip(" -"); roh = re.sub(r"(?i)^auftrag\s*", "", re.sub(r"[_\s]+", " ", str(name))).strip()
            t2 = re.sub(re.escape(K[treff[0]]), " ", roh, flags=re.I).strip(" -–_") if titel else ""
            offene = [p for p in self.projekte() if not self.fertig(p) and str(p.get("typ")) == "Kundenauftrag" and norm(p.get("kunde")) == treff[0]]
            if not t2 and offene: return {"grund": "Für %s gibt es schon einen offenen Auftrag («%s») – dazu ablegen oder neuer Auftrag?" % (K[treff[0]], str(offene[0].get("name"))[:50]), "vorschlag": {"art": "kunde", "kunde": K[treff[0]], "name": "Auftrag " + K[treff[0]], **({"projekt_id": str(offene[0]["id"])} if len(offene) == 1 else {})}}
            return {"klar": {"art": "kunde", "kunde": K[treff[0]], "name": re.sub(r"\s+", " ", t2) or "Auftrag " + K[treff[0]]}}
        if auf: return {"grund": "Kunde nicht bekannt" if not treff else "Mehrere Kunden passen", "vorschlag": {"art": "kunde", "name": re.sub(r"[_]+", " ", name)}}
        if treff: return {"grund": "Könnte ein Auftrag für %s sein" % K[treff[0]], "vorschlag": {"art": "kunde", "kunde": K[treff[0]], "name": re.sub(r"[_]+", " ", name)}}
        aehnl = [p for p in self.projekte() if not self.fertig(p) and len(n) >= 4 and len(norm(p.get("name"))) >= 4 and (n in norm(p["name"]) or norm(p["name"]) in n)]
        if len(aehnl) == 1: return {"grund": "Gehört vielleicht zu «%s»" % str(aehnl[0]["name"])[:60], "vorschlag": {"art": "projekt", "name": re.sub(r"[_]+", " ", name), "projekt_id": str(aehnl[0]["id"])}}
        schoen = re.sub(r"\s+", " ", re.sub(r"[_]+", " ", str(name))).strip()
        if benannt and UNBENANNT.match(str(name)): return {"grund": "Ordner ohne Namen", "vorschlag": {"art": "projekt", "name": ""}}
        return {"grund": "Neuer Name – Projekt oder Kundenauftrag?", "vorschlag": {"art": "projekt", "name": schoen}}

    def dateien(self, rel, vor="", tiefe=0):
        """Alle Dateien eines Ordners mit Pfad ab diesem Ordner. Wird gerade noch etwas abgelegt: Warten."""
        if tiefe > 7: raise Warten("Ordner zu tief verschachtelt")
        out = []; self.leer = getattr(self, "leer", 0)
        for c in self.liste(rel):
            if "folder" in c: out += self.dateien(rel + "/" + c["name"], vor + c["name"] + "/", tiefe + 1)
            else: out.append(dict(id=c["id"], name=c["name"], rel=vor + c["name"], von=rel + "/" + c["name"], size=c.get("size") or 0, hash=((c.get("file") or {}).get("hashes") or {}).get("quickXorHash"), t=max([x for x in (ms(c.get("createdDateTime")), ms(c.get("lastModifiedDateTime"))) if x] or [0]), te=ms((c.get("fileSystemInfo") or {}).get("lastModifiedDateTime")) or ms(c.get("lastModifiedDateTime")) or 0))
            if len(out) > MAXDATEIEN: raise Warten("mehr als %d Dateien" % MAXDATEIEN)
        return out
    def ruhig(self, F):
        if any(-600 < time.time() - f["t"] < RUHE for f in F if f["t"]): raise Warten("wird gerade abgelegt")
    def art_3mf(self, f):
        """Druckdatei aus dem Slicer (Platten/Profil enthalten) oder reines Modell?"""
        if f["size"] > 60_000_000: return "Slices"
        r = self.S.get("https://graph.microsoft.com/v1.0/me/drive/items/%s/content" % f["id"], timeout=120)
        if r.status_code != 200: raise Warten("3MF nicht lesbar")
        try: N = zipfile.ZipFile(io.BytesIO(r.content)).namelist()
        except Exception: return "Modelle"
        return "Slices" if any(n.lower().endswith(".gcode") or n.lower().startswith("metadata/") and re.search(r"project_settings|slice_info|slic3r|model_settings", n, re.I) for n in N) else "Modelle"
    def fach(self, f):
        e = endung(f["name"])
        if f["name"].lower().endswith(".gcode.3mf") or e in SLICE: return "Slices"
        if e == ".3mf": return self.art_3mf(f)
        return "Konstruktionen" if e in CAD else "Modelle" if e in NETZ else "Bilder" if e in BILD else "Dokumente" if e in DOK else "Eingaben/01_Input"
    def plan(self, wurzel, F, ist_ordner, hub):
        """Was kommt wohin? Ordner mit Inventor-Dateien werden als Ganzes verschoben, sonst jede Datei nach Art."""
        ops = []; inv = [f for f in F if endung(f["name"]) in INVENTOR]; ganz = None
        if ist_ordner and inv:
            T = [f["rel"].split("/")[:-1] for f in inv]; g = T[0]
            for t in T[1:]:
                k = 0
                while k < min(len(g), len(t)) and g[k] == t[k]: k += 1
                g = g[:k]
            ganz = "/".join(g)
            if hub and not ganz: ganz = None  # Eingabe-Ordner des Hubs selbst nie als Ganzes
            if hub and ganz in EUNTER: ganz = None
        if ganz is not None:
            rel = wurzel + ("/" + ganz if ganz else ""); m = self.da(rel)
            if not m: raise Warten("Ordner verschwunden")
            ops.append(dict(id=m["id"], art="ordner", von=rel, fach="Konstruktionen", unter="", name=wurzel.split("/")[-1] if ganz and norm(m["name"]) in FACHNAME else m["name"], innen=[f["von"] for f in F if f["von"].startswith(rel + "/")]))
            if not ganz: return ops
        for f in F:
            if ganz and f["rel"].startswith(ganz + "/"): continue
            teile = f["rel"].split("/")[:-1] if ist_ordner else []
            if hub and teile and teile[0] in EUNTER:
                if teile[0] != "01_Input": fa = "Eingaben/" + teile[0]
                else: fa = self.fach(f)
                teile = teile[1:]
            elif hub and teile and teile[0] == "04_Slicer": fa = "Slices" if endung(f["name"]) in SLICE + (".3mf",) else self.fach(f); teile = teile[1:]
            elif not hub and teile and norm(teile[0]) in FACHNAME:  # schon sortiert abgelegt («Modelle», «Slices» …): genau dort lassen
                fa = FACHNAME[norm(teile[0])]; teile = teile[1:]
                if fa == "Eingaben": fa = "Eingaben/" + (teile.pop(0) if teile and teile[0] in EUNTER else "01_Input")
            else: fa = self.fach(f)
            if teile and FACHNAME.get(norm(teile[0])) == fa: teile = teile[1:]  # «Bilder/Bilder» vermeiden
            ops.append(dict(id=f["id"], art="datei", von=f["von"], fach=fa, unter="/".join(teile), name=f["name"], size=f["size"], hash=f["hash"]))
        return ops

    # ---- Projektordner ----
    def anlegen(self, p):
        """Projektordner sicherstellen; gibt den Pfad zurück."""
        kunde = str(p.get("typ") or "") == "Kundenauftrag"; w = WURZEL["kunde" if kunde else "projekt"]
        if p.get("ordner_id"):
            m = self.eintrag(p["ordner_id"]); rel = self.pfad(m) if m else None
            if rel and not rel.startswith(WEG):
                oben = rel.split("/")[0]
                if oben in (*WURZEL.values(), ARCHIV) and oben != w and not self.fertig(p):  # Art geändert (Projekt <-> Kundenauftrag) oder wieder aus dem Archiv geholt: Ordner zieht als Ganzes um
                    self.ordner(w); neu = w + "/" + self.frei(w, self.wunschname(p, kunde), p); self.umziehen(p, m["id"], rel, neu, "umzug"); rel = neu
                if rel != p.get("ordner"):
                    if p.get("ordner") and rel.split("/")[0] in WURZEL.values(): self.pfade_neu(p["ordner"], rel)
                    self.setze("projects", p, {"ordner": rel})
                ist = {c["name"].lower() for c in self.liste(rel)}
                for u in UNTER:
                    if u.lower() not in ist: self.ordner(rel + "/" + u)
                return rel
        self.ordner(w); name = self.frei(w, self.wunschname(p, kunde), p); rel = w + "/" + name; m = self.ordner(rel)
        for u in UNTER: self.ordner(rel + "/" + u)
        for u in EUNTER: self.ordner(rel + "/Eingaben/" + u)
        self.setze("projects", p, {"ordner": rel, "ordner_id": m["id"]}); return rel
    def wunschname(self, p, kunde):
        n = ordnername(p.get("name"))
        if not kunde: return n
        k = ordnername(p.get("kunde"), 30); return "%s_%s" % (str(p.get("erstellt") or datetime.now().strftime("%Y-%m"))[:7], n if k.lower() in n.lower() else k + "_" + n)
    def frei(self, w, name, p):
        """Name, der keinem anderen Projekt gehört. Ein gleichnamiger Ordner ohne Projekt wird übernommen (von Hand angelegt)."""
        fremd = {str(q.get("ordner")).lower() for q in self.d.get("projects") or [] if isinstance(q, dict) and q.get("ordner") and q.get("id") != p.get("id")}; n = name; i = 2
        while (w + "/" + n).lower() in fremd: n = "%s_%d" % (name, i); i += 1
        return n
    def pfade_neu(self, alt, neu):
        """Umgezogener Ordner: Pfade in allen Eingaben nachführen."""
        for x in self.d.get("inputs") or []:
            if not isinstance(x, dict) or x.get("geloescht"): continue
            f = {}
            for k in LISTEN:
                l = x.get(k)
                if isinstance(l, list) and any(isinstance(e, dict) and str(e.get("pfad") or "").startswith(alt + "/") for e in l): f[k] = [{**e, "pfad": neu + e["pfad"][len(alt):]} if isinstance(e, dict) and str(e.get("pfad") or "").startswith(alt + "/") else e for e in l]
            v = x.get("verteilen")
            if isinstance(v, dict) and v.get("ziel") == alt: f["verteilen"] = {**v, "ziel": neu}
            if f: self.setze("inputs", x, f)
    def verknuepfen(self, p, rel):
        """Verknüpfungen in 04/05/06 – eine pro Projekt und Fach, sobald dort etwas liegt."""
        if not self.lokal: return
        self.st.setdefault("links_offen", {}).pop(str(p["id"]), None)
        voll = {c["name"].lower() for c in self.liste(rel, True) if (c.get("folder") or {}).get("childCount")}
        for fach, oben in LINKZIEL.items():
            if fach.lower() not in voll: continue
            ziel = oben + "/" + rel.split("/")[-1] + ".url"; url = "file:///" + urllib.parse.quote((self.lokal + "/" + rel + "/" + fach).replace("\\", "/"), safe="/:")
            if self.st["links"].get(ziel) == url: continue
            m = self.da(ziel); f = tempfile.mktemp(); open(f, "w", encoding="ascii", newline="").write("[InternetShortcut]\r\nURL=%s\r\n" % url)
            try:
                if m and (ziel not in self.st["links"] or not self.link_eigen(m, self.st["links"][ziel])): self.st["links"].pop(ziel, None); continue
            except Warten: self.st["links_offen"][str(p["id"])] = 1; continue  # gerade nicht lesbar: der nächste Lauf versucht es nochmals, auch bei archivierten Projekten. Stammt sie nicht von hier oder wurde sie von Hand geändert, wird sie nie überschrieben
            if not self.da(oben): continue
            try: self.g.put(ziel, f, m.get("eTag") if m else None, neu=not m); self.st["links"][ziel] = url
            except RuntimeError: self.st["links_offen"][str(p["id"])] = 1

    def link_eigen(self, m, url):
        """Steht in der Verknüpfung noch genau, was von hier geschrieben wurde?"""
        r = self.S.get("https://graph.microsoft.com/v1.0/me/drive/items/%s/content" % m["id"], timeout=30)
        if r.status_code != 200: raise Warten("Verknüpfung nicht lesbar")
        return r.content.decode("ascii", "replace").replace("\r", "") == "[InternetShortcut]\nURL=%s\n" % url
    def links_weg(self, von, nach):
        """Umgezogener Ordner mit neuem Namen: die eigenen, jetzt ungültigen Verknüpfungen nach _zu_loeschen legen. Nur, wenn die Datei noch genau die von hier ist."""
        if von.split("/")[-1].lower() == nach.split("/")[-1].lower(): return  # gleicher Name: verknuepfen schreibt sie neu
        for oben in LINKZIEL.values():
            k = oben + "/" + von.split("/")[-1] + ".url"; url = self.st["links"].get(k)
            if not url or not urllib.parse.unquote(url).rpartition("/")[0].endswith("/" + von): continue
            try:
                m = self.da(k)
                if m and not self.link_eigen(m, url): continue
                if m:
                    o = "%s/Verknuepfungen/%s" % (WEG, self.heute); zd = self.ordner(o); da = {c["name"].lower() for c in self.liste(o, True)}; s, e = os.path.splitext(m["name"]); n = m["name"]; i = 2
                    while n.lower() in da: n = "%s_%d%s" % (s, i, e); i += 1
                    if self.schieben(m["id"], zd["id"], n) != "ok": continue
                    self.prot.append(dict(id="%s-l%s" % (self.lauf, m["id"][-10:]), t=jetzt(), lauf=self.lauf, item=m["id"], art="link", von=k, nach=o + "/" + n, ok=True)); self.kinder.clear()
                self.st["links"].pop(k, None)
            except Warten: continue  # nur eine Verknüpfung: stört den Umzug nie
    def umziehen(self, p, item, von, nach, art):
        """Ganzen Projektordner verschieben. Zuerst gemerkt, dann verschoben, dann Pfade nachgeführt: nach einem Abbruch macht der nächste Lauf (umzuege) dort weiter."""
        self.st.setdefault("umzug", {})[str(p["id"])] = dict(item=item, von=von, nach=nach, art=art); self.stand_speichern(); return self.umzuege(str(p["id"]))
    def umzuege(self, nur=None):
        for pid, u in list((self.st.get("umzug") or {}).items()):
            if nur and pid != nur: continue
            m = self.eintrag(u["item"]); rel = self.pfad(m) if m else None; p = next((q for q in self.projekte() if str(q["id"]) == pid), None); o, _, n = u["nach"].rpartition("/")
            if rel == u["von"]:
                r = self.schieben(u["item"], self.ordner(o)["id"], n)
                if r != "ok": self.st["umzug"].pop(pid); raise Warten("Zielordner gerade belegt")
                rel = u["nach"]
            if rel == u["nach"]:
                self.kinder.clear(); self.prot.append(dict(id="%s-%s" % (self.lauf, u["item"][-10:]), t=jetzt(), lauf=self.lauf, projekt=pid, item=u["item"], art=u["art"], von=u["von"], nach=u["nach"], ok=True)); self.pfade_neu(u["von"], u["nach"])
                if p: self.setze("projects", p, {"ordner": u["nach"], **({"archiviert": True, "archiviert_am": self.heute, "archivpfad": u["nach"]} if u["art"] == "archiv" else {})}); self.verknuepfen(p, u["nach"]); self.links_weg(u["von"], u["nach"])
                if p and u["art"] == "archiv": self.meld.append(dict(id="va-%s-%s" % (pid, self.lauf), t=jetzt(), quelle="app", geraet="github", titel="🗄 Archiviert: " + str(p.get("name"))[:60], text="Ordner → " + u["nach"].replace("/", "\\"), stufe="ok", link="#projekte"))
            self.st["umzug"].pop(pid)
    def archivieren(self, p):
        """Fertig (Kundenaufträge erst mit Rechnung): ganzer Ordner nach 99_Archiv/<Jahr>/… Gilt nur für Projekte mit eigenem Projektordner."""
        if p.get("archiviert") or not p.get("ordner_id") or not re.search("fertig", str(p.get("status") or ""), re.I) or str(p.get("kunde") or "").strip() and not p.get("rechnung_nr"): return
        m = self.eintrag(p["ordner_id"]); rel = self.pfad(m) if m else None
        if not rel or rel.split("/")[0] not in WURZEL.values(): return
        z = "%s/%s%s" % (ARCHIV, self.heute[:4], "/Kundenauftraege" if rel.startswith(WURZEL["kunde"]) else ""); self.ordner(z); da = {c["name"].lower() for c in self.liste(z, True)}; name = m["name"]; i = 2
        while name.lower() in da: name = "%s_%d" % (m["name"], i); i += 1
        self.umziehen(p, m["id"], rel, z + "/" + name, "archiv")

    # ---- Eine Eingabe verteilen ----
    def gleichnamig(self, x, kunde):
        """Laufende Projekte bzw. Aufträge mit gleichem Namen und Kunden."""
        return [q for q in self.projekte() if norm(q.get("name")) == norm(x.get("titel")) and not self.fertig(q) and norm(q.get("kunde")) == norm(kunde) and (str(q.get("typ")) == "Kundenauftrag") == bool(kunde)]
    def idee(self, x, w):
        """Eigene Eingabe, die noch nicht freigegeben ist (Dominik, 25.12.2026): kein Projekt, die Dateien bleiben bei der Eingabe. Kundenaufträge, bestehende Projekte und eine Wahl von Hand gelten wie immer."""
        if x.get("ziel") == "kunde" or (w or {}).get("art") or str(x.get("stufe") or "") in FREI: return False
        return not any(x.get("projekt_id") and str(q["id"]) == str(x["projekt_id"]) for q in self.projekte()) and len(self.gleichnamig(x, "")) != 1
    def projekt_fuer(self, x, w):
        P = self.projekte(); w = w or {}
        for pid in (w.get("projekt_id"), x.get("projekt_id")):
            p = next((q for q in P if pid and str(q["id"]) == str(pid)), None)
            if p and pid != w.get("projekt_id") and w.get("art") in ("projekt", "kunde") and not w.get("beide") and ((str(p.get("typ")) == "Kundenauftrag") != (x.get("ziel") == "kunde") or x.get("ziel") == "kunde" and norm(p.get("kunde")) != norm(x.get("kunde"))): continue  # neu gewählt: die frühere Zuordnung passt nicht mehr dazu
            if p: return p
        kunde = str(x.get("kunde") or "").strip() if x.get("ziel") == "kunde" else ""
        gl = self.gleichnamig(x, kunde)
        if len(gl) == 1: return gl[0]
        pid = "pr-" + str(x["id"])
        if any(isinstance(q, dict) and str(q.get("id")) == pid for q in self.d.get("projects") or []): pid += "-" + str(self.t0)[-6:]  # früher gelöscht: neue Nummer
        try: anz = max(1, int(round(float(x.get("anzahl") or 1))))
        except Exception: anz = 1
        f = {"name": x.get("titel"), "typ": "Kundenauftrag" if kunde else "Eigenes", **({"kunde": kunde} if kunde else {}), **({"frist": x["frist"]} if x.get("frist") else {}), "status": "geplant", "erstellt": self.heute, "eingabe_id": x["id"],
             **({"nur": x["nur"]} if x.get("nur") in NUR else {}), "positionen": [] if x.get("nur") in NUR else self.vorgemerkt(x) or self.teile(x.get("titel"), [q.get("name") for q in x.get("modelle") or [] if isinstance(q, dict)], x.get("material"), x.get("farbe"), anz)}
        p = {"id": pid}; self.setze("projects", p, f, neu=True); return next(q for q in self.projekte() if str(q["id"]) == pid)
    @staticmethod
    def vorgemerkt(x):
        """Teile, die Claude bei einer Idee schon notiert hat (Feld teile der Eingabe). Gleich in der App: inTeile."""
        z = lambda v: max(0, int(sl_zahl(v) * 100 + 0.5) / 100); g = lambda v: int(v) if v == int(v) else v
        return [{"teil": str(t["teil"]).strip()[:120], "material": str(t.get("material") or x.get("material") or "PLA"), "farbe": str(t.get("farbe") or x.get("farbe") or ""), **({"hersteller": str(t["hersteller"])} if t.get("hersteller") else {}), "gramm": g(z(t.get("gramm"))), **({"minuten": g(z(t.get("minuten")))} if z(t.get("minuten")) else {}),
                 "anzahl": max(1, int(z(t.get("anzahl")) or 1)), "gedruckt": 0, "filament": t["filament"] if t.get("filament") in ("auto", "lager", "neu") else "auto"} for t in (x.get("teile") if isinstance(x.get("teile"), list) else []) if isinstance(t, dict) and str(t.get("teil") or "").strip()][:60]
    @staticmethod
    def teile(titel, namen, material=None, farbe=None, anz=1):
        """Teile eines neuen Projekts: zwei oder mehr Netzmodelle (STL …) = je ein Teil, sonst ein Teil mit dem Namen des Projekts."""
        T = {}
        for n in namen:
            if endung(n) in NETZ and sl_k(stamm(n)): T.setdefault(sl_k(stamm(n)), stamm(n).replace("_", " ").strip())
        return [{"teil": t, "material": material or "PLA", "farbe": farbe or "", "gramm": 0, "anzahl": anz, "gedruckt": 0, "filament": "auto"} for t in (sorted(T.values(), key=str.lower) if 2 <= len(T) <= 60 else [titel])]
    def fragen(self, x, grund, alt=None, **mehr):
        v = {**{k: z for k, z in (alt or {}).items() if k in ("ids", "ordner", "gruppe", "vorschlag")}, "offen": True, "grund": grund, "seit": jetzt(), **mehr}
        self.setze("inputs", x, {"verteilen": v}); self.zahl["offen"] += 1
        self.meld.append(dict(id="vt-%s-%d" % (x["id"], v["seit"]), t=jetzt(), quelle="app", geraet="github", titel="Wohin gehört «%s»?" % str(x.get("titel") or "Neue Dateien")[:50], text=grund + " – im Tab Eingabe Projekt oder Kundenauftrag wählen", stufe="warn", link="#eingabe/" + str(x["id"]), gruppe="vt-" + str(x["id"])))
    def verteilen(self, x, w, F, wurzel, ist_ordner, hub, huelle=None):
        alt = x.get("verteilen") if isinstance(x.get("verteilen"), dict) else {}
        if x.get("ziel") == "kunde" and not str(x.get("kunde") or "").strip() and not x.get("projekt_id") and not (w or {}).get("projekt_id"): return self.fragen(x, "Kunde fehlt", alt) if alt.get("grund") != "Kunde fehlt" or not alt.get("offen") else None
        ops = self.plan(wurzel, F, ist_ordner, hub); p = self.projekt_fuer(x, w); basis = self.anlegen(p); doppelt = []; streit = []
        for o in ops:
            ziel = basis + "/" + o["fach"] + ("/" + o["unter"] if o["unter"] else ""); o["ziel"] = ziel; m = self.da(ziel); da = {c["name"].lower(): c for c in (self.liste(ziel, True) if m else [])}
            for q in ops:
                if q is o: break
                if q.get("ziel") == ziel and q["nach"].lower() == o["name"].lower(): da.setdefault(o["name"].lower(), {"name": o["name"], "size": -1})
            c = da.get(o["name"].lower()); o["nach"] = o["name"]
            if not c: continue
            if c.get("id") == o["id"]: o["schon"] = True; continue
            if o["art"] == "datei" and "folder" not in c and c.get("size") == o["size"] and o["hash"] and ((c.get("file") or {}).get("hashes") or {}).get("quickXorHash") == o["hash"]: o["doppelt"] = c["id"]; doppelt.append(o); continue
            if (w or {}).get("beide"):
                s, e = (os.path.splitext(o["name"]) if o["art"] == "datei" else (o["name"], "")); i = 2
                while ("%s_%d%s" % (s, i, e)).lower() in da: i += 1
                o["nach"] = "%s_%d%s" % (s, i, e)
            else: streit.append(o["name"])
        neu_p = {"projekt_id": str(p["id"])} if str(x.get("projekt_id") or "") != str(p["id"]) else {}
        if streit:
            if neu_p: self.setze("inputs", x, neu_p)
            return self.fragen(x, "Im Projekt gibt es schon: " + ", ".join(streit)[:160], alt, namen=streit[:20])
        # zuerst merken und protokollieren, dann verschieben: ein Abbruch dazwischen wird beim nächsten Lauf fortgesetzt (fortsetzen)
        alt = {k: alt[k] for k in ("ids", "ordner", "gruppe") if alt.get(k)}; self.setze("inputs", x, {**neu_p, "verteilen": {**alt, "laeuft": self.lauf}}); self.stand_speichern()
        tag = datetime.now().strftime("%Y-%m-%d"); L = []
        for o in ops:
            if o.get("schon"): continue
            z = "%s/Eingang/%s" % (WEG, tag) if o.get("doppelt") else o["ziel"]
            L.append(dict(id="%s-%s" % (self.lauf, hashlib.sha1(o["id"].encode()).hexdigest()[:10]), t=jetzt(), lauf=self.lauf, eingabe=str(x["id"]), projekt=str(p["id"]), item=o["id"], art="doppelt" if o.get("doppelt") else o["art"], **({"gleich": o["doppelt"]} if o.get("doppelt") else {}), von=o["von"], nach=z + "/" + o["nach"], o=o))
        self.anhaengen(PROTOKOLL, [{k: v for k, v in l.items() if k != "o"} | {"geplant": True} for l in L], 5000)
        neu_pfad = {}; kenn = {}; n = 0
        for l in L:
            o = l.pop("o"); zd = self.ordner(l["nach"].rpartition("/")[0]); name = l["nach"].rpartition("/")[2]
            if l["art"] == "doppelt":
                da = {c["name"].lower() for c in self.liste(l["nach"].rpartition("/")[0], True)}; s, e = os.path.splitext(name); i = 2
                while name.lower() in da: name = "%s_%d%s" % (s, i, e); i += 1
                l["nach"] = l["nach"].rpartition("/")[0] + "/" + name
            r = self.schieben(o["id"], zd["id"], name); l["ok"] = r == "ok"; l["id"] += "-ok"
            if r == "besetzt": raise Warten("Name am Ziel gerade belegt")
            if r != "ok": continue
            n += 1; self.kinder.clear(); self.prot.append(l)
            if o["art"] == "ordner":
                for f in o["innen"]: neu_pfad[f] = l["nach"] + f[len(o["von"]):]; kenn[f] = {"od_id": o["id"], "od_rest": f[len(o["von"]):]}
            else: neu_pfad[o["von"]] = (o["ziel"] + "/" + o["name"]) if o.get("doppelt") else l["nach"]; kenn[o["von"]] = {"od_id": o["id"]}
        if huelle and not (ist_ordner and any(o["art"] == "ordner" and o["von"] == wurzel for o in ops)):  # leer gewordener Ordner
            rest = [f for f in self.dateien(huelle["rel"])] if self.da(huelle["rel"]) else None
            if rest is not None and not [f for f in rest if not ueberfluessig(f["name"])]:
                zd = self.ordner("%s/Eingang/%s" % (WEG, tag)); da = {c["name"].lower() for c in self.liste("%s/Eingang/%s" % (WEG, tag), True)}; name = huelle["name"]; i = 2
                while name.lower() in da: name = "%s_%d" % (huelle["name"], i); i += 1
                if self.schieben(huelle["id"], zd["id"], name) == "ok": self.prot.append(dict(id="%s-h%s" % (self.lauf, huelle["id"][-8:]), t=jetzt(), lauf=self.lauf, eingabe=str(x["id"]), projekt=str(p["id"]), item=huelle["id"], art="huelle", von=huelle["rel"], nach="%s/Eingang/%s/%s" % (WEG, tag, name), ok=True)); self.kinder.clear()
        f = {**neu_p}
        for k in LISTEN:
            l = x.get(k)
            if isinstance(l, list) and any(isinstance(e, dict) and e.get("pfad") in neu_pfad for e in l): f[k] = [{**self.ohne_kennung(e), "pfad": neu_pfad[e["pfad"]], **kenn[e["pfad"]]} if isinstance(e, dict) and e.get("pfad") in neu_pfad else e for e in l]
        kennt = {e.get("pfad") for k in LISTEN for e in (f.get(k) or x.get(k) or []) if isinstance(e, dict)}; fehlt = [(a, z) for a, z in neu_pfad.items() if z not in kennt]
        if fehlt: f["dateien"] = ((f.get("dateien") or x.get("dateien") or []) + [{"name": z.rpartition("/")[2], "pfad": z, **kenn[a], "frueher": {a: jetzt()}} for a, z in fehlt])[:80]
        v = dict(alt); v.update(fertig=jetzt(), ziel=basis, lauf=self.lauf, anzahl=n)
        f["verteilen"] = v; f["verlauf"] = (x.get("verlauf") or [])[-40:] + [{"t": jetzt(), "text": "%d Datei(en) in den Projektordner verteilt" % len(neu_pfad)}]
        self.setze("inputs", x, f); self.verknuepfen(p, basis); self.zahl["verteilt"] += 1; self.zahl["dateien"] += len(neu_pfad)
        for a, q in kenn.items():  # trägt ein Gerät den alten Pfad erst später ein, führt ihn der nächste Lauf nach
            if not q.get("od_rest"): self.st.setdefault("pf_alt", {})[a] = [q["od_id"], jetzt()]
        if neu_pfad: self.meld.append(dict(id="vd-%s-%s" % (x["id"], self.lauf), t=jetzt(), quelle="app", geraet="github", titel="📁 Verteilt: " + str(p.get("name"))[:60], text="%d Datei(en) → %s" % (len(neu_pfad), basis.replace("/", "\\")), stufe="ok", link="#eingabe/" + str(x["id"]), gruppe="vt-" + str(x["id"])))
    @staticmethod
    def ohne_kennung(e): return {k: v for k, v in e.items() if k not in ("od_id", "od_rest")}
    def fortsetzen(self, x):
        """Ein früherer Lauf brach mitten im Verschieben ab: feststellen, was schon am Ziel liegt, und den Eintrag nachführen. Der Rest läuft danach normal weiter."""
        P, _ = self.lesen(PROTOKOLL); v = x["verteilen"]; L = [l for l in (P or []) if isinstance(l, dict) and l.get("eingabe") == str(x["id"]) and l.get("lauf") == v["laeuft"] and l.get("geplant")]; pf = {}; kn = {}; rest = 0
        for l in L:
            m = self.eintrag(l["item"]); wo = self.pfad(m) if m else None
            if wo is None or wo == l["von"]: rest += 1; continue
            zeig = self.eintrag(l["gleich"]) if l.get("gleich") else None; pf[l["von"]] = (self.pfad(zeig) if zeig else None) or wo; kn[l["von"]] = l["item"]  # gleiche Datei war schon da: der Eintrag zeigt auf das Exemplar im Projekt
            self.prot.append({**{k: z for k, z in l.items() if k != "geplant"}, "id": l["id"] + "-ok", "nach": wo, "ok": True})
        f = {}
        def um(e):
            a = next((a for a in pf if isinstance(e, dict) and e.get("pfad") and (e["pfad"] == a or e["pfad"].startswith(a + "/"))), None)
            if a is None: return e
            r = e["pfad"][len(a):]; return {**self.ohne_kennung(e), "pfad": pf[a] + r, "od_id": kn[a], **({"od_rest": r} if r else {})}
        for k in LISTEN:
            if pf and isinstance(x.get(k), list): f[k] = [um(e) for e in x[k]]
        w = {k: z for k, z in v.items() if k != "laeuft"}
        if pf: p = next((q for q in self.projekte() if str(q["id"]) == str(x.get("projekt_id"))), {}); w.update(fertig=jetzt(), ziel=p.get("ordner"), lauf=v["laeuft"], anzahl=len(pf)); self.kinder.clear()
        self.setze("inputs", x, {**f, "verteilen": w})
    def zurueck(self, x):
        """Verteilen dieser Eingabe rückgängig: jede ihrer Dateien zurück an ihren alten Ort, auch wenn sie in mehreren Läufen abgelegt wurden oder der Projektordner inzwischen umgezogen ist."""
        P, _ = self.lesen(PROTOKOLL); v = x["verteilen"]; da = {}; nr = set(); ich = str(x["id"]); schon = {}
        for l in [*(P or []), *self.prot]:  # was liegt noch dort, wo das Verteilen es hingelegt hat?
            if not isinstance(l, dict) or not l.get("ok") or l.get("eingabe") != ich or l.get("id") in nr or not l.get("item"): continue
            nr.add(l.get("id"))
            if l.get("art") == "zurueck": da.pop(l["item"], None); schon[l["item"]] = l  # auch von einem abgebrochenen Rückgängig
            elif l.get("art") in ("datei", "ordner", "doppelt", "huelle"): schon.pop(l["item"], None); da[l["item"]] = {**l, "von": da.pop(l["item"], l)["von"]}
        weg = []; ort = {i: l["nach"] for i, l in schon.items()}; pf = {}; zeigt = {e["od_id"]: e.get("pfad") for k in LISTEN for e in x.get(k) or [] if isinstance(e, dict) and e.get("od_id") and not e.get("od_rest")}; frei = [(i, zeigt[i]) for i in schon if zeigt.get(i)]
        um_ordner = {l["ordner_alt"]: l["nach"] for l in schon.values() if l.get("ordner_alt")}
        for l in sorted(reversed(list(da.values())), key=lambda l: l["art"] != "huelle"):  # zuerst der Ordner aus 00_EINGANG, dann sein Inhalt
            for a, b in um_ordner.items():
                if l["von"].startswith(a + "/"): l["von"] = b + l["von"][len(a):]
            m = self.eintrag(l["item"]); wo = self.pfad(m) if m else None; o, _, name = l["von"].rpartition("/"); alt = l["von"]
            if wo != l["von"]:  # sonst schon zurück (abgebrochener Lauf)
                zd = self.ordner(o)["id"] if wo else None; r = self.schieben(l["item"], zd, name) if wo else "fehlt"; i = 2
                while r == "besetzt" and l["art"] == "huelle" and i < 50:  # inzwischen liegt ein neuer Ordner mit diesem Namen dort: nie vermischen
                    l["von"] = "%s_%d" % (alt, i); r = "ok" if wo == l["von"] else self.schieben(l["item"], zd, "%s_%d" % (name, i)); i += 1
                if r != "ok": weg.append(name); continue
                self.prot.append(dict(id="%s-r%s" % (self.lauf, l["id"][-14:]), t=jetzt(), lauf=self.lauf, eingabe=ich, item=l["item"], art="zurueck", von=wo, nach=l["von"], ok=True, **({"ordner_alt": alt} if l["von"] != alt else {})))
            if l["von"] != alt: um_ordner[alt] = l["von"]
            ort[l["item"]] = l["von"]
            if l["art"] in ("huelle", "doppelt"): continue
            if wo == l["von"]: wo = zeigt.get(l["item"]) or l["nach"]
            pf[wo] = l["von"]; pf.setdefault(l["nach"], l["von"]); frei.append((l["item"], wo))
        self.kinder.clear()
        for item, wo in frei: self.nachruecken(item, wo, ich)
        def um(e):
            if not isinstance(e, dict) or not e.get("pfad"): return e
            if e.get("od_id"): return {**self.ohne_kennung(e), "pfad": ort[e["od_id"]] + (e.get("od_rest") or "")} if e["od_id"] in ort else e
            return {**e, "pfad": next((b + e["pfad"][len(a):] for a, b in pf.items() if e["pfad"] == a or e["pfad"].startswith(a + "/")), e["pfad"])}
        f = {k: [um(e) for e in x[k]] for k in LISTEN if isinstance(x.get(k), list)}
        self.setze("inputs", x, {**f, "projekt_id": None}); self.fragen(x, "Zurückgeholt – wohin gehört es?" + (" Nicht zurückgeholt: " + ", ".join(weg)[:120] if weg else ""), {k: v[k] for k in ("ids", "ordner", "gruppe") if v.get(k)}, zurueck=jetzt())
    def nachruecken(self, item, wo, ich):
        """Auf die zurückgeholte Datei zeigt noch eine andere Eingabe, deren gleiches Exemplar beiseitegelegt wurde: dieses kommt an die frei gewordene Stelle, damit der Verweis dort weiter stimmt."""
        for x in self.d.get("inputs") or []:
            if not isinstance(x, dict) or x.get("geloescht") or str(x.get("id")) == ich: continue
            for e in [e for k in LISTEN for e in x.get(k) or []]:
                if not isinstance(e, dict) or e.get("pfad") != wo or not e.get("od_id") or e["od_id"] == item: continue
                m = self.eintrag(e["od_id"]); alt = self.pfad(m) if m else None
                if not alt or not alt.startswith(WEG + "/") or self.da(wo): continue
                if self.schieben(e["od_id"], self.ordner(wo.rpartition("/")[0])["id"], wo.rpartition("/")[2]) == "ok":
                    self.prot.append(dict(id="%s-n%s" % (self.lauf, e["od_id"][-10:]), t=jetzt(), lauf=self.lauf, eingabe=str(x["id"]), item=e["od_id"], art="datei", von=alt, nach=wo, ok=True)); self.kinder.clear(); return

    # ---- Ablauf ----
    def neue_eingabe(self, xid, titel, F, wurzel, v):
        mod = [f for f in F if endung(f["name"]) in CAD + NETZ + (".3mf",)]; bild = [f for f in F if endung(f["name"]) in BILD]; vs = v.get("vorschlag") or {}
        x = {"id": xid}; e = lambda f: {"name": f["name"], "pfad": f["von"], "groesse": f["size"]}
        f = {"titel": titel, "text": "", "art": "Modell" if mod else "Foto" if bild else "Idee", "ziel": vs.get("art") or "projekt", "kunde": vs.get("kunde") or "", "material": "PLA", "farbe": "", "anzahl": 1, "frist": None, "stufe": "neu", "erstellt": self.heute, "erstellt_ms": jetzt(),
             "dateien": [e(q) for q in F][:80], "modelle": [e(q) for q in sorted(mod, key=lambda q: endung(q["name"]) not in NETZ) if endung(q["name"]) not in INVENTOR][:80], "verlauf": [{"t": jetzt(), "text": "Aus 00_EINGANG übernommen"}], "verteilen": v}
        if any(endung(q["name"]) in LISTE + TON for q in F) and not any(isinstance(c, dict) and c.get("id") == "eingaben" and not c.get("geloescht") and c.get("auto") == "aus" for c in self.d.get("einstellungen") or []): f["auftrag_claude"] = {"schritt": "auswerten", "t": jetzt()}  # Listen, Links und Notizen liest Claude beim nächsten Check
        self.setze("inputs", x, f, neu=True); return next(q for q in self.d["inputs"] if str(q.get("id")) == xid)
    def eingang(self):
        bekannt = {}
        for x in self.d.get("inputs") or []:
            v = x.get("verteilen") if isinstance(x, dict) else None
            for i in (v.get("ids") or []) if isinstance(v, dict) else []: bekannt.setdefault(i, x)
        gewuenscht = {norm(r.get("projekt")): str(r["projekt"]).strip() for r in self.d.get("requests") or [] if isinstance(r, dict) and r.get("typ") == "eingang" and r.get("projekt")}
        oben = [(EIN, c) for c in self.liste(EIN) if c["name"].lower() not in ("gedruckt", "ideen")]
        if any(c["name"].lower() == "ideen" and "folder" in c for c in self.liste(EIN)): oben += [(EIN + "/Ideen", c) for c in self.liste(EIN + "/Ideen")]
        lose = {}
        for wo, c in oben:
            if ueberfluessig(c["name"]): continue
            if "folder" not in c:
                lose.setdefault((wo, "inventor" if endung(c["name"]) in INVENTOR else norm(stamm(c["name"]))), []).append(c); continue  # lose Inventor-Dateien gehören zusammen (Baugruppe verweist auf ihre Teile)
            rel = wo + "/" + c["name"]; x = bekannt.get(c["id"])
            try:
                F = [f for f in self.dateien(rel) if not ueberfluessig(f["name"])]
                if not F: continue
                self.ruhig(F)
                if x is None:
                    k = self.einordnen(c["name"], True); xid = "eg" + hashlib.sha1(c["id"].encode()).hexdigest()[:12]
                    if norm(c["name"]) in gewuenscht and "klar" not in k and not str(k.get("grund")).startswith("Ein Projekt"): k = {"klar": {"art": "projekt", "name": gewuenscht[norm(c["name"])]}}  # im Hub beim Ablegen als Projekt angegeben
                    kl = k.get("klar"); v = {"ids": [c["id"]], "ordner": c["name"], **({} if kl else {"offen": True})}
                    titel = (kl or k["vorschlag"]).get("name") or (next((p["name"] for p in self.projekte() if str(p["id"]) == str(kl.get("projekt_id"))), None) if kl else None) or c["name"]
                    x = self.neue_eingabe(xid, titel, F, rel, {**v, "vorschlag": kl or k["vorschlag"]})
                    if not kl: self.fragen(x, k["grund"], x["verteilen"]); continue
                    self.verteilen(x, kl, F, rel, True, False, dict(id=c["id"], rel=rel, name=c["name"])); continue
                self.weiter(x, F, rel, dict(id=c["id"], rel=rel, name=c["name"]))
            except Warten as e: self.warn.append(str(e))
        for (wo, g), C in lose.items():
            try:
                F = [dict(id=c["id"], name=c["name"], rel=c["name"], von=wo + "/" + c["name"], size=c.get("size") or 0, hash=((c.get("file") or {}).get("hashes") or {}).get("quickXorHash"), t=max([z for z in (ms(c.get("createdDateTime")), ms(c.get("lastModifiedDateTime"))) if z] or [0])) for c in C]
                self.ruhig(F); xs = [bekannt[f["id"]] for f in F if f["id"] in bekannt]
                x = next((q for q in xs if not q.get("geloescht")), None) or next((q for q in self.d.get("inputs") or [] if isinstance(q, dict) and not q.get("geloescht") and isinstance(q.get("verteilen"), dict) and q["verteilen"].get("offen") and q["verteilen"].get("gruppe") == g), None)
                if x is None and xs: F = [f for f in F if f["id"] not in bekannt]  # Karte wurde gelöscht: diese Dateien in Ruhe lassen
                if not F: continue
                if x is None:
                    F.sort(key=lambda f: (endung(f["name"]) != ".iam", f["name"].lower())); n = stamm(F[0]["name"]); k = self.einordnen(n, False); kl = k.get("klar") if (k.get("klar") or {}).get("projekt_id") else None  # lose Dateien: nur ein bestehendes Projekt mit genau diesem Namen ist eindeutig
                    vs = kl or k.get("vorschlag") or k.get("klar"); v = {"ids": [f["id"] for f in F], "gruppe": g, "vorschlag": vs, **({} if kl else {"offen": True})}
                    x = self.neue_eingabe("eg" + hashlib.sha1(F[0]["id"].encode()).hexdigest()[:12], vs.get("name") or n.replace("_", " "), F, wo, v)
                    if not kl: self.fragen(x, k.get("grund") or "Lose Datei – Projekt oder Kundenauftrag?", x["verteilen"]); continue
                    self.verteilen(x, kl, F, wo, False, False); continue
                neu = [f for f in F if f["id"] not in (x["verteilen"].get("ids") or [])]
                if neu: self.setze("inputs", x, {"dateien": (x.get("dateien") or []) + [{"name": f["name"], "pfad": f["von"], "groesse": f["size"]} for f in neu], "verteilen": {**x["verteilen"], "ids": (x["verteilen"].get("ids") or []) + [f["id"] for f in neu]}})
                self.weiter(x, F, wo, None)
            except Warten as e: self.warn.append(str(e))
    @staticmethod
    def holt_zurueck(x):
        """Rückgängig ist verlangt, aber noch nicht ganz fertig: solange nichts neu verteilen."""
        v = x.get("verteilen"); z = x.get("vt_zurueck"); return isinstance(v, dict) and bool(v.get("fertig")) and isinstance(z, dict) and (z.get("t") or 0) > v["fertig"]
    def weiter(self, x, F, rel, huelle):
        """Bekannter Eintrag: verteilen, sobald entschieden; neue Dateien zu einem erledigten Eintrag kommen direkt dazu."""
        if x.get("geloescht") or self.holt_zurueck(x): return
        v = x["verteilen"]; w = x.get("vt_wahl") if isinstance(x.get("vt_wahl"), dict) else None
        if v.get("offen") and not (w and (w.get("t") or 0) > (v.get("seit") or 0)): return
        self.verteilen(x, w if v.get("offen") else None, F, rel, bool(huelle), False, huelle)
    def hub_eingaben(self):
        X = {str(x["id"]): x for x in self.d.get("inputs") or [] if isinstance(x, dict) and x.get("id") and not x.get("geloescht")}
        for c in self.liste(HUBEIN) if self.da(HUBEIN) else []:
            if "folder" not in c: continue
            x = X.get(c["name"].split("_")[0])
            if not x or self.holt_zurueck(x): continue
            v = x.get("verteilen") if isinstance(x.get("verteilen"), dict) else {}; w = x.get("vt_wahl") if isinstance(x.get("vt_wahl"), dict) else None
            if x.get("nur") in NUR and x.get("ziel") != "kunde" and not x.get("projekt_id") and not (w and w.get("art")): continue  # eigene Eingabe, nur eine Datei gebraucht: kein Projekt, sie bleibt in ihrem Ordner
            if v.get("offen") and not (w and (w.get("t") or 0) > (v.get("seit") or 0)): continue
            if not v.get("laeuft") and self.idee(x, w): continue  # noch nicht freigegeben: alles bleibt in ihrem Ordner
            try:
                rel = HUBEIN + "/" + c["name"]; F = [f for f in self.dateien(rel) if not ueberfluessig(f["name"])]
                if not F: continue
                self.ruhig(F); self.verteilen(x, w, F, rel, True, True, dict(id=c["id"], rel=rel, name=c["name"]))
            except Warten as e: self.warn.append(str(e))
    def laufen(self):
        self.d, m = self.lesen("00_HUB/hub-daten.json")
        if not isinstance(self.d, dict) or not isinstance(self.d.get("projects"), list): raise Warten("Hub-Daten nicht lesbar")
        self.d.setdefault("inputs", []); roh = json.loads(json.dumps(self.d)); st, self.sm = self.lesen(STAND); erst = st is None
        self.st = st if isinstance(st, dict) else {}; self.st.setdefault("offen", []); self.st.setdefault("links", {}); self.meld = list(self.st.get("meld") or []); self.prot = list(self.st.get("prot") or [])
        if erst: self.st["seit"] = self.t0; self.st["alt"] = [str(p.get("id")) for p in self.d["projects"] if isinstance(p, dict)]  # Bestehendes bleibt, wo es ist
        self.st["offen"] = [u for u in self.st["offen"] if isinstance(u, dict) and u["t"] > self.t0 - 30 * 864e5 and self.anwenden(roh, u)]  # der Reihe nach: was im Hub schon steht, fällt weg
        for u in self.st["offen"]: self.anwenden(self.d, u)
        try: from zoneinfo import ZoneInfo; self.heute = datetime.now(ZoneInfo("Europe/Zurich")).strftime("%Y-%m-%d")
        except Exception: self.heute = datetime.now().strftime("%Y-%m-%d")
        c = next((x for x in self.d.get("einstellungen") or [] if isinstance(x, dict) and x.get("id") == "status"), {}); self.lokal = str(c.get("ordner") or self.st.get("lokal") or "").rstrip("\\/") or None
        if self.lokal: self.st["lokal"] = self.lokal
        try:
            self.umzuege()
            for x in list(self.d["inputs"]):
                v = x.get("verteilen") if isinstance(x, dict) and not x.get("geloescht") else None
                if isinstance(v, dict) and v.get("laeuft"): self.fortsetzen(x)
                v = x.get("verteilen") if isinstance(x, dict) and not x.get("geloescht") else None
                if isinstance(v, dict) and self.holt_zurueck(x):
                    try: self.zurueck(x)
                    except Warten as e: self.warn.append(str(e))
            for p in [q for q in self.projekte() if str(q["id"]) in (self.st.get("links_offen") or {})]:
                try:
                    m = self.eintrag(p["ordner_id"]) if p.get("ordner_id") else None; rel = self.pfad(m) if m else None
                    if rel and not rel.startswith(WEG): self.verknuepfen(p, rel)
                    else: self.st["links_offen"].pop(str(p["id"]), None)
                except Warten as e: self.warn.append(str(e))
            self.hub_eingaben(); self.eingang()
            for p in self.projekte():
                try: self.archivieren(p)
                except Warten as e: self.warn.append(str(e))
            for p in self.projekte():  # jedes neue Projekt bekommt seinen Ordner, auch ohne Dateien; bei geänderter Art zieht er um
                if self.fertig(p) or not p.get("name") or (not p.get("ordner_id") and str(p["id"]) in self.st.get("alt", [])): continue
                try:
                    if p.get("archiviert") and p.get("ordner_id"): self.setze("projects", p, {"archiviert": False, "archiviert_am": None, "archivpfad": None})
                    self.verknuepfen(p, self.anlegen(p))
                except Warten as e: self.warn.append(str(e))
            ok = False
            try: self.inventar(); ok = True
            except (Warten, RuntimeError) as e: self.warn.append(str(e))
            except Exception as e: self.warn.append("Dateien nicht verglichen (%s)" % type(e).__name__)
            for was, s in (("Ordner", self.ordner_neu), ("Bilder und Dokumente", self.einsortieren), ("Doppelte", self.aufraeumen)) if ok else ():
                try: s()
                except (Warten, RuntimeError) as e: self.warn.append(str(e))
                except Exception as e: self.warn.append("%s nicht ausgewertet (%s)" % (was, type(e).__name__))
            try: self.slices_lesen()
            except Warten as e: self.warn.append(str(e))
            except Exception as e: self.warn.append("3MF nicht ausgewertet (%s)" % type(e).__name__)
            try:
                if ok: self.ablage(); self.neues()
            except (Warten, RuntimeError) as e: self.warn.append(str(e))
            except Exception as e: self.warn.append("Dateien nicht ausgewertet (%s)" % type(e).__name__)
            try:
                vo = tempfile.mkdtemp()  # Bilder der Druckteile und Baugruppen: vorschau.py liegt wie hub_sync.py in OneDrive; ohne numpy/Pillow einfach nicht
                if ok and self.g.get("00_HUB/System/vorschau.py", os.path.join(vo, "vorschau.py")): import sys; sys.path.insert(0, vo); import vorschau; vorschau.lauf(self)
            except (Warten, RuntimeError) as e: self.warn.append(str(e))
            except Exception as e: self.warn.append("Vorschau nicht gemacht (%s)" % type(e).__name__)
            try:
                if ok: self.belege()
            except (Warten, RuntimeError) as e: self.warn.append(str(e))
            except Exception as e: self.warn.append("Belege nicht aufgelistet (%s)" % type(e).__name__)
        finally:  # was schon geschehen ist, wird in jedem Fall festgehalten
            self.st["t"] = jetzt(); self.stand_speichern(); fehl = None  # enthält auch noch nicht geschriebene Meldungen und Protokollzeilen: nach einem Abbruch holt der nächste Lauf alles nach
            for schritt in (lambda: self.anhaengen(PROTOKOLL, self.prot, 5000), self.hub_speichern, lambda: self.anhaengen(MELD, self.meld, 200)):
                try: schritt()
                except Exception as e: fehl = fehl or e
            if fehl: raise fehl
        z = self.zahl; self.warn = sorted(set(self.warn))
        T = (["%d Eingabe(n) mit %d Datei(en) abgelegt" % (z["verteilt"], z["dateien"])] if z["verteilt"] else []) + (["%d neue Frage(n) im Tab Eingabe" % z["offen"]] if z["offen"] else []) + (["wartet: " + ", ".join(self.warn)[:200]] if self.warn else [])
        return "Verteilen: " + ", ".join(T) if T else ""
    # ---- Was ist neu oder geändert? Alle Ordner des Hubs, ohne 00_HUB und _zu_loeschen ----
    def inventar(self):
        """Verzeichnis aller Dateien nachführen. OneDrive nennt nur, was sich seit dem letzten Mal geändert hat (delta). self.E: {id: [Ordner, Name, Grösse, t, te, Prüfsumme, istOrdner]}"""
        alt, self.im = self.lesen(INV); self.E = {}; self.ev = []
        if not (isinstance(alt, dict) and alt.get("v") == 1 and isinstance(alt.get("e"), dict)): alt = None
        if alt: self.E = alt["e"]; self.wurzel = alt.get("root")  # gilt weiter, falls das Nachführen gerade nicht geht
        r = self.S.get(self.g.G + urllib.parse.quote(self.g.BASE.rstrip("/")), timeout=30)
        if r.status_code != 200 or not (r.json() or {}).get("id"): raise Warten("Hub-Ordner nicht lesbar")
        root = r.json()["id"]; link = alt.get("link") if alt and alt.get("root") == root else None
        L, neu_link = self.aenderungen(root, link)
        if L is None: link = None; L, neu_link = self.aenderungen(root, None)  # Merkzeichen abgelaufen: ganz neu lesen
        E = self.eintragen({} if not link else alt["e"], L, root)
        if link and any(e[6] and i in alt["e"] and self.aus(self.weg(i, alt["e"], root)) and not self.aus(self.weg(i, E, root)) for i, e in E.items()):  # Ordner von aussen zurückgeholt: sein Inhalt fehlt im Verzeichnis
            L, neu_link = self.aenderungen(root, None); E = self.eintragen({}, L, root)
        self.erst = alt is None; self.wurzel = root; self.alt_t = (alt or {}).get("t") or 0
        if alt:
            for i, e in E.items():
                if e[6]: continue
                o = alt["e"].get(i); art = "neu" if o is None else "geändert" if (o[5] != e[5] if o[5] and e[5] else (o[2], o[4]) != (e[2], e[4])) else None
                if art: self.ev.append((i, art))
        self.E = dict(E); self.inv = {"v": 1, "root": root, "link": neu_link, "t": jetzt(), "e": E}
        self.inv_neu = not alt or alt["e"] != E or not link or jetzt() - self.alt_t > 864e5
    def aenderungen(self, root, link):
        """(Einträge, neues Merkzeichen); (None, None) = Merkzeichen gilt nicht mehr."""
        url = link or "https://graph.microsoft.com/v1.0/me/drive/items/%s/delta?$top=500" % root; L = []
        for n in range(400):
            r = self.S.get(url, timeout=60)
            if link and r.status_code in (400, 404, 410): return None, None
            if not link and n == 0 and r.status_code in (400, 404, 405, 501): return self.gehen(root), None  # delta gibt es hier nicht: Ordner einzeln lesen
            if r.status_code != 200: raise Warten("Änderungen nicht lesbar")
            j = r.json()
            if not isinstance(j, dict) or not isinstance(j.get("value"), list): raise Warten("Änderungen unlesbar")
            L += j["value"]; url = j.get("@odata.nextLink")
            if not url:
                if not j.get("@odata.deltaLink"): raise Warten("Änderungen unvollständig")
                return L, j["@odata.deltaLink"]
        raise Warten("zu viele Änderungen")
    def gehen(self, root):
        """Alle Ordner einzeln lesen, ohne 00_HUB und _zu_loeschen."""
        L = []; Q = [root]
        while Q:
            i = Q.pop(); url = "https://graph.microsoft.com/v1.0/me/drive/items/%s/children?$top=200" % i
            while url:
                r = self.S.get(url, timeout=60); j = r.json() if r.status_code == 200 else None
                if not isinstance(j, dict) or not isinstance(j.get("value"), list): raise Warten("Ordner nicht lesbar")
                for c in j["value"]:
                    c = {**c, "parentReference": {"id": i}}; L.append(c)
                    if "folder" in c and not (i == root and c["name"] in AUSSEN): Q.append(c["id"])
                if len(L) > 50000: raise Warten("zu viele Dateien")
                url = j.get("@odata.nextLink")
        return L
    def eintragen(self, E, L, root):
        E = dict(E)
        for x in L:
            i = x.get("id")
            if not i or i == root: continue
            if x.get("deleted") is not None: E.pop(i, None); continue
            if "folder" not in x and "file" not in x: continue
            a = E.get(i) or [None] * 7; h = ((x.get("file") or {}).get("hashes") or {}).get("quickXorHash"); z = [q for q in (ms(x.get("createdDateTime")), ms(x.get("lastModifiedDateTime"))) if q]
            E[i] = [(x.get("parentReference") or {}).get("id") or a[0], str(x.get("name") or a[1] or ""), 0 if "folder" in x else x.get("size") or 0, 0 if "folder" in x else int(max(z or [0])), 0 if "folder" in x else int(ms((x.get("fileSystemInfo") or {}).get("lastModifiedDateTime")) or ms(x.get("lastModifiedDateTime")) or 0), None if "folder" in x else h, 1 if "folder" in x else 0]
        self.wege = {}; W = {i: self.weg(i, E, root) for i in E}
        return {i: e for i, e in E.items() if W[i] is not None and (e[6] or not self.aus(W[i]))}
    def weg(self, i, E=None, root=None):
        """Pfad ab dem Hub-Ordner; None = gehört nicht (mehr) dazu."""
        E = self.E if E is None else E; root = root or self.wurzel; T = []
        while i != root:
            e = E.get(i)
            if not e or len(T) > 60: return None
            T.append(e[1]); i = e[0]
        return "/".join(reversed(T))
    @staticmethod
    def aus(rel): return rel is None or rel.split("/")[0] in AUSSEN or "/oldversions/" in "/" + rel.lower()
    def bestand(self):
        """Alle zeigbaren Dateien: [(id, Pfad, Eintrag)]; dazu self.oid: Ordnerpfad -> id."""
        self.oid = {self.weg(i): i for i, e in self.E.items() if e[6]}
        return [(i, r, e) for i, r, e in ((i, self.weg(i), e) for i, e in self.E.items() if not e[6]) if not self.aus(r) and not ueberfluessig(e[1]) and endung(e[1]) != ".url" and "/" in r]
    def basis(self, p): return (self.weg(p["ordner_id"]) if p.get("ordner_id") in self.E else None) or None
    def gehoert(self, B=None):
        """Zu welchem Projekt gehört jede Datei? {id: (Projekt-Nr., 'eigen' | 'gewählt' | 'name')}. Nur Eindeutiges."""
        B = B if B is not None else self.bestand(); PR = self.projekte(); Z = {}; own = sorted(((b + "/", str(p["id"])) for p in PR for b in [self.basis(p)] if b), key=lambda q: -len(q[0]))
        zu = {}
        for p in PR:
            for z in p.get("da_zu") or []:
                if isinstance(z, dict) and z.get("i"): zu[str(z["i"])] = max(zu.get(str(z["i"]), (0, "")), (sl_zahl(z.get("t")), str(p["id"])))
        N = {}; T = {}; ab = {}; G = sl_namen(n for p in PR for n in [p.get("name"), ordnername(p.get("name"))] + [x.get("teil") for x in p.get("positionen") or [] if isinstance(x, dict)])
        for p in PR:
            k = str(p["id"]); ab[k] = ms(str(p.get("erstellt") or "9999") + "T00:00:00+00:00") or 9e12
            for n in {sl_k(p.get("name")), sl_k(ordnername(p.get("name")))} - {""}: N.setdefault(n, set()).add(k); T.setdefault(n, set()).add(k)
            for x in p.get("positionen") or []:
                if isinstance(x, dict) and sl_k(x.get("teil")): T.setdefault(sl_k(x["teil"]), set()).add(k)
        def nach_ordner(o):
            o = re.sub(r"^\d{4} \d{2} ", "", sl_k(o)); q = N.get(o) or (set().union(*[v for n, v in N.items() if n.startswith(o + " ")]) if len(o) >= 6 and any(n.startswith(o + " ") for n in N) else set())
            return next(iter(q)) if len(q) == 1 else None if not q else ""
        M = {}
        for i, r, e in B:
            j = i; w = None
            while j in self.E and w is None: w = zu.get(j); j = self.E[j][0]
            if w: Z[i] = (w[1], "gewählt"); continue
            q = next((k for b, k in own if r.startswith(b)), None)
            if q: Z[i] = (q, "eigen"); continue
            t = r.split("/")
            if t[0] not in (*WURZEL.values(), *LINKZIEL.values()): continue
            if len(t) > 2:
                if t[1] not in M: M[t[1]] = nach_ordner(t[1])
                if M[t[1]]: Z[i] = (M[t[1]], "name")
                if M[t[1]] is not None: continue  # eindeutig oder mehrere gleich passend: nicht weiter raten
            q = set().union(*[T[k] for k in sl_passt(e[1], G)])
            if len(q) == 1 and e[4] >= ab[next(iter(q))]: Z[i] = (next(iter(q)), "name")
        return Z
    @staticmethod
    def inv_nah(B):
        """Alle Ordner, in denen selbst eine Inventor-Datei liegt. Was dort oder darunter liegt, kann zu einer Baugruppe gehören."""
        return {r.rpartition("/")[0] + "/" for _, r, e in B if endung(e[1]) in INVENTOR}
    def inv_ordner(self, B):
        """Ordner mit Inventor-Dateien zählen als Ganzes: {Pfad-Anfang}. Baugruppen verweisen auf ihre Teile, dort wird nie etwas einzeln angefasst."""
        O = set(); own = [b + "/" for p in self.projekte() for b in [self.basis(p)] if b]
        for i, r, e in B:
            if endung(e[1]) not in INVENTOR: continue
            b = next((b for b in own if r.startswith(b)), None); t = r[len(b):].split("/") if b else r.split("/"); n = 2 if not b or t[0] in UNTER else 1
            if len(t) > n: O.add((b or "") + "/".join(t[:n]) + "/")
        return O
    def ordner_neu(self):
        """Von Hand angelegter Ordner in 11_Projekte (oder ein klarer Kundenordner in 02_Kundenauftraege) = neues Projekt. Was beim ersten Lauf schon da war, bleibt in Ruhe."""
        self.bestand(); alt = self.st.get("ord_alt")
        if alt is None: self.st["ord_alt"] = sorted(i for r, i in self.oid.items() if r.count("/") == 1 and r.split("/")[0] in WURZEL.values()); return
        kennt = {str(p.get("ordner_id")) for p in self.d["projects"] if isinstance(p, dict)} | set(alt); B = self.bestand()
        for r, i in sorted(self.oid.items(), key=lambda q: str(q[0])):
            if not r or r.count("/") != 1 or i in kennt: continue
            w, name = r.split("/"); F = [(q, e) for _, q, e in B if q.startswith(r + "/")]
            if w not in WURZEL.values() or not F or UNBENANNT.match(name): continue
            if any(e[3] > time.time() - RUHE for _, e in F): self.warn.append("neuer Ordner wird gerade gefüllt"); continue
            kurz = re.sub(r"^\d{4}-\d{2}[_ ]", "", name); k = self.einordnen(kurz, True).get("klar") or {}
            if w == WURZEL["kunde"] and not re.match(r"auftrag\b", norm(kurz)): continue  # nur mit dem Wort «Auftrag» und bekanntem Kunden
            if any(sl_k(q.get("name")) == sl_k(name) or sl_k(ordnername(q.get("name"))) == sl_k(name) for q in self.projekte()) or k.get("projekt_id") or w == WURZEL["kunde"] and k.get("art") != "kunde": continue
            titel = k.get("name") if w == WURZEL["kunde"] else re.sub(r"\s+", " ", name.replace("_", " ")).strip(); pid = "po-" + hashlib.sha1(i.encode()).hexdigest()[:12]
            if any(isinstance(q, dict) and str(q.get("id")) == pid for q in self.d["projects"]): continue
            self.setze("projects", {"id": pid}, {"name": titel, "typ": "Kundenauftrag" if w == WURZEL["kunde"] else "Eigenes", **({"kunde": k["kunde"]} if w == WURZEL["kunde"] else {}), "status": "geplant", "erstellt": self.heute, "positionen": self.teile(titel, [e[1] for _, e in F]), "ordner": r, "ordner_id": i}, neu=True)
            self.meld.append(dict(id="po-" + pid, t=jetzt(), quelle="app", geraet="github", titel="📁 Neues Projekt: " + titel[:60], text="Aus dem Ordner %s (%d Dateien)" % (r.replace("/", "\\"), len(F)), stufe="ok", link="#projekte" if w != WURZEL["kunde"] else "#auftraege", projekt=pid))
    def doppelte(self, B, Z):
        """Kopien in 04/05/06 mit genau gleichem Inhalt wie eine Datei im Projektordner: [(Projekt, id der Kopie, Pfad, id im Projekt)]. Ordner mit Inventor-Dateien und Dateien anderer Projekte nie."""
        offen = {str(p["id"]): p for p in self.projekte() if not self.fertig(p) and not p.get("archiviert")}; IO = tuple(self.inv_ordner(B) | self.inv_nah(B)); H = {}; D = []; PR = [p for p in self.d["projects"] if isinstance(p, dict)]
        zeit = lambda k: {i: max(t for j, t in L if j == i) for L in [[(z.get("i"), sl_zahl(z.get("t"))) for p in PR for z in p.get(k) or [] if isinstance(z, dict)]] for i in {j for j, _ in L}}
        beh = zeit("da_behalten"); auf = zeit("da_auf")  # «Behalten» gilt für die Datei, egal bei welchem Projekt es angeklickt wurde
        ref = {str(e.get("pfad")) for x in self.d.get("inputs") or [] if isinstance(x, dict) and not x.get("geloescht") for k in LISTEN for e in x.get(k) or [] if isinstance(e, dict)}
        for i, r, e in B:
            if Z.get(i, ("", ""))[1] == "eigen" and Z[i][0] in offen and e[5] and e[2] > 0 and r.split("/")[0] in WURZEL.values(): H.setdefault((e[5], e[2]), []).append((i, Z[i][0]))
        for i, r, e in B:
            if r.split("/")[0] not in LINKZIEL.values() or (e[5], e[2]) not in H or IO and r.startswith(IO) or endung(e[1]) in INVENTOR or r in ref or Z.get(i, ("", ""))[1] == "eigen": continue  # das Original selbst ist nie seine eigene Kopie
            if i in beh and beh[i] >= auf.get(i, 0): continue
            q = [h for h in H[(e[5], e[2])] if i not in Z or Z[i][0] == h[1]]
            if q: D.append((offen[q[0][1]], i, r, q[0][0]))
        return D
    def einsortieren(self):
        """Bilder und Dokumente, die noch in Eingaben/01_Input eines Projektordners liegen, kommen in «Bilder» und «Dokumente» desselben Projekts. Überschrieben wird nie, der Verweis in der Eingabe zieht mit. Zuerst gemerkt, dann verschoben: nach einem Abbruch macht der nächste Lauf dort weiter."""
        P = self.st.setdefault("sort", {}); neu = {}; je = {}; IO = self.inv_ordner(self.bestand())
        alt = self.st["pf_alt"] = {k: v for k, v in (self.st.get("pf_alt") or {}).items() if isinstance(v, list) and v[1] > self.t0 - 30 * 864e5}; orte = {r for _, r, _ in self.bestand()}
        spaet = {k: z for k, z in ((k, self.weg(v[0])) for k, v in alt.items() if k not in orte) if z and z != k}  # ein Gerät hat den alten Pfad erst nach dem Verschieben gespeichert
        for x in self.d.get("inputs") or []:
            if isinstance(x, dict) and not x.get("geloescht"): self.umgezogen(x, spaet)
        def fertig(i, q):
            alt[q["von"]] = [i, jetzt()]; neu[q["von"]] = q["nach"]; je.setdefault(q["p"], []).append(q["nach"]); self.prot.append(dict(id="%s-s%s" % (self.lauf, hashlib.sha1(i.encode()).hexdigest()[:10]), t=jetzt(), lauf=self.lauf, projekt=q["p"], item=i, art="sortiert", von=q["von"], nach=q["nach"], ok=True))
        try:
            for i, q in list(P.items()):
                if isinstance(q, dict):
                    m = self.eintrag(i)
                    if m and self.pfad(m) == q.get("nach"): fertig(i, q)
                P.pop(i)
            X = [x for x in self.d.get("inputs") or [] if isinstance(x, dict) and not x.get("geloescht")]; kennt = {e.get("pfad") for x in X for k in LISTEN for e in x.get(k) or [] if isinstance(e, dict)}
            ruht = {str(x.get("projekt_id")) for x in X if isinstance(x.get("verteilen"), dict) and (x["verteilen"].get("laeuft") or self.holt_zurueck(x))}; plan = []
            for p in self.projekte():
                b = self.basis(p)
                if self.fertig(p) or str(p["id"]) in ruht or not b or b.split("/")[0] not in WURZEL.values(): continue
                vor = b + "/Eingaben/01_Input/"; belegt = {r.lower() for _, r, _ in self.bestand() if r.startswith(b + "/")}
                for i, r, e in sorted(self.bestand(), key=lambda q: q[1]):
                    fa = self.fach({"name": e[1]}) if r.startswith(vor) and endung(e[1]) in BILD + DOK else ""
                    if fa not in ("Bilder", "Dokumente") or any(r.startswith(o) for o in IO) or max(e[3], e[4]) > time.time() - (3600 if r in kennt else 86400): continue  # gerade erst abgelegt: das Gerät trägt den Pfad vielleicht noch ein
                    T = r[len(vor):].split("/")[:-1]; T = T[1:] if T and FACHNAME.get(norm(T[0])) == fa else T; z = "/".join([b, fa, *T, e[1]])
                    if z.lower() in belegt: continue  # gleicher Name schon dort: liegen lassen
                    belegt.add(z.lower()); plan.append((i, {"p": str(p["id"]), "von": r, "nach": z}))
            plan = plan[:80]; Z = {}
            if plan: P.update(plan); self.stand_speichern()
            for i, q in plan:
                m = self.eintrag(i); o, _, n = q["nach"].rpartition("/")
                if m and self.pfad(m) == q["von"] and m.get("eTag") and m.get("size") == self.E[i][2] and ((m.get("file") or {}).get("hashes") or {}).get("quickXorHash") == self.E[i][5]:  # inzwischen geändert oder ohne Versionskennung: später
                    if o not in Z:
                        Z[o] = self.ordner(o)["id"]; T = o.split("/"); eltern = self.wurzel
                        for k in range(1, len(T) + 1):  # neue Ordner gleich ins Verzeichnis, sonst fehlen die Dateien bis zum nächsten Lauf
                            w = "/".join(T[:k]); w = self.oid.get(w) or self.ordner(w)["id"]; self.inv["e"][w] = self.E.setdefault(w, [eltern, T[k - 1], 0, 0, 0, None, 1]); eltern = w
                    if self.schieben(i, Z[o], n, m.get("eTag")) == "ok": self.E[i] = self.inv["e"][i] = [Z[o], *self.E[i][1:]]; self.inv_neu = True; fertig(i, q)  # auch im Verzeichnis: das Handy findet die Datei sofort am neuen Ort
                P.pop(i, None)
        finally: self.sortiert(neu, je)  # auch nach einem Abbruch: was schon verschoben ist, wird nachgeführt
    def sortiert(self, neu, je):
        """Verweise in den Eingaben auf die neuen Pfade stellen und melden."""
        if not neu: return
        self.kinder.clear()
        for x in self.d.get("inputs") or []:
            if not isinstance(x, dict) or x.get("geloescht"): continue
            self.umgezogen(x, neu)
        for pid, L in je.items():
            p = next((p for p in self.d["projects"] if isinstance(p, dict) and str(p.get("id")) == pid), {}); self.meld.append(dict(id="so-%s-%s" % (pid, self.lauf), t=jetzt(), quelle="app", geraet="github", titel="🖼 Einsortiert: " + str(p.get("name"))[:60], text="%d Datei(en) liegen jetzt in den Ordnern Bilder und Dokumente des Projekts" % len(L), stufe="ok", link="#auftraege" if str(p.get("typ")) == "Kundenauftrag" else "#projekte", projekt=pid))
    def aufraeumen(self):
        """Doppelte nach _zu_loeschen verschieben: nur, was Dominik angeklickt hat, oder mit der Einstellung «automatisch». Vorher wird beides nochmals frisch geprüft."""
        B = self.bestand(); Z = self.gehoert(B); c = next((x for x in self.d.get("einstellungen") or [] if isinstance(x, dict) and x.get("id") == "dateien"), {}); auto = c.get("doppelt") == "auto"; weg = self.st.setdefault("auf", {}); plan = self.st.setdefault("auf_plan", {}); je = {}
        def fertig(i, q, nach):
            weg[i] = q["t"]; self.kinder.clear(); self.prot.append(dict(id="%s-d%s" % (self.lauf, hashlib.sha1(i.encode()).hexdigest()[:10]), t=jetzt(), lauf=self.lauf, projekt=q["p"], item=i, art="doppelt", gleich=q["g"], von=q["von"], nach=nach, ok=True)); self.E.pop(i, None)
            p = next((p for p in self.d["projects"] if isinstance(p, dict) and str(p.get("id")) == q["p"]), {"id": q["p"]}); je.setdefault(q["p"], (p, []))[1].append(q["von"])
        for i, q in list(plan.items()):  # beim letzten Mal vielleicht noch verschoben, aber nicht mehr festgehalten
            if not isinstance(q, dict): plan.pop(i); continue
            m = self.eintrag(i); z = self.pfad(m) if m else None
            if z and z.startswith(WEG + "/Doppelt/"): fertig(i, q, z)
            plan.pop(i)
        for p, i, r, eigen in self.doppelte(B, Z):
            k = max([sl_zahl(z.get("t")) for z in p.get("da_auf") or [] if isinstance(z, dict) and z.get("i") == i] + [0]); e = self.E[i]
            if not (k > weg.get(i, 0) or auto and i not in weg and max(e[3], e[4]) < time.time() - 86400): continue
            m = self.eintrag(i); n = self.eintrag(eigen); basis = self.basis(p); h = lambda q: ((q.get("file") or {}).get("hashes") or {}).get("quickXorHash")
            if not m or not n or m.get("id") == n.get("id") or not h(m) or h(m) != h(n) or m.get("size") != n.get("size") or self.pfad(m) != r or not basis or basis.split("/")[0] not in WURZEL.values() or not str(self.pfad(n)).startswith(basis + "/"): continue
            o = "%s/Doppelt/%s/%s" % (WEG, self.heute, r.rpartition("/")[0]); zd = self.ordner(o); da = {c["name"].lower() for c in self.liste(o, True)}; s, x = os.path.splitext(m["name"]); name = m["name"]; q = 2
            while name.lower() in da: name = "%s_%d%s" % (s, q, x); q += 1
            plan[i] = {"t": jetzt(), "p": str(p["id"]), "g": eigen, "von": r}; self.stand_speichern()  # zuerst gemerkt: auch nach einem Abbruch ist klar, dass diese Kopie von hier verschoben wurde
            try: r2 = self.schieben(i, zd["id"], name, m.get("eTag"))  # nur genau diese Fassung
            except (Warten, RuntimeError):
                z = self.eintrag(i)  # Antwort verloren: nachsehen, ob es trotzdem geschehen ist
                if not z or not str(self.pfad(z)).startswith(o + "/"): plan.pop(i, None); raise
                r2 = "ok"; name = z["name"]
            if r2 == "ok": fertig(i, plan[i], o + "/" + name)
            plan.pop(i, None)
        for p, R in je.values(): self.meld.append(dict(id="dw-%s-%s" % (p["id"], self.lauf), t=jetzt(), quelle="app", geraet="github", titel="🧹 Doppelte aufgeräumt: " + str(p.get("name"))[:50], text=("%d Kopie(n) nach _zu_loeschen\\Doppelt verschoben, das Original liegt im Projektordner: " % len(R) + ", ".join(R))[:900], stufe="ok", link="#auftraege" if str(p.get("typ")) == "Kundenauftrag" else "#projekte", projekt=str(p["id"])))
    def sl_fremd(self, p):
        """Druckdateien und Modelle ausserhalb des Projektordners, die eindeutig zu diesem Projekt gehören."""
        ab = ms(str(p.get("erstellt") or "9999") + "T00:00:00+00:00") or 9e12
        return [dict(id=i, name=e[1], rel=e[1], von=r, size=e[2], hash=e[5], t=e[3], te=e[4]) for i, r, e in self.B if endung(e[1]) in (".3mf", ".stl", ".step", ".stp") and self.zg.get(i, ("", ""))[0] == str(p["id"]) and (self.zg[i][1] == "gewählt" or self.zg[i][1] == "name" and e[4] >= ab)]
    @staticmethod
    def sorte(r, n):
        e = endung(n)
        if n.lower().endswith(".gcode.3mf") or e in SLICE or e == ".3mf" and re.search(r"(^|/)(06_)?slices(/|$)", r, re.I): return "S"
        return "M" if e in NETZ + (".3mf",) else "K" if e in CAD else "B" if e in BILD else "D"
    def ablage(self):
        """Pro offenem Projekt: welche Dateien gibt es dazu und wo liegen sie? Felder ablage, ablage_z (Anzahl), ablage_doppelt."""
        B = self.B = self.bestand(); Z = self.zg = self.gehoert(B); IO = sorted(self.inv_ordner(B), key=len); D = {}; sek = lambda e: int(e[4] or e[3])
        for p, i, r, _ in self.doppelte(B, Z):
            D.setdefault(str(p["id"]), []).append({"i": i, "n": r.split("/")[-1], "o": r.rpartition("/")[0]})
        for p in self.projekte():
            if self.fertig(p) or p.get("archiviert"): continue
            pid = str(p["id"]); X = {}; H = {}; n = 0
            for eigen in (True, False):
                for i, r, e in B:
                    if Z.get(i, ("", ""))[0] != pid or (Z[i][1] == "eigen") != eigen: continue
                    n += 1; o = next((q for q in IO if r.startswith(q)), None)
                    if o:
                        k = o.rstrip("/"); name = k.split("/")[-1]; gl = next((x for q, x in X.items() if x.get("z") and q != k and norm(x["n"]) == norm(name)), None) if not eigen else None
                        if gl:
                            if k.rpartition("/")[0] not in gl.setdefault("d", []): gl["d"].append(k.rpartition("/")[0])
                            continue
                        x = X.setdefault(k, {"i": self.oid.get(k), "n": name, "o": k.rpartition("/")[0], "a": "K", "t": 0, "z": 0}); x["z"] += 1; x["t"] = max(x["t"], sek(e)); continue
                    h = (e[5], e[2]) if e[5] and e[2] else None; ort = r.rpartition("/")[0]
                    if h in H and h and not eigen:
                        if ort not in H[h].setdefault("d", []): H[h]["d"].append(ort)
                        continue
                    x = {"i": i, "n": e[1], "o": ort, "oi": e[0], "a": self.sorte(r, e[1]), "t": sek(e)}; X[r] = x
                    if h: H.setdefault(h, x)
            N = {}
            for x in X.values():
                if not x.get("z"): N.setdefault(x["n"].lower(), []).append(x)
            for l in N.values():
                if len(l) > 1: max(l, key=lambda x: x["t"])["nn"] = 1  # gleicher Name, anderer Inhalt: die neuere kennzeichnen
            L = sorted(X.values(), key=lambda x: ("MKSBD".index(x["a"]), x["n"].lower(), x["o"])); d = sorted(D.get(pid, []), key=lambda x: (x["o"], x["n"]))[:100]; f = {}
            if len(L) > 150:  # jede Art bleibt sichtbar, auch wenn es von einer sehr viele gibt
                fest = {id(x) for a in "MKSBD" for x in [x for x in L if x["a"] == a][:30]}; frei = 150 - len(fest); L = [x for x in L if id(x) in fest or (frei := frei - 1) >= 0]
            if L != (p.get("ablage") or []): f["ablage"] = L
            if n != (p.get("ablage_z") or 0): f["ablage_z"] = n
            if d != (p.get("ablage_doppelt") or []): f["ablage_doppelt"] = d
            if f: self.setze("projects", p, f)
    def neues(self):
        """Liste «Neu und geändert» über alle Ordner, danach das Verzeichnis festhalten (in dieser Reihenfolge: nach einem Abbruch kommt nichts doppelt und nichts fehlt)."""
        art = dict(self.ev); R = {}; IO = sorted(self.inv_ordner(self.B), key=len); verteilt = {str(l.get("projekt")) for l in self.prot if (l.get("t") or 0) > self.alt_t}
        for i, r, e in self.B:
            if i not in art or r.startswith((EIN + "/", ARCHIV + "/")): continue
            if e[1] == "Uebersicht_Druckteile.jpg" or r in (self.st.get("vb_stl") or []): continue  # selbst erzeugte Vorschau (vorschau.py): keine Meldung
            t = r.split("/"); io = next((q for q in IO if r.startswith(q)), None); pid = self.zg.get(i, (None, ""))[0]; b = next((self.basis(p) for p in self.projekte() if str(p["id"]) == pid and self.zg[i][1] == "eigen"), None)
            o = io.rstrip("/") if io else "/".join((b.split("/") + r[len(b) + 1:].split("/")[:1])[: len(b.split("/")) + (1 if "/" in r[len(b) + 1:] else 0)]) if b else "/".join(t[:2]) if len(t) > 2 else t[0]
            R.setdefault((o, pid), []).append((i, e))
        neu = []
        for (o, pid), F in sorted(R.items(), key=lambda q: str(q[0])):
            F.sort(key=lambda q: q[1][1].lower()); kn = hashlib.sha1("|".join(sorted(i + str(e[5] or e[4]) for i, e in F)).encode()).hexdigest()[:14]
            neu.append({"id": "nd-" + kn, "t": jetzt(), "o": o, "z": len(F), "neu": sum(1 for i, _ in F if art[i] == "neu"), "n": [e[1] for _, e in F[:6]], "p": pid, "w": [self.oid[o]] if "/" in o and o in self.oid else [i for i, _ in F[:40]]})
        if neu:
            self.anhaengen(NEUES, neu, 150); frei = [q for q in neu if not q["p"] and q["o"].split("/")[0] in (*WURZEL.values(), *LINKZIEL.values())]
            if frei: self.meld.append(dict(id="nf-" + frei[0]["id"], t=jetzt(), quelle="app", geraet="github", titel="Neue Dateien ohne Projekt", text=("; ".join("%s: %s%s" % (q["o"].replace("/", "\\"), ", ".join(q["n"][:3]), " und %d weitere" % (q["z"] - 3) if q["z"] > 3 else "") for q in frei))[:700] + ". Unter «Dateien» kannst du sie einem Projekt zuordnen.", stufe="warn", link="#dateien"))
            for p in self.projekte():
                q = [x for x in neu if x["p"] == str(p["id"])]
                if q and str(p["id"]) not in verteilt and not any(str(m.get("projekt")) == str(p["id"]) and str(m.get("id")).startswith("po-") and m["t"] >= self.t0 for m in self.meld): self.meld.append(dict(id="np-" + q[0]["id"], t=jetzt(), quelle="app", geraet="github", titel="📁 Neu im Projekt: " + str(p.get("name"))[:50], text=("; ".join("%s: %s%s" % (x["o"].split("/")[-1], ", ".join(x["n"][:3]), " und %d weitere" % (x["z"] - 3) if x["z"] > 3 else "") for x in q))[:700], stufe="ok", link="#auftraege" if str(p.get("typ")) == "Kundenauftrag" else "#projekte", projekt=str(p["id"])))
        if self.inv_neu: self.schreiben(INV, self.inv, self.im)
    def belege(self):
        """Liste aller PDF von Offerten und Rechnungen für den Hub: {i Kennung, r Pfad, t Datum}. Nur lesen, geschrieben wird nur bei einer Änderung."""
        L = sorted(({"i": i, "r": r, "t": e[3]} for i, e in self.E.items() if not e[6] and e[1].lower().endswith(".pdf") for r in [self.weg(i)] if r and r.startswith(BELEGORDNER) and not self.aus(r)), key=lambda q: q["r"])
        alt, m = self.lesen(BELEGE)
        if alt != L: self.schreiben(BELEGE, L, m)
    # ---- 3MF auswerten ----
    def sl_datei(self, f):
        """Platten einer Datei, einmal pro Fassung geladen."""
        h = str(f["hash"] or "%s-%s" % (f["size"], int(f["te"]))); C = self.st["sl"].setdefault("d", {}); c = C.get(f["id"]); D = {"id": f["id"], "n": f["name"], "h": h, "t": int(f["te"])}
        if not c or c.get("h") != h:
            c = {"h": h}
            if f["size"] > SL_MAX: c["f"] = "Datei zu gross zum Lesen"
            else:
                r = self.S.get("https://graph.microsoft.com/v1.0/me/drive/items/%s/content" % f["id"], timeout=180)
                if r.status_code != 200 or len(r.content) != f["size"]: raise Warten("3MF gerade nicht lesbar")
                try: c["p"] = sl_lesen(r.content)
                except ValueError as e: c["f"] = str(e)
            C[f["id"]] = c
        self.sl_da.add(f["id"]); return {**D, "p": c.get("p"), "f": c.get("f")}
    def slices_lesen(self):
        """Neue und geänderte Druckdateien in allen Projekt- und Auftragsordnern lesen und den Teilen zuordnen. Übernommen wird in hub_speichern bzw. in der App."""
        if not getattr(self, "E", None): return  # ohne Verzeichnis ist nicht sicher, welche Datei zu welchem Projekt gehört: nächster Lauf
        if not hasattr(self, "zg"): self.B = self.bestand(); self.zg = self.gehoert(self.B)
        self.st.setdefault("sl", {}); self.sl_da = set(); ganz = True
        for p in [p for p in self.projekte() if sl_offen(p, self.d)]:
            try:
                m = self.eintrag(p["ordner_id"]) if p.get("ordner_id") else None; rel = self.pfad(m) if m else None; F = []
                if rel and not rel.startswith(WEG): F = [f for f in self.dateien(rel) if self.zg.get(f["id"], (str(p["id"]), ""))[0] == str(p["id"])]  # von Hand einem anderen Projekt zugeordnet oder im Ordner eines anderen: gehört nicht hierher
                da = {f["id"] for f in F}; F += [f for f in self.sl_fremd(p) if f["id"] not in da]
                if any(f["name"].lower().endswith(".3mf") for f in F) or p.get("slices") or p.get("slices_unklar"): self.sl_projekt(p, F)
            except (Warten, self.g.Unklar) as e: ganz = False; self.warn.append(str(e))
        if ganz: self.st["sl"]["d"] = {k: v for k, v in self.st["sl"].get("d", {}).items() if k in self.sl_da}
    def sl_projekt(self, p, F):
        pl = {str(x["pl"].get("f")) for x in p["positionen"] if isinstance(x, dict) and isinstance(x.get("pl"), dict)}  # Druckplatten: ihre Datei ist schon verknüpft
        D = [self.sl_datei(f) for f in F if f["name"].lower().endswith(".3mf") and f["id"] not in pl]; E, U = sl_zuordnen([x.get("teil") for x in p["positionen"] if isinstance(x, dict)], D, p.get("sl_zu"))
        T = sl_namen(x.get("teil") for x in p["positionen"] if isinstance(x, dict)); O = {d["id"]: [o for q in d.get("p") or [] for o in q["obj"]] for d in D}
        for e in E:  # Modell nach dem Slicen nochmals geändert? Es zählt, was zum Teil passt, was wie die Druckdatei heisst und was als Objekt auf der Platte liegt
            k = sl_k(e["teil"]); nah = {sl_k(stamm(n)) for n in [e["n"]] + [o for o in O.get(e["id"], []) if sl_passt(o, T) <= {k}]}
            j = [f for f in F if endung(f["name"]) in (".stl", ".step", ".stp") and f["te"] > e["t"] + 60 and (k in sl_passt(f["name"], T) or not sl_passt(f["name"], T) and sl_k(stamm(f["name"])) in nah)]
            if j: j = max(j, key=lambda f: f["te"]); e["neuer"] = j["name"]; e["neuer_t"] = int(j["te"])
        f = {}; altU = {(u.get("id"), u.get("h")) for u in p.get("slices_unklar") or [] if isinstance(u, dict)}; altN = {(e.get("id"), e.get("neuer_t")) for e in p.get("slices") or [] if isinstance(e, dict) and e.get("neuer")}
        if E != (p.get("slices") or []): f["slices"] = E
        if U != (p.get("slices_unklar") or []): f["slices_unklar"] = U
        if not f: return
        self.setze("projects", p, f); r = sl_anwenden(p); name = str(p.get("name"))[:50]; kz = lambda *a: hashlib.sha1("|".join(str(x) for x in a).encode()).hexdigest()[:12]; z = lambda v: ("%.2f" % v).rstrip("0").rstrip(".")
        def melde(key, titel, text, stufe): self.meld.append(dict(id="sl-" + kz(p["id"], *key), t=jetzt(), quelle="app", geraet="github", titel=titel, text=text[:900], stufe=stufe, link="#projekte", projekt=str(p["id"])))
        h = [e["id"] + e["h"] for e in E]
        if r and r["aend"]: melde(["a"] + h, "📐 Neu gerechnet: " + name, "Aus der Druckdatei: " + ", ".join("%s Farbe %s → %s" % (t, a, n) if w == "farbe" else "%s %s%s %s" % (t, "%s → " % z(a) if a > 0 else "", z(n), "g" if w == "gramm" else "Min") for t, w, a, n in r["aend"]), "ok")
        if r and r["frage"]: melde(["f"] + h, "Druckdatei weicht ab: " + name, "; ".join("%s: Datei sagt %s" % (t, ", ".join(([z(q["g"]) + " g"] if "g" in q else []) + ([str(q["m"]) + " Min"] if "m" in q else []) + ([str(q["mat"])] if "mat" in q else []) + (["Farbe " + str(q["far"])] if "far" in q else []))) for t, q, _ in r["frage"]) + ". Im Projekt übernehmen oder deine Zahl behalten.", "warn")
        nu = [u for u in U if (u["id"], u["h"]) not in altU]
        if nu: melde(["u"] + [u["id"] + u["h"] for u in nu], "Druckdatei nicht zugeordnet: " + name, ", ".join("%s (%s)" % (u["n"], u["grund"]) for u in nu) + ". Im Projekt auswählen, sonst schaut Claude am Abend.", "warn")
        nn = [e for e in E if e.get("neuer") and (e["id"], e["neuer_t"]) not in altN]
        if nn: melde(["n"] + [e["id"] + str(e["neuer_t"]) for e in nn], "Modell geändert: " + name, ", ".join(e["neuer"] for e in nn) + " ist neuer als die Druckdatei. Bitte neu slicen, bis dahin bleiben die eingetragenen Werte.", "warn")
    def stand_speichern(self):
        self.st["meld"] = self.meld[-100:]; self.st["prot"] = self.prot[-1000:]
        for _ in range(4):
            try: self.schreiben(STAND, self.st, self.sm); self.sm = self.g.meta(STAND); return
            except RuntimeError as e:
                if str(e) != "geändert": raise
                d, self.sm = self.lesen(STAND)  # nur dieser Dienst schreibt den Stand: gemerkte Änderungen beider Läufe behalten
                da = {(u["c"], u["id"], u["t"]) for u in self.st["offen"]}; self.st["offen"] += [u for u in (d or {}).get("offen", []) if (u["c"], u["id"], u["t"]) not in da]
        raise Warten("Stand viermal gleichzeitig geändert")


def lauf(g, aktiv):
    """Vom Abgleich aufgerufen. Gibt einen kurzen Text fürs Protokoll zurück (leer = nichts zu tun). Darf den Abgleich nie stören."""
    try: return Verteiler(g, aktiv).laufen()
    except (Warten, g.Unklar) as e: return "Verteilen: wartet (%s)" % str(e)[:120]
    except RuntimeError as e: return "Verteilen: wartet (%s)" % ("Datei gleichzeitig geändert" if str(e) == "geändert" else "Speichern nicht möglich")
    except Exception as e: return "FEHLER Verteilen (%s)" % type(e).__name__

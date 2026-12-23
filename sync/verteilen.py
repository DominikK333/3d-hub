# Konstruktions-Hub – Projektordner und Verteilen (läuft im GitHub-Abgleich, ohne Claude und ohne Laptop)
# Eingaben im Hub (00_HUB/Eingaben) und Dateien in 00_EINGANG kommen in den Projektordner:
#   11_Projekte/<Name>/ bzw. 02_Kundenauftraege/<Name>/ mit Eingaben/{01_Input,02_Konzept,03_Modell}, Konstruktionen, Modelle, Slices
# In 04_Konstruktionen, 05_Modelle und 06_Slices steht nur eine Verknüpfung (.url) auf den Projektordner.
# Regeln: nie löschen, nie überschreiben, nie raten, Inventor-Ordner immer ganz, alles protokolliert und zurücknehmbar.
# Schreibt NIE Namen oder Daten ins öffentliche Log von GitHub.
import re, json, time, hashlib, io, os, tempfile, unicodedata, urllib.parse, zipfile
from datetime import datetime, timezone

STAND = "00_HUB/System/verteilen.json"; PROTOKOLL = "00_HUB/System/verteil_log.json"; MELD = "00_HUB/System/mitteilungen/github.json"
EIN = "00_EINGANG"; HUBEIN = "00_HUB/Eingaben"; WEG = "_zu_loeschen"
WURZEL = {"projekt": "11_Projekte", "kunde": "02_Kundenauftraege"}; ARCHIV = "99_Archiv"
UNTER = ("Eingaben", "Konstruktionen", "Modelle", "Slices"); EUNTER = ("01_Input", "02_Konzept", "03_Modell")
LINKZIEL = {"Konstruktionen": "04_Konstruktionen", "Modelle": "05_Modelle", "Slices": "06_Slices"}
INVENTOR = (".ipt", ".iam", ".idw", ".ipn", ".ipj", ".ide"); CAD = INVENTOR + (".step", ".stp", ".dwg", ".dxf", ".f3d", ".f3z", ".sldprt", ".sldasm", ".slddrw", ".sat", ".igs", ".iges", ".scad", ".fcstd")
NETZ = (".stl", ".obj", ".ply", ".amf", ".glb", ".gltf", ".off"); SLICE = (".gcode", ".bgcode"); LISTE = (".xlsx", ".xls", ".csv", ".pdf", ".docx", ".doc", ".txt", ".md", ".url")
BILD = (".png", ".jpg", ".jpeg", ".webp", ".heic", ".gif", ".bmp"); TON = (".m4a", ".mp3", ".wav", ".ogg", ".webm", ".aac")
ZUSTAND = ("offen", "grund", "seit", "vorschlag", "namen", "ids", "ordner", "gruppe", "laeuft", "fertig", "ziel", "lauf", "anzahl", "zurueck"); VORSCHLAG = ("art", "name", "kunde", "projekt_id")
LISTEN = ("dateien", "modelle", "konzept", "slices")  # Dateilisten einer Eingabe, deren Pfade mitziehen
RUHE = 5 * 60; MAXDATEIEN = 400; UNBENANNT = re.compile(r"^(neuer ordner|new folder|unbenannt\w*|untitled\w*|ordner|temp|tmp|test|diverses|sonstiges|[\W\d_]*)(\s*[-(]?\s*(kopie|copy|\d+)\)?)*$", re.I)


class Warten(Exception):
    """Noch nicht sicher (z. B. Datei wird gerade hochgeladen oder OneDrive antwortet nicht): nächster Lauf."""


def jetzt(): return int(time.time() * 1000)
def endung(n): return os.path.splitext(str(n).lower())[1]
def norm(s): return re.sub(r"\s+", " ", re.sub(r"[_\-–—.,;:]+", " ", unicodedata.normalize("NFC", str(s or "")))).strip().lower().replace("ß", "ss")
def ordnername(s, n=60):
    s = str(s or "")
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("Ä", "Ae"), ("Ö", "Oe"), ("Ü", "Ue"), ("ß", "ss"), ("'", ""), ("’", "")): s = unicodedata.normalize("NFC", s).replace(a, b)
    s = unicodedata.normalize("NFD", s); s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")[:n].strip("_") or "Ohne_Name"
def stamm(n):
    """Grundname ohne Endung und Versionszusatz: «Halter_v2 (1).stl» und «Halter.step» gehören zusammen."""
    s = re.sub(r"\.gcode\.3mf$", "", str(n), flags=re.I); s = os.path.splitext(s)[0] if endung(s) else s
    for _ in range(3): s = re.sub(r"([\s_\-]*(v|ver|version|rev)\s*\d+(\.\d+)*|\s*\(\d+\)|[\s_\-]+kopie|[\s_\-]+copy)$", "", s, flags=re.I)
    return s.strip(" _-") or str(n)
def ueberfluessig(n): return n.startswith(("~$", ".")) or n.lower() in ("desktop.ini", "thumbs.db", "so_gehts.txt", "liesmich.txt") or endung(n) in (".tmp", ".partial", ".crdownload", ".lck", ".lock")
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
    def schieben(self, iid, ziel_id, name):
        """'ok', 'besetzt' (Name am Ziel vorhanden) oder 'fehlt'. Überschreibt nie."""
        r = self.S.patch("https://graph.microsoft.com/v1.0/me/drive/items/" + iid, json={"parentReference": {"id": ziel_id}, "name": name, "@microsoft.graph.conflictBehavior": "fail"}, timeout=60)
        if r.status_code == 200: return "ok"
        if r.status_code == 409: return "besetzt"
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
        self.g.put(rel, f, m.get("eTag") if m else None, neu=not m)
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
        for k, v in u["f"].items():
            alt = ft.get(k) or (0 if k not in r else 0)
            if (alt or 0) >= u["t"] or r.get(k) == v: continue
            r[k] = json.loads(json.dumps(v)); ft[k] = u["t"]; z = True
        if z: r["_ft"] = ft; r["geaendert"] = max(int(r.get("geaendert") or 0), u["t"])
        return z
    def setze(self, c, r, felder, neu=False):
        if isinstance(felder.get("verteilen"), dict):  # die Datenbank des Hubs führt Unterfelder zusammen: was nicht mehr gilt, muss ausdrücklich leer sein
            v = felder["verteilen"]; v = {**{k: None for k in ZUSTAND}, **v}; vs = v.get("vorschlag")
            felder = {**felder, "verteilen": {**v, "vorschlag": {**{k: None for k in VORSCHLAG}, **(vs if isinstance(vs, dict) else {})}}}
        t = max(jetzt(), self.t0, max([int(v) for v in (r.get("_ft") or {}).values() if isinstance(v, (int, float))] + [0]) + 1); u = {"c": c, "id": str(r["id"]), "t": t, "f": felder, **({"neu": True} if neu else {})}
        self.st["offen"].append(json.loads(json.dumps(u))); self.anwenden(self.d, u)
    def hub_speichern(self):
        """Gemerkte Änderungen in hub-daten.json übernehmen. Läuft die Windows-App, holt sie sich die Änderungen selbst (sonst entstehen Konfliktkopien)."""
        if self.aktiv or not self.st["offen"]: return
        for _ in range(4):
            d, m = self.lesen("00_HUB/hub-daten.json")
            if not isinstance(d, dict) or not isinstance(d.get("projects"), list): raise Warten("Hub-Daten unvollständig")
            if not [1 for u in self.st["offen"] if self.anwenden(d, u)]: return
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
            else: out.append(dict(id=c["id"], name=c["name"], rel=vor + c["name"], von=rel + "/" + c["name"], size=c.get("size") or 0, hash=((c.get("file") or {}).get("hashes") or {}).get("quickXorHash"), t=max([x for x in (ms(c.get("createdDateTime")), ms(c.get("lastModifiedDateTime"))) if x] or [0])))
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
        return "Konstruktionen" if e in CAD else "Modelle" if e in NETZ else "Eingaben/01_Input"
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
            ops.append(dict(id=m["id"], art="ordner", von=rel, fach="Konstruktionen", unter="", name=m["name"], innen=[f["von"] for f in F if f["von"].startswith(rel + "/")]))
            if not ganz: return ops
        for f in F:
            if ganz and f["rel"].startswith(ganz + "/"): continue
            teile = f["rel"].split("/")[:-1] if ist_ordner else []
            if hub and teile and teile[0] in EUNTER:
                if teile[0] != "01_Input": fa = "Eingaben/" + teile[0]
                else: fa = self.fach(f)
                teile = teile[1:]
            elif hub and teile and teile[0] == "04_Slicer": fa = "Slices" if endung(f["name"]) in SLICE + (".3mf",) else self.fach(f); teile = teile[1:]
            else: fa = self.fach(f)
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
        voll = {c["name"].lower() for c in self.liste(rel, True) if (c.get("folder") or {}).get("childCount")}
        for fach, oben in LINKZIEL.items():
            if fach.lower() not in voll: continue
            ziel = oben + "/" + rel.split("/")[-1] + ".url"; url = "file:///" + urllib.parse.quote((self.lokal + "/" + rel + "/" + fach).replace("\\", "/"), safe="/:")
            if self.st["links"].get(ziel) == url: continue
            m = self.da(ziel); f = tempfile.mktemp(); open(f, "w", encoding="ascii", newline="").write("[InternetShortcut]\r\nURL=%s\r\n" % url)
            try:
                if m and (ziel not in self.st["links"] or not self.link_eigen(m, self.st["links"][ziel])): self.st["links"].pop(ziel, None); continue
            except Warten: continue  # nächster Lauf; stammt nicht von hier oder wurde von Hand geändert: nie überschreiben
            if not self.da(oben): continue
            try: self.g.put(ziel, f, m.get("eTag") if m else None, neu=not m); self.st["links"][ziel] = url
            except RuntimeError: pass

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
    def projekt_fuer(self, x, w):
        P = self.projekte(); w = w or {}
        for pid in (w.get("projekt_id"), x.get("projekt_id")):
            p = next((q for q in P if pid and str(q["id"]) == str(pid)), None)
            if p and pid != w.get("projekt_id") and w.get("art") in ("projekt", "kunde") and not w.get("beide") and ((str(p.get("typ")) == "Kundenauftrag") != (x.get("ziel") == "kunde") or x.get("ziel") == "kunde" and norm(p.get("kunde")) != norm(x.get("kunde"))): continue  # neu gewählt: die frühere Zuordnung passt nicht mehr dazu
            if p: return p
        kunde = str(x.get("kunde") or "").strip() if x.get("ziel") == "kunde" else ""
        gl = [q for q in P if norm(q.get("name")) == norm(x.get("titel")) and not self.fertig(q) and norm(q.get("kunde")) == norm(kunde) and (str(q.get("typ")) == "Kundenauftrag") == bool(kunde)]
        if len(gl) == 1: return gl[0]
        pid = "pr-" + str(x["id"])
        if any(isinstance(q, dict) and str(q.get("id")) == pid for q in self.d.get("projects") or []): pid += "-" + str(self.t0)[-6:]  # früher gelöscht: neue Nummer
        try: anz = max(1, int(round(float(x.get("anzahl") or 1))))
        except Exception: anz = 1
        f = {"name": x.get("titel"), "typ": "Kundenauftrag" if kunde else "Eigenes", **({"kunde": kunde} if kunde else {}), **({"frist": x["frist"]} if x.get("frist") else {}), "status": "geplant", "erstellt": self.heute, "eingabe_id": x["id"],
             "positionen": [{"teil": x.get("titel"), "material": x.get("material") or "PLA", "farbe": x.get("farbe") or "", "gramm": 0, "anzahl": anz, "gedruckt": 0, "filament": "auto"}]}
        p = {"id": pid}; self.setze("projects", p, f, neu=True); return next(q for q in self.projekte() if str(q["id"]) == pid)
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
        if fehlt: f["dateien"] = ((f.get("dateien") or x.get("dateien") or []) + [{"name": z.rpartition("/")[2], "pfad": z, **kenn[a]} for a, z in fehlt])[:80]
        v = dict(alt); v.update(fertig=jetzt(), ziel=basis, lauf=self.lauf, anzahl=n)
        f["verteilen"] = v; f["verlauf"] = (x.get("verlauf") or [])[-40:] + [{"t": jetzt(), "text": "%d Datei(en) in den Projektordner verteilt" % len(neu_pfad)}]
        self.setze("inputs", x, f); self.verknuepfen(p, basis); self.zahl["verteilt"] += 1; self.zahl["dateien"] += len(neu_pfad)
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
             "dateien": [e(q) for q in F][:80], "modelle": [e(q) for q in mod if endung(q["name"]) not in INVENTOR][:40], "verlauf": [{"t": jetzt(), "text": "Aus 00_EINGANG übernommen"}], "verteilen": v}
        if any(endung(q["name"]) in LISTE + TON for q in F): f["auftrag_claude"] = {"schritt": "auswerten", "t": jetzt()}  # Listen, Links und Notizen liest Claude beim nächsten Check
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
            if v.get("offen") and not (w and (w.get("t") or 0) > (v.get("seit") or 0)): continue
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
        finally:  # was schon geschehen ist, wird in jedem Fall festgehalten
            self.st["t"] = jetzt(); self.stand_speichern(); fehl = None  # enthält auch noch nicht geschriebene Meldungen und Protokollzeilen: nach einem Abbruch holt der nächste Lauf alles nach
            for schritt in (lambda: self.anhaengen(PROTOKOLL, self.prot, 5000), self.hub_speichern, lambda: self.anhaengen(MELD, self.meld, 200)):
                try: schritt()
                except Exception as e: fehl = fehl or e
            if fehl: raise fehl
        z = self.zahl; self.warn = sorted(set(self.warn))
        T = (["%d Eingabe(n) mit %d Datei(en) abgelegt" % (z["verteilt"], z["dateien"])] if z["verteilt"] else []) + (["%d neue Frage(n) im Tab Eingabe" % z["offen"]] if z["offen"] else []) + (["wartet: " + ", ".join(self.warn)[:200]] if self.warn else [])
        return "Verteilen: " + ", ".join(T) if T else ""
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

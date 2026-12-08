#!/usr/bin/env python3
# tote_prozeduren.py - findet VB6-Prozeduren, die in keinem Projekt erreichbar sind, und schliesst sie
# auf Wunsch mit "#If ueberfluessig Then ... #End If" aus.
#
# Aufruf (auf linux1):
#   python3 tote_prozeduren.py [--wurzel /DATA] [--aendern] [--debug NAME,...] ZIEL...
#   ZIEL = VB6-Dateien (.bas/.cls/.frm/.ctl) oder Verzeichnisse (nur deren direkte Dateien), deren
#          tote Prozeduren gemeldet bzw. (mit --aendern) ausgeschlossen werden sollen.
#   Beispiele:
#     python3 tote_prozeduren.py Dateilesen                      # nur melden
#     python3 tote_prozeduren.py --aendern .                     # die gemeinsamen ..\-Module
#
# Vorgehen:
#   - alle *.vbp unter --wurzel (ohne Papierkorb) einlesen; Pfade relativ zur .vbp, U:\ P:\ V:\ werden
#     auf /DATA abgebildet, Gross-/Kleinschreibung egal (wie unter Windows)
#   - je Projekt die Mitglieder (Module, Formulare, Klassen, UserControls, Designer) zerlegen,
#     #If/#ElseIf/#Else mit den Konstanten aus CondComp der .vbp und #Const auswerten
#   - Wurzeln: Ereignisprozeduren vorhandener Steuerelemente/Menues (Name_Ereignis), Form_/MDIForm_/
#     UserControl_/Class_..., WithEvents-Variablen, Implements, Sub Main, Prozeduren in Designern,
#     oeffentliche Prozeduren oeffentlicher Klassen in ActiveX-Projekten, Bezuege auf Modulebene,
#     Prozeduren fuers Direktfenster (s. obDebug), Standardelemente/NewEnum (VB_UserMemId)
#   - Kante A -> B, wenn im Rumpf von A der Name B als Bezeichner oder als ganze Zeichenkette vorkommt
#     (konservativ: gleichnamige Variablen halten B ebenfalls am Leben); Aufrufe in einem gerade
#     abgeschalteten #If-Zweig (z.B. #If turbomed) zaehlen mit (abgeschaltet ist nicht ueberfluessig),
#     ausser die Bedingung ist hart aus (#If False, #If 0, #If ueberfluessig)
#   - tot ist eine Prozedur einer Zieldatei, wenn sie in keinem Projekt erreichbar ist, das die Datei enthaelt
#   Nicht geaendert werden: typen.bas (von MacheTypen erzeugt) und die Dateien in OHNE.
#
# 8.12.26: neu (zuerst fuer Dateilesen, dann fuer die gemeinsamen Module in U:\Programmierung)

import os, re, sys, collections, argparse

DRV = {"u:": "/DATA/eigene Dateien", "p:": "/DATA/Patientendokumente", "v:": "/DATA/down"}
OHNE = {"typen.bas",       # von MacheTypen (Haupt.bas) erzeugt
        "laborregel.bas",  # Dateilesen: Laborregel-Engine Phase 1, vorbereitet, noch nicht angeschlossen
        # fremde Bibliotheksklassen bleiben vollstaendig (spaetere Nutzung anderer Methoden)
        "cregistry.cls", "cstring.cls", "cshelllink.cls", "cdibsection.cls", "clsresolve.cls", "systemenvironment.cls"}
# Namen von Prozeduren, die zum Aufruf im Direktfenster gedacht sind, ohne dass Name/Kommentar das verraten
DEBUGNAMEN = {"tha12", "thtest", "testzwi", "testwm", "pttest", "zqtest", "testeb", "zeigmosystem",
              "testmokateintraege", "testmemozerlegen", "testzaehlebetroffene", "testdmpreihenachimport",
              "diagtest", "diagregelnneuladen", "gethatest", "rrpruef", "testvergleichet", "testlab", "testhl",
              "testload", "liste_43", "richtha", "allekassenspeichern", "test_fdübertrag", "testthap"}
MARKE = "#If ueberfluessig Then ' 8.12.26: wird weder von einem Menue noch von einer anderen Prozedur aufgerufen"
MARKE_ENDE = "#End If ' ueberfluessig"

PROC = re.compile(r"^\s*(?:(Public|Private|Friend|Global)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([^\s(]+)", re.I)
ENDP = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.I)
IDENT = re.compile(r"[A-Za-z_\xc0-\xff][\w\xc0-\xff]*")
_ls = {}


def ci(path):
    """Pfad ohne Ruecksicht auf Gross-/Kleinschreibung aufloesen (None, wenn nicht vorhanden)"""
    if os.path.exists(path):
        return path
    cur = "/"
    for p in path.split("/"):
        if p in ("", "."):
            continue
        if p == "..":
            cur = os.path.dirname(cur) or "/"
            continue
        try:
            ents = _ls.setdefault(cur, os.listdir(cur))
        except OSError:
            return None
        m = [e for e in ents if e.lower() == p.lower()]
        if not m:
            return None
        cur = os.path.join(cur, m[0])
    return cur


def lies_vbp(vbp):
    d = os.path.dirname(vbp)
    mitgl, const, typ, startup = [], {}, "Exe", ""
    for l in open(vbp, "rb").read().decode("latin-1").splitlines():
        m = re.match(r"(Module|Form|Class|UserControl|Designer|PropertyPage|UserDocument)=(.*)$", l)
        if m:
            p = m.group(2).strip()
            if m.group(1) in ("Module", "Class") and ";" in p:
                p = p.split(";", 1)[1].strip()
            p = p.replace("\\", "/")
            if re.match(r"^[a-zA-Z]:", p):
                if p[:2].lower() not in DRV:
                    continue
                p = DRV[p[:2].lower()] + p[2:]
            else:
                p = os.path.normpath(os.path.join(d, p))
            r = ci(p)
            if r:
                mitgl.append((m.group(1), os.path.realpath(r)))
            continue
        m = re.match(r'CondComp="(.*)"', l)
        if m:
            for teil in m.group(1).split(":"):
                if "=" in teil:
                    k, v = teil.split("=", 1)
                    try:
                        const[k.strip().lower()] = int(v.strip())
                    except ValueError:
                        pass
        m = re.match(r"Type=(\w+)", l)
        if m:
            typ = m.group(1)
        m = re.match(r'Startup="(.*)"', l)
        if m:
            startup = m.group(1)
    return mitgl, const, typ, startup


def strip(line):
    """Code ohne Kommentar und ohne Zeichenketteninhalt; dazu die Zeichenketten"""
    out, strs, i, n = [], [], 0, len(line)
    while i < n:
        c = line[i]
        if c == '"':
            j, s = i + 1, []
            while j < n:
                if line[j] == '"':
                    if j + 1 < n and line[j + 1] == '"':
                        s.append('"'); j += 2; continue
                    break
                s.append(line[j]); j += 1
            strs.append("".join(s)); out.append(' "" '); i = j + 1
            continue
        if c == "'":
            break
        out.append(c); i += 1
    code = "".join(out)
    if re.match(r"^\s*Rem\b", code, re.I):
        return "", strs
    return code, strs


def evalcond(expr, const):
    e = expr.split("'")[0].strip()
    e = re.sub(r"\bThen\s*$", "", e, flags=re.I)

    def rep(m):
        w = m.group(0).lower()
        if w in ("and", "or", "not"):
            return " " + w + " "
        if w == "true":
            return "(-1)"
        if w == "false":
            return "0"
        return str(const.get(w, 0))
    e = re.sub(r"[A-Za-z_\xc0-\xff][\w\xc0-\xff]*", rep, e)
    e = e.replace("<>", "!=").replace("=", "==").replace("!==", "!=").replace("<==", "<=").replace(">==", ">=")
    try:
        return bool(eval(e, {"__builtins__": {}}))
    except Exception:
        return True


def hart(expr):
    """#If-Bedingung, die immer aus ist (False, 0, ueberfluessig): Code darin zaehlt nicht"""
    e = re.sub(r"\bThen\s*$", "", expr.split("'")[0].strip(), flags=re.I).strip().lower()
    return e in ("false", "0", "ueberfluessig", "not true")


_zeilen = {}


def zeilen(path):
    if path not in _zeilen:
        raw = open(path, "rb").read().decode("latin-1")
        _zeilen[path] = raw.split("\r\n") if "\r\n" in raw else raw.split("\n")
    return _zeilen[path]


_zerlegt = {}


def zerlege(kind, path, const0):
    key = (path, tuple(sorted(const0.items())))
    if key in _zerlegt:
        return _zerlegt[key]
    const = dict(const0)
    lines = zeilen(path)
    ctrls, vbname, exposed = set(), "", False
    i0 = 0
    for i, l in enumerate(lines):
        m = re.match(r'Attribute VB_Name = "(.*)"', l)
        if m:
            vbname = m.group(1)
        if re.match(r"Attribute VB_Exposed = True", l):
            exposed = True
        if kind in ("Form", "UserControl", "PropertyPage", "UserDocument", "Designer") and not i0:
            m = re.match(r"\s*Begin\s+\S+\s+(\S+)", l)
            if m:
                ctrls.add(m.group(1).lower())
        if l.startswith("Attribute VB_"):
            i0 = i + 1
        elif i0 and l.strip() and not l.startswith("Attribute"):
            break
    procs, modrefs, withevents, implements = [], set(), set(), set()
    stack, blk, active, cur = [], 0, True, None
    i = i0
    while i < len(lines):
        l = lines[i]; s = l.strip(); ls = s.lower()
        if ls.startswith("#if "):
            c = evalcond(s[3:], const); blk += 1
            stack.append([active and c, c, active, blk, hart(s[3:])]); active = active and c
            i += 1; continue
        if ls.startswith("#elseif "):
            st = stack[-1]; c = (not st[1]) and evalcond(s[7:], const); st[4] = hart(s[7:])
            st[1] = st[1] or c; st[0] = st[2] and c; active = st[0]; blk += 1; st[3] = blk
            i += 1; continue
        if ls.startswith("#else"):
            st = stack[-1]; st[0] = st[2] and not st[1]; st[1] = True; st[4] = False; active = st[0]; blk += 1; st[3] = blk
            i += 1; continue
        if ls.startswith("#end if"):
            if stack:
                active = stack.pop()[2]
            i += 1; continue
        if ls.startswith("#const"):
            m = re.match(r"#const\s+(\w+)\s*=\s*(.*)", s, re.I)
            if m and active:
                const[m.group(1).lower()] = -1 if evalcond(m.group(2), const) else 0
            i += 1; continue
        j, full = i, l
        while re.search(r"(^|\s)_\s*$", strip(full)[0]) and j + 1 < len(lines):
            full = re.sub(r"_\s*$", "", full.rstrip()) + " " + lines[j + 1]; j += 1
        code, strs = strip(full)
        if not active:
            # abgeschalteter, aber abschaltbarer Zweig (#If turbomed o.ae.): Aufrufe zaehlen mit
            if not any(x[4] for x in stack if not x[0]):
                ids = set(t.lower() for t in IDENT.findall(code))
                if cur is not None:
                    cur["refs"].update(ids)
                else:
                    modrefs.update(ids)
            i = j + 1; continue
        sig = tuple(x[3] for x in stack)
        m = PROC.match(code)
        if m and not re.match(r"^\s*(Public\s+|Private\s+)?Declare\b", code, re.I):
            cur = dict(file=path, kind=kind, name=m.group(3).rstrip("$%&!#@"), scope=(m.group(1) or "").lower(),
                       start=i, sig=sig, refs=set(), strs=[])
        elif ENDP.match(code) and cur is not None:
            cur["end"] = j; cur["ok"] = (cur["sig"] == sig); procs.append(cur); cur = None
        elif cur is not None:
            cur["refs"].update(t.lower() for t in IDENT.findall(code)); cur["strs"].extend(strs)
        else:
            m = re.search(r"\bWithEvents\s+(\w+)", code, re.I)
            if m:
                withevents.add(m.group(1).lower())
            m = re.match(r"\s*Implements\s+(\w+)", code, re.I)
            if m:
                implements.add(m.group(1).lower())
            modrefs.update(t.lower() for t in IDENT.findall(code))
        i = j + 1
    res = dict(kind=kind, vbname=vbname, ctrls=ctrls, procs=procs, modrefs=modrefs,
               withevents=withevents, implements=implements, exposed=exposed)
    _zerlegt[key] = res
    return res


def kopf(p, n=6):
    L = zeilen(p["file"]); k = p["start"] - 1; com = []
    while k >= 0 and L[k].lstrip().startswith("'") and len(com) < n:
        com.append(L[k].strip().lower()); k -= 1
    return com


def obDebug(p):
    n = p["name"].lower()
    if n in DEBUGNAMEN or "test" in n:
        return True
    for c in kopf(p):
        if re.search(r"direktfenster|direktbereich|testfenster|^'\s*test\b", c):
            return True
    body = "\n".join(zeilen(p["file"])[p["start"]:p["end"] + 1]).lower()
    return "progstart" in body and p["kind"] == "Module"


def obAttribut(p):
    """Standardelement / For-Each-Aufzaehler (Attribute X.VB_UserMemId) wird implizit aufgerufen"""
    return any("vb_usermemid" in l.lower() for l in zeilen(p["file"])[p["start"]:p["end"] + 1])


def erreichbar(vbp):
    mitgl, const, typ, startup = lies_vbp(vbp)
    mods = [zerlege(k, f, const) for k, f in mitgl if f.lower().endswith((".bas", ".cls", ".frm", ".ctl", ".dsr", ".pag", ".dob"))]
    procs = [p for m in mods for p in m["procs"]]
    byname = collections.defaultdict(list)
    for k, p in enumerate(procs):
        byname[p["name"].lower()].append(k)
    roots = set()
    for k, p in enumerate(procs):
        m = next(x for x in mods if p in x["procs"])
        n = p["name"].lower(); pre2 = n.split("_", 1)[0]; pre = n.rsplit("_", 1)[0] if "_" in n else ""
        if (n == "main" and p["kind"] == "Module") or p["kind"] == "Designer" \
           or ("_" in n and p["kind"] in ("Form", "UserControl", "PropertyPage", "UserDocument")
               and (pre in m["ctrls"] or pre2 in m["ctrls"] or pre2 in ("form", "mdiform", "usercontrol", "propertypage", "userdocument"))) \
           or (p["kind"] == "Class" and pre2 == "class") \
           or (pre2 in m["withevents"] or pre in m["withevents"]) or pre2 in m["implements"] \
           or (typ != "Exe" and m["exposed"] and p["scope"] != "private") \
           or obDebug(p) or obAttribut(p):
            roots.add(k)
    for m in mods:
        for t in m["modrefs"]:
            roots.update(byname.get(t, ()))
    reach, todo = set(roots), list(roots)
    while todo:
        p = procs[todo.pop()]
        ns = set(p["refs"]) | {s.strip().lower() for s in p["strs"]}
        for t in ns:
            for y in byname.get(t, ()):
                if y not in reach:
                    reach.add(y); todo.append(y)
    return mitgl, procs, {(procs[k]["file"], procs[k]["start"]) for k in reach}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--wurzel", default="/DATA")
    ap.add_argument("--aendern", action="store_true")
    ap.add_argument("--debug", default="", help="weitere Direktfenster-Prozeduren, durch Komma getrennt")
    ap.add_argument("ziel", nargs="+")
    a = ap.parse_args()
    DEBUGNAMEN.update(x.strip().lower() for x in a.debug.split(",") if x.strip())
    ziele = set()
    for z in a.ziel:
        z = os.path.realpath(z)
        if os.path.isdir(z):
            ziele.update(os.path.join(z, f) for f in os.listdir(z) if f.lower().endswith((".bas", ".cls", ".frm", ".ctl")))
        else:
            ziele.add(z)
    ziele = {z for z in ziele if os.path.basename(z).lower() not in OHNE}
    vbps = []
    for d, dirs, files in os.walk(a.wurzel):
        if "/Papierkorb" in d or "/.git" in d:
            dirs[:] = []; continue
        vbps += [os.path.join(d, f) for f in files if f.lower().endswith(".vbp")]
    lebend, alle, nutzer = set(), {}, collections.defaultdict(list)
    for v in sorted(vbps):
        try:
            mitgl, procs, reach = erreichbar(v)
        except Exception as e:
            print("Fehler bei", v, e, file=sys.stderr); continue
        if not any(f in ziele for k, f in mitgl):
            continue
        for k, f in mitgl:
            if f in ziele:
                nutzer[f].append(v)
        lebend |= reach
        for p in procs:
            if p["file"] in ziele:
                alle.setdefault((p["file"], p["start"]), p)
    tot = [p for key, p in alle.items() if key not in lebend and p["ok"]]
    byf = collections.defaultdict(list)
    for p in tot:
        byf[p["file"]].append(p)
    print(f"{len(ziele)} Zieldateien, {len(alle)} Prozeduren, tot: {len(tot)}", file=sys.stderr)
    for f in sorted(byf):
        print(f"{os.path.relpath(f)} ({len(nutzer[f])} Projekte): " + ", ".join(p["name"] for p in sorted(byf[f], key=lambda p: p["start"])))
    if not a.aendern:
        return
    for f, ps in byf.items():
        L = list(zeilen(f))
        for p in sorted(ps, key=lambda p: -p["start"]):
            assert ENDP.match(L[p["end"]]), (f, p["name"])
            L.insert(p["end"] + 1, MARKE_ENDE)
            L.insert(p["start"], MARKE)
        raw = open(f, "rb").read()
        nl = "\r\n" if b"\r\n" in raw else "\n"
        open(f, "wb").write(nl.join(L).encode("latin-1"))
    print(f"{len(tot)} Prozeduren in {len(byf)} Dateien ausgeschlossen", file=sys.stderr)


if __name__ == "__main__":
    main()

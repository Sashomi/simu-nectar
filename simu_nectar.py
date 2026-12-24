"""Simulateur de vol pour NECTAR-MC : télémesure, télécommandes et accusés, à partir d'un StabTraj.

Un seul fichier, Python 3.9 ou plus, rien à installer.

    python simu_nectar.py                         ouvre l'application dans le navigateur
    python simu_nectar.py vol.xlsx FX99.json      l'ouvre avec ce StabTraj et ce fichier mission
    python simu_nectar.py --modele bietage-cansat ensemble.xlsx etage1.xlsx etage2.xlsx
                                                  bi-étage et CanSat largué, trois engins en même temps
    python simu_nectar.py vol.xlsx FX99.json --direct --serie COM11
                                                  émet tout de suite, décolle après l'attente sur rampe
    python simu_nectar.py vol.xlsx FX99.json --fichier vol.jsonl
                                                  écrit un rejeu à charger dans un routeur Fichier

Formats suivis, d'après la documentation de NECTAR-MC : trame TM (FRAME_FORMAT), télécommande NECTAR-TC-1
(TELECOMMAND_FORMAT), accusé sur l'APID 0 (ACK_FORMAT), fichier mission schema_version 2.
"""
import argparse, ast, asyncio, base64, copy, csv, glob, hashlib, heapq, io, json, math, os, queue, random, re, struct, sys, threading, time, webbrowser, zipfile, zlib
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime, timezone

VERSION = '4.1'
G0 = 9.81                       # valeur de StabTraj
TYPES = ('FX', 'MF', 'BALLOON', 'OTHER')
PHASES = ('Initialisation', 'Sur rampe', 'Propulsion', 'Montée', 'Descente balistique', 'Sous parachute', 'Au sol', 'Propulsion étage 2', 'À bord')
PAS = 0.01                      # pas de reconstitution du mouvement, en secondes


class Erreur(Exception):
    """Problème à dire tel quel à l'utilisateur."""


# ======================================================================= Trames
_CRC = []
for _i in range(256):
    _c = _i << 8
    for _ in range(8):
        _c = ((_c << 1) ^ 0x1021 if _c & 0x8000 else _c << 1) & 0xFFFF
    _CRC.append(_c)


def crc16(octets):
    c = 0xFFFF
    for b in octets:
        c = (c << 8 & 0xFFFF) ^ _CRC[c >> 8 ^ b]
    return c


def ssid(mission):
    m = re.fullmatch(r'\s*(FX|MF|BALLOON|OTHER)[-_ ]?0*(\d+)\s*', str(mission).upper())
    if not m or int(m[2]) > 255:
        raise Erreur(f"Mission « {mission} » refusée. Il faut FX, MF, BALLOON ou OTHER suivi d'un numéro de 0 à 255, par exemple FX99.")
    return TYPES.index(m[1]) << 8 | int(m[2])


def trame(mot, donnees, rssi=None, snr=None):
    """Trame TM. Avec RSSI et SNR, celle que renvoie la station sol (GS_flags = 3)."""
    station = rssi is not None
    t = struct.pack('<BHBB', 0xEB, mot, 3 if station else 0, len(donnees)) + donnees
    if station:                 # SNR par pas de 0,25 dB
        t += struct.pack('<bb', max(-128, min(127, round(rssi))), max(-128, min(127, round(snr * 4))))
    return t + struct.pack('<H', crc16(t))


# ===================================================================== StabTraj
_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


class Classeur:
    """Lecture des valeurs enregistrées d'un .xlsx, sans bibliothèque."""

    def __init__(self, octets):
        if octets[:4] == b'\xd0\xcf\x11\xe0':
            raise Erreur("C'est un ancien fichier .xls. Ouvrez-le dans Excel ou LibreOffice et enregistrez-le en .xlsx.")
        try:
            self.z = zipfile.ZipFile(io.BytesIO(octets))
            w = ET.fromstring(self.z.read('xl/workbook.xml')); r = ET.fromstring(self.z.read('xl/_rels/workbook.xml.rels'))
        except (zipfile.BadZipFile, KeyError, ET.ParseError):
            raise Erreur("Ce fichier n'est pas un classeur Excel .xlsx.") from None
        cible = {e.get('Id'): e.get('Target') for e in r}
        self.feuilles = {s.get('name'): 'xl/' + cible[s.get(_REL)].lstrip('/').removeprefix('xl/') for s in w.iter(_NS + 'sheet')}
        self.textes = []
        if 'xl/sharedStrings.xml' in self.z.namelist():
            self.textes = [''.join(t.text or '' for t in e.iter(_NS + 't')) for e in ET.fromstring(self.z.read('xl/sharedStrings.xml'))]

    def lire(self, nom, colonnes=None):
        """{ligne: {colonne: valeur}}, colonnes nommées par leurs lettres."""
        o = {}
        with self.z.open(self.feuilles[nom]) as f:
            for _, e in ET.iterparse(f):
                if e.tag != _NS + 'row':
                    continue
                L = {}
                for c in e:
                    col = re.match('[A-Z]+', c.get('r', '') or 'A')[0]
                    if colonnes and col not in colonnes:
                        continue
                    v, t = c.find(_NS + 'v'), c.get('t')
                    if t == 'inlineStr':
                        L[col] = ''.join(x.text or '' for x in c.iter(_NS + 't'))
                    elif v is not None and v.text is not None and t != 'e':
                        L[col] = self.textes[int(v.text)] if t == 's' else v.text if t == 'str' else float(v.text)
                if L:
                    o[int(e.get('r'))] = L
                e.clear()
        return o


def nombre(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '.'))
    except ValueError:
        return None


class StabTraj:
    """Trajectoire et réglages d'un StabTraj (feuilles Trajecto et Calculs, vérifié sur les versions 3.4 à 3.4.5)."""

    def __init__(self, octets, nom_fichier=''):
        c = Classeur(octets)
        if 'Calculs' not in c.feuilles or 'Trajecto' not in c.feuilles:
            raise Erreur(f"Pas de feuilles Trajecto et Calculs : ce n'est pas un StabTraj. Feuilles trouvées : {', '.join(c.feuilles)}.")
        T, C = c.lire('Trajecto', set('BCDFHIJKLMN')), c.lire('Calculs', {chr(65 + i) for i in range(26)} | {'A' + chr(65 + i) for i in range(12)})
        tete = next((i for i, L in C.items() if {'acc_x', 'pos_z'} <= {str(v).strip() for v in L.values()}), None)
        if tete is None:
            raise Erreur('Colonnes de la trajectoire introuvables dans la feuille Calculs.')
        col = {str(v).strip().lower(): k for k, v in reversed(list(C[tete].items()))}
        try:
            k = [col[n] for n in ('t', 'acc_x', 'acc_z', 'vit_x', 'vit_z', 'pos_x', 'pos_z', 'beta')]
        except KeyError as e:
            raise Erreur(f'Colonne {e} absente de la feuille Calculs.') from None
        kp, kg = col.get('poussée'), next((x for x, v in C[tete].items() if 'non-gravit' in str(v).lower()), None)
        self.t, self.ax, self.az, self.vx, self.vz, self.x, self.z, self.beta, self.poussee, self.nong = ([] for _ in range(10))
        for i in sorted(i for i in C if i > tete):
            v = [nombre(C[i].get(q)) for q in k]
            if v[0] is None or None in v[3:]:
                if self.t:
                    break
                continue
            if self.t and v[0] <= self.t[-1]:
                continue
            for L, q in zip((self.t, self.ax, self.az, self.vx, self.vz, self.x, self.z, self.beta), v):
                L.append(q or 0.0)
            self.poussee.append(nombre(C[i].get(kp)) or 0.0); self.nong.append(nombre(C[i].get(kg)))
            if len(self.t) > 5 and self.z[-1] < 0 and self.vz[-1] < 0:
                break           # retour au sol : la suite du tableau n'a plus de sens
        if len(self.t) < 20:
            raise Erreur("Le tableau de trajectoire est vide. Ouvrez le fichier dans Excel, laissez-le recalculer, enregistrez et réessayez.")
        def reglage(mot, col='C', num=True):
            for L in T.values():
                if str(L.get('B', '')).strip().lower() == mot:
                    return nombre(L.get(col)) if num else str(L.get(col, '') or '').strip()
            return None if num else ''
        self.fichier, self.nom, self.club, self.moteur = nom_fichier, reglage('nom', num=False), reglage('club', num=False), reglage('propulseur', num=False)
        self.masse, self.rampe, self.elevation, self.altitude = reglage('masse'), reglage('longueur') or 0, reglage('élévation'), reglage('altitude') or 0
        self.t_para, self.s_para, self.cx_para, self.vent, self.v_desc = (reglage(m) for m in ('ouverture para', 'surface para', 'cx parachute', 'vitesse du vent', 'vitesse descente'))
        self.masse_totale, self.s_ref, self.cx = reglage('masse totale') or self.masse, next((nombre(L.get('C')) for L in T.values() if re.match(r'surface r[ée]f', str(L.get('B', '')).strip().lower())), None), reglage('cx')
        d = {m: reglage(m, 'D') for m in ('masse', 'ouverture para', 'surface para', 'cx parachute', 'vitesse descente')}      # colonne du satellite largué
        self.sat = {'t': d['ouverture para'], 'm': d['masse'] or 0.0, 'v': d['vitesse descente'] or math.sqrt(2 * d['masse'] * G0 / (1.225 * d['surface para'] * d['cx parachute'])) if d['masse'] and d['surface para'] and d['cx parachute'] else None} if any(str(L.get('D', '')).strip().lower() == '1 satellite' for L in T.values()) and d['ouverture para'] else None
        self.version = next((str(L['N']) for L in T.values() if re.match(r'v\d', str(L.get('N', '')))), '')
        self._bilan()
        self.para = bool(self.t_para and self.s_para and self.cx_para and self.masse and self.t_para < self.t[-1])

    @property
    def k_para(self): return 0.5 * 1.225 * self.s_para * self.cx_para / self.masse if self.s_para and self.cx_para and self.masse else None

    def _bilan(self):
        i = max(range(len(self.z)), key=self.z.__getitem__)
        self.apogee, self.t_apogee, self.v0 = self.z[i], self.t[i], math.hypot(self.vx[0], self.vz[0])
        self.fin_poussee = max((t for t, p in zip(self.t, self.poussee) if p > 0), default=0)
        self.vmax = max(map(math.hypot, self.vx, self.vz))
        self.retombe = self.z[-1] < 0
        self.en_vol = self.z[0] > 5       # le tableau commence déjà en l'air : c'est un étage après la séparation
        m = self.masse_totale or 1; q = [(t, p) for t, p in zip(self.t, self.poussee) if p / m > 3]; self.allumage, self.extinction = (q[0][0], q[-1][0]) if q else (None, None)

    def resume(self):
        return {'fichier': self.fichier, 'version': self.version, 'nom': self.nom, 'club': self.club, 'moteur': self.moteur, 'apogee': self.apogee, 't_apogee': self.t_apogee, 'vmax': self.vmax, 'elevation': self.elevation, 'altitude': self.altitude,
                'en_vol': self.en_vol, 'sat': self.sat, 'vent': self.vent, 't_para': self.t_para if self.para else None, 'v_desc': self.v_desc, 'v0': self.v0, 'duree': self.t[-1], 'retombe': self.retombe, 'fin_poussee': self.fin_poussee}


# ============================================================ Champ magnétique
# Modèle mondial WMM2025 (NOAA/NCEI et BGS, domaine public) : n m g h dg dh, valable de 2025 à 2030.
WMM = [tuple(map(float, l.split())) for l in '''1 0 -29351.8 0.0 12.0 0.0
1 1 -1410.8 4545.4 9.7 -21.5
2 0 -2556.6 0.0 -11.6 0.0
2 1 2951.1 -3133.6 -5.2 -27.7
2 2 1649.3 -815.1 -8.0 -12.1
3 0 1361.0 0.0 -1.3 0.0
3 1 -2404.1 -56.6 -4.2 4.0
3 2 1243.8 237.5 0.4 -0.3
3 3 453.6 -549.5 -15.6 -4.1
4 0 895.0 0.0 -1.6 0.0
4 1 799.5 278.6 -2.4 -1.1
4 2 55.7 -133.9 -6.0 4.1
4 3 -281.1 212.0 5.6 1.6
4 4 12.1 -375.6 -7.0 -4.4
5 0 -233.2 0.0 0.6 0.0
5 1 368.9 45.4 1.4 -0.5
5 2 187.2 220.2 0.0 2.2
5 3 -138.7 -122.9 0.6 0.4
5 4 -142.0 43.0 2.2 1.7
5 5 20.9 106.1 0.9 1.9
6 0 64.4 0.0 -0.2 0.0
6 1 63.8 -18.4 -0.4 0.3
6 2 76.9 16.8 0.9 -1.6
6 3 -115.7 48.8 1.2 -0.4
6 4 -40.9 -59.8 -0.9 0.9
6 5 14.9 10.9 0.3 0.7
6 6 -60.7 72.7 0.9 0.9
7 0 79.5 0.0 -0.0 0.0
7 1 -77.0 -48.9 -0.1 0.6
7 2 -8.8 -14.4 -0.1 0.5
7 3 59.3 -1.0 0.5 -0.8
7 4 15.8 23.4 -0.1 0.0
7 5 2.5 -7.4 -0.8 -1.0
7 6 -11.1 -25.1 -0.8 0.6
7 7 14.2 -2.3 0.8 -0.2
8 0 23.2 0.0 -0.1 0.0
8 1 10.8 7.1 0.2 -0.2
8 2 -17.5 -12.6 0.0 0.5
8 3 2.0 11.4 0.5 -0.4
8 4 -21.7 -9.7 -0.1 0.4
8 5 16.9 12.7 0.3 -0.5
8 6 15.0 0.7 0.2 -0.6
8 7 -16.8 -5.2 -0.0 0.3
8 8 0.9 3.9 0.2 0.2
9 0 4.6 0.0 -0.0 0.0
9 1 7.8 -24.8 -0.1 -0.3
9 2 3.0 12.2 0.1 0.3
9 3 -0.2 8.3 0.3 -0.3
9 4 -2.5 -3.3 -0.3 0.3
9 5 -13.1 -5.2 0.0 0.2
9 6 2.4 7.2 0.3 -0.1
9 7 8.6 -0.6 -0.1 -0.2
9 8 -8.7 0.8 0.1 0.4
9 9 -12.9 10.0 -0.1 0.1
10 0 -1.3 0.0 0.1 0.0
10 1 -6.4 3.3 0.0 0.0
10 2 0.2 0.0 0.1 -0.0
10 3 2.0 2.4 0.1 -0.2
10 4 -1.0 5.3 -0.0 0.1
10 5 -0.6 -9.1 -0.3 -0.1
10 6 -0.9 0.4 0.0 0.1
10 7 1.5 -4.2 -0.1 0.0
10 8 0.9 -3.8 -0.1 -0.1
10 9 -2.7 0.9 -0.0 0.2
10 10 -3.9 -9.1 -0.0 -0.0
11 0 2.9 0.0 0.0 0.0
11 1 -1.5 0.0 -0.0 -0.0
11 2 -2.5 2.9 0.0 0.1
11 3 2.4 -0.6 0.0 -0.0
11 4 -0.6 0.2 0.0 0.1
11 5 -0.1 0.5 -0.1 -0.0
11 6 -0.6 -0.3 0.0 -0.0
11 7 -0.1 -1.2 -0.0 0.1
11 8 1.1 -1.7 -0.1 -0.0
11 9 -1.0 -2.9 -0.1 0.0
11 10 -0.2 -1.8 -0.1 0.0
11 11 2.6 -2.3 -0.1 0.0
12 0 -2.0 0.0 0.0 0.0
12 1 -0.2 -1.3 0.0 -0.0
12 2 0.3 0.7 -0.0 0.0
12 3 1.2 1.0 -0.0 -0.1
12 4 -1.3 -1.4 -0.0 0.1
12 5 0.6 -0.0 -0.0 -0.0
12 6 0.6 0.6 0.1 -0.0
12 7 0.5 -0.1 -0.0 -0.0
12 8 -0.1 0.8 0.0 0.0
12 9 -0.4 0.1 0.0 -0.0
12 10 -0.2 -1.0 -0.1 -0.0
12 11 -1.3 0.1 -0.0 0.0
12 12 -0.7 0.2 -0.1 -0.1'''.strip().split('\n')]


def champ_magnetique(lat, lon, alt_m, annee):
    """Champ (est, nord, haut) en microteslas."""
    a, f, re_ = 6378.137, 1 / 298.257223563, 6371.2
    e2, p, l, h = f * (2 - f), math.radians(lat), math.radians(lon), alt_m / 1000
    N = a / math.sqrt(1 - e2 * math.sin(p) ** 2)
    X, Z = (N + h) * math.cos(p), (N * (1 - e2) + h) * math.sin(p)
    r = math.hypot(X, Z); pc = math.asin(Z / r); s, c = math.sin(pc), math.cos(pc)
    dt = max(0.0, min(5.0, annee - 2025))
    P, D = {(0, 0): 1.0}, {(0, 0): 0.0}     # Legendre, quasi-normalisation de Schmidt, et dérivées en colatitude
    for n in range(1, 13):
        for m in range(n + 1):
            if n == m:
                q = math.sqrt((2 * n - 1) / (2 * n)) if n > 1 else 1.0
                P[n, m], D[n, m] = q * c * P[n - 1, m - 1], q * (c * D[n - 1, m - 1] + s * P[n - 1, m - 1])
            else:
                q, u = math.sqrt(n * n - m * m), math.sqrt((n - 1) ** 2 - m * m) if n - 1 > m else 0.0
                P[n, m] = ((2 * n - 1) * s * P[n - 1, m] - u * P.get((n - 2, m), 0)) / q
                D[n, m] = ((2 * n - 1) * (s * D[n - 1, m] - c * P[n - 1, m]) - u * D.get((n - 2, m), 0)) / q
    bn = be = br = 0.0
    for n, m, g, hh, dg, dh in WMM:
        n, m = int(n), int(m); g += dt * dg; hh += dt * dh
        k, cm, sm = (re_ / r) ** (n + 2), math.cos(m * l), math.sin(m * l)
        bn += k * (g * cm + hh * sm) * D[n, m]
        be += k * m * (g * sm - hh * cm) * P[n, m] / max(c, 1e-9)
        br += (n + 1) * k * (g * cm + hh * sm) * P[n, m]
    d = p - pc
    nord, haut = bn * math.cos(d) - br * math.sin(d), br * math.cos(d) + bn * math.sin(d)
    return be / 1000, nord / 1000, haut / 1000


# ==================================================================== Mouvement
def _v(a, b): return a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0]
def _d(a, b): return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]
def _n(a): k = math.sqrt(_d(a, a)) or 1.0; return a[0] / k, a[1] / k, a[2] / k
def _mix(a, x, b, y): return a[0] * x + b[0] * y, a[1] * x + b[1] * y, a[2] * x + b[2] * y


def _entre(a, b, s):
    """Direction à la fraction s du chemin de a vers b."""
    k = max(-1.0, min(1.0, _d(a, b))); w = math.acos(k)
    if w < 1e-6: return b
    if w > 3.1: a = _n(_mix(a, 1, (0.02, 0.03, 0), 1)); return _entre(a, b, s)
    return _n(_mix(a, math.sin((1 - s) * w) / math.sin(w), b, math.sin(s * w) / math.sin(w)))


def vol_exemple():
    """Petite fusée calculée ici, au format StabTraj, pour essayer sans fichier."""
    s = StabTraj.__new__(StabTraj); s.fichier, s.nom, s.club, s.moteur, s.version = '', 'Vol d’exemple', '', 'Pro54 fictif', ''
    s.masse, s.rampe, s.elevation, s.altitude, s.vent, s.s_para, s.cx_para = 9.0, 4.0, 80.0, 0.0, 5.0, 0.9, 1.0
    S, cx, el = math.pi * 0.05 ** 2, 0.5, math.radians(80); s.masse_totale, s.s_ref, s.cx, s.sat = s.masse, S, cx, None
    for c in ('t', 'ax', 'az', 'vx', 'vz', 'x', 'z', 'beta', 'poussee', 'nong'): setattr(s, c, [])
    t = x = z = vx = vz = ax = az = 0.0; b = el
    while z >= 0 or t < 1:
        for c, v in zip((s.t, s.ax, s.az, s.vx, s.vz, s.x, s.z, s.beta, s.nong), (t, ax, az, vx, vz, x, z, b, None)): c.append(v)
        dt = 0.01 if t < 1 else 0.05; v = math.hypot(vx, vz); f = 0.0 if t > 3.2 else 720 * min(1, t / 0.03) * (1 if t < 2.6 else (3.2 - t) / 0.6)
        s.poussee.append(max(0.0, f)); tr = 0.5 * 1.225 * math.exp(-z / 8500) * S * cx * v * v; a = (f - tr) / s.masse
        ax, az = a * math.cos(b), a * math.sin(b) - G0
        if math.hypot(x, z) < s.rampe: q = max(0.0, a - G0 * math.sin(el)); ax, az = q * math.cos(el), q * math.sin(el)
        vx += ax * dt; vz += az * dt; x += vx * dt; z += vz * dt; t = round(t + dt, 6)
        if v > 1 and math.hypot(x, z) >= s.rampe: b = math.atan2(vz, vx)
    for c, v in zip((s.t, s.ax, s.az, s.vx, s.vz, s.x, s.z, s.beta, s.nong, s.poussee), (t, ax, az, vx, vz, x, z, b, None, 0.0)): c.append(v)
    s._bilan(); s.t_para = round(s.t_apogee + 0.5, 1); s.v_desc = math.sqrt(2 * s.masse * G0 / (1.225 * s.s_para * s.cx_para)); s.para = True
    return s


class Vol:
    """Mouvement complet depuis le décollage, au pas de 10 ms.

    Repère local est, nord, haut. x et z de StabTraj donnent la portée dans l'azimut de tir et l'altitude.
    Hypothèses ajoutées à StabTraj, qui ne connaît qu'un point dans un plan : la fusée est alignée sur sa vitesse,
    tourne en roulis avec elle, oscille en sortie de rampe, puis pend et se balance sous son parachute.
    Le vol balistique est calculé une fois ; ouvrir(t) remplace la suite par une descente sous parachute."""

    def __init__(self, s, r):
        self.s, self.r = s, r
        az, w = math.radians(r['azimut']), math.radians(r['vent_de'])
        self.d, self.dr = (math.sin(az), math.cos(az), 0.0), (math.cos(az), -math.sin(az), 0.0)     # vers l'avant, vers la droite
        vv = r['vent'] if r['vent'] is not None else (s.vent or 0.0); self.vent, self.vvent = vv, (-math.sin(w) * vv, -math.cos(w) * vv, 0.0)
        a, f = 6378137.0, 1 / 298.257223563; e2, sl = f * (2 - f), math.sin(math.radians(r['lat'])); w_ = math.sqrt(1 - e2 * sl * sl)
        self.mlat, self.mlon = a * (1 - e2) / w_ ** 3 + r['alt'], (a / w_ + r['alt']) * math.cos(math.radians(r['lat']))
        j = date.today(); self.B = champ_magnetique(r['lat'], r['lon'], r['alt'], j.year + (j.timetuple().tm_yday - 1) / 365.25)
        self.declinaison = math.degrees(math.atan2(self.B[0], self.B[1]))
        self.k_para = s.k_para; self.t_ouv = None; self.i0 = 0; self.P, self.V, self.A, self.R, self.phase = [], [], [], [], []
        self._table(s); self._figer(s.retombe)

    def _table(self, s, moteur=2):
        """Ajoute le tableau d'un StabTraj. Celui d'un étage repart de la position atteinte à la séparation."""
        d, dr = self.d, self.dr; N, Ro = [], []; suite = bool(self.P); y = self.R[-1][1] if suite else dr
        o = _mix(self.P[-1], 1, _mix(d, s.x[0], (0, 0, 1), s.z[0]), -1) if suite else (0.0, 0.0, 0.0); a0 = s.t[0] if suite else 0.0
        # StabTraj tient l'accélération constante sur chaque pas : on la relie d'un milieu de pas au suivant.
        mil = [s.t[0]] + [(a + b) / 2 for a, b in zip(s.t, s.t[1:])]; ax, az = [s.ax[1]] + s.ax[1:], [s.az[1]] + s.az[1:]
        i = j = 0; n = int(suite); roulis = osc = 0.0; rampe = a0 if suite else next((t for t, x, z in zip(s.t, s.x, s.z) if math.hypot(x, z) >= s.rampe), 0)
        while (t := a0 + n * PAS) <= s.t[-1]:
            n += 1
            while i < len(s.t) - 2 and s.t[i + 1] < t: i += 1
            while j < len(mil) - 2 and mil[j + 1] < t: j += 1
            u = (t - s.t[i]) / (s.t[i + 1] - s.t[i]); q = max(0.0, min(1.0, (t - mil[j]) / ((mil[j + 1] - mil[j]) or 1)))
            L = lambda c: c[i] + (c[i + 1] - c[i]) * u
            K = lambda c: c[j] + (c[j + 1] - c[j]) * q
            x, z, vx, vz, be = L(s.x), L(s.z), L(s.vx), L(s.vz), L(s.beta); vit = math.hypot(vx, vz); p = _mix(o, 1, _mix(d, x, (0, 0, 1), z), 1)
            if (t > 0.5 or suite) and p[2] <= 0 and vz < 0: break
            nez = _mix(d, math.cos(be), (0, 0, 1), math.sin(be))
            if t > rampe:       # roulis, puis tangage et lacet amortis, d'autant plus rapides que la fusée va vite
                roulis += 2 * math.pi * self.r['roulis'] * vit / (s.vmax or 1) * PAS; osc += 2 * math.pi * 1.8 * min(1, vit / 150) * PAS
                am = math.radians(3.0 if suite else 1.6) * math.exp(-(t - rampe) / 2.5); nez = _n(_mix(_mix(nez, 1, _v(dr, nez), am * math.sin(osc)), 1, dr, .7 * am * math.sin(.93 * osc)))
            self.P.append(p); self.V.append(_mix(d, vx, (0, 0, 1), vz)); self.A.append(_mix(d, K(ax), (0, 0, 1), K(az))); N.append(nez); Ro.append(roulis)
            pousse = s.allumage is not None and s.allumage <= t <= s.extinction if suite else t <= s.fin_poussee and s.fin_poussee
            self.phase.append(moteur if pousse else 3 if vz > 0 else 4)
        self._axes(N, Ro, y)

    def _axes(self, N, Ro, y):
        for nez, ro in zip(N, Ro):
            y = _n(_mix(y, 1, nez, -_d(y, nez))); z = _v(nez, y); c, q = math.cos(ro), math.sin(ro); self.R.append((nez, _mix(y, c, z, q), _mix(z, c, y, -q)))

    def _libre(self, k, acc=None, ecart=0.0, culbute=0.0):
        """Vol libre jusqu'au sol, intégré ici : freinage k par mètre au niveau de la mer, accélération du moteur acc(t).

        Même air que StabTraj. ecart : assiette perdue à la séparation, en degrés, rattrapée par les ailerons."""
        p, v = self.P[-1], self.V[-1]; nez0, y, _ = self.R[-1]; dr = self.dr; N, Ro = [], []; e = roulis = osc = 0.0; w = math.sin(math.radians(ecart)); vm = max(60.0, math.sqrt(_d(v, v)))
        while e < 900:
            e += PAS; vit = math.sqrt(_d(v, v)); axe = _mix(v, 1 / vit, (0, 0, 0), 0) if vit > .5 else nez0; T = acc(e) if acc else 0.0
            if ecart: axe = _n(_mix(axe, 1, _v(dr, axe), math.tan(math.radians(ecart)) * math.exp(-e / 1.8) * math.cos(1.9 * e)))
            a = _mix(_mix(v, -k * (20000 - p[2]) / (20000 + p[2]) * vit, (0, 0, 1), -G0), 1, axe, T); v = _mix(v, 1, a, PAS); q = _mix(p, 1, v, PAS)
            if q[2] <= 0 and v[2] < 0: break
            p = q
            if culbute: nez = _n(_mix(_mix(nez0, math.cos(culbute * e), _v(dr, nez0), math.sin(culbute * e)), 1, dr, .3 * math.sin(.37 * culbute * e))); roulis += .4 * culbute * PAS
            else: osc += 2 * math.pi * 1.8 * min(1, vit / 150) * PAS; am = math.radians(3.0) * math.exp(-e / 2.5); nez = _n(_mix(_mix(axe, 1, _v(dr, axe), am * math.sin(osc)), 1, dr, .7 * am * math.sin(.93 * osc))); roulis += 2 * math.pi * self.r['roulis'] * vit / vm * PAS
            self.P.append(p); self.V.append(v); self.A.append(a); N.append(nez); Ro.append(roulis); self.phase.append(7 if T > 3 else 3 if v[2] > 0 else 4)
        self._axes(N, Ro, y)

    def _figer(self, pose): self.base = self.P, self.V, self.A, self.R, self.phase; self.pose_base = pose; self.fermer()

    def _poser(self):
        """Choc au sol en 60 ms, puis fusée couchée. Sans retour au sol dans StabTraj, le vol s'arrête en l'air."""
        self.t_sol = len(self.P) * PAS if self.pose else None
        if not self.pose: return
        P, V, A, R = self.P, self.V, self.A, self.R; v0, (nez, y, _), p = V[-1], R[-1], P[-1]
        plat = _n((nez[0], nez[1], 0.0)) if math.hypot(nez[0], nez[1]) > .02 else self.d
        for k in range(1, 81):
            e = k * PAS; f = max(0.0, 1 - e / 0.06); u = min(1.0, e / 0.5); n = _entre(nez, plat, u * u * (3 - 2 * u))
            y = _n(_mix(y, 1, n, -_d(y, n))); P.append((p[0], p[1], 0.0)); V.append(_mix(v0, f, (0, 0, 0), 0)); A.append(_mix(v0, -1 / 0.06 if e < 0.065 else 0, (0, 0, 0), 0)); R.append((n, y, _v(n, y))); self.phase.append(6)

    def fermer(self):
        """Revient au vol balistique."""
        self.P, self.V, self.A, self.R, self.phase = (list(c) for c in self.base); self.pose = self.pose_base; self.t_ouv = None; self._poser()

    def ouvrir(self, t):
        """Ouvre le parachute à l'instant t. Faux si ce n'est pas possible."""
        i = round(t / PAS); k = self.k_para
        if not k or i <= self.i0 or i >= len(self.base[0]): return False
        self.P, self.V, self.A, self.R, self.phase = (c[:i] for c in self.base); self.t_ouv = i * PAS; self.pose = True
        p, v = self.P[-1], self.V[-1]; n0, y, _ = self.R[-1]; ro = 0.0; e = 0.0; d, dr = self.d, self.dr
        while e < 3600:
            e += PAS; vr = _mix(v, 1, self.vvent, -1); a = _mix(vr, -k * math.sqrt(_d(vr, vr)), (0, 0, 1), -G0); v = _mix(v, 1, a, PAS); q = _mix(p, 1, v, PAS)
            if q[2] <= 0: break
            p = q; bal = math.radians(9 + 20 * math.exp(-e / 6)) * math.sin(2 * math.pi * e / 3.4); lat = math.radians(6) * math.sin(2 * math.pi * e / 4.7 + 1)
            cible = _n(_mix(_mix((0, 0, 1), 1, d, math.tan(bal)), 1, dr, math.tan(lat))); u = min(1.0, e / 1.2); n = _entre(n0, cible, u * u * (3 - 2 * u))
            y = _n(_mix(y, 1, n, -_d(y, n))); z = _v(n, y); ro += 2 * math.pi * 0.12 * PAS; c, q_ = math.cos(ro), math.sin(ro)
            self.P.append(p); self.V.append(v); self.A.append(a); self.R.append((n, _mix(y, c, z, q_), _mix(z, c, y, -q_))); self.phase.append(5)
        self._poser(); return True

    def sous_parachute(self, t):
        """Copie de ce vol avec le parachute ouvert à t, ou ce vol si ce n'est pas possible."""
        o = copy.copy(self); return o if o.ouvrir(t) else self

    def apogee(self): i = max(range(len(self.base[0])), key=lambda i: self.base[0][i][2]); return i * PAS, self.base[0][i][2]

    @property
    def fin(self): return (len(self.P) - 1) * PAS

    def indice(self, t): return max(0, min(len(self.P) - 1, round(t / PAS)))

    def rotation(self, i):
        """Vitesse de rotation moyenne sur le pas, axes de la fusée, en rad/s : ce qu'intègre un gyromètre."""
        if not i: return 0.0, 0.0, 0.0
        a, b = self.R[i - 1], self.R[i]; M = [[_d(x, y) for y in b] for x in a]
        w = math.acos(max(-1.0, min(1.0, (M[0][0] + M[1][1] + M[2][2] - 1) / 2))); k = (w / (2 * math.sin(w)) if w > 1e-7 else 0.5) / PAS
        return (M[2][1] - M[1][2]) * k, (M[0][2] - M[2][0]) * k, (M[1][0] - M[0][1]) * k

    def geo(self, p):
        return self.r['lat'] + math.degrees(p[1] / self.mlat), self.r['lon'] + math.degrees(p[0] / self.mlon), self.r['alt'] + p[2]


class Suite(Vol):
    """Vol d'un engin qui se détache d'un autre à l'instant t, avec la position et la vitesse de ce moment."""

    def __init__(self, mere, t, table=None, k=0.0, acc=None, k_para=None, ecart=0.0, culbute=0.0, a_bord=False, moteur=7):
        for c in ('r', 'd', 'dr', 'vent', 'vvent', 'mlat', 'mlon', 'B', 'declinaison'): setattr(self, c, getattr(mere, c))
        i = max(1, min(len(mere.P) - 1, round(t / PAS))); self.i0 = i; self.k_para = k_para; self.t_ouv = None; self.P, self.V, self.A, self.R, self.phase = (c[:i] for c in (mere.P, mere.V, mere.A, mere.R, mere.phase))
        if a_bord: self.phase = [8] * i
        self._table(table, moteur) if table else self._libre(k, acc, ecart, culbute); self._figer(table.retombe if table else True)


def axes(v, axe):
    """(vers l'ogive, travers, travers) rangés dans les axes X, Y, Z du capteur, toujours en repère direct."""
    n, y, z = v
    return (n, y, z) if axe == 'X' else (z, n, y) if axe == 'Y' else (y, z, n)


# ============================================================ Fichier mission
_FONCTIONS = {'sqrt': math.sqrt, 'log': math.log, 'log10': math.log10, 'exp': math.exp, 'pow': pow, 'abs': abs, 'sin': math.sin, 'cos': math.cos, 'tan': math.tan, 'asin': math.asin, 'acos': math.acos, 'atan': math.atan, 'atan2': math.atan2,
              'ceil': math.ceil, 'floor': math.floor, 'round': round, 'min': min, 'max': max, 'iff': lambda c, a, b: a if c else b, 'pi': math.pi, 'e': math.e, 'True': True, 'False': False}
_NOEUDS = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Compare, ast.Call, ast.Name, ast.Constant, ast.Load, ast.operator, ast.unaryop, ast.cmpop)


def fonction(texte):
    """Compile une transfer_function, sans rien permettre d'autre que du calcul."""
    x = texte.strip()
    if x[:1] in '*/%+-' or x[:2] in ('<<', '>>'): x = 'value' + x
    try: a = ast.parse(x, mode='eval')
    except SyntaxError: raise Erreur(f'fonction de transfert « {texte} » illisible') from None
    for n in ast.walk(a):
        if not isinstance(n, _NOEUDS) or isinstance(n, ast.Name) and n.id not in _FONCTIONS and n.id != 'value' or isinstance(n, ast.Constant) and not isinstance(n.value, (int, float)) or isinstance(n, ast.Call) and not isinstance(n.func, ast.Name):
            raise Erreur(f'fonction de transfert « {texte} » : seul le calcul sur value est permis')
    c = compile(a, 'tf', 'eval'); f = lambda v: eval(c, {'__builtins__': {}}, {**_FONCTIONS, 'value': v})
    for v in (0, 1, 100, 255, 1000):
        try: f(v)
        except Exception as e: raise Erreur(f'fonction de transfert « {texte} » : échec pour value={v} ({e})') from None
    return f


ENTIERS = {'bool': 1, 'uint8': 8, 'int8': 8, 'uint16': 16, 'int16': 16, 'uint32': 32, 'int32': 32}
FLOTTANTS = {'float': 32, 'double': 64, 'float32': 32, 'float64': 64}


class Champ:
    """Un champ de trame : de la valeur physique aux bits, et retour."""

    def __init__(self, d, petit):
        self.nom, self.off, self.n, self.type = d['name'], d['bit_offset'], d['bit_length'], d['data_type']; self.unite, self.desc = d.get('unit') or '', d.get('description') or ''
        self.enum = {int(k): v for k, v in (d.get('enum') or {}).items()}; self.gps, self.imu, self.statut = d.get('gps_role'), d.get('imu_role'), d.get('flight_status'); self.petit = petit
        tf = (d.get('transfer_function') or '').replace(' ', ''); self.ascii = 'int' if tf == 'ascii_int(value)' else 'float' if tf == 'ascii_float(value)' else None
        self.f = fonction(tf) if tf and not self.ascii else None; self.droite = None; self.table = None
        if self.type not in ENTIERS and self.type not in FLOTTANTS and self.type != 'string': raise Erreur(f"type « {self.type} » inconnu")
        maxi = ENTIERS.get(self.type) or FLOTTANTS.get(self.type)
        if maxi and self.n > maxi: raise Erreur(f"{self.n} bits, c'est trop pour un {self.type}")
        if self.type in FLOTTANTS and self.n != maxi: raise Erreur(f'un {self.type} fait {maxi} bits')
        signe = self.type.startswith('int'); self.bornes = (-(1 << self.n - 1), (1 << self.n - 1) - 1) if signe else (0, (1 << self.n) - 1)
        if self.f:
            b = self.f(0); a = self.f(1) - b
            if a and all(abs(self.f(v) - b - a * v) <= 1e-9 * max(1, abs(self.f(v))) for v in (100, 255, 1000, -7)): self.droite = a, b
            elif self.type in ENTIERS and self.n <= 12: self.table = [(self.f(v), v) for v in range(self.bornes[0], self.bornes[1] + 1)]
        self.aligne = self.off % 8 == 0 and self.n % 8 == 0

    def typee(self, v):
        """Valeur telle que la carte l'écrit, avant la fonction de transfert."""
        if self.f and self.droite: v = (v - self.droite[1]) / self.droite[0]
        elif self.table: v = min(self.table, key=lambda c: abs(c[0] - v))[1]
        elif self.f:                    # fonction quelconque : recherche par dichotomie, si elle est monotone
            a, b = map(float, self.bornes) if self.type in ENTIERS else (-1e9, 1e9)
            try:
                fa, fb = self.f(a), self.f(b)
                for _ in range(80):
                    m = (a + b) / 2; a, b = (m, b) if (self.f(m) < v) == (fa < fb) else (a, m)
                v = (a + b) / 2
            except Exception: v = 0
        return v

    def coder(self, v):
        """Entier de n bits, premier bit transmis en tête."""
        if self.ascii or self.type == 'string':
            k = self.n // 8; t = str(int(v)).zfill(k) if self.ascii == 'int' else f'{v:+0{k}.{max(0, k - 5)}f}' if self.ascii else str(v).ljust(k)
            return int.from_bytes(t[:k].encode('ascii', 'replace').ljust(k, b' '), 'big')
        v = self.typee(v)
        if self.type in FLOTTANTS: r = int.from_bytes(struct.pack('>f' if self.n == 32 else '>d', v), 'big')
        else: r = max(self.bornes[0], min(self.bornes[1], round(v))) & (1 << self.n) - 1
        return int.from_bytes(r.to_bytes(self.n // 8, 'big'), 'little') if self.aligne and self.petit else r

    def lire(self, r):
        """(valeur physique, libellé éventuel) à partir des bits reçus."""
        if self.ascii or self.type == 'string':
            t = r.to_bytes(self.n // 8, 'big').decode('ascii', 'replace').strip(' \0')
            try: return (int(t) if self.ascii == 'int' else float(t)), None
            except ValueError: return t, None
        if self.aligne and self.petit: r = int.from_bytes(r.to_bytes(self.n // 8, 'little'), 'big')
        if self.type in FLOTTANTS: v = struct.unpack('>f' if self.n == 32 else '>d', r.to_bytes(self.n // 8, 'big'))[0]
        else: v = r - (1 << self.n) if self.bornes[0] < 0 and r >> self.n - 1 else r
        if self.f: v = self.f(v)
        return v, self.enum.get(int(v)) if self.enum and v == v else None


# Grandeurs que le simulateur sait produire : libellé et unité de calcul.
GRANDEURS = {'constante': ('Valeur fixe', ''), 'etat': ('État, piloté par les TC', ''), 'phase': ('Phase de vol', ''), 'pyro_arme': ('Pyro armée', ''), 'pyro_feu': ('Mise à feu faite', ''), 'mode': ('Mode de la carte', ''), 'separe': ('Étages séparés', ''), 'autorise': ('Allumage étage 2 autorisé', ''), 'allume': ('Étage 2 allumé', ''), 'largue': ('CanSat largué', ''),
             'temps_vol': ('Temps depuis le décollage', 's'), 'temps_bord': ('Temps depuis la mise sous tension', 's'), 'utc': ('Heure Unix', 's'), 'heure': ('Heure UTC', 'h'), 'minute': ('Minutes UTC', 'min'), 'seconde': ('Secondes UTC', 's'), 'compteur': ('Compteur de trames', ''), 'echantillons': ('Compteur d’échantillons', ''),
             'latitude': ('Latitude GPS', '°'), 'longitude': ('Longitude GPS', '°'), 'altitude_msl': ('Altitude GPS', 'm'), 'altitude_sol': ('Altitude barométrique', 'm'), 'vitesse_sol': ('Vitesse sol GPS', 'm/s'), 'cap': ('Cap GPS', '°'), 'satellites': ('Satellites', ''), 'gps_valide': ('Position GPS valide', ''), 'etat_wasp': ('Octet d’état WASP', ''),
             'inclinaison': ('Inclinaison sur la verticale', '°'), 'vitesse': ('Vitesse', 'm/s'), 'vitesse_verticale': ('Vitesse verticale', 'm/s'), 'pression': ('Pression', 'hPa'), 'temp_ext': ('Température extérieure', '°C'), 'temp_int': ('Température interne', '°C'), 'batterie': ('Tension batterie', 'V'), 'lumiere': ('Luminosité', 'lux'), 'co2': ('CO2', 'ppm'), 'humidite': ('Humidité', '%'),
             **{f'{g}_{a}': (f'{n} {a.upper()}', u) for g, n, u in (('acc', 'Accélération', 'm/s²'), ('gyro', 'Rotation', '°/s'), ('mag', 'Champ magnétique', 'µT')) for a in 'xyz'}, **{f'quat_{a}': (f'Quaternion {a.upper()}', '') for a in 'wxyz'}}
_UNITES = {'m/s²': {'g': 1 / 9.80665, 'mg': 1000 / 9.80665}, '°/s': {'rad/s': math.pi / 180, 'rads': math.pi / 180, 'radian/s': math.pi / 180, 'radians/s': math.pi / 180}, 'µT': {'gauss': .01, 'g': .01, 'milligauss': 10, 'mg': 10, 'nt': 1000}, 'm': {'km': .001, 'cm': 100, 'dm': 10, 'mm': 1000, 'ft': 3.28084},
           'm/s': {'km/h': 3.6, 'kt': 1.943844, 'cm/s': 100}, 'hPa': {'pa': 100, 'kpa': .1, 'bar': .001}, 'V': {'mv': 1000}, 's': {'ms': 1000, 'min': 1 / 60, 'µs': 1e6, 'us': 1e6}, '°': {'rad': math.pi / 180}}


def convertir(v, de, vers):
    u = (vers or '').strip().lower().replace(' ', '')
    if de == '°C': return v + 273.15 if u == 'k' else v * 1.8 + 32 if u == '°f' else v
    return v * _UNITES.get(de, {}).get(u, 1)


def deviner(c, trame_):
    """Grandeur la plus plausible pour un champ, d'après ses rôles, son nom et son unité."""
    n, u = c.nom.lower(), c.unite.lower(); a = lambda m: re.search(m, n)
    if c.gps: return {'latitude': 'latitude', 'longitude': 'longitude', 'altitude': 'altitude_msl'}.get(c.gps, 'constante')
    if c.imu:
        g = {'accelerometer': 'acc', 'gyroscope': 'gyro', 'magnetometer': 'mag', 'quaternion': 'quat'}.get(c.imu[:-1]); return f'{g}_{c.imu[-1].lower()}' if g else 'constante'
    if c.statut or c.enum and a('phase|etat_vol|flight|seq_state'): return 'phase'
    if a('^mode$|_mode$|^mode_'): return 'mode'
    if c.n <= 8:
        if a('allum|ignit'): return 'autorise' if a('autor|allow|enabl|inter|inhib') else 'allume'
        if a('separ|(^|_)sep(_|$)'): return 'separe'
        if a('largu|largage|drop|releas'): return 'largue'
        if a('para.*(ouv|sort|open)|(ouv|open).*para'): return 'pyro_feu'
    if a('arm') and (c.enum or c.n <= 8): return 'pyro_arme'
    if a('pyro|feu|fire') and c.n <= 8: return 'pyro_feu'
    if c.enum or c.type == 'bool': return 'etat'
    if a('reserv|spare|padding|bourrage'): return 'constante'
    if a('sample|echant'): return 'echantillons'
    if a('compteur|count|^seq$|num_trame'): return 'compteur'
    if a('temps_bord|uptime|timestamp|horodat|millis|t_ms'): return 'temps_bord'
    if a('utc|unix|epoch'): return 'utc'
    if u in ('h',) or a('^heure|^hour'): return 'heure'
    if u == 'min' or a('^minute'): return 'minute'
    if a('^seconde?s?$'): return 'seconde'
    if a('temps|time|^t$') and u in ('s', 'ms', ''): return 'temps_vol'
    if a('etat|status') and trame_['apid'] == 63 and c.n == 8: return 'etat_wasp'
    if a('sat') and 'cansat' not in n: return 'satellites'
    if a('inclin|tilt|assiette'): return 'inclinaison'
    m = re.search(r'(acc|gyr|mag|quat|(?<![a-z])q)[a-z]*_?([wxyz])$', n)
    if m: return {'acc': 'acc', 'gyr': 'gyro', 'mag': 'mag'}.get(m[1], 'quat') + '_' + m[2]
    if u == 'lux' or a('lum|light'): return 'lumiere'
    if u == 'ppm' or a('co2'): return 'co2'
    if a('vit|speed|veloc|^v[xyz]?$'): return 'vitesse_sol' if a('sol|ground|gps|hor') else 'vitesse_verticale' if a('vert|_z|vz') else 'vitesse'
    if a('^cap$|heading|course|cog|^cap_'): return 'cap'
    if a('alt|haut|height'): return 'altitude_sol' if a('sol|baro|rel|agl') else 'altitude_msl'
    if u in ('hpa', 'mbar', 'pa', 'kpa', 'bar') or a('press|baro'): return 'pression'
    if u in ('°c', 'k', '°f') or a('^temp'): return 'temp_ext' if a('ext|air|amb') else 'temp_int'
    if u in ('v', 'mv') or a('batt|volt|tension'): return 'batterie'
    if a('hum'): return 'humidite'
    return 'constante'


# Libellés cherchés pour chaque phase du simulateur, du plus précis au plus vague.
_MOTS = (('INIT', 'BOOT', 'IDLE', 'ATTENTE', 'WAIT', 'SAFE', 'SOL', 'READY'), ('READY', 'PRET', 'PRÊT', 'RAMPE', 'PAD', 'STATIC', 'ARMED', 'SOL', 'GROUND', 'ATTENTE'), ('PROPULS', 'POWERED', 'BOOST', 'POUSS', 'LIFTOFF', 'FLIGHT', 'VOL', 'ASC', 'MONT'), ('BALIST', 'BALLIST', 'COAST', 'ASC', 'MONT', 'LARGU', 'LIBRE', 'DROP', 'RELEAS', 'FLIGHT', 'VOL'),
         ('BALIST', 'BALLIST', 'COAST', 'APOG', 'LARGU', 'LIBRE', 'DROP', 'RELEAS', 'CHUTE', 'DESCEN', 'FLIGHT', 'VOL'), ('PARA', 'DESCEN', 'CHUTE', 'RECOV', 'RECUP', 'FLIGHT', 'VOL'), ('LANDED', 'POSE', 'POSÉ', 'ATTERR', 'TOUCH', 'GROUND', 'SOL'))


def codes_phases(c):
    """Code du champ pour chacune des phases du simulateur."""
    if not c.enum: return [0, 1, 2, 3, 4, 5, 6, 2, 1]
    o = []; st = c.statut or {}; ordre = [st.get(k) or [] for k in ('before', 'flight', 'after')]
    for i, mots in enumerate(_MOTS):
        groupe = ordre[0 if i < 2 else 2 if i == 6 else 1]; libres = [(k, v.upper()) for k, v in c.enum.items() if not groupe or v in groupe]
        o.append(next((k for m in mots for k, v in libres if m in v), libres[min(max(0, i - (0 if i < 2 else 2)), len(libres) - 1)][0] if groupe and i < 6 else sorted(c.enum)[min(i, len(c.enum) - 1)]))
    tous = [(k, v.upper()) for k, v in c.enum.items()]; o.append(next((k for k, v in tous if re.search(r'(PROPULS|POUSS|BOOST|POWERED).*2|ALLUM|IGNI|SUSTAIN|SECOND', v)), o[2])); o.append(next((k for k, v in tous if re.search('BORD|EMBARQ|ATTACH|STOW|SOUTE', v)), o[1])); return o


ACK_STANDARD = {'apid': 0, 'board': None, 'role': 'service', 'frame_id': 'TC_ACK', 'frame_name': 'Accusé de télécommande', 'frame_size_bytes': 5,
                'fields': [{'name': n, 'bit_offset': 8 * i, 'bit_length': 8, 'data_type': 'uint8'} for i, n in enumerate(('board', 'seq', 'code', 'status', 'detail'))]}
DETAILS = {0: 'NONE', 1: 'BAD_CRC', 2: 'UNKNOWN_CODE', 3: 'BAD_LENGTH', 4: 'PARAM_OUT_OF_RANGE', 5: 'NOT_ALLOWED_NOW', 6: 'BUSY', 7: 'HARDWARE_ERROR'}
STATUTS = {1: 'ACCEPTED', 2: 'EXECUTED', 3: 'REJECTED', 4: 'FAILED'}
TAILLES = {'bool': 1, 'uint8': 1, 'int8': 1, 'uint16': 2, 'int16': 2, 'uint32': 4, 'int32': 4, 'float': 4, 'double': 8}
_CODES_TC = {'bool': '?', 'uint8': 'B', 'int8': 'b', 'uint16': 'H', 'int16': 'h', 'uint32': 'I', 'int32': 'i', 'float': 'f', 'double': 'd'}


class Mission:
    def __init__(self, d, nom_fichier=''):
        if not isinstance(d, dict): raise Erreur("Ce fichier n'est pas un fichier mission.")
        if 'telemetry' not in d: raise Erreur('Ancien fichier BDS par trame : convertissez-le en fichier mission dans Decomb.' if 'fields' in d else "Pas de section « telemetry » : ce n'est pas un fichier mission.")
        if d.get('schema_version', 2) != 2 or 'vehicle' in d and 'mission' not in d: raise Erreur("Ancien format de fichier mission. Ouvrez-le dans Decomb, qui le convertit, puis rechargez-le.")
        self.d, self.fichier, self.id = d, nom_fichier, str(d.get('mission', '')).upper(); self.ssid = ssid(self.id); self.petit = d.get('endianness', 'LittleEndian') != 'BigEndian'
        self.vehicules = {str(v['id']): v.get('label') or v['id'] for v in d.get('vehicles') or [] if v.get('id')} or {'FUSEE': 'Fusée'}; self.cartes = {}
        for b in d.get('boards') or []:
            if not isinstance(b.get('address'), int) or not 0 <= b['address'] <= 63: raise Erreur(f"Carte {b.get('id')} : adresse absente ou hors de 0 à 63.")
            b = {**b, 'vehicle': b.get('vehicle') if b.get('vehicle') in self.vehicules else next(iter(self.vehicules))}; self.cartes[b['id']] = b
        if not self.cartes: raise Erreur('Le fichier mission ne déclare aucune carte.')
        if len(self.vehicules) > 6: raise Erreur('Le simulateur suit six engins au plus.')
        self.trames = {}; self.ack = None
        for t in [*d['telemetry'], *([] if any(t.get('role') == 'service' for t in d['telemetry']) else [ACK_STANDARD])]:
            ou = f"Trame {t.get('frame_id') or t.get('apid')}"; a, n = t.get('apid'), t.get('frame_size_bytes')
            if not isinstance(a, int) or not 0 <= a <= 63 or a in self.trames: raise Erreur(f'{ou} : APID absent, hors de 0 à 63 ou déjà pris.')
            if not isinstance(n, int) or not 1 <= n <= 255: raise Erreur(f'{ou} : frame_size_bytes doit être entre 1 et 255.')
            L = []
            for c in t.get('fields') or []:
                try: L.append(Champ(c, self.petit))
                except (KeyError, TypeError, ValueError): raise Erreur(f"{ou}, champ {c.get('name')} : clé absente ou mal écrite.") from None
                except Erreur as e: raise Erreur(f"{ou}, champ {c.get('name')} : {e}.") from None
            fin = 0
            for c in sorted(L, key=lambda c: c.off):
                if c.off < fin: raise Erreur(f'{ou} : le champ {c.nom} en recouvre un autre au bit {c.off}.')
                fin = c.off + c.n
            if fin > 8 * n: raise Erreur(f'{ou} : les champs font {fin} bits, la trame {8 * n}.')
            T = {'apid': a, 'carte': t.get('board'), 'id': t.get('frame_id', ''), 'nom': t.get('frame_name') or t.get('frame_id', ''), 'taille': n, 'champs': L, 'desc': t.get('description') or '', 'nord': t.get('heading_reference') or 'none'}
            if a == 0: self.ack = T; continue
            if T['carte'] not in self.cartes: raise Erreur(f"{ou} : carte émettrice « {T['carte']} » inconnue.")
            self.trames[a] = T
        if not self.trames: raise Erreur('Le fichier mission ne déclare aucune trame de mesure.')
        manque = {'board', 'seq', 'code', 'status', 'detail'} - {c.nom for c in self.ack['champs']}
        if manque: raise Erreur(f"TM d'acquittement : champs manquants : {', '.join(sorted(manque))}.")
        self.tc = {}
        for c in (d.get('telecommands') or {}).get('commands') or []:
            c = {**c, 'board': c.get('board') or next(iter(self.cartes)), 'params': c.get('params') or []}
            if c['board'] not in self.cartes or not isinstance(c.get('code'), int) or any(p.get('data_type') not in TAILLES for p in c['params']): raise Erreur(f"Télécommande {c.get('name')} : carte, code ou type de paramètre inconnu.")
            self.tc[c['code']] = c
        noms = {c['name']: c for c in self.tc.values()}; self.sequences = {}
        for q in (d.get('telecommands') or {}).get('sequences') or []:
            E = []
            for x in q.get('steps') or []:
                c = noms.get(x.get('tc'))
                if not c: raise Erreur(f"Séquence {q.get('name')} : télécommande « {x.get('tc')} » inconnue.")
                E.append({'code': c['code'], 'args': {**{p['name']: p.get('default') for p in c['params']}, **(x.get('args') or {})}, 'delai': nombre(x.get('delay_before_s') or 0) or 0})
            if E: self.sequences[q['name']] = {'desc': q.get('description') or '', 'etapes': E}

    def renommer(self, nom):
        """La même mission sous un autre nom : identifiant, SSID et tous les textes qui le citent."""
        x = ssid(nom); id_ = f'{TYPES[x >> 8]}{x & 255}'; r = re.compile(r'(?<![A-Za-z0-9])' + re.escape(self.id) + r'(?![A-Za-z0-9])', re.I)
        f = lambda v: r.sub(id_, v) if isinstance(v, str) else [f(y) for y in v] if isinstance(v, list) else {k: f(y) for k, y in v.items()} if isinstance(v, dict) else v
        return Mission({**f(self.d), 'mission': id_}, self.fichier)

    def motifs(self): return {**DETAILS, **next((c.enum for c in self.ack['champs'] if c.nom == 'detail'), {})}

    def payload(self, t, valeurs):
        n = 8 * t['taille']; x = 0
        for c in t['champs']: x |= c.coder(valeurs.get(c.nom, 0)) << n - c.off - c.n
        return x.to_bytes(t['taille'], 'big')

    def relire(self, t, donnees):
        n = 8 * t['taille']; x = int.from_bytes(donnees, 'big'); return {c.nom: c.lire(x >> n - c.off - c.n & (1 << c.n) - 1) for c in t['champs']}

    def lire_params(self, c, b):
        """Paramètres d'une TC, ou le numéro DETAIL du refus."""
        if len(b) != sum(TAILLES[p['data_type']] for p in c['params']): return 3
        o, i = {}, 0
        for p in c['params']:
            n = TAILLES[p['data_type']]; v = struct.unpack(('<' if self.petit else '>') + _CODES_TC[p['data_type']], b[i:i + n])[0]; i += n; v = int(v) if p['data_type'] == 'bool' else v
            if p.get('min') is not None and v < p['min'] or p.get('max') is not None and v > p['max'] or p.get('enum') and str(v) not in p['enum'] or v != v: return 4
            o[p['name']] = v
        return o

    def bds(self, apid):
        """La trame au format d'un BDS seul, que lit la version publiée 2.0.1 de NECTAR-MC."""
        t = next(t for t in self.d['telemetry'] if t['apid'] == apid)
        return {'frame_id': f'{self.id}_{apid}', 'frame_name': t.get('frame_name') or t['frame_id'], 'frame_size_bytes': t['frame_size_bytes'], 'description': t.get('description') or '', 'version': str(self.d.get('version') or '1.0'), 'endianness': 'LittleEndian' if self.petit else 'BigEndian', 'fields': t['fields']}


def effet_auto(c, m):
    """Ce que la commande change à bord, deviné d'après son nom. Modifiable dans l'onglet Télécommandes."""
    n = c['name'].upper(); a = lambda x: re.search(x, n); L = [t for t in m.trames.values() if t['carte'] == c['board']]
    if a('PING|LINK|ECHO'): return {'type': 'aucun'}
    if a('ALLUM|IGNI') and a('INHIB|INTERD|STOP|ABORT|DISAB'): return {'type': 'inhiber'}
    if a('ALLUM|IGNI') and a('AUTOR|ENAB|ALLOW'): return {'type': 'autoriser'}
    if a('SEPAR|(^|_)SEP(_|$)'): return {'type': 'separation'}
    if len(m.vehicules) > 1 and a('LARG|DROP|RELEAS|(EJECT|FIRE).*(CANSAT|SAT)'): return {'type': 'largage'}
    if a('DISARM|DESARM'): return {'type': 'desarmer'}
    if a('(^|_)ARM'): return {'type': 'armer'}
    if a('FIRE|FEU|PYRO|PARA|DEPLOY|LARG|EJECT'): return {'type': 'feu'}
    if a('RESET|REBOOT|REDEM'): return {'type': 'redemarrer'}
    if a('TIMER|APOG|TEMPO') and c['params']: return {'type': 'minuteur'}
    if a('RATE|CADENCE|FREQ|HZ') and c['params'] and L: return {'type': 'cadence', 'apid': next((t['apid'] for t in L if t['id'] in (c.get('description') or '')), L[0]['apid'])}
    if a('MODE') and c['params']: return {'type': 'mode'}
    for mot, voulu in (('STOP|OFF|FIN|HALT', 'DONE|STOP|OFF|FINI|IDLE'), ('REC', 'REC|ON$'), ('START|ON|GO|DEBUT|ACQ', 'ACQ|RUN|START|^ON$|ACTI')):
        if not a(mot): continue
        for t in L:
            for f in t['champs']:
                if f.enum and deviner(f, t) == 'etat':
                    k = next((k for v in voulu.split('|') for k, x in f.enum.items() if re.search(v, x.upper())), None)
                    if k is not None: return {'type': 'champ', 'apid': t['apid'], 'champ': f.nom, 'valeur': k}
    return {'type': 'aucun'}


def modele(etages, cansat):
    """Fichier mission de départ pour plusieurs engins : une carte, une trame et un GPS par engin."""
    def trame_(apid, carte, id_, nom, hz, L, **plus):
        F, pos = [], 0
        for n_, typ, bits, unite, desc, *x in L: F.append({'name': n_, 'bit_offset': pos, 'bit_length': bits, 'data_type': typ, 'unit': unite, 'description': desc, **(x[0] if x else {})}); pos += bits
        return {'apid': apid, 'board': carte, 'role': 'nominal', 'frame_id': id_, 'frame_name': nom, 'frame_size_bytes': pos // 8, 'description': f'{nom}, émise à {hz} Hz.', **plus, 'fields': F}
    f = lambda x: {'transfer_function': x}; b = lambda n_, d: (n_, 'bool', 1, '-', d)
    def etat(L, avant, vol): return {'enum': {str(k): v for k, v in enumerate(L)}, 'flight_status': {'before': L[:avant], 'flight': L[avant:vol], 'after': L[vol:]}}
    gps = [('latitude', 'int32', 32, '°', 'Latitude GPS', {**f('value*1e-7'), 'gps_role': 'latitude'}), ('longitude', 'int32', 32, '°', 'Longitude GPS', {**f('value*1e-7'), 'gps_role': 'longitude'}), ('altitude', 'int16', 16, 'm', 'Altitude GPS au-dessus de la mer', {'gps_role': 'altitude'})]
    imu = [(f'{c}_{a.lower()}', 'int16', 16, u, f"{d}, axe {a}{' (vers l’ogive)' if a == 'X' else ''}", {**f(t), 'imu_role': r + a}) for c, u, d, r, t in (('acc', 'g', 'Accélération', 'accelerometer', 'value*0.01'), ('gyro', '°/s', 'Rotation', 'gyroscope', 'value*0.1')) for a in 'XYZ']
    quat = [(f'st_quat_{a.lower()}', 'int16', 16, '-', f"Quaternion d'attitude calculé à bord, {a}", {**f('value*0.0001'), 'imu_role': 'quaternion' + a}) for a in 'WXYZ']
    env = [('pression', 'uint16', 16, 'hPa', 'Pression statique', f('value*0.1')), ('batterie', 'uint8', 8, 'V', 'Tension de la batterie', f('value*0.05'))]
    t0 = [('temps_vol', 'uint16', 16, 's', 'Temps depuis le décollage', f('value*0.01'))]
    V, C, T, K, prevol, recup = [], [], [], [], [], []
    def tc(nom, code, carte, desc, critique=False, params=None): K.append({'name': nom, 'code': code, 'board': carte, **({'critical': True} if critique else {}), 'description': desc, **({'params': params} if params else {})})
    hz = lambda d, m: [{'name': 'frequence', 'data_type': 'uint8', 'unit': 'Hz', 'min': 1, 'max': m, 'default': d}]
    if etages:
        V += [{'id': 'ETAGE_1', 'label': 'Étage 1'}, {'id': 'ETAGE_2', 'label': 'Étage 2'}]; C += [{'id': 'SEQ1', 'label': 'Séquenceur étage 1', 'vehicle': 'ETAGE_1', 'address': 1}, {'id': 'SEQ2', 'label': 'Séquenceur étage 2', 'vehicle': 'ETAGE_2', 'address': 2}]
        T.append(trame_(1, 'SEQ1', 'TM_ETAGE1', "Vol de l'étage 1", 10, [('phase', 'uint8', 4, '-', "Phase de vol de l'étage 1", etat(['INIT', 'RAMPE', 'PROPULSION', 'BALISTIQUE', 'PARACHUTE', 'POSE'], 2, 5)), b('separe', 'Séparation faite'), b('pyro_arme', 'Pyrotechnie armée'), b('para_ouvert', 'Parachute sorti'), ('reserve', 'uint8', 1, '-', 'Réservé'), *t0, *gps, *imu, *env]))
        T.append(trame_(2, 'SEQ2', 'TM_ETAGE2', "Vol de l'étage 2", 10, [('phase', 'uint8', 4, '-', "Phase de vol de l'étage 2", etat(['INIT', 'RAMPE', 'PROPULSION_1', 'BALISTIQUE', 'PROPULSION_2', 'PARACHUTE', 'POSE'], 2, 6)), b('separe', 'Séparation confirmée'), b('allumage_autorise', 'Séparation, fenêtre de temps et assiette bonnes'), b('allumage_fait', 'Moteur 2 allumé'), b('pyro_arme', 'Pyrotechnie armée'), b('para_ouvert', 'Parachute sorti'), b('cansat_largue', 'CanSat largué') if cansat else ('reserve_1', 'uint8', 1, '-', 'Réservé'), ('reserve_2', 'uint8', 6, '-', 'Réservé'), *t0, *gps, *imu, *quat, ('inclinaison', 'uint8', 8, '°', 'Inclinaison sur la verticale'), *env], heading_reference='true'))
        for n_, x in ((1, 0), (2, 16)):
            tc(f'PING_E{n_}', 1 + x, f'SEQ{n_}', f"Test de liaison avec l'étage {n_}."); tc(f'ARM_PYRO_E{n_}', 2 + x, f'SEQ{n_}', f"Arme la pyrotechnie du parachute de l'étage {n_}.", True); tc(f'FIRE_PARA_E{n_}', 3 + x, f'SEQ{n_}', f"Ouvre le parachute de l'étage {n_}.", True)
        tc('INHIB_ALLUMAGE', 20, 'SEQ2', "Interdit l'allumage de l'étage 2.", True); tc('AUTOR_ALLUMAGE', 21, 'SEQ2', "Lève l'interdiction. N'allume rien : le séquenceur décide seul."); tc('SET_TX_RATE_E2', 22, 'SEQ2', 'Cadence de TM_ETAGE2.', params=hz(10, 20)); prevol += [{'tc': 'PING_E1'}, {'tc': 'PING_E2', 'delay_before_s': 1}, {'tc': 'AUTOR_ALLUMAGE', 'delay_before_s': 1}]; recup += [{'tc': 'SET_TX_RATE_E2', 'args': {'frequence': 1}}]; mere, mt = 'SEQ2', 2
    else:
        V.append({'id': 'FUSEE', 'label': 'Fusée'}); C.append({'id': 'SEQ', 'label': 'Séquenceur', 'vehicle': 'FUSEE', 'address': 1})
        T.append(trame_(1, 'SEQ', 'TM_FUSEE', 'Vol de la fusée', 10, [('phase', 'uint8', 4, '-', 'Phase de vol de la fusée', etat(['INIT', 'RAMPE', 'PROPULSION', 'BALISTIQUE', 'PARACHUTE', 'POSE'], 2, 5)), b('pyro_arme', 'Pyrotechnie armée'), b('para_ouvert', 'Parachute sorti'), b('cansat_largue', 'CanSat largué'), ('reserve', 'uint8', 1, '-', 'Réservé'), *t0, *gps, *imu, *quat, *env], heading_reference='true'))
        tc('PING', 1, 'SEQ', 'Test de liaison avec la fusée.'); tc('ARM_PYRO', 2, 'SEQ', 'Arme la pyrotechnie du parachute.', True); tc('FIRE_PARA', 3, 'SEQ', 'Ouvre le parachute de la fusée.', True); tc('SET_TX_RATE', 5, 'SEQ', 'Cadence de TM_FUSEE.', params=hz(10, 20)); prevol += [{'tc': 'PING'}]; recup += [{'tc': 'SET_TX_RATE', 'args': {'frequence': 1}}]; mere, mt = 'SEQ', 1
    if cansat:
        V.append({'id': 'CANSAT', 'label': 'CanSat'}); C.append({'id': 'CS', 'label': 'Calculateur CanSat', 'vehicle': 'CANSAT', 'address': 10})
        T.append(trame_(10, 'CS', 'TM_CANSAT', 'Vol du CanSat', 5, [('phase', 'uint8', 4, '-', 'Phase de vol du CanSat', etat(['A_BORD', 'LARGUE', 'PARACHUTE', 'POSE'], 1, 3)), b('para_ouvert', 'Parachute sorti'), ('reserve', 'uint8', 3, '-', 'Réservé'), ('compteur', 'uint16', 16, '-', 'Compteur de trames'), *gps, ('temperature_air', 'int16', 16, '°C', "Température de l'air", f('value*0.01')), ('co2', 'uint16', 16, 'ppm', 'Concentration en CO2'), ('humidite', 'uint8', 8, '%', 'Humidité relative', f('value*0.5')), *env]))
        tc('DROP_CANSAT', 30, mere, 'Largue le CanSat.', True); tc('PING_CS', 80, 'CS', 'Test de liaison avec le CanSat.'); tc('CS_SET_RATE', 81, 'CS', 'Cadence de TM_CANSAT.', params=hz(5, 10)); prevol += [{'tc': 'PING_CS', 'delay_before_s': 1}]; recup += [{'tc': 'CS_SET_RATE', 'args': {'frequence': 1}, 'delay_before_s': 1}]
    A = {t['board']: t['apid'] for t in T}; suivi = [(v['id'], v['label'], next(A[c['id']] for c in C if c['vehicle'] == v['id'])) for v in V]; serie = lambda ch: [{'apid': a, 'field': ch, 'label': l} for _, l, a in suivi]
    bilan = [{'apid': a, 'field': 'batterie', 'label': f'Batterie {l}', 'rules': [{'op': '>=', 'value': 7.4, 'level': 'ok'}, {'op': '>=', 'value': 7.0, 'level': 'pok'}]} for _, l, a in suivi] + [{'apid': a, 'field': 'latitude', 'label': f'GPS {l}', 'rules': [{'op': '!=', 'value': 0, 'level': 'ok'}]} for _, l, a in suivi]
    S = [{'id': 'tous.altitude', 'name': 'Altitude de tous les engins', 'type': 'timeseries', 'series': serie('altitude')}, *({'id': f'{i}.map', 'name': f'{l} · Trajectoire', 'type': 'map', 'apid': a} for i, l, a in suivi), *({'id': f'{i}.phase', 'name': f'{l} · Phase', 'type': 'states', 'series': [{'apid': a, 'field': 'phase'}]} for i, l, a in suivi),
         *({'id': f'{i}.chrono', 'name': f'{l} · Chrono', 'type': 'clock', 'vehicle': i} for i, l, a in suivi), *({'id': f'{i}.frise', 'name': f'{l} · Phases', 'type': 'phases', 'vehicle': i} for i, l, a in suivi), {'id': 'tete.attitude', 'name': f"{'Étage 2' if etages else 'Fusée'} · Attitude", 'type': 'attitude', 'apid': mt, 'source': 'embedded'}, {'id': 'tete.acc', 'name': f"{'Étage 2' if etages else 'Fusée'} · Accélération", 'type': 'timeseries', 'series': [{'apid': mt, 'field': f'acc_{x}'} for x in 'xyz']},
         {'id': 'tous.batterie', 'name': 'Batteries', 'type': 'timeseries', 'series': serie('batterie')}, {'id': 'tous.rssi', 'name': 'Liaison sol · RSSI', 'type': 'timeseries', 'series': serie('gs_rssi')}, {'id': 'go', 'name': 'Go / No-Go', 'type': 'checklist', 'series': bilan}, {'id': 'sequences', 'name': 'Séquences TC', 'type': 'sequences', 'sequences': ['PREVOL', 'RECUPERATION']}]
    ack = {**ACK_STANDARD, 'fields': [{**x, **({'enum': {str(k): v for k, v in (STATUTS if x['name'] == 'status' else DETAILS).items()}} if x['name'] in ('status', 'detail') else {})} for x in ACK_STANDARD['fields']]}
    return {'schema_version': 2, 'version': '1.0', 'mission': 'FX98', 'name': f"FX98, {'bi-étage' if etages else 'fusée'}{' et CanSat' if cansat else ''}", 'endianness': 'BigEndian', 'vehicles': V, 'boards': C, 'telemetry': [*T, ack], 'telecommands': {'format': 'NECTAR-TC-1', 'commands': K, 'sequences': [{'name': 'PREVOL', 'description': 'Vérifie la liaison avec chaque engin.', 'steps': prevol}, {'name': 'RECUPERATION', 'description': 'Cadence lente une fois au sol.', 'steps': recup}]}, 'synoptics': S}


def mission_wasp():
    """Mission de départ sans fichier : traceur WASP d'axpaul et une centrale inertielle."""
    def champs(L):
        o, pos = [], 0
        for nom, typ, unite, desc, *plus in L:
            n = TAILLES[typ] * 8; o.append({'name': nom, 'bit_offset': pos, 'bit_length': n, 'data_type': typ, 'unit': unite, 'description': desc, **(plus[0] if plus else {})}); pos += n
        return o, pos // 8
    g, ng = champs([('utc', 'uint32', 's', 'Heure GPS, secondes Unix'), ('latitude', 'float', '°', 'Latitude', {'gps_role': 'latitude'}), ('longitude', 'float', '°', 'Longitude', {'gps_role': 'longitude'}), ('altitude', 'float', 'm', 'Altitude GPS', {'gps_role': 'altitude'}), ('vitesse_sol', 'float', 'km/h', 'Vitesse horizontale GPS'), ('cap', 'float', '°', 'Cap de la route suivie'),
                    ('tension_batterie', 'uint16', 'V', 'Tension de la batterie', {'transfer_function': 'value*0.001'}), ('temperature', 'int16', '°C', "Température de l'alimentation", {'transfer_function': 'value*0.01'}), ('etat', 'uint8', '-', 'Bit 7 : position valide ; bits 4 à 0 : satellites')])
    phases = ['INIT', 'RAMPE', 'PROPULSION', 'MONTEE', 'BALISTIQUE', 'PARACHUTE', 'POSE']
    i, ni = champs([('temps_bord', 'uint32', 'ms', 'Temps depuis la mise sous tension'), ('phase', 'uint8', '-', 'Phase de vol', {'enum': {str(k): p for k, p in enumerate(phases)}, 'flight_status': {'before': phases[:2], 'flight': phases[2:6], 'after': phases[6:]}})]
                   + [(f'{c}_{a.lower()}', 'float', u, f'{d}, axe {a}' + (" (vers l'ogive, vertical au repos)" if a == 'X' and c == 'acc' else ''), {'imu_role': r + a}) for c, u, d, r in (('acc', 'm/s²', 'Accélération', 'accelerometer'), ('gyro', '°/s', 'Rotation', 'gyroscope'), ('mag', 'µT', 'Champ magnétique', 'magnetometer')) for a in 'XYZ'])
    e = ACK_STANDARD; e = {**e, 'fields': [{**f, **({'enum': {str(k): v for k, v in (STATUTS if f['name'] == 'status' else DETAILS).items()}} if f['name'] in ('status', 'detail') else {})} for f in e['fields']]}
    return {'schema_version': 2, 'version': '1.0', 'mission': 'FX1', 'name': 'Traceur WASP et centrale inertielle', 'endianness': 'LittleEndian', 'vehicles': [{'id': 'FUSEE', 'label': 'Fusée'}],
            'boards': [{'id': 'OBC', 'label': 'Ordinateur de bord', 'vehicle': 'FUSEE', 'address': 1}, {'id': 'WASP', 'label': 'Traceur GPS', 'vehicle': 'FUSEE', 'address': 63}],
            'telemetry': [{'apid': 1, 'board': 'OBC', 'role': 'nominal', 'frame_id': 'TM_IMU', 'frame_name': 'Centrale inertielle', 'frame_size_bytes': ni, 'fields': i}, {'apid': 63, 'board': 'WASP', 'role': 'nominal', 'frame_id': 'TM_WASP', 'frame_name': 'Traceur GPS WASP', 'frame_size_bytes': ng, 'fields': g}, e],
            'telecommands': {'format': 'NECTAR-TC-1', 'commands': [{'name': 'PING', 'code': 1, 'board': 'OBC', 'description': 'Test de liaison.'}, {'name': 'SET_TX_RATE', 'code': 17, 'board': 'OBC', 'description': 'Cadence de TM_IMU.', 'params': [{'name': 'rate', 'data_type': 'uint8', 'unit': 'Hz', 'min': 1, 'max': 50, 'default': 20}]},
                                          {'name': 'ARM_PYRO', 'code': 32, 'board': 'OBC', 'critical': True, 'description': 'Arme la pyrotechnie.'}, {'name': 'FIRE_PYRO', 'code': 33, 'board': 'OBC', 'critical': True, 'description': 'Ouvre le parachute.'}]}}


# ================================================================= Station sol
class Station:
    """Imite la station Nectar RX de Paul Miailhe (AT_GUIDE v1.6.2), plus AT+SEND de NECTAR-MC pour la montée des TC."""

    AIDE = ('AT             : Test link', 'AT+HELP or AT? : Print this help menu', 'AT+INFO or AT+VER : Print station identification', 'AT+SEND=<hex>  : Transmit a telecommand', 'AT+FREQ=<mhz>, AT+FREQ? : Active frequency', 'AT+SF=<6-12>, AT+SF? : Spreading Factor', 'AT+BW=<khz>, AT+BW? : Bandwidth',
            'AT+CRC=<0|1>[,0|1], AT+CRC? : Hardware CRC', 'AT+FMT=<0-3>, AT+FMT? : Output format (0=No GSFLAG, 1=GS 0x3F, 2=GS 0x03, 3=GS 0x00)', 'AT+TIME=<epoch>, AT+TIME? : RTC time', 'AT+RSSI?, AT+SNR?, AT+SIG?, AT+ERR? : Last packet', 'AT+CFG         : Get detailed configuration', 'AT+SAVE, AT+RESET : NVS')

    def __init__(self): self.fmt = 2; self.usine(); self.nvs = dict(self.c); self.err = 0; self.rssi, self.snr = -60.0, 9.0; self.decalage = 0; self.muette = 0.0

    def usine(self): self.c = {'freq': 869.525, 'sf': 8, 'bw': 250.0, 'crc': 1, 'mode': 0}

    def emballer(self, mot, donnees):
        """Trame telle que la station la rend au PC, selon AT+FMT."""
        if self.fmt == 3: return trame(mot, donnees)
        if self.fmt == 2: return trame(mot, donnees, self.rssi, self.snr)
        rs = struct.pack('<bbI', max(-128, min(127, round(self.rssi))), max(-128, min(127, round(self.snr * 4))), int(time.time() + self.decalage))
        t = struct.pack('<BHBB', 0xEB, mot, 0x3F, len(donnees)) + donnees + rs if self.fmt == 1 else struct.pack('<BHB', 0xEB, mot, len(donnees)) + donnees
        return t + struct.pack('<H', crc16(t)) + (b'\n' if self.fmt == 0 else b'')

    def commande(self, ligne, envoyer):
        """Lignes de réponse à une commande AT. envoyer(octets) fait partir une télécommande vers le bord."""
        x = ligne.strip().upper(); c = self.c
        if not x.startswith('AT') or time.monotonic() < self.muette: return []
        k, eg, v = x.partition('=')
        if k == 'AT+SEND' and eg:
            try: b = bytes.fromhex(v)
            except ValueError: b = b''
            if not 0 < len(b) <= 264: return ['ERROR: Invalid hex payload']
            j = envoyer(b); return ['ERROR: TX failed'] if j and j['etat'] == 'station' else ['OK']
        if len(x) > 63: return ['ERROR: Command too long (max 63 chars)']
        lire = {'AT': None, 'AT+FREQ?': f"+FREQ: {c['freq']:.3f}", 'AT+SF?': f"+SF: {c['sf']}", 'AT+BW?': f"+BW: {c['bw']:.1f}", 'AT+CRC?': f"+CRC: {c['crc']},{c['mode']}", 'AT+FMT?': f'+FMT: {self.fmt}', 'AT+TIME?': f'+TIME: {int(time.time() + self.decalage)}', 'AT+RSSI?': f'+RSSI: {self.rssi:.1f}', 'AT+SNR?': f'+SNR: {self.snr:.1f}',
                'AT+SIG?': f'+SIG: RSSI={self.rssi:.1f},SNR={self.snr:.1f}', 'AT+ERR?': f'+ERR: {self.err}', 'AT+INFO': '+INFO: NECTAR RX STATION,FW=1.6.2,Band=868', 'AT+VER': '+INFO: NECTAR RX STATION,FW=1.6.2,Band=868'}
        if x in lire: return [lire[x], 'OK'] if lire[x] else ['OK']
        if x in ('AT+HELP', 'AT?'): return ['--- Available AT Commands ---', *self.AIDE, '-----------------------------', 'OK']
        if x in ('AT+CFG', 'AT+STATUS'):
            return ['--- Nectar RxStation Configuration ---', 'Firmware Version  : 1.6.2 (simulated)', f"Frequency         : {c['freq']:.3f} MHz", f"Spreading Factor  : SF{c['sf']}", f"Bandwidth         : {c['bw']:.1f} kHz", 'Hardware CRC      : ' + (('ON (CCITT)', 'ON (IBM)')[c['mode']] if c['crc'] else 'OFF'), f'Output Format     : {self.fmt}', 'SD Card           : OFFLINE', '-----------------------------------', 'OK']
        if x == 'AT+SAVE': self.nvs = dict(c); return ['OK']
        if x == 'AT+RESET': self.usine(); self.nvs = dict(self.c); self.fmt = 2; self.muette = time.monotonic() + 2; return ['OK']
        if x == 'AT+LIST' or k == 'AT+DUMP' and eg: return ['ERROR: SD card offline']
        n = nombre(v.split(',')[0]) if eg else None
        if eg and k == 'AT+FREQ':
            if n is None or not 863 <= n <= 870: return ['ERROR: Out of limits [863.0 - 870.0] MHz']
            c['freq'] = n; return ['OK']
        if eg and k == 'AT+SF':
            if n is None or not 6 <= n <= 12: return ['ERROR: SF must be between 6 and 12']
            c['sf'] = int(n); return ['OK']
        if eg and k == 'AT+BW':
            if n is None or n <= 0: return ['ERROR: Bandwidth must be greater than 0']
            c['bw'] = n; return ['OK']
        if eg and k == 'AT+CRC':
            m = v.split(',')
            if m[0] not in ('0', '1'): return ['ERROR: CRC must be 0 (Disabled) or 1 (Enabled) with optional mode: AT+CRC=<0|1>[,0|1]']
            if len(m) > 1 and m[1] not in ('0', '1'): return ['ERROR: CRC mode must be 0 (CCITT) or 1 (IBM)']
            c['crc'] = int(m[0]); c['mode'] = int(m[1]) if len(m) > 1 else 0; return ['OK']
        if eg and k == 'AT+FMT':
            if v not in ('0', '1', '2', '3'): return ['ERROR: Format must be 0 (No GSFLAG), 1 (GS 0x3F), 2 (GS 0x03) or 3 (GS 0x00)']
            self.fmt = int(v); return ['OK']
        if eg and k == 'AT+TIME' and n is not None: self.decalage = n - time.time(); return ['OK']
        return [f"ERROR: Unknown AT command '{ligne.strip()}'"]


class Lecteur:
    """Découpe ce qui arrive du sol : lignes AT, ou télécommandes binaires EB 90."""

    def __init__(self): self.b = b''

    def lire(self, d):
        self.b += d; o = []
        while self.b:
            b = self.b
            if b[:2].upper() == b'AT':
                n = min((i for i in (b.find(b'\r'), b.find(b'\n')) if i >= 0), default=-1)
                if n < 0:
                    if len(b) > 1200: self.b = b''
                    break
                o.append(('at', b[:n].decode('ascii', 'replace'))); self.b = b[n + 1:]
            elif b[:2] == b'\xeb\x90':
                if len(b) < 7 or len(b) < 9 + b[6]: break
                o.append(('tc', b[:9 + b[6]])); self.b = b[9 + b[6]:]
            elif b[:1] in (b'\xeb', b'A', b'a') and len(b) == 1: break
            else: self.b = b[1:]
        return o


# ======================================================================== Bord
REGLAGES = {'lat': 43.218436, 'lon': -0.047333, 'alt': 430.0, 'azimut': 223.0, 'vent': None, 'vent_de': 270.0, 'para': 'auto', 'avant': 30.0, 'boucle': False, 'bruit': True, 'axe': 'auto', 'pleine': 16.0, 'roulis': 1.0, 'gps_hz': 10.0, 'perte_gps': False, 'perte': 0.0, 'crc_faux': 0.0, 'perte_tc': 0.0, 'delai_tc': 0.3}
BORNES = {'lat': (-85, 85), 'lon': (-180, 180), 'alt': (-400, 6000), 'azimut': (0, 360), 'vent': (0, 40), 'vent_de': (0, 360), 'avant': (0, 3600), 'pleine': (1, 1000), 'roulis': (-20, 20), 'gps_hz': (0.1, 20), 'perte': (0, 95), 'crc_faux': (0, 95), 'perte_tc': (0, 100), 'delai_tc': (0, 60)}
NOMS = {'lat': 'Latitude', 'lon': 'Longitude', 'alt': 'Altitude du sol', 'azimut': 'Azimut de tir', 'vent': 'Vent', 'vent_de': 'Direction du vent', 'avant': 'Attente sur rampe', 'pleine': 'Pleine échelle', 'roulis': 'Roulis', 'gps_hz': 'Cadence du GPS', 'perte': 'Trames perdues', 'crc_faux': 'CRC faux', 'perte_tc': 'TC perdues', 'delai_tc': "Délai d'exécution"}
CHOIX = {'para': ('auto', 'tc', 'jamais'), 'axe': ('auto', 'X', 'Y', 'Z')}


# Ce qu'une carte peut faire de travers en recevant une télécommande.
PANNES = {'normal': '', 'refus': 'Refusée', 'echec': "Acceptée, puis échec à l'exécution", 'bloquee': 'Acceptée, puis plus rien', 'muet': 'Sans réponse et sans effet', 'sans_accuse': 'Exécutée sans accusé', 'menteuse': 'Accusée exécutée sans avoir rien fait', 'lente': 'Exécutée en retard', 'station': 'La station a répondu ERROR, rien n\'est parti'}


def panne_valide(o, m):
    p = {'type': 'normal', 'quand': 'toujours', 'detail': 7 if o.get('type') == 'echec' else 5, 'delai': 10.0, **{k: v for k, v in o.items() if k in ('type', 'quand', 'detail', 'delai')}}; d = nombre(p['delai'])
    if p['type'] not in PANNES or p['quand'] not in ('toujours', 'une', 'moitie'): raise Erreur('Panne inconnue.')
    if d is None or not 0 <= d <= 600: raise Erreur('Retard : il faut un nombre de 0 à 600 secondes.')
    p['delai'] = d; p['detail'] = int(p['detail'])
    if p['detail'] not in m.motifs(): raise Erreur('Motif inconnu.')
    return p


def reglages(o, base=None):
    r = {**(base or REGLAGES), **{k: v for k, v in o.items() if k in REGLAGES and (v not in (None, '') or k == 'vent')}}
    for k, (a, b) in BORNES.items():
        if k == 'vent' and r[k] in (None, ''): r[k] = None; continue
        v = nombre(r[k])
        if v is None or not a <= v <= b: raise Erreur(f'{NOMS[k]} : il faut un nombre de {a} à {b}.')
        r[k] = v
    for k, c in CHOIX.items():
        if r[k] not in c: raise Erreur(f'Valeur inconnue pour {k}.')
    return r


def quaternion(X, Y, Z):
    """Quaternion corps vers local à partir des axes du capteur exprimés dans le repère local."""
    a, b, c, d, e, f, g, h, i = X[0], Y[0], Z[0], X[1], Y[1], Z[1], X[2], Y[2], Z[2]; t = a + e + i
    if t > 0: s = math.sqrt(t + 1) * 2; q = s / 4, (h - f) / s, (c - g) / s, (d - b) / s
    elif a > e and a > i: s = math.sqrt(1 + a - e - i) * 2; q = (h - f) / s, s / 4, (b + d) / s, (c + g) / s
    elif e > i: s = math.sqrt(1 + e - a - i) * 2; q = (c - g) / s, (b + d) / s, s / 4, (f + h) / s
    else: s = math.sqrt(1 + i - a - e) * 2; q = (d - b) / s, (c + g) / s, (f + h) / s, s / 4
    return q


# ======================================================================= Engins
ROLES = {'fusee': 'Fusée', 'etage1': 'Étage 1', 'etage2': 'Étage 2', 'cansat': 'CanSat largué'}
# Réglages propres à chaque engin. Vide : la valeur vient des StabTraj ou d'une estimation.
PARAMETRES = {'fusee': (), 'etage1': ('t_sep', 'masse', 't_para', 'v_desc'), 'etage2': ('delai', 'masse', 'poussee', 'duree', 't_para', 'v_desc'), 'cansat': ('t_largage', 'delai', 'v_desc')}
BORNES_E = {'t_sep': (.5, 120, 'Séparation'), 'masse': (.05, 300, 'Masse'), 't_para': (.5, 900, 'Parachute'), 'v_desc': (1, 60, 'Descente'), 'delai': (0, 60, 'Délai'), 'poussee': (1, 30000, 'Poussée'), 'duree': (.1, 60, 'Durée de poussée'), 't_largage': (.5, 900, 'Largage')}
# Ce qui peut rater, par engin : le premier choix est le vol prévu.
RATES = {'para': ('auto', 'tc', 'jamais'), 'sep': ('auto', 'tc', 'jamais'), 'allumage': ('auto', 'rate', 'attitude'), 'largage': ('auto', 'tc', 'jamais')}
RATES_DE = {'fusee': ('para',), 'etage1': ('sep', 'para'), 'etage2': ('allumage', 'para'), 'cansat': ('largage', 'para')}
TOLERANCE = 20                  # degrés d'écart d'assiette au-delà desquels l'étage 2 ne s'allume pas


def role_auto(id_, nom):
    n = f'{id_} {nom}'.upper(); a = lambda m: re.search(m, n)
    if a(r'CAN.?SAT|SATELLITE|LARGU|CHARGE|PAYLOAD|SONDE|\bCS\b'): return 'cansat'
    if a(r'[ÉE]TAGE[ _]?(2|SUP|HAUT)|STAGE[ _]?2|\bE2\b|SUSTAINER|\bBETA\b|(SECOND|DEUXI|2E?)[^ ]* [ÉE]TAGE'): return 'etage2'
    if a(r'[ÉE]TAGE[ _]?(1|INF|BAS)|STAGE[ _]?1|\bE1\b|BOOSTER|\bALPHA\b|(PREMIER|1ER) [ÉE]TAGE'): return 'etage1'
    return 'fusee'


class Engin:
    """Un véhicule du fichier mission : son vol, ses capteurs, sa pyrotechnie et sa radio."""

    def __init__(self, id_, nom, role, h):
        self.id, self.nom, self.role, self.stab, self.station, self.voie, self.vol = id_, nom, role, None, None, '', None; self.par = {}; self.modes = {k: 'auto' for k in RATES}; self.zero(h)

    def zero(self, h):
        self.arme = self.feu = self.perdu = False; self.minuteur = self.q = self.fix = None; self.biais = [h.gauss(0, s) for s in (.08, .08, .08, .6, .6, .6, 1.5, 1.5, 1.5)]; self.dgps = [0.0, 0.0, 0.0]; self.sats = 11; self.gps_perdu = self.gps_nul = self.coupure = -1.0; self.vue = 1; self.inhibe = False


class Simulation:
    """Le bord : une horloge à événements, les engins, leurs cartes, leurs trames et leurs réponses aux télécommandes."""

    def __init__(self, stab, mission, r=None, sortie=None, graine=1):
        self.stab, self.r, self.sortie = stab, reglages(r or {}), sortie or (lambda o, g=None: None); self.h = random.Random(graine); self.station = Station(); self.etat = 'arret'; self.pause = False
        self.u = self.t = 0.0; self.epoque = time.time(); self.agenda = []; self._n = 0; self.serie = 0; self.memo = {}; self.fait = {}; self.force = {}; self.plan = {}; self.N = {}; self.trace = []; self.scenario = None; self.actions = []; self.attendus = []; self.joue = False; self.id0 = self.id_session = 0; self.par_apid = {}
        self.evenements, self.journal, self.version, self.num = [], [], 0, 0; self.engins = {}; self.charger(mission)

    # --- configuration
    def charger(self, m):
        self.scenario = None; self.actions = []; self.attendus = []; self.trace = []; self.m = m; self.conf = {}; self.effets = {}; self.reponses = {}; self.etapes = {}; self.vpannes = 0; self.eteintes = set(); self._engins()
        for c in m.tc.values(): self.effets[c['code']] = effet_auto(c, m); self.reponses[c['code']] = panne_valide({}, m)
        for a, t in m.trames.items():
            q = re.search(r'(\d+(?:[.,]\d+)?)\s*Hz', t['desc']); hz = nombre(q[1]) if q else None
            if hz is None:
                c = next((c for k, c in m.tc.items() if self.effets[k].get('type') == 'cadence' and self.effets[k].get('apid') == a), None); hz = nombre(c['params'][0].get('default')) if c else None
            imu = any(c.imu for c in t['champs']); axe = 'X'
            for c in t['champs']:
                if c.imu and c.imu[-1] in 'XYZ' and re.search(r'vertical|longitudinal|ogive|roulis|axe fus', c.desc.lower()) and not c.imu.startswith('quat'): axe = c.imu[-1]; break
            self.conf[a] = {'hz': max(0.1, min(100.0, hz or (20.0 if imu else 1.0))), 'actif': True, 'axe': axe, 'champs': {c.nom: {'source': deviner(c, t), 'valeur': None} for c in t['champs']}}
            for c in t['champs']:
                k = self.conf[a]['champs'][c.nom]
                if k['source'] == 'batterie':       # une ou deux cellules LiPo, selon la jauge déclarée ou ce que le champ sait porter
                    j = next((s for s in m.d.get('synoptics') or [] if s.get('type') == 'gauge' and any(x.get('apid') == a and x.get('field') == c.nom for x in s.get('series') or [])), None); k['valeur'] = 4.05 if j and j.get('max', 99) <= 4.5 else 7.9
                if k['source'] == 'constante': k['valeur'] = 0
        self.defaut = copy.deepcopy(self.conf); self._zero(); self._prevoir(); self._planifier()

    def _engins(self, roles=None):
        """Un engin par véhicule du fichier mission, en gardant les réglages de ceux qui restent."""
        o, vus = {}, set()
        for id_, nom in self.m.vehicules.items():
            g = self.engins.get(id_); role = (roles or {}).get(id_) or (g.role if g and roles is not None else role_auto(id_, nom))
            if role in vus and role != 'cansat': role = 'fusee' if 'fusee' not in vus and not vus & {'etage1', 'etage2'} else 'cansat'
            vus.add(role); n = Engin(id_, nom, role, self.h)
            if g and g.role == role: n.par, n.modes, n.stab = g.par, g.modes, g.stab
            o[id_] = n
        if vus & {'etage1', 'etage2'}:                      # une fusée ne peut pas être à la fois entière et en étages
            for g in o.values(): g.role = 'cansat' if g.role == 'fusee' else g.role
        if not vus & {'fusee', 'etage1', 'etage2'}: next(iter(o.values())).role = 'fusee'
        self.engins = o; de = lambda r: next((g for g in o.values() if g.role == r), None); self.bi = bool(de('etage1') or de('etage2')); self.e1, self.e2 = (de('etage1') or Engin('', 'Étage 1', 'etage1', self.h), de('etage2') or Engin('', 'Étage 2', 'etage2', self.h)) if self.bi else (None, None)
        self.tete = de('fusee') or de('etage2') or de('etage1'); self.cansats = [g for g in o.values() if g.role == 'cansat']; self.plusieurs = len(o) > 1; self.tete.modes['para'] = self.r['para']; self.memo = {}

    def engin(self, carte): return self.engins[self.m.cartes[carte]['vehicle']]

    def _au_sol(self, quoi):
        if self.etat in ('vol', 'sol', 'compte'): raise Erreur(f'{quoi} : ramenez d\'abord la fusée sur la rampe.')

    def regler_engin(self, id_, o):
        """Rôle, réglages et ratés d'un engin."""
        if id_ not in self.engins: raise Erreur('Engin inconnu.')
        g = self.engins[id_]
        if 'role' in o:
            self._au_sol('Changer de rôle')
            if o['role'] not in ROLES: raise Erreur('Rôle inconnu.')
            r = {k: x.role for k, x in self.engins.items()}; autre = next((k for k, x in r.items() if x == o['role'] and k != id_), None)
            if autre and o['role'] != 'cansat': r[autre] = r[id_]
            r[id_] = o['role']; self._engins(r)
        for k, v in (o.get('par') or {}).items():
            self._au_sol('Changer ce réglage')
            if k not in PARAMETRES[g.role]: raise Erreur('Réglage inconnu.')
            if v in (None, ''): g.par.pop(k, None); continue
            a, b, n = BORNES_E[k]; x = nombre(v)
            if x is None or not a <= x <= b: raise Erreur(f'{g.nom}, {n.lower()} : il faut un nombre de {a:g} à {b:g}.')
            g.par[k] = x
        for k, v in (o.get('rates') or {}).items():
            if k not in RATES_DE[g.role] or v not in RATES[k]: raise Erreur('Raté inconnu.')
            if v != g.modes[k]: self._noter('rate', engin=id_, quoi=k, valeur=v)
            g.modes[k] = v
            if g is self.tete and k == 'para': self.r['para'] = v
        if 'par' in o or 'role' in o: self._prevoir()
        self._planifier()

    def _zero(self):
        self.etats = {(a, c.nom): min(c.enum, default=0) for a, t in self.m.trames.items() for c in t['champs']}; self.modes = {}; self.exp_hz = 10.0; self.echant = 0.0
        self.compte = {a: 0 for a in self.m.trames}; self.muettes = {}; self.boot = {c: self.u for c in self.m.cartes}; self.der = {}; self.nb = {'tm': 0, 'ack': 0, 'perdues': 0, 'tc': 0}; self.par_apid = {}; self.figees = {}; self.suivi = {}; self._neuf()
        for g in self.engins.values(): g.zero(self.h)

    def _neuf(self):
        """Fusée assemblée sur sa rampe : rien n'est encore arrivé."""
        self.fait = {}; self.force = {}
        for g in [*self.engins.values(), *(x for x in (self.e1, self.e2) if x and not x.id)]: g.arme = g.feu = g.perdu = g.inhibe = False; g.vue = 1

    def regler(self, o):
        r = reglages(o, self.r); vol = any(r[k] != self.r[k] for k in ('lat', 'lon', 'alt', 'azimut', 'vent', 'vent_de', 'roulis'))
        if vol and self.etat in ('vol', 'sol', 'compte'): raise Erreur('Le point de tir, le vent et le roulis se changent sur la rampe, pas en vol.')
        for k in ('perte', 'crc_faux', 'perte_tc', 'perte_gps', 'para'):
            if r[k] != self.r[k]: self._noter('reglage', quoi=k, valeur=r[k])
        self.r = r; self.tete.modes['para'] = r['para']
        if vol: self.memo = {}; self._prevoir()
        if vol or 'para' in o: self._planifier()

    def renommer(self, nom):
        if self.etat in ('vol', 'compte'): raise Erreur('Le nom de la mission se change au sol, pas en vol.')
        self.m = self.m.renommer(nom); self.dire(f'La mission s\'appelle maintenant {self.m.id}.')
        for id_, g in self.engins.items(): g.nom = self.m.vehicules[id_]

    def changer_stab(self, s, id_=None):
        """Range un StabTraj : celui qui part de la rampe est la fusée entière, ceux qui commencent en l'air sont des étages."""
        self._au_sol('Changer de StabTraj')
        if id_:
            g = self.engins.get(id_)
            if not g or g.role not in ('etage1', 'etage2'): raise Erreur('Seul un étage a son propre StabTraj.')
            if not s.en_vol: raise Erreur(f"{s.fichier} part de la rampe. Le StabTraj d'un étage commence à la séparation : mettez le temps, l'altitude, la portée et la vitesse de ce moment dans Trajecto, cases H42 à K42.")
        elif s.en_vol:
            if not self.bi: raise Erreur(f"{s.fichier} commence déjà en vol, à {s.z[0]:.0f} m : c'est le StabTraj d'un étage. Choisissez d'abord un modèle bi-étage.")
            g = self.e2 if s.allumage is not None else self.e1
        else: g = None
        if g: g.stab = s; g.par = {k: v for k, v in g.par.items() if k in ('v_desc', 't_para')}; self.e1.par.pop('t_sep', None); ou = g.nom
        else: self.stab = s; ou = 'Fusée complète' if self.bi else ''
        self.memo = {}; self._prevoir(); self._planifier(); return ou

    # --- vol prévu
    def _corps(self, cle, faire):
        if cle not in self.memo:
            if len(self.memo) > 40: self.memo = {}
            self.memo[cle] = faire()
        return self.memo[cle]

    def _entier(self): return self._corps(('entier',), lambda: Vol(self.stab, self.r))

    def _ouvert(self, cle, v, t):
        if t is None: return cle, v
        cle = (*cle, round(t, 2)); return cle, self._corps(cle, lambda: v.sous_parachute(t))

    def _prevoir(self):
        """Instants du vol nominal, sur lesquels les minuteries sont réglées avant le tir."""
        s, N = self.stab, {}; V0 = self._entier(); self.avis = []; ap = lambda v: round(v.apogee()[0] + .5, 1)
        N['tete'] = s.t_para if s.para else None; N['v_tete'] = math.sqrt(G0 / s.k_para) if s.k_para else None
        if self.bi:
            e1, e2 = self.e1, self.e2; loins = {}
            for g in (e2, e1):
                f = g.stab
                if not f: continue
                c = _mix(V0.d, f.x[0], (0, 0, 1), f.z[0]); iv = V0.apogee()[0]; i = min(range(0, max(2, round(iv / PAS))), key=lambda i: math.dist(V0.base[0][i], c)); loins[g.role] = V0, i, c
                g.colle = round(i * PAS, 2)       # début du tableau de cet étage, en temps de vol
            f, repere = e2.stab, s.sat['t'] if s.sat and s.fin_poussee * .9 < s.sat['t'] < s.t_apogee * .8 else None       # satellite de masse nulle, posé à la séparation pour en lire les conditions
            avant = e1.colle if e1.stab else repere; attente = (f.t[0] or e2.colle) - (e1.stab.t[0] or e1.colle if e1.stab else repere) if f and f.allumage is not None and avant is not None else 0
            if not f: s0 = avant if avant is not None else round(s.fin_poussee + .5, 1)
            elif attente > .1:        # l'étage 2 est décrit à partir de son allumage, plus tard que la séparation
                s0 = avant; e2.colle = round(s0 + attente, 2); m, sc, _ = self._masses(e2); v = self._corps(('attente', round(s0, 2), m), lambda: Suite(V0, s0, k=.5 * 1.225 * sc / m)); loins['etage2'] = v, v.indice(e2.colle), loins['etage2'][2]
            else: s0 = e2.colle
            for g in (e2, e1):
                if not g.stab: continue
                v, i, c = loins[g.role]; loin = math.dist(v.base[0][i], c); dv = abs(math.sqrt(_d(v.base[1][i], v.base[1][i])) - g.stab.v0)
                if loin > 60 or dv > 15: self.avis.append(f"{g.stab.fichier} ne prolonge pas bien la fusée complète : au plus près, {loin:.0f} m et {dv:.0f} m/s d'écart.")
            ts = e1.par.get('t_sep') or s0
            N['sep'] = ts; N['delai'] = e2.par.get('delai', max(0.0, round(f.allumage - f.t[0] + e2.colle - s0, 2)) if f and f.allumage is not None else 1.0); N['all'] = None if f and f.allumage is None else ts + N['delai']
            for g, a in ((e1, None), (e2, N['all'])):
                v = Suite(V0, ts, **self._modele(g, ts, a)); f = g.stab; N[g.role] = g.par.get('t_para') or (round(f.t_para - f.t[0] + g.colle + ts - s0, 1) if f and f.para else ap(v)); N['ap_' + g.role] = v.apogee(); N['v_' + g.role] = math.sqrt(G0 / v.k_para) if v.k_para else None
                if g is e2: vt = v
        else: vt = V0
        self.sat = s.sat        # colonne satellite du StabTraj : le CanSat. En bi-étage, elle est dans le fichier de l'étage 2, ou dans celui de la fusée complète si elle n'y marque pas la séparation
        if self.bi:
            f = e2.stab; self.sat = {**f.sat, 't': round(f.sat['t'] - f.t[0] + e2.colle + ts - s0, 2)} if f and f.sat and f.sat['v'] else s.sat if s.sat and s.sat['v'] and s.sat['t'] != repere else None
        for g in self.cansats: N['lar', g.id] = g.par.get('t_largage') or (self.sat['t'] if self.sat else (N['etage2'] if self.bi else N['tete']) or ap(vt))
        self.N = N

    def _masses(self, g):
        """(masse, S·Cx, estimé ou non) d'un étage seul."""
        f, s = g.stab, self.stab; un = g.role == 'etage1'
        if f and f.s_ref and f.cx and f.masse_totale: return g.par.get('masse', f.masse_totale), f.s_ref * f.cx, False
        return g.par.get('masse', round((s.masse_totale or 5.0) * (.55 if un else .45), 2)), (s.s_ref or .008) * (s.cx or .5) * (1.25 if un else .7), True

    def _modele(self, g, ts, a, ecart=0.0):
        """Comment vole un étage après la séparation : son StabTraj si le vol est celui prévu, sinon un calcul avec ses caractéristiques."""
        f = g.stab; m, sc, _ = self._masses(g); vd = g.par.get('v_desc'); kp = G0 / vd ** 2 if vd else f.k_para if f and f.k_para else G0 / 100
        prevu = f and not ecart and 'masse' not in g.par and abs(ts - g.colle) < .06 and (f.allumage is None if a is None else f.allumage is not None and abs(a - ts - (f.allumage - f.t[0])) < .02)
        if prevu: return {'table': f, 'k_para': kp}
        acc = None
        if a is not None:
            d = a - ts
            if f and f.allumage is not None and 'poussee' not in g.par:
                T = [t - f.allumage for t in f.t]; P = f.poussee; b = f.extinction - f.allumage; mf = min(m, (f.masse or m) + (f.sat['m'] if f.sat else 0.0))       # StabTraj donne la masse vide sans le satellite
                def acc(e):
                    x = e - d
                    if x < 0 or x > b + .1: return 0.0
                    i = max(1, min(len(T) - 1, next((i for i, t in enumerate(T) if t > x), 1))); return max(0.0, P[i - 1] + (P[i] - P[i - 1]) * (x - T[i - 1]) / (T[i] - T[i - 1])) / (m - (m - mf) * max(0, min(1, x / b)))
            else:
                F, b = g.par.get('poussee', 350.0), g.par.get('duree', 1.6); acc = lambda e: F / m * min(1.0, (e - d) / .05, (d + b - e) / .15) if d < e < d + b else 0.0
        return {'k': .5 * 1.225 * sc / m, 'acc': acc, 'k_para': kp, 'ecart': ecart}

    def _quand(self, cle, prevu, mode='auto'):
        """Instant d'un événement : celui où il a eu lieu, celui qu'une télécommande impose, sinon celui prévu."""
        if cle in self.fait: return self.fait[cle]
        if cle in self.force: return self.force[cle]
        return prevu if mode == 'auto' and prevu is not None and (self.etat not in ('vol', 'sol') or prevu > self.t) else None

    def _planifier(self):
        """Recalcule la suite du vol de chaque engin. Ce qui a déjà eu lieu ne change pas."""
        P, R = {}, []; ch = lambda g: self._quand(('para', g.id), g.minuteur or self.N.get(g.role if self.bi else 'tete'), g.modes['para']) if not g.perdu else None
        V0, c0 = self._entier(), ('entier',); self.sep = None
        if not self.bi:
            g = self.tete; tp = ch(g); c, v = self._ouvert(c0, V0, tp); g.vol = v
            if v.t_ouv is not None: P['para', g.id] = tp
            elif self.N['tete'] and g.modes['para'] != 'auto': R.append((g.minuteur or self.N['tete'], ('rp', g.id), self._de(g, 'Le parachute ne s\'est pas ouvert à l\'heure prévue.')))
            mere = c, v
        else:
            e1, e2 = self.e1, self.e2; sep = self._quand('sep', self.N['sep'], e1.modes['sep']); t1, t2 = ch(e1), ch(e2); avant = [x for x in (t1, t2) if x is not None and (sep is None or x <= sep)]
            if sep is None: R.append((self.N['sep'], 'rs', 'Séparation ratée : les étages restent solidaires.'))
            if avant or sep is None:
                c, v = self._ouvert(c0, V0, min(avant) if avant else None); e1.vol = e2.vol = v; mere = c, v
                for g, t in ((e1, t1), (e2, t2)):
                    if t is not None and v.t_ouv is not None: P['para', g.id] = t
                if self.N['all'] and sep is None: R.append((self.N['all'], 'ra', 'Allumage de l\'étage 2 interdit : pas de séparation confirmée.'))
            else:
                self.sep = P['sep'] = sep; k = e2.modes['allumage']; ec = TOLERANCE + 14 if k == 'attitude' else 0; a = self._quand('all', sep + self.N['delai'] if self.N['all'] else None, 'inhibe' if e2.inhibe else k)
                if a is not None and a <= sep: a = None
                if a is not None: P['all'] = a
                elif self.N['all']: R.append((sep + self.N['delai'], 'ra', 'Allumage de l\'étage 2 inhibé par télécommande.' if e2.inhibe else f'Allumage de l\'étage 2 interdit : assiette trop loin du nominal, tolérance {TOLERANCE}°.' if ec else 'Ordre d\'allumage donné, le moteur de l\'étage 2 ne part pas.'))
                for g, t, x in ((e1, t1, None), (e2, t2, a)):
                    cl = (*c0, g.role, round(sep, 2), x and round(x, 2), ec if g is e2 else 0, tuple(sorted(g.par.items()))); c, v = self._ouvert(cl, self._corps(cl, lambda: Suite(V0, sep, **self._modele(g, sep, x, ec if g is e2 else 0))), t); g.vol = v; mere = c, v
                    if v.t_ouv is not None: P['para', g.id] = t
            for g in (e1, e2):
                if ('para', g.id) not in P and g.modes['para'] != 'auto': R.append((g.minuteur or self.N[g.role], ('rp', g.id), self._de(g, 'Le parachute ne s\'est pas ouvert à l\'heure prévue.')))
        for g in self.cansats:
            cle = 'lar', g.id; t = self._quand(cle, self.N[cle], g.modes['largage']); c, v = mere
            if t is not None and t < v.fin - .3 and not (v.t_sol and t >= v.t_sol):
                P[cle] = t; vd = g.par.get('v_desc') or self.sat and self.sat['v'] or 8.0; tp = self._quand(('para', g.id), t + g.par.get('delai', 1.0), g.modes['para']); cl = (*c, 'can', g.id, round(t, 2), vd)
                b = self._corps(cl, lambda: Suite(v, t, k=G0 / 28 ** 2, k_para=G0 / vd ** 2, culbute=5.0, a_bord=True)); g.vol = self._ouvert(cl, b, max(tp, t + .02) if tp is not None else None)[1]
                if g.vol.t_ouv is not None: P['para', g.id] = max(tp, t + .02)
                elif tp is None: R.append((t + g.par.get('delai', 1.0), ('rp', g.id), self._de(g, 'Le parachute ne s\'est pas ouvert à l\'heure prévue.')))
            else:
                g.vol = self._corps((*c, 'bord'), lambda: self._embarque(v)); R.append((self.N[cle], ('rl', g.id), self._de(g, 'Largage raté : il reste à bord.')))
        self.plan = P; self.rates = R; self.serie += 1

    @staticmethod
    def _embarque(v): o = copy.copy(v); o.phase = [6 if p == 6 else 8 for p in v.phase]; return o

    def _dit(self, g, texte, genre='info'):
        """Événement d'un engin, nommé quand il y en a plusieurs."""
        self.dire(self._de(g, texte), genre)

    def _de(self, g, x): return f'{g.nom} : ' + (x if x[1:2].isupper() else x[0].lower() + x[1:]) if self.plusieurs else x

    def attache(self, g):
        """Engin dont celui-ci partage encore le mouvement, ou None."""
        if g.role == 'cansat': t = self.plan.get(('lar', g.id)); return self.tete if t is None or not self.en_vol or self.t < t else None
        if g.role in ('etage1', 'etage2'): return (self.e2 if g is self.e1 and self.e2.id else None) if self.sep is None or not self.en_vol or self.t < self.sep else None

    # --- horloge
    def _apres(self, delai, f): self._n += 1; heapq.heappush(self.agenda, (self.u + delai, self._n, f))

    def dire(self, texte, genre='info', t=None):
        texte = re.sub(r'(\d)\.(\d)', r'\1,\2', texte)
        self.num += 1; self.evenements.append({'id': self.num, 'h': time.time(), 't': round(self.t if t is None else t, 2) + 0.0 if self.etat in ('compte', 'vol', 'sol') else None, 'texte': texte, 'genre': genre}); del self.evenements[:-400]; self.version += 1

    def demarrer(self):
        if self.etat != 'arret': return
        self.u = 0.0; self.epoque = time.time(); self.agenda = []; self.id_session = self.num; self._zero(); self.etat = 'rampe'; self.pause = False; self.t = 0.0; self._planifier()
        for g in self.engins.values(): self._relever_gps(g)
        for a in self.m.trames: self._apres(self.h.random() * 0.05, lambda a=a: self._emettre(a))
        self.dire('Cartes sous tension, télémesure en route.')
        if self.r['boucle']: self._apres(self.r['avant'], lambda: self.etat == 'rampe' and self.mise_a_feu())

    def arreter(self):
        if self.etat != 'arret': self.etat = 'arret'; self.pause = False; self.agenda = []; self.t = 0.0; self._neuf(); self._planifier(); self.dire('Cartes éteintes.')

    def mise_a_feu(self, compte=0):
        if self.etat == 'arret': self.demarrer()
        if self.etat not in ('rampe', 'compte'): raise Erreur('La fusée est déjà partie. Ramenez-la sur la rampe.')
        self.fait = {}; self.force = {k: v for k, v in self.force.items() if v is None}; self._planifier(); self.t = -float(compte); self.etat = 'compte' if compte else 'vol'; self.trace = []; self.attendus = []; self.id0 = self.num
        if self.scenario: scenario_armer(self); self._planifier(); self.trace = []
        for g in self.engins.values(): g.vue = 1
        self.dire(f'Compte à rebours, {compte} s.' if compte else 'Mise à feu.')

    def annuler(self):
        if self.etat == 'compte': self.etat = 'rampe'; self.t = 0.0; self.actions = []; self.dire('Compte à rebours arrêté.', 'attention')

    def rampe(self):
        """Ramène la fusée sur la rampe sans couper l'émission."""
        if self.etat in ('vol', 'sol'):
            self.etat = 'rampe'; self.t = 0.0; self._neuf(); self._planifier(); self.actions = []; self.dire('Fusée remise sur la rampe.')
            if self.r['boucle']: self._apres(self.r['avant'], lambda: self.etat == 'rampe' and self.mise_a_feu())

    @property
    def fin(self): return max(g.vol.fin for g in self.engins.values())

    def aller(self, t):
        if self.etat == 'arret': self.demarrer()
        if self.etat not in ('vol', 'sol') or t < self.t: self.etat = 'rampe'; self._neuf(); self._planifier()
        self.etat = 'vol'; self.t = max(0.0, min(self.fin, float(t))); self._constater()
        for g in self.engins.values(): g.vue = self.phase(g); g.fix = None; self._relever_gps(g, False)
        self.actions = [a for a in self.actions if a['t'] > self.t]; self.dire(f'Reprise à T+{self.t:.1f} s.')

    def _constater(self):
        """Passe en revue ce qui devait arriver jusqu'à maintenant, et rend ce qu'il y a à en dire."""
        L = []
        for cle, t in sorted(self.plan.items(), key=lambda x: x[1]):
            if t > self.t or cle in self.fait: continue
            self.fait[cle] = t; k, id_ = cle if isinstance(cle, tuple) else (cle, ''); g = self.engins.get(id_); q = (g or self.tete).vol; z = q.P[q.indice(t)][2]
            if k == 'para' and g: g.feu = True; L.append((t, self._de(g, f'Parachute ouvert à {z:.0f} m.'), 'bon'))
            elif k != 'para': L.append((t, {'sep': f'Séparation des étages à {z:.0f} m.', 'all': f'Allumage de l\'étage 2 à {z:.0f} m.', 'lar': self._de(g or self.tete, f'Largué à {z:.0f} m.')}[k], 'bon'))
        for t, cle, texte in self.rates:
            if t <= self.t and cle not in self.fait: self.fait[cle] = t; L.append((t, texte, 'alarme'))
        return L

    def _temps(self, u):
        d = u - self.u; self.u = u
        if self.etat not in ('compte', 'vol', 'sol'): return
        self.t += d
        if self.etat == 'compte' and self.t >= 0: self.etat = 'vol'; self.dire('Mise à feu.')
        while self.actions and self.actions[0]['t'] <= self.t: scenario_jouer(self, self.actions.pop(0))
        if self.etat != 'vol': return
        L = self._constater()
        for g in self.engins.values():
            p = self.phase(g)
            if p == g.vue: continue
            avant, g.vue = g.vue, p; i = self.i_(g)
            while i and g.vol.phase[i - 1] == p: i -= 1
            V, z, t = g.vol.V[i - 1 if avant in (2, 7) else i], g.vol.P[i][2], i * PAS
            if self.attache(g) and p != 6: continue
            if p == 2 and avant <= 1: L.append((0.0, 'Décollage.', 'info'))
            elif avant in (2, 7) and p in (3, 4): L.append((t, self._de(self.e1 if self.bi and avant == 2 else g, f'Fin de poussée, {math.sqrt(_d(V, V)):.0f} m/s.'), 'info'))
            elif p == 4 and avant == 3: L.append((t, self._de(g, f'Apogée, {z:.0f} m.'), 'info'))
            elif p == 6: c = g.vol.t_ouv is None; L.append((t, self._de(g, f"{'Impact balistique' if c else 'Au sol'} à {math.hypot(*g.vol.P[i][:2]):.0f} m de la rampe."), 'alarme' if c else 'bon'))
        for t, x, genre in sorted(L, key=lambda x: x[0]): self.dire(x, genre, t)
        if all(self.phase(g) == 6 or not g.vol.pose and self.t >= g.vol.fin for g in self.engins.values()):
            if any(not g.vol.pose for g in self.engins.values()): self.dire("Fin du tableau de StabTraj, la fusée n'a pas touché le sol.", 'attention')
            self.etat = 'sol'; self.plusieurs and self.dire('Tous les engins sont au sol.', 'bon')
            if self.r['boucle']: self._apres(20, self.rampe)

    def avancer(self, dt):
        if self.etat == 'arret' or self.pause: return
        fin = self.u + dt
        while self.agenda and self.agenda[0][0] <= fin and self.etat != 'arret': u, _, f = heapq.heappop(self.agenda); self._temps(max(u, self.u)); f()
        if self.etat != 'arret': self._temps(fin)

    # --- mouvement courant
    @property
    def en_vol(self): return self.etat in ('vol', 'sol')
    @property
    def vol(self): return self.tete.vol
    def i_(self, g): return g.vol.indice(self.t) if self.en_vol else 0
    def P_(self, g): return g.vol.P[self.i_(g)]
    def V_(self, g): return g.vol.V[self.i_(g)] if self.en_vol else (0.0, 0.0, 0.0)

    def phase(self, g=None, carte=None):
        g = g or self.tete
        if self.en_vol: return g.vol.phase[self.i_(g)] if self.t > 0 else 8 if g.role == 'cansat' else 1
        return 0 if carte and self.u - self.boot[carte] < 3 else 8 if g.role == 'cansat' else 1

    # --- capteurs
    def _relever_gps(self, g, suite=True):
        r, h = self.r, self.h.gauss; b = 1.0 if r['bruit'] else 0.0; dt = 1 / r['gps_hz']; q = math.exp(-dt / 40); g.dgps = [x * q + h(0, s * math.sqrt(1 - q * q)) * b for x, s in zip(g.dgps, (1.5, 1.5, 2.8))]
        A = g.vol.A[self.i_(g)] if self.etat == 'vol' else (0, 0, 0); P, V = self.P_(g), self.V_(g)
        if r['perte_gps'] and self.etat == 'vol' and math.sqrt(_d(A, A)) > 40 and self.phase(g) in (2, 7): g.gps_perdu = self.u + 4      # décrochage, puis 4 s pour raccrocher
        if self.u < g.gps_nul: g.fix = {'lat': 0.0, 'lon': 0.0, 'alt': 0.0, 'vitesse': 0.0, 'cap': 0.0, 'valide': 0, 'sats': 0}
        elif self.u < g.gps_perdu and g.fix: g.fix = {**g.fix, 'valide': 0, 'sats': 0, 'vitesse': 0.0}
        else:
            p = g.vol.geo([a + e + h(0, .15) * b for a, e in zip(P, g.dgps)]); ve, vn = V[0] + h(0, .08) * b, V[1] + h(0, .08) * b; s = math.hypot(ve, vn)
            if b: g.sats = max(7, min(16, g.sats + self.h.choice((-1, 0, 0, 1))))
            g.fix = {'lat': p[0], 'lon': p[1], 'alt': p[2], 'vitesse': s, 'cap': math.degrees(math.atan2(ve, vn)) % 360 if s > .5 else (g.fix or {}).get('cap', r['azimut']), 'valide': 1, 'sats': g.sats}
        if suite: self._apres(dt, lambda: self._relever_gps(g))

    def _imu(self, axe, e=None):
        """Accélération non gravitationnelle, rotation et champ magnétique, dans les axes du capteur."""
        e = e or self.tete; v, i, g = e.vol, self.i_(e), self.h.gauss; vole = self.en_vol; b = self.r['bruit']; ph = self.phase(e); tr = 1 + (24 if ph in (2, 7) else 1.5 if ph in (3, 4) else .6 if ph == 5 else 0); R = v.R[i]
        A = _mix(v.A[i] if vole else (0, 0, 0), 1, (0, 0, 1), 9.80665); c = lambda u: axes([_d(x, u) for x in R], axe); w = axes([math.degrees(x) for x in v.rotation(i)] if vole else (0.0, 0.0, 0.0), axe); o = [*c(A), *w, *c(v.B)]
        if b: o = [x + k + g(0, s) for x, k, s in zip(o, e.biais, (.04 * tr,) * 3 + (.08 * tr,) * 3 + (.35,) * 3)]; p = self.r['pleine'] * 9.80665; o = [max(-l, min(l, x)) for x, l in zip(o, (p,) * 3 + (2000.0,) * 3 + (4900.0,) * 3)]
        return o

    def _attitude(self, axe, nord, g):
        X, Y, Z = axes(g.vol.R[self.i_(g)], axe); d = math.radians(g.vol.declinaison) if nord == 'magnetic' else 0.0; c, s = math.cos(d), math.sin(d); f = lambda u: (u[0] * c - u[1] * s, u[0] * s + u[1] * c, u[2]); return quaternion(f(X), f(Y), f(Z))

    def _valeur(self, src, val, t, c, cache):
        g = self.h.gauss; b = 1.0 if self.r['bruit'] else 0.0; carte = t['carte']; e = self.engin(carte); f = e.fix or {}; vole = self.en_vol
        if src == 'constante': return nombre(val) or 0
        if src == 'etat': return self.etats.get((t['apid'], c.nom), 0)
        if src == 'phase': return cache.setdefault(('ph', c.nom), codes_phases(c))[self.phase(e, carte)]
        if src == 'mode': return self.modes.get(carte, min(c.enum, default=0))
        if src == 'pyro_arme': return int(e.arme)
        if src == 'pyro_feu': return int(e.feu)
        if src == 'separe': return int(vole and self.sep is not None and self.t >= self.sep)
        if src == 'allume': return int('all' in self.fait and vole)
        if src == 'autorise': return int(self.bi and not self.e2.inhibe and vole and self.sep is not None and self.t >= self.sep and self.e2.modes['allumage'] != 'attitude' and self.phase(self.e2) in (3, 7))
        if src == 'largue': return int(vole and any(('lar', x.id) in self.fait for x in ([e] if e.role == 'cansat' else self.cansats)))
        if src == 'inclinaison': return math.degrees(math.acos(max(-1.0, min(1.0, e.vol.R[self.i_(e)][0][2])))) + g(0, .3) * b
        if src == 'temps_vol': return max(0.0, self.t) if vole else 0.0
        if src == 'temps_bord': return self.u - self.boot[carte]
        if src == 'utc': return int(self.epoque + self.u)
        if src in ('heure', 'minute', 'seconde'): d = datetime.fromtimestamp(self.epoque + self.u, timezone.utc); return {'heure': d.hour, 'minute': d.minute, 'seconde': d.second}[src]
        if src == 'compteur': return self.compte[t['apid']] % (1 << min(c.n, 32))
        if src == 'echantillons': return int(self.echant) % (1 << min(c.n, 32))
        if src in ('latitude', 'longitude', 'altitude_msl', 'vitesse_sol', 'cap', 'satellites', 'gps_valide'): return f.get({'latitude': 'lat', 'longitude': 'lon', 'altitude_msl': 'alt', 'vitesse_sol': 'vitesse', 'satellites': 'sats', 'gps_valide': 'valide'}.get(src, src), 0)
        if src == 'etat_wasp': return (0x80 if f.get('valide') else 0) | f.get('sats', 0) & 31
        V = self.V_(e)
        if src == 'vitesse': return math.sqrt(_d(V, V))
        if src == 'vitesse_verticale': return V[2] + g(0, .2) * b
        z = self.P_(e)[2]
        if src == 'altitude_sol': return z + g(0, .4) * b
        if src == 'pression': return 1013.25 * (1 - 2.25577e-5 * (self.r['alt'] + z)) ** 5.25588 + g(0, .06) * b
        if src == 'temp_ext': return 22 - .0065 * z + g(0, .08) * b
        if src == 'temp_int': return 27 + 5 * (1 - math.exp(-self.u / 400)) - .002 * z + (t['apid'] * 37 % 11) / 4 + g(0, .06) * b
        if src == 'batterie': return (nombre(val) or 7.9) - self.u * 2e-5 + g(0, .004) * b
        if src == 'lumiere': return max(0, (9000 if self.phase(e) in (5, 6) or e.role == 'cansat' and vole and not self.attache(e) else 35) * (1 + g(0, .05) * b))
        if src == 'co2': return 430 + g(0, 4) * b
        if src == 'humidite': return 55 - .004 * z + g(0, .3) * b
        axe = self.r['axe'] if self.r['axe'] != 'auto' else self.conf[t['apid']]['axe']
        if src.startswith('quat'):
            if 'q' not in cache: cache['q'] = self._attitude(axe, t['nord'], e); cache['q'] = cache['q'] if e.q is None or sum(x * y for x, y in zip(e.q, cache['q'])) >= 0 else tuple(-x for x in cache['q']); e.q = cache['q']
            return cache['q']['wxyz'.index(src[-1])]
        k, a = src.split('_')
        if 'imu' not in cache: cache['imu'] = self._imu(axe, e)
        return cache['imu']['acc gyro mag'.split().index(k) * 3 + 'xyz'.index(a)]

    def valeurs(self, apid):
        t, k, cache = self.m.trames[apid], self.conf[apid], {}; o = {}
        for c in t['champs']: s = k['champs'][c.nom]; o[c.nom] = convertir(self._valeur(s['source'], s['valeur'], t, c, cache), GRANDEURS[s['source']][1], c.unite)
        return o

    # --- émission
    def _partir(self, g, apid, donnees):
        p = self.P_(g); st = g.station or self.station; km = max(.05, math.sqrt(_d(p, p)) / 1000 + .3); st.rssi = -62 - 20 * math.log10(km) + self.h.gauss(0, 2) - (6 if g.role == 'cansat' else 0); st.snr = max(-15, 9 - 3 * math.log2(km + 1) + self.h.gauss(0, .7))
        o = st.emballer(self.m.ssid << 6 | apid, donnees); n = self.par_apid.setdefault(apid, [0, 0]); n[0] += 1
        if self.u < g.coupure or self.h.random() * 100 < self.r['perte']: self.nb['perdues'] += 1; n[1] += 1; return None
        if self.h.random() * 100 < self.r['crc_faux']: k = 3 if st.fmt == 0 else 2; o = o[:-k] + bytes((o[-k] ^ 0x55,)) + o[len(o) - k + 1:]
        self.sortie(o, g); return o

    def _emettre(self, apid):
        t, k = self.m.trames[apid], self.conf[apid]; self._apres(1 / k['hz'], lambda: self._emettre(apid)); c = t['carte']
        if not k['actif'] or c in self.eteintes or self.muettes.get(c, -1) > self.u: return
        g = self.figees.get(c, -1) > self.u and apid in self.der
        if not g: self.compte[apid] += 1
        d = self.der[apid]['d'] if g else self.m.payload(t, self.valeurs(apid)); o = self._partir(self.engin(c), apid, d); self.nb['tm'] += 1
        self.der[apid] = {'hex': (o or b'').hex(), 'd': d, 'n': self.compte[apid], 'u': self.u}
        if any(e['type'] == 'champ' and self.etats.get((e['apid'], e['champ'])) == e['valeur'] and (self.m.tc[k_]['params'] or [{}])[0].get('unit') == 'Hz' for k_, e in self.effets.items() if self.m.tc[k_]['board'] == c): self.echant += self.exp_hz / k['hz']

    # --- pannes en direct
    def _noter(self, faire, **o):
        """Garde ce que l'opérateur du simulateur vient de faire, pour en tirer un scénario."""
        if self.etat in ('compte', 'vol', 'sol'): self.trace.append({'t': round(self.t, 1), 'faire': faire, **{k: v for k, v in o.items() if v not in (None, '')}})

    def incident(self, genre, duree=10, carte=None, engin=None):
        """Panne déclenchée tout de suite, pour quelques secondes."""
        d = nombre(duree)
        if self.etat == 'arret': raise Erreur('Allumez les cartes avant de déclencher un incident.')
        if d is None or not 0 <= d <= 3600: raise Erreur('Durée : il faut un nombre de 0 à 3600 secondes.')
        if genre in ('gel', 'redemarrage') and carte not in self.m.cartes: raise Erreur('Carte inconnue.')
        if engin and engin not in self.engins: raise Erreur('Engin inconnu.')
        if genre not in ('liaison', 'gps', 'gps0', 'gel', 'redemarrage'): raise Erreur('Incident inconnu.')
        self._noter('incident', genre=genre, duree=d, carte=carte, engin=engin); fin = self.u + d; retour = lambda lire, texte: self._apres(d + 1e-6, lambda: lire() <= self.u and self.dire(texte, 'bon'))
        L = [self.engins[engin]] if engin else list(self.engins.values()); n = lambda x: self._de(L[0], x) if engin else x
        if genre == 'liaison':
            for g in L: g.coupure = fin
            self.dire(n(f'Liaison radio coupée pour {d:g} s.'), 'alarme'); retour(lambda: L[0].coupure, n('Liaison radio rétablie.'))
        elif genre in ('gps', 'gps0'):
            for g in L: g.gps_perdu = fin; g.gps_nul = fin if genre == 'gps0' else -1.0; self._relever_gps(g, False)
            self.dire(n(f'GPS à 0°, 0° pour {d:g} s.' if genre == 'gps0' else f'GPS sans position pour {d:g} s : la dernière reste affichée.'), 'alarme'); retour(lambda: L[0].gps_perdu, n('GPS de nouveau calé.'))
        elif genre == 'gel': self.figees[carte] = fin; self.dire(f'{carte} figée pour {d:g} s : elle répète sa dernière trame.', 'alarme'); retour(lambda: self.figees.get(carte, 0), f'{carte} repart.')
        else: self._redemarrer(carte, 'redémarre toute seule'); self.muettes[carte] = self.u + 4

    def couper(self, carte):
        if carte not in self.m.cartes: raise Erreur('Carte inconnue.')
        (self.eteintes.discard if carte in self.eteintes else self.eteintes.add)(carte); self._noter('carte', carte=carte); self.dire(f"{carte} {'coupée' if carte in self.eteintes else 'rallumée'}.", 'attention')

    def incidents(self):
        r = lambda f: round(f - self.u, 1) if f > self.u else 0
        return {'engins': {g.id: {'liaison': r(g.coupure), 'gps': 0 if g.gps_nul > self.u else r(g.gps_perdu), 'gps0': r(g.gps_nul)} for g in self.engins.values()}, 'gel': {c: r(f) for c, f in self.figees.items() if f > self.u}, 'redemarrage': {c: r(f) for c, f in self.muettes.items() if f > self.u}}

    def reparer(self):
        """Retire toutes les pannes programmées et arrête les incidents en cours."""
        for k in self.reponses: self.reponses[k] = panne_valide({}, self.m)
        self.etapes = {}; self.vpannes += 1; self.figees = {}
        for g in self.engins.values(): g.coupure = g.gps_perdu = g.gps_nul = -1.0; g.modes = {k: 'auto' for k in RATES}
        for g in (self.e1, self.e2):
            if g: g.modes = {k: 'auto' for k in RATES}
        self.regler({k: REGLAGES[k] for k in ('perte', 'crc_faux', 'perte_tc', 'perte_gps', 'para')}); self.dire('Toutes les pannes sont retirées.', 'bon')

    # --- télécommandes
    def recevoir(self, b, origine='série', voie=None):
        """Une télécommande arrive par radio. Chaque carte la filtre comme le dit la documentation."""
        self.nb['tc'] += 1; self.num += 1; m = self.m
        j = {'id': self.num, 'h': time.time(), 't': round(self.t, 2) if self.en_vol or self.etat == 'compte' else None, 'origine': origine, 'hex': b.hex(), 'nom': '', 'carte': '', 'params': '', 'seq': None, 'etat': 'ignoree', 'motif': '', 'sequence': '', 'acks': []}; self.journal.append(j); del self.journal[:-1000]; self.version += 1
        def fin(etat, motif=''): j['etat'], j['motif'] = etat, motif; self.version += 1; return j
        if len(b) < 7 or b[:2] != b'\xeb\x90': return fin('ignoree', "Ce n'est pas une trame NECTAR-TC-1.")
        mot = b[2] | b[3] << 8; adr = mot & 63; j['seq'], code = b[4], b[5]; c = m.tc.get(code); j['nom'] = c['name'] if c else f'code {code}'
        carte = next((k for k, x in m.cartes.items() if x['address'] == adr), None); j['carte'] = carte or f'adresse {adr}'
        if self.etat == 'arret': return fin('ignoree', 'Les cartes sont éteintes.')
        g = self.engin(carte) if carte else self.tete
        if voie is not None and g.voie != voie: return fin('ignoree', f"Partie par une radio que {g.nom} n'écoute pas.")
        lu = m.lire_params(c, b[7:-2]) if c and c['board'] == carte and mot >> 6 == m.ssid and len(b) == 9 + b[6] and crc16(b[:-2]) == (b[-2] | b[-1] << 8) else None
        ici = self._suivre(code, lu, j) if isinstance(lu, dict) else []; r = self._panne(code, ici) if isinstance(lu, dict) else {'type': 'normal'}; k = r['type']; voulu = PANNES[k] + ', comme demandé.'
        if k == 'station': return fin('station', voulu)
        if self.u < g.coupure: return fin('perdue', 'Liaison radio coupée.')
        if self.h.random() * 100 < self.r['perte_tc']: return fin('perdue', 'Perdue en radio, comme demandé.')
        if mot >> 6 != m.ssid: return fin('ignoree', f'Autre mission : {TYPES[mot >> 14]}{mot >> 6 & 255}.')
        if carte is None: return fin('ignoree', 'Aucune carte à cette adresse.')
        if carte in self.eteintes: return fin('ignoree', 'Carte coupée.')
        if self.muettes.get(carte, -1) > self.u: return fin('ignoree', 'Carte en train de redémarrer.')
        if self.figees.get(carte, -1) > self.u: return fin('ignoree', 'Carte figée.')
        rep = lambda s, d=0, delai=.04: self._apres(delai, lambda: self._accuser(j, adr, code, s, d))
        def refuser(d): rep(3, d); return fin('refusee', self._detail(d))
        if len(b) != 9 + b[6]: return refuser(3)
        if crc16(b[:-2]) != (b[-2] | b[-1] << 8): self.station.err += 1; return refuser(1)
        if not c or c['board'] != carte: return refuser(2)
        p = m.lire_params(c, b[7:-2])
        if isinstance(p, int): return refuser(p)
        dit = lambda q: (q.get('enum') or {}).get(str(p[q['name']])) or format(p[q['name']], 'g') + (' ' + q['unit'] if q.get('unit') else '')
        j['params'] = ', '.join(q['name'] + ' = ' + dit(q) for q in c['params'])
        e = self.effets[code]
        if k == 'muet': return fin('sans_effet', voulu)
        if k == 'refus': rep(3, r['detail']); return fin('refusee', f"{self._detail(r['detail'])}, comme demandé.")
        if k == 'bloquee': rep(1); return fin('sans_effet', voulu)
        if e['type'] == 'feu' and not g.arme and any(x['type'] == 'armer' and self.m.cartes[m.tc[y]['board']]['vehicle'] == g.id for y, x in self.effets.items()): return refuser(5)
        def executer():
            if carte in self.eteintes or self.muettes.get(carte, -1) > self.u: return fin('recue', 'Carte coupée avant la fin.')
            if k == 'menteuse': self._accuser(j, adr, code, 2, 0); return fin('sans_effet', voulu)
            ok = k != 'echec' and self._effet(e, c, p, carte); d = 0 if ok else r['detail'] if k == 'echec' else 7
            if k != 'sans_accuse': self._accuser(j, adr, code, 2 if ok else 4, d)
            fin('executee' if ok else 'echec', (voulu if k in ('sans_accuse', 'lente') else '') if ok else self._detail(d) + (', comme demandé.' if k == 'echec' else ''))
            if ok and e['type'] == 'redemarrer': self.muettes[carte] = self.u + 4
        fin('recue')
        if k == 'lente': rep(1); self._apres(.05 + r['delai'], executer)
        elif k == 'sans_accuse': self._apres(.05 + self.r['delai_tc'], executer)
        elif k == 'normal' and e['type'] == 'aucun' and not c['params'] and re.search('PING|ECHO|LINK', c['name'].upper()): self._apres(.04, executer)
        else: rep(1); self._apres(.05 + self.r['delai_tc'], executer)
        return j

    def _detail(self, d): return self.m.motifs().get(d, f'#{d}')

    # --- séquences : NECTAR n'écrit pas leur nom dans la trame, on les reconnaît à l'ordre des commandes
    horloge = staticmethod(time.time)

    def _vive(self, nom):
        x = self.suivi.get(nom); L = self.m.sequences[nom]['etapes']; return bool(x) and x['i'] < len(L) and self.horloge() - x['h'] < L[x['i']]['delai'] + 5

    def _suivre(self, code, p, j):
        o = []
        for nom, q in self.m.sequences.items():
            L = q['etapes']; va = lambda i: L[i]['code'] == code and all(abs(float(v) - float(p.get(k, 0))) < 1e-4 * max(1, abs(float(v))) for k, v in L[i]['args'].items() if v is not None)
            i = next((i for i in range(self.suivi[nom]['i'], len(L)) if va(i)), None) if self._vive(nom) else None
            if i is None:
                if not va(0): continue
                i = 0
            if i == 0: self.suivi[nom] = {'j': [None] * len(L)}
            x = self.suivi[nom]; x['j'][i] = j; x['i'] = i + 1; x['h'] = self.horloge(); o.append((nom, i)); j['sequence'] = f'{nom}, étape {i + 1} sur {len(L)}'
        return o

    def _panne(self, code, ici):
        for d, k in [*((self.etapes, x) for x in ici if x in self.etapes), (self.reponses, code)]:
            r = d[k]
            if r['type'] == 'normal' or r['quand'] == 'moitie' and self.h.random() < .5: continue
            if r['quand'] == 'une': d[k] = panne_valide({}, self.m); self.vpannes += 1
            return r
        return {'type': 'normal'}

    def sequences(self):
        o = {}
        for nom, q in self.m.sequences.items():
            x = self.suivi.get(nom); o[nom] = {'etapes': [y and y['etat'] for y in x['j']] if x else [None] * len(q['etapes']), 'n': x['i'] if x else 0, 'statut': 'attente' if not x else 'complete' if x['i'] == len(q['etapes']) else 'cours' if self._vive(nom) else 'arretee'}
        return o

    def _accuser(self, j, adr, code, statut, detail):
        v = {'board': adr, 'seq': j['seq'], 'code': code, 'status': statut, 'detail': detail}; t = {**self.m.ack, 'carte': next((k for k, x in self.m.cartes.items() if x['address'] == adr), next(iter(self.m.cartes)))}
        for c in t['champs']:
            if c.nom not in v:
                s = deviner(c, t); s = s if s in ('temps_bord', 'temps_vol', 'utc', 'batterie') else 'constante'; v[c.nom] = convertir(self._valeur(s, 0, t, c, {}), GRANDEURS[s][1], c.unite)
        o = self._partir(self.engin(t['carte']), 0, self.m.payload(t, v)); self.nb['ack'] += 1; j['acks'].append({'statut': STATUTS[statut], 'detail': self._detail(detail) if detail else '', 'hex': (o or b'').hex(), 'dt': round(time.time() - j['h'], 2), 'perdu': o is None}); self.version += 1

    def _effet(self, e, c, p, carte):
        k = e['type']; v = next(iter(p.values()), None); g = self.engin(carte); T = self.t + PAS; ouvert = ('para', g.id) in self.fait
        if k == 'armer': g.arme = True; self._dit(g, f'Pyrotechnie armée.', 'attention')
        elif k == 'desarmer': g.arme = False; self._dit(g, f'Pyrotechnie désarmée.')
        elif k == 'feu':
            if g.modes['para'] == 'jamais': return False
            g.arme = False
            if self.etat in ('rampe', 'compte'): g.feu = g.perdu = True; self._planifier(); self._dit(g, f'Parachute éjecté sur la rampe : la descente sera balistique.', 'alarme')
            elif self.etat == 'vol' and not ouvert:
                if g.perdu: return True
                if g.role == 'cansat' and self.attache(g): g.feu = g.perdu = True; self._planifier(); self._dit(g, f'Parachute sorti dans la soute : il ne servira plus.', 'alarme'); return True
                self._dit(g, 'Ouverture du parachute commandée.', 'attention'); self.force['para', g.id] = T; self._planifier()
                if ('para', g.id) not in self.plan: del self.force['para', g.id]; self._planifier(); return False
        elif k == 'minuteur':
            q = c['params'][0]; s = v / (1000 if (q.get('unit') or '').lower() == 'ms' else 1); g.minuteur = s; self._dit(g, f'Minuterie du parachute réglée à {s:g} s.')
            if not ouvert: self._planifier()
        elif k == 'separation':
            if not self.bi or self.e1.modes['sep'] == 'jamais' or self.etat in ('rampe', 'compte'): return False
            if self.etat == 'vol' and 'sep' not in self.fait: self.force['sep'] = T; self._planifier(); return 'sep' in self.plan
        elif k == 'largage':
            x = next((x for x in self.cansats if ('lar', x.id) not in self.fait), None)
            if x is None: return bool(self.cansats)
            if x.modes['largage'] == 'jamais' or self.etat in ('rampe', 'compte'): return False
            if self.etat == 'vol': self.force['lar', x.id] = T; self._planifier(); return ('lar', x.id) in self.plan
        elif k in ('inhiber', 'autoriser'):
            if not self.bi: return False
            if 'all' in self.fait: return False
            self.e2.inhibe = k == 'inhiber'; self.dire(f"Allumage de l'étage 2 {'inhibé' if self.e2.inhibe else 'de nouveau autorisé'}.", 'attention'); self._planifier()
        elif k == 'cadence' and e.get('apid') in self.conf: self.conf[e['apid']]['hz'] = max(.1, min(100.0, float(v))); self.dire(f"{self.m.id}_{e['apid']} passe à {v:g} trames/s.")
        elif k == 'mode':
            self.modes[carte] = v; q = (c['params'][0].get('enum') or {}).get(str(v), str(v)); self.dire(f'{carte} : mode {q}.')
            if q.upper() == 'SAFE' and g.arme: g.arme = False; self.dire('Pyrotechnie désarmée.')
        elif k == 'redemarrer':
            self._redemarrer(carte)
        elif k == 'champ':
            self.etats[e['apid'], e['champ']] = e['valeur']; f = next((f for f in self.m.trames[e['apid']]['champs'] if f.nom == e['champ']), None); self.dire(f"{e['champ']} passe à {(f.enum if f else {}).get(e['valeur'], e['valeur'])}.")
            if c['params'] and c['params'][0].get('unit') == 'Hz': self.exp_hz = float(v)
        return True

    def _redemarrer(self, carte, dit='redémarre'):
        self.dire(f'{carte} {dit}.', 'attention'); self.boot[carte] = self.u + 4; self.modes.pop(carte, None)
        if any(e['type'] == 'armer' and self.m.tc[k]['board'] == carte for k, e in self.effets.items()): self.engin(carte).arme = False
        for a, t in self.m.trames.items():
            if t['carte'] == carte:
                self.compte[a] = 0; self.conf[a]['hz'] = self.defaut[a]['hz']
                for f in t['champs']: self.etats[a, f.nom] = min(f.enum, default=0)

    # --- exports
    def rejeu(self, binaire=False):
        """Tout un vol calculé d'un coup : attente sur rampe, vol, 20 s au sol."""
        L = []; s = Simulation(self.stab, self.m, {**self.r, 'boucle': False}); s.station.fmt = self.station.fmt; s.conf, s.effets, s.reponses, s.eteintes = copy.deepcopy(self.conf), self.effets, self.reponses, set(self.eteintes); s.sortie = lambda o, g: L.append((s.epoque + s.u, o))
        s._engins({k: g.role for k, g in self.engins.items()})
        for k, g in self.engins.items(): x = s.engins[k]; x.par, x.modes, x.stab = dict(g.par), dict(g.modes), g.stab
        s._prevoir(); s.demarrer()
        s.avancer(self.r['avant']); s.mise_a_feu(); s.avancer(s.fin + 20)
        if binaire: return b''.join(o for _, o in L)
        f = lambda h, o: json.dumps({'timestamp': datetime.fromtimestamp(h, timezone.utc).strftime('%Y-%m-%dT%H:%M:%S.%fZ'), 'ssid': self.m.id, 'apid': o[1] & 63, 'frame_hex': o.hex()}); return ('\n'.join(f(h, o) for h, o in L) + '\n').encode()

    def reel(self):
        """Mouvement exact, sans défaut de capteur, axes de la fusée : ogive, travers, travers."""
        f = io.StringIO(); w = csv.writer(f, delimiter=';', lineterminator='\n'); w.writerow('engin t_s phase est_m nord_m haut_m lat_deg lon_deg alt_m v_est v_nord v_haut acc_ogive acc_y acc_z gyro_ogive gyro_y gyro_z mag_ogive mag_y mag_z'.split())
        for g in self.engins.values():
            v = g.vol
            for i in range(0, len(v.P), 2):
                R = v.R[i]; c = lambda u: [_d(e, u) for e in R]; la, lo, al = v.geo(v.P[i]); w.writerow([g.id, f'{i * PAS:.2f}', PHASES[v.phase[i]], *(f'{x:.3f}' for x in v.P[i]), f'{la:.7f}', f'{lo:.7f}', f'{al:.2f}', *(f'{x:.3f}' for x in v.V[i]), *(f'{x:.4f}' for x in c(_mix(v.A[i], 1, (0, 0, 1), G0))), *(f'{math.degrees(x):.4f}' for x in v.rotation(i)), *(f'{x:.4f}' for x in c(v.B))])
        return ('\ufeff' + f.getvalue()).encode()


# ==================================================================== Scénario
ACTIONS = ('incident', 'carte', 'rate', 'reglage', 'attendre')


def scenario_valide(o, s):
    """Scénario relu et vérifié pour la mission en cours."""
    if not isinstance(o, dict) or not isinstance(o.get('actions'), list): raise Erreur("Ce fichier n'est pas un scénario : il lui faut une liste « actions ».")
    L = []; noms = {c['name'] for c in s.m.tc.values()}
    for n, a in enumerate(o['actions'], 1):
        ou = f'Scénario, ligne {n}'; t = nombre(a.get('t')); f = a.get('faire')
        if t is None or not -600 <= t <= 3600: raise Erreur(f'{ou} : instant absent ou hors de −600 à 3600 s.')
        if f not in ACTIONS: raise Erreur(f'{ou} : action « {f} » inconnue.')
        for k, D, q in (('carte', s.m.cartes, 'carte'), ('engin', s.engins, 'engin'), ('tc', noms, 'télécommande')):
            if a.get(k) and a[k] not in D: raise Erreur(f'{ou} : {q} « {a[k]} » absente de la mission {s.m.id}.' if k != 'engin' else f'{ou} : engin « {a[k]} » absent de la mission {s.m.id}.')
        x = {'t': t, 'faire': f}
        if f == 'incident':
            if a.get('genre') not in ('liaison', 'gps', 'gps0', 'gel', 'redemarrage'): raise Erreur(f'{ou} : incident inconnu.')
            if a['genre'] in ('gel', 'redemarrage') and not a.get('carte'): raise Erreur(f'{ou} : il manque la carte.')
            x.update(genre=a['genre'], duree=max(0.0, min(3600.0, nombre(a.get('duree')) or 0.0)))
        if f == 'rate':
            g = s.engins.get(a.get('engin'))
            if not g or a.get('quoi') not in RATES_DE[g.role] or a.get('valeur') not in RATES[a['quoi']]: raise Erreur(f'{ou} : raté impossible pour cet engin.')
        if f == 'reglage' and a.get('quoi') not in ('perte', 'crc_faux', 'perte_tc', 'perte_gps', 'para'): raise Erreur(f'{ou} : réglage inconnu.')
        if f == 'carte' and not a.get('carte'): raise Erreur(f'{ou} : il manque la carte.')
        if f == 'attendre' and not a.get('tc'): raise Erreur(f'{ou} : il manque la télécommande attendue.')
        x.update({k: a[k] for k in ('carte', 'engin', 'quoi', 'valeur', 'tc') if a.get(k) not in (None, '')}); L.append(x)
    d = o.get('depart') or {}; R = {}
    for n, p in (d.get('reponses') or {}).items():
        if n not in noms: raise Erreur(f'Scénario : télécommande « {n} » absente de la mission {s.m.id}.')
        R[n] = panne_valide(p, s.m)
    E = [{'sequence': e['sequence'], 'etape': int(e['etape']), 'panne': panne_valide(e['panne'], s.m)} for e in d.get('etapes') or [] if e.get('sequence') in s.m.sequences and 1 <= int(e.get('etape', 0)) <= len(s.m.sequences[e['sequence']]['etapes'])]
    T = {i: {k: v for k, v in r.items() if k in RATES_DE[s.engins[i].role] and v in RATES[k]} for i, r in (d.get('rates') or {}).items() if i in s.engins}
    return {'scenario': 1, 'nom': str(o.get('nom') or 'Scénario')[:80], 'mission': s.m.id, 'depart': {'reponses': R, 'etapes': E, 'rates': T, 'reglages': {k: v for k, v in (d.get('reglages') or {}).items() if k in ('perte', 'crc_faux', 'perte_tc', 'perte_gps')}}, 'actions': sorted(L, key=lambda a: a['t'])}


def scenario_depart(s):
    """Les pannes programmées en ce moment, telles qu'un scénario les remettra avant chaque vol."""
    return {'reponses': {s.m.tc[k]['name']: v for k, v in s.reponses.items() if v['type'] != 'normal'}, 'etapes': [{'sequence': n, 'etape': i + 1, 'panne': p} for (n, i), p in s.etapes.items()],
            'rates': {i: r for i, g in s.engins.items() if (r := {k: g.modes[k] for k in RATES_DE[g.role] if g.modes[k] != 'auto'})}, 'reglages': {k: s.r[k] for k in ('perte', 'crc_faux', 'perte_tc', 'perte_gps') if s.r[k]}}


def scenario_armer(s):
    """Remet tout dans l'état de départ du scénario, hasard compris, pour que l'essai se rejoue à l'identique."""
    d = s.scenario['depart']; s.joue = True; s.reparer(); s.h.seed(1); noms = {c['name']: k for k, c in s.m.tc.items()}
    for n, p in d['reponses'].items(): s.reponses[noms[n]] = dict(p)
    for e in d['etapes']: s.etapes[e['sequence'], e['etape'] - 1] = dict(e['panne'])
    if d['reglages']: s.regler(d['reglages'])
    for i, r in d['rates'].items(): s.regler_engin(i, {'rates': r})
    s.vpannes += 1; s.actions = list(s.scenario['actions']); s.dire(f"Scénario « {s.scenario['nom']} » en place, {len(s.actions)} action{'s' if len(s.actions) > 1 else ''}.")


def scenario_jouer(s, a):
    f = a['faire']
    if f == 'incident': s.incident(a['genre'], a['duree'], a.get('carte'), a.get('engin'))
    elif f == 'carte': s.couper(a['carte'])
    elif f == 'rate': s.regler_engin(a['engin'], {'rates': {a['quoi']: a['valeur']}}); s.vpannes += 1
    elif f == 'reglage': s.regler({a['quoi']: a['valeur']}); s.vpannes += 1
    else:
        j = next((j for j in s.journal if j['nom'] == a['tc'] and j['id'] > s.id0 and j['etat'] not in ('ignoree', 'perdue', 'station')), None); a = {**a, 'recue': j and (j['t'] if j['t'] is not None else 'avant le vol')}; s.attendus.append(a)
        s.dire(f"Attendu : {a['tc']} reçue avant T+{a['t']:g} s." if j else f"Attendu : {a['tc']} n'est pas arrivée avant T+{a['t']:g} s.", 'bon' if j else 'alarme')


# ================================================================ Bilan d'essai
_ETATS = {'recue': 'Reçue', 'executee': 'Exécutée', 'refusee': 'Refusée', 'echec': 'Échec', 'ignoree': 'Ignorée', 'perdue': 'Perdue en radio', 'sans_effet': 'Sans effet', 'station': 'Non émise'}


def _colonne(tetes, *motifs):
    for m in motifs:
        for t in tetes:
            if re.fullmatch(m, t.strip().lower()): return t
    return None


def lire_journal(octets):
    """Journal TC exporté par NECTAR. Les colonnes sont reconnues à leur nom."""
    try: texte = octets.decode('utf-8-sig')
    except UnicodeDecodeError: texte = octets.decode('latin-1')
    tete = texte.split('\n', 1)[0]; sep = max(';,\t', key=tete.count); L = list(csv.DictReader(io.StringIO(texte), delimiter=sep)); T = [t for t in (L[0] if L else {}) if t]
    c = {'seq': _colonne(T, 'seq', 'seq.*', '.*_seq'), 'nom': _colonne(T, 'name', 'tc', 'command', 'commande', 'tc_name', 'tc.*name', 'nom'), 'code': _colonne(T, 'code', 'tc_code', '.*code'), 'etat': _colonne(T, 'state', 'status', 'etat', 'état', '.*state', '.*status'), 'carte': _colonne(T, 'board', 'carte', 'board_id', '.*board.*'), 'simu': _colonne(T, 'simu')}
    if not L or not c['seq'] or not c['etat'] or not (c['nom'] or c['code']): raise Erreur(f"Journal TC non reconnu. Colonnes trouvées : {', '.join(T) or 'aucune'}.")
    return [{k: (l.get(v) or '').strip() if v else '' for k, v in c.items()} for l in L]


def comparer(s, lignes):
    """Rapproche ce que NECTAR a noté de ce que le bord a vraiment fait, commande par commande."""
    bord = [j for j in s.journal if j['id'] > s.id_session and j['seq'] is not None]; o, pris = [], set(); noms = {str(k): c['name'] for k, c in s.m.tc.items()}
    for l in lignes:
        n = l['nom'] or noms.get(l['code'], l['code']); q = nombre(l['seq']); e = l['etat'].upper()
        if q is None or e in ('SEQUENCE', 'EVENT') or l['simu'].lower() in ('1', 'true', 'yes'): continue
        j = next((j for j in bord if j['id'] not in pris and j['seq'] == int(q) and j['nom'] == n), None)
        if j is None:
            o.append({'tc': n, 'seq': int(q), 'nectar': e, 'bord': 'jamais arrivée', 'verdict': 'bon' if e in ('REJECTED', 'FAILED') else 'attention', 'dit': "NECTAR ne l'a pas envoyée." if e in ('REJECTED', 'FAILED') else "NECTAR l'a envoyée, la station simulée ne l'a pas vue."}); continue
        pris.add(j['id']); recus = [a['statut'] for a in j['acks'] if not a['perdu']]; att = 'FAILED' if j['etat'] == 'station' or {'REJECTED', 'FAILED'} & set(recus) else 'EXECUTED' if 'EXECUTED' in recus else 'RECEIVED' if recus else 'SENT'
        fait = j['etat'] == 'executee'; ok = e == att or att == 'RECEIVED' and e == 'ACCEPTED'
        dit = f'NECTAR devrait afficher {att} : écart à signaler.' if not ok else "NECTAR la croit exécutée, la carte n'a rien fait." if e == 'EXECUTED' and not fait else "La carte l'a exécutée, mais NECTAR ne le sait pas." if fait and e != 'EXECUTED' else 'Conforme.'
        o.append({'tc': n, 'seq': j['seq'], 'nectar': e, 'bord': _ETATS[j['etat']], 'verdict': 'alarme' if not ok else 'bon' if dit == 'Conforme.' else 'attention', 'dit': dit})
    for j in bord:
        if j['id'] not in pris: o.append({'tc': j['nom'], 'seq': j['seq'], 'nectar': 'absente', 'bord': _ETATS[j['etat']], 'verdict': 'attention', 'dit': "Reçue par le bord, absente du journal de NECTAR."})
    return o


def evenements_csv(s):
    f = io.StringIO(); w = csv.writer(f, delimiter=';', lineterminator='\n'); w.writerow(['heure_utc', 't_s', 'genre', 'texte']); v = lambda x: '' if x is None else f'{x:.2f}'.replace('.', ',')
    L = [(e['h'], e['t'], e['genre'], e['texte']) for e in s.evenements if e['id'] > s.id_session] + [(j['h'], j['t'], 'tc', f"{j['nom']} {j['params']} : {_ETATS[j['etat']]}. {j['motif']}".replace('  ', ' ')) for j in s.journal if j['id'] > s.id_session]
    for h, t, g, x in sorted(L, key=lambda x: x[0]): w.writerow([datetime.fromtimestamp(h, timezone.utc).strftime('%H:%M:%S.%f')[:-3], v(t), g, x])
    return ('\ufeff' + f.getvalue()).encode()


def bilan_html(s, ecarts=None):
    """Bilan d'un essai, en une page à imprimer ou à archiver."""
    from html import escape as x
    T = lambda t: '' if t is None else ('T−' if t < 0 else 'T+') + f'{abs(t):.1f}'.replace('.', ','); H = lambda h: datetime.fromtimestamp(h, timezone.utc).strftime('%H:%M:%S'); m = s.m
    tab = lambda tetes, L, vide: '<table><thead><tr>' + ''.join(f'<th>{x(t)}</th>' for t in tetes) + '</tr></thead><tbody>' + (''.join('<tr' + (f' class="{c}"' if c else '') + '>' + ''.join(f'<td>{x(str(v))}</td>' for v in l) + '</tr>' for c, l in L) or f'<tr><td colspan="{len(tetes)}">{x(vide)}</td></tr>') + '</tbody></table>'
    J = [j for j in s.journal if j['id'] > s.id_session]; E = [e for e in s.evenements if e['id'] > s.id_session]
    P = [f"<h1>Bilan d'essai, mission {x(m.id)}</h1><p>{x(m.d.get('name') or m.id)}. {datetime.now(timezone.utc).strftime('%d/%m/%Y à %H:%M UTC')}, simulateur v{VERSION}. {x(s.stab.fichier or 'Vol d’exemple')}" + (f". Scénario « {x(s.scenario['nom'])} »" if s.scenario else '') + '.</p>']
    if s.attendus: P.append('<h2>Réactions attendues</h2>' + tab(['Télécommande', 'Au plus tard', 'Reçue', 'Résultat'], [('bon' if a['recue'] else 'alarme', [a['tc'], T(a['t']), a['recue'] if isinstance(a['recue'], str) else T(a['recue']) if a['recue'] is not None else 'jamais', 'Réussi' if a['recue'] else 'Manqué']) for a in s.attendus], ''))
    if ecarts is not None: n = sum(e['verdict'] == 'alarme' for e in ecarts); P.append(f"<h2>Comparaison avec le journal de NECTAR</h2><p>{len(ecarts)} télécommandes, {n or 'aucun'} écart{'s' if n > 1 else ''} entre l'état affiché et les accusés émis.</p>" + tab(['Télécommande', 'SEQ', 'État dans NECTAR', 'À bord', 'Conclusion'], [(e['verdict'], [e['tc'], e['seq'], e['nectar'], e['bord'], e['dit']]) for e in ecarts], 'Aucune télécommande.'))
    P.append('<h2>Télécommandes reçues par le bord</h2>' + tab(['Heure UTC', 'Instant', 'Télécommande', 'Carte', 'SEQ', 'À bord', 'Accusés émis', 'Remarque'], [({'executee': 'bon', 'recue': ''}.get(j['etat'], 'attention'), [H(j['h']), T(j['t']), f"{j['nom']} {j['params']}".strip(), j['carte'], '' if j['seq'] is None else j['seq'], _ETATS[j['etat']], ', '.join(a['statut'] + (' (perdu)' if a['perdu'] else '') for a in j['acks']), '. '.join(q for q in (j['sequence'], j['motif']) if q)]) for j in J], 'Aucune.'))
    P.append('<h2>Télémesure émise</h2>' + tab(['Flux', 'Engin', 'Trames émises', 'Perdues en radio'], [('', [f'{m.id}_{a}' if a else f'{m.id}, accusés', s.engin(m.trames[a]['carte']).nom if a else 'tous', n[0], f'{n[1]} ({100 * n[1] / n[0]:.1f} %)'.replace('.', ',')]) for a, n in sorted(s.par_apid.items())], 'Aucune.'))
    P.append('<h2>Déroulement</h2>' + tab(['Heure UTC', 'Instant', 'Événement'], [(e['genre'] if e['genre'] != 'info' else '', [H(e['h']), T(e['t']), e['texte']]) for e in E], 'Rien.'))
    return ('<!DOCTYPE html><html lang="fr"><meta charset="utf-8"><title>Bilan ' + x(m.id) + '</title><style>body{font:14px/1.5 "IBM Plex Sans",Roboto,Helvetica,Arial,sans-serif;color:#202124;max-width:1080px;margin:28px auto;padding:0 20px}h1{font-size:21px;margin:0 0 4px}h2{font-size:15px;margin:26px 0 8px}table{border-collapse:collapse;width:100%;font-size:13px}th{text-align:left;font-weight:600;color:#5f6368;border-bottom:1px solid #dadce0;padding:5px 10px 5px 0}td{border-bottom:1px solid #eceef0;padding:5px 10px 5px 0;vertical-align:top;font-variant-numeric:tabular-nums}.alarme td{color:#c5221f}.attention td{color:#8a4b00}p{margin:0 0 10px;color:#5f6368}@media print{body{margin:0;max-width:none}tr{break-inside:avoid}}</style><body>' + ''.join(P) + '</body></html>').encode()


# ================================================================== WebSocket
class Connexion:
    """Un client WebSocket déjà accueilli. RFC 6455, sans compression."""

    def __init__(self, r, w):
        self.r, self.w = r, w

    def envoyer(self, donnees, texte=False):
        """Faux si le client ne suit plus."""
        if self.w.is_closing() or self.w.transport.get_write_buffer_size() > 4_000_000:
            return False
        self._ecrire(1 if texte else 2, donnees); return True

    def _ecrire(self, code, d):
        n = len(d)
        self.w.write(bytes((0x80 | code,)) + (bytes((n,)) if n < 126 else struct.pack('>BH', 126, n) if n < 65536 else struct.pack('>BQ', 127, n)) + d)

    async def ecouter(self, recu=None):
        """Répond aux pings et à la fermeture. Rend la main quand le client s'en va."""
        try:
            while True:
                a, b = await self.r.readexactly(2); n = b & 127
                if n == 126: n = struct.unpack('>H', await self.r.readexactly(2))[0]
                elif n == 127: n = struct.unpack('>Q', await self.r.readexactly(8))[0]
                if n > 1 << 20: break
                m = await self.r.readexactly(4) if b & 128 else b'\0\0\0\0'; d = await self.r.readexactly(n)
                d = bytes(x ^ m[i & 3] for i, x in enumerate(d)); code = a & 15
                if code == 8: self._ecrire(8, d[:2]); await self.w.drain(); break
                if code == 9: self._ecrire(10, d)
                elif code in (1, 2) and recu: recu(d)
        except (asyncio.IncompleteReadError, ConnectionError, OSError):
            pass


async def lire_requete(r):
    ligne = (await r.readline()).decode('latin-1').split()
    if len(ligne) < 2: return None
    t = {}
    while (l := (await r.readline()).decode('latin-1').strip()):
        k, _, v = l.partition(':'); t[k.strip().lower()] = v.strip()
    return ligne[0], ligne[1], t


async def accueillir_ws(t, r, w):
    cle = base64.b64encode(hashlib.sha1((t['sec-websocket-key'] + '258EAFA5-E914-47DA-95CA-C5AB0DC85B11').encode()).digest()).decode()
    p = t.get('sec-websocket-protocol', '').split(',')[0].strip()
    w.write(('HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: ' + cle + '\r\n' + (f'Sec-WebSocket-Protocol: {p}\r\n' if p else '') + '\r\n').encode()); await w.drain()
    return Connexion(r, w)


# ================================================================== Port série
class _Windows:
    """Port COM par l'API de Windows, pour ne rien avoir à installer."""

    def __init__(self, nom, bauds):
        import ctypes
        from ctypes import wintypes as w
        self.c, self.w = ctypes, w; k = self.k = ctypes.WinDLL('kernel32', use_last_error=True); k.CreateFileW.restype = w.HANDLE; k.CreateFileW.argtypes = [w.LPCWSTR, w.DWORD, w.DWORD, w.LPVOID, w.DWORD, w.DWORD, w.HANDLE]
        for f in (k.ReadFile, k.WriteFile): f.argtypes = [w.HANDLE, w.LPVOID, w.DWORD, w.LPVOID, w.LPVOID]
        for f in (k.GetCommState, k.SetCommState, k.SetCommTimeouts): f.argtypes = [w.HANDLE, w.LPVOID]
        k.CloseHandle.argtypes = [w.HANDLE]; self.h = k.CreateFileW('\\\\.\\' + nom, 0xC0000000, 0, None, 3, 0, None)
        if self.h in (None, w.HANDLE(-1).value):
            e = ctypes.get_last_error(); raise Erreur(f"{nom} n'existe pas sur ce PC." if e in (2, 3) else f'{nom} est déjà ouvert par un autre programme.' if e in (5, 32) else f'{nom} refuse de s\'ouvrir (erreur Windows {e}).')
        dcb = (ctypes.c_byte * 28)(); dcb[0] = 28; k.GetCommState(self.h, dcb); k.BuildCommDCBW(f'baud={bauds} parity=N data=8 stop=1 to=off xon=off odsr=off octs=off dtr=on rts=on idsr=off', dcb); k.SetCommState(self.h, dcb)
        k.SetCommTimeouts(self.h, (w.DWORD * 5)(0xFFFFFFFF, 0, 0, 0, 200))      # lecture immédiate, écriture bornée à 200 ms

    def lire(self):
        b = self.c.create_string_buffer(4096); n = self.w.DWORD()
        if not self.k.ReadFile(self.h, b, 4096, self.c.byref(n), None): raise OSError(self.c.get_last_error())
        return b.raw[:n.value]

    def ecrire(self, d):
        n = self.w.DWORD()
        if not self.k.WriteFile(self.h, d, len(d), self.c.byref(n), None): raise OSError(self.c.get_last_error())
        return n.value

    def fermer(self): self.k.CloseHandle(self.h)


class _Posix:
    def __init__(self, nom, bauds):
        import termios, tty
        self.esclave = None
        if nom == VIRTUEL: self.f, self.esclave = os.openpty(); tty.setraw(self.f); tty.setraw(self.esclave); self.nom = os.ttyname(self.esclave)
        else:
            try: self.f = os.open(nom, os.O_RDWR | os.O_NOCTTY | os.O_NONBLOCK)
            except OSError as e: raise Erreur(f"{nom} : {e.strerror}.") from None
            tty.setraw(self.f); t = termios.tcgetattr(self.f); v = getattr(termios, f'B{bauds}', termios.B115200); t[4] = t[5] = v; termios.tcsetattr(self.f, termios.TCSANOW, t); self.nom = nom
        os.set_blocking(self.f, False)

    def lire(self):
        try: return os.read(self.f, 4096)
        except BlockingIOError: return b''

    def ecrire(self, d):
        try: return os.write(self.f, d)
        except BlockingIOError: return 0

    def fermer(self):
        os.close(self.f)
        if self.esclave is not None: os.close(self.esclave)


VIRTUEL = 'Port virtuel créé ici'


def ports_serie():
    """[(nom, précision)] des ports présents."""
    if os.name == 'nt':
        import winreg
        L = []
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r'HARDWARE\DEVICEMAP\SERIALCOMM') as k:
                for i in range(winreg.QueryInfoKey(k)[1]): n, v, _ = winreg.EnumValue(k, i); L.append((v, 'virtuel' if 'com0com' in n.lower() or 'vserial' in n.lower() or 'evserial' in n.lower() else ''))
        except OSError: pass
        return sorted(L, key=lambda x: (not x[1], len(x[0]), x[0]))
    return [(VIRTUEL, '')] + [(p, '') for m in ('/dev/ttyUSB*', '/dev/ttyACM*', '/dev/cu.*') for p in sorted(glob.glob(m))]


class PortSerie:
    """Un fil à part lit et écrit, pour qu'un port bouché ne retarde jamais le vol."""

    def __init__(self, nom, bauds=115200):
        self.nom, self.p = nom, (_Windows if os.name == 'nt' else _Posix)(nom, bauds); self.chemin = getattr(self.p, 'nom', nom); self.sortie, self.entree = queue.Queue(), queue.Queue(); self.tx = self.rx = self.jetes = 0; self.erreur = ''; self.vif = True; threading.Thread(target=self._tourner, daemon=True).start()

    def envoyer(self, d):
        if self.sortie.qsize() > 400: self.jetes += 1       # personne ne lit en face : on jette, comme une radio
        else: self.sortie.put(d)

    def _tourner(self):
        reste = b''; bloque = 0.0
        try:
            while self.vif:
                d = self.p.lire()
                if d: self.rx += len(d); self.entree.put(d)
                try:
                    while len(reste) < 4096: reste += self.sortie.get_nowait()
                except queue.Empty: pass
                if reste:
                    n = self.p.ecrire(reste); self.tx += n; reste = reste[n:]
                    if n: bloque = 0.0
                    else:
                        bloque = bloque or time.monotonic()
                        if time.monotonic() - bloque > 1: reste = b''; self.jetes += 1
                if not d and not reste: time.sleep(.003)
                elif reste: time.sleep(.001)
        except OSError as e: self.erreur = f'{self.nom} ne répond plus.' if self.vif else ''
        finally:
            self.vif = False
            try: self.p.fermer()
            except OSError: pass

    def fermer(self): self.vif = False


# ===================================================================== Serveur
class Voie:
    """Une radio au sol : un port série et la station qui y répond. Celle sans nom sert à tous les engins qui n'ont pas la leur."""

    def __init__(self, station): self.station = station; self.p = None; self.bauds = 115200; self.lecteur = Lecteur(); self.erreur = ''

    def etat(self): p = self.p; return {'port': p.chemin, 'bauds': self.bauds, 'tx': p.tx, 'rx': p.rx, 'jetes': p.jetes} if p else None


class Application:
    def __init__(self, sim, port_ws, reseau):
        self.s, self.port_ws, self.reseau, self.libre = sim, port_ws, reseau, True; self.neuf = False; self.modele = ''; self.ecarts = None; self.clients, self.pages = {}, {}; self.voies = {'': Voie(sim.station)}; self.vitesse = 1.0; self.console = []; self.nc = 0; sim.sortie = self.diffuser

    @property
    def serie(self): return self.voies[''].p

    def diffuser(self, o, g=None):
        for c in list(self.clients):
            if not c.envoyer(o): self.clients.pop(c, None); c.w.close()
        p = self.voies.get(g.voie if g else '', self.voies['']).p
        if p and p.vif: p.envoyer(o)

    def noter(self, sens, texte, voie=''): self.nc += 1; self.console.append({'id': self.nc, 'h': time.time(), 'sens': sens, 'texte': texte, 'voie': voie}); del self.console[:-150]

    def entree(self, lecteur, d, origine, repondre, voie=None):
        n = voie or ''; st = self.voies[n].station; ecoute = voie if len(self.voies) > 1 else None
        for genre, x in lecteur.lire(d):
            if genre == 'tc': self.noter('recu', x.hex(' ').upper(), n); self.s.recevoir(x, origine, ecoute); continue
            if not x.strip(): continue
            self.noter('recu', x, n); L = st.commande(x, lambda b: self.s.recevoir(b, origine, ecoute))
            for l in L: self.noter('envoye', l, n)
            if L: repondre(''.join(l + '\r\n' for l in L).encode())

    def raccorder(self):
        """Rend sa radio à chaque engin après un changement de mission."""
        for k in [k for k in self.voies if k and k not in self.s.engins]: self.fermer_serie(k)
        for k, g in self.s.engins.items(): g.voie, g.station = (k, self.voies[k].station) if k in self.voies else ('', None)

    def ouvrir_serie(self, nom, bauds=115200, engin=''):
        if engin and engin not in self.s.engins: raise Erreur('Engin inconnu.')
        if any(v.p and nom in (v.p.nom, v.p.chemin) and k != engin and nom != VIRTUEL for k, v in self.voies.items()): raise Erreur(f'{nom} sert déjà à un autre engin.')
        self.fermer_serie(engin); p = PortSerie(nom, int(bauds)); v = self.voies.get(engin)
        if not v: v = self.voies[engin] = Voie(Station()); v.station.fmt = self.voies[''].station.fmt
        v.p, v.bauds, v.lecteur, v.erreur = p, int(bauds), Lecteur(), ''; self.raccorder(); self.s.dire(f"{p.chemin} ouvert à {bauds} bauds{', pour ' + self.s.engins[engin].nom if engin else ''}.")

    def fermer_serie(self, engin=''):
        v = self.voies.get(engin)
        if v and v.p: v.p.fermer(); v.p = None
        if v and engin: del self.voies[engin]; self.raccorder()

    async def tourner(self):
        avant = time.perf_counter(); page = 0.0
        while True:
            await asyncio.sleep(.005); h = time.perf_counter(); dt, avant = min(h - avant, .5), h
            for k, x in list(self.voies.items()):
                p = x.p
                if not p: continue
                while not p.entree.empty(): self.entree(x.lecteur, p.entree.get(), p.nom if len(self.voies) > 1 else 'série', p.envoyer, k)
                if not p.vif:
                    x.erreur, x.p = p.erreur, None; self.s.dire(p.erreur or 'Port série fermé.', 'alarme')
                    if k: self.fermer_serie(k)
            try: self.s.avancer(dt * self.vitesse)
            except Exception as e: self.s.arreter(); self.s.dire(f'Le simulateur s\'est arrêté : {e}', 'alarme'); import traceback; traceback.print_exc()
            if h - page > .1 and self.pages:
                page = h; x = self.situation()
                for c, vu in list(self.pages.items()):
                    o = x if vu[0] == self.s.version and vu[1] == self.nc else {**x, 'evenements': self.s.evenements[-80:], 'journal': self.s.journal[-80:], 'console': self.console[-120:]}
                    if c.envoyer(json.dumps(o).encode(), True): self.pages[c] = (self.s.version, self.nc)
                    else: self.pages.pop(c, None)

    def situation(self):
        s = self.s; axes_ = {}
        for a, t in s.m.trames.items():
            if any(c.imu for c in t['champs']): axes_.setdefault(s.engin(t['carte']).id, s.conf[a]['axe'])
        def un(k, g): p, V, i = s.P_(g), s.V_(g), s.i_(g); a = s.attache(g); return {'phase': s.phase(g), 'p': [round(x, 1) for x in p], 'geo': [round(x, 6) for x in g.vol.geo(p)], 'v': round(math.sqrt(_d(V, V)), 1), 'vz': round(V[2], 1), 'R': [[round(x, 4) for x in e] for e in g.vol.R[i][:2]], 'arme': g.arme, 'feu': g.feu, 'perdu': g.perdu, 'avec': a.id if a else None, 'imu': [round(x, 2) for x in s._imu(axes_.get(k, 'X'), g)] if s.etat != 'arret' else None}
        st = s.station
        return {'etat': s.etat, 'pause': s.pause, 't': round(s.t, 2), 'u': round(s.u, 2), 'rythme': self.vitesse, 'engins': {k: un(k, g) for k, g in s.engins.items()}, 'tete': s.tete.id, 'scenario': len(s.actions) if s.scenario and s.etat in ('compte', 'vol') else None, 'attendus': len(s.attendus), 'manques': sum(not a['recue'] for a in s.attendus),
                'sequences': s.sequences(), 'incidents': s.incidents(), 'vpannes': s.vpannes, 'modes': s.modes, 'nb': s.nb, 'vol': s.serie, 'eteintes': sorted(s.eteintes), 'muettes': [c for c, u in s.muettes.items() if u > s.u], 'clients': len(self.clients), 'station': {**st.c, 'fmt': st.fmt, 'rssi': round(st.rssi), 'snr': round(st.snr, 1)},
                'serie': self.voies[''].etat(), 'erreur_serie': self.voies[''].erreur, 'voies': {k: v.etat() for k, v in self.voies.items() if k},
                'tm': {a: {'n': d['n'], 'hex': d['hex'], 'hz': s.conf[a]['hz'], 'age': round(s.u - d['u'], 1), 'vals': {k: [x if not isinstance(x, float) or x == x and abs(x) < 1e30 else str(x), l] for k, (x, l) in s.m.relire(s.m.trames[a], d['d']).items()}} for a, d in s.der.items()}}

    def trajectoire(self):
        s = self.s; o = {}; J = [('Décollage', 0.0)]; nom = lambda g, x: f'{x} {g.nom[0].lower() + g.nom[1:] if g.role != "cansat" else g.nom}' if s.plusieurs else x; g0 = lambda g: 0 if g is s.tete else s.plan.get(('lar', g.id), 0) if g.role == 'cansat' else s.sep or 0
        for k, g in s.engins.items():
            v = g.vol; n = len(v.P); d = max(1, round(g0(g) / PAS)); p = max(1, n // 700); I = sorted({*range(0, n, p), n - 1, min(d, n - 1), *([min(n - 1, round(v.t_ouv / PAS))] if v.t_ouv else [])})
            o[k] = {'traj': [[round(i * PAS, 2), *(round(x, 1) for x in v.P[i]), v.phase[i], *(round(x, 6) for x in v.geo(v.P[i])[:2])] for i in I], 'seul': round(g0(g), 2) or None, 't_ouv': v.t_ouv, 't_sol': v.t_sol, 'fin': v.fin, 'balistique': [round(x, 6) for x in v.geo(v.base[0][-1])[:2]] if v.pose_base and v.t_ouv is not None else None,
                    'acc_max': max((max(map(abs, (_d(e, _mix(v.A[i], 1, (0, 0, 1), G0)) for e in v.R[i]))) for i in range(0, n, 3) if v.phase[i] in (2, 3, 4, 7)), default=0) / 9.80665}
            if v.t_ouv is not None and not (g.role == 'cansat' and ('lar', g.id) not in s.plan): J.append((nom(g, 'Parachute'), v.t_ouv))
            if v.t_sol and not (g.role == 'cansat' and ('lar', g.id) not in s.plan): J.append((nom(g, 'Sol'), v.t_sol))
        if not s.bi: J.append(('Fin de poussée', s.stab.fin_poussee))
        for k, t in s.plan.items():
            if k in ('sep', 'all'): J.append(('Séparation' if k == 'sep' else 'Allumage étage 2', t))
            elif k[0] == 'lar': J.append((f'Largage {s.engins[k[1]].nom}', t))
        J.append(('Apogée', s.tete.vol.apogee()[0] if s.tete.vol.t_ouv is None or s.tete.vol.apogee()[0] < s.tete.vol.t_ouv else s.tete.vol.t_ouv)); vus = []
        for n, t in sorted(J, key=lambda x: x[1]):
            if not any(a == n and abs(b - t) < .05 for a, b in vus): vus.append((n, round(t, 2)))
        return {'serie': s.serie, 'engins': o, 'J': vus, 'fin': s.fin, 'declinaison': s.vol.declinaison, 'vent': s.vol.vent, 'avis': s.avis}

    def _engin(self, g):
        s, N = self.s, self.s.N; o = {'id': g.id, 'nom': g.nom, 'role': g.role, 'par': g.par, 'rates': {k: g.modes[k] for k in RATES_DE[g.role]}, 'cartes': [k for k, b in s.m.cartes.items() if b['vehicle'] == g.id], 'stab': g.stab and {**g.stab.resume(), 'allumage': g.stab.allumage}, 'prevu': {}}
        if g.role in ('etage1', 'etage2'): m, _, est = s._masses(g); o['estime'] = est; o['prevu'] = {'masse': m, 't_para': N[g.role], 'v_desc': round(N['v_' + g.role] or 0, 1), 'apogee': N['ap_' + g.role][1], **({'t_sep': N['sep']} if g.role == 'etage1' else {'delai': N['delai'], 'poussee': 350, 'duree': 1.6})}
        if g.role == 'cansat': o['prevu'] = {'t_largage': N['lar', g.id], 'delai': 1.0, 'v_desc': round(s.sat['v'], 1) if s.sat and s.sat['v'] else 8.0}
        return o

    def mission(self):
        m, s = self.s.m, self.s
        return {'id': m.id, 'nom': m.d.get('name') or m.id, 'fichier': m.fichier, 'endianness': 'LittleEndian' if m.petit else 'BigEndian', 'bi': s.bi, 'engins': [self._engin(g) for g in s.engins.values()], 'roles': ROLES, 'cartes': [{'id': k, 'nom': b.get('label') or k, 'adresse': b['address'], 'engin': b['vehicle']} for k, b in m.cartes.items()],
                'trames': [{'apid': a, 'id': t['id'], 'nom': t['nom'], 'carte': t['carte'], 'engin': m.cartes[t['carte']]['vehicle'], 'taille': t['taille'], 'conf': s.conf[a], 'champs': [{'nom': c.nom, 'unite': c.unite, 'type': c.type, 'bits': c.n, 'enum': c.enum, 'desc': c.desc} for c in t['champs']]} for a, t in m.trames.items()],
                'tc': [{'nom': c['name'], 'code': k, 'carte': c['board'], 'critique': bool(c.get('critical')), 'desc': c.get('description') or '', 'params': c['params'], 'effet': s.effets[k], 'reponse': s.reponses[k]} for k, c in m.tc.items()], 'motifs': {k: v for k, v in m.motifs().items() if k},
                'sequences': [{'nom': n, 'desc': q['desc'], 'etapes': [{'tc': m.tc[x['code']]['name'], 'carte': m.tc[x['code']]['board'], 'delai': x['delai'], 'params': ', '.join(f"{p['name']} = {(p.get('enum') or {}).get(str(x['args'][p['name']]), x['args'][p['name']])}{' ' + p['unit'] if p.get('unit') else ''}" for p in m.tc[x['code']]['params']), 'panne': s.etapes.get((n, i)) or panne_valide({}, m)} for i, x in enumerate(q['etapes'])]} for n, q in m.sequences.items()],
                'grandeurs': {k: v[0] for k, v in GRANDEURS.items()}, 'scenario': s.scenario}

    # --- WebSocket des trames et page
    async def flux(self, r, w):
        c = None
        try:
            q = await asyncio.wait_for(lire_requete(r), 10)
            if not q: return
            if 'sec-websocket-key' not in q[2]: self.repondre(w, 426, 'text/plain; charset=utf-8', "Ce port n'envoie que des trames NECTAR, en WebSocket.".encode()); await w.drain(); return
            c = await accueillir_ws(q[2], r, w); l = Lecteur(); self.clients[c] = l; self.s.dire('Un client WebSocket est connecté.'); await c.ecouter(lambda d: self.entree(l, d if d[:2] == b'\xeb\x90' or d[-1:] in b'\r\n' else d + b'\n', 'WebSocket', lambda x: c.envoyer(x, True)))
        except (asyncio.TimeoutError, ConnectionError, OSError, ValueError): pass
        finally: self.clients.pop(c, None); w.close()

    @staticmethod
    def repondre(w, code, genre, corps, plus=''): w.write(f'HTTP/1.1 {code} .\r\nContent-Type: {genre}\r\nContent-Length: {len(corps)}\r\nCache-Control: no-store\r\nConnection: close\r\n{plus}\r\n'.encode() + corps)

    async def page(self, r, w):
        c = None
        try:
            q = await asyncio.wait_for(lire_requete(r), 10)
            if not q: return
            methode, url, t = q; hote = t.get('host', '')
            # Seule la page servie ici, ouverte sur cette machine, a le droit de commander.
            if hote.rsplit(':', 1)[0] not in ('localhost', '127.0.0.1') or t.get('origin', 'http://' + hote) != 'http://' + hote: self.repondre(w, 403, 'text/plain', b'403'); await w.drain(); return
            if url == '/suivi' and 'sec-websocket-key' in t: c = await accueillir_ws(t, r, w); self.pages[c] = (-1, -1); await c.ecouter(); return
            n = int(t.get('content-length') or 0)
            if n > 60_000_000: raise Erreur('Fichier trop gros.')
            corps = await r.readexactly(n) if n else b''
            try: genre, d, nom = await self.api(methode, url, corps); self.repondre(w, 200, genre, d, f'Content-Disposition: attachment; filename="{nom}"\r\n' if nom else '')
            except Erreur as x: self.repondre(w, 400, 'application/json', json.dumps({'erreur': str(x)}).encode())
            await w.drain()
        except (asyncio.TimeoutError, ConnectionError, OSError, ValueError, asyncio.IncompleteReadError): pass
        finally: self.pages.pop(c, None); w.close()

    def etat(self): return {'version': VERSION, 'ws': f"ws://{adresse_locale() if self.reseau else 'localhost'}:{self.port_ws}", 'libre': self.libre, 'stabtraj': self.s.stab.resume(), 'reglages': self.s.r, 'defauts': REGLAGES, 'mission': self.mission(), 'vol': self.trajectoire(), 'windows': os.name == 'nt', 'neuf': self.neuf, 'bauds': self.voies[''].bauds, 'exemples': list(EXEMPLES), 'modele': self.modele}

    async def api(self, methode, url, corps):
        from urllib.parse import unquote, parse_qs
        s = self.s; chemin, _, arg = url.partition('?'); J = 'application/json'; ok = lambda o: (J, json.dumps(o).encode(), None)
        if methode == 'GET':
            if chemin == '/': return 'text/html; charset=utf-8', PAGE.encode(), None
            if chemin == '/etat': return ok(self.etat())
            if chemin == '/vol': return ok(self.trajectoire())
            if chemin == '/mission': return ok(self.mission())
            if chemin == '/bilan': return 'text/html; charset=utf-8', bilan_html(s, self.ecarts), None
            if chemin == '/trace': return ok({'nom': f'Repris du vol de {datetime.now().strftime("%H:%M")}', 'depart': scenario_depart(s), 'actions': [{k: v for k, v in a.items()} for a in s.trace if a['faire'] in ACTIONS]})
            if chemin == '/ports': return ok(ports_serie())
            if chemin == '/altitude':
                q = parse_qs(arg); la, lo = nombre(q.get('lat', [''])[0]), nombre(q.get('lon', [''])[0])
                if la is None or lo is None: raise Erreur('Point illisible.')
                return ok({'alt': await asyncio.to_thread(altitude_ign, la, lo)})
            m = s.m.id; f = chemin.rsplit('/', 1)[-1]
            if f == 'rejeu': return 'application/x-ndjson', await asyncio.to_thread(s.rejeu), f'{m}_rejeu.jsonl'
            if f == 'binaire': return 'application/octet-stream', await asyncio.to_thread(s.rejeu, True), f'{m}_trames.bin'
            if f == 'reel': return 'text/csv; charset=utf-8', await asyncio.to_thread(s.reel), f'{m}_mouvement_reel.csv'
            if f == 'evenements': return 'text/csv; charset=utf-8', evenements_csv(s), f'{m}_evenements.csv'
            if f == 'scenario': return J, json.dumps(s.scenario or {'scenario': 1, 'nom': 'Scénario', 'mission': m, 'depart': scenario_depart(s), 'actions': []}, ensure_ascii=False, indent=2).encode(), f'{m}_scenario.json'
            if f == 'mission': return J, json.dumps(s.m.d, ensure_ascii=False, indent=2).encode(), f'{m}.json'
            if f.startswith('bds_') and f[4:].isdigit() and int(f[4:]) in s.m.trames: return J, json.dumps(s.m.bds(int(f[4:])), ensure_ascii=False, indent=2).encode(), f'{m}_{f[4:]}_decom.json'
        elif methode == 'POST':
            if chemin == '/stabtraj':
                q = parse_qs(arg); s._au_sol('Changer de StabTraj'); x = await asyncio.to_thread(StabTraj, corps, (q.get('nom') or [''])[0]); ou = s.changer_stab(x, (q.get('engin') or [None])[0])
                if not x.en_vol: s.regler({'vent': x.vent, **({'alt': x.altitude} if x.altitude > 0 else {}), **({} if s.bi else {'para': s.r['para'] if x.para else 'tc' if x.k_para else 'jamais'})})
                return ok({**self.etat(), 'range': ou})
            if chemin == '/journal': self.ecarts = comparer(s, lire_journal(corps)); return ok({'n': len(self.ecarts), 'ecarts': sum(e['verdict'] == 'alarme' for e in self.ecarts), 'attention': sum(e['verdict'] == 'attention' for e in self.ecarts)})
            if chemin == '/mission':
                try: d = json.loads(corps.decode('utf-8-sig'))
                except ValueError: raise Erreur("Ce fichier n'est pas du JSON.") from None
                m = Mission(d, unquote(arg)); s.arreter(); s.charger(m); self.raccorder(); self.neuf = False; self.modele = ''; return ok(self.etat())
            o = json.loads(corps or b'{}')
            if chemin == '/nom': s.renommer(str(o.get('nom') or '')); self.neuf = False; return ok(self.etat())
            if chemin == '/exemple':
                m = Mission(exemple(o['nom'])); m = m.renommer(o['mission']) if o.get('mission') else m; self.neuf = False; self.modele = o['nom']; s.arreter(); s.charger(m); self.raccorder()
                return ok(self.etat())
            if chemin == '/engin': s.regler_engin(str(o.get('id')), o); self.raccorder(); return ok({'mission': self.mission(), 'vol': self.trajectoire(), 'reglages': s.r})
            if chemin == '/scenario':
                if not o.get('actions') and s.joue: s.reparer(); s.actions = []; s.joue = False       # les pannes laissées par le scénario partent avec lui
                s.scenario = scenario_valide(o, s) if o.get('actions') or any((o.get('depart') or {}).values()) else None; s.version += 1; return ok(self.mission())
            if chemin == '/reglages': s.regler(o); return ok({'reglages': s.r, 'vol': self.trajectoire()})
            if chemin == '/trame':
                k = s.conf[int(o['apid'])]
                if 'hz' in o:
                    v = nombre(o['hz'])
                    if v is None or not .1 <= v <= 100: raise Erreur('Cadence : il faut un nombre de 0,1 à 100 trames par seconde.')
                    k['hz'] = s.defaut[int(o['apid'])]['hz'] = v
                if 'actif' in o: k['actif'] = bool(o['actif'])
                if o.get('axe') in ('X', 'Y', 'Z'): k['axe'] = o['axe']
                if 'champ' in o:
                    c = k['champs'][o['champ']]
                    if o.get('source') in GRANDEURS: c['source'] = o['source']
                    if 'valeur' in o:
                        v = nombre(o['valeur']); c['valeur'] = v
                        if c['source'] == 'etat' and v is not None: s.etats[int(o['apid']), o['champ']] = int(v)
                return ok(self.mission())
            if chemin == '/tc':
                k = int(o['code'])
                if k not in s.m.tc: raise Erreur('Télécommande inconnue.')
                if 'effet' in o: s.effets[k] = {x: v for x, v in o['effet'].items() if x in ('type', 'apid', 'champ', 'valeur')}
                if 'reponse' in o: s.reponses[k] = panne_valide({**s.reponses[k], **o['reponse']} if o['reponse'].get('type', s.reponses[k]['type']) == s.reponses[k]['type'] else o['reponse'], s.m)
                return ok(self.mission())
            if chemin == '/etape':
                k = (str(o['nom']), int(o['i']))
                if k[0] not in s.m.sequences or not 0 <= k[1] < len(s.m.sequences[k[0]]['etapes']): raise Erreur('Étape inconnue.')
                a = s.etapes.get(k) or panne_valide({}, s.m); n = o['panne']; n = panne_valide({**a, **n} if n.get('type', a['type']) == a['type'] else n, s.m); s.etapes.pop(k, None)
                if n['type'] != 'normal': s.etapes[k] = n
                return ok(self.mission())
            if chemin == '/liaison':
                if 'port' in o:
                    if o['port']: self.ouvrir_serie(str(o['port']).strip(), o.get('bauds') or 115200, o.get('engin') or '')
                    else: self.fermer_serie(o.get('engin') or '')
                if o.get('fmt') in (0, 1, 2, 3):
                    for v in self.voies.values(): v.station.fmt = o['fmt']
                if o.get('ligne'): self.entree(Lecteur(), o['ligne'].encode() + b'\n', 'console', lambda b: None)
                return ok({})
            if chemin == '/commande':
                a = o.get('action')
                if 'rythme' in o: self.vitesse = max(.1, min(20.0, float(o['rythme'])))
                if a == 'demarrer': s.demarrer()
                elif a == 'arreter': s.arreter()
                elif a == 'feu': s.mise_a_feu(max(0, min(600, int(o.get('compte') or 0))))
                elif a == 'annuler': s.annuler()
                elif a == 'rampe': s.rampe()
                elif a == 'pause': s.pause = not s.pause
                elif a == 'aller': s.aller(o['t'])
                elif a == 'incident': s.incident(o.get('genre'), o.get('duree', 10), o.get('carte'), o.get('engin') or None)
                elif a == 'reparer': s.reparer()
                elif a == 'carte': s.couper(o.get('carte'))
                return ok(self.situation())
        raise Erreur('Adresse inconnue.')


MODELES = {'fusex': 'FX99, fusex', 'cansat': 'Fusex et CanSat', 'bietage': 'Bi-étage', 'bietage-cansat': 'Bi-étage et CanSat'}


def altitude_ign(lat, lon):
    """Altitude du sol par le service de calcul altimétrique de l'IGN."""
    try:
        with urllib.request.urlopen(f'https://data.geopf.fr/altimetrie/1.0/calcul/alti/rest/elevation.json?lon={lon:.6f}&lat={lat:.6f}&resource=ign_rge_alti_wld&zonly=true', timeout=6) as r: v = json.load(r)['elevations'][0]
    except Exception: raise Erreur("Altitude non trouvée en ligne : saisissez-la.") from None
    if v < -1000: raise Erreur("L'IGN ne connaît pas l'altitude de ce point : saisissez-la.")
    return v


def adresse_locale():
    import socket
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try: s.connect(('192.0.2.1', 9)); return s.getsockname()[0]
    except OSError: return 'localhost'
    finally: s.close()


def exemple(nom):
    if nom not in EXEMPLES: raise Erreur('Exemple inconnu.')
    x = EXEMPLES[nom]; return x() if callable(x) else json.loads(zlib.decompress(base64.b64decode(x)))


async def servir(a, sim, neuf=False, modele_=''):
    app = Application(sim, a.port, a.reseau); app.neuf, app.modele = neuf, modele_; app.vitesse = a.rythme; p = 0
    if a.serie:
        app.ouvrir_serie(a.serie, a.bauds); print(f'Port série : {app.serie.chemin}, {a.bauds} bauds')
    for x in a.serie_engin or []:
        k, _, n = x.partition('=')
        if k.upper() not in sim.engins or not n: raise Erreur(f"--serie-engin {x} : il faut ENGIN=PORT, avec un engin parmi {', '.join(sim.engins)}.")
        app.ouvrir_serie(n, a.bauds, k.upper()); print(f'Port série de {sim.engins[k.upper()].nom} : {app.voies[k.upper()].p.chemin}')
    try: await asyncio.start_server(app.flux, '0.0.0.0' if a.reseau else '127.0.0.1', a.port)
    except OSError: app.libre = False; print(f"Le port {a.port} est déjà pris : fermez l'autre programme ou choisissez-en un autre avec --port.")
    for x in range(a.page, a.page + 10):
        try: await asyncio.start_server(app.page, '127.0.0.1', x); p = x; break
        except OSError: pass
    if p: print(f'Application : http://localhost:{p}')
    if app.libre: print(f"WebSocket   : ws://{adresse_locale() if a.reseau else 'localhost'}:{a.port}")
    print('Ctrl+C pour quitter.')
    if p and not a.direct and not a.sans_page: webbrowser.open(f'http://localhost:{p}')
    if a.direct: sim.demarrer(); sim.r['boucle'] or sim._apres(sim.r['avant'], lambda: sim.etat == 'rampe' and sim.mise_a_feu())
    await app.tourner()


def principal():
    for f in (sys.stdout, sys.stderr):
        if hasattr(f, 'reconfigure'): f.reconfigure(encoding='utf-8', errors='replace')
    p = argparse.ArgumentParser(description='Simulateur de vol pour NECTAR-MC, à partir d\'un StabTraj et d\'un fichier mission.')
    p.add_argument('fichiers', nargs='*', help='StabTraj .xlsx et fichier mission .json, dans n\'importe quel ordre ; pour un bi-étage, le StabTraj de la fusée complète et ceux des étages'); p.add_argument('--modele', choices=list(MODELES), help='mission de départ, sans fichier mission'); p.add_argument('--scenario', metavar='PANNES.json', help='scénario à jouer au premier vol')
    p.add_argument('--mission', metavar='FX98', help='nom de la mission, à la place de celui du fichier'); p.add_argument('--fichier', metavar='VOL.jsonl', help='écrit un vol complet dans un rejeu .jsonl (ou .bin), puis quitte'); p.add_argument('--direct', action='store_true', help="émet sans passer par la page et décolle après l'attente sur rampe")
    p.add_argument('--serie', metavar='COM11', help='port série côté simulateur'); p.add_argument('--serie-engin', action='append', metavar='CANSAT=COM13', help='port à part pour un engin'); p.add_argument('--bauds', type=int, default=115200); p.add_argument('--port', type=int, default=8765, help='port WebSocket des trames (8765)'); p.add_argument('--page', type=int, default=8770, help="port de l'application (8770)")
    p.add_argument('--reseau', action='store_true', help='rend le WebSocket accessible aux autres machines du réseau'); p.add_argument('--sans-page', action='store_true', help="n'ouvre pas le navigateur"); p.add_argument('--rythme', type=float, default=1)
    g = p.add_argument_group('réglages du vol'); aides = {'lat': 'latitude de la rampe', 'lon': 'longitude de la rampe', 'alt': 'altitude du sol, en mètres', 'azimut': 'azimut de tir, en degrés', 'vent': 'vent en m/s (sinon celui du StabTraj)', 'vent_de': "direction d'où vient le vent", 'avant': 'secondes sur rampe avant le décollage', 'perte': '%% de trames perdues', 'crc_faux': '%% de trames au CRC faux', 'perte_tc': '%% de télécommandes perdues'}
    for k, h in aides.items(): g.add_argument('--' + k.replace('_', '-'), dest=k, type=float, help=h)
    g.add_argument('--para', choices=CHOIX['para'], help='ouverture du parachute'); g.add_argument('--parfait', action='store_true', help='capteurs sans défaut'); g.add_argument('--boucle', action='store_true', help='enchaîne les vols'); g.add_argument('--direct-radio', action='store_true', help='sans RSSI ni SNR (AT+FMT=3)')
    a = p.parse_args()
    try:
        S, m, sc = [], None, None
        for f in [*a.fichiers, *([a.scenario] if a.scenario else [])]:
            try:
                with open(f, 'rb') as x: d = x.read()
            except OSError as e: raise Erreur(f'{f} : {e.strerror}') from None
            if not f.lower().endswith('.json'): S.append(StabTraj(d, os.path.basename(f))); continue
            try: d = json.loads(d.decode('utf-8-sig'))
            except ValueError: raise Erreur(f"{f} n'est pas du JSON.") from None
            if f == a.scenario or isinstance(d, dict) and 'actions' in d and 'telemetry' not in d: sc = d
            else: m = Mission(d, os.path.basename(f))
        S.sort(key=lambda s: s.en_vol); choix = MODELES[a.modele or ('bietage' if any(x.en_vol for x in S) else 'fusex' if S else 'bietage-cansat')]
        if S and S[0].en_vol: raise Erreur(f"{S[0].fichier} commence en vol : il manque le StabTraj de la fusée complète.")
        r = {k: getattr(a, k) for k in (*aides, 'para') if getattr(a, k) is not None}
        if S and S[0].altitude > 0: r.setdefault('alt', S[0].altitude)
        sim = Simulation(S[0] if S else vol_exemple(), m or Mission(exemple(choix)), {**r, 'bruit': not a.parfait, 'boucle': a.boucle}); a.mission and sim.renommer(a.mission); sim.station.fmt = 3 if a.direct_radio else 2
        for x in S[1:]: print(f'{x.fichier} : {sim.changer_stab(x)}')
        for x in sim.avis: print(x)
        if sc: sim.scenario = scenario_valide(sc, sim)
        if a.fichier:
            d = sim.rejeu(a.fichier.lower().endswith('.bin'))
            with open(a.fichier, 'wb') as f: f.write(d)
            print(f"{a.fichier} : {sim.r['avant'] + sim.fin + 20:.0f} s de télémesure de {sim.m.id}"); return
        asyncio.run(servir(a, sim, not a.fichiers and not a.mission and not a.modele, '' if m else choix))
    except Erreur as x: sys.exit(str(x))
    except KeyboardInterrupt: pass


# ==================================================================== Données
# Page de l'application, compressée. Elle contient Leaflet 1.9.4 (BSD-2) et IBM Plex (SIL OFL 1.1).
PAGE = ''
# Fichiers mission d'exemple de la documentation de NECTAR-MC, compressés.
EXEMPLES = {'Bi-étage et CanSat': lambda: modele(True, True), 'Bi-étage': lambda: modele(True, False), 'Fusex et CanSat': lambda: modele(False, True),
            'FX99, fusex': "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",
            'FX42, fusex et CanSat de la doc': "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",
            'FX1, traceur WASP et centrale': mission_wasp}


V4 = {}


# ==================================================================== Interface de la v4
class AppV4(Application):
    """Même simulateur, même serveur : seule la page change. L'interface de la v3 reste à l'adresse /classique."""

    def scene(self):
        s = self.s; o = {}; J = []; nom = lambda g, x: f'{x} {g.nom[0].lower() + g.nom[1:] if g.role != "cansat" else g.nom}' if s.plusieurs else x
        for k, g in s.engins.items():
            v = g.vol; n = len(v.P); largue = g.role != 'cansat' or ('lar', g.id) in s.plan; seul = s.plan.get(('lar', g.id)) if g.role == 'cansat' else None if g is s.tete else s.sep; I = []; i = 0
            while i < n: I.append(i); i += 20 if v.phase[i] == 5 and (v.t_ouv is None or i * PAS > v.t_ouv + 2) else 60 if v.phase[i] == 6 else 5
            I = sorted({*I, n - 1, *(min(n - 1, round(x / PAS)) for x in (seul, v.t_ouv) if x)}); d = []
            for i in I: p, (nez, y, _) = v.P[i], v.R[i][:3]; d += [round(i * PAS, 2), *(round(x, 1) for x in p), *(round(x, 3) for x in nez), *(round(x, 3) for x in y), v.phase[i]]
            o[k] = {'d': d, 'seul': seul, 't_ouv': v.t_ouv if largue else None, 't_sol': v.t_sol if largue else None, 'largue': largue}
            if largue and v.t_ouv is not None: J.append((v.t_ouv, nom(g, 'Parachute'), k))
            if largue and v.t_sol: J.append((v.t_sol, nom(g, 'Sol'), k))
        t = s.tete; J.append((0.0, 'Décollage', '*')); J.append((min(t.vol.apogee()[0], t.vol.t_ouv or 1e9), 'Apogée', t.id))
        for k, x in s.plan.items():
            if k == 'sep': J.append((x, 'Séparation', '*'))
            elif k == 'all': J.append((x, 'Allumage étage 2', s.e2.id))
            elif k[0] == 'lar': J.append((x, 'Largage ' + s.engins[k[1]].nom, k[1]))
        if not s.bi: J.append((s.stab.fin_poussee, 'Fin de poussée', t.id))
        return {'serie': s.serie, 'mission': s.m.id, 'pad': {k: s.r[k] for k in ('lat', 'lon', 'alt', 'azimut')}, 'engins': o, 'J': [{'t': round(a, 2), 'nom': b, 'engin': c if c != '*' else t.id} for a, b, c in sorted(J)], 'fin': s.fin, 'sep': s.sep, 'vvent': list(s.vol.vvent[:2]), 'avis': s.avis}

    async def api(self, methode, url, corps):
        chemin = url.partition('?')[0]
        if methode == 'GET':
            if chemin in V4: genre, x = V4[chemin]; return genre + '; charset=utf-8', x(), None
            if chemin == '/classique': return await super().api('GET', '/', b'')
            if chemin == '/scene': return 'application/json', json.dumps(self.scene(), separators=(',', ':')).encode(), None
            if chemin == '/situation': return 'application/json', json.dumps({**self.situation(), 'evenements': self.s.evenements[-80:], 'journal': self.s.journal[-80:]}).encode(), None
        return await super().api(methode, url, corps)


Application = AppV4


if __name__ == '__main__':
    principal()

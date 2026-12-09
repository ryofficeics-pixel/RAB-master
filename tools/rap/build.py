#!/usr/bin/env python3
"""Build rap-to-rab_V2.html from quotation-to-ts_V7.html (generator Excel dipakai ulang) + sumber di folder ini.

Jalankan dari root repo:  python3 tools/rap/build.py
Setiap potongan V7 diambil lewat penanda teks yang harus muncul tepat satu kali; bila V7 berubah dan
penanda hilang, build berhenti dengan pesan jelas (tidak menghasilkan file setengah jadi).
"""
import os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, 'quotation-to-ts_V7.html')
OUT = os.path.join(ROOT, 'rap-to-rab_V2.html')


def die(msg):
    sys.exit('BUILD GAGAL: ' + msg)


def one(text, needle, what):
    n = text.count(needle)
    if n != 1:
        die(f'penanda "{what}" muncul {n}x (harus 1): {needle[:80]!r}')
    return text.index(needle)


def rep(text, old, new, what):
    one(text, old, what)
    return text.replace(old, new)


def read(name):
    with open(os.path.join(HERE, name), encoding='utf-8') as f:
        return f.read()


v7 = open(SRC, encoding='utf-8').read()
lines = v7.split('\n')

# ---------- head / css ----------
i_style_end = one(v7, '</style>', 'akhir style')
head = v7[:i_style_end]
head = rep(head, '<title>Quotation PDF ke Time Schedule Excel</title>', '<title>RAP ke RAB + Time Schedule (Excel) V2</title>', 'title')
head += read('rap.css') + '\n</style></head><body>'

# ---------- script inti V7: dari <script> sampai module.exports (makeXlsx & helper) ----------
i_s = one(v7, '</div></main><script>\n', 'awal script') + len('</div></main><script>\n')
i_e = one(v7, "if(typeof module!=='undefined')module.exports", 'module.exports')
core = v7[i_s:i_e]

# patch makeXlsx (ADMIN): prefill RAP ke BOBOT PEK / AHS / AHSP / MATERIAL + sheet RAP
P = [
    ("  if (m.fmode === 'owner') {\n    [\n      'BOBOT PEK',",
     "  if (m.fmode === 'owner') {\n    const RAPF = m.rap ? rapPrefill(m, flat) : null;\n    [\n      'BOBOT PEK',", 'owner start'),
    ("put(bpa, cl(BP.UP[k]) + q, null, isI ? {bd: 1, fill: YEL, fmt: MN} : {bd: 1});",
     "const rq = isI && RAPF ? RAPF.row[q] : null, uv = rq && rq.up[k] != null ? rq.up[k] : null;\n"
     "          put(bpa, cl(BP.UP[k]) + q, uv, isI ? {bd: 1, fill: YEL, fmt: MN} : {bd: 1});\n"
     "          if (uv != null) put(bpa, cl(BP.GD[k]) + q, rq.gd[k]);", 'UP'),
    ("put(bpa, 'AH' + q, null, isI ? {bd: 1, fill: YEL, al: {horizontal: 'center'}, fmt: '@'} : {bd: 1});",
     "put(bpa, 'AH' + q, isI && RAPF && RAPF.row[q] && RAPF.row[q].code ? RAPF.row[q].code : null, isI ? {bd: 1, fill: YEL, al: {horizontal: 'center'}, fmt: '@'} : {bd: 1});", 'AH'),
    ("const f = ahsF_(r);", "const f = ahsF_(r), ax = RAPF ? RAPF.ahs[r - AH.R0] : null;", 'ahs loop'),
    ("put(ahsS, 'A' + r, null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", "put(ahsS, 'A' + r, ax ? ax.row : null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", 'ahs A'),
    ("put(ahsS, 'C' + r, null, {bd: 1, fill: YEL});", "put(ahsS, 'C' + r, ax ? ax.name : null, {bd: 1, fill: YEL});", 'ahs C'),
    ("put(ahsS, 'E' + r, null, {bd: 1, fill: YEL, fmt: '#,##0.####'});", "put(ahsS, 'E' + r, ax ? ax.koef : null, {bd: 1, fill: YEL, fmt: '#,##0.####'});", 'ahs E'),
    ("put(ahsS, 'G' + r, null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", "put(ahsS, 'G' + r, ax ? 'KANTOR' : null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", 'ahs G'),
    ("put(ahsS, 'L' + r, null, {bd: 1});", "put(ahsS, 'L' + r, ax ? ax.tag : null, {bd: 1});", 'ahs L'),
    ("const f = ahspF_(r);", "const f = ahspF_(r), cx = RAPF ? RAPF.cat[r - AP.R0] : null;", 'ahsp loop'),
    ("['A', 'B', 'C', 'D', 'E', 'F', 'G'].forEach(c => put(apS, c + r, null, {bd: 1, fmt: c === 'A' ? '@' : undefined}));",
     "['A', 'B', 'C', 'D', 'E', 'F', 'G'].forEach((c, j) => put(apS, c + r, cx ? cx[j] : null, {bd: 1, fmt: c === 'A' ? '@' : undefined}));", 'ahsp A-G'),
    ("put(apS, 'H' + r, null, {bd: 1, fmt: '#,##0.0000'});", "put(apS, 'H' + r, cx ? cx[7] : null, {bd: 1, fmt: '#,##0.0000'});", 'ahsp H'),
    ("put(apS, 'I' + r, null, {bd: 1, fmt: MN});", "put(apS, 'I' + r, cx && cx[8] != null ? cx[8] : null, {bd: 1, fmt: MN});", 'ahsp I'),
    ("put(apS, 'K' + r, null, {bd: 1});", "put(apS, 'K' + r, cx && cx[9] ? cx[9] : null, {bd: 1});", 'ahsp K'),
    ("const f = matF_(r);", "const f = matF_(r), mx = RAPF ? RAPF.mat[r - MT.R0] : null;", 'mat loop'),
    ("put(matS, 'A' + r, null, {bd: 1, fill: YEL});", "put(matS, 'A' + r, mx ? mx.name : null, {bd: 1, fill: YEL});", 'mat A'),
    ("put(matS, 'B' + r, null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", "put(matS, 'B' + r, mx ? mx.sat : null, {bd: 1, fill: YEL, al: {horizontal: 'center'}});", 'mat B'),
    ("put(matS, 'C' + r, null, {bd: 1, fill: YEL, fmt: MN});", "put(matS, 'C' + r, mx ? mx.harga : null, {bd: 1, fill: YEL, fmt: MN});", 'mat C'),
    ("put(matS, 'D' + r, null, {bd: 1, fmt: 'dd-mmm-yyyy'});", "put(matS, 'D' + r, mx ? RAP_TODAY() : null, {bd: 1, fmt: 'dd-mmm-yyyy'});", 'mat D'),
    ("put(matS, 'E' + r, null, {bd: 1, fill: YEL});", "put(matS, 'E' + r, mx ? mx.ket : null, {bd: 1, fill: YEL});", 'mat E'),
    ("    buildPetunjuk();\n", "    buildPetunjuk();\n    if (RAPF) buildRapSheets(sh('RAP'), sh('RAP RINCIAN'), put, m, flat);\n", 'petunjuk'),
]
for old, new, what in P:
    core = rep(core, old, new, what)

# data katalog AHSP + harga Semarang: diambil dari teks script GAS di V7 (di dalam template literal: \\ -> \)
def grab(prefix):
    ls = [l for l in lines if l.startswith(prefix)]
    if len(ls) != 1:
        die(f'data {prefix} tidak ditemukan tepat 1x')
    return ls[0][len(prefix):].rstrip().rstrip(';').replace('\\\\', '\\')

kat = grab('var AHSP_KATALOG=')
smg = grab('var AHSP_SEMARANG=')

# ---------- helper UI V7 yang dipakai ulang (per baris, lewat awalan unik) ----------
def line_of(prefix):
    ls = [l for l in lines if l.startswith(prefix)]
    if len(ls) != 1:
        die(f'baris helper "{prefix}" muncul {len(ls)}x')
    return ls[0]

helpers = '\n'.join(line_of(p) for p in [
    "const $=id=>document.getElementById(id),esc=",
    "let M=null;const say=",
    "const load=src=>",
    "const iso=d=>",
    "function pmTxt(){",
    "function weeks(){",
    "function pels(){",
    "function addPel(v){",
])
# termin + tooltip + PT/logo
i_tm = v7.index('let TM=defTermin(4);\n')
i_tm2 = v7.index('renderT();\n', i_tm) + len('renderT();\n')
termin = v7[i_tm:i_tm2]
tipl = line_of("const tip=$('tip');")
i_co = one(v7, "const PRE=[{name:", 'PRE')
i_co2 = one(v7, 'coLoad();coApply();', 'coLoad') + len('coLoad();coApply();')
company = v7[i_co:i_co2]

body = read('ui.html')
js = read('tpl.js') + '\n' + read('rap.js')

out = (head + '\n' + body + '\n<script>\n' + core +
       '\n/* ===== RAP: data katalog (dari V7) ===== */\nconst AHSP_KAT=' + kat + ';\nconst HARGA_SMG=' + smg + ';\n' +
       helpers + '\n' + termin + tipl + '\n' + company + '\n' + js + '\n</script></body></html>\n')
with open(OUT, 'w', encoding='utf-8') as f:
    f.write(out)
print('OK', OUT, len(out), 'bytes')

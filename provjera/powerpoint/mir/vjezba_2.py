"""Vježba 2: smjerni kut i duljina (2. geodetski zadatak), orijentacija i polarna metoda (1.).

Excel predložak i provjera: ``provjera.excel`` s profilom ``profili/excel/mir_vjezba_2.toml``
(listovi „Smjerni kut i duljina” i „Polarna metoda”). Primjeri se računaju funkcijama iz
``provjera.zajednicko.geodezija``.
"""

import math

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _krug,
    _mreza,
    _okvir,
    _popis,
    _run,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import OZNAKA
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Smjerni kut i duljina"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_2.xlsx"

# Primjer lista 1: stajalište A i točke 1–4 (po jedna u svakom kvadrantu).
A = (512340.25, 5021875.40)
TOCKE = {1: (512498.71, 5022010.92), 2: (512455.06, 5021702.33),
         3: (512201.84, 5021760.17), 4: (512268.39, 5022033.58)}
# Primjer lista 2: stajalište S, orijentacijska točka T, očitanja i duljine.
S = (512340.25, 5021875.40)
TT = (512655.38, 5022102.85)
R_T = g.iz_dms(12, 40, 15)
NOVE = {1: (g.iz_dms(118, 22, 40), 84.36), 2: (g.iz_dms(205, 7, 3), 126.90),
        3: (g.iz_dms(331, 54, 28), 57.12)}


def _m(v: float, dec: int = 2) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 2", biljeske=(
        "Vježba primjenjuje 3. predavanje. Prvi list je 2. geodetski zadatak u sva četiri "
        "kvadranta, drugi list je orijentacija stajališta i polarna metoda – isti račun "
        "koristit ćemo u poligonskom vlaku i tahimetriji."))
    brojke = [("ν, d", "iz koordinata"), ("I–IV", "sva četiri kvadranta"),
              ("z", "orijentacija stajališta"), ("4 boda", "predaja u 4. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = c.Pt(36)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "List 1 – Smjerni kut i duljina: od stajališta A prema četiri točke",
        "List 2 – Polarna metoda: orijentacija na poznatu točku i koordinate novih točaka",
        "Kutovi u ° ′ ″ (0°–360°), koordinate i duljine u metrima na cm",
    ], ime="Ciljevi", sz=20, razmak=12)


def _list1_shema(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "List 1: smjerni kut i duljina", biljeske=(
        "Četiri točke leže u četiri različita kvadranta – formula za ν mora vrijediti u svima. "
        "Kvadrant upisujete kao broj 1–4, a za točku 1 računate i obrnuti smjerni kut."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.6, 5.2, -230, 230, -230, 230)
    c.linija(pl, (0, -210), (0, 210), ime="Os x", boja=T.ACCENT_4, debljina=1.5, crtkano=True,
             strelica=True)
    c.linija(pl, (-210, 0), (210, 0), ime="Os y", boja=T.ACCENT_4, debljina=1.5, crtkano=True,
             strelica=True)
    c.oznaka(pl, (0, 210), "+x", ime="Natpis +x", pomak=(0.3, 0.05), sz=15, b=True, w=0.5)
    c.oznaka(pl, (210, 0), "+y", ime="Natpis +y", pomak=(0, 0.28), sz=15, b=True, w=0.5)
    for i, (y, x) in TOCKE.items():
        t = (y - A[0], x - A[1])
        c.linija(pl, (0, 0), t, ime=f"Pravac {i}", boja=T.ACCENT_1, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {i}", boja=T.ACCENT_1, d=0.2)
        kv = g.kvadrant(*t)
        c.oznaka(pl, t, f"{i} ({['I', 'II', 'III', 'IV'][kv - 1]})", ime=f"Natpis {i}",
                 pomak=(0.0, -0.3 if t[1] > 0 else 0.3), sz=16, b=True, w=1.0)
    c.tocka(pl, (0, 0), ime="Stajalište A", vrsta="trokut", boja=T.TEXT_2, d=0.26)
    c.oznaka(pl, (0, 0), "A", ime="Natpis A", pomak=(-0.25, 0.25), sz=18, b=True, w=0.4)
    x = X0 + 6.1
    koraci = [
        ("Δy, Δx", "razlike koordinata: točka − A"),
        ("Kvadrant", "broj 1–4 iz predznaka Δy i Δx"),
        ("ν", "smjerni kut 0°–360°, u ° ′ ″"),
        ("d", "√(Δy² + Δx²)"),
        ("ν 1→A", "obrnuti smjerni kut: ± 180°"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(5, 1, x, Y0 + 0.1, W - x - X0, 5.2, 0.12),
                                                  koraci, strict=True)):
        xx, yy, ww, hh = okv
        _kartica(s, xx, yy, ww, hh, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.6,
                 sidro=MSO_ANCHOR.MIDDLE, sz=16)
        _krug(s, xx + 0.15, yy + hh / 2 - 0.22, 0.44, str(i + 1), ime=f"Broj koraka {i + 1}",
              sz=15)


def _list1_primjer(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer lista 1", biljeske=(
        "Ovo je potpuno riješen primjer s podacima kakve dobivate u osobnom predlošku. "
        "Kvadrant i smjerni kut provjerite skicom: točka 2 je jugoistočno od A, pa ν mora biti "
        "između 90° i 180°."))
    redovi = [["Točka", "y (E)", "x (N)", "Δy", "Δx", "Kv.", "ν", "d"],
              ["A", _m(A[0]), _m(A[1]), "", "", "", "", ""]]
    for i, (y, x) in TOCKE.items():
        dy, dx = y - A[0], x - A[1]
        redovi.append([str(i), _m(y), _m(x), _m(dy), _m(dx), str(g.kvadrant(dy, dx)),
                       g.dms_tekst(g.smjerni_kut(*A, y, x)), _m(g.duljina(*A, y, x))])
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Primjer", sz=16, visina_retka=0.55,
              sirine=[1.0, 1.85, 1.95, 1.3, 1.3, 0.75, 2.0, W - 2 * X0 - 10.15])
    v1 = g.smjerni_kut(*A, *TOCKE[1])
    c.formula(s, X0, Y0 + 3.75, W - 2 * X0, 0.75, [
        f"ν 1→A = ν A→1 + 180° = {g.dms_tekst(v1)} + 180° = {g.dms_tekst(g.obrnuti_smjerni(v1))}",
    ], ime="Obrnuti", sz=22, poravnanje=PP_ALIGN.CENTER)
    o = _okvir(s, X0, Y0 + 4.7, W - 2 * X0, 0.6, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "Kontrola skicom: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "predznaci Δy, Δx → kvadrant → raspon kuta ν", 18, T.TEXT_1)


def _excel_kvadrant(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kvadrant i smjerni kut u Excelu", biljeske=(
        "Dva načina: klasični (arctg |Δy/Δx| i kvadrant) i ATAN2 koji sam određuje kvadrant. "
        "Pažnja: Excelov ATAN2 prima (x; y), dakle (Δx; Δy). MOD(…;360) svodi kut na 0–360°."))
    stavke = [
        ("Kvadrant (1–4)",
         "=IF(AND(E9>=0;F9>0);1;IF(AND(E9>0;F9<=0);2;IF(AND(E9<=0;F9<0);3;4)))"),
        ("Smjerni kut – ATAN2", "=MOD(DEGREES(ATAN2(F9;E9));360)"),
        ("Smjerni kut – klasično", "φ =DEGREES(ATAN(ABS(E9/F9))), pa prema kvadrantu\n"
                                   "I: φ · II: 180° − φ · III: 180° + φ · IV: 360° − φ"),
        ("Duljina", "=SQRT(E9^2+F9^2)"),
    ]
    for i, (okv, (naslov, formula)) in enumerate(zip(_mreza(4, 1, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                            0.2), stavke, strict=True)):
        o = _kartica(s, *okv, naslov, formula, ime=f"Excel {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=17)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = "Consolas"


def _list2_shema(prs, W) -> None:
    ni_st = g.smjerni_kut(*S, *TT)
    zk = (ni_st - R_T) % 360
    s = _slajd(prs, p.SAMO_NASLOV, "List 2: orijentacija i polarna metoda", biljeske=(
        "Na stajalištu S viziramo poznatu točku T i nove točke 1–3; za svaku imamo očitanje "
        "horizontalnog kruga r i horizontalnu duljinu d. Iz koordinata S i T računamo ν_ST, "
        "pa orijentacijski kut z. Zatim ν = r + z i 1. geodetski zadatak."))
    # Shema nije u mjerilu: T na 230, nove točke na 120 + d (smjerovi su točni).
    pl = c.Platno(s, X0, Y0 + 0.1, 5.8, 5.2, -240, 240, -240, 250)
    st = (0.0, 0.0)
    t = c.polarno(st, ni_st, 230)
    c.os_sjevera(pl, st, 1.8, ime="Sjever", tekst="+x")
    c.linija(pl, st, t, ime="Vizura T", boja=T.TEXT_2, debljina=2.5)
    c.tocka(pl, t, ime="Točka T", vrsta="trokut", boja=T.TEXT_2, d=0.24)
    c.oznaka(pl, t, "T", ime="Natpis T", pomak=(0.25, -0.2), sz=18, b=True, w=0.4)
    for i, (r, d) in NOVE.items():
        ni = (r + zk) % 360
        tocka = c.polarno(st, ni, 120 + d)
        c.linija(pl, st, tocka, ime=f"Vizura {i}", boja=T.ACCENT_1, debljina=2)
        c.tocka(pl, tocka, ime=f"Točka {i}", boja=T.ACCENT_1, d=0.2)
        c.oznaka(pl, tocka, str(i), ime=f"Natpis {i}", pomak=(0.25, -0.2), sz=18, b=True, w=0.4)
    c.luk(pl, st, 0.75, 0, ni_st, ime="ν_ST", boja=T.ACCENT_3, debljina=2.5, strelica=True)
    x, y = c.tocka_na_luku(pl, st, 1.05, ni_st / 2)
    c.natpis(s, x, y, "νST", ime="Natpis νST", sz=18, i=True, boja=T.ACCENT_3, w=0.7,
             font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište", vrsta="trokut", boja=T.TEXT_2, d=0.26)
    c.oznaka(pl, st, "S", ime="Natpis S", pomak=(-0.25, 0.25), sz=18, b=True, w=0.4)
    x = X0 + 6.3
    c.formula(s, x, Y0 + 0.1, W - x - X0, 2.6, [
        "νST iz koordinata S i T",
        "z = νST − rT",
        "νi = ri + z",
        "yi = yS + di · sin νi",
        "xi = xS + di · cos νi",
    ], ime="Postupak", sz=22)
    _popis(s, x, Y0 + 3.0, W - x - X0, 2.3, [
        "z i ν svedite na 0°–360°: MOD(…;360)",
        "Kutove pretvorite u radijane prije SIN i COS",
        "Isti postupak: tahimetrija (vježba 6)",
    ], ime="Napomene", sz=18, razmak=8)


def _list2_primjer(prs, W) -> None:
    ni_st = g.smjerni_kut(*S, *TT)
    zk = (ni_st - R_T) % 360
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer lista 2", biljeske=(
        "Riješen primjer. Kod točke 3 je r + z veće od 360°, pa se oduzima 360° – zato MOD."))
    c.tablica(s, X0, Y0 + 0.1, 5.6, [
        ["Zadano", "y (E)", "x (N)"],
        ["S", _m(S[0]), _m(S[1])],
        ["T", _m(TT[0]), _m(TT[1])],
    ], ime="Zadane točke", sz=16, visina_retka=0.5, sirine=[1.4, 2.1, 2.1])
    xf = X0 + 6.0
    c.formula(s, xf, Y0 + 0.1, W - xf - X0, 1.5, [
        f"νST = {g.dms_tekst(ni_st)}",
        f"z = νST − rT = {g.dms_tekst(ni_st)} − {g.dms_tekst(R_T)} = {g.dms_tekst(zk)}",
    ], ime="Orijentacija", sz=17)
    redovi = [["Točka", "r", "d (m)", "ν = r + z", "y (E)", "x (N)"]]
    for i, (r, d) in NOVE.items():
        ni = (r + zk) % 360
        y, x = g.polarno(*S, ni, d)
        redovi.append([str(i), g.dms_tekst(r), _m(d), g.dms_tekst(ni), _m(y), _m(x)])
    c.tablica(s, X0, Y0 + 1.9, W - 2 * X0, redovi, ime="Nove točke", sz=17, visina_retka=0.55,
              sirine=[1.2, 2.2, 1.5, 2.2, 2.5, W - 2 * X0 - 9.6])
    o = _okvir(s, X0, Y0 + 4.3, W - 2 * X0, 1.0, ime="Postupak riječima")
    _run(o.text_frame.paragraphs[0], "Kontrola: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "duljina S→i iz izračunatih koordinata mora biti jednaka "
         "zadanoj d (2. geodetski zadatak unatrag).", 18, T.TEXT_1)


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Osobni predložak s vlastitim podacima preuzimate u e-učenju. Ulazne (plave) ćelije su "
        "zaključane; u žute upisujete formule, pomoćne izračune radite od stupca M nadalje."))
    zadaci = [
        ("List „Smjerni kut i duljina”", "zadano: A i točke 1–4 (y, x)\n"
                                         "traži se: Δy, Δx, kvadrant, ν, d i ν 1→A"),
        ("List „Polarna metoda”", "zadano: S, T, očitanja r i duljine d\n"
                                  "traži se: νST, z, ν i koordinate točaka 1–3"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(2, 2, X0, Y0, W - 2 * X0, 2.3),
                                                  zadaci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Zadatak {i + 1}", sz=17)
    _popis(s, X0, Y0 + 2.7, W - 2 * X0, 2.6, [
        f"Predaja: {NAZIV_DATOTEKE} · rok: 4. tjedan · 4 boda",
        "Kutovi u ° ′ ″ (0°–360°), koordinate i duljine na cm",
        "Svaki rezultat mora biti formula; provjera ih izvodi i na drugim podacima",
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=19, razmak=10)


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        "Smjerni kut se uspoređuje kao smjer, ali mora biti zapisan u rasponu 0°–360°."))
    stavke = [
        ("Naziv i JMBAG", "propisani naziv, vaš JMBAG u zaglavlju"),
        ("Ulazni podaci", "nepromijenjeni (vaši osobni)"),
        ("Razlike i kvadrant", "Δy, Δx na cm; kvadrant 1–4 formulom"),
        ("Smjerni kutovi", "točni na 1″, zapisani u 0°–360°"),
        ("Duljine i koordinate", "na cm"),
        ("Formule", "vrijede i za druge podatke (sve kvadrante)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  stavke, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Provjera {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✓", ime=f"Oznaka provjere {i + 1}", sz=18,
              ispuna=T.ACCENT_5)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Ove pogreške aplikacija za samoprovjeru prepoznaje i javlja."))
    pogreske = [
        ("ATAN umjesto ATAN2", "arctg daje samo −90°…90° – treba kvadrant"),
        ("ATAN2(Δy; Δx)", "Excel: ATAN2(x; y) → ATAN2(Δx; Δy)"),
        ("Negativan kut", "svedite na 0°–360° s MOD(…;360)"),
        ("Zamijenjeni sin i cos", "Δy = d·sin ν, Δx = d·cos ν"),
        ("Stupnjevi u SIN/COS", "SIN(RADIANS(ν))"),
        ("Upisani rezultati", "kvadrant i kutovi moraju biti formule"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 2")
    z.naslovni_vjezbe(prs, 2, NASLOV, (
        "Vježba 2: 2. geodetski zadatak u sva četiri kvadranta, orijentacija stajališta i "
        "polarna metoda (1. geodetski zadatak); opis zadatka i predaje."))
    _cilj(prs, W)
    _list1_shema(prs, W)
    _list1_primjer(prs, W)
    _excel_kvadrant(prs, W)
    _list2_shema(prs, W)
    _list2_primjer(prs, W)
    z.odjeljak(prs, "Vježba 2 – zadatak", "Osobni podaci, predaja i provjera")
    _zadatak(prs, W)
    _provjera(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

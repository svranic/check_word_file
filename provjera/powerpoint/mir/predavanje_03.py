"""3. predavanje: koordinatni račun – smjerni kut, duljina, 1. i 2. geodetski zadatak.

Polazi od vježbe *Smjerni kut* (slajdovi bez teksta) i dijela PREDAVANJE_5.pdf
(prijenos smjernog kuta u poligonskom vlaku). Svi brojevi u primjerima računaju se
funkcijama iz ``provjera.zajednicko.geodezija`` (isti račun koristi vježba 2).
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
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Koordinatni račun"

# Primjer: točke A i B (HTRS96/TM, y = E, x = N).
A = (486611.78, 5128956.96)
B = (486742.31, 5128871.45)


def _m(v: float, dec: int = 2) -> str:
    tekst = f"{v:,.{dec}f}".replace(",", " ").replace(".", ",")
    return tekst.replace("-", "−")


def _pravokutne_polarne(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Pravokutne i polarne koordinate", biljeske=(
        "Položaj točke B u odnosu na A možemo zadati koordinatnim razlikama Δy, Δx ili "
        "polarno: smjernim kutom ν i horizontalnom duljinom d. Koordinatni račun je prijelaz "
        "između ta dva zapisa – osnova svih geodetskih računanja."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.4, 5.2, -1.2, 5.6, -1.0, 5.2)
    a, b = (0.4, 0.4), (4.4, 3.8)
    c.os_sjevera(pl, a, 4.0, ime="Os +x", tekst="+x (N)")
    c.linija(pl, a, (5.4, 0.4), ime="Os +y", boja=T.ACCENT_4, debljina=1.5, crtkano=True,
             strelica=True)
    c.oznaka(pl, (5.4, 0.4), "+y (E)", ime="Natpis +y", pomak=(0, 0.3), sz=14, i=True,
             boja=T.ACCENT_4, w=1.0)
    c.linija(pl, a, (4.4, 0.4), ime="Δy", boja=T.ACCENT_3, debljina=3)
    c.linija(pl, (4.4, 0.4), b, ime="Δx", boja=T.ACCENT_5, debljina=3)
    c.linija(pl, a, b, ime="d", boja=T.ACCENT_1, debljina=3)
    smjer = c.smjerni_kut(a, b)
    c.luk(pl, a, 1.0, 0, smjer, ime="ν", boja=T.ACCENT_6, debljina=2.5, strelica=True)
    x, y = c.tocka_na_luku(pl, a, 1.3, smjer / 2)
    c.natpis(s, x, y, "ν", ime="Natpis ν", sz=22, i=True, boja=T.ACCENT_6, w=0.4,
             font=c.FONT_FORMULE)
    for t, naziv, pomak in ((a, "A", (-0.3, 0.25)), (b, "B", (0.3, -0.25))):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut", boja=T.TEXT_2, d=0.24)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=20, b=True, w=0.4)
    for t, tekst, boja, pomak in (((2.4, 0.4), "Δy", T.ACCENT_3, (0, 0.3)),
                                  ((4.4, 2.1), "Δx", T.ACCENT_5, (0.35, 0)),
                                  ((2.4, 2.1), "d", T.ACCENT_1, (-0.25, -0.25))):
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=22, i=True, b=True,
                 boja=boja, w=0.6, font=c.FONT_FORMULE)
    x = X0 + 6.9
    _kartica(s, x, Y0 + 0.1, W - x - X0, 1.5, "Pravokutne",
             "koordinate y, x ili razlike Δy = yB − yA, Δx = xB − xA", ime="Pravokutne", sz=17)
    _kartica(s, x, Y0 + 1.8, W - x - X0, 1.5, "Polarne",
             "smjerni kut ν i horizontalna duljina d", ime="Polarne", sz=17)
    _kartica(s, x, Y0 + 3.5, W - x - X0, 1.8, "Dva zadatka",
             "1. zadatak: ν, d → koordinate\n2. zadatak: koordinate → ν, d", ime="Zadaci", sz=17,
             boja_naslova=T.ACCENT_1)


def _smjerni(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Smjerni kut", biljeske=(
        "Smjerni kut je horizontalni kut od paralele s osi +x (sjever projekcije) do smjera "
        "prema točki, u smjeru kazaljke na satu, 0°–360°. Nije isto što i azimut (od "
        "geografskog sjevera) – razlikuju se za konvergenciju meridijana. Obrnuti smjerni kut "
        "razlikuje se za 180°."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.4, 5.2, -3.2, 3.2, -2.6, 3.0)
    a = (-1.2, -1.2)
    b = c.polarno(a, 55, 3.4)
    c.os_sjevera(pl, a, 2.2, ime="Sjever u A", tekst="+x")
    c.os_sjevera(pl, b, 1.6, ime="Sjever u B", tekst="+x")
    c.linija(pl, a, b, ime="Pravac AB", boja=T.TEXT_2, debljina=3)
    c.luk(pl, a, 0.9, 0, 55, ime="νAB", boja=T.ACCENT_1, debljina=2.5, strelica=True)
    c.luk(pl, b, 0.6, 0, 235, ime="νBA", boja=T.ACCENT_3, debljina=2.5, strelica=True)
    x, y = c.tocka_na_luku(pl, a, 1.2, 27)
    c.natpis(s, x, y, "νAB", ime="Natpis νAB", sz=20, i=True, boja=T.ACCENT_1, w=0.7,
             font=c.FONT_FORMULE)
    x, y = c.tocka_na_luku(pl, b, 0.95, 120)
    c.natpis(s, x, y, "νBA", ime="Natpis νBA", sz=20, i=True, boja=T.ACCENT_3, w=0.7,
             font=c.FONT_FORMULE)
    for t, naziv, pomak in ((a, "A", (-0.3, 0.25)), (b, "B", (0.35, 0.15))):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut", boja=T.TEXT_2, d=0.24)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=20, b=True, w=0.4)
    x = X0 + 6.9
    _popis(s, x, Y0 + 0.1, W - x - X0, 2.8, [
        "Od osi +x (sjever projekcije)",
        "U smjeru kazaljke na satu",
        "Raspon 0° – 360°",
        "Svaki pravac ima dva smjerna kuta",
    ], ime="Definicija", sz=20, razmak=10)
    c.formula(s, x, Y0 + 3.1, W - x - X0, 1.0, ["νBA = νAB ± 180°"], ime="Obrnuti", sz=26,
              poravnanje=PP_ALIGN.CENTER)
    o = _okvir(s, x, Y0 + 4.3, W - x - X0, 1.0, ime="Azimut")
    _run(o.text_frame.paragraphs[0], "Azimut ", 17, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0], "se mjeri od geografskog sjevera; razlika je "
         "konvergencija meridijana.", 17, T.ACCENT_4)


def _drugi_zadatak(prs, W) -> None:
    dy, dx = B[0] - A[0], B[1] - A[1]
    s = _slajd(prs, p.SAMO_NASLOV, "2. geodetski zadatak: ν i d iz koordinata", biljeske=(
        "Iz koordinata dviju točaka računamo smjerni kut i duljinu. Kalkulatorom arctan daje "
        "samo kut od −90° do 90° – kvadrant određujemo iz predznaka Δy i Δx (sljedeći "
        "slajd). Kontrola duljine: d = Δy / sin ν = Δx / cos ν."))
    c.tablica(s, X0, Y0 + 0.1, 6.0, [
        ["Točka", "y (E)", "x (N)"],
        ["A", _m(A[0]), _m(A[1])],
        ["B", _m(B[0]), _m(B[1])],
        ["Δ = B − A", _m(dy), _m(dx)],
    ], ime="Koordinate", sz=18, visina_retka=0.55, istaknuti=(3,), sirine=[1.6, 2.2, 2.2])
    c.formula(s, X0, Y0 + 2.5, 6.0, 2.85, [
        "tg ν = Δy / Δx",
        "d = √(Δy² + Δx²)",
        "kontrola: d = Δy / sin ν = Δx / cos ν",
    ], ime="Formule", sz=23)
    x = X0 + 6.5
    phi = math.degrees(math.atan(abs(dy / dx)))
    ni = g.smjerni_kut(A[0], A[1], B[0], B[1])
    d = g.duljina(A[0], A[1], B[0], B[1])
    kv = ["I", "II", "III", "IV"][g.kvadrant(dy, dx) - 1]
    koraci = [
        ("Razlike", f"Δy = {_m(dy)} m,  Δx = {_m(dx)} m"),
        ("Kvadrant", f"Δy > 0, Δx < 0 → {kv}. kvadrant"),
        ("Kut φ", f"φ = arctg |Δy / Δx| = {g.dms_tekst(phi)}"),
        ("Smjerni kut", f"ν = 180° − φ = {g.dms_tekst(ni)}"),
        ("Duljina", f"d = {_m(d)} m"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(5, 1, x, Y0 + 0.1, W - x - X0, 5.2, 0.12),
                                                  koraci, strict=True)):
        xx, yy, ww, hh = okv
        _kartica(s, xx, yy, ww, hh, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.6,
                 sidro=MSO_ANCHOR.MIDDLE, sz=15, boja_naslova=T.ACCENT_1 if i == 3 else T.TEXT_2)
        _krug(s, xx + 0.15, yy + hh / 2 - 0.22, 0.44, str(i + 1), ime=f"Broj koraka {i + 1}",
              sz=15)


def _kvadranti(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kvadrant iz predznaka Δy i Δx", biljeske=(
        "φ je uvijek pozitivan kut iz arctg |Δy / Δx|. Predznaci razlika određuju kvadrant i "
        "kako se iz φ dobije ν. U Excelu ATAN2 sam određuje kvadrant; MOD vraća kut u "
        "raspon 0–360°."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.4, 5.2, -2.7, 2.7, -2.6, 2.6)
    o = (0.0, 0.0)
    c.linija(pl, (0, -2.4), (0, 2.4), ime="Os x", boja=T.TEXT_2, debljina=2, strelica=True)
    c.linija(pl, (-2.4, 0), (2.4, 0), ime="Os y", boja=T.TEXT_2, debljina=2, strelica=True)
    c.oznaka(pl, (0, 2.4), "+x", ime="Natpis +x", pomak=(0.35, 0.05), sz=16, b=True, w=0.6)
    c.oznaka(pl, (2.4, 0), "+y", ime="Natpis +y", pomak=(0, 0.3), sz=16, b=True, w=0.6)
    kv = [("I", (1.25, 1.25), "+  +"), ("II", (1.25, -1.25), "+  −"),
          ("III", (-1.25, -1.25), "−  −"), ("IV", (-1.25, 1.25), "−  +")]
    for naziv, t, predznak in kv:
        c.oznaka(pl, t, naziv, ime=f"Kvadrant {naziv}", pomak=(0, -0.2), sz=24, b=True,
                 boja=T.ACCENT_1, w=0.8)
        c.oznaka(pl, t, f"Δy Δx\n{predznak}", ime=f"Predznak {naziv}", pomak=(0, 0.35), sz=14,
                 boja=T.ACCENT_4, w=1.2, h=0.6)
    x = X0 + 5.9
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Kvadrant", "Δy", "Δx", "ν"],
        ["I", "+", "+", "φ"],
        ["II", "+", "−", "180° − φ"],
        ["III", "−", "−", "180° + φ"],
        ["IV", "−", "+", "360° − φ"],
    ], ime="Kvadranti", sz=19, visina_retka=0.56, sirine=[1.6, 1.0, 1.0, W - x - X0 - 3.6])
    c.formula(s, x, Y0 + 3.05, W - x - X0, 0.8, ["φ = arctg |Δy / Δx|"], ime="Fi", sz=22,
              poravnanje=PP_ALIGN.CENTER)
    k = _kartica(s, x, Y0 + 4.05, W - x - X0, 1.25, "U Excelu", "=MOD(DEGREES(ATAN2(Δx;Δy));360)",
                 ime="ATAN2", sz=16, sidro=MSO_ANCHOR.MIDDLE)
    for run in k.text_frame.paragraphs[1].runs:
        run.font.name = "Consolas"


def _prvi_zadatak(prs, W) -> None:
    ni = g.smjerni_kut(A[0], A[1], B[0], B[1])
    d = g.duljina(A[0], A[1], B[0], B[1])
    yb, xb = g.polarno(A[0], A[1], ni, d)
    s = _slajd(prs, p.SAMO_NASLOV, "1. geodetski zadatak: koordinate iz ν i d", biljeske=(
        "Iz poznate točke, smjernog kuta i horizontalne duljine računamo koordinate nove "
        "točke. Ovo je osnova polarne metode (tahimetrija) i poligonskog vlaka. Ovdje je "
        "obrnut račun prethodnog primjera – dobivamo natrag točku B."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.4, 5.2, -0.8, 4.6, -3.2, 2.0)
    a = (0.0, 0.0)
    b = c.polarno(a, ni, 4.2)
    c.os_sjevera(pl, a, 1.6, ime="Sjever", tekst="+x")
    c.linija(pl, a, b, ime="Pravac", boja=T.ACCENT_1, debljina=3)
    c.linija(pl, a, (b[0], 0), ime="Δy", boja=T.ACCENT_3, debljina=2.5, crtkano=True)
    c.linija(pl, (b[0], 0), b, ime="Δx", boja=T.ACCENT_5, debljina=2.5, crtkano=True)
    c.luk(pl, a, 0.8, 0, ni, ime="ν", boja=T.ACCENT_6, debljina=2.5, strelica=True)
    x, y = c.tocka_na_luku(pl, a, 1.1, 60)
    c.natpis(s, x, y, "ν", ime="Natpis ν", sz=22, i=True, boja=T.ACCENT_6, w=0.4,
             font=c.FONT_FORMULE)
    for t, naziv, pomak in ((a, "A", (-0.3, -0.2)), (b, "B", (0.3, 0.2))):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut", boja=T.TEXT_2, d=0.24)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=20, b=True, w=0.4)
    c.oznaka(pl, (b[0] / 2, b[1] / 2), "d", ime="Natpis d", pomak=(-0.25, 0.2), sz=22, i=True,
             b=True, boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    x = X0 + 5.9
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.8, [
        "Δy = d · sin ν      Δx = d · cos ν",
        "yB = yA + Δy        xB = xA + Δx",
    ], ime="Formule", sz=22)
    c.tablica(s, x, Y0 + 2.15, W - x - X0, [
        ["Zadano", ""],
        ["yA, xA", f"{_m(A[0])}, {_m(A[1])}"],
        ["νAB", g.dms_tekst(ni)],
        ["dAB", f"{_m(d)} m"],
        ["Rezultat yB, xB", f"{_m(yb)}, {_m(xb)}"],
    ], ime="Primjer", sz=17, visina_retka=0.52, istaknuti=(4,), sirine=[2.4, W - x - X0 - 2.4])
    o = _okvir(s, x, Y1 - 0.5, W - x - X0, 0.5, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "Smjerni kut u radijanima: SIN(RADIANS(ν))", 16,
         T.ACCENT_4)


def _prijenos(prs, W) -> None:
    v1 = g.iz_dms(62, 14, 30)
    beta = g.iz_dms(203, 41, 20)
    v2 = g.prenesi_smjerni(v1, beta)
    s = _slajd(prs, p.SAMO_NASLOV, "Prijenos smjernog kuta", biljeske=(
        "U poligonskom vlaku mjerimo lijeve prijelomne kutove β. Smjerni kut sljedeće strane "
        "je prethodni smjerni kut plus β, a zatim ±180°: ako je zbroj veći od 180° oduzimamo "
        "180°, inače dodajemo. Rezultat svodimo na 0°–360°."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.6, 5.2, -0.6, 7.0, -0.8, 5.2)
    t1 = (0.0, 0.0)
    t2 = c.polarno(t1, v1, 3.4)
    t3 = c.polarno(t2, v2, 3.2)
    c.linija(pl, t1, t2, ime="Strana 1-2", boja=T.TEXT_2, debljina=3)
    c.linija(pl, t2, t3, ime="Strana 2-3", boja=T.TEXT_2, debljina=3)
    c.linija(pl, t2, c.polarno(t2, v1, 1.6), ime="Produžetak", boja=T.ACCENT_4, debljina=1.5,
             crtkano=True)
    c.os_sjevera(pl, t1, 1.5, ime="Sjever 1", tekst="+x")
    c.os_sjevera(pl, t2, 1.5, ime="Sjever 2", tekst="+x")
    c.luk(pl, t1, 0.7, 0, v1, ime="ν12", boja=T.ACCENT_3, debljina=2.5, strelica=True)
    c.luk(pl, t2, 1.0, 0, v2, ime="ν23", boja=T.ACCENT_6, debljina=2.5, strelica=True)
    # Lijevi kut: od smjera natrag (prema 1) do smjera naprijed (prema 3), u smjeru kazaljke.
    natrag = g.obrnuti_smjerni(v1)
    c.luk(pl, t2, 0.55, natrag, v2, ime="β", boja=T.ACCENT_1, debljina=2.5)
    for t, r, smjer, tekst, boja in ((t1, 1.0, v1 / 2, "ν₁₂", T.ACCENT_3),
                                     (t2, 1.3, v2 / 2, "ν₂₃", T.ACCENT_6),
                                     (t2, 0.85, natrag + ((v2 - natrag) % 360) / 2, "β",
                                      T.ACCENT_1)):
        x, y = c.tocka_na_luku(pl, t, r, smjer)
        c.natpis(s, x, y, tekst, ime=f"Natpis {tekst}", sz=20, i=True, boja=boja, w=0.6,
                 font=c.FONT_FORMULE)
    for t, naziv in ((t1, "1"), (t2, "2"), (t3, "3")):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="krug", boja=T.ACCENT_1, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=(0.3, 0.25), sz=20, b=True, w=0.4)
    x = X0 + 7.0
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.0, ["ν₂₃ = ν₁₂ + β ± 180°"], ime="Formula", sz=26,
              poravnanje=PP_ALIGN.CENTER)
    c.tablica(s, x, Y0 + 1.35, W - x - X0, [
        ["", "Vrijednost"],
        ["ν₁₂", g.dms_tekst(v1)],
        ["β (lijevi)", g.dms_tekst(beta)],
        ["ν₁₂ + β", g.dms_tekst(v1 + beta)],
        ["ν₂₃ (− 180°)", g.dms_tekst(v2)],
    ], ime="Primjer prijenosa", sz=17, visina_retka=0.52, istaknuti=(4,),
        sirine=[2.0, W - x - X0 - 2.0])
    _popis(s, x, Y0 + 4.15, W - x - X0, 1.2, [
        "Zbroj > 180° → oduzmi 180°",
        "Zbroj < 180° → dodaj 180°",
    ], ime="Pravilo", sz=17, razmak=6)


def _orijentacija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Orijentacija: od očitanja do smjernog kuta", biljeske=(
        "Instrument ne zna gdje je sjever – očitanje limba r je proizvoljno. Viziranjem na "
        "poznatu točku (čiji smjerni kut znamo iz koordinata) računamo orijentacijski kut z. "
        "Svakom sljedećem očitanju dodajemo z i dobivamo smjerni kut. To je temelj tahimetrije "
        "(12. tjedan) i obrade girusa (vježba 3)."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.2, 5.2, -3.0, 3.6, -2.8, 3.2)
    st = (0.0, 0.0)
    poznata = c.polarno(st, 35, 2.8)
    nova = c.polarno(st, 120, 2.8)
    nula = 20.0  # smjer nule limba (proizvoljan) = orijentacijski kut z
    c.os_sjevera(pl, st, 2.6, ime="Sjever", tekst="+x")
    c.linija(pl, st, c.polarno(st, nula, 2.9), ime="Nula limba", boja=T.ACCENT_4, debljina=1.5,
             crtkano=True)
    c.oznaka(pl, c.polarno(st, nula, 2.9), "0 limba", ime="Natpis nule", pomak=(0.45, -0.15),
             sz=14, i=True, boja=T.ACCENT_4, w=1.0)
    for t, naziv, boja in ((poznata, "T (poznata)", T.TEXT_2), (nova, "P (nova)", T.ACCENT_1)):
        c.linija(pl, st, t, ime=f"Vizura {naziv}", boja=boja, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut" if boja == T.TEXT_2 else "krug",
                boja=boja, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=(0.5, -0.25), sz=16, b=True, w=1.5)
    c.luk(pl, st, 0.7, 0, nula, ime="z", boja=T.ACCENT_6, debljina=2.5, strelica=True)
    c.luk(pl, st, 1.2, nula, 120, ime="r", boja=T.ACCENT_3, debljina=2, strelica=True)
    for r, smjer, tekst, boja in ((0.95, nula / 2, "z", T.ACCENT_6), (1.45, 75, "rP", T.ACCENT_3)):
        x, y = c.tocka_na_luku(pl, st, r, smjer)
        c.natpis(s, x, y, tekst, ime=f"Natpis {tekst}", sz=20, i=True, boja=boja, w=0.6,
                 font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište", vrsta="trokut", boja=T.TEXT_2, d=0.24)
    c.oznaka(pl, st, "S", ime="Natpis S", pomak=(-0.25, 0.25), sz=18, b=True, w=0.4)
    x = X0 + 6.7
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.9, [
        "z = νST − rT",
        "νSP = rP + z",
    ], ime="Orijentacija", sz=26)
    _popis(s, x, Y0 + 2.3, W - x - X0, 3.0, [
        "r: očitanje horizontalnog kruga (limba)",
        "νST: smjerni kut na poznatu točku (iz koordinata)",
        "z: orijentacijski kut stajališta",
        "Više poznatih točaka → sredina z i kontrola",
    ], ime="Oznake", sz=18, razmak=8)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske=(
        "Pojmovi za kolokvij 1; vježba 2 primjenjuje ovaj račun."))
    pojmovi = [
        ("Smjerni kut ν", "od +x, u smjeru kazaljke, 0–360°"),
        ("Obrnuti smjerni kut", "νBA = νAB ± 180°"),
        ("2. geodetski zadatak", "koordinate → ν, d"),
        ("1. geodetski zadatak", "ν, d → koordinate"),
        ("Kvadrant", "iz predznaka Δy i Δx"),
        ("ATAN2", "Excel: kvadrant automatski"),
        ("Prijenos smjera", "ν₂₃ = ν₁₂ + β ± 180°"),
        ("Orijentacijski kut", "z = νST − rT"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "3. predavanje")
    z.naslovni_predavanja(prs, 3, NASLOV, (
        "Smjerni kut i duljina, kvadranti, 1. i 2. geodetski zadatak, prijenos smjernog kuta "
        "i orijentacija – osnova vježbe 2 i poligonskog vlaka."))
    _pravokutne_polarne(prs, W)
    _smjerni(prs, W)
    z.odjeljak(prs, "Geodetski zadaci", "Od koordinata do smjera i natrag")
    _drugi_zadatak(prs, W)
    _kvadranti(prs, W)
    _prvi_zadatak(prs, W)
    z.odjeljak(prs, "Prijenos smjera", "Poligonski vlak i orijentacija instrumenta")
    _prijenos(prs, W)
    _orijentacija(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

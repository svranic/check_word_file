"""11. predavanje: trigonometrijski nivelman i ostale metode određivanja visina – princip,
utjecaj zakrivljenosti i refrakcije, visina nedostupnog objekta, GNSS visine, barometrijski
i hidrostatski nivelman, usporedba metoda.

Polazi od PREDAVANJE_9.pdf (trigonometrijsko mjerenje visina, ΔH = Δh + i − s, visina
objekata, hidrostatski i barometrijski nivelman). Brojčani primjeri računaju se u kodu.
"""

import math

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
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

NASLOV = "Trigonometrijski nivelman"
R = 6_380_000.0
K = 0.13

# Primjer: kosa duljina, zenitni kut, visina instrumenta i signala, visina stajališta.
D_KOSA, ZENIT, VIS_I, VIS_S, H_A = 186.432, g.iz_dms(84, 12, 36), 1.552, 1.700, 245.612
# Visina tornja: horizontalna duljina do osi, zenitni kutovi na vrh i podnožje.
D_TORANJ, Z_VRH, Z_DNO = 72.40, g.iz_dms(62, 18, 40), g.iz_dms(91, 5, 15)


def _m(v: float, dec: int = 3) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _primjena(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kada koristimo trigonometrijski nivelman", biljeske=(
        "Popis primjena iz PREDAVANJA 9. Totalna stanica uz svaku točku detalja mjeri i zenitni "
        "kut, pa trigonometrijski nivelman dobivamo „usput” – tahimetrija daje i visine."))
    primjene = [
        ("Brdovit, nepristupačan teren", "gdje bi nivelman trajao predugo"),
        ("Poligonske točke i točke detalja", "visine uz položaj – tahimetrija"),
        ("Visine objekata", "tornjevi, dimnjaci, prozori, stupovi"),
        ("Preko prepreka", "široke rijeke, otoci i kopno"),
        ("Praćenje slijeganja", "strmi i nepristupačni tereni"),
        ("Točnost", "cm (ovisno o duljini i zenitnom kutu)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                  primjene, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Primjena {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 1 else T.TEXT_2)


def _princip(prs, W) -> None:
    dh_crt = D_KOSA * math.cos(math.radians(ZENIT))
    d_hor = D_KOSA * math.sin(math.radians(ZENIT))
    dh = dh_crt + VIS_I - VIS_S
    s = _slajd(prs, p.SAMO_NASLOV, "Princip trigonometrijskog nivelmana", biljeske=(
        "Iz kose duljine d′ i zenitnog kuta z dobivamo visinsku razliku između osi instrumenta "
        "i signala Δh′ = d′ · cos z. Visinsku razliku točaka dobivamo dodavanjem visine "
        "instrumenta i i oduzimanjem visine signala s: ΔH = Δh′ + i − s."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.8, 5.2, -0.8, 12.0, -0.6, 6.2)
    a, b = (0.0, 0.0), (10.0, 3.0)
    c.linija(pl, (-0.6, 0), (10.6, 0), ime="Razina A", boja=T.ACCENT_4, debljina=1, crtkano=True)
    c.poligon(pl, [(-0.6, -0.4), (2, 0), (6, 1.5), (10.6, 3.0)], ime="Teren", boja=T.ACCENT_5,
              debljina=2)
    os_i, os_s = (0.0, 1.5), (10.0, 4.7)
    c.linija(pl, a, os_i, ime="Instrument", boja=T.TEXT_2, debljina=3)
    c.linija(pl, b, os_s, ime="Signal", boja=T.ACCENT_6, debljina=3)
    c.linija(pl, os_i, os_s, ime="Vizura", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, os_i, (10.0, 1.5), ime="Horizont instrumenta", boja=T.ACCENT_3, debljina=1.5,
             crtkano=True)
    c.linija(pl, (10.0, 1.5), os_s, ime="Δh′", boja=T.ACCENT_1, debljina=1.5, crtkano=True)
    c.linija(pl, os_i, (0, 5.8), ime="Zenit", boja=T.ACCENT_4, debljina=1.25, crtkano=True,
             strelica=True)
    c.luk(pl, os_i, 1.0, 0, c.smjerni_kut(os_i, os_s), ime="z", boja=T.ACCENT_3, debljina=2.5)
    x, y = c.tocka_na_luku(pl, os_i, 1.3, c.smjerni_kut(os_i, os_s) / 2)
    c.natpis(s, x, y, "z", ime="Natpis z", sz=22, i=True, b=True, boja=T.ACCENT_3, w=0.4,
             font=c.FONT_FORMULE)
    for t, tekst, boja, pomak in (((0, 0.75), "i", T.TEXT_2, (-0.25, 0)),
                                  ((10, 3.85), "s", T.ACCENT_6, (0.3, 0)),
                                  ((5, 3.1), "d′", T.ACCENT_1, (-0.15, -0.3)),
                                  ((10, 3.1), "Δh′", T.ACCENT_1, (0.45, 0)),
                                  ((10.8, 1.5), "ΔH", T.TEXT_2, (0.45, 0))):
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=20, i=True, b=True,
                 boja=boja, w=0.6, font=c.FONT_FORMULE)
    c.linija(pl, (10.8, 0), (10.8, 3.0), ime="ΔH", boja=T.TEXT_2, debljina=2, strelica=True,
             strelica_pocetak=True)
    for t, naziv, pomak in ((a, "A", (-0.25, 0.25)), (b, "B", (0.3, 0.25))):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=18, b=True, w=0.4)
    x = X0 + 7.3
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.9, [
        "Δh′ = d′ · cos z",
        "ΔH = Δh′ + i − s",
        "HB = HA + ΔH",
    ], ime="Formule", sz=23)
    c.tablica(s, x, Y0 + 2.2, W - x - X0, [
        ["Primjer", ""],
        ["d′, z", f"{_m(D_KOSA)} m, {g.dms_tekst(ZENIT)}"],
        ["i, s", f"{_m(VIS_I)} m, {_m(VIS_S)} m"],
        ["d = d′ · sin z", f"{_m(d_hor)} m"],
        ["ΔH", f"{_m(dh)} m"],
        ["HB", f"{_m(H_A + dh)} m"],
    ], ime="Primjer", sz=15, visina_retka=0.48, istaknuti=(5,), sirine=[1.9, W - x - X0 - 1.9])


def _zakrivljenost(prs, W) -> None:
    udaljenosti = (100, 250, 500, 1000)
    s = _slajd(prs, p.SAMO_NASLOV, "Zakrivljenost Zemlje i refrakcija", biljeske=(
        "Na većim udaljenostima horizont instrumenta odstupa od nivo plohe (zakrivljenost), a "
        "vizura se savija (refrakcija, koeficijent k ≈ 0,13). Zajednički utjecaj je "
        "(1 − k) · d² / 2R. Obostranim mjerenjem (A→B i B→A) u isto vrijeme utjecaj se "
        "praktički poništava."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["d (m)", *[str(d) for d in udaljenosti]],
        ["(1 − k) · d² / 2R", *[f"{(1 - K) * d * d / (2 * R) * 1000:.1f} mm".replace(".", ",")
                                for d in udaljenosti]],
    ], ime="Utjecaj", sz=19, visina_retka=0.65, sirine=[3.2, *[(W - 2 * X0 - 3.2) / 4] * 4])
    c.formula(s, X0, Y0 + 1.8, 6.0, 1.2, ["ΔH = d′·cos z + i − s + (1 − k)·d²/2R"],
              ime="Formula", sz=20, poravnanje=PP_ALIGN.CENTER)
    _popis(s, X0 + 6.5, Y0 + 1.8, W - 2 * X0 - 6.5, 3.5, [
        "Do ≈ 200 m utjecaj je reda mm – za detalj se zanemaruje",
        "Za duže vizure korekcija ili obostrano mjerenje",
        "Refrakcija je najnepovoljnija nisko iznad tla i u podne",
        "Totalna stanica može sama uvesti korekciju (postavka k)",
    ], ime="Napomene", sz=18, razmak=10)


def _toranj(prs, W) -> None:
    visina = D_TORANJ * (1 / math.tan(math.radians(Z_VRH)) - 1 / math.tan(math.radians(Z_DNO)))
    s = _slajd(prs, p.SAMO_NASLOV, "Visina nedostupnog objekta", biljeske=(
        "Ako je horizontalna duljina do osi objekta poznata (izmjerena do podnožja ili "
        "izračunata iz koordinata), visinu dobivamo iz zenitnih kutova na vrh i na podnožje – "
        "visine instrumenta i signala tada nisu potrebne."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.4, 5.2, -0.8, 10.8, -1.2, 9.6)
    st = (0.0, 1.4)
    vrh, dno = (9.0, 9.0), (9.0, 0.0)
    c.poligon(pl, [(8.6, 0), (9.4, 0), (9.4, 8.0), (9.0, 9.0), (8.6, 8.0)], ime="Toranj",
              zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2, debljina=2)
    c.linija(pl, (-0.6, 0), (10.6, 0), ime="Tlo", boja=T.ACCENT_5, debljina=2)
    c.linija(pl, (0, 0), st, ime="Instrument", boja=T.TEXT_2, debljina=3)
    c.linija(pl, st, vrh, ime="Vizura vrh", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, st, dno, ime="Vizura dno", boja=T.ACCENT_3, debljina=2.5)
    c.linija(pl, st, (9.0, 1.4), ime="Horizont", boja=T.ACCENT_4, debljina=1.25, crtkano=True)
    c.oznaka(pl, (4.5, 1.4), "d", ime="Natpis d", pomak=(0, 0.25), sz=20, i=True, b=True, w=0.4,
             font=c.FONT_FORMULE)
    c.oznaka(pl, (4.5, 5.2), "zv", ime="Natpis zv", pomak=(-0.3, -0.2), sz=20, i=True, b=True,
             boja=T.ACCENT_1, w=0.5, font=c.FONT_FORMULE)
    c.oznaka(pl, (4.5, 0.7), "zp", ime="Natpis zp", pomak=(0, 0.3), sz=20, i=True, b=True,
             boja=T.ACCENT_3, w=0.5, font=c.FONT_FORMULE)
    c.linija(pl, (10.3, 0), (10.3, 9.0), ime="Visina", boja=T.ACCENT_1, debljina=2,
             strelica=True, strelica_pocetak=True)
    c.oznaka(pl, (10.3, 4.5), "V", ime="Natpis V", pomak=(0.3, 0), sz=22, i=True, b=True,
             boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    x = X0 + 6.9
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.3, ["V = d · (ctg zv − ctg zp)"], ime="Formula",
              sz=24, poravnanje=PP_ALIGN.CENTER)
    c.tablica(s, x, Y0 + 1.7, W - x - X0, [
        ["Primjer", ""],
        ["d", f"{_m(D_TORANJ, 2)} m"],
        ["zv (vrh)", g.dms_tekst(Z_VRH)],
        ["zp (podnožje)", g.dms_tekst(Z_DNO)],
        ["V", f"{_m(visina, 2)} m"],
    ], ime="Primjer", sz=17, visina_retka=0.5, istaknuti=(4,), sirine=[2.4, W - x - X0 - 2.4])
    o = _okvir(s, x, Y0 + 4.5, W - x - X0, 0.8, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "zp > 90° → podnožje je ispod horizonta", 16, T.ACCENT_4)


def _gnss_visine(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Visine iz GNSS mjerenja", biljeske=(
        "GNSS daje elipsoidnu visinu h. Nadmorsku visinu u HVRS71 dobivamo oduzimanjem "
        "undulacije geoida N iz službenog modela HRG2009 (2. predavanje). Kontroler to radi "
        "automatski ako je u projektu odabran ispravan model."))
    c.formula(s, X0, Y0 + 0.1, W - 2 * X0, 1.0, ["H = h − N   (HRG2009)"], ime="Formula",
              sz=30, poravnanje=PP_ALIGN.CENTER)
    stavke = [
        ("Točnost", "visina RTK ≈ 2–3 cm – slabija od položaja"),
        ("Model geoida", "samo HRG2009; globalni modeli ≈ 1 m pogreške"),
        ("Kontrola", "mjerenje na reperu ili točki poznate visine"),
        ("Primjena", "detalj, DMR, kontrola – ne precizni nivelman"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0 + 1.4, W - 2 * X0, 3.9),
                                                  stavke, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"GNSS {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _usporedba(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Usporedba metoda određivanja visina", biljeske=(
        "Okvirne vrijednosti za izbor metode. Hidrostatski nivelman koristi se za praćenje "
        "pomaka građevina, barometrijski za grube procjene (npr. planinarenje, rekognosciranje)."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Metoda", "Točnost (okvirno)", "Doseg / brzina", "Tipična primjena"],
        ["Geometrijski nivelman", "mm", "sporo, kratke vizure", "reperi, visinske mreže"],
        ["Trigonometrijski", "mm–cm", "brzo, s položajem", "detalj, brdovit teren, objekti"],
        ["GNSS (RTK + geoid)", "2–3 cm", "brzo, bez dogledanja", "detalj, DMR"],
        ["Hidrostatski", "mm i bolje", "lokalno", "praćenje pomaka"],
        ["Barometrijski", "dm–m", "brzo, grubo", "procjene"],
    ], ime="Usporedba", sz=17, visina_retka=0.62, sirine=[3.2, 2.4, 3.0, W - 2 * X0 - 8.6])


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Δh′", "d′ · cos z"),
        ("ΔH", "Δh′ + i − s"),
        ("i, s", "visina instrumenta i signala"),
        ("Zakrivljenost + refrakcija", "(1 − k) · d² / 2R"),
        ("Obostrano mjerenje", "poništava zakrivljenost i refrakciju"),
        ("Visina objekta", "d · (ctg zv − ctg zp)"),
        ("GNSS visina", "H = h − N (HRG2009)"),
        ("Hidrostatski", "praćenje pomaka građevina"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "11. predavanje")
    z.naslovni_predavanja(prs, 11, NASLOV, (
        "Trigonometrijski nivelman (princip, zakrivljenost i refrakcija, visina objekta), GNSS "
        "visine i ostale metode; usporedba metoda određivanja visina."))
    _primjena(prs, W)
    _princip(prs, W)
    _zakrivljenost(prs, W)
    _toranj(prs, W)
    z.odjeljak(prs, "Ostale metode", "GNSS, hidrostatski i barometrijski nivelman")
    _gnss_visine(prs, W)
    _usporedba(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

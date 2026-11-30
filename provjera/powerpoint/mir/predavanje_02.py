"""2. predavanje: oblik Zemlje, referentni i koordinatni sustavi, kartografske projekcije.

Polazi od PREDAVANJE 2.pdf (2022.): projekcije, HTRS96/TM i Gauss-Krüger, stari
katastarski sustavi. Dodano je: tri plohe (fizička površina, geoid, elipsoid) i veza
h = H + N, mjerilo TM projekcije, HVRS71 i geoid HRG2009, transformacija T7D
(TS za određivanje koordinata, pogl. 4).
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
    _natuknice,
    _okvir,
    _ph,
    _popis,
    _run,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Referentni i koordinatni sustavi"
R_KM = 6378.137  # velika poluos GRS80


def _uvod(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zašto trebamo referentni sustav?", biljeske=(
        "Koordinata bez sustava nema smisla: isti broj u dva sustava označava različita mjesta. "
        "Svaki sustav ima matematički model Zemlje (elipsoid), način pričvršćenja za Zemlju "
        "(datum) i način prikaza u ravnini (projekcija). Za visine treba posebna ploha."))
    koraci = [
        ("Oblik Zemlje", "fizička površina → geoid → elipsoid"),
        ("Datum", "položaj i orijentacija elipsoida (HTRS96, HDKS)"),
        ("Projekcija", "elipsoid → ravnina (HTRS96/TM, Gauss-Krüger)"),
        ("Visine", "visinski datum i geoid (HVRS71, HRG2009)"),
    ]
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0 + 0.2, W - 2 * X0, 2.4),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        oblici.append(_kartica(s, x, y + 0.45, w, h - 0.45, naslov, opis, ime=f"Sastavnica {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=17))
        _krug(s, x + w / 2 - 0.3, y, 0.6, str(i + 1), ime=f"Broj sastavnice {i + 1}")
    _popis(s, X0, Y0 + 3.1, W - 2 * X0, 2.2, [
        "Službeni položajni sustav RH: HTRS96, projekcija HTRS96/TM (E, N)",
        "Službeni visinski sustav RH: HVRS71 (normalne ortometrijske visine H)",
        "Svi geodetski elaborati predaju se u tim sustavima (TS DGU)",
    ], ime="Službeno", sz=20, razmak=12)


def _plohe(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tri plohe: fizička površina, geoid, elipsoid", biljeske=(
        "Fizička površina je ono što mjerimo. Geoid je ekvipotencijalna ploha polja sile teže "
        "koja se najbolje poklapa sa srednjom razinom mora – na njega se odnose visine H. "
        "Elipsoid je matematička ploha za računanje položaja; GNSS daje elipsoidnu visinu h. "
        "Razlika geoida i elipsoida je undulacija N, pa vrijedi h = H + N."))
    pl = c.Platno(s, X0, Y0 + 0.1, 7.6, 5.2, 0, 10, -0.6, 6.2)
    xs = [i / 4 for i in range(41)]
    teren = [(x, 4.1 + 0.9 * math.sin(x * 0.9) + 0.4 * math.sin(x * 2.3)) for x in xs]
    geoid = [(x, 2.3 + 0.35 * math.sin(x * 0.55 + 0.8)) for x in xs]
    elipsoid = [(x, 1.4 + 0.02 * (x - 5) ** 2 * -0.15) for x in xs]
    c.poligon(pl, teren + [(10, -0.4), (0, -0.4)], ime="Kopno", zatvoreno=True,
              ispuna=T.BACKGROUND_2, debljina=0)
    c.poligon(pl, teren, ime="Fizička površina", boja=T.ACCENT_5, debljina=3)
    c.poligon(pl, geoid, ime="Geoid", boja=T.ACCENT_3, debljina=3, crtkano=True)
    c.poligon(pl, elipsoid, ime="Elipsoid", boja=T.ACCENT_1, debljina=3)
    for (x, y), tekst, boja in (((9.9, teren[-1][1] + 0.45), "fizička površina", T.ACCENT_5),
                                ((9.9, geoid[-1][1] + 0.35), "geoid", T.ACCENT_3),
                                ((9.9, elipsoid[-1][1] - 0.35), "elipsoid", T.ACCENT_1)):
        c.oznaka(pl, (x, y), tekst, ime=f"Natpis {tekst}", pomak=(-1.2, 0), sz=16, b=True,
                 boja=boja, w=2.2, poravnanje=PP_ALIGN.RIGHT)
    xt = 3.2
    yt = 4.1 + 0.9 * math.sin(xt * 0.9) + 0.4 * math.sin(xt * 2.3)
    yg = 2.3 + 0.35 * math.sin(xt * 0.55 + 0.8)
    ye = 1.4 + 0.02 * (xt - 5) ** 2 * -0.15
    c.tocka(pl, (xt, yt), ime="Točka P", boja=T.ACCENT_1, d=0.2)
    c.oznaka(pl, (xt, yt), "P", ime="Natpis P", pomak=(0, -0.3), sz=20, b=True, w=0.4)
    for x0, y0, y1, tekst, boja, pomak in ((xt - 0.25, ye, yt, "h", T.ACCENT_1, -0.3),
                                           (xt + 0.25, yg, yt, "H", T.ACCENT_3, 0.3),
                                           (xt + 0.25, ye, yg, "N", T.ACCENT_6, 0.3)):
        c.linija(pl, (x0, y0), (x0, y1), ime=f"Visina {tekst}", boja=boja, debljina=2.5,
                 strelica=True, strelica_pocetak=True)
        c.oznaka(pl, (x0, (y0 + y1) / 2), tekst, ime=f"Natpis {tekst}", pomak=(pomak, 0), sz=22,
                 i=True, b=True, boja=boja, w=0.4, font=c.FONT_FORMULE)
    x = X0 + 8.0
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.0, ["h = H + N"], ime="Veza visina", sz=32,
              poravnanje=PP_ALIGN.CENTER)
    _popis(s, x, Y0 + 1.35, W - x - X0, 4.0, [
        "h: elipsoidna visina (GNSS)",
        "H: visina iznad geoida (nivelman, HVRS71)",
        "N: undulacija geoida – u RH ≈ 40,5–48 m, prosjek ≈ 44,5 m (HRG2009)",
    ], ime="Oznake visina", sz=18, razmak=14)


def _elipsoidi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Elipsoid i datum", biljeske=(
        "Rotacijski elipsoid određen je velikom poluosi a i spljoštenošću f. Lokalni elipsoid "
        "(Bessel) bio je prilagođen Europi, a globalni (GRS80) cijeloj Zemlji i GNSS-u. "
        "Datum smješta elipsoid uz Zemlju; HTRS96 je hrvatska realizacija europskog ETRS89."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.6, 4.2, -3.6, 3.6, -3.0, 3.0)
    elipsa = [(3.2 * math.cos(math.radians(k)), 2.6 * math.sin(math.radians(k)))
              for k in range(0, 361, 5)]
    c.poligon(pl, elipsa, ime="Elipsa", zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2,
              debljina=2.5)
    c.linija(pl, (0, 0), (3.2, 0), ime="Velika poluos", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, (0, 0), (0, 2.6), ime="Mala poluos", boja=T.ACCENT_3, debljina=2.5)
    c.linija(pl, (0, -3.0), (0, 3.0), ime="Os rotacije", boja=T.ACCENT_4, debljina=1.25,
             crtkano=True)
    c.oznaka(pl, (1.6, 0), "a", ime="Natpis a", pomak=(0, 0.25), sz=22, i=True, boja=T.ACCENT_1,
             w=0.4, font=c.FONT_FORMULE)
    c.oznaka(pl, (0, 1.3), "b", ime="Natpis b", pomak=(0.25, 0), sz=22, i=True, boja=T.ACCENT_3,
             w=0.4, font=c.FONT_FORMULE)
    c.formula(s, X0 + 1.0, Y1 - 0.85, 3.6, 0.75, ["f = (a − b) / a"], ime="Spljoštenost", sz=24,
              poravnanje=PP_ALIGN.CENTER)
    x = X0 + 6.1
    c.tablica(s, x, Y0 + 0.2, W - x - X0, [
        ["", "Bessel 1841", "GRS80"],
        ["a", "6 377 397,155 m", "6 378 137,000 m"],
        ["1 / f", "299,152 8", "298,257 222"],
        ["Datum", "HDKS (lokalni)", "HTRS96 (ETRS89)"],
        ["Projekcija", "Gauss-Krüger", "HTRS96/TM"],
    ], ime="Elipsoidi", sz=18, visina_retka=0.58, sirine=[1.5, 2.4, W - x - X0 - 3.9])
    _popis(s, x, Y0 + 3.4, W - x - X0, 2.0, [
        "HDKS: stari državni sustav (do 2010.)",
        "HTRS96: današnji – isti okvir kao GNSS i CROPOS",
    ], ime="Napomena datum", sz=18, razmak=10)


def _projekcije(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kartografske projekcije", biljeske=(
        "Elipsoid se ne može razviti u ravninu bez deformacija. Biramo što čuvamo: kutove "
        "(konformne), površine (ekvivalentne) ili duljine u nekom smjeru (ekvidistantne). "
        "Geodezija koristi konformne projekcije – mjereni kutovi ostaju kutovi na planu."))
    vrste = [
        ("Konformne", "čuvaju kutove\n→ geodezija (TM, Gauss-Krüger, Mercator)"),
        ("Ekvivalentne", "čuvaju površine\n→ tematske karte"),
        ("Ekvidistantne", "čuvaju duljine u određenom smjeru"),
        ("Uvjetne", "ne čuvaju ništa od navedenog\n→ kompromis za pregledne karte"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.0),
                                                  vrste, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Vrsta {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 0 else T.TEXT_2)
    plohe = [("Cilindrična", "uspravna, poprečna (TM), kosa"), ("Konusna", "srednje širine"),
             ("Azimutalna", "ravnina dodiruje polove ili točku")]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0 + 3.3, W - 2 * X0, 1.4),
                                                  plohe, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Ploha {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 boja_naslova=T.ACCENT_1 if i == 0 else T.TEXT_2)
    o = _okvir(s, X0, Y1 - 0.45, W - 2 * X0, 0.45, ime="Zaključak")
    _run(o.text_frame.paragraphs[0], "Hrvatska: poprečna, konformna, cilindrična – "
         "Transverse Mercator (TM)", 18, T.TEXT_2, b=True)


def _tm(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Poprečna Mercatorova projekcija (TM)", biljeske=(
        "Valjak je položen poprečno i dodiruje (ili siječe) elipsoid duž srednjeg meridijana. "
        "Os N je slika srednjeg meridijana. Daleko od srednjeg meridijana duljine se "
        "povećavaju, zato se projekcija koristi u uskim zonama."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.8, 5.2, -3.4, 3.4, -3.2, 3.2)
    zemlja = [(2.4 * math.cos(math.radians(k)), 2.4 * math.sin(math.radians(k)))
              for k in range(0, 361, 5)]
    c.poligon(pl, zemlja, ime="Zemlja", zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2,
              debljina=2)
    for k, dl in enumerate((-60, -30, 30, 60)):
        sirina = 2.4 * math.sin(math.radians(abs(dl)))
        tocke = [(math.copysign(sirina, dl) * math.cos(math.radians(t)),
                  2.4 * math.sin(math.radians(t))) for t in range(-90, 91, 5)]
        c.poligon(pl, tocke, ime=f"Meridijan {k}", boja=T.ACCENT_4, debljina=1)
    c.linija(pl, (-2.4, 0), (2.4, 0), ime="Ekvator", boja=T.ACCENT_4, debljina=1.25, crtkano=True)
    valjak = c.poligon(pl, [(-0.9, -3.1), (0.9, -3.1), (0.9, 3.1), (-0.9, 3.1)], ime="Valjak",
                       zatvoreno=True, ispuna=T.ACCENT_3, boja=T.ACCENT_3, debljina=2.5)
    c.prozirnost(valjak, 0.7)
    c.linija(pl, (0, -2.4), (0, 2.4), ime="Srednji meridijan", boja=T.ACCENT_1, debljina=3)
    c.oznaka(pl, (0, 2.4), "srednji meridijan", ime="Natpis srednjeg meridijana",
             pomak=(0, -0.35), sz=15, b=True, boja=T.ACCENT_1, w=2.4)
    c.oznaka(pl, (0.9, -2.6), "valjak", ime="Natpis valjka", pomak=(0.55, 0), sz=15, i=True,
             boja=T.ACCENT_3, w=1.0)
    x = X0 + 6.3
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["HTRS96/TM", ""],
        ["Elipsoid", "GRS80"],
        ["Srednji meridijan", "λ₀ = 16° 30′"],
        ["Mjerilo na sr. meridijanu", "m₀ = 0,9999"],
        ["Pomak osi E", "+500 000 m"],
        ["Oznake osi", "E (istok), N (sjever)"],
    ], ime="Parametri", sz=17, visina_retka=0.52, sirine=[3.1, W - x - X0 - 3.1])
    c.formula(s, x, Y0 + 3.45, W - x - X0, 1.0,
              ["E = 486 611,78 m   N = 5 128 956,96 m"], ime="Primjer koordinata", sz=20,
              poravnanje=PP_ALIGN.CENTER)
    o = _okvir(s, x, Y0 + 4.6, W - x - X0, 0.7, ime="Napomena primjera")
    _run(o.text_frame.paragraphs[0], "E < 500 000 m → točka je zapadno od 16° 30′", 17,
         T.ACCENT_4)


def _mjerilo(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Mjerilo projekcije: zašto m₀ = 0,9999", biljeske=(
        "Mjerilo raste s kvadratom udaljenosti od srednjeg meridijana. Smanjenjem mjerila na "
        "srednjem meridijanu na 0,9999 (−10 cm/km) valjak siječe elipsoid: postoje dvije linije "
        "bez deformacije (≈ ±90 km), a deformacije su raspodijeljene na − i +. Zato se mjerene "
        "duljine reduciraju u ravninu projekcije (predavanje 7)."))
    pl = c.Platno(s, X0, Y0 + 0.2, 7.6, 4.9, -230, 230, -1.6, 6.0, jednako=False)
    # Os x: udaljenost od srednjeg meridijana (km); os y: (m − 1)·10⁴, tj. dm/km.
    c.linija(pl, (-220, 0), (220, 0), ime="Os m = 1", boja=T.TEXT_2, debljina=1.5, strelica=True)
    c.linija(pl, (0, -1.5), (0, 5.8), ime="Os mjerila", boja=T.TEXT_2, debljina=1.5, strelica=True)
    for m0, boja, ime in ((1.0, T.ACCENT_4, "dodirni"), (0.9999, T.ACCENT_1, "sječni")):
        tocke = [(y, ((m0 * (1 + (y / R_KM) ** 2 / 2)) - 1) * 1e4)
                 for y in range(-200, 201, 10)]
        c.poligon(pl, tocke, ime=f"Mjerilo {ime}", boja=boja, debljina=3,
                  crtkano=ime == "dodirni")
    nula = R_KM * math.sqrt(2 * (1 / 0.9999 - 1))
    for zn in (-1, 1):
        c.tocka(pl, (zn * nula, 0), ime=f"Bez deformacije {zn}", boja=T.ACCENT_5, d=0.2)
        c.oznaka(pl, (zn * nula, 0), f"{zn * nula:+.0f} km", ime=f"Natpis nule {zn}",
                 pomak=(0, 0.3), sz=14, b=True, boja=T.ACCENT_5, w=1.2)
    c.oznaka(pl, (0, 5.8), "deformacija (dm/km)", ime="Natpis osi y", pomak=(1.2, 0), sz=14,
             boja=T.TEXT_2, w=2.2)
    c.oznaka(pl, (220, 0), "y (km)", ime="Natpis osi x", pomak=(0, 0.3), sz=14, boja=T.TEXT_2,
             w=1.0)
    c.oznaka(pl, (0, -1.0), "−10 cm/km", ime="Natpis m0", pomak=(-0.75, 0.05), sz=14, b=True,
             boja=T.ACCENT_1, w=1.3)
    x = X0 + 8.0
    c.formula(s, x, Y0 + 0.2, W - x - X0, 1.1, ["m ≈ m₀ · (1 + y² / 2R²)"], ime="Formula mjerila",
              sz=22, poravnanje=PP_ALIGN.CENTER)
    legenda = [("m₀ = 1 (dodirni valjak)", T.ACCENT_4), ("m₀ = 0,9999 (sječni valjak)",
                                                         T.ACCENT_1)]
    for i, (tekst, boja) in enumerate(legenda):
        y = Y0 + 1.6 + i * 0.5
        c.duzina(s, x, y, x + 0.6, y, ime=f"Legenda {i + 1}", boja=boja, debljina=3,
                 crtkano=i == 0)
        o = _okvir(s, x + 0.75, y - 0.22, W - x - X0 - 0.75, 0.45, ime=f"Legenda tekst {i + 1}")
        _run(o.text_frame.paragraphs[0], tekst, 16, T.TEXT_1)
    _popis(s, x, Y0 + 2.8, W - x - X0, 2.5, [
        "Hrvatska je široka ≈ ±230 km od 16° 30′",
        "Deformacija na rubovima ≈ +55 cm/km",
        "Mjerene duljine reduciraju se u ravninu projekcije",
    ], ime="Posljedice", sz=17, razmak=10)


def _gk(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stari sustav: Gauss-Krüger (HDKS)", biljeske=(
        "Do 2010. Hrvatska je bila u dvije zone Gauss-Krügerove projekcije (5. i 6.) na "
        "Besselovu elipsoidu. Ispred koordinate y piše se broj zone (5 ili 6) i dodaje "
        "500 000 m. Mnogi stari planovi i elaborati su u tom sustavu – za prijelaz u HTRS96/TM "
        "koristi se T7D."))
    pl = c.Platno(s, X0, Y0 + 0.4, 6.8, 4.6, 12.8, 19.9, 41.8, 46.8)
    for lon, boja, ime in ((15, T.ACCENT_3, "GK 5. zona\n15°"),
                           (16.5, T.ACCENT_1, "HTRS96/TM\n16° 30′"),
                           (18, T.ACCENT_3, "GK 6. zona\n18°")):
        c.linija(pl, (lon, 42.0), (lon, 46.3), ime=f"Meridijan {lon}", boja=boja, debljina=3,
                 crtkano=boja == T.ACCENT_3)
        c.oznaka(pl, (lon, 46.3), ime, ime=f"Natpis meridijana {lon}", pomak=(0, -0.4), sz=13,
                 b=True, boja=boja, w=1.35, h=0.6)
    c.oznaka(pl, (16.5, 44.2), "granica zona", ime="Natpis granice", pomak=(0.75, -1.2), sz=13,
             i=True, boja=T.ACCENT_4, w=1.4)
    for lon in (13, 14, 17, 19):
        c.oznaka(pl, (lon, 42.0), f"{lon}°", ime=f"Dužina {lon}", pomak=(0, 0.28), sz=13,
                 boja=T.ACCENT_4, w=0.6)
    c.oznaka(pl, (14.2, 44.2), "zona 5", ime="Natpis zone 5", pomak=(0, 0), sz=18, b=True,
             boja=T.ACCENT_3, w=1.3)
    c.oznaka(pl, (18.9, 44.2), "zona 6", ime="Natpis zone 6", pomak=(0, 0), sz=18, b=True,
             boja=T.ACCENT_3, w=1.3)
    x = X0 + 7.3
    c.tablica(s, x, Y0 + 0.2, W - x - X0, [
        ["", "Gauss-Krüger", "HTRS96/TM"],
        ["Elipsoid", "Bessel", "GRS80"],
        ["Zone", "5 (15°), 6 (18°)", "jedna (16° 30′)"],
        ["Oznake", "y, x", "E, N"],
        ["Primjer", "Y = 5 609 157,41", "E = 486 611,78"],
    ], ime="Usporedba", sz=16, visina_retka=0.58, sirine=[1.3, 2.0, W - x - X0 - 3.3])
    _popis(s, x, Y0 + 3.3, W - x - X0, 2.0, [
        "Prva znamenka y = broj zone",
        "Oba: m₀ = 0,9999, pomak +500 000 m",
        "Prijelaz HDKS → HTRS96: T7D (t7d.dgu.hr)",
    ], ime="Napomene GK", sz=17, razmak=8)


def _visine(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Visinski sustav HVRS71 i geoid HRG2009", biljeske=(
        "Visinski datum je skup fundamentalnih točaka na koje se odnose sve visine. Stari "
        "datum bio je mareograf na molu Sartorio u Trstu (1875.). HVRS71 je definiran srednjom "
        "razinom mora na pet mareografa za epohu 1971.5. GNSS daje h, a nadmorsku visinu "
        "dobivamo pomoću modela geoida: H = h − N. Detaljno u 10. i 11. predavanju."))
    stari = [("Trst, 1875.", "mol Sartorio – stari visinski datum"),
             ("HVRS71", "srednja razina mora 1971.5 na 5 mareografa:\nDubrovnik, Split, Bakar, "
                        "Rovinj, Koper"),
             ("II. NVT", "nivelman visoke točnosti 1970.–1973. – okosnica sustava"),
             ("HRG2009", "službeni model geoida: H = h − N iz GNSS mjerenja")]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, Y1 - Y0 - 1.0),
                                                  stari, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Visine {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i in (1, 3) else T.TEXT_2)
    c.formula(s, X0, Y1 - 0.8, W - 2 * X0, 0.75, ["H = h − N"], ime="Visina iz GNSS-a", sz=26,
              poravnanje=PP_ALIGN.CENTER)


def _modeli_geoida(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Modeli geoida u Hrvatskoj", biljeske=(
        "HRG2009 je prilagođen HVRS71, pa nema sustavnog odstupanja (±3,5 cm). Globalni modeli "
        "EGM2008 i EGM96 imaju sličan oblik, ali daju visine u prosjeku 0,9 m odnosno 1,2 m "
        "više od HVRS71 – za geodetske radove u RH koristi se samo HRG2009."))
    c.tablica(s, X0, Y0 + 0.2, W - 2 * X0, [
        ["Model geoida", "Raspon N u RH", "Prosjek N", "Odstupanje od GNSS/nivelmana (HVRS71)"],
        ["HRG2009 (službeni)", "≈ 40,5 – 48,0 m", "≈ 44,5 m", "0,00 m (st. dev. ±3,5 cm)"],
        ["EGM2008 (globalni)", "≈ 41,4 – 48,9 m", "≈ 45,4 m", "−0,89 m (u prosjeku 89 cm viši)"],
        ["EGM96 (globalni)", "≈ 41,5 – 49,5 m", "≈ 45,7 m", "−1,18 m (u prosjeku 1,18 m viši)"],
    ], ime="Modeli geoida", sz=18, visina_retka=0.7, istaknuti=(1,),
        sirine=[3.0, 2.6, 1.9, W - 2 * X0 - 7.5])
    _popis(s, X0, Y0 + 3.3, W - 2 * X0, 2.0, [
        "GNSS daje h; H = h − N vrijedi samo s ispravnim modelom N",
        "Globalni model u RH daje pogrešku visine reda 1 m – neprihvatljivo za izmjeru",
        "Kontroler GNSS uređaja mora koristiti HRG2009 (provjeriti postavke projekta)",
    ], ime="Zaključci", sz=19, razmak=10)


def _transformacija(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Transformacija koordinata", biljeske=(
        "Prema TS za određivanje koordinata (pogl. 4): za točke dopunske mreže u područjima s "
        "izračunatim parametrima koristi se Helmertova 7-parametarska transformacija, a inače "
        "jedinstveni model T7D (desktop ili web aplikacija DGU)."))
    _natuknice(_ph(s, 1), [
        "Stari planovi i točke su u HDKS (Gauss-Krüger, Bessel)",
        "Novi radovi: HTRS96/TM",
        "Transformacija mijenja datum i projekciju",
        "Identične točke: poznate u oba sustava",
    ], naslov="Kada?")
    _natuknice(_ph(s, 2), [
        "Helmertova 7P: 3 pomaka, 3 rotacije, mjerilo",
        "T7D: jedinstveni model za cijelu RH",
        "web: t7d.dgu.hr",
        "Koristi se kako propisuju TS DGU",
    ], naslov="Kako? (TS DGU, pogl. 4)")


def _povijest(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stari katastarski koordinatni sustavi", biljeske=(
        "Na starim katastarskim planovima susrest ćete lokalne sustave Austrijskog i Mađarskog "
        "katastra. Mjere su u bečkim hvatima (1 hvat = 1,896484 m). Za rad je dovoljno znati da "
        "postoje i da se moraju transformirati."))
    sustavi = [
        ("Bečki", "ishodište: toranj crkve sv. Stjepana u Beču"),
        ("Krimski", "ishodište: brdo Krim kod Ljubljane"),
        ("Budimpeštanski", "ishodište: točka Gellérthegy (Budimpešta)"),
        ("Kloštar-Ivanićki", "ishodište: toranj crkve u Kloštar Ivaniću"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.2),
                                                  sustavi, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Sustav {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    _popis(s, X0, Y0 + 3.55, W - 2 * X0, 1.8, [
        "1 bečki hvat = 1,896484 m (patent iz 1756.)",
        "1923.: uvođenje Gauss-Krügerove projekcije; od 2010.: HTRS96/TM",
    ], ime="Mjere", sz=19, razmak=10)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske=(
        "Pojmovi za kolokvij 1."))
    pojmovi = [
        ("Geoid", "ploha srednje razine mora, referenca za H"),
        ("Elipsoid", "matematička ploha: GRS80, Bessel"),
        ("h = H + N", "elipsoidna, ortometrijska visina, undulacija"),
        ("HTRS96/TM", "E, N · λ₀ = 16° 30′ · m₀ = 0,9999"),
        ("Konformna projekcija", "čuva kutove"),
        ("Gauss-Krüger", "stari sustav, zone 5 i 6"),
        ("HVRS71", "službeni visinski sustav RH"),
        ("T7D", "transformacija HDKS ↔ HTRS96"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "2. predavanje")
    z.naslovni_predavanja(prs, 2, NASLOV, (
        "Oblik Zemlje i referentne plohe, datum i elipsoid, kartografske projekcije, HTRS96/TM "
        "i Gauss-Krüger, visinski sustav HVRS71 i transformacija T7D."))
    _uvod(prs, W)
    z.odjeljak(prs, "Oblik Zemlje", "Fizička površina, geoid i elipsoid")
    _plohe(prs, W)
    _elipsoidi(prs, W)
    z.odjeljak(prs, "Projekcije", "Od elipsoida do ravnine plana")
    _projekcije(prs, W)
    _tm(prs, W)
    _mjerilo(prs, W)
    _gk(prs, W)
    z.odjeljak(prs, "Visine i transformacije", "HVRS71, geoid, T7D")
    _visine(prs, W)
    _modeli_geoida(prs, W)
    _transformacija(prs, W)
    _povijest(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

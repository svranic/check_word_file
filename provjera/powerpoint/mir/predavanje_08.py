"""8. predavanje: geodetska osnova – mreže, CROPOS, pomoćne točke, rekognosciranje,
projekt poligonskog vlaka, stabilizacija i položajni opis.

Polazi od PREDAVANJE_3.pdf (mreže, rekognosciranje, stabilizacija, položajni opis) i
PREDAVANJE_4.pdf (uvjeti oblika poligonskog vlaka, vrste stabilizacije) te TS za
određivanje koordinata v2 (pomoćne točke, CROPOS, IV. razred).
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

NASLOV = "Geodetska osnova"


def _osnova(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što je geodetska osnova?", biljeske=(
        "Geodetska osnova su točke s poznatim koordinatama (položaj i visina) u službenom sustavu, "
        "stabilizirane na terenu. S njih se snima detalj i na njih se oslanjaju sva mjerenja. "
        "Prema načinu uspostave razlikujemo terestričke i satelitske mreže."))
    o = _kartica(s, X0, Y0, W - 2 * X0, 1.1, "Geodetska osnova: ",
                 "", ime="Definicija", sidro=MSO_ANCHOR.MIDDLE, sz=20, ispuna=T.TEXT_2,
                 boja_naslova=T.BACKGROUND_1)
    _run(o.text_frame.paragraphs[0], "stabilizirane točke s poznatim koordinatama (E, N, H) "
         "u službenom sustavu", 20, T.BACKGROUND_1)
    mreze = [
        ("Triangulacijske", "kutovi – Snellius 1615.\npovijesno"),
        ("Trilateracijske", "duljine (EDM)"),
        ("Poligonske", "kutovi i duljine u vlakovima\n→ pomoćne točke"),
        ("Nivelmanske", "visine (geometrijski nivelman)"),
        ("GNSS / CROPOS", "satelitska mjerenja\n→ danas osnova svega"),
        ("Gravimetrijske", "ubrzanje sile teže (geoid)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0 + 1.4, W - 2 * X0, 3.9),
                                                  mreze, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Mreža {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i in (2, 4) else T.TEXT_2)


def _hijerarhija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Od CROPOS-a do pomoćne točke", biljeske=(
        "Danas vrh osnove čine CROPOS referentne stanice. Pomoćne točke za izmjeru detalja "
        "određujemo CROPOS-om (VPPS u realnom vremenu, GPPS naknadna obrada) ili terestrički, "
        "polarnom metodom po načelima poligonometrije, oslanjajući se na točke osnove. Shema "
        "nije u mjerilu."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.6, 5.2, 0, 10, 0, 8)
    trig = [(1.0, 1.2), (8.8, 1.6), (5.2, 7.2), (9.3, 6.4)]
    for a, b in ((0, 1), (1, 2), (2, 0), (1, 3), (3, 2)):
        c.linija(pl, trig[a], trig[b], ime=f"Mreža {a}-{b}", boja=T.ACCENT_4, debljina=1.5,
                 crtkano=True)
    for i, t in enumerate(trig):
        c.tocka(pl, t, ime=f"Točka osnove {i}", vrsta="trokut", boja=T.TEXT_2, d=0.28)
    vlak = [trig[0], (2.6, 2.6), (3.9, 3.1), (5.4, 3.0), (6.9, 3.6), trig[3]]
    c.poligon(pl, vlak, ime="Poligonski vlak", boja=T.ACCENT_1, debljina=3)
    for i, t in enumerate(vlak[1:-1], start=1):
        c.tocka(pl, t, ime=f"Pomoćna {i}", boja=T.ACCENT_1, d=0.2)
    for k, (dx, dy) in enumerate(((0.5, 0.6), (-0.4, 0.7), (0.6, -0.5), (-0.5, -0.6))):
        t = (3.9 + dx, 3.1 + dy)
        c.linija(pl, (3.9, 3.1), t, ime=f"Detalj {k}", boja=T.ACCENT_5, debljina=1)
        c.tocka(pl, t, ime=f"Detaljna {k}", boja=T.ACCENT_5, d=0.12)
    gnss = (2.2, 6.4)
    c.tocka(pl, gnss, ime="CROPOS", vrsta="kvadrat", boja=T.ACCENT_3, d=0.3)
    c.oznaka(pl, gnss, "CROPOS\nstanica", ime="Natpis CROPOS", pomak=(0, -0.45), sz=14, b=True,
             boja=T.ACCENT_3, w=1.4, h=0.6)
    for t in (vlak[1], vlak[4]):
        c.linija(pl, gnss, t, ime=f"RTK {t}", boja=T.ACCENT_3, debljina=1.25, crtkano=True)
    x = X0 + 7.0
    legenda = [("trokut", T.TEXT_2, "točka osnove (trig., GNSS)"),
               ("krug", T.ACCENT_1, "pomoćna (poligonska) točka"),
               ("krug", T.ACCENT_5, "detaljna točka"),
               ("kvadrat", T.ACCENT_3, "CROPOS – RTK korekcije")]
    for i, (vrsta, boja, tekst) in enumerate(legenda):
        y = Y0 + 0.3 + i * 0.5
        c.marker(s, x + 0.15, y, ime=f"Legenda {i}", vrsta=vrsta, boja=boja, d=0.22)
        o = _okvir(s, x + 0.4, y - 0.22, W - x - X0 - 0.4, 0.45, ime=f"Legenda tekst {i}")
        _run(o.text_frame.paragraphs[0], tekst, 16, T.TEXT_1)
    _popis(s, x, Y0 + 2.5, W - x - X0, 2.8, [
        "Pomoćne točke: CROPOS (VPPS, GPPS) ili terestrički (TS DGU)",
        "Točnost pomoćnih točaka: IV. razred (Pravilnik o osnovnim geodetskim radovima)",
        "Pomoćne točke: privremeno stabilizirane, do pregleda elaborata",
    ], ime="TS", sz=17, razmak=8)


def _rekognosciranje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Rekognosciranje terena", biljeske=(
        "Prije mjerenja obiđemo teren s podlogama (katastarski plan, DOF, popis točaka osnove), "
        "pronađemo postojeće točke i provjerimo njihovo stanje, te izaberemo mjesta za nove "
        "točke. Za GNSS je bitan otvoren horizont (osobito prema jugu), za terestrička mjerenja "
        "dogledanje susjednih točaka."))
    kriteriji = [
        ("Stabilnost", "čvrst teren, ne uz rub ceste ni u obradivom tlu"),
        ("Dogledanje", "susjedne točke vlaka se vide, vizure ne uz zidove"),
        ("Otvoren horizont", "za GNSS: bez zapreka, osobito na jugu; bez multipatha"),
        ("Sigurnost", "zaštićeno od prometa i uništenja, siguran pristup"),
        ("Pokrivenost", "sav detalj vidljiv s barem jedne točke"),
        ("Postojeće točke", "pronaći, provjeriti stanje i identitet"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  kriteriji, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Kriterij {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj {i + 1}", sz=18)


def _oblik_vlaka(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Projekt poligonskog vlaka", biljeske=(
        "Uvjeti iz PREDAVANJA 4: vlak je ispružen ako nijedna strana ne odstupa od dijagonale "
        "A–B za 30° ili više, a istostraničan ako je zbroj strana d najviše 1,1 · D. Optimalne "
        "strane su 100–250 m; kratke strane treba izbjegavati jer centriranje tada jako utječe "
        "na kut (5. predavanje)."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.6, 4.4, -0.4, 10.4, -2.6, 3.0)
    a, b = (0.0, 0.0), (10.0, 0.0)
    for zn in (1, -1):
        for t0 in (a, b):
            kraj = (t0[0] + (3.2 if t0 == a else -3.2), zn * 3.2 * math.tan(math.radians(30)))
            c.linija(pl, t0, kraj, ime=f"Granica 30° {zn} {t0}", boja=T.ACCENT_4, debljina=1,
                     crtkano=True)
    c.linija(pl, a, b, ime="Dijagonala D", boja=T.ACCENT_3, debljina=2, crtkano=True)
    vlak = [a, (2.1, 0.9), (4.3, 0.6), (6.2, -0.5), (8.1, 0.3), b]
    c.poligon(pl, vlak, ime="Vlak", boja=T.ACCENT_1, debljina=3)
    for i, t in enumerate(vlak):
        rub = i in (0, len(vlak) - 1)
        c.tocka(pl, t, ime=f"Točka vlaka {i}", vrsta="trokut" if rub else "krug",
                boja=T.TEXT_2 if rub else T.ACCENT_1, d=0.24 if rub else 0.18)
    c.oznaka(pl, a, "A", ime="Natpis A", pomak=(-0.25, 0.25), sz=18, b=True, w=0.4)
    c.oznaka(pl, b, "B", ime="Natpis B", pomak=(0.25, 0.25), sz=18, b=True, w=0.4)
    c.oznaka(pl, (5, 0), "D", ime="Natpis D", pomak=(0, 0.3), sz=20, i=True, b=True,
             boja=T.ACCENT_3, w=0.4, font=c.FONT_FORMULE)
    c.oznaka(pl, (1.6, 0.9), "±30°", ime="Natpis 30", pomak=(0, -0.3), sz=14, boja=T.ACCENT_4,
             w=0.8)
    c.tablica(s, X0, Y0 + 4.65, 6.6, [
        ["Ispruženost", "Istostraničnost", "Duljina strana"],
        ["strana ne odstupa ≥ 30° od D", "d ≤ 1,1 · D", "100–250 m, bez kratkih"],
    ], ime="Uvjeti oblika", sz=15, visina_retka=0.38, sirine=[2.6, 1.8, 2.2])
    x = X0 + 7.1
    _popis(s, x, Y0 + 0.1, W - x - X0, 5.2, [
        "Obostrano priključen i orijentiran vlak: kontrola kutova i koordinata",
        "Slijepi vlak: bez kontrole – izbjegavati",
        "Zatvoreni vlak: kontrola samo oblika",
        "Prisilno centriranje smanjuje utjecaj centriranja",
        "Projekt na podlozi, provjera na terenu",
    ], ime="Vrste vlakova", sz=17, razmak=8)


def _stabilizacija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stabilizacija točaka", biljeske=(
        "Vrsta stabilizacije ovisi o namjeni i trajanju točke. Trajne točke osnove imaju "
        "nadzemni i podzemni centar; pomoćne točke za izmjeru stabiliziraju se privremeno, tako "
        "da se mogu koristiti tijekom mjerenja, dopunskog mjerenja i pregleda elaborata (TS "
        "DGU). U gradu se koriste bolcne i metalno-plastične oznake."))
    vrste = [
        ("Betonski stup s vijkom", "prisilno centriranje – trajne točke, mreže", "trajno"),
        ("Betonski stupić s bolcnom", "poligonske točke izvan naselja", "trajno"),
        ("Bolcna, metalno-plastična oznaka", "asfalt, beton, rubnjaci – u naselju", "trajno"),
        ("Prirodni kamen, cijev", "teren bez mogućnosti betoniranja", "dugotrajno"),
        ("Drveni kolac, čavao", "pomoćne točke za vrijeme izmjere", "privremeno"),
        ("Nadzemni i podzemni centar", "kontrola stabilnosti trajnih točaka", "trajno"),
    ]
    for i, (okv, (naslov, opis, trajanje)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0,
                                                                   Y1 - Y0, 0.25), vrste,
                                                               strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Stabilizacija {i + 1}",
                 sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if trajanje == "privremeno" else T.TEXT_2)
        o = _okvir(s, x + w - 1.6, y + 0.08, 1.45, 0.4, ime=f"Trajanje {i + 1}")
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        _run(o.text_frame.paragraphs[0], trajanje, 13, T.ACCENT_4, b=True)


def _polozajni_opis(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Položajni opis točke", biljeske=(
        "Položajni opis omogućuje da točku pronađe netko tko nije bio na terenu: skica s "
        "orijentacijom prema sjeveru, najmanje tri mjere do stalnih objekata (uglovi zgrada, "
        "stupovi, rubnjaci), oznaka stabilizacije, adresa i fotografija."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.4, 5.2, -1.0, 11.0, -1.0, 9.0)
    zgrada = [(0.5, 5.5), (4.5, 5.5), (4.5, 8.5), (0.5, 8.5)]
    c.poligon(pl, zgrada, ime="Zgrada", zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2,
              debljina=2)
    c.oznaka(pl, (2.5, 7.0), "ul. A. K. Miočića 27", ime="Natpis zgrade", pomak=(0, 0), sz=13,
             i=True, w=2.2)
    c.linija(pl, (-0.5, 1.0), (10.5, 1.0), ime="Rub ceste 1", boja=T.ACCENT_4, debljina=2)
    c.linija(pl, (-0.5, 3.0), (10.5, 3.0), ime="Rub ceste 2", boja=T.ACCENT_4, debljina=2)
    c.oznaka(pl, (8.5, 2.0), "cesta", ime="Natpis ceste", pomak=(0, 0), sz=14, i=True,
             boja=T.ACCENT_4, w=1.0)
    stup = (8.0, 5.0)
    c.tocka(pl, stup, ime="Stup", vrsta="kvadrat", boja=T.ACCENT_4, d=0.2)
    c.oznaka(pl, stup, "stup JR", ime="Natpis stupa", pomak=(0.55, 0), sz=13, w=1.0)
    tocka = (5.8, 4.2)
    for cilj, mjera in (((4.5, 5.5), "3,10"), (stup, "2,48"), ((5.8, 3.0), "1,20")):
        c.linija(pl, tocka, cilj, ime=f"Mjera {mjera}", boja=T.ACCENT_1, debljina=1.5,
                 crtkano=True)
        sx, sy = (tocka[0] + cilj[0]) / 2, (tocka[1] + cilj[1]) / 2
        c.oznaka(pl, (sx, sy), mjera, ime=f"Natpis mjere {mjera}", pomak=(0.3, 0.05), sz=14,
                 b=True, boja=T.ACCENT_1, w=0.7)
    c.tocka(pl, tocka, ime="Poligonska točka", boja=T.ACCENT_1, d=0.24)
    c.oznaka(pl, tocka, "P1 (bolcna)", ime="Natpis P1", pomak=(-0.95, 0.1), sz=15, b=True, w=1.5)
    c.os_sjevera(pl, (10.0, 6.5), 1.2, ime="Sjever", tekst="N")
    x = X0 + 6.9
    _popis(s, x, Y0 + 0.1, W - x - X0, 5.2, [
        "Skica s orijentacijom (sjever)",
        "Najmanje tri mjere do stalnih objekata",
        "Vrsta stabilizacije i oznaka točke",
        "Adresa, katastarska čestica, opis pristupa",
        "Fotografija točke i okoline",
        "Koordinate E, N, H i datum određivanja",
    ], ime="Sadržaj opisa", sz=18, razmak=8)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Geodetska osnova", "stabilizirane točke s E, N, H"),
        ("CROPOS", "VPPS (realno vrijeme), GPPS (naknadno)"),
        ("Pomoćne točke", "IV. razred, privremeno stabilizirane"),
        ("Rekognosciranje", "izbor i provjera točaka na terenu"),
        ("Ispružen vlak", "strane < 30° od dijagonale"),
        ("Istostraničan vlak", "d ≤ 1,1 · D"),
        ("Stabilizacija", "trajna ili privremena"),
        ("Položajni opis", "skica, 3 mjere, fotografija"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "8. predavanje")
    z.naslovni_predavanja(prs, 8, NASLOV, (
        "Geodetske mreže, CROPOS i pomoćne točke prema TS DGU, rekognosciranje, projekt "
        "poligonskog vlaka, stabilizacija i položajni opis. U ovom tjednu je kolokvij 1."))
    _osnova(prs, W)
    _hijerarhija(prs, W)
    z.odjeljak(prs, "Od projekta do točke na terenu", "Rekognosciranje, oblik vlaka, stabilizacija")
    _rekognosciranje(prs, W)
    _oblik_vlaka(prs, W)
    _stabilizacija(prs, W)
    _polozajni_opis(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

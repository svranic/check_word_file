"""14. predavanje: nove tehnologije mjerenja – lasersko skeniranje (TLS, MLS/SLAM, ALS),
UAV fotogrametrija, oblak točaka i njegova obrada, usporedba s klasičnim metodama.

Polazi od PREDAVANJE_3.pdf (fotogrametrija, lasersko skeniranje, GNSS RTK, SLAM) i ishoda 4
opisa predmeta (praćenje novih tehnoloških dostignuća). Uz predavanje je predviđena
demonstracija opreme.
"""

import random

from pptx.enum.text import MSO_ANCHOR

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _mreza,
    _popis,
    _run,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Nove tehnologije mjerenja"


def _pregled(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Od točke do oblaka točaka", biljeske=(
        "Klasične metode daju pojedinačne, odabrane točke (opažač bira što je važno). Nove "
        "tehnologije bilježe milijune točaka bez izbora – oblak točaka – a interpretacija se "
        "seli u ured. Geodetska osnova i kontrolne točke i dalje su nužne za georeferenciranje."))
    tehnologije = [
        ("TLS", "terestričko lasersko skeniranje\nsa stativa, mm–cm"),
        ("MLS / SLAM", "mobilno skeniranje – vozilo,\nruksak, ručni skener"),
        ("ALS (LiDAR)", "zračno lasersko skeniranje\nprodire kroz vegetaciju"),
        ("UAV fotogrametrija", "dron + kamera\nortofoto, DMP, oblak točaka"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 2.4),
                                                  tehnologije, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Tehnologija {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=16, boja_naslova=T.ACCENT_1)
    _popis(s, X0, Y0 + 2.8, W - 2 * X0, 2.5, [
        "Rezultat: oblak točaka (X, Y, Z + intenzitet ili boja), modeli, ortofoto",
        "Georeferenciranje: kontrolne točke (GCP) mjerene GNSS-om ili totalnom stanicom",
        "Interpretacija u uredu: izdvajanje zgrada, rubova, reljefa",
    ], ime="Zajedničko", sz=19, razmak=10)


def _tls(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Lasersko skeniranje", biljeske=(
        "Laserski skener mjeri smjer i duljinu do velikog broja točaka u sekundi. Kod TLS-a se "
        "više stajališta spaja (registracija) preko zajedničkih meta ili oblika; kod MLS/SLAM "
        "se položaj uređaja računa tijekom kretanja. ALS koristi GNSS i inercijalnu jedinicu "
        "na letjelici."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.0, 5.2, -1.0, 11.0, -1.0, 8.5)
    zgrada = [(5.0, 0), (10.0, 0), (10.0, 5.0), (7.5, 7.5), (5.0, 5.0)]
    c.poligon(pl, zgrada, ime="Zgrada", zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2,
              debljina=2)
    skener = (0.5, 1.2)
    rng = random.Random(14)
    for k in range(70):
        if k % 2:
            t = (5.0, rng.uniform(0.2, 4.9))
        else:
            u = rng.uniform(0, 1)
            t = (5.0 + 2.5 * u, 5.0 + 2.5 * u)
        if k % 7 == 0:
            c.linija(pl, skener, t, ime=f"Zraka {k}", boja=T.ACCENT_1, debljina=0.5)
        c.tocka(pl, t, ime=f"Točka oblaka {k}", boja=T.ACCENT_1, d=0.07, rub=T.ACCENT_1)
    c.tocka(pl, skener, ime="Skener", vrsta="trokut", boja=T.TEXT_2, d=0.32)
    c.oznaka(pl, skener, "skener", ime="Natpis skenera", pomak=(0, 0.35), sz=15, b=True, w=1.0)
    x = X0 + 6.5
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["", "TLS", "MLS / SLAM", "ALS"],
        ["Nosač", "stativ", "vozilo, ruksak", "letjelica"],
        ["Točnost", "mm–cm", "cm", "cm–dm"],
        ["Područje", "objekt", "ulica, zgrada", "velika područja"],
        ["Primjena", "fasade, BIM", "infrastruktura", "DMR, šume"],
    ], ime="Skeniranje", sz=15, visina_retka=0.55, sirine=[1.4, 1.45, 1.65, W - x - X0 - 4.5])
    _popis(s, x, Y0 + 3.0, W - x - X0, 2.3, [
        "Registracija: spajanje skenova (mete, oblici)",
        "Georeferenciranje: točke u HTRS96/TM",
        "Ograničenja: sjene, reflektivne i mokre površine",
    ], ime="Postupak", sz=16, razmak=8)


def _uav(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "UAV fotogrametrija", biljeske=(
        "Dron snima niz preklopljenih fotografija; softver (Structure from Motion) iz njih "
        "računa oblak točaka, digitalni model površine i ortofoto. Točnost ovisi o veličini "
        "piksela na tlu (GSD), kontrolnim točkama i RTK/PPK položaju kamere."))
    koraci = [
        ("Plan leta", "visina, preklop (≈ 80/70 %), GSD"),
        ("Kontrolne točke", "GCP signalizirane i izmjerene GNSS-om"),
        ("Let", "automatski, prema planu"),
        ("Obrada (SfM)", "orijentacija, oblak, DMP, ortofoto"),
        ("Kontrola", "neovisne kontrolne točke"),
        ("Proizvodi", "ortofoto, DMR, 3D model"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, 3.4),
                                                  koraci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Korak {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    _popis(s, X0, Y0 + 3.8, W - 2 * X0, 1.5, [
        "Primjena: topografske podloge, volumeni, praćenje gradilišta, stanje infrastrukture",
        "Letenje dronom podliježe propisima o bespilotnim letjelicama (dozvole, zone)",
    ], ime="Napomene", sz=18, razmak=8)


def _obrada(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Obrada oblaka točaka", biljeske=(
        "Na demonstraciji koristimo besplatni CloudCompare: učitavanje, mjerenje udaljenosti, "
        "presjeci, filtriranje terena i usporedba dva oblaka (npr. tahimetrija ↔ UAV)."))
    koraci = [
        ("Čišćenje", "uklanjanje šuma, ljudi, vozila"),
        ("Klasifikacija", "tlo, vegetacija, zgrade"),
        ("Modeli", "DMR, DMP, TIN, izohipse"),
        ("Vektorizacija", "rubovi zgrada, ceste, međe"),
        ("Usporedba", "oblak ↔ oblak, oblak ↔ točke izmjere"),
        ("Softver", "CloudCompare (besplatno), komercijalni paketi"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  koraci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Obrada {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _usporedba(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kada koju metodu?", biljeske=(
        "Nove tehnologije ne zamjenjuju klasične za katastar međa – lomne točke međa trebaju "
        "biti jednoznačno određene i obilježene. Za modele terena, fasade i velika područja "
        "nove tehnologije su brže i potpunije."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Zadatak", "Preporučena metoda", "Zašto"],
        ["Međe, katastar", "totalna stanica, RTK", "odabrane točke, propisi (TS DGU)"],
        ["Reljef velikog područja", "ALS, UAV", "gustoća, brzina"],
        ["Fasade, interijer, BIM", "TLS, SLAM", "potpuni 3D model"],
        ["Iskolčenje", "totalna stanica, RTK", "točka po točka, kontrola"],
        ["Volumeni, gradilište", "UAV, TLS", "ponovljivo, brzo"],
        ["Visinske mreže", "geometrijski nivelman", "mm točnost"],
    ], ime="Usporedba", sz=17, visina_retka=0.6, sirine=[3.6, 3.6, W - 2 * X0 - 7.2])


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Oblak točaka", "X, Y, Z + intenzitet/boja"),
        ("TLS", "terestrički skener sa stativa"),
        ("SLAM", "položaj uređaja tijekom kretanja"),
        ("ALS / LiDAR", "skeniranje iz zraka"),
        ("UAV + SfM", "dron, fotografije → 3D"),
        ("GCP", "kontrolne točke za georeferenciranje"),
        ("Registracija", "spajanje skenova"),
        ("DMR / DMP", "model reljefa / površine"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "14. predavanje")
    z.naslovni_predavanja(prs, 14, NASLOV, (
        "Lasersko skeniranje (TLS, MLS/SLAM, ALS), UAV fotogrametrija, obrada oblaka točaka i "
        "izbor metode; demonstracija opreme."))
    _pregled(prs, W)
    _tls(prs, W)
    _uav(prs, W)
    _obrada(prs, W)
    _usporedba(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

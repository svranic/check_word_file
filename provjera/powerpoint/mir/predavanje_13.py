"""13. predavanje: GNSS izmjera – sustavi i segmenti, princip, pogreške i DOP, metode
(apsolutna, statička, RTK, mrežni RTK), CROPOS i uvjeti iz TS DGU, postupak RTK mjerenja.

Polazi od PREDAVANJE_10.pdf (GPS, segmenti, princip, izvori pogrešaka, DOP, multipath) i TS za
određivanje koordinata v2 (CROPOS VPPS/GPPS, PDOP ≤ 5, ≥ 6 satelita, 5 s, 5 km, 10 km).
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

NASLOV = "GNSS izmjera"


def _sustavi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "GNSS sustavi i segmenti", biljeske=(
        "GNSS je zajednički naziv za satelitske navigacijske sustave. Suvremeni prijamnici "
        "koriste sve dostupne sustave, pa je na otvorenom vidljivo 20 i više satelita. Svaki "
        "sustav ima svemirski, kontrolni i korisnički segment (PREDAVANJE 10)."))
    sustavi = [("GPS", "SAD · od 1978. (prvi satelit)"), ("GLONASS", "Rusija"),
               ("Galileo", "Europska unija"), ("BeiDou", "Kina")]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.5),
                                                  sustavi, strict=True)):
        o = _kartica(s, *okv, naslov, opis, ime=f"Sustav {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    segmenti = [
        ("Svemirski segment", "sateliti na ≈ 20 000 km, više orbitalnih ravnina; atomski satovi, "
                              "odašiljači signala"),
        ("Kontrolni segment", "praćenje satelita, putanje (efemeride), korekcije satova"),
        ("Korisnički segment", "prijamnici: navigacijski, geodetski (dvo- i višefrekvencijski)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0 + 1.8, W - 2 * X0, 3.5),
                                                  segmenti, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Segment {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _princip(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Princip određivanja položaja", biljeske=(
        "Prijamnik mjeri vrijeme putovanja signala i iz njega udaljenost do satelita. Položaj "
        "satelita je poznat iz efemerida. Nepoznanice su tri koordinate prijamnika i pogreška "
        "njegova sata – zato trebaju najmanje četiri satelita."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.6, 5.2, -5.5, 5.5, -1.5, 7.5)
    zemlja = [(4.5 * math.cos(math.radians(k)), 4.5 * math.sin(math.radians(k)) - 4.0)
              for k in range(40, 141, 4)]
    c.poligon(pl, zemlja, ime="Zemlja", boja=T.ACCENT_5, debljina=3)
    prijamnik = (0.0, 0.5)
    sateliti = [(-4.5, 5.5), (-1.5, 7.0), (2.2, 6.6), (4.8, 4.6)]
    for i, sat in enumerate(sateliti, start=1):
        c.linija(pl, sat, prijamnik, ime=f"Signal {i}", boja=T.ACCENT_3, debljina=1.75,
                 crtkano=True)
        c.tocka(pl, sat, ime=f"Satelit {i}", vrsta="kvadrat", boja=T.TEXT_2, d=0.3)
        c.oznaka(pl, sat, f"S{i}", ime=f"Natpis S{i}", pomak=(0, -0.3), sz=16, b=True, w=0.5)
    c.tocka(pl, prijamnik, ime="Prijamnik", vrsta="trokut", boja=T.ACCENT_1, d=0.3)
    c.oznaka(pl, prijamnik, "prijamnik", ime="Natpis prijamnika", pomak=(0, 0.35), sz=15, b=True,
             w=1.4)
    x = X0 + 7.1
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.5, [
        "ρ = c · Δt",
        "4 nepoznanice: X, Y, Z, δt",
    ], ime="Formula", sz=24)
    _popis(s, x, Y0 + 1.9, W - x - X0, 3.4, [
        "c ≈ 300 000 km/s: 1 μs pogreške sata ≈ 300 m",
        "Kodna mjerenja: m – navigacija",
        "Fazna mjerenja: mm–cm – geodezija",
        "Najmanje 4 satelita; TS DGU traži ≥ 6",
    ], ime="Napomene", sz=18, razmak=10)


def _dop(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Geometrija satelita (DOP) i pogreške", biljeske=(
        "Kad su sateliti blizu jedan drugome, sfere se sijeku pod malim kutom i područje "
        "nesigurnosti je veliko – DOP je velik. TS DGU dopušta PDOP najviše 5. Ostali izvori: "
        "satovi, ionosfera i troposfera, višestruka refleksija (multipath)."))
    for k, (naslov, smjerovi, dobro) in enumerate((("Dobra geometrija – mali PDOP",
                                                    (-60, -10, 35, 75), True),
                                                   ("Loša geometrija – veliki PDOP",
                                                    (5, 15, 25, 35), False))):
        x0 = X0 + k * 3.3
        pl = c.Platno(s, x0, Y0 + 0.5, 3.0, 2.8, -3.2, 3.2, -0.5, 3.4)
        c.natpis(s, x0 + 1.5, Y0 + 0.2, naslov, ime=f"Naslov DOP {k}", sz=14, b=True,
                 boja=T.ACCENT_5 if dobro else T.ACCENT_1, w=3.2)
        c.linija(pl, (-3.0, 0), (3.0, 0), ime=f"Horizont {k}", boja=T.ACCENT_4, debljina=1.5)
        prijamnik = (0.0, 0.0)
        for i, kut in enumerate(smjerovi):
            sat = c.polarno(prijamnik, kut, 3.0)
            c.linija(pl, prijamnik, sat, ime=f"Signal {k}-{i}", boja=T.ACCENT_3, debljina=1.5,
                     crtkano=True)
            c.tocka(pl, sat, ime=f"Satelit {k}-{i}", vrsta="kvadrat", boja=T.TEXT_2, d=0.22)
        c.tocka(pl, prijamnik, ime=f"Prijamnik {k}", vrsta="trokut", boja=T.ACCENT_1, d=0.24)
    pogreske = [
        ("Satovi", "satelita i prijamnika – rješava se kao nepoznanica"),
        ("Ionosfera, troposfera", "usporavanje signala – modeli, dvije frekvencije"),
        ("Multipath", "odbijanje od zgrada, vode, vozila – izbor mjesta"),
        ("Zapreke", "krošnje, zgrade (osobito na jugu)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0 + 3.6, 6.6, 1.7, 0.15),
                                                  pogreske, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Pogreška {i + 1}", sz=13)
    x = X0 + 7.1
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Oznaka", "Značenje"],
        ["PDOP", "položaj (3D)"],
        ["HDOP", "horizontalni položaj"],
        ["VDOP", "visina"],
        ["GDOP", "položaj i vrijeme"],
    ], ime="DOP", sz=17, visina_retka=0.55, sirine=[1.6, W - x - X0 - 1.6])
    o = _okvir(s, x, Y0 + 3.1, W - x - X0, 2.2, ime="Pravilo")
    _run(o.text_frame.paragraphs[0], "TS DGU: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "PDOP ≤ 5 i najmanje 6 geometrijski dobro raspoređenih "
         "satelita. Visina je slabije određena od položaja (VDOP > HDOP).", 18, T.TEXT_1)


def _metode(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Metode GNSS mjerenja", biljeske=(
        "Apsolutno (jedan prijamnik) daje metarsku točnost. Relativne metode koriste referentnu "
        "stanicu poznatih koordinata: statička (dugo mjerenje, naknadna obrada) za osnovu, RTK "
        "(korekcije u realnom vremenu) za detalj. Mrežni RTK (CROPOS VPPS) zamjenjuje vlastitu "
        "referentnu stanicu mrežom stanica."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Metoda", "Princip", "Točnost (okvirno)", "Primjena"],
        ["Apsolutna", "jedan prijamnik, kod", "m", "navigacija"],
        ["Statička", "≥ 2 prijamnika, sati, naknadna obrada", "mm–cm", "osnova, mreže"],
        ["RTK", "vlastita baza + rover, realno vrijeme", "cm", "detalj, iskolčenje"],
        ["Mrežni RTK (CROPOS VPPS)", "korekcije iz mreže stanica", "cm", "detalj, pomoćne točke"],
        ["CROPOS GPPS", "podaci stanica za naknadnu obradu", "cm i bolje", "osnova, kontrola"],
    ], ime="Metode", sz=16, visina_retka=0.62, sirine=[3.4, 4.2, 2.2, W - 2 * X0 - 9.8])
    o = _okvir(s, X0, Y1 - 0.75, W - 2 * X0, 0.7, ime="Fiksno rješenje")
    _run(o.text_frame.paragraphs[0], "Fiksno rješenje (FIX): ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "riješene ambiguitete faze – tek tada je točnost cm "
         "(FLOAT nije dovoljno).", 18, T.TEXT_1)


def _ts(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Uvjeti iz TS za određivanje koordinata", biljeske=(
        "Ovi uvjeti dio su praktičnog kolokvija (RTK mjerenje kontrolne točke u 11. tjednu): "
        "student očita PDOP i broj satelita i usporedi s uvjetima TS-a."))
    uvjeti = [
        ("≥ 6 satelita", "geometrijski dobro raspoređenih"),
        ("PDOP ≤ 5", "inače terestrička metoda"),
        ("Bez zapreka", "osobito na jugu; bez multipatha"),
        ("≥ 5 s", "mjerenje točke međe (VPPS i RTK)"),
        ("≤ 5 km", "RTK: referentna – detaljna točka"),
        ("≤ 10 km", "pomoćne točke od referentnih"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0 - 0.9),
                                                  uvjeti, strict=True)):
        o = _kartica(s, *okv, naslov, opis, ime=f"Uvjet {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = c.Pt(28)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    o = _okvir(s, X0, Y1 - 0.7, W - 2 * X0, 0.7, ime="Uređaji")
    _run(o.text_frame.paragraphs[0], "Uređaji: ", 17, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0], "minimalne specifikacije iz Pravilnika o načinu izvođenja "
         "osnovnih geodetskih radova (NN 112/2017), primjena RTK korekcija CROPOS-a.", 17,
         T.TEXT_1)


def _postupak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "RTK mjerenje na terenu", biljeske=(
        "Postupak za Teren 3. Kontrolna točka poznatih koordinata potvrđuje da su postavke "
        "projekta (sustav, geoid) i korekcije ispravni prije snimanja detalja."))
    koraci = [
        ("Projekt", "HTRS96/TM, HVRS71, geoid HRG2009"),
        ("Spajanje", "CROPOS VPPS (korisnički račun, internet)"),
        ("Inicijalizacija", "čekati FIX, provjeriti PDOP i broj satelita"),
        ("Kontrolna točka", "izmjeriti poznatu točku i usporediti"),
        ("Snimanje", "štap vertikalno, ≥ 5 s, kod i broj točke"),
        ("Kontrola", "ponovno mjerenje dijela točaka (nova inicijalizacija)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj {i + 1}", sz=18)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("GNSS", "GPS, GLONASS, Galileo, BeiDou"),
        ("Segmenti", "svemirski, kontrolni, korisnički"),
        ("4 satelita", "X, Y, Z i pogreška sata"),
        ("PDOP", "geometrija – TS: ≤ 5"),
        ("Multipath", "višestruka refleksija signala"),
        ("RTK", "korekcije u realnom vremenu, FIX"),
        ("CROPOS", "VPPS (RTK), GPPS (naknadno)"),
        ("Uvjeti TS", "≥ 6 sat., ≥ 5 s, ≤ 5 km"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "13. predavanje")
    z.naslovni_predavanja(prs, 13, NASLOV, (
        "GNSS sustavi i segmenti, princip određivanja položaja, DOP i izvori pogrešaka, metode "
        "mjerenja, CROPOS i uvjeti iz TS DGU, postupak RTK mjerenja."))
    _sustavi(prs, W)
    _princip(prs, W)
    _dop(prs, W)
    z.odjeljak(prs, "GNSS u izmjeri", "Metode, CROPOS i propisani uvjeti")
    _metode(prs, W)
    _ts(prs, W)
    _postupak(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

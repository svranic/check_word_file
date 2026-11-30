"""1. predavanje: uvod u kolegij, geodezija i izmjera, osnovni pojmovi i principi izmjere.

Polazi od PREDAVANJE_1.pdf (2022.) i skripte GEOF *Izmjera zemljišta*: povijest je
sažeta na vremensku crtu, a dodani su organizacija kolegija, principi izmjere,
mjerne veličine i kutne jedinice (priprema za vježbu 1).
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _animacije,
    _kartica,
    _krug,
    _mreza,
    _natuknice,
    _oblik,
    _okvir,
    _ph,
    _popis,
    _run,
    _slajd,
    _strelica,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Uvod u izmjeru zemljišta"


# --- organizacija kolegija ----------------------------------------------------


def _ishodi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Cilj i ishodi učenja", biljeske=(
        "Ishodi su iz službenog opisa predmeta (ISVU 229241). Kolokviji i vježbe provjeravaju "
        "svaki od njih; ishodi 4 i 5 obrađuju se u zasebnim predavanjima na kraju semestra."))
    o = _okvir(s, X0, Y0, W - 2 * X0, 0.7, ime="Cilj")
    _run(o.text_frame.paragraphs[0], "Cilj: ", 20, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0],
         "prenijeti teorijska i praktična znanja o mjernim senzorima i mjerenjima u geomatici",
         20, T.TEXT_1)
    ishodi = [
        ("Poznavati", "mjerne senzore i sustave, metode i tehnologije prikupljanja prostornih podataka"),
        ("Primijeniti", "izvođenje geodetskih mjerenja"),
        ("Ovladati", "organizacijom i izvođenjem mjerenja te rješavati praktične zadatke"),
        ("Pratiti", "i usvajati nova tehnološka dostignuća u geodetskoj izmjeri"),
        ("Poznavati", "propise, norme i standarde vezane uz geodetsku izmjeru"),
    ]
    for i, (okv, (glagol, opis)) in enumerate(zip(_mreza(5, 1, X0, Y0 + 0.9, W - 2 * X0, 4.4, 0.15),
                                                  ishodi, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, glagol + " ", "", ime=f"Ishod {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=18)
        _run(s.shapes[-1].text_frame.paragraphs[0], opis, 18, T.TEXT_1)
        _krug(s, x + 0.15, y + h / 2 - 0.25, 0.5, str(i + 1), ime=f"Broj ishoda {i + 1}", sz=18)


_TJEDNI = [
    ("Uvod", "pojmovi i principi izmjere"),
    ("Koordinatni sustavi", "HTRS96/TM, HVRS71"),
    ("Koordinatni račun", "smjerni kut, duljina"),
    ("Mjerenja i pogreške", "tolerancije, točnost"),
    ("Totalna stanica", "građa, osi, uvjeti"),
    ("Mjerenje kutova", "girusna metoda"),
    ("Mjerenje duljina", "EDM, redukcije"),
    ("Geodetska osnova", "mreže, stabilizacija · K1"),
    ("Poligonski vlak", "poligonometrija"),
    ("Geometrijski nivelman", "nivelir, nivelmanski vlak"),
    ("Trig. nivelman", "GNSS visine, geoid"),
    ("Izmjera detalja", "tahimetrija, skica"),
    ("GNSS izmjera", "RTK, CROPOS"),
    ("Nove tehnologije", "TLS, SLAM, UAV"),
    ("Propisi i norme", "TS, DGU · K2"),
]


def _program(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Program kolegija – 15 tjedana", biljeske=(
        "30 sati predavanja i 15 sati vježbi. Kolokvij 1 u 8. tjednu, kolokvij 2 u 15. tjednu. "
        "Crvenom su označeni tjedni s kolokvijem."))
    for i, (okv, (tema, opis)) in enumerate(zip(_mreza(15, 5, X0, Y0, W - 2 * X0, Y1 - Y0, 0.18),
                                                _TJEDNI, strict=True)):
        x, y, w, h = okv
        kolokvij = i in (7, 14)
        _kartica(s, x, y, w, h, tema, opis, ime=f"Tjedan {i + 1}", uvlaka=0.55, sz=14,
                 sidro=MSO_ANCHOR.MIDDLE, boja_naslova=T.ACCENT_1 if kolokvij else T.TEXT_2)
        _krug(s, x + 0.12, y + h / 2 - 0.24, 0.48, str(i + 1), ime=f"Broj tjedna {i + 1}", sz=16,
              ispuna=T.ACCENT_1 if kolokvij else T.TEXT_2)


def _vrednovanje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Obveze i vrednovanje", biljeske=(
        "Tko ispuni sve uvjete oslobođen je pismenog ispita. Usmeni je obavezan za sve i može "
        "promijeniti ocjenu za jedan stupanj. Kasna predaja vježbe: −50 % bodova, najkasnije do "
        "15. tjedna."))
    lw = 7.2
    c.tablica(s, X0, Y0, lw, [
        ["Element", "Bodovi", "Uvjet"],
        ["Vježbe V1–V6", "30", "sve predane, ≥ 15"],
        ["Kolokvij 1 (Moodle)", "25", "≥ 12,5"],
        ["Kolokvij 2 (Moodle)", "25", "≥ 12,5"],
        ["Praktični kolokvij", "10", "≥ 5"],
        ["Terenski rad", "10", "sva 3 terena"],
        ["Ukupno", "100", ""],
    ], ime="Bodovi", sirine=[3.4, 1.3, 2.5], sz=18, visina_retka=0.62, istaknuti=(6,))
    x = X0 + lw + 0.5
    ocjene = [("50–61", "dovoljan (2)"), ("62–74", "dobar (3)"), ("75–87", "vrlo dobar (4)"),
              ("88–100", "izvrstan (5)")]
    _okvir(s, x, Y0, W - x - X0, 0.5, ime="Naslov ocjena")
    _run(s.shapes[-1].text_frame.paragraphs[0], "Ocjena", 20, T.TEXT_2, b=True)
    for i, (okv, (raspon, ocjena)) in enumerate(zip(_mreza(4, 1, x, Y0 + 0.6, W - x - X0, 3.0, 0.12),
                                                    ocjene, strict=True)):
        _kartica(s, *okv, raspon + "  ", "", ime=f"Ocjena {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 boja_naslova=T.ACCENT_1)
        _run(s.shapes[-1].text_frame.paragraphs[0], ocjena, 16, T.TEXT_1)
    o = _okvir(s, x, Y0 + 3.85, W - x - X0, 1.4, ime="Napomena ocjena")
    _run(o.text_frame.paragraphs[0], "Usmeni ispit je obavezan za sve.", 16, T.TEXT_2, b=True)
    z.napomena(o, "Uspješni kolokviji i vježbe oslobađaju pismenog ispita.")


def _vjezbe(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Vježbe: od terena do elaborata", biljeske=(
        "Svaki student dobiva osobni Excel predložak s vlastitim podacima (zaključano ime i "
        "JMBAG) i sam piše formule. V3–V6 prate terenske vježbe. Na kraju nastaje mini-elaborat: popis "
        "koordinata i skica izmjere prema predlošcima DGU."))
    vjezbe = [
        ("V1", "Kutovi u trokutu"), ("V2", "Smjerni kut i duljina"), ("V3", "Obrada girusa"),
        ("V4", "Poligonski vlak"), ("V5", "Nivelmanski vlak"), ("V6", "Tahimetrija i prilozi DGU"),
    ]
    sirina = (W - 2 * X0 - 5 * 0.35) / 6
    oblici = []
    for i, (oznaka, naziv) in enumerate(vjezbe):
        x = X0 + i * (sirina + 0.35)
        teren = i >= 2
        oblici.append(_kartica(s, x, Y0 + 0.2, sirina, 1.6, oznaka, naziv, ime=f"Vježba {oznaka}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=16,
                               ispuna=T.TEXT_2 if teren else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if teren else T.ACCENT_1,
                               boja_teksta=T.BACKGROUND_1 if teren else T.TEXT_1))
        for odlomak in s.shapes[-1].text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        if i < 5:
            _strelica(s, x + sirina + 0.04, Y0 + 0.82, 0.27, 0.36, ime=f"Strelica {i + 1}")
    legenda = [("individualni podaci", T.BACKGROUND_2), ("prati terensku vježbu", T.TEXT_2)]
    for i, (tekst, boja) in enumerate(legenda):
        x = X0 + i * 4.2
        _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, Y0 + 2.05, 0.35, 0.3, ime=f"Legenda {i + 1}",
               ispuna=boja, rub=T.TEXT_2)
        o = _okvir(s, x + 0.45, Y0 + 1.98, 3.6, 0.45, ime=f"Legenda tekst {i + 1}")
        _run(o.text_frame.paragraphs[0], tekst, 16, T.TEXT_1)
    tereni = [
        ("Teren 1 · 5. tj.", "totalna stanica, girusi, duljine na poligonu"),
        ("Teren 2 · 9. tj.", "tehnički nivelman, nivelmanski vlak"),
        ("Teren 3 · 11. tj.", "tahimetrija i RTK (CROPOS) · praktični kolokvij"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0 + 2.75, W - 2 * X0, 1.35),
                                                  tereni, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Teren {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16)
    o = _okvir(s, X0, Y0 + 4.4, W - 2 * X0, 0.9, ime="Pravilo vježbi")
    _run(o.text_frame.paragraphs[0], "Na terenu u grupi – ", 20, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0], "Excel zadatak svatko rješava sam, s osobnim podacima (Topcon "
         "totalna stanica, nivelir, GNSS prijamnik).", 20, T.TEXT_1)
    _animacije(s, [[oblici[2], oblici[3], oblici[4], oblici[5]]])


def _literatura(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Literatura", biljeske=(
        "Obvezna literatura je iz opisa predmeta. Tiberius i sur. je besplatni otvoreni udžbenik "
        "TU Delfta (CC BY-NC-SA), dobar za GNSS i referentne sustave."))
    _natuknice(_ph(s, 1), [
        "Rezo, M. (2014): Ravninska geodezija – zbirka zadataka. Geotehnički fakultet, Varaždin",
        "Rožić, N. (2007): Računska obrada geodetskih mjerenja. Geodetski fakultet, Zagreb",
    ], naslov="Obvezna")
    _natuknice(_ph(s, 2), [
        "Džapo, Ivković, Cetl: Izmjera zemljišta – interna skripta GEOF",
        "Macarol, S. (1977): Praktična geodezija",
        "Benčić, D. (1990): Geodetski instrumenti",
        "Tiberius i sur. (2022): Surveying and Mapping, TU Delft OPEN (besplatno)",
        "DGU: tehničke specifikacije i Zbirka kartografskih znakova",
    ], naslov="Dopunska")


# --- geodezija i povijest -------------------------------------------------------


def _geodezija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što je geodezija?", biljeske=(
        "Helmertova definicija (1880.) i danas vrijedi; izmjera zemljišta je njezina srž. "
        "Geomatika naglašava digitalno prikupljanje, obradu i upravljanje prostornim podacima."))
    o = _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, W - 2 * X0, 1.3, ime="Definicija",
               ispuna=T.TEXT_2)
    o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(o.text_frame.paragraphs[0], "„Geodezija je znanost o izmjeri i prikazivanju Zemljine "
         "površine.”", 26, T.BACKGROUND_1, b=True)
    odlomak = o.text_frame.add_paragraph()
    odlomak.alignment = PP_ALIGN.CENTER
    _run(odlomak, "F. R. Helmert, 1880.", 16, T.BACKGROUND_2)
    grane = [
        ("Viša geodezija", "oblik i polje sile teže Zemlje, referentni sustavi"),
        ("Satelitska geodezija", "GNSS, satelitske misije, CROPOS"),
        ("Izmjera zemljišta", "geodetska osnova, izmjera detalja, planovi"),
        ("Inženjerska geodezija", "iskolčenje, praćenje pomaka građevina"),
        ("Fotogrametrija i DI", "izmjera iz snimaka – UAV, aero, satelitski"),
        ("Kartografija i geoinformatika", "prikaz, baze i analiza prostornih podataka"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0 + 1.6, W - 2 * X0, 3.75),
                                                  grane, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Grana {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 boja_naslova=T.ACCENT_1 if i == 2 else T.TEXT_2)


def _povijest(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kratka povijest geodezije", biljeske=(
        "Eratosten je prvi izmjerio opseg Zemlje; Snellius uvodi triangulaciju; Newton predviđa "
        "spljoštenost, a Bošković mjeri luk meridijana Rim–Rimini. Metar je definiran iz duljine "
        "meridijana. GPS i CROPOS mijenjaju praksu izmjere."))
    dogadaji = [
        ("240. pr. Kr.", "Eratosten\nopseg Zemlje"),
        ("1615.", "Snellius\ntriangulacija"),
        ("1687.", "Newton\nspljoštena Zemlja"),
        ("1750.–1752.", "Bošković\nluk Rim–Rimini"),
        ("1795.", "metar iz duljine\nmeridijana"),
        ("1880.", "Helmert\ndefinicija geodezije"),
        ("1978.", "prvi GPS\nsatelit"),
        ("2008.", "CROPOS\nu Hrvatskoj"),
    ]
    y = Y0 + 2.6
    x0, x1 = X0 + 0.4, W - X0 - 0.4
    c.duzina(s, x0 - 0.3, y, x1 + 0.3, y, ime="Vremenska crta", boja=T.ACCENT_4, debljina=3,
             strelica=True)
    korak = (x1 - x0) / (len(dogadaji) - 1)
    for i, (god, opis) in enumerate(dogadaji):
        x = x0 + i * korak
        gore = i % 2 == 0
        c.marker(s, x, y, ime=f"Događaj {i + 1}", d=0.28,
                 boja=T.ACCENT_1 if i in (0, 7) else T.TEXT_2)
        c.duzina(s, x, y + (-0.18 if gore else 0.18), x, y + (-0.6 if gore else 0.6),
                 ime=f"Crtica {i + 1}", boja=T.ACCENT_4, debljina=1.25)
        y_god, y_opis = (y - 1.6, y - 0.98) if gore else (y + 0.88, y + 1.48)
        c.natpis(s, x, y_god, god, ime=f"Godina {i + 1}", sz=18, b=True,
                 boja=T.ACCENT_1 if i in (0, 7) else T.TEXT_2, w=1.9, h=0.4)
        c.natpis(s, x, y_opis, opis, ime=f"Opis {i + 1}", sz=15, w=1.9, h=0.7)


def _eratosten(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Eratosten: prva izmjera Zemlje", biljeske=(
        "Na ljetni solsticij u podne Sunce je u Sieni (Asuan) u zenitu – obasjava dno bunara. "
        "U Aleksandriji štap baca sjenu pod kutom 1/50 punog kruga (7,2°). Kut u središtu Zemlje "
        "jednak je kutu sjene (paralelne zrake). Udaljenost Siena–Aleksandrija 5000 stadija. "
        "Kut na crtežu je pretjeran radi jasnoće."))
    # Model: Zemlja polumjera 2 sa središtem u ishodištu; kut je pretjeran (25° umjesto 7,2°).
    pl = c.Platno(s, X0, Y0 + 0.2, 6.2, 5.2, -2.7, 2.7, -2.3, 3.3)
    R, kut = 2.0, 25.0
    zemlja = s.shapes.add_shape(MSO_SHAPE.OVAL, *[Inches(v) for v in (
        pl.inci(-R, R)[0], pl.inci(-R, R)[1], 2 * R * pl.mj, 2 * R * pl.mj)])
    zemlja.name = "Zemlja"
    zemlja.fill.solid()
    zemlja.fill.fore_color.theme_color = T.BACKGROUND_2
    zemlja.line.color.theme_color = T.TEXT_2
    zemlja.line.width = Pt(2)
    zemlja.shadow.inherit = False
    o = (0.0, 0.0)
    siena = c.polarno(o, 0, R)
    aleks = c.polarno(o, -kut, R)
    for i, t in enumerate((siena, aleks)):
        vrh = (t[0], 3.2)
        c.linija(pl, vrh, t, ime=f"Sunčeva zraka {i + 1}", boja=T.ACCENT_6, debljina=2.5,
                 strelica=True)
    c.linija(pl, o, siena, ime="Bunar u Sieni", boja=T.ACCENT_4, crtkano=True, debljina=1.5)
    c.linija(pl, o, c.polarno(o, -kut, R + 0.7), ime="Štap u Aleksandriji", boja=T.TEXT_2,
             debljina=2)
    c.luk(pl, o, 0.75, -kut, 0, ime="Kut u središtu", boja=T.ACCENT_1, debljina=2.5)
    c.luk(pl, aleks, 0.45, -kut, 0, ime="Kut sjene", boja=T.ACCENT_1, debljina=2.5)
    x, y = c.tocka_na_luku(pl, o, 1.15, -kut / 2)
    c.natpis(s, x, y, "7,2°", ime="Natpis kuta", sz=18, b=True, boja=T.ACCENT_1, w=0.7)
    x, y = c.tocka_na_luku(pl, aleks, 0.62, -kut - 25)
    c.natpis(s, x, y, "7,2°", ime="Natpis kuta sjene", sz=16, b=True, boja=T.ACCENT_1, w=0.7)
    for t, tekst, pomak in ((siena, "Siena", (0.6, 0.28)), (aleks, "Aleksandrija", (-1.0, 0.1))):
        c.tocka(pl, t, ime=f"Točka {tekst}", boja=T.ACCENT_1)
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=16, b=True, w=1.6)
    c.oznaka(pl, (1.3, 3.0), "Sunčeve zrake\n(paralelne)", ime="Natpis zraka", sz=14,
             boja=T.ACCENT_4, h=0.6, w=1.8, pomak=(0, 0))
    c.tocka(pl, o, ime="Središte Zemlje", boja=T.TEXT_2, d=0.12)
    x = X0 + 6.6
    c.formula(s, x, Y0 + 0.2, W - x - X0, 2.9, [
        "7,2° = 360° / 50",
        "O = 50 · 5000 = 250 000 stadija",
        "O ≈ 250 000 · 0,15 km ≈ 37 500 km",
        "R = O / 2π ≈ 6000 km",
    ], ime="Račun opsega", sz=21)
    _popis(s, x, Y0 + 3.35, W - x - X0, 2.0, [
        "Danas: R ≈ 6371 km, O ≈ 40 075 km",
        "Pogreška ≈ 6 % – prije 2200 godina",
        "Princip je i danas isti: kut + duljina → položaj",
    ], ime="Usporedba", sz=18)


def _hrvatska(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Izmjera na području Hrvatske", biljeske=(
        "Državne izmjere Habsburške Monarhije stvorile su prve katastarske i topografske karte. "
        "Od 2010. službeni su HTRS96/TM i HVRS71, a CROPOS od 2008. daje korekcije u realnom "
        "vremenu – osnova današnje izmjere i tehničkih specifikacija DGU."))
    izmjere = [
        ("18. st.", "Prva (jozefinska)", "vojna izmjera, geodetski stol – porezni katastar"),
        ("1806.–1869.", "Druga (franciskanska)", "karte 1 : 28 800, stabilni katastar"),
        ("1869.–1887.", "Treća državna", "cijeli hrvatski teritorij, specijalna karta 1 : 75 000"),
        ("1896.–1916.", "Četvrta (precizna)", "trig. i nivelmanska mreža, karte 1 : 25 000"),
        ("2008.", "CROPOS", "mreža referentnih GNSS stanica, cm u realnom vremenu"),
        ("2010.", "HTRS96/TM · HVRS71", "službeni koordinatni i visinski sustav RH"),
    ]
    for i, (okv, (god, naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                              0.25), izmjere, strict=True)):
        x, y, w, h = okv
        danas = i >= 4
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Izmjera {i + 1}", uvlaka=1.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=16, boja_naslova=T.ACCENT_1 if danas else T.TEXT_2)
        o = _okvir(s, x + 0.15, y, 1.7, h, ime=f"Razdoblje {i + 1}", sidro=MSO_ANCHOR.MIDDLE)
        _run(o.text_frame.paragraphs[0], god, 18, T.ACCENT_1 if danas else T.ACCENT_4, b=True)


# --- osnovni pojmovi ----------------------------------------------------------------


def _izmjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što je izmjera zemljišta?", biljeske=(
        "Izmjera je cijeli postupak: od mjerenja na terenu, preko obrade i kontrole, do "
        "prikaza u obliku plana, baze podataka ili geodetskog elaborata."))
    koraci = [
        ("Mjerenje", "kutovi, duljine, visinske razlike, GNSS opažanja"),
        ("Obrada", "računanje koordinata i visina, kontrola, izjednačenje"),
        ("Prikaz", "popis koordinata, plan, baza podataka, elaborat"),
    ]
    sirina = (W - 2 * X0 - 2 * 0.9) / 3
    oblici = []
    for i, (naslov, opis) in enumerate(koraci):
        x = X0 + i * (sirina + 0.9)
        oblici.append(_kartica(s, x, Y0 + 0.3, sirina, 2.0, naslov, opis, ime=f"Korak {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=18, ispuna=T.TEXT_2,
                               boja_naslova=T.BACKGROUND_1, boja_teksta=T.BACKGROUND_1))
        if i < 2:
            oblici.append(_strelica(s, x + sirina + 0.2, Y0 + 1.05, 0.5, 0.5,
                                    ime=f"Strelica {i + 1}"))
    _popis(s, X0, Y0 + 2.8, W - 2 * X0, 2.6, [
        "Rezultat izmjere: položaj (E, N) i visina (H) točaka u službenom sustavu",
        "Točke opisuju objekte: međe, zgrade, ceste, vodove, reljef",
        "Izmjera se ponavlja: nove tehnologije → točniji i potpuniji podaci",
    ], ime="Rezultat izmjere", sz=20, razmak=12)
    _animacije(s, [[oblici[1], oblici[2]], [oblici[3], oblici[4]]])


def _polozaj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Položaj točke: E, N i H", biljeske=(
        "Fizičku površinu Zemlje ne možemo izravno prikazati. Točke projiciramo okomito na "
        "referentnu plohu: položaj (E, N) određujemo u ravnini projekcije, a visinu H iznad "
        "plohe visinskog datuma. Na planu se mjeri horizontalna duljina d, a ne kosa d′."))
    pl = c.Platno(s, X0, Y0 + 0.1, 7.4, 5.1, 0, 10, -0.9, 6.2)
    teren = [(0, 2.2), (1.5, 2.8), (3.0, 3.2), (4.5, 4.4), (6.0, 4.9), (7.5, 4.3), (9.0, 4.7),
             (10, 4.5)]
    c.poligon(pl, teren + [(10, 0.6), (0, 0.6)], ime="Teren", zatvoreno=True,
              ispuna=T.BACKGROUND_2, boja=T.ACCENT_5, debljina=2.5)
    c.linija(pl, (0, 0.6), (10, 0.6), ime="Referentna ploha", boja=T.TEXT_2, debljina=3)
    c.oznaka(pl, (5.0, 0.6), "referentna ploha (H = 0)", ime="Natpis plohe", pomak=(0, 0.3),
             sz=14, boja=T.TEXT_2, w=3.0)
    a, b = (3.0, 3.2), (7.5, 4.3)
    c.linija(pl, a, b, ime="Kosa duljina", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, a, (7.5, 3.2), ime="Horizontalna duljina", boja=T.ACCENT_3, debljina=2,
             crtkano=True)
    c.linija(pl, (7.5, 3.2), b, ime="Visinska razlika", boja=T.ACCENT_6, debljina=2.5)
    for t, ime in ((a, "A"), (b, "B")):
        c.linija(pl, t, (t[0], 0.6), ime=f"Visina {ime}", boja=T.ACCENT_4, debljina=1.25,
                 crtkano=True)
        c.tocka(pl, t, ime=f"Točka {ime}", boja=T.ACCENT_1)
        c.oznaka(pl, t, ime, ime=f"Natpis {ime}", sz=20, b=True, pomak=(-0.25, -0.3), w=0.5)
        c.tocka(pl, (t[0], 0.6), ime=f"Projekcija {ime}", boja=T.TEXT_2, d=0.12)
        c.oznaka(pl, (t[0], 1.9), f"H{ime}", ime=f"Natpis H{ime}", sz=18, i=True,
                 pomak=(0.35, 0), w=0.6, font=c.FONT_FORMULE)
    c.oznaka(pl, (5.25, 3.75), "d′", ime="Natpis d′", pomak=(-0.1, -0.3), sz=20, i=True,
             boja=T.ACCENT_1, w=0.6, font=c.FONT_FORMULE)
    c.oznaka(pl, (5.25, 3.2), "d", ime="Natpis d", pomak=(0, 0.25), sz=20, i=True,
             boja=T.ACCENT_3, w=0.6, font=c.FONT_FORMULE)
    c.oznaka(pl, (7.5, 3.75), "Δh", ime="Natpis Δh", pomak=(0.35, 0), sz=20, i=True,
             boja=T.ACCENT_6, w=0.7, font=c.FONT_FORMULE)
    x = X0 + 7.9
    _kartica(s, x, Y0 + 0.1, W - x - X0, 1.5, "Položaj (E, N)",
             "u ravnini projekcije HTRS96/TM", ime="Položaj", sidro=MSO_ANCHOR.MIDDLE, sz=16)
    _kartica(s, x, Y0 + 1.8, W - x - X0, 1.5, "Visina H",
             "iznad plohe visinskog datuma HVRS71", ime="Visina", sidro=MSO_ANCHOR.MIDDLE, sz=16)
    c.formula(s, x, Y0 + 3.5, W - x - X0, 1.8, ["d = d′ · sin z", "Δh = d′ · cos z",
                                                  "Hʙ = Hᴀ + Δh"], ime="Veze", sz=22)


def _velicine(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Osnovne mjerne veličine", biljeske=(
        "Lijevo: vertikalna ravnina – zenitni kut z mjeri se od zenita, vertikalni kut α od "
        "horizonta (z + α = 90°). Desno: horizontalna ravnina – horizontalni kut β je razlika "
        "dvaju pravaca; smjerni kut ν mjeri se od sjevera u smjeru kazaljke na satu."))
    lw = (W - 2 * X0 - 0.5) / 2
    # Vertikalna ravnina.
    pl = c.Platno(s, X0, Y0 + 0.5, lw, 3.95, -0.6, 6.4, -0.7, 4.6)
    st, cilj = (0.0, 0.0), (5.2, 3.0)
    c.linija(pl, st, (6.2, 0), ime="Horizont", boja=T.ACCENT_4, crtkano=True, debljina=1.5)
    c.linija(pl, st, (0, 4.4), ime="Zenit", boja=T.ACCENT_4, crtkano=True, debljina=1.5,
             strelica=True)
    c.linija(pl, st, cilj, ime="Vizura", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, cilj, (5.2, 0), ime="Okomica", boja=T.ACCENT_6, debljina=2)
    vizura = c.smjerni_kut(st, cilj)
    c.luk(pl, st, 1.1, 0, vizura, ime="Zenitni kut", boja=T.ACCENT_3, debljina=2.5)
    c.luk(pl, st, 1.7, vizura, 90, ime="Vertikalni kut", boja=T.ACCENT_5, debljina=2.5)
    x, y = c.tocka_na_luku(pl, st, 1.4, vizura / 2)
    c.natpis(s, x, y, "z", ime="Natpis z", sz=20, i=True, boja=T.ACCENT_3, w=0.4,
             font=c.FONT_FORMULE)
    x, y = c.tocka_na_luku(pl, st, 2.0, (vizura + 90) / 2)
    c.natpis(s, x, y, "α", ime="Natpis α", sz=20, i=True, boja=T.ACCENT_5, w=0.4,
             font=c.FONT_FORMULE)
    c.oznaka(pl, (2.6, 1.5), "d′", ime="Natpis d′", pomak=(-0.2, -0.3), sz=20, i=True,
             boja=T.ACCENT_1, w=0.5, font=c.FONT_FORMULE)
    c.oznaka(pl, (2.6, 0), "d", ime="Natpis d", pomak=(0, 0.25), sz=20, i=True, w=0.5,
             font=c.FONT_FORMULE)
    c.oznaka(pl, (5.2, 1.5), "Δh′", ime="Natpis Δh′", pomak=(0.4, 0), sz=20, i=True,
             boja=T.ACCENT_6, w=0.7, font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište V", vrsta="trokut", boja=T.TEXT_2, d=0.24)
    c.tocka(pl, cilj, ime="Vizurna točka V", boja=T.ACCENT_1)
    c.natpis(s, X0 + lw / 2, Y0 + 0.15, "Vertikalna ravnina", ime="Naslov lijevo", sz=18, b=True,
             boja=T.TEXT_2, w=lw)
    # Horizontalna ravnina.
    x0 = X0 + lw + 0.5
    pl = c.Platno(s, x0, Y0 + 0.5, lw, 3.95, -3.3, 3.8, -1.0, 4.2)
    st = (0.0, 0.0)
    t1, t2 = c.polarno(st, 35, 3.5), c.polarno(st, 100, 3.3)
    c.os_sjevera(pl, st, 3.0, ime="Sjever", tekst="+N")
    for i, t in enumerate((t1, t2)):
        c.linija(pl, st, t, ime=f"Pravac {i + 1}", boja=T.TEXT_2, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {i + 1}", boja=T.ACCENT_1)
        c.oznaka(pl, t, str(i + 1), ime=f"Natpis točke {i + 1}", pomak=(0.25, -0.25), sz=18,
                 b=True, w=0.4)
    c.luk(pl, st, 0.9, 0, 35, ime="Smjerni kut", boja=T.ACCENT_3, debljina=2.5, strelica=True)
    c.luk(pl, st, 1.6, 35, 100, ime="Horizontalni kut", boja=T.ACCENT_1, debljina=2.5)
    x, y = c.tocka_na_luku(pl, st, 1.2, 17)
    c.natpis(s, x, y, "ν₁", ime="Natpis ν", sz=20, i=True, boja=T.ACCENT_3, w=0.5,
             font=c.FONT_FORMULE)
    x, y = c.tocka_na_luku(pl, st, 1.95, 68)
    c.natpis(s, x, y, "β", ime="Natpis β", sz=20, i=True, boja=T.ACCENT_1, w=0.4,
             font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište H", vrsta="trokut", boja=T.TEXT_2, d=0.24)
    c.oznaka(pl, st, "S", ime="Natpis S", pomak=(-0.3, 0.2), sz=18, b=True, w=0.4)
    c.natpis(s, x0 + lw / 2, Y0 + 0.15, "Horizontalna ravnina", ime="Naslov desno", sz=18,
             b=True, boja=T.TEXT_2, w=lw)
    c.formula(s, X0, Y1 - 0.68, W - 2 * X0, 0.64,
              ["z + α = 90°        d = d′ · sin z        β = ν₂ − ν₁"], ime="Veze veličina",
              sz=22, poravnanje=PP_ALIGN.CENTER)


def _sustavi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Geodetski i matematički koordinatni sustav", biljeske=(
        "Najčešći izvor pogrešaka na početku: u geodeziji je os x (N) prema sjeveru, a os y (E) "
        "prema istoku, kutovi rastu u smjeru kazaljke na satu, a kvadranti se broje u istom "
        "smjeru. U HTRS96/TM pišemo E, N (E ↔ y, N ↔ x). Zato su u geodetskim formulama sin i "
        "cos zamijenjeni u odnosu na matematičke: Δy = d·sin ν, Δx = d·cos ν."))
    lw = (W - 2 * X0 - 0.6) / 2
    for k, (naslov, geo) in enumerate((("Matematički", False), ("Geodetski", True))):
        x0 = X0 + k * (lw + 0.6)
        c.natpis(s, x0 + lw / 2, Y0 + 0.1, naslov, ime=f"Naslov {naslov}", sz=20, b=True,
                 boja=T.ACCENT_1 if geo else T.TEXT_2, w=lw)
        pl = c.Platno(s, x0, Y0 + 0.45, lw, 3.6, -2.4, 2.4, -2.1, 2.3)
        o = (0.0, 0.0)
        c.linija(pl, (-2.2, 0), (2.2, 0), ime=f"Os vodoravna {k}", boja=T.TEXT_2, debljina=2,
                 strelica=True)
        c.linija(pl, (0, -1.9), (0, 2.1), ime=f"Os okomita {k}", boja=T.TEXT_2, debljina=2,
                 strelica=True)
        c.oznaka(pl, (2.2, 0), "+y (E)" if geo else "+x", ime=f"Natpis vodoravne {k}",
                 pomak=(0.0, 0.3), sz=16, b=True, w=1.0)
        c.oznaka(pl, (0, 2.1), "+x (N)" if geo else "+y", ime=f"Natpis okomite {k}",
                 pomak=(0.6, 0.0), sz=16, b=True, w=1.0)
        t = c.polarno(o, 55 if geo else 90 - 35, 1.9)
        c.linija(pl, o, t, ime=f"Pravac {k}", boja=T.ACCENT_1, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {k}", boja=T.ACCENT_1)
        if geo:
            c.luk(pl, o, 0.8, 0, 55, ime="Kut geodetski", boja=T.ACCENT_3, debljina=2.5,
                  strelica=True)
            xn, yn = c.tocka_na_luku(pl, o, 1.1, 27)
            c.natpis(s, xn, yn, "ν", ime="Natpis ν", sz=20, i=True, boja=T.ACCENT_3, w=0.4,
                     font=c.FONT_FORMULE)
            kvadranti = ["I", "II", "III", "IV"]
            polozaji = [(1.2, 1.3), (1.2, -1.3), (-1.2, -1.3), (-1.2, 1.3)]
        else:
            c.luk(pl, o, 0.8, 90 - 35, 90, ime="Kut matematički", boja=T.ACCENT_3, debljina=2.5)
            xn, yn = c.tocka_na_luku(pl, o, 1.1, 72)
            c.natpis(s, xn, yn, "φ", ime="Natpis φ", sz=20, i=True, boja=T.ACCENT_3, w=0.4,
                     font=c.FONT_FORMULE)
            kvadranti = ["I", "II", "III", "IV"]
            polozaji = [(1.2, 1.3), (-1.2, 1.3), (-1.2, -1.3), (1.2, -1.3)]
        for kv, poz in zip(kvadranti, polozaji, strict=True):
            c.oznaka(pl, poz, kv, ime=f"Kvadrant {kv} {k}", pomak=(0, 0), sz=20, b=True,
                     boja=T.ACCENT_4, w=0.6)
        c.formula(s, x0, Y0 + 4.1, lw, 0.75,
                  ["Δy = d · sin ν      Δx = d · cos ν"] if geo else
                  ["Δx = d · cos φ      Δy = d · sin φ"], ime=f"Formule {naslov}", sz=22,
                  poravnanje=PP_ALIGN.CENTER,
                  boja=T.ACCENT_1 if geo else T.TEXT_2)
    o = _okvir(s, X0, Y1 - 0.42, W - 2 * X0, 0.42, ime="Pravilo")
    o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(o.text_frame.paragraphs[0], "Geodetski: kut od sjevera, u smjeru kazaljke na satu, "
         "kvadranti I → IV također u smjeru kazaljke", 18, T.TEXT_2, b=True)


# --- principi ------------------------------------------------------------------------


def _iz_velikog(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Princip 1: iz velikog u malo", biljeske=(
        "Najprije se određuju malobrojne točke najveće točnosti na velikom području, zatim se "
        "mreža progušćuje do točaka s kojih se snima detalj. Tako se pogreške ne gomilaju, a "
        "sve je u istom koordinatnom sustavu. CROPOS je danas vrh te piramide."))
    razine = [
        ("Osnovna mreža", "CROPOS stanice, GNSS točke · desetci km"),
        ("Dopunska (popunjavajuća) mreža", "trigonometrijske i GNSS točke · km"),
        ("Pomoćne točke", "poligonske točke · 100–250 m · IV. razred točnosti"),
        ("Detaljne točke", "međe, zgrade, vodovi, reljef"),
    ]
    sirina_max = 7.0
    vis = 1.05
    oblici = []
    for i, (naslov, opis) in enumerate(razine):
        w = sirina_max - i * 1.3
        x = X0 + (sirina_max - w) / 2
        y = Y0 + 0.2 + i * (vis + 0.15)
        o = _kartica(s, x, y, w, vis, naslov, opis, ime=f"Razina {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=15, ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                     boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                     boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        oblici.append(o)
    xs = X0 + sirina_max + 0.3
    c.duzina(s, xs, Y0 + 0.3, xs, Y0 + 4.85, ime="Strelica točnosti", boja=T.ACCENT_1,
             debljina=3, strelica=True)
    c.natpis(s, xs + 1.15, Y0 + 2.6, "progušćivanje", ime="Natpis progušćivanja", sz=16,
             boja=T.ACCENT_1, b=True, w=2.0, poravnanje=PP_ALIGN.LEFT)
    x = xs + 2.1
    _popis(s, x, Y0 + 0.2, W - x - X0, 4.9, [
        "Svaka razina oslanja se na višu",
        "Pogreške se ne prenose nekontrolirano",
        "Svi rezultati u istom sustavu (HTRS96/TM)",
    ], ime="Zašto", sz=20, razmak=18)
    _animacije(s, [[o] for o in oblici[1:]])


def _kontrola(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Princip 2: svako mjerenje mora imati kontrolu", biljeske=(
        "U trokutu su dovoljna dva kuta; treći je prekobrojan i služi za kontrolu. Razlika "
        "teorijske vrijednosti i izmjerenog zbroja (TREBA − IMA) je nesuglasica f. Ako je "
        "unutar dopuštenog odstupanja, raspoređujemo je popravkama – to radimo na vježbi 1."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.6, 5.2, -0.5, 6.5, -0.6, 5.0)
    a, b, cc = (0.0, 0.0), (6.0, 0.0), (2.4, 4.3)
    c.poligon(pl, [a, b, cc], ime="Trokut", zatvoreno=True, ispuna=T.BACKGROUND_2, boja=T.TEXT_2,
              debljina=2.5)
    for t, ime, kut, pomak, od, do in (
            (a, "A", "α", (-0.3, 0.25), c.smjerni_kut(a, cc), 90),
            (b, "B", "β", (0.3, 0.25), 270, c.smjerni_kut(b, cc)),
            (cc, "C", "γ", (0, -0.3), c.smjerni_kut(cc, b), c.smjerni_kut(cc, a))):
        c.tocka(pl, t, ime=f"Vrh {ime}", vrsta="trokut", boja=T.TEXT_2, d=0.24)
        c.oznaka(pl, t, ime, ime=f"Natpis {ime}", pomak=pomak, sz=20, b=True, w=0.4)
        c.luk(pl, t, 0.55, od, do, ime=f"Kut {kut}", boja=T.ACCENT_1, debljina=2)
        x, y = c.tocka_na_luku(pl, t, 0.8, od + ((do - od) % 360) / 2)
        c.natpis(s, x, y, kut, ime=f"Natpis {kut}", sz=20, i=True, boja=T.ACCENT_1, w=0.4,
                 font=c.FONT_FORMULE)
    x = X0 + 6.0
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Kut", "Izmjereno", "Popravka", "Izjednačeno"],
        ["α", "52° 12′ 16″", "−12″", "52° 12′ 04″"],
        ["β", "64° 48′ 58″", "−12″", "64° 48′ 46″"],
        ["γ", "62° 59′ 22″", "−12″", "62° 59′ 10″"],
        ["Σ", "180° 00′ 36″", "−36″", "180° 00′ 00″"],
    ], ime="Primjer nesuglasice", sz=17, istaknuti=(4,),
        sirine=[0.9, 2.0, 1.45, 2.0])
    c.formula(s, x, Y0 + 2.45, W - x - X0, 1.5, [
        "f = TREBA − IMA = 180° − Σβ = −36″",
        "v = f / n = −36″ / 3 = −12″",
    ], ime="Nesuglasica", sz=22)
    o = _okvir(s, x, Y0 + 4.15, W - x - X0, 1.2, ime="Pravilo kontrole")
    _run(o.text_frame.paragraphs[0], "Mjeri više nego što je nužno. ", 20, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0], "Nesuglasica se raspoređuje samo ako je |f| ≤ dopušteno "
         "odstupanje – inače se mjeri ponovno.", 18, T.TEXT_1)


def _tocnost(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Princip 3: točnost primjerena svrsi", biljeske=(
        "Grafička točnost plana je oko 0,2 mm u mjerilu plana. Mjeriti puno točnije od svrhe je "
        "neekonomično, a manje točno – neupotrebljivo. Tehničke specifikacije DGU propisuju "
        "uvjete točnosti (npr. IV. razred za pomoćne točke)."))
    c.tablica(s, X0, Y0 + 0.1, 6.0, [
        ["Mjerilo plana", "0,2 mm na planu ="],
        ["1 : 500", "0,10 m"],
        ["1 : 1000", "0,20 m"],
        ["1 : 2880", "0,58 m"],
        ["1 : 5000", "1,00 m"],
    ], ime="Grafička točnost", sz=20, visina_retka=0.62, sirine=[3.0, 3.0])
    c.formula(s, X0, Y0 + 3.5, 6.0, 0.9, ["Δ = 0,2 mm · M"], ime="Formula točnosti", sz=24,
              poravnanje=PP_ALIGN.CENTER)
    x = X0 + 6.6
    kartice = [
        ("Katastar", "međe i zgrade – cm razina, propisano Pravilnikom o geodetskim elaboratima"),
        ("Topografija", "reljef i objekti za projektiranje – ovisno o mjerilu"),
        ("Inženjerski radovi", "iskolčenje i pomaci građevina – mm razina"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 1, x, Y0 + 0.1, W - x - X0, 4.3),
                                                  kartice, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Svrha {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16)
    o = _okvir(s, X0, Y1 - 0.6, W - 2 * X0, 0.6, ime="Zaključak točnosti")
    o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(o.text_frame.paragraphs[0], "Točnost odabiremo prema svrsi i propisu – ne „što točnije "
         "to bolje”.", 20, T.ACCENT_1, b=True)


def _metode(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Metode izmjere danas", biljeske=(
        "Pregled – svaka metoda ima svoje predavanje. Na vježbama radimo terestričke metode i "
        "RTK; skeniranje i UAV vidjet ćemo na demonstraciji (14. tjedan)."))
    metode = [
        ("Terestričke", "totalna stanica, nivelir\npolarna i ortogonalna metoda, nivelman",
         "5.–12. tj."),
        ("Satelitske (GNSS)", "RTK i CROPOS (VPPS, GPPS)\nstatička metoda", "13. tj."),
        ("Fotogrametrija", "UAV (dron), aerosnimanje\nortofoto, stereoizmjera", "14. tj."),
        ("Lasersko skeniranje", "terestričko (TLS), mobilno/SLAM\nzračno (ALS) – oblak točaka",
         "14. tj."),
    ]
    for i, (okv, (naslov, opis, tj)) in enumerate(zip(_mreza(4, 4, X0, Y0 + 0.2, W - 2 * X0, 2.7),
                                                      metode, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Metoda {i + 1}", sz=16)
        o = _okvir(s, x + 0.18, y + h - 0.55, w - 0.36, 0.45, ime=f"Tjedan metode {i + 1}")
        _run(o.text_frame.paragraphs[0], tj, 16, T.ACCENT_1, b=True)
    _popis(s, X0, Y0 + 3.2, W - 2 * X0, 2.0, [
        "Izbor metode: tražena točnost, teren (vidljivost neba, zapreke), opseg posla, propisi",
        "Kombinacija je pravilo: GNSS za osnovu na otvorenom, totalna stanica uz zgrade i "
        "pod krošnjama",
        "Rezultat je uvijek isti: koordinate E, N i visina H u službenom sustavu",
    ], ime="Izbor metode", sz=20, razmak=12)


def _tijek(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tijek geodetskog posla", biljeske=(
        "Ovaj redoslijed pratimo i na vježbama: od rekognosciranja poligona do popisa "
        "koordinata i skice izmjere prema DGU predlošcima."))
    koraci = [
        ("Zadatak i podloge", "svrha, katastarski plan, postojeće točke"),
        ("Rekognosciranje", "obilazak terena, izbor točaka"),
        ("Stabilizacija", "označavanje točaka, položajni opis"),
        ("Mjerenje", "osnova, zatim detalj"),
        ("Obrada i kontrola", "koordinate, nesuglasice, tolerancije"),
        ("Elaborat / plan", "popis koordinata, skica izmjere"),
    ]
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0 + 0.2, W - 2 * X0,
                                                         Y1 - Y0 - 0.4, 0.45), koraci,
                                                  strict=True)):
        x, y, w, h = okv
        o = _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.85,
                     sidro=MSO_ANCHOR.MIDDLE, sz=17)
        k = _krug(s, x + 0.2, y + h / 2 - 0.33, 0.66, str(i + 1), ime=f"Broj koraka {i + 1}")
        oblici.append([o, k])
    _animacije(s, oblici[3:])


def _propisi(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Izmjera je propisana", biljeske=(
        "Detaljno u 15. tjednu. Već od prve vježbe radimo u skladu s tehničkim specifikacijama "
        "DGU: službeni sustavi, uvjeti mjerenja i predlošci priloga."))
    _natuknice(_ph(s, 1), [
        "Zakon o državnoj izmjeri i katastru nekretnina",
        "Pravilnik o načinu izvođenja osnovnih geodetskih radova",
        "Pravilnik o geodetskim elaboratima",
        "Geodetske poslove obavljaju ovlašteni inženjeri geodezije (HKOIG)",
    ], naslov="Zakon i pravilnici")
    _natuknice(_ph(s, 2), [
        "TS za određivanje koordinata (CROPOS, terestrička mjerenja)",
        "TS za geodetske elaborate (predlošci priloga)",
        "TS za DKP i DGE",
        "Zbirka kartografskih znakova (blokovi DGU)",
    ], naslov="Državna geodetska uprava (DGU)")


def _jedinice(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kutne jedinice", biljeske=(
        "U Hrvatskoj se koristi seksagezimalna podjela (° ′ ″). Gon (grad) se nalazi na nekim "
        "instrumentima. Excel i kalkulatori u trigonometrijskim funkcijama traže radijane – "
        "najčešća pogreška na vježbi 1."))
    c.tablica(s, X0, Y0 + 0.1, 7.0, [
        ["Podjela", "Puni krug", "Manje jedinice"],
        ["Seksagezimalna (°)", "360°", "1° = 60′ = 3600″"],
        ["Centezimalna (gon)", "400 gon", "1 gon = 100ᶜ = 10 000ᶜᶜ"],
        ["Radijan (rad)", "2π rad", "1 rad = ρ° = 57,2958°"],
    ], ime="Kutne jedinice", sz=18, visina_retka=0.62, sirine=[2.6, 1.6, 2.8])
    c.formula(s, X0, Y0 + 2.9, 7.0, 2.45, [
        "α° = D + M/60 + S/3600",
        "α rad = α° · π / 180°",
        "ρ″ = 206 265″   (1 rad u sekundama)",
        "52° 12′ 16″ = 52,204 44° = 0,911 14 rad",
    ], ime="Pretvorbe", sz=21)
    x = X0 + 7.5
    _kartica(s, x, Y0 + 0.1, W - x - X0, 2.3, "U Excelu",
             "=RADIANS(D+M/60+S/3600)\n=SIN(RADIANS(…))\n=DEGREES(ASIN(…))", ime="Excel",
             sz=17)
    for odlomak in list(s.shapes[-1].text_frame.paragraphs)[1:]:
        for run in odlomak.runs:
            run.font.name = "Consolas"
    _kartica(s, x, Y0 + 2.6, W - x - X0, 2.75, "Pazi!",
             "Trigonometrijske funkcije računaju u radijanima.\nKutove zbrajaj u decimalnim "
             "stupnjevima, a tek rezultat pretvori u ° ′ ″.", ime="Upozorenje", sz=17,
             boja_naslova=T.ACCENT_1)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske=(
        "Ovi pojmovi su dio kataloga pitanja za kolokvij 1."))
    pojmovi = [
        ("Geodezija", "znanost o izmjeri i prikazivanju Zemljine površine"),
        ("Izmjera zemljišta", "mjerenje → obrada → prikaz"),
        ("E, N, H", "položaj u HTRS96/TM, visina u HVRS71"),
        ("Mjerne veličine", "β, z, d′, d, Δh"),
        ("Iz velikog u malo", "osnova prije detalja"),
        ("Kontrola", "prekobrojna mjerenja, nesuglasica f"),
        ("Točnost", "primjerena svrsi, Δ = 0,2 mm · M"),
        ("Smjerni kut", "od sjevera, u smjeru kazaljke"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "1. predavanje")
    z.naslovni_predavanja(prs, 1, NASLOV, (
        "Uvodno predavanje: organizacija kolegija, što je geodezija i izmjera, osnovni pojmovi, "
        "principi izmjere i kutne jedinice (priprema za vježbu 1)."))
    _ishodi(prs, W)
    _program(prs, W)
    _vrednovanje(prs, W)
    _vjezbe(prs, W)
    _literatura(prs, W)
    z.odjeljak(prs, "Geodezija i izmjera", "Definicija, grane i kratka povijest")
    _geodezija(prs, W)
    _povijest(prs, W)
    _eratosten(prs, W)
    _hrvatska(prs, W)
    z.odjeljak(prs, "Osnovni pojmovi i principi", "Položaj točke, mjerne veličine, principi izmjere")
    _izmjera(prs, W)
    _polozaj(prs, W)
    _velicine(prs, W)
    _sustavi(prs, W)
    _iz_velikog(prs, W)
    _kontrola(prs, W)
    _tocnost(prs, W)
    _metode(prs, W)
    _tijek(prs, W)
    _propisi(prs, W)
    _jedinice(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

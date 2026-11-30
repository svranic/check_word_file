"""5. predavanje: totalna stanica – građa, osi i uvjeti, dva položaja durbina, zenitni kut,
postavljanje instrumenta, pogreške centriranja, robotske stanice i ispitivanje.

Polazi od PREDAVANJE_6.pdf (uvjeti teodolita, pogreške mjerenja kutova, utjecaj
centriranja) i obrazaca iz Primjer_PV.pdf (dvostruka kolimacijska pogreška 2c).
Brojevi u primjerima računaju se u kodu.
"""


from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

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
    _strelica,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Totalna stanica"

# Primjer iz trigonometrijskog obrasca br. 1 (Primjer_PV.pdf): vizura P1→P2 i P1→P6.
GIRUS = (("P2", g.iz_dms(0, 0, 1), g.iz_dms(180, 0, 12)),
         ("P6", g.iz_dms(2, 43, 19), g.iz_dms(182, 43, 27)))
KL, KD = g.iz_dms(87, 15, 20), g.iz_dms(272, 44, 52)


def _razvoj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Od teodolita do totalne stanice", biljeske=(
        "Teodolit mjeri horizontalne i vertikalne kutove. Totalna stanica dodaje elektronički "
        "daljinomjer i računalo s pohranom podataka. Robotske stanice same traže i prate "
        "prizmu, pa mjeri jedan opažač; skenirajuće dodaju oblak točaka."))
    faze = [
        ("Optički teodolit", "kutovi, ručno očitanje\nzapisnik na papiru"),
        ("Elektronički teodolit", "kodirani krug, zaslon\nelektroničko očitanje"),
        ("Totalna stanica", "teodolit + EDM + računalo\nkodovi, pohrana, programi"),
        ("Robotska stanica", "motori, ATR, praćenje prizme\njedan opažač"),
        ("Skenirajuća stanica", "+ oblak točaka\nspoj s TLS-om"),
    ]
    sirina = (W - 2 * X0 - 4 * 0.35) / 5
    oblici = []
    for i, (naslov, opis) in enumerate(faze):
        x = X0 + i * (sirina + 0.35)
        danas = i >= 2
        o = _kartica(s, x, Y0 + 0.3, sirina, 2.4, naslov, opis, ime=f"Faza {i + 1}",
                     sidro=MSO_ANCHOR.MIDDLE, sz=15, ispuna=T.TEXT_2 if danas else T.BACKGROUND_2,
                     boja_naslova=T.BACKGROUND_1 if danas else T.TEXT_2,
                     boja_teksta=T.BACKGROUND_1 if danas else T.TEXT_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        oblici.append(o)
        if i < 4:
            _strelica(s, x + sirina + 0.04, Y0 + 1.3, 0.27, 0.36, ime=f"Strelica {i + 1}")
    _popis(s, X0, Y0 + 3.2, W - 2 * X0, 2.1, [
        "Na vježbama: Topcon totalne stanice (kutovi, duljine, kodovi, pohrana mjerenja)",
        "Geometrijski principi su isti kao kod teodolita – osi i uvjeti vrijede i danas",
        "Obrada: od zapisnika (CSV iz instrumenta) do koordinata u Excelu",
    ], ime="Napomene", sz=19, razmak=10)


def _instrument(pl):
    """Bočni pogled na totalnu stanicu (shema): podnožje, alhidada, durbin, krugovi."""
    s = pl.slajd
    dijelovi = [
        ("Tronožac (stativ)", [(-1.6, -3.2), (-0.5, 0.0), (0.5, 0.0), (1.6, -3.2), (1.3, -3.2),
                               (0.3, -0.2), (-0.3, -0.2), (-1.3, -3.2)], T.ACCENT_4),
        ("Podnožje", [(-1.3, 0.0), (1.3, 0.0), (1.1, 0.5), (-1.1, 0.5)], T.TEXT_2),
        ("Alhidada", [(-1.2, 0.5), (1.2, 0.5), (1.2, 0.9), (0.45, 0.9), (0.45, 3.2),
                      (-0.45, 3.2), (-0.45, 0.9), (-1.2, 0.9)], T.ACCENT_3),
    ]
    for ime, tocke, boja in dijelovi:
        oblik = c.poligon(pl, tocke, ime=ime, zatvoreno=True, ispuna=boja, boja=T.TEXT_2,
                          debljina=1.25)
        if boja == T.ACCENT_3:
            oblik.fill.fore_color.brightness = 0.55
    durbin = c.poligon(pl, [(-1.5, 2.25), (1.9, 2.45), (1.9, 2.95), (-1.5, 3.15)], ime="Durbin",
                       zatvoreno=True, ispuna=T.TEXT_2, boja=T.TEXT_2, debljina=1.25)
    durbin.fill.fore_color.brightness = 0.25
    cx, cy = pl.inci(0, 2.7)
    r = 0.62 * pl.mj
    krug = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r),
                              Inches(2 * r))
    krug.name = "Vertikalni krug"
    krug.fill.background()
    krug.line.color.theme_color = T.ACCENT_6
    krug.line.width = Pt(3)
    hx, hy = pl.inci(0, 0.25)
    hz = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(hx - 1.15 * pl.mj), Inches(hy - 0.12 * pl.mj),
                            Inches(2.3 * pl.mj), Inches(0.24 * pl.mj))
    hz.name = "Horizontalni krug"
    hz.fill.background()
    hz.line.color.theme_color = T.ACCENT_6
    hz.line.width = Pt(3)
    c.marker(s, cx, cy, ime="Nagibna os", d=0.18, boja=T.ACCENT_1)
    c.poligon(pl, [(-0.9, 0.95), (-0.3, 0.95), (-0.3, 1.15), (-0.9, 1.15)], ime="Libela",
              zatvoreno=True, ispuna=T.ACCENT_5, boja=T.TEXT_2, debljina=1)


def _gradja(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Građa totalne stanice", biljeske=(
        "Shema u bočnom pogledu. Alhidada se okreće oko vertikalne osi i nosi durbin, koji se "
        "okreće oko nagibne osi. Horizontalni krug mjeri pravce, vertikalni zenitne kutove. "
        "Podnožje s vijcima za horizontiranje i viskom spaja instrument sa stativom."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.6, 5.2, -2.6, 3.6, -3.3, 3.5)
    _instrument(pl)
    oznake = [
        ((1.9, 2.7), "durbin (objektiv)", (1.2, -0.6)),
        ((0.62, 2.7), "vertikalni krug", (1.35, 0.25)),
        ((0.45, 1.6), "alhidada", (1.3, 0.1)),
        ((-0.6, 1.05), "alhidadna libela", (-1.45, -0.55)),
        ((1.15, 0.25), "horizontalni krug", (1.3, 0.35)),
        ((1.2, 0.0), "podnožje s vijcima", (1.35, 0.75)),
        ((-0.9, -1.6), "stativ", (-0.9, 0.0)),
    ]
    for i, (t, tekst, (dx, dy)) in enumerate(oznake):
        x, y = pl.inci(*t)
        c.duzina(s, x, y, x + dx * 0.8, y + dy * 0.8, ime=f"Pokazivač {i + 1}", boja=T.ACCENT_4,
                 debljina=1)
        c.natpis(s, x + dx, y + dy, tekst, ime=f"Oznaka {tekst}", sz=14, b=True, w=1.9,
                 boja=T.TEXT_2)
    x = X0 + 7.6
    _popis(s, x, Y0 + 0.1, W - x - X0, 5.2, [
        "Durbin: povećanje 30×, nitni križ, fokusiranje",
        "Krugovi: elektroničko očitanje (kodirani krug)",
        "Kompenzator: mjeri nagib osi i popravlja očitanja",
        "Visak: optički ili laserski – centriranje",
        "EDM u durbinu: duljina na prizmu ili bez prizme",
        "Zaslon i memorija: kodovi, programi, CSV",
    ], ime="Dijelovi", sz=17, razmak=8)


def _osi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Osi instrumenta i uvjeti", biljeske=(
        "Četiri osi: vertikalna (glavna) VV, horizontalna (nagibna) HH – na shemi okomita na "
        "ravninu slajda, kolimacijska (vizurna) KK i os alhidadne libele LL. Uvjeti iz PREDAVANJA "
        "6: LL ⊥ VV, KK ⊥ HH, HH ⊥ VV. Kad nisu ispunjeni, nastaju sustavne pogreške."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.4, 5.2, -2.6, 3.6, -3.3, 3.5)
    _instrument(pl)
    c.linija(pl, (0, -3.2), (0, 3.45), ime="Os VV", boja=T.ACCENT_1, debljina=2.5, crtkano=True)
    c.linija(pl, (-2.4, 2.7), (3.4, 2.7), ime="Os KK", boja=T.ACCENT_5, debljina=2.5,
             crtkano=True)
    c.linija(pl, (-1.6, 1.05), (1.6, 1.05), ime="Os LL", boja=T.ACCENT_6, debljina=2.5,
             crtkano=True)
    for t, tekst, boja, pomak in (((0, 3.45), "VV", T.ACCENT_1, (0.45, 0.05)),
                                  ((3.4, 2.7), "KK", T.ACCENT_5, (0, -0.28)),
                                  ((1.6, 1.05), "LL", T.ACCENT_6, (0.3, 0)),
                                  ((0, 2.7), "HH ⊙", T.ACCENT_1, (-0.95, 0.0))):
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=17, b=True, boja=boja,
                 w=0.9)
    x = X0 + 6.0
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Uvjet", "Ako nije ispunjen", "Uklanjanje"],
        ["LL ⊥ VV", "VV nije vertikalna", "pažljivo horizontiranje, kompenzator"],
        ["KK ⊥ HH", "kolimacijska pogreška c", "sredina I. i II. položaja"],
        ["HH ⊥ VV", "nagib nagibne osi", "sredina I. i II. položaja"],
        ["V krug", "indeksna pogreška i", "sredina I. i II. položaja"],
    ], ime="Uvjeti", sz=16, visina_retka=0.72, sirine=[1.4, 2.7, W - x - X0 - 4.1])
    o = _okvir(s, x, Y0 + 3.8, W - x - X0, 1.4, ime="Pozor")
    _run(o.text_frame.paragraphs[0], "Pozor: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "nagib vertikalne osi ne uklanjaju dva položaja durbina – "
         "instrument mora biti dobro horizontiran.", 18, T.TEXT_1)


def _dva_polozaja(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Dva položaja durbina i 2c", biljeske=(
        "U II. položaju durbin je prebačen kroz zenit i alhidada okrenuta za 180°. Očitanja se "
        "razlikuju za 180° ± 2c. Sredina iz oba položaja oslobođena je kolimacijske pogreške i "
        "nagiba nagibne osi. Primjer je iz trigonometrijskog obrasca br. 1 (stajalište P1)."))
    redovi = [["Vizura", "I. položaj", "II. položaj", "2c = II − I ∓ 180°", "Sredina"]]
    for tocka, i1, i2 in GIRUS:
        dvac = ((i2 - i1 - 180 + 180) % 360 - 180) * 3600
        sredina = (i1 + (i2 - 180)) / 2
        redovi.append([f"P1 → {tocka}", g.dms_tekst(i1), g.dms_tekst(i2), g.sek_tekst(dvac),
                       g.dms_tekst(sredina)])
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Primjer 2c", sz=18, visina_retka=0.6,
              sirine=[1.8, 2.4, 2.4, 2.8, W - 2 * X0 - 9.4])
    c.formula(s, X0, Y0 + 2.2, 6.6, 2.0, [
        "2c = II − I ∓ 180°",
        "r = (I + II ∓ 180°) / 2",
    ], ime="Formule", sz=26)
    x = X0 + 7.1
    _popis(s, x, Y0 + 2.2, W - x - X0, 3.1, [
        "2c mora biti približno isti za sve vizure na stajalištu",
        "Veliki ili promjenjiv 2c → gruba pogreška očitanja ili viziranja",
        "Rektifikacija: kad je 2c velik, instrument se podešava",
    ], ime="Kontrola 2c", sz=18, razmak=10)


def _zenitni(prs, W) -> None:
    i_sek = (KL + KD - 360) / 2 * 3600
    zk = (KL + (360 - KD)) / 2
    s = _slajd(prs, p.SAMO_NASLOV, "Zenitni kut i indeksna pogreška", biljeske=(
        "Zenitni kut mjeri se od zenita. Zbroj očitanja u oba položaja trebao bi biti 360°; "
        "odstupanje je dvostruka indeksna pogreška 2i. Sredina iz oba položaja je bez indeksne "
        "pogreške. Iz zenitnog kuta računamo horizontalnu duljinu i visinsku razliku."))
    pl = c.Platno(s, X0, Y0 + 0.2, 5.4, 4.9, -1.2, 5.6, -0.8, 4.6)
    st = (0.0, 0.0)
    cilj = c.polarno(st, KL - 15, 5.0)
    c.linija(pl, st, (0, 4.4), ime="Zenit", boja=T.ACCENT_4, debljina=1.5, crtkano=True,
             strelica=True)
    c.linija(pl, st, (5.4, 0), ime="Horizont", boja=T.ACCENT_4, debljina=1.5, crtkano=True)
    c.linija(pl, st, cilj, ime="Vizura", boja=T.ACCENT_1, debljina=3)
    c.luk(pl, st, 1.3, 0, c.smjerni_kut(st, cilj), ime="z", boja=T.ACCENT_3, debljina=2.5,
          strelica=True)
    x, y = c.tocka_na_luku(pl, st, 1.65, c.smjerni_kut(st, cilj) / 2)
    c.natpis(s, x, y, "z", ime="Natpis z", sz=24, i=True, b=True, boja=T.ACCENT_3, w=0.4,
             font=c.FONT_FORMULE)
    c.oznaka(pl, (0, 4.4), "zenit", ime="Natpis zenita", pomak=(0.5, 0.05), sz=15, i=True,
             boja=T.ACCENT_4, w=0.9)
    c.tocka(pl, st, ime="Instrument", vrsta="trokut", boja=T.TEXT_2, d=0.26)
    c.tocka(pl, cilj, ime="Cilj", boja=T.ACCENT_1)
    x = X0 + 6.0
    c.formula(s, x, Y0 + 0.2, W - x - X0, 2.3, [
        "KL + KD = 360° + 2i",
        "z = (KL − KD + 360°) / 2",
        "d = d′ · sin z      Δh′ = d′ · cos z",
    ], ime="Formule", sz=23)
    c.tablica(s, x, Y0 + 2.8, W - x - X0, [
        ["Primjer", ""],
        ["KL (I. položaj)", g.dms_tekst(KL)],
        ["KD (II. položaj)", g.dms_tekst(KD)],
        ["i", g.sek_tekst(i_sek)],
        ["z", g.dms_tekst(zk)],
    ], ime="Primjer z", sz=17, visina_retka=0.48, istaknuti=(4,),
        sirine=[2.6, W - x - X0 - 2.6])


def _postavljanje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Postavljanje instrumenta nad točkom", biljeske=(
        "Ovo je prvi zadatak praktičnog kolokvija (11. tjedan): centriranje i horizontiranje "
        "u zadanom vremenu. Redoslijed je bitan – grubo, pa fino, i na kraju ponovna provjera "
        "centriranja."))
    koraci = [
        ("Stativ", "glave približno vodoravne, iznad točke, nogari utisnuti"),
        ("Grubo centriranje", "laserskim/optičkim viskom, pomicanjem nogara"),
        ("Grubo horizontiranje", "kružna libela – produljivanjem nogara"),
        ("Fino horizontiranje", "vijci podnožja + elektronička libela"),
        ("Fino centriranje", "pomak instrumenta na glavi stativa"),
        ("Provjera", "ponovi 4. i 5. dok oboje ne vrijedi; izmjeri visinu i"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0 - 0.8,
                                                         0.2), koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=16)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj koraka {i + 1}", sz=18)
    o = _okvir(s, X0, Y1 - 0.6, W - 2 * X0, 0.6, ime="Prisilno centriranje")
    _run(o.text_frame.paragraphs[0], "Prisilno centriranje: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "instrument i prizma izmjenjuju se u istom podnožju – "
         "pogreška centriranja ≈ 0 (poligonometrija)", 18, T.TEXT_1)


def _centriranje(prs, W) -> None:
    e = 0.01
    udaljenosti = (20, 50, 100, 150, 200, 250)
    s = _slajd(prs, p.SAMO_NASLOV, "Utjecaj pogreške centriranja", biljeske=(
        "Ekscentricitet signala e (ili instrumenta) mijenja pravac za δ = e/s · ρ″ (najgori "
        "slučaj, e okomit na vizuru). Na kratkim vizurama i centimetar daje velik kutni utjecaj "
        "– zato izbjegavamo kratke strane i koristimo prisilno centriranje."))
    redovi = [["s (m)", *[str(d) for d in udaljenosti]],
              ["δ″ (e = 1 cm)", *[f"{e / d * g.RHO_SEK:.1f}″".replace(".", ",")
                                 for d in udaljenosti]]]
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Utjecaj centriranja", sz=19,
              visina_retka=0.65, sirine=[2.4, *[(W - 2 * X0 - 2.4) / 6] * 6])
    pl = c.Platno(s, X0, Y0 + 1.7, 6.0, 3.6, -0.5, 10.5, -1.6, 1.6)
    c.linija(pl, (0, 0), (10, 0), ime="Prava vizura", boja=T.TEXT_2, debljina=2.5)
    c.linija(pl, (0, 0), (10, 1.0), ime="Vizura na pomaknut signal", boja=T.ACCENT_1, debljina=2.5,
             crtkano=True)
    c.linija(pl, (10, 0), (10, 1.0), ime="Ekscentricitet", boja=T.ACCENT_6, debljina=3)
    c.tocka(pl, (0, 0), ime="Stajalište", vrsta="trokut", boja=T.TEXT_2, d=0.24)
    c.tocka(pl, (10, 0), ime="Točka", boja=T.TEXT_2, d=0.18)
    c.tocka(pl, (10, 1.0), ime="Signal", boja=T.ACCENT_1, d=0.18)
    c.oznaka(pl, (10, 0.5), "e", ime="Natpis e", pomak=(0.3, 0), sz=22, i=True, b=True,
             boja=T.ACCENT_6, w=0.4, font=c.FONT_FORMULE)
    c.oznaka(pl, (5, 0), "s", ime="Natpis s", pomak=(0, 0.3), sz=22, i=True, b=True, w=0.4,
             font=c.FONT_FORMULE)
    c.luk(pl, (0, 0), 1.6, c.smjerni_kut((0, 0), (10, 1.0)), 90, ime="δ", boja=T.ACCENT_1,
          debljina=2)
    c.oznaka(pl, (1.9, 0.12), "δ", ime="Natpis δ", pomak=(0.2, -0.15), sz=22, i=True, b=True,
             boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    x = X0 + 6.5
    c.formula(s, x, Y0 + 1.8, W - x - X0, 1.1, ["δ″ = e / s · ρ″"], ime="Formula", sz=28,
              poravnanje=PP_ALIGN.CENTER)
    _popis(s, x, Y0 + 3.15, W - x - X0, 2.2, [
        "Kratke strane (< 50 m) izbjegavati",
        "Signal: štap s prizmom vertikalno (libela štapa)",
        "Isti utjecaj ima centriranje instrumenta",
    ], ime="Zaključci", sz=18, razmak=8)


def _robotske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Suvremene mogućnosti", biljeske=(
        "Pregled mogućnosti suvremenih totalnih stanica. Na vježbama koristimo osnovne "
        "funkcije (mjerenje pravaca, zenitnih kutova i duljina, kodovi); ostalo je za "
        "upoznavanje (demonstracija u 14. tjednu)."))
    mog = [
        ("ATR / automatsko viziranje", "instrument sam fino vizira prizmu"),
        ("Praćenje prizme", "robotska stanica, jedan opažač s kontrolerom"),
        ("Mjerenje bez prizme", "laserski EDM na fasade, nedostupne točke"),
        ("Programi na terenu", "slobodno stajalište, iskolčenje, površine"),
        ("Integracija s GNSS", "isti kontroler, isti koordinatni sustav"),
        ("Skeniranje", "oblak točaka iz totalne stanice"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0 - 0.8),
                                                  mog, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Mogućnost {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    o = _okvir(s, X0, Y1 - 0.6, W - 2 * X0, 0.6, ime="Ispitivanje")
    _run(o.text_frame.paragraphs[0], "Ispitivanje: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "ISO 17123-3 (kutovi), ISO 17123-4 (duljine); prije "
         "terena: libele, visak, test 2c i i u instrumentu", 18, T.TEXT_1)


def _pribor(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Pribor za mjerenje", biljeske=(
        "Konstanta prizme mora odgovarati postavci u instrumentu – inače su sve duljine "
        "pogrešne za istu vrijednost (sustavna pogreška). Visinu instrumenta i signala "
        "obavezno upisati u zapisnik."))
    pribor = [
        ("Stativ", "drveni ili aluminijski, stabilan"),
        ("Prizma i nosač", "konstanta prizme (npr. 0 mm ili −30 mm)"),
        ("Štap s prizmom", "libela štapa, visina signala"),
        ("Prizma 360°", "za robotske stanice"),
        ("Podnožje", "prisilno centriranje, izmjena instrument/prizma"),
        ("Metar", "visina instrumenta i i signala s"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0 - 0.8),
                                                  pribor, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Pribor {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 1 else T.TEXT_2)
    o = _okvir(s, X0, Y1 - 0.6, W - 2 * X0, 0.6, ime="Pozor konstanta")
    _run(o.text_frame.paragraphs[0], "Pozor: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "konstanta prizme u instrumentu = konstanta korištene "
         "prizme", 18, T.TEXT_1)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 1.")
    pojmovi = [
        ("VV, HH, KK, LL", "osi instrumenta"),
        ("Uvjeti", "LL ⊥ VV, KK ⊥ HH, HH ⊥ VV"),
        ("2c", "dvostruka kolimacijska pogreška"),
        ("Dva položaja", "sredina uklanja c, nagib HH, i"),
        ("Zenitni kut", "z = (KL − KD + 360°) / 2"),
        ("Centriranje", "δ″ = e / s · ρ″"),
        ("Prisilno centriranje", "podnožje – izmjena instrumenta i prizme"),
        ("Konstanta prizme", "mora odgovarati postavci instrumenta"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "5. predavanje")
    z.naslovni_predavanja(prs, 5, NASLOV, (
        "Mjerni senzori I: građa totalne stanice, osi i uvjeti, dva položaja durbina, zenitni "
        "kut, postavljanje instrumenta, utjecaj centriranja, suvremene mogućnosti i pribor."))
    _razvoj(prs, W)
    _gradja(prs, W)
    _osi(prs, W)
    z.odjeljak(prs, "Mjerenje u dva položaja", "Kolimacijska i indeksna pogreška")
    _dva_polozaja(prs, W)
    _zenitni(prs, W)
    z.odjeljak(prs, "Rad na terenu", "Postavljanje, centriranje, pribor")
    _postavljanje(prs, W)
    _centriranje(prs, W)
    _pribor(prs, W)
    _robotske(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)



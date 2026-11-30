"""10. predavanje: visine i geometrijski nivelman – načini određivanja visinskih razlika,
princip, nivelir i letve, niveliranje iz sredine, nivelmanski vlak, podjela po točnosti,
pogreške, reperi.

Polazi od PREDAVANJE_8.pdf (nivelmanske mreže, reperi, podjela nivelmana, duljine vizura,
princip, redoslijed očitanja, pogreške, niveliranje iz sredine i s kraja) i
Primjer_NV.pdf (nivelmanski obrazac br. 1). Primjer vlaka je isti kao u vježbi 5.
"""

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
from provjera.powerpoint.mir import primjeri
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Geometrijski nivelman"
R = 6_380_000.0
K_REFRAKCIJE = 0.13


def _m(v: float, dec: int = 3) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _nacini(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kako određujemo visinske razlike", biljeske=(
        "Geometrijski nivelman je najtočnija metoda i osnova visinskih mreža. Trigonometrijski "
        "nivelman i GNSS (uz model geoida HRG2009) koristimo kad je brže ili kad nivelman nije "
        "izvediv. Barometrijski i hidrostatski imaju posebne primjene."))
    nacini = [
        ("Geometrijski nivelman", "horizontalna vizura, letve – mm točnost", True),
        ("Trigonometrijski", "zenitni kut i duljina – 11. predavanje", False),
        ("GNSS + geoid", "H = h − N (HRG2009) – cm točnost", False),
        ("Barometrijski", "tlak zraka – grubo, dm–m", False),
        ("Hidrostatski", "spojene posude – praćenje pomaka", False),
        ("Fotogrametrijski / LiDAR", "modeli terena – 14. predavanje", False),
    ]
    for i, (okv, (naslov, opis, glavni)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0,
                                                                 Y1 - Y0), nacini, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Način {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 ispuna=T.TEXT_2 if glavni else T.BACKGROUND_2,
                 boja_naslova=T.BACKGROUND_1 if glavni else T.TEXT_2,
                 boja_teksta=T.BACKGROUND_1 if glavni else T.TEXT_1)


def _letva(pl, x: float, y0: float, visina: float, ime: str) -> None:
    c.poligon(pl, [(x - 0.12, y0), (x + 0.12, y0), (x + 0.12, y0 + visina),
                   (x - 0.12, y0 + visina)], ime=ime, zatvoreno=True, ispuna=T.ACCENT_6,
              boja=T.TEXT_2, debljina=1)


def _princip(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Princip geometrijskog nivelmana", biljeske=(
        "Nivelir daje horizontalnu vizuru. Očitanje na zadnjoj letvi (Z, na točki poznate "
        "visine) i prednjoj letvi (P) daju visinsku razliku Δh = Z − P. Pozitivna Δh znači da "
        "je prednja točka viša."))
    pl = c.Platno(s, X0, Y0 + 0.1, 7.6, 5.2, -0.6, 10.6, -0.6, 5.6)
    teren = [(-0.5, 0.6), (1.0, 0.8), (3.0, 1.3), (5.0, 1.8), (7.0, 2.4), (9.0, 2.6), (10.5, 2.7)]
    c.poligon(pl, teren + [(10.5, -0.5), (-0.5, -0.5)], ime="Teren", zatvoreno=True,
              ispuna=T.BACKGROUND_2, boja=T.ACCENT_5, debljina=2)
    a, b = (1.0, 0.8), (9.0, 2.6)
    _letva(pl, a[0], a[1], 4.0, "Zadnja letva")
    _letva(pl, b[0], b[1], 4.0, "Prednja letva")
    vizura = 4.1
    c.linija(pl, (5.0, 1.8), (5.0, vizura), ime="Stativ", boja=T.ACCENT_4, debljina=2)
    c.poligon(pl, [(4.6, vizura - 0.2), (5.4, vizura - 0.2), (5.4, vizura + 0.2),
                   (4.6, vizura + 0.2)], ime="Nivelir", zatvoreno=True, ispuna=T.TEXT_2,
              boja=T.TEXT_2, debljina=1)
    c.linija(pl, (a[0], vizura), (b[0], vizura), ime="Horizontalna vizura", boja=T.ACCENT_1,
             debljina=2.5, crtkano=True)
    for t, tekst, pomak in ((a, "A", (-0.3, 0.1)), (b, "B", (0.3, 0.1))):
        c.tocka(pl, t, ime=f"Točka {tekst}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=20, b=True, w=0.4)
    for x0, y0, tekst, boja, dx in ((a[0], a[1], "Z", T.ACCENT_3, -0.35),
                                    (b[0], b[1], "P", T.ACCENT_3, 0.35)):
        c.linija(pl, (x0 + dx * 0.6 / 0.35 * 0.3, y0), (x0 + dx * 0.6 / 0.35 * 0.3, vizura),
                 ime=f"Očitanje {tekst}", boja=boja, debljina=2, strelica=True,
                 strelica_pocetak=True)
        c.oznaka(pl, (x0 + dx * 1.3, (y0 + vizura) / 2), tekst, ime=f"Natpis {tekst}",
                 pomak=(0, 0), sz=22, i=True, b=True, boja=boja, w=0.4, font=c.FONT_FORMULE)
    c.linija(pl, (b[0] + 0.9, a[1]), (b[0] + 0.9, b[1]), ime="Δh", boja=T.ACCENT_1, debljina=2.5,
             strelica=True, strelica_pocetak=True)
    c.linija(pl, (a[0], a[1]), (b[0] + 1.1, a[1]), ime="Razina A", boja=T.ACCENT_4, debljina=1,
             crtkano=True)
    c.oznaka(pl, (b[0] + 0.9, (a[1] + b[1]) / 2), "Δh", ime="Natpis Δh", pomak=(0.35, 0), sz=22,
             i=True, b=True, boja=T.ACCENT_1, w=0.6, font=c.FONT_FORMULE)
    x = X0 + 8.0
    c.formula(s, x, Y0 + 0.1, W - x - X0, 2.4, [
        "Δh = Z − P",
        "HB = HA + Δh",
        "Hi = HA + Z  (horizont)",
    ], ime="Formule", sz=24)
    _popis(s, x, Y0 + 2.8, W - x - X0, 2.5, [
        "Z: zadnja letva (poznata visina)",
        "P: prednja letva",
        "Δh > 0 → B je viša od A",
    ], ime="Oznake", sz=18, razmak=8)


def _nivelir(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Nivelir i pribor", biljeske=(
        "Današnji niveliri imaju kompenzator koji automatski horizontira vizuru nakon grubog "
        "horizontiranja kružnom libelom. Digitalni nivelir očitava bar-kod letvu i sprema "
        "očitanja. Letva s dvije podjele omogućuje kontrolu očitanja na svakom stajalištu."))
    pribor = [
        ("Nivelir s kompenzatorom", "kružna libela + kompenzator → horizontalna vizura"),
        ("Digitalni nivelir", "bar-kod letva, automatsko očitanje i pohrana"),
        ("Letva s dvije podjele", "kontrola: Δh iz obje podjele mora se slagati"),
        ("Libela letve", "letva mora biti vertikalna"),
        ("Žabica (podložna ploča)", "stabilna vezna točka na tlu"),
        ("Stativ", "stabilan, ne dirati između očitanja"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pribor, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Pribor {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 2 else T.TEXT_2)


def _iz_sredine(prs, W) -> None:
    redovi = [["d (m)", *[str(d) for d in (25, 50, 75, 100)]]]
    redovi.append(["utjecaj (mm)", *[f"{(1 - K_REFRAKCIJE) * d * d / (2 * R) * 1000:.2f}"
                                     .replace(".", ",") for d in (25, 50, 75, 100)]])
    s = _slajd(prs, p.SAMO_NASLOV, "Niveliranje iz sredine", biljeske=(
        "Ako vizura nije točno horizontalna (kut u), pogreška očitanja raste s udaljenošću. "
        "Kod jednakih udaljenosti do obje letve pogreške su jednake i u razlici Z − P se "
        "poništavaju. Isto vrijedi za zakrivljenost Zemlje i (približno) refrakciju."))
    pl = c.Platno(s, X0, Y0 + 0.1, 7.2, 3.4, -0.6, 10.6, -0.4, 4.4)
    c.linija(pl, (-0.4, 0), (10.4, 0), ime="Tlo", boja=T.ACCENT_5, debljina=2)
    _letva(pl, 1.0, 0, 4.0, "Letva A")
    _letva(pl, 9.0, 0, 4.0, "Letva B")
    c.linija(pl, (5.0, 0), (5.0, 2.5), ime="Stativ", boja=T.ACCENT_4, debljina=2)
    c.linija(pl, (1.0, 2.5), (9.0, 2.5), ime="Prava horizontala", boja=T.ACCENT_3, debljina=2,
             crtkano=True)
    c.linija(pl, (5.0, 2.5), (1.0, 3.3), ime="Nagnuta vizura A", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, (5.0, 2.5), (9.0, 3.3), ime="Nagnuta vizura B", boja=T.ACCENT_1, debljina=2.5)
    for x0, tekst in ((1.0, "ε"), (9.0, "ε")):
        c.oznaka(pl, (x0, 2.9), tekst, ime=f"Natpis ε {x0}", pomak=(-0.35 if x0 < 5 else 0.35, 0),
                 sz=22, i=True, b=True, boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    c.oznaka(pl, (5.0, 0), "dA = dB", ime="Natpis jednako", pomak=(0, 0.3), sz=16, b=True, w=1.4)
    c.formula(s, X0, Y0 + 3.75, 7.2, 1.55, ["(Z + ε) − (P + ε) = Z − P"], ime="Poništavanje",
              sz=24, poravnanje=PP_ALIGN.CENTER)
    x = X0 + 7.7
    _popis(s, x, Y0 + 0.1, W - x - X0, 2.6, [
        "Kolimacijska pogreška (vizura ∦ libela)",
        "Zakrivljenost Zemlje",
        "Refrakcija (približno)",
    ], ime="Poništava", sz=18, razmak=8)
    c.formula(s, x, Y0 + 2.75, W - x - X0, 0.7, ["(1 − k) · d² / 2R"], ime="Formula zakriv.",
              sz=20, poravnanje=PP_ALIGN.CENTER)
    c.tablica(s, x, Y0 + 3.6, W - x - X0, redovi, ime="Zakrivljenost", sz=15, visina_retka=0.5,
              sirine=[1.7, *[(W - x - X0 - 1.7) / 4] * 4])


def _vlak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Nivelmanski vlak", biljeske=(
        "Između dva repera poznatih visina mjeri se niz stajališta. Prednja letva jednog "
        "stajališta postaje zadnja letva sljedećeg (vezna točka, žabica). Nesuglasica fh je "
        "TREBA − IMA, a raspoređuje se proporcionalno duljini nivelmana."))
    pl = c.Platno(s, X0, Y0 + 0.2, W - 2 * X0, 2.4, -0.5, 12.5, -0.6, 2.6)
    tocke = [(0, 0.3), (2.4, 0.9), (4.8, 0.6), (7.2, 1.4), (9.6, 1.8), (12, 2.0)]
    imena = ["RA", "VT1", "VT2", "VT3", "VT4", "RB"]
    c.poligon(pl, tocke, ime="Teren vlaka", boja=T.ACCENT_5, debljina=2)
    for i, (t, ime) in enumerate(zip(tocke, imena, strict=True)):
        reper = ime.startswith("R")
        c.tocka(pl, t, ime=f"Točka {ime}", vrsta="trokut" if reper else "krug",
                boja=T.TEXT_2 if reper else T.ACCENT_1, d=0.24 if reper else 0.18)
        c.oznaka(pl, t, ime, ime=f"Natpis {ime}", pomak=(0, 0.3), sz=16, b=True, w=0.8)
        if i < len(tocke) - 1:
            sx = (t[0] + tocke[i + 1][0]) / 2
            sy = (t[1] + tocke[i + 1][1]) / 2 + 0.7
            c.tocka(pl, (sx, sy), ime=f"Stajalište {i + 1}", vrsta="kvadrat", boja=T.ACCENT_4,
                    d=0.16)
            c.oznaka(pl, (sx, sy), f"S{i + 1}", ime=f"Natpis S{i + 1}", pomak=(0, -0.25), sz=13,
                     boja=T.ACCENT_4, w=0.5)
    c.formula(s, X0, Y0 + 2.9, 7.2, 2.4, [
        "fh = (HB − HA) − ΣΔh",
        "vi = fh · Li / ΣL",
        "H = H prethodna + Δh + v",
    ], ime="Formule", sz=23)
    x = X0 + 7.7
    _popis(s, x, Y0 + 2.9, W - x - X0, 2.4, [
        "Obostrano priključen vlak: RA → RB",
        "Zatvoreni poligon: kontrola samo oblika",
        "L stajališta = zadnja + prednja vizura",
    ], ime="Napomene", sz=17, razmak=8)


def _postupak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Rad na stajalištu", biljeske=(
        "Redoslijed očitanja iz PREDAVANJA 8 smanjuje utjecaj slijeganja instrumenta. Duljine "
        "vizura mjere se (koracima, nitima ili digitalnim nivelirom) da bi bile približno "
        "jednake."))
    koraci = [
        ("Postavi nivelir", "približno u sredinu, kružna libela"),
        ("Zadnja letva", "očitanje na 1. i 2. podjeli"),
        ("Prednja letva", "očitanje na 1. i 2. podjeli"),
        ("Kontrola", "Δh₁ ≈ Δh₂ – inače ponovi"),
        ("Prijenos", "prednja letva ostaje, nivelir naprijed"),
        ("Zapisnik", "očitanja, duljine vizura, oznake točaka"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj {i + 1}", sz=18)


def _podjela(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Podjela nivelmana i duljine vizura", biljeske=(
        "Prema PREDAVANJU 8 (i Pravilniku o načinu izvođenja osnovnih geodetskih radova, "
        "NN 112/2017). Na vježbi radimo tehnički nivelman."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Nivelman", "Red", "Najveća udaljenost letve"],
        ["Nivelman visoke točnosti", "1.", "40–60 m"],
        ["Precizni nivelman", "2.", "60–80 m"],
        ["Tehnički nivelman povećane točnosti", "3.", "80–100 m"],
        ["Tehnički nivelman", "4.", "100–120 m"],
    ], ime="Podjela", sz=18, visina_retka=0.6, istaknuti=(4,),
        sirine=[5.6, 1.4, W - 2 * X0 - 7.0])
    _popis(s, X0, Y0 + 3.4, W - 2 * X0, 1.9, [
        "Razlika duljina vizura na stajalištu: 0,5–1 m (1. red) … 2–3 m (4. red)",
        "Po svrsi: generalni (visine repera) i detaljni (plošni, gradski, profili)",
    ], ime="Napomene", sz=18, razmak=10)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Pogreške nivelmana", biljeske=(
        "Sustavne pogreške letve i instrumenta uklanjamo postupkom (iz sredine, isti par letava, "
        "paran broj stajališta), a slučajne ponavljanjem i kontrolama."))
    pogreske = [
        ("Nevertikalna letva", "očitanje preveliko – libela letve"),
        ("Savijanje letve", "potpora, pažljivo rukovanje"),
        ("Kolimacijska pogreška", "niveliranje iz sredine"),
        ("Zakrivljenost i refrakcija", "iz sredine, vizure ≥ 0,5 m iznad tla"),
        ("Slijeganje nivelira i žabice", "stabilna podloga, brzo mjerenje"),
        ("Grube pogreške očitanja", "dvije podjele – kontrola na stajalištu"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Pogreška {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _primjer(prs, W) -> None:
    u, r = primjeri.nivelman()
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer nivelmanskog vlaka", biljeske=(
        "Primjer iz vježbe 5 (osobni zadaci imaju drukčije podatke). Druga podjela letve "
        "pomaknuta je za konstantu, pa se očitanja razlikuju, ali Δh mora biti ista."))
    redovi = [["Stajalište", "Z1", "P1", "Z2", "P2", "Δh (mm)", "v (mm)", "H (m)"]]
    redovi.append(["RA", "", "", "", "", "", "", _m(u["ha"])])
    for k, red in enumerate(range(9, 15), start=1):
        redovi.append([f"S{k}", *(f"{u[f'{x}{red}']:.0f}" for x in ("z1", "p1", "z2", "p2")),
                       _m(r[f"dh{red}"], 1), _m(r[f"v{red}"], 2), _m(r[f"h{red}"])])
    c.tablica(s, X0, Y0 + 0.05, 9.0, redovi, ime="Vlak", sz=14, visina_retka=0.43,
              sirine=[1.4, 0.95, 0.95, 0.95, 0.95, 1.3, 1.1, 1.4])
    x = X0 + 9.3
    c.formula(s, x, Y0 + 0.05, W - x - X0, 2.4, [
        f"HB − HA = {_m((u['hb'] - u['ha']) * 1000, 0)} mm",
        f"ΣΔh = {_m(r['suma_dh'], 1)} mm",
        f"fh = {_m(r['fh'], 1)} mm",
        f"ΣL = {_m(r['suma_l'], 1)} m",
    ], ime="Nesuglasica", sz=15)
    o = _okvir(s, x, Y0 + 2.7, W - x - X0, 2.4, ime="Kontrola")
    _run(o.text_frame.paragraphs[0], "Kontrola: ", 17, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], f"visina na kraju S6 = HB = {_m(u['hb'])} m", 17, T.TEXT_1)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Δh = Z − P", "zadnja minus prednja letva"),
        ("Horizont instrumenta", "Hi = HA + Z"),
        ("Iz sredine", "poništava kolimacijsku pogrešku i zakrivljenost"),
        ("Dvije podjele", "kontrola očitanja na stajalištu"),
        ("Nivelmanski vlak", "RA → vezne točke → RB"),
        ("fh", "(HB − HA) − ΣΔh"),
        ("Popravak", "v = fh · L / ΣL"),
        ("Reper", "stabilizirana točka poznate visine"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "10. predavanje")
    z.naslovni_predavanja(prs, 10, NASLOV, (
        "Načini određivanja visinskih razlika, princip geometrijskog nivelmana, nivelir i letve, "
        "niveliranje iz sredine, nivelmanski vlak, podjela po točnosti i pogreške."))
    _nacini(prs, W)
    _princip(prs, W)
    _nivelir(prs, W)
    _iz_sredine(prs, W)
    z.odjeljak(prs, "Nivelmanski vlak", "Od stajališta do visina repera")
    _vlak(prs, W)
    _postupak(prs, W)
    _primjer(prs, W)
    _podjela(prs, W)
    _pogreske(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

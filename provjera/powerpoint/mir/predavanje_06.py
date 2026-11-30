"""6. predavanje: mjerenje kutova – pravci i kutovi, metode, girusi, zatvaranje horizonta,
pogreške mjerenja kutova (unutarnje i vanjske), elektronički zapisnik.

Polazi od PREDAVANJE_6.pdf (girusna i Schreiberova metoda, točnost mjerenja kutova,
centriranje, uvijanje stativa, bočna refrakcija). Brojevi se računaju u kodu.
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
    _strelica,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Mjerenje kutova"

# Zatvaranje horizonta: tri kuta oko stajališta (izmjereno).
HORIZONT = (g.iz_dms(112, 25, 14), g.iz_dms(131, 48, 52), g.iz_dms(115, 46, 3))


def _pravac_kut(prs, W) -> None:
    r1, r2 = g.iz_dms(37, 12, 40), g.iz_dms(118, 45, 15)
    s = _slajd(prs, p.SAMO_NASLOV, "Pravac i kut", biljeske=(
        "Instrument ne mjeri kut izravno nego pravce – očitanja horizontalnog kruga prema "
        "točkama. Kut je razlika dvaju pravaca (desni minus lijevi). Ako je razlika negativna, "
        "dodaje se 360°. Nula kruga je proizvoljna, pa sam pravac nema geodetsko značenje dok "
        "ga ne orijentiramo."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.0, 5.2, -3.2, 3.4, -2.4, 3.4)
    st = (0.0, 0.0)
    nula = 345.0
    c.linija(pl, st, c.polarno(st, nula, 3.0), ime="Nula kruga", boja=T.ACCENT_4, debljina=1.5,
             crtkano=True)
    c.oznaka(pl, c.polarno(st, nula, 3.0), "0 kruga", ime="Natpis nule", pomak=(-0.45, -0.1),
             sz=14, i=True, boja=T.ACCENT_4, w=1.0)
    for i, r in enumerate((r1, r2), start=1):
        t = c.polarno(st, nula + r, 2.9)
        c.linija(pl, st, t, ime=f"Vizura {i}", boja=T.TEXT_2, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {i}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        c.oznaka(pl, t, "L (lijeva)" if i == 1 else "D (desna)", ime=f"Natpis {i}",
                 pomak=(0.6, -0.2), sz=16, b=True, w=1.3)
    c.luk(pl, st, 0.8, nula, nula + r1, ime="r1", boja=T.ACCENT_3, debljina=2, strelica=True)
    c.luk(pl, st, 1.25, nula, nula + r2, ime="r2", boja=T.ACCENT_6, debljina=2, strelica=True)
    c.luk(pl, st, 1.8, nula + r1, nula + r2, ime="β", boja=T.ACCENT_1, debljina=3)
    for rr, smjer, tekst, boja in ((1.05, nula + r1 / 2, "rL", T.ACCENT_3),
                                   (1.5, nula + r2 * 0.62, "rD", T.ACCENT_6),
                                   (2.1, nula + (r1 + r2) / 2, "β", T.ACCENT_1)):
        x, y = c.tocka_na_luku(pl, st, rr, smjer)
        c.natpis(s, x, y, tekst, ime=f"Natpis {tekst}", sz=20, i=True, b=True, boja=boja, w=0.5,
                 font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište", vrsta="trokut", boja=T.ACCENT_1, d=0.26)
    x = X0 + 6.5
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.6, [
        "β = rD − rL",
        "(+ 360° ako je rezultat negativan)",
    ], ime="Formula kuta", sz=24)
    c.tablica(s, x, Y0 + 1.95, W - x - X0, [
        ["Primjer", ""],
        ["rL", g.dms_tekst(r1)],
        ["rD", g.dms_tekst(r2)],
        ["β = rD − rL", g.dms_tekst(r2 - r1)],
    ], ime="Primjer kuta", sz=18, visina_retka=0.52, istaknuti=(3,),
        sirine=[2.6, W - x - X0 - 2.6])
    o = _okvir(s, x, Y0 + 4.3, W - x - X0, 1.0, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "Pravac ", 17, T.TEXT_2, b=True)
    _run(o.text_frame.paragraphs[0], "postaje smjerni kut tek orijentacijom (z, 3. predavanje).",
         17, T.TEXT_1)


def _metode(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Metode mjerenja horizontalnih kutova", biljeske=(
        "Danas se gotovo uvijek mjeri girusnom metodom (pravci u girusima, oba položaja "
        "durbina). Schreiberova metoda (svi kombinirani kutovi) i repeticijska metoda imaju "
        "povijesno značenje – bile su potrebne za trigonometrijske mreže s optičkim "
        "teodolitima."))
    metode = [
        ("Jednostavna", "jedan kut u oba položaja durbina\n→ detalj, iskolčenje", False),
        ("Girusna", "svi pravci na stajalištu u n girusa\n→ poligonometrija, mreže", True),
        ("Schreiberova", "svaki kut između svih pravaca\n→ povijesno, trig. mreže", False),
        ("Repeticijska", "kut zbrajan više puta na krugu\n→ povijesno", False),
    ]
    for i, (okv, (naslov, opis, danas)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 2.6),
                                                         metode, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Metoda {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 ispuna=T.TEXT_2 if danas else T.BACKGROUND_2,
                 boja_naslova=T.BACKGROUND_1 if danas else T.TEXT_2,
                 boja_teksta=T.BACKGROUND_1 if danas else T.TEXT_1)
    c.tablica(s, X0, Y0 + 3.0, 6.4, [
        ["Broj girusa n", "Pomak limba 180° / n"],
        ["2", "90°"], ["3", "60°"], ["4", "45°"],
    ], ime="Pomak limba", sz=18, visina_retka=0.55, sirine=[3.2, 3.2])
    x = X0 + 6.9
    c.formula(s, x, Y0 + 3.0, W - x - X0, 1.0, ["mr = m / √n"], ime="Točnost girusa", sz=26,
              poravnanje=PP_ALIGN.CENTER)
    _popis(s, x, Y0 + 4.2, W - x - X0, 1.2, [
        "Pomak limba: različiti dijelovi kruga (pogreške podjele)",
        "Više girusa → točniji pravac (4. predavanje)",
    ], ime="Napomene", sz=16, razmak=6)


def _horizont(prs, W) -> None:
    zbroj = sum(HORIZONT)
    f = (360 - zbroj) * 3600
    s = _slajd(prs, p.SAMO_NASLOV, "Kontrola: zatvaranje horizonta", biljeske=(
        "Ako na stajalištu izmjerimo sve kutove između susjednih pravaca, njihov zbroj mora biti "
        "360°. Razlika je nesuglasica (TREBA − IMA) – kontrola mjerenja na samom stajalištu, "
        "prije odlaska s terena."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.6, 5.2, -3.0, 3.0, -2.8, 2.8)
    st = (0.0, 0.0)
    smjerovi = [20.0]
    for kut in HORIZONT[:-1]:
        smjerovi.append(smjerovi[-1] + kut)
    boje = (T.ACCENT_1, T.ACCENT_3, T.ACCENT_5)
    for i, smjer in enumerate(smjerovi):
        t = c.polarno(st, smjer, 2.5)
        c.linija(pl, st, t, ime=f"Vizura {i + 1}", boja=T.TEXT_2, debljina=2.5)
        c.tocka(pl, t, ime=f"Točka {i + 1}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        c.oznaka(pl, t, f"T{i + 1}", ime=f"Natpis T{i + 1}", pomak=(0.3, -0.2), sz=17, b=True,
                 w=0.5)
    for i, (smjer, kut) in enumerate(zip(smjerovi, HORIZONT, strict=True)):
        c.luk(pl, st, 0.75 + 0.2 * i, smjer, smjer + kut, ime=f"Kut {i + 1}", boja=boje[i],
              debljina=2.5)
        x, y = c.tocka_na_luku(pl, st, 1.2 + 0.2 * i, smjer + kut / 2)
        c.natpis(s, x, y, f"β{i + 1}", ime=f"Natpis β{i + 1}", sz=18, i=True, b=True,
                 boja=boje[i], w=0.6, font=c.FONT_FORMULE)
    c.tocka(pl, st, ime="Stajalište", vrsta="trokut", boja=T.ACCENT_1, d=0.26)
    x = X0 + 6.1
    redovi = [["Kut", "Izmjereno"]]
    redovi += [[f"β{i + 1}", g.dms_tekst(k)] for i, k in enumerate(HORIZONT)]
    redovi.append(["Σ", g.dms_tekst(zbroj)])
    c.tablica(s, x, Y0 + 0.1, W - x - X0, redovi, ime="Horizont", sz=18, visina_retka=0.52,
              istaknuti=(4,), sirine=[1.6, W - x - X0 - 1.6])
    c.formula(s, x, Y0 + 2.95, W - x - X0, 1.2, [
        f"f = 360° − Σβ = {g.sek_tekst(f)}",
    ], ime="Nesuglasica", sz=24, poravnanje=PP_ALIGN.CENTER)
    o = _okvir(s, x, Y0 + 4.35, W - x - X0, 1.0, ime="Zaključak")
    _run(o.text_frame.paragraphs[0], "Kontrola na terenu: ", 17, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "veliki f → ponovi mjerenje prije odlaska sa stajališta.",
         17, T.TEXT_1)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Pogreške mjerenja kutova", biljeske=(
        "Podjela iz PREDAVANJA 6: unutarnje pogreške ovise o instrumentu i opažaču, vanjske o "
        "postavljanju i okolini. Kod elektroničkih instrumenata pogreška podjele i očitanja je "
        "mala; prevladavaju viziranje, centriranje i horizontiranje."))
    for k, (naslov, stavke, boja) in enumerate((
            ("Unutarnje", ["podjela kruga i očitanje", "viziranje (≈ 60″ / M)",
                           "horizontiranje (nagib osi VV)"], T.TEXT_2),
            ("Vanjske", ["centriranje instrumenta", "centriranje signala",
                         "uvijanje stativa", "bočna refrakcija"], T.ACCENT_1))):
        x = X0 + k * ((W - 2 * X0) / 2 + 0.15)
        w = (W - 2 * X0) / 2 - 0.15
        _kartica(s, x, Y0, w, 0.7, naslov, "", ime=f"Skupina {naslov}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=20, ispuna=boja, boja_naslova=T.BACKGROUND_1)
        _popis(s, x + 0.1, Y0 + 0.9, w - 0.2, 2.4, stavke, ime=f"Popis {naslov}", sz=19,
               razmak=8)
    c.formula(s, X0, Y0 + 3.4, W - 2 * X0, 1.9, [
        "Viziranje: mv ≈ 60″ / M   (M = povećanje durbina; 30× → ≈ 2″)",
        "Centriranje: δ″ = e / s · ρ″   (5. predavanje)",
    ], ime="Formule pogrešaka", sz=21)


def _horizontiranje(prs, W) -> None:
    nagib = 10.0
    kutovi = (90, 80, 70, 60, 45)
    s = _slajd(prs, p.SAMO_NASLOV, "Utjecaj horizontiranja na strmim vizurama", biljeske=(
        "Nagib vertikalne osi ne uklanjaju dva položaja durbina. Utjecaj na pravac raste sa "
        "strminom vizure (Δr ≈ ε · cot z). Kod horizontalnih vizura je zanemariv, a kod strmih "
        "(npr. toranj, kosina) značajan – zato pažljivo horizontiranje i uključen kompenzator."))
    redovi = [["Zenitni kut z", *[f"{k}°" for k in kutovi]],
              [f"Δr (ε = {nagib:.0f}″)",
               *[f"{nagib / math.tan(math.radians(k)):.1f}″".replace(".", ",")
                 if k != 90 else "0,0″" for k in kutovi]]]
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Utjecaj nagiba", sz=19,
              visina_retka=0.65, sirine=[3.0, *[(W - 2 * X0 - 3.0) / 5] * 5])
    c.formula(s, X0, Y0 + 1.8, 6.0, 1.1, ["Δr ≈ ε · cot z"], ime="Formula", sz=28,
              poravnanje=PP_ALIGN.CENTER)
    _popis(s, X0 + 6.5, Y0 + 1.8, W - 2 * X0 - 6.5, 3.5, [
        "ε: nagib vertikalne osi (nehorizontiranost)",
        "Horizontalne vizure (z ≈ 90°): utjecaj ≈ 0",
        "Strme vizure: utjecaj raste",
        "Lijek: pažljivo horizontiranje, kompenzator uključen",
    ], ime="Zaključci", sz=18, razmak=10)
    vanjske = [("Uvijanje stativa", "zagrijavanje nogara → zakretanje\nlijek: zasjeniti, "
                                    "mjeriti brzo, oba smjera"),
               ("Bočna refrakcija", "vizura uz zid ili kosinu se savija\nlijek: vizure dalje "
                                    "od prepreka, oblačno vrijeme")]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(2, 2, X0, Y0 + 3.15, 6.0, 2.2, 0.2),
                                                  vanjske, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Vanjska {i + 1}", sz=14)


def _zapisnik(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Od mjerenja do obrade", biljeske=(
        "Danas se mjerenja spremaju u instrumentu i prenose kao CSV ili u formatu proizvođača. "
        "Zapisnik na papiru i dalje vodimo za skicu, visine instrumenta i signala i napomene. "
        "Obrada je ista kao u obrascu br. 1 (vježba 3)."))
    koraci = [("Mjerenje", "girusi u instrumentu\n(oba položaja)"),
              ("Spremanje", "memorija instrumenta\nili kontrolera"),
              ("Prijenos", "CSV / format\nproizvođača"),
              ("Obrada", "obrazac br. 1\nExcel, softver"),
              ("Kontrola", "2c, zatvaranje\nhorizonta")]
    sirina = (W - 2 * X0 - 4 * 0.45) / 5
    for i, (naslov, opis) in enumerate(koraci):
        x = X0 + i * (sirina + 0.45)
        o = _kartica(s, x, Y0 + 0.3, sirina, 2.0, naslov, opis, ime=f"Korak {i + 1}",
                     sidro=MSO_ANCHOR.MIDDLE, sz=15, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1,
                     boja_teksta=T.BACKGROUND_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        if i < 4:
            _strelica(s, x + sirina + 0.07, Y0 + 1.1, 0.3, 0.4, ime=f"Strelica {i + 1}")
    _popis(s, X0, Y0 + 2.8, W - 2 * X0, 2.5, [
        "Papirni zapisnik: skica, visina instrumenta i signala, opis točaka, vrijeme",
        "Oznake točaka moraju biti iste u instrumentu i na skici",
        "Sirove podatke ne mijenjati – ispravci samo u obradi, s napomenom",
    ], ime="Pravila", sz=19, razmak=10)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Pravac", "očitanje horizontalnog kruga"),
        ("Kut", "β = rD − rL (+ 360°)"),
        ("Girusna metoda", "n girusa, pomak limba 180° / n"),
        ("Točnost girusa", "m / √n"),
        ("Zatvaranje horizonta", "Σβ = 360°"),
        ("Viziranje", "≈ 60″ / M"),
        ("Horizontiranje", "Δr ≈ ε · cot z – strme vizure"),
        ("Vanjske pogreške", "centriranje, stativ, bočna refrakcija"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "6. predavanje")
    z.naslovni_predavanja(prs, 6, NASLOV, (
        "Pravci i kutovi, metode mjerenja, girusi i pomak limba, zatvaranje horizonta, "
        "pogreške mjerenja kutova i tijek od mjerenja do obrade."))
    _pravac_kut(prs, W)
    _metode(prs, W)
    _horizont(prs, W)
    z.odjeljak(prs, "Točnost mjerenja kutova", "Unutarnje i vanjske pogreške")
    _pogreske(prs, W)
    _horizontiranje(prs, W)
    _zapisnik(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)


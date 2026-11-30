"""7. predavanje: mjerenje duljina – mehaničko, optičko, elektroničko (EDM), GNSS; korekcije i
redukcije duljine (horizont, nulta razina, ravnina projekcije HTRS96/TM).

Polazi od PREDAVANJE_7.pdf (mjerna vrpca, invarska žica, EDM, meteorološke korekcije,
redukcije). Lanac redukcija računa se u kodu za brojčani primjer.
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

NASLOV = "Mjerenje duljina"
R = 6_380_000.0  # srednji polumjer Zemlje za redukcije (m)
M0 = 0.9999

# Primjer redukcije: kosa duljina, zenitni kut, srednja visina, udaljenost od 16° 30′ (E − 500 km).
D_KOSA = 245.678
ZENIT = g.iz_dms(88, 12, 30)
H_SR = 320.0
Y_SR = 85_000.0


def _m(v: float, dec: int = 3) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _lanac():
    d_hor = D_KOSA * math.sin(math.radians(ZENIT))
    d_nul = d_hor * R / (R + H_SR)
    mjerilo = M0 * (1 + Y_SR**2 / (2 * R**2))
    d_proj = d_nul * mjerilo
    return d_hor, d_nul, mjerilo, d_proj


def _metode(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Metode mjerenja duljina", biljeske=(
        "Mehaničke metode (vrpca, invarska žica) danas su za kratke kontrolne mjere. Optičke "
        "(daljinomjerne niti, bazisna letva) su povijesne. Elektronički daljinomjer (EDM) u "
        "totalnoj stanici standard je izmjere, a GNSS duljinu daje posredno iz koordinata."))
    metode = [
        ("Mehaničko", "mjerna vrpca, invarska žica\nkratke mjere, kontrole, frontovi",
         "mm–cm"),
        ("Optičko", "daljinomjerne niti, bazisna letva\npovijesno", "dm"),
        ("Elektroničko (EDM)", "fazni ili impulsni daljinomjer\nu totalnoj stanici", "mm"),
        ("GNSS", "duljina iz koordinata\ndviju točaka", "cm"),
    ]
    for i, (okv, (naslov, opis, tocnost)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 3.0),
                                                           metode, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Metoda {i + 1}", sz=16,
                 boja_naslova=T.ACCENT_1 if i == 2 else T.TEXT_2)
        o = _okvir(s, x + 0.18, y + h - 0.55, w - 0.36, 0.45, ime=f"Točnost {i + 1}")
        _run(o.text_frame.paragraphs[0], "točnost ≈ " + tocnost, 15, T.ACCENT_4, b=True)
    _popis(s, X0, Y0 + 3.4, W - 2 * X0, 1.9, [
        "Mjerna vrpca: korekcije za temperaturu, napetost i provjes; drži se vodoravno",
        "1875.: metarska konvencija; danas je metar definiran brzinom svjetlosti (1983.)",
    ], ime="Napomene", sz=18, razmak=10)


def _edm(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Elektronički daljinomjer (EDM)", biljeske=(
        "Impulsni daljinomjer mjeri vrijeme putovanja impulsa do prizme i natrag. Fazni "
        "uspoređuje fazu odaslanog i vraćenog moduliranog vala: mjeri ostatak Δλ, a broj cijelih "
        "valnih duljina N određuje mjerenjem s više frekvencija. Zato je udaljenost pola "
        "puta signala."))
    pl = c.Platno(s, X0, Y0 + 0.2, 7.6, 3.2, -0.3, 10.5, -1.6, 1.6)
    tocke = [(x / 20, 1.0 * math.sin(x / 20 * 2 * math.pi / 2.4)) for x in range(0, 201)]
    c.poligon(pl, tocke, ime="Val tamo", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, (0, 0), (10.0, 0), ime="Os", boja=T.ACCENT_4, debljina=1, crtkano=True)
    c.tocka(pl, (0, 0), ime="Instrument", vrsta="trokut", boja=T.TEXT_2, d=0.32)
    c.oznaka(pl, (0, 0), "EDM", ime="Natpis EDM", pomak=(0, 0.45), sz=16, b=True, w=0.8)
    c.poligon(pl, [(10.0, -0.6), (10.4, 0.0), (10.0, 0.6)], ime="Prizma",
                       zatvoreno=True, ispuna=T.ACCENT_6, boja=T.TEXT_2, debljina=1.5)
    c.oznaka(pl, (10.2, 0), "prizma", ime="Natpis prizme", pomak=(0, 0.75), sz=16, b=True, w=1.0)
    c.linija(pl, (0, -1.35), (2.4, -1.35), ime="Valna duljina", boja=T.ACCENT_3, debljina=2,
             strelica=True, strelica_pocetak=True)
    c.oznaka(pl, (1.2, -1.35), "λ", ime="Natpis λ", pomak=(0, -0.25), sz=20, i=True, b=True,
             boja=T.ACCENT_3, w=0.4, font=c.FONT_FORMULE)
    c.formula(s, X0, Y0 + 3.6, 7.6, 1.7, [
        "impulsni:  d = c · t / 2",
        "fazni:  d = (N · λ + Δλ) / 2",
    ], ime="Princip", sz=24)
    x = X0 + 8.1
    _popis(s, x, Y0 + 0.2, W - x - X0, 5.1, [
        "Točnost: a + b · ppm (npr. 2 mm + 2 ppm)",
        "Prizma: velik doseg, mm točnost",
        "Bez prizme (reflektorless): fasade, nedostupne točke – pažnja na kut upada",
        "Konstanta prizme i adicijska konstanta instrumenta",
        "Instrument mjeri kosu duljinu d′",
    ], ime="Napomene EDM", sz=17, razmak=8)


def _meteo(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Meteorološka korekcija", biljeske=(
        "Brzina svjetlosti u zraku ovisi o temperaturi, tlaku i vlazi. Instrument je kalibriran "
        "za referentne uvjete; stvarne T i p upisujemo u instrument, koji sam računa korekciju u "
        "ppm. Promjena od 1 °C ili oko 3 hPa daje približno 1 ppm (1 mm na 1 km)."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Promjena uvjeta", "Utjecaj na duljinu", "Na 500 m"],
        ["Temperatura +1 °C", "≈ +1 ppm", "≈ 0,5 mm"],
        ["Tlak −3,6 hPa", "≈ +1 ppm", "≈ 0,5 mm"],
        ["Pogrešno T za 10 °C", "≈ 10 ppm", "≈ 5 mm"],
    ], ime="Meteo", sz=19, visina_retka=0.62, sirine=[4.0, 4.0, W - 2 * X0 - 8.0])
    _popis(s, X0, Y0 + 2.9, W - 2 * X0, 2.4, [
        "Na početku mjerenja izmjeriti T i p i upisati u instrument (ili ppm)",
        "Kod velikih promjena tijekom dana ponoviti",
        "Druga brzinska korekcija (zakrivljenost zrake) – kod vrlo dugih duljina",
    ], ime="Postupak", sz=19, razmak=10)


def _redukcije(prs, W) -> None:
    d_hor, d_nul, mjerilo, d_proj = _lanac()
    s = _slajd(prs, p.SAMO_NASLOV, "Lanac redukcija duljine", biljeske=(
        "Mjerena kosa duljina se najprije reducira na horizont (zenitni kut), zatim na nultu "
        "razinu – elipsoid (srednja visina), pa u ravninu projekcije HTRS96/TM (mjerilo m ovisi "
        "o udaljenosti od srednjeg meridijana). TS DGU propisuje računanje s reduciranim "
        "duljinama. Primjer: točka 85 km istočno od 16° 30′, na 320 m nadmorske visine."))
    koraci = [("d′", "kosa (mjereno)", D_KOSA), ("d", "horizontalna", d_hor),
              ("d₀", "na nultoj razini", d_nul), ("dₚ", "u ravnini projekcije", d_proj)]
    sirina = (W - 2 * X0 - 3 * 0.5) / 4
    for i, (oznaka, opis, d) in enumerate(koraci):
        x = X0 + i * (sirina + 0.5)
        o = _kartica(s, x, Y0 + 0.1, sirina, 1.7, oznaka, f"{opis}\n{_m(d)} m", ime=f"Duljina {i}",
                     sidro=MSO_ANCHOR.MIDDLE, sz=16, ispuna=T.TEXT_2 if i == 3 else T.BACKGROUND_2,
                     boja_naslova=T.BACKGROUND_1 if i == 3 else T.ACCENT_1,
                     boja_teksta=T.BACKGROUND_1 if i == 3 else T.TEXT_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        o.text_frame.paragraphs[0].runs[0].font.size = c.Pt(26)
        if i < 3:
            _strelica(s, x + sirina + 0.08, Y0 + 0.75, 0.34, 0.45, ime=f"Strelica {i + 1}")
    c.formula(s, X0, Y0 + 2.15, W - 2 * X0, 2.0, [
        "horizont:  d = d′ · sin z",
        "nulta razina:  d₀ = d · R / (R + Hsr)",
        "ravnina projekcije:  dₚ = d₀ · m,   m ≈ m₀ · (1 + y² / 2R²)",
    ], ime="Formule", sz=21)
    c.tablica(s, X0, Y0 + 4.35, W - 2 * X0, [
        ["z", "Hsr", "y od sr. meridijana", "m", "dₚ − d"],
        [g.dms_tekst(ZENIT), f"{H_SR:.0f} m", f"{Y_SR / 1000:.0f} km",
         f"{mjerilo:.7f}".replace(".", ","), f"{(d_proj - d_hor) * 1000:+.1f} mm".replace(".", ",")
         .replace("-", "−")],
    ], ime="Podaci primjera", sz=16, visina_retka=0.45,
        sirine=[2.2, 1.6, 3.0, 2.4, W - 2 * X0 - 9.2])


def _centriranje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što još utječe na duljinu", biljeske=(
        "Duljina je osjetljiva na centriranje i visinu signala; kod kratkih duljina i "
        "malih mjerila to su glavni izvori pogrešaka, a ne sam daljinomjer."))
    stavke = [
        ("Centriranje", "pogreška centriranja instrumenta i prizme ulazi izravno u duljinu"),
        ("Vertikalnost štapa", "nagnut štap s prizmom: libela štapa obavezna"),
        ("Konstanta prizme", "pogrešna postavka → sustavna pogreška svih duljina"),
        ("Visina instrumenta i signala", "potrebne za visinsku razliku (11. predavanje)"),
        ("Višestruka refleksija", "staklo, mokre površine kod mjerenja bez prizme"),
        ("Kalibracija", "adicijska konstanta i mjerilo – na kalibracijskoj bazi"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  stavke, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Utjecaj {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 2 else T.TEXT_2)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("EDM", "elektronički daljinomjer: fazni, impulsni"),
        ("Točnost EDM", "a + b · ppm"),
        ("Meteorološka korekcija", "T i p u instrumentu, ≈ 1 ppm / °C"),
        ("Redukcija na horizont", "d = d′ · sin z"),
        ("Nulta razina", "d₀ = d · R / (R + H)"),
        ("Ravnina projekcije", "dₚ = d₀ · m"),
        ("Konstanta prizme", "sustavna pogreška ako je kriva"),
        ("Bez prizme", "fasade, nedostupne točke"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "7. predavanje")
    z.naslovni_predavanja(prs, 7, NASLOV, (
        "Metode mjerenja duljina, elektronički daljinomjer, meteorološka korekcija, lanac "
        "redukcija (horizont, nulta razina, ravnina projekcije) i drugi utjecaji."))
    _metode(prs, W)
    _edm(prs, W)
    _meteo(prs, W)
    z.odjeljak(prs, "Od mjerene do računske duljine", "Redukcije prema TS DGU")
    _redukcije(prs, W)
    _centriranje(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

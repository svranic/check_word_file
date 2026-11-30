"""Prezentacija auditornih vježbi 1: obrada teksta u Wordu i opis vježbe 1 (esej).

Vrijednosti postavki (margine, fontovi, razmaci) iste su kao u profilu vježbe 1
(``profili/word/vjezba_1.toml``) jer ih web provjera provjerava.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.powerpoint.adapteri import predlozak
from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _animacije,
    _kartica,
    _mreza,
    _natuknice,
    _oblik,
    _okvir,
    _ph,
    _pogreske_mreza,
    _popis,
    _postupak,
    _run,
    _slajd,
    _strelica,
    _ukloni,
    _zavrsni,
    naslovni,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p

POVEZNICA = "https://provjera-word.streamlit.app/"


def _sto_je(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Što je Word?", biljeske=(
        "Word je alat za dokumente koji se čitaju i ispisuju. Na studiju: seminari, "
        "izvješća s terenskih vježbi, završni rad."))
    _natuknice(_ph(s, 1), [
        "Program za obradu teksta (Microsoft 365)",
        "Dokument: tekst, naslovi, tablice, slike, formule",
        "Izgled dokumenta određuju stilovi i postavke stranice",
        "Slični programi: Google Docs, LibreOffice Writer",
    ])
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    _ukloni(desno)
    kartice = [
        ("Studij", "seminari, izvješća, završni rad"),
        ("Struka", "tehnička izvješća, elaborati, dopisi"),
        ("Posao", "ponude, zapisnici, upute"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(3, 1, x, Y0 + 0.1, w, 5.1),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Primjena {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _sucelje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sučelje Worda", biljeske=(
        "Pokazati uživo: vrpcu, navigacijsko okno (Prikaz → Navigacijsko okno), ravnalo "
        "i prikaz oznaka oblikovanja (¶)."))
    cw, ch = W - 2 * X0, Y1 - Y0
    _oblik(s, MSO_SHAPE.RECTANGLE, X0, Y0, cw, ch, ime="Prozor", ispuna=T.BACKGROUND_1,
           rub=T.TEXT_2, zaobljenje=None)

    def polje(x, y, w, h, tekst, ime, ispuna=T.BACKGROUND_2, boja=T.TEXT_2, sz=18):
        o = _oblik(s, MSO_SHAPE.RECTANGLE, x, y, w, h, ime=ime, ispuna=ispuna, zaobljenje=None)
        o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _run(o.text_frame.paragraphs[0], tekst, sz, boja, b=True)
        return o

    m = 0.15
    polje(X0 + m, Y0 + m, cw - 2 * m, 0.85, "Vrpca – kartice (Polazno, Umetanje, Izgled…) i naredbe",
          "Vrpca", ispuna=T.TEXT_2, boja=T.BACKGROUND_1)
    gore = Y0 + m + 0.85 + m
    status_h = 0.45
    dolje = Y1 - m - status_h - m
    lw = cw * 0.24
    polje(X0 + m, gore, lw, dolje - gore, "Navigacijsko okno – naslovi poglavlja",
          "Navigacijsko okno")
    sx = X0 + m + lw + m
    sw = X0 + cw - m - sx
    polje(sx, gore, sw, 0.4, "Ravnalo – margine i uvlake", "Ravnalo", sz=14)
    stranica = polje(sx + sw * 0.18, gore + 0.55, sw * 0.64, dolje - gore - 0.55,
                     "Stranica dokumenta", "Stranica", ispuna=T.BACKGROUND_1)
    stranica.line.color.theme_color = T.ACCENT_1
    stranica.line.width = Pt(2)
    polje(X0 + m, Y1 - m - status_h, cw - 2 * m, status_h,
          "Statusna traka · broj stranica i riječi · jezik · prikazi · zumiranje",
          "Statusna traka", sz=14)


def _vrpca(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kartice vrpce", biljeske=(
        "Za vježbu 1 najvažnije su Polazno (stilovi), Izgled (margine, prijelomi) i "
        "Umetanje (broj stranice)."))
    kartice = [
        ("Datoteka", "spremi kao, izvoz u PDF, ispis"),
        ("Polazno", "font, odlomak, stilovi, numeracija"),
        ("Umetanje", "tablice, slike, broj stranice, podnožje"),
        ("Dizajn", "teme, boje i fontovi dokumenta"),
        ("Izgled", "margine, veličina, prijelomi sekcija"),
        ("Reference", "sadržaj, fusnote, citati, literatura"),
        ("Pregled", "pravopis, broj riječi, praćenje promjena"),
        ("Prikaz", "navigacijsko okno, ravnalo, zumiranje"),
    ]
    stupaca = 4 if W > 12 else 2
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(8, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Kartica {naslov}", sidro=MSO_ANCHOR.MIDDLE)


def _stilovi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stilovi – temelj urednog dokumenta", biljeske=(
        "Stil je imenovani skup oblikovanja. Promjena stila odmah mijenja sav tekst u tom stilu. "
        "Naslovi u stilu Naslov 1 pojavljuju se u navigacijskom oknu i u automatskom sadržaju."))
    stilovi = [
        ("Normal (Obično)", "osnovni tekst rada\nCalibri 12 pt, obostrano"),
        ("Heading 1 (Naslov 1)", "naslovi poglavlja\nCalibri 12 pt, podebljano, numerirano"),
    ]
    kw = (W - 2 * X0 - 0.4) / 2
    oblici = []
    for i, (naslov, opis) in enumerate(stilovi):
        oblici.append(_kartica(s, X0 + i * (kw + 0.4), Y0, kw, 1.9, naslov, opis,
                               ime=f"Stil {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18,
                               ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1))
    _popis(s, X0, Y0 + 2.25, W - 2 * X0, Y1 - Y0 - 2.25, [
        "Primjena: označite tekst → Polazno → Stilovi → kliknite stil",
        "Promjena stila: desni klik na stil → Izmijeni (Modify)",
        "Font i odlomak stila: u dijalogu Izmijeni → Oblikovanje → Font / Odlomak",
        "Jedna promjena stila mijenja sve odlomke u tom stilu",
    ], ime="Rad sa stilovima", sz=20, razmak=10)


def _rucno(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stil, a ne ručno oblikovanje", biljeske=(
        "Ručno oblikovanje (gumbi Font, Veličina, Poravnanje na pojedinom tekstu) nadjačava "
        "stil i ne mijenja se kad promijenite stil. Provjera to prijavljuje."))
    kw = (W - 2 * X0 - 0.4) / 2
    kh = Y1 - Y0 - 1.3
    lijevo = _kartica(
        s, X0, Y0, kw, kh, "✗ Ručno oblikovanje",
        "svaki odlomak oblikuje se posebno\npromjena stila ne mijenja taj tekst\n"
        "dokument je neujednačen", ime="Ručno", sz=18, sidro=MSO_ANCHOR.MIDDLE,
        boja_naslova=T.ACCENT_1)
    desno = _kartica(
        s, X0 + kw + 0.4, Y0, kw, kh, "✓ Oblikovanje stilom",
        "oblikovanje se zadaje jednom, u stilu\npromjena stila mijenja cijeli dokument\n"
        "dokument je ujednačen", ime="Stilom", sz=18, sidro=MSO_ANCHOR.MIDDLE,
        boja_naslova=T.ACCENT_5)
    savjet = _okvir(s, X0, Y1 - 1.05, W - 2 * X0, 1.0, ime="Uklanjanje", sidro=MSO_ANCHOR.MIDDLE)
    odlomak = savjet.text_frame.paragraphs[0]
    _run(odlomak, "Uklanjanje ručnog oblikovanja: ", 20, T.TEXT_2, b=True)
    _run(odlomak, "Ctrl + Space (znakovi) · Ctrl + Q (odlomak)", 20)
    _animacije(s, [[lijevo], [desno]])


def _odlomak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Oblikovanje odlomka", biljeske=(
        "Polazno → grupa Odlomak → strelica u kutu otvara dijalog Odlomak. Tu su poravnanje, "
        "uvlake, razmak ispred i iza te prored."))
    lw = (W - 2 * X0) * 0.48
    _popis(s, X0, Y0, lw, Y1 - Y0, [
        "Poravnanje: lijevo, sredina, desno, obostrano",
        "Uvlake: lijevo i desno od margine (sažetak 3,5 cm)",
        "Razmak: ispred i iza odlomka (6 pt)",
        "Prored: razmak između redaka (jednostruko)",
        "Novi odlomak: tipka Enter – ne prazni redovi",
    ], ime="Postavke odlomka", sz=20, razmak=12)
    # Shema: stranica s dva odlomka; drugi (sažetak) ima uvlake s obje strane.
    px = X0 + lw + 0.4
    pw = W - X0 - px
    _oblik(s, MSO_SHAPE.RECTANGLE, px, Y0, pw, Y1 - Y0, ime="Shema stranice", ispuna=T.BACKGROUND_1,
           rub=T.TEXT_2, zaobljenje=None)
    m = 0.35
    _odlomak_shema(s, px + m, Y0 + 0.35, pw - 2 * m, 5, "Obični odlomak", T.ACCENT_4)
    uvlaka = (pw - 2 * m) * 0.2
    _odlomak_shema(s, px + m + uvlaka, Y0 + 2.6, pw - 2 * m - 2 * uvlaka, 4, "Sažetak", T.ACCENT_3)
    for i, x in enumerate((px + m, px + pw - m - uvlaka)):
        _strelica(s, x, Y0 + 2.25, uvlaka, 0.28, ime=f"Uvlaka {i + 1}")
    opis = _okvir(s, px + m, Y1 - 0.75, pw - 2 * m, 0.5, ime="Opis uvlaka")
    opis.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(opis.text_frame.paragraphs[0], "uvlake 3,5 cm lijevo i desno", 18, T.ACCENT_3, b=True)


def _odlomak_shema(s, x, y, w, redaka: int, ime: str, boja) -> None:
    """Retci odlomka kao tanke trake; zadnji redak je kraći."""
    for r in range(redaka):
        sirina = w * (0.6 if r == redaka - 1 else 1)
        _oblik(s, MSO_SHAPE.RECTANGLE, x, y + r * 0.32, sirina, 0.14, ime=f"{ime} – redak {r + 1}",
               ispuna=boja, zaobljenje=None)


def _margine(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Stranica i margine", biljeske=(
        "Margine se postavljaju za svaku sekciju. Naslovnica ima 2,5 cm sa svih strana, a "
        "rad lijevo 3 cm zbog uveza. Veličina papira je A4."))
    h = Y1 - Y0 - 0.1
    w = h * 21 / 29.7
    x, y = X0 + 1.0, Y0 + 0.05
    _oblik(s, MSO_SHAPE.RECTANGLE, x, y, w, h, ime="Stranica A4", ispuna=T.BACKGROUND_1,
           rub=T.TEXT_2, zaobljenje=None)
    gore = dolje = desno = 2.5 / 29.7 * h
    lijevo = 3 / 21 * w
    tekst = _oblik(s, MSO_SHAPE.RECTANGLE, x + lijevo, y + gore, w - lijevo - desno,
                   h - gore - dolje, ime="Područje teksta", ispuna=T.BACKGROUND_2, zaobljenje=None)
    tekst.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    tekst.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(tekst.text_frame.paragraphs[0], "tekst", 18, T.TEXT_2, b=True)
    # Gornja i donja oznaka u margini, bočne izvan stranice.
    oznake = [
        ("2,5 cm", x + w / 2 - 0.5, y - 0.02, 1.0, gore, PP_ALIGN.CENTER),
        ("2,5 cm", x + w / 2 - 0.5, y + h - dolje, 1.0, dolje, PP_ALIGN.CENTER),
        ("3 cm", x - 0.95, y + h / 2 - 0.2, 0.85, 0.4, PP_ALIGN.RIGHT),
        ("2,5 cm", x + w + 0.1, y + h / 2 - 0.2, 0.85, 0.4, PP_ALIGN.LEFT),
    ]
    for i, (natpis, ox, oy, ow, oh, poravnanje) in enumerate(oznake):
        o = _okvir(s, ox, oy, ow, oh, ime=f"Margina {i + 1}", sidro=MSO_ANCHOR.MIDDLE)
        o.text_frame.paragraphs[0].alignment = poravnanje
        _run(o.text_frame.paragraphs[0], natpis, 14, T.ACCENT_1, b=True)
    rx = x + w + 1.0
    _popis(s, rx, Y0, W - X0 - rx, Y1 - Y0, [
        "Veličina: Izgled → Veličina → A4 (21 × 29,7 cm)",
        "Margine: Izgled → Margine → Prilagođene margine",
        "Rad: gore, dolje i desno 2,5 cm, lijevo 3 cm",
        "Naslovnica: 2,5 cm sa svih strana",
        "Primijeni na: Ovu sekciju",
    ], ime="Postavljanje margina", sz=20 if W > 12 else 16, razmak=12)


def _sekcije(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sekcije: naslovnica i rad", biljeske=(
        "Prijelom sekcije omogućuje različite margine i podnožja u istom dokumentu. "
        "Naslovnica je sekcija 1, rad je sekcija 2."))
    sirina = (W - 2 * X0 - 1.4) / 2
    visina = 2.6
    kartice = [
        ("Sekcija 1 – naslovnica", "sveučilište, studij, naslov, ime i prezime, mjesto i godina\n"
                                   "bez broja stranice"),
        ("Sekcija 2 – rad", "sažetak, poglavlja i literatura\nbroj stranice u podnožju"),
    ]
    oblici = []
    for i, (naslov, opis) in enumerate(kartice):
        oblici.append(_kartica(s, X0 + i * (sirina + 1.4), Y0, sirina, visina, naslov, opis,
                               ime=f"Sekcija {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18,
                               ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1))
    _strelica(s, X0 + sirina + 0.3, Y0 + visina / 2 - 0.3, 0.8, 0.6, ime="Prijelom sekcije")
    _popis(s, X0, Y0 + visina + 0.35, W - 2 * X0, Y1 - Y0 - visina - 0.35, [
        "Kursor na kraj naslovnice → Izgled → Prijelomi → Sljedeća stranica",
        "Ne prijelom stranice (Ctrl + Enter) ni niz praznih redova",
        "Oznake prijeloma vidite gumbom ¶ (Polazno → Prikaži sve)",
    ], ime="Umetanje prijeloma", sz=20, razmak=10)
    _animacije(s, [[oblici[1]]])


def _numeracija(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Numeracija naslova i broj stranice", biljeske=(
        "Broj poglavlja i broj stranice ne upisuju se ručno – Word ih sam računa i "
        "osvježava kad se dokument promijeni."))
    _natuknice(_ph(s, 1), [
        "Naslov u stilu Naslov 1",
        "Polazno → Višerazinski popis → 1., 2., 3.",
        "Sažetak nije poglavlje – bez broja",
        "Brojeve ne upisujte ručno",
    ], naslov="Numeracija poglavlja")
    _natuknice(_ph(s, 2), [
        "Umetanje → Broj stranice → Dno stranice",
        "Broj: Calibri 10 pt",
        "Podnožje rada: isključite Poveži s prethodnim",
        "Naslovnica bez broja stranice",
    ], naslov="Broj stranice")


def _odjeljak(prs) -> None:
    s = _slajd(prs, p.ODJELJAK, "Vježba 1 – Esej")
    _ph(s, 1).text_frame.text = "Opis zadatka, postavke i postupak izrade"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Tema je ista za sve, tekst je vaš. Provjerava se oblikovanje dokumenta, a sadržaj "
        "ocjenjuje nastavnik."))
    brojke = [("≥ 4", "stranice s naslovnicom"), ("4", "poglavlja"), ("1", "sažetak"),
              (".docx", "Word dokument")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.9), brojke,
                                                 strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Zahtjev {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(40 if W > 12 else 30)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.3, W - 2 * X0, Y1 - Y0 - 2.3, [
        "Napišite esej: Zašto sam upisala/upisao Studij geodezije i geomatike u Varaždinu",
        "Oblikujte ga prema zadanim postavkama – stilovima, ne ručno",
        "Datoteku spremite kao Ime_Prezime_GiG_OG_Vjezba_1.docx i predajte u e-učenju",
    ], ime="Opis zadatka", sz=20, razmak=12)


def _struktura(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Struktura dokumenta", biljeske=(
        "Svaki klik prikazuje sljedeći dio. Nazivi poglavlja moraju biti upravo ovi jer ih "
        "provjera traži po nazivu."))
    dijelovi = [
        ("Naslovnica", "sekcija 1"),
        ("Sažetak", "bez broja"),
        ("1. Uvod", ""),
        ("2. Studij geodezije i geomatike u Varaždinu", ""),
        ("3. Zaključak", ""),
        ("4. Literatura", "izvori"),
    ]
    stupaca = 3
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, stupaca, X0, Y0, W - 2 * X0, 3.4, 0.35),
                                                   dijelovi, strict=True)):
        oblici.append(_kartica(s, *okv, naslov, opis, ime=f"Dio {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                               sz=16, ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1))
    _popis(s, X0, Y0 + 3.75, W - 2 * X0, Y1 - Y0 - 3.75, [
        "Nazive poglavlja upišite točno ovako, u stilu Naslov 1",
        "Rad se nastavlja na novoj stranici nakon naslovnice",
    ], ime="Napomene", sz=20)
    _animacije(s, [[oblici[1]], oblici[2:6]])


def _postavke(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Postavke dokumenta", biljeske=(
        "Ove vrijednosti provjerava web provjera; isti popis je u opisu zadaće."))
    postavke = [
        ("Tekst (Normal)", "Calibri 12 pt, obostrano\nrazmak 6 pt ispred i iza, prored jednostruki"),
        ("Naslovi (Naslov 1)", "Calibri 12 pt, podebljano, lijevo\nrazmak 6 pt ispred i iza, 1., 2., …"),
        ("Sažetak", "Calibri 12 pt, obostrano\nuvlake 3,5 cm lijevo i desno"),
        ("Margine", "rad: lijevo 3 cm, ostalo 2,5 cm\nnaslovnica: 2,5 cm, papir A4"),
        ("Broj stranice", "dno stranice, Calibri 10 pt\nnaslovnica bez broja"),
        ("Boja i literatura", "sav tekst rada crn\nliteratura Calibri 12 pt"),
    ]
    stupaca = 3 if W > 12 else 2
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                   postavke, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Postavka {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=16 if W > 12 else 14)


_KORACI_1 = [
    ("Novi dokument i spremanje", "Datoteka → Spremi kao: Ime_Prezime_GiG_OG_Vjezba_1.docx"),
    ("Naslovnica", "podaci o studiju, naslov, ime i prezime; zatim prijelom sekcije"),
    ("Stilovi", "izmijenite Normal i Naslov 1 prema postavkama"),
    ("Margine", "naslovnica 2,5 cm; rad lijevo 3 cm, ostalo 2,5 cm"),
]
_KORACI_2 = [
    ("Sadržaj eseja", "sažetak i četiri poglavlja; naslovi u stilu Naslov 1"),
    ("Sažetak", "uvlake 3,5 cm lijevo i desno, naslov bez broja"),
    ("Broj stranice", "Umetanje → Broj stranice, samo u radu, Calibri 10 pt"),
    ("Provjera i predaja", "prihvatite promjene, provjerite datoteku na webu i predajte"),
]


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        f"Prije predaje provjerite datoteku na {POVEZNICA} – provjera se izvodi u pregledniku "
        "i javlja što treba ispraviti."))
    lw = (W - 2 * X0 - 0.4) * 0.6
    stavke = [
        "Naziv Ime_Prezime_GiG_OG_Vjezba_1.docx",
        "Naslovnica kao zasebna sekcija",
        "Margine i veličina stranice A4",
        "Stil Normal: font, veličina, poravnanje, razmaci",
        "Naslovi poglavlja: stil, font, numeracija",
        "Sažetak: font, poravnanje, uvlake",
        "Literatura: font i veličina",
        "Bez ručnog oblikovanja, sav tekst crn",
        "Broj stranice u podnožju rada",
        "Bez praćenih promjena i tekstnih okvira",
    ]
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, lw, Y1 - Y0, ime="Podloga pravila",
           zaobljenje=0.04)
    sz = 18 if W > 12 else 15
    _popis(s, X0 + 0.2, Y0 + 0.1, lw - 0.4, Y1 - Y0 - 0.2, stavke, ime="Pravila", sz=sz,
           znak="✓", boja_znaka="accent5", razmak=4, naslov="Provjerava se", oznake=False)
    rx = X0 + lw + 0.4
    _kartica(s, rx, Y0, W - X0 - rx, Y1 - Y0, "Web provjera",
             f"{POVEZNICA}\n\nučitajte .docx i ispravite stavke označene s ✗\n\n"
             "datoteka se ne sprema i ne šalje nastavniku", ime="Web provjera",
             sidro=MSO_ANCHOR.MIDDLE, sz=16 if W > 12 else 14)


_POGRESKE = [
    ("Ručno oblikovanje", "mijenjajte stil, ne pojedini tekst"),
    ("Ručni brojevi", "numeracija i broj stranice iz Worda"),
    ("Prazni redovi", "razmak ispred i iza umjesto Entera"),
    ("Jedna sekcija", "naslovnicu odvojite prijelomom sekcije"),
    ("Broj na naslovnici", "isključite Poveži s prethodnim"),
    ("Praćene promjene", "prihvatite ih prije predaje"),
]


def izradi(omjer: str) -> bytes:
    """Prezentacija auditornih vježbi 1 u omjeru ``"16:9"`` ili ``"4:3"``."""
    prs = predlozak.osnova(omjer)
    W = predlozak.sirina_in(omjer)
    prs.core_properties.title = "Obrada teksta – Word"
    prs.core_properties.subject = "Osnove geoinformatike – auditorne vježbe"
    prs.core_properties.author = "doc. dr. sc. Saša Vranić"

    naslovni(prs, "Obrada teksta – Word", (
        "Cilj vježbe: upoznati Word, stilove i postavke stranice, a zatim napisati i "
        "oblikovati kratki esej."))
    _sto_je(prs, W)
    _sucelje(prs, W)
    _vrpca(prs, W)
    _stilovi(prs, W)
    _rucno(prs, W)
    _odlomak(prs, W)
    _margine(prs, W)
    _sekcije(prs, W)
    _numeracija(prs, W)
    _odjeljak(prs)
    _zadatak(prs, W)
    _struktura(prs, W)
    _postavke(prs, W)
    _postupak(prs, W, _KORACI_1, 1, "1/2")
    _postupak(prs, W, _KORACI_2, 5, "2/2")
    _provjera(prs, W)
    _pogreske_mreza(prs, W, _POGRESKE)
    _zavrsni(prs)
    return zavrsi(prs)

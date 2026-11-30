"""Vježba 6: tahimetrija i prilozi prema TS DGU (popis koordinata, skica izmjere).

Excel predložak i provjera: ``provjera.excel`` s profilom ``profili/excel/mir_vjezba_6.toml``
(list „Tahimetrija” s blokom popisa koordinata). Skica izmjere radi se u CAD-u s blokovima iz
Zbirke kartografskih znakova DGU (regulativa/Zbirka_2018) i ne provjerava se automatski.
"""

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _krug,
    _mreza,
    _popis,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import OZNAKA
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import primjeri
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Tahimetrija i prilozi DGU"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_6.xlsx"


def _m(v: float, dec: int = 2) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 6", biljeske=(
        "Završna vježba spaja polarnu metodu (V2) i visine (P11) s prilozima geodetskog "
        "elaborata prema TS DGU. Excel dio se provjerava automatski; skica izmjere u CAD-u "
        "predaje se uz Excel i ocjenjuje je nastavnik."))
    brojke = [("6 točaka", "detalja s jednog stajališta"), ("E, N, H", "položaj i visina"),
              ("TS DGU", "popis koordinata + skica"), ("6 bodova", "predaja u 14. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "Orijentacija stajališta i koordinate i visine šest detaljnih točaka",
        "Popis koordinata u stupcima TS za geodetske elaborate (šifre vrste, stabilizacije, "
        "nastanka)",
        "Skica izmjere u CAD-u: točke kao blok 'tocke', znakovi iz Zbirke DGU",
    ], ime="Ciljevi", sz=20, razmak=12)


def _list(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "List „Tahimetrija” u Excelu", biljeske=(
        "Gornji dio je obrazac tahimetrije, donji je popis koordinata. Šifre u popisu su "
        "zadane, a E, N i visinu terena preuzimate formulama iz gornjeg dijela, zaokruženo na "
        "dvije decimale."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Dio", "Sadržaj", "Retci"],
        ["Stajalište S", "y, x, H (M–O) i visina instrumenta i (J8)", "8"],
        ["Orijentacija T", "y, x (M–N) i očitanje rT (C–E)", "9"],
        ["z_or", "orijentacijski kut (C–E) – rezultat", "10"],
        ["Detaljne točke", "zadano r, z, d′, s → rezultati d, ΔH, y, x, H (K–O)", "12–17"],
        ["Popis koordinata", "broj, E, N, visina, (visina voda), vrsta, stabilizacija, nastanak",
         "21–26"],
    ], ime="Raspored", sz=16, visina_retka=0.6, sirine=[2.6, 8.0, W - 2 * X0 - 10.6])
    _popis(s, X0, Y0 + 4.0, W - 2 * X0, 1.3, [
        "Pomoćni izračuni (decimalni stupnjevi, smjerni kutovi) od stupca Q",
        "U popisu: =ROUND(M12;2) itd. – koordinate na dvije decimale",
    ], ime="Napomene", sz=17, razmak=8)


def _primjer(prs, W) -> None:
    u, r = primjeri.tahimetrija()
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer: popis koordinata", biljeske=(
        "Riješen primjer (osobni zadaci imaju drukčije podatke). Šifre: vrsta 21 lomna točka "
        "međe, 23 međa i zgrada, 31 zgrada, 41 način uporabe; stabilizacija 1 trajna oznaka, "
        "6 bez oznake, 9 zgrada/zid; nastanak 5 polarna izmjera."))
    redovi = [["1 Broj", "2 E HTRS96/TM", "3 N HTRS96/TM", "4 H terena", "6 Vrsta", "7 Stab.",
               "8 Nastanak"]]
    for red in range(12, 18):
        redovi.append([f"{u[f'broj{red}']:.0f}", _m(r[f"pe{red}"]), _m(r[f"pn{red}"]),
                       _m(r[f"ph{red}"]), f"{u[f'vrsta{red}']:.0f}", f"{u[f'stab{red}']:.0f}",
                       f"{u[f'nast{red}']:.0f}"])
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Popis", sz=16, visina_retka=0.5,
              sirine=[1.3, 2.4, 2.6, 1.8, 1.4, 1.3, W - 2 * X0 - 10.8])
    c.formula(s, X0, Y0 + 3.9, W - 2 * X0, 1.3, [
        f"z_or = {g.dms_tekst(r['z_or'])}    ·    stajalište H = {_m(u['hs'], 3)} m,  "
        f"i = {_m(u['i'], 3)} m",
    ], ime="Orijentacija", sz=20, poravnanje=PP_ALIGN.CENTER)


def _skica(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Skica izmjere u CAD-u (DGU)", biljeske=(
        "Skicu radite u AutoCAD-u (ili drugom CAD-u koji čita DWG/DXF) na temelju koordinata "
        "iz popisa. Blokove i tipove linija uzmite iz Zbirke kartografskih znakova DGU "
        "(1000_BLOKOVI.dwg, 1000.lin), a stilove ispisa iz dodatka TS za DKP i DGE (.ctb)."))
    koraci = [
        ("Uvoz točaka", "koordinate iz popisa (E, N) – CSV ili skripta"),
        ("Blok 'tocke'", "na sloju 8_tocke-novo, s atributima broja i šifri"),
        ("Linije", "međe, zgrade, način uporabe – propisani slojevi i linije"),
        ("Kartografski znakovi", "blokovi iz 1000_BLOKOVI.dwg (Zbirka DGU)"),
        ("Mjerilo 1 : 500", "predložak skice izmjere (Dodatak 2, 05.0)"),
        ("Predaja", "DXF uz Excel datoteku"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.75,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj {i + 1}", sz=18)


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak i predaja", biljeske=(
        "Excel dio provjerava aplikacija; skicu ocjenjuje nastavnik prema TS za DKP i DGE."))
    _popis(s, X0, Y0 + 0.1, W - 2 * X0, 5.2, [
        f"Predaja: {NAZIV_DATOTEKE} + Ime_Prezime_{OZNAKA}_Vjezba_6_skica.dxf · rok: 14. tjedan "
        "· 6 bodova",
        "Excel: orijentacija, d, ΔH, y, x, H za šest točaka i popis koordinata – formulama",
        "Skica: sve točke s brojevima, linije prema šiframa, znakovi DGU",
        "Prije predaje provjerite Excel datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=20, razmak=12)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Prve četiri pogreške aplikacija za samoprovjeru prepoznaje u Excel dijelu."))
    pogreske = [
        ("Zenitni kut kao vertikalni", "d = d′·sin z (z od zenita)"),
        ("Bez i − s", "ΔH = d′·cos z + i − s"),
        ("ν bez orijentacije", "ν = r + z_or, svedeno na 0–360°"),
        ("Upisani brojevi u popisu", "E, N, H formulama (ROUND na 2 decimale)"),
        ("Točke na krivom sloju", "detaljne točke: 8_tocke-novo"),
        ("Vlastiti znakovi", "samo blokovi iz Zbirke DGU"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 6")
    z.naslovni_vjezbe(prs, 6, NASLOV, (
        "Vježba 6: tahimetrija (orijentacija, koordinate i visine detaljnih točaka), popis "
        "koordinata u stupcima TS DGU i skica izmjere s blokovima iz Zbirke DGU."))
    _cilj(prs, W)
    _list(prs, W)
    _primjer(prs, W)
    _skica(prs, W)
    z.odjeljak(prs, "Vježba 6 – zadatak", "Excel, skica izmjere, predaja")
    _zadatak(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

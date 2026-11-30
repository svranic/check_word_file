"""Vježba 3: obrada girusnih mjerenja i zenitnih kutova (trigonometrijski obrasci br. 1 i 1v).

Prati Teren 1 (5. tjedan): mjerenje pravaca girusnom metodom na poligonu. Excel predložak i
provjera: ``provjera.excel`` s profilom ``profili/excel/mir_vjezba_3.toml`` (listovi
„Girusi” i „Zenitni kutovi”). Primjer je iz Primjer_PV.pdf (stajalište P1).
"""

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.excel.jezgra.zadaci import ZADACI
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
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Obrada girusa"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_3.xlsx"

# Trigonometrijski obrazac br. 1 (Primjer_PV.pdf), stajalište P1, jedan girus.
PRIMJER = (("P2", (0, 0, 1), (180, 0, 12)), ("P6", (2, 43, 19), (182, 43, 27)),
           ("P8", (306, 1, 4), (126, 1, 16)), ("P3", (59, 40, 54), (239, 40, 59)))


def _izracun_primjera():
    u = {}
    for k, (_, i1, i2) in enumerate(PRIMJER, start=1):
        for kljuc, kut in ((f"i1{k}", i1), (f"ii1{k}", i2), (f"i2{k}", i1), (f"ii2{k}", i2)):
            u[f"{kljuc}_st"], u[f"{kljuc}_min"], u[f"{kljuc}_sek"] = kut
    return ZADACI["girus"].izracun(u)


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 3", biljeske=(
        "Na Terenu 1 grupa mjeri pravce girusnom metodom na točkama poligona. Ovdje učimo kako "
        "se ta mjerenja obrađuju u obrascu: 2c, sredine, reducirane sredine i konačni pravci, "
        "te zenitni kutovi s indeksnom pogreškom."))
    brojke = [("2 girusa", "po 4 vizure"), ("2c", "kontrola mjerenja"), ("z, i", "zenitni kutovi"),
              ("5 bodova", "predaja u 7. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "List „Girusi”: trigonometrijski obrazac br. 1 – pravci iz dva girusa",
        "List „Zenitni kutovi”: obrazac br. 1v – indeksna pogreška i zenitni kut",
        "Konačni pravci su ulaz za poligonski vlak (vježba 4)",
    ], ime="Ciljevi", sz=20, razmak=12)


def _postupak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Girusna metoda na terenu", biljeske=(
        "Jedan girus: u I. položaju viziramo sve točke redom u smjeru kazaljke na satu "
        "(počevši od početnog pravca), zatim prebacimo durbin i u II. položaju idemo unatrag. "
        "Drugi girus počinje s limbom pomaknutim za 180°/n (za n = 2 to je 90°), tako da se "
        "koriste različiti dijelovi kruga."))
    pl = c.Platno(s, X0, Y0 + 0.1, 5.8, 5.2, -3.2, 3.2, -3.0, 3.2)
    st = (0.0, 0.0)
    smjerovi = (20, 105, 200, 300)
    for k, smjer in enumerate(smjerovi, start=1):
        t = c.polarno(st, smjer, 2.6)
        c.linija(pl, st, t, ime=f"Vizura T{k}", boja=T.TEXT_2, debljina=2)
        c.tocka(pl, t, ime=f"Točka T{k}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        c.oznaka(pl, t, f"T{k}", ime=f"Natpis T{k}", pomak=(0.3, -0.2), sz=17, b=True, w=0.5)
    c.luk(pl, st, 1.0, smjerovi[0], smjerovi[-1], ime="I. položaj", boja=T.ACCENT_3, debljina=3,
          strelica=True)
    luk2 = c.luk(pl, st, 1.5, smjerovi[0], smjerovi[-1], ime="II. položaj (unatrag)",
                 boja=T.ACCENT_1, debljina=3)
    luk2.line._get_or_add_ln().append(c.parse_xml(
        f'<a:headEnd {c.NS} type="triangle" w="med" len="med"/>'))
    c.tocka(pl, st, ime="Stajalište", vrsta="trokut", boja=T.ACCENT_1, d=0.26)
    x = X0 + 6.3
    koraci = [
        ("I. položaj", "T1 → T2 → T3 → T4 (u smjeru kazaljke)"),
        ("Prebaci durbin", "kroz zenit, alhidada za 180°"),
        ("II. položaj", "T4 → T3 → T2 → T1 (unatrag)"),
        ("2. girus", "limb pomaknut za 90°, isti postupak"),
        ("Zapisnik", "očitanja, visina instrumenta i signala"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(5, 1, x, Y0 + 0.1, W - x - X0, 5.2, 0.12),
                                                  koraci, strict=True)):
        xx, yy, ww, hh = okv
        _kartica(s, xx, yy, ww, hh, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.6,
                 sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 boja_naslova=T.ACCENT_3 if i == 0 else T.ACCENT_1 if i == 2 else T.TEXT_2)
        _krug(s, xx + 0.15, yy + hh / 2 - 0.22, 0.44, str(i + 1), ime=f"Broj koraka {i + 1}",
              sz=15)


def _obrazac(prs, W) -> None:
    r = _izracun_primjera()
    s = _slajd(prs, p.SAMO_NASLOV, "Obrazac br. 1: primjer jednog girusa", biljeske=(
        "Primjer s terena (stajalište P1). Kod P8 je II. očitanje manje od I. (126° < 306°), "
        "pa se 180° dodaje umjesto oduzima. 2c je približno isti za sve vizure (5″–12″) – "
        "mjerenje je ispravno."))
    redovi = [["Vizura", "I. položaj", "II. položaj", "2c (″)", "Sredina", "Reducirana sredina"]]
    for k, (tocka, i1, i2) in enumerate(PRIMJER, start=1):
        kut1, kut2 = g.iz_dms(*i1), g.iz_dms(*i2)
        sredina = (kut1 + r[f"c2_1{k}"] / 7200) % 360
        redovi.append([f"P1 → {tocka}", g.dms_tekst(kut1), g.dms_tekst(kut2),
                       g.sek_tekst(r[f"c2_1{k}"]), g.dms_tekst(sredina, 1),
                       g.dms_tekst(r[f"red_1{k}"], 1)])
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Obrazac 1", sz=17, visina_retka=0.58,
              sirine=[1.6, 2.1, 2.1, 1.3, 2.5, W - 2 * X0 - 9.6])
    c.formula(s, X0, Y0 + 3.2, 7.2, 2.1, [
        "2c = II − I − 180°   (ako je II > I)",
        "2c = II − I + 180°   (ako je II < I)",
        "sredina = I + 2c / 2",
        "reducirana = sredina − sredina(T1)",
    ], ime="Formule", sz=20)
    x = X0 + 7.6
    _popis(s, x, Y0 + 3.2, W - x - X0, 2.1, [
        "Početni pravac ima reduciranu sredinu 0°",
        "Konačni pravac = sredina iz svih girusa",
        "Sekunde sredine mogu imati ,5",
    ], ime="Napomene", sz=17, razmak=8)


def _excel(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "U Excelu", biljeske=(
        "Pomoćne ćelije od stupca M: očitanja u decimalnim stupnjevima. MOD(…;360) svodi "
        "reduciranu sredinu na 0–360° kad je sredina manja od početne."))
    stavke = [
        ("Očitanje u stupnjevima", "M8 =C8+D8/60+E8/3600   N8 =F8+G8/60+H8/3600"),
        ("2c u sekundama", "=IF(N8>M8;N8-M8-180;N8-M8+180)*3600"),
        ("Sredina", "=MOD(M8+I8/7200;360)"),
        ("Reducirana sredina", "=MOD(O8-O$8;360)"),
        ("Konačni pravac", "=(P8+P13)/2"),
        ("Zenitni kut", "z =(KL-KD+360)/2   i =(KL+KD-360)/2*3600"),
    ]
    for i, (okv, (naslov, formula)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                            0.25), stavke, strict=True)):
        o = _kartica(s, *okv, naslov, formula, ime=f"Excel {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=16)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = "Consolas"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Osobni predložak s vlastitim podacima preuzimate u e-učenju; ime, prezime i JMBAG "
        "su zaključani, a formule pišete sami."))
    zadaci = [
        ("List „Girusi”", "zadano: očitanja I. i II. položaja, 2 girusa × 4 vizure\n"
                          "traži se: 2c, reducirane sredine, konačni pravci"),
        ("List „Zenitni kutovi”", "zadano: KL i KD za 4 vizure\n"
                                  "traži se: indeksna pogreška i, zenitni kut z"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(2, 2, X0, Y0, W - 2 * X0, 2.3),
                                                  zadaci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Zadatak {i + 1}", sz=17)
    _popis(s, X0, Y0 + 2.7, W - 2 * X0, 2.6, [
        f"Predaja: {NAZIV_DATOTEKE} · rok: 7. tjedan · 5 bodova",
        "Kutovi u ° ′ ″ (sekunde smiju imati decimalu), 2c i i u sekundama",
        "Svaki rezultat mora biti formula; provjera ih izvodi i na drugim podacima",
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=19, razmak=10)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Ove pogreške aplikacija za samoprovjeru prepoznaje i javlja."))
    pogreske = [
        ("Uvijek − 180°", "kad je II < I, 180° se dodaje (IF)"),
        ("2c u stupnjevima", "2c se upisuje u sekundama"),
        ("Sredina (I + II) / 2", "bez ∓ 180° sredina je pogrešna"),
        ("Negativna reducirana", "svedite na 0°–360° s MOD"),
        ("Konačni bez redukcije", "sredina girusa iz reduciranih sredina"),
        ("Zamijenjeni KL i KD", "z = (KL − KD + 360°) / 2"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 3")
    z.naslovni_vjezbe(prs, 3, NASLOV, (
        "Vježba 3: girusna metoda na terenu, obrada u trigonometrijskom obrascu br. 1 (2c, "
        "reducirane sredine, konačni pravci) i zenitni kutovi (obrazac 1v)."))
    _cilj(prs, W)
    _postupak(prs, W)
    _obrazac(prs, W)
    _excel(prs, W)
    z.odjeljak(prs, "Vježba 3 – zadatak", "Osobni predložak, predaja i provjera")
    _zadatak(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)


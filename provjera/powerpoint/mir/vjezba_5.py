"""Vježba 5: obostrano priključen nivelmanski vlak (nivelmanski obrazac br. 1).

Excel predložak i provjera: ``provjera.excel`` s profilom ``profili/excel/mir_vjezba_5.toml``
(list „Nivelmanski vlak”). Primjer je isti kao u 10. predavanju (``primjeri.nivelman``).
"""

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.excel.jezgra.zadaci import KONSTANTA_LETVE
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

NASLOV = "Nivelmanski vlak"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_5.xlsx"


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 5", biljeske=(
        "Vježba primjenjuje 10. predavanje i prati Teren 2 (tehnički nivelman). Svaki student "
        "dobiva vlastite podatke: visine repera, duljine vizura i očitanja na dvije podjele."))
    brojke = [("6 stajališta", "RA → RB"), ("2 podjele", "kontrola očitanja"),
              ("fh", "visinska nesuglasica"), ("5 bodova", "predaja u 11. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "Visinske razlike iz obje podjele letve i njihova kontrola",
        "Nesuglasica fh i popravci proporcionalni duljini nivelmana",
        "Visine veznih točaka VT1–VT5; zadnja mora biti jednaka HB",
    ], ime="Ciljevi", sz=20, razmak=12)


def _obrazac(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Nivelmanski obrazac u Excelu", biljeske=(
        f"Druga podjela letve u zadacima pomaknuta je za {KONSTANTA_LETVE} mm u odnosu na prvu, "
        "pa se očitanja razlikuju, ali Δh iz obje podjele mora biti gotovo ista (± 1–2 mm)."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Stupci", "Sadržaj", "Retci"],
        ["C–D", "duljine vizura do zadnje i prednje letve (m)", "9–14"],
        ["E–F", "1. podjela: Z1, P1 (mm)", "9–14"],
        ["G–H", "2. podjela: Z2, P2 (mm)", "9–14"],
        ["I–K", "Δh₁, Δh₂ i kontrola Δh₁ − Δh₂ (mm)", "9–14"],
        ["L–M", "srednja Δh i popravak v (mm); ΣΔh i fh u L17, M17", "9–14, 17"],
        ["N", "visine: HA (N8), vezne točke, kontrola (N14), HB (N15)", "8–15"],
        ["D17", "ΣL – zbroj svih vizura (m)", "17"],
    ], ime="Raspored", sz=16, visina_retka=0.55, sirine=[1.4, 7.4, W - 2 * X0 - 8.8])
    _popis(s, X0, Y0 + 4.7, W - 2 * X0, 0.7, [
        "Pomoćni izračuni (npr. L stajališta = zadnja + prednja vizura) od stupca P",
    ], ime="Napomena", sz=17)


def _primjer(prs, W) -> None:
    u, r = primjeri.nivelman()
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer: prvo stajalište", biljeske=(
        "Cijeli primjer je u 10. predavanju. Ovdje korak po korak za stajalište S1."))
    red = 9
    L = u[f"dz{red}"] + u[f"dp{red}"]
    koraci = [
        ("Δh₁ = Z1 − P1", f"{u['z19']:.0f} − {u['p19']:.0f} = {r['dh19']:.0f} mm"),
        ("Δh₂ = Z2 − P2", f"{u['z29']:.0f} − {u['p29']:.0f} = {r['dh29']:.0f} mm"),
        ("Kontrola", f"Δh₁ − Δh₂ = {r['k9']:.0f} mm"),
        ("Srednja Δh", f"({r['dh19']:.0f} + {r['dh29']:.0f}) / 2 = {r['dh9']:.1f} mm"),
        ("Popravak", f"v = fh · L / ΣL = {r['fh']:.1f} · {L:.1f} / {r['suma_l']:.1f} = "
                     f"{r['v9']:.2f} mm"),
        ("Visina VT1", f"H = {u['ha']:.3f} + ({r['dh9']:.1f} + {r['v9']:.2f}) / 1000 = "
                       f"{r['h9']:.4f} m"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis.replace(".", ",").replace("-", "−"), ime=f"Korak {i + 1}",
                 uvlaka=0.75, sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.27, 0.54, str(i + 1), ime=f"Broj {i + 1}", sz=18)


def _excel(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključne formule u Excelu", biljeske=(
        "Adrese iz rješenja; pomoćne ćelije mogu biti drugdje (od stupca P)."))
    stavke = [
        ("Δh₁, Δh₂", "=E9-F9   =G9-H9"),
        ("Srednja Δh", "=(I9+J9)/2"),
        ("ΣL", "=SUM(P9:P14)   (P9 =C9+D9)"),
        ("fh u mm", "=(N15-N8)*1000-L17"),
        ("Popravak", "=$M$17*P9/$D$17"),
        ("Visina", "=N8+(L9+M9)/1000"),
    ]
    for i, (okv, (naslov, formula)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                            0.25), stavke, strict=True)):
        o = _kartica(s, *okv, naslov, formula, ime=f"Excel {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=17)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = "Consolas"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak i predaja", biljeske=(
        "Osobni predložak s vlastitim podacima preuzimate u e-učenju; ime, prezime i JMBAG su "
        "zaključani, a formule pišete sami."))
    _popis(s, X0, Y0 + 0.1, W - 2 * X0, 5.2, [
        f"Predaja: {NAZIV_DATOTEKE} · rok: 11. tjedan · 5 bodova",
        "List „Nivelmanski vlak”: svi žuti rezultati formulama",
        "Δh, kontrole i popravci u mm; visine u m na 0,1 mm",
        "Kontrola: visina na kraju S6 jednaka zadanoj HB",
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=20, razmak=12)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Ove pogreške aplikacija za samoprovjeru prepoznaje i javlja."))
    pogreske = [
        ("P − Z umjesto Z − P", "Δh = zadnja − prednja"),
        ("Miješanje m i mm", "Δh i fh u mm, visine u m (/ 1000)"),
        ("fh s krivim predznakom", "TREBA − IMA: (HB − HA) − ΣΔh"),
        ("L samo jedne vizure", "L stajališta = zadnja + prednja"),
        ("Jednaki popravci", "proporcionalni duljini: fh · L / ΣL"),
        ("Visina bez popravka", "H = prethodna + (Δh + v) / 1000"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 5")
    z.naslovni_vjezbe(prs, 5, NASLOV, (
        "Vježba 5: obostrano priključen nivelmanski vlak – Δh iz dvije podjele letve, "
        "nesuglasica fh, popravci i visine veznih točaka."))
    _cilj(prs, W)
    _obrazac(prs, W)
    _primjer(prs, W)
    _excel(prs, W)
    z.odjeljak(prs, "Vježba 5 – zadatak", "Osobni predložak, predaja i provjera")
    _zadatak(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

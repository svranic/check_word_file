"""Izrada Excel predloška vježbe (openpyxl): obrazac za svaki zadatak profila.

Ulazne ćelije su plave, ćelije za formule žute, a stupci od M nadalje su slobodno
područje za pomoćne izračune. List je zaštićen lozinkom tako da student ne može
pomaknuti ćelije obrasca ni promijeniti zaglavlje (retci 1–4: ime, prezime i JMBAG); žute
ćelije i slobodno područje ostaju otključani. Zaštićena je i struktura radne knjige
(listovi se ne mogu dodavati, brisati ni preimenovati). Osobni predložak ima upisane i zaključane ulazne podatke studenta te
JMBAG u prilagođenim svojstvima datoteke. Kod raspodjele "redom" ili "nasumicno" osobni
predložak ima samo list dodijeljenog zadatka.
"""

import io
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.packaging.custom import StringProperty
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.worksheet import Worksheet

from provjera.excel.adapteri.rjesenja import RJESENJA
from provjera.excel.jezgra import dodjela
from provjera.excel.jezgra.profil import ProfilExcel
from provjera.excel.jezgra.provjera import (
    ADRESA_JMBAG,
    ADRESA_STUDENTA,
    SVOJSTVO_JMBAG,
    SVOJSTVO_STUDENT,
    SVOJSTVO_VJEZBA,
    SVOJSTVO_ZADATAK,
)
from provjera.excel.jezgra.zadaci import ZADACI, Vrsta, Zadatak, osobni_podaci
from provjera.zajednicko import naziv

PLAVA = PatternFill("solid", fgColor="DDEBF7")
ZUTA = PatternFill("solid", fgColor="FFF2CC")
SIVA = PatternFill("solid", fgColor="EDEDED")
_TANKO = Side(style="thin", color="808080")
OKVIR = Border(left=_TANKO, right=_TANKO, top=_TANKO, bottom=_TANKO)
SREDINA = Alignment(horizontal="center", vertical="center", wrap_text=True)
SLOBODNO_OD, SLOBODNO_DO = "M", "Z"
SLOBODNO_REDAKA = 60


@dataclass(frozen=True)
class StudentPredloska:
    ime: str
    prezime: str
    jmbag: str


# Oznake obrazaca: adresa → tekst; spojene ćelije; širine stupaca.
_OZNAKE: dict[str, dict[str, str]] = {
    "sinus": {
        "B6": "Trokut", "C6": "Mjereni kutovi", "F6": "Izjednačeni kutovi", "I6": "sin",
        "J6": "b·cos γ′\nc·cos β′", "K6": "Duljine", "L6": "Opis duljine",
        "C7": "°", "D7": "′", "E7": "″", "F7": "°", "G7": "′", "H7": "″", "I7": "sin α′, β′, γ′",
        "K7": "m", "B8": "α", "B9": "β", "B10": "γ", "B11": "Σ",
        "L8": "a – mjerena duljina", "L9": "b = m · sin β′", "L10": "c = m · sin γ′",
        "L13": "a = b·cos γ′ + c·cos β′ (kontrola)",
        "C12": "fβ = 180° − Σ  (″)", "C13": "vβ = fβ / 3  (″)", "H12": "m =",
        "F12": "Σv = fβ (cijele ″)",
        "I13": "← b·cos γ′ / c·cos β′ →",
    },
    "kosinus": {
        "B6": "Kut", "C6": "Kutovi", "F6": "Duljine", "I6": "Veličina", "J6": "Vrijednost",
        "C7": "°", "D7": "′", "E7": "″", "G7": "m",
        "B8": "α (mjereno)", "B9": "β", "B10": "γ", "B11": "Σ = 180°",
        "F8": "b", "F9": "c", "F13": "a = (b/sin β)·sin α", "F14": "a = (c/sin γ)·sin α",
        "I8": "b²", "I9": "c²", "I10": "cos α", "I11": "2bc · cos α", "I12": "a²", "I13": "a",
        "I14": "cos β", "I15": "cos γ",
    },
    "tangens": {
        "B6": "Kut", "C6": "+/−", "D6": "Kutovi", "G6": "Duljine", "J6": "Veličina", "K6": "Vrijednost",
        "D7": "°", "E7": "′", "F7": "″", "H7": "m",
        "B8": "α (mjereno)", "B9": "β", "B10": "γ", "B11": "Σ = 180°", "B12": "(β + γ) / 2",
        "B13": "(β − γ) / 2",
        "G8": "b", "G9": "c", "G10": "a", "G13": "Kontrola a",
        "J8": "α / 2  (°)", "J9": "B = cot(α / 2)", "J10": "b − c", "J11": "b + c",
        "J12": "A = (b − c) / (b + c)", "J13": "arctan(A · B)  (°)",
    },
    "smjerni": {
        "B6": "Točka", "C6": "Koordinate (HTRS96/TM)", "E6": "Koordinatne razlike",
        "G6": "Kvadrant", "H6": "Smjerni kut ν", "K6": "Duljina",
        "C7": "y (E)", "D7": "x (N)", "E7": "Δy", "F7": "Δx", "G7": "1–4",
        "H7": "°", "I7": "′", "J7": "″", "K7": "d (m)",
        "B8": "A (stajalište)", "B9": "1", "B10": "2", "B11": "3", "B12": "4",
        "B14": "ν 1→A", "C14": "obrnuti smjerni kut: ν1A = νA1 ± 180°",
    },
    "polarno": {
        "B6": "Točka", "C6": "Koordinate (HTRS96/TM)", "E6": "Očitanje r", "H6": "Duljina",
        "I6": "Smjerni kut ν",
        "C7": "y (E)", "D7": "x (N)", "E7": "°", "F7": "′", "G7": "″", "H7": "d (m)",
        "I7": "°", "J7": "′", "K7": "″",
        "B8": "S (stajalište)", "B9": "T (orijentacija)", "B10": "z (orijentacijski kut)",
        "C10": "z = ν_ST − r_T", "B11": "1", "B12": "2", "B13": "3",
    },
    "girus": {
        "B6": "Vizura", "C6": "I. položaj durbina", "F6": "II. položaj durbina",
        "I6": "2c = II − I ∓ 180°", "J6": "Reducirana sredina",
        "C7": "°", "D7": "′", "E7": "″", "F7": "°", "G7": "′", "H7": "″", "I7": "″",
        "J7": "°", "K7": "′", "L7": "″",
        **{f"B{8 + (g - 1) * 5 + k - 1}": f"{g}. girus – T{k}" for g in (1, 2) for k in (1, 2, 3, 4)},
        "B18": "Konačni pravci – sredina reduciranih sredina iz oba girusa",
        **{f"B{18 + k}": f"T{k}" for k in (1, 2, 3, 4)},
    },
    "zenit": {
        "B6": "Vizura", "C6": "KL (I. položaj)", "F6": "KD (II. položaj)",
        "I6": "Indeksna pogreška i", "J6": "Zenitni kut z",
        "C7": "°", "D7": "′", "E7": "″", "F7": "°", "G7": "′", "H7": "″", "I7": "″",
        "J7": "°", "K7": "′", "L7": "″",
        **{f"B{7 + k}": f"T{k}" for k in (1, 2, 3, 4)},
    },
    "poligon": {
        "B6": "Točka", "C6": "Lijevi kut β (mjereno)", "F6": "vβ", "G6": "Smjerni kut ν",
        "J6": "d", "K6": "Δy", "L6": "Δx", "M6": "vy", "N6": "vx", "O6": "y (E)", "P6": "x (N)",
        "C7": "°", "D7": "′", "E7": "″", "F7": "″", "G7": "°", "H7": "′", "I7": "″", "J7": "m",
        "K7": "m", "L7": "m", "M7": "m", "N7": "m", "O7": "m", "P7": "m",
        "B8": "P", "B9": "A", "B10": "1", "B11": "2", "B12": "3", "B13": "B", "B14": "Q",
        "B15": "Nesuglasice", "F15": "fβ (″)", "J15": "Σd", "K15": "fy", "L15": "fx",
        "M15": "fd",
    },
    "nivelman": {
        "B6": "Stajalište", "C6": "Duljina vizure", "E6": "1. podjela", "G6": "2. podjela",
        "I6": "Δh₁", "J6": "Δh₂", "K6": "Kontrola", "L6": "Δh", "M6": "v", "N6": "Visina H",
        "C7": "zadnja (m)", "D7": "prednja (m)", "E7": "Z1 (mm)", "F7": "P1 (mm)",
        "G7": "Z2 (mm)", "H7": "P2 (mm)", "I7": "mm", "J7": "mm", "K7": "Δh₁ − Δh₂",
        "L7": "mm", "M7": "mm", "N7": "m",
        "B8": "RA (zadano)", **{f"B{8 + k}": f"S{k} → VT{k}" for k in range(1, 6)},
        "B14": "S6 → RB (kontrola)", "B15": "RB (zadano)",
        "B16": "Zbroj / nesuglasica", "D16": "ΣL (m)", "L16": "ΣΔh (mm)", "M16": "fh (mm)",
    },
    "tahimetrija": {
        "B6": "Točka", "C6": "Očitanje r", "F6": "Zenitni kut z", "I6": "d′", "J6": "s / i",
        "K6": "d", "L6": "ΔH", "M6": "y (E)", "N6": "x (N)", "O6": "H",
        "C7": "°", "D7": "′", "E7": "″", "F7": "°", "G7": "′", "H7": "″", "I7": "m", "J7": "m",
        "K7": "m", "L7": "m", "M7": "m", "N7": "m", "O7": "m",
        "B8": "S (stajalište), i →", "B9": "T (orijentacija)", "B10": "z (orijentacijski kut)",
        "F10": "z = νST − rT", "B11": "Detaljne točke",
        "B19": "POPIS KOORDINATA (TS DGU, stupci 1–8)",
        "B20": "1 Broj točke", "C20": "2 E HTRS96/TM", "D20": "3 N HTRS96/TM",
        "E20": "4 Visina terena HVRS71", "F20": "5 Visina voda", "G20": "6 Vrsta točke",
        "H20": "7 Stabilizacija", "I20": "8 Nastanak",
    },
}
_SPOJENO: dict[str, tuple[str, ...]] = {
    "sinus": ("C6:E6", "F6:H6", "C12:D12", "C13:D13", "F12:G12"),
    "kosinus": ("C6:E6", "F6:G6"),
    "tangens": ("D6:F6", "G6:H6"),
    "smjerni": ("C6:D6", "E6:F6", "H6:J6", "C14:G14"),
    "polarno": ("C6:D6", "E6:G6", "I6:K6", "C10:H10"),
    "girus": ("C6:E6", "F6:H6", "J6:L6", "B18:L18"),
    "zenit": ("C6:E6", "F6:H6", "J6:L6"),
    "poligon": ("C6:E6", "G6:I6"),
    "nivelman": ("C6:D6", "E6:F6", "G6:H6"),
    "tahimetrija": ("C6:E6", "F6:H6", "F10:I10", "B19:I19"),
}
_SIRINE: dict[str, dict[str, float]] = {
    "sinus": {"A": 3, "B": 10, "I": 13, "J": 14, "K": 12, "L": 34},
    "kosinus": {"A": 3, "B": 14, "F": 20, "G": 12, "H": 3, "I": 14, "J": 16},
    "tangens": {"A": 3, "B": 14, "C": 6, "G": 12, "H": 12, "I": 3, "J": 22, "K": 16},
    "smjerni": {"A": 3, "B": 15, "C": 14, "D": 14, "E": 11, "F": 11, "G": 10, "K": 12, "L": 3},
    "polarno": {"A": 3, "B": 22, "C": 14, "D": 14, "H": 11, "L": 3},
    "girus": {"A": 3, "B": 16, "I": 16, "L": 8},
    "zenit": {"A": 3, "B": 10, "I": 18, "L": 8},
    "poligon": {"A": 3, "B": 12, "C": 6, "D": 5, "E": 6, "F": 8, "G": 6, "H": 5, "I": 7,
                "J": 10, "K": 10, "L": 10, "M": 9, "N": 9, "O": 13, "P": 13, "Q": 3},
    "nivelman": {"A": 3, "B": 19, "C": 11, "D": 11, "E": 9, "F": 9, "G": 9, "H": 9, "I": 9,
                 "J": 9, "K": 11, "L": 9, "M": 9, "N": 12, "O": 3},
    "tahimetrija": {"A": 3, "B": 20, "C": 13, "D": 13, "E": 10, "F": 9, "G": 9, "H": 11,
                    "I": 10, "J": 8, "K": 9, "L": 9, "M": 13, "N": 13, "O": 10, "P": 3},
}
# Zadaci s obrascem širim od stupca L imaju slobodno područje dalje udesno.
_SLOBODNO: dict[str, tuple[str, str]] = {"poligon": ("R", "AE"), "nivelman": ("P", "AC"),
                                         "tahimetrija": ("Q", "AD")}
_UPUTA_ZADATKA: dict[str, str] = {
    "smjerni": (
        "Upute: u plave ćelije upisane su koordinate. U svaku žutu ćeliju upiši FORMULU (ne broj). "
        "Kvadrant upiši kao broj 1–4 (formula s IF i AND prema predznacima Δy i Δx). Smjerni kut "
        "mora biti u rasponu 0–360°: =MOD(DEGREES(ATAN2(Δx;Δy));360) ili arctg |Δy/Δx| i "
        "kvadrant. Kut zapiši u °, ′, ″ preko pomoćne ćelije sa sekundama (od stupca M): "
        "° =INT(S/3600), ′ =INT(MOD(S;3600)/60), ″ =MOD(S;60). Provjera izvodi tvoje formule i na "
        "drugim koordinatama, pa formula mora vrijediti u svim kvadrantima."
    ),
    "polarno": (
        "Upute: u plave ćelije upisane su koordinate S i T, očitanja horizontalnog kruga r i "
        "duljine. Najprije izračunaj smjerni kut ν_ST iz koordinata, zatim orijentacijski kut "
        "z = ν_ST − r_T, pa za svaku točku ν = r + z. Kutove svedi na 0–360° (MOD(…;360)). "
        "Koordinate: y = yS + d·sin ν, x = xS + d·cos ν (SIN i COS traže radijane). Pomoćne "
        "izračune radi od stupca M nadalje; u žute ćelije upiši FORMULE."
    ),
    "girus": (
        "Upute: u plave ćelije upisana su očitanja horizontalnog kruga u oba položaja durbina. "
        "2c = II − I − 180° ako je II > I, inače II − I + 180° (u sekundama, formula s IF). "
        "Sredina = I + 2c/2, a reducirana sredina = sredina − sredina na T1 (svesti na 0–360° s "
        "MOD). Konačni pravac je sredina reduciranih sredina iz oba girusa. Kutove zapiši u °, ′, ″ "
        "preko pomoćne ćelije sa sekundama (od stupca M); sekunde smiju imati decimalu."
    ),
    "zenit": (
        "Upute: u plave ćelije upisana su očitanja vertikalnog kruga u oba položaja (KL i KD). "
        "Indeksna pogreška i = (KL + KD − 360°) / 2 u sekundama, zenitni kut z = (KL − KD + 360°) "
        "/ 2. Kut zapiši u °, ′, ″ preko pomoćne ćelije sa sekundama (od stupca M)."
    ),
    "poligon": (
        "Upute: plave ćelije su zadane koordinate P, A, B, Q, mjereni lijevi kutovi i duljine. "
        "1) νPA i νBQ iz koordinata. 2) fβ = νBQ − (νPA + Σβ − n·180°) u sekundama (n = 5), "
        "svedeno na ±180°. 3) vβ = fβ / n (bez zaokruživanja). 4) ν = ν prethodni + β + vβ ± 180° "
        "(svesti na 0–360°); kontrola: prijenos do B mora dati zadani νBQ. 5) Δy = d·sin ν, "
        "Δx = d·cos ν. 6) fy = (yB − yA) − ΣΔy, fx = (xB − xA) − ΣΔx, fd = √(fy² + fx²). "
        "7) vy = fy·d/Σd, vx = fx·d/Σd. 8) Koordinate: prethodna + Δ + v. Pomoćni izračuni od "
        "stupca R nadalje."
    ),
    "nivelman": (
        "Upute: plave ćelije su visine repera RA i RB, duljine vizura i očitanja letve u mm (dvije "
        "podjele). Za svako stajalište: Δh₁ = Z1 − P1, Δh₂ = Z2 − P2, kontrola = Δh₁ − Δh₂ "
        "(treba biti mala, nekoliko mm), Δh = (Δh₁ + Δh₂) / 2. Zatim ΣL, ΣΔh i "
        "fh = (HB − HA)·1000 − ΣΔh (mm). Popravak stajališta v = fh · L / ΣL, gdje je L zbroj "
        "obje vizure stajališta. Visina vezne točke = prethodna + (Δh + v)/1000; zadnja mora biti "
        "jednaka HB. Pomoćni izračuni od stupca P nadalje."
    ),
    "tahimetrija": (
        "Upute: plave ćelije su koordinate i visina stajališta S, visina instrumenta i (J8), "
        "koordinate orijentacijske točke T s očitanjem rT, te za detaljne točke očitanje r, "
        "zenitni kut z, kosa duljina d′ i visina signala s. 1) z_or = νST − rT (0–360°). "
        "2) ν = r + z_or; d = d′·sin z; ΔH = d′·cos z + i − s. 3) y = yS + d·sin ν, "
        "x = xS + d·cos ν, H = HS + ΔH. 4) Popis koordinata (redci 21–26): E, N i visinu "
        "terena preuzmi formulama iz gornjeg dijela i zaokruži na 2 decimale (ROUND). Šifre "
        "vrste, stabilizacije i nastanka su zadane (TS za DKP i DGE). Pomoćno od stupca Q."
    ),
}
_UPUTA = (
    "Upute: u plave ćelije upisani su (ili upiši) mjereni podaci. U svaku žutu ćeliju upiši FORMULU "
    "(ne broj) koja računa traženu veličinu iz ulaznih ćelija. Pomoćne izračune (decimalni stupnjevi, "
    "radijani…) radi u slobodnom području od stupca M nadalje. Provjera ponovno izračunava tvoje formule "
    "i s drugim ulaznim podacima, pa formula mora vrijediti općenito. Sinusov poučak: odstupanje fβ "
    "rasporedi na tri kuta u cijelim sekundama (npr. fβ = 20″ → 7″, 7″, 6″) tako da zbroj izjednačenih "
    "kutova bude točno 180° 00′ 00″. Kutove zapiši ispravno: stupnjevi i minute su cijeli brojevi, a minute "
    "i sekunde od 0 do 60 (ne 178° 118′ 120″, nego 180° 00′ 00″). Najlakše: kut izrazi u sekundama u pomoćnoj "
    "ćeliji S, pa ° =INT(S/3600), ′ =INT(MOD(S;3600)/60), ″ =MOD(S;60)."
)


def _format(decimale: int) -> str:
    return "0" if decimale == 0 else "0." + "0" * decimale


def _celija(ws: Worksheet, adresa: str, vrijednost=None, *, ispuna=None, zakljucano=True,
            format_broja: str | None = None, okvir=True, podebljano=False) -> None:
    c = ws[adresa]
    if vrijednost is not None:
        c.value = vrijednost
    if ispuna is not None:
        c.fill = ispuna
    if okvir:
        c.border = OKVIR
    if format_broja:
        c.number_format = format_broja
    c.alignment = SREDINA
    if podebljano:
        c.font = Font(bold=True)
    c.protection = Protection(locked=zakljucano)


def _crtaj_zadatak(
    ws: Worksheet, profil: ProfilExcel, zadatak: Zadatak, student: StudentPredloska | None,
    rjesenje: bool, lozinka: str,
) -> None:
    ws["A1"] = zadatak.obrazac
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = profil.vjezba.naziv
    ws["A3"], ws["A4"] = "Ime i prezime:", "JMBAG:"
    for a, v in ((ADRESA_STUDENTA, f"{student.ime} {student.prezime}" if student else None),
                 (ADRESA_JMBAG, student.jmbag if student else None)):
        ws.merge_cells(f"{a}:H{a[1:]}")
        _celija(ws, a, v, ispuna=None if student else PLAVA, zakljucano=student is not None, okvir=False,
                podebljano=True)
        ws[a].alignment = Alignment(horizontal="left")
    for adresa, tekst in _OZNAKE[zadatak.id].items():
        _celija(ws, adresa, tekst, ispuna=SIVA, podebljano=True)
    for raspon in _SPOJENO[zadatak.id]:
        ws.merge_cells(raspon)
    for stupac, sirina in _SIRINE[zadatak.id].items():
        ws.column_dimensions[stupac].width = sirina
    for stupac in "CDEFGH":
        if stupac not in _SIRINE[zadatak.id]:
            ws.column_dimensions[stupac].width = 7

    podaci = osobni_podaci(zadatak, profil.zadaci.sjeme, student.jmbag, profil.zadaci.korak_mjerenja) if (
        student and profil.zadaci.osobni_podaci) else None
    for u in zadatak.ulazi:
        vrijednost = podaci[u.kljuc] if podaci else None
        if vrijednost is not None and u.decimale == 0:
            vrijednost = int(vrijednost)
        _celija(ws, u.adresa, vrijednost, ispuna=PLAVA, zakljucano=podaci is not None,
                format_broja=_format(u.decimale))
    for r in zadatak.rezultati:
        adrese = r.adrese + ((r.predznak,) if r.predznak else ())
        for i, a in enumerate(adrese):
            decimale = 0 if r.vrsta is Vrsta.KUT and i < 2 else (1 if r.vrsta is Vrsta.KUT else r.decimale)
            _celija(ws, a, ispuna=ZUTA, zakljucano=False, format_broja=_format(decimale))

    # Popis formula ispod obrasca (ispod zadnjeg retka obrasca, najranije u 18. retku)
    zadnji = max(int("".join(ch for ch in a if ch.isdigit()))
                 for a in (*_OZNAKE[zadatak.id], *(u.adresa for u in zadatak.ulazi),
                           *(a for r in zadatak.rezultati for a in r.adrese)))
    redak = max(18, zadnji + 3)
    ws.cell(redak, 2, "Što se računa u žutim ćelijama").font = Font(bold=True)
    for r in zadatak.rezultati:
        redak += 1
        adr = r.adrese[0] if len(r.adrese) == 1 else f"{r.adrese[0]}:{r.adrese[-1]}"
        ws.cell(redak, 2, adr)
        ws.cell(redak, 3, f"{r.opis}:  {r.formula}")
    ws.cell(redak + 2, 2, _UPUTA_ZADATKA.get(zadatak.id, _UPUTA)).alignment = Alignment(
        wrap_text=True, vertical="top")
    ws.merge_cells(start_row=redak + 2, start_column=2, end_row=redak + 8, end_column=12)

    # Slobodno područje
    slobodno_od, slobodno_do = _SLOBODNO.get(zadatak.id, (SLOBODNO_OD, SLOBODNO_DO))
    ws[f"{slobodno_od}6"] = "Pomoćni izračuni (slobodno područje)"
    ws[f"{slobodno_od}6"].font = Font(bold=True, italic=True)
    for stupac in range(column_index_from_string(slobodno_od), column_index_from_string(slobodno_do) + 1):
        for r_ in range(7, SLOBODNO_REDAKA + 1):
            ws.cell(r_, stupac).protection = Protection(locked=False)
        ws.column_dimensions[get_column_letter(stupac)].width = max(
            ws.column_dimensions[get_column_letter(stupac)].width or 0, 12)

    if rjesenje:
        for adresa, formula in RJESENJA[zadatak.id]().items():
            ws[adresa] = formula

    ws.protection.sheet = True
    if lozinka:
        ws.protection.password = lozinka
    # Dopušteno: širina stupaca, visina redaka i oblikovanje; zabranjeno: umetanje i brisanje.
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.formatCells = False


def izradi(profil: ProfilExcel, student: StudentPredloska | None = None, *, rjesenje: bool = False,
           redni_broj: int | None = None, lozinka: str | None = None) -> bytes:
    """Predložak vježbe; ``student`` daje osobni predložak, ``rjesenje`` upisuje formule.

    ``redni_broj`` (položaj studenta u popisu) određuje zadatak kod raspodjele "redom".
    Prazan predložak i rješenje imaju sve zadatke. ``lozinka`` zaštite listova i strukture
    (bez nje lozinka iz profila); ne sprema se u repozitorij.
    """
    lozinka = profil.zadaci.lozinka if lozinka is None else lozinka
    vrste = (dodjela.dodijeljeni(profil, student.jmbag, redni_broj) if student else None) or profil.zadaci.vrste
    wb = Workbook()
    wb.remove(wb.active)
    for vrsta in vrste:
        zadatak = ZADACI[vrsta]
        _crtaj_zadatak(wb.create_sheet(zadatak.list), profil, zadatak, student, rjesenje, lozinka)
    if lozinka:
        wb.security = WorkbookProtection(workbookPassword=lozinka, lockStructure=True)
    wb.properties.creator = "Provjera vježbi"
    wb.properties.title = profil.vjezba.naziv
    wb.custom_doc_props.append(StringProperty(name=SVOJSTVO_VJEZBA, value=profil.vjezba.id))
    if student:
        wb.custom_doc_props.append(StringProperty(name=SVOJSTVO_JMBAG, value=student.jmbag))
        wb.custom_doc_props.append(StringProperty(name=SVOJSTVO_STUDENT, value=f"{student.ime} {student.prezime}"))
        wb.custom_doc_props.append(StringProperty(name=SVOJSTVO_ZADATAK, value=",".join(vrste)))
    spremnik = io.BytesIO()
    wb.save(spremnik)
    return spremnik.getvalue()


def naziv_predloska(profil: ProfilExcel, student: StudentPredloska) -> str:
    return naziv.kanonski(student.ime, student.prezime, profil)


def izradi_za_studente(
    profil: ProfilExcel, studenti: Iterable[StudentPredloska], mapa: Path, lozinka: str | None = None
) -> Sequence[Path]:
    """Osobni predložak za svakog studenta, već s ispravnim nazivom za predaju."""
    mapa.mkdir(parents=True, exist_ok=True)
    putanje = []
    for i, student in enumerate(studenti):
        putanja = mapa / naziv_predloska(profil, student)
        putanja.write_bytes(izradi(profil, student, redni_broj=i, lozinka=lozinka))
        putanje.append(putanja)
    return putanje

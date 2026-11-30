"""Tipovi zadataka (trigonometrijski obrasci 13, 14-cos i 14-tan): jedini izvor adresa ćelija,
referentnog izračuna i generatora ulaznih podataka.

Predložak (``provjera.excel.adapteri.predlozak``) crta obrazac oko ovih adresa, a
provjera čita iste adrese. Kutovi su u decimalnim stupnjevima, ``f`` i ``v`` u sekundama.
"""

import math
import random
from collections.abc import Callable
from dataclasses import dataclass
from enum import Enum


class Vrsta(Enum):
    BROJ = "broj"
    KUT = "kut"  # tri ćelije: stupnjevi, minute, sekunde (+ opcionalna ćelija predznaka)


@dataclass(frozen=True)
class Ulaz:
    kljuc: str
    adresa: str
    opis: str
    decimale: int = 0  # za predložak i poruke


@dataclass(frozen=True)
class Rezultat:
    kljuc: str
    opis: str
    adrese: tuple[str, ...]  # BROJ: jedna adresa; KUT: (°, ′, ″)
    vrsta: Vrsta = Vrsta.BROJ
    tolerancija: float = 0.01  # BROJ: u jedinici rezultata; KUT: u lučnim sekundama
    decimale: int = 2
    predznak: str | None = None  # KUT: ćelija s „+“/„-“ (kut može biti negativan)
    formula: str = ""  # zapis formule koji predložak prikazuje kao uputu
    cijele_sekunde: bool = False  # KUT: sekunde moraju biti cijeli broj (raspoređeni popravci)
    smjer: bool = False  # KUT: smjer (0–360°), uspoređuje se modulo 360° (359° 59′ 59″ ≈ 0°)


@dataclass(frozen=True)
class Zadatak:
    id: str
    naziv: str
    list: str  # ime lista u radnoj knjizi
    obrazac: str
    ulazi: tuple[Ulaz, ...]
    kutovi_ulaza: tuple[str, ...]  # ključevi kutova čiji su ulazi kljuc_st/_min/_sek
    rezultati: tuple[Rezultat, ...]
    izracun: Callable[[dict[str, float]], dict[str, float]]
    # (rng, varijanta, korak mjerenja u sekundama) → ulazni podaci
    generator: Callable[[random.Random, int, int], dict[str, float]]

    def rezultat(self, kljuc: str) -> Rezultat:
        return next(r for r in self.rezultati if r.kljuc == kljuc)


# --- Pomoćno -----------------------------------------------------------------


def dms_u_stupnjeve(st: float, mi: float, se: float) -> float:
    return st + mi / 60 + se / 3600


def stupnjevi_u_dms(kut: float) -> tuple[int, int, int]:
    """Na cijele sekunde; predznak nosi samo prvi različit od nule dio."""
    ukupno = round(abs(kut) * 3600)
    st, ostatak = divmod(ukupno, 3600)
    mi, se = divmod(ostatak, 60)
    if kut < 0:
        return (-st, mi, se) if st else ((0, -mi, se) if mi else (0, 0, -se))
    return st, mi, se


def _kut(u: dict[str, float], k: str) -> float:
    return dms_u_stupnjeve(u[f"{k}_st"], u[f"{k}_min"], u[f"{k}_sek"])


def _dms_ulazi(kljuc: str, opis: str, redak: int, stupac0: str) -> tuple[Ulaz, ...]:
    s = ord(stupac0)
    return (
        Ulaz(f"{kljuc}_st", f"{chr(s)}{redak}", f"{opis} (°)"),
        Ulaz(f"{kljuc}_min", f"{chr(s + 1)}{redak}", f"{opis} (′)"),
        Ulaz(f"{kljuc}_sek", f"{chr(s + 2)}{redak}", f"{opis} (″)"),
    )


def _dms_adrese(redak: int, stupac0: str) -> tuple[str, str, str]:
    s = ord(stupac0)
    return (f"{chr(s)}{redak}", f"{chr(s + 1)}{redak}", f"{chr(s + 2)}{redak}")


def _postavi_kut(u: dict[str, float], k: str, kut: float) -> None:
    st, mi, se = stupnjevi_u_dms(kut)
    u[f"{k}_st"], u[f"{k}_min"], u[f"{k}_sek"] = float(st), float(mi), float(se)


def _duljina(rng: random.Random, od: float, do: float) -> float:
    return round(rng.uniform(od, do), 2)


# --- Sinusov poučak (obrazac 13) ---------------------------------------------
#
# Stupci: B oznaka | C–E mjereni kut | F–H izjednačeni kut | I sinus | J b·cos γ / c·cos β | K duljine


def _izracun_sinus(u: dict[str, float]) -> dict[str, float]:
    alfa, beta, gama = (_kut(u, k) for k in ("alfa", "beta", "gama"))
    zbroj = alfa + beta + gama
    f = (180 - zbroj) * 3600
    v = f / 3
    a1, b1, g1 = (k + v / 3600 for k in (alfa, beta, gama))
    sa, sb, sg = (math.sin(math.radians(k)) for k in (a1, b1, g1))
    m = u["a"] / sa
    b, c = m * sb, m * sg
    bcg, ccb = b * math.cos(math.radians(g1)), c * math.cos(math.radians(b1))
    return {
        "zbroj_mjerenih": zbroj, "f": f, "v": v,
        "alfa_izj": a1, "beta_izj": b1, "gama_izj": g1, "zbroj_izj": a1 + b1 + g1,
        "sin_alfa": sa, "sin_beta": sb, "sin_gama": sg,
        "m": m, "b": b, "c": c, "b_cos_gama": bcg, "c_cos_beta": ccb, "a_kontrola": bcg + ccb,
    }


def _generator_sinus(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    while True:
        alfa = rng.uniform(35, 95)
        beta = rng.uniform(35, min(100, 145 - alfa))
        if 180 - alfa - beta >= 30:
            break
    pravi = [round(alfa * 3600), round(beta * 3600)]
    pravi.append(180 * 3600 - sum(pravi))
    # Mjerenja (u sekundama) zaokružena na korak instrumenta, uz mjerni šum. Varijanta određuje
    # predznak zatvaranja f ≠ 0 i, kad je to moguće, ostatak |f| pri dijeljenju s 3 (1 ili 2),
    # tako da kontrolni podaci provjere raspored popravaka u oba slučaja.
    pozitivno, ostatak = varijanta % 2 == 0, 1 + (varijanta // 2) % 2
    while True:
        mjereni = [korak * round((p + rng.randint(-20, 20)) / korak) for p in pravi]
        f = 180 * 3600 - sum(mjereni)
        if f == 0 or (f > 0) != pozitivno or (korak % 3 and abs(f) % 3 != ostatak):
            continue
        break
    u: dict[str, float] = {}
    for k, sekunde in zip(("alfa", "beta", "gama"), mjereni):
        _postavi_kut(u, k, sekunde / 3600)
    u["a"] = _duljina(rng, 120, 650)
    return u


_KUT_TOL = 1.0
# Popravak pojedinog kuta je ⌊f/3⌋ ili ⌈f/3⌉ cijelih sekundi: odstupanje od α + f/3 najviše 2/3″.
_KUT_TOL_IZJ = 0.67
_SINUS = Zadatak(
    id="sinus",
    naziv="Sinusov poučak",
    list="Sinusov poučak",
    obrazac="Trigonometrijski obrazac br. 13 – Računanje trokuta po sinusovom poučku",
    ulazi=(
        *_dms_ulazi("alfa", "Mjereni kut α", 8, "C"),
        *_dms_ulazi("beta", "Mjereni kut β", 9, "C"),
        *_dms_ulazi("gama", "Mjereni kut γ", 10, "C"),
        Ulaz("a", "K8", "Mjerena duljina a", 2),
    ),
    kutovi_ulaza=("alfa", "beta", "gama"),
    rezultati=(
        Rezultat("zbroj_mjerenih", "Zbroj mjerenih kutova", _dms_adrese(11, "C"), Vrsta.KUT, _KUT_TOL,
                 formula="α + β + γ"),
        Rezultat("f", "Odstupanje fβ (″)", ("E12",), tolerancija=0.01, decimale=0,
                 formula="fβ = 180° − (α + β + γ)"),
        Rezultat("v", "Popravak vβ (″)", ("E13",), tolerancija=0.5, decimale=2, formula="vβ = fβ / 3"),
        Rezultat("alfa_izj", "Izjednačeni kut α′", _dms_adrese(8, "F"), Vrsta.KUT, _KUT_TOL_IZJ,
                 formula="α′ = α + v₁ (v₁ u cijelim sekundama)", cijele_sekunde=True),
        Rezultat("beta_izj", "Izjednačeni kut β′", _dms_adrese(9, "F"), Vrsta.KUT, _KUT_TOL_IZJ,
                 formula="β′ = β + v₂ (v₂ u cijelim sekundama)", cijele_sekunde=True),
        Rezultat("gama_izj", "Izjednačeni kut γ′", _dms_adrese(10, "F"), Vrsta.KUT, _KUT_TOL_IZJ,
                 formula="γ′ = γ + v₃ (v₃ u cijelim sekundama)", cijele_sekunde=True),
        Rezultat("zbroj_izj", "Zbroj izjednačenih kutova", _dms_adrese(11, "F"), Vrsta.KUT, 0.05,
                 formula="α′ + β′ + γ′ = 180° 00′ 00″ (v₁ + v₂ + v₃ = fβ)"),
        Rezultat("sin_alfa", "sin α′", ("I8",), tolerancija=2e-5, decimale=5, formula="sin α′"),
        Rezultat("sin_beta", "sin β′", ("I9",), tolerancija=2e-5, decimale=5, formula="sin β′"),
        Rezultat("sin_gama", "sin γ′", ("I10",), tolerancija=2e-5, decimale=5, formula="sin γ′"),
        Rezultat("m", "m = a / sin α′", ("I12",), tolerancija=0.02, decimale=2, formula="m = a / sin α′"),
        Rezultat("b", "Stranica b", ("K9",), tolerancija=0.02, formula="b = m · sin β′"),
        Rezultat("c", "Stranica c", ("K10",), tolerancija=0.02, formula="c = m · sin γ′"),
        Rezultat("b_cos_gama", "b · cos γ′", ("J12",), tolerancija=0.02, formula="b · cos γ′"),
        Rezultat("c_cos_beta", "c · cos β′", ("J13",), tolerancija=0.02, formula="c · cos β′"),
        Rezultat("a_kontrola", "Kontrola a = b·cos γ′ + c·cos β′", ("K13",), tolerancija=0.02,
                 formula="a = b · cos γ′ + c · cos β′"),
    ),
    izracun=_izracun_sinus,
    generator=_generator_sinus,
)


# --- Kosinusov poučak (obrazac 14 – cos) --------------------------------------
#
# Stupci: B oznaka | C–E kut | F oznaka | G duljina | I oznaka | J vrijednost


def _izracun_kosinus(u: dict[str, float]) -> dict[str, float]:
    alfa, b, c = _kut(u, "alfa"), u["b"], u["c"]
    cos_a = math.cos(math.radians(alfa))
    a2 = b * b + c * c - 2 * b * c * cos_a
    a = math.sqrt(a2)
    cos_b = (a2 + c * c - b * b) / (2 * a * c)
    cos_g = (a2 + b * b - c * c) / (2 * a * b)
    beta, gama = math.degrees(math.acos(cos_b)), math.degrees(math.acos(cos_g))
    sin_a = math.sin(math.radians(alfa))
    return {
        "b2": b * b, "c2": c * c, "cos_alfa": cos_a, "dva_bc_cos": 2 * b * c * cos_a, "a2": a2, "a": a,
        "cos_beta": cos_b, "cos_gama": cos_g, "beta": beta, "gama": gama, "zbroj": alfa + beta + gama,
        "a_kontrola_b": b / math.sin(math.radians(beta)) * sin_a,
        "a_kontrola_c": c / math.sin(math.radians(gama)) * sin_a,
    }


def _generator_dvije_stranice(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    u: dict[str, float] = {}
    _postavi_kut(u, "alfa", korak * rng.randint(40 * 3600 // korak, 100 * 3600 // korak) / 3600)
    while True:
        b, c = _duljina(rng, 100, 250), _duljina(rng, 100, 250)
        if abs(b - c) >= 1:
            break
    # Varijante naizmjence daju b > c i b < c (predznak (β − γ)/2 u tangensovu poučku).
    if (b > c) != (varijanta % 2 == 0):
        b, c = c, b
    u["b"], u["c"] = b, c
    return u


_KUT_TOL_COS = 2.0
_KOSINUS = Zadatak(
    id="kosinus",
    naziv="Kosinusov poučak",
    list="Kosinusov poučak",
    obrazac="Trigonometrijski obrazac br. 14 – cos – Računanje trokuta iz dviju mjerenih duljina "
    "stranica i kuta između njih",
    ulazi=(
        *_dms_ulazi("alfa", "Mjereni kut α", 8, "C"),
        Ulaz("b", "G8", "Mjerena duljina b", 2),
        Ulaz("c", "G9", "Mjerena duljina c", 2),
    ),
    kutovi_ulaza=("alfa",),
    rezultati=(
        Rezultat("b2", "b²", ("J8",), tolerancija=0.001, decimale=4, formula="b²"),
        Rezultat("c2", "c²", ("J9",), tolerancija=0.001, decimale=4, formula="c²"),
        Rezultat("cos_alfa", "cos α", ("J10",), tolerancija=1e-7, decimale=9, formula="cos α"),
        Rezultat("dva_bc_cos", "2bc · cos α", ("J11",), tolerancija=0.01, decimale=5, formula="2 · b · c · cos α"),
        Rezultat("a2", "a²", ("J12",), tolerancija=0.01, decimale=5, formula="a² = b² + c² − 2bc · cos α"),
        Rezultat("a", "Stranica a", ("J13",), tolerancija=0.006, decimale=2, formula="a = √a²"),
        Rezultat("cos_beta", "cos β", ("J14",), tolerancija=2e-5, decimale=9, formula="cos β = (a² + c² − b²) / 2ac"),
        Rezultat("cos_gama", "cos γ", ("J15",), tolerancija=2e-5, decimale=9, formula="cos γ = (a² + b² − c²) / 2ab"),
        Rezultat("beta", "Kut β", _dms_adrese(9, "C"), Vrsta.KUT, _KUT_TOL_COS, formula="β = arccos(cos β)"),
        Rezultat("gama", "Kut γ", _dms_adrese(10, "C"), Vrsta.KUT, _KUT_TOL_COS, formula="γ = arccos(cos γ)"),
        Rezultat("zbroj", "Kontrola α + β + γ", _dms_adrese(11, "C"), Vrsta.KUT, _KUT_TOL_COS,
                 formula="α + β + γ = 180°"),
        Rezultat("a_kontrola_b", "Kontrola a = (b / sin β) · sin α", ("G13",), tolerancija=0.02,
                 formula="a = (b / sin β) · sin α"),
        Rezultat("a_kontrola_c", "Kontrola a = (c / sin γ) · sin α", ("G14",), tolerancija=0.02,
                 formula="a = (c / sin γ) · sin α"),
    ),
    izracun=_izracun_kosinus,
    generator=_generator_dvije_stranice,
)


# --- Tangensov poučak (obrazac 14 – tan) --------------------------------------
#
# Stupci: B oznaka | C predznak | D–F kut | G oznaka | H duljina | J oznaka | K vrijednost


def _izracun_tangens(u: dict[str, float]) -> dict[str, float]:
    alfa, b, c = _kut(u, "alfa"), u["b"], u["c"]
    pola = alfa / 2
    kot = 1 / math.tan(math.radians(pola))
    omjer = (b - c) / (b + c)
    razlika_pola = math.degrees(math.atan(omjer * kot))
    zbroj_pola = 90 - pola
    beta, gama = zbroj_pola + razlika_pola, zbroj_pola - razlika_pola
    a = math.sqrt(b * b + c * c - 2 * b * c * math.cos(math.radians(alfa)))
    return {
        "alfa_pola": pola, "cot_pola": kot, "b_minus_c": b - c, "b_plus_c": b + c, "omjer": omjer,
        "arctan": razlika_pola, "zbroj_pola": zbroj_pola, "razlika_pola": razlika_pola,
        "beta": beta, "gama": gama, "zbroj": alfa + beta + gama, "a": a,
        "a_kontrola": b / math.sin(math.radians(beta)) * math.sin(math.radians(alfa)),
    }


_TANGENS = Zadatak(
    id="tangens",
    naziv="Tangensov poučak",
    list="Tangensov poučak",
    obrazac="Trigonometrijski obrazac br. 14 – tan – Računanje trokuta iz dviju mjerenih duljina "
    "stranica i kuta između njih",
    ulazi=(
        *_dms_ulazi("alfa", "Mjereni kut α", 8, "D"),
        Ulaz("b", "H8", "Mjerena duljina b", 2),
        Ulaz("c", "H9", "Mjerena duljina c", 2),
    ),
    kutovi_ulaza=("alfa",),
    rezultati=(
        Rezultat("alfa_pola", "α / 2 (°, decimalno)", ("K8",), tolerancija=1e-6, decimale=8, formula="α / 2"),
        Rezultat("cot_pola", "B = cot(α / 2)", ("K9",), tolerancija=1e-6, decimale=9, formula="B = cot(α / 2)"),
        Rezultat("b_minus_c", "b − c", ("K10",), tolerancija=0.001, decimale=2, formula="b − c"),
        Rezultat("b_plus_c", "b + c", ("K11",), tolerancija=0.001, decimale=2, formula="b + c"),
        Rezultat("omjer", "A = (b − c) / (b + c)", ("K12",), tolerancija=1e-8, decimale=9,
                 formula="A = (b − c) / (b + c)"),
        Rezultat("arctan", "arctan(A · B) (°, decimalno)", ("K13",), tolerancija=3e-4, decimale=7,
                 formula="(β − γ)/2 = arctan(A · B), u stupnjevima"),
        Rezultat("zbroj_pola", "(β + γ) / 2", _dms_adrese(12, "D"), Vrsta.KUT, 1.0,
                 formula="(β + γ)/2 = 90° − α/2"),
        Rezultat("razlika_pola", "(β − γ) / 2", _dms_adrese(13, "D"), Vrsta.KUT, 1.0, predznak="C13",
                 formula="(β − γ)/2; predznak + ako je b > c, − ako je b < c"),
        Rezultat("beta", "Kut β", _dms_adrese(9, "D"), Vrsta.KUT, _KUT_TOL_COS,
                 formula="β = (β + γ)/2 + (β − γ)/2"),
        Rezultat("gama", "Kut γ", _dms_adrese(10, "D"), Vrsta.KUT, _KUT_TOL_COS,
                 formula="γ = (β + γ)/2 − (β − γ)/2"),
        Rezultat("zbroj", "Kontrola α + β + γ", _dms_adrese(11, "D"), Vrsta.KUT, _KUT_TOL_COS,
                 formula="α + β + γ = 180°"),
        Rezultat("a", "Stranica a", ("H10",), tolerancija=0.006, decimale=3, formula="a² = b² + c² − 2bc · cos α"),
        Rezultat("a_kontrola", "Kontrola a = (b / sin β) · sin α", ("H13",), tolerancija=0.02, decimale=3,
                 formula="a = (b / sin β) · sin α"),
    ),
    izracun=_izracun_tangens,
    generator=_generator_dvije_stranice,
)

# --- MIR: smjerni kut i duljina (2. geodetski zadatak) ---------------------------
#
# Stupci: B točka | C y (E) | D x (N) | E Δy | F Δx | G kvadrant | H–J ν (° ′ ″) | K d
# Redak 8 stajalište A, retci 9–12 točke 1–4 (po jedna u svakom kvadrantu), redak 14 ν(1→A).

_TOCKE_SMJERNI = (1, 2, 3, 4)


def _koordinata(rng: random.Random, od: float, do: float) -> float:
    return round(rng.uniform(od, do), 2)


def _izracun_smjerni(u: dict[str, float]) -> dict[str, float]:
    r: dict[str, float] = {}
    for i in _TOCKE_SMJERNI:
        dy, dx = u[f"y{i}"] - u["ya"], u[f"x{i}"] - u["xa"]
        r[f"dy{i}"], r[f"dx{i}"] = dy, dx
        r[f"kv{i}"] = (1 if dy >= 0 and dx > 0 else 2 if dy > 0 and dx <= 0
                       else 3 if dy <= 0 and dx < 0 else 4)
        r[f"ni{i}"] = math.degrees(math.atan2(dy, dx)) % 360
        r[f"d{i}"] = math.hypot(dy, dx)
    r["ni_obr"] = (r["ni1"] + 180) % 360
    return r


def _generator_smjerni(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    u = {"ya": _koordinata(rng, 420000, 580000), "xa": _koordinata(rng, 4750000, 5140000)}
    # Po jedna točka u svakom kvadrantu, ne bliže od 8° osima; redoslijed kvadranata ovisi o varijanti.
    kvadranti = [0, 1, 2, 3]
    rng.shuffle(kvadranti)
    kvadranti = kvadranti[varijanta % 4:] + kvadranti[:varijanta % 4]
    for i, kv in zip(_TOCKE_SMJERNI, kvadranti, strict=True):
        smjer = math.radians(90 * kv + rng.uniform(8, 82))
        d = rng.uniform(60, 450)
        u[f"y{i}"] = round(u["ya"] + d * math.sin(smjer), 2)
        u[f"x{i}"] = round(u["xa"] + d * math.cos(smjer), 2)
    return u


def _redak_smjerni(i: int) -> int:
    return 8 + i


_SMJERNI = Zadatak(
    id="smjerni",
    naziv="Smjerni kut i duljina",
    list="Smjerni kut i duljina",
    obrazac="2. geodetski zadatak – smjerni kut i duljina iz koordinata",
    ulazi=(
        Ulaz("ya", "C8", "Stajalište A: y", 2), Ulaz("xa", "D8", "Stajalište A: x", 2),
        *(u for i in _TOCKE_SMJERNI for u in (
            Ulaz(f"y{i}", f"C{_redak_smjerni(i)}", f"Točka {i}: y", 2),
            Ulaz(f"x{i}", f"D{_redak_smjerni(i)}", f"Točka {i}: x", 2))),
    ),
    kutovi_ulaza=(),
    rezultati=(
        *(r for i in _TOCKE_SMJERNI for r in (
            Rezultat(f"dy{i}", f"Δy A→{i}", (f"E{_redak_smjerni(i)}",), tolerancija=0.005,
                     formula=f"Δy = y{i} − yA"),
            Rezultat(f"dx{i}", f"Δx A→{i}", (f"F{_redak_smjerni(i)}",), tolerancija=0.005,
                     formula=f"Δx = x{i} − xA"),
            Rezultat(f"kv{i}", f"Kvadrant A→{i}", (f"G{_redak_smjerni(i)}",), tolerancija=0.0,
                     decimale=0, formula="1–4 prema predznacima Δy i Δx"),
            Rezultat(f"ni{i}", f"Smjerni kut ν A→{i}", _dms_adrese(_redak_smjerni(i), "H"),
                     Vrsta.KUT, 1.0, formula="ν iz arctg(Δy / Δx) i kvadranta, 0–360°",
                     smjer=True),
            Rezultat(f"d{i}", f"Duljina d A→{i}", (f"K{_redak_smjerni(i)}",), tolerancija=0.005,
                     formula="d = √(Δy² + Δx²)"),
        )),
        Rezultat("ni_obr", "Obrnuti smjerni kut ν 1→A", _dms_adrese(14, "H"), Vrsta.KUT, 1.0,
                 formula="ν₁A = νA1 ± 180°", smjer=True),
    ),
    izracun=_izracun_smjerni,
    generator=_generator_smjerni,
)


# --- MIR: orijentacija i polarna metoda (1. geodetski zadatak) -------------------
#
# Stupci: B točka | C y (E) | D x (N) | E–G očitanje r (° ′ ″) | H d | I–K ν (° ′ ″)
# Redak 8 stajalište S, 9 orijentacijska točka T (+ očitanje), 10 orijentacijski kut z,
# retci 11–13 nove točke 1–3 (očitanje i duljina → ν, y, x).

_TOCKE_POLARNO = (1, 2, 3)


def _redak_polarno(i: int) -> int:
    return 10 + i


def _izracun_polarno(u: dict[str, float]) -> dict[str, float]:
    ni_st = math.degrees(math.atan2(u["yt"] - u["ys"], u["xt"] - u["xs"])) % 360
    z = (ni_st - _kut(u, "rt")) % 360
    r: dict[str, float] = {"ni_st": ni_st, "z": z}
    for i in _TOCKE_POLARNO:
        ni = (_kut(u, f"r{i}") + z) % 360
        r[f"ni{i}"] = ni
        r[f"y{i}"] = u["ys"] + u[f"d{i}"] * math.sin(math.radians(ni))
        r[f"x{i}"] = u["xs"] + u[f"d{i}"] * math.cos(math.radians(ni))
    return r


def _generator_polarno(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    u = {"ys": _koordinata(rng, 420000, 580000), "xs": _koordinata(rng, 4750000, 5140000)}
    smjer_t = math.radians(rng.uniform(0, 360))
    d_t = rng.uniform(150, 600)
    u["yt"] = round(u["ys"] + d_t * math.sin(smjer_t), 2)
    u["xt"] = round(u["xs"] + d_t * math.cos(smjer_t), 2)
    ni_st = math.degrees(math.atan2(u["yt"] - u["ys"], u["xt"] - u["xs"])) % 360
    # Nula limba (orijentacijski kut) je proizvoljna; očitanja su na korak instrumenta.
    z = rng.uniform(0, 360)
    _postavi_kut(u, "rt", korak * round((ni_st - z) % 360 * 3600 / korak) / 3600 % 360)
    # Kod parnih varijanti prva točka ima r + z > 360° (student mora svesti ν na 0–360°).
    for i in _TOCKE_POLARNO:
        if i == 1 and varijanta % 2 == 0 and z > 10:
            r_i = rng.uniform(360 - z + 2, 358)
        else:
            r_i = rng.uniform(0, 360)
        _postavi_kut(u, f"r{i}", korak * round(r_i * 3600 / korak) / 3600 % 360)
        u[f"d{i}"] = _duljina(rng, 25, 250)
    return u


_POLARNO = Zadatak(
    id="polarno",
    naziv="Polarna metoda",
    list="Polarna metoda",
    obrazac="1. geodetski zadatak – orijentacija i polarna metoda",
    ulazi=(
        Ulaz("ys", "C8", "Stajalište S: y", 2), Ulaz("xs", "D8", "Stajalište S: x", 2),
        Ulaz("yt", "C9", "Orijentacijska točka T: y", 2),
        Ulaz("xt", "D9", "Orijentacijska točka T: x", 2),
        *_dms_ulazi("rt", "Očitanje na T", 9, "E"),
        *(u for i in _TOCKE_POLARNO for u in (
            *_dms_ulazi(f"r{i}", f"Očitanje na {i}", _redak_polarno(i), "E"),
            Ulaz(f"d{i}", f"H{_redak_polarno(i)}", f"Horizontalna duljina S→{i}", 2))),
    ),
    kutovi_ulaza=("rt", *(f"r{i}" for i in _TOCKE_POLARNO)),
    rezultati=(
        Rezultat("ni_st", "Smjerni kut ν S→T", _dms_adrese(9, "I"), Vrsta.KUT, 1.0,
                 formula="ν_ST iz koordinata S i T (2. geodetski zadatak)", smjer=True),
        Rezultat("z", "Orijentacijski kut z", _dms_adrese(10, "I"), Vrsta.KUT, 1.0,
                 formula="z = ν_ST − r_T (svesti na 0–360°)", smjer=True),
        *(r for i in _TOCKE_POLARNO for r in (
            Rezultat(f"ni{i}", f"Smjerni kut ν S→{i}", _dms_adrese(_redak_polarno(i), "I"),
                     Vrsta.KUT, 1.5, formula=f"ν = r{i} + z (svesti na 0–360°)", smjer=True),
            Rezultat(f"y{i}", f"Točka {i}: y", (f"C{_redak_polarno(i)}",), tolerancija=0.01,
                     formula=f"y{i} = yS + d · sin ν"),
            Rezultat(f"x{i}", f"Točka {i}: x", (f"D{_redak_polarno(i)}",), tolerancija=0.01,
                     formula=f"x{i} = xS + d · cos ν"),
        )),
    ),
    izracun=_izracun_polarno,
    generator=_generator_polarno,
)

# --- MIR: girusna metoda (trigonometrijski obrazac br. 1) ------------------------
#
# Stupci: B vizura | C–E I. položaj | F–H II. položaj | I 2c (″) | J–L reducirana sredina
# Retci 8–11: 1. girus, 13–16: 2. girus (vizure T1–T4, T1 je početni pravac),
# retci 19–22: konačni pravci (sredina reduciranih sredina iz oba girusa).

_VIZURE = (1, 2, 3, 4)
_GIRUSI = (1, 2)


def redak_girusa(girus: int, vizura: int) -> int:
    return 8 + (girus - 1) * 5 + (vizura - 1)


def redak_konacnog(vizura: int) -> int:
    return 18 + vizura


def _izracun_girus(u: dict[str, float]) -> dict[str, float]:
    r: dict[str, float] = {}
    for gi in _GIRUSI:
        sredine = []
        for k in _VIZURE:
            i1, i2 = _kut(u, f"i{gi}{k}"), _kut(u, f"ii{gi}{k}")
            razlika = i2 - i1
            dvac = (razlika - 180 if razlika > 0 else razlika + 180) * 3600
            r[f"c2_{gi}{k}"] = dvac
            sredine.append((i1 + dvac / 7200) % 360)
        for k, sredina in zip(_VIZURE, sredine, strict=True):
            r[f"red_{gi}{k}"] = (sredina - sredine[0]) % 360
    for k in _VIZURE:
        r[f"kon_{k}"] = sum(r[f"red_{gi}{k}"] for gi in _GIRUSI) / len(_GIRUSI)
    return r


def _generator_girus(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    # Pravi pravci: T1 = 0°, ostali rastući s razmakom ≥ 30°.
    while True:
        pravci = [0.0, *sorted(rng.uniform(30, 330) for _ in range(3))]
        if all(b - a >= 30 for a, b in zip(pravci, pravci[1:])):
            break
    c = rng.uniform(-10, 10) / 3600  # kolimacijska pogreška instrumenta (°)
    u: dict[str, float] = {}

    def ocitanje(kut: float) -> float:
        return korak * round(kut * 3600 / korak) / 3600 % 360

    for gi in _GIRUSI:
        # 1. girus počinje blizu 0° (kao u obrascu), 2. girus pomaknut za 180° / n = 90°.
        pocetak = (gi - 1) * 90 + rng.uniform(10, 300) / 3600
        for k, pravac in zip(_VIZURE, pravci, strict=True):
            sum_1, sum_2 = (rng.uniform(-3, 3) / 3600 for _ in range(2))
            _postavi_kut(u, f"i{gi}{k}", ocitanje(pravac + pocetak + c + sum_1))
            _postavi_kut(u, f"ii{gi}{k}", ocitanje(pravac + pocetak + 180 - c + sum_2))
    return u


_GIRUS = Zadatak(
    id="girus",
    naziv="Girusna metoda",
    list="Girusi",
    obrazac="Trigonometrijski obrazac br. 1 – mjerenje pravaca girusnom metodom",
    ulazi=tuple(
        u for gi in _GIRUSI for k in _VIZURE for u in (
            *_dms_ulazi(f"i{gi}{k}", f"{gi}. girus, T{k}: I. položaj", redak_girusa(gi, k), "C"),
            *_dms_ulazi(f"ii{gi}{k}", f"{gi}. girus, T{k}: II. položaj", redak_girusa(gi, k),
                        "F"))),
    kutovi_ulaza=tuple(f"{p}{gi}{k}" for gi in _GIRUSI for k in _VIZURE for p in ("i", "ii")),
    rezultati=(
        *(r for gi in _GIRUSI for k in _VIZURE for r in (
            Rezultat(f"c2_{gi}{k}", f"{gi}. girus, T{k}: 2c (″)", (f"I{redak_girusa(gi, k)}",),
                     tolerancija=0.01, decimale=0, formula="2c = II − I ∓ 180°, u sekundama"),
            Rezultat(f"red_{gi}{k}", f"{gi}. girus, T{k}: reducirana sredina",
                     _dms_adrese(redak_girusa(gi, k), "J"), Vrsta.KUT, 0.6,
                     formula="sredina (I + II ∓ 180°)/2 minus sredina na T1", smjer=True),
        )),
        *(Rezultat(f"kon_{k}", f"Konačni pravac T{k}", _dms_adrese(redak_konacnog(k), "J"),
                   Vrsta.KUT, 0.6, formula="sredina reduciranih sredina iz oba girusa",
                   smjer=True) for k in _VIZURE),
    ),
    izracun=_izracun_girus,
    generator=_generator_girus,
)


# --- MIR: zenitni kutovi (trigonometrijski obrazac br. 1v) ------------------------
#
# Stupci: B vizura | C–E KL (I. položaj) | F–H KD (II. položaj) | I indeksna pogreška i (″)
# | J–L zenitni kut z. Retci 8–11: vizure T1–T4.


def _izracun_zenit(u: dict[str, float]) -> dict[str, float]:
    r: dict[str, float] = {}
    for k in _VIZURE:
        kl, kd = _kut(u, f"kl{k}"), _kut(u, f"kd{k}")
        r[f"ind{k}"] = (kl + kd - 360) / 2 * 3600
        r[f"z{k}"] = (kl - kd + 360) / 2
    return r


def _generator_zenit(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    i = rng.uniform(-20, 20) / 3600
    u: dict[str, float] = {}
    for k in _VIZURE:
        z = rng.uniform(82, 98)
        kl = z + i + rng.uniform(-3, 3) / 3600
        kd = 360 - z + i + rng.uniform(-3, 3) / 3600
        for kljuc, kut in ((f"kl{k}", kl), (f"kd{k}", kd)):
            _postavi_kut(u, kljuc, korak * round(kut * 3600 / korak) / 3600)
    return u


_ZENIT = Zadatak(
    id="zenit",
    naziv="Zenitni kutovi",
    list="Zenitni kutovi",
    obrazac="Trigonometrijski obrazac br. 1v – zenitni kutovi u dva položaja durbina",
    ulazi=tuple(u for k in _VIZURE for u in (
        *_dms_ulazi(f"kl{k}", f"T{k}: KL (I. položaj)", 7 + k, "C"),
        *_dms_ulazi(f"kd{k}", f"T{k}: KD (II. položaj)", 7 + k, "F"))),
    kutovi_ulaza=tuple(f"{p}{k}" for k in _VIZURE for p in ("kl", "kd")),
    rezultati=tuple(r for k in _VIZURE for r in (
        Rezultat(f"ind{k}", f"T{k}: indeksna pogreška i (″)", (f"I{7 + k}",), tolerancija=0.01,
                 decimale=1, formula="i = (KL + KD − 360°) / 2"),
        Rezultat(f"z{k}", f"T{k}: zenitni kut z", _dms_adrese(7 + k, "J"), Vrsta.KUT, 0.6,
                 formula="z = (KL − KD + 360°) / 2"),
    )),
    izracun=_izracun_zenit,
    generator=_generator_zenit,
)

# --- MIR: obostrano priključen i orijentiran poligonski vlak -----------------------
#
# Stupci: B točka | C–E lijevi kut β | F popravak vβ (″) | G–I smjerni kut ν | J d |
# K Δy | L Δx | M vy | N vx | O y | P x. Retci: 8 P (orijentacija), 9 A, 10–12 nove točke
# 1–3, 13 B, 14 Q (orijentacija); redak 16: fβ, Σd, fy, fx, fd. Slobodno područje od R.

_VLAK = ("A", "1", "2", "3", "B")  # točke s mjerenim kutom (retci 9–13)
_STRANE = (9, 10, 11, 12)  # retci strana A–1, 1–2, 2–3, 3–B
_N_KUTOVA = len(_VLAK)


def _smjer_iz_koordinata(ya: float, xa: float, yb: float, xb: float) -> float:
    return math.degrees(math.atan2(yb - ya, xb - xa)) % 360


def _izracun_poligon(u: dict[str, float]) -> dict[str, float]:
    r: dict[str, float] = {}
    ni_pa = _smjer_iz_koordinata(u["yp"], u["xp"], u["ya"], u["xa"])
    ni_bq = _smjer_iz_koordinata(u["yb"], u["xb"], u["yq"], u["xq"])
    kutovi = [_kut(u, f"b{t}") for t in _VLAK]
    racunski = ni_pa + sum(kutovi) - _N_KUTOVA * 180
    f_beta = ((ni_bq - racunski + 180) % 360 - 180) * 3600
    r.update({"ni_pa": ni_pa, "ni_bq": ni_bq, "f_beta": f_beta})
    v = f_beta / _N_KUTOVA
    ni = ni_pa
    smjerovi = []
    for t, beta in zip(_VLAK, kutovi, strict=True):
        r[f"v{t}"] = v
        ni = (ni + beta + v / 3600 - 180) % 360
        smjerovi.append(ni)
    for k, red in enumerate(_STRANE):
        r[f"ni{red}"] = smjerovi[k]
    r["ni_bq_kontrola"] = smjerovi[-1]
    suma_d = sum(u[f"d{red}"] for red in _STRANE)
    dy = {red: u[f"d{red}"] * math.sin(math.radians(r[f"ni{red}"])) for red in _STRANE}
    dx = {red: u[f"d{red}"] * math.cos(math.radians(r[f"ni{red}"])) for red in _STRANE}
    fy = (u["yb"] - u["ya"]) - sum(dy.values())
    fx = (u["xb"] - u["xa"]) - sum(dx.values())
    r.update({"suma_d": suma_d, "fy": fy, "fx": fx, "fd": math.hypot(fy, fx)})
    y, x = u["ya"], u["xa"]
    for k, red in enumerate(_STRANE):
        r[f"dy{red}"], r[f"dx{red}"] = dy[red], dx[red]
        r[f"vy{red}"] = fy * u[f"d{red}"] / suma_d
        r[f"vx{red}"] = fx * u[f"d{red}"] / suma_d
        y += dy[red] + r[f"vy{red}"]
        x += dx[red] + r[f"vx{red}"]
        if k < 3:
            r[f"y{_VLAK[k + 1]}"], r[f"x{_VLAK[k + 1]}"] = y, x
    return r


def _generator_poligon(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    ya, xa = rng.uniform(420000, 580000), rng.uniform(4750000, 5140000)
    glavni = rng.uniform(0, 360)  # smjer dijagonale vlaka
    tocke = [(ya, xa)]
    for _ in range(4):
        smjer = math.radians(glavni + rng.uniform(-25, 25))
        d = rng.uniform(100, 250)
        y0, x0 = tocke[-1]
        tocke.append((y0 + d * math.sin(smjer), x0 + d * math.cos(smjer)))
    # Orijentacijske točke: P „iza” A, Q „ispred” B (vidljive, 300–900 m).
    def daleko(t, smjer):
        d = rng.uniform(300, 900)
        return t[0] + d * math.sin(math.radians(smjer)), t[1] + d * math.cos(math.radians(smjer))

    p_t = daleko(tocke[0], glavni + 180 + rng.uniform(-70, 70))
    q_t = daleko(tocke[-1], glavni + rng.uniform(-70, 70))
    u = {"yp": round(p_t[0], 2), "xp": round(p_t[1], 2), "ya": round(tocke[0][0], 2),
         "xa": round(tocke[0][1], 2), "yb": round(tocke[-1][0], 2), "xb": round(tocke[-1][1], 2),
         "yq": round(q_t[0], 2), "xq": round(q_t[1], 2)}
    smjerovi = [_smjer_iz_koordinata(*p_t, *tocke[0])]
    smjerovi += [_smjer_iz_koordinata(*a, *b) for a, b in zip(tocke, tocke[1:])]
    smjerovi.append(_smjer_iz_koordinata(*tocke[-1], *q_t))
    for t, (prije, poslije) in zip(_VLAK, zip(smjerovi, smjerovi[1:]), strict=True):
        beta = (poslije - prije + 180) % 360 + rng.uniform(-6, 6) / 3600
        _postavi_kut(u, f"b{t}", korak * round(beta * 3600 / korak) / 3600 % 360)
    for red, (a, b) in zip(_STRANE, zip(tocke, tocke[1:]), strict=True):
        u[f"d{red}"] = round(math.dist(a, b) + rng.uniform(-0.004, 0.004), 3)
    return u


_KOORD_ULAZI = (("p", 8, "P (orijentacija)"), ("a", 9, "A (početna)"), ("b", 13, "B (završna)"),
                ("q", 14, "Q (orijentacija)"))
_POLIGON = Zadatak(
    id="poligon",
    naziv="Poligonski vlak",
    list="Poligonski vlak",
    obrazac="Obostrano priključen i orijentiran poligonski vlak",
    ulazi=(
        *(u for k, red, opis in _KOORD_ULAZI for u in (
            Ulaz(f"y{k}", f"O{red}", f"{opis}: y", 2), Ulaz(f"x{k}", f"P{red}", f"{opis}: x", 2))),
        *(u for red, t in zip(range(9, 14), _VLAK, strict=True)
          for u in _dms_ulazi(f"b{t}", f"Lijevi kut β u {t}", red, "C")),
        *(Ulaz(f"d{red}", f"J{red}", f"Duljina strane (redak {red})", 3) for red in _STRANE),
    ),
    kutovi_ulaza=tuple(f"b{t}" for t in _VLAK),
    rezultati=(
        Rezultat("ni_pa", "Smjerni kut ν P→A", _dms_adrese(8, "G"), Vrsta.KUT, 0.5,
                 formula="iz koordinata P i A", smjer=True),
        Rezultat("ni_bq", "Smjerni kut ν B→Q (zadani)", _dms_adrese(14, "G"), Vrsta.KUT, 0.5,
                 formula="iz koordinata B i Q", smjer=True),
        Rezultat("f_beta", "Kutna nesuglasica fβ (″)", ("F16",), tolerancija=0.05, decimale=1,
                 formula="fβ = νBQ − (νPA + Σβ − n · 180°)"),
        *(Rezultat(f"v{t}", f"Popravak kuta u {t} (″)", (f"F{red}",), tolerancija=0.05,
                   decimale=1, formula="vβ = fβ / n")
          for red, t in zip(range(9, 14), _VLAK, strict=True)),
        *(Rezultat(f"ni{red}", f"Smjerni kut strane (redak {red})", _dms_adrese(red, "G"),
                   Vrsta.KUT, 0.5, formula="ν = ν prethodni + β + vβ ± 180°", smjer=True)
          for red in _STRANE),
        Rezultat("ni_bq_kontrola", "Kontrola ν B→Q (prijenosom)", _dms_adrese(13, "G"), Vrsta.KUT,
                 0.5, formula="mora biti jednak zadanom νBQ", smjer=True),
        *(r for red in _STRANE for r in (
            Rezultat(f"dy{red}", f"Δy (redak {red})", (f"K{red}",), tolerancija=0.002,
                     decimale=3, formula="Δy = d · sin ν"),
            Rezultat(f"dx{red}", f"Δx (redak {red})", (f"L{red}",), tolerancija=0.002,
                     decimale=3, formula="Δx = d · cos ν"),
            Rezultat(f"vy{red}", f"Popravak vy (redak {red})", (f"M{red}",), tolerancija=0.001,
                     decimale=3, formula="vy = fy · d / Σd"),
            Rezultat(f"vx{red}", f"Popravak vx (redak {red})", (f"N{red}",), tolerancija=0.001,
                     decimale=3, formula="vx = fx · d / Σd"),
        )),
        Rezultat("suma_d", "Σd", ("J16",), tolerancija=0.001, decimale=3, formula="zbroj duljina"),
        Rezultat("fy", "fy", ("K16",), tolerancija=0.002, decimale=3,
                 formula="fy = (yB − yA) − ΣΔy"),
        Rezultat("fx", "fx", ("L16",), tolerancija=0.002, decimale=3,
                 formula="fx = (xB − xA) − ΣΔx"),
        Rezultat("fd", "Linearna nesuglasica fd", ("M16",), tolerancija=0.002, decimale=3,
                 formula="fd = √(fy² + fx²)"),
        *(r for red, t in zip((10, 11, 12), ("1", "2", "3"), strict=True) for r in (
            Rezultat(f"y{t}", f"Točka {t}: y", (f"O{red}",), tolerancija=0.005,
                     formula="y = y prethodne + Δy + vy"),
            Rezultat(f"x{t}", f"Točka {t}: x", (f"P{red}",), tolerancija=0.005,
                     formula="x = x prethodne + Δx + vx"),
        )),
    ),
    izracun=_izracun_poligon,
    generator=_generator_poligon,
)

# --- MIR: nivelmanski vlak (nivelmanski obrazac br. 1) ----------------------------
#
# Stupci: B stajalište | C d zadnja | D d prednja (m) | E Z1 | F P1 | G Z2 | H P2 (mm) |
# I Δh₁ | J Δh₂ | K kontrola | L Δh (mm) | M v (mm) | N H (m). Retci: 8 reper RA (H zadano),
# 9–14 stajališta S1–S6 (H vezne točke na kraju stajališta; S6 završava na RB),
# 15 RB (H zadano); redak 17: ΣL, ΣΔh, fh. Slobodno područje od P.

_STAJALISTA = (9, 10, 11, 12, 13, 14)
KONSTANTA_LETVE = 3015  # mm: razlika podjela letve u generatoru (druga = prva + konstanta)


def _izracun_nivelman(u: dict[str, float]) -> dict[str, float]:
    r: dict[str, float] = {}
    duljine = {red: u[f"dz{red}"] + u[f"dp{red}"] for red in _STAJALISTA}
    for red in _STAJALISTA:
        dh1, dh2 = u[f"z1{red}"] - u[f"p1{red}"], u[f"z2{red}"] - u[f"p2{red}"]
        r[f"dh1{red}"], r[f"dh2{red}"] = dh1, dh2
        r[f"k{red}"] = dh1 - dh2
        r[f"dh{red}"] = (dh1 + dh2) / 2
    suma_l = sum(duljine.values())
    suma_dh = sum(r[f"dh{red}"] for red in _STAJALISTA)
    fh = (u["hb"] - u["ha"]) * 1000 - suma_dh
    r.update({"suma_l": suma_l, "suma_dh": suma_dh, "fh": fh})
    h = u["ha"]
    for red in _STAJALISTA:
        r[f"v{red}"] = fh * duljine[red] / suma_l
        h += (r[f"dh{red}"] + r[f"v{red}"]) / 1000
        r[f"h{red}"] = h
    return r


def _generator_nivelman(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    ha = round(rng.uniform(120, 350), 3)
    u: dict[str, float] = {"ha": ha}
    h = ha
    for red in _STAJALISTA:
        z1 = rng.randint(700, 2900)
        dh_pravi = rng.uniform(-1500, 1500)
        p1 = int(min(3900, max(300, round(z1 - dh_pravi))))
        h += (z1 - p1) / 1000
        u[f"z1{red}"], u[f"p1{red}"] = float(z1), float(p1)
        u[f"z2{red}"] = float(z1 + KONSTANTA_LETVE + rng.choice((-1, 0, 0, 1)))
        u[f"p2{red}"] = float(p1 + KONSTANTA_LETVE + rng.choice((-1, 0, 0, 1)))
        d = rng.uniform(20, 45)
        u[f"dz{red}"] = round(d + rng.uniform(-1, 1), 1)
        u[f"dp{red}"] = round(d + rng.uniform(-1, 1), 1)
    u["hb"] = round(h + rng.uniform(-0.004, 0.004), 3)
    return u


_NIVELMAN = Zadatak(
    id="nivelman",
    naziv="Nivelmanski vlak",
    list="Nivelmanski vlak",
    obrazac="Nivelmanski obrazac br. 1 – obostrano priključen nivelmanski vlak",
    ulazi=(
        Ulaz("ha", "N8", "Visina repera RA", 3),
        *(u for red in _STAJALISTA for u in (
            Ulaz(f"dz{red}", f"C{red}", f"S{red - 8}: duljina do zadnje letve", 1),
            Ulaz(f"dp{red}", f"D{red}", f"S{red - 8}: duljina do prednje letve", 1),
            Ulaz(f"z1{red}", f"E{red}", f"S{red - 8}: zadnja, 1. podjela", 0),
            Ulaz(f"p1{red}", f"F{red}", f"S{red - 8}: prednja, 1. podjela", 0),
            Ulaz(f"z2{red}", f"G{red}", f"S{red - 8}: zadnja, 2. podjela", 0),
            Ulaz(f"p2{red}", f"H{red}", f"S{red - 8}: prednja, 2. podjela", 0))),
        Ulaz("hb", "N15", "Visina repera RB", 3),
    ),
    kutovi_ulaza=(),
    rezultati=(
        *(r for red in _STAJALISTA for r in (
            Rezultat(f"dh1{red}", f"S{red - 8}: Δh₁ (mm)", (f"I{red}",), tolerancija=0.01,
                     decimale=0, formula="Δh₁ = Z1 − P1"),
            Rezultat(f"dh2{red}", f"S{red - 8}: Δh₂ (mm)", (f"J{red}",), tolerancija=0.01,
                     decimale=0, formula="Δh₂ = Z2 − P2"),
            Rezultat(f"k{red}", f"S{red - 8}: kontrola Δh₁ − Δh₂ (mm)", (f"K{red}",),
                     tolerancija=0.01, decimale=0, formula="kontrola = Δh₁ − Δh₂"),
            Rezultat(f"dh{red}", f"S{red - 8}: srednja Δh (mm)", (f"L{red}",), tolerancija=0.01,
                     decimale=1, formula="Δh = (Δh₁ + Δh₂) / 2"),
            Rezultat(f"v{red}", f"S{red - 8}: popravak v (mm)", (f"M{red}",), tolerancija=0.01,
                     decimale=2, formula="v = fh · L / ΣL"),
            Rezultat(f"h{red}", f"S{red - 8}: visina vezne točke (m)", (f"N{red}",),
                     tolerancija=0.0002, decimale=4, formula="H = H prethodna + (Δh + v) / 1000"),
        )),
        Rezultat("suma_l", "ΣL (m)", ("D17",), tolerancija=0.01, decimale=1,
                 formula="zbroj duljina vizura"),
        Rezultat("suma_dh", "ΣΔh (mm)", ("L17",), tolerancija=0.01, decimale=1,
                 formula="zbroj srednjih Δh"),
        Rezultat("fh", "Visinska nesuglasica fh (mm)", ("M17",), tolerancija=0.01, decimale=1,
                 formula="fh = (HB − HA) · 1000 − ΣΔh"),
    ),
    izracun=_izracun_nivelman,
    generator=_generator_nivelman,
)

# --- MIR: tahimetrija i popis koordinata (DGU) ----------------------------------------
#
# Gornji dio, stupci: B točka | C–E očitanje r | F–H zenitni kut z | I d′ | J s (i u J8) |
# K d | L ΔH | M y | N x | O H. Retci: 8 stajalište S (y, x, H, i), 9 orijentacija T (y, x, r),
# 10 orijentacijski kut (C10:E10), 12–17 detaljne točke.
# Donji dio – popis koordinata po TS DGU, retci 21–26: B broj | C E | D N | E H terena |
# F visina voda | G vrsta | H stabilizacija | I nastanak. Slobodno područje od Q.

_DETALJ = (12, 13, 14, 15, 16, 17)
_POPIS0 = 21  # prvi redak popisa koordinata
# Vrsta točke → stabilizacija (šifre iz TS za DKP i DGE, pogl. 4.6.1).
_VRSTE_STAB = ((21, 1), (21, 6), (31, 9), (23, 9), (41, 6))


def _red_popisa(red: int) -> int:
    return _POPIS0 + _DETALJ.index(red)


def _izracun_tahimetrija(u: dict[str, float]) -> dict[str, float]:
    ni_st = _smjer_iz_koordinata(u["ys"], u["xs"], u["yt"], u["xt"])
    z_or = (ni_st - _kut(u, "rt")) % 360
    r: dict[str, float] = {"z_or": z_or}
    for red in _DETALJ:
        ni = (_kut(u, f"r{red}") + z_or) % 360
        zen = math.radians(_kut(u, f"z{red}"))
        d = u[f"dk{red}"] * math.sin(zen)
        dh = u[f"dk{red}"] * math.cos(zen) + u["i"] - u[f"s{red}"]
        y = u["ys"] + d * math.sin(math.radians(ni))
        x = u["xs"] + d * math.cos(math.radians(ni))
        h = u["hs"] + dh
        r.update({f"d{red}": d, f"dh{red}": dh, f"y{red}": y, f"x{red}": x, f"h{red}": h,
                  f"pe{red}": y, f"pn{red}": x, f"ph{red}": h})
    return r


def _generator_tahimetrija(rng: random.Random, varijanta: int, korak: int) -> dict[str, float]:
    u = {"ys": _koordinata(rng, 420000, 580000), "xs": _koordinata(rng, 4750000, 5140000),
         "hs": round(rng.uniform(150, 400), 3), "i": round(rng.uniform(1.40, 1.70), 3)}
    smjer_t = math.radians(rng.uniform(0, 360))
    d_t = rng.uniform(200, 600)
    u["yt"] = round(u["ys"] + d_t * math.sin(smjer_t), 2)
    u["xt"] = round(u["xs"] + d_t * math.cos(smjer_t), 2)
    ni_st = _smjer_iz_koordinata(u["ys"], u["xs"], u["yt"], u["xt"])
    z_or = rng.uniform(0, 360)

    def kut(k: float) -> float:
        return korak * round(k * 3600 / korak) / 3600 % 360

    _postavi_kut(u, "rt", kut((ni_st - z_or) % 360))
    for k, red in enumerate(_DETALJ):
        _postavi_kut(u, f"r{red}", kut(rng.uniform(0, 360)))
        _postavi_kut(u, f"z{red}", kut(rng.uniform(85, 95)))
        u[f"dk{red}"] = round(rng.uniform(15, 120), 3)
        u[f"s{red}"] = round(rng.choice((1.30, 1.50, 1.70, 2.00)), 2)
        vrsta, stab = _VRSTE_STAB[(k + varijanta) % len(_VRSTE_STAB)]
        u[f"broj{red}"] = float(100 + k + 1)
        u[f"vrsta{red}"], u[f"stab{red}"], u[f"nast{red}"] = float(vrsta), float(stab), 5.0
    return u


_TAHIMETRIJA = Zadatak(
    id="tahimetrija",
    naziv="Tahimetrija",
    list="Tahimetrija",
    obrazac="Tahimetrija (polarna metoda) i popis koordinata prema TS DGU",
    ulazi=(
        Ulaz("ys", "M8", "Stajalište S: y", 2), Ulaz("xs", "N8", "Stajalište S: x", 2),
        Ulaz("hs", "O8", "Stajalište S: H", 3), Ulaz("i", "J8", "Visina instrumenta i", 3),
        Ulaz("yt", "M9", "Orijentacija T: y", 2), Ulaz("xt", "N9", "Orijentacija T: x", 2),
        *_dms_ulazi("rt", "Očitanje na T", 9, "C"),
        *(u for red in _DETALJ for u in (
            *_dms_ulazi(f"r{red}", f"Točka (redak {red}): očitanje r", red, "C"),
            *_dms_ulazi(f"z{red}", f"Točka (redak {red}): zenitni kut", red, "F"),
            Ulaz(f"dk{red}", f"I{red}", f"Točka (redak {red}): kosa duljina d′", 3),
            Ulaz(f"s{red}", f"J{red}", f"Točka (redak {red}): visina signala s", 2))),
        *(u for red in _DETALJ for u in (
            Ulaz(f"broj{red}", f"B{_red_popisa(red)}", "Popis: broj točke", 0),
            Ulaz(f"vrsta{red}", f"G{_red_popisa(red)}", "Popis: vrsta točke", 0),
            Ulaz(f"stab{red}", f"H{_red_popisa(red)}", "Popis: stabilizacija", 0),
            Ulaz(f"nast{red}", f"I{_red_popisa(red)}", "Popis: nastanak", 0))),
    ),
    kutovi_ulaza=("rt", *(f"{p}{red}" for red in _DETALJ for p in ("r", "z"))),
    rezultati=(
        Rezultat("z_or", "Orijentacijski kut z", _dms_adrese(10, "C"), Vrsta.KUT, 1.0,
                 formula="z = νST − rT (νST iz koordinata), 0–360°", smjer=True),
        *(r for red in _DETALJ for r in (
            Rezultat(f"d{red}", f"Točka (redak {red}): horizontalna duljina d",
                     (f"K{red}",), tolerancija=0.005, decimale=3, formula="d = d′ · sin z"),
            Rezultat(f"dh{red}", f"Točka (redak {red}): ΔH", (f"L{red}",), tolerancija=0.005,
                     decimale=3, formula="ΔH = d′ · cos z + i − s"),
            Rezultat(f"y{red}", f"Točka (redak {red}): y", (f"M{red}",), tolerancija=0.01,
                     formula="y = yS + d · sin(r + z_or)"),
            Rezultat(f"x{red}", f"Točka (redak {red}): x", (f"N{red}",), tolerancija=0.01,
                     formula="x = xS + d · cos(r + z_or)"),
            Rezultat(f"h{red}", f"Točka (redak {red}): H", (f"O{red}",), tolerancija=0.01,
                     formula="H = HS + ΔH"),
        )),
        *(r for red in _DETALJ for r in (
            Rezultat(f"pe{red}", f"Popis (redak {_red_popisa(red)}): E", (f"C{_red_popisa(red)}",),
                     tolerancija=0.01, formula="E koordinata (m, 2 decimale)"),
            Rezultat(f"pn{red}", f"Popis (redak {_red_popisa(red)}): N", (f"D{_red_popisa(red)}",),
                     tolerancija=0.01, formula="N koordinata (m, 2 decimale)"),
            Rezultat(f"ph{red}", f"Popis (redak {_red_popisa(red)}): visina terena",
                     (f"E{_red_popisa(red)}",), tolerancija=0.01,
                     formula="visina terena HVRS71 (m, 2 decimale)"),
        )),
    ),
    izracun=_izracun_tahimetrija,
    generator=_generator_tahimetrija,
)

ZADACI: dict[str, Zadatak] = {z.id: z for z in (_SINUS, _KOSINUS, _TANGENS, _SMJERNI, _POLARNO,
                                                 _GIRUS, _ZENIT, _POLIGON, _NIVELMAN,
                                                 _TAHIMETRIJA)}


def osobni_podaci(zadatak: Zadatak, sjeme: int, jmbag: str, korak: int = 1) -> dict[str, float]:
    """Ulazni podaci studenta: isti za isto sjeme, zadatak i JMBAG (ne ovise o redoslijedu popisa).

    ``korak`` je točnost mjerenja kutova u sekundama (npr. 10: sekunde 0, 10, 20…)."""
    rng = random.Random(f"{sjeme}:{zadatak.id}:{jmbag}:{korak}")
    return zadatak.generator(rng, rng.randrange(4), korak)


def kontrolni_podaci(zadatak: Zadatak, korak: int = 1, broj: int = 4) -> list[dict[str, float]]:
    """Drugi skupovi ulaza na kojima se izvode formule studenta (uvijek isti, radi ponovljivosti)."""
    rng = random.Random(f"kontrola:{zadatak.id}:{korak}")
    return [zadatak.generator(rng, i, korak) for i in range(broj)]

"""Osnovni geodetski račun (MIR): kutne jedinice, trokut, smjerni kut i duljina.

Čiste funkcije bez ovisnosti; koriste ih prezentacije (primjeri na slajdovima),
generator individualnih zadataka i provjera predaja, pa su rezultati svugdje isti.
Kutovi su u decimalnim stupnjevima, a smjerni kutovi geodetski (od +N, u smjeru
kazaljke na satu, 0–360°).
"""

import math
from dataclasses import dataclass

RHO_SEK = 180 * 3600 / math.pi  # 206 264,806″ u radijanu


# --- kutne jedinice -------------------------------------------------------------


def iz_dms(stupnjevi: int, minute: int = 0, sekunde: float = 0.0) -> float:
    """° ′ ″ → decimalni stupnjevi (predznak nosi broj stupnjeva)."""
    predznak = -1 if stupnjevi < 0 else 1
    return predznak * (abs(stupnjevi) + minute / 60 + sekunde / 3600)


def u_dms(kut: float, decimala: int = 0) -> tuple[int, int, float]:
    """Decimalni stupnjevi → (°, ′, ″), sekunde zaokružene na ``decimala`` mjesta."""
    predznak = -1 if kut < 0 else 1
    jedinica = 10 ** decimala
    ukupno = round(abs(kut) * 3600 * jedinica)
    s = ukupno % (60 * jedinica) / jedinica
    m = ukupno // (60 * jedinica) % 60
    d = ukupno // (3600 * jedinica)
    return predznak * d, m, s if decimala else int(s)


def dms_tekst(kut: float, decimala: int = 0, razmak: str = " ") -> str:
    """Npr. ``52° 12′ 04″``; negativni kut s minusom."""
    d, m, s = u_dms(kut, decimala)
    znak = "−" if kut < 0 and d == 0 else ""
    sek = f"{s:0{3 + decimala}.{decimala}f}".replace(".", ",") if decimala else f"{s:02d}"
    return f"{znak}{d}°{razmak}{m:02d}′{razmak}{sek}″"


def sek_tekst(sekunde: float) -> str:
    """Kutna razlika u sekundama s predznakom, npr. ``+36″`` ili ``−12″``."""
    znak = "+" if sekunde > 0 else "−" if sekunde < 0 else ""
    return f"{znak}{abs(round(sekunde))}″"


def u_gon(kut: float) -> float:
    return kut * 400 / 360


def u_rad(kut: float) -> float:
    return math.radians(kut)


# --- trokut ----------------------------------------------------------------------


@dataclass(frozen=True)
class Izjednacenje:
    """Izjednačenje kutova trokuta uz uvjet α + β + γ = 180° (trigonometrijski obrazac 13)."""

    mjereni: tuple[float, float, float]
    nesuglasica_sek: float  # fβ = TREBA − IMA = 180° − Σ, u sekundama
    popravke_sek: tuple[float, float, float]  # zbroj = fβ
    izjednaceni: tuple[float, float, float]


def izjednaci_trokut(alfa: float, beta: float, gama: float) -> Izjednacenje:
    """Odstupanje se raspoređuje jednako na sva tri kuta (jednako točna mjerenja).

    Popravci su cijele sekunde sa zbrojem fβ. Ostatak dijeljenja s 3 ovdje dobiva najveći
    kut; provjera predaja prihvaća bilo koji raspored cijelih sekundi s ispravnim zbrojem.
    """
    mjereni = (alfa, beta, gama)
    f = round((180 - sum(mjereni)) * 3600)
    osnovna = int(f / 3)
    popravke = [osnovna] * 3
    ostatak = f - 3 * osnovna
    popravke[max(range(3), key=lambda i: mjereni[i])] += ostatak
    izjednaceni = tuple(k + v / 3600 for k, v in zip(mjereni, popravke, strict=True))
    return Izjednacenje(mjereni, f, tuple(float(v) for v in popravke), izjednaceni)


def sinusov(stranica: float, nasuprotni: float, kut: float) -> float:
    """Stranica nasuprot kutu ``kut`` iz poznate stranice i njoj nasuprotnog kuta."""
    return stranica * math.sin(math.radians(kut)) / math.sin(math.radians(nasuprotni))


def kosinusov_stranica(a: float, c: float, beta: float) -> float:
    """Treća stranica iz dviju stranica i kuta između njih: b² = a² + c² − 2ac·cos β."""
    return math.sqrt(a * a + c * c - 2 * a * c * math.cos(math.radians(beta)))


def kosinusov_kut(nasuprotna: float, s1: float, s2: float) -> float:
    """Kut nasuprot stranici ``nasuprotna``: cos α = (s1² + s2² − a²) / (2·s1·s2)."""
    return math.degrees(math.acos((s1 * s1 + s2 * s2 - nasuprotna**2) / (2 * s1 * s2)))


# --- smjerni kut i duljina ---------------------------------------------------------


def smjerni_kut(ya: float, xa: float, yb: float, xb: float) -> float:
    """Smjerni kut A→B iz koordinata (y = E, x = N), 0–360°."""
    return math.degrees(math.atan2(yb - ya, xb - xa)) % 360


def duljina(ya: float, xa: float, yb: float, xb: float) -> float:
    return math.hypot(yb - ya, xb - xa)


def polarno(ya: float, xa: float, smjer: float, d: float) -> tuple[float, float]:
    """1. geodetski zadatak: (y, x) točke iz točke A, smjernog kuta i horizontalne duljine."""
    v = math.radians(smjer)
    return ya + d * math.sin(v), xa + d * math.cos(v)


def obrnuti_smjerni(smjer: float) -> float:
    """ν_BA = ν_AB ± 180°."""
    return (smjer + 180) % 360


def prenesi_smjerni(smjer_prethodni: float, lijevi_kut: float) -> float:
    """Smjerni kut sljedeće strane iz prethodne i lijevog prijelomnog kuta: ν + β ± 180°."""
    return (smjer_prethodni + lijevi_kut - 180) % 360


def kvadrant(dy: float, dx: float) -> int:
    """Geodetski kvadrant (I–IV, u smjeru kazaljke) prema predznacima Δy i Δx."""
    if dy >= 0 and dx > 0:
        return 1
    if dy > 0 and dx <= 0:
        return 2
    if dy <= 0 and dx < 0:
        return 3
    return 4

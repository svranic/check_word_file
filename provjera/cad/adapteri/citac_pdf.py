"""Čitanje PDF ispisa (pypdf): tekst, veličina stranice, vektorski potezi i ispune.

Sadržaj stranice interpretira se operator po operator (stanje grafike ``q``/``Q``, ``cm``,
boje ``RG``/``rg``/``G``/``g``/``K``/``k``/``SC``/``sc``…, debljina ``w``, putanje i
crtanje ``S``/``f``/``B``…), uključujući Form XObjecte. Duljine i debljine preračunavaju se u
milimetre papira prema trenutačnoj transformaciji, kako ih ispisuje AutoCAD (DWG To PDF).
"""

import io
import logging
import math
from itertools import pairwise
from dataclasses import dataclass, field

from pypdf import PdfReader
from pypdf.generic import ContentStream

from provjera.cad.jezgra.ispis import RGB, Ispuna, Potez, SadrzajPdf

log = logging.getLogger(__name__)

MM_PO_PT = 25.4 / 72
_NAJVISE_OPERACIJA = 2_000_000
_NAJVISE_DUBINA = 8

Matrica = tuple[float, float, float, float, float, float]
_JEDINICNA: Matrica = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _pomnozi(m: Matrica, n: Matrica) -> Matrica:
    """m × n (PDF: nova CTM = m × stara)."""
    a, b, c, d, e, f = m
    a2, b2, c2, d2, e2, f2 = n
    return (a * a2 + b * c2, a * b2 + b * d2, c * a2 + d * c2, c * b2 + d * d2,
            e * a2 + f * c2 + e2, e * b2 + f * d2 + f2)


def _primijeni(m: Matrica, x: float, y: float) -> tuple[float, float]:
    return m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]


def _mjerilo(m: Matrica) -> float:
    return math.sqrt(abs(m[0] * m[3] - m[1] * m[2]))


def _u_rgb(vrijednosti: list[float]) -> RGB | None:
    try:
        v = [float(x) for x in vrijednosti]
    except (TypeError, ValueError):
        return None
    if len(v) == 1:
        siva = round(min(max(v[0], 0), 1) * 255)
        return siva, siva, siva
    if len(v) == 3:
        return tuple(round(min(max(x, 0), 1) * 255) for x in v)  # type: ignore[return-value]
    if len(v) == 4:
        c, m, y, k = (min(max(x, 0), 1) for x in v)
        return (round(255 * (1 - c) * (1 - k)), round(255 * (1 - m) * (1 - k)), round(255 * (1 - y) * (1 - k)))
    return None


@dataclass
class _Stanje:
    ctm: Matrica = _JEDINICNA
    potez: RGB = (0, 0, 0)
    ispuna: RGB = (0, 0, 0)
    debljina: float = 1.0

    def kopija(self) -> "_Stanje":
        return _Stanje(self.ctm, self.potez, self.ispuna, self.debljina)


@dataclass
class _Skupljac:
    potezi: list[Potez] = field(default_factory=list)
    ispune: list[Ispuna] = field(default_factory=list)
    operacija: int = 0


def _duljina(dijelovi: list[list[tuple[float, float]]]) -> float:
    return sum(math.dist(a, b) for d in dijelovi for a, b in pairwise(d))


def _povrsina(dijelovi: list[list[tuple[float, float]]]) -> float:
    ukupno = 0.0
    for d in dijelovi:
        if len(d) >= 3:
            ukupno += abs(sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(d, d[1:] + d[:1], strict=True))) / 2
    return ukupno


def _broj(op, i: int) -> float:
    return float(op[i])


def _izvrsi(sadrzaj, resursi, reader: PdfReader, stanje: _Stanje, skupljac: _Skupljac, dubina: int) -> None:
    try:
        tok = ContentStream(sadrzaj, reader)
    except Exception as greska:  # noqa: BLE001 — neispravan tok sadržaja se preskače
        log.debug("tok sadržaja nije čitljiv (%s)", type(greska).__name__)
        return
    stog: list[_Stanje] = []
    dijelovi: list[list[tuple[float, float]]] = []  # u pt papira
    for operandi, operator in tok.operations:
        skupljac.operacija += 1
        if skupljac.operacija > _NAJVISE_OPERACIJA:
            return
        try:
            op = operator.decode("latin1") if isinstance(operator, bytes) else str(operator)
            if op == "q":
                stog.append(stanje.kopija())
            elif op == "Q":
                if stog:
                    stanje = stog.pop()
            elif op == "cm":
                stanje.ctm = _pomnozi(tuple(float(x) for x in operandi), stanje.ctm)  # type: ignore[arg-type]
            elif op == "w":
                stanje.debljina = _broj(operandi, 0)
            elif op in ("RG", "G", "K", "SC", "SCN"):
                stanje.potez = _u_rgb(operandi) or stanje.potez
            elif op in ("rg", "g", "k", "sc", "scn"):
                stanje.ispuna = _u_rgb(operandi) or stanje.ispuna
            elif op == "m":
                dijelovi.append([_primijeni(stanje.ctm, _broj(operandi, 0), _broj(operandi, 1))])
            elif op == "l" and dijelovi:
                dijelovi[-1].append(_primijeni(stanje.ctm, _broj(operandi, 0), _broj(operandi, 1)))
            elif op in ("c", "v", "y") and dijelovi:
                dijelovi[-1].append(_primijeni(stanje.ctm, _broj(operandi, -2), _broj(operandi, -1)))
            elif op == "h" and dijelovi and dijelovi[-1]:
                dijelovi[-1].append(dijelovi[-1][0])
            elif op == "re":
                x, y, w, h = (_broj(operandi, i) for i in range(4))
                kutovi = [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)]
                dijelovi.append([_primijeni(stanje.ctm, *t) for t in kutovi])
            elif op in ("S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "n"):
                if op in ("s", "b", "b*"):
                    for d in dijelovi:
                        if d:
                            d.append(d[0])
                if op in ("S", "s", "B", "B*", "b", "b*"):
                    skupljac.potezi.append(Potez(stanje.potez, stanje.debljina * _mjerilo(stanje.ctm) * MM_PO_PT,
                                                 _duljina(dijelovi) * MM_PO_PT))
                if op in ("f", "F", "f*", "B", "B*", "b", "b*"):
                    skupljac.ispune.append(Ispuna(stanje.ispuna, _povrsina(dijelovi) * MM_PO_PT * MM_PO_PT))
                dijelovi = []
            elif op == "Do" and dubina < _NAJVISE_DUBINA:
                _xobject(operandi[0], resursi, reader, stanje, skupljac, dubina)
        except (IndexError, TypeError, ValueError, KeyError):
            continue


def _xobject(ime, resursi, reader: PdfReader, stanje: _Stanje, skupljac: _Skupljac, dubina: int) -> None:
    try:
        objekt = resursi["/XObject"][ime].get_object()
    except (KeyError, TypeError, AttributeError):
        return
    if objekt.get("/Subtype") != "/Form":
        return  # slike (logo) se ne provjeravaju
    novo = stanje.kopija()
    if "/Matrix" in objekt:
        novo.ctm = _pomnozi(tuple(float(x) for x in objekt["/Matrix"]), novo.ctm)  # type: ignore[arg-type]
    vlastiti = objekt.get("/Resources")
    _izvrsi(objekt, vlastiti.get_object() if vlastiti is not None else resursi, reader, novo, skupljac, dubina + 1)


def procitaj(sadrzaj: bytes) -> SadrzajPdf | None:
    """Sadržaj PDF-a ili None ako nije čitljiv PDF."""
    try:
        reader = PdfReader(io.BytesIO(sadrzaj))
        if reader.is_encrypted:
            reader.decrypt("")
        stranice = reader.pages
        if len(stranice) == 0:
            return None
        prva = stranice[0]
        okvir = prva.mediabox
        sirina, visina = float(okvir.width) * MM_PO_PT, float(okvir.height) * MM_PO_PT
        if int(prva.get("/Rotate", 0) or 0) % 180:
            sirina, visina = visina, sirina
        tekst = "\n".join((s.extract_text() or "") for s in stranice)
        skupljac = _Skupljac()
        resursi = prva.get("/Resources")
        sadrzaj_stranice = prva.get_contents()
        if sadrzaj_stranice is not None:
            _izvrsi(sadrzaj_stranice, resursi.get_object() if resursi is not None else {}, reader,
                    _Stanje(), skupljac, 0)
    except Exception as greska:  # noqa: BLE001 — svaki neuspjeh čitanja = nečitljiv PDF
        log.info("PDF nije čitljiv (%s)", type(greska).__name__)
        return None
    return SadrzajPdf(len(stranice), sirina, visina, tekst, tuple(skupljac.potezi), tuple(skupljac.ispune))

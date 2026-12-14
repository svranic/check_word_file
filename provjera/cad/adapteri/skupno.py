"""Skupna provjera mape predanih DXF datoteka Vježbe 5 i zbirni izvještaj (.xlsx).

Predaja se uparuje sa studentom iz ISVU popisa po nazivu datoteke; Rbr. studenta određuje
osobne podatke prema kojima se crtež provjerava. Neuparene predaje se ne mogu provjeriti
(nema Rbr.), osim ako se Rbr. zada ručno (provjera jedne datoteke).
"""

import hashlib
import io
from collections import defaultdict
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from provjera.cad.jezgra import podaci as podaci_modul
from provjera.cad.jezgra.profil import ProfilCad
from provjera.cad.jezgra.provjera import IzvjestajCad, provjeri
from provjera.zajednicko import naziv
from provjera.zajednicko.status import Status

_NAZIVI_STATUSA = {Status.PROSLO: "prošlo", Status.NE_PROLAZI: "ne prolazi",
                   Status.NEPROVJERLJIVO: "neprovjerljivo"}
_BOJE = {Status.PROSLO: "C6EFCE", Status.NE_PROLAZI: "FFC7CE", Status.NEPROVJERLJIVO: "FFEB9C"}


@dataclass(frozen=True)
class Student:
    rbr: int
    ime: str
    prezime: str
    jmbag: str


@dataclass(frozen=True)
class Predaja:
    putanja: Path
    student: Student | None
    izvjestaj: IzvjestajCad | None  # None: nije uparena (nema Rbr.)
    sha256: str


def upari(putanja: Path, profil: ProfilCad, studenti: Sequence[Student]) -> Student | None:
    kljuc = naziv.kljuc_uparivanja(putanja.name)
    return next((s for s in studenti
                 if naziv.kljuc_uparivanja(naziv.kanonski(s.ime, s.prezime, profil)) == kljuc), None)


def provjeri_datoteku(putanja: Path, profil: ProfilCad, studenti: Sequence[Student] = (),
                      rbr: int | None = None) -> Predaja:
    sadrzaj = putanja.read_bytes()
    student = upari(putanja, profil, studenti) if studenti else None
    broj = rbr if rbr is not None else (student.rbr if student else None)
    izvjestaj = None
    if broj is not None:
        izvjestaj = provjeri(putanja.name, sadrzaj, profil, podaci_modul.izradi(broj, profil.podaci))
    return Predaja(putanja, student, izvjestaj, hashlib.sha256(sadrzaj).hexdigest())


def provjeri_mapu(mapa: Path, profil: ProfilCad, studenti: Sequence[Student] = ()) -> list[Predaja]:
    return [provjeri_datoteku(p, profil, studenti) for p in sorted(mapa.rglob("*"))
            if p.is_file() and p.suffix.lower() in (".dxf", ".dwg")]


def iste_datoteke(predaje: Sequence[Predaja]) -> list[list[Predaja]]:
    grupe: dict[str, list[Predaja]] = defaultdict(list)
    for p in predaje:
        grupe[p.sha256].append(p)
    return [g for g in grupe.values() if len(g) > 1]


def _ime(p: Predaja) -> str:
    return f"{p.student.ime} {p.student.prezime}" if p.student else ""


def _zaglavlje(ws, stupci: Sequence[str]) -> None:
    ws.append(list(stupci))
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"


def _sirine(ws) -> None:
    for i, stupac in enumerate(ws.columns, start=1):
        najdulje = max((len(str(c.value)) for c in stupac if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, najdulje + 2), 90)


def zbirni_izvjestaj(predaje: Sequence[Predaja]) -> bytes:
    wb = Workbook()
    pregled = wb.active
    pregled.title = "Pregled"
    _zaglavlje(pregled, ["Datoteka", "Student", "JMBAG", "Rbr.", "Ukupno", "Ne prolazi", "Upozorenja",
                         "Napomena", "Neispunjeno"])
    for p in predaje:
        iz = p.izvjestaj
        if iz is None:
            pregled.append([p.putanja.name, "", "", "", "neprovjerljivo", "", "", "nije uparen s popisom (nema Rbr.)"])
            pregled.cell(pregled.max_row, 5).fill = PatternFill("solid", fgColor=_BOJE[Status.NEPROVJERLJIVO])
            continue
        napomena = f"odbijeno: {iz.odbijeno.value}" if iz.odbijeno else ""
        pregled.append([p.putanja.name, _ime(p), p.student.jmbag if p.student else "", iz.rbr,
                        _NAZIVI_STATUSA[iz.status], iz.broj(Status.NE_PROLAZI), len(iz.upozorenja), napomena,
                        "; ".join(s.opis for s in iz.obavezne if s.status is not Status.PROSLO)])
        pregled.cell(pregled.max_row, 5).fill = PatternFill("solid", fgColor=_BOJE[iz.status])

    detalji = wb.create_sheet("Detalji")
    _zaglavlje(detalji, ["Datoteka", "Student", "Stavka", "Vrsta", "Status", "Poruke"])
    for p in predaje:
        for s in (p.izvjestaj.stavke if p.izvjestaj else ()):
            detalji.append([p.putanja.name, _ime(p), s.opis, "obavezno" if s.obavezno else "upozorenje",
                            _NAZIVI_STATUSA[s.status], " ".join(s.poruke)])
            if s.status is not Status.PROSLO:
                boja = _BOJE[s.status] if s.obavezno else _BOJE[Status.NEPROVJERLJIVO]
                detalji.cell(detalji.max_row, 5).fill = PatternFill("solid", fgColor=boja)

    iste = wb.create_sheet("Iste datoteke")
    _zaglavlje(iste, ["Grupa", "Datoteka", "Student"])
    for i, grupa in enumerate(iste_datoteke(predaje), start=1):
        for p in grupa:
            iste.append([i, p.putanja.name, _ime(p)])
    for ws in (pregled, detalji, iste):
        _sirine(ws)
    spremnik = io.BytesIO()
    wb.save(spremnik)
    return spremnik.getvalue()


def tekst_izvjestaja(predaja: Predaja) -> str:
    iz = predaja.izvjestaj
    if iz is None:
        return f"{predaja.putanja.name}: NEPROVJERLJIVO (nije uparen s popisom; zadaj --rbr)"
    redovi = [f"{iz.naziv_datoteke} (Rbr. {iz.rbr}): {_NAZIVI_STATUSA[iz.status].upper()}"]
    if iz.odbijeno:
        return redovi[0] + f" (odbijeno: {iz.odbijeno.value})"
    for s in iz.stavke:
        if s.obavezno:
            oznaka = {Status.PROSLO: "✓", Status.NE_PROLAZI: "✗", Status.NEPROVJERLJIVO: "?"}[s.status]
        else:
            oznaka = "✓" if s.status is Status.PROSLO else "⚠"
        redovi.append(f"  {oznaka} {s.opis}" + ("" if s.obavezno else " (preporuka)"))
        redovi += [f"      {poruka}" for poruka in s.poruke]
    return "\n".join(redovi)

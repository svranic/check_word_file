"""Skupna provjera mape predanih PowerPoint vježbi i zbirni izvještaj (.xlsx).

Predaja se uparuje sa studentom iz ISVU popisa po nazivu datoteke; tada se ime na
naslovnom slajdu uspoređuje s imenom iz popisa. Izvještaj ima tri lista: pregled po
studentu, sve stavke s porukama i parove predaja s istim fotografijama.
"""

import io
from collections.abc import Sequence
from dataclasses import dataclass
from itertools import combinations
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from provjera.powerpoint.jezgra.profil import ProfilPowerPoint
from provjera.powerpoint.jezgra.provjera import IzvjestajPowerPoint, iste_fotografije, provjeri
from provjera.zajednicko import naziv
from provjera.zajednicko.status import Status

_NAZIVI_STATUSA = {Status.PROSLO: "prošlo", Status.NE_PROLAZI: "ne prolazi",
                   Status.NEPROVJERLJIVO: "neprovjerljivo"}
_BOJE = {Status.PROSLO: "C6EFCE", Status.NE_PROLAZI: "FFC7CE", Status.NEPROVJERLJIVO: "FFEB9C"}
_NASTAVCI = (".pptx", ".ppt", ".pptm")


@dataclass(frozen=True)
class Student:
    ime: str
    prezime: str
    jmbag: str


@dataclass(frozen=True)
class Predaja:
    putanja: Path
    student: Student | None
    izvjestaj: IzvjestajPowerPoint


def upari(putanja: Path, profil: ProfilPowerPoint, studenti: Sequence[Student]) -> Student | None:
    kljuc = naziv.kljuc_uparivanja(putanja.name)
    return next((s for s in studenti
                 if naziv.kljuc_uparivanja(naziv.kanonski(s.ime, s.prezime, profil)) == kljuc), None)


def provjeri_datoteku(putanja: Path, profil: ProfilPowerPoint,
                      studenti: Sequence[Student] = ()) -> Predaja:
    student = upari(putanja, profil, studenti) if studenti else None
    izvjestaj = provjeri(putanja.name, putanja.read_bytes(), profil,
                         student.ime if student else None, student.prezime if student else None)
    return Predaja(putanja, student, izvjestaj)


def provjeri_mapu(mapa: Path, profil: ProfilPowerPoint,
                  studenti: Sequence[Student] = ()) -> list[Predaja]:
    return [provjeri_datoteku(p, profil, studenti)
            for p in sorted(mapa.rglob("*"))
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in _NASTAVCI]


def iste_fotografije_parovi(predaje: Sequence[Predaja]) -> list[tuple[int, Predaja, Predaja]]:
    """Parovi predaja s istim datotekama fotografija (sumnja na prepisivanje)."""
    parovi = [(iste_fotografije(a.izvjestaj, b.izvjestaj), a, b) for a, b in combinations(predaje, 2)]
    return sorted((par for par in parovi if par[0]), key=lambda par: -par[0])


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
    _zaglavlje(pregled, ["Datoteka", "Student", "JMBAG", "Ukupno", "Ne prolazi", "Upozorenja",
                         "Zadnji spremio", "Napomena", "Neispunjeno"])
    for p in predaje:
        iz = p.izvjestaj
        napomena = (f"odbijeno: {iz.odbijeno.value}" if iz.odbijeno
                    else "" if p.student else "nije uparen s popisom")
        pregled.append([
            p.putanja.name, _ime(p), p.student.jmbag if p.student else "",
            _NAZIVI_STATUSA[iz.status], iz.broj(Status.NE_PROLAZI), len(iz.upozorenja),
            iz.svojstva.zadnji_izmijenio if iz.svojstva else "", napomena,
            "; ".join(s.opis for s in iz.obavezne if s.status is not Status.PROSLO),
        ])
        pregled.cell(pregled.max_row, 4).fill = PatternFill("solid", fgColor=_BOJE[iz.status])

    detalji = wb.create_sheet("Detalji")
    _zaglavlje(detalji, ["Datoteka", "Student", "Stavka", "Vrsta", "Status", "Poruke"])
    for p in predaje:
        for s in p.izvjestaj.stavke:
            detalji.append([p.putanja.name, _ime(p), s.opis,
                            "obavezno" if s.obavezno else "upozorenje",
                            _NAZIVI_STATUSA[s.status], " ".join(s.poruke)])
            if s.status is not Status.PROSLO:
                boja = _BOJE[s.status] if s.obavezno else _BOJE[Status.NEPROVJERLJIVO]
                detalji.cell(detalji.max_row, 5).fill = PatternFill("solid", fgColor=boja)

    iste = wb.create_sheet("Iste fotografije")
    _zaglavlje(iste, ["Broj istih fotografija", "Datoteka A", "Student A", "Datoteka B", "Student B"])
    for broj, a, b in iste_fotografije_parovi(predaje):
        iste.append([broj, a.putanja.name, _ime(a), b.putanja.name, _ime(b)])
    for ws in (pregled, detalji, iste):
        _sirine(ws)
    spremnik = io.BytesIO()
    wb.save(spremnik)
    return spremnik.getvalue()


def tekst_izvjestaja(izvjestaj: IzvjestajPowerPoint) -> str:
    """Čitljiv izvještaj jedne datoteke za naredbeni redak."""
    redovi = [f"{izvjestaj.naziv_datoteke}: {_NAZIVI_STATUSA[izvjestaj.status].upper()}"]
    if izvjestaj.odbijeno:
        return redovi[0] + f" (odbijeno: {izvjestaj.odbijeno.value})"
    for s in izvjestaj.stavke:
        if s.obavezno:
            oznaka = {Status.PROSLO: "✓", Status.NE_PROLAZI: "✗", Status.NEPROVJERLJIVO: "?"}[s.status]
        else:
            oznaka = "✓" if s.status is Status.PROSLO else "⚠"
        redovi.append(f"  {oznaka} {s.opis}" + ("" if s.obavezno else " (preporuka)"))
        redovi += [f"      {poruka}" for poruka in s.poruke]
    return "\n".join(redovi)

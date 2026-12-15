"""Skupna provjera predaja Vježbe 5 (nastavnik) i zbirni izvještaj (.xlsx).

Student predaje **ZIP** ``Ime_Prezime_GiG_OG_Vjezba_5.zip`` u kojem su DXF crtež i PDF ispis
(isti naziv, nastavci .dxf i .pdf). Provjerava se:

* ZIP: naziv po obrascu, sadrži točno jedan DXF i jedan PDF (višak datoteka je upozorenje),
* DXF: sve kao u web provjeri studenta (``jezgra.provjera``),
* PDF: format A4, podaci studenta u zaglavlju, boje i debljine linija prema G-DGE.ctb
  (``jezgra.ispis``).

Predaja se uparuje sa studentom iz ISVU popisa po nazivu datoteke; Rbr. studenta određuje
osobne podatke prema kojima se crtež provjerava. Neuparena predaja je neprovjerljiva (nema
Rbr.), osim ako se Rbr. zada ručno (provjera jedne datoteke). Pojedinačni DXF (bez ZIP-a) i dalje
se može provjeriti, bez PDF-a.
"""

import hashlib
import io
import zipfile
from collections import defaultdict
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path, PurePosixPath

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from provjera.cad.adapteri import citac_pdf
from provjera.cad.jezgra import ispis
from provjera.cad.jezgra import podaci as podaci_modul
from provjera.cad.jezgra.profil import ProfilCad
from provjera.cad.jezgra.provjera import IzvjestajCad, Stavka, _stavka, provjeri
from provjera.zajednicko import naziv
from provjera.zajednicko.status import Status
from provjera.zajednicko.ulaz import RazlogOdbijanja

NASTAVCI = (".zip", ".dxf")
_NAZIVI_STATUSA = {Status.PROSLO: "prošlo", Status.NE_PROLAZI: "ne prolazi",
                   Status.NEPROVJERLJIVO: "neprovjerljivo"}
_BOJE = {Status.PROSLO: "C6EFCE", Status.NE_PROLAZI: "FFC7CE", Status.NEPROVJERLJIVO: "FFEB9C"}
_SMECE = ("__macosx", "desktop.ini", "thumbs.db", ".ds_store")
# Raspakirani ZIP smije biti najviše ovoliko puta veći od najveće dopuštene DXF datoteke.
_KRATNIK_ZIPA = 3
_RAZLOZI_DXF = {
    RazlogOdbijanja.PRAZNA: "DXF datoteka u ZIP-u je prazna.",
    RazlogOdbijanja.NEISPRAVAN_FORMAT: "Datoteka nije DXF (možda je DWG preimenovan u .dxf).",
    RazlogOdbijanja.PREVELIKA: "DXF datoteka je veća od dopuštene.",
    RazlogOdbijanja.OSTECENA: "DXF datoteka je oštećena i ne može se pročitati.",
}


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
    izvjestaj: IzvjestajCad
    sha256: str  # DXF (ili cijela datoteka ako DXF nije pronađen)
    sha256_pdf: str = ""


def upari(putanja: Path, profil: ProfilCad, studenti: Sequence[Student]) -> Student | None:
    kljuc = naziv.kljuc_uparivanja(putanja.name)
    return next((s for s in studenti
                 if naziv.kljuc_uparivanja(naziv.kanonski(s.ime, s.prezime, profil)) == kljuc), None)


def _bez_rbr(naziv_datoteke: str, stavke: Sequence[Stavka] = ()) -> IzvjestajCad:
    rbr = Stavka("rbr", "Uparivanje s popisom studenata (Rbr.)", Status.NEPROVJERLJIVO, True, (
        "Predaja nije uparena ni s jednim studentom s popisa – nema Rbr. za osobne podatke.",
        "Učitaj ISVU popis ili provjeri datoteku uz --rbr.",))
    return IzvjestajCad(naziv_datoteke, None, (*stavke, rbr))


def _hash(sadrzaj: bytes) -> str:
    return hashlib.sha256(sadrzaj).hexdigest()


def _raspakiraj(sadrzaj: bytes, najveca_mb: int) -> tuple[dict[str, bytes], RazlogOdbijanja | None]:
    """Datoteke iz ZIP-a (samo ime, bez mapa) ili razlog odbijanja."""
    if not sadrzaj:
        return {}, RazlogOdbijanja.PRAZNA
    try:
        with zipfile.ZipFile(io.BytesIO(sadrzaj)) as arhiva:
            clanovi = [c for c in arhiva.infolist() if not c.is_dir()]
            if sum(c.file_size for c in clanovi) > _KRATNIK_ZIPA * najveca_mb * 1024 * 1024:
                return {}, RazlogOdbijanja.ZIP_BOMBA
            datoteke = {}
            for c in clanovi:
                ime = PurePosixPath(c.filename.replace("\\", "/"))
                if any(dio.lower() in _SMECE for dio in ime.parts) or ime.name.startswith("~$"):
                    continue
                datoteke[naziv.nfc(ime.name)] = arhiva.read(c)
    except (zipfile.BadZipFile, zipfile.LargeZipFile, NotImplementedError, OSError, EOFError, ValueError):
        return {}, RazlogOdbijanja.OSTECENA
    return datoteke, None


def _zip_stavke(naziv_zipa: str, datoteke: dict[str, bytes], profil: ProfilCad) -> list[Stavka]:
    stavke = [_stavka("zip_naziv", "ZIP: naziv predaje", [] if ispis.odgovara_obrascu(naziv_zipa, profil, ".zip")
                      else [f"Naziv „{naziv_zipa}” ne odgovara obrascu {ispis.obrazac(profil, '.zip')}."],
                      "Spakiraj DXF i PDF u ZIP i nazovi ga Ime_Prezime_GiG_OG_Vjezba_5.zip.")]
    po_nastavku: dict[str, list[str]] = defaultdict(list)
    for ime in datoteke:
        po_nastavku[PurePosixPath(ime).suffix.lower()].append(ime)
    greske = []
    for nastavak, opis in ((".dxf", "DXF crtež"), (".pdf", "PDF ispis")):
        broj = len(po_nastavku[nastavak])
        if broj == 0:
            greske.append(f"U ZIP-u nema datoteke {nastavak} ({opis}).")
        elif broj > 1:
            greske.append(f"U ZIP-u je {broj} datoteka {nastavak}; treba točno jedna.")
    if not po_nastavku[".dxf"] and po_nastavku[".dwg"]:
        greske.append("Predan je DWG umjesto DXF-a: spremi crtež kao AutoCAD 2000/LT2000 DXF.")
    stavke.append(_stavka("zip_sadrzaj", "ZIP: sadrži DXF i PDF", greske,
                          "U ZIP stavi samo Ime_Prezime_GiG_OG_Vjezba_5.dxf i Ime_Prezime_GiG_OG_Vjezba_5.pdf."))
    visak = sorted(ime for n, imena in po_nastavku.items() if n not in (".dxf", ".pdf") for ime in imena)
    stavke.append(_stavka("zip_visak", "ZIP: bez suvišnih datoteka", [f"Suvišne datoteke: {', '.join(visak)}."]
                          if visak else [], "Predaju se samo DXF i PDF.", obavezno=False))
    return stavke


def _dxf_stavke(ime: str, sadrzaj: bytes, profil: ProfilCad, podaci: podaci_modul.OsobniPodaci) -> list[Stavka]:
    izvjestaj = provjeri(ime, sadrzaj, profil, podaci)
    if izvjestaj.odbijeno is not None:
        return [Stavka("dxf_ulaz", "DXF: datoteka se može pročitati", Status.NE_PROLAZI, True,
                       (_RAZLOZI_DXF.get(izvjestaj.odbijeno, izvjestaj.odbijeno.value),))]
    return list(izvjestaj.stavke)


def provjeri_zip(naziv_zipa: str, sadrzaj: bytes, profil: ProfilCad, student: Student | None,
                 rbr: int | None) -> tuple[IzvjestajCad, str, str]:
    """Izvještaj ZIP predaje i otisci (SHA-256) DXF-a i PDF-a."""
    datoteke, razlog = _raspakiraj(sadrzaj, profil.pravila.najveca_mb)
    if razlog is not None:
        return IzvjestajCad(naziv_zipa, razlog, rbr=rbr), _hash(sadrzaj), ""
    stavke = _zip_stavke(naziv_zipa, datoteke, profil)
    dxf = next(((i, b) for i, b in sorted(datoteke.items()) if i.lower().endswith(".dxf")), None)
    pdf = next(((i, b) for i, b in sorted(datoteke.items()) if i.lower().endswith(".pdf")), None)
    otisak_dxf = _hash(dxf[1]) if dxf else _hash(sadrzaj)
    otisak_pdf = _hash(pdf[1]) if pdf else ""
    if rbr is None:
        return _bez_rbr(naziv_zipa, stavke), otisak_dxf, otisak_pdf
    podaci = podaci_modul.izradi(rbr, profil.podaci)
    if dxf:
        stavke += _dxf_stavke(*dxf, profil, podaci)
    if pdf:
        osoba = ispis.PodaciStudenta(student.ime, student.prezime, student.jmbag) if student else None
        stavke += ispis.provjeri_ispis(pdf[0], citac_pdf.procitaj(pdf[1]), profil, podaci, osoba)
    return IzvjestajCad(naziv_zipa, None, tuple(stavke), rbr), otisak_dxf, otisak_pdf


def provjeri_datoteku(putanja: Path, profil: ProfilCad, studenti: Sequence[Student] = (),
                      rbr: int | None = None) -> Predaja:
    sadrzaj = putanja.read_bytes()
    student = upari(putanja, profil, studenti) if studenti else None
    broj = rbr if rbr is not None else (student.rbr if student else None)
    if putanja.suffix.lower() == ".zip":
        izvjestaj, otisak, otisak_pdf = provjeri_zip(putanja.name, sadrzaj, profil, student, broj)
        return Predaja(putanja, student, izvjestaj, otisak, otisak_pdf)
    if broj is None:
        return Predaja(putanja, student, _bez_rbr(putanja.name), _hash(sadrzaj))
    izvjestaj = provjeri(putanja.name, sadrzaj, profil, podaci_modul.izradi(broj, profil.podaci))
    return Predaja(putanja, student, izvjestaj, _hash(sadrzaj))


def provjeri_mapu(mapa: Path, profil: ProfilCad, studenti: Sequence[Student] = ()) -> list[Predaja]:
    return [provjeri_datoteku(p, profil, studenti) for p in sorted(mapa.rglob("*"))
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in NASTAVCI]


def iste_datoteke(predaje: Sequence[Predaja]) -> list[list[Predaja]]:
    """Grupe predaja s istim DXF crtežom."""
    grupe: dict[str, list[Predaja]] = defaultdict(list)
    for p in predaje:
        grupe[p.sha256].append(p)
    return [g for g in grupe.values() if len(g) > 1]


def isti_pdf(predaje: Sequence[Predaja]) -> list[list[Predaja]]:
    """Grupe predaja s istim PDF ispisom."""
    grupe: dict[str, list[Predaja]] = defaultdict(list)
    for p in predaje:
        if p.sha256_pdf:
            grupe[p.sha256_pdf].append(p)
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


def _status_dijela(iz: IzvjestajCad, prefiks: str) -> str:
    dio = [s for s in iz.obavezne if s.kljuc.startswith(prefiks)]
    if not dio:
        return ""
    statusi = {s.status for s in dio}
    for status in (Status.NE_PROLAZI, Status.NEPROVJERLJIVO):
        if status in statusi:
            return _NAZIVI_STATUSA[status]
    return _NAZIVI_STATUSA[Status.PROSLO]


def zbirni_izvjestaj(predaje: Sequence[Predaja]) -> bytes:
    wb = Workbook()
    pregled = wb.active
    pregled.title = "Pregled"
    _zaglavlje(pregled, ["Datoteka", "Student", "JMBAG", "Rbr.", "Ukupno", "PDF", "Ne prolazi", "Upozorenja",
                         "Napomena", "Neispunjeno"])
    for p in predaje:
        iz = p.izvjestaj
        napomena = f"odbijeno: {iz.odbijeno.value}" if iz.odbijeno else ""
        pregled.append([p.putanja.name, _ime(p), p.student.jmbag if p.student else "", iz.rbr or "",
                        _NAZIVI_STATUSA[iz.status], _status_dijela(iz, "pdf_"), iz.broj(Status.NE_PROLAZI),
                        len(iz.upozorenja), napomena,
                        "; ".join(s.opis for s in iz.obavezne if s.status is not Status.PROSLO)])
        pregled.cell(pregled.max_row, 5).fill = PatternFill("solid", fgColor=_BOJE[iz.status])

    detalji = wb.create_sheet("Detalji")
    _zaglavlje(detalji, ["Datoteka", "Student", "Stavka", "Vrsta", "Status", "Poruke"])
    for p in predaje:
        for s in p.izvjestaj.stavke:
            detalji.append([p.putanja.name, _ime(p), s.opis, "obavezno" if s.obavezno else "upozorenje",
                            _NAZIVI_STATUSA[s.status], " ".join(s.poruke)])
            if s.status is not Status.PROSLO:
                boja = _BOJE[s.status] if s.obavezno else _BOJE[Status.NEPROVJERLJIVO]
                detalji.cell(detalji.max_row, 5).fill = PatternFill("solid", fgColor=boja)

    iste = wb.create_sheet("Iste datoteke")
    _zaglavlje(iste, ["Grupa", "Vrsta", "Datoteka", "Student"])
    for vrsta, grupe in (("DXF", iste_datoteke(predaje)), ("PDF", isti_pdf(predaje))):
        for i, grupa in enumerate(grupe, start=1):
            for p in grupa:
                iste.append([i, vrsta, p.putanja.name, _ime(p)])
    for ws in (pregled, detalji, iste):
        _sirine(ws)
    spremnik = io.BytesIO()
    wb.save(spremnik)
    return spremnik.getvalue()


def tekst_izvjestaja(predaja: Predaja) -> str:
    iz = predaja.izvjestaj
    rbr = f" (Rbr. {iz.rbr})" if iz.rbr is not None else ""
    redovi = [f"{iz.naziv_datoteke}{rbr}: {_NAZIVI_STATUSA[iz.status].upper()}"]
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

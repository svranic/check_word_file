"""Naredbeni redak CAD vježbe 5 (nastavnik).

    uv run python -m provjera.cad materijali samples/cad/nastava --popis isvu.xlsx
    uv run python -m provjera.cad materijali samples/cad/nastava --broj 60 --primjer 7
    uv run python -m provjera.cad provjeri predaje/ --popis isvu.xlsx --izvjestaj zbirno.xlsx
    uv run python -m provjera.cad provjeri Ana_Horvat_GiG_OG_Vjezba_5.zip --popis isvu.xlsx --detaljno
    uv run python -m provjera.cad provjeri Ana_Horvat_GiG_OG_Vjezba_5.dxf --rbr 17

``materijali`` izrađuje paket predloška (DXF, a uz ODA File Converter i DWG/DWT), zadaću,
tablicu osobnih podataka i nastavničko rješenje za primjer Rbr. ``provjeri`` provjerava
predaje: ZIP (DXF + PDF ispis) ili pojedinačni DXF; Rbr. se uzima iz ISVU popisa (uparivanje po
nazivu) ili iz ``--rbr``. Ime, prezime i JMBAG u PDF-u provjeravaju se samo uz popis.
Prezentacija: ``python -m provjera.powerpoint auditorne-cad izlaz/``.
"""

import argparse
import sys
from pathlib import Path

from provjera.cad.adapteri import materijali, skupno
from provjera.cad.jezgra import profil as profil_modul

PROFIL = Path(__file__).resolve().parents[2] / "profili" / "cad" / "vjezba_5.toml"


def _isvu(putanja: Path):
    from provjera.word.adapteri.popis import ucitaj_isvu

    ucitano = ucitaj_isvu(putanja.read_bytes())
    for greska in ucitano.greske:
        print(f"Upozorenje (redak {greska.redak}): {greska.poruka_kljuc}", file=sys.stderr)
    return [s for s in ucitano.studenti if s.aktivan]


def _materijali(args, profil) -> int:
    if args.popis:
        studenti = [materijali.Student(s.rbr, s.ime, s.prezime, s.jmbag) for s in _isvu(args.popis)]
    else:
        studenti = [materijali.Student(rbr) for rbr in range(1, args.broj + 1)]
    preveliki = [s.rbr for s in studenti if s.rbr > profil.podaci.najvise_rbr]
    if preveliki:
        raise SystemExit(f"Rbr. veći od {profil.podaci.najvise_rbr} (podaci.najvise_rbr): {preveliki}")
    for putanja in materijali.izradi_sve(profil, args.izlaz, studenti, args.primjer):
        print(putanja)
    from provjera.cad.adapteri import dwg

    if dwg.pretvarac() is None:
        print("Napomena: ODA File Converter nije pronađen – izrađen je samo DXF predložak (bez DWG/DWT).")
    return 0


def _provjeri(args, profil) -> int:
    studenti = [skupno.Student(s.rbr, s.ime, s.prezime, s.jmbag) for s in _isvu(args.popis)] if args.popis else []
    if args.ulaz.is_file():
        print(skupno.tekst_izvjestaja(skupno.provjeri_datoteku(args.ulaz, profil, studenti, args.rbr)))
        return 0
    predaje = skupno.provjeri_mapu(args.ulaz, profil, studenti)
    for p in predaje:
        if args.detaljno:
            print(skupno.tekst_izvjestaja(p))
        else:
            print(f"{p.izvjestaj.status.value:15} {p.putanja.name}")
    for vrsta, grupe in (("DXF", skupno.iste_datoteke(predaje)), ("PDF", skupno.isti_pdf(predaje))):
        for grupa in grupe:
            print(f"Isti {vrsta}: " + " = ".join(p.putanja.name for p in grupa))
    if args.izvjestaj:
        args.izvjestaj.write_bytes(skupno.zbirni_izvjestaj(predaje))
        print(f"Zbirni izvještaj: {args.izvjestaj}")
    return 0


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(prog="python -m provjera.cad", description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--profil", type=Path, default=PROFIL)
    pod = parser.add_subparsers(dest="naredba", required=True)
    m = pod.add_parser("materijali", help="predložak, zadaća, tablica podataka i rješenje")
    m.add_argument("izlaz", type=Path)
    m.add_argument("--popis", type=Path, help="ISVU izvoz (.xlsx): Rbr. i imena studenata")
    m.add_argument("--broj", type=int, default=60, help="bez popisa: Rbr. 1 … broj")
    m.add_argument("--primjer", type=int, default=1, help="Rbr. za primjer i nastavničko rješenje")
    p = pod.add_parser("provjeri", help="provjera predaja (ZIP s DXF-om i PDF-om ili DXF)")
    p.add_argument("ulaz", type=Path, help="ZIP/DXF datoteka ili mapa predaja")
    p.add_argument("--popis", type=Path, help="ISVU izvoz: uparivanje predaja i Rbr.")
    p.add_argument("--rbr", type=int, help="Rbr. za jednu datoteku (bez popisa)")
    p.add_argument("--izvjestaj", type=Path, help="zbirni izvještaj (.xlsx)")
    p.add_argument("--detaljno", action="store_true")
    args = parser.parse_args(argv)
    profil = profil_modul.ucitaj(args.profil.read_bytes())
    return _materijali(args, profil) if args.naredba == "materijali" else _provjeri(args, profil)


if __name__ == "__main__":
    raise SystemExit(main())

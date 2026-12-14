"""Naredbeni redak PowerPoint vježbi.

    uv run python -m provjera.powerpoint predlozak izlaz/
    uv run python -m provjera.powerpoint auditorne izlaz/ --omjer 4:3
    uv run python -m provjera.powerpoint auditorne-word izlaz/ --omjer 16:9
    uv run python -m provjera.powerpoint auditorne-excel izlaz/ --omjer 16:9
    uv run python -m provjera.powerpoint auditorne-irfanview izlaz/ --omjer 16:9
    uv run python -m provjera.powerpoint auditorne-cad izlaz/ --omjer 16:9
    uv run python -m provjera.powerpoint provjeri profili/powerpoint/vjezba_3.toml predaje/ \
        --popis isvu.xlsx --izvjestaj zbirno.xlsx

Predložak i auditorne vježbe bez ``--omjer`` izrađuju se u obje inačice (16:9 i 4:3).
S ``--popis`` se predaje uparuju sa studentima, a ime na naslovnom slajdu uspoređuje
se s imenom iz ISVU popisa.
"""

import argparse
import sys
from pathlib import Path

from provjera.powerpoint.adapteri import (
    auditorne,
    auditorne_cad,
    auditorne_excel,
    auditorne_irfanview,
    auditorne_word,
    predlozak,
    skupno,
)
from provjera.powerpoint.jezgra import profil as profil_modul
from provjera.powerpoint.jezgra.predlozak import OMJERI

NAZIVI = {
    "predlozak": ("GiG_OG_Vjezba_3_predlozak", predlozak.izradi),
    "auditorne": ("GiG_OG_Vjezba_3_auditorne_vjezbe", auditorne.izradi),
    "auditorne-word": ("GiG_OG_Vjezba_1_auditorne_vjezbe", auditorne_word.izradi),
    "auditorne-excel": ("GiG_OG_Vjezba_2_auditorne_vjezbe", auditorne_excel.izradi),
    "auditorne-irfanview": ("GiG_OG_Vjezba_4_auditorne_vjezbe", auditorne_irfanview.izradi),
    "auditorne-cad": ("GiG_OG_Vjezba_5_auditorne_vjezbe", auditorne_cad.izradi),
}


def _izradi(args: argparse.Namespace) -> int:
    args.izlaz.mkdir(parents=True, exist_ok=True)
    naziv, izradi = NAZIVI[args.naredba]
    for omjer in [args.omjer] if args.omjer else OMJERI:
        putanja = args.izlaz / f"{naziv}_{omjer.replace(':', 'x')}.pptx"
        putanja.write_bytes(izradi(omjer))
        print(putanja)
    return 0


def _studenti(putanja: Path | None) -> list[skupno.Student]:
    if putanja is None:
        return []
    # ISVU izvoz čita isti čitač kao i Word vježbe.
    from provjera.word.adapteri.popis import ucitaj_isvu

    ucitano = ucitaj_isvu(putanja.read_bytes())
    for greska in ucitano.greske:
        print(f"Upozorenje (redak {greska.redak}): {greska.poruka_kljuc}", file=sys.stderr)
    return [skupno.Student(s.ime, s.prezime, s.jmbag) for s in ucitano.studenti if s.aktivan]


def _provjeri(args: argparse.Namespace) -> int:
    profil = profil_modul.ucitaj(args.profil.read_bytes())
    studenti = _studenti(args.popis)
    if args.ulaz.is_file():
        print(skupno.tekst_izvjestaja(skupno.provjeri_datoteku(args.ulaz, profil, studenti).izvjestaj))
        return 0
    predaje = skupno.provjeri_mapu(args.ulaz, profil, studenti)
    for p in predaje:
        print(skupno.tekst_izvjestaja(p.izvjestaj) if args.detaljno else
              f"{p.izvjestaj.status.value:15} {p.putanja.name}")
    for broj, a, b in skupno.iste_fotografije_parovi(predaje):
        print(f"Iste fotografije ({broj}): {a.putanja.name} ↔ {b.putanja.name}")
    if args.izvjestaj:
        args.izvjestaj.write_bytes(skupno.zbirni_izvjestaj(predaje))
        print(f"Zbirni izvještaj: {args.izvjestaj}")
    return 0


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):  # Windows konzola nije uvijek UTF-8
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(prog="python -m provjera.powerpoint", description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    pod = parser.add_subparsers(dest="naredba", required=True)
    for naredba, pomoc in (("predlozak", "izradi predložak za studente"),
                           ("auditorne", "izradi prezentaciju auditornih vježbi 3 (PowerPoint)"),
                           ("auditorne-word", "izradi prezentaciju auditornih vježbi 1 (Word)"),
                           ("auditorne-excel", "izradi prezentaciju auditornih vježbi 2 (Excel)"),
                           ("auditorne-irfanview", "izradi prezentaciju auditornih vježbi 4 (IrfanView)"),
                           ("auditorne-cad", "izradi prezentaciju auditornih vježbi 5 (CAD)")):
        p = pod.add_parser(naredba, help=pomoc)
        p.add_argument("izlaz", type=Path, help="izlazna mapa")
        p.add_argument("--omjer", choices=OMJERI, help="samo jedan omjer slajda")
        p.set_defaults(funkcija=_izradi)

    p = pod.add_parser("provjeri", help="provjeri datoteku ili mapu predaja")
    p.add_argument("profil", type=Path)
    p.add_argument("ulaz", type=Path, help="predana .pptx datoteka ili mapa predaja")
    p.add_argument("--popis", type=Path, help="ISVU izvoz (.xlsx) za uparivanje i provjeru imena")
    p.add_argument("--izvjestaj", type=Path, help="zbirni izvještaj (.xlsx) za mapu")
    p.add_argument("--detaljno", action="store_true", help="ispiši sve stavke svake predaje")
    p.set_defaults(funkcija=_provjeri)

    args = parser.parse_args(argv)
    return args.funkcija(args)


if __name__ == "__main__":
    raise SystemExit(main())

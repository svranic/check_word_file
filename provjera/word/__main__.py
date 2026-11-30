"""Naredbeni redak Word vježbi (nastavnik).

    uv run python -m provjera.word vjezba-4 izlaz/ --popis isvu.xlsx
    uv run python -m provjera.word vjezba-4 izlaz/ --broj 40

``vjezba-4`` izrađuje predložak izvješća, opis zadaće s tablicom zadataka, ispunjeni primjer,
osobne fotografije i Excel tablicu zadataka (Rbr. → fotografija i parametri). S ``--popis``
se koriste Rbr. i imena iz ISVU izvoza; bez njega ``--broj`` fotografija (Rbr. 1 … broj).
"""

import argparse
import sys
from pathlib import Path

from provjera.word.adapteri import vjezba_4
from provjera.word.jezgra import fotografija
from provjera.word.jezgra import profil as profil_modul

PROFIL = Path(__file__).resolve().parents[2] / "profili" / "word" / "vjezba_4.toml"


def _studenti(args: argparse.Namespace) -> list[vjezba_4.Student]:
    if args.popis is None:
        return [vjezba_4.Student(rbr) for rbr in range(1, args.broj + 1)]
    from provjera.word.adapteri.popis import ucitaj_isvu

    ucitano = ucitaj_isvu(args.popis.read_bytes())
    for greska in ucitano.greske:
        print(f"Upozorenje (redak {greska.redak}): {greska.poruka_kljuc}", file=sys.stderr)
    studenti = [vjezba_4.Student(s.rbr, s.ime, s.prezime, s.jmbag) for s in ucitano.studenti if s.aktivan]
    preveliki = [s.rbr for s in studenti if s.rbr > fotografija.NAJVISE]
    if preveliki:
        raise SystemExit(f"Rbr. veći od {fotografija.NAJVISE} nema fotografiju: {preveliki}")
    return studenti


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(prog="python -m provjera.word", description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    pod = parser.add_subparsers(dest="naredba", required=True)
    p = pod.add_parser("vjezba-4", help="materijali Vježbe 4 (IrfanView)")
    p.add_argument("izlaz", type=Path, help="izlazna mapa")
    p.add_argument("--profil", type=Path, default=PROFIL)
    p.add_argument("--popis", type=Path, help="ISVU izvoz (.xlsx): Rbr. i imena studenata")
    p.add_argument("--broj", type=int, default=fotografija.NAJVISE,
                   help="bez popisa: broj fotografija (Rbr. 1 … broj)")
    p.add_argument("--primjer", type=int, default=1, help="Rbr. za ispunjeni primjer izvješća")
    args = parser.parse_args(argv)

    profil = profil_modul.ucitaj(args.profil.read_bytes())
    if profil.fotografija is None:
        raise SystemExit("Profil nema odjeljak [fotografija].")
    for putanja in vjezba_4.izradi_sve(profil, args.izlaz, _studenti(args), args.primjer):
        if putanja.suffix != ".jpg":
            print(putanja)
    print(f"Fotografije: {args.izlaz / 'fotografije'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

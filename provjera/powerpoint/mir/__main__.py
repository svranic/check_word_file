"""Izrada prezentacija kolegija MIR (16:9).

    uv run python -m provjera.powerpoint.mir izlaz/            # sve prezentacije
    uv run python -m provjera.powerpoint.mir izlaz/ P01 V1     # samo navedene
"""

import argparse
import sys
from pathlib import Path

from provjera.powerpoint.mir import (
    OZNAKA,
    predavanje_01,
    predavanje_02,
    predavanje_03,
    predavanje_04,
    predavanje_05,
    predavanje_06,
    predavanje_07,
    predavanje_08,
    predavanje_09,
    predavanje_10,
    predavanje_11,
    predavanje_12,
    predavanje_13,
    predavanje_14,
    predavanje_15,
    vjezba_1,
    vjezba_2,
    vjezba_3,
    vjezba_4,
    vjezba_5,
    vjezba_6,
)

# oznaka → (podmapa, naziv datoteke bez nastavka, izrada)
PREZENTACIJE = {
    "P01": ("predavanja", f"{OZNAKA}_P01_Uvod_u_izmjeru", predavanje_01.izradi),
    "P02": ("predavanja", f"{OZNAKA}_P02_Referentni_i_koordinatni_sustavi",
            predavanje_02.izradi),
    "P03": ("predavanja", f"{OZNAKA}_P03_Koordinatni_racun", predavanje_03.izradi),
    "P04": ("predavanja", f"{OZNAKA}_P04_Mjerenja_i_pogreske", predavanje_04.izradi),
    "P05": ("predavanja", f"{OZNAKA}_P05_Totalna_stanica", predavanje_05.izradi),
    "P06": ("predavanja", f"{OZNAKA}_P06_Mjerenje_kutova", predavanje_06.izradi),
    "P07": ("predavanja", f"{OZNAKA}_P07_Mjerenje_duljina", predavanje_07.izradi),
    "P08": ("predavanja", f"{OZNAKA}_P08_Geodetska_osnova", predavanje_08.izradi),
    "P09": ("predavanja", f"{OZNAKA}_P09_Poligonometrija", predavanje_09.izradi),
    "P10": ("predavanja", f"{OZNAKA}_P10_Geometrijski_nivelman", predavanje_10.izradi),
    "P11": ("predavanja", f"{OZNAKA}_P11_Trigonometrijski_nivelman", predavanje_11.izradi),
    "P12": ("predavanja", f"{OZNAKA}_P12_Izmjera_detalja", predavanje_12.izradi),
    "P13": ("predavanja", f"{OZNAKA}_P13_GNSS_izmjera", predavanje_13.izradi),
    "P14": ("predavanja", f"{OZNAKA}_P14_Nove_tehnologije", predavanje_14.izradi),
    "P15": ("predavanja", f"{OZNAKA}_P15_Propisi_i_norme", predavanje_15.izradi),
    "V1": ("vjezbe", f"{OZNAKA}_Vjezba_1_auditorne_vjezbe", vjezba_1.izradi),
    "V2": ("vjezbe", f"{OZNAKA}_Vjezba_2_auditorne_vjezbe", vjezba_2.izradi),
    "V3": ("vjezbe", f"{OZNAKA}_Vjezba_3_auditorne_vjezbe", vjezba_3.izradi),
    "V4": ("vjezbe", f"{OZNAKA}_Vjezba_4_auditorne_vjezbe", vjezba_4.izradi),
    "V5": ("vjezbe", f"{OZNAKA}_Vjezba_5_auditorne_vjezbe", vjezba_5.izradi),
    "V6": ("vjezbe", f"{OZNAKA}_Vjezba_6_auditorne_vjezbe", vjezba_6.izradi),
}


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(prog="python -m provjera.powerpoint.mir", description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("izlaz", type=Path, help="izlazna mapa (podmape predavanja/ i vjezbe/)")
    parser.add_argument("oznake", nargs="*",
                        help=f"oznake prezentacija: {', '.join(PREZENTACIJE)} (zadano: sve)")
    args = parser.parse_args(argv)
    if nepoznate := set(args.oznake) - set(PREZENTACIJE):
        parser.error(f"nepoznate oznake: {', '.join(sorted(nepoznate))}")
    for oznaka in args.oznake or PREZENTACIJE:
        podmapa, naziv, izradi = PREZENTACIJE[oznaka]
        putanja = args.izlaz / podmapa / f"{naziv}.pptx"
        putanja.parent.mkdir(parents=True, exist_ok=True)
        putanja.write_bytes(izradi())
        print(putanja)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Referentna rješenja obrazaca: formule koje nastavnik može upisati u predložak.

Služe za provjeru predloška i provjere (rješenje mora proći sve provjere) i kao
nastavnikov primjer. Pomoćni izračuni su u stupcima N–R (slobodno područje).
"""


def _dms(redak: int, stupac0: str, sekunde: str, predznak: str | None = None) -> dict[str, str]:
    """Formule °, ′, ″ iz ćelije s ukupnim (nenegativnim) brojem sekundi."""
    s = ord(stupac0)
    formule = {
        f"{chr(s)}{redak}": f"=INT({sekunde}/3600)",
        f"{chr(s + 1)}{redak}": f"=INT(MOD({sekunde},3600)/60)",
        f"{chr(s + 2)}{redak}": f"=MOD({sekunde},60)",
    }
    if predznak:
        formule[predznak[0]] = predznak[1]
    return formule


def _sinus() -> dict[str, str]:
    f = {
        "M8": "α dec.", "M9": "β dec.", "M10": "γ dec.", "M11": "Σ dec.",
        "N7": "mjereno (°)", "O7": "izjednačeno (°)", "P7": "Σ″ mjereno", "Q7": "Σ″ izjednačeno",
        "R7": "popravak (″)",
    }
    # Popravci u cijelim sekundama: prva dva kuta ROUND(f/3), treći ostatak do f.
    f["R8"] = "=ROUND($E$12/3,0)"
    f["R9"] = "=ROUND($E$12/3,0)"
    f["R10"] = "=$E$12-R8-R9"
    for r, (st, mi, se) in zip((8, 9, 10), (("C8", "D8", "E8"), ("C9", "D9", "E9"), ("C10", "D10", "E10"))):
        f[f"N{r}"] = f"={st}+{mi}/60+{se}/3600"
        f[f"O{r}"] = f"=N{r}+R{r}/3600"
        f[f"Q{r}"] = f"=ROUND(O{r}*3600,2)"
        f.update(_dms(r, "F", f"Q{r}"))
        f[f"I{r}"] = f"=SIN(RADIANS(O{r}))"
    f["N11"] = "=SUM(N8:N10)"
    f["O11"] = "=SUM(O8:O10)"
    f["P11"] = "=ROUND(N11*3600,2)"
    f["Q11"] = "=ROUND(O11*3600,2)"
    f.update(_dms(11, "C", "P11"))
    f.update(_dms(11, "F", "Q11"))
    f["E12"] = "=(180-N11)*3600"
    f["E13"] = "=E12/3"
    f["I12"] = "=K8/I8"
    f["K9"] = "=I12*I9"
    f["K10"] = "=I12*I10"
    f["J12"] = "=K9*COS(RADIANS(O10))"
    f["J13"] = "=K10*COS(RADIANS(O9))"
    f["K13"] = "=J12+J13"
    return f


def _kosinus() -> dict[str, str]:
    f = {"M8": "α dec.", "M9": "β dec.", "M10": "γ dec.", "M11": "Σ dec.", "N7": "°", "O7": "″ ukupno"}
    f["N8"] = "=C8+D8/60+E8/3600"
    f["J8"] = "=G8^2"
    f["J9"] = "=G9^2"
    f["J10"] = "=COS(RADIANS(N8))"
    f["J11"] = "=2*G8*G9*J10"
    f["J12"] = "=J8+J9-J11"
    f["J13"] = "=SQRT(J12)"
    f["J14"] = "=(J12+J9-J8)/(2*J13*G9)"
    f["J15"] = "=(J12+J8-J9)/(2*J13*G8)"
    f["N9"] = "=DEGREES(ACOS(J14))"
    f["N10"] = "=DEGREES(ACOS(J15))"
    f["N11"] = "=N8+N9+N10"
    for r in (9, 10, 11):
        f[f"O{r}"] = f"=ROUND(N{r}*3600,2)"
        f.update(_dms(r, "C", f"O{r}"))
    f["G13"] = "=G8/SIN(RADIANS(N9))*SIN(RADIANS(N8))"
    f["G14"] = "=G9/SIN(RADIANS(N10))*SIN(RADIANS(N8))"
    return f


def _tangens() -> dict[str, str]:
    f = {
        "M8": "α dec.", "M9": "β dec.", "M10": "γ dec.", "M11": "Σ dec.",
        "M12": "(β+γ)/2 dec.", "M13": "(β−γ)/2 dec.", "N7": "°", "O7": "|″| ukupno",
    }
    f["N8"] = "=D8+E8/60+F8/3600"
    f["K8"] = "=N8/2"
    f["K9"] = "=1/TAN(RADIANS(K8))"
    f["K10"] = "=H8-H9"
    f["K11"] = "=H8+H9"
    f["K12"] = "=K10/K11"
    f["K13"] = "=DEGREES(ATAN(K12*K9))"
    f["N12"] = "=90-K8"
    f["N13"] = "=K13"
    f["N9"] = "=N12+N13"
    f["N10"] = "=N12-N13"
    f["N11"] = "=N8+N9+N10"
    for r in (9, 10, 11, 12, 13):
        f[f"O{r}"] = f"=ROUND(ABS(N{r})*3600,2)"
        predznak = ("C13", '=IF(N13<0,"-","+")') if r == 13 else None
        f.update(_dms(r, "D", f"O{r}", predznak))
    f["H10"] = "=SQRT(H8^2+H9^2-2*H8*H9*COS(RADIANS(N8)))"
    f["H13"] = "=H8/SIN(RADIANS(N9))*SIN(RADIANS(N8))"
    return f


def _smjerni() -> dict[str, str]:
    f = {"N7": "ν (°)", "O7": "ν (″ ukupno)"}
    for r in (9, 10, 11, 12):
        f[f"E{r}"] = f"=C{r}-$C$8"
        f[f"F{r}"] = f"=D{r}-$D$8"
        f[f"G{r}"] = (f"=IF(AND(E{r}>=0,F{r}>0),1,IF(AND(E{r}>0,F{r}<=0),2,"
                      f"IF(AND(E{r}<=0,F{r}<0),3,4)))")
        f[f"N{r}"] = f"=MOD(DEGREES(ATAN2(F{r},E{r})),360)"
        f[f"O{r}"] = f"=ROUND(N{r}*3600,2)"
        f.update(_dms(r, "H", f"O{r}"))
        f[f"K{r}"] = f"=SQRT(E{r}^2+F{r}^2)"
    f["N14"] = "=MOD(N9+180,360)"
    f["O14"] = "=ROUND(N14*3600,2)"
    f.update(_dms(14, "H", "O14"))
    return f


def _polarno() -> dict[str, str]:
    f = {"M7": "r (°)", "N7": "ν (°)", "O7": "ν (″ ukupno)"}
    f["N9"] = "=MOD(DEGREES(ATAN2(D9-D8,C9-C8)),360)"
    f["M9"] = "=E9+F9/60+G9/3600"
    f["N10"] = "=MOD(N9-M9,360)"
    for r in (9, 10):
        f[f"O{r}"] = f"=ROUND(N{r}*3600,2)"
        f.update(_dms(r, "I", f"O{r}"))
    for r in (11, 12, 13):
        f[f"M{r}"] = f"=E{r}+F{r}/60+G{r}/3600"
        f[f"N{r}"] = f"=MOD(M{r}+$N$10,360)"
        f[f"O{r}"] = f"=ROUND(N{r}*3600,2)"
        f.update(_dms(r, "I", f"O{r}"))
        f[f"C{r}"] = f"=$C$8+H{r}*SIN(RADIANS(N{r}))"
        f[f"D{r}"] = f"=$D$8+H{r}*COS(RADIANS(N{r}))"
    return f


def _girus() -> dict[str, str]:
    f = {"M7": "I (°)", "N7": "II (°)", "O7": "sredina (°)", "P7": "reducirano (°)",
         "Q7": "red. (″ ukupno)"}
    for g in (1, 2):
        prvi = 8 + (g - 1) * 5
        for k in range(4):
            r = prvi + k
            f[f"M{r}"] = f"=C{r}+D{r}/60+E{r}/3600"
            f[f"N{r}"] = f"=F{r}+G{r}/60+H{r}/3600"
            f[f"I{r}"] = f"=ROUND(IF(N{r}>M{r},N{r}-M{r}-180,N{r}-M{r}+180)*3600,2)"
            f[f"O{r}"] = f"=MOD(M{r}+I{r}/7200,360)"
            f[f"P{r}"] = f"=MOD(O{r}-O${prvi},360)"
            f[f"Q{r}"] = f"=ROUND(P{r}*3600,2)"
            f.update(_dms(r, "J", f"Q{r}"))
    for k in range(4):
        r = 19 + k
        f[f"P{r}"] = f"=(P{8 + k}+P{13 + k})/2"
        f[f"Q{r}"] = f"=ROUND(P{r}*3600,2)"
        f.update(_dms(r, "J", f"Q{r}"))
    return f


def _zenit() -> dict[str, str]:
    f = {"M7": "KL (°)", "N7": "KD (°)", "O7": "z (°)", "P7": "z (″ ukupno)"}
    for r in (8, 9, 10, 11):
        f[f"M{r}"] = f"=C{r}+D{r}/60+E{r}/3600"
        f[f"N{r}"] = f"=F{r}+G{r}/60+H{r}/3600"
        f[f"I{r}"] = f"=ROUND((M{r}+N{r}-360)/2*3600,2)"
        f[f"O{r}"] = f"=(M{r}-N{r}+360)/2"
        f[f"P{r}"] = f"=ROUND(O{r}*3600,2)"
        f.update(_dms(r, "J", f"P{r}"))
    return f


def _poligon() -> dict[str, str]:
    f = {"R7": "β (°)", "S7": "ν (°)", "T7": "ν (″ ukupno)"}
    f["S8"] = "=MOD(DEGREES(ATAN2(P9-P8,O9-O8)),360)"
    f["S14"] = "=MOD(DEGREES(ATAN2(P14-P13,O14-O13)),360)"
    for r in range(9, 14):
        f[f"R{r}"] = f"=C{r}+D{r}/60+E{r}/3600"
        f[f"F{r}"] = "=$F$16/5"
        f[f"S{r}"] = f"=MOD(S{r - 1}+R{r}+F{r}/3600-180,360)"
    f["F16"] = "=(MOD(S14-(S8+SUM(R9:R13)-5*180)+180,360)-180)*3600"
    for r in range(8, 15):
        f[f"T{r}"] = f"=ROUND(S{r}*3600,3)"
        f.update(_dms(r, "G", f"T{r}"))
    for r in range(9, 13):
        f[f"K{r}"] = f"=J{r}*SIN(RADIANS(S{r}))"
        f[f"L{r}"] = f"=J{r}*COS(RADIANS(S{r}))"
        f[f"M{r}"] = f"=$K$16*J{r}/$J$16"
        f[f"N{r}"] = f"=$L$16*J{r}/$J$16"
    f["J16"] = "=SUM(J9:J12)"
    f["K16"] = "=(O13-O9)-SUM(K9:K12)"
    f["L16"] = "=(P13-P9)-SUM(L9:L12)"
    f["M16"] = "=SQRT(K16^2+L16^2)"
    for r in (10, 11, 12):
        f[f"O{r}"] = f"=O{r - 1}+K{r - 1}+M{r - 1}"
        f[f"P{r}"] = f"=P{r - 1}+L{r - 1}+N{r - 1}"
    return f


def _nivelman() -> dict[str, str]:
    f = {"P7": "L stajališta (m)"}
    for r in range(9, 15):
        f[f"I{r}"] = f"=E{r}-F{r}"
        f[f"J{r}"] = f"=G{r}-H{r}"
        f[f"K{r}"] = f"=I{r}-J{r}"
        f[f"L{r}"] = f"=(I{r}+J{r})/2"
        f[f"P{r}"] = f"=C{r}+D{r}"
        f[f"M{r}"] = f"=$M$17*P{r}/$D$17"
        f[f"N{r}"] = f"=N{r - 1}+(L{r}+M{r})/1000"
    f["D17"] = "=SUM(P9:P14)"
    f["L17"] = "=SUM(L9:L14)"
    f["M17"] = "=(N15-N8)*1000-L17"
    return f


def _tahimetrija() -> dict[str, str]:
    f = {"Q7": "r (°)", "R7": "z (°)", "S7": "ν (°)", "T7": "z_or (″)"}
    f["S9"] = "=MOD(DEGREES(ATAN2(N9-N8,M9-M8)),360)"
    f["Q9"] = "=C9+D9/60+E9/3600"
    f["S10"] = "=MOD(S9-Q9,360)"
    f["T10"] = "=ROUND(S10*3600,3)"
    f.update(_dms(10, "C", "T10"))
    for k, r in enumerate(range(12, 18)):
        f[f"Q{r}"] = f"=C{r}+D{r}/60+E{r}/3600"
        f[f"R{r}"] = f"=F{r}+G{r}/60+H{r}/3600"
        f[f"S{r}"] = f"=MOD(Q{r}+$S$10,360)"
        f[f"K{r}"] = f"=I{r}*SIN(RADIANS(R{r}))"
        f[f"L{r}"] = f"=I{r}*COS(RADIANS(R{r}))+$J$8-J{r}"
        f[f"M{r}"] = f"=$M$8+K{r}*SIN(RADIANS(S{r}))"
        f[f"N{r}"] = f"=$N$8+K{r}*COS(RADIANS(S{r}))"
        f[f"O{r}"] = f"=$O$8+L{r}"
        p = 21 + k
        f[f"C{p}"] = f"=ROUND(M{r},2)"
        f[f"D{p}"] = f"=ROUND(N{r},2)"
        f[f"E{p}"] = f"=ROUND(O{r},2)"
    return f


RJESENJA = {"sinus": _sinus, "kosinus": _kosinus, "tangens": _tangens, "smjerni": _smjerni,
            "polarno": _polarno, "girus": _girus, "zenit": _zenit, "poligon": _poligon,
            "nivelman": _nivelman, "tahimetrija": _tahimetrija}

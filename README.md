# Provjera Word i Excel vježbi

Alat za provjeru vježbi kolegija *Osnove geoinformatike*: tehničko oblikovanje Word
zadaća i formule u Excel trigonometrijskim obrascima.

- `apps/student.py`: javna web provjera za studente (Streamlit Community Cloud). Jedan link, a u izborniku su Word, Excel i PowerPoint vježbe (`profili/word/`, `profili/excel/`, `profili/powerpoint/`).
- `apps/nastavnik.py`: lokalna aplikacija za nastavnika (priprema Word vježbe, batch provjera; skupna provjera Excel i PowerPoint vježbi).
- `python -m provjera.excel`: izrada Excel predložaka i provjera predaja (naredbeni redak).
- `python -m provjera.powerpoint`: PowerPoint predložak vježbe 3, prezentacija auditornih vježbi i provjera predaja.

## Struktura

| Mapa | Sadržaj |
|---|---|
| `provjera/zajednicko/` | naziv datoteke, sigurni ulaz (.docx i .xlsx), status provjere |
| `provjera/word/jezgra/`, `provjera/word/adapteri/` | provjera Word zadaća |
| `provjera/excel/jezgra/` | čitač .xlsx, izračun formula, tipovi zadataka, provjera |
| `provjera/excel/adapteri/` | izrada predloška (openpyxl), skupna provjera i zbirni izvještaj |
| `provjera/powerpoint/jezgra/` | čitač .pptx (bez python-pptx), obilježja predloška, profil, provjera |
| `provjera/powerpoint/adapteri/` | izrada predloška i auditornih vježbi (python-pptx), skupna provjera i zbirni izvještaj |
| `profili/word/`, `profili/excel/`, `profili/powerpoint/` | profili vježbi (TOML) |
| `tests/word/`, `tests/excel/`, `tests/powerpoint/`, `tests/zajednicko/` | testovi; `tests/test_arhitektura.py` čuva granice paketa |

## Pokretanje

Potreban je [uv](https://docs.astral.sh/uv/). Ovisnosti se nalaze samo u `pyproject.toml` i `uv.lock`.

```bash
uv sync                                   # instalira Python 3.12 okolinu i paket provjera
uv run pytest                             # obavezno prije svakog pusha
uv run streamlit run apps/student.py      # studentska stranica
uv run streamlit run apps/nastavnik.py    # nastavnička stranica (samo lokalno)
```

Aplikacije se pokreću iz korijena repozitorija kako bi se učitao `.streamlit/config.toml`.

## Excel vježbe (trigonometrijski obrasci)

Tipovi zadataka: `sinus` (obrazac 13), `kosinus` (obrazac 14 – cos) i `tangens` (obrazac 14 – tan).
Profil (`profili/excel/vjezba_2.toml`) određuje koji su zadaci u vježbi (svaki je zaseban list),
sjeme osobnih podataka i sufiks naziva datoteke. Profil određuje i:

- `raspodjela`: `"svi"` (svaki student rješava sve zadatke), `"redom"` (sinus, kosinus, tangens naizmjence po redoslijedu ISVU popisa) ili `"nasumicno"` (jedan zadatak prema JMBAG-u). Osobni predložak tada ima samo list dodijeljenog zadatka, a zadatak je upisan i u svojstva datoteke.
- `korak_mjerenja`: točnost mjerenih kutova u sekundama, npr. 10. Kod sinusova poučka student odstupanje fβ raspoređuje na izjednačene kutove u cijelim sekundama. Provjera traži da svaki popravak bude ⌊fβ/3⌋ ili ⌈fβ/3⌉ i da je zbroj izjednačenih kutova točno 180°.

```bash
# prazan predložak (student sam upisuje podatke)
uv run python -m provjera.excel predlozak profili/excel/vjezba_2.toml izlaz/
# osobni predložak za svakog studenta iz ISVU izvoza: vlastiti, zaključani ulazni podaci
uv run python -m provjera.excel predlozak profili/excel/vjezba_2.toml izlaz/ --popis isvu.xlsx
# predložak s referentnim formulama (nastavnikovo rješenje)
uv run python -m provjera.excel predlozak profili/excel/vjezba_2.toml izlaz/ --rjesenje
# provjera mape predaja sa zbirnim izvještajem
uv run python -m provjera.excel provjeri profili/excel/vjezba_2.toml predaje/ --popis isvu.xlsx --izvjestaj zbirno.xlsx
```

Za svaku žutu ćeliju obrasca provjera utvrđuje: (1) je li upisana formula, a ne broj,
(2) je li vrijednost točna za ulazne podatke u datoteci i (3) vrijedi li formula općenito:
formule studenta ponovno se izračunavaju s nekoliko drugih skupova ulaznih podataka
(i b > c i b < c, zatvaranje kutova obaju predznaka) i moraju i tada dati točan rezultat.
Uz osobne predloške provjera uspoređuje ulazne podatke s izdanima, otkriva predložak
izdan drugom studentu i u zbirnom izvještaju navodi parove predaja sa sličnim formulama.

Listovi su zaštićeni lozinkom: zaglavlje (retci 1–4, ime i JMBAG) i ulazni podaci su
zaključani, a struktura radne knjige (dodavanje, brisanje i preimenovanje listova) je
zaštićena. Lozinka se zadaje s `--lozinka`; bez nje naredba generira slučajnu i zapisuje
je u izlaznu mapu (`LOZINKA_ZASTITE.txt`). Provjera lozinku ne treba, a promijenjen
JMBAG u zaglavlju lista prijavljuje kao grešku.

## PowerPoint vježba (prezentacija o sebi)

Predložak i prezentacija auditornih vježbi izrađuju se u omjeru 16:9 i 4:3 (bez `--omjer` obje inačice):

```bash
uv run python -m provjera.powerpoint predlozak izlaz/   # GiG_OG_Vjezba_3_predlozak_16x9.pptx i _4x3.pptx
uv run python -m provjera.powerpoint auditorne izlaz/   # GiG_OG_Vjezba_3_auditorne_vjezbe_16x9.pptx i _4x3.pptx
```

Provjera predaja (pragovi su u `profili/powerpoint/vjezba_3.toml`):

```bash
uv run python -m provjera.powerpoint provjeri profili/powerpoint/vjezba_3.toml predaja.pptx
uv run python -m provjera.powerpoint provjeri profili/powerpoint/vjezba_3.toml predaje/     --popis isvu.xlsx --izvjestaj zbirno.xlsx
```

Stavke su **obavezne** (naziv, predložak i veličina slajda, rasporedi, naslovni slajd s
imenom i prezimenom, završni sa zahvalom, 4–6 slajdova s naslovima, bez praznih mjesta,
najviše 6 natuknica i 40 riječi po slajdu, tekst od 18 pt, 2 različite neizobličene
fotografije, animacija, broj slajda) ili **preporuke** koje ne ruše provjeru (bilješke,
zamjenski tekst, slike unutar slajda, isti prijelazi, najviše 5 animacija po slajdu,
bez broja na naslovnom, fontovi predloška, skriveni slajdovi). Uvježbano trajanje
provjerava se tek uz `trajanje = "upozorenje"` ili `"obavezno"`. Uz `--popis` se ime na
naslovnom slajdu uspoređuje s ISVU popisom, a list „Iste fotografije“ zbirnog izvještaja
navodi predaje s istim datotekama fotografija. Prezentacija smije imati do 40 MB.

Predložak ima temu "GiG OG" (crvena logotipa, tamnoplava, Calibri) i sedam rasporeda s hrvatskim
imenima (`Naslovni slajd` … `Završni slajd`), koji su ujedno otisak predloška za provjeru. Rasporeda
"Prazno" namjerno nema: student slajdove gradi iz rezerviranih mjesta. Studentima se daje jedna
inačica predloška preimenovana u `GiG_OG_Vjezba_3_predlozak.pptx`.

## Word vježba 4 (IrfanView – tehničko izvješće)

Svaki student obrađuje svoju fotografiju: dulja stranica je 3200 + 5 · (Rbr. − 1) piksela, a DPI se
bira iz popisa (nikad 72, 300 ni 600). Fotografije nastaju iz osam CC0 fotografija u
`provjera/word/jezgra/fotografije/` (izvori u `IZVORI.md`), uvijek jednako za isti Rbr. i sjeme
(`[fotografija] sjeme` u `profili/word/vjezba_4.toml`). U web provjeri student upiše Rbr., preuzme
fotografiju i provjeri izvješće; pravila `R-SLIKE` i `R-TABLICE` provjeravaju slike (broj, u retku,
izobličenje, opisi, dodijeljena fotografija) i tablice (opisi, vrijednosti prema fotografiji).

```bash
# predložak izvješća, zadaća s tablicom zadataka, ispunjeni primjer, fotografije i Excel tablica zadataka
uv run python -m provjera.word vjezba-4 izlaz/ --popis isvu.xlsx
uv run python -m provjera.powerpoint auditorne-irfanview izlaz/ --omjer 16:9
```


Stvarni podaci (ISVU izvozi, studentski radovi, mapa `samples/`) nikad ne ulaze u repozitorij. To osigurava `.gitignore`, a provjerava test `tests/test_arhitektura.py`. U `tests/` smiju biti samo sintetski podaci.

## Deploy na Streamlit Community Cloud

1. Na GitHubu napravi repozitorij i poveži ga lokalno: `git remote add origin <URL>`.
2. Pokreni `uv run pytest` i provjeri da `git status` ne prikazuje ništa iz `samples/`.
3. Napravi prvi commit i pošalji ga: `git push -u origin main`.
4. Na [share.streamlit.io](https://share.streamlit.io) odaberi *Create app*, zatim repozitorij, granu `main` i datoteku `apps/student.py`.
5. U *Advanced settings* odaberi **Python 3.12**. Verzija se kasnije ne može promijeniti bez brisanja i ponovnog deploya.
6. Pokreni deploy. Cloud instalira ovisnosti iz `uv.lock`.

Aplikacija se uspava nakon 12 sati bez prometa, pa je otvori na dan roka predaje.

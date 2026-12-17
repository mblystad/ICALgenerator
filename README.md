# ICALgenerator

Lag en kalenderfil (`.ics`) fra en lokal Excel-timeplan (`.xlsx`). Appen sender ikke
timeplanen til en nettjeneste.

## Kom i gang

Med Python 3.12 (testet versjon):

```sh
python -m venv .venv
# macOS/Linux: source .venv/bin/activate
# Windows PowerShell: .\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python main.py "timeplan.xlsx"
```

Kommandoen skriver `timeplan.ics` ved siden av Excel-filen, eller til stien du
angir med `--output`. Importer filen i kalenderprogrammet ditt.

For filvelgeren, kjør `python main.py` uten argumenter. Det krever et grafisk
skrivebord og Tk (vanligvis inkludert med Python på Windows og macOS; på
Debian/Ubuntu kan det installeres med pakken `python3-tk`).

## Excel-format

Bruk første ark med kolonneoverskrifter i rad 1, for eksempel:

| Dato | Tid | Emne | Tittel | Timer | Rom | Beskjed til studenter |
| --- | --- | --- | --- | --- | --- | --- |
| 14.09.2026 | 09:15–10:45 | FIKT101 | Introduksjon | 1,5 | A101 | Ta med notater |

`Dato`, `Tid`, `Emne` og `Tittel` er påkrevde overskrifter. Oppgi dato som
`DD.MM.ÅÅÅÅ` eller Excel-dato, og klokkeslett som `TT:MM`, Excel-klokkeslett
eller starten på et tidsintervall. Varighet styres av den valgfrie kolonnen
`Timer` (30 minutter som standard); bare starttiden brukes fra intervallet.
Alle tider tolkes i `Europe/Oslo`. `Rom` og `Beskjed til studenter` er valgfrie.
Ugyldige rader rapporteres og hoppes over.

Kjør testene med `python -m unittest discover -s tests -v`.

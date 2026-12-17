"""Konverter en Excel-timeplan til en kalenderfil."""

import argparse
from datetime import datetime, time, timedelta, timezone
from pathlib import Path
from uuid import NAMESPACE_URL, uuid5
from zoneinfo import ZoneInfo

import pandas as pd
from icalendar import Calendar, Event


REQUIRED_COLUMNS = {"Dato", "Tid", "Emne", "Tittel"}
LOCAL_TIMEZONE = ZoneInfo("Europe/Oslo")


def text_cell(value):
    """Gjør en Excel-celle om til tekst uten å skrive ut tomverdier."""
    return "" if pd.isna(value) else str(value).strip()


def parse_start(date_value, time_value):
    """Les norske tekstdatoer eller Excel-datoer og klokkeslett."""
    if pd.isna(date_value) or pd.isna(time_value):
        raise ValueError("Mangler dato eller klokkeslett.")
    if isinstance(date_value, str):
        date_value = pd.to_datetime(date_value.strip(), format="%d.%m.%Y")
    if not isinstance(time_value, time):
        start = str(time_value).replace("–", "-").replace("—", "-").split("-")[0].strip()
        try:
            time_value = time.fromisoformat(start)
        except ValueError:
            time_value = datetime.strptime(start, "%H:%M").time()
    return datetime.combine(date_value.date(), time_value, tzinfo=LOCAL_TIMEZONE)


def generate_ical(source, output=None):
    """Skriv kalender til fil. Returner filstien, antall hendelser og radfeil."""
    source = Path(source)
    output = Path(output) if output is not None else source.with_suffix(".ics")
    if source.resolve() == output.resolve():
        raise ValueError("Excel-filen og kalenderfilen kan ikke ha samme sti.")
    df = pd.read_excel(source)
    missing = REQUIRED_COLUMNS - set(df.columns)
    if missing:
        raise ValueError(f"Mangler kolonner: {', '.join(sorted(missing))}")

    calendar = Calendar()
    calendar.add("prodid", "-//ICALgenerator//Excel-timeplan//NO")
    calendar.add("version", "2.0")
    calendar.add("calscale", "GREGORIAN")
    skipped = []
    count = 0
    generated_at = datetime.now(timezone.utc)
    for row_number, (_, row) in enumerate(df.iterrows(), start=2):
        try:
            start = parse_start(row["Dato"], row["Tid"]).astimezone(timezone.utc)
            summary = " - ".join(
                value for value in (text_cell(row["Emne"]), text_cell(row["Tittel"])) if value
            )
            if not summary:
                raise ValueError("Mangler emne og tittel.")
            hours = text_cell(row.get("Timer"))
            length = float(hours.replace(",", ".")) if hours else 0
            duration = timedelta(hours=length) if length > 0 else timedelta(minutes=30)
        except (AttributeError, TypeError, ValueError, OverflowError) as exc:
            skipped.append(f"Rad {row_number}: {exc}")
            continue

        event = Event()
        uid = uuid5(NAMESPACE_URL, f"ICALgenerator/{source.name}/{row_number}/{start}/{summary}")
        event.add("uid", f"{uid}@icalgenerator")
        event.add("dtstamp", generated_at)
        event.add("summary", summary)
        event.add("dtstart", start)
        event.add("dtend", start + duration)
        location = text_cell(row.get("Rom"))
        if location:
            event.add("location", location)
        message = text_cell(row.get("Beskjed til studenter"))
        if message:
            event.add("description", f"Beskjed til studenter: {message}")
        calendar.add_component(event)
        count += 1

    if not count:
        detail = f" Første feil: {skipped[0]}" if skipped else ""
        raise ValueError(f"Fant ingen gyldige hendelser.{detail}")

    output.write_bytes(calendar.to_ical())
    return output, count, skipped


def open_window():
    """Åpne filvelgeren. Kommandolinjen trenger ikke Tk."""
    import tkinter as tk
    from tkinter import filedialog, messagebox

    window = tk.Tk()
    window.title("iCal Generator")
    window.configure(bg="#b7c6cc")
    selected_file = tk.StringVar()

    def browse():
        path = filedialog.askopenfilename(filetypes=[("Excel-filer", "*.xlsx")])
        if path:
            selected_file.set(path)

    def convert():
        if not selected_file.get().strip():
            messagebox.showerror("Feil", "Velg en Excel-fil først.")
            return
        try:
            source = Path(selected_file.get().strip())
            output = filedialog.asksaveasfilename(
                initialdir=source.parent,
                initialfile=source.with_suffix(".ics").name,
                defaultextension=".ics",
                filetypes=[("Kalenderfil", "*.ics")],
            )
            if not output:
                return
            path, count, skipped = generate_ical(source, output)
        except Exception as exc:
            messagebox.showerror("Feil", str(exc))
            return

        messagebox.showinfo("Ferdig", f"Lagret {count} hendelser i:\n{path}")
        if skipped:
            log = tk.Toplevel(window)
            log.title("Utelatte rader")
            text = tk.Text(log, wrap="word", width=90, height=18)
            text.insert("end", "\n".join(skipped))
            text.configure(state="disabled")
            text.pack(fill="both", expand=True)

    tk.Label(window, text="Velg Excel-fil med timeplan:", bg="#b7c6cc").grid(
        row=0, column=0, padx=10, pady=10
    )
    tk.Entry(window, textvariable=selected_file, width=50).grid(
        row=0, column=1, padx=10, pady=10
    )
    tk.Button(window, text="Bla gjennom", command=browse).grid(row=0, column=2, padx=10)
    tk.Button(window, text="Lag iCal-fil", command=convert).grid(row=1, column=1, pady=10)
    window.mainloop()


def main():
    """Bruk vinduet uten argumenter eller konverter direkte fra terminalen."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("excel", nargs="?", help="Sti til .xlsx-fil (uten denne åpnes vinduet)")
    parser.add_argument("-o", "--output", help="Valgfri sti til .ics-filen")
    args = parser.parse_args()
    if not args.excel:
        if args.output:
            parser.error("--output krever en Excel-fil")
        open_window()
        return
    try:
        output, count, skipped = generate_ical(args.excel, args.output)
    except Exception as exc:
        parser.exit(1, f"Feil: {exc}\n")
    print(f"Lagret {count} hendelser i {output}")
    for line in skipped:
        print(line)


if __name__ == "__main__":
    main()

import argparse
import win32com.client
import sys

def lese_autokorrektur():
    word = win32com.client.Dispatch("Word.Application")
    autocorrect = word.AutoCorrect
    entries = autocorrect.Entries

    ergebnisse = []
    for i in range(1, entries.Count + 1):
        eintrag = entries.Item(i)
        ergebnisse.append((eintrag.Name, eintrag.Value))

    word.Quit()
    return ergebnisse

def speichere_autokorrektur(eintraege, dateipfad: str = 'autokorrektur_eintraege.txt'):

    with open(dateipfad, "w", encoding="utf-8") as f:
        for name, wert in eintraege:
            f.write(f"{name}\t{wert}\n")

def lade_eintraege_aus_datei(dateipfad: str = 'autokorrektur_eintraege.txt'):
    eintraege = []
    with open(dateipfad, "r", encoding="utf-8") as f:
        for zeile in f:
            zeile = zeile.strip()
            if not zeile or zeile.startswith("#"):
                continue  # Kommentar oder leere Zeile überspringen
            teile = zeile.split("\t", 1)
            if len(teile) == 2:
                eintraege.append((teile[0], teile[1]))
            else:
                print(f"Warnung: Zeile nicht im Format 'falsch<TAB>richtig': {zeile}", file=sys.stderr)
    return eintraege

def erweitere_autokorrektur(eintraege):
    word = win32com.client.Dispatch("Word.Application")
    autocorrect = word.AutoCorrect
    entries = autocorrect.Entries

    for name, wert in eintraege:
        try:
            existierender_eintrag = entries.Item(name)
            existierender_eintrag.Value = wert
            print(f"Eintrag geändert: {name} → {wert}")
        except Exception:
            autocorrect.Entries.Add(Name=name, Value=wert)
            print(f"Neuer Eintrag hinzugefügt: {name} → {wert}")

    word.Quit()

def main():
    parser = argparse.ArgumentParser(
        description="AutoKorrektur in Microsoft Word auslesen und ändern"
    )

    subparsers = parser.add_subparsers(dest="befehl", required=True)

    # Subparser für auslesen
    parser_auslesen = subparsers.add_parser("read", help="AutoKorrektur-Einträge auslesen")
    parser_auslesen.add_argument(
        "-r", "--read", type=str, default='autokorrektur_eintraege.txt',
        help="Datei zum Speichern der Einträge (Tab-getrennt)"
    )

    # Subparser für hinzufügen
    parser_hinzufuegen = subparsers.add_parser("add", help="AutoKorrektur-Einträge hinzufügen/ändern")
    parser_hinzufuegen.add_argument(
        "-a", "--add", type=str, required=True,
        help="Datei mit Einträgen (Tab-getrennt, Format: falsch[TAB]richtig)"
    )

    args = parser.parse_args()

    if args.befehl == "read":
        eintraege = lese_autokorrektur()
        for name, wert in eintraege:
            print(f"{name} → {wert}")

        if args.output:
            speichere_autokorrektur(eintraege, args.output)
            print(f"\nAutoKorrektur-Einträge in '{args.output}' gespeichert.")

    elif args.befehl == "add":
        neue_eintraege = lade_eintraege_aus_datei(args.input)
        if not neue_eintraege:
            print(f"Keine gültigen Einträge in Datei '{args.input}' gefunden.", file=sys.stderr)
            sys.exit(1)

        erweitere_autokorrektur(neue_eintraege)

if __name__ == "__main__":
    main()

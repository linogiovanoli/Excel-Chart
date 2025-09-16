import sqlite3
import os

LOG_FILE = r"c:\Users\chlgi\Downloads\ByVisionCutting_20250426223107_Auto\log\Ssc.log"

# Datenbanknamen
DB_0x0 = "ssc_0x0.sqlite"
DB_0x1 = "ssc_0x1.sqlite"
DB_0x2_second = "ssc_0x2_second.sqlite"

def parse_log_file(log_file):
    with open(log_file, "r", encoding="utf-8") as f:
        lines = f.readlines()

    sections = []
    current_section = None
    for line in lines:
        line = line.strip()
        if line.startswith("Address") or line.startswith("Adress"):
            # Neue Titelzeile, neuen Abschnitt beginnen
            if current_section:
                sections.append(current_section)
            current_section = {"header": line, "rows": []}
        elif line.startswith("0x0") or line.startswith("0x2"):
            if current_section:
                current_section["rows"].append(line)
    if current_section:
        sections.append(current_section)
    return sections

def save_to_sqlite(db_name, header, rows):
    # Spaltennamen aus Header extrahieren
    columns = [col.strip() for col in header.split(";")]
    conn = sqlite3.connect(db_name)
    c = conn.cursor()
    # Tabelle erstellen
    col_defs = ", ".join([f'"{col}" TEXT' for col in columns])
    c.execute(f"CREATE TABLE IF NOT EXISTS data ({col_defs})")
    # Daten einfügen
    for row in rows:
        values = [v.strip() for v in row.split(";")]
        c.execute(f"INSERT INTO data VALUES ({', '.join(['?' for _ in values])})", values)
    conn.commit()
    conn.close()

def main():
    sections = parse_log_file(LOG_FILE)
    # Abschnitt 0: Trenne 0x0 und 0x1
    sec0_rows_0x0 = [row for row in sections[0]["rows"] if row.startswith("0x0")]
    sec0_rows_0x1 = [row for row in sections[0]["rows"] if row.startswith("0x1")]
    # Abschnitt 1: nur 0x2
    sec1_rows_0x2 = [row for row in sections[1]["rows"] if row.startswith("0x2")]

    # Speichern
    save_to_sqlite(DB_0x0, sections[0]["header"], sec0_rows_0x0)
    save_to_sqlite(DB_0x1, sections[0]["header"], sec0_rows_0x1)
    save_to_sqlite(DB_0x2_second, sections[1]["header"], sec1_rows_0x2)
    print("Fertig! Datenbanken wurden erstellt:")
    print(DB_0x0, DB_0x1, DB_0x2_second)

if __name__ == "__main__":
    main()

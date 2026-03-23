# Brutto-Netto Teilzeit-Rechner

Berechnet Netto-Gehälter für verschiedene Teilzeit-Abstufungen (39h–20h) und gibt das Ergebnis als Excel-Datei aus.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Eigene Daten eintragen

Kopiere das Template und trage deine Werte ein:

```bash
cp rechner_template.py rechner.py
```

Öffne `rechner.py` und fülle den Konfigurationsblock oben aus:

### 1. Varianten (Pflichtfeld)

Trage mindestens eine Variante ein – jede Variante ist ein Tupel aus Bezeichnung und monatlichem Vollzeit-Brutto:

```python
VARIANTEN = [
    ("30 Tage Urlaub", 5000.00),
    ("36 Tage Urlaub", 4800.00),
]
```

### 2. Boni (Pflichtfeld)

Anzahl zusätzlicher Monatsgehälter pro Jahr. Beispiel: 1× fixes Weihnachtsgeld + max. 1,5× variabler Bonus = `2.5`. Ohne Boni auf `0` lassen.

```python
BONI_MONATE = 2.5
```

### 3. Persönliche Steuer-Konfiguration

| Parameter                  | Beschreibung                          | Beispiel  |
|---------------------------|---------------------------------------|-----------|
| `config.is_married`       | Ehegattensplitting                    | `False`   |
| `config.has_children`     | Kinder (beeinflusst Pflegeversicherung) | `True`  |
| `config.church_tax`       | Kirchensteuersatz (`0.0` = keine)     | `0.09`    |
| `config.extra_health_insurance` | KV-Zusatzbeitrag deiner Kasse   | `0.0269`  |

Den KV-Zusatzbeitrag findest du auf [krankenkassen.de](https://www.krankenkassen.de/gesetzliche-krankenkassen/krankenkasse-beitrag/).

### 4. Pflegeversicherung

`PV_AN_SATZ` anpassen je nach Kinderzahl:

| Kinder    | AN-Satz  |
|-----------|----------|
| Keine     | `0.023`  |
| 1 Kind    | `0.017`  |
| 2 Kinder  | `0.0155` |
| 3 Kinder  | `0.012`  |
| 4 Kinder  | `0.0095` |
| 5+ Kinder | `0.007`  |

### 5. Beitragsbemessungsgrenzen

Die Werte für 2026 sind voreingestellt. Bei Nutzung in einem anderen Jahr aktualisieren – z.B. über [lohn-info.de](https://www.lohn-info.de/sozialversicherungsbeitraege.html).

## Ausführen

```bash
python rechner.py
```

Erzeugt `gehalt_teilzeit_2026.xlsx` mit einem Block pro Variante (Spalten: Std., Brutto/mtl, Netto/mtl, Brutto/pa, Netto/pa, Brutto inkl. Boni/pa, Netto inkl. Boni/pa, Netto inkl. Boni/mtl).

## Genauigkeit

Steuerberechnung via [netto](https://github.com/0-k/netto) (offizielle BMF-Formeln). SV-Beiträge nach aktuellen Sätzen. Abweichungen zu Online-Rechnern ≤ 1,50 €/mtl möglich (Rundung Jahres- vs. Monatsberechnung).

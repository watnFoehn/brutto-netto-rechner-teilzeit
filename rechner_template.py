from netto import config
from netto.taxes_income import calc_income_tax
from netto.taxes_other import calc_soli
from netto.social_security import calc_deductible_social_security
from netto.main import calc_taxable_income
from openpyxl import Workbook
from openpyxl.styles import Font

# ============================================================
# HIER ANPASSEN: Varianten, Boni und persönliche Daten
# ============================================================

# Jede Variante: ("Bezeichnung", monatliches Vollzeit-Brutto in €)
VARIANTEN = [
    # ("30 Tage Urlaub", 5000.00),
    # ("36 Tage Urlaub", 4800.00),
]

VOLLZEIT_STD = 39                          # Vollzeit-Stunden pro Woche
STD_RANGE = range(VOLLZEIT_STD, 19, -1)    # Berechnung von 39h bis 20h
BONI_MONATE = 0                            # Zusätzliche Monatsgehälter/Jahr (z.B. 2.5 für 1× fix + 1.5× variabel)

# Beitragsbemessungsgrenzen 2026 (jährlich)
BBG_KV_PA = 69750.00    # Kranken-/Pflegeversicherung
BBG_RV_PA = 101400.00   # Renten-/Arbeitslosenversicherung

# Persönliche Steuer-Konfiguration
config.year = 2026
config.is_married = False          # True = Ehegattensplitting
config.has_children = True         # Beeinflusst Pflegeversicherung
config.church_tax = 0.0            # 0.08 (Bayern/BaWü) oder 0.09 (Rest), 0.0 = keine
config.extra_health_insurance = 0.0269   # KV-Zusatzbeitrag deiner Kasse

# Pflegeversicherung AN-Satz – anpassen je nach Kinderzahl:
# Keine: 0.023 | 1: 0.017 | 2: 0.0155 | 3: 0.012 | 4: 0.0095 | 5+: 0.007
PV_AN_SATZ = 0.0155

# ============================================================


def calc_sv_pa(brutto_pa):
    basis_kv = min(brutto_pa, BBG_KV_PA)
    basis_rv = min(brutto_pa, BBG_RV_PA)
    return basis_rv * 0.093 + basis_rv * 0.013 + basis_kv * (0.073 + config.extra_health_insurance / 2) + basis_kv * PV_AN_SATZ


def calc_lst_pa(brutto_pa):
    deductible = calc_deductible_social_security(brutto_pa)
    taxable = calc_taxable_income(brutto_pa, deductible)
    est = calc_income_tax(taxable)
    return est + calc_soli(est)


def calc_netto_pa(brutto_pa):
    return brutto_pa - calc_sv_pa(brutto_pa) - calc_lst_pa(brutto_pa)


assert len(VARIANTEN) > 0, "Bitte mindestens eine Variante in VARIANTEN eintragen!"
assert BONI_MONATE >= 0, "BONI_MONATE darf nicht negativ sein!"

HEADERS = [
    "Std.",
    "Brutto/mtl", "Netto/mtl", "Brutto/pa", "Netto/pa",
    "Brutto inkl. Boni/pa", "Netto inkl. Boni/pa", "Netto inkl. Boni/mtl",
]
EUR = '#,##0.00 €'
wb = Workbook()
ws = wb.active
ws.title = "Teilzeit 2026"

for vi, (label, vollzeit_brutto) in enumerate(VARIANTEN):
    c0 = vi * (len(HEADERS) + 1) + 1

    ws.cell(1, c0, f"{label} ({vollzeit_brutto:.0f} €)").font = Font(bold=True)
    for ci, h in enumerate(HEADERS):
        ws.cell(2, c0 + ci, h).font = Font(bold=True)

    for ri, std in enumerate(STD_RANGE):
        brutto_mtl = vollzeit_brutto * std / VOLLZEIT_STD

        brutto_pa = brutto_mtl * 12
        netto_pa = calc_netto_pa(brutto_pa)

        brutto_boni_pa = brutto_mtl * (12 + BONI_MONATE)
        netto_boni_pa = calc_netto_pa(brutto_boni_pa)

        vals = [
            std,
            brutto_mtl, netto_pa / 12, brutto_pa, netto_pa,
            brutto_boni_pa, netto_boni_pa, netto_boni_pa / 12,
        ]

        for ci, v in enumerate(vals):
            cell = ws.cell(3 + ri, c0 + ci, round(v, 2) if ci > 0 else v)
            if ci > 0:
                cell.number_format = EUR

    for ci in range(len(HEADERS)):
        ws.column_dimensions[ws.cell(2, c0 + ci).column_letter].width = 20

out = "gehalt_teilzeit_2026.xlsx"
wb.save(out)
print(f"Gespeichert: {out}")

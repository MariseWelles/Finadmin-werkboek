# FinAdmin masterwerkboek

Geconsolideerd financiëel overzicht voor de NL2120-werkstroom, gebouwd op de maandelijkse
MyProjects-exports (project 5200048295 e.v.). Dit vervangt de Power Query-aanpak: alle
parsing gebeurt in de VBA-macro `VernieuwAlles`, die exact dezelfde logica volgt en is
gevalideerd op de controlegetallen van 2026-12.

## Bestanden

| Bestand | Doel |
|---|---|
| `FinAdmin_2026-12.xlsx` | Het werkboek met alle data van 2026-12, mappingtabellen en overzichten |
| `VernieuwAlles.bas` | VBA-module voor het maandelijks verversen uit de exportmappen |

## Bladen

- **Handleiding** — korte uitleg + controlegetallen
- **Mapping** — vul hier Werkstroom en Landschapsteam in (gele cellen): kolom C/D per project, kolom I per activiteit
- **Overzicht PL** — per project/werkstroom: uren + EUR per activiteit (volgt TblMappingProject)
- **Overzicht Trekker** — per landschapsteam: gerealiseerde uren + materieel/opbrengst/neutraal-bedragen (volgt TblMappingActiviteit)
- **ActiviteitenBedragen** — uren + EUR per activiteit × functiecategorie (blok FUNCTIONCAT)
- **ActiviteitenUrenTeam** — uren per medewerker × team (blok PER EMPLOYEE / TEAM)
- **ProjectBudget** — budget/gerealiseerd/restant per kostensoort (FINANCIAL SUMMARY)
- **ProjectBudgetKostensoort** — detailtypes onder Materieel en Personeel (MATERIAL SUMMARY)
- **Realisatie** — alle transacties uit Realization Details (Excel Expo

## Eénmalige installatie

1. Download `FinAdmin_2026-12.xlsx` en zet hem **naast** je map `FinAdmin\` (zelfde niveau).
2. Open het bestand in Excel en kies **File > Save As > Excel Macro-Enabled Workbook (.xlsm)**.
3. `Alt+F11` → File > Import File… → kies `VernieuwAlles.bas`.
4. Optioneel: zet op het Handleiding-blad een knop (Insert > Shapes, rechtermuisknop > Assign Macro > `VernieuwAlles`).
5. Klik op de knop (of `Alt+F8` → `VernieuwAlles`). De macro toont na afloop de controlegetallen.

## Maandelijks verversen

1. Export de 5 rapporten naar `FinAdmin\JJJJ-MM\<projectcode>\` — delimiter `;`, UTF-8, VS-getalnotatie.
2. Vul zo nodig nieuwe projecten/activiteiten aan op het Mapping-blad (nieuwe rij in de tabel).
3. Klik op de vernieuwknop.

## Gevalideerde controlegetallen (2026-12, project 5200048295)

| Controle | Waarde |
|---|---|
| ActiviteitenBedragen: act. 1.2 gerealiseerd EUR | 254.735 |
| ActiviteitenBedragen: totaal | 538.369 |
| ActiviteitenUrenTeam: act. 1.2 gerealiseerd | 2.030 uur |
| ActiviteitenUrenTeam: totaal | 4.311 uur |
| ProjectBudget: Budget Materieel / Uren | 50.070 / 609.334 |
| Realisatie: materieel geboekt | 14.836,92 |
| Realisatie: urenbedrag (1.501 rijen) | 538.368,50 |

## Bekende punten

- Verschil WR Materieel (15.851) vs. detailboekingen (14.836,92) = **1.014,54**: declaraties zonder
  kostenplaats-boeking. Her-export met de kostenplaats-prompt `%` lost dit op; daarna gewoon verversen.
- Materieel is per definitie projectniveau; het krijgt Landschapsteam via TblMappingProject.
- Activiteiten opsplitsen per 1 januari (bijv. 1.2 Veen (oud) / 1.2 Stad): de filters werken op
  "begint met Activiteit", dus nieuwe subactiviteiten verschijnen automatisch zodra je ze toevoegt
  aan TblMappingActiviteit (kolom Landschapsteam invullen).

# Excel VBA CMMS / GMAO – Maintenance & Spare Parts Management

> **Anonymized portfolio extraction** of an Excel/VBA Computerized Maintenance Management System (CMMS / GMAO). The original workbook and all operational records are deliberately excluded.

## Project overview

This project documents an Excel-based maintenance application built with VBA automation and worksheet-driven data storage. It brings together preventive maintenance, corrective work requests, spare-parts inventory, consumption history, maintenance KPIs and PDF intervention reports.

The extracted workbook contains 18 worksheets, three Excel charts, eight operational standard VBA modules, a workbook event module, and 18 worksheet class modules with no custom event logic in the inspected version. A second PDF reporting module is retained under `src/vba/legacy/` for review only.

## Main capabilities

- **User session and navigation:** login validation, active-account check, sheet visibility management, navigation and logout.
- **Spare-parts inventory:** stock receipt and issue transactions, stock balance calculation, valuation and replenishment alerts.
- **Consumption-based replenishment:** monthly consumption entry and calculation of safety stock (SS), reorder point (PC) and economic order quantity (Qe).
- **Preventive maintenance:** intervention plan, yearly calendar, monthly equipment planning and execution tracking (OK/NOK).
- **Corrective maintenance:** work-request creation, assignment, closure, duration and spare-parts cost capture.
- **PDF reporting:** generation of an intervention sheet with associated spare-part issues.
- **Maintenance indicators:** MTBF, mean down time, availability and selected live stock / work-request indicators.

## Application architecture

```mermaid
flowchart TB
    UI[Excel worksheets and form buttons] --> VBA[VBA business modules]
    VBA --> DATA[(Workbook worksheet storage)]
    DATA --> KPI[KPI sheets and charts]
    VBA --> PDF[PDF intervention sheets]
```

See [`docs/diagrams/application-architecture.mmd`](docs/diagrams/application-architecture.mmd) and [`docs/data-model.md`](docs/data-model.md) for the full architecture and logical entity model.

## Workbook modules

| Workbook sheet | Purpose |
|---|---|
| `Connexion` | Login screen. |
| `Accueil` | General dashboard and quick navigation. |
| `TB_Stock` | Spare-parts stock dashboard and reorder status. |
| `Caracteristiques` | Consumption statistics and replenishment parameters per part. |
| `Conso_Mensuelle` | Monthly consumption entry interface. |
| `Data_Conso` | Hidden storage for monthly consumption values. |
| `Mouvements` | Stock movement journal. |
| `MP_Plans` | Preventive maintenance task catalogue. |
| `MP_Calendrier` | Generated annual preventive calendar. |
| `MP_Planning` | Generated monthly maintenance planning. |
| `MP_Suivi` | Preventive execution records. |
| `DI` | Corrective work-request register. |
| `Equipements` | Equipment fleet, states and technical reference information. |
| `KPI` | Maintenance performance indicators and charts. |
| `Utilisateurs` | Visible user directory. |
| `Data_Users` | Hidden user account storage. |
| `Parametres` | Application and calculation parameters. |
| `Guide` | User guide. |

## VBA source tree

```text
src/vba/
├── modules/
│   ├── ThisWorkbook.cls
│   ├── modMain.bas
│   ├── modUtil.bas
│   ├── modStock.bas
│   ├── modConso.bas
│   ├── modDI.bas
│   ├── modMP.bas
│   ├── modAdmin.bas
│   └── modFicheDI.bas
├── host-objects/       # 18 default worksheet class modules
└── legacy/             # unconnected, incompatible PDF report implementation
```

The public procedure catalogue is available in [`docs/macro-inventory.csv`](docs/macro-inventory.csv). The field-level dictionary is [`docs/data-dictionary/data-dictionary.csv`](docs/data-dictionary/data-dictionary.csv).

## Logical data model

The workbook stores data in worksheet ranges rather than in a relational database. The logical entities reconstructed from the source are: `APP_USER`, `SPARE_PART`, `STOCK_POLICY`, `MONTHLY_CONSUMPTION`, `STOCK_MOVEMENT`, `EQUIPMENT_TYPE`, `MACHINE`, `MAINTENANCE_PLAN`, `PREVENTIVE_EXECUTION`, `INTERVENTION_REQUEST`, `APP_PARAMETERS` and `MAINTENANCE_KPI`.

The workbook contains both an equipment-type summary and a list of individual Komax 355 machines. DI and preventive-execution machine labels can be matched to this list as text, but Excel does not enforce a foreign key. The PDF generator also lists stock issues whose comments mention a DI number; this is reporting-only, not a foreign key. The DI spare-parts cost is entered manually on closure. The equipment summary shows 23 Komax 355 while the individual list shows 22 IDs; this discrepancy should be checked.

## Replenishment logic found in the workbook

- Stock balance = total receipts − total issues.
- Safety stock: `SS = Z × σc`.
- Reorder point: `PC = SS + Cm × Dm`.
- Economic order quantity: Wilson-style formula based on annual demand, order cost, unit price and carrying rate.

## Important engineering notes

This is a source-code/documentation extraction, not a production-ready or security-certified CMMS. The static audit identified important limitations in the authentication design, weekly preventive-calendar generation, DI-to-stock linkage, historical formulas and a legacy PDF module. Read [`docs/technical-audit.md`](docs/technical-audit.md) before using or extending the code.

The extracted source has **not** been compiled or executed in desktop Excel during this review. Use a disposable anonymized workbook for testing and follow [`docs/test-plan.md`](docs/test-plan.md).

## Privacy and publication

The original `.xlsm` is not included because it contains account identifiers, password hashes, spare-part references and operational manufacturing data. The source files in this repository are anonymized; the worksheet-protection password has been replaced with `CHANGE_ME_BEFORE_USE`. The original hashes, account rows, inventory values, work-request history and KPI results are not included.

Before making the repository public, verify your right to publish the VBA source and any business-specific logic. See [`docs/publication-checklist.md`](docs/publication-checklist.md). No license is included; add one only if you have the right to license the code.

## French documentation

See [`README.fr.md`](README.fr.md) for the French project description.

## Data model

![Logical data model](docs/diagrams/logical-data-model.svg)

See [`docs/data-model.md`](docs/data-model.md) for entities, relationships, keys and modeling limitations.

## Editable data model

The editable Draw.io model is available at [`docs/diagrams/logical-data-model.drawio`](docs/diagrams/logical-data-model.drawio). It contains two pages: the logical ERD and the Excel sheet-to-entity mapping. A GitHub-ready preview is available in [SVG](docs/diagrams/logical-data-model.svg) and [PNG](docs/diagrams/logical-data-model.png).

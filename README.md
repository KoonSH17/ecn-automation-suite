# ECN Automation Suite — VBA Excel Macro Toolkit

> **Automotive ECU engineering change management, automated end-to-end.**  
> Reduces ECN processing time from **~8 hours to under 1 hour** per ticket.

---

## Background

In automotive Tier-1 manufacturing, each Engineering Change Notice (ECN) triggers a cascade of manual updates across a **Bill of Change Matrix (BCM)** — a complex Excel workbook tracking 40+ car variants per ECN, spanning SAP material numbers, customer part numbers, print images, PCB assemblies, housing components, ATF files, and multi-plant assignments.

Each ECN required engineers to open, cross-reference, copy-paste, and validate data across 5–10 files. This VBA macro suite automates the full ECN workflow end-to-end, from ingesting raw SAP/PDM exports to generating formatted BCM output ready for downstream approval.

---

## What It Does

```
SAP/PDM Export (.xlsm)  +  CATIA-Generated Data
              │
              ▼
┌─────────────────────────────────────────────────────────┐
│              ECN Automation Suite                       │
│                                                         │
│  Step 1: Compare part numbers (old vs. new)             │
│  Step 2: Update SAP sheet with revised part data        │
│  Step 3: Generate new SAP part number records           │
│  Step 4: Populate Bill of Change Matrix (BCM)           │
│  Step 5: Update laser marking specifications            │
│  Step 6: Rebuild index/tracking table                   │
│  Step 7: Repair and validate sheet formatting           │
└─────────────────────────────────────────────────────────┘
              │
              ▼
  Formatted BCM report  +  Updated SAP tracking sheets
```

---

## BCM Structure (what the macros operate on)

Each ECN generates a BCM sheet with:

| Section | Content |
|---------|---------|
| **Header block** | ECN number, customer drawing, change description |
| **Variant matrix** | 40+ car variants as columns — flammability class, production plant, part marking, DMC contents, customer PN, material number, ATF revision |
| **Document rows** | Print images, PCB assemblies, ME components, PTS, quality docs — each row shows which variants it applies to (X marks) |
| **ME Info** | Housing upper/lower, connectors, lacquer, screws |
| **PCB Info** | PCB assembly variants (ESL / non-ESL), bare board, panel, gerber packages |
| **Repair Parts** | SSP (Service Spare Part) tracking |

---

## Modules

| File | Description |
|------|-------------|
| `ComparePN.bas` | Step 1 — Compares old vs. new part numbers from CATIA data; flags additions, deletions, and revisions with colour coding (GREEN / RED / YELLOW) |
| `UpdatePN.bas` | Step 2 — Updates the SAP master sheet with revised part data; handles merged cell logic and variant mapping |
| `NewPN.bas` | Step 3 — Creates new SAP Excel records from dual-source input files; splits drawing numbers and maps revision types |
| `NewSAPPN.bas` | Step 3b — Extended SAP part number generation with additional revision handling |
| `NewSheetPN.bas` | Step 3c — Sheet-level part number updates with duplicate detection and colour reset |
| `BCM.bas` | Step 4 — Auto-populates BCM Info from PDM List; extracts ECN metadata, variant table (material numbers, part markings, DMC, customer PNs, plant assignments) |
| `DMC.bas` | Step 4b — Handles DMC (Data Matrix Code) content population across variants |
| `LaserMarking.bas` | Step 5 — Updates laser marking specifications across car variants |
| `UpdateIndexTable.bas` | Step 6 — Rebuilds the ECN index/tracking table |
| `RepairSheet.bas` | Step 7 — Validates and repairs sheet formatting, merged cells, and data integrity |
| `ClearTable.bas` | Utility — Clears BCM content fields while preserving formatting and structure |

---

## Demo Files

The `demo/` folder contains a sanitised workbook with fully fictional data:

- **`demo_BCM_ChangeMatrix.xlsx`** — Full BCM workbook with 11 fictional car variants, all document sections, colour-coded change notes (New Intro / MIN REV / MAJ REV), and a README sheet explaining the structure

> All part numbers, document numbers, customer names, vehicle identifiers, and plant codes are fictional. See the README sheet in the workbook for substitution mapping.

---

## Key Technical Features

- **Array-based processing** — reads entire data ranges into VBA arrays before writing, minimising Excel recalculation overhead
- **Multi-workbook orchestration** — coordinates reads/writes across simultaneously open workbooks (SAP PDM List + Change Info Matrix)
- **Merged cell handling** — detects and unmerges cells before data operations, restores structure after
- **Dynamic range detection** — uses `End(xlUp)` / `End(xlToLeft)` to handle variable-length ECN data without hardcoded ranges
- **Revision type branching** — separate logic paths for MAJ REV, MIN REV, and New Introduction change types
- **SSP variant handling** — detects and flags Service Spare Part variants separately from main production variants
- **Plant-variant mapping** — cross-references production plant codes (Tier-1 and OEM) across variant columns dynamically

---

## Python Integration Layer

The suite includes a Python bridge layer that decouples the legacy VBA workbook logic from a Pandas/NumPy backend for downstream processing and analytics.

### Data-Staging Handshake

An automated handshake pipeline exports structured BCM data from the VBA layer into a standardised staging format consumable by Python. This eliminates the manual reporting constraint where BCM outputs were locked inside Excel — enabling programmatic analysis, aggregation across multiple ECNs, and integration with broader data pipelines.

```
VBA Macro Suite (Excel)
        │
        │  structured export (JSON / CSV)
        ▼
Python Backend (Pandas / NumPy)
        │
        ├── cross-ECN analytics
        ├── variant trend analysis
        └── automated reporting
```

### Statistical Compliance Anonymizer

To enable public sharing of this codebase, a statistical anonymizer was built using Python regular expressions and NumPy statistical arrays. It:

- Scans raw BCM data for proprietary identifiers (part numbers, document references, plant codes, customer names) using compiled regex patterns
- Replaces matched values with synthetic substitutes drawn from statistically equivalent distributions — preserving data shape, column cardinality, and numeric range characteristics
- Outputs a demo dataset that is structurally and statistically faithful to the original while containing zero proprietary content

This approach goes beyond simple string replacement — the synthetic distributions maintain realistic variance and format patterns so the demo workbook behaves identically to the production file under all macro operations.

```python
# Simplified illustration of anonymizer pattern
import re, numpy as np

patterns = {
    'part_number': re.compile(r'\d{5}-[A-Z]\d{2}-[A-Z]{2}\d-M\d'),
    'doc_number':  re.compile(r'DOC-\d{8}'),
    'plant_code':  re.compile(r'[A-Z]{3}\d{2}'),
}

def anonymize(value, field_type):
    synthetic_pool = synthetic_distributions[field_type]
    return np.random.choice(synthetic_pool) if patterns[field_type].match(str(value)) else value
```

---

## Performance

| Metric | Before | After |
|--------|--------|-------|
| Time per ECN ticket | ~8 hours | ~45 minutes |
| Manual copy-paste steps | 200+ | 0 |
| Human error rate | Moderate | Near-zero |
| Engineer effort | High (data entry) | Low (review only) |

---

## Tech Stack

| Layer | Technology |
|-------|-----------|
| Automation core | VBA (Excel Macro) |
| Python backend | Python 3, Pandas, NumPy |
| Anonymizer | Python `re`, NumPy statistical arrays |
| Demo generation | openpyxl |
| Platform | Microsoft Excel 2016 / 2019 / Microsoft 365 |
| Source systems | SAP PDM List export (.xlsm), CATIA-generated data |

---

## Repo Structure

```
ecn-automation-suite/
├── README.md
├── src/                          # VBA macro modules
│   ├── ComparePN.bas
│   ├── UpdatePN.bas
│   ├── NewPN.bas
│   ├── NewSAPPN.bas
│   ├── NewSheetPN.bas
│   ├── BCM.bas
│   ├── DMC.bas
│   ├── LaserMarking.bas
│   ├── UpdateIndexTable.bas
│   ├── RepairSheet.bas
│   └── ClearTable.bas
├── python/                       # Python integration layer
│   ├── anonymizer.py             # Statistical compliance anonymizer
│   └── staging_handshake.py      # VBA-to-Python data bridge
└── demo/
    └── demo_BCM_ChangeMatrix.xlsx
```

---

## Context

Built during my time as a Mechanical Engineer at a Tier-1 automotive electronics supplier, where ECN processing was a recurring bottleneck for the engineering team. The suite was adopted as the standard workflow for all ECN tickets.

*Demo data is fully fictionalised. No proprietary part numbers, customer identifiers, vehicle platforms, or plant codes from the original implementation are included.*

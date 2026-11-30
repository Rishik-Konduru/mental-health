# Mental-health expansion: county opportunity analysis

This project joins three public datasets at the county level (3,143 U.S. counties) and uses them to decide where a telehealth and outpatient mental-health provider should expand.

| Source | What it gives | Vintage |
|---|---|---|
| CDC PLACES, county data | Depression prevalence among adults (crude and age-adjusted) | 2025 release (BRFSS 2023); KY and PA backfilled from the 2024 release (BRFSS 2022) |
| HRSA Mental Health HPSA file | Officially designated shortage areas: score, designated population, FTE shortage | Pulled Nov 2026; status Designated or Proposed for Withdrawal |
| Census ACS 5-year | Population, adults 18-64, median household income, insurance coverage | 2019-2023 (tables B01003, B01001, B19013, B27010) |

## Deliverables (`outputs/`)

| File | What it is |
|---|---|
| `recommendation_memo.docx` / `.md` | One-page memo with the recommendation |
| `expansion_deck.pptx` | 5-slide deck: answer, unmet need, ranking, market size, sensitivity and next steps |
| `market_model.xlsx` | Live TAM/SAM/SOM model: Bear/Base/Bull scenario switch, three sensitivity tables, and re-weightable scoring for the top 50 markets |
| `figures/` | Map and charts used in the deck |
| `facts.json` | Every number quoted in the memo and deck, so the text can't drift from the model |

## Headline answers (base case)

- **Unmet need:** about 144M people (43%) live in a mental-health shortage area. Severity-weighted, 16.3M adults with depression live in shortage areas. By volume the gap is largest in Los Angeles, Cook, Clark, Salt Lake and Wayne. Per person it is largest in rural Louisiana, Kentucky and West Virginia.
- **Ranking:** the top five of 487 viable markets are Spokane WA (88.7), Kenton KY (87.9), Kitsap WA (85.7), Salt Lake UT (85.6) and Santa Cruz CA (84.7).
- **Market size (top 5):** TAM $322M, SAM $109M, Year-3 SOM $5.1M (Bear $0.9M, Bull $17.4M).
- **Recommendation:** launch telehealth-first in Washington from a Spokane hub, then Salt Lake City after payer diligence.

## Method in brief

- **Need:** adults with depression = PLACES crude prevalence x adults 18+.
- **Unmet need:** adults with depression x share of county population inside a mental-health HPSA x (max HPSA score / 25). When an HPSA spans several counties, its designated population is split across them by population.
- **Opportunity score (0-100):** a weighted sum of national percentile ranks. Weights: need scale 25%, supply gap 25%, prevalence 10%, insured rate (19-64) 15%, median income 10%, working-age share 15%.
  - Viability screen: at least 25k adults with depression.
  - Rank stability is tested across five weight sets (`data/processed/weight_sensitivity.csv`).
- **TAM / SAM / SOM:**
  - TAM: adults with depression x active annual need (40%) x $1,600 per patient.
  - SAM: adults 18-64 x insured rate x active need x treatment-seeking rate (55%) x share reachable by telehealth/outpatient (85%).
  - SOM: SAM x 4% Year-3 share x (1 + 25% x shortage intensity).
  - Every assumption is a labeled input on the `Assumptions` sheet, with its basis noted.

**Caveats:**
- PLACES measures lifetime diagnosis, not current need.
- HPSAs flag shortage; they don't count providers. A provider census (NPPES) is the recommended next step.
- Revenue and share figures are planning estimates.

## Reproduce

```bash
data/download.sh                 # ~500 MB of raw files into data/raw/ (git-ignored)
npm install                      # pptxgenjs for the deck
./run_all.sh                     # dataset -> scores -> model -> charts -> deck -> memo
```

Python needs pandas, openpyxl, geopandas, mapclassify, matplotlib and python-docx. LibreOffice is used to cache the workbook's formula values. `data/processed/` holds the joined county tables, so the analysis can be inspected without downloading anything.

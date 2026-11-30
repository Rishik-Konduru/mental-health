#!/usr/bin/env bash
# Download the raw public data into data/raw/ (re-run to refresh).
set -euo pipefail
cd "$(dirname "$0")/raw"
CDC=https://data.cdc.gov/resource
# CDC PLACES county data, 2025 release (BRFSS 2023), depression prevalence
curl -sS -o places_depression_county.json "$CDC/swc5-untb.json?\$limit=10000&measureid=DEPRESSION&datavaluetypeid=AgeAdjPrv"
curl -sS -o places_depression_crude.json  "$CDC/swc5-untb.json?\$limit=10000&measureid=DEPRESSION&datavaluetypeid=CrdPrv"
# KY and PA are missing from the 2025 release -> 2024 release (BRFSS 2022)
for t in AgeAdjPrv CrdPrv; do
  curl -sS -o places2024_ky_pa_$t.json "$CDC/fu4u-a9bh.json?\$limit=5000&measureid=DEPRESSION&datavaluetypeid=$t&\$where=stateabbr%20in('KY','PA')"
done
# HRSA mental-health HPSA detail file
curl -sS -o hpsa_mental_health.csv https://data.hrsa.gov/DataDownload/DD_Files/BCD_HPSA_FCT_DET_MH.csv
# Census ACS 2019-2023 5-year table-based summary files (no API key needed)
ACS=https://www2.census.gov/programs-surveys/acs/summary_file/2023/table-based-SF
for t in b01003 b01001 b19013 b27010; do curl -sS -o acs5y2023_$t.dat "$ACS/data/5YRData/acsdt5y2023-$t.dat"; done
# County / state boundaries for the map
mkdir -p shapes
curl -sS -o shapes/cb_2023_us_county_20m.zip https://www2.census.gov/geo/tiger/GENZ2023/shp/cb_2023_us_county_20m.zip
curl -sS -o shapes/cb_2023_us_state_20m.zip  https://www2.census.gov/geo/tiger/GENZ2023/shp/cb_2023_us_state_20m.zip

---
name: teu-port-traffic
description: Fetch monthly TEU (Twenty-foot Equivalent Unit) container traffic statistics for all major U.S. container ports and produce a formatted Excel report. Use this skill whenever the user asks about U.S. port volumes, container throughput, TEU traffic, port statistics, container imports/exports, or supply-chain indicators tied to sea-freight. Trigger on phrases like "TEU traffic", "port volumes", "container throughput", "port statistics", "Port of LA volumes", "Long Beach TEU", "US container ports", "monthly port traffic", "import containers", "port throughput", "cargo volumes", "supply chain indicators", or any request for monthly container statistics from U.S. seaports. Trigger when the user is analyzing U.S. trade activity, supply-chain health, retail inventory cycles, industrial real estate near ports, or forecasting West Coast/East Coast/Gulf port flows.
---

# U.S. Port TEU Traffic Skill

Fetch monthly TEU (Twenty-foot Equivalent Unit) container statistics from the major U.S. container ports and produce a consolidated Excel workbook.

## Overview

Pulls monthly loaded/empty/total TEU counts (imports, exports, and total) from each port's public statistics page and combines them into a single workbook with per-port detail sheets and a consolidated cross-port comparison.

### Ports Covered

The top U.S. container ports by TEU throughput:

| Rank | Port | Coast | Data Source |
|------|------|-------|-------------|
| 1 | Port of Los Angeles | West | portoflosangeles.org |
| 2 | Port of Long Beach | West | polb.com |
| 3 | Port of New York / New Jersey | East | panynj.gov |
| 4 | Port of Savannah (GPA) | East | gaports.com |
| 5 | Northwest Seaport Alliance (Seattle/Tacoma) | West | nwseaportalliance.com |
| 6 | Port Houston | Gulf | porthouston.com |
| 7 | Port of Virginia | East | portofvirginia.com |
| 8 | Port of Charleston (SCPA) | East | scspa.com |
| 9 | Port of Oakland | West | oaklandseaport.com |
| 10 | JAXPORT (Jacksonville) | East | jaxport.com |
| 11 | PortMiami | East | miamidade.gov/portmiami |
| 12 | Port of Baltimore | East | mpa.maryland.gov |

### What You Get

- **Monthly TEU detail per port**: Loaded Imports, Loaded Exports, Empties, Total TEUs
- **Consolidated cross-port table**: Total TEUs by month for all ports side-by-side
- **Year-over-year change**: Month vs. same month prior year, in TEUs and %
- **Rolling 12-month totals**: Smoothed view of port throughput
- **Summary sheet**: Latest month snapshot, YoY rankings, coast totals (West/East/Gulf)

### Data Sources

Each port's monthly TEU data is fetched directly from its public statistics page. All sources are publicly accessible and no API key is required. The fetchers are resilient: if a single port's endpoint is unreachable, the skill logs a warning and continues.

## Prerequisites

```bash
pip install openpyxl --break-system-packages -q
```

## Execution

```bash
python3 /path/to/teu-port-traffic/scripts/teu_port_traffic.py
```

### Optional arguments

```bash
# Limit history (default: 5 years)
python3 scripts/teu_port_traffic.py --years 3

# Only fetch a subset of ports
python3 scripts/teu_port_traffic.py --ports "Los Angeles,Long Beach,NY/NJ"

# Custom output path
python3 scripts/teu_port_traffic.py --out /tmp/teu.xlsx
```

### What the Script Does

1. Fetches monthly TEU statistics from each port authority's public stats page
2. Normalizes into a common schema: `(port, year, month, loaded_imports, loaded_exports, empties, total)`
3. Computes YoY deltas and 12-month rolling totals
4. Writes a formatted multi-sheet Excel workbook

### Output

Saved to `/mnt/user-data/outputs/US_Port_TEU_Traffic.xlsx` with sheets:

- **Summary** — Latest month per port, YoY %, coast totals
- **All Ports Monthly** — Wide table: rows = months, cols = ports (Total TEU)
- **YoY Change** — Wide table of YoY % change by port and month
- **Rolling 12-Month** — Trailing-12-month total TEU by port and month
- One sheet **per port** with loaded imports / loaded exports / empties / total and YoY %

### Network Requirements

The skill requires outbound HTTPS access to each port authority's website. Fetchers time-out after 30 seconds per port and degrade gracefully on failure.

## Extending

To add a new port, implement a `fetch_<portname>()` function in
`scripts/teu_port_traffic.py` that returns a list of
`MonthlyTEU` records and register it in the `PORT_FETCHERS` list.

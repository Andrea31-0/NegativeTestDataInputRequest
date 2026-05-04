# NTDIR — Negative Test Data Input Request

A Python tool that generates deterministic CSV files containing negative test data for byte-pattern analysis tools (e.g. Heatmap, line-chart viewers). Each file covers a specific edge-case scenario designed to stress-test how a target application handles unusual or non-random input.

---

## Scenarios

| File | Rows | Description | Test Case |
|------|------|-------------|-----------|
| `ndg_01.csv` | 1 000 | One sample with all `0xFF` bytes | TS001 |
| `ndg_02.csv` | 1 000 | One sample with all `0x00` bytes | TS001 |
| `ndg_03.csv` | 100 | 2 samples share the exact same byte values | TS001 |
| `ndg_04.csv` | 100 | 4 samples share the exact same byte values | TS001 |
| `ndg_05.csv` | 99 | All random, valid samples | TS001 |
| `ndg_06.csv` | 0 | Empty file (no samples) | TS001 |
| `ndg_07.csv` | 100 | Non-random — pattern clearly visible in Heatmap | TS002 |
| `ndg_08.csv` | 100 | Non-random — no clear visual pattern in Heatmap | TS004 |
| `ndg_09.csv` | 50 | 5 pinned timestamps × 5 sets; clear pattern on timestamps 2 & 4 | TS003 |
| `ndg_10.csv` | 100 | Alternating `0x00`/`0xFF` rows | — |

---

## CSV Format

### Standard files (`ndg_01` – `ndg_08`, `ndg_10`)

Each row: `Row, B00, B01, …, B31`  
- **Row** — 1-based row index  
- **B00–B31** — 32 bytes in uppercase hexadecimal (`00`–`FF`)

```
1,1E,65,2E,C1,52,D0,...
2,02,DD,AC,66,46,E3,...
```

### Timed-challenge file (`ndg_09`)

Wide format — 5 timestamp blocks per row, separated by 8 empty columns.  
Each block: `Timestamp, B00, B01, …, B31`

```
3.26100, 00, 08, 10, ..., [8 empty cols], 3.87200, F0, F0, E8, ...
```

Time blocks map by **row order**: rows 1–10 → t1, 11–20 → t2, … 91–100 → t10.  
Timestamps 2 and 4 contain clearly structured patterns (ramp and square-wave respectively).

---

## Requirements

- Python 3.8+
- [openpyxl](https://pypi.org/project/openpyxl/)

Install dependencies:

```bash
pip install openpyxl
```

---

## Usage

```bash
python NDG.pyw
```

Output files are written to the `output/` directory. Any existing `.csv`, `.xlsx`, or `.pdf` files in that folder are deleted before generation.

---

## Project Structure

```
.
├── NDG.pyw          # Main script
├── README.md
├── Requerimientos.txt
└── output/
    ├── ndg_01.csv
    ├── ndg_02.csv
    ├── ...
    └── ndg_10.csv
```

---

## Key Design Decisions

- **Deterministic output** — all random data uses seeded `random.Random` instances, so the same file is produced on every run.
- **No headers in CSV** — files contain only data rows to match the format expected by downstream test tooling.
- **`ndg_08` hidden pattern** — bytes are generated with a hash-like mixing function that avoids diagonal banding in a heatmap while still being non-random (last byte of each row is a deterministic checksum).

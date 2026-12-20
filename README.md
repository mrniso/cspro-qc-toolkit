# CSPro QC Toolkit

Free desktop tools for processing and quality-checking **CSPro** census and survey data. They were built for and used in production on Eswatini's **2027 Population and Housing Census (PHC)**, which covers about 2,326 enumeration areas (EAs).

Most national statistics offices that use CSPro still check field data by hand in Excel. These tools automate the slow parts: pulling data out of `.csdb` files, merging data from several servers, checking GPS points against EA boundaries and building QC reports for supervisors.

Every tool has a point-and-click window (tkinter), so non-programmers can use them. The core functions don't need the window, so they can also be imported and scripted.

## The tools

| Tool | What it does |
|---|---|
| `tools/csdb_extractor_gui.py` | Extracts a CSPro `.csdb` (SQLite) file to Excel: by single EA, EA list, inkhundla or whole region. It merges `.csdb` files from up to three CSWeb servers (combine household by household, take the file with most cases, or replace the whole EA) and lists possible duplicate households. It can also split a large Excel/CSV export per EA. Adds indexes and batched queries, so big files stay fast. |
| `tools/ea_gps_coverage_checker.py` | GPS QC for listing data, per EA or in batch. Flags missing coordinates, poor GPS accuracy, auto-vs-manual GPS mismatches, points outside the EA boundary (and which EA they probably belong to), and duplicate locations. With [Google Open Buildings](https://sites.research.google/open-buildings/) data it also finds **buildings with no listing point nearby** (possible missed structures), ranked HIGH / MEDIUM / LOW. Outputs an interactive map, a Google Earth KML and per-enumerator error tables. |
| `tools/ea_5column_extractor_gui.py` | Reads listing spreadsheets in any column layout and turns them into one standard table: `EA \| Homestead \| Latitude \| Longitude \| Head of household`. Columns are detected automatically per layout, and manual mappings are remembered. Exports a by-EA workbook and a **Maps.me KML** for field navigation, plus a QC sheet (out-of-country points, low-precision coordinates, blank names, duplicate homesteads). |
| `tools/ea_qc_report_gui.py` | Builds a formatted supervisor QC report workbook from per-EA files: homesteads, households, structures and facility counts per EA, grouped by inkhundla. It has a summary sheet linked by live formulas and finds duplicate copies of EA files. |

## Install

You need Python 3.9 or newer.

```bash
git clone https://github.com/mrniso/cspro-qc-toolkit.git
cd cspro-qc-toolkit
pip install -r requirements.txt
```

On Linux you may also need tkinter: `sudo apt install python3-tk`.

## Run

```bash
python tools/csdb_extractor_gui.py
python tools/ea_gps_coverage_checker.py
python tools/ea_5column_extractor_gui.py
python tools/ea_qc_report_gui.py
```

The GPS checker also runs without a window:

```bash
# one EA: listing file, EA boundary, optional Open Buildings file
python tools/ea_gps_coverage_checker.py --nogui 216100010.xlsx 216100010.geojson buildings.csv.gz

# batch: listings folder, boundaries folder, output folder, optional buildings file
python tools/ea_gps_coverage_checker.py --batch listings/ boundaries/ out/ buildings.csv.gz
```

## Using it outside Eswatini

The tools expect a CSPro listing dictionary similar to Eswatini's PHC one, and two of them come with a small made-up example lookup (region → area → EA) built in. To use them for another country or survey:

- **EA lookup:** replace `LOOKUP_DATA` in `csdb_extractor_gui.py` and `_EA_LOOKUP_RAW` / `TINKHUNDLA` / `REGIONS` in `ea_qc_report_gui.py` with your own geography.
- **Column names:** edit `COLUMN_LABELS` and `EA_QUERY_TEMPLATE` in `csdb_extractor_gui.py` to match your dictionary's record and item names.
- **Country bounds:** change `DEFAULT_BOUNDS` in `ea_5column_extractor_gui.py` (or set them in the window).

Moving the lookups and column maps into a config file, so no code changes are needed, is the next item on the roadmap.

## Data privacy

These tools work on census microdata. **Never commit real data to this repo.** The `.gitignore` blocks `.csdb`, `.xlsx`, `.csv`, `.kml` and similar files by default.

## Roadmap

- Config files for the EA lookup and dictionary mapping (no code edits needed)
- Package as an installable command (`pip install cspro-qc-toolkit`) and Windows `.exe` builds
- Automated tests with sample synthetic data
- Documentation with screenshots for each tool

## Contributing

Issues and pull requests are welcome, especially from other statistics offices using CSPro.

## Licence

MIT. See [LICENSE](LICENSE).

## Author

Siboniso Nhlabatsi, a data processing IT specialist working on Eswatini's 2027 Population and Housing Census.

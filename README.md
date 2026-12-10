# SOQyT — Stellar Object Query Tool  v1.4.0

A Python/Tkinter desktop application for querying many astronomy databases at once by star name or sky coordinates. Results appear in tabbed panels with full per-star detail and can be exported to Excel or CSV.

## Data Sources

| Tab | Catalogs |
|-----|----------|
| **SIMBAD** | CDS SIMBAD — main ID, object type, spectral type, parallax, proper motion, radial velocity, photometry, stellar parameters, cross-IDs, bibliography |
| **Variable Stars** | AAVSO VSX · ASAS-SN variable stars |
| **Photometry** | 2MASS · AllWISE · APASS · Tycho-2 · Pan-STARRS · SkyMapper DR1.1 · SDSS · GALEX · ROSAT · ZTF · WDS · Orb6 |
| **Gaia DR3** | ESA Gaia DR3 — G/BP/RP, parallax, proper motion, radial velocity, RUWE, non-single-star solutions |
| **Gaia DR4** | ESA Gaia DR4 — as DR3 plus astrophysical parameters, variability, DR3 cross-match, exoplanet/transit candidates, and resolved double stars (separation, position angle, relative orbits) |
| **Spectroscopy** | LAMOST DR11 |
| **Exoplanets** | NASA Exoplanet Archive · TESS TOI · Kepler/K2 · TESS TIC · ExoFOP |

## Features

- **Two search modes** — by name/identifier (e.g. `WASP-80`, `RR Lyr`, `Gaia DR3 1234567890`) or by RA/Dec with a cone-search radius
- **Exact catalog values** — numbers are shown and exported exactly as each catalog provides them, never rounded
- **Tab status dots** — amber while a catalog is still being searched, green with results, grey for none, red if the search failed; group tabs show how many catalogs are still running
- **Selected Star Detail** — full detail for any row, with clickable ADS bibcode links
- **Orbit animation** — Orb6 and Gaia DR4 orbits animate in a sky view and a face-on view; the orbital elements can be edited to explore other solutions
- **Filters** — SIMBAD, VSX and WDS filter panels, including catalog-wide scans with no coordinates
- **Batch mode** — import a CSV/Excel target list and query every target, with Auto-Run
- **Export** — styled multi-sheet Excel workbook or CSV
- **Resilient to outages** — automatic failover to SIMBAD and VizieR mirrors when CDS Strasbourg is unreachable
- **Update check** — checks GitHub for new releases at startup (Help → Check for Updates)

## Downloads

Pre-built versions are on the [Releases](https://github.com/ArtTrail/SOQyT/releases) page — no Python needed.

| Platform | File | How to run |
|---|---|---|
| Windows (installer) | `SOQyT-Setup-v*.exe` | Run it; installs for the current user, no admin rights needed |
| Windows (portable) | `*_win64.zip` | Extract and run `Stellar Object Query Tool.exe` |
| macOS, Apple Silicon | `*_macos_arm64.dmg` | Open, drag the app to Applications. First launch: right-click → Open → Open |
| macOS, Intel | `*_macos_x64.dmg` | As above |
| Linux (x86-64) | `*_linux.tar.gz` | Extract and run `Stellar Object Query Tool` |

The macOS apps are not notarized, which is why the first launch needs right-click → Open.

## Running from source

Requires Python 3.10+ with `requests` and `openpyxl` (`xlrd` only for `.xls` input). `tkinter` is included with Python.

```
pip install requests openpyxl xlrd
python star_query_tool.py
```

On Windows, `run.bat` installs the dependencies and starts the app.

## Building

- Windows / Linux / macOS app: `python -m PyInstaller --noconfirm "Stellar Object Query Tool.spec"`
- Windows installer: `installer\SOQyT.iss` with Inno Setup 6

## License

MIT License — © Art Trail 2026. See [LICENSE](LICENSE).

# Claude Context & Project Memory

## Related Projects
- **ChargePlus Backend API**: `/Users/bmarif.chp/Repositories/chargeplus-backend-api.worktree/development`

## Key Project Information
- This is a PyQt5-based application for generating PDF maintenance certificates for EV chargers
- Uses embedded files and PyMuPDF for PDF template processing
- Migrated from requirements.txt to uv package management
- Restructured to organized directory layout (src/, data/, templates/, scripts/)

## Backend Integration
- SQL query for fetching sites data is in `scripts/maintenance_sites_query_final.sql`
- Sample database data in `references/` directory (CSV exports from MariaDB tables)
  - `t_dxp_station_202509231124.csv` - Station/site data
  - `t_dxp_equipment_202509231126.csv` - Equipment/charger data
  - `t_dxp_connector_202509231126.csv` - Connector data
- Query returns ~1,500 rows matching current Excel data structure
- Future goal: Replace Excel data source with direct API calls to backend

## Form Types Supported
- **Current**: Form A variants (AC1gun, AC2gun, DC1gun, DC2gun, MV72 variants), Form D
- **New Requirements**: Form C (maintenance >150kW), Form E (LEW inspection >150kW)

## Build Configuration
- Currently Windows-only executable build (PyInstaller with `;` separator)
- Cross-platform Python execution with `uv run python src/main.py`
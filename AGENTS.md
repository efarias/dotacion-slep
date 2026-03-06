# Repository Guidelines

## Project Structure & Module Organization
Core automation code lives in `src/`:
- `src/generador_consolidado_docentes.py` and `src/generador_consolidado_jardines.py` build Excel consolidations.
- `src/generar_resoluciones.py` generates DOCX/PDF resolutions from consolidated sheets.
- `src/utils/` contains sync, backup, and environment scripts (`sync_drive_to_local.sh`, `check_rclone_setup.sh`, etc.).

Operational folders are data-heavy and mostly ignored by Git:
- `data/` input files from Drive (`establecimientos/`, `jardines/`, `rurales_unidocente/`).
- `output/` generated consolidations and resolutions.
- `logs/` runtime logs, `backups/` data backups.
- `templates/` versioned DOCX/XLSX templates used by generators.
- `docs/` architecture and script usage references.

## Build, Test, and Development Commands
- `python3 -m venv venv && source venv/bin/activate`: create/activate local environment.
- `pip install -r requirements.txt`: install Python dependencies.
- `python3 setup_project.py`: create required folder structure.
- `python3 check_project.py`: verify config, dependencies, and expected directories.
- `bash src/utils/check_rclone_setup.sh`: validate `rclone` + sync prerequisites.
- `bash src/utils/sync_drive_to_local.sh jardines`: sync one dataset from Drive (supports `establecimientos|rurales|jardines|todo`).
- `python3 src/generador_consolidado_docentes.py --anio 2026`: build docentes consolidation.
- `python3 src/generador_consolidado_jardines.py --anio 2026`: build jardines consolidation.
- `python3 src/generar_resoluciones.py --job contrata_docente --dry-run --limit 20`: validate resolution generation safely.

## Coding Style & Naming Conventions
Use Python 3, 4-space indentation, snake_case for variables/functions, and clear module-level constants (`UPPER_SNAKE_CASE`). Prefer type hints and small pure functions for parsing/normalization logic. For shell scripts, keep portable Bash, uppercase env vars, and read paths from `config.json` instead of hardcoding.

## Testing Guidelines
`pytest` is available but the `tests/` suite is currently minimal. Add tests as `tests/test_<module>.py` for new parsing, normalization, and filtering behavior. Run `pytest -q` locally; use small deterministic fixtures and avoid real sensitive spreadsheets.

## Commit & Pull Request Guidelines
Recent history favors concise Conventional Commit prefixes (example: `feat: ...`). Follow `type: short description` (`feat`, `fix`, `docs`, `refactor`, `test`, `chore`) and keep commits focused. PRs should include:
- what changed and why,
- impacted scripts/paths (e.g., `src/generar_resoluciones.py`),
- validation evidence (command output or dry-run summary),
- sample output screenshots/files only when document formatting changes.

## Security & Configuration Tips
Do not commit `config.json`, spreadsheet inputs, generated outputs, or logs. Start from `config.example.json`, keep credentials in local environment only, and sanitize any shared sample data.

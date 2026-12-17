# AGENTS.md

## Project

CoverLetterTemplateFiller is a small Python CLI that replaces placeholders in a DOCX cover-letter template. It can optionally convert the filled document to PDF with LibreOffice.

## Key Files

- `src/CoverLetterTemplateFiller.py`: Application entry point and all fill/PDF functions.
- `pyproject.toml`: Project metadata and Python dependencies.
- `uv.lock`: Locked dependency versions.
- `config/dev/CLTemplateFiller.ini`: Template names and PDF destination settings.
- `config/dev/logging.json`: Logging configuration.
- `orchestrator/CLTemplateFiller_deploy.bat`: Windows setup script; installs uv if needed and syncs dependencies.
- `orchestrator/CLTemplateFiller_run.bat`: Windows launcher.
- `tests/test_cover_letter_template_filler.py`: Unit tests.
- `readme.md`: Setup and usage documentation.

## Setup

Set up uv and sync the project environment on Windows:

```bat
orchestrator\CLTemplateFiller_deploy.bat
```

Run application and test commands with `uv run`. LibreOffice is only required for PDF conversion.

## Run

```bat
orchestrator\CLTemplateFiller_run.bat --role "Software Engineer" --company "Example Co" --no-healthcare
orchestrator\CLTemplateFiller_run.bat --role "Software Engineer" --company "Example Co" --no-healthcare --pdf
```

Display CLI help with:

```powershell
uv run python src\CoverLetterTemplateFiller.py --help
```

## Test

Run the focused unit test suite from the repository root:

```powershell
uv run python -m unittest discover -s tests -v
```

## Development Guidelines

- Keep runtime paths repository-relative or configurable; do not add machine-specific absolute paths.
- Put application settings in `config/dev/CLTemplateFiller.ini` rather than embedding them in Python constants.
- Preserve the existing DOCX placeholders: `[Role]`, `[Company]`, and `[Healthcare]`.
- Keep command-line behavior in `argparse` and application logic separate from the `main()` entry point.
- Use `pathlib.Path` for filesystem paths.
- Surface operational failures with logging and meaningful exceptions or exit codes.
- Use `subprocess.run(..., check=True)` for external processes; do not add shell-string subprocess calls.
- Add or update focused tests for behavior changes.
- Update `readme.md` when setup or user-facing CLI behavior changes.
- Run the unit tests and `git diff --check` before completing a change.

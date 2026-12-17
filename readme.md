# Cover Letter Template Filler

### **Author:** *James F. Mare`*
### **Status:** *Completed and Functioning*
### **Date:** *2025-04-29*

#### Summary: 
    This script uses the Python-docx library to fill in a template for a cover letter.

---

### Setup

Run the setup script once from the repository root:

```bat
orchestrator\CLTemplateFiller_deploy.bat
```

It installs `uv` with `winget` if needed, then runs `uv sync` to create the project environment and install dependencies from `pyproject.toml` and `uv.lock`. If `uv` is already installed, it only syncs the project.

### To Run

```bat
orchestrator\CLTemplateFiller_run.bat --role "Software Engineer" --company "Example Co" --no-healthcare
```

Or invoke the script directly through uv:

```powershell
uv run python src\CoverLetterTemplateFiller.py --role "Software Engineer" --company "Example Co" --no-healthcare
```

Use `--pdf` to generate a PDF with LibreOffice/Soffice:

```bat
orchestrator\CLTemplateFiller_run.bat --role "Software Engineer" --company "Example Co" --no-healthcare --pdf
```

Run `uv run python src\CoverLetterTemplateFiller.py --help` for all options. The template defaults to `In\Mare_James_CL_Template.docx` and generated files default to `Out\`.

Paths, document metadata, template defaults, formatting, logging, and LibreOffice conversion settings can be changed in `config/dev/CLTemplateFiller.ini`. Command-line `--template`, `--output`, and `--final-dir` options take precedence for the relevant paths.

### Description:
This script will fill a Cover Letter Template with user given input parameters
The input parameters then replace the data fields within the template:

    [Role], [Company], [Healthcare]

The script will then copy the filled template to the destination folder

The logging and config details can be set/found here:

        config/dev/logging.json
        config/dev/CLTemplateFiller.ini

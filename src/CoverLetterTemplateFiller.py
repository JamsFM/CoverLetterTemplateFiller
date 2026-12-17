"""Fill a cover-letter template from command-line or interactive input."""

from __future__ import annotations

import argparse
import json
import logging
import logging.config
import shutil
import subprocess
import sys
import zipfile
from configparser import ConfigParser, Error as ConfigParserError
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Mapping

from docx import Document
from docx.document import Document as DocumentType
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.exceptions import InvalidXmlError
from docx.shared import Pt


APP_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = APP_ROOT / "In" / "Mare_James_CL_Template.docx"
DEFAULT_OUTPUT_DIR = APP_ROOT / "Out"
CONFIG_PATH = APP_ROOT / "config" / "dev" / "CLTemplateFiller.ini"
LOGGING_CONFIG_PATH = APP_ROOT / "config" / "dev" / "logging.json"


@dataclass(frozen=True)
class AppConfig:
    """
    **AppConfig**

    Immutable runtime configuration loaded from ``CLTemplateFiller.ini``.

    Fields cover repository-relative source and destination paths, DOCX
    metadata and formatting, template defaults, logging, and PDF conversion.
    """

    source_dir: Path
    destination_dir: Path
    source_name: str
    destination_name: str
    pdf_dir: Path
    author: str
    category: str
    font_name: str
    font_size: float
    body_start: int
    body_end: int
    default_role: str
    default_company: str
    healthcare_snippet: str
    conversion_timeout: float
    soffice_path: str
    logging_config: Path
    log_file: Path


def resolve_configured_path(
    value: str,
    fallback: Path
) -> Path:
    """
    **resolve_configured_path**

    Resolve a configured path against the repository root.

    Absolute paths are preserved. Relative paths, including paths with ``~``,
    are resolved relative to ``APP_ROOT``.

    :param value: Configured path text.
    :param fallback: Path to use when ``value`` is empty.
    :return: A normalized absolute ``Path``.
    """
    path = Path(value).expanduser() if value else fallback
    return path if path.is_absolute() else (APP_ROOT / path).resolve()


def load_config() -> tuple[ConfigParser, AppConfig]:
    """
    **load_config**

    Load application settings and build the runtime configuration.

    Values are read from ``CLTemplateFiller.ini``. Sensible defaults are applied
    for missing sections or options so the application remains usable with a
    partial configuration file.

    :return: The parsed ``ConfigParser`` and the normalized ``AppConfig``.
    :raises RuntimeError: If the INI file cannot be read or contains invalid settings.
    """
    try:
        config = ConfigParser()
        if CONFIG_PATH.is_file():
            with CONFIG_PATH.open(encoding="utf-8") as config_file:
                config.read_file(config_file)

        get = lambda section, option, fallback: (
            config.get(section, option, fallback=fallback)
            if config.has_section(section)
            else fallback
        )
        source_dir = resolve_configured_path(
            get("templator.properties", "DOC_SRC_DIR", "In"), APP_ROOT / "In"
        )
        destination_dir = resolve_configured_path(
            get("templator.properties", "DOC_DEST_DIR", "Out"), DEFAULT_OUTPUT_DIR
        )
        pdf_dir = resolve_configured_path(
            get("templator.properties", "PDF_FINAL_DEST_DIR", "Out"),
            DEFAULT_OUTPUT_DIR,
        )

        app_config = AppConfig(
            source_dir=source_dir,
            destination_dir=destination_dir,
            source_name=get("templator.properties", "DOC_SRC_FILE_NAME", ""),
            destination_name=get("templator.properties", "DOC_DEST_FILE_NAME", ""),
            pdf_dir=pdf_dir,
            author=get("document.properties", "AUTHOR", "James F. Mare"),
            category=get("document.properties", "CATEGORY", "Cover Letter"),
            font_name=get("document.properties", "FONT_NAME", "Calibri"),
            font_size=config.getfloat("document.properties", "FONT_SIZE", fallback=12),
            body_start=config.getint("document.properties", "BODY_START_INDEX", fallback=4),
            body_end=config.getint("document.properties", "BODY_END_INDEX", fallback=9),
            default_role=get("template.values", "DEFAULT_ROLE", "Software Developer Engineer"),
            default_company=get("template.values", "DEFAULT_COMPANY", "your Company"),
            healthcare_snippet=get(
                "template.values",
                "HEALTHCARE_SNIPPET",
                "I am sure my experience coming from the healthcare world could be of some use, "
                "and ease my potential transition.",
            ),
            conversion_timeout=config.getfloat(
                "conversion.properties", "TIMEOUT_SECONDS", fallback=120
            ),
            soffice_path=get("conversion.properties", "SOFFICE_PATH", ""),
            logging_config=resolve_configured_path(
                get("environment.properties", "LOGGING_CONFIG_FILE", "config/dev/logging.json"),
                LOGGING_CONFIG_PATH,
            ),
            log_file=resolve_configured_path(
                get("environment.properties", "LOG_FILE", "logs/CLTemplateFiller.log"),
                APP_ROOT / "logs" / "CLTemplateFiller.log",
            ),
        )
        if app_config.font_size <= 0:
            raise ValueError("FONT_SIZE must be greater than zero.")
        if app_config.body_start < 0 or app_config.body_end <= app_config.body_start:
            raise ValueError("BODY_END_INDEX must be greater than BODY_START_INDEX >= 0.")
        if app_config.conversion_timeout <= 0:
            raise ValueError("TIMEOUT_SECONDS must be greater than zero.")
        return config, app_config
    except (OSError, ConfigParserError, ValueError) as error:
        raise RuntimeError(
            f"Unable to load application settings from {CONFIG_PATH}: {error}"
        ) from error


def configure_logging(
    app_config: AppConfig
) -> logging.Logger:
    """
    **configure_logging**
    Configure application logging from the JSON logging settings.

    The configured log filename is overridden at runtime so generated log files
    stay within the repository. Basic console logging is used when the JSON
    file cannot be found.

    :param app_config: Application configuration containing the logging paths.
    :return: The configured module logger.
    :raises RuntimeError: If the logging file cannot be read or configured.
    """
    try:
        if app_config.logging_config.exists():
            with app_config.logging_config.open(encoding="utf-8") as config_file:
                config = json.load(config_file)
            app_config.log_file.parent.mkdir(parents=True, exist_ok=True)
            config["handlers"]["file"]["filename"] = str(app_config.log_file)
            logging.config.dictConfig(config)
        else:
            logging.basicConfig(
                level=logging.INFO,
                format="%(asctime)s %(levelname)s %(name)s - %(message)s",
            )
    except (OSError, KeyError, TypeError, ValueError, ImportError, AttributeError) as error:
        raise RuntimeError(
            f"Unable to configure logging from {app_config.logging_config}: {error}"
        ) from error
    return logging.getLogger(__name__)


logger = logging.getLogger(__name__)


def fetch_user_input(
    role: str | None = None,
    company: str | None = None,
    healthcare: bool | None = None,
) -> tuple[str, str, bool]:
    """
    **fetch_user_input**

    Fetch and normalize template values.

    Explicit arguments bypass interactive prompts. If a role or company value
    is omitted or blank, the corresponding configured default is used. When the
    healthcare argument is omitted, the user is prompted until ``y`` or ``n`` is
    entered.

    :param role: Optional role input.
    :param company: Optional company input.
    :param healthcare: Optional healthcare flag.
    :return: A tuple containing the normalized role, company, and healthcare flag.
    """

    _, app_config = load_config()
    input_role = role.strip() if role is not None else input("Enter Role: ").strip()
    input_role = input_role or app_config.default_role

    input_company = (
        company.strip() if company is not None else input("Enter Company: ").strip()
    )
    input_company = input_company or app_config.default_company

    if healthcare is not None:
        healthcare_flag = healthcare
    else:
        while True:
            answer = input("Is Healthcare [y/n]: ").strip().lower()
            if answer in {"y", "yes"}:
                healthcare_flag = True
                break
            if answer in {"n", "no", ""}:
                healthcare_flag = False
                break
            print("Please enter y or n.")

    logger.info("Prepared template values: role=%r, company=%r, healthcare=%r",
                input_role, input_company, healthcare_flag)
    return input_role, input_company, healthcare_flag


def token_replacer(
    paragraphs: Iterable,
    substitutions: Mapping[str, str],
) -> set[str]:
    """
    **token_replacer**

    Replace placeholders in document paragraph runs.

    Runs are used rather than replacing text only at the paragraph level so
    replacements preserve the surrounding formatting of each run. A replacement
    is considered found when at least one matching run is updated.

    :param paragraphs: Document paragraphs or a paragraph slice to search.
    :param substitutions: Mapping of placeholder text to replacement text.
    :return: A set of placeholders that were not found in the supplied paragraphs.
    """
    remaining = set(substitutions)
    for paragraph in paragraphs:
        for run in paragraph.runs:
            for token, replacement in substitutions.items():
                if token in run.text:
                    run.text = run.text.replace(token, replacement)
                    remaining.discard(token)
    return remaining


def set_document_properties(
    document: DocumentType,
    app_config: AppConfig
) -> None:
    """
    **set_document_properties**

    Set identifying metadata on a generated cover letter.

    :param document: DOCX document whose core properties will be updated.
    :param app_config: Configuration containing the author and category values.
    :return: ``None``.
    """
    document.core_properties.author = app_config.author
    document.core_properties.category = app_config.category


def apply_body_format(
    paragraphs: Iterable,
    font_name: str = "Calibri",
    font_size: float = 12,
) -> None:
    """
    **apply_body_format**

    Apply a consistent font and size to body paragraphs.

    Formatting is applied to both paragraph styles and individual runs so it
    remains consistent when the template contains mixed run formatting.

    :param paragraphs: Body paragraphs to format.
    :param font_name: Font family to apply.
    :param font_size: Font size in points.
    :return: ``None``.
    """
    size = Pt(font_size)
    for paragraph in paragraphs:
        paragraph.style.font.name = font_name
        paragraph.style.font.size = size
        for run in paragraph.runs:
            run.font.name = font_name
            run.font.size = size


def fill_template(
    source: Path,
    destination: Path,
    role: str | None = None,
    company: str | None = None,
    healthcare: bool | None = None,
) -> Path:
    """
    **fill_template**

    Fill a DOCX template and save a generated copy.

    The function loads document metadata and body-range settings from the
    application configuration, collects user values, replaces placeholders,
    applies body formatting, and writes the generated document.

    :param source: Path to the source DOCX template.
    :param destination: Path for the generated DOCX file.
    :param role: Optional role value, bypassing the role prompt.
    :param company: Optional company value, bypassing the company prompt.
    :param healthcare: Optional healthcare selection; prompt when omitted.
    :return: The path where the filled document was saved.
    :raises FileNotFoundError: If ``source`` does not exist.
    :raises OSError: If the destination cannot be created or the document cannot be saved.
    :raises ValueError: If the source file is not a valid DOCX document.
    """
    if not source.is_file():
        raise FileNotFoundError(f"Template not found: {source}")

    _, app_config = load_config()
    try:
        document = Document(str(source))
    except (PackageNotFoundError, InvalidXmlError, zipfile.BadZipFile) as error:
        raise ValueError(f"Template is not a valid DOCX document: {source}") from error
    set_document_properties(document, app_config)

    paragraphs = document.paragraphs
    body = (
        paragraphs[app_config.body_start:app_config.body_end]
        if len(paragraphs) >= app_config.body_end
        else paragraphs
    )

    input_role, input_company, healthcare_flag = fetch_user_input(
        role=role,
        company=company,
        healthcare=healthcare,
    )
    healthcare_snippet = app_config.healthcare_snippet if healthcare_flag else ""

    substitutions = {
        "[Role]": input_role,
        "[Company]": input_company,
        "[Healthcare]": healthcare_snippet,
    }
    remaining = token_replacer(body, substitutions)
    if remaining:
        logger.warning("Tokens not found in the document body: %s", sorted(remaining))

    apply_body_format(body, app_config.font_name, app_config.font_size)
    destination.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(destination))
    logger.info("Saved filled cover letter: %s", destination)
    return destination


def find_soffice(
    app_config: AppConfig
) -> list[str] | None:
    """
    **find_soffice**

    Find a LibreOffice executable available for PDF conversion.

    Resolution follows the configured executable path, the system ``PATH``,
    common Windows installation directories, and WSL's LibreOffice binary.

    :param app_config: Configuration containing the optional LibreOffice path.
    :return: Command-prefix components for LibreOffice, or ``None`` if unavailable.
    """
    if app_config.soffice_path:
        configured = resolve_configured_path(
            app_config.soffice_path,
            APP_ROOT / app_config.soffice_path,
        )
        if configured.is_file():
            return [str(configured)]

    executable = shutil.which("soffice")
    if executable:
        return [executable]

    for candidate in (
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    ):
        if candidate.is_file():
            return [str(candidate)]

    executable = shutil.which("wsl")
    if executable:
        return [executable, "/usr/lib/libreoffice/program/soffice"]
    return None


def convert_to_pdf(
    docx_path: Path,
    pdf_path: Path
) -> Path:
    """
    **convert_to_pdf**

    Convert a DOCX document to PDF using LibreOffice.

    The configured conversion timeout is applied to the subprocess. LibreOffice
    produces the PDF beside the source document; it is moved or renamed to
    ``pdf_path`` when necessary.

    :param docx_path: Path to the source DOCX document.
    :param pdf_path: Desired destination for the PDF file.
    :return: The normalized PDF destination path.
    :raises FileNotFoundError: If ``docx_path`` does not exist.
    :raises RuntimeError: If LibreOffice is unavailable or does not create a PDF.
    :raises subprocess.SubprocessError: If conversion fails or exceeds its timeout.
    """
    if not docx_path.is_file():
        raise FileNotFoundError(f"DOCX file not found: {docx_path}")

    _, app_config = load_config()
    soffice = find_soffice(app_config)
    if not soffice:
        raise RuntimeError(
            "LibreOffice was not found. Install LibreOffice or add soffice to PATH."
        )

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    command = [
        *soffice,
        "--headless",
        "--convert-to",
        "pdf:writer_pdf_Export",
        "--outdir",
        str(pdf_path.parent),
        str(docx_path),
    ]
    try:
        subprocess.run(
            command,
            check=True,
            capture_output=True,
            text=True,
            timeout=app_config.conversion_timeout,
        )
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() if isinstance(error.stderr, str) else ""
        message = f"LibreOffice conversion failed with exit code {error.returncode}"
        if detail:
            message = f"{message}: {detail}"
        raise RuntimeError(message) from error
    except subprocess.TimeoutExpired as error:
        raise RuntimeError(
            f"LibreOffice conversion exceeded the "
            f"{app_config.conversion_timeout:g}-second timeout."
        ) from error
    except OSError as error:
        raise RuntimeError(
            f"Unable to start LibreOffice at {soffice[0]}: {error}"
        ) from error

    generated_pdf = pdf_path.parent / f"{docx_path.stem}.pdf"
    if not generated_pdf.is_file():
        raise RuntimeError(f"LibreOffice did not create the expected PDF: {generated_pdf}")
    if generated_pdf != pdf_path:
        generated_pdf.replace(pdf_path)
    return pdf_path


def generate_cover_letter(
    args: argparse.Namespace
) -> int:
    """
    **generate_cover_letter**

    Generate a cover letter based on the provided arguments.

    The template and destination paths come from configuration unless overridden
    by CLI arguments. When PDF output is requested, the document is converted
    and optionally copied to a configured or CLI-selected final directory.

    :param args: Parsed command-line arguments.
    :return: Exit status ``0`` after successful generation.
    :raises FileNotFoundError: If the source template is unavailable.
    :raises OSError: If output files or directories cannot be written.
    :raises RuntimeError: If LibreOffice conversion fails.
    :raises subprocess.SubprocessError: If an external conversion process fails.
    """
    _, app_config = load_config()
    template = args.template or (
        app_config.source_dir / app_config.source_name
        if app_config.source_name
        else DEFAULT_TEMPLATE
    )
    destination = args.output or (
        app_config.destination_dir / app_config.destination_name
        if app_config.destination_name
        else app_config.destination_dir / "CoverLetter.docx"
    )

    filled_path = fill_template(
        template,
        destination,
        role=args.role,
        company=args.company,
        healthcare=args.healthcare,
    )

    if args.pdf:
        pdf_path = filled_path.with_suffix(".pdf")
        converted_path = convert_to_pdf(filled_path, pdf_path)
        logger.info("Saved PDF: %s", converted_path)

        if args.final_dir:
            final_dir = args.final_dir
        else:
            final_dir = app_config.pdf_dir

        final_dir.mkdir(parents=True, exist_ok=True)
        final_path = final_dir / converted_path.name
        shutil.copy2(converted_path, final_path)
        logger.info("Copied PDF to: %s", final_path)

    return 0


def parse_args() -> argparse.Namespace:
    """
    **parse_args**

    Build the command-line parser and collect user arguments.

    :return: Parsed arguments for template paths, document values, PDF output,
        and the final PDF directory.
    """
    parser = argparse.ArgumentParser(
        description="Fill a DOCX cover-letter template."
    )
    parser.add_argument("--template", type=Path, help="Path to the DOCX template.")
    parser.add_argument("--output", type=Path, help="Path for the filled DOCX file.")
    parser.add_argument("--role", help="Role to insert into the template.")
    parser.add_argument("--company", help="Company to insert into the template.")
    parser.add_argument(
        "--healthcare",
        action=argparse.BooleanOptionalAction,
        help="Include or omit the healthcare snippet.",
    )
    parser.add_argument(
        "--pdf",
        action="store_true",
        help="Convert the filled DOCX file to PDF.",
    )
    parser.add_argument(
        "--final-dir",
        type=Path,
        help="Destination directory for the generated PDF.",
    )
    return parser.parse_args()


def main() -> int:
    """
    **main**

    Execute the application and translate operational failures into an exit code.

    Successful execution returns ``0``. Configuration, input, filesystem, and
    conversion failures are logged and return ``1``. A keyboard interruption
    returns ``130``.

    :return: Process exit status.
    """
    args = parse_args()
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s - %(message)s",
    )
    try:
        _, app_config = load_config()
        configure_logging(app_config)
        return generate_cover_letter(args)
    except KeyboardInterrupt:
        logger.warning("Cover letter generation was interrupted.")
        return 130
    except (
        EOFError,
        OSError,
        RuntimeError,
        subprocess.SubprocessError,
        ValueError,
    ) as error:
        logger.error("Cover letter generation failed: %s", error)
        return 1


if __name__ == "__main__":
    sys.exit(main())

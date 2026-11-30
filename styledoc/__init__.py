"""StyleDoc – überträgt den Stil einer Word-Vorlage hart auf ein Word-Dokument."""

from pathlib import Path

APP_NAME = "StyleDoc"
APP_ICON = Path(__file__).absolute().parent / "resources" / "styledoc.ico"

# AUTOBUILD.py schreibt für jeden Build build_version.py neben StyleDoc.py. Eine
# Arbeitskopie hat keine; die Version heißt dann "dev".
try:
    import build_version as _build
    APP_VERSION, BUILD_TIME, COMMIT_URL = _build.VERSION, _build.BUILD_TIME, _build.COMMIT_URL
except ImportError:
    APP_VERSION, BUILD_TIME, COMMIT_URL = "dev", "", ""

from .engine import Options, Report, transfer  # noqa: E402 - nach den Konstanten
from .template import Template, TemplateError  # noqa: E402

__all__ = ["APP_ICON", "APP_NAME", "APP_VERSION", "Options", "Report", "Template",
           "TemplateError", "transfer"]

"""StyleDoc – überträgt den Stil einer Word-Vorlage hart auf ein Word-Dokument."""

from .engine import Options, Report, transfer
from .template import Template, TemplateError

__all__ = ["Options", "Report", "Template", "TemplateError", "transfer"]
__version__ = "1.0.0"

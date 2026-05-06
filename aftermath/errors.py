class AfterMathError(Exception):
    """Base exception for AfterMath failures."""


class ConversionError(AfterMathError):
    """Raised when a formula cannot be converted safely."""


class DocxPatchError(AfterMathError):
    """Raised when a DOCX file cannot be patched safely."""

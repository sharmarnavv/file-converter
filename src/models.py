"""Core data models for the PPT to PDF conversion tool."""

from dataclasses import dataclass
from typing import Optional


@dataclass
class ConversionResult:
    """Represents the outcome of a conversion operation.
    
    Attributes:
        input_path: Path to the input PPT/PPTX file
        output_path: Path where the PDF was saved (or would be saved)
        success: Whether the conversion succeeded
        error_message: Error description if conversion failed
        duration: Time taken for conversion in seconds
    """
    input_path: str
    output_path: str
    success: bool
    error_message: Optional[str]
    duration: float


@dataclass
class ConversionJob:
    """Represents a single conversion task to be executed.
    
    Attributes:
        input_path: Path to the input PPT/PPTX file
        output_path: Path where the PDF should be saved
        job_id: Unique identifier for this conversion job
    """
    input_path: str
    output_path: str
    job_id: int


@dataclass
class ValidationResult:
    """Represents the result of validation checks.
    
    Attributes:
        valid: Whether the validation passed
        message: Description of validation result or error
        libreoffice_path: Path to LibreOffice executable if found
    """
    valid: bool
    message: str
    libreoffice_path: Optional[str] = None

"""Validation module for LibreOffice detection and input/output path validation."""

import os
import platform
import shutil
from pathlib import Path
from typing import List, Optional

from .models import ValidationResult
from .errors import ErrorFormatter


def _get_platform_libreoffice_paths() -> List[str]:
    """Get platform-specific potential LibreOffice installation paths.
    
    Returns:
        List of potential LibreOffice executable paths for the current platform
    """
    system = platform.system()
    
    if system == "Linux":
        return [
            "/usr/bin/soffice",
            "/usr/local/bin/soffice",
            "/opt/libreoffice/program/soffice",
        ]
    elif system == "Darwin":  # macOS
        return [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            "/usr/local/bin/soffice",
        ]
    elif system == "Windows":
        return [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            r"D:\files\LibreOffice\program\soffice.exe"
        ]
    else:
        return []


def _get_installation_instructions() -> str:
    """Get platform-specific LibreOffice installation instructions.
    
    Returns:
        Installation instructions for the current platform
    """
    system = platform.system()
    
    if system == "Linux":
        return (
            "Install LibreOffice using your package manager:\n"
            "  Ubuntu/Debian: sudo apt-get install libreoffice\n"
            "  Fedora: sudo dnf install libreoffice\n"
            "  Arch: sudo pacman -S libreoffice-fresh\n"
            "Or download from: https://www.libreoffice.org/download/"
        )
    elif system == "Darwin":  # macOS
        return (
            "Install LibreOffice:\n"
            "  Using Homebrew: brew install --cask libreoffice\n"
            "Or download from: https://www.libreoffice.org/download/"
        )
    elif system == "Windows":
        return (
            "Download and install LibreOffice from:\n"
            "  https://www.libreoffice.org/download/\n"
            "Make sure to install it in the default location."
        )
    else:
        return "Download LibreOffice from: https://www.libreoffice.org/download/"


def validate_libreoffice() -> ValidationResult:
    """Check if LibreOffice is installed and accessible.
    
    This function checks for LibreOffice in the system PATH first,
    then checks platform-specific installation paths.
    
    Returns:
        ValidationResult with installation status and LibreOffice path if found
    """
    # First, check if 'soffice' is in PATH
    soffice_path = shutil.which("soffice")
    if soffice_path:
        return ValidationResult(
            valid=True,
            message="LibreOffice found in system PATH",
            libreoffice_path=soffice_path
        )
    
    # Check platform-specific paths
    platform_paths = _get_platform_libreoffice_paths()
    for path in platform_paths:
        if os.path.isfile(path) and os.access(path, os.X_OK):
            return ValidationResult(
                valid=True,
                message=f"LibreOffice found at {path}",
                libreoffice_path=path
            )
    
    # LibreOffice not found - use formatted error message
    error_message = ErrorFormatter.libreoffice_not_found_error()
    return ValidationResult(
        valid=False,
        message=error_message,
        libreoffice_path=None
    )


def validate_input_path(path: str) -> ValidationResult:
    """Verify that the input path exists and is accessible.
    
    Args:
        path: File or directory path to validate
        
    Returns:
        ValidationResult indicating whether the path is valid
    """
    if not path:
        error_message = ErrorFormatter.format_error(
            error="Invalid input",
            details="Input path cannot be empty",
            suggestion="Provide a valid file or directory path"
        )
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    path_obj = Path(path)
    
    # Check if path exists
    if not path_obj.exists():
        if path_obj.suffix in {'.ppt', '.pptx', '.PPT', '.PPTX'}:
            error_message = ErrorFormatter.file_not_found_error(path)
        else:
            error_message = ErrorFormatter.directory_not_found_error(path)
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    # Check if path is readable
    if not os.access(path, os.R_OK):
        error_message = ErrorFormatter.permission_denied_error(path, "read")
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    # Validate it's either a file or directory
    if not (path_obj.is_file() or path_obj.is_dir()):
        error_message = ErrorFormatter.format_error(
            error="Invalid input path",
            details=f"Path is neither a file nor a directory: {path}",
            suggestion="Provide a valid file or directory path"
        )
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    return ValidationResult(
        valid=True,
        message=f"Input path is valid: {path}",
        libreoffice_path=None
    )


def validate_output_path(path: str) -> ValidationResult:
    """Verify that the output path is writable.
    
    For file paths, checks if the parent directory is writable.
    For directory paths, checks if the directory exists and is writable,
    or if the parent directory is writable (so it can be created).
    
    Args:
        path: Output file or directory path to validate
        
    Returns:
        ValidationResult indicating whether the path is writable
    """
    if not path:
        error_message = ErrorFormatter.format_error(
            error="Invalid output",
            details="Output path cannot be empty",
            suggestion="Provide a valid output directory path"
        )
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    path_obj = Path(path)
    
    # If path exists
    if path_obj.exists():
        # Check if it's writable
        if not os.access(path, os.W_OK):
            error_message = ErrorFormatter.permission_denied_error(path, "write")
            return ValidationResult(
                valid=False,
                message=error_message,
                libreoffice_path=None
            )
        
        # If it's a file, check if parent directory is writable
        if path_obj.is_file():
            parent_dir = path_obj.parent
            if not os.access(parent_dir, os.W_OK):
                error_message = ErrorFormatter.permission_denied_error(str(parent_dir), "write")
                return ValidationResult(
                    valid=False,
                    message=error_message,
                    libreoffice_path=None
                )
        
        return ValidationResult(
            valid=True,
            message=f"Output path is writable: {path}",
            libreoffice_path=None
        )
    
    # Path doesn't exist - check if parent directory is writable
    parent_dir = path_obj.parent
    
    # If parent doesn't exist, keep going up until we find an existing directory
    while not parent_dir.exists() and parent_dir != parent_dir.parent:
        parent_dir = parent_dir.parent
    
    if not parent_dir.exists():
        error_message = ErrorFormatter.format_error(
            error="Invalid output path",
            details=f"Cannot determine writable parent directory for: {path}",
            suggestion="Ensure the parent directory exists or provide a different output path"
        )
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    if not os.access(parent_dir, os.W_OK):
        error_message = ErrorFormatter.permission_denied_error(str(parent_dir), "write")
        return ValidationResult(
            valid=False,
            message=error_message,
            libreoffice_path=None
        )
    
    return ValidationResult(
        valid=True,
        message=f"Output path is valid (parent directory is writable): {path}",
        libreoffice_path=None
    )

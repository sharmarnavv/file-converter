"""Error handling and formatting module for user-friendly error messages."""

import platform
from typing import Optional


class ErrorFormatter:
    """Formats error messages with ERROR/Details/Suggestion structure."""
    
    @staticmethod
    def format_error(
        error: str,
        details: str,
        suggestion: Optional[str] = None
    ) -> str:
        """Format an error message with consistent structure.
        
        Args:
            error: Brief error description
            details: Specific information about the error
            suggestion: Optional actionable suggestion to fix the issue
            
        Returns:
            Formatted error message string
        """
        lines = [
            f"ERROR: {error}",
            f"Details: {details}"
        ]
        
        if suggestion:
            lines.append(f"Suggestion: {suggestion}")
        
        return "\n".join(lines)
    
    @staticmethod
    def get_libreoffice_installation_instructions() -> str:
        """Get platform-specific LibreOffice installation instructions.
        
        Returns:
            Installation instructions for the current platform
        """
        system = platform.system()
        
        if system == "Linux":
            return (
                "Install LibreOffice using your package manager:\n"
                "  • Ubuntu/Debian: sudo apt-get install libreoffice\n"
                "  • Fedora: sudo dnf install libreoffice\n"
                "  • Arch: sudo pacman -S libreoffice-fresh\n"
                "Or download from: https://www.libreoffice.org/download/"
            )
        elif system == "Darwin":  # macOS
            return (
                "Install LibreOffice:\n"
                "  • Using Homebrew: brew install --cask libreoffice\n"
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
    
    @staticmethod
    def libreoffice_not_found_error() -> str:
        """Generate error message for missing LibreOffice installation.
        
        Returns:
            Formatted error message with installation instructions
        """
        instructions = ErrorFormatter.get_libreoffice_installation_instructions()
        return ErrorFormatter.format_error(
            error="LibreOffice not found",
            details="Could not locate LibreOffice executable in system PATH or standard installation locations",
            suggestion=instructions
        )
    
    @staticmethod
    def file_not_found_error(path: str) -> str:
        """Generate error message for file not found.
        
        Args:
            path: The file path that was not found
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="File not found",
            details=f"The specified file does not exist: {path}",
            suggestion="Check the file path and ensure the file exists"
        )
    
    @staticmethod
    def directory_not_found_error(path: str) -> str:
        """Generate error message for directory not found.
        
        Args:
            path: The directory path that was not found
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Directory not found",
            details=f"The specified directory does not exist: {path}",
            suggestion="Check the directory path and ensure it exists"
        )
    
    @staticmethod
    def permission_denied_error(path: str, operation: str = "access") -> str:
        """Generate error message for permission denied.
        
        Args:
            path: The file or directory path with permission issues
            operation: The operation that was denied (e.g., "read", "write", "access")
            
        Returns:
            Formatted error message
        """
        system = platform.system()
        
        if system == "Windows":
            suggestion = (
                "Check file/folder permissions in Properties > Security tab. "
                "You may need administrator privileges."
            )
        else:
            suggestion = (
                f"Check file permissions with 'ls -l {path}'. "
                f"You may need to use 'chmod' to grant {operation} permissions or run with appropriate privileges."
            )
        
        return ErrorFormatter.format_error(
            error="Permission denied",
            details=f"Insufficient permissions to {operation}: {path}",
            suggestion=suggestion
        )
    
    @staticmethod
    def no_files_found_error(path: str, recursive: bool = False) -> str:
        """Generate error message when no PowerPoint files are found.
        
        Args:
            path: The directory that was searched
            recursive: Whether recursive search was enabled
            
        Returns:
            Formatted error message
        """
        search_type = "recursively" if recursive else "in"
        return ErrorFormatter.format_error(
            error="No PowerPoint files found",
            details=f"No .ppt or .pptx files found {search_type}: {path}",
            suggestion=(
                "Ensure the directory contains PowerPoint files with .ppt or .pptx extensions. "
                "Use --recursive flag to search subdirectories."
            )
        )
    
    @staticmethod
    def invalid_file_extension_error(path: str) -> str:
        """Generate error message for invalid file extension.
        
        Args:
            path: The file with invalid extension
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Invalid file type",
            details=f"File does not have a valid PowerPoint extension (.ppt or .pptx): {path}",
            suggestion="Ensure the input file is a PowerPoint presentation with .ppt or .pptx extension"
        )
    
    @staticmethod
    def conversion_failed_error(
        input_path: str,
        error_details: str,
        is_corrupted: bool = False
    ) -> str:
        """Generate error message for conversion failure.
        
        Args:
            input_path: The file that failed to convert
            error_details: Specific error details from LibreOffice
            is_corrupted: Whether the file appears to be corrupted
            
        Returns:
            Formatted error message
        """
        if is_corrupted:
            suggestion = (
                "The file may be corrupted or in an unsupported format. "
                "Try opening it in PowerPoint/LibreOffice to verify it's valid."
            )
        else:
            suggestion = (
                "Ensure the file is a valid PowerPoint presentation. "
                "Check LibreOffice logs for more details."
            )
        
        return ErrorFormatter.format_error(
            error="Conversion failed",
            details=f"Failed to convert {input_path}: {error_details}",
            suggestion=suggestion
        )
    
    @staticmethod
    def timeout_error(input_path: str, timeout_seconds: int = 300) -> str:
        """Generate error message for conversion timeout.
        
        Args:
            input_path: The file that timed out
            timeout_seconds: The timeout duration in seconds
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Conversion timeout",
            details=f"Conversion of {input_path} exceeded {timeout_seconds} seconds",
            suggestion=(
                "The file may be too large or complex. "
                "Try converting it manually with LibreOffice to verify it works."
            )
        )
    
    @staticmethod
    def output_directory_creation_error(path: str, error_details: str) -> str:
        """Generate error message for output directory creation failure.
        
        Args:
            path: The directory that couldn't be created
            error_details: Specific error details
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Cannot create output directory",
            details=f"Failed to create directory {path}: {error_details}",
            suggestion="Check parent directory permissions and available disk space"
        )
    
    @staticmethod
    def disk_space_error(path: str) -> str:
        """Generate error message for insufficient disk space.
        
        Args:
            path: The path where disk space is insufficient
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Insufficient disk space",
            details=f"Not enough disk space available at: {path}",
            suggestion="Free up disk space or choose a different output location"
        )
    
    @staticmethod
    def unexpected_error(error_details: str) -> str:
        """Generate error message for unexpected errors.
        
        Args:
            error_details: Details about the unexpected error
            
        Returns:
            Formatted error message
        """
        return ErrorFormatter.format_error(
            error="Unexpected error occurred",
            details=error_details,
            suggestion="Please report this issue with the error details above"
        )

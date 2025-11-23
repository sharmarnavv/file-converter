"""File discovery and path management module for PPT to PDF conversion."""

import os
from pathlib import Path
from typing import List, Optional


def is_ppt_file(path: str) -> bool:
    """Check if a file has a valid PowerPoint extension.
    
    Valid extensions are: .ppt, .pptx, .PPT, .PPTX
    
    Args:
        path: File path to check
        
    Returns:
        True if the file has a valid PPT/PPTX extension, False otherwise
    """
    if not path:
        return False
    
    valid_extensions = {'.ppt', '.pptx', '.PPT', '.PPTX'}
    path_obj = Path(path)
    return path_obj.suffix in valid_extensions


def find_ppt_files(path: str, recursive: bool = False) -> List[str]:
    """Find all PowerPoint files in the given path.
    
    If path is a file, returns a list containing just that file (if it's a valid PPT file).
    If path is a directory, searches for all PPT/PPTX files within it.
    
    Args:
        path: File or directory path to search
        recursive: If True, recursively search subdirectories
        
    Returns:
        List of absolute paths to PPT/PPTX files found
    """
    path_obj = Path(path)
    ppt_files = []
    
    # If it's a file, check if it's a valid PPT file
    if path_obj.is_file():
        if is_ppt_file(str(path_obj)):
            return [str(path_obj.absolute())]
        else:
            return []
    
    # If it's a directory, search for PPT files
    if path_obj.is_dir():
        if recursive:
            # Recursively search all subdirectories
            for root, dirs, files in os.walk(path_obj):
                for file in files:
                    file_path = Path(root) / file
                    if is_ppt_file(str(file_path)):
                        ppt_files.append(str(file_path.absolute()))
        else:
            # Only search the immediate directory
            for item in path_obj.iterdir():
                if item.is_file() and is_ppt_file(str(item)):
                    ppt_files.append(str(item.absolute()))
    
    return sorted(ppt_files)


def generate_output_path(input_path: str, output_dir: Optional[str] = None) -> str:
    """Generate the output PDF path for a given input file.
    
    If output_dir is specified, the PDF will be saved there with the same filename
    but with a .pdf extension. If output_dir is None, the PDF will be saved in the
    same directory as the input file.
    
    Args:
        input_path: Path to the input PPT/PPTX file
        output_dir: Optional directory where the PDF should be saved
        
    Returns:
        Absolute path where the output PDF should be saved
    """
    input_path_obj = Path(input_path)
    
    # Get the base filename without extension
    base_name = input_path_obj.stem
    
    # Determine the output directory
    if output_dir is not None:
        output_directory = Path(output_dir)
    else:
        # Use the same directory as the input file
        output_directory = input_path_obj.parent
    
    # Construct the output path with .pdf extension
    output_path = output_directory / f"{base_name}.pdf"
    
    return str(output_path.absolute())

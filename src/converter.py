"""Core conversion logic for PPT to PDF using LibreOffice."""

import multiprocessing
import os
import platform
import shutil
import subprocess
import time
from pathlib import Path
from typing import List, Optional

from .models import ConversionJob, ConversionResult
from .errors import ErrorFormatter


def get_libreoffice_command() -> Optional[str]:
    """Detect and return the LibreOffice executable path.
    
    Checks the system PATH first, then falls back to platform-specific
    installation paths.
    
    Returns:
        Path to the LibreOffice executable, or None if not found
    """
    # First, check if 'soffice' is in PATH
    soffice_path = shutil.which("soffice")
    if soffice_path:
        return soffice_path
    
    # Check platform-specific paths
    system = platform.system()
    
    if system == "Linux":
        paths = [
            "/usr/bin/soffice",
            "/usr/local/bin/soffice",
            "/opt/libreoffice/program/soffice",
        ]
    elif system == "Darwin":  # macOS
        paths = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            "/usr/local/bin/soffice",
        ]
    elif system == "Windows":
        paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            r"D:\files\LibreOffice\program\soffice.exe"
        ]
    else:
        return None
    
    # Check each path
    for path in paths:
        if os.path.isfile(path) and os.access(path, os.X_OK):
            return path
    
    return None


def build_conversion_command(
    soffice_path: str,
    input_path: str,
    output_dir: str
) -> List[str]:
    """Build the LibreOffice conversion command.
    
    Constructs the command line arguments for invoking LibreOffice
    in headless mode to convert a file to PDF.
    
    Args:
        soffice_path: Path to the LibreOffice executable
        input_path: Path to the input PPT/PPTX file
        output_dir: Directory where the PDF should be saved
        
    Returns:
        List of command arguments suitable for subprocess
    """
    return [
        soffice_path,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        output_dir,
        input_path
    ]


def convert_file(input_path: str, output_path: str) -> ConversionResult:
    """Convert a PowerPoint file to PDF using LibreOffice.
    
    This function invokes LibreOffice in headless mode to perform the conversion.
    It measures the conversion duration and captures any errors that occur.
    
    Args:
        input_path: Path to the input PPT/PPTX file
        output_path: Path where the PDF should be saved
        
    Returns:
        ConversionResult with success status, error messages, and duration
    """
    start_time = time.time()
    
    # Get LibreOffice executable
    soffice_path = get_libreoffice_command()
    if not soffice_path:
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.libreoffice_not_found_error(),
            duration=duration
        )
    
    # Validate input file exists
    if not os.path.isfile(input_path):
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.file_not_found_error(input_path),
            duration=duration
        )
    
    # Check if input file is readable
    if not os.access(input_path, os.R_OK):
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.permission_denied_error(input_path, "read"),
            duration=duration
        )
    
    # Get the output directory
    output_path_obj = Path(output_path)
    output_dir = str(output_path_obj.parent.absolute())
    
    # Create output directory if it doesn't exist
    try:
        os.makedirs(output_dir, exist_ok=True)
    except PermissionError as e:
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.permission_denied_error(output_dir, "write"),
            duration=duration
        )
    except OSError as e:
        duration = time.time() - start_time
        error_msg = ErrorFormatter.output_directory_creation_error(output_dir, str(e))
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=error_msg,
            duration=duration
        )
    
    # Build the conversion command
    command = build_conversion_command(soffice_path, input_path, output_dir)
    
    # Execute the conversion
    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=300  # 5 minute timeout
        )
        
        duration = time.time() - start_time
        
        # Check if conversion was successful
        if result.returncode == 0:
            # Verify the output file was created
            if os.path.isfile(output_path):
                return ConversionResult(
                    input_path=input_path,
                    output_path=output_path,
                    success=True,
                    error_message=None,
                    duration=duration
                )
            else:
                # LibreOffice succeeded but file not found
                # This can happen if LibreOffice uses a different naming
                error_msg = ErrorFormatter.format_error(
                    error="Output file not created",
                    details=f"LibreOffice reported success but output file not found: {output_path}",
                    suggestion="The file may have been created with a different name. Check the output directory."
                )
                return ConversionResult(
                    input_path=input_path,
                    output_path=output_path,
                    success=False,
                    error_message=error_msg,
                    duration=duration
                )
        else:
            # Conversion failed - analyze error to determine if file is corrupted
            error_details = result.stderr.strip() if result.stderr else "Unknown error"
            if not error_details:
                error_details = result.stdout.strip() if result.stdout else "Conversion failed"
            
            # Check for common corruption indicators
            is_corrupted = any(indicator in error_details.lower() for indicator in [
                'corrupt', 'damaged', 'invalid', 'malformed', 'cannot open', 'read error'
            ])
            
            error_msg = ErrorFormatter.conversion_failed_error(
                input_path, error_details, is_corrupted
            )
            
            return ConversionResult(
                input_path=input_path,
                output_path=output_path,
                success=False,
                error_message=error_msg,
                duration=duration
            )
    
    except subprocess.TimeoutExpired:
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.timeout_error(input_path, 300),
            duration=duration
        )
    
    except PermissionError as e:
        duration = time.time() - start_time
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=ErrorFormatter.permission_denied_error(output_dir, "write"),
            duration=duration
        )
    
    except Exception as e:
        duration = time.time() - start_time
        error_msg = ErrorFormatter.unexpected_error(f"Error during conversion: {str(e)}")
        return ConversionResult(
            input_path=input_path,
            output_path=output_path,
            success=False,
            error_message=error_msg,
            duration=duration
        )


def _convert_job_worker(job: ConversionJob) -> ConversionResult:
    """Worker function for parallel conversion.
    
    This function is designed to be called by multiprocessing workers.
    It unpacks a ConversionJob and calls convert_file.
    
    Args:
        job: ConversionJob containing input/output paths
        
    Returns:
        ConversionResult from the conversion operation
    """
    return convert_file(job.input_path, job.output_path)


def convert_files_parallel(
    jobs: List[ConversionJob],
    workers: Optional[int] = None,
    show_progress: bool = True
) -> List[ConversionResult]:
    """Convert multiple PowerPoint files to PDF in parallel.
    
    Uses multiprocessing to distribute conversion jobs across multiple workers
    for improved performance. Each worker processes jobs independently, and
    failures in individual conversions do not affect other jobs.
    
    Args:
        jobs: List of ConversionJob objects to process
        workers: Number of parallel workers to use. If None, defaults to CPU count.
        show_progress: Whether to show a progress bar (requires tqdm)
        
    Returns:
        List of ConversionResult objects, one for each job, in the same order
        as the input jobs list.
    """
    # Handle edge case: empty job list
    if not jobs:
        return []
    
    # Handle edge case: single job - no need for parallelization
    if len(jobs) == 1:
        return [_convert_job_worker(jobs[0])]
    
    # Determine worker count
    if workers is None:
        workers = multiprocessing.cpu_count()
    else:
        # Ensure at least 1 worker
        workers = max(1, workers)
    
    # Limit workers to the number of jobs (no point having more workers than jobs)
    workers = min(workers, len(jobs))
    
    results = []
    
    try:
        # Try to import tqdm for progress bar
        if show_progress:
            try:
                from tqdm import tqdm
                use_tqdm = True
            except ImportError:
                use_tqdm = False
        else:
            use_tqdm = False
        
        # Create a process pool
        with multiprocessing.Pool(processes=workers) as pool:
            if use_tqdm:
                # Use imap for progress tracking with tqdm
                results = list(tqdm(
                    pool.imap(_convert_job_worker, jobs),
                    total=len(jobs),
                    desc="Converting",
                    unit="file"
                ))
            else:
                # Fallback to regular map
                results = pool.map(_convert_job_worker, jobs)
    
    except Exception as e:
        # If pool creation or execution fails, fall back to sequential processing
        # This ensures graceful degradation
        for job in jobs:
            try:
                result = _convert_job_worker(job)
                results.append(result)
            except Exception as job_error:
                # Even if a single job fails catastrophically, record it and continue
                results.append(ConversionResult(
                    input_path=job.input_path,
                    output_path=job.output_path,
                    success=False,
                    error_message=f"Worker exception: {str(job_error)}",
                    duration=0.0
                ))
    
    return results

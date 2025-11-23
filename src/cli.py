"""Command-line interface for the PPT to PDF conversion tool."""

import argparse
import sys
from typing import Optional

from .validator import validate_libreoffice, validate_input_path, validate_output_path
from .file_handler import find_ppt_files, generate_output_path, is_ppt_file
from .converter import convert_files_parallel
from .progress import ProgressTracker
from .models import ConversionJob
from .errors import ErrorFormatter


def parse_arguments() -> argparse.Namespace:
    """Parse and validate command-line arguments.
    
    Returns:
        Parsed arguments as an argparse.Namespace object
    """
    parser = argparse.ArgumentParser(
        prog='ppt2pdf',
        description='Convert PowerPoint files (PPT/PPTX) to PDF format using LibreOffice',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  ppt2pdf presentation.pptx
  ppt2pdf /path/to/presentations/ --output /path/to/pdfs/
  ppt2pdf folder/ --workers 8 --recursive
  ppt2pdf --check
        """
    )
    
    # Positional argument for input path (optional when using --check)
    parser.add_argument(
        'input',
        nargs='?',
        help='Input PowerPoint file or directory containing PPT/PPTX files'
    )
    
    # Output path option
    parser.add_argument(
        '--output', '-o',
        dest='output',
        help='Output directory for converted PDF files (default: same as input)'
    )
    
    # Worker count option
    parser.add_argument(
        '--workers', '-w',
        type=int,
        dest='workers',
        help='Number of parallel workers for batch conversion (default: CPU count)'
    )
    
    # Recursive search flag
    parser.add_argument(
        '--recursive', '-r',
        action='store_true',
        dest='recursive',
        help='Recursively search subdirectories for PPT/PPTX files'
    )
    
    # Verbose output flag
    parser.add_argument(
        '--verbose', '-v',
        action='store_true',
        dest='verbose',
        help='Enable verbose output with detailed conversion information'
    )
    
    # Check LibreOffice installation
    parser.add_argument(
        '--check',
        action='store_true',
        dest='check',
        help='Verify LibreOffice installation and exit'
    )
    
    args = parser.parse_args()
    
    # Validate arguments
    if not args.check and not args.input:
        parser.error('the following arguments are required: input (unless using --check)')
    
    if args.workers is not None and args.workers < 1:
        parser.error('--workers must be at least 1')
    
    return args


def main() -> int:
    """Main entry point for the CLI tool.
    
    Coordinates the entire conversion workflow:
    1. Parse and validate arguments
    2. Validate LibreOffice installation
    3. Discover files to convert
    4. Execute conversions (parallel or sequential)
    5. Display progress and results
    
    Returns:
        Exit code (0 for success, non-zero for errors)
    """
    try:
        # Parse command-line arguments
        args = parse_arguments()
        
        # Handle --check flag
        if args.check:
            print("Checking LibreOffice installation...")
            validation = validate_libreoffice()
            if validation.valid:
                print(f"✓ {validation.message}")
                if validation.libreoffice_path:
                    print(f"  Path: {validation.libreoffice_path}")
                return 0
            else:
                print(f"✗ {validation.message}")
                return 1
        
        # Validate LibreOffice installation
        if args.verbose:
            print("Validating LibreOffice installation...")
        
        libreoffice_validation = validate_libreoffice()
        if not libreoffice_validation.valid:
            print(libreoffice_validation.message)
            return 1
        
        if args.verbose:
            print(f"✓ LibreOffice found at: {libreoffice_validation.libreoffice_path}")
        
        # Validate input path
        if args.verbose:
            print(f"Validating input path: {args.input}")
        
        input_validation = validate_input_path(args.input)
        if not input_validation.valid:
            print(input_validation.message)
            return 1
        
        # Check if input is a single file with invalid extension
        from pathlib import Path
        input_path_obj = Path(args.input)
        if input_path_obj.is_file() and not is_ppt_file(args.input):
            print(ErrorFormatter.invalid_file_extension_error(args.input))
            return 1
        
        # Validate output path if specified
        if args.output:
            if args.verbose:
                print(f"Validating output path: {args.output}")
            
            output_validation = validate_output_path(args.output)
            if not output_validation.valid:
                print(output_validation.message)
                return 1
        
        # Discover files to convert
        if args.verbose:
            print(f"Discovering PowerPoint files (recursive={args.recursive})...")
        
        ppt_files = find_ppt_files(args.input, recursive=args.recursive)
        
        if not ppt_files:
            print(ErrorFormatter.no_files_found_error(args.input, args.recursive))
            return 1
        
        if args.verbose:
            print(f"Found {len(ppt_files)} file(s) to convert")
            for ppt_file in ppt_files:
                print(f"  - {ppt_file}")
        
        # Create conversion jobs
        jobs = []
        for idx, input_path in enumerate(ppt_files):
            output_path = generate_output_path(input_path, args.output)
            job = ConversionJob(
                input_path=input_path,
                output_path=output_path,
                job_id=idx
            )
            jobs.append(job)
        
        # Initialize progress tracker
        tracker = ProgressTracker(total=len(jobs))
        
        print(f"\nStarting conversion of {len(jobs)} file(s)...")
        if args.workers:
            print(f"Using {args.workers} parallel workers")
        
        # Execute conversions (tqdm will show progress if available)
        results = convert_files_parallel(jobs, workers=args.workers, show_progress=not args.verbose)
        
        # Update progress tracker with results
        for result in results:
            tracker.update(result)
            if args.verbose:
                if result.success:
                    print(f"\n✓ Converted: {result.input_path} -> {result.output_path} ({result.duration:.2f}s)")
                else:
                    print(f"\n✗ Failed: {result.input_path} - {result.error_message}")
        
        # Display final summary
        summary = tracker.summary()
        print(summary)
        
        # Return appropriate exit code
        if tracker.failed > 0:
            return 1
        else:
            return 0
    
    except KeyboardInterrupt:
        print("\n\n" + ErrorFormatter.format_error(
            error="Conversion interrupted",
            details="User cancelled operation (Ctrl+C)",
            suggestion="Run the command again to retry the conversion"
        ))
        return 130  # Standard exit code for SIGINT
    
    except Exception as e:
        print("\n" + ErrorFormatter.unexpected_error(str(e)))
        if args.verbose if 'args' in locals() else False:
            import traceback
            print("\nFull traceback:")
            traceback.print_exc()
        return 1


if __name__ == '__main__':
    sys.exit(main())

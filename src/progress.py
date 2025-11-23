"""Progress tracking and display for batch conversions."""

import sys
import time
from typing import List
from src.models import ConversionResult


class ProgressTracker:
    """Tracks and displays conversion progress for batch operations.
    
    Attributes:
        total: Total number of files to convert
        completed: Number of files processed so far
        successful: Number of successful conversions
        failed: Number of failed conversions
        results: List of all conversion results
        start_time: Timestamp when tracking started
        current_file: Name of file currently being processed
    """
    
    def __init__(self, total: int):
        """Initialize the progress tracker.
        
        Args:
            total: Total number of files to be converted
        """
        self.total = total
        self.completed = 0
        self.successful = 0
        self.failed = 0
        self.results: List[ConversionResult] = []
        self.start_time = time.time()
        self.current_file = ""
    
    def update(self, result: ConversionResult) -> None:
        """Record a conversion result and update progress.
        
        Args:
            result: The conversion result to record
        """
        self.results.append(result)
        self.completed += 1
        
        if result.success:
            self.successful += 1
        else:
            self.failed += 1
        
        # Extract filename from path for display
        import os
        self.current_file = os.path.basename(result.input_path)
    
    def display(self) -> None:
        """Render the current progress bar to console."""
        if self.total == 0:
            return
        
        # Calculate progress percentage
        percentage = (self.completed / self.total) * 100
        
        # Create progress bar (40 characters wide)
        bar_width = 40
        filled = int(bar_width * self.completed / self.total)
        bar = '█' * filled + '░' * (bar_width - filled)
        
        # Format the progress line
        progress_line = f"\rConverting: [{bar}] {self.completed}/{self.total} ({percentage:.0f}%)"
        
        # Add current file if available
        if self.current_file:
            progress_line += f" | Current: {self.current_file}"
        
        # Write to stdout without newline
        sys.stdout.write(progress_line)
        sys.stdout.flush()
    
    def summary(self) -> str:
        """Generate a final summary report.
        
        Returns:
            A formatted string containing the conversion summary
        """
        elapsed_time = time.time() - self.start_time
        
        summary_lines = [
            "\n\n" + "=" * 60,
            "Conversion Summary",
            "=" * 60,
            f"Total files processed: {self.completed}",
            f"Successful conversions: {self.successful}",
            f"Failed conversions: {self.failed}",
            f"Total time elapsed: {elapsed_time:.2f} seconds",
        ]
        
        # Add details about failures if any
        if self.failed > 0:
            summary_lines.append("\nFailed files:")
            for result in self.results:
                if not result.success:
                    summary_lines.append(f"  - {result.input_path}: {result.error_message}")
        
        summary_lines.append("=" * 60)
        
        return "\n".join(summary_lines)


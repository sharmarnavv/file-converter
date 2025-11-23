"""Unit tests for the progress tracking module."""

import unittest
import time
from src.progress import ProgressTracker
from src.models import ConversionResult


class TestProgressTracker(unittest.TestCase):
    """Test ProgressTracker functionality."""
    
    def test_initialization(self):
        """Test that ProgressTracker initializes correctly."""
        tracker = ProgressTracker(total=10)
        self.assertEqual(tracker.total, 10)
        self.assertEqual(tracker.completed, 0)
        self.assertEqual(tracker.successful, 0)
        self.assertEqual(tracker.failed, 0)
        self.assertEqual(len(tracker.results), 0)
    
    def test_update_with_successful_result(self):
        """Test updating tracker with a successful conversion."""
        tracker = ProgressTracker(total=5)
        result = ConversionResult(
            input_path="/path/to/file.pptx",
            output_path="/path/to/file.pdf",
            success=True,
            error_message=None,
            duration=2.5
        )
        
        tracker.update(result)
        
        self.assertEqual(tracker.completed, 1)
        self.assertEqual(tracker.successful, 1)
        self.assertEqual(tracker.failed, 0)
        self.assertEqual(len(tracker.results), 1)
    
    def test_update_with_failed_result(self):
        """Test updating tracker with a failed conversion."""
        tracker = ProgressTracker(total=5)
        result = ConversionResult(
            input_path="/path/to/file.pptx",
            output_path="/path/to/file.pdf",
            success=False,
            error_message="Conversion failed",
            duration=1.0
        )
        
        tracker.update(result)
        
        self.assertEqual(tracker.completed, 1)
        self.assertEqual(tracker.successful, 0)
        self.assertEqual(tracker.failed, 1)
        self.assertEqual(len(tracker.results), 1)
    
    def test_multiple_updates(self):
        """Test tracking multiple conversions."""
        tracker = ProgressTracker(total=3)
        
        # Add successful result
        tracker.update(ConversionResult(
            input_path="/path/to/file1.pptx",
            output_path="/path/to/file1.pdf",
            success=True,
            error_message=None,
            duration=2.0
        ))
        
        # Add failed result
        tracker.update(ConversionResult(
            input_path="/path/to/file2.pptx",
            output_path="/path/to/file2.pdf",
            success=False,
            error_message="Error",
            duration=1.0
        ))
        
        # Add another successful result
        tracker.update(ConversionResult(
            input_path="/path/to/file3.pptx",
            output_path="/path/to/file3.pdf",
            success=True,
            error_message=None,
            duration=3.0
        ))
        
        self.assertEqual(tracker.completed, 3)
        self.assertEqual(tracker.successful, 2)
        self.assertEqual(tracker.failed, 1)
    
    def test_summary_format(self):
        """Test that summary generates proper format."""
        tracker = ProgressTracker(total=2)
        
        tracker.update(ConversionResult(
            input_path="/path/to/file1.pptx",
            output_path="/path/to/file1.pdf",
            success=True,
            error_message=None,
            duration=2.0
        ))
        
        tracker.update(ConversionResult(
            input_path="/path/to/file2.pptx",
            output_path="/path/to/file2.pdf",
            success=False,
            error_message="Conversion error",
            duration=1.0
        ))
        
        summary = tracker.summary()
        
        # Check that summary contains expected information
        self.assertIn("Conversion Summary", summary)
        self.assertIn("Total files processed: 2", summary)
        self.assertIn("Successful conversions: 1", summary)
        self.assertIn("Failed conversions: 1", summary)
        self.assertIn("Total time elapsed:", summary)
        self.assertIn("Failed files:", summary)
        self.assertIn("/path/to/file2.pptx", summary)
        self.assertIn("Conversion error", summary)
    
    def test_summary_with_no_failures(self):
        """Test summary when all conversions succeed."""
        tracker = ProgressTracker(total=2)
        
        tracker.update(ConversionResult(
            input_path="/path/to/file1.pptx",
            output_path="/path/to/file1.pdf",
            success=True,
            error_message=None,
            duration=2.0
        ))
        
        tracker.update(ConversionResult(
            input_path="/path/to/file2.pptx",
            output_path="/path/to/file2.pdf",
            success=True,
            error_message=None,
            duration=1.5
        ))
        
        summary = tracker.summary()
        
        self.assertIn("Successful conversions: 2", summary)
        self.assertIn("Failed conversions: 0", summary)
        self.assertNotIn("Failed files:", summary)


if __name__ == "__main__":
    unittest.main()


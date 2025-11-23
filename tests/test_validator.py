"""Unit tests for the validator module."""

import os
import tempfile
import unittest
from pathlib import Path

from src.validator import (
    validate_libreoffice,
    validate_input_path,
    validate_output_path,
)


class TestValidateLibreOffice(unittest.TestCase):
    """Test LibreOffice detection."""
    
    def test_validate_libreoffice_returns_validation_result(self):
        """Test that validate_libreoffice returns a ValidationResult."""
        result = validate_libreoffice()
        self.assertIsNotNone(result)
        self.assertIsInstance(result.valid, bool)
        self.assertIsInstance(result.message, str)
        # libreoffice_path can be None or str
        if result.libreoffice_path is not None:
            self.assertIsInstance(result.libreoffice_path, str)


class TestValidateInputPath(unittest.TestCase):
    """Test input path validation."""
    
    def test_empty_path_is_invalid(self):
        """Test that empty path is rejected."""
        result = validate_input_path("")
        self.assertFalse(result.valid)
        self.assertIn("empty", result.message.lower())
    
    def test_nonexistent_path_is_invalid(self):
        """Test that non-existent path is rejected."""
        result = validate_input_path("/nonexistent/path/to/file.pptx")
        self.assertFalse(result.valid)
        self.assertIn("not exist", result.message.lower())
    
    def test_existing_file_is_valid(self):
        """Test that existing file is accepted."""
        with tempfile.NamedTemporaryFile(delete=False) as tmp:
            tmp_path = tmp.name
        
        try:
            result = validate_input_path(tmp_path)
            self.assertTrue(result.valid)
        finally:
            os.unlink(tmp_path)
    
    def test_existing_directory_is_valid(self):
        """Test that existing directory is accepted."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            result = validate_input_path(tmp_dir)
            self.assertTrue(result.valid)


class TestValidateOutputPath(unittest.TestCase):
    """Test output path validation."""
    
    def test_empty_path_is_invalid(self):
        """Test that empty path is rejected."""
        result = validate_output_path("")
        self.assertFalse(result.valid)
        self.assertIn("empty", result.message.lower())
    
    def test_writable_directory_is_valid(self):
        """Test that writable directory is accepted."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            result = validate_output_path(tmp_dir)
            self.assertTrue(result.valid)
    
    def test_writable_file_path_is_valid(self):
        """Test that path in writable directory is accepted."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            output_path = os.path.join(tmp_dir, "output.pdf")
            result = validate_output_path(output_path)
            self.assertTrue(result.valid)
    
    def test_existing_writable_file_is_valid(self):
        """Test that existing writable file is accepted."""
        with tempfile.NamedTemporaryFile(delete=False) as tmp:
            tmp_path = tmp.name
        
        try:
            result = validate_output_path(tmp_path)
            self.assertTrue(result.valid)
        finally:
            os.unlink(tmp_path)


if __name__ == "__main__":
    unittest.main()

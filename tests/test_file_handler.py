"""Unit tests for the file_handler module."""

import os
import tempfile
import unittest
from pathlib import Path

from src.file_handler import is_ppt_file, find_ppt_files, generate_output_path


class TestIsPptFile(unittest.TestCase):
    """Test cases for is_ppt_file function."""
    
    def test_valid_lowercase_ppt(self):
        """Test that .ppt extension is recognized."""
        self.assertTrue(is_ppt_file("presentation.ppt"))
    
    def test_valid_lowercase_pptx(self):
        """Test that .pptx extension is recognized."""
        self.assertTrue(is_ppt_file("presentation.pptx"))
    
    def test_valid_uppercase_ppt(self):
        """Test that .PPT extension is recognized."""
        self.assertTrue(is_ppt_file("presentation.PPT"))
    
    def test_valid_uppercase_pptx(self):
        """Test that .PPTX extension is recognized."""
        self.assertTrue(is_ppt_file("presentation.PPTX"))
    
    def test_invalid_extension(self):
        """Test that non-PPT extensions are rejected."""
        self.assertFalse(is_ppt_file("document.pdf"))
        self.assertFalse(is_ppt_file("document.docx"))
        self.assertFalse(is_ppt_file("document.txt"))
    
    def test_empty_string(self):
        """Test that empty string returns False."""
        self.assertFalse(is_ppt_file(""))
    
    def test_no_extension(self):
        """Test that files without extension return False."""
        self.assertFalse(is_ppt_file("presentation"))
    
    def test_path_with_directory(self):
        """Test that paths with directories work correctly."""
        self.assertTrue(is_ppt_file("/path/to/presentation.pptx"))
        self.assertFalse(is_ppt_file("/path/to/document.pdf"))


class TestFindPptFiles(unittest.TestCase):
    """Test cases for find_ppt_files function."""
    
    def setUp(self):
        """Create a temporary directory structure for testing."""
        self.temp_dir = tempfile.mkdtemp()
        self.temp_path = Path(self.temp_dir)
        
        # Create test files
        (self.temp_path / "file1.pptx").touch()
        (self.temp_path / "file2.ppt").touch()
        (self.temp_path / "file3.PPT").touch()
        (self.temp_path / "document.pdf").touch()
        (self.temp_path / "readme.txt").touch()
        
        # Create subdirectory with more files
        self.sub_dir = self.temp_path / "subdir"
        self.sub_dir.mkdir()
        (self.sub_dir / "nested1.pptx").touch()
        (self.sub_dir / "nested2.PPTX").touch()
        (self.sub_dir / "other.docx").touch()
    
    def tearDown(self):
        """Clean up temporary directory."""
        import shutil
        shutil.rmtree(self.temp_dir)
    
    def test_find_files_in_directory_non_recursive(self):
        """Test finding PPT files in a directory without recursion."""
        files = find_ppt_files(str(self.temp_path), recursive=False)
        
        # Should find 3 PPT files in the root directory
        self.assertEqual(len(files), 3)
        
        # Check that all found files are PPT files
        for file in files:
            self.assertTrue(is_ppt_file(file))
        
        # Check that subdirectory files are not included
        for file in files:
            self.assertNotIn("nested", file)
    
    def test_find_files_in_directory_recursive(self):
        """Test finding PPT files in a directory with recursion."""
        files = find_ppt_files(str(self.temp_path), recursive=True)
        
        # Should find 5 PPT files total (3 in root + 2 in subdir)
        self.assertEqual(len(files), 5)
        
        # Check that all found files are PPT files
        for file in files:
            self.assertTrue(is_ppt_file(file))
        
        # Check that subdirectory files are included
        nested_files = [f for f in files if "nested" in f]
        self.assertEqual(len(nested_files), 2)
    
    def test_find_single_file(self):
        """Test finding a single PPT file."""
        single_file = self.temp_path / "file1.pptx"
        files = find_ppt_files(str(single_file))
        
        self.assertEqual(len(files), 1)
        self.assertTrue(files[0].endswith("file1.pptx"))
    
    def test_find_single_non_ppt_file(self):
        """Test that non-PPT file returns empty list."""
        pdf_file = self.temp_path / "document.pdf"
        files = find_ppt_files(str(pdf_file))
        
        self.assertEqual(len(files), 0)
    
    def test_empty_directory(self):
        """Test finding files in an empty directory."""
        empty_dir = self.temp_path / "empty"
        empty_dir.mkdir()
        
        files = find_ppt_files(str(empty_dir))
        self.assertEqual(len(files), 0)
    
    def test_results_are_sorted(self):
        """Test that results are returned in sorted order."""
        files = find_ppt_files(str(self.temp_path), recursive=False)
        
        # Check that files are sorted
        self.assertEqual(files, sorted(files))


class TestGenerateOutputPath(unittest.TestCase):
    """Test cases for generate_output_path function."""
    
    def test_output_path_same_directory(self):
        """Test generating output path in the same directory as input."""
        input_path = "/path/to/presentation.pptx"
        output_path = generate_output_path(input_path)
        
        # Should be in the same directory with .pdf extension
        self.assertTrue(output_path.endswith("presentation.pdf"))
        # Check that the path contains the directory structure (platform-agnostic)
        self.assertIn("path", output_path)
        self.assertIn("to", output_path)
    
    def test_output_path_custom_directory(self):
        """Test generating output path in a custom directory."""
        input_path = "/path/to/presentation.pptx"
        output_dir = "/output/directory"
        output_path = generate_output_path(input_path, output_dir)
        
        # Should be in the specified directory with .pdf extension
        self.assertTrue(output_path.endswith("presentation.pdf"))
        # Check that the path contains the output directory (platform-agnostic)
        self.assertIn("output", output_path)
        self.assertIn("directory", output_path)
    
    def test_output_path_preserves_filename(self):
        """Test that the base filename is preserved."""
        input_path = "/path/to/my_presentation_2024.pptx"
        output_path = generate_output_path(input_path)
        
        self.assertTrue(output_path.endswith("my_presentation_2024.pdf"))
    
    def test_output_path_handles_ppt_extension(self):
        """Test that .ppt files are converted to .pdf."""
        input_path = "/path/to/old_format.ppt"
        output_path = generate_output_path(input_path)
        
        self.assertTrue(output_path.endswith("old_format.pdf"))
        self.assertFalse(output_path.endswith(".ppt.pdf"))
    
    def test_output_path_consistency(self):
        """Test that calling the function twice with same inputs produces same output."""
        input_path = "/path/to/presentation.pptx"
        output_dir = "/output"
        
        output1 = generate_output_path(input_path, output_dir)
        output2 = generate_output_path(input_path, output_dir)
        
        self.assertEqual(output1, output2)
    
    def test_output_path_with_relative_paths(self):
        """Test generating output path with relative paths."""
        input_path = "presentations/slide.pptx"
        output_path = generate_output_path(input_path)
        
        # Should still generate a valid path
        self.assertTrue(output_path.endswith("slide.pdf"))


if __name__ == "__main__":
    unittest.main()

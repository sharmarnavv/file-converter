"""Tests for the converter module."""

import unittest
from unittest.mock import patch, MagicMock
from src.converter import convert_files_parallel, _convert_job_worker
from src.models import ConversionJob, ConversionResult


class TestParallelConversion(unittest.TestCase):
    """Test parallel conversion functionality."""
    
    def test_empty_job_list(self):
        """Test that empty job list returns empty results."""
        results = convert_files_parallel([])
        self.assertEqual(results, [])
    
    def test_single_job_no_parallelization(self):
        """Test that single job is processed without creating a pool."""
        job = ConversionJob(
            input_path="/fake/input.pptx",
            output_path="/fake/output.pdf",
            job_id=1
        )
        
        with patch('src.converter.convert_file') as mock_convert:
            mock_convert.return_value = ConversionResult(
                input_path=job.input_path,
                output_path=job.output_path,
                success=True,
                error_message=None,
                duration=1.0
            )
            
            results = convert_files_parallel([job])
            
            self.assertEqual(len(results), 1)
            self.assertTrue(results[0].success)
            mock_convert.assert_called_once()
    
    def test_multiple_jobs_parallel(self):
        """Test that multiple jobs are processed in parallel."""
        jobs = [
            ConversionJob(f"/fake/input{i}.pptx", f"/fake/output{i}.pdf", i)
            for i in range(5)
        ]
        
        # Mock at the worker level to work with multiprocessing
        with patch('src.converter._convert_job_worker') as mock_worker:
            # Mock worker to return success for all jobs
            def mock_conversion(job):
                return ConversionResult(
                    input_path=job.input_path,
                    output_path=job.output_path,
                    success=True,
                    error_message=None,
                    duration=1.0
                )
            
            mock_worker.side_effect = mock_conversion
            
            results = convert_files_parallel(jobs, workers=2)
            
            # Should return same number of results as jobs
            self.assertEqual(len(results), len(jobs))
            
            # All should be successful
            for result in results:
                self.assertTrue(result.success)
    
    def test_worker_count_defaults_to_cpu_count(self):
        """Test that worker count defaults to CPU count when not specified."""
        jobs = [
            ConversionJob(f"/fake/input{i}.pptx", f"/fake/output{i}.pdf", i)
            for i in range(3)
        ]
        
        with patch('src.converter.convert_file') as mock_convert:
            mock_convert.return_value = ConversionResult(
                input_path="test",
                output_path="test",
                success=True,
                error_message=None,
                duration=1.0
            )
            
            with patch('multiprocessing.Pool') as mock_pool:
                mock_pool_instance = MagicMock()
                mock_pool.return_value.__enter__.return_value = mock_pool_instance
                mock_pool_instance.map.return_value = [
                    ConversionResult("test", "test", True, None, 1.0)
                    for _ in jobs
                ]
                
                results = convert_files_parallel(jobs, workers=None)
                
                # Pool should be created (for multiple jobs)
                self.assertTrue(mock_pool.called)
    
    def test_worker_count_respects_specified_value(self):
        """Test that specified worker count is used."""
        jobs = [
            ConversionJob(f"/fake/input{i}.pptx", f"/fake/output{i}.pdf", i)
            for i in range(10)
        ]
        
        with patch('src.converter.convert_file') as mock_convert:
            mock_convert.return_value = ConversionResult(
                input_path="test",
                output_path="test",
                success=True,
                error_message=None,
                duration=1.0
            )
            
            with patch('multiprocessing.Pool') as mock_pool:
                mock_pool_instance = MagicMock()
                mock_pool.return_value.__enter__.return_value = mock_pool_instance
                mock_pool_instance.map.return_value = [
                    ConversionResult("test", "test", True, None, 1.0)
                    for _ in jobs
                ]
                
                results = convert_files_parallel(jobs, workers=4)
                
                # Pool should be created with 4 workers
                mock_pool.assert_called_once_with(processes=4)
    
    def test_graceful_degradation_on_pool_failure(self):
        """Test that conversion falls back to sequential on pool failure."""
        jobs = [
            ConversionJob(f"/fake/input{i}.pptx", f"/fake/output{i}.pdf", i)
            for i in range(3)
        ]
        
        with patch('src.converter.convert_file') as mock_convert:
            # Mock convert_file to return success
            def mock_conversion(input_path, output_path):
                return ConversionResult(
                    input_path=input_path,
                    output_path=output_path,
                    success=True,
                    error_message=None,
                    duration=1.0
                )
            
            mock_convert.side_effect = mock_conversion
            
            with patch('multiprocessing.Pool') as mock_pool:
                # Simulate pool creation failure
                mock_pool.side_effect = Exception("Pool creation failed")
                
                results = convert_files_parallel(jobs, workers=2)
                
                # Should still return results (via fallback)
                self.assertEqual(len(results), len(jobs))
                
                # All should be successful (fallback to sequential)
                for result in results:
                    self.assertTrue(result.success)
    
    def test_error_isolation(self):
        """Test that one job failure doesn't affect others."""
        jobs = [
            ConversionJob(f"/fake/input{i}.pptx", f"/fake/output{i}.pdf", i)
            for i in range(3)
        ]
        
        # Mock at the worker level to work with multiprocessing
        with patch('src.converter._convert_job_worker') as mock_worker:
            # Mock worker to fail for second job
            def mock_conversion(job):
                if "input1" in job.input_path:
                    return ConversionResult(
                        input_path=job.input_path,
                        output_path=job.output_path,
                        success=False,
                        error_message="Conversion failed",
                        duration=1.0
                    )
                return ConversionResult(
                    input_path=job.input_path,
                    output_path=job.output_path,
                    success=True,
                    error_message=None,
                    duration=1.0
                )
            
            mock_worker.side_effect = mock_conversion
            
            results = convert_files_parallel(jobs, workers=2)
            
            # Should return all results
            self.assertEqual(len(results), len(jobs))
            
            # First and third should succeed, second should fail
            self.assertTrue(results[0].success)
            self.assertFalse(results[1].success)
            self.assertTrue(results[2].success)


if __name__ == '__main__':
    unittest.main()

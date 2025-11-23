"""Setup configuration for the PPT to PDF CLI tool."""

from setuptools import setup, find_packages
import os

# Read long description from README.md if it exists
long_description = "A command-line tool to convert PowerPoint files to PDF using LibreOffice"
if os.path.exists("README.md"):
    with open("README.md", "r", encoding="utf-8") as fh:
        long_description = fh.read()

setup(
    name="ppt-to-pdf-cli",
    version="1.0.0",
    author="PPT to PDF CLI Contributors",
    author_email="",
    description="A command-line tool to convert PowerPoint files to PDF using LibreOffice",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/yourusername/ppt-to-pdf-cli",
    packages=find_packages(),
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: End Users/Desktop",
        "Topic :: Office/Business",
        "Topic :: Utilities",
        "License :: OSI Approved :: MIT License",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.8",
        "Programming Language :: Python :: 3.9",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.11",
        "Programming Language :: Python :: 3.12",
        "Operating System :: OS Independent",
    ],
    python_requires=">=3.8",
    install_requires=[
        "tqdm>=4.65.0",
    ],
    extras_require={
        "dev": [
            "hypothesis>=6.0.0",
        ],
    },
    entry_points={
        "console_scripts": [
            "ppt2pdf=src.cli:main",
        ],
    },
    keywords="powerpoint pdf conversion libreoffice cli",
    project_urls={
        "Bug Reports": "https://github.com/yourusername/ppt-to-pdf-cli/issues",
        "Source": "https://github.com/yourusername/ppt-to-pdf-cli",
    },
)

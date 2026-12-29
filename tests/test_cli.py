# -*- coding: utf-8 -*-
"""Tests for the Click CLI (docx2csv.core)."""

import csv

import pytest
from click.testing import CliRunner
from docx import Document

from docx2csv.core import cli


class TestCLIExtract:
    """Tests for the CLI extract command."""

    def test_extract_help(self):
        runner = CliRunner()
        result = runner.invoke(cli, ["extract", "--help"])
        assert result.exit_code == 0
        assert "--format" in result.output
        assert "--singlefile" in result.output
        assert "--sizefilter" in result.output
        assert "--output" in result.output

    def test_extract_missing_file_error(self):
        """SPEC-006: CLI shows clean error for missing file."""
        runner = CliRunner()
        result = runner.invoke(cli, ["extract", "/nonexistent/file.docx"])
        assert result.exit_code == 1
        assert "Error" in result.output
        assert "File not found" in result.output

    def test_extract_directory_error(self, tmp_path):
        """SPEC-006: CLI shows clean error for directory path."""
        runner = CliRunner()
        result = runner.invoke(cli, ["extract", str(tmp_path)])
        assert result.exit_code == 1
        assert "Error" in result.output

    def test_extract_success(self, sample_docx):
        """CLI extract creates output files."""
        runner = CliRunner()
        result = runner.invoke(cli, ["extract", sample_docx, "--format", "csv"])
        assert result.exit_code == 0

    def test_extract_output_keeps_tables_selected_by_size(self, tmp_path):
        document = Document()
        document.add_table(rows=1, cols=1).cell(0, 0).text = "Excluded"
        for values in [("A", "B"), ("C", "D")]:
            table = document.add_table(rows=2, cols=1)
            for index, value in enumerate(values):
                table.cell(index, 0).text = value

        source = tmp_path / "input.docx"
        document.save(source)
        output = tmp_path / "out.tsv"
        args = [
            "extract", str(source), "--format", "tsv", "--sizefilter", "2", "--output", str(output),
        ]
        result = CliRunner().invoke(cli, args)
        assert result.exit_code == 0, result.output
        with output.open(encoding="utf-8", newline="") as stream:
            assert list(csv.reader(stream, delimiter="\t")) == [["A"], ["B"], [], ["C"], ["D"]]


class TestCLIAnalyze:
    """Tests for the CLI analyze command."""

    def test_analyze_help(self):
        runner = CliRunner()
        result = runner.invoke(cli, ["analyze", "--help"])
        assert result.exit_code == 0

    def test_analyze_missing_file_error(self):
        """SPEC-006: CLI analyze shows clean error for missing file."""
        runner = CliRunner()
        result = runner.invoke(cli, ["analyze", "/nonexistent/file.docx"])
        assert result.exit_code == 1
        assert "Error" in result.output

    def test_analyze_success(self, sample_docx):
        """CLI analyze runs without error."""
        runner = CliRunner()
        result = runner.invoke(cli, ["analyze", sample_docx])
        assert result.exit_code == 0

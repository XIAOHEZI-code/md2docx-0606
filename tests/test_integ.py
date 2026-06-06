import os
import unittest
from unittest.mock import patch, MagicMock, mock_open
from src.converter import DocumentConverter

class TestConverterIntegration(unittest.TestCase):
    @patch('src.converter.requests.get')
    @patch('src.converter.subprocess.run')
    @patch('src.converter.Document')
    def test_convert_pipeline(self, mock_docx_class, mock_subproc_run, mock_requests_get):
        # Setup mocks
        # 1. Mermaid image download response
        mock_response = MagicMock()
        mock_response.status_code = 200
        mock_response.content = b"fake_png_data"
        mock_requests_get.return_value = mock_response

        # 2. Subprocess run for pandoc
        mock_result = MagicMock()
        mock_result.returncode = 0
        mock_subproc_run.return_value = mock_result

        # 3. docx Document mock
        mock_doc = MagicMock()
        mock_docx_class.return_value = mock_doc

        # Create dummy paragraphs and tables
        mock_p1 = MagicMock()
        mock_p1.style.name = "Heading 1"
        mock_p1.text = "Document Title"
        mock_run1 = MagicMock()
        mock_p1.runs = [mock_run1]

        mock_p2 = MagicMock()
        mock_p2.style.name = "Normal"
        mock_p2.text = "This is body text."
        mock_run2 = MagicMock()
        mock_p2.runs = [mock_run2]

        mock_doc.paragraphs = [mock_p1, mock_p2]
        mock_doc.sections = [MagicMock()]
        mock_doc.tables = []

        # Write a dummy input markdown file
        input_md = "mock_input.md"
        output_docx = "mock_output.docx"
        md_content = "# Title\n\n```mermaid\ngraph TD;\nA-->B;\n```\n"

        with patch("builtins.open", mock_open(read_data=md_content)) as mock_file:
            # Run converter
            converter = DocumentConverter(input_md, output_docx)
            # Patch os.path.exists to return True for input file
            with patch('os.path.exists', return_value=True):
                converter.convert()

            # Verifications
            # Verify open was called to read input markdown
            mock_file.assert_any_call(os.path.abspath(input_md), "r", encoding="utf-8")

            # Verify requests.get was called to fetch Mermaid diagram
            mock_requests_get.assert_called_once()
            
            # Verify subprocess was called to execute pandoc
            mock_subproc_run.assert_called_once()
            
            # Verify Document was instantiated with temp path
            mock_docx_class.assert_called_once()
            
            # Verify save was called on the mock document with output path
            mock_doc.save.assert_called_once_with(os.path.abspath(output_docx))

if __name__ == "__main__":
    unittest.main()

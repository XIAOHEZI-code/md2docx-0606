import os
import sys
import unittest
from unittest.mock import MagicMock, patch
from docx import Document
from docx.shared import Pt, RGBColor
from src.utils import get_resource_path
from src.converter import DocumentConverter
from src.cli import main

class TestUtils(unittest.TestCase):
    def test_get_resource_path_dev(self):
        # Test default dev environment resolution
        if hasattr(sys, '_MEIPASS'):
            delattr(sys, '_MEIPASS')
        path = get_resource_path("bin/pandoc")
        self.assertTrue(path.endswith("bin/pandoc"))
        
    def test_get_resource_path_bundled(self):
        # Test bundled PyInstaller resolution
        sys._MEIPASS = "/tmp/mock_mei"
        path = get_resource_path("bin/pandoc")
        self.assertEqual(path, "/tmp/mock_mei/bin/pandoc")
        delattr(sys, '_MEIPASS')

class TestConverterUnit(unittest.TestCase):
    def setUp(self):
        self.converter = DocumentConverter("dummy.md", "dummy.docx")

    def test_fix_mermaid_syntax(self):
        raw_code_1 = "note1[显存控制配置:<br/>DETECTOR_BATCH_SIZE=2<br/>RECOGNITION_BATCH_SIZE=2]"
        fixed_code_1 = self.converter.fix_mermaid_syntax(raw_code_1)
        self.assertIn('"显存控制配置:', fixed_code_1)

        raw_code_2 = "note2[扫描图片锚点 ![](_page_N_)<br/>+ 匹配目录 TOC 标题<br/>+ 前向页码继承]"
        fixed_code_2 = self.converter.fix_mermaid_syntax(raw_code_2)
        self.assertIn('"扫描图片锚点', fixed_code_2)

        raw_code_3 = "note1[RRF 评分公式:<br/>Score = 1/(60+rank_lex) + 1/(60+rank_vec)]"
        fixed_code_3 = self.converter.fix_mermaid_syntax(raw_code_3)
        self.assertIn('"RRF 评分公式:', fixed_code_3)

    def test_preprocess_markdown_lists(self):
        md = (
            "## Section 1\n"
            "This is a paragraph.\n"
            "1. List item 1\n"
            "2. List item 2\n"
            "Normal paragraph.\n"
            "* Bullet 1\n"
            "* Bullet 2"
        )
        processed = self.converter.preprocess_markdown_lists(md)
        lines = processed.splitlines()
        
        # Verify blank lines were inserted before the list items
        self.assertEqual(lines[2], "")
        self.assertEqual(lines[3], "1. List item 1")
        self.assertEqual(lines[6], "")
        self.assertEqual(lines[7], "* Bullet 1")

    def test_set_run_fonts(self):
        # Mock a docx run
        mock_run = MagicMock()
        mock_rPr = MagicMock()
        mock_rFonts = MagicMock()
        mock_run._r.get_or_add_rPr.return_value = mock_rPr
        mock_rPr.get_or_add_rFonts.return_value = mock_rFonts
        
        self.converter.set_run_fonts(mock_run, font_en="Times New Roman", font_zh="宋体", size_pt=12, bold=True)
        
        mock_rFonts.set.assert_any_call(unittest.mock.ANY, "Times New Roman")
        mock_rFonts.set.assert_any_call(unittest.mock.ANY, "宋体")
        self.assertEqual(mock_run.font.size, Pt(12))
        self.assertTrue(mock_run.bold)

    def test_render_mermaid_network_error(self):
        # Test request exception handling
        with patch("requests.get", side_effect=Exception("network error")):
            success = self.converter.render_mermaid_to_png("graph TD; A-->B;", "dummy.png")
            self.assertFalse(success)

    def test_render_mermaid_status_error(self):
        # Test non-200 status handling
        mock_resp = MagicMock()
        mock_resp.status_code = 404
        with patch("requests.get", return_value=mock_resp):
            success = self.converter.render_mermaid_to_png("graph TD; A-->B;", "dummy.png")
            self.assertFalse(success)

    def test_convert_file_not_found(self):
        # Test input file not existing
        with patch("os.path.exists", return_value=False):
            with self.assertRaises(FileNotFoundError):
                self.converter.convert()

    @patch('src.converter.subprocess.run')
    def test_convert_pandoc_failure(self, mock_run):
        # Test pandoc execution failure
        mock_res = MagicMock()
        mock_res.returncode = 1
        mock_res.stderr = "pandoc command failed"
        mock_run.return_value = mock_res
        
        with patch('os.path.exists', return_value=True):
            with patch('builtins.open', mock_open_helper(read_data="some text")):
                with self.assertRaises(RuntimeError):
                    self.converter.convert()

class TestCLI(unittest.TestCase):
    @patch('src.cli.DocumentConverter')
    @patch('sys.exit')
    def test_cli_success(self, mock_exit, mock_converter_class):
        mock_converter = MagicMock()
        mock_converter_class.return_value = mock_converter
        
        with patch('sys.argv', ['md2docx-0606', 'input.md', 'output.docx']):
            main()
            
        mock_converter_class.assert_called_once_with('input.md', 'output.docx')
        mock_converter.convert.assert_called_once()
        mock_exit.assert_called_once_with(0)

    @patch('src.cli.DocumentConverter')
    @patch('sys.exit')
    def test_cli_failure(self, mock_exit, mock_converter_class):
        mock_converter = MagicMock()
        mock_converter.convert.side_effect = Exception("error")
        mock_converter_class.return_value = mock_converter
        
        with patch('sys.argv', ['md2docx-0606', 'input.md', 'output.docx']):
            main()
            
        mock_exit.assert_called_once_with(1)

def mock_open_helper(read_data):
    from unittest.mock import mock_open
    return mock_open(read_data=read_data)

if __name__ == "__main__":
    unittest.main()

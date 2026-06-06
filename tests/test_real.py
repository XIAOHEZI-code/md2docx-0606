import os
import unittest
from docx import Document
from src.converter import DocumentConverter

class TestConverterReal(unittest.TestCase):
    def setUp(self):
        self.input_md = "tests/test_sample.md"
        self.output_docx = "tests/test_sample.docx"
        
        # Write a real sample markdown file
        self.sample_md_content = """# Title of the Document

## 一、 项目背景
本系统旨在解决一些核心痛点：
1. **痛点 1**：这里是第一个列表项目。
2. **痛点 2**：这里是第二个列表项目。

## 二、 运行环境
| 配置 | 最低要求 |
| :--- | :--- |
| **内存** | 8 GB |
| **CPU** | 2 核 |

```mermaid
graph TD
    A[Start] --> B[End]
```

图 1. 测试流程图
"""
        with open(self.input_md, "w", encoding="utf-8") as f:
            f.write(self.sample_md_content)

    def tearDown(self):
        if os.path.exists(self.input_md):
            os.remove(self.input_md)
        if os.path.exists(self.output_docx):
            os.remove(self.output_docx)

    def test_real_conversion(self):
        converter = DocumentConverter(self.input_md, self.output_docx)
        converter.convert()
        
        # Verify document creation
        self.assertTrue(os.path.exists(self.output_docx))
        self.assertGreater(os.path.getsize(self.output_docx), 0)
        
        # Load and verify document properties
        doc = Document(self.output_docx)
        
        # Assert titles, headings, and lists exist
        self.assertGreater(len(doc.paragraphs), 0)
        self.assertGreater(len(doc.tables), 0)
        
        # Verify table structure
        self.assertEqual(len(doc.tables[0].rows), 3)
        self.assertEqual(len(doc.tables[0].columns), 2)
        
        # Verify caption alignment and spacing
        # Find caption paragraph
        caption_p = None
        for p in doc.paragraphs:
            if "图 1." in p.text:
                caption_p = p
                break
        self.assertIsNotNone(caption_p)
        self.assertEqual(caption_p.alignment, 1) # CENTER alignment index is 1

if __name__ == "__main__":
    unittest.main()

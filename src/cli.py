import argparse
import sys
from src.converter import DocumentConverter

def main():
    parser = argparse.ArgumentParser(description="One-Click Markdown to styled DOCX Converter (embedded Pandoc).")
    parser.add_argument("input_md", help="Path to the source Markdown file.")
    parser.add_argument("output_docx", help="Path to save the generated DOCX file.")
    
    args = parser.parse_args()
    
    try:
        converter = DocumentConverter(args.input_md, args.output_docx)
        print(f"Converting {args.input_md} to {args.output_docx}...")
        converter.convert()
        print("Conversion completed successfully!")
        sys.exit(0)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()

# md2docx-0606

A standalone, one-click Markdown to beautifully styled Word Document (`.docx`) converter. It bundles the `pandoc` binary and the Python environment together into a single-file executable, requiring zero external dependencies on target machines.

---

## Key Features

1. **Self-Contained Executable**: Bundles the Python runtime, dependencies (`python-docx`, `requests`), and the `pandoc` binary. No Python or Pandoc installation required on the client system.
2. **Mermaid Diagram Processing**: Automatically parses inline ` ```mermaid ` code blocks, resolves formatting syntax, fetches high-resolution PNG renderings via the `mermaid.ink` API, and embeds them directly as centered drawings.
3. **Advanced Typography Rules**:
   * **Dual Fonts**: Sets ASCII to **Times New Roman** and EastAsia to **宋体 (SimSun)** down to the run level for complete document font compatibility.
   * **Custom Layouts**: A4 standard margins, centered bold titles, bold HeiTi (`黑体`) headings with page-break protection (`keep_with_next`), and 2-character justified paragraph indents.
   * **Shaded Code Blocks**: Indented monospace blocks with light gray shading (`#F5F5F5`) using Consolas.
   * **Blockquotes**: Stylized callout containers with KaiTi (`楷体`) font and a `#F9F9F9` background.
   * **Centered Tables**: Formatted with `#EAEAEA` shaded header rows, bold headers, and custom light gray borders.
4. **List Item Preprocessing**: Automatically normalizes list spacing in Markdown input to ensure Pandoc generates native Word list numbering (`w:numPr`).

---

## Installation

Install the `.deb` package globally on any Debian-based Linux distribution (Ubuntu, Debian, Mint, etc.):

```bash
sudo dpkg -i md2docx-0606.deb
```

This installs the binary to `/usr/local/bin/md2docx-0606` and registers it in your system path.

---

## Usage

Convert any Markdown document with a single command:

```bash
md2docx-0606 input.md output.docx
```

---

## Developer Guide

### Environment Setup
If you want to run or modify the source code:

1. Clone the repository and install requirements in your virtual environment:
   ```bash
   pip install python-docx requests pytest pytest-cov pyinstaller
   ```
2. Place a `pandoc` binary inside the `bin/` directory:
   ```bash
   # Copy pandoc to bin/
   cp /path/to/pandoc bin/
   ```

### Running Tests
Execute the comprehensive test suite (including unit tests, mocked integration tests, and real e2e tests):

```bash
pytest --cov=src -v
```

### Build & Package
To compile the standalone binary and build the `.deb` installer package:

```bash
python build_deb.py
```
This will compile the binary under `dist/md2docx-0606` and create the package `md2docx-0606.deb` in the root folder.

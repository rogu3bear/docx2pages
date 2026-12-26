# docx2pages

[![CI](https://github.com/rogu3bear/docx2pages/actions/workflows/ci.yml/badge.svg)](https://github.com/rogu3bear/docx2pages/actions/workflows/ci.yml)

A macOS command-line tool that converts Word documents (.docx) to Pages documents (.pages) using a template's native styles—without style pollution.

## Overview

> **ℹ️ macOS 26+ Users:** This tool automatically uses an HTML-based pipeline on macOS 26+ because Pages gives scripts no access to paragraph styles. Your template's fonts, sizes and colors are applied as formatting; the output does not contain the template's named styles. See [macOS 26+ Compatibility](#macos-26-compatibility-issues) for details.

When you open a .docx file directly in Pages, it imports the Word styles, creating duplicates and "imported" variants that pollute your style list. This tool avoids that by:

1. **Parsing** the DOCX file to extract pure structure (headings, paragraphs, lists, tables)
2. **Copying** your template at the filesystem level (template is never opened)
3. **Applying** only the template's existing styles to the content

The result: a clean Pages document that looks like it was created natively in Pages.

## Features

- All heading levels (1-9) with style saturation for templates with fewer levels
- Title and Subtitle styles
- Bulleted lists (native styles when available)
- Numbered lists with nesting (native styles when available)
- Tables with cell content preservation (supports >26 columns)
- Tabs and soft line breaks preserved in text
- Document order preservation
- Custom styles derived from headings (follows style inheritance chain)
- No Word style pollution in output
- Template safety (filesystem copy, never opened by Pages)
- Strict mode for CI/CD validation
- Concurrency lock prevents parallel runs
- Machine-readable JSON summary output

### Not Supported (by design)

- Inline formatting (bold, italic, underline) — dropped silently
- Footnotes and endnotes — dropped silently
- Text boxes and shapes — dropped silently
- Comments and tracked changes — dropped silently
- Images and media — dropped silently
- Section-level layout reconstruction — dropped silently

## Requirements

- macOS 12.0 or later (macOS 26+ uses [a different pipeline](#macos-26-compatibility-issues))
- Pages.app installed
- Python 3.x with `defusedxml` package (for secure DOCX parsing)
- Swift 5.9+ toolchain (for building from source only)

### Python Dependencies

Install the required Python packages:

```bash
pip3 install -r requirements.txt
# Or manually: pip3 install defusedxml
```

The `defusedxml` package provides protection against XML External Entity (XXE) attacks when parsing DOCX files.

## Installation

### Option 1: Download Release (Recommended)

Download the latest release from [GitHub Releases](https://github.com/rogu3bear/docx2pages/releases):

```bash
# Download and unzip
curl -L https://github.com/rogu3bear/docx2pages/releases/latest/download/docx2pages-X.Y.Z-macos.zip -o docx2pages.zip
unzip docx2pages.zip

# Run directly (no Swift toolchain needed)
./docx2pages-X.Y.Z-macos/docx2pages -i doc.docx -o out.pages -t template.pages
```

The release package includes the binary and required scripts. No Swift toolchain needed.

### Option 2: Homebrew (macOS)

```bash
# Add the tap and install
brew tap rogu3bear/docx2pages https://github.com/rogu3bear/docx2pages
brew install docx2pages

# Install required Python dependency
pip3 install defusedxml
```

### Option 3: Build from Source

```bash
# Clone the repository
git clone https://github.com/rogu3bear/docx2pages.git
cd docx2pages

# Build the CLI
swift build -c release

# The binary is at .build/release/docx2pages
# Optionally copy to your PATH:
cp .build/release/docx2pages /usr/local/bin/
```

### Grant Automation Permissions

On first run, macOS will prompt you to grant automation permissions for Pages. You can also pre-authorize via:

**System Settings → Privacy & Security → Automation → Terminal (or your terminal app) → Pages**

## Usage

```bash
docx2pages --input <file.docx> --output <file.pages> --template <template.pages>
```

### Options

| Option | Short | Description |
|--------|-------|-------------|
| `--input` | `-i` | Input DOCX file path (required) |
| `--output` | `-o` | Output .pages file path (required) |
| `--template` | `-t` | Pages template file path (required) |
| `--strict` | | Fail on style pollution or fallback behavior |
| `--overwrite` | | Overwrite output file if it exists |
| `--preserve-breaks` | | Convert page/section breaks to blank paragraphs |
| `--prefix-deep-headings` | | Prefix headings beyond template max with "HN:" |
| `--table-style` | | Name of table style to apply from template |
| `--no-lock` | | Disable concurrency lock (advanced) |
| `--no-wait` | | Fail immediately if lock is held (don't wait) |
| `--batch-size` | | Paragraph batch size for Pages writer (default: 50) |
| `--json-summary` | | Write JSON summary to file (use `-` for stdout) |
| `--scripts-dir` | | Directory containing scripts (for dist package) |
| `--force-text` | | Skip style API (macOS 26+ compatibility, plain text output) |
| `--timeout` | | Process timeout in seconds (default: 120, range: 1-3600) |
| `--verbose` | `-v` | Enable verbose logging |
| `--help` | `-h` | Show help |
| `--version` | | Show version |

### Examples

```bash
# Basic conversion
docx2pages -i report.docx -o report.pages -t ~/Templates/Corporate.pages

# With verbose output
docx2pages -i report.docx -o report.pages -t ~/Templates/Corporate.pages -v

# Strict mode (fails on any style pollution)
docx2pages -i report.docx -o report.pages -t ~/Templates/Corporate.pages --strict

# Preserve page breaks as blank paragraphs
docx2pages -i report.docx -o report.pages -t ~/Templates/Corporate.pages --preserve-breaks

# Prefix deep headings (H7, H8, H9) when template only has Heading 1-6
docx2pages -i thesis.docx -o thesis.pages -t ~/Templates/Academic.pages --prefix-deep-headings

# Output to nested directory (created automatically)
docx2pages -i doc.docx -o /tmp/nested/output/doc.pages -t template.pages

# Generate JSON summary alongside conversion
docx2pages -i doc.docx -o doc.pages -t template.pages --json-summary summary.json

# JSON to stdout (human output to stderr)
docx2pages -i doc.docx -o doc.pages -t template.pages --json-summary - > result.json
```

## Template Requirements

### Required Styles

Your Pages template should include these paragraph styles for best results:

| Style Name | Purpose |
|------------|---------|
| `Body` | Body text (fallback: "Body Text", "Normal") |
| `Title` | Document title |
| `Subtitle` | Document subtitle |
| `Heading` or `Heading 1` | Level 1 headings |
| `Heading 2` ... `Heading 9` | Additional heading levels |

### List Styles (Recommended)

For native list rendering, include these paragraph styles in your template:

| Style Name | Purpose |
|------------|---------|
| `Bullet` | Bulleted list items (alternatives: "Bulleted", "Bulleted List", "Bullets") |
| `Numbered` | Numbered list items (alternatives: "Numbered List", "Numbers") |

**Without list styles**: Lists will be rendered as formatted text with `•` or `1.` prefixes and indentation. Visually correct but not "true" Pages list objects.

**With list styles**: Lists use the native paragraph styles from your template, giving you full control over list appearance.

### Creating a Template

1. Open Pages and create a new blank document
2. Go to **Format → Paragraph Styles**
3. Create or modify styles: Body, Title, Heading, Heading 2, etc.
4. For lists: Create "Bullet" and "Numbered" paragraph styles
5. Save as your template file

## How It Works

### Architecture

**Standard Pipeline (macOS 12-15):**

```
┌─────────────┐      ┌──────────────┐      ┌─────────────────┐
│  DOCX File  │─────▶│ Python Parser │─────▶│  JSON Blocks    │
└─────────────┘      │ (parse_docx) │      │  (intermediate) │
                     └──────────────┘      └────────┬────────┘
                                                    │
┌─────────────┐      ┌──────────────┐               │
│  Template   │─────▶│  Filesystem  │               │
│   (.pages)  │      │     Copy     │               │
└─────────────┘      └──────┬───────┘               │
                            │                       │
                     ┌──────▼───────┐               │
                     │ Pages Writer │◀──────────────┘
                     │    (JXA)     │
                     └──────┬───────┘
                            │
                     ┌──────▼───────┐
                     │ Output File  │
                     │   (.pages)   │
                     └──────────────┘
```

**HTML Pipeline (macOS 26+ automatic fallback):**

```
┌─────────────┐      ┌──────────────┐      ┌─────────────────┐
│  DOCX File  │─────▶│ Python Parser │─────▶│  JSON Blocks    │
└─────────────┘      │ (parse_docx) │      │  (intermediate) │
                     └──────────────┘      └────────┬────────┘
                                                    │
                                           ┌────────▼────────┐
                                           │  HTML Writer    │
                                           │ (html_writer)   │
                                           └────────┬────────┘
                                                    │
                                           ┌────────▼────────┐
                                           │  textutil       │
                                           │ (HTML → RTF)    │
                                           └────────┬────────┘
                                                    │
                                           ┌────────▼────────┐
                                           │  Pages Opens RTF │
                                           │ & Exports .pages │
                                           └────────┬────────┘
                                                    │
                                           ┌────────▼────────┐
                                           │  Output File    │
                                           │    (.pages)     │
                                           └─────────────────┘
```

The HTML writer takes the fonts, sizes and colors from your template file.

Note: The RTF step is required because `pages.open()` returns null on macOS 26+,
but RTF files opened via shell `open -a Pages` are correctly tracked in `documents`.

**Key safety feature**: The template is copied at the filesystem level before any Pages automation. Pages only opens the copy, never the original template.

### Block Types

The parser emits these block types:

```json
{"type": "title", "text": "Document Title"}
{"type": "subtitle", "text": "Subtitle Text"}
{"type": "heading", "level": 1, "text": "Chapter One"}
{"type": "paragraph", "text": "Body text..."}
{"type": "list", "ordered": false, "items": [{"text": "Item", "level": 0}]}
{"type": "table", "rows": [["Cell 1", "Cell 2"], ["Cell 3", "Cell 4"]]}
{"type": "break"}
```

**Optional metadata fields:**

Paragraphs with hyperlinks include a `links` array:
```json
{
  "type": "paragraph",
  "text": "Visit Example [https://example.com] for info",
  "links": [{"text": "Example", "url": "https://example.com", "start": 6, "end": 13}]
}
```

Tables with merged cells include a `merges` array:
```json
{
  "type": "table",
  "rows": [["Header", null], [null, "Data"]],
  "merges": [{"row": 0, "col": 0, "rowspan": 2, "colspan": 1}]
}
```

Null values in table rows indicate merged cell continuations.

### Style Mapping

The tool maps Word styles to Pages template styles:

| Word Style | Pages Style (preference order) |
|------------|-------------------------------|
| Normal / Body | Body → Body Text → Normal |
| Title | Title → Heading 1 |
| Subtitle | Subtitle → Body |
| Heading 1 | Heading → Heading 1 |
| Heading N (2-9) | Heading N (saturates at template max) |
| Bulleted list | Bullet → Bulleted → Bulleted List → Bullets (fallback: text) |
| Numbered list | Numbered → Numbered List → Numbers (fallback: text) |

**Saturation**: If your template only has Heading 1-3 and the document has Heading 5, it maps to Heading 3.

## Strict Mode

Use `--strict` to enforce clean conversions:

```bash
docx2pages -i doc.docx -o out.pages -t template.pages --strict
```

In strict mode, the tool will **fail with a non-zero exit code** if:
- Any new paragraph styles appear in the output that weren't in the template
- Any table falls back to text rendering
- Any list falls back to text rendering (when template lacks list styles)

This is useful for CI/CD pipelines to catch unexpected style pollution.

Without `--strict`, fallbacks are reported as warnings but the conversion succeeds.

## Concurrency

By default, docx2pages acquires an exclusive lock on `/tmp/docx2pages.lock` to prevent multiple simultaneous conversions. This avoids conflicts when Pages is processing documents.

Use `--no-lock` to disable this behavior if you need to run multiple conversions in controlled environments.

## JSON Summary

Use `--json-summary <path>` to output a machine-readable summary:

```bash
docx2pages -i doc.docx -o out.pages -t template.pages --json-summary result.json
```

Or use `-` to write JSON to stdout (human output goes to stderr):

```bash
docx2pages -i doc.docx -o out.pages -t template.pages --json-summary - 2>/dev/null
```

The JSON includes:
- `toolVersion`: Version string
- `input`, `output`, `template`: File paths
- `strict`: Whether strict mode was enabled
- `parseStats`: Headings, paragraphs, lists, tables counts
- `writeResult`: Styles used, pollution detected, warnings
- `elapsedSeconds`: Conversion time
- `success`: Boolean
- `error`: Error message if failed

## Test Fixtures

The `fixtures/` directory contains test DOCX files:

| File | Description |
|------|-------------|
| `all_headings.docx` | Title, Subtitle, Heading 1-9, custom derived heading |
| `mixed_lists.docx` | Bulleted and numbered lists with nesting |
| `tables.docx` | Multiple tables (3x3 and 5x4) |
| `comprehensive.docx` | All element types combined |
| `large.docx` | 300+ paragraphs for performance testing |
| `wide_table.docx` | Table with 35 columns (tests >26 column addressing) |
| `whitespace.docx` | Tabs and soft line breaks |
| `empty.docx` | Empty document (edge case testing) |
| `minimal.docx` | Single paragraph document (edge case testing) |

### Generate Fixtures

```bash
python3 scripts/create_fixtures.py
```

### Smoke Test

Run the smoke test to verify all fixtures convert successfully:

```bash
# Requires a Pages template file
TEMPLATE=/path/to/template.pages scripts/smoke_test.sh
```

The smoke test:
1. Builds the release binary
2. Regenerates all fixtures
3. Runs every fixture with `--strict --overwrite`. Ten produce documents in a full run. The empty fixture must fail with the strict zero-block diagnostic and leave no output.
4. Reports pass/fail for each

## CI/CD Integration

### GitHub Actions Workflows

The repository includes two CI workflows:

**`ci.yml`** - Runs on every push and PR:
- Parser tests on Ubuntu and macOS (no Pages required)
- Golden test comparison for parser output stability
- Swift build verification on macOS
- CLI surface contract checks

**`pages-integration.yml`** - Manual trigger for full testing:
- Requires a self-hosted macOS runner with Pages installed
- Runs full smoke test with `--strict` mode
- Uploads test outputs as artifacts

### Running Tests Locally

```bash
# Parser golden tests (no Pages required, runs on any platform)
python3 scripts/test_parser_golden.py

# HTML output and template style tests
python3 scripts/test_html_writer.py
python3 scripts/test_template_styles.py
node --test scripts/test_html_to_pages.js

# Update golden files after intentional parser changes
python3 scripts/test_parser_golden.py --update

# Build and CLI checks
swift build -c release
.build/release/docx2pages --version
.build/release/docx2pages --help
```

### Integration Tests (Mac with Pages)

The smoke test creates a new temporary folder for each run and prints its
location. It generates every fixture there and leaves previous runs intact.
Set `PYTHON3` to the interpreter with `defusedxml` installed if needed.
On macOS 26+, the exporter follows the resolved Pages application and only
exports and closes the new document whose name matches its unique RTF.
If that import cannot be identified, the conversion stops.

Full integration tests require:
- macOS with Pages.app installed
- Automation permission granted
- A Pages template file

```bash
# Run smoke test (requires template)
TEMPLATE=/path/to/template.pages scripts/smoke_test.sh

# Quick mode (skips large fixtures)
TEMPLATE=/path/to/template.pages scripts/smoke_test.sh --quick

# Individual conversion with strict mode
.build/release/docx2pages \
    -i fixtures/comprehensive.docx \
    -o /tmp/test.pages \
    -t /path/to/template.pages \
    --strict
echo $?  # 0 = success
```

## Known Limitations

### Pages.app Automation Constraints

Due to fundamental limitations in Apple's JXA (JavaScript for Automation) bridge for Pages:

1. **Hyperlinks**: Extracted from DOCX and preserved in JSON metadata (`links` array), but appear as plain text with `[URL]` suffix in Pages output. The Pages JXA API does not support creating clickable hyperlinks programmatically. The JSON intermediate format contains full link information for other tooling.

2. **Merged Cells**: Detected and preserved in JSON metadata (`merges` array with `rowspan`/`colspan`), but Pages tables are rendered as regular grids. The Pages JXA API does not support cell merging programmatically. Merged continuation cells appear empty in Pages output.

These are Apple platform limitations, not bugs in docx2pages. The JSON intermediate format is lossless for use with other tools.

### Content Not Supported

3. **Images**: Not supported. Images in DOCX are silently dropped.

4. **Headers/Footers**: Not extracted or transferred.

5. **Page Breaks**: By default, page/section breaks are dropped. Use `--preserve-breaks` to convert them to blank paragraphs.

6. **Inline Formatting**: Bold, italic, underline, etc. are not preserved. Only paragraph-level styles are applied.

7. **Nested List Levels**: Nesting is represented by indentation only. True multi-level list numbering (1.1, 1.2, etc.) depends on template list style configuration.

8. **Footnotes/Endnotes**: Not supported; silently dropped.

9. **Text Boxes/Shapes**: Not supported; silently dropped.

10. **Comments/Track Changes**: Not supported; silently dropped.

## Performance

### Expected Timing

| Document Size | Typical Time |
|---------------|--------------|
| Small (1-50 paragraphs) | 2-5 seconds |
| Medium (50-200 paragraphs) | 5-15 seconds |
| Large (200-500 paragraphs) | 15-45 seconds |
| Very large (500+ paragraphs) | 45+ seconds |

Times are dominated by Pages automation overhead, not parsing.

### Optimization Tips

1. **Batch size tuning**: Use `--batch-size N` to adjust paragraph flushing (default: 50). Larger batches may improve throughput for very large documents, but too large may cause memory issues.

2. **Quick smoke testing**: Use `scripts/smoke_test.sh --quick` to skip large fixtures during development.

3. **Non-blocking lock**: Use `--no-wait` to fail immediately if another conversion is running, instead of waiting.

4. **Parallel conversions**: Not recommended due to Pages automation constraints. The default concurrency lock prevents this.

### Scalability Notes

- The tool uses O(n) paragraph writing with buffered flushes
- Style lookups are cached to avoid repeated AppleScript calls
- Tables are processed in chunks (50 rows at a time)
- Memory usage is proportional to document size

## Troubleshooting

### "Pages.app not found"

Install Pages from the Mac App Store. The tool checks:
- `/Applications/Pages.app`
- `/System/Applications/Pages.app`
- `~/Applications/Pages.app`

### "Automation permission denied"

Grant Terminal (or your terminal app) permission to control Pages:
- System Settings → Privacy & Security → Automation → [Your Terminal] → Pages ✓

If the prompt doesn't appear:
1. Open System Settings → Privacy & Security → Automation
2. Click the + button
3. Navigate to your terminal app
4. Check "Pages" in the list

### macOS 26+ Compatibility Issues

Pages gives scripts no way to read or apply paragraph styles: its scripting dictionary has no such class or property (checked with Pages 16.0; you can look yourself with Script Editor, File > Open Dictionary). Calls such as `doc.paragraphStyles()` therefore fail with "Can't convert types", and on macOS 26+ this tool uses an HTML-based pipeline instead: DOCX → JSON → HTML → RTF → Pages (open and export).

If a later version of Pages offers paragraph styles in its dictionary, the tool returns to the standard pipeline on its own.

**What you get on macOS 26+:**
- The font, size, color, bold and italic of your template's Title, Subtitle, Heading, Heading 2 and so on, and Body styles. They are read directly from the template file, which Pages never opens.
- Headings deeper than the template offers use its deepest heading style, as in the standard pipeline
- Lists and tables with the template's body text style

**What you do not get:**
- The template's named styles, page layout, headers, footers and images. Text carries formatting only, so changing a style in Pages later does not restyle it.
- Spacing, alignment and other paragraph settings of the template
- Exact Display P3 colors; they come out slightly less saturated

If the template's styles cannot be read, or it has no body style, the tool warns and uses default styles. With `--strict` it stops instead.

**To force plain text mode (like v1.3.0 behavior):**

```bash
docx2pages -i doc.docx -o out.pages -t template.pages --force-text
```

### "Could not find parse_docx.py"

The tool searches for scripts in this order:
1. `--scripts-dir <path>` if specified
2. `<executable>/../scripts/` (dist package layout)
3. `./scripts/` (current working directory)
4. `~/.docx2pages/scripts/`
5. `/usr/local/share/docx2pages/scripts/`

If using the dist package, the wrapper script sets `--scripts-dir` automatically.

### Styles not applying correctly

1. Verify your template has the expected style names (Body, Heading 1, etc.)
2. Run with `-v` to see which styles are detected and mapped
3. Check that the template file is a valid .pages file (not .pages.zip)

### Lists not using native styles

1. Add paragraph styles named "Bullet" and "Numbered" to your template
2. Alternatively: "Bulleted List" / "Numbered List" or similar
3. Run with `-v` to see which list styles were detected

### "Could not acquire lock" / "Another docx2pages process is running"

Another conversion is in progress. Options:

1. **Wait**: By default, the tool waits for the lock to be released
2. **Fail fast**: Use `--no-wait` to fail immediately instead of waiting
3. **Skip lock**: Use `--no-lock` to disable locking entirely (not recommended for parallel use)

## File Structure

```
docx2pages/
├── Package.swift              # Swift package manifest
├── README.md                  # This file
├── CHANGELOG.md               # Version history
├── CONTRIBUTING.md            # Contribution guidelines
├── SECURITY.md                # Security policy
├── LICENSE                    # MIT License
├── .github/
│   ├── workflows/
│   │   ├── ci.yml             # Main CI (parser + build)
│   │   └── pages-integration.yml  # Pages integration tests
│   ├── ISSUE_TEMPLATE/
│   │   ├── bug_report.md
│   │   └── feature_request.md
│   └── PULL_REQUEST_TEMPLATE.md
├── Sources/
│   └── docx2pages/
│       └── main.swift         # CLI entry point and orchestration
├── scripts/
│   ├── parse_docx.py          # DOCX parsing (Python)
│   ├── pages_writer.js        # Pages automation (JXA)
│   ├── html_writer.py         # JSON to HTML converter (macOS 26+ pipeline)
│   ├── template_styles.py     # Reads fonts, sizes and colors from a .pages template
│   ├── html_to_pages.js       # HTML to Pages exporter (macOS 26+ pipeline)
│   ├── create_fixtures.py     # Test fixture generator
│   ├── test_parser_golden.py  # Golden test runner
│   ├── smoke_test.sh          # Integration smoke test
│   ├── package_dist.sh        # Distribution packaging
│   ├── bump_version.sh        # Version bump helper
│   └── release_checklist.md   # Release process guide
└── fixtures/
    ├── *.docx                 # Test DOCX files
    └── golden/                # Parser golden outputs
        └── *.json
```

## Author

James KC Auchterlonie
AuchShop LLC | MLNavigator Inc.

## License

MIT License. See [LICENSE](LICENSE) file.

## Contributing

1. Fork the repository
2. Create a feature branch
3. Add tests for new functionality
4. Submit a pull request

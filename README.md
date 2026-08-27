# Tawaz MCP - DocuStudio Edition

Advanced Research & Documentation Engine built on MCP (Model Context Protocol).

## Features

### Document Creation & Editing
- **create_docx** / **edit_docx** - Word documents with headings, paragraphs, bullets, tables
- **create_pptx** / **edit_pptx** - PowerPoint presentations with slides
- **create_xlsx** / **edit_xlsx** - Excel spreadsheets with multiple sheets

### Visual Intelligence & Diagramming
- **create_diagram** - Generate flowcharts, org charts, mind maps using Graphviz
  - Types: `flowchart`, `orgchart`, `mindmap`, `mermaid`
  - Auto-generates high-res PNG images

### Data Visualization
- **create_chart** - Generate charts from data using Matplotlib
  - Types: `bar`, `line`, `scatter`, `pie`, `heatmap`, `grouped_bar`
  - Embeds as static images in documents

### Citation & Reference Management
- **parse_references** - Parse BibTeX, RIS, or JSON citation files
- **generate_bibliography** - Generate formatted reference lists (APA, MLA, Chicago, IEEE)
- **format_citation** - Format individual citations

### Project Management
- **create_project_structure** - Create research project folder structure
- **search_in_folder** - Global search across documents
- **get_file_info** - Get file metadata

## Installation

```bash
# Clone the repository
git clone https://github.com/YOUR_USERNAME/tawaz-mcp.git
cd tawaz-mcp

# Install Node.js dependencies
npm install

# Install Python dependencies
py -m pip install graphviz matplotlib bibtexparser pillow
```

**Note:** Python 3.x must be installed and available via `py` command.

## Usage with OpenCode

Add this to your OpenCode MCP configuration (`~/.config/opencode/opencode.json`):

```json
{
  "mcpServers": {
    "tawaz": {
      "command": "node",
      "args": ["C:\\path\\to\\tawaz-mcp\\index.js"]
    }
  }
}
```

## Tool Examples

### Create a Flowchart

```javascript
create_diagram({
  type: "flowchart",
  output: "./assets/diagrams/methodology",
  title: "Research Methodology",
  data: "Data Collection -> Analysis -> Validation -> Report"
});
```

### Create a Chart

```javascript
create_chart({
  type: "bar",
  output: "./assets/charts/sales",
  title: "Q3 Sales",
  data: JSON.stringify({ "Widget A": 150, "Widget B": 200, "Widget C": 180 }),
  ylabel: "Units Sold"
});
```

### Parse Citations (BibTeX)

```javascript
parse_references({
  inputPath: "./references.bib",
  format: "bibtex"
});
```

### Generate Bibliography

```javascript
generate_bibliography({
  references: JSON.stringify([
    { key: "smith2023", type: "article", fields: { author: "Smith", title: "AI Research", year: "2023", journal: "Nature" } },
    { key: "jones2022", type: "article", fields: { author: "Jones", title: "ML Applications", year: "2022", journal: "Science" } }
  ]),
  style: "apa"
});
```

### Create Research Project Structure

```javascript
create_project_structure({
  projectName: "my-research",
  basePath: "C:\\Users\\user\\Documents"
});
```

This creates:
```
my-research/
├── assets/
│   ├── diagrams/
│   ├── charts/
│   └── images/
├── citations/
├── documents/
└── exports/
```

### Create DOCX with Embedded Content

```javascript
create_docx({
  outputPath: "./report.docx",
  title: "Research Report",
  content: [
    { type: "heading", text: "1. Introduction", level: 1 },
    { type: "paragraph", text: "This report presents our findings." },
    { type: "heading", text: "2. Methodology", level: 1 },
    { type: "paragraph", text: "See Figure 1 for the process flow." },
    {
      type: "table",
      rows: [
        ["Metric", "Value"],
        ["Sample Size", "1000"],
        ["Confidence", "95%"]
      ]
    }
  ]
});
```

## Supported Formats

| Format | Create | Edit |
|--------|--------|------|
| DOCX   | ✓      | ✓    |
| PPTX   | ✓      | ✓    |
| XLSX   | ✓      | ✓    |

## Visual Intelligence

| Type | Tool | Library |
|------|------|---------|
| Flowchart | create_diagram | Graphviz |
| Org Chart | create_diagram | Graphviz |
| Mind Map | create_diagram | Graphviz |
| Bar Chart | create_chart | Matplotlib |
| Line Chart | create_chart | Matplotlib |
| Scatter Plot | create_chart | Matplotlib |
| Pie Chart | create_chart | Matplotlib |
| Heatmap | create_chart | Matplotlib |

## Citation Styles

- APA (American Psychological Association)
- MLA (Modern Language Association)
- Chicago
- IEEE

## License

ISC

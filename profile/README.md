<h1 align="center">GroupDocs.Editor</h1>

<h3 align="center">On-premise document editing API that turns Word, Excel, PowerPoint, TXT, and HTML into WYSIWYG HTML and saves back with pixel-perfect fidelity</h3>

<p>
  <strong>GroupDocs.Editor</strong> is a server-side document editing SDK for .NET, Java, Node.js, and Python that converts popular office formats to clean HTML for in-browser editing, then renders back to DOCX, XLSX, PPTX, PDF, HTML, or TXT with layout, fonts, and resources preserved. Build secure, self-hosted editors without Office Automation.
</p>

[![Product Page](https://img.shields.io/badge/Product%20Page-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.com/editor/)
[![Docs](https://img.shields.io/badge/Docs-2865E0?style=for-the-badge&logo=Hugo&logoColor=white)](https://docs.groupdocs.com/editor/)
[![Demos](https://img.shields.io/badge/Demos-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.app/editor/family)
[![API](https://img.shields.io/badge/API-2865E0?style=for-the-badge&logo=html5&logoColor=white)](https://apireference.groupdocs.com/editor/)
[![Blog](https://img.shields.io/badge/Blog-2865E0?style=for-the-badge&logo=WordPress&logoColor=white)](https://blog.groupdocs.com/category/editor/)
[![Search](https://img.shields.io/badge/Search-2865E0?style=for-the-badge&logo=searchengin&logoColor=white)](https://search.groupdocs.com/)
[![Support](https://img.shields.io/badge/Support-2865E0?style=for-the-badge&logo=Discourse&logoColor=white)](https://forum.groupdocs.com/c/editor)
[![Temp License](https://img.shields.io/badge/Temp%20License-2865E0?style=for-the-badge&logo=rocket&logoColor=white)](https://purchase.groupdocs.com/temporary-license)

## Latest Editor News & Updates
- New **GroupDocs.Editor for Python via .NET** released on [PyPI](https://pypi.org/project/groupdocs-editor-net/) — edit DOCX, XLSX, PPTX, and PDF as HTML directly from Python.
- Published [GroupDocs.Editor 25.12](https://www.nuget.org/packages/GroupDocs.Editor/) with faster HTML generation, improved font embedding, and smaller resource bundles.
- Added sample flows for **DOCX → editable HTML → DOCX/PDF** and **multi-sheet XLSX editing** in .NET and Java examples.

## Supported Platforms & Repository Groups

### .NET Document Editing (C#, ASP.NET, WinForms, Services)
Native .NET library that converts Office documents to WYSIWYG HTML for front-end editors, then saves back to Office/PDF.
- **GroupDocs.Editor-for-.NET**: Core API with flow/paged Word editing, spreadsheet worksheets, slide notes, and resource extraction.  
  Repo & examples: https://github.com/groupdocs-editor/GroupDocs.Editor-for-.NET/tree/master/Examples  
  UI companion: https://github.com/groupdocs-editor/GroupDocs.Editor-for-.NET-UI

```csharp
// Convert DOCX to editable HTML, then save edited content back to DOCX
using (var editor = new Editor("Templates/Contract.docx"))
{
    var editOptions = new WordProcessingEditOptions();
    EditableDocument htmlDoc = editor.Edit(editOptions);
    string html = htmlDoc.GetContent(); // send to your WYSIWYG editor

    // ... user edits HTML/embedded resources ...

    var saveOptions = new WordProcessingSaveOptions(WordProcessingFormats.Docx);
    editor.Save(htmlDoc, "Reports/Contract-Edited.docx", saveOptions);
}
```

### Java Document Editing (Maven, Spring)
Java API for converting Office/HTML/TXT to editable HTML and saving back with layout fidelity.
- **GroupDocs.Editor-for-Java**: Full Java engine with worksheet selection, HTML/CSS resource handling, and PDF output.  
  Repo: https://github.com/groupdocs-editor/GroupDocs.Editor-for-Java

```java
// Convert XLSX sheet to HTML, edit, then save back to XLSX
try (Editor editor = new Editor("data.xlsx")) {
    SpreadsheetEditOptions editOptions = new SpreadsheetEditOptions();
    editOptions.setWorksheetIndex(0);
    EditableDocument htmlDoc = editor.edit(editOptions);

    String html = htmlDoc.getContent(); // send to UI editor

    SpreadsheetSaveOptions saveOptions = new SpreadsheetSaveOptions(SpreadsheetFormats.Xlsx);
    editor.save(htmlDoc, "data-updated.xlsx", saveOptions);
}
```

### Node.js Document Editing (Node.js via Java)
Cross-platform Node.js layer wrapping the Java engine for HTML-based editing of Office files.
- **GroupDocs.Editor-for-Node.js-via-Java**: NPM package and runnable samples for DOCX/XLSX/PPTX ↔ HTML flows.  
  Repo: https://github.com/groupdocs-editor/GroupDocs.Editor-for-Node.js-via-Java

```javascript
// Convert DOCX to HTML, edit in your UI, then save back to DOCX
const groupdocs = require('@groupdocs/groupdocs.editor');

async function run() {
  const editor = new groupdocs.Editor('Templates/Letter.docx');
  const editOptions = new groupdocs.WordProcessingEditOptions();
  const htmlDoc = await editor.edit(editOptions);

  const html = await htmlDoc.getContent(); // send to your WYSIWYG editor

  const saveOptions = new groupdocs.WordProcessingSaveOptions(groupdocs.WordProcessingFormats.Docx);
  await editor.save(htmlDoc, 'Reports/Letter-Edited.docx', saveOptions);
}

run().catch(console.error);
```

### Python Document Editing (Python via .NET)
Python API that wraps the .NET engine to convert Office/PDF/HTML/TXT to editable HTML and save back with full layout fidelity.
- **GroupDocs.Editor-for-Python-via-.NET**: Pythonic `Editor`/`EditableDocument` API for DOCX/XLSX/PPTX/PDF ↔ HTML flows, worksheet selection, and resource extraction.  
  Repo: https://github.com/groupdocs-editor/GroupDocs.Editor-for-Python-via-.NET

```python
# Convert DOCX to HTML, edit the markup, then save back to DOCX
from groupdocs.editor import Editor, EditableDocument
from groupdocs.editor.formats import WordProcessingFormats
from groupdocs.editor.options import WordProcessingSaveOptions

with Editor("input.docx") as editor:
    original = editor.edit()                       # open for edit
    html = original.get_embedded_html()            # send to your WYSIWYG editor

    edited_html = html.replace("Old text", "New text")  # ... user edits ...

    edited = EditableDocument.from_markup(edited_html)
    save_options = WordProcessingSaveOptions(WordProcessingFormats.DOCX)
    editor.save(edited, "output.docx", save_options)
```

### MCP Server for AI Agents (Claude, Cursor, Copilot)
Let AI agents edit Word, Excel, PowerPoint and PDF documents, replace text and fill form fields without losing formatting through the GroupDocs engine — **locally over MCP**; no uploads, no cloud, works in evaluation mode out of the box and with your existing license.
* **[GroupDocs.Editor.Mcp](https://github.com/groupdocs-editor/GroupDocs.Editor.Mcp)**: The MCP server (MIT) — one-click IDE install buttons, Docker image, NuGet tool.
* **[GroupDocs.Mcp.Installer](https://github.com/groupdocs/GroupDocs.Mcp.Installer)**: Cross-platform installer — wizard, per-client registration (Claude Desktop, Claude Code, VS Code, VS 2022, Cursor, Windsurf, Cline, Codex), and post-install verification.
* **[GroupDocs.Editor.Mcp.Tests](https://github.com/groupdocs-editor/GroupDocs.Editor.Mcp.Tests)**: Integration suite that verifies every published release on Linux/macOS/Windows.

```bash
# Install and run in one command (.NET 10), then just ask your agent:
dnx GroupDocs.Editor.Mcp --yes
```

> "Replace 'ACME Ltd' with 'Contoso Inc' in agreement.docx and keep the formatting."
> "Fill the form fields of application.docx from this data."

🌐 [Product page](https://products.groupdocs.com/editor/mcp/) · 📘 [MCP documentation](https://docs.groupdocs.com/editor/mcp/) · 📦 [NuGet](https://www.nuget.org/packages/GroupDocs.Editor.Mcp) · 🐳 [Docker](https://github.com/orgs/groupdocs-editor/packages/container/package/editor-net-mcp) · [MCP Registry](https://registry.modelcontextprotocol.io/v0/servers?search=io.github.groupdocs-editor/groupdocs-editor-mcp) · [All GroupDocs MCP servers](https://docs.groupdocs.com/total/mcp/servers/)

## Business Use-Cases
- Embed **DOCX/XLSX/PPTX/PDF online editors** in portals, CRMs, and ECMs without Office COM or third-party services.
- Generate editable templates for **contracts, proposals, and SOWs**, then save back to PDF or Office formats.
- Build **collaboration and review tools** with HTML-based editing while preserving fonts, styles, and pagination.
- Create **data-driven spreadsheet editors** for multi-worksheet workbooks with controlled sheet selection.
- Offer **secure on-premise editing** for regulated industries where data cannot leave your environment.

## API Key Features & Benefits
- 40+ editable formats: DOCX/DOTX/DOC/RTF/ODT, XLSX/XLSM/ODS/CSV/TSV, PPTX/PPSX/ODP, HTML/MHTML, TXT.
- WYSIWYG HTML editing: flow or paged Word modes, worksheet selection, slide region editing, and resource (CSS/images/fonts) extraction.
- Round-trip fidelity: preserve fonts, lists, tables, headers/footers, track changes, and document metadata on save.
- Flexible outputs: save back to DOCX, XLSX, PPTX, HTML, MHTML, or PDF with font embedding and resource bundling.
- Performance & scale: stream-based processing, partial worksheet loading, and configurable memory/resource handling.
- Cross-platform: .NET Framework/Core/6+, Java SE/EE, Node.js, and Python 3.x on Windows/Linux/macOS; works with your preferred WYSIWYG editors.

## Getting Started
- .NET: `Install-Package GroupDocs.Editor` or `dotnet add package GroupDocs.Editor`
- Java: add `com.groupdocs:groupdocs-editor` from Maven Central.
- Node.js: `npm i @groupdocs/groupdocs.editor`
- Python: `pip install groupdocs-editor-net`
- Clone samples:  
  - .NET examples: `git clone https://github.com/groupdocs-editor/GroupDocs.Editor-for-.NET`  
  - Java examples: `git clone https://github.com/groupdocs-editor/GroupDocs.Editor-for-Java`  
  - Python via .NET: `git clone https://github.com/groupdocs-editor/GroupDocs.Editor-for-Python-via-.NET`
- Request a [temporary license](https://purchase.groupdocs.com/temporary-license) for full-feature evaluation.
- Run example projects to see DOCX/XLSX/PPTX → HTML → DOCX/PDF editing flows.

## Technical Support & Resources
- Documentation and tutorials: https://docs.groupdocs.com/editor/
- Free support forum: https://forum.groupdocs.com/c/editor
- Temporary license: https://purchase.groupdocs.com/temporary-license

## Tags
`document-editor-api` `online-document-editing` `wysiwyg-html-editing` `docx-to-html` `html-to-docx` `xlsx-to-html` `powerpoint-editing` `pdf-editing` `server-side-editor` `document-conversion-and-editing` `on-premise-document-editing` `office-to-html` `html-to-office` `spreadsheet-html-editor` `presentation-html-editor` `document-roundtrip` `font-embedding` `resource-extraction` `cross-platform-editor-sdk` `self-hosted-document-editor` `com-free-editing` `python-document-editing` `edit-documents-python` `nodejs-document-editing`

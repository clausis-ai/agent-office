---
"@vatsonai/office-tools": minor
"@vatsonai/office-mcp": minor
---

`preview_file` in the MCP server draws pages with LibreOffice on the same machine when it is installed (level 2), as `export_pdf` already did. `--render never` (option `render: "never"`) turns it off. `folderHost` takes `localRender`; the local render gets the file's bytes, never its path. The level 1.5 note no longer says "slides" for a document.

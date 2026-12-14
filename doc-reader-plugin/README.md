# Document reader

DeepSeek Harness Host plugin that registers the `read_document` tool. It extracts Markdown text, headings, tables, and embedded image paths from documents without writing throwaway parsing scripts.

## Tool: `read_document`

| Parameter | Type | Meaning |
|---|---|---|
| `path` | string, required | Document path, absolute or relative to the session working directory |
| `images` | string | Optional directory (relative to the working directory) to export embedded images or scanned PDF pages into |
| `pages` | string | Optional PDF page range, e.g. `3` or `2-5` |
| `sheet` | string | Optional xlsx sheet name to read |
| `max_rows` | integer | Optional xlsx row limit per sheet (default 200) |
| `max_chars` | integer | Optional output character limit (default 200000) |

Supported formats: `.docx/.dotx/.docm`, `.pptx/.potx/.pptm`, `.xlsx/.xlsm/.xltx`, `.pdf`, plus legacy `.doc/.ppt/.xls` (converted with LibreOffice).

## Configuration

The plugin row in the profile's `cordis.patch.yml` accepts optional overrides:

```yaml
config:
  pythonPath: ''      # Python interpreter with python-docx, python-pptx, openpyxl, Pillow
  popplerBin: ''      # directory containing pdftotext / pdfimages
  sofficePath: ''     # LibreOffice soffice executable
```

Empty values auto-detect: `DOC_READER_PYTHON` / `PATH python` / the bundled DSH runtime Python; `PATH` or the plugin directory's `bin` for poppler; `PATH` and standard install locations for LibreOffice. The tool spawns `read_doc.py` from this package.

## Limitations

- Scanned PDFs have no text layer; pass `images` to export page images, then view them with an image tool.
- Legacy Office conversion needs LibreOffice and a writable scratch directory (`DSH_DOC_TMP`, the session working directory's `_doc_tmp`, or the system temp directory).

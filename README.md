# xlsx-lite

```text

  ██╗  ██╗██╗     ███████╗██╗  ██╗    ██╗     ██╗████████╗███████╗
  ╚██╗██╔╝██║     ██╔════╝╚██╗██╔╝    ██║     ██║╚══██╔══╝██╔════╝
   ╚███╔╝ ██║     ███████╗ ╚███╔╝     ██║     ██║   ██║   █████╗
   ██╔██╗ ██║     ╚════██║ ██╔██╗     ██║     ██║   ██║   ██╔══╝
  ██╔╝ ██╗███████╗███████║██╔╝ ██╗    ███████╗██║   ██║   ███████╗
  ╚═╝  ╚═╝╚══════╝╚══════╝╚═╝  ╚═╝    ╚══════╝╚═╝   ╚═╝   ╚══════╝

  zero-dependency XLSX reader/writer for browsers
  ──────────────────────────────────────────────────

  arrayBuffer ──read()──► workbook ──sheet_to_json()──► [{...}]
  [{...}] ──json_to_sheet()──► worksheet ──write()──► Uint8Array

```

Drop-in browser library for reading and writing `.xlsx` files with no dependencies and no build step. SheetJS-compatible API subset — swap it in anywhere you're importing SheetJS just for basic read/write.

## Features

- **Zero dependencies** — single `.js` file, no npm, no bundler required
- **SheetJS-compatible API** — `XLSX.read()`, `XLSX.write()`, `XLSX.utils.*`
- **Async read** — uses native `DecompressionStream` (no wasm, no polyfills)
- **Sync write** — produces valid uncompressed XLSX instantly
- **Merged cells** — reads and writes `!merges`

## Usage

```html
<script src="xlsx-lite.js"></script>
```

```js
// Read
const workbook = await XLSX.read(arrayBuffer);
const sheet = workbook.Sheets[workbook.SheetNames[0]];
const rows = XLSX.utils.sheet_to_json(sheet);

// Write
const wb = XLSX.utils.book_new();
const ws = XLSX.utils.json_to_sheet([{ name: 'Alice', score: 99 }]);
XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
const bytes = XLSX.write(wb, { type: 'array' });
```

## API

| Method | Description |
|--------|-------------|
| `XLSX.read(arrayBuffer)` | Parse XLSX → workbook (async) |
| `XLSX.write(wb, {type:'array'})` | Serialize workbook → `Uint8Array` |
| `XLSX.utils.sheet_to_json(ws)` | Worksheet → array of objects |
| `XLSX.utils.sheet_to_aoa(ws)` | Worksheet → array of arrays |
| `XLSX.utils.json_to_sheet(rows)` | Array of objects → worksheet |
| `XLSX.utils.aoa_to_sheet(aoa)` | Array of arrays → worksheet |
| `XLSX.utils.book_new()` | Create empty workbook |
| `XLSX.utils.book_append_sheet(wb, ws, name)` | Add sheet to workbook |
| `XLSX.utils.encode_cell({r, c})` | `{r:0,c:0}` → `'A1'` |
| `XLSX.utils.decode_cell('A1')` | `'A1'` → `{r:0,c:0}` |

## Limitations

No styling, formulas, charts, or named ranges. Requires a modern browser with `DecompressionStream` support (Chrome 80+, Firefox 113+, Safari 16.4+).

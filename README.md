# 🧹 xlsx-cleaner

Django web application that sanitizes Excel files by removing macros, OLE objects, and embedded binary content — producing a clean `.xlsx` file safe for sharing.

## What It Does

- Upload any `.xlsx` / `.xlsm` / `.xls` file (up to 200 MB)
- Strips VBA macros, OLE objects, and embedded executables
- Returns a clean `.xlsx` with only data and formatting preserved
- No database required — stateless processing

## Tech Stack

`Django` · `openpyxl` · `oletools` (vendored) · `olefile` (vendored) · `Gunicorn`

## What Gets Removed

| Content Type | Removed? |
|-------------|----------|
| VBA macros (`.xlsm`) | ✅ Yes |
| OLE embedded objects | ✅ Yes |
| External data connections | ✅ Yes |
| Formulas / data / formatting | ❌ Preserved |

## Vendored Libraries

The following libraries are bundled directly in `cleaner/vendor/` to avoid system-level installation:
- **oletools** — OLE/VBA analysis
- **olefile** — OLE2 compound file reader
- **pyparsing** — parsing utilities
- **colorclass** — terminal color output

## Quick Start

```bash
git clone https://github.com/DisruptFlow/xlsx-cleaner
cd xlsx-cleaner
pip install django openpyxl gunicorn
python manage.py runserver
```

Then open `http://localhost:8000/` — no database, no migrations needed.

## Environment Variables

| Variable | Default | Description |
|----------|---------|-------------|
| `SECRET_KEY` | insecure default | Django secret key |
| `DEBUG` | `True` | Debug mode |
| `ALLOWED_HOSTS` | `*` | Allowed hosts |

## License

MIT

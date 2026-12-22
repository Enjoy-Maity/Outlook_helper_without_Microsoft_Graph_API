# Examples

Each folder is a minimal, runnable project for one backend framework:

| Folder | Framework | Run |
| --- | --- | --- |
| `django/` | Django | `python manage.py migrate` then `python manage.py runserver 127.0.0.1:8000` |
| `flask/` | Flask | `python app.py` |
| `fastapi/` | FastAPI | `uvicorn app:app --reload` |

All three mount the same API under `/api/outlook/` and expose the bundled UI at
`/api/outlook/ui/` and the Office.js task pane at `/api/outlook/addin/`.

The examples use the zero-dependency `SqliteMailStore`. To use your existing
database, implement `MailStore`/`TokenStore` (see `docs/INTEGRATION.md`).

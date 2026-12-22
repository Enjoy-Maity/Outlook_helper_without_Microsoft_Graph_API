"""Minimal FastAPI app using Outlook Multichannel.

Run::

    pip install outlook-multichannel fastapi python-multipart uvicorn
    uvicorn app:app --reload
    # open http://127.0.0.1:8000/api/outlook/ui/
"""
from fastapi import FastAPI
from fastapi.responses import RedirectResponse

from outlook_multichannel import MailService, SqliteMailStore
from outlook_multichannel.integrations.fastapi import create_router

app = FastAPI(title="Outlook Multichannel example")

service = MailService(
    SqliteMailStore("outlook.sqlite3", "outlook_media"),
    url_prefix="/api/outlook",
)
app.include_router(create_router(service))


@app.get("/")
def home():
    return RedirectResponse("/api/outlook/ui/")

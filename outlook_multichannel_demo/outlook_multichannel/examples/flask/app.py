"""Minimal Flask app using Outlook Multichannel.

Run::

    pip install outlook-multichannel flask
    python app.py
    # open http://127.0.0.1:5000/api/outlook/ui/
"""
from flask import Flask, redirect

from outlook_multichannel import MailService, SqliteMailStore
from outlook_multichannel.integrations.flask import create_blueprint

app = Flask(__name__)

service = MailService(
    SqliteMailStore("outlook.sqlite3", "outlook_media"),
    url_prefix="/api/outlook",
)
app.register_blueprint(create_blueprint(service))


@app.get("/")
def home():
    return redirect("/api/outlook/ui/")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)

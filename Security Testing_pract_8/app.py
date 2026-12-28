import os
import sqlite3
import time
from contextlib import closing
from pathlib import Path

from flask import Flask, flash, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash


app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get(
    "FLASK_SECRET_KEY", "local-practical8-secret-key-change-for-deployment"
)
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"

SESSION_TIMEOUT_SECONDS = int(os.environ.get("SESSION_TIMEOUT_SECONDS", "10"))
DATABASE_PATH = Path(
    os.environ.get("DATABASE_PATH", str(Path(__file__).with_name("security_testing.db")))
)

if SESSION_TIMEOUT_SECONDS < 1:
    raise ValueError("SESSION_TIMEOUT_SECONDS must be at least 1.")

SESSION_EXPIRED_MESSAGE = "Your session has expired. Please log in again."


def initialize_database():
    """Create the local demo user if the SQLite database does not already exist."""
    DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(str(DATABASE_PATH))) as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL
            )
            """
        )
        user = connection.execute(
            "SELECT id FROM users WHERE username = ?", ("admin",)
        ).fetchone()
        if user is None:
            connection.execute(
                "INSERT INTO users (username, password_hash) VALUES (?, ?)",
                ("admin", generate_password_hash("12345")),
            )
        connection.commit()


@app.before_request
def enforce_session_timeout():
    """Expire an authenticated session after the configured idle period."""
    if "username" not in session:
        return

    now = time.time()
    last_activity = session.get("last_activity", now)
    if now - last_activity >= SESSION_TIMEOUT_SECONDS:
        session.clear()
        flash(SESSION_EXPIRED_MESSAGE, "warning")
        return

    session["last_activity"] = now


@app.route("/", methods=["GET"])
def home():
    return redirect(url_for("dashboard" if "username" in session else "login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if not username or not password:
            flash("Username and password are required.", "error")
        else:
            with closing(sqlite3.connect(str(DATABASE_PATH))) as connection:
                connection.row_factory = sqlite3.Row
                user = connection.execute(
                    "SELECT password_hash FROM users WHERE username = ?",
                    (username,),
                ).fetchone()

            if user is not None and check_password_hash(user["password_hash"], password):
                session.clear()
                session["username"] = username
                session["last_activity"] = time.time()
                return redirect(url_for("dashboard"))

            flash("Invalid username or password.", "error")

    return render_template("login.html")


@app.route("/dashboard", methods=["GET"])
def dashboard():
    if "username" not in session:
        return redirect(url_for("login"))
    return render_template(
        "dashboard.html",
        username=session["username"],
        timeout_seconds=SESSION_TIMEOUT_SECONDS,
    )


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("You have been logged out.", "info")
    return redirect(url_for("login"))


if __name__ == "__main__":
    initialize_database()
    app.run(
        host="127.0.0.1",
        port=int(os.environ.get("APP_PORT", "5000")),
        debug=False,
        use_reloader=False,
    )

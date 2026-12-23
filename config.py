import os

class Config:
    SECRET_KEY = os.getenv("SECRET_KEY", "change-this-secret-key")
    # Default: SQLite for easy local setup.
    # For MySQL set DATABASE_URL, e.g.
    # mysql+pymysql://username:password@localhost/gcms_events
    SQLALCHEMY_DATABASE_URI = os.getenv("DATABASE_URL", "sqlite:///gcms_events.db")
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    MAX_CONTENT_LENGTH = 25 * 1024 * 1024

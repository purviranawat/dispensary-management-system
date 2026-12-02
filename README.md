# NovoMedLog – Dispensary Management System

An offline-first dispensary management application built with Python, Flask and SQLite. It provides role-based access for an editor and a read-only viewer, medicine stock management, issue logging, automatic stock adjustments and Excel export.

## Features
- Login with Editor and Viewer roles
- Editor-only medicine stock and issue-record create, update and delete operations
- SQLite storage
- Automatic stock deduction when an issue is recorded, with stock adjustment when an issue is edited or deleted
- Excel backup export
- Optional one-time import from a legacy `dispensary.xlsx` file when the SQLite database is empty

## Requirements
- Python 3.9 or later
- pip

## Setup
1. Clone or download this repository.
2. Create and activate a virtual environment:
   - Windows: `python -m venv .venv` then `.venv\\Scripts\\activate`
   - macOS/Linux: `python3 -m venv .venv` then `source .venv/bin/activate`
3. Install dependencies: `pip install -r requirements.txt`
4. Copy `.env.example` to `.env`.
5. Edit `.env` and set unique usernames, strong passwords, and a long random `FLASK_SECRET_KEY`.
6. Run: `python app.py`
7. Open `http://127.0.0.1:5000` in your browser.

The application creates `dispensary.db` locally when initialized. The database and `.env` are intentionally excluded from Git. Do not put real employee, patient, company or operational data in a public repository.

## Configuration
All login credentials and the Flask session signing key are read from environment variables. Never commit `.env` or share its contents.

## Security note
This repository is intended as a local demonstration/portfolio project. Before internet-facing deployment, add CSRF protection, HTTPS, production-grade authentication/password hashing, rate limiting and a production WSGI server. Do not use demo credentials or real operational data.

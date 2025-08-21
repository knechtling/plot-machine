# Dash Starter Project

A minimal Dash application with Plotly for quick visualization.

## Quick Start

1) Create and activate a virtual environment
- macOS/Linux (bash/zsh):
  python3 -m venv .venv
  source .venv/bin/activate
- Windows (PowerShell):
  py -m venv .venv
  .venv\Scripts\Activate.ps1

2) Install dependencies
  pip install -r requirements.txt

3) Run the app
  python app.py

4) Open in your browser
  http://127.0.0.1:8050/

## Run locally (copy/paste)

python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
python app.py

Then open http://127.0.0.1:8050 in your browser.

## Tests (optional)

- Install pytest (if not already installed):
  pip install pytest
- Run tests from the repository root:
  pytest

## Notes
- The app exposes `server` for production WSGI servers.
- To freeze current versions later, run: `pip freeze e requirements.txt`.

## Docker (build and run)

Build:
  docker build -t plot-machine:latest .

Run (port 8050):
  docker run --rm -p 8050:8050 plot-machine:latest

Open in browser:
  http://127.0.0.1:8050/

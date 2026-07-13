# Insurance Letter Generator

A Streamlit application that converts an Excel movement export and policyholder data into the legacy Italian insurance-position DOCX letter. This rebuild intentionally preserves legacy processing behavior, including its validation and aggregation quirks.

## Local run

Prerequisite: Python 3.11 (the same runtime used by the Railway Docker image).

```bash
python3.11 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run streamlit_app.py --server.address 0.0.0.0 --server.port 8080
```

Browse to `http://127.0.0.1:8080`. The local health endpoint is `http://127.0.0.1:8080/_stcore/health`.

## Tests

```bash
python -m pip install -r requirements-dev.txt
pytest -q
```

The regression tests lock down legacy column aliases, clipboard matching, aggregation/sign/total behavior, Italian formatting, module-relative template lookup, and DOCX table structure.

## Railway

Railway builds the checked-in `Dockerfile`. It starts Streamlit as `0.0.0.0:$PORT` when Railway supplies `PORT`, falling back to `8080` only for local container runs; `railway.toml` declares `/_stcore/health` as the deployment health check. Do not set a fixed `PORT` in Railway: the platform supplies it.

Before deploying, a human must approve the access and data-processing boundary: uploads and clipboard data can contain customer identifiers, and this legacy app has no authentication or retention controls.

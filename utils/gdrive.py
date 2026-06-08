ythonimport io, os, re, json
import pandas as pd
import streamlit as st
import requests

def _file_id_from_url(url):
    for pat in [r"spreadsheets/d/([a-zA-Z0-9_-]+)",
                r"/file/d/([a-zA-Z0-9_-]+)",
                r"id=([a-zA-Z0-9_-]+)"]:
        m = re.search(pat, url)
        if m:
            return m.group(1)
    if len(url) > 20 and "/" not in url:
        return url
    raise ValueError(f"Nao foi possivel extrair file_id de: {url}")

def _download_public(file_id):
    url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
    r = requests.get(url, timeout=30)
    if r.status_code == 200 and len(r.content) > 1000:
        return r.content
    raise ConnectionError(f"Erro {r.status_code}: Verifique se o ficheiro esta partilhado publicamente.")

def load_excel_from_drive():
    file_id = (st.secrets.get("GDRIVE_FILE_ID","") or os.environ.get("GDRIVE_FILE_ID","")).strip()
    if not file_id:
        raise ValueError("GDRIVE_FILE_ID nao configurado.")
    if any(x in file_id for x in ["google","drive","docs"]):
        file_id = _file_id_from_url(file_id)
    content = _download_public(file_id)
    xl = pd.ExcelFile(io.BytesIO(content))
    return {s: xl.parse(s) for s in xl.sheet_names}

def load_demo_data():
    return {}

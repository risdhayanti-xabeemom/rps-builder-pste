"""Panel Dosen: rekap kelas/CPMK (rubrik 0-4), DPA, dan bimbingan proyek akhir.

Aplikasi front-end mandiri (panel_dosen/index.html) disematkan ke Streamlit.
Jika secrets Supabase tersedia, data tiap dosen disinkronkan ke Supabase
(login email + kata sandi, dilindungi RLS). Tanpa secrets, data tersimpan di
peramban masing-masing dosen dan dapat dicadangkan sebagai berkas JSON.
"""
from __future__ import annotations

import json
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

HTML_PATH = Path(__file__).parent / "panel_dosen" / "index.html"
MARKER = "/*__PDTE_CFG__*/{}"


def supabase_config() -> dict[str, str]:
    try:
        section = st.secrets["supabase"]
        url = str(section["url"]).rstrip("/")
        key = str(section["anon_key"])
    except Exception:
        return {}
    return {"url": url, "key": key} if url and key else {}


def render_panel_dosen() -> None:
    html = HTML_PATH.read_text(encoding="utf-8")
    config = supabase_config()
    if config:
        # Hanya anon key (publik, dibatasi RLS) yang pernah masuk ke halaman.
        html = html.replace(MARKER, json.dumps(config).replace("<", "\\u003c"), 1)
        st.caption("Penyimpanan: Supabase (masuk dengan email dosen).")
    else:
        st.caption("Penyimpanan: peramban perangkat ini. Unduh cadangan secara berkala.")
    components.html(html, height=1500, scrolling=True)

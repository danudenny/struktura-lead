import html
import io
import os
import time
from datetime import datetime
from typing import List

import openpyxl
import pandas as pd
import resend
import streamlit as st

st.set_page_config(page_title="Struktura Resend Cold Email Sender", layout="wide")


def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return os.getenv(key, default)


st.title("Struktura — Resend Cold Email Sender")
st.caption("Upload file CSV atau Excel (.xlsx), kirim secara batch lewat Resend API (`resend.Batch.send`) atau pilih satu per satu (`resend.Emails.send`).")

# --- Sidebar: Konfigurasi Resend API ---
with st.sidebar:
    st.header("Konfigurasi Resend")
    api_key = st.text_input(
        "Resend API Key",
        value=get_secret("RESEND_API_KEY"),
        type="password",
        placeholder="re_xxxxxxxxx",
    )
    sender_name = st.text_input("Nama Pengirim", value=get_secret("SENDER_NAME", "Denny — Struktura"))
    sender_email = st.text_input(
        "Email Pengirim (Domain Terverifikasi)",
        value=get_secret("SENDER_EMAIL", "denny@struktura.web.id"),
    )
    reply_to = st.text_input("Reply-To Email (Opsional)", value=get_secret("REPLY_TO", "denny@struktura.web.id"))

    st.divider()
    st.header("Pengaturan Pengiriman")
    only_pending = st.checkbox("Hanya kirim baris dengan Status 'Pending'", value=True)
    dry_run = st.checkbox("Test Mode (Simulasi tanpa memotong kuota Resend)", value=False)

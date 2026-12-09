import html
import io
import time
from datetime import datetime
from typing import List

import openpyxl
import pandas as pd
import resend
import streamlit as st

st.set_page_config(page_title="Struktura Resend Cold Email Sender", layout="wide")

st.title("Struktura — Resend Cold Email Sender")
st.caption("Upload file CSV atau Excel (.xlsx), kirim secara batch lewat Resend API (`resend.Batch.send`) atau pilih satu per satu (`resend.Emails.send`).")

# --- Sidebar: Konfigurasi Resend API ---
with st.sidebar:
    st.header("Konfigurasi Resend")
    api_key = st.text_input("Resend API Key", type="password", placeholder="re_xxxxxxxxx")
    sender_name = st.text_input("Nama Pengirim", value="Denny — Struktura")
    sender_email = st.text_input("Email Pengirim (Domain Terverifikasi)", value="onboarding@resend.dev")
    reply_to = st.text_input("Reply-To Email (Opsional)", placeholder="denny@struktura.web.id")

    st.divider()
    st.header("Pengaturan Pengiriman")
    only_pending = st.checkbox("Hanya kirim baris dengan Status 'Pending'", value=True)
    dry_run = st.checkbox("Test Mode (Simulasi tanpa memotong kuota Resend)", value=True)


def text_to_html(text: str) -> str:
    """Konversi plain text dengan baris baru menjadi HTML rapi untuk Resend."""
    escaped = html.escape(str(text))
    paragraphs = [p.replace("\n", "<br>") for p in escaped.split("\n\n")]
    return "".join(f"<p>{p}</p>" for p in paragraphs)


def format_from_header(name: str, email: str) -> str:
    clean_email = email.strip()
    clean_name = name.strip()
    return f"{clean_name} <{clean_email}>" if clean_name else clean_email


def send_via_resend_single(
    key: str,
    from_header: str,
    to_email: str,
    subject: str,
    body_text: str,
    reply_to_addr: str = "",
    is_dry_run: bool = False,
) -> tuple[bool, str]:
    if is_dry_run:
        time.sleep(0.25)
        return True, "Simulated OK (Test Mode)"

    try:
        resend.api_key = key.strip()
        params: resend.Emails.SendParams = {
            "from": from_header,
            "to": [str(to_email).strip()],
            "subject": str(subject),
            "html": text_to_html(body_text),
            "text": str(body_text),
        }
        if reply_to_addr.strip():
            params["reply_to"] = [reply_to_addr.strip()]

        response = resend.Emails.send(params)
        email_id = response.get("id", "OK") if isinstance(response, dict) else getattr(response, "id", "OK")
        return True, f"Sent (ID: {email_id})"
    except Exception as exc:
        return False, f"Error: {exc}"


def send_via_resend_batch(
    key: str,
    from_header: str,
    records: list[dict],
    reply_to_addr: str = "",
    is_dry_run: bool = False,
) -> tuple[bool, list[str], str]:
    """
    Kirim hingga 100 email sekaligus dalam 1 request API menggunakan resend.Batch.send(params).
    """
    if is_dry_run:
        time.sleep(0.5)
        return True, [f"test_id_{i+1}" for i in range(len(records))], "Simulated Batch OK"

    try:
        resend.api_key = key.strip()
        params: List[resend.Emails.SendParams] = []
        for rec in records:
            item: resend.Emails.SendParams = {
                "from": from_header,
                "to": [str(rec["Email"]).strip()],
                "subject": str(rec["Email Subject"]),
                "html": text_to_html(rec["Email Body"]),
                "text": str(rec["Email Body"]),
            }
            if reply_to_addr.strip():
                item["reply_to"] = [reply_to_addr.strip()]
            params.append(item)

        response = resend.Batch.send(params)
        data_list = response.get("data", []) if isinstance(response, dict) else getattr(response, "data", [])
        ids = []
        for i in range(len(records)):
            if i < len(data_list):
                entry = data_list[i]
                eid = entry.get("id", "OK") if isinstance(entry, dict) else getattr(entry, "id", "OK")
                ids.append(eid)
            else:
                ids.append("OK")
        return True, ids, "Batch Sent"
    except Exception as exc:
        return False, [], f"Batch Error: {exc}"


def to_excel_bytes(dataframe: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, index=False, sheet_name="Leads_Kontraktor")
    return output.getvalue()


# --- Upload File ---
uploaded_file = st.file_uploader("Upload File Leads (.csv atau .xlsx)", type=["csv", "xlsx"])

if uploaded_file is not None:
    file_key = f"{uploaded_file.name}_{uploaded_file.size}"

    if st.session_state.get("file_key") != file_key:
        if uploaded_file.name.lower().endswith(".csv"):
            df_loaded = pd.read_csv(uploaded_file)
        else:
            xls = pd.ExcelFile(uploaded_file)
            default_sheet = "Leads_Kontraktor" if "Leads_Kontraktor" in xls.sheet_names else xls.sheet_names[0]
            df_loaded = pd.read_excel(xls, sheet_name=default_sheet)

        if "Status" not in df_loaded.columns:
            df_loaded["Status"] = "Pending"
        if "Sent At" not in df_loaded.columns:
            df_loaded["Sent At"] = ""
        if "Resend ID" not in df_loaded.columns:
            df_loaded["Resend ID"] = ""

        df_loaded["Status"] = df_loaded["Status"].fillna("Pending").astype(str)
        df_loaded["Sent At"] = df_loaded["Sent At"].fillna("").astype(str)
        df_loaded["Resend ID"] = df_loaded["Resend ID"].fillna("").astype(str)

        st.session_state["df"] = df_loaded
        st.session_state["file_key"] = file_key

    df: pd.DataFrame = st.session_state["df"]

    required_cols = {"Email", "Email Subject", "Email Body"}
    missing_cols = required_cols - set(df.columns)
    if missing_cols:
        st.error(f"Kolom wajib tidak ditemukan pada file: {', '.join(missing_cols)}")
        st.stop()

    # Ringkasan Metrik
    col_m1, col_m2, col_m3, col_m4 = st.columns(4)
    col_m1.metric("Total Leads", len(df))
    col_m2.metric("Pending", int((df["Status"] == "Pending").sum()))
    col_m3.metric("Sent", int(df["Status"].str.startswith("Sent").sum()))
    col_m4.metric("Error / Failed", int(df["Status"].str.startswith("Error").sum()))

    st.divider()

    tab_bulk, tab_single, tab_data = st.tabs([
        "1. Kirim Bulk (Resend Batch API)",
        "2. Pilih & Kirim Satu per Satu",
        "3. Data & Export Hasil",
    ])

    # --- TAB 1: BULK VIA RESEND BATCH API ---
    with tab_bulk:
        st.subheader("Kirim Bulk via `resend.Batch.send`")
        st.caption("Resend Batch API mendukung hingga 100 email sekaligus dalam satu kali eksekusi.")

        target_mask = (df["Status"] == "Pending") if only_pending else pd.Series([True] * len(df), index=df.index)
        target_indices = df[target_mask].index.tolist()

        max_batch = st.number_input(
            "Jumlah email yang akan dikirim dalam batch ini (maks. 100 per batch Resend)",
            min_value=1,
            max_value=min(100, max(1, len(target_indices))),
            value=min(60, max(1, len(target_indices))),
        )
        batch_indices = target_indices[:max_batch]

        st.info(f"Siap mengirim **{len(batch_indices)}** email menggunakan `resend.Batch.send(params)`.")

        if st.button("Kirim Batch Sekarang", type="primary", disabled=len(batch_indices) == 0):
            if not dry_run and (not api_key.strip() or not sender_email.strip()):
                st.error("Isi Resend API Key dan Email Pengirim di sidebar, atau aktifkan Test Mode.")
            else:
                records_to_send = [df.loc[idx].to_dict() for idx in batch_indices]
                from_hdr = format_from_header(sender_name, sender_email)

                with st.spinner(f"Mengirim {len(records_to_send)} email via Resend Batch API..."):
                    ok, ids, msg_info = send_via_resend_batch(
                        key=api_key,
                        from_header=from_hdr,
                        records=records_to_send,
                        reply_to_addr=reply_to,
                        is_dry_run=dry_run,
                    )

                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if ok:
                    for idx, email_id in zip(batch_indices, ids):
                        st.session_state["df"].at[idx, "Status"] = "Sent (Test)" if dry_run else "Sent"
                        st.session_state["df"].at[idx, "Sent At"] = timestamp
                        st.session_state["df"].at[idx, "Resend ID"] = str(email_id)
                    st.success(f"Berhasil mengirim {len(batch_indices)} email via Resend Batch!")
                else:
                    for idx in batch_indices:
                        st.session_state["df"].at[idx, "Status"] = msg_info
                        st.session_state["df"].at[idx, "Sent At"] = timestamp
                    st.error(msg_info)

                st.rerun()

    # --- TAB 2: PILIH MANUAL & SATU PER SATU ---
    with tab_single:
        st.subheader("Pilih Multi-Target (Batch Terpilih) atau Kirim 1 per 1")

        preview_df = df.copy()
        preview_df.insert(0, "Pilih", False)
        display_cols = ["Pilih"] + [
            c for c in ["No", "Company Name", "City", "Email", "Email Subject", "Status", "Resend ID", "Sent At"]
            if c in preview_df.columns
        ]

        edited_df = st.data_editor(
            preview_df[display_cols],
            use_container_width=True,
            hide_index=True,
            column_config={
                "Pilih": st.column_config.CheckboxColumn("Pilih", default=False),
            },
            disabled=[c for c in display_cols if c != "Pilih"],
        )

        selected_indices = edited_df[edited_df["Pilih"]].index.tolist()

        if st.button(
            f"Kirim Baris Terpilih via Batch ({len(selected_indices)})",
            type="primary",
            disabled=len(selected_indices) == 0,
        ):
            if not dry_run and (not api_key.strip() or not sender_email.strip()):
                st.error("Isi Resend API Key dan Email Pengirim di sidebar, atau aktifkan Test Mode.")
            elif len(selected_indices) > 100:
                st.error("Maksimal 100 email per batch Resend.")
            else:
                records_to_send = [df.loc[idx].to_dict() for idx in selected_indices]
                from_hdr = format_from_header(sender_name, sender_email)

                with st.spinner(f"Mengirim {len(records_to_send)} email terpilih..."):
                    ok, ids, msg_info = send_via_resend_batch(
                        key=api_key,
                        from_header=from_hdr,
                        records=records_to_send,
                        reply_to_addr=reply_to,
                        is_dry_run=dry_run,
                    )

                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if ok:
                    for idx, email_id in zip(selected_indices, ids):
                        st.session_state["df"].at[idx, "Status"] = "Sent (Test)" if dry_run else "Sent"
                        st.session_state["df"].at[idx, "Sent At"] = timestamp
                        st.session_state["df"].at[idx, "Resend ID"] = str(email_id)
                    st.success(f"{len(selected_indices)} email terpilih berhasil dikirim!")
                else:
                    for idx in selected_indices:
                        st.session_state["df"].at[idx, "Status"] = msg_info
                        st.session_state["df"].at[idx, "Sent At"] = timestamp
                    st.error(msg_info)

                st.rerun()

        st.divider()
        st.markdown("#### Preview, Edit & Kirim 1 Email (`resend.Emails.send`)")
        options = [
            f"{idx + 1}. {df.at[idx, 'Company Name'] if 'Company Name' in df.columns else ''} ({df.at[idx, 'Email']}) — [{df.at[idx, 'Status']}]"
            for idx in df.index
        ]
        chosen_label = st.selectbox("Pilih 1 target:", options)
        chosen_idx = options.index(chosen_label)

        edit_subject = st.text_input("Subject", value=str(df.at[chosen_idx, "Email Subject"]), key=f"subj_{chosen_idx}")
        edit_body = st.text_area("Body Email", value=str(df.at[chosen_idx, "Email Body"]), height=240, key=f"body_{chosen_idx}")

        if st.button("Kirim 1 Email Ini Sekarang"):
            if not dry_run and (not api_key.strip() or not sender_email.strip()):
                st.error("Isi Resend API Key dan Email Pengirim di sidebar, atau aktifkan Test Mode.")
            else:
                st.session_state["df"].at[chosen_idx, "Email Subject"] = edit_subject
                st.session_state["df"].at[chosen_idx, "Email Body"] = edit_body
                from_hdr = format_from_header(sender_name, sender_email)

                ok, info = send_via_resend_single(
                    key=api_key,
                    from_header=from_hdr,
                    to_email=df.at[chosen_idx, "Email"],
                    subject=edit_subject,
                    body_text=edit_body,
                    reply_to_addr=reply_to,
                    is_dry_run=dry_run,
                )

                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if ok:
                    st.session_state["df"].at[chosen_idx, "Status"] = "Sent (Test)" if dry_run else "Sent"
                    st.session_state["df"].at[chosen_idx, "Resend ID"] = info
                else:
                    st.session_state["df"].at[chosen_idx, "Status"] = info
                st.session_state["df"].at[chosen_idx, "Sent At"] = timestamp
                st.rerun()

    # --- TAB 3: DATA & EXPORT ---
    with tab_data:
        st.subheader("Log Status & Export File")
        st.dataframe(df, use_container_width=True)

        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            st.download_button(
                label="Download Log Hasil (.xlsx)",
                data=to_excel_bytes(df),
                file_name=f"resend_outreach_log_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with col_dl2:
            st.download_button(
                label="Download Log Hasil (.csv)",
                data=df.to_csv(index=False).encode("utf-8"),
                file_name=f"resend_outreach_log_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                mime="text/csv",
            )
else:
    st.info("Upload file CSV atau Excel (misalnya `struktura_kontraktor_leads_60.xlsx`) dengan kolom `Email`, `Email Subject`, dan `Email Body`.")

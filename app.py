import re
import unicodedata
from functools import partial

import streamlit as st
from streamlit.runtime.scriptrunner import get_script_run_ctx

from core import ReportError, export, owner, package, read_report


st.set_page_config(page_title="Road Service", page_icon=":material/table_view:", layout="wide")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def alphabetic(name):
    folded = unicodedata.normalize("NFKD", name.casefold().replace("ñ", "n~"))
    key = "".join(c for c in folded if not unicodedata.combining(c))
    return name == "(sin responsable)", key, name


def uncheck():
    for key in list(st.session_state):
        if key.startswith("person_"):
            st.session_state[key] = False


def clear_session():
    ctx = get_script_run_ctx()
    if ctx is not None:
        ctx.uploaded_file_mgr.remove_session_files(ctx.session_id)
    next_id = st.session_state.get("upload_id", 0) + 1
    st.session_state.clear()
    st.session_state.upload_id = next_id


def display_report(rows, file_id):
    users = sorted({owner(values) for _, values in rows}, key=alphabetic)
    left, right = st.columns([1, 1], gap="large")
    chosen = []
    with left:
        st.subheader("Responsables", anchor=False)
        with st.container(height=310 if len(users) > 8 else "content", border=True, gap=None):
            for index, user in enumerate(users):
                # Los nombres se muestran como texto, sin interpretar enlaces de Markdown.
                label = re.sub(r"([^\w\s])", r"\\\1", user)
                if st.checkbox(label, key=f"person_{file_id}_{index}", width="stretch"):
                    chosen.append(user)
        st.button("Quitar filtro", on_click=uncheck, disabled=not chosen, type="tertiary")

    allowed = set(chosen)
    filtered = [row for row in rows if owner(row[1]) in allowed] if chosen else rows
    with right:
        st.subheader("Descargas", anchor=False)
        st.caption("Se incluyen solo los responsables marcados." if chosen
                   else "Sin selección se incluye a todo el equipo.")
        st.download_button(
            "Descargar Excel filtrado" if chosen else "Descargar Excel completo",
            partial(export, filtered),
            file_name="fups_filtrado.xlsx" if chosen else "fups.xlsx", mime=XLSX,
            type="primary", icon=":material/download:", width="stretch", on_click="ignore",
        )
        if len(chosen) != 1:
            st.download_button(
                "ZIP individual por responsable",
                partial(package, filtered, chosen or users, "fups", True),
                file_name="fups_individuales.zip", mime="application/zip",
                icon=":material/folder_zip:", width="stretch", on_click="ignore",
            )
        st.button("Limpiar sesión", icon=":material/delete_sweep:", type="tertiary",
                  on_click=clear_session, help="Quita el archivo y el filtro de esta sesión.")


def main():
    st.html("""
    <style>
    .block-container{max-width:960px;padding-top:4rem;padding-bottom:2rem}
    [data-testid="stHeader"]{background:transparent}
    [data-testid="stFileUploaderDropzone"]{padding:1.35rem;border:1px dashed #90aac5;background:#f7faff}
    [data-testid="stCheckbox"]{min-height:2.1rem}
    [data-testid="stCheckbox"] label{margin:0}
    h1{font-size:clamp(28px,4vw,36px);letter-spacing:-1px;padding-bottom:0}
    h3{font-size:1.1rem}
    </style>
    """)
    st.title("Road Service", anchor=False)
    uploaded = st.file_uploader(
        "Sube tu Excel para darle formato", type=["xlsx"],
        key=f"upload_{st.session_state.get('upload_id', 0)}", max_upload_size=20,
    )
    if uploaded is None:
        st.session_state.pop("report", None)
        return

    try:
        if st.session_state.get("report", (None,))[0] != uploaded.file_id:
            st.session_state.pop("report", None)
            _, rows = read_report(uploaded.getvalue())
            st.session_state.report = uploaded.file_id, rows
        rows = st.session_state.report[1]
    except ReportError as exc:
        st.error(str(exc))
    except Exception:
        st.error("No se pudo leer el archivo. Usa el Excel original en formato .xlsx sin contraseña.")
    else:
        display_report(rows, uploaded.file_id)


main()

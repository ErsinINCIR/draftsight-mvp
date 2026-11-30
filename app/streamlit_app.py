import streamlit as st

from database import (
    DATABASE_PATH,
    SOURCE_DWG,
    create_input_and_job,
    initialize_database,
    list_drawing_jobs,
    list_test_inputs,
)


st.set_page_config(
    page_title="DraftSight Teknik MVP",
    page_icon="🧪",
    layout="wide",
)

initialize_database()

st.title("DraftSight 2026 Teknik MVP")
st.caption("Web → SQLite → Python Worker → DraftSight → Yeni DWG")

st.warning(
    "Bu deneysel MVP'de drawing_number değeri, "
    "MCB block instance'larındaki MCB_NAME attribute'una yazılır."
)

with st.form("drawing_job_form", clear_on_submit=True):
    project_name = st.text_input(
        "project_name",
        placeholder="Chassis Automation Test",
    )

    drawing_number = st.text_input(
        "drawing_number",
        placeholder="MCB 24",
    )

    description = st.text_area(
        "description",
        placeholder="İlk uçtan uca DraftSight testi",
    )

    submitted = st.form_submit_button(
        "Çizim işi oluştur",
        type="primary",
    )

if submitted:
    values = {
        "project_name": project_name.strip(),
        "drawing_number": drawing_number.strip(),
        "description": description.strip(),
    }

    missing_fields = [
        field_name
        for field_name, value in values.items()
        if not value
    ]

    if missing_fields:
        st.error(
            "Eksik alanlar: " + ", ".join(missing_fields)
        )
    elif not SOURCE_DWG.exists():
        st.error(f"Kaynak DWG bulunamadı: {SOURCE_DWG}")
    else:
        try:
            input_id, job_id = create_input_and_job(**values)

            st.success(
                f"Kayıt oluşturuldu. Input ID: {input_id}, "
                f"Job ID: {job_id}, Durum: PENDING"
            )
        except Exception as exc:
            st.exception(exc)

left_column, right_column = st.columns(2)

with left_column:
    st.subheader("Çizim işleri")

    if st.button("Durumları yenile", type="secondary"):
        st.rerun()

    jobs = list_drawing_jobs()

    if jobs:
        st.dataframe(
            jobs,
            width="stretch",
            hide_index=True,
        )
    else:
        st.info("Henüz çizim işi bulunmuyor.")

with right_column:
    st.subheader("Test girdileri")

    inputs = list_test_inputs()

    if inputs:
        st.dataframe(
            inputs,
            width="stretch",
            hide_index=True,
        )
    else:
        st.info("Henüz test girdisi bulunmuyor.")

st.divider()
st.caption(f"SQLite: {DATABASE_PATH}")
st.caption(f"Salt okunur kaynak DWG: {SOURCE_DWG}")

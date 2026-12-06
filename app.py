"""Price uploaded tender workbooks in memory using the embedded 2026 catalog."""

from io import BytesIO
from zipfile import BadZipFile

import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from database import CatalogError, find_prices
from schedule import ScheduleFormatError, populate_schedule


def clear_result() -> None:
    st.session_state.pop("pricing_result", None)


st.set_page_config(page_title="İhale Asistanı", page_icon="🏗️", layout="centered")
st.title("İhale Asistanı")
st.write("Teklif cetvelinizdeki pozları PTT, ÇŞB ve KTB 2026 yerel fiyat kataloğuyla eşleştirin.")

uploaded_file = st.file_uploader("Birim Fiyat Teklif Cetveli yükleyin", type=["xlsx"], on_change=clear_result)

if uploaded_file is not None and st.button("Fiyatlandır"):
    clear_result()
    with st.spinner("Pozlar 2026 fiyat kataloğuyla eşleştiriliyor…"):
        try:
            workbook = load_workbook(BytesIO(uploaded_file.getvalue()), rich_text=True)
            try:
                result = populate_schedule(workbook, find_prices)
                output = BytesIO()
                workbook.save(output)
            finally:
                workbook.close()
        except (CatalogError, ScheduleFormatError) as exc:
            st.error(str(exc))
        except (OSError, BadZipFile, InvalidFileException, SyntaxError, ValueError):
            st.error("Excel dosyası işlenemedi. Geçerli bir .xlsx dosyası yükleyin.")
        else:
            st.session_state.pricing_result = (uploaded_file.name, result, output.getvalue())

if uploaded_file is not None and "pricing_result" in st.session_state:
    source_name, result, file_data = st.session_state.pricing_result
    matched, unmatched = st.columns(2)
    matched.metric("Fiyatlandırılan kalem", result.matched)
    unmatched.metric("Eşleşmeyen kalem", len(result.unmatched))
    st.download_button(
        label="Fiyatlandırılmış dosyayı indir",
        data=file_data,
        file_name=f"FİYATLI_{source_name}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    if result.unmatched:
        with st.expander("Anomali raporu", expanded=True):
            st.dataframe(
                [{"Satır": item.row, "Poz No": item.code, "İş Tanımı": item.description} for item in result.unmatched],
                hide_index=True,
            )
    if result.skipped_rows:
        rows = ", ".join(map(str, result.skipped_rows))
        st.warning(f"Birleşik hücre, fiyat formülü veya geçersiz miktar nedeniyle inceleme gereken satırlar {rows}")

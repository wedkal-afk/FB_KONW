import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Konwerter Raportów Meta", page_icon="📊")

st.title("📊 Konwerter CSV -> Excel")
st.write("Wgraj plik CSV wyeksportowany z Meta Business Suite, aby otrzymać czytelny plik Excel.")

uploaded_file = st.file_uploader("Wybierz plik CSV", type=['csv'])

if uploaded_file is not None:
    try:
        # Odczyt pliku (Meta zazwyczaj używa kodowania utf-8)
        df = pd.read_csv(uploaded_file)
        
        st.success("Plik wgrany poprawnie!")
        st.write("Podgląd danych (pierwsze 5 wierszy):")
        st.dataframe(df.head())

        # Konwersja do Excela w pamięci (bez zapisywania na dysku serwera)
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Raport')
        
        processed_data = output.getvalue()

        st.download_button(
            label="📥 Pobierz plik jako Excel (.xlsx)",
            data=processed_data,
            file_name="raport_meta_konwersja.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        st.error(f"Wystąpił błąd podczas przetwarzania: {e}")
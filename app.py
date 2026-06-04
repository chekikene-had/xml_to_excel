import streamlit as st
import pandas as pd
import xml.etree.ElementTree as ET
import io

st.title("XML ➜ Excel Converter")

uploaded_file = st.file_uploader("Upload your XML file", type=["xml"])

if uploaded_file is not None:
    # Lire XML
    tree = ET.parse(uploaded_file)
    root = tree.getroot()

    data = []

    # lire INDIVIDUAL (adapté à ton fichier ONU)
    for individual in root.findall(".//INDIVIDUAL"):
        row = {
            "DATAID": individual.findtext("DATAID"),
            "FIRST_NAME": individual.findtext("FIRST_NAME"),
            "SECOND_NAME": individual.findtext("SECOND_NAME"),
            "THIRD_NAME": individual.findtext("THIRD_NAME"),
            "UN_LIST_TYPE": individual.findtext("UN_LIST_TYPE"),
            "REFERENCE_NUMBER": individual.findtext("REFERENCE_NUMBER"),
            "LISTED_ON": individual.findtext("LISTED_ON"),
        }
        data.append(row)

    df = pd.DataFrame(data)

    st.success(f"{len(df)} lignes chargées")

    st.dataframe(df)

    # Export Excel en mémoire
    output = io.BytesIO()
    df.to_excel(output, index=False, engine='openpyxl')
    output.seek(0)

    st.download_button(
        label="Download Excel",
        data=output,
        file_name="ONU.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
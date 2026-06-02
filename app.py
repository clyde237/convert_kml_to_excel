import streamlit as st
import tempfile
import os
from main import parse_kml, write_excel

st.set_page_config(page_title="Convertisseur KML vers Excel", page_icon="🗺️", layout="wide")

st.title("🗺️ Convertisseur KML vers Excel")
st.markdown("Importez vos fichiers KML et téléchargez un fichier Excel contenant toutes les données extraites.")

if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

uploaded_files = st.file_uploader(
    "Choisissez un ou plusieurs fichiers KML", 
    type=["kml"], 
    accept_multiple_files=True,
    key=f"uploader_{st.session_state.uploader_key}"
)

if uploaded_files:
    col1, col2 = st.columns([1, 1])
    with col1:
        if st.button("🗑️ Vider la zone d'upload", use_container_width=True):
            st.session_state.uploader_key += 1
            st.rerun()
    with col2:
        convert_btn = st.button("Convertir en Excel", type="primary", use_container_width=True)

    if convert_btn:
        with st.spinner("Conversion en cours..."):
            all_rows = []
            errors = []
            
            # Utilisation d'un dossier temporaire pour stocker les fichiers avec leur nom d'origine
            with tempfile.TemporaryDirectory() as temp_dir:
                for uploaded_file in uploaded_files:
                    file_path = os.path.join(temp_dir, uploaded_file.name)
                    with open(file_path, "wb") as f:
                        f.write(uploaded_file.getvalue())
                    
                    try:
                        rows = parse_kml(file_path)
                        all_rows.extend(rows)
                    except Exception as e:
                        errors.append(f"Erreur avec {uploaded_file.name}: {str(e)}")
                
                if errors:
                    for error in errors:
                        st.error(error)
                
                if all_rows:
                    output_excel = os.path.join(temp_dir, "polygones_export.xlsx")
                    try:
                        write_excel(all_rows, output_excel)
                        
                        with open(output_excel, "rb") as f:
                            excel_data = f.read()
                            
                        st.success(f"✅ Conversion réussie ! {len(all_rows)} placemarks extraits.")
                        st.download_button(
                            label="📥 Télécharger le fichier Excel",
                            data=excel_data,
                            file_name="polygones_export.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    except Exception as e:
                        st.error(f"Erreur lors de la création du fichier Excel : {str(e)}")
                else:
                    st.warning("Aucune donnée n'a été extraite des fichiers fournis.")

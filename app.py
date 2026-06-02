import streamlit as st
import tempfile
import os
from main import parse_kml, write_excel

st.set_page_config(page_title="Convertisseur KML vers Excel", page_icon="🗺️", layout="wide")

st.title("🗺️ Convertisseur KML vers Excel")
st.markdown("Importez vos fichiers KML et téléchargez un fichier Excel contenant toutes les données extraites.")

uploaded_files = st.file_uploader("Choisissez un ou plusieurs fichiers KML", type=["kml"], accept_multiple_files=True)

if uploaded_files:
    if st.button("Convertir en Excel", type="primary"):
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

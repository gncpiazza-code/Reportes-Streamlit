import streamlit as st
import importlib
import os
import inspect

st.set_page_config(page_title="Reporteador Dinámico", layout="wide")

def main():
    st.title("Sistema de Reportes")

    # --- Sidebar ---
    st.sidebar.header("Configuración")

    # 1. Escanear carpeta features
    features_dir = "features"
    modules = []
    if os.path.exists(features_dir):
        for f in os.listdir(features_dir):
            # Aquí estaba el error: validamos que sea .py, distinto de init y que no empiece con _
            if f.endswith(".py") and f != "__init__.py" and not f.startswith("_"):
                modules.append(f[:-3])

    # 2. Selector de Feature
    selected_feature = st.sidebar.selectbox("Selecciona Reporte", modules)

    # 3. Uploader global
    uploaded_file = st.sidebar.file_uploader("Cargar Datos", type=["xlsx", "xls", "csv"])

    # --- Renderizado Dinámico ---
    if selected_feature:
        try:
            # Importar módulo dinámicamente
            mod = importlib.import_module(f"features.{selected_feature}")

            # Verificar si tiene función render
            if hasattr(mod, "render"):
                # Inspeccionar firma para saber si acepta uploaded_file
                sig = inspect.signature(mod.render)
                if "uploaded_file" in sig.parameters:
                    mod.render(uploaded_file=uploaded_file)
                else:
                    mod.render()
            else:
                st.error(f"El módulo {selected_feature} no tiene una función 'render()'.")

        except Exception as e:
            st.error("Error ejecutando el reporte:")
            st.exception(e)
    else:
        st.info("No se encontraron reportes en la carpeta /features.")

if __name__ == "__main__":
    main()
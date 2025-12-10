import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.title("📊 Limpieza y Ordenamiento de Libro Mayor – Cuenta 60 Importaciones")
st.write("Página de contabilidad")

uploaded_file = st.file_uploader("Sube tu archivo Excel (Libro Mayor)", type=["xlsx"])

def extraer_pedido(glosa):
    match = re.search(r'PED\.?\s*(\d+)', str(glosa), re.IGNORECASE)
    if match:
        return int(match.group(1))
    return float('inf')

def extraer_cuenta(sub):
    sub = str(sub)
    if "Cuenta:" in sub:
        texto = sub.split("Cuenta:")[-1].strip()
        texto = texto.replace("Saldo mes anterior:", "").strip()
        partes = texto.split(maxsplit=1)
        if len(partes) == 2:
            return partes[0], partes[1]
        elif len(partes) == 1:
            return partes[0], None
    return None, None

if uploaded_file:
    df = pd.read_excel(uploaded_file)
    required_cols = ["Glosa", "Sub.", "Fec.Reg."]
    if not all(col in df.columns for col in required_cols):
        st.error(f"El archivo debe contener las columnas: {', '.join(required_cols)}")
    else:
        df["PED_NUM"] = df["Glosa"].apply(extraer_pedido)
        df[["Cuenta_Numero", "Cuenta_Nombre"]] = df["Sub."].apply(lambda x: pd.Series(extraer_cuenta(x)))

        # Propagar cuentas
        cuenta_num_actual = None
        cuenta_nom_actual = None
        for i, valor in enumerate(df["Sub."]):
            if isinstance(valor, str) and valor.strip().startswith("Cuenta:"):
                cuenta_num_actual, cuenta_nom_actual = extraer_cuenta(valor)
            else:
                df.at[i, "Cuenta_Numero"] = cuenta_num_actual
                df.at[i, "Cuenta_Nombre"] = cuenta_nom_actual

        # Filtrar filas válidas
        df = df[df.apply(lambda row: pd.notna(row["Glosa"]) and row["Glosa"].strip() != "" and "Total" not in row["Glosa"] and "Saldo" not in row["Glosa"], axis=1)].reset_index(drop=True)

        # Ordenar
        df["Fec.Reg."] = pd.to_datetime(df["Fec.Reg."], errors='coerce')
        df = df.sort_values(by=["PED_NUM", "Fec.Reg."], ascending=[True, True])
        df = df.drop(columns=["PED_NUM"])

        st.success("Archivo procesado correctamente ✔")
        st.dataframe(df.head(50))

        # Descargar Excel
        buffer = BytesIO()
        df.to_excel(buffer, index=False)
        buffer.seek(0)
        st.download_button(
            label="⬇ Descargar archivo limpio",
            data=buffer,
            file_name="resultado_final_limpio.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

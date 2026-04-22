import pandas as pd
import os

# =========================
# 1. Detectar carpeta del script
# =========================
base_path = os.path.dirname(__file__)

input_path = os.path.join(base_path, "input")
output_path = os.path.join(base_path, "output")

# =========================
# 2. Buscar archivos automáticamente
# =========================
archivos = os.listdir(input_path)

excel_file = [f for f in archivos if f.endswith(".xlsx")][0]
csv_file = [f for f in archivos if f.endswith(".csv")][0]

archivo_base = os.path.join(input_path, excel_file)
archivo_prov = os.path.join(input_path, csv_file)

print("Excel encontrado:", excel_file)
print("CSV encontrado:", csv_file)

# =========================
# 3. Función CSV inteligente
# =========================
def leer_csv_inteligente(ruta):
    # intento automático
    df = pd.read_csv(ruta, encoding="utf-8-sig", sep=None, engine="python")

    # si todo viene en una sola columna
    if len(df.columns) == 1:
        print("CSV en una sola columna → corrigiendo...")

        df = pd.read_csv(ruta, encoding="latin1", header=None)
        df = df[0].str.split(",", expand=True)

        df.columns = df.iloc[0]
        df = df[1:]

    # limpiar columnas
    df.columns = df.columns.str.strip().str.upper()

    return df

# =========================
# 4. Función para encontrar columnas
# =========================
def encontrar_columna(df, nombre_objetivo):
    nombre_objetivo = nombre_objetivo.upper()

    for col in df.columns:
        col_limpia = col.strip().upper()
        if nombre_objetivo in col_limpia:
            return col

    raise ValueError(f"No se encontró columna similar a: {nombre_objetivo}")

# =========================
# 5. Leer archivos
# =========================
df_base = pd.read_excel(archivo_base)
df_prov = leer_csv_inteligente(archivo_prov)

# =========================
# 6. Limpiar columnas base
# =========================
df_base.columns = df_base.columns.str.strip()

# =========================
# 7. Normalizar texto
# =========================
def normalizar(texto):
    if pd.isna(texto):
        return ""
    return str(texto).strip().lower()

# =========================
# 8. Detectar columnas dinámicamente
# =========================
col_ticket_prov = encontrar_columna(df_prov, "TICKET")
col_proveedor_prov = encontrar_columna(df_prov, "PROVEEDOR")

print("Columna TICKET detectada:", col_ticket_prov)
print("Columna PROVEEDOR detectada:", col_proveedor_prov)

# =========================
# 9. Crear columnas normalizadas
# =========================
df_base["proveedor_norm"] = df_base["Responsable"].apply(normalizar)
df_prov["proveedor_norm"] = df_prov[col_proveedor_prov].apply(normalizar)

# =========================
# 10. Crear llaves
# =========================
df_base["key"] = df_base["ticket_megacable"].astype(str) + "|" + df_base["proveedor_norm"]
df_prov["key"] = df_prov[col_ticket_prov].astype(str) + "|" + df_prov["proveedor_norm"]

# =========================
# 11. Comparaciones
# =========================
coinciden = df_prov[df_prov["key"].isin(df_base["key"])]
no_en_base = df_prov[~df_prov["key"].isin(df_base["key"])]
extra_en_base = df_base[~df_base["key"].isin(df_prov["key"])]

# =========================
# 12. Guardar resultado
# =========================
os.makedirs(output_path, exist_ok=True)

output_file = os.path.join(output_path, "resultado.xlsx")

with pd.ExcelWriter(output_file) as writer:
    coinciden.to_excel(writer, sheet_name="Coinciden", index=False)
    no_en_base.to_excel(writer, sheet_name="No_en_base", index=False)
    extra_en_base.to_excel(writer, sheet_name="Extra_en_base", index=False)

print("Resultado generado en:", output_file)
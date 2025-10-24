import os
import pandas as pd

# 📂 Rutas
ruta_carpeta = r"C:\Users\PC\Desktop\proyecto\imagenes\imagenes_01"
ruta_excel = r"C:\Users\PC\Desktop\proyecto\imagenes\imagenes_01\adsdas.xlsx"

# 📑 Leer Excel
df = pd.read_excel(ruta_excel, engine="openpyxl")

# ✅ Limpiar códigos de barras (quitar espacios, pasar a string sin decimales)
df["Código Barra"] = df["Código Barra"].astype(str).str.strip().str.replace(".0", "", regex=False)

# 📂 Obtener lista de imágenes
extensiones = (".jpg", ".jpeg", ".png")
imagenes = [f for f in os.listdir(ruta_carpeta) if f.lower().endswith(extensiones)]

# Extraer códigos de las imágenes (ej: "12345.jpg" -> "12345")
codigos_imagenes = [os.path.splitext(img)[0] for img in imagenes]

# 🔎 Filtrar productos que no tienen imagen
faltantes = df[~df["Código Barra"].isin(codigos_imagenes)][["Código Barra", "Nombre del Productos"]]

# ✅ Guardar solo los faltantes en un nuevo Excel
salida = r"C:\Users\PC\Desktop\proyecto\imagenes\faltantes.xlsx"
faltantes.to_excel(salida, index=False)

print(f"✅ Archivo generado: {salida}")
print(f"Productos sin imagen: {len(faltantes)}")

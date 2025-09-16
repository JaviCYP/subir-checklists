import firebase_admin
from firebase_admin import credentials, firestore
import openpyxl

# 1️⃣ Conectar con Firestore
cred = credentials.Certificate("testfb-cf9f4-firebase-adminsdk-foq5o-576d1b6b7d.json")   
firebase_admin.initialize_app(cred)
db = firestore.client()

# 2️⃣ Cargar el archivo Excel
file_path = "Descripcions.xlsx"  # Ruta al archivo
wb = openpyxl.load_workbook(file_path, data_only=True)  # Cargar con valores calculados
sheet = wb.active  # Usar la primera hoja

# 3️⃣ Limpiar valores
def clean_value(value):
    return "-" if value is None else str(value).strip()

# 4️⃣ Extraer los valores de las celdas relevantes

datos_categoria = {
    "Posicion": clean_value(sheet["AJ3"].value),  # Célula donde está "JUNIOR ANALYST"
    "Trabajo_Identificacion": clean_value(sheet["AJ4"].value),  # "01"
    "Proximo_Cargo": clean_value(sheet["AL4"].value),  # "Consultant / Specialist Consultant"
    "Categorias": clean_value(sheet["AJ5"].value),  # "JA1"
    "Reporting_A": clean_value(sheet["AL5"].value),  # "Manager / Specialist Manager"
    "Objetivo_Puesto": clean_value(sheet["AJ7"].value),  # "Desarrollar habilidades..."
    "Funciones_Responsabilidades": clean_value(sheet["AJ8"].value),  # "Toma de datos..."
    "Expectativas": clean_value(sheet["AJ9"].value),  # "Desarrollar habilidades..."
    "Requisitos_Experiencia": clean_value(sheet["AJ11"].value),  # "Experiencia previa..."
    "Requisitos_Experiencia_Valorables": clean_value(sheet["AJ12"].value),  # "Experiencia previa..."
    "Requisitos_Educacion": clean_value(sheet["AJ13"].value),  # "Grado de ingeniería"
    "Requisitos_Educacion_Valorables": clean_value(sheet["AJ14"].value),  # "Master en Supply Chain..."
    "Habilidades_Requeridas": clean_value(sheet["AJ15"].value),  # "Master en Supply Chain..."
    "Rango_Salarial": clean_value(sheet["AJ17"].value),  # "Master en Supply Chain..."
}

# 5️⃣ Subir los datos de la posición a Firestore
categoria_id = str(datos_categoria["Posicion"]).lower().replace(" ", "_")  # Convertimos la posición a string y la hacemos en minúsculas

# Crear documento para la posición en la colección M_CATEGORIAS
categoria_ref = db.collection("M_CATEGORIAS").document(categoria_id)

# Guardar los datos de la posición en Firestore
categoria_ref.set(datos_categoria)

print(f"✅ Datos de la categoría {categoria_id} subidos correctamente a Firestore.")


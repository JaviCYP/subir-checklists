import firebase_admin
from firebase_admin import credentials, firestore
import pandas as pd
import openpyxl
import json

# 1️⃣ Conectar con Firestore
cred = credentials.Certificate("checklistmbe-firebase-adminsdk-e035n-6a46a8b686.json")  
firebase_admin.initialize_app(cred)
db = firestore.client()

# 1️⃣ Cargar el archivo Excel
file_path = "61008_CL_Rev01.xlsx"
wb = openpyxl.load_workbook(file_path, data_only=True)  # Cargar con valores calculados
sheet = wb.active  # Usar la primera hoja

# 2️⃣ Detectar las opciones seleccionadas
def get_selected_option(row, col_left, col_right, option_1, option_2):
    """
    Detecta en qué columna está la "X" y devuelve la opción seleccionada.
    Si no hay "X", devuelve "No seleccionado".
    """
    x_left = str(sheet.cell(row=row, column=col_left).value).strip().upper()  # Verificar celda izquierda
    x_right = str(sheet.cell(row=row, column=col_right).value).strip().upper()  # Verificar celda derecha

    if x_right == "X":
        return option_2  # Si la "X" está en la segunda opción (Ejemplo: "Manual")
    elif x_left == "X":
        return option_1  # Si la "X" está en la primera opción (Ejemplo: "Automático")
    else:
        return "-"  # Si ninguna opción tiene "X"



# Función para convertir valores None en ""
def clean_value(value):
    return "-" if value is None else str(value).strip()  # Si es None, devuelve "", si no, lo convierte en string y elimina espacios

datos_LT = {
    "Numero_LT": clean_value(sheet["E7"].value),  # Célula donde está "Nº LT"
    "Descripcion": clean_value(sheet["E8"].value),  # Célula donde está "DESCRIPCIÓN"
    "Linea": clean_value(sheet["E9"].value),  # Célula donde está "LINEA"
    "SLTA": clean_value(sheet["C11"].value),  
    "SLTM": clean_value(sheet["D11"].value), 
    "SLTE": clean_value(sheet["E11"].value), 
    "ULT": clean_value(sheet["F11"].value),  
    "ADR": clean_value(sheet["H11"].value),  
    "ESD": clean_value(sheet["I11"].value), 
    "Carga": clean_value(get_selected_option(14, 6, 7, "Automático", "Manual")),
    "Descarga": clean_value(get_selected_option(15, 6, 7, "Automático", "Manual")),
    "Placa_Central": clean_value(get_selected_option(16, 6, 7, "Sí", "No")),
    "Tipo_Placa": clean_value(get_selected_option(17, 6, 7, "Estándar", "Especial")),
    "Capacidad_LTs": clean_value(sheet["O8"].value),  # Donde está "CAPACIDAD LTs"
    "Piezas_individuales": clean_value(sheet["O9"].value),  
    "KIT": clean_value(sheet["O10"].value), 
    "APILABILIDAD:_1+_LL": clean_value(sheet["O11"].value),  
    "APILABILIDAD:_1+_V": clean_value(sheet["O13"].value),
    "PESO_MAX_PIEZA/KIT": clean_value(sheet["O15"].value), 
    "TARA": clean_value(sheet["O16"].value), 
    "Bruto": clean_value(sheet["O17"].value),
    "Ancho_(X)": clean_value(sheet["T9"].value), 
    "Largo_(Y)": clean_value(sheet["T10"].value), 
    "H_Fijo_(Z)": clean_value(sheet["T11"].value), 
    "H_1+1": clean_value(sheet["T13"].value),
    "Plegable": clean_value(get_selected_option(15, 20, 22, "Sí", "No")),
    "H_plegado": clean_value(sheet["T16"].value),
    "Km_LT": clean_value(sheet["T17"].value),  # "Km LT"
    "PINTURA": clean_value(sheet["Z7"].value),
    "Placa_Ident": clean_value(sheet["AB8"].value),
    "Marca_V/A": clean_value(sheet["AC8"].value),
    "Descrip.": clean_value(sheet["AB9"].value),
    #"Marca_I/D": sheet["AC9"].value,
    #"Tracker": sheet["AB10"].value,
    "Tags": clean_value(sheet["AC9"].value),
    #"P._Limpieza": sheet["AB11"].value,
    #"P._Mantenimiento": sheet["AC11"].value,
    #"Moby": sheet["AC13"].value,
    "LTs": clean_value(get_selected_option(11, 28, 29, "Nuevo", "Modificado")),
    "Planificador_MBE": clean_value(sheet["AB15"].value),  # "PLANIFICADOR MBE"
    "Fabricante_LTs": clean_value(sheet["AB16"].value),  # "FABRICANTE LTs"
    "Proveedor_Pieza": clean_value(sheet["AB17"].value),  # "PROVEEDOR PIEZA"
}


# 5️⃣ Subir los datos generales de la LT a Firestore
lt_id = str(datos_LT["Numero_LT"])  # Convertimos el número a string
revision_prefijo = str(sheet["N5"].value).strip()  # Esto obtendría "Rev."
revision_numero = str(sheet["O5"].value).strip()   # Esto obtendría "00"

# Concatenar ambas partes para formar el ID de la revisión
revision_id = "Rev.01"  # Resultado: "Rev.00"

# Reemplazar cualquier punto en el nombre si Firestore no lo acepta bien
revision_id = revision_id.replace(".", "")  # Resultado: "Rev00"

print(f"📌 Usando revisión: {revision_id}")
lt_ref = db.collection("LT").document(lt_id)  # 📂 LT > 📄 64016
lt_ref.set({"existe": True}, merge=True)
revisiones_ref = lt_ref.collection("Revisiones").document(revision_id)  # 📂 Revisiones > 📄 Rev06
revisiones_ref.set(datos_LT)  # Guarda los datos generales de la LT en Rev06


# 6️⃣ Leer el archivo Excel desde la fila 26, seleccionando columnas B y C para las preguntas
df = pd.read_excel(file_path, header=25, usecols="B:C")  
df.columns = ["Identificador", "Pregunta"]  
df = df.dropna()  

# 7️⃣ Subir las preguntas como documentos en la subcolección "Preguntas"
preguntas_ref = revisiones_ref.collection("Preguntas")

for index, row in df.iterrows():
    identificador = row["Identificador"]  # Ejemplo: "1.1"
    pregunta = row["Pregunta"]  # Texto de la pregunta
    
    # Obtener número de apartado (antes del punto) y número de pregunta (después del punto)
    seccion, numero = identificador.split(".")
    
    # Construir el identificador en Firestore (cl1pX.YY)
    doc_id = f"cl1p{seccion}.{int(numero):02d}"  # Esto convierte "1.1" en "cl1p1.01"

     # Construir el nuevo formato del texto (Ejemplo: "1.4 Verificar presencia...")
    texto_formateado = f"{identificador} {pregunta}"
    
    # Estructura para Firestore
    data = {"texto": texto_formateado,
        "infoAdicional": {},
        "imagen": [""]  # Puedes cambiar esto si quieres manejar imágenes
    }
    preguntas_ref.document(doc_id).set(data)  # 📌 Esta línea sube la pregunta a Firestore
    print(f"✅ Pregunta {doc_id} subida correctamente.")
print("✅ Datos estructurados subidos correctamente a Firestore.")

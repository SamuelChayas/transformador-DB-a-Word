import psycopg2
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL

# --- Funciones ---

def get_table_names(host, dbname, user, password):
    """Obtiene los nombres de todas las tablas en una base de datos."""
    conn = None
    table_names = []
    print(f"DEBUG: Intentando conectar a la base de datos '{dbname}' para obtener nombres de tablas...") # Nuevo
    try:
        conn = psycopg2.connect(host=host, database=dbname, user=user, password=password)
        cursor = conn.cursor()
        cursor.execute("""
            SELECT table_name
            FROM information_schema.tables
            WHERE table_schema = 'public' AND table_type = 'BASE TABLE'
            ORDER BY table_name;
        """)
        table_names = [row[0] for row in cursor.fetchall()]
        cursor.close()
        print(f"DEBUG: Conexión exitosa. Se encontraron {len(table_names)} tablas.") # Nuevo
    except (Exception, psycopg2.Error) as error:
        print(f"ERROR: Fallo en get_table_names para '{dbname}': {error}") # Modificado para destacar
    finally:
        if conn:
            conn.close()
            print("DEBUG: Conexión cerrada para get_table_names.") # Nuevo
    return table_names

def get_table_schema(host, dbname, user, password, table_name):
    """Extrae el esquema (columnas, tipos de datos, descripciones) de una tabla específica."""
    conn = None
    df = pd.DataFrame()
    print(f"DEBUG: Intentando extraer esquema para la tabla '{table_name}'...") # Nuevo
    try:
        conn = psycopg2.connect(host=host, database=dbname, user=user, password=password)
        cursor = conn.cursor()
        
        query = f"""
            SELECT
                c.column_name AS Campo,       
                c.data_type AS "Tipo de dato",
                pg_catalog.col_description(
                    (SELECT oid FROM pg_class WHERE relname = '{table_name}')::oid,
                    c.ordinal_position
                ) AS Descripción
            FROM
                information_schema.columns c
            WHERE
                c.table_schema = 'public' AND c.table_name = '{table_name}'
            ORDER BY
                c.ordinal_position;
        """
        cursor.execute(query)
        col_names = [desc[0] for desc in cursor.description]
        
        print(f"DEBUG: Columnas recibidas para la tabla '{table_name}': {col_names}") 
        
        data = cursor.fetchall()
        df = pd.DataFrame(data, columns=col_names)
        cursor.close()
        print(f"DEBUG: Esquema de '{table_name}' extraído correctamente.") # Nuevo
    except (Exception, psycopg2.Error) as error:
        print(f"ERROR: Fallo en get_table_schema para '{table_name}': {error}") # Modificado para destacar
    finally:
        if conn:
            conn.close()
            print(f"DEBUG: Conexión cerrada para get_table_schema de '{table_name}'.") # Nuevo
    return df

def add_schema_to_word_document(document, dataframe, table_title):
    """Añade el esquema de un DataFrame como una tabla a un documento de Word."""
    print(f"DEBUG: Añadiendo esquema de '{table_title}' al documento Word.") # Nuevo
    document.add_heading(f"Tabla: {table_title}", level=2)
    document.add_paragraph() 

    if dataframe.empty:
        document.add_paragraph(f"No se pudo obtener el esquema para la tabla '{table_title}'. Puede que no existan columnas o haya un problema.")
        print(f"DEBUG: Esquema de '{table_title}' estaba vacío o no pudo ser procesado.") # Nuevo
        return

    table = document.add_table(rows=1, cols=3)
    table.style = 'Table Grid'

    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Campo"
    hdr_cells[1].text = "Tipo de dato"
    hdr_cells[2].text = "Descripción"
    
    for cell in hdr_cells:
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)

    for index, row in dataframe.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].text = str(row["campo"])
        row_cells[1].text = str(row["Tipo de dato"])
        row_cells[2].text = str(row["descripción"] if row["descripción"] is not None else "")
        
        for cell in row_cells:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    document.add_paragraph('\n')
    print(f"DEBUG: Esquema de '{table_title}' añadido al Word.") # Nuevo


# --- Configuración de la Base de Datos ---
DB_HOST = "localhost"          
DB_NAME = "datos"              
DB_USER = "postgres"           
DB_PASSWORD = "123456"         

# --- Nombre del Archivo Word de Salida ---
OUTPUT_WORD_FILE = "estructura_de_tablas_pgadmin.docx"
MAIN_DOCUMENT_TITLE = f"Catálogo de Datos: Estructura de Tablas de '{DB_NAME}'"

# --- Proceso Principal ---
if __name__ == "__main__":
    print(f"Iniciando la extracción del esquema de tablas de la base de datos '{DB_NAME}'...")
    
    # Aquí es donde el script inicia la creación del documento.
    # Si el script termina aquí, significa que hay un problema muy temprano,
    # probablemente con la función get_table_names o su llamada.
    document = Document()
    document.add_heading(MAIN_DOCUMENT_TITLE, level=1)
    document.add_paragraph('\nEste documento presenta la estructura (columnas, tipos de datos y descripciones) de cada tabla en la base de datos PostgreSQL.\n')

    print("DEBUG: Llamando a get_table_names...") # Nuevo
    table_names = get_table_names(DB_HOST, DB_NAME, DB_USER, DB_PASSWORD)
    print(f"DEBUG: get_table_names regresó: {table_names}") # Nuevo

    if not table_names:
        print(f"ATENCIÓN: No se encontraron tablas en el esquema 'public' de la base de datos '{DB_NAME}' o hubo un error al conectarse.") # Modificado
        document.add_paragraph("No se encontraron tablas en el esquema 'public' o hubo un error al conectarse a la base de datos.")
    else:
        print(f"DEBUG: Se encontraron {len(table_names)} tablas. Procediendo a extraer esquemas...") # Nuevo
        for i, table_name in enumerate(table_names):
            print(f"Extrayendo esquema de la tabla '{table_name}' ({i+1}/{len(table_names)})...")
            df_schema = get_table_schema(DB_HOST, DB_NAME, DB_USER, DB_PASSWORD, table_name)
            add_schema_to_word_document(document, df_schema, table_name)

    document.save(OUTPUT_WORD_FILE)
    print(f"\nProceso completado. El documento '{OUTPUT_WORD_FILE}' ha sido creado con la estructura de todas las tablas.")
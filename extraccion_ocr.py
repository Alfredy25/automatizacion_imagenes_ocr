import os
import base64
from datetime import datetime, date
import pandas as pd
from openai import OpenAI
from pathlib import Path
import json
from dotenv import load_dotenv
from PIL import Image
import re


def json_fallback():
    """JSON estándar si el modelo no devuelve algo parseable."""
    return {
        "destinatario_raw": None,
        "campos": {
            "nombre_o_titulo": None,
            "cargo_dependencia": None,
            "direccion": None,
            "colonia": None,
            "municipio_o_alcaldia": None,
            "estado": None,
            "codigo_postal": None,
            "otros_referentes": None
        },
        "observaciones": "No se pudo obtener un JSON válido del modelo."
    }

def image_to_base64(path: Path) -> str:
    """Convierte imagen a base64 (JPEG)."""
    with Image.open(path) as img:
        img = img.convert("RGB")
        from io import BytesIO
        buf = BytesIO()
        img.save(buf, format="JPEG", quality=85)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()

def main():
    # --- FECHA (sin depender de locale del sistema) ---
    meses_es = [
        "Enero","Febrero","Marzo","Abril","Mayo","Junio",
        "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"
    ]

    fecha_hoy = date.today()
    anio = fecha_hoy.year
    dia = fecha_hoy.day
    mes = meses_es[fecha_hoy.month - 1]  # <- evita problemas de locale

    # Nombre archivo salida
    fecha_archivo = fecha_hoy.strftime("%d-%m-%Y")
    nombre_excel = f"procesados_{fecha_archivo}.xlsx"

    # Orden de columnas deseado en el Excel
    columns = [
        "imagen",
        "fecha",
        "destinatario_raw",
        "observaciones",
        "nombre_o_titulo",
        "cargo_dependencia",
        "direccion",
        "colonia",
        "municipio_o_alcaldia",
        "estado",
        "codigo_postal",
        "otros_referentes",
    ]

    # Carpetas RECORTES
    # # Carpeta con imágenes Ajusco
    carpeta_recortes_ajusco = Path(Path.home(),f"OneDrive - FGC\\Archivos de Stefano Mendoza - EVIDENCIAS-OCR\\{anio}\\{mes}\\{dia}\\Ajusco\\RECORTES")
    print(carpeta_recortes_ajusco)

    # # Carpeta con imágenes Coyoacan
    carpeta_recortes_coyoacan = Path(Path.home(),f"OneDrive - FGC\\Archivos de Stefano Mendoza - EVIDENCIAS-OCR\\{anio}\\{mes}\\{dia}\\Coyoacan\\RECORTES")
    print(carpeta_recortes_coyoacan)

    carpetas = []
    if carpeta_recortes_ajusco.exists():
        carpetas.append(carpeta_recortes_ajusco)
    if carpeta_recortes_coyoacan.exists():
        carpetas.append(carpeta_recortes_coyoacan)

    # Extensiones válidas
    extensiones = (".jpg", ".jpeg", ".png", ".JPG", ".JPEG", ".PNG")

    resultados = []

    load_dotenv()  # carga el archivo .env
    api_key = os.getenv("OPENAI_API_KEY")
    client = OpenAI(api_key=api_key)

    system_prompt = """Eres un asistente de OCR.
    
    Extrae únicamente el DESTINATARIO desde la etiqueta blanca inferior del sobre.
    
    Reglas:
    - Copia el texto exactamente como aparece.
    - Respeta mayúsculas, saltos de línea y puntuación.
    - No corrijas ni completes.
    - Si algo es ilegible escribe: [ilegible]
    - No uses contexto externo.
    
    Formato de salida (OBLIGATORIO):
    - Devuelve únicamente el JSON.
    - No uses bloques de código (no uses ```).
    - No incluyas la palabra 'json' ni ningún otro texto.
    - La salida debe comenzar con '{' y terminar con '}'.
    - Sin comentarios, sin explicaciones.
    
    Devuelve SOLO este JSON:
    
    {
      "destinatario_raw": "",
      "campos": {
        "nombre_o_titulo": "",
        "cargo_dependencia": "",
        "direccion": "",
        "colonia": "",
        "municipio_o_alcaldia": "",
        "estado": "",
        "codigo_postal": "",
        "otros_referentes": ""
      },
      "observaciones": ""
    }
    
    Si la etiqueta no es visible:
    
    {
      "destinatario_raw": "null",
      "campos": {
        "nombre_o_titulo": "null",
        "cargo_dependencia": "null",
        "direccion": "null",
        "colonia": "null",
        "municipio_o_alcaldia": "null",
        "estado": "null",
        "codigo_postal": "null",
        "otros_referentes": "null"
      },
      "observaciones": "Etiqueta inferior no visible o ilegible"
    }"""

    user_prompt = "Devuelve únicamente el JSON requerido, sin ningún texto adicional, sin ``` y sin la palabra json."

    for carpeta in carpetas:
        print(f"carpeta:\t{carpeta}")
        rows = []

        for archivo in os.listdir(carpeta):
            print(archivo)
            if archivo.endswith(extensiones):
                ruta = Path(carpeta,archivo)
                print(f"Procesando: {archivo}")

                # imagen_base64 = encode_image(ruta)
                data_url = image_to_base64(ruta)
                print("Se convirtio la imagen a base 64")

                response = client.chat.completions.create(
                    model="gpt-4o",
                    temperature=0,
                    messages=[
                        {"role": "system",
                         "content": system_prompt
                         },
                        {
                            "role": "user",
                            "content": [
                                {"type": "text", "text": user_prompt},
                                {"type": "image_url", "image_url": {"url": data_url}},
                            ]
                        }
                    ],
                    max_tokens=300
                )

                contenido = response.choices[0].message.content
                try:
                    json_result = json.loads(contenido)
                    print(f"contenido sin limpiar:\n{contenido}")

                except json.JSONDecodeError as e:
                    print(f"ha ocurrido un error\n{e}")
                    contenido_limpio = re.sub(r"^```(?:json)?\s*|\s*```$", "", contenido.strip(), flags=re.IGNORECASE | re.MULTILINE)
                    contenido_limpio = contenido_limpio.strip()
                    # Intenta convertir texto en JSON plano
                    json_result = json.loads(contenido_limpio)
                    print(contenido_limpio)
                except Exception as e:
                    print(f"ha ocurrido un error\n{e}")
                    json_result = None

                if json_result is None:
                    json_result = json_fallback()

                # Aplanar al esquema requerido (sin columnas de "confianza")
                campos = json_result.get("campos", {}) or {}
                row = {
                    "imagen": archivo,
                    "fecha": fecha_archivo,
                    "destinatario_raw": json_result.get("destinatario_raw").upper(),
                    "observaciones": json_result.get("observaciones").upper(),
                    "nombre_o_titulo": campos.get("nombre_o_titulo").upper(),
                    "cargo_dependencia": campos.get("cargo_dependencia").upper(),
                    "direccion": campos.get("direccion").upper(),
                    "colonia": campos.get("colonia").upper(),
                    "municipio_o_alcaldia": campos.get("municipio_o_alcaldia").upper(),
                    "estado": campos.get("estado").upper(),
                    "codigo_postal": campos.get("codigo_postal").upper(),
                    "otros_referentes": campos.get("otros_referentes").upper(),
                }

                # Asegurar orden y columnas faltantes
                for col in columns:
                    row.setdefault(col, None)

                rows.append(row)
        # Guardar Excel
        if rows:
            df = pd.DataFrame(rows, columns=columns)
            carpeta_salida = carpeta.parent # <- una carpeta antes de RECORTES
            ruta_excel = carpeta_salida / nombre_excel
            df.to_excel(ruta_excel, index=False)
            print(f"\nProceso terminado em carpeta: {carpeta}")
            print(f"Archivo generado: {nombre_excel}")

if __name__ == "__main__":
    try:
        main()
        input("\nPresione dos veces enter para salir: \n")
    except KeyboardInterrupt:
        input("\nProceso terminado por el usuario presione dos veces entes para salir: \n")
    except Exception as ex:
        print(ex)
        input("\nRevise la exepción\n")


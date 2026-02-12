import copy
import json
import os
from datetime import datetime
from pathlib import Path

from docx.shared import Mm
from docxtpl import DocxTemplate, InlineImage

IMAGE_SIZE = Mm(80)

# ========= CONFIGURACIÓN GLOBAL ====================

# BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# DATA_DIR = os.path.join(BASE_DIR, "data")
# # IMAGES_DIR = os.path.join(DATA_DIR, "Images")

# JSON_USER = os.path.join(DATA_DIR, "idt-user.json")
# JSON_PATH = os.path.join(DATA_DIR, "data.json")

# TEMPLATE_PATH = os.path.join(BASE_DIR, "plantillas", "IDT-PLANTILLA-2025.docx")
# OUTPUT_DIR = os.path.join(BASE_DIR, "output")


# ========= FUNCIONES DE UTILIDAD =====================


def normalize_input_path(path_str):
    """
    Convierte rutas Windows a rutas Linux si es necesario
    Siempre devuelve Path
    """
    # Si estoy en linux/WSL pero la ruta es Windows
    if os.name != "nt" and ":" in path_str:
        # Convertir C:\ -> /mnt/
        drive = path_str[0].lower()
        rest = path_str[2:].replace("\\", "/")

        return Path(f"/mnt/{drive}/{rest}")

    return Path(path_str)


def convert_labview_json(lv_json: dict) -> dict:
    """
    Convierte el JSON original de LabVIEW a un formato amigable para la plantilla DOCX
    """

    # Fecha
    date_str = lv_json["idt"]["date"]  # dd/mm/yyyy
    date_obj = datetime.strptime(date_str, "%d/%m/%Y")

    # Devices
    devices = [
        {
            "type": d.get("type", "-"),
            "mark": d.get("mark", "-"),
            "model": d.get("model", "-"),
            "sn": d.get("sn", "-"),
            "uncer": str(d.get("uncer", "-")),
        }
        for d in lv_json.get("devices", [])
    ]

    # Agrupar medidas por parámetro
    measures_by_param = {}
    for m in lv_json.get("measures", []):
        param = m["parameter"].lower()
        measures_by_param.setdefault(param, []).append(m)

    parameters = list(measures_by_param.keys())

    # Construcción de medidas dinámicas
    measures_block = {}
    for param, values in measures_by_param.items():
        measures_block[f"{param}_measured"] = True
        measures_block[f"{param}_measures"] = [
            {
                "patron": v["patron"],
                "measure": v["measure"],
                "error": v.get("error", "-"),
                "obs": v.get("obs", "-"),
            }
            for v in values
        ]

    indicator = next(
        (
            d
            for d in lv_json.get("devices", [])
            if d.get("type", "").lower() == "indicador"
        ),
        {},
    )

    marca = indicator.get("mark", "NA")
    modelo = indicator.get("model", "NA")
    sn = indicator.get("sn", "NA")

    client_raw = lv_json["client"]["name"]
    client_filename = client_raw.strip().replace(" ", "-")

    # filename
    filename = (
        f"IDT-{lv_json['idt']['numdoc']}-{date_obj.year}_"
        f"{marca}-{modelo}-{sn}_"
        f"{client_filename}"
    )

    # JSON Complete
    output_json = {
        "filename": filename,
        "numdoc": lv_json["idt"]["numdoc"],
        "date": date_obj.strftime("%d-%m-%Y"),
        "day": date_obj.strftime("%d"),
        "month": date_obj.strftime("%m"),
        "year": date_obj.strftime("%Y"),
        "client": lv_json["client"]["name"],
        "direction": lv_json["client"]["direction"],
        "ruc-client": lv_json["client"]["ruc-client"],
        "reference": lv_json["client"]["referencia"],
        "cotization": lv_json["client"]["cotization"],
        "devices": devices,
        "initHardwarePhotos": lv_json["photos"]["initHardwarePhotos"],
        "initOpPhotos": lv_json["photos"]["initOpPhotos"],
        "parameters": parameters,
        "observations": lv_json.get("extra_observations", []),
        "tests": lv_json.get("extra_tests", []),
        "advices": lv_json.get("extra_advices", []),
    }

    # AGREGAR MEDIDAS AL JSON
    output_json.update(measures_block)

    return output_json


def make_image(tpl, filename, folder):
    """
    Retorna InlineImage si el archivo existe, None si no
    """
    if filename is None:
        return None

    full_path = os.path.join(folder, filename)

    if not os.path.exists(full_path):
        print(f"[WARM] Imagen no encontrada {full_path}")
        return None

    return InlineImage(tpl, full_path, height=IMAGE_SIZE)


def group_images_in_rows(tpl, images_list, folder, group_size=3):
    """
    Recibe una lista de filenames (nombre y extensión) y los agrupa en filas
    de group_size. Devuelve una lista de objetos con claves first, second and third
    para ser remplazado en el template
    """
    rows = []
    folder = Path(folder)

    # recorrer de 3 en 3
    for i in range(0, len(images_list), group_size):
        chunk = images_list[i : i + group_size]

        # completar si faltan imágenes
        while len(chunk) < 3:
            chunk.append(None)

        row_obj = {
            "first": make_image(tpl, chunk[0], folder),
            "second": make_image(tpl, chunk[1], folder),
            "third": make_image(tpl, chunk[2], folder),
        }

        rows.append(row_obj)

    return rows


# ================ FUNCIONAES PRINCIPALES PARA LABVIEW =================
def generate_doc_from_json(
    user_json_path: str, template_path: str, output_dir: str
) -> str:
    """
    Función principal que LabVIEW puede llamar para generar el reporte de diagnóstico en word
    """
    tpl = DocxTemplate(template_path)

    # Cargamos el JSON original del usuario
    data_user = load_json(user_json_path)

    # Creamos el JSON formateado para la plantilla
    data = convert_labview_json(data_user)
    # Creamos una copia para procesar
    context = copy.deepcopy(data)

    # ================= GUARDAR JSON CONVERTIDO =================

    json_output_path = os.path.join(output_dir, f"{data['filename']}.json")

    os.makedirs(output_dir, exist_ok=True)

    with open(json_output_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    print(f"JSON convertido guardado en: {json_output_path}")

    # Agregamos las instancias de imágenes en el formato correcto
    # OBS: El JSON que te da LabVIEW no es el mismo que usa el script
    # antes debe pasar por un formateo
    context["initHardwarePhotos"] = group_images_in_rows(
        tpl,
        data["initHardwarePhotos"],
        normalize_input_path(data_user["photos"]["initHardwarePhotosPath"]),
    )
    context["initOpPhotos"] = group_images_in_rows(
        tpl,
        data["initOpPhotos"],
        normalize_input_path(data_user["photos"]["initOpPhotosPath"]),
    )

    # degug
    # print(context["initHardwarePhotos"]) # No debe salir NONE

    # Creamos la carpeta para guardar
    os.makedirs(output_dir, exist_ok=True)

    # Renderizamos
    tpl.render(context)

    output_word_path = os.path.join(output_dir, f"{context['filename']}.docx")
    tpl.save(output_word_path)
    print(f"Doc creado correctamente en {output_word_path}")

    return str(output_word_path)


def load_json(path):
    if not os.path.isfile(path):
        raise FileNotFoundError(f"El archivo no existe: {path}")

    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


# TODO: PARA EVALUAR
# Función opcional para LabVIEW: cargar JSON desde archivo
# def load_json_file(json_path: str) -> dict:
#     json_path = Path(json_path)
#     if not json_path.is_file():
#         raise FileNotFoundError(f"No existe el archivo JSON: {json_path}")
#     with open(json_path, "r", encoding="utf-8") as f:
#         return json.load(f)

"""
Generador de Certificados - Orquestas en Ruta
----------------------------------------------
Lee la lista de participantes del Excel (hoja "PARA CERTIFICAR")
y genera un certificado por persona basado en la plantilla PPTX.

Uso:
    python automation_pptx_v2.py

Requisitos:
    pip install python-pptx openpyxl pandas
"""

import copy
import pandas as pd
from pptx import Presentation
import os

# ─────────────────────────────────────────────
# RUTAS — ajusta si mueves los archivos
# ─────────────────────────────────────────────
RUTA_PLANTILLA = r"E:\COMPUTADOR YAN\ALCALDIA DE CALI\2026\RUTAS DE FORTALECIMIENTO\ORQUESTAS EN RUTA DE FORTALECIMIENTO\RELACION DE CERTIFICACIONES\CERTIFICADOS CIERRE\certificados Orquetas en Ruta.pptx"

RUTA_EXCEL = r"E:\COMPUTADOR YAN\ALCALDIA DE CALI\2026\RUTAS DE FORTALECIMIENTO\ORQUESTAS EN RUTA DE FORTALECIMIENTO\RELACION DE CERTIFICACIONES\CERTIFICADOS CIERRE\CONSOLIDADO TALLERES ORQUESTAS EN RUTA.xlsx"

HOJA_EXCEL     = "PARA CERTIFICAR"
COLUMNA_NOMBRE = "NOMBRE"
COLUMNA_CEDULA = "CEDULA"
ARCHIVO_SALIDA = "Certificados_Orquestas_en_Ruta_FINAL.pptx"

# Texto de ejemplo en la plantilla (se reemplazará)
MARCADOR_NOMBRE = "PEDRO CARDENAS"
MARCADOR_CC     = "C.C 1234567890"
# ─────────────────────────────────────────────


def leer_participantes(ruta_excel: str, hoja: str) -> list[tuple]:
    df = pd.read_excel(ruta_excel, sheet_name=hoja, dtype=str)

    # Verificar si existe columna CEDULA
    tiene_cedula = COLUMNA_CEDULA in df.columns

    participantes = []
    for _, row in df.iterrows():
        nombre = str(row[COLUMNA_NOMBRE]).strip() if pd.notna(row[COLUMNA_NOMBRE]) else ""
        if not nombre or nombre.upper() == COLUMNA_NOMBRE.upper():
            continue

        if tiene_cedula and pd.notna(row[COLUMNA_CEDULA]):
            cedula = str(row[COLUMNA_CEDULA]).strip()
            # Eliminar decimales si viene como número (ej: "123456.0" → "123456")
            if cedula.endswith(".0"):
                cedula = cedula[:-2]
        else:
            cedula = ""

        participantes.append((nombre, cedula))

    return participantes


def normalizar_nombre(nombre: str) -> str:
    return nombre.strip().upper()


def duplicar_slide(prs: Presentation, slide_origen) -> object:
    nueva_slide = prs.slides.add_slide(slide_origen.slide_layout)
    sp_tree = nueva_slide.shapes._spTree
    for sp in list(sp_tree):
        sp_tree.remove(sp)
    for shape in slide_origen.shapes:
        sp_tree.append(copy.deepcopy(shape.element))
    return nueva_slide


def reemplazar_texto_en_slide(slide, marcador: str, nuevo_texto: str):
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        if marcador.upper() in shape.text_frame.text.strip().upper():
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if marcador.upper() in run.text.strip().upper():
                        run.text = nuevo_texto
                        return


def generar_certificados(ruta_plantilla: str, ruta_excel: str, archivo_salida: str):
    if not os.path.exists(ruta_plantilla):
        raise FileNotFoundError(f"Plantilla no encontrada:\n  {ruta_plantilla}")
    if not os.path.exists(ruta_excel):
        raise FileNotFoundError(f"Excel no encontrado:\n  {ruta_excel}")

    participantes = leer_participantes(ruta_excel, HOJA_EXCEL)
    print(f"→ {len(participantes)} participantes encontrados en '{HOJA_EXCEL}'")

    prs      = Presentation(ruta_plantilla)
    plantilla = prs.slides[0]

    for i, (nombre, cedula) in enumerate(participantes, start=1):
        nombre_upper = normalizar_nombre(nombre)
        texto_cc     = f"C.C. {cedula}" if cedula else "C.C."

        nueva_slide = duplicar_slide(prs, plantilla)
        reemplazar_texto_en_slide(nueva_slide, MARCADOR_NOMBRE, nombre_upper)
        reemplazar_texto_en_slide(nueva_slide, MARCADOR_CC, texto_cc)

        print(f"  [{i:>2}/{len(participantes)}] {nombre_upper}  {texto_cc}")

    # Eliminar slides originales de la plantilla
    slides_originales = len(Presentation(ruta_plantilla).slides)
    slide_ids = prs.slides._sldIdLst[:]
    for sld_id in slide_ids[:slides_originales]:
        prs.slides._sldIdLst.remove(sld_id)

    prs.save(archivo_salida)
    print(f"\n✅ Archivo generado: '{archivo_salida}'")
    print(f"   {len(participantes)} certificados — 1 diapositiva por persona.")


if __name__ == "__main__":
    generar_certificados(RUTA_PLANTILLA, RUTA_EXCEL, ARCHIVO_SALIDA)
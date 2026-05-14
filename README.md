# Generador de Certificados Automaticos — 

Script de automatización para generar certificados en PowerPoint a partir de una lista de participantes en Excel.

Desarrollado para la **Secretaría de Cultura de Santiago de Cali** — Programa Gestion de las Artes 2026.

---

## ¿Qué hace?

- Lee la lista de participantes desde un archivo Excel (hoja `IMPORTANTE`)
- Por cada persona genera una diapositiva con su **nombre** y **C.C.** (si está disponible)
- Conserva el diseño original del certificado (logo, fondos, firma, fecha)
- Exporta todas las diapositivas en un solo archivo `.pptx` listo para imprimir

---

## Requisitos

- Python 3.10 o superior
- Las siguientes librerías:

```bash
pip install python-pptx openpyxl pandas
```

---

## Archivos necesarios

| Archivo | Descripción |
|---|---|
| `automation_pptx_v2.py` | Script principal |
| `certificados.pptx` | Plantilla del certificado |
| `LISTA_PARTICIPANTES.xlsx` | Lista de participantes |

>  Los archivos `.pptx` y `.xlsx` **no se incluyen** en el repositorio por contener datos personales.

---

## Configuración

Abre `automation_pptx_v2.py` y ajusta las rutas al inicio del archivo:

```python
RUTA_PLANTILLA = r"ruta\completa\certificados.pptx"
RUTA_EXCEL     = r"ruta\completa\LISTA_PARTICIPANTES.xlsx"
```

---

## Uso

```bash
python automation_pptx_v2.py
```

El archivo generado se guarda en la misma carpeta con el nombre:
```
Certificados_FINAL.pptx
```

---

## Estructura del Excel

La hoja `HOJA` debe tener al menos estas columnas:

| NOMBRE | CEDULA |
|---|---|
| JUAN PÉREZ | 12345678 |
| MARÍA LÓPEZ | *(vacío)* |

> Si la cédula está vacía, el certificado mostrará solo `C.C.` sin número.

---

## Ejemplo de salida en consola

```
→ 45 participantes encontrados en 'PARA CERTIFICAR'
  [ 1/45] PEPITO PEREZ  C.C. 12345
  [ 2/45] PEPITA PEREZ  C.C. 123456
  [ 3/45] SUTANITO V.  C.C.
  ...
Archivo generado: 'Certificados_FINAL.pptx'
   45 certificados — 1 diapositiva por persona.
```

---

## Autor

**Yan Caicedo** , 2026

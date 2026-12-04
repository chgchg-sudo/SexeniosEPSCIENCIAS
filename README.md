# Generador de informe para evaluación de sexenios

Aplicación web (Streamlit) que convierte el **informe 680 de iMarina** (Excel) en un documento Word
con el formato de la plantilla de sexenios de la Biblioteca de Medicina (UAM).

## Estructura

| Archivo | Descripción |
|---|---|
| `app.py` | Interfaz Streamlit |
| `generador_sexenios.py` | Lógica de generación del Word |
| `plantilla_sexenio_Ciencias_EPS_1.docx` | Plantilla de la que se heredan los estilos (debe estar junto al código) |
| `requirements.txt` | Dependencias |

## Ejecutar en local

```bash
python -m venv .venv
source .venv/bin/activate        # en Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Publicar en Streamlit Community Cloud

1. Sube esta carpeta a un repositorio de GitHub.
2. Entra en <https://share.streamlit.io>, pulsa **New app** y elige el repositorio, la rama y `app.py` como archivo principal.
3. Pulsa **Deploy**.

> **Privacidad:** el Excel se procesa en memoria y no se guarda. Aun así, no subas informes con datos
> al repositorio (el `.gitignore` ya excluye `*.xlsx`). Si el repositorio es público, cualquiera puede
> abrir la aplicación; para restringirla, usa un repositorio privado y limita el acceso en los ajustes de la app.

## Columnas del Excel que se utilizan

`DocType`, `Author`, `PubYear`, `Titulo`, `rfRef`, `Handle`, `Source`, `Doi/ISBN…`, `ISSN/ISBN`, `EID`, `UT`,
`idItem`, `CitesSJR`, `CitesWoS`, `IFWoS`, `CuartilWoS`, `DecilWoS`, `TercilWoS`, `BestPositionWoS`,
`BestCategoryWoS`, `Open Access`, `Funding`, `InternationalCol`.
Opcionales (Scopus/SJR): `IFSJR` (o `SJR`), `CuartilSJR`, `DecilSJR`, `TercilSJR`, `BestPositionSJR`, `BestCategorySJR`.

## Ajustes rápidos (en `generador_sexenios.py`)

- `SALTO_PAGINA`: una aportación por página (`True`/`False`).
- `COLOR_SIN_INFO`: color con el que se destaca «Sin información».
- `PENDIENTE`: texto de los campos a cumplimentar a mano (resaltado en verde).

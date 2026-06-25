# Registro de Embarazadas para Investigación

App web en Streamlit para migrar una base FileMaker/Excel de embarazo a un repositorio de investigación con SQLite, carga modular y exportación Excel por semana/módulo.

## Módulos incluidos

- Login con roles: `admin`, `investigador`, `data_entry`.
- Importación de `.xlsx`, `.xls` o `.csv` exportados desde FileMaker.
- Mapeo automático de columnas contra `variables_embarazadas.json`.
- Carga/edición por secciones: ingreso, semana 14, semana 20, semana 30, nacimiento/evento, puerperio y sueño/MDPA-MAPA.
- Exportación a Excel con una hoja por semana/módulo.
- Exportación por semana calendario de actualización.
- Diccionario descargable en JSON/CSV.
- Auditoría de acciones y backup SQLite.
- Anonimización: el DNI completo se convierte a hash y no se exporta por defecto.

## Instalación local

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

## Primer ingreso

Si no configuró secretos, el primer ingreso es:

- Usuario: `admin`
- Contraseña: `admin123`

Antes de usar con datos reales, crear `.streamlit/secrets.toml` copiando `.streamlit/secrets.example.toml` y cambiar:

```toml
EMB_ADMIN_USER = "admin"
EMB_ADMIN_PASSWORD = "clave_larga_segura"
EMB_RESEARCH_SALT = "salt_largo_unico_no_publicar"
```

## Importación desde FileMaker

1. Exportar la base desde FileMaker a Excel o CSV.
2. Entrar en **Importar base existente**.
3. Subir el archivo y revisar columnas mapeadas/no mapeadas.
4. Desactivar **Solo probar importación** y guardar.

## Repositorio seguro

Por defecto la base queda en:

```text
data/embarazadas_research.sqlite3
```

Para un servidor productivo, montar `data/` en un volumen persistente o respaldarlo periódicamente. También puede definirse otra ruta:

```bash
export EMB_DATA_DIR=/ruta/segura/embarazadas_data
streamlit run app.py
```

## Archivos

- `app.py`: aplicación Streamlit completa.
- `variables_embarazadas.json`: diccionario derivado del PDF original.
- `diccionario_variables.csv`: diccionario en CSV.
- `requirements.txt`: dependencias.
- `.streamlit/config.toml`: configuración segura básica.
- `.streamlit/secrets.example.toml`: plantilla de secretos.

## Nota de privacidad

La app fue diseñada para investigación: exporta por `patient_uid`, no por DNI. El hash del DNI requiere un salt secreto estable. Si cambia el salt, los mismos pacientes tendrán códigos distintos.

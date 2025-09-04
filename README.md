# Generador Automático de Actas de Entrega

Este proyecto es un script de Python que automatiza la creación de documentos "Actas de Entrega" en Google Docs a partir de una plantilla. Utiliza datos de una hoja de cálculo de Google Sheets para rellenar la plantilla y guarda el nuevo documento en una carpeta específica de Google Drive.

## Características

- Lee datos de una hoja de Google Sheets.
- Crea una copia de una plantilla de Google Docs.
- Reemplaza placeholders (ej: `{{Ciudad}}`, `{{nombreinstitucion}}`) en el documento con los datos de la hoja de cálculo.
- Maneja anexos de forma dinámica, insertando texto solo si se cumple una condición en la hoja de cálculo.
- Actualiza la hoja de cálculo con el enlace al nuevo documento generado.

## Requisitos Previos

- Python 3.6 o superior.
- Una cuenta de Google.

## Instalación

1.  **Clona el repositorio:**
    ```bash
    git clone [https://github.com/tu-usuario/tu-repositorio.git](https://github.com/tu-usuario/tu-repositorio.git)
    cd tu-repositorio
    ```

2.  **(Recomendado) Crea y activa un entorno virtual:**
    ```bash
    python -m venv venv
    source venv/bin/activate  # En Windows: venv\Scripts\activate
    ```

3.  **Instala las dependencias:**
    ```bash
    pip install -r requirements.txt
    ```

## Configuración

Para poder usar las APIs de Google, necesitas configurar tus propias credenciales.

1.  **Habilita las APIs de Google:**
    - Ve a la [Consola de Google Cloud](https://console.cloud.google.com/).
    - Crea un nuevo proyecto.
    - Habilita las siguientes APIs: **Google Drive API**, **Google Sheets API**, y **Google Docs API**.

2.  **Crea tus credenciales:**
    - Ve a "Credenciales" en el menú de la izquierda.
    - Haz clic en "Crear credenciales" -> "ID de cliente de OAuth".
    - Selecciona "Aplicación de escritorio".
    - Descarga el archivo JSON. **Renómbralo a `credentials.json`** y guárdalo en la raíz de este proyecto.

    *Nota: El archivo `credentials.json` está excluido del repositorio por seguridad a través del archivo `.gitignore`.*

3.  **Configura el Script (`copiar_drive.py`):**
    - Abre el archivo `copiar_drive.py` y modifica las siguientes constantes con tus propios IDs:
      - `SPREADSHEET_ID`: El ID de tu hoja de cálculo de Google.
      - `TEMPLATE_ID`: El ID de tu plantilla de Google Docs.
      - `FOLDER_ID`: El ID de la carpeta en Google Drive donde se guardarán los documentos.
      - `SHEET_NAME`: El nombre de la hoja específica que contiene los datos.

## Uso

1.  **Ejecuta el script por primera vez:**
    ```bash
    python copiar_drive.py
    ```
    - La primera vez, se abrirá una ventana en tu navegador pidiéndote que autorices el acceso a tu cuenta de Google.
    - Al autorizar, se creará un archivo `token.json` en la carpeta. Este archivo guarda tu sesión para futuras ejecuciones.

2.  **Procesamiento:**
    - El script leerá las filas de tu Google Sheet.
    - Para cada fila donde la columna `GenerarActa` tenga un valor y la columna `LinkDocumento` esté vacía, se generará un nuevo documento.
    - Finalmente, el script actualizará la columna `LinkDocumento` con el enlace al acta recién creada.

## Contribuir

Las contribuciones son bienvenidas. Por favor, abre un "issue" para discutir cambios mayores o envía un "pull request".
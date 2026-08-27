# Verificador de Códigos Excel

Aplicación sencilla hecha con **Streamlit**. Permite subir un archivo de Excel,
elegir una hoja de origen y obtener una tabla con los códigos que aparecen en
las demás hojas.

No necesitas Gradio: Streamlit crea tanto la parte visual como el funcionamiento
de la aplicación.

## Qué hace

- Lee archivos `.xlsx` y `.xlsm`.
- Detecta columnas con encabezados como `CÓDIGO` o `Código interno`.
- Excluye siempre la hoja de origen de la comparación.
- Considera `0079`, `79` y `79.0` como el mismo código.
- Puede revisar listas auxiliares acompañadas por `NO EXISTE` o `#N/A`.
- Muestra una tabla con cada código y las hojas donde aparece.
- Permite descargar los resultados en Excel, PDF, CSV y TXT.
- El Excel contiene el resumen, todos los resultados, solo repetidos,
  coincidencias y columnas revisadas.

## Archivos del proyecto

```text
verificador-codigos-excel/
├── app.py
├── excel_checker.py
├── requirements.txt
├── README.md
├── INSTALAR.bat
├── INICIAR_APP.bat
└── .gitignore
```

## Ejecutarlo en Visual Studio Code

1. Instala Python 3.11 o una versión más nueva.
2. Abre esta carpeta en Visual Studio Code.
3. Abre **Terminal > Nuevo terminal**.
4. En Windows, ejecuta estos comandos uno por uno:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

Se abrirá una dirección parecida a `http://localhost:8501` en tu navegador.

### Forma fácil en Windows

También puedes hacer doble clic una sola vez en `INSTALAR.bat`. Cuando termine,
abre `INICIAR_APP.bat` cada vez que quieras utilizar la aplicación.

## Cómo usarla

1. Pulsa **Browse files** y sube tu Excel.
2. En **Hoja de origen**, elige la hoja de donde sacaste los códigos; por
   ejemplo, `220826 MAB`.
3. Confirma la columna que contiene los códigos; por ejemplo, `C — CÓDIGO`.
4. Pulsa **Buscar códigos repetidos**.
5. Revisa la tabla o pulsa **Descargar resultado en Excel**.

En la parte inferior encontrarás cuatro botones:

- **Excel completo**: incluye todo el análisis y sus detalles.
- **PDF**: reporte visual de la tabla mostrada.
- **CSV**: datos separados por punto y coma, compatibles con Excel en español.
- **TXT**: tabla de texto separada por tabulaciones.

Si activas **Mostrar solamente los códigos repetidos**, el PDF, CSV y TXT
contendrán solamente esos códigos. El Excel siempre conserva el reporte completo.

Las opciones avanzadas normalmente pueden quedarse como están.

## Publicarla gratis en Streamlit Community Cloud

1. Crea en GitHub un repositorio llamado `verificador-codigos-excel`.
2. Sube todos los archivos de esta carpeta. Los archivos `.bat` son opcionales
   para Streamlit Cloud, pero puedes dejarlos en el repositorio.
3. No subas el Excel de la empresa: la aplicación permite cargarlo desde la
   pantalla.
4. Entra a [Streamlit Community Cloud](https://share.streamlit.io/).
5. Elige **Create app** y conecta tu repositorio de GitHub.
6. Selecciona la rama `main` y escribe `app.py` como archivo principal.
7. Pulsa **Deploy**.

Cuando termine, Streamlit te dará un enlace para abrir la aplicación.

## Privacidad

El código no guarda el Excel en una base de datos. La aplicación lo procesa en
memoria durante la sesión. Aun así, antes de usar un servicio público, confirma
que las reglas de tu empresa permitan subir esos archivos.

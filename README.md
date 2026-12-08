# PDF → Excel | Materiales

Extractor de partidas de facturas, pedidos y órdenes de compra mediante Python y Streamlit. Procesa múltiples documentos, permite editar las partidas y exporta un Excel limpio con los campos comerciales de cada documento.

## Streamlit Community Cloud

1. Accede a https://share.streamlit.io/ y crea una aplicación desde este repositorio.
2. Selecciona la rama main y el archivo app.py.
3. Elige Python 3.12 en Advanced settings si está disponible y pulsa Deploy.
4. requirements.txt instala las dependencias Python y packages.txt instala Tesseract en Linux. No se necesitan claves de API.

## Instalación local

```bash
python -m venv .venv
# Activa el entorno virtual según tu sistema.
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Para OCR local, instala Tesseract y los idiomas español e inglés. Configura TESSDATA_PREFIX si PyMuPDF no encuentra los datos de idioma.

## Uso y alcance

- Adaptadores para CFDI Porrúa, Vanjupe y Books2Go; tablas geométricas para Buscalibre, Cosmos y otros formatos con encabezados reconocibles.
- Reconocimiento automático de páginas escaneadas en español e inglés, sin configuración visible para el usuario. Extracción aproximada para formatos desconocidos.
- Validación de ISBN, diferencias entre cantidades e importes y avisos por página.
- Los datos ausentes permanecen vacíos. No se agrupan partidas ni se convierten monedas.
- La interfaz solo solicita cargar PDF, extraer materiales y descargar Excel. Permite editar, agregar o quitar partidas.
- El Excel conserva ISBN/código, descripción y cantidad; los demás campos comerciales aparecen únicamente si contienen datos. No exporta metadatos técnicos, alertas, cálculos derivados ni texto original. Evita duplicar códigos de barras idénticos al código principal.
- Si se cargan varios documentos, cada uno se exporta en una hoja independiente. Las observaciones de la extracción se muestran en pantalla y no se recalculan tras editar; contrasta las cantidades e importes con el original.
- Se ha probado el motor con documentos digitales; la interfaz remota y el OCR con escaneos reales requieren pruebas adicionales. No se garantiza la cobertura universal.

## Privacidad y licencias

Los documentos se procesan en el servidor que ejecuta la aplicación, sin llamadas a API externas de extracción. Este repositorio no incluye documentos de clientes, datos fiscales ni archivos de prueba reales. No cargues información confidencial en un servicio remoto sin autorización. Para información sensible, utiliza una instalación local o un entorno privado autorizado.

Revisa las licencias de las dependencias antes de distribuir o desplegar comercialmente, en especial PyMuPDF (AGPL o licencia comercial).

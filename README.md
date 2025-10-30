# Macros VBA útiles

Este repositorio incluye ejemplos de macros para automatizar tareas en Microsoft Excel.

## Exportar hoja a PDF

El módulo [`Macros/ExportarHojaAPDF.bas`](Macros/ExportarHojaAPDF.bas) contiene una macro en VBA que exporta una hoja específica del libro a formato PDF.

### Uso rápido
1. Abre el editor de VBA (ALT + F11) y selecciona *Insertar → Módulo*.
2. Copia el contenido del archivo `.bas` en el módulo recién creado.
3. Ajusta los valores de las constantes `NOMBRE_HOJA` y `NOMBRE_ARCHIVO` para adaptarlos a tu libro.
4. Ejecuta la macro `ExportarHojaAPDF` para generar el PDF en la misma carpeta donde está guardado el libro. Si el libro no está guardado, el archivo se crea en la carpeta Documentos del usuario.

### Características
- Ajuste opcional del contenido al ancho y alto de una página.
- Mensaje de confirmación al finalizar la exportación.
- Manejo básico de errores para informar si la exportación falla.

Puedes modificar el código para personalizar la ruta de destino o agregar interacciones con el usuario (por ejemplo, mostrar un cuadro de diálogo para seleccionar la carpeta).

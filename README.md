# TRAZA+ actualizado — importación inteligente de Excel

## Qué cambia
- La carga Excel está únicamente dentro de **Conexión SAP EWM**.
- El menú lateral no debe tener una opción independiente para Excel.
- El importador detecta la hoja y la fila de encabezados, reconoce nombres equivalentes de columnas y asigna los campos automáticamente.
- No es necesario renombrar, mover, borrar ni editar columnas del archivo de origen.
- El libro original se procesa en memoria y no se guarda en el repositorio.
- La aplicación no inventa ubicación, eventos, etapas ni tiempos ausentes en el Excel.

## Instalar y ejecutar
1. Descomprime el ZIP.
2. Abre la carpeta en VS Code.
3. Ejecuta `INICIAR_EN_WINDOWS.bat`.
4. Abre `http://127.0.0.1:5000`.

También puedes ejecutar:
```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

## Dónde está la carga
En TRAZA+, abre **Conexión SAP EWM** y selecciona **Excel · Archivo de datos de SAP EWM**. Allí aparece el panel de importación. Si todavía ves una carga lateral, estás ejecutando otra carpeta o una versión anterior: detén el servidor, reemplaza la carpeta completa por esta versión y recarga con `Ctrl+F5`.

## Interpretación automática
El importador busca encabezados equivalentes a:
- Número del documento
- Posición de documento
- Pedido cliente
- Prod. / Material
- Cantidad
- Unidad de medida
- Ctd.total solicit.
- Fase
- Unidad de transporte
- Transportista
- Itinerario
- Destinatario mcía.
- Fecha de salida de mercancías
- Número de lote, peso y volumen

Se requieren documento, posición, material, cantidad y unidad de medida. Los demás campos se usan cuando existen. Se detectan encabezados en las primeras 30 filas y se procesa la primera hoja que coincide.

## Límites de interpretación
- `Fecha de salida de mercancías` confirma únicamente el evento de salida registrado.
- La columna `Fase` se conserva como fase de origen; no se traduce a una etapa interna distinta si no existe una equivalencia confirmada.
- No se calculan demoras sin fechas de inicio por etapa y umbrales aprobados.
- Si el archivo no tiene ubicación interna, TRAZA+ muestra que no está disponible.
- DT y UMp se distinguen. La unidad de transporte no se convierte en UMp.
- Las columnas de escenario TRAZA+ siguen identificándose como simuladas.

## Seguridad
Utiliza únicamente extractos autorizados para pruebas. No incluyas archivos operativos ni credenciales en el ZIP. La aplicación local no incorpora autenticación y no debe publicarse en internet ni usarse en producción sin controles corporativos.


## Estructura de Excel EWM validada con `Datos EWM1.xlsx`

El importador fue ajustado con un extracto real de referencia de 33 columnas y aproximadamente 39.067 filas válidas. Reconoce los encabezados originales sin exigir que el usuario los cambie y conserva la hoja original.

Tratamiento especial de este formato:
- La primera columna `Unidad de medida` corresponde a `Cantidad`; la segunda columna con el mismo encabezado corresponde a `Ctd.total solicit.`. El importador distingue ambas por su posición.
- `Fase` y `Posición de fase` se conservan como identificadores de EWM. No se convierten automáticamente en estados como picking, alistamiento o despacho.
- `Fecha de salida de mercancías` se conserva como fecha informada. No cambia por sí sola el estado del pedido a `Despachado`.
- En el archivo de referencia existen fechas posteriores a la fecha actual del análisis (incluidas fechas de diciembre de 2026 y posteriores). Antes de usar ese campo para medir despachos reales, el responsable de EWM debe confirmar si representa fecha real o prevista.
- Cuando `Pedido cliente` está vacío, el número de documento se usa como clave provisional para no perder las líneas del registro.
- No se calculan demoras, pedidos activos ni cantidades en alistamiento cuando el extracto no contiene los estados y marcas de tiempo necesarios. Esos KPI se muestran como no disponibles en vez de inventar valores.

El Excel de referencia no se modifica durante la importación.


## Distribución de la carga Excel y regla de fecha
- La opción de carga Excel está dentro de **Conexión SAP EWM**, debajo de la tarjeta **SAP TM - EWM PRD**.
- No existe una opción independiente de Excel en el menú lateral.
- `Fecha de salida de mercancías`: fecha futura = **Programado para despacho**; fecha de hoy o anterior = **Despachado**.
- Si un pedido tiene fechas mezcladas, se marca **Fechas mixtas / revisar despacho** para evitar una clasificación incorrecta.


## Corrección de consulta de pedidos (error HTTP 500)
- Se corrigió la búsqueda para aceptar unidades de transporte representadas como texto o como objetos.
- Se normalizaron los campos que utiliza la tabla de seguimiento y el detalle del pedido.
- Cada pedido ahora expone el tipo de identificador, documentos relacionados, fechas de salida, DT y campos de búsqueda compatibles con la interfaz.
- La consulta de detalle convierte el identificador a texto antes de compararlo, evitando errores con identificadores numéricos.

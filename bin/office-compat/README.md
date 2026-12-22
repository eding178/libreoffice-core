# Compatibilidad de Writer y Calc con Microsoft Office

El banco funciona con una compilación concreta de LibreOffice. Genera documentos sintéticos, usa perfiles temporales y examina tanto los archivos guardados como los resultados visibles. El DOCX mínimo de tdf#174340 también es sintético. No se necesitan documentos personales, macros ni conexión con Office.

## Ejecución

En Linux con Python 3.10 o posterior, instala Poppler (`pdftotext`) y utiliza una carpeta de salida nueva para cada compilación. Desde la raíz del código fuente puedes ejecutar lo siguiente.

```sh
python3 -m venv /tmp/office-qa
/tmp/office-qa/bin/python -m pip install -r bin/office-compat/requirements.txt
/tmp/office-qa/bin/python bin/office-compat/run.py --soffice "$PWD/instdir/program/soffice" --out /tmp/office-candidate
```

El proceso devuelve un código distinto de cero si falla una conversión, falta un control o falla una comprobación obligatoria. Se conservan los documentos, los datos de cada prueba, `environment.json`, `summary.json` y `junit.xml`. La información del entorno incluye versión, plataforma, idioma y fuentes del sistema disponibles mediante fontconfig. Las fuentes incluidas en la propia instalación pueden diferir. Es preferible comparar las compilaciones en la misma máquina.

Repite la orden con las rutas de la estable y del código base sin cambios, y guarda cada resultado en un directorio diferente. Las versiones sin corregir pueden terminar con errores de prueba. Si generaron el informe, se pueden comparar igualmente.

```sh
/tmp/office-qa/bin/python bin/office-compat/report.py /tmp/office-stable /tmp/office-base /tmp/office-candidate
/tmp/office-qa/bin/python bin/office-compat/run.py --check-results --out /tmp/office-candidate
```

La primera orden muestra las diferencias entre los 53 indicadores originales. Acepta también los directorios del estudio inicial. La segunda vuelve a evaluar el lote nuevo sin abrir LibreOffice y regenera ambos informes.

## Cobertura

Los 53 indicadores históricos y las 61 comprobaciones obligatorias se solapan. No deben sumarse. Las comprobaciones incluyen la integridad del propio lote y los casos siguientes.

| Área | Comprobación |
| --- | --- |
| E01 | Resultados de cadenas de 99, 100 y 101 filas con cálculo paralelo activado y desactivado, cuatro variantes de valores en caché y cinco controles de fórmulas. Se comprueba cada celda. |
| W01 | Tras dos guardados se conservan el orden de inserción y borrado, los autores y las proyecciones XML de aceptar y rechazar. Los comandos reales de Writer se prueban en CppUnit. |
| W02 | La tabla larga conserva 300 identificadores. En la tabla dentro de una sección continua, cada columna conserva sus 20 elementos en orden en el XML y en el PDF, antes y después de cada guardado. |
| Controles | Marcadores, saltos de página, numeración DOCX, continuación de listas, valores de tabla y excepción manual, cálculos, casillas e identificador con ceros iniciales. |

Los indicadores pendientes de etapas posteriores, como el reinicio de listas al convertir ODT, `multiLine`, `calculatedColumnFormula`, `stopIfTrue`, los metadatos de casillas y las funciones de K1 y K2, se registran para comparar versiones. No determinan por sí solos el resultado de esta etapa.

## Pruebas nativas del fork

En un árbol configurado y compilado se pueden ejecutar las pruebas específicas y la suite general con las siguientes órdenes.

```sh
make -k CppunitTest_sc_parallelism CppunitTest_sc_ucalc_parallelism
make -k CppunitTest_sc_pivottable_filters_test CppunitTest_sc_ucalc_formula2
make -k CppunitTest_sw_ooxmlexport26 CppunitTest_sw_layoutwriter6
make -k check
```

Las pruebas específicas cubren también E02, que distingue un error de tabla dinámica de un texto literal con la misma etiqueta traducida, y E03, que comprueba matrices superpuestas, ediciones ajenas, recálculo y deshacer. GitHub Actions ejecuta estas pruebas en la rama `compat/word-excel` y conserva los registros de compilación y los informes. La validación en Word y Excel de escritorio requiere una ejecución adicional con esas aplicaciones.

En Linux, la integración continua utiliza el Python incluido en LibreOffice para PyUNO. Cada lote de interfaz dispone de 12 minutos. Si se agota ese tiempo sin que se haya registrado un fallo, se restaura el perfil inicial y se repite el lote completo una sola vez. El registro `done.log` conserva ambos intentos. Un error de la prueba o un segundo bloqueo hace fallar la ejecución.

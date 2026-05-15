# Extractor ELAN a Excel

Aplicación sencilla para extraer información de archivos ELAN (`.eaf`) y generar hojas de cálculo Excel (`.xlsx`) con conteos, duraciones, fenómenos de análisis, silencios, solapamientos e intervenciones por minuto.

## Funcionalidades

- Interfaz gráfica simple para usar el programa sin consola.
- Exportación a Excel con varias hojas de resultados.
- Conteo de palabras por intervención.
- Duración de intervenciones en milisegundos, segundos o ambos.
- Conversión de fenómenos de análisis (`<P_D/>`, `<S_H/>`, `<P_T/>`, etc.) a columnas binarias `0/1`.
- Cálculo de silencios y solapamientos:
  - silencio antes de la intervención
  - silencio después de la intervención
  - solapamiento al inicio
  - solapamiento al final
- Conteo de intervenciones por minuto, contando cada intervención solo en el minuto en el que empieza.
- Uso por interfaz gráfica o por consola.

## Requisitos

- Python 3.10 o superior.
- Dependencias Python:
  - `pandas`
  - `openpyxl`

Instalación:

```bash
python -m pip install -r requirements.txt
```

## Uso con interfaz gráfica

En Windows, haz doble clic en:

```text
Abrir_Extractor_ELAN.bat
```

También puedes abrir la interfaz ejecutando:

```bash
python Extractor_3_para_Eaf.py
```

La interfaz permite seleccionar:

- archivo `.eaf`
- modo de extracción: `Todo`, `Palabras`, `Duración` o `Silencios`
- formato de análisis: columnas `Análisis_1 / Análisis_2` o fenómenos `0/1`
- unidades de tiempo: milisegundos, segundos o ambos

## Uso por consola

Ejemplo completo:

```bash
python Extractor_3_para_Eaf.py "archivo.eaf" --modo Todo --formato fenomenos --unidades ambos
```

Opciones:

```bash
--modo Todo|Palabras|Duración|Silencios
--formato analisis|fenomenos
--unidades ms|segundos|ambos
```

Ejemplo con fenómenos en columnas binarias y tiempos en segundos:

```bash
python Extractor_3_para_Eaf.py "archivo.eaf" --modo Todo --formato fenomenos --unidades segundos
```

## Archivos generados

El programa genera un Excel junto al archivo `.eaf` original.

Ejemplos de nombres:

```text
archivo_datos.xlsx
archivo_datos_fenomenos.xlsx
archivo_datos_ms.xlsx
archivo_datos_fenomenos_segundos.xlsx
```

Si el archivo de salida está abierto en Excel y Windows lo bloquea, el programa crea una copia con sufijo:

```text
archivo_datos_2.xlsx
archivo_datos_3.xlsx
```

## Hojas principales del Excel

- `conteo`: datos por intervención.
- `resumen`: resumen por hablante.
- `intervenciones_minuto`: total de intervenciones por minuto y desglose por hablante.
- `silencios_global`: silencios y solapamientos globales entre intervenciones.
- `silencios_hablante`: silencios y solapamientos dentro de cada hablante.
- `resumen_silencios`: resumen estadístico de silencios y solapamientos por hablante.

Más detalle en [docs/estructura_salida.md](docs/estructura_salida.md).

## Crear ejecutable con PyInstaller

Consulta [docs/crear_ejecutable.md](docs/crear_ejecutable.md).

Comando rápido:

```bash
python -m PyInstaller --onefile --windowed --name Extractor_ELAN "Extractor_3_para_Eaf.py"
```

El ejecutable aparecerá en:

```text
dist/Extractor_ELAN.exe
```

## Datos de ejemplo

No se incluyen archivos `.eaf` o `.xlsx` reales en el repositorio para evitar subir datos de trabajo o transcripciones. Si quieres añadir ejemplos públicos, colócalos en `examples/`.

## Subir a GitHub

Consulta [docs/subir_a_github.md](docs/subir_a_github.md).

## Licencia

Este proyecto se distribuye bajo licencia MIT. Consulta [LICENSE](LICENSE).

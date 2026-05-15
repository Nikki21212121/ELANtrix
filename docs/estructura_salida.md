# Estructura de salida

El programa genera un archivo Excel (`.xlsx`) con distintas hojas según el modo seleccionado.

## `conteo`

Hoja con una fila por intervención.

Columnas habituales:

- `Hablante`
- `Intervención`
- `Texto`
- `Tipo_intervención`
- columnas de análisis o columnas binarias de fenómenos
- `N.º palabras`
- `Duración`
- `Palabras/segundo`
- `TIER_ID`
- `Inicio`
- `Fin`

Las columnas de tiempo se muestran en milisegundos, segundos o ambos según la opción elegida.

## Formato de análisis

### `analisis`

Mantiene columnas:

- `Análisis_1`
- `Análisis_2`

### `fenomenos`

Crea una columna por cada fenómeno detectado en las capas `An_int`.

Ejemplo:

```text
<P_D/> | <S_H/> | <P_T/>
```

Cada columna contiene:

- `1` si el fenómeno aparece en esa intervención.
- `0` si no aparece.

Si hay más de dos capas de análisis en el `.eaf`, también se tienen en cuenta para construir estas columnas.

## `resumen`

Resumen por hablante.

Puede incluir:

- número de intervenciones
- total de palabras
- tiempo total
- medias y medianas
- desviación estándar
- métricas de palabras por segundo

## `intervenciones_minuto`

Conteo de intervenciones por minuto.

Regla importante:

> Una intervención se cuenta solo en el minuto en el que empieza.

Por ejemplo, si una intervención empieza en el minuto 2 y termina en el minuto 4, cuenta únicamente en el minuto 2.

Columnas:

- `Minuto`
- inicio y fin del minuto en las unidades elegidas
- `Total intervenciones`
- desglose por hablante, por ejemplo `Hablante A`, `Hablante B`, etc.

## `silencios_global`

Silencios y solapamientos entre intervenciones consecutivas del archivo completo.

Cada fila representa una intervención y contiene:

- `Silencio antes`
- `Silencio después`
- `Solapamiento inicio`
- `Solapamiento final`

## `silencios_hablante`

Equivalente a `silencios_global`, pero calculado dentro de cada hablante.

## `resumen_silencios`

Resumen estadístico por hablante:

- sumas
- medias
- medianas
- desviaciones estándar

Incluye silencios antes/después y solapamientos de inicio/final.

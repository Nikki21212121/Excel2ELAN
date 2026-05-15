# Formato del Excel

El conversor normaliza los nombres de columnas: elimina espacios alrededor y las pasa a mayusculas. Por eso `solapamiento`, `Solapamiento` y `SOLAPAMIENTO` se leen como la misma columna.

## Columnas obligatorias

| Columna | Ejemplo | Notas |
| --- | --- | --- |
| `DURACION` | `00:01:05-00:01:09` | Formato `HH:MM:SS-HH:MM:SS` |
| `CONTENIDO` | `Texto de la intervencion` | Se escribe en el tier `phon` |
| `NOMBRE` | `Maria` | Se convierte a codigos `A`, `B`, `C`, etc. segun orden de aparicion |

Las filas sin contenido, nombre o duracion valida se ignoran.

## Intervencion de turno

La columna `INTERVENCION2` es opcional.

| Valor en Excel | Valor en ELAN |
| --- | --- |
| `I.I` | `<I t="i"><T/></I>` |
| `I.R` | `<I t="r"><T/></I>` |
| `I.R.I` | `<I t="r-i"><T/></I>` |
| `I.IND` | `<I t="ind"></I>` |

## Columnas binarias de `an-int`

Las columnas siguientes aceptan `0` o `1`. Si el valor es `1`, se crea una anotacion `an-int` en la misma franja temporal que la intervencion.

| Columna | Valor en ELAN |
| --- | --- |
| `PREGUNTA_DIRECTA` | `<P_D/>` |
| `SELECCION_HABLANTE` | `<S_H/>` |
| `PETICION_TURNO` | `<P_T/>` |
| `AUTOSELECCION` | `<AS/>` |
| `SUPERPOSICION` | `<SP/>` |
| `SOLAPAMIENTO` | `<SP/>` |
| `INTERRUPCION` | `<IT/>` |
| `DIRECCION_SUPERPOSICION` | `<D_SP/>` |
| `ACUERDO_SUPERPOSICION` | `<A_SP/>` |
| `DESACUERDO_SUPERPOSICION` | `<DS_SP/>` |

Si `SUPERPOSICION` y `SOLAPAMIENTO` estan marcadas a la vez, se genera una sola anotacion `<SP/>`.

## Vocabulario controlado `An_int`

El vocabulario controlado incluye las opciones anteriores y, ademas, estas opciones para seleccionarlas manualmente desde ELAN:

- `<M-T/>`
- `<T-M/>`
- `<T-T/>`

## Ejemplo minimo

| DURACION | NOMBRE | CONTENIDO | INTERVENCION2 | SOLAPAMIENTO |
| --- | --- | --- | --- | --- |
| `00:00:01-00:00:04` | `Maria` | `Hola` | `I.I` | `1` |
| `00:00:05-00:00:07` | `Sara` | `Si` | `I.R` | `0` |

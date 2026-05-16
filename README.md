# Extractor Excel a ELAN

Aplicacion de escritorio para convertir una hoja de Excel en un archivo ELAN (`.eaf`).

El programa lee intervenciones con tiempos, hablante y contenido, y genera tiers de ELAN para:

- `{HABLANTE}_phon`
- `{HABLANTE}_int-turno`
- `{HABLANTE}_an-int`, `{HABLANTE}_an-int_II`, etc.

Tambien permite asociar un archivo de audio al `.eaf` generado.

## Requisitos

- Python 3.10 o superior
- Windows, si se usa la interfaz grafica con `tkinter`
- Dependencias de Python:

```powershell
pip install -r requirements.txt
```

## Uso con interfaz grafica

Desde la carpeta del proyecto:

```powershell
python "Transcription_exctractor_gui.py"
```

En la ventana:

1. Selecciona el archivo Excel.
2. Selecciona el audio, si quieres asociarlo al ELAN.
3. Elige donde guardar el archivo `.eaf`.
4. Pulsa `Convertir`.

## Crear el ejecutable

Instala las dependencias y ejecuta:

```powershell
python -m PyInstaller --onefile --windowed --name Extractor_ELAN "Transcription_exctractor_gui.py"
```

El ejecutable se genera en:

```text
dist/Extractor_ELAN.exe
```

Tambien se puede usar el archivo `.spec` incluido:

```powershell
python -m PyInstaller "Extractor_ELAN.spec"
```

## Pruebas

Para ejecutar las comprobaciones incluidas:

```powershell
python -m unittest discover -s tests
```

## Formato del Excel

La hoja debe incluir como minimo estas columnas:

| Columna | Descripcion |
| --- | --- |
| `DURACION` | Rango temporal con formato `HH:MM:SS-HH:MM:SS` |
| `CONTENIDO` | Texto de la intervencion |
| `NOMBRE` | Nombre del hablante |

Columna opcional para `int-turno`:

| Columna | Valores admitidos |
| --- | --- |
| `INTERVENCION2` | `I.I`, `I.R`, `I.R.I`, `I.IND` |

Columnas binarias opcionales para `an-int`:

| Columna | Valor ELAN |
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

Estas columnas funcionan con `0` y `1`: si una fila tiene `1`, se crea la anotacion correspondiente.

El vocabulario controlado `An_int` incluye tambien estas opciones manuales en ELAN:

- `<M-T/>`
- `<T-M/>`
- `<T-T/>`

Mas detalle en [docs/formato_excel.md](docs/formato_excel.md).

## Archivos principales

- `Transcription_exctractor_gui.py`: interfaz grafica.
- `transcription_extractor_core.py`: lectura de Excel y generacion del `.eaf`.
- `Extractor_ELAN.spec`: configuracion de PyInstaller.
- `docs/`: documentacion de uso y empaquetado.
- `tests/`: pruebas automaticas basicas.

## Licencia

Este proyecto se distribuye bajo licencia MIT. Consulta el archivo `LICENSE`.

## Que no subir al repositorio

El `.gitignore` excluye archivos generados y datos pesados o privados:

- audios (`.wav`, `.mp3`, etc.)
- excels de trabajo (`.xlsx`, `.xls`)
- salidas ELAN (`.eaf`, `.pfsx`, `.xml`)
- carpetas `build/`, `dist/`, `__pycache__/`
- zips y ejecutables generados

Si quieres publicar ejemplos, usa datos anonimizados y colocalos en una carpeta pensada para ello.

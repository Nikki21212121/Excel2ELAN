# Cambios recientes

## Preparacion para GitHub

- Anadida documentacion principal en `README.md`.
- Anadidas instrucciones de formato de Excel.
- Anadida guia para crear el ejecutable con PyInstaller.
- Anadido `.gitignore` para evitar subir datos pesados, privados o generados.
- Anadido `requirements.txt`.

## Plantilla ELAN

- El vocabulario controlado `An_int` incluye `<M-T/>`, `<T-M/>` y `<T-T/>`.
- La columna `SOLAPAMIENTO` se interpreta como `<SP/>`.
- Si `SUPERPOSICION` y `SOLAPAMIENTO` aparecen marcadas a la vez, no se duplica `<SP/>`.

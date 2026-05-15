# Crear el ejecutable

## 1. Preparar entorno

Desde PowerShell, entra en la carpeta del proyecto:

```powershell
cd "D:\Sara\Curso 2025-2026\Cosas María"
```

Crea y activa un entorno virtual:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

Instala dependencias:

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## 2. Generar el `.exe`

Opcion directa:

```powershell
python -m PyInstaller --onefile --windowed --name Extractor_ELAN "Transcription_exctractor_gui.py"
```

O usando el `.spec`:

```powershell
python -m PyInstaller "Extractor_ELAN.spec"
```

## 3. Resultado

El ejecutable queda en:

```text
dist/Extractor_ELAN.exe
```

La carpeta `build/` y el archivo dentro de `dist/` son generados automaticamente. No hace falta subirlos a GitHub.

## 4. Limpiar archivos generados

Si quieres regenerar desde cero:

```powershell
Remove-Item -Recurse -Force build, dist
Remove-Item -Force "Extractor_ELAN.exe" -ErrorAction SilentlyContinue
```

No borres los archivos `.py`, `.md`, `.spec` ni `requirements.txt`.

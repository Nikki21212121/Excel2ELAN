# Subir a GitHub

## Archivos recomendados para subir

- `README.md`
- `requirements.txt`
- `.gitignore`
- `.gitattributes`
- `Extractor_ELAN.spec`
- `Transcription_exctractor_gui.py`
- `transcription_extractor_core.py`
- `docs/`
- `tests/`

## Archivos que no conviene subir

- `build/`
- `dist/`
- `__pycache__/`
- `.idea/`
- archivos `.exe`
- archivos `.zip`
- audios de trabajo
- excels reales
- salidas `.eaf`, `.pfsx` o `.xml`

## Comandos iniciales

Desde la carpeta del proyecto:

```powershell
git init
git add README.md requirements.txt .gitignore .gitattributes Extractor_ELAN.spec Transcription_exctractor_gui.py transcription_extractor_core.py docs tests
git commit -m "Initial commit"
```

Despues crea un repositorio vacio en GitHub y copia los comandos que te da GitHub. Normalmente seran parecidos a:

```powershell
git branch -M main
git remote add origin https://github.com/USUARIO/NOMBRE-DEL-REPO.git
git push -u origin main
```

## Comprobar antes de subir

```powershell
git status
```

Si aparecen audios, excels reales, `.eaf`, `.exe`, `build/` o `dist/`, no los subas.

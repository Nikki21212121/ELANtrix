# Crear ejecutable de Windows

Puedes empaquetar el programa como `.exe` con PyInstaller.

## Instalar PyInstaller

Desde la carpeta del proyecto:

```powershell
python -m pip install pyinstaller
```

## Crear el ejecutable

```powershell
python -m PyInstaller --onefile --windowed --name Extractor_ELAN "Extractor_3_para_Eaf.py"
```

El ejecutable se generará en:

```text
dist\Extractor_ELAN.exe
```

## Comando completo desde PowerShell

```powershell
cd "RUTA\A\LA\CARPETA"
python -m pip install -r requirements.txt
python -m pip install pyinstaller
python -m PyInstaller --onefile --windowed --name Extractor_ELAN "Extractor_3_para_Eaf.py"
```

## Notas

- `--onefile` crea un único `.exe`.
- `--windowed` evita que se abra una consola negra junto a la interfaz.
- Si quieres reconstruir desde cero, borra las carpetas `build/` y `dist/` antes de ejecutar PyInstaller otra vez.

# Subir el proyecto a GitHub

## 1. Crear un repositorio en GitHub

En GitHub, crea un repositorio nuevo, por ejemplo:

```text
extractor-elan-excel
```

No hace falta añadir README ni licencia desde GitHub, porque este proyecto ya los incluye.

## 2. Abrir terminal en la carpeta del proyecto

```powershell
cd "D:\Curso Python UV\Tesis_Maria\Extractor_ELAN_GitHub"
```

## 3. Inicializar Git

```powershell
git init
git add .
git commit -m "Primera version del extractor ELAN a Excel"
```

## 4. Conectar con GitHub

Cambia la URL por la de tu repositorio:

```powershell
git branch -M main
git remote add origin https://github.com/TU_USUARIO/extractor-elan-excel.git
git push -u origin main
```

## 5. Comprobar antes de subir

Puedes revisar qué se va a subir con:

```powershell
git status
```

El archivo `.gitignore` evita subir por accidente:

- Excels generados.
- Archivos `.eaf`.
- carpetas `build/` y `dist/`.
- cachés de Python.
- archivos temporales de Excel.

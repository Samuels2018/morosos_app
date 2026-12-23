# Generador de Reportes de Morosos (Desktop)

Aplicación de escritorio (PySide6) para cargar un reporte base de **Efectos por Cobrar** y generar automáticamente:

1. **Cartelera de morosos horizontal en dólares** (`.xlsx`) — formato limpio, legible y apto para móvil.
2. **Estado de efectos por cobrar** (`.pdf`) — agrupado por razón social/comercial, con totales por grupo y total general.

## Cómo funciona

- Cargas el archivo fuente: `efectos por cobrar al DDMMYYYY.xlsx` (el que exporta el sistema).
- La app lee la hoja `ListadoCobros` (o detecta la hoja con encabezados válidos), limpia datos y normaliza montos.
- Por cada ejecución crea una **carpeta nueva** con nombre y fecha/hora:
  - `salidas_morosos/Reportes_Morosos_DDMMYYYY_YYYYMMDD_HHMMSS/`
  - Dentro quedan los 2 reportes generados.
- Si cargas otro reporte (u otro día), se crea otra carpeta, sin sobrescribir las anteriores.

## Requisitos

- Python 3.10+
- Dependencias: `PySide6`, `openpyxl`, `fpdf2` (ver `requirements.txt`)

## Ejecutar en desarrollo

```bash
cd morosos_app
python -m pip install -r requirements.txt
python main.py
```

## Tests

```bash
cd /ruta/al/proyecto
python -m pytest morosos_app/tests -q
```

## Compilar a .exe (Windows)

En una máquina Windows con Python instalado:

```bat
cd morosos_app
build_windows.bat
```

El ejecutable se genera en `dist\GeneradorReportesMorosos.exe` (no requiere servidor).

## Notas de diseño / precisión

- Los montos se normalizan (soporta formato numérico Excel y formato venezolano `1.234,56`).
- El total por fila se recalcula como: `Acumulado + meses - Saldo a favor`.
- La Cartelera XLSX se ordena por código/local para facilitar búsqueda; el PDF mantiene la agrupación por razón social.
- Se evita N+1/no aplica DB: el procesamiento es en memoria por lote sobre el archivo cargado.
- Si el archivo fuente tiene una estructura inesperada, la app muestra el error en el registro (no se generan archivos parciales).

## Descarga automática del EXE (para usuarios sin conocimientos técnicos)

Este proyecto incluye un workflow de GitHub Actions en `.github/workflows/build-windows-exe.yml` que compila el `.exe` en Windows automáticamente.

### Opción A — Descargar desde "Actions" (sin instalar nada)
1. Sube esta carpeta `morosos_app` a un repositorio de GitHub.
2. Ve a la pestaña **Actions** del repositorio.
3. Abre el workflow **"Build Windows EXE"** y haz clic en **Run workflow** (o espera a que corra en un push).
4. Cuando termine, entra a la ejecución y descarga el artifact **`GeneradorReportesMorosos-Windows`**.
5. Descomprime el ZIP y ejecuta `GeneradorReportesMorosos.exe`.

### Opción B — Descarga desde "Releases" (aún más fácil)
1. En GitHub, crea un tag/version (por ejemplo `v1.0.0`).
2. El workflow adjuntará automáticamente `GeneradorReportesMorosos-Windows.zip` en la sección **Releases**.
3. El usuario final solo descarga ese ZIP y abre el `.exe`.

> El ZIP incluye el ejecutable y un `LEEME_USUARIO.txt` con instrucciones simples.

## Releases automáticos (versionado)

El workflow publica un Release automáticamente en cada push a `main/master` (o ejecución manual), con un tag/versionado incremental:
- `v1.0.<run_number>` (ej. `v1.0.12`)

Cada Release incluye el ZIP `GeneradorReportesMorosos-Windows.zip` listo para descargar.  
No hay que crear tags manualmente.

# HONORARIOS APP - Módulo 2 | Honorarios por lo Visto

Aplicación de escritorio (Windows) para automatizar la liquidación de honorarios médicos a partir de los reportes Excel exportados de Hosvital. Por cada especialidad, procesa el archivo de entrada, aplica las reglas de negocio correspondientes (duplicados, anulados, cruces contra la relación médica, etc.) y genera un Excel de salida con las hojas de resultado (PRE, PENDIENTES X FACT, OBSERVACION, entre otras).

## Contenido

- [Especialidades soportadas](#especialidades-soportadas)
- [Estructura del proyecto](#estructura-del-proyecto)
- [Requisitos](#requisitos)
- [Instalación (entorno de desarrollo)](#instalación-entorno-de-desarrollo)
- [Ejecución en modo desarrollo](#ejecución-en-modo-desarrollo)
- [Flujo general de procesamiento](#flujo-general-de-procesamiento)
- [Generar el ejecutable (.exe) con PyInstaller](#generar-el-ejecutable-exe-con-pyinstaller)
- [Notas y archivos sensibles](#notas-y-archivos-sensibles)

## Especialidades soportadas

- **Cardiosync** — no requiere seleccionar médico.
- **Nefrología** — no requiere seleccionar médico.
- **Neumología** — no requiere seleccionar médico.
- **Neurocirugía** — no requiere seleccionar médico.
- **Pediatría** — no requiere seleccionar médico.
- **Urology** — no requiere seleccionar médico.
- **Medicina Interna** — requiere seleccionar médico: Consultorio Lamar, Fabian Meneses o Marcos Garcia.*

\* Luis Rodriguez está contemplado en la UI pero **aún no tiene backend implementado** (`honorarios_app/core/processor.py`).

Cada especialidad valida, antes de procesar, que el archivo Excel de entrada tenga las hojas obligatorias correspondientes (ver `honorarios_app/config/specialty_requirements.py`). Si falta alguna hoja requerida, el proceso se bloquea y se le informa al usuario qué falta.

## Estructura del proyecto

```text
HONORARIOS2/
├── main.py                        # Punto de entrada de la aplicación (UI)
├── HONORARIOS_APP_VISTO.spec      # Spec de PyInstaller para generar el .exe
├── requirements.txt                # Dependencias de Python
├── honorarios_app/
│   ├── config/
│   │   ├── constants.py            # Título, tema, tamaño de ventana
│   │   ├── settings.py             # Carga/guardado de preferencias de usuario
│   │   ├── settings.json           # Preferencias persistidas (tema, tamaño de ventana, etc.)
│   │   └── specialty_requirements.py  # Matriz de hojas obligatorias/opcionales por especialidad
│   ├── core/
│   │   ├── processor.py            # Orquestador: valida, ejecuta la especialidad y arma el resumen
│   │   ├── excel_utils.py
│   │   ├── models.py
│   │   ├── output_writer.py
│   │   └── validators.py
│   ├── services/
│   │   └── specialty_factory.py    # Metadatos de especialidades para la UI
│   ├── specialties/                # Lógica de negocio de cada especialidad
│   │   ├── base_vistos.py          # Clase base común
│   │   ├── cardiosync.py
│   │   ├── nefrologia.py
│   │   ├── neumologia.py
│   │   ├── neurocirugia.py
│   │   ├── pediatria.py
│   │   ├── urology.py
│   │   └── medicina_interna/       # Un procesador por médico
│   ├── ui/                         # Interfaz gráfica (ttkbootstrap / tkinter)
│   │   ├── main_window.py
│   │   ├── controller.py
│   │   ├── dialogs.py
│   │   └── state.py
│   └── resources/                  # Ícono e insumos empaquetados en el .exe
├── build/                          # Generado por PyInstaller (no versionar)
├── dist/                           # Generado por PyInstaller (no versionar)
└── tests/
```

## Requisitos

- **Windows** (la app usa `tkinter`/`ttkbootstrap` y genera `.ico`/`.exe`).
- **Python 3.11+** (el proyecto se desarrolla y compila con Python 3.11).
- Dependencias listadas en `requirements.txt`:
  - `pandas`
  - `openpyxl`
  - `ttkbootstrap`
- `tkinter` viene incluido con la instalación estándar de Python en Windows, no requiere instalación aparte.

## Instalación (entorno de desarrollo)

1. Clona o descarga el repositorio.
2. (Recomendado) Crea un entorno virtual:

   ```powershell
   python -m venv .venv
   .venv\Scripts\activate
   ```

3. Instala las dependencias:

   ```powershell
   python -m pip install -r requirements.txt
   ```

## Ejecución en modo desarrollo

Desde la raíz del proyecto, con el entorno virtual activado:

```powershell
python main.py
```

Esto abre la ventana principal de la aplicación (tema `flatly` por defecto, configurable en `honorarios_app/config/settings.json`).

## Flujo general de procesamiento

1. El usuario selecciona la **especialidad** (y el **médico**, si aplica) y el **archivo Excel** exportado de Hosvital.
2. `Processor` (`honorarios_app/core/processor.py`) valida que el archivo tenga las hojas obligatorias para esa especialidad (`specialty_requirements.py`).
3. Se resuelve la clase de negocio correspondiente (`honorarios_app/specialties/*.py`) y se ejecuta `process()`, que típicamente:
   - Detecta la hoja principal y el encabezado real dentro del archivo.
   - Separa registros sin nombre, anulados y duplicados.
   - Cruza los registros contra la hoja `RELACION MEDICO` (o equivalente) por identificación + fecha.
   - Genera las hojas de salida: `PRE`, `PENDIENTES X FACT`, `OBSERVACION`, `sheet(2)`, etc., con estilo aplicado (colores, autofiltro, ancho de columnas).
4. Se exporta el Excel final a la carpeta de salida indicada por el usuario.
5. La UI muestra un resumen (registros procesados, no facturables, hojas generadas, pendientes, etc.).

## Generar el ejecutable (.exe) con PyInstaller

El proyecto ya incluye un archivo de especificación (`HONORARIOS_APP_VISTO.spec`) con toda la configuración necesaria (ícono, recursos incluidos, nombre del ejecutable, modo ventana sin consola). **Se recomienda compilar siempre usando ese `.spec`** en lugar de correr `pyinstaller main.py` desde cero, para no perder esa configuración.

### 1. Instalar PyInstaller

```powershell
python -m pip install pyinstaller
```

### 2. Generar el build y el dist

Desde la raíz del proyecto (con el entorno virtual activado):

```powershell
pyinstaller HONORARIOS_APP_VISTO.spec
```

Esto crea (o regenera) dos carpetas en la raíz del proyecto:

- **`build/`** → archivos intermedios de compilación (análisis, `.pyz`, `.pkg`, etc.). No es necesario distribuirla.
- **`dist/HONORARIOS_APP_VISTO/`** → carpeta final lista para distribuir, que contiene:
  - `HONORARIOS_APP_VISTO.exe` → el ejecutable de la aplicación.
  - `_internal/` → librerías y recursos que el `.exe` necesita para funcionar (debe mantenerse junto al `.exe`, en la misma carpeta).

### 3. Ejecutar el .exe generado

```powershell
dist\HONORARIOS_APP_VISTO\HONORARIOS_APP_VISTO.exe
```

### 4. Distribuir la aplicación

Para entregar la aplicación a un usuario final, comprime **toda la carpeta** `dist/HONORARIOS_APP_VISTO/` (no solo el `.exe` suelto, porque necesita `_internal/` para funcionar) y compártela como `.zip`.

### Recompilar tras cambios en el código

Cada vez que se modifique algo en `honorarios_app/` o en `main.py`, hay que volver a correr:

```powershell
pyinstaller HONORARIOS_APP_VISTO.spec
```

Si PyInstaller reporta advertencias de archivos "en uso" o el `.exe` no se actualiza, cierra la aplicación (`HONORARIOS_APP_VISTO.exe`) antes de recompilar, o borra manualmente `build/` y `dist/` y vuelve a compilar desde cero:

```powershell
Remove-Item -Recurse -Force build, dist
pyinstaller HONORARIOS_APP_VISTO.spec
```

> `build/` y `dist/` están excluidos del control de versiones (ver `.gitignore`): son artefactos generados localmente y no deben subirse al repositorio.

## Notas y archivos sensibles

- Los archivos `.xlsx`/`.xls` de la raíz del proyecto (reportes reales de pacientes y médicos) **no se versionan** — están excluidos vía `.gitignore`. Úsalos solo de forma local para pruebas.
- Los scripts `test_*.py` de la raíz contienen rutas y casos con datos reales de médicos; tampoco se versionan.
- `honorarios_app/config/settings.json` guarda preferencias de usuario (tema, tamaño de ventana) y sí se versiona porque no contiene datos sensibles.

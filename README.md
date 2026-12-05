# HONORARIOS APP - Módulo 2 | Honorarios por lo Visto

Aplicación de escritorio (Windows) de la Clínica San José de Cúcuta para liquidar honorarios médicos a partir de los reportes Excel exportados de Hosvital. Por cada especialidad lee el archivo de entrada, aplica las reglas de negocio (duplicados, anulados, cruces contra la relación del médico, tarifas, etc.) y genera un Excel de salida con las hojas de resultado (PRE, PENDIENTES X FACT, OBSERVACION, entre otras).

Además de liquidar, la aplicación guarda las **tarifas** (con historial de vigencias), el **historial de liquidaciones** (con total pagado, estado Terminado y registro de cambios) y trae una **Ayuda** completa dentro del programa. Funciona sin internet y todos los datos quedan en el computador donde se usa.

> El Excel que genera la app es un **borrador de trabajo para la contadora**. Solo el de Neurocirugía se entrega tal cual al médico.

## Contenido

- [Especialidades soportadas](#especialidades-soportadas)
- [Pantallas de la aplicación](#pantallas-de-la-aplicación)
- [Dónde guarda sus datos](#dónde-guarda-sus-datos)
- [Estructura del proyecto](#estructura-del-proyecto)
- [Requisitos](#requisitos)
- [Instalación (entorno de desarrollo)](#instalación-entorno-de-desarrollo)
- [Ejecución en modo desarrollo](#ejecución-en-modo-desarrollo)
- [Flujo general de procesamiento](#flujo-general-de-procesamiento)
- [Pruebas automáticas](#pruebas-automáticas)
- [Generar el ejecutable (.exe) con PyInstaller](#generar-el-ejecutable-exe-con-pyinstaller)
- [Entrega y actualización en el computador de la contadora](#entrega-y-actualización-en-el-computador-de-la-contadora)
- [Notas y archivos sensibles](#notas-y-archivos-sensibles)

## Especialidades soportadas

- **Nefrología**
- **Neumología**
- **Neurocirugía**
- **Pediatría**
- **Urology**

Medicina Interna y Cardiosync se retiraron del sistema (los médicos ya no hacen parte de la clínica); por eso ninguna especialidad pide seleccionar médico.

Cada especialidad valida, antes de procesar, que el Excel de entrada tenga las hojas obligatorias (ver `honorarios_app/config/specialty_requirements.py`; las declara `honorarios_app/specialties/registro.py`). Si falta alguna, el proceso se bloquea y se le dice al usuario cuál. Al elegir el archivo, la pantalla Liquidar lo revisa sola y muestra si está listo.

Reglas de negocio importantes (el comportamiento actual es la referencia y está protegido por pruebas):

- **Neurocirugía:** solo se paga lo que está facturado en Hosvital **y** en la relación del médico, el mismo día (cédula + código + fecha). La regla 100 % / 60 % se aplica por paciente y por día. Con `CANTIDAD #2`: mismo valor facturado → una fila con neto ×2 × porcentaje; valores distintos → una fila por factura. `CONSULTA EXTERNA` es opcional. La columna `FECHA ATENCION` nunca se elimina.
- **Todas:** la hoja principal de entrada (Sheet0) se copia sin cambios como **primera hoja** del Excel de salida.
- **Tarifas:** una liquidación usa la tarifa vigente el **día 1 del mes liquidado**.

## Pantallas de la aplicación

El menú lateral tiene cuatro secciones y un botón de modo claro/oscuro (la elección se recuerda).

### Liquidar

1. Elegir especialidad, archivo de Hosvital y carpeta de salida (el nombre del archivo se sugiere solo).
2. La app revisa el archivo y avisa qué hoja falta, si falta alguna.
3. "Liquidar" muestra el avance y la bitácora. Al terminar aparece un **panel de resultado**: registros procesados, **Pendientes x fact** (el mismo número de la hoja `PENDIENTES X FACT`; en Neumología suma también la hoja de observaciones) y avisos, por ejemplo los **códigos sin tarifa**, con un enlace para abrir Tarifas en esa especialidad y mes.
4. "Abrir último archivo" / "Abrir carpeta" abren el resultado.

### Tarifas

Los valores los define el área de contratación con la EPS; no están en el código.

- Consulta por especialidad, tarifario (Normal / Coosalud en Urology), mes y código, con el historial de cada código. Los códigos sin valor (p. ej. "NO OFERTADO") se muestran como "Sin valor".
- **Cambiar valor**, **Agregar código**, **Desactivar código** (nunca se borran valores anteriores; cada cambio tiene "vigente desde") e **Importar desde Excel** (Pediatría y Urology). La importación avisa de los códigos repetidos y deja escoger el valor.
- Cada cambio muestra un resumen, pide confirmación y deja antes una copia de respaldo en `datos/respaldos`.

### Historial

Cada liquidación queda guardada (también las que se repiten).

- Filtros: **Especialidad**, **Mes liquidado** (mes de los servicios), **Mes en que se hizo** (mes en que se ejecutó la liquidación) y **Estado**.
- Columnas: Hecha el, Especialidad, Mes liquidado, Registros, Pendientes x fact, Total de la app (aún sin llenar), Total pagado y Estado.
- **Editar total** guarda el *Total pagado*; **Terminado** lo bloquea; **Reabrir…** pide la **clave**.
- La **clave** se crea dentro del programa con "Clave…" (mínimo 6 caracteres). Se guarda cifrada (PBKDF2-SHA256 con sal) en la base local; no está en el código y no se puede recuperar.
- **Pendientes por facturar** muestra esa hoja del Excel (una pestaña por tabla). **Registro de cambios** lista quién (usuario de Windows) cambió qué, cuándo, el valor anterior y el nuevo, y los intentos fallidos de clave.
- El Excel de salida se puede abrir y modificar siempre; lo que se bloquea es el Total pagado.

### Ayuda

Guía dentro del programa, sin internet: cómo liquidar paso a paso, el archivo de Hosvital que necesita cada especialidad, qué significan los avisos, cómo cambiar una tarifa, el Historial y la clave, dónde queda cada cosa y preguntas frecuentes. Tiene índice y buscador. Su contenido está en `honorarios_app/ui/ayuda_texto.py` (la lista de hojas por especialidad se arma sola desde `specialty_requirements.py`).

## Dónde guarda sus datos

Carpeta `datos/` junto al programa (junto al `.exe` en la versión empaquetada, o en la raíz del proyecto en desarrollo). Si no se puede escribir ahí, usa `%LOCALAPPDATA%\HONORARIOS_VISTO\datos`. Se puede forzar otra carpeta con la variable de entorno `HONORARIOS_DATA_DIR` (la usan las pruebas).

| Archivo / carpeta | Contenido |
| --- | --- |
| `datos/tarifas.db` | Tarifas con historial de vigencias |
| `datos/liquidaciones.db` | Historial, totales pagados, estado Terminado, clave cifrada y registro de cambios |
| `datos/respaldos/` | Copias de `tarifas.db` antes de cada cambio (se conservan las últimas 20) |
| `datos/preferencias.json` | Modo claro / oscuro |
| `logs/` (junto al programa) | Registro técnico de cada ejecución; si falla algo, este es el archivo que se envía a soporte |

`datos/` y `logs/` están en `.gitignore`: **nunca se suben al repositorio**.

## Estructura del proyecto

```text
HONORARIOS_VISTO/
├── main.py                          # Punto de entrada de la aplicación (UI)
├── HONORARIOS_APP_VISTO.spec        # Spec de PyInstaller para generar el .exe
├── requirements.txt                 # Dependencias de ejecución (versiones fijas)
├── requirements-dev.txt             # Dependencias de desarrollo (pytest)
├── pytest.ini
├── honorarios_app/
│   ├── config/
│   │   ├── constants.py             # Título, tema, tamaño de ventana
│   │   ├── settings.py / settings.json
│   │   ├── preferencias.py          # Modo claro/oscuro (datos/preferencias.json)
│   │   └── specialty_requirements.py  # Hojas obligatorias/opcionales por especialidad
│   ├── core/
│   │   ├── processor.py             # Orquestador: valida, ejecuta la especialidad y arma el resumen
│   │   ├── tarifas.py               # Base de tarifas (SQLite, vigencias, respaldos)
│   │   ├── consulta_tarifas.py      # Lectura de tarifas por mes para la liquidación y la pantalla
│   │   ├── edicion_tarifas.py       # Cambiar / agregar / desactivar / importar con confirmación
│   │   ├── importar_tarifas.py      # Lectura de los Excel de tarifario
│   │   ├── tarifas_iniciales.py     # Valores fijos que se cargan una sola vez
│   │   ├── liquidaciones.py         # Historial, total pagado, Terminado, clave y registro de cambios
│   │   ├── pendientes.py            # Lee la hoja PENDIENTES X FACT del Excel de salida
│   │   ├── panel_resultado.py       # Panel que se muestra al terminar una liquidación
│   │   ├── hoja_original.py         # Copia la hoja de entrada como primera hoja de la salida
│   │   ├── pasos.py / errores.py / registro.py   # Pasos, errores claros y logs
│   │   ├── excel_utils.py / output_writer.py / validators.py / models.py
│   ├── services/
│   │   └── specialty_factory.py     # Metadatos de especialidades para la UI
│   ├── specialties/                 # Lógica de negocio de cada especialidad
│   │   ├── registro.py              # Declaración única de cada especialidad
│   │   ├── base_vistos.py / base_relacion_diaria.py   # Clases base
│   │   ├── nefrologia.py · neumologia.py · neurocirugia.py · pediatria.py · urology.py
│   ├── ui/                          # Interfaz gráfica (ttkbootstrap / tkinter)
│   │   ├── main_window.py           # Ventana con menú lateral (Liquidar, Tarifas, Historial, Ayuda)
│   │   ├── controller.py
│   │   ├── dialogos_tarifas.py / dialogos_historial.py
│   │   ├── ayuda_texto.py           # Contenido de la Ayuda
│   │   ├── paleta.py / pantalla.py  # Colores claro/oscuro y tamaño de ventana
│   └── resources/                   # Ícono y manual PDF empaquetados en el .exe
├── datos/                           # Bases locales (no se versiona)
├── logs/                            # Registros (no se versiona)
├── build/ · dist/                   # Generados por PyInstaller (no se versionan)
└── tests/                           # Pruebas automáticas (tests/datos no se versiona)
```

## Requisitos

- **Windows** (la app usa `tkinter` / `ttkbootstrap` y genera `.exe`).
- **Python 3.11** (con el que se desarrolla y compila).
- Dependencias de `requirements.txt` (versiones fijas): `pandas`, `openpyxl`, `ttkbootstrap`, `xlrd`.
- Para las pruebas: `requirements-dev.txt` (agrega `pytest`).
- `tkinter` viene con la instalación estándar de Python en Windows.

## Instalación (entorno de desarrollo)

1. Clona o descarga el repositorio.
2. (Recomendado) crea un entorno virtual:

   ```powershell
   python -m venv .venv
   .venv\Scripts\activate
   ```

3. Instala las dependencias:

   ```powershell
   python -m pip install -r requirements-dev.txt
   ```

## Ejecución en modo desarrollo

```powershell
python main.py
```

En desarrollo, las bases se crean en `datos/` dentro del proyecto. Para trabajar con datos de prueba sin tocar los reales:

```powershell
$env:HONORARIOS_DATA_DIR = "C:\ruta\a\datos_prueba"
python main.py
```

## Flujo general de procesamiento

1. El usuario elige la **especialidad** y el **archivo Excel** de Hosvital; la app lo revisa.
2. `Processor` (`core/processor.py`) valida las hojas obligatorias, resuelve la clase de la especialidad (`specialties/*.py`) y ejecuta `process()`, que típicamente:
   - Detecta la hoja principal y el encabezado real.
   - Separa registros sin nombre, anulados y duplicados.
   - Cruza contra la relación del médico por identificación + fecha (+ código en Neurocirugía).
   - Busca el valor de cada procedimiento en la base de tarifas (tarifa del día 1 del mes liquidado). Un código sin tarifa queda sin valor y se avisa.
   - Genera las hojas de salida (`PRE`, `PENDIENTES X FACT`, `OBSERVACION`, etc.) con su estilo, incluida la hoja original como primera hoja.
3. Se exporta el Excel a la carpeta elegida y se guarda la liquidación en el Historial.
4. Se muestra el panel de resultado.

## Pruebas automáticas

```powershell
python -m pytest
```

Hay pruebas por especialidad que comparan el resultado contra salidas conocidas (celda por celda), además de pruebas de tarifas, edición, historial, clave, pendientes, panel de resultado, controlador, estilos y Ayuda. Los Excel de prueba están en `tests/datos/<especialidad>/` (entrada `*_entrada.xlsx` y salida `*_salida.xlsx`), contienen datos de pacientes y **no se versionan**: sin ellos esas pruebas se omiten. Si cambia el resultado de una liquidación sin que se haya pedido, una prueba debe fallar.

## Generar el ejecutable (.exe) con PyInstaller

El proyecto incluye `HONORARIOS_APP_VISTO.spec` con la configuración necesaria (ícono, recursos, nombre, modo ventana sin consola). **Compila siempre con ese `.spec`**, no con `pyinstaller main.py`.

1. Instalar PyInstaller:

   ```powershell
   python -m pip install pyinstaller
   ```

2. Generar el build (desde la raíz, con el entorno virtual activo):

   ```powershell
   pyinstaller HONORARIOS_APP_VISTO.spec
   ```

   Crea `build/` (intermedios, no se distribuye) y `dist/HONORARIOS_APP_VISTO/` con `HONORARIOS_APP_VISTO.exe` y `_internal/` (deben ir juntos).

3. Probar:

   ```powershell
   dist\HONORARIOS_APP_VISTO\HONORARIOS_APP_VISTO.exe
   ```

Si el `.exe` no se actualiza o PyInstaller reporta archivos en uso, cierra la aplicación o limpia y recompila:

```powershell
Remove-Item -Recurse -Force build, dist
pyinstaller HONORARIOS_APP_VISTO.spec
```

> El `.exe` **no incluye** las bases de datos: la carpeta `datos/` se crea sola la primera vez que se abre, **vacía** (sin tarifas cargadas, sin historial y sin clave). Ver la sección siguiente.

## Entrega y actualización en el computador de la contadora

Se entrega la carpeta `dist/HONORARIOS_APP_VISTO/` comprimida en `.zip` (completa: el `.exe` solo no funciona sin `_internal/`). La contadora la descomprime y abre `HONORARIOS_APP_VISTO.exe`; no necesita instalar Python ni tener internet.

**Primera entrega**

1. Genera el `.exe` como se explicó arriba.
2. Copia a `dist\HONORARIOS_APP_VISTO\datos\` **solo** el archivo `tarifas.db` (el que tiene las tarifas aprobadas). **No copies** `liquidaciones.db`, `respaldos/`, `preferencias.json`, `logs/` ni ningún Excel: ahí hay pruebas, tu clave o datos de pacientes.
3. Comprime la carpeta y entrégala.
4. La contadora crea **su propia clave** la primera vez en Historial → "Clave…". El Historial arranca vacío.

**Actualizaciones**

- Reemplaza **solo** el `.exe` y la carpeta `_internal/`. **No borres ni reemplaces `datos/`** del computador de la contadora: ahí están su historial, su clave y sus tarifas.
- Las tarifas nuevas se cargan desde la pantalla Tarifas, no hace falta cambiar archivos.

**Copia de seguridad:** copiar la carpeta `datos/` completa (por ejemplo a una memoria USB) guarda tarifas, historial y clave.

## Notas y archivos sensibles

- Los `.xlsx` / `.xls` (reportes reales de pacientes y médicos) **nunca se versionan**: están excluidos en `.gitignore`. Úsalos solo en local. Lo mismo aplica a `tests/datos/`, `datos/`, `logs/` y `capturas/`.
- En `.gitignore` solo se **agregan** líneas; no se quitan las que protegen datos de pacientes.
- `honorarios_app/config/settings.json` guarda preferencias de la app y sí se versiona; el modo claro/oscuro se guarda aparte en `datos/preferencias.json`.
- Las **tarifas** las define el área de contratación con la EPS. Nunca se escriben en el código: se cargan en la pantalla Tarifas.
- Las bases guardan tarifas, totales y registros de cambios; los datos de pacientes están en los Excel que se generan, que deben tratarse como información reservada.

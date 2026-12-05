"""Contenido de la sección Ayuda (Fase 5F): guía por temas, sin tkinter y sin internet.

Cada tema es un par (título, texto). Las hojas que pide cada especialidad no se escriben
a mano: salen de la misma matriz que usa el programa para revisar el archivo, así la ayuda
nunca queda desactualizada.
"""
from __future__ import annotations

import unicodedata
from dataclasses import dataclass


@dataclass(frozen=True)
class Tema:
    id: str
    titulo: str
    texto: str


def _sin_tildes(texto: str) -> str:
    base = unicodedata.normalize("NFD", texto.lower())
    return "".join(c for c in base if unicodedata.category(c) != "Mn")


INICIO = """\
BIENVENIDA

Este programa liquida los honorarios médicos «por lo visto» a partir de los archivos Excel que se
exportan de Hosvital. Funciona sin internet y todo queda guardado en este computador.

Qué hace
• Lee el Excel de Hosvital y la relación del médico.
• Calcula el valor de cada procedimiento con las tarifas guardadas en "Tarifas".
• Genera un Excel de trabajo  y guarda la liquidación en el "Historial".

Qué NO hace
• No envía nada a nadie. El Excel que genera es un borrador de trabajo; no es el
  archivo que se entrega al médico.
• No borra ni modifica el archivo de Hosvital.

Cómo usar esta ayuda
Elige un tema en la lista de la izquierda. Con el cuadro «Buscar» puedes encontrar un tema por una
palabra (por ejemplo: clave, tarifa, pendientes, carpeta).
"""

PASO_A_PASO = """\
CÓMO LIQUIDAR, PASO A PASO

1. Entra a "Liquidar" (menú de la izquierda).
2. Elige la especialidad.
3. Pulsa "Elegir…" junto al archivo y escoge el Excel que exportaste de Hosvital.
   El programa lo revisa solo y te dice debajo del archivo si está listo o qué hoja falta.
   Si dudas de qué hojas necesita, pulsa "Ver requisitos" junto a la especialidad.
4. Pulsa "Elegir…" junto a la carpeta de salida y elige dónde guardar el resultado.
   El nombre del archivo se sugiere solo; puedes cambiarlo.
5. Pulsa "Liquidar" y espera el mensaje de finalizado. El avance se ve en la barra y en la bitácora.
6. Al terminar aparece un panel con el resumen: registros procesados, pendientes por facturar y avisos.
7. Abre el resultado con "Abrir último archivo", o la carpeta con "Abrir carpeta".
8. La liquidación queda guardada sola en el "Historial".

Para empezar otra liquidación sin cerrar el programa pulsa "Limpiar".

Importante
• Cierra el Excel de salida antes de volver a liquidar con el mismo nombre; si está abierto en Excel,
  Windows no deja reemplazarlo.
• El resultado no cambia por volver a liquidar el mismo archivo: con los mismos datos y las mismas
  tarifas sale lo mismo.
"""

ARCHIVO_HOSVITAL = """\
EL ARCHIVO DE HOSVITAL

Cada especialidad necesita un Excel con ciertas hojas. Si falta una obligatoria, el programa no deja
liquidar y dice cuál falta. Las hojas opcionales mejoran el resultado pero no bloquean.

Reglas generales
• La hoja principal puede llamarse Sheet0, Sheet(0) o parecido; si no la encuentra, usa la primera
  hoja del libro. Se copia sin cambios como primera hoja del Excel de salida.
• No hace falta borrar hojas que sobren.
• Los nombres de las hojas deben ser los que pide cada especialidad (abajo).

Hojas que pide cada especialidad
(esta lista sale de la misma revisión que hace el programa)

{requisitos}
"""

AVISOS = """\
QUÉ SIGNIFICAN LOS AVISOS

Al terminar la liquidación el panel puede decir «terminada sin avisos» o «terminada con avisos».
Con avisos no es un error: terminó, pero hay algo que revisar.

• Pendientes x fact
  Son los pacientes o procedimientos que el médico relacionó pero que no aparecen facturados en
  Hosvital (o al revés). No se pagan hasta que se facturen. Es el mismo número que tiene la hoja
  «PENDIENTES X FACT» del Excel de salida (en Neumología suma también la hoja de observaciones).
  Se pueden ver sin abrir el Excel: Historial → «Pendientes por facturar».

• Códigos sin tarifa
  Son procedimientos que están en la relación pero no tienen valor cargado para ese mes. Quedan
  SIN valor en el Excel. Solución: cárgalos en "Tarifas" (el panel trae el botón «Ver tarifas de…»)
  y vuelve a liquidar. Si aparecen en la tabla como «Sin valor», el código existe pero la clínica
  aún no definió su precio.

• Otros avisos
  Cualquier otra observación (por ejemplo, una hoja opcional que no venía en el archivo) aparece en el panel
  y en la bitácora con su explicación.

Un error rojo es distinto: la liquidación no se hizo. El mensaje dice en qué paso falló.
"""

TARIFAS = """\
CÓMO CAMBIAR O CARGAR UNA TARIFA

Las tarifas las define el área de contratación con la EPS. El programa solo las guarda; no están
escritas en el código.

Entra a "Tarifas", elige la especialidad, el tarifario y el mes.

• Cambiar un valor: elige el código y pulsa "Cambiar valor". Escribe el valor nuevo y la
  fecha desde la que rige («vigente desde»).
• Agregar un código nuevo: "Agregar código": código, nombre, valor y fecha de vigencia.
• Desactivar un código ("Desactivar código"): deja de usarse desde esa fecha. No se borra; queda en el historial.
• "Importar desde Excel": sirve para cargar el tarifario completo de Pediatría o Urología. Si el Excel
  trae el mismo código repetido con valores distintos, el programa avisa y te deja escoger cuál usar.

Cómo se aplica la fecha
La liquidación de un mes usa la tarifa que regía el día 1 de ese mes. Por eso, si cambias un valor
«desde el 15», se aplicará desde la liquidación del mes siguiente.

Seguridad
• Antes de guardar, el programa muestra un resumen y pide confirmación.
• Antes de cada cambio guarda una copia de respaldo en la carpeta «respaldos» (dentro de «datos»).
• Los valores anteriores no se borran: así se sabe qué tarifa se usó en cada liquidación.
"""

HISTORIAL = """\
EL HISTORIAL

Cada liquidación queda guardada sola con su fecha, especialidad, mes liquidado, registros y pendientes.

Filtros
• Especialidad.
• Mes liquidado: el mes de los servicios (por ejemplo 08/2026).
• Mes en que se hizo: el mes en que se ejecutó la liquidación; sirve para saber cuántas se hicieron en un mes.
• Estado: En edición o Terminado.

Total pagado y Terminado
1. Selecciona la liquidación y pulsa «Editar total»: escribe lo que realmente se pagó.
2. Cuando esté todo definido, pulsa «Terminado». El total queda bloqueado.
3. Para volver a editarlo pulsa «Reabrir…» y escribe la clave.

La clave
• Se crea la primera vez con «Clave…» (mínimo 6 caracteres) y la crea quien administra el programa.
• Se guarda cifrada: el programa no puede mostrarla después. Anótala en un lugar seguro.
• Si se olvida no hay forma de recuperarla desde el programa.

Otros botones
• Abrir archivo: abre el Excel de esa liquidación.
• Pendientes por facturar: muestra la hoja de pendientes, una pestaña por tabla.
• Registro de cambios: quién cambió qué y cuándo (totales, terminados, reaperturas e intentos fallidos de clave).

El Excel generado se puede abrir y modificar siempre; lo que se bloquea con «Terminado» es el Total pagado.
"""

DONDE_ESTAN = """\
DÓNDE QUEDA CADA COSA

El programa guarda sus datos en la carpeta «datos», junto al programa (.exe). Si no puede escribir allí,
usa %LOCALAPPDATA%\\HONORARIOS_VISTO\\datos.

Dentro de «datos»
• tarifas.db: las tarifas con su historial.
• liquidaciones.db: el Historial, los totales pagados, la clave (cifrada) y el registro de cambios.
• respaldos: copias de seguridad de las tarifas, antes de cada cambio.
• preferencias.json: el modo claro u oscuro.

Junto al programa
• logs: registro técnico de cada ejecución. Si algo falla, este es el archivo que hay que enviar.

Los Excel de salida
Quedan en la carpeta que elegiste al liquidar.

Copias de seguridad
Para guardar todo, copia la carpeta «datos» completa. Para pasar el programa a otro computador, copia
también esa carpeta. Al actualizar el programa, reemplaza solo el .exe y no borres «datos»: allí está
el historial y la clave.
"""

PROBLEMAS = """\
PREGUNTAS FRECUENTES Y PROBLEMAS

El programa dice que falta una hoja.
Revisa el nombre de la hoja en el Excel (la lista está en el tema «El archivo de Hosvital»). Si el
archivo se exportó de otro reporte de Hosvital, no sirve.

No me deja guardar el Excel de salida.
El archivo está abierto en Excel o la carpeta está protegida. Ciérralo o elige otro nombre u otra carpeta.

Un procedimiento salió sin valor.
No tiene tarifa para ese mes. Mira «Qué significan los avisos» y cárgala en "Tarifas".

Los valores de este mes no cambiaron después de cambiar una tarifa.
La liquidación usa la tarifa del día 1 del mes liquidado. Para que aplique al mes en curso, la fecha
«vigente desde» debe ser el día 1 o anterior.

El número de pendientes del Historial es distinto al de la hoja.
Debe ser igual. Si no, avisa: puede ser una liquidación anterior a esta versión (muestra «—»).

Olvidé la clave de reapertura.
No se puede recuperar desde el programa. Quien administra el sistema debe resolverlo.

El programa se cerró solo o muestra un error raro.
Abre la carpeta «logs», toma el archivo más reciente y envíalo a quien da soporte, junto con el
mensaje que viste.

¿Puedo liquidar dos veces el mismo archivo?
Sí. Queda una fila nueva en el Historial por cada vez.

¿Hay datos de pacientes dentro del programa?
El programa guarda en sus bases solo tarifas, totales y registros de cambios. Los datos de pacientes
están en los Excel que tú generas; cuídalos como información reservada.
"""

OTRAS = """\
OTRAS FUNCIONES

• Modo claro / oscuro: botón al final del menú de la izquierda. El programa recuerda tu elección.
• Manual de usuario (PDF) y Acerca del sistema: botones al pie de esta pantalla.
• Si trabajas en una pantalla pequeña, la ventana se ajusta sola; puedes maximizarla.
"""


def _requisitos_de_especialidades() -> str:
    # Se importa aquí para que este módulo se pueda cargar sin pandas.
    from honorarios_app.config.specialty_requirements import build_specialty_requirements_message
    from honorarios_app.specialties.registro import ESPECIALIDADES

    bloques = []
    for esp in ESPECIALIDADES:
        try:
            bloques.append(build_specialty_requirements_message(esp.nombre))
        except Exception:  # la ayuda nunca debe impedir abrir el programa
            bloques.append(f"Especialidad: {esp.nombre}\n(No se pudo leer su lista de hojas.)")
    return "\n\n".join(bloques)


def temas() -> list[Tema]:
    """Todos los temas de la Ayuda, en el orden en que se muestran en el índice."""
    return [
        Tema("inicio", "Bienvenida", INICIO),
        Tema("paso_a_paso", "Cómo liquidar, paso a paso", PASO_A_PASO),
        Tema("archivo", "El archivo de Hosvital", ARCHIVO_HOSVITAL.replace("{requisitos}", _requisitos_de_especialidades())),
        Tema("avisos", "Qué significan los avisos", AVISOS),
        Tema("tarifas", "Cambiar o cargar una tarifa", TARIFAS),
        Tema("historial", "El Historial y la clave", HISTORIAL),
        Tema("donde", "Dónde queda cada cosa", DONDE_ESTAN),
        Tema("problemas", "Preguntas frecuentes", PROBLEMAS),
        Tema("otras", "Otras funciones", OTRAS),
    ]


def buscar(lista: list[Tema], consulta: str) -> list[Tema]:
    """Temas cuyo título o texto contiene la consulta (sin importar mayúsculas ni tildes)."""
    palabras = [p for p in _sin_tildes(consulta).split() if p]
    if not palabras:
        return list(lista)
    encontrados = []
    for tema in lista:
        pajar = _sin_tildes(tema.titulo + "\n" + tema.texto)
        if all(p in pajar for p in palabras):
            encontrados.append(tema)
    return encontrados


# Compatibilidad: texto de la guía inicial (antes era la única pantalla de ayuda).
GUIA_RAPIDA = PASO_A_PASO

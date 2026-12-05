"""Texto de la sección Ayuda (la guía completa llega en un paso posterior de la Fase 5)."""
from __future__ import annotations

GUIA_RAPIDA = """\
CÓMO LIQUIDAR

1. En "Liquidar", elige la especialidad.
2. Elige el archivo que exportaste de Hosvital. El programa lo revisa solo y te dice,
   debajo del archivo, si está listo para liquidar o qué hoja falta.
3. Elige la carpeta donde quieres guardar el resultado. El nombre del archivo se sugiere
   solo; puedes cambiarlo.
4. Pulsa "Liquidar" y espera el mensaje de finalizado. El avance se ve en la barra y en la bitácora.
5. Abre el archivo generado con "Abrir último archivo", o la carpeta con "Abrir carpeta".

QUÉ ES EL ARCHIVO QUE GENERA EL PROGRAMA

Es un borrador de trabajo para la contadora. No es el archivo que se envía al médico.

SI ALGO FALLA

Mira la bitácora (abajo en "Liquidar"). Allí queda cada paso. Si aparece un error, el mensaje
dice en qué paso ocurrió y dónde está el registro técnico.

OTRAS SECCIONES

• Tarifas: valores vigentes por especialidad, tarifario y mes, con el historial de cada código. Se puede cambiar un
  valor desde una fecha, agregar o desactivar un código e importar el tarifario desde un Excel (avisa de los códigos
  repetidos). Cada cambio pide confirmación y guarda una copia de respaldo; los valores anteriores no se borran.
• Historial: todas las liquidaciones guardadas, con filtros por especialidad, mes y estado. «Editar total» guarda el
  Total pagado; «Terminado» lo deja quieto y solo se reabre con la clave (se crea con «Clave…»). «Pendientes por
  facturar» muestra esa hoja del Excel y «Registro de cambios» lista quién cambió qué y cuándo.
• Modo claro / oscuro: botón al final del menú de la izquierda.
"""

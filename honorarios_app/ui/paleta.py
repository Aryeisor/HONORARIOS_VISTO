"""Colores de la ventana para el modo claro y el modo oscuro.

No usa tkinter: solo datos y una función de contraste, para poder probarlos sin pantalla.
Cada color se pide por nombre (``paleta["texto"]``), nunca como valor suelto en la ventana,
así cambiar de modo es cambiar de diccionario.
"""
from __future__ import annotations

MODO_CLARO = "claro"
MODO_OSCURO = "oscuro"
MODOS = (MODO_CLARO, MODO_OSCURO)

# Tema de ttkbootstrap que acompaña a cada modo (controles nativos: campos, listas, barras).
TEMA_CLARO = "flatly"
TEMA_OSCURO = "darkly"
TEMAS_OSCUROS = {"darkly", "superhero", "solar", "cyborg", "vapor"}

PALETAS: dict[str, dict[str, str]] = {
    MODO_CLARO: {
        "fondo": "#F3F6FA",
        "panel": "#FFFFFF",
        "tarjeta": "#E8F0F9",
        "borde": "#C9D6E4",
        "texto": "#14263A",
        "texto_suave": "#4A6178",
        "primario": "#1F5FA8",
        "primario_texto": "#FFFFFF",
        "primario_hover": "#2A72C3",
        "suave": "#DCE8F5",
        "suave_hover": "#C9DBEE",
        "suave_texto": "#14263A",
        "menu_fondo": "#E8EEF5",
        "menu_activo": "#CFE0F3",
        "modo_fondo": "#BBD0E8",
        "modo_hover": "#A8C2E0",
        "ok_fondo": "#E1F4EA",
        "ok_texto": "#17623D",
        "aviso_fondo": "#FFF2DC",
        "aviso_texto": "#7D4800",
        "error_fondo": "#FDE7E7",
        "error_texto": "#9B1C1C",
        "info_fondo": "#E4EEF9",
        "info_texto": "#1F4E7F",
        "bitacora_fondo": "#FFFFFF",
        "bitacora_texto": "#14263A",
        "ayuda_fondo": "#FFFFFF",
        "ayuda_texto": "#14263A",
        "tip_fondo": "#FFFDEB",
        "tip_texto": "#1F2D3D",
    },
    MODO_OSCURO: {
        "fondo": "#10161E",
        "panel": "#18212C",
        "tarjeta": "#1D2836",
        "borde": "#2B3947",
        "texto": "#E8EEF5",
        "texto_suave": "#9BACBF",
        "primario": "#5B9BE0",
        "primario_texto": "#0B1420",
        "primario_hover": "#7DB1EA",
        "suave": "#243346",
        "suave_hover": "#2E4259",
        "suave_texto": "#E8EEF5",
        "menu_fondo": "#141C26",
        "menu_activo": "#243346",
        "modo_fondo": "#2B3D52",
        "modo_hover": "#36506B",
        "ok_fondo": "#12301F",
        "ok_texto": "#6FD39F",
        "aviso_fondo": "#3A2A10",
        "aviso_texto": "#F0B35A",
        "error_fondo": "#3D1818",
        "error_texto": "#F28B8B",
        "info_fondo": "#1D2D41",
        "info_texto": "#9CC4F0",
        "bitacora_fondo": "#0D1319",
        "bitacora_texto": "#D6E2EF",
        "ayuda_fondo": "#18212C",
        "ayuda_texto": "#E8EEF5",
        "tip_fondo": "#2B3947",
        "tip_texto": "#E8EEF5",
    },
}

# Pares (texto, fondo) que se usan juntos en pantalla; deben leerse bien en los dos modos.
PARES_DE_LECTURA = (
    ("texto", "fondo"),
    ("texto", "panel"),
    ("texto", "tarjeta"),
    ("texto_suave", "fondo"),
    ("texto_suave", "panel"),
    ("primario_texto", "primario"),
    ("primario_texto", "primario_hover"),
    ("suave_texto", "suave"),
    ("suave_texto", "suave_hover"),
    ("texto", "menu_fondo"),
    ("texto", "menu_activo"),
    ("texto", "modo_fondo"),
    ("texto", "modo_hover"),
    ("ok_texto", "ok_fondo"),
    ("aviso_texto", "aviso_fondo"),
    ("error_texto", "error_fondo"),
    ("info_texto", "info_fondo"),
    ("bitacora_texto", "bitacora_fondo"),
    ("ayuda_texto", "ayuda_fondo"),
    ("tip_texto", "tip_fondo"),
)


def paleta(modo: str) -> dict[str, str]:
    """Colores del modo pedido; un modo desconocido cae en el claro."""
    return PALETAS.get(modo, PALETAS[MODO_CLARO])


def tema_de_modo(modo: str, tema_claro: str | None = None) -> str:
    """Nombre del tema de ttkbootstrap para el modo (el claro puede venir de settings.json)."""
    if modo == MODO_OSCURO:
        return TEMA_OSCURO
    if not tema_claro or tema_claro in TEMAS_OSCUROS:
        return TEMA_CLARO
    return tema_claro


def _luminancia(color: str) -> float:
    r, g, b = (int(color[i : i + 2], 16) / 255 for i in (1, 3, 5))

    def canal(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * canal(r) + 0.7152 * canal(g) + 0.0722 * canal(b)


def contraste(color_a: str, color_b: str) -> float:
    """Relación de contraste WCAG entre dos colores '#RRGGBB' (4.5 o más se lee bien)."""
    la, lb = _luminancia(color_a), _luminancia(color_b)
    claro, oscuro = max(la, lb), min(la, lb)
    return (claro + 0.05) / (oscuro + 0.05)

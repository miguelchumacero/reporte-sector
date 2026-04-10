---
name: Usar uv para gestión de paquetes
description: En este proyecto usar siempre uv con venv para evitar conflictos con Python de Windows Store
type: feedback
---

Usar siempre `uv` para crear el entorno virtual y gestionar paquetes. No usar `pip` directamente con el Python del Windows Store.

**Why:** El Python instalado via Windows Store tiene limitaciones de DLL que rompen paquetes como PyMuPDF. `uv` crea un venv con Python real que evita esos problemas.

**How to apply:** En este proyecto, todos los comandos de instalación deben usar `uv`:
- Crear venv: `uv venv`
- Instalar deps: `uv pip install -r requirements.txt`
- Correr scripts: `uv run python script.py` o activar el venv primero

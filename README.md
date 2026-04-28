# Landing PAT

Landing page interactiva para el dataset **Estado de Planes de Acondicionamiento Territorial (PAT)**.

## Qué incluye

- `index.html`: página estática lista para GitHub Pages.
- `data/pat_clean.csv`: CSV limpio con variables principales y campos derivados.
- `build_pat_landing.py`: script Python para regenerar la landing desde el `.xlsx` y el `.docx`.

## Cómo regenerarla

1. Instala dependencias:

```bash
python3 -m pip install -r requirements.txt
```

2. Ejecuta el generador:

```bash
python3 build_pat_landing.py
```

3. Abre `index.html` en el navegador o sírvelo con un servidor local si quieres probarlo:

```bash
python3 -m http.server 8000
```

## Cómo publicarla en GitHub Pages

1. Crea un repositorio nuevo en GitHub.
2. Sube esta carpeta completa al repositorio.
3. Asegúrate de que `index.html` quede en la raíz del repo o dentro de `/docs`.
4. En GitHub, ve a `Settings` > `Pages`.
5. En `Build and deployment`, elige:
   - `Deploy from a branch`
   - Branch: `main`
   - Folder: `/root` si `index.html` está en la raíz, o `/docs` si lo mueves ahí.
6. Guarda y espera la URL pública.

## Nota

Si prefieres una app con backend en Python, esta misma base se puede convertir después en Dash o Streamlit, pero para publicar rápido en GitHub Pages la versión estática es la opción más simple.

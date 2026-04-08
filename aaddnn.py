#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AADDNN - Arquitectura de Aprendizaje Desarrollo Dinámico Nuevo Neuronal
Crea un curso interactivo completo a partir de un documento (PDF, DOCX, TXT)
"""

import os
import sys
import json
import re
import subprocess
import shutil
import argparse
from pathlib import Path

# ========== DEPENDENCIAS OPCIONALES ==========
try:
    from docx import Document
except ImportError:
    Document = None
try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

# ========== CONFIGURACIÓN ==========
PLANTILLA_HTML = "templates/index_template.html"
PLANTILLA_JSON = "templates/estructura_template.json"  # opcional
ASSETS_DIR = "assets"

# ========== FUNCIONES DE CONVERSIÓN A TEXTO ==========
def convertir_a_txt(ruta_archivo):
    """Convierte PDF, DOCX o TXT a texto plano UTF-8."""
    ext = Path(ruta_archivo).suffix.lower()
    if ext == '.txt':
        with open(ruta_archivo, 'r', encoding='utf-8', errors='ignore') as f:
            return f.read()
    elif ext == '.pdf':
        if PyPDF2 is None:
            raise ImportError("Instala PyPDF2: pip install PyPDF2")
        texto = ""
        with open(ruta_archivo, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                texto += page.extract_text() + "\n"
        return texto
    elif ext in ['.docx', '.doc']:
        if Document is None:
            raise ImportError("Instala python-docx: pip install python-docx")
        doc = Document(ruta_archivo)
        return "\n".join([p.text for p in doc.paragraphs])
    else:
        raise ValueError(f"Formato no soportado: {ext}")

# ========== EXTRACCIÓN DE ESTRUCTURA (heurística) ==========
def detectar_capitulos(texto):
    """Divide el texto en capítulos usando patrones comunes."""
    # Patrones: "Capítulo 1", "1.", "I.", "PRIMERA PARTE", etc.
    lineas = texto.split('\n')
    capitulos = []
    actual = []
    patron_capitulo = re.compile(r'^(?:Capítulo|CHAPTER|Parte|PARTE|SECCIÓN)\s+(\d+|[IVXLCDM]+)', re.IGNORECASE)
    patron_numero = re.compile(r'^(\d+)\.\s+')
    for linea in lineas:
        if patron_capitulo.match(linea) or patron_numero.match(linea):
            if actual:
                capitulos.append("\n".join(actual))
                actual = []
        actual.append(linea)
    if actual:
        capitulos.append("\n".join(actual))
    # Si no se detectaron capítulos, usar todo el texto como un solo capítulo
    if len(capitulos) <= 1:
        capitulos = [texto]
    return capitulos

def extraer_subsecciones(texto_capitulo):
    """Divide un capítulo en subsecciones (temas) por párrafos o subtítulos."""
    # Dividir por doble salto de línea (párrafos)
    parrafos = re.split(r'\n\s*\n', texto_capitulo)
    # Filtrar párrafos muy cortos
    temas = [p.strip() for p in parrafos if len(p.strip()) > 100]
    if not temas:
        temas = [texto_capitulo[:500] + "..."]
    return temas

def generar_estructura(texto, nombre_curso):
    """Genera la jerarquía de 5 niveles a partir del texto."""
    capitulos = detectar_capitulos(texto)
    estructura = {
        "pnf": nombre_curso,
        "trayectos": [
            {
                "id": "principal",
                "titulo": nombre_curso,
                "nivel": "Aprendizaje Abierto",
                "duracion": "Variable",
                "semestres": [
                    {
                        "id": "sem1",
                        "titulo": "Semestre Único",
                        "filosofia": "Exploración del conocimiento",
                        "clases": []
                    }
                ]
            }
        ]
    }
    for idx, cap in enumerate(capitulos, start=1):
        clase_id = f"clase_{idx}"
        clase_titulo = f"Capítulo {idx}"
        # Tomar primera línea como título si es corta
        primeras_lineas = cap.split('\n')[:2]
        for linea in primeras_lineas:
            if len(linea) < 80 and linea.strip():
                clase_titulo = linea.strip()
                break
        clase = {
            "id": clase_id,
            "titulo": clase_titulo,
            "descripcion": cap[:200] + "...",
            "archivos": [],
            "temas": []
        }
        subsecciones = extraer_subsecciones(cap)
        for j, sub in enumerate(subsecciones, start=1):
            tema = {
                "id": f"{clase_id}_tema_{j}",
                "titulo": f"Tema {j}",
                "contenido": {
                    "texto": sub
                },
                "consideraciones": [],
                "consideraciones_extra": [],
                "citas": []
            }
            clase["temas"].append(tema)
        estructura["trayectos"][0]["semestres"][0]["clases"].append(clase)
    return estructura

# ========== GENERACIÓN DE ARCHIVOS ==========
def generar_index_html(titulo_curso, colores=None):
    """Copia la plantilla y reemplaza marcadores."""
    if not os.path.exists(PLANTILLA_HTML):
        # Crear plantilla por defecto si no existe
        shutil.copy(Path(__file__).parent / "templates/index_template.html", PLANTILLA_HTML)
    with open(PLANTILLA_HTML, 'r', encoding='utf-8') as f:
        contenido = f.read()
    # Reemplazar título
    contenido = contenido.replace("{{TITULO_CURSO}}", titulo_curso)
    # Reemplazar colores (si se proporcionan)
    if colores:
        contenido = contenido.replace("{{COLOR_PRIMARIO}}", colores.get("primario", "#0a0f1f"))
        contenido = contenido.replace("{{COLOR_SECUNDARIO}}", colores.get("secundario", "#00f3ff"))
        contenido = contenido.replace("{{COLOR_ACENTO}}", colores.get("acento", "#00ff9d"))
    return contenido

def generar_json(estructura, ruta_salida):
    with open(ruta_salida, 'w', encoding='utf-8') as f:
        json.dump(estructura, f, ensure_ascii=False, indent=2)

# ========== DESPLIEGUE GIT Y VERCEL ==========
def ejecutar_comando(comando, cwd=None):
    """Ejecuta un comando en la terminal y muestra salida."""
    print(f"Ejecutando: {comando}")
    subprocess.run(comando, shell=True, cwd=cwd, check=True)

def git_init_y_push(ruta_repo, repo_url, token=None):
    """Inicializa Git, conecta remoto y sube."""
    os.chdir(ruta_repo)
    if not os.path.exists(".git"):
        ejecutar_comando("git init")
    if token:
        repo_url = repo_url.replace("https://", f"https://{token}@")
    ejecutar_comando("git remote add origin " + repo_url)
    ejecutar_comando("git add .")
    ejecutar_comando('git commit -m "Primera versión generada por AADDNN"')
    ejecutar_comando("git branch -M main")
    ejecutar_comando("git push -u origin main --force")

def vercel_deploy(ruta_repo, vercel_token=None):
    """Despliega en Vercel (requiere Vercel CLI instalada y logueado)."""
    os.chdir(ruta_repo)
    if vercel_token:
        ejecutar_comando(f"vercel --token {vercel_token} --prod")
    else:
        ejecutar_comando("vercel --prod")

# ========== SCRIPT PRINCIPAL ==========
def main():
    parser = argparse.ArgumentParser(description="AADDNN - Crea un curso interactivo desde un documento")
    parser.add_argument("documento", help="Ruta al archivo (PDF, DOCX, TXT)")
    parser.add_argument("--nombre", "-n", required=True, help="Nombre del curso")
    parser.add_argument("--output", "-o", default="curso_generado", help="Carpeta de salida")
    parser.add_argument("--github", "-g", help="URL del repositorio GitHub (ej. https://github.com/usuario/repo.git)")
    parser.add_argument("--token", help="Token de acceso personal de GitHub (opcional, si se usa HTTPS)")
    parser.add_argument("--vercel-token", help="Token de Vercel (opcional, para despliegue automático)")
    parser.add_argument("--no-deploy", action="store_true", help="No desplegar en Vercel ni subir a GitHub")
    args = parser.parse_args()

    # 1. Convertir documento a texto
    print("📄 Leyendo documento...")
    texto = convertir_a_txt(args.documento)

    # 2. Generar estructura jerárquica
    print("🏗️ Extrayendo estructura...")
    estructura = generar_estructura(texto, args.nombre)

    # 3. Crear carpeta de salida
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    # 4. Generar index.html
    print("🎨 Generando interfaz...")
    html_content = generar_index_html(args.nombre)
    with open(output_dir / "index.html", 'w', encoding='utf-8') as f:
        f.write(html_content)

    # 5. Guardar estructura.json
    print("📦 Guardando estructura.json...")
    generar_json(estructura, output_dir / "estructura.json")

    # 6. Copiar assets (imágenes, audio, etc. si existen)
    if os.path.exists(ASSETS_DIR):
        shutil.copytree(ASSETS_DIR, output_dir / "assets", dirs_exist_ok=True)

    print(f"✅ Curso generado en {output_dir.absolute()}")

    # 7. Subir a GitHub y desplegar en Vercel
    if not args.no_deploy and args.github:
        print("🚀 Subiendo a GitHub...")
        git_init_y_push(output_dir, args.github, args.token)
        print("✅ Repositorio actualizado")
        if not args.no_deploy:
            print("🌐 Desplegando en Vercel...")
            vercel_deploy(output_dir, args.vercel_token)
            print("✅ Despliegue completado")
    else:
        print("⏭️ Despliegue omitido. Puedes hacerlo manualmente.")

if __name__ == "__main__":
    main()
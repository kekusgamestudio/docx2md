#!/usr/bin/env python3
"""
docx2md.py — Convierte archivos DOCX a Markdown.

Motor principal : pandoc      (fidelidad alta: tablas, headings, listas, links,
                               imágenes; requiere pandoc instalado en el sistema)
Motor fallback  : python-docx (sin dependencias binarias externas; soporta
                               párrafos, headings, listas, tablas y estilos
                               básicos de texto)

La selección del motor es automática por defecto: se usa pandoc si está
disponible en el PATH y se cae a python-docx en caso contrario. Puede forzarse
con --engine.

USO
---
  # Un solo archivo (el .md queda junto al .docx)
  python docx2md.py informe.docx

  # Un solo archivo con destino explícito
  python docx2md.py informe.docx -o resultado.md

  # Carpeta completa (convierte todos los .docx recursivamente,
  # preservando la estructura de subdirectorios)
  python docx2md.py ./documentos/ -o ./markdowns/

  # Forzar motor python-docx aunque pandoc esté disponible
  python docx2md.py informe.docx --engine docx

  # Extraer imágenes embebidas en un directorio <nombre>_media/ (solo pandoc)
  python docx2md.py informe.docx --extract-images

  # Modo silencioso: suprime mensajes informativos, solo muestra errores
  python docx2md.py ./docs/ -o ./out/ --quiet
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Optional


# ─────────────────────────────────────────────
# Utilidades comunes
# ─────────────────────────────────────────────

def log(msg: str, quiet: bool = False):
    """Imprime msg a stdout salvo que quiet sea True."""
    if not quiet:
        print(msg)


def pandoc_available() -> bool:
    """Retorna True si el binario pandoc se encuentra en el PATH del sistema."""
    return shutil.which("pandoc") is not None


# ─────────────────────────────────────────────
# Motor 1: pandoc
# ─────────────────────────────────────────────

def convert_with_pandoc(
    input_path: Path,
    output_path: Path,
    extract_images: bool = False,
) -> tuple[bool, str]:
    """
    Convierte un DOCX a MD usando pandoc.
    Retorna (éxito, mensaje_error).
    """
    cmd = [
        "pandoc",
        str(input_path),
        "-f", "docx",
        "-t", "gfm",           # GitHub Flavored Markdown: soporta tablas, tareas, etc.
        "--wrap=none",          # Evita que pandoc parta líneas largas arbitrariamente
        "-o", str(output_path),
    ]

    if extract_images:
        # Las imágenes se guardan en <stem>_media/ junto al .md generado
        media_dir = output_path.parent / (output_path.stem + "_media")
        media_dir.mkdir(parents=True, exist_ok=True)
        cmd += ["--extract-media", str(media_dir)]

    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=60,         # Previene bloqueos en documentos muy grandes
        )
        if result.returncode != 0:
            return False, result.stderr.strip()
        return True, ""
    except subprocess.TimeoutExpired:
        return False, "pandoc tardó demasiado (timeout 60s)"
    except Exception as e:
        return False, str(e)


# ─────────────────────────────────────────────
# Motor 2: python-docx (fallback)
# ─────────────────────────────────────────────

def _runs_to_md(paragraph) -> str:
    """
    Convierte los runs de un párrafo a Markdown inline.

    Un 'run' es una secuencia de caracteres con el mismo formato (negrita,
    cursiva, subrayado). Se procesan en orden y se concatenan.
    """
    parts = []
    for run in paragraph.runs:
        text = run.text
        if not text:
            continue
        # Negrita + cursiva combinadas deben envolverse juntas (***texto***)
        if run.bold and run.italic:
            text = f"***{text}***"
        elif run.bold:
            text = f"**{text}**"
        elif run.italic:
            text = f"*{text}*"
        if run.underline:
            # Markdown estándar no tiene subrayado; se usa la etiqueta HTML <u>
            text = f"<u>{text}</u>"
        parts.append(text)
    return "".join(parts)


def _heading_level(paragraph) -> int:
    """
    Extrae el nivel de heading (1–6) del estilo del párrafo.
    Retorna 0 si el párrafo no es un heading.
    """
    style = paragraph.style.name
    match = re.match(r"Heading (\d+)", style, re.IGNORECASE)
    if match:
        return int(match.group(1))
    return 0


def _table_to_md(table) -> str:
    """
    Convierte una tabla DOCX a Markdown GFM (pipe tables).

    La primera fila se trata como encabezado y se añade la línea separadora
    requerida por la especificación GFM (| --- | --- | ...).
    Los saltos de línea dentro de celdas se colapsan a un espacio.
    """
    rows = []
    for i, row in enumerate(table.rows):
        cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
        rows.append("| " + " | ".join(cells) + " |")
        if i == 0:
            # Separador obligatorio entre encabezado y cuerpo en GFM
            rows.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(rows)


def convert_with_docx(
    input_path: Path,
    output_path: Path,
) -> tuple[bool, str]:
    """
    Convierte un DOCX a MD usando python-docx.
    Retorna (éxito, mensaje_error).
    """
    try:
        from docx import Document
        from docx.oxml.ns import qn
    except ImportError:
        return False, "python-docx no está instalado. Ejecutá: pip install python-docx"

    try:
        doc = Document(str(input_path))
    except Exception as e:
        return False, f"No se pudo abrir el archivo: {e}"

    lines = []

    # Recorremos los elementos de primer nivel del body en orden de aparición.
    # Solo se procesan párrafos (<w:p>) y tablas (<w:tbl>); el resto se ignora.
    body = doc.element.body
    for child in body:
        # Extraer el nombre local del tag sin el namespace XML (p. ej. "{...}p" → "p")
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "p":
            from docx.text.paragraph import Paragraph
            para = Paragraph(child, doc)
            style = para.style.name

            level = _heading_level(para)
            text = _runs_to_md(para)

            if not text.strip():
                # Párrafo vacío → línea en blanco (separa bloques en el output)
                lines.append("")
                continue

            if level:
                # Heading: "#" * nivel seguido del texto
                lines.append(f"{'#' * level} {text.strip()}")
            elif style.lower().startswith("list bullet"):
                lines.append(f"- {text.strip()}")
            elif style.lower().startswith("list number"):
                # Todos los ítems usan "1." para simplificar; Markdown reordena
                lines.append(f"1. {text.strip()}")
            elif style.lower() in ("quote", "block text", "quotations"):
                lines.append(f"> {text.strip()}")
            elif style.lower() in ("code", "html preformatted", "source code"):
                lines.append(f"```\n{text.strip()}\n```")
            else:
                lines.append(text.strip())

        elif tag == "tbl":
            from docx.table import Table
            tbl = Table(child, doc)
            # Añadir líneas vacías antes y después para separar la tabla del texto
            lines.append("")
            lines.append(_table_to_md(tbl))
            lines.append("")

    # Normalizar: colapsar tres o más líneas en blanco consecutivas a dos
    md_text = "\n".join(lines)
    md_text = re.sub(r"\n{3,}", "\n\n", md_text).strip() + "\n"

    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(md_text, encoding="utf-8")
        return True, ""
    except Exception as e:
        return False, f"No se pudo escribir el archivo: {e}"


# ─────────────────────────────────────────────
# Lógica de conversión unificada
# ─────────────────────────────────────────────

def convert_file(
    input_path: Path,
    output_path: Path,
    engine: str,
    extract_images: bool,
    quiet: bool,
) -> bool:
    """
    Convierte un único archivo DOCX a MD.
    Retorna True si tuvo éxito.
    """
    log(f"  Convirtiendo: {input_path.name} → {output_path.name}", quiet)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    if engine == "pandoc":
        ok, err = convert_with_pandoc(input_path, output_path, extract_images)
        if not ok:
            log(f"  ⚠️  pandoc falló ({err}). Intentando con python-docx...", quiet)
            ok, err = convert_with_docx(input_path, output_path)

    elif engine == "docx":
        ok, err = convert_with_docx(input_path, output_path)

    else:
        ok, err = False, f"Motor desconocido: {engine}"

    if ok:
        size = output_path.stat().st_size
        log(f"  ✅ {output_path} ({size:,} bytes)", quiet)
    else:
        log(f"  ❌ Error: {err}", quiet=False)  # errores siempre visibles

    return ok


def resolve_output_path(input_path: Path, output_arg: Optional[Path]) -> Path:
    """
    Determina la ruta de salida del .md a partir del input y el argumento -o.

    Reglas:
    - Sin -o          → mismo directorio que el input, extensión .md
    - -o es directorio (existe o termina en / o \\) → directorio destino + nombre del input
    - -o es ruta explícita (p. ej. resultado.md) → se usa tal cual
    """
    if output_arg is None:
        return input_path.with_suffix(".md")

    # Detectar intención de directorio por trailing slash o por existencia real
    if output_arg.is_dir() or str(output_arg).endswith(("/", "\\")):
        return output_arg / input_path.with_suffix(".md").name

    if output_arg.exists() and output_arg.is_dir():
        return output_arg / input_path.with_suffix(".md").name

    # Ruta de archivo explícita (puede no existir aún)
    return output_arg


# ─────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Convierte archivos DOCX a Markdown.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument(
        "input",
        type=Path,
        help="Archivo .docx o carpeta con archivos .docx",
    )
    parser.add_argument(
        "-o", "--output",
        type=Path,
        default=None,
        help="Archivo .md de destino o carpeta de destino",
    )
    parser.add_argument(
        "--engine",
        choices=["pandoc", "docx", "auto"],
        default="auto",
        help="Motor de conversión: pandoc (default si disponible), docx (python-docx), auto",
    )
    parser.add_argument(
        "--extract-images",
        action="store_true",
        help="Extraer imágenes embebidas (solo con pandoc)",
    )
    parser.add_argument(
        "--quiet",
        action="store_true",
        help="Suprimir output informativo (solo errores)",
    )

    args = parser.parse_args()

    # Resolver motor: en modo "auto" se prefiere pandoc si está disponible
    engine = args.engine
    if engine == "auto":
        engine = "pandoc" if pandoc_available() else "docx"
        if not args.quiet:
            print(f"Motor seleccionado: {engine}")

    if engine == "pandoc" and not pandoc_available():
        print("❌ pandoc no está instalado. Instalalo desde https://pandoc.org o usá --engine docx")
        sys.exit(1)

    input_path: Path = args.input.resolve()

    # ── Modo carpeta ──────────────────────────────────────────────────────────
    if input_path.is_dir():
        docx_files = sorted(input_path.rglob("*.docx"))
        if not docx_files:
            print(f"No se encontraron archivos .docx en: {input_path}")
            sys.exit(0)

        log(f"\nEncontrados {len(docx_files)} archivo(s) .docx\n", args.quiet)

        ok_count = 0
        fail_count = 0

        for docx_path in docx_files:
            # Preservar la jerarquía de subdirectorios relativa al directorio input
            if args.output:
                relative = docx_path.relative_to(input_path)
                out = args.output / relative.with_suffix(".md")
            else:
                out = docx_path.with_suffix(".md")

            success = convert_file(docx_path, out, engine, args.extract_images, args.quiet)
            if success:
                ok_count += 1
            else:
                fail_count += 1

        print(f"\nResultado: {ok_count} convertidos, {fail_count} fallidos")
        sys.exit(0 if fail_count == 0 else 1)

    # ── Modo archivo único ────────────────────────────────────────────────────
    if not input_path.exists():
        print(f"❌ Archivo no encontrado: {input_path}")
        sys.exit(1)

    if input_path.suffix.lower() != ".docx":
        print(f"⚠️  El archivo no tiene extensión .docx: {input_path.name}")

    output_path = resolve_output_path(input_path, args.output)

    log(f"\nMotor: {engine}", args.quiet)
    success = convert_file(input_path, output_path, engine, args.extract_images, args.quiet)
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
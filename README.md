# docx2md

Convierte archivos DOCX a Markdown desde la línea de comandos.

Soporta dos motores de conversión:

| Motor | Requiere | Fidelidad |
|---|---|---|
| **pandoc** (predeterminado) | `pandoc` instalado en el sistema | Alta: tablas, headings, listas, links, imágenes |
| **python-docx** (fallback) | `pip install python-docx` | Básica: párrafos, headings, listas, tablas, estilos inline |

La selección es automática (`--engine auto`): se usa pandoc si está disponible en el `PATH`, y python-docx en caso contrario.

---

## Requisitos

- Python 3.10+
- Para el motor pandoc: [pandoc](https://pandoc.org/installing.html) instalado en el sistema
- Para el motor python-docx:
  ```
  pip install python-docx
  ```

---

## Instalación

No requiere instalación adicional. Basta con clonar o descargar el archivo:

```bash
git clone <repo>
cd markdown
```

---

## Uso

### Archivo único

```bash
# El .md se genera en el mismo directorio que el .docx
python docx2md.py informe.docx

# Especificar destino explícito
python docx2md.py informe.docx -o resultado.md

# Guardar en otro directorio (debe existir)
python docx2md.py informe.docx -o ./salida/
```

### Carpeta completa

Convierte todos los `.docx` encontrados de forma recursiva, preservando la estructura de subdirectorios:

```bash
python docx2md.py ./documentos/ -o ./markdowns/
```

### Opciones

| Opción | Descripción |
|---|---|
| `-o`, `--output` | Archivo `.md` de destino o carpeta de destino |
| `--engine {auto,pandoc,docx}` | Motor de conversión (por defecto: `auto`) |
| `--extract-images` | Extrae imágenes embebidas a `<nombre>_media/` (solo pandoc) |
| `--quiet` | Suprime mensajes informativos; solo muestra errores |

### Ejemplos adicionales

```bash
# Forzar motor python-docx aunque pandoc esté disponible
python docx2md.py informe.docx --engine docx

# Extraer imágenes embebidas junto al .md
python docx2md.py informe.docx --extract-images

# Conversión en lote silenciosa
python docx2md.py ./docs/ -o ./out/ --quiet
```

---

## Comportamiento del motor python-docx

Al no disponer de pandoc, se realiza una conversión elemento a elemento del cuerpo del documento:

- **Headings** (`Heading 1`–`6`) → `#` … `######`
- **Listas con viñetas** (`List Bullet`) → `- item`
- **Listas numeradas** (`List Number`) → `1. item`
- **Citas** (`Quote`, `Block Text`, `Quotations`) → `> texto`
- **Código** (`Code`, `HTML Preformatted`, `Source Code`) → bloque ` ``` `
- **Tablas** → pipe tables GFM
- **Negrita / cursiva / subrayado** dentro de párrafos

Las imágenes embebidas no se extraen con este motor.

---

## Código de salida

| Código | Significado |
|---|---|
| `0` | Todas las conversiones fueron exitosas |
| `1` | Una o más conversiones fallaron |

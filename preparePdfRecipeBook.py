
# ╔════════════════════════════════════════════════╗
# ║         Preparar PDF Libro de Recetas          ║
# ╚════════════════════════════════════════════════╝
# Este código sirve para preparar el libro de recetas para generar un único pdf para su impresión.

# Detalle: Genera un único PDF a partir de múltiples .docx en carpetas y subcarpetas (máximo 1 subnivel).
# Ordena los archivos en orden "natural" tipo Windows (números antes que letras) e ignora
# subcarpetas llamadas "0. Pendientes" en el subnivel.

# Notas:
# 1️⃣ Para ejecutar el código, hay que decirle dónde está el conjunto de carpetas, es decir "2. Tipología". Y decirle la ruta absoluta del nombre del libro.
# La llamada está en: if __name__ == "__main__":
# 2️⃣ NO BORRAR el docx de relleno "X. Hoja de relleno". NO HACE FALTA BORRAR carpetas de 0. Pendientes, 
# pero sí todo lo demás que contenga docx.
# 3️⃣ La contraportada, portadas etc (también de las secciones) es OBLIGATORIO que se llamen "0. Portada..."
# 4️⃣ Hay que imprimir siempre las hojas que se vallan rellenando, y esperando para que no queden 
# hojas en blanco entre medias, sino, esa también habría que imprimirla. Habrá que hacer las incorporaciones bastante a mano.

# ╔════════════════════════════════════════════╗
# ║         Ejemplo de funcionamiento          ║
# ╚════════════════════════════════════════════╝

### Ejemplo de estructura de carpetas y orden resultante
# Supongamos esta estructura:
# ```
# Recetas\
# │   1. Presentación.docx
# │   2. Introducción.docx
# │
# ├── 1. Aperitivos\
# │     Aperitivo1.docx
# │     Aperitivo2.docx
# │     ├── A. Fritos\
# │     │     Frito1.docx
# │     │     Frito2.docx
# │     └── 0. Pendientes\
# │           Pendiente1.docx
# │
# └── 2. Carnes\
#       Carne1.docx
#       ├── Cerdo\
#       │     Cerdo1.docx
#       └── Ternera\
#             Ternera1.docx
# ```

# **Orden de procesamiento en el PDF final:**
# 1. `Recetas\1. Presentación.docx`
# 2. `Recetas\2. Introducción.docx`
# 3. `Recetas\1. Aperitivos\Aperitivo1.docx`
# 4. `Recetas\1. Aperitivos\Aperitivo2.docx`
# 5. `Recetas\1. Aperitivos\A. Fritos\Frito1.docx`
# 6. `Recetas\1. Aperitivos\A. Fritos\Frito2.docx`
# *(Se omite `0. Pendientes`)*
# 7. `Recetas\2. Carnes\Carne1.docx`
# 8. `Recetas\2. Carnes\Cerdo\Cerdo1.docx`
# 9. `Recetas\2. Carnes\Ternera\Ternera1.docx`

# De esta forma, primero se añaden todos los `.docx` del raíz, luego cada carpeta principal en orden natural con sus `.docx` 
# y finalmente sus subcarpetas válidas.

###############
# Instalación #
###############
# pip install pypdf pywin32 docx2pdf

#############
# Librerías #
#############
import os
import re
import tempfile
import shutil
from contextlib import contextmanager
from pypdf import PdfWriter, PdfReader
import io
from typing import List, Tuple, Optional, Sequence


#############
# Funciones #
#############

# Orden natural tipo Windows
_num_re = re.compile(r'(\d+)')
def natsort_key(s: str):
    parts = _num_re.split(s)
    key = []
    for part in parts:
        if part.isdigit():
            key.append((0, int(part)))
        else:
            key.append((1, part.lower()))
    return key

# Abrir Word controladamente
@contextmanager
def word_app():
    word = None
    try:
        import win32com.client as win32
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        yield word
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass

# Conversión con Word
def convert_with_word(word, docx_path, pdf_path):
    doc = word.Documents.Open(os.path.abspath(docx_path))
    try:
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
    finally:
        doc.Close(False)

# Conversión DOCX a PDF
def convert_docx_to_pdf(docx_path, pdf_path, word=None):
    if word is not None:
        return convert_with_word(word, docx_path, pdf_path)
    try:
        from docx2pdf import convert as d2p_convert
        d2p_convert(os.path.abspath(docx_path), os.path.abspath(pdf_path))
    except Exception as e:
        raise RuntimeError(f"No se pudo convertir {docx_path} a PDF: {e}")

# Listado DOCX
def list_docx_sorted(folder):
    files = [
        f for f in os.listdir(folder)
        if f.lower().endswith(".docx")
        and f.lower() != "x. hoja de relleno.docx"   # ⬅️ excluir el filler
        and not f.startswith("~$")
        and os.path.isfile(os.path.join(folder, f))
    ]
    files.sort(key=natsort_key)
    return [os.path.join(folder, f) for f in files]

# Listado subcarpetas
def list_dirs_sorted(folder):
    dirs = [
        d for d in os.listdir(folder)
        if os.path.isdir(os.path.join(folder, d))
    ]
    dirs.sort(key=natsort_key)
    return [os.path.join(folder, d) for d in dirs]

# Recorrido en orden con control de portada
def collect_docx_in_order(root_dir, ignore_subfolders=("0. Pendientes",)):
    print(f"📂 Escaneando directorio raíz: {root_dir}")
    pdf_order = []

    # 1) DOCX del raíz primero (orden natural)
    root_docs = list_docx_sorted(root_dir)
    for docx in root_docs:
        print(f"   📄 (raíz) Añadiendo DOCX: {docx}")
        pdf_order.append(docx)

    # 2) Carpetas de primer nivel en orden natural
    top_dirs = list_dirs_sorted(root_dir)
    ignore_lc = {name.lower() for name in ignore_subfolders}

    for top in top_dirs:
        print(f"➡ Procesando carpeta de primer nivel: {top}")
        # 2.1) DOCX dentro de la carpeta de primer nivel
        for docx in list_docx_sorted(top):
            print(f"   📄 Añadiendo DOCX: {docx}")
            pdf_order.append(docx)
        # 2.2) Subcarpetas (un subnivel) en orden natural
        for sub in list_dirs_sorted(top):
            sub_name = os.path.basename(sub)
            if sub_name.lower() in ignore_lc:
                print(f"   ⏭ Ignorando subcarpeta: {sub}")
                continue
            print(f"   ➡ Procesando subcarpeta: {sub}")
            for docx in list_docx_sorted(sub):
                print(f"      📄 Añadiendo DOCX: {docx}")
                pdf_order.append(docx)
    return pdf_order

# Utilidad: detectar si el DOCX es una portada
def is_portada_docx(path: str) -> bool:
    base = os.path.basename(path).lower()
    return base.startswith("0. portada")

# Unir PDFs con alineación de portadas a página impar
# pdf_items: lista de tuplas (pdf_path, is_portada: bool)
# filler_pdf: ruta a PDF de "X. Hoja de relleno.docx" convertido (opcional)
# Si no hay filler_pdf, se insertará una página en blanco del mismo tamaño que la primera página del siguiente PDF.
def merge_pdfs_with_alignment(pdf_items: List[Tuple[str, bool]], output_pdf: str, filler_pdf: Optional[str] = None) -> None:
    writer = PdfWriter()
    total_pages = 0

    # Mantener el filler en memoria para evitar 'seek of closed file'
    filler_first_page = None
    filler_buf = None
    if filler_pdf and os.path.isfile(filler_pdf):
        with open(filler_pdf, "rb") as fh:
            filler_bytes = fh.read()
        filler_buf = io.BytesIO(filler_bytes)     # buffer permanece vivo
        filler_reader = PdfReader(filler_buf)
        filler_first_page = filler_reader.pages[0]

    def add_blank_like(path_like: str) -> None:
        with open(path_like, "rb") as fh:
            r = PdfReader(fh)
            w = r.pages[0].mediabox.width
            h = r.pages[0].mediabox.height
        writer.add_blank_page(width=w, height=h)

    for pdf_path, is_portada in pdf_items:
        if is_portada and (total_pages % 2 == 1):
            print(f"🧩 Insertando hoja de relleno antes de portada: {pdf_path}")
            if filler_first_page is not None:
                writer.add_page(filler_first_page)
            else:
                add_blank_like(pdf_path)
            total_pages += 1

        print(f"📑 Uniendo PDF: {pdf_path}")
        with open(pdf_path, "rb") as fh:
            reader = PdfReader(fh)
            for page in reader.pages:
                writer.add_page(page)
            total_pages += len(reader.pages)

    with open(output_pdf, "wb") as out:
        writer.write(out)
    print(f"✅ PDF final generado: {output_pdf} (páginas: {total_pages})")


###########
# Builder #
###########

def build_recipe_book(root_dir: str, output_pdf: str, ignore_subfolders=("0. Pendientes",)):
    if not os.path.isdir(root_dir):
        raise FileNotFoundError(f"No existe el directorio: {root_dir}")

    # Recoge DOCX en el orden establecido (incluye raíz, primer nivel y subnivel)
    docx_paths = collect_docx_in_order(root_dir, ignore_subfolders=ignore_subfolders)
    if not docx_paths:
        print("No se han encontrado .docx en la estructura.")
        return

    # Prepara filler (opcional)
    filler_docx = os.path.join(root_dir, "X. Hoja de relleno.docx")

    tmpdir = tempfile.mkdtemp(prefix="recetario_pdf_")
    converted_items = []  # (pdf_path, is_portada)
    failed = []

    try:
        # Convertir filler si existe
        filler_pdf = None
        if os.path.isfile(filler_docx):
            filler_pdf = os.path.join(tmpdir, "__filler__.pdf")
            try:
                # Intentar usar Word si está disponible
                try:
                    import win32com.client  # noqa
                    use_word_batch = True
                except Exception:
                    use_word_batch = False

                if use_word_batch:
                    with word_app() as word:
                        convert_docx_to_pdf(filler_docx, filler_pdf, word=word)
                else:
                    convert_docx_to_pdf(filler_docx, filler_pdf, word=None)
                print(f"🧩 Filler listo: {filler_pdf}")
            except Exception as e:
                print(f"⚠ No se pudo convertir el filler '{filler_docx}': {e} \
   Se usará página en blanco del tamaño de la portada cuando sea necesario.")
                filler_pdf = None

        # Convertir todos los DOCX a PDF temporales manteniendo etiqueta de portada
        try:
            import win32com.client  # noqa
            use_word_batch = True
        except Exception:
            use_word_batch = False

        if use_word_batch:
            with word_app() as word:
                for i, docx in enumerate(docx_paths, start=1):
                    base = os.path.splitext(os.path.basename(docx))[0]
                    out_pdf = os.path.join(tmpdir, f"{i:05d}__{base}.pdf")
                    try:
                        print(f"🔄 Convirtiendo con Word: {docx}")
                        convert_docx_to_pdf(docx, out_pdf, word=word)
                        converted_items.append((out_pdf, is_portada_docx(docx)))
                    except Exception as e:
                        failed.append((docx, str(e)))
        else:
            for i, docx in enumerate(docx_paths, start=1):
                base = os.path.splitext(os.path.basename(docx))[0]
                out_pdf = os.path.join(tmpdir, f"{i:05d}__{base}.pdf")
                try:
                    print(f"🔄 Convirtiendo con docx2pdf: {docx}")
                    convert_docx_to_pdf(docx, out_pdf, word=None)
                    converted_items.append((out_pdf, is_portada_docx(docx)))
                except Exception as e:
                    failed.append((docx, str(e)))

        if not converted_items:
            print("No se pudo convertir ningún documento.")
            return

        # Unir con regla: las portadas deben empezar en página impar
        merge_pdfs_with_alignment(converted_items, output_pdf, filler_pdf=filler_pdf)
        print(f"✅ Listo: {output_pdf}")
        if failed:
            print("Errores en:")
            for f, msg in failed:
                print(f" - {f}: {msg}")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

########
# Main #
########

def main(root_dir=None, output_pdf=None, ignore_subfolders=("0. Pendientes",)):
    if root_dir is None or output_pdf is None:
        print("Debes indicar ruta de recetas y PDF de salida.")
        return
    build_recipe_book(root_dir, output_pdf, ignore_subfolders=ignore_subfolders)

if __name__ == "__main__":
    main(r"D:\\Libro de recetas de PRUEBA", r"D:\\Libro de recetas de PRUEBA\\Libro_Recetas.pdf")
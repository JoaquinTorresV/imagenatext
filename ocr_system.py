# ocr_system.py
"""
Sistema de OCR con preservación extrema de layout y formato original.
Prioriza fidelidad sobre estética o corrección.
"""

import os
import sys
import re
from pathlib import Path
from typing import List, Tuple, Optional
import logging

try:
    import pytesseract
    from pdf2image.pdf2image import convert_from_path
    from PIL import Image
    from docx import Document
    from docx.shared import Pt
except ImportError as e:
    print(f"Error: Falta instalar dependencias. Ver requirements.txt")
    print(f"Detalle: {e}")
    sys.exit(1)

# Configuración de logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Configurar ruta directa a Tesseract si no esta en PATH
pytesseract.pytesseract.tesseract_cmd = r"C:\Users\joaqu\OneDrive\Desktop\tesseract-ocr\tesseract.exe"

# Configurar ruta directa a Poppler si no esta en PATH
POPPLER_PATH = r"C:\Users\joaqu\OneDrive\Desktop\poppler-25.12.0\Library\bin"


class OCRConfig:
    """Configuración optimizada para preservación de layout"""
    
    # PSM (Page Segmentation Mode) más adecuados para documentos estructurados:
    # 1 = Automatic page segmentation with OSD (Orientation and Script Detection)
    # 3 = Fully automatic page segmentation, but no OSD (DEFAULT)
    # 4 = Assume a single column of text of variable sizes
    # 6 = Assume a single uniform block of text
    # 11 = Sparse text. Find as much text as possible in no particular order
    PSM_MODE = 3  # Automático - mejor detección general
    
    # Configuración Tesseract para máxima precisión
    TESSERACT_CONFIG = (
        f'--psm {PSM_MODE} '
        f'--oem 3 '  # OCR Engine Mode 3 = Default
        f'-c preserve_interword_spaces=1 '  # CRÍTICO: preserva espacios entre palabras
    )
    # Idiomas soportados (requiere que estén instalados en Tesseract)
    LANGUAGES = {
        'es': 'spa',  # Español
        'en': 'eng',  # Inglés
        'multi': 'spa+eng',  # Multilenguaje
    }
    
    # Extensiones de archivo soportadas
    IMAGE_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.tiff', '.bmp'}
    PDF_EXTENSION = '.pdf'


class DocumentProcessor:
    """Procesador principal de documentos"""
    
    def __init__(self, language: str = 'es', output_dir: str = 'output', enable_postprocess: bool = True,
                 drop_tables: bool = True, drop_figures: bool = True):
        """
        Inicializa el procesador.
        
        Args:
            language: Código de idioma ('es', 'en', 'multi')
            output_dir: Directorio para archivos de salida
            enable_postprocess: Si True, ajusta saltos de linea y preserva tablas
            drop_tables: Si True, elimina lineas detectadas como tablas
            drop_figures: Si True, elimina bloques detectados como figuras/tablas
        """
        self.language = OCRConfig.LANGUAGES.get(language, 'spa')
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(exist_ok=True)
        self.enable_postprocess = enable_postprocess
        self.drop_tables = drop_tables
        self.drop_figures = drop_figures
        
        # Verificar que Tesseract está instalado
        self._verify_tesseract()
    
    def _verify_tesseract(self):
        """Verifica que Tesseract esté instalado y accesible"""
        try:
            version = pytesseract.get_tesseract_version()
            logger.info(f"Tesseract versión: {version}")
        except Exception as e:
            logger.error(f"Tesseract no encontrado. Instalar desde: https://github.com/tesseract-ocr/tesseract")
            raise RuntimeError(f"Tesseract no está instalado o no está en PATH: {e}")
    
    def process_file(self, file_path: str | Path) -> Tuple[str, str]:
        """
        Procesa un archivo (PDF o imagen).
        
        Args:
            file_path: Ruta al archivo
            
        Returns:
            Tupla (texto_extraído, ruta_archivo_salida)
        """
        file_path = Path(file_path)
        
        if not file_path.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {file_path}")
        
        logger.info(f"Procesando: {file_path.name}")
        
        # Determinar tipo de archivo y procesar
        if file_path.suffix.lower() == OCRConfig.PDF_EXTENSION:
            text = self._process_pdf(file_path)
        elif file_path.suffix.lower() in OCRConfig.IMAGE_EXTENSIONS:
            text = self._process_image(file_path)
        else:
            raise ValueError(f"Formato no soportado: {file_path.suffix}")
        
        # Postprocesar para limpiar saltos de linea sin romper tablas
        if self.enable_postprocess:
            text = self._postprocess_text(text)
        
        # SIEMPRE agregar bullets donde falten
        text = self._add_missing_bullets(text)

        # Exportar resultado a TXT y DOCX
        txt_path = self._export_text(text, file_path.stem)
        docx_path = self._export_docx(text, file_path.stem)
        
        logger.info(f"Procesamiento completado. Salidas: TXT={txt_path}, DOCX={docx_path}")
        return text, str(txt_path)
    
    def _process_pdf(self, pdf_path: Path) -> str:
        """
        Procesa un archivo PDF.
        Detecta si contiene texto real o está escaneado.
        
        Args:
            pdf_path: Ruta al PDF
            
        Returns:
            Texto extraído
        """
        logger.info("Analizando PDF...")
        
        try:
            # Intentar extraer texto directamente (PDF con texto real)
            import PyPDF2
            
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                text = ""
                for page in pdf_reader.pages:
                    text += page.extract_text() or ""
            
            # Si se extrajo texto significativo, no es escaneado
            if len(text.strip()) > 100:  # Umbral: al menos 100 caracteres
                logger.info("PDF contiene texto real. Extracción directa.")
                return text
            
        except Exception as e:
            logger.warning(f"No se pudo extraer texto directamente: {e}")
        
        # PDF escaneado o sin texto: convertir a imágenes y aplicar OCR
        logger.info("PDF escaneado detectado. Convirtiendo páginas a imágenes...")
        
        try:
            # Convertir PDF a imágenes (una por página)
            images = convert_from_path(
                pdf_path,
                dpi=300,  # Alta resolución para mejor OCR
                fmt='png',
                poppler_path=POPPLER_PATH
            )
            
            logger.info(f"Páginas convertidas: {len(images)}")
            
            # Aplicar OCR a cada página
            full_text = ""
            for i, image in enumerate(images, 1):
                logger.info(f"Procesando página {i}/{len(images)}...")
                page_text = self._ocr_image(image)
                full_text += page_text
                
                # Separador de páginas (opcional, puede comentarse)
                if i < len(images):
                    full_text += f"\n\n{'='*60}\nPÁGINA {i+1}\n{'='*60}\n\n"
            
            return full_text
            
        except Exception as e:
            raise RuntimeError(f"Error procesando PDF: {e}")
    
    def _process_image(self, image_path: Path) -> str:
        """
        Procesa una imagen.
        
        Args:
            image_path: Ruta a la imagen
            
        Returns:
            Texto extraído
        """
        try:
            image = Image.open(image_path)
            return self._ocr_image(image)
        except Exception as e:
            raise RuntimeError(f"Error procesando imagen: {e}")
    
    def _ocr_image(self, image: Image.Image) -> str:
        """
        Aplica OCR a una imagen PIL.
        Preservación EXTREMA de layout.
        
        Args:
            image: Objeto PIL.Image
            
        Returns:
            Texto extraído
        """
        try:
            # Preprocesamiento MÍNIMO (solo si es absolutamente necesario)
            # Convertir a escala de grises puede mejorar precisión
            # pero NO cambiar el contenido
            if image.mode != 'L':
                image = image.convert('L')
            
            # OCR con configuración de preservación máxima
            text = pytesseract.image_to_string(
                image,
                lang=self.language,
                config=OCRConfig.TESSERACT_CONFIG
            )
            
            return text
            
        except Exception as e:
            logger.error(f"Error en OCR: {e}")
            return ""

    def _is_title_line(self, line: str) -> bool:
        """Detecta títulos/secciones (7.4.3, Table 8, etc.)"""
        stripped = line.strip()
        
        # Números de sección (7.4.3, 7.4.4.1, etc.) - SOLO al inicio
        if re.match(r"^\d+\.\d+(\.\d+)?(\.\d+)?\s+\w+", stripped):
            return True
        
        # Números de sección solos (sin texto después)
        if re.match(r"^\d+\.\d+(\.\d+)?(\.\d+)?$", stripped):
            return True
        
        # Palabras TODO en mayúsculas (encabezados como "ENCRYPTION", "GENERAL")
        # Debe ser TODO mayúsculas, al menos 3 letras
        if re.match(r"^[A-Z][A-Z\s]{2,}$", stripped) and len(stripped) < 80 and len(stripped) > 3:
            return True
        
        # "Table X", "Figure X", "EXAMPLE X" al inicio de línea
        if re.match(r"^(Table|Figure|EXAMPLE)\s+\d+", stripped, re.I):
            return True
        
        return False

    def _is_equation_line(self, line: str) -> bool:
        """Detecta ecuaciones/fórmulas matemáticas"""
        stripped = line.strip()
        # Línea que empieza con paréntesis/símbolos matemáticos
        if re.match(r"^[\(©cx\d].*[=+\-*/)©]", stripped):
            return True
        # Contiene muchos símbolos matemáticos
        math_symbols = stripped.count("=") + stripped.count("(") + stripped.count(")")
        if math_symbols >= 3:
            return True
        # Superíndices/exponentes visibles
        if "²" in stripped or "³" in stripped or "⁴" in stripped or "⁻" in stripped:
            return True
        return False

    def _is_table_line(self, line: str) -> bool:
        """Detecta líneas de tabla - MUY ESPECÍFICO"""
        stripped = line.strip()
        if not stripped:
            return False
        
        # 1. Líneas que son SOLO separadores
        if re.fullmatch(r"[-_=+|]+", stripped):
            return True
        
        # 2. Tablas con pipes (múltiples)
        if "|" in line and line.count("|") >= 2:
            return True
        
        # 3. Líneas con 3+ columnas claras (múltiples grupos de 6+ espacios)
        # Y que no empiecen con NOTE o EXAMPLE
        if not stripped.startswith(("NOTE", "EXAMPLE")):
            space_groups = re.findall(r"  {6,}", line)
            if len(space_groups) >= 2:
                return True
        
        return False

    def _is_note_block(self, line: str) -> bool:
        """Detecta encabezados de NOTE/EXAMPLE - solo líneas cortas que son encabezados"""
        stripped = line.strip()
        
        # Solo detectar si es ÚNICAMENTE "NOTE" o "NOTE 1" (encabezados muy cortos)
        # No detectar líneas completas de texto que empiezan con NOTE
        if re.match(r"^NOTE\s*\d*$", stripped):
            return True
        if re.match(r"^EXAMPLE\s*\d*$", stripped):
            return True
        
        return False

    def _is_caption_line(self, line: str) -> bool:
        """Detecta captions de tabla/figura por nombre y numero."""
        stripped = line.strip()
        return re.match(r"^(Table|Tabla|Figure|Fig\.)\s+\d+", stripped, re.I) is not None

    def _is_page_separator(self, line: str) -> bool:
        """Detecta separadores de pagina generados por el OCR."""
        stripped = line.strip()
        if not stripped:
            return False
        if re.fullmatch(r"=+", stripped):
            return True
        if stripped.startswith("PÁGINA") or stripped.startswith("PAGINA") or stripped.startswith("PAGE"):
            return True
        return False

    def _find_table_figure_blocks(self, lines: list[str]) -> set[int]:
        """Encuentra bloques de tablas/figuras para eliminarlos completos."""
        skip_indices: set[int] = set()
        max_expand = 20

        for idx, line in enumerate(lines):
            if not self._is_caption_line(line):
                continue

            # Expandir hacia arriba y abajo hasta linea vacia o separador
            start = idx
            end = idx

            up = idx - 1
            up_count = 0
            while up >= 0 and up_count < max_expand:
                prev = lines[up].rstrip()
                if not prev.strip() or self._is_page_separator(prev):
                    break
                if self._is_title_line(prev) or self._is_note_block(prev):
                    break
                if re.match(r"^[-*•]\s+", prev.strip()):
                    break
                start = up
                up -= 1
                up_count += 1

            down = idx + 1
            down_count = 0
            while down < len(lines) and down_count < max_expand:
                nxt = lines[down].rstrip()
                if not nxt.strip() or self._is_page_separator(nxt):
                    break
                if self._is_title_line(nxt) or self._is_note_block(nxt):
                    break
                if re.match(r"^[-*•]\s+", nxt.strip()):
                    break
                end = down
                down += 1
                down_count += 1

            for j in range(start, end + 1):
                if lines[j].strip():
                    skip_indices.add(j)

        return skip_indices

    def _should_merge(self, current: str, next_line: str) -> bool:
        """Determina si dos líneas deben unirse - MODO ULTRA AGRESIVO"""
        if not current or not next_line:
            return False
        
        current_stripped = current.strip()
        next_stripped = next_line.strip()
        
        # NO MERGEAR SOLO EN ESTOS CASOS ESPECÍFICOS:
        
        # 1. Nuevo bullet/lista (*, -, •)
        if re.match(r"^[-*•]\s+\w", next_stripped):
            return False
        
        # 2. Nueva sección numerada (1), a), etc.)
        if re.match(r"^(\d+|[a-z])[\).]\s+\w", next_stripped):
            return False
        
        # 3. next_line es claramente un título (numero de sección como "7.6.1 General")
        if self._is_title_line(next_line):
            return False
        
        # 4. El current es una tabla/ecuación (preservar intacto)
        if self._is_table_line(current) or self._is_equation_line(current):
            return False
        
        # 5. Línea vacía entre párrafos (ya se maneja en otro lugar, pero por seguridad)
        if len(next_stripped) == 0:
            return False
        
        # EN TODO LO DEMÁS: SIEMPRE MERGEAR
        # Esto incluye:
        # - Líneas que terminan con punto y siguientes empiezan con mayúscula
        # - Líneas cortas que continúan el párrafo
        # - Cualquier texto normal
        return True

    def _postprocess_text(self, text: str) -> str:
        """Postprocesa el texto OCR para mejorar legibilidad"""
        lines = text.splitlines()
        skip_indices: set[int] = set()
        if self.drop_tables or self.drop_figures:
            skip_indices = self._find_table_figure_blocks(lines)
        output: list[str] = []
        i = 0

        while i < len(lines):
            line = lines[i].rstrip()

            if i in skip_indices:
                i += 1
                continue

            # Preservar líneas vacías moderadamente
            if not line.strip():
                if output and output[-1] != "":
                    output.append("")
                i += 1
                continue

            # Tablas: eliminar si se solicita
            if self._is_table_line(line):
                if self.drop_tables:
                    i += 1
                    continue
                output.append(line)
                i += 1
                continue

            # Nunca tocar títulos, ecuaciones, NOTEs
            if (self._is_title_line(line) or self._is_equation_line(line) or self._is_note_block(line)):
                output.append(line)
                i += 1
                continue

            # Intentar mergear líneas pequeñas
            merged = line
            merge_count = 0
            max_merges = 50  # MUY agresivo: permite unir párrafos completos sin límite práctico
            
            while i + 1 < len(lines) and merge_count < max_merges:
                next_line = lines[i + 1].rstrip()

                # Detener solo en líneas vacías
                if not next_line.strip():
                    break
                    
                # Detener en tablas, títulos, ecuaciones, NOTEs
                if (self._is_table_line(next_line) or self._is_title_line(next_line) or 
                    self._is_equation_line(next_line) or self._is_note_block(next_line)):
                    break
                    
                if self._is_table_line(merged):
                    break
                
                # Usar SOLO _should_merge para decidir - sin verificaciones adicionales
                if not self._should_merge(merged, next_line):
                    break

                # Mergear inteligentemente
                if merged.endswith("-") and len(merged) > 2 and not merged.endswith("--"):
                    # Hyphenation: eliminar el guion
                    merged = merged[:-1] + next_line.lstrip()
                else:
                    merged = merged + " " + next_line.lstrip()
                
                i += 1
                merge_count += 1

            output.append(merged)
            i += 1

        # Aplanar parrafos: unir cualquier salto residual dentro del mismo parrafo
        output = self._flatten_paragraphs(output)

        # Eliminar líneas vacías al final
        while output and output[-1] == "":
            output.pop()

        # Limpieza final: no más de 1 línea vacía seguida
        result = []
        empty_count = 0
        for line in output:
            if line == "":
                empty_count += 1
                if empty_count <= 1:  # Máximo 1 línea vacía
                    result.append(line)
            else:
                empty_count = 0
                result.append(line)

        return "\n".join(result)

    def _flatten_paragraphs(self, lines: list[str]) -> list[str]:
        """Une lineas dentro de un parrafo, respetando titulos, listas y tablas."""
        flattened: list[str] = []
        buffer = ""

        def flush_buffer() -> None:
            nonlocal buffer
            if buffer:
                flattened.append(buffer)
                buffer = ""

        for line in lines:
            stripped = line.strip()

            if not stripped:
                flush_buffer()
                if not flattened or flattened[-1] != "":
                    flattened.append("")
                continue

            # Lineas estructurales que deben quedar separadas
            is_bullet = re.match(r"^[-*•]\s+", stripped) is not None
            is_section = re.match(r"^(\d+|[a-z])[\).]\s+\w", stripped) is not None
            is_title = self._is_title_line(line)
            is_table = self._is_table_line(line)
            is_equation = self._is_equation_line(line)

            starts_note = stripped.startswith("NOTE") or stripped.startswith("EXAMPLE")

            if is_table and self.drop_tables:
                flush_buffer()
                continue

            if is_bullet or is_section or is_title or is_table or is_equation:
                flush_buffer()
                flattened.append(line)
                continue

            if starts_note:
                flush_buffer()
                buffer = line
                continue

            # Linea normal: unir al buffer
            if buffer:
                if buffer.endswith("-") and len(buffer) > 2 and not buffer.endswith("--"):
                    buffer = buffer[:-1] + stripped
                else:
                    buffer = buffer + " " + stripped
            else:
                buffer = line

        flush_buffer()
        return flattened
    
    def _add_missing_bullets(self, text: str) -> str:
        """
        Detecta y agrega bullets faltantes en listas.
        
        Args:
            text: Texto a procesar
            
        Returns:
            Texto con bullets agregados donde sea necesario
        """
        lines = text.splitlines()
        output: list[str] = []
        
        for i, line in enumerate(lines):
            stripped = line.strip()
            
            # Pasar líneas vacías y líneas que ya tienen bullets
            if not stripped or stripped.startswith(('-', '*', '•')):
                output.append(line)
                continue
            
            # Detectar líneas que podrían ser items de lista
            # Casos:
            # - "1 item" o "1) item" -> convertir a bullet
            # - "a) item" o "a. item" -> convertir a bullet
            if re.match(r"^(\d+[\).]\s+|[a-z][\).]\s+)", stripped):
                output.append(f"• {stripped}")
            # Línea que empieza con número pero sin puntuación (menos común)
            elif re.match(r"^(\d+)\s+[a-z]", stripped) and not self._is_title_line(stripped):
                output.append(f"• {stripped}")
            else:
                output.append(line)
        
        return "\n".join(output)
    
    def _export_text(self, text: str, base_name: str) -> Path:
        """
        Exporta el texto a archivo TXT.
        
        Args:
            text: Texto a exportar
            base_name: Nombre base del archivo
            
        Returns:
            Ruta al archivo creado
        """
        output_path = self.output_dir / f"{base_name}_ocr.txt"
        
        try:
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(text)
            
            logger.info(f"Texto exportado a: {output_path}")
            return output_path
            
        except Exception as e:
            raise RuntimeError(f"Error exportando texto: {e}")

    def _export_docx(self, text: str, base_name: str) -> Path:
        """
        Exporta el texto a archivo DOCX eliminando líneas vacías.
        Limita a máximo 100 páginas.
        
        Args:
            text: Texto a exportar
            base_name: Nombre base del archivo
            
        Returns:
            Ruta al archivo creado
        """
        output_path = self.output_dir / f"{base_name}_ocr.docx"
        
        try:
            doc = Document()
            
            # Configurar márgenes
            sections = doc.sections
            for section in sections:
                section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = \
                    section.left_margin.__class__(914400)  # 1 pulgada
            
            # FILTRAR: Solo líneas con contenido, MAX 100 páginas
            lines = text.split('\n')
            char_count = 0
            MAX_CHARS = 40000
            is_truncated = False
            
            for line in lines:
                if char_count > MAX_CHARS:
                    is_truncated = True
                    break
                
                # SOLO SI LA LÍNEA TIENE CONTENIDO
                if line.strip():
                    para = doc.add_paragraph(line)
                    
                    # Configurar fuente
                    for run in para.runs:
                        run.font.name = 'Calibri'
                        run.font.size = Pt(11)
                    
                    char_count += len(line) + 1
            
            if is_truncated:
                para = doc.add_paragraph("\n[DOCUMENTO TRUNCADO - Ver archivo TXT para contenido completo]")
                for run in para.runs:
                    run.font.bold = True
            
            doc.save(output_path)
            file_size_kb = output_path.stat().st_size / 1024
            logger.info(f"✓ DOCX: {output_path} ({file_size_kb:.1f} KB)")
            if is_truncated:
                logger.info(f"  ⚠ Limitado a 100 páginas. TXT contiene todo.")
            return output_path
            
        except Exception as e:
            raise RuntimeError(f"Error exportando DOCX: {e}")


class AdvancedProcessor(DocumentProcessor):
    """Procesador con opciones avanzadas de preprocesamiento"""
    
    def __init__(self, language: str = 'es', output_dir: str = 'output', 
                 enable_preprocessing: bool = False):
        """
        Args:
            enable_preprocessing: Si True, aplica preprocesamiento a imágenes
        """
        super().__init__(language, output_dir)
        self.enable_preprocessing = enable_preprocessing
    
    def _ocr_image(self, image: Image.Image) -> str:
        """Override con preprocesamiento opcional"""
        
        if self.enable_preprocessing:
            image = self._preprocess_image(image)
        
        return super()._ocr_image(image)
    
    def _preprocess_image(self, image: Image.Image) -> Image.Image:
        """
        Preprocesamiento CONSERVADOR para mejorar OCR en imágenes de baja calidad.
        SOLO usar si la imagen original tiene problemas evidentes.
        
        Args:
            image: Imagen PIL
            
        Returns:
            Imagen preprocesada
        """
        try:
            import cv2
            import numpy as np
        except ImportError as e:
            raise RuntimeError(
                "Preprocesamiento requiere instalar opencv-python y numpy. "
                "Si no necesitas preprocesar, usa DocumentProcessor."
            ) from e

        # Convertir PIL a OpenCV
        img_array = np.array(image)
        
        # Escala de grises
        if len(img_array.shape) == 3:
            gray = cv2.cvtColor(img_array, cv2.COLOR_RGB2GRAY)
        else:
            gray = img_array
        
        # Opcional: Binarizacion adaptativa (solo para imagenes muy borrosas)
        # Desactivar si degrada la calidad
        # binary = cv2.adaptiveThreshold(
        #     gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, 
        #     cv2.THRESH_BINARY, 11, 2
        # )
        
        # Opcional: Reduccion de ruido (MINIMO)
        # denoised = cv2.fastNlMeansDenoising(gray, None, 10, 7, 21)
        
        # Convertir de vuelta a PIL
        return Image.fromarray(gray)


def main():
    """Función principal con ejemplos de uso"""
    
    print("="*70)
    print("SISTEMA DE OCR CON PRESERVACIÓN DE LAYOUT")
    print("="*70)
    
    # Ejemplo 1: Procesar un PDF
    processor = DocumentProcessor(language='es', output_dir='output')
    
    # Reemplazar con tu archivo
    test_file = "File 05.pdf"  # o "imagen.png"
    
    if not os.path.exists(test_file):
        print(f"\nArchivo de ejemplo '{test_file}' no encontrado.")
        print("Creando archivo de ejemplo...")
        
        # Crear un directorio de ejemplo
        os.makedirs("ejemplos", exist_ok=True)
        print("\nColoca tus archivos PDF o imágenes en la carpeta 'ejemplos/'")
        print("Luego modifica la variable 'test_file' en main()")
        return
    
    try:
        text, output_path = processor.process_file(test_file)
        
        print(f"\n✓ Procesamiento exitoso")
        print(f"✓ Archivo de salida: {output_path}")
        print(f"✓ Caracteres extraídos: {len(text)}")
        
        # Mostrar preview
        print("\n" + "="*70)
        print("PREVIEW (primeros 500 caracteres):")
        print("="*70)
        print(text[:500])
        
    except Exception as e:
        logger.error(f"Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
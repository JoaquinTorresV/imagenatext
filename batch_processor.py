# batch_processor.py
"""
Procesador por lotes para múltiples archivos
"""

from pathlib import Path
from typing import List
import logging
from ocr_system import DocumentProcessor, AdvancedProcessor

logger = logging.getLogger(__name__)


class BatchProcessor:
    """Procesa múltiples archivos en lote"""
    
    def __init__(self, processor: DocumentProcessor):
        self.processor = processor
    
    def process_directory(self, input_dir: str, pattern: str = "*") -> List[str]:
        """
        Procesa todos los archivos en un directorio.
        
        Args:
            input_dir: Directorio de entrada
            pattern: Patrón de archivos (ej: "*.pdf", "*.png")
            
        Returns:
            Lista de rutas de archivos de salida
        """
        input_path = Path(input_dir)
        
        if not input_path.exists():
            raise FileNotFoundError(f"Directorio no encontrado: {input_dir}")
        
        # Buscar archivos
        files = list(input_path.glob(pattern))
        
        if not files:
            logger.warning(f"No se encontraron archivos con patrón '{pattern}' en {input_dir}")
            return []
        
        logger.info(f"Archivos encontrados: {len(files)}")
        
        output_files = []
        errors = []
        
        for i, file in enumerate(files, 1):
            try:
                logger.info(f"\n[{i}/{len(files)}] Procesando: {file.name}")
                _, output_path = self.processor.process_file(str(file))
                output_files.append(output_path)
                
            except Exception as e:
                logger.error(f"Error en {file.name}: {e}")
                errors.append((file.name, str(e)))
        
        # Resumen
        print("\n" + "="*70)
        print("RESUMEN DE PROCESAMIENTO POR LOTES")
        print("="*70)
        print(f"Archivos procesados exitosamente: {len(output_files)}/{len(files)}")
        
        if errors:
            print(f"\nErrores ({len(errors)}):")
            for filename, error in errors:
                print(f"  - {filename}: {error}")
        
        return output_files


def main():
    """Ejemplo de uso del procesador por lotes"""
    
    # Configurar procesador
    processor = DocumentProcessor(language='es', output_dir='output_batch')
    batch = BatchProcessor(processor)
    
    # Procesar todos los PDFs en una carpeta
    try:
        output_files = batch.process_directory('ejemplos', pattern='*.pdf')
        
        # También procesar imágenes
        output_files += batch.process_directory('ejemplos', pattern='*.png')
        output_files += batch.process_directory('ejemplos', pattern='*.jpg')
        
        print(f"\nArchivos generados: {len(output_files)}")
        
    except Exception as e:
        logger.error(f"Error: {e}")


if __name__ == "__main__":
    main()
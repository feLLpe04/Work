import pandas as pd
import shutil
import os
import zipfile
import tempfile
from xml.etree import ElementTree as ET

def replace_text_in_docx_robust(template_path, output_path, replacements):
    """Reemplaza texto en un documento Word usando un método más robusto"""
    try:
        # Crear directorio temporal
        with tempfile.TemporaryDirectory() as temp_dir:
            # Extraer el archivo ZIP a un directorio temporal
            with zipfile.ZipFile(template_path, 'r') as zip_ref:
                zip_ref.extractall(temp_dir)
            
            # Leer y modificar el document.xml
            doc_xml_path = os.path.join(temp_dir, 'word', 'document.xml')
            
            with open(doc_xml_path, 'r', encoding='utf-8') as f:
                xml_content = f.read()
            
            # Reemplazar los placeholders
            for placeholder, replacement in replacements.items():
                xml_content = xml_content.replace(placeholder, str(replacement))
            
            # Escribir el XML modificado
            with open(doc_xml_path, 'w', encoding='utf-8') as f:
                f.write(xml_content)
            
            # Crear el nuevo archivo ZIP
            with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                for root, dirs, files in os.walk(temp_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        arc_path = os.path.relpath(file_path, temp_dir)
                        zip_out.write(file_path, arc_path)
            
        return True
        
    except Exception as e:
        print(f"Error al procesar {output_path}: {e}")
        return False

def generate_letters():
    """Genera las cartas personalizadas para todos los meses"""
    
    # Lista de archivos Excel por mes
    excel_files = [
        '0124.xlsx',  # Enero
        '0224.xlsx',  # Febrero
        '0324.xlsx',  # Marzo
        '0424.xlsx',  # Abril
        '0524.xlsx',  # Mayo
        '0624.xlsx'   # Junio
    ]
    
    # Leer todos los Excel y combinarlos
    print("Leyendo archivos Excel de todos los meses...")
    all_dataframes = []
    
    for excel_file in excel_files:
        if os.path.exists(excel_file):
            print(f"  - Procesando: {excel_file}")
            df_month = pd.read_excel(excel_file)
            all_dataframes.append(df_month)
        else:
            print(f"  ⚠️  Archivo no encontrado: {excel_file}")
    
    if not all_dataframes:
        print("Error: No se encontraron archivos Excel para procesar")
        return
    
    # Combinar todos los DataFrames
    df = pd.concat(all_dataframes, ignore_index=True)
    print(f"Total de registros combinados: {len(df)}")
    
    # Archivo template
    template_file = 'Hoja_membrete_PromoCali_(carta)_CARTAS PARA COMBINAR.docx'
    
    # Carpeta de salida
    output_folder = 'WORD_OUT'
    
    # Verificar que el template existe
    if not os.path.exists(template_file):
        print(f"Error: No se encontró el archivo template: {template_file}")
        return
    
    # Crear carpeta de salida si no existe
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
        print(f"Carpeta de salida creada: {output_folder}")
    else:
        print(f"Usando carpeta de salida existente: {output_folder}")
    
    # Verificar duplicados
    duplicates = df['NOMBRE WORD'].duplicated()
    print(f"Duplicados encontrados: {duplicates.sum()}")
    
    # Generar TODAS las cartas del semestre
    print(f"Generando TODAS las cartas del semestre (Enero-Junio): {len(df)} registros...")
    
    success_count = 0
    used_filenames = {}  # Diccionario para rastrear nombres usados
    
    for i in range(len(df)):
        row = df.iloc[i]
        
        # Obtener información del mes
        month_info = f"Mes {row['MES']}/{row['AÑO']}" if 'MES' in row and 'AÑO' in row else "Mes desconocido"
        
        # Crear el nombre del archivo de salida con manejo de duplicados
        base_filename = f"{row['NOMBRE WORD']}.docx"
        output_filename = base_filename
        
        # Si el nombre ya existe, agregar sufijo
        if base_filename in used_filenames:
            counter = used_filenames[base_filename] + 1
            name_without_ext = row['NOMBRE WORD']
            output_filename = f"{name_without_ext}_{counter}.docx"
            used_filenames[base_filename] = counter
        else:
            used_filenames[base_filename] = 0
        
        # Ruta completa del archivo de salida
        output_path = os.path.join(output_folder, output_filename)
        
        # Mapear los campos
        replacements = {
            '«FECHA_DE_ENVÍO»': str(row['FECHA DE ENVÍO']),
            '«CONSECUTIVO»': str(row['CONSECUTIVO']),
            '«DIRECCION»': str(row['DIRECCIÓN']),
            '«TIPO_FACT»': str(row['TIPO DE FACTURACIÓN']),
            '«POLIZA»': str(row['CONTRATO']),
            '«TOTAL_CARTERA»': str(row['TOTAL CARTERA']),
            '«MORA»': str(row['INTERESES']),
            '«EDAD_MAX»': str(row['EDAD']),
            '«FECHA_MAX»': str(row['FECHA_MAX'])
        }
        
        # Mostrar progreso cada 100 cartas
        if (i + 1) % 100 == 0 or i < 10:
            print(f"Generando carta {i+1}/{len(df)}: {output_filename}")
            print(f"  Datos: {row['NOMBRE']} - {row['DIRECCIÓN']} ({month_info})")
            if output_filename != base_filename:
                print(f"  ⚠️  Duplicado renombrado: {base_filename} → {output_filename}")
        elif (i + 1) % 10 == 0:
            print(f"Progreso: {i+1}/{len(df)} cartas procesadas...")
        
        # Generar la carta
        if replace_text_in_docx_robust(template_file, output_path, replacements):
            if (i + 1) % 100 == 0 or i < 10:
                print(f"✓ Carta generada: {output_filename}")
            success_count += 1
        else:
            print(f"✗ Error generando: {output_filename}")
    
    print(f"\n¡Proceso completado! Se generaron {success_count}/{len(df)} cartas exitosamente.")
    print(f"Archivos generados en: {os.path.join(os.getcwd(), output_folder)}")
    
    # Mostrar resumen de duplicados
    duplicate_count = sum(1 for count in used_filenames.values() if count > 0)
    if duplicate_count > 0:
        print(f"\n📋 RESUMEN DE DUPLICADOS:")
        print(f"   - {duplicate_count} nombres duplicados fueron renombrados con sufijos _2, _3, etc.")
        print(f"   - Total de archivos únicos generados: {len(used_filenames)}")
    else:
        print(f"\n✅ No se encontraron duplicados - todos los nombres son únicos.")

if __name__ == "__main__":
    generate_letters()

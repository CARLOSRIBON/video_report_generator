#!/usr/bin/env python3
"""
Script para generar reporte de videos MP4 desde Oracle Cloud Infrastructure (OCI)
Genera un archivo Excel con nombre, URL y fecha de creación de los videos.
Las fechas se convierten de UTC a America/Bogota timezone.
"""

import os
import sys
import argparse
from datetime import datetime, timedelta
import logging

import oci
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import pytz

# Configurar logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# Timezone de Bogotá
BOGOTA_TZ = pytz.timezone('America/Bogota')
UTC_TZ = pytz.UTC


def get_user_input(prompt, default_value=None):
    """
    Obtener input del usuario con valor por defecto
    """
    if default_value:
        user_input = input(f"{prompt} [{default_value}]: ").strip()
        return user_input if user_input else default_value
    else:
        while True:
            user_input = input(f"{prompt}: ").strip()
            if user_input:
                return user_input
            print("Este campo es requerido. Por favor ingrese un valor.")


def parse_arguments():
    """
    Parsear argumentos de línea de comandos (modo no interactivo)
    """
    parser = argparse.ArgumentParser(
        description='Generar reporte Excel de videos MP4 desde OCI bucket',
        add_help=True
    )
    
    parser.add_argument(
        '--profile',
        type=str,
        default=None,
        help='Nombre del perfil OCI a usar (default: DEFAULT)'
    )
    
    parser.add_argument(
        '--bucket',
        type=str,
        default=None,
        help='Nombre del bucket OCI (default: cameras)'
    )
    
    parser.add_argument(
        '--date',
        type=str,
        default=None,
        help='Fecha para el reporte en formato YYYY-MM-DD (ej: 2025-09-29)'
    )
    
    parser.add_argument(
        '--output',
        type=str,
        default=None,
        help='Nombre del archivo Excel de salida (default: video_report_YYYY-MM-DD.xlsx)'
    )
    
    parser.add_argument(
        '--region',
        type=str,
        default=None,
        help='Región de OCI (default: sa-bogota-1)'
    )
    
    parser.add_argument(
        '--interactive',
        action='store_true',
        help='Forzar modo interactivo'
    )
    
    return parser.parse_args()


def get_configuration_interactive():
    """
    Obtener configuración de manera interactiva
    """
    print("\n" + "=" * 80)
    print("GENERADOR DE REPORTE DE VIDEOS MP4 DESDE OCI")
    print("=" * 80 + "\n")
    
    print("Por favor ingrese los siguientes datos:")
    print("(Presione Enter para usar el valor por defecto mostrado entre corchetes)\n")
    
    profile = get_user_input("Perfil OCI", "DEFAULT")
    bucket = get_user_input("Nombre del bucket", "cameras")
    region = get_user_input("Región OCI", "sa-bogota-1")
    
    # Validar fecha
    while True:
        date_str = get_user_input("Fecha del reporte (YYYY-MM-DD, ej: 2025-09-29)")
        try:
            datetime.strptime(date_str, '%Y-%m-%d')
            break
        except ValueError:
            print("❌ Formato de fecha inválido. Use YYYY-MM-DD (ejemplo: 2025-09-29)")
    
    output = get_user_input("Nombre del archivo de salida", f"video_report_{date_str}.xlsx")
    
    print("\n" + "=" * 80 + "\n")
    
    return {
        'profile': profile,
        'bucket': bucket,
        'date': date_str,
        'output': output,
        'region': region
    }


def create_oci_client(profile_name, region):
    """
    Crear cliente de OCI Object Storage usando perfil de configuración
    """
    try:
        config = oci.config.from_file(profile_name=profile_name)
        config['region'] = region
        
        object_storage = oci.object_storage.ObjectStorageClient(config)
        logging.info(f"Cliente OCI creado exitosamente usando perfil: {profile_name}")
        
        return object_storage, config
    except Exception as e:
        logging.error(f"Error al crear cliente OCI: {str(e)}")
        sys.exit(1)


def get_namespace(object_storage):
    """
    Obtener el namespace de OCI
    """
    try:
        namespace = object_storage.get_namespace().data
        logging.info(f"Namespace obtenido: {namespace}")
        return namespace
    except Exception as e:
        logging.error(f"Error al obtener namespace: {str(e)}")
        sys.exit(1)


def parse_date_range(date_str):
    """
    Parsear fecha y crear rango de tiempo en timezone de Bogotá
    El rango va desde las 5:00 AM del día dado hasta las 4:59:59 AM del día siguiente
    """
    try:
        # Parsear la fecha ingresada
        date_obj = datetime.strptime(date_str, '%Y-%m-%d')
        
        # Crear fecha y hora de inicio: día especificado a las 5:00 AM Bogotá
        start_time_bogota = BOGOTA_TZ.localize(
            datetime(date_obj.year, date_obj.month, date_obj.day, 5, 0, 0)
        )
        
        # Crear fecha y hora de fin: día siguiente a las 4:59:59 AM Bogotá
        end_time_bogota = start_time_bogota + timedelta(days=1, seconds=-1)
        
        # Convertir a UTC para comparar con timestamps del bucket
        start_time_utc = start_time_bogota.astimezone(UTC_TZ)
        end_time_utc = end_time_bogota.astimezone(UTC_TZ)
        
        logging.info(f"Rango de búsqueda (Bogotá): {start_time_bogota} hasta {end_time_bogota}")
        logging.info(f"Rango de búsqueda (UTC): {start_time_utc} hasta {end_time_utc}")
        
        return start_time_utc, end_time_utc
    except ValueError:
        logging.error(f"Formato de fecha inválido: {date_str}. Use YYYY-MM-DD")
        sys.exit(1)


def list_mp4_videos(object_storage, namespace, bucket_name, start_time_utc, end_time_utc):
    """
    Listar todos los videos MP4 en el bucket dentro del rango de fechas especificado
    """
    videos = []
    next_start_with = None
    total_objects = 0
    
    logging.info(f"Buscando videos MP4 en bucket: {bucket_name}")
    
    while True:
        try:
            # Listar objetos con timeCreated
            response = object_storage.list_objects(
                namespace,
                bucket_name,
                start=next_start_with,
                limit=1000,
                fields="name,timeCreated"
            )
            
            if response.data.objects:
                total_objects += len(response.data.objects)
                
                # Filtrar videos MP4 dentro del rango de fechas
                for obj in response.data.objects:
                    # Verificar que sea archivo MP4
                    if not obj.name.lower().endswith('.mp4'):
                        continue
                    
                    # Obtener timestamp de creación
                    if hasattr(obj, 'time_created') and obj.time_created:
                        # El timestamp viene en UTC
                        file_time_utc = obj.time_created
                        
                        # Hacer timezone-aware si no lo es
                        if file_time_utc.tzinfo is None:
                            file_time_utc = UTC_TZ.localize(file_time_utc)
                        
                        # Verificar si está dentro del rango
                        if start_time_utc <= file_time_utc <= end_time_utc:
                            videos.append(obj)
                
                logging.info(f"Procesados {total_objects} objetos, encontrados {len(videos)} videos MP4 en rango")
            
            # Obtener siguiente página
            next_start_with = response.data.next_start_with
            
            if not next_start_with:
                break
                
        except Exception as e:
            logging.error(f"Error al listar objetos del bucket: {str(e)}")
            break
    
    logging.info(f"Total de videos MP4 encontrados en rango de fechas: {len(videos)}")
    return videos


def convert_utc_to_bogota(utc_datetime):
    """
    Convertir datetime UTC a timezone de Bogotá
    """
    if utc_datetime.tzinfo is None:
        utc_datetime = UTC_TZ.localize(utc_datetime)
    
    bogota_time = utc_datetime.astimezone(BOGOTA_TZ)
    return bogota_time


def generate_download_url(namespace, bucket_name, object_name, region):
    """
    Generar URL de descarga para el objeto
    """
    base_url = f'https://{namespace}.objectstorage.{region}.oci.customer-oci.com'
    download_url = f'{base_url}/n/{namespace}/b/{bucket_name}/o/{object_name}'
    return download_url


def create_excel_report(videos, namespace, bucket_name, region, output_file, date_str):
    """
    Crear archivo Excel con el reporte de videos
    """
    try:
        # Crear workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Videos MP4"
        
        # Configurar encabezados
        headers = ['Nombre del Archivo', 'URL de Descarga', 'Fecha de Creación (Bogotá)']
        ws.append(headers)
        
        # Estilo para encabezados
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Agregar datos de videos
        for video in videos:
            filename = video.name
            download_url = generate_download_url(namespace, bucket_name, filename, region)
            
            # Convertir fecha a timezone de Bogotá
            file_time_utc = video.time_created
            if file_time_utc.tzinfo is None:
                file_time_utc = UTC_TZ.localize(file_time_utc)
            
            file_time_bogota = convert_utc_to_bogota(file_time_utc)
            formatted_time = file_time_bogota.strftime('%Y-%m-%d %H:%M:%S')
            
            ws.append([filename, download_url, formatted_time])
        
        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 50
        ws.column_dimensions['B'].width = 80
        ws.column_dimensions['C'].width = 25
        
        # Guardar archivo
        wb.save(output_file)
        logging.info(f"Reporte Excel generado exitosamente: {output_file}")
        logging.info(f"Total de videos en reporte: {len(videos)}")
        
    except Exception as e:
        logging.error(f"Error al crear archivo Excel: {str(e)}")
        sys.exit(1)


def main():
    """
    Función principal
    """
    # Parsear argumentos de línea de comandos
    args = parse_arguments()
    
    # Determinar si usar modo interactivo
    # Modo interactivo si: --interactive está presente O ningún argumento fue proporcionado
    use_interactive = args.interactive or (
        args.profile is None and 
        args.bucket is None and 
        args.date is None and 
        args.region is None
    )
    
    # Obtener configuración
    if use_interactive:
        config_data = get_configuration_interactive()
    else:
        # Usar valores de argumentos con defaults
        config_data = {
            'profile': args.profile or 'DEFAULT',
            'bucket': args.bucket or 'cameras',
            'date': args.date,
            'output': args.output,
            'region': args.region or 'sa-bogota-1'
        }
        
        # Validar que la fecha esté presente en modo no interactivo
        if not config_data['date']:
            print("❌ Error: El parámetro --date es requerido en modo no interactivo")
            print("Usa --help para ver opciones o ejecuta sin argumentos para modo interactivo")
            sys.exit(1)
    
    logging.info("=" * 80)
    logging.info("Generador de Reporte de Videos MP4 desde OCI")
    logging.info("=" * 80)
    logging.info(f"Perfil OCI: {config_data['profile']}")
    logging.info(f"Bucket: {config_data['bucket']}")
    logging.info(f"Fecha: {config_data['date']}")
    logging.info(f"Región: {config_data['region']}")
    
    # Crear cliente OCI
    object_storage, oci_config = create_oci_client(config_data['profile'], config_data['region'])
    
    # Obtener namespace
    namespace = get_namespace(object_storage)
    
    # Parsear rango de fechas
    start_time_utc, end_time_utc = parse_date_range(config_data['date'])
    
    # Listar videos MP4
    videos = list_mp4_videos(
        object_storage,
        namespace,
        config_data['bucket'],
        start_time_utc,
        end_time_utc
    )
    
    if not videos:
        logging.warning("No se encontraron videos MP4 en el rango de fechas especificado")
        print("\n⚠️  No se encontraron videos MP4 en el rango de fechas especificado")
        sys.exit(0)
    
    # Determinar nombre del archivo de salida
    if config_data['output']:
        output_file = config_data['output']
    else:
        output_file = f"video_report_{config_data['date']}.xlsx"
    
    # Generar reporte Excel
    create_excel_report(
        videos,
        namespace,
        config_data['bucket'],
        config_data['region'],
        output_file,
        config_data['date']
    )
    
    logging.info("=" * 80)
    logging.info("Proceso completado exitosamente")
    logging.info("=" * 80)
    
    print(f"\n✅ Reporte generado exitosamente: {output_file}")
    print(f"📊 Total de videos encontrados: {len(videos)}\n")


if __name__ == "__main__":
    main()

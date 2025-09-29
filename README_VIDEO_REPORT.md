# Generador de Reportes de Videos MP4 desde OCI

Este script genera reportes en Excel de videos MP4 almacenados en Oracle Cloud Infrastructure (OCI) Object Storage.

## Características

- **Modo interactivo**: Si no proporcionas argumentos, el script te pedirá los datos
- Busca archivos MP4 en un bucket de OCI
- Filtra por rango de fechas (5:00 AM a 4:59 AM del día siguiente, hora de Bogotá)
- Convierte timestamps de UTC a timezone America/Bogota
- Genera archivo Excel con:
  - Nombre del archivo
  - URL de descarga
  - Fecha de creación en timezone de Bogotá

## Requisitos Previos

1. **Python 3.7 o superior**

2. **Configuración de OCI CLI**
   - Debes tener configurado el archivo `~/.oci/config` con tus credenciales
   - Puedes configurarlo ejecutando: `oci setup config`
   - Más información: https://docs.oracle.com/en-us/iaas/Content/API/Concepts/sdkconfig.htm

3. **Permisos en OCI**
   - Lectura de objetos en el bucket especificado
   - Acceso al namespace

## Instalación

```bash
# Instalar dependencias
pip install -r requirements_report.txt

# O instalar manualmente
pip install oci openpyxl pytz
```

## Uso

### 🎯 Modo Interactivo (Recomendado)

Simplemente ejecuta el script sin argumentos y responde las preguntas:

```bash
python video_report_generator.py
```

El script te pedirá:
1. **Perfil OCI** (presiona Enter para usar "DEFAULT")
2. **Nombre del bucket** (presiona Enter para usar "cameras")
3. **Región OCI** (presiona Enter para usar "sa-bogota-1")
4. **Fecha del reporte** (formato YYYY-MM-DD, ejemplo: 2025-09-29)
5. **Nombre del archivo de salida** (presiona Enter para usar nombre automático)

Ejemplo de sesión interactiva:
```
================================================================================
GENERADOR DE REPORTE DE VIDEOS MP4 DESDE OCI
================================================================================

Por favor ingrese los siguientes datos:
(Presione Enter para usar el valor por defecto mostrado entre corchetes)

Perfil OCI [DEFAULT]: 
Nombre del bucket [cameras]: 
Región OCI [sa-bogota-1]: 
Fecha del reporte (YYYY-MM-DD, ej: 2025-09-29): 2025-09-29
Nombre del archivo de salida [video_report_2025-09-29.xlsx]: 

================================================================================
```

### 💻 Modo de Línea de Comandos

También puedes usar argumentos de línea de comandos:

#### Sintaxis Básica

```bash
python video_report_generator.py --date YYYY-MM-DD
```

### Ejemplos de Uso

1. **Uso básico** (usa perfil DEFAULT, bucket cameras y región sa-bogota-1):
```bash
python video_report_generator.py --date 2025-09-29
```

2. **Especificar perfil de OCI**:
```bash
python video_report_generator.py --profile PRODUCCION --date 2025-09-29
```

3. **Especificar bucket diferente**:
```bash
python video_report_generator.py --bucket my-videos --date 2025-09-29
```

4. **Especificar nombre del archivo de salida**:
```bash
python video_report_generator.py --date 2025-09-29 --output reporte_cameras.xlsx
```

5. **Especificar región de OCI diferente**:
```bash
python video_report_generator.py --date 2025-09-29 --region us-ashburn-1
```

6. **Uso completo con todas las opciones**:
```bash
python video_report_generator.py \
    --profile PRODUCCION \
    --bucket cameras \
    --date 2025-09-29 \
    --output videos_29sep.xlsx \
    --region sa-bogota-1
```

7. **Forzar modo interactivo**:
```bash
python video_report_generator.py --interactive
```

## Parámetros

| Parámetro | Requerido | Default | Descripción |
|-----------|-----------|---------|-------------|
| `--date` | Sí* | - | Fecha para el reporte (formato: YYYY-MM-DD) |
| `--profile` | No | DEFAULT | Nombre del perfil OCI en ~/.oci/config |
| `--bucket` | No | cameras | Nombre del bucket de OCI |
| `--region` | No | sa-bogota-1 | Región de OCI |
| `--output` | No | video_report_YYYY-MM-DD.xlsx | Nombre del archivo Excel de salida |
| `--interactive` | No | - | Forzar modo interactivo |

*Solo requerido en modo de línea de comandos. En modo interactivo se solicitará.

## Modos de Operación

### Modo Interactivo
Se activa automáticamente cuando:
- Ejecutas el script sin ningún argumento
- Usas la bandera `--interactive`

### Modo de Línea de Comandos
Se activa cuando proporcionas al menos un argumento (excepto `--interactive`)

## Funcionamiento del Rango de Fechas

El script busca videos creados desde las **5:00 AM del día especificado** hasta las **4:59 AM del día siguiente** (hora de Bogotá).

**Ejemplo**: Si ejecutas `--date 2025-09-29`, buscará videos creados entre:
- **Inicio**: 2025-09-29 05:00:00 (Bogotá) = 2025-09-29 10:00:00 (UTC)
- **Fin**: 2025-09-30 04:59:59 (Bogotá) = 2025-09-30 09:59:59 (UTC)

Esto permite capturar todos los videos de un "día laboral" considerando el turno nocturno.

## Formato del Archivo Excel

El archivo Excel generado contiene las siguientes columnas:

1. **Nombre del Archivo**: Nombre completo del archivo MP4 en el bucket (incluye ruta)
2. **URL de Descarga**: URL completa para descargar el video
3. **Fecha de Creación (Bogotá)**: Timestamp de creación convertido a timezone America/Bogota

## Estructura del Archivo de Configuración OCI

Tu archivo `~/.oci/config` debe tener este formato:

```ini
[DEFAULT]
user=ocid1.user.oc1..aaaaaaaa...
fingerprint=aa:bb:cc:dd:ee:ff...
tenancy=ocid1.tenancy.oc1..aaaaaaaa...
region=us-ashburn-1
key_file=~/.oci/oci_api_key.pem

[PRODUCCION]
user=ocid1.user.oc1..bbbbbbbb...
fingerprint=11:22:33:44:55:66...
tenancy=ocid1.tenancy.oc1..bbbbbbbb...
region=us-phoenix-1
key_file=~/.oci/prod_api_key.pem
```

## Solución de Problemas

### Error: "Profile not found"
- Verifica que el perfil especificado existe en `~/.oci/config`
- Usa `--profile DEFAULT` si es tu primer perfil

### Error: "Bucket not found"
- Verifica que el nombre del bucket es correcto
- Verifica que tienes permisos de lectura en el bucket

### Error: "Invalid date format"
- Usa el formato YYYY-MM-DD (ejemplo: 2025-09-29)
- No uses separadores como slashes (/)

### No se encuentran videos
- Verifica que el rango de fechas es correcto
- Recuerda que busca desde las 5 AM del día especificado
- Verifica que existen archivos .mp4 (no .MP4 en mayúsculas)

## Notas Importantes

1. **Timezone**: El script siempre convierte las fechas de UTC (como están almacenadas en OCI) a America/Bogota
2. **Formato de archivos**: Solo busca archivos con extensión `.mp4` (minúsculas)
3. **Paginación**: El script maneja automáticamente buckets con miles de archivos
4. **URLs de descarga**: Las URLs generadas son públicas solo si el bucket tiene acceso público configurado

## Ejemplos de Salida

### Modo Interactivo
```
================================================================================
GENERADOR DE REPORTE DE VIDEOS MP4 DESDE OCI
================================================================================

Por favor ingrese los siguientes datos:
(Presione Enter para usar el valor por defecto mostrado entre corchetes)

Perfil OCI [DEFAULT]: 
Nombre del bucket [cameras]: 
Región OCI [sa-bogota-1]: 
Fecha del reporte (YYYY-MM-DD, ej: 2025-09-29): 2025-09-29
Nombre del archivo de salida [video_report_2025-09-29.xlsx]: 

================================================================================

2025-09-29 10:30:00 - INFO - ================================================================================
2025-09-29 10:30:00 - INFO - Generador de Reporte de Videos MP4 desde OCI
2025-09-29 10:30:00 - INFO - ================================================================================
2025-09-29 10:30:00 - INFO - Perfil OCI: DEFAULT
2025-09-29 10:30:00 - INFO - Bucket: cameras
2025-09-29 10:30:00 - INFO - Fecha: 2025-09-29
2025-09-29 10:30:00 - INFO - Región: sa-bogota-1
2025-09-29 10:30:01 - INFO - Cliente OCI creado exitosamente usando perfil: DEFAULT
2025-09-29 10:30:01 - INFO - Namespace obtenido: mycompany
2025-09-29 10:30:01 - INFO - Rango de búsqueda (Bogotá): 2025-09-29 05:00:00 hasta 2025-09-30 04:59:59
2025-09-29 10:30:01 - INFO - Rango de búsqueda (UTC): 2025-09-29 10:00:00 hasta 2025-09-30 09:59:59
2025-09-29 10:30:01 - INFO - Buscando videos MP4 en bucket: cameras
2025-09-29 10:30:03 - INFO - Procesados 1000 objetos, encontrados 45 videos MP4 en rango
2025-09-29 10:30:05 - INFO - Total de videos MP4 encontrados en rango de fechas: 45
2025-09-29 10:30:05 - INFO - Reporte Excel generado exitosamente: video_report_2025-09-29.xlsx
2025-09-29 10:30:05 - INFO - Total de videos en reporte: 45
2025-09-29 10:30:05 - INFO - ================================================================================
2025-09-29 10:30:05 - INFO - Proceso completado exitosamente
2025-09-29 10:30:05 - INFO - ================================================================================

✅ Reporte generado exitosamente: video_report_2025-09-29.xlsx
📊 Total de videos encontrados: 45
```

### Modo de Línea de Comandos
```bash
$ python video_report_generator.py --date 2025-09-29

2025-09-29 10:30:00 - INFO - ================================================================================
2025-09-29 10:30:00 - INFO - Generador de Reporte de Videos MP4 desde OCI
2025-09-29 10:30:00 - INFO - ================================================================================
2025-09-29 10:30:00 - INFO - Perfil OCI: DEFAULT
2025-09-29 10:30:00 - INFO - Bucket: cameras
2025-09-29 10:30:00 - INFO - Fecha: 2025-09-29
2025-09-29 10:30:00 - INFO - Región: sa-bogota-1
...
✅ Reporte generado exitosamente: video_report_2025-09-29.xlsx
📊 Total de videos encontrados: 45
```

## Soporte

Para problemas o preguntas sobre este script, contacta al equipo de desarrollo.

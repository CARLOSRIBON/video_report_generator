#!/usr/bin/env python3
"""
Script de ejemplo para demostrar el uso del generador de reportes
Este es solo un ejemplo ilustrativo
"""

print("""
═══════════════════════════════════════════════════════════════════════════════
           EJEMPLO DE USO DEL GENERADOR DE REPORTES DE VIDEOS MP4
═══════════════════════════════════════════════════════════════════════════════

📋 MODO INTERACTIVO (Recomendado para uso manual)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Ejecuta:
    python video_report_generator.py

El script te pedirá:
    ✓ Perfil OCI [DEFAULT]: ⏎
    ✓ Nombre del bucket [cameras]: ⏎
    ✓ Región OCI [sa-bogota-1]: ⏎
    ✓ Fecha del reporte (YYYY-MM-DD): 2025-09-29 ⏎
    ✓ Nombre del archivo de salida [video_report_2025-09-29.xlsx]: ⏎


💻 MODO LÍNEA DE COMANDOS (Ideal para scripts y automatización)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Ejemplos:

1. Uso básico (con defaults):
    python video_report_generator.py --date 2025-09-29

2. Personalizado completo:
    python video_report_generator.py \\
        --profile PRODUCCION \\
        --bucket cameras \\
        --region sa-bogota-1 \\
        --date 2025-09-29 \\
        --output reporte_camaras_septiembre.xlsx

3. Usando bucket y perfil específico:
    python video_report_generator.py \\
        --profile QA \\
        --bucket cameras-qa \\
        --date 2025-09-28


📊 RESULTADO ESPERADO - ARCHIVO EXCEL
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Archivo: video_report_2025-09-29.xlsx

┌───────────────────────────────────────────────────────────────────────────────┐
│ Nombre del Archivo          │ URL de Descarga              │ Fecha de Creación│
├─────────────────────────────┼──────────────────────────────┼──────────────────┤
│ C12/video_001.mp4           │ https://...objectstorage...  │ 2025-09-29 05:30 │
│ C12/video_002.mp4           │ https://...objectstorage...  │ 2025-09-29 07:15 │
│ C15/video_003.mp4           │ https://...objectstorage...  │ 2025-09-29 09:45 │
│ C15/video_004.mp4           │ https://...objectstorage...  │ 2025-09-29 12:20 │
│ ...                         │ ...                          │ ...              │
└─────────────────────────────┴──────────────────────────────┴──────────────────┘

Características del Excel:
    ✓ Encabezados con fondo azul y texto blanco
    ✓ Columnas auto-ajustadas para lectura fácil
    ✓ URLs clickeables para descarga directa
    ✓ Fechas en formato legible (Timezone: America/Bogota)


⏰ RANGO DE FECHAS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Si especificas --date 2025-09-29, el reporte incluirá videos creados entre:
    🕐 Inicio: 2025-09-29 05:00:00 (Bogotá) = 10:00:00 UTC
    🕐 Fin:    2025-09-30 04:59:59 (Bogotá) = 09:59:59 UTC

Esto captura el "día laboral" completo incluyendo el turno nocturno.


🔧 CONFIGURACIÓN REQUERIDA
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Antes de ejecutar, asegúrate de tener:

1. Archivo de configuración OCI: ~/.oci/config
2. Credenciales válidas en el perfil especificado
3. Permisos de lectura en el bucket

Ejemplo de ~/.oci/config:

    [DEFAULT]
    user=ocid1.user.oc1..aaaaaa...
    fingerprint=aa:bb:cc:dd:ee:ff...
    tenancy=ocid1.tenancy.oc1..aaaaaa...
    region=sa-bogota-1
    key_file=~/.oci/oci_api_key.pem


📦 INSTALACIÓN DE DEPENDENCIAS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    pip install -r requirements_report.txt

    O manualmente:
    pip install oci openpyxl pytz


💡 TIPS Y TRUCOS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

• Usa modo interactivo cuando ejecutes manualmente
• Usa modo línea de comandos para automatización con cron/scripts
• Puedes crear alias en bash:
    alias reporte-videos='python /path/to/video_report_generator.py'
• Para reportes semanales, puedes usar un loop:
    for i in {22..28}; do
        python video_report_generator.py --date 2025-09-$i
    done

═══════════════════════════════════════════════════════════════════════════════
""")

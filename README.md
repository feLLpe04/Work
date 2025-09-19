# 📄 Generador de Cartas Personalizadas - PromoCali

## 📋 Descripción del Proyecto

Este proyecto automatiza la generación de cartas personalizadas para clientes de PromoCali SA ESP, procesando datos de Excel y generando documentos Word individualizados para cada cliente.

## 🎯 Características Principales

- ✅ **Procesamiento masivo**: Genera 19,197 cartas del semestre completo (Enero-Junio 2024)
- ✅ **Manejo de duplicados**: Renombrado automático con sufijos `_2`, `_3`, etc.
- ✅ **Datos personalizados**: Cada carta contiene información específica del cliente
- ✅ **Múltiples fuentes**: Procesa 6 archivos Excel separados por mes
- ✅ **Output organizado**: Todas las cartas se generan en la carpeta `WORD_OUT/`

## 📊 Datos Procesados

### Archivos Excel de Entrada:
- `0124.xlsx` - Enero 2024 (1,698 registros)
- `0224.xlsx` - Febrero 2024 (4,124 registros)
- `0324.xlsx` - Marzo 2024 (1,660 registros)
- `0424.xlsx` - Abril 2024 (3,669 registros)
- `0524.xlsx` - Mayo 2024 (2,296 registros)
- `0624.xlsx` - Junio 2024 (5,750 registros)

**Total**: 19,197 registros procesados

### Campos Mapeados:
| Campo en Word | Columna Excel | Descripción |
|---|---|---|
| `«FECHA_DE_ENVÍO»` | FECHA DE ENVÍO | Fecha de envío de la carta |
| `«CONSECUTIVO»` | CONSECUTIVO | Número consecutivo |
| `«DIRECCION»` | DIRECCIÓN | Dirección del predio |
| `«TIPO_FACT»` | TIPO DE FACTURACIÓN | Tipo de facturación |
| `«POLIZA»` | CONTRATO | Número de contrato/póliza |
| `«TOTAL_CARTERA»` | TOTAL CARTERA | Deuda total del cliente |
| `«MORA»` | INTERESES | Intereses por mora |
| `«EDAD_MAX»` | EDAD | Edad de la deuda en meses |
| `«FECHA_MAX»` | FECHA_MAX | Fecha límite de pago |

## 🚀 Uso del Script

### Requisitos:
```bash
pip install pandas openpyxl python-docx
```

### Ejecución:
```bash
python generate_letters_v2.py
```

### Funcionalidades del Script:
- **Lectura automática** de los 6 archivos Excel
- **Combinación de datos** de todos los meses
- **Detección de duplicados** en nombres de archivo
- **Generación masiva** de documentos Word
- **Progreso en tiempo real** cada 100 cartas
- **Manejo de errores** robusto

## 📁 Estructura del Proyecto

```
work/
├── README.md                           # Este archivo
├── generate_letters_v2.py             # Script principal
├── Hoja_membrete_PromoCali_(carta)_CARTAS PARA COMBINAR.docx  # Plantilla
├── 0124.xlsx                          # Datos Enero 2024
├── 0224.xlsx                          # Datos Febrero 2024
├── 0324.xlsx                          # Datos Marzo 2024
├── 0424.xlsx                          # Datos Abril 2024
├── 0524.xlsx                          # Datos Mayo 2024
├── 0624.xlsx                          # Datos Junio 2024
└── WORD_OUT/                          # Carpeta de salida
    ├── PCGM-240104-861088.docx        # Cartas generadas
    ├── PCGM-240104-821636.docx
    ├── ... (19,197 archivos total)
    └── PCGM-240627-682619.docx
```

## 📈 Resultados

### Estadísticas de Generación:
- **Total de cartas generadas**: 19,197
- **Archivos únicos**: 19,191 (6 duplicados renombrados)
- **Tasa de éxito**: 100%
- **Tiempo de procesamiento**: ~30 minutos
- **Tamaño promedio por carta**: ~915 KB

### Manejo de Duplicados:
- **Duplicados detectados**: 6 nombres
- **Solución**: Renombrado automático con sufijos
- **Ejemplo**: `PCGM-240109-845207.docx` → `PCGM-240109-845207_2.docx`

## 🔧 Tecnologías Utilizadas

- **Python 3.12.4**
- **pandas**: Procesamiento de datos Excel
- **openpyxl**: Lectura de archivos .xlsx
- **python-docx**: Manipulación de documentos Word
- **zipfile**: Procesamiento de archivos .docx
- **Git**: Control de versiones

## 📝 Notas Técnicas

- El script utiliza un método robusto de reemplazo de texto en documentos Word
- Los archivos .docx se procesan como archivos ZIP para mayor eficiencia
- Se implementa manejo de directorios temporales para evitar conflictos
- El progreso se muestra cada 100 cartas para monitoreo en tiempo real

## 🎉 Resultado Final

Se generaron exitosamente **19,197 cartas personalizadas** del semestre completo (Enero-Junio 2024), cada una con:
- Datos específicos del cliente
- Información de deuda personalizada
- Fechas y montos actualizados
- Formato profesional de PromoCali

---

**Desarrollado para PromoCali SA ESP**  
**Fecha de generación**: Enero 2025  
**Total de cartas**: 19,197 documentos Word

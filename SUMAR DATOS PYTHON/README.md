# 🧮 Conciliador Automático de Montos y Facturas

Herramienta Python para conciliar automáticamente montos de operaciones bancarias con totales de facturas, encontrando combinaciones exactas de pagos que suman cada factura.

## ✨ Características

- 🔍 **Búsqueda inteligente**: Encuentra combinaciones de montos que sumen exactamente el total de cada factura
- 📊 **Procesamiento optimizado**: Algoritmo eficiente para manejar grandes volúmenes de datos
- 🎨 **Excel con formato**: Genera reportes con códigos de colores para fácil lectura
- ⚠️ **Identificación de discrepancias**: Detecta montos y facturas sin coincidencia
- 🔢 **Preservación de formatos**: Mantiene ceros iniciales en números de operación

## 🛠️ Requisitos

```bash
pip install pandas openpyxl
```

**Versiones recomendadas:**
- Python 3.7+
- pandas >= 1.3.0
- openpyxl >= 3.0.0

## 📋 Estructura del archivo Excel de entrada

### Columnas requeridas:

| Columna | Descripción |
|---------|-------------|
| `FECHA` | Fecha de la operación |
| `N°OPERACION` | Número de operación bancaria |
| `HORA` | Hora de la operación |
| `DESCRIPCION` | Descripción del movimiento |
| `TIENDA` | Nombre de la tienda |
| `SUCURSAL` | Sucursal |
| `MONTO` | Monto individual del pago |
| `TOTAL CP` | Total de la factura |
| `Serie del CDP` | Serie del comprobante |
| `Nro CP o Doc Nro Inicial` | Número de comprobante |
| `Apellidos Nombres` | Nombre del cliente |
| `FECHA DE EMISION` | Fecha de emisión de la factura |
| `Nro Doc Identidad` | DNI/RUC del cliente |

## 🚀 Configuración y uso

### 1. Configurar ruta de entrada

Modifica la ruta en el código:

```python
input_path = r'C:\Users\USER\Downloads\SUMAR DATOS PYTHON\ANALISIS DE SUMAS.xlsx'
```

### 2. Ejecutar el script

```bash
python conciliador_facturas.py
```

### 3. Resultado

El script generará un archivo Excel con timestamp:
```
C:\Users\USER\Downloads\RESULTADOS_SUMAS_20241028_143022.xlsx
```

## 📊 Interpretación de resultados

### Códigos de colores:

- 🔵 **Azul (columnas 1-7)**: Encabezados de datos de operaciones
- 🟢 **Verde (columnas 8-13)**: Encabezados de datos de facturas
- 🩵 **Celeste**: Coincidencias exitosas (montos que suman facturas)
- 🟠 **Naranja**: Registros sin coincidencia

### Formato del reporte:

1. **Coincidencias agrupadas**: Montos que suman cada factura (con espacio entre grupos)
2. **No coincidentes**: Montos y facturas sin match al final del documento

## 🔧 Cómo funciona

### Algoritmo de búsqueda:

1. **Carga datos**: Lee el archivo Excel con todas las operaciones y facturas
2. **Procesa cada factura**: Para cada total de factura:
   - Busca combinaciones de montos disponibles
   - Encuentra la suma exacta o más cercana (error < 0.001)
   - Marca los montos utilizados como "consumidos"
3. **Genera reporte**: Exporta coincidencias y discrepancias con formato

### Optimizaciones:

- ✅ Filtrado previo de montos mayores al objetivo
- ✅ Limitación de combinaciones para evitar sobrecarga de memoria
- ✅ Uso de `Decimal` para precisión en cálculos financieros
- ✅ Retorno inmediato al encontrar suma exacta

## 🎯 Casos de uso

- Conciliación bancaria automática
- Verificación de pagos múltiples por factura
- Auditoría de cobros y pagos
- Identificación de diferencias en cierres contables

## 🐛 Solución de problemas

### Error: "No se puede encontrar el índice X en el DataFrame"

**Causa**: Datos faltantes o formato incorrecto

**Solución**: Verifica que todas las columnas requeridas existan y tengan datos válidos

### Números de operación pierden ceros iniciales

**Solución**: El script ya maneja esto automáticamente con `format_numero_operacion()`

### Proceso muy lento

**Causas posibles**:
- Muchas facturas con múltiples posibles combinaciones
- Montos muy pequeños que generan muchas combinaciones

**Solución**: Ajusta los parámetros:

```python
# En find_sum_combinations()
max_length: int = 50  # Reducir de 100 a 50
```

### Facturas con diferencias mínimas no coinciden

**Solución**: Ajusta la tolerancia de error:

```python
if best_diff <= Decimal('0.01'):  # Cambiar de 0.001 a 0.01
    return best_combination
```

## 📈 Ejemplo de salida

```
Iniciando el programa...
Leyendo el archivo Excel...
Archivo leído exitosamente. Filas: 250

Guardando resultados en C:\Users\USER\Downloads\RESULTADOS_SUMAS_20241028_143022.xlsx...
Proceso completado en 5.43 segundos
Archivo guardado en: C:\Users\USER\Downloads\RESULTADOS_SUMAS_20241028_143022.xlsx

Estadísticas:
- Combinaciones encontradas: 45
- Facturas no coincidentes: 3
- Montos no coincidentes: 12

Presiona Enter para salir...
```

## 🎨 Personalización

### Cambiar colores del reporte:

```python
styles = {
    'data': {
        'fill': PatternFill(start_color="00CCFFFF", end_color="00CCFFFF", fill_type="solid")  # Celeste
    },
    'unmatched': {
        'fill': PatternFill(start_color="00FFCC99", end_color="00FFCC99", fill_type="solid")  # Naranja
    }
}
```

### Ajustar límites de búsqueda:

```python
# Número mínimo y máximo de montos que pueden sumar una factura
combo = find_sum_combinations(montos, total, min_length=2, max_length=10)
```

## 📝 Notas importantes

- ⚠️ El script preserva automáticamente los ceros iniciales en números de operación
- ⚠️ Usa precisión `Decimal` para evitar errores de redondeo
- ⚠️ Las facturas duplicadas se procesan solo una vez
- ⚠️ Los montos usados en una combinación no se reutilizan

## 📄 Licencia

Este proyecto es de código abierto y está disponible bajo la licencia MIT.

---

**Tip**: Para archivos muy grandes (>1000 filas), considera dividir el procesamiento por lotes o aumentar la memoria disponible.
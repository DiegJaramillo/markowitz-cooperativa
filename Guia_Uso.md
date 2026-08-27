# Guía de Uso - Modelo de Markowitz en Excel

## 📋 Descripción General

Este modelo Excel implementa la **Teoría Moderna de Carteras (MPT)** de Harry Markowitz para optimizar inversiones de cooperativas, balanceando riesgo y retorno.

---

## 🚀 Instalación y Configuración

### Requisitos
- **Excel 2016** o superior (compatible con Office 365)
- **Macros habilitadas**
- Python instalado (opcional, para exportar datos)

### Pasos de Instalación

1. **Descarga** la plantilla `Plantilla_Markowitz.xlsx`
2. **Abre** el archivo en Excel
3. **Activa macros** cuando te lo solicite
4. ¡Listo para usar!

---

## 📊 Estructura de la Plantilla

### 1️⃣ Hoja "DATOS"
Ingresa aquí los retornos históricos de tus activos:

| Fecha | Bonos | Acciones | TES | Fondos Mutuos | Certificados |
|-------|-------|----------|-----|---------------|--------------|
| 2023-01-01 | 0.5% | 1.2% | 0.3% | 0.8% | 0.4% |
| 2023-01-02 | 0.4% | -0.5% | 0.2% | 0.6% | 0.3% |
| ... | ... | ... | ... | ... | ... |

**Nota:** Mínimo 252 datos (1 año de retornos diarios) para precisión

### 2️⃣ Hoja "ESTADÍSTICAS"
Se calcula automáticamente:
- ✅ Retorno promedio por activo
- ✅ Volatilidad (desviación estándar)
- ✅ Matriz de correlaciones

**Fórmulas utilizadas:**
```excel
Retorno Promedio = PROMEDIO(rango)
Volatilidad = DESVEST(rango)
Correlación = COEF.DE.CORREL(rango1, rango2)
```

### 3️⃣ Hoja "OPTIMIZACIÓN"
**Cartera Óptima calculada automáticamente:**

- 📈 Pesos de inversión (%)
- 💰 Retorno esperado anual
- ⚠️ Volatilidad (riesgo)
- 📊 Ratio de Sharpe (eficiencia)

**Ejemplo de resultado:**
```
Bonos:              25%
Acciones:           35%
TES:                15%
Fondos Mutuos:      20%
Certificados:        5%

Retorno Esperado:   8.5% anual
Volatilidad:        12.3%
Ratio Sharpe:       0.5234
```

### 4️⃣ Hoja "FRONTERA EFICIENTE"
Muestra todas las carteras óptimas posibles:
- Eje X: Volatilidad (riesgo)
- Eje Y: Retorno esperado
- Línea roja: Tu cartera óptima

### 5️⃣ Hoja "ANÁLISIS"
- 📉 Análisis de sensibilidad
- 🎯 Escenarios de cambios en volatilidad
- 💡 Recomendaciones

---

## 🔧 Cómo Usar

### Paso 1: Ingresar Datos
1. Ve a la hoja **"DATOS"**
2. Pegua tus retornos históricos:
   - Columna A: Fechas
   - Columnas B+: Retornos por activo
3. Asegúrate de que las fechas sean consecutivas

### Paso 2: Ejecutar Cálculos
1. Ve a la hoja **"ESTADÍSTICAS"**
2. Presiona el botón **"Calcular Estadísticas"**
3. Los valores se actualizarán automáticamente

### Paso 3: Optimizar Cartera
1. Ve a la hoja **"OPTIMIZACIÓN"**
2. Presiona **"Optimizar Cartera"**
3. Aparecerán los pesos óptimos

### Paso 4: Revisar Resultados
1. Consulta la hoja **"FRONTERA EFICIENTE"** para ver todas las opciones
2. Revisa **"ANÁLISIS"** para sensibilidad
3. Exporta resultados si lo necesitas

---

## 📊 Interpretación de Resultados

### Retorno Esperado
Es el ganancia promedio anual que esperas obtener con esa asignación.
- **Alto (>10%)**: Más riesgo
- **Bajo (<5%)**: Menos riesgo

### Volatilidad
Mide la variabilidad de los retornos (riesgo).
- **Alta (>15%)**: Fluctuaciones grandes
- **Baja (<8%)**: Más estable

### Ratio de Sharpe
Mide retorno por unidad de riesgo.
- **>0.5**: Buena relación riesgo-retorno
- **<0.3**: Baja eficiencia

---

## ⚙️ Configuración Avanzada

### Cambiar Tasa Libre de Riesgo
En la hoja "OPTIMIZACIÓN", celda B5:
```excel
=0.02  (2% anual)
```
Ajusta según la tasa del mercado.

### Agregar Restricciones
Por ejemplo, máximo 40% en un activo:
1. Ve a "OPTIMIZACIÓN" → Opciones
2. Agrega límites por activo

### Cambiar Período de Análisis
Selecciona más/menos datos en "DATOS" para diferentes períodos.

---

## 🚨 Errores Comunes y Soluciones

| Error | Causa | Solución |
|-------|-------|----------|
| #DIV/0! | Datos incompletos | Verifica que todos los activos tengan datos |
| #N/A | Macros deshabilitadas | Activa macros en Seguridad de Excel |
| Pesos negativos | Problema en optimización | Recalcula o reinicia |
| Gráfico vacío | Sin datos en frontera | Ejecuta primero "Calcular Estadísticas" |

---

## 💾 Exportar Datos

### Exportar a PDF
1. Presiona `Ctrl + P`
2. Selecciona "Imprimir a PDF"
3. Elige hojas a exportar

### Exportar a CSV
1. Hoja → Guardar como
2. Formato: CSV (delimitado por comas)
3. Nombre: `resultados_markowitz.csv`

---

## 📞 Soporte y Mejoras

¿Preguntas o sugerencias?
- 📧 Contacta al administrador
- 🔄 Solicita actualizaciones
- 💬 Reporta errores

---

## 📚 Referencias

- **Markowitz, H. (1952).** Portfolio Selection. Journal of Finance
- **Sharpe, W. (1994).** The Sharpe Ratio. Journal of Portfolio Management
- **CML (Capital Market Line)** para análisis de riesgo

---

**Versión 1.0** | Actualizado: 2026-08-27

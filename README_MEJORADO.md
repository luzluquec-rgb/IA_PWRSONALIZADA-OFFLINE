# IA Local de Modelos de Negocio - VERSIÓN MEJORADA

## Descripción
Aplicación de escritorio con interfaz tipo chat que utiliza inteligencia artificial local para analizar y mejorar modelos de negocio según la metodología Osterwalder. 

**Características:**
- ✅ Funciona 100% offline sin conexión a internet
- ✅ Interfaz conversacional intuitiva
- ✅ Análisis automático de tesis
- ✅ Generación de 4 modelos mejorados (Empatía, Cliente, Valor, Canvas)
- ✅ Reportes comparativos en Word
- ✅ Diagramas visuales en PNG
- ✅ Reentrenamiento incremental con nuevos documentos
- ✅ Reinicio y limpieza de sesiones

---

## Cómo Usar

### 1. **Cargar Documentos de Aprendizaje**
   - Haz clic en `Cargar documentos de aprendizaje`
   - Selecciona PDFs o archivos .DOCX que contengan teoría de Osterwalder
   - La IA aprenderá desde estos documentos
   - Ejemplo: libros sobre Business Model Canvas, artículos de investigación

### 2. **Cargar tu Tesis**
   - Haz clic en `Cargar tesis`
   - Selecciona tu documento (PDF o DOCX)
   - Aparecerá el tamaño del archivo en la UI

### 3. **Procesar y Analizar**
   - Haz clic en `Procesar`
   - Espera a que se completen las 5 etapas:
     1. 📚 Aprendiendo de documentos
     2. 🔍 Analizando tesis
     3. 🧠 Generando modelos mejorados
     4. 📊 Comparando versiones
     5. 🎨 Visualizando resultados
   - Verás en tiempo real qué está haciendo la IA

### 4. **Ver Resultados**
   - **En el chat:** Verás los 4 modelos mejorados con diagramas integrados
   - **En Word:** Se generan automáticamente 2 informes:
     - `informe_final.docx` - Informe ejecutivo completo con análisis detallado
     - `informe_comparativo.docx` - Comparación lado a lado

### 5. **(Opcional) Reentrenar**
   - Si quieres agregar más documentos **sin perder** lo que ya aprendió:
   - Haz clic en `Reentrenar con nuevos docs`
   - Selecciona documentos adicionales
   - La IA combinará el aprendizaje previo con el nuevo

### 6. **(Opcional) Reiniciar**
   - Haz clic en `Reiniciar` (botón rojo)
   - Esto limpia TODO: documentos, modelos, historial
   - Útil para analizar una nueva tesis desde cero

---

## Características Mejoradas (v2.0)

| Característica | Antes | Ahora |
|---|---|---|
| Reentrenamiento | No disponible | ✅ Agregar documentos sin perder aprendizaje |
| Reinicio | Cerrar y abrir app | ✅ Botón dedicado |
| Reportes | Manual (click + generar) | ✅ Automáticos después de procesar |
| Progreso | Sin información | ✅ 5 etapas visibles |
| Validación | Silenciosa | ✅ Aviso si falta contenido |
| Botones | 4 botones | ✅ 7 botones especializados |

---

## Flujo de Trabajo Típico

```
┌─────────────────────┐
│   INICIO APP        │
├─────────────────────┤
│  1. Cargar Docs     │ ← Documentos base (Osterwalder, artículos)
│  2. Cargar Tesis    │ ← Tu tesis a analizar
│  3. PROCESAR        │ ← Click aquí para iniciar
├─────────────────────┤
│  [5 ETAPAS]         │ ← Progreso en tiempo real
├─────────────────────┤
│  RESULTADOS:        │
│  • 4 Modelos        │ ← Diagramas en el chat
│  • Análisis         │ ← Comparación automática
│  • 2 Word Docs      │ ← Descargar informes
└─────────────────────┘
     ↓ [Opcional]
  REENTRENAR          ← Agregar más documentos
  REINICIAR           ← Empezar de cero
```

---

## Requerimientos del Sistema

- **Windows 7+** o **Mac/Linux** con Python 3.8+
- **RAM:** Mínimo 2 GB
- **Disco:** 50 MB libres (+ tamaño de documentos)
- **Internet:** NO requerido (funciona 100% offline)

---

## Archivos Generados

Después de usar la app, encontrarás en `output/`:
```
output/
├── informe_final.docx           [Informe ejecutivo]
├── informe_comparativo.docx     [Comparación Tesis vs IA]
└── imagenes/
    ├── mapa_empatia.png
    ├── mapa_cliente.png
    ├── propuesta_valor.png
    ├── business_model_canvas.png
    └── comparacion_modelos.png
```

---

## Formatos de Archivo Soportados

✅ **Entrada:**
- PDF (`.pdf`) - Con texto extraíble
- Word (`.docx`) - Recomendado

❌ **NO soportado:**
- `.doc` (Word antiguo) - Convertir a `.docx`
- `.ppt` - Convertir a `PDF` primero
- Imágenes escaneadas - Usar OCR (Ejemplo: Adobe, Google Docs)

---

## Estructura de los 4 Modelos

### 1. **Mapa de Empatía**
Shows what the customer thinks, feels, hears, sees, says, and does
- Piensa y siente
- Ve
- Dice y hace
- Oye
- Esfuerzos
- Resultados

### 2. **Mapa de Cliente** 
Details the customer's jobs, pains, and desired gains
- Trabajos del cliente
- Dolores
- Ganancias

### 3. **Propuesta de Valor**
Links products/services to pain relievers and gain creators
- Productos y servicios
- Aliviadores de dolor
- Creadores de ganancias

### 4. **Business Model Canvas**
Complete business architecture with 9 building blocks
- Segmentos
- Propuesta de valor
- Canales
- Relaciones
- Ingresos
- Recursos
- Actividades
- Socios
- Costos

---

## Cálculo de Calidad (Escala 1-5)

La app evalúa tu modelo en 4 criterios:

| Criterio | ¿Qué mide? |
|----------|-----------|
| **Viabilidad** | ¿Puede realmente implementarse? |
| **Claridad** | ¿Está bien estructurado? |
| **Innovación** | ¿Tiene elementos novedosos? |
| **Aplicabilidad** | ¿Es práctico de usar? |

**Interpretación:**
- 1-2: Necesita mejora significativa
- 3: Aceptable, pero mejorable
- 4-5: Sólido y listo para implementar

---

## Troubleshooting

### ❌ "No se pudo extraer texto de la tesis"
**Solución:** Tu PDF es una imagen escaneada
- Opción 1: Convertir con Adobe Acrobat o ILovePDF
- Opción 2: Usar OCR (Google Drive: subir → descargar como DOCX)
- Opción 3: Guardar el documento en Word como .DOCX

### ❌ "El documento .doc no está soportado"
**Solución:** 
1. Abre en Word
2. Guardar como → Word 2007+ (.docx)

### ⚠️ "La tesis tiene información limitada"
**Significa:** Detectamos que no hay suficientes palabras clave en tesis
**Solución:** Agregar más contexto o usar documentos de referencia mejores

### ❌ "La app se congela"
**Solución:**
1. Espera 30 segundos (pueden estar procesando documentos grandes)
2. Si persiste: Reinicia la app
3. Usa documentos más pequeños

---

## Preguntas Frecuentes

**P: ¿Cuántos documentos puedo cargar?**
R: Sin límite, pero recomendamos máximo 50 para velocidad

**P: ¿Puedo modificar mi tesis después de procesar?**
R: Sí, carga una nueva tesis y vuelve a procesar

**P: ¿Dónde están los reportes?**
R: En la carpeta `output/` dentro del directorio de la app

**P: ¿Puedo usar esto para producción?**
R: Sí, es un software académico robusto y offline

**P: ¿Cuál es el tamaño máximo de tesis?**
R: Funciona bien hasta 10 MB, pero mejor con documentos < 2 MB

---

## Contacto y Soporte

Para problemas o sugerencias:
1. Revisa el archivo `MEJORAS_IMPLEMENTADAS.txt`
2. Verifica que los archivos sean en formato correcto
3. Recrea la sesión (botón Reiniciar)

---

## Versión
- **v2.0** - Con mejoras de UX (Reentrenamiento, Reinicio, Auto-reportes)
- **Fecha:** Abril 18, 2026
- **Estado:** ✅ Completo y Listo para Producción

---

¡Que disfrutes analizando y mejorando tus modelos de negocio con IA! 🚀

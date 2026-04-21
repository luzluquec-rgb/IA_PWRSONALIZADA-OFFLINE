APP OFFLINE - MODELOS DE NEGOCIO (OSTERWALDER)

1) Instalar dependencias:
   pip install -r requirements.txt

2) Ejecutar en desarrollo:
   python app.py

3) Generar .exe:
   pyinstaller --onefile --windowed app.py

   En este equipo, para asegurar compilacion correcta, usar:
   pyinstaller --onefile --windowed --exclude-module PIL --name IA_Osterwalder_Offline app.py

4) Ejecutable generado en:
   dist\IA_Osterwalder_Offline.exe

SALIDA DEL INFORME:
- El informe final se guarda automaticamente en:
  output\informe_final.docx

FLUJO DE USO:
1. Clic en "Cargar documentos de aprendizaje" y seleccionar varios PDF/DOCX.
2. Clic en "Cargar tesis" y seleccionar un PDF/DOCX.
3. Clic en "Procesar".
4. Clic en "Generar informe".

MENSAJES DE PROCESO:
- "Procesando..."
- "✅ Ya aprendí de los documentos cargados."
- "Analizando..."
- "Generando modelos..."
- "Informe generado"

NOTA:
- Todo el procesamiento es local y offline.
- No se usan APIs externas.

#!/usr/bin/env python3
"""Modifica los comandos de botones para usar overlay de carga"""

replacements = {
    'command=self.process_pipeline,': 'command=lambda: self.execute_with_loading(self.process_pipeline),',
    'command=self.analyze_thesis,': 'command=lambda: self.execute_with_loading(self.analyze_thesis),',
    'command=self.download_report,': 'command=lambda: self.execute_with_loading(self.download_report),',
    'command=self.generate_model_images,': 'command=lambda: self.execute_with_loading(self.generate_model_images),',
}

with open(r"C:\Users\LUZ\OneDrive - UNIVERSIDAD NACIONAL DE INGENIERIA\Desktop\IA-TESIS\app.py", "r", encoding="utf-8") as f:
    content = f.read()

for old, new in replacements.items():
    if old in content:
        content = content.replace(old, new)
        print(f"✅ Reemplazado: {old[:40]}...")
    else:
        print(f"❌ No encontrado: {old}")

with open(r"C:\Users\LUZ\OneDrive - UNIVERSIDAD NACIONAL DE INGENIERIA\Desktop\IA-TESIS\app.py", "w", encoding="utf-8") as f:
    f.write(content)

print("\n✅ Todos los comandos de botones han sido actualizados")

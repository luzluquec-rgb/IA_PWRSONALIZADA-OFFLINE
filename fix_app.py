#!/usr/bin/env python3
"""Script para reparar app.py removiendo duplicaciones y errores de sintaxis."""

import re

# Leer el archivo corrupto
with open("app.py", "r", encoding="utf-8") as f:
    lines = f.readlines()

# Encontrar y eliminar la sección problemática de load_learning_docs/load_thesis
# Vamos a eliminar la duplicación comenzando desde la línea 1095

fixed_lines = []
skip_mode = False
in_duplicated_load_thesis = False

for i, line in enumerate(lines):
    # Si encontramos el docstring "Muestra información" fuera de contexto, saltamos hasta encontrar el siguiente def
    if '"""Muestra información' in line and not in_duplicated_load_thesis:
        in_duplicated_load_thesis = True
        continue
    
    # Si estamos en mode duplicado y encontramos el "def generate_report", seguimos con la salida normal
    if in_duplicated_load_thesis and 'def generate_report' in line:
        in_duplicated_load_thesis = False
        fixed_lines.append("    def generate_report(self) -> None:\n")
        fixed_lines.append('        """Muestra información de los reportes ya generados o genera uno nuevo si es necesario."""\n')
        continue
    
    # Salta líneas mientras estemos en modo duplicado
    if in_duplicated_load_thesis:
        continue
    
    fixed_lines.append(line)

# Escribir el archivo reparado
with open("app.py", "w", encoding="utf-8") as f:
    f.writelines(fixed_lines)

print(f"Archivo reparado. Se procesaron {len(lines)} líneas, quedaron {len(fixed_lines)} líneas.")

# Validar sintaxis
import py_compile
try:
    py_compile.compile('app.py', doraise=True)
    print("✅ Sintaxis validada correctamente")
except py_compile.PyCompileError as e:
    print(f"❌ Aún hay errores de sintaxis: {e}")

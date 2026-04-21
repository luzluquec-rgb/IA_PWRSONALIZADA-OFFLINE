#!/usr/bin/env python3
"""Agrega métodos de loading overlay a app.py"""

overlay_methods = '''    def show_loading_overlay(self) -> None:
        """Muestra overlay oscuro con spinner de carga"""
        if self.loading_active:
            return
        self.loading_active = True
        self.loading_overlay = tk.Frame(self.root, bg="#000000")
        self.loading_overlay.place(x=0, y=0, relwidth=1, relheight=1)
        self.loading_overlay.attributes("-alpha", 0.7)
        center_frame = tk.Frame(self.loading_overlay, bg="#1a1a1a")
        center_frame.place(relx=0.5, rely=0.5, anchor="center", width=200, height=200)
        spinner_label = tk.Label(center_frame, text="⏳", font=("Arial", 72), bg="#1a1a1a", fg="#ffffff")
        spinner_label.pack(pady=20)
        loading_text = tk.Label(center_frame, text="Procesando...", font=("Arial", 14), bg="#1a1a1a", fg="#ffffff")
        loading_text.pack(pady=10)
        self.spinner_frame = center_frame
        self._animate_spinner(spinner_label)
    
    def _animate_spinner(self, label: tk.Label, frame: int = 0) -> None:
        """Anima el spinner cambiando entre caracteres"""
        if not self.loading_active:
            return
        spinner_chars = ["⏳", "⌛"]
        label.configure(text=spinner_chars[frame % 2])
        self.root.after(500, self._animate_spinner, label, frame + 1)
    
    def hide_loading_overlay(self) -> None:
        """Oculta overlay de carga"""
        self.loading_active = False
        if self.loading_overlay:
            try:
                self.loading_overlay.destroy()
            except:
                pass
            self.loading_overlay = None
        if self.spinner_frame:
            try:
                self.spinner_frame.destroy()
            except:
                pass
            self.spinner_frame = None
    
    def execute_with_loading(self, callback) -> None:
        """Ejecuta una función con overlay de carga"""
        try:
            self.show_loading_overlay()
            self.root.update()
            callback()
        finally:
            self.hide_loading_overlay()
            self.root.update()

'''

# Read the file
with open(r"C:\Users\LUZ\OneDrive - UNIVERSIDAD NACIONAL DE INGENIERIA\Desktop\IA-TESIS\app.py", "r", encoding="utf-8") as f:
    lines = f.readlines()

# Find where to insert (after refresh_chat method, before process_pipeline)
insert_idx = None
for i, line in enumerate(lines):
    if "def process_pipeline(self)" in line:
        insert_idx = i
        break

if insert_idx is not None:
    # Insert the methods before process_pipeline
    lines.insert(insert_idx, overlay_methods + "\n")
    
    # Write back
    with open(r"C:\Users\LUZ\OneDrive - UNIVERSIDAD NACIONAL DE INGENIERIA\Desktop\IA-TESIS\app.py", "w", encoding="utf-8") as f:
        f.writelines(lines)
    print(f"✅ Métodos agregados en línea {insert_idx}")
else:
    print("❌ No se encontró process_pipeline")

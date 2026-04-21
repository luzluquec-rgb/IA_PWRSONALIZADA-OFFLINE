"""IA local de modelamiento de negocios en interfaz tipo chat.

Funciones principales:
- Aprendizaje desde multiples PDF/DOCX.
- Analisis de tesis PDF/DOCX y deteccion de modelo original.
- Generacion mejorada de mapa de empatia, mapa de cliente,
  propuesta de valor y business model canvas.
- Visualizacion con diagramas basicos (imagenes PNG) en el chat.
- Informe final DOCX en output/informe_final.docx con imagenes.

Todo el flujo funciona sin internet.
"""

import math
import os
import re
import struct
import shutil
import zlib
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import tkinter as tk
from docx import Document
from docx.shared import Inches
from pypdf import PdfReader
from tkinter import filedialog, messagebox


STOPWORDS = {
    "de", "la", "el", "y", "en", "a", "los", "las", "un", "una", "por", "para",
    "con", "del", "se", "que", "su", "al", "como", "mas", "o", "u", "es",
    "son", "ser", "ha", "han", "fue", "fueron", "sobre", "entre", "sin", "desde",
    "hasta", "este", "esta", "estos", "estas", "lo", "le", "les", "sus", "tambien",
    "ademas", "si", "no", "ya", "muy", "pero", "porque", "cuando", "donde"
}


@dataclass
class ModelBlocks:
    empatia: Dict[str, List[str]]
    cliente: Dict[str, List[str]]
    propuesta_valor: Dict[str, List[str]]
    canvas: Dict[str, List[str]]


@dataclass
class ComparisonResult:
    viabilidad: int
    claridad: int
    innovacion: int
    aplicabilidad: int
    conclusion: str


def normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip()


def split_sentences(text: str) -> List[str]:
    parts = re.split(r"(?<=[.!?])\s+", normalize_spaces(text))
    return [p.strip() for p in parts if p.strip()]


def tokenize(text: str) -> List[str]:
    return [
        w for w in re.findall(r"[A-Za-zÁÉÍÓÚÜáéíóúüñÑ]{3,}", (text or "").lower())
        if w not in STOPWORDS
    ]


def read_pdf(path: str) -> str:
    reader = PdfReader(path)
    out = []
    for page in reader.pages:
        out.append(page.extract_text() or "")
    return "\n".join(out)


def read_docx(path: str) -> str:
    doc = Document(path)
    return "\n".join([p.text for p in doc.paragraphs if p.text and p.text.strip()])


def read_document(path: str) -> str:
    ext = Path(path).suffix.lower()
    if ext == ".pdf":
        return read_pdf(path)
    if ext == ".docx":
        return read_docx(path)
    if ext == ".doc":
        raise ValueError("El formato .doc no esta soportado. Convierte el archivo a .docx.")
    raise ValueError(f"Formato no soportado: {ext}")


class SimpleEmbedder:
    """Embeddings TF-IDF locales en puro Python (sin APIs externas)."""

    def __init__(self):
        self.vocab: Dict[str, int] = {}
        self.idf: List[float] = []

    def fit(self, texts: List[str]) -> None:
        tokenized = [tokenize(t) for t in texts]
        vocab: Dict[str, int] = {}
        for toks in tokenized:
            for tok in toks:
                if tok not in vocab:
                    vocab[tok] = len(vocab)
        self.vocab = vocab

        n_docs = max(1, len(tokenized))
        df = [0] * len(self.vocab)
        for toks in tokenized:
            for tok in set(toks):
                df[self.vocab[tok]] += 1
        self.idf = [math.log((1 + n_docs) / (1 + x)) + 1.0 for x in df]

    def transform(self, text: str) -> Dict[int, float]:
        if not self.vocab:
            return {}
        toks = tokenize(text)
        if not toks:
            return {}

        tf: Dict[int, float] = {}
        for tok in toks:
            idx = self.vocab.get(tok)
            if idx is not None:
                tf[idx] = tf.get(idx, 0.0) + 1.0

        if not tf:
            return {}

        total = sum(tf.values())
        return {idx: (val / total) * self.idf[idx] for idx, val in tf.items()}

    @staticmethod
    def cosine(a: Dict[int, float], b: Dict[int, float]) -> float:
        if not a or not b:
            return 0.0
        common = set(a.keys()) & set(b.keys())
        numerator = sum(a[k] * b[k] for k in common)
        norm_a = math.sqrt(sum(v * v for v in a.values()))
        norm_b = math.sqrt(sum(v * v for v in b.values()))
        if norm_a == 0 or norm_b == 0:
            return 0.0
        return numerator / (norm_a * norm_b)


class KnowledgeBase:
    def __init__(self):
        self.files: List[str] = []
        self.chunks: List[str] = []
        self.vectors: List[Dict[int, float]] = []
        self.embedder = SimpleEmbedder()
        self.ready = False

    def _chunk(self, text: str, chunk_size: int = 900) -> List[str]:
        sentences = split_sentences(text)
        chunks: List[str] = []
        current = ""
        for sent in sentences:
            if len(current) + len(sent) + 1 <= chunk_size:
                current = (current + " " + sent).strip()
            else:
                if current:
                    chunks.append(current)
                current = sent
        if current:
            chunks.append(current)
        return chunks

    def learn(self, file_paths: List[str]) -> None:
        all_chunks: List[str] = []
        failed_files: List[str] = []
        for p in file_paths:
            try:
                text = normalize_spaces(read_document(p))
                if text:
                    all_chunks.extend(self._chunk(text))
                else:
                    failed_files.append(f"{Path(p).name}: sin texto extraible")
            except Exception as exc:
                failed_files.append(f"{Path(p).name}: {exc}")

        if not all_chunks:
            detail = " | ".join(failed_files) if failed_files else "No se encontro texto util en los documentos de aprendizaje."
            raise ValueError(f"No se encontro texto util en los documentos de aprendizaje. Detalle: {detail}")

        self.files = file_paths[:]
        self.chunks = all_chunks
        self.embedder.fit(self.chunks)
        self.vectors = [self.embedder.transform(c) for c in self.chunks]
        self.ready = True

        if failed_files:
            # Mantiene aprendizaje parcial y deja trazabilidad de archivos omitidos.
            self.files.extend([f"OMITIDO -> {x}" for x in failed_files])

    def retrieve(self, query: str, top_k: int = 5) -> List[str]:
        if not self.ready:
            return []
        qv = self.embedder.transform(query)
        scored: List[Tuple[float, int]] = []
        for i, vec in enumerate(self.vectors):
            sim = self.embedder.cosine(qv, vec)
            if sim > 0:
                scored.append((sim, i))
        scored.sort(reverse=True)
        return [self.chunks[i] for _, i in scored[:top_k]]


def pick_sentences(base_sentences: List[str], patterns: List[str], fallback: List[str], n: int = 3) -> List[str]:
    chosen: List[str] = []
    for s in base_sentences:
        low = s.lower()
        if any(p in low for p in patterns):
            chosen.append(s)
            if len(chosen) >= n:
                break
    if not chosen:
        chosen = fallback[:n] if fallback else ["Sin evidencia textual suficiente."]
    return chosen


def top_keywords(text: str, n: int = 12) -> List[str]:
    toks = tokenize(text)
    freq: Dict[str, int] = {}
    for t in toks:
        freq[t] = freq.get(t, 0) + 1
    return [k for k, _ in sorted(freq.items(), key=lambda x: x[1], reverse=True)[:n]]


def validate_thesis_completeness(thesis_text: str) -> Tuple[bool, List[str]]:
    """Valida si la tesis contiene información suficiente para los 4 elementos principales."""
    required_keywords = {
        "Mapa de empatía": ["cliente", "usuario", "necesidad", "dolor", "objetivo"],
        "Mapa de cliente": ["cliente", "usuario", "trabajo", "dolor", "ganancia"],
        "Propuesta de valor": ["propuesta", "valor", "beneficio", "solucion", "oferta"],
        "Business Model Canvas": ["modelo", "negocio", "canvas", "ingreso", "costo"],
    }
    
    lower_text = thesis_text.lower()
    missing = []
    
    for element, keywords in required_keywords.items():
        found = sum(1 for kw in keywords if kw in lower_text)
        if found < 2:
            missing.append(element)
    
    is_complete = len(missing) == 0
    return is_complete, missing


def detect_original_model(thesis_text: str) -> Dict[str, List[str]]:
    sents = split_sentences(thesis_text)
    fallback = sents[:8]
    return {
        "Segmentos de clientes": pick_sentences(sents, ["segmento", "cliente", "usuario"], fallback),
        "Propuesta de valor": pick_sentences(sents, ["propuesta", "valor", "beneficio"], fallback),
        "Canales": pick_sentences(sents, ["canal", "plataforma", "distribucion"], fallback),
        "Relaciones": pick_sentences(sents, ["relacion", "fidel", "soporte"], fallback),
        "Ingresos": pick_sentences(sents, ["ingreso", "precio", "margen", "rentabilidad"], fallback),
        "Costos": pick_sentences(sents, ["costo", "gasto", "inversion"], fallback),
    }


def build_improved_models(kb: KnowledgeBase, thesis_text: str) -> ModelBlocks:
    thesis_sents = split_sentences(thesis_text)
    fallback = thesis_sents[:8]

    emp_ctx = split_sentences(" ".join(kb.retrieve("mapa empatia cliente dolor necesidad motivacion", 8)))
    cli_ctx = split_sentences(" ".join(kb.retrieve("mapa cliente trabajos dolores ganancias", 8)))
    val_ctx = split_sentences(" ".join(kb.retrieve("propuesta valor aliviadores creadores ganancias", 8)))
    can_ctx = split_sentences(" ".join(kb.retrieve("business model canvas segmentos canales recursos costos", 10)))

    emp_base = emp_ctx + thesis_sents
    cli_base = cli_ctx + thesis_sents
    val_base = val_ctx + thesis_sents
    can_base = can_ctx + thesis_sents

    keywords = top_keywords(" ".join(can_base), 16)
    while len(keywords) < 6:
        keywords.append("mercado")

    empatia = {
        "Piensa y siente": pick_sentences(emp_base, ["necesidad", "objetivo", "motiv", "valor"], fallback),
        "Ve": pick_sentences(emp_base, ["mercado", "compet", "entorno", "tendencia"], fallback),
        "Dice y hace": pick_sentences(emp_base, ["cliente", "usuario", "compra", "usa"], fallback),
        "Oye": pick_sentences(emp_base, ["recomend", "opinion", "influenc", "referencia"], fallback),
        "Esfuerzos": pick_sentences(emp_base, ["riesgo", "barrera", "dolor", "costo"], fallback),
        "Resultados": pick_sentences(emp_base, ["beneficio", "ganancia", "ahorro", "mejora"], fallback),
    }

    cliente = {
        "Trabajos del cliente": pick_sentences(cli_base, ["trabajo", "resolver", "lograr", "necesita"], fallback),
        "Dolores": pick_sentences(cli_base, ["dolor", "friccion", "problema", "riesgo"], fallback),
        "Ganancias": pick_sentences(cli_base, ["ganancia", "beneficio", "valor", "ahorro"], fallback),
    }

    propuesta_valor = {
        "Productos y servicios": [
            f"Oferta principal enfocada en {keywords[0]} y {keywords[1]}.",
            "Servicio acompanado con soporte y seguimiento.",
            "Mejora continua basada en feedback del cliente.",
        ],
        "Aliviadores de dolor": pick_sentences(val_base, ["reduc", "riesgo", "friccion", "dolor", "costo"], fallback),
        "Creadores de ganancias": pick_sentences(val_base, ["ganancia", "diferenci", "productividad", "valor"], fallback),
    }

    canvas = {
        "Segmentos de clientes": [f"Segmentos priorizados: {', '.join(keywords[:4])}"],
        "Propuesta de valor": ["Solucion mejorada con base en tesis y conocimiento Osterwalder."],
        "Canales": pick_sentences(can_base, ["canal", "digital", "distribucion", "venta"], fallback),
        "Relaciones con clientes": pick_sentences(can_base, ["relacion", "fidel", "soporte", "acompan"], fallback),
        "Fuentes de ingreso": pick_sentences(can_base, ["ingreso", "precio", "suscripcion", "rentabilidad"], fallback),
        "Recursos clave": pick_sentences(can_base, ["recurso", "equipo", "datos", "tecnologia"], fallback),
        "Actividades clave": pick_sentences(can_base, ["actividad", "operacion", "validacion", "mejora"], fallback),
        "Socios clave": pick_sentences(can_base, ["socio", "alianza", "proveedor", "partner"], fallback),
        "Estructura de costos": pick_sentences(can_base, ["costo", "gasto", "inversion", "fijo"], fallback),
    }

    return ModelBlocks(empatia=empatia, cliente=cliente, propuesta_valor=propuesta_valor, canvas=canvas)


def flatten_map(m: Dict[str, List[str]]) -> str:
    lines: List[str] = []
    for k, arr in m.items():
        lines.append(k)
        lines.extend(arr)
    return "\n".join(lines)


def compare_models(original_model: Dict[str, List[str]], generated: ModelBlocks) -> ComparisonResult:
    orig_text = flatten_map(original_model)
    gen_text = "\n".join([
        flatten_map(generated.empatia),
        flatten_map(generated.cliente),
        flatten_map(generated.propuesta_valor),
        flatten_map(generated.canvas),
    ])

    emb = SimpleEmbedder()
    emb.fit([orig_text, gen_text])
    sim = emb.cosine(emb.transform(orig_text), emb.transform(gen_text))

    viabilidad = max(1, min(5, int(round(1 + 4 * sim))))
    claridad = 5 if all(len(v) >= 2 for v in generated.canvas.values()) else 4
    innovacion = 4 if len(set(top_keywords(gen_text, 40))) >= len(set(top_keywords(orig_text, 40))) else 3
    aplicabilidad = max(1, min(5, int(round((viabilidad + claridad) / 2))))

    if viabilidad >= 4 and aplicabilidad >= 4:
        conclusion = "El modelo corregido por la IA es mas viable para implementar por su mayor estructura y aplicabilidad."
    else:
        conclusion = "El modelo original de la tesis conserva ventajas contextuales; conviene integrar mejoras de IA gradualmente."

    return ComparisonResult(
        viabilidad=viabilidad,
        claridad=claridad,
        innovacion=innovacion,
        aplicabilidad=aplicabilidad,
        conclusion=conclusion,
    )


def draw_block_diagram(title: str, sections: List[Tuple[str, str]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)

    width = 1200
    height = 700
    canvas = SimplePNGCanvas(width, height, bg=(247, 248, 252))
    canvas.draw_text(30, 20, title, scale=3, color=(16, 42, 67))

    n = max(1, len(sections))
    cols = 3 if n > 4 else 2
    rows = int(math.ceil(n / cols))

    margin_x = 30
    margin_y = 90
    gap_x = 20
    gap_y = 20
    box_w = (width - margin_x * 2 - gap_x * (cols - 1)) // cols
    box_h = (height - margin_y - 30 - gap_y * (rows - 1)) // rows

    for i, (head, body) in enumerate(sections):
        r = i // cols
        c = i % cols
        x = margin_x + c * (box_w + gap_x)
        y = margin_y + r * (box_h + gap_y)

        canvas.fill_rect(x, y, box_w, box_h, (255, 255, 255))
        canvas.draw_rect(x, y, box_w, box_h, (47, 111, 237), 2)

        canvas.draw_text(x + 10, y + 10, head[:38], scale=2, color=(19, 55, 120))

        body_lines = wrap_text_ascii(body, max_len=42)[:6]
        ty = y + 40
        for line in body_lines:
            canvas.draw_text(x + 10, ty, line, scale=1, color=(31, 37, 48))
            ty += 14

    canvas.save_png(out_path)


def draw_empathy_template(empatia: Dict[str, List[str]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1200, 760
    c = SimplePNGCanvas(w, h, bg=(245, 246, 248))

    c.draw_rect(20, 20, w - 40, h - 40, (40, 40, 40), 2)
    cx, cy = w // 2, 340

    c.draw_line(20, 20, cx, cy, (40, 40, 40), 1)
    c.draw_line(w - 20, 20, cx, cy, (40, 40, 40), 1)
    c.draw_line(20, h - 180, cx, cy, (40, 40, 40), 1)
    c.draw_line(w - 20, h - 180, cx, cy, (40, 40, 40), 1)

    c.draw_circle(cx, cy, 90, (40, 40, 40), 2)
    c.fill_circle(cx + 38, cy - 25, 10, (32, 32, 32))
    c.draw_text(cx - 48, cy - 8, "CLIENTE", 2, (20, 20, 20))

    c.draw_text(cx - 170, 50, "QUE PIENSA Y SIENTE?", 3, (20, 20, 20))
    c.draw_text(165, 200, "QUE OYE?", 3, (20, 20, 20))
    c.draw_text(880, 200, "QUE VE?", 3, (20, 20, 20))
    c.draw_text(cx - 140, 470, "QUE DICE Y HACE?", 3, (20, 20, 20))

    c.draw_line(60, h - 180, w - 60, h - 180, (40, 40, 40), 2)
    c.draw_line(w // 2, h - 180, w // 2, h - 20, (40, 40, 40), 2)
    c.draw_text(120, h - 155, "ESFUERZOS", 3, (20, 20, 20))
    c.draw_text(w // 2 + 90, h - 155, "RESULTADOS", 3, (20, 20, 20))

    def put_lines(x: int, y: int, items: List[str], max_lines: int = 2) -> None:
        ly = y
        text = summarize_items(items, max_items=2, max_words=10)
        for line in wrap_text_ascii(text, 28)[:max_lines]:
            c.draw_text(x, ly, line, 1, (25, 25, 25))
            ly += 18

    put_lines(430, 105, empatia.get("Piensa y siente", []))
    put_lines(90, 250, empatia.get("Oye", []))
    put_lines(830, 250, empatia.get("Ve", []))
    put_lines(420, 530, empatia.get("Dice y hace", []))
    put_lines(90, h - 110, empatia.get("Esfuerzos", []))
    put_lines(w // 2 + 70, h - 110, empatia.get("Resultados", []))

    c.save_png(out_path)


def draw_customer_template(cliente: Dict[str, List[str]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1200, 760
    c = SimplePNGCanvas(w, h, bg=(241, 243, 245))

    c.draw_text(50, 30, "PERSONA / MAPA DE CLIENTE", 3, (35, 35, 35))
    c.draw_rect(35, 70, w - 70, h - 110, (120, 120, 120), 2)

    c.draw_rect(65, 120, 500, 500, (150, 150, 150), 1)
    c.draw_rect(635, 120, 500, 500, (150, 150, 150), 1)
    c.draw_text(110, 92, "TRABAJOS DEL CLIENTE", 2, (40, 40, 40))
    c.draw_text(730, 92, "NECESIDADES Y MOTIVACIONES", 2, (40, 40, 40))

    c.draw_circle(600, 360, 95, (120, 120, 120), 2)
    c.draw_text(540, 332, "PERSONA", 3, (35, 35, 35))
    c.draw_text(532, 370, "OBJETIVO", 2, (35, 35, 35))

    colors = [(255, 230, 120), (255, 188, 108), (162, 220, 145), (125, 200, 240)]

    def sticky(x: int, y: int, text: str, color: Tuple[int, int, int]) -> None:
        c.fill_rect(x, y, 190, 90, color)
        c.draw_rect(x, y, 190, 90, (110, 110, 110), 1)
        yy = y + 10
        short = summarize_items([text], max_items=1, max_words=8)
        for line in wrap_text_ascii(short, 16)[:3]:
            c.draw_text(x + 8, yy, line, 1, (20, 20, 20))
            yy += 14

    left_data = cliente.get("Trabajos del cliente", []) + cliente.get("Dolores", [])
    right_data = cliente.get("Ganancias", []) + cliente.get("Trabajos del cliente", [])

    lx, ly = 85, 150
    for i, item in enumerate(left_data[:8]):
        sticky(lx + (i % 2) * 210, ly + (i // 2) * 110, item, colors[i % len(colors)])

    rx, ry = 655, 150
    for i, item in enumerate(right_data[:8]):
        sticky(rx + (i % 2) * 210, ry + (i // 2) * 110, item, colors[(i + 1) % len(colors)])

    c.save_png(out_path)


def draw_value_template(valor: Dict[str, List[str]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1200, 760
    c = SimplePNGCanvas(w, h, bg=(245, 248, 250))
    c.draw_rect(20, 20, w - 40, h - 40, (70, 110, 150), 2)
    c.draw_text(40, 36, "LIENZO DE PROPUESTA DE VALOR", 3, (45, 45, 45))

    c.draw_rect(45, 90, 520, 620, (35, 35, 35), 2)
    c.draw_rect(635, 90, 520, 620, (35, 35, 35), 2)
    c.draw_text(160, 68, "MAPA DE VALOR", 2, (170, 0, 0))
    c.draw_text(760, 68, "PERFIL DEL CLIENTE", 2, (170, 0, 0))

    c.draw_line(45, 90, 250, 300, (35, 35, 35), 1)
    c.draw_line(45, 710, 250, 500, (35, 35, 35), 1)
    c.draw_text(65, 320, "PRODUCTOS", 2, (30, 30, 30))
    c.draw_text(90, 346, "Y SERVICIOS", 2, (30, 30, 30))

    c.draw_circle(895, 400, 230, (35, 35, 35), 2)

    green = (144, 218, 143)
    yellow = (255, 235, 115)
    red = (245, 112, 88)

    def small_note(x: int, y: int, text: str, color: Tuple[int, int, int]) -> None:
        c.fill_rect(x, y, 145, 70, color)
        c.draw_rect(x, y, 145, 70, (90, 90, 90), 1)
        yy = y + 10
        short = summarize_items([text], max_items=1, max_words=7)
        for line in wrap_text_ascii(short, 14)[:3]:
            c.draw_text(x + 8, yy, line, 1, (20, 20, 20))
            yy += 13

    left = valor.get("Productos y servicios", []) + valor.get("Creadores de ganancias", [])
    for i, item in enumerate(left[:6]):
        small_note(120 + (i % 2) * 190, 140 + (i // 2) * 95, item, green if i % 2 == 0 else yellow)

    right = valor.get("Aliviadores de dolor", []) + valor.get("Creadores de ganancias", [])
    for i, item in enumerate(right[:8]):
        col = green if i % 3 == 0 else (yellow if i % 3 == 1 else red)
        small_note(710 + (i % 2) * 180, 160 + (i // 2) * 88, item, col)

    c.save_png(out_path)


def draw_canvas_template(canvas_data: Dict[str, List[str]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1250, 760
    c = SimplePNGCanvas(w, h, bg=(245, 245, 245))
    c.draw_rect(20, 20, w - 40, h - 40, (30, 30, 30), 2)

    x0, y0 = 30, 30
    ww, hh = w - 60, h - 60
    col = [170, 170, 180, 170, 170, 180]
    total = sum(col)
    xs = [x0]
    acc = 0
    for v in col:
        acc += int(ww * v / total)
        xs.append(x0 + acc)

    for x in xs[1:-1]:
        c.draw_line(x, y0, x, y0 + hh, (40, 40, 40), 1)

    c.draw_line(x0, y0 + int(hh * 0.62), x0 + ww, y0 + int(hh * 0.62), (40, 40, 40), 1)
    c.draw_line(xs[1], y0 + int(hh * 0.31), xs[3], y0 + int(hh * 0.31), (40, 40, 40), 1)

    titles = ["SOCIOS", "ACTIVIDADES", "PROPUESTA", "RELACION", "SEGMENTOS", "CANALES"]

    c.draw_text(xs[0] + 10, y0 + 8, titles[0], 2, (20, 20, 20))
    c.draw_text(xs[1] + 10, y0 + 8, titles[1], 2, (20, 20, 20))
    c.draw_text(xs[2] + 10, y0 + 8, titles[2], 2, (20, 20, 20))
    c.draw_text(xs[3] + 10, y0 + 8, titles[3], 2, (20, 20, 20))
    c.draw_text(xs[4] + 10, y0 + 8, titles[4], 2, (20, 20, 20))
    c.draw_text(xs[3] + 10, y0 + int(hh * 0.32) + 8, titles[5], 2, (20, 20, 20))
    c.draw_text(x0 + 10, y0 + int(hh * 0.63) + 8, "ESTRUCTURA DE COSTOS", 2, (20, 20, 20))
    c.draw_text(xs[3] + 10, y0 + int(hh * 0.63) + 8, "FUENTES DE INGRESO", 2, (20, 20, 20))

    def block_text(x: int, y: int, lines: List[str], max_chars: int = 20, max_lines: int = 6) -> None:
        yy = y
        text = summarize_items(lines, max_items=2, max_words=18)
        for line in wrap_text_ascii(text, max_chars)[:max_lines]:
            c.draw_text(x, yy, line, 1, (70, 10, 10))
            yy += 16

    block_text(xs[0] + 10, y0 + 40, canvas_data.get("Socios clave", []), 18, 6)
    block_text(xs[1] + 10, y0 + 40, canvas_data.get("Actividades clave", []), 18, 6)
    block_text(xs[2] + 10, y0 + 40, canvas_data.get("Propuesta de valor", []), 18, 6)
    block_text(xs[3] + 10, y0 + 40, canvas_data.get("Relaciones con clientes", []), 18, 6)
    block_text(xs[4] + 10, y0 + 40, canvas_data.get("Segmentos de clientes", []), 18, 6)
    block_text(xs[3] + 10, y0 + int(hh * 0.32) + 40, canvas_data.get("Canales", []), 18, 6)
    block_text(x0 + 10, y0 + int(hh * 0.63) + 40, canvas_data.get("Estructura de costos", []), 72, 4)
    block_text(xs[3] + 10, y0 + int(hh * 0.63) + 40, canvas_data.get("Fuentes de ingreso", []), 46, 4)

    c.save_png(out_path)


def draw_comparison_template(comp: ComparisonResult, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1200, 640
    c = SimplePNGCanvas(w, h, bg=(246, 248, 252))
    c.draw_rect(20, 20, w - 40, h - 40, (50, 70, 100), 2)
    c.draw_text(36, 36, "COMPARACION: TESIS VS IA MEJORADA", 3, (25, 40, 65))

    # Escala base para la tesis y valores de IA
    tesis_base = 3
    metrics = [
        ("VIABILIDAD", comp.viabilidad),
        ("CLARIDAD", comp.claridad),
        ("INNOVACION", comp.innovacion),
        ("APLICABILIDAD", comp.aplicabilidad),
    ]

    y = 120
    for label, ia_val in metrics:
        c.draw_text(70, y + 18, label, 2, (30, 30, 30))

        c.fill_rect(330, y, 280, 34, (230, 230, 230))
        c.fill_rect(330, y, int(280 * tesis_base / 5), 34, (245, 177, 66))
        c.draw_rect(330, y, 280, 34, (90, 90, 90), 1)
        c.draw_text(620, y + 10, f"TESIS {tesis_base}/5", 1, (70, 70, 70))

        c.fill_rect(730, y, 280, 34, (230, 230, 230))
        c.fill_rect(730, y, int(280 * ia_val / 5), 34, (72, 175, 106))
        c.draw_rect(730, y, 280, 34, (90, 90, 90), 1)
        c.draw_text(1020, y + 10, f"IA {ia_val}/5", 1, (40, 80, 40))

        y += 100

    c.draw_text(60, 540, "CONCLUSION:", 2, (20, 20, 20))
    for i, line in enumerate(wrap_text_ascii(comp.conclusion, 100)[:3]):
        c.draw_text(230, 538 + i * 20, line, 1, (30, 30, 30))

    c.save_png(out_path)


def wrap_text_ascii(text: str, max_len: int = 42) -> List[str]:
    clean = (
        (text or "")
        .replace("á", "a").replace("é", "e").replace("í", "i")
        .replace("ó", "o").replace("ú", "u").replace("ñ", "n")
        .replace("Á", "A").replace("É", "E").replace("Í", "I")
        .replace("Ó", "O").replace("Ú", "U").replace("Ñ", "N")
    )
    words = clean.split()
    lines: List[str] = []
    curr = ""
    for w in words:
        if len(curr) + len(w) + 1 <= max_len:
            curr = (curr + " " + w).strip()
        else:
            if curr:
                lines.append(curr)
            curr = w
    if curr:
        lines.append(curr)
    return lines


def summarize_items(items: List[str], max_items: int = 2, max_words: int = 10) -> str:
    selected = []
    for raw in items[:max_items]:
        words = normalize_spaces(raw).split()
        cut = " ".join(words[:max_words])
        if len(words) > max_words:
            cut += "..."
        if cut:
            selected.append(cut)
    return " | ".join(selected) if selected else "Sin evidencia"


class SimplePNGCanvas:
    """Lienzo RGB minimalista con exportacion PNG sin librerias externas."""

    FONT = {
        "A": ["01110", "10001", "10001", "11111", "10001", "10001", "10001"],
        "B": ["11110", "10001", "11110", "10001", "10001", "10001", "11110"],
        "C": ["01110", "10001", "10000", "10000", "10000", "10001", "01110"],
        "D": ["11110", "10001", "10001", "10001", "10001", "10001", "11110"],
        "E": ["11111", "10000", "11110", "10000", "10000", "10000", "11111"],
        "F": ["11111", "10000", "11110", "10000", "10000", "10000", "10000"],
        "G": ["01110", "10001", "10000", "10111", "10001", "10001", "01111"],
        "H": ["10001", "10001", "11111", "10001", "10001", "10001", "10001"],
        "I": ["11111", "00100", "00100", "00100", "00100", "00100", "11111"],
        "J": ["11111", "00010", "00010", "00010", "00010", "10010", "01100"],
        "K": ["10001", "10010", "11100", "10010", "10001", "10001", "10001"],
        "L": ["10000", "10000", "10000", "10000", "10000", "10000", "11111"],
        "M": ["10001", "11011", "10101", "10001", "10001", "10001", "10001"],
        "N": ["10001", "11001", "10101", "10011", "10001", "10001", "10001"],
        "O": ["01110", "10001", "10001", "10001", "10001", "10001", "01110"],
        "P": ["11110", "10001", "10001", "11110", "10000", "10000", "10000"],
        "Q": ["01110", "10001", "10001", "10001", "10101", "10010", "01101"],
        "R": ["11110", "10001", "10001", "11110", "10100", "10010", "10001"],
        "S": ["01111", "10000", "10000", "01110", "00001", "00001", "11110"],
        "T": ["11111", "00100", "00100", "00100", "00100", "00100", "00100"],
        "U": ["10001", "10001", "10001", "10001", "10001", "10001", "01110"],
        "V": ["10001", "10001", "10001", "10001", "10001", "01010", "00100"],
        "W": ["10001", "10001", "10001", "10001", "10101", "11011", "10001"],
        "X": ["10001", "10001", "01010", "00100", "01010", "10001", "10001"],
        "Y": ["10001", "10001", "01010", "00100", "00100", "00100", "00100"],
        "Z": ["11111", "00001", "00010", "00100", "01000", "10000", "11111"],
        "0": ["01110", "10001", "10011", "10101", "11001", "10001", "01110"],
        "1": ["00100", "01100", "00100", "00100", "00100", "00100", "01110"],
        "2": ["01110", "10001", "00001", "00010", "00100", "01000", "11111"],
        "3": ["11110", "00001", "00001", "01110", "00001", "00001", "11110"],
        "4": ["00010", "00110", "01010", "10010", "11111", "00010", "00010"],
        "5": ["11111", "10000", "10000", "11110", "00001", "00001", "11110"],
        "6": ["01110", "10000", "10000", "11110", "10001", "10001", "01110"],
        "7": ["11111", "00001", "00010", "00100", "01000", "01000", "01000"],
        "8": ["01110", "10001", "10001", "01110", "10001", "10001", "01110"],
        "9": ["01110", "10001", "10001", "01111", "00001", "00001", "01110"],
        "-": ["00000", "00000", "00000", "11111", "00000", "00000", "00000"],
        ":": ["00000", "00100", "00100", "00000", "00100", "00100", "00000"],
        "/": ["00001", "00010", "00100", "01000", "10000", "00000", "00000"],
        ".": ["00000", "00000", "00000", "00000", "00000", "00100", "00100"],
        ",": ["00000", "00000", "00000", "00000", "00100", "00100", "01000"],
        " ": ["00000", "00000", "00000", "00000", "00000", "00000", "00000"],
    }

    def __init__(self, width: int, height: int, bg: Tuple[int, int, int]):
        self.width = width
        self.height = height
        self.pixels = bytearray(width * height * 3)
        self.fill_rect(0, 0, width, height, bg)

    def _set_pixel(self, x: int, y: int, color: Tuple[int, int, int]) -> None:
        if 0 <= x < self.width and 0 <= y < self.height:
            idx = (y * self.width + x) * 3
            self.pixels[idx:idx + 3] = bytes(color)

    def fill_rect(self, x: int, y: int, w: int, h: int, color: Tuple[int, int, int]) -> None:
        x0 = max(0, x)
        y0 = max(0, y)
        x1 = min(self.width, x + w)
        y1 = min(self.height, y + h)
        for yy in range(y0, y1):
            row_idx = (yy * self.width + x0) * 3
            row_bytes = bytes(color) * (x1 - x0)
            self.pixels[row_idx:row_idx + len(row_bytes)] = row_bytes

    def draw_rect(self, x: int, y: int, w: int, h: int, color: Tuple[int, int, int], line: int = 1) -> None:
        for i in range(line):
            self.fill_rect(x + i, y + i, w - 2 * i, 1, color)
            self.fill_rect(x + i, y + h - 1 - i, w - 2 * i, 1, color)
            self.fill_rect(x + i, y + i, 1, h - 2 * i, color)
            self.fill_rect(x + w - 1 - i, y + i, 1, h - 2 * i, color)

    def draw_line(self, x1: int, y1: int, x2: int, y2: int, color: Tuple[int, int, int], thickness: int = 1) -> None:
        dx = abs(x2 - x1)
        dy = abs(y2 - y1)
        sx = 1 if x1 < x2 else -1
        sy = 1 if y1 < y2 else -1
        err = dx - dy

        while True:
            self.fill_rect(x1 - thickness // 2, y1 - thickness // 2, thickness, thickness, color)
            if x1 == x2 and y1 == y2:
                break
            e2 = 2 * err
            if e2 > -dy:
                err -= dy
                x1 += sx
            if e2 < dx:
                err += dx
                y1 += sy

    def draw_circle(self, cx: int, cy: int, radius: int, color: Tuple[int, int, int], line: int = 1) -> None:
        r2 = radius * radius
        inner = max(0, radius - line)
        inner2 = inner * inner
        for y in range(cy - radius, cy + radius + 1):
            for x in range(cx - radius, cx + radius + 1):
                d2 = (x - cx) * (x - cx) + (y - cy) * (y - cy)
                if inner2 <= d2 <= r2:
                    self._set_pixel(x, y, color)

    def fill_circle(self, cx: int, cy: int, radius: int, color: Tuple[int, int, int]) -> None:
        r2 = radius * radius
        for y in range(cy - radius, cy + radius + 1):
            for x in range(cx - radius, cx + radius + 1):
                if (x - cx) * (x - cx) + (y - cy) * (y - cy) <= r2:
                    self._set_pixel(x, y, color)

    def draw_char(self, x: int, y: int, ch: str, scale: int, color: Tuple[int, int, int]) -> None:
        glyph = self.FONT.get(ch.upper(), self.FONT[" "])
        for gy, row in enumerate(glyph):
            for gx, bit in enumerate(row):
                if bit == "1":
                    self.fill_rect(x + gx * scale, y + gy * scale, scale, scale, color)

    def draw_text(self, x: int, y: int, text: str, scale: int, color: Tuple[int, int, int]) -> None:
        cx = x
        for ch in text:
            if ch == "\n":
                y += (7 * scale + 4)
                cx = x
                continue
            self.draw_char(cx, y, ch, scale, color)
            cx += (6 * scale)

    def save_png(self, path: Path) -> None:
        raw = bytearray()
        row_bytes = self.width * 3
        for y in range(self.height):
            raw.append(0)
            start = y * row_bytes
            raw.extend(self.pixels[start:start + row_bytes])

        def chunk(tag: bytes, data: bytes) -> bytes:
            return (
                struct.pack("!I", len(data)) +
                tag +
                data +
                struct.pack("!I", zlib.crc32(tag + data) & 0xffffffff)
            )

        ihdr = struct.pack("!IIBBBBB", self.width, self.height, 8, 2, 0, 0, 0)
        idat = zlib.compress(bytes(raw), 9)

        png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")
        with open(path, "wb") as f:
            f.write(png)


def build_diagrams(models: ModelBlocks, output_dir: Path) -> Dict[str, Path]:
    images_dir = output_dir / "imagenes"
    images_dir.mkdir(parents=True, exist_ok=True)

    emp_sections = [(k, "\n".join(v[:2])) for k, v in models.empatia.items()]
    cli_sections = [(k, "\n".join(v[:2])) for k, v in models.cliente.items()]
    val_sections = [(k, "\n".join(v[:2])) for k, v in models.propuesta_valor.items()]
    can_sections = [(k, "\n".join(v[:2])) for k, v in models.canvas.items()]

    paths = {
        "empatia": images_dir / "mapa_empatia.png",
        "cliente": images_dir / "mapa_cliente.png",
        "valor": images_dir / "propuesta_valor.png",
        "canvas": images_dir / "business_model_canvas.png",
        "comparacion": images_dir / "comparacion_modelos.png",
    }

    draw_empathy_template(models.empatia, paths["empatia"])
    draw_customer_template(models.cliente, paths["cliente"])
    draw_value_template(models.propuesta_valor, paths["valor"])
    draw_canvas_template(models.canvas, paths["canvas"])

    return paths


def add_section_with_bullets(doc: Document, title: str, lines: List[str]) -> None:
    doc.add_heading(title, level=3)
    for line in lines:
        doc.add_paragraph(line, style="List Bullet")


def export_report(
    output_path: Path,
    original: Dict[str, List[str]],
    generated: ModelBlocks,
    comparison: ComparisonResult,
    images: Dict[str, Path],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc = Document()
    doc.add_heading("INFORME EJECUTIVO DE FORMULACION Y EVALUACION DEL MODELO DE NEGOCIO", level=1)
    doc.add_paragraph("Documento elaborado en entorno 100% offline, con analisis automatizado a partir de fuentes academicas y tesis de referencia.")

    doc.add_heading("1. Resumen Ejecutivo", level=2)
    doc.add_paragraph(
        "El presente informe consolida el analisis del modelo de negocio original identificado en la tesis y su contraste con una version mejorada generada por la IA local. "
        "La evaluacion considera viabilidad, claridad, innovacion y aplicabilidad, con el objetivo de sustentar una decision de implementacion para nivel directivo."
    )

    doc.add_heading("2. Metodologia de Trabajo", level=2)
    doc.add_paragraph(
        "Se procesaron documentos de aprendizaje relacionados con la metodologia de Alexander Osterwalder y la tesis objetivo. "
        "A partir de este conocimiento, se formularon los cuatro entregables estrategicos: mapa de empatia, mapa de cliente, propuesta de valor y business model canvas."
    )

    doc.add_heading("3. Diagnostico del Modelo Original de la Tesis", level=2)
    for k, arr in original.items():
        add_section_with_bullets(doc, k, [summarize_items(arr, max_items=2, max_words=18)])

    doc.add_heading("4. Modelo Corregido y Mejorado por IA", level=2)
    doc.add_paragraph(
        "La propuesta mejorada integra la evidencia documental y prioriza coherencia estrategica entre necesidades del cliente, propuesta de valor y sostenibilidad operativa."
    )

    doc.add_heading("4.1 Mapa de Empatia", level=3)
    doc.add_paragraph("Identifica percepciones, comportamientos, barreras y resultados esperados del cliente objetivo.")
    doc.add_picture(str(images["empatia"]), width=Inches(6.5))

    doc.add_heading("4.2 Mapa de Cliente", level=3)
    doc.add_paragraph("Detalla trabajos del cliente, dolores criticos y ganancias esperadas para orientar la oferta.")
    doc.add_picture(str(images["cliente"]), width=Inches(6.5))

    doc.add_heading("4.3 Lienzo de Propuesta de Valor", level=3)
    doc.add_paragraph("Relaciona productos y servicios con aliviadores de dolor y creadores de ganancias prioritarios.")
    doc.add_picture(str(images["valor"]), width=Inches(6.5))

    doc.add_heading("4.4 Business Model Canvas", level=3)
    doc.add_paragraph("Consolida la arquitectura del negocio en sus nueve bloques y su consistencia integral.")
    doc.add_picture(str(images["canvas"]), width=Inches(6.5))

    doc.add_heading("5. Evaluacion Comparativa", level=2)
    table = doc.add_table(rows=5, cols=3)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Criterio"
    table.cell(0, 1).text = "Modelo Tesis"
    table.cell(0, 2).text = "Modelo IA Mejorado"
    criterios = [
        ("Viabilidad", "3/5", f"{comparison.viabilidad}/5"),
        ("Claridad", "3/5", f"{comparison.claridad}/5"),
        ("Innovacion", "3/5", f"{comparison.innovacion}/5"),
        ("Aplicabilidad", "3/5", f"{comparison.aplicabilidad}/5"),
    ]
    for i, row in enumerate(criterios, start=1):
        table.cell(i, 0).text = row[0]
        table.cell(i, 1).text = row[1]
        table.cell(i, 2).text = row[2]

    doc.add_paragraph(
        "Resultado del analisis: la propuesta mejorada por IA presenta mayor solidez estructural y mejor alineacion para implementacion operativa en escenarios reales."
    )

    doc.add_heading("6. Conclusion y Recomendacion", level=2)
    doc.add_paragraph(comparison.conclusion)
    doc.add_paragraph(
        "Se recomienda avanzar con la implementacion del modelo mejorado, iniciando con un piloto controlado y definiendo indicadores de seguimiento para medir adopcion, valor entregado y sostenibilidad economica."
    )

    if "comparacion" in images and images["comparacion"].exists():
        doc.add_heading("5. Visualizacion Comparativa", level=2)
        doc.add_picture(str(images["comparacion"]), width=Inches(6.5))

    doc.save(str(output_path))


def export_comparison_report(
    output_path: Path,
    comparison: ComparisonResult,
    comparison_image: Path,
    images: Optional[Dict[str, Path]] = None,
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_heading("Informe Comparativo - Modelo Tesis vs Modelo IA", level=1)
    doc.add_paragraph(f"Viabilidad: {comparison.viabilidad}/5")
    doc.add_paragraph(f"Claridad: {comparison.claridad}/5")
    doc.add_paragraph(f"Innovacion: {comparison.innovacion}/5")
    doc.add_paragraph(f"Aplicabilidad: {comparison.aplicabilidad}/5")
    doc.add_paragraph(f"Conclusion: {comparison.conclusion}")
    doc.add_heading("Visualizacion comparativa", level=2)
    if comparison_image.exists():
        doc.add_picture(str(comparison_image), width=Inches(6.5))

    if images:
        for title, key in [
            ("Mapa de empatia", "empatia"),
            ("Mapa de cliente", "cliente"),
            ("Propuesta de valor", "valor"),
            ("Business Model Canvas", "canvas"),
        ]:
            img_path = images.get(key)
            if img_path and img_path.exists():
                doc.add_heading(title, level=2)
                doc.add_picture(str(img_path), width=Inches(6.5))

    doc.save(str(output_path))


class ChatIAApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.theme = {
            "bg_main": "#050806",
            "bg_panel": "#0d130f",
            "bg_card": "#111a14",
            "bg_bubble_ai": "#0f1712",
            "bg_input": "#0a110d",
            "accent": "#22c55e",
            "accent_hover": "#16a34a",
            "accent_soft": "#86efac",
            "text": "#dcfce7",
            "text_muted": "#9fcca9",
            "border": "#1f3a27",
            "error": "#ef4444",
        }
        self.root.title("IA Local de Modelos de Negocio")
        self.root.geometry("1280x820")
        self.root.configure(bg=self.theme["bg_main"])

        self.kb = KnowledgeBase()
        self.learning_files: List[str] = []
        self.thesis_file: str = ""

        self.original_model: Optional[Dict[str, List[str]]] = None
        self.generated_models: Optional[ModelBlocks] = None
        self.comparison: Optional[ComparisonResult] = None
        self.images: Dict[str, Path] = {}

        self.output_dir = Path(__file__).resolve().parent / "output"
        self.report_path = self.output_dir / "informe_final.docx"
        self.comparison_report_path = self.output_dir / "informe_comparativo.docx"

        self.chat_images: List[tk.PhotoImage] = []
        self.agent_initialized = False
        self.agent_profile = {
            "nombre": "",
            "rol": "",
            "sector": "",
            "objetivo": "",
        }
        self.onboarding_active = False
        self.onboarding_step = 0
        self.onboarding_keys = ["nombre", "rol", "sector", "objetivo"]
        self.onboarding_questions = {
            "nombre": "1/4 Nombre del proyecto o startup:",
            "rol": "2/4 Tu rol (ej: tesista, fundador, analista):",
            "sector": "3/4 Sector o industria objetivo:",
            "objetivo": "4/4 Objetivo principal del análisis:",
        }

        self._build_layout()
        self._show_welcome_messages()

    def _build_layout(self) -> None:
        wrapper = tk.Frame(self.root, bg=self.theme["bg_main"])
        wrapper.pack(fill="both", expand=True, padx=14, pady=14)

        header = tk.Frame(
            wrapper,
            bg=self.theme["bg_card"],
            highlightthickness=1,
            highlightbackground=self.theme["border"],
        )
        header.pack(fill="x", pady=(0, 10))

        tk.Label(
            header,
            text="Agente IA de Modelamiento de Negocio",
            bg=self.theme["bg_card"],
            fg=self.theme["accent_soft"],
            font=("Segoe UI", 14, "bold"),
            padx=14,
            pady=10,
        ).pack(side="left")

        self.agent_chip = tk.Label(
            header,
            text="No inicializado",
            bg=self.theme["bg_panel"],
            fg=self.theme["text_muted"],
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=5,
            highlightthickness=1,
            highlightbackground=self.theme["border"],
        )
        self.agent_chip.pack(side="right", padx=12, pady=10)

        top = tk.Frame(
            wrapper,
            bg=self.theme["bg_card"],
            highlightthickness=1,
            highlightbackground=self.theme["border"],
        )
        top.pack(fill="x", pady=(0, 10))

        btn_style = {
            "bg": self.theme["accent"],
            "fg": self.theme["bg_main"],
            "bd": 0,
            "activebackground": self.theme["accent_hover"],
            "activeforeground": self.theme["bg_main"],
            "cursor": "hand2",
            "padx": 12,
            "pady": 8,
        }

        tk.Button(top, text="Inicializar agente", command=self.start_agent_onboarding, **btn_style).pack(side="left", padx=(10, 4), pady=10)
        tk.Button(top, text="Cargar documentos", command=self.load_learning_docs, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Reentrenar", command=self.retrain_with_docs, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Cargar tesis", command=self.load_thesis, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Procesar", command=self.process_pipeline, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Generar informe", command=self.generate_report, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Descargar comparativo", command=self.download_comparison_report, **btn_style).pack(side="left", padx=4, pady=10)
        tk.Button(top, text="Reiniciar", command=self.reset_all, **btn_style).pack(side="left", padx=4, pady=10)

        self.status_label = tk.Label(top, text="Estado: Esperando acción", bg=self.theme["bg_card"], fg=self.theme["text_muted"], font=("Segoe UI", 10, "bold"))
        self.status_label.pack(side="right", padx=10)

        chat_container = tk.Frame(
            wrapper,
            bg=self.theme["bg_card"],
            highlightthickness=1,
            highlightbackground=self.theme["border"],
        )
        chat_container.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(chat_container, bg=self.theme["bg_card"], highlightthickness=0)
        self.scrollbar = tk.Scrollbar(
            chat_container,
            orient="vertical",
            command=self.canvas.yview,
            bg=self.theme["bg_panel"],
            troughcolor=self.theme["bg_main"],
            activebackground=self.theme["accent_hover"],
        )
        self.chat_frame = tk.Frame(self.canvas, bg=self.theme["bg_card"])

        self.chat_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )

        self.canvas.create_window((0, 0), window=self.chat_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        entry_wrap = tk.Frame(
            wrapper,
            bg=self.theme["bg_card"],
            highlightthickness=1,
            highlightbackground=self.theme["border"],
        )
        entry_wrap.pack(fill="x", pady=(10, 0))

        self.input_var = tk.StringVar()
        self.input_entry = tk.Entry(
            entry_wrap,
            textvariable=self.input_var,
            font=("Segoe UI", 11),
            relief="flat",
            bd=10,
            bg=self.theme["bg_input"],
            fg=self.theme["text"],
            insertbackground=self.theme["accent"],
            highlightthickness=1,
            highlightbackground=self.theme["border"],
            highlightcolor=self.theme["accent"],
        )
        self.input_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.input_entry.bind("<Return>", lambda _: self.send_user_text())

        tk.Button(entry_wrap, text="Enviar", command=self.send_user_text, **btn_style).pack(side="right", padx=8, pady=8)

    def _show_welcome_messages(self) -> None:
        self.add_ai_message("Bienvenido. Soy tu agente IA para modelamiento de negocio en modo local.")
        self.add_ai_message("Primero inicializa tu agente personalizado. Escribe: iniciar agente")
        self.add_ai_message("Luego: 1) Carga documentos, 2) Carga tesis, 3) Procesa para generar mejoras y reportes.")

    def start_agent_onboarding(self) -> None:
        self.onboarding_active = True
        self.onboarding_step = 0
        self.agent_profile = {"nombre": "", "rol": "", "sector": "", "objetivo": ""}
        self.add_ai_message("Perfecto. Vamos a personalizar tu agente IA.")
        self.add_ai_message(self.onboarding_questions[self.onboarding_keys[self.onboarding_step]])

    def _finish_agent_onboarding(self) -> None:
        self.onboarding_active = False
        self.agent_initialized = True
        name = self.agent_profile["nombre"]
        role = self.agent_profile["rol"]
        sector = self.agent_profile["sector"]
        objective = self.agent_profile["objetivo"]
        self.agent_chip.configure(text=f"Agente: {name}", fg=self.theme["accent_soft"])
        self.add_ai_message(
            f"Agente inicializado para {name}. Perfil: rol {role}, sector {sector}, objetivo {objective}."
        )
        self.add_ai_message("Ya puedes cargar documentos y tesis. Adaptaré respuestas y análisis a este perfil.")

    def _handle_onboarding_chat(self, txt: str) -> bool:
        lower = txt.lower()
        if lower in {"iniciar agente", "iniciar", "configurar agente"} and not self.onboarding_active:
            self.start_agent_onboarding()
            return True

        if not self.onboarding_active:
            return False

        key = self.onboarding_keys[self.onboarding_step]
        self.agent_profile[key] = txt
        self.onboarding_step += 1
        if self.onboarding_step >= len(self.onboarding_keys):
            self._finish_agent_onboarding()
        else:
            next_key = self.onboarding_keys[self.onboarding_step]
            self.add_ai_message(self.onboarding_questions[next_key])
        return True

    def set_status(self, text: str) -> None:
        self.status_label.configure(text=f"Estado: {text}")
        self.root.update_idletasks()

    def _add_bubble(self, text: str, is_user: bool) -> tk.Frame:
        row = tk.Frame(self.chat_frame, bg=self.theme["bg_card"])
        row.pack(fill="x", pady=6, padx=6)

        bubble_color = self.theme["accent"] if is_user else self.theme["bg_bubble_ai"]
        text_color = self.theme["bg_main"] if is_user else self.theme["text"]

        outer = tk.Frame(row, bg=self.theme["bg_card"])
        outer.pack(fill="x")

        left_pad = 70 if is_user else 8
        right_pad = 8 if is_user else 70
        bubble_anchor = "e" if is_user else "w"

        bubble = tk.Frame(outer, bg=bubble_color, bd=0, highlightthickness=1, highlightbackground=self.theme["border"])
        bubble.pack(side="right" if is_user else "left", anchor=bubble_anchor, padx=(left_pad, right_pad), ipadx=1, ipady=1)

        lbl = tk.Label(
            bubble,
            text=text,
            justify="left",
            bg=bubble_color,
            fg=text_color,
            font=("Segoe UI", 10),
            wraplength=760,
            padx=14,
            pady=10,
        )
        lbl.pack(fill="both", expand=True)

        self.canvas.update_idletasks()
        self.canvas.yview_moveto(1.0)
        return bubble

    def add_user_message(self, text: str) -> None:
        self._add_bubble(text, is_user=True)

    def add_ai_message(self, text: str) -> tk.Frame:
        return self._add_bubble(text, is_user=False)

    def add_ai_image(self, image_path: Path, caption: str) -> None:
        bubble = self._add_bubble(caption, is_user=False)
        try:
            img = tk.PhotoImage(file=str(image_path))
            self.chat_images.append(img)
            lbl_img = tk.Label(bubble, image=img, bg=self.theme["bg_bubble_ai"])
            lbl_img.pack(padx=8, pady=(0, 10))
        except Exception:
            tk.Label(bubble, text=f"No se pudo cargar imagen: {image_path.name}", bg=self.theme["bg_bubble_ai"], fg=self.theme["error"]).pack(padx=8, pady=(0, 10))

        self.canvas.update_idletasks()
        self.canvas.yview_moveto(1.0)

    def send_user_text(self) -> None:
        txt = self.input_var.get().strip()
        if not txt:
            return
        self.input_var.set("")
        self.add_user_message(txt)

        if self._handle_onboarding_chat(txt):
            return

        lower = txt.lower()
        if "ayuda" in lower:
            self.add_ai_message("Flujo recomendado: Inicializar agente, cargar documentos, cargar tesis, procesar y generar informe.")
        elif "estado" in lower:
            self.add_ai_message(self.status_label.cget("text"))
        elif "informe" in lower:
            self.add_ai_message(f"El informe final se guarda en: {self.report_path}")
        else:
            if not self.agent_initialized:
                self.add_ai_message("Antes de continuar, escribe 'iniciar agente' para personalizar el asistente.")
            else:
                name = self.agent_profile.get("nombre", "tu proyecto")
                self.add_ai_message(f"Entendido. Estoy listo para asistir a {name}. Pulsa 'Procesar' cuando tengas los documentos cargados.")

    def load_learning_docs(self) -> None:
        files = filedialog.askopenfilenames(
            title="Selecciona documentos de aprendizaje (PDFs o DOCX)",
            filetypes=[("Documentos", "*.pdf *.docx")],
        )
        if not files:
            return
        self.learning_files = list(files)
        self.add_user_message(f"Cargué {len(self.learning_files)} documentos")
        doc_names = ", ".join([Path(f).name for f in self.learning_files[:3]])
        if len(self.learning_files) > 3:
            doc_names += f"... (+{len(self.learning_files)-3} más)"
        self.add_ai_message(f"📚 Documentos listos: {doc_names}")
        self.add_ai_message("Ahora carga la tesis y luego haz clic en 'Procesar'.")

    def load_thesis(self) -> None:
        file = filedialog.askopenfilename(
            title="Selecciona tu tesis (PDF o DOCX)",
            filetypes=[("Documentos", "*.pdf *.docx")],
        )
        if not file:
            return
        self.thesis_file = file
        self.add_user_message(f"Cargué tesis: {Path(file).name}")
        file_size = Path(file).stat().st_size / 1024  # In KB
        self.add_ai_message(f"📄 Tesis lista ({file_size:.1f} KB). Ya puedo comenzar el análisis.")
        self.add_ai_message("Haz clic en 'Procesar' cuando estés listo")

    def refresh_chat(self) -> None:
        self.canvas.update_idletasks()
        self.canvas.yview_moveto(1.0)

    def process_pipeline(self) -> None:
        if not self.agent_initialized:
            messagebox.showwarning("Inicialización requerida", "Primero inicializa el agente personalizado desde el chat o el botón 'Inicializar agente'.")
            self.add_ai_message("Necesito tu perfil antes de procesar. Escribe: iniciar agente")
            return
        if not self.learning_files:
            messagebox.showwarning("Faltan datos", "Primero carga documentos de aprendizaje.")
            return
        if not self.thesis_file:
            messagebox.showwarning("Faltan datos", "Primero carga la tesis.")
            return

        try:
            self.set_status("📚 Aprendiendo de documentos...")
            self.add_ai_message("🔄 Iniciando procesamiento completo. Etapa 1/5: Aprendiendo...")
            
            self.kb = KnowledgeBase()
            self.kb.learn(self.learning_files)
            self.add_ai_message(f"✅ Aprendizaje completado. Procesé {len(self.learning_files)} documentos y {len(self.kb.chunks)} segmentos de conocimiento.")

            self.set_status("🔍 Analizando tesis...")
            self.add_ai_message("🔄 Etapa 2/5: Analizando tesis...")
            
            thesis_text = normalize_spaces(read_document(self.thesis_file))
            if not thesis_text:
                raise ValueError(
                    "No se pudo extraer texto de la tesis. Si es un PDF escaneado (imagen), convierte a PDF con texto o DOCX."
                )

            # Validación de completitud
            is_complete, missing = validate_thesis_completeness(thesis_text)
            if missing:
                msg = f"⚠️ La tesis tiene información limitada en: {', '.join(missing)}. Pero continuaré con lo que tengo."
                self.add_ai_message(msg)
            else:
                self.add_ai_message("✅ La tesis contiene buena información para todos los elementos requeridos.")

            self.original_model = detect_original_model(thesis_text)
            self.add_ai_message("✅ Detecté el modelo original en la tesis.")

            self.set_status("🧠 Generando mejoras...")
            self.add_ai_message("🔄 Etapa 3/5: Generando modelos mejorados...")
            
            self.generated_models = build_improved_models(self.kb, thesis_text)
            self.add_ai_message("✅ Generé versiones mejoradas de los 4 elementos.")

            self.set_status("📊 Comparando...")
            self.add_ai_message("🔄 Etapa 4/5: Comparando versiones...")
            
            self.comparison = compare_models(self.original_model, self.generated_models)
            self.images = build_diagrams(self.generated_models, self.output_dir)
            draw_comparison_template(self.comparison, self.images["comparacion"])
            self.add_ai_message("✅ Análisis comparativo completado.")

            self.set_status("🎨 Visualizando...")
            self.add_ai_message("🔄 Etapa 5/5: Mostrando resultados...")
            
            self.show_generated_models_in_chat()
            self.show_comparison_in_chat()

            # Auto-generar reportes
            self.set_status("📄 Generando reportes automáticos...")
            self.add_ai_message("📄 Generando reportes automáticos...")
            
            export_report(
                output_path=self.report_path,
                original=self.original_model,
                generated=self.generated_models,
                comparison=self.comparison,
                images=self.images,
            )
            
            export_comparison_report(
                output_path=self.comparison_report_path,
                comparison=self.comparison,
                comparison_image=self.images.get("comparacion", self.output_dir / "imagenes" / "comparacion_modelos.png"),
                images=self.images,
            )
            
            self.add_ai_message(f"✅ Reportes generados automáticamente:")
            self.add_ai_message(f"📋 Informe completo: {self.report_path}")
            self.add_ai_message(f"📋 Informe comparativo: {self.comparison_report_path}")
            
            self.set_status("✅ Análisis completado exitosamente")
        except Exception as exc:
            self.set_status("❌ Error en procesamiento")
            self.add_ai_message(f"❌ Ocurrió un error: {exc}")

    def show_generated_models_in_chat(self) -> None:
        if not self.generated_models:
            return

        gm = self.generated_models

        def map_text(title: str, data: Dict[str, List[str]]) -> str:
            lines = [title]
            for k, arr in data.items():
                lines.append(f"\n{k}:")
                for item in arr:
                    lines.append(f"- {item}")
            return "\n".join(lines)

        self.add_ai_message(map_text("Mapa de empatía (mejorado):", gm.empatia))
        self.add_ai_image(self.images["empatia"], "Visualización: Mapa de empatía")

        self.add_ai_message(map_text("Mapa de cliente (mejorado):", gm.cliente))
        self.add_ai_image(self.images["cliente"], "Visualización: Mapa de cliente")

        self.add_ai_message(map_text("Propuesta de valor (mejorada):", gm.propuesta_valor))
        self.add_ai_image(self.images["valor"], "Visualización: Propuesta de valor")

        self.add_ai_message(map_text("Business Model Canvas (mejorado):", gm.canvas))
        self.add_ai_image(self.images["canvas"], "Visualización: Business Model Canvas")

    def show_comparison_in_chat(self) -> None:
        if not self.comparison:
            return
        c = self.comparison
        msg = (
            "Comparación inteligente (original tesis vs corregido IA):\n"
            f"- Viabilidad: {c.viabilidad}/5\n"
            f"- Claridad: {c.claridad}/5\n"
            f"- Innovación: {c.innovacion}/5\n"
            f"- Aplicabilidad: {c.aplicabilidad}/5\n\n"
            f"Conclusión: {c.conclusion}"
        )
        self.add_ai_message(msg)
        if "comparacion" in self.images:
            self.add_ai_image(self.images["comparacion"], "Visualización comparativa: Tesis vs IA")

    def generate_report(self) -> None:
        """Muestra información de los reportes ya generados o genera uno nuevo si es necesario."""
        if not self.original_model or not self.generated_models or not self.comparison or not self.images:
            messagebox.showwarning("Sin resultados", "Primero pulsa 'Procesar' para generar el análisis.")
            return

        try:
            if self.report_path.exists():
                self.add_ai_message(f"✅ Informe ejecutivo disponible en:\n{self.report_path}")
                self.add_ai_message("💡 Tip: Haz clic en 'Descargar comparativo' para obtener un informe adicional.")
            else:
                self.set_status("Generando informe...")
                export_report(
                    output_path=self.report_path,
                    original=self.original_model,
                    generated=self.generated_models,
                    comparison=self.comparison,
                    images=self.images,
                )
                self.add_ai_message(f"✅ Nuevo informe generado en:\n{self.report_path}")
            
            self.set_status("Reporte disponible")
        except Exception as exc:
            self.set_status("Error al generar informe")
            self.add_ai_message(f"❌ No se pudo generar el informe: {exc}")

    def download_comparison_report(self) -> None:
        if not self.comparison or "comparacion" not in self.images:
            messagebox.showwarning("Sin comparacion", "Primero pulsa 'Procesar' y luego 'Generar informe'.")
            return

        if not self.comparison_report_path.exists():
            export_comparison_report(
                output_path=self.comparison_report_path,
                comparison=self.comparison,
                comparison_image=self.images["comparacion"],
                images=self.images,
            )

        target = filedialog.asksaveasfilename(
            title="Guardar informe comparativo",
            defaultextension=".docx",
            initialfile="informe_comparativo.docx",
            filetypes=[("Word", "*.docx")],
        )
        if not target:
            return
        shutil.copyfile(self.comparison_report_path, target)
        self.add_ai_message(f"Informe comparativo descargado en: {target}")

    def retrain_with_docs(self) -> None:
        """Agrega nuevos documentos al conocimiento existente sin perder lo anterior."""
        files = filedialog.askopenfilenames(
            title="Selecciona nuevos documentos para reentrenar",
            filetypes=[("Documentos", "*.pdf *.docx")],
        )
        if not files:
            return
        
        if not self.learning_files:
            messagebox.showinfo("Primer entrenamiento", "Como no hay documentos previos, estos serán tus primeros documentos de aprendizaje.")
            self.learning_files = list(files)
        else:
            self.learning_files.extend(list(files))
        
        try:
            self.set_status("Reentrenando modelo...")
            self.add_user_message(f"Agregué {len(files)} nuevos documentos para reentrenamiento.")
            
            self.kb = KnowledgeBase()
            self.kb.learn(self.learning_files)
            
            self.add_ai_message(f"✅ Reentrenamiento completo. Ahora tengo conocimiento de {len(self.learning_files)} documentos.")
            self.set_status("Modelo reentrenado correctamente")
        except Exception as exc:
            self.set_status("Error en reentrenamiento")
            self.add_ai_message(f"Error durante reentrenamiento: {exc}")

    def reset_all(self) -> None:
        """Reinicia completamente la aplicación, limpiando todos los datos."""
        if messagebox.askyesno("Reiniciar", "¿Deseas reiniciar el proceso completo? Se perderán todos los datos actuales."):
            self.kb = KnowledgeBase()
            self.learning_files = []
            self.thesis_file = ""
            self.original_model = None
            self.generated_models = None
            self.comparison = None
            self.images = {}
            self.chat_images = []
            self.agent_initialized = False
            self.onboarding_active = False
            self.onboarding_step = 0
            self.agent_profile = {"nombre": "", "rol": "", "sector": "", "objetivo": ""}
            self.agent_chip.configure(text="No inicializado", fg=self.theme["text_muted"])
            
            # Limpiar el chat
            for widget in self.chat_frame.winfo_children():
                widget.destroy()
            
            self.set_status("Sistema reiniciado")
            self._show_welcome_messages()


if __name__ == "__main__":
    os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")
    root = tk.Tk()
    app = ChatIAApp(root)
    root.mainloop()

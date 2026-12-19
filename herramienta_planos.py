"""Reconstrucción de la herramienta de lectura de planos (Tododren).

AVISO: el código original se quedó en la empresa. Esta es una reconstrucción con
la misma arquitectura, hecha para explicarla y modificarla. Se prueba con datos
inventados (ejemplo/plano_ejemplo.pdf y ejemplo/productos.xlsx).

Flujo (sin LLM: solo OCR y reglas en Python):
  1. PDF del plano  ->  una imagen por página (resolución configurable con --dpi)
  2. Tesseract OCR  ->  palabras con su posición y confianza
  3. Busca códigos de producto (TD-XXX) y largos (L=12.5 m) en el texto
  4. Cruza contra la base de productos en Excel
  5. Entrega: Excel con productos y cantidades + imágenes del plano marcado

Uso:
  python herramienta_planos.py ejemplo/plano_ejemplo.pdf ejemplo/productos.xlsx
  python herramienta_planos.py PLANO.pdf PRODUCTOS.xlsx --dpi 480 --salida resultado
"""
import argparse, os, re, sys, time
from collections import defaultdict

import pytesseract
from PIL import Image, ImageDraw
from openpyxl import Workbook, load_workbook

# En Windows, si Tesseract no está en el PATH, usa la ruta de instalación por defecto.
_RUTA_WIN = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
if os.name == "nt" and os.path.exists(_RUTA_WIN):
    pytesseract.pytesseract.tesseract_cmd = _RUTA_WIN
_IDIOMA = None
def idioma_ocr():
    """spa+eng si está instalado el español; si no, solo inglés (los códigos se leen igual)."""
    global _IDIOMA
    if _IDIOMA is None:
        _IDIOMA = "spa+eng" if "spa" in pytesseract.get_languages(config="") else "eng"
    return _IDIOMA

PATRON_CODIGO = re.compile(r"^TD-[A-Z0-9]{1,5}$")
PATRON_LARGO = re.compile(r"L\s*=\s*(\d+(?:[.,]\d+)?)")
CONF_MINIMA = 60          # debajo de esto, la lectura se marca para revisión


# ---------- 1. PDF a imágenes ----------
def pdf_a_imagenes(ruta_pdf, dpi):
    try:                                   # PyMuPDF: no necesita programas externos (recomendado en Windows)
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        doc = fitz.open(ruta_pdf)
        return [Image.frombytes("RGB", (p.width, p.height), p.samples)
                for p in (pag.get_pixmap(dpi=dpi) for pag in doc)]
    except ImportError:                    # pdf2image: necesita Poppler instalado
        from pdf2image import convert_from_path
        return convert_from_path(ruta_pdf, dpi=dpi)


# ---------- 2. OCR ----------
def leer_pagina(imagen):
    """Devuelve las líneas del plano: cada una con sus palabras, posición y confianza.
    --psm 6 lee la página como un bloque de texto; en las pruebas fue el modo más preciso."""
    d = pytesseract.image_to_data(imagen, lang=idioma_ocr(), config="--psm 6",
                                  output_type=pytesseract.Output.DICT)
    lineas = defaultdict(list)
    for i, txt in enumerate(d["text"]):
        txt = txt.strip()
        if not txt:
            continue
        clave = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
        lineas[clave].append({"texto": txt, "conf": float(d["conf"][i]),
                              "caja": (d["left"][i], d["top"][i],
                                       d["left"][i] + d["width"][i], d["top"][i] + d["height"][i])})
    return list(lineas.values())


# ---------- 3. Buscar códigos y largos ----------
def normalizar_codigo(txt):
    """Corrige confusiones típicas del OCR en los códigos."""
    t = txt.upper().strip(".,;:()|")
    t = t.replace("—", "-").replace("–", "-")
    t = re.sub(r"(?<=\d)O", "0", t)        # TD-R6O -> TD-R60 (letra O leída en lugar de cero)
    return t

PATRON_SOSPECHOSO = re.compile(r"^[TI1l][DO0]\W?[A-Z0-9]")   # parece TD-... pero mal leído (ID-T6, TDT6, T0-R60)

def extraer_hallazgos(lineas, pagina):
    """Un hallazgo por cada código encontrado. Si en la misma línea hay L=..., se toma como largo.
    Además devuelve 'sospechosos': lo que parece un código o un largo pero no se pudo leer bien."""
    hallazgos = []
    for palabras in lineas:
        texto_linea = " ".join(p["texto"] for p in palabras)
        m_largo = PATRON_LARGO.search(texto_linea)
        largo = float(m_largo.group(1).replace(",", ".")) if m_largo else None
        codigos_en_linea = 0
        for p in palabras:
            cod = normalizar_codigo(p["texto"])
            if PATRON_CODIGO.match(cod):
                codigos_en_linea += 1
                hallazgos.append({"tipo": "codigo", "pagina": pagina, "codigo": cod, "largo": largo,
                                  "conf": p["conf"], "caja": p["caja"], "linea": texto_linea})
            elif PATRON_SOSPECHOSO.match(cod) and not PATRON_LARGO.match(cod):
                hallazgos.append({"tipo": "sospechoso", "pagina": pagina, "codigo": cod, "largo": None,
                                  "conf": p["conf"], "caja": p["caja"], "linea": texto_linea,
                                  "motivo": "Parece un código pero no se leyó completo"})
        if largo is not None and codigos_en_linea == 0:       # segunda red: largo sin código
            caja = next(p["caja"] for p in palabras if PATRON_LARGO.search(p["texto"]))
            hallazgos.append({"tipo": "sospechoso", "pagina": pagina, "codigo": "?", "largo": largo,
                              "conf": 0.0, "caja": caja, "linea": texto_linea,
                              "motivo": f"Largo L={largo} sin código válido en la misma línea"})
    return hallazgos


# ---------- 4. Cruzar contra la base ----------
def cargar_productos(ruta_xlsx):
    ws = load_workbook(ruta_xlsx, read_only=True).active
    filas = list(ws.iter_rows(values_only=True))
    enc = [str(h).strip().lower() for h in filas[0]]
    return {str(f[enc.index("codigo")]).strip().upper(): dict(zip(enc, f)) for f in filas[1:] if f[0]}

def consolidar(hallazgos, productos):
    resumen, revisar = {}, []
    for h in hallazgos:
        if h.get("tipo") == "sospechoso":
            revisar.append(h)
            continue
        prod = productos.get(h["codigo"])
        if not prod:
            revisar.append({**h, "motivo": "Código no existe en la base de productos"})
            continue
        if h["conf"] < CONF_MINIMA:
            revisar.append({**h, "motivo": f"Lectura con confianza baja ({h['conf']:.0f})"})
        r = resumen.setdefault(h["codigo"], {"codigo": h["codigo"], "descripcion": prod["descripcion"],
                                             "unidad": prod["unidad"], "cantidad": 0.0,
                                             "precio_unitario": prod.get("precio_unitario"),
                                             "paginas": set()})
        if prod["unidad"] == "m":
            if h["largo"] is None:
                revisar.append({**h, "motivo": "Producto por metro sin largo (L=) en la etiqueta"})
            else:
                r["cantidad"] += h["largo"]
        else:
            r["cantidad"] += 1
        r["paginas"].add(h["pagina"])
    return sorted(resumen.values(), key=lambda r: r["codigo"]), revisar


# ---------- 5. Salidas ----------
def guardar_excel(resumen, revisar, ruta, tiempos):
    wb = Workbook(); ws = wb.active; ws.title = "Productos"
    ws.append(["codigo", "descripcion", "unidad", "cantidad", "precio_unitario", "importe", "paginas"])
    for r in resumen:
        importe = round(r["cantidad"] * r["precio_unitario"], 2) if r["precio_unitario"] else None
        ws.append([r["codigo"], r["descripcion"], r["unidad"], round(r["cantidad"], 2),
                   r["precio_unitario"], importe, ", ".join(map(str, sorted(r["paginas"])))])
    ws2 = wb.create_sheet("Revisar")
    ws2.append(["pagina", "codigo leido", "motivo", "confianza", "texto de la linea"])
    for v in revisar:
        ws2.append([v["pagina"], v["codigo"], v["motivo"], round(v["conf"]), v["linea"]])
    ws3 = wb.create_sheet("Tiempos")
    ws3.append(["etapa", "segundos"])
    for k, s in tiempos.items(): ws3.append([k, round(s, 2)])
    wb.save(ruta)

def marcar_imagen(imagen, hallazgos, productos, ruta):
    img = imagen.convert("RGB"); dib = ImageDraw.Draw(img)
    for h in hallazgos:
        ok = h.get("tipo") == "codigo" and h["codigo"] in productos and h["conf"] >= CONF_MINIMA
        color = (0, 160, 0) if ok else (220, 0, 0)          # verde = encontrado, rojo = revisar
        x0, y0, x1, y1 = h["caja"]; m = max(4, (y1 - y0) // 3)
        dib.rectangle((x0 - m, y0 - m, x1 + m, y1 + m), outline=color, width=max(2, m // 2))
    img.save(ruta, quality=85)


def main():
    ap = argparse.ArgumentParser(description="Lee un plano en PDF y cuenta productos de la base.")
    ap.add_argument("pdf"); ap.add_argument("productos")
    ap.add_argument("--dpi", type=int, default=200, help="resolución de cada página (default 200)")
    ap.add_argument("--salida", default="resultado")
    a = ap.parse_args()
    os.makedirs(a.salida, exist_ok=True)
    t = {}; t0 = time.perf_counter()

    imagenes = pdf_a_imagenes(a.pdf, a.dpi); t["1. PDF a imagenes"] = time.perf_counter() - t0
    productos = cargar_productos(a.productos)

    t1 = time.perf_counter(); hallazgos, por_pagina = [], []
    for n, img in enumerate(imagenes, start=1):
        h = extraer_hallazgos(leer_pagina(img), n)
        hallazgos += h; por_pagina.append(h)
    t["2-3. OCR y busqueda"] = time.perf_counter() - t1

    t2 = time.perf_counter()
    resumen, revisar = consolidar(hallazgos, productos)
    for n, (img, h) in enumerate(zip(imagenes, por_pagina), start=1):
        marcar_imagen(img, h, productos, os.path.join(a.salida, f"pagina_{n}_marcada.jpg"))
    t["4-5. Cruce y salidas"] = time.perf_counter() - t2
    t["TOTAL"] = time.perf_counter() - t0
    guardar_excel(resumen, revisar, os.path.join(a.salida, "resultado.xlsx"), t)

    print(f"\n{len(imagenes)} paginas a {a.dpi} dpi ({imagenes[0].size[0]}x{imagenes[0].size[1]} px)")
    print(f"{'CODIGO':8} {'CANTIDAD':>9} {'UNIDAD':6} DESCRIPCION")
    for r in resumen:
        print(f"{r['codigo']:8} {r['cantidad']:>9.2f} {r['unidad']:6} {r['descripcion']}")
    if revisar:
        print(f"\nREVISAR ({len(revisar)}):")
        for v in revisar: print(f"  pag {v['pagina']}  {v['codigo']:8} {v['motivo']}")
    print("\nTiempos: " + " | ".join(f"{k}: {s:.1f}s" for k, s in t.items()))
    print(f"Salida en: {a.salida}/  (resultado.xlsx y paginas marcadas)")

if __name__ == "__main__":
    main()

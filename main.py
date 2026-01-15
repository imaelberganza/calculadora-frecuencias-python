# CalcularTabla_FrecuenciasDos.py
# ------------------------------------------------------------
# Capa de negocio: calcula tabla de frecuencias (agrupado/no),
# media, varianza poblacional, desviación y asimetría g1.
# Devuelve estructuras listas para UI (Treeview) y PDF.
# ------------------------------------------------------------

# app_tablas_vista_final_compacto.py
# --------------------------------------------------------------------------------------
# GUI (Tkinter) para cargar datos TXT/XLSX, calcular tabla de frecuencias y exportar PDF.
# Incluye:
# - Membrete UMG (texto + logo) y línea separadora.
# - Contenido libre opcional.
# - Para AGRUPADOS: K, R, A + tabla y fórmulas.
# - Para NO AGRUPADOS: tabla "tipo Excel" (x, f, Fr, Fr%, F. Acum, x·f, x−μ, (x−μ)², f(x−μ)²,
#   (x−μ)³, f(x−μ)³, fila Totales) y fórmulas μ, σ², σ, g₁.

from __future__ import annotations

from glob import glob1
import os


import os, re, math, hashlib, shutil, tkinter as tk #Librerias que ayudan al conteo de frecuencias
from tkinter import filedialog, messagebox, ttk #Librerias que ayudan a la interfaz de usuario
from pathlib import Path #Libreria que ayuda a la gestion de rutas de archivos
from collections import Counter #Libreria que ayuda a la gestion de datos en formato de texto
import pandas as pd #Libreria que ayuda a la gestion de datos en formato Excel

# ReportLab
from reportlab.lib.pagesizes import A4 #Libreria que ayuda a la gestion de tamaños de paginas
from reportlab.lib import colors #Libreria que ayuda a la gestion de colores
from reportlab.lib.units import mm #Libreria que ayuda a la gestion de unidades de medida
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle #Libreria que ayuda a la gestion de estilos de texto
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, TableStyle #Libreria que ayuda a la gestion de documentos
from reportlab.platypus import LongTable as RLTable #Libreria que ayuda a la gestion de tablas largas
from reportlab.platypus import Image as RLImage #Libreria que ayuda a la gestion de imagenes


#Funcion para cargar la imagen
def cargar_logo(path, ancho_mm=48):
    #Verificar si existe
    if not os.path.exists(path):
        return ""
    try:
        #abrir la imagen
        im = PILImage.open(path)
        w, h = im.size
        dpi = im.info.get('dpi', (72,72))[0]  # default 72
        ancho_pts = ancho_mm * mm
        alto_pts = (h / w) * ancho_pts  # altura proporcional
        #Devolver RLImage para que ReportLab lo inserte en el PDF
        return RLImage(path, width=ancho_pts, height=alto_pts)
    except Exception as e:
        print("Error cargando logo:", e)
        return ""

from reportlab.platypus import Table as RL_Table #Libreria que ayuda a la gestion de tablas

# Matplotlib (para fórmulas LaTeX → PNG)
import matplotlib #Libreria que ayuda a la gestion de graficos
matplotlib.use("Agg") #Libreria que ayuda a la gestion de graficos
import matplotlib.pyplot as plt #Libreria que ayuda a la gestion de graficos

# PIL
from PIL import Image as PILImage

# Lógica propia

import math
from collections import Counter
from typing import List, Dict, Any, Tuple

#Nombre de las columnas
HEADERS_PDF = [
    "Clases", "Marca de Clase (x)", "Frecuencia (f)", "Fr", "Fr%", "F. Acum",
    "x·f", "x - μ", "(x - μ)²", "f(x - μ)²", "(x - μ)³", "f(x - μ)³"
]

HEADERS_UI = (
    "Clases", "X", "F", "Fr", "Fr%", "F.Acum", "x·f",
    "x-μ", "(x-μ)²", "f(x-μ)²", "(x-μ)³", "f·(x-μ)³"
)


def _round(x: float, n: int = 3) -> float:
    #Redondear cualquier numero a 3 decimales
    return round(x, n)


def _contar_en_clase(li: float, ls: float, idx: int, total_clases: int, x: float) -> bool:
    """
    Regla semiabierta [li, ls) para todas las clases, excepto la última,
    donde incluimos el extremo superior para no perder el Xmax.
    """
    if idx == total_clases - 1:
        return li <= x <= ls
    return li <= x < ls

def analizar_datos(numeros: List[float]) -> Dict[str, Any]:
    """
    Analiza una lista de números y devuelve:
      - agrupado (bool), N, media, varianza (poblacional), desviacion, asimetria, interpretacion
      - si agrupado: rango, k (Sturges), amplitud
      - filas_ui: tuplas listas para Treeview
      - tabla_pdf: matriz de filas para ReportLab
      - headers_ui: nombres de columnas para la UI
    """
    N = len(numeros)
    if N == 0:
        return {
            "agrupado": False, "N": 0, "media": 0.0, "varianza": 0.0,
            "desviacion": 0.0, "asimetria": 0.0, "interpretacion": "",
            "rango": None, "k": None, "amplitud": None,
            "tabla_pdf": [HEADERS_PDF], "filas_ui": [], "headers_ui": HEADERS_UI,
            "minimo": None, "maximo": None
        }

    # Criterio práctico: más de 15 valores distintos => agrupar
    agrupado = len(set(numeros)) >= 15

    total_f = total_fr = total_porcentaje = total_xf = 0.0
    total_fcuadrado = total_fcubo = 0.0

    filas_pdf: List[List[str]] = []
    filas_ui: List[Tuple] = []

    minimo = min(numeros)
    maximo = max(numeros)

    if not agrupado:
        # ------- NO AGRUPADOS: cada valor único es su "clase"
        frec = Counter(numeros)

        label_k.config(text=f"K: N/A")
        label_r.config(text=f"R: N/A")
        label_a.config(text=f"A: N/A")

        # Media poblacional con x·f
        for x, f in frec.items():
            total_xf += x * f
            total_f += f
        media = total_xf / N if N > 0 else 0.0

        acumulada = 0
        for x in sorted(frec.keys()):
            f = frec[x]
            fr = f / N
            porcentaje = fr * 100
            acumulada += f

            xmedia = x - media
            xm2 = xmedia ** 2
            fxm2 = f * xm2
            xm3 = xmedia ** 3
            fxm3 = f * xm3
            xf = x * f

            total_fr += fr
            total_porcentaje += porcentaje
            total_fcuadrado += fxm2
            total_fcubo += fxm3

            clase_texto = ""

            filas_ui.append((
                clase_texto, _round(x), f, _round(fr), _round(porcentaje), acumulada,
                _round(xf), _round(xmedia), _round(xm2), _round(fxm2),
                _round(xm3), _round(fxm3)
            ))
            filas_pdf.append([
                clase_texto, f"{_round(x)}", f"{f}", f"{_round(fr)}",
                f"{_round(porcentaje)}", f"{acumulada}", f"{_round(xf)}",
                f"{_round(xmedia)}", f"{_round(xm2)}", f"{_round(fxm2)}",
                f"{_round(xm3)}", f"{_round(fxm3)}"
            ])

        varianza = total_fcuadrado / N if N > 0 else 0.0
        desviacion = varianza ** 0.5
        asimetria = (total_fcubo / N) / (desviacion ** 3) if desviacion > 0 else 0.0
        rango = k = amplitud = None

    else:
        # ------- AGRUPADOS: Sturges + clases con marca
        rango = maximo - minimo
        k_real = 1 + 3.322 * math.log10(max(N, 1))
        k = max(1, int(round(k_real)))  # puedes redondear o tomar ceil/floor según convención
        amplitud = math.ceil(rango / k) if k else 0

        label_k.config(text=f"K: {k}")
        label_r.config(text=f"R: {rango}")
        label_a.config(text=f"A: {amplitud}")

        # Construcción de clases [li, ls] (última incluye ls)
        clases: List[Tuple[float, float, float]] = []
        for i in range(k):
            li = minimo + i * amplitud
            ls = li + amplitud
            marca = (li + ls) / 2
            clases.append((li, ls, marca))

        # Media con marcas
        for i, (li, ls, marca) in enumerate(clases):
            f = sum(_contar_en_clase(li, ls, i, len(clases), x) for x in numeros)
            total_xf += marca * f
            total_f += f
            total_fr += f / N
            total_porcentaje += (f / N) * 100
        media = total_xf / N if N > 0 else 0.0

        # Segundo barrido: filas completas + momentos centrales
        total_f = total_fr = total_porcentaje = total_xf = 0.0
        acumulada = 0

        for i, (li, ls, marca) in enumerate(clases):
            f = sum(_contar_en_clase(li, ls, i, len(clases), x) for x in numeros)
            fr = f / N
            porcentaje = fr * 100
            acumulada += f

            xmedia = marca - media
            xm2 = xmedia ** 2
            fxm2 = f * xm2
            xm3 = xmedia ** 3
            fxm3 = f * xm3
            xf = marca * f

            total_f += f
            total_fr += fr
            total_porcentaje += porcentaje
            total_xf += xf
            total_fcuadrado += fxm2
            total_fcubo += fxm3

            clase_texto = f"{_round(li, 2)} - {_round(ls, 2)}"

            filas_ui.append((
                clase_texto, f"{_round(marca)}", f, _round(fr), _round(porcentaje),
                acumulada, _round(xf), _round(xmedia), _round(xm2),
                _round(fxm2), _round(xm3), _round(fxm3)
            ))
            filas_pdf.append([
                clase_texto, f"{_round(marca)}", f"{f}",
                f"{_round(fr)}", f"{_round(porcentaje)}", f"{acumulada}",
                f"{_round(xf)}", f"{_round(xmedia)}", f"{_round(xm2)}",
                f"{_round(fxm2)}", f"{_round(xm3)}", f"{_round(fxm3)}"
            ])

    varianza = total_fcuadrado / N if N > 0 else 0.0
    desviacion = varianza ** 0.5
    asimetria = (total_fcubo / N) / (desviacion ** 3) if desviacion > 0 else 0.0

    # Interpretación básica de asimetría
    if abs(asimetria) <= 0.1:
        interpretacion = "Prácticamente simétrica / Nula"
    elif asimetria > 0:
        interpretacion = "Positiva (sesgo a la derecha)"
    else:
        interpretacion = "Negativa (sesgo a la izquierda)"
    label_interpretacion.config(text=f"La asimetría es: {interpretacion}")

    # Agrega fila de Totales al final
    filas_ui.append((
        "", "Totales", int(total_f), _round(total_fr), _round(total_porcentaje), "",
        _round(total_xf), "", "", _round(total_fcuadrado), "", _round(total_fcubo)
    ))
    filas_pdf.append([
        "", "Totales", "", f"{int(total_f)}", f"{_round(total_fr)}", f"{_round(total_porcentaje)}", "",
        f"{_round(total_xf)}", "", "", f"{_round(total_fcuadrado)}", "", f"{_round(total_fcubo)}"
    ])

    return {
        "agrupado": agrupado,
        "N": N,
        "media": media,
        "varianza": varianza,
        "desviacion": desviacion,
        "asimetria": asimetria,
        "interpretacion": interpretacion,
        "rango": rango if agrupado else None,
        "k": k if agrupado else None,
        "amplitud": amplitud if agrupado else None,
        "tabla_pdf": [HEADERS_PDF] + filas_pdf,
        "filas_ui": filas_ui,
        "headers_ui": HEADERS_UI,
        "minimo": minimo,
        "maximo": maximo
    }

# Carpetas
TMP_IMG_DIR = Path("export_tmp"); TMP_IMG_DIR.mkdir(parents=True, exist_ok=True)
UPLOAD_FOLDER = 'upload'; os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# Estado
ultimo_resultado = {"archivo":"", "datos_crudos":""}

# ===== Membrete / Encabezado tipo UMG =====
MEMBRETE = {
    "universidad": "UNIVERSIDAD MARIANO GÁLVEZ",
    "facultad": "Facultad de Ingeniería en Sistemas.",
    "carrera": "Carrera: Ingeniería en Sistema de Información y Ciencias de la Computación.",
    "curso": "Curso: Estadística 1.",
    "docente": "Docente: Ing. Steve <u>Edwoaar</u> Alee <u>Leon</u> Melgar",
    "grupo": "Grupo 7",
    "logo_path": "Umg.png",
}

def _membrete_story(styles, max_width_mm=170):
    # Estilos compactos
    if "MembTitulo" not in styles:
        styles.add(ParagraphStyle(name="MembTitulo", parent=styles["Normal"],
                                  fontName="Helvetica-Bold", fontSize=11, leading=13,
                                  spaceAfter=0, spaceBefore=0))
    if "MembTexto" not in styles:
        styles.add(ParagraphStyle(name="MembTexto", parent=styles["Normal"],
                                  fontSize=9.5, leading=12, spaceAfter=0, spaceBefore=0))

    left_paragraphs = [
        Paragraph(MEMBRETE['universidad'], styles["MembTitulo"]),
        Paragraph(MEMBRETE["facultad"],   styles["MembTexto"]),
        Paragraph(MEMBRETE["carrera"],    styles["MembTexto"]),
        Paragraph(MEMBRETE["curso"],      styles["MembTexto"]),
        Paragraph(MEMBRETE["docente"],    styles["MembTexto"]),
        Paragraph(MEMBRETE["grupo"],      styles["MembTexto"]),
    ]

    left_tbl = RL_Table([[p] for p in left_paragraphs], colWidths=[(max_width_mm - 48)*mm])
    left_tbl.setStyle(TableStyle([
        ('ALIGN',(0,0),(-1,-1),'LEFT'),
        ('VALIGN',(0,0),(-1,-1),'TOP'),
        ('LEFTPADDING',(0,0),(-1,-1),0),
        ('RIGHTPADDING',(0,0),(-1,-1),8),
        ('TOPPADDING',(0,0),(-1,-1),0),
        ('BOTTOMPADDING',(0,0),(-1,-1),0),
    ]))

    logo_cell = ""
    try:
        if os.path.exists(MEMBRETE["logo_path"]):
            logo_cell = cargar_logo(MEMBRETE["logo_path"], ancho_mm=20)
    except Exception:
        pass

    main_tbl = RL_Table([[left_tbl, logo_cell]],
                        colWidths=[(max_width_mm - 48)*mm, 48*mm])
    main_tbl.setStyle(TableStyle([
        ('VALIGN',(0,0),(-1,-1),'TOP'),
        ('ALIGN',(1,0),(1,0),'RIGHT'),
        ('LEFTPADDING',(0,0),(-1,-1),0),
        ('RIGHTPADDING',(0,0),(-1,-1),0),
        ('TOPPADDING',(0,0),(-1,-1),0),
        ('BOTTOMPADDING',(0,0),(-1,-1),0),
    ]))

    hr = RL_Table([[""]], colWidths=[max_width_mm*mm])
    hr.setStyle(TableStyle([
        ('LINEBELOW',(0,0),(-1,-1),0.8,colors.HexColor("#CCCCCC")),
        ('LEFTPADDING',(0,0),(-1,-1),0),
        ('RIGHTPADDING',(0,0),(-1,-1),0),
        ('TOPPADDING',(0,0),(-1,-1),6),
        ('BOTTOMPADDING',(0,0),(-1,-1),2),
    ]))
    return [main_tbl, hr]

# ---------- Helpers (fórmulas) ----------
def render_formula_png_hd(tex: str, outfile: Path, dpi=300, fontsize=14) -> str:
    fig = plt.figure(figsize=(0.01, 0.01))
    fig.text(0, 0.5, f"${tex}$", fontsize=fontsize, va="center", ha="left")
    fig.patch.set_alpha(0.0); plt.axis('off')
    fig.savefig(outfile, dpi=dpi, transparent=True, bbox_inches='tight', pad_inches=0.08)
    plt.close(fig); return str(outfile)

def _png_name(tex: str) -> str:
    return f"f_{hashlib.md5(tex.encode('utf-8')).hexdigest()[:10]}.png"

def _formula_line(tex: str, max_width_mm=170, fontsize=14):
    png = TMP_IMG_DIR / _png_name(tex)
    render_formula_png_hd(tex, png, dpi=300, fontsize=fontsize)
    im = PILImage.open(png); px_w, px_h = im.size
    dpi = im.info.get("dpi", (300,300))[0] or 300
    width_pts = px_w/dpi*72; height_pts = px_h/dpi*72
    max_w = max_width_mm*mm
    if width_pts > max_w:
        r = max_w/width_pts; width_pts *= r; height_pts *= r
    img = RLImage(str(png), width=width_pts, height=height_pts)
    t = RL_Table([[img]], colWidths=[max_w])
    t.setStyle(TableStyle([
        ('ALIGN',(0,0),(-1,-1),'LEFT'),
        ('LEFTPADDING',(0,0),(-1,-1),0),
        ('RIGHTPADDING',(0,0),(-1,-1),0),
        ('TOPPADDING',(0,0),(-1,-1),0),
        ('BOTTOMPADDING',(0,0),(-1,-1),0),
    ]))
    return t

def _tokens_numericos(texto: str):
    toks = re.findall(r'-?\d+(?:[.,]\d+)?', texto or "")
    vals = []
    for t in toks:
        t = t.replace(',', '.')
        try: vals.append(float(t))
        except: pass
    return vals

def _tabla_datos_matriz(texto: str, cols=20, font_size=7):
    nums = _tokens_numericos(texto)
    filas = []
    for i in range(0, len(nums), cols):
        fila = [f"{nums[i+j]:.0f}" if i+j < len(nums) else "" for j in range(cols)]
        filas.append(fila)
    if not filas:
        return None
    t = RL_Table(filas, colWidths=[(170/cols)*mm]*cols)
    t.setStyle(TableStyle([
        ('GRID',(0,0),(-1,-1),0.25,colors.HexColor("#CCCCCC")),
        ('ALIGN',(0,0),(-1,-1),'CENTER'),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
        ('FONTSIZE',(0,0),(-1,-1),font_size),
        ('BOTTOMPADDING',(0,0),(-1,-1),1.2),
        ('TOPPADDING',(0,0),(-1,-1),1.2),
        ('LEFTPADDING',(0,0),(-1,-1),1.2),
        ('RIGHTPADDING',(0,0),(-1,-1),1.2),
    ]))
    return t

def _to_float_safe(x):
    try: return float(str(x).strip())
    except: return 0.0

def _sumar_columna_treeview(tree: ttk.Treeview, nombre: str, excluir_totales=True) -> float:
    total = 0.0
    for iid in tree.get_children():
        if excluir_totales and str(tree.set(iid, "Clases")).lower().startswith("totales"): continue
        total += _to_float_safe(tree.set(iid, nombre))
    return total

# ====== NO AGRUPADOS: tabla y sumas (igual a tus capturas) ======
def _frecuencias_no_agrupados(nums):
    return sorted(Counter(nums).items())

def _tabla_y_sumas_no_agrupados(nums):
    pares = _frecuencias_no_agrupados(nums)
    headers = ["x","f","Fr","Fr %","F. Acum","x·f","x - μ","(x - μ)²","f(x - μ)²","(x - μ)³","f(x - μ)³"]
    if not pares:
        return [headers], {"N":0,"sum_xf":0.0,"sum_fdx2":0.0,"sum_fdx3":0.0,"mu":0.0,"var":0.0,"sd":0.0,"g1":0.0}

    N = sum(f for _,f in pares)
    sum_xf = sum(x*f for x,f in pares)
    mu = sum_xf / N if N else 0.0

    data = [headers]
    acum = 0.0; sum_fdx2 = 0.0; sum_fdx3 = 0.0
    for x, f in pares:
        fr = f / N; 
        acum += f
        dx = x - mu; dx2 = dx*dx; dx3 = dx2*dx
        fdx2 = f*dx2; fdx3 = f*dx3
        sum_fdx2 += fdx2; sum_fdx3 += fdx3
        data.append([
            f"{x:g}", f"{f:d}",
            f"{fr:.6f}", f"{fr*100:.6f}", f"{acum:.6f}",
            f"{x*f:.6f}", f"{dx:.6f}", f"{dx2:.6f}", f"{fdx2:.6f}", f"{dx3:.6f}", f"{fdx3:.6f}"
        ])

    data.append([
        "Totales", f"{N:d}", "1", "100%", "-",
        f"{sum_xf:.6f}", "-", "-", f"{sum_fdx2:.6f}", "-", f"{sum_fdx3:.6f}"
    ])

    var = (sum_fdx2 / N) if N else 0.0
    sd = math.sqrt(var) if var >= 0 else 0.0
    g1 = (sum_fdx3 / (N * (sd**3))) if (N and sd) else 0.0

    if abs(g1) <= 0.1:
        interpretacion = "Prácticamente simétrica / Nula"
    elif g1 > 0:
        interpretacion = "Positiva (sesgo a la derecha)"
    else:
        interpretacion = "Negativa (sesgo a la izquierda)"

    return data, {"N":N,"sum_xf":sum_xf,"sum_fdx2":sum_fdx2,"sum_fdx3":sum_fdx3,
                  "mu":mu,"var":var,"sd":sd,"g1":g1,"interpretacion":interpretacion}

# ---------- Lectura archivos ----------
def _leer_txt(destino: str):
    with open(destino, 'r', encoding='utf-8') as f: contenido = f.read()
    vals = _tokens_numericos(contenido)
    return vals, contenido

def _leer_xlsx(destino: str):
    df = pd.read_excel(destino)
    nums = df.select_dtypes(include='number')
    if nums.shape[1] == 0: raise ValueError("El Excel no contiene columnas numéricas.")
    serie = nums.iloc[:,0].dropna()
    return serie.astype(float).tolist(), df.to_string(index=False)

# ---------- UI actions ----------
def subirArchivo():
    fp = filedialog.askopenfilename(title="Seleccionar Archivo",
        filetypes=[("Archivos de texto",".txt"),("Archivos de Excel",".xlsx")])
    if not fp:
        messagebox.showwarning("Advertencia","❌ No se seleccionó ningún archivo.")
        return
    nombre = os.path.basename(fp); destino = os.path.join(UPLOAD_FOLDER, nombre)
    shutil.copy(fp, destino); label.config(text=f"Archivo: {nombre}")
    ultimo_resultado["archivo"] = nombre
    try:
        if fp.endswith('.txt'):
            nums, cont = _leer_txt(destino)
        else:
            nums, cont = _leer_xlsx(destino)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el archivo:\n{e}"); return

    text_box.delete(1.0, tk.END); text_box.insert(tk.END, cont)
    ultimo_resultado["datos_crudos"] = cont

    for iid in tabla.get_children(): tabla.delete(iid)

    info = analizar_datos(nums)
    for row in info["filas_ui"]:
        tabla.insert("", "end", values=row)

    #mostrar ocultando la columna de Clases
    if info["agrupado"]:
        tabla.column("Clases", width=120, stretch=True) 
    else:
        tabla.column("Clases", width=0, stretch=False) 

    label_n.config(text=f"N: {info['N']}")
    label_media.config(text=f"Media: {info['media']:.3f}")
    label_varianza.config(text=f"Varianza: {info['varianza']:.3f}")
    label_desviacion.config(text=f"Desv. Est.: {info['desviacion']:.3f}")
    label_asimetria.config(text=f"Asimetría: {info['asimetria']:.3f}")
    label_interpretacion.config(text=f"Asimetría: {info['interpretacion']}")
    label_tipo.config(text=("Tipo de datos: AGRUPADOS" if info["agrupado"] else "Tipo de datos: NO AGRUPADOS"),
                      fg=("#1565c0" if info["agrupado"] else "#2e7d32"))
    ultimo_resultado.update(info)

def exportar_pdf():
    if not tabla.get_children():
        messagebox.showwarning("Advertencia", "No hay datos en la tabla para exportar."); return
    pdf_path = filedialog.asksaveasfilename(defaultextension=".pdf",
        filetypes=[("PDF","*.pdf")], title="Guardar reporte en PDF")
    if not pdf_path: return

    doc = SimpleDocTemplate(pdf_path, pagesize=A4,
        leftMargin=12*mm, rightMargin=12*mm, topMargin=10*mm, bottomMargin=10*mm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="Titulo", fontSize=16, leading=19, spaceAfter=4, keepWithNext=1))
    styles.add(ParagraphStyle(name="H2", fontSize=11, leading=13, spaceAfter=2, keepWithNext=1))
    styles.add(ParagraphStyle(name="NormalMini", fontSize=8, leading=10))

    story = []

    # Membrete + línea
    story.extend(_membrete_story(styles))
    story.append(Spacer(1, 3*mm))

    datos_crudos = (ultimo_resultado.get("datos_crudos") or "").strip()
    titulo = f"Ejercicio — {ultimo_resultado.get('archivo','Datos')}"
    story.append(Paragraph(titulo, styles["Titulo"]))

    # Contenido libre
    try:
        texto_contenido = contenido_box.get("1.0", tk.END).strip()
    except Exception:
        texto_contenido = ""
    if texto_contenido:
        story.append(Paragraph("<b>Contenido:</b>", styles["H2"]))
        for par in [p.strip() for p in texto_contenido.split("\n") if p.strip()]:
            story.append(Paragraph(par, styles["Normal"]))
        story.append(Spacer(1, 4*mm))

    # Datos en matriz (solo visual de crudos)
    story.append(Paragraph("<b>Datos (matriz):</b>", styles["H2"]))
    tmat = _tabla_datos_matriz(datos_crudos, cols=20, font_size=7)
    if tmat: 
        story.append(tmat)
        story.append(Spacer(1, 2*mm))

    # Variables del análisis (cuando sean agrupados, vienen de tu módulo)
    N   = ultimo_resultado.get("N",0)
    mu  = ultimo_resultado.get("media",0.0)
    var_= ultimo_resultado.get("varianza",0.0)
    sd  = ultimo_resultado.get("desviacion",0.0)
    r   = ultimo_resultado.get("rango")
    k   = ultimo_resultado.get("k")
    a   = ultimo_resultado.get("amplitud")
    xmin= ultimo_resultado.get("minimo")
    xmax= ultimo_resultado.get("maximo")
    interpretacion = ultimo_resultado.get("interpretacion")

    # ===== AGRUPADOS vs NO AGRUPADOS =====
    if ultimo_resultado.get("agrupado"):
        story.append(Paragraph(f"<b>N = {N}</b>", styles["H2"]))
        # AGRUPADOS: fórmulas K, R, A
        story.append(_formula_line(rf"K = 1 + 3.322\log{{10}}({N}) = {1 + 3.322*math.log10(max(N,1)):.4f} \approx {float(k or 0):.3f}", fontsize=14))
        story.append(_formula_line(rf"R = X{{\max}} - X_{{\min}} = {xmax:.4f} - {xmin:.4f} = {float(r or 0):.4f}", fontsize=14))
        story.append(_formula_line(rf"A = \dfrac{{R}}{{K}} = \dfrac{{{float(r or 0):.4f}}}{{{float(k or 0):.3f}}} = {float(a or 0):.4f}", fontsize=14))
        story.append(Spacer(1,2*mm))

        # Tabla desde el TreeView (como ya lo hacías)
        story.append(Paragraph("<b>Tabla de Frecuencia</b>", styles["H2"]))
        headers = ["Clases" if ultimo_resultado.get("agrupado") else "x", "x",
                   "f","Fr","Fr %","F. Acum","x·f","x - μ","(x - μ)²","f(x - μ)²","(x - μ)³","f(x - μ)³"]
        data = [headers]
        for iid in tabla.get_children():
            fila = [tabla.set(iid, c) for c in tabla["columns"]]
            fr = fila[3]; frp = fila[4]
            try: fr = f"{float(fr):.6f}"
            except: pass
            try: frp = f"{float(frp):.6f}"
            except: pass
            if str(fila[0]).lower().startswith("totales"):
                data.append(["", "Totales", fila[2], fr, frp, "-", fila[6], "-", "-", fila[9], "", fila[11]])
            else:
                data.append([fila[0], fila[1], fila[2], fr, frp, fila[5], fila[6], fila[7], fila[8], fila[9], fila[10], fila[11]])

        colw = [22*mm, 14*mm, 14*mm, 14*mm, 16*mm, 18*mm, 16*mm, 18*mm, 18*mm, 18*mm, 18*mm]
        t = RLTable(data, repeatRows=1, colWidths=colw)
        t.setStyle(TableStyle([
            ('GRID',(0,0),(-1,-1),0.4,colors.grey),
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor("#f0f0f0")),
            ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
            ('ALIGN',(1,1),(-1,-1),'CENTER'),
            ('ALIGN',(0,1),(0,-1),'LEFT'),
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
            ('FONTSIZE',(0,0),(-1,0),8),
            ('FONTSIZE',(0,1),(-1,-1),7),
            ('BOTTOMPADDING',(0,0),(-1,-1),2),
            ('TOPPADDING',(0,0),(-1,-1),2),
            ('LEFTPADDING',(0,0),(-1,-1),2),
            ('RIGHTPADDING',(0,0),(-1,-1),2),
            ('LINEABOVE',(0,0),(-1,0),0.8,colors.black),
            ('LINEBELOW',(0,0),(-1,0),0.8,colors.black),
            ('FONTNAME',(0,-1),(-1,-1),'Helvetica-Bold'),
        ]))
        story.append(t)
        story.append(Spacer(1, 2*mm))

        # Sumas para fórmulas finales
        sum_xf   = _sumar_columna_treeview(tabla, "x·f")
        sum_fdx2 = _sumar_columna_treeview(tabla, "f(x-μ)²")
        sum_fdx3 = _sumar_columna_treeview(tabla, "f·(x-μ)³")
        mu_calc, var_calc, sd_calc = mu, var_, sd
        g1_val = ultimo_resultado.get("asimetria")

    else:
        # NO AGRUPADOS: tabla “tipo Excel” + sumas
        nums = _tokens_numericos(ultimo_resultado.get("datos_crudos"))
        story.append(Paragraph(f"<b>N = {N}</b>", styles["H2"]))
        story.append(Paragraph("<b>Tabla de Frecuencia</b>", styles["H2"]))
        data, sums = _tabla_y_sumas_no_agrupados(nums)
        colw = [22*mm, 14*mm, 14*mm, 14*mm, 16*mm, 18*mm, 16*mm, 18*mm, 18*mm, 18*mm, 18*mm]
        t = RLTable(data, repeatRows=1, colWidths=colw)
        t.setStyle(TableStyle([
            ('GRID',(0,0),(-1,-1),0.4,colors.grey),
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor("#f0f0f0")),
            ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
            ('ALIGN',(1,1),(-1,-1),'CENTER'),
            ('ALIGN',(0,1),(0,-1),'LEFT'),
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
            ('FONTSIZE',(0,0),(-1,0),8),
            ('FONTSIZE',(0,1),(-1,-1),7),
            ('BOTTOMPADDING',(0,0),(-1,-1),2),
            ('TOPPADDING',(0,0),(-1,-1),2),
            ('LEFTPADDING',(0,0),(-1,-1),2),
            ('RIGHTPADDING',(0,0),(-1,-1),2),
            ('LINEABOVE',(0,0),(-1,0),0.8,colors.black),
            ('LINEBELOW',(0,0),(-1,0),0.8,colors.black),
            ('FONTNAME',(0,-1),(-1,-1),'Helvetica-Bold'),
        ]))
        story.append(t)
        story.append(Spacer(1, 2*mm))

        # Variables para fórmulas
        N = sums["N"]
        sum_xf, sum_fdx2, sum_fdx3 = sums["sum_xf"], sums["sum_fdx2"], sums["sum_fdx3"]
        mu_calc, var_calc, sd_calc, g1_val = sums["mu"], sums["var"], sums["sd"], sums["g1"]

    # Fórmulas finales (común)
    story.append(_formula_line(rf"\bar{{x}} = \dfrac{{\sum (x\cdot f)}}{{N}} = \dfrac{{{sum_xf:.6f}}}{{{N}}} = {mu_calc:.6f}", fontsize=14))
    story.append(_formula_line(rf"\sigma^2 = \dfrac{{\sum f(x-\bar{{x}})^2}}{{N}} = \dfrac{{{sum_fdx2:.6f}}}{{{N}}} = {var_calc:.6f}", fontsize=14))
    story.append(_formula_line(rf"\sigma = \sqrt{{\sigma^2}} = \sqrt{{{var_calc:.6f}}} = {sd_calc:.6f}", fontsize=14))
    story.append(_formula_line(rf"g_1 = \dfrac{{\sum f (x-\bar{{x}})^3}}{{N\cdot\sigma^3}} = \dfrac{{{sum_fdx3:.6f}}}{{{N}\cdot({sd_calc:.6f})^3}} = {g1_val:.6f}", fontsize=14))

    story.append(Spacer(1,2*mm))
    story.append(Paragraph(f"<b>Interpretación: la asimetria es</b> {interpretacion}", styles["NormalMini"]))
    story.append(Spacer(1,2*mm))

    story.append(Spacer(1,4*mm))
    story.append(Paragraph("Datos del creador del ejercicio: <i>(colócalos aquí)</i>", styles["NormalMini"]))

    try:
        doc.build(story); messagebox.showinfo("Éxito", f"PDF exportado en:\n{pdf_path}")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo generar el PDF:\n{e}")

# ---------- Interfaz ----------
ventana = tk.Tk(); ventana.geometry("1400x750")
ventana.title("Tablas de Frecuencia - Vista final compacta")

top = tk.Frame(ventana); top.grid(row=0, column=0, columnspan=6, pady=10, sticky="w")
tk.Button(top, text="Abrir archivo", command=subirArchivo).grid(row=0, column=0, padx=8)
tk.Button(top, text="Exportar PDF", command=exportar_pdf).grid(row=0, column=1, padx=8)
label = tk.Label(top, text="Archivo: —"); label.grid(row=0, column=2, padx=10)

text_box = tk.Text(ventana, height=4, width=140)
text_box.grid(row=1, column=0, columnspan=6, padx=10, pady=6, sticky="we")

lbl_cont = tk.Label(ventana, text="Contenido del informe (opcional):")
lbl_cont.grid(row=2, column=0, columnspan=6, padx=10, sticky="w")
contenido_box = tk.Text(ventana, height=4, width=140)
contenido_box.grid(row=3, column=0, columnspan=6, padx=10, pady=(0,6), sticky="we")

res = tk.Frame(ventana); res.grid(row=4, column=0, columnspan=6, pady=6, sticky="we")
for i in range(6): res.grid_columnconfigure(i, weight=1)
label_n = tk.Label(res, text="N: "); label_n.grid(row=0, column=0, padx=10, pady=4, sticky="w")
label_media = tk.Label(res, text="Media: "); label_media.grid(row=0, column=1, padx=10, pady=4, sticky="w")
label_varianza = tk.Label(res, text="Varianza: "); label_varianza.grid(row=0, column=2, padx=10, pady=4, sticky="w")
label_desviacion = tk.Label(res, text="Desv. Est.: "); label_desviacion.grid(row=0, column=3, padx=10, pady=4, sticky="w")
label_asimetria = tk.Label(res, text="Asimetría: "); label_asimetria.grid(row=0, column=4, padx=10, pady=4, sticky="w")
label_tipo = tk.Label(res, text="Tipo de datos: —", fg="#555"); label_tipo.grid(row=0, column=5, padx=10, pady=4, sticky="w")

label_k = tk.Label(res, text="K: "); label_k.grid(row=1, column=1, padx=10, pady=4, sticky="w")
label_r = tk.Label(res, text="R: "); label_r.grid(row=1, column=2, padx=10, pady=4, sticky="w")
label_a = tk.Label(res, text="A: "); label_a.grid(row=1, column=3, padx=10, pady=4, sticky="w")
label_interpretacion = tk.Label(res, text="Interpretación: "); label_interpretacion.grid(row=1, column=4, padx=10, pady=4, sticky="w")

tabf = tk.Frame(ventana); tabf.grid(row=5, column=0, columnspan=6, padx=10, pady=10, sticky="nsew")
ventana.grid_rowconfigure(5, weight=1); ventana.grid_columnconfigure(0, weight=1)
tabla = ttk.Treeview(tabf, columns=HEADERS_UI, show='headings', height=18); tabla.grid(row=0, column=0, sticky='nsew')
for col in HEADERS_UI:
    tabla.heading(col, text=col); 
    tabla.column(col, width=120, anchor='center')
#Ocultar la columna de Clases
tabla.column("Clases", width=0, stretch=False)
scroll_y = ttk.Scrollbar(tabf, orient="vertical", command=tabla.yview); scroll_y.grid(row=0, column=1, sticky='ns')
tabla.configure(yscrollcommand=scroll_y.set)
scroll_x = ttk.Scrollbar(tabf, orient="horizontal", command=tabla.xview); scroll_x.grid(row=1, column=0, sticky='ew')
tabla.configure(xscrollcommand=scroll_x.set)
tabf.grid_rowconfigure(0, weight=1); tabf.grid_columnconfigure(0, weight=1)

ventana.mainloop()
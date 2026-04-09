"""
====================================================
  Paquete Profesional de Hoja de Vida
  Combina HV + Certificaciones en un solo PDF
====================================================
Requisitos:
    pip install pillow pypdf reportlab

    Para convertir .docx a PDF se necesita LibreOffice:
    Windows: https://www.libreoffice.org/
"""

import os
import sys
import shutil
import subprocess
import platform
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from io import BytesIO
from PIL import Image
from pypdf import PdfWriter, PdfReader
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm


# ──────────────────────────────────────────────
#  UTILIDADES
# ──────────────────────────────────────────────

def encontrar_libreoffice():
    sistema = platform.system()
    if sistema == "Windows":
        candidatos = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        return next((c for c in candidatos if os.path.exists(c)), "soffice")
    elif sistema == "Darwin":
        ruta = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        return ruta if os.path.exists(ruta) else "soffice"
    return "soffice"


def docx_a_pdf(ruta_docx, directorio_salida, log=None):
    """Convierte un .docx a PDF usando LibreOffice."""
    soffice = encontrar_libreoffice()
    cmd = [soffice, "--headless", "--convert-to", "pdf",
           "--outdir", directorio_salida, ruta_docx]
    if log:
        log(f"  🔄 Convirtiendo DOCX → PDF...")
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        nombre = os.path.splitext(os.path.basename(ruta_docx))[0] + ".pdf"
        ruta_pdf = os.path.join(directorio_salida, nombre)
        if r.returncode == 0 and os.path.exists(ruta_pdf):
            return ruta_pdf
        if log:
            log(f"  ❌ Error LibreOffice: {r.stderr[:200]}")
        return None
    except Exception as e:
        if log:
            log(f"  ❌ {e}")
        return None


def imagen_a_pdf(ruta_imagen, ruta_salida, log=None):
    """Convierte una imagen JPG/PNG a PDF tamaño A4."""
    try:
        img = Image.open(ruta_imagen).convert("RGB")
        iw, ih = img.size
        # Tamaño A4 en puntos (72 dpi base)
        a4_w, a4_h = A4  # 595 x 842 pts
        margen = 40

        area_w = a4_w - 2 * margen
        area_h = a4_h - 2 * margen

        # Escalar manteniendo proporción
        ratio = min(area_w / iw, area_h / ih)
        nw = int(iw * ratio)
        nh = int(ih * ratio)

        img_resized = img.resize((nw, nh), Image.LANCZOS)

        # Crear PDF con la imagen centrada en página A4
        buf = BytesIO()
        # Fondo blanco A4
        fondo = Image.new("RGB", (int(a4_w), int(a4_h)), (255, 255, 255))
        x = int((a4_w - nw) // 2)
        y = int((a4_h - nh) // 2)
        fondo.paste(img_resized, (x, y))
        fondo.save(buf, "PDF", resolution=150)

        with open(ruta_salida, "wb") as f:
            f.write(buf.getvalue())

        if log:
            log(f"  ✅ Imagen convertida a PDF")
        return ruta_salida
    except Exception as e:
        if log:
            log(f"  ❌ Error convirtiendo imagen: {e}")
        return None


def crear_portada_pdf(nombre, titulo, telefono, correo, ruta_salida, log=None):
    """Genera una portada profesional en PDF."""
    try:
        doc = SimpleDocTemplate(
            ruta_salida,
            pagesize=A4,
            leftMargin=3*cm, rightMargin=3*cm,
            topMargin=4*cm, bottomMargin=3*cm,
        )

        estilos = getSampleStyleSheet()

        st_titulo = ParagraphStyle(
            "Titulo",
            parent=estilos["Title"],
            fontSize=26,
            textColor=colors.HexColor("#1a3a5c"),
            spaceAfter=6,
            fontName="Helvetica-Bold",
        )
        st_subtitulo = ParagraphStyle(
            "Subtitulo",
            parent=estilos["Normal"],
            fontSize=14,
            textColor=colors.HexColor("#2e6da4"),
            spaceAfter=4,
            fontName="Helvetica",
        )
        st_datos = ParagraphStyle(
            "Datos",
            parent=estilos["Normal"],
            fontSize=11,
            textColor=colors.HexColor("#444444"),
            spaceAfter=3,
            fontName="Helvetica",
        )
        st_seccion = ParagraphStyle(
            "Seccion",
            parent=estilos["Normal"],
            fontSize=13,
            textColor=colors.HexColor("#1a3a5c"),
            spaceBefore=20,
            spaceAfter=6,
            fontName="Helvetica-Bold",
        )
        st_nota = ParagraphStyle(
            "Nota",
            parent=estilos["Normal"],
            fontSize=9,
            textColor=colors.HexColor("#888888"),
            spaceAfter=3,
            fontName="Helvetica-Oblique",
        )

        story = []

        # Espaciado superior
        story.append(Spacer(1, 2*cm))

        # Nombre principal
        story.append(Paragraph(nombre.upper(), st_titulo))
        story.append(HRFlowable(
            width="100%", thickness=3,
            color=colors.HexColor("#2e6da4"), spaceAfter=10
        ))

        # Título profesional
        if titulo:
            story.append(Paragraph(titulo, st_subtitulo))

        story.append(Spacer(1, 1*cm))

        # Datos de contacto
        story.append(Paragraph("INFORMACIÓN DE CONTACTO", st_seccion))
        story.append(HRFlowable(
            width="100%", thickness=1,
            color=colors.HexColor("#cccccc"), spaceAfter=8
        ))

        if telefono:
            story.append(Paragraph(f"📞 &nbsp; {telefono}", st_datos))
        if correo:
            story.append(Paragraph(f"✉ &nbsp; {correo}", st_datos))

        story.append(Spacer(1, 1.5*cm))

        # Sección de contenido del paquete
        story.append(Paragraph("CONTENIDO DEL PAQUETE", st_seccion))
        story.append(HRFlowable(
            width="100%", thickness=1,
            color=colors.HexColor("#cccccc"), spaceAfter=8
        ))
        story.append(Paragraph("• Hoja de Vida", st_datos))
        story.append(Paragraph("• Certificaciones y Soportes", st_datos))

        story.append(Spacer(1, 3*cm))
        story.append(HRFlowable(
            width="100%", thickness=1,
            color=colors.HexColor("#eeeeee"), spaceAfter=6
        ))
        story.append(Paragraph(
            "Documento generado automáticamente — Paquete Profesional de Hoja de Vida",
            st_nota
        ))

        doc.build(story)
        if log:
            log("  ✅ Portada generada")
        return ruta_salida
    except Exception as e:
        if log:
            log(f"  ❌ Error creando portada: {e}")
        return None


def crear_separador_pdf(titulo_seccion, ruta_salida, log=None):
    """Genera una página separadora entre secciones."""
    try:
        doc = SimpleDocTemplate(
            ruta_salida, pagesize=A4,
            leftMargin=3*cm, rightMargin=3*cm,
            topMargin=0, bottomMargin=0,
        )
        estilos = getSampleStyleSheet()
        st = ParagraphStyle(
            "Sep",
            parent=estilos["Title"],
            fontSize=20,
            textColor=colors.white,
            fontName="Helvetica-Bold",
            alignment=1,
        )

        # Página de color sólido con texto
        from reportlab.platypus import Table, TableStyle
        from reportlab.lib.units import cm

        tabla = Table(
            [[Paragraph(titulo_seccion, st)]],
            colWidths=[A4[0] - 6*cm],
            rowHeights=[A4[1] - 0*cm],
        )
        tabla.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1a3a5c")),
            ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
        ]))

        doc.build([tabla])
        if log:
            log(f"  ✅ Separador '{titulo_seccion}' creado")
        return ruta_salida
    except Exception as e:
        if log:
            log(f"  ❌ Error creando separador: {e}")
        return None


def combinar_pdfs(lista_pdfs, ruta_salida, log=None):
    """Combina una lista de PDFs en uno solo."""
    writer = PdfWriter()
    for pdf in lista_pdfs:
        try:
            reader = PdfReader(pdf)
            for page in reader.pages:
                writer.add_page(page)
            if log:
                log(f"  📄 Agregado: {os.path.basename(pdf)}")
        except Exception as e:
            if log:
                log(f"  ⚠️  No se pudo agregar {os.path.basename(pdf)}: {e}")

    with open(ruta_salida, "wb") as f:
        writer.write(f)
    if log:
        log(f"\n✔ PDF final: {ruta_salida}")
    return ruta_salida


# ──────────────────────────────────────────────
#  PROCESO PRINCIPAL
# ──────────────────────────────────────────────

def construir_paquete(hv_path, cert_paths, datos_personales,
                      ruta_salida, incluir_portada=True,
                      incluir_separadores=True, log=None):

    def _log(msg):
        if log:
            log(msg)
        else:
            print(msg)

    tmpdir = tempfile.mkdtemp(prefix="paquete_hv_")
    pdfs_a_combinar = []

    try:
        # ── 1. Portada ──
        if incluir_portada:
            _log("\n📋 Generando portada...")
            portada = os.path.join(tmpdir, "00_portada.pdf")
            crear_portada_pdf(
                nombre=datos_personales.get("nombre", ""),
                titulo=datos_personales.get("titulo", ""),
                telefono=datos_personales.get("telefono", ""),
                correo=datos_personales.get("correo", ""),
                ruta_salida=portada,
                log=_log,
            )
            if os.path.exists(portada):
                pdfs_a_combinar.append(portada)

        # ── 2. Hoja de Vida ──
        _log("\n📄 Procesando Hoja de Vida...")
        ext_hv = os.path.splitext(hv_path)[1].lower()

        if ext_hv == ".pdf":
            hv_pdf = hv_path
            _log(f"  ✅ HV ya es PDF: {os.path.basename(hv_path)}")
        elif ext_hv == ".docx":
            hv_pdf = docx_a_pdf(hv_path, tmpdir, log=_log)
        else:
            _log(f"  ❌ Formato de HV no soportado: {ext_hv}")
            hv_pdf = None

        if hv_pdf and os.path.exists(hv_pdf):
            pdfs_a_combinar.append(hv_pdf)
        else:
            _log("  ⚠️  No se pudo procesar la HV")

        # ── 3. Separador de certificaciones ──
        if incluir_separadores and cert_paths:
            _log("\n📑 Generando separador de certificaciones...")
            sep = os.path.join(tmpdir, "02_separador.pdf")
            crear_separador_pdf("CERTIFICACIONES Y SOPORTES", sep, log=_log)
            if os.path.exists(sep):
                pdfs_a_combinar.append(sep)

        # ── 4. Certificaciones ──
        if cert_paths:
            _log(f"\n🗂️  Procesando {len(cert_paths)} certificación(es)...")
            for i, cert in enumerate(cert_paths, 1):
                ext = os.path.splitext(cert)[1].lower()
                nombre_base = os.path.basename(cert)
                _log(f"\n  [{i}/{len(cert_paths)}] {nombre_base}")

                if ext == ".pdf":
                    pdfs_a_combinar.append(cert)
                    _log("  ✅ PDF agregado directamente")
                elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".webp"):
                    dest = os.path.join(tmpdir, f"cert_{i:02d}.pdf")
                    resultado = imagen_a_pdf(cert, dest, log=_log)
                    if resultado:
                        pdfs_a_combinar.append(resultado)
                elif ext == ".docx":
                    resultado = docx_a_pdf(cert, tmpdir, log=_log)
                    if resultado:
                        pdfs_a_combinar.append(resultado)
                else:
                    _log(f"  ⚠️  Formato no soportado: {ext}")

        # ── 5. Combinar todo ──
        _log(f"\n🔗 Combinando {len(pdfs_a_combinar)} archivo(s) en PDF final...")
        combinar_pdfs(pdfs_a_combinar, ruta_salida, log=_log)

        return True

    except Exception as e:
        _log(f"\n❌ Error: {e}")
        return False
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# ──────────────────────────────────────────────
#  INTERFAZ GRÁFICA
# ──────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Paquete Profesional de Hoja de Vida")
        self.configure(bg="#1e1e2e")
        self.resizable(True, True)
        self.cert_lista = []
        self._construir_ui()
        self._centrar(900, 750)

    def _centrar(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _construir_ui(self):
        AZUL    = "#4f8ef7"
        FONDO   = "#1e1e2e"
        TARJETA = "#2a2a3e"
        TEXTO   = "#cdd6f4"
        ENTRADA = "#313244"
        VERDE   = "#a6e3a1"

        estilo = ttk.Style(self)
        estilo.theme_use("clam")
        estilo.configure("TLabel",      background=TARJETA, foreground=TEXTO,  font=("Segoe UI", 10))
        estilo.configure("TEntry",      fieldbackground=ENTRADA, foreground=TEXTO, font=("Segoe UI", 10))
        estilo.configure("TButton",     background=AZUL, foreground="white", font=("Segoe UI", 10, "bold"), padding=6)
        estilo.map("TButton",           background=[("active", "#3a7bd5")])
        estilo.configure("Danger.TButton", background="#f38ba8", foreground="white", font=("Segoe UI", 9, "bold"), padding=4)
        estilo.map("Danger.TButton",    background=[("active", "#e06c8a")])
        estilo.configure("PDF.TButton", background="#40a02b", foreground="white", font=("Segoe UI", 11, "bold"), padding=8)
        estilo.map("PDF.TButton",       background=[("active", "#2d7a1f")])
        estilo.configure("TFrame",      background=TARJETA)
        estilo.configure("TLabelframe", background=TARJETA, foreground=TEXTO)
        estilo.configure("TLabelframe.Label", background=TARJETA, foreground=AZUL, font=("Segoe UI", 10, "bold"))
        estilo.configure("TCheckbutton", background=TARJETA, foreground=TEXTO, font=("Segoe UI", 10))

        scroll_canvas = tk.Canvas(self, bg=FONDO, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=scroll_canvas.yview)
        scroll_canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        scroll_canvas.pack(side="left", fill="both", expand=True)

        frame_main = tk.Frame(scroll_canvas, bg=FONDO)
        scroll_canvas.create_window((0, 0), window=frame_main, anchor="nw")
        frame_main.bind("<Configure>", lambda e: scroll_canvas.configure(
            scrollregion=scroll_canvas.bbox("all")))

        pad = {"padx": 20}

        # ── Título ──
        tk.Label(frame_main, text="📋 Paquete Profesional de Hoja de Vida",
                 bg=FONDO, fg=AZUL, font=("Segoe UI", 15, "bold")).pack(pady=(18, 2), **pad)
        tk.Label(frame_main, text="Combina tu HV y certificaciones en un solo PDF profesional",
                 bg=FONDO, fg="#888", font=("Segoe UI", 9)).pack(pady=(0, 12), **pad)

        # ── Datos personales ──
        fr_datos = ttk.LabelFrame(frame_main, text="  Datos Personales (para la portada)  ")
        fr_datos.pack(fill="x", pady=(0, 10), **pad)

        campos = [
            ("Nombre completo:",    "nombre",   "Juan Pablo Duran Duarte"),
            ("Título profesional:", "titulo",   "Ingeniero Civil"),
            ("Teléfono / WhatsApp:","telefono", "+57 300 000 0000"),
            ("Correo electrónico:", "correo",   "correo@ejemplo.com"),
        ]
        self.vars_datos = {}
        for i, (label, key, placeholder) in enumerate(campos):
            tk.Label(fr_datos, text=label, bg=TARJETA, fg=TEXTO,
                     font=("Segoe UI", 9)).grid(row=i, column=0, sticky="w", padx=10, pady=4)
            var = tk.StringVar(value=placeholder)
            ttk.Entry(fr_datos, textvariable=var, width=55).grid(row=i, column=1, padx=8, pady=4)
            self.vars_datos[key] = var

        # ── Hoja de Vida ──
        fr_hv = ttk.LabelFrame(frame_main, text="  Hoja de Vida Principal  ")
        fr_hv.pack(fill="x", pady=(0, 10), **pad)

        fila_hv = tk.Frame(fr_hv, bg=TARJETA)
        fila_hv.pack(fill="x", padx=10, pady=8)
        self.var_hv = tk.StringVar()
        ttk.Entry(fila_hv, textvariable=self.var_hv, width=52).pack(side="left", padx=(0, 8))
        ttk.Button(fila_hv, text="📂 Seleccionar (.docx / .pdf)",
                   command=self._sel_hv).pack(side="left")

        # ── Certificaciones ──
        fr_cert = ttk.LabelFrame(frame_main, text="  Certificaciones y Soportes  ")
        fr_cert.pack(fill="x", pady=(0, 10), **pad)

        btn_frame = tk.Frame(fr_cert, bg=TARJETA)
        btn_frame.pack(fill="x", padx=10, pady=(8, 4))
        ttk.Button(btn_frame, text="➕ Agregar archivos (.pdf / .jpg / .png / .docx)",
                   command=self._agregar_certs).pack(side="left", padx=(0, 8))
        ttk.Button(btn_frame, text="🗑 Limpiar lista",
                   style="Danger.TButton",
                   command=self._limpiar_certs).pack(side="left")

        # Lista de certificaciones
        fr_lista = tk.Frame(fr_cert, bg=TARJETA)
        fr_lista.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        self.listbox = tk.Listbox(
            fr_lista, bg="#11111b", fg=VERDE,
            font=("Consolas", 9), relief="flat",
            selectmode=tk.SINGLE, height=8,
            selectbackground="#4f8ef7",
        )
        self.listbox.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(fr_lista, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")

        # Botones de reordenar y eliminar
        btn_orden = tk.Frame(fr_cert, bg=TARJETA)
        btn_orden.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Button(btn_orden, text="⬆ Subir",   command=self._subir).pack(side="left", padx=(0, 4))
        ttk.Button(btn_orden, text="⬇ Bajar",   command=self._bajar).pack(side="left", padx=(0, 4))
        ttk.Button(btn_orden, text="✖ Eliminar seleccionado",
                   style="Danger.TButton", command=self._eliminar_sel).pack(side="left")
        self.lbl_cant = tk.Label(btn_orden, text="0 archivo(s)",
                                  bg=TARJETA, fg="#888", font=("Segoe UI", 9))
        self.lbl_cant.pack(side="right", padx=8)

        # ── Opciones ──
        fr_opc = ttk.LabelFrame(frame_main, text="  Opciones  ")
        fr_opc.pack(fill="x", pady=(0, 10), **pad)

        opc_frame = tk.Frame(fr_opc, bg=TARJETA)
        opc_frame.pack(fill="x", padx=10, pady=8)

        self.var_portada = tk.BooleanVar(value=True)
        self.var_separador = tk.BooleanVar(value=True)
        ttk.Checkbutton(opc_frame, text="Incluir portada profesional",
                        variable=self.var_portada).pack(side="left", padx=(0, 20))
        ttk.Checkbutton(opc_frame, text="Incluir página separadora entre HV y certificaciones",
                        variable=self.var_separador).pack(side="left")

        # ── Botón principal ──
        tk.Button(frame_main, text="🚀  GENERAR PAQUETE PDF",
                  bg="#40a02b", fg="white",
                  font=("Segoe UI", 12, "bold"),
                  relief="flat", padx=20, pady=10,
                  cursor="hand2",
                  command=self._generar).pack(pady=(4, 8), **pad)

        # ── Log ──
        fr_log = ttk.LabelFrame(frame_main, text="  Registro de proceso  ")
        fr_log.pack(fill="both", expand=True, pady=(0, 16), **pad)

        self.txt_log = tk.Text(fr_log, height=10, bg="#11111b", fg=VERDE,
                               font=("Consolas", 9), relief="flat",
                               insertbackground=VERDE, wrap="word",
                               state="disabled")
        self.txt_log.pack(fill="both", expand=True, padx=6, pady=6)
        sb2 = ttk.Scrollbar(fr_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb2.set)

        self._log("🚀 Aplicación lista.")
        self._log("   1. Completa tus datos personales")
        self._log("   2. Selecciona tu Hoja de Vida (.docx o .pdf)")
        self._log("   3. Agrega tus certificaciones (en cualquier orden)")
        self._log("   4. Haz clic en GENERAR PAQUETE PDF")

    # ── Helpers ──

    def _log(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.update_idletasks()

    def _sel_hv(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Hoja de Vida",
            filetypes=[
                ("Documentos", "*.pdf *.docx"),
                ("PDF", "*.pdf"),
                ("Word", "*.docx"),
                ("Todos", "*.*"),
            ]
        )
        if ruta:
            self.var_hv.set(ruta)
            self._log(f"📄 HV seleccionada: {os.path.basename(ruta)}")

    def _agregar_certs(self):
        rutas = filedialog.askopenfilenames(
            title="Seleccionar certificaciones",
            filetypes=[
                ("Todos los soportados", "*.pdf *.jpg *.jpeg *.png *.bmp *.docx"),
                ("PDF",    "*.pdf"),
                ("Imágenes", "*.jpg *.jpeg *.png *.bmp"),
                ("Word",   "*.docx"),
                ("Todos",  "*.*"),
            ]
        )
        for r in rutas:
            if r not in self.cert_lista:
                self.cert_lista.append(r)
                self.listbox.insert("end", f"  {len(self.cert_lista):02d}. {os.path.basename(r)}")
                self._log(f"  ➕ {os.path.basename(r)}")
        self.lbl_cant.configure(text=f"{len(self.cert_lista)} archivo(s)")

    def _limpiar_certs(self):
        self.cert_lista.clear()
        self.listbox.delete(0, "end")
        self.lbl_cant.configure(text="0 archivo(s)")
        self._log("🗑 Lista de certificaciones limpiada")

    def _eliminar_sel(self):
        sel = self.listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        nombre = os.path.basename(self.cert_lista[idx])
        self.cert_lista.pop(idx)
        self.listbox.delete(0, "end")
        for i, r in enumerate(self.cert_lista, 1):
            self.listbox.insert("end", f"  {i:02d}. {os.path.basename(r)}")
        self.lbl_cant.configure(text=f"{len(self.cert_lista)} archivo(s)")
        self._log(f"  ✖ Eliminado: {nombre}")

    def _subir(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] == 0:
            return
        i = sel[0]
        self.cert_lista[i], self.cert_lista[i-1] = self.cert_lista[i-1], self.cert_lista[i]
        self._refrescar_lista()
        self.listbox.selection_set(i-1)

    def _bajar(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] >= len(self.cert_lista)-1:
            return
        i = sel[0]
        self.cert_lista[i], self.cert_lista[i+1] = self.cert_lista[i+1], self.cert_lista[i]
        self._refrescar_lista()
        self.listbox.selection_set(i+1)

    def _refrescar_lista(self):
        self.listbox.delete(0, "end")
        for i, r in enumerate(self.cert_lista, 1):
            self.listbox.insert("end", f"  {i:02d}. {os.path.basename(r)}")

    def _generar(self):
        # Validaciones
        if not self.var_hv.get():
            messagebox.showwarning("Atención", "Selecciona la Hoja de Vida primero.")
            return
        if not os.path.exists(self.var_hv.get()):
            messagebox.showerror("Error", "El archivo de HV no existe.")
            return
        if not self.vars_datos["nombre"].get().strip():
            messagebox.showwarning("Atención", "Escribe tu nombre completo.")
            return

        # Ruta de salida
        nombre_sugerido = self.vars_datos["nombre"].get().replace(" ", "_") + "_Paquete_HV.pdf"
        ruta_salida = filedialog.asksaveasfilename(
            title="Guardar paquete PDF",
            initialfile=nombre_sugerido,
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")]
        )
        if not ruta_salida:
            return

        self._log("\n" + "="*50)
        self._log("🚀 INICIANDO GENERACIÓN DEL PAQUETE...")
        self._log("="*50)

        datos = {k: v.get().strip() for k, v in self.vars_datos.items()}

        ok = construir_paquete(
            hv_path=self.var_hv.get(),
            cert_paths=self.cert_lista,
            datos_personales=datos,
            ruta_salida=ruta_salida,
            incluir_portada=self.var_portada.get(),
            incluir_separadores=self.var_separador.get(),
            log=self._log,
        )

        if ok and os.path.exists(ruta_salida):
            size_kb = os.path.getsize(ruta_salida) // 1024
            self._log(f"\n✅ ¡Paquete generado! ({size_kb} KB)")
            self._log(f"📁 {ruta_salida}")
            messagebox.showinfo(
                "✅ ¡Listo!",
                f"Paquete PDF generado exitosamente.\n"
                f"Tamaño: {size_kb} KB\n\n"
                f"{ruta_salida}"
            )
        else:
            messagebox.showerror("Error", "No se pudo generar el paquete.\nRevisa el log para más detalles.")


# ──────────────────────────────────────────────
#  PUNTO DE ENTRADA
# ──────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()

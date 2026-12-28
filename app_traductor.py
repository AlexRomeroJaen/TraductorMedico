import os
import re
import time
import threading
import requests
from pdf2docx import Converter
from docx import Document
from docx.text.paragraph import Paragraph
import pymupdf as fitz
import customtkinter as ctk
from tkinter import filedialog, messagebox

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

# Glosario para corregir falsos amigos y términos médicos frecuentes
REEMPLAZOS_POST_TRADUCCION = [
    (r'\bTU\b', 'TA'),
    (r'\bcolono\b', 'colon'),
    (r'\bColono\b', 'Colon'),
    (r'\btabla-quirúrgica\b', 'postquirúrgica'),
    (r'\btabla-CPRE\b', 'post-CPRE'),
    (r'\bpuesto-papilotom[ií]a\b', 'post-papilotomía'),
    (r'\bFacultado Medicina\b', 'Facultad de Medicina'),
    (r'\bCurso 2022-2023 \(3\.9\)', 'Curso 2022-2023 (3º)'),
    (r'\bpapila de inodoro\b', 'papila de Vater'),
    (r'\bESTRELLIMIENTO\b', 'ESTREÑIMIENTO'),
    (r'\bestrellimiento\b', 'estreñimiento'),
    (r'\(3r\)', '(3º)'),
]


class TraductorDocxApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Traductor Médico CAT → ESP (Vía Word / DOCX)")
        self.geometry("560x440")
        self.resizable(False, False)

        self.ruta_pdf = None
        self.cache_traducciones = {}

        ctk.CTkLabel(
            self, text="Traductor Médico PDF → DOCX",
            font=ctk.CTkFont(size=20, weight="bold")
        ).pack(pady=(22, 4))

        ctk.CTkLabel(
            self, text="Flujo: PDF → Word (.docx) → Traducir todo (tablas y cuadros) → DOCX",
            font=ctk.CTkFont(size=12), text_color="gray"
        ).pack(pady=(0, 18))

        self.btn_seleccionar = ctk.CTkButton(
            self, text="Seleccionar PDF en catalán...", width=240, command=self.seleccionar_pdf
        )
        self.btn_seleccionar.pack(pady=4)

        self.lbl_archivo = ctk.CTkLabel(
            self, text="Ningún archivo seleccionado", text_color="gray", wraplength=480
        )
        self.lbl_archivo.pack(pady=(6, 14))

        frame_paginas = ctk.CTkFrame(self, fg_color="transparent")
        frame_paginas.pack(pady=(0, 16))

        ctk.CTkLabel(
            frame_paginas,
            text="Páginas a convertir y traducir (vacío = todas):",
            font=ctk.CTkFont(size=12)
        ).pack()

        self.entry_paginas = ctk.CTkEntry(
            frame_paginas, width=260, placeholder_text="Ej: 1-5, 10, 20-25"
        )
        self.entry_paginas.pack(pady=(5, 0))

        self.progressbar = ctk.CTkProgressBar(self, width=480)
        self.progressbar.set(0)
        self.progressbar.pack(pady=4)

        self.lbl_estado = ctk.CTkLabel(self, text="", font=ctk.CTkFont(size=12))
        self.lbl_estado.pack(pady=(4, 16))

        self.btn_traducir = ctk.CTkButton(
            self, text="Convertir, Traducir y Guardar .DOCX", width=260, height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            state="disabled", command=self.iniciar_proceso
        )
        self.btn_traducir.pack(pady=4)

    def seleccionar_pdf(self):
        archivo = filedialog.askopenfilename(
            title="Selecciona el PDF médico en catalán",
            filetypes=[("Archivos PDF", "*.pdf")]
        )
        if archivo:
            self.ruta_pdf = archivo
            try:
                doc = fitz.open(archivo)
                total = len(doc)
                doc.close()
                texto = f"{os.path.basename(archivo)} ({total} páginas)"
            except Exception:
                texto = os.path.basename(archivo)
            self.lbl_archivo.configure(text=texto, text_color=("black", "white"))
            self.btn_traducir.configure(state="normal")

    def parsear_paginas(self, texto_paginas: str, total_paginas: int):
        texto_paginas = texto_paginas.strip()
        if not texto_paginas:
            return list(range(total_paginas))

        indices = set()
        for parte in texto_paginas.split(","):
            parte = parte.strip()
            if not parte:
                continue
            if "-" in parte:
                extremos = parte.split("-")
                if len(extremos) != 2:
                    raise ValueError(f"Rango no válido: '{parte}'")
                inicio, fin = int(extremos[0].strip()), int(extremos[1].strip())
                if inicio > fin:
                    inicio, fin = fin, inicio
                for p in range(inicio, fin + 1):
                    if 1 <= p <= total_paginas:
                        indices.add(p - 1)
            else:
                p = int(parte)
                if 1 <= p <= total_paginas:
                    indices.add(p - 1)

        if not indices:
            raise ValueError(f"Ninguna página válida encontrada (el PDF tiene {total_paginas} páginas).")
        return sorted(indices)

    def iniciar_proceso(self):
        try:
            doc_tmp = fitz.open(self.ruta_pdf)
            total_paginas = len(doc_tmp)
            doc_tmp.close()
            paginas_seleccionadas = self.parsear_paginas(self.entry_paginas.get(), total_paginas)
        except ValueError as e:
            messagebox.showwarning("Selección de páginas no válida", str(e))
            return

        sufijo = "_ES.docx" if len(paginas_seleccionadas) == total_paginas else "_ES_seleccion.docx"
        ruta_salida = filedialog.asksaveasfilename(
            title="Guardar Word traducido como...",
            defaultextension=".docx",
            initialfile=os.path.basename(self.ruta_pdf).replace(".pdf", sufijo),
            filetypes=[("Documento Word", "*.docx")]
        )
        if not ruta_salida:
            return

        self.btn_traducir.configure(state="disabled")
        self.btn_seleccionar.configure(state="disabled")
        self.entry_paginas.configure(state="disabled")
        threading.Thread(
            target=self.procesar_pdf_a_docx,
            args=(self.ruta_pdf, ruta_salida, paginas_seleccionadas),
            daemon=True
        ).start()

    def postprocesar_traduccion(self, texto: str) -> str:
        texto = texto.replace("*", "")
        for patron, reemplazo in REEMPLAZOS_POST_TRADUCCION:
            texto = re.sub(patron, reemplazo, texto)
        return texto

    def traducir_lote(self, textos: list[str]) -> list[str]:
        """Traduce una lista de párrafos en peticiones agrupadas para evitar bloqueos."""
        if not textos:
            return textos

        separador = "\n[[[SEP]]]\n"
        pendientes = []
        for t in textos:
            limpio = t.strip()
            if limpio and any(c.isalpha() for c in limpio) and limpio not in self.cache_traducciones:
                if limpio not in pendientes:
                    pendientes.append(limpio)

        if pendientes:
            url = "https://translate.googleapis.com/translate_a/single"
            lote_actual, largo_actual = [], 0
            lotes = []
            for p in pendientes:
                if largo_actual + len(p) > 3500 and lote_actual:
                    lotes.append(lote_actual)
                    lote_actual, largo_actual = [p], len(p)
                else:
                    lote_actual.append(p)
                    largo_actual += len(p) + len(separador)
            if lote_actual:
                lotes.append(lote_actual)

            for sublote in lotes:
                texto_unido = separador.join(sublote)
                params = {
                    "client": "gtx",
                    "sl": "ca",
                    "tl": "es",
                    "dt": "t",
                    "q": texto_unido
                }
                try:
                    r = requests.get(url, params=params, timeout=25)
                    r.raise_for_status()
                    datos = r.json()
                    traducido_unido = "".join(parte[0] for parte in datos[0] if parte[0])
                    partes = traducido_unido.split("[[[SEP]]]")

                    if len(partes) == len(sublote):
                        for orig, trad in zip(sublote, partes):
                            self.cache_traducciones[orig] = self.postprocesar_traduccion(trad.strip())
                    else:
                        # Si Google alteró algún separador, traduce ese sublote uno a uno
                        for orig in sublote:
                            p = {"client": "gtx", "sl": "ca", "tl": "es", "dt": "t", "q": orig}
                            rr = requests.get(url, params=p, timeout=15)
                            rr.raise_for_status()
                            d = rr.json()
                            tr = "".join(parte[0] for parte in d[0] if parte[0])
                            self.cache_traducciones[orig] = self.postprocesar_traduccion(tr.strip())
                            time.sleep(0.25)
                    time.sleep(0.7)
                except Exception as e:
                    print(f"ERROR al traducir lote: {e}")

        return [self.cache_traducciones.get(t.strip(), t) for t in textos]

    def recolectar_parrafos(self, doc: Document):
        """Recorre TODO el documento: párrafos, tablas, tablas anidadas, cabeceras, pies y cuadros de texto."""
        vistos = set()
        unicos = []

        def anadir_parrafo(p):
            if p is None:
                return
            el_id = id(p._element)
            if el_id not in vistos and p.text.strip():
                vistos.add(el_id)
                unicos.append(p)

        def recorrer_tabla(tabla):
            for fila in tabla.rows:
                for celda in fila.cells:
                    for p in celda.paragraphs:
                        anadir_parrafo(p)
                    # Tablas anidadas dentro de celdas
                    for subtabla in celda.tables:
                        recorrer_tabla(subtabla)

        # 1. Párrafos principales
        for p in doc.paragraphs:
            anadir_parrafo(p)

        # 2. Tablas y tablas anidadas
        for tabla in doc.tables:
            recorrer_tabla(tabla)

        # 3. Encabezados y pies de página
        for seccion in doc.sections:
            for p in seccion.header.paragraphs:
                anadir_parrafo(p)
            for t in seccion.header.tables:
                recorrer_tabla(t)
            for p in seccion.footer.paragraphs:
                anadir_parrafo(p)
            for t in seccion.footer.tables:
                recorrer_tabla(t)

        # 4. Cuadros de texto / formas flotantes (w:txbxContent)
        ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        for txbx in doc.element.body.findall('.//w:txbxContent', ns):
            for p_elem in txbx.findall('.//w:p', ns):
                anadir_parrafo(Paragraph(p_elem, doc))

        return unicos

    def reemplazar_texto_parrafo(self, parrafo, nuevo_texto: str):
        """Reemplaza el texto conservando el formato (fuente, tamaño, color, negrita) del primer run."""
        if not parrafo.runs:
            parrafo.text = nuevo_texto
            return
        parrafo.runs[0].text = nuevo_texto
        for run in parrafo.runs[1:]:
            run.text = ""

    def procesar_pdf_a_docx(self, entrada, salida, paginas_seleccionadas):
        docx_temp = salida.replace(".docx", "_temp_cat.docx")
        try:
            self.actualizar_ui("Paso 1/3: Convirtiendo PDF a Word (.docx)...", 0.1)
            cv = Converter(entrada)
            cv.convert(docx_temp, pages=paginas_seleccionadas)
            cv.close()

            self.actualizar_ui("Paso 2/3: Analizando párrafos, tablas y cuadros de texto...", 0.35)
            doc = Document(docx_temp)
            parrafos = self.recolectar_parrafos(doc)
            total = len(parrafos)

            if total > 0:
                textos = [p.text for p in parrafos]
                tam_bloque = 25
                for i in range(0, total, tam_bloque):
                    progreso = 0.35 + (i / total) * 0.55
                    self.actualizar_ui(
                        f"Paso 2/3: Traduciendo {min(i + tam_bloque, total)}/{total} bloques...",
                        progreso
                    )
                    sub_parrafos = parrafos[i:i + tam_bloque]
                    sub_textos = textos[i:i + tam_bloque]
                    traducidos = self.traducir_lote(sub_textos)
                    for p, trad in zip(sub_parrafos, traducidos):
                        self.reemplazar_texto_parrafo(p, trad)

            self.actualizar_ui("Paso 3/3: Guardando documento Word final...", 0.95)
            doc.save(salida)

            if os.path.exists(docx_temp):
                os.remove(docx_temp)

            self.after(0, lambda: messagebox.showinfo(
                "¡Listo!",
                f"Se ha generado el Word traducido en:\n{salida}\n\n"
                "Puedes abrirlo en Word para revisar o exportarlo a PDF."
            ))
            self.actualizar_ui("¡Proceso completado!", 1.0)
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Error", f"Ocurrió un error:\n{str(e)}"))
            self.actualizar_ui("Error en el proceso.", 0)
        finally:
            if os.path.exists(docx_temp):
                try:
                    os.remove(docx_temp)
                except Exception:
                    pass
            self.after(0, lambda: self.btn_traducir.configure(state="normal"))
            self.after(0, lambda: self.btn_seleccionar.configure(state="normal"))
            self.after(0, lambda: self.entry_paginas.configure(state="normal"))

    def actualizar_ui(self, texto, progreso):
        self.after(0, lambda: self.lbl_estado.configure(text=texto))
        self.after(0, lambda: self.progressbar.set(progreso))


if __name__ == "__main__":
    app = TraductorDocxApp()
    app.mainloop()
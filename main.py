import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
from docx import Document
import os, shutil, tempfile


def leer_excel(ruta):
    wb = openpyxl.load_workbook(ruta)
    ws = wb.active

    categorias = {}
    categoria_actual = None

    NO_IGNORAR = ["Bancos", "Clientes", "Proovedores", "Despachante de aduanas", "Intercompanys", "Abogados"]

    empresa = ws["A4"].value or ws["C4"].value
    fecha_raw = ws["C5"].value
    fecha_excel = fecha_raw.replace("Auditoría al ", "") if fecha_raw else ""
    mail1 = ws["G4"].value
    mail2 = ws["L4"].value

    datos_generales = {
        "empresa": empresa,
        "fecha": fecha_excel,
        "mail1": mail1,
        "mail2": mail2
    }

    for row in ws.iter_rows(min_row=10):
        nro = row[0].value
        celda_nombre = row[1]
        nombre = celda_nombre.value

        if nombre is None:
            continue

        if celda_nombre.font.bold and nro is None and nombre.strip() in NO_IGNORAR:
            categoria_actual = nombre.strip()
            categorias[categoria_actual] = []
        elif categoria_actual and not celda_nombre.font.bold:
            categorias[categoria_actual].append(nombre.strip())

    return categorias, datos_generales


def reemplazar_word(ruta_plantilla, reemplazos, ruta_salida):
    doc = Document(ruta_plantilla)
    for parrafo in doc.paragraphs:
        for clave, valor in reemplazos.items():
            if clave in parrafo.text:
                for run in parrafo.runs:
                    run.text = run.text.replace(clave, valor)
    doc.save(ruta_salida)


def descargar(ruta_temp, nombre):
    destino = filedialog.asksaveasfilename(
        title="Guardar como",
        defaultextension=".docx",
        initialfile=nombre,
        filetypes=[("Documento Word", ".docx")]
    )
    if destino:
        shutil.copy(ruta_temp, destino)
        messagebox.showinfo("Listo", f"{nombre} guardado correctamente")


# ─── CLASES DE VISTAS ────────────────────────────────────────────────────────

class VistaSeleccion(tk.Frame):
    """Pantalla principal: cargar excel, elegir categoría, ingresar fecha."""

    def __init__(self, master, on_generar, on_excel_cargado, datos=None, datos_generales=None, fecha=""):
        super().__init__(master)
        self.on_generar = on_generar
        self.on_excel_cargado = on_excel_cargado
        self.datos = datos
        self.datos_generales = datos_generales
        self.categoria_elegida = tk.StringVar(value="ninguna")

        # 1. Título
        tk.Label(self, text="Generador de Circulares", font=("Arial", 16, "bold")).pack(pady=20)

        # 2. Botón excel
        tk.Button(self, text="Cargar Excel", width=20, command=self._cargar_excel).pack(pady=5)

        # 3. Fecha
        tk.Label(self, text="Fecha:").pack()
        self.campo_fecha = tk.Entry(self, width=30)
        self.campo_fecha.pack(pady=5)
        if fecha:
            self.campo_fecha.insert(0, fecha)

        # 4. Frame categorías
        self.frame_categorias = tk.Frame(self)
        self.frame_categorias.pack(fill="both", expand=True, padx=10)

        # 5. Botón generar (oculto hasta cargar excel)
        self.btn_generar = tk.Button(
            self, text="GENERAR", width=20, bg="green", fg="white",
            command=self._generar
        )

        if self.datos:
            self._mostrar_categorias()

    def _cargar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Excel",
            filetypes=[("Archivos Excel", "*.xlsx")]
        )
        if not ruta:
            return

        self.datos, self.datos_generales = leer_excel(ruta)
        self.on_excel_cargado(self.datos, self.datos_generales)  # avisa al App
        self._mostrar_categorias()

        # Limpiar categorías anteriores
        for w in self.frame_categorias.winfo_children():
            w.destroy()

        tk.Label(self.frame_categorias, text="Elegí una categoría:").pack()
        for categoria in self.datos.keys():
            tk.Radiobutton(
                self.frame_categorias,
                text=categoria,
                variable=self.categoria_elegida,
                value=categoria
            ).pack()

        self.btn_generar.pack(pady=20)
    
    def _mostrar_categorias(self):
        for w in self.frame_categorias.winfo_children():
            w.destroy()
        tk.Label(self.frame_categorias, text="Elegí una categoría:").pack()
        for categoria in self.datos.keys():
            tk.Radiobutton(
                self.frame_categorias,
                text=categoria,
                variable=self.categoria_elegida,
                value=categoria
            ).pack()
        self.btn_generar.pack(pady=20)

    def _generar(self):
        categoria = self.categoria_elegida.get()
        if categoria == "ninguna":
            messagebox.showwarning("Atención", "Elegí una categoría primero.")
            return
        self.on_generar(
            self.datos,
            self.datos_generales,
            categoria,
            self.campo_fecha.get()
        )


class VistaResultados(tk.Frame):
    """Pantalla de resultados con scroll y botón volver."""

    def __init__(self, master, archivos, on_volver):
        super().__init__(master)
        self.on_volver = on_volver

        tk.Button(self, text="← Volver", command=self._volver).pack(anchor="w", pady=5, padx=10)

        # ── Canvas + Scrollbar ──────────────────────────────────────────────
        container = tk.Frame(self)
        container.pack(fill="both", expand=True, padx=10)

        canvas = tk.Canvas(container, borderwidth=0, highlightthickness=0)
        scrollbar = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
        self.frame_lista = tk.Frame(canvas)

        self.frame_lista.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((canvas.winfo_reqwidth() / 2, 0), window=self.frame_lista, anchor="n")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Scroll con rueda del mouse
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", lambda ev: canvas.yview_scroll(int(-1*(ev.delta/120)), "units")))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(
        canvas.find_all()[0], width=e.width
        ))

        # ── Filas de archivos ───────────────────────────────────────────────
        for entidad, ruta in archivos:
            fila = tk.Frame(self.frame_lista)
            fila.pack(anchor="center", pady=2)
            tk.Label(fila, text=entidad, width=30, anchor="w").pack(side="left")
            tk.Button(
                fila, text="⬇ Descargar",
                command=lambda r=ruta, e=entidad: descargar(r, e)
            ).pack(side="left")

    def _volver(self):
        self.destroy()
        self.on_volver()


# ─── CONTROLADOR ─────────────────────────────────────────────────────────────

class App:
    def __init__(self, root):
        self.root = root
        self.datos = None
        self.datos_generales = None
        self.fecha = ""
        root.title("Generador de Circulares")
        root.geometry("600x500")
        self._mostrar_seleccion()

    def _mostrar_seleccion(self):
        self.vista = VistaSeleccion(
            self.root,
            on_generar=self._on_generar,
            on_excel_cargado=self._on_excel_cargado,
            datos=self.datos,
            datos_generales=self.datos_generales,
            fecha = self.fecha
        )
        self.vista.pack(fill="both", expand=True)

    def _on_excel_cargado(self, datos, datos_generales):
        self.datos = datos
        self.datos_generales = datos_generales

    def _on_generar(self, datos, datos_generales, categoria, fecha):
        self.fecha = fecha
        self.vista.pack_forget()
        self.vista.destroy()

        BASE = os.path.dirname(os.path.abspath(__file__))
        carpeta_temp = tempfile.mkdtemp()
        archivos_generados = []

        for entidad in datos[categoria]:
            reemplazos = {
                "{{FECHAHABIL}}": fecha or "",
                "{{DIRIGIDO}}": entidad or "",
                "{{FECHA}}": datos_generales["fecha"] or "",
                "{{EMPRESA}}": datos_generales["empresa"] or "",
                "{{MAIL1}}": datos_generales["mail1"] or "",
                "{{MAIL2}}": datos_generales["mail2"] or "",
            }
            ruta_salida = os.path.join(carpeta_temp, f"{entidad}.docx")
            reemplazar_word(
                os.path.join(BASE, "plantillas", f"{categoria}.docx"),
                reemplazos,
                ruta_salida
            )
            archivos_generados.append((entidad, ruta_salida))

        vista_res = VistaResultados(self.root, archivos_generados, on_volver=self._mostrar_seleccion)
        vista_res.pack(fill="both", expand=True)


# ─── MAIN ─────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()





'''
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
from docx import Document
import os, shutil, tempfile




def leer_excel(ruta):
    wb = openpyxl.load_workbook(ruta)
    ws = wb.active #abro el excel

    categorias = {}       # {"Bancos": ["Banco BBVA", "Banco Galicia"], "Abogados": [...]}
    categoria_actual = None #categoria actual mientras recorremos

    NO_IGNORAR = ["Bancos", "Clientes", "Proovedores", "Despachante de aduanas", "Intercompanys", "Abogados"]

    for row in ws.iter_rows(min_row=10): #recorro excel desde la fila 10
        nro = row[0].value #columna Nro(1ra)
        celda_nombre = row[1] #columna nombre(2da)
        nombre = celda_nombre.value

        if nombre is None: #salto las filas vacias
            continue

        if celda_nombre.font.bold and nro is None and nombre.strip() in NO_IGNORAR:
            # es categoría
            categoria_actual = nombre.strip()
            categorias[categoria_actual] = []

        elif categoria_actual and not celda_nombre.font.bold:
            #es entidad
            categorias[categoria_actual].append(nombre.strip())

        empresa = ws["A4"].value or ws["C4"].value
        fecha_raw = ws["C5"].value
        fecha_excel = fecha_raw.replace("Auditoría al ", "") if fecha_raw else ""
        mail1 = ws["G4"].value
        mail2 = ws["L4"].value

        datos_generales = {
            "empresa" : empresa,
            "fecha" : fecha_excel,
            "mail1" : mail1,
            "mail2" : mail2
        }

    return categorias, datos_generales



def cargar_excel():
    global datos, datos_generales
    ruta = filedialog.askopenfilename(
        title = "Seleccionar Excel",
        filetypes=[("Archivos Excel", "*.xlsx")]
    )
    if ruta:
        datos, datos_generales = leer_excel(ruta)
        #agrego los botones en base a los datos
        tk.Label(ventana, text="Elegí una categoria: ").pack()
        for categoria in datos.keys():
            tk.Radiobutton(
                ventana,
                text=categoria,
                variable=categoria_elegida,
                value=categoria
            ).pack()
            
    btn_generar.pack(pady=20)


def reemplazar_word(ruta_plantilla, reemplazos, ruta_salida):
    doc = Document(ruta_plantilla)
    
    for parrafo in doc.paragraphs:
        for clave, valor in reemplazos.items():
            if clave in parrafo.text:
                for run in parrafo.runs:
                    run.text = run.text.replace(clave, valor)
    
    doc.save(ruta_salida) #guardo doc nuevo

def descargar(ruta_temp, nombre):
    destino = filedialog.asksaveasfilename(
        title = "Guardar como",
        defaultextension=".docx",
        initialfile=nombre,
        filetypes=[("Documento Word", ".docx")]
    )
    if destino:
        shutil.copy(ruta_temp, destino),
        messagebox.showinfo("Listo", f"{nombre} guardado correctamente")


def volver():
    for widget in frame_resultados.winfo_children():
        widget.destroy()
    for widget in ventana.pack_slaves():
        if isinstance(widget, tk.Radiobutton) or (isinstance(widget, tk.Label) and widget.cget("text") == "Elegí una categoria: "):
            widget.destroy()
    categoria_elegida.set("ninguna")
    btn_generar.pack_forget()


def mostrar_resultados(archivos):
    #Limpio resultados anteriores si es que los hay
    for widget in frame_resultados.winfo_children():
        widget.destroy()

    tk.Button(
        frame_resultados,
        text = "← Volver",
        command = volver,
    ).pack(anchor="w", pady=5)
    
    for entidad, ruta in archivos:
        fila = tk.Frame(frame_resultados)
        fila.pack(fill = "x", pady = 2)

        tk.Label(fila, text=entidad, width = 30, anchor = "w").pack(side = "left")

        tk.Button(
            fila,
            text = "⬇ Descargar",
            command = lambda r = ruta, e = entidad: descargar(r,e)
        ).pack(side = "left")




def generar_words(datos, datos_generales):
    categoria = categoria_elegida.get()
    entidades = datos[categoria]
    fecha = campo_fecha.get()
    BASE = os.path.dirname(os.path.abspath(__file__))
    carpeta_temp = tempfile.mkdtemp()
    archivos_generados = []

    for entidad in entidades:
        reemplazos = {
            "{{FECHAHABIL}}": fecha or "",
            "{{DIRIGIDO}}": entidad or "",
            "{{FECHA}}": datos_generales["fecha"] or "",
            "{{EMPRESA}}": datos_generales["empresa"] or "",
            "{{MAIL1}}": datos_generales["mail1"] or "",
            "{{MAIL2}}": datos_generales["mail2"] or "",
        }

        ruta_salida = os.path.join(carpeta_temp, f"{entidad}.docx")

        reemplazar_word(
            os.path.join(BASE, "plantillas", f"{categoria}.docx"),
            reemplazos,
            ruta_salida
        )
        print(f"Generado: {entidad}")
        archivos_generados.append((entidad, ruta_salida))
    mostrar_resultados(archivos_generados)

#-----VENTANA PRINCIPAL-----
ventana = tk.Tk()
ventana.title("Generador de Circulares")
ventana.geometry("600x500")

#------TITULO--------
titulo = tk.Label(ventana, text = "Generador de Circulares", font = ("Arial", 16, "bold"))
titulo.pack(pady = 20)

#---BOTON PARA CARGAR EXCEL-----
btn_excel = tk.Button(ventana, text = "Cargar Excel", width=20, command = cargar_excel)
btn_excel.pack(pady=5)

#--CAMPO FECHA HABIL---
tk.Label(ventana, text="Fecha:").pack()
campo_fecha = tk.Entry(ventana, width=30)
campo_fecha.pack(pady=5)

# --- BOTÓN GENERAR ---
btn_generar = tk.Button(ventana, text="GENERAR", width=20, bg="green", fg="white", command=lambda: generar_words(datos, datos_generales))

frame_resultados = tk.Frame(ventana)
frame_resultados.pack(pady=10)


categoria_elegida = tk.StringVar(value="ninguna") #botoncito para la categoria que vaya a elegir


# --- INICIAR VENTANA ---
ventana.mainloop()
'''
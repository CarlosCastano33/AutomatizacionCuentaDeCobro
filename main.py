
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from docxtpl import DocxTemplate
from num2words import num2words
import os
import sys

# --------------------------------
# CONFIGURACION
# --------------------------------

VENTANA_TITULO = "Automatizador de Cuentas de Cobro"
######################## 

# DIRECCION DE PLANTILLA

# Ubicación de los recursos del programa
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
    RECURSOS_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RECURSOS_DIR = BASE_DIR

# Carpetas del programa
CARPETA_PLANTILLAS = os.path.join(
    RECURSOS_DIR, "plantillas"
)

CARPETA_GENERADOS = os.path.join(
    BASE_DIR, "generados"
)

# Crear carpeta de documentos generados
os.makedirs(CARPETA_GENERADOS, exist_ok=True)

##########################
os.makedirs(CARPETA_GENERADOS, exist_ok=True)

# --------------------------------
# FUNCION PARA GENERAR DOCUMENTO
# --------------------------------

def generar_documento():

    try:
        datos = {
            campo: entrada.get().strip()
            for campo, entrada in entradas.items()
        }

        # Validar campos
        if any(not valor for valor in datos.values()):
            messagebox.showwarning(
                "Campos incompletos",
                "Por favor completa todos los campos."
            )
            return

        # Validar valor numerico
        valor = int(
            datos["Valor a pagar:"].replace(".", "")
            .replace(",", "").replace("$", "").replace(" ", "")
        )

        if valor <= 0:
            raise ValueError("El valor debe ser mayor que cero.")

        # Cargar plantilla
        ruta_plantilla = os.path.join(
            CARPETA_PLANTILLAS,
            "cuenta_cobro.docx"
        )

        if not os.path.exists(ruta_plantilla):
            messagebox.showerror(
                "Error",
                "No se encuentra la plantilla de Word."
            )
            return

        documento = DocxTemplate(ruta_plantilla)

        # Datos para Word
        contexto = {
            "fecha": datos["Fecha:"],
            "acreedor": datos["Acreedor:"],
            "cedula": datos["Cédula:"],
            "valor": datos["Valor a pagar:"],
            "concepto": datos["Concepto:"],
            "valor": f"{valor:,}".replace(",", "."),
            "valor_letras": (
                num2words(valor, lang="es").upper()
                + " PESOS"
            )
        }

        documento.render(contexto)

        # Seleccionar destino
        ruta_guardado = filedialog.asksaveasfilename(
            initialdir=CARPETA_GENERADOS,
            initialfile=f"Cuenta_{datos['Acreedor:']}.docx",
            defaultextension=".docx",
            filetypes=[("Documento Word", "*.docx")]
        )

        if not ruta_guardado:
            return

        documento.save(ruta_guardado)

        messagebox.showinfo(
            "Proceso terminado",
            "La cuenta de cobro se generó correctamente."
        )

    except ValueError as error:
        messagebox.showerror(
            "Dato incorrecto",
            str(error) or "El valor debe ser numérico."
        )

    except Exception as error:
        messagebox.showerror(
            "Error",
            f"No fue posible generar el documento:\n{error}"
        )


# --------------------------------
# INTERFAZ GRAFICA
# --------------------------------

ventana = tk.Tk()
ventana.title(VENTANA_TITULO)
ventana.geometry("750x550")
ventana.resizable(False, False)
ventana.configure(bg="#F3F4F6")

titulo = tk.Label(
    ventana,
    text="AUTOMATIZADOR DE CUENTAS DE COBRO",
    font=("Arial", 17, "bold"),
    bg="#F3F4F6",
    fg="#1E3A8A"
)
titulo.pack(pady=25)

subtitulo = tk.Label(
    ventana,
    text="Sistema de generación automática de documentos",
    font=("Arial", 10),
    bg="#F3F4F6"
)
subtitulo.pack()

# Formulario
formulario = tk.Frame(ventana, bg="#F3F4F6")
formulario.pack(pady=30)

campos = [
    "Fecha:",
    "Acreedor:",
    "Cédula:",
    "Valor a pagar:",
    "Concepto:"
]

entradas = {}

for i, campo in enumerate(campos):

    etiqueta = tk.Label(
        formulario,
        text=campo,
        font=("Arial", 10),
        bg="#F3F4F6",
        width=23,
        anchor="w"
    )

    etiqueta.grid(row=i, column=0, pady=7)

    entrada = ttk.Entry(formulario, width=42)
    entrada.grid(row=i, column=1, pady=7)

    entradas[campo] = entrada

# Boton de generacion
boton = tk.Button(
    ventana,
    text="GENERAR CUENTA DE COBRO",
    font=("Arial", 11, "bold"),
    bg="#1E3A8A",
    fg="white",
    padx=20,
    pady=10,
    cursor="hand2",
    command=generar_documento
)

boton.pack(pady=20)

ventana.mainloop()

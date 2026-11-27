import json
import os
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog
import flet as ft

from components import crear_tarjeta_candidato
from pptx_generator import generar_fichas_multiples


if getattr(sys, "frozen", False):
    # Ruta cuando corre como .exe
    BASE_DIR = sys._MEIPASS
else:
    # Ruta normal en desarrollo (sube desde src/ a la raíz)
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

PLANTILLA_POR_DEFECTO = os.path.join(BASE_DIR, "docs", "presentacion candidatos.pptx")

# Tkinter oculto para diálogos nativos y portapapeles
root = tk.Tk()
root.withdraw()
root.wm_attributes("-topmost", 1)

def abrir_carpeta(ruta):
    if sys.platform == "win32":
        os.startfile(ruta)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", ruta])
    else:
        subprocess.Popen(["xdg-open", ruta])


def main(page: ft.Page):
    page.title = "Generador de Fichas de Candidatos PPTX"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.bgcolor = ft.Colors.BLUE_GREY_50
    page.scroll = ft.ScrollMode.AUTO
    page.padding = 24
    page.window.width = 1100
    page.window.height = 750

    lbl_status = ft.Text("", weight=ft.FontWeight.BOLD, size=14)
    def mostrar_mensaje(texto: str, es_error: bool = False):
        lbl_status.value = f"❌ {texto}" if es_error else f"✅ {texto}"
        lbl_status.color = ft.Colors.RED_700 if es_error else ft.Colors.GREEN_700
        print(lbl_status.value)  # También lo imprime en consola

        snack = ft.SnackBar(
            content=ft.Text(texto, color=ft.Colors.WHITE, weight=ft.FontWeight.W_500),
            bgcolor=ft.Colors.RED_600 if es_error else ft.Colors.GREEN_700,
            duration=4000,
        )
        page.overlay.append(snack)
        snack.open = True
        page.update()

    # --- Campos de Archivos ---
    plantilla_inicial = PLANTILLA_POR_DEFECTO if os.path.exists(PLANTILLA_POR_DEFECTO) else ""
    txt_plantilla = ft.TextField(
        label="Plantilla PPTX",
        value=plantilla_inicial,
        hint_text="Selecciona una plantilla .pptx...",
        expand=True,
        read_only=True,
        dense=True,
        prefix_icon=ft.Icons.SLIDESHOW,
    )
    txt_carpeta = ft.TextField(
        label="Carpeta de Destino",
        value=os.getcwd(),
        expand=True,
        read_only=True,
        dense=True,
        prefix_icon=ft.Icons.FOLDER,
    )
    txt_nombre_archivo = ft.TextField(
        label="Nombre del Archivo de Salida",
        value="Fichas_Candidatos",
        suffix=ft.Text(".pptx"),
        width=320,
        dense=True,
        prefix_icon=ft.Icons.DESCRIPTION,
    )

    # --- Campos Globales ---
    txt_vacante = ft.TextField(label="Vacante", value="", expand=True, dense=True)
    txt_ubicacion = ft.TextField(label="Ubicación", value="", expand=True, dense=True)
    txt_fecha = ft.TextField(label="Fecha", value="", width=180, dense=True)
    txt_reclutador = ft.TextField(label="Reclutador", value="", expand=True, dense=True)

    # --- Contenedor de Candidatos ---
    candidatos_container = ft.Column(spacing=16)
    contador_candidatos = ft.Text("1 candidato", size=14, color=ft.Colors.BLUE_GREY_600, weight=ft.FontWeight.W_500)

    def actualizar_contador():
        total = len(candidatos_container.controls)
        contador_candidatos.value = f"{total} {'candidato' if total == 1 else 'candidatos'}"
        page.update()

    def renumerar_candidatos():
        for idx, card in enumerate(candidatos_container.controls, start=1):
            card.actualizar_numero(idx)

    def eliminar_candidato(card_control):
        if len(candidatos_container.controls) <= 1:
            mostrar_mensaje("Debe existir al menos un candidato en la lista.", es_error=True)
            return
        candidatos_container.controls.remove(card_control)
        renumerar_candidatos()
        actualizar_contador()

    def agregar_candidato(e=None, datos=None):
        siguiente_num = len(candidatos_container.controls) + 1
        nueva_tarjeta = crear_tarjeta_candidato(
            page=page,
            numero_inicial=siguiente_num,
            on_delete=eliminar_candidato,
            datos_iniciales=datos,
        )
        candidatos_container.controls.append(nueva_tarjeta)
        actualizar_contador()

    # --- Selectores de Archivo ---
    def seleccionar_plantilla(e):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Plantilla PPTX",
            filetypes=[("Archivos PPTX", "*.pptx")],
        )
        if ruta:
            txt_plantilla.value = ruta
            page.update()

    def seleccionar_carpeta(e):
        carpeta = filedialog.askdirectory(title="Seleccionar Carpeta de Destino")
        if carpeta:
            txt_carpeta.value = carpeta
            page.update()

    # --- Funciones JSON (Barra Superior) ---
    def cargar_json(e):
        ruta_json = filedialog.askopenfilename(
            title="Seleccionar archivo JSON",
            filetypes=[("Archivos JSON", "*.json")],
        )
        if not ruta_json:
            return

        try:
            with open(ruta_json, "r", encoding="utf-8") as f:
                data = json.load(f)

            txt_vacante.value = data.get("vacante", "")
            txt_ubicacion.value = data.get("ubicacion", "")
            txt_fecha.value = data.get("fecha", "")
            txt_reclutador.value = data.get("reclutador", "")

            candidatos_container.controls.clear()
            lista_json = data.get("candidatos", [])

            if not lista_json:
                agregar_candidato()
            else:
                for cand in lista_json:
                    agregar_candidato(datos=cand)

            mostrar_mensaje("Datos cargados correctamente desde el JSON.")
        except Exception as ex:
            mostrar_mensaje(f"Error al leer el JSON: {ex}", es_error=True)

    def guardar_json(e):
        ruta_destino = filedialog.asksaveasfilename(
            title="Guardar respaldo JSON",
            defaultextension=".json",
            filetypes=[("Archivos JSON", "*.json")],
        )
        if not ruta_destino:
            return

        payload = {
            "vacante": txt_vacante.value,
            "ubicacion": txt_ubicacion.value,
            "fecha": txt_fecha.value,
            "reclutador": txt_reclutador.value,
            "candidatos": [],
        }

        for card in candidatos_container.controls:
            d = card.inputs_data
            payload["candidatos"].append({k: v.value for k, v in d.items()})

        try:
            with open(ruta_destino, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=4, ensure_ascii=False)
            mostrar_mensaje("Respaldo JSON guardado con éxito.")
        except Exception as ex:
            mostrar_mensaje(f"Error al guardar JSON: {ex}", es_error=True)

    def copiar_formato_json(e):
        ejemplo_json = {
            "vacante": "Ej. Desarrollador Full Stack",
            "ubicacion": "Ej. Guadalajara (Híbrido)",
            "fecha": "Ej. Noviembre 2026",
            "reclutador": "Ej. Juan Pérez",
            "candidatos": [
                {
                    "nombre": "Ej. Ana Gómez",
                    "num": "01",
                    "are": "Tecnología",
                    "loca": "GDL",
                    "dispo": "Inmediata",
                    "type": "Indefinido",
                    "xp1": "5 años en desarrollo backend con Python y Node.js",
                    "xp2": "Liderazgo de equipo en proyectos ágiles",
                    "xp3": "Migración de arquitectura a la nube (AWS)",
                    "aca1": "Ingeniería en Sistemas Computacionales",
                    "aca2": "Certificación AWS Solutions Architect",
                    "aca3": "Diplomado en Ciberseguridad",
                    "logro1": "Reducción de un 40% en tiempos de respuesta de APIs",
                    "logro2": "Implementación exitosa de CI/CD automatizado",
                    "logro3": "Reconocimiento al mejor desempeño anual",
                    "retos1": "Adaptación a entornos altamente dinámicos",
                    "retos2": "Gestión de equipos multidisciplinarios",
                    "candiClave1": "Alto enfoque analítico y resolución de problemas",
                    "candiClave2": "Excelente comunicación técnica",
                    "aspFort1": "Dominio avanzado de bases de datos relacionales",
                    "aspFort2": "Resiliencia ante la presión operativa",
                }
            ],
        }
        texto_json = json.dumps(ejemplo_json, indent=4, ensure_ascii=False)
        root.clipboard_clear()
        root.clipboard_append(texto_json)
        root.update()
        mostrar_mensaje("Formato JSON copiado al portapapeles.")

    # --- Generación de PPTX ---
    btn_abrir_destino = ft.Button(
        "Abrir Carpeta",
        icon=ft.Icons.FOLDER_OPEN,
        visible=False,
        on_click=lambda _: abrir_carpeta(txt_carpeta.value),
        color=ft.Colors.INDIGO_700,
        bgcolor=ft.Colors.INDIGO_50,
    )

    def ejecutar_generacion(e):
        if not txt_plantilla.value or not os.path.exists(txt_plantilla.value):
            mostrar_mensaje("La plantilla PPTX no existe o no fue seleccionada.", es_error=True)
            return
        if not txt_carpeta.value:
            mostrar_mensaje("Selecciona la carpeta de destino.", es_error=True)
            return
        if not txt_nombre_archivo.value.strip():
            mostrar_mensaje("Ingresa un nombre para el archivo de salida.", es_error=True)
            return

        nombre_archivo = txt_nombre_archivo.value.strip()
        if not nombre_archivo.endswith(".pptx"):
            nombre_archivo += ".pptx"

        ruta_salida_completa = os.path.join(txt_carpeta.value, nombre_archivo)

        datos_globales = {
            "{{vac}}": txt_vacante.value,
            "{{ubi}}": txt_ubicacion.value,
            "{{date}}": txt_fecha.value,
            "{{reclu}}": txt_reclutador.value,
        }

        lista_datos = []
        for card in candidatos_container.controls:
            d = card.inputs_data
            if not d["nombre"].value.strip():
                continue

            lista_datos.append({
                "Nombre_candidato": d["nombre"].value,
                "numCandi": d["num"].value,
                "are": d["are"].value,
                "loca": d["loca"].value,
                "dispo": d["dispo"].value,
                "type": d["type"].value,
                "xp1": d["xp1"].value,
                "xp2": d["xp2"].value,
                "xp3": d["xp3"].value,
                "aca1": d["aca1"].value,
                "aca2": d["aca2"].value,
                "aca3": d["aca3"].value,
                "logro1": d["logro1"].value,
                "logro2": d["logro2"].value,
                "logro3": d["logro3"].value,
                "retos1": d["retos1"].value,
                "retos2": d["retos2"].value,
                "candiClave1": d["candiClave1"].value,
                "candiClave2": d["candiClave2"].value,
                "aspFort1": d["aspFort1"].value,
                "aspFort2": d["aspFort2"].value,
                "fotoCandi": d["foto"].value,
                "candiPsico": d["psico"].value,
            })

        if not lista_datos:
            mostrar_mensaje("Agrega al menos un candidato con nombre.", es_error=True)
            return

        try:
            generar_fichas_multiples(txt_plantilla.value, datos_globales, lista_datos, ruta_salida_completa)
            btn_abrir_destino.visible = True
            mostrar_mensaje(f"¡Presentación generada con éxito en {nombre_archivo}!")
        except Exception as ex:
            mostrar_mensaje(f"Error al generar: {ex}", es_error=True)

    # Inicializar con 1 candidato
    agregar_candidato()

    # --- Secciones Visuales ---
    header = ft.Container(
        bgcolor=ft.Colors.INDIGO_900,
        border_radius=12,
        padding=ft.Padding(20, 16, 20, 16),
        content=ft.Row(
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            wrap=True,
            controls=[
                ft.Column(
                    spacing=2,
                    controls=[
                        ft.Text("Generador de Fichas de Candidatos", size=20, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                        ft.Text("Automatización de presentaciones PPTX", size=12, color=ft.Colors.INDIGO_200),
                    ],
                ),
                ft.Row(
                    spacing=10,
                    wrap=True,
                    controls=[
                        ft.Button(
                            "Cargar JSON",
                            icon=ft.Icons.UPLOAD_FILE,
                            on_click=cargar_json,
                            color=ft.Colors.WHITE,
                            bgcolor=ft.Colors.PURPLE_600,
                        ),
                        ft.Button(
                            "Guardar JSON",
                            icon=ft.Icons.SAVE_ALT,
                            on_click=guardar_json,
                            color=ft.Colors.WHITE,
                            bgcolor=ft.Colors.INDIGO_500,
                        ),
                        ft.Button(
                            "Copiar Formato JSON",
                            icon=ft.Icons.CONTENT_COPY,
                            on_click=copiar_formato_json,
                            color=ft.Colors.WHITE,
                            bgcolor=ft.Colors.AMBER_800,
                        ),
                    ],
                ),
            ],
        ),
    )

    seccion_configuracion = ft.Card(
        elevation=1,
        content=ft.Container(
            padding=18,
            border_radius=12,
            bgcolor=ft.Colors.WHITE,
            content=ft.Column(
                spacing=12,
                controls=[
                    ft.Text("Configuración de Archivos y Vacante", size=16, weight=ft.FontWeight.BOLD, color=ft.Colors.INDIGO_900),
                    ft.Row([
                        txt_plantilla,
                        ft.Button("Cambiar", icon=ft.Icons.FOLDER_OPEN, on_click=seleccionar_plantilla),
                        ft.IconButton(
                            icon=ft.Icons.RESTART_ALT,
                            tooltip="Usar plantilla por defecto",
                            on_click=lambda _: (
                                setattr(txt_plantilla, "value", PLANTILLA_POR_DEFECTO),
                                page.update(),
                            ),
                        ),
                    ]),
                    ft.Row([
                        txt_carpeta,
                        ft.Button("Destino", icon=ft.Icons.CREATE_NEW_FOLDER, on_click=seleccionar_carpeta),
                        txt_nombre_archivo,
                    ]),
                    ft.Divider(height=1),
                    ft.Row([txt_vacante, txt_ubicacion], spacing=10),
                    ft.Row([txt_fecha, txt_reclutador], spacing=10),
                ],
            ),
        ),
    )

    barra_candidatos = ft.Row(
        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
        controls=[
            ft.Row([
                ft.Text("Candidatos", size=18, weight=ft.FontWeight.BOLD, color=ft.Colors.INDIGO_900),
                contador_candidatos,
            ], spacing=10),
            ft.Button(
                "Agregar Candidato",
                icon=ft.Icons.PERSON_ADD,
                on_click=agregar_candidato,
                color=ft.Colors.WHITE,
                bgcolor=ft.Colors.BLUE_700,
            ),
        ],
    )

    barra_acciones_final = ft.Container(
        padding=ft.Padding(0, 10, 0, 20),
        content=ft.Column(
            spacing=10,
            controls=[
                ft.Row(
                    alignment=ft.MainAxisAlignment.END,
                    spacing=12,
                    controls=[
                        btn_abrir_destino,
                        ft.Button(
                            "Generar Presentación PPTX",
                            icon=ft.Icons.AUTO_AWESOME,
                            on_click=ejecutar_generacion,
                            color=ft.Colors.WHITE,
                            bgcolor=ft.Colors.GREEN_700,
                            height=45,
                        ),
                    ],
                ),
                lbl_status,
            ],
        ),
    )

    page.add(
        header,
        seccion_configuracion,
        barra_candidatos,
        candidatos_container,
        barra_acciones_final,
    )


if __name__ == "__main__":
    ft.run(main)
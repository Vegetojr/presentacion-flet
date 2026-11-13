import copy
import json
import os
import tkinter as tk
from tkinter import filedialog
import flet as ft
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

# Inicializamos tkinter oculto para usar sus diálogos nativos y portapapeles de forma limpia
root = tk.Tk()
root.withdraw()
root.wm_attributes("-topmost", 1)


def reemplazar_texto_en_forma(shape, reemplazos):
  try:
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
      for subshape in shape.shapes:
        reemplazar_texto_en_forma(subshape, reemplazos)
  except AttributeError:
    pass

  if shape.has_text_frame:
    for paragraph in shape.text_frame.paragraphs:
      texto_parrafo = "".join([run.text for run in paragraph.runs])
      cambio_realizado = False

      for clave, valor in reemplazos.items():
        if clave in texto_parrafo:
          texto_parrafo = texto_parrafo.replace(clave, str(valor))
          cambio_realizado = True

      if cambio_realizado:
        for i, run in enumerate(paragraph.runs):
          if i == 0:
            run.text = texto_parrafo
          else:
            run.text = ""

  if shape.has_table:
    for row in shape.table.rows:
      for cell in row.cells:
        for paragraph in cell.text_frame.paragraphs:
          texto_parrafo = "".join([run.text for run in paragraph.runs])
          cambio_realizado = False

          for clave, valor in reemplazos.items():
            if clave in texto_parrafo:
              texto_parrafo = texto_parrafo.replace(clave, str(valor))
              cambio_realizado = True

          if cambio_realizado:
            for i, run in enumerate(paragraph.runs):
              if i == 0:
                run.text = texto_parrafo
              else:
                run.text = ""


def insertar_foto_candidato(slide, ruta_imagen, marcador):
  if not ruta_imagen or not os.path.exists(ruta_imagen):
    return
  for shape in list(slide.shapes):
    if shape.has_text_frame and marcador in shape.text_frame.text:
      left = shape.left
      top = shape.top
      width = shape.width
      height = shape.height

      # Inserta la imagen respetando exactamente las medidas de la forma del marcador
      slide.shapes.add_picture(ruta_imagen, left, top, width, height)

      # Remueve el marcador de texto original
      sp = shape._element
      sp.getparent().remove(sp)
      break


def duplicar_diapositiva_limpia(prs, slide_origen):
  """Duplica una diapositiva copiando correctamente sus elementos y remapeando las relaciones de imágenes."""
  nueva_slide = prs.slides.add_slide(slide_origen.slide_layout)

  # Eliminamos las formas predeterminadas que trae el layout nuevo para clonar limpiamente el origen
  for shape in list(nueva_slide.shapes):
    sp = shape._element
    sp.getparent().remove(sp)

  # Clonamos de manera segura cada elemento de la diapositiva original
  for shape in slide_origen.shapes:
    new_el = copy.deepcopy(shape.element)

    # Remapear relaciones de imágenes/iconos para que no se rompan en la nueva diapositiva
    for descendant in new_el.iter():
      for attr_name, attr_value in list(descendant.attrib.items()):
        if "embed" in attr_name or "link" in attr_name:
          if attr_value in slide_origen.part.rels:
            rel = slide_origen.part.rels[attr_value]
            target_part = rel.target_part
            reltype = rel.reltype
            # Creamos la relación en la nueva diapositiva y actualizamos el rId
            new_rid = nueva_slide.part.relate_to(target_part, reltype)
            descendant.attrib[attr_name] = new_rid

    nueva_slide.shapes._spTree.append(new_el)

  return nueva_slide


def generar_fichas_multiples(
    ruta_plantilla, datos_globales, lista_candidatos, ruta_salida
):
  prs = Presentation(ruta_plantilla)

  if len(prs.slides) < 2:
    raise Exception(
        "El archivo PowerPoint debe tener al menos 2 diapositivas (Hoja 1 y Hoja 2"
        " base)."
    )

  # 1. Procesar la Hoja 1 (Portada / Datos Generales)
  hoja_portada = prs.slides[0]
  for shape in hoja_portada.shapes:
    reemplazar_texto_en_forma(shape, datos_globales)

  # La hoja 2 es la plantilla base de los candidatos
  hoja_plantilla_candidato = prs.slides[1]

  # Lista donde guardaremos las diapositivas ya listas de cada candidato
  diapositivas_candidatos = []

  # 2. Generar las diapositivas de cada candidato a partir de la plantilla base
  for index, datos in enumerate(lista_candidatos):
    if index == 0:
      # Usamos la hoja 2 existente para el primer candidato
      slide = prs.slides[1]
    else:
      # Para los siguientes, duplicamos de manera limpia la plantilla original de la hoja 2
      slide = duplicar_diapositiva_limpia(prs, hoja_plantilla_candidato)

    diapositivas_candidatos.append((slide, datos))

  # 3. Rellenar la información y fotos en cada diapositiva de candidato generada
  for slide, datos in diapositivas_candidatos:
    reemplazos = {
        **datos_globales,
        **{
            "{{nomCandi}}": datos["Nombre_candidato"],
            "{{numCandi}}": datos["numCandi"],
            "{{are}}": datos["are"],
            "{{loca}}": datos["loca"],
            "{{dispo}}": datos["dispo"],
            "{{type}}": datos["type"],
            "{{xp1}}": datos.get("xp1", ""),
            "{{xp2}}": datos.get("xp2", ""),
            "{{xp3}}": datos.get("xp3", ""),
            "{{aca1}}": datos.get("aca1", ""),
            "{{aca2}}": datos.get("aca2", ""),
            "{{aca3}}": datos.get("aca3", ""),
            "{{logro1}}": datos["logro1"],
            "{{logro2}}": datos.get("logro2", ""),
            "{{logro3}}": datos.get("logro3", ""),
            "{{retos1}}": datos.get("retos1", ""),
            "{{retos2}}": datos.get("retos2", ""),
            "{{candiClave1}}": datos.get("candiClave1", ""),
            "{{candiClave2}}": datos.get("candiClave2", ""),
            "{{aspFort1}}": datos.get("aspFort1", ""),
            "{{aspFort2}}": datos.get("aspFort2", ""),
        },
    }

    # Insertar fotos (Candidato y Psicométrico)
    if "fotoCandi" in datos and datos["fotoCandi"]:
      insertar_foto_candidato(
          slide, datos["fotoCandi"], marcador="{{Img_candidato}}"
      )

    if "candiPsico" in datos and datos["candiPsico"]:
      insertar_foto_candidato(
          slide, datos["candiPsico"], marcador="{{Img_psico}}"
      )

    # Remplazar todos los textos
    for shape in slide.shapes:
      reemplazar_texto_en_forma(shape, reemplazos)

  prs.save(ruta_salida)


def main(page: ft.Page):
  page.title = "Generador de Fichas de Candidatos PPTX"
  page.vertical_alignment = ft.MainAxisAlignment.START
  page.scroll = ft.ScrollMode.AUTO
  page.padding = 30
  page.window.width = 1000
  page.window.height = 850

  txt_plantilla = ft.TextField(
      label="Plantilla PPTX Seleccionada", value="", expand=True, read_only=True
  )
  txt_carpeta = ft.TextField(
      label="Carpeta de Destino Seleccionada", value="", expand=True, read_only=True
  )
  txt_nombre_archivo = ft.TextField(
      label="Nombre del Archivo de Salida", value="", width=300
  )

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

  # Campos Globales
  txt_vacante = ft.TextField(label="Vacante", value="", expand=True)
  txt_ubicacion = ft.TextField(label="Ubicación", value="", expand=True)
  txt_fecha = ft.TextField(label="Fecha", value="", width=150)
  txt_reclutador = ft.TextField(label="Reclutador", value="", expand=True)

  candidatos_container = ft.Column(spacing=20)

  def crear_fila_candidato():
    tf_nombre = ft.TextField(label="Nombre del Candidato", width=280)
    tf_num = ft.TextField(label="Núm", width=70, value="")
    tf_are = ft.TextField(label="Área", value="", width=160)
    tf_loca = ft.TextField(label="Localidad", value="", width=160)
    tf_dispo = ft.TextField(label="Disponibilidad", value="", width=160)
    tf_type = ft.TextField(label="Tipo", value="", width=160)

    txt_foto = ft.TextField(
        label="Foto Candidato", value="", expand=True, read_only=True
    )
    btn_foto = ft.Button(
        "📂 Foto",
        on_click=lambda _: seleccionar_foto(txt_foto),
        color=ft.Colors.WHITE,
        bgcolor=ft.Colors.INDIGO,
    )

    txt_psico = ft.TextField(
        label="Foto Psicométrico", value="", expand=True, read_only=True
    )
    btn_psico = ft.Button(
        "📂 Psico",
        on_click=lambda _: seleccionar_foto(txt_psico),
        color=ft.Colors.WHITE,
        bgcolor=ft.Colors.INDIGO,
    )

    def seleccionar_foto(campo_texto):
      archivo = filedialog.askopenfilename(
          title="Seleccionar Imagen", filetypes=[("Imágenes", "*.png;*.jpg;*.jpeg")]
      )
      if archivo:
        campo_texto.value = archivo
        page.update()

    tf_xp1 = ft.TextField(label="Experiencia 1", value="", expand=True)
    tf_xp2 = ft.TextField(label="Experiencia 2", value="", expand=True)
    tf_xp3 = ft.TextField(label="Experiencia 3", value="", expand=True)

    tf_aca1 = ft.TextField(label="Académica 1", value="", expand=True)
    tf_aca2 = ft.TextField(label="Académica 2", value="", expand=True)
    tf_aca3 = ft.TextField(label="Académica 3", value="", expand=True)

    tf_logro1 = ft.TextField(label="Logro 1", value="", expand=True)
    tf_logro2 = ft.TextField(label="Logro 2", value="", expand=True)
    tf_logro3 = ft.TextField(label="Logro 3", value="", expand=True)

    tf_retos1 = ft.TextField(label="Retos 1", value="", expand=True)
    tf_retos2 = ft.TextField(label="Retos 2", value="", expand=True)

    tf_candiClave1 = ft.TextField(label="Candidato Clave 1", value="", expand=True)
    tf_candiClave2 = ft.TextField(label="Candidato Clave 2", value="", expand=True)

    tf_aspFort1 = ft.TextField(label="Aspecto Fuerte 1", value="", expand=True)
    tf_aspFort2 = ft.TextField(label="Aspecto Fuerte 2", value="", expand=True)

    fila_card = ft.Card(
        content=ft.Container(
            content=ft.Column(
                [
                    ft.Row(
                        [tf_nombre, tf_num, tf_are, tf_dispo, tf_type],
                        wrap=True,
                        spacing=10,
                    ),
                    ft.Row([tf_loca], wrap=True, spacing=10),
                    ft.Row(
                        [txt_foto, btn_foto, txt_psico, btn_psico],
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                    ),
                    ft.Divider(),
                    ft.Text(
                        "Trayectoria y Experiencia:", weight=ft.FontWeight.BOLD
                    ),
                    ft.Row([tf_xp1]),
                    ft.Row([tf_xp2]),
                    ft.Row([tf_xp3]),
                    ft.Text("Formación Académica:", weight=ft.FontWeight.BOLD),
                    ft.Row([tf_aca1, tf_aca2, tf_aca3]),
                    ft.Text("Logros:", weight=ft.FontWeight.BOLD),
                    ft.Row([tf_logro1, tf_logro2, tf_logro3]),
                    ft.Text(
                        "Retos / Competencias Clave / Fortalezas:",
                        weight=ft.FontWeight.BOLD,
                    ),
                    ft.Row([tf_retos1, tf_retos2]),
                    ft.Row([tf_candiClave1, tf_candiClave2]),
                    ft.Row([tf_aspFort1, tf_aspFort2]),
                ],
                spacing=10,
            ),
            padding=15,
        )
    )

    fila_card.inputs_data = {
        "nombre": tf_nombre,
        "num": tf_num,
        "are": tf_are,
        "loca": tf_loca,
        "dispo": tf_dispo,
        "type": tf_type,
        "foto": txt_foto,
        "psico": txt_psico,
        "xp1": tf_xp1,
        "xp2": tf_xp2,
        "xp3": tf_xp3,
        "aca1": tf_aca1,
        "aca2": tf_aca2,
        "aca3": tf_aca3,
        "logro1": tf_logro1,
        "logro2": tf_logro2,
        "logro3": tf_logro3,
        "retos1": tf_retos1,
        "retos2": tf_retos2,
        "candiClave1": tf_candiClave1,
        "candiClave2": tf_candiClave2,
        "aspFort1": tf_aspFort1,
        "aspFort2": tf_aspFort2,
    }
    return fila_card

  def agregar_candidato(e):
    candidatos_container.controls.append(crear_fila_candidato())
    page.update()

  def cargar_json(e):
    ruta_json = filedialog.askopenfilename(
        title="Seleccionar archivo JSON", filetypes=[("Archivos JSON", "*.json")]
    )
    if not ruta_json:
      return

    try:
      with open(ruta_json, "r", encoding="utf-8") as f:
        data = json.load(f)

      # Rellenar datos globales
      if "vacante" in data:
        txt_vacante.value = data["vacante"]
      if "ubicacion" in data:
        txt_ubicacion.value = data["ubicacion"]
      if "fecha" in data:
        txt_fecha.value = data["fecha"]
      if "reclutador" in data:
        txt_reclutador.value = data["reclutador"]

      # Limpiar candidatos existentes en la UI
      candidatos_container.controls.clear()

      lista_candidatos_json = data.get("candidatos", [])
      if not lista_candidatos_json:
        candidatos_container.controls.append(crear_fila_candidato())
      else:
        for cand in lista_candidatos_json:
          fila = crear_fila_candidato()
          d = fila.inputs_data
          d["nombre"].value = cand.get("nombre", "")
          d["num"].value = cand.get("num", "")
          d["are"].value = cand.get("are", "")
          d["loca"].value = cand.get("loca", "")
          d["dispo"].value = cand.get("dispo", "")
          d["type"].value = cand.get("type", "")
          d["xp1"].value = cand.get("xp1", "")
          d["xp2"].value = cand.get("xp2", "")
          d["xp3"].value = cand.get("xp3", "")
          d["aca1"].value = cand.get("aca1", "")
          d["aca2"].value = cand.get("aca2", "")
          d["aca3"].value = cand.get("aca3", "")
          d["logro1"].value = cand.get("logro1", "")
          d["logro2"].value = cand.get("logro2", "")
          d["logro3"].value = cand.get("logro3", "")
          d["retos1"].value = cand.get("retos1", "")
          d["retos2"].value = cand.get("retos2", "")
          d["candiClave1"].value = cand.get("candiClave1", "")
          d["candiClave2"].value = cand.get("candiClave2", "")
          d["aspFort1"].value = cand.get("aspFort1", "")
          d["aspFort2"].value = cand.get("aspFort2", "")
          candidatos_container.controls.append(fila)

      lbl_status.value = "✅ Datos cargados correctamente desde el JSON."
      lbl_status.color = ft.Colors.GREEN
      page.update()

    except Exception as ex:
      lbl_status.value = f"❌ Error al leer el JSON: {str(ex)}"
      lbl_status.color = ft.Colors.RED
      page.update()

  def copiar_formato_json(e):
    ejemplo_json = {
        "vacante": "Ej. Desarrollador Full Stack",
        "ubicacion": "Ej. Ciudad de México (Remoto)",
        "fecha": "Ej. Noviembre 2026",
        "reclutador": "Ej. Juan Pérez",
        "candidatos": [
            {
                "nombre": "Ej. Ana Gómez",
                "num": "01",
                "are": "Tecnología",
                "loca": "CDMX",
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

    # Uso de Tkinter clipboard (nativo y seguro)
    root.clipboard_clear()
    root.clipboard_append(texto_json)
    root.update()

    lbl_status.value = "📋 ¡Formato JSON copiado al portapapeles con éxito!"
    lbl_status.color = ft.Colors.GREEN
    page.update()

  candidatos_container.controls.append(crear_fila_candidato())

  lbl_status = ft.Text("", weight=ft.FontWeight.BOLD)

  def ejecutar_generacion(e):
    if not txt_plantilla.value:
      lbl_status.value = (
          "❌ Error: Selecciona primero el archivo de plantilla PPTX."
      )
      lbl_status.color = ft.Colors.RED
      page.update()
      return

    if not txt_carpeta.value:
      lbl_status.value = (
          "❌ Error: Selecciona la carpeta donde deseas guardar el resultado."
      )
      lbl_status.color = ft.Colors.RED
      page.update()
      return

    if not txt_nombre_archivo.value:
      lbl_status.value = "❌ Error: Ingresa un nombre para el archivo de salida."
      lbl_status.color = ft.Colors.RED
      page.update()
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
      if not d["nombre"].value:
        continue

      candidato_dict = {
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
      }
      lista_datos.append(candidato_dict)

    if not lista_datos:
      lbl_status.value = "❌ Error: Agrega al menos un candidato con nombre."
      lbl_status.color = ft.Colors.RED
      page.update()
      return

    try:
      generar_fichas_multiples(
          txt_plantilla.value, datos_globales, lista_datos, ruta_salida_completa
      )
      lbl_status.value = (
          f"¡Fichas generadas con éxito en: {ruta_salida_completa}!"
      )
      lbl_status.color = ft.Colors.GREEN
    except Exception as ex:
      lbl_status.value = f"❌ Error al generar: {str(ex)}"
      lbl_status.color = ft.Colors.RED

    page.update()

  page.add(
      ft.Text(
          "Generador Automático de Fichas de Candidatos",
          size=22,
          weight=ft.FontWeight.BOLD,
      ),
      ft.Divider(),
      ft.Row([
          txt_plantilla,
          ft.Button(
              "📂 Plantilla PPTX",
              on_click=seleccionar_plantilla,
              color=ft.Colors.WHITE,
              bgcolor=ft.Colors.INDIGO,
          ),
      ]),
      ft.Row([
          txt_carpeta,
          ft.Button(
              "📁 Seleccionar Carpeta",
              on_click=seleccionar_carpeta,
              color=ft.Colors.WHITE,
              bgcolor=ft.Colors.TEAL,
          ),
      ]),
      ft.Row([txt_nombre_archivo]),
      ft.Divider(),
      ft.Text(
          "Información General de la Vacante",
          size=18,
          weight=ft.FontWeight.W_500,
      ),
      ft.Row([txt_vacante, txt_ubicacion]),
      ft.Row([txt_fecha, txt_reclutador]),
      ft.Divider(),
      ft.Row(
          [
              ft.Text(
                  "Lista de Candidatos", size=18, weight=ft.FontWeight.W_500
              ),
          ],
          alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
      ),
      candidatos_container,
      ft.Divider(),
      ft.Row(
          [
              ft.Button(
                  "Generar Presentación",
                  on_click=ejecutar_generacion,
                  color=ft.Colors.WHITE,
                  bgcolor=ft.Colors.GREEN,
                  width=200,
              ),
              ft.Button(
                  "Agregar Candidato",
                  on_click=agregar_candidato,
                  color=ft.Colors.WHITE,
                  bgcolor=ft.Colors.BLUE,
              ),
              ft.Button(
                  "📂 Cargar JSON",
                  on_click=cargar_json,
                  color=ft.Colors.WHITE,
                  bgcolor=ft.Colors.PURPLE,
              ),
              ft.Button(
                  "📋 Copiar Formato JSON",
                  on_click=copiar_formato_json,
                  color=ft.Colors.WHITE,
                  bgcolor=ft.Colors.AMBER_900,
              ),
          ],
          wrap=True,
          spacing=10,
      ),
      lbl_status,
  )


if __name__ == "__main__":
  ft.run(main)
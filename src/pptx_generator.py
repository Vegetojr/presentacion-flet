import copy
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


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
                    run.text = texto_parrafo if i == 0 else ""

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
                            run.text = texto_parrafo if i == 0 else ""


def insertar_foto_candidato(slide, ruta_imagen, marcador):
    if not ruta_imagen or not os.path.exists(ruta_imagen):
        return
    for shape in list(slide.shapes):
        if shape.has_text_frame and marcador in shape.text_frame.text:
            left, top, width, height = shape.left, shape.top, shape.width, shape.height
            slide.shapes.add_picture(ruta_imagen, left, top, width, height)
            sp = shape._element
            sp.getparent().remove(sp)
            break


def duplicar_diapositiva_limpia(prs, slide_origen):
    """Duplica una diapositiva copiando sus elementos y remapeando relaciones de imágenes."""
    nueva_slide = prs.slides.add_slide(slide_origen.slide_layout)

    for shape in list(nueva_slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)

    for shape in slide_origen.shapes:
        new_el = copy.deepcopy(shape.element)

        for descendant in new_el.iter():
            for attr_name, attr_value in list(descendant.attrib.items()):
                if "embed" in attr_name or "link" in attr_name:
                    if attr_value in slide_origen.part.rels:
                        rel = slide_origen.part.rels[attr_value]
                        new_rid = nueva_slide.part.relate_to(rel.target_part, rel.reltype)
                        descendant.attrib[attr_name] = new_rid

        nueva_slide.shapes._spTree.append(new_el)

    return nueva_slide


def generar_fichas_multiples(ruta_plantilla, datos_globales, lista_candidatos, ruta_salida):
    if not os.path.exists(ruta_plantilla):
        raise FileNotFoundError(f"No se encontró la plantilla en: {ruta_plantilla}")

    prs = Presentation(ruta_plantilla)

    if len(prs.slides) < 2:
        raise ValueError(
            "El archivo PowerPoint debe tener al menos 2 diapositivas (Hoja 1 y Hoja 2 base)."
        )

    # 1. Portada / Datos Generales
    hoja_portada = prs.slides[0]
    for shape in hoja_portada.shapes:
        reemplazar_texto_en_forma(shape, datos_globales)

    hoja_plantilla_candidato = prs.slides[1]
    diapositivas_candidatos = []

    # 2. Crear diapositivas por candidato
    for index, datos in enumerate(lista_candidatos):
        slide = prs.slides[1] if index == 0 else duplicar_diapositiva_limpia(prs, hoja_plantilla_candidato)
        diapositivas_candidatos.append((slide, datos))

    # 3. Rellenar textos e imágenes
    for slide, datos in diapositivas_candidatos:
        reemplazos = {
            **datos_globales,
            "{{nomCandi}}": datos.get("Nombre_candidato", ""),
            "{{numCandi}}": datos.get("numCandi", ""),
            "{{are}}": datos.get("are", ""),
            "{{loca}}": datos.get("loca", ""),
            "{{dispo}}": datos.get("dispo", ""),
            "{{type}}": datos.get("type", ""),
            "{{xp1}}": datos.get("xp1", ""),
            "{{xp2}}": datos.get("xp2", ""),
            "{{xp3}}": datos.get("xp3", ""),
            "{{aca1}}": datos.get("aca1", ""),
            "{{aca2}}": datos.get("aca2", ""),
            "{{aca3}}": datos.get("aca3", ""),
            "{{logro1}}": datos.get("logro1", ""),
            "{{logro2}}": datos.get("logro2", ""),
            "{{logro3}}": datos.get("logro3", ""),
            "{{retos1}}": datos.get("retos1", ""),
            "{{retos2}}": datos.get("retos2", ""),
            "{{candiClave1}}": datos.get("candiClave1", ""),
            "{{candiClave2}}": datos.get("candiClave2", ""),
            "{{aspFort1}}": datos.get("aspFort1", ""),
            "{{aspFort2}}": datos.get("aspFort2", ""),
        }

        if datos.get("fotoCandi"):
            insertar_foto_candidato(slide, datos["fotoCandi"], marcador="{{Img_candidato}}")

        if datos.get("candiPsico"):
            insertar_foto_candidato(slide, datos["candiPsico"], marcador="{{Img_psico}}")

        for shape in slide.shapes:
            reemplazar_texto_en_forma(shape, reemplazos)

    prs.save(ruta_salida)
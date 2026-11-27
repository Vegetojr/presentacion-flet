import flet as ft
from tkinter import filedialog


def crear_tarjeta_candidato(page: ft.Page, numero_inicial: int, on_delete, datos_iniciales: dict = None):
    datos = datos_iniciales or {}
    estado = {"numero": numero_inicial}

    titulo_tarjeta = ft.Text(
        datos.get("nombre") or f"Candidato #{numero_inicial:02d}",
        size=16,
        weight=ft.FontWeight.BOLD,
        color=ft.Colors.INDIGO_900,
    )

    def actualizar_titulo(e=None):
        nombre_actual = tf_nombre.value.strip()
        titulo_tarjeta.value = nombre_actual or f"Candidato #{estado['numero']:02d}"
        page.update()

    # Campos de datos generales
    tf_nombre = ft.TextField(
        label="Nombre del Candidato",
        value=datos.get("nombre", ""),
        expand=True,
        dense=True,
        on_change=actualizar_titulo,
    )
    tf_num = ft.TextField(
        label="Núm",
        value=datos.get("num", f"{numero_inicial:02d}"),
        width=80,
        dense=True,
    )
    tf_are = ft.TextField(label="Área", value=datos.get("are", ""), expand=True, dense=True)
    tf_loca = ft.TextField(label="Localidad", value=datos.get("loca", ""), expand=True, dense=True)
    tf_dispo = ft.TextField(label="Disponibilidad", value=datos.get("dispo", ""), expand=True, dense=True)
    tf_type = ft.TextField(label="Tipo", value=datos.get("type", ""), expand=True, dense=True)

    # Selección de imágenes
    txt_foto = ft.TextField(
        label="Foto Candidato",
        value=datos.get("foto", ""),
        expand=True,
        read_only=True,
        dense=True,
    )
    txt_psico = ft.TextField(
        label="Foto Psicométrico",
        value=datos.get("psico", ""),
        expand=True,
        read_only=True,
        dense=True,
    )

    def seleccionar_imagen(campo_texto):
        archivo = filedialog.askopenfilename(
            title="Seleccionar Imagen",
            filetypes=[("Imágenes", "*.png;*.jpg;*.jpeg")],
        )
        if archivo:
            campo_texto.value = archivo
            page.update()

    btn_foto = ft.Button(
        "Foto",
        icon=ft.Icons.PERSON_ADD_ALT_1,
        on_click=lambda _: seleccionar_imagen(txt_foto),
        color=ft.Colors.WHITE,
        bgcolor=ft.Colors.INDIGO_600,
    )
    btn_psico = ft.Button(
        "Psico",
        icon=ft.Icons.ASSESSMENT,
        on_click=lambda _: seleccionar_imagen(txt_psico),
        color=ft.Colors.WHITE,
        bgcolor=ft.Colors.TEAL_600,
    )

    # Experiencia, académica, logros y competencias
    tf_xp1 = ft.TextField(label="Experiencia 1", value=datos.get("xp1", ""), expand=True, dense=True)
    tf_xp2 = ft.TextField(label="Experiencia 2", value=datos.get("xp2", ""), expand=True, dense=True)
    tf_xp3 = ft.TextField(label="Experiencia 3", value=datos.get("xp3", ""), expand=True, dense=True)

    tf_aca1 = ft.TextField(label="Académica 1", value=datos.get("aca1", ""), expand=True, dense=True)
    tf_aca2 = ft.TextField(label="Académica 2", value=datos.get("aca2", ""), expand=True, dense=True)
    tf_aca3 = ft.TextField(label="Académica 3", value=datos.get("aca3", ""), expand=True, dense=True)

    tf_logro1 = ft.TextField(label="Logro 1", value=datos.get("logro1", ""), expand=True, dense=True)
    tf_logro2 = ft.TextField(label="Logro 2", value=datos.get("logro2", ""), expand=True, dense=True)
    tf_logro3 = ft.TextField(label="Logro 3", value=datos.get("logro3", ""), expand=True, dense=True)

    tf_retos1 = ft.TextField(label="Retos 1", value=datos.get("retos1", ""), expand=True, dense=True)
    tf_retos2 = ft.TextField(label="Retos 2", value=datos.get("retos2", ""), expand=True, dense=True)

    tf_candiClave1 = ft.TextField(label="Candidato Clave 1", value=datos.get("candiClave1", ""), expand=True, dense=True)
    tf_candiClave2 = ft.TextField(label="Candidato Clave 2", value=datos.get("candiClave2", ""), expand=True, dense=True)

    tf_aspFort1 = ft.TextField(label="Aspecto Fuerte 1", value=datos.get("aspFort1", ""), expand=True, dense=True)
    tf_aspFort2 = ft.TextField(label="Aspecto Fuerte 2", value=datos.get("aspFort2", ""), expand=True, dense=True)

    cuerpo_formulario = ft.Column(
        visible=True,
        spacing=12,
        controls=[
            ft.Divider(height=1),
            ft.Row([tf_nombre, tf_num, tf_are], spacing=10),
            ft.Row([tf_loca, tf_dispo, tf_type], spacing=10),
            ft.Row([txt_foto, btn_foto, txt_psico, btn_psico], spacing=10),
            ft.Text("Trayectoria y Experiencia", size=13, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_GREY_700),
            tf_xp1,
            tf_xp2,
            tf_xp3,
            ft.Text("Formación Académica", size=13, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_GREY_700),
            ft.Row([tf_aca1, tf_aca2, tf_aca3], spacing=10),
            ft.Text("Logros Destacados", size=13, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_GREY_700),
            ft.Row([tf_logro1, tf_logro2, tf_logro3], spacing=10),
            ft.Text("Retos, Competencias Clave y Fortalezas", size=13, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_GREY_700),
            ft.Row([tf_retos1, tf_retos2], spacing=10),
            ft.Row([tf_candiClave1, tf_candiClave2], spacing=10),
            ft.Row([tf_aspFort1, tf_aspFort2], spacing=10),
        ],
    )

    btn_colapsar = ft.IconButton(
        icon=ft.Icons.EXPAND_LESS,
        tooltip="Contraer / Expandir",
        icon_color=ft.Colors.BLUE_GREY_600,
    )

    def toggle_colapsar(e):
        cuerpo_formulario.visible = not cuerpo_formulario.visible
        btn_colapsar.icon = ft.Icons.EXPAND_LESS if cuerpo_formulario.visible else ft.Icons.EXPAND_MORE
        page.update()

    btn_colapsar.on_click = toggle_colapsar

    card = ft.Card(
        elevation=2,
        content=ft.Container(
            padding=18,
            border_radius=12,
            bgcolor=ft.Colors.WHITE,
            content=ft.Column(
                spacing=10,
                controls=[
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Row([ft.Icon(ft.Icons.BADGE, color=ft.Colors.INDIGO_600), titulo_tarjeta]),
                            ft.Row(
                                [
                                    btn_colapsar,
                                    ft.IconButton(
                                        icon=ft.Icons.DELETE_OUTLINE,
                                        icon_color=ft.Colors.RED_600,
                                        tooltip="Eliminar candidato",
                                        on_click=lambda _: on_delete(card),
                                    ),
                                ],
                                spacing=0,
                            ),
                        ],
                    ),
                    cuerpo_formulario,
                ],
            ),
        ),
    )

    card.inputs_data = {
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

    def actualizar_numero(nuevo_num: int):
        estado["numero"] = nuevo_num
        tf_num.value = f"{nuevo_num:02d}"
        if not tf_nombre.value.strip():
            titulo_tarjeta.value = f"Candidato #{nuevo_num:02d}"

    card.actualizar_numero = actualizar_numero

    return card
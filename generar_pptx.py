#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import requests
from io import BytesIO
from PIL import Image

def descargar_imagen(url):
    """Descarga una imagen desde una URL"""
    try:
        response = requests.get(url, timeout=10)
        return BytesIO(response.content)
    except:
        return None

def crear_presentacion():
    # Crear presentación
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # URLs de imágenes de fondo
    imagenes = {
        1: "https://images.unsplash.com/photo-1568526381923-caf3fd520382?w=1920&q=80",  # Mariposas monarca
        2: "https://images.unsplash.com/photo-1589802829985-817e51171b92?w=1920&q=80",  # Mapa/montañas
        3: "https://images.unsplash.com/photo-1542273917363-3b1817f69a2d?w=1920&q=80",  # Personas/naturaleza
        4: "https://images.unsplash.com/photo-1511497584788-876760111969?w=1920&q=80",  # Bosque verde
        5: "https://images.unsplash.com/photo-1526336024174-e58f5cdd8e13?w=1920&q=80",  # Mariposas sobre flores
        6: "https://images.unsplash.com/photo-1470071459604-3b5ec3a7fe05?w=1920&q=80",  # Atardecer bosque
    }
    
    # ========== DIAPOSITIVA 1: PORTADA ==========
    print("Creando diapositiva 1: Portada...")
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # Layout en blanco
    
    # Imagen de fondo
    img_stream = descargar_imagen(imagenes[1])
    if img_stream:
        slide1.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    # Overlay oscuro
    shape = slide1.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.4
    shape.line.fill.background()
    
    # Título principal
    title_box = slide1.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "🦋 Santuario de la Mariposa Monarca 🦋"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 140, 0)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Subtítulo
    subtitle_box = slide1.shapes.add_textbox(Inches(0.5), Inches(3.8), Inches(9), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Michoacán, México"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(44)
    subtitle_para.font.bold = True
    subtitle_para.font.color.rgb = RGBColor(255, 184, 77)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Exposición escolar
    expo_box = slide1.shapes.add_textbox(Inches(0.5), Inches(4.8), Inches(9), Inches(0.5))
    expo_frame = expo_box.text_frame
    expo_frame.text = "Exposición Escolar"
    expo_para = expo_frame.paragraphs[0]
    expo_para.font.size = Pt(28)
    expo_para.font.color.rgb = RGBColor(144, 238, 144)
    expo_para.alignment = PP_ALIGN.CENTER
    
    # Autor
    author_box = slide1.shapes.add_textbox(Inches(0.5), Inches(5.8), Inches(9), Inches(0.5))
    author_frame = author_box.text_frame
    author_frame.text = "Por: [Tu Nombre]"
    author_para = author_frame.paragraphs[0]
    author_para.font.size = Pt(24)
    author_para.font.italic = True
    author_para.font.color.rgb = RGBColor(255, 215, 0)
    author_para.alignment = PP_ALIGN.CENTER
    
    # ========== DIAPOSITIVA 2: UBICACIÓN ==========
    print("Creando diapositiva 2: Ubicación...")
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    
    img_stream = descargar_imagen(imagenes[2])
    if img_stream:
        slide2.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    shape = slide2.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.5
    shape.line.fill.background()
    
    # Título
    title_box = slide2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "📍 Ubicación del Santuario"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 184, 77)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Contenido
    content_box = slide2.shapes.add_textbox(Inches(1.5), Inches(2), Inches(7), Inches(4))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    items = [
        "🦋 País: México 🇲🇽",
        "🦋 Estado: Michoacán",
        "🦋 Municipios: Angangueo, Ocampo, Zitácuaro y Contepec",
        "🦋 Región: Zona montañosa con bosques templados 🌲",
        "🦋 Altitud: Entre 2,400 y 3,600 metros sobre el nivel del mar"
    ]
    
    for i, item in enumerate(items):
        if i > 0:
            content_frame.add_paragraph()
        p = content_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(24)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(15)
    
    # ========== DIAPOSITIVA 3: IMPORTANCIA ==========
    print("Creando diapositiva 3: Importancia...")
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])
    
    img_stream = descargar_imagen(imagenes[3])
    if img_stream:
        slide3.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    shape = slide3.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.5
    shape.line.fill.background()
    
    # Título
    title_box = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "⭐ Importancia del Santuario"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 184, 77)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Contenido
    content_box = slide3.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    items = [
        "🦋 Ecológica: Refugio vital para millones de mariposas monarca durante su migración 🌎",
        "🦋 Cultural: Patrimonio Mundial de la UNESCO desde 2008 🏆",
        "🦋 Turística: Atrae visitantes de todo el mundo cada año 👥",
        "🦋 Científica: Laboratorio natural para estudiar la migración animal 🔬",
        "🦋 Económica: Genera empleos y desarrollo para comunidades locales 💼"
    ]
    
    for i, item in enumerate(items):
        if i > 0:
            content_frame.add_paragraph()
        p = content_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(12)
    
    # ========== DIAPOSITIVA 4: FLORA ==========
    print("Creando diapositiva 4: Flora...")
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])
    
    img_stream = descargar_imagen(imagenes[4])
    if img_stream:
        slide4.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    shape = slide4.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.4
    shape.line.fill.background()
    
    # Título
    title_box = slide4.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "🌳 Flora del Santuario"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 184, 77)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Contenido
    content_box = slide4.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    items = [
        "🌳 Oyamel (Abies religiosa): Árbol principal donde hibernan las mariposas",
        "🌳 Pino (Pinus spp.): Especies de pino michoacano y montezuma",
        "🌳 Encino (Quercus spp.): Robles que complementan el ecosistema",
        "🌳 Plantas nativas: Musgos, helechos y flores silvestres 🌸",
        "🌳 Ecosistema: Bosque templado de alta montaña"
    ]
    
    for i, item in enumerate(items):
        if i > 0:
            content_frame.add_paragraph()
        p = content_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(12)
    
    # ========== DIAPOSITIVA 5: FAUNA ==========
    print("Creando diapositiva 5: Fauna...")
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])
    
    img_stream = descargar_imagen(imagenes[5])
    if img_stream:
        slide5.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    shape = slide5.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.5
    shape.line.fill.background()
    
    # Título
    title_box = slide5.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "🦋 Fauna del Santuario"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 184, 77)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Contenido
    content_box = slide5.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    items = [
        "🦋 Mariposa Monarca (Danaus plexippus): Especie emblemática que migra desde Canadá",
        "🦋 Aves: Carpinteros, pájaros azules, gorriones y búhos 🦅",
        "🦋 Colibríes: Polinizadores importantes del ecosistema 🐦",
        "🦋 Mamíferos: Ardillas, conejos, tlacuaches y zorros 🐿️",
        "🦋 Reptiles: Lagartijas y serpientes pequeñas 🦎"
    ]
    
    for i, item in enumerate(items):
        if i > 0:
            content_frame.add_paragraph()
        p = content_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_after = Pt(12)
    
    # ========== DIAPOSITIVA 6: CONCLUSIÓN ==========
    print("Creando diapositiva 6: Conclusión...")
    slide6 = prs.slides.add_slide(prs.slide_layouts[6])
    
    img_stream = descargar_imagen(imagenes[6])
    if img_stream:
        slide6.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
    
    shape = slide6.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 0, 0)
    shape.fill.transparency = 0.4
    shape.line.fill.background()
    
    # Caja de conclusión
    conclusion_box = slide6.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(2.5))
    conclusion_frame = conclusion_box.text_frame
    conclusion_frame.word_wrap = True
    conclusion_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    # Emojis superiores
    p1 = conclusion_frame.paragraphs[0]
    p1.text = "🦋 🌳 🌎"
    p1.font.size = Pt(48)
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(20)
    
    # Mensaje principal
    conclusion_frame.add_paragraph()
    p2 = conclusion_frame.paragraphs[1]
    p2.text = '"Cuidar este santuario es proteger la migración y la biodiversidad"'
    p2.font.size = Pt(32)
    p2.font.bold = True
    p2.font.color.rgb = RGBColor(255, 215, 0)
    p2.alignment = PP_ALIGN.CENTER
    p2.space_after = Pt(20)
    
    # Emojis inferiores
    conclusion_frame.add_paragraph()
    p3 = conclusion_frame.paragraphs[2]
    p3.text = "💚 🇲🇽 ✨"
    p3.font.size = Pt(48)
    p3.alignment = PP_ALIGN.CENTER
    
    # Guardar presentación
    filename = "Santuario_Mariposa_Monarca.pptx"
    prs.save(filename)
    print(f"\n✅ ¡Presentación creada exitosamente!")
    print(f"📁 Archivo guardado como: {filename}")
    print(f"📊 Total de diapositivas: 6")
    return filename

if __name__ == "__main__":
    print("🦋 Generando presentación PowerPoint...")
    print("=" * 60)
    crear_presentacion()
    print("=" * 60)
    print("✨ ¡Listo para proyectar en clase!")

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pathlib import Path

root = Path(__file__).resolve().parent
output = root / 'portfolio-gnabro.pptx'
photo = root / 'assets' / 'photo-cv-elif.jpeg'

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Colors
PRIMARY = RGBColor(255, 107, 53)
PRIMARY_DARK = RGBColor(232, 90, 36)
DARK = RGBColor(17, 24, 39)
MUTED = RGBColor(100, 116, 139)
LIGHT = RGBColor(254, 247, 242)
BORDER = RGBColor(240, 227, 218)
BG_CARD = RGBColor(255, 255, 255)


def add_title(slide, title, subtitle=None):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = LIGHT

    bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.6), Inches(0.45), Inches(0.26), Inches(0.12))
    bar.fill.solid()
    bar.fill.fore_color.rgb = PRIMARY
    bar.line.color.rgb = PRIMARY

    title_box = slide.shapes.add_textbox(Inches(0.95), Inches(0.82), Inches(8.2), Inches(0.95))
    tf = title_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.name = 'Arial'
    p.font.color.rgb = DARK

    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.95), Inches(1.55), Inches(9.0), Inches(0.6))
        stf = sub_box.text_frame
        stf.clear()
        p2 = stf.paragraphs[0]
        p2.text = subtitle
        p2.font.size = Pt(14)
        p2.font.color.rgb = MUTED
        p2.font.name = 'Arial'


def add_bullet_list(slide, x, y, width, height, bullets, font_size=18):
    box = slide.shapes.add_textbox(x, y, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()
    for index, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        p.font.size = Pt(font_size)
        p.font.color.rgb = DARK
        p.font.name = 'Arial'
        p.alignment = PP_ALIGN.LEFT
        p.bullet = True
        p.space_after = Pt(8)

# Slide 1: title
slide1 = prs.slides.add_slide(prs.slide_layouts[6])
add_title(slide1, 'Portfolio de GNABRO Schella Elif', 'BTS RHCOM | Gestion des Ressources Humaines & Communication')

hero_text = slide1.shapes.add_textbox(Inches(0.95), Inches(2.15), Inches(6.8), Inches(3.0))
text_frame = hero_text.text_frame
text_frame.clear()
paragraphs = [
    ('Étudiante en 2e année de BTS RHCOM', 22, True),
    ('Je transforme les relations humaines en levier de performance.', 20, False),
    ('Curieuse, dynamique et attentive aux détails, je mets l’écoute et l’organisation au cœur de mon parcours.', 16, False),
    ('Disponible immédiatement pour un stage de validation.', 16, False),
]
for idx, (text, size, bold) in enumerate(paragraphs):
    p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.name = 'Arial'
    p.font.color.rgb = DARK
    p.space_after = Pt(8)

if photo.exists():
    slide1.shapes.add_picture(str(photo), Inches(8.8), Inches(1.7), width=Inches(3.3), height=Inches(3.9))

contact_box = slide1.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(5.7), Inches(11.25), Inches(0.95))
contact_box.fill.solid()
contact_box.fill.fore_color.rgb = BG_CARD
contact_box.line.color.rgb = BORDER

ctf = contact_box.text_frame
ctf.clear()
ctf.word_wrap = True
p = ctf.paragraphs[0]
p.text = '📞 07 18 60 52 91   •   ✉️ gnabroelif840@gmail.com   •   📍 Cocody, Riviera 2'
p.font.size = Pt(15)
p.font.bold = True
p.font.name = 'Arial'
p.font.color.rgb = PRIMARY
p.alignment = PP_ALIGN.CENTER

# Slide 2: experience
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
add_title(slide2, 'Expériences professionnelles', 'Un parcours de service client, d’accueil et de gestion quotidienne')

shape1 = slide2.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(2.0), Inches(5.6), Inches(4.2))
shape1.fill.solid(); shape1.fill.fore_color.rgb = BG_CARD; shape1.line.color.rgb = BORDER
shape2 = slide2.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(7.0), Inches(2.0), Inches(5.6), Inches(4.2))
shape2.fill.solid(); shape2.fill.fore_color.rgb = BG_CARD; shape2.line.color.rgb = BORDER

add_bullet_list(slide2, Inches(1.2), Inches(2.3), Inches(5.0), Inches(3.5), [
    'Juin 2022 – Service Accueil',
    'Accueil chaleureux et prise en charge de la clientèle',
    'Conseil client personnalisé et aide à la décision',
    'Gestion des stocks et suivi des ventes',
], font_size=17)

add_bullet_list(slide2, Inches(7.25), Inches(2.3), Inches(5.0), Inches(3.0), [
    'Août 2021 – Gestionnaire Clientèle',
    'Accueil physique des clients',
    'Tenue, ouverture et gestion de la caisse',
], font_size=17)

# Slide 3: formation
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
add_title(slide3, 'Formation & parcours scolaire', 'Des bases solides pour évoluer en RH et communication')

shape = slide3.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(2.0), Inches(11.4), Inches(4.6))
shape.fill.solid(); shape.fill.fore_color.rgb = BG_CARD; shape.line.color.rgb = BORDER

add_bullet_list(slide3, Inches(1.2), Inches(2.25), Inches(10.8), Inches(4.0), [
    '2023 - 2024 : BTS RHCOM (Validé) – Abidjan',
    'Validation de la 2e année en Gestion des Ressources Humaines et Communication des Entreprises.',
    '2023 - 2024 : Baccalauréat Série A2 – Lycée Moderne 1 de Gagnoa',
    '2019 - 2020 : BEPC – Lycée Moderne de Cocody',
], font_size=19)

# Slide 4: skills
slide4 = prs.slides.add_slide(prs.slide_layouts[6])
add_title(slide4, 'Atouts & compétences', 'Des qualités humaines et professionnelles au service de l’entreprise')

cards = [
    ('Compétences métier', ['Communication interne', 'Gestion du temps', 'Organisation', 'Leadership']),
    ('Soft skills', ['Ponctuelle', 'Organisée', 'Discrète', 'Dynamique']),
    ('Langues & passions', ['Français (Natif)', 'Anglais (Scolaire)', 'Lecture', 'Chant', 'Couture']),
]

for idx, (title, items) in enumerate(cards):
    x = Inches(0.95 + idx * 4.1)
    y = Inches(2.25)
    w = Inches(3.6)
    h = Inches(3.75)
    shape = slide4.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = BG_CARD
    shape.line.color.rgb = BORDER

    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = PRIMARY
    p.font.name = 'Arial'
    p.alignment = PP_ALIGN.CENTER
    for item in items:
        p2 = tf.add_paragraph()
        p2.text = item
        p2.font.size = Pt(14)
        p2.font.color.rgb = DARK
        p2.font.name = 'Arial'
        p2.alignment = PP_ALIGN.CENTER
        p2.level = 0

# Slide 5: closing
slide5 = prs.slides.add_slide(prs.slide_layouts[6])
add_title(slide5, 'Prête à relever le défi ?', 'Disponible immédiatement pour un stage de validation')

closing = slide5.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(1.1), Inches(2.15), Inches(11.0), Inches(2.8))
closing.fill.solid()
closing.fill.fore_color.rgb = BG_CARD
closing.line.color.rgb = BORDER

ctf = closing.text_frame
ctf.clear()
for idx, text in enumerate([
    'GNABRO Schella Elif',
    '07 18 60 52 91',
    'gnabroelif840@gmail.com',
    'Cocody, Riviera 2',
]):
    p = ctf.paragraphs[0] if idx == 0 else ctf.add_paragraph()
    p.text = text
    p.font.size = Pt(24 if idx == 0 else 20)
    p.font.bold = idx == 0
    p.font.name = 'Arial'
    p.font.color.rgb = DARK
    p.alignment = PP_ALIGN.CENTER

prs.save(output)
print(f'PowerPoint généré : {output}')

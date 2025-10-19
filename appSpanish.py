from flask import Flask, request, send_file
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import openai
import os

app = Flask(__name__)
openai.api_key = os.getenv('OPENAI_API_KEY')

def add_textbox(slide, left, top, width, height, text, bold=False, font_size=Pt(18), centered=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    if centered:
        tf.text = text
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        tf.paragraphs[0].runs[0].font.bold = bold
        tf.paragraphs[0].runs[0].font.size = font_size
    else:
        p = tf.add_paragraph()
        p.text = text
        p.font.bold = bold
        p.font.size = font_size
    return tf

def generate_title(prompt, max_tokens=20):
    response = openai.Completion.create(engine="text-davinci-002", prompt=f"{prompt}", temperature=0.5, max_tokens=max_tokens)
    return response.choices[0].text.strip()

def generate_content(prompt, max_tokens=100):
    response = openai.Completion.create(engine="text-davinci-002", prompt=f"{prompt}", temperature=0.5, max_tokens=max_tokens)
    return response.choices[0].text.strip()

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        title = request.form.get('title')
        num_topics = int(request.form.get('num_topics'))

        prs = Presentation('pUNLA.pptx')

        title_slide_layout = prs.slide_layouts[0]
        blank_slide_layout = prs.slide_layouts[5]  # Plantilla de diapositiva en blanco

        # Slide 0: Title
        slide = prs.slides[0]
        add_textbox(slide, Pt(prs.slide_width / 3), Pt(200), prs.slide_width / 3 * 2, Pt(50), title, bold=True, font_size=Pt(28), centered=True)

        # Slide 1: Topics
        topics_slide = prs.slides[1]
        topics_done = []

        # Add title to the second slide
        add_textbox(topics_slide, Pt(100), Pt(50), prs.slide_width - Pt(200), Pt(50), "Temática a tratar", bold=True, font_size=Pt(28))

        for i in range(num_topics):
            topic = None
            while topic is None or topic in topics_done:
                topic = generate_title(f"Por favor proporciona un tema relacionado con {title}.")
            topics_done.append(topic)

            left = Pt(100) if i < num_topics / 2 else prs.slide_width / 2
            top = Pt(100+(i*100)) if i < num_topics / 2 else Pt(100+((i-int(num_topics/2))*100))
            add_textbox(topics_slide, left, top, prs.slide_width / 2 - Pt(200), Pt(50), f"{i+1}: {topic[:50]}")

        # Slide 2 to num_topics+1: Content
        for i, topic in enumerate(topics_done):
            content = generate_content(f"Por favor proporciona un breve resumen sobre {topic}.")
            slide = prs.slides.add_slide(blank_slide_layout)
            add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), f"{topic[:50]}")
            add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), content)

        # Conclusion Slide
        slide = prs.slides.add_slide(blank_slide_layout)
        conclusion = generate_content(f"Por favor proporciona una conclusión para la presentación sobre {title}.")
        add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Conclusión")
        add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), conclusion)

        # References Slide
        slide = prs.slides.add_slide(blank_slide_layout)
        tf = add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Referencias")

        references = [
            "Apellido1, N. (Año). Título del artículo. Nombre de la revista, volumen(número), páginas.",
            "Apellido2, N. (Año). Título del libro. Editorial.",
            "Apellido3, N. (Año). Título del artículo. Nombre de la conferencia, lugar.",
        ]

        for reference in references:
            p = tf.add_paragraph()
            p.text = reference
            p.level = 0

        prs.save('presentation.pptx')
        return send_file('presentation.pptx', as_attachment=True)

    return '''
                <form method="POST">
                    Título: <input type="text" name="title"><br>
                    Número de Temas: <input type="number" name="num_topics" min="5" max="10"><br>
                    <input type="submit" value="Generar Presentación">
                </form>
            '''

if __name__ == '__main__':
    app.run(debug=True)


# from flask import Flask, request, send_file
# from pptx import Presentation
# from pptx.util import Pt
# from pptx.enum.text import PP_ALIGN
# from pptx.dml.color import RGBColor
# import openai
# import os
#
# app = Flask(__name__)
# openai.api_key = os.getenv('OPENAI_API_KEY')
#
# def add_textbox(slide, left, top, width, height, text, bold=False, font_size=Pt(18), centered=False):
#     txBox = slide.shapes.add_textbox(left, top, width, height)
#     tf = txBox.text_frame
#     tf.word_wrap = True
#     if centered:
#         tf.text = text
#         tf.paragraphs[0].alignment = PP_ALIGN.CENTER
#         tf.paragraphs[0].runs[0].font.bold = bold
#         tf.paragraphs[0].runs[0].font.size = font_size
#     else:
#         p = tf.add_paragraph()
#         p.text = text
#         p.font.bold = bold
#         p.font.size = font_size
#     return tf
#
# def generate_title(prompt, max_tokens=20):
#     response = openai.Completion.create(engine="text-davinci-002", prompt=f"{prompt}", temperature=0.5, max_tokens=max_tokens)
#     return response.choices[0].text.strip()
#
# def generate_content(prompt, max_tokens=100):
#     response = openai.Completion.create(engine="text-davinci-002", prompt=f"{prompt}", temperature=0.5, max_tokens=max_tokens)
#     return response.choices[0].text.strip()
#
# @app.route('/', methods=['GET', 'POST'])
# def index():
#     if request.method == 'POST':
#         title = request.form.get('title')
#         num_topics = int(request.form.get('num_topics'))
#
#         prs = Presentation('pUNLA.pptx')
#
#         title_slide_layout = prs.slide_layouts[0]
#         blank_slide_layout = prs.slide_layouts[5]  # Plantilla de diapositiva en blanco
#
#         # Slide 0: Title
#         slide = prs.slides[0]
#         add_textbox(slide, Pt(prs.slide_width / 3), Pt(200), prs.slide_width / 3 * 2, Pt(50), title, bold=True, font_size=Pt(28), centered=True)
#
#         # Slide 1: Topics
#         topics_slide = prs.slides[1]
#         topics_done = []
#
#         # Add title to the second slide
#         add_textbox(topics_slide, Pt(100), Pt(50), prs.slide_width - Pt(200), Pt(50), "Temática a tratar", bold=True, font_size=Pt(28))
#
#         for i in range(num_topics):
#             topic = None
#             while topic is None or topic in topics_done:
#                 topic = generate_title(f"Por favor proporciona un tema relacionado con {title}.")
#             topics_done.append(topic)
#
#             left = Pt(100) if i < num_topics / 2 else prs.slide_width / 2
#             top = Pt(100+(i*100)) if i < num_topics / 2 else Pt(100+((i-int(num_topics/2))*100))
#             add_textbox(topics_slide, left, top, prs.slide_width / 2 - Pt(200), Pt(50), f"{i+1}: {topic}")
#
#         # Slide 2 to num_topics+1: Content
#         for i, topic in enumerate(topics_done):
#             content = generate_content(f"Por favor proporciona un breve resumen sobre {topic}.")
#             slide = prs.slides.add_slide(blank_slide_layout)
#             add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), f"{topic}")
#             add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), content)
#
#         # Conclusion Slide
#         slide = prs.slides.add_slide(blank_slide_layout)
#         conclusion = generate_content(f"Por favor proporciona una conclusión para la presentación sobre {title}.")
#         add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Conclusión")
#         add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), conclusion)
#
#         # References Slide
#         slide = prs.slides.add_slide(blank_slide_layout)
#         tf = add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Referencias")
#
#         references = [
#             "Apellido1, N. (Año). Título del artículo. Nombre de la revista, volumen(número), páginas.",
#             "Apellido2, N. (Año). Título del libro. Editorial.",
#             "Apellido3, N. (Año). Título del artículo. Nombre de la conferencia, lugar.",
#         ]
#
#         for reference in references:
#             p = tf.add_paragraph()
#             p.text = reference
#             p.level = 0
#
#         prs.save('presentation.pptx')
#         return send_file('presentation.pptx', as_attachment=True)
#
#     return '''
#                 <form method="POST">
#                     Título: <input type="text" name="title"><br>
#                     Número de Temas: <input type="number" name="num_topics" min="5" max="10"><br>
#                     <input type="submit" value="Generar Presentación">
#                 </form>
#             '''
#
# if __name__ == '__main__':
#     app.run(debug=True)



# from flask import Flask, request, send_file
# from pptx import Presentation
# from pptx.util import Pt
# from pptx.enum.text import PP_ALIGN
# from pptx.dml.color import RGBColor
# import openai
# import os
#
# app = Flask(__name__)
# openai.api_key = os.getenv('OPENAI_API_KEY')
#
# def add_textbox(slide, left, top, width, height, text, bold=False, font_size=Pt(18), centered=False):
#     txBox = slide.shapes.add_textbox(left, top, width, height)
#     tf = txBox.text_frame
#     tf.word_wrap = True
#     if centered:
#         tf.text = text
#         tf.paragraphs[0].alignment = PP_ALIGN.CENTER
#         tf.paragraphs[0].runs[0].font.bold = bold
#         tf.paragraphs[0].runs[0].font.size = font_size
#     else:
#         MAX_CHARS = 40  # máximo número de caracteres en una línea
#         words = text.split()
#         line = words.pop(0)  # la primera palabra comienza la línea
#         for word in words:
#             # si añadir una palabra no hace que la línea supere el límite de caracteres
#             if len(line) + len(word) < MAX_CHARS:
#                 line += ' ' + word  # añadir palabra a la línea
#             else:  # si la línea es demasiado larga con la palabra adicional
#                 p = tf.add_paragraph()
#                 p.text = line
#                 p.font.bold = bold
#                 p.font.size = font_size
#                 line = word  # comenzar una nueva línea con la palabra actual
#         # asegurarse de que la última línea se añade también
#         p = tf.add_paragraph()
#         p.text = line
#         p.font.bold = bold
#         p.font.size = font_size
#     return tf
#
# def generate_text(prompt, max_tokens=100):
#     response = openai.Completion.create(engine="text-davinci-002", prompt=f"{prompt}", temperature=0.5, max_tokens=max_tokens)
#     return response.choices[0].text.strip()
#
# @app.route('/', methods=['GET', 'POST'])
# def index():
#     if request.method == 'POST':
#         title = request.form.get('title')
#         num_topics = int(request.form.get('num_topics'))
#
#         prs = Presentation('pUNLA.pptx')
#
#         title_slide_layout = prs.slide_layouts[0]
#         blank_slide_layout = prs.slide_layouts[5]  # Plantilla de diapositiva en blanco
#
#         # Slide 0: Title
#         slide = prs.slides[0]
#         add_textbox(slide, Pt(prs.slide_width / 3), Pt(200), prs.slide_width / 3 * 2, Pt(50), title, bold=True, font_size=Pt(28), centered=True)
#
#         # Slide 1: Topics
#         topics_slide = prs.slides[1]
#         topics_done = []
#
#         # Add title to the second slide
#         add_textbox(topics_slide, Pt(100), Pt(50), prs.slide_width - Pt(200), Pt(50), "Temática a tratar", bold=True, font_size=Pt(28))
#
#         for i in range(num_topics):
#             topic = None
#             while topic is None or topic in topics_done:
#                 topic = generate_text(f"Por favor proporciona un tema relacionado con {title}.", 20)
#             topics_done.append(topic)
#
#             left = Pt(100) if i < num_topics / 2 else prs.slide_width / 2
#             top = Pt(100+(i*100)) if i < num_topics / 2 else Pt(100+((i-int(num_topics/2))*100))
#             add_textbox(topics_slide, left, top, prs.slide_width / 2 - Pt(200), Pt(50), f"{i+1}: {topic}")
#
#         # Slide 2 to num_topics+1: Content
#         for i, topic in enumerate(topics_done):
#             content = generate_text(f"Por favor proporciona un breve resumen sobre {topic}.")
#             slide = prs.slides.add_slide(blank_slide_layout)
#             add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), f"{topic}")
#             add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), content)
#
#         # Conclusion Slide
#         slide = prs.slides.add_slide(blank_slide_layout)
#         conclusion = generate_text(f"Por favor proporciona una conclusión para la presentación sobre {title}.")
#         add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Conclusión")
#         add_textbox(slide, Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400), conclusion)
#
#         # References Slide
#         slide = prs.slides.add_slide(blank_slide_layout)
#         tf = add_textbox(slide, Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50), "Referencias")
#
#         references = [
#             "Apellido1, N. (Año). Título del artículo. Nombre de la revista, volumen(número), páginas.",
#             "Apellido2, N. (Año). Título del libro. Editorial.",
#             "Apellido3, N. (Año). Título del artículo. Nombre de la conferencia, lugar.",
#         ]
#
#         for reference in references:
#             p = tf.add_paragraph()
#             p.text = reference
#             p.level = 0
#
#         prs.save('presentation.pptx')
#         return send_file('presentation.pptx', as_attachment=True)
#
#     return '''
#                 <form method="POST">
#                     Título: <input type="text" name="title"><br>
#                     Número de Temas: <input type="number" name="num_topics" min="5" max="10"><br>
#                     <input type="submit" value="Generar Presentación">
#                 </form>
#             '''
#
# if __name__ == '__main__':
#     app.run(debug=True)
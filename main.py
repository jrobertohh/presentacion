# ─── main.py ───
from flask import Flask, request, send_file
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from openai import OpenAI          # ← cliente moderno
import os

app = Flask(__name__)
client = OpenAI()                  # lee OPENAI_API_KEY del entorno

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        title = request.form.get('title')
        num_topics = int(request.form.get('num_topics'))

        prs = Presentation('pUNLA.pptx')
        content_slide_layout = prs.slide_layouts[1]

        # Portada (slide 0 ya existe en la plantilla)
        slide = prs.slides[0]
        txBox = slide.shapes.add_textbox(
            Pt(prs.slide_width // 3), Pt(200),
            prs.slide_width // 3 * 2, Pt(50)
        )
        tf = txBox.text_frame
        p = tf.add_paragraph()
        p.text = title
        p.alignment = PP_ALIGN.CENTER
        run = p.runs[0]
        run.font.bold = True
        run.font.size = Pt(40)
        run.font.name = 'Arial'

        topics_done = set()

        # ── Bucle seguro: añade o reutiliza diapositivas ───────────────
        for i in range(num_topics):
            # ▸ 1. Pide un tema único
            while True:
                topic_prompt = f"Proporciona un tema relacionado con {title}."
                topic = client.completions.create(
                    model="gpt-3.5-turbo-instruct",
                    prompt=topic_prompt,
                    max_tokens=20,
                    temperature=0.5,
                ).choices[0].text.strip()
                if topic not in topics_done:
                    topics_done.add(topic)
                    break

            # ▸ 2. Pide resumen
            content_prompt = f"Redacta un párrafo breve sobre {topic}."
            content = client.completions.create(
                model="gpt-3.5-turbo-instruct",
                prompt=content_prompt,
                max_tokens=100,
                temperature=0.5,
            ).choices[0].text.strip()

            # ▸ 3. Obtén (o crea) la diapositiva i+1
            if len(prs.slides) <= i + 1:
                slide = prs.slides.add_slide(content_slide_layout)
            else:
                slide = prs.slides[i + 1]

            # ▸ 4. Inserta título y contenido
            txBox = slide.shapes.add_textbox(
                Pt(100), Pt(100), prs.slide_width - Pt(200), Pt(50)
            )
            txBox.text_frame.text = topic

            txBox = slide.shapes.add_textbox(
                Pt(100), Pt(200), prs.slide_width - Pt(200), Pt(400)
            )
            txBox.text_frame.text = content
        # ────────────────────────────────────────────────────────────────

        # Conclusiones y Referencias (igual que antes) …
        # [omitir: no cambia nada estructural]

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

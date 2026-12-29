
import json
import io
import streamlit as st
from PIL import Image
from google import genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

st.set_page_config(
    page_title="APPFORGE AI V2",
    page_icon="📊",
    layout="wide"
)

st.title("APPFORGE AI V2")
st.caption("Convert images into editable PowerPoint presentations")

api_key = st.text_input(
    "Gemini API Key",
    type="password",
    help="Your key is used for this session only."
)

uploaded = st.file_uploader(
    "Upload a screenshot or image",
    type=["png", "jpg", "jpeg"]
)

if uploaded:
    image = Image.open(uploaded).convert("RGB")
    st.image(image, caption="Uploaded reference", use_container_width=True)

    if st.button("Analyze and Create PPTX", type="primary"):
        if not api_key:
            st.error("Enter your Gemini API key.")
            st.stop()

        try:
            client = genai.Client(api_key=api_key)

            prompt = """
            Analyze this image and identify its text elements.
            Return ONLY valid JSON in this format:

            {
              "title": "Presentation title",
              "elements": [
                {
                  "text": "Example text",
                  "x": 10,
                  "y": 15,
                  "width": 60,
                  "height": 12,
                  "font_size": 24,
                  "bold": false
                }
              ]
            }

            Coordinates are percentages of image width and height.
            Identify visible text in reading order.
            Do not invent missing text.
            """

            with st.spinner("Analyzing image with Gemini..."):
                response = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[image, prompt]
                )

            result_text = response.text.strip()
            result_text = result_text.replace("```json", "")
            result_text = result_text.replace("```", "")

            data = json.loads(result_text)

            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)

            slide = prs.slides.add_slide(
                prs.slide_layouts[6]
            )

            for item in data.get("elements", []):
                x = float(item.get("x", 0))
                y = float(item.get("y", 0))
                w = float(item.get("width", 20))
                h = float(item.get("height", 8))

                x = max(0, min(x, 100))
                y = max(0, min(y, 100))
                w = max(1, min(w, 100 - x))
                h = max(1, min(h, 100 - y))

                shape = slide.shapes.add_textbox(
                    Inches(13.333 * x / 100),
                    Inches(7.5 * y / 100),
                    Inches(13.333 * w / 100),
                    Inches(7.5 * h / 100)
                )

                paragraph = shape.text_frame.paragraphs[0]
                paragraph.text = str(item.get("text", ""))

                font = paragraph.runs[0].font
                font.size = Pt(
                    min(72, max(8, float(
                        item.get("font_size", 18)
                    )))
                )
                font.bold = bool(item.get("bold", False))
                font.color.rgb = RGBColor(30, 30, 30)

            output = io.BytesIO()
            prs.save(output)
            output.seek(0)

            st.success("PowerPoint created successfully!")

            st.download_button(
                "Download Editable PowerPoint",
                data=output,
                file_name="APPFORGE_AI_V2.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )

            with st.expander("View AI analysis"):
                st.json(data)

        except Exception as error:
            st.error(f"Processing failed: {error}")

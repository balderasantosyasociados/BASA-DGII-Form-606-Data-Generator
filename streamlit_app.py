import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="BASA DGII Form 606 Data Generator", layout="wide")

with open("main.html", "r", encoding="utf-8") as f:
    html_content = f.read()

with open("generatorLine.js", "r", encoding="utf-8") as f:
    js_content = f.read()

# Inyecta el script directamente en el HTML para que funcione en Streamlit
full_html = html_content.replace(
    '<script src="generatorLine.js"></script>',
    f"<script>{js_content}</script>"
)

components.html(full_html, height=850, scrolling=True)

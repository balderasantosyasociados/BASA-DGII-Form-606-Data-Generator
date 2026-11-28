import os
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="BASA DGII Form 606 Data Generator", layout="wide")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

html_path = os.path.join(BASE_DIR, "index.html")
js_path = os.path.join(BASE_DIR, "generatorLine.js")

with open(html_path, "r", encoding="utf-8") as f:
    html_content = f.read()

if os.path.exists(js_path):
    with open(js_path, "r", encoding="utf-8") as f:
        js_content = f.read()
    html_content = html_content.replace(
        '<script src="generatorLine.js"></script>',
        f"<script>{js_content}</script>"
    ).replace(
        "<script src='generatorLine.js'></script>",
        f"<script>{js_content}</script>"
    )

components.html(html_content, height=850, scrolling=True)

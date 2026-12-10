with open("app_wurth_xlsx_v5.py", "r", encoding="utf-8") as f:
    src = f.read()

# 1. Remove the example buttons block in tab_ai
old_examples_block = '''    esempi = [
        "Devo incollare alluminio e vetro all'esterno, mi serve un prodotto grigio.",
        "Cerco tutti i siliconi o sigillanti disponibili nel colore Testa di Moro o Marrone.",
        "Quale prodotto Würth posso usare per sigillare in ambito alimentare (certificato ISEGA)?",
        "Devo incollare EPDM su calcestruzzo all'esterno."
    ]
    cols = st.columns(2)
    for idx, es in enumerate(esempi):
        if cols[idx % 2].button(f"💡 {es}", use_container_width=True):
            st.session_state["query_ai"] = es

'''

assert old_examples_block in src, "old_examples_block not found"
src = src.replace(old_examples_block, "", 1)

# 2. Add subtle background watermark & header logo support via logo_wurth.png (if present in repo/folder)
header_injection = '''import base64

def _get_base64_image(img_path: str) -> str:
    with open(img_path, "rb") as img_f:
        return base64.b64encode(img_f.read()).decode("utf-8")

logo_path = "logo_wurth.png" if os.path.exists("logo_wurth.png") else ("wurth-logo-8.ico" if os.path.exists("wurth-logo-8.ico") else "")
if logo_path:
    _b64 = _get_base64_image(logo_path)
    _mime = "image/png" if logo_path.lower().endswith(".png") else "image/x-icon"
    st.markdown(
        f"""
        <style>
        .stApp {{
            background-image: linear-gradient(rgba(255, 255, 255, 0.94), rgba(255, 255, 255, 0.94)), url("data:{_mime};base64,{_b64}");
            background-repeat: no-repeat;
            background-position: center 65%;
            background-size: 320px auto;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )

_col_logo, _col_title = st.columns([1, 6], vertical_alignment="center")
with _col_logo:
    if logo_path:
        st.image(logo_path, width=68)
with _col_title:
    st.title("Consulente AI Adesivi & Sigillanti Würth")
'''

old_title_block = '''st.title("🔴 Consulente AI Adesivi & Sigillanti Würth")
'''

assert old_title_block in src, "old_title_block not found"
src = src.replace(old_title_block, header_injection, 1)

with open("app_wurth_xlsx_v6.py", "w", encoding="utf-8") as f:
    f.write(src)

import py_compile
py_compile.compile("app_wurth_xlsx_v6.py", doraise=True)
print("app_wurth_xlsx_v6.py compiled cleanly!")
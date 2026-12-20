import streamlit as st
from pdf2docx import Converter
from PIL import Image
import tempfile
import os
import subprocess
import shutil

st.set_page_config(
    page_title="CONMO",
    page_icon="✦",
    layout="centered"
)

# ==============================
# CUSTOM DESIGN
# ==============================

st.markdown("""
<style>

/* MAIN BACKGROUND */

.stApp {
    background: #080B08;
    color: #F1F5EE;
}

.block-container {
    max-width: 850px;
    padding-top: 3rem;
    padding-bottom: 3rem;
}

/* TYPOGRAPHY */

h1 {
    color: #F5F8F2 !important;
    font-size: 58px !important;
    font-weight: 850 !important;
    text-align: center;
    letter-spacing: -2.5px;
    font-family: 'Arial', sans-serif;
}

h2, h3 {
    color: #EAF2E5 !important;
    font-weight: 750 !important;
    letter-spacing: -0.5px;
}

p, label {
    color: #A4B09F !important;
    font-size: 15px;
    line-height: 1.7;
}

/* GLASSMORPHISM TABS */

.stTabs [data-baseweb="tab-list"] {
    gap: 12px;
    justify-content: center;
    background: rgba(255, 255, 255, 0.025);
    backdrop-filter: blur(15px);
    -webkit-backdrop-filter: blur(15px);
    border: 1px solid rgba(197, 245, 80, 0.12);
    border-radius: 18px;
    padding: 10px;
}

/* UNSELECTED TABS */

.stTabs [data-baseweb="tab"] {
    background: rgba(255, 255, 255, 0.045) !important;
    border: 1px solid rgba(197, 245, 80, 0.18) !important;
    border-radius: 12px;
    padding: 13px 20px;
    color: #E5EBDD !important;
    font-weight: 700;
    transition: all 0.3s ease;
}

/* FORCE TEXT VISIBILITY */

.stTabs [data-baseweb="tab"] p,
.stTabs [data-baseweb="tab"] span {
    color: inherit !important;
}

/* HOVER EFFECT */

.stTabs [data-baseweb="tab"]:hover {
    background: rgba(197, 245, 80, 0.12) !important;
    border-color: #C5F550 !important;
    color: #C5F550 !important;
}

/* SELECTED TAB */

.stTabs [data-baseweb="tab"][aria-selected="true"] {
    background: rgba(197, 245, 80, 0.18) !important;
    border: 1px solid #C5F550 !important;
    color: #D5FF76 !important;
    box-shadow:
        0 0 12px rgba(197, 245, 80, 0.12),
        inset 0 0 12px rgba(197, 245, 80, 0.06);
}

/* SELECTED TEXT */

.stTabs [data-baseweb="tab"][aria-selected="true"] p,
.stTabs [data-baseweb="tab"][aria-selected="true"] span {
    color: #D5FF76 !important;
}

/* REMOVE DEFAULT TAB UNDERLINE */

.stTabs [data-baseweb="tab-highlight"] {
    background: transparent !important;
}

.stTabs [data-baseweb="tab-border"] {
    background: transparent !important;
}

/* BUTTONS */

.stButton > button {
    background: linear-gradient(120deg, #C5F550, #A7D936);
    color: #10170B !important;
    border: none;
    border-radius: 12px;
    padding: 14px;
    font-weight: 800;
    font-size: 15px;
    width: 100%;
    min-height: 50px;
    transition: all 0.3s ease;
}

.stButton > button:hover {
    background: #D7FF70;
    transform: translateY(-3px);
    box-shadow: 0 8px 25px #C5F55035;
}

/* DOWNLOAD BUTTON */

.stDownloadButton > button {
    background: #203D26;
    color: #C5F550 !important;
    border: 1px solid #477B3D;
    border-radius: 12px;
    width: 100%;
    min-height: 50px;
    font-weight: 750;
    transition: all 0.3s ease;
}

.stDownloadButton > button:hover {
    background: #315B34;
    border-color: #C5F550;
    box-shadow: 0 5px 20px #C5F55025;
}

/* FILE UPLOADER */

[data-testid="stFileUploader"] {
    background: #141A15;
    border: 2px dashed #547A39;
    border-radius: 18px;
    padding: 28px 22px;
    min-height: 190px;
    transition: all 0.3s ease;
}

[data-testid="stFileUploader"]:hover {
    border-color: #C5F550;
    box-shadow: 0 5px 25px #C5F55018;
}

[data-testid="stFileUploaderDropzone"] {
    min-height: 135px;
    background: #0D130E;
    border: none;
    border-radius: 12px;
}

[data-testid="stFileUploaderDropzoneInstructions"] {
    font-size: 16px;
    color: #B5C1AE;
}

/* FILE UPLOADER BUTTON */

[data-testid="stFileUploader"] button {
    background: #29452C;
    color: #D8F5B0 !important;
    border: 1px solid #547A39;
    border-radius: 8px;
}

/* PROGRESS BAR */

.stProgress > div > div > div {
    background: linear-gradient(90deg, #86B82E, #C5F550);
}

/* ALERTS */

[data-testid="stAlert"] {
    border-radius: 12px;
}

/* DIVIDERS */

hr {
    border-color: #263126;
}

/* INPUT TEXT */

.stTextInput input {
    background: #141A15;
    color: white;
    border: 1px solid #354434;
    border-radius: 10px;
}

/* SPINNER */

.stSpinner > div {
    border-top-color: #C5F550 !important;
}

/* FOOTER */

footer {
    visibility: hidden;
}

#MainMenu {
    visibility: hidden;
}

</style>
""", unsafe_allow_html=True)


# ==============================
# HEADER
# ==============================

st.markdown(
    "<h1>conmo<span style='color:#C5F550'>.</span></h1>",
    unsafe_allow_html=True
)

st.markdown(
    "<p style='text-align:center;font-size:17px;'>"
    "Everything you need to convert your files.<br>"
    "<span style='color:#C5F550 !important;'>"
    "Simple. Fast. Effortless."
    "</span></p>",
    unsafe_allow_html=True
)

st.write("")
st.divider()

st.markdown(
    "<h3 style='text-align:center;'>Choose your conversion tool</h3>",
    unsafe_allow_html=True
)

tab1, tab2, tab3 = st.tabs([
    "📄 PDF to Word",
    "📝 Word to PDF",
    "🖼️ Images to PDF"
])


# ==============================
# PDF TO WORD
# ==============================

with tab1:

    st.subheader("PDF to Word")
    st.write("Turn your PDF documents into editable Word files.")

    pdf = st.file_uploader(
        "Upload your PDF document",
        type=["pdf"],
        key="pdf"
    )

    if pdf and st.button("Convert to Word", key="pdf_convert"):

        try:
            with tempfile.TemporaryDirectory() as temp:

                input_file = os.path.join(temp, "input.pdf")
                output_file = os.path.join(temp, "output.docx")

                with open(input_file, "wb") as f:
                    f.write(pdf.getbuffer())

                with st.spinner("Converting your document..."):

                    progress = st.progress(20)

                    cv = Converter(input_file)

                    try:
                        cv.convert(output_file)
                    finally:
                        cv.close()

                    progress.progress(100)

                with open(output_file, "rb") as f:
                    result = f.read()

                st.success("Your Word document is ready!")

                st.download_button(
                    "⬇ Download Word Document",
                    result,
                    file_name="converted.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

        except Exception as e:
            st.error(f"Conversion failed: {e}")


# ==============================
# WORD TO PDF
# ==============================

with tab2:

    st.subheader("Word to PDF")
    st.write("Turn your Word documents into PDF files.")

    doc = st.file_uploader(
        "Upload your Word document",
        type=["docx"],
        key="doc"
    )

    if doc and st.button("Convert to PDF", key="doc_convert"):

        try:
            with tempfile.TemporaryDirectory() as temp:

                input_file = os.path.join(temp, "input.docx")
                output_file = os.path.join(temp, "output.pdf")

                with open(input_file, "wb") as f:
                    f.write(doc.getbuffer())

                # Locate LibreOffice

                soffice = shutil.which("soffice")

                if not soffice:

                    windows_path = (
                        r"C:\Program Files\LibreOffice\program\soffice.exe"
                    )

                    windows_path_32 = (
                        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
                    )

                    if os.path.exists(windows_path):
                        soffice = windows_path

                    elif os.path.exists(windows_path_32):
                        soffice = windows_path_32

                    else:
                        raise FileNotFoundError(
                            "LibreOffice was not found. "
                            "Please install LibreOffice."
                        )

                with st.spinner("Converting your document..."):

                    progress = st.progress(30)

                    subprocess.run(
                        [
                            soffice,
                            "--headless",
                            "--convert-to",
                            "pdf",
                            "--outdir",
                            temp,
                            input_file
                        ],
                        check=True,
                        capture_output=True,
                        text=True,
                        timeout=120
                    )

                    generated_pdf = os.path.join(temp, "input.pdf")

                    if not os.path.exists(generated_pdf):
                        raise Exception(
                            "LibreOffice did not generate the PDF file."
                        )

                    os.replace(generated_pdf, output_file)

                    progress.progress(100)

                with open(output_file, "rb") as f:
                    result = f.read()

                st.success("Your PDF is ready!")

                st.download_button(
                    "⬇ Download PDF",
                    result,
                    file_name="converted.pdf",
                    mime="application/pdf"
                )

        except subprocess.TimeoutExpired:
            st.error("Conversion timed out. Please try a smaller document.")

        except Exception as e:
            st.error(f"Conversion failed: {e}")


# ==============================
# IMAGES TO PDF
# ==============================

with tab3:

    st.subheader("Images to PDF")
    st.write("Combine multiple images into one PDF document.")

    images = st.file_uploader(
        "Upload your images",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True
    )

    if images:

        st.success(f"{len(images)} images selected.")

        if st.button("Convert to PDF", key="image_convert"):

            try:
                with tempfile.TemporaryDirectory() as temp:

                    converted_images = []

                    with st.spinner("Combining your images..."):

                        progress = st.progress(0)

                        for i, img in enumerate(images):

                            image = Image.open(img).convert("RGB")

                            converted_images.append(image)

                            progress.progress(
                                int((i + 1) / len(images) * 80)
                            )

                        output_file = os.path.join(temp, "images.pdf")

                        converted_images[0].save(
                            output_file,
                            save_all=True,
                            append_images=converted_images[1:]
                        )

                        progress.progress(100)

                        with open(output_file, "rb") as f:
                            result = f.read()

                        st.success("Your PDF is ready!")

                        st.download_button(
                            "⬇ Download PDF",
                            result,
                            file_name="images_to_pdf.pdf",
                            mime="application/pdf"
                        )

            except Exception as e:
                st.error(f"Conversion failed: {e}")


# ==============================
# FOOTER
# ==============================

st.divider()

st.markdown(
    "<p style='text-align:center;font-size:13px;'>"
    "✦ Made with care by "
    "<span style='color:#C5F550 !important;font-weight:700;'>CONMO.</span>"
    "</p>",
    unsafe_allow_html=True
)
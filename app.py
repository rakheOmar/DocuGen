import base64
import io
import json
import os
import re

import litellm
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from dotenv import load_dotenv

# --- App Configuration ---
st.set_page_config(page_title="DocuGen", page_icon="📄", layout="wide")

# Load environment variables (local)
load_dotenv()

# Setup API Key for Streamlit Community Cloud
api_key = os.environ.get("GROQ_API_KEY")
if not api_key:
    try:
        api_key = st.secrets["GROQ_API_KEY"]
        os.environ["GROQ_API_KEY"] = api_key
    except Exception:
        st.warning(
            "GROQ_API_KEY not found. Please set it in your .env or Streamlit secrets."
        )

MODEL_NAME = "groq/meta-llama/llama-4-scout-17b-16e-instruct"

# --- Helper Functions ---


def clean_text(text):
    if not isinstance(text, str):
        return str(text)
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)


def set_font(run, font_name, font_size):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    r = run._element
    r.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def generate_qa_and_theory(
    topic, num_questions=5, depth="brief", specific_questions=None
):
    if specific_questions:
        prompt = f"""
        You are an expert technical writer. The topic is '{topic}'.
        First, provide a {depth} theory section.
        Then, answer the following specific questions in a {depth} manner:
        {specific_questions}

        After answering those specific questions, generate additional relevant questions and answers about the topic until you have provided a total of exactly {num_questions} questions and answers in the JSON. If the number of specific questions is already equal to or greater than {num_questions}, just answer the specific questions.

        Do NOT use any markdown syntax (no asterisks **, no backticks ```, no bolding, no headings) in your text. Provide plain text only. You may use LaTeX formatted math equations like $$equation$$ or \\(equation\\).

        Provide the output in JSON format exactly like this:
        {{
            "theory": "A {depth} theory about the topic (if relevant, else leave empty).",
            "qa": [
                {{"q": "Question text", "a": "Answer text with LaTeX formatted math equations like $$equation$$ or \\(equation\\)"}}
            ]
        }}
        """
    else:
        prompt = f"""
        You are an expert technical writer. The topic is '{topic}'.
        Please provide a {depth} theory section and generate exactly {num_questions} relevant questions with their answers in a {depth} manner.

        Do NOT use any markdown syntax (no asterisks **, no backticks ```, no bolding, no headings) in your text. Provide plain text only. You may use LaTeX formatted math equations like $$equation$$ or \\(equation\\).

        Provide the output in JSON format exactly like this:
        {{
            "theory": "A {depth} theory about the topic.",
            "qa": [
                {{"q": "Question text", "a": "Answer text with LaTeX formatted math equations like $$equation$$ or \\(equation\\)"}}
            ]
        }}
        """

    response = litellm.completion(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"},
    )

    try:
        text = response.choices[0].message.content
        if not text:
            return {"theory": "", "qa": []}
        data = json.loads(text)
        return data
    except Exception as e:
        return {"theory": "", "qa": []}


def generate_conclusion(topic):
    prompt = f"Write a single, brief, professional conclusion paragraph for a practical experiment report about '{topic}'. Do NOT use any markdown formatting, bullet points, or multiple options. Provide only the plain text conclusion."
    response = litellm.completion(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
    )
    content = response.choices[0].message.content
    return content.strip() if content else ""


def add_custom_heading(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(clean_text(text))
    r.bold = True
    set_font(r, "Times New Roman", 12)
    return p


def generate_image_caption(image_bytes):
    try:
        base64_image = base64.b64encode(image_bytes).decode("utf-8")
        prompt = "Provide a brief, single-sentence caption describing what is happening in this image."
        response = litellm.completion(
            model=MODEL_NAME,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:image/jpeg;base64,{base64_image}"
                            },
                        },
                    ],
                }
            ],
        )
        content = response.choices[0].message.content
        return content.strip() if content else "Image description"
    except Exception as e:
        return "Image description"


def generate_test_cases(code_content):
    prompt = f"Analyze the following code and provide sample test cases and their expected output. Only provide the text that should go into the 'Sample Test Cases / Output' section of a document. Keep it concise. Do NOT use any markdown syntax (no asterisks **, no backticks ```, no bolding). Provide plain text only.\n\nCode:\n{code_content}"
    response = litellm.completion(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
    )
    content = response.choices[0].message.content
    return content.strip() if content else ""


def get_subject_abbreviation(subject):
    mapping = {
        "Cloud Computing": "CC",
        "Data Analytics and Visualization": "DAV",
        "Cryptography and System Security": "CSS",
        "Software Engineering and Product Management": "SEPM",
        "Machine Learning": "ML",
    }
    return mapping.get(
        subject, "".join([word[0] for word in subject.split() if word]).upper()
    )


# --- Streamlit UI ---

st.title("📄 DocuGen")
st.markdown("Dynamic document generator for practical experiment reports.")

subjects = [
    "Cloud Computing",
    "Data Analytics and Visualization",
    "Cryptography and System Security",
    "Software Engineering and Product Management",
    "Machine Learning",
    "Custom",
]

with st.sidebar:
    st.header("Document Settings")
    lab_choice = st.selectbox("Subject / Lab Type", subjects)

    if lab_choice == "Custom":
        lab_type = st.text_input("Enter Custom Lab Type", "My Custom Lab")
    else:
        lab_type = lab_choice

    exp_no_raw = st.number_input(
        "Experiment Number", min_value=1, max_value=100, value=1
    )
    exp_no = f"{int(exp_no_raw):02d}"

    st.subheader("Content Configuration")
    depth = st.selectbox(
        "Detail Depth", ["brief", "moderate", "in-depth", "comprehensive"]
    )
    num_questions = st.number_input("Number of Q&A", min_value=1, max_value=20, value=5)

exp_title = st.text_input(
    "Experiment Title / Topic", placeholder="e.g. Introduction to AWS EC2 Instances"
)

st.markdown("### Specific Questions (Optional)")
has_specific_q = st.checkbox("I have specific questions to answer")
specific_questions = None
if has_specific_q:
    specific_questions = st.text_area(
        "Enter your questions (comma separated or as a list):"
    )

st.markdown("### Assets")
uploaded_files = st.file_uploader(
    "Upload code files and images (png, jpg, py, java, cpp, html, css, js...)",
    accept_multiple_files=True,
)

if st.button("Generate Document", type="primary"):
    if not exp_title:
        st.error("Please enter an Experiment Title/Topic.")
        st.stop()

    if not os.environ.get("GROQ_API_KEY"):
        st.error(
            "GROQ_API_KEY is missing. Please configure it in Streamlit secrets or .env file."
        )
        st.stop()

    with st.status("Generating Document...", expanded=True) as status:
        # Setup Document
        template_path = "document_template.docx"
        if os.path.exists(template_path):
            doc = Document(template_path)
        else:
            doc = Document()

        style = doc.styles["Normal"]
        font = style.font
        font.name = "Times New Roman"
        font.size = Pt(12)

        header = doc.sections[0].header
        header_p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        header_p.text = clean_text(f"{lab_type} Lab:- {exp_no}\nAim:- {exp_title}")
        for i, run in enumerate(header_p.runs):
            run.bold = True
            set_font(run, "Times New Roman", 12)
            if i < len(header_p.runs) - 1:
                run.add_break()

        st.write("Generating Q&A and Theory...")
        qa_data = generate_qa_and_theory(
            exp_title,
            num_questions,
            depth,
            specific_questions if has_specific_q else None,
        )

        if qa_data.get("theory"):
            add_custom_heading(doc, "Theory")
            p = doc.add_paragraph()
            r = p.add_run(clean_text(qa_data["theory"]))
            set_font(r, "Times New Roman", 12)

        if qa_data.get("qa"):
            add_custom_heading(doc, "Questions & Answers")
            for index, item in enumerate(qa_data.get("qa", []), 1):
                p = doc.add_paragraph()
                r = p.add_run(clean_text(f"Q{index}: {item['q']}"))
                r.bold = True
                set_font(r, "Times New Roman", 12)
                p = doc.add_paragraph()
                r = p.add_run(clean_text(item["a"]))
                set_font(r, "Times New Roman", 12)

        if uploaded_files:
            st.write("Processing uploaded assets...")
            for file in uploaded_files:
                ext = os.path.splitext(file.name)[1].lower()

                if ext in [".png", ".jpg", ".jpeg"]:
                    st.write(f"- Generating caption for {file.name}...")
                    image_bytes = file.getvalue()
                    caption = generate_image_caption(image_bytes)
                    image_stream = io.BytesIO(image_bytes)
                    doc.add_picture(image_stream, width=Inches(6.0))
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    r = p.add_run(clean_text(f"Figure: {caption}"))
                    r.italic = True
                    set_font(r, "Times New Roman", 10)

                elif ext in [
                    ".py",
                    ".java",
                    ".cpp",
                    ".c",
                    ".js",
                    ".ts",
                    ".html",
                    ".css",
                    ".txt",
                    ".sh",
                    ".bash",
                    ".json",
                ]:
                    st.write(f"- Processing code file {file.name}...")
                    code_content = file.getvalue().decode("utf-8", errors="ignore")
                    add_custom_heading(doc, f"Implementation Code: {file.name}")
                    p = doc.add_paragraph()
                    r = p.add_run(clean_text(code_content))
                    set_font(r, "Consolas", 10)

                    test_cases = generate_test_cases(code_content)
                    if test_cases:
                        add_custom_heading(
                            doc, f"Sample Test Cases / Output ({file.name})"
                        )
                        p = doc.add_paragraph()
                        r = p.add_run(clean_text(test_cases))
                        set_font(r, "Consolas", 10)

        st.write("Generating Conclusion...")
        conclusion = generate_conclusion(exp_title)
        add_custom_heading(doc, "Conclusion")
        p = doc.add_paragraph()
        r = p.add_run(clean_text(conclusion))
        set_font(r, "Times New Roman", 12)

        status.update(
            label="Document Generation Complete!", state="complete", expanded=False
        )

    # Save to buffer
    doc_buffer = io.BytesIO()
    doc.save(doc_buffer)
    doc_buffer.seek(0)

    # Offer Download
    out_name = f"OMARRAKHE_T22_94_EXP{exp_no}.docx"
    st.success("Your document is ready!")
    st.download_button(
        label="Download Document",
        data=doc_buffer,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
    )

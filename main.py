import base64
import json
import os

import litellm
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from dotenv import load_dotenv

load_dotenv()

# Initialize LiteLLM with Groq
api_key = os.getenv("GROQ_API_KEY")
if not api_key:
    print("Error: GROQ_API_KEY not found in environment or .env file.")
    print("Please add it to a .env file like this: GROQ_API_KEY=your_key_here")
    exit(1)

MODEL_NAME = "groq/meta-llama/llama-4-scout-17b-16e-instruct"  # The model you requested
# Fallback model in case the above isn't available yet: "groq/llama-3.2-90b-vision-preview"


def set_font(run, font_name, font_size):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    r = run._element
    r.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def generate_qa_and_theory(
    topic, num_questions=5, depth="brief", specific_questions=None
):
    print(f"Generating Q&A and Theory ({depth} depth, {num_questions} questions)...")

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
        text = response.choices[0].message.content  # pyright: ignore[reportAttributeAccessIssue]
        if not text:
            return {"theory": "", "qa": []}
        data = json.loads(text)
        return data
    except Exception as e:
        print(f"Error parsing Gemini JSON response: {e}")
        return {"theory": "", "qa": []}


def generate_conclusion(topic):
    print("Generating Conclusion...")
    prompt = f"Write a single, brief, professional conclusion paragraph for a practical experiment report about '{topic}'. Do NOT use any markdown formatting, bullet points, or multiple options. Provide only the plain text conclusion."
    response = litellm.completion(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
    )
    content = response.choices[0].message.content  # pyright: ignore[reportAttributeAccessIssue]
    return content.strip() if content else ""


def add_custom_heading(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    set_font(r, "Times New Roman", 12)
    return p


def generate_image_caption(image_path):
    print(f"Generating caption for {image_path}...")
    try:
        with open(image_path, "rb") as image_file:
            base64_image = base64.b64encode(image_file.read()).decode("utf-8")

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
        content = response.choices[0].message.content  # pyright: ignore[reportAttributeAccessIssue]
        return content.strip() if content else ""
    except Exception as e:
        print(f"Error generating caption: {e}")
        return "Image description"


def generate_test_cases(code_content):
    print("Generating Test Cases for code...")
    prompt = f"Analyze the following code and provide sample test cases and their expected output. Only provide the text that should go into the 'Sample Test Cases / Output' section of a document. Keep it concise. Do NOT use any markdown syntax (no asterisks **, no backticks ```, no bolding). Provide plain text only.\n\nCode:\n{code_content}"
    response = litellm.completion(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
    )
    content = response.choices[0].message.content  # pyright: ignore[reportAttributeAccessIssue]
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


def main():
    print("=== DocuGen: Dynamic Document Generator ===")

    # 1. Inputs
    subjects = [
        "Cloud Computing",
        "Data Analytics and Visualization",
        "Cryptography and System Security",
        "Software Engineering and Product Management",
        "Machine Learning",
        "Custom",
    ]

    print("\nSelect Subject:")
    for i, subj in enumerate(subjects, 1):
        print(f"{i}. {subj}")

    subj_choice = input("Enter choice (1-6): ")
    try:
        lab_type = subjects[int(subj_choice) - 1]
        if lab_type == "Custom":
            lab_type = input("Enter Custom Lab Type: ")
    except (ValueError, IndexError):
        lab_type = "Cloud Computing"  # Default
        print("Invalid choice. Defaulting to Cloud Computing.")

    exp_no_raw = input("Enter Experiment Number: ")
    try:
        exp_no = f"{int(exp_no_raw):02d}"
    except ValueError:
        exp_no = exp_no_raw
    exp_title = input("Enter Experiment Title/Topic: ")

    num_q_input = input("How many questions do you want generated? (default 5): ")
    try:
        num_questions = int(num_q_input)
    except ValueError:
        num_questions = 5

    depth_options = ["brief", "moderate", "in-depth", "comprehensive"]
    print("\nSelect detail depth:")
    for i, opt in enumerate(depth_options, 1):
        print(f"{i}. {opt}")
    depth_choice = input("Enter choice (1-4, default 1): ")
    try:
        depth = depth_options[int(depth_choice) - 1]
    except (ValueError, IndexError):
        depth = "brief"

    # 2. Setup Document
    template_path = "document_template.docx"
    if os.path.exists(template_path):
        doc = Document(template_path)
    else:
        doc = Document()

    # Standard styling
    style = doc.styles["Normal"]
    font = style.font  # pyright: ignore[reportAttributeAccessIssue]
    font.name = "Times New Roman"
    font.size = Pt(12)

    # Document Page Header
    header = doc.sections[0].header
    header_p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    header_p.text = f"{lab_type} Lab:- {exp_no}\nAim:- {exp_title}"
    for i, run in enumerate(header_p.runs):
        run.bold = True
        set_font(run, "Times New Roman", 12)
        if i < len(header_p.runs) - 1:
            run.add_break()

    # 3. Q&A and Theory
    has_specific_q = (
        input("Do you have specific questions to answer? (y/n): ").lower() == "y"
    )
    specific_questions = None
    if has_specific_q:
        specific_questions = input(
            "Enter your questions (comma separated or as a list): "
        )

    qa_data = generate_qa_and_theory(
        exp_title, num_questions, depth, specific_questions
    )

    if qa_data.get("theory"):
        add_custom_heading(doc, "Theory")
        p = doc.add_paragraph()
        r = p.add_run(qa_data["theory"])
        set_font(r, "Times New Roman", 12)

    add_custom_heading(doc, "Questions & Answers")
    for index, item in enumerate(qa_data.get("qa", []), 1):
        # Question
        p = doc.add_paragraph()
        r = p.add_run(f"Q{index}: {item['q']}")
        r.bold = True
        set_font(r, "Times New Roman", 12)
        # Answer
        p = doc.add_paragraph()
        r = p.add_run(item["a"])
        set_font(r, "Times New Roman", 12)

    # 4. Code / Images from directory
    subject_abbr = get_subject_abbreviation(lab_type)
    assets_dir = f"{subject_abbr}_{exp_no}"
    os.makedirs(assets_dir, exist_ok=True)
    input(
        f"\nA folder named '{assets_dir}' has been created.\nPlease place any code files or images in this folder, then press ENTER to continue..."
    )

    for filename in os.listdir(assets_dir):
        filepath = os.path.join(assets_dir, filename)
        if not os.path.isfile(filepath):
            continue

        ext = os.path.splitext(filename)[1].lower()
        if ext in [".png", ".jpg", ".jpeg"]:
            caption = generate_image_caption(filepath)
            doc.add_picture(filepath, width=Inches(6.0))
            p = doc.add_paragraph()
            from docx.enum.text import WD_ALIGN_PARAGRAPH

            p.alignment = WD_ALIGN_PARAGRAPH.CENTER  # pyright: ignore[reportAttributeAccessIssue, reportAssignmentType]
            r = p.add_run(f"Figure: {caption}")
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
            with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
                code_content = f.read()
            add_custom_heading(doc, f"Implementation Code: {filename}")
            p = doc.add_paragraph()
            r = p.add_run(code_content)
            set_font(r, "Consolas", 10)

            test_cases = generate_test_cases(code_content)
            if test_cases:
                add_custom_heading(doc, f"Sample Test Cases / Output ({filename})")
                p = doc.add_paragraph()
                r = p.add_run(test_cases)
                set_font(r, "Consolas", 10)

    # 5. Conclusion
    conclusion = generate_conclusion(exp_title)
    add_custom_heading(doc, "Conclusion")
    p = doc.add_paragraph()
    r = p.add_run(conclusion)
    set_font(r, "Times New Roman", 12)

    # Save
    out_name = f"OMARRAKHE_T22_94_EXP{exp_no}.docx"
    out_path = os.path.join(assets_dir, out_name)
    doc.save(out_path)
    print(f"Document saved successfully as '{out_path}'!")


if __name__ == "__main__":
    main()

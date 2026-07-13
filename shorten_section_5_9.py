from copy import deepcopy
from pathlib import Path

from docx import Document


SOURCE = Path(r"C:\Users\LOQ\Downloads\FND\Final_FND_Project_trimmed_6_8.docx")
OUTPUT = Path(r"C:\Users\LOQ\Downloads\FND\Final_FND_Project_trimmed_5_9_and_6_8.docx")

REPLACEMENT_PARAGRAPHS = [
    (
        "The Logistic Regression model achieved 95.74% accuracy on the held-out test set, "
        "showing strong performance for an academic prototype. However, this score reflects "
        "data similar to the training set and does not guarantee accurate judgement of every "
        "real-world input, which may be shorter, incomplete or context-dependent."
    ),
    (
        "Logistic Regression performed better than Support Vector Machine (94.10%) and Naive "
        "Bayes (91.20%). It was selected because it provides the best balance of accuracy, "
        "interpretability, speed and practical Django deployment with TF-IDF and joblib "
        "(Bishop, 2006; Pedregosa et al., 2011; Hosmer et al., 2013)."
    ),
    (
        "The uncertain category is necessary because evidence is not always clearly real or "
        "fake. Missing source context, mixed signals and low confidence require manual "
        "verification, supporting responsible and explainable use (High-Level Expert Group on "
        "Artificial Intelligence, 2019; Gunning & Aha, 2019). False positives may occur when "
        "legitimate writing is urgent, emotional or poorly referenced, while polished misleading "
        "content may produce false negatives. Therefore, the result is probabilistic rather than "
        "a statement of truth."
    ),
    (
        "Source-aware logic provides additional context without treating every trusted source as "
        "correct or every unknown source as fake (Shu et al., 2019; Zhang & Ghorbani, 2020). The "
        "risk matrix also detects phishing indicators such as urgency, suspicious URLs, payment, "
        "password and impersonation requests. Latest-news comparison supports verification, "
        "although API availability, paywalls, image gaps, regional coverage and rate limits remain "
        "constraints."
    ),
    (
        "All 57 automated tests passed, providing implementation evidence across the application. "
        "Overall, the project demonstrates a useful decision-support prototype that classifies "
        "content, explains risk and encourages verification. It should be treated as an aid to "
        "human judgement, not as an authority on truth."
    ),
]


def replace_text_preserving_first_run(paragraph, text):
    if paragraph.runs:
        first_run = paragraph.runs[0]
        first_run.text = text
        for run in list(paragraph.runs[1:]):
            run._element.getparent().remove(run._element)
    else:
        paragraph.add_run(text)


def remove_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)


doc = Document(SOURCE)
paragraphs = doc.paragraphs

start = next(i for i, p in enumerate(paragraphs) if p.text.strip() == "5.9 Extended Results Analysis")
end = next(i for i, p in enumerate(paragraphs[start + 1 :], start + 1) if p.text.strip() == "Chapter 6")

body = paragraphs[start + 1 : end]
if len(body) < len(REPLACEMENT_PARAGRAPHS):
    raise RuntimeError("Section 5.9 does not contain enough body paragraphs to preserve formatting.")

for paragraph, replacement in zip(body, REPLACEMENT_PARAGRAPHS):
    replace_text_preserving_first_run(paragraph, replacement)

for paragraph in body[len(REPLACEMENT_PARAGRAPHS) :]:
    remove_paragraph(paragraph)

doc.save(OUTPUT)
print(OUTPUT)

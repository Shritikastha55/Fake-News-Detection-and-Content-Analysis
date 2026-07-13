from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET
from copy import deepcopy
import shutil

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(r"C:\Users\LOQ\Downloads\FND\Fake_News_Detection")
SOURCE_DOC = ROOT / "Shritika_Shrestha_Project_Proposal_Improved.docx"
FINAL_DOC = ROOT / "Shritika_Shrestha_Project_Proposal_Final.docx"
FINAL_CHART = ROOT / "project_gantt_chart_final.png"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{%s}" % NS["w"]

REPLACEMENTS = {
    "This proposal outlines the development of a mode-aware fake news detection web application that analyses pasted text and classifies it as real, fake, or uncertain while also supporting product-update and scam or phishing analysis. The project is situated in the field of information technology because it combines natural language processing, machine learning, web application development, risk-aware user-interface design, and evaluation of content credibility workflows. The study proposes a practical Django-based system that integrates text preprocessing, classification, uncertainty thresholds, mode suggestion, cyber-risk indicators, and testing logs. The project aims to demonstrate that a credibility-support tool can be made more useful and ethically responsible by avoiding overconfident predictions, clearly signalling limitations, and guiding users toward manual verification when certainty is low.": "This proposal presents an information technology project titled Fake News Detection and Content Analysis. It proposes a novel, mode-aware web application that analyses pasted digital content and first identifies the most suitable testing context before producing a credibility-related result. The solution combines natural language preprocessing, TF-IDF feature extraction, logistic regression classification, rule-based mode suggestion, scam-signal analysis, and a Django web interface with transparent uncertainty messaging. The project addresses a clear IT problem: many simple fake news detectors reduce complex digital content to a single real-versus-fake decision, ignore adjacent deceptive content such as phishing messages or product updates, and provide little explanation when confidence is weak. The proposed system will be evaluated through held-out model metrics, threshold analysis, manual case review, and usability-focused interface checks to demonstrate both technical feasibility and practical value.",
    "1. To design and implement a mode-aware fake news detection system using text preprocessing, machine learning classification, and a Django web interface.": "1. To critically review peer-reviewed research on fake news detection, phishing detection, text preprocessing, and uncertainty-aware machine learning in order to identify a clear research gap.",
    "2. To incorporate confidence thresholds and an explicit uncertain band so the system reports low-certainty cases more responsibly.": "2. To design a novel, mode-aware content analysis solution that combines machine learning classification, content-type suggestion, and transparent uncertainty handling.",
    "3. To extend the project beyond traditional news classification by including product or brand update analysis and scam or phishing checks.": "3. To implement the proposed solution as a Django-based web application using Python, TF-IDF feature extraction, logistic regression, rule-based risk signals, and a SQLite logging component.",
    "4. To evaluate the proposed system through model metrics, interface testing, and manual review of real, fake, and uncertain examples.": "4. To develop and execute a preliminary evaluation plan using held-out metrics, manual case review, and interface-based usability checks across real, fake, uncertain, product-update, and phishing-style examples.",
    "This chapter critically reviews the research and technical foundations that inform the proposed system, including fake news detection, machine learning for text classification, preprocessing strategies, uncertainty-aware prediction, and phishing-style message analysis. The review identifies both strong existing methods and a practical gap in student-level systems that ignore content-type differences and ethical communication of uncertainty.": "This chapter critically evaluates the research and technical foundations that inform the proposed system, including fake news detection, text classification, preprocessing strategies, explainable uncertainty, and phishing-style message analysis. The review identifies strengths in current approaches, limitations in typical student-level implementations, and a research gap around context-aware credibility workflows that combine multiple deceptive-content scenarios in one practical system.",
    "This chapter explains how the proposed research will be conducted and how the final artefact will be evaluated. The methodology is designed to be technically feasible, academically defensible, and suitable for a student-developed information technology project.": "This chapter explains how the proposed research will be conducted, how the final artefact will be implemented, and how the solution will be evaluated. The methodology is designed to be technically feasible, academically defensible, and suitable for a student-developed information technology project.",
    "3.1 Proposed Approach": "3.1 Proposed Solution Design",
    "The project will begin with reviewing and cleaning the selected fake news datasets, followed by preprocessing and training a text classification model suitable for local deployment. The trained model will then be integrated into a Django web application that accepts pasted content, produces confidence-aware outputs, and records prediction logs for later review.": "The project will begin with reviewing and cleaning the selected fake-news and deceptive-text datasets, followed by preprocessing and training a baseline text classification model suitable for local deployment. The proposed machine learning pipeline uses token cleaning, text normalization, TF-IDF vectorization, and logistic regression so that predictive performance, implementation simplicity, and interpretability remain balanced. The trained model will then be integrated into a Django web application that accepts pasted content, produces confidence-aware outputs, and stores prediction logs for later review.",
    "A mode-aware workflow will be implemented so that users can analyse journalism-style content, product or brand updates, and scam or phishing messages separately. The methodology also includes threshold tuning, interface refinement, and manual evaluation of the system using known examples and realistic test cases to assess usefulness, clarity, and error patterns.": "A novel mode-aware workflow will be layered over this baseline classifier so that users can analyse journalism-style content, product or brand updates, and scam or phishing messages separately. Before full classification, the system will suggest the most suitable mode from the pasted text. Additional rule-based risk signals, threshold tuning, interface refinement, and manual case testing will be used to reduce overconfident outputs and improve interpretability.",
    "3.2 Expected Outcomes/Results and Limitations": "3.2 Expected Outcomes and Limitations",
    "3.3 Ethical Considerations, Tools, and Evaluation Plan": "3.3 Ethical Considerations and Preliminary Evaluation Plan",
    "Ethically, the project must minimise harm caused by incorrect or overconfident labelling. To address this, the system includes an uncertain category, transparent status messaging, and clear reminders that outputs are decision-support signals rather than proof of truth. The project also considers fairness and bias by recognising that training datasets may underrepresent some topics, communities, or communication styles. Because the work is situated in Aotearoa New Zealand, Treaty of Waitangi principles of partnership, participation, and protection are relevant when considering future expansion to culturally specific or community-sensitive data. Cultural safety and respectful communication are therefore important design values, especially if the tool is later adapted to analyse diverse public discourse.": "The project must minimise harm caused by incorrect or overconfident labelling. To address this, the system includes an uncertain category, transparent status messaging, and clear reminders that outputs are decision-support signals rather than proof of truth. Ethical and legal concerns include privacy, responsible use of publicly available datasets, bias in training data, and the risk that users may over-trust automated outputs. Because the work is situated in Aotearoa New Zealand, Treaty of Waitangi principles of partnership, participation, and protection are also relevant when considering future expansion to culturally specific or community-sensitive data.",
    "From a technical and evaluation perspective, the project uses Python, Django, machine learning model files, CSV datasets, HTML/CSS templates, and a SQLite database for recording test results. Evaluation will combine held-out test metrics, manual review of outputs, interface usability checks, and reflective analysis of false positives, false negatives, and uncertain cases. This mixed approach supports both feasibility and academic depth.": "The preliminary evaluation plan has four parts. First, the machine learning model will be assessed on a held-out test split using accuracy, precision, recall, F1-score, and confusion-matrix analysis. Second, threshold behaviour will be reviewed on a curated manual test set containing real news, fake news, product updates, and phishing-style messages. Third, the mode-suggestion component will be checked against manually labelled examples. Fourth, interface quality will be evaluated through scenario-based usability checks that examine clarity, transparency, and usefulness of uncertain results. Technically, the system will use Python, Django, TF-IDF vectorization, logistic regression, HTML/CSS, and a SQLite database for logging predictions.",
    "3.4 Tentative Timeline": "3.4 Tentative Timeline and Gantt Chart",
    "This proposal presents a focused and feasible information technology project that combines fake news detection, uncertainty-aware machine learning, risk-oriented analysis, and user-centred interface design. Rather than treating credibility analysis as a simple binary prediction task, the project recognises the need for mode selection, cautious interpretation, and transparent communication of limitations.": "This proposal presents a focused and feasible information technology project that combines fake news detection, uncertainty-aware machine learning, content-type guidance, cyber-risk analysis, and user-centred interface design. Rather than treating credibility analysis as a simple binary prediction task, the project recognises the need for mode selection, cautious interpretation, and transparent communication of limitations.",
}

REFERENCES = [
    "Ahmed, H., Traore, I., & Saad, S. (2017). Detection of online fake news using n-gram analysis and machine learning techniques. Lecture Notes in Computer Science, 10618, 127-138. https://doi.org/10.1007/978-3-319-69155-8_9",
    "Aljabri, N., & Qahmash, A. (2024). Detecting phishing websites and messages using machine learning techniques: A review. Information, 15(2), 1-21.",
    "Kaliyar, R. K., Goswami, A., & Narang, P. (2021). FakeBERT: Fake news detection in social media with a BERT-based deep learning approach. Multimedia Tools and Applications, 80, 11765-11788. https://doi.org/10.1007/s11042-020-10183-2",
    "Shu, K., Sliva, A., Wang, S., Tang, J., & Liu, H. (2017). Fake news detection on social media: A data mining perspective. ACM SIGKDD Explorations Newsletter, 19(1), 22-36. https://doi.org/10.1145/3137597.3137600",
    "Zhou, X., & Zafarani, R. (2020). A survey of fake news: Fundamental theories, detection methods, and opportunities. ACM Computing Surveys, 53(5), 1-40. https://doi.org/10.1145/3395046",
]

TIMELINE_ROWS = [
    ["Task", "Start Date", "End Date", "Duration", "Dependencies"],
    ["Topic confirmation and proposal refinement", "14 Apr 2026", "18 Apr 2026", "1 week", "Assessment brief review"],
    ["Critical literature review and research gap analysis", "19 Apr 2026", "02 May 2026", "2 weeks", "Topic refined"],
    ["Dataset preparation, preprocessing, and baseline modelling", "03 May 2026", "16 May 2026", "2 weeks", "Literature review complete"],
    ["Mode-aware workflow design and Django implementation", "17 May 2026", "30 May 2026", "2 weeks", "Baseline model prepared"],
    ["Testing, preliminary evaluation, and ethical review", "31 May 2026", "13 Jun 2026", "2 weeks", "Application features complete"],
    ["Final report writing and presentation preparation", "14 Jun 2026", "27 Jun 2026", "2 weeks", "Evaluation findings available"],
]


def paragraph_text(p):
    return "".join((n.text or "") for n in p.findall(".//w:t", NS)).strip()


def set_paragraph_text(p, text):
    nodes = p.findall(".//w:t", NS)
    if nodes:
        nodes[0].text = text
        for node in nodes[1:]:
            node.text = ""
    else:
        run = ET.SubElement(p, W + "r")
        node = ET.SubElement(run, W + "t")
        node.text = text


def set_cell_text(cell, text):
    paragraphs = cell.findall("./w:p", NS)
    if not paragraphs:
        paragraph = ET.SubElement(cell, W + "p")
        paragraphs = [paragraph]
    set_paragraph_text(paragraphs[0], text)
    for extra in paragraphs[1:]:
        cell.remove(extra)


def update_docx():
    shutil.copyfile(SOURCE_DOC, FINAL_DOC)
    with ZipFile(FINAL_DOC, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    root = ET.fromstring(files["word/document.xml"])
    body = root.find("w:body", NS)

    for paragraph in body.findall("w:p", NS):
        text = paragraph_text(paragraph)
        if text in REPLACEMENTS:
            set_paragraph_text(paragraph, REPLACEMENTS[text])

    children = list(body)
    ref_para = None
    ref_index = None
    for idx, child in enumerate(children):
        if child.tag == W + "p" and paragraph_text(child).startswith("Ahmed, H., Traore, I., & Saad, S. (2017)."):
            ref_para = child
            ref_index = idx
            break

    if ref_para is not None:
        set_paragraph_text(ref_para, REFERENCES[0])
        insert_at = ref_index + 1
        for ref in REFERENCES[1:]:
            new_paragraph = deepcopy(ref_para)
            set_paragraph_text(new_paragraph, ref)
            body.insert(insert_at, new_paragraph)
            insert_at += 1

    tables = [child for child in list(body) if child.tag == W + "tbl"]
    if len(tables) >= 3:
        table = tables[2]
        rows = table.findall(".//w:tr", NS)
        while len(rows) < len(TIMELINE_ROWS):
            table.append(deepcopy(rows[-1]))
            rows = table.findall(".//w:tr", NS)
        while len(rows) > len(TIMELINE_ROWS):
            table.remove(rows[-1])
            rows = table.findall(".//w:tr", NS)
        for row, values in zip(rows, TIMELINE_ROWS):
            cells = row.findall("./w:tc", NS)
            while len(cells) < len(values):
                row.append(deepcopy(cells[-1]))
                cells = row.findall("./w:tc", NS)
            for cell, value in zip(cells, values):
                set_cell_text(cell, value)

    files["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with ZipFile(FINAL_DOC, "w", compression=ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)


def load_font(path, size):
    try:
        return ImageFont.truetype(path, size)
    except Exception:
        return ImageFont.load_default()


def create_chart():
    image = Image.new("RGB", (1800, 980), "#f6f3ea")
    draw = ImageDraw.Draw(image)
    title_font = load_font("C:/Windows/Fonts/georgiab.ttf", 44)
    sub_font = load_font("C:/Windows/Fonts/arial.ttf", 24)
    header_font = load_font("C:/Windows/Fonts/arialbd.ttf", 22)
    body_font = load_font("C:/Windows/Fonts/arial.ttf", 20)

    draw.rounded_rectangle((40, 40, 1760, 940), radius=30, fill="white", outline="#e0d7c8", width=2)
    draw.text((90, 80), "Fake News Detection and Content Analysis", fill="#1f2937", font=title_font)
    draw.text((90, 140), "Project Gantt Chart", fill="#6b7280", font=sub_font)

    left, right, top = 90, 1700, 220
    row_h, name_w = 86, 560
    week_w = (right - left - name_w) / 11
    weeks = ["W1\n14-18 Apr", "W2\n19-25 Apr", "W3\n26 Apr-2 May", "W4\n3-9 May", "W5\n10-16 May", "W6\n17-23 May", "W7\n24-30 May", "W8\n31 May-6 Jun", "W9\n7-13 Jun", "W10\n14-20 Jun", "W11\n21-27 Jun"]
    tasks = [
        ("Topic confirmation and proposal refinement", 0, 1, "#d4a017"),
        ("Critical literature review and research gap analysis", 1, 3, "#1f6f8b"),
        ("Dataset preparation, preprocessing, and baseline modelling", 3, 5, "#2c7a7b"),
        ("Mode-aware workflow design and Django implementation", 5, 7, "#355c7d"),
        ("Testing, preliminary evaluation, and ethical review", 7, 9, "#c06c84"),
        ("Final report writing and presentation preparation", 9, 11, "#6c5b7b"),
    ]

    draw.rounded_rectangle((left, top, right, top + 56), radius=18, fill="#edf2f7")
    draw.text((left + 20, top + 15), "Task", fill="#374151", font=header_font)
    for idx, week in enumerate(weeks):
        x = left + name_w + idx * week_w
        draw.multiline_text((x + 12, top + 8), week, fill="#374151", font=body_font, spacing=2)

    for idx, (task, start, end, color) in enumerate(tasks):
        y = top + 70 + idx * row_h
        fill = "#fbfaf7" if idx % 2 == 0 else "#f7f5ef"
        draw.rounded_rectangle((left, y, right, y + 60), radius=16, fill=fill)
        draw.text((left + 16, y + 18), task, fill="#1f2937", font=body_font)
        for week_idx in range(11):
            x0 = left + name_w + week_idx * week_w
            draw.rectangle((x0, y, x0 + week_w, y + 60), outline="#e5e7eb", width=1)
        bx0 = left + name_w + start * week_w + 10
        bx1 = left + name_w + end * week_w - 10
        draw.rounded_rectangle((bx0, y + 10, bx1, y + 50), radius=14, fill=color)

    legend = [("Planning", "#d4a017"), ("Research", "#1f6f8b"), ("Modelling", "#2c7a7b"), ("Implementation", "#355c7d"), ("Evaluation", "#c06c84"), ("Reporting", "#6c5b7b")]
    for idx, (label, color) in enumerate(legend):
        lx = 100 + idx * 250
        draw.rounded_rectangle((lx, 840, lx + 36, 864), radius=8, fill=color)
        draw.text((lx + 48, 838), label, fill="#4b5563", font=body_font)

    draw.text((90, 905), "Timeline aligned to the proposal stages: proposal refinement, literature review, modelling, implementation, evaluation, and presentation.", fill="#6b7280", font=sub_font)
    image.save(FINAL_CHART)


if __name__ == "__main__":
    update_docx()
    create_chart()
    print(FINAL_DOC)
    print(FINAL_CHART)

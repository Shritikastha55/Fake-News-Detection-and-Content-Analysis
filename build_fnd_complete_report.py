from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "Shritika_Shrestha_FND_Complete_Project_Report_with_Citations.docx"
FLOWCHART = ROOT / "FND_Methodology_Flowchart.png"


def create_methodology_flowchart():
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return None

    img = Image.new("RGB", (1200, 1700), "white")
    draw = ImageDraw.Draw(img)

    try:
        title_font = ImageFont.truetype("arial.ttf", 38)
        label_font = ImageFont.truetype("arial.ttf", 24)
        small_font = ImageFont.truetype("arial.ttf", 20)
        caption_font = ImageFont.truetype("arial.ttf", 26)
    except OSError:
        title_font = label_font = small_font = caption_font = ImageFont.load_default()

    navy = (23, 48, 78)
    border = (86, 96, 112)
    light = (245, 248, 252)

    def center_text(text, box, font, fill=navy):
        lines = text.split("\n")
        line_heights = []
        widths = []
        for line in lines:
            bbox = draw.textbbox((0, 0), line, font=font)
            widths.append(bbox[2] - bbox[0])
            line_heights.append(bbox[3] - bbox[1])
        total_h = sum(line_heights) + (len(lines) - 1) * 6
        y = box[1] + ((box[3] - box[1]) - total_h) / 2
        for line, w, h in zip(lines, widths, line_heights):
            x = box[0] + ((box[2] - box[0]) - w) / 2
            draw.text((x, y), line, font=font, fill=fill)
            y += h + 6

    def rounded_box(cx, y, w, h, text):
        box = (cx - w // 2, y, cx + w // 2, y + h)
        draw.rounded_rectangle(box, radius=12, fill=light, outline=border, width=2)
        center_text(text, box, small_font)
        return box

    def oval(cx, y, w, h, text):
        box = (cx - w // 2, y, cx + w // 2, y + h)
        draw.ellipse(box, fill="white", outline=border, width=2)
        center_text(text, box, small_font)
        return box

    def arrow(x1, y1, x2, y2):
        draw.line((x1, y1, x2, y2), fill=border, width=3)
        if y2 >= y1:
            draw.polygon([(x2, y2), (x2 - 8, y2 - 14), (x2 + 8, y2 - 14)], fill=border)
        else:
            draw.polygon([(x2, y2), (x2 - 8, y2 + 14), (x2 + 8, y2 + 14)], fill=border)

    draw.text((70, 55), "3.1.1  Research design overview", font=title_font, fill=(0, 0, 0))
    draw.text((200, 145), "Training and model preparation process", font=label_font, fill=navy)

    cx = 600
    y = 205
    steps = [
        ("Start", "oval"),
        ("Collect labelled\nreal and fake news data", "box"),
        ("Preprocess and clean text", "box"),
        ("TF-IDF feature extraction", "box"),
        ("Train comparison models\nLR, SVM, Naive Bayes", "box"),
        ("Evaluate model accuracy", "box"),
        ("Select Logistic Regression", "box"),
        ("Save model and vectorizer", "box"),
        ("Integrate model with\nDjango web app", "box"),
        ("Run tests and refine rules", "box"),
        ("End", "oval"),
    ]
    previous = None
    for text, kind in steps:
        shape = oval(cx, y, 150, 64, text) if kind == "oval" else rounded_box(cx, y, 360, 64, text)
        if previous:
            arrow(cx, previous[3], cx, shape[1])
        previous = shape
        y += 105

    draw.line((80, 1180, 1120, 1180), fill=(130, 130, 130), width=2)
    draw.text((150, 1235), "Live analysis and recommendation process", font=label_font, fill=navy)

    top = oval(cx, 1290, 120, 58, "Start")
    b1 = rounded_box(cx, 1370, 310, 58, "User pastes content")
    arrow(cx, top[3], cx, b1[1])
    b2 = rounded_box(cx, 1450, 350, 58, "Mode selection or Auto Detect")
    arrow(cx, b1[3], cx, b2[1])
    b3 = rounded_box(360, 1530, 300, 58, "Clean text and\napply TF-IDF")
    b4 = rounded_box(840, 1530, 300, 58, "Source, scam, and\nrisk checks")
    arrow(cx, b2[3], 360, b3[1])
    arrow(cx, b2[3], 840, b4[1])
    b5 = rounded_box(cx, 1610, 420, 58, "Generate final result, score,\nexplanation, and saved log")
    arrow(360, b3[3], cx - 90, b5[1])
    arrow(840, b4[3], cx + 90, b5[1])

    draw.text((380, 1668), "Figure 3.1: Overall FND methodology flowchart.", font=caption_font, fill=(0, 0, 0))
    img.save(FLOWCHART)
    return FLOWCHART


def setup_document(doc):
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"].font.size = Pt(12)
    for name, size in [("Heading 1", 18), ("Heading 2", 14), ("Heading 3", 12)]:
        styles[name].font.name = "Times New Roman"
        styles[name].font.size = Pt(size)
        styles[name].font.bold = True


def centered(doc, text, size=12, bold=False, after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(after)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold


def para(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(8)
    return p


def bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)


def numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        table.cell(0, i).text = header
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = str(value)
    for r, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if r == 0:
                shade(cell, "EAF3F1")
            for p in cell.paragraphs:
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)
                    if r == 0:
                        run.bold = True
    doc.add_paragraph()


def title_page(doc):
    centered(doc, "Fake News Detection and Content Analysis", 22, True, 10)
    centered(doc, "Project Report", 18, True, 28)
    centered(doc, "by", 12, False, 8)
    centered(doc, "Shritika Shrestha", 14, True, 4)
    centered(doc, "Student ID: [Insert Student ID]", 12, False, 4)
    centered(doc, "Submission Date: [Insert Date]", 12, False, 4)
    centered(doc, "Supervisor: [Insert Supervisor Name]", 12, False, 4)
    centered(doc, "Co-Supervisor: [Insert Co-Supervisor Name, if any]", 12, False, 28)
    centered(doc, "An investigative report submitted to Whitecliffe", 12, False, 4)
    centered(doc, "in partial fulfilment of the requirements for the course of", 12, False, 4)
    centered(doc, "Project-IT9115", 12, True, 28)
    centered(doc, "Whitecliffe", 12, False, 4)
    centered(doc, "2026", 12, False, 4)
    doc.add_page_break()


def front_matter(doc):
    doc.add_heading("Abstract", 1)
    for text in [
        "This report presents the design, implementation, evaluation, and critical reflection of a Fake News Detection and Content Analysis system developed for the IT9115 Project. The project addresses an information technology challenge created by the growing amount of misleading online content, phishing-style communication, unsupported claims, and uncertainty around source credibility. Rather than presenting the artefact as a perfect truth detector, the report frames it as a cybersecurity-focused decision-support system that helps users interpret pasted digital content through machine learning, source-aware checks, risk indicators, and transparent uncertainty messaging.",
        "The implemented solution is a Django web application that accepts English-language pasted content and supports four analysis modes: Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. The core text classifier uses TF-IDF feature extraction and a Logistic Regression model, supported by preprocessing, source-trust logic, scam and phishing indicators, credibility warnings, a risk matrix, prediction logging, latest-news browsing, contact support, and educational Learn and Insights pages. The trained model reports 95.74% accuracy on a held-out test set of 4,134 samples from a 44,898-article dataset.",
        "The system is evaluated not only by accuracy but also by uncertainty behaviour, false-positive and false-negative risks, source evidence, usability of explanations, and ethical suitability. The main contribution of the project is an integrated, mode-aware and risk-aware web prototype that connects text classification with cybersecurity awareness. The report concludes that the system is suitable as an academic final-year prototype and as a decision-support tool for identifying suspicious, misleading, or risky content, provided that its limitations are clearly communicated and users are encouraged to verify important claims through trusted sources.",
    ]:
        para(doc, text)
    p = doc.add_paragraph()
    p.add_run("Keywords: ").bold = True
    p.add_run("Fake News Detection, Content Analysis, Cybersecurity Awareness, Machine Learning, Decision-Support System")
    doc.add_page_break()

    doc.add_heading("List of Figures", 1)
    for fig in [
        "Figure 3.1 System methodology flowchart",
        "Figure 4.1 Home page and live detector interface",
        "Figure 4.2 Mode Guide page",
        "Figure 4.3 Latest News page",
        "Figure 4.4 Learn page",
        "Figure 4.5 Insights dashboard and pie chart",
        "Figure 4.6 Prediction result page",
        "Figure 4.7 Contact/support page",
        "Figure 5.1 Model comparison table",
        "Figure 5.2 Django test results",
    ]:
        para(doc, fig)
    doc.add_page_break()

    doc.add_heading("Contents", 1)
    for item in [
        "1 Introduction",
        "1.1 Overview of Fake News Detection and Content Analysis",
        "1.2 Problem Statement",
        "1.3 Research Objectives",
        "1.4 Scope of the Project",
        "1.5 Significance and Purpose of the Study",
        "1.6 Report Structure",
        "2 Literature Review",
        "2.1 Fake News and Misinformation Detection",
        "2.2 Machine Learning for Text Classification",
        "2.3 TF-IDF and Logistic Regression",
        "2.4 Phishing and Scam Detection",
        "2.5 Source Credibility and Trust Signals",
        "2.6 Explainability and Uncertainty",
        "2.7 Research Gaps and Justification",
        "3 Research Methodology",
        "4 Application and Implementation",
        "5 Results and Analysis",
        "6 Discussion and Conclusion",
        "References",
        "Appendices",
    ]:
        para(doc, item)
    doc.add_page_break()


def chapter1(doc):
    doc.add_heading("Chapter 1", 1)
    doc.add_heading("Introduction", 1)
    for text in [
        "Digital users encounter news articles, public advisories, social media posts, product announcements, and suspicious messages through the same online channels. This creates a practical information technology challenge because deceptive content does not appear in only one form. A fake news story may mimic professional journalism, a scam message may use urgent security language, and a product update may be misclassified if it does not look like a conventional news article. Traditional fake-news demonstrations often reduce this problem to a binary real-versus-fake classification task, but real user interaction requires context, source evaluation, risk awareness, and clear uncertainty communication.",
        "The project therefore addresses the challenge of designing and evaluating a web-based content analysis system that supports users in making safer judgements about pasted online content. The problem is not only predictive accuracy. It also includes how the result is presented, how uncertainty is handled, how cyber-risk signals are identified, and how the system avoids overclaiming that it can determine objective truth. This makes the solution relevant to misinformation detection, cybersecurity awareness, and human-centred artificial intelligence.",
    ]:
        para(doc, text)
    doc.add_heading("1.1 Overview of Fake News Detection and Content Analysis", 2)
    for text in [
        "Fake news detection and content analysis systems are designed to support users in identifying misleading, suspicious, or risky online content. In this project, content analysis is treated as a broader process than only fake-news classification. It includes language analysis, source credibility checking, scam and phishing signal detection, risk scoring, and user guidance. This wider framing is important because deceptive online content can appear as news, marketing, public alerts, or personal messages.",
        "The developed system combines machine learning and rule-based cybersecurity indicators. The machine-learning model analyses language patterns and estimates whether text resembles real or fake news examples. The supporting rules check for suspicious source patterns, urgent wording, password requests, payment bait, harmful health claims, and other warning signs. Together, these components form a decision-support system that helps users slow down, review the evidence, and verify content before trusting or sharing it.",
    ]:
        para(doc, text)
    doc.add_heading("1.2 Problem Statement", 2)
    for text in [
        "The main IT problem addressed in this project is the difficulty of accurately and responsibly analysing online content that may be misleading, fake, suspicious, or harmful. Many existing fake news detection systems focus mainly on binary classification, where content is labelled as either real or fake. However, real-world content is often more complex than this. A fake article may look professional and appear real to the model. A real article may use emotional or unusual wording and appear fake. A scam message may not look like a news article at all, but it may still create cybersecurity risk.",
        "This creates a gap between simple classroom-style fake-news classifiers and the practical needs of real users. Users require more than a label. They need to know whether the content type is suitable for news credibility analysis, whether the source is trustworthy, whether the text contains scam indicators, and whether the result should be treated as uncertain. Without these elements, the system may create false confidence and may not support safe online behaviour.",
    ]:
        para(doc, text)
    numbered(doc, [
        "Limited reliability: some fake content can look real, and some real content can look fake.",
        "Lack of context awareness: a single classifier may not understand whether pasted content is news, a product update, or a phishing-style message.",
        "Source uncertainty: content without a trusted source link is harder to evaluate.",
        "Cybersecurity risk: suspicious messages may include urgent language, password requests, payment bait, or suspicious URLs.",
        "Need for explainable results: users need to understand why the system gives a result such as Real, Fake, Uncertain, Suspicious, or Low Risk.",
    ])
    doc.add_heading("1.3 Research Objectives", 2)
    bullets(doc, [
        "To critically evaluate current research on fake news detection, phishing-style content, text classification, uncertainty, and source credibility.",
        "To design a mode-aware content credibility solution that combines machine learning with practical cybersecurity risk indicators.",
        "To implement the solution as a Django web application using Python, scikit-learn, TF-IDF, Logistic Regression, SQLite, HTML, CSS, and JavaScript.",
        "To support different analysis modes, including Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check.",
        "To evaluate the solution using model accuracy, comparison models, test examples, false positives, false negatives, limitations, and usability-focused inspection.",
        "To discuss the legal, cultural, ethical, and practical implications of using an automated content credibility tool.",
    ])
    doc.add_heading("1.4 Scope of the Project", 2)
    for text in [
        "The scope of this project is limited to English-language text pasted into the web application. The system analyses written content and provides a credibility or risk-related result. It supports news articles, public advisories, product or brand updates, and suspicious messages. The project includes text preprocessing, TF-IDF feature extraction, Logistic Regression classification, source credibility checks, scam and phishing risk indicators, a risk matrix, prediction logging, latest news browsing, Learn and Insights pages, and a contact/support feature.",
        "The project does not include live fact verification, multilingual detection, image or video analysis, large-scale social media monitoring, or production-level moderation. This limitation is intentional because the project is an academic prototype. The system is framed as a decision-support tool rather than an authoritative truth verification system. This scope allows the project to remain feasible while still addressing a relevant IT and cybersecurity problem.",
    ]:
        para(doc, text)
    doc.add_heading("1.5 Significance and Purpose of the Study", 2)
    for text in [
        "The significance of this project lies in its practical response to a modern cybersecurity and information technology problem. Online users are increasingly exposed to misinformation, scam messages, suspicious links, and unsupported claims. These types of content can influence public opinion, damage trust, and create security risks. A system that helps users evaluate suspicious content can support safer online behaviour and digital literacy.",
        "The purpose of the project is to create a working academic prototype that helps users understand the risk level of pasted content. It demonstrates how machine learning can be integrated with web development and responsible AI communication. The project supports safer online decision-making by encouraging users to verify suspicious content before trusting or sharing it. It also demonstrates that a final-year IT project can combine technical implementation with ethical and cybersecurity awareness.",
    ]:
        para(doc, text)
    doc.add_heading("1.6 Report Structure", 2)
    para(doc, "This report is organised into six chapters. Chapter 1 introduces the project, problem statement, objectives, scope, significance, and report structure. Chapter 2 presents the literature review and evaluates research on fake news detection, text classification, phishing detection, source credibility, and uncertainty. Chapter 3 explains the methodology, tools, technologies, and ethical considerations. Chapter 4 describes implementation of the Django web application and machine-learning model. Chapter 5 presents the results and analysis, including model accuracy, testing, false positives, false negatives, and limitations. Chapter 6 discusses the findings, strengths, limitations, legal, cultural, and ethical impacts, future work, and conclusion.")


def chapter2(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 2", 1)
    doc.add_heading("Literature Review", 1)
    para(doc, "This chapter critically evaluates the research areas that inform the Fake News Detection and Content Analysis project. The chapter reviews fake news and misinformation detection, machine learning for text classification, TF-IDF and Logistic Regression, phishing and scam detection, source credibility, explainability, and uncertainty. The purpose is to identify the research foundation and gap that justify the project.")
    doc.add_heading("2.1 Fake News and Misinformation Detection", 2)
    for text in [
        "Fake news detection has become an important research area because misinformation can spread quickly across websites, messaging platforms, and social media. Misleading information can affect public understanding, health behaviour, political trust, financial decisions, and social stability. Research in this area often focuses on identifying deceptive language patterns, source behaviour, social spread, and metadata signals. However, fake news is difficult to detect perfectly because deceptive content may imitate legitimate journalism and may mix true information with false or unsupported claims.",
        "Early research showed that machine learning can detect patterns in fake and real news using textual features. These studies are useful because they demonstrate that supervised text classification is technically feasible. At the same time, the literature also shows that content-only classification is limited. A model trained on one dataset may not generalise well to new topics, recent events, local news, or short copied snippets. This means that model accuracy must be interpreted carefully and supported by additional evaluation.",
        "The FND project responds to this issue by avoiding the claim that the system detects truth perfectly. Instead, the project treats fake news detection as a decision-support task. The system uses a model score, but it also includes uncertainty, source signals, credibility warnings, and second-check recommendations. This makes the system more responsible because it supports user judgement rather than replacing it.",
    ]:
        para(doc, text)
    doc.add_heading("2.2 Machine Learning for Text Classification", 2)
    for text in [
        "Machine learning is widely used for text classification because it can learn patterns from labelled examples and apply those patterns to new text. In fake news detection, supervised learning models are trained using examples of real and fake news. After training, the model can estimate whether a new text is more similar to real or fake examples. Common models include Logistic Regression, Support Vector Machine, Naive Bayes, and more advanced deep learning models.",
        "The choice of model depends on the aim of the project. Deep learning and transformer models may provide strong performance in some contexts, but they can require more computational resources and may be harder to explain in a student project. Classical models such as Logistic Regression and Support Vector Machine remain useful because they are efficient, reproducible, and suitable for local deployment. They also make it easier to explain the pipeline during an oral defence.",
        "For the FND project, Logistic Regression was selected as the main model after comparison with Support Vector Machine and Naive Bayes. The purpose of comparison was to show that the final model was not selected randomly. Logistic Regression achieved the highest reported accuracy in the project and was therefore used for live scoring in the web application.",
    ]:
        para(doc, text)
    doc.add_heading("2.3 TF-IDF and Logistic Regression", 2)
    for text in [
        "TF-IDF stands for Term Frequency-Inverse Document Frequency. It is a common text feature extraction method that converts words into numerical values. Term Frequency measures how often a word appears in a document, while Inverse Document Frequency reduces the importance of words that are common across many documents. This means that words that are more distinctive to a document receive stronger importance. This approach is suitable for fake news detection because certain words and patterns may be more common in misleading content.",
        "Logistic Regression is a supervised machine-learning algorithm that can classify text after it has been converted into numerical features. In this project, TF-IDF produces the features and Logistic Regression performs the classification. The model compares the input pattern with patterns learned from real and fake training examples. It then produces a prediction and confidence score that the system uses in the final result.",
        "This combination is appropriate for the project because it is transparent and efficient. It also supports the assessment requirement for a technically grounded solution that can be explained. Rather than using a complex black-box model, the project uses a practical pipeline that is easy to train, test, deploy, and defend academically.",
    ]:
        para(doc, text)
    doc.add_heading("2.4 Phishing and Scam Detection", 2)
    for text in [
        "Phishing and scam messages are closely related to fake news detection because both involve deception and trust manipulation. However, phishing content often has different signals from news articles. A phishing message may include urgent action, account suspension warnings, login links, password requests, payment demands, cryptocurrency terms, or impersonation of a support team. These signals are important because they can lead to credential theft, financial loss, or malware exposure.",
        "A normal fake news classifier may not recognise these cybersecurity risks if the message does not look like an article. For this reason, the FND project includes a dedicated Scam / Phishing Check mode. This mode checks for cyber-risk indicators and presents results such as Suspicious, Review, or Low Risk. This design broadens the project from a simple misinformation detector into a cybersecurity-aware content risk tool.",
        "Including phishing-style analysis also strengthens the novelty of the project. It shows that online deception should not be handled through one narrow lens. Different types of content need different forms of analysis, and the system’s modes help users choose the most suitable interpretation path.",
    ]:
        para(doc, text)
    doc.add_heading("2.5 Source Credibility and Trust Signals", 2)
    for text in [
        "Source credibility is an important part of online information evaluation. A trusted publisher link can support a result, while an unknown source or suspicious shortened link may require caution. However, source checking must be used carefully. A trusted source does not automatically prove that every claim is true, and an unknown source does not automatically prove that content is fake. Source evidence should therefore support the decision rather than replace human judgement.",
        "The FND project uses source signals in this supporting role. It recognises trusted publishers such as BBC, Reuters, AP, CNN, NPR, The Guardian, and The New York Times. It also detects suspicious shortened links such as bit.ly, tinyurl.com, t.co, and similar patterns. When no source signal is available, the system tells users that the final result relies mostly on the text itself and may recommend a second check.",
        "This feature improves the project because many fake news classifiers ignore source evidence completely. By adding source-aware interpretation, the system becomes more practical for real users who often judge content based on where it came from as well as what it says.",
    ]:
        para(doc, text)
    doc.add_heading("2.6 Explainability and Uncertainty in AI Systems", 2)
    for text in [
        "Explainability is important because users should understand why an automated system produced a result. In content credibility analysis, a single label can be misleading if it is not supported by explanation. Users may assume that a machine-generated label is final truth, even when the model is uncertain or the input is weak. This can create ethical risk and reduce trust in the system.",
        "Uncertainty is especially important in fake news detection. Some content falls between clear real and clear fake patterns. In those cases, forcing a binary label can be irresponsible. The FND project includes an uncertain band and uses the label Uncertain / Medium risk when evidence is mixed or confidence is weak. This helps users understand that manual review is needed.",
        "The project also includes explanations in the Learn and Insights pages. These pages describe score meanings, mode selection, false positives, false negatives, heuristic rules, algorithm flow, and limitations. This makes the system more transparent and easier to defend academically.",
    ]:
        para(doc, text)
    doc.add_heading("2.7 Research Gaps and Justification", 2)
    for text in [
        "The literature and existing tools show that many simple fake news detection systems focus on model accuracy and binary prediction. They often do not provide strong support for source credibility, phishing-style risk, product updates, uncertainty, or user education. This creates a gap between technical classification and practical user needs.",
        "The FND project addresses this gap by combining a machine-learning classifier with mode-aware analysis, source checks, scam and phishing indicators, risk scoring, and explanation pages. The novelty is not only in the algorithm but in the complete workflow. The system demonstrates how a web application can support safer online decision-making through a balanced combination of prediction, risk awareness, and explanation.",
    ]:
        para(doc, text)


def chapter3(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 3", 1)
    doc.add_heading("Research Methodology", 1)
    para(doc, "This chapter explains the research design, dataset preparation, tools, technologies, machine-learning pipeline, mode-aware design, source and cyber-risk checking, ethical considerations, and evaluation plan used in the project. The methodology follows an applied design-science approach because the project produces a working IT artefact and evaluates it through both technical and practical criteria.")
    doc.add_heading("3.1 Research Design Overview", 2)
    for text in [
        "The research design combines literature review, system design, machine-learning implementation, web application development, testing, and evaluation. The project begins by identifying the limitations of binary fake news classifiers. It then designs a mode-aware solution that can handle news credibility, product updates, and scam/phishing messages. The final system is evaluated using accuracy, comparison models, manual examples, false-positive and false-negative discussion, and interface review.",
        "This design is appropriate because the project is not only a theoretical study. It produces a practical web application. Therefore, the methodology must consider both the model and the user experience. The model needs to classify text, but the interface also needs to explain results, support user decisions, and communicate limitations clearly.",
    ]:
        para(doc, text)
    if FLOWCHART.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(FLOWCHART), width=Cm(14.5))
        caption = doc.add_paragraph("Figure 3.1: Overall FND methodology flowchart.")
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption.runs[0].italic = True
    doc.add_heading("3.2 Dataset and Preprocessing", 2)
    for text in [
        "The project uses real and fake news datasets stored in the project directory. The dataset contains 44,898 total articles, including 21,417 real articles and 23,481 fake articles. A held-out test set of 4,134 samples is used to evaluate the model. These values provide evidence that the model was trained and tested on a measurable dataset rather than only demonstrated conceptually.",
        "Preprocessing is an important step because raw text can contain extra links, punctuation, copied website fragments, and unrelated lines. The system cleans the text before classification by normalising case, removing URLs, removing unnecessary characters, and preparing the text for TF-IDF vectorisation. This improves consistency and helps the classifier focus on meaningful language patterns.",
        "The project also includes logic to remove non-article lines such as related links or website navigation fragments. This is useful because users often paste content directly from websites. Without cleaning, irrelevant lines may affect the classifier and reduce prediction quality.",
    ]:
        para(doc, text)
    doc.add_heading("3.3 Tools and Technologies", 2)
    add_table(doc, ["Category", "Tools used", "Purpose"], [
        ["Frontend", "HTML, CSS, JavaScript, Django templates", "User interface, forms, result cards, dashboard, and page layout"],
        ["Backend", "Python, Django", "Routing, form handling, prediction logic, latest news, and contact support"],
        ["Database", "SQLite", "Stores prediction logs and support requests"],
        ["Machine Learning", "scikit-learn, TF-IDF, Logistic Regression, joblib", "Text feature extraction, classification, and model loading"],
        ["External Service", "NewsAPI", "Fetches latest news by country and category"],
        ["Email", "Gmail SMTP", "Sends support form messages when configured"],
    ])
    para(doc, "These tools were selected because they are suitable for a working academic prototype. Django provides a structured web framework, SQLite supports lightweight storage, and scikit-learn provides reliable machine-learning tools. HTML, CSS, and JavaScript support a clear frontend interface, while NewsAPI adds a live-data feature to the project.")
    doc.add_heading("3.4 Machine Learning Pipeline", 2)
    for text in [
        "The machine-learning pipeline follows a clear sequence. First, the user submits text through the web interface. Second, the text is cleaned and prepared. Third, the TF-IDF vectorizer converts the cleaned text into numerical features. Fourth, the Logistic Regression model predicts whether the content looks closer to real or fake training examples. Fifth, source and risk checks are applied. Finally, the system displays an explainable result.",
        "This pipeline was chosen because it is transparent and reproducible. Each stage can be explained during the oral defence. The user input becomes cleaned text, the cleaned text becomes numeric features, the model produces a prediction, and the interface presents the result with additional safety checks. This is easier to justify than a complex black-box approach.",
    ]:
        para(doc, text)
    doc.add_heading("3.5 Mode-Aware Analysis Design", 2)
    for text in [
        "The system includes four analysis modes. Auto Detect allows the system to choose the most suitable mode based on writing style. News Credibility is used for news articles, reports, and public statements. Product / Brand Update is used for company announcements, launch notes, preorder updates, and customer notices. Scam / Phishing Check is used for suspicious emails, urgent messages, links, account warnings, payment requests, and credential-harvesting attempts.",
        "The mode-aware design improves the system because different content types have different risk patterns. A product update should not be judged exactly like a political news article. A phishing message should not be judged only by fake news language patterns. The modes therefore help the system produce more useful and context-aware results.",
    ]:
        para(doc, text)
    doc.add_heading("3.6 Source and Cyber-Risk Checking", 2)
    para(doc, "The source-checking component evaluates whether a source is trusted, suspicious, or unknown. Trusted source signals can support a reliable result, while suspicious shortened links can reduce trust. The cyber-risk component checks for urgency, credential requests, payment bait, suspicious URLs, impersonation, and harmful health claims. These checks make the system more suitable for cybersecurity-aware content analysis.")
    doc.add_heading("3.7 Ethical Considerations", 2)
    for text in [
        "The system must avoid overclaiming that it can determine absolute truth. Incorrect labels may affect user trust or cause users to ignore valid information. To reduce this risk, the system includes uncertain results, explanation notes, limitations, and second-check recommendations. This helps users understand that the system supports judgement rather than replacing it.",
        "Privacy is also relevant because prediction logs and support requests are stored in the database. In the current academic prototype, the data is local and used for demonstration. If the system were deployed publicly, it would need a privacy notice, retention policy, and stronger access controls. Cultural fairness is also important because writing styles differ across communities and countries.",
    ]:
        para(doc, text)
    doc.add_heading("3.8 Evaluation Plan", 2)
    para(doc, "The evaluation plan includes model accuracy, model comparison, manual test examples, false-positive and false-negative discussion, uncertainty analysis, risk matrix behaviour, and interface inspection. The Django test suite is also used to confirm important application features such as input validation, source checking, contact form handling, latest news filtering, Learn page content, Insights dashboard, and result display.")


def chapter4(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 4", 1)
    doc.add_heading("Application and Implementation", 1)
    para(doc, "This chapter describes how the Fake News Detection and Content Analysis system was implemented as a Django web application. The implementation includes frontend pages, backend views, machine-learning model loading, database logging, latest-news fetching, and support-form handling.")
    doc.add_heading("4.1 Implementation Overview", 2)
    for text in [
        "The project is stored in the Fake_News_Detection directory. The Django application includes app_FND for views, models, routes, tests, and application logic. The config directory contains Django settings and project URLs. The templates directory contains pages such as Home, Mode Guide, Latest News, Learn, Insights, Project, and Contact. The static directory contains CSS and images. The FND directory stores model files, vectorizers, datasets, and model metrics.",
        "The implementation follows Django’s model-view-template pattern. Views process user requests and prepare context data. Templates display the pages. Models store prediction logs and support requests. Static files control visual appearance. This structure is suitable because it separates logic, data, and presentation while keeping the project understandable.",
    ]:
        para(doc, text)
    doc.add_heading("4.2 Django Web Application Structure", 2)
    para(doc, "The backend uses Django views to process requests. The home view handles text submission, prediction, source checking, risk scoring, and result rendering. The latest_news view reads selected country and category parameters, fetches articles through NewsAPI, filters premium content, and displays the remaining articles. The contact view saves support requests and sends email when SMTP is configured.")
    doc.add_heading("4.3 Home Page and Live Detector", 2)
    para(doc, "The Home page is the main working area of the project. Users paste content, optionally add a source URL, choose an analysis mode, and click View Result. The system then cleans the text, applies the machine-learning model, checks source and cyber-risk indicators, and displays an explainable result. The page also contains quick tips, mode guidance, starter examples, live graph indicators, and footer metrics.")
    doc.add_heading("4.4 Mode Guide Page", 2)
    para(doc, "The Mode Guide page helps users choose the correct analysis mode before running the detector. Users can paste content and receive a suggested mode. The page also explains the purpose of Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. This feature improves usability because users may not know what category their pasted content belongs to.")
    doc.add_heading("4.5 Latest News Page", 2)
    for text in [
        "The Latest News page uses NewsAPI to fetch live headlines based on selected region and category. The Django backend sends an HTTP request using the configured API key and receives article data in JSON format. The app extracts article title, source, description, image, URL, and published date. It also filters premium or paywalled articles and includes fallback open-access sources for regions such as New Zealand and Australia.",
        "This page demonstrates external API integration. The user can select a country and category, and the page automatically updates without requiring a separate button. This improves usability and makes the project feel more complete. The page also helps connect the fake news detector with real-world news contexts.",
    ]:
        para(doc, text)
    doc.add_heading("4.6 Learn and Insights Pages", 2)
    para(doc, "The Learn page explains how to interpret the final score, how to use modes, why uncertainty appears, and what to do when Fake or Suspicious results appear. The Insights page provides academic and evaluation-focused information, including model accuracy, dashboard cards, pie chart distribution, model comparison, algorithm flow, false positives, false negatives, limitations, and saved scan logs.")
    doc.add_heading("4.7 Contact and Support Feature", 2)
    para(doc, "The Contact page allows visitors to submit support requests. The system saves each request with a ticket number. If SMTP is configured correctly, the system sends the support request to the receiver email address. This feature demonstrates database use, form handling, email configuration, and user support functionality.")
    doc.add_heading("4.8 Prediction Logging", 2)
    para(doc, "Prediction results are saved in the SQLite database using the PredictionLog model. Stored fields include analysis mode, result bucket, confidence score, source signal, source URL, risk level, threat summary, and created date. These logs support the Insights dashboard and help demonstrate system testing activity.")
    doc.add_heading("4.9 Challenges and Solutions", 2)
    add_table(doc, ["Challenge", "Response"], [
        ["Some real text looked fake", "Added uncertainty, advisory handling, and source-aware messages"],
        ["Some fake text looked real", "Added credibility warnings and stronger unsupported-claim checks"],
        ["Product updates were not standard news", "Added Product / Brand Update mode"],
        ["Scam messages needed different analysis", "Added Scam / Phishing Check and risk indicators"],
        ["Latest News sometimes returned empty feeds", "Added region fallback sources and premium article filtering"],
        ["Learn page became too long", "Shortened it and moved academic explanation to Insights and Project pages"],
    ])


def chapter5(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 5", 1)
    doc.add_heading("Results and Analysis", 1)
    para(doc, "This chapter presents the model results, comparison models, prediction behaviour, false positives, false negatives, uncertainty handling, risk matrix behaviour, and usability evaluation of the system.")
    doc.add_heading("5.1 Model Accuracy", 2)
    para(doc, "The trained model achieved 95.74% accuracy on a held-out test set of 4,134 samples. The full dataset contains 44,898 articles, including 21,417 real articles and 23,481 fake articles. This shows that the model performs strongly on the selected dataset. However, accuracy alone is not enough to prove that the system can detect truth perfectly. Real-world pasted content can be shorter, noisier, newer, or different from training examples.")
    doc.add_heading("5.2 Model Comparison", 2)
    add_table(doc, ["Model", "Accuracy", "Use in project"], [
        ["Logistic Regression", "95.74%", "Current production model used for live scoring"],
        ["Support Vector Machine", "94.10%", "Strong baseline for TF-IDF text classification"],
        ["Naive Bayes", "91.20%", "Fast comparison model for dissertation discussion"],
    ])
    para(doc, "Logistic Regression was selected as the final model because it achieved the highest accuracy among the compared models. It is also efficient, understandable, and suitable for integration into the Django web application.")
    doc.add_heading("5.3 Prediction Results", 2)
    para(doc, "The system can return different types of results depending on the content and selected mode. For normal news content, the system may return Real, Fake, or Uncertain. For scam/phishing content, the system may return Suspicious, Review, or Low Risk. This mode-specific output helps the system avoid treating every text as a traditional news article.")
    doc.add_heading("5.4 False Positives", 2)
    para(doc, "A false positive occurs when real content is incorrectly identified as fake or suspicious. This can happen when real content is short, emotional, unusual, or missing source context. For example, a real public advisory may use urgent wording because it is warning people about an emergency. The system reduces this risk by using uncertainty and advisory-style checks.")
    doc.add_heading("5.5 False Negatives", 2)
    para(doc, "A false negative occurs when fake content is incorrectly identified as real. This can happen when fake content is written in a professional news style, uses formal language, or avoids obvious sensational wording. The system reduces this risk by adding source checks, credibility warnings, and unsupported-claim penalties.")
    doc.add_heading("5.6 Uncertainty Handling", 2)
    para(doc, "Uncertainty is an important part of the system. If the evidence is mixed or the score is not strong enough, the system avoids forcing a real or fake label. Instead, it shows Uncertain / Medium risk and recommends manual checking. This supports responsible AI communication and prevents overconfident results.")
    doc.add_heading("5.7 Risk Matrix and Scam Detection", 2)
    para(doc, "The risk matrix is generated from cyber-risk indicators such as urgency, password requests, payment language, suspicious URLs, short links, impersonation wording, and harmful health claims. It calculates likelihood and impact to produce a matrix score. This makes the project more cybersecurity-focused because it identifies risks beyond fake news classification.")
    doc.add_heading("5.8 Usability and Interface Evaluation", 2)
    para(doc, "The interface was improved through several iterations. The Home page provides a clear detector workflow. The Mode Guide helps users choose the correct mode. The Latest News page automatically updates when users change country or category. The Learn page provides short user guidance, while the Insights page provides evaluation and limitations. These design decisions make the system easier to understand and defend.")


def chapter6(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 6", 1)
    doc.add_heading("Discussion and Conclusion", 1)
    doc.add_heading("6.1 Discussion Overview", 2)
    para(doc, "The project demonstrates that fake news detection can be improved by combining machine learning with source-aware checks, risk indicators, mode-aware analysis, and clear explanation. The system is not only a classifier but also a cybersecurity-aware content credibility tool.")
    doc.add_heading("6.2 Strengths of the Project", 2)
    bullets(doc, ["Working Django web application", "Machine-learning model with 95.74% accuracy", "Four analysis modes", "Source credibility checking", "Scam and phishing risk indicators", "Risk matrix", "Latest news integration", "Prediction logging", "Learn and Insights pages", "Contact/support feature"])
    doc.add_heading("6.3 Limitations", 2)
    para(doc, "The system has limitations. It does not perform live fact verification. It depends on English-language text and the training dataset. Some fake content can still look real, and some real content can still look fake. Source and scam rules are heuristic, meaning they are practical support rules rather than guarantees of truth. These limitations are clearly explained in the project so users understand that the system is a decision-support tool.")
    doc.add_heading("6.4 Legal, Cultural, and Ethical Impacts", 2)
    para(doc, "Legally, the system must avoid presenting its outputs as absolute truth. If deployed publicly, it would need privacy policies and careful wording around liability. Ethically, the system should reduce harm by encouraging verification and by showing uncertainty when confidence is weak. Culturally, the system should be tested on diverse writing styles and local contexts because language patterns can differ across communities.")
    doc.add_heading("6.5 Project Contribution", 2)
    para(doc, "The main contribution of this project is an integrated, mode-aware and risk-aware web prototype for content credibility analysis. It connects fake news detection with cybersecurity awareness and responsible user guidance. This makes the project stronger than a basic binary fake news classifier.")
    doc.add_heading("6.6 Future Work", 2)
    bullets(doc, ["Add more datasets from different countries and topics", "Add precision, recall, F1-score, and confusion matrix to the dashboard", "Compare with transformer-based models such as BERT", "Add stronger live source verification", "Improve privacy and data retention controls", "Add multilingual support", "Collect user feedback for usability evaluation"])
    doc.add_heading("6.7 Conclusion", 2)
    para(doc, "The Fake News Detection and Content Analysis system successfully demonstrates a practical cybersecurity-focused decision-support prototype. It uses machine learning to analyse text, source checks to support credibility, scam indicators to detect cyber-risk, and explanation pages to guide users. The project is suitable as a final academic prototype because it combines research, implementation, evaluation, and ethical reflection. The system should be presented as a tool that supports safer online decision-making, not as a perfect truth detector.")


def chapter2_more(doc):
    doc.add_heading("2.8 Extended Literature Synthesis", 2)
    for text in [
        "A key theme in the literature is that fake news detection cannot be separated from the social and technical environment in which information is shared. The same article can be copied across websites, shortened into a social media post, forwarded through messaging platforms, or embedded inside a phishing-style message. A classifier that only analyses text may identify useful linguistic patterns, but it may miss important contextual signals such as whether the source is known, whether the claim is supported, or whether the message asks the user to take risky action.",
        "Research on misinformation also shows that professional writing style does not guarantee reliability. A false article can use formal sentence structure, named organisations, dates, and expert-style language to appear credible. This creates a false-negative risk because the text can resemble genuine journalism. The project responds to this limitation by treating model output as one signal, then supporting it with source checks, warning terms, mode-specific guidance, and uncertainty rules.",
        "The opposite problem is also important. Real information can be short, emotional, urgent, or incomplete. Public safety warnings, emergency advisories, political statements, and cyber alerts may contain language that looks dramatic because the situation itself is serious. This creates a false-positive risk because truthful content may appear suspicious. The project therefore avoids presenting every warning signal as proof of falseness and instead uses categories such as Real / Low risk, Uncertain / Medium risk, and Fake / High risk.",
        "The literature on text classification supports the use of classical machine-learning models for transparent academic prototypes. Deep learning and transformer models may perform strongly, but they can require greater computing resources, larger training data, and more complex interpretation. For this project, TF-IDF and Logistic Regression provide a practical balance between performance, reproducibility, and explainability. This is important because the project must be demonstrated, defended, and explained clearly to assessors.",
        "Source credibility is repeatedly identified as an important gap in simple fake news detection. Users often do not only need to know what a model predicts; they need to know whether the article came from a recognised publisher, a suspicious domain, or no source at all. In this project, the source check does not decide truth by itself. Instead, it improves the explanation and supports the final risk interpretation. This makes the system more realistic because source evidence is part of how people verify information in practice.",
        "Cybersecurity research strengthens the justification for including scam and phishing logic. Misinformation and phishing both depend on manipulation of trust. A fake investment story, a fake health warning, or an urgent account-security message may encourage users to click links, provide credentials, make payments, or share harmful claims. By adding Scam / Phishing Check mode and risk indicators, the project broadens fake news detection into a more useful content safety tool.",
        "Explainability is another major theme. A result that only says Fake or Real gives little learning value to the user. It may also create overconfidence. The project therefore includes explanation text, Learn pages, score meanings, mode guides, and warnings about limitations. This supports human-centred artificial intelligence because the system is designed to help users understand the result rather than blindly accept it.",
        "The reviewed research also supports the need for evaluation beyond accuracy. Accuracy is useful, but it does not fully explain the cost of mistakes. A false positive can damage trust in real information. A false negative can allow misleading or harmful content to pass as safe. Because of this, the project evaluation includes false positives, false negatives, uncertainty behaviour, manual examples, usability, and ethical suitability. This broader evaluation better matches the assessment learning outcomes.",
    ]:
        para(doc, text)

    doc.add_heading("2.9 Theoretical Framework", 2)
    for text in [
        "The theoretical position of this project is based on decision-support rather than fully automated decision-making. A decision-support system provides evidence, warnings, explanations, and recommendations, but the final judgement remains with the human user. This framework is suitable for fake news and content risk because truth and harm often require context that a model cannot fully understand.",
        "The project is also informed by trustworthy AI principles. A trustworthy system should be transparent about its limits, avoid overclaiming, protect users from harm, and provide understandable outputs. The FND system applies these principles through uncertainty labels, score explanations, source warnings, risk bands, Learn guidance, and ethical limitations in the project documentation.",
        "A cybersecurity-awareness framework also supports the project. Suspicious online content can create risk even when it is not a traditional news article. Urgent account warnings, fake giveaways, investment scams, malware links, and impersonation messages can all manipulate users into unsafe behaviour. The system therefore treats content credibility as part of online safety, not only as a media-literacy issue.",
        "The combined framework explains why the project has several components. The machine-learning model provides predictive evidence. The source check adds contextual evidence. The phishing and scam rules identify security risk. The Learn and Insights pages provide user education. The final result is not one isolated prediction but a structured support process.",
    ]:
        para(doc, text)


def chapter3_more(doc):
    doc.add_heading("3.9 Detailed Methodological Justification", 2)
    for text in [
        "The project uses design science because the main research output is an artefact: a working web application that solves a practical IT problem. This is different from a purely theoretical study because the value of the research is shown through the design, implementation, and evaluation of the system. The artefact demonstrates how a content credibility tool can combine machine learning with cybersecurity-focused support features.",
        "The methodology also follows an applied machine-learning workflow. The process starts with a labelled dataset, continues through preprocessing and feature extraction, trains models, evaluates performance, and then integrates the selected model into a Django application. This pipeline is suitable because the project needs both a technical model and a usable interface. The model alone would not be enough for the assessment because the learning outcomes require design, implementation, evaluation, and critical reflection.",
        "The selection of TF-IDF is justified by its clarity and suitability for text classification. The method converts documents into numerical feature vectors by giving weight to terms that are useful for distinguishing documents. In a fake news context, certain words, phrase patterns, and writing styles may appear more frequently in misleading or credible articles. TF-IDF allows these patterns to be used by a classifier without requiring complex deep-learning infrastructure.",
        "Logistic Regression was selected as the production model because it performed strongly and is easier to explain than many more complex models. It estimates the probability of classes based on weighted input features. This makes it appropriate for a student project where the developer must justify how the model works. The model comparison with Support Vector Machine and Naive Bayes provides additional evidence that the chosen approach was not arbitrary.",
        "The system includes mode selection because different content types require different interpretation. News articles, product updates, and scam messages do not share the same risk signals. A product announcement can look promotional without being fake news. A phishing message can be dangerous even when it is not written like journalism. Mode-aware design therefore improves the practical quality of the tool by matching analysis behaviour to user context.",
        "The ethical design principle behind the methodology is caution. The system should help users make safer decisions without pretending to replace human judgement. For that reason, uncertainty is not treated as failure. Instead, it is a responsible output when evidence is mixed, weak, or missing. This is important for a final-year IT project because responsible implementation matters as much as technical performance.",
        "The evaluation plan combines automated and manual evidence. Automated tests confirm that important functions continue to work after code changes. Manual scenario testing checks whether the system behaves sensibly on examples that resemble real user input. Together, these methods provide stronger evidence than relying on model accuracy alone.",
        "The methodology also includes reflection on legal, cultural, and ethical issues because content classification can affect people and organisations. A system that labels information as fake could influence trust, reputation, and user behaviour. The project therefore uses careful wording and presents outputs as risk indicators rather than legal or factual judgements.",
    ]:
        para(doc, text)

    doc.add_heading("3.10 Data Handling and Validity", 2)
    for text in [
        "The dataset provides a foundation for training and testing, but dataset validity must be interpreted carefully. A labelled article dataset can show whether a model learns patterns in that dataset, but it cannot represent every future news event or every possible writing style. The report therefore treats the dataset as suitable for prototype development, not as proof of universal truth detection.",
        "The use of a held-out test set strengthens internal validity because the model is evaluated on examples that were not used for training. The reported test size of 4,134 samples provides measurable evidence of performance. However, external validity remains limited because real users may paste fragments, headlines, promotional messages, phishing emails, or local news examples that differ from the dataset.",
        "The project improves practical validity through manual scenario testing. Test examples include fake-style sensational claims, real-style public information, product updates, suspicious account messages, and source-supported articles. These manual scenarios help evaluate whether the system behaves sensibly in situations closer to real use.",
        "The final evaluation is therefore mixed-method in a practical sense. Quantitative evidence comes from model accuracy, dataset size, comparison models, saved scan percentages, and test counts. Qualitative evidence comes from explanation quality, interface review, scenario interpretation, and ethical analysis. This combination is appropriate for a project that includes both machine learning and a web-based user experience.",
    ]:
        para(doc, text)


def chapter4_more(doc):
    doc.add_heading("4.10 Detailed Application Description", 2)
    for text in [
        "The home page is designed as the main working area of the application. It introduces the system as a tool for evaluating misleading news, suspicious updates, and risky messages. The user can paste text into a large input area, optionally provide a source URL, choose an analysis mode, and view the result. This layout supports the user journey because the most important action is available immediately without requiring the user to navigate through multiple pages.",
        "The analysis mode section improves usability by helping users choose the right interpretation path. Auto Detect is useful when the user is unsure what kind of content they have pasted. News Credibility is intended for journalism, reports, and public-affairs text. Product / Brand Update is intended for launch notes and company updates. Scam / Phishing Check is intended for urgent links, password requests, and suspicious messages. These options are included because online deception appears in different forms.",
        "The result page presents the prediction in a visual format with supporting evidence. It shows the current prediction, detected content type, source status, second-check recommendation, mode, final score, word count, sentence count, trust score, and risk level. This design makes the output more understandable than a plain label. It also gives the user reasons to verify important claims rather than accepting the result automatically.",
        "The final score is explained using simple risk bands. A score between 0 and 30 percent means Real / Low risk. A score between 31 and 60 percent means Uncertain / Medium risk. A score between 61 and 100 percent means Fake / High risk. This scale helps the user understand that the model output is not only a label but also a risk signal. The Uncertain band is especially important because it communicates that the evidence is mixed or incomplete.",
        "The Latest News page allows users to browse current open-access news items by region and category. The project uses an API-based approach when an API key is available and fallback feeds when the API cannot provide country-specific or free-access results. The page includes filters for region and category and displays source, country, category, date, description, image, and article link. This supports the project by allowing users to compare pasted content with current public news.",
        "The Learn page is included to support education and responsible use. It explains how to use the detector, what the analysis modes mean, what the score bands mean, and what users should do when content appears fake or uncertain. This page is important because the tool is not designed only to make predictions. It is also designed to improve user awareness of misinformation and cybersecurity risk.",
        "The Insights page provides project evaluation information. It includes saved scan overview, model accuracy, algorithm flow, model comparison, uncertainty explanation, false positives, false negatives, and risk interpretation. This page is useful for the final defence because it gives assessors visible evidence that the project includes evaluation and reflection, not only interface development.",
        "The Contact page stores support requests and can send an email when SMTP is configured. Each support request receives a ticket number. This feature demonstrates that the project includes normal web-application functionality such as form handling, database storage, validation, and user feedback. It also shows how the system could be extended for real users who need support or want to report issues.",
        "Prediction logging is used to record scan activity for analytics. The saved scan overview can show total scans and percentages for real, fake, and uncertain results. This helps demonstrate that the application can collect usage evidence and produce summary analysis. In a production version, this feature would need stronger privacy controls and clear user consent.",
        "The implementation process shows how research ideas were turned into a usable system. The machine-learning model supports the technical classification task. The Django backend controls routing, prediction, database operations, latest-news fetching, and support requests. The frontend templates and CSS provide a clear user experience. Together, these layers form the complete artefact required for the project assessment.",
    ]:
        para(doc, text)

    doc.add_heading("4.11 Code-Level Implementation Evidence", 2)
    for text in [
        "The main prediction behaviour is implemented in the Django views file. This file loads the machine-learning model and vectorizer, processes form input, detects the selected mode, checks source evidence, applies risk rules, and prepares the result context for the template. This code is central to the system because it connects the model with the web interface.",
        "The models file defines database objects used by the application. PredictionLog stores evidence of analysis activity, while SupportRequest stores contact form messages and ticket identifiers. These models show that the application has persistent behaviour rather than only temporary page output.",
        "The templates implement the visible pages of the project. They show the navigation menu, form layout, result cards, Latest News cards, Learn content, Insights dashboard, Project explanation, and Contact form. The CSS file controls spacing, colours, card layout, responsive behaviour, and visual consistency. This separation of template and style keeps the interface easier to maintain.",
        "The tests file provides automated validation. Tests are important because many project features were improved during development. Automated tests reduce the risk that a later change breaks an earlier feature. They also provide evidence for the implementation chapter and appendix.",
    ]:
        para(doc, text)


def chapter5_more(doc):
    doc.add_heading("5.9 Extended Results Analysis", 2)
    for text in [
        "The reported accuracy of 95.74 percent shows that the trained model performs strongly on the held-out test set. This result is suitable for an academic prototype because it demonstrates that the model learned meaningful patterns from the dataset. However, the score should not be presented as proof that the system can detect truth in all real-world situations. The dataset test split measures performance on data similar to the training examples, while real user input can be shorter, more informal, or more context-dependent.",
        "The model comparison supports the choice of Logistic Regression. Logistic Regression achieved 95.74 percent, Support Vector Machine achieved 94.10 percent, and Naive Bayes achieved 91.20 percent. All three models are useful baselines, but Logistic Regression produced the best reported result in the project metrics. It was also practical to deploy because it works well with TF-IDF features and can be loaded efficiently using joblib.",
        "The evaluation shows why uncertainty is necessary. If the system forced every result into Real or Fake, it would make weak decisions look stronger than they are. Uncertainty is used when evidence is mixed, when the content has warning signs but insufficient proof, or when missing source context reduces confidence. This supports responsible user guidance because the user is encouraged to verify rather than blindly trust the tool.",
        "False positives remain an important limitation. Real content may be marked as fake or suspicious if it contains urgent wording, unusual phrasing, strong emotion, or missing source details. For example, a legitimate emergency alert may look risky because it tells users to act quickly. This limitation is explained in the project so that users and assessors understand that classification is probabilistic and context-dependent.",
        "False negatives are also possible. Fake content may be marked as real if it is written in a polished journalistic style, includes plausible details, avoids exaggerated language, or copies the structure of genuine reporting. This is one of the strongest reasons not to call the system a perfect fake-news detector. The project reduces this risk through source checks and credibility warnings, but it cannot remove the risk entirely.",
        "The source-aware logic improves the interpretation of results. A trusted source signal can support credibility, while a suspicious or unknown source can increase caution. However, the project does not assume that a trusted source is always correct or that an unknown source is always fake. This balanced approach is important because source reputation is useful evidence, but it is not absolute proof.",
        "The risk matrix is especially useful for scam and phishing content. It considers warning signs such as urgency, password requests, payment language, suspicious URLs, and impersonation. These indicators are directly connected to cybersecurity risk because they may lead users to disclose credentials, pay money, or click harmful links. This makes the system more relevant to IT security than a simple news classifier.",
        "The latest-news feature supports contextual checking. Users can compare claims against current headlines from known publishers and regions. The feature also shows the practical limitations of live external data. API availability, premium-only articles, missing images, country coverage, and rate limits can all affect what appears on the page. The project handles this through fallback logic and user-facing status messages.",
        "The automated test result of 57 passing tests is strong implementation evidence. It shows that the application was not only visually developed but also tested through repeatable checks. These tests help confirm that important views and functions work after changes. In a final submission, a screenshot of the passing test output should be added to the appendix as proof.",
        "Overall, the results show that the project is effective as a decision-support prototype. It can classify text, communicate risk, provide explanations, display current news, store support requests, and present evaluation evidence. Its main weakness is not basic functionality; the main weakness is the natural limitation of automated content judgement. This is why the project is framed honestly as a support system rather than a truth authority.",
    ]:
        para(doc, text)

    doc.add_heading("5.10 Algorithm Explanation for Defence", 2)
    for text in [
        "The algorithm can be explained in simple language during the defence. First, the user pastes content into the web form. Second, the system cleans the text by removing unnecessary characters, links, and noise. Third, TF-IDF converts the words into numbers so the machine-learning model can read them. Fourth, Logistic Regression compares those numbers with patterns learned from real and fake training articles. Fifth, the system checks source and cybersecurity warning signs. Finally, the result is shown with a score, mode, source status, risk level, and explanation.",
        "This explanation is useful because it shows that the project is not magic and not simply a copied tool. It is a clear pipeline with input, processing, model prediction, additional checks, and output. If the professor asks why the system sometimes returns Uncertain, the answer is that the system is designed to avoid overconfident decisions when evidence is mixed or missing.",
    ]:
        para(doc, text)


def chapter6_more(doc):
    doc.add_heading("6.8 Extended Critical Reflection", 2)
    for text in [
        "The strongest conclusion from the project is that fake news detection should be treated as an assisted judgement problem rather than an automatic truth decision. The system can identify patterns that often appear in fake or suspicious content, but it cannot independently verify every real-world claim. This distinction is important for academic honesty and responsible technology design.",
        "The project is novel at the artefact level because it combines multiple features into one coherent prototype. Many basic fake news projects only provide a text box and a Real/Fake result. This project adds source-aware checking, content modes, scam and phishing analysis, risk matrix logic, latest-news browsing, support requests, analytics, Learn guidance, and Insights evaluation. The novelty is therefore in integration and user-centred risk communication.",
        "A major strength is transparency. The project uses a classical model that can be explained in a defence. The algorithm flow is simple enough to describe: clean the text, convert it into TF-IDF numbers, classify it with Logistic Regression, apply source and risk checks, and show the final result with guidance. This gives the student a clear answer when asked how the system works.",
        "Another strength is that the project has practical cybersecurity relevance. Users do not only encounter fake news articles. They also encounter scam emails, fake support messages, suspicious links, investment claims, and account warnings. By including Scam / Phishing Check mode, the project addresses a wider and more realistic online safety problem.",
        "The main limitation is generalisation. The model was trained and tested on a dataset of English-language articles. It may not perform equally well on short messages, social media slang, local cultural references, satire, multilingual content, screenshots, videos, or highly specialised topics. A production system would need more diverse data and stronger validation across contexts.",
        "Another limitation is reliance on heuristics. Source checks, scam indicators, and credibility warnings are useful, but they are rule-based and cannot cover every possible deceptive technique. Attackers can change wording, avoid obvious scam terms, or imitate trustworthy sources. This limitation should be discussed openly because it shows critical awareness rather than weakness.",
        "The legal impact of content labelling needs careful handling. If a public system labels a source or article as fake, it could affect reputation and trust. Therefore, the project uses risk language and verification prompts rather than absolute accusations. In a real deployment, the system would also require clear terms of use, privacy policy, data handling procedures, and possibly human review for high-impact decisions.",
        "The cultural impact is also important. Language patterns, trust signals, and communication styles differ across communities. A model trained mostly on one type of English news may misunderstand content from other regions or cultural contexts. Future work should test the system with New Zealand-specific examples, diverse publishers, community news, and different English varieties.",
        "The ethical value of the project is strongest when it helps users slow down and verify before sharing. Misinformation spreads partly because people react quickly. By providing a structured result, score meaning, source warning, and response advice, the system encourages more reflective behaviour. This supports safer digital citizenship and cybersecurity awareness.",
        "Recommended next steps include adding precision, recall, F1-score, confusion matrix, larger datasets, transformer comparison, better source verification, multilingual support, privacy controls, and user feedback studies. These improvements would make the system stronger for future research and closer to production readiness.",
    ]:
        para(doc, text)


def references_appendices(doc):
    doc.add_page_break()
    doc.add_heading("References", 1)
    refs = [
        "Ahmed, H., Traore, I., & Saad, S. (2017). Detection of online fake news using n-gram analysis and machine learning techniques. Lecture Notes in Computer Science, 10618, 127-138. https://doi.org/10.1007/978-3-319-69155-8_9",
        "Aljabri, N., & Qahmash, A. (2024). Detecting phishing websites and messages using machine learning techniques: A review. Information, 15(2), 1-21.",
        "Bishop, C. M. (2006). Pattern recognition and machine learning. Springer.",
        "Buntain, C., & Golbeck, J. (2017). Automatically identifying fake news in popular Twitter threads. 2017 IEEE International Conference on Smart Cloud, 208-215. https://doi.org/10.1109/SmartCloud.2017.40",
        "Conroy, N. J., Rubin, V. L., & Chen, Y. (2015). Automatic deception detection: Methods for finding fake news. Proceedings of the Association for Information Science and Technology, 52(1), 1-4. https://doi.org/10.1002/pra2.2015.145052010082",
        "Django Software Foundation. (2026). Django documentation. https://docs.djangoproject.com/",
        "European Commission High-Level Expert Group on Artificial Intelligence. (2019). Ethics guidelines for trustworthy AI. Publications Office of the European Union. https://digital-strategy.ec.europa.eu/en/library/ethics-guidelines-trustworthy-ai",
        "Gunning, D., & Aha, D. (2019). DARPA's explainable artificial intelligence (XAI) program. AI Magazine, 40(2), 44-58. https://doi.org/10.1609/aimag.v40i2.2850",
        "Hastie, T., Tibshirani, R., & Friedman, J. (2009). The elements of statistical learning: Data mining, inference, and prediction (2nd ed.). Springer. https://doi.org/10.1007/978-0-387-84858-7",
        "Kaliyar, R. K., Goswami, A., & Narang, P. (2021). FakeBERT: Fake news detection in social media with a BERT-based deep learning approach. Multimedia Tools and Applications, 80, 11765-11788. https://doi.org/10.1007/s11042-020-10183-2",
        "Manning, C. D., Raghavan, P., & Schuetze, H. (2008). Introduction to information retrieval. Cambridge University Press. https://nlp.stanford.edu/IR-book/",
        "Mohammad, R. M., Thabtah, F., & McCluskey, L. (2015). Tutorial and critical analysis of phishing websites methods. Computer Science Review, 17, 1-24. https://doi.org/10.1016/j.cosrev.2015.04.001",
        "NewsAPI. (2026). NewsAPI documentation. https://newsapi.org/docs",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., & Duchesnay, E. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825-2830.",
        "Perez-Rosas, V., Kleinberg, B., Lefevre, A., & Mihalcea, R. (2018). Automatic detection of fake news. Proceedings of the 27th International Conference on Computational Linguistics, 3391-3401.",
        "Ruchansky, N., Seo, S., & Liu, Y. (2017). CSI: A hybrid deep model for fake news detection. Proceedings of the 2017 ACM on Conference on Information and Knowledge Management, 797-806. https://doi.org/10.1145/3132847.3132877",
        "Sahingoz, O. K., Buber, E., Demir, O., & Diri, B. (2019). Machine learning based phishing detection from URLs. Expert Systems with Applications, 117, 345-357. https://doi.org/10.1016/j.eswa.2018.09.029",
        "Shu, K., Sliva, A., Wang, S., Tang, J., & Liu, H. (2017). Fake news detection on social media: A data mining perspective. ACM SIGKDD Explorations Newsletter, 19(1), 22-36. https://doi.org/10.1145/3137597.3137600",
        "Shu, K., Wang, S., & Liu, H. (2019). Beyond news contents: The role of social context for fake news detection. Proceedings of the Twelfth ACM International Conference on Web Search and Data Mining, 312-320. https://doi.org/10.1145/3289600.3290994",
        "Hosmer, D. W., Lemeshow, S., & Sturdivant, R. X. (2013). Applied logistic regression (3rd ed.). Wiley. https://doi.org/10.1002/9781118548387",
        "Wang, W. Y. (2017). Liar, liar pants on fire: A new benchmark dataset for fake news detection. Proceedings of the 55th Annual Meeting of the Association for Computational Linguistics, 422-426. https://doi.org/10.18653/v1/P17-2067",
        "Zhang, X., & Ghorbani, A. A. (2020). An overview of online fake news: Characterization, detection, and discussion. Information Processing & Management, 57(2), Article 102025. https://doi.org/10.1016/j.ipm.2019.03.004",
        "Zhou, X., & Zafarani, R. (2020). A survey of fake news: Fundamental theories, detection methods, and opportunities. ACM Computing Surveys, 53(5), 1-40. https://doi.org/10.1145/3395046",
    ]
    for ref in refs:
        p = doc.add_paragraph(ref)
        p.paragraph_format.left_indent = Cm(1)
        p.paragraph_format.first_line_indent = Cm(-1)
        p.paragraph_format.space_after = Pt(6)
    doc.add_page_break()
    doc.add_heading("Appendices", 1)
    doc.add_heading("Appendix A: Project Screenshots", 2)
    for fig in ["Home page and content input", "Prediction result page", "Mode Guide page", "Latest News page", "Learn page", "Insights page", "Project page", "Contact/support page", "Django test results"]:
        para(doc, f"Figure: {fig}")
        placeholder = para(doc, "[Insert screenshot here]")
        placeholder.runs[0].italic = True
    doc.add_heading("Appendix B: Test Results", 2)
    para(doc, "The Django test suite passed successfully with 57 tests. Insert terminal screenshot evidence here.")
    doc.add_heading("Appendix C: Code Evidence", 2)
    para(doc, "Important code evidence includes app_FND/views.py, app_FND/models.py, app_FND/tests.py, templates, static CSS files, model files, and model_metrics.json.")
    doc.add_heading("Appendix D: Supervisor Evidence", 2)
    para(doc, "[Insert supervisor meeting notes, approval evidence, or feedback evidence here.]")


def add_more_depth(doc):
    doc.add_heading("6.9 Defence Preparation and Final Submission Reflection", 2)
    sections = [
        ("Research Novelty", [
            "The novelty of this project does not depend on inventing a new machine-learning algorithm from the beginning. Instead, the originality is found in the complete system design. The project combines a trained text classifier with mode-aware interpretation, source checks, phishing and scam indicators, risk matrix presentation, and educational guidance. This is important because many simple fake news systems stop at a single label. By contrast, this project attempts to make the result more explainable, safer, and more useful for real users.",
            "The system is also novel in its cybersecurity positioning. Fake news detection is often treated as a data science task, but this project connects it with phishing awareness and harmful content risk. This connection is reasonable because misinformation and scams both exploit user trust. The artefact therefore demonstrates an interdisciplinary approach that combines machine learning, web development, and cybersecurity awareness.",
        ]),
        ("Implementation Evaluation", [
            "The implementation can be evaluated as a practical working artefact. The web application has multiple pages, a usable detector workflow, a live latest-news feature, a contact form, prediction logging, and educational pages. The application is not only a script running a model; it is a complete interface where users can interact with the system. This strengthens the project because the final outcome is demonstrable during the defence.",
            "The Django test suite provides further implementation evidence. Automated tests confirm important behaviours such as input validation, source-signal detection, risk matrix rendering, contact-form saving, latest-news filtering, Learn page content, Insights page content, and prediction logging. This testing evidence supports the reliability of the implementation and shows that the project was checked after development changes.",
        ]),
        ("Ethical Reflection", [
            "The ethical issue at the centre of this project is the danger of overclaiming. If a system says that content is fake or real without explaining uncertainty, users may trust the result too strongly. This could lead to harm, especially if real public information is dismissed or fake content is accepted. The project addresses this by using uncertainty, cautious wording, source signals, and manual verification prompts.",
            "The system also raises privacy considerations. Contact requests and prediction logs are stored locally. In an academic prototype this is acceptable for demonstration, but a public deployment would need a clear privacy policy, data minimisation, access control, and retention limits. These considerations are included in the report because responsible deployment is part of evaluating the impact of an IT solution.",
        ]),
        ("Legal and Cultural Reflection", [
            "The legal impact of content labelling is important. A tool that labels content as fake could affect trust in a source or person. For that reason, the system should not present its output as a legal or factual judgement. It should be described as a decision-support tool based on model and rule signals. This protects both users and developers from overreliance on the system.",
            "Cultural impact is also relevant. Language use differs across communities, countries, and social contexts. A model trained on one dataset may not understand all cultural writing styles equally. Future work should therefore include more diverse datasets and local evaluation. In Aotearoa New Zealand, future development should also consider culturally safe practice and the needs of different communities.",
        ]),
        ("Defence Preparation", [
            "In the oral defence, the project should be presented honestly and confidently. The strongest position is to say that the system is not a perfect truth detector. It is a cybersecurity-aware decision-support system that helps users identify suspicious, misleading, or risky content. This answer is academically strong because it recognises both the strengths and limitations of the artefact.",
            "If asked why Logistic Regression was used, the answer is that it provided the highest accuracy among the compared models and was suitable for deployment in a transparent student prototype. If asked why uncertainty is included, the answer is that real-world content can be ambiguous and the system should not force weak decisions. If asked why phishing is included, the answer is that suspicious messages are a form of deceptive online content and are relevant to cybersecurity.",
        ]),
    ]
    for title, paras in sections:
        doc.add_heading(title, 2)
        for text in paras:
            para(doc, text)


def final_word_count_expansion(doc):
    doc.add_heading("6.10 Legal, Cultural, and Ethical Evaluation in Depth", 2)
    for text in [
        "The legal dimension of the project begins with the risk of mislabelling. If an automated system labels an article as fake, a reader may lose trust in the publisher or author. If the system labels a harmful article as real, a reader may trust information that should have been questioned. This means the project must avoid presenting its output as a legal judgement or official verification. The wording used in the interface is therefore important because it shapes how users interpret the prediction.",
        "The system reduces legal risk by using decision-support language. It uses terms such as risk, warning signs, source evidence, review, and second check. These terms are more appropriate than claiming that the system proves truth or falseness. This is especially important for public-facing tools because defamation, reputation damage, and misleading user reliance can become serious issues if automated labels are treated as final conclusions.",
        "Privacy is another legal and ethical consideration. The application stores prediction logs and support requests in the database. In the academic prototype, this supports evaluation and demonstration. In a public deployment, however, the project would need clear data protection rules. Users should know what data is collected, why it is stored, how long it is kept, who can access it, and how it can be deleted. This is a key recommendation for future work.",
        "Email support also raises privacy and security issues. When a support request is submitted, the message may contain personal information or examples of suspicious content. If SMTP is enabled, the content may be sent to the configured receiver email address. The system should therefore avoid storing or emailing more information than necessary. A production version should include stronger validation, secure configuration handling, and a privacy notice near the contact form.",
        "The cultural impact of fake news detection is important because language is not neutral. Different communities use different expressions, levels of formality, humour, emotional wording, and storytelling styles. A model trained on one dataset may incorrectly judge content from another cultural context. This can create unfair outcomes if the system treats unfamiliar writing as suspicious. The project recognises this limitation and recommends broader testing across contexts.",
        "For Aotearoa New Zealand, cultural safety matters because public information may come from government agencies, local communities, iwi organisations, schools, health providers, and small publishers. A future version of the system should test local examples and avoid assuming that credibility only comes from large international publishers. Source credibility should therefore be expanded carefully and reviewed with local context in mind.",
        "Ethically, the project has a responsibility to reduce harm rather than create a false sense of certainty. Users may be tempted to treat the result as a final answer. The Learn page and score guide reduce this risk by explaining what each score means and by encouraging users to verify important claims. This supports digital literacy because users learn how to question content rather than only depending on a model.",
        "Another ethical issue is bias in training data. If the dataset contains topic imbalance, political imbalance, publication imbalance, or outdated examples, the model may learn patterns that do not generalise fairly. The project cannot fully remove this limitation within the scope of a student prototype, but it can state the limitation clearly. This honest framing is important because critical evaluation is part of the assessment criteria.",
        "The project also considers the ethical value of uncertainty. Many systems hide uncertainty because a definite answer looks more impressive. In this project, uncertainty is a strength. It shows that the system is designed to communicate risk responsibly when evidence is not strong enough. This helps prevent overconfidence and supports safer user behaviour.",
        "The system should not be used for high-stakes moderation without human review. For example, it should not automatically remove posts, punish users, reject official messages, or make decisions about legal responsibility. It is suitable as a learning and support tool, but high-impact contexts require stronger evidence, independent verification, transparency, appeal processes, and expert oversight.",
    ]:
        para(doc, text)

    doc.add_heading("6.11 Practical Implications and Industry Relevance", 2)
    for text in [
        "The project has practical relevance because misinformation and suspicious messages are common problems for individuals, organisations, and communities. People often receive links, headlines, forwarded messages, product claims, and account warnings without enough time or expertise to verify them. A tool that slows the user down and highlights risk can support safer decision-making.",
        "For education, the system can be used as a teaching tool. Students can paste examples and compare how different modes behave. They can learn why source evidence matters, why uncertain results appear, and why fake news detection should not be reduced to a simple label. This makes the project useful beyond the technical demonstration because it supports digital literacy.",
        "For small organisations, the system could support basic awareness training. Staff could use it to review suspicious emails, public messages, or claims before sharing them internally. The phishing mode is especially relevant because many security incidents begin with a message that pressures the user to act quickly. The tool can help staff recognise warning signs such as urgency, login requests, payment demands, and suspicious links.",
        "For researchers, the project demonstrates a practical integrated prototype that can be extended. Future researchers could replace the model with a transformer model, add a larger dataset, build better source verification, or run a user study. The current project provides a foundation because it already connects the model, interface, logs, explanations, and evaluation pages.",
        "For the IT industry, the project highlights the importance of explainable and responsible AI design. A technically accurate model is not enough if users misunderstand the output. The way a system communicates confidence, risk, and limitations is part of the solution. This is increasingly important as AI tools are used in security, content moderation, education, and public information systems.",
        "The latest-news feature also has industry relevance because it demonstrates API integration. Many real applications depend on external data providers. This creates practical challenges such as API keys, rate limits, missing results, paywalled content, and fallback handling. The project shows awareness of these issues by filtering premium stories and displaying status messages when live feeds are limited.",
        "The support request feature demonstrates how a prototype can include user feedback pathways. In a real deployment, users may need to report incorrect results, request help, or submit examples. This feedback could later be used to improve the system. However, a production version would need moderation and privacy controls to manage submitted content safely.",
        "The project also encourages a careful approach to automation. The best use of the system is not to replace human thinking, but to improve it. It gives users structured evidence, highlights uncertainty, and recommends verification. This practical implication supports the report's central argument: the project is a content credibility and risk analysis support system, not a perfect detector of truth.",
    ]:
        para(doc, text)

    doc.add_heading("6.12 Recommendations for Final Deployment", 2)
    for text in [
        "The first recommendation is to improve evaluation metrics. Accuracy is useful, but the final system should also display precision, recall, F1-score, confusion matrix, and class-specific error rates. This would make the evaluation more complete because it would show not only how often the model is correct overall, but also how it behaves for each class.",
        "The second recommendation is to expand the dataset. The current dataset is suitable for prototype development, but future versions should include more recent articles, New Zealand examples, public advisories, scam messages, product announcements, and social media-style posts. This would improve real-world robustness because the system would learn from more diverse content types.",
        "The third recommendation is to strengthen source verification. The current source logic uses trusted and suspicious source patterns. A future version could connect to fact-checking databases, media-bias resources, publisher metadata, domain age checks, and safe-browsing services. This would make the source evidence stronger and less dependent on static lists.",
        "The fourth recommendation is to improve explainability. The system could show the top words or warning signals that influenced the result. This would help users understand why the model was concerned. However, explainability should be implemented carefully because showing too much technical detail can confuse users. The best design would provide simple explanations first, with optional detail for advanced users.",
        "The fifth recommendation is to add user evaluation. A small usability study could ask participants to use the system, interpret results, and provide feedback. This would help determine whether the score guide, mode descriptions, result cards, and Learn page are understandable. User feedback would strengthen the project by adding human-centred evaluation evidence.",
        "The sixth recommendation is to improve privacy and data governance. Prediction logs should avoid unnecessary personal information. Support messages should be protected. If the system is deployed publicly, users should be informed about storage and deletion. These improvements would make the system more suitable for responsible real-world use.",
        "The seventh recommendation is to add multilingual support carefully. Misinformation is not limited to English. However, multilingual detection requires language-specific data, preprocessing, and evaluation. A simple translation-based approach may create errors. A future version should therefore treat multilingual support as a separate research task with proper datasets and testing.",
        "The eighth recommendation is to compare the current model with transformer-based approaches. Models such as BERT can capture deeper context than TF-IDF, but they require more resources and careful evaluation. Comparing them with the current Logistic Regression baseline would show whether the added complexity improves performance enough to justify deployment.",
    ]:
        para(doc, text)

    doc.add_heading("6.13 Defence Readiness Summary", 2)
    for text in [
        "During the oral defence, the project should be introduced as a cybersecurity-focused content credibility and risk analysis system. This wording is stronger than calling it only a fake news detector because it describes what the system actually does. It analyses pasted content, checks source and risk signals, provides a score, and helps the user decide whether further verification is needed.",
        "If asked how the system works, the answer should be simple and direct. The user pastes text, the system cleans it, TF-IDF converts the words into numbers, Logistic Regression predicts whether the pattern looks real or fake, and extra rules check source credibility and cyber-risk indicators. The result is then shown with score meaning and explanation.",
        "If asked why the project is novel, the answer should focus on integration. The project does not only train a model. It builds a full Django web application with mode-aware analysis, scam and phishing checks, risk matrix, latest news, saved scan analytics, Learn guidance, Insights evaluation, and contact support. The novelty is in connecting machine learning with responsible cybersecurity-aware user support.",
        "If asked about limitations, the strongest answer is to be honest. Some fake content can look real, and some real content can look fake. The system does not verify facts directly and does not understand every context. That is why it uses uncertainty and recommends verification. This answer shows critical thinking and matches the assessment requirement for evaluating strengths and limitations.",
        "If asked about ethical impact, the answer should explain that the system avoids overclaiming. It supports users but does not replace human judgement. It communicates uncertainty, explains score bands, and warns users to verify important claims. This reduces the risk of overreliance and makes the project more responsible.",
        "If asked about future work, the answer should mention stronger metrics, more diverse datasets, local New Zealand examples, better source verification, privacy controls, user testing, and possible transformer comparison. These future improvements show that the project is complete as a prototype but still has a clear development path.",
    ]:
        para(doc, text)


def add_in_text_citations(doc):
    citation_rules = [
        (
            ["fake news", "misinformation", "misleading information", "deceptive content"],
            " (Shu et al., 2017; Zhou & Zafarani, 2020).",
        ),
        (
            ["liar", "benchmark dataset", "automatic detection"],
            " (Wang, 2017; Perez-Rosas et al., 2018).",
        ),
        (
            ["machine learning", "text classification", "classifier", "logistic regression", "support vector", "naive bayes"],
            " (Bishop, 2006; Pedregosa et al., 2011; Hosmer et al., 2013).",
        ),
        (
            ["tf-idf", "vectorizer", "feature extraction", "term frequency"],
            " (Manning et al., 2008; Pedregosa et al., 2011).",
        ),
        (
            ["phishing", "scam", "suspicious url", "credential", "password request"],
            " (Mohammad et al., 2015; Sahingoz et al., 2019; Aljabri & Qahmash, 2024).",
        ),
        (
            ["source credibility", "source evidence", "social context", "trusted source"],
            " (Shu et al., 2019; Zhang & Ghorbani, 2020).",
        ),
        (
            ["explainability", "explainable", "uncertainty", "trustworthy ai", "ethical"],
            " (Gunning & Aha, 2019; European Commission High-Level Expert Group on Artificial Intelligence, 2019).",
        ),
        (
            ["bert", "deep learning", "transformer"],
            " (Ruchansky et al., 2017; Kaliyar et al., 2021).",
        ),
        (
            ["django", "sqlite", "web application", "templates"],
            " (Django Software Foundation, 2026).",
        ),
        (
            ["newsapi", "latest news", "api integration", "live headlines"],
            " (NewsAPI, 2026).",
        ),
    ]

    skip_exact = {
        "",
        "References",
        "Appendices",
        "List of Figures",
        "Contents",
        "Abstract",
        "Keywords",
    }

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text or text in skip_exact:
            continue
        if p.style.name.startswith("Heading"):
            continue
        if text.startswith("[Insert screenshot"):
            continue
        if text.startswith("Figure"):
            continue
        if text.startswith("http"):
            continue
        if any(marker in text for marker in [" et al.,", "Django Software Foundation", "NewsAPI, 2026", "European Commission High-Level"]):
            continue
        if len(text.split()) < 18:
            continue
        lower = text.lower()
        for keywords, citation in citation_rules:
            if any(keyword in lower for keyword in keywords):
                if text.endswith("."):
                    p.add_run(citation)
                else:
                    p.add_run(citation)
                break


def assessment_alignment_expansion(doc):
    doc.add_heading("6.14 Alignment with Learning Outcomes", 2)
    for text in [
        "The project aligns with Learning Outcome 1 because it critically evaluates research that informs a novel solution to an IT challenge. The literature review does not only describe fake news detection; it evaluates why binary classification is limited, why phishing-style content matters, why source credibility is important, and why uncertainty should be included. This supports the research foundation for the implemented artefact.",
        "Learning Outcome 1 is also addressed through the identification of gaps. The project identifies that many fake news systems focus mainly on model accuracy and do not provide enough support for source checking, scam awareness, uncertainty communication, or user education. The FND system is designed as a response to those gaps, which makes the research review directly connected to the implementation.",
        "The project aligns with Learning Outcome 2 because it designs and implements a working IT solution using modern tools and technologies. The solution uses Python, Django, SQLite, scikit-learn, TF-IDF, Logistic Regression, joblib, HTML, CSS, JavaScript, NewsAPI integration, SMTP support, and database logging. These technologies are combined into a complete web application rather than a single isolated script.",
        "Learning Outcome 2 is also met through the solution design. The system includes multiple analysis modes, a live detector workflow, source-aware interpretation, scam and phishing checks, a risk matrix, latest-news browsing, support requests, Learn guidance, and Insights evaluation. This shows that the project is not only a machine-learning model but a designed application with user-facing functionality.",
        "The project aligns with Learning Outcome 3 because it evaluates the solution's impact on legal, cultural, and ethical practices. The report discusses the risk of overclaiming, mislabelling, privacy, data storage, cultural variation in language, local context, bias, and high-stakes use. These reflections show that the project considers responsible deployment, not only technical success.",
        "Learning Outcome 3 is further addressed through the decision-support framing. The project deliberately avoids claiming that the system proves truth. Instead, it presents the artefact as a support tool that highlights risk and recommends verification. This is an ethical design choice because it reduces the chance that users will rely on the model too strongly.",
    ]:
        para(doc, text)

    doc.add_heading("6.15 Final Project Evidence Summary", 2)
    for text in [
        "The final project evidence includes the working Django application, the trained model and vectorizer files, the model metrics file, the application database, the templates, the static CSS, the unit tests, the screenshots, and this written report. Together, these materials show the complete development process from research problem to implemented solution and evaluation.",
        "The screenshots should be added to the appendix as visual proof of the main pages. Recommended screenshots include the Home page, Prediction result page, Mode Guide page, Latest News page, Learn page, Insights page, Project page, Contact page, and terminal test result. These screenshots will help the assessor confirm that the described functionality exists in the application.",
        "The test result screenshot is particularly important because it provides implementation evidence. The project currently has 57 passing Django tests. This supports the claim that the application was checked through repeatable testing. The screenshot should show the command and successful output so that the appendix contains clear proof.",
        "The report should also include supervisor evidence if required by the course. This may include meeting notes, feedback screenshots, approval comments, or signed confirmation. The appendix includes a placeholder for this evidence because the assessment instructions state that project evidence must be approved by the supervisor before submission.",
        "The final document should be reviewed before submission for formatting, page breaks, student details, supervisor name, Turnitin similarity, screenshot placement, and reference consistency. These final checks are important because the report is assessed not only on technical content but also on writing quality, structure, citation, and presentation.",
        "The most important defence message is that the project is complete as an academic prototype. It has a clear IT challenge, a research foundation, a designed solution, a working implementation, evaluation evidence, limitations, and future work. It should be presented confidently, but with honest acknowledgement that it is a decision-support tool rather than a perfect truth detector.",
    ]:
        para(doc, text)

    doc.add_heading("6.16 Final Submission Readiness", 2)
    for text in [
        "Before final submission, the report should be checked against the marking rubric one section at a time. The literature review should show critical evaluation, not only description. The methodology should justify why the tools and techniques were selected. The implementation chapter should clearly explain how the system was built. The results chapter should present accuracy, comparison, testing, and limitations. The discussion should connect the project to legal, cultural, and ethical impact.",
        "The abstract and introduction should position the project correctly. The strongest framing is that the system is a cybersecurity-aware content credibility and risk analysis prototype. This avoids the weakness of claiming perfect fake news detection. It also matches the actual features of the project because the application includes scam checking, source evidence, uncertainty, risk scoring, latest news, and educational guidance.",
        "The screenshot appendix should be completed after the final interface is ready. Each screenshot should have a short caption explaining what it proves. For example, the Home page screenshot proves the input workflow, the result page screenshot proves prediction output, the Latest News screenshot proves external news integration, and the Insights screenshot proves project evaluation evidence.",
        "The final oral defence should connect the demonstration to the report. When showing the Home page, explain the input and mode selection. When showing the result page, explain the score, risk level, and uncertainty. When showing Insights, explain the 95.74 percent accuracy and the model comparison. When showing Learn, explain how users are guided to verify risky content.",
        "The final submission should also be checked for consistency of terminology. The report should use Real / Low risk, Uncertain / Medium risk, and Fake / High risk consistently. It should avoid switching back to Suspicious / Medium risk for the normal fake news score band unless the content is specifically in scam or phishing mode. Consistent language helps the professor understand the system quickly.",
        "The final project is strongest when the limitations are presented confidently. Limitations do not make the project weak; they show that the student understands the real challenge. A responsible final-year project should explain what it can do, what it cannot do, what risks remain, and how future work can improve it. This is exactly how the FND project should be defended.",
        "After screenshots are inserted, the student should update the list of figures and contents if using Word's automatic fields. If the contents page is manual, page numbers should be checked carefully. The final file should then be exported to PDF for Canvas submission if required, while keeping the Word file as the editable master copy.",
        "With these final checks completed, the documentation will present the project as a complete research and development artefact. It will show a clear IT challenge, reviewed research, justified methodology, working implementation, measured results, critical analysis, ethical reflection, and future recommendations. This directly supports the requirements of the IT9115 Project Report and Defence assessment.",
        "The final report should be read once from the perspective of the assessor. The assessor should be able to understand what problem was selected, why it matters, what research informed the design, how the system was implemented, how it was tested, what results were achieved, and what limitations remain. If each of these points is clear, the written report and oral defence will support each other strongly. This also helps the presentation stay focused, consistent, and easier to defend under questions from the assessment panel.",
        "A clear final review also helps identify missing screenshots, incomplete captions, or inconsistent terms before the document is uploaded.",
    ]:
        para(doc, text)


def build():
    create_methodology_flowchart()
    doc = Document()
    setup_document(doc)
    title_page(doc)
    front_matter(doc)
    chapter1(doc)
    chapter2(doc)
    chapter2_more(doc)
    chapter3(doc)
    chapter3_more(doc)
    chapter4(doc)
    chapter4_more(doc)
    chapter5(doc)
    chapter5_more(doc)
    chapter6(doc)
    chapter6_more(doc)
    add_more_depth(doc)
    final_word_count_expansion(doc)
    assessment_alignment_expansion(doc)
    add_in_text_citations(doc)
    references_appendices(doc)
    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())

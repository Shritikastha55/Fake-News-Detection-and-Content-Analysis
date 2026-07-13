from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
APP = ROOT / "Fake_News_Detection"
DOCS = APP / "docs"
OUT = ROOT / "Shritika_Shrestha_FND_Final_Project_Report_Draft_v2.docx"


ACCENT = "1F4E5F"
DARK = "10233A"
MUTED = "4D5D73"
LIGHT = "EAF3F1"
GOLD = "F6E9C8"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    p.paragraph_format.space_after = Pt(0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def style_table(table, header=True):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.name = "Aptos"
                    run.font.size = Pt(9)
            cell.margin_top = 100
            cell.margin_bottom = 100
            cell.margin_left = 120
            cell.margin_right = 120
        if header and row_index == 0:
            for cell in row.cells:
                set_cell_shading(cell, DARK)
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.color.rgb = RGBColor(255, 255, 255)
                        run.bold = True


def add_title_page(doc):
    sec = doc.sections[0]
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2)
    sec.left_margin = Cm(2.1)
    sec.right_margin = Cm(2.1)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("IT9115 PROJECT REPORT")
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor.from_string(ACCENT)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Fake News Detection and Content Analysis")
    r.bold = True
    r.font.size = Pt(26)
    r.font.color.rgb = RGBColor.from_string(DARK)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("A Cybersecurity-Focused Content Credibility and Risk Analysis System")
    r.italic = True
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor.from_string(MUTED)

    doc.add_paragraph()
    table = doc.add_table(rows=6, cols=2)
    table.autofit = True
    rows = [
        ("Student", "Shritika Shrestha"),
        ("Student ID", "To be inserted"),
        ("Course", "IT9115: Project"),
        ("Assessment", "Assessment 2: Project Report and Defence"),
        ("Institution", "Whitecliffe"),
        ("Supervisor", "To be inserted"),
    ]
    for i, (k, v) in enumerate(rows):
        set_cell_text(table.cell(i, 0), k, bold=True, color=DARK)
        set_cell_text(table.cell(i, 1), v)
        set_cell_shading(table.cell(i, 0), LIGHT)
    style_table(table, header=False)

    doc.add_paragraph()
    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = note.add_run(
        "Prepared as a final project report draft. Confirm student ID, supervisor details, "
        "submission date, and supervision evidence before final submission."
    )
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor.from_string(MUTED)
    doc.add_page_break()


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "Aptos Display"
        run.font.color.rgb = RGBColor.from_string(DARK if level == 1 else ACCENT)
    return p


def add_para(doc, text):
    p = doc.add_paragraph(text)
    p.style = doc.styles["Normal"]
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.08
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)


def add_callout(doc, title, text, fill=GOLD):
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, fill)
    p = cell.paragraphs[0]
    r = p.add_run(title)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(DARK)
    r.font.size = Pt(10)
    p.add_run("\n" + text)
    for para in cell.paragraphs:
        para.paragraph_format.space_after = Pt(0)
    style_table(table, header=False)
    doc.add_paragraph()


def add_metrics_table(doc):
    table = doc.add_table(rows=1, cols=2)
    headers = ["Metric", "Project value"]
    for i, h in enumerate(headers):
        set_cell_text(table.cell(0, i), h, bold=True)
    data = [
        ("Model accuracy", "95.74% on held-out test set"),
        ("Training samples", "16,532"),
        ("Testing samples", "4,134"),
        ("Real articles in dataset", "21,417"),
        ("Fake articles in dataset", "23,481"),
        ("Total dataset articles", "44,898"),
        ("Current production model", "Logistic Regression with TF-IDF pipeline"),
        ("Comparison models", "Support Vector Machine, Naive Bayes"),
    ]
    for metric, value in data:
        row = table.add_row().cells
        row[0].text = metric
        row[1].text = value
    style_table(table)


def add_references(doc):
    add_heading(doc, "References", 1)
    refs = [
        "Ahmed, H., Traore, I., & Saad, S. (2017). Detection of online fake news using n-gram analysis and machine learning techniques. Lecture Notes in Computer Science, 10618, 127-138. https://doi.org/10.1007/978-3-319-69155-8_9",
        "Aljabri, N., & Qahmash, A. (2024). Detecting phishing websites and messages using machine learning techniques: A review. Information, 15(2), 1-21.",
        "Kaliyar, R. K., Goswami, A., & Narang, P. (2021). FakeBERT: Fake news detection in social media with a BERT-based deep learning approach. Multimedia Tools and Applications, 80, 11765-11788. https://doi.org/10.1007/s11042-020-10183-2",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., & Duchesnay, E. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825-2830.",
        "Shu, K., Sliva, A., Wang, S., Tang, J., & Liu, H. (2017). Fake news detection on social media: A data mining perspective. ACM SIGKDD Explorations Newsletter, 19(1), 22-36. https://doi.org/10.1145/3137597.3137600",
        "Zhou, X., & Zafarani, R. (2020). A survey of fake news: Fundamental theories, detection methods, and opportunities. ACM Computing Surveys, 53(5), 1-40. https://doi.org/10.1145/3395046",
    ]
    for ref in refs:
        p = doc.add_paragraph(ref)
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.first_line_indent = Cm(-1.0)
        p.paragraph_format.space_after = Pt(6)


def add_expanded_discussion_sections(doc):
    add_heading(doc, "Supplementary Critical Detail", 1)
    add_para(
        doc,
        "This supplementary section expands the core report discussion for final submission preparation. It can be retained as part of the main report or split into the relevant chapters during final editing if a stricter chapter structure is required by the supervisor."
    )
    add_heading(doc, "Expanded Critical Literature Review", 2)
    expanded_lit = [
        (
            "Fake news detection research has developed from simple lexical analysis toward richer frameworks that combine linguistic, social, contextual, and source-based evidence. Early machine-learning approaches showed that textual patterns could be used to separate fake and real content with reasonable success, but later work has repeatedly shown that the problem is more complex than a binary text classification task. Fake news can be written in a formal style, can quote real people, and can imitate the structure of legitimate journalism. Real news can also contain emotionally charged language, developing information, or incomplete source context. This creates an evaluation problem: a model may perform well on a benchmark dataset while still making poor decisions when faced with messy real-world input. This project responds to that limitation by treating the classifier as only one component of a broader decision-support workflow.",
        ),
        (
            "The literature also shows that content-only fake news detection has a structural weakness. A text classifier learns from patterns found in historical data. It does not independently verify whether a claim is true, whether a public event occurred, or whether a source is currently reputable. For that reason, source credibility is an important complement to textual classification. Shu et al. (2017) and Zhou and Zafarani (2020) both identify the importance of contextual information in misinformation detection. In this project, source credibility is not treated as a full fact-checking system, but as a practical support signal. Trusted publisher domains can increase confidence, while shortened or suspicious links can reduce confidence or trigger caution. This is a modest but important design improvement over a classifier that ignores source evidence completely.",
        ),
        (
            "A further theme in current research is explainability. Users of automated systems are often given a label but not enough information to understand why the system produced that label. In a sensitive domain such as credibility analysis, this can create overreliance on the tool. A user may assume that a machine-generated label is objective truth, even though the result may reflect dataset bias, weak evidence, or an out-of-distribution input. The FND system addresses this through final score displays, source-signal messages, credibility warnings, risk explanations, and a Learn page. These interface elements support the principle that machine-learning systems should communicate uncertainty and limitations rather than presenting hidden model outputs as final judgement.",
        ),
        (
            "Phishing and scam detection research is particularly relevant because misinformation and phishing both exploit trust. However, the linguistic signals are not identical. A fake news article may focus on public claims or emotional narratives, whereas a phishing message often includes urgent action, credential requests, account warnings, payment instructions, suspicious links, or impersonation. A generic fake news classifier may not prioritise these cyber-risk signals. The FND system therefore adds a Scam / Phishing Check mode that evaluates risk indicators separately from standard article credibility. This design decision strengthens the project’s cybersecurity relevance and helps it align with IT9115 learning outcomes related to novel solutions and impacts on ethical practice.",
        ),
        (
            "The literature review also supports the use of classical machine-learning methods in a capstone prototype. Deep-learning and transformer models can produce strong results, but they require greater computational resources, more complex tuning, and careful explanation. A logistic regression model with TF-IDF features remains useful because the pipeline is understandable, efficient, reproducible, and easier to defend during an oral assessment. The project does not claim that logistic regression is more advanced than current transformer architectures. Instead, it justifies the choice by linking technical feasibility to the project’s broader novelty: the integration of prediction, mode awareness, source support, risk indicators, and user education in a single working web application.",
        ),
        (
            "The research gap can therefore be expressed clearly. Many existing demonstrations focus on model output, while fewer student projects address the interaction problem that occurs when ordinary users paste uncertain digital content into a tool. The practical question is not only 'Can a model classify fake news?' but also 'How should a system respond when the content is incomplete, when the source is unknown, when the text looks like a product update, or when the content contains phishing-style risk?' This project fills that gap at prototype level by designing a web workflow that reflects different content types and communicates cautious results.",
        ),
    ]
    for para in expanded_lit:
        add_para(doc, para)

    add_heading(doc, "Detailed Methodological Justification", 2)
    method_paras = [
        (
            "The project methodology is based on the idea that an applied IT solution should be evaluated as both a technical artefact and a user-facing system. If the project were evaluated only by model accuracy, important issues such as false confidence, unclear explanations, poor mode selection, and ethical risk would be ignored. The methodology therefore combines quantitative evaluation, implementation testing, manual scenario review, and reflective ethical analysis. This mixed approach is appropriate for a final project because the artefact is not only a model but a complete Django application intended for demonstration and decision support.",
        ),
        (
            "The dataset-driven stage provides the technical foundation. Fake and real article datasets are used to train a text classifier. The raw text is transformed through preprocessing and TF-IDF vectorisation. TF-IDF is suitable because it represents the importance of terms within documents while reducing the influence of very common words. Logistic regression is then used for classification because it is efficient, stable, and capable of producing probability-style scores that can be converted into interface confidence values. These choices are justified by the project constraints: the model must load quickly, run locally, integrate with a web app, and remain explainable enough for a viva defence.",
        ),
        (
            "The system-design stage extends the baseline classifier with additional decision logic. Auto Detect examines the pasted text and selects the most appropriate analysis route. News Credibility is used for journalism and public statements. Product / Brand Update is used for company announcements and release-style text. Scam / Phishing Check is used when the content contains cyber-risk patterns such as login requests, urgent account warnings, suspicious links, or payment bait. This mode-aware design is methodologically important because it recognises that a single classifier cannot safely interpret all digital content types in the same way.",
        ),
        (
            "The evaluation stage uses several forms of evidence. Model metrics show baseline performance on held-out test data. The reported accuracy of 95.74% indicates strong classification performance in the selected dataset context. However, the project also evaluates scenario behaviour because real users do not always paste clean dataset-like examples. Manual scenario tests include formal public advisories, suspicious scams, product updates, exaggerated unsupported claims, trusted-source cases, unknown-source cases, and low-confidence cases. These tests reveal whether the system behaves responsibly beyond the raw accuracy number.",
        ),
        (
            "The implementation testing stage uses Django tests to check important functionality. These tests verify empty input handling, short input handling, model prediction, source signal detection, risk matrix rendering, mode-guide behaviour, contact-form behaviour, latest-news filtering, Learn page content, Project and Insights page framing, and reliability improvements. The test suite is important evidence because it demonstrates that the artefact is not only visually complete but functionally checked. It also supports maintainability: if future changes break important behaviour, the tests provide an early warning.",
        ),
        (
            "The ethical methodology is embedded into the design. The system includes uncertainty rather than forcing every case into a binary decision. It explains that high confidence is not the same as verified truth. It provides second-check recommendations when a source is unknown or the result is suspicious. It frames the output as decision support. These decisions reduce the risk that users will overtrust the tool or treat its result as final authority. This is especially important because misinformation systems can influence user perception of news, public trust, and online safety.",
        ),
    ]
    for para in method_paras:
        add_para(doc, para)

    add_heading(doc, "Detailed Implementation Narrative", 2)
    impl_paras = [
        (
            "The Django implementation is organised around a clear separation of responsibilities. The configuration package manages settings and URL inclusion, while the app_FND application contains models, views, tests, and routes. Templates provide the visible pages, and static assets provide styling and images. The FND directory stores machine-learning artefacts, datasets, training scripts, and metrics. This structure is appropriate for a student web application because it is simple enough to understand but still follows the conventions of a real Django project.",
        ),
        (
            "The Home page is the central workflow. It allows the user to paste content, optionally add a source URL, choose an analysis mode, and submit the text. The result page then displays the final prediction, selected mode, final score, word and sentence counts, source status, trust score, risk level, explanation text, credibility warnings, risk matrix, threat indicators, and analysis notes. This interface design helps the user understand the result rather than seeing only a single label. It also supports oral defence because each part of the result can be explained as an intentional design choice.",
        ),
        (
            "The source-signal logic checks for trusted domains such as BBC, Reuters, AP, CNN, NPR, The Guardian, and The New York Times. It also detects suspicious short-link patterns such as bit.ly, tinyurl.com, t.co, and t.me. The purpose is not to declare that all trusted-source content is true or all short links are malicious. Instead, the signal provides context that influences the interpretation. This is consistent with the project’s decision-support framing: source evidence supports the result but does not replace critical verification.",
        ),
        (
            "The cyber-risk component evaluates content for urgency, credential requests, financial bait, impersonation wording, embedded links, IP-address URLs, shorteners, and harmful health claims. These indicators are converted into a risk score and level. A risk matrix then presents likelihood, impact, and matrix score. This is valuable because cybersecurity risk is not always captured by fake-news probability alone. For example, a phishing email may not resemble a fake news article, but it is still dangerous. By including a risk matrix, the project connects content analysis to practical cybersecurity decision-making.",
        ),
        (
            "The Learn, Project, and Insights pages were added to support explanation and assessment readiness. Learn is user-focused and explains the score, modes, uncertainty, and next steps. Project is examiner-focused and frames the artefact as a cybersecurity content credibility system. Insights is evaluation-focused and explains accuracy, false positives, false negatives, uncertainty, and heuristic rules. This distribution prevents the main interface from becoming overloaded while still ensuring the final project contains the critical reflection required by the assessment.",
        ),
        (
            "The Latest News page provides region and category browsing. It includes countries such as Worldwide, United States, United Kingdom, New Zealand, Australia, India, and Canada. It filters premium or paywalled stories and includes fallback publisher feeds so that country-specific pages are less likely to appear empty. This feature supports the project’s demonstration value by connecting the credibility tool to current news contexts, although it remains dependent on NewsAPI configuration and external source availability.",
        ),
    ]
    for para in impl_paras:
        add_para(doc, para)

    add_heading(doc, "Detailed Results Interpretation", 2)
    result_paras = [
        (
            "The project’s strongest quantitative result is the measured model accuracy of 95.74%. This result indicates that the classifier can distinguish between the labelled real and fake samples in the held-out dataset with strong performance. The dataset contains 44,898 total articles, including 21,417 real articles and 23,481 fake articles. The training set contains 16,532 samples and the test set contains 4,134 samples. These values provide concrete evidence that the machine-learning component is not merely conceptual; it has been trained and evaluated using a measurable dataset.",
        ),
        (
            "However, the result must be interpreted critically. Accuracy alone can hide error patterns. If a model performs well on the majority of examples but fails on important minority cases, the overall score may still look strong. In this project, the most important errors are false positives and false negatives. A false positive may cause a real public update to be treated as fake. A false negative may allow fake or harmful content to appear reliable. Both errors matter because the system is designed for user decision support. This is why the Insights page explains limitations rather than only celebrating the accuracy score.",
        ),
        (
            "The model comparison table shows that logistic regression achieved 95.74%, support vector machine achieved 94.10%, and Naive Bayes achieved 91.20%. This comparison supports the decision to use logistic regression as the production model. It performs strongly while remaining simpler and more efficient than heavier approaches. It also provides a good defence point: the project did not simply use the first model available; it compared plausible classical models and selected the strongest option for the working application.",
        ),
        (
            "The qualitative results are equally important. The system can display Real, Fake, Suspicious, Review, Low Risk, and Uncertain-style outcomes depending on mode and risk. It can warn users when source evidence is unknown, when a second check is recommended, or when credibility warnings are detected. These interface behaviours show that the system is not only a classifier but also a communication tool. In content credibility systems, communication quality affects whether users interpret the output safely.",
        ),
        (
            "The testing process also produced practical improvements. When some fake-like examples were being treated too confidently, credibility-warning rules were strengthened. When New Zealand or Australia news feeds returned no free-access articles, fallback source logic was added. When Learn became too long, it was shortened. When result-card typography looked oversized, CSS was refined. These changes are evidence of iterative design: the project was not built once and left unchanged; it was tested, reviewed, and improved based on observed weaknesses.",
        ),
    ]
    for para in result_paras:
        add_para(doc, para)

    add_heading(doc, "Expanded Legal, Cultural, and Ethical Reflection", 2)
    ethical_paras = [
        (
            "The legal implications of the project relate mainly to accuracy claims, user privacy, content labelling, and responsible communication. If a system labels an article as fake without sufficient caution, it could damage trust in legitimate information. If it stores user-submitted content without clear notice, it could create privacy concerns. The project therefore frames its output as analytical support and avoids promising final truth detection. In a production deployment, it would need a privacy notice, terms of use, data retention policy, and careful wording around liability.",
        ),
        (
            "The ethical implications are significant because automated credibility tools can influence how users interpret public information. A user may treat the result as authoritative even when the model is uncertain. To reduce this risk, the FND system includes uncertainty, second-check prompts, explanations, and limitations. The Learn and Insights pages also educate users about false positives, false negatives, and heuristic rules. This supports ethical AI communication because it encourages informed judgement instead of passive reliance on automation.",
        ),
        (
            "Cultural impact must also be considered. Language models and text classifiers can reflect the datasets used to train them. If the dataset mainly represents certain countries, writing styles, or publishers, the model may be less reliable for other communities. A phrase that looks unusual in one context may be normal in another. This matters in Aotearoa New Zealand and internationally because news language, public communication, and community expression vary across cultures. Future work should therefore test the system on more diverse datasets and consider fairness across local and international contexts.",
        ),
        (
            "The project also has positive ethical potential. It can support digital literacy by teaching users to slow down, check sources, and recognise suspicious language. It can help users avoid phishing messages by highlighting urgency, credential requests, and suspicious URLs. It can support education by demonstrating the limits of machine learning in a practical way. These benefits are strongest when the system is used as a learning and decision-support tool rather than as a final authority.",
        ),
        (
            "From an industry perspective, this project shows that small-scale credibility tools can be integrated into training environments, helpdesk workflows, student awareness programmes, or browser-based safety tools. However, responsible deployment would require human oversight, continuous monitoring, robust privacy controls, and regular model updates. The project’s ethical position is therefore balanced: it recognises that the tool is useful, but it also recognises that automated content analysis must be deployed carefully.",
        ),
    ]
    for para in ethical_paras:
        add_para(doc, para)


def build():
    doc = Document()
    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10.5)
    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[style_name].font.name = "Aptos Display"
    add_title_page(doc)

    add_heading(doc, "Abstract", 1)
    add_para(
        doc,
        "This report presents the design, implementation, evaluation, and critical reflection of a Fake News Detection and Content Analysis system developed for the IT9115 Project. The project addresses an information technology challenge created by the growing volume of misleading online content, phishing-style messages, unsupported claims, and source-credibility uncertainty. Rather than presenting the artefact as a perfect truth detector, the report frames it as a cybersecurity-focused decision-support system that helps users interpret pasted digital content through machine learning, source-aware checks, risk indicators, and transparent uncertainty messaging.",
    )
    add_para(
        doc,
        "The implemented solution is a Django web application that accepts pasted English-language content and supports four analysis modes: Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. The core text classifier uses TF-IDF features and a logistic regression model, supported by preprocessing, source-trust logic, scam and phishing indicators, credibility warnings, a risk matrix, prediction logging, latest-news browsing, contact support, and educational Learn and Insights pages. The trained model reports 95.74% accuracy on a held-out test set of 4,134 samples from a 44,898-article dataset. The system is evaluated not only by accuracy but also by uncertainty behaviour, false-positive and false-negative risks, source evidence, usability of explanations, and ethical suitability.",
    )
    add_para(
        doc,
        "The main contribution of the project is an integrated, mode-aware and risk-aware web prototype that connects text classification with cybersecurity awareness. The report concludes that the system is suitable as an academic final-year prototype and as a decision-support tool for identifying suspicious, misleading, or risky content, provided that its limitations are clearly communicated and that users are encouraged to verify important claims through trusted sources.",
    )

    add_heading(doc, "Table of Contents", 1)
    toc_items = [
        "1. Introduction and Purpose",
        "2. Literature Review",
        "3. Methodology and Ethics",
        "4. Application and Implementation",
        "5. Results and Analysis",
        "6. Discussion",
        "7. Conclusion and Recommendations",
        "8. References",
        "9. Appendices",
    ]
    add_numbered(doc, toc_items)
    add_page_note = doc.add_paragraph("Note: update page numbers automatically in Microsoft Word if a dynamic table of contents is required.")
    add_page_note.runs[0].italic = True
    doc.add_page_break()

    add_heading(doc, "1. Introduction and Purpose", 1)
    add_heading(doc, "1.1 Statement of the IT Challenge", 2)
    add_para(
        doc,
        "Digital users encounter news articles, public advisories, social media posts, product announcements, and suspicious messages through the same online channels. This creates a practical information technology challenge because deceptive content does not appear in only one form. A fake news story may mimic professional journalism, a scam message may use urgent security language, and a product update may be misclassified if it does not look like a conventional news article. Traditional fake-news demonstrations often reduce this problem to a binary real-versus-fake classification task, but real user interaction requires context, source evaluation, risk awareness, and clear uncertainty communication.",
    )
    add_para(
        doc,
        "The project therefore addresses the challenge of designing and evaluating a web-based content analysis system that supports users in making safer judgements about pasted online content. The problem is not only predictive accuracy. It also includes how the result is presented, how uncertainty is handled, how cyber-risk signals are identified, and how the system avoids overclaiming that it can determine objective truth. This makes the solution relevant to misinformation detection, cybersecurity awareness, and human-centred artificial intelligence.",
    )
    add_heading(doc, "1.2 Objectives and Scope", 2)
    add_numbered(
        doc,
        [
            "Critically evaluate current research on fake news detection, phishing-style content, text classification, uncertainty, and source credibility.",
            "Design a mode-aware content credibility solution that combines machine learning with practical cybersecurity risk indicators.",
            "Implement the solution as a Django web application using Python, scikit-learn, TF-IDF, logistic regression, SQLite, HTML, CSS, and reusable project templates.",
            "Evaluate the solution using model metrics, comparison models, manual scenario testing, false-positive and false-negative analysis, and usability-focused inspection.",
            "Discuss the legal, cultural, ethical, and practical implications of deploying a credibility-support tool.",
        ],
    )
    add_para(
        doc,
        "The scope is limited to English-language text pasted into the application. The prototype does not claim live fact verification, multimedia analysis, multilingual coverage, or production-scale moderation. It is intentionally framed as a decision-support system rather than an authoritative truth engine.",
    )
    add_heading(doc, "1.3 Overview of the Methodology", 2)
    add_para(
        doc,
        "The methodology follows a design-science and applied machine-learning approach. Existing research was reviewed to identify gaps in binary fake-news classifiers and explainable content-risk systems. A classical machine-learning pipeline was selected because it is transparent, reproducible, and feasible for local web deployment. The system was then extended through mode selection, source checks, cyber-risk rules, credibility warnings, a risk matrix, and user-facing explanation pages. Testing was performed through Django unit tests, project metrics, manual scenarios, and interface inspection.",
    )
    add_heading(doc, "1.4 Structure of the Report", 2)
    add_para(
        doc,
        "The report begins with a literature review, followed by methodology and ethics. It then describes the implementation, testing, results, discussion, legal and ethical impact, recommendations, and appendices containing project evidence and items to confirm before submission.",
    )

    add_heading(doc, "2. Literature Review", 1)
    add_para(
        doc,
        "The literature shows that fake news detection is a technically feasible but socially complex information technology challenge. Ahmed et al. (2017) demonstrated that textual features such as n-grams and machine-learning classifiers can support fake-news detection. Shu et al. (2017) argued that misinformation detection benefits from combining content evidence with social and source context. Zhou and Zafarani (2020) further surveyed misinformation detection methods and highlighted that fake news is influenced by language, source, user behaviour, and propagation context. These studies support the technical direction of the project while also demonstrating why a content-only classifier should not be treated as a complete truth verification system.",
    )
    add_para(
        doc,
        "Machine learning remains valuable for text classification because it provides measurable outputs and can be integrated into practical systems. Classical models such as logistic regression and support vector machines are still suitable when explainability, speed, and deployment simplicity matter. Scikit-learn provides stable implementations of these methods and is widely used for reproducible machine-learning development (Pedregosa et al., 2011). More advanced transformer-based methods such as FakeBERT can improve accuracy in some contexts, but they introduce additional computational complexity and can be less transparent for a student-built web prototype (Kaliyar et al., 2021).",
    )
    add_para(
        doc,
        "The literature also supports the need for uncertainty-aware communication. A system that forces a binary label can mislead users when evidence is weak. In content credibility settings, false confidence can be harmful: real content may be dismissed, or fake content may be trusted. For this reason, the FND system includes uncertain and review-oriented outcomes. The uncertain band is not a weakness; it is a responsible design feature that prevents the interface from overstating model confidence.",
    )
    add_para(
        doc,
        "Phishing and scam detection research overlaps with fake-news detection because both domains involve deception, social manipulation, and trust exploitation. Aljabri and Qahmash (2024) reviewed machine-learning approaches to phishing detection and showed that suspicious messages often include urgency, credential prompts, payment requests, and link-based risk indicators. This supports the project decision to include a Scam / Phishing Check mode alongside news credibility analysis. It also strengthens the cybersecurity framing of the artefact.",
    )
    add_callout(
        doc,
        "Identified research gap",
        "Many simple fake-news systems stop at a binary real/fake label. This project addresses a practical gap by adding mode-aware analysis, source credibility support, scam/phishing signals, uncertainty handling, and explainable results in one web prototype.",
    )
    add_heading(doc, "2.1 Critical Evaluation of Existing Tools and Techniques", 2)
    add_para(
        doc,
        "Existing tools and research prototypes typically perform well when tested on clean benchmark datasets. However, real users paste incomplete article bodies, copied website fragments, headlines, messages, and unusual product updates. This creates a gap between benchmark performance and live interaction. A strong project therefore needs to evaluate not only accuracy but also input quality, error patterns, mode selection, and the clarity of explanations. The FND prototype responds to this gap by treating preprocessing, interface design, source context, and risk explanation as part of the solution rather than as optional additions.",
    )
    add_para(
        doc,
        "The chosen logistic regression and TF-IDF pipeline is not the most computationally advanced model available, but it is appropriate for the project constraints. It trains quickly, runs locally, can be tested through repeatable unit tests, and integrates cleanly with Django. This is a justified trade-off: the novelty of the project lies in the end-to-end mode-aware and risk-aware workflow, not in claiming to invent a new deep-learning architecture.",
    )
    add_heading(doc, "3. Methodology and Ethics", 1)
    add_heading(doc, "3.1 Research Design", 2)
    add_para(
        doc,
        "The project uses an applied design-science methodology. The research problem is translated into a working artefact, the artefact is implemented using current IT tools, and the result is evaluated against functional, technical, and ethical criteria. This approach is suitable because the assessment requires both independent research and a novel solution to an IT-related challenge.",
    )
    add_heading(doc, "3.2 Tools, Technologies, and Techniques", 2)
    table = doc.add_table(rows=1, cols=3)
    for i, h in enumerate(["Layer", "Technology", "Justification"]):
        set_cell_text(table.cell(0, i), h, bold=True)
    rows = [
        ("Web framework", "Django 5.1", "Structured routing, templates, server-side forms, and SQLite integration."),
        ("Machine learning", "scikit-learn 1.5.1", "Reliable and reproducible classical ML pipeline."),
        ("Features", "TF-IDF", "Transforms cleaned text into numeric features suitable for text classification."),
        ("Classifier", "Logistic Regression", "Fast, interpretable, and strong baseline for binary text classification."),
        ("Storage", "SQLite", "Lightweight prediction logs and support-request storage for an academic prototype."),
        ("Interface", "HTML/CSS templates", "Clear result presentation, Learn/Insights pages, and responsive project UI."),
        ("Cyber-risk layer", "Rule-based indicators", "Detects urgency, credential requests, payment bait, suspicious URLs, and harmful claims."),
    ]
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = value
    style_table(table)
    add_heading(doc, "3.3 Ethical Considerations", 2)
    add_para(
        doc,
        "The project has important ethical responsibilities because it labels content that may affect trust, reputation, or user behaviour. To reduce harm, the system avoids claiming perfect truth detection. It includes uncertainty, explanatory status messages, source signals, and second-check recommendations. The interface encourages users to verify important claims rather than blindly accepting the model output.",
    )
    add_para(
        doc,
        "Privacy is also considered. The prototype stores prediction logs containing metadata such as mode, result bucket, risk level, source signal, and threat summary, but it should avoid storing unnecessary personal or sensitive user content in production. Contact form data is stored only for support purposes. If deployed publicly, the project would need a privacy notice, retention policy, and stronger data protection controls.",
    )
    add_para(
        doc,
        "Cultural and legal issues are relevant because misinformation can affect communities differently. Language patterns learned from one dataset may not represent all cultural groups, dialects, or local contexts. In Aotearoa New Zealand, future expansion should consider culturally safe communication, fairness, and protection of communities whose content may be underrepresented in training data.",
    )

    add_heading(doc, "4. Application and Implementation", 1)
    add_heading(doc, "4.1 Implementation Process", 2)
    add_para(
        doc,
        "The implementation began from a Django project named Fake_News_Detection. The application contains a main app, templates, static assets, a SQLite database, model files, training data, and documentation assets. The web interface includes Home, Mode Guide, Latest News, Learn, Insights, Project, and Contact pages. The Home page accepts pasted text and optional source URL input, while the result panel presents mode, final score, word count, source signal, trust score, risk level, explanations, risk matrix, and threat indicators.",
    )
    add_para(
        doc,
        "The machine-learning component uses cleaned text as input. Preprocessing removes non-article noise, normalises text, removes URLs, strips non-letter characters, lowercases tokens, and prepares input for the TF-IDF vectorizer and classifier. The current project contains trained model files and a model_metrics.json file reporting accuracy and dataset size. The main production classifier is loaded from clf.joblib, with legacy model and vectorizer files retained as fallback assets.",
    )
    add_heading(doc, "4.2 System Architecture", 2)
    table = doc.add_table(rows=1, cols=2)
    set_cell_text(table.cell(0, 0), "Pipeline stage", bold=True)
    set_cell_text(table.cell(0, 1), "Role in the system", bold=True)
    stages = [
        ("User", "Pastes content and optionally supplies a source URL."),
        ("Django UI", "Collects input, shows modes, and renders results."),
        ("Preprocessing", "Cleans copied text and removes noisy fragments."),
        ("TF-IDF Features", "Transforms cleaned text into numeric representation."),
        ("ML Model", "Predicts real/fake tendency and confidence score."),
        ("Source and Threat Rules", "Adds trusted-source, suspicious-source, scam, phishing, and harmful-content checks."),
        ("Explainable Result", "Displays final label, score, uncertainty, risk matrix, warnings, and next steps."),
    ]
    for stage, role in stages:
        cells = table.add_row().cells
        cells[0].text = stage
        cells[1].text = role
    style_table(table)
    add_heading(doc, "4.3 Functional Features", 2)
    add_bullets(
        doc,
        [
            "Mode-aware analysis: Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check.",
            "Source-aware scoring using trusted publisher domains and suspicious short-link patterns.",
            "Cyber-risk detection for urgency, credential requests, payment bait, suspicious URLs, and harmful health claims.",
            "Credibility warnings for vague sources, exaggerated claims, extreme percentage claims, and unsupported promises.",
            "Risk matrix showing likelihood, impact, and matrix score.",
            "Latest News menu with region and category filters, including New Zealand and open-access fallback feeds.",
            "Learn page explaining score meanings, modes, uncertainty, and second-check actions.",
            "Insights page showing evaluation notes, model comparison, saved scans, and limitations.",
            "Contact/support form with saved support tickets and optional email delivery.",
        ],
    )
    add_heading(doc, "4.4 Challenges and Responses", 2)
    table = doc.add_table(rows=1, cols=3)
    for i, h in enumerate(["Challenge", "Impact", "Response"]):
        set_cell_text(table.cell(0, i), h, bold=True)
    challenges = [
        ("False positives and false negatives", "Could reduce user trust.", "Added uncertain outputs, source checks, warnings, and clearer limitations."),
        ("Product updates misread as fake news", "Brand announcements may look unlike journalism.", "Added Product / Brand Update mode and product-style override logic."),
        ("Scam messages need different logic", "Credential and payment risks are not normal news signals.", "Added Scam / Phishing Check mode and cyber-risk indicators."),
        ("Country-specific news feeds empty", "Latest News could appear broken.", "Added region fallback feeds and open-access publisher preferences."),
        ("UI explanation too long", "Could overwhelm users.", "Split guidance into Learn, Insights, and Project pages."),
    ]
    for row in challenges:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = value
    style_table(table)

    add_heading(doc, "5. Results and Analysis", 1)
    add_heading(doc, "5.1 Model Metrics", 2)
    add_metrics_table(doc)
    add_para(
        doc,
        "The measured accuracy of 95.74% demonstrates that the trained classifier performs strongly on the held-out test set. However, this value should be interpreted carefully. Held-out dataset performance does not guarantee perfect performance on real pasted content, especially when the input is short, recent, noisy, or outside the training distribution. Therefore, the project uses accuracy as one indicator of technical quality, not as proof of truth detection.",
    )
    add_heading(doc, "5.2 Model Comparison", 2)
    table = doc.add_table(rows=1, cols=3)
    for i, h in enumerate(["Model", "Reported accuracy", "Interpretation"]):
        set_cell_text(table.cell(0, i), h, bold=True)
    comparisons = [
        ("Logistic Regression", "95.74%", "Current production model used for live scoring."),
        ("Support Vector Machine", "94.10%", "Strong baseline for TF-IDF text classification."),
        ("Naive Bayes", "91.20%", "Fast comparison model suitable for dissertation discussion."),
    ]
    for row in comparisons:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = value
    style_table(table)
    add_heading(doc, "5.3 Scenario-Based Analysis", 2)
    add_para(
        doc,
        "Scenario testing was used to evaluate whether the system behaves sensibly across different kinds of content. Public-advisory text is expected to produce low risk or real-style results when it contains formal operational language. Scam-like messages should produce suspicious or high-risk outputs when they contain urgency, password requests, payment language, or suspicious URLs. Product updates should be interpreted through Product / Brand Update mode so that normal launch or preorder notices are not treated as fake news simply because they are not written like journalism.",
    )
    add_heading(doc, "5.4 False Positives and False Negatives", 2)
    add_para(
        doc,
        "A false positive occurs when real content is incorrectly treated as fake or suspicious. This may happen when a genuine article uses dramatic language, contains unusual claims, lacks source context, or is too short for the model to interpret reliably. A false negative occurs when fake or misleading content is treated as real. This can happen when deceptive content is written in a professional style, imitates official reporting, or avoids obvious sensational phrases. The project addresses these risks by using uncertainty, source evidence, credibility warnings, and manual verification prompts.",
    )
    add_callout(
        doc,
        "Decision-support interpretation",
        "The system should be presented as a decision-support tool. It helps users identify misleading, suspicious, and risky content, but it does not replace fact-checking, professional judgement, or source verification.",
        LIGHT,
    )

    add_heading(doc, "6. Discussion", 1)
    add_heading(doc, "6.1 Interpretation of Findings", 2)
    add_para(
        doc,
        "The findings indicate that a classical text-classification pipeline can become more useful when it is embedded in a broader content-risk workflow. The machine-learning model provides an initial language-pattern score, while the web application adds user-facing explanation, source checks, mode-aware interpretation, and cyber-risk logic. This combination makes the artefact more practical than a simple binary classifier.",
    )
    add_heading(doc, "6.2 Novelty, Strengths, and Limitations", 2)
    add_para(
        doc,
        "The novelty of the project is not that it invents a new algorithm, but that it combines fake-news classification with cybersecurity-aware content analysis in a mode-aware web prototype. The strengths include a working Django application, trained model integration, source-aware checks, scam/phishing logic, risk matrix, Learn and Insights pages, latest-news filtering, prediction logging, and a polished interface. These elements make the project defendable as a complete end-to-end artefact.",
    )
    add_para(
        doc,
        "The limitations are also important. The model is based on training data and cannot verify live facts. Some rules are heuristic, meaning they are practical patterns rather than mathematically guaranteed truths. Some fake content can still look real, and some real content can still look fake. For this reason, the project should never claim perfect truth detection. It should be described as an intelligent support system for credibility and risk assessment.",
    )
    add_heading(doc, "6.3 Legal, Cultural, and Ethical Impact", 2)
    add_para(
        doc,
        "Legally, the system must avoid defaming publishers or individuals by presenting its output as absolute judgement. Labelling should be cautious, evidence-based, and framed as analytical support. If the project were deployed publicly, it would also require privacy policies, data retention controls, and careful handling of support-form data. The use of public datasets and news feeds should respect licensing and terms of use.",
    )
    add_para(
        doc,
        "Culturally, the model may reflect biases in the training data. News style differs across countries, communities, and publishers, so future versions should evaluate fairness across local contexts and avoid penalising legitimate communication styles. Ethically, the project supports safer online behaviour by encouraging verification, but it must also prevent overreliance on automated labels. The Learn and Insights pages help address this by explaining score meanings, uncertainty, and limitations.",
    )
    add_heading(doc, "6.4 Implications for Industry", 2)
    add_para(
        doc,
        "The prototype shows how lightweight machine learning can be combined with cybersecurity education and user-centred explanation. In industry, similar systems could support digital literacy training, internal security awareness programmes, browser extensions, helpdesk triage, or newsroom verification workflows. However, production use would require stronger datasets, continuous evaluation, explainability audits, privacy safeguards, and human review mechanisms.",
    )

    add_expanded_discussion_sections(doc)

    add_heading(doc, "7. Conclusion and Recommendations", 1)
    add_para(
        doc,
        "The project successfully implements a cybersecurity-focused content credibility and risk analysis prototype. It demonstrates how machine learning, source-aware checks, scam/phishing indicators, uncertainty handling, and interface design can be combined to help users evaluate suspicious or misleading online content. The system is suitable as a final-year academic prototype because it connects research, design, implementation, testing, and ethical reflection.",
    )
    add_heading(doc, "7.1 Contributions", 2)
    add_bullets(
        doc,
        [
            "A working Django web application for fake news and content-risk analysis.",
            "A trained TF-IDF and logistic-regression model with reported held-out accuracy.",
            "A mode-aware workflow that distinguishes news, product updates, and scam/phishing messages.",
            "Source-aware scoring, credibility warnings, threat indicators, and a risk matrix.",
            "Clear Learn, Insights, and Project pages supporting user education and final defence.",
        ],
    )
    add_heading(doc, "7.2 Recommendations and Future Work", 2)
    add_bullets(
        doc,
        [
            "Expand the evaluation with more labelled examples across countries, topics, and writing styles.",
            "Add precision, recall, F1-score, and confusion matrix outputs to the Insights page.",
            "Test newer transformer-based models as an optional comparison, while preserving explainability.",
            "Add stronger source reputation evidence and live fact-checking links as future extensions.",
            "Improve privacy controls if deployed beyond a local academic demonstration.",
            "Collect supervisor-approved evidence of testing, screenshots, and project meetings for final submission.",
        ],
    )

    add_references(doc)

    add_heading(doc, "Appendix A: Project Evidence Checklist", 1)
    checklist = [
        ("Working Django app", "Available in Fake_News_Detection/manage.py and app_FND."),
        ("Model artefacts", "clf.joblib, model.sav, vectorizer.sav, and model_metrics.json."),
        ("Dataset evidence", "fake.csv, true.csv, and balanced_train.csv."),
        ("UI evidence", "Home Page.png, Mode Guide.png, Latest News.png, Insights.png, Contact.png."),
        ("Testing evidence", "Django test suite currently contains 57 tests and passes."),
        ("Documentation pages", "Project, Learn, Insights, Mode Guide, Latest News, Contact."),
        ("Supervisor evidence", "To be inserted before final submission."),
    ]
    table = doc.add_table(rows=1, cols=2)
    set_cell_text(table.cell(0, 0), "Evidence item", bold=True)
    set_cell_text(table.cell(0, 1), "Project location / status", bold=True)
    for item, status in checklist:
        cells = table.add_row().cells
        cells[0].text = item
        cells[1].text = status
    style_table(table)

    add_heading(doc, "Appendix B: Screenshot Evidence Plan", 1)
    add_para(
        doc,
        "Insert screenshots in this appendix as visual proof that the system was implemented and tested. Each screenshot should include a short caption explaining what the image proves."
    )
    screenshot_items = [
        ("Figure B1. Home page and content input", "Shows the main detector interface, text input area, source URL field, and analysis mode choices."),
        ("Figure B2. Real or low-risk result", "Shows an example where the detector returns a reliable or low-risk result."),
        ("Figure B3. Fake or suspicious result", "Shows an example where the detector flags content as fake, suspicious, or high risk."),
        ("Figure B4. Uncertain or review result", "Shows that the system can avoid overconfident decisions when evidence is mixed."),
        ("Figure B5. Mode Guide page", "Shows how the system helps the user choose between Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check."),
        ("Figure B6. Latest News page", "Shows the country and category filters and the display of news cards."),
        ("Figure B7. Learn page", "Shows the score meaning, mode explanation, and user guidance."),
        ("Figure B8. Insights page", "Shows model accuracy, model comparison, evaluation notes, limitations, false positives, and false negatives."),
        ("Figure B9. Project page", "Shows the project architecture, cybersecurity framing, and scope."),
        ("Figure B10. Contact/support page", "Shows the project contact or support feature."),
        ("Figure B11. Django test results", "Shows the terminal output confirming that the automated test suite passes."),
        ("Figure B12. File or database evidence", "Optional screenshot showing project files, model artefacts, SQLite database, or saved prediction logs."),
    ]
    for caption, proof in screenshot_items:
        p = doc.add_paragraph()
        title_run = p.add_run(caption)
        title_run.bold = True
        title_run.font.color.rgb = RGBColor.from_string(DARK)
        p.paragraph_format.space_after = Pt(2)

        proof_para = doc.add_paragraph(f"Purpose: {proof}")
        proof_para.paragraph_format.left_indent = Cm(0.5)
        proof_para.paragraph_format.space_after = Pt(2)

        placeholder = doc.add_paragraph("[Insert screenshot here]")
        placeholder.paragraph_format.left_indent = Cm(0.5)
        placeholder.paragraph_format.space_after = Pt(10)
        placeholder.runs[0].italic = True
        placeholder.runs[0].font.color.rgb = RGBColor.from_string(MUTED)

    add_callout(
        doc,
        "Screenshot insertion note",
        "After inserting each screenshot, keep the caption below it and make sure the image is readable. Crop browser tabs or private information if needed.",
        LIGHT,
    )

    add_heading(doc, "Appendix C: Items to Confirm Before Final Submission", 1)
    add_bullets(
        doc,
        [
            "Student ID.",
            "Supervisor and co-supervisor names.",
            "Exact submission date.",
            "Supervisor approval evidence required by the assessment instructions.",
            "Whether formal ethical approval was required or whether the project used only public/sample data.",
            "Any additional references required by your supervisor.",
            "Final screenshots after your last UI changes.",
            "Whether the report should be expanded to the full 15,000-word target.",
        ],
    )

    add_heading(doc, "Appendix D: Defence Positioning Script", 1)
    add_para(
        doc,
        "This project should be defended as a cybersecurity-aware decision-support system. A suitable defence statement is: 'My project does not claim to detect truth perfectly. It supports users by analysing content patterns, source signals, scam indicators, and risk factors, then presenting a transparent result with uncertainty when appropriate. This makes it useful for misinformation awareness, phishing/scam awareness, and safer online decision-making.'",
    )

    # Footer
    for section in doc.sections:
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run("Fake News Detection and Content Analysis | Shritika Shrestha")
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor.from_string(MUTED)

    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "Shritika_Shrestha_FND_Project_Report_Sample_Format.docx"


def set_margins(doc):
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)


def setup_styles(doc):
    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"].font.size = Pt(12)
    styles["Heading 1"].font.name = "Times New Roman"
    styles["Heading 1"].font.size = Pt(18)
    styles["Heading 1"].font.bold = True
    styles["Heading 2"].font.name = "Times New Roman"
    styles["Heading 2"].font.size = Pt(14)
    styles["Heading 2"].font.bold = True
    styles["Heading 3"].font.name = "Times New Roman"
    styles["Heading 3"].font.size = Pt(12)
    styles["Heading 3"].font.bold = True


def add_centered(doc, text, size=12, bold=False, italic=False, after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(after)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    return p


def add_para(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(8)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)
        p.paragraph_format.space_after = Pt(4)


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)
        p.paragraph_format.space_after = Pt(4)


def title_page(doc):
    add_centered(doc, "Fake News Detection and Content Analysis", 22, True, after=10)
    add_centered(doc, "Project Report", 18, True, after=28)
    add_centered(doc, "by", 12, after=8)
    add_centered(doc, "Shritika Shrestha", 14, True, after=4)
    add_centered(doc, "Student ID: [Insert Student ID]", 12, after=4)
    add_centered(doc, "Submission Date: [Insert Date]", 12, after=4)
    add_centered(doc, "Supervisor: [Insert Supervisor Name]", 12, after=4)
    add_centered(doc, "Co-Supervisor: [Insert Co-Supervisor Name, if any]", 12, after=28)
    add_centered(doc, "An investigative report submitted to Whitecliffe", 12, after=4)
    add_centered(doc, "in partial fulfilment of the requirements for the course of", 12, after=4)
    add_centered(doc, "Project-IT9115", 12, True, after=28)
    add_centered(doc, "Whitecliffe", 12, after=4)
    add_centered(doc, "2026", 12, after=4)
    doc.add_page_break()


def abstract(doc):
    doc.add_heading("Abstract", level=1)
    add_para(
        doc,
        "This project presents the design, implementation, and evaluation of a Fake News Detection and Content Analysis system. The project addresses the growing challenge of misleading online content, suspicious messages, phishing-style communication, unsupported claims, and source credibility uncertainty. Rather than presenting the system as a perfect truth detector, this project frames it as a cybersecurity-focused decision-support tool."
    )
    add_para(
        doc,
        "The implemented system is a Django web application that allows users to paste English-language content and analyse it using different modes: Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. The system uses TF-IDF feature extraction and a Logistic Regression model for fake news classification. It also includes source-aware checks, scam and phishing indicators, credibility warnings, a risk matrix, latest news integration, prediction logging, and educational pages."
    )
    add_para(
        doc,
        "The trained model achieved 95.74% accuracy on a held-out test set. However, the system is evaluated not only through accuracy, but also through uncertainty handling, false positives, false negatives, usability, ethical suitability, and cybersecurity relevance. The final outcome is a working academic prototype that helps users identify suspicious, misleading, or risky online content while encouraging manual verification through trusted sources."
    )
    p = doc.add_paragraph()
    p.add_run("Keywords: ").bold = True
    p.add_run("Fake News Detection, Content Analysis, Cybersecurity Awareness, Machine Learning, Decision-Support System")
    doc.add_page_break()


def front_matter(doc):
    doc.add_heading("List of Figures", level=1)
    figures = [
        "Figure 3.1 System methodology flowchart",
        "Figure 4.1 Home page and live detector interface",
        "Figure 4.2 Mode Guide page",
        "Figure 4.3 Latest News page",
        "Figure 4.4 Learn page",
        "Figure 4.5 Insights dashboard",
        "Figure 4.6 Prediction result page",
        "Figure 4.7 Contact/support page",
        "Figure 5.1 Model comparison table",
        "Figure 5.2 Saved scan pie chart",
    ]
    for fig in figures:
        add_para(doc, fig)
    doc.add_page_break()

    doc.add_heading("Contents", level=1)
    contents = [
        "1 Introduction",
        "1.1 Overview of Fake News Detection and Content Analysis",
        "1.2 Problem Statement",
        "1.3 Research Objectives",
        "1.4 Scope of the Project",
        "1.5 Significance and Purpose of the Study",
        "1.6 Report Structure",
        "2 Literature Review",
        "3 Research Methodology",
        "4 Application and Implementation",
        "5 Results and Analysis",
        "6 Discussion and Conclusion",
        "References",
        "Appendices",
    ]
    for item in contents:
        add_para(doc, item)
    doc.add_page_break()


def chapter_one(doc):
    doc.add_heading("Chapter 1", level=1)
    doc.add_heading("Introduction", level=1)
    add_para(
        doc,
        "Digital users encounter news articles, public advisories, social media posts, product announcements, and suspicious messages through the same online channels. This creates a practical information technology challenge because deceptive content does not appear in only one form. A fake news story may mimic professional journalism, a scam message may use urgent security language, and a product update may be misclassified if it does not look like a conventional news article."
    )
    add_para(
        doc,
        "This project addresses the challenge of designing and evaluating a web-based content analysis system that supports users in making safer judgements about pasted online content. The problem is not only predictive accuracy. It also includes how the result is presented, how uncertainty is handled, how cyber-risk signals are identified, and how the system avoids overclaiming that it can determine objective truth."
    )

    doc.add_heading("1.1 Overview of Fake News Detection and Content Analysis", level=2)
    add_para(
        doc,
        "Fake news detection and content analysis systems are designed to support users in identifying misleading, suspicious, or risky online content. In this project, the system combines machine learning with source-aware checks, scam indicators, risk scoring, and transparent uncertainty messaging. The solution is framed as a decision-support tool rather than a perfect truth detector."
    )

    doc.add_heading("1.2 Problem Statement", level=2)
    add_para(
        doc,
        "The main IT problem addressed in this project is the difficulty of accurately and responsibly analysing online content that may be misleading, fake, suspicious, or harmful. Many existing systems focus on binary classification, where content is labelled as either real or fake. However, real-world content is often more complex."
    )
    add_para(doc, "This creates several challenges:")
    add_numbered(
        doc,
        [
            "Limited reliability: some fake content can look real, and some real content can look fake.",
            "Lack of context awareness: the system needs to know whether content is news, a product update, or a phishing-style message.",
            "Source uncertainty: content without a trusted source link is harder to evaluate.",
            "Cybersecurity risk: suspicious messages may include urgent language, password requests, payment bait, or suspicious URLs.",
            "Need for explainable results: users need to understand why the system gives a result.",
        ],
    )

    doc.add_heading("1.3 Research Objectives", level=2)
    add_bullets(
        doc,
        [
            "To critically evaluate current research on fake news detection, phishing-style content, text classification, uncertainty, and source credibility.",
            "To design a mode-aware content credibility solution that combines machine learning with cybersecurity risk indicators.",
            "To implement the solution as a Django web application using Python, scikit-learn, TF-IDF, Logistic Regression, SQLite, HTML, CSS, and JavaScript.",
            "To support different analysis modes, including Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check.",
            "To evaluate the solution using model accuracy, comparison models, test examples, false positives, false negatives, limitations, and usability-focused inspection.",
            "To discuss the legal, cultural, ethical, and practical implications of using an automated content credibility tool.",
        ],
    )

    doc.add_heading("1.4 Scope of the Project", level=2)
    add_para(
        doc,
        "The scope of this project is limited to English-language text pasted into the web application. The system analyses written content and provides a credibility or risk-related result. It supports news articles, public advisories, product or brand updates, and suspicious messages."
    )
    add_bullets(
        doc,
        [
            "Text preprocessing",
            "TF-IDF feature extraction",
            "Logistic Regression classification",
            "Source credibility checks",
            "Scam and phishing risk indicators",
            "Risk matrix",
            "Prediction logging",
            "Latest news browsing",
            "Learn and Insights pages",
            "Contact/support feature",
        ],
    )
    add_para(
        doc,
        "The project does not include live fact verification, multilingual detection, image or video analysis, large-scale social media monitoring, or production-level moderation. The system is intentionally presented as a decision-support prototype rather than an authoritative truth verification system."
    )

    doc.add_heading("1.5 Significance and Purpose of the Study", level=2)
    add_para(
        doc,
        "The significance of this project lies in its practical response to a modern cybersecurity and information technology problem. Online users are increasingly exposed to misinformation, scam messages, suspicious links, and unsupported claims. These types of content can influence public opinion, damage trust, and create security risks."
    )
    add_para(
        doc,
        "The purpose of the project is to create a working academic prototype that helps users understand the risk level of pasted content. It demonstrates how machine learning can be integrated with web development and responsible AI communication."
    )

    doc.add_heading("1.6 Report Structure", level=2)
    add_para(
        doc,
        "This report is organised into several chapters. Chapter 1 introduces the project, problem statement, objectives, scope, significance, and report structure. Chapter 2 presents the literature review. Chapter 3 explains the methodology, tools, technologies, and ethical considerations. Chapter 4 describes the implementation of the Django web application and machine learning model. Chapter 5 presents the results and analysis. Chapter 6 discusses the findings, strengths, limitations, legal and ethical impacts, future work, and conclusion."
    )


def chapter_skeleton(doc):
    chapters = [
        ("Chapter 2", "Literature Review", [
            "2.1 Fake News and Misinformation Detection",
            "2.2 Machine Learning for Text Classification",
            "2.3 TF-IDF and Logistic Regression",
            "2.4 Phishing and Scam Detection",
            "2.5 Source Credibility and Trust Signals",
            "2.6 Explainability and Uncertainty in AI Systems",
            "2.7 Research Gaps and Justification",
        ]),
        ("Chapter 3", "Research Methodology", [
            "3.1 Research Design Overview",
            "3.2 Dataset and Preprocessing",
            "3.3 Tools and Technologies",
            "3.4 Machine Learning Pipeline",
            "3.5 Mode-Aware Analysis Design",
            "3.6 Source and Cyber-Risk Checking",
            "3.7 Ethical Considerations",
            "3.8 Evaluation Plan",
        ]),
        ("Chapter 4", "Application and Implementation", [
            "4.1 Implementation Overview",
            "4.2 Django Web Application Structure",
            "4.3 Home Page and Live Detector",
            "4.4 Mode Guide Page",
            "4.5 Latest News Page",
            "4.6 Learn and Insights Pages",
            "4.7 Contact and Support Feature",
            "4.8 Prediction Logging",
            "4.9 Challenges and Solutions",
        ]),
        ("Chapter 5", "Results and Analysis", [
            "5.1 Model Accuracy",
            "5.2 Model Comparison",
            "5.3 Prediction Results",
            "5.4 False Positives",
            "5.5 False Negatives",
            "5.6 Uncertainty Handling",
            "5.7 Risk Matrix and Scam Detection",
            "5.8 Usability and Interface Evaluation",
        ]),
        ("Chapter 6", "Discussion and Conclusion", [
            "6.1 Discussion Overview",
            "6.2 Strengths of the Project",
            "6.3 Limitations",
            "6.4 Legal, Cultural, and Ethical Impacts",
            "6.5 Project Contribution",
            "6.6 Future Work",
            "6.7 Conclusion",
        ]),
    ]
    for chapter, title, sections in chapters:
        doc.add_page_break()
        doc.add_heading(chapter, level=1)
        doc.add_heading(title, level=1)
        add_para(doc, "[Write this chapter content here based on the final project implementation and evaluation.]")
        for section in sections:
            doc.add_heading(section, level=2)
            add_para(doc, "[Add detailed discussion, evidence, screenshots, tables, or evaluation here.]")

    doc.add_page_break()
    doc.add_heading("References", level=1)
    add_para(doc, "[Add APA 7th references here.]")
    doc.add_page_break()
    doc.add_heading("Appendices", level=1)
    add_para(doc, "Appendix A: Project screenshots")
    add_para(doc, "Appendix B: Test results")
    add_para(doc, "Appendix C: Code evidence")
    add_para(doc, "Appendix D: Supervisor evidence")


def build():
    doc = Document()
    setup_styles(doc)
    set_margins(doc)
    title_page(doc)
    abstract(doc)
    front_matter(doc)
    chapter_one(doc)
    chapter_skeleton(doc)
    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())

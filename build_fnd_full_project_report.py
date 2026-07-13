from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "Shritika_Shrestha_FND_Full_Project_Report.docx"


DARK = "10233A"
HEADER = "EAF3F1"


def setup_doc(doc):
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
    return p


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


def style_table(table):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for p in cell.paragraphs:
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)
        if row_index == 0:
            for cell in row.cells:
                shade(cell, HEADER)
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.bold = True


def table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    for i, h in enumerate(headers):
        t.cell(0, i).text = h
    for row in rows:
        cells = t.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = str(value)
    style_table(t)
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


def abstract(doc):
    doc.add_heading("Abstract", 1)
    para(doc, "This project presents the design, implementation, evaluation, and critical reflection of a Fake News Detection and Content Analysis system. The project addresses a practical information technology challenge created by misleading online content, phishing-style communication, unsupported claims, and uncertainty around source credibility. Rather than presenting the artefact as a perfect truth detector, this report frames the system as a cybersecurity-focused decision-support tool that helps users interpret pasted online content through machine learning, source-aware checks, risk indicators, and transparent uncertainty messaging.")
    para(doc, "The implemented solution is a Django web application that accepts English-language pasted text and supports four analysis modes: Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. The core text classifier uses TF-IDF feature extraction and a Logistic Regression model. This machine-learning component is supported by preprocessing, source-trust logic, scam and phishing indicators, credibility warnings, risk matrix scoring, prediction logging, latest-news browsing, contact support, and educational Learn and Insights pages.")
    para(doc, "The trained model reports 95.74% accuracy on a held-out test set of 4,134 samples from a 44,898-article dataset. The project is evaluated not only through model accuracy, but also through uncertainty behaviour, false-positive and false-negative risks, source evidence, usability of explanations, ethical suitability, and cybersecurity relevance. The main contribution of the project is an integrated, mode-aware and risk-aware web prototype that connects text classification with cybersecurity awareness. The report concludes that the system is suitable as an academic final-year prototype and as a decision-support tool for identifying suspicious, misleading, or risky content, provided that users are encouraged to verify important claims through trusted sources.")
    p = doc.add_paragraph()
    p.add_run("Keywords: ").bold = True
    p.add_run("Fake News Detection, Content Analysis, Cybersecurity Awareness, Machine Learning, Decision-Support System")
    doc.add_page_break()


def front_matter(doc):
    doc.add_heading("List of Figures", 1)
    for fig in [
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
    para(doc, "Digital users encounter news articles, public advisories, social media posts, product announcements, and suspicious messages through the same online channels. This creates a practical information technology challenge because deceptive content does not appear in only one form. A fake news story may mimic professional journalism, a scam message may use urgent security language, and a product update may be misclassified if it does not look like a conventional news article. Traditional fake-news demonstrations often reduce this problem to a binary real-versus-fake classification task, but real user interaction requires context, source evaluation, risk awareness, and clear uncertainty communication.")
    para(doc, "The project therefore addresses the challenge of designing and evaluating a web-based content analysis system that supports users in making safer judgements about pasted online content. The problem is not only predictive accuracy. It also includes how the result is presented, how uncertainty is handled, how cyber-risk signals are identified, and how the system avoids overclaiming that it can determine objective truth. This makes the solution relevant to misinformation detection, cybersecurity awareness, and human-centred artificial intelligence.")
    doc.add_heading("1.1 Overview of Fake News Detection and Content Analysis", 2)
    para(doc, "Fake news detection and content analysis systems are designed to support users in identifying misleading, suspicious, or risky online content. In this project, content analysis is treated as a broad process that includes fake-news classification, source credibility checking, scam and phishing risk identification, and user guidance. This wider framing is important because online deception can appear as formal journalism, emotional misinformation, harmful claims, suspicious links, or urgent account messages.")
    para(doc, "The developed system combines machine learning and rule-based cybersecurity indicators. The machine-learning model analyses language patterns and estimates whether text resembles real or fake news examples. The supporting rules check for suspicious sources, urgent language, password requests, payment bait, harmful health claims, and other warning signs. Together, these components form a decision-support system that helps users slow down and verify content before trusting or sharing it.")
    doc.add_heading("1.2 Problem Statement", 2)
    para(doc, "The main IT problem addressed in this project is the difficulty of accurately and responsibly analysing online content that may be misleading, fake, suspicious, or harmful. Many existing fake news detection systems focus mainly on binary classification, where content is labelled as either real or fake. However, real-world content is often more complex than this.")
    para(doc, "For example, a fake article may look professional and appear real to the model. A real article may use emotional or unusual wording and appear fake. A scam message may not look like a news article at all, but it may still create cybersecurity risk by asking users to click links, verify passwords, or provide payment details. Product or brand updates may also be misclassified if the system expects all content to look like journalism.")
    para(doc, "This creates several challenges:")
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
    para(doc, "The scope of this project is limited to English-language text pasted into the web application. The system analyses written content and provides a credibility or risk-related result. It supports news articles, public advisories, product or brand updates, and suspicious messages.")
    bullets(doc, ["Text preprocessing", "TF-IDF feature extraction", "Logistic Regression classification", "Source credibility checks", "Scam and phishing risk indicators", "Risk matrix", "Prediction logging", "Latest news browsing", "Learn and Insights pages", "Contact/support feature"])
    para(doc, "The project does not include live fact verification, multilingual detection, image or video analysis, large-scale social media monitoring, or production-level moderation. The system is intentionally presented as a decision-support prototype rather than an authoritative truth verification system.")
    doc.add_heading("1.5 Significance and Purpose of the Study", 2)
    para(doc, "The significance of this project lies in its practical response to a modern cybersecurity and information technology problem. Online users are increasingly exposed to misinformation, scam messages, suspicious links, and unsupported claims. These types of content can influence public opinion, damage trust, and create security risks. A system that helps users evaluate suspicious content can support safer online behaviour and digital literacy.")
    para(doc, "The purpose of the project is to create a working academic prototype that helps users understand the risk level of pasted content. It also demonstrates how machine learning can be integrated with web development and responsible AI communication. The project supports safer online decision-making by encouraging users to verify suspicious content before trusting or sharing it.")
    doc.add_heading("1.6 Report Structure", 2)
    para(doc, "This report is organised into several chapters. Chapter 1 introduces the project, the problem statement, objectives, scope, significance, and report structure. Chapter 2 presents the literature review and critically evaluates existing research on fake news detection, text classification, phishing detection, source credibility, and uncertainty. Chapter 3 explains the methodology, tools, technologies, and ethical considerations. Chapter 4 describes the implementation of the Django web application and machine learning model. Chapter 5 presents the results and analysis, including model accuracy, testing, false positives, false negatives, and limitations. Chapter 6 discusses the findings, novelty, strengths, limitations, legal, cultural, and ethical impacts, future work, and conclusion.")


def chapter2(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 2", 1)
    doc.add_heading("Literature Review", 1)
    para(doc, "This chapter critically reviews the research areas that inform the development of the Fake News Detection and Content Analysis system. The review focuses on fake news and misinformation detection, machine learning for text classification, TF-IDF and Logistic Regression, phishing and scam detection, source credibility, explainability, and uncertainty. These areas are important because the project does not only classify text; it also provides a cybersecurity-aware decision-support workflow.")
    doc.add_heading("2.1 Fake News and Misinformation Detection", 2)
    para(doc, "Fake news detection has become an important research area because misinformation can spread quickly through digital platforms and influence public understanding, health decisions, political opinions, and personal safety. Research shows that fake news can be detected through language patterns, writing style, source behaviour, and contextual information. However, fake news is difficult to identify perfectly because deceptive content can be written in a professional style and real content can sometimes appear emotional or unusual.")
    para(doc, "A key limitation of many fake news detection systems is their reliance on binary classification. A binary system may label content as real or fake, but it does not always explain why the decision was made or whether the model is uncertain. This is a serious limitation because users may treat a model result as final truth. The literature therefore supports the need for uncertainty-aware and explainable systems that provide decision support rather than absolute judgement.")
    doc.add_heading("2.2 Machine Learning for Text Classification", 2)
    para(doc, "Machine learning is widely used for text classification because it can learn patterns from labelled examples and apply those patterns to new text. In fake news detection, supervised learning models are trained on real and fake news datasets. Once trained, the model can estimate whether new content is closer to real or fake examples. Common algorithms include Logistic Regression, Support Vector Machine, Naive Bayes, and more advanced deep learning models.")
    para(doc, "For this project, classical machine learning was selected because it is transparent, fast, reproducible, and suitable for local deployment in a Django web application. Logistic Regression is especially useful because it can work effectively with TF-IDF text features and produce probability-style outputs that can be converted into confidence scores. This makes it easier to explain the system during project defence.")
    doc.add_heading("2.3 TF-IDF and Logistic Regression", 2)
    para(doc, "TF-IDF stands for Term Frequency-Inverse Document Frequency. It converts text into numerical features by measuring how important a word is in a document compared with the wider dataset. Words that appear frequently in a particular document but are not common everywhere receive stronger importance. This helps the classifier focus on meaningful terms rather than only counting common words.")
    para(doc, "Logistic Regression is then used to classify the TF-IDF feature representation. Although the algorithm is mathematically simple compared with deep learning models, it is reliable for text classification and provides a strong baseline. In this project, Logistic Regression achieved 95.74% accuracy on the held-out test set, outperforming the comparison models included in the project dashboard.")
    doc.add_heading("2.4 Phishing and Scam Detection", 2)
    para(doc, "Phishing and scam messages are related to fake news because they also use deception and trust manipulation. However, phishing content often has different signals from news articles. It may contain urgent language, password requests, login links, account suspension warnings, payment requests, gift card demands, cryptocurrency terms, or impersonation of support teams. These indicators are important from a cybersecurity perspective because they can lead to credential theft or financial loss.")
    para(doc, "The project includes a Scam / Phishing Check mode to address this issue. This mode does not rely only on the fake news classifier. It also checks cyber-risk indicators and classifies high-risk messages as suspicious or review-worthy. This strengthens the project because it connects misinformation detection with practical cybersecurity awareness.")
    doc.add_heading("2.5 Source Credibility and Trust Signals", 2)
    para(doc, "Source credibility is an important part of online content evaluation. A trusted publisher link can support a result, while an unknown source or suspicious short link may require more caution. However, source checking must also be handled carefully. A trusted source does not automatically prove that every claim is true, and an unknown source does not automatically prove that content is fake.")
    para(doc, "In this project, source credibility is used as supporting evidence. The system recognises trusted publishers such as BBC, Reuters, AP, CNN, NPR, The Guardian, and The New York Times. It also detects suspicious shortened domains such as bit.ly, tinyurl.com, t.co, and similar patterns. These source signals are used to support the final decision without replacing manual verification.")
    doc.add_heading("2.6 Explainability and Uncertainty in AI Systems", 2)
    para(doc, "Explainability is important because users should understand the reason behind an automated result. A system that simply displays Real or Fake may be easy to use but can be risky if it hides uncertainty. In credibility analysis, uncertainty is not a failure; it is a responsible response when the evidence is mixed or weak.")
    para(doc, "The FND system includes uncertain results, credibility warnings, source-signal explanations, risk levels, and Learn and Insights pages. These features help users interpret the output responsibly. The system is intentionally presented as a decision-support tool rather than a perfect truth detector.")
    doc.add_heading("2.7 Research Gaps and Justification", 2)
    para(doc, "The key research gap addressed by this project is the lack of context-aware and risk-aware workflows in simple fake news detection systems. Many systems focus only on model accuracy and binary labels. They do not always support product updates, phishing-style messages, source checks, uncertainty, or user education. This project responds to that gap by combining machine learning with mode-aware analysis, cybersecurity indicators, source credibility support, and explanation-focused interface design.")


def chapter3(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 3", 1)
    doc.add_heading("Research Methodology", 1)
    para(doc, "This chapter explains the research design, dataset preparation, tools, techniques, ethical considerations, and evaluation plan used in the project. The methodology follows an applied design-science approach because the project produces a working IT artefact and evaluates it through technical and practical criteria.")
    doc.add_heading("3.1 Research Design Overview", 2)
    para(doc, "The research design combines literature review, system design, machine-learning implementation, web application development, testing, and evaluation. The project begins with identifying the limitations of binary fake news classifiers. It then designs a mode-aware solution that can handle news credibility, product updates, and scam/phishing messages. The final system is evaluated through accuracy, comparison models, manual examples, false positive and false negative discussion, and interface review.")
    doc.add_heading("3.2 Dataset and Preprocessing", 2)
    para(doc, "The project uses real and fake news datasets stored in the project directory. The dataset contains 44,898 total articles, including 21,417 real articles and 23,481 fake articles. A held-out test set of 4,134 samples is used to evaluate the model. The preprocessing stage cleans the text before classification. This includes removing noise, lowering text case, removing URLs and symbols, and preparing the text for TF-IDF vectorisation.")
    para(doc, "Preprocessing is important because users may paste content copied from web pages, including extra links, headings, side notes, or unrelated lines. Cleaning the text improves the quality of the input before it reaches the classifier.")
    doc.add_heading("3.3 Tools and Technologies", 2)
    table(doc, ["Category", "Tools used", "Purpose"], [
        ["Frontend", "HTML, CSS, JavaScript, Django templates", "User interface, forms, result cards, dashboard, and page layout"],
        ["Backend", "Python, Django", "Routing, form handling, prediction logic, latest news, and contact support"],
        ["Database", "SQLite", "Stores prediction logs and support requests"],
        ["Machine Learning", "scikit-learn, TF-IDF, Logistic Regression, joblib", "Text feature extraction, classification, and model loading"],
        ["External Service", "NewsAPI", "Fetches latest news by country and category"],
        ["Email", "Gmail SMTP", "Sends support form messages when configured"],
    ])
    doc.add_heading("3.4 Machine Learning Pipeline", 2)
    para(doc, "The machine-learning pipeline follows a clear sequence. First, user text is cleaned. Second, the cleaned text is converted into numerical features using TF-IDF. Third, the trained Logistic Regression model predicts whether the content looks closer to real or fake examples. Fourth, the model score is combined with source and risk signals before the final result is displayed.")
    doc.add_heading("3.5 Mode-Aware Analysis Design", 2)
    para(doc, "The system includes four modes. Auto Detect allows the application to choose the most suitable mode based on the writing style. News Credibility is used for news articles, reports, and public statements. Product / Brand Update is used for company announcements, launch notes, preorder updates, and customer notices. Scam / Phishing Check is used for suspicious emails, urgent messages, links, account warnings, payment requests, and credential-harvesting attempts.")
    doc.add_heading("3.6 Source and Cyber-Risk Checking", 2)
    para(doc, "The source-checking component evaluates whether a source is trusted, suspicious, or unknown. Trusted source signals can support a reliable result, while suspicious shortened links can reduce trust. The cyber-risk component checks for urgency, credential requests, payment bait, suspicious URLs, impersonation, and harmful health claims. These checks make the system more suitable for cybersecurity-aware content analysis.")
    doc.add_heading("3.7 Ethical Considerations", 2)
    para(doc, "The system must avoid overclaiming that it can determine absolute truth. Incorrect labels may affect user trust or cause users to ignore valid information. To reduce this risk, the system includes uncertain results, explanation notes, limitations, and second-check recommendations. The project also considers privacy because support requests and prediction logs are stored in the database. If deployed publicly, the system would require a privacy statement and stronger data protection controls.")
    doc.add_heading("3.8 Evaluation Plan", 2)
    para(doc, "The evaluation plan includes model accuracy, model comparison, manual test examples, false positive and false negative discussion, uncertainty analysis, risk matrix behaviour, and interface inspection. The Django test suite is also used to confirm important application features such as input validation, source checking, contact form handling, latest news filtering, Learn page content, Insights dashboard, and result display.")


def chapter4(doc):
    doc.add_page_break()
    doc.add_heading("Chapter 4", 1)
    doc.add_heading("Application and Implementation", 1)
    para(doc, "This chapter describes how the Fake News Detection and Content Analysis system was implemented as a Django web application. The implementation includes frontend pages, backend views, machine-learning model loading, database logging, latest-news fetching, and support-form handling.")
    doc.add_heading("4.1 Implementation Overview", 2)
    para(doc, "The project is stored in the Fake_News_Detection directory. The Django application includes app_FND for views, models, routes, tests, and application logic. The config directory contains Django settings and project URLs. The templates directory contains pages such as Home, Mode Guide, Latest News, Learn, Insights, Project, and Contact. The static directory contains CSS and images. The FND directory stores model files, vectorizers, datasets, and model metrics.")
    doc.add_heading("4.2 Django Web Application Structure", 2)
    para(doc, "The backend uses Django views to process requests. The home view handles text submission, prediction, source checking, risk scoring, and result rendering. The latest_news view reads selected country and category parameters, fetches articles through NewsAPI, filters premium content, and displays the remaining articles. The contact view saves support requests and sends email when SMTP is configured.")
    doc.add_heading("4.3 Home Page and Live Detector", 2)
    para(doc, "The Home page is the main working area of the project. Users paste content, optionally add a source URL, choose an analysis mode, and click View Result. The system then cleans the text, applies the machine-learning model, checks source and cyber-risk indicators, and displays an explainable result. The page also contains quick tips, mode guidance, starter examples, live graph indicators, and footer metrics.")
    doc.add_heading("4.4 Mode Guide Page", 2)
    para(doc, "The Mode Guide page helps users choose the correct analysis mode before running the detector. Users can paste content and receive a suggested mode. The page also explains the purpose of Auto Detect, News Credibility, Product / Brand Update, and Scam / Phishing Check. This feature improves usability because users may not know what category their pasted content belongs to.")
    doc.add_heading("4.5 Latest News Page", 2)
    para(doc, "The Latest News page uses NewsAPI to fetch live headlines based on selected region and category. The Django backend sends an HTTP request using the configured API key and receives article data in JSON format. The app extracts article title, source, description, image, URL, and published date. It also filters premium or paywalled articles and includes fallback open-access sources for regions such as New Zealand and Australia.")
    doc.add_heading("4.6 Learn and Insights Pages", 2)
    para(doc, "The Learn page explains how to interpret the final score, how to use modes, why uncertainty appears, and what to do when Fake or Suspicious results appear. The Insights page provides academic and evaluation-focused information, including model accuracy, dashboard cards, pie chart distribution, model comparison, algorithm flow, false positives, false negatives, limitations, and saved scan logs.")
    doc.add_heading("4.7 Contact and Support Feature", 2)
    para(doc, "The Contact page allows visitors to submit support requests. The system saves each request with a ticket number. If SMTP is configured correctly, the system sends the support request to the receiver email address. This feature demonstrates database use, form handling, email configuration, and user support functionality.")
    doc.add_heading("4.8 Prediction Logging", 2)
    para(doc, "Prediction results are saved in the SQLite database using the PredictionLog model. Stored fields include analysis mode, result bucket, confidence score, source signal, source URL, risk level, threat summary, and created date. These logs support the Insights dashboard and help demonstrate system testing activity.")
    doc.add_heading("4.9 Challenges and Solutions", 2)
    table(doc, ["Challenge", "Response"], [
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
    table(doc, ["Model", "Accuracy", "Use in project"], [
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


def references_and_appendices(doc):
    doc.add_page_break()
    doc.add_heading("References", 1)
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
        p.paragraph_format.left_indent = Cm(1)
        p.paragraph_format.first_line_indent = Cm(-1)
        p.paragraph_format.space_after = Pt(6)
    doc.add_page_break()
    doc.add_heading("Appendices", 1)
    doc.add_heading("Appendix A: Project Screenshots", 2)
    for fig in ["Home page and content input", "Prediction result page", "Mode Guide page", "Latest News page", "Learn page", "Insights page", "Project page", "Contact/support page", "Django test results"]:
        para(doc, f"Figure: {fig}")
        p = para(doc, "[Insert screenshot here]")
        p.runs[0].italic = True
    doc.add_heading("Appendix B: Test Results", 2)
    para(doc, "The Django test suite passed successfully with 57 tests. Insert terminal screenshot evidence here.")
    doc.add_heading("Appendix C: Code Evidence", 2)
    para(doc, "Important code evidence includes app_FND/views.py, app_FND/models.py, app_FND/tests.py, templates, static CSS files, model files, and model_metrics.json.")
    doc.add_heading("Appendix D: Supervisor Evidence", 2)
    para(doc, "[Insert supervisor meeting notes, approval evidence, or feedback evidence here.]")


def build():
    doc = Document()
    setup_doc(doc)
    title_page(doc)
    abstract(doc)
    front_matter(doc)
    chapter1(doc)
    chapter2(doc)
    chapter3(doc)
    chapter4(doc)
    chapter5(doc)
    chapter6(doc)
    references_and_appendices(doc)
    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())

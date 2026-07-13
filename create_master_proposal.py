from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from html import escape


ROOT = Path(r"C:\Users\LOQ\Downloads\FND\Fake_News_Detection")
DOCS_DIR = ROOT / "docs"
OUTPUT_DOCX = DOCS_DIR / "Shritika_Shrestha_Master_Project_Proposal.docx"


TITLE = "Enhancing an Existing Fake News Detection System into a Cybersecurity-Aware Content Analysis Tool"


SECTIONS = [
    (
        "Abstract",
        [
            "This proposal presents a master-level cybersecurity project that will enhance an existing fake news detection system. The current project classifies pasted news content as real or fake using a machine learning text classifier. While this provides a useful starting point, real-world online content is more complex than a simple binary classification problem. Users may paste news articles, public advisories, product or brand updates, shortened links, suspicious messages, or phishing-style content. A text-only real/fake detector may also produce overconfident results when the source is unknown, the content is short, or the topic is outside the model training data.",
            "The proposed project will therefore extend the existing system into a cybersecurity-aware content analysis tool. The improved system will add uncertainty handling, source URL credibility signals, suspicious source detection, scam and phishing risk indicators, mode suggestion, explanation notes, and prediction logging. The aim is not to claim perfect truth detection, but to build a responsible decision-support system that helps users understand content credibility and cyber-risk signals more clearly. The expected outcome is a Django-based web application that supports fake news detection, source-aware scoring, phishing-risk analysis, and transparent user feedback.",
        ],
    ),
    (
        "1. Introduction and Background",
        [
            "Online misinformation, misleading claims, and deceptive digital messages are important problems in the modern information environment. People increasingly receive information through websites, social media, messaging platforms, and online news sources. Some content is legitimate journalism, while other content may be misleading, manipulated, incomplete, or designed to influence users. In cybersecurity, deception is also a major concern because phishing, scam messages, malicious links, and impersonation attempts often use similar psychological techniques such as urgency, fear, authority, and emotional manipulation.",
            "The existing project already provides a useful foundation by allowing users to paste news content and receive a real or fake prediction. This approach demonstrates the value of machine learning and natural language processing for content classification. However, a basic binary detector does not fully reflect how online content appears in real-world use. Users may not always know whether the content is a news article, a product update, a public advisory, or a suspicious message. In addition, a genuine article from a reputable source may still be classified incorrectly if the wording differs from the training data.",
            "For a master-level cybersecurity project, the existing detector can be improved by adding security-aware and explanation-focused features. Instead of only predicting real or fake, the system can show whether the model is uncertain, whether the source looks trusted or suspicious, and whether the content contains scam or phishing indicators. This makes the project more realistic, more responsible, and more strongly connected to cybersecurity awareness.",
        ],
    ),
    (
        "2. Existing Project and Current Limitation",
        [
            "The existing project is a web-based fake news detection application. It accepts pasted text and uses a trained machine learning model to classify the content as real or fake. The project uses Python, Django, text preprocessing, TF-IDF feature extraction, and a classification model. The existing system is valuable because it demonstrates a working end-to-end pipeline from user input to prediction output.",
            "However, the current baseline has several limitations. First, it treats fake news detection mainly as a binary classification task, even though some content may be uncertain. Second, it focuses mostly on the text itself and does not sufficiently consider where the content came from. Third, it does not fully separate different content types such as journalism, brand updates, public advisories, and phishing-style messages. Fourth, it may not explain clearly why a prediction was made. Finally, the existing project does not yet fully present deception detection as a cybersecurity workflow.",
            "These limitations create an opportunity to improve the existing application into a more complete cybersecurity-aware content analysis tool. The proposed project will keep the existing machine learning foundation but add additional layers that support source credibility, risk indicators, and user understanding.",
        ],
    ),
    (
        "3. Problem Statement",
        [
            "The main problem is that a basic fake news detector can mislead users if it only gives a hard real or fake prediction without context. In real-world online environments, content credibility depends not only on wording but also on confidence, source, link behaviour, and cyber-risk indicators. Users need clear guidance that tells them when the model is confident, when manual review is needed, and when the content contains suspicious signals.",
            "Therefore, the problem addressed by this project is the limited ability of a binary fake news detector to support practical cybersecurity-aware content analysis. The project will address this by enhancing the existing system with uncertainty handling, source-aware scoring, scam and phishing risk analysis, and explanation-based feedback.",
        ],
    ),
    (
        "4. Research Gap",
        [
            "Many fake news detection studies and student projects focus on classifying content as real or fake. This is useful, but it does not fully address the complexity of online deception. A key research gap is the lack of practical systems that combine fake news detection with uncertainty handling, source credibility checking, and phishing-risk awareness in one user-friendly workflow.",
            "The exact gap in this project is that the existing system performs real/fake classification, but it does not fully support context-aware analysis. It does not clearly explain uncertain results, it does not use URL/source signals strongly, and it does not provide a separate cybersecurity risk view for suspicious messages. The proposed project will fill this gap by adding these missing features to the current application.",
        ],
    ),
    (
        "5. Aim and Objectives",
        [
            "Aim: To enhance an existing fake news detection system by integrating uncertainty handling, source credibility analysis, and phishing-risk indicators for improved cybersecurity awareness.",
            "Objective 1: Review current literature on fake news detection, phishing detection, source credibility, and explainable machine learning for content analysis.",
            "Objective 2: Analyse the limitations of the existing real/fake detection project and identify the features required for a stronger cybersecurity-aware system.",
            "Objective 3: Improve the prediction workflow by adding confidence thresholds and an uncertain result category.",
            "Objective 4: Add source URL analysis to identify trusted, unknown, and suspicious source signals.",
            "Objective 5: Add phishing and scam risk indicators such as urgent language, credential requests, suspicious links, and financial bait.",
            "Objective 6: Improve the web interface so users can understand model confidence, final score, source signal, risk level, and explanation notes.",
            "Objective 7: Evaluate the improved system using model metrics, manual test cases, source-based examples, and usability-focused review.",
        ],
    ),
    (
        "6. Proposed System",
        [
            "The proposed system will extend the current fake news detector into a multi-signal content analysis web application. The first signal will be the existing text classification model, which analyses the pasted content and produces a model confidence score. The second signal will be source credibility, where the system checks whether an optional URL belongs to a trusted, unknown, or suspicious source. The third signal will be cyber-risk analysis, where the system detects phishing or scam indicators such as urgency, password requests, suspicious links, and financial manipulation.",
            "The final output will show a clear prediction such as real, fake, uncertain, suspicious, or review depending on the selected mode. It will also display model confidence, final score, source signal, risk level, and explanation notes. This design is intended to reduce overconfidence and help users understand why the result was produced.",
        ],
    ),
    (
        "7. Methodology",
        [
            "The project will follow an applied design-and-development methodology. First, the existing fake news detection application will be reviewed to identify current functionality and limitations. Second, academic literature will be reviewed to support the design decisions. Third, the machine learning pipeline will be maintained and improved where necessary using preprocessing, TF-IDF vectorization, and Logistic Regression. Fourth, the web application will be extended using Django, HTML, CSS, and SQLite.",
            "The text analysis stage will clean the pasted content by removing noise, lowercasing text, removing unnecessary symbols, and preparing it for prediction. The source analysis stage will check the optional URL and identify trusted publisher domains, suspicious shortened links, or unknown sources. The cybersecurity analysis stage will scan for scam-like language, credential requests, suspicious links, and urgency patterns. These signals will then be combined into a final user-facing result.",
            "The interface will be designed to support clarity. Instead of showing only a single label, it will show the main result and supporting evidence. This includes final score, model confidence, source signal, risk level, word count, sentence count, and explanation messages. The system will also store prediction logs and support requests in the database for demonstration and review.",
        ],
    ),
    (
        "8. Evaluation Plan",
        [
            "The improved system will be evaluated using both technical and practical methods. Technical evaluation will include model accuracy, test-split performance, and review of real, fake, and uncertain predictions. Manual testing will be carried out using realistic examples from news articles, public advisories, product updates, and phishing-style messages. Source-aware testing will compare cases where users provide only text with cases where users provide both text and a source URL.",
            "The evaluation will also consider usability. The system will be reviewed to determine whether users can understand the difference between model confidence and final score, whether the source signal is clear, and whether the risk level helps identify suspicious messages. The goal is not only to improve prediction results but also to improve the transparency and usefulness of the system.",
        ],
    ),
    (
        "9. Ethical and Cybersecurity Considerations",
        [
            "Ethical design is important because automatic credibility tools can cause harm if they label content incorrectly. The proposed system will therefore avoid claiming that it can prove truth. It will present results as decision-support signals and include uncertainty where appropriate. This is important because machine learning models learn patterns from data and may not understand factual truth in the same way as human fact-checkers.",
            "The project will also consider privacy and data protection. User-submitted content and support requests should be handled carefully, and sensitive information should not be exposed. The system will use environment variables for API keys and email settings rather than hard-coding secrets in the source code. Cybersecurity considerations also include safe handling of suspicious links, avoiding automatic link execution, and clearly warning users about suspicious source patterns.",
        ],
    ),
    (
        "10. Expected Outcomes",
        [
            "The expected outcome is an improved web application that is more suitable for a master-level cybersecurity project than a basic real/fake detector. The final system will include fake news detection, uncertainty handling, source URL analysis, suspicious source detection, phishing-risk indicators, mode suggestion, explanation notes, prediction logging, and a contact/support feature.",
            "The project will also produce documentation explaining the system design, methodology, limitations, and evaluation. The improved system should demonstrate that fake news detection can be made more practical by combining machine learning with cybersecurity-aware signals and user-friendly explanations.",
        ],
    ),
    (
        "11. Limitations",
        [
            "The project will still have limitations. The machine learning model depends on the quality and age of the training data. It may misclassify new topics, short text, or content that differs from the dataset. Source credibility is also only a signal, not proof that the content is true. A trusted source can still publish corrections, and an unknown source is not automatically fake. The phishing-risk rules are useful for awareness but cannot detect every possible scam.",
            "These limitations will be handled by showing uncertainty, explanation notes, and clear messages that the system is a support tool rather than a final authority. Future work could include larger datasets, transformer-based models, stronger source reputation scoring, and user feedback for continuous improvement.",
        ],
    ),
    (
        "12. Timeline",
        [
            "Week 1: Confirm project scope, proposal, and supervisor feedback.",
            "Week 2 to Week 3: Conduct literature review and define the final research gap.",
            "Week 4: Review the existing detector and document current limitations.",
            "Week 5 to Week 6: Implement uncertainty handling, source analysis, and phishing-risk features.",
            "Week 7: Improve the user interface and explanation messages.",
            "Week 8: Evaluate the system using test cases and model metrics.",
            "Week 9: Final documentation, report writing, and presentation preparation.",
        ],
    ),
    (
        "References",
        [
            "Ahmed, H., Traore, I., & Saad, S. (2017). Detection of online fake news using n-gram analysis and machine learning techniques. Lecture Notes in Computer Science, 10618, 127-138. https://doi.org/10.1007/978-3-319-69155-8_9",
            "Catal, C., Giray, G., Tekinerdogan, B., Kumar, S., & Shukla, S. (2022). Applications of deep learning for phishing detection: A systematic literature review. Knowledge and Information Systems, 64, 1457-1500. https://doi.org/10.1007/s10115-022-01672-x",
            "Devlin, J., Chang, M. W., Lee, K., & Toutanova, K. (2019). BERT: Pre-training of deep bidirectional transformers for language understanding. Proceedings of NAACL-HLT, 4171-4186. https://doi.org/10.18653/v1/N19-1423",
            "Kaliyar, R. K., Goswami, A., & Narang, P. (2021). FakeBERT: Fake news detection in social media with a BERT-based deep learning approach. Multimedia Tools and Applications, 80, 11765-11788. https://doi.org/10.1007/s11042-020-10183-2",
            "Shu, K., Sliva, A., Wang, S., Tang, J., & Liu, H. (2017). Fake news detection on social media: A data mining perspective. ACM SIGKDD Explorations Newsletter, 19(1), 22-36. https://doi.org/10.1145/3137597.3137600",
            "Wang, W. Y. (2017). Liar, liar pants on fire: A new benchmark dataset for fake news detection. Proceedings of the 55th Annual Meeting of the Association for Computational Linguistics, 422-426. https://doi.org/10.18653/v1/P17-2067",
            "Zhou, X., & Zafarani, R. (2020). A survey of fake news: Fundamental theories, detection methods, and opportunities. ACM Computing Surveys, 53(5), Article 109. https://doi.org/10.1145/3395046",
        ],
    ),
]


def paragraph(text="", style=None):
    style_xml = f'<w:pStyle w:val="{style}"/>' if style else ""
    return (
        "<w:p>"
        f"<w:pPr>{style_xml}</w:pPr>"
        "<w:r>"
        f"<w:t xml:space=\"preserve\">{escape(text)}</w:t>"
        "</w:r>"
        "</w:p>"
    )


def create_docx():
    DOCS_DIR.mkdir(parents=True, exist_ok=True)

    body = []
    body.append(paragraph(TITLE, "Title"))
    body.append(paragraph("Project Proposal"))
    body.append(paragraph("Student: Shritika Shrestha"))
    body.append(paragraph("Programme: MIT in Cybersecurity at Whitecliffe College"))
    body.append(paragraph("Supervisor: Amzadullah Baig"))
    body.append(paragraph(""))

    for heading, paragraphs in SECTIONS:
        body.append(paragraph(heading, "Heading1"))
        for item in paragraphs:
            body.append(paragraph(item))

    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    {''.join(body)}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:after="240"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/><w:sz w:val="34"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:before="280" w:after="120"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="1F4E79"/><w:sz w:val="28"/></w:rPr>
  </w:style>
</w:styles>
"""

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
"""

    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

    doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""

    with ZipFile(OUTPUT_DOCX, "w", compression=ZIP_DEFLATED) as docx:
        docx.writestr("[Content_Types].xml", content_types)
        docx.writestr("_rels/.rels", rels)
        docx.writestr("word/_rels/document.xml.rels", doc_rels)
        docx.writestr("word/document.xml", document_xml)
        docx.writestr("word/styles.xml", styles_xml)


if __name__ == "__main__":
    create_docx()
    print(OUTPUT_DOCX)

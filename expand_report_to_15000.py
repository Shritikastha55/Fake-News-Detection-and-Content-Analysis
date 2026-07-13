from pathlib import Path
import re

from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


SOURCE = Path(r"C:\Users\LOQ\Desktop\Shritika_Shrestha_FND_Complete_Project_Report_with_Citations.docx")
OUTPUT = Path(r"C:\Users\LOQ\Downloads\FND\Shritika_Shrestha_FND_Complete_Project_Report_Approx_15000_Words.docx")


EXPANSIONS = {
    "1.2 Problem Statement": [
        "The problem addressed in this project is not only that false information exists online, but that ordinary users often receive it in forms that look routine, familiar, and believable. A short article, a product announcement, a forwarded message, or a payment request can all appear harmless at first glance. This makes the problem more difficult than a simple real-versus-fake classification task. In practice, users need support that explains why a text should be trusted, questioned, or reviewed further. The project therefore treats fake news detection as a wider content-analysis problem, where source context, language cues, uncertainty, and possible cyber-risk signals all contribute to the final interpretation.",
        "Another important part of the problem is that automated systems can create a false sense of confidence if they only show one label. If a model gives a direct answer without explaining the evidence, users may accept the result without thinking critically. This is risky because machine-learning models depend on training examples and may not understand new events, local context, satire, incomplete articles, or professionally written misinformation. For this reason, the project is designed to communicate uncertainty instead of hiding it. The system aims to help users slow down, review the source, and compare claims with trusted information before sharing or acting on the content.",
    ],
    "1.5 Significance and Purpose of the Study": [
        "The significance of this project is connected to both cybersecurity awareness and media literacy. Misinformation can influence public opinion, health decisions, financial behaviour, and trust in institutions. Scam-style content can also use similar techniques, such as urgency, emotional pressure, fake authority, and requests for personal or financial action. By combining content credibility analysis with cyber-risk indicators, the project reflects the way users encounter suspicious information in real life. The purpose is not to replace professional fact-checking, but to provide a practical prototype that demonstrates how machine learning and rule-based support can work together in a student-built system.",
        "The study is also useful because it shows the importance of human-readable output. A model accuracy score alone does not explain how the system behaves when the pasted text is short, emotional, source-free, or written like a formal advisory. The interface therefore gives the user supporting information such as mode selection, source trust, risk level, threat indicators, and explanation notes. These features make the project easier to present and defend because the focus is not only on prediction, but also on responsible use, user interpretation, and the limitations of automated content analysis.",
    ],
    "2.1 Fake News and Misinformation Detection": [
        "Fake news detection is a challenging area because misleading content is not always written in an obviously false or sensational style. Some fake content uses exaggerated headlines, emotional claims, or unusual promises, while other examples are written in a professional tone that closely resembles legitimate reporting. This creates difficulty for automated systems that rely on language patterns. A detector may perform well on a test set but still struggle with new events, partial articles, copied social media posts, or local news that is not represented in the training data. This project recognises that fake news detection should therefore be treated as probabilistic decision support rather than a final authority.",
        "The literature also shows that misinformation detection benefits from looking beyond the words alone. Source reputation, publication context, user behaviour, and claim verification can all improve reliability. However, a student project cannot fully reproduce the work of a professional fact-checking organisation. The practical approach taken here is to combine a text classifier with lightweight source and risk checks. This gives the system more context than a basic model while keeping the implementation realistic for the project scope. It also supports the main aim of helping users identify when content should be reviewed more carefully.",
    ],
    "2.3 TF-IDF and Logistic Regression": [
        "TF-IDF is useful in this project because it gives more importance to words that help distinguish one type of document from another. Common words that appear everywhere are less useful, while terms that appear strongly in particular kinds of articles can become more informative. When TF-IDF is combined with logistic regression, the system can learn weighted language patterns associated with real and fake examples. This approach is suitable for the project because it is explainable, efficient, and easier to justify than a more complex deep-learning model. It also works well for a web prototype where predictions need to be returned quickly.",
        "A limitation of this approach is that TF-IDF does not truly understand meaning in the same way a human reader does. It represents text through word frequency patterns, so the model can be affected by unfamiliar topics, copied lines, short inputs, or content written in a style that differs from the training data. This is one reason the project includes confidence thresholds and an uncertain result. Instead of forcing every input into real or fake, the system can recognise when the evidence is not strong enough. This makes the implementation more cautious and more suitable for a cybersecurity-focused decision-support tool.",
    ],
    "2.4 Phishing and Scam Detection": [
        "Phishing and scam detection is relevant to this project because many harmful messages do not look like traditional news articles. A suspicious message may ask for a password, bank account number, payment, delivery fee, refund fee, or urgent account verification. It may also use personal language to create pressure or imitate an official organisation. These patterns are different from fake news, but they still belong within the wider problem of harmful or misleading digital content. For this reason, the project includes a scam and phishing mode rather than limiting the system to article classification only.",
        "The risk rules used in the prototype focus on indicators that are easy for users to understand. Examples include urgent wording, credential requests, suspicious links, money-transfer language, bank-account wording, and payment pressure. These indicators do not prove that a message is malicious, but they do suggest that the user should treat it carefully. This is especially important because legitimate messages can also discuss money or accounts. The project therefore uses the risk level as a warning and review mechanism, not as a legal or final judgement. This supports safer user behaviour without overclaiming what the system can prove.",
    ],
    "3.2 Dataset and Preprocessing": [
        "The dataset and preprocessing stage is important because the quality of input text directly affects the model result. Raw articles can contain links, punctuation, formatting marks, unrelated captions, and copied navigation text from websites. If these noisy elements are left in the input, the classifier may learn patterns that are not actually connected to credibility. The preprocessing stage therefore converts text to lowercase, removes web links, removes non-letter symbols, and reduces repeated spaces. This creates a cleaner representation for the TF-IDF vectorizer while preserving the main language content needed for classification.",
        "The project also recognises that user-pasted content may not be as clean as the training data. A user might paste only a headline, a few sentences, a message thread, or an article with unrelated link suggestions. To handle this, the application removes some non-article lines and warns users when the text is short. This design decision supports more reliable testing during the demonstration because it encourages users to paste full paragraphs rather than isolated headlines. It also reflects a practical understanding of how people actually use web-based analysis tools.",
    ],
    "3.4 Machine Learning Pipeline": [
        "The machine-learning pipeline follows a clear sequence from text input to prediction. First, the text is cleaned so that the model receives a consistent input format. Second, TF-IDF transforms the cleaned words into numerical features. Third, logistic regression compares those features against the learned patterns from the training data. Finally, the application converts the model output into a user-facing result with confidence and explanation. This structure is straightforward, repeatable, and appropriate for an academic project because each stage can be described and justified during assessment.",
        "The pipeline is also designed to support maintainability. The trained classifier is saved as a reusable model file, and the web application loads it when predictions are needed. This keeps the training process separate from the live prediction process. In a real deployment, this separation would make it easier to retrain the model later without rewriting the web interface. For this project, it helps show that the system is not only a single script, but a complete prototype with a training stage, stored model artefacts, and a Django-based prediction interface.",
    ],
    "3.6 Source and Cyber-Risk Checking": [
        "The source and cyber-risk checking layer adds practical context to the raw model prediction. Source checking looks for trusted publisher signals and suspicious shortened-link patterns. This helps the system avoid treating all text as equal when some inputs come from known publishers and others contain unclear or risky links. The cyber-risk layer checks for urgency, credential requests, suspicious URLs, financial pressure, harmful health claims, and impersonation-style language. These checks are intentionally understandable so that users can see which signals influenced the final recommendation.",
        "This layer is important because a fake news detector can otherwise miss non-news risks. A payment request, bank-account demand, or password warning may not be fake news, but it can still be dangerous. The project therefore treats risk as a separate dimension from credibility. A text can be uncertain, suspicious, or risky even when the language classifier alone does not give a strong fake score. This makes the system more realistic for cybersecurity awareness because it encourages careful review when the content asks the user to act, pay, click, or share sensitive information.",
    ],
    "3.10 Data Handling and Validity": [
        "Validity in this project depends on both the dataset and the way user input is handled during testing. The model can only learn from the patterns available in the training data, so the project treats the result as a guide rather than factual proof. Data handling is therefore connected to transparency. The system shows confidence, risk signals, and explanation notes so the user can understand when the evidence is strong and when it is limited.",
        "The project also avoids making the interface look more certain than the method allows. Short text, unknown sources, and unfamiliar writing styles are treated carefully because they can reduce the reliability of the result. This supports the validity of the project presentation because the limitations are built into the design rather than only mentioned at the end of the report.",
    ],
    "4.2 Django Web Application Structure": [
        "The Django structure supports a separation between routing, views, templates, static files, model artefacts, and database records. The URL configuration connects each page to the correct view function. The views prepare context data, run prediction logic, load metrics, process contact form submissions, and return the correct template. Templates control how information is presented to the user, while the CSS file controls the visual design. This structure makes the application easier to understand because each part has a clear role within the overall web project.",
        "The application also uses Django models to store prediction logs and support requests. This is useful for demonstrating that the system can do more than show a temporary result on screen. Saved logs allow the Insights page to display scan counts and recent outcomes, while support requests show that the Contact page has a functional backend. These details strengthen the implementation chapter because they show database use, user interaction, and persistent records. They also make the final system feel more complete as a working prototype rather than a static demonstration page.",
    ],
    "4.3 Home Page and Live Detector": [
        "The Home page is the main interaction point for users. It allows users to paste content, choose an analysis mode, optionally provide a source URL, and submit the text for analysis. The design encourages users to provide full paragraphs because a longer input gives the model more evidence. After submission, the page displays the result, final score, model confidence, word count, sentence count, source signal, trust score, risk level, explanation, and threat indicators. This makes the output more informative than a simple label.",
        "The live detector is also designed around user guidance. If the result is uncertain or fake, the interface can encourage the user to paste more complete article text or add the source URL for a second check. This is important because many incorrect results happen when users paste incomplete content. Instead of hiding this issue, the project explains it to the user. This supports the overall goal of responsible content analysis by teaching the user how to interpret the result and how to improve the quality of the input.",
    ],
    "5.7 Risk Matrix and Scam Detection": [
        "The risk matrix gives a structured way to communicate cyber-risk severity. It considers signals such as urgency, credential requests, suspicious URLs, financial wording, and harmful health claims. These signals are converted into a risk score and then presented through likelihood, impact, and matrix level. This makes the output more understandable because the user can see that a risk result is not only based on one word. Instead, it reflects a combination of indicators that may increase the chance of harm if the content is trusted or acted upon.",
        "The scam detection component is especially important for messages that include money or account pressure. For example, a text that asks the user to send money, transfer payment, provide a bank account number, pay a processing fee, or follow an urgent link should not be treated as very low risk. At the same time, the system should not automatically flag every normal price mention as a scam. The project therefore treats financial wording carefully by looking for payment pressure, bank-account context, account numbers, invoices, fees, and transfer language. This makes the risk layer more practical and fair.",
    ],
    "5.8 Usability and Interface Evaluation": [
        "Usability is a key part of the project because the detector is intended for ordinary users, not only technical users. The interface uses clear labels, guided modes, result cards, confidence values, and explanation sections to make the output easier to understand. The aim is that a user can paste content, run the detector, and understand the main reason for the result without needing to read the source code or know how TF-IDF works. This is important because a technically strong model can still be ineffective if users cannot interpret the output correctly.",
        "The interface also supports safer behaviour by showing review prompts, risk details, and source guidance. When the system is uncertain or suspicious, it encourages the user to paste more complete content or check the source rather than immediately accepting the result. This usability decision connects directly to the project purpose. The application is not only trying to produce a prediction, but also trying to help users make better decisions when they encounter questionable information online.",
    ],
    "6.3 Limitations": [
        "A major limitation is that the system cannot confirm whether a real-world event actually happened. It can identify language patterns, source hints, and risk indicators, but it does not perform full claim verification against live databases or official records. This means that a professional-looking false article may still be difficult to detect, especially if it avoids obvious scam or sensational wording. The result should therefore be used as guidance for review, not as a final truth judgement. This limitation is important to state clearly because overconfidence in automated tools can create new risks for users.",
        "Another limitation is that the system is mainly designed for English text and for the types of examples represented in the training data and project rules. It may not perform equally well with slang, mixed languages, satire, heavily edited screenshots, audio content, or image-based misinformation. The risk rules are also simplified for a student project and cannot cover every possible scam pattern. However, these limitations do not remove the value of the prototype. They show where future development could improve accuracy, coverage, live verification, multilingual support, and more advanced source analysis.",
    ],
    "6.7 Conclusion": [
        "Overall, the project demonstrates how a fake news detection system can be expanded into a broader content credibility and cyber-risk analysis tool. The final application combines a trained machine-learning model, TF-IDF feature extraction, logistic regression, mode-aware analysis, source checks, risk indicators, explanation notes, and a Django user interface. This combination supports the project aim because it does not only classify text, but also helps the user understand why the system recommends trust, caution, review, or suspicion.",
        "The completed work also shows the importance of responsible design in AI-supported systems. A detector that only gives a label can be misleading, especially when the input is short, source-free, or outside the training data. By including uncertainty handling, limitations, risk scoring, and human-readable explanations, the project presents a more careful approach. The final prototype is therefore suitable as an academic demonstration of machine learning in cybersecurity awareness and misinformation analysis. It provides a foundation that could be improved through larger datasets, stronger fact-checking integration, and broader real-world testing.",
    ],
    "6.8 Extended Critical Reflection": [
        "The project also developed through practical testing and refinement. During testing, some inputs showed that a raw classifier result was not always enough, especially when the pasted content contained payment language, advisory wording, or source information. This led to improvements in the rule-based layer and in the way the interface explains risk. The reflection from this process is that a useful cybersecurity project often needs several small safeguards rather than one single model decision. The final system is stronger because it combines prediction, review, and explanation in one workflow.",
    ],
}


def count_words(doc):
    return sum(len(re.findall(r"\b\w+\b", paragraph.text)) for paragraph in doc.paragraphs)


def insert_after(paragraph, text):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    inserted = Paragraph(new_p, paragraph._parent)
    inserted.style = paragraph.style
    inserted.add_run(text)
    return inserted


def main():
    doc = Document(SOURCE)
    inserted_count = 0

    for paragraph in list(doc.paragraphs):
        heading = paragraph.text.strip()
        if heading not in EXPANSIONS:
            continue

        anchor = paragraph
        for text in reversed(EXPANSIONS[heading]):
            inserted = insert_after(anchor, text)
            inserted.style = doc.styles["Normal"]
            inserted.paragraph_format.space_after = doc.styles["Normal"].paragraph_format.space_after
            inserted_count += 1

    doc.save(OUTPUT)
    print(f"Inserted paragraphs: {inserted_count}")
    print(f"Output: {OUTPUT}")
    print(f"Word count: {count_words(Document(OUTPUT))}")


if __name__ == "__main__":
    main()

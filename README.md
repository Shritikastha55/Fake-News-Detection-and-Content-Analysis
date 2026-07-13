# Fake News Detection and Content Analysis

This project is a Django web application for checking news-style content, product or brand updates, and suspicious messages. It combines a trained text classifier with source checks, risk indicators, and explanatory UI sections so users can understand why a result is shown as real, uncertain, fake, or suspicious.

## Main Features

- Fake news detection using a trained machine-learning model.
- Analysis modes for news credibility, product updates, and scam or phishing-style messages.
- Optional source URL checks for trusted publishers and suspicious shortened links.
- Risk matrix and threat indicators for harmful claims, credential requests, urgent language, and suspicious URLs.
- Latest news page with NewsAPI support and filtering for open-access articles.
- Contact form that stores support requests and can send email when SMTP settings are configured.

## Setup

Install the Python packages listed in `requirement.md`, then run the Django app from the project folder:

```powershell
cd Fake_News_Detection
python manage.py migrate
python manage.py runserver
```

Optional settings can be placed in `Fake_News_Detection/.env`, including `SECRET_KEY`, `DEBUG`, `ALLOWED_HOSTS`, `NEWSAPI_KEY`, email SMTP values, and Google AdSense values.

## Project Note

The detector is designed as a decision-support tool, not a guarantee of truth. Final results should be treated as guidance for further checking, especially when the source is unknown or the pasted content is short.

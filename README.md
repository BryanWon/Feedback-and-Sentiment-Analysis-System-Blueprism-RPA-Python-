# Feedback-and-Sentiment-Analysis-System-Blueprism-RPA-Python-
Python analytics engine that scores AI literacy (AILS-aligned), runs sentiment/NLP analysis, and generates an interactive Excel dashboard from Copilot usage &amp; survey data.


This repo contains the Python analytics engine from a capstone project that automated Microsoft Copilot adoption and AI-literacy reporting for a financial-sector organisation. It ingests Copilot usage telemetry and post-training survey data, scores AI literacy against the AILS framework (Wang et al., 2023) triangulated with objective usage indicators (Weber et al., 2023), analyses open-ended feedback with VADER/TextBlob sentiment analysis and TF-IDF/K-Means thematic clustering, runs statistical testing (Pearson correlation, ANOVA, independent t-test with effect sizes), and generates a multi-sheet interactive Excel report.

Note: In production this script was invoked by a Blue Prism RPA workflow that handled secure data extraction, PII cleanup, and orchestration. That component is proprietary to the host organisation and is not included in this repository — only the standalone Python analytics engine is shared here.

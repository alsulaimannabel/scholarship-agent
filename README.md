# Scholarship Agent (DeinStipendium)

A Telegram agent that helps students in Germany **find the scholarships that fit them and apply properly**. It builds a profile in five questions, matches it against a curated list of German scholarships, and produces a complete application folder per scholarship, tailored to the student's own documents.

Built as an MVP in March 2026 for a presentation at a university. The bot speaks German.

## Flow

1. `/start` asks five questions: degree (Bachelor, Master, PhD), subject, grade, background (for example first generation student, migration background), and social engagement.
2. **Matching** against 19 scholarships (Studienstiftung, DAAD, Avicenna, the political and church foundations, Deutschlandstipendium, BAföG and more) with eligibility per degree and subject.
3. Optional upload of CV, transcripts and certificates.
4. **Multi-model writing pipeline:** Claude drafts the motivation letter from the profile and documents, GPT reviews it as a critical second reader, Claude produces the final version.
5. The student receives one ZIP:
   - `Bewerbungsschreiben.docx` (the tailored letter)
   - `Stipendium_Uebersicht.txt` (funding, deadlines, link, what the foundation looks for)
   - `Fragenliste_Motivationsschreiben.txt` (10 guiding questions)
   - `Uebungen_Haeufige_Fragen.txt` (8 typical interview questions with model answers)
   - the student's original documents

Uploaded documents are deleted after the ZIP has been sent.

## Run

```bash
pip install -r requirements.txt
cp .env.example .env    # fill TELEGRAM_TOKEN and ANTHROPIC_API_KEY, OPENAI_API_KEY is optional
python dein_stipendium_bot.py
```

`Procfile` runs it as a worker on Railway or any Heroku style host.

## Files

- `dein_stipendium_bot.py` conversation, scholarship database, matching, delivery
- `zip_content_builder.py` the Claude and GPT writing pipeline and the ZIP contents

## Note

Scholarship details (amounts, links) reflect early 2026. Check the foundation's own page before applying.

## License

MIT

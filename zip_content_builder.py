import os
"""
ZIP Content Builder
Erstellt pro Stipendium:
 1. Stipendium-Übersicht (Werte, Fokus, Geschichte)
 2. Fragenliste für Motivationsschreiben
 3. Häufig gestellte Fragen + Musterantworten
 4. Angepasstes Bewerbungsschreiben (Claude+GPT)
"""

import anthropic
import openai

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
OPENAI_API_KEY   = os.environ.get("OPENAI_API_KEY", "")

claude = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)
gpt    = openai.OpenAI(api_key=OPENAI_API_KEY)


# ── Stipendium-spezifisches Wissen ────────────────────────────────────────────
STIPENDIUM_WISSEN = {
    "studienstiftung": {
        "werte": "Exzellenz, gesellschaftliche Verantwortung, Internationalität, Freiheit des Denkens",
        "fokus": "Die Studienstiftung fördert die besten 0,5 % aller Studierenden. Sie legt größten Wert auf intellektuelle Neugier UND gesellschaftliches Engagement.",
        "was_sie_suchen": "Menschen die nicht nur gut sind, sondern auch etwas bewegen wollen. Kein einseitiger Streber-Typ.",
        "interview_stil": "Auswahlseminar mit Gruppenarbeit, Einzelgespräch, Vortrag zu eigenem Thema",
        "typische_fehler": "Nur über Noten sprechen. Zu wenig persönlich werden. Engagement vortäuschen.",
    },
    "avicenna": {
        "werte": "Islamische Ethik, Bildung als religiöse Pflicht, Brückenbauer-Rolle in Deutschland",
        "fokus": "Muslimische Studierende die aktiv zur Gesellschaft beitragen und ihre Religion reflektiert leben.",
        "was_sie_suchen": "Engagement in muslimischen Gemeinschaften ODER in der Gesellschaft generell. Reflektiertes Islamverständnis.",
        "interview_stil": "Persönliches Gespräch, oft über Islam und Gesellschaft",
        "typische_fehler": "Religion nicht erwähnen. Engagement in der Gemeinde verschweigen.",
    },
    "fes": {
        "werte": "Soziale Demokratie, Gleichheit, Gewerkschaftliche Tradition, Chancengerechtigkeit",
        "fokus": "Studierende aus sozial benachteiligten Verhältnissen ODER mit starkem sozialem Engagement.",
        "was_sie_suchen": "Interesse an sozialen Themen, Gerechtigkeit, Arbeitnehmerrechten. SPD-Nähe hilfreich aber nicht Pflicht.",
        "interview_stil": "Politisch-gesellschaftliches Gespräch",
        "typische_fehler": "Soziale Herkunft verschweigen. Kein Bezug zu sozialen Themen zeigen.",
    },
    "daad": {
        "werte": "Internationale Verständigung, wissenschaftlicher Austausch, Weltoffenheit",
        "fokus": "Forschung mit internationalem Bezug oder Auslandsaufenthalt.",
        "was_sie_suchen": "Klares Forschungsvorhaben, internationalen Bezug, Betreuerzusage.",
        "interview_stil": "Fachgespräch über Forschungsprojekt",
        "typische_fehler": "Kein klares Forschungsthema. Internationalen Bezug vergessen.",
    },
    "default": {
        "werte": "Exzellenz, Engagement, gesellschaftliche Verantwortung",
        "fokus": "Förderung herausragender Studierender",
        "was_sie_suchen": "Gute Leistungen kombiniert mit persönlichem Engagement",
        "interview_stil": "Persönliches Gespräch über Werdegang und Pläne",
        "typische_fehler": "Zu allgemein bleiben. Nicht auf die spezifischen Werte eingehen.",
    },
}


def get_wissen(stip_id: str) -> dict:
    return STIPENDIUM_WISSEN.get(stip_id, STIPENDIUM_WISSEN["default"])


# ── 1. Stipendium-Übersicht ────────────────────────────────────────────────────
def erstelle_uebersicht(stipendium: dict) -> str:
    wissen = get_wissen(stipendium["id"])
    return f"""╔══════════════════════════════════════════════════════════╗
  DEIN STIPENDIUM-GUIDE: {stipendium['name'].upper()}
╚══════════════════════════════════════════════════════════╝

📌 WAS IST DAS STIPENDIUM?
{stipendium.get('anforderungen', '')}

💰 FÖRDERUNG
{stipendium.get('foerderhoehe') or stipendium.get('foerderung', 'variiert')}

📅 DEADLINE
{stipendium['deadline']}

🎯 WOFÜR STEHEN SIE?
{wissen['werte']}

🔍 WEN SUCHEN SIE WIRKLICH?
{wissen['was_sie_suchen']}

💡 FOKUS DER STIFTUNG
{wissen['fokus']}

⚠️  TYPISCHE FEHLER (VERMEIDE DIESE!)
{wissen['typische_fehler']}

📋 BEWERBUNGSPROZESS
Auswahlverfahren: {wissen['interview_stil']}

🔗 DIREKTLINK
{stipendium['link']}

📧 KONTAKT
{stipendium['email']}

──────────────────────────────────────────────────────────
Erstellt von DeinStipendium.de | KI-gestützte Stipendienberatung
"""


# ── 2. Fragenliste für Motivationsschreiben ────────────────────────────────────
def erstelle_fragenliste(stipendium: dict, profil: dict) -> str:
    wissen = get_wissen(stipendium["id"])

    prompt = f"""Du bist Stipendien-Coach für deutsche Hochschulstipendien.

STIPENDIUM: {stipendium['name']}
WERTE: {wissen['werte']}
WEN SIE SUCHEN: {wissen['was_sie_suchen']}

BEWERBER-PROFIL:
- Studium: {profil.get('abschluss','')}, {profil.get('fach','')}
- Note: {profil.get('note','')}
- Hintergrund: {profil.get('hintergrund','')}
- Engagement: {profil.get('engagement','')}

Erstelle eine Fragenliste mit 10 gezielten Fragen die der Bewerber beantworten soll, BEVOR er sein Motivationsschreiben schreibt.

Die Fragen sollen:
1. Spezifisch auf {stipendium['name']} zugeschnitten sein
2. Den Bewerber zum Nachdenken über seine echten Motive bringen
3. Konkrete Erlebnisse und Beispiele herausholen
4. Auf die Werte der Stiftung eingehen

Format:
FRAGE 1: [Frage]
→ Tipp: [kurzer Hinweis was eine gute Antwort ausmacht]

Auf Deutsch. Professionell aber zugänglich."""

    response = claude.messages.create(
        model="claude-opus-4-5",
        max_tokens=1500,
        messages=[{"role": "user", "content": prompt}]
    )

    return f"""╔══════════════════════════════════════════════════════════╗
  FRAGENLISTE FÜR DEIN MOTIVATIONSSCHREIBEN
  {stipendium['name']}
╚══════════════════════════════════════════════════════════╝

📝 ANLEITUNG:
Beantworte alle Fragen ehrlich und ausführlich (3-5 Sätze pro Frage).
Deine Antworten werden die Basis für dein Motivationsschreiben.

──────────────────────────────────────────────────────────

{response.content[0].text}

──────────────────────────────────────────────────────────
💡 TIPP: Je konkreter und persönlicher deine Antworten, desto
überzeugender wird dein Motivationsschreiben.
"""


# ── 3. Häufige Fragen + Musterantworten ────────────────────────────────────────
def erstelle_uebungen(stipendium: dict, profil: dict) -> str:
    wissen = get_wissen(stipendium["id"])

    prompt = f"""Du bist Stipendien-Coach.

STIPENDIUM: {stipendium['name']}
AUSWAHLPROZESS: {wissen['interview_stil']}
WERTE: {wissen['werte']}

BEWERBER:
- {profil.get('abschluss','')} {profil.get('fach','')}
- Hintergrund: {profil.get('hintergrund','')}
- Engagement: {profil.get('engagement','')}

Erstelle 8 häufig gestellte Fragen im Auswahlverfahren von {stipendium['name']} mit je einer Beispiel-Musterantwort.

Die Musterantwort soll:
- Basierend auf dem Bewerber-Profil oben sein
- Konkret und authentisch klingen
- Die Werte der Stiftung widerspiegeln
- 4-6 Sätze lang sein

Format:
❓ FRAGE: [Frage]
✅ MUSTERANTWORT: [Antwort passend zum Profil]
──────────────────

Auf Deutsch."""

    response = claude.messages.create(
        model="claude-opus-4-5",
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )

    return f"""╔══════════════════════════════════════════════════════════╗
  HÄUFIGE FRAGEN & MUSTERANTWORTEN
  {stipendium['name']}
╚══════════════════════════════════════════════════════════╝

🎯 Diese Fragen werden im Auswahlverfahren häufig gestellt.
Die Musterantworten sind auf DEIN Profil zugeschnitten.
Passe sie mit eigenen Erlebnissen an!

──────────────────────────────────────────────────────────

{response.content[0].text}

──────────────────────────────────────────────────────────
⚠️  WICHTIG: Lerne keine Antworten auswendig!
Nutze die Muster als Inspiration für deine eigene authentische Antwort.
"""


# ── 4. Bewerbungsschreiben (Claude→GPT→Claude) ────────────────────────────────
def erstelle_bewerbungsschreiben(stipendium: dict, profil: dict, doc_text: str = "") -> str:
    from datetime import datetime
    name = profil.get("name", "Bewerber/in")
    wissen = get_wissen(stipendium["id"])

    # Claude Draft
    draft = claude.messages.create(
        model="claude-opus-4-5",
        max_tokens=1500,
        messages=[{"role": "user", "content": f"""Schreibe Bewerbungsschreiben für {stipendium['name']}.

Bewerber: {name}
Studium: {profil.get('abschluss','')} {profil.get('fach','')}
Note: {profil.get('note','')}
Hintergrund: {profil.get('hintergrund','')}
Engagement: {profil.get('engagement','')}

Stiftungswerte: {wissen['werte']}
Wen sie suchen: {wissen['was_sie_suchen']}

Bestehende Dokumente: {doc_text[:1500] if doc_text else 'keine'}

Schreibe überzeugend, persönlich, 450-550 Wörter. Nur der Brief."""}]
    ).content[0].text

    # GPT verbessert
    improved = gpt.chat.completions.create(
        model="gpt-4o",
        messages=[{"role": "user", "content": f"Verbessere diesen Bewerbungsbrief für {stipendium['name']}. Schärfer, überzeugender. Nur den Text:\n\n{draft}"}],
        max_tokens=1500
    ).choices[0].message.content

    # Claude finalisiert
    final = claude.messages.create(
        model="claude-opus-4-5",
        max_tokens=1500,
        messages=[{"role": "user", "content": f"""Finalisiere diesen Brief mit professionellem Format:

{improved}

Format:
{name}
[Adresse]
[PLZ Stadt]

{datetime.now().strftime('%d. %B %Y')}

{stipendium['name']}
z.Hd. Auswahlkommission

Betreff: Bewerbung um ein Stipendium

Sehr geehrte Damen und Herren,

[Text]

Mit freundlichen Grüßen
{name}

Nur der finale Brief."""}]
    ).content[0].text

    return final

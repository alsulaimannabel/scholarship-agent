#!/usr/bin/env python3
"""
@DeinStipendium_Bot
Stipendien-Finder für Studenten in Deutschland
BA / MA / PhD / alle Fächer

Flow:
1. /start → Profil aufbauen
2. Abschluss, Fach, Noten, Hintergrund
3. Matching → passende Stipendien anzeigen
4. Dokumente hochladen
5. Claude + GPT → fertige Bewerbungsmappe
6. Download als ZIP
"""

import os
import json
import zipfile
import tempfile
import shutil
import time
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv

load_dotenv(Path(__file__).parent / ".env")

import anthropic
import openai
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

from telegram import (
    Update, InlineKeyboardButton, InlineKeyboardMarkup,
    ReplyKeyboardMarkup, ReplyKeyboardRemove
)
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ConversationHandler, filters,
    ContextTypes
)

# ============================================================
# CONFIG
# ============================================================

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
ANTHROPIC_API_KEY = os.environ["ANTHROPIC_API_KEY"]
OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY", "")

# Output-Ordner
WORK_DIR = Path(os.environ.get("WORK_DIR", Path(__file__).parent / "bot_output"))
WORK_DIR.mkdir(parents=True, exist_ok=True)

# Conversation States
(
    ASK_ABSCHLUSS, ASK_FACH, ASK_NOTE, ASK_HINTERGRUND,
    ASK_ENGAGEMENT, SHOW_MATCHES, ASK_DOCS, PROCESSING
) = range(8)

# ============================================================
# STIPENDIEN DATENBANK
# ============================================================

ALLE_STIPENDIEN = [
    # ---- ALLGEMEIN (alle Abschlüsse) ----
    {
        "id": "studienstiftung",
        "name": "Studienstiftung des deutschen Volkes",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 1.5,
        "religion": None,
        "keywords": ["engagement", "gesellschaft", "wissenschaft"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "variiert",
        "email": "info@studienstiftung.de",
        "link": "https://www.studienstiftung.de",
        "anforderungen": "Herausragende Leistungen, gesellschaftliches Engagement, Empfehlung eines Hochschullehrers",
    },
    {
        "id": "daad",
        "name": "DAAD – Doktorandenstipendium",
        "abschluss": ["promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["international", "forschung", "ausland"],
        "foerderung": "1.200€/Monat",
        "deadline": "variiert",
        "email": "stipendien@daad.de",
        "link": "https://www.daad.de",
        "anforderungen": "Forschungsexposé, Betreuerzusage, internationaler Bezug",
    },
    {
        "id": "avicenna",
        "name": "Avicenna-Studienwerk",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.5,
        "religion": "muslimisch",
        "keywords": ["islam", "muslimisch", "muslim"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Juli & 15. Januar",
        "email": "info@avicenna-studienwerk.de",
        "link": "https://www.avicenna-studienwerk.de",
        "anforderungen": "Muslimischer Glaube, sehr gute Noten, gesellschaftliches Engagement",
    },
    {
        "id": "fes",
        "name": "Friedrich Ebert Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.5,
        "religion": None,
        "keywords": ["sozial", "gerechtigkeit", "gewerkschaft", "spd"],
        "foerderung": "bis 1.350€/Monat + 100€ Sachbeihilfe",
        "deadline": "31. Januar & 31. Juli",
        "email": "studienfoerderung@fes.de",
        "link": "https://www.fes.de",
        "anforderungen": "Gesellschaftspolitisches Engagement, soziale Herkunft berücksichtigt",
    },
    {
        "id": "kas",
        "name": "Konrad Adenauer Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["cdu", "christlich", "konservativ", "demokratie"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Januar & 15. Juli",
        "email": "bewerber@kas.de",
        "link": "https://www.kas.de",
        "anforderungen": "Christlich-demokratische Überzeugung, Engagement",
    },
    {
        "id": "boell",
        "name": "Heinrich Böll Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.5,
        "religion": None,
        "keywords": ["grüne", "ökologie", "feminismus", "umwelt", "nachhaltigkeit"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "1. März & 1. September",
        "email": "stipendien@boell.de",
        "link": "https://www.boell.de",
        "anforderungen": "Ökologische/feministische Perspektive, gesellschaftliches Engagement",
    },
    {
        "id": "cusanus",
        "name": "Cusanuswerk",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": "katholisch",
        "keywords": ["katholisch", "kirche", "christlich"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Oktober",
        "email": "stipendien@cusanuswerk.de",
        "link": "https://www.cusanuswerk.de",
        "anforderungen": "Katholischer Glaube, kirchliches Engagement, Exzellenz",
    },
    {
        "id": "boeckler",
        "name": "Hans Böckler Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.5,
        "religion": None,
        "keywords": ["gewerkschaft", "arbeit", "sozial", "dgb"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "variiert",
        "email": "promotionsfoerderung@boeckler.de",
        "link": "https://www.boeckler.de",
        "anforderungen": "Gewerkschaftlicher Bezug, soziale Gerechtigkeit",
    },
    {
        "id": "ekfs",
        "name": "Else Kröner-Fresenius-Stiftung",
        "abschluss": ["promotion"],
        "faecher": ["medizin", "pharmazie", "biologie", "biochemie"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["medizin", "klinik", "forschung", "gesundheit"],
        "foerderung": "projektbezogen",
        "deadline": "variiert",
        "email": "foerderung@ekfs.de",
        "link": "https://www.ekfs.de",
        "anforderungen": "Medizinisches Forschungsprojekt mit klinischer Relevanz",
    },
    {
        "id": "krebshilfe",
        "name": "Deutsche Krebshilfe",
        "abschluss": ["promotion"],
        "faecher": ["medizin", "biologie", "biochemie", "onkologie"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["krebs", "onkologie", "tumor", "medizin"],
        "foerderung": "bis 2.000€/Monat",
        "deadline": "variiert",
        "email": "foerderung@krebshilfe.de",
        "link": "https://www.krebshilfe.de",
        "anforderungen": "Krebsforschung, medizinischer Hintergrund, Betreuerzusage",
    },
    {
        "id": "dfg",
        "name": "DFG – Deutsche Forschungsgemeinschaft",
        "abschluss": ["promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["forschung", "wissenschaft", "promotion"],
        "foerderung": "TVöD-basiert",
        "deadline": "laufend",
        "email": "postmaster@dfg.de",
        "link": "https://www.dfg.de",
        "anforderungen": "Hochrangiges Forschungsvorhaben, Betreuerzusage",
    },
    {
        "id": "naumann",
        "name": "Friedrich Naumann Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["liberal", "fdp", "freiheit", "markt"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Januar & 15. Juli",
        "email": "studienwerk@freiheit.org",
        "link": "https://www.freiheit.org",
        "anforderungen": "Liberale Überzeugung, gesellschaftliches Engagement",
    },
    {
        "id": "evangelisch",
        "name": "Evangelisches Studienwerk Villigst",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": "evangelisch",
        "keywords": ["evangelisch", "protestant", "kirche", "christlich"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Januar & 15. Juli",
        "email": "info@evstudienwerk.de",
        "link": "https://www.evstudienwerk.de",
        "anforderungen": "Evangelischer Glaube, kirchliches Engagement",
    },
    {
        "id": "sdw",
        "name": "Stiftung der Deutschen Wirtschaft",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["wirtschaft", "ingenieur", "informatik", "naturwissenschaft"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["wirtschaft", "unternehmen", "business", "manager"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. September",
        "email": "info@sdw.org",
        "link": "https://www.sdw.org",
        "anforderungen": "Unternehmerisches Denken, wirtschaftlicher Bezug",
    },
    {
        "id": "bafög",
        "name": "BAföG – Bundesausbildungsförderung",
        "abschluss": ["bachelor", "master"],
        "faecher": ["alle"],
        "min_note": 4.0,
        "religion": None,
        "keywords": ["alle", "grundförderung"],
        "foerderung": "bis 992€/Monat (zur Hälfte Zuschuss)",
        "deadline": "jederzeit",
        "email": "bafoeg@studentenwerk.de",
        "link": "https://www.bafög.de",
        "anforderungen": "Einkommensabhängig, Erstantrag möglich ab Studienbeginn",
    },
    {
        "id": "deutschlandstipendium",
        "name": "Deutschlandstipendium",
        "abschluss": ["bachelor", "master"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["leistung", "engagement"],
        "foerderung": "300€/Monat",
        "deadline": "variiert je Uni",
        "email": "über deine Universität bewerben",
        "link": "https://www.deutschlandstipendium.de",
        "anforderungen": "Gute Noten, gesellschaftliches Engagement, Bewerbung über Universität",
    },
    {
        "id": "konrad_adenauer_master",
        "name": "Begabtenförderung Konrad Adenauer (Master)",
        "abschluss": ["master"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["cdu", "christlich", "master"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Januar & 15. Juli",
        "email": "bewerber@kas.de",
        "link": "https://www.kas.de",
        "anforderungen": "Christlich-demokratische Grundhaltung, Engagement",
    },
    {
        "id": "rosa_luxemburg",
        "name": "Rosa-Luxemburg-Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.5,
        "religion": None,
        "keywords": ["links", "sozialismus", "gewerkschaft", "transformation"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "1. März & 1. September",
        "email": "stipendien@rosalux.de",
        "link": "https://www.rosalux.de",
        "anforderungen": "Linkes Engagement, kritische Wissenschaft",
    },
    {
        "id": "hanns_seidel",
        "name": "Hanns-Seidel-Stiftung",
        "abschluss": ["bachelor", "master", "promotion"],
        "faecher": ["alle"],
        "min_note": 2.0,
        "religion": None,
        "keywords": ["csu", "christlich", "sozial", "konservativ"],
        "foerderung": "bis 1.350€/Monat",
        "deadline": "15. Oktober & 15. April",
        "email": "stipendien@hss.de",
        "link": "https://www.hss.de",
        "anforderungen": "Christlich-soziale Überzeugung, gesellschaftliches Engagement",
    },
]

# ============================================================
# MATCHING FUNKTION
# ============================================================

def match_stipendien(profil: dict) -> list:
    """Findet passende Stipendien basierend auf Nutzerprofil"""
    matches = []
    abschluss = profil.get("abschluss", "").lower()
    fach = profil.get("fach", "").lower()
    note = float(profil.get("note", 3.0))
    hintergrund = profil.get("hintergrund", "").lower()
    engagement = profil.get("engagement", "").lower()

    combined_text = f"{hintergrund} {engagement} {fach}"

    for stip in ALLE_STIPENDIEN:
        score = 0

        # Abschluss passt?
        if abschluss not in stip["abschluss"] and "alle" not in stip["abschluss"]:
            continue

        # Note ausreichend?
        if note > stip["min_note"]:
            continue

        # Fach passt?
        if "alle" not in stip["faecher"]:
            fach_match = any(f in fach for f in stip["faecher"])
            if not fach_match:
                continue

        # Score berechnen
        score += 1  # Basis

        # Religion/Hintergrund Match
        if stip["religion"] and stip["religion"] in combined_text:
            score += 3

        # Keywords Match
        for kw in stip["keywords"]:
            if kw in combined_text:
                score += 1

        matches.append({"stipendium": stip, "score": score})

    # Sortieren nach Score
    matches.sort(key=lambda x: x["score"], reverse=True)
    return [m["stipendium"] for m in matches[:10]]  # Top 10


# ============================================================
# AI PIPELINE
# ============================================================

def generate_bewerbung(stipendium: dict, profil: dict, doc_text: str) -> str:
    """Delegiert an zip_content_builder"""
    from zip_content_builder import erstelle_bewerbungsschreiben
    return erstelle_bewerbungsschreiben(stipendium, profil, doc_text)


def save_as_docx(text: str, path: Path, title: str):
    """Speichert Text als Word-Dokument"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # Titel
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run(title)
    r.bold = True
    r.font.size = Pt(12)
    doc.add_paragraph()

    for line in text.split('\n'):
        if line.strip():
            p = doc.add_paragraph(line)
            p.style.font.size = Pt(11)

    doc.save(path)


def create_zip(profil: dict, stipendien_list: list,
               doc_paths: list, user_folder: Path) -> Path:
    """Erstellt ZIP mit allen Bewerbungsmappen"""

    zip_path = user_folder / "Meine_Stipendienbewerbungen.zip"

    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for stip in stipendien_list:
            folder_name = stip['name'][:40].replace(' ', '_').replace('/', '-')

            # Docs lesen für Kontext
            doc_text = ""
            for dp in doc_paths:
                if dp.exists():
                    try:
                        d = Document(dp)
                        doc_text += "\n".join([p.text for p in d.paragraphs if p.text.strip()])
                    except:
                        pass

            # Alle Inhalte generieren
            from zip_content_builder import (
                erstelle_uebersicht, erstelle_fragenliste,
                erstelle_uebungen, erstelle_bewerbungsschreiben
            )
            bewerbung   = erstelle_bewerbungsschreiben(stip, profil, doc_text)
            uebersicht  = erstelle_uebersicht(stip)
            fragenliste = erstelle_fragenliste(stip, profil)
            uebungen    = erstelle_uebungen(stip, profil)

            # Bewerbungsschreiben als DOCX
            docx_path = user_folder / f"Bewerbung_{folder_name}.docx"
            save_as_docx(bewerbung, docx_path, stip['name'])
            zf.write(docx_path, f"{folder_name}/Bewerbungsschreiben.docx")

            # Texte direkt als .txt in ZIP
            zf.writestr(f"{folder_name}/Stipendium_Uebersicht.txt",           uebersicht)
            zf.writestr(f"{folder_name}/Fragenliste_Motivationsschreiben.txt", fragenliste)
            zf.writestr(f"{folder_name}/Uebungen_Haeufige_Fragen.txt",        uebungen)

            # Originaldocs einfügen
            for dp in doc_paths:
                if dp.exists():
                    zf.write(dp, f"{folder_name}/{dp.name}")

            time.sleep(0.5)

    return zip_path


# ============================================================
# TELEGRAM HANDLER
# ============================================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Start & Willkommen"""
    context.user_data.clear()

    name = update.effective_user.first_name or "dort"

    text = (
        f"👋 Hallo {name}! Willkommen bei *DeinStipendium.de* 🎓\n\n"
        "Wir helfen Studierenden in Deutschland dabei, "
        "die richtigen Stipendien zu finden — und erstellen "
        "deine kompletten Bewerbungsunterlagen automatisch mit KI.\n\n"
        "━━━━━━━━━━━━━━━━━━━━━━\n"
        "✅ *Passende Stipendien finden* (aus 500+ Quellen)\n"
        "✅ *Bewerbungsschreiben generieren* (Claude + GPT-4)\n"
        "✅ *Fertige Mappe als ZIP* – sofort zum Abschicken\n"
        "━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "💡 *Wie es funktioniert:*\n"
        "Du beantwortest 5 kurze Fragen → ich finde deine Stipendien "
        "→ du lädst deine Dokumente hoch → ich erstelle alles fertig.\n\n"
        "Bereit? Los geht's! 👇\n\n"
        "*Welchen Abschluss machst du gerade?*"
    )

    keyboard = [
        [InlineKeyboardButton("🎓 Bachelor", callback_data="abschluss_bachelor")],
        [InlineKeyboardButton("📚 Master", callback_data="abschluss_master")],
        [InlineKeyboardButton("🔬 Promotion / PhD", callback_data="abschluss_promotion")],
    ]

    await update.message.reply_text(
        text,
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )
    return ASK_ABSCHLUSS


async def got_abschluss(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Abschluss gespeichert"""
    query = update.callback_query
    await query.answer()

    abschluss = query.data.replace("abschluss_", "")
    context.user_data["abschluss"] = abschluss

    labels = {"bachelor": "Bachelor", "master": "Master", "promotion": "Promotion"}
    await query.edit_message_text(f"✅ {labels[abschluss]} — gut!\n\n📖 *Was studierst du?*\n\nZ.B.: Medizin, Informatik, BWL, Jura, Psychologie...", parse_mode="Markdown")
    return ASK_FACH


async def got_fach(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Fach gespeichert"""
    fach = update.message.text.strip()
    # Sicherstellen dass es kein versehentlicher Befehl ist
    if fach.lower() in ["start", "hallo", "hi", "hey", "/start"]:
        await update.message.reply_text("Bitte schreib deinen Studiengang, z.B.: *Medizin*, *Informatik*, *BWL*", parse_mode="Markdown")
        return ASK_FACH
    context.user_data["fach"] = fach
    context.user_data["name"] = update.message.from_user.first_name

    await update.message.reply_text(
        f"✅ {update.message.text} — interessant!\n\n"
        "📊 *Wie ist dein Notendurchschnitt?*\n\n"
        "Schreib einfach z.B.: `1.8` oder `2.3`",
        parse_mode="Markdown"
    )
    return ASK_NOTE


async def got_note(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Note gespeichert"""
    try:
        note_text = update.message.text.replace(",", ".")
        note = float(note_text)
        context.user_data["note"] = note
    except:
        await update.message.reply_text("Bitte schreib die Note als Zahl, z.B. `1.8`", parse_mode="Markdown")
        return ASK_NOTE

    await update.message.reply_text(
        "✅ Notiert!\n\n"
        "🌍 *Erzähl mir etwas über dich:*\n\n"
        "Z.B. Herkunft, Sprachen, besondere Umstände, "
        "Religionszugehörigkeit (wichtig für manche Stipendien)...\n\n"
        "_Schreib einfach frei, 2-3 Sätze reichen._",
        parse_mode="Markdown"
    )
    return ASK_HINTERGRUND


async def got_hintergrund(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Hintergrund gespeichert"""
    context.user_data["hintergrund"] = update.message.text

    await update.message.reply_text(
        "✅ Verstanden!\n\n"
        "🤝 *Was machst du neben dem Studium?*\n\n"
        "Z.B. Ehrenamt, Verein, Studentenrat, Forschung, "
        "Nebenjob, soziales Engagement...",
        parse_mode="Markdown"
    )
    return ASK_ENGAGEMENT


async def got_engagement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Engagement gespeichert → Matching"""
    context.user_data["engagement"] = update.message.text

    await update.message.reply_text("🔍 Ich suche passende Stipendien für dich...")

    profil = context.user_data
    matches = match_stipendien(profil)
    context.user_data["matches"] = matches

    if not matches:
        await update.message.reply_text(
            "😔 Leider keine genauen Treffer. Aber probier es mit anderen Angaben!\n"
            "Tippe /start für einen neuen Versuch."
        )
        return ConversationHandler.END

    # Ergebnisse anzeigen
    text = f"🎯 *Ich habe {len(matches)} passende Stipendien gefunden!*\n\n"
    for i, s in enumerate(matches, 1):
        text += f"*{i}. {s['name']}*\n"
        text += f"   💰 {s['foerderung']}\n"
        text += f"   📅 Deadline: {s['deadline']}\n\n"

    text += "👆 Für welche möchtest du Bewerbungsunterlagen erstellen?\n\n"
    text += "➡️ Schick mir jetzt deine Dokumente (Lebenslauf, Motivationsschreiben als PDF oder Word)\n"
    text += "Oder tippe /überspringen wenn du noch keine Dokumente hast."

    await update.message.reply_text(text, parse_mode="Markdown")
    context.user_data["uploaded_docs"] = []
    return ASK_DOCS


async def got_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Dokument empfangen"""
    doc = update.message.document
    if not doc:
        await update.message.reply_text("Bitte schick eine Datei (PDF oder DOCX).")
        return ASK_DOCS

    user_id = update.effective_user.id
    user_folder = WORK_DIR / str(user_id)
    user_folder.mkdir(exist_ok=True)

    file = await context.bot.get_file(doc.file_id)
    file_path = user_folder / doc.file_name
    await file.download_to_drive(file_path)

    context.user_data.setdefault("uploaded_docs", []).append(str(file_path))

    await update.message.reply_text(
        f"✅ *{doc.file_name}* empfangen!\n\n"
        "Noch mehr Dokumente? Oder tippe /fertig zum Starten.\nOder /ueberspringen wenn du keine Dokumente hast.",
        parse_mode="Markdown"
    )
    return ASK_DOCS


async def skip_docs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ohne Dokumente weiter"""
    context.user_data["uploaded_docs"] = []
    return await start_processing(update, context)


async def fertig_docs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Dokumente fertig"""
    return await start_processing(update, context)


async def start_processing(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Pipeline starten"""
    profil = context.user_data
    matches = profil.get("matches", [])
    doc_paths = [Path(p) for p in profil.get("uploaded_docs", [])]

    if not matches:
        await update.message.reply_text("Keine Stipendien gefunden. Tippe /start für neu.")
        return ConversationHandler.END

    user_id = update.effective_user.id
    user_folder = WORK_DIR / str(user_id)
    user_folder.mkdir(exist_ok=True)

    await update.message.reply_text(
        f"⚙️ *Erstelle {len(matches)} Bewerbungsmappen...*\n\n"
        f"Ca. {len(matches) * 2}-{len(matches) * 3} Minuten. ☕",
        parse_mode="Markdown"
    )

    try:
        zip_path = create_zip(profil, matches, doc_paths, user_folder)

        # Nutzer bekommt ZIP
        await update.message.reply_text(
            f"✅ *Fertig! {len(matches)} Mappen erstellt.*\n\n"
            "📦 Pro Stipendium:\n"
            "• Bewerbungsschreiben (Claude + GPT-4)\n"
            "• Fragenliste für Motivationsschreiben\n"
            "• Häufige Fragen + Musterantworten\n"
            "• Stipendium-Übersicht\n"
            "• Deine Originaldokumente\n\n"
            "🔒 _Deine Dokumente werden nach dem Versand gelöscht._\n"
            "Viel Erfolg! 🎓",
            parse_mode="Markdown"
        )
        await context.bot.send_document(
            chat_id=update.effective_chat.id,
            document=open(zip_path, 'rb'),
            filename="Meine_Stipendienbewerbungen.zip",
            caption="🎓 Deine Bewerbungsmappen — DeinStipendium.de"
        )

        # Dokumente nach dem Versand loeschen
        shutil.rmtree(user_folder, ignore_errors=True)

    except Exception as e:
        await update.message.reply_text(
            f"❌ Fehler: {str(e)[:200]}\n\nBitte erneut versuchen."
        )

    return ConversationHandler.END




async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Abgebrochen. Tippe /start für einen neuen Versuch.",
        reply_markup=ReplyKeyboardRemove()
    )
    return ConversationHandler.END


async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "ℹ️ *DeinStipendium Bot*\n\n"
        "/start – Neue Suche starten\n"
        "/fertig – Dokumente fertig hochgeladen\n"
        "/ueberspringen – Ohne Dokumente weiter\n"
        "/abbrechen – Abbrechen",
        parse_mode="Markdown"
    )


# ============================================================
# MAIN
# ============================================================

def main():
    print("=" * 50)
    print("DeinStipendium Bot startet...")
    print("=" * 50)

    app = Application.builder().token(TELEGRAM_TOKEN).build()

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            ASK_ABSCHLUSS: [
                CallbackQueryHandler(got_abschluss, pattern="^abschluss_"),
                CommandHandler("start", start),
            ],
            ASK_FACH: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, got_fach),
                CommandHandler("start", start),
            ],
            ASK_NOTE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, got_note),
                CommandHandler("start", start),
            ],
            ASK_HINTERGRUND: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, got_hintergrund),
                CommandHandler("start", start),
            ],
            ASK_ENGAGEMENT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, got_engagement),
                CommandHandler("start", start),
            ],
            ASK_DOCS: [
                MessageHandler(filters.Document.ALL, got_document),
                CommandHandler("fertig", fertig_docs),
                CommandHandler("ueberspringen", skip_docs),
                CommandHandler("start", start),
            ],
        },
        fallbacks=[CommandHandler("abbrechen", cancel)],
        allow_reentry=True,
    )

    app.add_handler(conv_handler)
    app.add_handler(CommandHandler("help", help_cmd))

    print("✓ Bot läuft! @DeinStipendium_Bot")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()

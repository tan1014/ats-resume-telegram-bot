"""
ATS Resume Analyzer Telegram Bot
=================================
A Telegram bot that:
  1. Analyzes resumes against job descriptions (ATS score + missing keywords)
  2. Generates a fully ATS-optimized resume using Google Gemini AI

Setup:
  1. pip install -r requirements.txt
  2. Set BOT_TOKEN (Telegram) and GEMINI_API_KEY (Google AI Studio)
  3. python ats_bot.py
"""

import os
import re
import logging
import textwrap
from collections import Counter

import google.genai as genai
from google.genai import types as genai_types

import pdfplumber
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF

from telegram import Update, ForceReply
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# ──────────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────────

# 🔑 Replace the string below with your actual Telegram Bot token
# You can get one from @BotFather on Telegram
BOT_TOKEN = "8394253612:AAF_sitEUAHWGtTAhNzRRSzkhoRMHgTmVKY"

# 🔑 Google Gemini API Key — get yours free at https://aistudio.google.com/app/apikey
GEMINI_API_KEY = "AIzaSyBMBcTjR7Dtsy-4gCv5F5E93J31MmsaTnY"
# Client is initialized per-request using GEMINI_API_KEY

# Directory where temporary files (downloaded PDFs, generated DOCX) are stored
TEMP_DIR = "temp_files"
os.makedirs(TEMP_DIR, exist_ok=True)

# Conversation states
RESUME, JOB_DESCRIPTION, GEN_RESUME = range(3)

# ──────────────────────────────────────────────
# LOGGING
# ──────────────────────────────────────────────

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# ──────────────────────────────────────────────
# COMMON STOP-WORDS (filtered out during analysis)
# ──────────────────────────────────────────────

STOP_WORDS = {
    "a", "an", "the", "and", "or", "but", "in", "on", "at", "to", "for",
    "of", "with", "by", "from", "is", "it", "as", "be", "was", "were",
    "are", "been", "being", "have", "has", "had", "do", "does", "did",
    "will", "would", "could", "should", "may", "might", "shall", "can",
    "this", "that", "these", "those", "not", "no", "nor", "so", "if",
    "then", "than", "too", "very", "just", "about", "above", "after",
    "again", "all", "also", "am", "any", "because", "before", "below",
    "between", "both", "during", "each", "few", "further", "get", "got",
    "he", "her", "here", "him", "his", "how", "i", "into", "its", "let",
    "me", "more", "most", "my", "new", "now", "only", "other", "our",
    "out", "over", "own", "re", "s", "same", "she", "some", "such",
    "t", "their", "them", "there", "they", "through", "under", "until",
    "up", "us", "we", "what", "when", "where", "which", "while", "who",
    "whom", "why", "you", "your", "able", "etc", "using", "use", "used",
    "well", "work", "working", "experience", "role", "job", "company",
    "team", "including", "including", "within", "across", "ensure",
    "strong", "required", "preferred", "must", "years", "year",
}


# ──────────────────────────────────────────────
# HELPER FUNCTIONS
# ──────────────────────────────────────────────


def extract_text_from_pdf(pdf_path: str) -> str:
    """
    Extract all text from a PDF file using pdfplumber.

    Args:
        pdf_path: Path to the PDF file.

    Returns:
        A single string containing all text found in the PDF.
    """
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text.strip()


def tokenize(text: str) -> list[str]:
    """
    Convert text to lowercase tokens, removing punctuation and stop-words.

    Args:
        text: Raw text string.

    Returns:
        List of meaningful keyword tokens.
    """
    # Keep only letters, digits, and spaces
    cleaned = re.sub(r"[^a-zA-Z0-9\s]", " ", text.lower())
    tokens = cleaned.split()
    # Filter out stop-words and very short tokens
    return [t for t in tokens if t not in STOP_WORDS and len(t) > 1]


def analyze_resume(resume_text: str, jd_text: str) -> dict:
    """
    Compare resume text against a job description to produce:
      - ATS match score (percentage)
      - List of missing keywords
      - Keyword frequency counts

    Args:
        resume_text: Extracted text from the resume PDF.
        jd_text: Job description text provided by the user.

    Returns:
        Dictionary with keys: score, matched, missing, jd_keywords, resume_keywords
    """
    # Tokenize both texts
    jd_tokens = tokenize(jd_text)
    resume_tokens = tokenize(resume_text)

    # Build sets of unique keywords
    jd_keywords = set(jd_tokens)
    resume_keywords = set(resume_tokens)

    # Find matched and missing keywords
    matched_keywords = jd_keywords & resume_keywords
    missing_keywords = jd_keywords - resume_keywords

    # Calculate ATS score as percentage of JD keywords found in resume
    if len(jd_keywords) == 0:
        score = 0.0
    else:
        score = round((len(matched_keywords) / len(jd_keywords)) * 100, 2)

    # Count how often each JD keyword appears in the resume
    resume_counter = Counter(resume_tokens)

    return {
        "score": score,
        "matched": sorted(matched_keywords),
        "missing": sorted(missing_keywords),
        "jd_keywords": sorted(jd_keywords),
        "resume_keywords": sorted(resume_keywords),
        "resume_counter": resume_counter,
    }


def generate_suggestions(missing_keywords: list[str], score: float) -> list[str]:
    """
    Generate actionable improvement suggestions based on the analysis.

    Args:
        missing_keywords: Keywords present in the JD but absent from the resume.
        score: The ATS match score.

    Returns:
        List of suggestion strings.
    """
    suggestions = []

    if score < 50:
        suggestions.append(
            "⚠️ Your ATS score is below 50%. Consider a major revision "
            "to align your resume with the job description."
        )

    if missing_keywords:
        # Group missing keywords into categories for clearer advice
        skill_hints = [kw for kw in missing_keywords if len(kw) > 3]
        suggestions.append(
            "📝 Add the following keywords/skills to your resume:\n   • "
            + "\n   • ".join(skill_hints[:20])  # cap at 20 for readability
        )

    suggestions.append(
        "📊 Include measurable achievements (e.g., 'Increased sales by 30%') "
        "to strengthen your resume."
    )
    suggestions.append(
        "🛠️ Add relevant projects that demonstrate hands-on experience "
        "with the required technologies."
    )
    suggestions.append(
        "🎓 List relevant certifications and training to boost credibility."
    )
    suggestions.append(
        "📄 Use a clean, ATS-friendly resume format with standard headings "
        "like 'Experience', 'Skills', 'Education', and 'Projects'."
    )

    return suggestions


def create_improved_resume(
    original_text: str,
    matched_keywords: list[str],
    missing_keywords: list[str],
    suggestions: list[str],
    output_path: str,
) -> str:
    """
    Generate an improved resume as a .docx file by merging the original
    resume content with missing keywords and improvement suggestions.

    Args:
        original_text: The text extracted from the original resume.
        missing_keywords: Keywords to add.
        suggestions: Improvement suggestions.
        output_path: File path for the generated .docx.

    Returns:
        The output_path of the created file.
    """
    doc = Document()
    
    # Define Professional Blue color for headings
    from docx.shared import RGBColor, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    def add_horizontal_line(parent):
        p = parent.add_paragraph()
        p_pr = p._element.get_or_add_pPr()
        p_border = OxmlElement('w:pBdr')
        bottom_border = OxmlElement('w:bottom')
        bottom_border.set(qn('w:val'), 'single')
        bottom_border.set(qn('w:sz'), '4')
        bottom_border.set(qn('w:space'), '1')
        bottom_border.set(qn('w:color'), '1C3678') # Professional Blue
        p_border.append(bottom_border)
        p_pr.append(p_border)
        p.paragraph_format.space_after = Pt(2)

    # ── Header ──
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_run = name_para.add_run("ATS OPTIMIZED PROFILE")
    name_run.font.size = Pt(22)
    name_run.bold = True
    name_run.font.color.rgb = RGBColor(28, 54, 120)

    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact_run = contact_para.add_run("Optimization Service | support@atsbot.com | +91 0000000000")
    contact_run.font.size = Pt(9)
    contact_run.font.color.rgb = RGBColor(100, 100, 100)
    add_horizontal_line(doc)

    # ── SKILLS Section ──
    h = doc.add_paragraph()
    h_run = h.add_run("SKILLS & CORE COMPETENCIES")
    h_run.font.size = Pt(14)
    h_run.bold = True
    h_run.font.color.rgb = RGBColor(28, 54, 120)
    add_horizontal_line(doc)

    all_skills = sorted(list(set(matched_keywords + missing_keywords)))
    if all_skills:
        p = doc.add_paragraph()
        p.add_run("Technical Stack: ").bold = True
        p.add_run(", ".join(all_skills))
        p.paragraph_format.space_after = Pt(12)

    # ── EXPERIENCE Section ──
    h = doc.add_paragraph()
    h_run = h.add_run("PROFESSIONAL EXPERIENCE & PROJECTS")
    h_run.font.size = Pt(14)
    h_run.bold = True
    h_run.font.color.rgb = RGBColor(28, 54, 120)
    add_horizontal_line(doc)
    
    for paragraph in original_text.split("\n"):
        stripped = paragraph.strip()
        if stripped:
            p = doc.add_paragraph(stripped)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.0

    # ── SUGGESTIONS Section ──
    if suggestions:
        doc.add_page_break()
        h = doc.add_paragraph()
        h_run = h.add_run("ATS OPTIMIZATION RECOMMENDATIONS")
        h_run.font.size = Pt(14)
        h_run.bold = True
        h_run.font.color.rgb = RGBColor(28, 54, 120)
        add_horizontal_line(doc)
        for suggestion in suggestions:
            doc.add_paragraph(suggestion, style="List Bullet")

    doc.save(output_path)
    return output_path


def create_improved_resume_pdf(
    original_text: str,
    matched_keywords: list[str],
    missing_keywords: list[str],
    suggestions: list[str],
    output_path: str,
) -> str:
    """
    Generate an improved resume as a .pdf file using fpdf2.

    Args:
        original_text: The text extracted from the original resume.
        missing_keywords: Keywords to add.
        suggestions: Improvement suggestions.
        output_path: File path for the generated .pdf.

    Returns:
        The output_path of the created file.
    """
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    def clean_text(text):
        if not text:
            return ""
        text = text.replace("\u2013", "-").replace("\u2014", "-")
        text = text.replace("\u2018", "'").replace("\u2019", "'")
        text = text.replace("\u201c", '"').replace("\u201d", '"')
        text = text.replace("\u2022", "*")
        return text.encode("latin-1", "ignore").decode("latin-1")

    # Blue Color (28, 54, 120)
    blue = (28, 54, 120)

    # ── Header ──
    pdf.set_font("helvetica", "B", 24)
    pdf.set_text_color(*blue)
    pdf.cell(0, 15, "ATS OPTIMIZED PROFILE", ln=True, align="C")
    pdf.set_font("helvetica", "", 9)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(0, 5, "Optimization Service | support@atsbot.com | +91 0000000000", ln=True, align="C")
    pdf.ln(2)
    pdf.set_draw_color(*blue)
    pdf.set_line_width(0.5)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(8)

    # ── SKILLS Section ──
    pdf.set_font("helvetica", "B", 14)
    pdf.set_text_color(*blue)
    pdf.cell(0, 8, "SKILLS & CORE COMPETENCIES", ln=True)
    pdf.set_draw_color(*blue)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(4)

    all_skills = sorted(list(set(matched_keywords + missing_keywords)))
    if all_skills:
        pdf.set_font("helvetica", "B", 10)
        pdf.set_text_color(0, 0, 0)
        pdf.write(6, "Technical Stack: ")
        pdf.set_font("helvetica", "", 10)
        pdf.multi_cell(0, 6, clean_text(", ".join(all_skills)))
        pdf.ln(6)

    # ── EXPERIENCE Section ──
    pdf.set_font("helvetica", "B", 14)
    pdf.set_text_color(*blue)
    pdf.cell(0, 8, "PROFESSIONAL EXPERIENCE & PROJECTS", ln=True)
    pdf.set_draw_color(*blue)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(4)

    pdf.set_font("helvetica", "", 9)
    pdf.set_text_color(50, 50, 50)
    for paragraph in original_text.split("\n"):
        stripped = paragraph.strip()
        if stripped:
            pdf.multi_cell(0, 4.5, clean_text(stripped))
            pdf.ln(1)
    
    # ── IMPROVEMENTS Section ──
    if suggestions:
        pdf.add_page()
        pdf.set_font("helvetica", "B", 14)
        pdf.set_text_color(*blue)
        pdf.cell(0, 8, "ATS OPTIMIZATION RECOMMENDATIONS", ln=True)
        pdf.set_draw_color(*blue)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(4)
        pdf.set_font("helvetica", "", 10)
        pdf.set_text_color(0, 0, 0)
        for suggestion in suggestions:
            pdf.multi_cell(0, 6, f"- {clean_text(suggestion)}")
            pdf.ln(2)

    pdf.output(output_path)
    return output_path


# ──────────────────────────────────────────────
# TELEGRAM BOT HANDLERS
# ──────────────────────────────────────────────


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Handle the /start command.
    Greets the user and asks them to upload their resume PDF.
    """
    user = update.message.from_user
    logger.info("User %s (%s) started the bot.", user.first_name, user.id)
    welcome_message = (
        "👋 *Welcome to the ATS Resume Analyzer Bot!*\n\n"
        "I will help you optimize your resume for Applicant Tracking Systems.\n\n"
        "Here's how it works:\n"
        "1️⃣ Upload your resume as a *PDF* file\n"
        "2️⃣ Send me the *Job Description* (text or PDF)\n"
        "3️⃣ I'll analyze your resume and provide:\n"
        "   • ATS Match Score\n"
        "   • Missing Keywords\n"
        "   • Improvement Suggestions\n"
        "   • An improved resume (.docx)\n\n"
        "📎 *Please upload your resume PDF now:*"
    )
    await update.message.reply_text(
        welcome_message, parse_mode="Markdown"
    )
    return RESUME


async def handle_resume(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Handle the uploaded resume PDF.
    Downloads the file, extracts text, and asks for the job description.
    """
    user = update.message.from_user
    user_id = user.id
    logger.info("User %s (%s) uploaded a resume.", user.first_name, user_id)

    # Check if a document was sent
    document = update.message.document
    if document is None:
        await update.message.reply_text(
            "❌ Please upload a *PDF file* as a document (not as a photo).",
            parse_mode="Markdown",
        )
        return RESUME

    # Verify it's a PDF
    if document.mime_type != "application/pdf":
        await update.message.reply_text(
            "❌ The file must be a *PDF*. Please upload a valid PDF resume.",
            parse_mode="Markdown",
        )
        return RESUME

    # Download the PDF
    pdf_path = os.path.join(TEMP_DIR, f"{user_id}_resume.pdf")
    file = await document.get_file()
    await file.download_to_drive(pdf_path)

    # Extract text from the PDF
    try:
        resume_text = extract_text_from_pdf(pdf_path)
    except Exception as e:
        logger.error("Error extracting text from PDF: %s", e)
        await update.message.reply_text(
            "❌ Could not extract text from the PDF. "
            "Please make sure it's a valid, text-based PDF (not a scanned image)."
        )
        return RESUME

    if not resume_text.strip():
        await update.message.reply_text(
            "❌ The uploaded PDF appears to be empty or contains only images.\n"
            "Please upload a text-based PDF resume."
        )
        return RESUME

    # Store the extracted text in user context for later use
    context.user_data["resume_text"] = resume_text
    context.user_data["pdf_path"] = pdf_path

    await update.message.reply_text(
        "✅ *Resume uploaded successfully!*\n\n"
        "📋 Now, please *paste the Job Description* as text or *upload it as a PDF*:",
        parse_mode="Markdown",
    )
    return JOB_DESCRIPTION


async def handle_job_description(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    """
    Handle the job description text.
    Analyzes the resume against the JD, generates results, and sends them back.
    """
    user = update.message.from_user
    user_id = user.id
    
    # Check if JD is a document (PDF) or text
    if update.message.document:
        document = update.message.document
        if document.mime_type != "application/pdf":
            await update.message.reply_text("❌ Job Description must be a *PDF* or *text* message.", parse_mode="Markdown")
            return JOB_DESCRIPTION
        
        # Download and extract text
        jd_pdf_path = os.path.join(TEMP_DIR, f"{user_id}_jd.pdf")
        file = await document.get_file()
        await file.download_to_drive(jd_pdf_path)
        try:
            jd_text = extract_text_from_pdf(jd_pdf_path)
            # Cleanup JD PDF immediately
            if os.path.exists(jd_pdf_path):
                os.remove(jd_pdf_path)
        except Exception as e:
            logger.error("Error extracting text from JD PDF: %s", e)
            await update.message.reply_text("❌ Could not extract text from the JD PDF.")
            return JOB_DESCRIPTION
    else:
        jd_text = update.message.text

    if not jd_text or not jd_text.strip():
        await update.message.reply_text("❌ Job Description cannot be empty.")
        return JOB_DESCRIPTION

    logger.info("User %s (%s) sent a job description.", user.first_name, user_id)

    # Retrieve the stored resume text
    resume_text = context.user_data.get("resume_text", "")
    if not resume_text:
        await update.message.reply_text(
            "❌ Something went wrong. Please start over with /start."
        )
        return ConversationHandler.END

    # Send a "processing" message
    processing_msg = await update.message.reply_text("⏳ Analyzing your resume...")

    # ── Step 1: Analyze the resume ──
    analysis = analyze_resume(resume_text, jd_text)
    score = analysis["score"]
    matched = analysis["matched"]
    missing = analysis["missing"]

    # ── Step 2: Generate suggestions ──
    suggestions = generate_suggestions(missing, score)

    # ── Step 3: Build the results message ──
    # Score emoji based on percentage
    if score >= 80:
        score_emoji = "🟢"
    elif score >= 50:
        score_emoji = "🟡"
    else:
        score_emoji = "🔴"

    results_message = (
        f"📊 *ATS Resume Analysis Results*\n"
        f"{'─' * 30}\n\n"
        f"{score_emoji} *ATS Match Score: {score}%*\n\n"
        f"✅ *Matched Keywords ({len(matched)}):*\n"
    )

    if matched:
        results_message += "```\n" + ", ".join(matched[:30]) + "\n```\n\n"
    else:
        results_message += "_None_\n\n"

    results_message += f"❌ *Missing Keywords ({len(missing)}):*\n"

    if missing:
        results_message += "```\n" + ", ".join(missing[:30]) + "\n```\n\n"
    else:
        results_message += "_None — Great job!_\n\n"

    results_message += "💡 *Suggestions:*\n"
    for i, suggestion in enumerate(suggestions, 1):
        results_message += f"{i}. {suggestion}\n"

    # Send results (split into chunks if too long)
    try:
        await processing_msg.edit_text(results_message, parse_mode="Markdown")
    except Exception:
        # If message is too long for edit, send as a new message
        await update.message.reply_text(results_message, parse_mode="Markdown")

    # ── Step 4: Generate improved resumes ──
    docx_path = os.path.join(TEMP_DIR, f"{user_id}_improved_resume.docx")
    pdf_output_path = os.path.join(TEMP_DIR, f"{user_id}_improved_resume.pdf")

    # Generate DOCX
    docx_success = False
    try:
        create_improved_resume(resume_text, matched, missing, suggestions, docx_path)
        docx_success = True
    except Exception as e:
        logger.error("Error generating DOCX: %s", e)
        await update.message.reply_text("⚠️ Could not generate the Word (.docx) file.")

    # Generate PDF
    pdf_success = False
    try:
        create_improved_resume_pdf(resume_text, matched, missing, suggestions, pdf_output_path)
        pdf_success = True
    except Exception as e:
        logger.error("Error generating PDF: %s", e)
        # Avoid spamming the user if one fails, but log it
        if not docx_success:
            await update.message.reply_text("⚠️ Could not generate the PDF (.pdf) file.")

    # ── Step 5: Send the improved resume files ──
    if docx_success:
        try:
            with open(docx_path, "rb") as doc_file:
                await update.message.reply_document(
                    document=doc_file,
                    filename="Improved_Resume.docx",
                    caption="📄 Word Version (.docx)",
                )
        except Exception as e:
            logger.error("Error sending DOCX: %s", e)

    if pdf_success:
        try:
            with open(pdf_output_path, "rb") as pdf_file:
                await update.message.reply_document(
                    document=pdf_file,
                    filename="Improved_Resume.pdf",
                    caption="📄 PDF Version (.pdf)",
                )
        except Exception as e:
            logger.error("Error sending PDF: %s", e)

    if not docx_success and not pdf_success:
        await update.message.reply_text(
            "❌ Sorry, I encountered an error generating both resume files."
        )

    # ── Cleanup temporary files ──
    paths_to_cleanup = [
        context.user_data.get("pdf_path"),
        docx_path,
        pdf_output_path
    ]
    for path in paths_to_cleanup:
        if path and os.path.exists(path):
            try:
                os.remove(path)
            except OSError:
                pass

    # Clear user data
    context.user_data.clear()

    await update.message.reply_text(
        "✅ *Analysis complete!*\n\n"
        "Want to analyze another resume? Just type /start to begin again.",
        parse_mode="Markdown",
    )

    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """
    Handle the /cancel command.
    Cancels the current conversation and clears user data.
    """
    # Cleanup any temporary files
    pdf_path = context.user_data.get("pdf_path")
    if pdf_path and os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except OSError:
            pass

    context.user_data.clear()

    await update.message.reply_text(
        "❌ Operation cancelled.\n\nType /start to begin again.",
        parse_mode="Markdown",
    )
    return ConversationHandler.END


# ──────────────────────────────────────────────
# AI RESUME GENERATOR — Gemini Integration
# ──────────────────────────────────────────────

ATS_PROMPT_TEMPLATE = """
You are an expert resume writer and ATS optimization system.
Your task is to FULLY TRANSFORM the given resume text into a highly optimized, ATS-friendly, job-ready resume.

INSTRUCTIONS:
1. Output ONLY the final resume — no explanations, no suggestions, no ATS scores.
2. Use these sections ONLY: Header, Skills, Projects, Training/Certifications, Achievements, Education.
3. Rewrite ALL bullet points with strong action verbs (Engineered, Developed, Implemented, Optimized, Designed).
4. Add measurable/implied impact to every bullet point.
5. Insert relevant ATS keywords naturally (Java, Python, OOP, DSA, REST APIs, DBMS, SDLC, Agile, Git, MySQL).
6. For each project: 3–5 strong bullet points highlighting architecture, tech, and real-world impact.
7. Organize Skills into: Languages | Frameworks & APIs | Tools | Core Concepts.
8. Use clean formatting, consistent dates, no raw URLs at the bottom.
9. DO NOT fabricate experience — only enhance the provided content.

RESUME TEXT TO OPTIMIZE:
{resume_text}

Output: Only the final, polished, ATS-optimized resume.
"""


async def gen_resume_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """Handle /generate_resume command — ask the user to upload their PDF CV."""
    await update.message.reply_text(
        "🤖 *AI Resume Generator — Powered by Google Gemini*\n\n"
        "I will transform your CV into a fully ATS-optimized, job-ready resume.\n\n"
        "📎 *Please upload your CV as a PDF file now:*",
        parse_mode="Markdown",
    )
    return GEN_RESUME


async def handle_gen_resume_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """Download the uploaded PDF, extract text, call Gemini AI, return optimized resume."""
    user = update.message.from_user
    user_id = user.id

    document = update.message.document
    if document is None or document.mime_type != "application/pdf":
        await update.message.reply_text(
            "❌ Please upload your CV as a *PDF* file.",
            parse_mode="Markdown",
        )
        return GEN_RESUME

    # Download PDF
    pdf_path = os.path.join(TEMP_DIR, f"{user_id}_gen_cv.pdf")
    file = await document.get_file()
    await file.download_to_drive(pdf_path)

    # Extract text
    try:
        resume_text = extract_text_from_pdf(pdf_path)
    except Exception as e:
        logger.error("Error extracting PDF for gen_resume: %s", e)
        await update.message.reply_text("❌ Could not read the PDF. Please upload a text-based PDF.")
        return GEN_RESUME

    if not resume_text.strip():
        await update.message.reply_text("❌ The PDF appears to be empty or image-only.")
        return GEN_RESUME

    processing_msg = await update.message.reply_text(
        "⏳ *Generating your ATS-optimized resume using Google Gemini AI...*\n"
        "This may take 10–20 seconds.",
        parse_mode="Markdown",
    )

    # Call Gemini AI
    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        prompt = ATS_PROMPT_TEMPLATE.format(resume_text=resume_text)
        response = client.models.generate_content(
            model="gemini-2.0-flash",
            contents=prompt,
        )
        optimized_text = response.text
    except Exception as e:
        logger.error("Gemini API error: %s", e)
        await processing_msg.edit_text("❌ AI generation failed. Please try again later.")
        _cleanup([pdf_path])
        return ConversationHandler.END

    # Build output files
    docx_path = os.path.join(TEMP_DIR, f"{user_id}_ats_resume.docx")
    pdf_out_path = os.path.join(TEMP_DIR, f"{user_id}_ats_resume.pdf")

    try:
        _build_resume_docx(optimized_text, docx_path)
    except Exception as e:
        logger.error("DOCX generation error: %s", e)
        docx_path = None

    try:
        _build_resume_pdf(optimized_text, pdf_out_path)
    except Exception as e:
        logger.error("PDF generation error: %s", e)
        pdf_out_path = None

    await processing_msg.edit_text(
        "✅ *Your ATS-Optimized Resume is ready!*\n\n"
        "📄 Sending your files now...",
        parse_mode="Markdown",
    )

    if docx_path and os.path.exists(docx_path):
        with open(docx_path, "rb") as f:
            await update.message.reply_document(
                document=f,
                filename="ATS_Optimized_Resume.docx",
                caption="📄 Word Version (.docx)",
            )

    if pdf_out_path and os.path.exists(pdf_out_path):
        with open(pdf_out_path, "rb") as f:
            await update.message.reply_document(
                document=f,
                filename="ATS_Optimized_Resume.pdf",
                caption="📄 PDF Version (.pdf)",
            )

    _cleanup([pdf_path, docx_path, pdf_out_path])
    context.user_data.clear()

    await update.message.reply_text(
        "✅ *Done!* Your AI-optimized resume is ready to submit.\n\n"
        "Want to also check your ATS score against a job description? Use /start",
        parse_mode="Markdown",
    )
    return ConversationHandler.END


def _build_resume_docx(text: str, output_path: str) -> None:
    """Write the AI-generated resume text into a clean, professional .docx file."""
    from docx.shared import RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()

    def add_hr(parent):
        p = parent.add_paragraph()
        pPr = p._element.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "4")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "1C3678")
        pBdr.append(bottom)
        pPr.append(pBdr)
        p.paragraph_format.space_after = Pt(2)

    blue = RGBColor(28, 54, 120)
    lines = text.split("\n")

    for line in lines:
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph()
            continue

        # Detect section headings (all-caps or ##-style)
        is_heading = (
            stripped.startswith("##")
            or stripped.startswith("**")
            or (stripped.isupper() and len(stripped) > 3)
        )
        clean = stripped.lstrip("#* ").rstrip("* ")

        if is_heading:
            p = doc.add_paragraph()
            run = p.add_run(clean.upper())
            run.bold = True
            run.font.size = Pt(12)
            run.font.color.rgb = blue
            add_hr(doc)
        elif stripped.startswith("-") or stripped.startswith("•"):
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(stripped.lstrip("-• "))
            p.paragraph_format.space_after = Pt(1)
        else:
            p = doc.add_paragraph(clean)
            p.paragraph_format.space_after = Pt(2)

    doc.save(output_path)


def _build_resume_pdf(text: str, output_path: str) -> None:
    """Write the AI-generated resume text into a clean .pdf file."""
    from fpdf import FPDF

    def sanitize(t: str) -> str:
        replacements = {
            "\u2013": "-", "\u2014": "-",
            "\u2018": "'", "\u2019": "'",
            "\u201c": '"', "\u201d": '"',
            "\u2022": "*", "\u2019": "'",
        }
        for k, v in replacements.items():
            t = t.replace(k, v)
        return t.encode("latin-1", "ignore").decode("latin-1")

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    blue = (28, 54, 120)

    for line in text.split("\n"):
        stripped = line.strip()
        if not stripped:
            pdf.ln(3)
            continue

        is_heading = (
            stripped.startswith("##")
            or stripped.startswith("**")
            or (stripped.isupper() and len(stripped) > 3)
        )
        clean = sanitize(stripped.lstrip("#* ").rstrip("* "))

        if is_heading:
            pdf.set_font("helvetica", "B", 12)
            pdf.set_text_color(*blue)
            pdf.cell(0, 7, clean.upper(), ln=True)
            pdf.set_draw_color(*blue)
            pdf.set_line_width(0.4)
            pdf.line(10, pdf.get_y(), 200, pdf.get_y())
            pdf.ln(3)
        elif stripped.startswith("-") or stripped.startswith("*"):
            pdf.set_font("helvetica", "", 9.5)
            pdf.set_text_color(40, 40, 40)
            bullet_text = clean.lstrip("-* ")
            pdf.multi_cell(0, 5, f"  \u2022  {bullet_text}")
            pdf.ln(1)
        else:
            pdf.set_font("helvetica", "", 10)
            pdf.set_text_color(20, 20, 20)
            pdf.multi_cell(0, 5.5, clean)
            pdf.ln(1)

    pdf.output(output_path)


def _cleanup(paths: list) -> None:
    """Remove a list of temporary file paths safely."""
    for path in paths:
        if path and os.path.exists(path):
            try:
                os.remove(path)
            except OSError:
                pass


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Handle the /help command."""
    help_text = (
        "🤖 *ATS Resume Analyzer Bot - Help*\n\n"
        "*Commands:*\n"
        "/start            – Analyze resume vs job description\n"
        "/generate_resume  \u2013 AI-powered ATS resume generator \U0001f680\n"
        "/cancel           – Cancel the current operation\n"
        "/help             – Show this help message\n\n"
        "*How to use (ATS Analysis):*\n"
        "1. Send /start\n"
        "2. Upload your resume as a PDF\n"
        "3. Paste the job description as text or PDF\n"
        "4. Get your ATS score, missing keywords, and improved resume!\n\n"
        "*How to use (AI Resume Generator):*\n"
        "1. Send /generate_resume\n"
        "2. Upload your CV as a PDF\n"
        "3. Receive a fully ATS-optimized resume (.docx + .pdf) powered by Gemini AI!\n"
    )
    await update.message.reply_text(help_text, parse_mode="Markdown")


# ──────────────────────────────────────────────
# MAIN — Wire everything together
# ──────────────────────────────────────────────


def main() -> None:
    """
    Entry point: builds the Telegram bot application,
    registers handlers, and starts polling for updates.
    """
    # Validate that the token has been set
    if BOT_TOKEN == "YOUR_BOT_TOKEN_HERE":
        print("=" * 50)
        print("ERROR: Please set your Telegram Bot token!")
        print("Open ats_bot.py and replace 'YOUR_BOT_TOKEN_HERE'")
        print("with the token you received from @BotFather.")
        print("=" * 50)
        return

    # Create the Application
    application = ApplicationBuilder().token(BOT_TOKEN).build()

    # ── ATS Analyzer conversation (existing) ──
    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            RESUME: [MessageHandler(filters.Document.ALL, handle_resume)],
            JOB_DESCRIPTION: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, handle_job_description),
                MessageHandler(filters.Document.PDF, handle_job_description),
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    # ── AI Resume Generator conversation (new) ──
    gen_resume_handler = ConversationHandler(
        entry_points=[CommandHandler("generate_resume", gen_resume_start)],
        states={
            GEN_RESUME: [MessageHandler(filters.Document.PDF, handle_gen_resume_pdf)],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    # Register handlers
    application.add_handler(conv_handler)
    application.add_handler(gen_resume_handler)
    application.add_handler(CommandHandler("help", help_command))

    # Start the bot (polling mode)
    print("[BOT] ATS Resume Analyzer Bot is running...")
    print("[BOT] /start         -> ATS score + missing keywords")
    print("[BOT] /generate_resume -> AI-powered ATS resume generator")
    print("[BOT] Press Ctrl+C to stop.")
    application.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()

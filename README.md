# 🤖 ATS Resume Analyzer & AI Resume Generator — Telegram Bot

An AI-powered Telegram bot that analyzes resumes against job descriptions and generates ATS-optimized, job-ready resumes using Google Gemini AI.

---

## 💡 Problem Statement
Most resumes fail Applicant Tracking Systems (ATS) due to poor keyword optimization and formatting. This bot automates resume analysis and enhancement, helping candidates improve their chances of getting shortlisted.

## ✨ Features

| Feature | Command |
|---|---|
| ATS Score + Missing Keywords + Improved Resume | `/start` |
| AI-Powered ATS Resume Generator (.docx + .pdf) | `/generate_resume` |

---

## 🚀 Key Highlights
1. Automated ATS score calculation based on job description matching
2. Intelligent keyword extraction and gap analysis
3. AI-powered resume rewriting using Google Gemini
4. Generates both PDF and DOCX optimized resumes
5. End-to-end workflow via Telegram chat interface

---

## ✨ Features

📊 ATS Score calculation with missing keyword detection
🤖 AI-powered resume optimization using Gemini
📄 Resume generation in PDF and DOCX formats
💬 Interactive Telegram bot workflow

---

## 🚀 Setup

### 1. Clone the repository
```bash
git clone https://github.com/YOUR_USERNAME/YOUR_REPO_NAME.git
cd YOUR_REPO_NAME
```

### 2. Create a virtual environment (recommended)
```bash
python -m venv venv
venv\Scripts\activate   # Windows
```

### 3. Install dependencies
```bash
pip install -r requirements.txt
```

### 4. Configure API Keys

Open `ats_bot.py` and set:

```python
BOT_TOKEN = "YOUR_TELEGRAM_BOT_TOKEN"       # From @BotFather
GEMINI_API_KEY = "YOUR_GEMINI_API_KEY"       # From https://aistudio.google.com/app/apikey
```

### 5. Run the bot
```bash
python ats_bot.py
```

---

## 📋 Commands

| Command | Description |
|---|---|
| `/start` | Start ATS resume analysis (upload resume PDF + job description) |
| `/generate_resume` | Upload your CV PDF → get a fully ATS-optimized resume |
| `/help` | Show help and usage guide |
| `/cancel` | Cancel the current flow |

---

## 🛠️ Tech Stack

- **Python 3.10+**
- **python-telegram-bot** — Telegram integration
- **pdfplumber** — PDF text extraction
- **python-docx** — Word document generation
- **fpdf2** — PDF generation
- **google-genai** — Google Gemini AI (ATS resume generation)

---

## 📁 Project Structure

```
├── ats_bot.py          # Main bot code
├── requirements.txt    # Python dependencies
├── README.md           # This file
└── temp_files/         # Auto-created; stores temporary files during bot operation
```

---

## ⚠️ Security Note

> Do **not** commit your real API keys to a public repository.  
> Use environment variables or a `.env` file for production deployments.

---

## 📄 License

This project is provided for educational and personal use.

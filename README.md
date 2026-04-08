# 🤖 ATS Resume Analyzer & AI Resume Generator — Telegram Bot

A Python Telegram bot that:
1. **Analyzes** your resume against a job description (ATS score, missing keywords, suggestions)
2. **Generates** a fully ATS-optimized resume from your CV using **Google Gemini 2.0 Flash AI**

---

## ✨ Features

| Feature | Command |
|---|---|
| ATS Score + Missing Keywords + Improved Resume | `/start` |
| AI-Powered ATS Resume Generator (.docx + .pdf) | `/generate_resume` |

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

# 🤖 AI Cold Email Bot for Internships & Jobs

An automated outreach machine that reads your company database, uses the Google Gemini AI to research each company, writes highly-personalized cold emails connecting your resume to their specific challenges, attaches your CV, and sends them via Gmail SMTP.

## ✨ Features
- **AI Personalization:** Uses `gemini-3.6-flash` to scrape company websites and write 100-word, spam-proof, highly tailored emails.
- **Automated Sending:** Integrates with Gmail to send emails automatically.
- **Anti-Spam:** Adds random delays (45-120s) between emails and sends in plain text to ensure high deliverability.
- **Duplicate Protection:** Tracks who you've already emailed to prevent double-sending.
- **Dry Run Mode:** Preview exactly what the AI will write before actually sending anything.

## 🚀 5-Minute Setup

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure Your Profile
1. Rename `config.example.json` to `config.json`
2. Open `config.json` and fill in your name, university, skills, and top 2 experience bullets. (The AI will use these to pitch you).
3. Place your Resume/CV PDF in the same folder and update the `"cv_path"` in the config.

### 3. Add API Keys
1. **Gemini API Key:** Get a free API key from [Google AI Studio](https://aistudio.google.com/app/apikey) and paste it into `"gemini_api_key"`.
2. **Gmail App Password:** To send emails, you need a 16-character App Password. 
   - Go to your Google Account -> Security -> 2-Step Verification -> App Passwords.
   - Create one for "Mail" and paste it into `"app_password"`.

### 4. Prepare Your Database
Edit `sample_database.csv` (or create your own Excel/CSV file). You need columns like:
`company_name`, `contact_name`, `contact_email`, `sector`, `funding`, `website`.

## 💻 How to Run

**1. Dry Run (Preview Mode - Highly Recommended)**
Run this first. It will scrape the websites, generate the AI emails, and print them to the console *without* sending them.
```bash
python cold_email_bot.py
```

**2. Send a Test Email (To just one company)**
```bash
python cold_email_bot.py --send --row 0
```

**3. Send to Everyone**
```bash
python cold_email_bot.py --send
```

## 🛠️ Customizing the AI Prompt
If you want to tweak how the AI writes the emails, open `cold_email_bot.py` and modify the `prompt` variable inside the `generate_email_ai` function. 

*Disclaimer: Ensure you comply with local email outreach and spam laws (like CAN-SPAM) when using this tool.*

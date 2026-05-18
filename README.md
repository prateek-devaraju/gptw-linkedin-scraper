# Great Place To Work (GPTW) LinkedIn Jobs Scraper

A modular, robust scraping system to extract LinkedIn job listings for companies that have won Great Place To Work (GPTW) UK awards. 

This repository was specifically built to filter for **Sales roles** across various company sizes, but it is fully customisable via AI code assistants like ChatGPT, Claude, and GitHub Copilot/Codex.

---

## 🚀 How It Works

The system is split into two safe, modular steps to avoid rate-limiting and handle LinkedIn's anti-bot measures gracefully.

### **Step 1: Finding the Companies (The Lists)**
The `step1_*.py` scripts go to the Great Place To Work UK website, extract all winning companies for a specific size category (Small, Medium, Large, Super Large), visit their GPTW profile pages, and extract their LinkedIn URLs and websites.
- **Output:** `linkedin_links_[size]_[date].xlsx`

### **Step 2: Scraping the Jobs**
The `step2_*.py` scripts read the Excel files generated in Step 1. They log into LinkedIn (just once!), navigate to each company's jobs page, click "Show all jobs", and paginate through all results.
- It filters jobs by **Role** (Sales) and **Location** (UK).
- **Output:** `jobs_[size]_[date].xlsx`

*(We also included `step1_missing_companies.py` and `step2_missing_companies_jobs.py` to compare past years' winners with current winners and scrape those too!)*

---

## 🛠️ Step-by-Step Setup Instructions

### 1. Prerequisites
You need Python installed on your computer. If you don't have it, download it from [python.org](https://www.python.org/).

### 2. Install Dependencies
Open your terminal (or Command Prompt / PowerShell) and run:
```bash
pip install playwright openpyxl beautifulsoup4
playwright install chromium
```

### 3. Add Your LinkedIn Credentials
Open the `step2_*.py` scripts in a text editor. Look near the top of the file for the configuration section:
```python
LINKEDIN_EMAIL    = "YOUR_EMAIL_HERE"
LINKEDIN_PASSWORD = "YOUR_PASSWORD_HERE"
```
Replace the placeholder text with your actual LinkedIn login details.

### 4. Run the Scripts
Always run Step 1 before Step 2. 
Open your terminal in the script's folder and run:

**For Small Companies:**
```bash
python step1_linkedin_links_small.py
python step2_linkedin_jobs_small.py
```
*(Repeat the above for `_medium`, `_large`, or `_superlarge` scripts).*

> ⚠️ **IMPORTANT**: When running the Step 2 scripts, a Chrome window will open. **You must manually log into LinkedIn in that window within 3 minutes.** Once you get past any CAPTCHAs or 2FA and see your LinkedIn feed, the script will automatically take over!

---

## 🎯 How to Change the Target Roles (Important!)

This system was specifically designed to hunt for **Sales** roles (Account Executive, BDR, Account Manager, etc.). 

If you want to search for different roles (e.g., Software Engineering, Marketing, HR), you need to update the `SALES_KEYWORDS` list in the `step2_*.py` files.

**Example: Changing to Software Engineering Roles:**
Open a `step2_*.py` file, find the keyword list, and change it:
```python
# Change this list:
SALES_KEYWORDS = [
    "software engineer",
    "developer",
    "full stack",
    "frontend",
    "backend",
    "devops",
    "programmer"
]
```
You can do the same for the `UK_KEYWORDS` list if you want to target jobs in a different country!

---

## 🤖 Using This Code with AI Assistants (ChatGPT, Claude, Codex)

Because this code is heavily commented and modular, it is extremely easy to modify using AI. If you don't know how to code, you can just paste the code into an AI chat and ask for modifications.

**Here is how to instruct different AIs:**

### 1. Claude / ChatGPT (Web Interface)
- Open a chat and upload or paste the content of one of the `step2_*.py` files.
- **Prompt Example:** *"I am running this LinkedIn scraper. Please modify the keywords and logic so that instead of Sales roles in the UK, it searches for 'Marketing Manager' and 'SEO Specialist' roles based in the United States or Remote."*
- Copy the updated code, save it, and run it!

### 2. GitHub Copilot / Cursor (In your code editor)
- Highlight the `SALES_KEYWORDS` block and the `is_sales_job()` function.
- Open the AI prompt (e.g., `Cmd+I` or `Ctrl+I`).
- **Prompt Example:** *"Refactor this to look for Finance and Accounting roles. Update the function names to match."*

### 3. Adding New Features via AI
Want to scrape salaries? Want to send a Slack notification when jobs are found? Paste the script into an AI and ask:
- *"Modify this Python Playwright script to also extract the salary range if it is present on the LinkedIn job card."*
- *"Add a webhook call to the end of this script that sends a summary message to Discord with the total number of jobs found."*

---

## ⚠️ Safety & Anti-Ban Features
Scraping LinkedIn can be risky. This code includes deliberate safety mechanisms:
- **Single Browser Tab:** It doesn't spam requests.
- **Human-like Delays:** It waits 30-60 seconds between companies when jobs are found, and 8-15 seconds when none are found.
- **Random Scrolling:** It simulates human mouse wheels.
- **Do not remove these delays.** If you make the script run too fast, LinkedIn will permanently ban your account.

🕷️ B2B Email Scraper v2 — Precise Business Search
A powerful Python tool that automates the discovery of business contact emails by scraping websites found through targeted search queries. Designed for B2B lead generation with smart filtering, blacklisting, and professional Excel output.

📌 Overview
This scraper searches the web for businesses matching a specific query, visits each website, extracts all contact emails, and exports the results into a clean, formatted Excel file — ready for outreach campaigns.

✨ Features

🔍 Smart web search via DuckDuckGo (no API key required)
🌐 Multi-depth scraping — home page + contact pages
📧 Email extraction from HTML content and mailto: links
🚫 Domain blacklist — filters out marketplaces, social media, directories
✅ Domain whitelist — optionally restrict results to specific TLDs (e.g. .cl)
📊 Professional Excel output with two sheets:

Leads B2B — full results with company name, domain, URL, and emails
Solo Emails — clean email-only list for quick export


⏱️ Configurable crawl speed to avoid rate limiting


🛠️ Tech Stack
ToolPurposePython 3.xCore languagerequestsHTTP requestsBeautifulSoup4HTML parsingddgsDuckDuckGo searchopenpyxlExcel file generationlxmlFast HTML parserreRegex email extraction

⚙️ Installation
bashpip install requests beautifulsoup4 ddgs openpyxl lxml

🚀 Usage

Open google map.py
Edit the configuration section at the top:

pythonQUERY          = "juguetería tienda juguetes providencia santiago"
MAX_RESULTADOS = 200        # Max sites to visit
PROFUNDIDAD    = 2          # 1 = home only, 2 = home + contact pages
PAUSA_SEGUNDOS = 3          # Seconds between requests
ARCHIVO_SALIDA = r"C:\your\path\leads_b2b.xlsx"

Run the script:

bashpython "google map.py"

Open the generated .xlsx file in your Desktop folder.


🎯 Query Best Practices
❌ Avoid (too generic)✅ Recommended (specific)retail stores chilejuguetería providencia santiagobusiness contactrelojería las condes contactocompanies santiagoclínica dental miraflores email

Tip: Add "contacto" or "email" at the end of your query for better results.


📊 Output Example
The Excel file contains two sheets:
Sheet 1 — Leads B2B:
#CompanyDomainURLEmails FoundCount1Juguetería ABCjuguetes-abc.clhttps://...contacto@juguetes-abc.cl1
Sheet 2 — Solo Emails:
CompanyEmailDomainJuguetería ABCcontacto@juguetes-abc.cljuguetes-abc.cl

🚫 Blacklisted Domains
The scraper automatically skips:

Marketplaces: mercadolibre.cl, yapo.cl
Social media: facebook.com, instagram.com, linkedin.com
Job boards: indeed.com, computrabajo.com
Government sites: sii.cl, chileatiende.cl
Generic directories and aggregators


📁 Project Structure
b2b-email-scraper/
│
├── google map.py       # Main scraper script
└── README.md           # Project documentation

⚠️ Disclaimer
This tool is intended for educational and legitimate B2B lead generation purposes only. Always comply with the terms of service of websites you scrape and applicable data privacy laws (e.g. GDPR, local regulations). The author is not responsible for misuse of this tool.

👨‍💻 Author
German Meins
Data Analyst | Python Developer
GitLab Profile
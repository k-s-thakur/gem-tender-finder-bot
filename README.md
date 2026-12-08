# GeM Portal Bid Scraper Bot

GeM (Government e-Marketplace) वेबसाइट (`https://bidplus.gem.gov.in/all-bids`) से किसी भी जिले या कीवर्ड के सारे टेंडर्स/बिड्स को ऑटोमैटिक स्क्रैप करके एक्सेल शीट (.xlsx) में डाउनलोड करने वाला बॉट।

---

## 🌟 मुख्य विशेषताएं (Features)

1. **किसी भी जिले या कीवर्ड का विकल्प (Custom District / Keyword Filter):**
   - आप सर्च बॉक्स में `dantewada`, `raipur`, `bastar`, `bhopal` या कोई भी जिला/कीवर्ड डाल सकते हैं।

2. **ऑटोमैटिक पेज नेविगेशन (Auto Pagination):**
   - बॉट पहले पेज से लेकर आखिरी पेज तक खुद ही सारे पेजों को नेविगेट (`Next` बटन क्लिक) करता है और पूरे रिकॉर्ड्स निकालता है।

3. **आइटम का पूरा नाम (Full Hover Item Names):**
   - वेबसाइट पर जो नाम कट जाते हैं (`...`), बॉट उनके होवर/पॉपओवर के अंदर मौजूद पूरा नाम (`data-content`) निकाल कर एक्सेल में लिखता है।

4. **डायरेक्ट डाउनलोड लिंक (Direct Clickable Bid Document Links):**
   - एक्सेल शीट में बिड नंबर (BID NO) पर क्लिक करने पर सीधे GeM का ओरिजिनल बिड डॉक्यूमेंट (PDF/Webpage) खुल जाएगा।

5. **प्रोफेशनल एक्सेल शीट (Styled Excel Export):**
   - कलर कोडेड हेडर, रैप टेक्स्ट, ऑटोमैटिक कॉलम विड्थ, और ऑल्टरनेटिंग रो कलर्स।

6. **दोहरे तरीके से चलाने की सुविधा (GUI + CLI):**
   - ग्राफिकल डेस्कटॉप ऐप (GUI) और कमांड-लाइन (CLI) दोनों उपलब्ध हैं।

---

## 📂 फ़ाइल संरचना (Project Files)

- `gem_gui.py` - आसान ग्राफिकल इंटरफेस (Desktop App)
- `gem_bot.py` - कोर स्क्रैपर स्क्रिप्ट (CLI & Engine)
- `run_gui.bat` - डबल क्लिक करके GUI खोलने के लिए
- `run_cli.bat` - डबल क्लिक करके कमांड लाइन में चलाने के लिए
- `requirements.txt` - Python dependencies (`playwright`, `openpyxl`)

---

## 🚀 इस्तेमाल कैसे करें (How to Run)

### Setup
```bash
pip install -r requirements.txt
playwright install chromium
```

### तरीका 1: आसान GUI (Desktop App) - सबसे आसान

1. बस `run_gui.bat` फ़ाइल पर **डबल क्लिक** करें।
2. विंडो खुलेगी:
   - **District / Keyword:** अपना जिला (जैसे `dantewada`) टाइप करें।
   - **Pages:** `All Pages` या जितने पेज चाहिए चुनें।
   - **Save Excel File:** जहाँ फ़ाइल सेव करनी है वो फ़ोल्डर चुनें।
3. **"▶ Start Scraping & Download Excel"** बटन पर क्लिक करें।
4. काम पूरा होते ही **"📊 Open Excel File"** बटन दबाइए और एक्सेल शीट खुल जाएगी।

---

### तरीका 2: Command Line (CLI)

टर्मिनल में रन करें:

```bash
# 1. सीधे दंतेवाड़ा के सभी बिड्स डाउनलोड करने के लिए:
python gem_bot.py --search "dantewada" --pages all

# 2. किसी अन्य जिले (जैसे raipur) के लिए:
python gem_bot.py --search "raipur" --output "raipur_bids.xlsx"

# 3. इंटरएक्टिव मोड (आपसे जिला पूछेगा):
python gem_bot.py
```

#### CLI विकल्प:
- `--search` या `-s` : जिला या सर्च कीवर्ड (डिफ़ॉल्ट: dantewada)
- `--pages` या `-p` : पेजों की संख्या (जैसे `5` या `all`)
- `--output` या `-o` : आउटपुट एक्सेल फ़ाइल का नाम (जैसे `my_bids.xlsx`)
- `--show-browser` : अगर आप ब्राउज़र को स्क्रीन पर खुलता देखना चाहते हैं

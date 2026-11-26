# 🎓 University Syllabus Research Assistant

An automated Streamlit web application that searches, extracts, and verifies unit-wise university syllabi into structured Excel workbooks using **Google Gemini AI** and **SerpAPI**.

## ✨ Key Features
- **Automated Web Search:** Prioritizes official university domains (`.ac.in`, `.edu.in`) and excludes unverified secondary hosts.
- **Full-Document PDF & HTML Parsing:** Reads complete syllabus documents using overlapping text chunks so unit-level details are preserved.
- **Grounding Verification:** Cross-checks extracted unit topics against the source document and flags low-match entries for manual review.
- **Crash-Resilient Caching:** Saves progress per university so large batch runs can resume safely.
- **Structured Excel Export:** Outputs unit-wise syllabus rows alongside **Coverage Summary** and **Research Sources** sheets.

## 🚀 Setup & Local Run

1. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

2. **Run the Streamlit app:**
   ```bash
   streamlit run app.py
   ```

3. **Configure in the App Sidebar:**
   - Enter your **SerpAPI Key** and **Gemini API Key**.
   - Upload your `University.xlsx` list (and optional `University_Templet.xlsx`).
   - Select your target courses (e.g., `B.Com, M.Com`) and click **Start research**.
## 🌐 Live Dashboard
👉 **[Launch University Syllabus Research Assistant](https://streamlit.app)**

### Dashboard Preview
![App Dashboard](dashboard.png)


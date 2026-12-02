import json
import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from io import BytesIO
from zipfile import BadZipFile
import pandas as pd
import streamlit as st
from pypdf import PdfReader
from docx import Document
from jobspy import scrape_jobs
from google import genai

st.set_page_config(page_title="AI Resume Job Finder", layout="wide")

# Hide "Skip to main content" link
st.markdown(
    """
    <style>
    a[href="#main-content"], [data-testid="stSkipToMainContent"], .stSkipToMainContent {
        display: none !important;
    }
    </style>
    """,
    unsafe_allow_html=True
)

st.title("AI Resume-Based Job Finder & ATS Resume Tailor")

# Automatically falls back to the next model if one hits a 503 high-demand spike
FALLBACK_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite"
]
BATCH_SIZE = 10  # Score 10 jobs per Gemini API call

# Searchable list of 20 job portals (5 native jobspy + 15 extended via Google Jobs & direct links)
JOB_PORTALS = {
    "LinkedIn": {"type": "native", "site": "linkedin"},
    "Naukri": {"type": "native", "site": "naukri"},
    "Indeed": {"type": "native", "site": "indeed"},
    "Glassdoor": {"type": "native", "site": "glassdoor"},
    "Google Jobs": {"type": "native", "site": "google"},
    "Foundit (Monster)": {
        "type": "extended",
        "query_tag": "foundit",
        "url": "https://www.foundit.in/srp/results?query={q}&locations={city}&postedDate=7"
    },
    "iimjobs": {
        "type": "extended",
        "query_tag": "iimjobs",
        "url": "https://www.iimjobs.com/search/{q_dash}-jobs"
    },
    "Instahyre": {
        "type": "extended",
        "query_tag": "instahyre",
        "url": "https://www.instahyre.com/search-jobs/"
    },
    "Wellfound": {
        "type": "extended",
        "query_tag": "wellfound",
        "url": "https://wellfound.com/jobs"
    },
    "Hirist": {
        "type": "extended",
        "query_tag": "hirist",
        "url": "https://www.hirist.tech/search/{q_dash}-jobs"
    },
    "Shine": {
        "type": "extended",
        "query_tag": "shine",
        "url": "https://www.shine.com/job-search/{q_dash}-jobs-in-{city_dash}"
    },
    "TimesJobs": {
        "type": "extended",
        "query_tag": "timesjobs",
        "url": "https://www.timesjobs.com/candidate/job-search.html?searchType=personalizedSearch&txtKeywords={q}&txtLocation={city}"
    },
    "Cutshort": {
        "type": "extended",
        "query_tag": "cutshort",
        "url": "https://cutshort.io/jobs"
    },
    "FinCrimeCareers": {
        "type": "extended",
        "query_tag": "fincrimecareers",
        "url": "https://www.fincrimecareers.com/jobs/?q={q}&l={city}"
    },
    "eFinancialCareers": {
        "type": "extended",
        "query_tag": "efinancialcareers",
        "url": "https://www.efinancialcareers.com/search/?q={q}&location={city}"
    },
    "Apna": {
        "type": "extended",
        "query_tag": "apna",
        "url": "https://apna.co/jobs"
    },
    "SimplyHired": {
        "type": "extended",
        "query_tag": "simplyhired",
        "url": "https://www.simplyhired.co.in/search?q={q}&l={city}"
    },
    "Jooble": {
        "type": "extended",
        "query_tag": "jooble",
        "url": "https://in.jooble.org/SearchResult?ukw={q}&rgns={city}"
    },
    "WorkIndia": {
        "type": "extended",
        "query_tag": "workindia",
        "url": "https://www.workindia.in/jobs/"
    },
    "Freshersworld": {
        "type": "extended",
        "query_tag": "freshersworld",
        "url": "https://www.freshersworld.com/jobs/jobsearch/{q_dash}-jobs-in-{city_dash}"
    }
}

GCC_COMPANIES = {
    "Citi": {
        "aliases": ["citi", "citibank"],
        "url": "https://jobs.citi.com/location/india-jobs/287/1269750/2/search-jobs"
    },
    "NatWest": {
        "aliases": ["natwest", "natwest group", "rbs"],
        "url": "https://jobs.natwestgroup.com/search/jobs/in/country/india"
    },
    "BNY": {
        "aliases": ["bny", "bny mellon", "bank of new york"],
        "url": "https://eofe.fa.us2.oraclecloud.com/hcmUI/CandidateExperience/en/sites/BNY-Careers/jobs"
    },
    "Standard Chartered": {
        "aliases": ["standard chartered"],
        "url": "https://jobs.standardchartered.com/"
    },
    "HSBC": {
        "aliases": ["hsbc"],
        "url": "https://mycareer.hsbc.com/en_GB/external/SearchJobs"
    },
    "JPMorgan": {
        "aliases": ["jpmorgan", "jp morgan", "jpmorgan chase"],
        "url": "https://jpmc.fa.oraclecloud.com/hcmUI/CandidateExperience/en/sites/CX_1001/requisitions"
    },
    "Barclays": {
        "aliases": ["barclays"],
        "url": "https://search.jobs.barclays/"
    },
    "Deutsche Bank": {
        "aliases": ["deutsche bank"],
        "url": "https://careers.db.com/"
    },
    "MUFG": {
        "aliases": ["mufg"],
        "url": "https://careers.mufgamericas.com/"
    },
    "Northern Trust": {
        "aliases": ["northern trust"],
        "url": "https://careers.northerntrust.com/"
    },
    "ANZ": {
        "aliases": ["anz"],
        "url": "https://careers.anz.com/"
    },
    "Bank of America": {
        "aliases": ["bank of america", "bofa"],
        "url": "https://careers.bankofamerica.com/en-us/job-search"
    },
    "TCS": {
        "aliases": ["tcs", "tata consultancy"],
        "url": "https://ibegin.tcs.com/iBegin/login"
    },
    "Cognizant (CTS)": {
        "aliases": ["cognizant", "cts"],
        "url": "https://careers.cognizant.com/india-en/"
    },
    "Accenture": {
        "aliases": ["accenture"],
        "url": "https://www.accenture.com/in-en/careers/jobsearch"
    },
    "Genpact": {
        "aliases": ["genpact"],
        "url": "https://careers.genpact.com/"
    },
    "EY": {
        "aliases": ["ey", "ernst & young"],
        "url": "https://careers.ey.com/"
    },
    "Deloitte": {
        "aliases": ["deloitte"],
        "url": "https://jobsindia.deloitte.com/"
    },
    "FIS": {
        "aliases": ["fis", "fis global"],
        "url": "https://careers.fisglobal.com/"
    },
    "Fiserv": {
        "aliases": ["fiserv"],
        "url": "https://www.careers.fiserv.com/"
    },
    "Wise": {
        "aliases": ["wise"],
        "url": "https://wise.jobs/"
    },
    "Stripe": {
        "aliases": ["stripe"],
        "url": "https://stripe.com/jobs/search"
    }
}

# --- Sidebar Configuration ---
api_key = ""
try:
    if "GEMINI_API_KEY" in st.secrets:
        api_key = st.secrets["GEMINI_API_KEY"]
except Exception:
    pass

# Silently use Secrets when available; only show input box if running locally without Secrets
if not api_key:
    api_key = st.sidebar.text_input("Gemini API Key", type="password")

location = st.sidebar.text_input("Target Location", value="Chennai, India")
max_days = st.sidebar.slider("Posted within (Days)", 1, 14, 5)
results_per_query = st.sidebar.slider("Jobs per portal (per search query)", 3, 15, 5)

selected_portals = st.sidebar.multiselect(
    "Select Job Portals (type to search)",
    options=list(JOB_PORTALS.keys()),
    default=["LinkedIn", "Naukri", "Indeed", "Glassdoor", "Google Jobs"]
)

selected_gccs = st.sidebar.multiselect(
    "Select Target GCCs / Banks (type to search)",
    options=list(GCC_COMPANIES.keys()),
    default=list(GCC_COMPANIES.keys())
)

# --- Helper Functions ---
def extract_resume_text(file_bytes, filename):
    if not file_bytes:
        return ""
    lower_name = filename.lower()
    if lower_name.endswith(".pdf"):
        try:
            reader = PdfReader(BytesIO(file_bytes))
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        except Exception:
            return ""
    if lower_name.endswith(".docx"):
        try:
            doc = Document(BytesIO(file_bytes))
        except BadZipFile:
            st.error(
                "This .docx file appears incomplete or is not a valid Word (.docx) archive. "
                "Please download/open the file locally first or save/export it as a fresh .docx and try again."
            )
            st.stop()
        except Exception as e:
            st.error(f"Could not open the .docx file: {e}")
            st.stop()

        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if p.text.strip():
                            parts.append(p.text)
        return "\n".join(parts)
    return ""

def clean_json_text(raw_text):
    if not raw_text:
        return ""
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    return cleaned

def parse_json_dict(raw_text, fallback):
    try:
        data = json.loads(clean_json_text(raw_text))
        if isinstance(data, list) and len(data) > 0:
            data = data[0]
        return data if isinstance(data, dict) else fallback
    except Exception:
        return fallback

def parse_json_list(raw_text):
    try:
        data = json.loads(clean_json_text(raw_text))
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            for val in data.values():
                if isinstance(val, list):
                    return val
            return [data]
    except Exception:
        pass
    return []

def call_gemini_with_fallback(client, prompt):
    """Try each model in FALLBACK_MODELS with retries to survive 503/429 spikes."""
    last_error = None
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config={"response_mime_type": "application/json"}
                )
                return response.text
            except Exception as e:
                last_error = e
                err_str = str(e).upper()
                if "API_KEY_INVALID" in err_str or "400" in err_str:
                    raise e
                time.sleep(2 * (attempt + 1))
    raise last_error

def analyze_resume(client, resume_text):
    prompt = f"""
    Deeply analyze this resume based on actual work performed, domain expertise, and technical/functional skills (NOT just past job titles).
    Return ONLY valid JSON with these exact keys:
    - "domain": primary industry/domain
    - "experience_years": estimated total years of experience (number)
    - "core_skills": list of top 10 technical, domain, and tool skills
    - "key_responsibilities": short 2-sentence summary of actual day-to-day functions performed
    - "search_queries": list of 4 short job board search queries (2 to 4 words each) built from DOMAIN + SKILLS + FUNCTIONS
    - "sweep_keywords": list of 3 broad single/two-word domain or skill keywords for company-level searches

    Resume:
    {resume_text[:7000]}
    """
    raw = call_gemini_with_fallback(client, prompt)
    return parse_json_dict(raw, {})

def is_within_max_days(date_val, days_limit):
    if pd.isna(date_val) or not str(date_val).strip():
        return True
    text = str(date_val).strip().lower()
    if any(w in text for w in ["today", "just", "hour", "minute"]):
        return True
    if "yesterday" in text:
        return days_limit >= 1
    match = re.search(r"(\d+)\s*day", text)
    if match:
        return int(match.group(1)) <= days_limit
    try:
        posted_date = pd.to_datetime(date_val).date()
        cutoff_date = (datetime.now() - timedelta(days=days_limit)).date()
        return posted_date >= cutoff_date
    except Exception:
        return True

def is_target_company(company_name, chosen_gccs):
    name = str(company_name).lower()
    for gcc in chosen_gccs:
        for alias in GCC_COMPANIES[gcc]["aliases"]:
            if alias in name:
                return True
    return False

def filter_by_selected_portals(df, chosen_portals):
    """Strictly keep only jobs that belong to the user's selected portals."""
    allowed_native = {
        JOB_PORTALS[p]["site"]
        for p in chosen_portals
        if JOB_PORTALS[p]["type"] == "native"
    }
    selected_ext = [
        (p, JOB_PORTALS[p]["query_tag"].lower())
        for p in chosen_portals
        if JOB_PORTALS[p]["type"] == "extended"
    ]
    allow_all_google = "Google Jobs" in chosen_portals

    keep_indices = []
    updated_sites = {}

    for idx, row in df.iterrows():
        site_val = str(row.get("site", "")).lower().strip()
        url_val = str(row.get("job_url", "")).lower()
        direct_val = str(row.get("job_url_direct", "")).lower()
        combined_url = f"{url_val} {direct_val}"

        matched_ext_name = None
        for ext_name, tag in selected_ext:
            if tag in combined_url:
                matched_ext_name = ext_name
                break

        if matched_ext_name:
            keep_indices.append(idx)
            updated_sites[idx] = matched_ext_name
        elif site_val in allowed_native and site_val != "google":
            keep_indices.append(idx)
        elif site_val == "google" and allow_all_google:
            keep_indices.append(idx)

    filtered_df = df.loc[keep_indices].copy()
    if updated_sites:
        for orig_idx, new_site in updated_sites.items():
            filtered_df.at[orig_idx, "site"] = new_site

    return filtered_df.reset_index(drop=True)

def scrape_task(kwargs):
    try:
        df = scrape_jobs(**kwargs)
        if df is not None and not df.empty:
            return df
    except Exception:
        pass
    return None

def score_job_batch(client, profile, batch_items):
    """Score up to 10 jobs in a single Gemini API call with automatic model fallback."""
    prompt = f"""
    Evaluate how well each job fits the candidate based on their ACTUAL SKILLS, DOMAIN, AND RESPONSIBILITIES PERFORMED.
    Do NOT penalize a job just because its title is worded differently from the candidate's past titles.

    Scoring Weights:
    - 40% Core Skills & Tools match
    - 35% Industry Domain & Actual Responsibilities/Functions match
    - 15% Years of Experience / Seniority fit
    - 10% Job Title alignment

    Candidate Profile: {json.dumps(profile)}

    Jobs to Evaluate:
    {json.dumps(batch_items)}

    Return ONLY a valid JSON array with one object per job, using these exact keys:
    - "id": exact integer id from the input job
    - "match_score": integer from 0 to 100
    - "matched_skills": comma-separated string of top 3-4 matching skills/domain areas (or "None")
    - "reason": one short sentence explaining the skill/domain fit or gap
    """
    results_map = {}
    try:
        raw = call_gemini_with_fallback(client, prompt)
        items = parse_json_list(raw)
        for item in items:
            if isinstance(item, dict) and "id" in item:
                try:
                    jid = int(item["id"])
                except Exception:
                    continue
                try:
                    score_int = max(0, min(100, int(float(item.get("match_score", 0)))))
                except Exception:
                    score_int = 0
                skills = item.get("matched_skills", "")
                if isinstance(skills, list):
                    skills = ", ".join(str(s) for s in skills)
                results_map[jid] = {
                    "match_score": score_int,
                    "matched_skills": str(skills),
                    "reason": str(item.get("reason", ""))
                }
    except Exception:
        pass
    return results_map

def replace_paragraph_preserve_style(paragraph, new_text):
    """Replace paragraph text while keeping the first run's font, size, and style."""
    if not paragraph.runs:
        paragraph.text = new_text
        return
    paragraph.runs[0].text = new_text
    for run in paragraph.runs[1:]:
        run.text = ""

def tailor_docx_resume(client, file_bytes, job_title, company, job_desc):
    """Strictly tailor a .docx resume in-place using ONLY truthful data from the original resume."""
    doc = Document(BytesIO(file_bytes))
    para_map = {}
    para_list = []
    seen_elements = set()

    def collect_paragraph(p, pid):
        if p._element in seen_elements:
            return
        seen_elements.add(p._element)
        txt = p.text.strip()
        if len(txt) >= 20:
            para_map[pid] = p
            para_list.append({"id": pid, "text": txt})

    for i, p in enumerate(doc.paragraphs):
        collect_paragraph(p, f"p_{i}")

    for t_i, table in enumerate(doc.tables):
        for r_i, row in enumerate(table.rows):
            for c_i, cell in enumerate(row.cells):
                for p_i, p in enumerate(cell.paragraphs):
                    collect_paragraph(p, f"t_{t_i}_{r_i}_{c_i}_{p_i}")

    prompt = f"""
    You are a strict, factual ATS Resume Optimizer. Your job is to optimize the candidate's existing resume paragraphs for ATS compatibility and alignment with the target Job Description (JD) WITHOUT adding a single piece of fake information.

    Target Job Title: {job_title}
    Target Company: {company}
    Target Job Description / KRA:
    {str(job_desc)[:3000]}

    Original Resume Paragraphs (JSON - THIS IS THE ONLY SOURCE OF TRUTH):
    {json.dumps(para_list[:80])}

    NON-NEGOTIABLE ANTI-HALLUCINATION & ATS RULES:
    1. ZERO FABRICATION: Every skill, tool, software, certification, domain, achievement, and metric in your rewritten text MUST already exist in the Original Resume Paragraphs above. NEVER invent or assume tools, numbers, percentages, years of experience, or responsibilities from the JD that are not in the original resume.
    2. MATCH-ONLY UPDATES: Only incorporate JD keywords/terminology when the candidate's original resume ALREADY demonstrates that exact skill or function. If a JD requirement is NOT in the candidate's resume, DO NOT add it to the resume—list it under "skipped_jd_requirements" instead.
    3. PROTECTED FIELDS: NEVER modify or include IDs for Name, Contact Info, Company Names, Job Titles, Employment Dates, Degrees/Education, or Section Headings. Only update Professional Summary, Core Skills, and Work Experience bullet points.
    4. ATS-FRIENDLY FORMAT: Use clear, standard ATS-parsable phrasing, strong action verbs, and exact matching JD keywords (no buzzword stuffing, no emojis, no special symbols).
    5. PRESERVE LAYOUT: Keep each rewritten paragraph roughly the SAME character length as the original so page breaks and Word formatting stay intact.

    Return ONLY valid JSON with these exact keys:
    - "updates": object mapping paragraph "id" to its ATS-optimized rewritten text (ONLY include paragraphs that genuinely match the JD and were improved)
    - "changes_summary": list of 3-5 short bullet strings explaining the factual ATS optimizations made
    - "skipped_jd_requirements": list of JD skills/requirements intentionally NOT added because they were not found in the original resume
    """
    raw = call_gemini_with_fallback(client, prompt)
    result = parse_json_dict(
        raw, {"updates": {}, "changes_summary": [], "skipped_jd_requirements": []}
    )
    updates = result.get("updates", {})
    changes_summary = result.get("changes_summary", [])
    skipped_reqs = result.get("skipped_jd_requirements", [])

    applied_count = 0
    if isinstance(updates, dict):
        for pid, new_text in updates.items():
            if pid in para_map and isinstance(new_text, str) and new_text.strip():
                replace_paragraph_preserve_style(para_map[pid], new_text.strip())
                applied_count += 1

    output_buf = BytesIO()
    doc.save(output_buf)
    output_buf.seek(0)
    return output_buf.getvalue(), applied_count, changes_summary, skipped_reqs

def tailor_pdf_suggestions(client, resume_text, job_title, company, job_desc):
    """Generate strictly factual ATS-optimized suggestions for PDF uploads."""
    prompt = f"""
    You are a strict, factual ATS Resume Optimizer. Optimize the candidate's resume content for this target Job Description (JD) WITHOUT inventing any fake information.

    Target Job Title: {job_title}
    Target Company: {company}
    Target Job Description / KRA:
    {str(job_desc)[:3000]}

    Original Candidate Resume (ONLY SOURCE OF TRUTH):
    {resume_text[:6000]}

    NON-NEGOTIABLE RULES:
    1. ZERO FABRICATION: Do NOT invent any skill, tool, metric, certification, or responsibility not explicitly present in the Original Candidate Resume.
    2. MATCH-ONLY UPDATES: Only include JD keywords that genuinely match the candidate's actual documented experience.
    3. ATS-FRIENDLY: Use clean, standard ATS terminology and strong action verbs.

    Return ONLY valid JSON with these exact keys:
    - "tailored_summary": rewritten 3-4 line ATS-friendly professional summary using ONLY facts from the original resume
    - "skills_to_highlight": list of matching ATS keywords/skills that exist in BOTH the original resume and the JD
    - "tailored_bullets": list of 5-6 rewritten experience bullets from the original resume optimized for ATS
    - "skipped_jd_requirements": list of JD skills/requirements intentionally NOT added because they were not found in the original resume
    """
    raw = call_gemini_with_fallback(client, prompt)
    return parse_json_dict(raw, {})

# --- Main App Flow ---
uploaded_file = st.file_uploader(
    "Upload your Resume (.docx recommended for exact-format auto-tailoring, or .pdf)",
    type=["docx", "pdf"]
)

if uploaded_file and api_key:
    client = genai.Client(api_key=api_key.strip())

    if st.button("Analyze Resume & Find Matching Jobs"):
        start_time = time.time()

        if not selected_portals:
            st.error("Please select at least one job portal in the sidebar.")
            st.stop()

        file_bytes = uploaded_file.getvalue()
        filename = uploaded_file.name

        with st.spinner("Extracting your domain, skills, and responsibilities..."):
            resume_text = extract_resume_text(file_bytes, filename)
            if not resume_text.strip():
                st.error("Could not extract text from this file. Please upload a text-based DOCX or PDF.")
                st.stop()
            try:
                profile = analyze_resume(client, resume_text)
            except Exception as e:
                st.error(f"Gemini API is temporarily busy or unavailable. Please wait 30 seconds and try again. Details: {e}")
                st.stop()

        search_queries = profile.get("search_queries", [])[:4]
        sweep_keywords = profile.get("sweep_keywords", [])[:3]

        if not search_queries:
            st.error("Could not generate search queries from the resume. Please try again.")
            st.stop()

        hours_limit = max_days * 24
        scrape_tasks = []

        native_sites = [
            JOB_PORTALS[p]["site"]
            for p in selected_portals
            if JOB_PORTALS[p]["type"] == "native"
        ]
        extended_portals = [
            p for p in selected_portals
            if JOB_PORTALS[p]["type"] == "extended"
        ]

        if native_sites:
            for query in search_queries:
                scrape_tasks.append({
                    "site_name": native_sites,
                    "search_term": query,
                    "google_search_term": f"{query} jobs near {location} since {max_days} days ago",
                    "location": location,
                    "results_wanted": results_per_query,
                    "hours_old": hours_limit,
                    "country_indeed": "India"
                })

        for portal_name in extended_portals:
            tag = JOB_PORTALS[portal_name]["query_tag"]
            for query in search_queries[:2]:
                scrape_tasks.append({
                    "site_name": ["google"],
                    "search_term": query,
                    "google_search_term": f"{query} {tag} jobs near {location} since {max_days} days ago",
                    "location": location,
                    "results_wanted": results_per_query,
                    "hours_old": hours_limit,
                    "country_indeed": "India"
                })

        if "Indeed" in selected_portals and selected_gccs and sweep_keywords:
            keyword_or = "(" + " OR ".join(f'"{kw}"' for kw in sweep_keywords) + ")"
            clean_names = [g.replace(" (CTS)", "") for g in selected_gccs]
            for idx in range(0, len(clean_names), 4):
                batch = clean_names[idx:idx + 4]
                group_or = "(" + " OR ".join(f'"{c}"' for c in batch) + ")"
                scrape_tasks.append({
                    "site_name": ["indeed"],
                    "search_term": f"{keyword_or} {group_or}",
                    "location": location,
                    "results_wanted": 5,
                    "hours_old": hours_limit,
                    "country_indeed": "India"
                })

        all_jobs = []
        with st.spinner(f"Fetching live jobs in parallel ({len(scrape_tasks)} searches)..."):
            with ThreadPoolExecutor(max_workers=4) as executor:
                futures = [executor.submit(scrape_task, task) for task in scrape_tasks]
                for future in as_completed(futures):
                    df = future.result()
                    if df is not None:
                        all_jobs.append(df)

        final_df = pd.DataFrame()
        if all_jobs:
            jobs_df = pd.concat(all_jobs, ignore_index=True)
            if "job_url" in jobs_df.columns:
                jobs_df = jobs_df.dropna(subset=["job_url"])
                jobs_df = jobs_df.drop_duplicates(subset=["job_url"]).reset_index(drop=True)

            jobs_df = filter_by_selected_portals(jobs_df, selected_portals)

            if not jobs_df.empty and "date_posted" in jobs_df.columns:
                mask = jobs_df["date_posted"].apply(lambda d: is_within_max_days(d, max_days))
                jobs_df = jobs_df[mask].reset_index(drop=True)

            if not jobs_df.empty:
                total_jobs = len(jobs_df)
                total_batches = (total_jobs + BATCH_SIZE - 1) // BATCH_SIZE
                progress = st.progress(
                    0, text=f"Batch-scoring {total_jobs} jobs ({total_batches} fast AI calls)..."
                )

                all_scores_map = {}
                for b_idx in range(0, total_jobs, BATCH_SIZE):
                    batch_df = jobs_df.iloc[b_idx:b_idx + BATCH_SIZE]
                    batch_payload = [
                        {
                            "id": int(idx),
                            "title": str(row.get("title", "")),
                            "company": str(row.get("company", "")),
                            "description": str(row.get("description", ""))[:1200]
                        }
                        for idx, row in batch_df.iterrows()
                    ]
                    batch_results = score_job_batch(client, profile, batch_payload)
                    all_scores_map.update(batch_results)
                    done_count = min(b_idx + BATCH_SIZE, total_jobs)
                    progress.progress(
                        done_count / total_jobs,
                        text=f"Scored {done_count} of {total_jobs} jobs..."
                    )

                progress.empty()

                scores, matched_skills_list, reasons, targets = [], [], [], []
                for idx, row in jobs_df.iterrows():
                    res = all_scores_map.get(
                        int(idx),
                        {"match_score": 0, "matched_skills": "", "reason": "Skipped (API busy)"}
                    )
                    scores.append(res["match_score"])
                    matched_skills_list.append(res["matched_skills"])
                    reasons.append(res["reason"])
                    targets.append(
                        "⭐ Target" if is_target_company(row.get("company", ""), selected_gccs) else ""
                    )

                jobs_df["priority"] = targets
                jobs_df["match_score"] = scores
                jobs_df["matched_skills"] = matched_skills_list
                jobs_df["match_reason"] = reasons

                if "date_posted" in jobs_df.columns:
                    dates = jobs_df["date_posted"].astype(str).str[:10]
                    jobs_df["date_posted"] = dates.replace({"NaT": "", "None": "", "nan": ""})

                jobs_df = jobs_df.sort_values(
                    by=["priority", "match_score"], ascending=[False, False]
                ).reset_index(drop=True)
                final_df = jobs_df

        st.session_state["search_done"] = True
        st.session_state["profile"] = profile
        st.session_state["search_queries"] = search_queries
        st.session_state["final_df"] = final_df
        st.session_state["elapsed"] = round(time.time() - start_time, 1)
        st.session_state["resume_bytes"] = file_bytes
        st.session_state["resume_filename"] = filename
        st.session_state["resume_text"] = resume_text
        st.session_state["tailored_result"] = None

# --- Display Saved Results & Resume Tailor ---
if st.session_state.get("search_done"):
    profile = st.session_state["profile"]
    search_queries = st.session_state["search_queries"]
    final_df = st.session_state["final_df"]
    elapsed = st.session_state["elapsed"]

    st.subheader("Extracted Profile")
    col1, col2 = st.columns(2)
    col1.write(f"**Domain:** {profile.get('domain', 'N/A')}")
    col1.write(f"**Experience:** {profile.get('experience_years', 'N/A')} years")
    col1.write(f"**Key Functions:** {profile.get('key_responsibilities', 'N/A')}")
    col2.write(f"**Core Skills:** {', '.join(profile.get('core_skills', []))}")
    col2.write(f"**Skill/Domain Search Queries:** {', '.join(search_queries)}")

    if final_df.empty:
        st.warning("No Job found")
    else:
        display_cols = [
            "priority", "match_score", "date_posted", "site",
            "title", "company", "location", "matched_skills",
            "match_reason", "job_url"
        ]
        table_df = final_df[[c for c in display_cols if c in final_df.columns]]

        st.subheader(
            f"Top Matched Jobs ({len(table_df)} found in last {max_days} days • Completed in {elapsed}s)"
        )
        st.dataframe(
            table_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                "job_url": st.column_config.LinkColumn("Apply Link", display_text="Apply Now"),
                "match_score": st.column_config.ProgressColumn(
                    "Match %", min_value=0, max_value=100, format="%d%%"
                )
            }
        )

        csv = table_df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "Download Results (CSV)",
            csv,
            "matched_jobs.csv",
            "text/csv",
            use_container_width=True
        )

        # --- Resume Tailor Section ---
        st.markdown("---")
        st.subheader("✨ Tailor Your Resume for a Matched Job (Strict Factual & ATS-Friendly)")

        job_options = [
            f"{i + 1}. [{row.get('match_score', 0)}%] {row.get('title', 'Role')} — {row.get('company', 'Company')}"
            for i, row in final_df.iterrows()
        ]
        selected_label = st.selectbox("Select a job to tailor your resume for:", job_options)
        selected_idx = job_options.index(selected_label)
        selected_job = final_df.iloc[selected_idx]

        if st.button("Generate Strict ATS-Tailored Resume", use_container_width=True):
            if not api_key:
                st.error("Gemini API Key is required.")
            else:
                client = genai.Client(api_key=api_key.strip())
                r_bytes = st.session_state["resume_bytes"]
                r_name = st.session_state["resume_filename"]
                r_text = st.session_state["resume_text"]
                j_title = str(selected_job.get("title", "Role"))
                j_company = str(selected_job.get("company", "Company"))
                j_desc = str(selected_job.get("description", ""))

                with st.spinner(f"Optimizing your actual resume data for {j_title} at {j_company}..."):
                    try:
                        if r_name.lower().endswith(".docx"):
                            out_bytes, count, summary, skipped = tailor_docx_resume(
                                client, r_bytes, j_title, j_company, j_desc
                            )
                            safe_co = re.sub(r"[^A-Za-z0-9]+", "_", j_company).strip("_")[:25]
                            st.session_state["tailored_result"] = {
                                "type": "docx",
                                "bytes": out_bytes,
                                "filename": f"ATS_Tailored_Resume_{safe_co}.docx",
                                "count": count,
                                "summary": summary,
                                "skipped": skipped,
                                "job_label": f"{j_title} at {j_company}"
                            }
                        else:
                            suggestions = tailor_pdf_suggestions(
                                client, r_text, j_title, j_company, j_desc
                            )
                            st.session_state["tailored_result"] = {
                                "type": "pdf",
                                "suggestions": suggestions,
                                "job_label": f"{j_title} at {j_company}"
                            }
                    except Exception as e:
                        st.error(f"Could not tailor resume right now: {e}")

        # Display Tailored Output
        t_res = st.session_state.get("tailored_result")
        if t_res:
            if t_res["type"] == "docx":
                st.success(
                    f"Updated **{t_res['count']} matching sections/bullets** for **{t_res['job_label']}** "
                    "using only your real resume data while preserving your original Word layout!"
                )
                st.download_button(
                    label=f"⬇️ Download {t_res['filename']}",
                    data=t_res["bytes"],
                    file_name=t_res["filename"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
                if t_res["summary"]:
                    st.write("**Factual ATS Optimizations Made:**")
                    for item in t_res["summary"]:
                        st.write(f"- {item}")
                if t_res.get("skipped"):
                    st.info(
                        "**JD Requirements Intentionally Skipped (not in your original resume):** "
                        + ", ".join(str(s) for s in t_res["skipped"])
                    )
            else:
                st.info(
                    f"Showing strictly factual ATS-tailored content for **{t_res['job_label']}**. "
                    "Tip: Upload your resume as a **.docx** file to download it directly in your exact format."
                )
                sug = t_res["suggestions"]
                st.write("**ATS-Optimized Professional Summary:**")
                st.write(sug.get("tailored_summary", ""))
                st.write("**Matching Skills to Highlight:**")
                st.write(", ".join(sug.get("skills_to_highlight", [])))
                st.write("**ATS-Optimized Experience Bullets:**")
                for b in sug.get("tailored_bullets", []):
                    st.write(f"- {b}")
                if sug.get("skipped_jd_requirements"):
                    st.info(
                        "**JD Requirements Intentionally Skipped (not in your original resume):** "
                        + ", ".join(str(s) for s in sug["skipped_jd_requirements"])
                    )

    # 1-Click Direct Portal Links
    if search_queries:
        raw_q = search_queries[0]
        raw_city = location.split(",")[0].strip()
        q = urllib.parse.quote(raw_q)
        city = urllib.parse.quote(raw_city)
        q_dash = urllib.parse.quote(raw_q.lower().replace(" ", "-"))
        city_dash = urllib.parse.quote(raw_city.lower().replace(" ", "-"))

        ext_to_show = [
            p for p in selected_portals
            if JOB_PORTALS[p]["type"] == "extended"
        ]
        if ext_to_show:
            st.markdown("---")
            st.subheader("Quick 1-Click Search on Selected Extended Portals")
            p_cols = st.columns(4)
            for idx, p_name in enumerate(ext_to_show):
                link = JOB_PORTALS[p_name]["url"].format(
                    q=q, city=city, q_dash=q_dash, city_dash=city_dash
                )
                p_cols[idx % 4].link_button(f"Search {p_name}", link)

    # 1-Click Official GCC Career Portals
    if selected_gccs:
        st.markdown("---")
        st.subheader("Official GCC / Bank Career Portals")
        cols = st.columns(4)
        for idx, gcc in enumerate(selected_gccs):
            cols[idx % 4].link_button(f"{gcc} Careers", GCC_COMPANIES[gcc]["url"])

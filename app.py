
import json
import re
import zipfile
from collections import Counter
from datetime import datetime
from io import BytesIO

import altair as alt
import docx
import pandas as pd
import pymupdf as fitz
import spacy
import streamlit as st
from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import XMLSyntaxError

from database import (
    DatabaseError,
    find_candidate_by_resume_hash,
    get_candidates,
    get_dashboard_overview,
    get_recent_resume_evaluations,
    get_resume_evaluations_for_job_profile,
    get_scoring_job_profiles,
    hash_resume_file,
    initialize_database,
    save_candidate,
    save_resume_evaluations,
)
from resume_scoring import (
    SCORING_LABELS,
    SCORING_WEIGHTS,
    derive_role_keywords,
    evaluate_candidate,
    extract_education_keywords,
    find_disallowed_scoring_terms,
    parse_keywords,
)

# -------------------------------
# PAGE CONFIGURATION
# -------------------------------

st.set_page_config(
    page_title="Smart Resume Parser",
    page_icon=":material/description:",
    layout="wide",
)

# Load NLP model
@st.cache_resource
def load_model():
    return spacy.load("en_core_web_sm")

nlp = load_model()

# Store application data during the session
st.session_state.setdefault("processed_count", 0)
st.session_state.setdefault("latest_result", None)
st.session_state.setdefault("latest_resume_text", None)
st.session_state.setdefault("candidate_history", [])
st.session_state.setdefault("job_match_results", None)
st.session_state.setdefault("selected_profile_index", None)
st.session_state.setdefault("database_migration_completed", False)
st.session_state.setdefault("duplicate_cancelled_hash", None)
st.session_state.setdefault("duplicate_review_error", None)
st.session_state.setdefault("resume_scoring_results", None)
st.session_state.setdefault("resume_scoring_saved_count", None)
st.session_state.setdefault("dashboard_upload_notice", None)

try:
    initialize_database()
    if not st.session_state.database_migration_completed:
        legacy_candidates = st.session_state.candidate_history
        for candidate_index, legacy_candidate in enumerate(legacy_candidates):
            migrated_candidate = legacy_candidate.copy()
            if (
                candidate_index == len(legacy_candidates) - 1
                and not migrated_candidate.get("Resume text")
            ):
                migrated_candidate["Resume text"] = (
                    st.session_state.latest_resume_text or ""
                )
            save_candidate(migrated_candidate)
        st.session_state.database_migration_completed = True

    st.session_state.candidate_history = get_candidates()
except DatabaseError as error:
    st.error(f"Could not initialize or read resumes.db: {error}")
    st.stop()

st.session_state.processed_count = len(st.session_state.candidate_history)
st.session_state.latest_result = (
    st.session_state.candidate_history[-1]
    if st.session_state.candidate_history
    else None
)
st.session_state.latest_resume_text = (
    st.session_state.latest_result.get("Resume text")
    if st.session_state.latest_result
    else None
)


# -------------------------------
# TEXT EXTRACTION
# -------------------------------

def extract_pdf(file):
    text = ""
    pdf = fitz.open(stream=file.read(), filetype="pdf")

    for page in pdf:
        text += page.get_text() + "\n"

    pdf.close()
    return text


def extract_docx(file):
    document = docx.Document(file)

    text = ""

    for paragraph in document.paragraphs:
        text += paragraph.text + "\n"

    for table in document.tables:
        for row in table.rows:
            text += " ".join(
                cell.text for cell in row.cells
            ) + "\n"

    return text


def extract_txt(file):
    return file.read().decode("utf-8-sig")


def extract_resume_text(filename, file_data):
    uploaded_file = BytesIO(file_data)
    normalized_filename = filename.casefold()

    if normalized_filename.endswith(".pdf"):
        return extract_pdf(uploaded_file)
    if normalized_filename.endswith(".docx"):
        return extract_docx(uploaded_file)
    if normalized_filename.endswith(".txt"):
        return extract_txt(uploaded_file)
    raise ValueError("Unsupported file type. Upload a PDF, DOCX, or TXT file.")


# -------------------------------
# TEXT CLEANING
# -------------------------------


def clean_text(text):

    # Normalize spaces
    text = re.sub(r'\s+', ' ', text)

    # Identify important resume headings
    headings = (
        r'PROFESSIONAL SUMMARY|'
        r'WORK EXPERIENCE|'
        r'EDUCATION|'
        r'SKILLS|'
        r'PROJECTS\s*(?:&|AND)\s*CERTIFICATIONS|'
        r'PROJECTS|'
        r'CERTIFICATIONS|'
        r'LANGUAGES'
    )

    # Add line breaks around headings
    text = re.sub(
        rf'\s*({headings})\s*',
        r'\n\1\n',
        text,
        flags=re.IGNORECASE
    )

    return text.strip()



# -------------------------------
# INFORMATION EXTRACTION
# -------------------------------

def extract_email(text):
    result = re.findall(
        r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}',
        text
    )
    return result[0] if result else "Not found"


def extract_phone(text):
    result = re.findall(
        r'(?<!\w)(?:\+?\d[\d\s().-]{7,}\d)(?!\w)',
        text
    )
    return result[0].strip() if result else "Not found"



def extract_name(text):

    # Get the resume header before contact details
    header = re.split(
        r'(?i)\b(?:professional summary|work experience|education|skills)\b',
        text
    )[0]

    # Get the first header section
    header = re.split(r'[,|]', header)[0]

    # Remove extra spaces
    words = header.strip().split()

    # For this sample resume format
    if len(words) >= 2:
        return " ".join(words[:2])

    return "Not confidently identified"



def extract_skills(text):

    skills_list = [
        "Python", "Java", "C", "C++", "SQL",
        "HTML", "CSS", "JavaScript", "React",
        "Machine Learning", "Deep Learning",
        "Data Science", "Pandas", "NumPy",
        "TensorFlow", "PyTorch", "Excel",
        "Advanced Excel", "Power BI", "Tableau",
        "Flask", "Django", "Streamlit", "Git",
        "Communication", "Leadership",
        "Tally Prime", "GST", "TDS",
        "Bank Reconciliation",
        "Financial Statements",
        "MS Office",
        "Time Management",
        "Team Collaboration",
        "Accounting", "Financial Modelling"
    ]

    found_skills = []

    for skill in skills_list:

        pattern = (
            r'(?<!\w)' +
            re.escape(skill) +
            r'(?!\w)'
        )

        if re.search(pattern, text, re.IGNORECASE):
            found_skills.append(skill)

    return found_skills



def extract_section(text, keywords, exact_heading=False):
    lines = text.splitlines()
    collected = []
    capturing = False
    normalized_keywords = [
        re.sub(r"\s+", " ", re.sub(r"[^a-z ]", "", keyword.lower())).strip()
        for keyword in keywords
    ]

    stop_words = [
        "skills", "education", "experience",
        "projects", "certifications",
        "achievements", "summary",
        "contact", "languages"
    ]

    for line in lines:
        line = line.strip()

        if not line:
            continue

        normalized = re.sub(r'[^a-z ]', '', line.lower())
        normalized = re.sub(r'\s+', ' ', normalized).strip()

        if (
            normalized in normalized_keywords
            if exact_heading
            else any(word in normalized for word in keywords)
        ):
            capturing = True
            continue

        if capturing:
            if any(
                normalized == word or
                normalized.startswith(word + " ")
                for word in stop_words
            ):
                break

            collected.append(line)

    return "\n".join(collected[:20])


def parse_resume(text):
    return {
        "Name": extract_name(text),
        "Email": extract_email(text),
        "Phone": extract_phone(text),
        "Skills": extract_skills(text),
        "Education": extract_section(
            text, ["education", "academic"]
        ),
        "Experience": extract_section(
            text, ["experience", "employment", "work history"]
        ),
        "Projects": extract_section(
            text,
            ["projects", "project", "projects certifications"],
            exact_heading=True,
        ),
        "Certifications": extract_section(
            text,
            ["certifications", "certification", "projects certifications"],
            exact_heading=True,
        ),
    }


def parse_required_skills(skills_text, job_description):
    if not skills_text.strip():
        return extract_skills(job_description)

    required_skills = []
    seen_skills = set()
    for skill in re.split(r"[,;\n]+", skills_text):
        skill = re.sub(r"^\s*(?:[-*]\s*|\d+[.)]\s*)", "", skill).strip()
        normalized_skill = re.sub(r"\s+", " ", skill).casefold()
        if skill and normalized_skill not in seen_skills:
            required_skills.append(skill)
            seen_skills.add(normalized_skill)

    return required_skills


def compare_candidate_skills(candidate, required_skills):
    candidate_skills = {
        re.sub(r"\s+", " ", skill).strip().casefold()
        for skill in (candidate.get("Skills") or [])
        if isinstance(skill, str) and skill.strip()
    }
    matching_skills = [
        skill
        for skill in required_skills
        if re.sub(r"\s+", " ", skill).strip().casefold() in candidate_skills
    ]
    missing_skills = [
        skill for skill in required_skills if skill not in matching_skills
    ]
    matching_percentage = round(
        len(matching_skills) / len(required_skills) * 100,
        1,
    )

    return matching_skills, missing_skills, matching_percentage


def process_resume_upload(filename, file_data):
    raw_text = extract_resume_text(filename, file_data)
    cleaned_text = clean_text(raw_text)
    if not cleaned_text:
        return {"status": "unreadable"}

    candidate_data = parse_resume(cleaned_text)
    candidate_data.update(
        {
            "Resume file": filename,
            "Resume file data": file_data,
            "Resume text": raw_text,
            "Processed at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
    )
    candidate_id, inserted = save_candidate(candidate_data)
    candidates = get_candidates()
    saved_candidate = next(
        (
            candidate
            for candidate in candidates
            if candidate.get("Candidate ID") == candidate_id
        ),
        None,
    )
    if saved_candidate is None:
        raise DatabaseError("The saved candidate could not be loaded.")

    if not inserted:
        return {"status": "duplicate", "candidate": saved_candidate}

    st.session_state.candidate_history = candidates
    st.session_state.processed_count = len(candidates)
    st.session_state.latest_result = saved_candidate
    st.session_state.latest_resume_text = raw_text
    st.session_state.job_match_results = None
    return {"status": "success", "candidate": saved_candidate}


def process_upload_with_status(filename, file_data):
    with st.status(f"Parsing {filename}...", expanded=True) as status:
        try:
            result = process_resume_upload(filename, file_data)
        except DatabaseError as error:
            status.update(
                label="Could not save the resume",
                state="error",
                expanded=False,
            )
            return {
                "status": "error",
                "message": f"Could not save candidate to resumes.db: {error}",
            }
        except (
            ValueError,
            KeyError,
            OSError,
            zipfile.BadZipFile,
            PackageNotFoundError,
            XMLSyntaxError,
            fitz.FileDataError,
            fitz.EmptyFileError,
        ) as error:
            status.update(
                label="The uploaded file could not be parsed",
                state="error",
                expanded=False,
            )
            return {
                "status": "error",
                "message": f"Error processing resume: {error}",
            }

        if result["status"] == "unreadable":
            status.update(
                label="No readable resume text was found",
                state="error",
                expanded=False,
            )
        elif result["status"] == "duplicate":
            status.update(
                label="Duplicate resume detected; no new record was added",
                state="complete",
                expanded=False,
            )
        else:
            status.update(
                label="Resume parsed and saved",
                state="complete",
                expanded=False,
            )
        return result


# -------------------------------
# STREAMLIT USER INTERFACE
# -------------------------------


def cancel_duplicate_upload(resume_hash):
    st.session_state["duplicate_cancelled_hash"] = resume_hash


def clear_resume_scoring_results():
    st.session_state["resume_scoring_results"] = None


def review_existing_candidate(candidate_id):
    try:
        candidates = get_candidates()
    except DatabaseError as error:
        st.session_state["duplicate_review_error"] = (
            f"Could not load the existing candidate profile: {error}"
        )
        return

    candidate_index = next(
        (
            index
            for index, candidate in enumerate(candidates)
            if candidate.get("Candidate ID") == candidate_id
        ),
        None,
    )
    if candidate_index is None:
        st.session_state["duplicate_review_error"] = (
            "The existing candidate profile could not be found. "
            "Refresh the page and try again."
        )
        return

    st.session_state["candidate_history"] = candidates
    st.session_state["processed_count"] = len(candidates)
    st.session_state["selected_profile_index"] = candidate_index
    st.session_state["duplicate_review_error"] = None
    st.session_state["page"] = "Candidate Profiles"


def navigate_to_page(page_name):
    st.session_state["page"] = page_name


def render_page_header(title, subtitle, icon):
    with st.container(key="page_header"):
        st.title(title, icon=icon)
        st.caption(subtitle)


def monthly_change(current, previous, percentage=False, points=False):
    if current is None or previous is None:
        return None, "No monthly comparison available"
    if previous == 0:
        if current == 0:
            return 0, "No change vs. previous month"
        return None, "No previous-month baseline"

    change = (
        (current - previous) / previous * 100
        if percentage
        else current - previous
    )
    change = round(change, 1)
    if change == 0:
        return 0, "No change vs. previous month"
    suffix = "%" if percentage else " pts" if points else ""
    return f"{change:+.1f}{suffix}", "vs. previous month"


def categorize_skill(skill):
    normalized = skill.casefold().strip()
    if normalized in {
        "machine learning",
        "deep learning",
        "data science",
        "pandas",
        "numpy",
        "tensorflow",
        "pytorch",
        "power bi",
        "tableau",
        "excel",
        "advanced excel",
        "sql",
    }:
        return "Data & AI"
    if normalized in {
        "figma",
        "ux",
        "ui",
        "ui/ux",
        "sketch",
        "adobe xd",
        "design",
    }:
        return "Design"
    if normalized in {
        "communication",
        "leadership",
        "time management",
        "team collaboration",
    }:
        return "Management"
    if normalized in {
        "python",
        "java",
        "c",
        "c++",
        "html",
        "css",
        "javascript",
        "react",
        "flask",
        "django",
        "streamlit",
        "git",
    }:
        return "Engineering"
    return "Other"


def build_activity_chart(activity):
    activity_frame = pd.DataFrame(activity)
    activity_frame["date"] = pd.to_datetime(activity_frame["date"])
    activity_frame["weekday"] = activity_frame["date"].dt.strftime("%a")
    weekday_order = [
        "Mon",
        "Tue",
        "Wed",
        "Thu",
        "Fri",
        "Sat",
        "Sun",
    ]
    activity_frame = (
        activity_frame.groupby("weekday", as_index=False)
        .agg(
            parsed_resumes=("parsed_resumes", "sum"),
            matched_candidates=("matched_candidates", "sum"),
        )
    )
    series_frame = activity_frame.melt(
        id_vars=["weekday"],
        value_vars=["parsed_resumes", "matched_candidates"],
        var_name="series",
        value_name="count",
    )
    series_names = {
        "parsed_resumes": "Parsed resumes",
        "matched_candidates": "Matched candidates",
    }
    series_colors = {
        "Parsed resumes": "#4F46E5",
        "Matched candidates": "#0F9D8A",
    }
    series_frame["series"] = series_frame["series"].map(series_names)
    x_encoding = alt.X(
        "weekday:N",
        title=None,
        sort=weekday_order,
        axis=alt.Axis(labelAngle=0, grid=False, title=None),
    )
    y_encoding = alt.Y(
        "count:Q",
        title="Count",
        scale=alt.Scale(zero=True),
        axis=alt.Axis(tickMinStep=1, grid=True),
    )
    area_layers = []
    for series_name, color in series_colors.items():
        gradient = alt.Gradient(
            gradient="linear",
            stops=[
                alt.GradientStop(color=color, offset=0),
                alt.GradientStop(color="#FFFFFF", offset=1),
            ],
            x1=1,
            x2=1,
            y1=0,
            y2=1,
        )
        area_layers.append(
            alt.Chart(series_frame)
            .transform_filter(alt.datum.series == series_name)
            .mark_area(
                color=gradient,
                interpolate="monotone",
                opacity=0.42,
            )
            .encode(x=x_encoding, y=y_encoding)
        )

    lines = (
        alt.Chart(series_frame)
        .mark_line(
            interpolate="monotone",
            strokeWidth=2.5,
            point=alt.OverlayMarkDef(
                filled=True,
                size=48,
                stroke="white",
                strokeWidth=1,
            ),
        )
        .encode(
            x=x_encoding,
            y=y_encoding,
            color=alt.Color(
                "series:N",
                title=None,
                scale=alt.Scale(
                    domain=list(series_colors),
                    range=list(series_colors.values()),
                ),
                legend=alt.Legend(orient="bottom"),
            ),
            tooltip=[
                alt.Tooltip("weekday:N", title="Weekday"),
                alt.Tooltip("series:N", title="Activity"),
                alt.Tooltip("count:Q", title="Candidates", format="d"),
            ],
        )
    )
    return (
        alt.layer(*area_layers, lines)
        .properties(height=230)
        .configure_view(stroke=None)
    )


def render_duplicate_notice(candidate, resume_hash, key_prefix):
    if st.session_state.duplicate_cancelled_hash == resume_hash:
        st.info("Duplicate upload canceled. Select a different file to continue.")
        return

    st.warning(
        "This exact resume file has already been processed.",
        title="Duplicate resume detected",
    )
    st.write("Existing candidate:", candidate.get("Name") or "Name not found")
    action_columns = st.columns(2)
    action_columns[0].button(
        "Cancel upload",
        key=f"{key_prefix}_cancel_duplicate",
        on_click=cancel_duplicate_upload,
        args=(resume_hash,),
        width="stretch",
    )
    action_columns[1].button(
        "Review existing profile",
        key=f"{key_prefix}_review_duplicate",
        on_click=review_existing_candidate,
        args=(candidate["Candidate ID"],),
        width="stretch",
    )


NAVIGATION_ITEMS = (
    ("Dashboard", "dashboard", "dashboard"),
    ("Resume Parser", "description", "resume_parser"),
    ("Candidate Profiles", "group", "candidate_profiles"),
    ("AI Job Matching", "work", "ai_job_matching"),
    ("AI Resume Scoring", "query_stats", "ai_resume_scoring"),
    ("Candidate Ranking", "leaderboard", "candidate_ranking"),
    ("Interview Tracking", "calendar_month", "interview_tracking"),
    ("About", "info", "about"),
)

st.session_state.setdefault("page", "Dashboard")
if st.session_state.page not in {item[0] for item in NAVIGATION_ITEMS}:
    st.session_state.page = "Dashboard"
active_navigation_key = next(
    key
    for label, _, key in NAVIGATION_ITEMS
    if label == st.session_state.page
)
navigation_styles = "\n".join(
    f".st-key-nav_{key} button {{"
    "width: 100%; justify-content: flex-start; border-radius: 12px;"
    "transition: transform 160ms ease, box-shadow 160ms ease;"
    "}"
    f".st-key-nav_{key} button:hover {{transform: translateX(3px);}}"
    for _, _, key in NAVIGATION_ITEMS
)
card_style_keys = (
    "dashboard_metric_resumes",
    "dashboard_metric_candidates",
    "dashboard_metric_score",
    "dashboard_metric_matches",
    "dashboard_upload_card",
    "dashboard_activity_card",
    "dashboard_recent_card",
    "dashboard_skills_card",
    "sidebar_ai_engine_card",
    "page_header",
    "resume_parser_upload_card",
    "resume_parser_candidate_skills",
    "resume_parser_candidate_education",
    "resume_parser_candidate_experience",
    "resume_parser_exports",
    "profile_directory_filters",
    "profile_details_card",
    "job_matching_form",
    "resume_scoring_form",
    "ranking_table_card",
    "ranking_comparison_card",
)
card_style_selector = ",\n".join(
    f".st-key-{key}" for key in card_style_keys
)
card_hover_selector = ",\n".join(
    f".st-key-{key}:hover" for key in card_style_keys
)
st.html(
    f"""
    <style>
    {navigation_styles}
    .st-key-nav_{active_navigation_key} button {{
        background: linear-gradient(120deg, #4F46E5, #7C3AED);
        border: 0;
        color: #FFFFFF;
        box-shadow: 0 6px 16px rgba(79, 70, 229, 0.22);
    }}
    .st-key-page_header {{
        background: linear-gradient(115deg, #FFFFFF 35%, #EEF2FF 100%);
        border: 1px solid #E3E8F2;
        border-radius: 22px;
        box-shadow: 0 10px 28px rgba(39, 49, 74, 0.07);
        margin-bottom: 1.25rem;
        padding: 1.15rem 1.4rem;
    }}
    .st-key-page_header h1 {{
        margin-bottom: 0.2rem;
        font-size: clamp(1.6rem, 2.7vw, 2rem);
        line-height: 1.15;
    }}
    .st-key-page_header p {{
        margin-bottom: 0.1rem;
    }}
    {card_style_selector},
    [class*="st-key-profile_candidate_card_"],
    [class*="st-key-job_match_candidate_"],
    [class*="st-key-scoring_candidate_"] {{
        border-radius: 18px;
        box-shadow: 0 8px 24px rgba(39, 49, 74, 0.07);
        transition: transform 180ms ease, box-shadow 180ms ease;
    }}
    {card_hover_selector},
    [class*="st-key-profile_candidate_card_"]:hover,
    [class*="st-key-job_match_candidate_"]:hover,
    [class*="st-key-scoring_candidate_"]:hover {{
        transform: translateY(-2px);
        box-shadow: 0 12px 30px rgba(39, 49, 74, 0.11);
    }}
    @media (max-width: 720px) {{
        .st-key-page_header {{
            border-radius: 16px;
            padding: 0.9rem 1rem;
        }}
    }}
    </style>
    """
)

with st.sidebar:
    st.markdown(":material/workspaces: **Smart Resume Parser**")
    st.caption("AI recruitment workspace")
    st.space("small")
    st.caption("WORKSPACE")
    for page_name, icon_name, navigation_key in NAVIGATION_ITEMS:
        st.button(
            page_name,
            key=f"nav_{navigation_key}",
            icon=f":material/{icon_name}:",
            type=(
                "primary"
                if st.session_state.page == page_name
                else "tertiary"
            ),
            on_click=navigate_to_page,
            args=(page_name,),
            width="stretch",
        )

    st.space("stretch")
    with st.container(border=True, key="sidebar_ai_engine_card"):
        st.markdown(":green[:material/check_circle:] **AI engine active**")
        st.caption("spaCy NLP · local resume processing")

page = st.session_state.page

review_error = st.session_state.duplicate_review_error
if review_error:
    st.error(review_error)
    st.session_state.duplicate_review_error = None

if page == "Dashboard":
    with st.container(key="page_header"):
        st.title(
            "Welcome to Smart Resume Parser",
            icon=":material/dashboard:",
        )
        st.caption("AI-powered resume analysis & recruitment workspace.")
        header_columns = st.columns([1.5, 1], vertical_alignment="center")
        with header_columns[0]:
            st.text_input(
                "Search candidates",
                key="dashboard_candidate_search",
                type="search",
                placeholder="Search name or email",
                label_visibility="collapsed",
            )
        with header_columns[1]:
            st.markdown(":material/account_circle: **Recruiter workspace**")

    upload_notice = st.session_state.dashboard_upload_notice
    if upload_notice:
        st.success(upload_notice)
        st.session_state.dashboard_upload_notice = None

    activity_days = st.segmented_control(
        "Activity period",
        options=[7, 30],
        format_func=lambda days: f"Last {days} days",
        default=7,
        key="dashboard_activity_period",
    )
    activity_days = activity_days or 7
    try:
        dashboard_data = get_dashboard_overview(
            activity_days=activity_days,
            candidate_search=st.session_state.dashboard_candidate_search,
        )
    except DatabaseError as error:
        st.error(f"Could not load dashboard data from resumes.db: {error}")
        st.stop()

    totals = dashboard_data["totals"]
    current_month = dashboard_data["month_to_date"]["current"]
    previous_month = dashboard_data["month_to_date"]["previous"]
    metric_data = (
        (
            "dashboard_metric_resumes",
            "blue",
            "description",
            "Resumes processed",
            f"{totals['resumes_processed']:,}",
            *monthly_change(
                current_month["resumes_processed"],
                previous_month["resumes_processed"],
                percentage=True,
            ),
        ),
        (
            "dashboard_metric_candidates",
            "violet",
            "person_search",
            "Candidates analyzed",
            f"{totals['candidates_analyzed']:,}",
            *monthly_change(
                current_month["candidates_analyzed"],
                previous_month["candidates_analyzed"],
                percentage=True,
            ),
        ),
        (
            "dashboard_metric_score",
            "orange",
            "query_stats",
            "Average resume score",
            (
                f"{totals['average_score']:.1f}%"
                if totals["average_score"] is not None
                else "—"
            ),
            *monthly_change(
                current_month["average_score"],
                previous_month["average_score"],
                points=True,
            ),
        ),
        (
            "dashboard_metric_matches",
            "green",
            "join",
            "Job matches",
            f"{totals['job_matches']:,}",
            *monthly_change(
                current_month["job_matches"],
                previous_month["job_matches"],
                percentage=True,
            ),
        ),
    )
    with st.grid(4, min_column_width=190, gap="small"):
        for key, color, icon_name, label, value, delta, description in metric_data:
            with st.container(
                border=True,
                height="stretch",
                key=key,
            ):
                st.metric(
                    label=f":{color}[:material/{icon_name}:] {label}",
                    value=value,
                    delta=delta,
                    delta_description=description,
                    height="stretch",
                )

    upload_column, activity_column = st.columns([1, 1.45], gap="medium")
    with upload_column:
        with st.container(
            border=True,
            key="dashboard_upload_card",
        ):
            st.subheader("Process a resume", icon=":material/upload_file:")
            st.caption("PDF, DOCX, or TXT · maximum file size 10 MB")
            dashboard_file = st.file_uploader(
                "Upload a resume",
                type=["pdf", "docx", "txt"],
                max_upload_size=10,
                key="dashboard_resume_file",
                help="Upload one resume file. Identical files are detected before processing.",
            )
            dashboard_file_data = None
            dashboard_resume_hash = None
            dashboard_duplicate = None
            dashboard_duplicate_error = None
            if dashboard_file is not None:
                dashboard_file_data = dashboard_file.getvalue()
                try:
                    dashboard_resume_hash = hash_resume_file(
                        dashboard_file_data
                    )
                    dashboard_duplicate = find_candidate_by_resume_hash(
                        dashboard_resume_hash
                    )
                except DatabaseError as error:
                    dashboard_duplicate_error = str(error)

            if st.session_state.duplicate_cancelled_hash != dashboard_resume_hash:
                st.session_state.duplicate_cancelled_hash = None

            if dashboard_duplicate_error:
                st.error(
                    "Could not check for duplicate resumes: "
                    f"{dashboard_duplicate_error}"
                )
            elif dashboard_duplicate:
                render_duplicate_notice(
                    dashboard_duplicate,
                    dashboard_resume_hash,
                    "dashboard",
                )

            dashboard_parse_clicked = st.button(
                "Parse resume",
                type="primary",
                icon=":material/auto_awesome:",
                disabled=(
                    dashboard_file is None
                    or dashboard_duplicate is not None
                    or dashboard_duplicate_error is not None
                ),
                key="dashboard_parse_resume",
                width="stretch",
            )
            if dashboard_parse_clicked and dashboard_file is not None:
                outcome = process_upload_with_status(
                    dashboard_file.name,
                    dashboard_file_data,
                )
                if outcome["status"] == "success":
                    st.session_state.dashboard_upload_notice = (
                        f"Resume processed and saved for "
                        f"{outcome['candidate'].get('Name') or 'the candidate'}."
                    )
                    st.rerun()
                if outcome["status"] == "error":
                    st.error(outcome["message"])
                elif outcome["status"] == "unreadable":
                    st.error(
                        "No readable text was found. The PDF may be scanned "
                        "or the document may be empty.",
                        icon=":material/error:",
                    )
                elif outcome["status"] == "duplicate":
                    render_duplicate_notice(
                        outcome["candidate"],
                        dashboard_resume_hash,
                        "dashboard_race",
                    )

    with activity_column:
        with st.container(
            border=True,
            key="dashboard_activity_card",
        ):
            st.subheader(
                "Resume analysis activity",
                icon=":material/monitoring:",
            )
            st.caption(
                "Parsed resumes and matched candidates by weekday · "
                f"last {activity_days} days"
            )
            activity_chart = build_activity_chart(dashboard_data["activity"])
            st.altair_chart(
                activity_chart,
                alt="Daily parsed resumes and matched candidates",
            )

    recent_column, skills_column = st.columns([1.45, 1], gap="medium")
    with recent_column:
        with st.container(
            border=True,
            key="dashboard_recent_card",
        ):
            recent_header, view_all_column = st.columns(
                [3, 1],
                vertical_alignment="center",
            )
            recent_header.subheader(
                "Recent candidates",
                icon=":material/group:",
            )
            view_all_column.button(
                "View all",
                key="dashboard_view_all",
                icon=":material/arrow_forward:",
                on_click=navigate_to_page,
                args=("Candidate Profiles",),
                width="stretch",
            )
            st.caption(
                "Scores and roles come from saved evaluations; unscored profiles "
                "are labeled accordingly."
            )
            recent_candidates = dashboard_data["candidates"]
            if recent_candidates:
                heading_columns = st.columns([2.2, 1.6, 0.8, 1])
                for column, heading in zip(
                    heading_columns,
                    ("Candidate", "Assessed role", "Score", "Status"),
                ):
                    column.caption(heading)
                for candidate in recent_candidates:
                    row_columns = st.columns([2.2, 1.6, 0.8, 1])
                    candidate_name = candidate.get("name") or "Name not found"
                    initials = "".join(
                        part[0] for part in candidate_name.split()[:2]
                    ).upper() or "?"
                    row_columns[0].markdown(f":blue-badge[**{initials}**]")
                    row_columns[0].write(candidate_name)
                    row_columns[0].caption(
                        candidate.get("email") or "Email not found"
                    )
                    row_columns[1].write(
                        candidate.get("job_title") or "Not assessed"
                    )
                    score = candidate.get("overall_score")
                    row_columns[2].write(
                        f"{score:.1f}%" if score is not None else "—"
                    )
                    row_columns[3].badge(
                        "Scored" if score is not None else "Resume processed",
                        color="green" if score is not None else "gray",
                    )
            else:
                st.info(
                    "No candidates match this search."
                    if st.session_state.dashboard_candidate_search.strip()
                    else "No resumes have been processed yet."
                )

    with skills_column:
        with st.container(
            border=True,
            key="dashboard_skills_card",
        ):
            st.subheader(
                "Skills distribution",
                icon=":material/donut_small:",
            )
            category_order = [
                "Engineering",
                "Data & AI",
                "Design",
                "Management",
                "Other",
            ]
            category_colors = {
                "Engineering": "#4F46E5",
                "Data & AI": "#0F9D8A",
                "Design": "#8B5CF6",
                "Management": "#F59E0B",
                "Other": "#94A3B8",
            }
            skill_counts = Counter({category: 0 for category in category_order})
            for candidate in st.session_state.candidate_history:
                candidate_skills = candidate.get("Skills") or []
                unique_skills = {
                    skill.strip()
                    for skill in candidate_skills
                    if isinstance(skill, str) and skill.strip()
                }
                for skill in unique_skills:
                    skill_counts[categorize_skill(skill)] += 1

            total_detected_skills = sum(skill_counts.values())
            st.caption(
                f"{total_detected_skills:,} detected candidate-skill pairs, "
                "grouped from saved profiles."
            )
            if total_detected_skills:
                distribution = pd.DataFrame(
                    [
                        {"category": category, "count": skill_counts[category]}
                        for category in category_order
                        if skill_counts[category]
                    ]
                )
                donut = (
                    alt.Chart(distribution)
                    .mark_arc(innerRadius=62, outerRadius=104, cornerRadius=4)
                    .encode(
                        theta=alt.Theta("count:Q"),
                        color=alt.Color(
                            "category:N",
                            scale=alt.Scale(
                                domain=category_order,
                                range=[
                                    category_colors[category]
                                    for category in category_order
                                ],
                            ),
                            legend=None,
                        ),
                        tooltip=[
                            alt.Tooltip("category:N", title="Skill group"),
                            alt.Tooltip("count:Q", title="Detected skills"),
                        ],
                    )
                    .properties(height=218)
                )
                legend_column, chart_column = st.columns([1, 1.15])
                with legend_column:
                    legend_colors = {
                        "Engineering": "blue",
                        "Data & AI": "green",
                        "Design": "violet",
                        "Management": "orange",
                        "Other": "gray",
                    }
                    for category in category_order:
                        st.markdown(
                            f":{legend_colors[category]}[:material/circle:] "
                            f"**{category}**"
                        )
                        st.caption(f"{skill_counts[category]:,} skills")
                with chart_column:
                    st.altair_chart(
                        donut,
                        alt="Distribution of skills found in saved candidate profiles",
                    )
            else:
                st.info(
                    "Skill distribution will appear after resumes with detected "
                    "skills are processed."
                )

elif page == "Resume Parser":
    render_page_header(
        "Resume parser",
        "Upload a PDF, DOCX, or TXT resume to extract candidate details.",
        ":material/description:",
    )

    with st.container(border=True, key="resume_parser_upload_card"):
        st.subheader("Upload a resume", icon=":material/upload_file:")
        st.caption("PDF, DOCX, or TXT · maximum file size 10 MB")
        uploaded_file = st.file_uploader(
            "Choose a resume",
            type=["pdf", "docx", "txt"],
            max_upload_size=10,
            key="resume_file",
            help="Supported formats: PDF, DOCX, and TXT. Maximum file size: 10 MB.",
        )
        resume_file_data = None
        resume_hash = None
        duplicate_candidate = None
        duplicate_check_error = None
        if uploaded_file is not None:
            try:
                resume_file_data = uploaded_file.getvalue()
                resume_hash = hash_resume_file(resume_file_data)
                duplicate_candidate = find_candidate_by_resume_hash(resume_hash)
            except DatabaseError as error:
                duplicate_check_error = str(error)

        if st.session_state.duplicate_cancelled_hash != resume_hash:
            st.session_state.duplicate_cancelled_hash = None

        parse_clicked = st.button(
            "Parse resume",
            type="primary",
            icon=":material/auto_awesome:",
            disabled=(
                uploaded_file is None
                or duplicate_candidate is not None
                or duplicate_check_error is not None
            ),
            key="parse_resume",
            width="stretch",
        )

    if duplicate_check_error:
        st.error(f"Could not check for duplicate resumes: {duplicate_check_error}")
    elif duplicate_candidate:
        render_duplicate_notice(
            duplicate_candidate,
            resume_hash,
            "parser",
        )

    if parse_clicked and uploaded_file is not None:
        outcome = process_upload_with_status(
            uploaded_file.name,
            resume_file_data,
        )
        if outcome["status"] == "success":
            st.success("Resume processed and saved to resumes.db.")
        elif outcome["status"] == "error":
            st.error(outcome["message"])
        elif outcome["status"] == "unreadable":
            st.error(
                "No readable text was found. The PDF may be scanned "
                "or the document may be empty.",
                icon=":material/error:",
            )
        elif outcome["status"] == "duplicate":
            duplicate_candidate = outcome["candidate"]
            render_duplicate_notice(
                duplicate_candidate,
                resume_hash,
                "parser_race",
            )

    result = st.session_state.latest_result
    if result and not duplicate_candidate:
        st.subheader("Candidate information", icon=":material/person:")
        with st.grid(3, min_column_width=190, gap="small"):
            st.metric("Name", result["Name"], border=True)
            st.metric("Email", result["Email"], border=True)
            st.metric("Phone", result["Phone"], border=True)

        with st.container(border=True, key="resume_parser_candidate_skills"):
            st.subheader("Technical skills", icon=":material/psychology:")
            if result["Skills"]:
                with st.container(horizontal=True):
                    for skill in result["Skills"]:
                        st.badge(skill, color="blue")
            else:
                st.caption("No matching skills were detected.")

        detail_columns = st.columns(2)
        with detail_columns[0]:
            with st.container(
                border=True,
                key="resume_parser_candidate_education",
            ):
                st.subheader("Education", icon=":material/school:")
                st.text(result["Education"] or "Not found")
        with detail_columns[1]:
            with st.container(
                border=True,
                key="resume_parser_candidate_experience",
            ):
                st.subheader("Experience", icon=":material/work_history:")
                st.text(result["Experience"] or "Not found")

        st.subheader("Original extracted resume text")
        with st.expander("View full text"):
            st.text(st.session_state.latest_resume_text or "")

        export_data = {
            key: value
            for key, value in result.items()
            if key not in {"Candidate ID", "Resume file data", "Resume text"}
        }
        export_data["Skills"] = ", ".join(result["Skills"])
        csv_data = pd.DataFrame([export_data]).to_csv(index=False).encode("utf-8")
        json_data = json.dumps(export_data, indent=4).encode("utf-8")
        with st.container(border=True, key="resume_parser_exports"):
            st.subheader("Export candidate data", icon=":material/download:")
            download_columns = st.columns(2)
            download_columns[0].download_button(
                "Download CSV",
                data=csv_data,
                file_name="resume_data.csv",
                mime="text/csv",
                width="stretch",
                key="download_csv",
            )
            download_columns[1].download_button(
                "Download JSON",
                data=json_data,
                file_name="resume_data.json",
                mime="application/json",
                width="stretch",
                key="download_json",
            )

elif page == "Candidate Profiles":
    render_page_header(
        "Candidate profiles",
        "Search and review candidates saved from processed resumes.",
        ":material/group:",
    )
    candidates = st.session_state.candidate_history

    if candidates:
        skill_options = sorted(
            {
                skill
                for candidate in candidates
                for skill in (candidate.get("Skills") or [])
                if isinstance(skill, str) and skill.strip()
            },
            key=str.casefold,
        )
        with st.container(border=True, key="profile_directory_filters"):
            st.subheader("Candidate directory", icon=":material/manage_search:")
            filter_columns = st.columns([2, 1], vertical_alignment="bottom")
            search_query = filter_columns[0].text_input(
                "Search by candidate name or email",
                key="profile_search",
                placeholder="Search candidates",
                type="search",
            ).strip().casefold()
            selected_skills = filter_columns[1].multiselect(
                "Filter by technical skills",
                options=skill_options,
                key="profile_skill_filter",
                help="Show candidates with any of the selected skills.",
            )
        selected_skill_keys = {skill.casefold() for skill in selected_skills}

        filtered_candidates = []
        for candidate_index in range(len(candidates) - 1, -1, -1):
            candidate = candidates[candidate_index]
            name = candidate.get("Name") or "Name not found"
            email = candidate.get("Email") or "Not found"
            candidate_skills = candidate.get("Skills") or []

            if search_query and search_query not in f"{name} {email}".casefold():
                continue
            if selected_skill_keys and not selected_skill_keys.intersection(
                skill.casefold()
                for skill in candidate_skills
                if isinstance(skill, str)
            ):
                continue

            filtered_candidates.append((candidate_index, candidate))

        st.caption(
            f"Showing {len(filtered_candidates)} of {len(candidates)} candidates."
        )
        with st.grid(3, min_column_width=180, gap="small"):
            st.metric("Candidates", len(candidates), border=True)
            st.metric("Matching filters", len(filtered_candidates), border=True)
            st.metric("Detected skills", len(skill_options), border=True)

        if filtered_candidates:
            with st.grid("auto", min_column_width=300, gap="medium"):
                for candidate_index, candidate in filtered_candidates:
                    candidate_id = candidate.get("Candidate ID", candidate_index)
                    candidate_name = candidate.get("Name") or "Name not found"
                    candidate_skills = [
                        skill
                        for skill in (candidate.get("Skills") or [])
                        if isinstance(skill, str) and skill.strip()
                    ]
                    with st.container(
                        border=True,
                        height="stretch",
                        key=f"profile_candidate_card_{candidate_id}",
                    ):
                        st.subheader(candidate_name, icon=":material/person:")
                        st.badge("Resume processed", color="green")
                        st.caption(
                            f":material/mail: {candidate.get('Email') or 'Email not found'}"
                        )
                        st.caption(
                            f":material/call: {candidate.get('Phone') or 'Phone not found'}"
                        )
                        st.markdown("**Technical skills**")
                        if candidate_skills:
                            with st.container(horizontal=True):
                                for skill in candidate_skills[:8]:
                                    st.badge(skill, color="blue")
                                if len(candidate_skills) > 8:
                                    st.badge(
                                        f"+{len(candidate_skills) - 8} more",
                                        color="gray",
                                    )
                        else:
                            st.caption("No matching skills found.")
                        st.space("stretch")
                        if st.button(
                            "View profile",
                            key=f"view_profile_{candidate_id}",
                            icon=":material/visibility:",
                            width="stretch",
                        ):
                            st.session_state.selected_profile_index = candidate_index
        else:
            st.info("No candidates match the current search and skill filters.")

        selected_profile_index = st.session_state.selected_profile_index
        if (
            isinstance(selected_profile_index, int)
            and 0 <= selected_profile_index < len(candidates)
        ):
            candidate = candidates[selected_profile_index]
            st.subheader(
                candidate.get("Name") or "Candidate profile",
                icon=":material/badge:",
            )

            with st.container(border=True, key="profile_details_card"):
                st.markdown("**Personal information**")
                personal_columns = st.columns(2)
                personal_columns[0].markdown(
                    f"**Email:** {candidate.get('Email') or 'Not found'}"
                )
                personal_columns[1].markdown(
                    f"**Phone:** {candidate.get('Phone') or 'Not found'}"
                )

                st.markdown("**Technical skills**")
                st.write(
                    ", ".join(candidate.get("Skills") or [])
                    or "No matching skills found."
                )

                detail_columns = st.columns(2)
                with detail_columns[0]:
                    st.markdown("**Education**")
                    st.text(candidate.get("Education") or "Not found")
                with detail_columns[1]:
                    st.markdown("**Work experience**")
                    st.text(candidate.get("Experience") or "Not found")

                projects = candidate.get("Projects") or ""
                certifications = candidate.get("Certifications") or ""
                if projects and projects == certifications:
                    st.markdown("**Projects and certifications**")
                    st.text(projects)
                else:
                    project_columns = st.columns(2)
                    with project_columns[0]:
                        st.markdown("**Projects**")
                        st.text(projects or "Not found")
                    with project_columns[1]:
                        st.markdown("**Certifications**")
                        st.text(certifications or "Not found")

                resume_text = candidate.get("Resume text")
                if (
                    not resume_text
                    and selected_profile_index == len(candidates) - 1
                ):
                    resume_text = st.session_state.latest_resume_text

                if resume_text:
                    with st.expander("Original extracted resume text"):
                        st.text(resume_text)
                else:
                    st.info(
                        "Original text is unavailable for this previously "
                        "processed resume. Reprocess it to save the text with "
                        "its profile."
                    )

                resume_data = candidate.get("Resume file data")
                resume_filename = candidate.get("Resume file")
                if resume_data and resume_filename:
                    file_extension = resume_filename.rsplit(".", 1)[-1].lower()
                    mime_type = (
                        "application/pdf"
                        if file_extension == "pdf"
                        else "text/plain"
                        if file_extension == "txt"
                        else (
                            "application/vnd.openxmlformats-officedocument."
                            "wordprocessingml.document"
                        )
                    )
                    st.download_button(
                        "Download original resume",
                        data=resume_data,
                        file_name=resume_filename,
                        mime=mime_type,
                        key=f"download_profile_resume_{selected_profile_index}",
                    )
                else:
                    st.caption(
                        "Original file is unavailable for download. "
                        "Reprocess this resume to enable the download."
                    )

                st.caption(
                    f"Processed {candidate.get('Processed at') or 'date not recorded'}"
                )
    else:
        st.info(
            "No candidate profiles yet. Process a resume to add the first profile."
        )

elif page == "AI Job Matching":
    render_page_header(
        "AI job matching",
        "Compare processed candidates with a role using a transparent, "
        "skills-based score.",
        ":material/work:",
    )

    with st.form("job_matching_form", border=True):
        st.subheader("Job requirements", icon=":material/assignment:")
        job_title = st.text_input("Job title", key="job_match_title")
        job_description = st.text_area(
            "Job description",
            height=180,
            key="job_match_description",
            help="Paste the full description. Recognized skills can be used "
            "if you leave the required-skills field empty.",
        )
        required_skills_text = st.text_area(
            "Required skills",
            height=100,
            key="job_match_required_skills",
            help="Separate skills with commas, semicolons, or new lines.",
        )
        experience_requirement = st.selectbox(
            "Experience requirement",
            ["Any experience", "0-2 years", "3-5 years", "6-10 years", "10+ years"],
            key="job_match_experience",
        )
        compare_clicked = st.form_submit_button(
            "Compare candidates",
            type="primary",
        )

    st.caption(
        "If required skills are omitted, the app uses recognized skills from "
        "the pasted job description."
    )

    if compare_clicked:
        st.session_state.job_match_results = None
        if not job_title.strip():
            st.error("Enter a job title before comparing candidates.")
        elif not job_description.strip():
            st.error("Paste a job description before comparing candidates.")
        elif not st.session_state.candidate_history:
            st.error("Process at least one resume before comparing candidates.")
        else:
            required_skills = parse_required_skills(
                required_skills_text,
                job_description,
            )
            if not required_skills:
                st.error(
                    "Enter required skills or include recognizable skills in "
                    "the job description."
                )
            else:
                comparisons = []
                for candidate in st.session_state.candidate_history:
                    matching_skills, missing_skills, matching_percentage = (
                        compare_candidate_skills(candidate, required_skills)
                    )
                    comparisons.append(
                        {
                            "candidate": candidate,
                            "matching_skills": matching_skills,
                            "missing_skills": missing_skills,
                            "matching_percentage": matching_percentage,
                        }
                    )

                st.session_state.job_match_results = {
                    "job_title": job_title.strip(),
                    "required_skills": required_skills,
                    "experience_requirement": experience_requirement,
                    "comparisons": comparisons,
                }

    match_data = st.session_state.job_match_results
    if match_data:
        st.subheader(f"Results for {match_data['job_title']}")
        st.caption(
            "Matching percentage = matching required skills / total required "
            "skills × 100. Experience is shown for recruiter review and does "
            "not affect the skill score."
        )

        with st.grid(3, min_column_width=190, gap="medium"):
            st.metric(
                "Candidates compared",
                len(match_data["comparisons"]),
                border=True,
            )
            st.metric(
                "Required skills",
                len(match_data["required_skills"]),
                border=True,
            )
            st.metric(
                "Experience target",
                match_data["experience_requirement"],
                border=True,
            )

        sort_order = st.selectbox(
            "Sort candidates",
            [
                "Matching percentage: high to low",
                "Matching percentage: low to high",
                "Candidate name: A to Z",
            ],
            key="job_match_sort_order",
        )
        if sort_order == "Matching percentage: low to high":
            sorted_comparisons = sorted(
                match_data["comparisons"],
                key=lambda comparison: (
                    comparison["matching_percentage"],
                    (comparison["candidate"].get("Name") or "").casefold(),
                ),
            )
        elif sort_order == "Candidate name: A to Z":
            sorted_comparisons = sorted(
                match_data["comparisons"],
                key=lambda comparison: (
                    comparison["candidate"].get("Name") or ""
                ).casefold(),
            )
        else:
            sorted_comparisons = sorted(
                match_data["comparisons"],
                key=lambda comparison: (
                    -comparison["matching_percentage"],
                    (comparison["candidate"].get("Name") or "").casefold(),
                ),
            )

        st.subheader("Candidate comparison")
        for comparison_index, comparison in enumerate(sorted_comparisons):
            candidate = comparison["candidate"]
            candidate_id = candidate.get("Candidate ID", comparison_index)
            with st.container(
                border=True,
                key=f"job_match_candidate_{candidate_id}",
            ):
                summary_columns = st.columns([3, 1])
                summary_columns[0].subheader(
                    candidate.get("Name") or "Name not found",
                    icon=":material/person:",
                )
                summary_columns[1].metric(
                    "Skill match",
                    f"{comparison['matching_percentage']:.1f}%",
                    border=True,
                )
                st.progress(
                    comparison["matching_percentage"] / 100,
                    text=(
                        f"{len(comparison['matching_skills'])} of "
                        f"{len(match_data['required_skills'])} required skills matched"
                    ),
                )

                skills_columns = st.columns(2)
                with skills_columns[0]:
                    st.markdown("**Matching skills**")
                    if comparison["matching_skills"]:
                        with st.container(horizontal=True):
                            for skill in comparison["matching_skills"]:
                                st.badge(skill, color="green")
                    else:
                        st.caption("No required skills matched.")
                with skills_columns[1]:
                    st.markdown("**Missing skills**")
                    if comparison["missing_skills"]:
                        with st.container(horizontal=True):
                            for skill in comparison["missing_skills"]:
                                st.badge(skill, color="orange")
                    else:
                        st.caption("No required skills are missing.")

                st.markdown("**Candidate experience**")
                st.text(candidate.get("Experience") or "No experience details found.")

        st.warning(
            "This score is an assistive tool for comparing listed skills. "
            "It is not an automated hiring decision.",
            title="Recruiter review required",
        )
    elif not st.session_state.candidate_history:
        st.info("Process resumes before comparing candidates with a job.")

elif page == "AI Resume Scoring":
    render_page_header(
        "AI resume scoring",
        "Compare actual resume evidence with job-related criteria using "
        "transparent, rule-based scores.",
        ":material/query_stats:",
    )
    saved_count = st.session_state.resume_scoring_saved_count
    if saved_count is not None:
        st.success(f"Scores saved for {saved_count} candidate(s).")
        st.session_state.resume_scoring_saved_count = None

    st.warning(
        "AI-generated scores are decision-support indicators and must not be "
        "used as the sole basis for hiring decisions.",
        title="Recruiter review required",
    )

    with st.expander("How the score is calculated"):
        st.markdown(
            "- **Technical skills (50%)**: required skills found in the "
            "candidate's extracted skills, divided by all required skills.\n"
            "- **Relevant experience (25%)**: role-related keywords found in "
            "the extracted experience section. Enter keywords or use terms "
            "from the job title.\n"
            "- **Education relevance (15%)**: job-related education terms "
            "found in the education section. Enter terms or use terms inferred "
            "from explicit education requirements in the description.\n"
            "- **Projects and certifications (10%)**: relevant terms found in "
            "the candidate's extracted projects and certifications. If left "
            "blank, required skills are used."
        )
        st.latex(
            r"\text{Overall}="
            r"\frac{\sum(\text{category score}\times\text{category weight})}"
            r"\sum(\text{assessable category weights})"
        )
        st.caption(
            "Category scores are case-insensitive keyword coverage percentages. "
            "A category with no job criteria or no extracted resume evidence is "
            "marked not assessed; the remaining weights are proportionally "
            "reweighted. Each result shows the percentage of the original "
            "weight that was assessable."
        )
        st.caption(
            "Only job-related resume evidence is scored. Name, email, phone, "
            "age, and other protected attributes are not inputs to the score."
        )

    candidates = st.session_state.candidate_history
    try:
        saved_job_profiles = get_scoring_job_profiles()
    except DatabaseError as error:
        saved_job_profiles = []
        st.error(f"Could not load saved job descriptions: {error}")

    job_profile_options = [
        "Enter a new job description",
        *[
            f"Saved job #{profile['job_profile_id']}: "
            f"{profile['job_title'] or 'Untitled job'}"
            for profile in saved_job_profiles
        ],
    ]
    selected_job_option = st.selectbox(
        "Select a saved job description or enter a new one",
        options=job_profile_options,
        key="resume_scoring_job_source",
        on_change=clear_resume_scoring_results,
    )
    if selected_job_option == job_profile_options[0]:
        selected_job_profile = None
        job_scope = "new"
    else:
        selected_profile_index = job_profile_options.index(selected_job_option) - 1
        selected_job_profile = saved_job_profiles[selected_profile_index]
        job_scope = f"saved_{selected_job_profile['job_profile_id']}"

    job_widget_defaults = {
        f"resume_scoring_title_{job_scope}": (
            selected_job_profile["job_title"] if selected_job_profile else ""
        ),
        f"resume_scoring_description_{job_scope}": (
            selected_job_profile["job_description"] if selected_job_profile else ""
        ),
        f"resume_scoring_skills_{job_scope}": (
            ", ".join(selected_job_profile["required_skills"])
            if selected_job_profile
            else ""
        ),
        f"resume_scoring_experience_terms_{job_scope}": (
            ", ".join(selected_job_profile["experience_keywords"])
            if selected_job_profile
            else ""
        ),
        f"resume_scoring_education_terms_{job_scope}": (
            ", ".join(selected_job_profile["education_keywords"])
            if selected_job_profile
            else ""
        ),
        f"resume_scoring_project_terms_{job_scope}": (
            ", ".join(selected_job_profile["project_certification_keywords"])
            if selected_job_profile
            else ""
        ),
    }
    for widget_key, default_value in job_widget_defaults.items():
        st.session_state.setdefault(widget_key, default_value)

    candidate_ids = [
        candidate["Candidate ID"]
        for candidate in candidates
        if isinstance(candidate.get("Candidate ID"), int)
    ]
    candidate_labels = {
        candidate["Candidate ID"]: (
            f"{candidate.get('Name') or 'Name not found'} — "
            f"{candidate.get('Email') or 'Email not found'} "
            f"(ID {candidate['Candidate ID']})"
        )
        for candidate in candidates
        if isinstance(candidate.get("Candidate ID"), int)
    }

    with st.form("resume_scoring_form", border=True):
        st.subheader("Evaluation setup", icon=":material/tune:")
        job_title = st.text_input(
            "Job title",
            key=f"resume_scoring_title_{job_scope}",
        )
        job_description = st.text_area(
            "Job description",
            height=180,
            key=f"resume_scoring_description_{job_scope}",
        )
        required_skills_text = st.text_area(
            "Required skills",
            height=90,
            key=f"resume_scoring_skills_{job_scope}",
            help=(
                "Separate skills with commas or new lines. If blank, "
                "recognized skills are extracted from the job description."
            ),
        )
        experience_keywords_text = st.text_input(
            "Relevant experience keywords",
            key=f"resume_scoring_experience_terms_{job_scope}",
            help=(
                "Separate phrases with commas. If blank, meaningful words "
                "from the job title are used."
            ),
        )
        education_keywords_text = st.text_input(
            "Education requirement keywords",
            key=f"resume_scoring_education_terms_{job_scope}",
            help=(
                "Separate phrases with commas. If blank, explicit education "
                "requirements are inferred from the job description."
            ),
        )
        project_keywords_text = st.text_input(
            "Project and certification keywords",
            key=f"resume_scoring_project_terms_{job_scope}",
            help="If blank, the required skills are used for this category.",
        )
        selected_candidate_ids = st.multiselect(
            "Candidates to compare",
            options=candidate_ids,
            format_func=lambda candidate_id: candidate_labels.get(
                candidate_id,
                f"Candidate ID {candidate_id}",
            ),
            key="resume_scoring_candidate_ids",
            help="Select one or more processed candidates from SQLite.",
        )
        score_submitted = st.form_submit_button(
            "Evaluate and save scores",
            type="primary",
            disabled=not candidate_ids,
            key="score_resume_candidates",
        )

    if not candidates:
        st.info("Process a resume before evaluating candidates.")

    if score_submitted:
        st.session_state.resume_scoring_results = None
        if not job_title.strip():
            st.error("Enter a job title before scoring candidates.")
        elif not job_description.strip():
            st.error("Enter a job description before scoring candidates.")
        elif not selected_candidate_ids:
            st.error("Select at least one candidate to evaluate.")
        else:
            required_skills = parse_required_skills(
                required_skills_text,
                job_description,
            )
            if not required_skills:
                st.error(
                    "Enter required skills or include recognizable skills in "
                    "the job description."
                )
            else:
                experience_keywords = parse_keywords(experience_keywords_text)
                if not experience_keywords:
                    experience_keywords = derive_role_keywords(job_title)
                education_keywords = parse_keywords(education_keywords_text)
                if not education_keywords:
                    education_keywords = extract_education_keywords(
                        job_description
                    )
                project_certification_keywords = parse_keywords(
                    project_keywords_text
                )
                if not project_certification_keywords:
                    project_certification_keywords = required_skills
                disallowed_terms = find_disallowed_scoring_terms(
                    [
                        required_skills,
                        experience_keywords,
                        education_keywords,
                        project_certification_keywords,
                    ],
                    education_keywords=education_keywords,
                )

                candidate_lookup = {
                    candidate["Candidate ID"]: candidate
                    for candidate in candidates
                    if isinstance(candidate.get("Candidate ID"), int)
                }
                if disallowed_terms:
                    st.error(
                        "Scoring criteria cannot include protected or proxy "
                        "attributes. Remove: "
                        + ", ".join(disallowed_terms)
                    )
                elif any(
                    candidate_id not in candidate_lookup
                    for candidate_id in selected_candidate_ids
                ):
                    st.error(
                        "One or more selected candidates are no longer available. "
                        "Refresh the page and select them again."
                    )
                else:
                    evaluated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    score_results = []
                    evaluations_to_save = []
                    for candidate_id in selected_candidate_ids:
                        candidate = candidate_lookup[candidate_id]
                        matching_skills, missing_skills, _ = (
                            compare_candidate_skills(candidate, required_skills)
                        )
                        evaluation = evaluate_candidate(
                            candidate,
                            required_skills,
                            matching_skills,
                            missing_skills,
                            experience_keywords,
                            education_keywords,
                            project_certification_keywords,
                        )
                        score_results.append(
                            {
                                "candidate": candidate,
                                **evaluation,
                            }
                        )
                        evaluations_to_save.append(
                            {
                                "candidate_id": candidate_id,
                                "job_title": job_title.strip(),
                                "job_description": job_description.strip(),
                                "required_skills": required_skills,
                                "experience_keywords": experience_keywords,
                                "education_keywords": education_keywords,
                                "project_certification_keywords": (
                                    project_certification_keywords
                                ),
                                "overall_score": evaluation["overall_score"],
                                "category_scores": evaluation["category_scores"],
                                "details": {
                                    "category_details": (
                                        evaluation["category_details"]
                                    ),
                                    "matching_skills": (
                                        evaluation["matching_skills"]
                                    ),
                                    "missing_skills": evaluation["missing_skills"],
                                    "strengths": evaluation["strengths"],
                                    "suggestions": evaluation["suggestions"],
                                    "assessable_weight": (
                                        evaluation["assessable_weight"]
                                    ),
                                },
                                "evaluated_at": evaluated_at,
                            }
                        )

                    try:
                        evaluation_ids = save_resume_evaluations(
                            evaluations_to_save
                        )
                    except DatabaseError as error:
                        st.error(f"Could not save resume scores: {error}")
                    else:
                        st.session_state.resume_scoring_results = {
                            "job_title": job_title.strip(),
                            "required_skills": required_skills,
                            "evaluated_at": evaluated_at,
                            "evaluation_ids": evaluation_ids,
                            "results": score_results,
                        }
                        st.session_state.resume_scoring_saved_count = len(
                            score_results
                        )
                        st.rerun()

    scoring_results = st.session_state.resume_scoring_results
    if scoring_results:
        st.subheader(f"Results for {scoring_results['job_title']}")
        with st.grid(3, min_column_width=190, gap="small"):
            st.metric(
                "Candidates scored",
                len(scoring_results["results"]),
                border=True,
            )
            st.metric(
                "Required skills",
                len(scoring_results["required_skills"]),
                border=True,
            )
            st.metric(
                "Saved at",
                scoring_results["evaluated_at"],
                border=True,
            )

        sort_order = st.selectbox(
            "Sort candidates",
            [
                "Overall score: high to low",
                "Overall score: low to high",
                "Candidate name: A to Z",
            ],
            key="resume_scoring_sort",
        )
        if sort_order == "Overall score: low to high":
            sorted_score_results = sorted(
                scoring_results["results"],
                key=lambda result: (
                    result["overall_score"],
                    (result["candidate"].get("Name") or "").casefold(),
                ),
            )
        elif sort_order == "Candidate name: A to Z":
            sorted_score_results = sorted(
                scoring_results["results"],
                key=lambda result: (
                    result["candidate"].get("Name") or ""
                ).casefold(),
            )
        else:
            sorted_score_results = sorted(
                scoring_results["results"],
                key=lambda result: (
                    -result["overall_score"],
                    (result["candidate"].get("Name") or "").casefold(),
                ),
            )

        comparison_rows = []
        for result in sorted_score_results:
            row = {
                "Candidate": result["candidate"].get("Name") or "Name not found",
                "Overall score": f"{result['overall_score']:.1f}/100",
                "Assessable weight": f"{result['assessable_weight']}%",
            }
            for category, label in SCORING_LABELS.items():
                score = result["category_scores"][category]
                row[label] = (
                    f"{score:.1f}%" if score is not None else "Not assessed"
                )
            comparison_rows.append(row)
        st.subheader("Candidate comparison")
        st.dataframe(
            pd.DataFrame(comparison_rows),
            hide_index=True,
            alt="Resume score comparison by candidate and weighted category",
        )

        st.subheader("Candidate scorecards")
        for result_index, result in enumerate(sorted_score_results):
            candidate = result["candidate"]
            candidate_id = candidate.get("Candidate ID", result_index)
            with st.container(
                border=True,
                key=f"scoring_candidate_{candidate_id}",
            ):
                summary_columns = st.columns([3, 1])
                summary_columns[0].subheader(
                    candidate.get("Name") or "Name not found"
                )
                summary_columns[1].metric(
                    "Overall score",
                    f"{result['overall_score']:.1f}/100",
                    border=True,
                )
                st.progress(
                    result["overall_score"] / 100,
                    text=(
                        f"{result['assessable_weight']}% of the original "
                        "category weight was assessable"
                    ),
                )

                with st.grid(2, min_column_width=240, gap="small"):
                    for category, label in SCORING_LABELS.items():
                        category_detail = result["category_details"][category]
                        category_score = result["category_scores"][category]
                        with st.container(border=True):
                            st.markdown(
                                f"**{label} ({SCORING_WEIGHTS[category]}%)**"
                            )
                            if category_score is None:
                                st.caption(
                                    "Not assessed: "
                                    + category_detail["reason"]
                                )
                            else:
                                st.metric(
                                    "Category score",
                                    f"{category_score:.1f}%",
                                    border=True,
                                )
                                st.progress(
                                    category_score / 100,
                                    text=(
                                        f"{len(category_detail['matching'])} of "
                                        f"{len(category_detail['matching']) + len(category_detail['missing'])} "
                                        "criteria matched"
                                    ),
                                )
                                if category_detail["reason"]:
                                    st.caption(category_detail["reason"])

                skills_columns = st.columns(2)
                with skills_columns[0]:
                    st.markdown("**Matching skills**")
                    st.write(
                        ", ".join(result["matching_skills"]) or "None found."
                    )
                with skills_columns[1]:
                    st.markdown("**Missing skills**")
                    st.write(", ".join(result["missing_skills"]) or "None.")

                st.markdown("**Relevant experience evidence**")
                st.text(candidate.get("Experience") or "No experience details found.")
                st.write(
                    "Matched terms:",
                    ", ".join(result["experience"]["matching"]) or "None",
                )
                st.write(
                    "Missing terms:",
                    ", ".join(result["experience"]["missing"]) or "None",
                )

                st.markdown("**Education relevance evidence**")
                st.text(candidate.get("Education") or "No education details found.")
                st.write(
                    "Matched terms:",
                    ", ".join(result["education"]["matching"]) or "None",
                )
                st.write(
                    "Missing terms:",
                    ", ".join(result["education"]["missing"]) or "None",
                )

                st.markdown("**Projects and certification evidence**")
                project_evidence = "\n".join(
                    value
                    for value in (
                        candidate.get("Projects"),
                        candidate.get("Certifications"),
                    )
                    if isinstance(value, str) and value.strip()
                )
                st.text(project_evidence or "No project or certification details found.")

                strengths_column, suggestions_column = st.columns(2)
                with strengths_column:
                    st.markdown("**Candidate strengths**")
                    for strength in result["strengths"]:
                        st.write(f"- {strength}")
                with suggestions_column:
                    st.markdown("**Improvement suggestions**")
                    for suggestion in result["suggestions"]:
                        st.write(f"- {suggestion}")

    try:
        recent_evaluations = get_recent_resume_evaluations()
    except DatabaseError as error:
        st.error(f"Could not load saved evaluation history: {error}")
    else:
        if recent_evaluations:
            st.subheader("Recently saved evaluations")
            recent_rows = [
                {
                    "Candidate": evaluation["candidate_name"],
                    "Job title": evaluation["job_title"],
                    "Score": f"{evaluation['overall_score']:.1f}/100",
                    "Evaluated at": evaluation["evaluated_at"],
                }
                for evaluation in recent_evaluations
            ]
            st.dataframe(
                pd.DataFrame(recent_rows),
                hide_index=True,
                alt="Recently saved resume scoring results",
            )

elif page == "Candidate Ranking":
    render_page_header(
        "Candidate ranking",
        "Review existing resume scores for a saved job profile. "
        "Scores are not recalculated on this page.",
        ":material/leaderboard:",
    )
    st.warning(
        "This is an educational decision-support prototype, not an automatic "
        "hiring system. Rankings use only saved, job-related evaluation scores "
        "and exclude sensitive personal attributes.",
        title="Human review required",
    )
    with st.expander("How candidate rankings work"):
        st.markdown(
            "Candidates are ordered by the saved overall score for the selected "
            "job profile, highest to lowest. Scores are retrieved from AI Resume "
            "Scoring and are not recalculated here."
        )
        st.markdown(
            "\n".join(
                f"- {label}: {SCORING_WEIGHTS[category]}%"
                for category, label in SCORING_LABELS.items()
            )
        )
        st.caption(
            "The existing scoring module proportionally reweights assessable "
            "categories when resume evidence is missing. Candidates without a "
            "saved score for the selected job are excluded and identified above."
        )

    try:
        ranking_job_profiles = get_scoring_job_profiles()
    except DatabaseError as error:
        ranking_job_profiles = []
        st.error(f"Could not load saved job profiles: {error}")

    if not ranking_job_profiles:
        st.info(
            "There are no saved resume scores to rank yet. Score candidates "
            "for a job in AI Resume Scoring first."
        )
    else:
        job_profile_by_id = {
            profile["job_profile_id"]: profile
            for profile in ranking_job_profiles
        }
        job_profile_labels = {}
        for profile in ranking_job_profiles:
            description = " ".join(profile["job_description"].split())
            description_summary = (
                description[:90] + ("…" if len(description) > 90 else "")
            )
            job_profile_labels[profile["job_profile_id"]] = (
                f"{profile['job_title'] or 'Untitled job'} — "
                f"{description_summary or 'No description'} "
                f"(saved profile {profile['job_profile_id']})"
            )

        selected_job_profile_id = st.selectbox(
            "Select a saved job role or job description",
            options=list(job_profile_by_id),
            format_func=lambda profile_id: job_profile_labels.get(
                profile_id,
                f"Saved job profile {profile_id}",
            ),
            key="candidate_ranking_job_profile",
        )
        try:
            ranking_data = get_resume_evaluations_for_job_profile(
                selected_job_profile_id
            )
        except DatabaseError as error:
            st.error(f"Could not load saved rankings: {error}")
        else:
            selected_profile = job_profile_by_id[selected_job_profile_id]
            job_profile = ranking_data["job_profile"]
            ranked_candidates = ranking_data["ranked_candidates"]
            unscored_candidates = ranking_data["unscored_candidates"]

            st.subheader(job_profile["job_title"] or "Saved job profile")
            with st.expander("View saved job description"):
                st.text(job_profile["job_description"] or "No description saved.")

            with st.grid(3, min_column_width=190, gap="medium"):
                st.metric(
                    "Candidates ranked",
                    len(ranked_candidates),
                    border=True,
                )
                st.metric(
                    "Candidates without a saved score",
                    len(unscored_candidates),
                    border=True,
                )
                st.metric(
                    "Latest evaluation",
                    selected_profile.get("latest_evaluated_at") or "Not recorded",
                    border=True,
                )

            if unscored_candidates:
                st.info(
                    f"{len(unscored_candidates)} candidate(s) have no saved "
                    "score for this job and are excluded from the ranking. "
                    "Evaluate them in AI Resume Scoring to include them."
                )

            if not ranked_candidates:
                st.info("No candidates have a saved score for this job profile.")
            else:
                skill_options = job_profile.get("required_skills") or sorted(
                    {
                        skill
                        for candidate in ranked_candidates
                        for skill in candidate["matching_skills"]
                    },
                    key=str.casefold,
                )
                filter_columns = st.columns([1, 2])
                minimum_score = filter_columns[0].slider(
                    "Minimum overall score",
                    min_value=0,
                    max_value=100,
                    value=0,
                    step=5,
                    key=f"candidate_ranking_minimum_{selected_job_profile_id}",
                )
                selected_matching_skills = filter_columns[1].multiselect(
                    "Filter by matching skills",
                    options=skill_options,
                    key=f"candidate_ranking_skills_{selected_job_profile_id}",
                    help="Keep candidates matching at least one selected skill.",
                )
                selected_skill_keys = {
                    skill.casefold() for skill in selected_matching_skills
                }
                filtered_candidates = [
                    candidate
                    for candidate in ranked_candidates
                    if candidate["overall_score"] >= minimum_score
                    and (
                        not selected_skill_keys
                        or selected_skill_keys.intersection(
                            skill.casefold()
                            for skill in candidate["matching_skills"]
                        )
                    )
                ]

                st.caption(
                    f"Showing {len(filtered_candidates)} of "
                    f"{len(ranked_candidates)} scored candidates. "
                    "Equal scores share a rank."
                )
                if filtered_candidates:
                    table_rows = []
                    export_rows = []
                    current_rank = 0
                    previous_score = None
                    for position, candidate in enumerate(
                        filtered_candidates,
                        start=1,
                    ):
                        score = candidate["overall_score"]
                        if score != previous_score:
                            current_rank = position
                            previous_score = score

                        name = candidate["candidate_name"] or "Name not found"
                        categories = candidate["category_scores"]
                        category_labels = {
                            category: (
                                f"{value:.1f}%"
                                if isinstance(value, (int, float))
                                and not isinstance(value, bool)
                                else "Not assessed"
                            )
                            for category, value in (
                                (
                                    category,
                                    categories.get(category),
                                )
                                for category in SCORING_LABELS
                            )
                        }
                        table_rows.append(
                            {
                                "Rank": current_rank,
                                "Candidate": name,
                                "Overall score": score,
                                "Technical skills score": category_labels[
                                    "technical_skills"
                                ],
                                "Experience score": category_labels[
                                    "relevant_experience"
                                ],
                                "Education score": category_labels[
                                    "education_relevance"
                                ],
                                "Projects and certifications score": category_labels[
                                    "projects_certifications"
                                ],
                                "Matching skills": candidate["matching_skills"],
                            }
                        )

                        detail = candidate["details"]
                        category_details = detail.get("category_details") or {}
                        explanation_parts = []
                        for category, label in SCORING_LABELS.items():
                            category_score = categories.get(category)
                            evidence = category_details.get(category) or {}
                            matching = evidence.get("matching") or []
                            missing = evidence.get("missing") or []
                            if category_score is None:
                                reason = evidence.get("reason") or "Not assessed."
                                explanation_parts.append(
                                    f"{label}: not assessed ({reason})"
                                )
                            elif matching or missing:
                                explanation_parts.append(
                                    f"{label}: {category_score:.1f}% "
                                    f"({len(matching)} of "
                                    f"{len(matching) + len(missing)} saved "
                                    "criteria matched)"
                                )
                            else:
                                explanation_parts.append(
                                    f"{label}: {category_score:.1f}% "
                                    "(saved category detail unavailable)"
                                )
                        table_rows[-1]["Score explanation"] = "; ".join(
                            explanation_parts
                        )
                        export_rows.append(
                            {
                                "Rank": current_rank,
                                "Candidate ID": candidate["candidate_id"],
                                "Candidate": name,
                                "Overall score": score,
                                "Technical skills score": category_labels[
                                    "technical_skills"
                                ],
                                "Experience score": category_labels[
                                    "relevant_experience"
                                ],
                                "Education score": category_labels[
                                    "education_relevance"
                                ],
                                "Projects and certifications score": (
                                    category_labels["projects_certifications"]
                                ),
                                "Matching skills": ", ".join(
                                    candidate["matching_skills"]
                                ),
                                "Missing skills": ", ".join(
                                    candidate["missing_skills"]
                                ),
                                "Score explanation": "; ".join(
                                    explanation_parts
                                ),
                                "Evaluated at": candidate["evaluated_at"],
                            }
                        )

                    ranking_dataframe = pd.DataFrame(table_rows)
                    with st.container(
                        border=True,
                        key="ranking_table_card",
                    ):
                        st.subheader(
                            "Ranked candidates",
                            icon=":material/leaderboard:",
                        )
                        st.dataframe(
                            ranking_dataframe,
                            column_config={
                                "Rank": st.column_config.NumberColumn(
                                    format="%d",
                                    width="small",
                                ),
                                "Candidate": st.column_config.TextColumn(
                                    pinned=True,
                                ),
                                "Overall score": st.column_config.ProgressColumn(
                                    min_value=0,
                                    max_value=100,
                                    format="%.1f%%",
                                ),
                                "Matching skills": st.column_config.ListColumn(
                                    "Matching skills",
                                ),
                            },
                            hide_index=True,
                            alt="Candidates ranked by their saved resume evaluation scores",
                        )
                        st.download_button(
                            "Export filtered ranking as CSV",
                            data=pd.DataFrame(export_rows).to_csv(
                                index=False
                            ).encode("utf-8-sig"),
                            file_name="candidate_ranking.csv",
                            mime="text/csv",
                            icon=":material/download:",
                            key=f"candidate_ranking_export_{selected_job_profile_id}",
                        )

                    ranked_by_id = {
                        candidate["candidate_id"]: candidate
                        for candidate in filtered_candidates
                    }
                    comparison_labels = {
                        candidate["candidate_id"]: (
                            f"{candidate['candidate_name'] or 'Name not found'} "
                            f"(ID {candidate['candidate_id']})"
                        )
                        for candidate in filtered_candidates
                    }
                    selected_comparison_ids = st.multiselect(
                        "Select candidates for detailed comparison",
                        options=list(ranked_by_id),
                        format_func=lambda candidate_id: comparison_labels.get(
                            candidate_id,
                            f"Candidate ID {candidate_id}",
                        ),
                        key=f"candidate_ranking_compare_{selected_job_profile_id}",
                    )
                    if selected_comparison_ids:
                        comparison_candidates = [
                            ranked_by_id[candidate_id]
                            for candidate_id in selected_comparison_ids
                        ]
                        comparison_rows = []
                        for candidate in comparison_candidates:
                            categories = candidate["category_scores"]
                            comparison_category_labels = {
                                category: (
                                    f"{value:.1f}%"
                                    if isinstance(value, (int, float))
                                    and not isinstance(value, bool)
                                    else "Not assessed"
                                )
                                for category, value in (
                                    (
                                        category,
                                        categories.get(category),
                                    )
                                    for category in SCORING_LABELS
                                )
                            }
                            comparison_rows.append(
                                {
                                    "Candidate": (
                                        candidate["candidate_name"]
                                        or "Name not found"
                                    ),
                                    "Overall score": (
                                        f"{candidate['overall_score']:.1f}%"
                                    ),
                                    "Technical skills score": (
                                        comparison_category_labels[
                                            "technical_skills"
                                        ]
                                    ),
                                    "Experience score": (
                                        comparison_category_labels[
                                            "relevant_experience"
                                        ]
                                    ),
                                    "Education score": (
                                        comparison_category_labels[
                                            "education_relevance"
                                        ]
                                    ),
                                    "Projects and certifications score": (
                                        comparison_category_labels[
                                            "projects_certifications"
                                        ]
                                    ),
                                    "Matching skills": ", ".join(
                                        candidate["matching_skills"]
                                    )
                                    or "None recorded",
                                }
                            )
                        with st.container(
                            border=True,
                            key="ranking_comparison_card",
                        ):
                            st.subheader(
                                "Selected candidate comparison",
                                icon=":material/compare_arrows:",
                            )
                            st.dataframe(
                                pd.DataFrame(comparison_rows),
                                hide_index=True,
                                alt="Detailed comparison of selected candidate scores",
                            )

                    for candidate in filtered_candidates:
                        candidate_name = (
                            candidate["candidate_name"] or "Name not found"
                        )
                        with st.expander(
                            f"Why {candidate_name} received this score"
                        ):
                            st.metric(
                                "Saved overall score",
                                f"{candidate['overall_score']:.1f}/100",
                                border=True,
                            )
                            st.caption(
                                "The score is loaded from AI Resume Scoring; "
                                "this page does not recalculate it. Each "
                                "category uses the saved score and evidence."
                            )
                            details = candidate["details"]
                            category_details = (
                                details.get("category_details") or {}
                            )
                            categories = candidate["category_scores"]
                            for category, label in SCORING_LABELS.items():
                                category_score = categories.get(category)
                                evidence = category_details.get(category) or {}
                                with st.container(border=True):
                                    st.markdown(
                                        f"**{label} "
                                        f"({SCORING_WEIGHTS[category]}% weight)**"
                                    )
                                    if category_score is None:
                                        st.caption(
                                            "Not assessed: "
                                            + (
                                                evidence.get("reason")
                                                or "No saved category score."
                                            )
                                        )
                                    else:
                                        st.metric(
                                            "Saved category score",
                                            f"{category_score:.1f}%",
                                            border=True,
                                        )
                                        matching = evidence.get("matching") or []
                                        missing = evidence.get("missing") or []
                                        if matching or missing:
                                            st.caption(
                                                f"{len(matching)} of "
                                                f"{len(matching) + len(missing)} "
                                                "saved criteria matched."
                                            )
                                            st.write(
                                                "Matching evidence:",
                                                ", ".join(matching)
                                                or "None recorded.",
                                            )
                                            st.write(
                                                "Missing criteria:",
                                                ", ".join(missing) or "None.",
                                            )
                                        else:
                                            st.caption(
                                                "Saved category evidence details "
                                                "are unavailable."
                                            )

                            st.markdown("**Matching skills**")
                            st.write(
                                ", ".join(candidate["matching_skills"])
                                or "None recorded."
                            )
                            st.markdown("**Missing skills**")
                            st.write(
                                ", ".join(candidate["missing_skills"])
                                or "None recorded."
                            )
                            strengths = details.get("strengths") or []
                            suggestions = details.get("suggestions") or []
                            if strengths:
                                st.markdown("**Saved strengths**")
                                for strength in strengths:
                                    st.write(f"- {strength}")
                            if suggestions:
                                st.markdown("**Saved improvement suggestions**")
                                for suggestion in suggestions:
                                    st.write(f"- {suggestion}")
                            st.caption(
                                "Evaluation date: "
                                + (candidate["evaluated_at"] or "Not recorded")
                            )
                else:
                    st.info(
                        "No scored candidates match the selected score and "
                        "skill filters."
                    )

elif page == "Interview Tracking":
    st.title("Interview tracking", icon=":material/calendar_month:")
    st.write(
        "Interview scheduling and outcome tracking are not connected to this "
        "workspace yet."
    )
    st.info(
        "No interview records are available. This page does not create sample "
        "candidates or interview activity.",
        icon=":material/info:",
    )
    st.button(
        "Open candidate profiles",
        key="interview_tracking_profiles",
        icon=":material/group:",
        on_click=navigate_to_page,
        args=("Candidate Profiles",),
    )

elif page == "About":
    st.title("About Smart Resume Parser", icon=":material/info:")
    st.write(
        "Smart Resume Parser uses Python and natural language processing "
        "to extract candidate information from PDF, DOCX, and TXT resumes."
    )
    with st.container(border=True):
        st.markdown("**Technology stack**")
        st.write(
            "Python · Streamlit · spaCy · PyMuPDF · python-docx · Pandas · Altair"
        )

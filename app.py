import streamlit as st
import pandas as pd
from supabase import create_client, Client
from datetime import datetime
import io
import zipfile
import os
import base64
import re
from difflib import SequenceMatcher
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

# --- PAGE CONFIGURATION ---
st.set_page_config(
    page_title="KEA Comprehensive School Management System",
    page_icon="🏫",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- SUPABASE CONNECTION SETUP ---
@st.cache_resource
def init_supabase():
    try:
        url = st.secrets["supabase"]["url"]
        key = st.secrets["supabase"]["key"]
        return create_client(url, key)
    except Exception as e:
        st.error(f"Failed to connect to Supabase. Check secrets.toml configuration. Details: {e}")
        return None

supabase = init_supabase()

# =========================================================
# --- SUBSCRIPTION & SYSTEM LICENSE GATEKEEPER ---
# =========================================================
def check_subscription():
    if not supabase:
        return
    try:
        response = (
            supabase.table("school_subscriptions")
            .select("*")
            .eq("school_id", "KEA_COMPREHENSIVE")
            .execute()
        )
        if response.data:
            sub_info = response.data[0]
            expiry_str = sub_info.get("expiry_date")
            status = sub_info.get("status", "INACTIVE").upper()
            
            if expiry_str:
                expiry_date = datetime.strptime(expiry_str, "%Y-%m-%d").date()
                today = datetime.now().date()
                
                if status != "ACTIVE" or today > expiry_date:
                    st.error("🔒 **System Access Expired**")
                    st.warning(
                        "The subscription license for KEA Comprehensive School SMS has ended or is inactive. "
                        "Please contact the system developer to renew your access."
                    )
                    st.stop()
    except Exception:
        pass

check_subscription()

# --- INITIALIZE SESSION STATE ---
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.session_state.role = ""
    st.session_state.full_name = ""

if "voice_queue" not in st.session_state:
    st.session_state.voice_queue = []

# --- CURRICULUM & LEARNING AREAS DEFINITIONS ---
LOWER_PRIMARY_SUBJECTS = [
    "MATHEMATICS", "ENGLISH", "KISWAHILI",
    "ENVIRONMENTAL", "RELIGIOUS EDUCATION", "CREATIVE ARTS"
]

UPPER_PRIMARY_SUBJECTS = [
    "MATHEMATICS", "ENGLISH", "KISWAHILI",
    "SCIENCE AND TECHNOLOGY", "AGRICULTURE AND NUTRITION",
    "RELIGIOUS EDUCATION", "CREATIVE ARTS", "SOCIAL STUDIES"
]

JUNIOR_SCHOOL_SUBJECTS = [
    "MATHEMATICS", "ENGLISH", "KISWAHILI", "INTEGRATED SCIENCE",
    "AGRICULTURE", "PRETECHNICAL STUDIES", "SOCIAL STUDIES",
    "CHRISTIAN RELIGIOUS EDUCATION", "CREATIVE ARTS SPORTS"
]

def get_learning_areas_for_grade(grade_str):
    g_lower = grade_str.strip().lower()
    if any(g in g_lower for g in ["grade 1", "grade 2", "grade 3"]):
        return LOWER_PRIMARY_SUBJECTS
    elif any(g in g_lower for g in ["grade 4", "grade 5", "grade 6"]):
        return UPPER_PRIMARY_SUBJECTS
    else:
        return JUNIOR_SCHOOL_SUBJECTS

SUBJECT_ABBR_MAP = {
    "MATHEMATICS": "MATHS",
    "ENGLISH": "ENG",
    "KISWAHILI": "KIS",
    "ENVIRONMENTAL": "ENV",
    "RELIGIOUS EDUCATION": "RE",
    "CREATIVE ARTS": "CA",
    "SCIENCE AND TECHNOLOGY": "SCI & TECH",
    "AGRICULTURE AND NUTRITION": "AGRI & NUTR",
    "SOCIAL STUDIES": "SOCIAL",
    "INTEGRATED SCIENCE": "INT SCI",
    "AGRICULTURE": "AGRIC",
    "PRETECHNICAL STUDIES": "PRETECH",
    "CHRISTIAN RELIGIOUS EDUCATION": "CRE",
    "CREATIVE ARTS SPORTS": "CAS"
}

SUBJECT_COLUMN_MAP = {
    "CREATIVE ARTS SPORTS": "creative_arts_sports",
    "CHRISTIAN RELIGIOUS EDUCATION": "christian_religious_education",
    "PRETECHNICAL STUDIES": "pretechnical_studies",
    "INTEGRATED SCIENCE": "integrated_science",
    "SOCIAL STUDIES": "social_studies",
    "SCIENCE AND TECHNOLOGY": "science_and_technology",
    "AGRICULTURE AND NUTRITION": "agriculture_and_nutrition",
    "RELIGIOUS EDUCATION": "religious_education",
    "CREATIVE ARTS": "creative_arts",
    "ENVIRONMENTAL": "environmental"
}

def get_db_col_name(subject_name):
    subject_clean = subject_name.strip().upper()
    if subject_clean in SUBJECT_COLUMN_MAP:
        return SUBJECT_COLUMN_MAP[subject_clean]
    return subject_name.lower().strip().replace(" ", "_").replace(".", "").replace("(", "").replace(")", "")

# --- VOICE PARSING & STUDENT MATCHING HELPERS ---
NUMBER_WORDS = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4,
    "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9,
    "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13,
    "fourteen": 14, "fifteen": 15, "sixteen": 16, "seventeen": 17,
    "eighteen": 18, "nineteen": 19, "twenty": 20, "thirty": 30,
    "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
    "eighty": 80, "ninety": 90, "hundred": 100
}

def words_to_number_phrase(tokens):
    total = 0
    current = 0
    found_any = False
    for tok in tokens:
        t = tok.lower().strip(".,!?%")
        if t in NUMBER_WORDS:
            found_any = True
            val = NUMBER_WORDS[t]
            if val == 100:
                current = (current if current > 0 else 1) * 100
            else:
                current += val
        elif re.fullmatch(r"\d+(?:\.\d+)?", t):
            found_any = True
            current += float(t)
        else:
            if found_any:
                break
    total += current
    return total if found_any else None

def parse_spoken_mark_command(transcript: str):
    """
    Parses spoken text like:
      - 'John Otieno 84'
      - 'Mary Achieng marks 67 percent'
      - 'Brian Kamau seventy five'
    Returns (spoken_name, score_float, error_msg)
    """
    if not transcript or not transcript.strip():
        return "", None, "Empty voice command."

    cleaned = transcript.strip()
    cleaned = re.sub(r"\b(marks?|score|percent|percentage|out of a hundred|out of 100|is|equals?)\b", " ", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    # First look for numeric digits anywhere (preferring the last number if multiple)
    digit_matches = list(re.finditer(r"\b(\d{1,3}(?:\.\d+)?)\b", cleaned))
    if digit_matches:
        last_match = digit_matches[-1]
        score_val = float(last_match.group(1))
        if score_val < 0 or score_val > 100:
            return "", None, f"Score {score_val} is outside valid range 0–100."
        name_part = (cleaned[:last_match.start()] + " " + cleaned[last_match.end():]).strip(" -:,.")
        name_part = re.sub(r"\s+", " ", name_part).strip()
        if not name_part:
            return "", None, "Could not detect learner name before/after the mark."
        return name_part.title(), score_val, None

    # Otherwise check trailing number words (e.g., "seventy five")
    words = cleaned.split()
    for start_idx in range(len(words)):
        candidate_words = words[start_idx:]
        if all(w.lower().strip(".,!?") in NUMBER_WORDS for w in candidate_words):
            num_val = words_to_number_phrase(candidate_words)
            if num_val is not None:
                if num_val < 0 or num_val > 100:
                    return "", None, f"Score {num_val} is outside valid range 0–100."
                name_part = " ".join(words[:start_idx]).strip(" -:,.")
                if not name_part:
                    return "", None, "Could not detect learner name before the spoken mark."
                return name_part.title(), float(num_val), None

    return "", None, "Could not detect a mark (0–100) in the voice command. Example: 'Otieno 78'."

def match_student_by_spoken_name(spoken_name: str, grade_students: list):
    """
    Matches spoken_name against students in grade_students.
    Returns (best_student_dict_or_None, confidence_label, candidates_list)
    """
    target = re.sub(r"[^a-z0-9\s]", "", spoken_name.lower()).strip()
    target_tokens = [t for t in target.split() if len(t) > 1]
    if not target or not grade_students:
        return None, "No Match", []

    scored = []
    for st_item in grade_students:
        full_name = str(st_item.get("name", "")).strip()
        norm_name = re.sub(r"[^a-z0-9\s]", "", full_name.lower()).strip()
        name_tokens = norm_name.split()

        ratio = SequenceMatcher(None, target, norm_name).ratio()
        token_hits = sum(1 for tok in target_tokens if any(tok == nt or nt.startswith(tok) or tok.startswith(nt) for nt in name_tokens))
        token_score = token_hits / max(len(target_tokens), 1)
        contains_bonus = 0.25 if (target in norm_name or norm_name in target) else 0.0

        combined = min(1.0, (0.45 * ratio) + (0.55 * token_score) + contains_bonus)
        scored.append((combined, token_hits, st_item))

    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    top_score, top_hits, top_student = scored[0]
    second_score = scored[1][0] if len(scored) > 1 else 0.0
    candidates = [s[2] for s in scored[:5]]

    if top_score >= 0.72 and (top_score - second_score >= 0.08 or top_hits >= 2):
        return top_student, f"High ({top_score:.0%})", candidates
    elif top_score >= 0.45:
        return top_student, f"Review ({top_score:.0%})", candidates
    else:
        return None, "Low / Unmatched", candidates

def upsert_single_subject_mark(adm_no: str, target_grade: str, col_key: str, score_val: float, existing_full_rows: dict):
    grade_learning_list = get_learning_areas_for_grade(target_grade)
    existing = existing_full_rows.get(adm_no, {})
    rec = dict(existing) if existing else {"adm_no": adm_no, "grade": target_grade}
    rec["grade"] = target_grade
    rec[col_key] = float(score_val)

    tot_marks = 0.0
    tot_pts = 0
    for sub in grade_learning_list:
        s_key = get_db_col_name(sub)
        val = rec.get(s_key)
        if val is not None and not pd.isna(val) and float(val) >= 0:
            s_val = float(val)
            tot_marks += s_val
            _, _, pts = get_subject_performance(s_val, target_grade)
            if pts:
                tot_pts += pts
    rec["total_marks"] = tot_marks
    rec["total_points"] = tot_pts

    supabase.table("marks").upsert(rec, on_conflict="adm_no").execute()
    existing_full_rows[adm_no] = rec
    return rec

# --- TEACHER SUBJECT & GRADE ASSIGNMENTS ---
TEACHER_ASSIGNMENTS = {
    "Opondo": {
        "class_teacher": "Grade 7",
        "assignments": [
            {"grade": "Grade 7", "subjects": ["ENGLISH", "PRETECHNICAL STUDIES"]},
            {"grade": "Grade 8", "subjects": ["ENGLISH"]},
            {"grade": "Grade 9", "subjects": ["ENGLISH"]}
        ]
    },
    "Lucas": {
        "assignments": [
            {"grade": "Grade 9", "subjects": ["MATHEMATICS", "AGRICULTURE"]},
            {"grade": "Grade 8", "subjects": ["INTEGRATED SCIENCE", "AGRICULTURE"]}
        ]
    },
    "Vincent": {
        "class_teacher": "Grade 9",
        "assignments": [
            {"grade": "Grade 8", "subjects": ["SOCIAL STUDIES", "KISWAHILI"]},
            {"grade": "Grade 7", "subjects": ["SOCIAL STUDIES"]},
            {"grade": "Grade 9", "subjects": ["SOCIAL STUDIES", "KISWAHILI"]}
        ]
    },
    "Grace": {
        "class_teacher": "Grade 8",
        "assignments": [
            {"grade": "Grade 7", "subjects": ["MATHEMATICS", "AGRICULTURE"]},
            {"grade": "Grade 9", "subjects": ["INTEGRATED SCIENCE"]}
        ]
    },
    "Achiyo": {
        "assignments": [
            {"grade": "Grade 9", "subjects": ["CHRISTIAN RELIGIOUS EDUCATION"]}
        ]
    },
    "Balla": {
        "assignments": [
            {"grade": "Grade 8", "subjects": ["CREATIVE ARTS SPORTS"]}
        ]
    },
    "Faith": {
        "assignments": [
            {"grade": "Grade 7", "subjects": ["INTEGRATED SCIENCE", "KISWAHILI"]},
            {"grade": "Grade 8", "subjects": ["CHRISTIAN RELIGIOUS EDUCATION"]}
        ]
    },
    "Elijah": {
        "assignments": [
            {"grade": "Grade 7", "subjects": ["CREATIVE ARTS SPORTS"]},
            {"grade": "Grade 8", "subjects": ["MATHEMATICS", "PRETECHNICAL STUDIES"]},
            {"grade": "Grade 9", "subjects": ["PRETECHNICAL STUDIES", "CREATIVE ARTS SPORTS"]}
        ]
    }
}

PRIMARY_CLASS_TEACHERS = {
    "Grade 1": "Mrs. Milka Ongele",
    "Grade 2": "Mr. Alfred Ndira",
    "Grade 3": "Mr. Charles Onyango",
    "Grade 4": "Mr. Salmon Orem",
    "Grade 5": "Mr. Samuel Jenge",
    "Grade 6": "Mr. Aaron Obondo",
}

DOS_NAME = "Mr. Eliars Opondo"
HOI_NAME = "Mr. Samson Bala"

def _normalize_subject_key(subj_name: str) -> str:
    s = str(subj_name or "").strip().upper()
    aliases = {
        "CREATIVE ARTS AND SPORTS": "CREATIVE ARTS SPORTS",
        "CREATIVE ARTS SPORTS": "CREATIVE ARTS SPORTS",
        "CHRISTIAN RELIGIOUS EDUCATION": "CHRISTIAN RELIGIOUS EDUCATION",
        "RELIGIOUS EDUCATION": "RELIGIOUS EDUCATION",
        "ENVIRONMENTAL": "ENVIRONMENTAL",
        "ENVIRONMENTAL ACTIVITIES": "ENVIRONMENTAL",
    }
    return aliases.get(s, s)

def get_subject_teacher(grade_str: str, subject_name: str) -> str:
    target_g = str(grade_str or "").strip().lower()
    target_s = _normalize_subject_key(subject_name)
    matched_teachers = []

    for teacher_name, info in TEACHER_ASSIGNMENTS.items():
        for item in info.get("assignments", []):
            item_g = str(item.get("grade", "")).strip().lower()
            if item_g == target_g:
                assigned_norm = [_normalize_subject_key(sub) for sub in item.get("subjects", [])]
                if target_s in assigned_norm:
                    matched_teachers.append(teacher_name)

    return ", ".join(matched_teachers) if matched_teachers else "-"

def get_class_teacher(grade_str: str) -> str:
    target_g = str(grade_str or "").strip().lower()
    for teacher_name, info in TEACHER_ASSIGNMENTS.items():
        ct_grade = str(info.get("class_teacher", "")).strip().lower()
        if ct_grade and ct_grade == target_g:
            return teacher_name

    for g_key, ct_name in PRIMARY_CLASS_TEACHERS.items():
        if g_key.lower() == target_g:
            return ct_name

    return ""

# --- AUTHENTICATION & LOGIN SCREEN ---
def login_screen():
    st.markdown("<h1 style='text-align: center; color: #1E3A8A;'>KEA COMPREHENSIVE SCHOOL</h1>", unsafe_allow_html=True)
    st.markdown("<h3 style='text-align: center; color: #4B5563;'>School Management & Information System (2027)</h3>", unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        if os.path.exists("logo.png"):
            st.image("logo.png", width=150)
        
        st.markdown("### Please Login to Continue")
        username = st.text_input("Username").strip()
        password = st.text_input("Password", type="password").strip()
        
        if st.button("Login", type="primary", use_container_width=True):
            if username == "Admin" and password == "janabieli@26!":
                st.session_state.logged_in = True
                st.session_state.username = "Admin"
                st.session_state.role = "DEVELOPER"
                st.session_state.full_name = "System Developer"
                st.success("Welcome back, System Developer!")
                st.rerun()
                
            elif supabase:
                try:
                    res = supabase.table("teachers").select("*").ilike("username", username).execute()
                    if res.data:
                        user = res.data[0]
                        if password == "kea@26" or password == user.get("password"):
                            st.session_state.logged_in = True
                            st.session_state.username = user["username"]
                            st.session_state.role = user["designation"]
                            st.session_state.full_name = user["full_name"]
                            st.success(f"Welcome back, {user['full_name']}!")
                            st.rerun()
                        else:
                            st.error("Incorrect password. Default teacher password is 'kea@26'.")
                    else:
                        st.error("Username not found in teachers directory.")
                except Exception as e:
                    st.error(f"Database error during login: {e}")
            else:
                st.error("Supabase connection not initialized.")

if not st.session_state.logged_in:
    login_screen()
    st.stop()

# --- ROLE & NAVIGATION SETUP ---
role = st.session_state.role
is_admin_role = role in ["HOI", "DHOI", "DEVELOPER"]

st.sidebar.markdown(f"**Logged in as:** {st.session_state.full_name}")
st.sidebar.markdown(f"**Role:** {role}")
if st.sidebar.button("Logout"):
    st.session_state.logged_in = False
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.markdown("### Navigation")

if is_admin_role:
    nav_options = [
        "Dashboard",
        "Students Registration",
        "Marks Entry",
        "Results Analysis",
        "Teachers Portal",
        "Newsletter"
    ]
else:
    nav_options = [
        "Dashboard",
        "Marks Entry",
        "Newsletter"
    ]

page = st.sidebar.selectbox("Go to", nav_options)

# --- GRADING HELPER FUNCTIONS ---
def get_subject_performance(score, grade_str):
    if score is None or pd.isna(score) or float(score) < 0.0:
        return "-", "-", None
    score = float(score)
    g_lower = grade_str.strip().lower()
    is_junior = any(g in g_lower for g in ["grade 7", "grade 8", "grade 9"])

    if is_junior:
        if score <= 10: return "BE2", "Below Expectation 2", 1
        elif score <= 20: return "BE1", "Below Expectation 1", 2
        elif score <= 30: return "AE2", "Approaching Expectation 2", 3
        elif score <= 40: return "AE1", "Approaching Expectation 1", 4
        elif score <= 57: return "ME2", "Meeting Expectation 2", 5
        elif score <= 74: return "ME1", "Meeting Expectation 1", 6
        elif score <= 89: return "EE2", "Exceeding Expectation 2", 7
        else: return "EE1", "Exceeding Expectation 1", 8
    else:
        if score <= 24: return "BE", "Below Expectation", 1
        elif score <= 49: return "AE", "Approaching Expectation", 2
        elif score <= 74: return "ME", "Meeting Expectation", 3
        else: return "EE", "Exceeding Expectation", 4

def calculate_total_grade(total_points, grade_str):
    g_lower = grade_str.strip().lower()
    is_junior = any(g in g_lower for g in ["grade 7", "grade 8", "grade 9"])
    is_lower = any(g in g_lower for g in ["grade 1", "grade 2", "grade 3"])

    if is_junior:
        if total_points <= 13: return "BE2 (Below Expectation 2)"
        elif total_points <= 22: return "BE1 (Below Expectation 1)"
        elif total_points <= 31: return "AE2 (Approaching Expectation 2)"
        elif total_points <= 40: return "AE1 (Approaching Expectation 1)"
        elif total_points <= 49: return "ME2 (Meeting Expectation 2)"
        elif total_points <= 58: return "ME1 (Meeting Expectation 1)"
        elif total_points <= 67: return "EE2 (Exceeding Expectation 2)"
        else: return "EE1 (Exceeding Expectation 1)"
    elif is_lower:
        if total_points <= 8: return "BE (Below Expectation)"
        elif total_points <= 14: return "AE (Approaching Expectation)"
        elif total_points <= 20: return "ME (Meeting Expectation)"
        else: return "EE (Exceeding Expectation)"
    else:
        if total_points <= 11: return "BE (Below Expectation)"
        elif total_points <= 19: return "AE (Approaching Expectation)"
        elif total_points <= 27: return "ME (Meeting Expectation)"
        else: return "EE (Exceeding Expectation)"

def generate_teacher_comment(total_points, top_subject, low_subject, grade_str):
    overall_grade = calculate_total_grade(total_points, grade_str)
    return (
        f"Good effort overall ({overall_grade}). Strong in {top_subject}; "
        f"focus more practice on {low_subject}."
    )

def generate_hoi_comment(total_points, grade_str):
    overall_grade = calculate_total_grade(total_points, grade_str)
    return f"Steady term progress ({overall_grade}). Keep up discipline and aim higher."

def generate_dos_comment(total_points, grade_str):
    overall_grade = calculate_total_grade(total_points, grade_str)
    return f"Commendable work ({overall_grade}). Maintain consistent revision and focus."

def encode_photo_upload(uploaded_file):
    if uploaded_file is None:
        return None
    raw_bytes = uploaded_file.getvalue()
    ext = uploaded_file.type.split("/")[-1] if uploaded_file.type and "/" in uploaded_file.type else "png"
    return f"data:image/{ext};base64," + base64.b64encode(raw_bytes).decode()

# --- PAGE 1: DASHBOARD ---
if page == "Dashboard":
    if is_admin_role:
        st.markdown("""
            <style>
            .banner-card {
                background: linear-gradient(135deg, #1E293B 0%, #0F172A 100%);
                border-radius: 12px;
                padding: 20px;
                color: white;
                border-left: 5px solid #3B82F6;
            }
            .support-card {
                background-color: #EA580C;
                border-radius: 12px;
                padding: 20px;
                color: white;
                text-align: center;
            }
            .metric-card {
                background-color: #1E293B;
                border-radius: 10px;
                padding: 15px;
                border: 1px solid #334155;
                color: white;
                text-align: center;
            }
            .course-card {
                background-color: #1E293B;
                border-radius: 10px;
                padding: 15px;
                color: white;
                border: 1px solid #334155;
                margin-bottom: 10px;
            }
            .grade-card {
                background-color: #1E293B;
                border-radius: 10px;
                padding: 12px;
                border: 1px solid #334155;
                border-top: 3px solid #60A5FA;
                color: white;
                text-align: center;
                margin-bottom: 10px;
            }
            </style>
        """, unsafe_allow_html=True)

        total_students = 0
        male_students = 0
        female_students = 0
        total_teachers = 0
        grade_counts = {f"Grade {i}": 0 for i in range(1, 10)}

        if supabase:
            try:
                students_res = supabase.table("students").select("gender, grade", count="exact").execute()
                teachers_res = supabase.table("teachers").select("*", count="exact").execute()
                
                all_st = students_res.data if students_res.data else []
                total_students = students_res.count if students_res.count is not None else len(all_st)
                male_students = sum(1 for s in all_st if str(s.get("gender", "")).strip().lower() == "male")
                female_students = sum(1 for s in all_st if str(s.get("gender", "")).strip().lower() == "female")
                total_teachers = teachers_res.count if teachers_res.count is not None else len(teachers_res.data)

                for s in all_st:
                    raw_g = str(s.get("grade", "")).strip().lower()
                    clean_num = raw_g.replace("grade", "").strip()
                    matched_key = f"Grade {clean_num}" if clean_num in [str(i) for i in range(1, 10)] else None
                    if matched_key in grade_counts:
                        grade_counts[matched_key] += 1
            except Exception as e:
                st.error(f"Error fetching dashboard metrics: {e}")

        b_col1, b_col2 = st.columns([3, 1])
        with b_col1:
            st.markdown(f"""
                <div class="banner-card">
                    <h3>🎓 KEA COMPREHENSIVE SCHOOL — Management Portal (2027)</h3>
                    <p>Welcome back, <b>{st.session_state.full_name}</b> ({st.session_state.role})! Manage student registrations, subject marks entry, results analysis, and school newsletters seamlessly.</p>
                </div>
            """, unsafe_allow_html=True)
        with b_col2:
            st.markdown("""
                <div class="support-card">
                    <h4 style="margin:0;">📞 School Support</h4>
                    <p style="margin:5px 0 0 0; font-size:16px; font-weight:bold;">+254 726 502 706</p>
                    <small>Migori County, Kenya</small>
                </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        m1, m2, m3, m4 = st.columns(4)
        with m1:
            st.markdown(f"""
                <div class="metric-card">
                    <small style="color:#94A3B8;">TOTAL STUDENTS</small>
                    <h2 style="margin:5px 0; color:#60A5FA;">{total_students}</h2>
                    <small style="color:#34D399;">Active Enrolment (2027)</small>
                </div>
            """, unsafe_allow_html=True)
        with m2:
            st.markdown(f"""
                <div class="metric-card">
                    <small style="color:#94A3B8;">MALE STUDENTS</small>
                    <h2 style="margin:5px 0; color:#38BDF8;">{male_students}</h2>
                    <small style="color:#94A3B8;">Boys Enrolled</small>
                </div>
            """, unsafe_allow_html=True)
        with m3:
            st.markdown(f"""
                <div class="metric-card">
                    <small style="color:#94A3B8;">FEMALE STUDENTS</small>
                    <h2 style="margin:5px 0; color:#F472B6;">{female_students}</h2>
                    <small style="color:#94A3B8;">Girls Enrolled</small>
                </div>
            """, unsafe_allow_html=True)
        with m4:
            st.markdown(f"""
                <div class="metric-card">
                    <small style="color:#94A3B8;">TEACHING STAFF</small>
                    <h2 style="margin:5px 0; color:#A78BFA;">{total_teachers}</h2>
                    <small style="color:#34D399;">Assigned Educators</small>
                </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown("### 👥 Registered Learners & Class Teachers (Grade 1 — Grade 9)")

        g_row_1 = st.columns(5)
        for idx in range(5):
            g_label = f"Grade {idx + 1}"
            ct_label = get_class_teacher(g_label) or "Unassigned"
            with g_row_1[idx]:
                st.markdown(f"""
                    <div class="grade-card">
                        <small style="color:#94A3B8;">{g_label.upper()}</small>
                        <h3 style="margin:4px 0; color:#60A5FA;">{grade_counts[g_label]}</h3>
                        <small style="color:#CBD5E1; display:block;">Learners</small>
                        <small style="color:#93C5FD; display:block; margin-top:4px;"><b>CT:</b> {ct_label}</small>
                    </div>
                """, unsafe_allow_html=True)

        g_row_2 = st.columns(4)
        for idx in range(5, 9):
            g_label = f"Grade {idx + 1}"
            ct_label = get_class_teacher(g_label) or "Unassigned"
            with g_row_2[idx - 5]:
                st.markdown(f"""
                    <div class="grade-card">
                        <small style="color:#94A3B8;">{g_label.upper()}</small>
                        <h3 style="margin:4px 0; color:#34D399;">{grade_counts[g_label]}</h3>
                        <small style="color:#CBD5E1; display:block;">Learners</small>
                        <small style="color:#6EE7B7; display:block; margin-top:4px;"><b>CT:</b> {ct_label}</small>
                    </div>
                """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        c_left, c_right = st.columns([2, 1])
        with c_left:
            st.markdown("### 📚 Comprehensive School Sections")
            cls_col1, cls_col2, cls_col3 = st.columns(3)
            with cls_col1:
                st.markdown("""
                    <div class="course-card">
                        <h4>📘 Lower Primary</h4>
                        <p style="color:#94A3B8; margin:0;">Grade 1 — Grade 3</p>
                        <small style="color:#60A5FA;">6 Learning Areas</small>
                    </div>
                """, unsafe_allow_html=True)
            with cls_col2:
                st.markdown("""
                    <div class="course-card">
                        <h4>📗 Upper Primary</h4>
                        <p style="color:#94A3B8; margin:0;">Grade 4 — Grade 6</p>
                        <small style="color:#60A5FA;">8 Learning Areas</small>
                    </div>
                """, unsafe_allow_html=True)
            with cls_col3:
                st.markdown("""
                    <div class="course-card">
                        <h4>📙 Junior School</h4>
                        <p style="color:#94A3B8; margin:0;">Grade 7 — Grade 9</p>
                        <small style="color:#60A5FA;">9 Learning Areas</small>
                    </div>
                """, unsafe_allow_html=True)
        with c_right:
            st.markdown("### 🗓️ School Calendar")
            st.date_input("Term Calendar View", value=datetime.now())
    else:
        st.markdown(f"""
            <div style="background: linear-gradient(135deg, #1E293B 0%, #0F172A 100%); border-radius: 12px; padding: 25px; color: white; border-left: 5px solid #10B981; margin-bottom: 20px;">
                <h2 style="margin:0; color:#34D399;">👋 Welcome, Teacher {st.session_state.full_name}!</h2>
                <p style="margin:5px 0 0 0; color:#94A3B8;">Professional Educator Portal | Teaching & Learning Area Analysis Dashboard (2027)</p>
            </div>
        """, unsafe_allow_html=True)

        user_key = st.session_state.username
        teacher_info = TEACHER_ASSIGNMENTS.get(user_key, {})
        assignments = teacher_info.get("assignments", [])
        class_teacher_grade = teacher_info.get("class_teacher", None)

        if class_teacher_grade:
            st.success(f"📌 **Class Teacher Responsibility:** You are the Class Teacher for **{class_teacher_grade}**.")

        if not assignments:
            st.warning("No specific teaching assignments are currently configured for your account.")
        else:
            st.markdown("### 📋 Your Assigned Learning Areas & Grades")
            cols = st.columns(min(len(assignments), 3))
            for idx, item in enumerate(assignments):
                with cols[idx % len(cols)]:
                    st.markdown(f"""
                        <div style="background-color: #1E293B; border-radius: 10px; padding: 15px; border: 1px solid #334155; color: white; margin-bottom: 10px;">
                            <h4 style="margin:0; color:#60A5FA;">{item['grade']}</h4>
                            <p style="margin:5px 0 0 0; font-size:13px; color:#CBD5E1;"><b>Subjects:</b> {', '.join(item['subjects'])}</p>
                        </div>
                    """, unsafe_allow_html=True)

# --- PAGE 2: STUDENTS REGISTRATION ---
elif page == "Students Registration":
    if not is_admin_role:
        st.error("Access Denied: Only HOI, DHOI, and Senior Teachers can register students.")
        st.stop()
        
    st.header("Students Registration Portal (2027)")
    tab_manual, tab_excel, tab_manage, tab_edit_learner = st.tabs([
        "Manual Registration",
        "Excel Spreadsheet Upload",
        "Manage Registered Students",
        "Edit Learner & Photo"
    ])
    
    with tab_manual:
        with st.form("manual_student_form"):
            grade = st.selectbox("Grade", [f"Grade {i}" for i in range(1, 10)])
            g_lower = grade.strip().lower()
            is_junior = any(g in g_lower for g in ["grade 7", "grade 8", "grade 9"])
            
            adm_no = st.text_input("Admission Number")
            if is_junior:
                assessment_no = st.text_input("Assessment Number (Mandatory for Junior School)")
            else:
                assessment_no = st.text_input("Assessment Number (Optional for Primary)")
                
            name = st.text_input("Full Name")
            gender = st.selectbox("Gender", ["Male", "Female"])
            photo_file = st.file_uploader("Upload Learner Photo (Optional - Free size)", type=["png", "jpg", "jpeg"])
            
            submit_manual = st.form_submit_button("Admit Student")
            
            if submit_manual:
                if adm_no and name and grade and (not is_junior or assessment_no):
                    try:
                        photo_b64 = encode_photo_upload(photo_file) or ""
                        supabase.table("students").upsert({
                            "adm_no": adm_no.strip(),
                            "assessment_no": assessment_no.strip(),
                            "name": name.strip(),
                            "gender": gender,
                            "grade": grade,
                            "photo": photo_b64
                        }, on_conflict="adm_no").execute()
                        st.success(f"Successfully admitted {name} to {grade}!")
                    except Exception as e:
                        st.error(f"Error saving student: {e}")
                else:
                    st.warning("Please fill in all mandatory fields (Assessment Number is required for Junior School).")

    with tab_excel:
        st.markdown("Upload an Excel spreadsheet with columns: **Adm No**, **Assessment No**, **Name**, **Gender**, **Grade**")
        uploaded_file = st.file_uploader("Choose Excel file", type=["xlsx", "xls"])
        selected_grade_bulk = st.selectbox("Target Grade for Bulk Upload", [f"Grade {i}" for i in range(1, 10)])
        
        if uploaded_file and st.button("Process & Admit Students"):
            try:
                df = pd.read_excel(uploaded_file)
                df.columns = [str(c).strip().lower() for c in df.columns]
                
                adm_col = next((c for c in df.columns if "adm" in c), None)
                name_col = next((c for c in df.columns if "name" in c), None)
                assess_col = next((c for c in df.columns if "assess" in c), None)
                gender_col = next((c for c in df.columns if "gender" in c), None)
                grade_col = next((c for c in df.columns if "grade" in c), None)
                
                if not adm_col or not name_col:
                    st.error("Excel file must contain at least 'Adm No' and 'Name' columns.")
                    st.stop()

                records = []
                for _, row in df.iterrows():
                    adm_val = str(row[adm_col]).strip() if pd.notna(row[adm_col]) else None
                    name_val = str(row[name_col]).strip() if pd.notna(row[name_col]) else None
                    assess_val = str(row[assess_col]).strip() if assess_col and pd.notna(row[assess_col]) else ""
                    gender_val = str(row[gender_col]).strip() if gender_col and pd.notna(row[gender_col]) else "Male"
                    grade_val = str(row[grade_col]).strip() if grade_col and pd.notna(row[grade_col]) else selected_grade_bulk
                    
                    if adm_val and adm_val.lower() != "nan" and name_val and name_val.lower() != "nan":
                        records.append({
                            "adm_no": adm_val,
                            "assessment_no": assess_val,
                            "name": name_val,
                            "gender": gender_val,
                            "grade": grade_val
                        })

                if records:
                    supabase.table("students").upsert(records, on_conflict="adm_no").execute()
                    st.success(f"Successfully uploaded and admitted {len(records)} students!")
            except Exception as e:
                st.error(f"Error processing excel file: {e}")

    with tab_manage:
        st.markdown("### View, Edit & Deregister Students / Grades")
        filter_grade = st.selectbox("Filter by Grade", ["All Grades"] + [f"Grade {i}" for i in range(1, 10)])
        
        try:
            query = supabase.table("students").select("adm_no, assessment_no, name, gender, grade")
            if filter_grade != "All Grades":
                query = query.eq("grade", filter_grade)
            
            res = query.execute()
            students_list = res.data if res.data else []
            
            if not students_list:
                st.info("No students found.")
            else:
                df_students = pd.DataFrame(students_list)
                cols = [c for c in ["adm_no", "assessment_no", "name", "gender", "grade"] if c in df_students.columns]
                df_students = df_students[cols]
                
                st.markdown("#### Registered Students Roster")
                edited_students_df = st.data_editor(
                    df_students,
                    column_config={
                        "adm_no": st.column_config.TextColumn("Adm No", disabled=True),
                        "assessment_no": st.column_config.TextColumn("Assessment No"),
                        "name": st.column_config.TextColumn("Full Name"),
                        "gender": st.column_config.SelectboxColumn("Gender", options=["Male", "Female"]),
                        "grade": st.column_config.SelectboxColumn("Grade", options=[f"Grade {i}" for i in range(1, 10)])
                    },
                    use_container_width=True,
                    hide_index=True,
                    key="students_roster_editor"
                )
                
                if st.button("💾 Save Changes to Database", type="primary"):
                    try:
                        records_to_update = edited_students_df.to_dict(orient="records")
                        supabase.table("students").upsert(records_to_update, on_conflict="adm_no").execute()
                        st.success("Successfully updated student records!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error updating records: {e}")

                st.markdown("---")
                st.markdown("#### Deregister Options")
                d_mode = st.radio("Deregistration Mode", ["Individual Learner", "Whole Grade"], horizontal=True)
                
                if d_mode == "Individual Learner":
                    col_del1, col_del2 = st.columns([3, 1])
                    with col_del1:
                        student_to_delete = st.selectbox(
                            "Select Student to Deregister", 
                            students_list, 
                            format_func=lambda s: f"Adm No: {s['adm_no']} — {s['name']} ({s['grade']})"
                        )
                    with col_del2:
                        st.write("")
                        st.write("")
                        confirm_delete = st.button("🚨 Deregister Student", type="secondary")
                        
                    if confirm_delete and student_to_delete:
                        adm_del = student_to_delete["adm_no"]
                        try:
                            supabase.table("marks").delete().eq("adm_no", adm_del).execute()
                            supabase.table("students").delete().eq("adm_no", adm_del).execute()
                            st.success("Successfully deregistered student.")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error deregistering student: {e}")
                else:
                    grade_to_clear = st.selectbox("Select Whole Grade to Deregister", [f"Grade {i}" for i in range(1, 10)])
                    confirm_grade_del = st.button("⚠️ Deregister All Learners in Grade", type="secondary")
                    if confirm_grade_del:
                        try:
                            grade_students = [s for s in students_list if str(s.get("grade", "")).strip().lower() == grade_to_clear.lower()]
                            for gs in grade_students:
                                supabase.table("marks").delete().eq("adm_no", gs["adm_no"]).execute()
                                supabase.table("students").delete().eq("adm_no", gs["adm_no"]).execute()
                            st.success(f"Successfully deregistered all learners in {grade_to_clear}.")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error clearing grade: {e}")
        except Exception as e:
            st.error(f"Error loading students: {e}")

    with tab_edit_learner:
        subtab_edit_single, subtab_transfer_grade = st.tabs([
            "✏️ Edit Single Learner & Photo",
            "🔄 Transfer Whole Grade"
        ])

        with subtab_edit_single:
            st.markdown("### ✏️ Edit Learner Details & Photo")
            try:
                all_st_res = supabase.table("students").select("adm_no, assessment_no, name, gender, grade").execute()
                all_st_list = sorted(all_st_res.data if all_st_res.data else [], key=lambda x: str(x.get("adm_no", "")))
                
                if not all_st_list:
                    st.info("No registered learners available to edit.")
                else:
                    selected_learner = st.selectbox(
                        "Choose Registered Learner",
                        all_st_list,
                        format_func=lambda s: f"{s.get('adm_no')} — {s.get('name')} ({s.get('grade')})"
                    )
                    
                    if selected_learner:
                        sel_adm = str(selected_learner.get("adm_no", "")).strip()
                        current_photo = ""
                        try:
                            p_res = supabase.table("students").select("photo").eq("adm_no", sel_adm).limit(1).execute()
                            if p_res.data:
                                current_photo = p_res.data[0].get("photo", "") or ""
                        except Exception:
                            current_photo = ""

                        col_info, col_pic = st.columns([2, 1])
                        with col_pic:
                            st.markdown("**Current Photo:**")
                            if current_photo:
                                st.markdown(f"<img src='{current_photo}' style='max-width:140px; max-height:160px; border:1px solid #374151; border-radius:6px;' />", unsafe_allow_html=True)
                            else:
                                st.caption("No photo currently uploaded.")
                        
                        with col_info:
                            with st.form(key=f"edit_learner_form_{sel_adm}"):
                                new_adm_no = st.text_input("Admission Number", value=sel_adm)
                                new_assess_no = st.text_input("Assessment Number", value=str(selected_learner.get("assessment_no") or ""))
                                new_name = st.text_input("Full Name", value=str(selected_learner.get("name", "")))
                                
                                curr_gender = str(selected_learner.get("gender", "Male")).capitalize()
                                gender_idx = 0 if curr_gender != "Female" else 1
                                new_gender = st.selectbox("Gender", ["Male", "Female"], index=gender_idx)
                                
                                grade_opts = [f"Grade {i}" for i in range(1, 10)] + ["Graduated / Alumni"]
                                curr_grade = str(selected_learner.get("grade", "Grade 1"))
                                grade_idx = grade_opts.index(curr_grade) if curr_grade in grade_opts else 0
                                new_grade = st.selectbox("Grade", grade_opts, index=grade_idx)
                                
                                new_photo_file = st.file_uploader("Upload / Replace Learner Photo (Free size)", type=["png", "jpg", "jpeg"])
                                
                                if st.form_submit_button("💾 Save Learner Changes", type="primary"):
                                    if not new_adm_no.strip() or not new_name.strip():
                                        st.warning("Admission Number and Full Name cannot be empty.")
                                    else:
                                        try:
                                            final_photo = encode_photo_upload(new_photo_file)
                                            if final_photo is None:
                                                final_photo = current_photo or ""
                                            
                                            old_adm = sel_adm
                                            updated_payload = {
                                                "adm_no": new_adm_no.strip(),
                                                "assessment_no": new_assess_no.strip(),
                                                "name": new_name.strip(),
                                                "gender": new_gender,
                                                "grade": new_grade,
                                                "photo": final_photo
                                            }
                                            
                                            if new_adm_no.strip() != old_adm:
                                                supabase.table("students").insert(updated_payload).execute()
                                                supabase.table("marks").update({"adm_no": new_adm_no.strip(), "grade": new_grade}).eq("adm_no", old_adm).execute()
                                                supabase.table("students").delete().eq("adm_no", old_adm).execute()
                                            else:
                                                supabase.table("students").upsert(updated_payload, on_conflict="adm_no").execute()
                                                supabase.table("marks").update({"grade": new_grade}).eq("adm_no", old_adm).execute()
                                                
                                            st.success(f"Updated details for {new_name.strip()}!")
                                            st.rerun()
                                        except Exception as e:
                                            st.error(f"Error saving learner updates: {e}")
            except Exception as e:
                st.error(f"Error loading learners: {e}")

        with subtab_transfer_grade:
            st.markdown("### 🔄 Transfer Whole Grade to Another Class")
            st.caption("Select a current grade, choose which target grade/class to transfer all learners into, and click **Transfer Whole Class**.")
            try:
                all_grades_list = [f"Grade {i}" for i in range(1, 10)]
                target_grade_options = [f"Grade {i}" for i in range(1, 10)] + ["Graduated / Alumni"]

                source_grade = st.selectbox("1. Select Current Grade", all_grades_list, index=6, key="transfer_source_grade")
                src_num = source_grade.replace("Grade", "").strip()
                default_next_grade = f"Grade {int(src_num) + 1}" if int(src_num) < 9 else "Graduated / Alumni"
                default_dest_idx = target_grade_options.index(default_next_grade) if default_next_grade in target_grade_options else 0

                dest_grade = st.selectbox(
                    "2. Choose Target Class / Grade for Transfer",
                    target_grade_options,
                    index=default_dest_idx,
                    key="transfer_dest_grade"
                )

                st_res = supabase.table("students").select("adm_no, name, grade").execute()
                all_rows = st_res.data if st_res.data else []
                matching_learners = [
                    s for s in all_rows
                    if str(s.get("grade", "")).strip().lower() in [source_grade.lower(), src_num, f"grade {src_num}"]
                ]
                matching_learners = sorted(matching_learners, key=lambda x: str(x.get("adm_no", "")))

                st.info(f"**{len(matching_learners)}** learner(s) currently in **{source_grade}**.")
                if matching_learners:
                    with st.expander(f"Preview {len(matching_learners)} learner(s) in {source_grade}", expanded=False):
                        st.dataframe(
                            pd.DataFrame([
                                {"Adm No": s.get("adm_no"), "Full Name": s.get("name"), "Current Grade": s.get("grade")}
                                for s in matching_learners
                            ]),
                            use_container_width=True,
                            hide_index=True
                        )

                if st.button("🚀 Transfer Whole Class", type="primary", disabled=(len(matching_learners) == 0)):
                    if dest_grade == source_grade:
                        st.warning("Source grade and target grade are the same. Please choose a different target class.")
                    else:
                        try:
                            adm_ids = [s["adm_no"] for s in matching_learners if s.get("adm_no")]
                            batch_size = 50
                            for i in range(0, len(adm_ids), batch_size):
                                batch_adms = adm_ids[i:i + batch_size]
                                supabase.table("students").update({"grade": dest_grade}).in_("adm_no", batch_adms).execute()
                                supabase.table("marks").update({"grade": dest_grade}).in_("adm_no", batch_adms).execute()

                            st.success(f"Successfully transferred {len(adm_ids)} learner(s) from **{source_grade}** to **{dest_grade}**!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error transferring class: {e}")
            except Exception as e:
                st.error(f"Error loading grade transfer data: {e}")

# --- PAGE 3: MARKS ENTRY ---
elif page == "Marks Entry":
    st.header("Subject-Specific Marks Entry Portal (2027)")
    
    user_key = st.session_state.username
    teacher_data = TEACHER_ASSIGNMENTS.get(user_key)
    
    if is_admin_role or not teacher_data:
        allowed_grades = [f"Grade {i}" for i in range(1, 10)]
        st.info("Log-in Mode: Administrator Mode (Full Access)")
    else:
        teacher_grade_map = {item["grade"]: item["subjects"] for item in teacher_data["assignments"]}
        allowed_grades = list(teacher_grade_map.keys())

    if not allowed_grades:
        st.warning("No grades currently assigned to your profile.")
        st.stop()

    col_g, col_s = st.columns(2)
    with col_g:
        target_grade = st.selectbox("1. Select Grade", allowed_grades)
    
    grade_learning_areas = get_learning_areas_for_grade(target_grade)
    assigned_subs_for_grade = teacher_grade_map.get(target_grade, grade_learning_areas) if (not is_admin_role and teacher_data) else grade_learning_areas
    
    with col_s:
        target_subject = st.selectbox("2. Select Learning Area", assigned_subs_for_grade)

    st.markdown("---")
    st.subheader(f"Marking Sheet: {target_grade} — {target_subject}")
    
    grade_num = target_grade.replace("Grade", "").strip()
    try:
        students_res = supabase.table("students").select("adm_no, name, grade").execute()
        all_students = students_res.data if students_res.data else []
        students = [s for s in all_students if str(s.get("grade", "")).strip().lower() in [target_grade.lower(), grade_num, f"grade {grade_num}"]]
        students = sorted(students, key=lambda x: str(x.get("adm_no", "")))
    except Exception as e:
        students = []
        st.error(f"Error fetching students: {e}")

    if not students:
        st.warning(f"No students found under '{target_grade}'.")
    else:
        col_key = get_db_col_name(target_subject)
        existing_marks_map = {}
        existing_full_rows = {}
        try:
            m_res = supabase.table("marks").select("*").eq("grade", target_grade).execute()
            if m_res.data:
                for row in m_res.data:
                    adm = row["adm_no"]
                    existing_full_rows[adm] = row
                    val = row.get(col_key)
                    if val is not None and not pd.isna(val):
                        existing_marks_map[adm] = float(val)
        except Exception:
            pass

        unrecorded_students = [s for s in students if s["adm_no"] not in existing_marks_map]
        recorded_students = [s for s in students if s["adm_no"] in existing_marks_map]

        tab_manual_marks, tab_voice_marks, tab_excel_marks = st.tabs([
            "Manual Sheet Input",
            "🎤 Voice Entry",
            "Upload Excel Marks"
        ])

        with tab_manual_marks:
            if unrecorded_students:
                with st.form(key=f"unrecorded_form_{target_grade}_{col_key}"):
                    editor_rows = [{"Adm No": s["adm_no"], "Student Name": s["name"], "Score (%)": None, "Save & Submit": False} for s in unrecorded_students]
                    edited_df = st.data_editor(
                        pd.DataFrame(editor_rows),
                        column_config={
                            "Adm No": st.column_config.TextColumn("Adm No", disabled=True),
                            "Student Name": st.column_config.TextColumn("Student Name", disabled=True),
                            "Score (%)": st.column_config.NumberColumn("Score (%)", min_value=0.0, max_value=100.0, step=1.0, format="%.0f"),
                            "Save & Submit": st.column_config.CheckboxColumn("Save & Submit", default=False)
                        },
                        use_container_width=True, hide_index=True
                    )
                    if st.form_submit_button("💾 Save and Submit Marks", type="primary"):
                        records_to_upsert = []
                        grade_learning_list = get_learning_areas_for_grade(target_grade)
                        for _, row in edited_df.iterrows():
                            adm = str(row["Adm No"])
                            raw_score = row["Score (%)"]
                            if row["Save & Submit"] and raw_score is not None and not pd.isna(raw_score):
                                existing = existing_full_rows.get(adm, {})
                                rec = dict(existing) if existing else {"adm_no": adm, "grade": target_grade}
                                rec[col_key] = float(raw_score)
                                
                                tot_marks = 0.0
                                tot_pts = 0
                                for sub in grade_learning_list:
                                    s_key = get_db_col_name(sub)
                                    val = rec.get(s_key)
                                    if val is not None and not pd.isna(val) and float(val) >= 0:
                                        s_val = float(val)
                                        tot_marks += s_val
                                        _, _, pts = get_subject_performance(s_val, target_grade)
                                        if pts: tot_pts += pts
                                rec["total_marks"] = tot_marks
                                rec["total_points"] = tot_pts
                                records_to_upsert.append(rec)
                        if records_to_upsert:
                            supabase.table("marks").upsert(records_to_upsert, on_conflict="adm_no").execute()
                            st.success("Successfully saved marks!")
                            st.rerun()

            if recorded_students:
                st.markdown("### ✅ Recorded Students Table")
                recorded_rows = [{"Adm No": s["adm_no"], "Student Name": s["name"], "Score (%)": float(existing_marks_map.get(s["adm_no"])), "Edit & Save": False} for s in recorded_students]
                with st.form(key=f"recorded_edit_form_{target_grade}_{col_key}"):
                    edited_recorded_df = st.data_editor(
                        pd.DataFrame(recorded_rows),
                        column_config={
                            "Adm No": st.column_config.TextColumn("Adm No", disabled=True),
                            "Student Name": st.column_config.TextColumn("Student Name", disabled=True),
                            "Score (%)": st.column_config.NumberColumn("Score (%)", min_value=0.0, max_value=100.0, step=1.0, format="%.0f"),
                            "Edit & Save": st.column_config.CheckboxColumn("Edit & Save", default=False)
                        },
                        use_container_width=True, hide_index=True
                    )
                    if st.form_submit_button("💾 Save Edits", type="primary"):
                        records_to_update = []
                        grade_learning_list = get_learning_areas_for_grade(target_grade)
                        for _, row in edited_recorded_df.iterrows():
                            if row["Edit & Save"]:
                                adm = str(row["Adm No"])
                                existing = existing_full_rows.get(adm, {})
                                rec = dict(existing) if existing else {"adm_no": adm, "grade": target_grade}
                                rec[col_key] = float(row["Score (%)"])
                                tot_marks, tot_pts = 0.0, 0
                                for sub in grade_learning_list:
                                    s_key = get_db_col_name(sub)
                                    val = rec.get(s_key)
                                    if val is not None and not pd.isna(val) and float(val) >= 0:
                                        s_val = float(val)
                                        tot_marks += s_val
                                        _, _, pts = get_subject_performance(s_val, target_grade)
                                        if pts: tot_pts += pts
                                rec["total_marks"] = tot_marks
                                rec["total_points"] = tot_pts
                                records_to_update.append(rec)
                        if records_to_update:
                            supabase.table("marks").upsert(records_to_update, on_conflict="adm_no").execute()
                            st.success("Successfully updated marks!")
                            st.rerun()

        with tab_voice_marks:
            st.markdown(f"### 🎤 Voice-Assisted Marks Entry ({target_grade} — {target_subject})")
            st.caption(
                "Click **Start Listening**, speak the learner's **full name** and **marks (0–100)** (e.g., *\"Otieno Ochieng 78\"*), "
                "then click **Copy Transcript** and paste below."
            )

            if "pending_voice_entry" not in st.session_state:
                st.session_state.pending_voice_entry = None
            if "tts_announcement" not in st.session_state:
                st.session_state.tts_announcement = ""

            tts_toggle = st.checkbox("🔊 Read back saved marks aloud (Text-to-Speech)", value=True, key="voice_tts_enabled")
            require_confirm = st.checkbox("✅ Require confirmation before saving to database", value=False, key="voice_require_confirm")

            tts_script = ""
            if tts_toggle and st.session_state.tts_announcement:
                safe_msg = st.session_state.tts_announcement.replace("\\", "").replace("'", "").replace('"', "")
                tts_script = f"""
                <script>
                    (function() {{
                        if ('speechSynthesis' in window) {{
                            window.speechSynthesis.cancel();
                            const utter = new SpeechSynthesisUtterance("{safe_msg}");
                            utter.rate = 1.0;
                            utter.pitch = 1.0;
                            window.speechSynthesis.speak(utter);
                        }}
                    }})();
                </script>
                """
                st.session_state.tts_announcement = ""

            voice_widget_html = f"""
            <div style="background:#0F172A; border:1px solid #334155; border-radius:10px; padding:14px; color:#F8FAFC; font-family:Arial,sans-serif;">
                <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:center; margin-bottom:10px;">
                    <button id="micStartBtn" type="button" onclick="startDictation()"
                        style="background:#2563EB; color:white; border:none; padding:8px 14px; border-radius:6px; cursor:pointer; font-weight:bold;">
                        🎙️ Start Listening
                    </button>
                    <button id="micStopBtn" type="button" onclick="stopDictation()"
                        style="background:#475569; color:white; border:none; padding:8px 14px; border-radius:6px; cursor:pointer;">
                        ⏹️ Stop
                    </button>
                    <button id="copyTranscriptBtn" type="button" onclick="copyTranscript()"
                        style="background:#059669; color:white; border:none; padding:8px 14px; border-radius:6px; cursor:pointer; font-weight:bold;">
                        📋 Copy Transcript
                    </button>
                    <span id="micStatus" style="font-size:13px; color:#93C5FD;">Ready (Use Chrome or Edge)</span>
                </div>
                <input id="spokenOutputBox" type="text" placeholder="Spoken text will appear here, e.g. John Otieno 82"
                    style="width:100%; padding:9px 12px; border-radius:6px; border:1px solid #475569; background:#1E293B; color:#FFFFFF; font-size:14px; box-sizing:border-box;" />
            </div>
            <script>
                let recognition = null;
                let finalTranscript = "";

                function setStatus(msg, color="#93C5FD") {{
                    const el = document.getElementById("micStatus");
                    if (el) {{ el.textContent = msg; el.style.color = color; }}
                }}

                function startDictation() {{
                    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
                    if (!SpeechRecognition) {{
                        setStatus("SpeechRecognition not supported in this browser. Try Chrome or Edge.", "#F87171");
                        return;
                    }}
                    try {{
                        recognition = new SpeechRecognition();
                        recognition.lang = "en-KE";
                        recognition.continuous = false;
                        recognition.interimResults = true;

                        finalTranscript = "";
                        recognition.onstart = () => setStatus("Listening... speak Full Name then Marks", "#34D399");
                        recognition.onresult = (event) => {{
                            let interim = "";
                            for (let i = event.resultIndex; i < event.results.length; i++) {{
                                const txt = event.results[i][0].transcript;
                                if (event.results[i].isFinal) {{
                                    finalTranscript += txt + " ";
                                }} else {{
                                    interim += txt;
                                }}
                            }}
                            const box = document.getElementById("spokenOutputBox");
                            if (box) box.value = (finalTranscript + interim).trim();
                        }};
                        recognition.onerror = (e) => {{
                            setStatus("Mic error: " + (e.error || "check microphone permission"), "#F87171");
                        }};
                        recognition.onend = () => {{
                            const box = document.getElementById("spokenOutputBox");
                            if (box && box.value.trim()) {{
                                setStatus("Captured! Click 'Copy Transcript' then paste below.", "#34D399");
                            }} else {{
                                setStatus("Stopped. Click 'Start Listening' to try again.", "#CBD5E1");
                            }}
                        }};
                        recognition.start();
                    }} catch (err) {{
                        setStatus("Could not start microphone: " + err.message, "#F87171");
                    }}
                }}

                function stopDictation() {{
                    if (recognition) {{
                        try {{ recognition.stop(); }} catch (e) {{}}
                    }}
                    setStatus("Stopped.", "#CBD5E1");
                }}

                function copyTranscript() {{
                    const box = document.getElementById("spokenOutputBox");
                    if (!box || !box.value.trim()) {{
                        setStatus("Nothing to copy yet.", "#FBBF24");
                        return;
                    }}
                    box.select();
                    navigator.clipboard.writeText(box.value.trim()).then(() => {{
                        setStatus("Copied to clipboard! Paste into the Voice Command box below.", "#34D399");
                    }}).catch(() => {{
                        document.execCommand("copy");
                        setStatus("Copied! Paste into the Voice Command box below.", "#34D399");
                    }});
                }}
            </script>
            {tts_script}
            """
            st.components.v1.html(voice_widget_html, height=130)

            spoken_input = st.text_input(
                "Voice Command / Transcript (Full Name + Mark)",
                placeholder="e.g. Achieng Otieno 75",
                key=f"voice_cmd_input_{target_grade}_{col_key}"
            )

            col_v1, col_v2 = st.columns([1, 1])
            with col_v1:
                save_immediately = st.checkbox("Save immediately to database on Apply", value=True, key="voice_save_now")
            with col_v2:
                apply_voice_btn = st.button("⚡ Parse & Apply Voice Mark", type="primary", use_container_width=True)

            if apply_voice_btn:
                spoken_name, parsed_score, parse_err = parse_spoken_mark_command(spoken_input)
                if parse_err:
                    st.error(parse_err)
                else:
                    matched_st, conf_label, _ = match_student_by_spoken_name(spoken_name, students)
                    if matched_st is None:
                        st.warning(f"Spoken name **'{spoken_name}'** (Mark: **{parsed_score:.0f}%**) did not closely match a learner in {target_grade}.")
                    elif require_confirm:
                        st.session_state.pending_voice_entry = {
                            "adm_no": matched_st["adm_no"],
                            "student_name": matched_st["name"],
                            "score": float(parsed_score),
                            "confidence": conf_label,
                            "grade": target_grade,
                            "subject": target_subject,
                            "col_key": col_key
                        }
                        st.rerun()
                    else:
                        if save_immediately:
                            try:
                                upsert_single_subject_mark(
                                    matched_st["adm_no"],
                                    target_grade,
                                    col_key,
                                    parsed_score,
                                    existing_full_rows
                                )
                                st.session_state.tts_announcement = (
                                    f"Saved {parsed_score:.0f} percent for {matched_st['name']} in {target_subject}"
                                )
                                st.success(
                                    f"Saved **{parsed_score:.0f}%** for **{matched_st['name']}** "
                                    f"(Adm: {matched_st['adm_no']}) in **{target_subject}** [{conf_label}]!"
                                )
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error saving voice mark: {e}")
                        else:
                            st.session_state.voice_queue.append({
                                "adm_no": matched_st["adm_no"],
                                "student_name": matched_st["name"],
                                "spoken": spoken_input,
                                "score": float(parsed_score),
                                "confidence": conf_label
                            })
                            st.session_state.tts_announcement = f"Queued {parsed_score:.0f} percent for {matched_st['name']}"
                            st.success(f"Queued **{matched_st['name']}** — **{parsed_score:.0f}%** [{conf_label}].")
                            st.rerun()

            if st.session_state.pending_voice_entry:
                pend = st.session_state.pending_voice_entry
                st.info(
                    f"**Confirm Entry:** Learner **{pend['student_name']}** (Adm: {pend['adm_no']}) → "
                    f"**{pend['score']:.0f}%** in **{pend['subject']}** ({pend['grade']}) — Match: *{pend['confidence']}*"
                )
                c_ok, c_cancel = st.columns(2)
                with c_ok:
                    if st.button("✅ Confirm & Save Mark", type="primary", use_container_width=True):
                        try:
                            upsert_single_subject_mark(
                                pend["adm_no"],
                                pend["grade"],
                                pend["col_key"],
                                pend["score"],
                                existing_full_rows
                            )
                            st.session_state.tts_announcement = (
                                f"Saved {pend['score']:.0f} percent for {pend['student_name']} in {pend['subject']}"
                            )
                            st.session_state.pending_voice_entry = None
                            st.success(f"Confirmed and saved **{pend['score']:.0f}%** for **{pend['student_name']}**!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error confirming mark: {e}")
                with c_cancel:
                    if st.button("❌ Cancel", use_container_width=True):
                        st.session_state.pending_voice_entry = None
                        st.rerun()

            with st.expander("🎯 Manual Learner Override (If Voice Name Needs Correction)", expanded=False):
                ov_col1, ov_col2, ov_col3 = st.columns([2, 1, 1])
                with ov_col1:
                    override_student = st.selectbox(
                        "Select Learner",
                        students,
                        format_func=lambda s: f"{s['adm_no']} — {s['name']}",
                        key=f"voice_override_st_{target_grade}_{col_key}"
                    )
                with ov_col2:
                    override_score = st.number_input(
                        "Score (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=50.0,
                        step=1.0,
                        key=f"voice_override_score_{target_grade}_{col_key}"
                    )
                with ov_col3:
                    st.write("")
                    st.write("")
                    if st.button("💾 Save Override", key=f"voice_override_btn_{target_grade}_{col_key}"):
                        try:
                            upsert_single_subject_mark(
                                override_student["adm_no"],
                                target_grade,
                                col_key,
                                override_score,
                                existing_full_rows
                            )
                            st.session_state.tts_announcement = (
                                f"Saved {override_score:.0f} percent for {override_student['name']} in {target_subject}"
                            )
                            st.success(f"Saved {override_score:.0f}% for {override_student['name']}!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error saving override mark: {e}")

            if st.session_state.voice_queue:
                st.markdown("#### 📋 Queued Voice Entries")
                st.dataframe(pd.DataFrame(st.session_state.voice_queue), use_container_width=True, hide_index=True)
                q_col1, q_col2 = st.columns(2)
                with q_col1:
                    if st.button("💾 Commit All Queued Voice Marks", type="primary"):
                        try:
                            for q_item in st.session_state.voice_queue:
                                upsert_single_subject_mark(
                                    q_item["adm_no"],
                                    target_grade,
                                    col_key,
                                    q_item["score"],
                                    existing_full_rows
                                )
                            count_saved = len(st.session_state.voice_queue)
                            st.session_state.voice_queue = []
                            st.session_state.tts_announcement = f"Saved {count_saved} queued marks for {target_subject}"
                            st.success(f"Committed {count_saved} voice mark(s)!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error committing voice queue: {e}")
                with q_col2:
                    if st.button("🗑️ Clear Queue"):
                        st.session_state.voice_queue = []
                        st.rerun()

        with tab_excel_marks:
            st.markdown("Upload an Excel spreadsheet containing **Adm No** (or **Name**) and a score column.")
            excel_marks_file = st.file_uploader("Upload Marks Excel (.xlsx)", type=["xlsx", "xls"], key="excel_marks_uploader")
            if excel_marks_file and st.button("Import Excel Marks", type="primary"):
                try:
                    mdf = pd.read_excel(excel_marks_file)
                    mdf.columns = [str(c).strip().lower() for c in mdf.columns]
                    adm_col = next((c for c in mdf.columns if "adm" in c), None)
                    score_col = next((c for c in mdf.columns if any(k in c for k in ["score", "mark", "pct", "%"])), None)
                    if not adm_col or not score_col:
                        st.error("Excel must include an Admission No column and a Score/Marks column.")
                    else:
                        grade_learning_list = get_learning_areas_for_grade(target_grade)
                        records_batch = []
                        for _, r_row in mdf.iterrows():
                            adm_v = str(r_row[adm_col]).strip() if pd.notna(r_row[adm_col]) else ""
                            sc_v = r_row[score_col]
                            if adm_v and pd.notna(sc_v):
                                existing = existing_full_rows.get(adm_v, {})
                                rec = dict(existing) if existing else {"adm_no": adm_v, "grade": target_grade}
                                rec[col_key] = float(sc_v)
                                tot_m, tot_p = 0.0, 0
                                for sub in grade_learning_list:
                                    s_key = get_db_col_name(sub)
                                    val = rec.get(s_key)
                                    if val is not None and not pd.isna(val) and float(val) >= 0:
                                        s_val = float(val)
                                        tot_m += s_val
                                        _, _, pts = get_subject_performance(s_val, target_grade)
                                        if pts:
                                            tot_p += pts
                                rec["total_marks"] = tot_m
                                rec["total_points"] = tot_p
                                records_batch.append(rec)
                        if records_batch:
                            supabase.table("marks").upsert(records_batch, on_conflict="adm_no").execute()
                            st.success(f"Imported marks for {len(records_batch)} learner(s)!")
                            st.rerun()
                except Exception as e:
                    st.error(f"Error importing Excel marks: {e}")

# --- PAGE 4: RESULTS ANALYSIS & REPORT FORMS HUB ---
elif page == "Results Analysis":
    st.header("Results Analysis Hub & Report Forms (2027)")
    analysis_grade = st.selectbox("Select Grade for Analysis", [f"Grade {i}" for i in range(1, 10)], key="analysis_grade_select")
    current_grade_learning_areas = get_learning_areas_for_grade(analysis_grade)
    
    tab_overview, tab_ranking, tab_top_subjects, tab_reports = st.tabs([
        "Tab 1: General Performance Overview",
        "Tab 2: Whole Class Ranking",
        "Tab 3: Best Three per Learning Area",
        "Tab 4: Assessment Report Forms Hub"
    ])
    
    grade_num = analysis_grade.replace("Grade", "").strip()
    try:
        m_res = supabase.table("marks").select("*").execute()
        all_marks = m_res.data if m_res.data else []
        marks_data = [m for m in all_marks if str(m.get("grade", "")).strip().lower() in [analysis_grade.lower(), grade_num, f"grade {grade_num}"]]
        
        s_res = supabase.table("students").select("*").execute()
        students_dict = {str(s.get("adm_no", "")).strip(): s for s in s_res.data} if s_res.data else {}
    except Exception:
        marks_data, students_dict = [], {}

    active_ranked_students = []
    for m in marks_data:
        adm_str = str(m.get("adm_no", "")).strip()
        student_info = students_dict.get(adm_str, {})
        s_name = student_info.get("name", f"Student {adm_str}")
        
        total_m, total_p, valid_cnt = 0.0, 0, 0
        for sub in current_grade_learning_areas:
            k = get_db_col_name(sub)
            val = m.get(k)
            if val is not None and not pd.isna(val) and float(val) >= 0.0:
                s_val = float(val)
                total_m += s_val
                _, _, pts = get_subject_performance(s_val, analysis_grade)
                if pts: total_p += pts
                valid_cnt += 1
        
        if valid_cnt > 0:
            mean_pts = round(total_p / len(current_grade_learning_areas), 1)
            active_ranked_students.append({
                "adm_no": adm_str,
                "assessment_no": student_info.get("assessment_no", ""),
                "name": s_name,
                "gender": student_info.get("gender", ""),
                "photo": student_info.get("photo", ""),
                "total_marks": total_m,
                "total_points": total_p,
                "mean_points": mean_pts,
                "marks_row": m
            })

    active_ranked_students = sorted(active_ranked_students, key=lambda x: (x["total_points"], x["total_marks"]), reverse=True)
    for idx, item in enumerate(active_ranked_students):
        item["rank"] = idx + 1

    # --- TAB 1: GENERAL PERFORMANCE OVERVIEW + LEARNING AREA RANKING ---
    with tab_overview:
        if active_ranked_students:
            st.markdown("### 🏆 Top Ten Students")
            top_10 = [{
                "Rank": i["rank"], "Adm No": i["adm_no"], "Student Name": i["name"],
                "Total Marks": i["total_marks"], "Total Points": i["total_points"],
                "Mean Points": i["mean_points"], "Grade": calculate_total_grade(i["total_points"], analysis_grade)
            } for i in active_ranked_students[:10]]
            st.dataframe(pd.DataFrame(top_10), use_container_width=True, hide_index=True)

            st.markdown("---")
            st.markdown("### 📊 Learning Area Ranking (By Mean Score)")
            area_stats = []
            for sub in current_grade_learning_areas:
                col_k = get_db_col_name(sub)
                scores = [
                    float(item["marks_row"].get(col_k))
                    for item in active_ranked_students
                    if item["marks_row"].get(col_k) is not None
                    and not pd.isna(item["marks_row"].get(col_k))
                    and float(item["marks_row"].get(col_k)) >= 0.0
                ]
                if scores:
                    mean_s = sum(scores) / len(scores)
                    mean_p = sum(get_subject_performance(s, analysis_grade)[2] or 0 for s in scores) / len(scores)
                else:
                    mean_s, mean_p = 0.0, 0.0
                area_stats.append({
                    "Learning Area": sub,
                    "Entries": len(scores),
                    "Mean Score (%)": round(mean_s, 2),
                    "Mean Points": round(mean_p, 2)
                })
            area_stats.sort(key=lambda x: (x["Mean Score (%)"], x["Mean Points"]), reverse=True)
            for idx_a, a_row in enumerate(area_stats, 1):
                a_row["Area Rank"] = idx_a
            area_cols = ["Area Rank", "Learning Area", "Entries", "Mean Score (%)", "Mean Points"]
            st.dataframe(pd.DataFrame(area_stats)[area_cols], use_container_width=True, hide_index=True)
        else:
            st.info(f"No active student records with submitted marks found in {analysis_grade}.")

    # --- TAB 2: WHOLE CLASS RANKING ---
    with tab_ranking:
        if active_ranked_students:
            rows = [{
                "Rank": i["rank"], "Adm No": i["adm_no"], "Student Name": i["name"],
                "Total Marks": i["total_marks"], "Total Points": i["total_points"],
                "Mean Points": i["mean_points"], "Grade": calculate_total_grade(i["total_points"], analysis_grade)
            } for i in active_ranked_students]
            df_res = pd.DataFrame(rows)
            st.dataframe(df_res, use_container_width=True, hide_index=True)
            st.download_button("📥 Download Roll (.csv)", df_res.to_csv(index=False).encode('utf-8'), f"{analysis_grade}_Roll.csv", "text/csv")

    # --- TAB 3: BEST THREE PER LEARNING AREA + SINGLE EXCEL EXPORT ---
    with tab_top_subjects:
        st.markdown(f"### 🥇 Best Three Students Per Learning Area — {analysis_grade}")
        all_best_rows = []
        excel_buf = io.BytesIO()
        
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            for sub in current_grade_learning_areas:
                col_k = get_db_col_name(sub)
                sub_studs = []
                for item in active_ranked_students:
                    val = item["marks_row"].get(col_k)
                    if val is not None and not pd.isna(val) and float(val) >= 0.0:
                        code, _, pts = get_subject_performance(float(val), analysis_grade)
                        sub_studs.append({
                            "Adm No": item["adm_no"],
                            "Student Name": item["name"],
                            "Score (%)": float(val),
                            "Perf. Level": code,
                            "Points": pts
                        })
                sub_studs = sorted(sub_studs, key=lambda x: x["Score (%)"], reverse=True)[:3]
                
                for pos_i, s_entry in enumerate(sub_studs, 1):
                    all_best_rows.append({
                        "Learning Area": sub,
                        "Position": f"Position {pos_i}",
                        "Adm No": s_entry["Adm No"],
                        "Student Name": s_entry["Student Name"],
                        "Score (%)": s_entry["Score (%)"],
                        "Perf. Level": s_entry["Perf. Level"],
                        "Points": s_entry["Points"]
                    })

                sheet_name = sub[:31].replace("/", "-").replace("\\", "-")
                df_sub_top = pd.DataFrame(sub_studs) if sub_studs else pd.DataFrame(columns=["Adm No", "Student Name", "Score (%)", "Perf. Level", "Points"])
                df_sub_top.to_excel(writer, sheet_name=sheet_name, index=False)

            df_combined_best = pd.DataFrame(all_best_rows) if all_best_rows else pd.DataFrame(columns=["Learning Area", "Position", "Adm No", "Student Name", "Score (%)", "Perf. Level", "Points"])
            df_combined_best.to_excel(writer, sheet_name="All_Best_Three", index=False)

        excel_buf.seek(0)
        st.download_button(
            label="📊 Download Best Per Learning Area (Single Excel .xlsx)",
            data=excel_buf,
            file_name=f"{analysis_grade.replace(' ', '_')}_Best_Per_Learning_Area.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

        for sub in current_grade_learning_areas:
            sub_rows = [r for r in all_best_rows if r["Learning Area"] == sub]
            with st.expander(f"📚 {sub}", expanded=True):
                if sub_rows:
                    display_rows = [{"Position": r["Position"], "Adm No": r["Adm No"], "Student Name": r["Student Name"], "Score (%)": r["Score (%)"], "Perf. Level": r["Perf. Level"], "Points": r["Points"]} for r in sub_rows]
                    st.dataframe(pd.DataFrame(display_rows), use_container_width=True, hide_index=True)
                else:
                    st.caption("No scores recorded.")

    # --- TAB 4: ASSESSMENT REPORT FORMS HUB ---
    with tab_reports:
        st.markdown("### Assessment Report Form Generator (2027)")
        col_s1, col_s2 = st.columns(2)
        with col_s1:
            term_val = st.selectbox("Term", ["Term 1", "Term 2", "Term 3"], key="rep_term")
            opening_date = st.text_input("Opening Date", "11/01/2027", key="rep_open")
        with col_s2:
            closing_date = st.text_input("Closing Date", "02/04/2027", key="rep_close")
            stamp_upload = st.file_uploader("Upload Stamp Image (stamp.png)", type=["png", "jpg", "jpeg"], key="rep_stamp")

        st.markdown("---")
        if not active_ranked_students:
            st.info(f"No students with active exam scores found in {analysis_grade}.")
        else:
            g_lower = analysis_grade.strip().lower()
            is_junior_rep = any(g in g_lower for g in ["grade 7", "grade 8", "grade 9"])
            template_filename = (
                "report3.docx" if any(g in g_lower for g in ["grade 1", "grade 2", "grade 3"])
                else ("report2.docx" if any(g in g_lower for g in ["grade 4", "grade 5", "grade 6"]) else "report1.docx")
            )
            class_teacher_name = get_class_teacher(analysis_grade)

            def _get_stamp_stream():
                if stamp_upload is not None:
                    return io.BytesIO(stamp_upload.getvalue())
                if os.path.exists("stamp.png"):
                    with open("stamp.png", "rb") as f:
                        return io.BytesIO(f.read())
                return None

            def _format_top_banner_text(raw_text):
                term_num = term_val.replace("Term", "").strip()
                updated = raw_text
                updated = updated.replace("[ ____ ]", term_num).replace("[ ___ ]", analysis_grade.upper())
                if "[ ____ ]" in updated or "[ ___ ]" in updated:
                    updated = f"END TERM {term_num}  {analysis_grade.upper()}  2027 — LEARNER ASSESSMENT REPORT"
                return updated

            def _set_cell_text(cell_or_para, text_val, font_size=8.5, bold=False, align=None):
                p = cell_or_para.paragraphs[0] if hasattr(cell_or_para, "paragraphs") else cell_or_para
                if align is not None:
                    p.alignment = align
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                for run in p.runs:
                    run.text = ""
                run = p.runs[0] if p.runs else p.add_run()
                run.text = str(text_val)
                run.font.size = Pt(font_size)
                run.bold = bold

            def _apply_remark_block(target, remark_prefix, comment_text, signer_name, include_stamp=False, font_size=8.2):
                ct_disp = signer_name or "_______________________"
                if include_stamp:
                    line_txt = f"Name: {ct_disp}      Date: {closing_date}      Signature & Stamp:"
                else:
                    line_txt = f"Name: {ct_disp}      Date: {closing_date}      Signature: _______________________"

                full_str = f"{remark_prefix}: {comment_text}\n{line_txt}"
                if hasattr(target, "paragraphs"):
                    _set_cell_text(target, full_str, font_size=font_size)
                    if include_stamp:
                        stamp_io = _get_stamp_stream()
                        if stamp_io is not None:
                            try:
                                target.paragraphs[0].add_run("  ")
                                target.paragraphs[0].add_run().add_picture(stamp_io, width=Inches(0.65))
                            except Exception:
                                pass
                else:
                    target.text = full_str
                    if include_stamp:
                        stamp_io = _get_stamp_stream()
                        if stamp_io is not None:
                            try:
                                target.add_run("  ")
                                target.add_run().add_picture(stamp_io, width=Inches(0.65))
                            except Exception:
                                pass

            def build_report_data(student_obj):
                adm_str = student_obj["adm_no"]
                assess_str = student_obj.get("assessment_no", "")
                student_name = student_obj["name"]
                gender_str = student_obj.get("gender", "")
                s_row = student_obj["marks_row"]
                student_rank = student_obj["rank"]
                total_marks = student_obj["total_marks"]
                total_points = student_obj["total_points"]
                mean_points = student_obj["mean_points"]

                learning_list = get_learning_areas_for_grade(analysis_grade)
                top_sub, low_sub = learning_list[0], learning_list[0]
                best_s, worst_s = -1.0, 101.0

                subject_details = []
                for idx_s, sub in enumerate(learning_list, 1):
                    col_key = get_db_col_name(sub)
                    val = s_row.get(col_key)
                    assigned_teacher = get_subject_teacher(analysis_grade, sub)
                    display_sub_name = "Creative Arts and Sports" if sub == "CREATIVE ARTS SPORTS" else sub.title()

                    if val is not None and not pd.isna(val) and float(val) >= 0.0:
                        s_num = float(val)
                        if s_num > best_s:
                            best_s = s_num
                            top_sub = display_sub_name
                        if s_num < worst_s:
                            worst_s = s_num
                            low_sub = display_sub_name
                        code, _, pts = get_subject_performance(s_num, analysis_grade)

                        sub_scores_list = sorted([
                            (st_item["adm_no"], float(st_item["marks_row"].get(col_key)))
                            for st_item in active_ranked_students
                            if st_item["marks_row"].get(col_key) is not None
                            and not pd.isna(st_item["marks_row"].get(col_key))
                            and float(st_item["marks_row"].get(col_key)) >= 0.0
                        ], key=lambda x: x[1], reverse=True)
                        sub_rank = next((i + 1 for i, (a, _) in enumerate(sub_scores_list) if a == adm_str), 1)
                        pos_str = f"{sub_rank}/{len(sub_scores_list)}"
                        subject_details.append({
                            "no": str(idx_s),
                            "name": display_sub_name,
                            "marks": f"{s_num:.0f}",
                            "level": code,
                            "points": str(pts),
                            "position": pos_str,
                            "teacher": assigned_teacher
                        })
                    else:
                        subject_details.append({
                            "no": str(idx_s),
                            "name": display_sub_name,
                            "marks": "-",
                            "level": "-",
                            "points": "-",
                            "position": "-",
                            "teacher": assigned_teacher
                        })

                overall_g = calculate_total_grade(total_points, analysis_grade)
                teacher_comment = generate_teacher_comment(total_points, top_sub, low_sub, analysis_grade)
                hoi_comment = generate_hoi_comment(total_points, analysis_grade)
                dos_comment = generate_dos_comment(total_points, analysis_grade) if is_junior_rep else ""

                return {
                    "adm_str": adm_str,
                    "assess_str": assess_str,
                    "student_name": student_name,
                    "gender_str": gender_str,
                    "student_rank": student_rank,
                    "total_marks": total_marks,
                    "total_points": total_points,
                    "mean_points": mean_points,
                    "overall_g": overall_g,
                    "subject_details": subject_details,
                    "teacher_comment": teacher_comment,
                    "hoi_comment": hoi_comment,
                    "dos_comment": dos_comment,
                    "class_teacher": class_teacher_name,
                    "dos_name": DOS_NAME,
                    "hoi_name": HOI_NAME
                }

            def generate_student_docx_object(student_obj):
                d = build_report_data(student_obj)
                total_in_grade = len(active_ranked_students)

                if os.path.exists(template_filename):
                    doc = Document(template_filename)
                    subj_lookup = {_normalize_subject_key(sd["name"]): sd for sd in d["subject_details"]}

                    for p in doc.paragraphs:
                        txt = p.text
                        if "END TERM" in txt and "GRADE" in txt:
                            _set_cell_text(
                                p,
                                _format_top_banner_text(txt),
                                font_size=9.5,
                                bold=True,
                                align=WD_ALIGN_PARAGRAPH.CENTER
                            )
                        elif "Class Teacher's Remark:" in txt:
                            _apply_remark_block(p, "Class Teacher's Remark", d["teacher_comment"], d["class_teacher"], include_stamp=False)
                        elif "Director of Studies' Remark:" in txt:
                            _apply_remark_block(p, "Director of Studies' Remark", d["dos_comment"], d["dos_name"], include_stamp=False)
                        elif "Head of Institution's Remark:" in txt:
                            _apply_remark_block(p, "Head of Institution's Remark", d["hoi_comment"], d["hoi_name"], include_stamp=True)

                    for tbl in doc.tables:
                        headers_norm = [c.text.strip().lower() for c in tbl.rows[0].cells] if tbl.rows else []

                        if "subject / learning area" in headers_norm or ("marks (%)" in headers_norm and "teacher" in headers_norm):
                            existing_rows = list(tbl.rows)[1:]
                            if existing_rows:
                                for r_existing in existing_rows:
                                    r_cells = r_existing.cells
                                    if len(r_cells) >= 7:
                                        subj_cell_txt = r_cells[1].text.strip()
                                        subj_cell_norm = _normalize_subject_key(subj_cell_txt)
                                        if "totals" in subj_cell_txt.lower():
                                            tot_vals = [
                                                "—",
                                                f"TOTALS ({len(d['subject_details'])} Learning Areas)",
                                                f"{d['total_marks']:.0f}",
                                                "—",
                                                str(d["total_points"]),
                                                "—",
                                                f"Mean: {d['mean_points']}"
                                            ]
                                            for c_idx, t_val in enumerate(tot_vals):
                                                _set_cell_text(
                                                    r_cells[c_idx],
                                                    t_val,
                                                    font_size=8.2,
                                                    bold=True,
                                                    align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER
                                                )
                                        elif subj_cell_norm in subj_lookup:
                                            sd = subj_lookup[subj_cell_norm]
                                            row_vals = [sd["no"], r_cells[1].text.strip() or sd["name"], sd["marks"], sd["level"], sd["points"], sd["position"], sd["teacher"]]
                                            for c_idx, v_txt in enumerate(row_vals):
                                                _set_cell_text(
                                                    r_cells[c_idx],
                                                    v_txt,
                                                    font_size=8.2,
                                                    bold=(c_idx in (1, 6)),
                                                    align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER
                                                )
                            else:
                                for sd in d["subject_details"]:
                                    row_cells = tbl.add_row().cells
                                    vals = [sd["no"], sd["name"], sd["marks"], sd["level"], sd["points"], sd["position"], sd["teacher"]]
                                    for c_idx, val_txt in enumerate(vals):
                                        if c_idx < len(row_cells):
                                            _set_cell_text(
                                                row_cells[c_idx],
                                                val_txt,
                                                font_size=8.2,
                                                bold=(c_idx in (1, 6)),
                                                align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER
                                            )
                                tot_cells = tbl.add_row().cells
                                tot_vals = [
                                    "—",
                                    f"TOTALS ({len(d['subject_details'])} Learning Areas)",
                                    f"{d['total_marks']:.0f}",
                                    "—",
                                    str(d["total_points"]),
                                    "—",
                                    f"Mean: {d['mean_points']}"
                                ]
                                for c_idx, t_val in enumerate(tot_vals):
                                    if c_idx < len(tot_cells):
                                        _set_cell_text(
                                            tot_cells[c_idx],
                                            t_val,
                                            font_size=8.2,
                                            bold=True,
                                            align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER
                                        )
                        else:
                            for r_i, row in enumerate(tbl.rows):
                                for c_i, cell in enumerate(row.cells):
                                    c_txt = cell.text.strip()
                                    c_low = c_txt.lower()
                                    if "end term" in c_low and "grade" in c_low:
                                        _set_cell_text(cell, _format_top_banner_text(c_txt), font_size=9.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                    elif "assessment no." in c_low:
                                        _set_cell_text(cell, f"ASSESSMENT NO.\n{d['assess_str'] or '-'}  (ADM: {d['adm_str']})", font_size=8.5, bold=True)
                                    elif c_low.startswith("name:") and "signature" not in c_low:
                                        if c_i + 1 < len(row.cells) and not row.cells[c_i + 1].text.strip():
                                            _set_cell_text(row.cells[c_i + 1], d["student_name"], font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Name: {d['student_name']}", font_size=8.5, bold=True)
                                    elif "gender:" in c_low:
                                        if c_i + 1 < len(row.cells) and not row.cells[c_i + 1].text.strip():
                                            _set_cell_text(row.cells[c_i + 1], d["gender_str"], font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Gender: {d['gender_str']}", font_size=8.5, bold=True)
                                    elif c_low.startswith("stream:"):
                                        if c_i + 1 < len(row.cells) and not row.cells[c_i + 1].text.strip():
                                            _set_cell_text(row.cells[c_i + 1], analysis_grade, font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Grade: {analysis_grade}", font_size=8.5, bold=True)
                                    elif "overall rank:" in c_low:
                                        if c_i + 1 < len(row.cells) and "______" in row.cells[c_i + 1].text:
                                            _set_cell_text(row.cells[c_i + 1], f"{d['student_rank']} / {total_in_grade}", font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Overall Rank: {d['student_rank']} / {total_in_grade}", font_size=8.5, bold=True)
                                    elif "term / year:" in c_low:
                                        if c_i + 1 < len(row.cells) and "2027" in row.cells[c_i + 1].text:
                                            _set_cell_text(row.cells[c_i + 1], f"{term_val}, 2027", font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Term / Year: {term_val}, 2027", font_size=8.5, bold=True)
                                    elif "stream rank:" in c_low:
                                        if c_i + 1 < len(row.cells) and "______" in row.cells[c_i + 1].text:
                                            _set_cell_text(row.cells[c_i + 1], f"{d['student_rank']} / {total_in_grade}", font_size=8.5, bold=True)
                                        else:
                                            _set_cell_text(cell, f"Grade Rank: {d['student_rank']} / {total_in_grade}", font_size=8.5, bold=True)
                                    elif "total marks" in c_low and r_i + 1 < len(tbl.rows):
                                        next_cells = tbl.rows[r_i + 1].cells
                                        if len(next_cells) >= 4:
                                            _set_cell_text(next_cells[0], f"{d['total_marks']:.0f}", font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                            _set_cell_text(next_cells[1], str(d["total_points"]), font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                            _set_cell_text(next_cells[2], str(d["mean_points"]), font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                            _set_cell_text(next_cells[3], d["overall_g"], font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                    elif "term closes" in c_low and r_i + 1 < len(tbl.rows):
                                        next_cells = tbl.rows[r_i + 1].cells
                                        if len(next_cells) >= 2:
                                            _set_cell_text(next_cells[0], closing_date, font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                            _set_cell_text(next_cells[1], opening_date, font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                                    elif "class teacher's remark" in c_low:
                                        _apply_remark_block(cell, "Class Teacher's Remark", d["teacher_comment"], d["class_teacher"], include_stamp=False)
                                    elif "director of studies' remark" in c_low:
                                        _apply_remark_block(cell, "Director of Studies' Remark", d["dos_comment"], d["dos_name"], include_stamp=False)
                                    elif "head of institution's remark" in c_low:
                                        _apply_remark_block(cell, "Head of Institution's Remark", d["hoi_comment"], d["hoi_name"], include_stamp=True)
                                    elif "learnerphoto" in c_low.replace(" ", ""):
                                        photo_str = student_obj.get("photo", "")
                                        if photo_str and "," in photo_str:
                                            try:
                                                img_bytes = io.BytesIO(base64.b64decode(photo_str.split(",", 1)[1]))
                                                p_ph = cell.paragraphs[0]
                                                p_ph.text = ""
                                                p_ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                                                p_ph.add_run().add_picture(img_bytes, width=Inches(0.8))
                                            except Exception:
                                                pass

                    return doc

                doc = Document()
                for section in doc.sections:
                    section.top_margin = Inches(0.25)
                    section.bottom_margin = Inches(0.25)
                    section.left_margin = Inches(0.35)
                    section.right_margin = Inches(0.35)

                hdr_tbl = doc.add_table(rows=1, cols=3)
                hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                c_logo, c_title, c_photo = hdr_tbl.rows[0].cells
                c_logo.width = Inches(0.9)
                c_title.width = Inches(5.8)
                c_photo.width = Inches(1.0)

                if os.path.exists("logo.png"):
                    p_l = c_logo.paragraphs[0]
                    p_l.paragraph_format.space_before = Pt(0)
                    p_l.paragraph_format.space_after = Pt(0)
                    p_l.add_run().add_picture("logo.png", width=Inches(0.75))

                p_t = c_title.paragraphs[0]
                p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_t.paragraph_format.space_before = Pt(0)
                p_t.paragraph_format.space_after = Pt(1)
                r1 = p_t.add_run("KEA COMPREHENSIVE SCHOOL\n")
                r1.bold = True
                r1.font.size = Pt(13)
                r2 = p_t.add_run("P.O. BOX 557, SUNA MIGORI  |  Tel: 0726 502706  |  Email: keacomprehensiveschool@gmail.com\n")
                r2.font.size = Pt(8)
                r3 = p_t.add_run(f"{term_val.upper()}  {analysis_grade.upper()}  2027 — LEARNER ASSESSMENT REPORT")
                r3.bold = True
                r3.font.size = Pt(9.5)

                p_ph = c_photo.paragraphs[0]
                p_ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_ph.paragraph_format.space_before = Pt(0)
                p_ph.paragraph_format.space_after = Pt(0)
                photo_str = student_obj.get("photo", "")
                photo_added = False
                if photo_str and "," in photo_str:
                    try:
                        img_bytes = io.BytesIO(base64.b64decode(photo_str.split(",", 1)[1]))
                        p_ph.add_run().add_picture(img_bytes, width=Inches(0.75))
                        photo_added = True
                    except Exception:
                        photo_added = False
                if not photo_added:
                    rp = p_ph.add_run("[PHOTO]")
                    rp.font.size = Pt(8)

                bio_tbl = doc.add_table(rows=2, cols=3)
                bio_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                bio_rows = [
                    [f"Name: {d['student_name']}", f"Grade: {analysis_grade}", f"Gender: {d['gender_str']}"],
                    [f"Adm No: {d['adm_str']} | Assess. No: {d['assess_str'] or '-'}", f"Term: {term_val}, 2027", f"Overall Rank: {d['student_rank']} / {total_in_grade}"]
                ]
                for r_idx, b_row in enumerate(bio_rows):
                    for c_idx, b_val in enumerate(b_row):
                        _set_cell_text(bio_tbl.rows[r_idx].cells[c_idx], b_val, font_size=8.5, bold=True)

                subj_tbl = doc.add_table(rows=len(d["subject_details"]) + 2, cols=7)
                subj_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                headers = ["No.", "Subject / Learning Area", "Marks (%)", "Perf. Level", "Points", "Position", "Teacher"]
                for c_idx, h_text in enumerate(headers):
                    _set_cell_text(subj_tbl.rows[0].cells[c_idx], h_text, font_size=8.2, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER)

                for idx_sd, sd in enumerate(d["subject_details"], 1):
                    vals = [sd["no"], sd["name"], sd["marks"], sd["level"], sd["points"], sd["position"], sd["teacher"]]
                    for c_idx, v_text in enumerate(vals):
                        _set_cell_text(subj_tbl.rows[idx_sd].cells[c_idx], v_text, font_size=8.2, bold=(c_idx in (1, 6)), align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER)

                tot_row_cells = subj_tbl.rows[-1].cells
                tot_vals = [
                    "—",
                    f"TOTALS ({len(d['subject_details'])} Learning Areas)",
                    f"{d['total_marks']:.0f}",
                    "—",
                    str(d["total_points"]),
                    "—",
                    f"Mean: {d['mean_points']}"
                ]
                for c_idx, tv in enumerate(tot_vals):
                    _set_cell_text(tot_row_cells[c_idx], tv, font_size=8.2, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT if c_idx in (1, 6) else WD_ALIGN_PARAGRAPH.CENTER)

                sum_tbl = doc.add_table(rows=2, cols=4)
                sum_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                sum_hdrs = ["Total Marks", "Total Points", "Mean Points", "Overall Performance Level"]
                sum_vals = [f"{d['total_marks']:.0f}", str(d["total_points"]), str(d["mean_points"]), d["overall_g"]]
                for c_idx in range(4):
                    _set_cell_text(sum_tbl.rows[0].cells[c_idx], sum_hdrs[c_idx], font_size=8.2, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                    _set_cell_text(sum_tbl.rows[1].cells[c_idx], sum_vals[c_idx], font_size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

                p_dates = doc.add_paragraph()
                p_dates.paragraph_format.space_before = Pt(3)
                p_dates.paragraph_format.space_after = Pt(2)
                r_dates = p_dates.add_run(f"Term Closes: {closing_date}    |    Next Term Opens: {opening_date}")
                r_dates.font.size = Pt(8.2)
                r_dates.bold = True

                p_ct = doc.add_paragraph()
                p_ct.paragraph_format.space_before = Pt(2)
                p_ct.paragraph_format.space_after = Pt(2)
                _apply_remark_block(p_ct, "Class Teacher's Remark", d["teacher_comment"], d["class_teacher"], include_stamp=False)

                if is_junior_rep:
                    p_dos = doc.add_paragraph()
                    p_dos.paragraph_format.space_before = Pt(2)
                    p_dos.paragraph_format.space_after = Pt(2)
                    _apply_remark_block(p_dos, "Director of Studies' Remark", d["dos_comment"], d["dos_name"], include_stamp=False)

                p_hoi = doc.add_paragraph()
                p_hoi.paragraph_format.space_before = Pt(2)
                p_hoi.paragraph_format.space_after = Pt(2)
                _apply_remark_block(p_hoi, "Head of Institution's Remark", d["hoi_comment"], d["hoi_name"], include_stamp=True)

                return doc

            st.subheader("1. Live Student Report Form Preview & Single Download")
            selected_student_obj = st.selectbox(
                "Select Student for Live Report Form Preview",
                active_ranked_students,
                format_func=lambda x: f"Rank #{x['rank']} | Adm No: {x['adm_no']} | Name: {x['name']}"
            )

            if selected_student_obj:
                d_prev = build_report_data(selected_student_obj)
                s_photo = selected_student_obj.get("photo", "")

                rows_html = ""
                for sd in d_prev["subject_details"]:
                    rows_html += f"""
                        <tr>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{sd['no']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; font-weight: bold;">{sd['name']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{sd['marks']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{sd['level']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{sd['points']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{sd['position']}</td>
                            <td style="border: 1px solid #374151; padding: 5px;">{sd['teacher']}</td>
                        </tr>
                    """

                dos_section = (
                    f"<div style='margin: 6px 0; padding-top: 4px; border-top: 1px dashed #E5E7EB;'>"
                    f"<div><strong>DIRECTOR OF STUDIES' REMARK:</strong> {d_prev['dos_comment']}</div>"
                    f"<div style='margin-top: 3px;'><b>Name:</b> {d_prev['dos_name']} &nbsp;&nbsp;&nbsp; <b>Date:</b> {closing_date} &nbsp;&nbsp;&nbsp; <b>Signature:</b> _______________________</div>"
                    f"</div>"
                    if is_junior_rep else ""
                )

                logo_b64 = ""
                if os.path.exists("logo.png"):
                    with open("logo.png", "rb") as f:
                        logo_b64 = base64.b64encode(f.read()).decode()

                stamp_b64 = ""
                stamp_io_prev = _get_stamp_stream()
                if stamp_io_prev is not None:
                    stamp_b64 = base64.b64encode(stamp_io_prev.getvalue()).decode()

                photo_html = (
                    f"<div style='width: 75px; height: 90px; border: 1px solid #374151; display: flex; align-items: center; justify-content: center; overflow: hidden;'><img src='{s_photo}' style='max-width: 100%; max-height: 100%; object-fit: cover;' /></div>"
                    if s_photo else
                    "<div style='width: 75px; height: 90px; border: 1px dashed #9CA3AF; display: flex; align-items: center; justify-content: center; font-size: 10px; color: #6B7280;'>PHOTO</div>"
                )

                html_preview = f"""
                <div style="border: 2px solid #1E3A8A; padding: 20px; border-radius: 8px; background-color: #FFFFFF; color: #111827; font-family: Arial, sans-serif;">
                    <div style="display: flex; align-items: center; justify-content: space-between; border-bottom: 2px solid #1E3A8A; padding-bottom: 8px; margin-bottom: 10px;">
                        <div>{f'<img src="data:image/png;base64,{logo_b64}" style="height: 65px;" />' if logo_b64 else ''}</div>
                        <div style="text-align: center; flex-grow: 1;">
                            <h2 style="margin: 0; color: #1E3A8A; font-size: 18px;">KEA COMPREHENSIVE SCHOOL</h2>
                            <p style="margin: 2px 0; font-size: 11px;">P.O. BOX 557, SUNA MIGORI  |  Tel: 0726 502706  |  Email: keacomprehensiveschool@gmail.com</p>
                            <h4 style="margin: 3px 0; font-size: 13px;">{term_val.upper()} {analysis_grade.upper()} 2027 — LEARNER ASSESSMENT REPORT (Template: {template_filename})</h4>
                        </div>
                        <div>{photo_html}</div>
                    </div>

                    <table style="width: 100%; border-collapse: collapse; margin-bottom: 10px; font-size: 12px;">
                        <tr>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Name:</b> {d_prev['student_name']}</td>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Grade:</b> {analysis_grade}</td>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Gender:</b> {d_prev['gender_str']}</td>
                        </tr>
                        <tr>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Adm No:</b> {d_prev['adm_str']} | <b>Assess. No:</b> {d_prev['assess_str'] or '-'}</td>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Term / Year:</b> {term_val}, 2027</td>
                            <td style="border: 1px solid #374151; padding: 5px;"><b>Overall Rank:</b> {d_prev['student_rank']} / {len(active_ranked_students)}</td>
                        </tr>
                    </table>

                    <table style="width: 100%; border-collapse: collapse; font-size: 12px; margin-bottom: 10px;">
                        <tr style="background-color: #1E3A8A; color: #FFFFFF;">
                            <th style="border: 1px solid #374151; padding: 5px;">No.</th>
                            <th style="border: 1px solid #374151; padding: 5px; text-align: left;">Subject / Learning Area</th>
                            <th style="border: 1px solid #374151; padding: 5px;">Marks (%)</th>
                            <th style="border: 1px solid #374151; padding: 5px;">Perf. Level</th>
                            <th style="border: 1px solid #374151; padding: 5px;">Points</th>
                            <th style="border: 1px solid #374151; padding: 5px;">Position</th>
                            <th style="border: 1px solid #374151; padding: 5px; text-align: left;">Teacher</th>
                        </tr>
                        {rows_html}
                        <tr style="background-color: #E5E7EB; font-weight: bold;">
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">—</td>
                            <td style="border: 1px solid #374151; padding: 5px;">TOTALS ({len(d_prev['subject_details'])} Learning Areas)</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['total_marks']:.0f}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">—</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['total_points']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">—</td>
                            <td style="border: 1px solid #374151; padding: 5px;">Mean: {d_prev['mean_points']}</td>
                        </tr>
                    </table>

                    <table style="width: 100%; border-collapse: collapse; font-size: 12px; margin-bottom: 10px;">
                        <tr style="background-color: #F3F4F6; font-weight: bold;">
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">Total Marks</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">Total Points</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">Mean Points</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">Overall Performance Level</td>
                        </tr>
                        <tr style="font-weight: bold;">
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['total_marks']:.0f}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['total_points']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['mean_points']}</td>
                            <td style="border: 1px solid #374151; padding: 5px; text-align: center;">{d_prev['overall_g']}</td>
                        </tr>
                    </table>

                    <div style="display: flex; justify-content: space-between; margin-bottom: 8px; font-size: 11.5px; font-weight: bold;">
                        <div>CLOSING DATE: {closing_date}</div>
                        <div>OPENING DATE: {opening_date}</div>
                    </div>

                    <div style="font-size: 11.5px; background-color: #F9FAFB; padding: 8px; border: 1px solid #D1D5DB; border-radius: 4px;">
                        <div>
                            <div><strong>CLASS TEACHER'S REMARK:</strong> {d_prev['teacher_comment']}</div>
                            <div style="margin-top: 3px;"><b>Name:</b> {d_prev['class_teacher'] or '_______________________'} &nbsp;&nbsp;&nbsp; <b>Date:</b> {closing_date} &nbsp;&nbsp;&nbsp; <b>Signature:</b> _______________________</div>
                        </div>
                        {dos_section}
                        <div style="margin-top: 6px; padding-top: 4px; border-top: 1px dashed #E5E7EB; position: relative;">
                            <div><strong>HEAD OF INSTITUTION'S REMARK:</strong> {d_prev['hoi_comment']}</div>
                            <div style="margin-top: 3px; display: flex; align-items: center; gap: 18px;">
                                <span><b>Name:</b> {d_prev['hoi_name']}</span>
                                <span><b>Date:</b> {closing_date}</span>
                                <span><b>Signature & Stamp:</b></span>
                                {f'<img src="data:image/png;base64,{stamp_b64}" style="height: 55px; opacity: 0.9;" />' if stamp_b64 else '<span>_____________________</span>'}
                            </div>
                        </div>
                    </div>
                </div>
                """
                st.components.v1.html(html_preview, height=820, scrolling=True)

                doc_obj = generate_student_docx_object(selected_student_obj)
                out_stream = io.BytesIO()
                doc_obj.save(out_stream)
                out_stream.seek(0)
                st.download_button(
                    label=f"📥 Download Single Report for {d_prev['student_name']} (.docx)",
                    data=out_stream,
                    file_name=f"Rank_{d_prev['student_rank']}_{d_prev['adm_str']}_Report.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary"
                )

            st.markdown("---")
            st.subheader("2. Batch Download All Ranked Reports for Whole Grade (.zip)")
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                for s_item in active_ranked_students:
                    single_doc = generate_student_docx_object(s_item)
                    doc_bytes = io.BytesIO()
                    single_doc.save(doc_bytes)
                    doc_bytes.seek(0)
                    safe_name = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in s_item["name"])
                    file_filename = f"Rank_{s_item['rank']:02d}_{s_item['adm_no']}_{safe_name}_Report.docx"
                    zip_file.writestr(file_filename, doc_bytes.getvalue())
            zip_buffer.seek(0)

            st.download_button(
                label=f"📦 Download All {len(active_ranked_students)} Ranked Reports for {analysis_grade} (.zip)",
                data=zip_buffer,
                file_name=f"{analysis_grade.replace(' ', '_')}_All_Ranked_Reports.zip",
                mime="application/zip",
                type="secondary"
            )

# --- PAGE 5: TEACHERS PORTAL ---
elif page == "Teachers Portal":
    st.header(f"Teacher Portal — {st.session_state.full_name}")
    user_key = st.session_state.username
    teacher_info = TEACHER_ASSIGNMENTS.get(user_key)
    if teacher_info:
        for item in teacher_info["assignments"]:
            st.success(f"📌 **{item['grade']}:** Teaching **{', '.join(item['subjects'])}**")
    elif is_admin_role:
        try:
            t_res = supabase.table("teachers").select("full_name", "username", "designation").execute()
            st.dataframe(pd.DataFrame(t_res.data), use_container_width=True, hide_index=True)
        except Exception as e:
            st.error(f"Could not load teachers directory: {e}")

# --- PAGE 6: NEWSLETTER ---
elif page == "Newsletter":
    st.header("School Newsletter & Memos (2027)")
    if is_admin_role:
        with st.form("newsletter_form"):
            news_title = st.text_input("Newsletter Title / Memo Subject")
            news_content = st.text_area("News Content & Announcements")
            if st.form_submit_button("Publish Newsletter"):
                try:
                    supabase.table("newsletter").insert({
                        "title": news_title,
                        "content": news_content,
                        "date": datetime.now().strftime("%Y-%m-%d")
                    }).execute()
                    st.success("Published successfully!")
                except Exception as e:
                    st.error(f"Error: {e}")
    try:
        n_res = supabase.table("newsletter").select("*").order("date", desc=True).execute()
        if n_res.data:
            for item in n_res.data:
                st.markdown(f"### {item['title']} (*{item['date']}*)")
                st.write(item['content'])
                st.download_button(
                    "📥 Download Memo",
                    f"KEA MEMO\nDate: {item['date']}\nTitle: {item['title']}\n\n{item['content']}".encode('utf-8'),
                    f"Memo_{item['date']}.txt",
                    "text/plain",
                    key=f"memo_{item.get('id', item['title'])}_{item['date']}"
                )
                st.markdown("---")
    except Exception:
        pass

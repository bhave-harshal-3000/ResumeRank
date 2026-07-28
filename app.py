import streamlit as st
import time
import json
import tempfile
import os
from pathlib import Path
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

from resume_parser import (
    parse_job_description,
    parse_resume,
    final_score,
    read_resume,
)

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="ResumeRank",
    page_icon="",
    layout="wide",
)

# ── Title ─────────────────────────────────────────────────────────────────────
st.title("ResumeRank")
st.caption("Upload a job description and candidate resumes — get an AI-powered ranked shortlist instantly.")
st.divider()

# ── Step 1: Job Description ───────────────────────────────────────────────────
st.subheader("Step 1 — Paste the Job Description")
jd_text = st.text_area(
    label="Job Description",
    height=220,
    placeholder="Paste the full job description here...",
    label_visibility="collapsed",
)

st.divider()

# ── Step 2: Upload Resumes ────────────────────────────────────────────────────
st.subheader("Step 2 — Upload Candidate Resumes")
uploaded_files = st.file_uploader(
    label="Upload resumes",
    type=["pdf", "docx"],
    accept_multiple_files=True,
    label_visibility="collapsed",
)
if uploaded_files:
    st.success(f"✅ {len(uploaded_files)} resume(s) uploaded")

st.divider()

# ── Step 3: Analyze ───────────────────────────────────────────────────────────
st.subheader("Step 3 — Analyze")

analyze_btn = st.button(
    "🚀 Analyze Candidates",
    type="primary",
    disabled=not (jd_text.strip() and uploaded_files),
    use_container_width=True,
)

if analyze_btn:
    print("\nStarting resume analysis...")
    # clear previous results
    st.session_state.pop("results", None)
    st.session_state.pop("job_role", None)

    all_results = []

    # ── Parse the Job Description ─────────────────────────────────────────
    with st.spinner("📄 Parsing job description…"):
        try:
            job = parse_job_description(jd_text)
            st.info(f"**Role detected:** {job.role}")
            print(f"Role detected: {job.role}")
        except Exception as e:
            st.error(f"❌ Could not parse job description: {e}")
            print(f"Error parsing job description: {e}")
            st.stop()

    # ── Process each resume ───────────────────────────────────────────────
    progress_bar = st.progress(0, text="Starting…")
    total = len(uploaded_files)

    for idx, uploaded_file in enumerate(uploaded_files):
        progress_bar.progress(idx / total, text=f"Processing {uploaded_file.name} ({idx + 1}/{total})…")
        print(f"Processing: {uploaded_file.name}")

        # write uploaded bytes to a real temp file so read_resume() can open it
        suffix = Path(uploaded_file.name).suffix
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(uploaded_file.read())
            tmp_path = Path(tmp.name)

        try:
            resume_text = read_resume(tmp_path)

            if not resume_text or not resume_text.strip():
                st.warning(f"⚠️ Could not extract text from **{uploaded_file.name}** — skipping.")
                print(f"Could not extract text from {uploaded_file.name} - skipping")
                continue

            # LLM call 1 — parse resume
            parsed_resume = parse_resume(resume_text)
            print(f"Parsed candidate: {parsed_resume.name or uploaded_file.name}")
            time.sleep(5)   # respect Groq rate limits

            # LLM call 2 — score against JD
            result = final_score(job, parsed_resume)
            print(f"Scored candidate: {parsed_resume.name or uploaded_file.name} - {result.score}%")
            time.sleep(5)   # respect Groq rate limits

            all_results.append({
                "file_name": uploaded_file.name,
                "name": parsed_resume.name or uploaded_file.name,
                "email": parsed_resume.email or "—",
                "phone": parsed_resume.phone or "—",
                "skills": ", ".join(parsed_resume.skills) if parsed_resume.skills else "—",
                "experience_years": parsed_resume.total_experience_years,
                "education": ", ".join(parsed_resume.education) if parsed_resume.education else "—",
                "score": result.score,
                "details": result.details,
            })

        except Exception as e:
            st.warning(f"⚠️ Error with **{uploaded_file.name}**: {e}")
            print(f"Error processing {uploaded_file.name}: {e}")

        finally:
            os.unlink(tmp_path)   # delete temp file

    progress_bar.progress(1.0, text="✅ Done!")

    if not all_results:
        st.error("No results to show. Check that your resumes have readable text.")
        print("Analysis finished with no results.")
    else:
        # sort highest score first
        all_results.sort(key=lambda x: x["score"], reverse=True)
        st.session_state["results"] = all_results
        st.session_state["job_role"] = job.role
        
        print("\nAnalysis complete. Summary of results:")
        for rank, r in enumerate(all_results, 1):
            print(f"Rank {rank}: {r['name']} - {r['score']}%")


# ── Results section ───────────────────────────────────────────────────────────
def generate_excel(results: list) -> BytesIO:
    """Build an .xlsx workbook from the results list and return it as bytes."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ATS Results"

    # Header styling
    header_font  = Font(bold=True, color="FFFFFF", size=11)
    header_fill  = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers = [
        "Rank", "Name", "Email", "Phone",
        "Skills", "Experience (Years)", "Education",
        "Score (%)", "Details",
    ]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align

    for rank, r in enumerate(results, 1):
        details_str = (
            json.dumps(r["details"], indent=2)
            if isinstance(r["details"], dict)
            else str(r["details"])
        )
        ws.append([
            rank,
            r["name"],
            r["email"],
            r["phone"],
            r["skills"],
            r["experience_years"] if r["experience_years"] is not None else "—",
            r["education"],
            r["score"],
            details_str,
        ])

    # Auto-fit column widths (capped at 60)
    for col in ws.columns:
        max_len = max((len(str(cell.value)) if cell.value else 0) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 60)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


if "results" in st.session_state and st.session_state["results"]:
    results = st.session_state["results"]
    job_role = st.session_state.get("job_role", "")

    st.divider()
    st.header(f">> Results — {job_role}")

    # ── Summary metrics ───────────────────────────────────────────────────
    col1, col2, col3 = st.columns(3)
    col1.metric("Total Candidates", len(results))
    col2.metric("Top Score", f"{results[0]['score']:.1f}%")
    avg = sum(r["score"] for r in results) / len(results)
    col3.metric("Average Score", f"{avg:.1f}%")

    st.write("")

    # ── Excel download (above candidate cards) ────────────────────────────
    excel_bytes = generate_excel(results)
    st.download_button(
        label="Download Results as Excel",
        data=excel_bytes,
        file_name="ats_results.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    st.write("")

    # ── Per-candidate cards ───────────────────────────────────────────────
    for rank, candidate in enumerate(results, 1):
        score = candidate["score"]
        emoji = "🟢" if score >= 70 else "🟡" if score >= 50 else "🔴"

        with st.expander(
            f"{emoji}  #{rank} — **{candidate['name']}**  |  Score: **{score:.1f}%**",
            expanded=(rank <= 3),   # auto-expand top 3
        ):
            left, right = st.columns(2)
            with left:
                st.markdown(f"**📧 Email:** {candidate['email']}")
                st.markdown(f"**📞 Phone:** {candidate['phone']}")
                exp = candidate["experience_years"]
                st.markdown(f"**💼 Experience:** {exp} years" if exp else "**💼 Experience:** —")
                st.markdown(f"**🎓 Education:** {candidate['education']}")
            with right:
                st.markdown(f"**🛠 Skills:** {candidate['skills']}")

            with st.expander("See detailed results", expanded=False):
                st.json(candidate["details"])


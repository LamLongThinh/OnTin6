import streamlit as st
from docx import Document
from datetime import datetime
import datetime as dt
import re, json, pandas as pd, os, random, time, uuid
from io import BytesIO
from urllib.parse import quote
import requests

# === CẤU HÌNH TRANG ===
st.set_page_config(layout="wide", page_title="MyHoaQuiz - Tin học 6", initial_sidebar_state="expanded")

# ====== Cấu hình cơ bản ======
QUIZ_FILE = "questions.json"
ESSAY_FILE = "essays.json"
SCORES_FILE = "scores.xlsx"
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", st.secrets.get("ADMIN_PASSWORD", "admin123") if hasattr(st, "secrets") else "admin123")
EXPECTED_COLUMNS = ["Attempt ID", "Tên Học Sinh", "Lớp", "Điểm Trắc Nghiệm", "Điểm Tự Luận", "Tổng Điểm", "Chi Tiết Tự Luận", "Thời Gian Nộp Bài"]
DEFAULT_TIME_LIMIT = 45
LOGO_PATH = "LOGO.png"

# GitHub Repository cấu hình (OnTin6)
GITHUB_REPO_API = "https://api.github.com/repos/LamLongThinh/OnTin6/contents"
SUPABASE_TABLE = "ontin6_results"

# Thêm logo và tiêu đề
col1, col2, col3 = st.columns([5, 4, 1])

if os.path.exists(LOGO_PATH):
    with col3:
        st.image(LOGO_PATH, width=100)

with col2:
    st.markdown(
        """
        <h4 style='text-align: center; font-weight: 800;'>   
        "NGÀY NAY HỌC TẬP - NGÀY MAI GIÚP ĐỜI"
        </h4>
        <h1 style='text-align: center; font-weight: 800;'>    
            📝 ÔN TẬP TRẮC NGHIỆM & TỰ LUẬN – TIN HỌC 6
        </h1>
        <h6 style='text-align: center; color: gray; font-weight: 700; margin-top: -10px;'> 
            KIẾN THỨC TRỌNG TÂM CUỐI HK 1
        </h6>
        """,
        unsafe_allow_html=True
    )

# ====== Khởi tạo file cục bộ ======
def init_local_files():
    if not os.path.exists(SCORES_FILE):
        pd.DataFrame(columns=EXPECTED_COLUMNS).to_excel(SCORES_FILE, index=False)

init_local_files()

# ====== Lấy cấu hình Supabase từ Session / Secrets / Env ======
def get_supabase_config():
    url = st.session_state.get("supabase_url", "").strip()
    key = st.session_state.get("supabase_key", "").strip()

    if not url:
        try:
            url = st.secrets.get("SUPABASE_URL", "").strip()
        except Exception:
            url = ""
    if not url:
        url = os.getenv("SUPABASE_URL", "").strip()

    if not key:
        try:
            key = st.secrets.get("SUPABASE_KEY", "").strip()
        except Exception:
            key = ""
    if not key:
        key = os.getenv("SUPABASE_KEY", "").strip()

    # Chuẩn hóa URL: loại bỏ /rest/v1 nếu người dùng lỡ dán thừa
    url = re.sub(r"/rest/v1/?$", "", url.rstrip("/"))
    return url, key

# ====== Đọc câu hỏi tự luận từ file .docx ======
def parse_essays_from_docx(docx_bytes):
    """Đọc danh sách câu hỏi tự luận từ nội dung file .docx."""
    doc = Document(BytesIO(docx_bytes))
    essays = []
    current_question = None

    skip_exact = {"ĐỀ ÔN TẬP", "I.", "II.", "PHẦN TỰ LUẬN", "TỰ LUẬN"}

    for p in doc.paragraphs:
        text = re.sub(r"\s+", " ", p.text).strip()
        if not text:
            continue

        upper_text = text.upper()
        if upper_text in skip_exact or upper_text.startswith("ĐỀ ÔN TẬP"):
            continue

        match = re.match(r"^(Câu\s*\d+|Bài\s*\d+)\s*[:.]?\s*(.*)$", text, flags=re.IGNORECASE)
        if match:
            if current_question:
                essays.append({"question": current_question.strip()})
            q_body = match.group(2).strip()
            current_question = q_body if q_body else text
        elif current_question is not None:
            current_question += " " + text

    if current_question:
        essays.append({"question": current_question.strip()})

    return essays

# ====== Đồng bộ file JSON trắc nghiệm và Word tự luận từ GitHub ======
def sync_files_from_github():
    """Tự động tải questions.json và file tự luận .docx từ GitHub repository OnTin6."""
    try:
        response = requests.get(GITHUB_REPO_API, timeout=10)
        if response.status_code != 200:
            st.sidebar.warning(f"⚠️ Không thể lấy danh sách file từ GitHub (Mã lỗi: {response.status_code}).")
            return False

        files = response.json()
        synced_anything = False

        # 1. Đồng bộ file questions.json nếu có trên repo
        json_file = next((f for f in files if f.get("name") == QUIZ_FILE), None)
        if json_file and json_file.get("download_url"):
            json_resp = requests.get(json_file["download_url"], timeout=10)
            if json_resp.status_code == 200:
                with open(QUIZ_FILE, "wb") as f:
                    f.write(json_resp.content)
                synced_anything = True

        # 2. Đồng bộ file tự luận .docx nếu có trên repo
        docx_file = next((f for f in files if f.get("name", "").lower().endswith(".docx")), None)
        if docx_file and docx_file.get("download_url"):
            doc_resp = requests.get(docx_file["download_url"], timeout=10)
            if doc_resp.status_code == 200:
                essays = parse_essays_from_docx(doc_resp.content)
                if essays:
                    with open(ESSAY_FILE, "w", encoding="utf-8") as f:
                        json.dump(essays, f, ensure_ascii=False, indent=4)
                    synced_anything = True
                else:
                    st.sidebar.warning("⚠️ Đã tải file .docx từ GitHub nhưng không nhận diện được câu hỏi tự luận nào.")

        return synced_anything
    except Exception as e:
        st.sidebar.warning(f"⚠️ Không thể đồng bộ tự động từ GitHub: {e}")
        return False

def load_quiz_data():
    quiz, essays = [], []

    if os.path.exists(QUIZ_FILE):
        with open(QUIZ_FILE, "r", encoding="utf-8") as f:
            quiz = json.load(f)

    if os.path.exists(ESSAY_FILE):
        with open(ESSAY_FILE, "r", encoding="utf-8") as f:
            loaded_essays = json.load(f)
            if isinstance(loaded_essays, list) and loaded_essays:
                essays = loaded_essays

    if not essays:
        essays = [
            {"question": "Câu hỏi tự luận 1 (Cập nhật nội dung)."},
            {"question": "Câu hỏi tự luận 2 (Cập nhật nội dung)."}
        ]

    return quiz, essays

# ====== Tích hợp Supabase chuẩn khớp với bảng ontin6_results (theo supabase_setup.sql) ======
def save_to_supabase(result_data, mcq_correct_count, total_mcq_count, total_essay_count, mcq_answers_dict):
    supabase_url, supabase_key = get_supabase_config()

    if not supabase_url or not supabase_key:
        return False, "Chưa cấu hình Supabase URL hoặc Key (hãy cấu hình trong Streamlit Secrets hoặc Bảng Điều Khiển Giáo Viên)."

    headers = {
        "apikey": supabase_key,
        "Authorization": f"Bearer {supabase_key}",
        "Content-Type": "application/json",
        "Prefer": "return=minimal"
    }
    url = f"{supabase_url}/rest/v1/{SUPABASE_TABLE}"

    total_questions = total_mcq_count + total_essay_count
    percent_val = round((result_data["Điểm Trắc Nghiệm"] / 10.0) * 100, 2)

    payload = {
        "timestamp_vietnam": result_data["Thời Gian Nộp Bài"],
        "attempt_id": result_data["Attempt ID"],
        "student_name": result_data["Tên Học Sinh"],
        "class_name": result_data["Lớp"],
        "mcq_correct": int(mcq_correct_count),
        "mcq_total": int(total_mcq_count),
        "written_correct": 0,
        "written_total": int(total_essay_count),
        "total_correct": int(mcq_correct_count),
        "total_questions": int(total_questions),
        "percent": float(percent_val),
        "mcq_answers_json": json.dumps(mcq_answers_dict, ensure_ascii=False),
        "written_answers_json": result_data["Chi Tiết Tự Luận"],
        "review_flags": "Chờ chấm tự luận"
    }

    try:
        resp = requests.post(url, json=payload, headers=headers, timeout=10)
        if resp.status_code in [200, 201, 204]:
            return True, "Lưu Supabase thành công."
        else:
            return False, f"Lỗi Supabase ({resp.status_code}): {resp.text}"
    except Exception as e:
        return False, f"Lỗi kết nối Supabase: {e}"

# =========================================================================
# GIAO DIỆN HỌC SINH
# =========================================================================
def student_ui():
    st.header("📚 Khu vực Kiểm tra Trắc nghiệm & Tự luận")

    if not os.path.exists(QUIZ_FILE):
        sync_files_from_github()

    quiz_raw, essay_raw = load_quiz_data()
    if not quiz_raw:
        st.warning("⚠️ Chưa có dữ liệu câu hỏi trắc nghiệm. Vui lòng thông báo giáo viên cập nhật file `questions.json` lên GitHub.")
        return

    is_submitted = st.session_state.get("quiz_submitted", False)
    doing_quiz = st.session_state.get("doing_quiz", False)

    if not is_submitted and not doing_quiz:
        st.info("Vui lòng điền đầy đủ thông tin để bắt đầu làm bài.")
        with st.form("student_login_form"):
            name = st.text_input("✍️ Họ và Tên học sinh:", key="stu_name_form")
            clas = st.text_input("🏫 Lớp (VD: 6A1):", key="stu_class_form")
            submitted_login = st.form_submit_button("🚀 Bắt đầu làm bài", type="primary")

        if submitted_login:
            st.session_state["stu_name"] = name.strip()
            st.session_state["stu_class"] = clas.strip()

            if not st.session_state["stu_name"] or not st.session_state["stu_class"]:
                st.error("⚠️ Vui lòng nhập đầy đủ Họ và Tên cùng Lớp.")
                return

            quiz = [dict(q) for q in quiz_raw]
            random.shuffle(quiz)
            for q in quiz:
                opts_with_flag = [(opt, opt == q["answer"]) for opt in q["options"]]
                random.shuffle(opts_with_flag)
                q["options"] = [t for t, _ in opts_with_flag]
                q["answer"] = next((t for t, flag in opts_with_flag if flag), "")

            st.session_state["attempt_id"] = str(uuid.uuid4())
            st.session_state["quiz_data"] = quiz
            st.session_state["essay_data"] = essay_raw
            st.session_state["start_time"] = datetime.now()
            st.session_state["doing_quiz"] = True
            st.session_state["responses"] = {q["question"]: None for q in quiz}
            st.session_state["essay_responses"] = {e["question"]: "" for e in essay_raw}
            st.session_state["quiz_submitted"] = False
            st.rerun()
        return

    name = st.session_state.get("stu_name", "")
    clas = st.session_state.get("stu_class", "")

    if doing_quiz:
        st.markdown("---")
        st.subheader(f"👋 Thí sinh: {name} - Lớp {clas}")
        st.info(f"Đề gồm **{len(quiz_raw)} câu trắc nghiệm** (8 điểm) và **{len(essay_raw)} câu tự luận** (2 điểm). Thời gian: {DEFAULT_TIME_LIMIT} phút.")

        quiz = st.session_state.get("quiz_data", [])
        essays = st.session_state.get("essay_data", [])

        start_time = st.session_state.get("start_time", datetime.now())
        elapsed = (datetime.now() - start_time).total_seconds()
        remaining = max(DEFAULT_TIME_LIMIT * 60 - int(elapsed), 0)
        mins, secs = divmod(remaining, 60)
        st.progress(min(1.0, elapsed / (DEFAULT_TIME_LIMIT * 60)))
        st.markdown(f"⏳ **Thời gian còn lại: {int(mins):02d}:{int(secs):02d}**")

        auto_submit = False
        if remaining == 0:
            st.warning("⏰ Đã hết thời gian làm bài! Hệ thống tự động nộp.")
            auto_submit = True

        with st.form("quiz_form"):
            st.markdown("### I. PHẦN TRẮC NGHIỆM (8.0 điểm)")
            for idx, q in enumerate(quiz, start=1):
                prev_choice = st.session_state["responses"].get(q["question"], None)
                try:
                    default_index = q["options"].index(prev_choice)
                except (ValueError, AttributeError):
                    default_index = None

                choice = st.radio(
                    f"**Câu {idx}:** {q['question']}",
                    q["options"],
                    index=default_index,
                    key=f"q_{idx}_radio"
                )
                st.session_state["responses"][q["question"]] = choice
                st.write("---")

            st.markdown("### II. PHẦN TỰ LUẬN (2.0 điểm)")
            for idx, e in enumerate(essays, start=1):
                prev_ans = st.session_state["essay_responses"].get(e["question"], "")
                ans = st.text_area(
                    f"**Câu tự luận {idx}:** {e['question']}",
                    value=prev_ans,
                    key=f"essay_{idx}_text",
                    height=120
                )
                st.session_state["essay_responses"][e["question"]] = ans
                st.markdown("---")

            submitted = st.form_submit_button("✅ Nộp bài thi", type="primary")

        if auto_submit or submitted:
            mcq_score = 0
            total_mcq = len(quiz)
            total_essay = len(essays)
            for q in quiz:
                chosen = st.session_state["responses"].get(q["question"], None)
                if chosen and chosen == q["answer"]:
                    mcq_score += 1

            final_mcq_score_10 = round(mcq_score * (8.0 / total_mcq), 2) if total_mcq else 0.0

            st.session_state["mcq_score"] = mcq_score
            st.session_state["final_mcq_score_10"] = final_mcq_score_10

            st.balloons()
            st.toast("🎉 Nộp bài thành công!")

            submission_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            attempt_id = st.session_state.get("attempt_id", str(uuid.uuid4()))
            essay_summary = json.dumps(st.session_state["essay_responses"], ensure_ascii=False)

            result_record = {
                "Attempt ID": attempt_id,
                "Tên Học Sinh": name,
                "Lớp": clas,
                "Điểm Trắc Nghiệm": final_mcq_score_10,
                "Điểm Tự Luận": 0.0,
                "Tổng Điểm": final_mcq_score_10,
                "Chi Tiết Tự Luận": essay_summary,
                "Thời Gian Nộp Bài": submission_time
            }

            try:
                df = pd.read_excel(SCORES_FILE) if os.path.exists(SCORES_FILE) else pd.DataFrame(columns=EXPECTED_COLUMNS)
                for col in EXPECTED_COLUMNS:
                    if col not in df.columns:
                        df[col] = ""
                df = pd.concat([df, pd.DataFrame([result_record])], ignore_index=True)
                df.to_excel(SCORES_FILE, index=False)
            except Exception as ex:
                st.error(f"Lưu file cục bộ thất bại: {ex}")

            ok, msg = save_to_supabase(
                result_record,
                mcq_correct_count=mcq_score,
                total_mcq_count=total_mcq,
                total_essay_count=total_essay,
                mcq_answers_dict=st.session_state["responses"]
            )
            if not ok:
                st.warning(f"Lưu Supabase: {msg}")

            st.session_state["quiz_submitted"] = True
            st.session_state["doing_quiz"] = False
            st.success(f"Điểm trắc nghiệm tạm tính: {final_mcq_score_10}/8.0 điểm. Phần tự luận sẽ được giáo viên chấm sau.")
            time.sleep(2)
            st.rerun()

        if remaining > 0 and not submitted:
            time.sleep(1)
            st.rerun()
        return

    if is_submitted and not doing_quiz:
        st.markdown("---")
        st.subheader("🔍 Kết quả & Đáp án trắc nghiệm")
        mcq_score = st.session_state.get('mcq_score', 0)
        total = len(st.session_state.get('quiz_data', []))
        score_10 = st.session_state.get('final_mcq_score_10', 0)

        st.success(f"Điểm trắc nghiệm: **{mcq_score}/{total} câu đúng** ({score_10}/8.0 điểm)")
        st.info("Phần tự luận đã được ghi nhận và gửi giáo viên chấm điểm.")

        quiz = st.session_state.get("quiz_data", [])
        for idx, q in enumerate(quiz, start=1):
            correct_answer = q['answer']
            student_choice = st.session_state["responses"].get(q["question"])
            is_correct = student_choice == correct_answer
            feedback_icon = "✅" if is_correct else "❌"

            st.markdown(f"**{feedback_icon} Câu {idx}:** {q['question']}")
            for option in q['options']:
                color = "#e6ffe6" if option == correct_answer else ("#ffe6e6" if option == student_choice else "#f9f9f9")
                st.markdown(f"<div style='background-color: {color}; padding: 5px; margin: 2px 0; border-radius: 4px;'>{option}</div>", unsafe_allow_html=True)
            st.markdown("---")

        if st.button("🚀 Làm bài mới / Đăng xuất", type="primary"):
            for key in ["attempt_id", "quiz_data", "essay_data", "responses", "essay_responses", "start_time", "doing_quiz", "quiz_submitted", "mcq_score", "stu_name", "stu_class"]:
                if key in st.session_state:
                    del st.session_state[key]
            st.rerun()
        return

# =========================================================================
# GIAO DIỆN GIÁO VIÊN
# =========================================================================
def admin_ui():
    if not st.session_state.get("admin_logged_in", False):
        st.info("🔐 Đăng nhập khu vực Giáo viên")
        pwd = st.text_input("Mật khẩu quản trị:", type="password")
        if st.button("Đăng nhập", type="primary"):
            if pwd == ADMIN_PASSWORD:
                st.session_state.admin_logged_in = True
                st.success("Đăng nhập thành công!")
                st.rerun()
            else:
                st.error("Sai mật khẩu!")
        return

    st.success("✅ Đã đăng nhập với quyền Giáo viên.")
    if st.button("🚪 Đăng xuất"):
        st.session_state.admin_logged_in = False
        st.rerun()

    st.header("👨‍🏫 Bảng Điều Khiển Giáo Viên")

    st.subheader("1️⃣ Cấu hình hệ thống & GitHub Sync")

    default_url, default_key = get_supabase_config()
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        sup_url = st.text_input("Supabase URL:", value=default_url, placeholder="https://xxxx.supabase.co")
        st.session_state["supabase_url"] = sup_url.strip()
    with col_g2:
        sup_key = st.text_input("Supabase API Key:", type="password", value=default_key)
        st.session_state["supabase_key"] = sup_key.strip()

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        if st.button("🔌 Kiểm tra kết nối Supabase"):
            test_url, test_key = get_supabase_config()
            if not test_url or not test_key:
                st.error("⚠️ Vui lòng nhập đầy đủ Supabase URL và API Key.")
            else:
                try:
                    headers = {"apikey": test_key, "Authorization": f"Bearer {test_key}"}
                    resp = requests.get(f"{test_url}/rest/v1/{SUPABASE_TABLE}?select=id&limit=1", headers=headers, timeout=10)
                    if resp.status_code == 200:
                        st.success(f"✅ Kết nối Supabase thành công tới bảng `{SUPABASE_TABLE}`!")
                    else:
                        st.error(f"❌ Lỗi Supabase ({resp.status_code}): {resp.text}")
                except Exception as ex:
                    st.error(f"❌ Lỗi kết nối: {ex}")

    with col_btn2:
        if st.button("🔄 Đồng bộ dữ liệu từ GitHub (OnTin6)"):
            if sync_files_from_github():
                q, e = load_quiz_data()
                st.success(f"Đã đồng bộ thành công: {len(q)} câu trắc nghiệm và {len(e)} câu tự luận từ GitHub!")
                st.rerun()
            else:
                st.error("Lỗi khi đồng bộ từ GitHub.")

    st.subheader("2️⃣ Chấm điểm Tự luận học sinh")
    if os.path.exists(SCORES_FILE) and os.path.getsize(SCORES_FILE) > 0:
        try:
            df_scores = pd.read_excel(SCORES_FILE)
            if not df_scores.empty:
                st.dataframe(df_scores, use_container_width=True)

                df_scores["display_label"] = df_scores.apply(
                    lambda r: f"{r['Tên Học Sinh']} - Lớp {r['Lớp']} ({r['Thời Gian Nộp Bài']})", axis=1
                )
                selected_label = st.selectbox("Chọn học sinh để chấm điểm tự luận:", df_scores["display_label"].tolist())

                if selected_label:
                    stu_idx = df_scores[df_scores["display_label"] == selected_label].index[0]
                    stu_row = df_scores.loc[stu_idx]
                    st.write(f"**Học sinh:** {stu_row['Tên Học Sinh']} - **Lớp:** {stu_row['Lớp']}")

                    try:
                        essay_details = json.loads(str(stu_row["Chi Tiết Tự Luận"]))
                    except Exception:
                        essay_details = {}

                    with st.form("grading_form"):
                        st.markdown("##### Bài làm tự luận của học sinh:")
                        essay_scores = []
                        for idx, (q_text, ans_text) in enumerate(essay_details.items(), 1):
                            st.markdown(f"**Q{idx}:** {q_text}")
                            st.info(f"Trả lời: {ans_text if ans_text else '(Chưa trả lời)'}")
                            escore = st.number_input(f"Điểm câu tự luận {idx} (0 - 1.0 điểm):", 0.0, 1.0, 0.0, step=0.1, key=f"grade_es_{stu_idx}_{idx}")
                            essay_scores.append(escore)
                            st.markdown("---")

                        update_grade_btn = st.form_submit_button("💾 Lưu điểm tự luận", type="primary")

                    if update_grade_btn:
                        total_essay_score = round(sum(essay_scores), 2)
                        mcq_val = float(stu_row["Điểm Trắc Nghiệm"])
                        total_final = round(mcq_val + total_essay_score, 2)

                        # 1. Cập nhật vào file Excel cục bộ
                        df_scores.loc[stu_idx, "Điểm Tự Luận"] = total_essay_score
                        df_scores.loc[stu_idx, "Tổng Điểm"] = total_final
                        df_to_save = df_scores.drop(columns=["display_label"], errors="ignore")
                        df_to_save.to_excel(SCORES_FILE, index=False)

                        # 2. Cập nhật lên Supabase
                        supabase_url, supabase_key = get_supabase_config()
                        if supabase_url and supabase_key:
                            headers = {
                                "apikey": supabase_key,
                                "Authorization": f"Bearer {supabase_key}",
                                "Content-Type": "application/json",
                                "Prefer": "return=minimal"
                            }
                            attempt_id = str(stu_row.get("Attempt ID", "")).strip()
                            if attempt_id and attempt_id != "nan":
                                filter_query = f"attempt_id=eq.{quote(attempt_id)}"
                            else:
                                filter_query = f"student_name=eq.{quote(str(stu_row['Tên Học Sinh']))}&timestamp_vietnam=eq.{quote(str(stu_row['Thời Gian Nộp Bài']))}"

                            url = f"{supabase_url}/rest/v1/{SUPABASE_TABLE}?{filter_query}"
                            mcq_correct_est = round(mcq_val * 40 / 8.0)
                            payload = {
                                "written_correct": int(round(total_essay_score)),
                                "total_correct": int(mcq_correct_est + round(total_essay_score)),
                                "percent": float(round((total_final / 10.0) * 100, 2)),
                                "review_flags": f"Đã chấm tự luận ({total_essay_score}đ) - Tổng: {total_final}đ"
                            }
                            try:
                                resp = requests.patch(url, json=payload, headers=headers, timeout=10)
                                if resp.status_code in [200, 204]:
                                    st.success(f"✅ Đã cập nhật điểm thành công lên Supabase! Tổng điểm: {total_final}đ")
                                else:
                                    st.warning(f"Lưu file Excel thành công nhưng lỗi Supabase ({resp.status_code}): {resp.text}")
                            except Exception as ex:
                                st.error(f"Lỗi kết nối Supabase khi cập nhật điểm: {ex}")
                        else:
                            st.success(f"Đã cập nhật điểm cục bộ: {total_essay_score}đ. Tổng điểm: {total_final}đ")

                        time.sleep(1)
                        st.rerun()
        except Exception as e:
            st.error(f"Lỗi đọc bảng điểm: {e}")
    else:
        st.info("Chưa có dữ liệu bảng điểm học sinh.")

    st.subheader("3️⃣ Xuất Bảng Điểm")
    if os.path.exists(SCORES_FILE):
        with open(SCORES_FILE, "rb") as f:
            st.download_button("📥 Tải File Excel Bảng Điểm", f, file_name=f"BangDiem_OnTin6_{dt.date.today()}.xlsx")

# ====== Điều hướng chính ======
def main():
    if "mode" not in st.session_state:
        st.session_state.mode = "student"

    with st.sidebar:
        st.sidebar.markdown(
            """
            <h3 style='text-align: center; color: #444; font-weight: 800;'>
                ÔN TẬP TRẮC NGHIỆM TỰ LUẬN
            </h3>
            <hr style='margin-top: -10px; margin-bottom: 10px;'>
            """,
            unsafe_allow_html=True
        )
        st.header("⚙️ Chế độ Ứng dụng")
        mode = st.radio("Chọn chế độ:", ["Học sinh", "Giáo viên"], index=0 if st.session_state.mode == "student" else 1)
        st.session_state.mode = "student" if mode == "Học sinh" else "admin"

    if st.session_state.mode == "student":
        student_ui()
    else:
        admin_ui()

if __name__ == "__main__":
    main()

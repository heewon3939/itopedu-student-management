import streamlit as st
import pandas as pd
import datetime

st.set_page_config(page_title="I TOP EDU 학생 & 거래내역 관리", layout="wide", page_icon="🎓")

# 1. 초기 데이터 세팅 (데이터베이스 역할)
if 'students' not in st.session_state:
    st.session_state.students = pd.DataFrame([
        {
            "id": 1, "상담자": "하", "원서접수일": "2026.03.11", 
            "영문이름": "LE THI HAI DUONG", "한글이름": "레티하이두옹", 
            "성별": "여", "생년월일": "2006.10.31", "신청학교": "한양대학교", 
            "지원학과": "경제금융학부", "비자유효기간": "2026.05.29", 
            "전화번호": "010-8178-6130", "이메일": "haiduong31102006@gmail.com", "진행상태": "합격"
        },
        {
            "id": 2, "상담자": "튀영", "원서접수일": "2026.03.12", 
            "영문이름": "NGUYEN THAI VU", "한글이름": "응웬 타이부", 
            "성별": "남", "생년월일": "2002.07.22", "신청학교": "건국대학교", 
            "지원학과": "AI디자인학과", "비자유효기간": "2026.05.29", 
            "전화번호": "010-8175-1468", "이메일": "vube2207@gmail.com", "진행상태": "합격"
        }
    ])

if 'transactions' not in st.session_state:
    st.session_state.transactions = pd.DataFrame([
        {
            "tx_id": 101, "날짜": "2026-03-02 13:25:15", "구분": "타행이체", 
            "입금자명": "BUI QUOC T", "입금액": 350000, "거래점": "우리은행(4958)", 
            "담당자": "튀영", "내역": "서정대 콤보 35만원", "매칭학생": "LE THI HAI DUONG"
        },
        {
            "tx_id": 102, "날짜": "2026-03-03 10:13:57", "구분": "타행이체", 
            "입금자명": "AN_PTYN", "입금액": 508000, "거래점": "신한은행(7623)", 
            "담당자": "영월", "내역": "수속비 200,000 + 서류비 150,000 + 전형료 158,000", "매칭학생": "미매칭"
        }
    ])

st.title("🎓 I TOP EDU 학생 수속 및 거래내역 관리 시스템")

# 사이드바 - 엑셀 다운로드
st.sidebar.header("📥 데이터 내보내기")
if st.sidebar.button("전체 데이터 엑셀로 추출하기"):
    with pd.ExcelWriter("ITOP_EDU_통합마스터.xlsx", engine="openpyxl") as writer:
        st.session_state.students.to_excel(writer, sheet_name="학생등록리스트", index=False)
        st.session_state.transactions.to_excel(writer, sheet_name="거래내역", index=False)
    with open("ITOP_EDU_통합마스터.xlsx", "rb") as f:
        st.sidebar.download_button("💾 엑셀 파일 다운로드", f, file_name="ITOP_EDU_통합마스터.xlsx")

# 탭 메뉴 구성
tab1, tab2, tab3 = st.tabs(["💳 1. 거래내역 관리 & 학생 매칭", "👤 2. 학생등록 (상담자별)", "📊 3. 통합 수속 현황"])

# TAB 1: 거래내역 관리
with tab1:
    st.subheader("💳 계좌 거래내역 업로드 및 학생 매칭")
    uploaded_file = st.file_uploader("거래내역 엑셀 파일 업로드 (.xlsx)", type=["xlsx", "xls"])
    if uploaded_file is not None:
        try:
            df_new = pd.read_excel(uploaded_file, skiprows=3)
            st.success("엑셀 파일이 업로드되었습니다!")
            st.dataframe(df_new.head())
        except Exception as e:
            st.error(f"오류 발생: {e}")

    st.markdown("---")
    st.write("### 📝 거래내역 - 학생 연결하기")
    student_names = ["미매칭"] + list(st.session_state.students["영문이름"].unique())
    
    for idx, row in st.session_state.transactions.iterrows():
        col1, col2, col3, col4, col5 = st.columns([2, 1.5, 1.5, 3, 2.5])
        with col1:
            st.text(f"🗓 {row['날짜']}")
            st.caption(f"입금자: {row['입금자명']} ({row['거래점']})")
        with col2:
            st.metric("입금액", f"{row['입금액']:,}원")
        with col3:
            st.text(f"담당: {row['담당자']}")
        with col4:
            st.text(f"내역: {row['내역']}")
        with col5:
            current_matched = row['매칭학생'] if row['매칭학생'] in student_names else "미매칭"
            selected_student = st.selectbox(
                f"학생 지정 (건#{row['tx_id']})",
                options=student_names,
                index=student_names.index(current_matched),
                key=f"select_{row['tx_id']}"
            )
            if selected_student != row['매칭학생']:
                st.session_state.transactions.at[idx, '매칭학생'] = selected_student
                st.toast(f"건#{row['tx_id']} ➔ {selected_student} 매칭 완료!")

# TAB 2: 상담자별 학생 등록
with tab2:
    st.subheader("👤 상담자별 학생 등록 및 조회")
    counselors = ["전체", "하", "튀영", "영월", "민", "직원A"]
    selected_counselor = st.radio("상담자 선택:", counselors, horizontal=True)
    
    filtered_df = st.session_state.students if selected_counselor == "전체" else st.session_state.students[st.session_state.students["상담자"] == selected_counselor]
    st.dataframe(filtered_df, use_container_width=True)
    
    with st.expander("➕ 신규 학생 정보 입력하기", expanded=False):
        with st.form("new_student_form"):
            c1, c2, c3 = st.columns(3)
            with c1:
                counselor_in = st.selectbox("상담자", counselors[1:])
                eng_name = st.text_input("영문 이름 (예: LE THI HAI DUONG)")
                kor_name = st.text_input("한글 이름 (예: 레티하이두옹)")
                gender = st.selectbox("성별", ["여", "남"])
            with c2:
                birth = st.date_input("생년월일", datetime.date(2004, 1, 1))
                school = st.text_input("신청 학교", "건국대학교")
                dept = st.text_input("지원 학과", "경영학과")
                phone = st.text_input("전화번호", "010-0000-0000")
            with c3:
                email = st.text_input("이메일")
                receipt_date = st.date_input("원서 접수일")
                visa_date = st.date_input("비자 만료일")
                status = st.selectbox("진행 상태", ["접수 완료", "서류 확인중", "합격", "불합격", "캔슬"])
                
            if st.form_submit_button("학생 저장"):
                new_row = {
                    "id": len(st.session_state.students) + 1, "상담자": counselor_in, 
                    "원서접수일": str(receipt_date), "영문이름": eng_name, "한글이름": kor_name, 
                    "성별": gender, "생년월일": str(birth), "신청학교": school, 
                    "지원학과": dept, "비자유효기간": str(visa_date), "전화번호": phone, 
                    "이메일": email, "진행상태": status
                }
                st.session_state.students = pd.concat([st.session_state.students, pd.DataFrame([new_row])], ignore_index=True)
                st.success(f"{eng_name} 학생이 성공적으로 등록되었습니다!")
                st.rerun()

# TAB 3: 현황 확인
with tab3:
    st.subheader("📊 통합 매칭 리포트")
    st.write("### 🔗 거래내역 - 학생 연결 결과")
    st.table(st.session_state.transactions[["날짜", "입금자명", "입금액", "담당자", "매칭학생"]])

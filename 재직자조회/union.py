import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from datetime import date

st.set_page_config(page_title="금호고속 노조 시스템", layout="wide")

st.title("금호고속 노조 통합 시스템")

# 데이터 불러오기
df_emp = pd.read_excel("금호노조DB.xlsx", sheet_name="직원정보")
df_auth = pd.read_excel("금호노조DB.xlsx", sheet_name="권한관리")
df_route = pd.read_excel("금호노조DB.xlsx", sheet_name="노선코드")
df_log = pd.read_excel("금호노조DB.xlsx", sheet_name="승무일지")

# 공백 제거
df_emp.columns = df_emp.columns.str.strip()
df_auth.columns = df_auth.columns.str.strip()

# 로그인 상태
if "login" not in st.session_state:
    st.session_state.login = False

# 로그인 화면
if not st.session_state.login:

    st.subheader("노조 시스템 로그인")

    user_id = st.text_input("사용자 ID")

    if st.button("로그인"):

        user = df_auth[df_auth["사용자ID"].astype(str) == user_id]

        if len(user) == 0:
            st.error("등록되지 않은 사용자")
            st.stop()

        if user.iloc[0]["승인상태"] != "승인":
            st.warning("관리자 승인 대기")
            st.stop()

        st.session_state.login = True
        st.session_state.user = user_id
        st.rerun()

# 로그인 후 화면
if st.session_state.login:

    menu = st.sidebar.selectbox(
        "메뉴",
        ["직원조회", "승무일지 입력"]
    )

# 직원조회
    if menu == "직원조회":

        st.subheader("직원 조회")

        search = st.text_input("이름 검색")

        if search:

            result = df_emp[df_emp["이름"].astype(str).str.contains(search, case=False, na=False)]

            for i, row in result.iterrows():

                st.markdown(f"""
                ---
                이름 : {row['이름']}  
                사번 : {row['사번']}  
                부서 : {row['부서']}  
                📞 [전화걸기](tel:{row['전화번호']})
                """)

# 승무일지 입력
    if menu == "승무일지 입력":

        st.subheader("승무일지 입력")

        work_date = st.date_input("날짜", date.today())

        emp_id = st.text_input("사번")

        emp = df_emp[df_emp["사번"].astype(str) == emp_id]

        if len(emp) > 0:

            name = emp.iloc[0]["이름"]
            st.write("이름:", name)

        route_code = st.text_input("노선코드")

        route = df_route[df_route["노선코드"].astype(str) == route_code]

        if len(route) > 0:

            start = route.iloc[0]["출발지"]
            end = route.iloc[0]["도착지"]
            dist = route.iloc[0]["거리"]
            pay = route.iloc[0]["수당"]

            st.write("출발지:", start)
            st.write("도착지:", end)
            st.write("거리:", dist)
            st.write("수당:", pay)

        if st.button("저장"):

            new = pd.DataFrame({
                "날짜":[work_date],
                "사번":[emp_id],
                "이름":[name],
                "노선코드":[route_code],
                "출발지":[start],
                "도착지":[end],
                "거리":[dist],
                "수당":[pay]
            })

            df_log = pd.concat([df_log,new],ignore_index=True)

            with pd.ExcelWriter("금호노조DB.xlsx", engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:

                df_log.to_excel(writer, sheet_name="승무일지", index=False)

            st.success("저장 완료")

# 로그아웃
    if st.sidebar.button("로그아웃"):
        st.session_state.login=False
        st.rerun()
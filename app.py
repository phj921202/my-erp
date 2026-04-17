import plotly.express as px
import streamlit as st
import pandas as pd
import os
import hashlib
from datetime import datetime, timedelta
import calendar
from dateutil.relativedelta import relativedelta
import io

# [설정] 파일 정의
INV_FILE = "inventory.csv"      # 현재고
BOM_FILE = "recipe.csv"         # 레시피
USER_FILE = "users.csv"         # 계정
LOG_FILE = "production_log.csv" # 생산 및 입고 히스토리 (수불부용)

# 컬럼 정의
INV_COLUMNS = ["구분", "보관방법", "품목명", "거래처명", "중량(kg)", "수량(EA)", "입고일", "소비기한", "상태"]
BOM_COLUMNS = ["제품명", "원재료명", "배합비", "단위중량", "보관방법", "유지기간"]
USER_COLUMNS = ["아이디", "비밀번호", "상태"]
# 사진 양식 반영: 날짜, 원료명, 입고(kg), 사용량(kg), 제품명, 재고(kg)
LOG_COLUMNS = ["날짜", "원료명", "입고(kg)", "사용량(kg)", "제품명", "재고(kg)"]

# [초기화]
for f, cols in [(INV_FILE, INV_COLUMNS), (BOM_FILE, BOM_COLUMNS), (USER_FILE, USER_COLUMNS), (LOG_FILE, LOG_COLUMNS)]:
    if not os.path.exists(f):
        pd.DataFrame(columns=cols).to_csv(f, index=False, encoding='utf-8-sig')

def make_hashes(pw): return hashlib.sha256(str.encode(pw)).hexdigest()
def check_hashes(pw, hashed): return make_hashes(pw) == hashed

def calc_expiry(start_date, term):
    if term == "5일": end_date = start_date + timedelta(days=4)
    elif term == "6개월": end_date = start_date + relativedelta(months=6) - timedelta(days=1)
    elif term == "1년": end_date = start_date + relativedelta(years=1) - timedelta(days=1)
    elif term == "2년": end_date = start_date + relativedelta(years=2) - timedelta(days=1)
    else: end_date = start_date + timedelta(days=89)
    return end_date

def to_excel_single(df, sheet_name):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()

st.set_page_config(page_title="스마트 식품 ERP Pro", layout="wide")

if 'logged_in' not in st.session_state: st.session_state['logged_in'] = False
if 'user_role' not in st.session_state: st.session_state['user_role'] = None
if 'user_id' not in st.session_state: st.session_state['user_id'] = None
if 'bom_temp_list' not in st.session_state: st.session_state['bom_temp_list'] = []

# --- 로그인 / 회원가입 ---
if not st.session_state['logged_in']:
    st.title("🏭 스마트 식품 ERP 시스템")
    t_log, t_join = st.tabs(["로그인", "회원가입"])
    with t_join:
        with st.form("join"):
            new_id, new_pw = st.text_input("아이디"), st.text_input("비밀번호", type='password')
            if st.form_submit_button("가입 신청"):
                u_df = pd.read_csv(USER_FILE)
                role = "관리자" if u_df.empty else "대기"
                pd.concat([u_df, pd.DataFrame([[new_id, make_hashes(new_pw), role]], columns=USER_COLUMNS)]).to_csv(USER_FILE, index=False, encoding='utf-8-sig')
                st.success(f"신청 완료 ({role})")
    with t_log:
        with st.form("login"):
            uid, upw = st.text_input("아이디"), st.text_input("비밀번호", type='password')
            if st.form_submit_button("로그인"):
                u_df = pd.read_csv(USER_FILE)
                user_data = u_df[u_df['아이디'] == uid]
                if not user_data.empty and check_hashes(upw, user_data.iloc[0]['비밀번호']):
                    if user_data.iloc[0]['상태'] == "대기": st.warning("승인 대기")
                    else:
                        st.session_state.update({'logged_in': True, 'user_role': user_data.iloc[0]['상태'], 'user_id': uid})
                        st.rerun()
                else: st.error("로그인 실패")

# --- 메인 ERP ---
else:
    st.sidebar.title(f"👤 {st.session_state['user_id']}님")
    if st.sidebar.button("로그아웃"):
        for k in ['logged_in', 'user_id', 'user_role']: st.session_state[k] = None
        st.rerun()

    menu = st.sidebar.radio("메뉴 이동", ["홈(대시보드)", "재고관리", "BOM 설정", "생산관리", "품질관리", "데이터 내보내기"])

    # 1. 홈(대시보드)
    if menu == "홈(대시보드)":
        st.title("🏛️ 생산 및 수불 관제 센터")
        df = pd.read_csv(INV_FILE)
        log_df = pd.read_csv(LOG_FILE)
        
        tab_cal, tab_log, tab_subul = st.tabs(["📅 생산 캘린더", "📜 월간 생산일지", "📊 원료 수불부(사진양식)"])
        
        with tab_cal:
            if not df.empty:
                df['입고일'] = pd.to_datetime(df['입고일'])
                fin_df = df[df['구분'] == "완제품"].copy()
                if not fin_df.empty:
                    month_list = sorted(fin_df['입고일'].dt.strftime('%Y-%m').unique(), reverse=True)
                    sel_month = st.selectbox("조회 월", month_list, key="cal_m")
                    sel_date = datetime.strptime(sel_month, '%Y-%m')
                    cal = calendar.Calendar(firstweekday=6)
                    month_days = cal.monthdayscalendar(sel_date.year, sel_date.month)
                    cols_h = st.columns(7)
                    for i, day_name in enumerate(["일", "월", "화", "수", "목", "금", "토"]):
                        cols_h[i].markdown(f"<p style='text-align:center; font-weight:bold; background-color:#f0f2f6; padding:5px;'>{day_name}</p>", unsafe_allow_html=True)
                    for week in month_days:
                        cols = st.columns(7)
                        for i, day in enumerate(week):
                            if day != 0:
                                d_str = f"{sel_month}-{day:02d}"
                                d_prod = fin_df[fin_df['입고일'].dt.strftime('%Y-%m-%d') == d_str]
                                cell = f"<div style='border:1px solid #ddd; padding:5px; height:120px; overflow-y:auto; font-size:11px;'><b>{day}</b><br>"
                                for _, p in d_prod.iterrows():
                                    cell += f"<span style='color:#007bff;'>• {p['품목명'].replace('★','')}: {int(p['수량(EA)'])}EA</span><br>"
                                cols[i].markdown(cell + "</div>", unsafe_allow_html=True)
            else: st.info("데이터가 없습니다.")

        with tab_log:
            st.subheader("🗓️ 월간 완제품 생산 기록")
            if not df.empty:
                prod_log = df[df['구분'] == "완제품"][["입고일", "보관방법", "품목명", "중량(kg)", "수량(EA)", "소비기한"]].copy()
                prod_log['입고일'] = pd.to_datetime(prod_log['입고일'])
                m_list = sorted(prod_log['입고일'].dt.strftime('%Y-%m').unique(), reverse=True)
                if m_list:
                    s_m = st.selectbox("생산일지 월 선택", m_list)
                    display_log = prod_log[prod_log['입고일'].dt.strftime('%Y-%m') == s_m]
                    st.dataframe(display_log, use_container_width=True)

        with tab_subul:
            st.subheader("📑 원료 수불 명세 (사진 양식 반영)")
            if not log_df.empty:
                log_df['날짜'] = pd.to_datetime(log_df['날짜'])
                raw_names = log_df['원료명'].unique()
                sel_raw = st.selectbox("원료 선택", raw_names)
                sel_m_subul = st.selectbox("수불 월 선택", sorted(log_df['날짜'].dt.strftime('%Y-%m').unique(), reverse=True))
                
                display_subul = log_df[(log_df['원료명'] == sel_raw) & (log_df['날짜'].dt.strftime('%Y-%m') == sel_m_subul)]
                st.table(display_subul) # 사진과 유사한 고정 양식
            else:
                st.info("기록된 수불 내역이 없습니다. 원료 입고나 제품 생산을 진행해 주세요.")

    # 2. 재고관리 (입고 시 수불부 로그 기록 추가)
    elif menu == "재고관리":
        st.title("📦 재고 관리")
        df = pd.read_csv(INV_FILE)
        t1, t2 = st.tabs(["원재료", "완제품"])
        with t1:
            with st.expander("➕ 새 원재료 입고"):
                with st.form("raw_in"):
                    c = st.columns(6)
                    stg = c[0].selectbox("보관", ["냉장", "냉동", "상온"])
                    n, v, w = c[1].text_input("원재료명"), c[2].text_input("거래처"), c[3].number_input("중량(kg)", 0.1)
                    i, e = c[4].date_input("입고일"), c[5].date_input("소비기한")
                    if st.form_submit_button("등록"):
                        # 재고 추가
                        new = pd.DataFrame([["원재료", stg, n, v, w, 0, i, e, "대기"]], columns=INV_COLUMNS)
                        pd.concat([df, new]).to_csv(INV_FILE, index=False, encoding='utf-8-sig')
                        # 수불 로그 기록 (입고)
                        log_df = pd.read_csv(LOG_FILE)
                        current_total = df[df['품목명'] == n]['중량(kg)'].sum() + w
                        new_log = pd.DataFrame([[i, n, w, 0, "입고", current_total]], columns=LOG_COLUMNS)
                        pd.concat([log_df, new_log]).to_csv(LOG_FILE, index=False, encoding='utf-8-sig')
                        st.rerun()
            st.dataframe(df[df['구분'] == "원재료"], use_container_width=True)

        with t2:
            st.dataframe(df[df['구분'] == "완제품"], use_container_width=True)

    # 3. BOM 설정 (기존과 동일)
    elif menu == "BOM 설정":
        st.title("⚙️ 레시피 마스터")
        inv_df = pd.read_csv(INV_FILE)
        raw_list = inv_df[inv_df['구분']=="원재료"]['품목명'].unique().tolist()
        with st.form("bom"):
            c = st.columns(4)
            p_n, u_w = c[0].text_input("제품명"), c[1].number_input("단위중량(kg)", 0.001, format="%.3f")
            s_t, e_r = c[2].selectbox("보관", ["냉장", "냉동", "레토르트"]), c[3].selectbox("기한", ["5일", "6개월", "1년", "2년"])
            st.divider()
            cc = st.columns([3, 1])
            sel = cc[0].selectbox("원료", ["직접"] + raw_list); r_i = cc[0].text_input("직접입력") if sel == "직접" else sel
            rat = cc[1].number_input("비율(%)", 0.0, 100.0)
            if st.form_submit_button("추가"): st.session_state['bom_temp_list'].append({"원재료명": r_i, "배합비": rat})
        if st.session_state['bom_temp_list']:
            st.table(pd.DataFrame(st.session_state['bom_temp_list']))
            if st.button("저장"):
                b_df = pd.read_csv(BOM_FILE)
                for i in st.session_state['bom_temp_list']:
                    b_df = pd.concat([b_df, pd.DataFrame([[p_n, i['원재료명'], i['배합비'], u_w, s_t, e_r]], columns=BOM_COLUMNS)])
                b_df.to_csv(BOM_FILE, index=False, encoding='utf-8-sig'); st.session_state['bom_temp_list'] = []; st.rerun()

    # 4. 생산관리 (수불부 로그 기록 추가)
    elif menu == "생산관리":
        st.title("🚀 생산 실행")
        i_df = pd.read_csv(INV_FILE); b_df = pd.read_csv(BOM_FILE); l_df = pd.read_csv(LOG_FILE)
        t_p = st.selectbox("제품", b_df["제품명"].unique())
        if t_p:
            p_i = b_df[b_df["제품명"] == t_p].iloc[0]
            c = st.columns(2)
            p_date = c[0].date_input("생산 일자", datetime.now().date())
            t_w = c[1].number_input("목표중량(kg)", 1.0)
            recipe = b_df[b_df["제품명"] == t_p]
            if st.button("생산 시작"):
                for _, r in recipe.iterrows():
                    need = t_w * (r['배합비'] / 100)
                    # 수불부 기록 (사용)
                    remain = i_df[i_df['품목명'] == r['원재료명']]['중량(kg)'].sum() - need
                    new_log = pd.DataFrame([[p_date, r['원재료명'], 0, need, t_p, remain]], columns=LOG_COLUMNS)
                    l_df = pd.concat([l_df, new_log])
                    # 재고 차감
                    idxs = i_df[(i_df['품목명']==r['원재료명']) & (i_df['상태']=='합격')].index
                    for idx in idxs:
                        if need <= 0: break
                        curr = i_df.at[idx, '중량(kg)']
                        if curr >= need: i_df.at[idx, '중량(kg)'] -= need; need = 0
                        else: need -= curr; i_df.at[idx, '중량(kg)'] = 0
                exp = calc_expiry(p_date, p_i['유지기간'])
                new_p = pd.DataFrame([["완제품", p_i['보관방법'], f"★{t_p}", "자사", t_w, int(t_w/p_i['단위중량']), p_date, exp, "대기"]], columns=INV_COLUMNS)
                pd.concat([i_df[i_df['중량(kg)']>0], new_p]).to_csv(INV_FILE, index=False, encoding='utf-8-sig')
                l_df.to_csv(LOG_FILE, index=False, encoding='utf-8-sig'); st.balloons(); st.rerun()

    # 5. 품질관리
    elif menu == "품질관리":
        st.title("🔍 품질 승인")
        i_df = pd.read_csv(INV_FILE)
        pending = i_df[i_df['상태'] == "대기"]
        for idx, row in pending.iterrows():
            with st.expander(f"{row['품목명']} ({row['중량(kg)']}kg)"):
                c = st.columns(3)
                if c[0].button("합격", key=f"y{idx}"): i_df.at[idx, '상태'] = "합격"; i_df.to_csv(INV_FILE, index=False, encoding='utf-8-sig'); st.rerun()
                if c[1].button("불합격", key=f"n{idx}"): i_df.at[idx, '상태'] = "불합격"; i_df.to_csv(INV_FILE, index=False, encoding='utf-8-sig'); st.rerun()
                if c[2].button("삭제", key=f"d{idx}"): i_df.drop(idx).to_csv(INV_FILE, index=False, encoding='utf-8-sig'); st.rerun()

    # 6. 데이터 내보내기 (월간 구분 필터 추가)
    elif menu == "데이터 내보내기":
        st.title("📥 월간 장부 추출")
        l_df = pd.read_csv(LOG_FILE)
        i_df = pd.read_csv(INV_FILE)
        
        l_df['날짜'] = pd.to_datetime(l_df['날짜'])
        months = sorted(l_df['날짜'].dt.strftime('%Y-%m').unique(), reverse=True)
        sel_m = st.selectbox("추출할 월 선택", months)
        
        c1, c2 = st.columns(2)
        with c1:
            st.subheader("📜 월간 생산일지")
            m_log = i_df[(i_df['구분'] == "완제품") & (pd.to_datetime(i_df['입고일']).dt.strftime('%Y-%m') == sel_m)]
            st.download_button("엑셀 다운로드", to_excel_single(m_log, '생산일지'), f"생산일지_{sel_m}.xlsx")
        with c2:
            st.subheader("📊 월간 원료수불부")
            m_subul = l_df[l_df['날짜'].dt.strftime('%Y-%m') == sel_m]
            st.download_button("엑셀 다운로드", to_excel_single(m_subul, '수불부'), f"원료수불부_{sel_m}.xlsx")
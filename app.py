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
INV_FILE = "inventory.csv"
BOM_FILE = "recipe.csv"
USER_FILE = "users.csv"
LOG_FILE = "production_log.csv"
CHAT_FILE = "chat_log.csv"

# 컬럼 정의
INV_COLUMNS = ["구분", "보관방법", "품목명", "거래처명", "중량(kg)", "수량(EA)", "입고일", "소비기한", "상태"]
BOM_COLUMNS = ["제품명", "원재료명", "배합비", "단위중량", "보관방법", "유지기간"]
USER_COLUMNS = ["아이디", "비밀번호", "상태"]
LOG_COLUMNS = ["날짜", "원료명", "입고(kg)", "사용량(kg)", "제품명", "재고(kg)"]
CHAT_COLUMNS = ["시간", "보낸사람", "받는사람", "메시지"]

# [초기화] 파일 생성
for f, cols in [(INV_FILE, INV_COLUMNS), (BOM_FILE, BOM_COLUMNS), (USER_FILE, USER_COLUMNS), (LOG_FILE, LOG_COLUMNS), (CHAT_FILE, CHAT_COLUMNS)]:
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
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return output.getvalue()

# --- 앱 설정 ---
st.set_page_config(page_title="사랑밭 ERP Pro", layout="wide")

# 세션 상태 강제 유지
if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False
if 'user_id' not in st.session_state:
    st.session_state.user_id = None
if 'bom_temp_list' not in st.session_state:
    st.session_state.bom_temp_list = []

# --- 로그인 화면 ---
if not st.session_state.logged_in:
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
                    if user_data.iloc[0]['상태'] == "대기":
                        st.warning("승인 대기 중입니다.")
                    else:
                        st.session_state.logged_in = True
                        st.session_state.user_id = uid
                        st.rerun()
                else: st.error("아이디 또는 비밀번호가 틀렸습니다.")

# --- 메인 ERP 서비스 ---
else:
    st.sidebar.title(f"👤 {st.session_state.user_id}님")
    if st.sidebar.button("로그아웃"):
        st.session_state.logged_in = False
        st.session_state.user_id = None
        st.rerun()

    menu = st.sidebar.radio("메뉴 이동", ["홈(대시보드)", "재고관리", "BOM 설정", "생산관리", "품질관리", "업무채팅", "데이터 내보내기"])

    # 1. 홈(대시보드)
    if menu == "홈(대시보드)":
        st.title("🏛️ 생산 및 수불 관제 센터")
        df = pd.read_csv(INV_FILE)
        tab_cal, tab_log = st.tabs(["📅 생산 캘린더", "📜 실시간 생산 현황"])
        with tab_cal:
            if not df.empty:
                df['입고일'] = pd.to_datetime(df['입고일'])
                fin_df = df[df['구분'] == "완제품"].copy()
                if not fin_df.empty:
                    m_list = sorted(fin_df['입고일'].dt.strftime('%Y-%m').unique(), reverse=True)
                    sel_m = st.selectbox("조회 월 선택", m_list)
                    sel_d = datetime.strptime(sel_m, '%Y-%m')
                    cal = calendar.Calendar(firstweekday=6)
                    for week in cal.monthdayscalendar(sel_d.year, sel_d.month):
                        cols = st.columns(7)
                        for i, day in enumerate(week):
                            if day != 0:
                                d_str = f"{sel_m}-{day:02d}"
                                d_p = fin_df[fin_df['입고일'].dt.strftime('%Y-%m-%d') == d_str]
                                cell = f"<div style='border:1px solid #ddd; padding:5px; height:100px; overflow-y:auto;'><b style='font-size:14px;'>{day}</b><br>"
                                for _, p in d_p.iterrows():
                                    name = p['품목명'].replace("★", "")
                                    cell += f"<small style='color:blue;'>•{name}</small><br>"
                                cols[i].markdown(cell + "</div>", unsafe_allow_html=True)
                else: st.info("생산 실적이 없습니다.")

    # 2. 재고관리
    elif menu == "재고관리":
        st.title("📦 재고 현황 관리")
        df = pd.read_csv(INV_FILE)
        t1, t2 = st.tabs(["원재료 재고", "완제품 재고"])
        with t1:
            with st.expander("➕ 새 원재료 입고 등록"):
                with st.form("raw_in", clear_on_submit=True):
                    c = st.columns(6)
                    stg = c[0].selectbox("보관", ["냉장", "냉동", "상온"])
                    n, v, w = c[1].text_input("원재료명"), c[2].text_input("거래처"), c[3].number_input("중량(kg)", 0.0)
                    i, e = c[4].date_input("입고일"), c[5].date_input("소비기한")
                    if st.form_submit_button("등록"):
                        if n and w > 0:
                            new_inv = pd.DataFrame([["원재료", stg, n, v, w, 0, i, e, "대기"]], columns=INV_COLUMNS)
                            pd.concat([df, new_inv]).to_csv(INV_FILE, index=False, encoding='utf-8-sig')
                            # 수불 로그
                            l_df = pd.read_csv(LOG_FILE)
                            new_log = pd.DataFrame([[i, n, w, 0, "입고", df[df['품목명']==n]['중량(kg)'].sum()+w]], columns=LOG_COLUMNS)
                            pd.concat([l_df, new_log]).to_csv(LOG_FILE, index=False, encoding='utf-8-sig')
                            st.success(f"{n} 등록 완료"); st.rerun()
            st.dataframe(df[df['구분'] == "원재료"], use_container_width=True)

    # 3. BOM 설정 (문제 해결: 표시 안 되는 문제 수정)
    elif menu == "BOM 설정":
        st.title("⚙️ 레시피(BOM) 마스터 설정")
        inv_df = pd.read_csv(INV_FILE)
        raw_list = inv_df[inv_df['구분']=="원재료"]['품목명'].unique().tolist()
        
        with st.form("bom_reg"):
            st.subheader("새 레시피 등록")
            c1, c2 = st.columns(2)
            p_name = c1.text_input("제품명(완제품)")
            u_weight = c2.number_input("단위 중량(kg)", 0.001, format="%.3f")
            c3, c4 = st.columns(2)
            stg_type = c3.selectbox("보관방법", ["냉장", "냉동", "레토르트"])
            term_type = c4.selectbox("소비기한 규칙", ["5일", "6개월", "1년", "2년"])
            
            st.divider()
            st.write("원재료 배합 비율 입력")
            cc1, cc2 = st.columns([3, 1])
            sel_raw = cc1.selectbox("원재료 선택", ["직접 입력"] + raw_list)
            input_raw = cc1.text_input("원재료 직접입력 (목록에 없을 때)") if sel_raw == "직접 입력" else sel_raw
            raw_ratio = cc2.number_input("배합비(%)", 0.0, 100.0)
            
            if st.form_submit_button("원재료 추가"):
                if input_raw and raw_ratio > 0:
                    st.session_state.bom_temp_list.append({"원재료명": input_raw, "배합비": raw_ratio})
                    st.success(f"{input_raw} 추가됨")
        
        if st.session_state.bom_temp_list:
            st.write("### 현재 입력 중인 레시피")
            st.table(pd.DataFrame(st.session_state.bom_temp_list))
            if st.button("레시피 최종 저장"):
                if sum(item['배합비'] for item in st.session_state.bom_temp_list) < 99.9:
                    st.error("배합비 합계가 100%여야 합니다.")
                else:
                    b_df = pd.read_csv(BOM_FILE)
                    for item in st.session_state.bom_temp_list:
                        new_row = pd.DataFrame([[p_name, item['원재료명'], item['배합비'], u_weight, stg_type, term_type]], columns=BOM_COLUMNS)
                        b_df = pd.concat([b_df, new_row])
                    b_df.to_csv(BOM_FILE, index=False, encoding='utf-8-sig')
                    st.session_state.bom_temp_list = []
                    st.success("레시피 저장 완료!"); st.rerun()
        
        st.divider()
        st.subheader("등록된 레시피 목록")
        existing_bom = pd.read_csv(BOM_FILE)
        if not existing_bom.empty:
            for p in existing_bom['제품명'].unique():
                with st.expander(f"📦 {p} 레시피"):
                    st.table(existing_bom[existing_bom['제품명'] == p])
                    if st.button(f"{p} 레시피 삭제", key=f"del_{p}"):
                        existing_bom[existing_bom['제품명'] != p].to_csv(BOM_FILE, index=False, encoding='utf-8-sig')
                        st.rerun()
        else: st.info("등록된 레시피가 없습니다.")

    # 4~7 (생산관리, 품질관리, 채팅, 내보내기 로직 동일하게 유지)
    elif menu == "생산관리":
        st.title("🚀 생산 계획 실행")
        i_df = pd.read_csv(INV_FILE); b_df = pd.read_csv(BOM_FILE); l_df = pd.read_csv(LOG_FILE)
        targets = b_df["제품명"].unique()
        if len(targets) == 0: st.warning("먼저 BOM 설정에서 제품을 등록하세요.")
        else:
            t_p = st.selectbox("생산할 제품 선택", targets)
            p_i = b_df[b_df["제품명"] == t_p].iloc[0]
            c = st.columns(2)
            p_date = c[0].date_input("생산 일자(수불부 날짜)", datetime.now().date())
            t_w = c[1].number_input("생산 목표 중량(kg)", 1.0)
            if st.button("생산 시작 (재고 자동 차감)"):
                recipe = b_df[b_df["제품명"] == t_p]
                can_prod = True
                for _, r in recipe.iterrows():
                    need = t_w * (r['배합비'] / 100)
                    if i_df[(i_df['품목명']==r['원재료명']) & (i_df['상태']=='합격')]['중량(kg)'].sum() < need:
                        st.error(f"{r['원재료명']} 재고 부족"); can_prod = False
                if can_prod:
                    for _, r in recipe.iterrows():
                        need = t_w * (r['배합비'] / 100)
                        # 수불 로그
                        new_log = pd.DataFrame([[p_date, r['원재료명'], 0, need, t_p, i_df[i_df['품목명']==r['원재료명']]['중량(kg)'].sum()-need]], columns=LOG_COLUMNS)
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

    elif menu == "품질관리":
        st.title("🔍 품질 승인 관리")
        i_df = pd.read_csv(INV_FILE)
        pending = i_df[i_df['상태'] == "대기"]
        if pending.empty: st.info("대기 중인 품목이 없습니다.")
        for idx, row in pending.iterrows():
            with st.expander(f"📦 {row['품목명']} ({row['중량(kg)']}kg / {row['입고일']})"):
                c1, c2 = st.columns(2)
                if c1.button("✅ 합격 승인", key=f"y{idx}"): i_df.at[idx, '상태'] = "합격"; i_df.to_csv(INV_FILE, index=False, encoding='utf-8-sig'); st.rerun()
                if c2.button("🗑️ 삭제/폐기", key=f"d{idx}"): i_df.drop(idx).to_csv(INV_FILE, index=False, encoding='utf-8-sig'); st.rerun()

    elif menu == "업무채팅":
        st.title("💬 1:1 업무 소통방")
        u_df = pd.read_csv(USER_FILE)
        others = u_df[u_df['아이디'] != st.session_state.user_id]['아이디'].tolist()
        if not others: st.info("다른 사용자가 없습니다.")
        else:
            target = st.selectbox("대화 상대", others)
            c_df = pd.read_csv(CHAT_FILE)
            relevant = c_df[((c_df['보낸사람']==st.session_state.user_id) & (c_df['받는사람']==target)) | ((c_df['보낸사람']==target) & (c_df['받는사람']==st.session_state.user_id))]
            chat_box = st.container(height=300)
            for _, r in relevant.iterrows():
                chat_box.write(f"**{r['보낸사람']}**: {r['메시지']} ({r['시간']})")
            with st.form("chat_f", clear_on_submit=True):
                m = st.text_input("메시지")
                if st.form_submit_button("전송"):
                    if m:
                        new_m = pd.DataFrame([[datetime.now().strftime('%m-%d %H:%M'), st.session_state.user_id, target, m]], columns=CHAT_COLUMNS)
                        pd.concat([c_df, new_m]).to_csv(CHAT_FILE, index=False, encoding='utf-8-sig'); st.rerun()

    elif menu == "데이터 내보내기":
        st.title("📥 월간 데이터 추출")
        l_df = pd.read_csv(LOG_FILE); i_df = pd.read_csv(INV_FILE)
        c1, c2 = st.columns(2)
        c1.download_button("📜 생산일지(Excel)", to_excel_single(i_df[i_df['구분']=="완제품"], '일지'), "생산일지.xlsx")
        c2.download_button("📊 원료수불부(Excel)", to_excel_single(l_df, '수불부'), "원료수불부.xlsx")

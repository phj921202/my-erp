import streamlit as st
import pandas as pd
import os
import hashlib
from datetime import datetime, timedelta
import calendar
from dateutil.relativedelta import relativedelta
import io

# 1. [설정] 모든 DB 파일 및 컬럼 정의
FILES = {
    "inventory.csv": ["구분", "보관방법", "품목명", "거래처명", "중량(kg)", "수량(EA)", "입고일", "소비기한", "상태"],
    "recipe.csv": ["제품명", "원재료명", "배합비", "단위중량", "보관방법", "유지기간"],
    "users.csv": ["아이디", "비밀번호", "상태"],
    "production_log.csv": ["날짜", "원료명", "입고(kg)", "사용량(kg)", "제품명", "재고(kg)"],
    "chat_log.csv": ["시간", "보낸사람", "받는사람", "메시지"],
    "orders.csv": ["날짜", "구분", "거래처", "품목", "수량/중량", "단가", "합계금액", "결제상태"],
    "clients.csv": ["거래처명", "담당자", "연락처", "계산서메일", "주소", "비고"]
}

# 파일 자동 생성
for f, cols in FILES.items():
    if not os.path.exists(f):
        pd.DataFrame(columns=cols).to_csv(f, index=False, encoding='utf-8-sig')

# 2. [유틸리티 함수]
def make_hashes(pw): return hashlib.sha256(str.encode(pw)).hexdigest()
def check_hashes(pw, hashed): return make_hashes(pw) == hashed
def calc_expiry(start_date, term):
    if term == "5일": return start_date + timedelta(days=4)
    elif term == "6개월": return start_date + relativedelta(months=6) - timedelta(days=1)
    elif term == "1년": return start_date + relativedelta(years=1) - timedelta(days=1)
    elif term == "2년": return start_date + relativedelta(years=2) - timedelta(days=1)
    return start_date + timedelta(days=89)
def to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False)
    return output.getvalue()

# 3. [앱 설정 및 세션 유지]
st.set_page_config(page_title="사랑밭 ERP Pro v4.0", layout="wide")
if 'is_auth' not in st.session_state: st.session_state.is_auth = False
if 'auth_user' not in st.session_state: st.session_state.auth_user = None
if 'bom_temp_list' not in st.session_state: st.session_state.bom_temp_list = []

# --- 로그인 / 회원가입 ---
if not st.session_state.is_auth:
    st.title("🏭 사랑밭 스마트 ERP 시스템")
    t1, t2 = st.tabs(["로그인", "회원가입"])
    with t1:
        with st.form("l_f"):
            uid = st.text_input("아이디")
            upw = st.text_input("비밀번호", type='password')
            if st.form_submit_button("접속"):
                u_df = pd.read_csv("users.csv")
                target = u_df[u_df['아이디'] == uid]
                if not target.empty and check_hashes(upw, target.iloc[0]['비밀번호']):
                    if target.iloc[0]['상태'] == "대기": st.warning("관리자 승인을 기다려주세요.")
                    else:
                        st.session_state.is_auth, st.session_state.auth_user = True, uid
                        st.rerun()
                else: st.error("정보가 일치하지 않습니다.")
    with t2:
        with st.form("j_f"):
            nj, np = st.text_input("새 아이디"), st.text_input("새 비밀번호", type='password')
            if st.form_submit_button("가입신청"):
                u_df = pd.read_csv("users.csv")
                role = "관리자" if u_df.empty else "대기"
                pd.concat([u_df, pd.DataFrame([[nj, make_hashes(np), role]], columns=FILES["users.csv"])]).to_csv("users.csv", index=False, encoding='utf-8-sig')
                st.success(f"가입 신청 완료! (현재 상태: {role})")

# --- 메인 시스템 ---
else:
    u_df = pd.read_csv("users.csv")
    user_role = u_df[u_df['아이디'] == st.session_state.auth_user].iloc[0]['상태']
    
    st.sidebar.title(f"👤 {st.session_state.auth_user}님 ({user_role})")
    if st.sidebar.button("로그아웃"):
        st.session_state.is_auth = False
        st.rerun()

    menu_list = ["🏠 홈(대시보드)", "🤝 거래처관리", "📦 재고관리", "⚙️ BOM 설정", "🏭 생산관리", "💰 영업/구매관리", "📝 회계현황", "🔍 품질승인", "💬 업무채팅", "📥 데이터 내보내기"]
    if user_role == "관리자": menu_list.insert(1, "👤 사용자 승인")
    
    menu = st.sidebar.radio("메뉴 이동", menu_list)

    # 1. 홈(대시보드) & 원료수불부
    if menu == "🏠 홈(대시보드)":
        st.title("🏛️ 생산 및 수불 관제 센터")
        inv_df = pd.read_csv("inventory.csv")
        log_df = pd.read_csv("production_log.csv")
        tab1, tab2 = st.tabs(["📅 생산 캘린더", "📜 원료 수불 상세내역"])
        with tab1:
            if not inv_df.empty:
                inv_df['입고일'] = pd.to_datetime(inv_df['입고일'])
                f_df = inv_df[inv_df['구분'] == "완제품"].copy()
                if not f_df.empty:
                    m_list = sorted(f_df['입고일'].dt.strftime('%Y-%m').unique(), reverse=True)
                    sel_m = st.selectbox("조회 월", m_list)
                    sel_d = datetime.strptime(sel_m, '%Y-%m')
                    for week in calendar.Calendar(firstweekday=6).monthdayscalendar(sel_d.year, sel_d.month):
                        cols = st.columns(7)
                        for i, day in enumerate(week):
                            if day != 0:
                                d_str = f"{sel_m}-{day:02d}"
                                d_p = f_df[f_df['입고일'].dt.strftime('%Y-%m-%d') == d_str]
                                cell = f"<div style='border:1px solid #ddd; padding:5px; height:90px; overflow-y:auto;'><b>{day}</b><br>"
                                for _, p in d_p.iterrows(): cell += f"<small style='color:blue;'>•{p['품목명'][1:]}</small><br>"
                                cols[i].markdown(cell + "</div>", unsafe_allow_html=True)
        with tab2:
            st.subheader("원재료 수불 로그")
            st.dataframe(log_df.sort_values("날짜", ascending=False), use_container_width=True)

    # 2. 사용자 승인 (관리자 전용)
    elif menu == "👤 사용자 승인":
        st.title("👤 사용자 승인 및 관리")
        pending = u_df[u_df['상태'] == "대기"]
        if pending.empty: st.info("승인 대기자가 없습니다.")
        else:
            for idx, row in pending.iterrows():
                c1, c2 = st.columns([3, 1])
                c1.write(f"**아이디:** {row['아이디']}")
                if c2.button("승인하기", key=idx):
                    u_df.at[idx, '상태'] = "관리자"
                    u_df.to_csv("users.csv", index=False, encoding='utf-8-sig')
                    st.rerun()

    # 3. 거래처관리
    elif menu == "🤝 거래처관리":
        st.title("🤝 거래처 마스터")
        c_df = pd.read_csv("clients.csv")
        with st.form("c_f", clear_on_submit=True):
            cn, cm, cp = st.text_input("거래처명"), st.text_input("담당자"), st.text_input("연락처")
            if st.form_submit_button("거래처 등록"):
                pd.concat([c_df, pd.DataFrame([[cn, cm, cp, "", "", ""]], columns=FILES["clients.csv"])]).to_csv("clients.csv", index=False, encoding='utf-8-sig')
                st.rerun()
        st.dataframe(c_df, use_container_width=True)

    # 4. 재고관리
    elif menu == "📦 재고관리":
        st.title("📦 재고 현황")
        i_df = pd.read_csv("inventory.csv"); c_list = pd.read_csv("clients.csv")['거래처명'].tolist()
        with st.expander("📥 원재료 입고"):
            with st.form("i_f"):
                n, v, w = st.text_input("품목명"), st.selectbox("거래처", c_list if c_list else ["없음"]), st.number_input("중량(kg)", 0.0)
                if st.form_submit_button("입고 등록"):
                    pd.concat([i_df, pd.DataFrame([["원재료", "냉장", n, v, w, 0, datetime.now().date(), "", "대기"]], columns=FILES["inventory.csv"])]).to_csv("inventory.csv", index=False, encoding='utf-8-sig')
                    st.rerun()
        st.dataframe(i_df, use_container_width=True)

    # 5. BOM 설정 (수정 가능 로직)
    elif menu == "⚙️ BOM 설정":
        st.title("⚙️ 레시피 배합비 설정")
        b_df = pd.read_csv("recipe.csv")
        with st.form("b_f"):
            p_n = st.selectbox("제품", ["신규"] + list(b_df['제품명'].unique()))
            p_name = st.text_input("직접입력") if p_n == "신규" else p_n
            r_n, r_r = st.text_input("원재료명"), st.number_input("배합비(%)", 0.0)
            if st.form_submit_button("저장/수정"):
                b_df = b_df[~((b_df['제품명']==p_name) & (b_df['원재료명']==r_n))] # 기존 값 삭제(수정)
                pd.concat([b_df, pd.DataFrame([[p_name, r_n, r_r, 0.5, "냉장", "1년"]], columns=FILES["recipe.csv"])]).to_csv("recipe.csv", index=False, encoding='utf-8-sig'); st.rerun()
        st.dataframe(b_df, use_container_width=True)

    # 6. 생산관리 (차감 로직)
    elif menu == "🏭 생산관리":
        st.title("🏭 생산 실행")
        b_df = pd.read_csv("recipe.csv"); i_df = pd.read_csv("inventory.csv"); l_df = pd.read_csv("production_log.csv")
        t_p = st.selectbox("제품선택", b_df['제품명'].unique())
        if t_p:
            p_date = st.date_input("생산일")
            t_w = st.number_input("생산량(kg)", 1.0)
            if st.button("생산 시작"):
                recipe = b_df[b_df['제품명'] == t_p]
                for _, r in recipe.iterrows():
                    need = t_w * (r['배합비']/100)
                    rem = i_df[i_df['품목명']==r['원재료명']]['중량(kg)'].sum() - need
                    pd.concat([l_df, pd.DataFrame([[p_date, r['원재료명'], 0, need, t_p, rem]], columns=FILES["production_log.csv"])]).to_csv("production_log.csv", index=False, encoding='utf-8-sig')
                    # 재고 차감
                    idxs = i_df[(i_df['품목명']==r['원재료명']) & (i_df['상태']=='합격')].index
                    for idx in idxs:
                        if need <= 0: break
                        curr = i_df.at[idx, '중량(kg)']
                        if curr >= need: i_df.at[idx, '중량(kg)'] -= need; need = 0
                        else: need -= curr; i_df.at[idx, '중량(kg)'] = 0
                pd.concat([i_df, pd.DataFrame([["완제품", "냉장", f"★{t_p}", "자사", t_w, int(t_w/0.5), p_date, "", "대기"]], columns=FILES["inventory.csv"])]).to_csv("inventory.csv", index=False, encoding='utf-8-sig')
                st.success("생산 완료!"); st.rerun()

    # 7. 영업/구매
    elif menu == "💰 영업/구매관리":
        st.title("💰 매입/매출 전표")
        o_df = pd.read_csv("orders.csv"); c_list = pd.read_csv("clients.csv")['거래처명'].tolist()
        with st.form("o_f"):
            tp = st.selectbox("구분", ["매출(판매)", "매입(구매)"])
            cl = st.selectbox("거래처", c_list)
            it, pr, qt = st.text_input("품목"), st.number_input("단가", 0), st.number_input("수량", 0.0)
            if st.form_submit_button("전표 저장"):
                pd.concat([o_df, pd.DataFrame([[datetime.now().date(), tp, cl, it, qt, pr, qt*pr, "미결제"]], columns=FILES["orders.csv"])]).to_csv("orders.csv", index=False, encoding='utf-8-sig'); st.rerun()
        st.dataframe(o_df, use_container_width=True)

    # 8. 회계현황
    elif menu == "📝 회계현황":
        st.title("📝 미수금 및 정산")
        o_df = pd.read_csv("orders.csv")
        st.metric("미결제 합계", f"{o_df[o_df['결제상태']=='미결제']['합계금액'].sum():,}")
        st.dataframe(o_df)

    # 9. 품질승인
    elif menu == "🔍 품질승인":
        st.title("🔍 품질 승인 관리")
        i_df = pd.read_csv("inventory.csv")
        pending = i_df[i_df['상태'] == "대기"]
        for idx, row in pending.iterrows():
            if st.button(f"✅ {row['품목명']} ({row['입고일']}) 승인", key=idx):
                i_df.at[idx, '상태'] = "합격"; i_df.to_csv("inventory.csv", index=False, encoding='utf-8-sig'); st.rerun()

    # 10. 업무채팅
    elif menu == "💬 업무채팅":
        st.title("💬 사내 메신저")
        c_df = pd.read_csv("chat_log.csv")
        target = st.selectbox("대화상대", u_df[u_df['아이디']!=st.session_state.auth_user]['아이디'])
        if target:
            rel = c_df[((c_df['보낸사람']==st.session_state.auth_user) & (c_df['받는사람']==target)) | ((c_df['보낸사람']==target) & (c_df['받는사람']==st.session_state.auth_user))]
            for _, r in rel.iterrows(): st.write(f"**{r['보낸사람']}**: {r['메시지']}")
            with st.form("chat"):
                m = st.text_input("메시지")
                if st.form_submit_button("전송"):
                    pd.concat([c_df, pd.DataFrame([[datetime.now().strftime('%H:%M'), st.session_state.auth_user, target, m]], columns=FILES["chat_log.csv"])]).to_csv("chat_log.csv", index=False, encoding='utf-8-sig'); st.rerun()

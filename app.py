import streamlit as st
import datetime
import os
import time
import io
import threading
import smtplib
from email.message import EmailMessage
import google.generativeai as genai
from lunar_python import Solar, Lunar
from fpdf import FPDF
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

# ==========================================
# 0. 전역 설정
# ==========================================
CURRENT_YEAR = 2026
YEAR_TITLE = "병오년(붉은 말)"
FONT_FILE = "NanumGothic.ttf"

GAN_MAP = {'甲':'갑', '乙':'을', '丙':'병', '丁':'정', '戊':'무', '己':'기', '庚':'경', '辛':'신', '壬':'임', '癸':'계'}
ZHI_MAP = {'子':'자', '丑':'축', '寅':'인', '卯':'묘', '辰':'진', '巳':'사', '午':'오', '未':'미', '申':'신', '酉':'유', '戌':'술', '亥':'해'}

CITY_LONGITUDE = {
    "서울 (127.0°)": 127.0, "부산 (129.1°)": 129.07, "대구 (128.6°)": 128.60,
    "인천 (126.7°)": 126.70, "광주 (126.9°)": 126.85, "대전 (127.4°)": 127.38,
    "기타/표준 (135°)": 135.0
}

# ==========================================
# 1. 만세력 로직
# ==========================================
def is_dst(year, month, day):
    dt = datetime.date(year, month, day)
    if 1948 <= year <= 1951: return datetime.date(year, 6, 1) <= dt <= datetime.date(year, 9, 13)
    if 1955 <= year <= 1960: return datetime.date(year, 5, 5) <= dt <= datetime.date(year, 9, 21)
    if 1987 <= year <= 1988: return datetime.date(year, 5, 10) <= dt <= datetime.date(year, 10, 9)
    return False

def format_ganzhi(gan_hanja, zhi_hanja):
    return f"{GAN_MAP.get(gan_hanja, '')}{ZHI_MAP.get(zhi_hanja, '')}({gan_hanja}{zhi_hanja})"

def calculate_precise_saju(year, month, day, hour, minute, cal_type="solar", city="서울 (127.0°)", unknown_time=False):
    logs = []
    if cal_type == "lunar":
        lunar = Lunar.fromYmd(year, month, day)
        solar = lunar.getSolar()
        y, m, d = solar.getYear(), solar.getMonth(), solar.getDay()
        logs.append(f"[변환] 음력 {year}.{month}.{day} -> 양력 {y}.{m}.{d}")
    else:
        y, m, d = year, month, day
        logs.append(f"[확정] 양력 {y}.{m}.{d} 기준")

    if unknown_time:
        solar = Solar.fromYmdHms(y, m, d, 0, 0, 0)
        bazi = solar.getLunar().getEightChar()
        return {
            "year": format_ganzhi(bazi.getYearGan(), bazi.getYearZhi()),
            "month": format_ganzhi(bazi.getMonthGan(), bazi.getMonthZhi()),
            "day": format_ganzhi(bazi.getDayGan(), bazi.getDayZhi()),
            "time": "모름(Unknown)",
            "log": "\n".join(logs)
        }

    base_time = datetime.datetime(y, m, d, hour, minute)
    longitude = CITY_LONGITUDE.get(city, 135.0)
    lon_offset_min = (longitude - 135) * 4
    logs.append(f"[경도] {city}: {lon_offset_min:.1f}분")
    
    dst_offset_min = -60 if is_dst(y, m, d) else 0
    if dst_offset_min: logs.append("[DST] 서머타임: -60분")
    
    total_offset = lon_offset_min + dst_offset_min
    adjusted_time = base_time + datetime.timedelta(minutes=total_offset)
    logs.append(f"[보정] 입력 {hour}:{minute} -> 보정후 {adjusted_time.hour}:{adjusted_time.minute}")

    if (adjusted_time.hour * 60 + adjusted_time.minute) >= (23 * 60 + 30):
        logs.append("[야자시] 23:30 경과 -> 다음 날 일주 적용")
        next_day = adjusted_time + datetime.timedelta(days=1)
        final_solar_obj = Solar.fromYmdHms(next_day.year, next_day.month, next_day.day, 0, 0, 0)
    else:
        final_solar_obj = Solar.fromYmdHms(adjusted_time.year, adjusted_time.month, adjusted_time.day, adjusted_time.hour, adjusted_time.minute, 0)

    bazi = final_solar_obj.getLunar().getEightChar()
    return {
        "year": format_ganzhi(bazi.getYearGan(), bazi.getYearZhi()),
        "month": format_ganzhi(bazi.getMonthGan(), bazi.getMonthZhi()),
        "day": format_ganzhi(bazi.getDayGan(), bazi.getDayZhi()),
        "time": format_ganzhi(bazi.getTimeGan(), bazi.getTimeZhi()),
        "log": "\n".join(logs)
    }

# ==========================================
# 2. AI 호출 로직
# ==========================================
def get_ai_consultation(api_key, target_model, topic, detail_prompt, user_info, is_premium=False):
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel(target_model)
    
    length_inst = "최소 1500자 이상 명리학적 분석 내용으로 상세하게 서술하세요." if is_premium else "핵심만 간결하게 서술하세요."
    tone_inst = """
    당신은 30년 경력의 정통 명리학 전문가입니다.
    정중하고 전문적인 경어체(합니다, 보여집니다, 조언드립니다)를 사용하되, 다음을 지키세요.
    1. 인사말 및 자기소개 절대 금지.
    2. 마크다운(`**`, `###`) 사용 금지.
    3. 소제목은 `1) 소제목` 번호 형식 사용.
    4. 내담자는 'OOO 님'으로 표기, 명리학 용어는 '한글(한자)' 표기.
    """
    
    full_prompt = f"""
    {tone_inst}
    [내담자 프로필]
    - 성명: {user_info['name']} 님 ({user_info['gender']})
    - 사주: 시주({user_info['pillars']['time']}), 일주({user_info['pillars']['day']}), 월주({user_info['pillars']['month']}), 년주({user_info['pillars']['year']})
    - 기준 연도: {CURRENT_YEAR}년 {YEAR_TITLE}
    
    [분석 주제: {topic}]
    {detail_prompt}
    
    [작성 지침]
    {length_inst}
    """

    for _ in range(3):
        try:
            res = model.generate_content(full_prompt)
            if res and res.text: return res.text.replace("**", "").replace("###", "")
        except Exception as e:
            if "429" in str(e) or "Quota" in str(e): time.sleep(35); continue
            return f"오류 발생: {str(e)}"
    return "서버 혼잡으로 내용을 불러오지 못했습니다."

# ==========================================
# 3. 문서 생성 (PDF / DOCX)
# ==========================================
class PremiumReportPDF(FPDF):
    def __init__(self, font_path):
        super().__init__()
        self.add_font("Korean", "", font_path, uni=True)
        
    def header(self):
        if self.page_no() > 1:
            self.set_font("Korean", "", 9); self.set_text_color(120, 120, 120)
            self.cell(0, 10, f"{CURRENT_YEAR}년 {YEAR_TITLE} 정밀 명리학 리포트", 0, 1, 'R')

    def footer(self):
        self.set_y(-15); self.set_font("Korean", "", 8); self.set_text_color(0, 0, 0)
        self.cell(0, 10, f'- {self.page_no()} -', 0, 0, 'C')

    def add_cover(self, name, pillars, log_text):
        self.add_page(); self.set_line_width(1); self.set_draw_color(50, 50, 50); self.rect(10, 10, 190, 277)
        self.set_y(50); self.set_font("Korean", "", 20); self.set_text_color(80, 80, 80)
        self.cell(0, 15, "운명을 읽고 미래를 준비하다", 0, 1, 'C')
        self.set_font("Korean", "", 32); self.set_text_color(0, 0, 0)
        self.cell(0, 25, f"{CURRENT_YEAR}년 {YEAR_TITLE}", 0, 1, 'C')
        self.set_font("Korean", "", 40); self.cell(0, 25, f"{name} 님 정밀 감정서", 0, 1, 'C')
        self.ln(20)
        
        col_w = 45; start_x = (210 - (col_w * 4)) / 2; self.set_x(start_x)
        headers = ["시주(時柱)", "일주(日柱)", "월주(月柱)", "년주(年柱)"]
        data = [pillars['time'], pillars['day'], pillars['month'], pillars['year']]
        
        self.set_font("Korean", "", 11); self.set_fill_color(245, 245, 245)
        for h in headers: self.cell(col_w, 12, h, 1, 0, 'C', 1)
        self.ln(); self.set_x(start_x); self.set_font("Korean", "", 14) 
        for d in data: self.cell(col_w, 20, d, 1, 0, 'C')
        
        self.ln(30); self.set_font("Korean", "", 9); self.set_text_color(100, 100, 100)
        self.multi_cell(0, 6, "[사주 정밀 계산 내역]\n" + log_text, 0, 'C')
        self.ln(10); self.set_font("Korean", "", 11); self.set_text_color(0, 0, 0)
        self.multi_cell(0, 8, "본 보고서는 정통 명리학 이론을 바탕으로 작성된 정밀 분석 리포트입니다.", 0, 'C')

    def add_chapter(self, title, content):
        self.add_page(); self.set_font("Korean", "", 22); self.set_text_color(44, 62, 80)
        self.cell(0, 20, title, 0, 1, 'L'); self.set_draw_color(44, 62, 80); self.line(10, 35, 200, 35)
        self.ln(10); self.set_font("Korean", "", 11); self.set_text_color(0, 0, 0)
        self.multi_cell(0, 8, content)

def generate_word(name, pillars, log_text, chapters):
    doc = Document()
    p1 = doc.add_paragraph(); p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p1.add_run(f"\n\n\n운명을 읽고 미래를 준비하다\n\n{CURRENT_YEAR}년 {YEAR_TITLE}\n{name} 님 정밀 감정서\n\n\n")
    run.font.size = Pt(24); run.bold = True
    
    table = doc.add_table(rows=2, cols=4); table.style = 'Table Grid'
    headers = ["시주(時柱)", "일주(日柱)", "월주(月柱)", "년주(年柱)"]
    data = [pillars['time'], pillars['day'], pillars['month'], pillars['year']]
    for i in range(4): table.cell(0, i).text = headers[i]; table.cell(1, i).text = data[i]
        
    p2 = doc.add_paragraph(f"\n\n[사주 정밀 계산 내역]\n{log_text}\n\n본 보고서는 정통 명리학 이론을 바탕으로 작성된 정밀 분석 리포트입니다.")
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    for title, content in chapters:
        doc.add_heading(title, level=1)
        doc.add_paragraph(content)
        doc.add_page_break()
    
    doc_io = io.BytesIO()
    doc.save(doc_io)
    return doc_io.getvalue()

# ==========================================
# 4. 백그라운드 이메일 전송 스레드 함수
# ==========================================
def background_task(api_key, target_model, is_premium, user_info, questions, file_format, sender_email, sender_pw, receiver_email):
    try:
        topics = [
            ("1. 본원(本元) 분석", "타고난 그릇과 내면"), ("2. 2026년 대운/세운", "병오년과의 상호작용"),
            ("3. 재물운 포트폴리오", "투자 및 금전 관리"), ("4. 직업/사업 전략", "커리어 방향성"),
            ("5. 애정/인간관계", "인연과 처세"), ("6. 건강/멘탈", "주의할 질병 및 관리"),
            ("7. 상반기 운세", "1~6월 월별 흐름"), ("8. 하반기 운세", "7~12월 월별 흐름"),
            ("9. 개운 비책", "풍수 및 행운 요소")
        ] if is_premium else [
            ("1. 기질 및 성향", "핵심 성격 분석"), ("2. 2026년 총운", "한 해 키워드"),
            ("3. 재물/직업", "경제 활동 조언"), ("4. 월별 흐름", "1~12월 간략 흐름")
        ]

        chapters = []
        for title, prompt in topics:
            content = get_ai_consultation(api_key, target_model, title, prompt, user_info, is_premium)
            chapters.append((title, content))
            time.sleep(1)

        # 추가 질문 처리
        if questions:
            custom_content = ""
            for idx, q in enumerate(questions, 1):
                ans = get_ai_consultation(api_key, target_model, f"질문 {idx}", f"질문: '{q}'\n사주 명식을 근거로 답변.", user_info, True)
                custom_content += f"Q{idx}. {q}\n\n[답변]\n{ans}\n\n{'='*50}\n\n"
            chapters.append(("부록. 추가 요청 사항", custom_content))

        # 파일 생성
        name = user_info['name']
        filename_base = f"{name}_2026_{'VIP' if is_premium else 'Basic'}_Report"
        
        if "PDF" in file_format:
            pdf = PremiumReportPDF(FONT_FILE)
            pdf.add_cover(name, user_info['pillars'], user_info['calc_log'])
            for title, content in chapters: pdf.add_chapter(title, content)
            file_bytes = pdf.output(dest='S').encode('latin-1')
            filename = f"{filename_base}.pdf"
            subtype = 'pdf'
        else:
            file_bytes = generate_word(name, user_info['pillars'], user_info['calc_log'], chapters)
            filename = f"{filename_base}.docx"
            subtype = 'vnd.openxmlformats-officedocument.wordprocessingml.document'

        # 이메일 전송
        msg = EmailMessage()
        msg['Subject'] = f"[{CURRENT_YEAR}년 신년운세] {name} 님의 정밀 명리학 리포트가 도착했습니다."
        msg['From'] = sender_email
        msg['To'] = receiver_email
        msg.set_content(f"안녕하세요!\n\n요청하신 2026년 {name} 님의 정밀 명리학 분석 리포트가 완성되었습니다.\n첨부파일을 확인해 주세요.\n\n감사합니다.")
        
        msg.add_attachment(file_bytes, maintype='application', subtype=subtype, filename=filename)

        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login(sender_email, sender_pw)
            smtp.send_message(msg)

    except Exception as e:
        print(f"백그라운드 에러 발생: {str(e)}")

# ==========================================
# 5. Streamlit 모바일 UI
# ==========================================
st.set_page_config(page_title="모바일 AI 명리학 (이메일 발송)", layout="centered", initial_sidebar_state="expanded")

st.title(f"📧 {CURRENT_YEAR}년 운세 이메일 발송")
st.markdown("접수 후 브라우저를 닫고 다른 일을 하시면, 완성된 리포트가 이메일로 도착합니다!")

# 사이드바 (서버/관리자 설정)
with st.sidebar:
    st.header("⚙️ 관리자 설정")
    api_key = st.text_input("Google API Key", type="password")
    target_model = st.selectbox("AI 모델", ['gemini-2.5-flash', 'gemini-2.0-flash-exp', 'gemini-1.5-flash', 'gemini-1.5-pro', 'gemini-pro'])
    st.markdown("---")
    st.subheader("발송용 이메일 설정 (Gmail)")
    sender_email = st.text_input("보내는 사람 Gmail 계정")
    sender_pw = st.text_input("Gmail 앱 비밀번호", type="password", help="구글 계정 관리 > 보안 > 앱 비밀번호에서 생성한 16자리 영문")

# 내담자 정보
st.subheader("👤 내담자 정보")
col1, col2 = st.columns(2)
with col1: name = st.text_input("성명", "홍길동")
with col2: gender = st.selectbox("성별", ["남성", "여성"])

col3, col4, col5 = st.columns([2, 1, 1])
with col3: cal_type = st.selectbox("역법", ["양력", "음력"])
with col4: y = st.selectbox("년", range(1950, 2026), index=40)
with col5: d = st.selectbox("일", range(1, 32))
m = st.selectbox("월", range(1, 13)) # 공간 부족으로 별도 배치

st.markdown("---")
is_unknown = st.checkbox("태어난 시간을 모릅니다 (삼주 분석)")
if not is_unknown:
    col6, col7, col8 = st.columns([1, 1, 2])
    with col6: hr = st.selectbox("시", range(0, 24), index=12)
    with col7: mi = st.selectbox("분", range(0, 60), index=30)
    with col8: city = st.selectbox("출생 도시", list(CITY_LONGITUDE.keys()))
else:
    hr, mi, city = 0, 0, "서울 (127.0°)"

# 옵션 및 수신 정보
st.subheader("📬 수신 정보 및 옵션")
receiver_email = st.text_input("결과를 받을 이메일 주소를 입력하세요 (필수)", placeholder="example@gmail.com")
report_type = st.radio("분석 유형", ["프리미엄 정밀 리포트 (약 80페이지)", "기본 요약 리포트 (약 10페이지)"])
file_format = st.radio("첨부파일 형식", ["PDF 문서 (.pdf)", "Word 문서 (.docx)"])

with st.expander("❓ 추가 질문 (선택사항)"):
    q1 = st.text_input("질문 1")
    q2 = st.text_input("질문 2")
    q3 = st.text_input("질문 3")

# 실행 버튼
if st.button("🚀 접수하고 이메일로 받기", use_container_width=True):
    # 필수값 검증
    if not api_key: st.error("사이드바에 API Key를 입력해야 합니다."); st.stop()
    if not sender_email or not sender_pw: st.error("사이드바에 보내는 사람(서버) 이메일 정보가 설정되지 않았습니다."); st.stop()
    if not receiver_email: st.error("결과를 받을 이메일 주소를 입력해주세요."); st.stop()
    
    # 만세력 1차 계산 (사용자에게 접수 확인을 위해 미리 연산)
    cal_value = "lunar" if cal_type == "음력" else "solar"
    is_premium = "프리미엄" in report_type
    pillars_data = calculate_precise_saju(y, m, d, hr, mi, cal_value, city, is_unknown)
    
    user_info = {
        "name": name, "gender": gender,
        "birth_desc": f"{cal_type} {y}년 {m}월 {d}일" + (" (시간모름)" if is_unknown else f" {hr}:{mi}"),
        "pillars": pillars_data, "calc_log": pillars_data['log']
    }
    
    questions = [q for q in [q1, q2, q3] if q.strip()]

    # 스레드(백그라운드)로 넘기고, 화면에는 즉시 성공 메시지 띄우기
    thread = threading.Thread(target=background_task, args=(api_key, target_model, is_premium, user_info, questions, file_format, sender_email, sender_pw, receiver_email))
    thread.daemon = True
    thread.start()

    st.success("🎉 **접수가 완료되었습니다!**\n\n지금 브라우저를 닫거나 다른 앱으로 이동하셔도 좋습니다. 약 **5~10분 뒤** 입력하신 이메일함을 확인해 주세요.")
    st.balloons()

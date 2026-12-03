import hashlib
import json
import os
import random
import re
import openpyxl
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="동화중 기말 영단어 듣기 테스트",
    page_icon="🎧",
    layout="centered",
)

EXCEL_FILENAME = "동화중 기말단어.xlsx"
TARGET_SHEETS = ["6과", "7과", "8과"]


def clean_basic_word(raw_word: str) -> str:
    """괄호(과거/과거분사 등)와 ~ 기호를 제거해 기본 단어/숙어만 추출"""
    text = str(raw_word).strip()
    text = re.sub(r"\s*\(.*?\)", "", text)
    text = re.sub(r"\s*\[.*?\]", "", text)
    text = text.replace("~", "")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def get_file_fingerprint(path: str) -> str:
    """파일 내용 변경 감지를 위한 해시 + 수정시각"""
    if not os.path.exists(path):
        return "missing"
    stat = os.stat(path)
    with open(path, "rb") as f:
        digest = hashlib.md5(f.read()).hexdigest()
    return f"{digest}_{stat.st_mtime_ns}"


@st.cache_data(show_spinner="엑셀 단어장을 불러오는 중...")
def load_words_from_excel(excel_path: str, fingerprint: str) -> list[dict]:
    """엑셀 파일의 6/7/8과 시트에서 기본 단어, 뜻, 난이도(점수)를 읽어 중복 제거 후 반환"""
    if fingerprint == "missing":
        return []

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    seen = {}

    for sheet_name in TARGET_SHEETS:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        header = [str(c).strip() if c is not None else "" for c in rows[0]]
        try:
            word_idx = header.index("단어 / 숙어")
            meaning_idx = header.index("뜻")
            score_idx = header.index("난이도(점수)")
        except ValueError:
            word_idx, meaning_idx, score_idx = 0, 1, 2

        for row in rows[1:]:
            if len(row) <= max(word_idx, meaning_idx, score_idx):
                continue
            raw_w = row[word_idx]
            raw_m = row[meaning_idx]
            raw_s = row[score_idx]

            if raw_w is None or raw_m is None or raw_s is None:
                continue

            word = clean_basic_word(raw_w)
            meaning = str(raw_m).strip()
            try:
                score = int(float(raw_s))
            except (ValueError, TypeError):
                continue

            if not word or not meaning or score <= 0:
                continue

            if word not in seen:
                seen[word] = {
                    "lesson": sheet_name,
                    "word": word,
                    "meaning": meaning,
                    "score": score,
                }
            else:
                if sheet_name not in seen[word]["lesson"]:
                    seen[word]["lesson"] += f", {sheet_name}"

    wb.close()
    return list(seen.values())


def generate_100_point_quiz(words: list[dict]) -> list[dict]:
    """난이도 점수 합계가 100점이 되도록 무작위 문항 세트 생성"""
    if not words:
        return []

    total_possible = sum(w["score"] for w in words)
    if total_possible < 100:
        return words.copy()

    pool = words.copy()
    random.shuffle(pool)

    selected = []
    total = 0

    for item in pool:
        if total + item["score"] <= 100:
            selected.append(item)
            total += item["score"]
            if total == 100:
                break

    if total < 100:
        needed = 100 - total
        remaining = [w for w in pool if w not in selected and w["score"] == needed]
        if remaining:
            selected.append(remaining[0])
        else:
            while total < 100 and selected:
                removed = selected.pop()
                total -= removed["score"]
                for w in pool:
                    if w not in selected and total + w["score"] <= 100:
                        selected.append(w)
                        total += w["score"]
                        if total == 100:
                            break

    random.shuffle(selected)
    return selected


base_dir = os.path.dirname(os.path.abspath(__file__))
excel_path = os.path.join(base_dir, EXCEL_FILENAME)
fingerprint = get_file_fingerprint(excel_path)
words_data = load_words_from_excel(excel_path, fingerprint)

if not words_data:
    st.error(
        f"`{EXCEL_FILENAME}` 파일을 찾을 수 없거나 유효한 단어(6/7/8과)가 없습니다. "
        f"`app.py`와 같은 폴더에 엑셀 파일을 업로드해 주세요."
    )
    st.stop()

if st.session_state.get("data_fingerprint") != fingerprint or "quiz_words" not in st.session_state:
    st.session_state.data_fingerprint = fingerprint
    st.session_state.quiz_words = generate_100_point_quiz(words_data)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1rem;
        padding-bottom: 1.5rem;
        max-width: 680px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

col1, col2 = st.columns([4, 1])
with col1:
    st.markdown(f"### 🎧 동화중 기말 영단어 듣기 평가 (총 {len(words_data)}단어 DB)")
with col2:
    if st.button("🔄 새 문제", use_container_width=True):
        st.session_state.quiz_words = generate_100_point_quiz(words_data)
        st.rerun()

quiz_json = json.dumps(st.session_state.quiz_words, ensure_ascii=False)

html_code = f"""
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
<style>
  * {{
    box-sizing: border-box;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Noto Sans KR", sans-serif;
    -webkit-user-select: none;
    user-select: none;
    -webkit-tap-highlight-color: transparent;
    touch-action: manipulation;
  }}
  body {{
    margin: 0;
    padding: 2px;
    background: transparent;
    color: #1f2937;
  }}
  .card {{
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 16px;
    padding: 16px;
    box-shadow: 0 4px 12px rgba(0,0,0,0.05);
  }}
  .center {{
    text-align: center;
  }}
  .badge {{
    display: inline-block;
    background: #eff6ff;
    color: #1d4ed8;
    font-weight: 700;
    font-size: 12px;
    padding: 5px 11px;
    border-radius: 999px;
    margin-bottom: 8px;
  }}
  .badge-strict {{
    background: #fef2f2;
    color: #b91c1c;
    margin-left: 4px;
  }}
  .title {{
    font-size: 20px;
    font-weight: 800;
    margin: 6px 0 10px;
    color: #111827;
  }}
  .desc {{
    font-size: 13px;
    color: #4b5563;
    line-height: 1.6;
    margin-bottom: 18px;
  }}
  .btn {{
    background: #2563eb;
    color: #ffffff;
    border: none;
    border-radius: 10px;
    padding: 12px 20px;
    font-size: 15px;
    font-weight: 700;
    cursor: pointer;
  }}
  .btn:hover {{
    background: #1d4ed8;
  }}
  .btn-sub {{
    background: #f3f4f6;
    color: #1f2937;
    border: 1px solid #d1d5db;
    border-radius: 8px;
    padding: 7px 12px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
  }}
  .btn-sub:hover {{
    background: #e5e7eb;
  }}
  .top-bar {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 8px;
    font-size: 14px;
    font-weight: 700;
  }}
  .timer-box {{
    font-size: 17px;
    font-weight: 800;
    color: #2563eb;
  }}
  .timer-danger {{
    color: #dc2626 !important;
  }}
  .progress-wrap {{
    width: 100%;
    height: 8px;
    background: #e5e7eb;
    border-radius: 999px;
    overflow: hidden;
    margin-bottom: 12px;
  }}
  .progress-bar {{
    height: 100%;
    width: 100%;
    background: #2563eb;
    transition: width 0.1s linear, background-color 0.2s;
  }}
  .audio-area {{
    background: #f8fafc;
    border: 1px dashed #cbd5e1;
    border-radius: 12px;
    padding: 10px;
    text-align: center;
    margin-bottom: 12px;
  }}
  .answer-box {{
    border: 2px solid #d1d5db;
    border-radius: 12px;
    padding: 9px 12px;
    margin-bottom: 10px;
    background: #fafafa;
    cursor: pointer;
    transition: border-color 0.15s, background 0.15s;
  }}
  .answer-box.active {{
    border-color: #2563eb;
    background: #eff6ff;
  }}
  .answer-label {{
    font-size: 12px;
    font-weight: 700;
    color: #374151;
    margin-bottom: 3px;
    display: flex;
    justify-content: space-between;
  }}
  .answer-display {{
    min-height: 26px;
    font-size: 17px;
    font-weight: 700;
    color: #111827;
    word-break: break-all;
  }}
  .placeholder-txt {{
    color: #9ca3af;
    font-weight: 500;
    font-size: 13px;
  }}
  .keypad-panel {{
    background: #e2e8f0;
    border: 1px solid #cbd5e1;
    border-radius: 14px;
    padding: 8px 6px;
    margin-top: 8px;
  }}
  .keypad-title {{
    font-size: 12px;
    font-weight: 700;
    color: #334155;
    margin-bottom: 6px;
    padding: 0 4px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 6px;
  }}
  .key-row {{
    display: flex;
    gap: 4px;
    margin-bottom: 5px;
    justify-content: center;
  }}
  .key-row:last-child {{
    margin-bottom: 0;
  }}
  .key-btn {{
    flex: 1;
    min-width: 0;
    height: 44px;
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    font-size: 16px;
    font-weight: 700;
    color: #111827;
    cursor: pointer;
    box-shadow: 0 1px 2px rgba(0,0,0,0.08);
    padding: 0;
  }}
  .key-btn:active {{
    background: #bfdbfe;
    transform: translateY(1px);
  }}
  .key-shift {{
    flex: 1.45;
    background: #cbd5e1;
    font-size: 14px;
    font-weight: 800;
  }}
  .key-shift.shift-on {{
    background: #2563eb;
    color: #ffffff;
    border-color: #1d4ed8;
  }}
  .key-wide {{
    flex: 1.6;
    background: #cbd5e1;
    font-size: 12px;
    font-weight: 700;
  }}
  .key-space {{
    flex: 3.4;
    background: #ffffff;
    font-size: 13px;
    font-weight: 600;
    color: #374151;
  }}
  .score-big {{
    font-size: 42px;
    font-weight: 900;
    color: #2563eb;
    margin: 8px 0;
  }}
  .violation-banner {{
    background: #fef2f2;
    border: 1px solid #fecaca;
    color: #991b1b;
    border-radius: 10px;
    padding: 10px 14px;
    font-size: 13px;
    font-weight: 700;
    margin-bottom: 14px;
    text-align: center;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    margin-top: 16px;
    font-size: 13px;
  }}
  th, td {{
    border-bottom: 1px solid #e5e7eb;
    padding: 10px 6px;
    text-align: left;
  }}
  th {{
    background: #f9fafb;
    font-weight: 700;
    color: #374151;
  }}
  .ok {{
    color: #16a34a;
    font-weight: 700;
  }}
  .no {{
    color: #dc2626;
    font-weight: 700;
  }}
  .hint-small {{
    font-size: 12px;
    color: #6b7280;
    margin-top: 4px;
  }}

  /* 작은 모바일 화면 최적화 */
  @media (max-width: 480px) {{
    .card {{
      padding: 12px;
      border-radius: 14px;
    }}
    .key-btn {{
      height: 46px;
      font-size: 15px;
      border-radius: 7px;
    }}
    .key-row {{
      gap: 3px;
      margin-bottom: 4px;
    }}
    .answer-display {{
      font-size: 16px;
    }}
  }}
</style>
</head>
<body>

<div id="start-screen" class="card center">
  <div class="badge">6과 · 7과 · 8과 통합 출제 | 제한시간 15초</div>
  <div class="badge badge-strict">🔒 자체 키보드 · 엄격 모드</div>
  <div class="title">발음을 듣고 스펠링과 뜻을 입력하세요</div>
  <div class="desc">
    • 총 <strong id="q-count">0</strong>문항 / 난이도별 배점(1~3점) 합계 <strong>100점</strong> 자동 구성<br/>
    • <strong>두벌식 한글 키보드</strong>와 <strong>영어 키보드</strong>를 화면에 맞춰 제공합니다.<br/>
    • <strong>15초</strong> 안에 <strong>영어 스펠링</strong>과 <strong>한글 뜻</strong>을 모두 입력해야 득점합니다.<br/>
    • 시험 중 화면 이탈 시 해당 문항은 <strong>0점 처리</strong>됩니다.
  </div>
  <button class="btn" onclick="startQuiz()">▶️ 테스트 시작하기 (소리 켜짐)</button>
</div>

<div id="quiz-screen" class="card" style="display:none;">
  <div class="top-bar">
    <div>
      문제 <span id="q-num">1</span> / <span id="q-total">0</span>
      <span id="q-meta" style="margin-left:6px; color:#6b7280; font-weight:600;"></span>
    </div>
    <div id="timer-text" class="timer-box">⏱️ 15.0초</div>
  </div>

  <div class="progress-wrap">
    <div id="progress-bar" class="progress-bar"></div>
  </div>

  <div class="audio-area">
    <button type="button" class="btn-sub" onclick="speakCurrent()">🔊 발음 다시 듣기</button>
    <div id="audio-status" class="hint-small">발음이 안 들리면 기기 음량(아이폰은 무음 스위치)을 확인하고 버튼을 눌러주세요.</div>
  </div>

  <div id="box-spell" class="answer-box active" onclick="selectTarget('spell')">
    <div class="answer-label">
      <span>1. 영어 스펠링</span>
      <span style="color:#2563eb;">입력중</span>
    </div>
    <div id="disp-spell" class="answer-display"><span class="placeholder-txt">아래 영어 키보드로 입력하세요</span></div>
  </div>

  <div id="box-meaning" class="answer-box" onclick="selectTarget('meaning')">
    <div class="answer-label">
      <span>2. 한글 뜻</span>
      <span style="color:#6b7280;">터치해서 선택</span>
    </div>
    <div id="disp-meaning" class="answer-display"><span class="placeholder-txt">아래 두벌식 한글 키보드로 입력하세요</span></div>
  </div>

  <!-- 자체 영어 키보드 -->
  <div id="panel-en" class="keypad-panel">
    <div class="keypad-title">
      <span>🔤 영어 키보드</span>
      <button type="button" class="btn-sub" style="padding:4px 9px; font-size:11px;" onclick="selectTarget('meaning')">뜻 입력칸으로 →</button>
    </div>
    <div id="en-keys"></div>
  </div>

  <!-- 자체 두벌식 한글 키보드 -->
  <div id="panel-ko" class="keypad-panel">
    <div class="keypad-title">
      <span>🇰🇷 두벌식 한글 키보드</span>
      <button type="button" class="btn-sub" style="padding:4px 9px; font-size:11px;" onclick="selectTarget('spell')">← 스펠링 입력칸으로</button>
    </div>
    <div id="ko-keys"></div>
  </div>

  <div style="text-align:right; margin-top:10px;">
    <button type="button" class="btn" style="padding:11px 20px; font-size:15px; width:100%;" onclick="submitCurrent({{ isTimeout: false, isViolation: false }})">제출 및 다음 문제 →</button>
  </div>
</div>

<div id="result-screen" class="card" style="display:none;">
  <div class="center">
    <div class="badge">채점 완료</div>
    <div class="score-big"><span id="final-score">0</span>점 <span style="font-size:20px; color:#6b7280;">/ 100점</span></div>
    <div id="summary-text" class="desc" style="margin-bottom:10px;"></div>
    <div id="violation-summary" class="violation-banner"></div>
    <div style="display:flex; gap:8px; justify-content:center; margin-bottom:16px;">
      <button type="button" class="btn-sub" onclick="filterWrong(false)">전체 결과 보기</button>
      <button type="button" class="btn-sub" onclick="filterWrong(true)">틀린 문제만 보기</button>
    </div>
  </div>
  <div style="overflow-x:auto;">
    <table>
      <thead>
        <tr>
          <th style="width:45px;">번호</th>
          <th style="width:55px;">배점</th>
          <th>정답 (단어 / 뜻)</th>
          <th>내 답안</th>
          <th style="width:70px;">결과</th>
        </tr>
      </thead>
      <tbody id="result-tbody"></tbody>
    </table>
  </div>
</div>

<script>
  const QUESTIONS = {quiz_json};
  const TIME_LIMIT = 15.0;

  const SYNONYM_GROUPS = [
    ["공유하다", "나누다", "함께쓰다"],
    ["소셜미디어", "sns", "에스엔에스", "사회관계망서비스"],
    ["댓글", "논평", "의견", "코멘트"],
    ["대답하다", "회신하다", "답장하다", "응답하다", "답하다"],
    ["인것같다", "처럼들리다", "들리다", "같다"],
    ["응원하다", "기운이나게하다", "격려하다", "힘을내다", "기운을북돋다"],
    ["이상한", "낯선", "기이한"],
    ["우울하다", "우울한", "슬프다", "기분이우울하다"],
    ["우선", "맨먼저", "먼저", "첫째로", "첫번째로"],
    ["다음번에", "다음에", "다음기회에"],
    ["이모지", "이모티콘"],
    ["화난", "속상한", "화나다", "속상하다", "짜증난"],
    ["가끔", "때때로", "종종"],
    ["스트레스가많은", "스트레스를주는", "스트레스받는", "힘든"],
    ["에대해이야기하다", "이야기하다", "말하다", "대해말하다"],
    ["요즘에는", "요즘", "최근에", "근래에"],
    ["디지털방식의", "디지털의", "디지털"],
    ["에직면하다", "직면하다", "마주하다", "맞서다"],
    ["충분한", "충분히", "넉넉한"],
    ["메시지", "문자", "문자메시지"],
    ["의도중에", "도중에", "중간에", "하는중에", "한가운데"],
    ["보다", "지켜보다", "시청하다"],
    ["안좋은", "불만족스러운", "불행한", "기분안좋은", "만족스럽지못한"],
    ["정직하게", "솔직하게", "솔직히", "정직히"],
    ["문자를보내다", "문자보내다", "문자하다", "메시지를보내다"],
    ["와잘지내다", "잘지내다", "어울리다", "사이좋게지내다"],
    ["도", "조차", "심지어"],
    ["서두르다", "급히하다", "서둘러하다"],
    ["어쩌면", "아마도", "아마", "혹시"],
    ["덜", "더적게", "적게"],
    ["맛있는", "맛있다", "맛좋은"],
    ["서로", "상호간에"],
    ["쓰레기", "낭비", "낭비하다", "버리다"],
    ["점", "반점", "작은점", "얼룩"],
    ["상관하다", "관심을가지다", "신경쓰다", "돌보다"],
    ["쓸모없는", "소용없는", "무용지물의", "쓸데없는"],
    ["무료의", "공짜의", "무료", "공짜"],
    ["에대해신경쓰다", "신경쓰다", "관심을가지다", "관심을갖다", "걱정하다"],
    ["맛이없는", "아무런맛이없는", "무미건조한", "싱거운"],
    ["신선한", "싱싱한", "새로운"],
    ["a와b중에서", "a와b사이에", "둘중에서", "사이에"],
    ["자신의", "자기자신의", "소유하다"],
    ["한냄새가나다", "냄새가나다", "냄새맡다"],
    ["모양", "형태", "외형"],
    ["껍질", "피부", "표면"],
    ["을선택하다", "선택하다", "고르다", "정하다"],
    ["기쁜", "반가운", "기쁘다", "반갑다", "즐거운"],
    ["구부러진", "휘어진", "굽은", "구부러지다", "휘어지다"],
    ["때문에", "왜냐하면", "덕분에"],
    ["건강한", "건강에좋은", "튼튼한"],
    ["돌", "돌멩이", "바위"],
    ["곧은", "똑바른", "일직선의", "반듯한", "펴진"],
    ["틀린", "잘못된", "틀리다", "잘못되다"],
    ["환영하다", "맞이하다", "반갑게맞다"],
    ["바라다", "희망하다", "원하다", "기대하다"],
    ["땅", "지면", "바닥", "흙"],
    ["믿다", "여기다", "생각하다"],
    ["종류", "유형", "형태", "양식"],
    ["특이한", "드문", "독특한", "색다른", "평범하지않은"],
    ["줄이다", "감소시키다", "낮추다", "축소하다"],
    ["하게보이다", "보이다", "처럼보이다"],
    ["해로운", "나쁜", "유해한", "해롭다"],
    ["달콤한", "단", "달다", "달콤하다"],
    ["가져오다", "데려오다", "갖고오다"],
    ["기막히게좋은", "환상적인", "멋진", "훌륭한", "굉장한"],
    ["다른", "서로다른", "차이가나는"],
    ["목마른", "목마르다", "갈증나는"],
    ["에게인사하다", "인사하다", "환영하다", "맞이하다"],
    ["감자칩", "칩", "포테이토칩"],
    ["수업", "학급", "반"],
    ["우스운", "웃기는", "재미있는", "웃긴"],
    ["단지", "그저", "오직", "다만"],
    ["처럼", "와같은", "같은", "좋아하다"],
    ["둥근", "동그란", "원형의"],
    ["크기", "사이즈"],
    ["훌륭한", "멋진", "근사한", "놀라운"],
    ["고르다", "선택하다", "택하다"],
    ["키우다", "기르다", "재배하다", "자라다"],
    ["한맛이나다", "맛이나다", "맛보다", "맛"],
    ["노력하다", "애를쓰다", "애쓰다", "시도하다", "해보다"],
    ["야채", "채소"],
    ["피하다", "회피하다", "막다"],
    ["외모가특이한", "우스꽝스럽게생긴", "이상하게생긴", "특이하게생긴", "웃기게생긴"]
  ];

  // 한글 조합 엔진 (두벌식 지원)
  const CHOSUNG = ["ㄱ","ㄲ","ㄴ","ㄷ","ㄸ","ㄹ","ㅁ","ㅂ","ㅃ","ㅅ","ㅆ","ㅇ","ㅈ","ㅉ","ㅊ","ㅋ","ㅌ","ㅍ","ㅎ"];
  const JUNGSUNG = ["ㅏ","ㅐ","ㅑ","ㅒ","ㅓ","ㅔ","ㅕ","ㅖ","ㅗ","ㅘ","ㅙ","ㅚ","ㅛ","ㅜ","ㅝ","ㅞ","ㅟ","ㅠ","ㅡ","ㅢ","ㅣ"];
  const JONGSUNG = ["","ㄱ","ㄲ","ㄳ","ㄴ","ㄵ","ㄶ","ㄷ","ㄹ","ㄺ","ㄻ","ㄼ","ㄽ","ㄾ","ㄿ","ㅀ","ㅁ","ㅂ","ㅄ","ㅅ","ㅆ","ㅇ","ㅈ","ㅊ","ㅋ","ㅌ","ㅍ","ㅎ"];

  const DOUBLE_JUNG = {{
    "ㅗㅏ": "ㅘ", "ㅗㅐ": "ㅙ", "ㅗㅣ": "ㅚ",
    "ㅜㅓ": "ㅝ", "ㅜㅔ": "ㅞ", "ㅜㅣ": "ㅟ",
    "ㅡㅣ": "ㅢ"
  }};
  const DOUBLE_JONG = {{
    "ㄱㅅ": "ㄳ", "ㄴㅈ": "ㄵ", "ㄴㅎ": "ㄶ",
    "ㄹㄱ": "ㄺ", "ㄹㅁ": "ㄻ", "ㄹㅂ": "ㄼ",
    "ㄹㅅ": "ㄽ", "ㄹㅌ": "ㄾ", "ㄹㅍ": "ㄹㅍ",
    "ㄹㅎ": "ㅀ", "ㅂㅅ": "ㅄ"
  }};
  const SPLIT_JONG = {{
    "ㄳ": ["ㄱ", "ㅅ"], "ㄵ": ["ㄴ", "ㅈ"], "ㄶ": ["ㄴ", "ㅎ"],
    "ㄺ": ["ㄹ", "ㄱ"], "ㄻ": ["ㄹ", "ㅁ"], "ㄼ": ["ㄹ", "ㅂ"],
    "ㄽ": ["ㄹ", "ㅅ"], "ㄾ": ["ㄹ", "ㅌ"], "ㄿ": ["ㄹ", "ㅍ"],
    "ㅀ": ["ㄹ", "ㅎ"], "ㅄ": ["ㅂ", "ㅅ"]
  }};

  let spellText = "";
  let koCommitted = "";
  let koComp = {{ cho: null, jung: null, jong: "" }};
  let koShift = false;
  let activeField = "spell";

  let currentIndex = 0;
  let timerInterval = null;
  let startTime = 0;
  let questionLoadedAt = 0;
  let results = [];
  let isTransitioning = false;
  let isQuizActive = false;
  let violationCount = 0;
  let availableVoices = [];

  document.getElementById("q-count").innerText = QUESTIONS.length;
  document.getElementById("q-total").innerText = QUESTIONS.length;

  function composeHangul(cho, jung, jong) {{
    if (!cho && !jung) return jong || "";
    if (cho && !jung) return cho;
    const cIdx = CHOSUNG.indexOf(cho);
    const jIdx = JUNGSUNG.indexOf(jung);
    const tIdx = jong ? JONGSUNG.indexOf(jong) : 0;
    if (cIdx < 0 || jIdx < 0 || tIdx < 0) return (cho || "") + (jung || "") + (jong || "");
    return String.fromCharCode(0xAC00 + (cIdx * 21 + jIdx) * 28 + tIdx);
  }}

  function getFullMeaningText() {{
    return koCommitted + composeHangul(koComp.cho, koComp.jung, koComp.jong);
  }}

  function renderDisplays() {{
    const spEl = document.getElementById("disp-spell");
    const mnEl = document.getElementById("disp-meaning");

    if (spellText) {{
      spEl.textContent = spellText;
    }} else {{
      spEl.innerHTML = '<span class="placeholder-txt">아래 영어 키보드로 입력하세요</span>';
    }}

    const fullKo = getFullMeaningText();
    if (fullKo) {{
      mnEl.textContent = fullKo;
    }} else {{
      mnEl.innerHTML = '<span class="placeholder-txt">아래 두벌식 한글 키보드로 입력하세요</span>';
    }}
  }}

  function selectTarget(field) {{
    activeField = field;
    const boxSp = document.getElementById("box-spell");
    const boxMn = document.getElementById("box-meaning");
    const panelEn = document.getElementById("panel-en");
    const panelKo = document.getElementById("panel-ko");

    if (field === "spell") {{
      boxSp.classList.add("active");
      boxMn.classList.remove("active");
      boxSp.querySelector(".answer-label").lastElementChild.textContent = "입력중";
      boxSp.querySelector(".answer-label").lastElementChild.style.color = "#2563eb";
      boxMn.querySelector(".answer-label").lastElementChild.textContent = "터치해서 선택";
      boxMn.querySelector(".answer-label").lastElementChild.style.color = "#6b7280";
      panelEn.style.display = "block";
      panelKo.style.display = "none";
    }} else {{
      boxMn.classList.add("active");
      boxSp.classList.remove("active");
      boxMn.querySelector(".answer-label").lastElementChild.textContent = "입력중";
      boxMn.querySelector(".answer-label").lastElementChild.style.color = "#2563eb";
      boxSp.querySelector(".answer-label").lastElementChild.textContent = "터치해서 선택";
      boxSp.querySelector(".answer-label").lastElementChild.style.color = "#6b7280";
      panelKo.style.display = "block";
      panelEn.style.display = "none";
    }}
  }}

  function pressEnKey(ch) {{
    selectTarget("spell");
    spellText += ch;
    renderDisplays();
  }}

  function backspaceEn() {{
    selectTarget("spell");
    spellText = spellText.slice(0, -1);
    renderDisplays();
  }}

  function clearEn() {{
    selectTarget("spell");
    spellText = "";
    renderDisplays();
  }}

  function flushKoComp() {{
    const cur = composeHangul(koComp.cho, koComp.jung, koComp.jong);
    if (cur) koCommitted += cur;
    koComp = {{ cho: null, jung: null, jong: "" }};
  }}

  function toggleKoShift() {{
    koShift = !koShift;
    buildKoKeyboard();
  }}

  function pressKoJamo(jamo) {{
    selectTarget("meaning");
    const isVowel = JUNGSUNG.includes(jamo);

    if (!isVowel) {{
      if (!koComp.cho && !koComp.jung) {{
        koComp.cho = jamo;
      }} else if (koComp.cho && !koComp.jung) {{
        flushKoComp();
        koComp.cho = jamo;
      }} else if (koComp.cho && koComp.jung && !koComp.jong) {{
        if (JONGSUNG.includes(jamo)) {{
          koComp.jong = jamo;
        }} else {{
          flushKoComp();
          koComp.cho = jamo;
        }}
      }} else if (koComp.cho && koComp.jung && koComp.jong) {{
        const combined = DOUBLE_JONG[koComp.jong + jamo];
        if (combined && JONGSUNG.includes(combined)) {{
          koComp.jong = combined;
        }} else {{
          flushKoComp();
          koComp.cho = jamo;
        }}
      }}
    }} else {{
      if (!koComp.cho && !koComp.jung) {{
        flushKoComp();
        koCommitted += jamo;
      }} else if (koComp.cho && !koComp.jung) {{
        koComp.jung = jamo;
      }} else if (koComp.cho && koComp.jung && !koComp.jong) {{
        const dbl = DOUBLE_JUNG[koComp.jung + jamo];
        if (dbl) {{
          koComp.jung = dbl;
        }} else {{
          flushKoComp();
          koCommitted += jamo;
        }}
      }} else if (koComp.cho && koComp.jung && koComp.jong) {{
        const split = SPLIT_JONG[koComp.jong];
        if (split) {{
          koComp.jong = split[0];
          flushKoComp();
          koComp.cho = split[1];
          koComp.jung = jamo;
        }} else if (CHOSUNG.includes(koComp.jong)) {{
          const nextCho = koComp.jong;
          koComp.jong = "";
          flushKoComp();
          koComp.cho = nextCho;
          koComp.jung = jamo;
        }} else {{
          flushKoComp();
          koCommitted += jamo;
        }}
      }}
    }}

    // 된소리/이중모음 1회 입력 후 쉬프트 자동 해제
    if (koShift) {{
      koShift = false;
      buildKoKeyboard();
    }}
    renderDisplays();
  }}

  function pressKoSpace() {{
    selectTarget("meaning");
    flushKoComp();
    koCommitted += " ";
    renderDisplays();
  }}

  function backspaceKo() {{
    selectTarget("meaning");
    if (koComp.jong) {{
      const split = SPLIT_JONG[koComp.jong];
      koComp.jong = split ? split[0] : "";
    }} else if (koComp.jung) {{
      koComp.jung = null;
    }} else if (koComp.cho) {{
      koComp.cho = null;
    }} else if (koCommitted.length > 0) {{
      koCommitted = koCommitted.slice(0, -1);
    }}
    renderDisplays();
  }}

  function clearKo() {{
    selectTarget("meaning");
    koCommitted = "";
    koComp = {{ cho: null, jung: null, jong: "" }};
    koShift = false;
    buildKoKeyboard();
    renderDisplays();
  }}

  function buildEnKeyboard() {{
    const enRows = [
      ["q","w","e","r","t","y","u","i","o","p"],
      ["a","s","d","f","g","h","j","k","l"],
      ["z","x","c","v","b","n","m","-"]
    ];
    const enContainer = document.getElementById("en-keys");
    enContainer.innerHTML = "";
    enRows.forEach(row => {{
      const div = document.createElement("div");
      div.className = "key-row";
      row.forEach(k => {{
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "key-btn";
        btn.textContent = k;
        btn.onclick = () => pressEnKey(k);
        div.appendChild(btn);
      }});
      enContainer.appendChild(div);
    }});
    const enBottom = document.createElement("div");
    enBottom.className = "key-row";
    enBottom.innerHTML = `
      <button type="button" class="key-btn key-wide" onclick="clearEn()">전체삭제</button>
      <button type="button" class="key-btn key-space" onclick="pressEnKey(' ')">공백 (Space)</button>
      <button type="button" class="key-btn key-wide" onclick="backspaceEn()">⌫ 지우기</button>
    `;
    enContainer.appendChild(enBottom);
  }}

  function buildKoKeyboard() {{
    // 실제 컴퓨터/스마트폰 두벌식 배열
    const row1 = koShift
      ? ["ㅃ","ㅉ","ㄸ","ㄲ","ㅆ","ㅛ","ㅕ","ㅑ","ㅒ","ㅖ"]
      : ["ㅂ","ㅈ","ㄷ","ㄱ","ㅅ","ㅛ","ㅕ","ㅑ","ㅐ","ㅔ"];
    const row2 = ["ㅁ","ㄴ","ㅇ","ㄹ","ㅎ","ㅗ","ㅓ","ㅏ","ㅣ"];
    const row3 = koShift
      ? ["ㅋ","ㅌ","ㅊ","ㅍ","ㅠ","ㅜ","ㅡ"]
      : ["ㅋ","ㅌ","ㅊ","ㅍ","ㅠ","ㅜ","ㅡ"];

    const koContainer = document.getElementById("ko-keys");
    koContainer.innerHTML = "";

    const d1 = document.createElement("div");
    d1.className = "key-row";
    row1.forEach(j => {{
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "key-btn";
      btn.textContent = j;
      btn.onclick = () => pressKoJamo(j);
      d1.appendChild(btn);
    }});
    koContainer.appendChild(d1);

    const d2 = document.createElement("div");
    d2.className = "key-row";
    row2.forEach(j => {{
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "key-btn";
      btn.textContent = j;
      btn.onclick = () => pressKoJamo(j);
      d2.appendChild(btn);
    }});
    koContainer.appendChild(d2);

    const d3 = document.createElement("div");
    d3.className = "key-row";
    const shiftBtn = document.createElement("button");
    shiftBtn.type = "button";
    shiftBtn.className = "key-btn key-shift" + (koShift ? " shift-on" : "");
    shiftBtn.textContent = "⇧";
    shiftBtn.onclick = toggleKoShift;
    d3.appendChild(shiftBtn);

    row3.forEach(j => {{
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "key-btn";
      btn.textContent = j;
      btn.onclick = () => pressKoJamo(j);
      d3.appendChild(btn);
    }});

    const bkBtn = document.createElement("button");
    bkBtn.type = "button";
    bkBtn.className = "key-btn key-wide";
    bkBtn.textContent = "⌫";
    bkBtn.onclick = backspaceKo;
    d3.appendChild(bkBtn);
    koContainer.appendChild(d3);

    const d4 = document.createElement("div");
    d4.className = "key-row";
    d4.innerHTML = `
      <button type="button" class="key-btn key-wide" onclick="clearKo()">전체삭제</button>
      <button type="button" class="key-btn key-space" onclick="pressKoSpace()">띄어쓰기</button>
    `;
    koContainer.appendChild(d4);
  }}

  buildEnKeyboard();
  buildKoKeyboard();

  function loadVoices() {{
    if (!("speechSynthesis" in window)) return;
    availableVoices = window.speechSynthesis.getVoices() || [];
  }}

  loadVoices();
  if ("speechSynthesis" in window && typeof window.speechSynthesis.onvoiceschanged !== "undefined") {{
    window.speechSynthesis.onvoiceschanged = loadVoices;
  }}

  function pickEnglishVoice() {{
    if (!availableVoices.length) loadVoices();
    return (
      availableVoices.find(v => v.lang === "en-US") ||
      availableVoices.find(v => v.lang && v.lang.toLowerCase().startsWith("en-us")) ||
      availableVoices.find(v => v.lang && v.lang.toLowerCase().startsWith("en")) ||
      null
    );
  }}

  function speakWord(text) {{
    const statusEl = document.getElementById("audio-status");
    if (!("speechSynthesis" in window)) {{
      if (statusEl) statusEl.innerText = "이 브라우저는 음성 합성을 지원하지 않습니다. 크롬/사파리로 열어주세요.";
      return;
    }}
    try {{
      window.speechSynthesis.cancel();
      const utter = new SpeechSynthesisUtterance(text);
      const voice = pickEnglishVoice();
      if (voice) {{
        utter.voice = voice;
        utter.lang = voice.lang;
      }} else {{
        utter.lang = "en-US";
      }}
      utter.rate = 0.9;
      utter.pitch = 1.0;
      utter.volume = 1.0;

      utter.onstart = () => {{
        if (statusEl) statusEl.innerText = "🔊 발음 재생 중...";
      }};
      utter.onend = () => {{
        if (statusEl) statusEl.innerText = "안 들리면 '발음 다시 듣기'를 눌러주세요.";
      }};
      utter.onerror = () => {{
        if (statusEl) statusEl.innerText = "음성 재생이 제한되었습니다. '발음 다시 듣기' 버튼을 눌러주세요.";
      }};

      setTimeout(() => {{
        window.speechSynthesis.speak(utter);
      }}, 60);
    }} catch (err) {{
      if (statusEl) statusEl.innerText = "음성 재생 중 오류가 발생했습니다. 버튼을 다시 눌러주세요.";
    }}
  }}

  function speakCurrent() {{
    if (currentIndex < QUESTIONS.length) {{
      speakWord(QUESTIONS[currentIndex].word);
    }}
  }}

  function enterFullscreenSafely() {{
    const root = document.documentElement;
    if (root.requestFullscreen && !document.fullscreenElement) {{
      root.requestFullscreen().catch(() => {{}});
    }}
  }}

  function startQuiz() {{
    if ("speechSynthesis" in window) {{
      loadVoices();
      const warmup = new SpeechSynthesisUtterance(" ");
      warmup.lang = "en-US";
      warmup.volume = 0.01;
      window.speechSynthesis.speak(warmup);
    }}
    enterFullscreenSafely();
    document.getElementById("start-screen").style.display = "none";
    document.getElementById("quiz-screen").style.display = "block";
    currentIndex = 0;
    results = [];
    violationCount = 0;
    isQuizActive = true;
    loadQuestion();
  }}

  function loadQuestion() {{
    isTransitioning = false;
    spellText = "";
    koCommitted = "";
    koComp = {{ cho: null, jung: null, jong: "" }};
    koShift = false;
    buildKoKeyboard();
    renderDisplays();
    selectTarget("spell");

    const q = QUESTIONS[currentIndex];
    document.getElementById("q-num").innerText = currentIndex + 1;
    document.getElementById("q-meta").innerText = `(${{q.lesson}} · ${{q.score}}점)`;

    speakWord(q.word);

    const now = performance.now();
    startTime = now;
    questionLoadedAt = now;
    clearInterval(timerInterval);
    updateTimerUI(TIME_LIMIT);

    timerInterval = setInterval(() => {{
      const elapsed = (performance.now() - startTime) / 1000;
      const remain = Math.max(0, TIME_LIMIT - elapsed);
      updateTimerUI(remain);
      if (remain <= 0) {{
        clearInterval(timerInterval);
        submitCurrent({{ isTimeout: true, isViolation: false }});
      }}
    }}, 50);
  }}

  function updateTimerUI(remain) {{
    const timerText = document.getElementById("timer-text");
    const bar = document.getElementById("progress-bar");
    timerText.innerText = `⏱️ ${{remain.toFixed(1)}}초`;
    const pct = (remain / TIME_LIMIT) * 100;
    bar.style.width = pct + "%";

    if (remain <= 4.0) {{
      timerText.classList.add("timer-danger");
      bar.style.backgroundColor = "#dc2626";
    }} else {{
      timerText.classList.remove("timer-danger");
      bar.style.backgroundColor = "#2563eb";
    }}
  }}

  function normalizeSpell(s) {{
    return s.toLowerCase().replace(/[^a-z0-9]/g, "");
  }}

  function normalizeKorean(text) {{
    return text
      .toLowerCase()
      .replace(/\(.*?\)/g, "")
      .replace(/[~·.,;!?'"\s]/g, "")
      .replace(/^(을|를|에|에게|와|과|의|한|하게)/, "");
  }}

  function getKoreanStem(word) {{
    let w = normalizeKorean(word);
    w = w.replace(/(하다|되다|시키다|스럽다|스러운|한|하는|된|되는|인|있는|없는|다|해|함|됨)$/, "");
    return w;
  }}

  function expandSynonyms(cleanTerm) {{
    const expanded = new Set([cleanTerm]);
    const stem = getKoreanStem(cleanTerm);
    if (stem.length >= 2) expanded.add(stem);

    for (const group of SYNONYM_GROUPS) {{
      const normGroup = group.map(g => normalizeKorean(g));
      const stemGroup = group.map(g => getKoreanStem(g)).filter(s => s.length >= 2);
      if (
        normGroup.includes(cleanTerm) ||
        (stem.length >= 2 && stemGroup.includes(stem))
      ) {{
        normGroup.forEach(item => expanded.add(item));
        stemGroup.forEach(item => expanded.add(item));
      }}
    }}
    return Array.from(expanded);
  }}

  function checkMeaning(userInput, targetMeaning) {{
    const userParts = userInput
      .split(/[,;/]/)
      .map(p => normalizeKorean(p))
      .filter(Boolean);

    if (userParts.length === 0) return false;

    const strippedTarget = targetMeaning.replace(/\(.*?\)/g, "");
    const targetParts = strippedTarget
      .split(/[,;/]/)
      .map(p => normalizeKorean(p))
      .filter(Boolean);

    const allowedSet = new Set();
    for (const tp of targetParts) {{
      expandSynonyms(tp).forEach(v => allowedSet.add(v));
    }}
    const allowedList = Array.from(allowedSet).filter(Boolean);

    for (const up of userParts) {{
      const userVariants = expandSynonyms(up);
      for (const uv of userVariants) {{
        if (!uv) continue;
        if (allowedList.includes(uv)) return true;

        for (const av of allowedList) {{
          if (uv.length >= 2 && av.length >= 2) {{
            if (uv.includes(av) || av.includes(uv)) {{
              return true;
            }}
          }}
        }}
      }}
    }}
    return false;
  }}

  function submitCurrent({{ isTimeout = false, isViolation = false }}) {{
    if (!isQuizActive || isTransitioning) return;
    isTransitioning = true;
    clearInterval(timerInterval);

    if (isViolation) {{
      violationCount += 1;
    }}

    flushKoComp();
    const q = QUESTIONS[currentIndex];
    const userSpell = spellText.trim();
    const userMeaning = koCommitted.trim();

    const spellOk = !isViolation && (normalizeSpell(userSpell) === normalizeSpell(q.word));
    const meaningOk = !isViolation && checkMeaning(userMeaning, q.meaning);
    const isCorrect = !isViolation && spellOk && meaningOk;

    results.push({{
      index: currentIndex + 1,
      lesson: q.lesson,
      word: q.word,
      meaning: q.meaning,
      score: q.score,
      userSpell: isViolation ? "(화면 이탈 무효)" : (userSpell || "(미입력)"),
      userMeaning: isViolation ? "(화면 이탈 무효)" : (userMeaning || "(미입력)"),
      spellOk,
      meaningOk,
      isCorrect,
      isTimeout,
      isViolation
    }});

    currentIndex++;
    if (currentIndex < QUESTIONS.length) {{
      loadQuestion();
    }} else {{
      showResults();
    }}
  }}

  function handleStrictViolation() {{
    if (!isQuizActive || isTransitioning) return;
    if (performance.now() - questionLoadedAt < 400) return;
    submitCurrent({{ isTimeout: false, isViolation: true }});
  }}

  document.addEventListener("visibilitychange", () => {{
    if (document.hidden) {{
      handleStrictViolation();
    }}
  }});

  window.addEventListener("blur", () => {{
    handleStrictViolation();
  }});

  document.addEventListener("fullscreenchange", () => {{
    if (!document.fullscreenElement && isQuizActive && !isTransitioning) {{
      handleStrictViolation();
    }}
  }});

  function showResults() {{
    isQuizActive = false;
    window.speechSynthesis.cancel();
    if (document.fullscreenElement && document.exitFullscreen) {{
      document.exitFullscreen().catch(() => {{}});
    }}
    document.getElementById("quiz-screen").style.display = "none";
    document.getElementById("result-screen").style.display = "block";

    const totalScore = results.reduce((acc, r) => acc + (r.isCorrect ? r.score : 0), 0);
    const correctCount = results.filter(r => r.isCorrect).length;

    document.getElementById("final-score").innerText = totalScore;
    document.getElementById("summary-text").innerText =
      `총 ${{results.length}}문항 중 ${{correctCount}}문항 정답 (스펠링·뜻 모두 정답 시 배점 인정)`;

    const banner = document.getElementById("violation-summary");
    banner.style.display = "block";
    if (violationCount > 0) {{
      banner.style.background = "#fef2f2";
      banner.style.borderColor = "#fecaca";
      banner.style.color = "#991b1b";
      banner.innerText = `⚠️ 화면 이탈 감지 횟수: ${{violationCount}}회 (이탈된 문항은 0점 처리됨)`;
    }} else {{
      banner.style.background = "#f0fdf4";
      banner.style.borderColor = "#bbf7d0";
      banner.style.color = "#166534";
      banner.innerText = `✅ 화면 이탈 감지 횟수: 0회 (정상 응시)`;
    }}

    renderTable(results);
  }}

  function renderTable(list) {{
    const tbody = document.getElementById("result-tbody");
    tbody.innerHTML = "";
    list.forEach(r => {{
      const tr = document.createElement("tr");
      const spellMark = r.spellOk ? "✅" : "❌";
      const meanMark = r.meaningOk ? "✅" : "❌";
      let statusLabel = "오답";
      if (r.isCorrect) statusLabel = `+${{r.score}}점`;
      else if (r.isViolation) statusLabel = "화면이탈(0점)";
      else if (r.isTimeout) statusLabel = "시간초과";

      tr.innerHTML = `
        <td>${{r.index}}</td>
        <td>${{r.score}}점</td>
        <td>
          <strong>${{r.word}}</strong> <span style="color:#6b7280; font-size:11px;">(${{r.lesson}})</span><br/>
          <span style="color:#374151;">${{r.meaning}}</span>
        </td>
        <td>
          ${{spellMark}} ${{r.userSpell}}<br/>
          ${{meanMark}} ${{r.userMeaning}}
        </td>
        <td class="${{r.isCorrect ? 'ok' : 'no'}}">
          ${{statusLabel}}
        </td>
      `;
      tbody.appendChild(tr);
    }});
  }}

  function filterWrong(onlyWrong) {{
    if (onlyWrong) {{
      renderTable(results.filter(r => !r.isCorrect));
    }} else {{
      renderTable(results);
    }}
  }}
</script>
</body>
</html>
"""

components.html(html_code, height=820, scrolling=True)

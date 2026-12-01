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
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 720px;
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
<style>
  * {{
    box-sizing: border-box;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Noto Sans KR", sans-serif;
  }}
  body {{
    margin: 0;
    padding: 4px;
    background: transparent;
    color: #1f2937;
  }}
  .card {{
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 16px;
    padding: 24px;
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
    font-size: 13px;
    padding: 5px 12px;
    border-radius: 999px;
    margin-bottom: 10px;
  }}
  .title {{
    font-size: 22px;
    font-weight: 800;
    margin: 8px 0 12px;
    color: #111827;
  }}
  .desc {{
    font-size: 14px;
    color: #4b5563;
    line-height: 1.6;
    margin-bottom: 20px;
  }}
  .btn {{
    background: #2563eb;
    color: #ffffff;
    border: none;
    border-radius: 10px;
    padding: 13px 24px;
    font-size: 16px;
    font-weight: 700;
    cursor: pointer;
    transition: background 0.15s;
  }}
  .btn:hover {{
    background: #1d4ed8;
  }}
  .btn-sub {{
    background: #f3f4f6;
    color: #1f2937;
    border: 1px solid #d1d5db;
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 14px;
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
    margin-bottom: 14px;
    font-size: 14px;
    font-weight: 700;
  }}
  .timer-box {{
    font-size: 18px;
    font-weight: 800;
    color: #2563eb;
  }}
  .timer-danger {{
    color: #dc2626 !important;
  }}
  .progress-wrap {{
    width: 100%;
    height: 10px;
    background: #e5e7eb;
    border-radius: 999px;
    overflow: hidden;
    margin-bottom: 20px;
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
    padding: 16px;
    text-align: center;
    margin-bottom: 18px;
  }}
  .input-group {{
    margin-bottom: 14px;
  }}
  .input-group label {{
    display: block;
    font-size: 13px;
    font-weight: 700;
    color: #374151;
    margin-bottom: 6px;
  }}
  .input-group input {{
    width: 100%;
    padding: 12px 14px;
    font-size: 16px;
    border: 2px solid #d1d5db;
    border-radius: 10px;
    outline: none;
  }}
  .input-group input:focus {{
    border-color: #2563eb;
  }}
  .score-big {{
    font-size: 42px;
    font-weight: 900;
    color: #2563eb;
    margin: 8px 0;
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
    margin-top: 6px;
  }}
</style>
</head>
<body>

<div id="start-screen" class="card center">
  <div class="badge">6과 · 7과 · 8과 통합 출제 | 제한시간 10초</div>
  <div class="title">발음을 듣고 스펠링과 뜻을 입력하세요</div>
  <div class="desc">
    • 총 <strong id="q-count">0</strong>문항 / 난이도별 배점(1~3점) 합계 <strong>100점</strong> 자동 구성<br/>
    • 문제가 시작되면 <strong>영어 발음</strong>이 자동으로 재생됩니다.<br/>
    • <strong>10초</strong> 안에 <strong>영어 스펠링</strong>과 <strong>한글 뜻</strong>을 모두 입력해야 득점합니다.<br/>
    • Enter 키를 누르면 다음 입력칸 또는 다음 문제로 빠르게 이동합니다.
  </div>
  <button class="btn" onclick="startQuiz()">▶️ 테스트 시작하기 (소리 켜짐)</button>
</div>

<div id="quiz-screen" class="card" style="display:none;">
  <div class="top-bar">
    <div>
      문제 <span id="q-num">1</span> / <span id="q-total">0</span>
      <span id="q-meta" style="margin-left:8px; color:#6b7280; font-weight:600;"></span>
    </div>
    <div id="timer-text" class="timer-box">⏱️ 10.0초</div>
  </div>

  <div class="progress-wrap">
    <div id="progress-bar" class="progress-bar"></div>
  </div>

  <div class="audio-area">
    <button type="button" class="btn-sub" onclick="speakCurrent()">🔊 발음 다시 듣기</button>
    <div id="audio-status" class="hint-small">발음이 안 들리면 기기 음량(아이폰은 무음 스위치)을 확인하고 버튼을 눌러주세요.</div>
  </div>

  <div class="input-group">
    <label for="ans-spell">1. 영어 스펠링</label>
    <input type="text" id="ans-spell" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" placeholder="들리는 영어 단어/숙어를 입력하세요" />
  </div>

  <div class="input-group">
    <label for="ans-meaning">2. 한글 뜻</label>
    <input type="text" id="ans-meaning" autocomplete="off" placeholder="한글 뜻을 입력하세요 (예: 공유하다)" />
  </div>

  <div style="text-align:right; margin-top:16px;">
    <button type="button" class="btn" style="padding:10px 20px; font-size:15px;" onclick="submitCurrent(false)">제출 및 다음 문제 →</button>
  </div>
</div>

<div id="result-screen" class="card" style="display:none;">
  <div class="center">
    <div class="badge">채점 완료</div>
    <div class="score-big"><span id="final-score">0</span>점 <span style="font-size:20px; color:#6b7280;">/ 100점</span></div>
    <div id="summary-text" class="desc" style="margin-bottom:12px;"></div>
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
          <th style="width:55px;">결과</th>
        </tr>
      </thead>
      <tbody id="result-tbody"></tbody>
    </table>
  </div>
</div>

<script>
  const QUESTIONS = {quiz_json};
  const TIME_LIMIT = 10.0;

  let currentIndex = 0;
  let timerInterval = null;
  let startTime = 0;
  let results = [];
  let isTransitioning = false;
  let availableVoices = [];

  document.getElementById("q-count").innerText = QUESTIONS.length;
  document.getElementById("q-total").innerText = QUESTIONS.length;

  function loadVoices() {{
    if (!("speechSynthesis" in window)) return;
    availableVoices = window.speechSynthesis.getVoices() || [];
  }}

  loadVoices();
  if ("speechSynthesis" in window && typeof window.speechSynthesis.onvoiceschanged !== "undefined") {{
    window.speechSynthesis.onvoiceschanged = loadVoices;
  }}

  function pickEnglishVoice() {{
    if (!availableVoices.length) {{
      loadVoices();
    }}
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

  function startQuiz() {{
    if ("speechSynthesis" in window) {{
      loadVoices();
      const warmup = new SpeechSynthesisUtterance(" ");
      warmup.lang = "en-US";
      warmup.volume = 0.01;
      window.speechSynthesis.speak(warmup);
    }}
    document.getElementById("start-screen").style.display = "none";
    document.getElementById("quiz-screen").style.display = "block";
    currentIndex = 0;
    results = [];
    loadQuestion();
  }}

  function loadQuestion() {{
    isTransitioning = false;
    const q = QUESTIONS[currentIndex];
    document.getElementById("q-num").innerText = currentIndex + 1;
    document.getElementById("q-meta").innerText = `(${{q.lesson}} · ${{q.score}}점)`;

    const spellInput = document.getElementById("ans-spell");
    const meaningInput = document.getElementById("ans-meaning");
    spellInput.value = "";
    meaningInput.value = "";
    spellInput.focus();

    speakWord(q.word);

    startTime = performance.now();
    clearInterval(timerInterval);
    updateTimerUI(TIME_LIMIT);

    timerInterval = setInterval(() => {{
      const elapsed = (performance.now() - startTime) / 1000;
      const remain = Math.max(0, TIME_LIMIT - elapsed);
      updateTimerUI(remain);
      if (remain <= 0) {{
        clearInterval(timerInterval);
        submitCurrent(true);
      }}
    }}, 50);
  }}

  function updateTimerUI(remain) {{
    const timerText = document.getElementById("timer-text");
    const bar = document.getElementById("progress-bar");
    timerText.innerText = `⏱️ ${{remain.toFixed(1)}}초`;
    const pct = (remain / TIME_LIMIT) * 100;
    bar.style.width = pct + "%";

    if (remain <= 3.0) {{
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

  function checkMeaning(userInput, targetMeaning) {{
    const cleanUser = userInput.replace(/\\s+/g, "").replace(/[~·.,;()]/g, "");
    if (!cleanUser) return false;

    const strippedTarget = targetMeaning.replace(/\\(.*?\\)/g, "");
    const candidates = strippedTarget.split(/[,;/]/).map(part =>
      part.replace(/[~·.\\s]/g, "").trim()
    ).filter(Boolean);

    for (const cand of candidates) {{
      if (cleanUser === cand) return true;
      const core = cand.replace(/^(을|를|에|와|과|의|한)/, "");
      if (core.length >= 2 && (cleanUser.includes(core) || (core.includes(cleanUser) && cleanUser.length >= 2))) {{
        return true;
      }}
    }}
    return false;
  }}

  function submitCurrent(isTimeout) {{
    if (isTransitioning) return;
    isTransitioning = true;
    clearInterval(timerInterval);

    const q = QUESTIONS[currentIndex];
    const userSpell = document.getElementById("ans-spell").value.trim();
    const userMeaning = document.getElementById("ans-meaning").value.trim();

    const spellOk = normalizeSpell(userSpell) === normalizeSpell(q.word);
    const meaningOk = checkMeaning(userMeaning, q.meaning);
    const isCorrect = spellOk && meaningOk;

    results.push({{
      index: currentIndex + 1,
      lesson: q.lesson,
      word: q.word,
      meaning: q.meaning,
      score: q.score,
      userSpell: userSpell || "(미입력)",
      userMeaning: userMeaning || "(미입력)",
      spellOk,
      meaningOk,
      isCorrect,
      isTimeout
    }});

    currentIndex++;
    if (currentIndex < QUESTIONS.length) {{
      loadQuestion();
    }} else {{
      showResults();
    }}
  }}

  function showResults() {{
    window.speechSynthesis.cancel();
    document.getElementById("quiz-screen").style.display = "none";
    document.getElementById("result-screen").style.display = "block";

    const totalScore = results.reduce((acc, r) => acc + (r.isCorrect ? r.score : 0), 0);
    const correctCount = results.filter(r => r.isCorrect).length;

    document.getElementById("final-score").innerText = totalScore;
    document.getElementById("summary-text").innerText =
      `총 ${{results.length}}문항 중 ${{correctCount}}문항 정답 (스펠링·뜻 모두 정답 시 배점 인정)`;

    renderTable(results);
  }}

  function renderTable(list) {{
    const tbody = document.getElementById("result-tbody");
    tbody.innerHTML = "";
    list.forEach(r => {{
      const tr = document.createElement("tr");
      const spellMark = r.spellOk ? "✅" : "❌";
      const meanMark = r.meaningOk ? "✅" : "❌";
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
          ${{r.isCorrect ? '+' + r.score + '점' : (r.isTimeout ? '시간초과' : '오답')}}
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

  document.getElementById("ans-spell").addEventListener("keydown", function(e) {{
    if (e.key === "Enter") {{
      e.preventDefault();
      document.getElementById("ans-meaning").focus();
    }}
  }});

  document.getElementById("ans-meaning").addEventListener("keydown", function(e) {{
    if (e.key === "Enter") {{
      e.preventDefault();
      submitCurrent(false);
    }}
  }});
</script>
</body>
</html>
"""

components.html(html_code, height=780, scrolling=True)

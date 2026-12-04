# AI 가계부 도우미 – 웹 배포용 (ChatGPT + Python 자동화 과정 5일차)
# 가상 자료 전용 실습 도구입니다. 실제 개인 금융 자료를 올리지 않습니다.

# ───────────────────────── 설정: 여기만 고쳐서 내 도구로 만듭니다 ─────────────────────────
앱_제목 = "AI 가계부 도우미"
리포트_조건 = """- 요약 3문장 + 절약 팁 2개 (팁은 "팁:"으로 시작)
- 표에 없는 숫자는 쓰지 않기, 금액은 천 단위 콤마
- 가장 많이 쓴 카테고리와 그 비중을 언급하기
- 나무라는 말투가 아니라 응원하는 말투로"""
뉴스_기본키워드 = "생성형 AI"
급증배수 = 2          # 카테고리 월 지출이 전월의 몇 배 이상이면 '급증'
쏠림비율 = 0.2        # 한 가게가 전체 지출의 몇 % 이상이면 '쏠림'
고액기준 = 200_000    # 이 금액 이상이면 '고액'
상담_조건 = """- 자료에 없는 내용은 "자료에 없어 답하기 어렵습니다"라고 말하기
- 숫자는 자료의 숫자를 그대로 쓰고, 금액은 천 단위 콤마
- 3~5문장, 응원하는 말투"""
# ─────────────────────────────────────────────────────────────────────────────────

import os, json, time, datetime, tempfile, urllib.parse
import numpy as np, pandas as pd
import plotly.express as px
import feedparser
import gradio as gr
from docx import Document
from docx.oxml.ns import qn

AI_모델 = os.environ.get("GEMINI_MODEL", "gemini-flash-latest")


def ai_호출(프롬프트, 재시도=3):
    """환경 변수 GOOGLE_API_KEY로 Gemini를 부른다. 사용량 제한에 걸리면 잠시 기다렸다 다시 시도한다."""
    global _클라이언트
    키 = os.environ.get("GOOGLE_API_KEY")
    if not 키:
        return "(AI 키가 설정되지 않아 AI 문장을 만들지 못했습니다. 서버 환경 변수 GOOGLE_API_KEY를 확인하세요.)"
    from google import genai
    if _클라이언트 is None:
        _클라이언트 = genai.Client(api_key=키)       # 변수에 담아 두어야 연결이 닫히지 않는다
    for 번째 in range(재시도):
        try:
            응답 = _클라이언트.models.generate_content(model=AI_모델, contents=프롬프트)
            return 응답.text or "(AI가 빈 답을 보냈습니다. 다시 눌러 주세요.)"
        except Exception as 오류:
            글 = str(오류).lower()
            if not any(단어 in 글 for 단어 in ["429", "quota", "rate", "resource_exhausted", "exhausted"]):
                return f"(AI 호출 중 오류가 났습니다: {str(오류)[:100]})"
            time.sleep(10 * (번째 + 1))
    return "(AI 사용량 제한에 걸렸습니다. 1분쯤 뒤에 다시 눌러 주세요.)"

def json_추출(답):
    """AI의 답에서 JSON 부분만 꺼내 파이썬 자료로 바꾼다."""
    시작 = min([i for i in (답.find("["), 답.find("{")) if i >= 0])
    끝 = max(답.rfind("]"), 답.rfind("}"))
    return json.loads(답[시작:끝 + 1])


def 경로(파일):
    if 파일 is None:
        return None
    return 파일 if isinstance(파일, str) else 파일.name


def 가상데이터_만들기(폴더="data", seed=2026):
    """2025년 한 해의 가상 카드 사용 내역과 가계부를 만든다."""
    rng = np.random.default_rng(seed)
    os.makedirs(폴더, exist_ok=True)
    가게 = [  # 가맹점, 카테고리, 최소, 최대, 월 횟수, 심야 비율
        ("한빛마트", "식비", 60000, 160000, 5, 0), ("동네반찬가게", "식비", 10000, 30000, 3, 0), ("김밥나라", "식비", 5000, 12000, 4, 0),
        ("행복분식", "식비", 6000, 15000, 3, 0), ("별빛커피", "카페", 4000, 7000, 8, 0), ("모닝베이커리", "카페", 5000, 15000, 3, 0),
        ("배달특급", "배달", 15000, 35000, 4, 0.3), ("24시편의점", "편의점", 2000, 12000, 6, 0.3), ("교통카드충전", "교통", 10000, 30000, 4, 0),
        ("온라인쇼핑몰", "쇼핑", 15000, 90000, 3, 0), ("옷가게봄날", "쇼핑", 30000, 120000, 1, 0), ("시네마천국", "문화", 12000, 30000, 1, 0),
        ("서점한권", "문화", 12000, 40000, 1, 0), ("튼튼의원", "의료", 5000, 25000, 1, 0), ("온누리약국", "의료", 3000, 20000, 1, 0),
        ("깔끔세탁", "생활", 8000, 20000, 2, 0)]
    행 = []
    for 월 in range(1, 13):
        날들 = pd.date_range(f"2025-{월:02d}-01", periods=pd.Period(f"2025-{월:02d}").days_in_month)
        for 이름, 분류, 최소, 최대, 횟수, 심야 in 가게:
            for d in rng.choice(날들, 횟수):
                시 = int(rng.choice([23, 0, 1])) if rng.random() < 심야 else int(rng.integers(8, 22))
                금액 = int(rng.integers(최소, 최대) // 100 * 100)
                행.append([pd.Timestamp(d), f"{시:02d}:{int(rng.integers(0, 60)):02d}", 이름, 분류, 금액])
        # 매달 같은 날, 같은 금액으로 나가는 정기 결제
        for 이름, 분류, 금액, 일 in [("통신요금", "통신", 55000, 25), ("스트림플러스", "문화", 13500, 5), ("클라우드박스", "생활", 2900, 12), ("핏메이트", "건강", 9900, 20)]:
            행.append([pd.Timestamp(2025, 월, 일), "09:00", 이름, 분류, 금액])
    df = pd.DataFrame(행, columns=["사용일자", "사용시각", "가맹점", "카테고리", "금액"])
    # 심어 둔 신호: 11월 쇼핑 급증, 7월 여행, 큰 금액 결제
    df.loc[(df["카테고리"] == "쇼핑") & (df["사용일자"].dt.month == 11), "금액"] *= 3
    추가 = [[pd.Timestamp(2025, 7, 3), "14:20", "하늘항공", "여행", 680000], [pd.Timestamp(2025, 7, 19), "16:05", "바다호텔", "여행", 220000],
            [pd.Timestamp(2025, 7, 20), "11:30", "바다호텔", "여행", 220000], [pd.Timestamp(2025, 11, 28), "19:40", "전자랜드", "쇼핑", 1290000]]
    df = pd.concat([df, pd.DataFrame(추가, columns=df.columns)], ignore_index=True).sort_values(["사용일자", "사용시각"]).reset_index(drop=True)

    # 2~3일차용: 월별 카드 내역 12개 / 4일차용: 1년 카드 명세서
    for 월 in range(1, 13):
        m = df[df["사용일자"].dt.month == 월].copy()
        m["사용일자"] = m["사용일자"].dt.date
        m.to_excel(f"{폴더}/카드내역_2025_{월:02d}.xlsx", index=False)
    명세서 = df.copy(); 명세서["사용일자"] = 명세서["사용일자"].dt.date
    명세서.to_excel(f"{폴더}/카드명세서.xlsx", index=False)

    # 4일차용: 손으로 적은 가계부 (구독 결제와 일부 결제를 빠뜨리고, 현금 지출을 더한 지저분한 기록)
    구독 = df["가맹점"].isin(["스트림플러스", "클라우드박스", "핏메이트"])
    빠뜨림 = rng.choice(df.index[~구독], 15, replace=False)
    장부 = df[~구독].drop(index=빠뜨림).copy()
    장부["결제수단"] = "카드"
    현금 = [[pd.Timestamp(2025, int(m), int(d)), "", g, c, int(rng.integers(a, b) // 100 * 100), "현금"]
            for (g, c, a, b) in [("전통시장", "식비", 5000, 30000), ("미용실", "생활", 15000, 25000), ("붕어빵가게", "식비", 2000, 5000), ("동네세탁소", "생활", 5000, 12000)]
            for m, d in zip(rng.integers(1, 13, 5), rng.integers(1, 28, 5))]
    장부 = pd.concat([장부, pd.DataFrame(현금, columns=list(df.columns) + ["결제수단"])], ignore_index=True)
    장부 = 장부.sort_values("사용일자").reset_index(drop=True).rename(columns={"사용일자": "날짜"}).drop(columns="사용시각")
    장부["날짜"] = 장부["날짜"].dt.strftime("%Y-%m-%d")
    a = rng.choice(장부.index, 200, replace=False); 장부.loc[a, "날짜"] = 장부.loc[a, "날짜"].str.replace("-", ".")
    장부["금액"] = 장부["금액"].astype(object)
    b = rng.choice(장부.index, 150, replace=False); 장부.loc[b, "금액"] = [f"{v:,}원" for v in 장부.loc[b, "금액"]]
    장부.loc[rng.choice(장부.index, 10, replace=False), "카테고리"] = np.nan
    장부 = pd.concat([장부, 장부.sample(15, random_state=seed)], ignore_index=True)
    장부.to_excel(f"{폴더}/내가계부.xlsx", index=False)
    # print(f"실습 준비 완료: 월별 카드 내역 12개, 카드명세서 {len(명세서):,}건, 내가계부 {len(장부):,}행")


예시폴더 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
if not os.path.exists(os.path.join(예시폴더, "카드명세서.xlsx")):
    가상데이터_만들기(예시폴더)
예시파일 = [os.path.join(예시폴더, f) for f in ("카드내역_2025_07.xlsx", "카드내역_2025_11.xlsx", "카드명세서.xlsx")]


# ───────────────────────── 탭 1: 월간 리포트 (3일차) ─────────────────────────
def 가맹점_요약(표):
    return (표.groupby("가맹점")
              .agg(카테고리=("카테고리", "first"), 합계=("금액", "sum"), 건수=("금액", "count"))
              .sort_values("합계", ascending=False).reset_index())


def 한글_글꼴(문서, 글꼴="맑은 고딕"):
    """Word에서 한글이 네모로 깨지지 않게 기본값과 모든 스타일의 글꼴을 직접 지정한다."""
    for 스타일 in 문서.styles:
        if hasattr(스타일, "font"):
            스타일.font.name = 글꼴                       # 스타일마다 글꼴 칸을 만든다
    for rFonts in 문서.styles.element.iter(qn("w:rFonts")):
        for 속성 in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            rFonts.attrib.pop(qn(속성), None)               # 테마 글꼴 지정을 지우고
        for 속성 in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rFonts.set(qn(속성), 글꼴)                       # 한글 글꼴로 직접 지정
    for 언어 in 문서.styles.element.iter(qn("w:lang")):
        언어.set(qn("w:eastAsia"), "ko-KR")                # 동아시아 언어를 한국어로
    return 문서


def 카테고리_요약(표):
    요약 = 표.groupby("카테고리")["금액"].agg(합계="sum", 건수="count").sort_values("합계", ascending=False).reset_index()
    요약["비중(%)"] = (요약["합계"] / 요약["합계"].sum() * 100).round(1)
    return 요약


def 리포트_문서(분류표, 상위가게, 요약문, 기간, 저장="월간_소비_리포트.docx"):
    문서 = 한글_글꼴(Document())                    # 한글 깨짐 방지
    문서.add_heading("월간 소비 리포트", level=0)
    문서.add_paragraph(f"기간: {기간}")
    문서.add_paragraph(f"총지출: {분류표['합계'].sum():,}원")
    문서.add_heading("1. 한눈에 보기", level=1)
    문서.add_paragraph(요약문)
    문서.add_heading("2. 카테고리별 지출", level=1)
    표 = 문서.add_table(rows=1, cols=4)
    표.style = "Table Grid"
    for 칸, 제목 in zip(표.rows[0].cells, ["카테고리", "합계", "건수", "비중(%)"]):
        칸.text = 제목
    for 행 in 분류표.itertuples(index=False):
        칸들 = 표.add_row().cells
        칸들[0].text, 칸들[1].text, 칸들[2].text, 칸들[3].text = 행.카테고리, f"{행.합계:,}", str(행.건수), str(행._3)
    문서.add_heading("3. 많이 쓴 가게 5곳", level=1)
    for 행 in 상위가게.head(5).itertuples(index=False):
        문서.add_paragraph(f"{행.가맹점} ({행.카테고리}) {행.합계:,}원, {행.건수}건", style="List Bullet")
    문서.add_paragraph("※ 가상 자료로 만든 리포트입니다. AI가 쓴 문장은 수치를 표와 대조해 확인합니다.")
    문서.save(저장)
    return 저장


def 요약_문단(분류표):
    표 = 분류표.copy()
    표["합계"] = 표["합계"].map("{:,}".format)                 # 금액에 콤마를 넣어 넘긴다.
    프롬프트 = f"""당신은 친절한 가계부 코치입니다.
아래 표는 한 달 동안의 카테고리별 카드 지출입니다. 리포트의 '한눈에 보기' 문단을 쓰세요.

조건
{리포트_조건}

표
{표.to_string(index=False)}
"""
    return ai_호출(프롬프트).strip()


def 리포트_만들기(엑셀):
    """카드 내역 엑셀 → 카테고리 집계 → 가게 집계 → AI 요약 → Word 저장. 저장 경로를 돌려준다."""
    엑셀경로 = 경로(엑셀)
    표 = pd.read_excel(엑셀경로)
    표["사용일자"] = pd.to_datetime(표["사용일자"])
    분류표 = 카테고리_요약(표)
    기간 = f"{표['사용일자'].min():%Y년 %m월 %d일} ~ {표['사용일자'].max():%Y년 %m월 %d일}"
    이름 = os.path.splitext(os.path.basename(엑셀경로))[0]
    저장 = os.path.join(tempfile.mkdtemp(), f"리포트_{이름}.docx")
    return 리포트_문서(분류표, 가맹점_요약(표), 요약_문단(분류표), 기간, 저장)


def 리포트_탭(파일):
    if 파일 is None:
        raise gr.Error("파일을 먼저 올려 주세요")
    return 리포트_만들기(파일)


# ───────────────────────── 탭 2: 소비 패턴 (4일차) ─────────────────────────
def 패턴_찾기(표, 급증배수=급증배수, 쏠림비율=쏠림비율, 고액기준=고액기준):
    표 = 표.copy()
    월합계 = 표.groupby(["카테고리", "월"])["금액"].sum().unstack(fill_value=0)
    배수 = 월합계 / 월합계.shift(axis=1)                                  # 전월 대비 몇 배
    급증목록 = {묶음 for 묶음, 값 in 배수.stack().items() if 값 >= 급증배수}
    표["급증"] = [(분류, 월) in 급증목록 for 분류, 월 in zip(표["카테고리"], 표["월"])]
    비중 = 표.groupby("가맹점")["금액"].sum() / 표["금액"].sum()
    표["쏠림"] = 표["가맹점"].isin(비중[비중 >= 쏠림비율].index)
    표["고액"] = 표["금액"] >= 고액기준
    시 = 표["사용시각"].astype(str).str[:2].astype(int)
    표["심야"] = (시 >= 23) | (시 < 5)
    표["신호수"] = 표[["급증", "쏠림", "고액", "심야"]].sum(axis=1)
    return 표


def 정기결제_찾기(표, 최소개월=3):
    """같은 가게, 같은 금액이 매달 같은 날 한 번씩 나간 결제를 찾는다 (구독 후보)."""
    묶음 = (표.assign(일=표["사용일자"].dt.day).groupby(["가맹점", "금액"])
              .agg(개월수=("월", "nunique"), 건수=("월", "count"), 결제일수=("일", "nunique")).reset_index())
    후보 = 묶음[(묶음["개월수"] >= 최소개월) & (묶음["개월수"] == 묶음["건수"]) & (묶음["결제일수"] <= 2)]
    후보 = 후보.assign(연간합계=후보["금액"] * 후보["개월수"]).sort_values("연간합계", ascending=False)
    return 후보.reset_index(drop=True)


def 차트_점(표):
    그림표 = 표.assign(구분=np.where(표["신호수"] >= 2, "신호 2개 이상", "그 외"))
    return px.scatter(그림표, x="사용일자", y="금액", color="구분", hover_data=["가맹점", "카테고리", "사용시각"],
                      color_discrete_map={"신호 2개 이상": "red", "그 외": "lightgray"}, title="결제별 금액 (세로축 로그 눈금)", log_y=True)


보이는열 = ["사용일자", "사용시각", "가맹점", "카테고리", "금액", "급증", "쏠림", "고액", "심야", "신호수"]


def ai_코멘트(신호표, 건수=5):
    """신호가 많은 결제 몇 건에 한 번의 AI 호출로 코멘트를 붙인다."""
    신호표 = 신호표.copy()
    신호표["AI 코멘트"] = ""
    목록 = "\n".join(
        f"{번호}. {행.가맹점}({행.카테고리}) / {행.사용일자} {행.사용시각} / {행.금액:,}원 / 신호: "
        + ", ".join(규칙 for 규칙 in ["급증", "쏠림", "고액", "심야"] if getattr(행, 규칙))
        for 번호, 행 in enumerate(신호표.head(건수).itertuples(index=False), start=1))
    프롬프트 = f"""당신은 친절한 가계부 코치입니다. 아래 결제마다 한두 문장 코멘트를 쓰세요.
신호의 뜻: 급증=그 카테고리 월 지출이 전월의 {급증배수}배 이상, 쏠림=한 가게에 전체 지출의 {쏠림비율:.0%} 이상, 고액={고액기준:,}원 이상, 심야=밤 11시~새벽 5시

조건
- 왜 눈여겨볼 만한지, 다음 달에 해 볼 만한 작은 실천 하나
- 나무라지 않고 응원하는 말투
- 아래 형식의 JSON 배열로만 답하기: [{{"번호": 1, "코멘트": "..."}}]

결제 목록
{목록}
"""
    try:
        for 항목 in json_추출(ai_호출(프롬프트)):
            신호표.iloc[int(항목["번호"]) - 1, 신호표.columns.get_loc("AI 코멘트")] = 항목["코멘트"]
    except Exception:
        신호표.iloc[0, 신호표.columns.get_loc("AI 코멘트")] = "(AI 코멘트를 받지 못했습니다. 다시 눌러 주세요)"
    return 신호표


def 분석하기(파일):
    """카드 명세서 → 카테고리 요약, 신호가 있는 결제(+AI 코멘트), 정기 결제 후보, 차트"""
    if 파일 is None:
        raise gr.Error("파일을 먼저 올려 주세요")
    표 = pd.read_excel(경로(파일))
    표["사용일자"] = pd.to_datetime(표["사용일자"])
    표["월"] = 표["사용일자"].dt.month
    표 = 패턴_찾기(표)
    신호표 = 표[표["신호수"] >= 1].sort_values(["신호수", "금액"], ascending=False)[보이는열]
    신호표["사용일자"] = 신호표["사용일자"].dt.strftime("%Y-%m-%d")
    return 카테고리_요약(표), ai_코멘트(신호표), 정기결제_찾기(표), 차트_점(표)


# ───────────────────────── 탭 3: 뉴스 (5일차) ─────────────────────────
def 뉴스_수집(키워드, 건수=20):
    주소 = "https://news.google.com/rss/search?q=" + urllib.parse.quote(키워드) + "&hl=ko&gl=KR&ceid=KR:ko"
    행들 = []
    for 글 in feedparser.parse(주소).entries:
        언론사 = 글.get("source", {}).get("title", "")
        제목 = 글.title[: -len(언론사) - 3] if 언론사 and 글.title.endswith(" - " + 언론사) else 글.title
        발행 = pd.Timestamp(*글.published_parsed[:6]) if 글.get("published_parsed") else pd.NaT
        행들.append({"제목": 제목, "언론사": 언론사, "발행일": 발행, "링크": 글.link})
    표 = pd.DataFrame(행들, columns=["제목", "언론사", "발행일", "링크"])
    return 표.sort_values("발행일", ascending=False).head(int(건수)).reset_index(drop=True)


분류값 = ["기술·제품", "정책·제도", "산업·경제", "생활·문화", "기타"]


def 뉴스_분류(표):
    표 = 표.copy()
    if 표.empty:
        return 표
    목록 = "\n".join(f"{번호}. {제목}" for 번호, 제목 in enumerate(표["제목"], start=1))
    프롬프트 = f"""아래 기사 제목마다 값을 정해 JSON 배열로만 답하세요.
형식: [{{"번호": 1, "한줄정리": "...", "분류": "...", "키워드": ["...", "..."]}}]
- 한줄정리: 제목을 20자 안팎으로 정리 (제목에 없는 내용은 덧붙이지 않기)
- 분류: {분류값} 중 하나
- 키워드: 2개

기사 제목
{목록}
"""
    답 = ai_호출(프롬프트)
    try:
        결과 = pd.DataFrame(json_추출(답)).set_index("번호")
        결과.index = 결과.index.astype(int) - 1
        표["한줄정리"] = 결과["한줄정리"]
        표["분류"] = 결과["분류"].where(결과["분류"].isin(분류값), "기타")
        표["키워드"] = 결과["키워드"].apply(lambda 값: ", ".join(값) if isinstance(값, list) else str(값))
    except Exception as 오류:
        print("JSON 해석 실패:", 오류)
        print(답)
    return 표


def 뉴스_실행(키워드, 건수):
    if not 키워드 or not 키워드.strip():
        raise gr.Error("키워드를 입력해 주세요")
    표 = 뉴스_분류(뉴스_수집(키워드.strip(), 건수))
    저장 = os.path.join(tempfile.mkdtemp(), "뉴스요약.xlsx")
    표.to_excel(저장, index=False)
    보기 = 표.copy()
    보기["발행일"] = 보기["발행일"].astype(str)
    return 보기, 저장


# ───────────────────────── 탭 4: 상담 (5일차 심화) ─────────────────────────
def 상담_자료(표):
    표 = 표.copy()
    표["사용일자"] = pd.to_datetime(표["사용일자"])
    표["월"] = 표["사용일자"].dt.month
    return "\n\n".join([
        "[카테고리별 1년 지출]\n" + 카테고리_요약(표).to_string(index=False),
        "[월별 지출]\n" + 표.groupby("월")["금액"].sum().to_string(),
        "[많이 쓴 가게 10곳]\n" + 가맹점_요약(표).head(10).to_string(index=False),
        "[매달 나가는 정기 결제]\n" + 정기결제_찾기(표).to_string(index=False),
    ])


기본자료글 = 상담_자료(pd.read_excel(os.path.join(예시폴더, "카드명세서.xlsx")))


def 상담(질문, 기록, 파일=None):
    자료글 = 상담_자료(pd.read_excel(경로(파일))) if 파일 else 기본자료글
    프롬프트 = f"""당신은 친절한 가계부 상담사입니다. 아래 자료만 근거로 답하세요.
{상담_조건}

{자료글}

질문: {질문}"""
    return ai_호출(프롬프트).strip()


# ───────────────────────── 화면 ─────────────────────────
with gr.Blocks(title=앱_제목) as 앱:
    gr.Markdown(f"# {앱_제목}\n가상 자료 전용 실습 도구입니다. **실제 개인 금융 자료를 올리지 않습니다.**")
    with gr.Tab("월간 리포트"):
        리포트파일 = gr.File(label="카드 내역 엑셀 (예: 카드내역_2025_11.xlsx)")
        리포트버튼 = gr.Button("리포트 만들기", variant="primary")
        리포트결과 = gr.File(label="리포트 내려받기")
        리포트버튼.click(리포트_탭, inputs=리포트파일, outputs=리포트결과)
    with gr.Tab("소비 패턴"):
        명세서파일 = gr.File(label="카드 명세서 엑셀 (카드명세서.xlsx)")
        분석버튼 = gr.Button("분석하기", variant="primary")
        분류결과 = gr.Dataframe(label="카테고리별 지출")
        신호결과 = gr.Dataframe(label="눈여겨볼 결제")
        정기결과 = gr.Dataframe(label="정기 결제 (구독 후보)")
        차트결과 = gr.Plot()
        분석버튼.click(분석하기, inputs=명세서파일, outputs=[분류결과, 신호결과, 정기결과, 차트결과])
    with gr.Tab("뉴스"):
        키워드칸 = gr.Textbox(label="키워드", value=뉴스_기본키워드)
        건수칸 = gr.Slider(5, 30, value=20, step=1, label="건수")
        수집버튼 = gr.Button("수집하기", variant="primary")
        뉴스표 = gr.Dataframe()
        뉴스엑셀 = gr.File(label="엑셀 내려받기")
        수집버튼.click(뉴스_실행, inputs=[키워드칸, 건수칸], outputs=[뉴스표, 뉴스엑셀])
    with gr.Tab("상담"):
        gr.Markdown("카드 명세서를 올리면 그 자료로, 올리지 않으면 예시 자료로 답합니다.")
        상담파일 = gr.File(label="카드 명세서 엑셀 (선택)")
        gr.ChatInterface(fn=상담, additional_inputs=[상담파일],
                         examples=[["11월에 왜 이렇게 많이 썼어?", None], ["매달 나가는 돈을 줄이려면?", None], ["카페에 1년에 얼마 썼어?", None]])
    with gr.Tab("예시 자료"):
        gr.Markdown("실습용 가상 자료입니다. 내려받아 다른 탭에 올려 보세요.")
        gr.File(value=예시파일, label="예시 파일", file_count="multiple", interactive=False)

if __name__ == "__main__":
    비밀번호 = os.environ.get("APP_PASSWORD")
    앱.launch(
        server_name="0.0.0.0",
        server_port=int(os.environ.get("PORT", 7860)),
        auth=(os.environ.get("APP_USER", "user"), 비밀번호) if 비밀번호 else None,
        allowed_paths=[예시폴더],
    )

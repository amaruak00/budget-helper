# AI 가계부 도우미 – 웹 배포용 (ChatGPT + Python 자동화 과정 5일차)
# 가상 자료 전용 실습 도구입니다. 실제 개인 금융 자료를 올리지 않습니다.

# ───────────────────────── 설정: 여기만 고쳐서 내 도구로 만듭니다 ─────────────────────────
앱_제목 = "차상원의 AI 가계부 도우미"
리포트_조건 = """- 요약 3문장 + 절약 팁 2개 (팁은 "팁:"으로 시작)
- 표에 없는 숫자는 쓰지 않기, 금액은 천 단위 콤마
- 가장 많이 쓴 카테고리와 그 비중을 언급하기
- 나무라는 말투가 아니라 응원하는 말투로"""
뉴스_기본키워드 = "SK하이닉스"
급증배수 = 1.5          # 카테고리 월 지출이 전월의 몇 배 이상이면 '급증'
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
_클라이언트 = None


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
    표["심야"] =

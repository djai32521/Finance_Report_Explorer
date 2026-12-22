# 📊 AI 재무 리포트 탐색기 (Finance Report Explorer)

> **Google AI Studio · Gemini API**로 만든 무료 장부 분석 & 자연어 질의 웹앱
> 엑셀·CSV·구글 시트 장부를 올리면 손익 대시보드를 만들고, Gemini가 한 해의 흐름을 **재무 스토리**로 풀어 주며, **자연어 질문**을 쿼리로 바꿔 정확한 숫자로 답합니다.

**🔗 바로 사용하기:** https://djai32521.github.io/Finance_Report_Explorer/
**🧪 샘플 장부로 체험:** https://djai32521.github.io/Finance_Report_Explorer/?demo

![AI 재무 리포트 탐색기 화면](docs/demo_ko.png)

## 주요 기능

| 기능 | 설명 |
|---|---|
| 📒 장부 불러오기 | CSV · TSV · XLSX 파일, 또는 구글 시트/엑셀에서 표를 복사해 붙여넣기 |
| 🧭 열 자동 매핑 | 날짜·금액·계정·구분·부서·적요 열을 머리글로 자동 인식 (직접 변경 가능), 통화 선택 |
| 📈 손익 대시보드 | 매출·비용·순이익·이익률 KPI, 월별 손익 차트(막대+순이익선), 비용 구성 도넛 |
| 📖 AI 재무 스토리 | 요약 통계만 Gemini에 보내 4~5개 챕터의 경영 리포트를 생성, 챕터마다 알맞은 차트 자동 배치 |
| 🔎 피벗 탐색기 | 계정·부서·월·구분 기준 × 매출·비용·순이익 지표 × 기간 필터, 거래 내역 검색 |
| 💬 자연어 질의 스튜디오 | 질문 → Gemini가 **JSON 쿼리 스펙** 생성 → 계산은 브라우저가 정확하게 → Gemini가 결과 해설 |
| 🧪 키 없이 체험 | `?demo`: 가상의 커피 로스터리 1년 장부(244행) + 템플릿 스토리 + 키워드 규칙 질의 |
| 🌐 한국어 / English | 기본 한국어, 상단 버튼으로 전환 (`?lang=en`) |
| 🔒 개인정보 | 서버 없음. API 키와 장부는 브라우저 localStorage에만 저장, 원본 행은 Gemini에 보내지 않음 |

![재무 스토리](docs/story_ko.png)

## 사용 방법

1. [Google AI Studio](https://aistudio.google.com/apikey)에서 **Get API key** → 무료 API 키를 발급합니다.
2. 앱 오른쪽 위 **API 키** 버튼을 눌러 키를 붙여넣고 저장합니다. (기본 모델: `gemini-2.5-flash`)
3. 장부 파일을 끌어다 놓거나 **시트에서 붙여넣기**를 누릅니다. 형식이 궁금하면 **샘플 CSV 받기**.
4. **열 매핑**이 맞는지 확인합니다. (구분 열이 없으면 금액 부호로 수입/지출을 판단)
5. **스토리 생성**으로 AI 재무 리포트를, **질의 스튜디오**에서 “4분기 온라인 스토어 매출은?” 같은 질문을 해 보세요.

![자연어 질의 스튜디오](docs/ask_ko.png)

## 핵심 코드 — 자연어 → JSON 쿼리 스펙 (계산은 브라우저가)

LLM에게 숫자를 직접 계산시키면 틀릴 수 있습니다. 이 앱은 Gemini에게 **질문을 쿼리 스펙으로 번역**만 시키고, 합계·평균은 JavaScript가 계산합니다.

```js
const SPEC_SCHEMA = {
  type: "OBJECT",
  properties: {
    title:      { type: "STRING" },
    groupBy:    { type: "STRING", enum: ["month", "category", "dept", "type", "none"] },
    type:       { type: "STRING", enum: ["revenue", "expense", "net", "all"] },
    agg:        { type: "STRING", enum: ["sum", "avg", "count"] },
    categories: { type: "ARRAY", items: { type: "STRING" } },
    from:       { type: "STRING", description: "YYYY-MM" },
    to:         { type: "STRING", description: "YYYY-MM" },
    sort:       { type: "STRING", enum: ["desc", "asc", "chrono"] },
    limit:      { type: "INTEGER" },
    chart:      { type: "STRING", enum: ["bar", "line", "number", "table"] }
  },
  required: ["title", "groupBy", "type", "agg", "sort", "chart"]
};
const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent`, {
  method: "POST",
  headers: { "Content-Type": "application/json", "x-goog-api-key": API_KEY },
  body: JSON.stringify({
    contents: [{ role: "user", parts: [{ text: `계정 목록: ${accounts}\n질문: ${question}` }] }],
    generationConfig: { temperature: 0, responseMimeType: "application/json", responseSchema: SPEC_SCHEMA }
  })
});
const spec = JSON.parse((await res.json()).candidates[0].content.parts[0].text);
const result = compute(spec);   // 필터 → 그룹 → 집계 → 정렬 (순수 JS)
```

## 로컬 실행

빌드 과정이 없는 순수 HTML/CSS/JS 앱입니다. (XLSX를 올릴 때만 SheetJS ESM을 CDN에서 불러옵니다)

```bash
git clone https://github.com/djai32521/Finance_Report_Explorer.git
cd Finance_Report_Explorer
npx serve .        # 또는 python -m http.server 8080
```

## 파일 구조

```
index.html   화면 구조 + SEO 메타태그 + JSON-LD
app.js       파일 파싱, 열 매핑, 계산 엔진, SVG 차트, 재무 스토리, 자연어 질의, 샘플 장부
i18n.js      한국어/영어 문구
styles.css   스타일 (반응형)
```

## 시리즈: Google AI Studio 앱 17선

1. AI 영수증 분석기 — https://github.com/djai32521/Expense_Receipts_Analytics
2. **AI 재무 리포트 탐색기** ← 지금 보는 앱
3. AI 낭독 동화책 메이커 — 공개 예정
4. ~ 17. 계속 공개 예정

## 라이선스

MIT

---

### English

**AI Finance Report Explorer** — a serverless web app built with Google AI Studio (Gemini API). Load a CSV / Excel / Google Sheets ledger and get a P&L dashboard, an AI-written financial story (Gemini sees only summary statistics), a pivot explorer, and a natural-language query studio where Gemini translates your question into a JSON query spec and the browser computes the exact numbers. Try it without a key at `?demo` (fictional coffee roastery ledger). Korean by default, English via the top-right toggle. Your API key and data never leave your browser except for calls to the Gemini API.

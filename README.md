# 기말고사 Assist Paper 생성기

`국가의 처방전`(ECO3301 / MED2252) 기말고사용 **Assist Paper(A4 2장)** 를 생성합니다.
가이드라인 3페이지의 Assist Paper 요구사항(① 인과추론 핵심 개념·수식 정리, ② 강의에서 다룬
연구의 저자·연도·저널·결과 수치·방법론 한 줄 요약)에 맞춰 아래 4개 강의 자료를 요약했습니다.

- 강의 7 — 의료비 & 본인부담금 (`9주차 의료비 싸진다고 좋은건가`)
- 강의 8 — 의료취약지 의사 부족 (`10주차 의료 취약 지역 의사 부족 해결`)
- 강의 9 — COVID-19 방역 정책 (`강의 9 코로나 정책_김현철`)
- 특강 — 인과추론 방법론 (`특강 CausalInference 인과추론방법론`)

## 산출물
- `기말고사_Assist_Paper.docx` — 본문 13pt, 줄간격 100%, A4 약 2페이지 분량.

## 사용법
```bash
pip install python-docx
python3 make_assist_paper.py                 # 기본: 13pt, 1단
BODY_PT=13.5 NCOLS=2 python3 make_assist_paper.py   # 글자 크기·단 수 조절
python3 estimate_pages.py 기말고사_Assist_Paper.docx # 페이지 수 근사 추정
```

`BODY_PT`(본문 글자 크기, 기본 13.0)와 `NCOLS`(단 수, 기본 1)로 분량을 조절할 수 있습니다.
글자 크기를 키울수록 페이지 수가 늘어납니다(대략 글자 크기의 제곱에 비례).

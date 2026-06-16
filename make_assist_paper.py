# -*- coding: utf-8 -*-
"""기말고사 Assist Paper (A4 2장) 생성.
가이드라인 3p(Assist Paper) 요구: ①인과추론 개념·수식 ②연구별 저자·연도·저널·결과·방법론 한 줄 요약.
형식: 글자 7pt 이상(가독성 위해 9~10pt), 줄간격 100%, 여백 자유. 2단 구성으로 2페이지를 알차게."""

from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import os
FONT = "Malgun Gothic"
BODY_PT = float(os.environ.get("BODY_PT", "13.0"))
H_PT = round(BODY_PT + 1.3, 1)
TITLE_PT = round(BODY_PT + 4.0, 1)
NCOLS = os.environ.get("NCOLS", "1")
NAVY = RGBColor(0x1F, 0x38, 0x64)
ACCENT = RGBColor(0xB0, 0x30, 0x21)
GRAY = RGBColor(0x55, 0x55, 0x55)

doc = Document()

sec = doc.sections[0]
sec.page_height = Cm(29.7)
sec.page_width = Cm(21.0)
for m in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
    setattr(sec, m, Cm(0.9))
cols = sec._sectPr.xpath("./w:cols")[0]
cols.set(qn("w:num"), NCOLS)
cols.set(qn("w:space"), "240")

normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(BODY_PT)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
pf = normal.paragraph_format
pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
pf.space_before = Pt(0)
pf.space_after = Pt(0)


def _kfont(run):
    run.font.name = FONT
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts"); rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), FONT)


def para(sa=1.0, sb=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_after = Pt(sa)
    p.paragraph_format.space_before = Pt(sb)
    return p


def add_runs(p, segs, size=BODY_PT):
    for text, bold, color in segs:
        r = p.add_run(text)
        r.font.size = Pt(size); r.bold = bold
        if color is not None: r.font.color.rgb = color
        _kfont(r)
    return p


def shade(p, hexcolor):
    pPr = p._p.get_or_add_pPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexcolor)
    pPr.append(sh)


def title(text, sub=None):
    p = para(sa=2.0); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_runs(p, [(text, True, RGBColor(0xFF,0xFF,0xFF))], size=TITLE_PT)
    shade(p, "1F3864")
    if sub:
        q = para(sa=2.5); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_runs(q, [(sub, False, GRAY)], size=8.0)


def section(text):
    p = para(sa=1.5, sb=3.0)
    add_runs(p, [(" " + text + " ", True, RGBColor(0xFF,0xFF,0xFF))], size=H_PT)
    shade(p, "2E5496")


def item(label, body, lc=ACCENT):
    p = para(sa=1.2)
    p.paragraph_format.left_indent = Pt(8)
    p.paragraph_format.first_line_indent = Pt(-8)
    segs = [("▪ ", False, NAVY)]
    if label: segs.append((label + " ", True, lc))
    segs.append((body, False, None))
    add_runs(p, segs)


def plain(body, lc=NAVY):
    p = para(sa=1.2)
    p.paragraph_format.left_indent = Pt(8)
    p.paragraph_format.first_line_indent = Pt(-8)
    add_runs(p, [("· ", False, lc), (body, False, None)])


# ===================== 내용 =====================
title("국가의 처방전 — 기말고사 Assist Paper",
      "ECO3301 / MED2252 · 인과추론 방법론 + 강의 7·8·9 | ※ 인용 시 저자·연도·저널 명기 (허위·상관→인과 각 -10점)")

# ---------- 문제 1 ----------
section("문제 1 · 인과추론 방법론 (40점)")
item("① 상관 vs 인과:", "인과=X 변화가 Y에 주는 영향 / 상관=두 변수가 함께 움직이는 정도. 정책은 인과 기반이어야 함. 교란변수·역인과 주의 — 예) ‘병원 많이 이용→일찍 죽는다’는 ‘아픈 사람’이라는 교란/역인과 때문.")
item("② 반사실·근본문제:", "개인 i 인과효과 = Yᵢ(Xᵢ=1) − Yᵢ(Xᵢ=0). 한 사람은 처치/비처치 중 하나만 관측 → 개인 수준 counterfactual은 절대 관측 불가(근본문제). 모집단 평균처치효과(ATE)는 추정 가능. 무작위면 잠재결과⊥처치 → ATE = E[Y|X=1] − E[Y|X=0].")
item("③ OVB(누락변수편향):", "긴회귀 Y=β₀+β₁X₁+β₂X₂+u, 짧은회귀 Y=α₀+α₁X₁+v, 보조회귀 X₂=γ₀+γ₁X₁+w. 편향 = α₁−β₁ = β₂·γ₁. (β₂ = X₂→Y 효과, γ₁ = X₂와 X₁의 상관). 둘 중 하나라도 0이면 편향 없음. 예) 의료이용→수명에서 ‘건강상태’=X₂ 교란변수.")
item("④ RCT(무작위통제실험):", "2단계 — 무작위 표본추출(→외적 타당성) + 처치군 무작위 배정(→내적 타당성). 배정이 잠재결과와 독립 → OVB 해결. 예) 케냐 우물보호: 0–3세 설사 25%↓ / 손씻기(파키스탄) 53%↓.")
item("⑤ PSM(성향점수매칭):", "처치확률(성향점수, 로짓·프로빗)으로 유사 통제군 매칭(NN·캘리퍼·1:N·CEM). 한계: 관측된 공변량만 통제(미관측 교란 못 잡음). 구급차 ALS vs BLS — Sanghavi(2015, JAMA Intern Med) BLS 생존↑ vs Grunau(2020, JAMA) ALS 생존↑ 상반 → 자연실험 없는 PSM만으론 인과 규명 어려움.")
item("⑥ DID(이중차분):", "(처치 B−A) − (통제 D−C). 4개 셀(처치/통제 × 전/후). 핵심 가정 = 처치 전 평행추세(parallel trends), 반드시 pre-trend 검정.")
item("⑦ RD(회귀불연속):", "커트라인 전후 불연속을 비교, 커트라인 근방 연속성 가정. 예) 미 상원 t기 박빙 승리 → t+2 득표율 +7.4%p. 국가암검진(Kim & Lee, 2017, J. Health Econ., 소득 커트라인): 검진율·발견 ↑이나 암 사망 효과 無(증상발현·민간검진 등 다른 채널 + 선택편의).")
item("⑧ 자연실험:", "RCT 불가 시 외생적(자연발생) 변동을 처치로 활용 → 관측변수만 보는 PSM보다 강점. (강의 사례: 일본 70세 본인부담·독일 staggered 방학 등)")

# ---------- 문제 2-1 ----------
section("문제 2-1 · 본인부담금 (강의 7)")
plain("한국=가성비 의료. 본인부담 입원 20%, 외래 의원30·병원40·종합50·상급종합60%(OECD 평균 ~20%보다 높음). 본인부담금=양날의 검: 적정 수준은 도덕적 해이(불필요 의료) 억제, 과도하면 필수의료(high-value) 포기 위험. cf. 실손보험(2003 도입→2022년 4천만 건)은 본인부담을 무력화해 과잉의료·필수의료 부족에 기여.")
item("Shigeoka (2017, AER):", "일본 70세 본인부담 30→10% 인하(연령 불연속 RD) → 입원·외래 ~10%↑, 그러나 사망률·노인건강 개선 효과 無 = 도덕적 해이 증거. ‘싼 의료 = 좋은 의료’ 아님.")
item("Chandra (2021):", "미국 약값 본인부담 $100↑ → 혈압약·고지혈증약 사용↓ → 노인 사망률 13.9%↑ = high-value care 차단의 위험. ‘비싼 의료 = 나쁜 의료’ 아님.")
item("최윤지 (2026, JPubE):", "2007.7 의료급여 외래 본인부담 0→1,000원, 처치=1종 / 대조=2종, DID. 의원 외래 9.7%↓(0.178일↓, 기존 1.83일), 약국 8.2%↓. Low-value(불필요 항생제 13.8%↓) 위주 감소 vs High-value(당뇨약 0.4%↓·혈압약 0.2%↓ 미미) → 정책효과 긍정적 평가 가능. (물리치료 16.1%↓·재진 12.3%↓ > 초진 7.9%↓)")

# ---------- 문제 2-2 ----------
section("문제 2-2 · 의료취약지 의사 부족 (강의 8)")
plain("현황: 인구 1천명당 의사 도시 2.6 / 농어촌 2.1명(OECD 평균 미달, 격차 자체는 극심하진 않음). 공보의 복무 36개월(현역 18개월)·임금 동결(2024 월160만원+장려금90만원)로 기피·감소(83.4% 현역병 선호). 제도: 공중보건의사제(1978)·공중보건장학제(지자체 예산 한계).")
item("Ashraf et al. (2020, AER):", "잠비아 보건요원 채용, 48개 지구에 ‘봉사정신 vs 경력 강조’ 포스터 무작위 배정(RCT). 경력 강조 → 더 재능 있는 인재 선발(친사회성은 차이 없음), 가구방문 29%↑·아동 저체중 25%↓·예방접종 +5pp. ‘봉사정신 강조’가 반드시 우월하지 않음 → 계약형 > 의무복무(공공의대)형.")
item("Dal Bó et al. (2013, QJE):", "멕시코 공무원 임금 RCT(5,000 vs 3,750페소, 106개 지역). 고임금 → 지원자 26%↑·IQ +0.25SD·공공동기 +0.15SD, 제안 수락률 +15~16%p, 오지 거리효과의 99% 상쇄. 임금이 오지 격차를 줄일 수 있음.")
item("Do et al. (2025, DCE):", "한국 젊은 의사 300명 이산선택실험. 근무지 지역·법적 소송위험을 가장 비선호. 비수도권 출신·의대·수련 경험자는 비수도권 근무를 상대적으로 선호(이질성 존재) → 임금 외 소송책임 완화·출신/수련지별 맞춤형 인센티브 필요.")
item("Li et al. (2014, Soc. Sci. Med.):", "호주 농촌 GP 1,720명 DCE(mixed logit). 농촌 잔류 확률 ↑ 순서: Locum Relief > Retention payment > Skills loading > Family isolation → 인력부족 부담 해소가 가장 효과적.")
plain("日 비교: 자치의대(JMU) 9년 의무복무 이행률 98.5%(2,914/2,958)·출신현 잔류 69.6%; 지역정원제(Matsumoto 2021 이행률 90% vs Maeno 2015 잔류 희망 50%). 정책: 거점병원 규모의 경제(응급·외상·산부인과)+경증·만성은 원격진료(Hatef 2024)+취약지 단계별 차등 + NP/PA 보조인력.")

# ---------- 문제 2-3 ----------
section("문제 2-3 · COVID-19 방역 정책 (강의 9)")
plain("정책 목표 = ‘질병으로 인한 손실 + 방역 부작용(교육·사회성·경제 손실)’의 합 최소화.")
item("① 초과사망률:", "보고 사망률은 미보고·국가별 기준 상이로 한계 → 초과사망(실제−기대, 인구조정)이 더 신뢰. 中 Zero-COVID는 낮은 보고 사망률(<100/백만)을 큰 사회적 비용으로 달성. 홍콩: 2022 초 폭증(한·일 3배) — 정부 신뢰 저하(2019 시위)·백신 불신·노인 접종률 저조·미디어 책임.")
item("② 3T 정책:", "Testing·Tracing·Treatment로 초기 확산 억제 성공, 그러나 동선 공개·신상 노출(doxing) → 인권 침해 논란. 방역 효율 vs 인권의 trade-off → 비례성 원칙·덜 침해적 대안 검토 필요.")
item("③ 학교폐쇄 효과:", "Isphording et al.(2021, JPubE): 독일 주별 방학 종료 시점 차이(staggered) DID → 재개학이 확산 증가 안 시킴(오히려 미미한 감소). Hahn·Kim·Yang(Kim et al. 2026): 한국 고교 2020 등교일수(평균 104일, 예년 190일) DID → 평균 성적 영향 無, 그러나 학업 불평등↑(하위권·남학생), 학교만족·진로의식↓. 메커니즘: 학교 안 가도 친구집·놀이터 접촉 → 방역 지키는 학교가 더 안전.")
item("④ 마스크·백신패스:", "영유아 정서·언어·사회성 발달 부정적(Kammermeier 2023; Deoni 2022 ‘development dip’). 백신패스(48h PCR)는 과도(성인 80~90% 접종 의향, 남은 10~20% 유인 적음). 가용성 편향(코로나 위험 과대지각). 싱가포르=보건+경제 통합 TF로 New Normal 선도. 종식은 오미크론(전염↑·중증↓)이 주역, 백신은 보조.")
item("⑤ 소상공인·재난지원금:", "서울 카드매출 −10%(숙박 −38%·유아교육 −50%). 1차(보편) 재난지원금 매출증대효과 26~36%(김미루·오윤해 2020, KDI) — 기존 소비를 대체하면 효과 0%(MPC 쟁점). 美 PPP·英 SEISS 대비 한국 지원 규모는 제한적. 2~4차는 선별 지원.")

# ---------- 시험 유의 ----------
section("채점·서술 유의 (중간과 동일)")
plain("실증근거 인용 필수(저자·연도·저널). 인과≠상관(상관을 인과로 서술 시 근거 무효+건당 −10점), 허위·미확인 인용 −10점. 논증형은 반론·한계 반드시 다룰 것(누락 시 감점). 루브릭: 개념 정확성 30 / 실증근거 35 / 분석 깊이 20 / 정책 함의 15.")

doc.save("/home/user/-pdf-/기말고사_Assist_Paper.docx")
print("saved")

# -*- coding: utf-8 -*-
"""기말고사 Assist Paper (A4 2장) 생성 — 확장판.
구성: ①인과추론 방법론(상세) ②강의 7·8·9 각각의 주장 + 등장 논문 전체
(제목·저자·연도·저널·수치·방법론) + 각 논문이 강의 주장을 어떻게 뒷받침하는지.
형식: 글자 7pt 이상, 줄간격 100%, 여백 자유(2단으로 압축)."""

import os
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "Malgun Gothic"
BODY_PT = float(os.environ.get("BODY_PT", "8.4"))
H_PT = round(BODY_PT + 1.1, 1)
NCOLS = os.environ.get("NCOLS", "2")
NAVY = RGBColor(0x1F, 0x38, 0x64)
ACCENT = RGBColor(0xA3, 0x2A, 0x1C)
GREEN = RGBColor(0x1E, 0x5E, 0x3A)
GRAY = RGBColor(0x44, 0x44, 0x44)

doc = Document()
sec = doc.sections[0]
sec.page_height = Cm(29.7)
sec.page_width = Cm(21.0)
for m in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
    setattr(sec, m, Cm(0.8))
cols = sec._sectPr.xpath("./w:cols")[0]
cols.set(qn("w:num"), NCOLS)
cols.set(qn("w:space"), "180")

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


def para(sa=0.9, sb=0.0, li=0.0, hang=0.0):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    fmt.space_after = Pt(sa)
    fmt.space_before = Pt(sb)
    if li:
        fmt.left_indent = Pt(li)
    if hang:
        fmt.first_line_indent = Pt(-hang)
    return p


def add_runs(p, segs, size=BODY_PT):
    for text, bold, color in segs:
        r = p.add_run(text)
        r.font.size = Pt(size); r.bold = bold
        if color is not None:
            r.font.color.rgb = color
        _kfont(r)
    return p


def shade(p, hexcolor):
    pPr = p._p.get_or_add_pPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexcolor)
    pPr.append(sh)


def section(text):
    p = para(sa=1.3, sb=2.2)
    add_runs(p, [(" " + text + " ", True, RGBColor(0xFF, 0xFF, 0xFF))], size=H_PT)
    shade(p, "1F3864")


def claim(text):
    """강의 주장 줄 (음영)"""
    p = para(sa=1.1, sb=0.5, li=2, hang=0)
    add_runs(p, [("【강의 주장】 ", True, NAVY), (text, False, None)])
    shade(p, "E9EEF6")


def concept(num, label, body):
    p = para(sa=0.9, li=9, hang=9)
    add_runs(p, [(num + " ", True, NAVY), (label + " ", True, ACCENT), (body, False, None)])


def paper(cite, detail, support):
    """논문: 인용(굵게) + 방법·수치 + ▷ 뒷받침"""
    p = para(sa=0.9, li=9, hang=9)
    segs = [("▪ ", False, NAVY), (cite + " ", True, ACCENT), (detail + " ", False, None),
            ("▷ 뒷받침: ", True, GREEN), (support, False, None)]
    add_runs(p, segs)


def plain(body, lead="· "):
    p = para(sa=0.9, li=9, hang=9)
    add_runs(p, [(lead, False, NAVY), (body, False, None)])


# ============================================================
# 1. 인과추론 방법론 (특강)
# ============================================================
section("인과추론 방법론 (특강) — 문제 1")

plain("핵심 틀(잠재결과, potential outcomes): 개인 i의 처치효과 τᵢ = Yᵢ(1) − Yᵢ(0). 한 사람은 처치/비처치 중 한쪽만 관측 → 개인 수준 반사실(counterfactual) 절대 관측 불가 = 인과추론의 근본문제. 대신 모집단 평균을 추정: ATE = E[Yᵢ(1)−Yᵢ(0)], ATT = E[τᵢ|Xᵢ=1]. 전제 SUTVA(개체 간 간섭 없음·처치 단일). 단순 평균차 E[Y|X=1]−E[Y|X=0] = ATT + 선택편의{E[Y(0)|X=1]−E[Y(0)|X=0]} → 선택편의 제거가 모든 방법의 목표.", lead="◆ ")
plain("식별 가정: ①무작위배정 → (Y(1),Y(0))⊥X 이면 선택편의=0, ATE=E[Y|X=1]−E[Y|X=0]. ②관측자료에선 조건부독립(CIA/ignorability): (Y(1),Y(0))⊥X | Z, + 공통영역(overlap) 0<P(X=1|Z)<1 필요.", lead="◆ ")

concept("①", "상관 vs 인과:", "인과=X 변화가 Y에 주는 영향 / 상관=함께 움직이는 정도. 정책은 인과 기반. 상관이 인과 아닌 3원인 — 교란변수(confounder), 역인과(reverse causality), 선택편의. 예) ‘병원 자주 가는 사람이 일찍 죽는다’ = 아픈 사람이 더 감(역인과·교란).")
concept("②", "OVB(누락변수편향):", "긴회귀 Y=β₀+β₁X₁+β₂X₂+u(참), 짧은회귀 Y=α₀+α₁X₁+v(추정), 보조회귀 X₂=γ₀+γ₁X₁+w 대입 → α₁=β₁+β₂γ₁, 편향=α₁−β₁=β₂γ₁. β₂(X₂→Y), γ₁(X₂~X₁ 상관) 둘 다 0이 아닐 때만 편향, 부호도 β₂·γ₁ 곱으로 판단. 예) 의료이용→수명에서 ‘건강상태’=X₂.")
concept("③", "RCT(무작위통제실험):", "①무작위 표본추출→외적 타당성, ②처치군 무작위 배정→내적 타당성. 배정이 잠재결과와 독립 → 관측·비관측 교란 모두 균형 → OVB 근본 해결. 예) 케냐 우물보호 RCT 설사 25%↓. 한계: 비용·윤리·일반화.")
concept("④", "PSM(성향점수매칭):", "성향점수 e(Z)=P(X=1|Z)를 로짓/프로빗으로 추정 → 유사 점수의 처치·통제 매칭(최근접·캘리퍼·1:N·CEM) → 공통영역·공변량 균형 확인 후 결과 비교. 한계: 관측된 공변량만 통제(미관측 교란 못 잡음).")
concept("⑤", "DID(이중차분):", "(처치 후−전) − (통제 후−전) = (B−A)−(D−C). 회귀형 Y=α+β·(Treat×Post)+δTreat+ρPost+Xγ+ε, β가 인과효과. 핵심 가정=처치 전 평행추세(parallel trends), event-study로 pre-trend 검정.")
concept("⑥", "RD(회귀불연속):", "배정변수의 커트라인 c 전후 불연속 비교. sharp(c에서 처치확률 0→1)·fuzzy(점프<1, IV로). 가정=c에서 잠재결과 연속·조작 없음(McCrary 밀도검정). 국소선형+대역폭 추정, 효과는 c 근방에 한정(국소적 외적타당성).")
concept("⑦", "IV·자연실험:", "도구 Z: 관련성(Z→X) + 배제(Z는 X 통해서만 Y에 영향)·외생성 → LATE(순응자 효과) 식별. 자연실험=정책·제도·자연발생 외생변동을 처치로 활용 → 관측변수만 보는 PSM보다 강점(예: 일본 70세 본인부담 불연속, 독일 staggered 방학).")
paper("Kim & Lee (2017, J. Health Econ. 53:100-116)",
      "「국가암검진의 실패」 소득 커트라인 본인부담 부과를 RD로 분석. 무료 대상 검진율·암 발견은 ↑이나 암 사망률은 효과 無.",
      "검진율↑이 사망↓으로 이어지지 않음 — 증상발현 시 병의원 방문·민간검진 등 다른 채널 + 검진 비수검자가 고위험(선택편의). RD의 대표 적용 사례.")
paper("Sanghavi et al. (2015, JAMA Intern. Med.) vs Grunau et al. (2020, JAMA)",
      "구급차 ALS(고급) vs BLS(기본) 생존율. PSM(매칭 ALS 31,292 vs BLS 1,643)에선 BLS 생존↑, 그러나 자연실험(현장 CPR) 연구는 ALS 생존↑로 상반.",
      "관측변수만 매칭하는 PSM의 한계 — 미관측 중증도 차이로 역설적 결과. 자연실험 없는 PSM만으론 인과 규명 어려움(cf. Jena, ‘Random Acts of Medicine’).")
paper("Calonico et al. (rdrobust, 2017, Stata J.)",
      "미 상원 선거 RD 예시: 박빙 승리(득표차 0 근방)의 차기 선거 효과.",
      "t기 승리 → t+2 득표율 +7.4%p, RD가 ‘근소 승패’를 준실험으로 활용하는 표준 예.")

# ============================================================
# 2. 강의 7 — 본인부담금
# ============================================================
section("강의 7 — 의료비 & 본인부담금 (문제 2-1)")
claim("‘의료비가 싸다고 좋은 것이 아니다.’ 본인부담금은 양날의 검 — 적정 수준은 도덕적 해이(불필요 의료)를 억제하지만, 과도하면 필수의료(high-value care) 포기로 건강을 해친다. 실손보험(2003→2022년 4천만 건)은 본인부담을 무력화해 과잉·필수의료 부족에 기여.")
paper("Shigeoka (2014, AER 104(7):2152-84)",
      "「The Effect of Patient Cost Sharing…」 일본 70세 생일에 본인부담 30→10% 인하되는 불연속을 RD로 분석. 입원·외래 ~10%↑, 그러나 사망률·노인 건강지표 개선 無. (강의 슬라이드 표기 ‘2017’은 오기)",
      "값이 싸지면 이용은 늘지만 건강은 안 좋아짐 = 도덕적 해이의 직접 증거 → ‘싼 의료=좋은 의료’ 반증.")
paper("Chandra, Flack & Obermeyer (2021, NBER w28439)",
      "「The Health Costs of Cost-Sharing」 메디케어 Part D에서 출생월에 따라 약값 본인부담이 준무작위로 달라지는 설계. 본인부담 $100/월↑ → 약 소비↓, 월 사망률 13.9%↑(고혈압·고지혈증약 등 필수약 중단).",
      "과도한 본인부담이 high-value care(생명 직결 약)를 차단해 사망↑ → ‘비싼 의료=나쁜 의료’ 아님. 양날의 검의 ‘위험한 날’.")
paper("최윤지 (2026, J. Public Econ.)",
      "한국 의료급여 외래 본인부담 0→1,000원(2007.7) 도입을 DID로 분석(처치=1종, 대조=2종). 의원 외래 9.7%↓(1.83→1.65일), 약국 8.2%↓; 불필요 항생제(low-value) 13.8%↓ vs 당뇨약 0.4%·혈압약 0.2%↓(high-value 거의 불변).",
      "본인부담이 주로 low-value care를 줄이고 필수의료는 거의 안 줄임 → 적정 본인부담의 ‘좋은 날’(정책효과 긍정적). 강의의 ‘양날’ 양면을 함께 입증.")

# ============================================================
# 3. 강의 8 — 의료취약지
# ============================================================
section("강의 8 — 의료취약지 의사 부족 (문제 2-2)")
claim("취약지 의사 부족은 ‘봉사정신·의무복무’ 강요가 아니라 경제적 유인(경력 인센티브·충분한 보수)·근무환경·맞춤형 인센티브로 풀어야 한다. 더불어 거점병원 규모의 경제 + 경증·만성은 원격진료 + 취약지 단계별 차등 전략이 효율적.")
paper("Ashraf, Bandiera, Davenport & Lee (2020, AER 110(5):1355-94)",
      "「Losing Prosociality in the Quest for Talent?」 잠비아 보건요원 채용에서 48개 지구에 ‘봉사 vs 경력 강조’ 모집문구를 무작위 배정(RCT). 경력 강조 지구: 더 재능 있는 인재 선발(친사회성 차이 無), 가구방문 29%↑, 분만센터 이용 30%↑, 아동 저체중 25%↓, 예방접종 +5pp.",
      "‘봉사정신 강조’가 우수 인력 유인에 우월하지 않음 — 경력 인센티브가 재능·성과↑ → 의무복무(공공의대)형보다 계약형(경력 유인)이 효과적이라는 핵심 근거.")
paper("Dal Bó, Finan & Rossi (2013, QJE 128(3):1169-1218)",
      "「Strengthening State Capabilities」 멕시코 공무원 채용 임금 RCT(106개 지역, 5,000 vs 3,750페소). 고임금: 지원자 26%↑, IQ +0.25SD, 공공동기(PSM) +0.15SD, 제안 수락률 +15~16%p, 오지 거리효과의 99% 상쇄.",
      "고임금이 지원자의 양·질을 모두 높이고 오지/위험지역 격차까지 상쇄 → ‘충분한 보수’가 취약지 배치의 강력한 수단임을 입증.")
paper("Do et al. (2025) — Discrete Choice Experiment",
      "「Junior Doctors’ Preferences for Clinical Practice in South Korea」 전공의·신임 전문의 300명(8개 지역) DCE(6개 직무속성, 48조합). 비수도권 도(道)·높은 법적 소송위험을 가장 비선호. 고향·졸업의대·수련병원이 비수도권일수록 비수도권 근무 선호(이질성).",
      "임금만이 아니라 소송책임 완화·근무여건이 중요하고, 출신·수련 지역별 맞춤형 인센티브가 필요함을 한국 데이터로 뒷받침.")
paper("Li, Scott, McGrail, Humphreys & Witt (2014, Soc. Sci. Med. 121:56-64)",
      "「Retaining rural doctors」 호주 농촌 GP 1,720명 DCE(mixed logit). 농촌 잔류 확률 상승 효과: Locum Relief(대체의사) > Retention payment > Skills loading > Family isolation payment.",
      "단순 현금보다 ‘인력부족 부담 경감(업무·휴가 대체)’이 잔류에 더 효과적 → 맞춤형·환경개선형 인센티브 설계의 근거.")
plain("보조 근거 — Matsumoto et al.(2021): 日 지역정원제 코호트, 5년 의무복무 이행률 90%(높은 제도 효과) ↔ Maeno et al.(2015): 졸업생 50%만 잔류 희망(한계). Levaillant et al.(2021): 병원을 과도 분산하면 의료팀 숙련도↓·질↓ → 거점화(규모의 경제) 근거. Hatef et al.(2024): 코로나기 상담·처방·모니터링이 원격으로 안전 → 격오지 1차의료 원격 해결 근거.", lead="◇ ")

# ============================================================
# 4. 강의 9 — COVID-19
# ============================================================
section("강의 9 — COVID-19 방역 정책 (문제 2-3)")
claim("‘한국 방역이 최선이었나?’ 평가는 보고 사망률이 아니라 초과사망률로, 그리고 질병 손실 + 방역 부작용(교육·사회성·경제)의 합을 최소화하는 관점에서 해야 한다. 3T는 인권 침해 소지, 학교폐쇄·옥외마스크·백신패스는 과도했고, 종식은 결국 자연(오미크론)이 주도했다.")
plain("초과사망률: 보고 사망률은 미보고·국가별 기준 상이로 부정확 → 초과사망(실제−기대, 인구조정)이 더 신뢰. 中 Zero-COVID는 낮은 보고 사망률(<100/백만)을 큰 사회비용으로 달성; 홍콩은 2022 초 폭증(한·일 3배) — 정부 신뢰 저하·백신 불신·노인 접종률 저조. 3T(Testing·Tracing·Treatment)는 초기 성공했으나 동선 공개·신상 노출(doxing)로 인권 침해 → 비례성 원칙 필요.", lead="◆ ")
paper("Isphording, Lipfert & Pestel (2021, J. Public Econ. 198:104426)",
      "「Does re-opening schools contribute to the spread of SARS-CoV-2?」 독일 주(州)별 여름방학 종료 시점 차이(staggered)를 DID로 분석. 재개학이 코로나 확산을 늘리지 않음(오히려 미미한 감소).",
      "‘학교폐쇄’의 방역 효과가 작다는 근거 — 방역 편익은 작고 교육·사회 비용은 큼 → 과도한 폐쇄 비판을 뒷받침.")
paper("Hahn, Kim & Yang (한국 고교, 작업논문)",
      "「Impacts of In-Person School Days on Student Outcomes…Korean High Schools」 2020 학교별 등교일수(평균 104일, 예년 190일) 차이를 DID로 분석(58개 생활권 FE, 기준연 2019). 평균 성적엔 영향 無, 그러나 학업 불평등↑(하위권·남학생 집중), 학교만족·진로의식↓.",
      "온라인 대체 학습조차 평균은 지켜도 ‘형평성·정서’ 비용을 유발 → 학교폐쇄의 숨은 비용. 메커니즘(학교 안 가도 친구집·놀이터 접촉, 방역 지키는 학교가 더 안전)과 결합.")
paper("Kammermeier & Paulus (2023, Infant Behav. Dev. 73:101873)",
      "14개월 영아 종단연구: 마스크 쓴 웃는 얼굴보다 안 쓴 얼굴에 유의하게 더 긍정 반응(6·10개월엔 차이 無).",
      "마스크 의무화의 영유아 정서·사회성 발달 악영향 → 옥외·장기 실내 마스크 의무화가 과도했다는 ‘부작용’ 근거.")
paper("Deoni et al. (2022, medRxiv 2021.08.10.21261846)",
      "팬데믹 중 출생한 0–3세 아동의 언어·비언어·전반 인지점수가 이전 연도보다 유의하게 하락(‘development dip’), 사회적 상호작용 감소가 원인으로 지목.",
      "방역에 따른 접촉·자극 감소가 아동 발달을 저해 → 방역 부작용을 손실 합에 포함해야 한다는 강의 핵심 논지 뒷받침.")
paper("김미루 & 오윤해 (2020, KDI 정책포럼 281)",
      "1차(보편) 긴급재난지원금 효과: 카드 빅데이터로 매출 증대효과 26.2~36.1%(투입 대비) 추정. 기존 소비를 대체하면 소비효과는 0%(한계소비성향 MPC 쟁점).",
      "방역 부작용(소상공인 매출 −10%, 숙박 −38%)에 대한 재정대응의 효과·한계를 보여줌. cf. MPC 후속연구(고강혁·이수형·이우진 등) 데이터·방법 상이.")

doc.save("/home/user/-pdf-/기말고사_Assist_Paper.docx")
print("saved BODY_PT=%.1f NCOLS=%s" % (BODY_PT, NCOLS))

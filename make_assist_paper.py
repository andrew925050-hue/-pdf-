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
BODY_PT = float(os.environ.get("BODY_PT", "10.6"))
H_PT = round(BODY_PT + 1.1, 1)
NCOLS = os.environ.get("NCOLS", "1")
NAVY = RGBColor(0x1F, 0x38, 0x64)
ACCENT = RGBColor(0xA3, 0x2A, 0x1C)
GREEN = RGBColor(0x1E, 0x5E, 0x3A)
GRAY = RGBColor(0x44, 0x44, 0x44)

# --- HTML/PDF 미러링(동일 내용·레이아웃) ---
import html as _html
HTML_PARTS = []

def _esc(t):
    return _html.escape(t)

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
    HTML_PARTS.append('<div class="section">%s</div>' % _esc(text))


def claim(text):
    """강의 주장 줄 (음영)"""
    p = para(sa=1.1, sb=0.5, li=2, hang=0)
    add_runs(p, [("【강의 주장】 ", True, NAVY), (text, False, None)])
    shade(p, "E9EEF6")
    HTML_PARTS.append('<div class="claim"><b class="navy">【강의 주장】</b> %s</div>' % _esc(text))


def concept(num, label, body):
    p = para(sa=0.9, li=9, hang=9)
    add_runs(p, [(num + " ", True, NAVY), (label + " ", True, ACCENT), (body, False, None)])
    HTML_PARTS.append('<div class="item"><b class="navy">%s</b> <b class="accent">%s</b> %s</div>'
                      % (_esc(num), _esc(label), _esc(body)))


def paper(cite, detail, support):
    """논문: 인용(굵게) + 방법·수치 + ▷ 뒷받침"""
    p = para(sa=0.9, li=9, hang=9)
    segs = [("▪ ", False, NAVY), (cite + " ", True, ACCENT), (detail + " ", False, None),
            ("▷ 뒷받침: ", True, GREEN), (support, False, None)]
    add_runs(p, segs)
    HTML_PARTS.append('<div class="item"><span class="navy">▪</span> <b class="accent">%s</b> %s '
                      '<b class="green">▷ 뒷받침:</b> %s</div>'
                      % (_esc(cite), _esc(detail), _esc(support)))


def plain(body, lead="· "):
    p = para(sa=0.9, li=9, hang=9)
    add_runs(p, [(lead, False, NAVY), (body, False, None)])
    HTML_PARTS.append('<div class="item"><span class="navy">%s</span>%s</div>'
                      % (_esc(lead), _esc(body)))


# ============================================================
# 1. 인과추론 방법론 (특강)
# ============================================================
section("인과추론 방법론 (특강) — 문제 1")

plain("큰 그림: 어떤 처치(X)의 ‘진짜 효과’는 ‘그 사람이 처치를 받았을 때의 결과’에서 ‘똑같은 사람이 안 받았을 때의 결과’를 뺀 값이다. 그런데 한 사람에게선 둘 중 하나만 볼 수 있다(받았으면 ‘안 받았을 세계’는 못 봄). 이 못 보는 세계를 반사실(counterfactual)이라 하고, 못 본다는 것이 인과추론의 근본 문제다. 그래서 개인 대신 ‘비슷한 사람들의 평균’으로 안 받은 세계를 흉내 낸다. → 모든 방법은 결국 ‘처치를 안 받았다면 어땠을까’를 잘 흉내 내는 비교집단(대조군)을 만드는 일.", lead="◆ ")
plain("왜 그냥 비교하면 안 되나(선택편의): 병원에 많이 간 사람과 안 간 사람을 그대로 비교하면, 애초에 ‘서로 다른 사람들’(많이 간 쪽이 더 아픈 사람)이라 그 차이가 ‘의료의 효과’인지 ‘원래 차이’인지 알 수 없다. 이 원래부터 다른 정도가 선택편의이고, 좋은 방법이란 이 선택편의를 0으로 만드는 것이다.", lead="◆ ")

concept("①", "상관 ≠ 인과:", "두 변수가 함께 움직인다고 한쪽이 원인은 아니다. 착각의 3원인 — (1)교란변수: 숨은 제3 요인이 둘 다를 움직임(예: ‘건강 상태’가 병원 이용도, 수명도 좌우), (2)역인과: 방향이 반대(아파서 병원 가는 건데 병원이 수명을 줄이는 것처럼 보임), (3)선택편의. 정책은 반드시 인과에 근거해야 한다.")
concept("②", "누락변수편향(OVB) — 빠뜨린 변수가 거짓말을 만든다:", "‘의료이용이 수명에 주는 진짜 효과’를 보려는데 ‘건강 상태’를 빼먹었다 하자. 건강이 나쁠수록 병원에 더 가고(건강↔의료이용의 연결 = γ₁), 건강이 나쁘면 일찍 죽는다(건강→수명의 연결 = β₂). 그 결과 ‘병원 많이 간 사람이 일찍 죽더라’는 가짜 관계가 생긴다. 이 왜곡의 크기 = β₂ × γ₁(두 연결의 곱). 그래서 빠진 변수가 처치(X)와도 결과(Y)와도 엮여 있어야(둘 다 0이 아닐 때만) 편향이 생기고, 왜곡의 부호도 두 연결 곱의 부호다. → 교훈: X·Y 둘 다에 연결된 교란변수는 반드시 통제하라. (식으로는 건강까지 넣은 ‘맞는 식’의 기울기 β₁과 건강을 뺀 ‘틀린 식’의 기울기 α₁의 차이가 α₁−β₁ = β₂γ₁.)")
concept("③", "무작위통제실험(RCT) — 동전 던지기로 공정하게:", "누가 처치를 받을지 동전 던지듯 무작위로 정하면, 두 집단이 보이는·안 보이는 특성까지 평균적으로 똑같아진다. 그래서 나중 결과의 차이 = 순수 처치효과(선택편의 0). ‘이 실험 안에서 인과가 확실’한 정도가 내적 타당성, ‘다른 상황에도 적용되는’ 정도가 외적 타당성(무작위로 뽑은 대상이 현실을 대표할 때 확보). 한계: 비용·윤리·시간. 예) 케냐 우물보호 RCT → 설사 25%↓.")
concept("④", "성향점수매칭(PSM) — 닮은 사람끼리 짝지어 비교:", "무작위가 불가능할 때, 나이·성별·소득 등 ‘기록에 있는 특성’이 비슷한 처치자–비처치자를 짝지어 비교한다. ‘처치받을 법한 정도’를 하나의 점수(성향점수)로 요약해 그 점수가 비슷한 사람끼리 매칭. 결정적 한계: 눈에 보이는 특성만 맞출 수 있고, 기록에 없는 차이(예: 숨은 중증도)는 못 맞춰 여전히 편향될 수 있다.")
concept("⑤", "이중차분(DID) — ‘변화의 차이’로 공통 흐름을 지운다:", "정책을 받은 집단의 (전→후 변화)에서 안 받은 집단의 (전→후 변화)를 뺀다. 그러면 시간이 흐르며 모두에게 생기는 공통 변화(경기·계절 등)가 상쇄되고 정책효과만 남는다. 핵심 가정 = 평행추세: ‘정책이 없었다면 두 집단이 나란히 변했을 것’. 정책 전 두 집단의 추세가 실제로 나란했는지 그래프로 확인한다(사전추세 검정).")
concept("⑥", "회귀불연속(RD) — 경계선 양옆을 비교:", "어떤 기준점(커트라인) 하나로 처치 여부가 갈릴 때, 그 선 ‘바로 위’와 ‘바로 아래’ 사람은 거의 똑같은데 처치만 다르다 → 경계에서 나타나는 결과의 점프 = 처치효과. 가정: 사람들이 점수를 인위로 조작하지 못함. 주의: 경계 근처 사람에 대한 효과라 멀리 있는 사람에겐 일반화가 제한된다. 예) 박빙 당선(득표차 0 근처) → 다음 선거 득표율 +7.4%p.")
concept("⑦", "도구변수·자연실험(IV) — X만 흔드는 ‘외부 스위치’:", "X를 마음대로 못 바꿀 때, ‘X에는 영향을 주지만 다른 경로로는 Y에 영향을 안 주는’ 외부 요인을 이용해 X를 흔들고 그 결과 Y 변화를 본다. 정책·제도 변화나 자연발생 사건(자연실험)이 이런 외생적 흔들림이라, 기록된 특성만 맞추는 PSM보다 신뢰도가 높다. 예) 일본 70세에 본인부담이 뚝 떨어지는 제도, 독일 주마다 다른 방학 시점.")
plain("[방법론 예시 논문] Kim & Lee (2017, J. Health Econ. 53:100-116): 국가암검진을 소득 커트라인 RD로 분석 → 검진·암 발견은 늘었지만 암 사망은 안 줄어듦(다른 채널로 발견 + 고위험자가 오히려 검진 회피). RD의 대표 사례.", lead="◇ ")
plain("Sanghavi et al. (2015, JAMA Intern. Med.) vs Grunau et al. (2020, JAMA): 구급차 ALS(고급) vs BLS(기본). 매칭(PSM)으론 BLS가 더 좋아 보였으나, 자연실험에선 ALS가 더 좋음 → PSM이 ‘숨은 중증도’를 못 잡아 생긴 역설. 자연실험 없는 PSM의 한계를 보여줌.", lead="◇ ")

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
print("saved docx BODY_PT=%.1f NCOLS=%s" % (BODY_PT, NCOLS))

# ---- 동일 내용으로 PDF 렌더 (weasyprint) ----
CSS = """
@page { size: A4; margin: 0.8cm; }
* { box-sizing: border-box; }
body { font-family: 'WenQuanYi Zen Hei','Noto Sans CJK KR','Unifont',sans-serif;
       font-size: %(body)spt; line-height: 1.2; color: #000; margin: 0;
       column-count: %(ncol)s; column-gap: 9pt; }
.section { background:#1F3864; color:#fff; font-weight:bold; font-size:%(head)spt;
           padding:1.5px 4px; margin:6px 0 3px; break-inside:avoid; }
.section:first-child { margin-top:0; }
.claim { background:#E9EEF6; padding:2px 4px; margin:2px 0; break-inside:avoid; }
.item { margin:0 0 1.8px; padding-left:9pt; text-indent:-9pt; break-inside:avoid; }
.navy{color:#1F3864;} .accent{color:#A3261C;} .green{color:#1E5E3A;}
b{font-weight:bold;}
""" % {"body": BODY_PT, "head": H_PT, "ncol": NCOLS}

HTML_DOC = "<html><head><meta charset='utf-8'><style>%s</style></head><body>%s</body></html>" % (
    CSS, "".join(HTML_PARTS))

try:
    from weasyprint import HTML
    doc_pdf = HTML(string=HTML_DOC).render()
    npages = len(doc_pdf.pages)
    doc_pdf.write_pdf("/home/user/-pdf-/기말고사_Assist_Paper.pdf")
    print("saved pdf pages=%d" % npages)
except Exception as e:  # weasyprint 미설치 등
    print("pdf skipped:", e)

# -*- coding: utf-8 -*-
# 손익전망_2026-2027.xlsx 생성 스크립트
# 근거: 2026.9.17 조회 손익계산서(제3~6기) + 대화로 확인한 확정 정보(원장 제공)
# 단위: 만원. 노란색+파란글씨 셀 = 수정 가능한 가정, 검정 = 수식, 초록 = 타 시트 참조.
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT = '맑은 고딕'


def f(bold=False, color='000000', size=10):
    return Font(name=FONT, size=size, bold=bold, color=color)


BLUE = '0000FF'      # 하드코딩 입력
GREEN = '008000'     # 타 시트 참조
YELLOW = PatternFill('solid', fgColor='FFFF00')
GRAY = PatternFill('solid', fgColor='F2F2F2')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
NUM = '#,##0;(#,##0);-'
PCT = '0.0%'

wb = openpyxl.Workbook()


def cell(ws, ref, value, font=None, fill=None, fmt=None, align=None, border=True):
    c = ws[ref]
    c.value = value
    c.font = font or f()
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align)
    if border:
        c.border = THIN
    return c


def inp(ws, ref, value, fmt=NUM, note=None):
    """수정 가능한 가정 셀: 노란 배경 + 파란 글씨"""
    c = cell(ws, ref, value, font=f(color=BLUE), fill=YELLOW, fmt=fmt)
    return c


def head(ws, ref, text):
    cell(ws, ref, text, font=f(bold=True), fill=GRAY, border=True)


# ───────────────────────── 시트1: 가정 ─────────────────────────
ws = wb.active
ws.title = '가정'
ws.column_dimensions['A'].width = 40
for col in 'BCD':
    ws.column_dimensions[col].width = 13
ws.column_dimensions['E'].width = 52

cell(ws, 'A1', '2026~2027 손익 전망 모델 — 가정', font=f(bold=True, size=13), border=False)
cell(ws, 'A2', '노란색+파란글씨 셀만 수정하세요. 나머지는 수식입니다. (단위: 만원)',
     font=f(color='808080'), border=False)

# ① 2026년
cell(ws, 'A4', '① 2026년: 1~8월 기장 실적 + 잔여 가정', font=f(bold=True), fill=GRAY)
cell(ws, 'A5', '기장료 실적(1~8월 기장분)')
inp(ws, 'B5', 12101)
cell(ws, 'E5', '출처: 손익계산서 제6기 (2026.9.17 조회). 9월분 미기장 상태', font=f(color='808080'), border=False)
cell(ws, 'A6', '조정료 실적')
inp(ws, 'B6', 10568)
cell(ws, 'E6', '출처: 상동. 조정 시즌(3·5·6월) 종료로 연간분 거의 인식', font=f(color='808080'), border=False)
cell(ws, 'A7', '용역수입 실적')
inp(ws, 'B7', 14051)
cell(ws, 'E7', '출처: 상동. 이 중 7,400은 프리랜서 소싱분(외주 50%)', font=f(color='808080'), border=False)
cell(ws, 'A8', '기장료 월액 (9~12월)')
inp(ws, 'B8', 1580)
cell(ws, 'E8', '원장 확인 (2026.9.17): 9~12월 월 1,580 확정', font=f(color='808080'), border=False)
cell(ws, 'A9', '조정료 4분기 추가')
inp(ws, 'B9', 200)
cell(ws, 'A10', '용역 4분기 추가 (미수 2,000 포함)')
inp(ws, 'B10', 3000)
cell(ws, 'E10', '10월 종료 용역 미수 2,000 확정 + 11~12월 신규 1,000 가정', font=f(color='808080'), border=False)
cell(ws, 'A11', '→ 2026E 기장료')
cell(ws, 'B11', '=B5+B8*4', fmt=NUM)
cell(ws, 'A12', '→ 2026E 조정료')
cell(ws, 'B12', '=B6+B9', fmt=NUM)
cell(ws, 'A13', '→ 2026E 용역수입')
cell(ws, 'B13', '=B7+B10', fmt=NUM)
cell(ws, 'A14', '→ 2026E 매출액')
cell(ws, 'B14', '=SUM(B11:B13)', font=f(bold=True), fmt=NUM)

# ② 2027 매출
cell(ws, 'A16', '② 2027년 매출 가정', font=f(bold=True), fill=GRAY)
cell(ws, 'A17', '기장료 월평균')
inp(ws, 'B17', 1710)
cell(ws, 'E17', '현 1,580에서 거래처 순증 반영 (최근 3년 연 +15% 추세)', font=f(color='808080'), border=False)
cell(ws, 'A18', '조정료율 (전년 기장료 대비)')
inp(ws, 'B18', 0.65, fmt=PCT)
cell(ws, 'E18', '3개년 실측 63~66%로 안정 → 65% 적용', font=f(color='808080'), border=False)
cell(ws, 'A19', '용역 시나리오 선택 (1보수/2기본/3낙관)')
inp(ws, 'B19', 2, fmt='0')
cell(ws, 'A20', '  시나리오1 보수 (스팟 회귀)')
inp(ws, 'B20', 11000)
cell(ws, 'A21', '  시나리오2 기본 (최근 2년 평균대)')
inp(ws, 'B21', 14500)
cell(ws, 'A22', '  시나리오3 낙관 (2026 수준 유지)')
inp(ws, 'B22', 18000)
cell(ws, 'A23', '용역 중 프리랜서 소싱 비중')
inp(ws, 'B23', 0.5, fmt=PCT)
cell(ws, 'E23', '2026 실측: 14,051 중 7,400 소싱 (약 53%)', font=f(color='808080'), border=False)
cell(ws, 'A24', '소싱분 외주 지급률')
inp(ws, 'B24', 0.5, fmt=PCT)
cell(ws, 'E24', '프리랜서 세무사 배분 50% 고정 (원장 확인)', font=f(color='808080'), border=False)

# ③ 인건비
cell(ws, 'A26', '③ 인건비 (2026년 계약 기준 → 27년 인상 반영)', font=f(bold=True), fill=GRAY)
cell(ws, 'A27', '2027년 연봉 인상률')
inp(ws, 'B27', 0.1, fmt=PCT)
cell(ws, 'A28', '세무사 기본급(월) / 상여 횟수(월급 100%)')
inp(ws, 'B28', 300)
inp(ws, 'C28', 2, fmt='0')
cell(ws, 'E28', '2026.6.1 입사. 연봉 = 기본×(12+상여횟수)', font=f(color='808080'), border=False)
cell(ws, 'A29', '직원1 연봉 (상여 없음)')
inp(ws, 'B29', 2600)
cell(ws, 'E29', '2026.7.14 입사', font=f(color='808080'), border=False)
cell(ws, 'A30', '직원2 연봉 (상여 없음)')
inp(ws, 'B30', 2600)
cell(ws, 'A31', '신규 채용 여부 (1=채용 / 0=안함)')
inp(ws, 'B31', 1, fmt='0')
cell(ws, 'E31', "'연도별추이' 시트 2027E 열이 이 선택을 따름", font=f(color='808080'), border=False)
cell(ws, 'A32', '신규 직원 연봉')
inp(ws, 'B32', 2600)
cell(ws, 'E32', '권고 밴드 2,400~2,600 (기존 직원 인상 후 2,860과 역전 방지)', font=f(color='808080'), border=False)
cell(ws, 'A33', '4대보험 사업주 부담률')
inp(ws, 'B33', 0.106, fmt='0.0%')
cell(ws, 'A34', '퇴직급여 적립률')
inp(ws, 'B34', 0.0833, fmt='0.00%')

# ④ 고정비·기타
cell(ws, 'A36', '④ 고정비·기타', font=f(bold=True), fill=GRAY)
cell(ws, 'A37', '관리비 (월)')
inp(ws, 'B37', 50)
cell(ws, 'A38', '월세 (월, 부가세 포함)')
inp(ws, 'B38', 209)
cell(ws, 'A39', '청소비 (월)')
inp(ws, 'B39', 30)
cell(ws, 'A40', '식대·복리후생 (월)')
inp(ws, 'B40', 105)
cell(ws, 'E40', '원장 제공 식대 60~80 + 장부상 기타 복리 → 105 적용', font=f(color='808080'), border=False)
cell(ws, 'A41', '통신비·CMS (월)')
inp(ws, 'B41', 30)
cell(ws, 'A42', '신규 직원 식대 (월)')
inp(ws, 'B42', 10)
cell(ws, 'A43', '본인 건강보험 경비분 (연)')
inp(ws, 'B43', 900)
cell(ws, 'E43', '본인 4대보험 월 180 중 국민연금(연 1,260)은 경비 아닌 소득공제 → ⑤에 반영', font=f(color='808080'), border=False)
cell(ws, 'A44', '기타 영업경비 (연, 카드 경비처리 포함)')
inp(ws, 'B44', 4100)
cell(ws, 'E44', '장부 실측: 접대·소모·용품·여비·도서 등 월 172 + 비외주 수수료 월 165', font=f(color='808080'), border=False)
cell(ws, 'A45', '고용지원금 (연, 2027 수령 예정)')
inp(ws, 'B45', 720)
cell(ws, 'E45', '청년도약장려·고용촉진: 세무사+직원 각 360 (1년 고용유지 조건, 과세)', font=f(color='808080'), border=False)
cell(ws, 'A46', '잡이익 (연)')
inp(ws, 'B46', 350)
cell(ws, 'A47', '카드 경비처리분 (연, 실질 몫 가산용)')
inp(ws, 'B47', 4000)
cell(ws, 'E47', '원장 개인 카드 사용분 — 이미 경비 반영되어 있어 실질 몫에 가산', font=f(color='808080'), border=False)

# ⑤ 세금
cell(ws, 'A49', '⑤ 종합소득세', font=f(bold=True), fill=GRAY)
cell(ws, 'A50', '국민연금 소득공제 (연)')
inp(ws, 'B50', 1260)
cell(ws, 'A51', '인적·기타 소득공제 (연)')
inp(ws, 'B51', 700)
cell(ws, 'A52', '세액공제 — 자녀 등 (연)')
inp(ws, 'B52', 200)
cell(ws, 'A53', '통합고용세액공제 유형 (1청년/2일반)')
inp(ws, 'B53', 1, fmt='0')
cell(ws, 'A54', '  청년 등 우대 (수도권)')
inp(ws, 'B54', 1450)
cell(ws, 'E54', '신규 채용분에만 적용. 요건·개정 여부는 신고 시 확인', font=f(color='808080'), border=False)
cell(ws, 'A55', '  일반')
inp(ws, 'B55', 850)
cell(ws, 'A56', '지방소득세율 (소득세 대비)')
inp(ws, 'B56', 0.1, fmt='0%')

cell(ws, 'A58', '종합소득세 세율표 (과세표준 하한 / 세율 / 누진공제, 만원)', font=f(bold=True), fill=GRAY)
head(ws, 'B59', '하한')
head(ws, 'C59', '세율')
head(ws, 'D59', '누진공제')
brackets = [(0, 0.06, 0), (1400, 0.15, 126), (5000, 0.24, 576), (8800, 0.35, 1544),
            (15000, 0.38, 1994), (30000, 0.40, 2594), (50000, 0.42, 3594), (100000, 0.45, 6594)]
for i, (lo, rate, ded) in enumerate(brackets):
    r = 60 + i
    inp(ws, f'B{r}', lo)
    inp(ws, f'C{r}', rate, fmt=PCT)
    inp(ws, f'D{r}', ded)

# ───────────────────── 시트2: 손익전망2027 ─────────────────────
ws2 = wb.create_sheet('손익전망2027')
ws2.column_dimensions['A'].width = 38
ws2.column_dimensions['B'].width = 15
ws2.column_dimensions['C'].width = 15
ws2.column_dimensions['D'].width = 56

cell(ws2, 'A1', '2027년 손익 전망', font=f(bold=True, size=13), border=False)
cell(ws2, 'A2', "(단위: 만원) — 가정은 '가정' 시트에서 조정", font=f(color='808080'), border=False)
head(ws2, 'A3', '구분')
head(ws2, 'B3', '채용 없음 (3인)')
head(ws2, 'C3', '신규 1명 채용')

rows2 = [
    # (행, 항목, B수식, C수식, 굵게, 비고)
    (4,  'Ⅰ. 매출액', '=SUM(B5:B7)', '=SUM(C5:C7)', True, ''),
    (5,  '　기장료', '=가정!$B$17*12', '=B5', False, '월평균 × 12'),
    (6,  '　조정료', '=ROUND(가정!$B$11*가정!$B$18,0)', '=B6', False, '2026E 기장료 × 조정료율'),
    (7,  '　용역수입', '=CHOOSE(가정!$B$19,가정!$B$20,가정!$B$21,가정!$B$22)', '=B7', False, '시나리오 선택값'),
    (9,  'Ⅱ. 비용', '=SUM(B10:B16)', '=SUM(C10:C16)', True, ''),
    (10, '　외주비 (프리랜서)', '=ROUND(B7*가정!$B$23*가정!$B$24,0)', '=B10', False, '용역 × 소싱비중 × 50%'),
    (11, '　인건비 — 기존 3인 (보험·퇴직 포함)',
         '=ROUND((가정!$B$28*(1+가정!$B$27)*(12+가정!$C$28)+(가정!$B$29+가정!$B$30)*(1+가정!$B$27))*(1+가정!$B$33+가정!$B$34),0)',
         '=B11', False, '10% 인상 반영'),
    (12, '　인건비 — 신규 1인', 0,
         '=ROUND(가정!$B$32*(1+가정!$B$33+가정!$B$34)+가정!$B$42*12,0)', False, '연봉 + 보험·퇴직 + 식대'),
    (13, '　사무실 고정비', '=(가정!$B$37+가정!$B$38+가정!$B$39+가정!$B$41)*12', '=B13', False, '관리+월세+청소+통신CMS'),
    (14, '　식대·복리후생', '=가정!$B$40*12', '=B14', False, ''),
    (15, '　본인 건강보험 (경비분)', '=가정!$B$43', '=B15', False, ''),
    (16, '　기타 영업경비', '=가정!$B$44', '=B16', False, '카드 경비처리 포함'),
    (18, 'Ⅲ. 영업이익', '=B4-B9', '=C4-C9', True, ''),
    (19, '　영업외수익 (지원금+잡이익)', '=가정!$B$45+가정!$B$46', '=B19', False, '지원금 720은 과세 대상'),
    (20, 'Ⅳ. 세전이익', '=B18+B19', '=C18+C19', True, ''),
    (22, '　과세표준', '=MAX(0,B20-가정!$B$50-가정!$B$51)', '=MAX(0,C20-가정!$B$50-가정!$B$51)', False, '연금·인적공제 차감'),
    (23, '　산출세액 (지방세 포함)',
         '=ROUND((B22*INDEX(가정!$C$60:$C$67,MATCH(B22,가정!$B$60:$B$67,1))-INDEX(가정!$D$60:$D$67,MATCH(B22,가정!$B$60:$B$67,1)))*(1+가정!$B$56),0)',
         '=ROUND((C22*INDEX(가정!$C$60:$C$67,MATCH(C22,가정!$B$60:$B$67,1))-INDEX(가정!$D$60:$D$67,MATCH(C22,가정!$B$60:$B$67,1)))*(1+가정!$B$56),0)',
         False, '세율표 구간 적용'),
    (24, '　세액공제', '=가정!$B$52', '=가정!$B$52+CHOOSE(가정!$B$53,가정!$B$54,가정!$B$55)', False, '채용 시 통합고용세액공제 가산'),
    (25, '　결정세액', '=MAX(0,B23-B24)', '=MAX(0,C23-C24)', False, ''),
    (26, 'Ⅴ. 세후 소득', '=B20-B25', '=C20-C25', True, ''),
    (27, '　+ 카드 경비처리분', '=가정!$B$47', '=B27', False, ''),
    (28, 'Ⅵ. 원장 실질 몫', '=B26+B27', '=C26+C27', True, ''),
    (30, '참고: 직원 인건비율 (인건비/매출)', '=(B11+B12)/B4', '=(C11+C12)/C4', False, '적정 밴드 25~30%'),
]
for r, label, fb, fc, bold, note in rows2:
    cell(ws2, f'A{r}', label, font=f(bold=bold))
    fmt = PCT if r == 30 else NUM
    for col, formula in (('B', fb), ('C', fc)):
        c = cell(ws2, f'{col}{r}', formula, font=f(bold=bold), fmt=fmt)
        if isinstance(formula, str) and '가정!' in formula:
            c.font = f(bold=bold, color=GREEN)
    if note:
        cell(ws2, f'D{r}', note, font=f(color='808080'), border=False)
for r in (4, 9, 18, 20, 26, 28):
    for col in 'ABC':
        ws2[f'{col}{r}'].fill = GRAY

# ───────────────────── 시트3: 연도별추이 ─────────────────────
ws3 = wb.create_sheet('연도별추이')
ws3.column_dimensions['A'].width = 24
for i in range(2, 8):
    ws3.column_dimensions[get_column_letter(i)].width = 12
ws3.column_dimensions['H'].width = 50

cell(ws3, 'A1', '연도별 손익 추이 (단위: 만원)', font=f(bold=True, size=13), border=False)
cell(ws3, 'A2', '2023~2025 실적(파란 숫자, 손익계산서), 2026E·2027E는 수식', font=f(color='808080'), border=False)
head(ws3, 'A3', '구분')
for col, label in (('B', '2023 실적'), ('C', '2024 실적'), ('D', '2025 실적'), ('E', '2026E'), ('F', '2027E')):
    head(ws3, f'{col}3', label)

actual = {  # 2023, 2024, 2025 (만원)
    '기장료': (10986, 13874, 16056),
    '조정료': (6022, 7176, 8760),
    '용역수입': (9237, 6099, 10929),
    '총비용(판관비 등)': (16443, 18310, 23561),
    '영업외손익(순)': (96, 369, -98),
    '세전이익': (9898, 9208, 12087),
}
labels3 = ['기장료', '조정료', '용역수입', '매출액', '성장률(YoY)', '총비용(판관비 등)', '영업외손익(순)', '세전이익']
for i, label in enumerate(labels3):
    r = 4 + i
    cell(ws3, f'A{r}', label, font=f(bold=label in ('매출액', '세전이익')))
for col_i, year_i in (('B', 0), ('C', 1), ('D', 2)):
    for label, r in (('기장료', 4), ('조정료', 5), ('용역수입', 6), ('총비용(판관비 등)', 9), ('영업외손익(순)', 10)):
        cell(ws3, f'{col_i}{r}', actual[label][year_i], font=f(color=BLUE), fmt=NUM)
    cell(ws3, f'{col_i}7', f'=SUM({col_i}4:{col_i}6)', font=f(bold=True), fmt=NUM)
    cell(ws3, f'{col_i}11', f'={col_i}7-{col_i}9+{col_i}10', font=f(bold=True), fmt=NUM)
for col in 'CDEF':
    prev = chr(ord(col) - 1)
    cell(ws3, f'{col}8', f'={col}7/{prev}7-1', fmt=PCT)
# 2026E
cell(ws3, 'E4', '=가정!B11', font=f(color=GREEN), fmt=NUM)
cell(ws3, 'E5', '=가정!B12', font=f(color=GREEN), fmt=NUM)
cell(ws3, 'E6', '=가정!B13', font=f(color=GREEN), fmt=NUM)
cell(ws3, 'E7', '=SUM(E4:E6)', font=f(bold=True), fmt=NUM)
inp(ws3, 'E9', 25000)
cell(ws3, 'H9', '2026E 비용 가정: 1~8월 실적 14,700 + 잔여 4개월 + 결산 일괄(보험 등)', font=f(color='808080'), border=False)
inp(ws3, 'E10', 580)
cell(ws3, 'E11', '=E7-E9+E10', font=f(bold=True), fmt=NUM)
# 2027E (가정!B31 채용 여부에 따라 열 선택)
for r, b_ref, c_ref in ((4, 'B5', 'C5'), (5, 'B6', 'C6'), (6, 'B7', 'C7'), (7, 'B4', 'C4'),
                        (9, 'B9', 'C9'), (10, 'B19', 'C19'), (11, 'B20', 'C20')):
    bold = r in (7, 11)
    cell(ws3, f'F{r}', f'=IF(가정!$B$31=1,손익전망2027!{c_ref},손익전망2027!{b_ref})',
         font=f(bold=bold, color=GREEN), fmt=NUM)

for sheet in (ws, ws2, ws3):
    sheet.sheet_view.showGridLines = True

out = '/home/user/claude/사무실손익/손익전망_2026-2027.xlsx'
wb.save(out)
print('saved:', out)

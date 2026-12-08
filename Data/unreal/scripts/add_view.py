import sys
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter as L

F = sys.argv[1]
wb = load_workbook(F)
IN = wb['검수 관리표']; SRC = "'검수 관리표'"
HR, FIRST, LAST = 6, 7, 300          # 입력 시트: 머리글 6행, 데이터 7~300행
NC = 11                                # A~K
KEY = 'M'                              # 정렬 키 (숨김)
COL = {IN.cell(HR, j).value.split('\n')[0]: j for j in range(1, NC + 1)}
cS, cV, cC = L(COL['상태']), L(COL['심각도']), L(COL['컴포넌트'])

# 1) 입력 시트: 정렬 키 열 + 요약을 수식으로
IN[f'{KEY}{HR}'] = '정렬키'
for r in range(FIRST, LAST + 1):
    IN[f'{KEY}{r}'] = (f'=IF({cC}{r}="","",IFERROR(MATCH({cS}{r},{{"예정","확인 필요","완료"}},0),2)*100000'
                       f'+IFERROR(MATCH({cV}{r},{{"높음","중간","낮음"}},0),4)*10000+ROW())')
IN.column_dimensions[KEY].hidden = True
rng = lambda c: f'{SRC}!${c}${FIRST}:${c}${LAST}'

def summary(ws, src_prefix):
    s = f'{src_prefix}${cS}${FIRST}:${cS}${LAST}'; c = f'{src_prefix}${cC}${FIRST}:${cC}${LAST}'
    ws['C4'] = f'=COUNTIF({c},"?*")'
    ws['E4'] = f'=COUNTIF({s},"완료")'; ws['G4'] = f'=COUNTIF({s},"예정")'; ws['I4'] = f'=COUNTIF({s},"확인 필요")'
summary(IN, '')

# 2) 현황 시트 (자동 정렬 보기)
if '현황' in wb.sheetnames: del wb['현황']
V = wb.create_sheet('현황', 0)
V['A1'] = 'SP3i WKNDR EXT 검수 현황 (자동 정렬)'; V['A1'].font = Font(bold=True, size=14)
V['A2'] = "'검수 관리표' 시트에서 입력·수정하면 이 시트가 자동으로 정리됩니다. 진행 중 → 완료 순이며, 이 시트는 직접 수정하지 마세요."
V['A2'].font = Font(color='C00000', size=9)
for addr in ('B4', 'C4', 'D4', 'E4', 'F4', 'G4', 'H4', 'I4'):
    s = IN[addr]; d = V[addr]; d.value = s.value
    d.font, d.fill, d.border, d.alignment = copy(s.font), copy(s.fill), copy(s.border), copy(s.alignment)
summary(V, SRC + '!')
for j in range(1, NC + 1):
    s = IN.cell(HR, j); d = V.cell(HR, j, s.value)
    d.font, d.fill, d.border, d.alignment = copy(s.font), copy(s.fill), copy(s.border), copy(s.alignment)
    V.column_dimensions[L(j)].width = IN.column_dimensions[L(j)].width or 10
V.row_dimensions[HR].height = IN.row_dimensions[HR].height or 30
keys = rng(KEY)
for i, r in enumerate(range(FIRST, LAST + 1), 1):
    for j in range(1, NC + 1):
        col = L(j)
        V.cell(r, j, f'=IFERROR(INDEX({rng(col)},MATCH(SMALL({keys},{i}),{keys},0))&"","")')
        V.cell(r, j).alignment = copy(IN.cell(FIRST, j).alignment); V.cell(r, j).font = Font(size=10)

# 3) 조건부 서식: 테두리, 상태·심각도 색, 완료 구역 회색 + 구분선
area = f'A{FIRST}:{L(NC)}{LAST}'
thin = Side(style='thin', color='BFBFBF'); thick = Side(style='medium', color='2F3B4C')
cf = V.conditional_formatting
cf.add(area, FormulaRule(formula=[f'AND(${cS}{FIRST}="완료",${cS}{FIRST - 1}<>"완료")'], stopIfTrue=False,
                         border=Border(top=thick, left=thin, right=thin, bottom=thin)))
cf.add(area, FormulaRule(formula=[f'${cS}{FIRST}="완료"'], font=Font(color='808080'), fill=PatternFill('solid', fgColor='F2F2F2'),
                         border=Border(left=thin, right=thin, top=thin, bottom=thin)))
cf.add(area, FormulaRule(formula=[f'${cC}{FIRST}<>""'], border=Border(left=thin, right=thin, top=thin, bottom=thin)))
for val, colr in (('완료', 'C6EFCE'), ('예정', 'FFE699'), ('확인 필요', 'F8CBAD')):
    cf.add(f'{cS}{FIRST}:{cS}{LAST}', FormulaRule(formula=[f'${cS}{FIRST}="{val}"'], fill=PatternFill('solid', fgColor=colr)))
for val, colr in (('높음', 'F4B183'), ('중간', 'FFE699'), ('낮음', 'E2EFDA')):
    cf.add(f'{cV}{FIRST}:{cV}{LAST}', FormulaRule(formula=[f'AND(${cS}{FIRST}<>"완료",${cV}{FIRST}="{val}")'], fill=PatternFill('solid', fgColor=colr)))
# 구분 라벨: 완료 구역 시작 행 왼쪽 바깥(L열)에 표시
for r in range(FIRST, LAST + 1):
    V[f'L{r}'] = f'=IF(AND({cS}{r}="완료",{cS}{r - 1}<>"완료"),"▲ 진행 중  ▼ 완료","")'
    V[f'L{r}'].font = Font(bold=True, color='2F3B4C', size=9)
V.column_dimensions['L'].width = 18
V.freeze_panes = f'D{FIRST}'
V.sheet_view.zoomScale = 90
wb.active = 0
wb.save(F); print('saved', wb.sheetnames, COL)

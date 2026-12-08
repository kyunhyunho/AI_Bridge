import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SRC, DST = sys.argv[1], sys.argv[2]
R = json.load(open(SRC, encoding='utf-8'))

notes = {
    'T_R_Part_06': ('높음', '노말', '루프랙 X자 마운트. 노말 뒤집힘·평면 흔들림이 가장 심함'),
    'RL_CL_Body_03': ('높음', '노말', '후미등 안쪽. 좌우 동일 → 원본 데이터 문제로 추정'),
    'RR_CL_Body_03': ('높음', '노말', '후미등 안쪽. 좌우 동일 → 원본 데이터 문제로 추정'),
    'F_Bonnet_03': ('높음', '노말', '평평한 면 노말 흔들림 → 하이라이트 줄무늬 가능성'),
    'FL_HL_Glass_07': ('중간', '노말', '평면 흔들림·틀어짐'),
    'FR_HL_Glass_07': ('중간', '노말', '평면 흔들림·틀어짐'),
    'RL_CL_Glass_01': ('중간', '노말', '뒤집힘 있음. 오른쪽 RR_CL_Glass_01은 정상 → 좌우 차이'),
    'FL_HL_Glass_02': ('낮음', '노말', '평면 흔들림 약간'),
    'FR_HL_Glass_02': ('낮음', '노말', '평면 흔들림 약간'),
    'T_RR_Body_05': ('낮음', '노말', '평면 흔들림 약간'),
    'FL_HL_Glass_04': ('중간', 'UV', 'UV가 한 점에 몰림(사실상 UV 없음)'),
    'FR_HL_Glass_04': ('중간', 'UV', 'UV가 한 점에 몰림(사실상 UV 없음)'),
    'L_P_Body_05': ('낮음', 'UV', 'UV가 가로 0~0.11에 납작하게 몰림 → 텍스처 늘어남 가능'),
    'R_P_Body_04': ('낮음', 'UV', 'UV가 가로 0~0.11에 납작하게 몰림 → 텍스처 늘어남 가능'),
}
order = {'높음': 0, '중간': 1, '낮음': 2}
by = {r['comp']: r for r in R}

H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='2F3B4C')
lv = {'높음': 'F8CBAD', '중간': 'FFE699', '낮음': 'E2EFDA'}
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)

def sheet(ws, head, rows, widths):
    ws.append(head)
    for c in ws[1]: c.font = H; c.fill = HF; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for c in row: c.border = B; c.alignment = Alignment(vertical='center', wrap_text=c.row == 1 or isinstance(c.value, str) and len(c.value) > 20)
    for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions

wb = Workbook()
ws = wb.active; ws.title = '문제 의심'
rows = []
for k, (lvl, kind, note) in sorted(notes.items(), key=lambda x: (order[x[1][0]], x[1][1], x[0])):
    r = by[k]; ub = r['uvbox']
    rows.append([lvl, kind, k, r['mesh'], r['tris'], r['flip_pct'], r['bad_area_pct'], r.get('flat_bad_pct', 0),
                 f"U {ub[0][0]}~{ub[1][0]} / V {ub[0][1]}~{ub[1][1]}", note])
sheet(ws, ['심각도', '구분', '컴포넌트', '스태틱 메쉬', '삼각형 수', '노말 뒤집힘 %', '노말 크게 틀어짐 %\n(25° 이상, 면적)', '평평한 면 흔들림 %\n(8° 이상, 면적)', 'UV 범위', '내용'],
      rows, [8, 7, 18, 22, 11, 12, 16, 16, 22, 50])
for row in ws.iter_rows(min_row=2):
    row[0].fill = PatternFill('solid', fgColor=lv[row[0].value]); row[0].alignment = Alignment(horizontal='center', vertical='center')

ws2 = wb.create_sheet('전체 153개')
rows = []
for r in sorted(R, key=lambda r: -max(r['flip_pct'], r['bad_area_pct'], r.get('flat_bad_pct', 0))):
    ub = r['uvbox']
    rows.append([r['comp'], r['mesh'], r['tris'], r['flip_pct'], r['bad_area_pct'], r.get('flat_bad_pct', 0), r['seam'],
                 f"U {ub[0][0]}~{ub[1][0]} / V {ub[0][1]}~{ub[1][1]}", notes.get(r['comp'], ('',))[0] or '정상'])
sheet(ws2, ['컴포넌트', '스태틱 메쉬', '삼각형 수', '노말 뒤집힘 %', '노말 크게 틀어짐 %', '평평한 면 흔들림 %', '불필요한 하드엣지 정점 수', 'UV 범위', '판정'],
      rows, [18, 22, 11, 12, 16, 16, 18, 22, 8])

ws3 = wb.create_sheet('검사 기준')
for line in [
    ['대상', 'BP_SP3i_WKNDR_EXT 스태틱 메쉬 153개 (LOD0)'],
    ['노말 뒤집힘 %', '정점 노말이 면 방향과 반대(90° 이상)인 삼각형 비율'],
    ['노말 크게 틀어짐 %', '정점 노말이 주변 면 어느 것과도 25° 이상 어긋난 정점의 면적 비율'],
    ['평평한 면 흔들림 %', '주변 면이 4° 이내로 평평한데 노말이 8° 이상 흔들리는 정점의 면적 비율 (울퉁불퉁·줄무늬 원인)'],
    ['불필요한 하드엣지', '같은 위치·평평한 면인데 노말이 15° 이상 갈라진 정점 수 (참고용)'],
    ['UV 범위', 'UV0 최소~최대. 한 점에 몰리거나 한쪽으로 납작하면 텍스처가 깨지거나 늘어남'],
    ['주의', '메쉬 데이터 기준 자동 판정. 화면 캡처 확인은 못 함 (에디터가 백그라운드라 캡처 실패)'],
]: ws3.append(line)
ws3.column_dimensions['A'].width = 20; ws3.column_dimensions['B'].width = 90
for c in ws3['A']: c.font = Font(bold=True)
wb.save(DST); print('saved', DST, len(R))

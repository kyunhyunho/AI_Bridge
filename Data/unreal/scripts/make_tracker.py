import json, sys
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SRC, DST = sys.argv[1], sys.argv[2]
R = json.load(open(SRC, encoding='utf-8'))

# 위치 | 컴포넌트 | 문제 유형 | 내용 | 조치 | 출처 | 심각도 | 상태 | 현재 씬 확인
ROWS = [
    ['Side', 'R_P_Body_02', '메쉬', '스태틱 메쉬 교체 후 블루프린트에 적용', '메쉬 교체', '작업 메모', '', '완료', '교체된 메쉬 적용됨'],
    ['Side', 'L_P_Body_02', '메쉬', '스태틱 메쉬 교체 후 블루프린트에 적용', '메쉬 교체', '작업 메모', '', '완료', '교체된 메쉬 적용됨'],
    ['Front · 헤드램프', 'FL_HL_Glass_08, FL_HL_Glass_09', '겹침', '겹친 메쉬 삭제 (261204_SP3i_WKNDR_V02로 최신화)', '삭제', '작업 메모', '', '완료', '씬에 없음 (삭제 확인)'],
    ['Front · 헤드램프', 'FR_HL_Glass_08, FR_HL_Glass_09', '겹침', '겹친 메쉬 삭제 (261204_SP3i_WKNDR_V02로 최신화)', '삭제', '작업 메모', '', '완료', '씬에 없음 (삭제 확인)'],
    ['Front · 범퍼', 'F_B_Body_10', 'UV', 'UV 문제. 메쉬 교체로 해결', '메쉬 교체', '작업 메모', '', '예정', '기존 메쉬 그대로'],
    ['Rear · 리어램프', 'RL_CL_Glass_02', 'UV', 'UV 문제. 원본 메쉬 교체로 해결', '메쉬 교체', '작업 메모', '', '예정', '기존 메쉬 그대로'],
    ['Rear · 리어램프', 'RL_CL_Body_04, RR_CL_Body_04', '겹침', 'RL/RR_CL_Body_03과 겹쳐 있음', '삭제', '작업 메모', '', '예정', '아직 있음'],
    ['Rear · 리어램프', 'RL_CL_Body_05, 06 / RR_CL_Body_05, 06', '구조', 'RL/RR_CL_Body 그룹에 추가 (언리얼 씬 업데이트)', '추가', '작업 메모', '', '예정', '05는 있음, 06은 없음'],
    ['Rear · 리어램프', 'RL/RR_CL_Body_05, 06 → 04, 05', '구조', '04 삭제에 맞춰 번호를 04, 05로 당김', '이름 변경', '작업 메모', '', '예정', '변경 전 (01~05 존재)'],
    ['Rear · 리어램프', 'RL_CL_Body_03, RR_CL_Body_03', '노말', '노말 수정 필요. 자동 검사: 뒤집힘 4%, 평평한 면 흔들림 21%', '노말 수정', '작업 메모 + 자동 검사', '높음', '예정', '-'],
    ['Top · 루프랙', 'T_R_Part_03, T_R_Part_04', '재질', '카본 패턴 제작 필요', '재질 제작', '작업 메모', '', '예정', '-'],
    ['(대상 미정)', '-', '재질', 'LED 판이 필요한 오브젝트 있음', 'LED 판 제작', '작업 메모', '', '예정', '-'],
    ['Rear · 리어램프', '리어램프 전체', '데이터', '누락된 데이터 보강 필요', '데이터 보강', '작업 메모', '', '예정', '-'],
    ['Top · 루프랙', 'T_R_Part_06', '노말', 'X자 마운트. 노말 뒤집힘 32%, 평평한 면 흔들림 67% (가장 심함)', '노말 수정', '자동 검사', '높음', '확인 필요', '-'],
    ['Front · 보닛', 'F_Bonnet_03', '노말', '평평한 면 흔들림 16% → 하이라이트 줄무늬 가능성', '노말 수정', '자동 검사', '높음', '확인 필요', '-'],
    ['Front · 헤드램프', 'FL_HL_Glass_07, FR_HL_Glass_07', '노말', '평평한 면 흔들림 7%, 크게 틀어짐 4% (좌우 동일)', '노말 수정', '자동 검사', '중간', '확인 필요', '-'],
    ['Rear · 리어램프', 'RL_CL_Glass_01', '노말', '노말 뒤집힘 3%. 오른쪽 RR_CL_Glass_01은 정상 → 좌우 차이', '노말 수정', '자동 검사', '중간', '확인 필요', '-'],
    ['Front · 헤드램프', 'FL_HL_Glass_04, FR_HL_Glass_04', 'UV', 'UV가 한 점에 몰림 (사실상 UV 없음)', 'UV 수정', '자동 검사', '중간', '확인 필요', '-'],
    ['Front · 헤드램프', 'FL_HL_Glass_02, FR_HL_Glass_02', '노말', '평평한 면 흔들림 4% (가벼움)', '노말 수정', '자동 검사', '낮음', '확인 필요', '-'],
    ['Top · 루프랙', 'T_RR_Body_05', '노말', '평평한 면 흔들림 2% (가벼움)', '노말 수정', '자동 검사', '낮음', '확인 필요', '-'],
    ['Side', 'L_P_Body_05, R_P_Body_04', 'UV', 'UV가 가로 0~0.11에 납작하게 몰림 → 텍스처 늘어남 가능', 'UV 수정', '자동 검사', '낮음', '확인 필요', '-'],
]
HEAD = ['No', '날짜', '위치', '컴포넌트', '문제 유형', '내용', '조치', '출처', '심각도', '상태', '현재 씬 확인\n(12/07)', '비고']
WID = [5, 7, 16, 34, 9, 50, 11, 16, 8, 10, 22, 20]

NAVY = '2F3B4C'
H = Font(bold=True, color='FFFFFF', size=10); HF = PatternFill('solid', fgColor=NAVY)
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
STC = {'완료': 'C6EFCE', '예정': 'FFE699', '확인 필요': 'F8CBAD'}
SEV = {'높음': 'F4B183', '중간': 'FFE699', '낮음': 'E2EFDA'}
C = Alignment(horizontal='center', vertical='center', wrap_text=True)
LFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

wb = Workbook(); ws = wb.active; ws.title = '검수 관리표'
ws['A1'] = 'SP3i WKNDR EXT 검수 관리표'; ws['A1'].font = Font(bold=True, size=14)
ws['A2'] = '대상: BP_SP3i_WKNDR_EXT  ·  기준 파일: 261204_SP3i_WKNDR_V02  ·  최종 정리: 2026-12-07'; ws['A2'].font = Font(color='595959', size=9)
st = Counter(r[7] for r in ROWS)
summ = [('전체', len(ROWS), 'D9D9D9'), ('완료', st['완료'], STC['완료']), ('예정', st['예정'], STC['예정']), ('확인 필요', st['확인 필요'], STC['확인 필요'])]
for i, (k, v, col) in enumerate(summ):
    a = ws.cell(4, 3 + i * 2, k); b = ws.cell(4, 4 + i * 2, v)
    for c in (a, b): c.fill = PatternFill('solid', fgColor=col); c.border = B; c.alignment = C
    a.font = Font(bold=True, size=10); b.font = Font(bold=True, size=11)
HR = 6
for j, h in enumerate(HEAD, 1):
    c = ws.cell(HR, j, h); c.font = H; c.fill = HF; c.alignment = C; c.border = B
ws.row_dimensions[HR].height = 30
order = {'완료': 1, '예정': 0, '확인 필요': 2}
sevo = {'높음': 0, '중간': 1, '낮음': 2, '': 3}
rows = sorted(ROWS, key=lambda r: (order[r[7]], sevo[r[6]]))
for i, r in enumerate(rows, 1):
    date = '12/04' if r[5].startswith('작업 메모') else '12/07'
    vals = [i, date] + r + ['']
    for j, v in enumerate(vals, 1):
        c = ws.cell(HR + i, j, v); c.border = B
        c.alignment = LFT if j in (4, 6, 11, 12) else C
        c.font = Font(size=10)
    ws.cell(HR + i, 10).fill = PatternFill('solid', fgColor=STC[r[7]])
    if r[6]: ws.cell(HR + i, 9).fill = PatternFill('solid', fgColor=SEV[r[6]])
for j, w in enumerate(WID, 1): ws.column_dimensions[get_column_letter(j)].width = w
ws.freeze_panes = ws.cell(HR + 1, 5)
ws.auto_filter.ref = f'A{HR}:{get_column_letter(len(HEAD))}{HR + len(rows)}'
ws.sheet_view.zoomScale = 90

# 자동 검사 전체
ws2 = wb.create_sheet('자동검사 전체 153개')
h2 = ['컴포넌트', '스태틱 메쉬', '삼각형 수', '노말 뒤집힘 %', '노말 크게 틀어짐 %', '평평한 면 흔들림 %', 'UV 범위', '판정']
flag = {}
for r in ROWS:
    if r[5] in ('자동 검사', '작업 메모 + 자동 검사'):
        for n in r[1].replace(' ', '').split(','): flag[n] = r[6]
for j, h in enumerate(h2, 1):
    c = ws2.cell(1, j, h); c.font = H; c.fill = HF; c.alignment = C; c.border = B
for i, r in enumerate(sorted(R, key=lambda r: -max(r['flip_pct'], r['bad_area_pct'], r.get('flat_bad_pct', 0))), 2):
    ub = r['uvbox']; s = flag.get(r['comp'], '')
    vals = [r['comp'], r['mesh'], r['tris'], r['flip_pct'], r['bad_area_pct'], r.get('flat_bad_pct', 0), f"U {ub[0][0]}~{ub[1][0]} / V {ub[0][1]}~{ub[1][1]}", s or '정상']
    for j, v in enumerate(vals, 1):
        c = ws2.cell(i, j, v); c.border = B; c.font = Font(size=10); c.alignment = C if j > 2 else LFT
    if s: ws2.cell(i, 8).fill = PatternFill('solid', fgColor=SEV[s])
for j, w in enumerate([18, 22, 11, 13, 16, 16, 24, 8], 1): ws2.column_dimensions[get_column_letter(j)].width = w
ws2.freeze_panes = 'A2'; ws2.auto_filter.ref = ws2.dimensions

# 작성 기준
ws3 = wb.create_sheet('작성 기준')
guide = [
    ('열', '작성 방법'),
    ('위치', 'Front / Side / Rear / Top + 세부 부위 (헤드램프, 범퍼, 리어램프, 루프랙 등)'),
    ('컴포넌트', '아웃라이너 이름 그대로. 좌우 동일 항목은 한 행에 같이 적음'),
    ('문제 유형', '메쉬 / 겹침 / 구조 / 노말 / UV / 재질 / 데이터'),
    ('조치', '메쉬 교체 / 삭제 / 추가 / 이름 변경 / 노말 수정 / UV 수정 / 재질 제작 / LED 판 제작 / 데이터 보강'),
    ('출처', '작업 메모 = 직접 정리한 항목, 자동 검사 = 메쉬 데이터 분석으로 찾은 항목'),
    ('심각도', '자동 검사 항목만. 높음 / 중간 / 낮음'),
    ('상태', '완료 = 수정 끝 / 예정 = 수정할 것 확정 / 확인 필요 = 자동 검사로 찾았고 화면 확인 전'),
    ('현재 씬 확인', '12/07 열린 레벨의 BP_SP3i_WKNDR_EXT와 대조한 결과'),
    ('', ''),
    ('자동 검사 기준', ''),
    ('노말 뒤집힘 %', '정점 노말이 면 방향과 반대(90° 이상)인 삼각형 비율'),
    ('노말 크게 틀어짐 %', '정점 노말이 주변 면 어느 것과도 25° 이상 어긋난 정점의 면적 비율'),
    ('평평한 면 흔들림 %', '주변 면이 4° 이내로 평평한데 노말이 8° 이상 흔들리는 정점의 면적 비율 (울퉁불퉁·줄무늬 원인)'),
    ('UV 범위', 'UV0 최소~최대. 한 점에 몰리거나 한쪽으로 납작하면 텍스처가 깨지거나 늘어남'),
    ('주의', '자동 검사는 메쉬 데이터 기준 판정이고 화면 캡처 확인은 안 됨'),
]
for i, (a, b) in enumerate(guide, 1):
    x = ws3.cell(i, 1, a); y = ws3.cell(i, 2, b)
    if i == 1 or a == '자동 검사 기준':
        for c in (x, y): c.font = H; c.fill = HF
    else:
        x.font = Font(bold=True, size=10); y.font = Font(size=10)
    y.alignment = LFT
ws3.column_dimensions['A'].width = 20; ws3.column_dimensions['B'].width = 90
wb.save(DST); print('saved', len(rows), dict(st))

import sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

F = sys.argv[1]
wb = load_workbook(F)
if '오브젝트 변경 내역' in wb.sheetnames: del wb['오브젝트 변경 내역']
ws = wb.create_sheet('오브젝트 변경 내역', 1)

head = ['날짜', '컴포넌트', '변경 종류', '변경 내용', '상태 (메모 기준)', '현재 씬 확인', '관련 검사 결과']
rows = [
    ['1204', 'R_P_Body_02', '메쉬 교체', '스태틱 메쉬 교체 후 블루프린트에 적용', '완료', '교체된 메쉬 적용됨', '-'],
    ['1204', 'L_P_Body_02', '메쉬 교체', '스태틱 메쉬 교체 후 블루프린트에 적용', '완료', '교체된 메쉬 적용됨', '-'],
    ['1204', 'FL_HL_Glass_08, FL_HL_Glass_09', '삭제', '겹쳐 있는 메쉬 삭제 (261204_SP3i_WKNDR_V02로 최신화)', '완료', '삭제 확인 (씬에 없음)', '-'],
    ['1204', 'FR_HL_Glass_08, FR_HL_Glass_09', '삭제', '겹쳐 있는 메쉬 삭제 (261204_SP3i_WKNDR_V02로 최신화)', '완료', '삭제 확인 (씬에 없음)', '-'],
    ['1204', 'F_B_Body_10', '메쉬 교체', 'UV 문제로 메쉬 교체', '예정', '기존 메쉬 그대로', '노말 뒤집힘 0.57%, 평면 흔들림 0.66%'],
    ['1204', 'RL_CL_Glass_02', '메쉬 교체', 'UV 문제로 원본 메쉬 교체', '예정', '기존 메쉬 그대로', '-'],
    ['1204', 'RL_CL_Body_04, RR_CL_Body_04', '삭제', 'RL/RR_CL_Body_03과 겹쳐 있어 삭제', '예정', '아직 있음', 'RL/RR_CL_Body_03 노말 문제(높음)와 같은 위치'],
    ['1204', 'RL_CL_Body_05, 06 / RR_CL_Body_05, 06', '추가', 'RL/RR_CL_Body 그룹에 추가 (언리얼 씬 업데이트)', '예정', '05는 있음, 06은 없음', '-'],
    ['1204', 'RL/RR_CL_Body_05, 06 → 04, 05', '이름 변경', '04 삭제에 맞춰 번호를 04, 05로 당김', '예정', '아직 변경 전 (01~05 존재)', '-'],
    ['1204', 'F_B_Body_10', 'UV 수정', 'F_Bumper 그룹. UV 수정 필요', '예정', '-', '-'],
    ['1204', 'RL_CL_Glass_02', 'UV 수정', 'UV 수정 필요', '예정', '-', '-'],
    ['1204', 'RL_CL_Body_03, RR_CL_Body_03', '노말 수정', '노말 수정 필요', '예정', '-', '노말 검사 높음 (뒤집힘 4%, 평면 흔들림 21%)'],
    ['1204', 'T_R_Part_03, T_R_Part_04', '재질 제작', '카본 패턴 제작 필요', '예정', '-', '-'],
    ['1204', '(대상 미정)', 'LED 판', 'LED 판이 필요한 오브젝트 있음', '예정', '-', '-'],
    ['1204', '리어램프', '데이터 보강', '누락된 데이터 보강 필요', '예정', '-', '-'],
]

H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='2F3B4C')
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
st = {'완료': 'E2EFDA', '예정': 'FFE699'}
ws.append(head)
for r in rows: ws.append(r)
for row in ws.iter_rows():
    for c in row:
        c.border = B; c.alignment = Alignment(vertical='center', wrap_text=True)
for c in ws[1]: c.font = H; c.fill = HF; c.alignment = Alignment(horizontal='center', vertical='center')
for row in ws.iter_rows(min_row=2):
    row[4].fill = PatternFill('solid', fgColor=st[row[4].value]); row[4].alignment = Alignment(horizontal='center', vertical='center')
    row[0].alignment = Alignment(horizontal='center', vertical='center')
for i, w in enumerate([7, 32, 11, 44, 14, 24, 34], 1): ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
n = ws.max_row + 2
ws.cell(n, 1, '참고').font = Font(bold=True)
ws.cell(n, 2, '위쪽 9행은 오브젝트 변경(메쉬 교체·삭제·추가·이름 변경), 아래쪽 6행은 수정 작업(UV·노말·재질·LED 판·데이터 보강).')
ws.cell(n + 1, 2, '현재 씬 확인: 2026-12-07 열린 레벨(SP3i_STD)의 BP_SP3i_WKNDR_EXT 기준.')
ws.merge_cells(start_row=n, start_column=2, end_row=n, end_column=7)
ws.merge_cells(start_row=n + 1, start_column=2, end_row=n + 1, end_column=7)
wb.save(F); print('ok', wb.sheetnames)

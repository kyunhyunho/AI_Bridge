# SP3i WKNDR 언리얼 작업 데이터 (2026-12-08 기준)

사용자 PC에서 꺼낸 실제 데이터. 클라우드 세션은 PC에 접근할 수 없으니, 이 폴더를 저장소 `Unreal` 브랜치에 넣어 기준으로 쓴다.

## 폴더 구성
| 폴더 | 내용 | 원래 위치 |
|---|---|---|
| `logs/` | 날짜별 작업 로그 JSONL (2026-11-03 ~ 12-04) | `D:\Claude_Data\Log\` |
| `excel/검수 관리표.csv` | 검수 관리표 시트 (엑셀에 열린 화면 기준, 저장 안 한 W_Body_01 4행 포함) | 열린 엑셀 |
| `excel/자동검사 전체 153개.csv` | 자동 검사 전체 목록 | 같은 파일 |
| `excel/작성 기준.csv` | 시트 작성 규칙 | 같은 파일 |
| `excel/..._saved.xlsx` | 디스크에 저장된 xlsx 원본 (W_Body_01 4행 없음) | `D:\Hyunho_Work\2026_SP3I_Weekender\UE\` |
| `inspection/wk_ext_normal.json` | EXT 메쉬 노말·UV 검사 결과 | 스크래치 |
| `inspection/wk_wheel_normal.json` | 휠 44개 검사 결과 | 스크래치 |
| `inspection/wk_tg_result.json` | 테일게이트 44개 검사 + 겹침 결과 | 스크래치 |
| `inspection/sp3i_hier.json` | WKNDR_EXT 블루프린트 컴포넌트 계층 | 스크래치 |
| `inspection/sp3i_match2.json`, `sp3i_apply.json` | STD → WKNDR 머테리얼 매칭·적용 내역 | 스크래치 |
| `scripts/` | 엑셀 생성·현황 시트(`add_view.py`)·머테리얼 매칭 스크립트 | 스크래치 |

메쉬 원본 데이터(npz, 약 1.3GB)는 빼 두었다. 다시 필요하면 PC에서 언리얼 `exec_python`으로 새로 뽑는다.

## 로그 형식 (JSONL 한 줄 = 작업 1건)
`id, date, category, request, targets, method, issue[], fix, ...`
새 작업도 같은 키로 이어서 쓴다.

## 검수 관리표 열 (헤더 6행, 데이터 7행부터)
위치 / 컴포넌트 / 문제 유형 / 내용 / 조치 / 출처 / 심각도 / 상태 / 현재 씬 확인 / 비고
- 상태 값: 예정 / 확인 필요 / 완료
- 사용자 형식 예: `Wheel | FL_W_Body_01 | 노말 | 노말 깨짐 (원본 메쉬로 교체 후 언리얼 적용 필요). | 원본 교체 | | | 예정`
- 그룹 순서: Front·Top·Side·Rear … → Wheel → TailGate
- 4행 요약 숫자는 고정값이라 실제 건수와 안 맞음. 현황 시트(완료 항목 자동 아래로)는 사라졌고, `scripts/add_view.py <xlsx>`로 다시 넣을 수 있음.

## 규칙 요약
- 한국어로 대답 (다음 단계 상자 포함)
- 블루프린트·엑셀 저장은 사용자가 함. 컴파일까지만.
- 애매한 건 비워 두고 목록으로 물어봄
- 이름은 아웃라이너 언더바 표기
- 도어 BP는 테일게이트(`TG_*`)만 검수

# SP3i WKNDR 언리얼 작업 인수인계

> Unreal 브랜치용 작업 규칙 (2026-12-08 기준). 사용자: 견현호 (에셋팀).
> 마야 정리 규칙은 `maya` 브랜치의 CLAUDE.md를 본다.

## 사용자 규칙
- 대답은 한국어로 한다. 다음 단계 상자(요약·질문·버튼)도 한국어로 쓴다.
- 블루프린트와 엑셀 저장은 사용자가 직접 한다. 컴파일까지만 하고 저장하지 않는다.
- 애매한 건 바꾸지 말고 비워 둔 뒤 목록으로 보여 주고 물어본다.
- 이름은 아웃라이너 표기(언더바)로 쓴다. 예: `FL_HL_Glass_05`, `RR_W_Body_01`
- 사용자가 "Leave it"처럼 하지 말라고 한 건 다시 꺼내지 않는다.
- 엑셀에 "추가해"라고 하면 지금 켜 놓은 시트에 넣는다(Excel COM으로 실시간 입력). 파일에 직접 쓰지 않는다.
- 엑셀 행은 사용자가 쓴 형식을 그대로 따른다. 숫자·통계 열은 넣지 않는다.

## 프로젝트 경로
- 작업 폴더: `D:\Hyunho_Work\2026_SP3I_Weekender\UE\`
- 블루프린트 폴더: `/Game/SP3i/Geometry/01_BluePrint/`
  - `BP_SP3i_STD_EXT`: 기준(STD). SP3i_G071은 전부 지웠고, 숨김 3개는 다시 보이게 했다.
  - `BP_SP3i_WKNDR_EXT`: 작업 대상. FL→FR 헤드램프, RL→RR 콤비램프 머테리얼을 미러 복사했다.
  - `BP_SP3i_WKNDR_Door`: 문은 검수하지 않고 테일게이트(`TG_*`)만 본다.
  - Wheel BP: 휠 44개는 머테리얼이 없다(WorldGrid).
- 레벨에 STD_EXT 액터가 없고 Door·Wheel에 머테리얼이 없어서 WKNDR이 이상하게 보인다. 사용자가 그대로 두라고 했다.
- 로그: `D:\Claude_Data\Log\날짜.jsonl` (daily-work-log 스킬)

## 엑셀 검수 관리표
파일: `SP3i_WKNDR_EXT_검수관리표.xlsx`
- 시트: `검수 관리표`, `자동검사 전체 153개`, `작성 기준`
  - 현황 시트(자동 정렬 보기)는 사용자가 저장하면서 날아갔다. 다시 넣을지는 미정이다.
- 헤더는 6행, 데이터는 7행부터다. No 열은 사용자가 지웠다.
  - A 위치 / B 컴포넌트 / C 문제 유형 / D 내용 / E 조치 / F 출처 / G 심각도 / H 상태 / I 현재 씬 확인 / J 비고
- 그룹 순서: Front·Top·Side… → Wheel → TailGate
- 4행 요약 숫자(전체 21 등)는 고정값이라 지금 건수와 안 맞는다.
- 사용자 형식 예:
  `Wheel | FL_W_Body_01 | 노말 | 노말 깨짐 (원본 메쉬로 교체 후 언리얼 적용 필요). | 원본 교체 | (빈칸) | (빈칸) | 예정`
  - UV: `UV 수정 작업 필요 (UV 수정 후 언리얼 적용 필요)`
  - 상태 값: 예정 / 확인 필요 / 완료
  - 출처·심각도는 보통 비운다.
- 백업: `_backup_1207.xlsx`, `_backup_1207b.xlsx`

## Excel COM (PowerShell 5.1)
- 열린 엑셀에 쓰기: `[Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")`
- 행 넣기: `Range("43:46").EntireRow.Insert(-4121)` 다음 윗행을 `Copy()` → `PasteSpecial(-4122)`(서식만)
- 값은 `[string]`으로 바꿔서 `Value2`에 넣는다. 안 그러면 "Specified cast is not valid" 오류가 난다.
- 여러 행 배열은 ArrayList에 `@(...)`를 담는다. `@()` 안에서는 콤마가 `+`보다 먼저 묶여 행이 합쳐진다.
- `$xl.CutCopyMode = 0`은 오류가 나지만 결과에는 영향이 없다.
- openpyxl은 파일이 엑셀에 열려 있으면 PermissionError가 난다. 그래서 열린 시트는 COM으로 다룬다.

## 언리얼 MCP (unreal-ue57)
- 주로 `exec_python`을 쓴다. 에디터가 뒤에 있으면 `take_screenshot`은 실패한다.
- 블루프린트 컴포넌트:
  - 목록: `SubobjectDataSubsystem.k2_gather_subobject_data_for_blueprint`. 중복 핸들이 나오니 변수 이름으로 걸러낸다.
  - 부모 찾기: `SubobjectDataBlueprintFunctionLibrary.get_parent_handle` / `get_variable_name`
  - 삭제: `sds.delete_subobjects(root, handles, bp)` 후 `BlueprintEditorLibrary.compile_blueprint`
  - 템플릿 컴포넌트 이름에는 `_GEN_VARIABLE`이 붙는다.
- 컴포넌트 범위: `unreal.SystemLibrary.get_component_bounds` (`.bounds` 속성은 없다)
- 메쉬 데이터: `ProceduralMeshLibrary.get_section_from_static_mesh(mesh, 0, s)` → npz로 저장. numpy는 UE 파이썬에만 있다.

## 노말 검사 기준
- 면 노말 = −cross(b−a, c−a). 언리얼은 감는 방향이 반대라 부호를 뒤집는다.
- 뒤집힘: 버텍스 노말과 면 노말의 내적이 0보다 작다.
- 평평한 면 흔들림: 위치로 용접(0.01) → 인접 면이 4° 안쪽인 평평한 곳에서 노말이 8° 넘게 어긋난다.
- 겹침: 다른 메쉬와 같은 위치(0.1 반올림)에 있는 버텍스 비율
- UV는 bbox가 찌그러졌는지만 믿는다. 하이폴리는 퇴화 비율이 부정확하다.

## 검사 결과 요약
- EXT
  - 높음: `T_R_Part_06`, `RL/RR_CL_Body_03`, `F_Bonnet_03`
  - 중간: `FL/FR_HL_Glass_07`, `RL_CL_Glass_01`, `FL/FR_HL_Glass_04`(UV 찌그러짐)
- 휠
  - 타이어 FL·FR·RR: 옆면 뒤집힘 약 3.8%. RL_Tire는 정상
  - `*_W_Brake_01` 4개: 평평한 면 흔들림
  - `*_W_Body_01` 4개: 사용자가 수정 대상으로 지정. `FR_W_Body_01`은 삼각형이 2개 적다.
- 테일게이트
  - `TG_Emblem_01`(뒤집힘 7%), `TG_I_Part_02`(흔들림 23%), `TG_I_Part_03`
  - `TG_Emblem_02`는 `TG_O_Body_01`과 겹침
  - 44개 전부 머테리얼 없음

## 저장소 자료 (작업 시작 전에 먼저 본다)
- `Data/unreal/`: 사용자 PC에서 꺼낸 실제 데이터 (2026-12-08). 설명은 `Data/unreal/README.md`
  - `excel/검수 관리표.csv`: 열린 엑셀 화면 기준 (W_Body_01 4행 포함, 저장본 xlsx에는 없음)
  - `inspection/*.json`: EXT 153개, 휠 44개, 테일게이트 44개 검사 결과와 STD→WKNDR 머티리얼 매칭
  - `scripts/`: 엑셀 생성, 현황 시트 복구(`add_view.py`), 머티리얼 매칭
- `Data/manual/KGS_2026_업무매뉴얼.md`: 팀 업무 매뉴얼 36쪽 정리 (임포트 옵션, 재질 네이밍, 폴더 정리, 배포, 색상 코드)
- 확인할 점 (2026-12-08):
  - 블루프린트 경로가 이 문서에는 `/Game/SP3i/...`, 12-04 로그에는 `/Game/SP3i_WKNDR/Geometry/01_BluePrint/`로 적혀 있다. 언리얼에서 확인 전까지 단정하지 않는다.
  - `검수 관리표.csv`에 `FL/FR/RL/RR_W_Body_01`이 두 번(현재 씬 확인 빈칸 / "마야 씬만 최신화") 들어 있고, `FR_HL_Body_06`도 두 번 있다. 하나는 `FL_HL_Body_06`의 오타일 수 있다. 사용자에게 묻는다.

## 기록 (이 저장소)
- 로그: `Log/YYYY/MM/YYYY-MM-DD.jsonl` (한 줄에 작업 하나). 키는 기존 로그 형식 `id, date, category, request, targets, method, issue[], fix, result, lesson`을 따른다.
- 데이터: `Data/` (검사 결과 json 등)
- 이 브랜치(`Unreal`)에 커밋·푸시한다.

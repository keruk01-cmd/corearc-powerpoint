# 0.4.13 설치·검증 완료

- A3 픽셀 비율·반복 크롭 교체, 원본 파일명 동시 변경, 선택 그림만 교체, 교체 전 포함 데이터 검증, 깨진 그림 XML 크롭 복구를 구현했습니다.
- 이름 변경은 우클릭/F2로 통일하고 더보기의 중복 이름 변경 메뉴는 제거했습니다. 별도 옵션은 없습니다.
- 목록 새로고침은 보호 태그·그림 데이터 변경 없이 조회만 수행합니다. 원본 반영은 별도 메뉴입니다.
- 블록 생성 시 초기화 누락, 복사본 렌더링 차이의 충돌 오탐, 목록 지연을 수정했습니다. 세션에서 관찰한 현재 상태를 기준으로 변경 감지하며 상충하는 편집은 보류합니다.
- 실제 사용자 진단 사본의 깨진 그림 1개를 약 5초에 교체했습니다. 선택한 파일의 포함 해시 일치, 나머지 모든 그림은 Office 자체 저장 대조본과 일치, 진단 입력 파일 불변, 92개 슬라이드 재열기 PASS.
- BlockCheck: qa/collaboration-20261203-182642. UserImageReplacementCheck: 183047. ImageEditingCheck: 183116. CollaborationSafetyCheck: 183132. LiveCheck: 183213. 모두 PASS.
- 최초 그림 내부 연결 소실 원인은 아직 미확정입니다. 교체 전 무결성 검사는 방어책이며 원인 확정을 의미하지 않습니다.
- 공유 드라이브 사용자 원본은 수정하지 않았습니다. 기존 5개 복구 후보는 qa/user-deck-20261203/recovered-images에 있으며, 현재 58번은 크롭·배치가 변경되어 별도 검토가 필요합니다.

설치 DLL 0.4.13.0 / 375808 bytes. scripts/check-installed.ps1 신규 PowerPoint 자동 연결 PASS. 배포 ZIP SHA256: 9465364B7247C1E0EA038B1CCE048A8A01833E0E3453F753C3F02037A61175F3.

문서 정리 후 ZIP 재생성: qa/release-20261203-184435 스테이징·압축 해제본 검증 PASS. 소스·검사·사용 안내·설치 스크립트 44개가 작업본과 SHA256 일치.

## 0.4.13 재실행

Office 검사는 PowerPoint를 종료한 뒤 순차 실행합니다. 테스트 래퍼는 추가 기능 시작 설정을 잠시 해제하고 finally에서 복원합니다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Install.ps1 -VerifyOnly
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName ImageEditingCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName CollaborationSafetyCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName BlockCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName LiveCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-installed.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/package-release.ps1 -Version 0.4.13
```

`UserImageReplacementCheck`는 Git에 포함되지 않은 로컬 진단 사본·복구 이미지가 있어야 실행할 수 있습니다. 일반 빌드의 필수 검사가 아닙니다. `CollaborationCheck`는 0.4.11 당시 취약 동작을 조사한 역사적 검사로 현재 통과 기준이 아닙니다. 현재 보호 검사는 `CollaborationSafetyCheck`입니다.

이하 기록은 각 버전 당시 상태이며 구형 재실행 명령보다 위 명령을 우선합니다.

# 0.4.12 협업 편집 보존 검증

2026-12-03. 회수한 PPT의 현재 내용을 우선 보존하도록 수정했습니다. 설치 DLL 0.4.12.0 (358912 bytes), 신규 PowerPoint 자동 연결 PASS.

- CollaborationSafetyCheck: `qa/collaboration-20261203-164004` 전체 PASS. 같은 PowerPoint 세션에서 닫았다 다시 연 파일의 이동 위치 유지 잠금, 세션 내 잠금 방지, 기존 링크가 남은 저장/미저장/그룹 이미지의 자동·수동 갱신 차단, 저장 이벤트 단독 보호, 동일 이미지 교체 제외, 폴더 복구 차단을 확인했습니다.
- 정상 원본 갱신과 명시적 경로 재연결은 동작합니다. 절대경로를 저장 시 임의로 바꾸지 않습니다.
- 필터 원본을 PPT 내부 CustomXMLPart에 저장하고 해시를 검증합니다. PPT만 다른 폴더로 전달 → 추가 기능 없는 PowerPoint 저장·재열기 → 필터 원본 복원 PASS. 필터 그림 자체가 변경되거나 보관 원본이 손상된 경우 현재 이미지를 유지하는 것도 PASS.
- 기존 외부 필터 원본이 남아 있으면 이미지 추출 옵션을 꺼도 저장 시 PPT 내부 보관으로 이관합니다. 이미 없어진 원본은 복구하지 못합니다.
- LiveCheck: `qa/collaboration-20261203-165225` 전체 PASS. 기존 이미지 비율·크롭, 필터 렌더링·재열기·원본 복원, 사용자 경로 유지, 정상 갱신, 동일 이미지 교체와 단일 Undo, 명시적 폴더 복구를 확인했습니다.
- PackageCheck/FeatureCheck PASS. ArtworkCheck는 `BYX_PowerPoint_Tools/qa/artwork-20261203-163828`에서 PASS. 이후 LiveCheck가 비동기 심볼 로딩 중 패널 종료 오류를 발견해, 사라진 패널에 콜백을 보내지 않도록 수정하고 전체 LiveCheck 통과를 확인했습니다.
- 초기 반복 검사에는 Office COM 오류 및 테스트용 손상 XML 작성 방식 오류가 있었습니다. 최종 위 PASS 경로와 구분합니다. 실행 중 추가 기능을 강제 해제하지 않고, 별도 검사 시작 전 자동 로드를 일시 해제한 뒤 원래 설정을 복원하는 래퍼를 사용했습니다.
- BlockCheck: qa/collaboration-20261203-165457 전체 PASS. 문서 인식 후 명시적으로 자동 반영을 켰을 때의 동기화, 충돌 보류, 표/차트 편집 가능성 및 저장·재열기 확인.
- 0.4.12 배포 ZIP은 스테이징·압축 해제본 PackageCheck/FeatureCheck를 통과했습니다. 이후 블록 검사 opt-in 순서 변경을 ZIP에도 반영하고 소스·검사 42개 파일의 SHA256이 작업본과 일치함을 확인했습니다. ZIP SHA256: 1620B31E539848A49BE2E6F8A52E88BCF201D8993F1AE56516EB012CBA58B829.
- 범위: Windows PowerPoint 16.0 표준 PPTX. 타 편집기의 형식 변환·메타데이터 삭제·실시간 클라우드 동시 편집 전체에 대한 보증은 아닙니다. 실제 대용량 사용자 문서 성능은 별도입니다.

2026-12-03 후속 설치: 사용자가 PowerPoint 종료를 알린 뒤 Install.ps1 실행 완료. scripts/check-installed.ps1에서 DLL 0.4.11.0 (346112 bytes) 및 신규 PowerPoint 자동 연결 PASS. 검사용 빈 문서와 프로세스 종료 완료. 아래 미검증 범위는 그대로 남아 있습니다.

# 0.4.11 검증 기록

2026-12-03. 설치본은 변경하지 않았고 사용자 PowerPoint 문서도 수정하지 않았습니다.

- `Install.ps1 -VerifyOnly`: 컴파일, PackageCheck, FeatureCheck 통과. 새 태그의 메타데이터 우선순위·빈 태그 저장·중복 제거 결과 보존 확인.
- `scripts/check-artwork.ps1`: ArtworkCheck 통과. 공유 관리 탭과 기존 리본 경로, 비동기 심볼 로딩, 심볼 우클릭 메뉴, 경로 팝업 필드·AutoClose 설정·Esc 이벤트 확인.
- UI 산출물: `BYX_PowerPoint_Tools/qa/artwork-20261203-102425`. 목록 로딩 743ms. 최초 실행 디스크 캐시를 통제한 전후 성능 비교는 아닙니다.
- 이미지 경로 변경은 파일 존재·디코딩을 먼저 검사하고 선택 그림의 원본 태그만 변경합니다. 필터 그림은 복원용 원본 태그를 변경합니다. 실제 Office에서의 경로 변경·단일 Undo, 실제 마우스 바깥 클릭·클립보드 복사 수동 확인은 남아 있습니다.
- 기존 이미지 X 표시 제보는 문제 문서 재현 전이므로 해결로 기록하지 않습니다.

# 0.4.10 검증 기록

실행일: 2026-12-02. 사용자 문서를 종료한 뒤 별도 QA 문서에서 검사했습니다. 아래 경로는 로컬 산출물이며 Git에는 검사 코드와 배포 ZIP을 보관합니다.

| 검사 | 결과와 범위 | 로컬 산출물 |
| --- | --- | --- |
| GeometryCheck | 18개 일반/그룹 그림의 비율·크롭·반전 및 렌더 비교 통과 | `qa/geometry-20261202-180222` |
| LiveCheck | 이미지·필터·심볼·목록 갱신·미등록 중복 이미지·Undo 통과 | `BYX_PowerPoint_Tools/qa/20261202-181001` |
| ArtworkCheck | UI 구성·다중 선택·Ctrl+A·COM 콜백 통과 | `BYX_PowerPoint_Tools/qa/artwork-20261202-181052` |
| BlockCheck | 표·차트 그룹/해제, 셀 편집, 블록 동기화, 클립보드 보존, 재열기 통과 | `BYX_PowerPoint_Tools/qa/blocks-20261202-181746` |
| InProcessCheck | 일반/그룹/미등록/저장된 미등록 그림의 단일 Undo, 선택 갱신 범위, 미저장 문서 그룹 단축키 처리 통과 | `qa/inprocess-20261202-181833` |
| 설치 검사 | DLL 0.4.10.0, 339456 bytes, PowerPoint 신규 실행 시 COM 추가 기능 자동 연결 확인 | `scripts/check-installed-0410.ps1` |
| 배포 검사 | 스테이징·압축해제본 패키지/기능 검사, C# 소스 SHA256 일치 | `qa/release-20261202-181816` |

잠금 회귀는 0.4.9의 `qa/lock-20261202-153643`에서 빠른 드래그/크기 복원과 혼합 선택을 검증했습니다. 0.4.10 전체 LiveCheck에서도 잠금·해제·목록 반영을 확인했습니다.

## 이번 검사에서 보강한 내용

- 동일 이름 개체를 이름으로 참조하면 임시 복사 범위가 중복될 수 있어 컬렉션 순번으로 변경했습니다.
- 복사 결과의 개수뿐 아니라 유형·태그·그룹 구조도 확인합니다. 불일치 복사본만 삭제한 뒤 재시도하며, 기존 개체는 검증 전 삭제하지 않습니다.
- 테스트에서는 비동기 Undo 완료 후 검사하도록 500ms 메시지 처리를 추가했습니다. 클립보드 읽기는 최대 1.5초 기다린 뒤 원래 문자열과 비교합니다. 복원 조건을 완화하지 않았습니다.

## 재실행

PowerPoint 검사는 사용자 문서를 모두 저장·종료한 뒤 순차 실행합니다. 여러 Office 검사 프로세스를 동시에 실행하지 않습니다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-geometry.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Run-LiveChecks.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Run-BlockChecks.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-inprocess.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-artwork.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Install.ps1 -VerifyOnly
```

설치 후 자동 연결은 `scripts/check-installed-0410.ps1`, 배포 ZIP은 `scripts/package-release.ps1 -Version 0.4.10`으로 확인/생성합니다. 설치 확인 스크립트는 사용자가 PowerPoint를 이미 실행 중이면 중단합니다.

## 한계

- 단축키 검사는 실제 Office UI 스레드에서 핸들러로 전달한 검사이며 물리 키 입력 자동화는 아닙니다.
- 소규모 동일 이미지 2개 교체 측정 예: 일반 401ms, 그룹 1298ms, 미등록 596ms. 시작 상태에 따라 차이가 있으며 대용량 PPT의 개선 배율을 의미하지 않습니다.
- 일부 이미지 X 표시 제보는 별도 문제 문서의 재현·진단이 필요합니다.
- 이번 MD 정리 시 실행 코드는 변경하지 않았습니다. ZIP의 사용 안내만 최신 문서로 반영했습니다.

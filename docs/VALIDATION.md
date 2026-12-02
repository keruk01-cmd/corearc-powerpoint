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

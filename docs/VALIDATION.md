# 검증 기록

## 0.4.19 (2026-12-04)

### 추가 검증과 현재 한계

- 재개 검증 `qa/installed-blocks-20261204-200713/result.txt`: 실제 설치된 추가 기능을 자동 로드하고 PowerPoint 창을 활성화한 상태에서 두 번 연속 텍스트 편집 및 굵기 전파 PASS. READY 안내 후 Computer Use의 실제 Ctrl+Z/Y 키 입력으로 동일 슬라이드 원본·연결 복사본 두 개의 굵기 Undo/Redo PASS. 검사가 COM으로 두 개체의 Font.Bold를 읽어 검증했고 종료 코드 0, `installed-blocks.pptx` 저장 후 테스트 PowerPoint 종료. 이 결과는 다른 슬라이드와 별도 후속 편집 조합의 실제 입력 검증을 포함하지 않음.
- 같은 날 기본 Native 검사 재실행은 연속 텍스트 전파와 굵기 전파 PASS 후 `Installed Undo failed: -1,0` 실패. 원본 굵기가 남고 복사본만 복원됨. 실제 리본 클릭 결과와 구분함.
- 테스트 사본 `qa/manual-input-20261204/manual-input.pptx`: 실제 Ctrl+3(양식), Ctrl+4(블록), Ctrl+1(이미지) 전환 PASS. 이미지 목록 클릭·Shift+Down으로 두 행 선택 후 이미지 교체 버튼을 클릭해 두 행 매칭 창 표시 확인. 탐색기 전환 중 도구 세션 오류가 발생했고, 재조회 시 PowerPoint와 매칭 창은 유지되었으나 탐색기 캡처는 다른 앱 화면을 반환함. 실제 파일 드롭·교체는 미검증이며 매칭 창은 열린 상태로 남김.
- 새 빈 프레젠테이션에서 실제 Ctrl+2 입력으로 심볼 탭 표시 PASS. 당시 화면 도구 오류로 중단했던 Ctrl+3/4와 Ctrl+Z/Y는 위 후속 검사에서 확인함. 탐색기 마우스 드롭은 여전히 미검증.
- 저장소 검사 스크립트에 `-UndoInput Keyboard`, 실행 로그와 실패 사본 저장을 추가함. Keyboard 실행 성공 후 추가한 실패 사본 저장 경로는 문법 검사만 완료했으며 실패 상황에서의 저장은 아직 실행 검증하지 않음. 제품 DLL과 배포 ZIP은 변경하지 않음.

### 배포 시점 검증

- 설치 DLL 0.4.19.0 / 456,704 bytes. 설치본 자동 로드, 두 장 매칭 교체, 프레임·미선택 유지, 잠금 토글·썸네일 자물쇠, 그림 선택, 종횡비, 심볼 페이지, 탭 재배치 PASS: `qa/installed-workflow-20261204-160804`.
- 외부 파일 DragEnter/DragOver/Drop와 내부 문자열 행 드롭, 파일명 표시 PASS: `qa/batch-images-20261204-155049`. 실제 Explorer 마우스 드롭 테스트는 수행하지 않음.
- 원본·동일/다른 슬라이드 복사본 세 개의 복합 Undo/Redo와 별도 후속 편집 보존 PASS: `qa/inprocess-20261204-154916`. Ctrl+Z/Y의 HandleShortcut 라우팅을 통한 동일 검사 PASS: `qa/inprocess-20261204-160936` (`scripts/BlockUndoRoutingCheck.cs`). 실제 키 입력과 라우팅 검사를 구분함.
- 블록 메뉴 상태, 혼합 선택 해제, 중첩 거부, 2개 개체를 2개 슬라이드로 복사, 위치·편집 가능한 그룹·블록 연결 유지 및 한 번의 native Undo PASS: `qa/inprocess-20261204-154829`.
- 기존 블록 자동 반영·충돌 보호·클립보드·표/차트·저장/재열기 전체 회귀 PASS: `qa/collaboration-20261204-155122`.
- 설치본 foreground 기반 자동 반영 검사는 첫 편집 전파만 성공하고 연속 전파 검사는 완료하지 못함: `qa/installed-blocks-20261204-160344`. 화면 도구 Raise는 failed to activate captured window를 반환했고, 좌표 클릭 후 첫 반영만 확인됨. 코드 내부 및 단축키 라우팅 검사와 구분함.
- CommandBars.ExecuteMso(Undo/Redo)만 직접 호출한 routing 시험은 원본까지 묶어 복원하지 못했음. 이 API 시험 결과를 실제 키 입력/리본 클릭 PASS로 주장하지 않음. 단축키 HandleShortcut 경로에서는 전체 복원 PASS.
- ZIP 92,163,771 bytes; SHA256 `374CB247D2968E0D3AAED0B5B013F96A8706D7692DBE831C00C6DC10A7999CED`. 스테이징·압축 해제 FeatureCheck PASS: `qa/release-20261204-154956`. 이후 검사 코드의 비동기 썸네일 대기만 ZIP에 갱신했으며, 최종 ZIP 56개 소스/검사/설치 안내와 작업본 SHA256 일치 PASS. 제품 DLL 소스 변경 없음.

## 0.4.18 (2026-12-04)

- 실제 설치 DLL 0.4.18.0 / 431,616 bytes 자동 로드 PASS.
- 설치본 버튼 경로: 두 이미지 선택 → 매칭 창 → 확인 → 다른 슬라이드 두 그림 교체, 미선택 그림/프레임 유지 PASS.
- 하나의 잠금 토글, 다중 잠금/해제, 썸네일 자물쇠 이미지 키와 렌더링 PASS. ItemActivate 이벤트 경로로 다른 슬라이드의 집중된 그림 선택 PASS (실제 마우스 더블클릭 입력과 구분).
- 파일 추가 자동 순서 매칭·추가 시 수동 배정 유지·명시적 이름 재매칭·정순/역순·매칭 이동 시 PPT 대상 유지·열린 드롭다운 파일명 표시 PASS.
- 원형 로딩: 메인 UI를 1.4초 막아도 8프레임 진행, 중첩 비동기 범위 종료까지 유지 PASS.
- 크롭·비율·회전·그룹 교체 18개 회귀 PASS. 새 이미지 포함 데이터 검증 유지.
- 교체 성능 비교: 설치본 동일 엔진에서 40슬라이드/320개 그림(1200×800 PNG), 전체 목록 갱신 2,634/1,566ms, 변경 슬라이드 갱신 579/495ms. 썸네일 렌더링은 이 비교에 미포함. 사용자 실제 문서의 10초 지연은 재현하지 않았으며 다운로드 표시의 발생 지점도 확정하지 않음.
- ZIP 92,156,074 bytes; SHA256 `C0DF817974E4D8D8450D87FD5E0A8CFE50BF1557623320E664433A201EC8F493`. 스테이징·압축 해제 검사와 소스/검사/안내 54개 파일 해시 일치 PASS.
- 근거: `qa/installed-workflow-20261204-130355`, `qa/image-performance-20261204-140839`, `qa/batch-images-20261204-125645`, `qa/loading-20261204-125657`, `qa/geometry-20261204-130000`, `qa/release-20261204-125829`.

## 0.4.17 (2026-12-04)

- DLL 0.4.17.0 / 418,304 bytes 설치 및 자동 로드 PASS.
- `qa/installed-workflow-20261204-111820`: 실제 설치 DLL을 로드한 패널에서 두 이미지 선택 → 교체 버튼 → 두 행 매칭 → 확인 → 두 슬라이드 교체 PASS. 미선택 유지, 프레임 유지, 목록 다중 잠금/해제, 삽입 종횡비 잠금과 비례 리사이즈, 60개 심볼 페이지·검색 필드 검사 PASS. PowerPoint 테스트 문서만 사용했고 종료 완료.
- 같은 검사에서 설치 DLL의 탭 DragEnter/DragDrop 핸들러, 저장 순서, 새 패널 복원, 바뀐 순서의 숫자 이동 PASS. 원래 사용자 탭 설정 복원 완료.
- 실제 PowerPoint UI에서 Ctrl+1 입력 후 이미지 패널 표시 확인. Ctrl+2~4 및 물리 마우스 드래그는 화면 도구 포커스/좌표 오류로 미완료. 이벤트 단위 검사와 실제 입력 검사를 구분함.
- `qa/batch-images-20261204-105704`: 이름 매칭·모호 후보·숫자 순서·미매칭 제외 검사 9개와 PowerPoint 슬라이드 간 연속 교체·원본 링크·프레임 검사 PASS. 일괄 교체 중 선택 실패와 개체 별칭 초기화 문제를 수정함.
- `BYX_PowerPoint_Tools/qa/artwork-20261204-110037`: 통합 탭·이전/다음 페이지·스타일 전환·전체 검색·리본 콜백 등 PASS. 전체 자산 9,104개 유지. 목록 로딩 비캐시 19,467ms, 캐시 2,290ms. 설치된 라이브러리의 캐시 읽기 1,521ms. 측정 환경에 종속적인 수치임.
- `qa/release-20261204-110712`: 스테이징 및 압축 해제본 PackageCheck/FeatureCheck PASS. 캐시 해시 보존과 사용자 태그 변경/빈 태그 무효화 PASS. 작업본과 압축 해제본의 소스·검사·설치 안내 54개 파일 해시 일치.
- ZIP `COREARC_PowerPoint_Tools_v0.4.17.zip`: 92,150,168 bytes, SHA256 `44E6D4FD33F80D8D83E040D622E791025A0A4F4C4E5F9D868982BC5B678163F6`.

## 0.4.16 (2026-12-04)

DLL **0.4.16.0 / 397312 bytes** 설치와 신규 PowerPoint 자동 연결 PASS. 실제 설치 라이브러리 Tabler 5,528개·Lucide 2,182개 확인. 중복 제거 후 표시 항목은 각각 5,510개·2,174개입니다.

- `qa/installed-blocks-20261204-022826`: 테스트 추가 기능 없이 실제 설치된 AddIn만 실행. 선택 없는 블록 내부 텍스트를 두 번 연속 수정하고 복사본 자동 반영 확인. 테스트 문서 저장 후 PowerPoint 종료.
- `qa/block-timer-20261204-021815`: 실제 AddIn.OnConnection·WinForms 타이머·COM 이벤트를 사용. 자동 동기화 함수를 직접 호출하지 않음. 내부 편집·선택 해제·다른 슬라이드 native Copy/Paste 후 모든 복사본 반영 PASS. 실제 PowerPoint가 활성화된 상태로 검사했으며 foreground 조건을 우회하지 않음.
- `qa/collaboration-20261204-021644`: BlockCheck 전체 PASS. 선택 추적 누락, 자동 반영, 독립 충돌 보존, 복사본 위치·크기, 다른 슬라이드·표·차트·저장 후 재열기 검사.
- `qa/collaboration-20261204-021735`: BlockTransformCheck 전체 PASS. 4개 중 하나 이동 시 나머지 개체 기준점 유지, 비균일 배율·37도 회전, 변형된 복사본에서 역방향 편집, 재열기·독립 편집 보존.
- `BYX_PowerPoint_Tools/qa/artwork-20261204-020856`: ArtworkCheck PASS. 중복 제거 후 각 팩 기존 10배 이상, 기본 이미지 탭·팩 전환·미리보기·기존 기능 확인.
- PackageCheck/FeatureCheck PASS: 전체 자산 9,104개, 한글 검색·라이선스·기존 사용자 태그 보존. 스테이징 소스·검사·README·manifest 54개 해시 일치.
- ZIP `COREARC_PowerPoint_Tools_v0.4.16.zip`, 91,185,336 bytes. `qa/release-20261204-021926` 스테이징 및 압축 해제본 검사 모두 PASS.

## 최신 검사 재실행

PowerPoint 검사는 사용자 문서를 저장·종료한 뒤 아래 순서로 하나씩 실행합니다. 타이머 및 설치본 블록 검사에서 `READY`가 표시되면 생성된 테스트 PowerPoint 창을 활성화하고 결과가 나올 때까지 유지합니다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-block-timer.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName BlockCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-collaboration.ps1 -CheckName BlockTransformCheck
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-artwork.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Install.ps1 -VerifyOnly
```

설치된 0.4.16은 `scripts/check-installed.ps1`과 `scripts/check-installed-blocks.ps1`로 확인합니다. 배포 생성은 `scripts/package-release.ps1 -Version 0.4.16`을 사용하며 스테이징과 압축 해제본을 검사합니다. 아래 구버전 명령은 당시 기록입니다.

ZIP SHA256: `6DEF2E3D1300236D1E3310F6C1A43F30C4213155D84F3EBCB8B8EF9BA11D5865`.

## 0.4.15

아래는 이전 버전의 검증 이력입니다. 현재 완료 상태와 재실행 명령은 문서 상단의 0.4.16 및 최신 재실행 안내를 따릅니다.

2026-12-04. DLL **0.4.15.0 / 395776 bytes** 설치 및 새 PowerPoint에서 자동 연결 PASS. 설치 라이브러리에 신규 아이콘 메타데이터 292개 확인.

배포 ZIP `COREARC_PowerPoint_Tools_v0.4.15.zip` / 12706836 bytes. `qa/release-20261204-014819` 스테이징과 압축 해제본 PackageCheck/FeatureCheck PASS. 소스·검사·README·자산 manifest 47개 파일의 SHA256이 작업본과 일치합니다.

- ArtworkCheck: `BYX_PowerPoint_Tools/qa/artwork-20261204-014326` PASS. 첫 세션 기본 화면, 다른 탭에서 복귀, 활성 이미지·잠금 제목 재클릭은 이미지 관리로 이동. 명시적인 잠금 리본 진입 보존. Tabler/Lucide/Material 선택, 팩별 카테고리, 흰 아이콘 대비 및 미리보기 렌더 확인.
- LiveCheck: `qa/collaboration-20261204-014435` PASS. Tabler·Lucide 아이콘 실제 삽입, 위치 지정, 재색상 시 원본 보존, 포함 데이터 해시와 저장 결과, 라이브러리 기본 팩·한글 검색 및 기존 이미지·필터·잠금 회귀.
- PackageCheck/FeatureCheck PASS. 기존 1394개 및 신규 292개로 총 1686개, Tabler 147개·Lucide 145개, 팩별 한글 검색, 전체 라이선스 포함 확인.
- `scripts/build-line-icons.cjs`는 로컬의 고정 버전 @tabler/icons 3.55.0, lucide-static 1.85.0에서 생성합니다. 원본 SVG와 Tabler MIT, Lucide ISC/Feather MIT 전체 고지를 보관합니다. PNG는 512px, 1.5px stroke 기준 파생본입니다.
- 사용자가 추가·삭제·수정한 기존 라이브러리를 덮어쓰지 않는 기존 설치 정책을 유지합니다. 신규 팩별 디렉터리를 추가합니다. 중복 이미지 제거로 화면에 표시되는 항목 수는 파일 수보다 적을 수 있습니다.

# 0.4.14 블록·탭 검증

2026-12-04. 사용자 PowerPoint 종료 확인 후 별도 테스트 문서로 검사했습니다.

설치 완료: DLL **0.4.14.0 / 394240 bytes**. `scripts/check-installed.ps1`에서 새 PowerPoint 자동 연결 PASS. 설치 전 PackageCheck/FeatureCheck PASS. 사용자 작업 문서는 수정하지 않았습니다.

배포 완료: `COREARC_PowerPoint_Tools_v0.4.14.zip` / 9831323 bytes. `qa/release-20261204-005510` 스테이징 및 압축 해제본 PackageCheck/FeatureCheck PASS. 압축 해제본의 소스·검사·패키지 README 해시가 작업본과 일치합니다.

- BlockTransformCheck: `qa/collaboration-20261204-004900` PASS. 4개 개체 중 하나를 이동할 때 나머지 개체 좌표 보존, 기존 외곽에 재축소하지 않는 동작, 가로 0.65/세로 1.4 배율 및 37도 회전 복사본, 회전 복사본에서 역방향 편집, 기존 버전 블록, 저장·재열기, 독립 수정 충돌과 충돌 복사본을 이동한 후에도 편집 보호.
- BlockCheck: `qa/collaboration-20261204-005017` PASS. 초기 수동 반영 없는 자동 반영, 복사·충돌·명시적 해결·클립보드 보존, 그룹·표·차트 편집 및 재열기.
- ArtworkCheck: `BYX_PowerPoint_Tools/qa/artwork-20261204-004958` PASS. 이미지/잠금 리본 진입과 블록 패널, 이미지 관리가 왼쪽인 렌더 결과 확인.
- BlockPlacementMathCheck: `qa/collaboration-20261204-001603`에서 기준점·비균일 배율·회전·반전 계산 PASS. 실제 Office 반전·모든 중첩 그룹 구조의 전수 검증은 아닙니다.
- 초기 검사 실패: Office가 그룹 자식의 중심·각도를 슬라이드 좌표로 반환하는 점을 반영해 수정했고, 단독 표의 회전 제한과 텍스트 재배치 시 최소 행 높이 증가를 처리했습니다. 단독 표는 좌상단을 유지하고 필요한 높이 증가를 허용합니다.
- 59번 도면 교체 문제는 미해결이며 이번 블록 변경으로 해결됐다고 판정하지 않습니다.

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

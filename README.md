# COREARC PowerPoint Tools

Windows PowerPoint 2019용 C# COM 추가 기능입니다. 현재 버전은 **0.4.2**이며 잠금, 이미지 관리·필터, 심볼 라이브러리, PPT 양식 보관을 제공합니다.

- [설치 및 사용 안내](BYX_PowerPoint_Tools/README.md)
- [현재 상태·남은 작업·진행 이력](NEXT_TASKS.md)
- [0.4.2 설치 패키지](COREARC_PowerPoint_Tools_v0.4.2.zip)

## 설치

ZIP 전체를 새 폴더에 풀고, PowerPoint를 종료한 뒤 `Install.cmd`를 실행합니다. 소스 폴더의 `BYX_PowerPoint_Tools/Install.cmd`로도 설치할 수 있습니다. 기존 사용자 라이브러리는 보존합니다.

## 0.4.2 주요 변경

- 용도별 카테고리, 심볼 그리드, 교통·건축 프로그램 54종 확장, 흰색 미리보기 및 중복 표시 개선.
- 편집 가능한 배지·표지와 RGB/HEX 색상 지정, 필터 설정 저장·재열기 복원.
- 상대경로 원본 변경 알림, 이미지 교체 버튼 통합, 이미지 목록 드롭 시 파일명 유지.
- 구형 잠금 오류 처리, 빠른 잠금과 완전 잠금 제공. 완전 잠금은 문서 재열기가 필요합니다.

사용자 문서의 필터 미적용 보고와 설치된 작업창의 깜빡임은 추가 확인이 남아 있습니다. 샘플 문서의 정상 검사 결과를 해당 보고의 해결로 간주하지 않습니다.

## 개발 및 검증

PowerShell에서 저장소 루트를 기준으로 실행합니다. .NET Framework 컴파일러와 실제 검사에 사용할 PowerPoint가 필요합니다.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Install.ps1 -VerifyOnly
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/check-artwork.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/checks/LibraryPackCheck.ps1
# 아래 두 검사는 사용자 PowerPoint 세션을 먼저 종료해야 합니다.
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Run-LiveChecks.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File BYX_PowerPoint_Tools/Run-LockChecks.ps1
```

자산 재생성 시 `npm ci --prefix .dev-assets` 후 순서대로 실행합니다. 설치에는 Node.js가 필요하지 않습니다.

```powershell
node scripts/build-assets.cjs
node scripts/build-modern-assets.cjs
node scripts/build-program-assets.cjs
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/package-release.ps1 -Version 0.4.2
```

기본 팩과 이전 팩은 재생성 및 업데이트 시 사용자 파일 보존에 사용합니다. 아이콘 출처와 라이선스는 각 자산 폴더의 `.licenses`에 있습니다. QA 결과·의존성 설치 폴더·압축 해제 사본은 Git에 포함하지 않습니다. 현재 ZIP은 검증한 배포 시점의 문서를 포함하며 이후 정리된 저장소 MD와 문구가 다를 수 있습니다.

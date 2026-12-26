# 업무 작업 공간

회사 업무 PC에서 쓰는 PowerShell 스크립트, GUI 앱, 운영 문서 모음입니다.

## 구성

- **[scripts/](scripts/)** — 복사 한 번으로 끝나는 단독 PowerShell 스크립트. 새로 만들 때는 [scripts/README.md](scripts/README.md)
  - [office/New-OfficeTestFile.ps1](scripts/office/New-OfficeTestFile.ps1) — Office를 띄우지 않고 .NET만으로 xlsx, docx, pptx 시험 파일 생성 (Office 2016 열기, DRM 적용 확인용)
  - [office/Test-WordSave.ps1](scripts/office/Test-WordSave.ps1) — Word로 시험 문서를 저장하고 다시 열어 확인 (Word COM, DRM 확인용)
  - [network/Watch-MultiPing.ps1](scripts/network/Watch-MultiPing.ps1) — 여러 서버에 ping(또는 TCP 포트)을 하나씩 천천히(1초에 최대 4번) 계속 보내 응답과 끊김을 한 화면에 보고(넘기기, 정렬, 찾기), 바뀐 시각, 요약, 5분 통계를 CSV로 남김. 목록은 IP 열만 있으면 되는 txt, csv (점검, 재부팅 확인용)
  - 바로 쓰는 예제 (WorkTool 업무 탭에서 폼으로 실행, zip에도 들어 있음)
    - 사무: [files/Rename-FileBatch.ps1](scripts/files/Rename-FileBatch.ps1) 이름 한꺼번에 바꾸기 / [files/Find-OldLargeFile.ps1](scripts/files/Find-OldLargeFile.ps1) 큰, 오래된 파일 / [files/Find-DuplicateFile.ps1](scripts/files/Find-DuplicateFile.ps1) 중복 파일 / [files/Compare-Folder.ps1](scripts/files/Compare-Folder.ps1) 두 폴더 비교
    - IT 운영: [network/Test-TcpPort.ps1](scripts/network/Test-TcpPort.ps1) TCP 포트 확인 / [network/Get-CertificateExpiry.ps1](scripts/network/Get-CertificateExpiry.ps1) 인증서 만료일 / [system/Get-DiskSpace.ps1](scripts/system/Get-DiskSpace.ps1) 디스크, 공유 폴더 용량 / [system/Get-EventLogError.ps1](scripts/system/Get-EventLogError.ps1) 이벤트 로그 오류, 경고
    - IT 개발: [text/Find-LogPattern.ps1](scripts/text/Find-LogPattern.ps1) 로그에서 패턴 찾기, 세기 / [network/Get-PortProcess.ps1](scripts/network/Get-PortProcess.ps1) 포트를 쓰는 프로그램
- **[worktool.zip](worktool.zip)** — WorkTool(WPF)을 바로 실행하는 묶음. 압축을 풀고 `Start-WorkTool.cmd`를 더블클릭 (개인 PC용, 아래 「업무 PC로 가져가기」 참고). 예제 `scripts\`가 같이 들어 있어 업무 탭에 바로 보입니다
  - 실행 보조 파일 원본: [start-worktool.cmd](apps/WorkTool/wpf/build/start-worktool.cmd), [start-launcher.ps1](apps/WorkTool/wpf/build/start-launcher.ps1). 시작 뒤 콘솔 창을 남기지 않습니다.
  - 저장소를 받아 둔 PC는 zip 대신 [start-dev.cmd](apps/WorkTool/wpf/start-dev.cmd)를 더블클릭 — 원본을 바로 띄워서 고친 내용이 바로 보입니다.
  - [실행 파일 검사](apps/WorkTool/wpf/tests/Test-Launcher.ps1) — 진입 스크립트의 콘솔 없는 분리 실행과 개인 PC 실행 파일, 아이콘, 특수문자 경로, 시작 오류를 검사합니다. `-NoDesktop`은 창 없이 실행 정보와 프로세스 분리만 검사합니다.
  - [배포 파일 검사](apps/WorkTool/wpf/tests/Test-Bundle.ps1) — 두 번 빌드한 결과와 탭 탈착, 기존 메모와 설정 읽기를 확인합니다.
- **[apps/WorkTool/](apps/WorkTool/)** — 업무 통합 GUI 앱 (일정/알람, 근태, 티켓, 메모, 문서, 활성 작업, 업무, 트레이 상주)
  - [wpf/](apps/WorkTool/wpf/) — WPF 버전은 [티켓](apps/WorkTool/wpf/README.md#티켓), 마크다운 메모, 문서, **활성 작업**(창과 Chrome/Edge/웨일 탭 조회, 선택 닫기, 분 단위 자동 새로 고침), **업무**(작업계획서 작성과 docx 내보내기, 전산실 HW/OS/VM/SW 구성 관리, 선번장, 전면/후면 도면, 랙 실장도, 60×60 상면도, VM 구성도, 순수 .NET Excel 내보내기, 공유폴더 권한과 구성원 관리, 스크립트 폴더의 스크립트를 폼으로 실행/기록)를 지원합니다. 업무 PC용 배포 파일은 [apps/WorkTool/dist/wpf/](apps/WorkTool/dist/wpf/)에 있습니다.
    - 탭 하나 = `addons/<이름>/` 폴더 하나입니다. 탭의 도움말, 단축키, 검사(`Test-*.ps1`)도 그 폴더에 있어서, 폴더를 더하거나 지우는 것으로 탭을 더하고 뺍니다. 방법은 [WPF README](apps/WorkTool/wpf/README.md#탭애드온-더하기--빼기)
    - [작업계획서 Word 양식 엔진](apps/WorkTool/wpf/addons/workflows/workplan/WorkplanDocxTemplate.psm1) — 원본 실행 시 `workplan-formats` 폴더에 `.docx`를 두면 docx 메뉴에서 선택해 자리표와 반복 행을 채운 새 문서를 만들 수 있습니다.
    - [전체 검사](apps/WorkTool/wpf/tests/Test-Core.ps1) — 코어 검사, 모든 탭을 함께 불러 겹침 확인, 탭 폴더의 검사, [셸과 저장 안정성 검사](apps/WorkTool/wpf/tests/Test-Reliability.ps1)(중복 실행 차단, 저장 실패 때 묻는 흐름, 끝내기 전 탭이 먼저 묻기, 응답 없는 공유 폴더를 흉내 낸 데이터 폴더, 끝낼 때 남은 작업), [알림 부품 검사](apps/WorkTool/wpf/tests/Test-Notice.ps1)(알람 창, 소리, 잠시 끄기, 창과 소리 없이), [한 번만 뜨기 검사](apps/WorkTool/wpf/tests/Test-Instance.ps1)(다시 켜면 신호만 보내고 끝남, 빠른 적기 등록, 바로 가기 대상, 창 없이), 실행 파일 검사를 차례로 돌립니다.
    - [경량 성능 확인](apps/WorkTool/wpf/tests/Measure-WtPerformance.ps1) — 창 표시 없이 CPU와 시간 예산 안에서 화면 구성 비용을 확인합니다. A~H 전체 판정은 하지 않습니다. [사용법](apps/WorkTool/wpf/README.md#성능-설정과-측정)
    - [공통 화면 검사](apps/WorkTool/wpf/tests/Test-Ui.ps1) — 숨김 호스트에서 체크리스트의 완료 모양, 읽기/편집 표의 낱말 최소 폭, 이름 묻는 창, 저장 묻는 창, 폼 칸 값, 입력칸 오류, 단추 메뉴 자리, 메뉴 항목, 빈 화면 안내의 모양/결과/좌표 경로, 설정과 도움말 하위 탭을 누를 때의 첫 포커스와 스크롤 위치, 다른 탭에 다녀왔을 때의 스크롤, 키보드로 연 메뉴가 멈춰 있는 마우스를 보지 않는지 확인합니다.
- **[docs/guides/](docs/guides/)** — 읽는 가이드
  - [productivity/](docs/guides/productivity/) — 업무 효율, 작업 환경
    - [WorkTool 사용 매뉴얼](docs/guides/productivity/worktool-manual.md) — 실제 화면으로 보는 시작 방법과 탭별 사용법
    - [PowerShell 7 Solarized Light 다듬기 가이드](docs/guides/productivity/powershell-solarized-light-guide.md)
  - ops/ — 운영 노하우, 장애 대응 (아직 없음)
- **[docs/catalog/](docs/catalog/)** — 제조사 공식 스펙 기반 공개 참조 카탈로그 JSON (`hw-models.json`, `hw-parts.json`, `os-catalog.json`, `sw-catalog.json`). WorkTool 인프라 모듈의 「참조 카탈로그 → 파일에서 가져오기」로 오프라인 갱신
- **[docs/templates/](docs/templates/)** — 받아서 쓰는 Office 양식
  - [infra-kit/](docs/templates/infra-kit/) — IT 인프라 문서 세트: 장비 도면(Excel), PPT 구성 요소, 아이콘 60종
  - [rhel-config/](docs/templates/rhel-config/) — RHEL 계열 7, 8, 9 서버 구성표

## 업무 PC로 가져가기

흔적이 남지 않는 방법은 없습니다. 복붙해도 실행한 코드는 PowerShell 기록에 남을 수 있습니다.
그래서 **가져오는 방법보다 코드 내용이 설명되는지가 중요**하고, 그중에서 보안 장비가 덜 민감하게 보는 방법을 씁니다.

**스크립트/문서(텍스트): 복사해 붙여 넣기 (기본)**
- 파일을 열고 오른쪽 위 복사 아이콘(Copy raw file) → 업무 PC에서 같은 이름으로 저장
- WorkTool은 [배포 폴더](apps/WorkTool/dist/wpf/)의 `Start-WorkTool.ps1`과 `WorkTool-Core.psm1`을 나란히 둡니다. 메모나 티켓의 마크다운 참고를 쓸 때는 `WorkTool-Markdown.psm1`도 필요합니다. 탭은 `addons/`에 두고, 업무는 `addons/workflows.psm1`과 [필요한 하위 모듈](apps/WorkTool/dist/wpf/addons/workflows/)을 함께 복사합니다. [업무 PC 설치 방법](apps/WorkTool/wpf/README.md#업무-pc에서-실행하기)을 참고하세요.
- 그 폴더에서 `pwsh .\Start-WorkTool.ps1`로 실행하면 기존 `문서\WorkTool` 데이터를 그대로 읽습니다. 이후에는 바뀐 파일만 다시 복사합니다. 탭은 `addons\`에서 파일을 넣거나 뺀 뒤 앱을 다시 켜면 됩니다.

**개인 PC: worktool.zip**
- 저장소를 받아 둔 PC(`git clone`)는 zip이 필요 없습니다. `apps/WorkTool/wpf/start-dev.cmd`를 더블클릭합니다.
- 받은 `worktool.zip` 우클릭 → 속성 → 「차단 해제」 체크 → 압축 풀기 → `Start-WorkTool.cmd` 더블클릭
- 차단 해제를 안 하면 인터넷에서 받은 스크립트라 실행 정책(RemoteSigned)에 막힙니다. 실행 파일이 이 경우를 알려 줍니다.
- zip에는 같은 진입 파일, 코어, 탭 전체와 `Start-WorkTool.cmd`, `Start-WorkTool-Launcher.ps1`, 예제 `scripts\`가 들어 있습니다. 폴더 구조를 그대로 둡니다.

**Excel/PPT 양식: 파일 하나씩 다운로드**
- 파일을 열고 오른쪽 위 다운로드 아이콘(Download raw file)

**쓰지 않는 것**
- ZIP 통째 다운로드: 스크립트가 든 압축 파일은 보안 장비가 가장 민감하게 보고, 풀어도 실행이 막힐 수 있습니다.
- git 새로 설치: 승인되지 않은 프로그램 설치가 됩니다. 회사에서 이미 git을 업무에 쓰고 있을 때만 `git clone` / `git pull`을 씁니다.

## 이름 규칙

- 폴더와 파일 이름은 영문 소문자와 하이픈으로 짓고, 설명은 한글로 씁니다.
- 스크립트 이름은 `동사-명사.ps1` 형식입니다 (예: `Export-SheetList.ps1`).
- 양식 세트 안의 한글 파일 이름은 그대로 둡니다.
- 파일을 추가하거나 옮기면 위 **구성** 목록도 같이 고칩니다.

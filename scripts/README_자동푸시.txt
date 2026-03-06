■ 매일 자동으로 GitHub에 올리기

1) GitHub 저장소 준비 (최초 1회)
   - GitHub에서 새 저장소(repo) 생성 (예: roster_engine)
   - 프로젝트 폴더(roster_engine)에서:
     git init
     git remote add origin https://github.com/본인아이디/저장소이름.git
     git add -A
     git commit -m "initial"
     git branch -M main
     git push -u origin main

2) 매일 자동 실행 방법 (Windows 작업 스케줄러)

   [방법 A - GUI]
   - Windows 키 → "작업 스케줄러" 검색 → 열기
   - "기본 작업 만들기" → 이름: roster_engine 일일 푸시
   - 트리거: 매일, 원하는 시간 (예: 오후 6시)
   - 동작: "프로그램 시작"
     프로그램: powershell.exe
     인수: -ExecutionPolicy Bypass -File "C:\Users\고니\Desktop\roster_engine\scripts\daily_push_to_github.ps1"
   - 시작 위치: C:\Users\고니\Desktop\roster_engine

   [방법 B - 수동 실행]
   - PowerShell에서 프로젝트 폴더로 이동 후:
     cd C:\Users\고니\Desktop\roster_engine
     .\scripts\daily_push_to_github.ps1

3) 참고
   - 변경 사항이 없으면 커밋 없이 푸시만 시도합니다.
   - 푸시가 되려면 GitHub 로그인(또는 토큰/SSH)이 필요합니다.
     최초 한 번 git push 시 브라우저 로그인 또는 자격 증명 입력이 뜰 수 있습니다.

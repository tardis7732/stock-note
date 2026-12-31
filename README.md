# 상한가 노트

종목별 상승 이유와 키워드를 날짜별 엑셀 시트로 관리하는 Windows용 로컬 웹 앱입니다. 저장한 기록으로 등락률과 종목별 횟수를 집계합니다.

## 실행

Windows 배포 파일을 쓰는 경우 압축을 풀고 StockNote.exe를 실행합니다. 기본 브라우저에서 http://127.0.0.1:18764/ 가 열립니다. 창을 닫아도 서버는 유지됩니다. 종료하려면 작업 관리자에서 StockNote.exe를 종료합니다.

## 소스 실행 및 빌드

Windows x64와 Python 3.12 기준입니다. PowerShell에서 아래 명령을 실행합니다.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest test_app
.\build.cmd
```

빌드 결과는 StockNote.exe와 StockNote-Windows.zip입니다. 소스에서 직접 실행하려면 `.\.venv\Scripts\python.exe app.py`를 사용합니다.

## 엑셀 및 설정

- 불러올 .xlsx 파일의 첫 시트는 B열 종목코드, C열 종목명, G열 등락률을 사용합니다. 등락률 10%는 숫자 10으로 입력합니다.
- 저장 파일은 상한가 기록.xlsx입니다. 날짜별 시트의 A열은 키워드, J열은 상승이유입니다. 종목 키워드 시트에서 종목코드별 키워드를 관리합니다.
- settings.example.ini를 settings.ini로 복사하고 folder 값을 변경하면 저장 위치가 바뀝니다. 기본값은 실행 파일이 있는 폴더입니다. 기존 파일은 자동 이동하지 않습니다.
- 저장하기 전에 Excel에서 저장 파일을 닫아 주세요. 데이터와 개인 설정은 저장소에서 제외됩니다.
 
## 바탕화면 설치판

StockNote-Setup.exe를 실행하면 Windows 바탕화면의 상한가 노트 폴더에 상한가 노트.exe와 상한가 기록.xlsx가 만들어집니다. 설치판은 http://127.0.0.1:18765/ 에서 실행됩니다. 기존 엑셀은 재설치 시 보존합니다. 업데이트 전에 실행 중인 상한가 노트.exe를 종료하세요.

엑셀 열기 버튼을 누르거나 폴더에서 엑셀 파일을 직접 열면 됩니다. 앱에서 엑셀을 저장하기 전에는 Excel에서 해당 파일을 닫아 주세요.

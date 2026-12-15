# TestProject

Windows용 Python 3.11 이상(Tcl/Tk 포함)과 VS Code Python 확장을 권장합니다.
압축을 풀고 ALARM.py가 있는 폴더에서 Git Bash로 실행합니다.

```bash
python -m venv .venv
source .venv/Scripts/activate
python -m pip install -U -r requirements.txt
python ALARM.py
```

VS Code의 Python Select Interpreter에서 .venv를 선택하면 다음부터 ALARM.py의 실행 버튼으로 시작할 수 있습니다.
테스트 명령은 python -m unittest -v 입니다.

1. XLSX와 시트를 선택합니다. 한 시트씩 첫 데이터 행부터 끝까지 처리하며 숨긴 행도 포함합니다. 머리글과 설명 행을 제외하고 병합 영역의 첫 데이터 행부터 시작하세요.
2. 기본 열은 C 영역, D 주소, E 십진 비트, G ENG, H KOR, I CHN, J ALCD, K ALID, L 사용여부입니다. 다른 배치라면 순서대로 열 문자 9개를 입력하세요.
3. 사용여부 X와 x는 항상 제외합니다. 공백 행은 기본 포함이며 체크를 해제하면 제외합니다. 공백이 있으면 저장 전 확인합니다.
4. 미리보기에서 번역 누락 목록과 XML 첫 5,000자를 확인합니다. 저장 시 UTF-8 XML 전체가 생성됩니다. Notepad++로 열 수 있습니다.

ALID는 앞의 0을 제거합니다. E열은 주소 조합에만 사용합니다. 영역과 주소의 빈칸은 직전 값을 이어받습니다.
ALTX는 CHN, KOR 순으로 선택합니다. ENG만 있으면 빈 ALTX로 미리 보여주고 저장 전 확인합니다.
ENG가 비면 NameEng 속성을 생략합니다. 세 설명이 모두 비면 오류로 처리합니다.
ALCD는 2 또는 A이면 A, 1 또는 공백 또는 C2이면 C2입니다. 다른 코드는 오류로 표시합니다.

수식은 저장된 계산 결과를 읽습니다. 수식이 있다면 Excel에서 재계산 후 저장한 사본을 사용하세요.

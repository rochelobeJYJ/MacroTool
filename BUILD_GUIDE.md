# MacroTool 빌드 가이드 (아나콘다 프롬프트)

아나콘다 프롬프트(Anaconda Prompt)를 열고, 아래 명령어를 **한 줄씩** 복사-붙여넣기하세요.

---

## STEP 1: 프로젝트 폴더로 이동

```
cd C:\Users\user\Desktop\cool_macro
```

## STEP 2: 이전 빌드 결과물 정리

```
if exist dist rmdir /s /q dist
if exist build rmdir /s /q build
if exist MacroTool.spec del /f /q MacroTool.spec
if exist MacroTool_v1.0.zip del /f /q MacroTool_v1.0.zip
```

## STEP 3: PyInstaller 빌드

이 명령어를 통째로 복사해서 붙여넣기하세요 (한 줄입니다):

```
pyinstaller --noconfirm --clean --onedir --noconsole --name MacroTool --add-binary "C:\Users\user\anaconda3\Library\bin\tcl86t.dll;." --add-binary "C:\Users\user\anaconda3\Library\bin\tk86t.dll;." --add-data "C:\Users\user\anaconda3\Library\lib\tcl8.6;tcl\tcl8.6" --add-data "C:\Users\user\anaconda3\Library\lib\tk8.6;tcl\tk8.6" --exclude-module matplotlib --exclude-module scipy --exclude-module PIL --exclude-module cv2 --exclude-module IPython --exclude-module jupyter --exclude-module notebook --exclude-module nbformat --exclude-module pytest --exclude-module sphinx --exclude-module setuptools --exclude-module wheel --exclude-module pip --exclude-module tkinter.test --exclude-module unittest --exclude-module xmlrpc --exclude-module curses --exclude-module lib2to3 --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide2 --exclude-module PySide6 --exclude-module zmq --exclude-module black --exclude-module babel --exclude-module jinja2 --exclude-module cryptography --exclude-module bcrypt --exclude-module certifi --exclude-module yapf_third_party --exclude-module blib2to3 --exclude-module sqlite3 --exclude-module jsonschema macro_tool.py
```

> 빌드 완료 후 `dist\MacroTool\MacroTool.exe` 파일이 생성되면 성공!

## STEP 4: 실행 테스트

```
dist\MacroTool\MacroTool.exe
```

> 정상 실행되는지 확인하세요. 문제가 있으면 여기서 멈추세요.

## STEP 5: 임시 파일 정리

```
if exist build rmdir /s /q build
if exist MacroTool.spec del /f /q MacroTool.spec
```

## STEP 6: ZIP 압축

```
powershell -NoProfile -Command "Compress-Archive -Path 'dist\MacroTool' -DestinationPath 'MacroTool_v1.0.zip' -Force"
```

> `MacroTool_v1.0.zip` 파일이 생성되면 배포 준비 완료!

## STEP 7: (선택) GitHub 푸시

```
git add .
git commit -m "Release v1.0"
git push origin main
```

> GitHub Releases 페이지에서 ZIP 파일을 수동으로 업로드하세요.

@echo off
REM Builds sam.exe - SAM (Software Automatic Mouth, 1982) - from the reverse-engineered C version in src\
REM (https://github.com/s-macke/SAM, commit a7b36efac730957b59471a42a45fd779f94d77dd, unmodified) with the
REM Visual Studio C++ build tools. The result is copied to ..\..\src so the TTS build picks it up.
REM Only needed if you change or update SAM.
setlocal
set "VCVARS=C:\Program Files (x86)\Microsoft Visual Studio\2019\BuildTools\VC\Auxiliary\Build\vcvars64.bat"
if not exist "%VCVARS%" set "VCVARS=C:\Program Files\Microsoft Visual Studio\2022\Community\VC\Auxiliary\Build\vcvars64.bat"
if not exist "%VCVARS%" (
    echo Visual Studio C++ build tools not found - install "Desktop development with C++" or edit VCVARS here
    exit /b 1
)
call "%VCVARS%" >nul
cd /d "%~dp0"
cl /nologo /O2 /MT /W2 /D_CRT_SECURE_NO_WARNINGS src\main.c src\sam.c src\render.c src\reciter.c src\debug.c /Fe:sam.exe
if errorlevel 1 exit /b 1
copy /y sam.exe "..\..\src\sam.exe" >nul
del *.obj 2>nul
echo Built sam.exe

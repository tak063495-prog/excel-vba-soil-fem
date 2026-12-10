@echo off
setlocal
if "%~1"=="" exit /b 2
if not exist "%~1\Eigen\SparseCholesky" exit /b 2
for %%i in ("%~1") do set "EIGENROOT=%%~fi"
for /f "usebackq tokens=*" %%i in (`"%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do set "VSROOT=%%i"
if not defined VSROOT exit /b 1
call "%VSROOT%\VC\Auxiliary\Build\vcvars64.bat" >nul
if errorlevel 1 exit /b 1
cd /d "%~dp0"
if not exist bin\sparse mkdir bin\sparse
cl /nologo /O2 /arch:AVX2 /EHsc /std:c++17 /utf-8 /fp:precise /MT /DNDEBUG /c /Fo:bin\sparse\soilfem_sparse_avx2.obj soilfem_sparse_avx2.cpp
if errorlevel 1 exit /b 1
cl /nologo /O2 /EHsc /std:c++17 /utf-8 /fp:precise /MT /DNDEBUG /I "%EIGENROOT%" /c /Fo:bin\sparse\soilfem_sparse_lu.obj soilfem_sparse_lu.cpp
if errorlevel 1 exit /b 1
cl /nologo /O2 /EHsc /std:c++17 /utf-8 /fp:precise /MT /LD /DNDEBUG /I "%EIGENROOT%" /Fo:bin\sparse\soilfem_sparse.obj soilfem_sparse.cpp bin\sparse\soilfem_sparse_avx2.obj bin\sparse\soilfem_sparse_lu.obj /Fe:bin\sparse\soilfem_sparse_x64.dll /link /INCREMENTAL:NO
exit /b %errorlevel%

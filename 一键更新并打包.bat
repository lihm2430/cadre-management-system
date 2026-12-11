@echo off
chcp 65001 >nul
setlocal EnableExtensions DisableDelayedExpansion
cd /d "%~dp0" || (
    echo 无法进入脚本所在目录。
    goto :failed
)

where git >nul 2>&1 || (
    echo 找不到 Git，请安装 Git 并将其加入 PATH。
    goto :failed
)
git pull origin main || (
    echo 拉取失败，请检查网络、仓库权限和本地修改后重试。
    goto :failed
)

python --version >nul 2>&1 || (
    echo 找不到可用的 Python，请安装 Python 并将其加入 PATH。
    goto :failed
)

rem pip 会检测已满足的依赖，只安装或调整所需版本。
echo 正在检查并安装打包依赖……
python -m pip install -r requirements.txt pyinstaller -i https://pypi.tuna.tsinghua.edu.cn/simple || (
    echo 清华源安装失败，正在使用默认源重试……
    python -m pip install -r requirements.txt pyinstaller || goto :dependency_failed
)

python -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name "干部任免检索系统" ^
    --add-data "XXX干部任免审批表(模板).docx;." ^
    --hidden-import "cadre_core" ^
    --hidden-import "openpyxl" ^
    --hidden-import "docx" ^
    --hidden-import "pypdf" ^
    --hidden-import "PySide6.QtPrintSupport" ^
    --hidden-import "rapidocr_onnxruntime" ^
    "干部任免检索系统.py"
if errorlevel 1 goto :build_failed
set "built_exe=%CD%\dist\干部任免检索系统.exe"
if not exist "%built_exe%" goto :build_failed

echo 打包成功，程序位于 "%built_exe%"。
echo 可输入或拖入实际运行目录，例如 G:\医院干部管理系统。
set "deploy_dir="
set /p "deploy_dir=运行目录（直接回车跳过部署）："
if not defined deploy_dir goto :done

rem 输入时关闭延迟展开，保留路径中的感叹号。展开时移除拖入路径附带的引号。
setlocal EnableDelayedExpansion
set "deploy_dir=!deploy_dir:"=!"
if not defined deploy_dir goto :invalid_dir
pushd "!deploy_dir!" >nul 2>&1 || goto :invalid_dir
rem 使用明确的目标文件名，并拒绝同名目录。
if exist "干部任免检索系统.exe\." (
    popd
    echo 目标位置有同名目录，无法覆盖程序。
    goto :failed
)
copy /b /y "!built_exe!" "干部任免检索系统.exe" >nul
if errorlevel 1 (
    popd
    echo 覆盖失败。如果软件正在运行，请先关闭软件后重试，并检查目录写入权限。
    goto :failed
)
popd
echo 【仅替换了程序本体 .exe，原有数据库和公文库完好保留】
goto :done

:invalid_dir
echo 运行目录无效。新版程序已生成，请检查目录路径后重试。
goto :failed

:dependency_failed
echo 依赖安装失败，请检查网络及 Python 的 pip 环境后重试。
goto :failed

:build_failed
echo 打包失败，请查看上方 PyInstaller 输出。
goto :failed

:done
pause
exit /b 0

:failed
pause
exit /b 1

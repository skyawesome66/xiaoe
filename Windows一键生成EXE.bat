@echo off
chcp 65001 >nul
title 小额超时案件核查工具 - 生成独立EXE
echo ==================================================
echo  本步骤只在“制作EXE的电脑”上运行一次
echo  生成的EXE可复制到没有Python的电脑直接运行
echo ==================================================
where py >nul 2>nul
if errorlevel 1 (
  echo 未检测到Python启动器。制作EXE的电脑需要安装Python 3.10或更高版本。
  echo 注意：最终使用EXE的电脑不需要安装Python。
  pause
  exit /b 1
)
py -m pip install --upgrade pip
py -m pip install openpyxl pyinstaller
if errorlevel 1 (
  echo 依赖安装失败，请检查网络后重试。
  pause
  exit /b 1
)
py -m PyInstaller --noconfirm --clean --onefile --windowed --name "小额超时案件核查工具" "小额超时案件核查工具.py"
if errorlevel 1 (
  echo 打包失败，请检查上方错误信息。
  pause
  exit /b 1
)
echo.
echo 打包成功！
echo 独立EXE位置：dist\小额超时案件核查工具.exe
echo 将该EXE复制到目标电脑即可，无需安装Python。
pause

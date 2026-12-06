@echo off
mode con lines=15 cols=60
color 0A
title 正在一键解锁 PowerShell 运行权限...

:: ==========================================
:: 1. 自动提权 (申请管理员权限)
:: ==========================================
%1 mshta vbscript:CreateObject("Shell.Application").ShellExecute("cmd.exe","/c %~s0 ::","","runas",1)(window.close)&&exit

:: ==========================================
:: 2. 执行解锁命令
:: ==========================================
echo.
echo ========================================
echo       正在为您配置系统环境，请稍候...
echo ========================================
echo.

:: 调用 PowerShell 执行策略修改命令，并强制设为 RemoteSigned
powershell.exe -NoProfile -Command "Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser -Force"

:: 检查是否执行成功
if %errorlevel% equ 0 (
    echo [成功] 权限已完全解锁！
    echo.
    echo 您现在可以正常使用 ChopShop 自动化工具了。
) else (
    color 0C
    echo [失败] 权限解锁遇到问题，请联系开发者。
)

echo.
echo ========================================
echo 请按任意键关闭此窗口...
pause >nul
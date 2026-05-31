@echo off
cd /d "%~dp0"
python scripts\test_search.py --index ".\index\local_cases_relocated.sqlite" --query "小红书 运动 打卡 挑战 奖励机制"
pause

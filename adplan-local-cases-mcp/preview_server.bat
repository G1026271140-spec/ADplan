@echo off
cd /d "%~dp0"
python scripts\preview_server.py --source "%~dp0..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --port 8765
pause

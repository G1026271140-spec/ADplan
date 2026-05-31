@echo off
cd /d "%~dp0"
python scripts\index_local_library.py --source "%~dp0..\策划案数据库" --index ".\index\local_cases_relocated.sqlite" --reclassify-all
pause

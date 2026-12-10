@echo off
rem Puts the latest spreadsheet and images on the live site (GitHub -> Vercel).
cd /d "%~dp0"
echo Updating the site from the spreadsheet...
python sync-projects.py || goto fail
git add -A
git diff --cached --quiet && (echo Nothing new to publish. & goto end)
git commit -q -m "Update site %date% %time:~0,5%" || goto fail
echo Sending to GitHub...
git push -q origin main || goto fail
echo.
echo Done. Vercel will show the new version in about a minute.
goto end
:fail
echo.
echo Something went wrong. Read the message above, or ask Claude.
:end
pause

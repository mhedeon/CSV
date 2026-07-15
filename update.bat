@echo off
setlocal
cd /d "%~dp0"
echo Updating CSV Viewer...
python -c "
import re, urllib.request, os, sys

src = open('CSV.py', encoding='utf-8').read()
url_m = re.search(r'UPDATE_URL\s*=\s*[\"\'](.*?)[\"\']\s*$', src, re.MULTILINE)
ver_m = re.search(r'VERSION\s*=\s*[\"\'](.*?)[\"\']\s*$',    src, re.MULTILINE)

if not url_m or not url_m.group(1):
    print('ERROR: UPDATE_URL is not set in CSV.py'); sys.exit(1)

url = url_m.group(1)
print('Downloading from', url, '...')

with urllib.request.urlopen(url, timeout=15) as r:
    data = r.read().decode('utf-8')

new_m   = re.search(r'VERSION\s*=\s*[\"\'](.*?)[\"\']\s*$', data, re.MULTILINE)
new_ver = new_m.group(1) if new_m else '?'
cur_ver = ver_m.group(1) if ver_m else '?'
print(f'Updating {cur_ver} -> {new_ver}')

with open('CSV.py.new', 'w', encoding='utf-8') as f:
    f.write(data)
os.replace('CSV.py.new', 'CSV.py')
print('Done!')
"
if errorlevel 1 (
    echo.
    echo Update failed. Check UPDATE_URL in CSV.py and your internet connection.
    pause
    exit /b 1
)
echo.
echo Launching updated CSV Viewer...
start "" python CSV.py

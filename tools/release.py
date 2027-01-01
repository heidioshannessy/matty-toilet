"""Stamp a new version into index.html, rebuild demo.html and write version.json. Run before every push."""
import datetime, json, re, subprocess, sys
v = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=11))).strftime('%Y%m%d-%H%M%S')
s = open('index.html', encoding='utf-8').read()
s = re.sub(r'const APP_VERSION = "[^"]*";', f'const APP_VERSION = "{v}";', s, count=1)
open('index.html', 'w', encoding='utf-8').write(s)
subprocess.run([sys.executable, 'tools/make_demo.py'], check=True)
json.dump({'version': v}, open('version.json', 'w'))
sw = open('sw.js').read(); sw = re.sub(r"const VERSION = '[^']*';", f"const VERSION = 'mtd-{v}';", sw, count=1); open('sw.js', 'w').write(sw)
print('version', v)
# Safety check: refuse to release if any page's script has a syntax error (a broken script = white screen).
for f in ('index.html', 'demo.html'):
    js = re.search(r'<script>([\s\S]*?)</script>', open(f, encoding='utf-8').read()).group(1)
    open('/tmp/_chk.js', 'w', encoding='utf-8').write(js)
    r = subprocess.run(['node', '--check', '/tmp/_chk.js'], capture_output=True, text=True)
    if r.returncode: sys.exit(f'STOP: {f} has a script error, do not push:\n{r.stderr}')
print('script check OK')

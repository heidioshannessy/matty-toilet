"""Build demo.html from index.html: never connects to the Sheet, separate storage, DEMO label."""
import re, sys
s = open('index.html', encoding='utf-8').read()
def rep(a, b):
    global s
    assert a in s, ("missing:", a[:70]); s = s.replace(a, b, 1)
rep('<title>Matty Toilet Diary</title>', '<title>DEMO – Matty Toilet Diary</title>')
rep('<link rel="manifest" href="manifest.json">', '')
rep('localStorage.getItem("mtd_"+k)', 'localStorage.getItem("mtddemo_"+k)')
rep('localStorage.setItem("mtd_"+k,', 'localStorage.setItem("mtddemo_"+k,')
s = re.sub(r'let cfg = store\.get\("cfg",\{api:"",key:""\}\);.*?const connected = \(\)=>!!cfg\.api;',
           'let cfg = {api:"",key:""};   // DEMO: never connects to the Google Sheet\nconst connected = ()=>false;', s, count=1, flags=re.S)
assert 'const connected = ()=>false;' in s
s = re.sub(r"if\(!connected\(\)\) h\+='<div class=\"banner demo\">.*?</div></div>';",
           "h+='<div class=\"banner demo\"><span class=\"e\">🧪</span><div><b>DEMO version — try anything.</b> Nothing is sent to the Google Sheet. Entries stay on this phone only. <button class=\"linkbtn\" id=\"b-reset\">Start again</button></div></div>';", s, count=1, flags=re.S)
assert 'b-reset' in s
rep('''  $("#b-set").onclick=()=>go("settings");''', '''  $("#b-set").onclick=()=>go("settings");
  const rs=$("#b-reset"); if(rs) rs.onclick=()=>{log=[];store.set("log",[]);level=1;store.set("level",1);toast("Demo cleared");render()};''')
rep('''  h+='<div class="sec">Google Sheet connection</div>';''', '''  h+='<div class="sec">Google Sheet connection</div><p class="hint">This is the demo version, so it never connects. Use the real app link for real entries.</p>';''')
rep('<h1>Toilet diary</h1>', '<h1>Toilet diary <span style="font-size:13px;background:#FFF3DF;color:#8F5A0B;border-radius:8px;padding:2px 8px;vertical-align:middle">DEMO</span></h1>')
s = re.sub(r'try\{ if\("serviceWorker" in navigator.*?\}catch\(e\)\{\}', '', s, count=1)
open('demo.html', 'w', encoding='utf-8').write(s)
print('demo.html built')

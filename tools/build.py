#!/usr/bin/env python3
"""Baut index.html der echten App aus dem abgestimmten Prototyp.

Aufruf: python3 tools/build.py [prototyp.html]   (Standard: tools/prototyp.html)
Der Prototyp bleibt die Vorlage für die Oberfläche; hier wird nur die Speicherung
an die Excel-Mappe (store.js) angeschlossen und alles Prototyp-Spezifische ersetzt.
"""
import sys, re, json, datetime, pathlib
ROOT = pathlib.Path(__file__).resolve().parent.parent
src = open(sys.argv[1] if len(sys.argv) > 1 else ROOT / 'tools' / 'prototyp.html', encoding='utf-8').read()
real = open(ROOT / 'tools' / 'app-real.js', encoding='utf-8').read()
from zoneinfo import ZoneInfo
# Versionsstempel in deutscher Zeit, so wie ihn die Familie liest
build = datetime.datetime.now(ZoneInfo('Europe/Berlin')).strftime('%Y-%m-%d %H:%M')

def rep(s, a, b, n=1):
    c = s.count(a)
    assert c == n, (a[:80], c)
    return s.replace(a, b)

s = src
# Kopf: echtes HTML-Dokument
title_end = s.index('</title>') + len('</title>')
head_extra = ('\n<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover">'
              '\n<meta name="apple-mobile-web-app-capable" content="yes">\n<meta name="apple-mobile-web-app-status-bar-style" content="default">'
              '\n<meta name="apple-mobile-web-app-title" content="ABC Kontakte">\n<meta name="theme-color" media="(prefers-color-scheme: light)" content="#FBFAF7">\n<meta name="theme-color" media="(prefers-color-scheme: dark)" content="#12191B">'
              '\n<link rel="manifest" href="manifest.webmanifest">')
s = '<!doctype html>\n<html lang="de">\n<head>\n<meta charset="utf-8">\n' + s[:title_end] + head_extra + s[title_end:]
s = s.replace('<link rel="apple-touch-icon" href="data:image/png;base64,', '<link rel="apple-touch-icon-x" href="data:image/png;base64,', 1)
s = re.sub(r'<link rel="apple-touch-icon-x" href="[^"]*">', '<link rel="apple-touch-icon" href="icons/apple-touch-icon.png">', s)
s = s.replace('<meta name="claude:viewport-fit-sides" content="cover">\n', '')
s = rep(s, '</style>', '</style>\n</head>\n<body>', 1) if s.count('</style>') == 1 else s
# Hauptskript erst starten, wenn die Speicherschicht geladen hat
i = s.rindex('<script>')
s = s[:i] + ('<script src="i18n-en.js"></script>\n<script src="i18n.js"></script>\n<script src="config.js"></script>\n<script src="vendor/msal-browser.min.js"></script>\n<script src="google.js"></script>\n<script src="store-google.js"></script>\n<script src="store.js"></script>\n'
             '<script>window.KB_BUILD=' + json.dumps(build) + ';</script>\n') + s[i:]
s = rep(s, '<script>\n(function(){', '<script>\nwindow.KB_MAIN=function(){') if '<script>\n(function(){' in s else s
assert 'window.KB_MAIN=function(){' in s, 'Startfunktion nicht gefunden'
s = rep(s, '})();\n</script>', '};\n(window.KB_STORE?window.KB_STORE.boot():Promise.resolve()).then(()=>window.KB_MAIN(),e=>{console.error(e);window.KB_MAIN()});\n</script>\n</body>\n</html>')
# Daten: aus der Mappe statt aus dem Browser
s = rep(s, "let S; try{S=JSON.parse(localStorage.getItem(KEY))}catch(e){}\nif(!S||!S.fam)S=seed();",
        "let S=window.KB_BOOT_STATE||null; if(!S){try{S=JSON.parse(localStorage.getItem(KEY))}catch(e){}\nif(!S||!S.fam)S=seed();}\nif(Array.isArray(S.users)&&S.users.length===3)USERS.splice(0,3,...S.users);")
s = rep(s, "const KEY='kontaktbasis-prototyp-v1';", "const KEY=(window.KB_STORE&&window.KB_STORE.mode==='graph')?'kontaktbasis-app':'kontaktbasis-demo-v2';")
s = rep(s, "let BULK=0;const save=()=>{if(BULK)return;try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){}};",
        "let BULK=0;const save=()=>{if(BULK)return;if(window.KB_STORE&&window.KB_STORE.mode==='graph'){window.KB_STORE.schedule(S);return}try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){}};")
s = rep(s, "U.user==='Clara'", "U.user===USERS[2]")
s = rep(s, "U.user='Elternteil 1'", "U.user=USERS[0]")
s = rep(s, "user:'Elternteil 1'", "user:USERS[0]")
# Seitenleiste: Hinweis statt Prototyp-Text
s = re.sub(r'<div class="proto-note">.*?</div>', '<div class="proto-note" id="kbNote"></div>', s, count=1, flags=re.S)
# Ansicht richtet sich nur nach der Bildschirmbreite: kein Knopf für die iPhone-Vorschau
s = rep(s, '      <button class="btn" data-act="phone">iPhone-Ansicht zeigen</button>\n', '')
# Umschalter „Demo ansehen als“ (Relikt der früheren Rollen Elternteil 1/2): wer bearbeitet, kommt aus der Microsoft-Anmeldung
s = rep(s, '      <div id="userBox" style="display:flex;flex-direction:column;gap:4px"><label for="userSel">Demo ansehen als</label><select id="userSel" data-chg="user"></select></div>\n', '')
s = rep(s, '<button class="btn exit-preview" id="exitPreview" data-act="phone">Zur Desktop-Ansicht</button>\n', '')
# Einstellungen: Mappen-Verbindung und Namen
s = rep(s, '   <div class="panel"><div class="panel-h"><h3>Verbundene Konten</h3>', "   ${window.KB_STORE?window.KB_STORE.panelHtml(esc):''}\n   <div class=\"panel\"><div class=\"panel-h\"><h3>Verbundene Konten</h3>")
s = rep(s, "${U.stab==='personen'?`", "${U.stab==='personen'?usersPanel()+`")
# Texte
s = re.sub(r'\n    <div class="row"><div class="grow"><div class="t">Microsoft-Konten</div>.*?</div></div><span class="chip ok">verbunden</span></div>', '', s, count=1, flags=re.S)
s = s.replace('Im Prototyp sind das hinterlegte Beispieldaten.', 'Quelle: Wikidata.')
s = s.replace("Prototyp mit erfundenen Beispieldaten", "Demo mit erfundenen Beispieldaten")
s = s.replace('Familie · Prototyp', 'Familie')
s = re.sub(r"const APP_VER='[^']*';", "const APP_VER='Version '+(window.KB_BUILD||'');", s)
# Anbindung vor dem Start einfügen
boot = 'migrate2();migrate3();migrate4();migrate5();migrate6();migrate7();migrate10();migrate11();migrate12();firmKartenAlt();erkAuto();adrKleinAlt();syncLegacy();entAuto();'
nutzung = open(ROOT / 'tools' / 'nutzung.js', encoding='utf-8').read()
abgleich = open(ROOT / 'tools' / 'abgleich.js', encoding='utf-8').read()
s = rep(s, boot, real + '\n' + nutzung + '\n' + abgleich + '\n' + boot + '\nabStart();')
# Einstellungen › Konten: Abgleich mit Google Kontakte und Outlook
s = rep(s, "`:''}${U.stab==='archiv'?archPanel():''}", "`+abPanels():''}${U.stab==='archiv'?archPanel():''}")
# Einstellungen › App & Sicherung: Nutzung der Abläufe (Monatsbericht für die Workflow-Prüfung)
s = rep(s, "${U.stab==='app'?updPanel():''}", "${U.stab==='app'?updPanel()+(window.KB_NUTZUNG?window.KB_NUTZUNG.panelHtml():''):''}")
# nach dem ersten Laden nicht sofort zurückschreiben, außer die Migration hat etwas ergänzt
# Inhaltsschutz (CSP): Skripte nur von hier oder mit bekanntem Hash, Verbindungen nur zu den bewusst genutzten Diensten.
# Bilder dürfen von https-Adressen kommen (Firmensymbol von der Firmen-Webseite), Daten senden darf die App nur an connect-src.
import hashlib, base64
hashes = sorted({"'sha256-" + base64.b64encode(hashlib.sha256(m.group(1).encode('utf-8')).digest()).decode() + "'" for m in re.finditer(r'<script>(.*?)</script>', s, flags=re.S | re.I)})
CSP = ("default-src 'self'; script-src 'self' " + ' '.join(hashes) + "; style-src 'self' 'unsafe-inline'; font-src 'self'; "
       "img-src 'self' data: blob: https:; "
       "connect-src 'self' https://graph.microsoft.com https://login.microsoftonline.com https://login.live.com https://api.onedrive.com "
       "https://*.1drv.com https://*.sharepoint.com https://*.livefilestore.com https://*.microsoftpersonalcontent.com https://*.svc.ms "
       "https://people.googleapis.com https://sheets.googleapis.com https://www.googleapis.com "
       "https://openplzapi.org https://nominatim.openstreetmap.org https://www.wikidata.org https://query.wikidata.org https://commons.wikimedia.org; "
       "frame-src 'self' https://login.microsoftonline.com https://login.live.com; worker-src 'self'; manifest-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'")
s = rep(s, '<meta charset="utf-8">\n', '<meta charset="utf-8">\n<meta http-equiv="Content-Security-Policy" content="' + CSP + '">\n')
open(ROOT / 'index.html', 'w', encoding='utf-8').write(s)
open(ROOT / 'version.json', 'w').write(json.dumps({'build': build}) + '\n')
print('index.html gebaut,', len(s) // 1024, 'KB, Build', build)

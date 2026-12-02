"""Assemble index.html autonome (modèles + données + polices + script)."""
import json, base64, sys, os
B = os.path.dirname(os.path.abspath(__file__))
T = json.load(open(f'{B}/templates.json'))
D = json.load(open(f'{B}/data.json'))
out = sys.argv[1]
pwa = '--pwa' in sys.argv

fonts = [('Calibri', 'Carlito-Regular', 'normal', 'normal'), ('Calibri', 'Carlito-Bold', 'bold', 'normal'),
         ('Calibri', 'Carlito-Italic', 'normal', 'italic'), ('Calibri', 'Carlito-BoldItalic', 'bold', 'italic'),
         ('Arial', 'LiberationSans-Regular', 'normal', 'normal'), ('Arial', 'LiberationSans-Bold', 'bold', 'normal'),
         ('Times New Roman', 'LiberationSerif-Regular', 'normal', 'normal'), ('Times New Roman', 'LiberationSerif-Bold', 'bold', 'normal')]
fcss = ''
for fam, f, w, st in fonts:
    b64 = base64.b64encode(open(f'{B}/fonts/{f}.woff', 'rb').read()).decode()
    fcss += "@font-face{font-family:'%s';src:url(data:font/woff;base64,%s) format('woff');font-weight:%s;font-style:%s}\n" % (fam, b64, w, st)
# Carlito/Liberation sont métriquement identiques à Calibri/Arial/Times : même largeur de texte qu'Excel
xcss = ''
for k, t in T.items():
    for cls, css in t['css'].items():
        xcss += '.t-%s .%s{%s}\n' % (k, cls, css.replace("'Carlito',", '').replace(',Carlito,Calibri,', ',Carlito,'))
        if 'vertical-align:middle' in css:
            xcss += '.t-%s .%s>.c{justify-content:center}\n' % (k, cls)
        elif 'vertical-align:top' in css:
            xcss += '.t-%s .%s>.c{justify-content:flex-start}\n' % (k, cls)
    del t['css']

html = open(f'{B}/app.html').read()
js = open(f'{B}/app.js').read()
js = js.replace('/*__TEMPLATES__*/', json.dumps(T, ensure_ascii=False, separators=(',', ':')))
js = js.replace('/*__DATA__*/', json.dumps(D, ensure_ascii=False, separators=(',', ':')))
if pwa:
    js += "\nif('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js');\n"
else:
    html = html.replace('<link rel="manifest" href="manifest.webmanifest">\n', '')
html = html.replace('/*__FONTS__*/', fcss).replace('/*__XLCSS__*/', xcss)
html = html.replace('<script src="app.js"></script>', '<script>\n' + js.replace('</script>', '<\\/script>') + '\n</script>')
open(out, 'w').write(html)
print(out, len(html) // 1024, 'Ko')

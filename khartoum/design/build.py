"""Pack review frames locally. No network or workspace credentials needed."""
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
WEB = HERE.parent / "web"

def read(path):
    return path.read_text(encoding='utf-8')

def logo(html):
    def svg(match):
        content = read(WEB / (("wordmark" if match[1]=="WORD" else "mark") + ".svg"))
        w = int(match[2])
        h = round(w * (44/36 if match[1]=="MARK" else 1840/8495))
        return content.replace('<svg ', f'<svg width="{w}" height="{h}" ')
    return re.sub(r"<!--(MARK|WORD):(\d+)-->",svg,html)

if __name__ == '__main__':
    out=HERE/'review'
    out.mkdir(exist_ok=True)
    for name in ('identity','tokens'):
        (out/(name+'.html')).write_text(logo(read(HERE/(name+'.html'))),encoding='utf-8')

def chunk(file,start,end=None):
    s=read(WEB/file)
    return s[s.index(start):s.index(end,s.index(start)) if end else None]

def interactive():
    import sys,json,subprocess
    sys.path.insert(0,str(WEB))
    from theme import brand_source
    from base64 import b64encode
    # Use the actual navigation, command palette, charts and SQL display.
    template='\n'.join([
        chunk("worksheet.js","const $","document\n"),
        chunk("references.js","const col =","function* formulaWords"),
        chunk("worksheet.js","const seq","const parse"),
        chunk("worksheet.js","const sheet =","const key ="),
        chunk("worksheet.js","function demo()","let book ="),
        chunk("worksheet.js","function drawBudget","function popup"),
        chunk("panels.js","function element(","function rangeOf("),
        chunk("data.js","function* entries(","let extents="),
        chunk("compare.js","function diffCells("),
        chunk("studio.js","function iconSpan","function needsVault"),
        chunk("studio.js","function studioDialog","function studioConfirm"),
        chunk("buckets.js","function studioGrid","const dateTime"),
        chunk("sql-view.js","function sqlEditor","function sqlPlot"),
        chunk("stream-view.js","function streamCards","function renderStream"),
        chunk("workspace.js","function displayColor"),
        chunk("sample.js","const compareBudgetSQL","function exampleWorkbook"),
        chunk("sample.js","function sampleGuide"),
        read(WEB/'shell.js'),read(WEB/'appearance.js'),
        chunk("stream-groups.js","function streamIdle"),
        read(HERE/'workers.js'),
        read(HERE/'calc.js'),
        read(HERE/'prototype.js'),
    ])
    icons=json.loads(read(WEB/'icons.json'))
    icon_data={k:v for k,v in icons.items() if '"'+k+'"' in template or "'"+k+"'" in template}
    js=template.replace('ICON_DATA',json.dumps(icon_data,separators=(',',':'))).replace('BRAND_SVG',brand_source())
    # Use the same local esbuild installation as the full app. This keeps
    # the review under the frame size limit even with the shared dialogs.
    js=subprocess.run([WEB/'node_modules/.bin/esbuild','--minify','--format=iife',
                       '--target=es2022','--charset=utf8','--log-level=error'],
                      input=js,capture_output=True,check=True,text=True).stdout
    assert '</script' not in js.lower()
    palette=read(WEB/'palette.css')
    palette=re.sub(r'@font-face[^\n]+\n','',palette)
    # The sandbox uses an ordinary table and the budget charts. Omit the
    # virtual grid and full editor dialogs, including the chart designer.
    sheet_css=read(WEB/'style.css')
    base=sheet_css[:sheet_css.index('/* Only a window of cells')]
    formula=chunk('style.css','#bar textarea{','#editor{')
    readonly=chunk('style.css','#bar textarea[readonly]{','\n')
    panels=chunk('style.css','.panel{','#finder{')
    css='\n'.join([palette,base,formula,readonly,panels,
        *(read(WEB/file) for file in ['studio.css','shell.css','workspace.css',
          'compare.css','stream-groups.css']),read(HERE/'prototype.css'),read(WEB/'appearance.css')])
    reg=b64encode((WEB/'fonts/openmono-regular-latin.woff2').read_bytes()).decode()
    font='@font-face{font-family:OpenMono;font-weight:400;font-display:swap;src:url("data:font/woff2;base64,'+reg+'") format("woff2")}\n'
    license=read(WEB/'fonts/Anton-OFL.txt')+'\n'+read(WEB/'fonts/OpenMono-OFL.txt')+'\n'+read(WEB/'lucide-license.txt')
    css=subprocess.run([WEB/'node_modules/.bin/esbuild','--loader=css','--minify','--charset=utf8','--log-level=error'],
                       input=css,capture_output=True,check=True,text=True).stdout
    css=font+css
    # Two compact weight levels, with no external fonts or network calls.
    css=css.replace('font-synthesis:style','font-synthesis:weight style')
    html='''<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Khartoum sandbox</title><style>'''+css+'</style><main id="app"></main><div id="hintBox" role="status" hidden></div><script>"use strict";\n'+js+'\n</script><!--\n'+license.replace("--","- -")+'--></html>'
    assert len(html)<200000, len(html)
    return html

if __name__ == "__main__":
    page=interactive()
    print("Interactive prototype",len(page))
    (out/'play.html').write_text(page,encoding='utf-8')

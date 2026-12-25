"""把 src/ 合成一個可以直接打開或放上網站的 index.html：python3 tools/build.py"""
import pathlib
root=pathlib.Path(__file__).resolve().parent.parent;src=root/'src'
js=''.join('<script>\n'+(src/n).read_text(encoding='utf-8').replace('</script','<\\/script')+'\n</script>\n' for n in ('jszip.min.js','template.js','units.js','options.js','core.js'))
(root/'index.html').write_text((src/'page.html').read_text(encoding='utf-8').replace('/*FONT*/',(src/'font.css').read_text()).replace('<!--SCRIPTS-->',js),encoding='utf-8')
print('已產生 index.html')

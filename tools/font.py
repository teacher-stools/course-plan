"""產生 fonts/ 與 src/font.css：python3 tools/font.py Huninn-Regular.ttf（需要 fonttools、brotli）
huninn-ui 只含網頁用到的字，先載入；其他字（例如學生姓名）才會用到 huninn-full。"""
import pathlib,subprocess,sys
root=pathlib.Path(__file__).resolve().parent.parent;src=root/'src'
chars={ord(c) for n in ('page.html','units.js','options.js','core.js') for c in (src/n).read_text(encoding='utf-8')}|set(range(32,127))
chars={c for c in chars if c>=32}
rng=','.join(f'U+{c:X}' for c in sorted(chars))
for name,u in (('ui',rng),('full','*')):
    subprocess.run([sys.executable,'-m','fontTools.subset',sys.argv[1],f'--unicodes={u}','--flavor=woff2','--layout-features=kern,liga,palt',f'--output-file={root}/fonts/huninn-{name}.woff2'],check=True)
face=lambda n,r='':f'@font-face{{font-family:Huninn;src:url(fonts/huninn-{n}.woff2) format("woff2");font-display:swap{r}}}\n'
(src/'font.css').write_text(face('full')+face('ui',';unicode-range:'+rng))

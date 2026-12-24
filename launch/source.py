from pathlib import Path
import zipfile
main=['README.md','motion/film.blood','motion/package.blood','motion/package.lock','render.sh','requirements.txt','soundtrack.wav','composite.py','encode.py','art.py','keyboard.cpp','render_keys.py','poster.py']
main+=['shots/'+name+'.png' for name in ['start','horse','sql','answer','select','updated']+['typing'+str(i) for i in range(4)]+['query'+str(i) for i in range(5)]]
files={n:Path(n) for n in main}
files.update({'brand/'+n:Path('../khartoum/web')/n for n in ['mark.svg','wordmark.svg','lucide-license.txt','fonts/anton.woff2','fonts/openmono-regular-latin.woff2','fonts/openmono-bold-latin.woff2','fonts/OpenMono-OFL.txt','fonts/Anton-OFL.txt']})
files['Blood-LICENSE.txt']=Path('../vault/blood-license.txt')
out=Path('output/Khartoum-film-source.zip')
with zipfile.ZipFile(out,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
 for name,f in sorted(files.items()):
    assert f.is_file() and not f.is_symlink()
    z.write(f,'Khartoum-film/'+name)
with zipfile.ZipFile(out) as z:
 assert z.testzip()==None
 assert all(not name.startswith('.') and not name.endswith('.dat') for name in z.namelist())
 print(len(z.namelist()),out.stat().st_size)

"""Package only the finished mix, editable sources and approved Khartoum assets."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED
import sys

out=Path('output/ASMR')
def bundle(dest,entries,compression):
    with ZipFile(dest.with_suffix('.tmp'), 'w', compression) as pack:
        for arc,src in sorted(entries.items()):
            assert src.is_file() and not src.is_symlink(), src
            assert not arc.endswith('.dat') and '.sound' not in arc and '.cache' not in arc
            pack.write(src,arc)
    with ZipFile(dest.with_suffix('.tmp')) as pack:
        assert pack.testzip() is None
        print(dest,len(pack.namelist()),'files')
    dest.with_suffix('.tmp').replace(dest)

def sources():
    main=['art.py','composite.py','keyboard.cpp','requirements.txt']
    main+=['night/'+name for name in ['keyframes.py','mix.py','prepare.sh','render.sh','motion/film.blood','motion/package.blood','motion/package.lock','after_hours.py','poster.py','proof.py','encode.py','titles.py','window.py']]
    main+=['shots/'+n+'.png' for n in ['answer','start','horse','sql','select','updated']+['typing'+str(i) for i in range(4)]+['query'+str(i) for i in range(5)]]
    main+=['output/ASMR/Khartoum-ASMR.wav']
    files={n:Path(n) for n in main}
    files['README.md']=Path('night/README.md')
    files['Blood-LICENSE.txt']=Path('../vault/blood-license.txt')
    for n in ['mark.svg','wordmark.svg','lucide-license.txt','fonts/anton.woff2','fonts/openmono-regular-latin.woff2','fonts/openmono-bold-latin.woff2','fonts/OpenMono-OFL.txt','fonts/Anton-OFL.txt']:
        files['brand/'+n]=Path('../khartoum/web')/n
    bundle(out/'Khartoum-ASMR-source.zip',{'After-Hours/'+arc:src for arc,src in files.items()},ZIP_DEFLATED)

def kit():
    names=['Khartoum-ASMR'+suffix for suffix in ['.mp4','-Vertical.mp4','-cover.png','-cover-vertical.png','.srt','.vtt','.mp3','-source.zip']]
    entries={'Khartoum-After-Hours/'+name:out/name for name in names}
    entries['Khartoum-After-Hours/Launch-post.txt']=Path('night/Launch-post.txt')
    bundle(out/'Khartoum-ASMR-Kit.zip',entries,ZIP_STORED)

if __name__=='__main__':
    if 'kit' in sys.argv:kit()
    else:sources()

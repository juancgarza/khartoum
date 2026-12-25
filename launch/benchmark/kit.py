#!/usr/bin/env python3
"""Pack only the launch files and public benchmark records, offline."""
from hashlib import sha256
from json import loads
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_STORED, ZIP_DEFLATED

PROJECT=Path(__file__).resolve().parents[2]
FILMS=PROJECT/'launch'/'output'/'Benchmarks'
DATA=PROJECT/'benchmarks'
NAME='Khartoum-Benchmarks'
OUT=PROJECT/'release'/'Khartoum-Benchmark-Kit.zip'


def guide():
    results=loads((DATA/'results'/'verified.json').read_bytes())
    s=results['summary']
    return f"""Khartoum  /  Horse Sheets in Blood

PLAY
Open {NAME}.mp4 for the wide film or the Vertical version for a phone.
Each cut has a matching PNG cover and matching SRT and WebVTT captions.
Both are 48 seconds at 30 fps. Khartoum Nocturne is the instrumental
soundtrack with clockwork, key and chess piece effects.

EXPLORE
Open report.html in a browser. Select XLSX imports to examine any of the
{s['corpus']['files']} files, including the ones excluded from timing. Select a workload,
formula count or individual workbook to compare the three engines.

Open {NAME}.xlsx in a spreadsheet, or open the .khartoum version
in the worksheet at https://khartoum.jcgarzar.workers.dev/
BySize compares small and large files. FileMedians and FileRuns trace the
summary to its original trials. The results folder contains the raw times
and the findings of a separate save and reopen test.

METHOD
One completed XLSX per task from SpreadsheetBench Verified.
{s['screened']['files']} files with {s['screened']['formulas']:,} saved formula answers met the structural screen.
{s['load']['files']} files matched on all three engines and qualified for the load test.
{s['edit']['files']} produced a checked change and reset. Each time is a median of per-file
medians from {results['protocol']['repeats']} warm API trials per file and engine. The median load
file contained {s['load']['medianFormulas']} formulas. Calc includes local UNO calls. File decoding
and display are separate. Differences of a few microseconds are noisy.

These are independent measurements, separate from the original task score.
Saved values may be stale. No new Microsoft Excel session was used.
An open file can have formula or formatting differences.

CREDIT
Zeyao Ma et al., SpreadsheetBench, NeurIPS 2024.
Verified edition with Shortcut.ai. https://github.com/RUCKBReasoning/SpreadsheetBench
The original case metadata and our adaptation (selection, anonymized case
measurements, labels and counts) are under CC BY-SA 4.0.
https://creativecommons.org/licenses/by-sa/4.0/
Source archive SHA-256  {results['dataset']['sha256']}
Wasm SHA-256            {results['engines']['khartoum']['version']}
""".encode()


def bundle():
    yield 'Start here.txt',guide()
    yield 'Launch-post.txt',(FILMS/'Launch-post.txt').read_bytes()
    yield 'Launch-reply.txt',(FILMS/'Launch-reply.txt').read_bytes()
    for ext in ['.mp4','.vtt']:
        name=NAME+'-Short'+ext
        yield name,(FILMS/name).read_bytes()
    for name in ['Khartoum-Nocturne.wav','Khartoum-Nocturne.mp3']:
        yield name,(FILMS/name).read_bytes()
    for variant in ['', '-Vertical']:
        for ext in ['.mp4','-cover.png','.srt','.vtt']:
            filename=NAME+variant+ext
            origin=NAME+ext if ext in ['.srt','.vtt'] else filename
            yield filename,(FILMS/origin).read_bytes()
    for filename in ['report.html',NAME+'.khartoum',NAME+'.xlsx',
                     'results/verified.json','results/retention.json',
                     'results/browser.json','results/engines.json']:
        yield filename,(DATA/filename).read_bytes()


def write():
    OUT.parent.mkdir(parents=True,exist_ok=True)
    temp=OUT.with_suffix('.partial')
    checks={}
    with ZipFile(temp,'w') as z:
        def add(name,data):
            info=ZipInfo(name)
            info.external_attr=0o100644<<16
            store=name.endswith(('.mp4','.png','.xlsx'))
            z.writestr(info,data,ZIP_STORED if store else ZIP_DEFLATED)
        for name,data in bundle():
            if not data or name in checks:
                raise ValueError(name)
            checks[name]=sha256(data).hexdigest()
            add(name,data)
        add('SHA256SUMS',''.join(f'{digest}  {name}\n' for name,digest in checks.items()).encode())
    with ZipFile(temp) as z:
        if z.testzip() or set(z.namelist())!=set(checks)|{'SHA256SUMS'}:
            raise ValueError('Could not verify kit')
        for name,digest in checks.items():
            if sha256(z.read(name)).hexdigest()!=digest:
                raise ValueError(name)
    temp.replace(OUT)
    print(OUT,len(checks),'checked items',OUT.stat().st_size,'bytes')


if __name__=='__main__':
    write()

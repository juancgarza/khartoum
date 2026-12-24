"""Embed the common shell and licensed type in the offline workbook."""
from base64 import b64encode
from pathlib import Path
import json
import re
HERE = Path(__file__).resolve().parent

def theme_source():
    css=(HERE/'palette.css').read_text()
    def inline(match):
        path=HERE/match[1]
        return 'url("data:font/woff2;base64,' + b64encode(path.read_bytes()).decode() + '")'
    return re.sub(r'url\("(fonts/[^"]+\.woff2)"\)',inline,css)

def brand_source():
    svg = ''.join((HERE/file).read_text() for file in ('mark.svg','wordmark.svg'))
    return json.dumps(svg)

def font_licenses():
    return '\n'.join((HERE/'fonts'/file).read_text() for file in ('Anton-OFL.txt','OpenMono-OFL.txt'))

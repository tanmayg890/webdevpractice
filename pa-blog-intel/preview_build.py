#!/usr/bin/env python3
"""Simulate Apps Script include() to produce a standalone preview.html for local testing."""
import re, os
here = os.path.dirname(os.path.abspath(__file__))
def read(f): return open(os.path.join(here, f), encoding='utf-8').read()
index = read('Index.html')
def repl(m):
    name = m.group(1)
    return read(name + '.html')
out = re.sub(r"<\?!=\s*include\('([^']+)'\);?\s*\?>", repl, index)
open(os.path.join(here, 'preview.html'), 'w', encoding='utf-8').write(out)
print('preview.html bytes:', len(out))

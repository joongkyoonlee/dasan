"""Preserve the user's original source and generate an indexed slide catalog."""
import argparse
import hashlib
import json
from pathlib import Path
import shutil


def preserve(source, skill):
    dest = skill / 'assets' / 'source-reference.pptx'
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and dest.read_bytes() != source.read_bytes():
        raise ValueError('A different source-reference.pptx already exists; do not overwrite it')
    shutil.copy2(source, dest)
    inventory = json.loads((skill / 'references' / 'source' / 'inventory.json').read_text(encoding='utf-8'))
    families = {1:'cover', 2:'summary', 3:'strategy', 4:'summary', 5:'strategy', 6:'roadmap', 7:'compare', 8:'review', 9:'products',
                10:'summary', 11:'strategy', 12:'roadmap', 13:'compare', 14:'review', 15:'products', 16:'summary', 17:'strategy', 18:'roadmap', 19:'compare', 20:'review', 21:'products'}
    lines = ['# Original Slide Catalog', '', 'Private reference: original organization, names and figures remain here.', '',
             '| Slide | Family | Shapes | Tables | Charts | Layout |', '|---|---|---:|---:|---:|---|']
    for s in inventory['slides']:
        lines.append(f"| {s['number']} | {families[s['number']]} | {len(s['shapes'])} | {len(s['tables'])} | {len(s['charts'])} | {Path(s['layout']).name} |")
    lines += ['', '## Provenance', '', f"SHA-256: `{hashlib.sha256(dest.read_bytes()).hexdigest()}`", '',
              'Source is an unmodified byte-for-byte copy. Use only as private reference or explicit same-company template reuse. Generated JSON-mode decks do not read this file.']
    (skill / 'references' / 'slide-catalog.md').write_text('\n'.join(lines), encoding='utf-8')
    print(f'Preserved original: {dest}')


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', type=Path)
    ap.add_argument('skill', type=Path)
    args = ap.parse_args()
    preserve(args.source.resolve(), args.skill.resolve())

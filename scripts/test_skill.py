"""Small deterministic regression suite for both supported skill modes."""
import json
from pathlib import Path
import tempfile

from deck import build
from qa import inspect
from reuse import reuse


def main():
    skill = Path(__file__).resolve().parent.parent
    sample = json.loads((skill / 'examples' / 'sample.json').read_text(encoding='utf-8'))
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        generated = folder / 'generated.pptx'
        build(sample, generated, skill / 'examples')
        report = inspect(generated)
        assert report['passed'], report['errors']
        assert report['slide_count'] == 7
        assert report['native_tables'] == 4
        assert len(report['native_charts']) == 3
        combo = next(c for c in report['native_charts'] if 'lineChart' in c['plots'])
        assert combo['plots'] == ['barChart', 'lineChart'], combo
        assert combo['series'] == 3
        selected = folder / 'selected.pptx'
        reuse(skill / 'assets' / 'source-reference.pptx', selected, [1, 2, 3, 6, 7, 8, 9, 13])
        report = inspect(selected)
        assert report['passed'], report['errors']
        assert report['slide_count'] == 8
        assert len(report['native_charts']) == 5
        assert report['native_tables'] == 6
        assert not any('External dependency' in x for x in report['errors'])
    print('PASS: generator and exact-reuse regression suite')


if __name__ == '__main__':
    main()

"""Check both native shapes and the audit of legacy divider rules."""
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'skills' /
                       'research-journal-club' / 'scripts'))
import audit
import deck
import journal


class FigureSpacing(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.path = self.base / 'example.pptx'
        Image.new('RGB', (600, 400), 'silver').save(self.base / 'plot.png')

    def build(self, layout):
        item = dict(layout=layout, title='组间比较', source='Example figure',
                    images=[dict(file='plot.png', alt='实验组和对照组')],
                    points=[['a　两组结果相近', '两组均有完整记录。']],
                    notes='先看两组的测量结果。')
        if layout == 'result':
            item.update(section='Result 1', figure=1)
        self.plan = dict(slides=[item])
        self.talk = deck.Talk(self.plan, self.base)
        self.talk.page(1, item)

    def findings(self):
        self.talk.prs.save(self.path)
        return audit.audit(self.path, self.plan, plan_dir=self.base)['findings']

    def test_gutter_has_no_rule(self):
        for layout in ('result', 'support', 'interpretation'):
            with self.subTest(layout=layout):
                self.build(layout)
                self.assertEqual(self.findings(), [])
                slide = Presentation(self.path).slides[0]
                self.assertFalse(any(s.name.startswith('jc.rule.') for s in slide.shapes))
                right = next(s.left for s in slide.shapes if s.name == 'jc.body0')
                picture = next(s for s in slide.shapes if s.name.startswith('jc.fig.'))
                self.assertLess(picture.left + picture.width, right)

    def test_detect_old_divider_only(self):
        for layout in ('result', 'support', 'interpretation'):
            with self.subTest(layout=layout):
                self.build(layout)
                journal.divider(self.talk, .45, 5.69, .056, .94)
                journal.divider(self.talk, .43, 2.06, 12.4, .007)
                x = 5.59 if layout == 'interpretation' else 9.4
                journal.divider(self.talk, x, .94, .012, 5.88)
                found = [f for f in self.findings() if f['code'] == 'figure_text_divider']
                self.assertEqual(len(found), 1)
                self.assertEqual(found[0]['severity'], 'high')
                self.assertEqual([f['code'] for f in audit.audit(self.path)['findings']
                                  if f['code'] == 'figure_text_divider'], ['figure_text_divider'])


if __name__ == '__main__':
    unittest.main()

"""Run with python -m unittest discover -s tests from the repository root."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'skills' /
                       'research-journal-club' / 'scripts'))
from deck import Talk


def page(**updates):
    spec = dict(layout='rationale', section='背景', title='研究依据',
                points=[['先例', '一个观察。']], topic='研究问题',
                question='为什么会出现这种差异？', source='Example', notes='试讲')
    spec.update(updates)
    return spec


def render(spec):
    talk = Talk({'slides': [spec], 'font': 'CJK-width-fallback-test'}, Path('.'))
    talk.page(1, spec)
    return {s.name: s for s in talk.prs.slides[0].shapes}


class TestLayout(unittest.TestCase):
    def test_short_and_dense(self):
        for n in (1, 3, 4, 5):
            with self.subTest(n=n):
                shapes = render(page(points=[['先例', '观察。']] * n))
                rows = [shapes[f'jc.body{i}'] for i in range(n)]
                self.assertEqual(len({s.height for s in rows}), 1)
                self.assertLess(rows[-1].top + rows[-1].height, shapes['jc.question'].top)

    def test_long_paragraph_borrows_space_without_shrinking(self):
        shapes = render(page(points=[['甲', '文' * 185]] + [['乙', '短句。']] * 3, body_pt=14))
        body = shapes['jc.body0']
        self.assertGreater(body.height, shapes['jc.body1'].height)
        self.assertAlmostEqual(body.text_frame.paragraphs[0].runs[0].font.size.pt, 14)
        for i in range(3):
            row = shapes[f'jc.body{i}']
            self.assertLess(row.top + row.height, shapes[f'jc.body{i+1}'].top)

    def test_question_can_be_saved_for_later(self):
        spec = page()
        standard = render(spec)
        del spec['question']
        with self.assertRaises(ValueError):
            render(spec)
        del spec['topic']
        expanded = render(spec)
        self.assertNotIn('jc.question', expanded)
        self.assertGreater(expanded['jc.body0'].height, standard['jc.body0'].height)

    def test_rejects_empty_and_overfull_pages(self):
        for bad in ([], [['x']], [['x', ' ']], [['x', '文' * 1200]]):
            with self.subTest(bad=str(bad)[:15]), self.assertRaises(ValueError):
                render(page(points=bad))

    def test_discussion_uses_actual_height(self):
        spec = page(layout='interpretation', points=[['要点', '证据。']] * 6)
        self.assertIn('jc.body5', render(spec))
        with self.assertRaises(ValueError):
            render(dict(spec, points=spec['points'] * 3))

    def test_default_can_fit_before_splitting(self):
        spec = page(points=[['先例', '文' * 135] for _ in range(4)])
        shapes = render(spec)
        self.assertLess(shapes['jc.body0'].text_frame.paragraphs[0].runs[0].font.size.pt, 15.4)
        with self.assertRaises(ValueError):
            render(dict(spec, body_pt=15.4))

    def test_two_step_design(self):
        steps = [['图一', '比较', '比较两组。'], ['图二', '验证', '复核结论。']]
        spec = page(layout='study', steps=steps, caption='研究设计',
                    drawing=[[i, 'dot', [-.2, .2, .4, .4], '007469'] for i in range(2)])
        self.assertIn('jc.vector.flow0', render(spec))


if __name__ == '__main__':
    unittest.main()

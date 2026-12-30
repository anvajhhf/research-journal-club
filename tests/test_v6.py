"""Regression tests for the editable study map and evidence-linked result pages."""
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'skills' /
                       'research-journal-club' / 'scripts'))
import audit
import deck
import journal


class TestJournalPages(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.path = self.base / 'sample.pptx'
        # Synthetic image fixtures, independent of any particular publisher or paper.
        Image.new('RGB', (480, 120), 'navy').save(self.base / 'mark.png')
        Image.new('RGB', (1200, 800), 'gray').save(self.base / 'panel.png')
        common = dict(source='Example paper, page 12', notes='先看两组的差别。')
        self.cover = dict(common, layout='profiles', title='An example', subtitle='示例',
                          masthead={'file': 'mark.png', 'alt': '示例刊名'},
                          journal='2025', authors='A. Author, B. Author*',
                          profiles=[['B. Author', '通讯作者', '研究方向为统计学。']])
        self.design = dict(common, layout='study', title='研究设计', route=[
            ['比较', '图 1', '是否存在差异？', '比较两组平均值。'],
            ['复核', '图 2', '结果可重复吗？', '以独立样本复核。']])
        self.result = dict(common, layout='result', title='两组的平均值',
                           section='Result 1', figure=1, lead='甲组均值更高。',
                           on_slide=['甲组均值更高。'], images=['panel.png'],
                           points=[['A 分组', '两组样本量相同。'], ['B 均值', '甲组为 6，乙组为 4。']])

    def render(self, spec):
        self.plan = dict(slides=[spec], font='CJK-width-fallback-test')
        self.talk = deck.Talk(self.plan, self.base)
        self.talk.page(1, spec)
        self.slide = self.talk.prs.slides[0]
        return {s.name: s for s in self.slide.shapes}

    def check(self, *expected):
        self.talk.prs.save(self.path)
        report = audit.audit(self.path, self.plan, plan_dir=self.base)
        if not expected:
            self.assertEqual(report['findings'], [])
        else:
            codes = {i['code'] for i in report['findings'] if i['severity'] == 'high'}
            self.assertTrue(set(expected) <= codes, report['findings'])
        return report['slides'][0]

    def test_match_masthead_bytes_and_position(self):
        shapes = self.render(self.cover)
        self.assertNotIn('jc.section', shapes)
        self.assertLess(shapes['jc.masthead'].top + shapes['jc.masthead'].height,
                        shapes['jc.title'].top)
        self.assertEqual(self.check()['images_matched'], 1)
        Image.new('RGB', (480, 120), 'red').save(self.base / 'mark.png')
        self.check('image_mismatch')
        shapes['jc.masthead'].name = 'other'
        self.check('missing_masthead')

    def test_reject_invalid_cover_combinations(self):
        for change in [dict(section='Title'), dict(images=['panel.png']),
                       dict(profiles=[]), dict(profiles=self.cover['profiles'] * 4)]:
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.render(dict(self.cover, **change))

    def test_route_is_editable_and_checked(self):
        shapes = self.render(self.design)
        self.check()
        for i, row in enumerate(self.design['route']):
            for name, value in zip(('stage', 'ref', 'ask', 'stepbody'), row):
                self.assertEqual(shapes[f'jc.{name}{i}'].text, value)
        shapes['jc.ask0'].text_frame.paragraphs[0].runs[0].text = '另一问题？'
        shapes['jc.vector.link0'].name = 'other'
        self.check('text_mismatch', 'route')

    def test_reject_malformed_and_overfull_routes(self):
        row = self.design['route'][0]
        for route in [[], [row], [row] * 7, [row, row[:3]], [row, row[:3] + [' ']],
                      [row, row[:3] + ['文' * 2000]]]:
            with self.subTest(rows=len(route)), self.assertRaises(ValueError):
                self.render(dict(self.design, route=route))
        with self.assertRaises(ValueError):
            self.render(dict(self.design, images=['panel.png']))

    def test_summary_before_or_after_panels(self):
        for after in (False, True):
            with self.subTest(after=after):
                shapes = self.render(dict(self.result, lead_after=after))
                lead = shapes['jc.lead']
                self.assertEqual(lead.text, self.result['lead'])
                a, b = (shapes['jc.body1'], lead) if after else (lead, shapes['jc.key0'])
                self.assertLess(a.top + a.height, b.top)
                self.assertEqual(self.check()['images_matched'], 1)
                lead.top = shapes['jc.body0'].top
                self.check('evidence_overlap')

    def test_reject_invalid_summaries(self):
        for change in [dict(lead=' '), dict(lead='文' * 1000), dict(lead_pt=9)]:
            with self.assertRaises(ValueError):
                self.render(dict(self.result, **change))

    def test_notes_cannot_replace_the_summary(self):
        shapes = self.render(dict(self.result, notes=self.result['lead']))
        self.check()
        shapes['jc.lead'].text_frame.paragraphs[0].runs[0].text = '甲组均值较低。'
        self.check('notes_only', 'text_mismatch')

    def test_strip_legacy_metadata_and_detect_reinsertion(self):
        spoken = '图 1A 显示两组样本量相同。'
        meta = ['原文小节　Group comparison', 'Fig. 1A–B　样本量和平均值',
                '主讲　2 分至 3 分', '资料定位　图 1（第 12 页）',
                '文献出处　Example', '© Example', 'doi:10.0000/example',
                self.result['source']]
        self.render(dict(self.result, notes='\n'.join(meta + [spoken])))
        frame = self.slide.notes_slide.notes_text_frame
        self.assertEqual(frame.text, spoken)
        self.check()
        frame.text += '\n' + meta[2]
        self.check('notes_metadata')

    def test_evidence_stays_in_the_plan(self):
        self.render(dict(self.result, refs=['Fig. 1']))
        self.plan['evidence'] = [dict(ref='Fig. 1', status='verified', pages=[1],
                                      source=self.result['source'], files=['panel.png'])]
        journal.check_evidence(self.plan)
        self.check()
        self.assertEqual(self.slide.notes_slide.notes_text_frame.text, self.result['notes'])
        self.plan['slides'][0]['refs'] = ['Fig. 1', 'Fig. 2']
        with self.assertRaises(ValueError):
            journal.check_evidence(self.plan)


if __name__ == '__main__':
    unittest.main()

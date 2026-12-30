"""Test self-contained pages and source-free speaker notes in generated decks."""
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'skills' /
                       'research-journal-club' / 'scripts'))
import audit
import deck
import journal


class TestSelfRead(unittest.TestCase):
    def test_visible_sentences_and_values(self):
        matches = journal.visible_match
        self.assertTrue(matches('受试者分组。存在关联。', '存在关联。', True))
        self.assertFalse(matches('不存在关联。', '存在关联。', True))
        self.assertFalse(matches('118/24。', '18/24', False))
        self.assertFalse(matches('5.5%', '5%', False))
        self.assertTrue(matches('18 / 24 人。', '18/24', False))

    def test_numbers_do_not_split(self):
        for text in ['HR 0.85', 'P < 0.05', 'n = 3', '8,500', '8.1×10⁵', '800 mm³']:
            with self.subTest(text=text):
                self.assertEqual(journal.TOKEN.findall(text), [text])
                self.assertIn(text, deck.wrap('甲甲甲' + text, 4))

    def test_legacy_brackets(self):
        for capacity in range(6, 17):
            lines = deck.wrap('主要比较未达显著性（HR 0.85）。', capacity)
            self.assertIn('（HR 0.85）', '\n'.join(lines))

    def test_punctuation_stays_with_a_statistic(self):
        face = type('Text', (), {'font': 'CJK-width-fallback-test'})()
        text = '表面蛋白的相对表达没有显著差异（n = 3）。两组的效应相近。'
        for width in range(21, 39):
            lines = journal.lines(face, text, width/10, 10.5)
            self.assertTrue(all(not line.startswith(('）', '。')) for line in lines))
            self.assertIn('（n = 3）。', '\n'.join(lines))

    def test_source_boundary_and_idempotence(self):
        spec = dict(notes='先看两组曲线。\n\n文献出处　Fig. 10\nFig. 1', source='Fig. 1')
        notes = journal.speaker_notes(spec)
        self.assertEqual('先看两组曲线。', notes)
        self.assertEqual(notes, journal.speaker_notes(dict(spec, notes=notes)))
        self.assertFalse(audit.cites('Fig. 1', 'Fig. 1B'))

    def test_read_actual_slide(self):
        item = dict(layout='discussion', section='讨论', title='分组与推断',
                    rows=[['分组', '存在关联。'], ['局限', '样本量有限。']],
                    notes='存在关联。不能作因果推断。', source='Fig. 2',
                    on_slide=['存在关联。'])
        plan = dict(slides=[item], running='Paper reference')
        with TemporaryDirectory() as d:
            path = Path(d) / 'test.pptx'
            talk = deck.Talk(plan, Path(d))
            talk.page(1, item)
            talk.prs.save(path)
            slide = talk.prs.slides[0]
            for shape in slide.shapes:
                if shape.has_text_frame:
                    self.assertNotIn('Fig. 2', shape.text)
                    self.assertNotIn(plan['running'], shape.text)
            self.assertEqual(item['notes'], slide.notes_slide.notes_text_frame.text)
            self.assertFalse(audit.audit(path, plan)['findings'])
            for claim, code in [('不能作因果推断。', 'notes_only'), ('样本未匹配。', 'missing_visible')]:
                item['on_slide'] = [claim]
                issues = audit.audit(path, plan)['findings']
                self.assertTrue(any(i['code'] == code and i['severity'] == 'high' for i in issues))


if __name__ == '__main__':
    unittest.main()

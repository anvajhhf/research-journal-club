"""Exercise study diagrams with synthetic art and inspect the saved slides."""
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


class TestStudyFlow(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.path = self.base / 'study.pptx'
        # Two stages use different regions of the same source image.
        art = Image.new('RGB', (1200, 600), 'navy')
        art.paste('orange', (600, 0, 1200, 600))
        art.save(self.base / 'pair.png')
        Image.new('RGB', (600, 600), 'silver').save(self.base / 'single.png')
        self.images = [
            dict(file='pair.png', alt='初始样本', crop=[0, 0, .5, 1]),
            dict(file='pair.png', alt='分析样本', crop=[.5, 0, 1, 1]),
            dict(file='single.png'),
            dict(file='single.png', crop=[.1, .2, .9, .8]),
        ]
        self.flow = dict(
            context=['观察', '两组的评分不同。'],
            stages=[['收集', '登记样本'], ['筛选', '保留完整记录'],
                    ['分组', '按年龄划分'], ['比较', '计算差值']],
            branches=[['组间差异', '全部样本', '比较平均分。'],
                      ['复核', '配对样本', '比较配对差值。']],
            weights=[3, 2])
        self.item = dict(layout='study', section='Study Design', title='分组与比较',
                         source='Example study', notes='先比较均值，再看配对差异。',
                         flow=self.flow, images=self.images)

    def render(self, **changes):
        item = dict(self.item, **changes)
        self.plan = dict(slides=[item], font='CJK-width-fallback-test')
        talk = deck.Talk(self.plan, self.base)
        talk.page(1, item)
        talk.prs.save(self.path)
        self.prs = Presentation(self.path)
        self.slide = self.prs.slides[0]
        return {s.name.removeprefix('jc.flow.'): s for s in self.slide.shapes}

    def check(self, damaged=False):
        self.prs.save(self.path)
        report = audit.audit(self.path, self.plan, plan_dir=self.base)
        if damaged:
            self.assertGreater(report['high_count'], 0, report['findings'])
        else:
            self.assertEqual(report['findings'], [])
        return report['slides'][0]

    def test_editable_text_and_ordered_crops(self):
        objects = self.render()
        self.assertEqual(self.check()['images_matched'], 4)
        self.assertEqual(self.slide.notes_slide.notes_text_frame.text, self.item['notes'])
        for rows, fields in [('stages', ('head', 'detail')),
                             ('branches', ('branch', 'model', 'body'))]:
            for index, row in enumerate(self.flow[rows]):
                for key, value in zip(fields, row):
                    self.assertEqual(objects[key + str(index)].text, value)
        for i, spec in enumerate(self.images):
            picture = objects[f'image{i}']
            self.assertEqual(picture.image.blob, (self.base / spec['file']).read_bytes())
            left, top, right, bottom = spec.get('crop', [0, 0, 1, 1])
            for actual, expected in zip(
                    (picture.crop_left, picture.crop_top, picture.crop_right, picture.crop_bottom),
                    (left, top, 1 - right, 1 - bottom)):
                self.assertAlmostEqual(actual, expected, places=4)

    def test_other_stage_and_branch_counts_without_context(self):
        branches = self.flow['branches'] + [['随访', '随访样本', '比较变化量。']]
        for n, m in [(2, 1), (3, 3)]:
            with self.subTest(stages=n, branches=m):
                flow = dict(stages=self.flow['stages'][:n], branches=branches[:m])
                self.render(flow=flow, images=self.images[:n])
                self.assertEqual(self.check()['images_matched'], n)

    def test_grouped_art_has_two_independently_checked_crops(self):
        flow = dict(self.flow, stages=self.flow['stages'][:2])
        images = [dict(self.images[0], stage=1, box=[1.9, 1.8, 1.5, 1.5]),
                  dict(self.images[1], stage=1, box=[3.5, 1.8, 1.5, 1.5]),
                  dict(self.images[2], stage=2)]
        shapes = self.render(flow=flow, images=images)
        self.assertEqual(self.check()['images_matched'], 3)
        self.assertEqual(len(shapes['cluster0'].shapes), 2)
        shapes['cluster0'].shapes[1].crop_left = .4
        self.check(damaged=True)

    def test_reject_unpositioned_or_unordered_composite_art(self):
        for stages in [(1, 1, 2, 3, 4), (1, 3, 2, 4), (0, 2, 3, 4)]:
            images = [dict(self.images[0], stage=i) for i in stages]
            with self.subTest(stages=stages), self.assertRaises(ValueError):
                self.render(images=images)

    def test_detect_deleted_connectors(self):
        for name in ['next0', 'edge0']:
            with self.subTest(name=name):
                el = self.render()[name]._element
                el.getparent().remove(el)
                self.check(damaged=True)

    def test_detect_changed_crop_with_unchanged_source_bytes(self):
        image = self.render()['image0']
        image.crop_left, image.crop_right = .5, 0
        self.check(damaged=True)

    def test_detect_misplaced_or_changed_text(self):
        for name in ['head0', 'detail0', 'branch0', 'model0', 'body0']:
            with self.subTest(name=name):
                shapes = self.render()
                shapes[name].text_frame.paragraphs[0].runs[0].text = shapes[name[:-1] + '1'].text
                self.check(damaged=True)

    def test_reject_other_layout_fields(self):
        for key in ['route', 'steps', 'drawing', 'labels', 'caption', 'topic']:
            with self.subTest(key=key), self.assertRaises(ValueError):
                self.render(**{key: [['额外字段']]})

    def test_reject_incomplete_flow_or_bad_weights(self):
        stages, branches = self.flow['stages'], self.flow['branches']
        for change in [dict(stages=stages[:1]), dict(stages=stages * 2),
                       dict(stages=[['标题']] + stages[1:]), dict(branches=[]),
                       dict(branches=branches * 2), dict(branches=[branches[0], ['组', '样本', ' ']]),
                       dict(context=['缺少说明']), dict(weights=[1]), dict(weights=[1, 0]),
                       dict(weights=[-1, 2])]:
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.render(flow=dict(self.flow, **change))

    def test_reject_missing_art_or_invalid_crop(self):
        with self.assertRaises(ValueError):
            self.render(images=self.images[:-1])
        for crop in [[0, 0, 1], [-.1, 0, 1, 1], [0, 0, 1, 1.1],
                     [.2, .1, .2, .6], [0, .8, 1, .2]]:
            with self.subTest(crop=crop), self.assertRaises(ValueError):
                self.render(images=[dict(self.images[0], crop=crop)] + self.images[1:])


if __name__ == '__main__':
    unittest.main()

import test from 'node:test';
import assert from 'node:assert/strict';
import { checkPanels } from '../skills/research-journal-club/scripts/check-panels.mjs';

function fixture() {
  return {
    evidence: [
      {ref:'Fig. 2', status:'verified', files:['ab.png', 'c.png', 'full.png'], pages:[1,2,3], panels:['a','b','c']},
      {ref:'Extended Data Fig. 1', status:'verified', files:['control.png'], pages:[2], panels:['a']}
    ],
    slides: [
      {layout:'result', section:'Result 2', figure:2,
        images:[{file:'ab.png', panels:['a','b'], must_show:['18/24']}],
        points:[['a、b', '18 / 24 人符合判定标准。']]},
      {layout:'result', section:'Result 2（续）', figure:2,
        images:[{file:'c.png', panels:['c'], must_show:['9/12']},
                {file:'control.png', panels:['a'], must_show:['5%']}],
        points:[['c', '复测阳性 9/12。']], labels:[{text:'对照 5%'}]},
      {layout:'support', images:[{file:'full.png'}]}
    ]
  };
}

test('split pages, independent supplements and unmarked full figure', () => {
  const report = checkPanels(fixture());
  assert.deepEqual(report.map(x => [x.panel, x.page]), [['a',1],['b',1],['c',2],['a',2]]);
});

test('legacy plans are skipped', () => {
  assert.deepEqual(checkPanels({slides:[{images:['original.png']}]}), []);
});

test('a study diagram can introduce a panel', () => {
  const p = fixture();
  p.slides[0] = {layout:'study', images:p.slides[0].images, labels:[{text:'18/24'}]};
  assert.equal(checkPanels(p).length, 4);
});

for (const [title, mutate, reason] of [
  ['missing panel', p => p.slides[0].images[0].panels.pop(), /missing panels b/],
  ['repeated panel', p => p.slides[1].images[0].panels.push('a'), /duplicate/],
  ['wrong figure', p => p.slides[1].figure = 3, /expected Fig/],
  ['obsolete page number', p => p.evidence[1].pages = [1], /files and pages/],
  ['appendix substituted', p => p.slides[1].layout = 'support', /main slide/],
  ['unverified source', p => p.evidence[1].status = 'missing', /Invalid source/],
  ['unbound image', p => p.slides[1].images[0].file = 'different.png', /files and pages/],
  ['ambiguous file', p => p.evidence[1].files.push('ab.png'), /Ambiguous/],
  ['only in notes', p => {p.slides[1].points = []; p.slides[1].notes = '9/12';}, /missing visible/],
  ['partial rate', p => p.slides[1].labels[0].text = '15%', /missing visible/],
  ['changed denominator', p => p.slides[1].points[0][1] = '9/120', /missing visible/],
  ['changed numerator', p => p.slides[1].points[0][1] = '19/12', /missing visible/]
]) {
  test(title, () => {
    const plan = fixture();
    mutate(plan);
    assert.throws(() => checkPanels(plan), reason);
  });
}

function grouped() {
  return {slides:[{
    layout:'result', figure:4, section:'Result 4',
    points:[
      ['c、d　既往放疗者淋巴细胞较少，应答较弱','未放疗者和既往放疗者的应答峰值中位数分别为基线的 58 倍和 15 倍。'],
      ['e　强应答患者比例','未放疗组有 88.4%，既往放疗组有 61.9%。既往放疗者中强应答患者比例较低。']
    ],
    panel_groups:[
      {ref:'Fig. 4',panels:['c','d'],finding:'既往放疗者淋巴细胞较少，应答较弱',values:['58 倍','15 倍']},
      {ref:'Fig. 4',panels:['e'],finding:'既往放疗者中强应答患者比例较低。',values:['88.4%','61.9%']}
    ],
    notes:'未放疗组为 61/69，既往放疗组为 13/21。', notes_only_values:['61/69','13/21']
  }]};
}

test('check group findings, exact readings, and notes without requiring split pages', () => {
  assert.deepEqual(checkPanels(grouped()), []);
});

test('separate figure sources and appendix reuse are valid', () => {
  const p = grouped();
  p.slides[0].panel_groups[1] = {ref:'Fig. S4', panels:['d'], finding:'既往放疗者中强应答患者比例较低'};
  p.slides[0].points[1][0] = '补图 4d　既往放疗者中强应答患者比例较低';
  p.slides.push({...p.slides[0], layout:'support'});
  assert.deepEqual(checkPanels(p), []);
});

test('coverage of an image is insufficient without a corresponding annotation', () => {
  const p = fixture();
  p.slides[0].panel_groups = [{ref:'Fig. 2',panels:['a'],finding:'18 / 24 人符合判定标准。'}];
  assert.throws(() => checkPanels(p), /no annotation for Fig. 2 b/);
  p.slides[0].panel_groups[0].panels.push('b');
  assert.equal(checkPanels(p).length, 4);
});

for (const [title, change, reason] of [
  ['repeated panel across groups', s => s.panel_groups[1].panels.push('D'), /duplicate annotation/],
  ['panel range as a single ID', s => s.panel_groups[0].panels = ['c–d'], /list panel letters separately/],
  ['unpaired point', s => s.panel_groups.pop(), /one panel_groups/],
  ['missing source', s => delete s.panel_groups[0].ref, /missing ref/],
  ['empty finding', s => s.panel_groups[0].finding = ' ', /group finding/],
  ['lead cannot substitute for a group', s => {s.lead = s.points[1][1]; s.points[1][1] = '88.4% 和 61.9%。';}, /group finding/],
  ['no positive substring in negative sentence', s => {s.panel_groups[0].finding = '应答增加。'; s.points[0][1] += '未发现应答增加。';}, /group finding/],
  ['rounded figure cannot replace text precision', s => s.points[1][1] = s.points[1][1].replace('88.4%','88%'), /group value/],
  ['prevent partial rate', s => s.points[1][1] = s.points[1][1].replace('88.4%','188.4%'), /group value/],
  ['wrong group', s => {s.points[0][1] += '61.9%。'; s.points[1][1] = s.points[1][1].replace('61.9%','62%');}, /group value/],
  ['missing spoken data', s => s.notes = '13/21。', /missing in notes/],
  ['no data leak in lead', s => s.lead = '未放疗组为 61 / 69。', /notes-only value/],
  ['no data leak beside a figure', s => s.labels = [{text:'13/21'}], /notes-only value/],
  ['no data leak in table', s => s.table = [['人数','61/69']], /notes-only value/],
  ['no data leak in body', s => s.points[0][1] += '13/21。', /notes-only value/]
]) {
  test(title, () => {
    const p = grouped();
    change(p.slides[0]);
    assert.throws(() => checkPanels(p), reason);
  });
}

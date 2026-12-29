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

import { readFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

// Optional preflight for split journal-club figures. Never edits the input.
function list(items, where) {
  if (!Array.isArray(items) || !items.length ||
      items.some(s => typeof s !== 'string' || !s.trim() || s.trim() !== s) ||
      new Set(items).size !== items.length) {
    throw Error(where + ' must be a nonempty list of unique, trimmed strings');
  }
  return items;
}

// Compare within one visible field. Do not join adjacent counts or consult notes.
function contains(field, required) {
  const normalize = s => String(s).normalize('NFKC').replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ');
  const text = normalize(field);
  const value = normalize(required);
  let index = text.indexOf(value);
  while (index !== -1) {
    const before = text.slice(0, index);
    const after = text.slice(index + value.length);
    const left = /^\d/.test(value) && /(?:[\d/+−-]|\d[.,])$/.test(before);
    const right = /\d$/.test(value) && /^(?:[\d/%]|[.,]\d)/.test(after);
    if (!left && !right) return true;
    index = text.indexOf(value, index + 1);
  }
  return false;
}

// Group annotations on one page. Main-figure coverage across pages is separate:
// an appendix may legitimately explain a panel that was shown earlier.
function checkAnnotations(slide, page, evidence) {
  const where = 'Slide ' + page;
  const {points = [], panel_groups: groups, notes_only_values: inNotes} = slide;
  if (inNotes !== undefined) {
    const fields = [slide.section, slide.title, slide.subtitle, slide.lead, slide.summary,
      slide.caption, slide.question, slide.topic, ...points.flat(), ...(slide.rows ?? []).flat(),
      ...(slide.table ?? []).flat(), ...(slide.labels ?? []).map(x => x.text),
      ...(slide.images ?? []).map(x => x.caption)].filter(x => typeof x === 'string');
    for (const value of list(inNotes, where + ' notes_only_values')) {
      if (fields.some(x => contains(x, value))) throw Error(where + ': notes-only value on slide ' + value);
      if (!contains(slide.notes ?? '', value)) throw Error(where + ': missing in notes ' + value);
    }
  }
  if (groups === undefined) return;
  if (!['result', 'support'].includes(slide.layout) || !Array.isArray(groups) ||
      !groups.length || groups.length !== points.length) {
    throw Error(where + ': provide one panel_groups entry per result/support point');
  }
  const seen = new Set();
  const norm = s => s.normalize('NFKC').toLowerCase().replace(/\s+/g, '');
  const id = (ref, panel) => JSON.stringify([norm(ref), norm(panel)]);
  const clean = s => s.trim().replace(/[。！？!?；;]+$/u, '').trim();
  for (const [i, group] of groups.entries()) {
    const label = where + ', group ' + (i + 1);
    const {ref, panels, finding, values} = group ?? {};
    if (typeof ref !== 'string' || !ref.trim() || ref !== ref.trim()) throw Error(label + ': missing ref');
    const source = evidence.find(row => row.ref === ref);
    if (evidence.length && (!source || source.status !== 'verified' || !source.pages?.includes(page))) {
      throw Error(label + ': check source and page for ' + ref);
    }
    for (const panel of list(panels, label + ' panels')) {
      if (/^[a-z](?:\s*[-–—、,，/]\s*[a-z])+$/i.test(panel)) {
        throw Error(label + ': list panel letters separately');
      }
      if (seen.has(id(ref, panel))) throw Error(label + ': duplicate annotation ' + ref + ' ' + panel);
      seen.add(id(ref, panel));
    }
    const [heading, body] = points[i];
    // Match the whole finding, not a positive substring inside a negative result.
    const claims = [heading, heading.split('　').slice(1).join('　'), ...body.split(/[。！？!?；;]/u)];
    if (typeof finding !== 'string' || !clean(finding) || !claims.some(c => clean(c) === clean(finding))) {
      throw Error(label + ': missing group finding');
    }
    if (values !== undefined) {
      for (const value of list(values, label + ' values')) {
        if (![heading, body].some(field => contains(field, value))) {
          throw Error(label + ': missing group value ' + value);
        }
      }
    }
  }
  for (const image of slide.images ?? []) {
    if (!image.panels) continue;
    const source = evidence.find(row => row.panels && row.files?.includes(image.file));
    if (!source) continue; // Image validation below reports unbound files.
    for (const panel of image.panels) {
      if (!seen.has(id(source.ref, panel))) throw Error(where + ': no annotation for ' + source.ref + ' ' + panel);
    }
  }
}

export function checkPanels(plan) {
  if (!Array.isArray(plan.slides) || !plan.slides.length) throw Error('Expected slides');
  const tracked = new Map();
  const sources = new Map();
  for (const row of plan.evidence ?? []) {
    if (row.panels === undefined) continue;
    const {ref, status, files, pages} = row;
    if (!ref || tracked.has(ref) || status !== 'verified' ||
        !Array.isArray(pages) || !pages.length ||
        pages.some(n => !Number.isInteger(n) || n < 1 || n > plan.slides.length)) {
      throw Error('Invalid source or page list: ' + ref);
    }
    const target = {ref, pages, pending: new Set(list(row.panels, ref))};
    tracked.set(ref, target);
    for (const f of list(files, ref + ' files')) {
      if (sources.has(f)) throw Error('Ambiguous source: ' + f);
      sources.set(f, target);
    }
  }
  const coverage = [];
  for (const [i, slide] of plan.slides.entries()) {
    const page = i + 1;
    checkAnnotations(slide, page, plan.evidence ?? []);
    for (const img of slide.images ?? []) {
      if (img.panels === undefined && img.must_show === undefined) continue;
      const source = sources.get(img.file);
      const where = 'Slide ' + page + ' / ' + img.file;
      if (!source || !source.pages.includes(page)) throw Error(where + ': check evidence.files and pages');
      if (!['study', 'result'].includes(slide.layout)) throw Error(where + ': use a main slide');
      const number = /^Fig\.\s*(\d+)$/i.exec(source.ref);
      if (slide.layout === 'result' && number && slide.figure !== Number(number[1])) {
        throw Error(where + ': expected ' + source.ref);
      }
      for (const panel of list(img.panels, where)) {
        if (!source.pending.delete(panel)) throw Error(where + ': duplicate or unexpected panel ' + panel);
        coverage.push({ref: source.ref, panel, page, file: img.file});
      }
      if (img.must_show !== undefined) {
        const fields = [...(slide.labels ?? []).map(l => l.text)];
        if (slide.layout === 'study' && slide.flow) {
          const {context = [], stages = [], branches = []} = slide.flow;
          fields.push(...context, ...stages.flat(), ...branches.flat());
        }
        if (slide.layout === 'result') fields.push(slide.lead, ...(slide.points ?? []).flat());
        for (const value of list(img.must_show, where + ' must_show')) {
          if (!fields.some(s => typeof s === 'string' && contains(s, value))) {
            throw Error(where + ': missing visible value ' + value);
          }
        }
      }
    }
  }
  for (const {ref, pending} of tracked.values()) {
    if (pending.size) throw Error(ref + ': missing panels ' + [...pending].join(', '));
  }
  return coverage;
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) {
  try {
    if (process.argv.length !== 3) throw Error('Usage: node check-panels.mjs plan.json');
    const plan = JSON.parse(readFileSync(process.argv[2], 'utf8').replace(/^\uFEFF/, ''));
    const coverage = checkPanels(plan);
    const groups = plan.slides.reduce((n, s) => n + (s.panel_groups?.length ?? 0), 0);
    const reserved = plan.slides.reduce((n, s) => n + (s.notes_only_values?.length ?? 0), 0);
    if (groups || reserved) console.error('Checked ' + groups + ' groups and ' + reserved + ' notes-only values.');
    if (!coverage.length) console.warn('No image panel declarations. Cross-page coverage was not checked.');
    else console.log(JSON.stringify(coverage, null, 2));
  } catch (error) {
    console.error('check-panels:', error.message);
    process.exitCode = 1;
  }
}

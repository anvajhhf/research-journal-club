// Offline preview of trusted, locally authored decks. Does not modify the PPTX.
import { existsSync } from 'node:fs';
import { mkdir, readdir, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL, fileURLToPath } from 'node:url';

function findRenderer() {
  const paths = [
    dirname(process.execPath), dirname(fileURLToPath(import.meta.url)),
    join(homedir(), '.cache', 'codex-runtimes', 'codex-primary-runtime', 'dependencies', 'node'),
  ];
  try {
    return createRequire(import.meta.url).resolve('@oai/artifact-tool', { paths });
  } catch {
    throw Error('Cannot locate @oai/artifact-tool. Use the bundled Codex Node runtime.');
  }
}

function registerFonts(entry) {
  if (process.platform !== 'win32' || !process.env.SystemRoot) return;
  try {
    // Windows may expose YaHei only under its Chinese family name.
    const { FontLibrary } = createRequire(entry)('skia-canvas');
    if (FontLibrary.has('Microsoft YaHei')) return;
    const files = ['msyh.ttc', 'msyhbd.ttc'].map(f => join(process.env.SystemRoot, 'Fonts', f));
    if (files.every(f => existsSync(f))) FontLibrary.use('Microsoft YaHei', files);
    else console.warn('YaHei not found. Check Chinese glyphs on every slide.');
  } catch (error) {
    console.warn('Font registration unavailable. Check font fallback:', error.message);
  }
}

async function preview(input, destination) {
  if (!input || !destination || !/\.pptx$/i.test(input) || process.argv.length !== 4) {
    throw Error('Usage: node render.mjs input.pptx output-directory');
  }
  const folder = resolve(destination);
  if (existsSync(folder) && (await readdir(folder)).some(f => /^slide-\d+\.png$/i.test(f))) {
    throw Error('Preview images already exist. Choose another output directory.');
  }
  const entry = findRenderer();
  registerFonts(entry);
  const { PresentationFile, FileBlob } = await import(pathToFileURL(entry).href);
  const pres = await PresentationFile.importPptx(await FileBlob.load(resolve(input)));
  const items = pres.slides.items ?? Array.from({length: pres.slides.count}, (_, i) => pres.slides.getItem(i));
  if (!items.length) throw Error('No slides found');
  await mkdir(folder, {recursive: true});
  let count = 0;
  for (const slide of items) {
    const image = await pres.export({slide, format: 'png', scale: 1});
    const bytes = Buffer.from(image.arrayBuffer ? await image.arrayBuffer() : image);
    if (bytes.length < 24 || bytes.readUInt32BE(0) !== 0x89504e47) throw Error('Invalid PNG on slide ' + (count+1));
    const filename = 'slide-' + String(++count).padStart(3, '0') + '.png';
    await writeFile(join(folder, filename), bytes, {flag: 'wx'});
    console.log(filename, bytes.readUInt32BE(16), 'x', bytes.readUInt32BE(20));
  }
  console.log(count, 'slides previewed with artifact-tool. Native PowerPoint rendering remains unverified.');
}

preview(process.argv[2], process.argv[3]).catch(error => {
  console.error('render.mjs:', error.message);
  process.exitCode = 1;
});

import { spawnSync } from 'node:child_process'
import { mkdirSync, realpathSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'

// node packages/checks/run/invented-files.mjs [--into <folder outside the repository>] [--small 10000]
// Makes ten sets of files of invented companies, each a model, a deck and a report that show the numbers of the model, and many small files. Our own engines write them all.
// The program that writes may read our code and its libraries and nothing else. The models in test-files are closed to it, so no word or number of them can come into these files.
const isInside = process.permission !== undefined, real = (path) => (isInside ? resolve(path) : realpathSync(path)), root = real(fileURLToPath(new URL('../../../', import.meta.url))), code = ['packages/core', 'packages/ooxml', 'packages/draw', 'packages/sheet', 'packages/deck', 'packages/doc', 'packages/checks/run', 'packages/checks/package.json', 'packages/checks/node_modules', 'node_modules'].map((path) => join(root, path))
const { values } = parseArgs({ options: { into: { type: 'string', default: join(tmpdir(), 'agent-office-invented') }, small: { type: 'string', default: '10000' } } }), small = Number(values.small)
function refuse(why) { console.log(why); process.exit(1) }
if (!Number.isSafeInteger(small) || small < 0) refuse('Say how many small files with a whole number: --small 10000')
function mustBeOutside(path) { if (!relative(root, path).startsWith('..')) refuse('Choose a folder outside the repository. These files do not belong in it') }
mustBeOutside(resolve(values.into))
if (!isInside) mkdirSync(resolve(values.into), { recursive: true })
const into = real(values.into)
mustBeOutside(into)

if (!isInside) {
  const allowed = [...new Set([...code, ...code.map(real), into])].flatMap((path) => [`--allow-fs-read=${path}`, `--allow-fs-read=${path}/*`])
  const { status } = spawnSync(process.execPath, ['--disable-warning=ExperimentalWarning', '--disable-warning=SecurityWarning', '--permission', ...allowed, `--allow-fs-write=${into}`, `--allow-fs-write=${into}/*`, fileURLToPath(import.meta.url), '--into', into, '--small', String(small)], { stdio: 'inherit' })
  process.exit(status ?? 1)
}
if (process.permission.has('fs.read', join(root, 'test-files')) || process.permission.has('fs.read', root)) refuse('This program may read the licensed models, so it makes nothing')

const { Address, ArtifactId, OpenArtifact } = await import('@office/core'), { deck, writeDeck } = await import('@office/deck'), { doc, writeDocument } = await import('@office/doc'), { sheet, valueAt, writeWorkbook } = await import('@office/sheet')
const { deckEdits, modelEdits, reportEdits } = await import('./example-files.mjs'), { companies } = await import('./invented-companies.data.mjs')
const now = '2026-12-18T00:00:00.000Z'
const kinds = {
  model: { type: sheet, ending: 'xlsx', write: (reader) => writeWorkbook(reader, { copy: 'full', now }) }, deck: { type: deck, ending: 'pptx', write: (reader) => writeDeck(reader) }, report: { type: doc, ending: 'docx', write: (reader) => writeDocument(reader) },
}
function made(kind, title, lists, linked = () => undefined) {
  let count = 0
  const { type, ending, write } = kinds[kind], file = new OpenArtifact(type, type.empty(title)), context = { ids: { next: () => (++count).toString(36).padStart(8, '0') }, author: 'u_invented', authorName: 'Nobody', now, linked, upload: () => undefined }
  for (const edits of lists) { const done = file.request(edits, context, { now, fresh: 'no' }); if ('refusal' in done) throw new Error(`${title}: ${done.refusal.message}`) }
  return { reader: file.reader, ending, bytes: write(file.reader).bytes }
}
const save = (folder, name, { ending, bytes }) => { mkdirSync(join(into, folder), { recursive: true }); writeFileSync(join(into, folder, `${name}.${ending}`), bytes) }
for (const its of companies) {
  const model = made('model', `${its.name} model`, modelEdits(its)), id = `a_${its.name.toLowerCase().replaceAll(/[^a-z]/g, '')}`
  const linked = (artifact, address) => { const value = artifact === id ? valueAt(model.reader, address) : undefined; return value === undefined ? undefined : { ...value, artifact: ArtifactId.parse(id), address: Address.parse(address), revision: 1 } }
  const others = { 'for the board': made('deck', `${its.name} for the board`, deckEdits(its, id), linked), report: made('report', `${its.name} report`, reportEdits(its, id), linked) }
  save(join('linked', its.name), 'model', model)
  for (const [name, file] of Object.entries(others)) save(join('linked', its.name), name, file)
  const links = Object.entries(others).flatMap(([file, { reader }]) => reader.margin.links.flatMap(({ at, artifact, address, shown }) => (artifact === id ? [{ file, at, address, shown: valueAt(model.reader, address)?.shown, says: shown }] : [])))
  writeFileSync(join(into, 'linked', its.name, 'links.json'), JSON.stringify(links, null, 1))
}
const words = ['Budget', 'Forecast', 'Payroll', 'Rent', 'Loan', 'Tax', 'Audit', 'Pension', 'Stock', 'Bids', 'Travel', 'Grants'], places = ['Lyon', 'Osaka', 'Tromsø', 'Bergen', 'Accra', 'Lima', 'Hanoi', 'Porto', 'Graz']
const smallFile = [
  (title, n) => made('model', title, [[{ edit: 'setCells', at: 'Sheet1!A1', values: [[title, 'Q1', 'Q2', 'Total'], ...[0, 1, 2].map((row) => [words[(n + row) % words.length], (n * 37 + row * 11) % 900, (n * 53 + row * 7) % 900, `=B${row + 2}+C${row + 2}`]), ['Sum', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)']] }]]),
  (title, n) => made('deck', title, [[{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title, texts: [`${words[(n * 5) % words.length]} in ${places[(n * 7) % places.length]}: ${(n * 61) % 990} thousand`] }]]),
  (title, n) => made('report', title, [[{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: title, named: 'Heading 1' }, { paragraph: `${words[(n * 5) % words.length]} in ${places[(n * 7) % places.length]} came to ${(n * 61) % 990} thousand.` }] }]]),
]
for (let n = 0; n < small; n++) {
  const title = `${words[n % words.length]} ${places[n % places.length]} ${String(n + 1).padStart(5, '0')}`
  save(join('small', String(Math.floor(n / 250)).padStart(3, '0')), title, smallFile[n % 3](title, n))
}
console.log(`${companies.length} linked sets and ${small} small files are in ${into}`)

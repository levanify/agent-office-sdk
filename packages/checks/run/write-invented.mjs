import { mkdirSync, readdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'

const root = fileURLToPath(new URL('../../../', import.meta.url))
for (const path of [root, join(root, 'test-files')]) {
  try {
    readdirSync(path)
    throw new Error('This program may read the licensed models, so it makes nothing')
  } catch (error) {
    if (path !== root && error.code === 'ENOENT') continue
    if (error.code !== 'EPERM' && error.code !== 'EACCES') throw error
  }
}
const { values } = parseArgs({ options: { into: { type: 'string' }, small: { type: 'string' } } })
const into = values.into,
  small = Number(values.small)
if (!into || !Number.isSafeInteger(small) || small < 0)
  throw new Error('Specify an output directory and a non-negative file count')

const { Address, ArtifactId, OpenArtifact } = await import('@office/core'),
  { deck, writeDeck } = await import('@office/deck'),
  { doc, writeDocument } = await import('@office/doc'),
  { sheet, valueAt, writeWorkbook } = await import('@office/sheet')
const { Schema } = await import('effect'),
  artifactId = Schema.decodeUnknownSync(ArtifactId),
  addressIn = Schema.decodeUnknownSync(Address)
const { deckEdits, modelEdits, reportEdits } = await import('./example-files.mjs'),
  { companies } = await import('./invented-companies.data.mjs')
const now = '2026-12-18T00:00:00.000Z'
const kinds = {
  model: { type: sheet, ending: 'xlsx', write: (reader) => writeWorkbook(reader, { copy: 'full', now }) },
  deck: { type: deck, ending: 'pptx', write: (reader) => writeDeck(reader) },
  report: { type: doc, ending: 'docx', write: (reader) => writeDocument(reader) },
}
function made(kind, title, lists, linked = () => undefined) {
  let count = 0
  const { type, ending, write } = kinds[kind],
    file = new OpenArtifact(type, type.empty(title)),
    context = {
      ids: { next: () => (++count).toString(36).padStart(8, '0') },
      author: 'u_invented',
      authorName: 'Nobody',
      now,
      linked,
      upload: () => undefined,
    }
  for (const edits of lists) {
    const done = file.request(edits, context, { now, fresh: 'no' })
    if ('refusal' in done) throw new Error(`${title}: ${done.refusal.message}`)
  }
  return { reader: file.reader, ending, bytes: write(file.reader).bytes }
}
const save = (folder, name, { ending, bytes }) => {
  mkdirSync(join(into, folder), { recursive: true })
  writeFileSync(join(into, folder, `${name}.${ending}`), bytes)
}
for (const its of companies) {
  const model = made('model', `${its.name} model`, modelEdits(its)),
    id = `a_${its.name.toLowerCase().replaceAll(/[^a-z]/g, '')}`
  const linked = (artifact, address) => {
    const value = artifact === id ? valueAt(model.reader, address) : undefined
    return value === undefined
      ? undefined
      : { ...value, artifact: artifactId(id), address: addressIn(address), revision: 1 }
  }
  const others = {
    'for the board': made('deck', `${its.name} for the board`, deckEdits(its, id), linked),
    report: made('report', `${its.name} report`, reportEdits(its, id), linked),
  }
  save(join('linked', its.name), 'model', model)
  for (const [name, file] of Object.entries(others)) save(join('linked', its.name), name, file)
  const links = Object.entries(others).flatMap(([file, { reader }]) =>
    reader.margin.links.flatMap(({ at, artifact, address, shown }) =>
      artifact === id ? [{ file, at, address, shown: valueAt(model.reader, address)?.shown, says: shown }] : [],
    ),
  )
  writeFileSync(join(into, 'linked', its.name, 'links.json'), JSON.stringify(links, null, 1))
}
const words = [
    'Budget',
    'Forecast',
    'Payroll',
    'Rent',
    'Loan',
    'Tax',
    'Audit',
    'Pension',
    'Stock',
    'Bids',
    'Travel',
    'Grants',
  ],
  places = ['Lyon', 'Osaka', 'Tromsø', 'Bergen', 'Accra', 'Lima', 'Hanoi', 'Porto', 'Graz']
const smallFile = [
  (title, n) =>
    made('model', title, [
      [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [title, 'Q1', 'Q2', 'Total'],
            ...[0, 1, 2].map((row) => [
              words[(n + row) % words.length],
              (n * 37 + row * 11) % 900,
              (n * 53 + row * 7) % 900,
              `=B${row + 2}+C${row + 2}`,
            ]),
            ['Sum', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'],
          ],
        },
      ],
    ]),
  (title, n) =>
    made('deck', title, [
      [
        {
          edit: 'addSlide',
          layout: 'Title and Content',
          where: 'end',
          title,
          texts: [`${words[(n * 5) % words.length]} in ${places[(n * 7) % places.length]}: ${(n * 61) % 990} thousand`],
        },
      ],
    ]),
  (title, n) =>
    made('report', title, [
      [
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [
            { paragraph: title, named: 'Heading 1' },
            {
              paragraph: `${words[(n * 5) % words.length]} in ${places[(n * 7) % places.length]} came to ${(n * 61) % 990} thousand.`,
            },
          ],
        },
      ],
    ]),
]
for (let n = 0; n < small; n++) {
  const title = `${words[n % words.length]} ${places[n % places.length]} ${String(n + 1).padStart(5, '0')}`
  save(join('small', String(Math.floor(n / 250)).padStart(3, '0')), title, smallFile[n % 3](title, n))
}
console.log(`${companies.length} linked sets and ${small} small files are in ${into}`)

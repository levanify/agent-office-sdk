// Correct use. If this stops compiling, the types have become too strict to work with.
import { Schema } from 'effect'
import { Amount, ArtifactId, Position, Revision, UserText, createOffice } from './core.ts'
import { TextBoxId, changeChart, makeChart, makePie, makeScatter, readChart, writeChart, type Series } from './draw.ts'
import { sheet } from './sheet.ts'
import { whiteboard, NoteId } from './whiteboard.ts'
import { open, type Handlers, type Role, type SignedIn } from './server.ts'

const read = Schema.decodeUnknownSync
const office = createOffice({ types: { sheet, whiteboard } }), base = read(Revision)(7)
const model = await office.open('sheet', read(ArtifactId)('a_1'))
model?.edit(base, [{ edit: 'insertRows', before: read(Position)(14), count: 2 }])
const board = await office.open('whiteboard', read(ArtifactId)('a_2'))
board?.edit(base, [
  { edit: 'setNoteColour', note: read(NoteId)('n_1'), colour: 'pink' },
  { edit: 'setText', box: read(TextBoxId)('t_1'), text: read(UserText)('Plan') },
])

const series: Series = { name: read(UserText)('Sales'), points: [read(Amount)(1), null] }
const chart = makeChart([{ kind: 'bar', axes: 'primary', series: [series] }, { kind: 'line', axes: 'secondary', series: [series] }])
if (!('refused' in chart)) { writeChart(chart); const { plan } = readChart(chart); if (plan.kind === 'axes') changeChart(chart, plan.groups) }
const dot = (x: number, y: number) => ({ x: read(Amount)(x), y: read(Amount)(y) })
const dots = makeScatter([{ name: series.name, points: [dot(1, 2), dot(3, 4)] }, { name: series.name, points: [dot(1, 2)] }])
writeChart(dots)
writeChart(makePie(series))

export const handlers: Handlers = {
  search: async (input, visible) => ({ results: await visible.search(input.query) }),
  create: async (input, place) => input.from === undefined ? { status: 'done', id: await place.create(input.type, input.title) } : place.copy(input.from, input.title),
  upload: async (input, place) => ({ url: await place.receive(input.name, input.size) }),
  undo: (input, back) => back.run(input.of),
  decide: async (input, question) => { await question.answer(input.choice); return { done: true } },
  open: async (input, file) => { file.follow(); return { url: input.id } },
  fetch: {
    content: async (_input, file) => ({ content: String((await file.now()).read().length) }),
    comments: async (_input, file) => ({ comments: [String((await file.now()).read().length)] }),
    history: async () => ({ changes: [] }),
    older: async (input, file) => ({ content: String((await file.at(input.revision ?? base)).read().length) }),
  },
  edit: async (input, file) => { return { revision: await file.change(input.base, [rename]) } },
  delete: async (approved) => { await approved.run(); return { done: true } },
  share: async (approved) => { await approved.run(); return { done: true } },
}
const rename = { edit: 'rename', name: 'Model' }
/** A role that is known only at run time works, as long as it is checked before writing. */
export async function save(who: SignedIn, id: ArtifactId, role: Role): Promise<void> {
  const file = await open(who, id, role)
  if (file?.can === 'write') await file.change(base, [rename], [(await file.reading.now()).seen])
}
export async function show(who: SignedIn, id: ArtifactId): Promise<void> { (await open(who, id, 'viewer'))?.follow() }

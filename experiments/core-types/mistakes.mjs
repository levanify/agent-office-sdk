// Each mistake is a pair. The compiler must refuse `wrong` and accept `right`, which differ only in the mistake.
const imports = `
import { Schema } from 'effect'
import * as core from '../src/core.ts'
import * as draw from '../src/draw.ts'
import * as sheet from '../src/sheet.ts'
import * as server from '../src/server.ts'
import { whiteboard } from '../src/whiteboard.ts'
import { writePart } from '../src/ooxml.ts'
declare const reader: sheet.SheetReader, writer: sheet.SheetWriter
declare const row: sheet.RowId, column: sheet.ColumnId, value: sheet.CellValue, result: sheet.CellResult
declare const who: server.SignedIn, id: core.ArtifactId, base: core.Revision, anyRole: server.Role
const ID = core.record({ row: sheet.RowId })
const s1: draw.Series = { name: core.read(core.UserText, 'a'), points: [core.read(core.Amount, 1)] } ; const change = { edit: 'rename', name: 'x' };
`
// An edit with one part replaced
const edit = (part) => {
  const p = { role: `role: 'editor',`, stored: 'stored: ID,', refuses: `refuses: ['last_one'],`, resolve: 'resolve: (_s, input) => input,',
    check: `check: (s) => s.rowCount === 1 ? core.refuse('last_one', 'x') : undefined,`, touches: `touches: (_s, e) => [{ writes: core.placeOf(e.row), what: 'content' }],`,
    apply: 'apply: (s, e) => core.undoWith(sheet.restoreRows, { removed: s.removeRows([e.row]) }),', ...part }
  return `export const made = core.defineEdit<sheet.SheetReader, sheet.SheetWriter>()({ name: 'x', version: 1, input: ID, example: { row }, ${Object.values(p).join('\n')} })`
}
const handlers = (part) => `declare const all: server.Handlers\nexport const h: server.Handlers = { ${part} }`
// A stored shape on its own, with the parts that do not matter here left simple
const stored = (schema, value) => `declare const value2: typeof shape.Type\nconst shape = ${schema}\nexport const made: core.Edit<sheet.SheetReader, sheet.SheetWriter, 'x', typeof ID.Type, typeof shape.Type> = core.defineEdit<sheet.SheetReader, sheet.SheetWriter>()({ name: 'x', version: 1, role: 'editor', input: ID, stored: shape, refuses: [],
  resolve: () => value2, check: () => undefined, touches: () => [{ writes: core.placeOf(row), what: 'content' }], apply: (s) => core.undoWith(sheet.restoreRows, { removed: s.removeRows([row]) }), example: { row } })`
const type = (reader, edits, rest = ', overlaps: () => true') => `export const t = core.defineType<${reader}>()({ name: 't', edits: [${edits}], inverses: [], open: () => { throw 0 }, save: () => new Uint8Array()${rest} })`
const SHEET = 'sheet.SheetReader, sheet.SheetWriter'
const engineGlobals = (body) => `export const f = (path: string) => ${body}`

export const mistakes = [
  ['Mixing things up', [
    ['Use a column ID where a row ID belongs', 'reader.cell(column, row)', 'reader.cell(row, column)'],
    ['Use any text as an ID', `reader.cell('r_1', column)`, `reader.cell(core.read(sheet.RowId, 'r_1'), column)`],
    ['Use text as a number', 'export const n: number = value.text', `export const n: number = value.kind === 'number' ? value.number : 0`],
    ['Use an out-of-date result as if it were current', 'export const v = result.value', `export const v = result.state === 'calculated' ? result.value : undefined`],
    ['Use a number that may be old without saying so', `export const v = result.state === 'may_be_old' ? result.value : undefined`, `export const v = result.state === 'may_be_old' ? { lastKnown: result.lastKnown, old: true } : undefined`, 'Codex'],
    ['Assume a row exists', 'reader.cell(reader.rowAt(core.read(core.Position, 3)), column)', 'const r = reader.rowAt(core.read(core.Position, 3)); if (r !== undefined) reader.cell(r, column)'],
    ['Assume a list is not empty', 'declare const list: sheet.RowId[]; reader.cell(list[0], column)', 'declare const list: sheet.RowId[]; const first = list[0]; if (first !== undefined) reader.cell(first, column)'],
  ]],
  ['What may be recorded', [
    ['Make your own kind of row ID, and put an address in it', `const Fake = core.lastingId('RowId', 'q_'); export const bad: sheet.RowId = core.read(Fake, 'q_1')`, `const Same = core.lastingId('RowId', 'r_'); export const good: sheet.RowId = core.read(Same, 'r_1')`, 'Gemini'],
    ['Make an ID that may begin with anything', `export const Any = core.lastingId('RowId', '')`, `export const Good = core.lastingId('RowId', 'r_')`, 'Gemini'],
    ['Record a position, which is wrong after the next insert', stored('core.record({ at: core.Position })'), stored('core.record({ at: sheet.RowId })')],
    ['Record an address, such as "C14"', stored('core.record({ at: core.Address })'), stored('core.record({ at: sheet.RowId })'), 'Codex'],
    ['Record an address as the name of something', stored('core.record({ widths: Schema.Record(core.Address, core.Amount) })'), stored('core.record({ widths: Schema.Record(sheet.ColumnId, core.Amount) })'), 'Codex'],
    ['Record any text at all as a name', stored('core.record({ widths: Schema.Record(Schema.String, core.Amount) })'), stored("core.record({ widths: Schema.Record(Schema.Literals(['left', 'right']), core.Amount) })"), 'Codex'],
    ['Record plain text', stored('core.record({ at: Schema.String })'), stored('core.record({ at: core.UserText })')],
    ['Hide a position deep inside a list', stored('core.record({ a: Schema.Array(core.record({ at: core.Position })) })'), stored('core.record({ a: Schema.Array(core.record({ at: sheet.RowId })) })')],
    ['Hide a position inside a named object', stored(`core.record({ place: core.record({ at: core.Position }).pipe(Schema.brand('Location')) })`), stored(`core.record({ place: core.record({ at: sheet.RowId }).pipe(Schema.brand('Location')) })`), 'Codex'],
    ['Record a date object, which does not survive saving', stored('core.record({ at: Schema.Date })'), stored('core.record({ at: core.Amount })')],
    ['Record a pattern such as R14C3', stored("core.record({ at: Schema.TemplateLiteral(['R', Schema.Finite]) })"), stored("core.record({ at: Schema.Literal('start') })"), 'Gemini'],
    ['Record a row number under a new name', stored("core.record({ at: Schema.Finite.pipe(Schema.brand('RowNumber')) })"), stored('core.record({ at: sheet.RowId })'), 'Gemini'],
    ['Dress up an address as something lasting', stored(`core.record({ at: core.Address.pipe(Schema.brand('lasting')) })`), stored('core.record({ at: sheet.RowId })'), 'Gemini'],
    ['Make a place from an address', `core.placeOf(core.read(core.Address.pipe(Schema.brand('lasting'), Schema.brand('id')), 'Revenue!C14'))`, 'core.placeOf(row)', 'Gemini'],
    ['Record an object whose fields nobody named', stored("Schema.declare((x: unknown): x is object => typeof x === 'object' && x !== null)"), stored('core.record({ at: sheet.RowId })'), 'Gemini'],
    ['Record something that can still be changed', stored('Schema.Struct({ at: Schema.mutableKey(sheet.RowId) })'), stored('core.record({ at: sheet.RowId })'), 'Gemini'],
    ['Treat an address as a permanent place', `export const p = core.placeOf(core.read(core.Address, 'C14'))`, 'export const p = core.placeOf(row)'],
  ]],
  ['Edits', [
    ['Change the file while only checking', edit({ check: 'check: (s, e) => { s.removeRows([e.row]); return undefined },' }), edit({ check: 'check: (s, e) => { s.cell(e.row, column); return undefined },' })],
    ['Change the file from outside an edit', 'reader.setCell(row, column, value)', 'reader.cell(row, column)'],
    ['Change a value that a reader gave you', `const cell = reader.cell(row, column); if (cell.kind === 'number') cell.number = core.read(core.Amount, 0)`, `const cell = reader.cell(row, column); if (cell.kind === 'number') core.read(core.Amount, cell.number)`, 'Codex'],
    ['Get something that can write by opening a file', 'sheet.sheet.open(new Uint8Array()).setCell(row, column, value)', 'sheet.sheet.open(new Uint8Array()).cell(row, column)', 'Codex'],
    ['Refuse half-way through a change', edit({ apply: `apply: (s, e) => { s.removeRows([e.row]); return core.refuse('last_one', 'x') },` }), edit({})],
    ['Forget the undo', edit({ apply: 'apply: (s, e) => { s.removeRows([e.row]) },' }), edit({})],
    ['Undo with the wrong information', edit({ apply: 'apply: (s, e) => { s.removeRows([e.row]); return core.undoWith(sheet.restoreRows, { rows: [e.row] }) },' }), edit({}), 'Codex'],
    ['Undo with something that only looks like an edit', edit({ apply: "apply: () => { const fake = { name: 'doesNotExist', version: 1, confirm: (_s: unknown): core.Prepared<sheet.SheetWriter> => { throw 0 } }; return core.undoWith(fake, { wrong: 123 }) }," }), edit({}), 'Gemini'],
    ['Forget what an edit records, and undo with anything', `const e: core.Inverse<sheet.SheetReader, sheet.SheetWriter, string, unknown> = sheet.restoreRows; core.undoWith(e, { rows: [row] })`, `const e: core.Inverse<sheet.SheetReader, sheet.SheetWriter, 'restoreRows', Parameters<(typeof sheet.restoreRows)[keyof typeof sheet.restoreRows & symbol]['stored']>[0]> = sheet.restoreRows`, 'Codex'],
    ['Take an edit from a list, and undo with anything', `for (const e of core.defineType<sheet.SheetReader, sheet.SheetWriter>()({ name: 't', edits: [sheet.deleteRows], inverses: [sheet.restoreRows], open: () => { throw 0 }, save: () => new Uint8Array(), overlaps: () => true }).edits as readonly { readonly name: string; readonly confirm: typeof sheet.deleteRows.confirm }[]) core.undoWith(e, { anything: 1 })`, `core.undoWith(sheet.deleteRows, { rows: [row] })`, 'Codex'],
    ['Apply an edit without its checks', 'sheet.deleteRows.apply(writer, { rows: [row] })', `const p = sheet.deleteRows.confirm(reader, { rows: [row] }); if (!('refused' in p)) p.run(writer)`, 'Codex'],
    ['Undo a spreadsheet edit with a whiteboard edit', "import { setNoteColour, NoteId } from '../src/whiteboard.ts'\n" + edit({ apply: "apply: () => core.undoWith(setNoteColour, { note: core.read(NoteId, 'n_1'), colour: 'pink' })," }), edit({}), 'Gemini'],
    ['Forget who may make the edit', edit({ role: '' }), edit({})],
    ['Forget what the edit touches', edit({ touches: '' }), edit({})],
    ['Say that an edit touches nothing', edit({ touches: 'touches: () => [],' }), edit({}), 'Codex'],
    ['Refuse for a reason that is not in the spec', edit({ check: `check: () => core.refuse('name_taken', 'x'),` }), edit({})],
    ['Ask for something that exists only for undo', `(await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'restoreRows', removed: [{ row, after: 'start', cells: [] }] }])`, `(await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'deleteRows', rows: [row] }])`, 'Codex'],
    ['Offer people something that exists only for undo', type(SHEET, 'sheet.restoreRows'), type(SHEET, 'sheet.deleteRows')],
    ['Delete an empty list of rows', `sheet.deleteRows.name; (await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'deleteRows', rows: [] }])`, `(await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'deleteRows', rows: [row] }])`],
  ]],
  ['Artifact types', [
    ['List a spreadsheet edit in another type', `import { type BoardReader, type BoardWriter } from '../src/whiteboard.ts'\n${type('BoardReader, BoardWriter', 'sheet.insertRows')}`, `import { type BoardReader, type BoardWriter } from '../src/whiteboard.ts'\n${type('BoardReader, BoardWriter', 'draw.setText')}`],
    ['Use a shared text edit in a type that has no text boxes', type(SHEET, 'draw.setText'), type(SHEET, 'sheet.insertRows')],
    ['Add a type that cannot say whether two places overlap', type(SHEET, '', ''), type(SHEET, '')],
    ['Add a type whose reader hands out something changeable', `interface R { look(): { size: number } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): { readonly size: number } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`],
    ['Add a type whose reader hands out something with a way to change it', `interface R { look(): { set(n: number): void } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): { get(n: number): number } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out a date object', `interface R { look(): Date }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): ReadonlyMap<string, number> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out memory that anyone can write to', `interface R { look(): ArrayBuffer }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): { at(index: number): number; readonly length: number } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out an object, and does not say what is in it', `interface R { look(): object }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): { readonly size: number } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out a weak map', `interface R { look(): WeakMap<object, number> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): { get(key: object): number | undefined } }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out a list it can add to', `interface R { look(): Map<string, number> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): ReadonlyMap<string, number> | undefined }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`],
    ['Add a type whose reader hands out a list with names that can be changed', `interface R { look(): ReadonlyMap<{ size: number }, string> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): ReadonlyMap<{ readonly size: number }, string> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Add a type whose reader hands out something changeable a moment later', `interface R { look(): PromiseLike<{ size: number }> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, `interface R { look(): PromiseLike<{ readonly size: number }> }\ninterface W extends R { grow(): void }\n${type('R, W', '')}`, 'Gemini'],
    ['Ask a type for an edit it does not have', `(await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'addSlide', rows: [row] }])`, `(await core.createOffice({ types: { sheet: sheet.sheet } }).open('sheet', id))?.edit(base, [{ edit: 'deleteRows', rows: [row] }])`],
    ['Send a spreadsheet edit when the type is known only at run time', `declare const kind: 'sheet' | 'whiteboard'; (await core.createOffice({ types: { sheet: sheet.sheet, whiteboard } }).open(kind, id))?.edit(base, [{ edit: 'deleteRows', rows: [row] }])`, `(await core.createOffice({ types: { sheet: sheet.sheet, whiteboard } }).open('sheet', id))?.edit(base, [{ edit: 'deleteRows', rows: [row] }])`, 'Codex'],
    ['List a type under another name', `core.createOffice({ types: { sheet: whiteboard } })`, `core.createOffice({ types: { whiteboard } })`],
    ['Give two artifact types the same name', `core.createOffice({ types: { sheet: sheet.sheet, whiteboard, sheet: sheet.sheet } })`, `core.createOffice({ types: { sheet: sheet.sheet, whiteboard } })`, 'Gemini'],
    ['Add a kind of cell and forget one place that handles it', `type More = sheet.CellValue | { kind: 'date' }\nexport const f = (v: More): string => { switch (v.kind) { case 'number': case 'text': case 'empty': return ''; default: return core.neverHappens(v) } }`, `type More = sheet.CellValue | { kind: 'date' }\nexport const f = (v: More): string => { switch (v.kind) { case 'number': case 'text': case 'empty': case 'date': return ''; default: return core.neverHappens(v) } }`],
  ]],
  ['Office files', [
    ['Write chart XML by hand', `import { type FilePart } from '../src/ooxml.ts'\nexport const p: FilePart = '<c:chart/>'`, `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) draw.writeChart(c)`],
    ['Make a chart with no series', `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [] }])`, `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }])`],
    ['Make a series with no points', `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: [] }] }])`, `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: [null] }] }])`, 'Gemini'],
    ['Put a plain number in a chart, which could be infinite', `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: [1 / 0] }] }])`, `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: [core.read(core.Amount, 1)] }] }])`, 'Gemini'],
    ['Forget which axes a group uses', `draw.makeChart([{ kind: 'bar', series: [s1] }])`, `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }])`],
    ['Give a pie chart axes', `draw.makePie({ ...s1, axes: 'primary' }); draw.makePie({ name: s1.name, points: s1.points, axes: 'primary' })`, `draw.makePie(s1)`, 'Codex'],
    ['Give a scatter chart points with one number', `draw.makeScatter([s1])`, `draw.makeScatter([{ name: s1.name, points: [{ x: core.read(core.Amount, 1), y: core.read(core.Amount, 2) }] }])`, 'Codex'],
    ['Number a series yourself, so two can share a number', `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ ...s1, index: 0 }] }]); draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: s1.points, index: 0 }] }])`, `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }])`, 'Codex'],
    ['Change a chart after it was checked', `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) { const p = c.plan; draw.writeChart(c) }`, `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) { const p = draw.readChart(c); draw.writeChart(c) }`, 'Codex'],
    ['Point a finished file part at another place', `const c = draw.makePie(s1), part: { path: string } = draw.writeChart(c); part.path = 'xl/workbook.xml'`, `const c = draw.makePie(s1), [path] = writePart(draw.writeChart(c))`, 'Codex'],
    ['Replace the way a finished file part is written', `draw.writeChart(draw.makePie(s1)).write = () => ['xl/workbook.xml', 'broken']`, `writePart(draw.writeChart(draw.makePie(s1)))`, 'Codex'],
    ['Give a new chart the number of a series from another chart', `draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ ...s1, number: core.read(draw.SeriesNumber, 3) }] }]); draw.makeChart([{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: s1.points, number: core.read(draw.SeriesNumber, 3) }] }])`, `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) draw.changeChart(c, [{ kind: 'bar', axes: 'primary', series: [{ name: s1.name, points: s1.points, number: core.read(draw.SeriesNumber, 0) }] }])`, 'Codex'],
    ['Write a chart that was not checked', `draw.writeChart({ groups: [{ kind: 'bar', axes: 'secondary', series: [s1] }] })`, `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) draw.writeChart(c)`, 'Codex'],
    ['Ignore that a chart was refused', `draw.writeChart(draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]))`, `const c = draw.makeChart([{ kind: 'bar', axes: 'primary', series: [s1] }]); if (!('refused' in c)) draw.writeChart(c)`],
  ]],
  ['Access and actions', [
    ['Save with a viewer\'s access', `const f = await server.open(who, id, 'viewer'); await f?.change(base, [change])`, `const f = await server.open(who, id, 'editor'); await f?.change(base, [change])`],
    ['Save with a role that is known only at run time', `const f = await server.open(who, id, anyRole); await f?.change(base, [change])`, `const f = await server.open(who, id, anyRole); if (f?.can === 'write') await f.change(base, [change])`, 'Codex'],
    ['Open a file and ignore that it was refused', `const f = await server.open(who, id, 'editor'); await f.change(base, [change])`, `const f = await server.open(who, id, 'editor'); if (f) await f.change(base, [change])`],
    ['Make something that looks like an open file', `const f: server.WritableFile<'editor'> = { now: async () => { throw 0 }, change: async () => base }`, `const f: server.WritableFile<'editor'> | undefined = await server.open(who, id, 'editor')`],
    ['Copy an open file and change it', `const f = await server.open(who, id, 'editor'); if (f) { const g: server.WritableFile<'editor'> = { ...f } }`, `const f = await server.open(who, id, 'editor'); if (f) { const g: server.WritableFile<'editor'> = f }`, 'Codex'],
    ['Save an edit that skipped its own checks', `const p = sheet.insertRows.prepare(reader, {}, { ids: { next: () => 'r_1' }, linked: () => undefined }); const f = await server.open(who, id, 'editor'); await f?.change(base, [p])`, `const f = await server.open(who, id, 'editor'); await f?.change(base, [change])`, 'Codex'],
    ['Save and say that it relied on nothing', `const f = await server.open(who, id, 'editor'); await f?.change(base, [change], [])`, `const f = await server.open(who, id, 'editor'); if (f) await f.change(base, [change], [(await f.reading.now()).seen])`, 'Codex'],
    ['Say what a change relied on with an address, which says nothing about what was there', `const f = await server.open(who, id, 'editor'); await f?.change(base, [change], [core.read(core.Address, 'Revenue!B4')])`, `const f = await server.open(who, id, 'editor'); if (f) await f.change(base, [change], [(await f.reading.now()).seen])`, 'Gemini'],
    ['Let a viewer open an old version', `const f = await server.open(who, id, 'viewer'); await f?.at(base)`, `const f = await server.open(who, id, 'editor'); await f?.reading.at(base)`, 'Gemini'],
    ['Send a viewer what only an editor may see', `const v = await server.open(who, id, 'viewer'), e = await server.open(who, id, 'editor'); if (v && e) v.follow(await e.reading.now())`, `const v = await server.open(who, id, 'viewer'); v?.follow()`, 'Codex'],
    ['Send a file to the connection of another person', `declare const ben: server.SignedIn; const f = await server.open(who, id, 'editor'); f?.reading.follow(ben)`, `declare const ben: server.SignedIn; const f = await server.open(ben, id, 'viewer'); f?.follow()`, 'Codex'],
    ['Overwrite what a viewer gets with what an editor sees', `const v = await server.open(who, id, 'viewer'), e = await server.open(who, id, 'editor'); if (v && e) (await v.now()).bytes.set((await e.reading.now()).read())`, `const v = await server.open(who, id, 'viewer'); if (v) (await v.now()).read()`, 'Gemini'],
    ['Turn a file that was opened for reading into one for writing', `export const f = async (file: server.ReadableFile<'editor'>) => { if (file instanceof server.WritableFile) await file.change(base, [change]) }`, `export const f = async (file: server.WritableFile<'editor'>) => { await file.change(base, [change]) }`, 'Gemini'],
    ['Find a writing method on a file that was opened for reading', `export const f = async (file: server.ReadableFile<'editor'>) => { if (file.can === 'write') await file.change(base, [change]) }`, `export const f = async (file: server.WritableFile<'editor'>) => { if (file.can === 'write') await file.change(base, [change]) }`],
    ['Copy with a file that was opened for someone else', `declare const place: server.OpenPlace, other: server.SignedIn; const f = await server.open(other, id, 'editor'); if (f) await place.copy(f.reading, 'Copy')`, `declare const place: server.OpenPlace; await place.copy(id, 'Copy')`, 'Codex'],
    ['Make an approval yourself', `await new server.ApprovedDelete().run()`, `declare const approved: server.ApprovedDelete; await approved.run()`, 'Codex'],
    ['Make a signed-in person yourself', `await server.open(new server.SignedIn(), id, 'owner')`, `await server.open(who, id, 'owner')`, 'Codex'],
    ['Offer an agent what only a person may do', `export const a: server.ForAgents = { ...server.forAgents, decide: true }`, `export const a: server.ForAgents = { ...server.forAgents }`],
    ['Undo with the number that the author gave the change', `declare const back: server.TakesBack; await back.run('my-change-1')`, `declare const back: server.TakesBack; await back.run([core.read(server.ChangeId, 'h_1')])`],
    ['Open a file from an action that searches', handlers(`...all, search: async (_i, visible) => { await visible.now(); return { results: [] } }`), handlers(`...all, search: async (i, visible) => ({ results: await visible.search(i.query) })`)],
    ['Write from an action that says it only reads', handlers(`...all, open: async (_i, file) => { await file.change(base, [change]); return { url: '' } }`), handlers(`...all, open: async (_i, file) => { await file.now(); return { url: '' } }`)],
    ['Show an old version in the part that every viewer may read', handlers(`...all, fetch: { ...all.fetch, content: async (i, file) => ({ content: String(await file.at(base)) }) }`), handlers(`...all, fetch: { ...all.fetch, older: async (i, file) => ({ content: String(await file.at(base)) }) }`), 'Codex'],
    ['Answer the history with the file that was opened for a viewer', handlers(`...all, fetch: { ...all.fetch, history: async (_i: unknown, file: server.ReadableFile<'viewer'>) => { await file.now(); return { changes: [] } } }`), handlers(`...all, fetch: { ...all.fetch, history: async (_i: unknown, file: server.ReadableFile<'editor'>) => { await file.now(); return { changes: [] } } }`), 'Codex'],
    ['Leave out a part that can be asked for', handlers(`...all, fetch: { content: all.fetch.content, comments: all.fetch.comments, older: all.fetch.older }`), handlers(`...all, fetch: { content: all.fetch.content, comments: all.fetch.comments, older: all.fetch.older, history: all.fetch.history }`), 'Codex'],
    ['Say that something is undone without saying which change to undo next', handlers(`...all, undo: async () => ({ status: 'done' })`), handlers(`...all, undo: async (i, back) => back.run(i.of)`), 'Codex'],
    ['Use a copy that still waits for a person', `declare const place: server.OpenPlace; const c = await place.copy(id, 'Copy'); await server.open(who, c.id, 'viewer')`, `declare const place: server.OpenPlace; const c = await place.copy(id, 'Copy'); if (c.status === 'done') await server.open(who, c.id, 'viewer')`],
    ['Delete inside an action that was only approved to share', handlers(`...all, share: async (approved: server.ApprovedDelete) => { await approved.run(); return { done: true } }`), handlers(`...all, share: async (approved) => { await approved.run(); return { done: true } }`)],
    ['Let someone who is not an owner delete', `export const a = server.needsPerson({ title: 'x', role: 'editor', input: core.record({ id: core.ArtifactId }), output: core.record({}) })`, `export const a = server.needsPerson({ title: 'x', input: core.record({ id: core.ArtifactId }), output: core.record({}) })`, 'Codex'],
    ['List an action and not build it', handlers('search: all.search, create: all.create, upload: all.upload, undo: all.undo, decide: all.decide, open: all.open, fetch: all.fetch, edit: all.edit, delete: all.delete'), handlers('search: all.search, create: all.create, upload: all.upload, undo: all.undo, decide: all.decide, open: all.open, fetch: all.fetch, edit: all.edit, delete: all.delete, share: all.share')],
    ['Build an action that is not on the list', handlers('...all, extra: all.edit'), handlers('...all')],
    ['Use outside data without checking it', `declare const body: unknown; await server.open(who, body.id, 'viewer')`, `declare const body: unknown; await server.open(who, core.read(core.ArtifactId, body), 'viewer')`],
  ]],
  ['Engines stay pure', [
    ['Read a file from an engine', engineGlobals(`import('node:fs').then((fs) => fs.readFileSync(path))`), engineGlobals('path.length')],
    ['Call the network from an engine', engineGlobals('fetch(path)'), engineGlobals('path.length')],
    ['Use the browser page from an engine', engineGlobals('document.querySelector(path)'), engineGlobals('path.length')],
    ['Read a setting from an engine', engineGlobals('process.env[path]'), engineGlobals('path.length')],
  ]],
]
export const wrap = (code) => `${imports}\n${code}\nexport {}\n`

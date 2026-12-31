import { Result, Schema } from 'effect'
import {
  readAs,
  Address,
  Amount,
  ArtifactId,
  defineEdit,
  defineInverse,
  defineType,
  type Edit,
  type Inverse,
  isRefusal,
  placeOf,
  placesIn,
  record,
  refuse,
  undoWith,
  UserText,
  type ArtifactType,
  type Context,
  type NonEmpty,
  type Place,
  type Refusal,
  type Touch,
} from '@office/core'
import {
  addressFrom,
  Content,
  LastingMark,
  LastingPlace,
  LineId,
  Notes,
  notesFrom,
  bytesOf,
  Remark,
  RemarkId,
  Results,
  totalOf,
  totalPlace,
  type NotesReader,
} from './notes-model.ts'

const Given = Schema.Union([
  record({ text: Schema.String }),
  record({ number: Schema.Finite }),
  record({ from: ArtifactId, address: Address }),
])
const At = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100))
const SetLine = record({ at: At, to: Given }),
  LineContent = record({ id: LineId, content: Content }),
  OneLine = record({ id: LineId }),
  OneRemark = record({ id: RemarkId }),
  WholeRemark = record({ remark: Remark })
const PutBack = record({ id: LineId, after: Schema.Union([Schema.Literal('start'), LineId]), content: Content })
type Back<Name extends string, Stored extends Schema.Codec<unknown, unknown>> = Inverse<
  NotesReader,
  Notes,
  Name,
  Stored['Type']
>

export function lineAt(file: NotesReader, at: string): LineId | Refusal<'deleted' | 'invalid'> {
  const position = /^L(\d+)$/.exec(at)?.[1],
    id = position === undefined ? Result.getOrUndefined(readAs(LineId, at)) : file.order[Number(position) - 1]
  if (id === undefined) return refuse('invalid', `There is no line ${at}`)
  return file.lines.has(id) ? id : refuse('deleted', `The line ${at} was deleted`)
}
function contentOf(given: typeof Given.Type, context: Context): Content | Refusal<'invalid'> {
  if ('text' in given) return { kind: 'text', text: Schema.decodeUnknownSync(UserText)(given.text) }
  if ('number' in given) return { kind: 'number', number: Schema.decodeUnknownSync(Amount)(given.number) }
  const found = context.linked(given.from, given.address),
    value = found === 'gone' ? undefined : found?.rows[0]?.[0]
  if (found === undefined || found === 'gone' || value?.kind !== 'number')
    return refuse('invalid', 'There is no number to link to at this place')
  return {
    kind: 'linked',
    number: value.number,
    source: {
      artifact: found.artifact,
      address: Schema.decodeUnknownSync(LastingPlace)(given.address),
      place: Schema.decodeUnknownSync(LastingPlace)(found.mark.split('|')[0]),
      at: Schema.decodeUnknownSync(Amount)(found.revision),
      mark: Schema.decodeUnknownSync(LastingMark)(found.mark),
    },
  }
}
const there = (file: NotesReader, id: LineId): Refusal<'deleted'> | undefined =>
  file.lines.has(id) ? undefined : refuse('deleted', 'This line was deleted')
const writes = (id: LineId): NonEmpty<Touch> => [{ writes: placeOf(id), what: 'content' }]

export const setLine: Edit<NotesReader, Notes, 'setLine', typeof SetLine.Type, typeof LineContent.Type> = defineEdit<
  NotesReader,
  Notes
>()({
  name: 'setLine',
  version: 1,
  role: 'editor',
  says: 'Puts a text, a number or a linked number in a line',
  input: SetLine,
  stored: LineContent,
  refuses: ['deleted'],
  resolve: (file, input, context) => {
    const id = lineAt(file, input.at),
      content = contentOf(input.to, context)
    return isRefusal(id) ? id : isRefusal(content) ? content : { id, content }
  },
  check: (file, edit) => there(file, edit.id),
  touches: (_file, edit) => writes(edit.id),
  apply: (file, edit) => {
    const before = file.lines.get(edit.id)
    file.put(edit.id, edit.content)
    return undoWith(setLine, { id: edit.id, content: before ?? edit.content })
  },
  example: { at: 'L1', to: { text: 'Hello' } },
})
export const insertLine = defineEdit<NotesReader, Notes>()({
  name: 'insertLine',
  version: 1,
  role: 'editor',
  says: 'Adds a line after another one, or at the start',
  input: record({ after: At, line: Given }),
  stored: PutBack,
  refuses: ['deleted'],
  resolve: (file, input, context) => {
    const after = input.after === 'start' ? ('start' as const) : lineAt(file, input.after),
      content = contentOf(input.line, context)
    return isRefusal(after)
      ? after
      : isRefusal(content)
        ? content
        : { id: Schema.decodeUnknownSync(LineId)(`l_${context.ids.next()}`), after, content }
  },
  check: (file, edit) =>
    edit.after === 'start' || file.lines.has(edit.after)
      ? undefined
      : refuse('deleted', 'The line before it was deleted'),
  touches: (_file, edit) => [
    { writes: placeOf(edit.id), what: 'existence' },
    { opens: [edit.after === 'start' ? 'start' : placeOf(edit.after), 'end'] },
  ],
  apply: (file, edit) => {
    file.insert(edit.id, edit.after, edit.content)
    return undoWith(removeLine, { id: edit.id })
  },
  example: { after: 'start', line: { number: 5 } },
})
export const deleteLine = defineEdit<NotesReader, Notes>()({
  name: 'deleteLine',
  version: 1,
  role: 'editor',
  says: 'Deletes a line',
  input: record({ at: At }),
  stored: OneLine,
  refuses: ['deleted'],
  resolve: (file, input) => {
    const id = lineAt(file, input.at)
    return isRefusal(id) ? id : { id }
  },
  check: (file, edit) => there(file, edit.id),
  touches: (_file, edit) => [{ writes: placeOf(edit.id), what: 'existence' }],
  apply: (file, edit) => takeOut(file, edit.id),
  example: { at: 'L1' },
})
function takeOut(file: Notes, id: LineId) {
  const content = file.lines.get(id) ?? { kind: 'text' as const, text: Schema.decodeUnknownSync(UserText)('') },
    after = file.order[file.order.indexOf(id) - 1] ?? 'start'
  file.remove(id)
  return undoWith(putLineBack, { id, after, content })
}
export const remark = defineEdit<NotesReader, Notes>()({
  name: 'remark',
  version: 1,
  role: 'commenter',
  says: 'Adds a comment to a line',
  input: record({ at: At, text: Schema.String.check(Schema.isMinLength(1)) }),
  stored: WholeRemark,
  refuses: ['deleted'],
  resolve: (file, input, context) => {
    const line = lineAt(file, input.at)
    return isRefusal(line)
      ? line
      : {
          remark: {
            id: Schema.decodeUnknownSync(RemarkId)(`r_${context.ids.next()}`),
            line,
            text: Schema.decodeUnknownSync(UserText)(input.text),
            secret: false,
            by: Schema.decodeUnknownSync(UserText)(context.author),
            from: null,
          },
        }
  },
  check: (file, edit) => there(file, edit.remark.line),
  touches: (_file, edit) => [{ writes: placeOf(edit.remark.id), what: 'existence' }],
  apply: (file, edit) => {
    file.remark(edit.remark)
    return undoWith(removeRemark, { id: edit.remark.id })
  },
  example: { at: 'L1', text: 'Is this right?' },
})
export const setSecret = defineEdit<NotesReader, Notes>()({
  name: 'setSecret',
  version: 1,
  role: 'editor',
  says: 'Adds a speaker note that only editors see',
  input: record({ at: At, text: Schema.String.check(Schema.isMinLength(1)) }),
  stored: WholeRemark,
  refuses: ['deleted'],
  resolve: (file, input, context) => {
    const line = lineAt(file, input.at)
    return isRefusal(line)
      ? line
      : {
          remark: {
            id: Schema.decodeUnknownSync(RemarkId)(`r_${context.ids.next()}`),
            line,
            text: Schema.decodeUnknownSync(UserText)(input.text),
            secret: true,
            by: Schema.decodeUnknownSync(UserText)(context.author),
            from: null,
          },
        }
  },
  check: (file, edit) => there(file, edit.remark.line),
  touches: (_file, edit) => [{ writes: placeOf(edit.remark.id), what: 'existence' }],
  apply: (file, edit) => {
    file.remark(edit.remark)
    return undoWith(removeRemark, { id: edit.remark.id })
  },
  example: { at: 'L1', text: 'Say this slowly' },
})
const removeLine: Back<'removeLine', typeof OneLine> = defineInverse<NotesReader, Notes>()({
  name: 'removeLine',
  version: 1,
  stored: OneLine,
  refuses: ['deleted'],
  check: (file, edit) => there(file, edit.id),
  touches: (_file, edit) => [{ writes: placeOf(edit.id), what: 'existence' }],
  apply: (file, edit) => takeOut(file, edit.id),
})
const putLineBack: Back<'putLineBack', typeof PutBack> = defineInverse<NotesReader, Notes>()({
  name: 'putLineBack',
  version: 1,
  stored: PutBack,
  refuses: ['deleted'],
  check: (file, edit) =>
    edit.after === 'start' || file.lines.has(edit.after)
      ? undefined
      : refuse('deleted', 'The line before it was deleted'),
  touches: (_file, edit) => [{ writes: placeOf(edit.id), what: 'existence' }],
  apply: (file, edit) => {
    file.insert(edit.id, edit.after, edit.content)
    return undoWith(removeLine, { id: edit.id })
  },
})
const removeRemark: Back<'removeRemark', typeof OneRemark> = defineInverse<NotesReader, Notes>()({
  name: 'removeRemark',
  version: 1,
  stored: OneRemark,
  refuses: ['deleted'],
  check: (file, edit) => (file.remarks.has(edit.id) ? undefined : refuse('deleted', 'This comment was deleted')),
  touches: (_file, edit) => [{ writes: placeOf(edit.id), what: 'existence' }],
  apply: (file, edit) => {
    const was = file.remarks.get(edit.id)
    if (was === undefined) throw new Error('No remark')
    file.unremark(edit.id)
    return undoWith(putRemarkBack, { remark: was })
  },
})
const putRemarkBack: Back<'putRemarkBack', typeof WholeRemark> = defineInverse<NotesReader, Notes>()({
  name: 'putRemarkBack',
  version: 1,
  stored: WholeRemark,
  refuses: [],
  check: () => undefined,
  touches: (_file, edit) => [{ writes: placeOf(edit.remark.id), what: 'existence' }],
  apply: (file, edit) => {
    file.remark(edit.remark)
    return undoWith(removeRemark, { id: edit.remark.id })
  },
})

export const notesCore: ArtifactType<'document', NotesReader, Notes> = defineType<NotesReader, Notes>()({
  name: 'document',
  edits: [setLine, insertLine, deleteLine, remark, setSecret],
  inverses: [removeLine, putLineBack, removeRemark, putRemarkBack],
  empty: () => new TextEncoder().encode(JSON.stringify({ order: [], lines: [], remarks: [], total: 0, day: '' })),
  open: notesFrom,
  save: (file) => bytesOf(file),
  overlaps: (file, a, b) =>
    typeof a === 'string'
      ? a === b || (b === totalPlace && placesIn(a).some((p) => file.order.some((id) => String(id) === p)))
      : false,
  settle: (file, { now, fresh }) => {
    const before = file.results,
      after = { total: totalOf(file), day: fresh === 'day' || before.day === '' ? now.slice(0, 10) : before.day }
    if (after.total === before.total && after.day === before.day) return undefined
    file.show(after)
    return { after, before, count: 1 }
  },
  putResults: (file, results) => {
    file.show(Schema.decodeUnknownSync(Results)(results))
  },
})
export const placeAt = (file: NotesReader, address: string): Place | undefined => {
  if (address === 'total') return totalPlace
  const id = lineAt(file, address)
  return isRefusal(id) ? undefined : placeOf(id)
}
export const nameOfPlace = (file: NotesReader, place: Place): string | undefined => {
  if (place === totalPlace) return 'total'
  const at = file.order.findIndex((id) => placeOf(id) === place)
  return at < 0 ? undefined : addressFrom(`L${at + 1}`)
}

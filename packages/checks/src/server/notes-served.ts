import {
  readAs,
  Address,
  Amount,
  frozen,
  isRefusal,
  placeFrom,
  placeOf,
  refuse,
  type CellReply,
  type Place,
} from '@office/core'
import { Result, Schema } from 'effect'
import { serve, type ServedType } from '@office/server'
import {
  bytesOf,
  notesFrom,
  Saved,
  shownText,
  totalPlace,
  type Content,
  type Notes,
  type NotesReader,
} from './notes-model.ts'
import { nameOfPlace, notesCore, placeAt } from './notes-edits.ts'

const cellOf = (content: Content): CellReply =>
  content.kind === 'text' ? { state: 'typed', value: content.text } : { state: 'typed', value: content.number }
const markAt = (file: NotesReader, place: Place): string | undefined => {
  if (place === totalPlace) return `total|${file.results.total}`
  const id = file.order.find((x) => placeOf(x) === place),
    content = id === undefined ? undefined : file.lines.get(id)
  return content === undefined ? undefined : `${place}|${content.kind} ${encodeURIComponent(shownText(content))}`
}
const Signed = Schema.Struct({ remark: Schema.Struct({ by: Schema.String }) })
const ranks = { viewer: 1, commenter: 2, editor: 3, owner: 4 } as const
const remarksFor = (file: NotesReader, rank: number) =>
  [...file.remarks.values()].filter((r) => rank >= (r.secret ? 3 : 2))
const links = (file: NotesReader) =>
  file.order.flatMap((id, i) => {
    const c = file.lines.get(id)
    return c?.kind === 'linked'
      ? [
          {
            id,
            shownAt: `L${i + 1}`,
            artifact: c.source.artifact,
            address: Schema.decodeUnknownSync(Address)(c.source.address),
            sourcePlace: placeFrom(c.source.place),
            revision: c.source.at,
            mark: c.source.mark,
            shown: String(c.number),
          },
        ]
      : []
  })
export const notesType: ServedType<NotesReader, Notes> = {
  name: 'document',
  core: notesCore,
  withoutNumbers: () => [],
  common: ['setLine', 'insertLine'],
  endings: ['txt'],
  readOffice: (bytes, name) => {
    const text = new TextDecoder('utf-8', { fatal: false }).decode(bytes)
    if (text.includes('\u0000')) return refuse('invalid', `${name} is damaged`)
    const lines = text.split('\n').filter((l) => l !== ''),
      order = lines.map((_, i) => `l_up${i}`)
    const content = lines.map((l, i) => [
      `l_up${i}`,
      l !== '' && Number.isFinite(Number(l)) ? { kind: 'number', number: Number(l) } : { kind: 'text', text: l },
    ])
    const saved = Schema.decodeUnknownSync(Saved)({
      order,
      lines: content,
      remarks: [],
      total: lines.reduce((sum, l) => sum + (Number.isFinite(Number(l)) ? Number(l) : 0), 0),
      day: '',
    })
    return { snapshot: new TextEncoder().encode(JSON.stringify(saved)), notes: ['Read as plain lines'] }
  },
  writeOffice: (file, how) => {
    const lines = file.order.map((id) => {
        const c = file.lines.get(id)
        return c === undefined ? '' : shownText(c)
      }),
      remarks = how.copy === 'full' ? [...file.remarks.values()].map((r) => `# ${r.text}`) : []
    return {
      bytes: new TextEncoder().encode([...lines, ...remarks].join('\n')),
      type: 'text/plain',
      ending: how.format === 'csv' ? 'csv' : 'txt',
      notCurrent: [],
    }
  },
  read: (file, ask) => {
    const rank = ranks[ask.role],
      marks = new Map<Place, string>()
    const shown = (place: Place): void => {
      const mark = markAt(file, place)
      if (mark !== undefined) marks.set(place, mark)
    }
    if (ask.what === 'comments')
      return {
        comments: remarksFor(file, rank).map((r) => ({
          id: r.id,
          place: nameOfPlace(file, placeOf(r.line)) ?? '',
          by: r.by,
          text: r.text,
          open: true,
        })),
        marks,
      }
    if (ask.what === 'trace')
      return {
        sources: file.order.flatMap((id, i) => {
          const c = file.lines.get(id)
          return c === undefined
            ? []
            : [
                {
                  place: `L${i + 1}`,
                  ...(c.kind === 'linked'
                    ? { from: 'another file', kind: 'linked' as const, link: id }
                    : { from: 'typed here', ...(c.kind === 'number' ? { kind: 'no_source' as const } : {}) }),
                },
              ]
        }),
        marks,
      }
    if (ask.what === 'outline') {
      shown(totalPlace)
      return {
        outline: [
          { place: 'L1', title: `${file.order.length} lines` },
          { place: 'total', title: String(file.results.total) },
        ],
        marks,
      }
    }
    if (ask.place === 'total') {
      shown(totalPlace)
      return { cells: [[{ state: 'calculated', value: file.results.total }]], range: 'total', marks }
    }
    const one = ask.place === undefined ? undefined : placeAt(file, ask.place)
    if (ask.place !== undefined && one === undefined) return refuse('invalid', `There is no line ${ask.place}`)
    const from = ask.after === undefined ? 0 : Number(ask.after),
      ids =
        one === undefined ? file.order.slice(from, from + ask.limit) : file.order.filter((id) => placeOf(id) === one)
    for (const id of ids) shown(placeOf(id))
    const text = ids.map((id) => ({
      id,
      place: nameOfPlace(file, placeOf(id)) ?? '',
      text: shownText(file.lines.get(id) ?? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(0) }),
    }))
    return one === undefined && from + ask.limit < file.order.length
      ? { text, marks, next: String(from + ask.limit) }
      : { text, marks }
  },
  searchEntries: (file) => [
    ...file.order.map((id, i) => {
      const c = file.lines.get(id)
      return {
        place: id,
        shownAt: `L${i + 1}`,
        title: '',
        text: c === undefined ? '' : shownText(c),
        role: 'viewer' as const,
      }
    }),
    ...[...file.remarks.values()].map((r) => ({
      place: r.id,
      shownAt: nameOfPlace(file, placeOf(r.line)) ?? '',
      title: '',
      text: r.text,
      role: r.secret ? ('editor' as const) : ('commenter' as const),
    })),
  ],
  pages: (file) => ({
    count: 1,
    page: (i) =>
      i === 0
        ? { title: 'Notes', width: 200, height: 20 * (file.order.length + 1), instructions: [], notExact: [] }
        : undefined,
    media: () => undefined,
  }),
  placeOf: placeAt,
  shownAt: nameOfPlace,
  marks: (file) => (place) => markAt(file, place),
  valueAt: (file, address) => {
    const place = placeAt(file, address),
      mark = place === undefined ? undefined : markAt(file, place),
      id = file.order.find((x) => placeOf(x) === place),
      content = id === undefined ? undefined : file.lines.get(id)
    const number =
      place === totalPlace
        ? file.results.total
        : content === undefined || content.kind === 'text'
          ? undefined
          : content.number
    return mark === undefined || number === undefined
      ? undefined
      : {
          mark,
          format: undefined,
          rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(number) }]],
          shown: [[String(number)]],
          old: false,
        }
  },
  links,
  linksShown: links,
  cites: () => [],
  changed: (file, recorded, { most }) => {
    const written = new Set(recorded.touched.flatMap((t) => ('writes' in t ? [t.writes] : []))),
      out = [...written].flatMap((place) => {
        const at = nameOfPlace(file, place),
          id = file.order.find((x) => placeOf(x) === place),
          c = id === undefined ? undefined : file.lines.get(id)
        return at === undefined || c === undefined ? [] : [{ place, shownAt: at, now: cellOf(c), wrote: true as const }]
      })
    const places =
      recorded.moved > 0
        ? [{ place: totalPlace, shownAt: 'total', now: { state: 'calculated', value: file.results.total } }, ...out]
        : out
    return {
      places: places.slice(0, most),
      errors: [],
      moved: recorded.moved,
      notWritten: new Set(recorded.moved > 0 ? [totalPlace] : []),
      notes: places.length > most ? [`${places.length - most} more places changed`] : [],
    }
  },
  differences: (before, after) =>
    [...new Set([...before.order, ...after.order])].flatMap((id) => {
      const a = before.lines.get(id),
        b = after.lines.get(id),
        place = nameOfPlace(after, placeOf(id)) ?? nameOfPlace(before, placeOf(id)) ?? ''
      return a !== undefined && b !== undefined && shownText(a) === shownText(b)
        ? []
        : [
            {
              place,
              ...(a === undefined ? {} : { textBefore: shownText(a) }),
              ...(b === undefined ? {} : { textAfter: shownText(b) }),
            },
          ]
    }),
  guarded: (file) =>
    [...file.remarks.values()].map((r) => ({
      place: nameOfPlace(file, placeOf(r.line)) ?? '',
      what: r.secret ? 'speaker note' : 'comment',
      role: r.secret ? ('editor' as const) : ('commenter' as const),
      from: r.from ?? undefined,
    })),
  copy: (file, of) =>
    bytesOf(
      file,
      remarksFor(file, ranks[of.role]).map((r) => ({ ...r, from: r.from ?? of.from })),
    ),
  signedBy: (edits) =>
    edits.flatMap((e) => {
      const said = readAs(Signed, e.recorded)
      return Result.isSuccess(said) ? [said.success.remark.by] : []
    }),
  snapshotFor: (file, role) => bytesOf(file, remarksFor(file, ranks[role])),
  changeFor: (recorded, role) => {
    if (ranks[role] >= 3) return recorded
    const hides = recorded.edits.some(
      (e) =>
        e.edit === 'setSecret' ||
        e.edit === 'removeRemark' ||
        (e.edit === 'remark' && role === 'viewer') ||
        e.edit === 'putRemarkBack',
    )
    return frozen({
      ...recorded,
      edits: hides ? recorded.edits.filter((e) => !/emark|ecret/.test(e.edit)) : recorded.edits,
      undo: [],
      resultsBefore: undefined,
    })
  },
}
export const notes = serve<NotesReader, Notes>(notesType)
export const readNotes = (bytes: Uint8Array): readonly string[] => {
  const file = notesFrom(bytes)
  return file.order.map((id) => {
    const c = file.lines.get(id)
    return c === undefined ? '' : shownText(c)
  })
}
export const secretsIn = (bytes: Uint8Array): readonly string[] =>
  [...notesFrom(bytes).remarks.values()].map((r) => r.text)
export const isRefused = isRefusal

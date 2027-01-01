import { asked, notDone, type Asked } from '@office/draw/editor/effect'
import { Effect, Schema } from 'effect'
import { template } from '../model/page-drawing.ts'
import { alignOf, around, textOf, type Align } from '../model/paragraphs.ts'
import { Kept, type Answer, type Host } from './kept.ts'

const area = Schema.Struct({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite })
const sheet = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    height: Schema.Finite.check(Schema.isGreaterThan(0)),
    matrix: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
    arrangement: Schema.Struct({ angle: Schema.Finite }),
  }),
})
const letters = Schema.Struct({
  pdf: Schema.Struct({
    letters: Schema.Struct({
      text: Schema.String,
      start: Schema.Int,
      y: Schema.Finite,
      height: Schema.Finite,
      at: Schema.Array(Schema.Finite),
      countsSpaces: Schema.Boolean,
    }),
  }),
})
const content = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    line: Schema.optional(
      Schema.Struct({
        text: Schema.String,
        box: area,
        font: Schema.String,
        size: Schema.Finite,
        color: Schema.String,
        bold: Schema.Boolean,
        italic: Schema.Boolean,
        angle: Schema.Finite,
        paragraph: Schema.String,
      }),
    ),
    picture: Schema.optional(
      Schema.Struct({
        box: area,
        angle: Schema.Finite,
        pixels: Schema.Struct({ width: Schema.Int, height: Schema.Int }),
      }),
    ),
  }),
})
const link = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    link: Schema.Struct({
      target: Schema.optional(Schema.Int),
      name: Schema.optional(Schema.String),
      url: Schema.optional(Schema.String),
      bounds: Schema.Tuple([Schema.Finite, Schema.Finite, Schema.Finite, Schema.Finite]),
    }),
  }),
})
const bookmark = Schema.Struct({
  pdf: Schema.Struct({ page: Schema.Int, bookmark: Schema.Struct({ title: Schema.String, depth: Schema.Int }) }),
})
const mark = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    markup: Schema.Struct({
      kind: Schema.String,
      color: Schema.String,
      quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))),
    }),
  }),
})
const drawn = Schema.Struct({
  id: Schema.String,
  pdf: Schema.Struct({
    annotation: Schema.Union([
      Schema.Struct({
        kind: Schema.Literal('ink'),
        paths: Schema.Array(
          Schema.Array(Schema.Struct({ x: Schema.Finite, y: Schema.Finite, pressure: Schema.Finite })),
        ),
        stroke: Schema.Struct({ color: Schema.String, width: Schema.Finite }),
      }),
      Schema.Struct({ kind: Schema.Literal('stamp'), box: area, template, date: Schema.String }),
    ]),
  }),
})
const field = Schema.Struct({
  pdf: Schema.Struct({
    field: Schema.Struct({
      fieldId: Schema.String,
      name: Schema.String,
      kind: Schema.Literals(['text', 'radio', 'choice', 'checkbox']),
      value: Schema.Union([Schema.Boolean, Schema.String]),
      readOnly: Schema.Boolean,
      required: Schema.Boolean,
      maxLength: Schema.Int,
      options: Schema.Array(Schema.String),
      widgets: Schema.Array(
        Schema.Struct({
          id: Schema.String,
          page: Schema.Int,
          pageId: Schema.String,
          tab: Schema.Int,
          left: Schema.Finite,
          right: Schema.Finite,
          top: Schema.Finite,
          bottom: Schema.Finite,
          on: Schema.optional(Schema.String),
        }),
      ),
    }),
  }),
})
const picture = Schema.Struct({
  revision: Schema.Int,
  picture: Schema.String,
  notExact: Schema.optional(Schema.Array(Schema.String)),
})

export type Area = typeof area.Type
export type Letters = (typeof letters.Type)['pdf']['letters']
export type Field = (typeof field.Type)['pdf']['field']
export type Sheet = (typeof sheet.Type)['pdf'] & { readonly id: string }
export type Line = NonNullable<(typeof content.Type)['pdf']['line']> & { readonly id: string }
export interface Block extends Line {
  readonly rows: readonly Line[]
  readonly align: Align
}
export type Picture = NonNullable<(typeof content.Type)['pdf']['picture']> & { readonly id: string }
export type Link = (typeof link.Type)['pdf']['link'] & { readonly id: string }
export type Drawing = (typeof drawn.Type)['pdf']['annotation']
export interface Mark {
  readonly id: string
  readonly kind: string
  readonly boxes: readonly Area[]
  readonly drawing?: Drawing
}
export interface Content {
  readonly isEditable: boolean
  readonly lines: readonly Block[]
  readonly pictures: readonly Picture[]
}

function all<Item>(host: Host, place: string, item: Schema.Codec<Item, unknown>): Asked<Answer<readonly Item[]>> {
  return Effect.gen(function* () {
    const reply = Schema.Struct({
      revision: Schema.Int,
      objects: Schema.Array(item),
      next: Schema.optional(Schema.String),
    })
    const items: Item[] = []
    const { id } = host.view()
    let after: string | undefined
    for (;;) {
      const found = yield* asked(() =>
        host.ask('fetch', { id, what: 'object', place, limit: 500, ...(after === undefined ? {} : { after }) }, reply),
      )
      items.push(...found.objects)
      if (found.next === undefined) return { revision: found.revision, value: items }
      if (host.view().revision !== found.revision) return yield* notDone('This document has changed. Loading it again.')
      after = found.next
    }
  })
}

const shaped =
  <Item, Value>(
    host: Host,
    item: Schema.Codec<Item, unknown>,
    prefix: string,
    shape: (items: readonly Item[]) => Value,
  ) =>
  (key: string): Asked<Answer<Value>> =>
    Effect.map(all(host, prefix + key, item), ({ revision, value }) => ({ revision, value: shape(value) }))

function reachedBy(points: readonly { readonly x: number; readonly y: number }[]): Area {
  const across = points.map(({ x }) => x)
  const down = points.map(({ y }) => y)
  const [x, y] = [Math.min(...across), Math.min(...down)]
  return { x, y, width: Math.max(...across) - x, height: Math.max(...down) - y }
}
const corners = (quad: readonly number[]): readonly { readonly x: number; readonly y: number }[] =>
  [0, 2, 4, 6].map((i) => ({ x: quad[i] ?? 0, y: quad[i + 1] ?? 0 }))

function marksOn(host: Host, page: string): Asked<Answer<readonly Mark[]>> {
  return Effect.gen(function* () {
    const [marks, drawings] = yield* Effect.all(
      [all(host, 'pdf.markup ' + page, mark), all(host, 'pdf.annotations ' + page, drawn)],
      { concurrency: 'unbounded' },
    )
    return {
      revision: Math.min(marks.revision, drawings.revision),
      value: [
        ...marks.value.map(({ id, pdf: { markup } }) => ({
          id,
          kind: markup.kind,
          boxes: markup.quads.map((quad) => reachedBy(corners(quad))),
        })),
        ...drawings.value.map(({ id, pdf: { annotation } }) => ({
          id,
          kind: annotation.kind,
          boxes: annotation.kind === 'stamp' ? [annotation.box] : annotation.paths.map(reachedBy),
          drawing: annotation,
        })),
      ],
    }
  })
}

function blocksOf(lines: readonly Line[]): readonly Block[] {
  const groups = new Map<string, readonly Line[]>()
  for (const line of lines) groups.set(line.paragraph, [...(groups.get(line.paragraph) ?? []), line])
  return Array.from(groups.values()).flatMap((rows) => {
    const [first] = rows
    if (first === undefined) return []
    return [
      { ...first, rows, text: textOf(rows), box: around(rows.map(({ box }) => box)), align: alignOf(rows) ?? 'left' },
    ]
  })
}

function contentOf(host: Host, page: string): Asked<Answer<Content>> {
  return Effect.gen(function* () {
    if (host.canDo?.('editPageText') !== true)
      return { revision: host.view().revision, value: { isEditable: false, lines: [], pictures: [] } }
    const { revision, value } = yield* all(host, 'pdf.content ' + page, content)
    return {
      revision,
      value: {
        isEditable: true,
        lines: blocksOf(value.flatMap(({ id, pdf: { line } }) => (line === undefined ? [] : [{ ...line, id }]))),
        pictures: value.flatMap(({ id, pdf: { picture: shown } }) => (shown === undefined ? [] : [{ ...shown, id }])),
      },
    }
  })
}

export function pageReads(host: Host, measured: (sheets: readonly Sheet[]) => void) {
  const draw = (place: string) =>
    Effect.map(
      asked(() => host.ask('fetch', { id: host.view().id, what: 'picture', place }, picture)),
      ({ revision, ...value }) => ({ revision, value }),
    )
  const pictures = new Kept(host, draw)
  return Object.freeze({
    pictures,
    extraPictures: new Kept(host, (place) => Effect.andThen(pictures.settled, draw(place))),
    sheets: new Kept(
      host,
      shaped(host, sheet, 'pdf.', (items) => {
        const sheets = items.map(({ id, pdf }) => ({ ...pdf, id }))
        measured(sheets)
        return sheets
      }),
    ),
    letters: new Kept(
      host,
      shaped(host, letters, 'pdf.letters ', (items) => items.map((item) => item.pdf.letters)),
    ),
    contents: new Kept(host, (page) => contentOf(host, page)),
    links: new Kept(
      host,
      shaped(host, link, 'pdf.links ', (items) => items.map(({ id, pdf }) => ({ ...pdf.link, id }))),
    ),
    marks: new Kept(host, (page) => marksOn(host, page)),
    fields: new Kept(
      host,
      shaped(host, field, 'pdf.', (items) => items.map((item) => item.pdf.field)),
    ),
    bookmarks: new Kept(
      host,
      shaped(host, bookmark, 'pdf.', (items) => items.map(({ pdf }) => ({ ...pdf.bookmark, page: pdf.page }))),
    ),
  })
}
export type PageReads = ReturnType<typeof pageReads>

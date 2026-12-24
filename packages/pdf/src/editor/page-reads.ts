import { z } from 'zod'
import { template } from '../model/page-drawing.ts'
import { alignOf, around, textOf, type Align } from '../model/paragraphs.ts'
import { Kept, type Answer, type Host } from './kept.ts'

const area = z.object({ x: z.number(), y: z.number(), width: z.number(), height: z.number() })
const sheet = z.object({
  id: z.string(),
  pdf: z.object({
    width: z.number().positive(),
    height: z.number().positive(),
    matrix: z.array(z.number()).length(6).readonly(),
    arrangement: z.object({ angle: z.number() }),
  }),
})
const letters = z.object({
  pdf: z.object({
    letters: z.object({
      text: z.string(),
      start: z.int(),
      y: z.number(),
      height: z.number(),
      at: z.array(z.number()),
      countsSpaces: z.boolean(),
    }),
  }),
})
const content = z.object({
  id: z.string(),
  pdf: z.object({
    line: z
      .object({
        text: z.string(),
        box: area,
        font: z.string(),
        size: z.number(),
        color: z.string(),
        bold: z.boolean(),
        italic: z.boolean(),
        angle: z.number(),
        paragraph: z.string(),
      })
      .optional(),
    picture: z
      .object({ box: area, angle: z.number(), pixels: z.object({ width: z.int(), height: z.int() }) })
      .optional(),
  }),
})
const link = z.object({
  id: z.string(),
  pdf: z.object({
    link: z.object({
      target: z.int().optional(),
      name: z.string().optional(),
      url: z.string().optional(),
      bounds: z.tuple([z.number(), z.number(), z.number(), z.number()]),
    }),
  }),
})
const bookmark = z.object({
  pdf: z.object({ page: z.int(), bookmark: z.object({ title: z.string(), depth: z.int() }) }),
})
const mark = z.object({
  id: z.string(),
  pdf: z.object({
    markup: z.object({ kind: z.string(), color: z.string(), quads: z.array(z.array(z.number()).length(8)) }),
  }),
})
const drawn = z.object({
  id: z.string(),
  pdf: z.object({
    annotation: z.union([
      z.object({
        kind: z.literal('ink'),
        paths: z.array(z.array(z.object({ x: z.number(), y: z.number(), pressure: z.number() }))),
        stroke: z.object({ color: z.string(), width: z.number() }),
      }),
      z.object({ kind: z.literal('stamp'), box: area, template, date: z.string() }),
    ]),
  }),
})
const field = z.object({
  pdf: z.object({
    field: z.object({
      fieldId: z.string(),
      name: z.string(),
      kind: z.enum(['text', 'radio', 'choice', 'checkbox']),
      value: z.union([z.boolean(), z.string()]),
      readOnly: z.boolean(),
      required: z.boolean(),
      maxLength: z.int(),
      options: z.array(z.string()),
      widgets: z.array(
        z.object({
          id: z.string(),
          page: z.int(),
          pageId: z.string(),
          tab: z.int(),
          left: z.number(),
          right: z.number(),
          top: z.number(),
          bottom: z.number(),
          on: z.string().optional(),
        }),
      ),
    }),
  }),
})
const picture = z.object({ revision: z.int(), picture: z.string(), notExact: z.array(z.string()).optional() })

export type Area = z.infer<typeof area>
export type Letters = z.infer<typeof letters>['pdf']['letters']
export type Field = z.infer<typeof field>['pdf']['field']
export type Sheet = z.infer<typeof sheet>['pdf'] & { readonly id: string }
export type Line = NonNullable<z.infer<typeof content>['pdf']['line']> & { readonly id: string }
export interface Block extends Line {
  readonly rows: readonly Line[]
  readonly align: Align
}
export type Picture = NonNullable<z.infer<typeof content>['pdf']['picture']> & { readonly id: string }
export type Link = z.infer<typeof link>['pdf']['link'] & { readonly id: string }
export type Drawing = z.infer<typeof drawn>['pdf']['annotation']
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

async function all<Item>(host: Host, place: string, item: z.ZodType<Item>): Promise<Answer<readonly Item[]>> {
  const reply = z.object({ revision: z.int(), objects: z.array(item), next: z.string().optional() })
  const items: Item[] = []
  const { id } = host.view()
  let after: string | undefined
  for (;;) {
    const found = await host.ask(
      'fetch',
      { id, what: 'object', place, limit: 500, ...(after === undefined ? {} : { after }) },
      reply,
    )
    items.push(...found.objects)
    if (found.next === undefined) return { revision: found.revision, value: items }
    if (host.view().revision !== found.revision) throw Error('This document has changed. Loading it again.')
    after = found.next
  }
}

const shaped =
  <Item, Value>(host: Host, item: z.ZodType<Item>, prefix: string, shape: (items: readonly Item[]) => Value) =>
  async (key: string): Promise<Answer<Value>> => {
    const { revision, value } = await all(host, prefix + key, item)
    return { revision, value: shape(value) }
  }

function reachedBy(points: readonly { readonly x: number; readonly y: number }[]): Area {
  const across = points.map(({ x }) => x)
  const down = points.map(({ y }) => y)
  const [x, y] = [Math.min(...across), Math.min(...down)]
  return { x, y, width: Math.max(...across) - x, height: Math.max(...down) - y }
}
const corners = (quad: readonly number[]): readonly { readonly x: number; readonly y: number }[] =>
  [0, 2, 4, 6].map((i) => ({ x: quad[i] ?? 0, y: quad[i + 1] ?? 0 }))

async function marksOn(host: Host, page: string): Promise<Answer<readonly Mark[]>> {
  const [marks, drawings] = await Promise.all([
    all(host, 'pdf.markup ' + page, mark),
    all(host, 'pdf.annotations ' + page, drawn),
  ])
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

async function contentOf(host: Host, page: string): Promise<Answer<Content>> {
  if (host.canDo?.('editPageText') !== true)
    return { revision: host.view().revision, value: { isEditable: false, lines: [], pictures: [] } }
  const { revision, value } = await all(host, 'pdf.content ' + page, content)
  return {
    revision,
    value: {
      isEditable: true,
      lines: blocksOf(value.flatMap(({ id, pdf: { line } }) => (line === undefined ? [] : [{ ...line, id }]))),
      pictures: value.flatMap(({ id, pdf: { picture: shown } }) => (shown === undefined ? [] : [{ ...shown, id }])),
    },
  }
}

export function pageReads(host: Host, measured: (sheets: readonly Sheet[]) => void) {
  const draw = async (place: string) => {
    const { revision, ...value } = await host.ask('fetch', { id: host.view().id, what: 'picture', place }, picture)
    return { revision, value }
  }
  const pictures = new Kept(host, draw)
  return Object.freeze({
    pictures,
    extraPictures: new Kept(host, async (place) => {
      await pictures.settled()
      return draw(place)
    }),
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

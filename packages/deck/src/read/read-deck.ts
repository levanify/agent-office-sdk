import { proofing } from '../model/proofing.ts'
import { formatTarget, groupsFor, sourceFormat, transferable } from '../model/format-transfer.ts'
import { paletteOf } from '../model/colour.ts'
import { readFill } from '../model/read-fill.ts'
import { readLine, readEffects } from '../model/read-look.ts'
import { element } from '@office/ooxml'
import { textAt } from '../model/targets.ts'
import { textFormats } from './text-formats.ts'
import { numberDetails } from '../model/slide-numbers.ts'
import { skippedSlide } from '../model/slide-visibility.ts'
import { designLayouts, designInfo } from '../model/design-layouts.ts'
import { designFor } from '../model/theme-tokens.ts'
import { printMaster } from '../model/print-master.ts'
import { isRefusal, refuse, placeFrom, type Place, type Refusal, type Role } from '@office/core'
import { fitRanges } from '../layout/fit-ranges.ts'
import { drawPage } from '../layout/draw-page.ts'
import {
  chartInputs,
  openChart,
  ParagraphCache,
  type FontBook,
  type SessionRead,
  type SourceKind,
  type TraceStep,
} from '@office/draw'
import { hidesNothing, shownDeck } from '../model/shown-deck.ts'
import type { DeckReader } from '../model/deck.ts'
import { contentOf, seesNotes, type Content, type TextEntry } from './content.ts'
import { marker } from './marks.ts'
import { outlineOf, type OutlineEntry } from './outline.ts'
import { embeddedFile, embeddedFileOf } from './embedded-file.ts'
import { found, partOf, placeOf } from './places.ts'
import { traceOf } from './trace.ts'
import { slideBackground } from '../model/slide-background.ts'
import { surroundings } from '../model/inherit.ts'
import { anchorOf, slideAddress } from '../model/address.ts'
import { commentAnchor, commentHome } from '../model/comment-anchor.ts'

export interface ReadAsk extends Pick<SessionRead, 'historyDisplay'> {
  readonly what: 'outline' | 'content' | 'object' | 'comments' | 'trace' | 'checks' | 'macros' | 'addIns'
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly role: Role
  readonly only?: SourceKind | undefined
}
export interface ReadComment {
  readonly id: string
  readonly place: string
  readonly by: string
  readonly text: string
  readonly open: boolean
  readonly at?: string
  readonly replyTo?: string
}
export interface DeckPart extends Partial<Content> {
  readonly objects?: readonly TextEntry[]
  readonly outline?: readonly OutlineEntry[]
  readonly comments?: readonly ReadComment[]
  readonly sources?: readonly TraceStep[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
interface Cut<T> {
  readonly items: readonly T[]
  readonly next: { readonly next?: string }
}
function cut<T>(all: readonly T[], { after, limit }: ReadAsk): Cut<T> {
  const from = after === undefined ? 0 : Number(after),
    end = from + limit
  return { items: all.slice(from, end), next: end < all.length ? { next: String(end) } : {} }
}
function marksOf(deck: DeckReader, anchors: readonly (string | undefined)[]): ReadonlyMap<Place, string> {
  const markOf = marker(deck)
  return new Map(
    anchors.flatMap((anchor) => {
      const place = anchor === undefined ? undefined : placeFrom(anchor),
        mark = place === undefined ? undefined : markOf(place)
      return place === undefined || mark === undefined ? [] : [[place, mark] as const]
    }),
  )
}
export function read(full: DeckReader, asked: ReadAsk, fonts?: FontBook): DeckPart | Refusal {
  const ask = { ...asked, place: partOf(asked.place) }
  const deck = seesNotes(ask.role) || ask.what === 'comments' || hidesNothing(full) ? full : shownDeck(full, [])
  if (ask.what === 'object' && ask.place?.startsWith('Chart data of ')) {
    const place = ask.place.slice('Chart data of '.length),
      where = found(deck, place)
    if (isRefusal(where)) return where
    if (where.shape?.kind !== 'chart' || where.cell !== undefined) return refuse('invalid', 'Choose a chart')
    const id = anchorOf(where),
      files = deck.charts.files(id),
      opened = files === undefined ? undefined : openChart(files)
    if (opened === undefined || opened.kind === 'kept') return refuse('unsupported', 'The chart data could not be read')
    const text = chartInputs(opened.chart)
    if (text === undefined)
      return refuse('unsupported', 'Chart data is available for ordinary series and scatter points only')
    const { items, next } = cut([{ id, place, kind: 'chartData', text }], ask)
    return { objects: items, marks: marksOf(deck, [id]), ...next }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Proofing ')) {
    if (!seesNotes(ask.role)) return refuse('not_allowed', 'Only editors can request corrections')
    const [, language, name] = /^Proofing (en-US|en-GB) of (.+)$/.exec(ask.place) ?? []
    if ((language !== 'en-US' && language !== 'en-GB') || name === undefined)
      return refuse('invalid', 'Name a language and slide or Deck')
    const where = name === 'Deck' ? undefined : found(deck, name)
    if (isRefusal(where)) return where
    if (where && (where.shape !== undefined || where.notes)) return refuse('invalid', 'Choose a slide or Deck')
    const first = Number(ask.after ?? '0')
    const objects: TextEntry[] = []
    let index = 0
    for (const { id, place, fix } of proofing(deck, where ? [where.slide] : deck.slides, language)) {
      if (index++ < first) continue
      if (objects.length >= ask.limit)
        return {
          objects,
          marks: marksOf(
            deck,
            objects.map((o) => o.id),
          ),
          next: String(first + objects.length),
        }
      objects.push({ id, place, kind: 'proofing', text: JSON.stringify(fix) })
    }
    return {
      objects,
      marks: marksOf(
        deck,
        objects.map((o) => o.id),
      ),
    }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Format of ')) {
    const target = formatTarget(deck, ask.place.slice('Format of '.length))
    if (isRefusal(target)) return target
    const formats = sourceFormat(deck, target)
    if (isRefusal(formats)) return formats
    const id = anchorOf(target.found),
      place = deck.addressOf(id),
      around = surroundings(deck, target.slide.path)
    if (place === undefined || around === undefined) return refuse('invalid', 'Name a shape or a table cell')
    const palette = paletteOf(around)
    const attributes = groupsFor(target).filter((key) => transferable(formats[key]))
    const info = {
      attributes,
      fill: attributes.includes('fill') ? readFill(formats.fill, palette) : undefined,
      line: attributes.includes('line') ? (readLine(formats.line, palette) ?? null) : undefined,
      effects: attributes.includes('effects')
        ? readEffects(element('p:spPr', {}, [formats.effects]), palette)
        : undefined,
    }
    return { objects: [{ id, place, kind: 'format', text: JSON.stringify(info) }], marks: marksOf(deck, [id]) }
  }
  if (ask.what === 'object' && ask.place?.startsWith(embeddedFileOf)) {
    const entry = embeddedFile(deck, ask.place.slice(embeddedFileOf.length), ask.role)
    return isRefusal(entry) ? entry : { objects: [entry], marks: marksOf(deck, [entry.id]) }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Text fit of ')) {
    const where = textAt(deck, ask.place.slice('Text fit of '.length))
    if (isRefusal(where)) return where
    if (!fonts) return refuse('unsupported', 'Supply presentation fonts to measure text')
    const id = anchorOf(where.found),
      place = deck.addressOf(id)
    const drawn = drawPage(deck, where.slide, new ParagraphCache(fonts))?.shapes.find(
      (shape) => shape.id === where.shape.id,
    )
    if (place === undefined || where.found.cell !== undefined || !drawn?.text)
      return refuse('invalid', 'Choose a text shape')
    const first = Number(ask.after ?? '0'),
      objects: TextEntry[] = []
    let index = 0
    for (const range of fitRanges(drawn.text, drawn.position.height)) {
      if (index++ < first) continue
      if (objects.length === ask.limit) return { objects, next: String(index - 1), marks: marksOf(deck, [id]) }
      objects.push({ id, place, kind: 'textFit', text: JSON.stringify(range) })
    }
    return { objects, marks: marksOf(deck, [id]) }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Text format of ')) {
    const where = textAt(deck, ask.place.slice('Text format of '.length))
    if (isRefusal(where)) return where
    const id = anchorOf(where.found)
    const place = deck.addressOf(id)
    if (place === undefined || where.found.mark !== undefined)
      return refuse('invalid', 'Name a shape or a table cell, such as Text format of Slide 1/Title 1')
    const { items, next } = cut(textFormats(deck, where), ask)
    return {
      objects: items.map((format) => ({ id, place, kind: 'textRun', text: JSON.stringify(format) })),
      marks: marksOf(deck, [id]),
      ...next,
    }
  }
  if (ask.what === 'object' && ask.place === 'Slide numbers') {
    const { items, next } = cut(deck.slides, ask)
    return {
      objects: items.map((slide) => ({
        id: slide.id,
        kind: 'slideNumber',
        place: slideAddress(deck, slide),
        text: JSON.stringify(numberDetails(deck, slide)),
      })),
      marks: marksOf(
        deck,
        items.map((s) => s.id),
      ),
      ...next,
    }
  }
  if (ask.what === 'object' && ask.place === 'Slide sections') {
    const { items, next } = cut(deck.sections, ask)
    const members = Map.groupBy(deck.slides, (s) => s.section)
    return {
      objects: items.map((section) => {
        const group = members.get(section.id) ?? []
        const info = {
          name: section.name,
          collapsed: section.collapsed === true,
          slides: group.map((s) => s.id),
          firstPlayable: group.find((s) => !skippedSlide(deck.tree(s.path)))?.id ?? null,
        }
        return { id: section.id, kind: 'slideSection', place: 'Slide sections', text: JSON.stringify(info) }
      }),
      marks: new Map(),
      ...next,
    }
  }
  if (ask.what === 'object' && ask.place === 'Slide designs') {
    if (!seesNotes(ask.role)) return refuse('not_allowed', 'Only editors can inspect slide templates')
    const { items, next } = cut(designLayouts(deck), ask)
    return {
      objects: items.map((item) => ({
        id: 'layout-' + item.id,
        kind: 'slideLayout',
        place: 'Slide designs',
        text: JSON.stringify(designInfo(deck, item)),
      })),
      marks: new Map(),
      ...next,
    }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Theme of ')) {
    const where = found(deck, ask.place.slice('Theme of '.length))
    if (isRefusal(where)) return where
    if (where.shape !== undefined || where.notes === true)
      return refuse('invalid', 'Name a slide, such as Theme of Slide 1')
    const { slide } = where
    const design = designFor(deck, slide)
    if (design === undefined) return refuse('invalid', 'This slide has no theme')
    const visible = seesNotes(ask.role) ? design : { colors: design.colors, slides: design.slides }
    return {
      objects: [
        { id: slide.id, place: 'Theme of ' + slideAddress(deck, slide), kind: 'theme', text: JSON.stringify(visible) },
      ],
      marks: new Map(),
    }
  }
  if (ask.what === 'object' && ask.place?.startsWith('Background of ')) {
    const name = ask.place.slice('Background of '.length)
    const where = found(deck, name)
    if (isRefusal(where)) return where
    if (where.shape !== undefined || where.notes === true)
      return refuse('invalid', 'Name a slide, such as Background of Slide 1')
    const { slide } = where
    const around = surroundings(deck, slide.path)
    if (around === undefined) return refuse('invalid', 'The slide has no content')
    const { source, fill } = slideBackground(around)
    const visible =
      fill.kind === 'picture'
        ? { kind: fill.kind, crop: fill.crop, opacity: fill.opacity, embedded: fill.media !== undefined }
        : fill
    return {
      objects: [
        {
          id: slide.id,
          place: 'Background of ' + slideAddress(deck, slide),
          kind: 'background',
          text: JSON.stringify({ source, fill: visible }),
        },
      ],
      marks: new Map(),
    }
  }
  if (ask.what === 'object' && (ask.place === 'Notes Master' || ask.place === 'Handout Master')) {
    if (!seesNotes(ask.role)) return refuse('not_allowed', 'Only editors can inspect print templates')
    const kind = ask.place === 'Notes Master' ? 'notes' : 'handout'
    return {
      objects: [
        { id: kind + 'Master', place: ask.place, kind: 'printMaster', text: JSON.stringify(printMaster(deck, kind)) },
      ],
      marks: new Map(),
    }
  }
  const original = ask.historyDisplay === '2026-12-19'
  switch (ask.what) {
    case 'outline': {
      const all = outlineOf(deck, ask.place, original)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return {
        outline: items,
        marks: marksOf(
          deck,
          items.map((o) => o.id),
        ),
        ...next,
      }
    }
    case 'object':
    case 'content': {
      const all = contentOf(deck, ask.place, ask.role, original)
      if (isRefusal(all)) return all
      const { items, next } = cut(all.text, ask),
        here = ask.place === undefined ? undefined : placeOf(deck, ask.place)
      return {
        ...(ask.what === 'object' ? { objects: items } : { ...all, text: items }),
        marks: marksOf(deck, [here, ...items.map((t) => t.id)]),
        ...next,
      }
    }
    case 'comments': {
      const all = commentsOf(deck, ask)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return { comments: items, marks: new Map(), ...next }
    }
    case 'checks':
    case 'macros':
    case 'addIns':
      return refuse('unsupported', 'Only a workbook has checks, macros and add-in formulas to read')
    case 'trace': {
      const all = traceOf(deck, ask.place, ask.only)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return {
        sources: items,
        marks: marksOf(
          deck,
          items.map((s) => placeOf(deck, s.place)),
        ),
        ...next,
      }
    }
  }
}
function commentsOf(deck: DeckReader, { role, place }: ReadAsk): readonly ReadComment[] | Refusal {
  const quoted = place === undefined ? undefined : commentAnchor(deck, place),
    only = place === undefined || quoted !== undefined ? undefined : found(deck, place)
  if (isRefusal(only)) return only
  if (role === 'viewer') return []
  const asked = quoted ?? (only === undefined ? undefined : anchorOf(only)),
    home = asked === undefined ? undefined : commentHome(deck, asked)
  return deck.margin.comments
    .filter((c) => home === undefined || `${commentHome(deck, c.at)}/`.startsWith(`${home}/`))
    .flatMap((c) => {
      const at = deck.addressOf(c.at) ?? 'A place that was deleted'
      return [
        { id: c.id, place: at, by: c.byName, text: c.text, open: c.open, at: c.when },
        ...c.replies.map((r) => ({
          id: r.id,
          place: at,
          by: r.byName,
          text: r.text,
          open: c.open,
          at: r.when,
          replyTo: c.id,
        })),
      ]
    })
}

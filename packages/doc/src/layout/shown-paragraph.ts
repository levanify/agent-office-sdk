import { indexLabels } from '../model/index-marks.ts'
import type { LineSpacing, Paragraph, TabStop, TextRun } from '@office/draw'
import { child, type Element } from '@office/ooxml'
import { fieldName, type Field, type Piece } from '../model/inline.ts'
import { linkGoal } from '../model/link-goals.ts'
import { bookmarkAsked, fieldLocked } from '../model/page-fields.ts'
import type { BlockId } from '../model/ids.ts'
import type { ListLabel } from '../model/numbering.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { finishedRun, type RunFormat } from '../model/run-format.ts'
import { idOf } from '../model/tree.ts'
import { fontsOf, Kept, type LayoutWork } from './layout-work.ts'
import { floatingIn, inlineObject, isUnseen, type InlineObject } from './objects.ts'
import type { Floating } from './strips.ts'
import { textRuns } from './text-runs.ts'

export interface Segment {
  readonly from: number
  readonly to: number
  readonly at: number
  readonly end: number
}
export interface ShownParagraph {
  readonly paragraph: Paragraph
  readonly format: ParagraphFormat
  readonly style: string | undefined
  readonly segments: readonly Segment[]
  readonly notes: readonly { readonly at: number; readonly id: string }[]
  readonly breaks: readonly { readonly at: number; readonly kind: 'page' | 'column' }[]
  readonly objects: readonly { readonly at: number; readonly object: InlineObject }[]
  readonly floats: readonly Floating[]
  readonly notExact: readonly string[]
  readonly unseen: boolean
}
const leaders: ReadonlyMap<string, string> = new Map([
  ['dot', '.'],
  ['hyphen', '-'],
  ['underscore', '_'],
  ['heavy', '_'],
  ['middleDot', '·'],
])
const alignments = {
  left: 'left',
  center: 'center',
  right: 'right',
  both: 'justify',
  distribute: 'distributed',
} as const
export const noteKey = (node: Element): string =>
  `${node.name === 'w:endnoteReference' ? 'e' : 'f'}${node.attributes['w:id'] ?? ''}`

const noPageYet = (field: Field, stored: string): boolean =>
  fieldName(field.code) === 'PAGEREF' && /^(?:, )?\?$/.test(stored.trim())
function fieldShown(
  field: Field,
  stored: string,
  { continuous, values }: LayoutWork,
  block: BlockId | undefined,
): string {
  if (continuous === true) return noPageYet(field, stored) ? '' : stored
  if (fieldLocked(field)) return stored
  switch (fieldName(field.code)) {
    case 'PAGE':
      return values.at(block).page
    case 'NUMPAGES':
      return values.pages()
    case 'SECTIONPAGES':
      return values.at(block).sectionPages
    case 'SECTION':
      return values.at(block).section
    case 'PAGEREF': {
      const to = bookmarkAsked(field, stored)
      return (to === undefined ? undefined : values.pageOf(to)) ?? (stored === '' ? '?' : stored)
    }
    default:
      return stored
  }
}
const live: ReadonlySet<string> = new Set(['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF'])
const sameField = (a: Piece | undefined, b: Piece): boolean =>
  a?.field !== undefined && a.field.start === b.field?.start

const labelsIn = (p: Element, work: LayoutWork, block: BlockId | undefined) =>
  work.continuous === true
    ? undefined
    : indexLabels(p, (seat) => fieldShown({ ...seat, simple: true }, '?', work, block))

export function keyOf(p: Element, label: ListLabel | undefined, work: LayoutWork): string {
  const inline = work.doc.inline(p),
    notes = inline.pieces
      .filter((x) => x.kind === 'note')
      .map((x) => work.noteNumbers.get(noteKey(x.node)) ?? '')
      .join()
  const labels = labelsIn(p, work, idOf(p))
  const pages = !work.doc.holds(p).fields
    ? ''
    : inline.pieces
        .flatMap((x) =>
          x.field !== undefined && live.has(fieldName(x.field.code))
            ? [labels?.get(x.field.start) ?? fieldShown(x.field, x.text, work, idOf(p))]
            : [],
        )
        .join()
  return `${label?.text ?? ''}|${label?.depth ?? ''}|${work.on ?? ''}|${work.path}|${notes}|${pages}|${work.noteShown}|${work.doc.holds(p).objects ? work.doc.resources : ''}`
}

export function shownParagraph(p: Element, work: LayoutWork): ShownParagraph {
  const { doc, memory } = work,
    id = idOf(p),
    label = id === undefined ? undefined : doc.label(id),
    key = keyOf(p, label, work),
    known = memory.paragraphs.get(p)
  const fits =
      known !== undefined &&
      known.from === doc.formatting &&
      known.hyphenation === work.rules.hyphenation &&
      known.inside === work.inside &&
      known.byKey.size < 2000,
    byKey = fits ? known.byKey : new Kept<string, ShownParagraph>(),
    found = byKey.get(key)
  if (found !== undefined) return found
  const value = build(p, label, work)
  byKey.keep(key, value)
  if (!fits)
    memory.paragraphs.set(p, { hyphenation: work.rules.hyphenation, from: doc.formatting, inside: work.inside, byKey })
  return value
}

function build(p: Element, label: ListLabel | undefined, work: LayoutWork): ShownParagraph {
  const { doc, inside } = work,
    block = idOf(p),
    { formatting } = doc,
    format = formatting.paragraph(p, inside),
    mark = formatting.mark(p, inside),
    on = format.fill ?? work.on
  const marginTabs = new Map<number, Pick<TabStop, 'align' | 'leader'>>(),
    runs: TextRun[] = [],
    segments: Segment[] = [],
    notes: { readonly at: number; readonly id: string }[] = [],
    breaks: { readonly at: number; readonly kind: 'page' | 'column' }[] = [],
    objects: { readonly at: number; readonly object: InlineObject }[] = [],
    floats: Floating[] = [],
    notExact = new Set<string>()
  let at = 0
  const write = (
    text: string,
    look: RunFormat,
    piece: Piece | undefined,
    link?: string,
    box?: TextRun['box'],
  ): void => {
    if (text === '') return
    runs.push(
      ...textRuns(text, look, on, {
        link,
        box,
        note: (why) => {
          notExact.add(why)
        },
      }),
    )
    segments.push({ from: at, to: at + text.length, at: piece?.from ?? 0, end: piece?.to ?? 0 })
    at += text.length
  }
  const first = label === undefined ? 0 : writeLabel(label, p, mark, work, (text, look) => write(text, look, undefined))
  const labels = labelsIn(p, work, block)
  const { pieces } = doc.inline(p),
    looks = new Map<Element | undefined, RunFormat>()
  pieces.forEach((piece, i) => {
    if (piece.deleted !== undefined) return
    if (piece.kind === 'tab' && work.continuous === true && endsInNoPage(pieces, i)) return
    const look = looks.get(piece.run) ?? formatting.run(piece.run, p, inside, work.rules.hyphenation?.language)
    looks.set(piece.run, look)
    if (look.hidden) return
    const link = linkGoal(doc, work.path, piece)
    if ((piece.kind === 'page' || piece.kind === 'column') && work.path !== doc.main) return
    if (piece.kind === 'page' || piece.kind === 'column') {
      breaks.push({ at, kind: piece.kind })
      write('\v', look, piece)
      return
    }
    if (piece.kind === 'note') {
      const id = noteKey(piece.node)
      notes.push({ at, id })
      write(work.noteNumbers.get(id) ?? '', look, piece)
      return
    }
    if (piece.kind === 'object') {
      if (isUnseen(piece.node)) return
      const floating = floatingIn(piece.node, work)
      if (floating !== undefined) {
        floats.push(floating.value)
        floating.notExact.forEach((n) => notExact.add(n))
        return
      }
      const object = inlineObject(piece.node, work, (run) => formatting.run(run, p, inside).hidden)
      object.notExact.forEach((n) => notExact.add(n))
      if (object.text !== undefined) {
        write(object.text, look, piece)
        return
      }
      objects.push({ at, object })
      write('\uFFFC', look, piece, link, { width: object.width, height: object.height })
      return
    }
    if (piece.field !== undefined && piece.kind !== 'tab') {
      const begins = !sameField(pieces[i - 1], piece),
        stored = begins ? storedFrom(pieces, i) : '',
        next = begins ? (labels?.get(piece.field.start) ?? fieldShown(piece.field, stored, work, block)) : ''
      if (next !== stored && begins) {
        write(next, look, piece, link)
        return
      }
      if (!begins && changedField(pieces, i, work, block)) return
    }
    if (piece.kind === 'mark') {
      write(
        piece.node.name.endsWith('Ref')
          ? work.noteShown
          : piece.node.name === 'w:pgNum'
            ? work.values.at(block).page
            : '',
        look,
        piece,
      )
      return
    }
    if (piece.node.name === 'w:ptab') {
      const { 'w:alignment': align = 'left', 'w:leader': leader = 'none' } = piece.node.attributes
      marginTabs.set(at, {
        align: align === 'center' || align === 'right' ? align : 'left',
        leader: leaders.get(leader),
      })
    }
    write(piece.text, look, piece, link)
  })
  const last = breaks.at(-1)
  if (last !== undefined && last.at === at - 1 && (work.rules.version >= 15 || runs.length === 1)) {
    runs.pop()
    at--
  }
  if (format.framed) notExact.add('A paragraph in a frame is drawn in the text')
  return {
    paragraph: { ...paragraphFor(format, runs, mark, first, work), ...(marginTabs.size === 0 ? {} : { marginTabs }) },
    format,
    style: formatting.styleOf(p),
    segments,
    notes,
    breaks,
    objects,
    floats,
    notExact: [...notExact],
    unseen: mark.hidden && runs.length === 0 && floats.length === 0,
  }
}
function endsInNoPage(pieces: readonly Piece[], tab: number): boolean {
  const field = pieces[tab + 1]?.field
  return field !== undefined && noPageYet(field, storedFrom(pieces, tab + 1))
}
function storedFrom(pieces: readonly Piece[], from: number): string {
  let text = ''
  for (let i = from; i < pieces.length; i++) {
    const piece = pieces[i]
    if (piece === undefined || (i > from && !sameField(pieces[i - 1], piece))) break
    text += piece.text
  }
  return text
}
function changedField(pieces: readonly Piece[], at: number, work: LayoutWork, block: BlockId | undefined): boolean {
  let from = at
  while (from > 0) {
    const piece = pieces[from]
    if (piece === undefined || !sameField(pieces[from - 1], piece)) break
    from--
  }
  const field = pieces[from]?.field,
    stored = storedFrom(pieces, from)
  return field !== undefined && fieldShown(field, stored, work, block) !== stored
}
function writeLabel(
  label: ListLabel,
  p: Element,
  mark: RunFormat,
  work: LayoutWork,
  write: (text: string, look: RunFormat) => void,
): number {
  const { level, text } = label,
    look = finishedRun({ ...work.doc.formatting.markLayers(p, work.inside), underline: undefined, ...level.run }),
    suffix = level.after === 'tab' ? '\t' : level.after === 'space' ? ' ' : ''
  if (look.hidden) return 0
  write(text, look)
  if (text !== '' || suffix === '\t') write(suffix, { ...mark, underline: undefined, strike: false })
  if (level.align === 'left' || text === '') return 0
  const width = fontsOf(work).width(text, { family: look.font, bold: look.bold, italic: look.italic }) * look.size
  return level.align === 'right' ? -width : -width / 2
}
function paragraphFor(
  format: ParagraphFormat,
  runs: readonly TextRun[],
  mark: RunFormat,
  shift: number,
  work: LayoutWork,
): Paragraph {
  const line: LineSpacing =
    format.lineRule === 'auto'
      ? { kind: 'percent', value: format.line * 100 }
      : { kind: format.lineRule === 'exact' ? 'exactly' : 'at_least', value: format.line }
  const tabs = format.tabs
    .flatMap((t): readonly TabStop[] =>
      t.kind === 'bar'
        ? []
        : [{ at: t.at, align: t.kind, leader: t.leader === undefined ? undefined : (leaders.get(t.leader) ?? '.') }],
    )
    .sort((a, b) => a.at - b.at)
  return {
    hyphenation: format.noHyphens ? undefined : work.rules.hyphenation,
    runs,
    empty: { font: { family: mark.font, bold: mark.bold, italic: mark.italic }, size: mark.size },
    align: alignments[format.align],
    left: format.left,
    right: format.right,
    first: format.first + shift,
    line,
    before: 0,
    after: 0,
    tabs,
    tabEvery: work.rules.tabEvery,
    rightToLeft: format.rightToLeft,
    justify: work.rules.justify,
  }
}
export const sectionBreakIn = (p: Element): boolean => child(child(p, 'w:pPr'), 'w:sectPr') !== undefined

export function docOffset(segments: readonly Segment[], drawn: number): number {
  const s =
    segments.find((x) => drawn >= x.from && drawn < x.to && x.end > x.at) ??
    segments.findLast((x) => x.to <= drawn) ??
    segments[0]
  return s === undefined
    ? 0
    : drawn >= s.to
      ? s.end
      : Math.min(s.end, s.at + (s.to - s.from === s.end - s.at ? drawn - s.from : 0))
}
export function drawnOffset(segments: readonly Segment[], at: number): number {
  const s = segments.find((x) => at >= x.at && at < x.end) ?? segments.findLast((x) => x.end <= at) ?? segments[0]
  return s === undefined ? 0 : at >= s.end ? s.to : s.from + Math.max(0, Math.min(at - s.at, s.to - s.from))
}

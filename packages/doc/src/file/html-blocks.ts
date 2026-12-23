import { base64 } from '@office/draw'
import { element, type Element, type Node } from '@office/ooxml'
import { noLayers, type Formatting } from '../model/formatting.ts'
import type { ListLevel } from '../model/numbering.ts'
import { finishedParagraph, type ParagraphFormat } from '../model/paragraph-format.ts'
import { finishedRun, type RunFormat } from '../model/run-format.ts'
import { changedCss, cssOf, cssText, lineCss, paragraphCss, pt, runCss, textCss, type HtmlLook } from './html-looks.ts'
import { otherScripts, usesOtherFont } from './script-fonts.ts'
import { seatsOf } from './story-grid.ts'
import { groupedLists, ListCounts, type ListedParagraph, type ListNode, type StoryList } from './story-lists.ts'
import type {
  StoryBlock,
  StoryCell,
  StoryField,
  StoryNote,
  StoryParagraph,
  StoryPicture,
  StoryPiece,
  StoryTable,
  StoryText,
} from './story-parts.ts'

interface NamedClass {
  readonly name: string
  readonly paragraph: ParagraphFormat
  readonly css: HtmlLook
  readonly text: HtmlLook
}
export interface HtmlBlockHost {
  readonly formatting: Formatting
  readonly room: (length: number) => boolean
  readonly note: (text: string) => void
  readonly language: string | undefined
}
const types: ReadonlyMap<string, string> = new Map([
  ['decimal', '1'],
  ['lowerLetter', 'a'],
  ['upperLetter', 'A'],
  ['lowerRoman', 'i'],
  ['upperRoman', 'I'],
])
const signs: ReadonlyMap<string, string> = new Map([
  ['\uF0B7', '•'],
  ['\uF0A7', '▪'],
  ['\uF0D8', '➢'],
  ['\uF0FC', '✔'],
])
export const webLanguage = (said: string | undefined): string | undefined =>
  said !== undefined && /^[a-z]{2,3}(?:-[a-z0-9]{2,8})*$/i.test(said) ? said : undefined
const place = (name: string): string => `place-${name.replaceAll(/\s/g, '_')}`
export class HtmlBlocks {
  readonly #host: HtmlBlockHost
  readonly #classes = new Map<string, NamedClass>()
  readonly #looks = new Map<RunFormat, HtmlLook>()
  readonly #counts = new ListCounts()
  readonly #notes: Element[] = []
  readonly #kinds = new Set<StoryNote['kind']>()
  constructor(host: HtmlBlockHost) {
    this.#host = host
  }
  get rules(): string {
    return [...this.#classes.values()]
      .map(({ name, css, text }) => `.${name}{${cssOf({ ...css, ...text }) ?? ''}}`)
      .join('\n')
  }
  get notes(): readonly Element[] {
    return this.#notes
  }
  write(blocks: readonly StoryBlock[], isInTable = false): readonly Element[] {
    return groupedLists(blocks).map((block) =>
      block.kind === 'list'
        ? this.#list(block, isInTable)
        : block.kind === 'table'
          ? this.#table(block, isInTable)
          : this.#paragraph(block, block.format.left, isInTable),
    )
  }
  #classOf(id: string | undefined): NamedClass {
    const { formatting } = this.#host,
      style = formatting.sheet.style(id) ?? formatting.sheet.standard('paragraph'),
      known = this.#classes.get(style?.id ?? '')
    if (known !== undefined) return known
    const paragraph = finishedParagraph(formatting.direct(undefined, style?.id, noLayers))
    const made = {
      name: `s${this.#classes.size + 1}`,
      paragraph,
      css: paragraphCss(paragraph),
      text: textCss(finishedRun(formatting.runLayers(undefined, style?.id))),
    }
    this.#classes.set(style?.id ?? '', made)
    return made
  }
  #paragraph(p: StoryParagraph, left: number, isInTable: boolean): Element {
    if (p.style !== undefined && !p.style.standard && !/^heading \d$/i.test(p.style.name))
      this.#host.note('Style names are not kept. Their look stays.')
    const named = this.#classOf(p.style?.id),
      base = this.#look(p.look),
      isListed = p.label !== undefined,
      gaps = isListed && p.format.contextual ? { before: 0, after: 0 } : {},
      format = isListed ? { ...p.format, ...gaps, left, first: 0 } : p.format,
      outline = p.format.outline
    const css = {
      ...changedCss(paragraphCss(format), named.css),
      ...changedCss(base, named.text),
      ...(p.startsPage && !isInTable ? { 'break-before': 'page' } : {}),
    }
    const marks = p.marks.map((name) => element('a', { id: place(name) })),
      inside = this.#pieces(p.pieces, base)
    return element(
      outline === undefined || outline > 5 ? 'p' : `h${outline + 1}`,
      { class: named.name, style: cssOf(css) },
      [...marks, ...(inside.length === 0 ? [element('br')] : inside)],
    )
  }
  #look(format: RunFormat): HtmlLook {
    const known = this.#looks.get(format)
    if (known !== undefined) return known
    const made = textCss(format)
    this.#looks.set(format, made)
    return made
  }
  #list({ items }: StoryList, isInTable: boolean): Element {
    return this.#nested(items, 0, isInTable)
  }
  #nested(items: readonly ListNode[], outer: number, isInTable: boolean): Element {
    const first = items.find(({ own }) => own !== undefined)?.own?.label,
      level = first?.level,
      isBullet = level === undefined || level.format === 'bullet' || level.format === 'none',
      left = level?.paragraph.left ?? outer + 18
    let next = first?.number ?? 1
    const rows = items.map(({ own, deeper }) => {
      const restart = own === undefined ? undefined : this.#counts.restart(own.label),
        isJump = !isBullet && own !== undefined && (restart !== undefined || own.label.number !== next)
      const value = isJump && own.label.number !== next ? own.label.number : undefined
      next = (own?.label.number ?? next) + 1
      return element('li', { value, style: own === undefined ? 'list-style:none' : cssOf(markerOf(own, isBullet)) }, [
        ...(own === undefined ? [] : [this.#paragraph(own, own.format.left - left, isInTable)]),
        ...(deeper.length === 0 ? [] : [this.#nested(deeper, left, isInTable)]),
      ])
    })
    const style = cssOf({ margin: '0', 'padding-left': pt(Math.max(0, left - outer)) })
    return isBullet
      ? element('ul', { style }, rows)
      : element('ol', { type: typeOf(level), start: first?.number, style }, rows)
  }
  #pieces(pieces: readonly StoryPiece[], base: HtmlLook): readonly Node[] {
    const out: Node[] = []
    let link: string | undefined,
      linked: Node[] = []
    const close = (): void => {
      if (link !== undefined && linked.length > 0) {
        const href = link.startsWith('#') ? `#${place(link.slice(1))}` : link
        out.push(element('a', { href, rel: link.startsWith('#') ? undefined : 'noopener noreferrer' }, linked))
      }
      link = undefined
      linked = []
    }
    for (const piece of pieces) {
      const next = piece.kind === 'text' || piece.kind === 'picture' ? piece.link : undefined
      if (next !== link) close()
      link = next
      const made = this.#piece(piece, base)
      if (link === undefined) out.push(...made)
      else linked.push(...made)
    }
    close()
    return out
  }
  #piece(piece: StoryPiece, base: HtmlLook): readonly Node[] {
    switch (piece.kind) {
      case 'text':
      case 'page':
      case 'pages': {
        const nodes = piece.text
          .split('\n')
          .flatMap((line, i): readonly Node[] => [...(i === 0 ? [] : [element('br')]), ...(line === '' ? [] : [line])])
        this.#tell(piece)
        const style = cssOf({ ...changedCss(this.#look(piece.look), base), ...runCss(piece.look) }),
          spoken = webLanguage(piece.look.language),
          lang = spoken === this.#host.language ? undefined : spoken
        return style === undefined && lang === undefined ? nodes : [element('span', { style, lang }, nodes)]
      }
      case 'picture':
        return this.#picture(piece)
      case 'footnote':
      case 'endnote':
        this.#kinds.add(piece.kind)
        if (this.#kinds.size > 1) this.#host.note('Footnotes and endnotes share one list at the end of the HTML page.')
        return [this.#note(piece)]
    }
  }
  #tell(piece: StoryText | StoryField): void {
    const { note } = this.#host
    if (piece.kind !== 'text') note('Page numbers keep the last number that was shown.')
    else if (usesOtherFont(piece)) note(otherScripts)
    if (piece.text.includes('\t')) note('Tabs use fixed steps instead of their own stops.')
    if (piece.style !== undefined) note('Style names are not kept. Their look stays.')
  }
  #note({ blocks }: StoryNote): Element {
    const number = this.#notes.length + 1,
      back = element('a', { href: `#ref-${number}`, 'aria-label': 'Back to the text' }, ['↩'])
    this.#notes.push(element('li', { id: `note-${number}` }, []))
    const content = this.write(blocks, true)
    this.#notes.splice(number - 1, 1, element('li', { id: `note-${number}` }, [...content, back]))
    return element('sup', {}, [element('a', { id: `ref-${number}`, href: `#note-${number}` }, [String(number)])])
  }
  #picture({ type, bytes, width, height, description }: StoryPicture): readonly Element[] {
    if (!this.#host.room(Math.ceil(bytes.length / 3) * 4)) return []
    return [
      element('img', {
        src: `data:${type};base64,${base64(bytes)}`,
        alt: description,
        style: cssOf({ width: pt(width), height: pt(height) }),
      }),
    ]
  }
  #table(table: StoryTable, isInTable: boolean): Element {
    const { widths, rows, align, startsPage } = table,
      seats = seatsOf(table),
      body = rows.findIndex((row) => !row.heading),
      heads = body < 0 ? 0 : body
    const written = rows.map((row, at) =>
      element(
        'tr',
        { style: row.height === undefined || row.height <= 0 ? undefined : cssOf({ height: pt(row.height) }) },
        (seats[at] ?? []).flatMap((seat) => {
          if (seat.part === 'below') return []
          return seat.part === 'empty' ? [element('td')] : [this.#cell(seat.cell, seat.wide, at < heads)]
        }),
      ),
    )
    const margins = { left: '0', center: '0 auto', right: '0 0 0 auto' } as const
    const css = {
      margin: margins[align],
      width: pt(widths.reduce((a, b) => a + b, 0)),
      ...(startsPage && !isInTable ? { 'break-before': 'page' } : {}),
    }
    return element('table', { style: cssOf(css) }, [
      element(
        'colgroup',
        {},
        widths.map((width) => element('col', { style: cssOf({ width: pt(width) }) })),
      ),
      ...(heads === 0 ? [] : [element('thead', {}, written.slice(0, heads))]),
      element('tbody', {}, written.slice(heads)),
    ])
  }
  #cell(cell: StoryCell, wide: number, isHeading: boolean): Element {
    const { padding, lines } = cell
    const css = {
      padding: [padding.top, padding.right, padding.bottom, padding.left].map(pt).join(' '),
      'vertical-align': cell.stands,
      ...(cell.fill === undefined ? {} : { 'background-color': cell.fill }),
      'border-top': lineCss(lines.top),
      'border-right': lineCss(lines.right),
      'border-bottom': lineCss(lines.bottom),
      'border-left': lineCss(lines.left),
    }
    return element(
      isHeading ? 'th' : 'td',
      {
        scope: isHeading ? 'col' : undefined,
        colspan: wide === 1 ? undefined : wide,
        rowspan: cell.tall === 1 ? undefined : cell.tall,
        style: cssOf(css),
      },
      this.write(cell.blocks, true),
    )
  }
}
const typeOf = (level: ListLevel): string => types.get(level.format) ?? '1'
function markerOf({ label }: ListedParagraph, isBullet: boolean): HtmlLook {
  const { text, number, level } = label
  if (isBullet) {
    const sign = signs.get(text) ?? (/[\uE000-\uF8FF]/.test(text) ? '•' : text)
    return sign === '•' ? {} : { 'list-style-type': sign === '' ? 'none' : cssText(`${sign} `) }
  }
  return level.format === 'decimal' && text === `${number}.` ? {} : { 'list-style-type': cssText(`${text} `) }
}

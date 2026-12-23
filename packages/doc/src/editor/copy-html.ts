import { child, type Element } from '@office/ooxml'
import { mayOpen } from '@office/draw'
import { covered, uncovered, type Stretch, type Words } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { cellsOf, rowsOf } from '../model/flow.ts'
import { readBlockId } from '../model/ids.ts'
import { scriptOf, textBackground, type RunFormat } from '../model/run-format.ts'
import type { ParagraphStyleInput, TextStyleInput } from '../model/style-input.ts'
import { allSeats } from '../model/table-grid.ts'
import { idOf } from '../model/tree.ts'
import type { Flow } from './paragraph-order.ts'
import { reached, wholeBlocks } from './stretch-edits.ts'
import type { InTable } from './table-places.ts'

const escaped = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const alignments = {
  left: 'left',
  center: 'centre',
  right: 'right',
  both: 'justified',
  distribute: 'distributed',
} as const
export function ownLook(look: RunFormat, usual: RunFormat): TextStyleInput {
  const highlight = textBackground(look),
    raised = scriptOf(look)
  return {
    ...(look.font === usual.font ? {} : { font: look.font }),
    ...(look.size === usual.size ? {} : { size: look.size }),
    ...(look.bold === usual.bold ? {} : { bold: look.bold }),
    ...(look.italic === usual.italic ? {} : { italic: look.italic }),
    ...((look.underline === undefined) === (usual.underline === undefined)
      ? {}
      : { underline: look.underline !== undefined }),
    ...(look.strike === usual.strike ? {} : { strike: look.strike }),
    ...(look.colour === usual.colour ? {} : { colour: look.colour ?? null }),
    ...(highlight === textBackground(usual) ? {} : { highlight: highlight ?? null }),
    ...(raised === scriptOf(usual) || raised === undefined ? {} : { raised }),
  }
}
const cssOf = ({ bold, italic, underline, strike, colour, highlight, raised, size, font }: TextStyleInput): string =>
  [
    bold === true ? 'font-weight:700' : '',
    italic === true ? 'font-style:italic' : '',
    underline === true || strike === true
      ? `text-decoration:${[underline === true ? 'underline' : '', strike === true ? 'line-through' : ''].join(' ').trim()}`
      : '',
    typeof colour === 'string' ? `color:${colour}` : '',
    typeof highlight === 'string' ? `background-color:${highlight}` : '',
    raised === 'super' ? 'vertical-align:super' : raised === 'sub' ? 'vertical-align:sub' : '',
    typeof size === 'number' ? `font-size:${size}pt` : '',
    typeof font === 'string' ? `font-family:'${font.replace(/['"\\]/g, '')}'` : '',
  ]
    .filter((x) => x !== '')
    .join(';')

export interface Copying {
  readonly doc: DocReader
  readonly lostIn: (block: string) => readonly Words[]
}
function paragraphHtml({ doc, lostIn }: Copying, p: Element, from: number, to: number): string {
  const { formatting } = doc,
    usual = formatting.run(undefined, p),
    path = doc.storyOf(readBlockId(idOf(p)) ?? doc.body.id)?.path ?? doc.main,
    runs = doc
      .inline(p)
      .pieces.flatMap((piece): readonly string[] => {
        const text =
          piece.deleted !== undefined
            ? ''
            : covered(piece.text, lostIn(idOf(p) ?? ''), piece.from)
                .slice(Math.max(0, from - piece.from), Math.max(0, to - piece.from))
                .replaceAll('\uFFFC', '')
        if (text === '') return []
        const look = ownLook(formatting.run(piece.run, p), usual),
          css = cssOf(look),
          target = piece.link === undefined ? undefined : doc.relation(path, piece.link.attributes['r:id']),
          words = escaped(text).replaceAll('\v', '<br>').replaceAll('\t', '<span style="white-space:pre">\t</span>')
        const span = `<span data-ao-text="${escaped(JSON.stringify(look))}"${css === '' ? '' : ` style="${escaped(css)}"`}>${words}</span>`
        return [
          target?.external === true && mayOpen(target.target)
            ? `<a href="${escaped(target.target)}">${span}</a>`
            : span,
        ]
      })
      .join('')
  const format = formatting.paragraph(p),
    id = readBlockId(idOf(p)),
    label = id === undefined ? undefined : doc.label(id),
    style = formatting.sheet.style(formatting.styleOf(p)),
    own = child(p, 'w:pPr'),
    numbered = label !== undefined && label.level.format !== 'bullet'
  const look: ParagraphStyleInput = {
    ...(child(own, 'w:jc') === undefined ? {} : { align: alignments[format.align] }),
    ...(label === undefined ? {} : { bullet: numbered ? { numbers: '1.' } : 'bullet', level: label.depth + 1 }),
    ...(child(own, 'w:spacing') === undefined ? {} : { spaceBefore: format.before, spaceAfter: format.after }),
  }
  const tag = format.outline !== undefined && format.outline < 6 ? `h${format.outline + 1}` : 'p',
    css = `text-align:${format.align === 'both' || format.align === 'distribute' ? 'justify' : format.align}${runs === '' ? '' : ';white-space:pre-wrap'}`
  const inner = `<${tag} data-ao-paragraph="${escaped(JSON.stringify(look))}"${style === undefined || style.standard ? '' : ` data-ao-style="${escaped(style.name)}"`} style="${css}">${runs === '' ? '<br>' : runs}</${tag}>`
  return label === undefined ? inner : `<${numbered ? 'ol' : 'ul'}><li>${inner}</li></${numbered ? 'ol' : 'ul'}>`
}
const whole = (source: Copying, p: Element): string => paragraphHtml(source, p, 0, Number.MAX_SAFE_INTEGER)
function tableHtml(source: Copying, table: Element, area?: InTable): string {
  const rows =
    area === undefined
      ? rowsOf(table).map((row) => cellsOf(row))
      : allSeats(table)
          .slice(area.fromRow, area.toRow + 1)
          .map((row) =>
            row.filter((s) => s.column <= area.toColumn && s.column + s.wide > area.fromColumn).map((s) => s.cell),
          )
  return `<table border="1" style="border-collapse:collapse">${rows
    .map(
      (cells) =>
        `<tr>${cells
          .map(
            (cell) =>
              `<td>${cell.children
                .flatMap((c) =>
                  typeof c === 'string' || (c.name !== 'w:p' && c.name !== 'w:tbl') ? [] : source.doc.paragraphsOf(c),
                )
                .map((p) => whole(source, p))
                .join('')}</td>`,
          )
          .join('')}</tr>`,
    )
    .join('')}</table>`
}
export function copiedHtml(source: Copying, flow: Flow | undefined, over: Stretch, area: InTable | undefined): string {
  if (flow === undefined) return ''
  const inner = area?.many === true ? cellsHtml(source, area) : stretchHtml(source, flow, over)
  return `<div data-ao="document">${uncovered(inner)}</div>`
}
function cellsHtml(source: Copying, area: InTable): string {
  const id = readBlockId(area.table),
    table = id === undefined ? undefined : source.doc.find(id)
  return table === undefined ? '' : tableHtml(source, table, area)
}
function stretchHtml(source: Copying, flow: Flow, over: Stretch): string {
  const { doc } = source,
    tables = new Map(
      wholeBlocks(doc, flow, over).flatMap((block) => {
        const id = readBlockId(block),
          e = id === undefined ? undefined : doc.find(id)
        return e?.name === 'w:tbl'
          ? doc.paragraphsOf(e).flatMap((p) => {
              const own = idOf(p)
              return own === undefined ? [] : [[own, e] as const]
            })
          : []
      }),
    ),
    done = new Set<Element>()
  return reached(doc, flow, over)
    .map((r) => {
      const id = readBlockId(r.block),
        p = id === undefined ? undefined : doc.find(id),
        table = tables.get(id ?? doc.body.id)
      if (table !== undefined) {
        if (done.has(table)) return ''
        done.add(table)
        return tableHtml(source, table)
      }
      return p === undefined ? '' : paragraphHtml(source, p, r.from, r.to)
    })
    .join('')
}

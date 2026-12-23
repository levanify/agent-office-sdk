import type { Formatting } from '../model/formatting.ts'
import type { ListLabel } from '../model/numbering.ts'
import type { RunFormat } from '../model/run-format.ts'
import { pngOfGif } from '../word97/writing/gif-picture.ts'
import { otherScripts, usesOtherFont } from './script-fonts.ts'
import { RtfLists } from './rtf-lists.ts'
import { rtfLine, rtfParagraph, rtfRun } from './rtf-looks.ts'
import { hexByte, rtfText, twip, type RtfTables } from './rtf-text.ts'
import { seatsOf, type StorySeat } from './story-grid.ts'
import type {
  StoryBlock,
  StoryNote,
  StoryParagraph,
  StoryPicture,
  StoryPiece,
  StoryRow,
  StoryTable,
} from './story-parts.ts'

const kinds: ReadonlyMap<string, string> = new Map([
  ['image/png', 'pngblip'],
  ['image/jpeg', 'jpegblip'],
])
const nestedCell = '\\nestcell{\\nonesttables\\par}\n'
const stands = { top: '\\clvertalt', middle: '\\clvertalc', bottom: '\\clvertalb' } as const
const joined = { left: '', center: '\\trqc', right: '\\trqr' } as const
export interface RtfBlockHost {
  readonly formatting: Formatting
  readonly tables: RtfTables
  readonly styleOf: (id: string | undefined) => number
  readonly note: (text: string) => void
  readonly room: (length: number) => boolean
}
export class RtfBlocks {
  readonly lists: RtfLists
  readonly #host: RtfBlockHost
  constructor(host: RtfBlockHost) {
    this.#host = host
    this.lists = new RtfLists(host.formatting, host.tables, host.note)
  }
  write(blocks: readonly StoryBlock[], depth = 0, before = ''): string {
    let first = before
    return blocks
      .map((block, i) => {
        if (block.kind === 'table') return this.#table(block, depth + 1)
        const ends = i < blocks.length - 1 || depth === 0 ? '\\par\n' : depth === 1 ? '\\cell\n' : nestedCell,
          start = first
        first = ''
        return this.#paragraph(block, depth, start) + ends
      })
      .join('')
  }
  #paragraph(p: StoryParagraph, depth: number, before: string): string {
    const { tables, styleOf } = this.#host,
      style = styleOf(p.style?.id),
      inside = depth === 0 ? '' : depth === 1 ? '\\intbl\\itap1' : `\\intbl\\itap${depth}`,
      label = p.label === undefined ? { place: '', text: '' } : this.#label(p.label, p.look)
    const marks = p.marks.map((name) => {
      const said = rtfText(name.slice(0, 40))
      return `{\\*\\bkmkstart ${said}}{\\*\\bkmkend ${said}}`
    })
    const look = rtfParagraph(p.format, p.startsPage && depth === 0, tables)
    return [
      `${label.text}\\pard\\plain${style === 0 ? '' : `\\s${style}`}${inside}${look}${label.place}`,
      `${rtfRun(p.look, tables)} `,
      before,
      ...marks,
      ...p.pieces.map((piece) => this.#piece(piece)),
    ].join('')
  }
  #label(label: ListLabel, look: RunFormat): { readonly place: string; readonly text: string } {
    const { tables } = this.#host,
      after = { tab: '\\tab', space: ' ', nothing: '' }[label.level.after],
      run = rtfRun({ ...look, ...label.level.run }, tables)
    return { place: this.lists.place(label), text: `{\\listtext\\pard\\plain${run} ${rtfText(label.text)}${after}}` }
  }
  #piece(piece: StoryPiece): string {
    const { tables, note } = this.#host
    switch (piece.kind) {
      case 'text':
        if (piece.style !== undefined) note('Names of character styles were left out. Their look stays.')
        if (usesOtherFont(piece)) note(otherScripts)
        return this.#linked(piece.link, `{${rtfRun(piece.look, tables)} ${rtfText(piece.text)}}`)
      case 'page':
      case 'pages': {
        const code = piece.kind === 'page' ? 'PAGE' : 'NUMPAGES'
        const shown = `{${rtfRun(piece.look, tables)} ${rtfText(piece.text)}}`
        return `{\\field{\\*\\fldinst{${code}}}{\\fldrslt${shown}}}`
      }
      case 'picture':
        return this.#linked(piece.link, this.#picture(piece))
      case 'footnote':
      case 'endnote':
        return this.#footnote(piece)
    }
  }
  #linked(link: string | undefined, content: string): string {
    if (link === undefined || content === '') return content
    const quoted = (text: string): string => rtfText(text.replaceAll('\\', '\\\\').replaceAll('"', '%22')),
      code = link.startsWith('#') ? `HYPERLINK \\\\l "${quoted(link.slice(1))}"` : `HYPERLINK "${quoted(link)}"`
    return `{\\field{\\*\\fldinst{${code}}}{\\fldrslt${content}}}`
  }
  #footnote({ kind, blocks }: StoryNote): string {
    const mark = '{\\super\\chftn}'
    return `${mark}{\\footnote${kind === 'endnote' ? '\\ftnalt' : ''} ${this.write(blocks, 0, `${mark} `)}}`
  }
  #picture({ type, bytes, width, height, description }: StoryPicture): string {
    const { note, room } = this.#host,
      stored = type === 'image/gif' ? pngOfGif(bytes) : bytes,
      kind = kinds.get(type) ?? 'pngblip'
    if (stored === undefined) {
      note('GIF pictures that could not be read were left out, since RTF has no form for them.')
      return ''
    }
    if (type === 'image/gif') note('GIF pictures were stored as still PNG pictures.')
    if (!room(stored.length * 2)) return ''
    let hex = ''
    for (const byte of stored) hex += hexByte(byte)
    const words = `{\\*\\picprop{\\sp{\\sn wzDescription}{\\sv ${rtfText(description)}}}}`,
      dots = (points: number): number => Math.max(1, Math.round((points * 96) / 72))
    return `{\\pict${description === '' ? '' : words}\\${kind}\\picw${dots(width)}\\pich${dots(height)}\\picwgoal${twip(width)}\\pichgoal${twip(height)}\n${hex}}`
  }
  #table(table: StoryTable, depth: number): string {
    const seats = seatsOf(table)
    return table.rows
      .map((row, i) => {
        const across = seats[i] ?? [],
          shape = this.#row(table, row, across),
          cells = across.map((seat) => this.#cell(seat, depth)).join('')
        return depth === 1
          ? `${shape}\n${cells}${row.cells.some((cell) => cell.blocks.some((block) => block.kind === 'table')) ? shape : ''}\\row\n`
          : `${cells}{\\*\\nesttableprops${shape}\\nestrow}{\\nonesttables\\par}\n`
      })
      .join('')
  }
  #cell(seat: StorySeat, depth: number): string {
    const blocks = seat.part === 'start' ? seat.cell.blocks : []
    if (blocks.at(-1)?.kind === 'paragraph') return this.write(blocks, depth)
    const end = depth === 1 ? '\\cell\n' : nestedCell
    return `${this.write(blocks, depth)}\\pard\\plain\\intbl\\itap${depth}${end}`
  }
  #row({ widths, align }: StoryTable, row: StoryRow, seats: readonly StorySeat[]): string {
    const { tables, note } = this.#host,
      [first] = row.cells,
      padding = first?.padding ?? { top: 0, left: 5.4, bottom: 0, right: 5.4 }
    if (row.cells.some((c) => JSON.stringify(c.padding) !== JSON.stringify(padding)))
      note('Cell padding follows the first cell of each row.')
    const pad = Object.entries({ l: padding.left, r: padding.right, t: padding.top, b: padding.bottom })
      .map(([side, value]) => `\\trpadd${side}${twip(value)}\\trpaddf${side}3`)
      .join('')
    const height = row.height === undefined ? '' : `\\trrh${row.exact ? -twip(row.height) : twip(row.height)}`
    const cells = seats.map((seat) => {
      const end = widths.slice(0, seat.column + seat.wide).reduce((sum, width) => sum + width, 0)
      if (seat.part === 'empty') return `\\cellx${twip(end)}`
      const { cell } = seat,
        merge = cell.tall === 1 ? '' : seat.part === 'start' ? '\\clvmgf' : '\\clvmrg',
        edges = [
          rtfLine('clbrdrt', cell.lines.top, tables),
          rtfLine('clbrdrl', cell.lines.left, tables),
          rtfLine('clbrdrb', cell.lines.bottom, tables),
          rtfLine('clbrdrr', cell.lines.right, tables),
        ].join(''),
        fill = cell.fill === undefined ? '' : `\\clcbpat${tables.colour(cell.fill)}`
      return `${merge}${stands[cell.stands]}${edges}${fill}\\cellx${twip(end)}`
    })
    return `\\trowd${joined[align]}${pad}${height}${row.heading ? '\\trhdr' : ''}\\trautofit0${cells.join('')}`
  }
}

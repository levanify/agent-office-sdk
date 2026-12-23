import type { Formatting } from '../model/formatting.ts'
import type { ListLabel, ListLevel } from '../model/numbering.ts'
import { hexByte, rtfText, twip, type RtfTables } from './rtf-text.ts'
import { rtfRun } from './rtf-looks.ts'
import { finishedRun } from '../model/run-format.ts'
import { ListCounts } from './story-lists.ts'

const formats: ReadonlyMap<string, number> = new Map([
  ['decimal', 0],
  ['upperRoman', 1],
  ['lowerRoman', 2],
  ['upperLetter', 3],
  ['lowerLetter', 4],
  ['ordinal', 5],
  ['cardinalText', 6],
  ['ordinalText', 7],
  ['decimalZero', 22],
  ['bullet', 23],
  ['none', 255],
])
const suffixes = { tab: 0, space: 1, nothing: 2 } as const
const aligns = { left: 0, center: 1, right: 2 } as const
export class RtfLists {
  readonly #formatting: Formatting
  readonly #tables: RtfTables
  readonly #note: (text: string) => void
  readonly #ids = new Map<string, number>()
  readonly #uses = new Map<string, number>()
  readonly #counts = new ListCounts()
  readonly #lists: string[] = []
  readonly #overrides: string[] = []
  constructor(formatting: Formatting, tables: RtfTables, note: (text: string) => void) {
    this.#formatting = formatting
    this.#tables = tables
    this.#note = note
  }
  place(label: ListLabel): string {
    const restart = this.#counts.restart(label),
      known = this.#uses.get(label.list),
      use = known === undefined || restart !== undefined ? this.#override(label, restart) : known
    this.#uses.set(label.list, use)
    return `\\ls${use}\\ilvl${label.depth}`
  }
  get tables(): string {
    return this.#lists.length === 0
      ? ''
      : `{\\*\\listtable${this.#lists.join('')}}\n{\\*\\listoverridetable${this.#overrides.join('')}}`
  }
  #override({ list, depth }: ListLabel, from: number | undefined): number {
    const id = this.#ids.get(list) ?? this.#define(list),
      use = this.#overrides.length + 1
    const levels = Array.from({ length: depth === 0 ? 1 : 9 }, (_, i) =>
      i === depth ? `{\\lfolevel\\listoverridestartat\\levelstartat${from ?? 1}}` : '{\\lfolevel}',
    )
    const changes =
      from === undefined ? '\\listoverridecount0' : `\\listoverridecount${levels.length}${levels.join('')}`
    this.#overrides.push(`{\\listoverride\\listid${id}${changes}\\ls${use}}`)
    return use
  }
  #define(list: string): number {
    const id = this.#ids.size + 1,
      levels = this.#formatting.numbering.list(list)?.levels ?? []
    this.#ids.set(list, id)
    const written = Array.from({ length: 9 }, (_, depth) => this.#level(levels[depth]))
    this.#lists.push(`{\\list\\listtemplateid${id}${written.join('')}{\\listname ;}\\listid${id}}`)
    return id
  }
  #level(level: ListLevel | undefined): string {
    if (level === undefined)
      return "{\\listlevel\\levelnfc255\\leveljc0\\levelfollow2\\levelstartat1{\\leveltext\\'00;}{\\levelnumbers;}}"
    const format = formats.get(level.format)
    if (format === undefined) this.#note('Some list numbers use the nearest number format.')
    let text = '',
      length = 0,
      numbers = ''
    for (const part of level.text.match(/%[1-9]|[^]/g) ?? []) {
      if (length >= 200) break
      length++
      if (part.length === 2 && level.format !== 'bullet') {
        text += `\\'${hexByte(Number(part.charAt(1)) - 1)}`
        numbers += `\\'${hexByte(length)}`
      } else text += rtfText(part)
    }
    const { left = 0, first = 0 } = level.paragraph
    return [
      `{\\listlevel\\levelnfc${format ?? 0}\\leveljc${aligns[level.align]}\\levelfollow${suffixes[level.after]}`,
      `\\levelstartat${level.start}${level.legal ? '\\levellegal1' : ''}`,
      `{\\leveltext\\'${hexByte(length)}${text};}{\\levelnumbers${numbers};}`,
      `${rtfRun(finishedRun(level.run), this.#tables)}\\fi${twip(first)}\\li${twip(left)}}`,
    ].join('')
  }
}

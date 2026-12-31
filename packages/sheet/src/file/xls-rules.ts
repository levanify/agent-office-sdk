import { ownData } from '@office/core'
import type { Area, StoredFormula } from '../model/cell.ts'
import { FormatRule, InputRule, RuleStyle } from '../model/sheet-parts.ts'

import type { Sheet, WorkbookReader } from '../model/workbook.ts'
import { plainColour } from '../model/plain-colour.ts'
import { areaOf } from './places.ts'
import { fills } from './binary-looks.data.ts'
import type { Tables } from './xls-expression.ts'
import { nameDefinition } from './xls-names.ts'
import type { RuleLook } from './read-styles.ts'
import { boxesIn8 } from './xls-page.ts'
import type { Biff } from './xls-records.ts'
import { bordersOf, sidesOf, underlineOf, type LegacyStyles } from './xls-styles.ts'
const readRuleStyle = ownData(RuleStyle)
const readFormatRule = ownData(FormatRule)
const readInputRule = ownData(InputRule)

const kinds = ['none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'] as const,
  strictness = ['stop', 'warning', 'information'] as const,
  compared = [
    'between',
    'notBetween',
    'equal',
    'notEqual',
    'greaterThan',
    'lessThan',
    'greaterThanOrEqual',
    'lessThanOrEqual',
  ] as const,
  most = 4096
const given = (name: string, value: unknown): Readonly<Record<string, unknown>> =>
  value === undefined ? {} : { [name]: value }
interface Source {
  readonly number: number
  readonly book: WorkbookReader
  readonly sheet: Sheet
  readonly styles: LegacyStyles
  readonly tables: Omit<Tables, 'shared' | 'isName'>
}
export class LegacyRules {
  readonly #source: Source
  readonly #inputs: InputRule[] = []
  readonly #formats: FormatRule[] = []
  readonly #left = { inputs: 0, formats: 0 }
  #areas: readonly Area[] = []
  #first: { readonly row: number; readonly column: number } = { row: 1, column: 1 }
  constructor(source: Source) {
    this.#source = source
  }
  take(type: number, body: Biff): void {
    if (type === 0x1be) this.#input(body)
    else if (type === 0x1b0) this.#place(body, 12)
    else if (type === 0x1b1 && this.#areas.length > 0) this.#format(body)
    else if (type === 0x87a) this.#left.formats++
  }
  finish(note: (text: string) => void): void {
    const { sheet } = this.#source,
      { inputs, formats } = this.#left
    if (inputs > 0) note(`${sheet.name}: ${inputs} ${inputs === 1 ? 'input rule was' : 'input rules were'} left out.`)
    if (formats > 0)
      note(`${sheet.name}: ${formats} conditional ${formats === 1 ? 'format was' : 'formats were'} left out.`)
    if (this.#inputs.length > 0) sheet.putPart('inputRules', this.#inputs)
    if (this.#formats.length > 0) sheet.putPart('formatRules', this.#formats)
  }
  #place(body: Biff, at: number): void {
    const boxes = boxesIn8(body, at),
      [first] = boxes
    this.#areas = boxes.map(areaOf)
    this.#first = { row: first?.fromRow ?? 1, column: first?.fromColumn ?? 1 }
  }
  #formula(tokens: Uint8Array): StoredFormula | undefined {
    const { book, sheet, tables } = this.#source
    return tokens.length === 0
      ? undefined
      : nameDefinition(tokens, { book, sheet, ...this.#first }, { ...tables, lost: () => undefined })
  }
  #input(body: Biff): void {
    const flags = body.long(0)
    let at = 4
    const said = (): string | undefined => {
        const length = body.word(at),
          wide = (body.byte(at + 2) & 1) !== 0,
          text = body.text(at + 3, length, wide)
        at += 3 + length * (wide ? 2 : 1)
        return text === '' || text === '\0' || !text.isWellFormed() ? undefined : text
      },
      tokens = (): Uint8Array => {
        const length = body.word(at)
        at += 4 + length
        return body.bytes.subarray(at - length, at)
      }
    const promptTitle = said(),
      errorTitle = said(),
      promptText = said(),
      errorText = said(),
      firstTokens = tokens(),
      secondTokens = tokens(),
      kind = kinds[flags & 15],
      isListed = (flags & 128) !== 0
    this.#place(body, at)
    if (kind === undefined || this.#areas.length === 0 || this.#inputs.length >= most) return
    const first = this.#formula(firstTokens)
    if (kind !== 'none' && first === undefined) {
      this.#left.inputs++
      return
    }
    this.#inputs.push(
      readInputRule({
        id: `e_${this.#source.number}v${this.#inputs.length}`,
        areas: this.#areas,
        kind,
        compare: compared[(flags >>> 20) & 15] ?? 'between',
        ...given(
          'first',
          first === undefined || !isListed ? first : { ...first, text: first.text.replaceAll('\0', ',') },
        ),
        ...given('second', this.#formula(secondTokens)),
        blankAllowed: (flags & 256) !== 0,
        dropdown: (flags & 512) === 0,
        strict: strictness[(flags >>> 4) & 7] ?? 'stop',
        ...((flags & 0x80000) === 0 ? { silent: true } : {}),
        ...((flags & 0x40000) === 0 ? { promptHidden: true } : {}),
        ...given('errorTitle', errorTitle),
        ...given('errorText', errorText),
        ...given('promptTitle', promptTitle),
        ...given('promptText', promptText),
      }),
    )
  }
  #format(body: Biff): void {
    const kind = body.byte(0),
      sizes = [body.word(2), body.word(4)] as const,
      end = body.bytes.length,
      second = this.#formula(body.bytes.subarray(end - sizes[1], end)),
      first = this.#formula(body.bytes.subarray(end - sizes[1] - sizes[0], end - sizes[1])),
      compare = compared[body.byte(1) - 1]
    if (first === undefined || this.#formats.length >= most || (kind === 1 ? compare === undefined : kind !== 2)) {
      this.#left.formats++
      return
    }
    this.#formats.push(
      readFormatRule({
        id: `e_${this.#source.number}a${this.#formats.length}`,
        areas: this.#areas,
        priority: this.#formats.length + 1,
        stop: true,
        kind: kind === 1 ? 'cellIs' : 'expression',
        ...(kind === 1 ? { compare } : {}),
        formulas: second === undefined ? [first] : [first, second],
        stops: [],
        style: this.#look(body),
      }),
    )
  }
  #look(body: Biff): RuleLook {
    const { styles } = this.#source,
      set = body.long(6),
      other = body.word(10),
      has = (bit: number) => (set & (1 << bit)) !== 0,
      ignores = (bit: number) => has(bit)
    let at = 12
    const look: Record<string, unknown> = {}
    if (has(25)) {
      if ((other & 1) !== 0) at += body.word(at)
      else {
        look['numberFormat'] = ignores(19) ? undefined : styles.format(body.byte(at + 1))
        at += 2
      }
    }
    if (has(26)) {
      Object.assign(look, fontIn(body, at, styles))
      at += 118
    }
    if (has(27)) at += 8
    if (has(28)) {
      const all = sidesOf(body.long(at), body.long(at + 4), styles.colour),
        none = { line: 0, colour: undefined }
      look['borders'] = bordersOf({
        ...all,
        left: ignores(10) ? none : all.left,
        right: ignores(11) ? none : all.right,
        top: ignores(12) ? none : all.top,
        bottom: ignores(13) ? none : all.bottom,
      })
      at += 8
    }
    if (has(29)) {
      const shade = body.word(at + 2),
        pattern = ignores(16) ? 'solid' : (fills[body.word(at) >>> 10] ?? 'solid'),
        front = ignores(17) ? undefined : styles.colour(shade & 127),
        back = ignores(18) ? undefined : styles.colour((shade >>> 7) & 127)
      look['fill'] =
        pattern === 'solid'
          ? { pattern, ...given('colour', back ?? front) }
          : { pattern, ...given('colour', front), ...given('back', back) }
    }
    return readRuleStyle(Object.fromEntries(Object.entries(look).filter(([, value]) => value !== undefined)))
  }
}
function fontIn(body: Biff, at: number, styles: LegacyStyles): Readonly<Record<string, unknown>> {
  const flags = body.long(at + 68),
    index = body.long(at + 80),
    same = body.long(at + 88),
    colour = index < 64 ? styles.colour(index) : undefined
  const line = underlineOf(body.byte(at + 76)),
    font = {
      ...((same & 2) === 0 ? { italic: (flags & 2) !== 0 } : {}),
      ...(body.long(at + 100) === 0 ? { bold: body.word(at + 72) >= 600 } : {}),
      ...((same & 128) === 0 ? { strike: (flags & 128) !== 0 } : {}),
      ...(body.long(at + 96) === 0
        ? { underline: line.startsWith('double') ? 'double' : line === 'none' ? 'none' : 'single' }
        : {}),
      ...given('colour', plainColour(colour, styles.theme.theme)),
    }
  return { ...(Object.keys(font).length === 0 ? {} : { font }), ...given('fontColour', colour) }
}

import { Schema } from 'effect'
import { UserText } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import { whyBadName } from '../model/defined-name.ts'
import type { Area, Formula } from '../model/cell.ts'
import type { DefinedName, Sheet, WorkbookReader } from '../model/workbook.ts'
import type { Lost } from './lost-formulas.ts'
import { badXls } from './xls-container.ts'
import { outside, xlsFormula, type NameMeant, type SheetsMeant } from './xls-expression.ts'
import type { Biff } from './xls-records.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

interface Omitted {
  readonly name: string
  readonly isOutside: boolean
}
type Kind = 'own' | 'functions' | 'outside'
interface Book {
  readonly kind: Kind
  readonly from: number
}
interface Entry {
  readonly name: string
  readonly builtIn: number | undefined
  readonly tab: number
  readonly isHidden: boolean
  readonly isMacro: boolean
  readonly tokens: Uint8Array
  readonly tail: Uint8Array
}
export interface BuiltIns {
  readonly printed: Formula | undefined
  readonly repeated: Formula | undefined
  readonly filtered: Formula | undefined
}
const printArea = 6,
  printTitles = 7,
  filterArea = 13,
  most = 65536,
  later = /^_xl(fn|ws|udf)\./i
type Tab = { readonly sheet: Sheet | undefined }
export class LegacyLinks {
  readonly #books: Book[] = []
  readonly #links: { readonly book: number; readonly first: number; readonly last: number }[] = []
  readonly #entries: Entry[] = []
  readonly #outer: string[] = []
  readonly #omitted: Omitted[] = []
  take(type: number, body: Biff): void {
    if (type === 0x1ae) this.#books.push({ kind: kindOf(body), from: this.#outer.length })
    else if (type === 0x23) {
      const wide = body.bytes.length > 7 && (body.byte(7) & 1) !== 0,
        length = body.bytes.length > 6 ? body.byte(6) : 0
      this.#outer.push(8 + length * (wide ? 2 : 1) <= body.bytes.length ? body.text(8, length, wide) : '')
    } else if (type === 0x17) {
      for (let i = 0; i < body.word(0); i++) {
        const at = 2 + i * 6
        if (this.#links.length >= most) badXls('Too many sheet references.')
        this.#links.push({ book: body.word(at), first: body.word(at + 2), last: body.word(at + 4) })
      }
    } else if (type === 0x18) this.#name(body)
  }
  sheets(tabs: readonly Tab[]): readonly (SheetsMeant | undefined)[] {
    return this.#links.map(({ book, first, last }) => {
      const kind = this.#books[book]?.kind
      if (kind !== 'own') return kind === undefined ? undefined : 'outside'
      if (first >= 0xfffe || last >= 0xfffe) return 'gone'
      const from = tabs[first]?.sheet?.name,
        to = tabs[last]?.sheet?.name
      return from === undefined || to === undefined ? undefined : { first: from, last: first === last ? undefined : to }
    })
  }
  names(book: WorkbookReader, tabs: readonly Tab[], lost: Lost) {
    const known = new Set<string>(),
      definitions: DefinedName[] = [],
      builtIns = new Map<Sheet, BuiltIns>(),
      sheets = this.sheets(tabs),
      [first] = book.sheets
    const spots = this.#entries.map(({ name, tab, builtIn, isMacro }) => {
      const sheet = tab === 0 ? undefined : tabs[tab - 1]?.sheet,
        key = `${name.toLowerCase()}|${sheet?.id ?? ''}`,
        isLater = later.test(name),
        isUsable =
          builtIn === undefined &&
          (tab === 0 || sheet !== undefined) &&
          !known.has(key) &&
          (isLater || whyBadName(name) === undefined)
      if (isUsable) known.add(key)
      return { sheet, isUsable, isLater, isMacro }
    })
    const meant: NameMeant[] = this.#entries.map(({ name }, i) => {
      const { sheet, isUsable, isLater, isMacro } = spots[i] ?? badXls('Missing name.')
      return {
        text: name,
        sheet,
        ...(isLater ? { is: 'function' } : isMacro ? { is: 'macro' } : isUsable ? {} : { is: 'unclear' }),
      }
    })
    const names = [...meant],
      outerNames = (link: number, index: number): NameMeant | 'outside' | undefined => {
        const at = this.#links[link],
          from = at === undefined ? undefined : this.#books[at.book]
        if (from === undefined) return undefined
        if (from.kind === 'own') return names[index - 1]
        const text = this.#outer[from.from + index - 1]
        return from.kind === 'outside' ? 'outside' : text === undefined ? undefined : { text, is: 'function' }
      }
    const tables = { sheets, names, outerNames }
    for (const [i, { name, builtIn, isHidden, tokens, tail }] of this.#entries.entries()) {
      const { sheet, isUsable, isLater, isMacro } = spots[i] ?? badXls('Missing name.')
      if (isLater || isMacro || first === undefined) continue
      if (tokens.length === 0 && builtIn === undefined && isUsable) continue
      let why: string | undefined
      const means =
        tokens.length === 0 || (builtIn === undefined && !isUsable)
          ? undefined
          : xlsFormula(
              tokens,
              { book, sheet: sheet ?? first, row: 1, column: 1 },
              { ...tables, tail, shared: true, isName: true, lost: (reason) => void (why = reason) },
            )
      if (builtIn !== undefined) {
        if (sheet === undefined || means === undefined) continue
        const before = builtIns.get(sheet)
        builtIns.set(sheet, {
          printed: builtIn === printArea ? means : before?.printed,
          repeated: builtIn === printTitles ? means : before?.repeated,
          filtered: builtIn === filterArea ? means : before?.filtered,
        })
      } else if (means === undefined) {
        this.#omitted.push({ name, isOutside: why === outside })
        names[i] = { text: name, sheet, is: 'unclear', ...(why === undefined ? {} : { why }) }
      } else
        definitions.push({
          name: readUserText(name),
          hidden: isHidden,
          means: storeFormula(means),
          ...(sheet === undefined ? {} : { sheet: sheet.id }),
        })
    }
    return { definitions, builtIns, tables: { ...tables, lost }, omitted: this.#omitted }
  }
  #name(body: Biff): void {
    if (this.#entries.length >= most) badXls('Too many defined names.')
    const flags = body.word(0),
      length = body.byte(3),
      wide = (body.byte(14) & 1) !== 0,
      isBuiltIn = (flags & 32) !== 0,
      start = 15 + length * (wide ? 2 : 1),
      end = start + body.word(4)
    if (end > body.bytes.length) badXls('Incomplete defined name.')
    this.#entries.push({
      name: body.text(15, length, wide),
      builtIn: isBuiltIn && length > 0 ? (wide ? body.word(15) : body.byte(15)) : undefined,
      tab: body.word(8),
      isHidden: (flags & 1) !== 0,
      isMacro: (flags & 14) !== 0,
      tokens: body.bytes.subarray(start, end),
      tail: body.bytes.subarray(end),
    })
  }
}
function kindOf(body: Biff): Kind {
  const mark = body.bytes.length === 4 ? body.word(2) : 0
  return mark === 0x401 ? 'own' : mark === 0x3a01 ? 'functions' : 'outside'
}
export const areasOf = ({ parts }: Formula): readonly { readonly area: Area; readonly shape: string }[] =>
  parts.flatMap((part) => (typeof part === 'string' ? [] : [{ area: part.area, shape: part.shape }]))

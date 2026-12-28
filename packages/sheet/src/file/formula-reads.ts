import { addAll } from '../model/extremes.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { functionNamed } from '../calculator/function-list.ts'
import { tokensIn, Unreadable, type Token } from '../calculator/formula-tokens.ts'
import { laterFunctions, sheetFunctions } from '../calculator/later-functions.data.ts'
import type { Box } from '../model/address.ts'
import type { Formula, Reference } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { firstFunctions } from '../calculator/first-functions.data.ts'
import { changesWithTime, movingReads } from './excel-functions.data.ts'
import { boxIn } from './places.ts'

export interface SheetBox extends Box {
  readonly sheet: SheetId
}
export interface Reads {
  readonly boxes: readonly SheetBox[]
  readonly addIn: boolean
  readonly outside: boolean
  readonly swallows: boolean
  readonly anywhere: boolean
}
interface Words {
  readonly functions: readonly string[]
  readonly names: readonly string[]
  readonly tables: readonly string[]
  readonly outside: boolean
  readonly unclear: boolean
}
const nothing = (): Reads => ({ boxes: [], addIn: false, outside: false, swallows: false, anywhere: false })
const deepest = 12

export class FormulaReads {
  readonly #book: WorkbookReader
  readonly #words = new Map<string, Words>()
  readonly #names = new Map<string, Reads>()
  readonly #defined = new Map<string, readonly DefinedName[]>()
  readonly #ownBooks: ReadonlySet<string>
  readonly #ownFunctions: ReadonlySet<string>
  constructor(
    book: WorkbookReader,
    ownBooks: ReadonlySet<string> = new Set(),
    ownFunctions: ReadonlySet<string> = new Set(),
  ) {
    this.#book = book
    this.#ownBooks = ownBooks
    this.#ownFunctions = ownFunctions
    for (const n of book.names) {
      const key = n.name.toLowerCase()
      this.#defined.set(key, [...(this.#defined.get(key) ?? []), n])
    }
  }
  readonly of = (formula: Formula, sheet: SheetReader): Reads => this.#of(formula, sheet, 0)
  #of(formula: Formula, sheet: SheetReader, deep: number): Reads {
    const boxes: SheetBox[] = []
    let { addIn, outside, swallows, anywhere } = nothing()
    for (const part of formula.parts) {
      if (typeof part !== 'string') {
        addAll(boxes, this.#boxes(part, sheet))
        continue
      }
      const words = this.#wordsIn(part)
      outside ||= words.outside
      swallows ||= words.unclear
      for (const name of words.functions) {
        const known = functionNamed(name)
        if (movingReads.has(name)) anywhere = true
        if (known !== undefined) {
          if (known.errors === 'swallowed') swallows = true
          continue
        }
        const named = this.#named(name, sheet, deep)
        if (named !== undefined) {
          swallows = true
          addIn ||= named.addIn
          outside ||= named.outside
          addAll(boxes, named.boxes)
        } else if (
          (firstFunctions.has(name) && !changesWithTime.has(name)) ||
          laterFunctions.has(name) ||
          this.#ownFunctions.has(name) ||
          sheetFunctions.has(name)
        )
          swallows = true
        else if (name !== 'TABLE') addIn = true
      }
      for (const name of words.names) {
        const named = this.#named(name, sheet, deep)
        if (named === undefined) continue
        addIn ||= named.addIn
        outside ||= named.outside
        swallows ||= named.swallows
        anywhere ||= named.anywhere
        addAll(boxes, named.boxes)
      }
      for (const name of words.tables) addAll(boxes, this.#table(name))
    }
    return { boxes, addIn, outside, swallows: swallows || formula.kind === 'data_table', anywhere }
  }
  #boxes(reference: Reference, own: SheetReader): readonly SheetBox[] {
    const first = reference.sheet === undefined ? own : this.#book.sheet(reference.sheet),
      last = reference.lastSheet === undefined ? first : this.#book.sheet(reference.lastSheet)
    if (first === undefined || last === undefined) return []
    const from = this.#book.sheets.indexOf(first),
      to = this.#book.sheets.indexOf(last)
    return this.#book.sheets.slice(Math.min(from, to), Math.max(from, to) + 1).flatMap((sheet) => {
      const box = boxOfReference(sheet, reference)
      return box === undefined ? [] : [{ ...box, sheet: sheet.id }]
    })
  }
  #table(name: string): readonly SheetBox[] {
    const wanted = name.toLowerCase()
    for (const sheet of this.#book.sheets)
      for (const table of sheet.parts.tables)
        if (table.name.toLowerCase() === wanted) {
          const box = boxIn(sheet, table.area)
          return box === undefined ? [] : [{ ...box, sheet: sheet.id }]
        }
    return []
  }
  #named(name: string, sheet: SheetReader, deep: number): Reads | undefined {
    const wanted = name.toLowerCase(),
      all = this.#defined.get(wanted) ?? [],
      found = all.find((n) => n.sheet === sheet.id) ?? all.find((n) => n.sheet === undefined) ?? all[0]
    if (found === undefined) return undefined
    const key = `${wanted}|${found.sheet ?? ''}`,
      known = this.#names.get(key)
    if (known !== undefined) return known
    if (deep >= deepest) return { ...nothing(), swallows: true, anywhere: true }
    const on = found.sheet === undefined ? this.#book.sheets[0] : this.#book.sheet(found.sheet),
      reads = on === undefined ? nothing() : this.#of(loadFormula(found.means), on, deep + 1)
    this.#names.set(key, reads)
    return reads
  }
  #wordsIn(text: string): Words {
    const known = this.#words.get(text)
    if (known !== undefined) return known
    const words = wordsIn(text, this.#ownBooks)
    this.#words.set(text, words)
    return words
  }
}
function wordsIn(text: string, ownBooks: ReadonlySet<string>): Words {
  const isOther = (book: string | undefined): boolean => book !== undefined && !ownBooks.has(book)
  let tokens: readonly Token[]
  try {
    tokens = tokensIn(text)
  } catch (problem) {
    if (!(problem instanceof Unreadable)) throw problem
    return {
      functions: [],
      names: [],
      tables: [],
      outside: [...text.matchAll(/\[([^\][]+)\][^![]*!/g)].some((m) => isOther(m[1])),
      unclear: true,
    }
  }
  const functions: string[] = [],
    names: string[] = [],
    tables: string[] = []
  let outside = false
  for (const t of tokens) {
    if (t.kind === 'table') tables.push(t.table)
    else if (t.kind === 'spot') outside ||= isOther(t.sheet?.book)
    else if (t.kind === 'word') {
      outside ||= isOther(t.sheet?.book)
      ;(t.called ? functions : names).push(t.text)
    }
  }
  return { functions, names, tables, outside, unclear: false }
}

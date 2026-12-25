import { tableBox } from '../calculator/table-box.ts'
import { areaIn } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { writeSheetWords } from '../calculator/formula-reference.ts'
import { localWords } from '../calculator/local-words.ts'
import { readTableWords, writeTableWords } from '../calculator/table-words.ts'
import { tokensOf } from '../calculator/formula-tree.ts'
import type { Token } from '../calculator/formula-tokens.ts'
import type { Formula, FormulaPart } from '../model/cell.ts'
import { joinedText } from '../calculator/formula-text.ts'
import { everyFormula, withWords, type Home } from './every-formula.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Recording } from './recording.ts'

const written = (token: Token): FormulaPart => {
  switch (token.kind) {
    case 'reference':
      return token.reference
    case 'spot':
    case 'word':
      return `${token.sheet === undefined ? '' : writeSheetWords(token.sheet)}${token.text}`
    case 'table':
      return `${token.table}[${token.text}]`
    case 'space':
    case 'number':
    case 'string':
    case 'error':
    case 'mark':
      return token.text
  }
}
export function withTokens(formula: Formula, change: (token: Token, known: ReadonlySet<string>) => Token): Formula {
  const tokens = tokensOf(formula),
    local = localWords(tokens),
    next = tokens.map((t, i) => {
      const here = local[i]
      return here === undefined || here.isLocal ? t : change(t, here.known)
    })
  return next.every((t, i) => t === tokens[i]) ? formula : { ...formula, parts: joinedText(next.map(written)) }
}
const isTable = (token: Token, name: string): boolean =>
  token.kind === 'table'
    ? token.table.toLowerCase() === name
    : token.kind === 'word' && !token.called && token.sheet === undefined && token.text.toLowerCase() === name
export function tableCalled(token: Token, known: ReadonlySet<string>, name: string, next: string): Token {
  if (!isTable(token, name)) return token
  if (token.kind === 'table') return { ...token, table: next }
  return known.has(next.toLowerCase())
    ? { kind: 'table', table: next, text: '#Data' }
    : token.kind === 'word'
      ? { ...token, text: next }
      : token
}
export function withTablesNow(book: WorkbookReader, formula: Formula): Formula {
  if ((book.seen?.tables ?? []).length === 0) return formula
  const now = book.sheets.flatMap((s) => s.parts.tables),
    taken = new Set([...now, ...book.names].map((t) => t.name.toLowerCase()))
  return (book.seen?.tables ?? []).reduce((read, { id, name, columns }) => {
    const table = now.find((t) => t.id === id),
      before = name.toLowerCase()
    if (table === undefined) return read
    const headings = new Set(table.columns.map((c) => c.name.toLowerCase())),
      names = new Map(
        columns.flatMap((c) => {
          const next = table.columns.find((n) => n.column === c.column)?.name
          return next === undefined || headings.has(c.name.toLowerCase()) ? [] : [[c.name.toLowerCase(), next] as const]
        }),
      )
    const called =
      table.name === name || taken.has(before)
        ? read
        : withTokens(read, (t, known) => tableCalled(t, known, before, table.name))
    return names.size === 0 ? called : withTokens(called, (t) => headed(t, table.name.toLowerCase(), names))
  }, formula)
}
const named = (name: string, names: ReadonlyMap<string, string>): string => names.get(name.toLowerCase()) ?? name
function headed(t: Token, table: string, names: ReadonlyMap<string, string>): Token {
  if (t.kind !== 'table' || t.table.toLowerCase() !== table) return t
  const words = readTableWords(t.text),
    from = words.from === undefined ? undefined : named(words.from, names),
    last = words.to === undefined ? undefined : named(words.to, names)
  return from === words.from && last === words.to
    ? t
    : { ...t, text: writeTableWords({ ...words, from, to: last }, 'shown').slice(1, -1) }
}
export function renameHeadings(to: Recording, table: string, names: ReadonlyMap<string, string>): void {
  const wanted = table.toLowerCase(),
    lower = new Map([...names].map(([from, next]) => [from.toLowerCase(), next]))
  everyFormula(
    to,
    withWords((text) => text.toLowerCase().includes(`${wanted}[`)),
    (formula) => withTokens(formula, (t) => headed(t, wanted, lower)),
  )
}
export function renameTable(to: Recording, from: string, next: string): void {
  const wanted = from.toLowerCase()
  everyFormula(
    to,
    withWords((text) => text.toLowerCase().includes(wanted)),
    (formula) => withTokens(formula, (t, known) => tableCalled(t, known, wanted, next)),
  )
}
export function tableGone(to: Recording, on: SheetId, table: Table): void {
  const wanted = table.name.toLowerCase(),
    sheet = to.sheet(on)
  const plain = (text: string, home: Home): FormulaPart => {
    const words = readTableWords(text),
      row = home.row === undefined || home.sheet !== on ? undefined : sheet.rows.positionOf(home.row),
      box = tableBox(sheet, table, words, row)
    if ('error' in box) return box.error === '#VALUE!' ? '#VALUE!' : '#REF!'
    const area = areaIn(sheet, box),
      loose = words.rows.includes('this row'),
      one = box.fromRow === box.toRow && box.fromColumn === box.toColumn
    return area === undefined
      ? '#REF!'
      : {
          shape: one ? 'cell' : 'range',
          sheet: home.sheet === on ? undefined : on,
          lastSheet: undefined,
          area,
          fixed: { fromRow: !loose, toRow: !loose, fromColumn: true, toColumn: true },
        }
  }
  everyFormula(
    to,
    withWords((text) => text.toLowerCase().includes(wanted)),
    (formula, home) => {
      const tokens = tokensOf(formula),
        local = localWords(tokens),
        ours = (t: Token, i: number): boolean => isTable(t, wanted) && local[i]?.isLocal !== true
      return tokens.some(ours)
        ? {
            ...formula,
            parts: joinedText(
              tokens.map((t, i) => (ours(t, i) ? plain(t.kind === 'table' ? t.text : '', home) : written(t))),
            ),
          }
        : formula
    },
  )
}

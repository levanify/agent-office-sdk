import { mostColumns, mostRows } from './ids.ts'

export function columnLetters(position: number): string {
  let n = position,
    letters = ''
  while (n > 0) {
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
    n = Math.floor((n - 1) / 26)
  }
  return letters
}
export function columnPosition(letters: string): number {
  let n = 0
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) & 31)
  return n
}
export interface Box {
  readonly fromRow: number
  readonly fromColumn: number
  readonly toRow: number
  readonly toColumn: number
}
export interface Spot {
  readonly sheet: string | undefined
  readonly box: Box | undefined
  readonly whole: 'cells' | 'rows' | 'columns' | 'sheet'
}

const plainName = /^[A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*$/,
  looksLikeCell = /^([A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*)$/
export const quotedSheet = (name: string): string =>
  plainName.test(name) && !looksLikeCell.test(name) ? name : `'${name.replaceAll("'", "''")}'`

export function splitSheet(text: string): { readonly sheet: string | undefined; readonly rest: string } {
  if (text.startsWith("'")) {
    let i = 1
    while (i < text.length && !(text[i] === "'" && text[i + 1] !== "'")) i += text[i] === "'" ? 2 : 1
    if (text[i + 1] === '!') return { sheet: text.slice(1, i).replaceAll("''", "'"), rest: text.slice(i + 2) }
    return text.length === i + 1
      ? { sheet: text.slice(1, i).replaceAll("''", "'"), rest: '' }
      : { sheet: undefined, rest: text }
  }
  const mark = text.lastIndexOf('!')
  return mark < 0 ? { sheet: undefined, rest: text } : { sheet: text.slice(0, mark), rest: text.slice(mark + 1) }
}
export function readSpot(text: string): Spot | undefined {
  const { sheet, rest } = splitSheet(text.trim()),
    plain = rest.replaceAll('$', '')
  if (plain === '') return sheet === undefined ? undefined : { sheet, box: undefined, whole: 'sheet' }
  const cells = /^([A-Za-z]{1,3})(\d{1,7})(?::([A-Za-z]{1,3})(\d{1,7}))?$/.exec(plain)
  if (cells !== null) {
    const a = columnPosition(cells[1] ?? ''),
      b = Number(cells[2]),
      c = cells[3] === undefined ? a : columnPosition(cells[3]),
      d = cells[4] === undefined ? b : Number(cells[4])
    const box = { fromRow: Math.min(b, d), fromColumn: Math.min(a, c), toRow: Math.max(b, d), toColumn: Math.max(a, c) }
    return box.fromRow < 1 || box.toRow > mostRows || box.toColumn > mostColumns
      ? undefined
      : { sheet, box, whole: 'cells' }
  }
  const rows = /^(\d{1,7})(?::(\d{1,7}))?$/.exec(plain)
  if (rows !== null) {
    const a = Number(rows[1]),
      b = rows[2] === undefined ? a : Number(rows[2])
    return a < 1 || b < 1 || a > mostRows || b > mostRows
      ? undefined
      : {
          sheet,
          box: { fromRow: Math.min(a, b), fromColumn: 1, toRow: Math.max(a, b), toColumn: mostColumns },
          whole: 'rows',
        }
  }
  const columns = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(plain)
  if (columns !== null) {
    const a = columnPosition(columns[1] ?? ''),
      b = columnPosition(columns[2] ?? '')
    return Math.max(a, b) > mostColumns
      ? undefined
      : {
          sheet,
          box: { fromRow: 1, fromColumn: Math.min(a, b), toRow: mostRows, toColumn: Math.max(a, b) },
          whole: 'columns',
        }
  }
  return undefined
}
export const writeBox = (box: Box, whole: Spot['whole'] = 'cells'): string =>
  whole === 'rows'
    ? `${box.fromRow}:${box.toRow}`
    : whole === 'columns'
      ? `${columnLetters(box.fromColumn)}:${columnLetters(box.toColumn)}`
      : box.fromRow === box.toRow && box.fromColumn === box.toColumn
        ? `${columnLetters(box.fromColumn)}${box.fromRow}`
        : `${columnLetters(box.fromColumn)}${box.fromRow}:${columnLetters(box.toColumn)}${box.toRow}`

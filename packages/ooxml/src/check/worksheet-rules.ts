import { attribute, childrenOf, elementsOf, everyElement, numberAt, type Element } from '../xml/element.ts'
import { unescape } from '../xml/read.ts'
import { found, type Found } from './fault.ts'
import { lettersToNumber, SheetRows } from './sheet-rows.ts'

export interface SheetNumbers { readonly styles: number; readonly looks: number; readonly texts: number; readonly marks: number }
export interface CheckedCells { readonly faults: readonly Found[]; readonly formulas: readonly string[]; readonly texts: ReadonlyMap<string, string> }
const mostRows = 1_048_576, mostColumns = 16_384, longestText = 32_767, types: ReadonlySet<string> = new Set(['', 'n', 's', 'str', 'b', 'e', 'd', 'inlineStr'])
const letters = (column: number): string => { let n = column, text = ''; while (n > 0) { text = String.fromCharCode(65 + ((n - 1) % 26)) + text; n = Math.floor((n - 1) / 26) } return text }

class Counted {
  readonly #kinds = new Map<string, Found & { readonly count: number }>()
  readonly add = (f: Found): void => { const key = `${f.kind}|${f.message}`, before = this.#kinds.get(key); this.#kinds.set(key, { ...(before ?? f), count: (before?.count ?? 0) + 1 }) }
  get all(): readonly Found[] { return [...this.#kinds.values()].map(({ count, ...f }) => (count === 1 ? f : { ...f, message: `${f.message}. ${count} times` })) }
}
export function checkCells(text: string, sheet: Element, numbers: SheetNumbers, unchanged: boolean): CheckedCells {
  const faults = new Counted(), rows = new SheetRows(text), formulas: string[] = [], texts = new Map<string, string>(), masters = new Set<string>(), children = new Set<string>(), wanted = headings(sheet)
  let row = 0, column = 0
  for (let kind = rows.next(); kind !== 'end'; kind = rows.next()) {
    if (kind === 'row end') continue
    if (kind === 'row') {
      if (rows.row <= row) faults.add(found('wrong order', `row ${rows.row}`, 'Rows have to stand in order'))
      if (rows.row < 1 || rows.row > mostRows) faults.add(found('bad place', `row ${rows.row}`, 'A row is outside the sheet'))
      ;({ row } = rows)
      column = 0
      continue
    }
    const at = `${letters(rows.column)}${row}`
    if (rows.column <= column) faults.add(found('wrong order', at, 'Cells have to stand in order'))
    if (rows.column > mostColumns) faults.add(found('bad place', at, 'A cell is outside the sheet'))
    ;({ column } = rows)
    if (rows.style >= numbers.styles) faults.add(found('number out of range', at, 'The style of a cell is not there'))
    if (rows.meta > numbers.marks) faults.add(found('number out of range', at, 'A cell uses metadata that is not there'))
    if (!types.has(rows.type)) faults.add(found('unknown attribute', at, 'This kind of value does not exist'))
    if (rows.type === 's' && !(Number(rows.value) < numbers.texts)) faults.add(found('number out of range', at, 'The shared text of a cell is not there'))
    if (wanted || row < 5000) { if (rows.type === 's') texts.set(`${row}:${column}`, `#${rows.value ?? ''}`); else if (rows.type === 'str') texts.set(`${row}:${column}`, rows.value ?? ''); else if (rows.type === 'inlineStr') texts.set(`${row}:${column}`, unescape((rows.inline ?? '').replace(/<[^<>]*>/g, ''))) }
    if (!unchanged) {
      if ((rows.type === '' || rows.type === 'n') && rows.value !== undefined && !Number.isFinite(Number(rows.value))) faults.add(found('bad place', at, 'A number cannot be read'))
      if ((rows.value?.length ?? 0) > longestText) faults.add(found('number out of range', at, 'A text is too long for a cell'))
      if (rows.hasFormula && (rows.formula?.length ?? 0) > 8192) faults.add(found('number out of range', at, 'A formula is too long'))
    }
    if (!rows.hasFormula) continue
    formulas.push(at)
    if (rows.plainFormula) continue
    const tag = rows.formulaTag ?? '', group = /\ssi="(\d+)"/.exec(tag)?.[1]
    if (group !== undefined) (/\sref="/.test(tag) ? masters : children).add(group)
    if (/\st="(array|dataTable)"/.test(tag) && !/\sref="/.test(tag)) faults.add(found('missing attribute', at, 'An array formula needs its range'))
  }
  for (const group of children) if (!masters.has(group)) faults.add(found('number out of range', `shared formula ${group}`, 'A shared formula has no first cell'))
  return { faults: [...faults.all, ...sheetFaults(sheet, numbers)], formulas, texts }
}
const headings = (sheet: Element): boolean => childrenOf(sheet, 'tableParts').length > 0

interface Box { readonly top: number; readonly left: number; readonly bottom: number; readonly right: number }
function boxIn(ref: string): Box | undefined {
  const m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(ref)
  if (m === null) return undefined
  const number = (t: string): number => lettersToNumber(t, 0, t.length), left = number(m[1] ?? ''), top = Number(m[2])
  return { top, left, bottom: m[4] === undefined ? top : Number(m[4]), right: m[3] === undefined ? left : number(m[3]) }
}
function sheetFaults(sheet: Element, numbers: SheetNumbers): readonly Found[] {
  const faults: Found[] = [], merges = childrenOf(childrenOf(sheet, 'mergeCells')[0], 'mergeCell').map((m) => boxIn(attribute(m, 'ref') ?? '')), boxes = merges.flatMap((b) => b ?? []).sort((a, b) => a.top - b.top)
  if (merges.some((b) => b === undefined || (b.top === b.bottom && b.left === b.right))) faults.push(found('bad place', 'mergeCell', 'A merged area needs a range'))
  for (const [i, a] of boxes.entries()) for (let j = i + 1; j < boxes.length; j++) { const b = boxes[j]; if (b === undefined || b.top > a.bottom) break; if (b.left <= a.right && a.left <= b.right) faults.push(found('bad place', 'mergeCell', 'Two merged areas overlap')) }
  let last = 0
  for (const c of childrenOf(childrenOf(sheet, 'cols')[0], 'col')) {
    const min = numberAt(c, 'min') ?? 0, max = numberAt(c, 'max') ?? 0
    if (min <= last || max < min || max > mostColumns) faults.push(found('bad place', `col ${min}`, 'Widths of columns overlap, or stand in the wrong order'))
    if ((numberAt(c, 'style') ?? 0) >= numbers.styles) faults.push(found('number out of range', `col ${min}`, 'The style of a column is not there'))
    last = max
  }
  for (const e of elementsOf(sheet)) if (attribute(e, 'count') !== undefined && numberAt(e, 'count') !== elementsOf(e).length) faults.push(found('facts disagree', e.name, 'It says another number than it has'))
  for (const g of childrenOf(sheet, 'conditionalFormatting')) for (const r of childrenOf(g, 'cfRule')) if ((numberAt(r, 'dxfId') ?? -1) >= numbers.looks) faults.push(found('number out of range', 'dxfId', 'The look of a rule is not there'))
  const ids = new Set<string>()
  for (const e of everyElement(sheet)) if (e.name === 'x14:cfRule') { const id = attribute(e, 'id'); if (id === undefined) continue; if (ids.has(id)) faults.push(found('same id', 'x14:cfRule', 'Two rules have the same ID')); ids.add(id) }
  return faults
}

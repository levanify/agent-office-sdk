import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { isOurCopy } from './known-copy.ts'

const KeptValue = Schema.Union([Schema.Finite, Schema.String, Schema.Boolean])
const KeptState = Schema.Literals(['may_be_old', 'out_of_date', 'missing'])
export interface KeptCell {
  readonly state: typeof KeptState.Type | undefined
  readonly value: typeof KeptValue.Type | undefined
  readonly format: string | undefined
}
export interface HtmlCell {
  readonly text: string
  readonly style: ReadonlyMap<string, string>
  readonly rows: number
  readonly columns: number
  readonly kept: KeptCell | undefined
}
const copied = [
  'font-weight',
  'font-style',
  'text-decoration-line',
  'text-decoration',
  'color',
  'background-color',
  'background',
  'text-align',
  'vertical-align',
  'font-size',
  'font-family',
  'white-space',
  'mso-number-format',
  'border-top',
  'border-bottom',
  'border-left',
  'border-right',
] as const

function rulesIn(page: Document): ReadonlyMap<string, string> {
  const rules = new Map<string, string>()
  for (const sheet of page.querySelectorAll('style'))
    for (const [, names = '', body = ''] of sheet.textContent
      .replace(/<!--|-->/g, '')
      .matchAll(/(?<![^{}])([^{}]+)\{([^{}]*)\}/g))
      for (const name of names.split(','))
        rules.set(name.trim().toLowerCase(), `${rules.get(name.trim().toLowerCase()) ?? ''};${body}`)
  return rules
}
function styleOf(cell: Element, rules: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const inner = cell.querySelector('b, strong') === null ? '' : 'font-weight:700',
    slanted = cell.querySelector('i, em') === null ? '' : 'font-style:italic'
  const texts = [
    rules.get('td'),
    ...[...cell.classList].map((name) => rules.get(`.${name.toLowerCase()}`)),
    cell.getAttribute('align') === null ? '' : `text-align:${cell.getAttribute('align') ?? ''}`,
    inner,
    slanted,
    cell.getAttribute('style') ?? '',
  ]
  const style = new Map<string, string>()
  for (const line of texts.join(';').split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/)) {
    const at = line.indexOf(':'),
      name = line.slice(0, at).trim().toLowerCase()
    if (at > 0 && copied.some((c) => c === name))
      style.set(name === 'background' ? 'background-color' : name, line.slice(at + 1).trim())
  }
  return style
}
function textOf(cell: Element): string {
  const copy = cell.cloneNode(true)
  if (!(copy instanceof Element)) return ''
  for (const br of copy.querySelectorAll('br')) br.replaceWith('\n')
  return copy.textContent
    .replace(/(?<![ \t\r])[ \t\r]*\n[ \t\r]*/g, '\n')
    .replace(/\u00a0/g, ' ')
    .trim()
}
function keptIn(cell: Element): KeptCell | undefined {
  const said = cell.getAttribute('data-ao-value'),
    value = said === null ? undefined : valueIn(said)
  return value === undefined && said !== null
    ? undefined
    : {
        value,
        format: cell.getAttribute('data-ao-format') ?? undefined,
        state: Result.getOrUndefined(readAs(KeptState, cell.getAttribute('data-ao-state'))),
      }
}
function valueIn(said: string): KeptCell['value'] {
  const refuse = (): undefined => undefined
  try {
    return Result.getOrUndefined(readAs(KeptValue, JSON.parse(said)))
  } catch {
    return refuse()
  }
}
const isHidden = (element: Element): boolean => /(^|;)\s*display\s*:\s*none/i.test(element.getAttribute('style') ?? '')
function hiddenColumns(table: HTMLTableElement): ReadonlySet<number> {
  const hidden = new Set<number>()
  let at = 0
  for (const column of table.querySelectorAll<HTMLTableColElement>('col'))
    for (let n = 0; n < Math.max(1, column.span); n++) {
      if (isHidden(column)) hidden.add(at)
      at++
    }
  return hidden
}
export function tableInHtml(
  html: string,
  { onlyShown = false }: { readonly onlyShown?: boolean } = {},
): readonly (readonly (HtmlCell | undefined)[])[] | undefined {
  const page = new DOMParser().parseFromString(html, 'text/html'),
    table = page.querySelector('table')
  if (table === null) return undefined
  const isOurs = isOurCopy(table.getAttribute('data-ao-clip') ?? ''),
    rules = rulesIn(page),
    grid: (HtmlCell | undefined)[][] = []
  for (const [row, line] of [...table.rows].entries()) {
    const here = (grid[row] ??= [])
    let column = 0
    for (const cell of line.cells) {
      while (column in here) column++
      const kept = isOurs ? keptIn(cell) : undefined
      const rows = Math.max(1, cell.rowSpan),
        columns = Math.max(1, cell.colSpan)
      for (let r = 0; r < rows; r++)
        for (let c = 0; c < columns; c++)
          (grid[row + r] ??= [])[column + c] =
            r === 0 && c === 0 ? { text: textOf(cell), style: styleOf(cell, rules), rows, columns, kept } : undefined
      column += columns
    }
  }
  if (!onlyShown) return grid
  const lines = [...table.rows],
    columns = hiddenColumns(table)
  return grid
    .filter((_, row) => {
      const line = lines[row]
      return line === undefined || !isHidden(line)
    })
    .map((row) => Array.from(row).filter((_, column) => !columns.has(column)))
}

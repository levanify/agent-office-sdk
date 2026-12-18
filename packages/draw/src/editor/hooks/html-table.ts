import { z } from 'zod'
import { isOurCopy } from './known-copy.ts'

const KeptValue = z.union([z.number(), z.string(), z.boolean()])
export interface KeptCell { readonly value: z.infer<typeof KeptValue> | undefined; readonly format: string | undefined }
export interface HtmlCell { readonly text: string; readonly style: ReadonlyMap<string, string>; readonly rows: number; readonly columns: number; readonly kept: KeptCell | undefined }
const copied = ['font-weight', 'font-style', 'text-decoration-line', 'text-decoration', 'color', 'background-color', 'background', 'text-align', 'vertical-align', 'font-size', 'font-family', 'white-space', 'mso-number-format', 'border-top', 'border-bottom', 'border-left', 'border-right'] as const

function rulesIn(page: Document): ReadonlyMap<string, string> {
  const rules = new Map<string, string>()
  for (const sheet of page.querySelectorAll('style')) for (const [, names = '', body = ''] of sheet.textContent.replace(/<!--|-->/g, '').matchAll(/(?<![^{}])([^{}]+)\{([^{}]*)\}/g))
    for (const name of names.split(',')) rules.set(name.trim().toLowerCase(), `${rules.get(name.trim().toLowerCase()) ?? ''};${body}`)
  return rules
}
function styleOf(cell: Element, rules: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const inner = cell.querySelector('b, strong') === null ? '' : 'font-weight:700', slanted = cell.querySelector('i, em') === null ? '' : 'font-style:italic'
  const texts = [rules.get('td'), ...[...cell.classList].map((name) => rules.get(`.${name.toLowerCase()}`)), cell.getAttribute('align') === null ? '' : `text-align:${cell.getAttribute('align') ?? ''}`, inner, slanted, cell.getAttribute('style') ?? '']
  const style = new Map<string, string>()
  for (const line of texts.join(';').split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/)) {
    const at = line.indexOf(':'), name = line.slice(0, at).trim().toLowerCase()
    if (at > 0 && copied.some((c) => c === name)) style.set(name === 'background' ? 'background-color' : name, line.slice(at + 1).trim())
  }
  return style
}
function textOf(cell: Element): string {
  const copy = cell.cloneNode(true)
  if (!(copy instanceof Element)) return ''
  for (const br of copy.querySelectorAll('br')) br.replaceWith('\n')
  return copy.textContent.replace(/(?<![ \t\r])[ \t\r]*\n[ \t\r]*/g, '\n').replace(/\u00a0/g, ' ').trim()
}
function keptIn(cell: Element): KeptCell | undefined {
  const said = cell.getAttribute('data-ao-value'), value = said === null ? undefined : valueIn(said)
  return value === undefined && said !== null ? undefined : { value, format: cell.getAttribute('data-ao-format') ?? undefined }
}
function valueIn(said: string): KeptCell['value'] {
  const refuse = (): undefined => undefined
  try { return KeptValue.safeParse(JSON.parse(said)).data } catch { return refuse() }
}
export function tableInHtml(html: string): readonly (readonly (HtmlCell | undefined)[])[] | undefined {
  const page = new DOMParser().parseFromString(html, 'text/html'), table = page.querySelector('table')
  if (table === null) return undefined
  const isOurs = isOurCopy(table.getAttribute('data-ao-clip') ?? ''), rules = rulesIn(page), grid: (HtmlCell | undefined)[][] = []
  for (const [row, line] of [...table.rows].entries()) {
    const here = (grid[row] ??= [])
    let column = 0
    for (const cell of line.cells) {
      while (column in here) column++
      const kept = isOurs ? keptIn(cell) : undefined
      const rows = Math.max(1, cell.rowSpan), columns = Math.max(1, cell.colSpan)
      for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) (grid[row + r] ??= [])[column + c] = r === 0 && c === 0 ? { text: textOf(cell), style: styleOf(cell, rules), rows, columns, kept } : undefined
      column += columns
    }
  }
  return grid
}

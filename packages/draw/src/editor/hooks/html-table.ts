export interface HtmlCell { readonly text: string; readonly style: ReadonlyMap<string, string>; readonly rows: number; readonly columns: number; readonly own: ReadonlyMap<string, string> }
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
export function tableInHtml(html: string): readonly (readonly (HtmlCell | undefined)[])[] | undefined {
  const page = new DOMParser().parseFromString(html, 'text/html'), table = page.querySelector('table')
  if (table === null) return undefined
  const rules = rulesIn(page), grid: (HtmlCell | undefined)[][] = []
  for (const [row, line] of [...table.rows].entries()) {
    const here = (grid[row] ??= [])
    let column = 0
    for (const cell of line.cells) {
      while (column in here) column++
      const own = new Map([...cell.attributes].filter((a) => a.name.startsWith('data-')).map((a): readonly [string, string] => [a.name, a.value]))
      const rows = Math.max(1, cell.rowSpan), columns = Math.max(1, cell.colSpan)
      for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) (grid[row + r] ??= [])[column + c] = r === 0 && c === 0 ? { text: textOf(cell), style: styleOf(cell, rules), rows, columns, own } : undefined
      column += columns
    }
  }
  return grid
}

import { escapeText, escapeValue, type Element } from '@office/ooxml'

const empty: ReadonlySet<string> = new Set(['meta', 'br', 'img', 'col', 'hr'])
export function writtenHtml(root: Element): string {
  const out: string[] = []
  const write = ({ name, attributes, children }: Element): void => {
    out.push(`<${name}`)
    for (const [key, value] of Object.entries(attributes)) out.push(` ${key}="${escapeValue(value)}"`)
    if (empty.has(name)) {
      out.push('/>')
      return
    }
    out.push('>')
    for (const child of children) {
      if (typeof child !== 'string') write(child)
      else out.push(name === 'style' ? child.replaceAll(/[<&]/g, '') : escapeText(child))
    }
    out.push(`</${name}>`)
  }
  write(root)
  return out.join('')
}

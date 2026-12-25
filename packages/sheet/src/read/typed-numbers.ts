import type { Formula } from '../model/cell.ts'

export function typedNumbersIn(formula: Formula): readonly string[] {
  const text = formula.parts
      .map((part) => (typeof part === 'string' ? part : '§'))
      .join('')
      .replace(/"(?:[^"]|"")*"/g, '""'),
    found: string[] = []
  for (const m of text.matchAll(/(^|[-+*/^&(,\s])(\d+(?:\.\d+)?%?)(?=\s*(.|$))/g)) {
    const [all, before = '', number = '', after = ''] = m,
      left =
        text
          .slice(0, m.index + all.length - number.length)
          .trimEnd()
          .at(-1) ?? ''
    if (['0', '1', '100%'].includes(number) || (before === '' && after === '')) continue
    if ((/[-+*/^]/.test(left) && !/^[-+]$/.test(text.slice(0, m.index + 1).trim())) || /[-+*/^]/.test(after))
      found.push(number)
  }
  return found
}

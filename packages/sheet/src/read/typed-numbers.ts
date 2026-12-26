import type { Formula } from '../model/cell.ts'

interface Call {
  readonly name: string
  readonly from: number
  readonly to: number
  readonly comma: number
}
const readsText = /^(?:MID|LEFT|RIGHT|FIND|SEARCH|REPLACE|SUBSTITUTE|TEXT)$/i
function callsIn(text: string): readonly Call[] {
  const found: Call[] = [],
    open: Call[] = []
  for (const m of text.matchAll(/(?<![\w.])([A-Za-z][\w.]*)?[({]|[)},]/g)) {
    const sign = m[0].at(-1) ?? '',
      last = open.at(-1)
    if (sign === '(' || sign === '{')
      open.push({ name: m[1] ?? '', from: m.index + m[0].length, to: text.length, comma: Infinity })
    else if (last === undefined) continue
    else if (sign === ',') open[open.length - 1] = { ...last, comma: Math.min(last.comma, m.index) }
    else {
      open.pop()
      found.push({ ...last, to: m.index })
    }
  }
  return [...found, ...open]
}
export function typedNumbersIn(formula: Formula): readonly string[] {
  const text = formula.parts
      .map((part) => (typeof part === 'string' ? part : '§'))
      .join('')
      .replace(/"(?:[^"]|"")*"/g, '""'),
    found: string[] = []
  let calls: readonly Call[] | undefined
  for (const m of text.matchAll(/(^|[-+*/^&(,\s])(\d+(?:\.\d+)?%?)(?=\s*(.|$))/g)) {
    const [all, before = '', number = '', after = ''] = m,
      at = m.index + all.length - number.length,
      left = text.slice(0, at).trimEnd().at(-1) ?? ''
    if (['0', '1', '100%'].includes(number) || (before === '' && after === '')) continue
    calls ??= callsIn(text)
    const around = calls.filter((c) => c.from <= at && at < c.to).toSorted((x, y) => y.from - x.from),
      inside = around[0]
    if (around.some((c) => readsText.test(c.name))) continue
    const isAnswer = left === ',' && /[,)]/.test(after) && inside?.name.toUpperCase() === 'IF' && inside.comma < at
    if (
      isAnswer ||
      (/[-+*/^]/.test(left) && !/^[-+]$/.test(text.slice(0, m.index + 1).trim())) ||
      /[-+*/^]/.test(after)
    )
      found.push(number)
  }
  return found
}

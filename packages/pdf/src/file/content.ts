import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type Instruction } from '@office/draw'
import { invalid, latin, unsupported, type Resolve } from './objects.ts'
import type { Sheet } from './page-tree.ts'

const channel = (value: number): string => Math.round(Math.max(0, Math.min(1, value)) * 255).toString(16).padStart(2, '0').toUpperCase()
export function commands(page: Sheet, resolve: Resolve): readonly Instruction[] | Refusal {
  if (page.contents === undefined) return []
  const object = resolve(page.contents)
  if (isRefusal(object)) return object
  if (object.stream === undefined) return invalid()
  if (object.fields.has('/Filter') || object.stream.length > 1024 * 1024) return unsupported()
  const output: Instruction[] = [], operands: number[] = []
  let colour = '#000000', path = '', count = 0
  for (const match of latin(object.stream).matchAll(/%[^\r\n]*|[^\s%]+/g)) {
    const token = match[0]
    if (token.startsWith('%')) continue
    if (++count > 100000) return unsupported()
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(token)) {
      const n = Number(token)
      if (Math.abs(n) > 1000000 || operands.length === 6) return invalid()
      operands.push(n)
      continue
    }
    const [a = 0, b = 0, c = 0, d = 0] = operands
    if (token === 'rg' && operands.length === 3) colour = '#' + operands.map(channel).join('')
    else if (token === 'g' && operands.length === 1) colour = '#' + channel(a).repeat(3)
    else if (token === 're' && operands.length === 4) path += rectangle(a, b, c, d)
    else if ((token === 'm' || token === 'l') && operands.length === 2) path += `${token.toUpperCase()}${a} ${b}`
    else if (token === 'h' && operands.length === 0) path += 'Z'
    else if ((token === 'f' || token === 'f*') && operands.length === 0 && path !== '') {
      output.push({ kind: 'path', path, fill: { kind: 'solid', colour }, evenOdd: token === 'f*' })
      path = ''
    } else return refuse('unsupported', 'This page uses unsupported PDF drawing commands')
    operands.length = 0
  }
  return path === '' && operands.length === 0 ? output : invalid()
}

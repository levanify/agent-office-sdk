import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type Instruction, type Matrix, type Media } from '@office/draw'
import { dictionary, invalid, latin, reference, unsupported, type Resolve } from './objects.ts'
import { pageImages } from './images.ts'
import type { Sheet } from './page-tree.ts'

const channel = (value: number): string =>
  Math.round(Math.max(0, Math.min(1, value)) * 255)
    .toString(16)
    .padStart(2, '0')
    .toUpperCase()
interface State {
  readonly matrix: Matrix
  readonly colour: string
}
function concatenate([a, b, c, d, e, f]: Matrix, [g, h, i, j, k, l]: Matrix): Matrix {
  return [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f]
}
export function commands(
  page: Sheet,
  resolve: Resolve,
  imageOf: (name: string) => Instruction | Refusal,
  intent: 'view' | 'print' | 'validate' = 'view',
): readonly Instruction[] | Refusal {
  const stream = contents(page, resolve)
  if (isRefusal(stream)) return stream
  const output: Instruction[] = [],
    operands: number[] = [],
    stack: State[] = []
  let matrix: Matrix = [1, 0, 0, 1, 0, 0],
    name: string | undefined
  const visibility: boolean[] = []
  let visible = true,
    property: string | undefined
  const paint = (item: Instruction): void => {
    if (visible && intent !== 'validate') output.push({ kind: 'group', matrix, inside: [item] })
  }
  let colour = '#000000',
    path = '',
    count = 0
  for (const match of latin(stream).matchAll(/%[^\r\n]*|[^\s%]+/g)) {
    const token = match[0]
    if (token.startsWith('%')) continue
    if (++count > 100000) return unsupported()
    if (name !== undefined) {
      if (name === '/OC' && property === undefined && /^\/[\w.-]+$/.test(token)) {
        property = token
        continue
      }
      if (property !== undefined) {
        if (token !== 'BDC') return invalid()
        if (visibility.length >= 64) return unsupported()
        const resources = dictionary(page.resources, resolve)
        if (isRefusal(resources)) return resources
        const properties = dictionary(resources.get('/Properties'), resolve)
        if (isRefusal(properties)) return properties
        const ref = reference(properties.get(property))
        if (ref === undefined) return invalid()
        const group = page.groups.get(ref)
        if (group === undefined) {
          const other = resolve(ref)
          return !isRefusal(other) && other.fields.get('/Type') === '/OCMD' ? unsupported() : invalid()
        }
        visibility.push(visible)
        visible = visible && (intent === 'validate' || group[intent])
        property = undefined
      } else if (token !== 'Do') return unsupported()
      else if (visible) {
        const image = imageOf(name)
        if (isRefusal(image)) return image
        paint(image)
      }
      name = undefined
      continue
    }
    if (/^\/[\w.-]+$/.test(token) && operands.length === 0 && path === '') {
      name = token
      continue
    }
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(token)) {
      const n = Number(token)
      if (Math.abs(n) > 1000000 || operands.length === 6) return invalid()
      operands.push(n)
      continue
    }
    const [a = 0, b = 0, c = 0, d = 0] = operands
    if (token === 'EMC' && operands.length === 0 && path === '') {
      const previous = visibility.pop()
      if (previous === undefined) return invalid()
      visible = previous
    } else if (token === 'q' && operands.length === 0 && path === '' && stack.length < 64)
      stack.push({ matrix, colour })
    else if (token === 'Q' && operands.length === 0 && path === '') {
      const saved = stack.pop()
      if (saved === undefined) return invalid()
      matrix = saved.matrix
      colour = saved.colour
    } else if (token === 'cm' && operands.length === 6 && path === '') {
      matrix = concatenate(matrix, [a, b, c, d, operands[4] ?? 0, operands[5] ?? 0])
      if (matrix.some((value) => Math.abs(value) > 1000000)) return unsupported()
    } else if (token === 'rg' && operands.length === 3) colour = '#' + operands.map(channel).join('')
    else if (token === 'g' && operands.length === 1) colour = '#' + channel(a).repeat(3)
    else if (token === 're' && operands.length === 4) path += rectangle(a, b, c, d)
    else if ((token === 'm' || token === 'l') && operands.length === 2) path += `${token.toUpperCase()}${a} ${b}`
    else if (token === 'h' && operands.length === 0) path += 'Z'
    else if ((token === 'f' || token === 'f*') && operands.length === 0 && path !== '') {
      paint({ kind: 'path', path, fill: { kind: 'solid', colour }, evenOdd: token === 'f*' })
      path = ''
    } else return refuse('unsupported', 'This page uses unsupported PDF drawing commands')
    operands.length = 0
  }
  return name === undefined && visibility.length === 0 && stack.length === 0 && path === '' && operands.length === 0
    ? output
    : invalid()
}

export function contents(page: Sheet, resolve: Resolve): Uint8Array | Refusal {
  if (page.contents === undefined) return new Uint8Array()
  const object = resolve(page.contents)
  if (isRefusal(object)) return object
  if (object.stream === undefined) return invalid()
  if (
    object.fields.has('/OC') ||
    object.fields.has('/F') ||
    object.fields.has('/Filter') ||
    object.stream.length > 1024 * 1024
  )
    return unsupported()
  return object.stream
}

export function checkLayerContent(pages: readonly Sheet[], resolve: Resolve): Refusal | undefined {
  let remaining = 4 * 1024 * 1024
  const media = new Map<string, Media>()
  for (const page of pages) {
    const stream = contents(page, resolve)
    if (isRefusal(stream)) return stream
    remaining -= stream.length
    if (remaining < 0) return unsupported()
    const checked = commands(page, resolve, pageImages(page.resources, resolve, media).image, 'validate')
    if (isRefusal(checked)) return checked
  }
  return undefined
}

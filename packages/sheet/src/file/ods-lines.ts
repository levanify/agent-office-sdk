import { childrenOf, element, type Element } from '@office/ooxml'
import { masterPage } from './ods-package.ts'
import { columnPixels, shownOfPixels } from '../model/column-width.ts'

type Line = 'row' | 'column'
const digit = 7,
  dots = 96,
  points = 72
const inches: Readonly<Record<string, number>> = {
  in: 1,
  cm: 1 / 2.54,
  mm: 1 / 25.4,
  pt: 1 / points,
  pc: 1 / 6,
  px: 1 / dots,
}
const sizeNames = { row: 'style:row-height', column: 'style:column-width' } as const
const twoPlaces = (size: number): number => Math.round(size * 100) / 100
const lengthOf = (kind: Line, size: number): string =>
  kind === 'row' ? `${twoPlaces(size)}pt` : `${Math.round((columnPixels(size, digit) / dots) * 1e4) / 1e4}in`
function sizeIn(kind: Line, text: string | undefined): number | undefined {
  const [, amount, unit = ''] = /^(\d+(?:\.\d+)?|\.\d+)(in|cm|mm|pt|pc|px)$/.exec(text ?? '') ?? [],
    each = inches[unit]
  if (amount === undefined || each === undefined) return undefined
  const length = Number(amount) * each
  return twoPlaces(kind === 'row' ? length * points : shownOfPixels(Math.round(length * dots), digit))
}
const mostSize = { row: 409.5, column: 255 } as const

const hiddenTable = 'TA1'
const hiddenStyle = (): Element =>
  element('style:style', { 'style:name': hiddenTable, 'style:family': 'table', 'style:master-page-name': masterPage }, [
    element('style:table-properties', { 'table:display': 'false' }),
  ])
export const hiddenKept =
  'Hidden rows, columns or sheets stay in the file with their content, and anyone who opens it can show them.'
export class OdsLines {
  readonly #made = new Map<string, Element>()
  #hidesTables = false
  hiddenTable(): string {
    this.#hidesTables = true
    return hiddenTable
  }
  nameOf(kind: Line, size: number, isMeasured = false): string {
    const length = lengthOf(kind, size),
      key = `${kind} ${length} ${isMeasured}`,
      name = this.#made.get(key)?.attributes['style:name'] ?? `${kind === 'row' ? 'RO' : 'CO'}${this.#made.size + 1}`
    if (!this.#made.has(key))
      this.#made.set(
        key,
        element('style:style', { 'style:name': name, 'style:family': `table-${kind}` }, [
          element(`style:table-${kind}-properties`, {
            [sizeNames[kind]]: length,
            'style:use-optimal-row-height': kind === 'row' ? String(isMeasured) : undefined,
          }),
        ]),
      )
    return name
  }
  get styles(): readonly Element[] {
    return [...(this.#hidesTables ? [hiddenStyle()] : []), ...this.#made.values()]
  }
}
export class ReadLines {
  readonly #sizes = new Map<string, number>()
  readonly #hidden = new Set<string>()
  constructor(groups: readonly Element[]) {
    for (const style of groups.flatMap((group) => childrenOf(group, 'style:style'))) {
      const { 'style:family': family, 'style:name': name = '' } = style.attributes,
        [table] = childrenOf(style, 'style:table-properties')
      if (family === 'table' && ['false', '0'].includes(table?.attributes['table:display'] ?? ''))
        this.#hidden.add(name)
      const kind = family === 'table-row' ? 'row' : 'column'
      if (family !== `table-${kind}`) continue
      const [own] = childrenOf(style, `style:table-${kind}-properties`),
        size = sizeIn(kind, own?.attributes[sizeNames[kind]]),
        isAutomatic = own?.attributes['style:use-optimal-row-height'] === 'true'
      if (size !== undefined && size <= mostSize[kind] && !isAutomatic) this.#sizes.set(`${kind} ${name}`, size)
    }
  }
  isShown(style: string | undefined): boolean {
    return style === undefined || !this.#hidden.has(style)
  }
  sizeOf(kind: Line, style: string | undefined): number | undefined {
    return style === undefined ? undefined : this.#sizes.get(`${kind} ${style}`)
  }
}

import { each } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import type { Group, Value } from './chart-spec.ts'
import { ourNamespace } from './chart-rules.data.ts'
import { extensionIn, putExtension } from './extensions.ts'

export type AreaBlanks = 'office' | 'gap' | 'interpolate'
const uri = ourNamespace + '/areaBlanks'
export function areaBlanks(pieces: readonly Element[]): AreaBlanks {
  const policy = child(extensionIn(pieces, uri), 'ao:areaBlanks')?.attributes['val']
  return policy === 'interpolate' || policy === 'gap' ? policy : 'office'
}
export const withAreaBlanks = (pieces: readonly Element[], policy: AreaBlanks): readonly Element[] =>
  putExtension(
    pieces,
    uri,
    policy === 'office'
      ? undefined
      : element('c:ext', { uri }, [element('ao:areaBlanks', { 'xmlns:ao': ourNamespace, val: policy })]),
  )

function interpolated(values: readonly Value[]): readonly Value[] {
  const result = [...values]
  let last: number | undefined
  for (const [i, value] of values.entries()) {
    if (value === null) continue
    if (typeof value !== 'number') {
      last = undefined
      continue
    }
    const start = last === undefined ? undefined : values[last]
    if (last !== undefined && typeof start === 'number') {
      for (let j = last + 1; j < i; j++) {
        const t = (j - last) / (i - last)
        result[j] = start * (1 - t) + value * t
      }
    }
    last = i
  }
  return result
}
export function areaStack(group: Group, policy: AreaBlanks | undefined): Group | undefined {
  if (policy === undefined || policy === 'office' || group.kind !== 'area' || group.stack === 'none') return undefined
  return policy === 'gap'
    ? group
    : {
        ...group,
        series: each(group.series, (s) => ({ ...s, values: { ...s.values, values: interpolated(s.values.values) } })),
      }
}
export const incomplete = (group: Group, row: number): boolean =>
  group.series.some((s) => s.withoutValues !== true && typeof s.values.values[row] !== 'number')

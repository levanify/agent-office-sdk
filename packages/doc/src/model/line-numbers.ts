import { child, element, withAttributes, type Element } from '@office/ooxml'
import { drop, put, wholeOf } from './tree.ts'

export interface LineNumbers {
  readonly start: number
  readonly step: number
  readonly restart: 'page' | 'section' | 'continuous'
}
const restarts = { page: 'newPage', section: 'newSection', continuous: 'continuous' } as const
export function lineNumbersOf(properties: Element | undefined): LineNumbers | undefined {
  const values = child(properties, 'w:lnNumType')?.attributes
  if (values === undefined) return undefined
  const step = wholeOf(values['w:countBy']) ?? 1,
    start = wholeOf(values['w:start']) ?? 0
  if (step < 1 || !Number.isSafeInteger(step) || !Number.isSafeInteger(start + 1)) return undefined
  const restart = values['w:restart']
  return {
    step,
    start: Math.max(1, start + 1),
    restart: restart === 'continuous' ? 'continuous' : restart === 'newSection' ? 'section' : 'page',
  }
}
export function withLineNumbers(properties: Element, numbers: LineNumbers | null | undefined): Element {
  if (numbers === undefined) return properties
  if (numbers === null) return drop(properties, 'w:lnNumType')
  return put(
    properties,
    withAttributes(child(properties, 'w:lnNumType') ?? element('w:lnNumType'), {
      'w:countBy': numbers.step,
      'w:start': numbers.start - 1,
      'w:restart': restarts[numbers.restart],
    }),
  )
}

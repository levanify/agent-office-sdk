import { attribute, child, element, type Element } from '@office/ooxml'
import { Calculation } from '../model/workbook.ts'
import { badOds } from './ods-package.ts'

const plain = { loops: false, loopCount: 100, loopChange: 0.001, precisionAsShown: false } as const
export function odsCalculation(now: Calculation, hasPatterns: boolean): readonly Element[] {
  const same = now.loopCount === plain.loopCount && now.loopChange === plain.loopChange,
    loops =
      now.loops || !same
        ? [
            element('table:iteration', {
              'table:status': now.loops ? 'enable' : 'disable',
              'table:steps': now.loopCount,
              'table:maximum-difference': now.loopChange,
            }),
          ]
        : []
  if (loops.length === 0 && !now.precisionAsShown && !hasPatterns) return []
  return [
    element(
      'table:calculation-settings',
      {
        'table:precision-as-shown': now.precisionAsShown ? 'true' : undefined,
        'table:use-wildcards': hasPatterns ? 'true' : undefined,
      },
      loops,
    ),
  ]
}
function amount(text: string | undefined, usual: number, pattern: RegExp, least: number, most: number): number {
  if (text === undefined) return usual
  const value = Number(text)
  return pattern.test(text) && value >= least && value <= most ? value : badOds('Invalid calculation settings')
}
export function readOdsCalculation(body: Element, before: Calculation): Calculation {
  const settings = child(body, 'table:calculation-settings'),
    loops = child(settings, 'table:iteration'),
    on = (value: string | undefined) => value === 'true' || value === '1'
  return Calculation.parse({
    ...before,
    precisionAsShown: on(attribute(settings, 'table:precision-as-shown')),
    loops: attribute(loops, 'table:status') === 'enable',
    loopCount: amount(attribute(loops, 'table:steps'), plain.loopCount, /^\d+$/, 1, 32767),
    loopChange: amount(
      attribute(loops, 'table:maximum-difference'),
      plain.loopChange,
      /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/,
      0,
      Number.MAX_VALUE,
    ),
  })
}

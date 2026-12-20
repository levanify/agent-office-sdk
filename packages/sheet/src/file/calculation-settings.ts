import { attribute, child, element, flagAt, numberAt, withAttributes, type Element } from '@office/ooxml'
import { Calculation, legacyGeneration } from '../model/workbook.ts'

export function readCalculation(calcPr: Element | undefined, workbookPr: Element | undefined, zone: string): Calculation {
  const mode = attribute(calcPr, 'calcMode'), id = numberAt(calcPr, 'calcId')
  return Calculation.parse({
    ...(legacyGeneration(id) !== undefined ? { legacyCalcId: id } : {}),
    mode: mode === 'manual' || mode === 'autoNoTable' ? mode : 'auto', loops: flagAt(calcPr, 'iterate') ?? false, loopCount: numberAt(calcPr, 'iterateCount') ?? 100, loopChange: numberAt(calcPr, 'iterateDelta') ?? 0.001,
    precisionAsShown: flagAt(calcPr, 'fullPrecision') === false, date1904: flagAt(workbookPr, 'date1904') ?? false, zone, random: 1,
  })
}
export const doubtIn = (calcPr: Element | undefined): string | undefined =>
  attribute(calcPr, 'calcMode') === 'manual' ? 'This workbook calculates only when somebody asks, so its saved results may be old'
  : flagAt(calcPr, 'calcCompleted') === false ? 'This workbook was saved before it had finished calculating, so its saved results may be old' : undefined
export function writeCalculation(now: Calculation, old: Element | undefined, recalculate: boolean): Element {
  return withAttributes(old ?? element('calcPr', { calcId: 191029 }), {
    ...(now.legacyCalcId === undefined ? {} : { calcId: now.legacyCalcId }),
    calcMode: now.mode === 'auto' ? undefined : now.mode, iterate: now.loops ? true : undefined, iterateCount: now.loopCount === 100 ? undefined : now.loopCount, iterateDelta: now.loopChange === 0.001 ? undefined : now.loopChange,
    fullPrecision: now.precisionAsShown ? false : undefined, ...(recalculate ? { fullCalcOnLoad: true } : {}),
  })
}
export const usesDates1904 = (tree: Element): boolean => flagAt(child(tree, 'workbookPr'), 'date1904') ?? false

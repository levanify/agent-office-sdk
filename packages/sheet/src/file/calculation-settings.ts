import { ownData } from '@office/core'
import { attribute, childrenOf, child, element, flagAt, numberAt, withAttributes, type Element } from '@office/ooxml'
import { Calculation, legacyGeneration } from '../model/workbook.ts'
const ownCalculation = ownData(Calculation)

const regionSpace = 'urn:agent-office:workbook:currency-region:1'
function savedRegion(list: Element | undefined) {
  const found = childrenOf(list, 'ext').find((entry) => attribute(entry, 'uri') === regionSpace)
  const setting = child(found, 'ao:currencyRegion')
  if (attribute(setting, 'xmlns:ao') !== regionSpace) return undefined
  const value = attribute(setting, 'value')
  return value === 'GB' || value === 'US' ? value : undefined
}
export function withRegion(list: Element | undefined, region: Calculation['currencyRegion']): Element | undefined {
  const items = (list?.children ?? []).filter(
    (item) => typeof item === 'string' || item.name !== 'ext' || attribute(item, 'uri') !== regionSpace,
  )
  if (region !== undefined)
    items.push(
      element('ext', { uri: regionSpace }, [element('ao:currencyRegion', { 'xmlns:ao': regionSpace, value: region })]),
    )
  return items.length === 0 ? undefined : { ...(list ?? element('extLst')), children: items }
}
export function readCalculation(
  calcPr: Element | undefined,
  workbookPr: Element | undefined,
  zone: string,
  extensions?: Element,
): Calculation {
  const mode = attribute(calcPr, 'calcMode'),
    id = numberAt(calcPr, 'calcId')
  const region = savedRegion(extensions)
  return ownCalculation({
    ...(region === undefined ? {} : { currencyRegion: region }),
    ...(legacyGeneration(id) !== undefined ? { legacyCalcId: id } : {}),
    mode: mode === 'manual' || mode === 'autoNoTable' ? mode : 'auto',
    loops: flagAt(calcPr, 'iterate') ?? false,
    loopCount: numberAt(calcPr, 'iterateCount') ?? 100,
    loopChange: numberAt(calcPr, 'iterateDelta') ?? 0.001,
    precisionAsShown: flagAt(calcPr, 'fullPrecision') === false,
    date1904: flagAt(workbookPr, 'date1904') ?? false,
    zone,
    random: 1,
  })
}
export const doubtIn = (calcPr: Element | undefined): string | undefined =>
  attribute(calcPr, 'calcMode') === 'manual'
    ? 'This workbook calculates only when somebody asks, so its saved results may be old'
    : flagAt(calcPr, 'calcCompleted') === false
      ? 'This workbook was saved before it had finished calculating, so its saved results may be old'
      : undefined
export function writeCalculation(now: Calculation, old: Element | undefined, recalculate: boolean): Element {
  return withAttributes(old ?? element('calcPr', { calcId: 191029 }), {
    ...(now.legacyCalcId === undefined ? {} : { calcId: now.legacyCalcId }),
    calcMode: now.mode === 'auto' ? undefined : now.mode,
    iterate: now.loops ? true : undefined,
    iterateCount: now.loopCount === 100 ? undefined : now.loopCount,
    iterateDelta: now.loopChange === 0.001 ? undefined : now.loopChange,
    fullPrecision: now.precisionAsShown ? false : undefined,
    ...(recalculate ? { fullCalcOnLoad: true } : {}),
  })
}
export const usesDates1904 = (tree: Element): boolean => flagAt(child(tree, 'workbookPr'), 'date1904') ?? false

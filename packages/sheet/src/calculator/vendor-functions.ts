import type { Formula } from '../model/cell.ts'
import { functionNamed } from './function-list.ts'
import { anyAddIn, vendorFamilies, type VendorFunction } from './vendor-functions.data.ts'

const addIn = /^_(?:xll\.|xldudf_)/i,
  hint = /_xll\.|_xldudf_|\b(?:B[DQESC]|CIQ|SPG|SNL|FDS|TR\s*\(|R[DHTS]|DSGRID)/i
export function vendorOf(name: string): VendorFunction | undefined {
  const plain = name.replace(addIn, '').replaceAll('_', '.').toUpperCase(),
    exact = name.replace(addIn, '').toUpperCase(),
    family = vendorFamilies.find((f) => f.called.test(exact) || f.called.test(plain))
  if (family !== undefined && functionNamed(exact) === undefined) return family
  return addIn.test(name) ? { source: anyAddIn, takes: ['input'] } : undefined
}
function vendorsInText(text: string): readonly string[] {
  if (!hint.test(text)) return []
  const called = /(?<![\w.\\?\u0080-\uffff])([A-Z_][\w.]*)\s*\(/gi,
    worded = /"(?:[^"]|"")*"|'(?:[^']|'')*'/g
  return [...text.replaceAll(worded, '""').matchAll(called)].flatMap(([, name]) => {
    const vendor = name === undefined ? undefined : vendorOf(name)
    return vendor === undefined ? [] : [vendor.source]
  })
}
export function vendorsIn(formula: Pick<Formula, 'parts'>): readonly string[] {
  let found: Set<string> | undefined
  for (const part of formula.parts)
    if (typeof part === 'string') for (const source of vendorsInText(part)) (found ??= new Set()).add(source)
  return found === undefined ? [] : [...found].sort()
}
export const hasNamedVendor = (formula: Pick<Formula, 'parts'> | undefined): boolean =>
  formula !== undefined && vendorsIn(formula).some((source) => source !== anyAddIn)
export const savedBy = (sources: readonly string[]): string => sources.join(' and ')

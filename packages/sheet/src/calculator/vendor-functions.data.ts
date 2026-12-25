const security = ['security', 'field'] as const,
  overrides = 'option'
export interface VendorFunction {
  readonly source: string
  readonly takes: readonly string[]
}
interface Family extends VendorFunction {
  readonly called: RegExp
}
export const anyAddIn = 'an Excel add-in'
export const vendorFamilies: readonly Family[] = [
  { called: /^BDP$/, source: 'Bloomberg', takes: [...security, overrides] },
  { called: /^BDS$/, source: 'Bloomberg', takes: [...security, overrides] },
  { called: /^BDH$/, source: 'Bloomberg', takes: [...security, 'start date', 'end date', overrides] },
  { called: /^BQL$/, source: 'Bloomberg', takes: ['universe', 'data item', overrides] },
  { called: /^(BQL\.\w+|BEQS|BSRCH|BCURVE)$/, source: 'Bloomberg', takes: ['input'] },
  { called: /^CIQ$/, source: 'S&P Capital IQ', takes: ['identifier', 'data item', 'period or date', overrides] },
  { called: /^CIQRANGE\w*$/, source: 'S&P Capital IQ', takes: ['identifier', 'data item', 'from', 'to', overrides] },
  { called: /^CIQ\w+$/, source: 'S&P Capital IQ', takes: ['identifier', 'data item', overrides] },
  { called: /^(SPG|SNL)\w*$/, source: 'S&P Capital IQ', takes: ['identifier', 'data item', 'period', overrides] },
  { called: /^FDS[A-Z]?$/, source: 'FactSet', takes: ['identifier', 'data item', overrides] },
  { called: /^TR$/, source: 'LSEG', takes: ['instrument', 'field', 'parameters', 'output'] },
  { called: /^RDP\.\w+$/, source: 'LSEG', takes: ['instrument', 'field', 'parameters', 'output'] },
  { called: /^(RHISTORY|RTGET|RDATA|RSEARCH)$/, source: 'LSEG', takes: ['input'] },
  { called: /^DSGRID$/, source: 'LSEG Datastream', takes: ['series', 'data type', 'from', 'to', overrides] },
]

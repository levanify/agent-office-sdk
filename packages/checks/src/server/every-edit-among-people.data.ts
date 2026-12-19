import type { Kind } from './every-edit-among-people.ts'

export interface BesideOthers { readonly fitsBeside: ReadonlySet<string>; readonly fitsBesideTyping: ReadonlySet<string>; readonly fitsWhereItsPlaceWas: ReadonlySet<string>; readonly hasNothingToTypeIn: ReadonlySet<string>; readonly hasNoTarget: ReadonlySet<string> }
export const besideOthers: Readonly<Record<Kind, BesideOthers>> = {
  spreadsheet: { fitsBeside: new Set(), fitsBesideTyping: new Set(), fitsWhereItsPlaceWas: new Set(), hasNothingToTypeIn: new Set(), hasNoTarget: new Set() },
  deck: { fitsBeside: new Set(), fitsBesideTyping: new Set(), fitsWhereItsPlaceWas: new Set(), hasNothingToTypeIn: new Set(), hasNoTarget: new Set() },
  document: { fitsBeside: new Set(), fitsBesideTyping: new Set(), fitsWhereItsPlaceWas: new Set(), hasNothingToTypeIn: new Set(), hasNoTarget: new Set() },
}

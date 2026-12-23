import type { Scope } from './resource.ts'
import { savedOutlines } from './saved-outlines.ts'
import { savedRanges } from './saved-ranges.ts'
import { valuePages } from './value-pages.ts'
import type { Wire } from './wire.ts'

export const savedVersions = (wire: Wire, scope: Scope) => ({
  values: valuePages(wire, scope),
  outlines: savedOutlines(wire, scope),
  ranges: savedRanges(wire, scope),
})

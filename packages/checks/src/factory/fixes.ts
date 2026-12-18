import type { Entry } from '../../factory/mistakes/entry.ts'
import { entriesFolder } from '../../factory/gate/protected.data.ts'

export const averageCase = "import { expect, it } from 'vitest'\nimport { average } from './average.ts'\n\nit('N05 works out an average', () => {\n  expect(average([1, 2, 3])).toBe(2)\n})\nit('N05 leaves empty cells out of an average', () => {\n  expect(average([2, null, 4])).toBe(3)\n})\n"
export const averageFixed = "import { filled, type Cell } from './cells.ts'\n\nexport const average = (cells: readonly Cell[]): number => filled(cells).reduce((sum, cell) => sum + cell, 0) / filled(cells).length\n"
export const entry: Entry = {
  mistake: 'An average counted empty cells as if they held zero', kind: 'mixed-up-values', startedIn: 'packages/sheet/src/model/average.ts', couldHaveStopped: 'types', serious: null,
  case: { file: 'packages/sheet/src/model/average.test.ts', name: 'N05 leaves empty cells out of an average', failedWith: 'expected 2 to be 3' }, prevention: null,
}
export const entryFile = (more: Partial<Entry> = {}): Readonly<Record<string, string>> => ({ [`${entriesFolder}empty-cells-in-averages.json`]: JSON.stringify({ ...entry, ...more }, undefined, 2) })
export const goodFix: Readonly<Record<string, string>> = { 'packages/sheet/src/model/average.ts': averageFixed, 'packages/sheet/src/model/average.test.ts': averageCase, ...entryFile() }

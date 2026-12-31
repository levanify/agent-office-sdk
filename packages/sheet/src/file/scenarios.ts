import { Schema } from 'effect'
import { attribute, childrenOf, element, writeXml, type Element } from '@office/ooxml'
import { Scenario } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import { readEscaped, writeEscapedName } from './escaped-text.ts'
import { areaIn, refOf } from './places.ts'
import type { SheetSource } from './sheet-source.ts'
const readScenario = Schema.decodeUnknownSync(Scenario)

function cellsOf(sheet: SheetReader, scenario: Scenario): readonly Element[] {
  return scenario.inputs.flatMap(({ row, column, value }) => {
    const ref = refOf(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    return ref === undefined || typeof value !== 'number' ? [] : [element('inputCells', { r: ref, val: String(value) })]
  })
}

export function scenarioProblem(sheet: SheetReader): string | undefined {
  for (const item of sheet.parts.scenarios ?? []) {
    if (item.name.length > 32 || cellsOf(sheet, item).length !== item.inputs.length)
      return 'Use scenario names of at most 32 characters and numeric inputs that still exist, or export a numbers-only copy'
  }
  return undefined
}

function native(sheet: SheetReader, items: readonly Scenario[]): Element {
  return element(
    'scenarios',
    {},
    items.map((item) =>
      element('scenario', { name: writeEscapedName(item.name), count: item.inputs.length }, cellsOf(sheet, item)),
    ),
  )
}
export function writeScenarios({ sheet }: { readonly sheet: SheetReader }): readonly Element[] {
  const items = sheet.parts.scenarios
  return items === undefined || items.length === 0 ? [] : [native(sheet, items)]
}
export function readScenarios(source: SheetSource) {
  const all = source.all('scenarios'),
    [tree] = all
  if (tree === undefined) return {}
  const kept = { foreignScenarios: true }
  const items: Scenario[] = []
  for (const node of childrenOf(tree, 'scenario')) {
    const name = readEscaped(attribute(node, 'name') ?? '')
    const inputs = childrenOf(node, 'inputCells').flatMap((cell) => {
      const at = areaIn(attribute(cell, 'r')),
        value = Number(attribute(cell, 'val'))
      return at === undefined || !Number.isFinite(value) ? [] : [{ row: at.fromRow, column: at.fromColumn, value }]
    })
    if (
      name.trim() === '' ||
      name.length > 32 ||
      inputs.length === 0 ||
      inputs.length > 32 ||
      items.some((item) => item.name.toLowerCase() === name.toLowerCase())
    )
      return kept
    if (new Set(inputs.map(({ row, column }) => row + ',' + column)).size !== inputs.length) return kept
    items.push(readScenario({ name, inputs }))
  }
  if (all.length !== 1 || items.length === 0 || writeXml(native(source.sheet, items), false) !== writeXml(tree, false))
    return kept
  return { scenarios: items }
}

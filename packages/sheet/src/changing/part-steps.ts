import type { SheetId } from '../model/ids.ts'
import type { SheetParts } from '../model/sheet-parts.ts'
import {
  drawingKind,
  formatRuleKind,
  inputRuleKind,
  linkKind,
  mergeKind,
  noteKind,
  sparklineKind,
  scenarioKind,
  pivotKind,
  tableKind,
} from './list-kinds.ts'
import type { Step } from './step.ts'
import { swapsBack } from './swaps.ts'

export function partSteps(sheet: SheetId, before: SheetParts, after: SheetParts): readonly Step[] {
  const steps: Step[] = []
  if (before.merges !== after.merges)
    steps.push({ do: 'merges', sheet, items: swapsBack(before.merges, after.merges, mergeKind) })
  if (before.links !== after.links)
    steps.push({ do: 'links', sheet, items: swapsBack(before.links, after.links, linkKind) })
  if (before.inputRules !== after.inputRules)
    steps.push({ do: 'inputRules', sheet, items: swapsBack(before.inputRules, after.inputRules, inputRuleKind) })
  if (before.formatRules !== after.formatRules)
    steps.push({ do: 'formatRules', sheet, items: swapsBack(before.formatRules, after.formatRules, formatRuleKind) })
  if (before.scenarios !== after.scenarios)
    steps.push({
      do: 'scenarios',
      sheet,
      items: swapsBack(before.scenarios ?? [], after.scenarios ?? [], scenarioKind),
    })
  if (before.pivots !== after.pivots)
    steps.push({ do: 'pivots', sheet, items: swapsBack(before.pivots ?? [], after.pivots ?? [], pivotKind) })
  if (before.tables !== after.tables)
    steps.push({ do: 'tables', sheet, items: swapsBack(before.tables, after.tables, tableKind) })
  if (before.notes !== after.notes)
    steps.push({ do: 'notes', sheet, items: swapsBack(before.notes, after.notes, noteKind) })
  if (before.drawings !== after.drawings)
    steps.push({ do: 'drawings', sheet, items: swapsBack(before.drawings, after.drawings, drawingKind) })
  if (before.sparklines !== after.sparklines)
    steps.push({ do: 'sparklines', sheet, items: swapsBack(before.sparklines, after.sparklines, sparklineKind) })
  if (before.filter !== after.filter) steps.push({ do: 'filter', sheet, from: after.filter, to: before.filter })
  if (before.view !== after.view) steps.push({ do: 'view', sheet, from: after.view, to: before.view })
  if (before.page !== after.page) steps.push({ do: 'page', sheet, from: after.page, to: before.page })
  if (before.rangePolicies !== after.rangePolicies)
    steps.push({ do: 'rangePolicies', sheet, from: after.rangePolicies ?? [], to: before.rangePolicies ?? [] })
  if (before.protection !== after.protection)
    steps.push({ do: 'protection', sheet, from: after.protection, to: before.protection })
  if (before.standardWidth !== after.standardWidth || before.standardHeight !== after.standardHeight) {
    const { standardWidth, standardHeight } = after
    steps.push({
      do: 'standard',
      sheet,
      from: { standardWidth, standardHeight },
      to: { standardWidth: before.standardWidth, standardHeight: before.standardHeight },
    })
  }
  return steps
}

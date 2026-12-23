import type { DataPlan } from './data-plan.ts'
import { gaugeNames, gaugeParts, hasBands, type GaugePart } from './gauge-values.ts'

export const bridgeParts = [
  'base',
  'total',
  'up',
  'down',
  'upBelow',
  'downBelow',
  'joinA',
  'joinB',
  'joinC',
  'top',
] as const
export const fieldParts = ['base', 'lower', 'upper', 'tail'] as const
export type Role =
  | {
      readonly is:
        | 'row'
        | 'flag'
        | 'from'
        | 'level'
        | 'opening'
        | 'fits'
        | 'joined'
        | 'label'
        | 'low_label'
        | 'stacked_total'
        | 'arrow'
    }
  | { readonly is: 'text'; readonly level: number }
  | { readonly is: 'given'; readonly at: number }
  | { readonly is: 'bridge'; readonly part: (typeof bridgeParts)[number] }
  | { readonly is: 'field'; readonly part: (typeof fieldParts)[number] }
  | { readonly is: 'gauge'; readonly part: GaugePart }
  | { readonly is: 'average'; readonly at: number }
export interface Column {
  readonly role: Role
  readonly name: string
}

export const bridgeNames: Readonly<Record<(typeof bridgeParts)[number], string>> = {
  base: 'Base',
  total: 'Total',
  up: 'Increase',
  down: 'Decrease',
  upBelow: 'Increase below zero',
  downBelow: 'Decrease below zero',
  joinA: 'Connector 1',
  joinB: 'Connector 2',
  joinC: 'Connector 3',
  top: 'Change',
}
const fieldNames: Readonly<Record<(typeof fieldParts)[number], string>> = {
  base: 'Base',
  lower: 'Lower bar',
  upper: 'Upper bar',
  tail: 'Room for the label',
}
export const through = (plan: DataPlan): boolean => plan.about.kind !== 'averages'
export const solvesOpening = (plan: DataPlan): boolean =>
  plan.about.kind === 'bridge' && (plan.about.opening ?? plan.about.totals.includes(0))
function ownColumns(plan: DataPlan): readonly Column[] {
  switch (plan.about.kind) {
    case 'bridge':
      return [
        { role: { is: 'flag' }, name: 'Total?' },
        { role: { is: 'from' }, name: 'From' },
        { role: { is: 'level' }, name: 'To' },
        ...bridgeParts.map((part): Column => ({ role: { is: 'bridge', part }, name: bridgeNames[part] })),
        { role: { is: 'label' }, name: 'Text at the bar' },
        ...(solvesOpening(plan) ? [{ role: { is: 'opening' }, name: 'Back from total' } as const] : []),
      ]
    case 'football_field':
      return [
        { role: { is: 'fits' }, name: 'In order?' },
        ...fieldParts.map((part): Column => ({ role: { is: 'field', part }, name: fieldNames[part] })),
        { role: { is: 'low_label' }, name: 'Text at the low end' },
        { role: { is: 'label' }, name: 'Text at the high end' },
      ]
    case 'gauge':
      return [
        { role: { is: 'fits' }, name: 'In order?' },
        ...gaugeParts
          .filter((part) => part !== 'bands' || hasBands(plan.count))
          .map((part): Column => ({ role: { is: 'gauge', part }, name: gaugeNames[part] })),
        { role: { is: 'label' }, name: 'Text in the dial' },
        { role: { is: 'low_label' }, name: 'Text at the limits' },
      ]
    case 'stacked_totals':
      return [{ role: { is: 'stacked_total' }, name: 'Total' }]
    case 'growth':
      return [
        { role: { is: 'arrow' }, name: 'Growth arrow' },
        { role: { is: 'label' }, name: 'Text at the arrow' },
      ]
    case 'averages':
      return []
  }
}
export function columnsOf(plan: DataPlan): readonly Column[] {
  const given = through(plan) ? plan.given.map((g, at): Column => ({ role: { is: 'given', at }, name: g.name })) : []
  return [
    { role: { is: 'row' }, name: 'Row' },
    ...plan.labels.map((l, level): Column => ({ role: { is: 'text', level }, name: l.name })),
    ...(plan.labels.length > 1 ? [{ role: { is: 'joined' }, name: 'Label' } as const] : []),
    ...given,
    ...ownColumns(plan),
    ...plan.averages.map((a, at): Column => ({ role: { is: 'average', at }, name: a.name })),
  ]
}
export const sameRole = (a: Role, b: Role): boolean => JSON.stringify(a) === JSON.stringify(b)

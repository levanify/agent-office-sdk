type Sale = { readonly team: string; readonly period: string; readonly sales: number; readonly cost: number }
export type Scenario = 'group' | 'row' | 'amount' | 'plain'
export const sales: readonly Sale[] = [
  { team: 'East', period: 'Q1', sales: 8, cost: 4 },
  { team: 'East', period: 'Q2', sales: 24, cost: 3 },
  { team: 'West', period: 'Q1', sales: 8, cost: 2 },
  { team: 'West', period: 'Q1', sales: 8, cost: 6 },
  { team: 'West', period: 'Q2', sales: 16, cost: 12 },
]
export const values = [
  ['Team', 'Period', 'Sales', 'Cost'],
  ...sales.map(({ team, period, sales, cost }) => [team, period, sales, cost]),
]
export const at = 'Sheet1!F2'
export const expression = { name: 'Margin', scope: 'group', formula: '([Sales]-[Cost])/[Sales]' } as const
export const pivot = {
  edit: 'setPivot',
  at,
  source: 'Sheet1!A1:D6',
  rows: 'Team',
  columns: 'Period',
  values: 'Sales',
} as const
export function report(scenario: Scenario) {
  return ['East', 'West', 'Grand Total'].map((team) =>
    ['Q1', 'Q2', 'Grand Total'].map((period) => {
      const match = sales.filter(
        (sale) =>
          (team === 'Grand Total' || team === sale.team) && (period === 'Grand Total' || period === sale.period),
      )
      const amount = match.reduce((n, sale) => n + sale.sales, 0),
        cost = match.reduce((n, sale) => n + sale.cost, 0)
      if (scenario === 'plain') return amount
      if (scenario === 'amount') return amount - cost
      if (scenario === 'group') return (amount - cost) / amount
      return match.reduce((n, sale) => n + (sale.sales - sale.cost) / sale.sales, 0)
    }),
  )
}

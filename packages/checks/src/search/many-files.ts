import type { Place } from '../server/test-office.ts'

const first = ['Alder', 'Birch', 'Cobalt', 'Dorado', 'Ember', 'Falcon', 'Granite', 'Harbour', 'Indigo', 'Jasper', 'Kelvin', 'Laurel', 'Meridian', 'Nimbus', 'Onyx', 'Pallas', 'Quartz', 'Raven', 'Sterling', 'Topaz']
const second = ['Foods', 'Software', 'Health', 'Ports', 'Retail', 'Grid', 'Cement', 'Insurance', 'Logistics', 'Hotels', 'Energy', 'Water', 'Telecom', 'Steel', 'Pharma', 'Media', 'Motors', 'Paper', 'Mining', 'Bank']
const kinds = [['spreadsheet', 'model'], ['deck', 'investment committee deck'], ['document', 'due diligence report']]
const lines = [
  'Revenue', 'Cost of goods sold', 'Gross profit', 'Operating expenses', 'EBITDA', 'EBITDA margin', 'Depreciation and amortisation', 'Interest expense', 'Net income', 'Free cash flow', 'Capital expenditure', 'Maintenance capex', 'Weighted average cost of capital', 'Terminal growth rate',
  'Enterprise value', 'Net debt', 'Equity value', 'Internal rate of return', 'Multiple of invested capital', 'Return on equity', 'Net leverage covenant', 'Interest coverage ratio', 'Customer churn', 'Number of stores', 'Inventory days', 'Credit rating', 'Average selling price', 'Exchange rate',
  'The largest customers account for a large share of sales', 'A dispute with a supplier is still open', 'The chief financial officer joined last year', 'The regulator decides about prices next year', 'Most leases end within five years', 'Prices rose by 4% without a loss of customers',
  'Closing is expected in the third quarter', 'Two larger competitors sell at a lower price', 'The company needs a new factory by 2028', 'Insurance covers losses from fire and floods', 'Sale to a strategic buyer or a public listing', 'Staff leave more often than at other companies',
]
const inserts = `
  with words as (select $1::text[] as first, $2::text[] as second, $3::text[] as types, $4::text[] as ends),
  made as (insert into artifact (organisation_id, workspace_id, id, type, title, revision, searched_to)
    select $5, $6, 'a_many' || n, types[1 + n % 3], first[1 + (n / 3) % 20] || ' ' || second[1 + (n / 60) % 20] || ' ' || ends[1 + n % 3] || ' ' || (n / 1200 + 1), 1, 1 from generate_series(0, $7::int - 1) n, words returning id)
  select count(*)::int as n from made`
const entries = `insert into search_entry (organisation_id, artifact_id, place, shown_at, title, text, role, print)
  select $1, 'a_many' || n, 'p' || l, 'Sheet1!A' || l, case when l % 4 = 0 then 'Summary' else 'Income statement' end, t.line || case when l % 3 = 0 then ' | ' || (2020 + (n + l) % 10) else '' end, 1, 'x' from generate_series(0, $3::int - 1) n, generate_series(1, 12) l,
    lateral (select ($2::text[])[1 + (n * 7 + l * 11 + n / 40) % cardinality($2::text[])] as line) t`

export async function addManyFiles({ database }: Place, at: { readonly organisation: string; readonly workspace: string; readonly count: number }): Promise<void> {
  await database.ask(inserts, [first, second, kinds.map(([type]) => type), kinds.map(([, end]) => end), at.organisation, at.workspace, at.count])
  await database.ask(entries, [at.organisation, lines, at.count])
  await database.ask('analyze')
}

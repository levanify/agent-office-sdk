import { halden } from './example-files.mjs'

const of = (name, revenue, growth, gross, costs, depreciation, tax, discount, after, debt, risk) => ({ name, revenue, growth, gross, costs, depreciation, tax, discount, after, debt, risk })
export const companies = [
  halden,
  of('Kestrel Cold Storage', 188.2, 0.112, 0.46, 0.21, 0.092, 0.19, 0.092, 0.025, 240, 'Two customers rent half of the space, and both contracts end in the same year.'),
  of('Tidewater Ports', 733, 0.031, 0.58, 0.19, 0.121, 0.24, 0.071, 0.015, 1_904.5, 'The right to run the harbour ends in 2051, and nobody has promised to renew it.'),
  of('Orchid Retail', 1_290.4, -0.018, 0.344, 0.291, 0.026, 0.25, 0.104, 0, 61.2, 'Fewer people come to the shops each year, and the lease of the largest one ends soon.'),
  of('Lumen Grid', 2_410, 0.044, 0.71, 0.18, 0.205, 0.21, 0.058, 0.02, 7_350, 'The regulator may lower the return that it allows.'),
  of('Marrow Health', 96.8, 0.173, 0.39, 0.277, 0.034, 0.17, 0.118, 0.03, 18.4, 'Insurers set the price of most treatments.'),
  of('Cobalt Lane Software', 54.1, 0.286, 0.79, 0.64, 0.028, 0.2, 0.125, 0.035, 0, 'A rival from abroad sells a similar product for less.'),
  of('Foss & Daughters', 23.75, 0.052, 0.415, 0.302, 0.018, 0.22, 0.11, 0.02, 4.9, 'The founder still brings in a third of the sales.'),
  of('Société Pâtisserie Élan', 310.6, 0.074, 0.502, 0.366, 0.039, 0.258, 0.088, 0.018, 77, 'Butter and sugar cost more each quarter, and prices in the shops follow late.'),
  of('Quarry Road Timber', 142.9, -0.006, 0.27, 0.148, 0.061, 0.23, 0.097, 0.01, 88.3, 'A wet spring can close the two largest forests for months.'),
]

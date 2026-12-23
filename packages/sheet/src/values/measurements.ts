import { power } from '@office/core'
import type { ErrorValue } from '../model/cell.ts'
import { failures } from './value.ts'

interface Unit {
  readonly group: string
  readonly scale: number
  readonly metric?: boolean
  readonly offset?: number
  readonly absolute?: boolean
}
const inch = 0.0254,
  foot = 0.3048,
  mile = 1609.344,
  pound = 453.59237,
  force = pound * 0.00980665
const gallon = 0.003785411784,
  imperial = 0.00454609,
  horsepower = 550 * foot * force
const units: ReadonlyMap<string, Unit> = new Map<string, Unit>([
  ['g', { group: 'mass', scale: 1, metric: true }],
  ['lbm', { group: 'mass', scale: pound }],
  ['ozm', { group: 'mass', scale: pound / 16 }],
  ['grain', { group: 'mass', scale: pound / 7000 }],
  ['stone', { group: 'mass', scale: pound * 14 }],
  ['ton', { group: 'mass', scale: pound * 2000 }],
  ['uk_ton', { group: 'mass', scale: pound * 2240 }],
  ['cwt', { group: 'mass', scale: pound * 100 }],
  ['uk_cwt', { group: 'mass', scale: pound * 112 }],
  ['sg', { group: 'mass', scale: (force * 1000) / foot }],
  ['u', { group: 'mass', scale: 1.6605390666e-24, metric: true }],
  ['m', { group: 'length', scale: 1, metric: true }],
  ['ang', { group: 'length', scale: 1e-10, metric: true }],
  ['in', { group: 'length', scale: inch }],
  ['ft', { group: 'length', scale: foot }],
  ['mi', { group: 'length', scale: mile }],
  ['yd', { group: 'length', scale: foot * 3 }],
  ['Nmi', { group: 'length', scale: 1852 }],
  ['ell', { group: 'length', scale: inch * 45 }],
  ['Picapt', { group: 'length', scale: inch / 72 }],
  ['pica', { group: 'length', scale: inch / 6 }],
  ['survey_mi', { group: 'length', scale: (5280 * 1200) / 3937 }],
  ['ly', { group: 'length', scale: 9460730472580800, metric: true }],
  ['pc', { group: 'length', scale: 3.085677581491367e16, metric: true }],
  ['s', { group: 'time', scale: 1, metric: true }],
  ['min', { group: 'time', scale: 60 }],
  ['hr', { group: 'time', scale: 3600 }],
  ['day', { group: 'time', scale: 86400 }],
  ['yr', { group: 'time', scale: 31557600 }],
  ['m/s', { group: 'speed', scale: 1, metric: true }],
  ['m/h', { group: 'speed', scale: 1 / 3600, metric: true }],
  ['mph', { group: 'speed', scale: mile / 3600 }],
  ['kn', { group: 'speed', scale: 1852 / 3600 }],
  ['admkn', { group: 'speed', scale: (6080 * foot) / 3600 }],
  ['C', { group: 'temperature', scale: 1 }],
  ['K', { group: 'temperature', scale: 1, offset: 273.15, metric: true, absolute: true }],
  ['F', { group: 'temperature', scale: 5 / 9, offset: 32 }],
  ['Rank', { group: 'temperature', scale: 5 / 9, offset: 491.67, absolute: true }],
  ['Reau', { group: 'temperature', scale: 1.25 }],
  ['L', { group: 'volume', scale: 0.001, metric: true }],
  ['gal', { group: 'volume', scale: gallon }],
  ['uk_gal', { group: 'volume', scale: imperial }],
  ['qt', { group: 'volume', scale: gallon / 4 }],
  ['uk_qt', { group: 'volume', scale: imperial / 4 }],
  ['pt', { group: 'volume', scale: gallon / 8 }],
  ['uk_pt', { group: 'volume', scale: imperial / 8 }],
  ['cup', { group: 'volume', scale: gallon / 16 }],
  ['oz', { group: 'volume', scale: gallon / 128 }],
  ['tbs', { group: 'volume', scale: gallon / 256 }],
  ['tsp', { group: 'volume', scale: gallon / 768 }],
  ['tspm', { group: 'volume', scale: 5e-6 }],
  ['barrel', { group: 'volume', scale: 42 * gallon }],
  ['bushel', { group: 'volume', scale: 2150.42 * power(inch, 3) }],
  ['GRT', { group: 'volume', scale: 100 * power(foot, 3) }],
  ['MTON', { group: 'volume', scale: 40 * power(foot, 3) }],
  ['ar', { group: 'area', scale: 100, metric: true }],
  ['ha', { group: 'area', scale: 10000 }],
  ['Morgen', { group: 'area', scale: 2500 }],
  ['uk_acre', { group: 'area', scale: 43560 * power(foot, 2) }],
  ['us_acre', { group: 'area', scale: 43560 * power(1200 / 3937, 2) }],
  ['Pa', { group: 'pressure', scale: 1, metric: true }],
  ['atm', { group: 'pressure', scale: 101325 }],
  ['Torr', { group: 'pressure', scale: 101325 / 760 }],
  ['mmHg', { group: 'pressure', scale: 133.322387415 }],
  ['psi', { group: 'pressure', scale: force / power(inch, 2) }],
  ['J', { group: 'energy', scale: 1, metric: true }],
  ['e', { group: 'energy', scale: 1e-7, metric: true }],
  ['c', { group: 'energy', scale: 4.184, metric: true }],
  ['cal', { group: 'energy', scale: 4.1868, metric: true }],
  ['eV', { group: 'energy', scale: 1.602176634e-19, metric: true }],
  ['Wh', { group: 'energy', scale: 3600, metric: true }],
  ['HPh', { group: 'energy', scale: horsepower * 3600 }],
  ['flb', { group: 'energy', scale: foot * force }],
  ['BTU', { group: 'energy', scale: 1055.05585262 }],
  ['W', { group: 'power', scale: 1, metric: true }],
  ['HP', { group: 'power', scale: horsepower }],
  ['PS', { group: 'power', scale: 735.49875 }],
  ['N', { group: 'force', scale: 1, metric: true }],
  ['dyn', { group: 'force', scale: 1e-5, metric: true }],
  ['lbf', { group: 'force', scale: force }],
  ['T', { group: 'magnetic', scale: 1, metric: true }],
  ['ga', { group: 'magnetic', scale: 1e-4, metric: true }],
  ['bit', { group: 'data', scale: 1, metric: true }],
  ['byte', { group: 'data', scale: 8, metric: true }],
])
const aliases: ReadonlyMap<string, string> = new Map([
  ['LTON', 'uk_ton'],
  ['brton', 'uk_ton'],
  ['shweight', 'cwt'],
  ['lcwt', 'uk_cwt'],
  ['hweight', 'uk_cwt'],
  ['parsec', 'pc'],
  ['Pica', 'Picapt'],
  ['d', 'day'],
  ['mn', 'min'],
  ['sec', 's'],
  ['p', 'Pa'],
  ['at', 'atm'],
  ['dy', 'dyn'],
  ['ev', 'eV'],
  ['hh', 'HPh'],
  ['wh', 'Wh'],
  ['btu', 'BTU'],
  ['h', 'HP'],
  ['w', 'W'],
  ['cel', 'C'],
  ['fah', 'F'],
  ['kel', 'K'],
  ['us_pt', 'pt'],
  ['l', 'L'],
  ['lt', 'L'],
  ['regton', 'GRT'],
  ['m/hr', 'm/h'],
  ['m/sec', 'm/s'],
])
const factors: ReadonlyMap<string, number> = new Map([
  ['da', 10],
  ['e', 10],
  ['Y', 1e24],
  ['Z', 1e21],
  ['E', 1e18],
  ['P', 1e15],
  ['T', 1e12],
  ['G', 1e9],
  ['M', 1e6],
  ['k', 1e3],
  ['h', 1e2],
  ['d', 1e-1],
  ['c', 1e-2],
  ['m', 1e-3],
  ['u', 1e-6],
  ['n', 1e-9],
  ['p', 1e-12],
  ['f', 1e-15],
  ['a', 1e-18],
  ['z', 1e-21],
  ['y', 1e-24],
  ['ki', power(2, 10)],
  ['Mi', power(2, 20)],
  ['Gi', power(2, 30)],
  ['Ti', power(2, 40)],
  ['Pi', power(2, 50)],
  ['Ei', power(2, 60)],
  ['Zi', power(2, 70)],
  ['Yi', power(2, 80)],
])
const named = (name: string): Unit | undefined => units.get(aliases.get(name) ?? name)
function measure(name: string): Unit | undefined {
  const base = name.replace(/\^?[23]$/, ''),
    degree = base === name ? 1 : Number(name.at(-1))
  let unit = named(base)
  if (unit === undefined) {
    for (const length of [2, 1]) {
      const prefix = base.slice(0, length),
        factor = factors.get(prefix),
        candidate = named(base.slice(length))
      if (factor === undefined || candidate?.metric !== true || (prefix.endsWith('i') && candidate.group !== 'data'))
        continue
      unit = { ...candidate, scale: candidate.scale * factor, offset: (candidate.offset ?? 0) / factor }
      break
    }
  }
  if (degree === 1) return unit
  return unit?.group === 'length'
    ? { group: degree === 2 ? 'area' : 'volume', scale: power(unit.scale, degree) }
    : undefined
}
export function converted(value: number, from: string, to: string): number | ErrorValue {
  const source = measure(from),
    target = measure(to)
  if (source === undefined || target === undefined || source.group !== target.group) return failures.missing
  if (from === to || source === target) return value
  const ratio = source.scale / target.scale
  const result =
    source.absolute && target.absolute ? value * ratio : (value - (source.offset ?? 0)) * ratio + (target.offset ?? 0)
  return Number.isFinite(result) ? result : failures.number
}

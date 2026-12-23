import { liftShare, growthFormat, middleOf } from './growth-arrow.ts'
import type { Value } from './chart-spec.ts'
import { columnsOf, sameRole, solvesOpening, through, type Role } from './data-columns.ts'
import type { DataPlan, Given, SourceRun } from './data-plan.ts'
import { letters } from './table-layout.ts'

export interface DataCell {
  readonly value?: Value
  readonly formula?: string
  readonly format?: string | undefined
  readonly heading?: true
}
export interface DataBlock {
  readonly rows: readonly (readonly DataCell[])[]
  readonly first: number
}
export const marker = 'Chart data'
export const about = 'A chart reads these cells. They are worked out from your sheets, so that the chart follows them'
const longestText = 250
export const typedText = (value: Value): string | undefined =>
  typeof value === 'number'
    ? `N(${value})`
    : (value ?? '').length > longestText
      ? undefined
      : `T("${(value ?? '').replaceAll('"', '""')}")`
export function typedIn(formula: string): Value {
  const [, words, number] = /T\("((?:[^"]|"")*)"\)|\bN\((-?[\d.eE+-]+)\)/.exec(formula) ?? []
  return number !== undefined
    ? Number(number)
    : words === undefined || words === ''
      ? null
      : words.replaceAll('""', '"')
}
export const rowsMissing = 'This chart leaves out rows that were added to its data',
  notInOrder = 'Low, middle and high are not in order: '
export const kindNames = {
  bridge: 'Bridge',
  football_field: 'Football field',
  stacked_totals: 'Stacked columns with totals',
  growth: 'Line with growth',
  averages: 'Average lines',
} as const
export const titles = {
  left: 'Rows left out',
  labels: 'Labels',
  numbers: 'Numbers',
  stacked: 'Stacked numbers',
  from: 'Arrow from row',
  to: 'Arrow to row',
  periods: 'Periods',
  start: 'Start',
  end: 'End',
  rate: 'Growth a year',
  lift: 'Arrow stands above by',
  average: 'Average',
} as const
const longestCode = 200
const withCode = (cell: string, code: string | undefined): string =>
  code === undefined || code === 'General' || code.length > longestCode
    ? cell
    : `TEXT(${cell},"${code.replaceAll('"', '""')}")`
export const codesIn = (formula: string): ReadonlyMap<string, string> =>
  new Map(
    [...formula.matchAll(/TEXT\(([^,()]+),"((?:[^"]|"")*)"\)/g)].map(([, cell, code]) => [
      (cell ?? '').replaceAll('$', ''),
      (code ?? '').replaceAll('""', '"'),
    ]),
  )

const without = (name: 'COUNT' | 'SUM', { all, hidden }: SourceRun): string =>
  hidden === 'many'
    ? `SUBTOTAL(${name === 'COUNT' ? 102 : 109},${all})`
    : `${name}(${all})${hidden.map((group) => `-${name}(${group})`).join('')}`

class Block {
  readonly #plan: DataPlan
  readonly #columns: ReturnType<typeof columnsOf>
  readonly #top: number
  readonly #head: number
  readonly #sources: number
  constructor(plan: DataPlan, top: number) {
    this.#plan = plan
    this.#columns = columnsOf(plan)
    this.#top = top
    this.#sources = top + 2 + (through(plan) ? 1 : 0)
    this.#head =
      this.#sources +
      plan.labels.length +
      plan.given.length +
      (plan.about.kind === 'growth' ? 7 : 0) +
      plan.averages.length
  }
  get first(): number {
    return this.#head + 1
  }
  get last(): number {
    return this.#head + this.#plan.count
  }
  get left(): string {
    return `$B$${this.#top + 2}`
  }
  #letter(role: Role): string {
    return letters(this.#columns.findIndex((c) => sameRole(c.role, role)) + 1)
  }
  #cell(role: Role, i: number): string {
    return `${this.#letter(role)}${this.first + i}`
  }
  #run(role: Role): string {
    const c = this.#letter(role)
    return `$${c}$${this.first}:$${c}$${this.last}`
  }
  #growth(line: 0 | 1 | 2 | 3 | 4 | 5 | 6): string {
    return `$B$${this.#sources + this.#plan.labels.length + this.#plan.given.length + line}`
  }
  rows(): readonly (readonly DataCell[])[] {
    const { about: kind, name, count, labels, given, averages } = this.#plan,
      says = (text: string): DataCell => ({ value: text })
    const heads = this.#columns.map((c): DataCell => ({ value: c.name, heading: true })),
      slots = given.filter((g) => g.run !== undefined).length
    const checks = given.flatMap((g, i) => (g.run !== undefined ? [`$B$${this.#sources + labels.length + i}<>0`] : []))
    return [
      [{ value: marker, heading: true }, says(kindNames[kind.kind]), says(name)],
      [says(about)],
      ...(through(this.#plan)
        ? [[says(titles.left), { formula: slots === 0 ? '0' : `IF(OR(${checks.join(',')}),1,0)` }]]
        : []),
      ...labels.map((l) => [
        says(titles.labels),
        l.run === undefined ? {} : { formula: `COUNTA(${l.run.all})` },
        says(l.name),
      ]),
      ...given.map((g, i) => [
        says(kind.kind === 'stacked_totals' && kind.stacked.includes(i) ? titles.stacked : titles.numbers),
        g.run === undefined
          ? {}
          : {
              formula: `${without('COUNT', g.run)}${through(this.#plan) ? `-COUNT(${this.#run({ is: 'given', at: i })})` : ''}`,
            },
        says(g.name),
      ]),
      ...(kind.kind === 'growth' ? this.#growthRows(kind) : []),
      ...averages.map((a) => [
        says(titles.average),
        {
          formula: `IFERROR(${this.#average(a.of)},NA())`,
          format: a.of === 'total' ? given[0]?.formats[0] : given[a.of]?.formats[0],
        },
        says(a.name),
        { value: a.of === 'total' ? 'total' : a.of + 1 },
      ]),
      heads,
      ...Array.from({ length: count }, (_, i) => this.#columns.map((c) => this.#at(c.role, i))),
      [],
    ]
  }
  #growthRows(g: Extract<DataPlan['about'], { readonly kind: 'growth' }>): readonly (readonly DataCell[])[] {
    const slots = this.#run({ is: 'given', at: g.series }),
      format = this.#plan.given[g.series]?.formats[0],
      all = `$${this.#letter({ is: 'given', at: 0 })}$${this.first}:$${this.#letter({ is: 'given', at: this.#plan.given.length - 1 })}$${this.last}`
    const [from, to, periods, start, end] = [
      this.#growth(0),
      this.#growth(1),
      this.#growth(2),
      this.#growth(3),
      this.#growth(4),
    ]
    return [
      [{ value: titles.from }, { value: g.from + 1 }, { value: g.series + 1 }],
      [{ value: titles.to }, { value: g.to + 1 }],
      [{ value: titles.periods }, g.periods === undefined ? { formula: `ABS(${to}-${from})` } : { value: g.periods }],
      [{ value: titles.start }, { formula: `INDEX(${slots},${from})`, format }],
      [{ value: titles.end }, { formula: `INDEX(${slots},${to})`, format }],
      [
        { value: titles.rate },
        {
          formula: `IF(AND(${this.left}=0,${start}>0,${end}>0),POWER(${end}/${start},1/${periods})-1,NA())`,
          format: growthFormat,
        },
      ],
      [
        { value: titles.lift },
        { formula: `${liftShare}*(MAX(0,AGGREGATE(4,6,${all}))-MIN(0,AGGREGATE(5,6,${all})))`, format },
      ],
    ]
  }
  #average(of: number | 'total'): string {
    const { given, about: kind } = this.#plan,
      stacked = kind.kind === 'stacked_totals' ? kind.stacked : []
    const sum = (i: number): string => {
      const run = given[i]?.run
      return run === undefined ? `SUM(${this.#run({ is: 'given', at: i })})` : without('SUM', run)
    }
    if (of === 'total') return `(${stacked.map(sum).join('+')})/COUNT(${this.#run({ is: 'stacked_total' })})`
    const run = given[of]?.run
    return run === undefined
      ? `AVERAGE(${this.#run({ is: 'given', at: of })})`
      : run.hidden.length === 0
        ? `AVERAGE(${run.all})`
        : `(${without('SUM', run)})/(${without('COUNT', run)})`
  }
  #slot(g: Given, i: number, blank: '""' | 'NA()'): DataCell {
    const ref = g.run?.cells[i],
      format = g.formats[i]
    if (ref === undefined) return g.run === undefined ? { value: g.values[i] ?? null, format } : {}
    return {
      formula: `IF(ISNUMBER(${ref}),${ref},IF(ISREF(${ref}),IF(ISERROR(${ref}),${ref},${blank}),${blank}))`,
      format,
    }
  }
  #said(level: number, i: number): DataCell {
    const g = this.#plan.labels[level],
      ref = g?.run?.cells[i],
      format = g?.formats[i],
      last = level === this.#plan.labels.length - 1 && this.#plan.labels.length === 1
    if (g === undefined) return {}
    const typed =
      g.run === undefined && last && (i === 0 || this.#plan.about.kind === 'football_field')
        ? typedText(g.values[i] ?? null)
        : undefined
    return typed !== undefined
      ? { formula: this.#warned(last, i, typed), format }
      : ref === undefined
        ? { value: g.values[i] ?? null, format }
        : { formula: this.#warned(last, i, `IF(ISREF(${ref}),IF(${ref}="","",${ref}),"")`), format }
  }
  #warned(shown: boolean, i: number, text: string): string {
    if (!shown) return text
    const checked =
      this.#plan.about.kind === 'football_field'
        ? `IF(${this.#cell({ is: 'fits' }, i)}=0,"${notInOrder}"&${text},${text})`
        : text
    return i === 0 ? `IF(${this.left}<>0,"${rowsMissing}",${checked})` : checked
  }
  #at(role: Role, i: number): DataCell {
    const { given, labels, about: kind } = this.#plan,
      [steps] = given
    switch (role.is) {
      case 'row':
        return { value: i + 1 }
      case 'text':
        return this.#said(role.level, i)
      case 'joined':
        return {
          formula: this.#warned(
            true,
            i,
            `TRIM(${labels.map((l, level) => withCode(this.#cell({ is: 'text', level }, i), l.formats[i])).join('&" "&')})`,
          ),
        }
      case 'given': {
        const g = given[role.at]
        return g === undefined
          ? {}
          : this.#slot(g, i, kind.kind === 'bridge' || kind.kind === 'football_field' ? '""' : 'NA()')
      }
      case 'flag':
        return { value: kind.kind === 'bridge' && kind.totals.includes(i) ? 'total' : null }
      case 'from':
        return i === 0
          ? { value: 0, format: steps?.formats[i] }
          : {
              formula: `IF(${this.#cell({ is: 'flag' }, i)}="total",0,${this.#cell({ is: 'level' }, i - 1)})`,
              format: steps?.formats[i],
            }
      case 'opening': {
        const step = this.#cell({ is: 'given', at: 0 }, i),
          flag = this.#cell({ is: 'flag' }, i),
          next = this.#cell({ is: 'opening' }, i + 1)
        const prior = i + 1 < this.#plan.count ? 'IF(ISNUMBER(' + next + '),' + next + '-N(' + step + '),"")' : '""'
        return {
          formula: 'IF(AND(' + flag + '="total",ISNUMBER(' + step + ')),' + step + ',' + prior + ')',
          format: steps?.formats[i],
        }
      }
      case 'level': {
        const opening = this.#cell({ is: 'opening' }, 0),
          flag = this.#cell({ is: 'flag' }, 0)
        const step = this.#cell({ is: 'given', at: 0 }, i),
          next =
            i === 0
              ? solvesOpening(this.#plan)
                ? 'IF(' + flag + '="total",IF(ISNUMBER(' + opening + '),' + opening + ',NA()),N(' + step + '))'
                : 'N(' + step + ')'
              : `IF(AND(${this.#cell({ is: 'flag' }, i)}="total",${step}<>""),${step},${this.#cell({ is: 'level' }, i - 1)}+N(${step}))`
        return { formula: `IF(OR(${this.left}<>0,ISERROR(${step})),NA(),${next})`, format: steps?.formats[i] }
      }
      case 'bridge':
        return this.#bridge(role.part, i)
      case 'fits': {
        const low = this.#cell({ is: 'given', at: 0 }, i),
          high = this.#cell({ is: 'given', at: given.length - 1 }, i),
          middle = this.#cell({ is: 'given', at: 1 }, i),
          three = kind.kind === 'football_field' && kind.middle
        return {
          formula: `IF(COUNT(${low},${high})<2,"",IF(AND(${low}>=0,${low}<=${high}${three ? `,OR(NOT(ISNUMBER(${middle})),AND(${middle}>=${low},${middle}<=${high}))` : ''}),1,0))`,
        }
      }
      case 'field':
        return this.#field(role.part, i)
      case 'low_label':
        return {
          formula: `IF(${this.#fits(i)},${this.#cell({ is: 'given', at: 0 }, i)},"")`,
          format: steps?.formats[i],
        }
      case 'label':
        return this.#label(i)
      case 'stacked_total':
        return this.#total(i)
      case 'arrow': {
        if (kind.kind !== 'growth') return {}
        const inside = i >= Math.min(kind.from, kind.to) && i <= Math.max(kind.from, kind.to),
          format = given[kind.series]?.formats[i],
          [from, to, start, end, rate, lift] = [
            this.#growth(0),
            this.#growth(1),
            this.#growth(3),
            this.#growth(4),
            this.#growth(5),
            this.#growth(6),
          ]
        return {
          format,
          formula: inside
            ? `IF(ISNUMBER(${rate}),${start}+(${this.#cell({ is: 'row' }, i)}-${from})/(${to}-${from})*(${end}-${start})+${lift},NA())`
            : 'NA()',
        }
      }
      case 'average':
        return {
          formula: `$B$${this.#head - this.#plan.averages.length + role.at}`,
          format: this.#averageFormat(role.at),
        }
    }
  }
  #averageFormat(at: number): string | undefined {
    const of = this.#plan.averages[at]?.of
    return this.#plan.given[typeof of === 'number' ? of : 0]?.formats[0]
  }
  #total(i: number): DataCell {
    const { given, about: kind } = this.#plan,
      stacked = kind.kind === 'stacked_totals' ? kind.stacked : [],
      refs = stacked.flatMap((at) => {
        const g = given[at]
        return g?.run === undefined ? [this.#cell({ is: 'given', at }, i)] : (g.run.cells[i] ?? [])
      })
    return {
      formula:
        refs.length === 0
          ? 'NA()'
          : `IF(AND(${this.left}=0,COUNT(${refs.join(',')})>0,NOT(ISERROR(SUM(${refs.join(',')})))),SUM(${refs.join(',')}),NA())`,
      format: given[stacked[0] ?? 0]?.formats[i],
    }
  }
  #label(i: number): DataCell {
    const { given, about: kind } = this.#plan,
      step = this.#cell({ is: 'given', at: 0 }, i)
    switch (kind.kind) {
      case 'bridge':
        return {
          formula: `IF(ISNUMBER(${this.#cell({ is: 'bridge', part: 'top' }, i)}),IF(${this.#cell({ is: 'flag' }, i)}="total",${this.#cell({ is: 'level' }, i)},${step}),"")`,
          format: given[0]?.formats[i],
        }
      case 'football_field':
        return {
          formula: `IF(${this.#fits(i)},${this.#cell({ is: 'given', at: given.length - 1 }, i)},"")`,
          format: given.at(-1)?.formats[i],
        }
      case 'growth':
        return i === middleOf(kind.from, kind.to) ? { formula: this.#growth(5), format: growthFormat } : {}
      case 'stacked_totals':
      case 'averages':
        return {}
    }
  }
  #fits(i: number): string {
    return `AND(${this.left}=0,${this.#cell({ is: 'fits' }, i)}=1)`
  }
  #bridge(part: Extract<Role, { readonly is: 'bridge' }>['part'], i: number): DataCell {
    const step = this.#cell({ is: 'given', at: 0 }, i),
      flag = `${this.#cell({ is: 'flag' }, i)}="total"`,
      from = this.#cell({ is: 'from' }, i),
      to = this.#cell({ is: 'level' }, i),
      format = this.#plan.given[0]?.formats[i],
      join = (k: 0 | 1 | 2): string =>
        i % 3 === k && i + 1 < this.#plan.count
          ? to
          : i > 0 && (i - 1) % 3 === k
            ? this.#cell({ is: 'level' }, i - 1)
            : 'NA()'
    const formulas: Readonly<Record<typeof part, () => string>> = {
      base: () => `IF(OR(${flag},NOT(ISNUMBER(${step}))),0,MAX(0,MIN(${from},${to}))+MIN(0,MAX(${from},${to})))`,
      total: () => `IF(${flag},${to},0)`,
      up: () => `IF(OR(${flag},NOT(ISNUMBER(${step})),${to}<${from}),0,MAX(0,${to})-MAX(0,${from}))`,
      down: () => `IF(OR(${flag},NOT(ISNUMBER(${step})),${to}>=${from}),0,MAX(0,${from})-MAX(0,${to}))`,
      upBelow: () => `IF(OR(${flag},NOT(ISNUMBER(${step})),${to}<${from}),0,MIN(0,${from})-MIN(0,${to}))`,
      downBelow: () => `IF(OR(${flag},NOT(ISNUMBER(${step})),${to}>=${from}),0,MIN(0,${to})-MIN(0,${from}))`,
      joinA: () => join(0),
      joinB: () => join(1),
      joinC: () => join(2),
      top: () => `MAX(${from},${to})`,
    }
    return { formula: formulas[part](), format }
  }
  #field(part: Extract<Role, { readonly is: 'field' }>['part'], i: number): DataCell {
    const { given, about: kind } = this.#plan,
      low = this.#cell({ is: 'given', at: 0 }, i),
      high = this.#cell({ is: 'given', at: given.length - 1 }, i),
      middle = kind.kind === 'football_field' && kind.middle ? this.#cell({ is: 'given', at: 1 }, i) : undefined,
      format = given.at(-1)?.formats[i],
      when = this.#fits(i)
    switch (part) {
      case 'base':
        return { formula: `IF(${when},${low},0)`, format }
      case 'lower':
        return {
          formula: `IF(${when},${middle === undefined ? high : `IF(ISNUMBER(${middle}),${middle},${high})`}-${low},0)`,
          format,
        }
      case 'upper':
        return {
          formula: middle === undefined ? '0' : `IF(AND(${when},ISNUMBER(${middle})),${high}-${middle},0)`,
          format,
        }
      case 'tail':
        return { formula: `IF(${when},0.15*MAX(0,${this.#run({ is: 'given', at: given.length - 1 })}),0)`, format }
    }
  }
}
export function blockOf(plan: DataPlan, top: number): DataBlock {
  const block = new Block(plan, top)
  return { rows: block.rows(), first: block.first }
}

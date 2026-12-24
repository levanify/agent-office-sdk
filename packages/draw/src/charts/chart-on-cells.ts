import { each, isRefusal } from '@office/core'
import { element, writeXml, type Element } from '@office/ooxml'
import { value } from './assembled.ts'
import { uris } from './chart-rules.data.ts'
import { linesOf, makeChart, rowsOf, type Chart } from './chart.ts'
import type { ChartSpec, Data, Finance, Line, Plot, PointLabel, RowLabels, Straight } from './chart-spec.ts'
import { columnsOf, sameRole, through, type Role } from './data-columns.ts'
import type { DataPlan, Given, Planned } from './data-plan.ts'
import { noMarker } from './defaults.ts'
import { givenLines } from './derived.ts'
import { hasBands, type GaugePart } from './gauge-values.ts'
import { putExtension } from './extensions.ts'

export type ColumnAt = (first: number, last: number) => string
const gapsShown: readonly [string, string] = ['c16r3', 'http://schemas.microsoft.com/office/drawing/2017/03/chart']
const showsGaps = (): Element =>
  element('c:ext', { uri: uris.gaps }, [
    element('c16r3:dataDisplayOptions16', {}, [value('c16r3:dispNaAsBlank', true)]),
  ])
const unseenLine = (): Element => element('c:spPr', {}, [element('a:ln', {}, [element('a:noFill')])])
const joins = ['joinA', 'joinB', 'joinC'] as const

function rolesOf(spec: ChartSpec, { plan, averaged }: Planned): ReadonlyMap<number, Role> {
  const { finance } = spec,
    roles = new Map<number, Role>(),
    given = givenLines(spec)
  if (finance?.kind === 'bridge')
    for (const c of columnsOf(plan)) if (c.role.is === 'bridge') roles.set(finance.parts[c.role.part], c.role)
  if (finance?.kind === 'football_field')
    for (const c of columnsOf(plan)) if (c.role.is === 'field') roles.set(finance.parts[c.role.part], c.role)
  if (finance?.kind === 'gauge')
    for (const c of columnsOf(plan)) if (c.role.is === 'gauge') roles.set(finance.parts[c.role.part], c.role)
  if (finance?.kind === 'stacked_totals') roles.set(finance.total, { is: 'stacked_total' })
  if (finance?.kind === 'growth') roles.set(finance.arrow, { is: 'arrow' })
  if (finance?.kind === 'stacked_totals' || finance?.kind === 'growth')
    for (const [at, l] of given.entries()) roles.set(l.number, { is: 'given', at })
  for (const [at, number] of averaged.entries()) roles.set(number, { is: 'average', at })
  return roles
}
const textsFor = (role: Role): Role | undefined =>
  role.is === 'bridge' && role.part === 'top'
    ? { is: 'label' }
    : role.is === 'field' && role.part === 'base'
      ? { is: 'low_label' }
      : role.is === 'field' && role.part === 'tail'
        ? { is: 'label' }
        : role.is === 'arrow' || (role.is === 'gauge' && role.part === 'text')
          ? { is: 'label' }
          : role.is === 'gauge' && role.part === 'limits'
            ? { is: 'low_label' }
            : undefined

type Drawn = Extract<Plot, { readonly kind: 'axes' | 'rings' }>
const relined = (plot: Drawn, line: (s: Line) => Line): Drawn =>
  plot.kind === 'rings'
    ? { ...plot, series: each(plot.series, line) }
    : { ...plot, groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, line) })) }

export function onCells({ spec }: Chart, planned: Planned, refOf: ColumnAt): Chart | undefined {
  const { plan } = planned,
    { plot } = spec,
    roles = rolesOf(spec, planned),
    columns = columnsOf(plan),
    rows = rowsOf(spec)
  if (plot.kind === 'dots' || plot.kind === 'pie' || plot.kind === 'blocks' || rows === undefined) return undefined
  const keys = rows.keys.map((_, i) => i),
    place = new Map(rows.keys.map((key, i) => [key, i])),
    column = (role: Role): string => {
      const at = columns.findIndex((c) => sameRole(c.role, role)) + 1
      return refOf(at, at)
    }
  const line = (s: Line): Line => {
    const role = roles.get(s.number),
      texts = role === undefined ? undefined : textsFor(role),
      gone = role?.is === 'bridge' ? joins.findIndex((j) => j === role.part) : -1
    const moved = <T extends { readonly key: number }>(list: readonly T[]): readonly T[] =>
      list.flatMap((p) => {
        const key = place.get(p.key)
        return key === undefined ? [] : [{ ...p, key }]
      })
    const points =
      gone < 0
        ? moved(s.points)
        : keys.filter((i) => i > gone && i % 3 === gone).map((key) => ({ key, parts: [noMarker(), unseenLine()] }))
    return {
      ...s,
      points,
      values: role === undefined ? s.values : { ...s.values, from: column(role) },
      labels:
        s.labels === undefined
          ? undefined
          : {
              ...s.labels,
              points: moved(s.labels.points),
              cells:
                texts === undefined || s.labels.cells === undefined
                  ? s.labels.cells
                  : { texts: s.labels.cells.texts, from: column(texts) },
            },
    }
  }
  const labels =
    plan.labels.length === 0
      ? rows.labels
      : {
          ...(plan.labels.length > 1 ? { kind: 'text' as const, levels: [keys.map(() => null)] } : rows.labels),
          from: column(plan.labels.length > 1 ? { is: 'joined' } : { is: 'text', level: 0 }),
        }
  const made = makeChart({
    ...spec,
    finance: undefined,
    straights: spec.straights.filter((s) => !planned.averaged.includes(s.series)),
    nextRow: keys.length,
    keptInside: through(plan) ? putExtension(spec.keptInside, uris.gaps, showsGaps()) : spec.keptInside,
    prefixes:
      through(plan) && !spec.prefixes.some(([p]) => p === gapsShown[0]) ? [...spec.prefixes, gapsShown] : spec.prefixes,
    plot: relined({ ...plot, rows: { keys, labels } }, line),
  })
  return isRefusal(made) ? undefined : made
}

export type ColumnNamed = (from: string) => number | undefined
const fromCell = (p: PointLabel): boolean =>
  p.gone !== true && p.tint === undefined && p.parts.some((e) => writeXml(e, false).includes('type="CELLRANGE"'))
const withAllFromCells = (s: Line): Line =>
  s.labels === undefined || s.labels.cells !== undefined || !s.labels.points.some(fromCell)
    ? s
    : {
        ...s,
        kept: putExtension(s.kept, uris.labelRange, undefined),
        labels: { ...s.labels, cells: { texts: [] }, points: s.labels.points.filter((p) => !fromCell(p)) },
      }
const dataOf = (g: Given | undefined): Data => ({
  values: g?.values ?? [],
  from: g?.run?.all,
  format: g?.formats.find((f) => f !== undefined),
})
const withRuns = (plan: DataPlan, stored: (from: string) => string): DataPlan => {
  const move = (g: Given): Given => (g.run === undefined ? g : { ...g, run: { ...g.run, all: stored(g.run.all) } })
  return { ...plan, labels: plan.labels.map(move), given: plan.given.map(move) }
}
const typedLabels = (labels: RowLabels, said: Given | undefined): RowLabels =>
  said === undefined || said.run !== undefined
    ? labels
    : labels.kind === 'numbers'
      ? { ...labels, levels: [said.values] }
      : { ...labels, levels: [said.values.map((v) => (v === null ? null : String(v)))] }
export function fromCells(
  { spec }: Chart,
  said: DataPlan,
  columnNamed: ColumnNamed,
  stored: (from: string) => string,
  keys: readonly number[],
): Chart | undefined {
  const plan = withRuns(said, stored),
    { plot } = spec,
    columns = columnsOf(plan),
    numbers = new Map<string, number>(),
    lines = linesOf(spec),
    rows = rowsOf(spec),
    at = (from: string | undefined): number | undefined => (from === undefined ? undefined : columnNamed(from))
  if (plot.kind === 'dots' || plot.kind === 'pie' || plot.kind === 'blocks' || rows === undefined) return undefined
  const stacked = new Set(
    (plot.kind === 'axes' ? plot.groups : [])
      .filter((g) => g.stack === 'stacked' && g.kind !== 'line')
      .flatMap((g) => g.series.map((s) => s.number)),
  )
  const roleAt = (from: string | undefined): Role | undefined => columns[(at(from) ?? 0) - 1]?.role
  for (const l of lines) {
    const role = roleAt(l.values.from),
      texts = role === undefined ? undefined : textsFor(role),
      name = role === undefined ? '' : JSON.stringify(role)
    if (role !== undefined && (numbers.has(name) || (!through(plan) && role.is !== 'average'))) return undefined
    if (
      role === undefined &&
      through(plan) &&
      (l.values.from !== undefined ||
        plan.about.kind === 'bridge' ||
        plan.about.kind === 'football_field' ||
        plan.about.kind === 'gauge' ||
        stacked.has(l.number))
    )
      return undefined
    if (role !== undefined) numbers.set(name, l.number)
    if (
      texts !== undefined &&
      l.labels?.cells?.from !== undefined &&
      !sameRole(roleAt(l.labels.cells.from) ?? { is: 'row' }, texts)
    )
      return undefined
  }
  const number = (role: Role): number => numbers.get(JSON.stringify(role)) ?? -1,
    shown = plan.labels.length > 1 ? 'joined' : 'text'
  if (
    through(plan) &&
    (plan.labels.length === 0 ? rows.labels.from !== undefined : roleAt(rows.labels.from)?.is !== shown)
  )
    return undefined
  const finance = financeOf(plan, number, keys),
    averages = plan.averages.map((a, i): Straight | undefined => {
      const series = number({ is: 'average', at: i }),
        run = a.of === 'total' ? undefined : plan.given[a.of]?.run,
        of =
          a.of === 'total'
            ? number({ is: 'stacked_total' })
            : through(plan)
              ? number({ is: 'given', at: a.of })
              : (lines.find((l) => l.values.from !== undefined && run !== undefined && l.values.from === run.all)
                  ?.number ?? -1)
      return series < 0 || of < 0 ? undefined : { series, averageOf: of }
    }),
    whole = averages.filter((a) => a !== undefined)
  if (finance === 'incomplete' || whole.length < plan.averages.length) return undefined
  const key = <T extends { readonly key: number }>(list: readonly T[]): readonly T[] =>
      through(plan) ? list.map((p) => ({ ...p, key: keys[rows.keys.indexOf(p.key)] ?? -1 })) : list,
    given = new Set(plan.given.map((_, i) => number({ is: 'given', at: i })))
  const line = (before: Line): Line => {
    const s = textsFor(roleAt(before.values.from) ?? { is: 'row' }) === undefined ? before : withAllFromCells(before)
    const role = roleAt(s.values.from),
      bare = role?.is === 'bridge' && role.part.startsWith('join') ? [] : key(s.points),
      source = role?.is === 'given' ? plan.given[role.at] : undefined
    const values: Data =
      role === undefined
        ? s.values
        : source !== undefined && given.has(s.number)
          ? { ...s.values, values: source.run === undefined ? source.values : s.values.values, from: source.run?.all }
          : { ...s.values, from: undefined }
    return {
      ...s,
      points: bare,
      values,
      labels:
        s.labels === undefined
          ? undefined
          : {
              ...s.labels,
              points: key(s.labels.points),
              cells:
                s.labels.cells === undefined
                  ? undefined
                  : role === undefined
                    ? s.labels.cells
                    : { texts: s.labels.cells.texts },
            },
    }
  }
  const depth = plan.labels.length,
    labels =
      depth === 0
        ? rows.labels
        : depth === 1
          ? typedLabels({ ...rows.labels, from: plan.labels[0]?.run?.all }, plan.labels[0])
          : {
              kind: 'levels' as const,
              levels: plan.labels.toReversed().map((l) => l.values),
              from: plan.labels[0]?.run?.all,
            }
  const made = makeChart({
    ...spec,
    finance,
    straights: [...spec.straights, ...whole],
    keptInside: through(plan) ? putExtension(spec.keptInside, uris.gaps, undefined) : spec.keptInside,
    nextRow: through(plan) ? keys.reduce((most, k) => Math.max(most, k + 1), 0) : spec.nextRow,
    plot: relined({ ...plot, rows: through(plan) ? { keys, labels } : rows }, line),
  })
  return isRefusal(made) ? undefined : made
}
function financeOf(
  plan: DataPlan,
  number: (role: Role) => number,
  keys: readonly number[],
): Finance | undefined | 'incomplete' {
  const { about, given } = plan,
    whole = (parts: Readonly<Record<string, number>>, optional = ''): boolean =>
      Object.entries(parts).every(([name, n]) => n >= 0 || name === optional)
  switch (about.kind) {
    case 'averages':
      return undefined
    case 'bridge': {
      const part = (name: Extract<Role, { readonly is: 'bridge' }>['part']): number =>
          number({ is: 'bridge', part: name }),
        parts = {
          base: part('base'),
          up: part('up'),
          down: part('down'),
          total: part('total'),
          upBelow: part('upBelow'),
          downBelow: part('downBelow'),
          joinA: part('joinA'),
          joinB: part('joinB'),
          joinC: part('joinC'),
          top: part('top'),
        }
      return whole(parts)
        ? { kind: 'bridge', steps: dataOf(given[0]), totals: about.totals.map((i) => keys[i] ?? -1), parts }
        : 'incomplete'
    }
    case 'football_field': {
      const part = (name: Extract<Role, { readonly is: 'field' }>['part']): number =>
          number({ is: 'field', part: name }),
        parts = { base: part('base'), lower: part('lower'), upper: part('upper'), tail: part('tail') }
      return whole(parts, about.middle ? '' : 'upper')
        ? {
            kind: 'football_field',
            low: dataOf(given[0]),
            high: dataOf(given.at(-1)),
            middle: about.middle ? dataOf(given[1]) : undefined,
            parts,
          }
        : 'incomplete'
    }
    case 'gauge': {
      const part = (name: GaugePart): number => number({ is: 'gauge', part: name }),
        parts = { text: part('text'), limits: part('limits'), bands: part('bands'), value: part('value') }
      return whole(parts, hasBands(plan.count) ? '' : 'bands')
        ? { kind: 'gauge', dial: dataOf(given[0]), parts }
        : 'incomplete'
    }
    case 'stacked_totals': {
      const total = number({ is: 'stacked_total' })
      return total < 0 ? 'incomplete' : { kind: 'stacked_totals', total }
    }
    case 'growth': {
      const arrow = number({ is: 'arrow' }),
        series = number({ is: 'given', at: about.series })
      return arrow < 0 || series < 0
        ? 'incomplete'
        : {
            kind: 'growth',
            arrow,
            series,
            fromRow: keys[about.from] ?? -1,
            toRow: keys[about.to] ?? -1,
            periods: about.periods,
          }
    }
  }
}

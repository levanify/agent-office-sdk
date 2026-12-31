import { Schema } from 'effect'
import { Amount, KeptXml } from '@office/core'
import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  flagAt,
  localName,
  namespaceOf,
  numberAt,
  readXml,
  textOf,
  withAttributes,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { Area, StoredFormula } from '../model/cell.ts'
import { FormatRule } from '../model/sheet-parts.ts'
import { readColour, writeColour } from './colours.ts'
import { areasIn, refsOf, type View } from './places.ts'
import { writtenFormula } from './read-formulas.ts'
import { readRuleStyle, type RuleLook } from './read-styles.ts'
import { extensions, given, type SheetSource } from './sheet-source.ts'
import { largest } from '../model/extremes.ts'
const readAmount = Schema.decodeUnknownSync(Amount)

const kinds: ReadonlySet<string> = new Set([
  'expression',
  'cellIs',
  'top10',
  'aboveAverage',
  'duplicateValues',
  'uniqueValues',
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
  'timePeriod',
  'colorScale',
  'dataBar',
  'iconSet',
])
const named = (parent: Element | undefined, name: string): Element | undefined =>
  parent === undefined ? undefined : elementsOf(parent).find((c) => localName(c.name) === name)
const allNamed = (parent: Element | undefined, name: string): readonly Element[] =>
  parent === undefined ? [] : elementsOf(parent).filter((c) => localName(c.name) === name)
const formulaIn = (cfvo: Element): string | undefined =>
  attribute(cfvo, 'val') ?? (named(cfvo, 'f') === undefined ? undefined : textOf(named(cfvo, 'f')))

interface Found {
  readonly rule: Element
  readonly newer: Element | undefined
  readonly areas: readonly Area[]
}
function look(rule: Element): { readonly box: Element | undefined; readonly kind: string } {
  const kind = attribute(rule, 'type') ?? 'expression'
  return { box: named(rule, kind), kind }
}
const joinedId = (rule: Element): string | undefined => {
  const id = elementsOf(child(rule, 'extLst') ?? rule)
    .flatMap(elementsOf)
    .find((e) => e.name === 'x14:id')
  return id === undefined ? undefined : textOf(id)
}

export function readFormatRules(source: SheetSource): readonly FormatRule[] {
  const newer = allNamed(source.extension(extensions.formatRules), 'conditionalFormatting').map((g) => ({
    areas: areasIn(textOf(named(g, 'sqref'))),
    rules: allNamed(g, 'cfRule'),
  }))
  const byId = new Map(
      newer.flatMap((g) => g.rules.map((r): readonly [string, Element] => [attribute(r, 'id') ?? '', r])),
    ),
    used = new Set<Element>()
  const found: Found[] = source.all('conditionalFormatting').flatMap((group) => {
    const areas = areasIn(attribute(group, 'sqref'))
    return childrenOf(group, 'cfRule').map((rule) => {
      const id = joinedId(rule),
        match = id === undefined ? undefined : byId.get(id)
      if (match !== undefined) used.add(match)
      return { rule, newer: match, areas }
    })
  })
  const alone = newer.flatMap((g) =>
    g.rules.filter((r) => !used.has(r)).map((rule): Found => ({ rule, newer: undefined, areas: g.areas })),
  )
  return [...found, ...alone].flatMap((f, i) =>
    kinds.has(attribute(f.rule, 'type') ?? '') && f.areas.length > 0 ? [readRule(f, i, source)] : [],
  )
}
function readRule({ rule, newer, areas }: Found, i: number, source: SheetSource): FormatRule {
  const { box, kind } = look(newer ?? rule),
    first = areas[0],
    old = look(rule).box
  const formula = (text: string | undefined): StoredFormula | undefined =>
    source.formulas.stored(text, source.sheet, first)
  const colours = [...allNamed(old, 'color'), ...allNamed(old, 'fillColor')].map(readColour),
    limits = allNamed(box, 'cfvo')
  const stops = limits.map((v, n) => {
    const at = attribute(v, 'type') ?? 'num',
      colour = colours[n]
    return {
      at: at.toLowerCase() === 'automin' ? 'min' : at.toLowerCase() === 'automax' ? 'max' : at,
      ...given('value', formula(formulaIn(v))),
      ...given('colour', colour),
      ...given('inclusive', flagAt(v, 'gte')),
    }
  })
  const dxf = numberAt(rule, 'dxfId'),
    inside = named(rule, 'dxf'),
    style =
      inside === undefined
        ? dxf === undefined
          ? undefined
          : source.ruleStyles[dxf]
        : readRuleStyle(plainNames(inside), source.theme)
  const text = attribute(rule, 'text'),
    above = flagAt(rule, 'aboveAverage')
  return Schema.decodeUnknownSync(FormatRule)({
    ...(kind === 'dataBar' &&
    box?.name === 'x14:dataBar' &&
    attribute(box, 'axisPosition') === 'automatic' &&
    flagAt(box, 'negativeBarColorSameAsPositive') === true
      ? { signedBar: true }
      : {}),
    ...given('bar', readBar(box)),
    id: `e_${source.number}a${i}`,
    areas,
    priority: numberAt(rule, 'priority') ?? 10_000 + i,
    stop: flagAt(rule, 'stopIfTrue') ?? false,
    kind,
    ...given('compare', attribute(rule, 'operator')),
    formulas: allNamed(rule, rule.name.startsWith('x14:') ? 'f' : 'formula').flatMap((f) => formula(textOf(f)) ?? []),
    ...given('text', text),
    ...given('rank', numberAt(rule, 'rank')),
    ...given('percent', flagAt(rule, 'percent')),
    ...given('bottom', flagAt(rule, 'bottom')),
    ...given('below', above === undefined ? undefined : !above),
    ...given('equalAverage', flagAt(rule, 'equalAverage')),
    ...given('deviations', numberAt(rule, 'stdDev')),
    ...given('period', attribute(rule, 'timePeriod')),
    stops,
    ...given('icons', kind === 'iconSet' ? (attribute(box, 'iconSet') ?? '3TrafficLights1') : undefined),
    ...given('reversed', flagAt(box, 'reverse')),
    ...given('valueShown', flagAt(box, 'showValue')),
    ...given('style', style),
    kept: Schema.decodeUnknownSync(KeptXml)(writeXml(element('kept', {}, [rule, newer]), false)),
  })
}
function plainNames(e: Element): Element {
  return { ...e, name: localName(e.name), children: e.children.map((c) => (typeof c === 'string' ? c : plainNames(c))) }
}

const newerIcons: ReadonlySet<string> = new Set(['3Stars', '3Triangles', '5Boxes', 'NoIcons'])
export interface RuleLooks {
  readonly numberOf: (look: RuleLook, base: number | undefined) => number
}
export interface WrittenRules {
  readonly plain: readonly Element[]
  readonly newer: readonly Element[]
}
export const formatRulesMeaning = (view: View): unknown =>
  view.sheet.parts.formatRules.map((r) => ({
    ...r,
    kept: undefined,
    id: undefined,
    areas: refsOf(view.sheet, r.areas),
    formulas: r.formulas.map((f) => writtenFormula(f, view)),
    stops: r.stops.map((s) => ({ ...s, value: writtenFormula(s.value, view) })),
  }))
export function writeFormatRules(view: View, looks: RuleLooks): WrittenRules {
  const plain: Element[] = [],
    newer: Element[] = [],
    rules = view.sheet.parts.formatRules,
    up = largest(
      rules.map((r) => 1 - r.priority),
      0,
    )
  for (const given of [...rules].sort((a, b) => a.priority - b.priority)) {
    const rule = up === 0 ? given : { ...given, priority: readAmount(given.priority + up) }
    const sqref = refsOf(view.sheet, rule.areas)
    if (sqref === undefined) continue
    const kept = rule.kept === undefined ? [] : elementsOf(readXml(rule.kept)),
      old = kept.find((e) => e.name === 'cfRule'),
      late = kept.find((e) => e.name === 'x14:cfRule'),
      needsNewer = rule.icons !== undefined && newerIcons.has(rule.icons)
    if (rule.signedBar === true && rule.kind === 'dataBar' && old === undefined && late === undefined) {
      const id = idFor(view.sheet.id + '/' + rule.id)
      const ext = element('ext', { 'xmlns:x14': namespaceOf('x14'), uri: '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}' }, [
        element('x14:id', {}, [id]),
      ])
      const legacy = element('cfRule', { type: rule.kind }, [element('extLst', {}, [ext])])
      plain.push(element('conditionalFormatting', { sqref }, [writePlain(rule, legacy, view, looks)]))
      const signed = signedBar(rule.bar)
      const modern = element('x14:cfRule', { type: rule.kind, id }, [signed])
      newer.push(
        element('x14:conditionalFormatting', {}, [writeNewer(rule, modern, view), element('xm:sqref', {}, [sqref])]),
      )
      continue
    }
    if (old !== undefined || (late === undefined && !needsNewer))
      plain.push(
        element('conditionalFormatting', { sqref }, [
          writePlain(rule, old ?? element('cfRule', { type: rule.kind }), view, looks),
        ]),
      )
    if (late !== undefined || needsNewer)
      newer.push(
        element('x14:conditionalFormatting', {}, [
          writeNewer(rule, late ?? element('x14:cfRule', { type: rule.kind, id: idFor(rule.id) }), view),
          element('xm:sqref', {}, [sqref]),
        ]),
      )
  }
  return { plain, newer }
}
export function idFor(text: string): string {
  let a = 0x811c9dc5,
    b = 0x1b873593,
    c = 0x9e3779b9,
    d = 0x85ebca6b
  for (let i = 0; i < text.length; i++) {
    const n = text.charCodeAt(i)
    a = Math.imul(a ^ n, 0x01000193)
    b = Math.imul(b ^ a, 0x5bd1e995)
    c = Math.imul(c ^ b ^ (n << 8), 0x27d4eb2d)
    d = Math.imul(d ^ c, 0x165667b1)
  }
  const hex = [a, b, c, d]
    .map((n) => (n >>> 0).toString(16).padStart(8, '0'))
    .join('')
    .toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`
}
const signedBar = (bar: FormatRule['bar']): Element =>
  element(
    'x14:dataBar',
    {
      minLength: 0,
      maxLength: 100,
      border: bar?.outline === undefined ? undefined : true,
      gradient: bar?.solid === true ? false : undefined,
      direction: bar?.fromRight === true ? 'rightToLeft' : undefined,
      axisPosition: bar?.axis ?? 'automatic',
      negativeBarColorSameAsPositive: bar?.negative === undefined ? true : undefined,
    },
    [
      ...(bar?.outline === undefined ? [] : [writeColour('x14:borderColor', bar.outline)]),
      ...(bar?.negative === undefined ? [] : [writeColour('x14:negativeFillColor', bar.negative)]),
      element('x14:axisColor', { rgb: 'FF000000' }),
    ],
  )
function readBar(box: Element | undefined): FormatRule['bar'] {
  if (box?.name !== 'x14:dataBar') return undefined
  const axis = attribute(box, 'axisPosition'),
    negative = named(box, 'negativeFillColor'),
    outline = flagAt(box, 'border') === true ? named(box, 'borderColor') : undefined
  const bar = {
    ...(flagAt(box, 'gradient') === false ? { solid: true as const } : {}),
    ...(negative === undefined ? {} : given('negative', readColour(negative))),
    ...(outline === undefined ? {} : given('outline', readColour(outline))),
    ...(axis === 'middle' || axis === 'none' ? { axis } : {}),
    ...(attribute(box, 'direction') === 'rightToLeft' ? { fromRight: true as const } : {}),
  }
  return Object.keys(bar).length === 0 ? undefined : bar
}
const about = (rule: FormatRule): Readonly<Record<string, string | number | boolean | undefined>> => ({
  type: rule.kind,
  priority: rule.priority,
  stopIfTrue: rule.stop ? true : undefined,
  operator: rule.compare,
  text: rule.text,
  rank: rule.rank,
  percent: rule.percent,
  bottom: rule.bottom,
  aboveAverage: rule.below === undefined ? undefined : !rule.below,
  equalAverage: rule.equalAverage,
  stdDev: rule.deviations,
  timePeriod: rule.period,
})
function writePlain(rule: FormatRule, base: Element, view: View, looks: RuleLooks): Element {
  const formulas = rule.formulas.map((f) => element('formula', {}, [writtenFormula(f, view)])),
    dxfId = rule.style === undefined ? undefined : looks.numberOf(rule.style, numberAt(base, 'dxfId'))
  const box = child(base, rule.kind),
    limits = rule.stops.map((s) =>
      element('cfvo', {
        type: s.at,
        val: writtenFormula(s.value, view),
        gte: s.inclusive === false ? false : undefined,
      }),
    )
  const colours = rule.stops.flatMap((s) => (s.colour === undefined ? [] : [writeColour('color', s.colour)]))
  const inside =
    rule.kind === 'colorScale'
      ? element('colorScale', {}, [...limits, ...colours])
      : rule.kind === 'dataBar'
        ? element('dataBar', { ...box?.attributes, showValue: rule.valueShown }, [
            ...limits,
            ...(colours.length === 0 ? [element('color', { rgb: 'FF638EC6' })] : colours.slice(0, 1)),
          ])
        : rule.kind === 'iconSet'
          ? element('iconSet', { iconSet: rule.icons, reverse: rule.reversed, showValue: rule.valueShown }, limits)
          : undefined
  return {
    ...withAttributes(base, { ...about(rule), dxfId }),
    children: [
      ...formulas,
      ...(inside === undefined ? [] : [inside]),
      ...elementsOf(base).filter((c) => c.name === 'extLst'),
    ],
  }
}
function writeNewer(rule: FormatRule, base: Element, view: View): Element {
  const formulas = rule.formulas.map((f) => element('xm:f', {}, [writtenFormula(f, view)])),
    box = child(base, `x14:${rule.kind}`)
  const isBox = rule.kind === 'colorScale' || rule.kind === 'dataBar' || rule.kind === 'iconSet',
    old = childrenOf(box, 'x14:cfvo')
  const limits = rule.stops.map((s, i) => {
    const was = old[i],
      type = attribute(was, 'type'),
      text = writtenFormula(s.value, view)
    return element(
      'x14:cfvo',
      {
        type: (type === 'autoMin' && s.at === 'min') || (type === 'autoMax' && s.at === 'max') ? type : s.at,
        gte: s.inclusive === false ? false : undefined,
      },
      [text === undefined ? undefined : element('xm:f', {}, [text])],
    )
  })
  const inside = isBox
    ? element(
        `x14:${rule.kind}`,
        {
          ...box?.attributes,
          ...(rule.kind === 'iconSet' ? { iconSet: rule.icons, reverse: rule.reversed } : {}),
          showValue: rule.valueShown,
        },
        [...limits, ...(box === undefined ? [] : elementsOf(box).filter((c) => c.name !== 'x14:cfvo'))],
      )
    : undefined
  const { text: _text, priority, ...plain } = about(rule)
  return {
    ...withAttributes(base, {
      ...plain,
      priority: attribute(base, 'priority') === undefined && box !== undefined ? undefined : priority,
    }),
    children: [
      ...formulas,
      ...(inside === undefined ? [] : [inside]),
      ...elementsOf(base).filter((c) => c.name === 'x14:dxf' || c.name === 'x14:extLst'),
    ],
  }
}

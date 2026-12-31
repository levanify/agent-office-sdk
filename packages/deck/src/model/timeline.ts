import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { Timeline, timeline } from '@office/draw'
import { child, element, elementsOf, textOf, withChildren, type Element } from '@office/ooxml'
import { chartGroup } from './chart-group.ts'
import { toPoints, toUnits } from './ids.ts'
import type { ShapePosition } from './position.ts'

const uri = 'urn:agent-office:timeline:1'
const presets = {
  bar: 'rect',
  arrow: 'rightArrow',
  chevron: 'chevron',
  pentagon: 'pentagon',
  milestone: 'diamond',
} as const
export function timelineOf(group: Element): Timeline | undefined {
  const list = child(group, 'p:extLst')
  if (group.name !== 'p:grpSp' || list === undefined) return undefined
  const entries = elementsOf(list).filter((e) => e.name === 'p:ext' && e.attributes['uri'] === uri)
  const source = entries.length === 1 ? child(entries[0], 'ao:timeline') : undefined
  if (source === undefined) return undefined
  const text = textOf(source)
  if (text.length > 400_000) return undefined
  try {
    const data = readAs(Timeline, JSON.parse(text))
    return Result.isSuccess(data) && !isRefusal(timeline(data.success)) ? data.success : undefined
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}

export function timelineGroup(
  tree: Element | undefined,
  context: Context,
  name: string,
  position: ShapePosition,
  source: Timeline,
): Element | Refusal<'invalid'> {
  const plan = timeline(source)
  if (isRefusal(plan)) return plan
  if (position.rotation !== 0 || position.flipH || position.flipV) return refuse('invalid', 'Insert a timeline upright')
  const { x, y, width, height } = position,
    heading = 28,
    band = 24,
    header = heading + plan.brackets.length * band,
    gutter = Math.min(150, width / 4),
    track = (height - header) / plan.tracks
  if (width < 240 || track < 20)
    return refuse(
      'invalid',
      'Give the timeline 240 points of width and at least 20 points per track below the calendar',
    )
  const { part, group } = chartGroup(tree, context, name, position)
  const at = (offset: number) => toPoints(toUnits(x + gutter + (width - gutter) * offset))
  const top = (row: number) => y + header + track * row
  for (const [i, period] of plan.periods.entries()) {
    const left = at(period.left),
      size = at(period.right) - left
    if (size < 1) return refuse('invalid', 'Widen the timeline or shorten the window to fit the calendar')
    part(
      'period ' + (i + 1),
      { x: left, y, width: size, height: heading },
      i % 2 === 0 ? '#174664' : '#275A78',
      period.label,
    )
  }
  for (const [i, bracket] of plan.brackets.entries()) {
    const left = at(bracket.left),
      right = at(bracket.right),
      w = right - left,
      base = y + heading + i * band + band - 5
    if (w < 1) return refuse('invalid', 'Widen the timeline to fit bracket ' + bracket.id)
    const key = 'bracket ' + bracket.id,
      ink = '#405D77'
    part(key, { x: left, y: base - 18, width: w, height: 18 }, undefined, bracket.label)
    part(key + ' span', { x: left, y: base, width: w, height: 1 }, ink, '')
    if (bracket.starts) part(key + ' start', { x: left, y: base, width: 1, height: 5 }, ink, '')
    if (bracket.ends) part(key + ' end', { x: right - 1, y: base, width: 1, height: 5 }, ink, '')
  }
  for (const shade of plan.shades) {
    const left = at(shade.left),
      w = at(shade.right) - left
    if (w < 1) return refuse('invalid', 'Widen the timeline to fit shading ' + shade.id)
    part('shade ' + shade.id, { x: left, y: top(0), width: w, height: height - header }, '#E0E7EF', '')
  }
  for (const [i, row] of plan.rows.entries()) {
    const box = { x, y: top(row.track), width: gutter, height: row.count * track }
    part('row ' + row.id, box, i % 2 === 0 ? '#E9F0F5' : '#F3F7FA', row.label, 'rect', '#18354A')
  }
  for (const item of plan.items) {
    const left = at(item.left),
      right = at(item.right),
      milestone = item.kind === 'milestone'
    const h = Math.min(36, track * 0.75),
      w = milestone ? Math.min(h, right - left) : right - left
    if (w < 1) return refuse('invalid', 'Widen the timeline or shorten the window to fit ' + item.id)
    const box = { x: (left + right - w) / 2, y: top(item.track) + (track - h) / 2, width: w, height: h }
    part('item ' + item.id, box, milestone ? '#984320' : '#00746D', item.label, presets[item.kind])
  }
  const line = (title: string, offset: number, colour: string) =>
    part(title, { x: at(offset) - 0.75, y: top(0), width: 1.5, height: height - header }, colour, '')
  for (const mark of plan.lines) line('line ' + mark.id, mark.at, '#674493')
  if (plan.today !== undefined) line('today', plan.today, '#C63430')
  const result = group(),
    data = element('ao:timeline', { 'xmlns:ao': uri }, [JSON.stringify(source)])
  return withChildren(result, [...result.children, element('p:extLst', {}, [element('p:ext', { uri }, [data])])])
}

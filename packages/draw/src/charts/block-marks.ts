import { attribute, child, element, type Element } from '@office/ooxml'
import { readPointLabel, type NumberedLabel } from './block-labels.ts'
import { groupsByRow, numbersOf, type BlockGroup, type BlockNumbers, type NumberedGroup } from './block-numbers.ts'
import { renamed } from './block-shell.ts'
import type { BlockKind, GroupMark, LabelTint, Line, PointLabel, PointStyle, Rows } from './chart-spec.ts'
import type { SeriesLooks } from './point-looks.ts'

const isLook = (mark: Element): boolean => mark.name === 'cx:dataPt'
const lookIn = (mark: Element | undefined): Element | undefined => renamed(child(mark, 'cx:spPr'), 'c:spPr')
const nameOf = ({ path }: BlockGroup): string => JSON.stringify(path)
function placesIn({ groups }: BlockNumbers): (mark: GroupMark) => readonly NumberedGroup[] {
  const at = groupsByRow(groups),
    byName = Map.groupBy(groups, nameOf)
  return (mark) => {
    const near = new Set(mark.keys.flatMap((key) => at(mark.path.length, key) ?? [])),
      named = near.size === 0 ? [] : (byName.get(nameOf(mark)) ?? []),
      here = named.filter((g) => near.has(g)),
      [only] = near
    if (named.length > 0) return here.length > 0 ? here : named
    const own = new Set(mark.keys)
    return near.size === 1 && only?.keys.every((key) => own.has(key)) === true ? [only] : []
  }
}
interface NumberedMark {
  readonly index: number
  readonly mark: Element
}
function marksOfGroups(line: Line, numbers: BlockNumbers, looks: boolean): readonly NumberedMark[] {
  const found = new Map<number, Element>(),
    placesOf = placesIn(numbers)
  for (const held of line.groups ?? [])
    if (isLook(held.mark) === looks)
      for (const { number } of placesOf(held)) if (!found.has(number)) found.set(number, held.mark)
  const waiting = (line.waiting ?? []).filter((mark) => isLook(mark) === looks)
  return [
    ...[...found].map(([index, mark]) => ({ index, mark })),
    ...waiting.map((mark) => ({ index: Number(attribute(mark, 'idx')), mark })),
  ]
}
export const looksOfGroups = (line: Line, numbers: BlockNumbers): readonly NumberedMark[] =>
  marksOfGroups(line, numbers, true)

function tintsOfRows(line: Line): (group: BlockGroup, look: Element | undefined) => LabelTint | undefined {
  const tints = new Map(
      line.labels?.points.flatMap((p) => (p.gone === true || p.tint === undefined ? [] : [[p.key, p.tint] as const])),
    ),
    looks = new Map(line.points.map((p) => [p.key, JSON.stringify(p.parts.find((e) => e.name === 'c:spPr'))]))
  return ({ keys }, look) => {
    const tint = tints.get(keys[0] ?? -1),
      wanted = look === undefined ? undefined : JSON.stringify(look)
    return tint !== undefined && keys.every((key) => tints.get(key) === tint && looks.get(key) === wanted)
      ? tint
      : undefined
  }
}
export function labelsOfGroups(line: Line, numbers: BlockNumbers): readonly NumberedLabel[] {
  const own = marksOfGroups(line, numbers, false),
    taken = new Set(own.map(({ index }) => index)),
    looks = new Map(looksOfGroups(line, numbers).map(({ index, mark }) => [index, lookIn(mark)])),
    tintOf = tintsOfRows(line)
  return [
    ...own,
    ...numbers.groups.flatMap((group): readonly NumberedLabel[] => {
      const tint = taken.has(group.number) ? undefined : tintOf(group, looks.get(group.number))
      return tint === undefined ? [] : [{ index: group.number, tint }]
    }),
  ]
}

export function withMarks(
  line: Line,
  marks: readonly Element[],
  plot: { readonly drawn: BlockKind; readonly rows: Rows },
): Line {
  const numbers = numbersOf(plot),
    rowAt = new Map(numbers.ofRow.map((number, row) => [number, plot.rows.keys[row] ?? row])),
    groupAt = new Map(numbers.groups.map((group) => [group.number, group])),
    points: PointStyle[] = [],
    labels: PointLabel[] = [],
    groups: GroupMark[] = []
  for (const mark of marks) {
    const number = Number(attribute(mark, 'idx')),
      key = rowAt.get(number),
      group = groupAt.get(number),
      look = lookIn(mark)
    if (group !== undefined) groups.push({ path: group.path, keys: group.keys, mark })
    if (key === undefined) continue
    if (!isLook(mark)) labels.push(...(line.labels === undefined ? [] : [readPointLabel(mark, line.labels, key)]))
    else if (look !== undefined) points.push({ key, parts: [look] })
  }
  const placed: Line = {
    ...line,
    points: [...line.points, ...points],
    labels: line.labels === undefined ? undefined : { ...line.labels, points: [...line.labels.points, ...labels] },
    waiting: undefined,
  }
  const tintOf = tintsOfRows(placed),
    lookOf = new Map(groups.flatMap((g) => (isLook(g.mark) ? [[g.keys, lookIn(g.mark)] as const] : [])))
  const followsRows = (held: GroupMark): boolean => {
    if (isLook(held.mark) || placed.labels === undefined) return false
    const own = readPointLabel(held.mark, placed.labels, 0)
    return own.gone !== true && own.tint !== undefined && own.tint === tintOf(held, lookOf.get(held.keys))
  }
  const kept = groups.filter((held) => !followsRows(held))
  return kept.length === 0 ? placed : { ...placed, groups: kept }
}
export function marksLikeRows(
  line: Line,
  groups: readonly BlockGroup[],
  rows: ReadonlySet<number>,
): readonly GroupMark[] {
  const looks = new Map(line.points.map((p) => [p.key, p.parts.find((e) => e.name === 'c:spPr')]))
  return groups.flatMap(({ path, keys }) => {
    const [first = -1] = keys,
      look = looks.get(first)
    return look === undefined || !rows.has(first)
      ? []
      : [{ path, keys, mark: element('cx:dataPt', {}, [renamed(look, 'cx:spPr')]) }]
  })
}
export const movedGroups = (
  groups: readonly GroupMark[] | undefined,
  moved: (keys: readonly number[]) => readonly number[],
): readonly GroupMark[] | undefined => groups?.map((held) => ({ ...held, keys: moved(held.keys) }))

export function groupLooks(painted: SeriesLooks, line: Line): (level: number) => SeriesLooks {
  const at = groupsByRow((line.groups ?? []).filter((g) => isLook(g.mark)))
  return (level) => ({
    ...painted,
    point: (key, row) => ({
      ...painted.point(key, row),
      look: lookIn(at(level + 1, key)?.mark) ?? line.look,
    }),
  })
}

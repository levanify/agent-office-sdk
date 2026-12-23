import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { attribute, child, children, columnName, every, type Facts, flag, type Noted, textOr, words } from './parts.ts'

const pointsIn = (level: PlainElement): ReadonlyMap<number, string> =>
  new Map(children(level, 'pt').map((one) => [Number(attribute(one, 'idx')), words(one)]))
const columnNumber = (letters: string): number =>
  Array.from(letters).reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0)

function levelsInCells(facts: Facts, at: string): readonly ReadonlyMap<number, string>[] {
  const found = /^'?(?<sheet>.+?)'?!\$?(?<left>[A-Z]+)\$?(?<top>\d+)(?::\$?(?<right>[A-Z]+)\$?(?<bottom>\d+))?$/.exec(
    at,
  )
  const { sheet, left, top, right = left, bottom = top } = found?.groups ?? {}
  if (sheet === undefined || left === undefined || right === undefined) return []
  const first = columnNumber(left),
    count = Number(bottom) - Number(top) + 1
  return Array.from(
    { length: columnNumber(right) - first + 1 },
    (_, c) =>
      new Map(
        Array.from({ length: count }, (_, r) => r).flatMap((r) => {
          const value = facts.get(sheet + '!' + columnName(first + c) + (Number(top) + r) + ' value')
          return value === undefined ? [] : [[r, String(value)] as const]
        }),
      ),
  )
}
function spoken(levels: readonly ReadonlyMap<number, string>[]): string {
  const rows = [...new Set(levels.flatMap((level) => [...level.keys()]))].sort((a, b) => a - b)
  return rows.map((n) => n + '=' + levels.flatMap((level) => level.get(n) ?? []).join(' > ')).join('; ')
}
export function newerChartFacts(noted: Noted, space: PlainElement | undefined, place: string): void {
  const chart = child(space, 'chart'),
    all = children(child(chart, 'plotArea', 'plotAreaRegion'), 'series'),
    blocks = children(child(space, 'chartData'), 'data'),
    title = child(chart, 'title')
  const from = (source: PlainElement | undefined): string | undefined => {
    const written = textOr(words(child(source, 'f')), undefined),
      named = noted.facts.get('name ' + written)
    return typeof named === 'string' ? named : written
  }
  const read = (source: PlainElement): string => {
    const kept = children(source, 'lvl').map(pointsIn).reverse()
    return spoken(kept.length > 0 ? kept : levelsInCells(noted.facts, from(source) ?? ''))
  }
  noted.say(place + ' kinds', all.map((one) => attribute(one, 'layoutId')).join(' '))
  noted.say(
    place + ' title',
    textOr(
      every(child(title, 'tx', 'rich'), 't')
        .concat(children(child(title, 'tx', 'txData'), 'v'))
        .map(words)
        .join(''),
      title === undefined ? 'none' : 'automatic',
    ),
  )
  noted.say(place + ' legend', attribute(child(chart, 'legend'), 'pos') ?? 'none')
  noted.say(place + ' series', all.length)
  for (const [n, one] of all.entries()) {
    const its = place + ' series ' + (n + 1),
      name = child(one, 'tx', 'txData'),
      block = blocks.find((data) => attribute(data, 'id') === attribute(child(one, 'dataId'), 'val')),
      shows = child(one, 'dataLabels', 'visibility')
    noted.say(its + ' kind', attribute(one, 'layoutId'))
    noted.say(its + ' hidden', flag(attribute(one, 'hidden')))
    noted.say(
      its + ' name',
      textOr(words(child(name, 'v')), undefined) ?? noted.facts.get(from(name)?.replaceAll('$', '') + ' value'),
    )
    noted.say(its + ' name from', from(name))
    for (const [part, says] of [
      ['strDim', 'labels'],
      ['numDim', 'values'],
    ] as const) {
      const source = child(block, part)
      if (source === undefined) continue
      noted.say(its + ' ' + says + ' from', from(source))
      noted.say(its + ' ' + says, read(source))
    }
    noted.say(its + ' labels show value', shows && flag(attribute(shows, 'value')))
    noted.say(its + ' labels show names', shows && flag(attribute(shows, 'categoryName')))
  }
}

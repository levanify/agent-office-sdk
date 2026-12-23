import type { DeckReader } from '../model/deck.ts'
import type { CleanCopy } from '../model/clean-copy.ts'
import { targetsOf } from '../model/main-part.ts'
import type { Part } from '../model/parts.ts'

const mostNamed = 10
function listed(numbers: readonly number[]): string {
  const more = numbers.length - mostNamed,
    named = more > 1 ? [...numbers.slice(0, mostNamed), `${more} more`] : numbers
  return named.length === 1 ? `${named[0]}` : `${named.slice(0, -1).join(', ')} and ${named.at(-1)}`
}
export function undrawnDiagrams(
  deck: DeckReader,
  copy: CleanCopy,
  written: ReadonlyMap<string, Part>,
): readonly string[] {
  const found = new Set<string>(),
    numbers = deck.slides.flatMap((slide, at) => {
      const layout = deck.related(slide.path, 'slideLayout'),
        master = layout === undefined ? undefined : deck.related(layout, 'slideMaster')
      const here = [slide.path, layout, master].flatMap((path) => {
        const part = path === undefined ? undefined : written.get(path)
        return part === undefined ? [] : targetsOf(part).filter(copy.isUndrawnDiagram)
      })
      for (const path of here) found.add(path)
      return here.length === 0 ? [] : [at + 1]
    })
  if (numbers.length === 0) return []
  const where = `${numbers.length === 1 ? 'slide' : 'slides'} ${listed(numbers)}`
  return [
    found.size === 1
      ? `A diagram on ${where} has no stored picture. The text of all its items is in this copy, also of items that PowerPoint may not show`
      : `Diagrams on ${where} have no stored picture. The text of all their items is in this copy, also of items that PowerPoint may not show`,
  ]
}

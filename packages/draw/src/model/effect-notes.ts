import { everyElement, type Element } from '@office/ooxml'

const effects: ReadonlySet<string> = new Set(['a:outerShdw', 'a:innerShdw', 'a:prstShdw', 'a:glow', 'a:softEdge', 'a:reflection', 'a:scene3d', 'a:sp3d'])
export function effectNotes(look: Element | undefined, what = 'A picture'): readonly string[] {
  if (look !== undefined) for (const e of everyElement(look)) if (effects.has(e.name)) return [`${what} with a shadow, a glow or another effect is drawn without it`]
  return []
}

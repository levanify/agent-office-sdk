import { at, child, type Element } from '@office/ooxml'
import { inkIn, paletteOf, type Palette } from './colour.ts'
import type { Surroundings } from './inherit.ts'
import { fillIn, readFill, type Fill } from './read-fill.ts'
import { themedFill } from './read-look.ts'

export interface Background {
  readonly source: 'slide' | 'layout' | 'master' | 'default'
  readonly fill: Fill
}

function layer(tree: Element | undefined, around: Surroundings, palette: Palette): Fill | undefined {
  const bg = at(tree, 'p:cSld', 'p:bg'),
    own = fillIn(child(bg, 'p:bgPr')),
    reference = child(bg, 'p:bgRef')
  if (own !== undefined) return readFill(own, palette)
  if (reference === undefined) return undefined
  const ink = inkIn(reference, palette)
  return themedFill(reference, around, palette) ?? (ink === undefined ? undefined : { kind: 'solid', ink })
}

export function slideBackground(around: Surroundings, palette = paletteOf(around)): Background {
  for (const source of ['slide', 'layout', 'master'] as const) {
    const fill = layer(around[source], around, palette)
    if (fill !== undefined) return { source, fill }
  }
  return { source: 'default', fill: { kind: 'solid', ink: { colour: '#FFFFFF', opacity: 1 } } }
}

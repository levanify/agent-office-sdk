import { child, element, elementsOf, type Element } from '@office/ooxml'
import { put } from './assembled.ts'
import { asColourElement } from './convert-series.ts'
import type { Colour } from './looks.ts'

export interface Fade {
  readonly to: Colour
  readonly angle?: number | undefined
}
export function fadedWith(look: Element | undefined, fade: Fade | null | undefined, usual: Element): Element {
  const own = look ?? element('c:spPr')
  if (fade === undefined) return own
  const stops = child(child(own, 'a:gradFill'), 'a:gsLst'),
    first = elementsOf(child(own, 'a:solidFill') ?? child(stops, 'a:gs') ?? element('a:gs'))[0] ?? usual
  return put(
    'c:spPr',
    own,
    fade === null
      ? element('a:solidFill', {}, [first])
      : element('a:gradFill', { rotWithShape: true }, [
          element('a:gsLst', {}, [
            element('a:gs', { pos: 0 }, [first]),
            element('a:gs', { pos: 100_000 }, [asColourElement(fade.to)]),
          ]),
          element('a:lin', { ang: Math.round((fade.angle ?? 90) * 60_000), scaled: false }),
        ]),
  )
}

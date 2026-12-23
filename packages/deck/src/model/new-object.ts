import { element, type Element } from '@office/ooxml'
import { ownId } from './names.ts'
import type { ShapeStart } from './new-shape.ts'
import { stretchedPicture } from './picture.ts'
import { withPosition, type ShapePosition } from './position.ts'

export function objectPreview(path: string, position: ShapePosition, side?: number): Element {
  const { width, height } = position,
    shown = Math.min(side ?? 0, width, height),
    across = (1 - shown / width) / 2,
    down = (1 - shown / height) / 2,
    share = (part: number) => (part > 0 ? Math.round(part * 100_000) : undefined)
  const blank = { l: share(across), t: share(down), r: share(across), b: share(down) },
    fill = stretchedPicture('p:blipFill', path)
  return element('p:pic', {}, [
    element('p:nvPicPr', {}, [element('p:cNvPr', { id: 0, name: '' }), element('p:cNvPicPr'), element('p:nvPr')]),
    side === undefined
      ? fill
      : {
          ...fill,
          children: fill.children.map((c) =>
            typeof c === 'string' || c.name !== 'a:stretch'
              ? c
              : element('a:stretch', {}, [element('a:fillRect', blank)]),
          ),
        },
    element('p:spPr', {}, [
      withPosition(undefined, 'a:xfrm', { ...position, rotation: 0, flipH: false, flipV: false }),
      element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]),
    ]),
  ])
}
export function newObjectFrame(start: ShapeStart, graphic: Element): Element {
  return element('p:graphicFrame', { [ownId]: start.id }, [
    element('p:nvGraphicFramePr', {}, [
      element('p:cNvPr', { id: start.number, name: start.name, descr: start.description }),
      element('p:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { noChangeAspect: '1' })]),
      element('p:nvPr'),
    ]),
    withPosition(undefined, 'p:xfrm', start.position),
    graphic,
  ])
}

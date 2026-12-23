import type { AudienceMark } from '@office/core'
import type { Lifetime, Stop } from './lifetime.ts'

type Tool = 'laser' | 'ink' | 'none'
type Stroke = Extract<AudienceMark, { readonly action: 'ink' }>['points']
export interface Overlay {
  readonly strokes: (limit: number) => readonly Stroke[] | undefined
  readonly mark: (input: AudienceMark) => void
  readonly choose: (tool: Tool) => void
  readonly active: () => boolean
  readonly slide: (number: number, black: boolean) => void
}
const namespace = 'http://www.w3.org/2000/svg'
export function audienceInk(page: Document, life: Lifetime, aspect: number): Overlay {
  const layer = page.createElementNS(namespace, 'svg'),
    width = 1000 * aspect
  layer.setAttribute('aria-hidden', 'true')
  layer.setAttribute('viewBox', '0 0 ' + width + ' 1000')
  layer.style.cssText =
    'position:absolute;inset:0;margin:auto;width:min(100vw,' +
    aspect * 100 +
    'vh);height:min(100vh,' +
    100 / aspect +
    'vw);pointer-events:none;touch-action:none'
  page.body.append(layer)
  let tool: Tool = 'none',
    number = 0,
    stroke: SVGPolylineElement | undefined,
    removeSpot: Stop | undefined,
    pointer: number | undefined
  const erase = (): void => {
    removeSpot?.()
    layer.replaceChildren()
    stroke = undefined
    pointer = undefined
  }
  const line = (): SVGPolylineElement => {
    const path = page.createElementNS(namespace, 'polyline')
    path.setAttribute('fill', 'none')
    path.setAttribute('stroke', '#ed3535')
    path.setAttribute('stroke-width', '6')
    path.setAttribute('stroke-linecap', 'round')
    path.setAttribute('stroke-linejoin', 'round')
    if (layer.childElementCount >= 256) layer.firstElementChild?.remove()
    layer.append(path)
    return path
  }
  const mark = (input: AudienceMark): void => {
    if (input.action === 'erase') {
      erase()
      return
    }
    if (input.action === 'ink') {
      line().setAttribute('points', input.points.map((p) => p.x * width + ',' + p.y * 1000).join(' '))
      return
    }
    removeSpot?.()
    const spot = page.createElementNS(namespace, 'circle')
    spot.setAttribute('r', '12')
    spot.setAttribute('cx', String(input.x * width))
    spot.setAttribute('cy', String(input.y * 1000))
    spot.setAttribute('fill', '#ff2323')
    spot.setAttribute('stroke', 'white')
    spot.setAttribute('stroke-width', '2')
    layer.append(spot)
    const clear = life.after(input.ttl ?? 900, () => {
      spot.remove()
    })
    removeSpot = () => {
      clear()
      spot.remove()
    }
  }
  const draw = (event: PointerEvent): void => {
    if (tool === 'none') return
    const box = layer.getBoundingClientRect()
    if (box.width === 0 || box.height === 0) return
    const x = Math.min(1, Math.max(0, (event.clientX - box.left) / box.width)),
      y = Math.min(1, Math.max(0, (event.clientY - box.top) / box.height))
    if (tool === 'laser') {
      mark({ action: 'laser', x, y })
      return
    }
    if (stroke === undefined || pointer !== event.pointerId || stroke.points.numberOfItems >= 4096) return
    const point = layer.createSVGPoint()
    point.x = x * width
    point.y = y * 1000
    stroke.points.appendItem(point)
  }
  life.listen<SVGElementEventMap, 'pointerdown'>(layer, 'pointerdown', (event) => {
    if (event.button !== 0 || !event.isPrimary || tool !== 'ink') return
    layer.setPointerCapture(event.pointerId)
    pointer = event.pointerId
    stroke = line()
    draw(event)
  })
  life.listen<SVGElementEventMap, 'pointermove'>(layer, 'pointermove', draw)
  life.listen<SVGElementEventMap, 'lostpointercapture'>(layer, 'lostpointercapture', (event) => {
    if (event.pointerId === pointer) {
      stroke = undefined
      pointer = undefined
    }
  })
  life.until(() => {
    erase()
    layer.remove()
  })
  return {
    strokes: (limit) => {
      const marks: Stroke[] = []
      let count = 0
      for (const line of layer.querySelectorAll('polyline')) {
        const length = line.points.numberOfItems
        if (length < 2) continue
        count += length
        if (count > limit) return undefined
        marks.push(
          Array.from({ length }, (_, index) => {
            const p = line.points.getItem(index)
            return { x: Math.min(1, p.x / width), y: Math.min(1, p.y / 1000) }
          }),
        )
      }
      return marks
    },
    mark,
    active: () => tool !== 'none',
    choose: (next) => {
      tool = next
      removeSpot?.()
      stroke = undefined
      pointer = undefined
      layer.style.pointerEvents = tool === 'none' ? 'none' : 'auto'
      layer.style.cursor = tool === 'laser' ? 'none' : 'crosshair'
    },
    slide: (next, black) => {
      if (number !== next || black) erase()
      number = next
      layer.style.display = black ? 'none' : 'block'
    },
  }
}

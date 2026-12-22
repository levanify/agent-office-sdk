import { child, withChild, withAttributes, type Element } from '@office/ooxml'
import { order } from './order.data.ts'
export const floorKey = 'office:minFont'
export function restoreFloor(shape: Element, minFont: number | undefined): Element {
  if (minFont === undefined) return shape
  const body = child(shape, 'p:txBody'),
    settings = child(body, 'a:bodyPr'),
    shrink = child(settings, 'a:normAutofit')
  if (!body || !settings || !shrink) return shape
  const changed = withChild(settings, withAttributes(shrink, { [floorKey]: minFont }), order.bodySettings)
  return withChild(shape, withChild(body, changed, order.textBody), order.shape)
}

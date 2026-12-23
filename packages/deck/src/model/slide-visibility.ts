import type { Element } from '@office/ooxml'

export function skippedSlide(slide: Element | undefined): boolean {
  const show = slide?.attributes['show']
  return show === '0' || show === 'false' || show === 'off'
}

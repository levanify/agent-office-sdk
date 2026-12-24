import type { Box, PageSpace } from '../model/page-space.ts'
import type { Pdfium } from './engine.ts'

export interface PdfPage extends PageSpace {
  readonly id: string
  readonly media: Box
}

const mediaBox = 0
const cropBox = 1

function within(crop: Box, media: Box): Box {
  const box = {
    left: Math.max(crop.left, media.left),
    bottom: Math.max(crop.bottom, media.bottom),
    right: Math.min(crop.right, media.right),
    top: Math.min(crop.top, media.top),
  }
  return box.left < box.right && box.bottom < box.top ? box : media
}

export function readPages(pdfium: Pdfium, handle: number): readonly PdfPage[] {
  const { calls } = pdfium
  const box = (page: number, kind: number): Box | undefined => {
    const found = pdfium.floats(4, (at) => calls.EPDF_GetPageBoxByIndex(handle, page, kind, at))
    if (found === undefined) return undefined
    const [left = 0, top = 0, right = 0, bottom = 0] = found
    return left < right && bottom < top ? { left, bottom, right, top } : undefined
  }
  return Array.from({ length: calls.FPDF_GetPageCount(handle) }, (_, page) => {
    const media = box(page, mediaBox) ?? { left: 0, bottom: 0, right: 612, top: 792 }
    return {
      ...within(box(page, cropBox) ?? media, media),
      media,
      unit: 1,
      angle: (calls.EPDF_GetPageRotationByIndex(handle, page) * 90 + 360) % 360,
      id: calls.EPDFDoc_GetPageObjectNumberByIndex(handle, page) + ' 0 R',
    }
  })
}

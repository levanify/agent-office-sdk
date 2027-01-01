import { Result } from 'effect'
import { readAs, refuse, type Refusal } from '@office/core'
import type { Media } from '@office/draw'
import type { Rendition } from '../layout/render-page.ts'
import { Request, type PageRequest } from '../model/page-request.ts'
import { dimensions, transform } from '../model/page-space.ts'
import type { Pdfium } from './engine.ts'
import { drawFields } from './forms.ts'
import type { PdfPage } from './pages.ts'

const annotations = 0x01
const redFirst = 0x10
const forPrint = 0x800
const white = 0xffffffff
const mostPixels = 16777216
const longest = 16384

function painted(
  pdfium: Pdfium,
  handle: number,
  index: number,
  picture: { readonly width: number; readonly height: number },
  paper: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  flags: number,
): Uint8Array | undefined {
  const { calls } = pdfium
  const page = calls.FPDF_LoadPage(handle, index)
  if (page === 0) return undefined
  const bitmap = calls.FPDFBitmap_Create(picture.width, picture.height, 0)
  if (bitmap === 0) {
    calls.FPDF_ClosePage(page)
    return undefined
  }
  calls.FPDFBitmap_FillRect(bitmap, 0, 0, picture.width, picture.height, white)
  calls.FPDF_RenderPageBitmap(bitmap, page, paper.x, paper.y, paper.width, paper.height, 0, flags)
  drawFields(pdfium, handle, page, (form) =>
    calls.FPDF_FFLDraw(form, bitmap, page, paper.x, paper.y, paper.width, paper.height, 0, flags),
  )
  const { at, size } = pdfium.pointer((out) =>
    calls.EPDF_PNG_EncodeRGBA(
      calls.FPDFBitmap_GetBuffer(bitmap),
      picture.width,
      picture.height,
      calls.FPDFBitmap_GetStride(bitmap),
      1,
      out,
    ),
  )
  const png = size === 0 ? undefined : pdfium.taken(at, size)
  if (at !== 0) pdfium.free(at)
  calls.FPDFBitmap_Destroy(bitmap)
  calls.FPDF_ClosePage(page)
  return png
}

export function pagePicture(
  pdfium: Pdfium,
  handle: number,
  pages: readonly PdfPage[],
  request: PageRequest,
  density: number,
): Rendition | Refusal {
  const parsed = readAs(Request, request)
  if (Result.isFailure(parsed))
    return refuse('invalid', 'Provide a page number, scale up to 16 and a positive region inside the page')
  const { page, scale, region, intent } = parsed.success
  const sheet = pages[page - 1]
  if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
  const size = dimensions(sheet)
  const area = region ?? { x: 0, y: 0, ...size }
  const width = Math.max(1, area.width * scale)
  const height = Math.max(1, area.height * scale)
  if (
    area.x + area.width > size.width ||
    area.y + area.height > size.height ||
    width > longest ||
    height > longest ||
    width * height > mostPixels
  )
    return refuse('invalid', 'Choose a smaller region within the page or adjust the scale')
  const fine = Math.min(density, Math.sqrt(mostPixels / (width * height)), longest / width, longest / height)
  const inPixels = (length: number): number => Math.max(1, Math.round(length * scale * fine))
  const png = painted(
    pdfium,
    handle,
    page - 1,
    { width: inPixels(area.width), height: inPixels(area.height) },
    {
      x: -Math.round(area.x * scale * fine),
      y: -Math.round(area.y * scale * fine),
      width: inPixels(size.width),
      height: inPixels(size.height),
    },
    annotations | redFirst | (intent === 'print' ? forPrint : 0),
  )
  if (png === undefined) return refuse('unsupported', 'This page is damaged and cannot be shown')
  const name = 'page ' + page
  const media = new Map<string, Media>([[name, { bytes: png, type: 'image/png' }]])
  return {
    id: sheet.id,
    matrix: transform(sheet, scale, area.x, area.y),
    images: [],
    imageAt: () => undefined,
    media,
    drawing: {
      title: 'Page ' + page,
      sourceNumber: page,
      width,
      height,
      notExact: [],
      instructions: [{ kind: 'picture', media: name, frame: { x: 0, y: 0, width, height } }],
    },
  }
}

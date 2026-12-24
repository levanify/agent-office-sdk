import { refuse, type Refusal } from '@office/core'
import { fromBase64, type Matrix } from '@office/draw'
import { changedContent, type NewPicture, type PictureChange } from '../model/page-content.ts'
import type { Pdfium } from './engine.ts'
import { matrixOf } from './page-content.ts'
import { toMatrix } from './matrices.ts'

const pictureKind = 3
const withAlpha = 4
const near = 0.01

const unreadable = () => refuse('unsupported', 'Choose a JPEG or PNG picture')

function isJpeg(bytes: Uint8Array): boolean {
  return bytes[0] === 0xff && bytes[1] === 0xd8
}

function isPng(bytes: Uint8Array): boolean {
  return bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47
}

function filled(pdfium: Pdfium, object: number, data: string): boolean {
  const { calls } = pdfium
  const bytes = fromBase64(data)
  return pdfium.withBytes(bytes, (at) => {
    if (isJpeg(bytes)) return calls.EPDFImageObj_SetJpeg(0, 0, object, at, bytes.length)
    return isPng(bytes) && calls.EPDFImageObj_SetPng(0, 0, object, at, bytes.length)
  })
}

export function placeMatrix(pdfium: Pdfium, object: number, matrix: readonly number[]): boolean {
  return pdfium.withFloats(matrix, (at) => pdfium.calls.FPDFPageObj_SetMatrix(object, at))
}

function cropped(
  pdfium: Pdfium,
  doc: number,
  page: number,
  object: number,
  crop: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number },
): boolean {
  const { calls } = pdfium
  const [width = 0, height = 0] =
    pdfium.integers(2, (at) => calls.FPDFImageObj_GetImagePixelSize(object, at, at + 4)) ?? []
  const place = matrixOf(pdfium, object)
  placeMatrix(pdfium, object, [width, 0, 0, height, 0, 0])
  const drawn = calls.FPDFImageObj_GetRenderedBitmap(doc, page, object)
  placeMatrix(pdfium, object, place)
  if (drawn === 0) return false
  const across = calls.FPDFBitmap_GetWidth(drawn)
  const down = calls.FPDFBitmap_GetHeight(drawn)
  const x = Math.floor(crop.left * across)
  const y = Math.floor(crop.top * down)
  const wide = Math.max(1, Math.ceil(crop.right * across) - x)
  const tall = Math.max(1, Math.ceil(crop.bottom * down) - y)
  const stride = calls.FPDFBitmap_GetStride(drawn)
  const part = calls.FPDFBitmap_CreateEx(
    wide,
    tall,
    withAlpha,
    calls.FPDFBitmap_GetBuffer(drawn) + y * stride + x * 4,
    stride,
  )
  const worked = part !== 0 && calls.FPDFImageObj_SetBitmap(0, 0, object, part)
  if (part !== 0) calls.FPDFBitmap_Destroy(part)
  calls.FPDFBitmap_Destroy(drawn)
  return worked
}

const alike = (a: Matrix, b: Matrix): boolean => a.every((value, i) => Math.abs(value - (b[i] ?? 0)) < near)

export function changePicture(
  pdfium: Pdfium,
  doc: number,
  page: number,
  object: number,
  { before, after }: PictureChange,
): Refusal | undefined {
  const { calls } = pdfium
  if (calls.FPDFPageObj_GetType(object) !== pictureKind) return changedContent()
  if (!alike(matrixOf(pdfium, object), toMatrix(before))) return changedContent()
  if (after === null) {
    calls.FPDFPage_RemoveObject(page, object)
    calls.FPDFPageObj_Destroy(object)
    return undefined
  }
  if (after.data !== null && !filled(pdfium, object, after.data)) return unreadable()
  if (after.crop !== null && !cropped(pdfium, doc, page, object, after.crop))
    return refuse('unsupported', 'This picture cannot be cropped')
  placeMatrix(pdfium, object, after.matrix)
  if (after.order === null) return undefined
  calls.FPDFPage_RemoveObject(page, object)
  if (after.order === 'front') calls.FPDFPage_InsertObject(page, object)
  else calls.FPDFPage_InsertObjectAtIndex(page, object, 0)
  return undefined
}

export function addPicture(pdfium: Pdfium, doc: number, page: number, change: NewPicture): Refusal | undefined {
  const { calls } = pdfium
  const object = calls.FPDFPageObj_NewImageObj(doc)
  if (!filled(pdfium, object, change.data)) {
    calls.FPDFPageObj_Destroy(object)
    return unreadable()
  }
  placeMatrix(pdfium, object, change.matrix)
  calls.FPDFPage_InsertObject(page, object)
  return undefined
}

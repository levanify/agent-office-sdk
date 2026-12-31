import { Schema } from 'effect'
import { LineId, PictureId, type PageContent, type PagePicture, type TextLine } from '../model/page-content.ts'
import { paragraphsOf } from '../model/paragraphs.ts'
import { degreesTo, type Matrix } from '@office/draw'
import type { Pdfium } from './engine.ts'
import { bounds, joined, lengthOf, reachOf, shown, toMatrix } from './matrices.ts'
import type { PdfPage } from './pages.ts'
const readLineId = Schema.decodeUnknownSync(LineId),
  readPictureId = Schema.decodeUnknownSync(PictureId)

const textKind = 1
const pictureKind = 3
const unseen = 3
const boldWeight = 600
const joinedWithin = 1.5
const wordGap = 0.15
const sameLine = 0.1

interface Piece {
  readonly object: number
  readonly text: string
  readonly font: string
  readonly size: number
  readonly color: string
  readonly bold: boolean
  readonly italic: boolean
  readonly matrix: Matrix
  readonly edges: { readonly left: number; readonly bottom: number; readonly right: number; readonly top: number }
}
interface Row {
  readonly first: Piece
  readonly last: Piece
  readonly text: string
  readonly hasSpace: boolean
  readonly objects: readonly number[]
  readonly edges: Piece['edges']
}

const hex = (value: number): string => value.toString(16).padStart(2, '0').toUpperCase()

export function colorOf(pdfium: Pdfium, object: number): string {
  const [red = 0, green = 0, blue = 0] =
    pdfium.integers(4, (at) => pdfium.calls.FPDFPageObj_GetFillColor(object, at, at + 4, at + 8, at + 12)) ?? []
  return '#' + hex(red) + hex(green) + hex(blue)
}

export function matrixOf(pdfium: Pdfium, object: number): Matrix {
  return toMatrix(pdfium.floats(6, (at) => pdfium.calls.FPDFPageObj_GetMatrix(object, at)) ?? [])
}

export function edgesOf(pdfium: Pdfium, object: number): Piece['edges'] {
  const [left = 0, bottom = 0, right = 0, top = 0] =
    pdfium.floats(4, (at) => pdfium.calls.FPDFPageObj_GetBounds(object, at, at + 4, at + 8, at + 12)) ?? []
  return { left, bottom, right, top }
}

export function wordsOf(pdfium: Pdfium, object: number, letters: number): string {
  return pdfium
    .wide((at, bytes) => pdfium.calls.FPDFTextObj_GetText(object, letters, at, bytes))
    .replaceAll('\u0002', '-')
    .replaceAll(/[\0\s]+/gu, ' ')
}

export function sizeOf(pdfium: Pdfium, object: number, [, , c, d]: Matrix): number {
  const [size = 0] = pdfium.floats(1, (at) => pdfium.calls.FPDFTextObj_GetFontSize(object, at)) ?? []
  return Math.abs(size) * lengthOf(c, d)
}

export function fontName(pdfium: Pdfium, font: number): string {
  return pdfium.narrow((at, bytes) => pdfium.calls.FPDFFont_GetBaseFontName(font, at, bytes)).replace(/^[A-Z]{6}\+/, '')
}

function pieceOf(pdfium: Pdfium, object: number, index: number, letters: number): Piece {
  const { calls } = pdfium
  const matrix = matrixOf(pdfium, object)
  const font = calls.FPDFTextObj_GetFont(object)
  const name = fontName(pdfium, font)
  const [slant = 0] = pdfium.integers(1, (at) => calls.FPDFFont_GetItalicAngle(font, at)) ?? []
  return {
    object: index,
    text: wordsOf(pdfium, object, letters),
    font: name,
    size: sizeOf(pdfium, object, matrix),
    color: colorOf(pdfium, object),
    bold: /bold|black|heavy/i.test(name) || calls.FPDFFont_GetWeight(font) >= boldWeight,
    italic: slant !== 0 || /italic|oblique/i.test(name),
    matrix,
    edges: edgesOf(pdfium, object),
  }
}

function along({ matrix: [a, b] }: Piece, x: number, y: number): number {
  const length = reachOf(a, b)
  return (x * a + y * b) / length
}

function across({ matrix: [a, b] }: Piece, x: number, y: number): number {
  const length = reachOf(a, b)
  return (y * a - x * b) / length
}

function endOf(piece: Piece, by: Piece): number {
  const { left, bottom, right, top } = piece.edges
  return Math.max(along(by, left, bottom), along(by, right, bottom), along(by, left, top), along(by, right, top))
}

function gapBetween({ first, last }: Row, next: Piece): number | undefined {
  const [, , , , e, f] = first.matrix
  const [a, b, , , x, y] = next.matrix
  const isTurned = Math.abs(across(first, a, b)) > 0.01 * lengthOf(a, b) || along(first, a, b) < 0
  if (isTurned || Math.abs(across(first, x, y) - across(first, e, f)) > sameLine * first.size) return undefined
  const gap = (along(first, x, y) - endOf(last, first)) / Math.max(0.001, first.size)
  return gap > -0.5 && gap < joinedWithin ? gap : undefined
}

const alike = (a: Piece, b: Piece): boolean =>
  a.font === b.font && a.color === b.color && Math.abs(a.size - b.size) <= 0.01 * a.size

function rowsOf(pieces: readonly Piece[]): readonly Row[] {
  const rows: Row[] = []
  for (const piece of pieces) {
    const row = rows.at(-1)
    if (piece.text.trim() === '') {
      if (row !== undefined && gapBetween(row, piece) !== undefined)
        rows[rows.length - 1] = { ...row, hasSpace: true, objects: [...row.objects, piece.object] }
      continue
    }
    const gap = row === undefined || !alike(row.first, piece) ? undefined : gapBetween(row, piece)
    if (row === undefined || gap === undefined) {
      const { object, text, edges } = piece
      rows.push({ first: piece, last: piece, text, hasSpace: false, objects: [object], edges })
      continue
    }
    const isApart = (row.hasSpace || gap > wordGap) && !row.text.endsWith(' ') && !piece.text.startsWith(' ')
    rows[rows.length - 1] = {
      first: row.first,
      last: piece,
      text: row.text + (isApart ? ' ' : '') + piece.text,
      hasSpace: false,
      objects: [...row.objects, piece.object],
      edges: {
        left: Math.min(row.edges.left, piece.edges.left),
        bottom: Math.min(row.edges.bottom, piece.edges.bottom),
        right: Math.max(row.edges.right, piece.edges.right),
        top: Math.max(row.edges.top, piece.edges.top),
      },
    }
  }
  return rows
}

const degrees = (y: number, x: number): number => Math.round(((degreesTo(x, y) + 360) % 360) * 100) / 100

export function readContent(pdfium: Pdfium, handle: number, index: number, sheet: PdfPage): PageContent {
  const { calls } = pdfium
  const view = shown(sheet)
  const number = sheet.id.split(' ')[0] ?? '0'
  const pieces: Piece[] = []
  const pictures: PagePicture[] = []
  pdfium.onPage(handle, index, (page) => {
    const letters = calls.FPDFText_LoadPage(page)
    for (let i = 0; i < calls.FPDFPage_CountObjects(page); i++) {
      const object = calls.FPDFPage_GetObject(page, i)
      const kind = calls.FPDFPageObj_GetType(object)
      if (kind === textKind && calls.FPDFTextObj_GetTextRenderMode(object) !== unseen)
        pieces.push(pieceOf(pdfium, object, i, letters))
      if (kind !== pictureKind) continue
      const matrix = matrixOf(pdfium, object)
      const placed = joined(matrix, view)
      const [a, b, c, d, e, f] = placed
      const width = lengthOf(a, b)
      const height = lengthOf(c, d)
      const [across = 0, down = 0] =
        pdfium.integers(2, (at) => calls.FPDFImageObj_GetImagePixelSize(object, at, at + 4)) ?? []
      pictures.push({
        id: readPictureId(`g_${number}x${i}`),
        box: { x: e + (a + c) / 2 - width / 2, y: f + (b + d) / 2 - height / 2, width, height },
        angle: degrees(b, a),
        pixels: { width: across, height: down },
        object: i,
        matrix,
      })
    }
    calls.FPDFText_ClosePage(letters)
  })
  const rows = rowsOf(pieces).map(({ first, text, objects, edges }) => {
    const [a, b, , , x, y] = joined(first.matrix, view)
    const { font, size, color, bold, italic } = first
    return {
      id: readLineId(`t_${number}x${first.object}`),
      text: text.trim(),
      box: bounds(view, edges),
      font,
      size: Math.round(size * sheet.unit * 100) / 100,
      color,
      bold,
      italic,
      angle: degrees(b, a),
      objects,
      base: { x, y },
    }
  })
  const heads = new Map(paragraphsOf(rows).flatMap((group) => group.map(({ id }) => [id, group[0]?.id ?? id] as const)))
  const lines = rows.map((row): TextLine => ({ ...row, paragraph: heads.get(row.id) ?? row.id }))
  return { page: sheet.id, lines, pictures }
}

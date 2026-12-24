import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Matrix } from '@office/draw'
import {
  changedContent,
  familyLike,
  type ContentStep,
  type Face,
  type LineChange,
  type NewText,
} from '../model/page-content.ts'
import type { Pdfium } from './engine.ts'
import { joined, reachOf, reversed, shown } from './matrices.ts'
import { changedPart } from './line-parts.ts'
import { colorOf, edgesOf, fontName, matrixOf, sizeOf, wordsOf } from './page-content.ts'
import type { PdfPage } from './pages.ts'
import { addPicture, changePicture, placeMatrix } from './picture-edits.ts'
import { runsOf, Spelling, type Run, type Letters } from './spelling.ts'
import { facesOf, widthOf, wrapped, type Faces } from './text-faces.ts'

const textKind = 1
const lineHeight = 1.2
const overflow = 1

interface Sheet {
  readonly pdfium: Pdfium
  readonly doc: number
  readonly page: number
  readonly letters: number
  readonly sheet: PdfPage
  readonly faces: Faces
  readonly spelling: Spelling
}

const unseenMode = 3
const plainFace = Object.freeze({ family: 'Liberation Sans', bold: false, italic: false })
const noLetters = () => refuse('unsupported', 'No available font can draw every letter of this text')
const plain = (text: string): string => text.replaceAll(/\s+/gu, ' ').trim()

function painted({ pdfium }: Sheet, object: number, color: string): void {
  const value = Number.parseInt(color.slice(1), 16)
  pdfium.calls.FPDFPageObj_SetFillColor(object, value >> 16, (value >> 8) & 255, value & 255, 255)
}

function setWords({ pdfium }: Sheet, object: number, text: string): void {
  pdfium.withText(text, (at) => pdfium.calls.FPDFText_SetText(object, at))
}

function fontsLike({ faces }: Sheet, face: Face): readonly number[] {
  const families = new Set([face.family, 'Liberation Sans', 'Liberation Serif'] as const)
  return Array.from(families, (family) => faces.of({ ...face, family }))
}

function written(place: Sheet, runs: readonly Run[], size: number, matrix: Matrix): readonly number[] {
  const { pdfium, doc } = place
  let x = 0
  const made: number[] = []
  for (const { font, text } of runs) {
    if (text.trim() !== '') {
      const object = pdfium.calls.FPDFPageObj_CreateTextObj(doc, font, size)
      setWords(place, object, text)
      placeMatrix(pdfium, object, joined([1, 0, 0, 1, x, 0], matrix))
      made.push(object)
    }
    x += Array.from(text).reduce((sum, letter) => sum + widthOf(pdfium, font, letter) * size, 0)
  }
  return made
}

function removed({ pdfium, page }: Sheet, object: number): void {
  pdfium.calls.FPDFPage_RemoveObject(page, object)
  pdfium.calls.FPDFPageObj_Destroy(object)
}

function moved({ sheet }: Sheet, matrix: Matrix, x: number, y: number): Matrix {
  const view = shown(sheet)
  return joined(joined(joined(matrix, view), [1, 0, 0, 1, x, y]), reversed(view))
}

function sized([a, b, c, d, e, f]: Matrix, by: number): Matrix {
  return [a * by, b * by, c * by, d * by, e, f]
}

function unscaled([a, b, c, d, e, f]: Matrix): Matrix {
  const across = reachOf(a, b)
  const up = reachOf(c, d)
  return [a / across, b / across, c / up, d / up, e, f]
}

function leaves({ sheet, pdfium }: Sheet, object: number): boolean {
  const { left, bottom, right, top } = edgesOf(pdfium, object)
  return (
    right > sheet.right + overflow ||
    left < sheet.left - overflow ||
    bottom < sheet.bottom - overflow ||
    top > sheet.top + overflow
  )
}

function wasInside(place: Sheet, objects: readonly number[]): boolean {
  return objects.every((object) => !leaves(place, object))
}

function likeFace(pdfium: Pdfium, object: number): Face {
  const name = fontName(pdfium, pdfium.calls.FPDFTextObj_GetFont(object))
  return {
    family: familyLike(name),
    bold: /bold|black|heavy/i.test(name),
    italic: /italic|oblique/i.test(name),
  }
}

function rewritten(
  place: Sheet,
  objects: readonly number[],
  at: number,
  text: string,
  face: Face | null,
  used: readonly number[],
): readonly number[] | Refusal {
  const { pdfium, page, spelling } = place
  const { calls } = pdfium
  const [first, ...rest] = objects
  if (first === undefined) return changedContent()
  const words = text.trimEnd()
  const own = calls.FPDFTextObj_GetFont(first)
  const fonts =
    face === null
      ? used.toSorted((a, b) => Number(b === own) - Number(a === own))
      : [...fontsLike(place, face), ...used]
  const near = fontsLike(place, face ?? likeFace(pdfium, first))
  const letters = spelling.fontsFor(page, fonts, words, [...fonts, ...near])
  if (letters === undefined) return noLetters()
  for (const extra of rest) removed(place, extra)
  const runs = runsOf(letters, words, fonts[0] ?? 0)
  if (words !== '' && runs.every(({ font }) => font === own)) {
    setWords(place, first, words)
    return [first]
  }
  const matrix = matrixOf(pdfium, first)
  const color = colorOf(pdfium, first)
  const made = written(place, runs, sizeOf(pdfium, first, matrix), unscaled(matrix))
  for (const [i, object] of made.entries()) {
    painted(place, object, color)
    calls.FPDFPage_InsertObjectAtIndex(page, object, at + i)
  }
  removed(place, first)
  return made
}

function reach({ pdfium }: Sheet, objects: readonly number[], [a, b]: Matrix): number {
  const length = reachOf(a, b)
  return Math.max(
    ...objects.flatMap((object) => {
      const { left, bottom, right, top } = edgesOf(pdfium, object)
      return [left, right].flatMap((x) => [bottom, top].map((y) => (x * a + y * b) / length))
    }),
  )
}

const allFonts = (pdfium: Pdfium, objects: readonly number[]): readonly number[] =>
  Array.from(new Set(objects.map((object) => pdfium.calls.FPDFTextObj_GetFont(object))))

function ownFonts({ pdfium }: Sheet, objects: readonly number[]): readonly number[] {
  const all = allFonts(pdfium, objects)
  const [first = 0] = all
  const name = fontName(pdfium, first)
  return all.filter((font) => fontName(pdfium, font) === name)
}

function changeWords(
  place: Sheet,
  objects: readonly number[],
  places: readonly number[],
  pieces: readonly string[],
  text: string,
  face: Face | null,
): readonly number[] | Refusal {
  const { pdfium } = place
  const part = face === null ? changedPart(pieces, text) : { from: 0, to: objects.length, text }
  const middle = objects.slice(part.from, part.to)
  const after = objects.slice(part.to)
  const [start = 0] = middle
  const matrix = matrixOf(pdfium, start)
  const [a, b] = matrix
  const length = reachOf(a, b)
  const isSpaced = (pieces[part.from] ?? '').startsWith(' ')
  const words = isSpaced ? part.text : part.text.trimStart()
  const end = reach(place, middle, matrix)
  const used = face === null ? ownFonts(place, objects) : allFonts(pdfium, objects)
  const fresh = rewritten(place, middle, places[part.from] ?? 0, words, face, used)
  if (isRefusal(fresh)) return fresh
  const [next] = after
  const [, , , , x, y] = matrix
  const from = next === undefined ? [x, y] : matrixOf(pdfium, next).slice(4)
  const by =
    fresh.length > 0
      ? reach(place, fresh, matrix) - end
      : ((x - (from[0] ?? x)) * a + (y - (from[1] ?? y)) * b) / length
  const shift: Matrix = [1, 0, 0, 1, (by * a) / length, (by * b) / length]
  for (const object of after) placeMatrix(pdfium, object, joined(matrixOf(pdfium, object), shift))
  return [...objects.slice(0, part.from), ...fresh, ...after]
}

function changeLine(
  place: Sheet,
  objects: readonly number[],
  places: readonly number[],
  { before, after }: LineChange,
): Refusal | undefined {
  const { pdfium, sheet } = place
  const { calls } = pdfium
  const [first] = objects
  if (first === undefined || objects.some((object) => calls.FPDFPageObj_GetType(object) !== textKind))
    return changedContent()
  const pieces = objects.map((object) => wordsOf(pdfium, object, place.letters))
  if (pieces.join('').replaceAll(' ', '') !== before.replaceAll(' ', '')) return changedContent()
  if (after === null) {
    for (const object of objects) removed(place, object)
    return undefined
  }
  const isInside = wasInside(place, objects)
  const matrix = matrixOf(pdfium, first)
  const ratio = after.size / sheet.unit / Math.max(0.001, sizeOf(pdfium, first, matrix))
  const target = moved(place, sized(matrix, Math.abs(ratio - 1) < 0.001 ? 1 : ratio), after.move.x, after.move.y)
  const isSame = after.face === null && plain(after.text) === plain(before)
  const words = changedPart(pieces, after.text).text.trimEnd()
  const own = ownFonts(place, objects)
  const near = fontsLike(place, likeFace(pdfium, first))
  const isOwn = after.face !== null || place.spelling.fontsFor(place.page, own, words, [...own, ...near]) !== undefined
  const face = isOwn ? after.face : likeFace(pdfium, first)
  const kept = isSame ? objects : changeWords(place, objects, places, pieces, after.text, face)
  if (isRefusal(kept)) return kept
  const shift = joined(reversed(matrix), target)
  for (const object of kept) {
    placeMatrix(pdfium, object, joined(matrixOf(pdfium, object), shift))
    if (colorOf(pdfium, object) !== after.color) painted(place, object, after.color)
  }
  return isInside && !wasInside(place, kept)
    ? refuse('invalid', 'Shorten the text or make it smaller to fit the page')
    : undefined
}

interface Manner {
  readonly fonts: readonly number[]
  readonly letters: Letters
  readonly base: { readonly x: number; readonly y: number } | undefined
  readonly stretch: number
}

function mannerOf(place: Sheet, { face, like, text }: NewText, handles: readonly number[]): Manner | Refusal {
  const { pdfium, page, sheet, spelling } = place
  const objects = (like?.objects ?? []).flatMap((index) => handles[index] ?? [])
  if (objects.length !== (like?.objects.length ?? 0)) return changedContent()
  const [first] = objects
  if (first !== undefined && pdfium.calls.FPDFPageObj_GetType(first) !== textKind) return changedContent()
  const own = face === null ? ownFonts(place, objects) : []
  const near = face ?? (first === undefined ? plainFace : likeFace(pdfium, first))
  const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] =
    first === undefined ? [] : joined(matrixOf(pdfium, first), shown(sheet))
  const base = first === undefined || like === null ? undefined : { x: e + like.move.x, y: f + like.move.y }
  const stretch = reachOf(a, b) / Math.max(0.001, reachOf(c, d))
  const nearest = fontsLike(place, near)
  for (const fonts of [own, nearest, [...nearest, ...allFonts(pdfium, objects)]]) {
    const letters = spelling.fontsFor(page, fonts, text, [...own, ...nearest])
    if (letters !== undefined && fonts.length > 0) return { fonts, letters, base, stretch }
  }
  return noLetters()
}

function addText(place: Sheet, change: NewText, handles: readonly number[]): Refusal | undefined {
  const { pdfium, page, sheet } = place
  const { calls } = pdfium
  const manner = mannerOf(place, change, handles)
  if (isRefusal(manner)) return manner
  const { fonts, letters, base, stretch } = manner
  const main = fonts.find((font) => font !== 0) ?? 0
  const size = change.size / sheet.unit
  const width = change.width / sheet.unit
  const indent = change.indent / sheet.unit
  const leading = change.leading ?? change.size * lineHeight
  const measure = (letter: string): number => widthOf(pdfium, letters.get(letter) ?? main, letter) * size * stretch
  const [ascent = 0] = pdfium.floats(1, (at) => calls.FPDFFont_GetAscent(main, size, at)) ?? []
  const top = base?.y ?? change.y + ascent * sheet.unit
  const back = reversed(shown(sheet))
  for (const [i, row] of wrapped(change.text, width, measure, indent).entries()) {
    const free = width - Array.from(row).reduce((sum, letter) => sum + measure(letter), 0)
    const start = i === 0 ? indent : 0
    const inset = change.align === 'left' ? start : change.align === 'center' ? free / 2 : free
    const x = change.x + inset * sheet.unit
    const matrix = joined([sheet.unit * stretch, 0, 0, -sheet.unit, x, top + i * leading], back)
    for (const object of written(place, runsOf(letters, row, main), size, matrix)) {
      painted(place, object, change.color)
      if (change.unseen) calls.FPDFTextObj_SetTextRenderMode(object, unseenMode)
      calls.FPDFPage_InsertObject(page, object)
      if (leaves(place, object)) return refuse('invalid', 'Keep the text on the page')
    }
  }
  return undefined
}

function changePage(place: Sheet, edits: ContentStep['edits']): Refusal | undefined {
  const { pdfium, doc, page } = place
  const { calls } = pdfium
  const count = calls.FPDFPage_CountObjects(page)
  const handles = Array.from({ length: count }, (_, i) => calls.FPDFPage_GetObject(page, i))
  const used = new Set<number>()
  for (const edit of edits) {
    const wanted = edit.kind === 'line' ? edit.objects : edit.kind === 'picture' ? [edit.object] : []
    const objects = wanted.flatMap((index) => handles[index] ?? [])
    if (objects.length !== wanted.length) return changedContent()
    if (objects.some((object) => used.has(object))) return refuse('invalid', 'Change each line or picture once')
    for (const object of objects) used.add(object)
    const [first = 0] = objects
    const now = new Map(
      Array.from({ length: calls.FPDFPage_CountObjects(page) }, (_, i) => [calls.FPDFPage_GetObject(page, i), i]),
    )
    const places = objects.map((object) => now.get(object) ?? 0)
    const problem =
      edit.kind === 'line'
        ? changeLine(place, objects, places, edit)
        : edit.kind === 'picture'
          ? changePicture(pdfium, doc, page, first, edit)
          : edit.kind === 'text'
            ? addText(place, edit, handles)
            : addPicture(pdfium, doc, page, edit)
    if (problem !== undefined) return problem
  }
  return calls.FPDFPage_GenerateContent(page) ? undefined : refuse('unsupported', 'This page cannot save the change')
}

export function changeContent(
  pdfium: Pdfium,
  doc: number,
  pages: readonly PdfPage[],
  { edits }: ContentStep,
): Refusal | undefined {
  const faces = facesOf(pdfium, doc)
  const spelling = new Spelling(pdfium, doc)
  try {
    for (const id of new Set(edits.map((edit) => edit.page))) {
      const index = pages.findIndex((page) => page.id === id)
      const sheet = pages[index]
      if (sheet === undefined) return refuse('deleted', 'That page is no longer in the PDF')
      const problem = pdfium.onPage(doc, index, (page) => {
        const letters = pdfium.calls.FPDFText_LoadPage(page)
        const found = changePage(
          { pdfium, doc, page, letters, sheet, faces, spelling },
          edits.filter((edit) => edit.page === id),
        )
        pdfium.calls.FPDFText_ClosePage(letters)
        return found
      })
      if (problem !== undefined) return problem
    }
    return undefined
  } finally {
    faces.close()
  }
}

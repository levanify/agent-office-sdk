import { Result } from 'effect'
import { readAs } from '@office/core'
import type { FontBook } from '@office/draw'
import { BlockId, documentPages, type DocReader } from '@office/doc'

const edge = 24,
  gap = 16
export function screenPlace(
  doc: DocReader,
  fonts: FontBook,
  block: string,
  offset: number,
  zoom: number,
): { readonly x: number; readonly y: number; readonly page: number } | undefined {
  const scroller = document.querySelector('.ao-doc-scroll'),
    id = readAs(BlockId, block)
  if (scroller === null || Result.isFailure(id)) return undefined
  const pages = documentPages(doc, fonts),
    caret = pages.caretAt({ block: id.success, offset }),
    scale = (zoom * 96) / 72,
    room = scroller.getBoundingClientRect()
  if (caret === undefined) return undefined
  let top = edge
  for (let i = 0; i < caret.page; i++) top += (pages.sizeOf(i)?.height ?? 0) * scale + gap
  const left = (scroller.scrollWidth - (pages.sizeOf(caret.page)?.width ?? 0) * scale) / 2
  return {
    x: room.x + left + caret.x * scale - scroller.scrollLeft,
    y: room.y + top + (caret.top + caret.height / 2) * scale - scroller.scrollTop,
    page: caret.page,
  }
}

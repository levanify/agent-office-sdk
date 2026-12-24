import { usePart } from '@office/draw/editor'
import { useState, type CSSProperties, type PointerEvent, type ReactNode } from 'react'
import { familyLike } from '../model/page-content.ts'
import { draftOf, type Desk, type Point, type TextDraft } from './desk.ts'
import { pagePoint } from './letters-layer.tsx'
import type { Line, Sheet } from './page-reads.ts'

interface Props {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
  readonly scale: number
}
const lineHeight = 1.2
const families: Readonly<Record<string, string>> = Object.freeze({
  'Liberation Sans': '"Liberation Sans", Arial, Helvetica, sans-serif',
  'Liberation Serif': '"Liberation Serif", "Times New Roman", Times, serif',
  'Liberation Mono': '"Liberation Mono", "Courier New", monospace',
  Carlito: 'Carlito, Calibri, sans-serif',
  Caladea: 'Caladea, Cambria, serif',
})

export function draftLook(draft: TextDraft, scale: number): CSSProperties {
  const { line, font, size, color, bold, italic, align, x, y, width, text } = draft
  const family = font ?? (line === undefined ? 'Liberation Sans' : familyLike(line.font))
  const lift = line === undefined ? 0 : (size * lineHeight - line.box.height) / 2
  const isLonger = line !== undefined && text.length > line.text.length
  return {
    left: x * scale,
    top: (y - lift) * scale,
    minWidth: width * scale,
    width: line === undefined ? width * scale : undefined,
    maxWidth: isLonger ? undefined : Math.max(width * 1.5, size * 4) * scale,
    fontFamily: families[family],
    fontSize: size * scale,
    lineHeight,
    color,
    fontWeight: bold ? 700 : 400,
    fontStyle: italic ? 'italic' : 'normal',
    textAlign: align,
  }
}

export function DraftField({ desk, scale }: Pick<Props, 'desk' | 'scale'>): ReactNode {
  const { draft, write } = desk
  if (draft === undefined) return null
  const { line, text } = draft
  return (
    <textarea
      autoFocus
      className="pdf-writing"
      aria-label={line === undefined ? 'New text' : 'Text on the page'}
      spellCheck={false}
      rows={1}
      value={text}
      style={draftLook(draft, scale)}
      onPointerDown={(event) => event.stopPropagation()}
      onChange={(event) => {
        const next = event.currentTarget.value
        write({ ...draft, text: line === undefined ? next : next.replaceAll('\n', ' ') })
      }}
      onKeyDown={(event) => {
        event.stopPropagation()
        if (event.key === 'Escape') write(undefined)
        if (event.key !== 'Enter' || (line === undefined && !event.metaKey && !event.ctrlKey)) return
        event.preventDefault()
        desk.finish()
      }}
    />
  )
}

function LineBox({
  desk,
  page,
  sheet,
  line,
  revision,
}: Omit<Props, 'scale'> & { readonly line: Line; readonly revision: number }): ReactNode {
  const [drag, pull] = useState<{ readonly from: Point; readonly by: Point }>()
  const { box, text } = line
  const at = (event: PointerEvent<HTMLElement>): Point =>
    pagePoint(event, sheet, event.currentTarget.closest('.pdf-sheet') ?? undefined)
  return (
    <button
      type="button"
      className="pdf-line"
      aria-label={`Edit text: ${text}`}
      style={{
        left: `${((box.x + (drag?.by.x ?? 0)) * 100) / sheet.width}%`,
        top: `${((box.y + (drag?.by.y ?? 0)) * 100) / sheet.height}%`,
        width: `${(box.width * 100) / sheet.width}%`,
        height: `${(box.height * 100) / sheet.height}%`,
      }}
      onPointerDown={(event) => {
        if (event.button !== 0) return
        event.currentTarget.setPointerCapture(event.pointerId)
        pull({ from: at(event), by: { x: 0, y: 0 } })
      }}
      onPointerMove={(event) => {
        if (drag === undefined) return
        const point = at(event)
        const by = { x: point.x - drag.from.x, y: point.y - drag.from.y }
        if (Math.hypot(by.x, by.y) > 2 || drag.by.x !== 0) pull({ from: drag.from, by })
      }}
      onPointerCancel={() => pull(undefined)}
      onClick={() => {
        const by = drag?.by ?? { x: 0, y: 0 }
        pull(undefined)
        const draft = draftOf(page, revision, line)
        desk.finish({ ...draft, x: draft.x + by.x, y: draft.y + by.y })
      }}
    />
  )
}

export function TextLayer({ desk, page, sheet }: Omit<Props, 'scale'>): ReactNode {
  const { reads, draft } = desk
  const key = String(page)
  const { value, revision = 0 } = usePart(reads.contents, key, () => reads.contents.read(key))
  return value?.lines
    .filter(({ id }) => draft?.line?.id !== id || draft.page !== page)
    .map((line) => <LineBox key={line.id} desk={desk} page={page} sheet={sheet} line={line} revision={revision} />)
}

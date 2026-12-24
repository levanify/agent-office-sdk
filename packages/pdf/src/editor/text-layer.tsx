import { usePart } from '@office/draw/editor'
import { useState, type CSSProperties, type PointerEvent, type ReactNode } from 'react'
import { familyLike } from '../model/page-content.ts'
import { draftOf, wraps, type Desk, type Point, type TextDraft } from './desk.ts'
import { pagePoint } from './letters-layer.tsx'
import type { Block, Sheet } from './page-reads.ts'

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
  const [first] = line?.rows ?? []
  const last = line?.rows.at(-1)
  const gaps = (line?.rows.length ?? 1) - 1
  const leading =
    first === undefined || last === undefined || gaps === 0
      ? lineHeight
      : (last.box.y + last.box.height - first.box.y - first.box.height) / gaps / first.size
  const lift = first === undefined ? 0 : (size * leading - first.box.height) / 2
  const isLonger = line !== undefined && text.length > line.text.length
  return {
    left: x * scale,
    top: (y - lift) * scale,
    minWidth: width * scale,
    width: wraps(draft) ? width * scale : undefined,
    maxWidth: isLonger || wraps(draft) ? undefined : Math.max(width * 1.5, size * 4) * scale,
    fontFamily: families[family],
    fontSize: size * scale,
    lineHeight: leading,
    color,
    fontWeight: bold ? 700 : 400,
    fontStyle: italic ? 'italic' : 'normal',
    textAlign: align,
  }
}

function WidthGrip({
  draft,
  scale,
  write,
}: {
  readonly draft: TextDraft
  readonly scale: number
  readonly write: (draft: TextDraft) => void
}): ReactNode {
  const [from, hold] = useState<{ readonly x: number; readonly width: number }>()
  const widen = (width: number): void => write({ ...draft, width: Math.max(draft.size * 2, width) })
  return (
    <button
      type="button"
      className="pdf-grip pdf-width"
      aria-label="Text width"
      title="Drag to change the width"
      style={{ left: (draft.x + draft.width) * scale, top: draft.y * scale }}
      onKeyDown={(event) => {
        const by = event.key === 'ArrowRight' ? 5 : event.key === 'ArrowLeft' ? -5 : 0
        if (by === 0) return
        event.preventDefault()
        event.stopPropagation()
        widen(draft.width + by)
      }}
      onPointerDown={(event) => {
        event.stopPropagation()
        event.currentTarget.setPointerCapture(event.pointerId)
        hold({ x: event.clientX, width: draft.width })
      }}
      onPointerMove={(event) => {
        if (from !== undefined) widen(from.width + (event.clientX - from.x) / scale)
      }}
      onPointerUp={() => hold(undefined)}
      onPointerCancel={() => hold(undefined)}
    />
  )
}

export function DraftField({ desk, scale }: Pick<Props, 'desk' | 'scale'>): ReactNode {
  const { draft, write } = desk
  if (draft === undefined) return null
  const { line, text } = draft
  return (
    <>
      <textarea
        autoFocus
        className="pdf-writing"
        data-wraps={wraps(draft)}
        aria-label={line === undefined ? 'New text' : 'Text on the page'}
        spellCheck={false}
        rows={1}
        value={text}
        style={draftLook(draft, scale)}
        onPointerDown={(event) => event.stopPropagation()}
        onChange={(event) => {
          const next = event.currentTarget.value
          write({ ...draft, text: wraps(draft) ? next : next.replaceAll('\n', ' ') })
        }}
        onKeyDown={(event) => {
          event.stopPropagation()
          if (event.key === 'Escape') write(undefined)
          if (event.key !== 'Enter' || (wraps(draft) && !event.metaKey && !event.ctrlKey)) return
          event.preventDefault()
          desk.finish()
        }}
      />
      {wraps(draft) ? <WidthGrip draft={draft} scale={scale} write={write} /> : null}
    </>
  )
}

function LineBox({
  desk,
  page,
  sheet,
  line,
  revision,
}: Omit<Props, 'scale'> & { readonly line: Block; readonly revision: number }): ReactNode {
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

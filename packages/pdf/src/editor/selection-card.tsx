import { Colours, IconPress, openLink, Press, usePart } from '@office/draw/editor'
import { putOnClipboard, beginWith } from '@office/draw/editor/effect'
import type { CSSProperties, ReactNode } from 'react'
import { canEdit, send, type Desk, type Point } from './desk.ts'
import { boxesIn, runsIn, textIn } from './letter-range.ts'
import type { Sheet } from './page-reads.ts'

export function copyLetters({ reads, chosen, report }: Desk): void {
  if (chosen?.kind !== 'letters') return
  const text = textIn(reads.letters.read(String(chosen.page)).value ?? [], chosen.range)
  const safe = text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('\n', '<br>')
  beginWith(
    putOnClipboard({ text, html: safe }),
    () => undefined,
    () => report('The browser did not allow copying.'),
  )
}

function placed({ x, y }: Point, { width, height }: Pick<Sheet, 'width' | 'height'>): CSSProperties {
  return { left: `${Math.min(70, (x / width) * 100)}%`, top: `${(y / height) * 100}%` }
}

function LettersCard({ desk, page }: { readonly desk: Desk; readonly page: number }): ReactNode {
  const { chosen, choose, markColor } = desk
  if (chosen?.kind !== 'letters') return null
  const rows = desk.reads.letters.read(String(page)).value ?? []
  const mark = (edit: 'highlight' | 'underline' | 'strike'): void => {
    const { revision } = desk.host.view()
    const look = edit === 'highlight' ? { color: markColor } : { style: { color: '#C62828', thickness: 1 } }
    const steps = runsIn(rows, chosen.range).map((letters) => ({ edit, revision, page, letters, ...look }))
    if (steps.length > 0 && send(desk, 'Mark text in a PDF', steps)) choose(undefined)
  }
  return (
    <>
      <IconPress says="Copy text" icon="duplicate" onPress={() => copyLetters(desk)} />
      {canEdit(desk, 'highlight') ? (
        <IconPress says="Highlight" icon="highlighter" onPress={() => mark('highlight')} />
      ) : null}
      {canEdit(desk, 'underline') ? (
        <IconPress says="Underline" icon="underline" onPress={() => mark('underline')} />
      ) : null}
      {canEdit(desk, 'strike') ? (
        <IconPress says="Strike through" icon="strike" onPress={() => mark('strike')} />
      ) : null}
    </>
  )
}

function WebCard({
  desk: { reads },
  page,
  address,
}: {
  readonly desk: Desk
  readonly page: number
  readonly address: string
}): ReactNode {
  const key = String(page)
  const { value: links = [] } = usePart(reads.links, key, () => reads.links.read(key))
  if (links.every(({ url }) => url !== address)) return null
  return <Press says={`Open ${address}`} icon="link" onPress={() => openLink(address)} />
}

export function SelectionCard({
  desk,
  page,
  sheet,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
}): ReactNode {
  const { chosen, choose, reads } = desk
  const key = String(page)
  const { value: rows = [] } = usePart(reads.letters, key, () => reads.letters.read(key))
  if (chosen === undefined || chosen.page !== page || chosen.kind === 'picture') return null
  const last = chosen.kind === 'letters' ? boxesIn(rows, chosen.range).at(-1) : undefined
  if (chosen.kind === 'letters' && last === undefined) return null
  const at = chosen.kind === 'letters' ? { x: last?.x ?? 0, y: (last?.y ?? 0) + (last?.height ?? 0) } : chosen.at
  return (
    <div className="pdf-card" role="toolbar" aria-label="Selected on the page" style={placed(at, sheet)}>
      {chosen.kind === 'letters' ? <LettersCard desk={desk} page={page} /> : null}
      {chosen.kind === 'web' ? <WebCard desk={desk} page={page} address={chosen.address} /> : null}
      {chosen.kind === 'mark' && canEdit(desk, 'removeAnnotation') ? (
        <Press
          says="Remove"
          icon="bin"
          onPress={() => {
            const { revision } = desk.host.view()
            if (send(desk, 'Remove a PDF mark', [{ edit: 'removeAnnotation', revision, id: chosen.id }]))
              choose(undefined)
          }}
        />
      ) : null}
    </div>
  )
}

export function MarkColour({
  value,
  change,
}: {
  readonly value: string
  readonly change: (color: string) => void
}): ReactNode {
  return (
    <Colours says="Highlight colour" icon="highlighter" value={value} onChoose={(color) => change(color ?? value)} />
  )
}

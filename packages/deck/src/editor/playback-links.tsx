import { useId, type ReactNode } from 'react'
import { matrixOf, mayOpen, type Frame, type Instruction } from '@office/draw'
import { usePart } from '@office/draw/editor'
import type { PlacedShape } from '../layout/placed-shape.ts'
import type { DeckView } from './deck-view.ts'

type Activate = (number: number) => void

function target(id: string, frame: Frame, to: string, follow: Activate): ReactNode {
  const number = /^#([1-9]\d*)$/.exec(to)?.[1]
  if (number === undefined && !mayOpen(to)) return null
  const { x, y, width, height } = frame
  return (
    <a
      key={id}
      role="link"
      tabIndex={0}
      aria-label={number === undefined ? to : 'Go to slide ' + number}
      href={to}
      target={number === undefined ? '_blank' : undefined}
      rel="noopener noreferrer"
      onKeyDown={(event) => {
        if (event.key === 'Enter') event.stopPropagation()
      }}
      onClick={(event) => {
        event.stopPropagation()
        if (number !== undefined) {
          event.preventDefault()
          follow(Number(number))
        }
      }}
    >
      <rect x={x} y={y} width={width} height={height} fill="transparent" pointerEvents="all" cursor="pointer" />
    </a>
  )
}

function active(list: readonly Instruction[], prefix: string, follow: Activate): ReactNode[] {
  const links: ReactNode[] = []
  for (const [index, item] of list.entries()) {
    const key = prefix + '-' + index
    if (item.kind === 'link') links.push(target(key, item.frame, item.to, follow))
    else if (item.kind === 'group' || item.kind === 'clip') {
      const children = active(item.inside, key, follow)
      if (children.length === 0) continue
      links.push(
        item.kind === 'group' ? (
          <g key={key} transform={`matrix(${item.matrix.join(' ')})`}>
            {children}
          </g>
        ) : (
          <g key={key}>
            <clipPath id={key}>
              <path d={item.path} clipRule={item.evenOdd === true ? 'evenodd' : 'nonzero'} />
            </clipPath>
            <g clipPath={`url(#${key})`}>{children}</g>
          </g>
        ),
      )
    }
  }
  return links
}
function hitAreas(shape: PlacedShape, prefix: string, follow: Activate): ReactNode[] {
  const { instructions, position } = shape,
    whole = instructions.at(-1)
  if (whole?.kind !== 'link') return active(instructions, prefix, follow)
  const { width, height } = position
  return [
    <g key={prefix} transform={`matrix(${matrixOf(position).join(' ')})`}>
      {target(prefix, { x: 0, y: 0, width, height }, whole.to, follow)}
    </g>,
    ...active(instructions.slice(0, -1), prefix, follow),
  ]
}

export function PlaybackLinks({ view, slide }: { readonly view: DeckView; readonly slide: string }): ReactNode {
  const prefix = useId()
  const page = usePart(view.followers, 'frame', () => {
    const entry = view.deck.slides.find((s) => s.id === slide)
    return entry === undefined ? undefined : view.shown.page(entry)
  })
  const bounds = usePart(view.followers, 'frame', () => `0 0 ${view.deck.size.width} ${view.deck.size.height}`)
  if (page === undefined) return null
  const follow = (number: number): void => {
    const current = view.deck.slides.find((s) => s.id === slide),
      next = view.deck.slides[number - 1]
    if (current !== undefined && view.shown.page(current) === page && next !== undefined) view.present(next.id)
  }
  const links = [...page.drawn.behind, ...page.drawn.shapes].flatMap((shape, i) =>
    hitAreas(shape, prefix + '-' + i, follow),
  )
  return links.length === 0 ? null : (
    <svg
      role="group"
      aria-label="Slide links"
      viewBox={bounds}
      style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', pointerEvents: 'none' }}
    >
      {links}
    </svg>
  )
}

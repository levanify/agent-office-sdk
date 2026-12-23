import type { BuildPlayback } from './build-playback.ts'
import { navigationFor, type Navigation, type NavigationAction } from '../model/navigation.ts'
import { everyShape } from '../model/shape-tree.ts'
import { useId, type ReactNode } from 'react'
import { matrixOf, mayOpen, type Frame, type Instruction } from '@office/draw'
import { Lifetime, usePart, useRead } from '@office/draw/editor'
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
type Follow = (action: NavigationAction) => void

function title(action: NavigationAction): string {
  if ('return' in action) return 'Return to previous slide'
  if ('sequence' in action) return 'Play slides ' + action.sequence.map((s) => s.slice(6)).join(', ')
  return 'Go to slide ' + action.slide.slice(6)
}
function hitAreas(
  shape: PlacedShape,
  prefix: string,
  follow: Follow,
  actions?: Navigation,
  trigger?: { readonly name: string; readonly start: () => void },
): ReactNode[] {
  const { instructions, position } = shape,
    whole = instructions.at(-1)
  const link = whole?.kind === 'link' ? whole : undefined
  const go = (number: number) => follow({ slide: 'Slide ' + number })
  const inside = active(link === undefined ? instructions : instructions.slice(0, -1), prefix, go)
  const click = actions?.click,
    hover = actions?.hover
  if (link === undefined && click === undefined && hover === undefined && trigger === undefined) return inside
  const { width, height } = position
  const action = click ?? hover
  const area =
    link !== undefined && click === undefined ? (
      target(prefix, { x: 0, y: 0, width, height }, link.to, go)
    ) : trigger !== undefined && click === undefined ? (
      <g
        role="button"
        tabIndex={0}
        aria-label={'Play path from ' + trigger.name}
        onKeyDown={(event) => {
          if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault()
            event.stopPropagation()
            trigger.start()
          }
        }}
        onClick={(event) => {
          event.stopPropagation()
          trigger.start()
        }}
      >
        <rect width={width} height={height} fill="transparent" pointerEvents="all" cursor="pointer" />
      </g>
    ) : action === undefined ? null : (
      <g
        role="link"
        tabIndex={0}
        aria-label={title(action) + (click === undefined ? ' on hover' : '')}
        onKeyDown={(event) => {
          if (event.key === 'Enter') {
            event.preventDefault()
            event.stopPropagation()
            follow(action)
          }
        }}
        onClick={(event) => {
          event.stopPropagation()
          if (click !== undefined) follow(click)
        }}
      >
        <rect width={width} height={height} fill="transparent" pointerEvents="all" cursor="pointer" />
      </g>
    )
  const wait = new Lifetime()
  let leave: (() => void) | undefined
  const cancel = (): void => {
    leave?.()
    leave = undefined
  }
  return [
    <g
      key={prefix}
      ref={() => wait.close}
      onPointerMove={(event) => {
        if (hover !== undefined && event.pointerType === 'mouse' && event.buttons === 0 && leave === undefined)
          leave = wait.after(180, () => follow(hover))
      }}
      onPointerDown={cancel}
      onPointerLeave={cancel}
    >
      <g transform={`matrix(${matrixOf(position).join(' ')})`}>{area}</g>
      {inside}
    </g>,
  ]
}

export function PlaybackLinks({
  view,
  slide,
  follow,
  clock,
}: {
  readonly view: DeckView
  readonly slide: string
  readonly clock?: BuildPlayback
  readonly follow: Follow
}): ReactNode {
  const prefix = useId()
  const page = usePart(view.followers, 'frame', () => {
    const entry = view.deck.slides.find((s) => s.id === slide)
    return entry === undefined ? undefined : view.shown.page(entry)
  })
  const placements = usePart(clock?.followers ?? view.followers, 'frame', () =>
    page === undefined ? undefined : clock?.frame(page).placements,
  )
  const bounds = usePart(view.followers, 'frame', () => `0 0 ${view.deck.size.width} ${view.deck.size.height}`)
  const { entry, actions } = useRead(view.host, ({ reader }) => {
    const entry = reader.slides.find((s) => s.id === slide),
      shapes = everyShape(entry === undefined ? undefined : reader.tree(entry.path))
    const actions = new Map(
      shapes.map(({ id, element, groups }) => {
        const found =
          navigationFor(reader, element).navigation ??
          groups
            .toReversed()
            .map((group) => navigationFor(reader, group).navigation)
            .find((n) => n !== undefined)
        return [id, found] as const
      }),
    )
    return { entry, actions }
  })
  if (page === undefined || entry === undefined) return null
  const run: Follow = (action) => {
    if (view.presenting === slide && view.shown.page(entry) === page) follow(action)
  }
  const links = [
    ...page.drawn.behind.flatMap((shape, i) => hitAreas(shape, prefix + '-background-' + i, run)),
    ...page.drawn.shapes.flatMap((shape, i): ReactNode[] => {
      const transform = shape.id === undefined ? undefined : placements?.get(shape.id)
      if (transform?.opacity === 0) return []
      const key = prefix + '-' + i
      const start = shape.id === undefined ? undefined : clock?.trigger(shape.id)
      const trigger =
        start === undefined
          ? undefined
          : { name: page.spots.find((s) => s.id === shape.id)?.name ?? shape.place, start }
      const areas = hitAreas(shape, key, run, shape.id === undefined ? undefined : actions.get(shape.id), trigger)
      return transform === undefined || areas.length === 0
        ? areas
        : [
            <g key={key} transform={`matrix(${transform.matrix.join(' ')})`}>
              {areas}
            </g>,
          ]
    }),
  ]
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

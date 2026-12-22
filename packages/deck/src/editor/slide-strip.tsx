import type { KeyboardEvent, ReactNode } from 'react'
import { Icon, isApple, usePart } from '@office/draw/editor'
import { setSection } from './raw-edits.ts'
import { run } from './commands.ts'
import type { DeckView } from './deck-view.ts'
import { matches } from './slide-keys.ts'
import { pictureWidth, type StripRow } from './strip-list.ts'

interface Open {
  readonly view: DeckView
}
type SlideRow = Extract<StripRow, { readonly kind: 'slide' }>
function Slide({
  view,
  row,
  high,
  id,
}: Open & { readonly row: SlideRow; readonly high: number; readonly id: string }): ReactNode {
  const { strip, list } = view
  return (
    <div
      id={`${id}-${row.id}`}
      role="option"
      aria-selected={row.chosen}
      aria-label={`Slide ${row.number}${row.hidden ? ', left out when presenting' : ''}`}
      className="ao-strip-slide"
      data-shown={row.shown ? 'yes' : undefined}
      data-hidden={row.hidden ? 'yes' : undefined}
      style={{ top: row.top, height: row.height }}
      onPointerDown={(event) => {
        list.press(row.id, event)
      }}
      onDoubleClick={() => {
        view.takeKeys()
      }}
      onContextMenu={(event) => {
        event.preventDefault()
        view.openMenu({ of: 'slide', x: event.clientX, y: event.clientY })
      }}
    >
      <span className="ao-strip-number">
        {row.number}
        {row.marked ? (
          <i title="A linked number has changed">
            <Icon name="warning" />
          </i>
        ) : null}
      </span>
      <canvas
        key={row.id}
        ref={strip.picture(row.id)}
        className="ao-strip-picture"
        style={{ width: pictureWidth, height: high }}
        aria-hidden="true"
      />
      {row.people.length === 0 ? null : (
        <span className="ao-strip-people">
          {row.people.map((p) => (
            <i key={`${p.name} ${p.colour}`} style={{ background: p.colour }} title={`${p.name} is here`}>
              {p.name.slice(0, 1).toUpperCase()}
            </i>
          ))}
        </span>
      )}
    </div>
  )
}
function Heading({ view, row }: Open & { readonly row: Extract<StripRow, { readonly kind: 'section' }> }): ReactNode {
  const members = (): readonly string[] =>
    view.deck.slides.filter((slide) => slide.section === row.id).map((slide) => slide.id)
  const move = (direction: 'up' | 'down'): void => {
    const { deck } = view,
      index = deck.sections.findIndex((s) => s.id === row.id)
    const target = deck.sections[index + (direction === 'up' ? -1 : 1)]
    if (!target || index < 0) return
    const member = deck.slides.find((s) => s.section === target.id)
    if (member)
      view.edit(
        [setSection(members(), { where: direction === 'up' ? { before: member.id } : { after: member.id } })],
        'Move a section ' + direction,
      )
  }
  const flip = (): void => {
    if (view.canEdit)
      view.edit(
        [setSection(members(), { collapsed: !row.collapsed })],
        row.collapsed ? 'Expand a section' : 'Collapse a section',
      )
    else view.list.localFold(row.id, !row.collapsed)
  }
  return (
    <div
      role="group"
      aria-label={row.name}
      className="ao-strip-section"
      style={{ top: row.top, height: row.height }}
      onKeyDown={(event) => {
        event.stopPropagation()
      }}
    >
      <button
        type="button"
        aria-expanded={!row.collapsed}
        aria-label={(row.collapsed ? 'Expand ' : 'Collapse ') + row.name}
        title={row.name}
        onClick={flip}
      >
        {row.collapsed ? '▸' : '▾'} {row.name}
      </button>
      {row.editor ? (
        <>
          <button
            type="button"
            aria-label={'Move ' + row.name + ' up'}
            disabled={!row.canMoveUp}
            onClick={() => {
              move('up')
            }}
          >
            ↑
          </button>
          <button
            type="button"
            aria-label={'Move ' + row.name + ' down'}
            disabled={!row.canMoveDown}
            onClick={() => {
              move('down')
            }}
          >
            ↓
          </button>
        </>
      ) : null}
    </div>
  )
}
export function SlideStrip({ view, id }: Open & { readonly id: string }): ReactNode {
  const { rows, tall, pictureHeight, dropAt, count } = usePart(view.followers, 'strip', () => view.list.shown),
    slide = usePart(view.followers, 'state', () => view.choice.slide),
    { list } = view,
    { room, tell } = list
  const keys = (event: KeyboardEvent): void => {
    const apple = isApple(),
      mod = apple ? event.metaKey : event.ctrlKey,
      take = (go: () => void): void => {
        event.preventDefault()
        event.stopPropagation()
        go()
      }
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      const by = event.key === 'ArrowDown' ? 1 : -1
      take(() => {
        if ((mod || event.altKey) && view.canEdit) list.moveBy(by)
        else list.step(by, event.shiftKey)
      })
      return
    }
    switch (event.key) {
      case 'Home':
        take(() => {
          view.turnSlide(-count)
        })
        return
      case 'End':
        take(() => {
          view.turnSlide(count)
        })
        return
      case 'PageDown':
        take(() => {
          view.turnSlide(5)
        })
        return
      case 'PageUp':
        take(() => {
          view.turnSlide(-5)
        })
        return
      case 'Delete':
      case 'Backspace':
        take(() => {
          run(view, 'deleteSlide')
        })
        return
      case 'Enter':
        if (!mod) {
          take(() => {
            run(view, 'newSlide')
          })
          return
        }
        break
      case 'Escape':
      case 'ArrowRight':
        take(view.takeKeys)
        return
    }
    if (matches('Mod+D', event, apple))
      take(() => {
        run(view, 'copySlide')
      })
    else if (matches('Mod+A', event, apple)) take(list.all)
    else if (matches('Mod+Z', event, apple))
      take(() => {
        run(view, 'undo')
      })
    else if (matches('Mod+Shift+Z', event, apple) || matches('Mod+Y', event, apple))
      take(() => {
        run(view, 'redo')
      })
    else if (matches('Mod+F', event, apple))
      take(() => {
        run(view, 'find')
      })
    else if (matches('Mod+Enter', event, apple))
      take(() => {
        run(view, 'present')
      })
    else if (matches('Mod+M', event, apple))
      take(() => {
        run(view, 'newSlide')
      })
  }
  return (
    <div
      ref={room}
      data-round="bar"
      className="ao-strip"
      role="listbox"
      aria-label="Slides"
      aria-multiselectable="true"
      tabIndex={0}
      aria-activedescendant={
        rows.some((row) => row.kind === 'slide' && row.id === slide) ? `${id}-${slide}` : undefined
      }
      onScroll={tell}
      onKeyDown={keys}
    >
      <div className="ao-strip-tall" style={{ height: tall + 8 }}>
        {rows.map((row) =>
          row.kind === 'section' ? (
            <Heading key={`s ${row.id}`} view={view} row={row} />
          ) : (
            <Slide key={row.id} view={view} row={row} high={pictureHeight} id={id} />
          ),
        )}
        {dropAt === undefined ? null : <div className="ao-strip-drop" style={{ top: dropAt - 8 }} />}
      </div>
    </div>
  )
}

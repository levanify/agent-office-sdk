import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { Icon, IconPress, isOffline, Menu, OfflineWord, usePart, usePartOfFile } from '@office/draw/editor'
import { isRefusal } from '@office/core'
import { read } from '../read/read-part.ts'
import type { StatisticsScope } from '../read/statistics.ts'
import { run } from './commands.ts'
import type { Open } from './panel-fields.tsx'
import { UnmarkedTyping } from './unmarked-typing.tsx'

const many = (count: number, one: string, more: string): string =>
  `${new Intl.NumberFormat('en').format(count)} ${count === 1 ? one : more}`
function Mode({ view }: Open): ReactNode {
  const notice = usePart(view.followers, 'state', () => view.notice),
    offline = usePartOfFile(view.host, isOffline),
    sending = usePartOfFile(view.host, (v) => v.waiting),
    unfinished = usePartOfFile(view.host, (v) => v.unfinished)
  if (notice !== undefined)
    return (
      <span className="ao-status-word ao-notice" role="status">
        {notice}
      </span>
    )
  if (offline) return <OfflineWord waiting={sending} />
  return <span className="ao-status-word">{sending > 0 || unfinished > 0 ? 'Saving' : 'Ready'}</span>
}
function PageNumber({ view }: Open): ReactNode {
  const now = usePart(view.followers, 'frame', () => view.pageNow + 1),
    count = usePart(view.followers, 'frame', () => view.pageCount),
    done = usePart(view.followers, 'frame', () => view.laidOut),
    [typed, setTyped] = useState<string>()
  const go = (): void => {
    const page = Number(typed)
    setTyped(undefined)
    if (Number.isInteger(page) && page > 0) {
      view.goToPage(page)
      view.takeKeys()
    }
  }
  const keys = (event: KeyboardEvent<HTMLInputElement>): void => {
    if (event.key === 'Enter') {
      event.preventDefault()
      go()
    } else if (event.key === 'Escape') {
      setTyped(undefined)
      view.takeKeys()
    }
  }
  return (
    <label className="ao-page-number">
      Page{' '}
      <input
        className="ao-input"
        aria-label="Go to page"
        inputMode="numeric"
        value={typed ?? String(now)}
        onFocus={(event) => {
          event.currentTarget.select()
        }}
        onChange={(event) => {
          setTyped(event.currentTarget.value)
        }}
        onKeyDown={keys}
        onBlur={() => {
          setTyped(undefined)
        }}
      />{' '}
      of {count}
      {done ? '' : ', counting'}
    </label>
  )
}
function WordCount({ view }: Open): ReactNode {
  const empty = usePart(view.followers, 'state', () => view.writing.writer.nothingChosen)
  const show = (query: StatisticsScope): void => {
    const boundaries = {
      characters: new Intl.Segmenter(undefined, { granularity: 'grapheme' }),
      words: new Intl.Segmenter(undefined, { granularity: 'word' }),
    }
    const { reader, role } = view.host.view(),
      result = read(reader, { what: 'statistics', query, role, boundaries })
    if (isRefusal(result)) {
      view.say(result.message)
      return
    }
    if (result.statistics === undefined) return
    const { words, characters, withoutSpaces } = result.statistics
    view.say(
      `${many(words, 'word', 'words')} · ${many(characters, 'character', 'characters')} · ${many(withoutSpaces, 'character', 'characters')} without spaces`,
    )
  }
  const selection = (): void => {
    const { from, to } = view.writing.writer.over
    show({ scope: 'selection', from: { at: from.block, offset: from.at }, to: { at: to.block, offset: to.at } })
  }
  return (
    <Menu
      says="Word count"
      shown="Words"
      items={[
        { says: 'Selection', off: empty, onPress: selection },
        {
          says: 'Document without notes',
          onPress: () => {
            show({ scope: 'document', includeNotes: false })
          },
        },
        {
          says: 'Document with notes',
          onPress: () => {
            show({ scope: 'document', includeNotes: true })
          },
        },
      ]}
    />
  )
}
const steps = [0.5, 0.75, 1, 1.25, 1.5, 2, 3] as const
export function StatusLine({ view }: Open): ReactNode {
  const continuous = usePart(view.followers, 'state', () => view.continuous)
  const toggle = (): void => {
    const failure = view.setFlowMode(continuous ? 'print' : 'continuous')
    if (failure !== undefined) view.say(failure.message)
    view.takeKeys()
  }
  const zoom = usePart(view.followers, 'frame', () => Math.round(view.zoom * 100)),
    old = usePart(view.followers, 'state', () => view.links.all.filter((l) => l.state === 'changed').length)
  return (
    <div data-round="bar" className="ao-status">
      <Mode view={view} />
      {old > 0 ? (
        <button
          type="button"
          className="ao-status-word"
          data-kind="warn"
          onClick={() => {
            if (view.panel !== 'links') view.openPanel('links')
          }}
        >
          <Icon name="warning" />
          {many(old, 'linked number has', 'linked numbers have')} changed
        </button>
      ) : null}
      <UnmarkedTyping view={view} />
      <WordCount view={view} />
      <button
        type="button"
        className="ao-status-word"
        aria-label="Continuous layout"
        aria-pressed={continuous}
        onClick={toggle}
      >
        Continuous layout{continuous ? ' ✓' : ''}
      </button>
      {continuous ? null : <PageNumber view={view} />}
      <div className="ao-zoom">
        <IconPress
          says="Zoom out"
          icon="minus"
          onPress={() => {
            run(view, 'zoomOut')
          }}
        />
        <Menu
          says="Zoom"
          shown={`${zoom}%`}
          items={[
            {
              says: 'Fit the width',
              onPress: () => {
                view.setZoom('width')
              },
            },
            {
              says: 'Fit the page',
              onPress: () => {
                view.setZoom('page')
              },
            },
            ...steps.map((step, i) => ({
              says: `${Math.round(step * 100)}%`,
              on: Math.abs(step * 100 - zoom) < 0.5,
              lineAbove: i === 0,
              onPress: () => {
                view.setZoom(step)
              },
            })),
          ]}
        />
        <IconPress
          says="Zoom in"
          icon="plus"
          onPress={() => {
            run(view, 'zoomIn')
          }}
        />
      </div>
    </div>
  )
}

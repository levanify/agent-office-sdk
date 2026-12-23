import { ProofingPanel } from './proofing-panel.tsx'
import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { Empty, Entry, IconPress, Press, Tick, usePart, useRead } from '@office/draw/editor'
import { foundIn, type Match } from './deck-checks.ts'
import type { Open } from './panel-fields.tsx'
import { replaceText } from './raw-edits.ts'
import { Places } from './review-panels.tsx'

const most = 200
export function FindPanel({ view }: Open): ReactNode {
  const may = usePart(view.followers, 'state', () => view.canEdit),
    [text, setText] = useState(''),
    [by, setBy] = useState(''),
    [sameCase, setSameCase] = useState(false),
    [whole, setWhole] = useState(false),
    [asked, setAsked] = useState(false),
    [index, setIndex] = useState(-1),
    [said, setSaid] = useState<string>()
  const [notes, setNotes] = useState(false)
  const slides = usePart(view.followers, 'state', () => view.choice.slides)
  const includeNotes = may && notes
  const list = useRead(view.host, ({ reader }): readonly Match[] =>
      asked ? foundIn(reader, text, sameCase, whole, includeNotes) : [],
    ),
    count = list.reduce((sum, m) => sum + m.count, 0),
    now = Math.min(index, list.length - 1)
  const step = (way: 1 | -1): void => {
    const all = foundIn(view.deck, text, sameCase, whole, includeNotes),
      next = all.length === 0 ? -1 : asked ? (now + way + all.length) % all.length : 0,
      match = all[next]
    setAsked(true)
    setSaid(undefined)
    setIndex(next)
    if (match !== undefined) view.goToPlace(match.at)
  }
  const swap = (slides: readonly string[] | undefined): void => {
    const places = foundIn(view.deck, text, sameCase, whole, includeNotes).filter(
        (m) => slides === undefined || slides.some((s) => m.at.startsWith(`${s}/`)),
      ),
      times = places.reduce((sum, m) => sum + m.count, 0)
    if (times === 0) {
      setSaid('Nothing to replace')
      return
    }
    if (
      view.edit(
        [
          replaceText(text, by, {
            matchCase: sameCase,
            wholeWords: whole,
            ...(includeNotes ? { includeNotes } : {}),
            ...(slides === undefined ? {} : { in: slides }),
          }),
        ],
        `Replace "${text}"`,
      )
    ) {
      setSaid(`${times} ${times === 1 ? 'place' : 'places'} replaced`)
      setIndex(-1)
    }
  }
  const keys = (event: KeyboardEvent<HTMLDivElement>): void => {
    if (event.key === 'Enter' && event.target instanceof HTMLInputElement && event.target.type === 'text') {
      event.preventDefault()
      step(event.shiftKey ? -1 : 1)
    }
  }
  const change = (go: () => void): void => {
    go()
    setAsked(false)
    setIndex(-1)
    setSaid(undefined)
  }
  return (
    <>
      <div className="ao-panel-part" onKeyDown={keys}>
        <Entry
          says="Find"
          value={text}
          onChange={(next) => {
            change(() => {
              setText(next)
            })
          }}
        />
        <Entry says="Replace with" value={by} onChange={setBy} />
        <div>
          <Tick
            says="Match capital letters"
            on={sameCase}
            onTurn={(on) => {
              change(() => {
                setSameCase(on)
              })
            }}
          />
          <Tick
            says="Whole words only"
            on={whole}
            onTurn={(on) => {
              change(() => {
                setWhole(on)
              })
            }}
          />
        </div>
        {may ? (
          <Tick
            says="Include speaker notes"
            on={includeNotes}
            onTurn={(on) =>
              change(() => {
                setNotes(on)
                if (on) view.showNotes(true)
              })
            }
          />
        ) : null}
        <div className="ao-row">
          <Press
            says="Find"
            look="main"
            off={text === ''}
            onPress={() => {
              step(1)
            }}
          />
          <IconPress
            says="The one before"
            icon="left"
            off={list.length === 0}
            onPress={() => {
              step(-1)
            }}
          />
          <IconPress
            says="The next one"
            icon="right"
            off={list.length === 0}
            onPress={() => {
              step(1)
            }}
          />
          <span className="ao-quiet" role="status">
            {!asked
              ? ''
              : count === 0
                ? 'Not found'
                : `${count} in ${list.length} ${list.length === 1 ? 'place' : 'places'}`}
          </span>
        </div>
        <div className="ao-row">
          <Press
            says="Replace on this slide"
            look="plain"
            off={!may || text === ''}
            onPress={() => {
              swap([view.choice.slide])
            }}
          />
          {slides.length > 1 ? (
            <Press
              says="Replace on selected slides"
              look="plain"
              off={!may || text === ''}
              onPress={() => swap(slides)}
            />
          ) : null}
          <Press
            says="Replace all"
            look="plain"
            off={!may || text === ''}
            onPress={() => {
              swap(undefined)
            }}
          />
        </div>
        {said === undefined ? null : (
          <p className="ao-quiet" role="status">
            {said}
          </p>
        )}
      </div>
      {may ? <ProofingPanel view={view} /> : null}
      <div className="ao-panel-part">
        {asked ? <Places view={view} list={list.slice(0, most)} /> : <Empty>Press Enter to find</Empty>}
        {list.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}
      </div>
    </>
  )
}

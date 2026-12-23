import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { IconPress, Press, usePart, useRead } from '@office/draw/editor'
import type { Found } from './doc-view.ts'
import { foundIn } from './find-matches.ts'
import { Empty, Entry, Tick, type Open } from './panel-fields.tsx'
import { ProofingPart } from './proofing-part.tsx'
import { replaceText, setText } from './raw-edits.ts'
import { textIn } from './stretch-edits.ts'

const most = 200,
  around = 28
export function FindPanel({ view }: Open): ReactNode {
  const may = usePart(view.followers, 'state', () => view.canEdit),
    [text, setFind] = useState(''),
    [by, setBy] = useState(''),
    [sameCase, setSameCase] = useState(false),
    [whole, setWhole] = useState(false),
    [asked, setAsked] = useState(false),
    [index, setIndex] = useState(-1),
    [said, setSaid] = useState<string>()
  const list = useRead(view.host, ({ reader }) =>
      (asked ? foundIn(reader, text, sameCase, whole) : []).map((f) => {
        const has = textIn(reader, f.block)
        return {
          ...f,
          before: `${f.from > around ? '...' : ''}${has.slice(Math.max(0, f.from - around), f.from)}`,
          words: has.slice(f.from, f.to),
          after: has.slice(f.to, f.to + around * 2),
        }
      }),
    ),
    now = Math.min(index, list.length - 1)
  const goTo = (next: number, all: readonly Found[]): void => {
    const match = all[next]
    setIndex(next)
    view.showFound(all, next)
    if (match !== undefined)
      view.choose({ from: { block: match.block, at: match.from }, to: { block: match.block, at: match.to } })
  }
  const step = (way: 1 | -1): void => {
    const all = foundIn(view.doc, text, sameCase, whole)
    setAsked(true)
    setSaid(undefined)
    goTo(all.length === 0 ? -1 : asked ? (now + way + all.length) % all.length : 0, all)
  }
  const again = (next: number): void => {
    const all = foundIn(view.doc, text, sameCase, whole)
    goTo(all.length === 0 ? -1 : next % all.length, all)
  }
  const swapOne = (): void => {
    const match = foundIn(view.doc, text, sameCase, whole)[now]
    if (match === undefined) {
      step(1)
      return
    }
    if (view.edit([setText(match.block, by, { from: match.from, to: match.to })], `Replace "${text}"`)) again(now)
  }
  const swapAll = (): void => {
    const count = foundIn(view.doc, text, sameCase, whole).length
    if (count === 0) {
      setSaid('Nothing to replace')
      return
    }
    if (view.edit([replaceText(text, by, { matchCase: sameCase, wholeWords: whole })], `Replace "${text}"`)) {
      setAsked(true)
      setSaid(`${count} ${count === 1 ? 'place' : 'places'} replaced`)
      setIndex(-1)
      view.showFound([], -1)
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
    view.showFound([], -1)
  }
  return (
    <>
      <div className="ao-panel-part" onKeyDown={keys}>
        <Entry
          says="Find"
          value={text}
          onChange={(next) => {
            change(() => {
              setFind(next)
            })
          }}
        />
        {may ? <Entry says="Replace with" value={by} onChange={setBy} /> : null}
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
              : list.length === 0
                ? 'Not found'
                : now < 0
                  ? `${list.length} found`
                  : `${now + 1} of ${list.length}`}
          </span>
        </div>
        {may ? (
          <div className="ao-row">
            <Press says="Replace" look="plain" off={text === ''} onPress={swapOne} />
            <Press says="Replace all" look="plain" off={text === ''} onPress={swapAll} />
          </div>
        ) : null}
        {said === undefined ? null : (
          <p className="ao-quiet" role="status">
            {said}
          </p>
        )}
      </div>
      <div className="ao-panel-part">
        {asked ? (
          <div className="ao-list">
            {list.slice(0, most).map((f, i) => (
              <button
                key={`${f.block} ${f.from}`}
                type="button"
                className="ao-jump"
                aria-current={i === now}
                onClick={() => {
                  goTo(i, foundIn(view.doc, text, sameCase, whole))
                }}
              >
                <span>
                  {f.before}
                  <mark>{f.words}</mark>
                  {f.after}
                </span>
              </button>
            ))}
          </div>
        ) : (
          <Empty>Press Enter to find</Empty>
        )}
        {list.length > most ? <p className="ao-quiet">These are the first {most}</p> : null}
      </div>
      <ProofingPart view={view} />
    </>
  )
}

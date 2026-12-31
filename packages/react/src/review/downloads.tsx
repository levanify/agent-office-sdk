import { Effect } from 'effect'
import { AskName } from '../controls/ask-name.tsx'
import { AskPassword } from '../controls/ask-password.tsx'
import { downloadItems, sheetOf, type Wanted } from './download-items.ts'
import { warningTitle, staleValue } from './download-warnings.ts'
import { useState, type ReactNode } from 'react'
import type { FileKind } from '@office/core'
import { Menu, Press, Question } from '@office/draw/editor'
import { Papers, type DownloadReady } from '../connection/papers.ts'
import { WorksheetText } from '../controls/worksheet-text.tsx'
import { Wrong } from '../controls/loads.tsx'
import { saveFile, startDownload } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { type Work } from '../connection/page-runner.ts'

interface Asked {
  readonly wanted: Wanted
  readonly ready: DownloadReady
  readonly skipped: readonly string[]
  readonly start: number
}
export function Downloads({
  id,
  kind,
  full,
  uploaded,
  place,
}: {
  readonly id: string
  readonly kind: FileKind
  readonly full: boolean
  readonly uploaded: boolean
  readonly place: string | undefined
}): ReactNode {
  const { papers, lockedCopy, follow, say, finished } = useConnection(),
    work = useWork(),
    [asked, setAsked] = useState<Asked | undefined>(undefined),
    [textSettings, setTextSettings] = useState(false),
    [choosingPages, setChoosingPages] = useState(false),
    [toRefresh, setToRefresh] = useState(false),
    [locking, setLocking] = useState<string | undefined>(undefined),
    doubt = asked?.ready
  const save = (ready: DownloadReady, { locked }: Wanted): void => {
    if (ready.url === undefined) return
    if (locked === true) setLocking(ready.url)
    else startDownload(ready.url)
    if (ready.list !== undefined) startDownload(ready.list)
    if (ready.copy === 'clean') say('This is a clean copy: without notes, comments and other parts that you cannot see')
  }
  const take = (wanted: Wanted, isAgreed = false): Work => {
    const { format, locked: _, ...more } = wanted
    return Effect.map(Effect.andThen(finished(id), Papers.exportOf(papers)(id, format, more)), (ready) => {
      follow(ready, () => {
        if (ready.url === undefined) get(wanted, true)
        else if (
          !isAgreed &&
          ready.notCurrent.length + ready.notCheckable + ready.notExact.length + ready.notes.length > 0
        )
          setAsked({ wanted, ready, skipped: [], start: 0 })
        else save(ready, wanted)
      })
    })
  }
  const get = (wanted: Wanted, isAgreed = false): void => {
    work.run(take(wanted, isAgreed))
  }
  const leave = (): void => {
      setAsked(undefined)
      setToRefresh(false)
    },
    inputs = doubt?.notCurrent.filter((n) => n.confirmable === true && !asked?.skipped.includes(n.place)) ?? [],
    losesFormulas =
      kind === 'spreadsheet' &&
      asked?.wanted.format === 'office' &&
      doubt?.notCurrent.some((n) => n.formulaRemoved === true) === true
  const stillHold = ({ wanted, ready }: Asked): void => {
    leave()
    work.run(
      Effect.map(papers.stillHold(id, ready.revision, inputs), (outcome) => {
        follow(outcome, () => {
          get(wanted)
        })
      }),
    )
  }
  const nextPage = ({ wanted, ready, start }: Asked): void => {
    const after = ready.next
    if (after === undefined) return
    work.run(
      Effect.map(Papers.exportOf(papers)(id, wanted.format, { ...wanted, after }), (page) => {
        setAsked({ wanted, ready: page, skipped: [], start: start + ready.notCurrent.length })
      }),
    )
  }
  const items = downloadItems({
    kind,
    full,
    uploaded,
    place,
    get,
    say,
    textSettings: () => setTextSettings(true),
    choosePages: () => setChoosingPages(true),
  })
  return (
    <>
      <Menu says="Download" icon="download" items={items} off={work.busy} />
      {textSettings ? (
        <WorksheetText
          purpose="download"
          onLeave={() => setTextSettings(false)}
          chooseSettings={(format, delimited) =>
            get({ format, delimited, ...(place === undefined ? {} : { place: sheetOf(place) }) })
          }
        />
      ) : null}
      {choosingPages ? (
        <AskName
          title="Download pages"
          label="Pages"
          initialName=""
          go="Download PDF"
          onName={(pages) => take({ format: 'pdf', place: `pages ${pages}` })}
          onLeave={() => setChoosingPages(false)}
        >
          <p className="ao-hint">Page numbers and ranges in the order you want them, such as 2-4, 6</p>
        </AskName>
      ) : null}
      {locking === undefined ? null : (
        <AskPassword
          title="Lock this copy with a password"
          go="Download"
          twice
          onPassword={(password) =>
            Effect.map(lockedCopy(locking, password), ({ name, file }) => {
              saveFile(name, file)
              setLocking(undefined)
            })
          }
          onLeave={() => setLocking(undefined)}
        >
          <p className="ao-hint">
            Office asks for this password whenever somebody opens the copy. We do not keep it, so nobody can find it
            again for you.
          </p>
        </AskPassword>
      )}
      {work.failure === undefined ? null : (
        <Question
          title="This could not be downloaded"
          onLeave={work.clear}
          buttons={<Press says="Close" look="main" onPress={work.clear} />}
        >
          <Wrong failure={work.failure} />
        </Question>
      )}
      {toRefresh ? (
        <Question
          title="Numbers in this copy can be wrong"
          onLeave={leave}
          buttons={
            <>
              <Press says="Cancel" look="plain" onPress={leave} />
              <Press
                says="I understand. Download it"
                look="main"
                onPress={() => {
                  leave()
                  get({ format: 'office', toRefresh: true }, true)
                }}
              />
            </>
          }
        >
          <p>This copy keeps every formula, so that Excel can calculate it again with the add-in.</p>
          <p>
            On a computer without the add-in, a formula such as IFERROR turns a missing number into a plain one. Then a
            number is wrong, and nothing shows it. Give this copy only to somebody who has the add-in.
          </p>
          <p className="ao-hint">The history of the file keeps that you took this copy.</p>
        </Question>
      ) : asked === undefined || doubt === undefined ? null : (
        <Question
          title={warningTitle(doubt)}
          onLeave={leave}
          buttons={
            <>
              <Press says="Cancel" look="plain" onPress={leave} />
              <Press
                says="Download it anyway"
                look="main"
                onPress={() => {
                  save(doubt, asked.wanted)
                  leave()
                }}
              />
            </>
          }
        >
          {doubt.notes.map((note) => (
            <p key={note}>{/[.!?]$/.test(note) ? note : `${note}.`}</p>
          ))}
          {doubt.notCurrent.length === 0 ? null : (
            <p>
              {[
                doubt.list === undefined
                  ? kind === 'spreadsheet'
                    ? ''
                    : 'The file shows them as they were, and nothing in it says so.'
                  : 'The file cannot say so for each of them, so a list comes with it.',
                doubt.notCurrent.some((n) => n.state === 'changed')
                  ? 'Linked numbers can be updated before you download.'
                  : '',
              ].join(' ')}
            </p>
          )}
          {doubt.notCurrent.length === 0 ? null : (
            <>
              <p>
                {asked.start + 1}–{asked.start + doubt.notCurrent.length} of{' '}
                {doubt.warningCount ?? doubt.notCurrent.length} warnings. {doubt.confirmableCount ?? 0} inputs can be
                confirmed.
              </p>
              <ul className="ao-doubts">
                {doubt.notCurrent.map((n) => (
                  <li key={n.place}>
                    {full && n.confirmable === true ? (
                      <input
                        type="checkbox"
                        aria-label={`Confirm ${n.place}`}
                        checked={!asked.skipped.includes(n.place)}
                        onChange={(event) => {
                          setAsked({
                            ...asked,
                            skipped: event.currentTarget.checked
                              ? asked.skipped.filter((place) => place !== n.place)
                              : [...asked.skipped, n.place],
                          })
                        }}
                      />
                    ) : null}
                    <b>{n.place}</b> {staleValue(n)}
                  </li>
                ))}
              </ul>
            </>
          )}
          {full && kind === 'spreadsheet' && inputs.length > 0 && asked.wanted.format === 'office' ? (
            <div className="ao-doubt-way">
              <p>
                Confirm only the {inputs.length} selected inputs on this page. They count as saved numbers, with your
                name and the day.
              </p>
              <Press
                says="They still hold"
                look="plain"
                onPress={() => {
                  stillHold(asked)
                }}
              />
            </div>
          ) : null}
          {full && losesFormulas ? (
            <div className="ao-doubt-way">
              <p>Do you have the add-in? Take a copy with all formulas, and refresh it in Excel.</p>
              <Press
                says="Copy to refresh in Excel"
                look="plain"
                onPress={() => {
                  setToRefresh(true)
                }}
              />
            </div>
          ) : null}
          {doubt.more ? (
            <Press
              says="Next warnings"
              look="plain"
              onPress={() => {
                nextPage(asked)
              }}
            />
          ) : null}
          {doubt.notExact.length === 0 ? null : (
            <>
              <p>These are shown only approximately:</p>
              <ul className="ao-doubts">
                {doubt.notExact.map((n) => (
                  <li key={n}>{n}</li>
                ))}
              </ul>
            </>
          )}
          {doubt.notCheckable === 0 ? null : (
            <p>
              {doubt.notCheckable === 1 ? 'One number comes' : `${doubt.notCheckable} numbers come`} from files that you
              cannot open. We cannot tell you whether {doubt.notCheckable === 1 ? 'it is' : 'they are'} current.
              Somebody who can open those files can.
            </p>
          )}
        </Question>
      )}
    </>
  )
}

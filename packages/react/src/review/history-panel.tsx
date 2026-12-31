import { Effect } from 'effect'
import type { ArtifactKind } from '@office/core'
import { OutlineVersion } from './outline-version.tsx'
import { useState, type ReactNode } from 'react'
import { Icon, Menu, Panel, Press, Question, type MenuItem } from '@office/draw/editor'
import type { PastChange } from '../connection/papers.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { useMoments } from '../hooks/moment.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { Compare } from './compare.tsx'
import { CompareDocuments } from './compare-documents.tsx'
import { canTakeBack, decisionsIn, grouped, isByAgent, wordsOf, type HistoryGroup } from './history-groups.ts'

import { ValueHistory } from './value-history.tsx'
import { WorkbookVersion } from './workbook-version.tsx'
import { begin } from '../connection/page-runner.ts'
interface Restore {
  readonly to: number
  readonly seen: number
}
interface Shown {
  readonly kind: ArtifactKind
  readonly id: string
  readonly revision: number
  readonly mayChange: boolean
  readonly onGoTo: (place: string) => void
  readonly onClose: () => void
}
interface Comparing {
  readonly from: number
  readonly to: number | undefined
  readonly title: string
}
export function HistoryPanel({ kind, id, revision, mayChange, onGoTo, onClose }: Shown): ReactNode {
  const { papers, follow, say, takeBack: goBack, finished, revisionOf } = useConnection(),
    source = papers.history.of(id),
    work = useWork(),
    moments = useMoments()
  const [comparing, setComparing] = useState<Comparing | undefined>(undefined),
    [open, setOpen] = useState<string | undefined>(undefined),
    [back, setBack] = useState<Restore | undefined>(undefined)
  const [preview, setPreview] = useState<Restore | undefined>(undefined)
  const [values, setValues] = useState(false),
    [choosing, setChoosing] = useState(false)
  const workbook = kind === 'spreadsheet' && mayChange
  const mayPreview = workbook || (mayChange && (kind === 'document' || kind === 'deck'))
  const show = (to: number): void => {
    work.clear()
    setPreview({ to, seen: revision })
  }
  const askRestore = (to: number, seen?: number): void => {
    work.run(
      Effect.map(finished(id), () => {
        setPreview(undefined)
        setBack({ to, seen: seen ?? revisionOf(id) ?? revision })
      }),
    )
  }
  if (values && workbook)
    return (
      <ValueHistory
        key={id + ' ' + revision}
        id={id}
        revision={revision}
        onClose={onClose}
        onBack={() => {
          setValues(false)
        }}
      />
    )
  if (preview !== undefined && mayPreview) {
    const options = {
      id,
      revision: preview.to,
      onBack: () => {
        setPreview(undefined)
      },
      onClose,
      onRestore: () => {
        askRestore(preview.to, preview.seen)
      },
      busy: work.busy,
      failure: work.failure,
    }
    if (kind === 'document' || kind === 'deck')
      return <OutlineVersion key={id + ' ' + preview.to} kind={kind} {...options} />
    return <WorkbookVersion {...options} />
  }
  if (comparing !== undefined)
    return (
      <Compare
        id={id}
        {...comparing}
        to={comparing.to ?? revision}
        onGoTo={onGoTo}
        onBack={() => {
          setComparing(undefined)
        }}
        onClose={onClose}
      />
    )
  const takeBack = (of: readonly string[], what: string): void => {
    work.run(Effect.all([finished(id), goBack(of, what), source.refresh], { discard: true }))
  }
  const versions = (group: HistoryGroup): readonly MenuItem[] => [
    {
      says: 'See what changed',
      onPress: () => {
        setComparing({ from: group.from, to: group.to, title: `${group.by}, ${moments.ago(group.at)}` })
      },
    },
    {
      says: 'Compare with the current version',
      off: group.to === revision,
      onPress: () => {
        setComparing({ from: group.to, to: undefined, title: `Version ${group.to} and the current one` })
      },
    },
    ...(mayChange && group.changes.some(canTakeBack)
      ? [
          {
            says: group.request === undefined ? 'Take this back' : 'Take back everything this request did',
            icon: 'undo' as const,
            lineAbove: true,
            onPress: () => {
              takeBack(group.request === undefined ? group.changes.map((c) => c.id) : [group.request], group.says)
            },
          },
        ]
      : []),
    ...(mayPreview && group.to < revision
      ? [
          {
            says: 'Preview this version',
            onPress: () => {
              show(group.to)
            },
          },
        ]
      : []),
    ...(mayChange
      ? [
          {
            says: 'Go back to this version',
            icon: 'history' as const,
            lineAbove: !group.changes.some(canTakeBack),
            off: group.to === revision,
            onPress: () => {
              askRestore(group.to)
            },
          },
        ]
      : []),
  ]
  return (
    <Panel title="History" onClose={onClose}>
      <Wrong failure={work.failure} />
      {kind === 'document' && mayChange ? (
        <div className="ao-panel-part">
          <Press says="Compare with another document" look="plain" onPress={() => setChoosing(true)} />
        </div>
      ) : null}
      {choosing ? <CompareDocuments id={id} onLeave={() => setChoosing(false)} /> : null}
      {workbook ? (
        <div className="ao-panel-part">
          <Press
            says="Cell history"
            look="plain"
            onPress={() => {
              setValues(true)
            }}
          />
        </div>
      ) : null}
      <Loads from={source} says="Getting the history">
        {(changes) => {
          const groups = grouped(changes),
            behind = (changes[0]?.revision ?? 0) < revision
          return (
            <>
              {behind ? (
                <div className="ao-panel-part">
                  <Press
                    says="Show what happened since"
                    look="plain"
                    onPress={() => {
                      begin(source.refresh)
                    }}
                  />
                </div>
              ) : null}
              {groups.length === 0 ? (
                <p className="ao-empty">No changes yet</p>
              ) : (
                <ol className="ao-history">
                  {groups.map((group, at) => {
                    const day = moments.day(group.at),
                      before = groups[at - 1],
                      newDay = before === undefined || moments.day(before.at) !== day,
                      byAgent = isByAgent(group.via)
                    return (
                      <li key={group.key}>
                        {newDay ? <h3>{day}</h3> : null}
                        <div className="ao-change">
                          <button
                            type="button"
                            className="ao-change-main"
                            aria-expanded={open === group.key}
                            onClick={() => {
                              setOpen(open === group.key ? undefined : group.key)
                            }}
                          >
                            <span>{group.says}</span>
                            <small>
                              {byAgent ? <Icon name="robot" /> : null}
                              {byAgent ? `An agent for ${group.by}` : group.by}, {moments.time(group.at)}
                              {group.to === revision ? ', current' : ''}
                            </small>
                          </button>
                          <Menu says={`More for ${group.says}`} icon="more" items={versions(group)} />
                        </div>
                        {open === group.key ? (
                          <ul className="ao-change-parts">
                            {group.changes.map((change) => (
                              <Part
                                key={change.id}
                                change={change}
                                onPreview={
                                  mayPreview && change.revision < revision
                                    ? () => {
                                        show(change.revision)
                                      }
                                    : undefined
                                }
                                mayChange={mayChange}
                                off={work.busy}
                                onBack={() => {
                                  takeBack([change.id], wordsOf(change.says))
                                }}
                              />
                            ))}
                          </ul>
                        ) : null}
                      </li>
                    )
                  })}
                </ol>
              )}
            </>
          )
        }}
      </Loads>
      {back === undefined ? null : back.seen === revision ? (
        <Sure
          title={`Go back to version ${back.to}?`}
          go="Go back"
          onYes={Effect.flatMap(papers.restore(id, back.to, back.seen), (outcome) => {
            follow(outcome, () => {
              say(`This is version ${back.to} again`)
            })
            return source.refresh
          })}
          onLeave={() => {
            setBack(undefined)
          }}
        >
          <p>Everything after it is taken back, as one new change. Nothing is lost: you can take that back too.</p>
        </Sure>
      ) : (
        <Question
          title="The file has changed while you were looking"
          onLeave={() => {
            setBack(undefined)
          }}
          buttons={
            <>
              <Press
                says="Cancel"
                look="plain"
                onPress={() => {
                  setBack(undefined)
                }}
              />
              <Press
                says="See what changed"
                look="main"
                onPress={() => {
                  setComparing({ from: back.seen, to: undefined, title: `What changed since version ${back.seen}` })
                  setBack(undefined)
                }}
              />
            </>
          }
        >
          <p>Going back to version {back.to} would take that back too. Look at it first.</p>
        </Question>
      )}
    </Panel>
  )
}
function Part({
  onPreview,
  change,
  mayChange,
  off,
  onBack,
}: {
  readonly change: PastChange
  readonly onPreview: (() => void) | undefined
  readonly mayChange: boolean
  readonly off: boolean
  readonly onBack: () => void
}): ReactNode {
  return (
    <li>
      <span>
        {wordsOf(change.says)}
        {decisionsIn(change.decisions ?? []).map((says) => (
          <small key={says}>{says}</small>
        ))}
      </span>
      {onPreview === undefined ? null : (
        <Press says={`Preview version ${change.revision}`} onPress={onPreview} off={off} />
      )}
      {mayChange && canTakeBack(change) ? <Press says="Take back" off={off} onPress={onBack} /> : null}
    </li>
  )
}

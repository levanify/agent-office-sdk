import { Effect } from 'effect'
import { useState, type ReactNode } from 'react'
import { Icon, Press } from '@office/draw/editor'
import type { Draft } from '../connection/papers.ts'
import { choiceFor, type ReviewPlace, type Side } from '../connection/review-places.ts'
import { Loads, Wrong } from '../controls/loads.tsx'
import { Sure } from '../controls/sure.tsx'
import { useConnection, useMe, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { Differences } from './differences.tsx'
import { PlaceRow } from './place-row.tsx'

export function DraftScreen({ file, draft }: { readonly file: string; readonly draft: string }): ReactNode {
  const { papers } = useConnection(),
    source = papers.draft.of(`${file} ${draft}`)
  return (
    <section className="ao-page ao-wide" aria-label="Review a draft">
      <Loads from={source} says="Getting the draft" lines={8}>
        {(shown) => <Review file={file} shown={shown} onChanged={source.refresh} />}
      </Loads>
    </section>
  )
}
function Review({
  file,
  shown,
  onChanged,
}: {
  readonly file: string
  readonly shown: Draft
  readonly onChanged: Effect.Effect<void>
}): ReactNode {
  const { papers, say, follow, finished } = useConnection(),
    office = useOffice(),
    me = useMe(),
    work = useWork(),
    [picked, setPicked] = useState<ReadonlySet<string>>(new Set()),
    [closing, setClosing] = useState(false)
  const { places, state, handedOver } = shown,
    isOver = state === 'merged' || state === 'closed',
    title = shown.title ?? 'this file',
    left = places.filter((one) => !one.decided),
    waiting = left.reduce((sum, { held }) => sum + (held?.places ?? 1), 0),
    chosen = places.filter((one) => picked.has(one.place)),
    suggested = left.filter((one) => one.suggests !== undefined)
  const choose = (which: readonly ReviewPlace[], sideOf: (one: ReviewPlace) => Side | undefined): void => {
    const decisions = which.flatMap((one) => {
      const side = sideOf(one)
      return side === undefined
        ? []
        : one.items.map(({ item, choices }) => ({ item, choice: choiceFor(choices, side) }))
    })
    work.run(
      Effect.ensuring(
        Effect.map(papers.decide(shown.id, decisions), () => {
          setPicked(new Set())
        }),
        onChanged,
      ),
    )
  }
  const merge = (): void => {
    const merged = Effect.tapError(
      papers.merge(file, shown.id, shown.fileRevision, false, shown.review),
      () => onChanged,
    )
    work.run(
      Effect.flatMap(Effect.andThen(finished(file), merged), (done) => {
        if (done.status === 'needs_review') {
          say(done.notes[0] ?? 'There is more to look at before the draft can go in')
          return onChanged
        }
        follow(done, () => {
          say(
            done.status === 'closed'
              ? 'The file stays as it is, and its history says who decided that'
              : 'The draft is in the file now',
          )
          office.open(file)
        })
        return Effect.void
      }),
    )
  }
  const hand = (isOn: boolean): void => {
    work.run(Effect.andThen(papers.letAgentDecide(shown.id, isOn), onChanged))
  }
  const toDecide =
    state === 'merged'
      ? 'This draft is in the file.'
      : state === 'closed'
        ? 'This draft was closed.'
        : places.length === 0
          ? 'Nothing is in the file yet. Look at what this draft changes, then put it in.'
          : left.length === 0
            ? 'Every place is decided. The draft can go in.'
            : `${waiting === 1 ? 'One place needs' : `${waiting.toLocaleString('en')} places need`} a decision before the draft can go in.`
  return (
    <>
      <header className="ao-page-head">
        <div>
          <h1>Draft for {title}</h1>
          <p>{toDecide}</p>
        </div>
        <div className="ao-page-buttons">
          <Press
            says="Open the file"
            look="plain"
            onPress={() => {
              office.open(file)
            }}
          />
          {isOver || me?.onlyReads === true ? null : (
            <>
              <Press
                says="Close the draft"
                look="plain"
                off={work.busy}
                onPress={() => {
                  setClosing(true)
                }}
              />
              <Press says="Put the draft in" look="main" off={work.busy || left.length > 0} onPress={merge} />
            </>
          )}
        </div>
      </header>
      <Wrong failure={work.failure} />
      {handedOver !== undefined ? (
        <div className="ao-handed" role="status">
          <Icon name="robot" />
          <p>
            <b>Handed to the agent by {handedOver.by}.</b> It decides each open place of this merge and says why. You
            can change what it decides until the draft goes in.
          </p>
          <Press
            says="Take it back"
            look="plain"
            off={work.busy}
            onPress={() => {
              hand(false)
            }}
          />
        </div>
      ) : shown.mayDecide && left.length > 0 ? (
        <div className="ao-handed">
          <Icon name="robot" />
          <p>An agent that you ask about this review can choose between the two sides for you, for this merge only.</p>
          <Press
            says="Let the agent decide"
            look="plain"
            off={work.busy}
            onPress={() => {
              hand(true)
            }}
          />
        </div>
      ) : null}
      {shown.notes.map((note) => (
        <p key={note}>{note}</p>
      ))}
      {shown.alsoIn.map((other) => (
        <p key={other.id}>
          {other.open === 0
            ? 'Also changed in '
            : other.open === 1
              ? 'One more place needs a decision in '
              : `${other.open} more places need a decision in `}
          <button
            type="button"
            className="ao-place"
            onClick={() => {
              office.show({ at: 'review', file: other.id, draft: shown.id })
            }}
          >
            {other.title}
          </button>
          {other.revision === undefined ? null : ` (file ${other.fileRevision}, draft ${other.revision})`}
        </p>
      ))}
      {isOver ? null : <InDraft key={`${file} ${shown.id} ${shown.revision}`} file={file} draft={shown} />}
      {places.length === 0 ? null : (
        <>
          {isOver ? null : (
            <div className="ao-chosen">
              <label className="ao-check">
                <input
                  type="checkbox"
                  checked={chosen.length === places.length}
                  onChange={() => {
                    setPicked(new Set(chosen.length === places.length ? [] : places.map((one) => one.place)))
                  }}
                />
                <span>{chosen.length === 0 ? 'Choose several' : `${chosen.length} chosen`}</span>
              </label>
              {chosen.length === 0 ? null : (
                <>
                  <Press
                    says="Keep what is in the file"
                    look="plain"
                    off={work.busy}
                    onPress={() => {
                      choose(
                        chosen.filter((one) => one.both),
                        () => 'main',
                      )
                    }}
                  />
                  <Press
                    says="Take the draft"
                    look="plain"
                    off={work.busy}
                    onPress={() => {
                      choose(chosen, () => 'draft')
                    }}
                  />
                </>
              )}
              {suggested.length === 0 ? null : (
                <Press
                  says={`Take the agent's suggestion for ${suggested.length === 1 ? 'one place' : `${suggested.length} places`}`}
                  icon="robot"
                  look="plain"
                  off={work.busy}
                  onPress={() => {
                    choose(suggested, (one) => one.suggests)
                  }}
                />
              )}
            </div>
          )}
          <ul className="ao-clashes">
            {places.map((one) => (
              <PlaceRow
                key={one.place}
                one={one}
                picked={picked.has(one.place)}
                off={work.busy}
                isOver={isOver}
                onPick={() => {
                  setPicked(
                    new Set(
                      picked.has(one.place)
                        ? [...picked].filter((place) => place !== one.place)
                        : [...picked, one.place],
                    ),
                  )
                }}
                onChoose={(side) => {
                  choose([one], () => side)
                }}
                of={`${file} ${shown.id} ${shown.revision} ${shown.fileRevision}`}
                onOpen={(place) => {
                  office.open(file, place)
                }}
              />
            ))}
          </ul>
        </>
      )}
      {closing ? (
        <Sure
          title="Close this draft?"
          go="Close the draft"
          danger
          onYes={Effect.map(papers.merge(file, shown.id, shown.fileRevision, true), () => {
            say('The draft is closed, and the file stays as it is')
            office.open(file)
          })}
          onLeave={() => {
            setClosing(false)
          }}
        >
          <p>Nothing of it goes into the file.</p>
        </Sure>
      ) : null}
    </>
  )
}
function InDraft({ file, draft: { id, revision } }: { readonly file: string; readonly draft: Draft }): ReactNode {
  const { papers } = useConnection(),
    office = useOffice()
  return (
    <Loads from={papers.inDraft.of(`${file} ${id} ${revision}`)} says="Getting what it changes" lines={4}>
      {(of) => (
        <section aria-label="What this draft changes" className="ao-side-by-side">
          <div className="ao-heads" aria-hidden="true">
            <span>Place</span>
            <span>When the draft began</span>
            <span>In the draft</span>
          </div>
          <Differences
            of={of}
            onGoTo={(place) => {
              office.open(file, place)
            }}
          />
        </section>
      )}
    </Loads>
  )
}

import { useState, type ReactNode } from 'react'
import type { ProofLanguage } from '@office/draw'
import { Chosen, Part, Press, Tick, usePart, usePartOfFile } from '@office/draw/editor'
import { proofing, type Suggestion } from '../model/proofing.ts'
import type { Open } from './panel-fields.tsx'
import { applyProofing } from './raw-edits.ts'
interface Proposal {
  readonly id: string
  readonly place: string
  readonly fix: Suggestion
}
interface Page {
  readonly version: number
  readonly slide: string | undefined
  readonly offset: number
  readonly entries: readonly Proposal[]
  readonly more: boolean
}
const most = 50
function edits(entries: readonly Proposal[]) {
  const grouped = new Map<string, Suggestion[]>()
  for (const { id, fix } of entries) {
    const group = grouped.get(id)
    if (group) group.push(fix)
    else grouped.set(id, [fix])
  }
  return [...grouped].flatMap(([at, group]) => {
    const first = group[0]
    if (!first) return []
    return [
      applyProofing({
        at,
        language: first.language,
        was: first.was,
        fixes: group.map(({ from, to, replacement }) => ({ from, to, replacement })),
      }),
    ]
  })
}

export function ProofingPanel({ view }: Open): ReactNode {
  const version = usePartOfFile(view.host, (v) => v.version)
  const slide = usePart(view.followers, 'state', () => view.choice.slide)
  const [language, setLanguage] = useState<ProofLanguage>('en-US')
  const [scope, setScope] = useState('deck')
  const [review, setReview] = useState<Page>()
  const [selected, setSelected] = useState<readonly number[]>([])
  const [dismissed, dismiss] = useState<readonly number[]>([])
  const current = scope === 'deck' ? undefined : slide
  const stale = review !== undefined && (review.version !== version || review.slide !== current)
  const check = (offset: number) => {
    const deck = view.deck
    const entries: Proposal[] = []
    let i = 0
    for (const proposal of proofing(
      deck,
      current === undefined ? deck.slides : deck.slides.filter((s) => s.id === current),
      language,
    )) {
      if (i++ < offset) continue
      entries.push(proposal)
      if (entries.length > most) break
    }
    setReview({ version, slide: current, offset, entries: entries.slice(0, most), more: entries.length > most })
    setSelected([])
    dismiss([])
  }
  const apply = () => {
    if (!review || stale) return
    const chosen = review.entries.filter((_, i) => selected.includes(i))
    if (chosen.length > 0 && view.edit(edits(chosen), 'Apply selected corrections')) setReview(undefined)
  }
  return (
    <Part title="Review spelling">
      <Chosen
        says="Proofing language"
        value={language}
        options={[
          { value: 'en-US', says: 'English (US)' },
          { value: 'en-GB', says: 'English (UK)' },
        ]}
        onChoose={(value) => {
          setLanguage(value)
          setReview(undefined)
        }}
      />
      <Chosen
        says="Review text in"
        value={scope}
        options={[
          { value: 'deck', says: 'Whole presentation' },
          { value: 'slide', says: 'This slide' },
        ]}
        onChoose={(value) => {
          setScope(value)
          setReview(undefined)
        }}
      />
      <p className="ao-quiet">Checks common misspellings, repeated words and regional spellings on this device.</p>
      <Press says="Review spelling" onPress={() => check(0)} />
      {!review ? null : stale ? (
        <p role="status">The presentation changed. Review spelling again.</p>
      ) : (
        <>
          {review.entries.length === dismissed.length ? (
            <p role="status">No remaining suggestions on this page.</p>
          ) : null}
          {review.entries.map(({ place, id, fix }, i) =>
            dismissed.includes(i) ? null : (
              <div key={id + '-' + fix.from}>
                <Tick
                  says={
                    fix.kind === 'repetition'
                      ? 'Remove repeated “' + fix.original.trim() + '”'
                      : fix.original + ' → ' + fix.replacement
                  }
                  on={selected.includes(i)}
                  onTurn={(on) => setSelected(on ? [...selected, i] : selected.filter((x) => x !== i))}
                />
                <div className="ao-row">
                  <Press look="plain" says={place} onPress={() => view.goToPlace(id)} />
                  <Press
                    look="plain"
                    says="Ignore"
                    onPress={() => {
                      dismiss([...dismissed, i])
                      setSelected(selected.filter((x) => x !== i))
                    }}
                  />
                </div>
              </div>
            ),
          )}
          <Press says="Apply selected corrections" onPress={apply} off={selected.length === 0} />
          {review.offset > 0 ? <Press says="Previous suggestions" onPress={() => check(review.offset - most)} /> : null}
          {review.more ? <Press says="More suggestions" onPress={() => check(review.offset + most)} /> : null}
        </>
      )}
    </Part>
  )
}

import { useState, type ReactNode } from 'react'
import type { ProofLanguage } from '@office/draw'
import { Press, usePart, usePartOfFile } from '@office/draw/editor'
import { idOf } from '../model/tree.ts'
import { suggestionsIn, type Suggestion } from '../read/word-suggestions.ts'
import { Chosen, Part, Tick, type Open } from './panel-fields.tsx'
import { setText } from './raw-edits.ts'

interface Page {
  readonly version: number
  readonly block: string | undefined
  readonly offset: number
  readonly entries: readonly Suggestion[]
  readonly more: boolean
}
const most = 50
const languages = [
  { value: 'en-US', says: 'English (US)' },
  { value: 'en-GB', says: 'English (UK)' },
] as const
const scopes = [
  { value: 'document', says: 'Whole document' },
  { value: 'paragraph', says: 'This paragraph' },
] as const
const backwards = (a: Suggestion, b: Suggestion): number => b.from - a.from

export function ProofingPart({ view }: Open): ReactNode {
  const version = usePartOfFile(view.host, (v) => v.version),
    may = usePart(view.followers, 'state', () => view.canEdit),
    here = usePart(view.followers, 'state', () => view.over.from.block)
  const [language, setLanguage] = useState<ProofLanguage>('en-US'),
    [scope, setScope] = useState<(typeof scopes)[number]['value']>('document'),
    [review, setReview] = useState<Page>(),
    [selected, setSelected] = useState<readonly string[]>([]),
    [ignored, setIgnored] = useState<readonly string[]>([])
  const block = scope === 'document' ? undefined : here,
    stale = review !== undefined && (review.version !== version || review.block !== block)
  const check = (offset: number): void => {
    const paragraphs = view.doc.paragraphs.filter((p) => block === undefined || idOf(p) === block),
      entries: Suggestion[] = []
    let i = 0
    for (const suggestion of suggestionsIn(view.doc, paragraphs, language)) {
      if (i++ < offset) continue
      entries.push(suggestion)
      if (entries.length > most) break
    }
    setReview({ version, block, offset, entries: entries.slice(0, most), more: entries.length > most })
    setSelected([])
    setIgnored([])
  }
  const apply = (): void => {
    if (review === undefined || stale) return
    const chosen = review.entries.filter((e) => selected.includes(e.at)).toSorted(backwards)
    const edits = chosen.map(({ block: at, replacement, from, to }) => setText(at, replacement, { from, to }))
    if (edits.length > 0 && view.edit(edits, 'Apply selected corrections')) setReview(undefined)
  }
  if (!may) return null
  const left = review?.entries.filter((e) => !ignored.includes(e.at)) ?? []
  return (
    <Part title="Review spelling">
      <Chosen
        says="Proofing language"
        value={language}
        options={languages}
        onChoose={(value) => {
          setLanguage(value)
          setReview(undefined)
        }}
      />
      <Chosen
        says="Review text in"
        value={scope}
        options={scopes}
        onChoose={(value) => {
          setScope(value)
          setReview(undefined)
        }}
      />
      <p className="ao-quiet">Checks common misspellings, repeated words and regional spellings on this device.</p>
      <Press
        says="Review spelling"
        onPress={() => {
          check(0)
        }}
      />
      {review === undefined ? null : stale ? (
        <p role="status">The document or your place changed. Review spelling again.</p>
      ) : (
        <>
          {left.length === 0 ? <p role="status">No remaining suggestions on this page.</p> : null}
          {left.map((s) => (
            <div key={s.at}>
              <Tick
                says={
                  s.kind === 'repetition'
                    ? `Remove repeated “${s.original.trim()}”`
                    : `${s.original} → ${s.replacement}`
                }
                on={selected.includes(s.at)}
                onTurn={(on) => {
                  setSelected(on ? [...selected, s.at] : selected.filter((at) => at !== s.at))
                }}
              />
              <div className="ao-row">
                <Press
                  look="plain"
                  says="Show"
                  onPress={() => {
                    view.choose({ from: { block: s.block, at: s.from }, to: { block: s.block, at: s.to } })
                  }}
                />
                <Press
                  look="plain"
                  says="Ignore"
                  onPress={() => {
                    setIgnored([...ignored, s.at])
                    setSelected(selected.filter((at) => at !== s.at))
                  }}
                />
              </div>
            </div>
          ))}
          <Press says="Apply selected corrections" off={selected.length === 0} onPress={apply} />
          {review.offset === 0 ? null : (
            <Press
              says="Previous suggestions"
              onPress={() => {
                check(review.offset - most)
              }}
            />
          )}
          {review.more ? (
            <Press
              says="More suggestions"
              onPress={() => {
                check(review.offset + most)
              }}
            />
          ) : null}
        </>
      )}
    </Part>
  )
}

import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import { Hyphenation, wordPolicy } from '../model/hyphenation.ts'
import { Amount, Part, Tick, type Open } from './panel-fields.tsx'
import { setSection } from './raw-edits.ts'

type Policy = NonNullable<ReturnType<typeof wordPolicy>>
interface Choices extends Open {
  readonly off: boolean
  readonly policy: Policy | undefined
}

export function WordBreakPanel({ view, policy, off }: Choices): ReactNode {
  const update = (next: Policy | null): void => {
    view.edit([setSection('all', { hyphenation: next })], 'Automatic hyphenation')
  }
  return (
    <Part title="Word breaks">
      <Tick
        says="Automatic hyphenation"
        off={off}
        on={policy !== undefined}
        onTurn={(enabled) => update(enabled ? { language: 'en-US', zone: 0, exceptions: [] } : null)}
      />
      {policy === undefined ? null : (
        <>
          <p>American English for all sections. The zone is the blank space allowed at the end of a line.</p>
          <Amount
            says="Hyphenation zone"
            value={policy.zone}
            least={0}
            most={1584}
            unit="pt"
            off={off}
            onDone={(zone) => update({ ...policy, zone })}
          />
          {off ? null : <Exceptions key={policy.exceptions.join(',')} policy={policy} update={update} />}
        </>
      )}
    </Part>
  )
}
function Exceptions({
  policy,
  update,
}: {
  readonly policy: Policy
  readonly update: (next: Policy) => void
}): ReactNode {
  const saved = policy.exceptions.join('\n')
  const [draft, change] = useState(saved)
  const [error, show] = useState(false)
  const apply = (): void => {
    const exceptions = draft
      .split(/\r?\n/)
      .map((word) => word.trim())
      .filter((word) => word !== '')
    const checked = readAs(Hyphenation, { ...policy, exceptions })
    show(Result.isFailure(checked))
    if (Result.isSuccess(checked)) {
      change(exceptions.join('\n'))
      update(checked.success)
    }
  }
  return (
    <div className="ao-writing">
      <label>
        Hyphenation exceptions
        <textarea
          aria-label="Hyphenation exceptions"
          className="ao-input"
          rows={3}
          maxLength={12500}
          value={draft}
          onChange={(event) => {
            change(event.currentTarget.value)
            show(false)
          }}
        />
      </label>
      <p>One word per line. Use hy-phen-ation to set breaks or hyphenation to keep the word together.</p>
      {error ? (
        <p role="alert">
          Check the spelling and remove duplicates. Use 5 to 64 letters per word and leave at least two letters before
          and three after a break. Limit the list to 128 words.
        </p>
      ) : null}
      <div className="ao-panel-buttons">
        <Press says="Apply exceptions" look="main" off={draft === saved} onPress={apply} />
      </div>
    </div>
  )
}

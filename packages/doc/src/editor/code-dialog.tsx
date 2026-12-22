import { useState, type ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { sampleOf } from '../model/code-sample.ts'
import { readBlockId } from '../model/ids.ts'
import { Chosen, type Open } from './panel-fields.tsx'
import { setText } from './raw-edits.ts'

const languages = [
  { value: 'plain', says: 'Plain text' },
  { value: 'json', says: 'JSON' },
] as const
const themes = [
  { value: 'light', says: 'Light' },
  { value: 'dark', says: 'Dark' },
] as const

export function CodeDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const [id] = useState(() => readBlockId(view.over.from.block))
  const paragraph = () => (id === undefined ? undefined : view.doc.find(id))
  const [original] = useState(paragraph)
  const [sample, setSample] = useState(() => (original === undefined ? undefined : sampleOf(view.doc, original)))
  const changed = usePart(view.followers, 'state', () => !view.canEdit || paragraph() !== original)
  const cancel = <Press says="Cancel" look="plain" onPress={close} />
  if (id === undefined || sample === undefined)
    return (
      <Question title="Code sample" onLeave={close} buttons={cancel}>
        Choose a body paragraph.
      </Question>
    )
  const { source, language, theme } = sample
  const apply = (): void => {
    if (!view.canEdit || paragraph() !== original) return
    close()
    view.edit([setText(id, sample)], 'Format code sample')
  }
  return (
    <Question
      title="Code sample"
      onLeave={close}
      buttons={
        <>
          {cancel}
          <Press says="Apply" look="main" off={source === '' || changed} onPress={apply} />
        </>
      }
    >
      <div className="ao-stack">
        <p className="ao-quiet">
          Applying this sample replaces the current paragraph. Tabs, spaces and line breaks stay in the code.
        </p>
        <label className="ao-field">
          Source code
          <textarea
            className="ao-input"
            wrap="off"
            style={{ fontFamily: '"Liberation Mono", monospace' }}
            rows={9}
            spellCheck={false}
            autoCapitalize="off"
            autoCorrect="off"
            value={source}
            onChange={(event) => setSample({ ...sample, source: event.currentTarget.value })}
          />
        </label>
        <Chosen
          says="Language"
          value={language}
          options={languages}
          onChoose={(language) => setSample({ ...sample, language })}
        />
        <Chosen says="Theme" value={theme} options={themes} onChoose={(theme) => setSample({ ...sample, theme })} />
        {changed ? <p role="alert">The paragraph or your access changed. Copy your draft before closing.</p> : null}
      </div>
    </Question>
  )
}

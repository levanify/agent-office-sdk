import { Press, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import type { NoteKind } from '../model/notes.ts'
import { footnoteRule, type NoteRule } from '../model/footnote-numbers.ts'
import { Chosen, Part, Written, type Open } from './panel-fields.tsx'
import { setSection } from './raw-edits.ts'

const styles = [
  { value: 'decimal', says: '1, 2, 3' },
  { value: 'upperRoman', says: 'I, II, III' },
  { value: 'lowerRoman', says: 'i, ii, iii' },
  { value: 'upperLetter', says: 'A, B, C' },
  { value: 'lowerLetter', says: 'a, b, c' },
] as const
const restarts = [
  { value: 'continuous', says: 'Continuous' },
  { value: 'eachSect', says: 'Each section' },
] as const
export function FootnotePanel({
  view,
  section,
  all,
  kind = 'footnote',
  off,
}: Open & {
  readonly kind?: NoteKind
  readonly section: number
  readonly all: boolean
  readonly off: boolean
}): ReactNode {
  const [errors, setErrors] = useState(0)
  const rule = useRead(view.host, ({ reader }) =>
    footnoteRule(reader, reader.sections.find((s) => s.number === section)?.properties, kind),
  )
  const title = kind === 'endnote' ? 'Endnote' : 'Footnote'
  const apply = (numbers: NoteRule | null): void => {
    const change = kind === 'footnote' ? { footnoteNumbers: numbers } : { endnoteNumbers: numbers }
    setErrors(0)
    view.edit([setSection(all ? 'all' : 'section ' + section, change)], title + ' numbering')
  }
  const editable =
    styles.some((v) => v.value === rule.format) && restarts.some((v) => v.value === rule.restart) && rule.start <= 3999
  return (
    <Part title={title + ' numbering'}>
      {editable ? (
        <>
          <Chosen
            says={title + ' format'}
            value={rule.format}
            options={styles}
            off={off}
            onChoose={(format) => apply({ ...rule, format })}
          />
          <Chosen
            says={'Restart ' + kind + 's'}
            value={rule.restart}
            options={restarts}
            off={off}
            onChoose={(restart) => apply({ ...rule, restart })}
          />
          {rule.placement === undefined ? null : (
            <Chosen
              says="Collect endnotes"
              value={rule.placement}
              options={
                [
                  { value: 'section', says: 'End of section' },
                  { value: 'document', says: 'End of document' },
                ] as const
              }
              off={off}
              onChoose={(placement) => apply({ ...rule, placement })}
            />
          )}
          <Written
            key={String(section) + '-' + String(errors)}
            says={'First ' + kind + ' number'}
            value={String(rule.start)}
            off={off}
            onDone={(text) => {
              const start = Number(text)
              if (!/^\d+$/.test(text) || start < 1 || start > 3999) {
                setErrors(errors + 1)
                return
              }
              apply({ ...rule, start })
            }}
          />
          {errors > 0 ? <p role="alert">Enter a whole number from 1 to 3,999.</p> : null}
        </>
      ) : (
        <>
          <p>Word uses a numbering option that this editor cannot reproduce.</p>
          <Press
            says={'Use decimal ' + kind + 's'}
            look="plain"
            off={off}
            onPress={() => apply({ ...rule, format: 'decimal', restart: 'continuous', start: 1 })}
          />
        </>
      )}
      <Press
        says={kind === 'footnote' ? 'Use document defaults' : 'Use document endnote defaults'}
        look="plain"
        off={off}
        onPress={() => apply(null)}
      />
    </Part>
  )
}

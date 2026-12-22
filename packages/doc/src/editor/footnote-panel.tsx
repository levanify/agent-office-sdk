import { Press, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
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
  off,
}: Open & { readonly section: number; readonly all: boolean; readonly off: boolean }): ReactNode {
  const [errors, setErrors] = useState(0)
  const rule = useRead(view.host, ({ reader }) =>
    footnoteRule(reader, reader.sections.find((s) => s.number === section)?.properties),
  )
  const apply = (footnoteNumbers: NoteRule | null): void => {
    setErrors(0)
    view.edit([setSection(all ? 'all' : 'section ' + section, { footnoteNumbers })], 'Footnote numbering')
  }
  const editable =
    styles.some((v) => v.value === rule.format) && restarts.some((v) => v.value === rule.restart) && rule.start <= 3999
  return (
    <Part title="Footnote numbering">
      {editable ? (
        <>
          <Chosen
            says="Footnote format"
            value={rule.format}
            options={styles}
            off={off}
            onChoose={(format) => apply({ ...rule, format })}
          />
          <Chosen
            says="Restart footnotes"
            value={rule.restart}
            options={restarts}
            off={off}
            onChoose={(restart) => apply({ ...rule, restart })}
          />
          <Written
            key={String(section) + '-' + String(errors)}
            says="First footnote number"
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
            says="Use decimal footnotes"
            look="plain"
            off={off}
            onPress={() => apply({ format: 'decimal', restart: 'continuous', start: 1 })}
          />
        </>
      )}
      <Press says="Use document defaults" look="plain" off={off} onPress={() => apply(null)} />
    </Part>
  )
}

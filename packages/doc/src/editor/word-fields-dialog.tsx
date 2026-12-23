import { useState, type ReactNode } from 'react'
import { Press, Question, useRead, usePart } from '@office/draw/editor'
import { fieldsFor } from '../model/word-fields.ts'
import { datePictures, instructions } from '../model/word-expressions.ts'
import { idOf } from '../model/tree.ts'
import { Chosen, type Open } from './panel-fields.tsx'
import { updateWordFields } from './raw-edits.ts'

type Kind = (typeof instructions)[number]
type Picture = (typeof datePictures)[number]
export function WordFieldsDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const revision = useRead(view.host, (file) => file.revision)
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const [original] = useState(() => {
    const at = view.over.to.block
    const inspect = fieldsFor(view.doc)
    const rows = view.doc.paragraphs.flatMap((p, i) =>
      inspect(p).map(({ name, info }, n) => ({
        name,
        info,
        selected: idOf(p) === at,
        number: i + 1,
        key: i + '-' + n,
      })),
    )
    return { at, revision, rows }
  })
  const [scope, setScope] = useState<'body' | 'paragraph'>('body')
  const [kind, setKind] = useState<'all' | Kind>('all')
  const [policy, setPolicy] = useState<'supported' | 'requireAll'>('supported')
  const [picture, setPicture] = useState<Picture>('yyyy-MM-dd')
  const stale = original.revision !== revision || !canEdit
  const rows = original.rows.filter(
    (row) => (scope === 'body' || row.selected) && (kind === 'all' || kind === row.name),
  )
  const held = rows.filter((row) => row.info.state === 'locked' || row.info.state === 'unsupported').length
  const submit = (input: Parameters<typeof updateWordFields>[0], says: string): void => {
    if (!view.canEdit || view.host.view().revision !== original.revision) return
    close()
    view.edit([updateWordFields(input)], says)
  }
  return (
    <Question
      title="Word fields"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press
            says="Add date"
            look="plain"
            off={stale}
            onPress={() => submit({ at: original.at, insertDate: picture }, 'Add date')}
          />
          <Press
            says="Refresh fields"
            look="main"
            off={stale || held === rows.length || (policy === 'requireAll' && held > 0)}
            onPress={() =>
              submit(
                {
                  ...(scope === 'body' ? {} : { at: original.at }),
                  ...(kind === 'all' ? {} : { instructions: [kind] }),
                  updatePolicy: policy,
                },
                'Refresh Word fields',
              )
            }
          />
        </>
      }
    >
      <div className="ao-stack">
        <p>Dates and times follow the workspace clock. Add a date at the end of this paragraph.</p>
        <Chosen
          says="Date format"
          value={picture}
          options={datePictures.map((value) => ({ value, says: value }))}
          onChoose={setPicture}
        />
        <Chosen
          says="Refresh in"
          value={scope}
          options={[
            { value: 'body', says: 'Document body' },
            { value: 'paragraph', says: 'Current paragraph' },
          ]}
          onChoose={setScope}
        />
        <Chosen
          says="Instruction"
          value={kind}
          options={[{ value: 'all', says: 'All fields' }, ...instructions.map((value) => ({ value, says: value }))]}
          onChoose={setKind}
        />
        <Chosen
          says="Locked or unsupported fields"
          value={policy}
          options={[
            { value: 'supported', says: 'Keep saved answers' },
            { value: 'requireAll', says: 'Stop the refresh' },
          ]}
          onChoose={setPolicy}
        />
        {stale ? <p>The document changed. Reopen Word fields before making changes.</p> : null}
        {rows.length === 0 ? (
          <p>No matching fields.</p>
        ) : (
          <p>
            {rows.length} fields · {held} locked or unsupported. Page numbers follow the layout.
          </p>
        )}
        {canEdit && !stale
          ? rows.map(({ key, info, number }) => (
              <div key={key} className="ao-stack">
                <b>
                  Paragraph {number} · {info.state}
                </b>
                <code>{info.code}</code>
                <span>Saved answer · {info.cached === '' ? 'Empty' : info.cached}</span>
              </div>
            ))
          : null}
      </div>
    </Question>
  )
}

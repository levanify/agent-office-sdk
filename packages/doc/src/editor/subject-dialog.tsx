import { useState, type ReactNode } from 'react'
import { Press, Question, useRead, usePart } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { subjectInfo, subjectLevels, type SortLanguage } from '../model/index-marks.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { setSubjectIndex } from './raw-edits.ts'

function subjects(doc: DocReader) {
  let locale: SortLanguage | undefined
  const marks = doc.blocks.flatMap((block) => {
    if (block.kind !== 'paragraph') return []
    const info = subjectInfo(block.element)
    if (info.subjectCollation !== undefined) locale = info.subjectCollation
    return (info.subjectMarks ?? []).map((mark) => ({
      ...mark,
      at: block.id,
      says: mark.levels.join(' › ') + ' · paragraph ' + block.number,
    }))
  })
  return { locale, marks }
}
export function SubjectDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const revision = useRead(view.host, (file) => file.revision)
  const [original] = useState(() => ({ revision, at: view.over.to.block, ...subjects(view.doc) }))
  const [subject, setSubject] = useState(''),
    [sub, setSub] = useState(''),
    [third, setThird] = useState('')
  const [collation, setCollation] = useState<SortLanguage>(original.locale ?? 'en')
  const [mark, select] = useState(original.marks[0]?.name ?? '')
  const [confirm, setConfirm] = useState(false)
  const selected = original.marks.find((item) => item.name === mark)
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const stale = original.revision !== revision || !canEdit
  const checked = subjectLevels.safeParse([
    subject,
    ...(sub.trim() === '' && third.trim() === '' ? [] : [sub]),
    ...(third.trim() === '' ? [] : [third]),
  ])
  const submit = (fields: Parameters<typeof setSubjectIndex>[0], says: string): void => {
    if (!view.canEdit || original.revision !== view.host.view().revision) return
    close()
    view.edit([setSubjectIndex(fields)], says)
  }
  const title = 'Subject index'
  const cancel = <Press says="Cancel" look="plain" onPress={close} />
  const warning = stale ? <p>The document changed. Reopen the index to review the current marks.</p> : null
  if (confirm)
    return (
      <Question
        title={title}
        onLeave={close}
        buttons={
          <>
            {cancel}
            <Press
              says="Remove index and marks"
              look="main"
              off={stale}
              onPress={() => submit({ remove: true }, 'Remove subject index')}
            />
          </>
        }
      >
        <p>
          Remove the generated subject index and all {original.marks.length} marks? The marked paragraphs will stay.
        </p>
        {warning}
      </Question>
    )
  return (
    <Question
      title={title}
      onLeave={close}
      buttons={
        <>
          {cancel}
          <Press
            says="Mark subject"
            look="main"
            off={stale || !checked.success}
            onPress={() => {
              if (checked.success) submit({ at: original.at, levels: checked.data, collation }, 'Mark subject')
            }}
          />
        </>
      }
    >
      <div className="ao-stack">
        <p className="ao-quiet">Mark the start of this paragraph. Add up to two subentries to narrow the subject.</p>
        <Entry says="Subject" value={subject} onChange={setSubject} />
        <div className="ao-pair">
          <Entry says="Subentry" value={sub} onChange={setSub} />
          <Entry says="Third level" value={third} onChange={setThird} />
        </div>
        <Chosen
          says="Sort order"
          value={collation}
          options={[
            { value: 'en', says: 'English' },
            { value: 'de', says: 'German phonebook' },
            { value: 'sv', says: 'Swedish' },
          ]}
          onChoose={setCollation}
        />
        {selected === undefined ? null : (
          <>
            <Chosen
              says="Marked subject"
              value={mark}
              options={original.marks.map((item) => ({ value: item.name, says: item.says }))}
              onChoose={select}
            />
            <div className="ao-panel-buttons">
              <Press
                says="Go to paragraph"
                look="plain"
                off={stale}
                onPress={() => {
                  close()
                  view.goToPlace(selected.at)
                }}
              />
              <Press
                says="Remove mark"
                look="plain"
                off={stale}
                onPress={() =>
                  submit({ at: selected.at, levels: selected.levels, remove: true }, 'Remove subject mark')
                }
              />
            </div>
          </>
        )}
        {original.locale === undefined && selected === undefined ? null : (
          <div className="ao-panel-buttons">
            <Press
              says="Refresh index"
              look="plain"
              off={stale}
              onPress={() => submit({ collation }, 'Refresh subject index')}
            />
            <Press says="Remove index" look="plain" off={stale} onPress={() => setConfirm(true)} />
          </div>
        )}
        {warning}
      </div>
    </Question>
  )
}

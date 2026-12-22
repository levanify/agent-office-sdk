import { Press, Question } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { outcomeOf } from '../connection/library.ts'
import { Wrong } from '../controls/loads.tsx'
import { useConnection, useMe, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'

interface Options {
  readonly id: string
  readonly tags: readonly string[] | undefined
  readonly create: (
    title: string,
    tags: readonly string[] | undefined,
  ) => Promise<{ readonly id?: string | undefined; readonly approvalUrl?: string | undefined }>
}
export function BoardTemplate(options: Options): ReactNode {
  const [open, setOpen] = useState(false)
  const me = useMe()
  if (me?.onlyReads === true) return null
  return (
    <>
      <Press says={options.tags === undefined ? 'Save template' : 'Use template'} onPress={() => setOpen(true)} />
      {open ? <Form {...options} close={() => setOpen(false)} /> : null}
    </>
  )
}
function Form({ id, tags, create, close }: Options & { readonly close: () => void }): ReactNode {
  const [name, setName] = useState(''),
    [labels, setLabels] = useState('')
  const { finished, follow, library } = useConnection(),
    office = useOffice(),
    work = useWork()
  const publication = tags === undefined
  const selected = labels
    .split(',')
    .map((tag) => tag.trim())
    .filter((tag) => tag.length > 0)
  const invalid = selected.length > 32 || selected.some((tag) => tag.length > 64)
  const save = () =>
    work.run(async () => {
      await finished(id)
      const result = await create(name.trim(), publication ? selected : undefined)
      await library.refresh()
      follow(outcomeOf(result.approvalUrl), () => {
        close()
        if (result.id !== undefined) office.open(result.id)
      })
    })
  return (
    <Question
      title={publication ? 'Save a Board template' : 'Use this template'}
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" off={work.busy} onPress={close} />
          <Press
            says={publication ? 'Save privately' : 'Create Board'}
            look="main"
            off={work.busy || invalid || name.trim() === ''}
            onPress={save}
          />
        </>
      }
    >
      {work.failure === undefined ? null : <Wrong failure={work.failure} />}
      <p>
        {publication
          ? 'Save a read-only copy in My files. Search by name or tag to find it again.'
          : 'Create a private, editable copy in My files.'}
      </p>
      <label>
        {publication ? 'Template name' : 'Board name'}
        <input
          className="ao-input"
          disabled={work.busy}
          value={name}
          maxLength={255}
          onChange={(event) => setName(event.currentTarget.value)}
        />
      </label>
      {publication ? (
        <>
          <label>
            Template tags
            <input
              className="ao-input"
              value={labels}
              disabled={work.busy}
              placeholder="Weekly, planning"
              onChange={(event) => setLabels(event.currentTarget.value)}
            />
          </label>
          <p>Separate tags with commas.</p>
        </>
      ) : (
        <p>{tags.join(', ')}</p>
      )}
      {invalid ? <p role="alert">Use up to 32 tags of 64 characters each.</p> : null}
    </Question>
  )
}

import { useState, type ReactNode } from 'react'
import { Press, Question, useRead, usePart } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { aboutFragment, fragmentsIn } from '../model/fragments.ts'
import { readBlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { buildingBlock } from './raw-edits.ts'

function blocksHolding(doc: DocReader, paragraphs: readonly string[]): readonly string[] {
  const blocks = paragraphs.flatMap((address) => {
    const id = readBlockId(address),
      path = id === undefined ? [] : (doc.storyOf(id)?.pathTo(id) ?? []),
      top = path.find((e) => e.name === 'w:tbl' || e.name === 'w:p')
    return top === undefined ? [] : (idOf(top) ?? [])
  })
  return [...new Set(blocks)]
}
export function FragmentsDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const revision = useRead(view.host, (file) => file.revision)
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const [original] = useState(() => ({
    revision,
    blocks: blocksHolding(view.doc, view.chosenParagraphs),
    library: fragmentsIn(view.doc).map(aboutFragment),
  }))
  const [name, choose] = useState(original.library[0]?.fragment.name ?? '')
  const [fresh, setFresh] = useState('')
  const [values, setValues] = useState<Readonly<Record<string, string>>>({})
  const chosen = original.library.find((item) => item.fragment.name === name),
    exists = original.library.some((item) => item.fragment.name === fresh.trim()),
    after = original.blocks.at(-1),
    stale = original.revision !== revision || !canEdit
  const submit = (input: Parameters<typeof buildingBlock>[0], says: string): void => {
    if (!view.canEdit || view.host.view().revision !== original.revision) return
    close()
    view.edit([buildingBlock(input)], says)
  }
  return (
    <Question
      title="Fragments"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press
            says={exists ? 'Replace fragment' : 'Save fragment'}
            look="plain"
            off={stale || fresh.trim() === '' || original.blocks.length === 0}
            onPress={() =>
              submit(
                { library: fresh.trim(), blocks: original.blocks, ...(exists ? { replace: true } : {}) },
                'Save a fragment',
              )
            }
          />
          <Press
            says="Insert copy"
            look="main"
            off={stale || chosen === undefined || after === undefined}
            onPress={() => {
              if (chosen === undefined || after === undefined) return
              const parameters = Object.fromEntries(chosen.fragment.parameters.map((key) => [key, values[key] ?? '']))
              submit({ library: chosen.fragment.name, where: { after }, parameters }, 'Insert a fragment')
            }}
          />
        </>
      }
    >
      <div className="ao-stack">
        <p className="ao-quiet">Save the selected paragraphs and tables, or insert a saved copy after them.</p>
        <Entry says="New name" value={fresh} onChange={setFresh} />
        {chosen === undefined ? (
          <p>This document has no saved fragments.</p>
        ) : (
          <>
            <Chosen
              says="Saved fragment"
              value={name}
              options={original.library.map(({ fragment }) => ({ value: fragment.name, says: fragment.name }))}
              onChoose={choose}
            />
            <p>{chosen.text}</p>
            {chosen.fragment.parameters.map((key) => (
              <Entry
                key={key}
                says={key}
                value={values[key] ?? ''}
                onChange={(text) => setValues({ ...values, [key]: text })}
              />
            ))}
            <div className="ao-panel-buttons">
              <Press
                says="Remove fragment"
                look="plain"
                off={stale}
                onPress={() => submit({ library: chosen.fragment.name, remove: true }, 'Remove a fragment')}
              />
            </div>
          </>
        )}
        {stale ? <p>The document changed. Reopen Fragments to read the current library.</p> : null}
      </div>
    </Question>
  )
}

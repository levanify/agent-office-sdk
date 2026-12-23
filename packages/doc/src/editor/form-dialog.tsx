import { useState, type ReactNode } from 'react'
import { Press, Question, usePart, useRead } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { choiceOf, type WordChoice } from '../model/word-choices.ts'
import { Binding, restrictedForm } from '../model/word-forms.ts'
import { Chosen, Entry, Tick, type Open } from './panel-fields.tsx'
import { control, form } from './raw-edits.ts'

interface Dropdown {
  readonly at: string
  readonly text: string
}
interface Answer {
  readonly at: string
  readonly binding: string
  readonly choice: WordChoice
  readonly mixed: boolean
}
const dropdownsOf = (doc: DocReader): readonly Dropdown[] =>
  doc.blocks.flatMap((b) =>
    b.kind === 'paragraph' && choiceOf(b.element) !== undefined
      ? [{ at: b.id, text: doc.inline(b.element).text.trim() }]
      : [],
  )
function answersOf(doc: DocReader): readonly Answer[] {
  const fields = restrictedForm(doc)?.fields ?? []
  return [...Map.groupBy(fields, (f) => f.binding)].flatMap(([binding, [first, ...others]]) =>
    first === undefined
      ? []
      : [
          {
            at: first.block,
            binding,
            choice: first.choice,
            mixed: others.some((f) => f.choice.selected !== first.choice.selected),
          },
        ],
  )
}
type Dialog = Open & { readonly close: () => void }
function useStart<T>({ view }: Open, read: (doc: DocReader) => T) {
  const [start] = useState(() => ({ version: view.doc.version, found: read(view.doc) }))
  const changed = usePart(view.followers, 'state', () => view.doc.version !== start.version || !view.canEdit)
  return { found: start.found, changed }
}
const Changed = (): ReactNode => <p role="alert">The document changed. Reopen the form to continue.</p>
function MakeForm({ view, close }: Dialog): ReactNode {
  const { found, changed } = useStart({ view }, dropdownsOf)
  const [bindings, bind] = useState<ReadonlyMap<string, string>>(new Map())
  const fields = [...bindings].map(([at, binding]) => ({ at, binding }))
  const valid = fields.length > 0 && fields.length <= 100 && fields.every((f) => Binding.safeParse(f.binding).success)
  const save = (): void => {
    if (!changed && valid && view.edit([form(fields)], 'Protect form')) close()
  }
  return (
    <Question
      title="Protected form"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press says="Protect form" look="main" off={changed || !valid} onPress={save} />
        </>
      }
    >
      <div className="ao-stack">
        <p className="ao-quiet">
          Tick the dropdowns that people may fill in. Everything else stays as it is until you stop protection. Fields
          with the same binding always change together.
        </p>
        {changed ? <Changed /> : null}
        {found.length === 0 ? <p>Add a choice or status to a paragraph first.</p> : null}
        {found.map(({ at, text }, i) => {
          const binding = bindings.get(at)
          return (
            <div className="ao-bar-part" key={at}>
              <Tick
                says={text}
                on={binding !== undefined}
                onTurn={(on) =>
                  bind(new Map(on ? [...bindings, [at, 'field' + (i + 1)]] : [...bindings].filter(([of]) => of !== at)))
                }
              />
              {binding === undefined ? null : (
                <Entry
                  says={'Binding ' + (i + 1)}
                  value={binding}
                  onChange={(name) => bind(new Map([...bindings, [at, name]]))}
                />
              )}
            </div>
          )
        })}
        {valid || fields.length === 0 ? null : (
          <p role="alert">Start each binding with a letter. Use up to 32 letters, digits and underscores.</p>
        )}
      </div>
    </Question>
  )
}
function FillForm({ view, close }: Dialog): ReactNode {
  const { found, changed } = useStart({ view }, answersOf)
  const owns = useRead(view.host, () => view.host.memberDirectory !== undefined)
  const [picked, pick] = useState<ReadonlyMap<string, string>>(new Map())
  const answers = found.flatMap(({ at, binding, choice, mixed }) => {
    const value = picked.get(binding)
    return value === undefined || (value === choice.selected && !mixed) ? [] : [control(at, value)]
  })
  const save = (): void => {
    if (!changed && answers.length > 0 && view.edit(answers, 'Fill in form')) close()
  }
  const stop = (): void => {
    if (!changed && view.edit([form()], 'Stop form protection')) close()
  }
  return (
    <Question
      title="Protected form"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          {owns && found.length > 0 ? (
            <Press says="Stop protection" look="danger" off={changed} onPress={stop} />
          ) : null}
          <Press says="Save answers" look="main" off={changed || answers.length === 0} onPress={save} />
        </>
      }
    >
      <div className="ao-stack">
        {changed ? <Changed /> : null}
        {found.length === 0 ? (
          <p>This file has Word protection that cannot be managed here, so its content stays as it is.</p>
        ) : null}
        {found.map(({ binding, choice, mixed }) => (
          <div key={binding}>
            <Chosen
              says={binding}
              value={picked.get(binding) ?? choice.selected}
              options={choice.options.map(({ value, label }) => ({ value, says: label }))}
              onChoose={(value) => pick(new Map([...picked, [binding, value]]))}
            />
            {mixed ? (
              <p className="ao-quiet">These fields hold different answers. Choosing one sets them all.</p>
            ) : null}
          </div>
        ))}
      </div>
    </Question>
  )
}
export function FormDialog({ view, close }: Dialog): ReactNode {
  const [restricted] = useState(() => restrictedForm(view.doc) !== undefined)
  return restricted ? <FillForm view={view} close={close} /> : <MakeForm view={view} close={close} />
}

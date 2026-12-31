import { Result } from 'effect'
import { readAs } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Press, Question, useRead } from '@office/draw/editor'
import type { DocReader } from '../model/doc.ts'
import { useAnswers, useCanEdit, useDocumentNow } from './answers-to-fields.ts'
import { choiceOf, type WordChoice } from '../model/word-choices.ts'
import { Binding, restrictedForm } from '../model/word-forms.ts'
import { Chosen, Entry, Tick, type Open } from './panel-fields.tsx'
import { control, form } from './raw-edits.ts'

interface Field {
  readonly at: string
  readonly choice: WordChoice
  readonly mixed: boolean
}
const dropdownsOf = (doc: DocReader): ReadonlyMap<string, string> =>
  new Map(
    doc.blocks.flatMap((b) =>
      b.kind === 'paragraph' && choiceOf(b.element) !== undefined
        ? [[b.id, doc.inline(b.element).text.trim()] as const]
        : [],
    ),
  )
function fieldsOf(doc: DocReader): ReadonlyMap<string, Field> {
  const fields = restrictedForm(doc)?.fields ?? []
  return new Map(
    [...Map.groupBy(fields, (f) => f.binding)].flatMap(([binding, [first, ...others]]) => {
      if (first === undefined) return []
      const mixed = others.some((f) => f.choice.selected !== first.choice.selected)
      return [[binding, { at: first.block, choice: first.choice, mixed }] as const]
    }),
  )
}
type Dialog = Open & { readonly close: () => void }
const Changed = (): ReactNode => <p role="alert">The document changed. Reopen the form to continue.</p>
function MakeForm({ view, close }: Dialog): ReactNode {
  const dropdowns = useAnswers<string, string>(useDocumentNow(view, dropdownsOf)),
    bindings = dropdowns.answers,
    changed = !useCanEdit(view) || dropdowns.changed
  const fields = [...bindings].map(([at, binding]) => ({ at, binding }))
  const valid =
    fields.length > 0 && fields.length <= 100 && fields.every((f) => Result.isSuccess(readAs(Binding, f.binding)))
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
        {dropdowns.fields.size === 0 ? <p>Add a choice or status to a paragraph first.</p> : null}
        {[...dropdowns.fields].map(([at, text], i) => {
          const binding = bindings.get(at)
          return (
            <div className="ao-bar-part" key={at}>
              <Tick
                says={text}
                on={binding !== undefined}
                onTurn={(on) => {
                  if (on) dropdowns.give(at, text, 'field' + (i + 1))
                  else dropdowns.takeBack(at)
                }}
              />
              {binding === undefined ? null : (
                <Entry
                  says={'Binding ' + (i + 1)}
                  value={binding}
                  onChange={(name) => dropdowns.give(at, text, name)}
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
  const {
      fields,
      answers: picked,
      changed: overtaken,
      give,
    } = useAnswers<Field, string>(useDocumentNow(view, fieldsOf)),
    canEdit = useCanEdit(view),
    changed = !canEdit || overtaken
  const owns = useRead(view.host, () => view.host.memberDirectory !== undefined)
  const answers = [...fields].flatMap(([binding, { at, choice, mixed }]) => {
    const value = picked.get(binding)
    return value === undefined || (value === choice.selected && !mixed) ? [] : [control(at, value)]
  })
  const save = (): void => {
    if (!changed && answers.length > 0 && view.edit(answers, 'Fill in form')) close()
  }
  const stop = (): void => {
    if (canEdit && view.edit([form()], 'Stop form protection')) close()
  }
  return (
    <Question
      title="Protected form"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          {owns && fields.size > 0 ? (
            <Press says="Stop protection" look="danger" off={!canEdit} onPress={stop} />
          ) : null}
          <Press says="Save answers" look="main" off={changed || answers.length === 0} onPress={save} />
        </>
      }
    >
      <div className="ao-stack">
        {changed ? <Changed /> : null}
        {fields.size === 0 ? (
          <p>This file has Word protection that cannot be managed here, so its content stays as it is.</p>
        ) : null}
        {[...fields].map(([binding, field]) => (
          <div key={binding}>
            <Chosen
              says={binding}
              value={picked.get(binding) ?? field.choice.selected}
              options={field.choice.options.map(({ value, label }) => ({ value, says: label }))}
              onChoose={(value) => give(binding, field, value)}
            />
            {field.mixed ? (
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

import { usePart } from '@office/draw/editor'
import { useState } from 'react'
import type { DocReader } from '../model/doc.ts'
import type { DocView } from './doc-view.ts'

export const same = (one: unknown, other: unknown): boolean => JSON.stringify(one) === JSON.stringify(other)
function oncePerVersion<Value>(view: DocView, read: (doc: DocReader) => Value): () => Value {
  let last: { readonly doc: DocReader; readonly version: number; readonly value: Value } | undefined
  return () => {
    const { doc } = view
    if (last?.doc !== doc || last.version !== doc.version) last = { doc, version: doc.version, value: read(doc) }
    return last.value
  }
}
export function useDocumentNow<Value>(view: DocView, read: (doc: DocReader) => Value): Value {
  const [now] = useState(() => oncePerVersion(view, read))
  return usePart(view.followers, 'state', now)
}
export const useCanEdit = (view: DocView): boolean => usePart(view.followers, 'state', () => view.canEdit)
interface Given<Field, Answer> {
  readonly field: Field
  readonly answer: Answer
}
export function useAnswers<Field, Answer>(now: ReadonlyMap<string, Field>) {
  const [given, setGiven] = useState<ReadonlyMap<string, Given<Field, Answer>>>(new Map())
  const gone = [...given].flatMap(([name, { field }]) => (now.has(name) ? [] : [[name, field] as const]))
  return {
    fields: new Map([...now, ...gone]),
    answers: new Map([...given].map(([name, { answer }]) => [name, answer])),
    changed: [...given].some(([name, { field }]) => !same(now.get(name), field)),
    give: (name: string, shown: Field, answer: Answer): void => {
      setGiven(new Map([...given, [name, { field: given.get(name)?.field ?? shown, answer }]]))
    },
    takeBack: (name: string): void => {
      setGiven(new Map([...given].filter(([of]) => of !== name)))
    },
  }
}

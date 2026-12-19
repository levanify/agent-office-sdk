import { useDeferredValue, type ReactNode } from 'react'

const firstScreen = 60
export function Rows<T>({ of, children }: { readonly of: readonly T[]; readonly children: (row: T) => ReactNode }): ReactNode {
  const isFirstShown = useDeferredValue(true, false)
  return <ul className="ao-rows">{(isFirstShown ? of : of.slice(0, firstScreen)).map(children)}</ul>
}

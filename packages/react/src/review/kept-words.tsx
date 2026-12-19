import type { ReactNode } from 'react'
import type { HasMargin } from '@office/draw'
import { IconPress, type Kept } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { ToCopy } from '../controls/to-copy.tsx'
import { useConnection } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { plainWords } from './plain-words.ts'

export function KeptWords({ host }: { readonly host: WorkHost<HasMargin> }): ReactNode {
  const { kept, ended } = useStore(host)
  return <Unsaved kept={kept} onForget={ended === 'checking' ? undefined : host.forgetKept} />
}
export function KeptWithout({ id }: { readonly id: string }): ReactNode {
  const { kept, forgetKept } = useConnection()
  return <Unsaved kept={useStore(kept).get(id) ?? []} onForget={() => { forgetKept(id) }} />
}
function Unsaved({ kept, onForget }: { readonly kept: readonly Kept[]; readonly onForget: (() => void) | undefined }): ReactNode {
  if (kept.length === 0) return null
  return <section className="ao-unsaved" role="alert" aria-label="What you typed and was not saved">
    <header><p><b>This was not saved.</b> Copy it if you need it</p>{onForget === undefined ? null : <IconPress says="I do not need it" icon="close" onPress={onForget} />}</header>
    <ul>{[...new Set(kept.map(({ text }) => text))].map((text) => <li key={text}><ToCopy says="what you typed" text={text} /></li>)}</ul>
    {[...new Set(kept.flatMap(({ message }) => message ?? []))].map((message) => <p key={message} className="ao-hint">{plainWords(message)}</p>)}
  </section>
}

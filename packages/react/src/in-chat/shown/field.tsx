import type { CSSProperties, ReactNode } from 'react'
import { hasLeft, takesKeys } from '../host/keys-taken.ts'
import type { ChatSession } from '../session/chat-session.ts'

interface FieldProps { readonly session: ChatSession; readonly text: string; readonly says: string; readonly style: CSSProperties; readonly lines: boolean; readonly sent?: () => void }
export function Field({ session, text, says, style, lines, sent }: FieldProps): ReactNode {
  const common = {
    className: 'chat-field', style, value: text, 'aria-label': says, spellCheck: false,
    onBlur: (event: { readonly currentTarget: HTMLElement }) => { if (hasLeft(event.currentTarget)) session.send() },
    onKeyDown: (event: { readonly key: string; readonly shiftKey: boolean; readonly metaKey: boolean; readonly ctrlKey: boolean; readonly nativeEvent: { readonly isComposing: boolean }; readonly preventDefault: () => void; readonly stopPropagation: () => void }) => {
      event.stopPropagation()
      if (event.nativeEvent.isComposing) return
      if (event.key === 'Escape') { event.preventDefault(); session.does({ kind: 'cancel' }) }
      if (event.key === 'Enter' && (!lines || event.metaKey || event.ctrlKey)) { event.preventDefault(); session.send(); sent?.() }
    },
  }
  return lines
    ? <textarea ref={takesKeys} {...common} onChange={(event) => { session.does({ kind: 'type', text: event.target.value }) }} />
    : <input ref={takesKeys} {...common} onChange={(event) => { session.does({ kind: 'type', text: event.target.value }) }} />
}

import { createContext, use, useState, type MouseEvent, type ReactNode, type SyntheticEvent } from 'react'
import { asQuestion } from './hooks/as-question.ts'

const KeysAfterwards = createContext<() => void>(() => undefined)
export function QuestionRoom({
  keysAfterwards,
  children,
}: {
  readonly keysAfterwards: () => void
  readonly children: ReactNode
}): ReactNode {
  return <KeysAfterwards value={keysAfterwards}>{children}</KeysAfterwards>
}
const stay = (event: MouseEvent): void => {
  if (event.target === event.currentTarget) event.preventDefault()
}
export function Question({
  title,
  children,
  buttons,
  onLeave,
  stays,
}: {
  readonly title: string
  readonly children?: ReactNode
  readonly buttons: ReactNode
  readonly onLeave: () => void
  readonly stays?: boolean
}): ReactNode {
  const keysAfterwards = use(KeysAfterwards),
    [ask] = useState(() => asQuestion(keysAfterwards)),
    leave = (event: SyntheticEvent): void => {
      if (event.target === event.currentTarget) onLeave()
    }
  return (
    <dialog
      ref={ask}
      className="ao-question"
      tabIndex={-1}
      aria-label={title}
      onMouseDown={stay}
      onCancel={(event) => {
        if (stays === true) event.preventDefault()
        else leave(event)
      }}
      onClose={(event) => {
        const box = event.currentTarget
        if (box.open) return
        if (stays !== true) leave(event)
        else if (box.isConnected) box.showModal()
      }}
    >
      <h2>{title}</h2>
      {children}
      <div className="ao-question-buttons">{buttons}</div>
    </dialog>
  )
}

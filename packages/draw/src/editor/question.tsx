import type { MouseEvent, ReactNode } from 'react'
import { asQuestion } from './hooks/as-question.ts'

const stay = (event: MouseEvent): void => { if (event.target === event.currentTarget) event.preventDefault() }
export function Question({ title, children, buttons, onLeave }: { readonly title: string; readonly children?: ReactNode; readonly buttons: ReactNode; readonly onLeave: () => void }): ReactNode {
  return <dialog ref={asQuestion} className="ao-question" tabIndex={-1} aria-label={title} onMouseDown={stay} onClose={({ currentTarget }) => { if (!currentTarget.open) onLeave() }}>
    <h2>{title}</h2>{children}<div className="ao-question-buttons">{buttons}</div>
  </dialog>
}

import { isRefusal, refuse, type actions, type Refusal } from '@office/core'
import type { z } from 'zod'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { SharedSelections } from '../live/shared-selections.ts'
import type { Answer, Call } from './handler.ts'

type Coedit = Extract<z.output<typeof actions.session.input>['command'], { readonly action: 'deck.coedit' }>
type Shared = Exclude<ReturnType<SharedSelections['repeat']>, Refusal>

function asked(command: Coedit): Parameters<SharedSelections['change']>[3] {
  switch (command.step) {
    case 'join':
      return { action: 'join', selection: command.selection, baseRevision: command.revision }
    case 'observe':
      return { action: 'observe', session: command.session }
    case 'select':
      return {
        action: 'select',
        session: command.session,
        sequence: command.sequence,
        selection: command.selection,
        baseRevision: command.revision,
      }
    case 'leave':
      return { action: 'leave', session: command.session, sequence: command.sequence }
  }
}
function answer({ status, revision, selection, people = [], ...session }: Shared): Answer['body'] {
  return {
    ...session,
    status: status === 'left' ? 'closed' : 'active',
    screen: { revision, ...(selection === undefined ? {} : { selection }), collaborators: people },
  }
}
export function coedit(
  selections: SharedSelections,
  work: Work,
  opened: Opened,
  call: Call,
  command: Coedit,
): Answer['body'] | Refusal {
  if (opened.type.name !== 'deck') return refuse('unsupported', 'Select a deck to share a slide selection')
  const body = selections.change(work, opened, call, asked(command))
  return isRefusal(body) ? body : answer(body)
}
export function coeditAgain(selections: SharedSelections, opened: Opened, call: Call): Answer['body'] | Refusal {
  const body = selections.repeat(opened, call)
  return isRefusal(body) ? body : answer(body)
}

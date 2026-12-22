import type { IconName } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import type { Look } from './look.ts'
export type Needs = 'edit' | 'shapes' | 'two' | 'three' | 'group' | 'picture' | 'text' | 'cells' | 'slide' | 'nothing'
export interface Command {
  readonly says: string
  readonly icon?: IconName
  readonly keys?: readonly string[]
  readonly on?: (look: Look) => boolean
  readonly needs: Needs
  readonly uses?: string
  readonly run: (view: DeckView) => void
}

export function mayRun(look: Look, { needs }: Command): boolean {
  const { canEdit, shapes, cells } = look
  switch (needs) {
    case 'nothing':
      return true
    case 'edit':
      return canEdit
    case 'slide':
      return canEdit && look.slides > 0
    case 'shapes':
      return canEdit && shapes.length > 0
    case 'two':
      return canEdit && shapes.length > 1
    case 'three':
      return canEdit && shapes.length > 2
    case 'group':
      return canEdit && shapes.some((s) => s.kind === 'group')
    case 'picture':
      return canEdit && shapes.length === 1 && shapes[0]?.kind === 'picture'
    case 'text':
      return canEdit && (look.writing || look.text !== undefined)
    case 'cells':
      return canEdit && cells !== undefined
  }
}

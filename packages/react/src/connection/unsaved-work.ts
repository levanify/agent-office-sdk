import type { Lost } from '@office/core'
import type { Drafts, Kept } from '@office/draw/editor'

export function unsavedWork(
  kept: readonly Kept[],
  drafts: Drafts,
  lost: readonly Lost[],
  waiting: readonly Pick<Lost, 'changeId' | 'says'>[],
): readonly Kept[] {
  const unsaved = waiting
    .filter(({ changeId, says }) => says !== '' && !drafts.owns(changeId))
    .map(({ says }) => ({ place: '', text: says, message: 'This was not saved' }))
  return [...kept, ...drafts.kept, ...lost.map(({ says, message }) => ({ place: '', text: says, message })), ...unsaved]
}

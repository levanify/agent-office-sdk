import type { ReactNode } from 'react'
import { IconPress, isApple, usePartOfFile } from '@office/draw/editor'
import { run } from './commands.ts'
import { shownKeys } from './grid-keys.ts'
import type { SheetView } from './sheet-view.ts'

export function HistoryControls({ view }: { readonly view: SheetView }): ReactNode {
  const canUndo = usePartOfFile(view.host, (v) => v.canUndo),
    canRedo = usePartOfFile(view.host, (v) => v.canRedo),
    apple = isApple()
  return (
    <>
      <IconPress
        says={`Undo (${shownKeys('undo', apple) ?? ''})`}
        icon="undo"
        off={!canUndo}
        onPress={() => {
          run(view, 'undo')
        }}
      />
      <IconPress
        says={`Redo (${shownKeys('redo', apple) ?? ''})`}
        icon="redo"
        off={!canRedo}
        onPress={() => {
          run(view, 'redo')
        }}
      />
    </>
  )
}

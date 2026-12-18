// How components follow a file. Drawing only looks something up. React follows after it has drawn, and stops when the component goes.
import { useSyncExternalStore } from 'react'
import type { OpenFile } from './file.ts'
import type { CellId } from './states.ts'
import type { View } from './view.ts'
export const useDoing = (file: OpenFile) => useSyncExternalStore((go) => file.follow('doing', go), file.editor).doing
export const useQuestion = (file: OpenFile) => useSyncExternalStore((go) => file.follow('question', go), file.question)
export const useMayReturn = (file: OpenFile) => useSyncExternalStore((go) => file.follow('question', go), file.mayReturn)
export const useChosen = (file: OpenFile) => useSyncExternalStore((go) => file.follow('chosen', go), file.chosen)
export const useCell = (file: OpenFile, id: CellId) => useSyncExternalStore((go) => file.follow(id, go), () => file.cell(id))
export const useIsChosen = (file: OpenFile, id: CellId) => useSyncExternalStore((go) => file.follow(`at ${id}`, go), () => file.chosen() === id)
export const useRow = (view: View, line: number) => useSyncExternalStore((go) => view.followRow(line, go), () => view.row(line))

export interface SheetFrameInput {
  readonly parent: string
  readonly artifact: string
  readonly range: string
  readonly refresh: ((revision: number) => void) | undefined
  readonly returnFocus: () => void
}

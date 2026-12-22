export interface SheetFrameInput {
  readonly parent: string
  readonly artifact: string
  readonly at: string
  readonly range: string
  readonly refresh: ((revision: number) => boolean) | undefined
  readonly returnFocus: () => void
}

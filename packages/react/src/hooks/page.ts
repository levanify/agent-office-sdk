import { Lifetime } from '@office/draw/editor'

export const copyText = (text: string): Promise<void> => navigator.clipboard.writeText(text)
export const goTo = (address: string): void => {
  window.location.assign(address)
}
export function startDownload(address: string): void {
  const link = document.createElement('a')
  link.href = address
  link.download = ''
  document.body.append(link)
  link.click()
  link.remove()
}
export const saveText = (name: string, text: string): void => {
  saveFile(name, new Blob([text], { type: 'application/json' }))
}
export function saveFile(name: string, file: Blob): void {
  const address = URL.createObjectURL(file),
    link = document.createElement('a')
  link.href = address
  link.download = name
  link.click()
  URL.revokeObjectURL(address)
}
export const showsFile =
  (file: Blob, page: number | undefined) =>
  (frame: HTMLIFrameElement | null): (() => void) | undefined => {
    if (frame === null) return undefined
    const address = URL.createObjectURL(file)
    frame.src = page === undefined ? address : `${address}#page=${page}`
    return () => {
      URL.revokeObjectURL(address)
    }
  }
export function openBeside(file: Blob, page: number | undefined): void {
  const address = URL.createObjectURL(file)
  window.open(page === undefined ? address : `${address}#page=${page}`, '_blank', 'noopener')
}
export interface ArrivalWords {
  readonly key: string | undefined
  readonly invite: string | undefined
  readonly email: string | undefined
  readonly trial: string | undefined
}
export function arrivalWords(): ArrivalWords {
  const words = new URLSearchParams(window.location.hash.slice(1))
  return {
    key: words.get('key') ?? undefined,
    invite: words.get('invite') ?? undefined,
    email: words.get('email') ?? undefined,
    trial: words.get('trial') ?? undefined,
  }
}
export const forgetArrivalWords = (): void => {
  if (window.location.hash !== '')
    window.history.replaceState(null, '', window.location.pathname + window.location.search)
}
export const hereAfterSignIn = (): string => window.location.pathname + window.location.search
export const loadPageAgain = (): void => {
  window.location.reload()
}
export const originOf = (server: string): string => new URL(server, window.location.href).origin
export const chooseAll = (field: HTMLInputElement | null): void => {
  field?.focus()
  field?.select()
}

export function filesChosen(endings: string, then: (files: readonly File[]) => void): void {
  const field = document.createElement('input'),
    life = new Lifetime()
  field.type = 'file'
  field.multiple = true
  field.accept = endings
  life.listen<HTMLElementEventMap, 'change'>(field, 'change', () => {
    life.close()
    then([...(field.files ?? [])])
  })
  life.listen<HTMLElementEventMap, 'cancel'>(field, 'cancel', life.close)
  field.click()
}

export interface Dropping {
  readonly over: (on: boolean) => void
  readonly files: (files: readonly File[]) => void
}
export const takesFiles =
  (dropping: Dropping) =>
  (element: HTMLElement | null): (() => void) | undefined => {
    if (element === null) return undefined
    const life = new Lifetime(),
      hasFiles = (event: DragEvent): boolean => event.dataTransfer?.types.includes('Files') === true
    life.listen<HTMLElementEventMap, 'dragenter'>(element, 'dragenter', (event) => {
      if (!hasFiles(event)) return
      event.preventDefault()
      dropping.over(true)
    })
    life.listen<HTMLElementEventMap, 'dragover'>(element, 'dragover', (event) => {
      if (hasFiles(event)) event.preventDefault()
    })
    life.listen<HTMLElementEventMap, 'dragleave'>(element, 'dragleave', (event) => {
      if (hasFiles(event) && !(event.relatedTarget instanceof Node && element.contains(event.relatedTarget)))
        dropping.over(false)
    })
    life.listen<HTMLElementEventMap, 'drop'>(element, 'drop', (event) => {
      if (!hasFiles(event)) return
      event.preventDefault()
      dropping.over(false)
      dropping.files([...(event.dataTransfer?.files ?? [])])
    })
    return life.close
  }
const moveIn = (list: Element | null | undefined, which: string, from: HTMLElement, by: number): void => {
  const all = [...(list?.querySelectorAll<HTMLElement>(which) ?? [])]
  all[all.indexOf(from) + by]?.focus()
}
export const moveToRow = (from: HTMLElement, by: number): void => {
  moveIn(from.closest('ul'), '[data-row]', from, by)
}
export const moveToBranch = (from: HTMLElement, by: number): void => {
  moveIn(from.closest('nav'), '.ao-branch-name', from, by)
}
export const standsBefore = (door: HTMLElement | null): (() => void) | undefined => {
  if (door === null) return undefined
  const was = document.activeElement
  door.querySelector('input')?.focus()
  return () => {
    if (was instanceof HTMLElement)
      queueMicrotask(() => {
        if (was.isConnected) was.focus({ preventScroll: true })
      })
  }
}
export const keysToFile = (): void => {
  queueMicrotask(() => {
    ;[...document.querySelectorAll<HTMLTextAreaElement>('.ao-editor textarea:not(.ao-input, .ao-notes)')]
      .find((field) => field.checkVisibility())
      ?.focus({ preventScroll: true })
  })
}
export const letGoOfKeys = ({
  currentTarget,
  detail,
}: {
  readonly currentTarget: HTMLElement
  readonly detail: number
}): void => {
  if (detail > 0) currentTarget.blur()
}

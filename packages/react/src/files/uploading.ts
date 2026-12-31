import type { Failure } from '../connection/failure.ts'
import type { Work } from '../connection/page-runner.ts'

export interface Sending {
  readonly name: string
  readonly failure: Failure | undefined
}
export interface CameBack {
  readonly name: string
  readonly file: string
  readonly draft: string
}
export interface Locked {
  readonly name: string
  readonly open: (password: string) => Work
  readonly leave: () => void
}
export interface Uploading {
  readonly sending: readonly Sending[]
  readonly back: readonly CameBack[]
  readonly locked: readonly Locked[]
}
export type UploadNews =
  | { readonly now: 'sends'; readonly names: readonly string[] }
  | { readonly now: 'arrived'; readonly name: string }
  | { readonly now: 'failed'; readonly name: string; readonly failure: Failure }
  | { readonly now: 'cameBack'; readonly files: readonly CameBack[] }
  | { readonly now: 'locked'; readonly file: Locked }
  | { readonly now: 'answered'; readonly file: Locked }
  | { readonly now: 'cleared' }

const isGoing = ({ failure }: Sending): boolean => failure === undefined
export const nothingSent = (): Uploading => ({ sending: [], back: [], locked: [] })

export function uploading(state: Uploading, news: UploadNews): Uploading {
  switch (news.now) {
    case 'sends':
      return {
        ...state,
        sending: [
          ...state.sending.filter(isGoing),
          ...news.names.map((name): Sending => ({ name, failure: undefined })),
        ],
      }
    case 'arrived':
      return { ...state, sending: state.sending.filter(({ name }) => name !== news.name) }
    case 'failed':
      return {
        ...state,
        sending: state.sending.map((one) => (one.name === news.name ? { ...one, failure: news.failure } : one)),
      }
    case 'cameBack':
      return { ...state, back: [...state.back, ...news.files] }
    case 'locked':
      return { ...state, locked: [...state.locked, news.file] }
    case 'answered':
      return { ...state, locked: state.locked.filter((one) => one !== news.file) }
    case 'cleared':
      return { ...state, back: [], sending: state.sending.filter(isGoing) }
  }
}

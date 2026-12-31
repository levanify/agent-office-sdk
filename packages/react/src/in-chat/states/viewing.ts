import { defineStates } from '@office/core'

export interface Grid {
  readonly rows: readonly Line[]
  readonly columns: readonly Line[]
  readonly cells: readonly Cell[]
  readonly sheet: string
  readonly date1904: boolean
}
export interface Line {
  readonly name: string
  readonly at: number
  readonly size: number
}
export interface Cell {
  readonly at: string
  readonly shown: string
  readonly value?: string | number | boolean | null | undefined
  readonly formula?: string | undefined
  readonly format?: string | undefined
  readonly quoted?: boolean | undefined
  readonly across?: number | undefined
  readonly down?: number | undefined
  readonly why?: string | undefined
}
export interface Frame {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}
export interface TextSpot {
  readonly id: string
  readonly place: string
  readonly kind: string
  readonly frame: Frame
  readonly text: string
  readonly wording: {
    readonly size: number
    readonly bold: boolean
    readonly align: string
    readonly anchor?: string | undefined
  }
  readonly linked?: boolean | undefined
  readonly why?: string | undefined
}
export interface Ways {
  readonly above?: string | undefined
  readonly below?: string | undefined
  readonly left?: string | undefined
  readonly right?: string | undefined
}
export interface Part {
  readonly place: string
  readonly name: string
  readonly width: number
  readonly height: number
  readonly picture: string
  readonly about?: string | undefined
  readonly grid?: Grid | undefined
  readonly spots: readonly TextSpot[]
  readonly turns: {
    readonly number: number
    readonly of: number
    readonly before?: string | undefined
    readonly after?: string | undefined
  }
  readonly further: Ways
  readonly notExact: readonly string[]
}
export interface Old {
  readonly place: string
  readonly state: string | undefined
}
export interface Look {
  readonly title: string
  readonly type: string
  readonly revision: number
  readonly seen: string
  readonly mayEdit: boolean
  readonly part: Part
  readonly old: readonly Old[]
}
export type Question =
  | { readonly kind: 'changed'; readonly now: string }
  | { readonly kind: 'link' }
  | { readonly kind: 'failed'; readonly message: string; readonly again: boolean }
export interface Typed {
  readonly number: number
  readonly spot: string
  readonly text: string
  readonly before: string
  readonly look: Look
  readonly asks?: Question | undefined
}
export interface Field {
  readonly spot: string
  readonly text: string
  readonly before: string
  readonly look: Look
}
export type Stage =
  | { readonly kind: 'starting' }
  | { readonly kind: 'said'; readonly says: string; readonly mayTry: boolean }
  | { readonly kind: 'shown'; readonly look: Look }
export interface Said {
  readonly text: string
  readonly link?: string | undefined
  readonly isBad?: boolean | undefined
}
export interface Viewing {
  readonly stage: Stage
  readonly chosen: string | undefined
  readonly field: Field | undefined
  readonly waiting: readonly Typed[]
  readonly done: readonly string[]
  readonly says: Said | undefined
  readonly isTurning: boolean
  readonly isBehind: boolean
}
export type ViewingEvent =
  | { readonly kind: 'shown'; readonly look: Look }
  | { readonly kind: 'said'; readonly says: string; readonly mayTry: boolean }
  | { readonly kind: 'turning'; readonly on: boolean }
  | { readonly kind: 'behind'; readonly on: boolean }
  | { readonly kind: 'choose'; readonly spot: string | undefined }
  | { readonly kind: 'begin'; readonly spot: string; readonly text: string; readonly before: string }
  | { readonly kind: 'type'; readonly text: string }
  | { readonly kind: 'cancel' }
  | { readonly kind: 'send'; readonly number: number }
  | { readonly kind: 'asks'; readonly number: number; readonly question: Question }
  | { readonly kind: 'again'; readonly number: number; readonly look: Look; readonly before: string }
  | { readonly kind: 'settled'; readonly number: number; readonly change?: string | undefined }
  | { readonly kind: 'tell'; readonly says: Said | undefined }
  | { readonly kind: 'undone' }

const begun: Readonly<Viewing> = {
  stage: { kind: 'starting' },
  chosen: undefined,
  field: undefined,
  waiting: [],
  done: [],
  says: undefined,
  isTurning: false,
  isBehind: false,
}
const holds = ({ grid, spots }: Part, spot: string): boolean =>
  grid === undefined ? spots.some((s) => s.id === spot) : grid.cells.some((c) => c.at === spot) || isOnGrid(grid, spot)
const isOnGrid = ({ rows, columns }: Grid, at: string): boolean => {
  const [, column, row] = /^([A-Z]+)(\d+)$/.exec(at) ?? []
  return columns.some((c) => c.name === column) && rows.some((r) => r.name === row)
}
function shown(state: Viewing, look: Look): Viewing {
  const { stage, chosen, field } = state,
    isSame =
      stage.kind === 'shown' &&
      stage.look.part.grid?.sheet === look.part.grid?.sheet &&
      (look.part.grid !== undefined || stage.look.part.place === look.part.place)
  const still =
      chosen !== undefined && (stage.kind !== 'shown' || isSame) && holds(look.part, chosen) ? chosen : undefined,
    about = look.part.about !== undefined && holds(look.part, look.part.about) ? look.part.about : undefined
  return {
    ...state,
    stage: { kind: 'shown', look },
    chosen: field?.spot ?? still ?? (isSame ? undefined : about),
    field: look.mayEdit ? field : undefined,
    isTurning: false,
    isBehind: false,
  }
}
export const viewing = defineStates({
  name: 'viewing',
  start: (): Viewing => begun,
  step: (state: Viewing, event: ViewingEvent): Viewing => {
    const { field, waiting } = state
    switch (event.kind) {
      case 'shown':
        return shown(state, event.look)
      case 'said':
        return { ...begun, stage: { kind: 'said', says: event.says, mayTry: event.mayTry } }
      case 'turning':
        return { ...state, isTurning: event.on }
      case 'behind':
        return { ...state, isBehind: event.on, isTurning: false }
      case 'choose':
        return field === undefined ? { ...state, chosen: event.spot, says: undefined } : state
      case 'begin':
        return state.stage.kind !== 'shown' ||
          !state.stage.look.mayEdit ||
          field !== undefined ||
          waiting.some((w) => w.spot === event.spot)
          ? state
          : {
              ...state,
              says: undefined,
              chosen: event.spot,
              field: { spot: event.spot, text: event.text, before: event.before, look: state.stage.look },
            }
      case 'type':
        return field === undefined ? state : { ...state, field: { ...field, text: event.text } }
      case 'cancel':
        return { ...state, field: undefined }
      case 'send':
        return field === undefined
          ? state
          : { ...state, field: undefined, waiting: [...waiting, { ...field, number: event.number }] }
      case 'asks':
        return {
          ...state,
          waiting: waiting.map((w) => (w.number === event.number ? { ...w, asks: event.question } : w)),
        }
      case 'again':
        return {
          ...state,
          waiting: waiting.map((w) =>
            w.number === event.number ? { ...w, look: event.look, before: event.before, asks: undefined } : w,
          ),
        }
      case 'settled':
        return {
          ...state,
          waiting: waiting.filter((w) => w.number !== event.number),
          done: event.change === undefined ? state.done : [...state.done, event.change],
        }
      case 'undone':
        return { ...state, done: state.done.slice(0, -1) }
      case 'tell':
        return { ...state, says: event.says }
    }
  },
})

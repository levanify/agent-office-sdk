import type { MustBeReadonly } from './recordable.ts'

export interface States<Name extends string, Begin, State, Event> {
  readonly name: Name
  readonly start: (begin: Begin) => State
  readonly step: (state: State, event: Event) => State
}
export const defineStates = <const Name extends string, Begin, State, Event>(states: States<Name, Begin, State, Event> & MustBeReadonly<State>): States<Name, Begin, State, Event> => {
  const { name, start, step } = states
  return Object.freeze({ name, start, step })
}

export class Failure extends Error {
  readonly reason: string
  constructor(reason: string, message: string) {
    super(message)
    this.reason = reason
  }
}
export const offline = (): Failure => new Failure('offline', 'The server cannot be reached. Your work is kept here, and we keep trying')
export const unreadable = (): Failure => new Failure('unreadable', 'The server answered in a way that this page does not understand. Reload the page to get the current version')
export const failureFrom = (error: unknown): Failure => error instanceof Failure ? error : new Failure('unexpected', error instanceof Error ? error.message : 'Something went wrong')
export const oldPage = (): Failure => new Failure('old_page', 'A part of this page did not arrive. There may be a newer version of the page')
export const report = <T,>(error: unknown, to: (failure: Failure) => T): T => to(failureFrom(error))

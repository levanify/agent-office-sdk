export class Failure extends Error {
  readonly reason: string
  constructor(reason: string, message: string) {
    super(message)
    this.reason = reason
  }
}
const unreached: readonly string[] = ['offline', 'no_answer'],
  passing: readonly string[] = [...unreached, 'maintenance', 'server', 'again', 'too_many', 'took_too_long']
export const isUnreached = ({ reason }: Pick<Failure, 'reason'>): boolean => unreached.includes(reason)
export const isPassing = ({ reason }: Pick<Failure, 'reason'>): boolean => passing.includes(reason)
export const endedBy = ({ reason }: Pick<Failure, 'reason'>) =>
  reason === 'deleted' ? 'deleted' : reason === 'not_allowed' || reason === 'not_found' ? 'no_access' : 'unreadable'
export const noAnswer = (): Failure =>
  new Failure(
    'no_answer',
    'The server did not answer in time. We cannot tell whether this was done. Look before you do it again',
  )
export const offline = (): Failure =>
  new Failure('offline', 'The server cannot be reached. Your work is kept here, and we keep trying')
export const unreadable = (): Failure =>
  new Failure(
    'unreadable',
    'The server answered in a way that this page does not understand. Reload the page to get the current version',
  )
export const failureFrom = (error: unknown): Failure =>
  error instanceof Failure
    ? error
    : new Failure('unexpected', error instanceof Error ? error.message : 'Something went wrong')
export const oldPage = (): Failure =>
  new Failure('old_page', 'A part of this page did not arrive. There may be a newer version of the page')
export const report = <T>(error: unknown, to: (failure: Failure) => T): T => to(failureFrom(error))

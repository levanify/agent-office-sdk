import { Schema } from 'effect'

class Signal extends Schema.TaggedError<Signal, { readonly brand: unique symbol }>()('Signal', {
  message: Schema.String,
}) {}
export class Signals {
  readonly onlyExcel = new Signal({ message: 'Only Excel can work this out' })
  readonly unanswered = new Signal({ message: 'This uses a cell that has no current answer' })
  readonly tooMuch = new Signal({ message: 'This takes more work than there is time for' })
  readonly noDay = new Signal({ message: 'Nobody has said what day it is' })
  readonly noDraw = new Signal({ message: 'This random number stays as it is' })
  readonly waiting = new Signal({ message: 'This waits for another cell' })
  readonly tooDeep = new Signal({ message: 'This has to be taken apart first' })
  readonly leavesOpen = (problem: unknown): boolean =>
    problem === this.onlyExcel ||
    problem === this.tooMuch ||
    problem === this.unanswered ||
    problem === this.noDay ||
    problem === this.noDraw
}

class Signal extends Error {
  readonly kind = 'signal'
}
export class Signals {
  readonly onlyExcel = new Signal('Only Excel can work this out')
  readonly unanswered = new Signal('This uses a cell that has no current answer')
  readonly tooMuch = new Signal('This takes more work than there is time for')
  readonly noDay = new Signal('Nobody has said what day it is')
  readonly noDraw = new Signal('This random number stays as it is')
  readonly waiting = new Signal('This waits for another cell')
  readonly tooDeep = new Signal('This has to be taken apart first')
  readonly leavesOpen = (problem: unknown): boolean =>
    problem === this.onlyExcel ||
    problem === this.tooMuch ||
    problem === this.unanswered ||
    problem === this.noDay ||
    problem === this.noDraw
}

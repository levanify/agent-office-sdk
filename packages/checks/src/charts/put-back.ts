import { isRefusal, type AnyStep, type Undo } from '@office/core'

export function putBack<File>(step: AnyStep<File, File>, file: File, recorded: unknown): Undo<File> {
  const ready = step.confirm(file, recorded), done = isRefusal(ready) ? ready : ready.run(file)
  if (isRefusal(done)) throw new Error(`${step.name} was refused: ${done.message}`)
  return done
}

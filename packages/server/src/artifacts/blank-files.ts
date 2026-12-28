import type { TaskName, Tasks, Workbench, Workshop } from './workbench.ts'

const isBlank = (takes: Tasks[TaskName]['takes']): boolean =>
  'from' in takes && typeof takes.from === 'object' && 'kind' in takes.from && takes.from.kind === 'empty'
export const blankFilesHere = (bench: Workbench, workshop: Workshop): Workshop => ({
  run: (name, takes, whose) =>
    name === 'begin' && isBlank(takes) ? bench.carryOut({ name, takes }) : workshop.run(name, takes, whose),
  close: () => workshop.close(),
})

import { recordBoard } from './record-kanban.ts'
import { recordDashboard } from './record-dashboard.ts'
import { recordSchedule } from './record-schedule.ts'
export const recordProjections = Object.freeze({
  recordBoard: recordBoard.optional(),
  recordDashboard: recordDashboard.optional(),
  recordSchedule: recordSchedule.optional(),
})
export const recordObjectFields = [
  'objects',
  'recordDashboard?',
  'recordBoard?',
  'recordSchedule?',
  'notCurrent?',
  'notCheckable?',
  'notes?',
] as const

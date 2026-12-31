import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { NeedMore, NeedsDraft, NeedsPerson, NeedsRoom, NeedsWorker, Stopped } from './signals.ts'

export type NeedsWord = NeedsPerson | NeedsDraft
export type WorkTrouble = DatabaseTrouble | NeedsWord
export type Trouble = DatabaseTrouble | NeedsWord | NeedMore | NeedsRoom | NeedsWorker | Stopped

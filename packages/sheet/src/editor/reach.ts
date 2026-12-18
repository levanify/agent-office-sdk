import { beyondReach } from './panes.ts'
import type { SheetView } from './sheet-view.ts'

export const reachOf = (view: SheetView): ReturnType<typeof beyondReach> => beyondReach(view.measured().metrics, view.zoom, Math.max(view.ground.used.rows, view.state.choice.active.row))

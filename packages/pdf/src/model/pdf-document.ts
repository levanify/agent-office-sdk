import type { ReviewState } from './annotation-review.ts'
import type { DrawingState } from './page-drawing.ts'
import type { MarkupState } from './markup.ts'
import type { PlacementState } from './placed-image.ts'
import type { RunState } from './imported-run.ts'
import type { StoryState } from './text-box.ts'
import type { LayerState } from './layers.ts'
import type { RegionState } from './link-regions.ts'
import type { LinkState } from './links.ts'
import { isRefusal, UserText } from '@office/core'
import { Margin, type HasMargin } from '@office/draw'
import { z } from 'zod'
import type { OutlineState } from './outline.ts'
import type { PageState } from './page-insertion.ts'
import type { RotationState } from './image-turn.ts'
import { pdfPageAt } from './page-request.ts'

const manifest = z.strictObject({ pages: z.int().positive().max(10000) })
export function pageManifest(pages: number) {
  return new TextEncoder().encode(JSON.stringify(manifest.parse({ pages })))
}

export interface PdfDocument
  extends
    HasMargin,
    PlacementState,
    MarkupState,
    ReviewState,
    DrawingState,
    RotationState,
    PageState,
    OutlineState,
    LinkState,
    RegionState,
    LayerState,
    StoryState,
    RunState {
  readonly count: number
}

export function openManifest(snapshot: Uint8Array): PdfDocument {
  const { pages } = manifest.parse(JSON.parse(new TextDecoder().decode(snapshot)))
  const anchorFor = (address: string) => {
    const request = pdfPageAt(address)
    return isRefusal(request) || request.page > pages ? undefined : UserText.parse(address)
  }
  return { count: pages, margin: new Margin(), anchorFor, addressOf: anchorFor }
}

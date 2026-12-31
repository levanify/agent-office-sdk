import type { ReviewState } from './annotation-review.ts'
import type { DrawingState } from './page-drawing.ts'
import type { MarkupState } from './markup.ts'
import type { PlacementState } from './placed-image.ts'
import type { RunState } from './imported-run.ts'
import type { StoryState } from './text-box.ts'
import type { FurnitureState } from './page-furniture.ts'
import type { ArrangementState } from './page-arrangement.ts'
import type { LayerState } from './layers.ts'
import type { RegionState } from './link-regions.ts'
import type { LinkState } from './links.ts'
import { taking, isRefusal, UserText } from '@office/core'
import { Margin, type HasMargin } from '@office/draw'
import { Schema } from 'effect'
import type { OutlineState } from './outline.ts'
import type { PageState } from './page-insertion.ts'
import type { RotationState } from './image-turn.ts'
import { pdfPageAt } from './page-request.ts'

const pageLimit = 10000
const manifest = taking({
  pages: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(pageLimit)),
  fields: Schema.optional(Schema.Literal(true)),
})
const readManifestText = Schema.decodeUnknownSync(Schema.fromJsonString(manifest))
const snapshotText = (pages: number, fields = false): string =>
  JSON.stringify(Schema.decodeUnknownSync(manifest)(fields ? { pages, fields: true } : { pages }))
export function pageManifest(pages: number, fields = false) {
  return Uint8Array.from(snapshotText(pages, fields), (letter) => letter.charCodeAt(0))
}

export interface PdfDocument
  extends
    ArrangementState,
    FurnitureState,
    PlacementState,
    HasMargin,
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
  readonly hasFields?: boolean
  readonly count: number
}

export function openManifest(snapshot: Uint8Array): PdfDocument {
  if (snapshot.length > snapshotText(pageLimit, true).length) throw Error('Oversized PDF page manifest')
  const text = String.fromCharCode(...snapshot)
  const { pages, fields } = readManifestText(text)
  if (text !== snapshotText(pages, fields)) throw Error('Invalid PDF page manifest')
  const anchorFor = (address: string) => {
    const request = pdfPageAt(address)
    return isRefusal(request) || request.page > pages ? undefined : UserText.make(address)
  }
  return { ...(fields ? { hasFields: true } : {}), count: pages, margin: new Margin(), anchorFor, addressOf: anchorFor }
}

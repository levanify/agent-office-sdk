import type { PdfReader } from './pdf-reader.ts'
import type { ReviewState, ReviewChange } from '../model/annotation-review.ts'
import type { RunState, RunUpdate } from '../model/imported-run.ts'
import type { DrawingState, FigureEdit } from '../model/page-drawing.ts'
import type { RegionState, RegionEdit } from '../model/link-regions.ts'
import type { PageState, PageUpdate } from '../model/page-insertion.ts'
import type { PlacementUpdate, PlacementState } from '../model/placed-image.ts'
import type { StoryState, BoxUpdate } from '../model/text-box.ts'
import type { Retarget, LinkState } from '../model/links.ts'
import type { LayerState, LayerUpdate } from '../model/layers.ts'
import type { ImageTurn, RotationState } from '../model/image-turn.ts'
import type { OutlineState, Replacement } from '../model/outline.ts'
import type { MarkupState, MarkUpdate } from '../model/markup.ts'
export type Rewrite =
  | { readonly kind: 'review'; readonly value: ReviewChange }
  | { readonly kind: 'drawing'; readonly value: FigureEdit }
  | { readonly kind: 'markup'; readonly value: MarkUpdate }
  | { readonly kind: 'runs'; readonly value: readonly RunUpdate[] }
  | { readonly kind: 'story'; readonly value: BoxUpdate }
  | { readonly kind: 'layer'; readonly value: LayerUpdate }
  | { readonly kind: 'region'; readonly value: RegionEdit }
  | { readonly kind: 'outline'; readonly value: Replacement }
  | { readonly kind: 'link'; readonly value: Retarget }
  | { readonly kind: 'placement'; readonly value: PlacementUpdate }
  | { readonly kind: 'rotation'; readonly value: ImageTurn }
export type Update = Rewrite | { readonly kind: 'insertion'; readonly value: PageUpdate }
export interface PdfSource
  extends
    RotationState,
    PlacementState,
    MarkupState,
    ReviewState,
    DrawingState,
    PageState,
    OutlineState,
    LinkState,
    RegionState,
    LayerState,
    StoryState,
    RunState {
  readonly reader: PdfReader
  readonly checkpoint: () => () => void
  readonly copy: () => Uint8Array
}

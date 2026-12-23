import type { ReviewChange, ReviewState } from './annotation-review.ts'
import type { DrawingState, FigureEdit } from './page-drawing.ts'
import type { ArrangementState } from './page-arrangement.ts'
import type { RunState, RunUpdate } from './imported-run.ts'
import type { RegionState, RegionEdit } from './link-regions.ts'
import type { PageState, PageUpdate } from './page-insertion.ts'
import type { PlacementState, PlacementUpdate } from './placed-image.ts'
import type { StoryState, BoxUpdate } from './text-box.ts'
import type { Retarget, LinkState } from './links.ts'
import type { LayerState, LayerUpdate } from './layers.ts'
import type { ImageTurn, RotationState } from './image-turn.ts'
import type { OutlineState, Replacement } from './outline.ts'
import type { FurnitureState } from './page-furniture.ts'
import type { MarkupState, MarkUpdate } from './markup.ts'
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
export interface PdfWriter
  extends
    ArrangementState,
    FurnitureState,
    PlacementState,
    RotationState,
    ReviewState,
    DrawingState,
    MarkupState,
    PageState,
    OutlineState,
    LinkState,
    RegionState,
    LayerState,
    StoryState,
    RunState {}

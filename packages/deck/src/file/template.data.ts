export const pageSize = { width: 960, height: 540 } as const

export interface TemplateBox { readonly type: 'title' | 'ctrTitle' | 'subTitle' | 'body' | 'obj' | 'dt' | 'ftr' | 'sldNum'; readonly idx: number | undefined; readonly name: string; readonly place: readonly [number, number, number, number] | undefined; readonly size?: number; readonly colour?: string; readonly anchor?: 't' | 'ctr' | 'b'; readonly plain?: true }
export interface TemplateLayout { readonly name: string; readonly type: string; readonly background: string | undefined; readonly rule: readonly [number, number, number, number] | undefined; readonly foot: boolean; readonly boxes: readonly TemplateBox[] }

const title: Readonly<TemplateBox> = { type: 'title', idx: undefined, name: 'Title', place: undefined }
export const templateLayouts: readonly TemplateLayout[] = [
  { name: 'Title Slide', type: 'title', background: 'tx2', rule: [60, 318, 72, 3], foot: false, boxes: [
    { type: 'ctrTitle', idx: undefined, name: 'Title', place: [60, 168, 780, 136], size: 40, colour: 'bg1', anchor: 'b' },
    { type: 'subTitle', idx: 1, name: 'Subtitle', place: [60, 336, 780, 76], size: 18, colour: 'bg2', anchor: 't', plain: true },
  ] },
  { name: 'Title and Content', type: 'obj', background: undefined, rule: undefined, foot: true, boxes: [title, { type: 'obj', idx: 1, name: 'Content Placeholder', place: undefined }] },
  { name: 'Two Content', type: 'twoObj', background: undefined, rule: undefined, foot: true, boxes: [
    title, { type: 'obj', idx: 1, name: 'Content Placeholder', place: [48, 108, 420, 372] }, { type: 'obj', idx: 2, name: 'Content Placeholder', place: [492, 108, 420, 372] },
  ] },
  { name: 'Section Header', type: 'secHead', background: 'bg2', rule: [60, 300, 72, 3], foot: true, boxes: [
    { type: 'title', idx: undefined, name: 'Title', place: [60, 176, 780, 110], size: 34, colour: 'tx2', anchor: 'b' },
    { type: 'body', idx: 1, name: 'Text Placeholder', place: [60, 316, 780, 84], size: 16, colour: 'accent5', anchor: 't', plain: true },
  ] },
  { name: 'Title Only', type: 'titleOnly', background: undefined, rule: undefined, foot: true, boxes: [title] },
  { name: 'Blank', type: 'blank', background: undefined, rule: undefined, foot: true, boxes: [] },
]
export const masterBoxes: readonly TemplateBox[] = [
  { type: 'title', idx: undefined, name: 'Title Placeholder', place: [48, 28, 864, 60] },
  { type: 'body', idx: 1, name: 'Text Placeholder', place: [48, 108, 864, 372] },
  { type: 'dt', idx: 2, name: 'Date Placeholder', place: [48, 502, 200, 22] },
  { type: 'ftr', idx: 3, name: 'Footer Placeholder', place: [280, 502, 400, 22] },
  { type: 'sldNum', idx: 4, name: 'Slide Number Placeholder', place: [712, 502, 200, 22] },
]
export const levels = [
  { size: 18, indent: 18, hanging: 18, sign: '•', before: 8 }, { size: 16, indent: 36, hanging: 16, sign: '–', before: 5 }, { size: 14, indent: 54, hanging: 14, sign: '•', before: 4 },
  { size: 12, indent: 70, hanging: 14, sign: '–', before: 3 }, { size: 12, indent: 86, hanging: 14, sign: '•', before: 3 }, { size: 12, indent: 102, hanging: 14, sign: '–', before: 3 },
  { size: 12, indent: 118, hanging: 14, sign: '•', before: 3 }, { size: 12, indent: 134, hanging: 14, sign: '–', before: 3 }, { size: 12, indent: 150, hanging: 14, sign: '•', before: 3 },
] as const

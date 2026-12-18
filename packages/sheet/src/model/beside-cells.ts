export const kindsBesideCells = ['names', 'places', 'merges', 'rows shown', 'widths', 'looks', 'day', 'draws'] as const
export type BesideCells = (typeof kindsBesideCells)[number]

export interface OfficeSaid { readonly line: string; readonly program: 'Excel' | 'PowerPoint' | 'Word'; readonly version: string; readonly on: string; readonly evidence: string }
export interface OwnerSaid { readonly unit: string; readonly on: string; readonly words: string }
export const officeSaid: readonly OfficeSaid[] = []
export const ownerSaid: readonly OwnerSaid[] = []

export const addressOfFile = (origin: string, id: string, place?: string): string => `${origin}/files/${encodeURIComponent(id)}${place === undefined ? '' : `?place=${encodeURIComponent(place)}`}`
export const addressToApprove = (origin: string, id: string): string => `${origin}/approve/${encodeURIComponent(id)}`
export const addressToReview = (origin: string, id: string, draft: string): string => `${origin}/review/${encodeURIComponent(id)}?draft=${encodeURIComponent(draft)}`
export interface Addressed { readonly id: string; readonly place?: string; readonly draft?: string }
export function addressedBy(origin: string, text: string): Addressed | undefined {
  if (!text.startsWith(`${origin}/`) || !URL.canParse(text)) return undefined
  const { pathname, searchParams } = new URL(text), [, page = '', id = ''] = pathname.split('/'), place = searchParams.get('place'), draft = searchParams.get('draft')
  if (id === '' || !['files', 'approve', 'review'].includes(page)) return undefined
  return { id, ...(place === null ? {} : { place }), ...(draft === null ? {} : { draft }) }
}

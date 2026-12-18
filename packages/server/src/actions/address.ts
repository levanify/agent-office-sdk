export const addressOfFile = (origin: string, id: string, place?: string): string => `${origin}/files/${encodeURIComponent(id)}${place === undefined ? '' : `?place=${encodeURIComponent(place)}`}`
export const addressToApprove = (origin: string, id: string): string => `${origin}/approve/${encodeURIComponent(id)}`
export const addressToReview = (origin: string, id: string, draft: string): string => `${origin}/review/${encodeURIComponent(id)}?draft=${encodeURIComponent(draft)}`

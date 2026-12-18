import type { Screen } from './office.ts'

export function pathOf(screen: Screen): string {
  switch (screen.at) {
    case 'files': return screen.folder === undefined ? '/' : `/folders/${encodeURIComponent(screen.folder)}`
    case 'file': return `/files/${encodeURIComponent(screen.id)}`
    case 'search': return `/search?for=${encodeURIComponent(screen.query)}`
    case 'bin': return '/bin'
    case 'shared': return '/shared'
    case 'review': return `/review/${encodeURIComponent(screen.file)}?draft=${encodeURIComponent(screen.draft)}`
    case 'approval': return `/approve/${encodeURIComponent(screen.id)}`
    case 'settings': return '/settings'
  }
}
export function screenAt(address: string): { readonly screen: Screen; readonly place: string | undefined } {
  const { pathname, searchParams } = new URL(address, 'https://office.invalid'), [, first = '', second = ''] = pathname.split('/').map(decodeURIComponent)
  const place = searchParams.get('place') ?? undefined
  if (first === 'files' && second !== '') return second.startsWith('a_') ? { screen: { at: 'file', id: second }, place } : { screen: { at: 'files', folder: second }, place: undefined }
  if (first === 'folders' && second !== '') return { screen: { at: 'files', folder: second }, place: undefined }
  if (first === 'review' && second !== '') return { screen: { at: 'review', file: second, draft: searchParams.get('draft') ?? '' }, place: undefined }
  if (first === 'approve' && second !== '') return { screen: { at: 'approval', id: second }, place: undefined }
  if (first === 'search') return { screen: { at: 'search', query: searchParams.get('for') ?? '' }, place: undefined }
  if (first === 'shared') return { screen: { at: 'shared' }, place: undefined }
  if (first === 'bin') return { screen: { at: 'bin' }, place: undefined }
  if (first === 'settings') return { screen: { at: 'settings' }, place: undefined }
  return { screen: { at: 'files' }, place: undefined }
}

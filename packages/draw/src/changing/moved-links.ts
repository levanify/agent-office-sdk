import type { Link } from '../model/margin.ts'

export interface LinkChange { readonly id: string; readonly link?: Link | null | undefined }
export interface MovedLink { readonly link: Link; readonly was: string }
export function movedLinks(after: readonly LinkChange[], before: readonly LinkChange[]): { readonly moved: readonly MovedLink[]; readonly notes: readonly string[]; readonly all: readonly Link[] } {
  const old = new Map(before.map((c) => [c.id, c.link])), renewed = [...new Map(after.map((c) => [c.id, c.link])).values()].flatMap((link) => {
    const was = link === undefined || link === null ? undefined : old.get(link.id)
    return link === undefined || link === null || was === undefined || was === null || link.feeds !== undefined || link.address !== was.address || link.revision === was.revision ? [] : [{ link, was: was.shown }]
  })
  const moved = renewed.filter(({ link, was }) => link.shown !== was), same = renewed.length - moved.length
  return { moved, all: renewed.map((r) => r.link), notes: same === 0 ? [] : [`${same} linked ${same === 1 ? 'number says' : 'numbers say'} the same as before`] }
}

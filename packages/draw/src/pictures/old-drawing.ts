import { element } from '@office/ooxml'
import { oldPictureLook, type OldPictureLook } from './read-recolour.ts'

export interface OldPicture extends OldPictureLook { readonly shape: string; readonly relation: string; readonly anchor: readonly number[] | undefined }
const starts = /<v:(?=(?:shape|rect)\s)/
const attributesOf = (text: string): Readonly<Record<string, string>> => Object.fromEntries([...text.matchAll(/(?<![\w:])([\w:]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1] ?? '', m[2] ?? m[3] ?? '']))
export function oldPictures(text: string): readonly OldPicture[] {
  return text.split(starts).slice(1).flatMap((inside) => {
    const image = /<v:imagedata\s([^>]*)>/.exec(inside)?.[1], about = attributesOf(image ?? ''), own = attributesOf(inside.slice(0, inside.indexOf('>'))), relation = about['o:relid'] ?? about['r:id'], shape = own['o:spid'] ?? own['id']
    if (relation === undefined || shape === undefined) return []
    const anchor = /<x:Anchor>([^<]*)<\/x:Anchor>/.exec(inside)?.[1]?.split(',').map(Number)
    return [{ shape, relation, anchor: anchor?.length === 8 && anchor.every(Number.isFinite) ? anchor : undefined, ...oldPictureLook(element('v:imagedata', about)) }]
  })
}

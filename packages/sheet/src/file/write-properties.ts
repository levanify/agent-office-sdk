import { element, readIfWhole, withChild, withChildren, without, writeXml, type Element } from '@office/ooxml'
import type { ChangedPackage } from './changed-package.ts'
import { contentTypes } from './part-kinds.data.ts'

const core = {
  'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
  'xmlns:dcterms': 'http://purl.org/dc/terms/',
  'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
} as const
export function writeTitle(title: string, out: ChangedPackage): void {
  out.write(
    'docProps/core.xml',
    writeXml(element('cp:coreProperties', core, [element('dc:title', {}, [title])])),
    contentTypes.coreProperties,
  )
  out.relate('', 'core-properties', 'docProps/core.xml')
}
export function touchProperties(now: string, sheetsChanged: boolean, out: ChangedPackage): void {
  const path = out.relations('').find((r) => r.type.endsWith('/core-properties'))?.target,
    text = path === undefined ? undefined : out.text(path),
    when = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/.exec(now)?.[0]
  if (path !== undefined && text !== undefined && when !== undefined) {
    const tree = readIfWhole(text),
      old = tree?.children.find((c): boolean => typeof c !== 'string' && c.name === 'dcterms:modified')
    if (tree !== undefined && old !== undefined && typeof old !== 'string')
      out.write(
        path,
        writeXml(
          withChildren(
            tree,
            tree.children.map((c) => (c === old ? withChildren(old, [`${when}Z`]) : c)),
          ),
        ),
      )
  }
  const app = sheetsChanged
      ? out.relations('').find((r) => r.type.endsWith('/extended-properties'))?.target
      : undefined,
    words = app === undefined ? undefined : out.text(app)
  const about = words === undefined ? undefined : readIfWhole(words)
  if (app !== undefined && about !== undefined)
    out.write(app, writeXml(without(about, 'HeadingPairs', 'TitlesOfParts')))
}
export const metadataOrder = [
  'metadataTypes',
  'metadataStrings',
  'mdxMetadata',
  'futureMetadata',
  'cellMetadata',
  'valueMetadata',
  'extLst',
] as const
const arrays = 'XLDAPR'
export function withSpilling(tree: Element | undefined): { readonly tree: Element; readonly mark: number } {
  const base =
      tree ??
      element('metadata', {
        xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
        'xmlns:xda': 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray',
      }),
    named = (name: string): Element | undefined =>
      base.children.flatMap((c) => (typeof c !== 'string' && c.name === name ? [c] : []))[0]
  const types = named('metadataTypes'),
    cells = named('cellMetadata'),
    kind = (types?.children.length ?? 0) + 1,
    mark = (cells?.children.length ?? 0) + 1
  const type = element('metadataType', {
    name: arrays,
    minSupportedVersion: 120000,
    copy: true,
    pasteAll: true,
    pasteValues: true,
    merge: true,
    splitFirst: true,
    rowColShift: true,
    clearFormats: true,
    clearComments: true,
    assign: true,
    coerce: true,
    cellMeta: true,
  })
  const future = element('futureMetadata', { name: arrays, count: 1 }, [
    element('bk', {}, [
      element('extLst', {}, [
        element('ext', { uri: '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}' }, [
          element('xda:dynamicArrayProperties', { fDynamic: true, fCollapsed: false }),
        ]),
      ]),
    ]),
  ])
  const typed = withChild(
      base,
      element('metadataTypes', { count: kind }, [...(types?.children ?? []), type]),
      metadataOrder,
    ),
    at =
      typed.children.findLastIndex(
        (c) =>
          typeof c !== 'string' &&
          ['metadataTypes', 'metadataStrings', 'mdxMetadata', 'futureMetadata'].includes(c.name),
      ) + 1
  const told = withChildren(typed, [...typed.children.slice(0, at), future, ...typed.children.slice(at)])
  return {
    tree: withChild(
      {
        ...told,
        attributes: {
          ...told.attributes,
          'xmlns:xda': 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray',
        },
      },
      element('cellMetadata', { count: mark }, [
        ...(cells?.children ?? []),
        element('bk', {}, [element('rc', { t: kind, v: 0 })]),
      ]),
      metadataOrder,
    ),
    mark,
  }
}
